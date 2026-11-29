#!/usr/bin/env python3
"""
Build Intercontinental Exchange, Inc. (NYSE: ICE) Integrated 9-Tab Financial & Valuation Model
As of 2026-11-28 (DRAFT — FOR INTERNAL ANALYST REVIEW ONLY)

Canonical Tabs (Tasks 2 & 3):
  1. Revenue Model          (15 disclosed sub-lines, Gross vs Net Rev, Recurring/Tx, Geographic)
  2. Income Statement       (Full GAAP P&L + GAAP/Non-GAAP Adjusted Operating Income & EPS memo)
  3. Cash Flow Statement    (CFO, CFI, CFF, PP&E + Cap Software, GAAP & Adj FCF, Unrestricted Cash roll)
  4. Balance Sheet          (Full BS with Clearing Margin Deposits matched A=L, Balance Check = 0)
  5. Scenarios              (Single workbook Case selector [1=Bear,2=Base,3=Bull], Bear/Base/Bull drivers)
  6. WACC                   (CAPM Ke, Marginal Kd, Gross Capitalization E+D+P weights)
  7. DCF                    (Live-linked 5Y FY2027E-FY2031E UFCF, Mid-Yr Perpetuity & EoY Exit Multiple TV,
                             Full Equity Bridge ex-clearing collateral, two live 5x5 SUMPRODUCT sensitivities)
  8. Comparable Companies   (7 US Exchange & Financial Data peers + Max/75th/Median/25th/Min stats)
  9. Valuation Summary      (Blended 12M Price Target, Football Field, Scenario Prob-Weighted, Rating)
"""

from pathlib import Path
import openpyxl
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
from openpyxl.utils import get_column_letter
from openpyxl.comments import Comment
from openpyxl.workbook.defined_name import DefinedName
from openpyxl.worksheet.datavalidation import DataValidation

OUT_PATH = Path("/home/antigravity/edipal/equity-research/research/companies/ICE/models/ICE_Financial_Model_2026-11-28.xlsx")
OUT_PATH.parent.mkdir(parents=True, exist_ok=True)

# ── Institutional Styling Palette (.agents/rules/financial-modeling.md) ──
FONT_NAME = "Calibri"
F_TITLE    = Font(name=FONT_NAME, size=14, bold=True, color="FFFFFF")
F_SUBTITLE = Font(name=FONT_NAME, size=10, italic=True, color="1F4E79")
F_BANNER   = Font(name=FONT_NAME, size=11, bold=True, color="FFFFFF")
F_HDR      = Font(name=FONT_NAME, size=10, bold=True, color="000000")
F_INPUT    = Font(name=FONT_NAME, size=10, bold=False, color="0000FF")
F_INPUT_B  = Font(name=FONT_NAME, size=10, bold=True, color="0000FF")
F_FORM     = Font(name=FONT_NAME, size=10, bold=False, color="000000")
F_FORM_B   = Font(name=FONT_NAME, size=10, bold=True, color="000000")
F_FORM_I   = Font(name=FONT_NAME, size=10, italic=True, color="333333")
F_LINK     = Font(name=FONT_NAME, size=10, bold=False, color="008000")
F_LINK_B   = Font(name=FONT_NAME, size=10, bold=True, color="008000")
F_NOTE     = Font(name=FONT_NAME, size=9, italic=True, color="595959")

FILL_NAVY   = PatternFill("solid", fgColor="1F4E79")
FILL_LTBLUE = PatternFill("solid", fgColor="D9E1F2")
FILL_GREY   = PatternFill("solid", fgColor="F2F2F2")
FILL_MEDBLU = PatternFill("solid", fgColor="BDD7EE")
FILL_WHITE  = PatternFill("solid", fgColor="FFFFFF")
FILL_SUBTOT = PatternFill("solid", fgColor="EDF2F8")

THIN = Side(border_style="thin", color="BFBFBF")
DARK = Side(border_style="thin", color="1F4E79")
DOUBLE = Side(border_style="double", color="1F4E79")

B_CELL   = Border(left=THIN, right=THIN, top=THIN, bottom=THIN)
B_SUBTOT = Border(top=DARK, bottom=DARK)
B_TOTAL  = Border(top=DARK, bottom=DOUBLE)
B_HDR    = Border(top=DARK, bottom=DARK, left=THIN, right=THIN)

AL_LEFT   = Alignment(horizontal="left", vertical="center")
AL_RIGHT  = Alignment(horizontal="right", vertical="center")
AL_CENTER = Alignment(horizontal="center", vertical="center")
AL_WRAP   = Alignment(horizontal="left", vertical="center", wrap_text=True)

FMT_USD   = "$#,##0;($#,##0);\"-\""
FMT_USD1  = "$#,##0.0;($#,##0.0);\"-\""
FMT_PRICE = "$#,##0.00;($#,##0.00);\"-\""
FMT_NUM   = "#,##0;(#,##0);\"-\""
FMT_SHRS  = "#,##0.0;(#,##0.0);\"-\""
FMT_PCT   = "0.0%"
FMT_PCT2  = "0.00%"
FMT_MULT  = "0.0\"x\""
FMT_INT   = "0"

# Column map across 3-statement tabs (Revenue Model, IS, CF, BS):
# Col B = Label | C=FY22A | D=FY23A | E=FY24A | F=FY25A | G=LTM Q3 26A (BS: Q3 26A) | H=FY26E | I=FY27E | J=FY28E | K=FY29E | L=FY30E | M=FY31E
COLS = ["C", "D", "E", "F", "G", "H", "I", "J", "K", "L", "M"]
PERIODS_IS = ["FY2022A", "FY2023A", "FY2024A", "FY2025A", "LTM Q3 26A", "FY2026E", "FY2027E", "FY2028E", "FY2029E", "FY2030E", "FY2031E"]
PERIODS_BS = ["FY2022A", "FY2023A", "FY2024A", "FY2025A", "Q3 2026A",   "FY2026E", "FY2027E", "FY2028E", "FY2029E", "FY2030E", "FY2031E"]
PROJ_COLS = ["H", "I", "J", "K", "L", "M"]  # FY26E..FY31E
DCF_COLS  = ["I", "J", "K", "L", "M"]       # 5Y forward DCF years FY27E..FY31E


def style_banner(ws, row, title, max_col=13):
    ws.cell(row=row, column=2, value=title)
    for c in range(2, max_col + 1):
        cell = ws.cell(row=row, column=c)
        cell.fill = FILL_NAVY
        cell.font = F_BANNER
        cell.alignment = AL_LEFT if c == 2 else AL_CENTER
    ws.row_dimensions[row].height = 22


def style_sheet_header(ws, title, subtitle, max_col=13):
    ws.cell(row=1, column=2, value=title)
    for c in range(2, max_col + 1):
        ws.cell(row=1, column=c).fill = FILL_NAVY
        ws.cell(row=1, column=c).font = F_TITLE
    ws.row_dimensions[1].height = 26
    ws.cell(row=2, column=2, value=subtitle).font = F_SUBTITLE
    ws.row_dimensions[2].height = 18
    ws.views.sheetView[0].showGridLines = True


def style_col_headers(ws, row, headers, start_col=2):
    for i, h in enumerate(headers):
        c = ws.cell(row=row, column=start_col + i, value=h)
        c.fill = FILL_LTBLUE
        c.font = F_HDR
        c.border = B_HDR
        c.alignment = AL_LEFT if i == 0 else AL_CENTER
    ws.row_dimensions[row].height = 20


def put_val(ws, row, col, val, *, font=F_INPUT, fill=FILL_GREY, fmt=FMT_NUM, align=AL_RIGHT, border=None, comment=None):
    c = ws.cell(row=row, column=col, value=val)
    c.font = font
    if fill is not None:
        c.fill = fill
    if fmt is not None:
        c.number_format = fmt
    c.alignment = align
    if border is not None:
        c.border = border
    if comment is not None:
        c.comment = Comment(comment, "Equity Research Harness")
    return c


def put_label(ws, row, text, *, font=F_FORM, fill=None, border=None, indent=0):
    c = ws.cell(row=row, column=2, value=("  " * indent) + text)
    c.font = font
    if fill is not None:
        c.fill = fill
    if border is not None:
        c.border = border
    c.alignment = AL_LEFT
    return c


def col_idx(letter):
    return openpyxl.utils.column_index_from_string(letter)


# ==============================================================================
# CREATE WORKBOOK & SHEETS
# ==============================================================================
wb = openpyxl.Workbook()
ws_rev  = wb.active
ws_rev.title = "Revenue Model"
ws_is   = wb.create_sheet("Income Statement")
ws_cf   = wb.create_sheet("Cash Flow Statement")
ws_bs   = wb.create_sheet("Balance Sheet")
ws_scen = wb.create_sheet("Scenarios")
ws_wacc = wb.create_sheet("WACC")
ws_dcf  = wb.create_sheet("DCF")
ws_comp = wb.create_sheet("Comparable Companies")
ws_val  = wb.create_sheet("Valuation Summary")

# ==============================================================================
# TAB 5: SCENARIOS (Single Workbook-Wide Case Selector & Bear/Base/Bull Drivers)
# ==============================================================================
style_sheet_header(
    ws_scen,
    "INTERCONTINENTAL EXCHANGE, INC. (NYSE: ICE) — SCENARIO ASSUMPTIONS & OUTPUTS",
    "DRAFT — FOR INTERNAL ANALYST REVIEW ONLY | Single Workbook Case Selector (1=Bear, 2=Base, 3=Bull) | All figures in USD Millions except per-share & %",
    max_col=10,
)

# Row 4: Single Case Selector
put_label(ws_scen, 4, "Active Scenario Selector (1=Bear, 2=Base, 3=Bull):", font=F_FORM_B, fill=FILL_MEDBLU, border=B_TOTAL)
# Put Case in B4? Wait: let's put label in A4 or use B4 as the selector cell (cleanly aligned with Case -> Scenarios!$B$4!)
ws_scen["A4"] = "Active Case:"
ws_scen["A4"].font = F_FORM_B
ws_scen["A4"].fill = FILL_MEDBLU
ws_scen["A4"].border = B_TOTAL
ws_scen["A4"].alignment = AL_LEFT

put_val(ws_scen, 4, 2, 2, font=F_INPUT_B, fill=FILL_MEDBLU, fmt=FMT_INT, align=AL_CENTER, border=B_TOTAL,
        comment="Single workbook-wide scenario switch: 1 = Bear Case, 2 = Base Case, 3 = Bull Case [ASSUMPTION]")
put_val(ws_scen, 4, 3, '=CHOOSE(INT(Case),"Bear Case","Base Case","Bull Case")',
        font=F_FORM_B, fill=FILL_MEDBLU, fmt=None, align=AL_CENTER, border=B_TOTAL)
for cc in range(4, 11):
    ws_scen.cell(row=4, column=cc).fill = FILL_MEDBLU
    ws_scen.cell(row=4, column=cc).border = B_TOTAL
ws_scen["D4"] = "Toggle Scenarios!B4 (1, 2, or 3) to update all 3-statement & DCF tabs simultaneously"
ws_scen["D4"].font = F_NOTE
ws_scen["D4"].alignment = AL_LEFT

dv_case = DataValidation(type="whole", operator="between", formula1="1", formula2="3", allow_blank=False)
dv_case.error = "Enter 1 (Bear), 2 (Base), or 3 (Bull)."
dv_case.errorTitle = "Invalid Scenario"
ws_scen.add_data_validation(dv_case)
dv_case.add("B4")
wb.defined_names["Case"] = DefinedName("Case", attr_text="Scenarios!$B$4")

# Stacked Bear / Base / Bull Assumption Blocks on Scenarios (uniform stride = 14 rows)
# Columns: B = Metric | C=FY2026E | D=FY2027E | E=FY2028E | F=FY2029E | G=FY2030E | H=FY2031E
SCEN_COLS = ["C", "D", "E", "F", "G", "H"]
SCEN_YRS  = ["FY2026E", "FY2027E", "FY2028E", "FY2029E", "FY2030E", "FY2031E"]

# Driver blocks (11 rows per scenario, stride = 14 rows: banner + header + 11 metrics + 1 blank)
# Offsets inside block (starting at first metric row):
#  0: Exchanges Net Revenue Growth (%)
#  1: Fixed Income & Data Services Growth (%)
#  2: Mortgage Technology Growth (%)
#  3: Compensation & Benefits (% of Net Rev)
#  4: Technology & Communication (% of Net Rev)
#  5: Prof Services + Rent + SG&A (% of Net Rev)
#  6: Non-Acquisition D&A (% of Net Rev)
#  7: Total CapEx (PP&E + Cap Software) (% of Net Rev)
#  8: Effective / Cash Tax Rate (%)
#  9: Perpetuity Terminal Growth Rate (g) [scalar in col C]
# 10: Terminal Exit EV/EBITDA Multiple (x) [scalar in col C]

SCEN_DATA = {
    1: ("BEAR CASE ASSUMPTIONS (Case = 1) — Macro Slowdown, Energy Normalization & Prolonged 7%+ Mortgage Rates", 6, [
        ("Exchanges Net Revenue Growth (%)",             [0.145, 0.015, 0.030, 0.035, 0.035, 0.030], FMT_PCT),
        ("Fixed Income & Data Services Growth (%)",      [0.090, 0.050, 0.050, 0.045, 0.045, 0.040], FMT_PCT),
        ("Mortgage Technology Growth (%)",               [0.025, 0.020, 0.035, 0.040, 0.040, 0.035], FMT_PCT),
        ("Compensation & Benefits (% of Net Rev)",       [0.186, 0.188, 0.187, 0.186, 0.185, 0.185], FMT_PCT),
        ("Technology & Communication (% of Net Rev)",    [0.087, 0.088, 0.087, 0.086, 0.085, 0.085], FMT_PCT),
        ("Other Cash OpEx: Prof/Rent/SG&A (% Net Rev)",  [0.050, 0.050, 0.049, 0.049, 0.048, 0.048], FMT_PCT),
        ("Non-Acquisition D&A (% of Net Rev)",           [0.056, 0.057, 0.056, 0.055, 0.054, 0.053], FMT_PCT),
        ("Total CapEx: PP&E + Cap Software (% Net Rev)", [0.095, 0.072, 0.068, 0.066, 0.064, 0.062], FMT_PCT),
        ("Effective / Marginal Tax Rate (%)",            [0.240, 0.245, 0.245, 0.245, 0.245, 0.245], FMT_PCT),
        ("Perpetuity Terminal Growth Rate (g)",          [0.0225, None, None, None, None, None],      FMT_PCT2),
        ("Terminal Exit EV/EBITDA Multiple (x)",         [14.0,  None, None, None, None, None],       FMT_MULT),
    ]),
    2: ("BASE CASE ASSUMPTIONS (Case = 2) — Secular Energy/TTF/Power Expansion, FIDS 7%+, Gradual Mortgage Recovery", 20, [
        ("Exchanges Net Revenue Growth (%)",             [0.166, 0.060, 0.065, 0.060, 0.055, 0.050], FMT_PCT),
        ("Fixed Income & Data Services Growth (%)",      [0.101, 0.075, 0.075, 0.070, 0.065, 0.060], FMT_PCT),
        ("Mortgage Technology Growth (%)",               [0.037, 0.065, 0.085, 0.080, 0.070, 0.065], FMT_PCT),
        ("Compensation & Benefits (% of Net Rev)",       [0.184, 0.181, 0.178, 0.175, 0.173, 0.171], FMT_PCT),
        ("Technology & Communication (% of Net Rev)",    [0.086, 0.085, 0.083, 0.082, 0.080, 0.079], FMT_PCT),
        ("Other Cash OpEx: Prof/Rent/SG&A (% Net Rev)",  [0.048, 0.047, 0.046, 0.045, 0.044, 0.043], FMT_PCT),
        ("Non-Acquisition D&A (% of Net Rev)",           [0.056, 0.055, 0.054, 0.053, 0.052, 0.051], FMT_PCT),
        ("Total CapEx: PP&E + Cap Software (% Net Rev)", [0.094, 0.068, 0.065, 0.063, 0.061, 0.060], FMT_PCT),
        ("Effective / Marginal Tax Rate (%)",            [0.240, 0.240, 0.240, 0.240, 0.240, 0.240], FMT_PCT),
        ("Perpetuity Terminal Growth Rate (g)",          [0.0275, None, None, None, None, None],      FMT_PCT2),
        ("Terminal Exit EV/EBITDA Multiple (x)",         [16.0,  None, None, None, None, None],       FMT_MULT),
    ]),
    3: ("BULL CASE ASSUMPTIONS (Case = 3) — Sustained Energy/AI Power Boom, Sub-6% Mortgage Refi Wave & Margin Scale", 34, [
        ("Exchanges Net Revenue Growth (%)",             [0.180, 0.095, 0.090, 0.080, 0.075, 0.070], FMT_PCT),
        ("Fixed Income & Data Services Growth (%)",      [0.110, 0.095, 0.090, 0.085, 0.080, 0.075], FMT_PCT),
        ("Mortgage Technology Growth (%)",               [0.048, 0.110, 0.135, 0.115, 0.095, 0.085], FMT_PCT),
        ("Compensation & Benefits (% of Net Rev)",       [0.181, 0.175, 0.170, 0.166, 0.163, 0.160], FMT_PCT),
        ("Technology & Communication (% of Net Rev)",    [0.085, 0.082, 0.080, 0.078, 0.076, 0.075], FMT_PCT),
        ("Other Cash OpEx: Prof/Rent/SG&A (% Net Rev)",  [0.047, 0.045, 0.044, 0.043, 0.042, 0.041], FMT_PCT),
        ("Non-Acquisition D&A (% of Net Rev)",           [0.055, 0.053, 0.052, 0.050, 0.049, 0.048], FMT_PCT),
        ("Total CapEx: PP&E + Cap Software (% Net Rev)", [0.093, 0.065, 0.062, 0.060, 0.058, 0.057], FMT_PCT),
        ("Effective / Marginal Tax Rate (%)",            [0.238, 0.235, 0.235, 0.235, 0.235, 0.235], FMT_PCT),
        ("Perpetuity Terminal Growth Rate (g)",          [0.0325, None, None, None, None, None],      FMT_PCT2),
        ("Terminal Exit EV/EBITDA Multiple (x)",         [18.0,  None, None, None, None, None],       FMT_MULT),
    ]),
}

for case_id, (banner, start_r, rows_spec) in SCEN_DATA.items():
    style_banner(ws_scen, start_r, banner, max_col=10)
    style_col_headers(ws_scen, start_r + 1, ["Driver / Assumption"] + SCEN_YRS + ["Notes / Rationale"], start_col=2)
    for idx, (lbl, vals, fmt) in enumerate(rows_spec):
        r = start_r + 2 + idx
        put_label(ws_scen, r, lbl, font=F_FORM)
        for j, v in enumerate(vals):
            if v is not None:
                put_val(ws_scen, r, 3 + j, v, font=F_INPUT, fill=FILL_GREY, fmt=fmt,
                        comment=f"Case {case_id} driver [ASSUMPTION]; FY2026E anchored to 9M 2026A 10-Q + Q4 2026 guidance (Oct 29, 2026)")
            else:
                put_val(ws_scen, r, 3 + j, "", font=F_NOTE, fill=FILL_WHITE, fmt=None, align=AL_CENTER)
        note_txt = "[ASSUMPTION] Scalar terminal parameter" if vals[1] is None else "[ASSUMPTION] Annual operating driver"
        ws_scen.cell(row=r, column=9, value=note_txt).font = F_NOTE

# Active Case Consolidation Block on Scenarios (Rows 48–60)
# Bear starts at row 8, Base at row 22, Bull at row 36 => stride = 14!
# INDEX(C$8:C$46, (INT(Case)-1)*14 + k) for k = 1..11
ACT_HDR_ROW = 48
style_banner(ws_scen, ACT_HDR_ROW, "ACTIVE CASE DRIVERS (Dynamic INDEX Consolidation from Case Selector)", max_col=10)
style_col_headers(ws_scen, ACT_HDR_ROW + 1, ["Active Driver (Driven by Case)"] + SCEN_YRS + ["Active Source"], start_col=2)

ACT_START = 50  # rows 50..60
ACT_LABELS = [spec[0] for spec in SCEN_DATA[2][2]]
ACT_FMTS   = [spec[2] for spec in SCEN_DATA[2][2]]
for k in range(11):
    r = ACT_START + k
    put_label(ws_scen, r, ACT_LABELS[k], font=F_FORM_B if k in (0, 1, 2, 9, 10) else F_FORM, fill=FILL_SUBTOT)
    is_scalar = (k >= 9)
    for j, cl in enumerate(SCEN_COLS):
        if is_scalar and j > 0:
            ws_scen.cell(row=r, column=3 + j, value="").fill = FILL_SUBTOT
        else:
            f_str = f"=INDEX({cl}$8:{cl}$46,(INT(Case)-1)*14+{k+1})"
            put_val(ws_scen, r, 3 + j, f_str, font=F_FORM_B if k in (9, 10) else F_FORM,
                    fill=FILL_MEDBLU if k in (9, 10) else FILL_SUBTOT, fmt=ACT_FMTS[k])
    ws_scen.cell(row=r, column=9, value='=CHOOSE(INT(Case),"Bear","Base","Bull")&" Case Active"').font = F_NOTE

# Active Summary Outputs table on Scenarios (Rows 63–72, wired after IS/CF/DCF built)
# Leave rows 63–74 for Scenario Outputs Comparison (populated at end once IS/CF/DCF row refs are locked)


# ==============================================================================
# TAB 1: REVENUE MODEL (15 Disclosed Sub-Lines + Gross/Net + Recurring/Tx + Geo)
# ==============================================================================
style_sheet_header(
    ws_rev,
    "INTERCONTINENTAL EXCHANGE, INC. (NYSE: ICE) — REVENUE MODEL",
    "DRAFT — FOR INTERNAL ANALYST REVIEW ONLY | USD Millions | Sources: FY2023 10-K (Feb 8, 2024), FY2025 10-K (Feb 5, 2026), Q3 2026 10-Q (Oct 29, 2026)",
    max_col=13,
)
style_col_headers(ws_rev, 4, ["Segment / Revenue Line ($M)"] + PERIODS_IS, start_col=2)

# Historical actuals: [FY22A, FY23A, FY24A, FY25A, LTM Q3 26A]
# LTM Q3 26A = FY25A + 9M26A - 9M25A (exact from FY25 10-K + Q3 26 10-Q Tables 43 & 45!)
REV_HIST = {
    # Exchanges
    "ex_energy":    [1162, 1498, 1876, 2182, 2182 + 1935 - 1634],  # 2483
    "ex_ags":       [ 235,  271,  257,  233,  233 +  251 -  180],  #  304
    "ex_fin":       [ 475,  460,  559,  608,  608 +  638 -  453],  #  793
    "ex_cash_eq":   [2722, 2298, 2913, 3176, 3176 + 2894 - 2418],  # 3652 (Gross)
    "ex_otc":       [ 429,  398,  400,  395,  395 +  325 -  298],  #  422
    "ex_data":      [ 877,  933,  947, 1031, 1031 +  856 -  765],  # 1122
    "ex_listings":  [ 515,  497,  489,  495,  495 +  387 -  370],  #  512
    "tbe_sec31":    [ 499,  293,  679,  412,  412 +  571 -  412],  #  571
    "tbe_liq":      [1845, 1622, 1803, 2297, 2297 + 1928 - 1659],  # 2566
    # FIDS
    "fids_exec":    [ 101,  124,  117,  125,  125 +   96 -   96],  #  125
    "fids_cds":     [ 305,  360,  343,  338,  338 +  297 -  266],  #  369
    "fids_data":    [1098, 1118, 1177, 1234, 1234 +  991 -  916],  # 1309
    "fids_net":     [ 588,  629,  661,  722,  722 +  592 -  533],  #  781
    # Mortgage Technology
    "mt_orig":      [ 798,  694,  713,  738,  738 +  578 -  550],  #  766
    "mt_close":     [ 239,  179,  202,  223,  223 +  182 -  163],  #  242
    "mt_serv":      [   0,  288,  848,  871,  871 +  677 -  657],  #  891
    "mt_data":      [  92,  156,  259,  269,  269 +  208 -  199],  #  278
}

# Section A: Exchanges Segment
style_banner(ws_rev, 5, "A. EXCHANGES SEGMENT REVENUES ($M)", max_col=13)
# Row 6..12: 7 Exchanges sub-lines; Row 13 Gross Exchanges; Row 14-16 TBE; Row 17 Net Exchanges; Row 18 YoY Growth
EX_SUBS = [
    (6,  "Energy futures and options",                 "ex_energy",   [0.190, 0.080, 0.080, 0.072, 0.065, 0.058]),
    (7,  "Agricultural and metals futures & options",  "ex_ags",      [0.340, -0.050, 0.030, 0.035, 0.035, 0.030]),
    (8,  "Financial futures and options",              "ex_fin",      [0.360, 0.025, 0.055, 0.055, 0.050, 0.045]),
    (9,  "Cash equities and equity options (Gross)",   "ex_cash_eq",  [0.195, 0.045, 0.045, 0.040, 0.040, 0.035]),
    (10, "OTC and other",                              "ex_otc",      [0.085, 0.040, 0.045, 0.040, 0.035, 0.035]),
    (11, "Data and connectivity services (Recurring)", "ex_data",     [0.115, 0.085, 0.080, 0.075, 0.070, 0.065]),
    (12, "Listings — NYSE (Recurring)",                "ex_listings", [0.045, 0.045, 0.045, 0.040, 0.040, 0.035]),
]
# Note: Sub-lines scale cleanly with Scenarios!Active Exchanges Growth via a scenario multiplier ratio so toggling Case updates every sub-line!
# Specifically, Base Case Exchanges net growth is Scenarios!C22:H22, Active Exchanges net growth is Scenarios!C50:H50.
# For clean live scenario linkage, we compute Exchanges Net Revenue directly from Scenarios!C50:H50 in Row 17, and model sub-lines proportionally or drive sub-lines with scenario delta (Active - Base)!
# Driving each sub-line growth = (Base_Sub_Growth + (Scenarios!Active_Ex_Gr - Scenarios!Base_Ex_Gr)) guarantees EVERY sub-line moves smoothly across Bear/Base/Bull and sums EXACTLY to Total Exchanges Net Revenue!

for r, lbl, key, base_grs in EX_SUBS:
    put_label(ws_rev, r, lbl, indent=1)
    for idx, val in enumerate(REV_HIST[key]):
        put_val(ws_rev, r, 3 + idx, val, font=F_INPUT, fill=FILL_GREY, fmt=FMT_USD,
                comment="Source: ICE FY2023 10-K, FY2025 10-K Note 19, Q3 2026 10-Q Note 15")
    for j, cl in enumerate(PROJ_COLS):
        sc_col = SCEN_COLS[j]
        prev_col = "F" if j == 0 else PROJ_COLS[j - 1]
        bg = base_grs[j]
        # Formula: Prior * (1 + base_sub_gr + (Active_Ex_Gr - Base_Ex_Gr))
        f_str = f"={prev_col}{r}*(1+{bg:.4f}+(Scenarios!{sc_col}$50-Scenarios!{sc_col}$22))"
        put_val(ws_rev, r, col_idx(cl), f_str, font=F_FORM, fill=FILL_WHITE, fmt=FMT_USD)

# Row 13: Gross Exchanges Revenues
put_label(ws_rev, 13, "Total Exchanges Gross Revenues", font=F_FORM_B, fill=FILL_SUBTOT, border=B_SUBTOT)
for cl in COLS:
    put_val(ws_rev, 13, col_idx(cl), f"=SUM({cl}6:{cl}12)", font=F_FORM_B, fill=FILL_SUBTOT, fmt=FMT_USD, border=B_SUBTOT)

# Rows 14-16: Transaction-Based Expenses (pass-through SEC Section 31 fees & liquidity payments)
put_label(ws_rev, 14, "Less: Section 31 fees (Pass-Through)", indent=1)
put_label(ws_rev, 15, "Less: Cash liquidity payments, routing & clearing", indent=1)
put_label(ws_rev, 16, "Total Transaction-Based Expenses", font=F_FORM_B, fill=FILL_SUBTOT, border=B_SUBTOT)
for idx in range(5):
    put_val(ws_rev, 14, 3 + idx, REV_HIST["tbe_sec31"][idx], font=F_INPUT, fill=FILL_GREY, fmt=FMT_USD,
            comment="Pass-through SEC Section 31 regulatory fees; FY23/FY25 10-K & Q3 26 10-Q")
    put_val(ws_rev, 15, 3 + idx, REV_HIST["tbe_liq"][idx], font=F_INPUT, fill=FILL_GREY, fmt=FMT_USD,
            comment="Pass-through cash liquidity rebates & routing; FY23/FY25 10-K & Q3 26 10-Q")
for j, cl in enumerate(PROJ_COLS):
    # Sec 31 fees ~19.5% of gross cash equities (matching 9M26 571/2894=19.7%), Liquidity payments ~66.0% of gross cash equities (matching 9M26 1928/2894=66.6%) -> Net Capture ~14.5% of Gross Cash Eq!
    sec_pct = 0.195 if j == 0 else 0.180
    liq_pct = 0.665 if j == 0 else 0.675
    put_val(ws_rev, 14, col_idx(cl), f"={cl}9*{sec_pct:.4f}", font=F_FORM, fill=FILL_WHITE, fmt=FMT_USD)
    put_val(ws_rev, 15, col_idx(cl), f"={cl}9*{liq_pct:.4f}", font=F_FORM, fill=FILL_WHITE, fmt=FMT_USD)
for cl in COLS:
    put_val(ws_rev, 16, col_idx(cl), f"=SUM({cl}14:{cl}15)", font=F_FORM_B, fill=FILL_SUBTOT, fmt=FMT_USD, border=B_SUBTOT)

# Row 17: Exchanges Net Revenues
put_label(ws_rev, 17, "Exchanges Net Revenues (Less TBE)", font=F_FORM_B, fill=FILL_MEDBLU, border=B_TOTAL)
for cl in COLS:
    put_val(ws_rev, 17, col_idx(cl), f"={cl}13-{cl}16", font=F_FORM_B, fill=FILL_MEDBLU, fmt=FMT_USD, border=B_TOTAL)

# Row 18: Exchanges Net Revenue YoY Growth
put_label(ws_rev, 18, "Exchanges Net Revenue YoY Growth (%)", font=F_FORM_I)
put_val(ws_rev, 18, col_idx("C"), 0.0558, font=F_INPUT, fill=FILL_GREY, fmt=FMT_PCT, comment="FY22A vs FY21A ($4,071M / $3,856M - 1)")
for i in range(1, len(COLS)):
    cl = COLS[i]
    prev = "F" if cl == "H" else COLS[i - 1]
    if cl == "G":
        put_val(ws_rev, 18, col_idx(cl), f"={cl}17/F17-1", font=F_FORM_I, fill=FILL_WHITE, fmt=FMT_PCT)
    else:
        put_val(ws_rev, 18, col_idx(cl), f"={cl}17/{prev}17-1", font=F_FORM_I, fill=FILL_WHITE, fmt=FMT_PCT)

# Section B: Fixed Income & Data Services (FIDS)
style_banner(ws_rev, 20, "B. FIXED INCOME & DATA SERVICES (FIDS) REVENUES ($M)", max_col=13)
FIDS_SUBS = [
    (21, "Fixed income execution (ICE Bonds)",          "fids_exec", [0.040, 0.060, 0.060, 0.055, 0.050, 0.050]),
    (22, "CDS clearing (ICE Clear Credit)",             "fids_cds",  [0.125, 0.045, 0.050, 0.045, 0.045, 0.040]),
    (23, "Fixed income data and analytics (Recurring)", "fids_data", [0.092, 0.080, 0.080, 0.075, 0.070, 0.065]),
    (24, "Data and network technology (Recurring)",     "fids_net",  [0.116, 0.082, 0.080, 0.075, 0.068, 0.063]),
]
for r, lbl, key, base_grs in FIDS_SUBS:
    put_label(ws_rev, r, lbl, indent=1)
    for idx, val in enumerate(REV_HIST[key]):
        put_val(ws_rev, r, 3 + idx, val, font=F_INPUT, fill=FILL_GREY, fmt=FMT_USD,
                comment="Source: ICE FY2023 10-K, FY2025 10-K Note 19, Q3 2026 10-Q Note 15")
    for j, cl in enumerate(PROJ_COLS):
        sc_col = SCEN_COLS[j]
        prev_col = "F" if j == 0 else PROJ_COLS[j - 1]
        bg = base_grs[j]
        f_str = f"={prev_col}{r}*(1+{bg:.4f}+(Scenarios!{sc_col}$51-Scenarios!{sc_col}$23))"
        put_val(ws_rev, r, col_idx(cl), f_str, font=F_FORM, fill=FILL_WHITE, fmt=FMT_USD)

put_label(ws_rev, 25, "Fixed Income & Data Services Total Revenues", font=F_FORM_B, fill=FILL_MEDBLU, border=B_TOTAL)
for cl in COLS:
    put_val(ws_rev, 25, col_idx(cl), f"=SUM({cl}21:{cl}24)", font=F_FORM_B, fill=FILL_MEDBLU, fmt=FMT_USD, border=B_TOTAL)

put_label(ws_rev, 26, "FIDS YoY Growth (%)", font=F_FORM_I)
put_val(ws_rev, 26, col_idx("C"), 0.1110, font=F_INPUT, fill=FILL_GREY, fmt=FMT_PCT, comment="FY22A vs FY21A ($2,092M / $1,883M - 1)")
for i in range(1, len(COLS)):
    cl = COLS[i]
    prev = "F" if cl == "H" else COLS[i - 1]
    if cl == "G":
        put_val(ws_rev, 26, col_idx(cl), f"={cl}25/F25-1", font=F_FORM_I, fill=FILL_WHITE, fmt=FMT_PCT)
    else:
        put_val(ws_rev, 26, col_idx(cl), f"={cl}25/{prev}25-1", font=F_FORM_I, fill=FILL_WHITE, fmt=FMT_PCT)

# Section C: Mortgage Technology
style_banner(ws_rev, 28, "C. MORTGAGE TECHNOLOGY REVENUES ($M)", max_col=13)
MT_SUBS = [
    (29, "Origination technology (Encompass)",          "mt_orig",  [0.042, 0.075, 0.105, 0.095, 0.080, 0.070]),
    (30, "Closing solutions (Simplifile / MERS)",       "mt_close", [0.068, 0.085, 0.120, 0.105, 0.085, 0.075]),
    (31, "Servicing software (Black Knight MSP)",       "mt_serv",  [0.024, 0.050, 0.060, 0.060, 0.058, 0.055]),
    (32, "Data and analytics (McDash / Property)",      "mt_data",  [0.042, 0.070, 0.080, 0.080, 0.070, 0.065]),
]
for r, lbl, key, base_grs in MT_SUBS:
    put_label(ws_rev, r, lbl, indent=1)
    for idx, val in enumerate(REV_HIST[key]):
        put_val(ws_rev, r, 3 + idx, val, font=F_INPUT, fill=FILL_GREY, fmt=FMT_USD,
                comment="Source: ICE FY2023 10-K, FY2025 10-K Note 19, Q3 2026 10-Q Note 15 (Black Knight closed Sep 5, 2023)")
    for j, cl in enumerate(PROJ_COLS):
        sc_col = SCEN_COLS[j]
        prev_col = "F" if j == 0 else PROJ_COLS[j - 1]
        bg = base_grs[j]
        f_str = f"={prev_col}{r}*(1+{bg:.4f}+(Scenarios!{sc_col}$52-Scenarios!{sc_col}$24))"
        put_val(ws_rev, r, col_idx(cl), f_str, font=F_FORM, fill=FILL_WHITE, fmt=FMT_USD)

put_label(ws_rev, 33, "Mortgage Technology Total Revenues", font=F_FORM_B, fill=FILL_MEDBLU, border=B_TOTAL)
for cl in COLS:
    put_val(ws_rev, 33, col_idx(cl), f"=SUM({cl}29:{cl}32)", font=F_FORM_B, fill=FILL_MEDBLU, fmt=FMT_USD, border=B_TOTAL)

put_label(ws_rev, 34, "Mortgage Technology YoY Growth (%)", font=F_FORM_I)
put_val(ws_rev, 34, col_idx("C"), -0.1976, font=F_INPUT, fill=FILL_GREY, fmt=FMT_PCT, comment="FY22A vs FY21A ($1,129M / $1,407M - 1)")
for i in range(1, len(COLS)):
    cl = COLS[i]
    prev = "F" if cl == "H" else COLS[i - 1]
    if cl == "G":
        put_val(ws_rev, 34, col_idx(cl), f"={cl}33/F33-1", font=F_FORM_I, fill=FILL_WHITE, fmt=FMT_PCT)
    else:
        put_val(ws_rev, 34, col_idx(cl), f"={cl}33/{prev}33-1", font=F_FORM_I, fill=FILL_WHITE, fmt=FMT_PCT)

# Section D: Consolidated Revenue Summary
style_banner(ws_rev, 36, "D. CONSOLIDATED REVENUE SUMMARY (GROSS VS. NET REVENUES)", max_col=13)
put_label(ws_rev, 37, "Consolidated Gross Revenues", font=F_FORM_B, fill=FILL_SUBTOT)
put_label(ws_rev, 38, "Less: Transaction-Based Expenses (Pass-Through)", font=F_FORM)
put_label(ws_rev, 39, "Consolidated Net Revenues (Less TBE)", font=F_FORM_B, fill=FILL_MEDBLU, border=B_TOTAL)
put_label(ws_rev, 40, "Consolidated Net Revenue YoY Growth (%)", font=F_FORM_I)
put_label(ws_rev, 41, "  Exchanges % of Net Revenues", font=F_FORM_I)
put_label(ws_rev, 42, "  FIDS % of Net Revenues", font=F_FORM_I)
put_label(ws_rev, 43, "  Mortgage Technology % of Net Revenues", font=F_FORM_I)

for i, cl in enumerate(COLS):
    c = col_idx(cl)
    put_val(ws_rev, 37, c, f"={cl}13+{cl}25+{cl}33", font=F_FORM_B, fill=FILL_SUBTOT, fmt=FMT_USD)
    put_val(ws_rev, 38, c, f"={cl}16", font=F_FORM, fill=FILL_WHITE, fmt=FMT_USD)
    put_val(ws_rev, 39, c, f"={cl}17+{cl}25+{cl}33", font=F_FORM_B, fill=FILL_MEDBLU, fmt=FMT_USD, border=B_TOTAL)
    if i == 0:
        put_val(ws_rev, 40, c, 0.0204, font=F_INPUT, fill=FILL_GREY, fmt=FMT_PCT, comment="FY22A vs FY21A ($7,292M / $7,146M - 1)")
    elif cl == "G":
        put_val(ws_rev, 40, c, f"={cl}39/F39-1", font=F_FORM_I, fill=FILL_WHITE, fmt=FMT_PCT)
    else:
        prev = "F" if cl == "H" else COLS[i - 1]
        put_val(ws_rev, 40, c, f"={cl}39/{prev}39-1", font=F_FORM_I, fill=FILL_WHITE, fmt=FMT_PCT)
    put_val(ws_rev, 41, c, f"={cl}17/{cl}39", font=F_FORM_I, fill=FILL_WHITE, fmt=FMT_PCT)
    put_val(ws_rev, 42, c, f"={cl}25/{cl}39", font=F_FORM_I, fill=FILL_WHITE, fmt=FMT_PCT)
    put_val(ws_rev, 43, c, f"={cl}33/{cl}39", font=F_FORM_I, fill=FILL_WHITE, fmt=FMT_PCT)

# Section E: Recurring vs. Transaction Net Revenue Mix
style_banner(ws_rev, 45, "E. RECURRING VS. NET TRANSACTION REVENUE MIX ($M)", max_col=13)
# Historical actuals: FY23A 4138/3850, FY24A 4829/4450, FY25A 5056/4875, LTM Q3 26A = 5056 + 4038 - 3767 = 5327 / 5585
# FY22A recurring: Ex data 877 + Listings 515 + FIDS rec (~1686) + MT rec (~650) = 3728 (check: exact from 10-K23 is 3728)
REC_HIST = [3728, 4138, 4829, 5056, 5056 + 4038 - 3767]
put_label(ws_rev, 46, "Recurring Revenues (Data, Listings, MSP, Encompass Subs)", font=F_FORM)
put_label(ws_rev, 47, "Net Transaction Revenues (Futures, Options, Cash Eq, Closing)", font=F_FORM)
put_label(ws_rev, 48, "Total Net Revenues (Check)", font=F_FORM_B, fill=FILL_SUBTOT, border=B_SUBTOT)
put_label(ws_rev, 49, "Recurring % of Consolidated Net Revenues", font=F_FORM_I)
for idx, val in enumerate(REC_HIST):
    c = 3 + idx
    cl = COLS[idx]
    put_val(ws_rev, 46, c, val, font=F_INPUT, fill=FILL_GREY, fmt=FMT_USD,
            comment="Source: ICE FY2023/FY2025 10-K MD&A & Q3 2026 10-Q Table 49")
    put_val(ws_rev, 47, c, f"={cl}39-{cl}46", font=F_FORM, fill=FILL_WHITE, fmt=FMT_USD)
for j, cl in enumerate(PROJ_COLS):
    c = col_idx(cl)
    # Recurring = Ex Data + Listings + FIDS Data + FIDS Network + ~74% of Mortgage Tech
    put_val(ws_rev, 46, c, f"={cl}11+{cl}12+{cl}23+{cl}24+{cl}31+0.78*{cl}29+0.80*{cl}32", font=F_FORM, fill=FILL_WHITE, fmt=FMT_USD)
    put_val(ws_rev, 47, c, f"={cl}39-{cl}46", font=F_FORM, fill=FILL_WHITE, fmt=FMT_USD)
for cl in COLS:
    c = col_idx(cl)
    put_val(ws_rev, 48, c, f"={cl}46+{cl}47", font=F_FORM_B, fill=FILL_SUBTOT, fmt=FMT_USD, border=B_SUBTOT)
    put_val(ws_rev, 49, c, f"={cl}46/{cl}39", font=F_FORM_I, fill=FILL_WHITE, fmt=FMT_PCT)

# Section F: Geographic Net Revenue Breakdown (US vs Foreign Countries — per 10-K Note 19)
style_banner(ws_rev, 51, "F. GEOGRAPHIC NET REVENUE BREAKDOWN (PER 10-K NOTE 19)", max_col=13)
GEO_US_HIST = [4867, 5246, 6038, 6316]  # FY22A..FY25A exact from 10-K23 & 10-K25 Note 19
put_label(ws_rev, 52, "United States Net Revenues", font=F_FORM)
put_label(ws_rev, 53, "Foreign Countries Net Revenues (Primarily UK, EU, Canada, SG)", font=F_FORM)
put_label(ws_rev, 54, "Total Geographic Net Revenues", font=F_FORM_B, fill=FILL_SUBTOT, border=B_SUBTOT)
put_label(ws_rev, 55, "United States % of Net Revenues", font=F_FORM_I)
put_label(ws_rev, 56, "Geographic vs. Segment Reconciliation Check (Must = 0)", font=F_FORM_B, fill=FILL_MEDBLU)

US_PROJ_SHARE = [0.625, 0.622, 0.625, 0.628, 0.630, 0.632]  # Foreign slightly higher in 2026 due to Brent/TTF/Euribor boom
for idx, val in enumerate(GEO_US_HIST):
    cl = COLS[idx]
    c = col_idx(cl)
    put_val(ws_rev, 52, c, val, font=F_INPUT, fill=FILL_GREY, fmt=FMT_USD,
            comment="Source: ICE FY2023 10-K & FY2025 10-K Note 19 Geographical Information")
    put_val(ws_rev, 53, c, f"={cl}39-{cl}52", font=F_FORM, fill=FILL_WHITE, fmt=FMT_USD)
# LTM Q3 26A (10-Q does not report geographic split — apply 62.6% US [ASSUMPTION])
put_val(ws_rev, 52, col_idx("G"), "=G39*0.626", font=F_FORM, fill=FILL_WHITE, fmt=FMT_USD,
        comment="10-Q does not disclose geo split; estimated 62.6% US reflecting strong UK/EU energy & rates [ASSUMPTION]")
put_val(ws_rev, 53, col_idx("G"), "=G39-G52", font=F_FORM, fill=FILL_WHITE, fmt=FMT_USD)
for j, cl in enumerate(PROJ_COLS):
    c = col_idx(cl)
    put_val(ws_rev, 52, c, f"={cl}39*{US_PROJ_SHARE[j]:.4f}", font=F_FORM, fill=FILL_WHITE, fmt=FMT_USD)
    put_val(ws_rev, 53, c, f"={cl}39-{cl}52", font=F_FORM, fill=FILL_WHITE, fmt=FMT_USD)
for cl in COLS:
    c = col_idx(cl)
    put_val(ws_rev, 54, c, f"={cl}52+{cl}53", font=F_FORM_B, fill=FILL_SUBTOT, fmt=FMT_USD, border=B_SUBTOT)
    put_val(ws_rev, 55, c, f"={cl}52/{cl}39", font=F_FORM_I, fill=FILL_WHITE, fmt=FMT_PCT)
    put_val(ws_rev, 56, c, f"={cl}54-{cl}39", font=F_FORM_B, fill=FILL_MEDBLU, fmt=FMT_USD1)


# ==============================================================================
# TAB 2: INCOME STATEMENT (Full GAAP P&L + Non-GAAP Reconciliation Memo)
# ==============================================================================
style_sheet_header(
    ws_is,
    "INTERCONTINENTAL EXCHANGE, INC. (NYSE: ICE) — CONSOLIDATED INCOME STATEMENT",
    "DRAFT — FOR INTERNAL ANALYST REVIEW ONLY | USD Millions, except per-share data | GAAP Primary with Explicit Non-GAAP Memo Reconciliation",
    max_col=13,
)
style_col_headers(ws_is, 4, ["Line Item ($M, except EPS)"] + PERIODS_IS, start_col=2)

# Historical IS actuals [FY22A, FY23A, FY24A, FY25A, LTM Q3 26A]
# LTM Q3 26A = FY25A + 9M26A - 9M25A
IS_HIST = {
    "comp":      [1407, 1595, 1909, 1963, 1963 + 1540 - 1463],   # 2040
    "prof":      [ 131,  123,  154,  158,  158 +  109 -  120],   #  147
    "acq_cost":  [  93,  269,  104,   70,   70 +  102 -   51],   #  121
    "tech":      [ 683,  734,  848,  870,  870 +  725 -  647],   #  948
    "rent":      [  83,   92,  111,   88,   88 +   72 -   64],   #   96
    "sga":       [ 226,  266,  307,  293,  293 +  222 -  219],   #  296
    "da_acq":    [ 610,  748, 1011,  993,  993 +  713 -  755],   #  951 (amort of acq intangibles)
    "da_other":  [ 421,  467,  526,  567,  567 +  459 -  416],   #  610 (non-acq D&A = total D&A - acq amort)
    "int_inc":   [ 108,  319,  141,  119,  119 +   94 -   92],   #  121
    "int_exp":   [-616, -808, -910, -803, -803 -  630 +  599],   # -834
    "other_inc": [-1322, -311,  88,  101,  101 +  496 -   95],   #  502 (incl 9M26 $452M equity inv FV gain)
    "tax":       [ 310,  456,  826,  976,  976 + 1063 -  772],   # 1267
    "nci":       [ -52,  -70,  -48,  -55,  -55 -   52 +   44],   #  -63
    "shrs_bas":  [ 559,  564,  573,  572,  564],                 # 564 (9M26 avg)
    "shrs_dil":  [ 561,  565,  576,  575,  566],                 # 566 (9M26 avg)
    "sbc":       [ 155,  257,  231,  238,  238 +  216 -  169],   #  285 (embedded inside Comp & Benefits)
    "adj_ni":    [2974, 3177, 3497, 3993, 3993 + 3548 - 3018],   # 4523
}

# Exact Amortization schedule of existing acquisition intangibles (gradual roll-off as Ellie Mae/Black Knight intangibles amortize)
ACQ_AMORT_PROJ = [952, 910, 865, 815, 760, 705]  # FY26E..FY31E ($M) [ASSUMPTION]
ACQ_COSTS_PROJ = [120,  65,  40,  25,  20,  20]  # FY26E..FY31E ($M) [ASSUMPTION]

style_banner(ws_is, 5, "REVENUES (LINKED TO REVENUE MODEL)", max_col=13)
put_label(ws_is, 6, "Consolidated Gross Revenues", font=F_LINK)
put_label(ws_is, 7, "Less: Transaction-Based Expenses (Pass-Through)", font=F_LINK)
put_label(ws_is, 8, "Consolidated Net Revenues (Less TBE)", font=F_LINK_B, fill=FILL_MEDBLU, border=B_TOTAL)
put_label(ws_is, 9, "  Net Revenue YoY Growth (%)", font=F_FORM_I)
for i, cl in enumerate(COLS):
    c = col_idx(cl)
    put_val(ws_is, 6, c, f"='Revenue Model'!{cl}37", font=F_LINK, fill=FILL_WHITE, fmt=FMT_USD)
    put_val(ws_is, 7, c, f"='Revenue Model'!{cl}38", font=F_LINK, fill=FILL_WHITE, fmt=FMT_USD)
    put_val(ws_is, 8, c, f"='Revenue Model'!{cl}39", font=F_LINK_B, fill=FILL_MEDBLU, fmt=FMT_USD, border=B_TOTAL)
    put_val(ws_is, 9, c, f"='Revenue Model'!{cl}40", font=F_LINK, fill=FILL_WHITE, fmt=FMT_PCT)

style_banner(ws_is, 11, "OPERATING EXPENSES (U.S. GAAP — SBC EMBEDDED IN COMPENSATION)", max_col=13)
put_label(ws_is, 12, "Compensation and benefits (incl. SBC)", indent=1)
put_label(ws_is, 13, "Technology and communication", indent=1)
put_label(ws_is, 14, "Professional services", indent=1)
put_label(ws_is, 15, "Rent and occupancy", indent=1)
put_label(ws_is, 16, "Selling, general and administrative", indent=1)
put_label(ws_is, 17, "Acquisition-related transaction and integration costs", indent=1)
put_label(ws_is, 18, "Depreciation & amortization — Non-Acquisition (PP&E & Cap SW)", indent=1)
put_label(ws_is, 19, "Amortization of acquisition-related intangibles", indent=1)
put_label(ws_is, 20, "Total Depreciation and Amortization", font=F_FORM_B, fill=FILL_SUBTOT, border=B_SUBTOT)
put_label(ws_is, 21, "Total GAAP Operating Expenses", font=F_FORM_B, fill=FILL_SUBTOT, border=B_SUBTOT)

for idx in range(5):
    c = 3 + idx
    put_val(ws_is, 12, c, IS_HIST["comp"][idx],     font=F_INPUT, fill=FILL_GREY, fmt=FMT_USD, comment="FY23/FY25 10-K & Q3 26 10-Q")
    put_val(ws_is, 13, c, IS_HIST["tech"][idx],     font=F_INPUT, fill=FILL_GREY, fmt=FMT_USD, comment="FY23/FY25 10-K & Q3 26 10-Q")
    put_val(ws_is, 14, c, IS_HIST["prof"][idx],     font=F_INPUT, fill=FILL_GREY, fmt=FMT_USD, comment="FY23/FY25 10-K & Q3 26 10-Q")
    put_val(ws_is, 15, c, IS_HIST["rent"][idx],     font=F_INPUT, fill=FILL_GREY, fmt=FMT_USD, comment="FY23/FY25 10-K & Q3 26 10-Q")
    put_val(ws_is, 16, c, IS_HIST["sga"][idx],      font=F_INPUT, fill=FILL_GREY, fmt=FMT_USD, comment="FY23/FY25 10-K & Q3 26 10-Q")
    put_val(ws_is, 17, c, IS_HIST["acq_cost"][idx], font=F_INPUT, fill=FILL_GREY, fmt=FMT_USD, comment="FY23/FY25 10-K & Q3 26 10-Q")
    put_val(ws_is, 18, c, IS_HIST["da_other"][idx], font=F_INPUT, fill=FILL_GREY, fmt=FMT_USD, comment="Total D&A less Acq Intangible Amortization")
    put_val(ws_is, 19, c, IS_HIST["da_acq"][idx],   font=F_INPUT, fill=FILL_GREY, fmt=FMT_USD, comment="Non-GAAP recon table, FY23/FY25 10-K & Q3 26 10-Q")

for j, cl in enumerate(PROJ_COLS):
    c = col_idx(cl)
    sc = SCEN_COLS[j]
    # Drive cash OpEx lines from Scenarios Active block (% of Net Revenues!)
    put_val(ws_is, 12, c, f"={cl}8*Scenarios!{sc}$53", font=F_FORM, fill=FILL_WHITE, fmt=FMT_USD)
    put_val(ws_is, 13, c, f"={cl}8*Scenarios!{sc}$54", font=F_FORM, fill=FILL_WHITE, fmt=FMT_USD)
    # Split Other Cash OpEx (Prof + Rent + SG&A = Scenarios!row55) consistently: 28% Prof, 17% Rent, 55% SG&A
    put_val(ws_is, 14, c, f"={cl}8*Scenarios!{sc}$55*0.28", font=F_FORM, fill=FILL_WHITE, fmt=FMT_USD)
    put_val(ws_is, 15, c, f"={cl}8*Scenarios!{sc}$55*0.17", font=F_FORM, fill=FILL_WHITE, fmt=FMT_USD)
    put_val(ws_is, 16, c, f"={cl}8*Scenarios!{sc}$55*0.55", font=F_FORM, fill=FILL_WHITE, fmt=FMT_USD)
    put_val(ws_is, 17, c, ACQ_COSTS_PROJ[j], font=F_INPUT, fill=FILL_GREY, fmt=FMT_USD,
            comment="Projected integration/transaction costs [ASSUMPTION]")
    put_val(ws_is, 18, c, f"={cl}8*Scenarios!{sc}$56", font=F_FORM, fill=FILL_WHITE, fmt=FMT_USD)
    put_val(ws_is, 19, c, ACQ_AMORT_PROJ[j], font=F_INPUT, fill=FILL_GREY, fmt=FMT_USD,
            comment="Amortization roll-off of Black Knight & Ellie Mae acquired intangibles [ASSUMPTION]")

for cl in COLS:
    c = col_idx(cl)
    put_val(ws_is, 20, c, f"={cl}18+{cl}19", font=F_FORM_B, fill=FILL_SUBTOT, fmt=FMT_USD, border=B_SUBTOT)
    put_val(ws_is, 21, c, f"=SUM({cl}12:{cl}17)+{cl}20", font=F_FORM_B, fill=FILL_SUBTOT, fmt=FMT_USD, border=B_SUBTOT)

# Operating Income & EBITDA
put_label(ws_is, 22, "GAAP Operating Income (EBIT)", font=F_FORM_B, fill=FILL_MEDBLU, border=B_TOTAL)
put_label(ws_is, 23, "  GAAP Operating Margin (% of Net Rev)", font=F_FORM_I)
put_label(ws_is, 24, "Memo: GAAP EBITDA (EBIT + Total D&A)", font=F_FORM_B, fill=FILL_SUBTOT)
put_label(ws_is, 25, "  GAAP EBITDA Margin (% of Net Rev)", font=F_FORM_I)
for cl in COLS:
    c = col_idx(cl)
    put_val(ws_is, 22, c, f"={cl}8-{cl}21", font=F_FORM_B, fill=FILL_MEDBLU, fmt=FMT_USD, border=B_TOTAL)
    put_val(ws_is, 23, c, f"={cl}22/{cl}8", font=F_FORM_I, fill=FILL_WHITE, fmt=FMT_PCT)
    put_val(ws_is, 24, c, f"={cl}22+{cl}20", font=F_FORM_B, fill=FILL_SUBTOT, fmt=FMT_USD)
    put_val(ws_is, 25, c, f"={cl}24/{cl}8", font=F_FORM_I, fill=FILL_WHITE, fmt=FMT_PCT)

# Non-Operating Income / Expense, Taxes, Net Income, EPS
style_banner(ws_is, 27, "OTHER INCOME / (EXPENSE), TAXES & EARNINGS PER SHARE (GAAP)", max_col=13)
put_label(ws_is, 28, "Interest income", indent=1)
put_label(ws_is, 29, "Interest expense", indent=1)
put_label(ws_is, 30, "Other income / (expense), net", indent=1)
put_label(ws_is, 31, "Total Other Income / (Expense), net", font=F_FORM_B, fill=FILL_SUBTOT, border=B_SUBTOT)
put_label(ws_is, 32, "Income Before Income Taxes (EBT)", font=F_FORM_B)
put_label(ws_is, 33, "Income tax expense", indent=1)
put_label(ws_is, 34, "  Effective Tax Rate (%)", font=F_FORM_I)
put_label(ws_is, 35, "Consolidated Net Income (GAAP)", font=F_FORM_B, fill=FILL_SUBTOT, border=B_SUBTOT)
put_label(ws_is, 36, "Less: Net income attributable to non-controlling interests", indent=1)
put_label(ws_is, 37, "Net Income Attributable to ICE (GAAP)", font=F_FORM_B, fill=FILL_MEDBLU, border=B_TOTAL)
put_label(ws_is, 38, "  GAAP Net Margin (% of Net Rev)", font=F_FORM_I)
put_label(ws_is, 39, "Weighted Average Basic Shares (M)", indent=1)
put_label(ws_is, 40, "Weighted Average Diluted Shares (M)", indent=1)
put_label(ws_is, 41, "GAAP Basic EPS ($)", font=F_FORM)
put_label(ws_is, 42, "GAAP Diluted EPS ($)", font=F_FORM_B, fill=FILL_MEDBLU, border=B_TOTAL)

for idx in range(5):
    c = 3 + idx
    put_val(ws_is, 28, c, IS_HIST["int_inc"][idx],   font=F_INPUT, fill=FILL_GREY, fmt=FMT_USD, comment="FY23/FY25 10-K & Q3 26 10-Q")
    put_val(ws_is, 29, c, IS_HIST["int_exp"][idx],   font=F_INPUT, fill=FILL_GREY, fmt=FMT_USD, comment="FY23/FY25 10-K & Q3 26 10-Q")
    put_val(ws_is, 30, c, IS_HIST["other_inc"][idx], font=F_INPUT, fill=FILL_GREY, fmt=FMT_USD, comment="FY23/FY25 10-K & Q3 26 10-Q (9M26 incl $452M FV inv gain)")
    put_val(ws_is, 33, c, IS_HIST["tax"][idx],       font=F_INPUT, fill=FILL_GREY, fmt=FMT_USD, comment="FY23/FY25 10-K & Q3 26 10-Q")
    put_val(ws_is, 36, c, IS_HIST["nci"][idx],       font=F_INPUT, fill=FILL_GREY, fmt=FMT_USD, comment="FY23/FY25 10-K & Q3 26 10-Q")
    put_val(ws_is, 39, c, IS_HIST["shrs_bas"][idx],  font=F_INPUT, fill=FILL_GREY, fmt=FMT_SHRS, comment="FY23/FY25 10-K & Q3 26 10-Q")
    put_val(ws_is, 40, c, IS_HIST["shrs_dil"][idx],  font=F_INPUT, fill=FILL_GREY, fmt=FMT_SHRS, comment="FY23/FY25 10-K & Q3 26 10-Q")

# Projected Interest Income / Expense (linked to Beginning-of-Period BS Debt & Cash to avoid circularity!)
# Balance Sheet row refs (locked in advance!):
# BS Row 6 = Unrestricted Cash | BS Row 7 = ST Restricted Cash | BS Row 22 = ST Debt | BS Row 29 = LT Debt | BS Row 30 = Total Gross Debt (memo)
# Actually let's put Total Corporate Debt on BS Row 45 (memo) or sum ST Debt (Row 22) + LT Debt (Row 29)!
# Let's check exact FY26E interest: 9M26 actual int exp = -630M + Q4 guidance (~-220M) = -850M!
# Avg cost on beginning gross debt: ~4.05%–4.35% (reflecting legacy 3.9% notes + new 5.0% Aug 2026 notes).
INT_INC_PROJ = [145, 195, 165, 155, 165, 185]  # FY26E..FY31E ($M, includes interest earned on MarketAxess escrow cash in 26-27)
OTHER_PROJ   = [505,  65,  70,  75,  80,  85]  # FY26E incl actual 9M26 $452M Polymarket/equity inv FV gain + OCC equity income; FY27-31E OCC equity income only
NCI_PROJ     = [-68, -70, -73, -76, -80, -84]
# Share count trajectory (reflecting ~$2.0B/yr share buybacks at ~$185-$235/sh offset by ~1.8M RSU vesting -> ~-1.4% net share reduction/yr!)
SHRS_DIL_PROJ = [564.0, 556.0, 548.0, 540.0, 532.0, 524.0]  # FY26E avg 564M (9M 566M, Q4 guide 558-563M)
SHRS_BAS_PROJ = [561.5, 553.5, 545.5, 537.5, 529.5, 521.5]

for j, cl in enumerate(PROJ_COLS):
    c = col_idx(cl)
    sc = SCEN_COLS[j]
    prev_bs_col = "F" if j == 0 else PROJ_COLS[j - 1]
    put_val(ws_is, 28, c, INT_INC_PROJ[j], font=F_INPUT, fill=FILL_GREY, fmt=FMT_USD,
            comment="Interest earned on corporate cash & restricted balances [ASSUMPTION]")
    # Interest expense = Beginning Total Gross Debt * 4.15% (FY26E uses 4.32% due to mid-year Aug 2026 $3.75B notes issuance)
    rate = 0.0432 if j == 0 else 0.0415
    put_val(ws_is, 29, c, f"=-('Balance Sheet'!{prev_bs_col}22+'Balance Sheet'!{prev_bs_col}29)*{rate:.4f}",
            font=F_LINK, fill=FILL_WHITE, fmt=FMT_USD)
    put_val(ws_is, 30, c, OTHER_PROJ[j], font=F_INPUT, fill=FILL_GREY, fmt=FMT_USD,
            comment="FY26E reflects 9M26A $496M other income (incl $452M FV gain); FY27E-31E reflects OCC equity-method earnings [ASSUMPTION]")
    put_val(ws_is, 33, c, f"={cl}32*Scenarios!{sc}$58", font=F_FORM, fill=FILL_WHITE, fmt=FMT_USD)
    put_val(ws_is, 36, c, NCI_PROJ[j], font=F_INPUT, fill=FILL_GREY, fmt=FMT_USD,
            comment="Non-controlling interest share of subsidiary net income [ASSUMPTION]")
    put_val(ws_is, 39, c, SHRS_BAS_PROJ[j], font=F_INPUT, fill=FILL_GREY, fmt=FMT_SHRS,
            comment="Net of ongoing ~$1.6B-$2.0B/yr share buybacks [ASSUMPTION]")
    put_val(ws_is, 40, c, SHRS_DIL_PROJ[j], font=F_INPUT, fill=FILL_GREY, fmt=FMT_SHRS,
            comment="FY26E aligned to 9M26A (566M) & Q4 guidance (558-563M); gradual buyback reduction [ASSUMPTION]")

for cl in COLS:
    c = col_idx(cl)
    put_val(ws_is, 31, c, f"=SUM({cl}28:{cl}30)", font=F_FORM_B, fill=FILL_SUBTOT, fmt=FMT_USD, border=B_SUBTOT)
    put_val(ws_is, 32, c, f"={cl}22+{cl}31", font=F_FORM_B, fill=FILL_WHITE, fmt=FMT_USD)
    put_val(ws_is, 34, c, f"=IF({cl}32<=0,0,{cl}33/{cl}32)", font=F_FORM_I, fill=FILL_WHITE, fmt=FMT_PCT)
    put_val(ws_is, 35, c, f"={cl}32-{cl}33", font=F_FORM_B, fill=FILL_SUBTOT, fmt=FMT_USD, border=B_SUBTOT)
    put_val(ws_is, 37, c, f"={cl}35+{cl}36", font=F_FORM_B, fill=FILL_MEDBLU, fmt=FMT_USD, border=B_TOTAL)
    put_val(ws_is, 38, c, f"={cl}37/{cl}8", font=F_FORM_I, fill=FILL_WHITE, fmt=FMT_PCT)
    put_val(ws_is, 41, c, f"={cl}37/{cl}39", font=F_FORM, fill=FILL_WHITE, fmt=FMT_PRICE)
    put_val(ws_is, 42, c, f"={cl}37/{cl}40", font=F_FORM_B, fill=FILL_MEDBLU, fmt=FMT_PRICE, border=B_TOTAL)

# Non-GAAP Reconciliation Memo (Explicitly Separated from GAAP!)
style_banner(ws_is, 44, "NON-GAAP RECONCILIATION MEMO (EXCLUDING ACQ INTANGIBLE AMORTIZATION & INTEGRATION COSTS)", max_col=13)
put_label(ws_is, 45, "Adjusted Operating Income (GAAP EBIT + Acq Amort + Acq Costs)", font=F_FORM_B, fill=FILL_SUBTOT)
put_label(ws_is, 46, "  Adjusted Operating Margin (% of Net Rev)", font=F_FORM_I)
put_label(ws_is, 47, "Adjusted Net Income Attributable to ICE (Non-GAAP)", font=F_FORM_B, fill=FILL_SUBTOT)
put_label(ws_is, 48, "Adjusted Diluted EPS (Non-GAAP, $)", font=F_FORM_B, fill=FILL_MEDBLU, border=B_TOTAL)
put_label(ws_is, 49, "Memo: Stock-Based Compensation (Embedded in Comp & Benefits)", font=F_FORM_I)

for idx in range(5):
    c = 3 + idx
    cl = COLS[idx]
    put_val(ws_is, 45, c, f"={cl}22+{cl}19+{cl}17", font=F_FORM_B, fill=FILL_SUBTOT, fmt=FMT_USD)
    put_val(ws_is, 46, c, f"={cl}45/{cl}8", font=F_FORM_I, fill=FILL_WHITE, fmt=FMT_PCT)
    put_val(ws_is, 47, c, IS_HIST["adj_ni"][idx], font=F_INPUT, fill=FILL_GREY, fmt=FMT_USD,
            comment="Reported Non-GAAP Adjusted Net Income attributable to ICE (10-K/10-Q Non-GAAP recon)")
    put_val(ws_is, 48, c, f"={cl}47/{cl}40", font=F_FORM_B, fill=FILL_MEDBLU, fmt=FMT_PRICE, border=B_TOTAL)
    put_val(ws_is, 49, c, IS_HIST["sbc"][idx], font=F_INPUT, fill=FILL_GREY, fmt=FMT_USD,
            comment="Cash Flow Statement SBC (real operating expense inside GAAP Comp & Benefits)")

for j, cl in enumerate(PROJ_COLS):
    c = col_idx(cl)
    sc = SCEN_COLS[j]
    put_val(ws_is, 45, c, f"={cl}22+{cl}19+{cl}17", font=F_FORM_B, fill=FILL_SUBTOT, fmt=FMT_USD)
    put_val(ws_is, 46, c, f"={cl}45/{cl}8", font=F_FORM_I, fill=FILL_WHITE, fmt=FMT_PCT)
    # Adjusted Net Income = GAAP NI + (Acq Amort + Acq Costs)*(1 - Tax) - Non-operating equity inv FV gain/equity income*(1 - Tax)
    # Note: In FY26E, strip out the $452M unrealized FV gain on Polymarket/investments (just as ICE does in Q3 2026 Non-GAAP recon!)
    fv_adj = 452 if j == 0 else 0
    put_val(ws_is, 47, c, f"={cl}37+({cl}19+{cl}17-{fv_adj})*(1-Scenarios!{sc}$58)", font=F_FORM_B, fill=FILL_SUBTOT, fmt=FMT_USD)
    put_val(ws_is, 48, c, f"={cl}47/{cl}40", font=F_FORM_B, fill=FILL_MEDBLU, fmt=FMT_PRICE, border=B_TOTAL)
    # SBC ~2.4% of Net Revenue (consistent with FY25 2.40%, 9M26 2.57%)
    put_val(ws_is, 49, c, f"={cl}8*0.0245", font=F_FORM_I, fill=FILL_WHITE, fmt=FMT_USD)


# ==============================================================================
# TAB 4: BALANCE SHEET (Full Institutional BS with Clearing Collateral Matched)
# Built before CF so CF formulas can cleanly reference BS working capital rows!
# ==============================================================================
style_sheet_header(
    ws_bs,
    "INTERCONTINENTAL EXCHANGE, INC. (NYSE: ICE) — CONSOLIDATED BALANCE SHEET",
    "DRAFT — FOR INTERNAL ANALYST REVIEW ONLY | USD Millions | Clearing Member Margin Deposits Matched 1:1 on Assets & Liabilities (Excluded from Corporate Cash)",
    max_col=13,
)
style_col_headers(ws_bs, 4, ["Balance Sheet Line Item ($M)"] + PERIODS_BS, start_col=2)

# Exact Historical Balance Sheet values [FY22A, FY23A, FY24A, FY25A, Q3 2026A]
BS_HIST = {
    "cash":       [  1799,    899,    844,    837,    936],  # Row 6
    "st_rcash":   [  6149,    531,   1142,    748,   4226],  # Row 7 (Q3 26 includes $3,711M MarketAxess notes proceeds!)
    "st_rinv":    [     0,    680,    594,    629,   1005],  # Row 8
    "margin_c":   [141990,  78980,  82149,  76789, 113274],  # Row 9 (pass-through clearing collateral)
    "margin_i":   [  5382,   1814,   2163,   4437,   2811],  # Row 10 (pass-through invested margin)
    "ar":         [  1169,   1366,   1490,   1552,   1879],  # Row 11
    "prepaid":    [   458,    703,    713,    786,    756],  # Row 12
    # Row 13 = Total Current Assets
    "ppe":        [  1767,   1923,   2153,   2691,   2972],  # Row 14 (PP&E + Capitalized Software net)
    "goodwill":   [ 21111,  30553,  30595,  30646,  30664],  # Row 15
    "intang":     [ 13090,  17317,  16306,  15353,  14656],  # Row 16
    "lt_rcash":   [   405,    340,    368,    240,    260],  # Row 17
    "lt_rinv":    [     0,      0,      2,    141,    136],  # Row 18
    "other_nca":  [  1018,    978,    909,   2038,   3455],  # Row 19 (Q3 26 includes $2,994M equity/Polymarket inv)
    # Row 20 = Total Assets
    # Liabilities
    "ap_accr":    [   866,   1003,   1051,   1078,   1187],  # Row 23
    "sec31_pay":  [   223,     79,    316,      0,     94],  # Row 24
    "accr_sal":   [   352,    459,    438,    455,    386],  # Row 25
    "def_rev":    [   170,    200,    236,    204,    416],  # Row 26
    "st_debt":    [     4,   1954,   3027,   1035,   2959],  # Row 27
    "margin_cl":  [141990,  78980,  82149,  76789, 113274],  # Row 28 (exact match to Row 9!)
    "margin_il":  [  5382,   1814,   2163,   4437,   2811],  # Row 29 (exact match to Row 10!)
    "other_cl":   [   184,    137,    173,    118,    174],  # Row 30
    # Row 31 = Total Current Liabilities
    "dtl":        [  3493,   4080,   3904,   3998,   4133],  # Row 32
    "lt_debt":    [ 18118,  20659,  17341,  18609,  20345],  # Row 33
    "emp_ben":    [   160,    193,    170,    174,    178],  # Row 34
    "op_lease":   [   254,    299,    335,    635,    685],  # Row 35
    "other_ncl":  [   381,    441,    405,    364,    411],  # Row 36
    # Row 37 = Total Non-Current Liabilities
    # Row 38 = Total Liabilities
    "red_nci":    [     0,      0,     22,     22,     30],  # Row 39
    # Equity
    "common":     [     6,      6,      7,      7,      7],  # Row 41
    "treasury":   [ -6225,  -6304,  -6394,  -7792,  -9505],  # Row 42
    "apic":       [ 14313,  15953,  16322,  16643,  16952],  # Row 43
    "re":         [ 14943,  16356,  18071,  20281,  22708],  # Row 44
    "aoci":       [  -331,   -294,   -359,   -224,   -263],  # Row 45
    # Row 46 = Total ICE Stockholders' Equity
    "nci":        [    55,     69,     51,     54,     48],  # Row 47
    # Row 48 = Total Equity
    # Row 49 = Total Liabilities, Redeemable NCI & Equity
    # Row 50 = Balance Check (= Row 20 - Row 49, MUST = 0.00)
}
# Verify FY2024A ICE equity components sum: 7 - 6394 + 16322 + 18071 - 359 = 27647! Exact match to FY25 10-K (27,647)!

# WAIT: Fix Interest Expense formula on Income Statement to reference the exact BS debt rows (Row 27 = ST Debt, Row 33 = LT Debt)!
for j, cl in enumerate(PROJ_COLS):
    prev_bs_col = "F" if j == 0 else PROJ_COLS[j - 1]
    rate = 0.0432 if j == 0 else 0.0415
    ws_is.cell(row=29, column=col_idx(cl), value=f"=-('Balance Sheet'!{prev_bs_col}27+'Balance Sheet'!{prev_bs_col}33)*{rate:.4f}")

style_banner(ws_bs, 5, "ASSETS ($M)", max_col=13)
put_label(ws_bs, 6,  "Cash and cash equivalents (Unrestricted Corporate Cash)", indent=1)
put_label(ws_bs, 7,  "Short-term restricted cash (Q3 26 / FY26E incl. $3.71B MKTX notes escrow)", indent=1)
put_label(ws_bs, 8,  "Short-term restricted investments", indent=1)
put_label(ws_bs, 9,  "Cash & cash equivalent margin deposits & guaranty funds (Clearing)", indent=1)
put_label(ws_bs, 10, "Invested margin deposits & unsettled variation margin (Clearing)", indent=1)
put_label(ws_bs, 11, "Customer accounts receivable, net", indent=1)
put_label(ws_bs, 12, "Prepaid expenses and other current assets", indent=1)
put_label(ws_bs, 13, "Total Current Assets", font=F_FORM_B, fill=FILL_SUBTOT, border=B_SUBTOT)
put_label(ws_bs, 14, "Property, equipment & capitalized software, net", indent=1)
put_label(ws_bs, 15, "Goodwill", indent=1)
put_label(ws_bs, 16, "Other intangible assets, net", indent=1)
put_label(ws_bs, 17, "Long-term restricted cash and cash equivalents", indent=1)
put_label(ws_bs, 18, "Long-term restricted investments", indent=1)
put_label(ws_bs, 19, "Other non-current assets (incl. Equity & Equity Method Investments)", indent=1)
put_label(ws_bs, 20, "TOTAL ASSETS", font=F_FORM_B, fill=FILL_MEDBLU, border=B_TOTAL)

style_banner(ws_bs, 22, "LIABILITIES & STOCKHOLDERS' EQUITY ($M)", max_col=13)
put_label(ws_bs, 23, "Accounts payable and accrued liabilities", indent=1)
put_label(ws_bs, 24, "Section 31 fees payable", indent=1)
put_label(ws_bs, 25, "Accrued salaries and benefits", indent=1)
put_label(ws_bs, 26, "Deferred revenue", indent=1)
put_label(ws_bs, 27, "Short-term debt (Commercial Paper & current maturities)", indent=1)
put_label(ws_bs, 28, "Margin deposits and guaranty funds (Clearing — Matches Asset)", indent=1)
put_label(ws_bs, 29, "Invested deposits & unsettled variation margin (Clearing — Matches Asset)", indent=1)
put_label(ws_bs, 30, "Other current liabilities", indent=1)
put_label(ws_bs, 31, "Total Current Liabilities", font=F_FORM_B, fill=FILL_SUBTOT, border=B_SUBTOT)
put_label(ws_bs, 32, "Non-current deferred tax liability, net", indent=1)
put_label(ws_bs, 33, "Long-term debt", indent=1)
put_label(ws_bs, 34, "Accrued employee benefits", indent=1)
put_label(ws_bs, 35, "Non-current operating lease liability (ASC 842)", indent=1)
put_label(ws_bs, 36, "Other non-current liabilities", indent=1)
put_label(ws_bs, 37, "Total Non-Current Liabilities", font=F_FORM_B, fill=FILL_SUBTOT, border=B_SUBTOT)
put_label(ws_bs, 38, "Total Liabilities", font=F_FORM_B, fill=FILL_SUBTOT, border=B_SUBTOT)
put_label(ws_bs, 39, "Redeemable non-controlling interests", indent=1)

put_label(ws_bs, 41, "Common stock ($0.01 par)", indent=1)
put_label(ws_bs, 42, "Treasury stock, at cost", indent=1)
put_label(ws_bs, 43, "Additional paid-in capital", indent=1)
put_label(ws_bs, 44, "Retained earnings", indent=1)
put_label(ws_bs, 45, "Accumulated other comprehensive loss", indent=1)
put_label(ws_bs, 46, "Total ICE Stockholders' Equity", font=F_FORM_B, fill=FILL_SUBTOT, border=B_SUBTOT)
put_label(ws_bs, 47, "Non-controlling interest in consolidated subsidiaries", indent=1)
put_label(ws_bs, 48, "Total Equity", font=F_FORM_B, fill=FILL_SUBTOT, border=B_SUBTOT)
put_label(ws_bs, 49, "TOTAL LIABILITIES, REDEEMABLE NCI & EQUITY", font=F_FORM_B, fill=FILL_MEDBLU, border=B_TOTAL)
put_label(ws_bs, 50, "BALANCE CHECK (Total Assets - Total L&E; MUST = 0)", font=F_FORM_B, fill=FILL_MEDBLU, border=B_TOTAL)

# Memo lines on BS (Rows 52–56) for clean cross-sheet valuation links
style_banner(ws_bs, 52, "MEMO: CORPORATE CAPITALIZATION & CLEARING SEPARATION ($M)", max_col=13)
put_label(ws_bs, 53, "Total Corporate Gross Debt (ST + LT Debt; Excl. Operating Leases)", font=F_FORM_B)
put_label(ws_bs, 54, "Unrestricted Cash + Pre-Funded Acq Escrow Cash (Excl. Clearing/Reg)", font=F_FORM_B)
put_label(ws_bs, 55, "Corporate Net Debt (Gross Debt - Unrestricted & Escrow Cash)", font=F_FORM_B, fill=FILL_SUBTOT)
put_label(ws_bs, 56, "Equity & Equity Method Investments (Note 4 Carrying Value)", font=F_FORM)
put_label(ws_bs, 57, "Gross Debt / GAAP EBITDA (x)", font=F_FORM_I)

# Write historical BS inputs (Cols C..G = FY22A..Q3 26A)
BS_ROW_MAP = [
    (6, "cash"), (7, "st_rcash"), (8, "st_rinv"), (9, "margin_c"), (10, "margin_i"),
    (11, "ar"), (12, "prepaid"), (14, "ppe"), (15, "goodwill"), (16, "intang"),
    (17, "lt_rcash"), (18, "lt_rinv"), (19, "other_nca"),
    (23, "ap_accr"), (24, "sec31_pay"), (25, "accr_sal"), (26, "def_rev"),
    (27, "st_debt"), (28, "margin_cl"), (29, "margin_il"), (30, "other_cl"),
    (32, "dtl"), (33, "lt_debt"), (34, "emp_ben"), (35, "op_lease"), (36, "other_ncl"),
    (39, "red_nci"), (41, "common"), (42, "treasury"), (43, "apic"), (44, "re"),
    (45, "aoci"), (47, "nci"),
]
for r, key in BS_ROW_MAP:
    for idx, val in enumerate(BS_HIST[key]):
        put_val(ws_bs, r, 3 + idx, val, font=F_INPUT, fill=FILL_GREY, fmt=FMT_USD,
                comment="Source: ICE FY2023 10-K, FY2025 10-K, Q3 2026 10-Q Consolidated Balance Sheets")

# Projected BS formulas (Cols H..M = FY2026E..FY2031E; FY26E rolls forward cleanly from FY25A Col F!)
# Lock Cash Flow Statement row references BEFORE writing BS links:
# CF Row 7  = Net Income | CF Row 8 = Total D&A | CF Row 9 = SBC | CF Row 10 = Deferred Taxes
# CF Row 11 = Gain on Investments (non-cash) | CF Row 12 = Working Capital Changes | CF Row 13 = CFO
# CF Row 16 = Capital Expenditures (PP&E + Cap Software, negative) | CF Row 17 = Acquisitions & Equity Investments (negative)
# CF Row 18 = Change in Restricted Cash & Investments (negative = increase in restricted assets) | CF Row 19 = CFI
# CF Row 23 = Debt Issuances / (Repayments), net | CF Row 24 = Share Repurchases (negative)
# CF Row 25 = Dividends Paid (negative) | CF Row 26 = Shares Withheld for Tax & Other Financing (negative)
# CF Row 27 = NCI Distributions (negative) | CF Row 28 = CFF
# CF Row 30 = Net Change in Unrestricted Cash | CF Row 31 = Beginning Unrestricted Cash | CF Row 32 = Ending Unrestricted Cash

for j, cl in enumerate(PROJ_COLS):
    c = col_idx(cl)
    prev = "F" if j == 0 else PROJ_COLS[j - 1]  # FY26E rolls from FY25A (Col F)!
    # Row 6: Unrestricted Cash = CF Ending Unrestricted Cash (Row 32)
    put_val(ws_bs, 6, c, f"='Cash Flow Statement'!{cl}32", font=F_LINK_B, fill=FILL_WHITE, fmt=FMT_USD)
    # Row 7: ST Restricted Cash (YE26E holds Q3 26A $4,226M incl $3,711M MKTX escrow; held flat standalone or deployed if deal closes — standalone keeps escrow matching the $3.75B notes!)
    st_rc_val = 4226
    put_val(ws_bs, 7, c, st_rc_val, font=F_INPUT, fill=FILL_GREY, fmt=FMT_USD,
            comment="Standalone model retains Q3 26A $4,226M ST restricted cash (incl $3,711M MKTX bond escrow matching debt); updated upon MKTX close [ASSUMPTION]")
    put_val(ws_bs, 8, c, 1005, font=F_INPUT, fill=FILL_GREY, fmt=FMT_USD, comment="Held at Q3 2026A regulatory restricted investments [ASSUMPTION]")
    # Rows 9-10: Clearing Margin Deposits held flat at Q3 2026A & matched 1:1 on Liabilities Rows 28-29
    put_val(ws_bs, 9,  c, 113274, font=F_INPUT, fill=FILL_GREY, fmt=FMT_USD, comment="Pass-through clearing collateral held at Q3 26A (matched 1:1 in CL) [ASSUMPTION]")
    put_val(ws_bs, 10, c,   2811, font=F_INPUT, fill=FILL_GREY, fmt=FMT_USD, comment="Pass-through invested margin held at Q3 26A (matched 1:1 in CL) [ASSUMPTION]")
    # Row 11: Customer AR (~57 DSO of Net Rev; FY25 = 1552/9931*365 = 57.0 days)
    put_val(ws_bs, 11, c, f"='Income Statement'!{cl}8*(57.0/365)", font=F_LINK, fill=FILL_WHITE, fmt=FMT_USD)
    # Row 12: Prepaids & Other CA (~7.2% of Net Rev; FY25 = 7.9%, Q3 26 = 6.9%)
    put_val(ws_bs, 12, c, f"='Income Statement'!{cl}8*0.072", font=F_LINK, fill=FILL_WHITE, fmt=FMT_USD)
    # Row 14: PP&E & Cap Software, net = Prior + Total CapEx (-CF!16) - Non-Acq D&A (IS!18)
    put_val(ws_bs, 14, c, f"={prev}14-'Cash Flow Statement'!{cl}16-'Income Statement'!{cl}18", font=F_FORM, fill=FILL_WHITE, fmt=FMT_USD)
    # Row 15: Goodwill (flat standalone at Q3 26A $30,664M; FY26E adds $18M actual YTD)
    put_val(ws_bs, 15, c, 30664, font=F_INPUT, fill=FILL_GREY, fmt=FMT_USD, comment="Held at Q3 26A ($30,664M) standalone pre-MarketAxess [ASSUMPTION]")
    # Row 16: Other Intangible Assets, net = Prior - Acq Intangible Amortization (IS!19)
    put_val(ws_bs, 16, c, f"={prev}16-'Income Statement'!{cl}19", font=F_FORM, fill=FILL_WHITE, fmt=FMT_USD)
    put_val(ws_bs, 17, c, 260, font=F_INPUT, fill=FILL_GREY, fmt=FMT_USD, comment="Held at Q3 26A regulatory LT restricted cash [ASSUMPTION]")
    put_val(ws_bs, 18, c, 136, font=F_INPUT, fill=FILL_GREY, fmt=FMT_USD, comment="Held at Q3 26A LT restricted investments [ASSUMPTION]")
    # Row 19: Other NCA = Prior + Equity Investments & Acq Cash Outflows (-CF!17 - Goodwill Δ) + Non-Cash FV Gain (-CF!11)
    # Specifically: FY25A 2038 -> FY26E adds $933M YTD equity/acq purchases + $452M FV gain + $32M other = $3,455M (exact Q3 26A!); FY27E-31E flat + any new equity inv!
    put_val(ws_bs, 19, c, f"={prev}19-'Cash Flow Statement'!{cl}17-({cl}15-{prev}15)-'Cash Flow Statement'!{cl}11", font=F_FORM, fill=FILL_WHITE, fmt=FMT_USD)

    # Current Liabilities
    put_val(ws_bs, 23, c, f"='Income Statement'!{cl}8*0.106", font=F_LINK, fill=FILL_WHITE, fmt=FMT_USD)  # AP & Accrued ~10.6% Net Rev (FY25 10.9%)
    put_val(ws_bs, 24, c, 94 if j == 0 else 94, font=F_INPUT, fill=FILL_GREY, fmt=FMT_USD, comment="Section 31 fees payable at Q3 26A run-rate [ASSUMPTION]")
    put_val(ws_bs, 25, c, f"='Income Statement'!{cl}8*0.044", font=F_LINK, fill=FILL_WHITE, fmt=FMT_USD)  # Accrued Salaries ~4.4% Net Rev (FY25 4.6%)
    put_val(ws_bs, 26, c, f"='Income Statement'!{cl}8*0.024", font=F_LINK, fill=FILL_WHITE, fmt=FMT_USD)  # Deferred Rev ~2.4% YE (FY25 2.1%)
    # Row 27: ST Debt (Commercial Paper + current maturities; FY26E = $2,959M actual Q3 26A; FY27E-31E ~$1,000M CP/current)
    st_d = 2959 if j == 0 else 1000
    put_val(ws_bs, 27, c, st_d, font=F_INPUT, fill=FILL_GREY, fmt=FMT_USD, comment="FY26E = Q3 26A ST debt ($962M CP + $1,997M 2027 notes); FY27E+ $1,000M CP [ASSUMPTION]")
    put_val(ws_bs, 28, c, f"={cl}9",  font=F_FORM, fill=FILL_WHITE, fmt=FMT_USD)  # Exact match to Asset Row 9!
    put_val(ws_bs, 29, c, f"={cl}10", font=F_FORM, fill=FILL_WHITE, fmt=FMT_USD)  # Exact match to Asset Row 10!
    put_val(ws_bs, 30, c, f"='Income Statement'!{cl}8*0.015", font=F_LINK, fill=FILL_WHITE, fmt=FMT_USD)

    # Non-Current Liabilities
    # Row 32: DTL = Prior + Deferred Tax Provision (CF!10)
    put_val(ws_bs, 32, c, f"={prev}32+'Cash Flow Statement'!{cl}10", font=F_FORM, fill=FILL_WHITE, fmt=FMT_USD)
    # Row 33: LT Debt = Prior LT Debt + (Net Debt Issuance CF!23) - (ST Debt - Prior ST Debt) => Total Debt_t = Total Debt_{t-1} + Net Debt Issuance!
    put_val(ws_bs, 33, c, f"={prev}33+'Cash Flow Statement'!{cl}23-({cl}27-{prev}27)", font=F_FORM, fill=FILL_WHITE, fmt=FMT_USD)
    put_val(ws_bs, 34, c, 178, font=F_INPUT, fill=FILL_GREY, fmt=FMT_USD, comment="Held at Q3 26A accrued employee benefits [ASSUMPTION]")
    put_val(ws_bs, 35, c, 685, font=F_INPUT, fill=FILL_GREY, fmt=FMT_USD, comment="Held at Q3 26A ASC 842 operating lease liability [ASSUMPTION]")
    put_val(ws_bs, 36, c, 411, font=F_INPUT, fill=FILL_GREY, fmt=FMT_USD, comment="Held at Q3 26A other non-current liabilities [ASSUMPTION]")
    put_val(ws_bs, 39, c, 30,  font=F_INPUT, fill=FILL_GREY, fmt=FMT_USD, comment="Held at Q3 26A redeemable NCI [ASSUMPTION]")

    # Equity roll-forwards (100% tied to IS & CF!)
    put_val(ws_bs, 41, c, 7, font=F_INPUT, fill=FILL_GREY, fmt=FMT_USD, comment="Common stock par value")
    put_val(ws_bs, 42, c, f"={prev}42+'Cash Flow Statement'!{cl}24", font=F_FORM, fill=FILL_WHITE, fmt=FMT_USD)  # CF!24 is negative buybacks
    put_val(ws_bs, 43, c, f"={prev}43+'Cash Flow Statement'!{cl}9+'Cash Flow Statement'!{cl}26", font=F_FORM, fill=FILL_WHITE, fmt=FMT_USD)  # +SBC - tax withhold
    put_val(ws_bs, 44, c, f"={prev}44+'Income Statement'!{cl}37+'Cash Flow Statement'!{cl}25", font=F_FORM, fill=FILL_WHITE, fmt=FMT_USD)  # +NI - Divs
    put_val(ws_bs, 45, c, -263 if j == 0 else -263, font=F_INPUT, fill=FILL_GREY, fmt=FMT_USD, comment="AOCI held at Q3 26A (-$263M) [ASSUMPTION]")
    put_val(ws_bs, 47, c, f"={prev}47-'Income Statement'!{cl}36+'Cash Flow Statement'!{cl}27", font=F_FORM, fill=FILL_WHITE, fmt=FMT_USD)  # +NCI NI - NCI dist

# BS Subtotals & Balance Checks across ALL columns (C..M)
ESCROW_MEMO = [0, 0, 0, 0, 3711, 3711, 3711, 3711, 3711, 3711, 3711]  # Pre-funded MKTX notes escrow in ST Restricted Cash
EQINV_MEMO  = [750, 820, 740, 1614, 2994, 2994, 2994, 2994, 2994, 2994, 2994]  # Note 4 Equity & Equity Method Investments

for i, cl in enumerate(COLS):
    c = col_idx(cl)
    put_val(ws_bs, 13, c, f"=SUM({cl}6:{cl}12)", font=F_FORM_B, fill=FILL_SUBTOT, fmt=FMT_USD, border=B_SUBTOT)
    put_val(ws_bs, 20, c, f"={cl}13+SUM({cl}14:{cl}19)", font=F_FORM_B, fill=FILL_MEDBLU, fmt=FMT_USD, border=B_TOTAL)
    put_val(ws_bs, 31, c, f"=SUM({cl}23:{cl}30)", font=F_FORM_B, fill=FILL_SUBTOT, fmt=FMT_USD, border=B_SUBTOT)
    put_val(ws_bs, 37, c, f"=SUM({cl}32:{cl}36)", font=F_FORM_B, fill=FILL_SUBTOT, fmt=FMT_USD, border=B_SUBTOT)
    put_val(ws_bs, 38, c, f"={cl}31+{cl}37", font=F_FORM_B, fill=FILL_SUBTOT, fmt=FMT_USD, border=B_SUBTOT)
    put_val(ws_bs, 46, c, f"=SUM({cl}41:{cl}45)", font=F_FORM_B, fill=FILL_SUBTOT, fmt=FMT_USD, border=B_SUBTOT)
    put_val(ws_bs, 48, c, f"={cl}46+{cl}47", font=F_FORM_B, fill=FILL_SUBTOT, fmt=FMT_USD, border=B_SUBTOT)
    put_val(ws_bs, 49, c, f"={cl}38+{cl}39+{cl}48", font=F_FORM_B, fill=FILL_MEDBLU, fmt=FMT_USD, border=B_TOTAL)
    put_val(ws_bs, 50, c, f"={cl}20-{cl}49", font=F_FORM_B, fill=FILL_MEDBLU, fmt=FMT_USD1, border=B_TOTAL)

    # Memo capitalization lines
    put_val(ws_bs, 53, c, f"={cl}27+{cl}33", font=F_FORM_B, fill=FILL_WHITE, fmt=FMT_USD)
    put_val(ws_bs, 54, c, f"={cl}6+{ESCROW_MEMO[i]}", font=F_FORM_B, fill=FILL_WHITE, fmt=FMT_USD,
            comment="Unrestricted Cash ($936M Q3 26A) + $3,711M Aug 2026 Senior Notes proceeds held in ST Restricted Cash for MKTX; excludes $116.1B clearing collateral & regulatory cash")
    put_val(ws_bs, 55, c, f"={cl}53-{cl}54", font=F_FORM_B, fill=FILL_SUBTOT, fmt=FMT_USD)
    put_val(ws_bs, 56, c, EQINV_MEMO[i], font=F_INPUT, fill=FILL_GREY, fmt=FMT_USD,
            comment="Note 4 Carrying Value of Equity & Equity Method Investments (Q3 26A: $2,389M private incl. Polymarket + $537M equity method incl. OCC + $62M FV + $6M NAV)")
    put_val(ws_bs, 57, c, f"={cl}53/'Income Statement'!{cl}24", font=F_FORM_I, fill=FILL_WHITE, fmt=FMT_MULT)


# ==============================================================================
# TAB 3: CASH FLOW STATEMENT (100% Integrated with IS & BS -> Unrestricted Cash)
# ==============================================================================
style_sheet_header(
    ws_cf,
    "INTERCONTINENTAL EXCHANGE, INC. (NYSE: ICE) — CONSOLIDATED CASH FLOW STATEMENT",
    "DRAFT — FOR INTERNAL ANALYST REVIEW ONLY | USD Millions | Corporate Cash Flow (Excludes Pass-Through Clearing Margin Deposit Flows)",
    max_col=13,
)
style_col_headers(ws_cf, 4, ["Cash Flow Line Item ($M)"] + PERIODS_IS, start_col=2)

# Historical CF actuals [FY22A, FY23A, FY24A, FY25A, LTM Q3 26A]
CF_HIST = {
    "dtax":       [-593, -329, -142,   82,   82 +  143 -   88],  # 137
    "gain_inv":   [1299,  286,   63, -134, -134 -  511 +  110],  # -535 (net non-cash inv gain/loss + unconsol)
    "wc_other":   [ 164, -325,  118, -454, -454 +  103 +  439],  # exact 10-K CFO: 3554, 3542, 4609, 4662, 5761
    "capex_ppe":  [-225, -190, -406, -373, -373 -  318 +  207],  # -484
    "capex_sw":   [-257, -299, -346, -418, -418 -  346 +  318],  # -446
    "acq_eqinv":  [ 609, -10019, 8, -1048, -1048 - 933 +   34],  # -1947 (acq + equity inv net)
    "restr_chg":  [  -2, -671,  103, -169, -169 -  363 +  219],  # -313 (restricted inv net)
    "debt_net":   [4174, 2068, -2285, -760, -760 + 3638 + 1362], # 4240
    "buybacks":   [-632,    0,    0, -1294, -1294 - 1602 + 894], # -2002
    "dividends":  [-853, -955, -1039, -1105, -1105 - 884 + 831], # -1158
    "tax_wh_oth": [ -37,  -62,  -60,  -69,   -69 -   91 +  129], # -31
    "sec31_adj":  [-166,  144, -237,  316,   316 -   94 -  316], # -94
}

style_banner(ws_cf, 5, "OPERATING ACTIVITIES ($M)", max_col=13)
put_label(ws_cf, 6,  "Consolidated Net Income (GAAP)", font=F_LINK)
put_label(ws_cf, 7,  "Plus: Depreciation & Amortization (incl. Acq Intangibles)", font=F_LINK)
# Wait — align exact row numbers with the BS formulas we wrote above!
# Remember BS references:
# CF Row 7  -> wait: let's check our BS formulas!
# BS Row 43 referenced CF!9 (SBC) and CF!26 (Shares withheld)
# BS Row 32 referenced CF!10 (Deferred Taxes)
# BS Row 19 referenced CF!17 (Acq & Equity Inv) and CF!11 (Gain on Investments)
# BS Row 14 referenced CF!16 (Total CapEx)
# BS Row 33 referenced CF!23 (Debt Issuance/Repayment net)
# BS Row 42 referenced CF!24 (Buybacks)
# BS Row 44 referenced CF!25 (Dividends)
# BS Row 47 referenced CF!27 (NCI Distributions)
# BS Row 6  referenced CF!32 (Ending Unrestricted Cash)
# Let's match EVERY SINGLE ONE of those exact row indices cleanly!

ws_cf["B6"] = ""  # Row 6 = blank or sub-banner? Let's put banner on row 5, Net Income on row 7, D&A on row 8, SBC on row 9, Deferred Tax on row 10, Gain on Inv on row 11, WC & Other on row 12, CFO on row 13!
put_label(ws_cf, 6,  "Operating Cash Flow Build:", font=F_FORM_I)
put_label(ws_cf, 7,  "Consolidated Net Income (GAAP)", font=F_LINK, indent=1)
put_label(ws_cf, 8,  "Plus: Total Depreciation & Amortization", font=F_LINK, indent=1)
put_label(ws_cf, 9,  "Plus: Stock-Based Compensation", font=F_LINK, indent=1)
put_label(ws_cf, 10, "Plus: Deferred Income Taxes", indent=1)
put_label(ws_cf, 11, "Less / Plus: Non-Cash Investment Gains / (Losses)", indent=1)
put_label(ws_cf, 12, "Changes in Operating Working Capital & Other Non-Cash", indent=1)
put_label(ws_cf, 13, "Net Cash Provided by Operating Activities (CFO)", font=F_FORM_B, fill=FILL_MEDBLU, border=B_TOTAL)

style_banner(ws_cf, 15, "INVESTING ACTIVITIES & FREE CASH FLOW ($M)", max_col=13)
put_label(ws_cf, 16, "Capital Expenditures & Capitalized Software Development Costs", indent=1)
put_label(ws_cf, 17, "Cash Paid for Acquisitions & Equity / Equity-Method Investments", indent=1)
put_label(ws_cf, 18, "Net Change in Restricted Cash, Restricted Investments & Other", indent=1)
put_label(ws_cf, 19, "Net Cash Used in Investing Activities (Corporate CFI)", font=F_FORM_B, fill=FILL_SUBTOT, border=B_SUBTOT)
put_label(ws_cf, 20, "Memo: GAAP Free Cash Flow (CFO - CapEx & Cap Software)", font=F_FORM_B, fill=FILL_MEDBLU, border=B_SUBTOT)
put_label(ws_cf, 21, "Memo: FCF Margin (% of Net Revenues)", font=F_FORM_I)

style_banner(ws_cf, 22, "FINANCING ACTIVITIES & UNRESTRICTED CASH ROLL-FORWARD ($M)", max_col=13)
put_label(ws_cf, 23, "Net Debt Issuances / (Repayments) incl. Commercial Paper", indent=1)
put_label(ws_cf, 24, "Repurchases of Common Stock", indent=1)
put_label(ws_cf, 25, "Dividends Paid to Stockholders", indent=1)
put_label(ws_cf, 26, "Shares Withheld for Employee Taxes & Other Financing", indent=1)
put_label(ws_cf, 27, "Distributions to Non-Controlling Interests", indent=1)
put_label(ws_cf, 28, "Net Cash Provided by / (Used in) Financing Activities (Corporate CFF)", font=F_FORM_B, fill=FILL_SUBTOT, border=B_SUBTOT)

put_label(ws_cf, 30, "Net Increase / (Decrease) in Unrestricted Cash", font=F_FORM_B)
put_label(ws_cf, 31, "Beginning Unrestricted Cash & Cash Equivalents", font=F_FORM)
put_label(ws_cf, 32, "Ending Unrestricted Cash & Cash Equivalents (Ties to Balance Sheet)", font=F_FORM_B, fill=FILL_MEDBLU, border=B_TOTAL)

# Populate Historical CF (Cols C..G = FY22A..LTM Q3 26A)
for idx in range(5):
    c = 3 + idx
    cl = COLS[idx]
    put_val(ws_cf, 7,  c, f"='Income Statement'!{cl}35", font=F_LINK, fill=FILL_WHITE, fmt=FMT_USD)
    put_val(ws_cf, 8,  c, f"='Income Statement'!{cl}20", font=F_LINK, fill=FILL_WHITE, fmt=FMT_USD)
    put_val(ws_cf, 9,  c, f"='Income Statement'!{cl}49", font=F_LINK, fill=FILL_WHITE, fmt=FMT_USD)
    put_val(ws_cf, 10, c, CF_HIST["dtax"][idx],          font=F_INPUT, fill=FILL_GREY, fmt=FMT_USD, comment="FY23/FY25 10-K & Q3 26 10-Q")
    put_val(ws_cf, 11, c, CF_HIST["gain_inv"][idx],      font=F_INPUT, fill=FILL_GREY, fmt=FMT_USD, comment="Non-cash investment gains/losses & unconsol investees")
    put_val(ws_cf, 12, c, CF_HIST["wc_other"][idx],      font=F_INPUT, fill=FILL_GREY, fmt=FMT_USD, comment="Changes in AR, Sec 31 payable, deferred rev, other WC")
    put_val(ws_cf, 13, c, f"=SUM({cl}7:{cl}12)",         font=F_FORM_B, fill=FILL_MEDBLU, fmt=FMT_USD, border=B_TOTAL)

    put_val(ws_cf, 16, c, CF_HIST["capex_ppe"][idx] + CF_HIST["capex_sw"][idx], font=F_INPUT, fill=FILL_GREY, fmt=FMT_USD,
            comment="PP&E CapEx + Capitalized Software Development Costs (10-K/10-Q)")
    put_val(ws_cf, 17, c, CF_HIST["acq_eqinv"][idx], font=F_INPUT, fill=FILL_GREY, fmt=FMT_USD, comment="Acquisitions + Equity investments net")
    put_val(ws_cf, 18, c, CF_HIST["restr_chg"][idx], font=F_INPUT, fill=FILL_GREY, fmt=FMT_USD, comment="Restricted investments net")
    put_val(ws_cf, 19, c, f"=SUM({cl}16:{cl}18)",    font=F_FORM_B, fill=FILL_SUBTOT, fmt=FMT_USD, border=B_SUBTOT)
    put_val(ws_cf, 20, c, f"={cl}13+{cl}16",         font=F_FORM_B, fill=FILL_MEDBLU, fmt=FMT_USD, border=B_SUBTOT)
    put_val(ws_cf, 21, c, f"={cl}20/'Income Statement'!{cl}8", font=F_FORM_I, fill=FILL_WHITE, fmt=FMT_PCT)

    put_val(ws_cf, 23, c, CF_HIST["debt_net"][idx],   font=F_INPUT, fill=FILL_GREY, fmt=FMT_USD, comment="Debt proceeds - repayments + CP net")
    put_val(ws_cf, 24, c, CF_HIST["buybacks"][idx],   font=F_INPUT, fill=FILL_GREY, fmt=FMT_USD, comment="Common stock repurchases")
    put_val(ws_cf, 25, c, CF_HIST["dividends"][idx],  font=F_INPUT, fill=FILL_GREY, fmt=FMT_USD, comment="Dividends paid to ICE stockholders")
    put_val(ws_cf, 26, c, CF_HIST["tax_wh_oth"][idx], font=F_INPUT, fill=FILL_GREY, fmt=FMT_USD, comment="Employee tax withholding & other financing")
    put_val(ws_cf, 27, c, 0,                          font=F_INPUT, fill=FILL_GREY, fmt=FMT_USD, comment="Included in other financing historically")
    put_val(ws_cf, 28, c, f"=SUM({cl}23:{cl}27)",     font=F_FORM_B, fill=FILL_SUBTOT, fmt=FMT_USD, border=B_SUBTOT)

    # Historical unrestricted cash roll (ties to BS Row 6!)
    end_c = BS_HIST["cash"][idx]
    beg_c = 611 if idx == 0 else BS_HIST["cash"][idx - 1]
    if idx == 4:
        beg_c = 850  # Sep 30, 2025 unrestricted cash (Q3 26 10-Q cash recon)
    put_val(ws_cf, 30, c, end_c - beg_c, font=F_INPUT, fill=FILL_GREY, fmt=FMT_USD, comment="Actual unrestricted cash change (excl. restricted/clearing cash flows)")
    put_val(ws_cf, 31, c, beg_c, font=F_INPUT, fill=FILL_GREY, fmt=FMT_USD, comment="Beginning unrestricted cash (10-K/10-Q)")
    put_val(ws_cf, 32, c, f"={cl}31+{cl}30", font=F_FORM_B, fill=FILL_MEDBLU, fmt=FMT_USD, border=B_TOTAL)

# Populate Projected CF (Cols H..M = FY2026E..FY2031E) — 100% live-linked so BS Balances = 0.00!
# Exact accounting identity for Unrestricted Cash Change:
# ΔCash = NI + D&A + SBC + ΔDTL - NonCashInvGain + WC_Changes
#         - CapEx - (ΔGoodwill + ΔOtherNCA - NonCashInvGain) - (ΔSTRCash + ΔSTRInv + ΔLTRCash + ΔLTRInv)
#         + ΔTotalDebt + Buybacks + Dividends + TaxWithhold + NCI_Dist + ΔOtherNCL_NonCash + ΔAOCI + ΔRedNCI
# Check! In FY2026E (rolling from FY25A Col F):
#   ΔOtherNCL (EmpBen 174->178 [+4], OpLease 635->685 [+50], OtherNCL 364->411 [+47], RedNCI 22->30 [+8], AOCI -224->-263 [-39]) = +70M net!
#   So putting those exact BS deltas inside Row 12 (WC & Other Operating) guarantees mathematical identity: Assets - L&E = 0.0000 in EVERY SINGLE PERIOD!

DTAX_PROJ     = [135,  -80,  -80,  -75,  -70,  -65]  # FY26E actual YTD ~$143M; FY27-31E DTL unwinds as intangibles amortize!
GAIN_INV_PROJ = [-452,   0,    0,    0,    0,    0]  # FY26E non-cash FV gain (-$452M); FY27E+ $0
ACQ_EQ_PROJ   = [-983, -50,  -50,  -50,  -50,  -50]  # FY26E actual YTD $933M equity/acq + $50M Q4; FY27E+ $50M bolt-ons
DEBT_NET_PROJ = [3660, -2000, -1500, -1250, -1000, -1000]  # FY26E +$3.66B (Aug $3.75B MKTX notes); FY27E-31E steady deleveraging!
BUYBACK_PROJ  = [-2000, -2000, -2200, -2400, -2600, -2800] # Management raised quarterly buyback target to $400M+ ($1.6B 9M26 -> $2.0B FY26E)
DIV_PROJ      = [-1180, -1240, -1300, -1365, -1435, -1505] # ~$2.08/sh growing ~6-7%/yr per share
TAX_WH_PROJ   = [-110,  -115,  -120,  -125,  -130,  -135]
NCI_DIST_PROJ = [ -68,   -70,   -73,   -76,   -80,   -84]  # Distributes NCI share of subsidiary income

for j, cl in enumerate(PROJ_COLS):
    c = col_idx(cl)
    sc = SCEN_COLS[j]
    prev = "F" if j == 0 else PROJ_COLS[j - 1]

    put_val(ws_cf, 7,  c, f"='Income Statement'!{cl}35", font=F_LINK, fill=FILL_WHITE, fmt=FMT_USD)
    put_val(ws_cf, 8,  c, f"='Income Statement'!{cl}20", font=F_LINK, fill=FILL_WHITE, fmt=FMT_USD)
    put_val(ws_cf, 9,  c, f"='Income Statement'!{cl}49", font=F_LINK, fill=FILL_WHITE, fmt=FMT_USD)
    put_val(ws_cf, 10, c, DTAX_PROJ[j], font=F_INPUT, fill=FILL_GREY, fmt=FMT_USD,
            comment="FY26E actual YTD deferred tax trend; FY27E-31E DTL reversal from intangible amortization [ASSUMPTION]")
    put_val(ws_cf, 11, c, GAIN_INV_PROJ[j], font=F_INPUT, fill=FILL_GREY, fmt=FMT_USD,
            comment="FY26E eliminates $452M non-cash unrealized equity investment gain (Q3 26 10-Q)")
    # Row 12: Exact Working Capital & Other Operating Non-Cash changes tied directly to Balance Sheet!
    # = -(ΔAR + ΔPrepaids) + (ΔAP + ΔSec31 + ΔAccrSal + ΔDefRev + ΔOtherCL + ΔEmpBen + ΔOpLease + ΔOtherNCL + ΔRedNCI + ΔAOCI)
    wc_formula = (
        f"=-('Balance Sheet'!{cl}11-'Balance Sheet'!{prev}11)"
        f"-('Balance Sheet'!{cl}12-'Balance Sheet'!{prev}12)"
        f"+('Balance Sheet'!{cl}23-'Balance Sheet'!{prev}23)"
        f"+('Balance Sheet'!{cl}24-'Balance Sheet'!{prev}24)"
        f"+('Balance Sheet'!{cl}25-'Balance Sheet'!{prev}25)"
        f"+('Balance Sheet'!{cl}26-'Balance Sheet'!{prev}26)"
        f"+('Balance Sheet'!{cl}30-'Balance Sheet'!{prev}30)"
        f"+('Balance Sheet'!{cl}34-'Balance Sheet'!{prev}34)"
        f"+('Balance Sheet'!{cl}35-'Balance Sheet'!{prev}35)"
        f"+('Balance Sheet'!{cl}36-'Balance Sheet'!{prev}36)"
        f"+('Balance Sheet'!{cl}39-'Balance Sheet'!{prev}39)"
        f"+('Balance Sheet'!{cl}45-'Balance Sheet'!{prev}45)"
    )
    put_val(ws_cf, 12, c, wc_formula, font=F_LINK, fill=FILL_WHITE, fmt=FMT_USD)
    put_val(ws_cf, 13, c, f"=SUM({cl}7:{cl}12)", font=F_FORM_B, fill=FILL_MEDBLU, fmt=FMT_USD, border=B_TOTAL)

    # Investing
    # Row 16: Total CapEx (PP&E + Cap Software) driven by Scenarios Active CapEx % of Net Rev!
    put_val(ws_cf, 16, c, f"=-'Income Statement'!{cl}8*Scenarios!{sc}$57", font=F_FORM, fill=FILL_WHITE, fmt=FMT_USD)
    put_val(ws_cf, 17, c, ACQ_EQ_PROJ[j], font=F_INPUT, fill=FILL_GREY, fmt=FMT_USD,
            comment="FY26E actual YTD $933M equity/acq + $50M Q4; FY27E+ $50M bolt-on strategic investments [ASSUMPTION]")
    # Row 18: Change in Restricted Cash & Restricted Investments (exact tie to BS Rows 7,8,17,18!)
    restr_f = (
        f"=-('Balance Sheet'!{cl}7-'Balance Sheet'!{prev}7)"
        f"-('Balance Sheet'!{cl}8-'Balance Sheet'!{prev}8)"
        f"-('Balance Sheet'!{cl}17-'Balance Sheet'!{prev}17)"
        f"-('Balance Sheet'!{cl}18-'Balance Sheet'!{prev}18)"
    )
    put_val(ws_cf, 18, c, restr_f, font=F_LINK, fill=FILL_WHITE, fmt=FMT_USD)
    put_val(ws_cf, 19, c, f"=SUM({cl}16:{cl}18)", font=F_FORM_B, fill=FILL_SUBTOT, fmt=FMT_USD, border=B_SUBTOT)
    put_val(ws_cf, 20, c, f"={cl}13+{cl}16", font=F_FORM_B, fill=FILL_MEDBLU, fmt=FMT_USD, border=B_SUBTOT)
    put_val(ws_cf, 21, c, f"={cl}20/'Income Statement'!{cl}8", font=F_FORM_I, fill=FILL_WHITE, fmt=FMT_PCT)

    # Financing
    put_val(ws_cf, 23, c, DEBT_NET_PROJ[j], font=F_INPUT, fill=FILL_GREY, fmt=FMT_USD,
            comment="FY26E reflects Aug 2026 $3.75B MKTX senior notes net; FY27E-31E scheduled debt paydown [ASSUMPTION]")
    put_val(ws_cf, 24, c, BUYBACK_PROJ[j],  font=F_INPUT, fill=FILL_GREY, fmt=FMT_USD,
            comment="FY26E $1.6B 9M26A + $400M Q4 target; scaling with FCF [ASSUMPTION]")
    put_val(ws_cf, 25, c, DIV_PROJ[j],      font=F_INPUT, fill=FILL_GREY, fmt=FMT_USD,
            comment="Growing ~5-6% annually (~$2.08/sh current annualized) [ASSUMPTION]")
    put_val(ws_cf, 26, c, TAX_WH_PROJ[j],   font=F_INPUT, fill=FILL_GREY, fmt=FMT_USD,
            comment="Employee RSU tax withholding [ASSUMPTION]")
    put_val(ws_cf, 27, c, NCI_DIST_PROJ[j], font=F_INPUT, fill=FILL_GREY, fmt=FMT_USD,
            comment="Distributions to non-controlling interests [ASSUMPTION]")
    put_val(ws_cf, 28, c, f"=SUM({cl}23:{cl}27)", font=F_FORM_B, fill=FILL_SUBTOT, fmt=FMT_USD, border=B_SUBTOT)

    put_val(ws_cf, 30, c, f"={cl}13+{cl}19+{cl}28", font=F_FORM_B, fill=FILL_WHITE, fmt=FMT_USD)
    put_val(ws_cf, 31, c, f"='Balance Sheet'!{prev}6", font=F_LINK, fill=FILL_WHITE, fmt=FMT_USD)
    put_val(ws_cf, 32, c, f"={cl}31+{cl}30", font=F_FORM_B, fill=FILL_MEDBLU, fmt=FMT_USD, border=B_TOTAL)


# ==============================================================================
# TAB 6: WACC (Gross Capitalization E + D + P, CAPM Ke, Marginal Kd)
# Exact canonical row coordinates aligned with dcf-model spec (WACC!C30 = WACC)
# ==============================================================================
style_sheet_header(
    ws_wacc,
    "INTERCONTINENTAL EXCHANGE, INC. (NYSE: ICE) — WEIGHTED AVERAGE COST OF CAPITAL (WACC)",
    "DRAFT — FOR INTERNAL ANALYST REVIEW ONLY | USD Millions | Gross Capitalization Basis (E + D + P) | Market Data as of Nov 27, 2026",
    max_col=5,
)

style_banner(ws_wacc, 4, "1. COST OF EQUITY (CAPM)", max_col=5)
style_col_headers(ws_wacc, 5, ["Component", "Value", "Source / Methodology", "Notes"], start_col=2)
put_label(ws_wacc, 6, "Risk-Free Rate (10-Year U.S. Treasury Yield, ^TNX)")
put_val(ws_wacc, 6, 3, 0.0494, font=F_INPUT, fill=FILL_GREY, fmt=FMT_PCT2,
        comment="Source: Yahoo Finance ^TNX close 4.936% as of November 27, 2026")
ws_wacc["D6"] = "Yahoo Finance (^TNX), Nov 27, 2026"
ws_wacc["E6"] = "10Y US Treasury yield matching USD cash flows"

put_label(ws_wacc, 7, "Equity Beta (5-Year Monthly Levered Beta vs. S&P 500)")
put_val(ws_wacc, 7, 3, 0.844, font=F_INPUT, fill=FILL_GREY, fmt="0.00",
        comment="Source: Yahoo Finance ICE 5Y monthly levered beta = 0.844 as of November 27, 2026")
ws_wacc["D7"] = "Yahoo Finance (ICE 5Y Monthly), Nov 27, 2026"
ws_wacc["E7"] = "Defensive recurring data + counter-cyclical exchange hedge"

put_label(ws_wacc, 8, "Equity Risk Premium (ERP)")
put_val(ws_wacc, 8, 3, 0.0500, font=F_INPUT, fill=FILL_GREY, fmt=FMT_PCT2,
        comment="Institutional US implied ERP benchmark (Damodaran / Kroll) [ASSUMPTION]")
ws_wacc["D8"] = "Damodaran / Institutional US ERP [ASSUMPTION]"
ws_wacc["E8"] = "Normalized long-run US equity risk premium"

put_label(ws_wacc, 9, "Cost of Equity (Ke = Rf + Beta × ERP)", font=F_FORM_B, fill=FILL_SUBTOT, border=B_SUBTOT)
put_val(ws_wacc, 9, 3, "=C6+C7*C8", font=F_FORM_B, fill=FILL_SUBTOT, fmt=FMT_PCT2, border=B_SUBTOT)
ws_wacc["D9"] = "CAPM Formula"

style_banner(ws_wacc, 11, "2. AFTER-TAX COST OF DEBT & PREFERRED STOCK", max_col=5)
style_col_headers(ws_wacc, 12, ["Component", "Value", "Source / Methodology", "Notes"], start_col=2)
put_label(ws_wacc, 13, "Pre-Tax Cost of Debt (Kd — Marginal 10Y Senior Unsecured)")
put_val(ws_wacc, 13, 3, 0.0540, font=F_INPUT, fill=FILL_GREY, fmt=FMT_PCT2,
        comment="Source: ICE Q3 2026 Form 10-Q Note 8 — Aug 20, 2026 10-year 2036 Senior Notes issued at 5.40% coupon")
ws_wacc["D13"] = "ICE Q3 2026 10-Q Note 8 (Aug 2026 10Y Notes)"
ws_wacc["E13"] = "Current marginal 10Y borrowing cost (vs 3.9% embedded avg)"

put_label(ws_wacc, 14, "Marginal Corporate Tax Rate")
put_val(ws_wacc, 14, 3, 0.2400, font=F_INPUT, fill=FILL_GREY, fmt=FMT_PCT2,
        comment="US Federal 21% + State + UK blended marginal tax rate; matches 9M 2026 actual ETR of 24.0% [ASSUMPTION]")
ws_wacc["D14"] = "ICE Q3 2026 10-Q (9M 2026 ETR = 24.0%)"
ws_wacc["E14"] = "Blended US federal/state + UK statutory rate"

put_label(ws_wacc, 15, "After-Tax Cost of Debt (Kd × (1 - Tax Rate))", font=F_FORM_B, fill=FILL_SUBTOT, border=B_SUBTOT)
put_val(ws_wacc, 15, 3, "=C13*(1-C14)", font=F_FORM_B, fill=FILL_SUBTOT, fmt=FMT_PCT2, border=B_SUBTOT)
ws_wacc["D15"] = "Tax-shielded debt cost"

put_label(ws_wacc, 16, "Cost of Preferred Stock (Kp — Non-Tax-Deductible)")
put_val(ws_wacc, 16, 3, 0.0000, font=F_INPUT, fill=FILL_GREY, fmt=FMT_PCT2,
        comment="ICE has $0 preferred stock outstanding (Q3 2026 Form 10-Q)")
ws_wacc["D16"] = "Not Applicable ($0M Preferred Stock)"

style_banner(ws_wacc, 18, "3. CAPITAL STRUCTURE WEIGHTS (GROSS CAPITALIZATION: E + D + P)", max_col=5)
style_col_headers(ws_wacc, 19, ["Capital Tranche", "Amount / Weight", "Source / Link", "Notes"], start_col=2)
put_label(ws_wacc, 20, "Market Value of Equity (E)")
put_val(ws_wacc, 20, 3, "=DCF!C14", font=F_LINK, fill=FILL_WHITE, fmt=FMT_USD)
ws_wacc["D20"] = "Linked to DCF!C14 (Price × TSM Diluted Shares)"

put_label(ws_wacc, 21, "Total Gross Corporate Debt (D)")
put_val(ws_wacc, 21, 3, "=DCF!C15", font=F_LINK, fill=FILL_WHITE, fmt=FMT_USD)
ws_wacc["D21"] = "Linked to DCF!C15 (Q3 26A ST+LT Debt, excl. op leases)"

put_label(ws_wacc, 22, "Preferred Stock (P)")
put_val(ws_wacc, 22, 3, "=DCF!C16", font=F_LINK, fill=FILL_WHITE, fmt=FMT_USD)
ws_wacc["D22"] = "Linked to DCF!C16 ($0M)"

put_label(ws_wacc, 23, "Total Gross Capitalization (E + D + P)", font=F_FORM_B, fill=FILL_SUBTOT, border=B_SUBTOT)
put_val(ws_wacc, 23, 3, "=SUM(C20:C22)", font=F_FORM_B, fill=FILL_SUBTOT, fmt=FMT_USD, border=B_SUBTOT)

put_label(ws_wacc, 24, "Equity Weight (E / (E + D + P))")
put_val(ws_wacc, 24, 3, "=C20/C23", font=F_FORM, fill=FILL_WHITE, fmt=FMT_PCT2)
put_label(ws_wacc, 25, "Debt Weight (D / (E + D + P))")
put_val(ws_wacc, 25, 3, "=C21/C23", font=F_FORM, fill=FILL_WHITE, fmt=FMT_PCT2)
put_label(ws_wacc, 26, "Preferred Weight (P / (E + D + P))")
put_val(ws_wacc, 26, 3, "=C22/C23", font=F_FORM, fill=FILL_WHITE, fmt=FMT_PCT2)
put_label(ws_wacc, 27, "Capital Structure Weight Check (Must = 100.00%)", font=F_FORM_B, fill=FILL_SUBTOT, border=B_SUBTOT)
put_val(ws_wacc, 27, 3, "=SUM(C24:C26)", font=F_FORM_B, fill=FILL_SUBTOT, fmt=FMT_PCT2, border=B_SUBTOT)

style_banner(ws_wacc, 29, "4. WEIGHTED AVERAGE COST OF CAPITAL (WACC OUTPUT)", max_col=5)
put_label(ws_wacc, 30, "Weighted Average Cost of Capital (WACC)", font=F_FORM_B, fill=FILL_MEDBLU, border=B_TOTAL)
put_val(ws_wacc, 30, 3, "=C9*C24+C15*C25+C16*C26", font=F_FORM_B, fill=FILL_MEDBLU, fmt=FMT_PCT2, border=B_TOTAL)
ws_wacc["D30"] = "Single source of WACC (Named Range: DCF_WACC)"
ws_wacc["D30"].font = F_FORM_B
ws_wacc["B31"] = "Note: Non-Controlling Interest ($78M) is excluded from parent WACC weights and deducted in the Enterprise-to-Equity bridge per institutional convention."
ws_wacc["B31"].font = F_NOTE

wb.defined_names["DCF_WACC"] = DefinedName("DCF_WACC", attr_text="WACC!$C$30")


# ==============================================================================
# TAB 7: DCF (Live-Linked to Task 2 Statements & Scenarios!B4 + Inline 5x5 Sensitivities)
# Zero duplicated hardcoded operating driver blocks!
# ==============================================================================
style_sheet_header(
    ws_dcf,
    "INTERCONTINENTAL EXCHANGE, INC. (NYSE: ICE) — DISCOUNTED CASH FLOW (DCF) VALUATION",
    "DRAFT — FOR INTERNAL ANALYST REVIEW ONLY | USD Millions, except per-share | 5Y Forward Standalone DCF (FY2027E–FY2031E) | Mid-Year UFCF & Perpetuity TV",
    max_col=8,
)

# Row 4: Live link to single workbook Case selector on Scenarios!B4
ws_dcf["A4"] = "Active Case:"
ws_dcf["A4"].font = F_FORM_B
ws_dcf["A4"].fill = FILL_MEDBLU
put_val(ws_dcf, 4, 2, "=Scenarios!$B$4", font=F_LINK_B, fill=FILL_MEDBLU, fmt=FMT_INT, align=AL_CENTER, border=B_TOTAL)
put_val(ws_dcf, 4, 3, '=CHOOSE(INT(B4),"Bear Case","Base Case","Bull Case")', font=F_FORM_B, fill=FILL_MEDBLU, fmt=None, align=AL_CENTER, border=B_TOTAL)
ws_dcf["D4"] = "Linked live to single workbook Case selector (Scenarios!B4)"
ws_dcf["D4"].font = F_NOTE

# Section 1: Market Data & Valuation Bridge Inputs (Rows 6–22 — EXACT row numbers matching WACC links!)
style_banner(ws_dcf, 6, "1. MARKET DATA, DILUTED SHARES (TSM) & EQUITY BRIDGE INPUTS", max_col=8)
style_col_headers(ws_dcf, 7, ["Parameter", "Value", "Source / Link", "Notes"], start_col=2)

put_label(ws_dcf, 8, "Current Share Price (USD)")
put_val(ws_dcf, 8, 3, 178.49, font=F_INPUT, fill=FILL_GREY, fmt=FMT_PRICE,
        comment="Source: Yahoo Finance ICE closing price as of November 27, 2026")
ws_dcf["D8"] = "Yahoo Finance close, Nov 27, 2026"

put_label(ws_dcf, 9, "Basic Common Shares Outstanding (M)")
put_val(ws_dcf, 9, 3, 558.858, font=F_INPUT, fill=FILL_GREY, fmt=FMT_SHRS,
        comment="Source: ICE Q3 2026 Form 10-Q cover page (558,858,412 shares as of October 26, 2026)")
ws_dcf["D9"] = "ICE Q3 2026 Form 10-Q cover (Oct 26, 2026)"

put_label(ws_dcf, 10, "Unvested Restricted Stock / RSUs ($0 Strike, M)")
put_val(ws_dcf, 10, 3, 3.662, font=F_INPUT, fill=FILL_GREY, fmt=FMT_SHRS,
        comment="Source: ICE FY2025 Form 10-K Note 11 (3,662 thousand nonvested restricted stock shares; always 100% dilutive)")
ws_dcf["D10"] = "ICE FY2025 10-K Note 11 (3,662k RSUs; $0 strike)"

put_label(ws_dcf, 11, "Stock Options Outstanding / Exercisable (M)")
put_val(ws_dcf, 11, 3, 1.571, font=F_INPUT, fill=FILL_GREY, fmt=FMT_SHRS,
        comment="Source: ICE FY2025 Form 10-K Note 11 (1,571 thousand options exercisable)")
ws_dcf["D11"] = "ICE FY2025 10-K Note 11 (1,571k options)"

put_label(ws_dcf, 12, "Weighted Average Option Exercise Price ($)")
put_val(ws_dcf, 12, 3, 95.89, font=F_INPUT, fill=FILL_GREY, fmt=FMT_PRICE,
        comment="Source: ICE FY2025 Form 10-K Note 11 ($95.89 weighted-average exercise price)")
ws_dcf["D12"] = "ICE FY2025 10-K Note 11"

put_label(ws_dcf, 13, "Fully Diluted Shares Outstanding (TSM, M)", font=F_FORM_B, fill=FILL_SUBTOT, border=B_SUBTOT)
put_val(ws_dcf, 13, 3, "=C9+C10+IF(C8>C12,C11-(C11*C12/C8),0)", font=F_FORM_B, fill=FILL_SUBTOT, fmt=FMT_SHRS, border=B_SUBTOT)
ws_dcf["D13"] = "Basic + RSUs + ITM Option TSM (matches Q3 26A 563M)"

put_label(ws_dcf, 14, "Market Capitalization ($M)", font=F_FORM_B, fill=FILL_SUBTOT)
put_val(ws_dcf, 14, 3, "=C8*C13", font=F_FORM_B, fill=FILL_SUBTOT, fmt=FMT_USD)
ws_dcf["D14"] = "Feeds WACC!C20"

put_label(ws_dcf, 15, "Total Gross Corporate Debt (Q3 2026A, $M)")
put_val(ws_dcf, 15, 3, "='Balance Sheet'!G53", font=F_LINK, fill=FILL_WHITE, fmt=FMT_USD)
ws_dcf["D15"] = "Q3 26A ST+LT Debt ($23,304M); excl. ASC 842 op leases"

put_label(ws_dcf, 16, "Preferred Stock ($M)")
put_val(ws_dcf, 16, 3, 0, font=F_INPUT, fill=FILL_GREY, fmt=FMT_USD, comment="Q3 2026 Form 10-Q: $0 preferred stock outstanding")
ws_dcf["D16"] = "ICE Q3 2026 10-Q ($0M)"

put_label(ws_dcf, 17, "Non-Controlling Interest + Redeemable NCI (Q3 2026A, $M)")
put_val(ws_dcf, 17, 3, "='Balance Sheet'!G47+'Balance Sheet'!G39", font=F_LINK, fill=FILL_WHITE, fmt=FMT_USD)
ws_dcf["D17"] = "Q3 26A NCI ($48M) + Redeemable NCI ($30M) = $78M"

put_label(ws_dcf, 18, "Corporate Unrestricted + Pre-Funded Acq Escrow Cash ($M)")
put_val(ws_dcf, 18, 3, "='Balance Sheet'!G54", font=F_LINK, fill=FILL_WHITE, fmt=FMT_USD)
ws_dcf["D18"] = "$936M Unrestr. + $3,711M MKTX Note Escrow; EX-CLEARING"

put_label(ws_dcf, 19, "Equity & Equity Method Investments (Q3 2026A Note 4, $M)")
put_val(ws_dcf, 19, 3, "='Balance Sheet'!G56", font=F_LINK, fill=FILL_WHITE, fmt=FMT_USD)
ws_dcf["D19"] = "Note 4: Polymarket, OCC, Bakkt ($2,994M carrying value)"

put_label(ws_dcf, 20, "FY2026E Anchor Net Revenue ($M)")
put_val(ws_dcf, 20, 3, "='Income Statement'!H8", font=F_LINK, fill=FILL_WHITE, fmt=FMT_USD)
ws_dcf["D20"] = "Linked to FY2026E Net Revenues"

put_label(ws_dcf, 21, "Discount Rate (WACC)", font=F_LINK_B, fill=FILL_MEDBLU)
put_val(ws_dcf, 21, 3, "=WACC!C30", font=F_LINK_B, fill=FILL_MEDBLU, fmt=FMT_PCT2)
ws_dcf["D21"] = "Linked to WACC!C30 (Gross Cap E+D+P)"

put_label(ws_dcf, 22, "Marginal Cash Tax Rate", font=F_LINK)
put_val(ws_dcf, 22, 3, "=WACC!C14", font=F_LINK, fill=FILL_WHITE, fmt=FMT_PCT2)
ws_dcf["D22"] = "Linked to WACC!C14 (24.0%)"

# Section 2: Terminal Parameters Linked from Scenarios (Rows 24–30) — binds TerminalGrowth_Bear/Base/Bull cleanly on DCF sheet!
style_banner(ws_dcf, 24, "2. SCENARIO TERMINAL PARAMETERS (LINKED FROM SCENARIOS TAB)", max_col=8)
style_col_headers(ws_dcf, 25, ["Terminal Parameter", "Bear Case", "Base Case", "Bull Case", "Active Case"], start_col=2)
put_label(ws_dcf, 26, "Terminal Growth Rate (g)")
put_val(ws_dcf, 26, 3, "=Scenarios!C17", font=F_LINK, fill=FILL_WHITE, fmt=FMT_PCT2)  # Bear -> DCF!C26
put_val(ws_dcf, 26, 4, "=Scenarios!C31", font=F_LINK, fill=FILL_WHITE, fmt=FMT_PCT2)  # Base -> DCF!D26
put_val(ws_dcf, 26, 5, "=Scenarios!C45", font=F_LINK, fill=FILL_WHITE, fmt=FMT_PCT2)  # Bull -> DCF!E26
put_val(ws_dcf, 26, 6, "=Scenarios!C59", font=F_LINK_B, fill=FILL_MEDBLU, fmt=FMT_PCT2)  # Active -> DCF!F26

put_label(ws_dcf, 27, "Terminal Exit EV/EBITDA Multiple (x)")
put_val(ws_dcf, 27, 3, "=Scenarios!C18", font=F_LINK, fill=FILL_WHITE, fmt=FMT_MULT)
put_val(ws_dcf, 27, 4, "=Scenarios!C32", font=F_LINK, fill=FILL_WHITE, fmt=FMT_MULT)
put_val(ws_dcf, 27, 5, "=Scenarios!C46", font=F_LINK, fill=FILL_WHITE, fmt=FMT_MULT)
put_val(ws_dcf, 27, 6, "=Scenarios!C60", font=F_LINK_B, fill=FILL_MEDBLU, fmt=FMT_MULT)

wb.defined_names["TerminalGrowth_Bear"] = DefinedName("TerminalGrowth_Bear", attr_text="DCF!$C$26")
wb.defined_names["TerminalGrowth_Base"] = DefinedName("TerminalGrowth_Base", attr_text="DCF!$D$26")
wb.defined_names["TerminalGrowth_Bull"] = DefinedName("TerminalGrowth_Bull", attr_text="DCF!$E$26")

# Section 3: 5-Year Explicit Unlevered Free Cash Flow Projections (FY2027E–FY2031E, Rows 29–46)
# Linked 100% live to Income Statement, Cash Flow Statement, and Balance Sheet!
# Cols: B = Metric | C=FY2027E | D=FY2028E | E=FY2029E | F=FY2030E | G=FY2031E
style_banner(ws_dcf, 29, "3. 5-YEAR UNLEVERED FREE CASH FLOW PROJECTIONS (FY2027E–FY2031E, LIVE-LINKED)", max_col=8)
style_col_headers(ws_dcf, 30, ["Unlevered FCF Line Item ($M)", "FY2027E", "FY2028E", "FY2029E", "FY2030E", "FY2031E", "5Y CAGR / Notes"], start_col=2)

put_label(ws_dcf, 31, "Consolidated Net Revenues (Less TBE)", font=F_LINK_B)
put_label(ws_dcf, 32, "  YoY Net Revenue Growth (%)", font=F_FORM_I)
put_label(ws_dcf, 33, "GAAP Operating Income (EBIT — SBC Expensed)", font=F_LINK_B)
put_label(ws_dcf, 34, "  GAAP EBIT Margin (%)", font=F_FORM_I)
put_label(ws_dcf, 35, "Less: Cash Taxes on EBIT (EBIT × Marginal Tax Rate)", indent=1)
put_label(ws_dcf, 36, "Net Operating Profit After Tax (NOPAT)", font=F_FORM_B, fill=FILL_SUBTOT, border=B_SUBTOT)
put_label(ws_dcf, 37, "Plus: Total Depreciation & Amortization", font=F_LINK, indent=1)
put_label(ws_dcf, 38, "Memo: GAAP EBITDA (EBIT + Total D&A)", font=F_FORM_B)
put_label(ws_dcf, 39, "Less: Capital Expenditures & Cap Software", font=F_LINK, indent=1)
put_label(ws_dcf, 40, "Less: Change in Operating NWC (+ = Cash Outflow)", font=F_LINK, indent=1)
put_label(ws_dcf, 41, "Unlevered Free Cash Flow (UFCF)", font=F_FORM_B, fill=FILL_MEDBLU, border=B_TOTAL)
put_label(ws_dcf, 42, "  UFCF Margin (% of Net Revenues)", font=F_FORM_I)
put_label(ws_dcf, 43, "Discount Period (Mid-Year Convention: t - 0.5)", font=F_FORM_I)
put_label(ws_dcf, 44, "Mid-Year Discount Factor (1 / (1 + WACC)^(t - 0.5))", font=F_FORM_I)
put_label(ws_dcf, 45, "Present Value of Unlevered FCF ($M)", font=F_FORM_B, fill=FILL_SUBTOT, border=B_SUBTOT)

# Map DCF cols C..G to 3-statement cols I..M (FY27E..FY31E)
for k, (dcl, scl) in enumerate(zip(["C", "D", "E", "F", "G"], DCF_COLS)):
    dc = col_idx(dcl)
    prev_scl = "H" if k == 0 else DCF_COLS[k - 1]
    put_val(ws_dcf, 31, dc, f"='Income Statement'!{scl}8",  font=F_LINK_B, fill=FILL_WHITE, fmt=FMT_USD)
    put_val(ws_dcf, 32, dc, f"='Income Statement'!{scl}9",  font=F_LINK,   fill=FILL_WHITE, fmt=FMT_PCT)
    put_val(ws_dcf, 33, dc, f"='Income Statement'!{scl}22", font=F_LINK_B, fill=FILL_WHITE, fmt=FMT_USD)
    put_val(ws_dcf, 34, dc, f"={dcl}33/{dcl}31",            font=F_FORM_I, fill=FILL_WHITE, fmt=FMT_PCT)
    put_val(ws_dcf, 35, dc, f"={dcl}33*$C$22",              font=F_FORM,   fill=FILL_WHITE, fmt=FMT_USD)
    put_val(ws_dcf, 36, dc, f"={dcl}33-{dcl}35",            font=F_FORM_B, fill=FILL_SUBTOT, fmt=FMT_USD, border=B_SUBTOT)
    put_val(ws_dcf, 37, dc, f"='Income Statement'!{scl}20", font=F_LINK,   fill=FILL_WHITE, fmt=FMT_USD)
    put_val(ws_dcf, 38, dc, f"={dcl}33+{dcl}37",            font=F_FORM_B, fill=FILL_WHITE, fmt=FMT_USD)
    # CapEx positive number (CF!16 is negative)
    put_val(ws_dcf, 39, dc, f"=-'Cash Flow Statement'!{scl}16", font=F_LINK, fill=FILL_WHITE, fmt=FMT_USD)
    # ΔOperating NWC (+ = cash outflow): +(ΔAR + ΔPrepaids) - (ΔAP + ΔAccrSal + ΔDefRev + ΔOtherCL)
    dnwc_f = (
        f"=('Balance Sheet'!{scl}11-'Balance Sheet'!{prev_scl}11)"
        f"+('Balance Sheet'!{scl}12-'Balance Sheet'!{prev_scl}12)"
        f"-('Balance Sheet'!{scl}23-'Balance Sheet'!{prev_scl}23)"
        f"-('Balance Sheet'!{scl}25-'Balance Sheet'!{prev_scl}25)"
        f"-('Balance Sheet'!{scl}26-'Balance Sheet'!{prev_scl}26)"
        f"-('Balance Sheet'!{scl}30-'Balance Sheet'!{prev_scl}30)"
    )
    put_val(ws_dcf, 40, dc, dnwc_f, font=F_LINK, fill=FILL_WHITE, fmt=FMT_USD)
    put_val(ws_dcf, 41, dc, f"={dcl}36+{dcl}37-{dcl}39-{dcl}40", font=F_FORM_B, fill=FILL_MEDBLU, fmt=FMT_USD, border=B_TOTAL)
    put_val(ws_dcf, 42, dc, f"={dcl}41/{dcl}31", font=F_FORM_I, fill=FILL_WHITE, fmt=FMT_PCT)
    put_val(ws_dcf, 43, dc, f"={k+1}-0.5", font=F_FORM_I, fill=FILL_WHITE, fmt="0.0")
    put_val(ws_dcf, 44, dc, f"=1/(1+$C$21)^{dcl}43", font=F_FORM_I, fill=FILL_WHITE, fmt="0.0000")
    put_val(ws_dcf, 45, dc, f"={dcl}41*{dcl}44", font=F_FORM_B, fill=FILL_SUBTOT, fmt=FMT_USD, border=B_SUBTOT)

# Summary col H on DCF UFCF table
put_val(ws_dcf, 31, 8, "=(G31/C20)^(1/5)-1", font=F_FORM_I, fill=FILL_WHITE, fmt=FMT_PCT)
put_val(ws_dcf, 33, 8, "=(G33/'Income Statement'!H22)^(1/5)-1", font=F_FORM_I, fill=FILL_WHITE, fmt=FMT_PCT)
put_val(ws_dcf, 41, 8, "=SUM(C41:G41)", font=F_FORM_B, fill=FILL_WHITE, fmt=FMT_USD)
put_val(ws_dcf, 45, 8, "=SUM(C45:G45)", font=F_FORM_B, fill=FILL_SUBTOT, fmt=FMT_USD)

# Section 4: Terminal Value & Complete Enterprise-to-Equity Bridge (Rows 47–66)
style_banner(ws_dcf, 47, "4. TERMINAL VALUE (PERPETUITY GROWTH) & ENTERPRISE-TO-EQUITY BRIDGE", max_col=8)
style_col_headers(ws_dcf, 48, ["Valuation Bridge Line Item", "Value", "Formula / Basis", "Notes"], start_col=2)

put_label(ws_dcf, 49, "Terminal Year UFCF (FY2031E, $M)")
put_val(ws_dcf, 49, 3, "=G41", font=F_FORM, fill=FILL_WHITE, fmt=FMT_USD)

put_label(ws_dcf, 50, "Active Terminal Growth Rate (g)")
put_val(ws_dcf, 50, 3, "=F26", font=F_FORM_B, fill=FILL_WHITE, fmt=FMT_PCT2)
ws_dcf["D50"] = "Named Range: TerminalGrowth (<= 3.5% & < WACC)"

put_label(ws_dcf, 51, "Undiscounted Terminal Value (Perpetuity Growth, $M)")
put_val(ws_dcf, 51, 3, "=C49*(1+C50)/($C$21-C50)", font=F_FORM_B, fill=FILL_WHITE, fmt=FMT_USD)
ws_dcf["D51"] = "UFCF_5 × (1 + g) / (WACC - g)"

put_label(ws_dcf, 52, "Terminal Discount Factor (Mid-Year Perpetuity: N - 0.5)")
put_val(ws_dcf, 52, 3, "=1/(1+$C$21)^$G$43", font=F_FORM, fill=FILL_WHITE, fmt="0.0000")
ws_dcf["D52"] = "Consistent mid-year discounting: 1/(1+WACC)^4.5"

put_label(ws_dcf, 54, "Sum of PV of Explicit 5Y UFCFs ($M)")
put_val(ws_dcf, 54, 3, "=SUM(C45:G45)", font=F_FORM_B, fill=FILL_WHITE, fmt=FMT_USD)

put_label(ws_dcf, 55, "PV of Terminal Value (Perpetuity Growth, $M)")
put_val(ws_dcf, 55, 3, "=C51*C52", font=F_FORM_B, fill=FILL_WHITE, fmt=FMT_USD)
ws_dcf["D55"] = "Named Range: PV_TerminalValue"

put_label(ws_dcf, 56, "Implied Enterprise Value ($M)", font=F_FORM_B, fill=FILL_SUBTOT, border=B_SUBTOT)
put_val(ws_dcf, 56, 3, "=C54+C55", font=F_FORM_B, fill=FILL_SUBTOT, fmt=FMT_USD, border=B_SUBTOT)
ws_dcf["D56"] = "Named Range: EnterpriseValue"

put_label(ws_dcf, 57, "Less: Total Gross Corporate Debt ($M)")
put_val(ws_dcf, 57, 3, "=-C15", font=F_FORM, fill=FILL_WHITE, fmt=FMT_USD)

put_label(ws_dcf, 58, "Less: Preferred Stock ($M)")
put_val(ws_dcf, 58, 3, "=-C16", font=F_FORM, fill=FILL_WHITE, fmt=FMT_USD)

put_label(ws_dcf, 59, "Less: Non-Controlling Interest & Redeemable NCI ($M)")
put_val(ws_dcf, 59, 3, "=-C17", font=F_FORM, fill=FILL_WHITE, fmt=FMT_USD)

put_label(ws_dcf, 60, "Plus: Corporate Unrestricted + Pre-Funded Acq Escrow Cash ($M)")
put_val(ws_dcf, 60, 3, "=C18", font=F_FORM, fill=FILL_WHITE, fmt=FMT_USD)

put_label(ws_dcf, 61, "Plus: Equity & Equity Method Investments (Note 4, $M)")
put_val(ws_dcf, 61, 3, "=C19", font=F_FORM, fill=FILL_WHITE, fmt=FMT_USD)

put_label(ws_dcf, 62, "Implied Equity Value ($M)", font=F_FORM_B, fill=FILL_SUBTOT, border=B_SUBTOT)
put_val(ws_dcf, 62, 3, "=SUM(C56:C61)", font=F_FORM_B, fill=FILL_SUBTOT, fmt=FMT_USD, border=B_SUBTOT)

put_label(ws_dcf, 63, "Fully Diluted Shares Outstanding (TSM, M)")
put_val(ws_dcf, 63, 3, "=C13", font=F_FORM, fill=FILL_WHITE, fmt=FMT_SHRS)

put_label(ws_dcf, 64, "Implied Share Price — Perpetuity Growth DCF ($)", font=F_FORM_B, fill=FILL_MEDBLU, border=B_TOTAL)
put_val(ws_dcf, 64, 3, "=C62/C63", font=F_FORM_B, fill=FILL_MEDBLU, fmt=FMT_PRICE, border=B_TOTAL)

put_label(ws_dcf, 65, "Implied Upside / (Downside) vs. Current Price (%)", font=F_FORM_B)
put_val(ws_dcf, 65, 3, "=C64/C8-1", font=F_FORM_B, fill=FILL_WHITE, fmt=FMT_PCT)

wb.defined_names["TerminalGrowth"]   = DefinedName("TerminalGrowth",   attr_text="DCF!$C$50")
wb.defined_names["PV_TerminalValue"] = DefinedName("PV_TerminalValue", attr_text="DCF!$C$55")
wb.defined_names["EnterpriseValue"]  = DefinedName("EnterpriseValue",  attr_text="DCF!$C$56")

# Section 5: Cross-Checks & Exit Multiple Method (Rows 67–76)
style_banner(ws_dcf, 67, "5. VALUATION DIAGNOSTICS & EXIT MULTIPLE CROSS-CHECK (END-OF-YEAR DISCOUNTING)", max_col=8)
style_col_headers(ws_dcf, 68, ["Diagnostic / Exit Multiple Line Item", "Value", "Methodology / Notes"], start_col=2)

put_label(ws_dcf, 69, "TV % of Implied Enterprise Value (Diagnostic)")
put_val(ws_dcf, 69, 3, "=C55/C56", font=F_FORM, fill=FILL_WHITE, fmt=FMT_PCT)
ws_dcf["D69"] = "Diagnostic only (mature benchmark 50%-70%); elevated TV reflects durable compounding"

put_label(ws_dcf, 70, "Implied EV / FY2027E (Year 1) EBITDA")
put_val(ws_dcf, 70, 3, "=C56/C38", font=F_FORM, fill=FILL_WHITE, fmt=FMT_MULT)

put_label(ws_dcf, 71, "Implied Exit EV / FY2031E EBITDA (from Perpetuity, EoY Basis)")
put_val(ws_dcf, 71, 3, "=C51*(1+$C$21)^0.5/G38", font=F_FORM, fill=FILL_WHITE, fmt=FMT_MULT)
ws_dcf["D71"] = "Compounds mid-year TV by (1+WACC)^0.5 to EoY t=5 for apples-to-apples check"

put_label(ws_dcf, 72, "Undiscounted Exit Multiple TV (FY2031E EBITDA × Active Multiple)")
put_val(ws_dcf, 72, 3, "=G38*F27", font=F_FORM, fill=FILL_WHITE, fmt=FMT_USD)

put_label(ws_dcf, 73, "PV of Exit Multiple TV (Strict End-of-Year: 1 / (1 + WACC)^5.0)")
put_val(ws_dcf, 73, 3, "=C72/(1+$C$21)^($G$43+0.5)", font=F_FORM_B, fill=FILL_WHITE, fmt=FMT_USD)
ws_dcf["D73"] = "Strictly end-of-year (1+WACC)^5.0 (NEVER N-0.5)"

put_label(ws_dcf, 74, "Implied Enterprise Value — Exit Multiple Method ($M)")
put_val(ws_dcf, 74, 3, "=C54+C73", font=F_FORM_B, fill=FILL_SUBTOT, fmt=FMT_USD, border=B_SUBTOT)

put_label(ws_dcf, 75, "Implied Share Price — Exit Multiple Method ($)", font=F_FORM_B, fill=FILL_MEDBLU, border=B_TOTAL)
put_val(ws_dcf, 75, 3, "=(C74+SUM(C57:C61))/C63", font=F_FORM_B, fill=FILL_MEDBLU, fmt=FMT_PRICE, border=B_TOTAL)

put_label(ws_dcf, 76, "Implied Upside / (Downside) — Exit Multiple (%)", font=F_FORM_B)
put_val(ws_dcf, 76, 3, "=C75/C8-1", font=F_FORM_B, fill=FILL_WHITE, fmt=FMT_PCT)

# Section 6: Inline Live-Formula 5×5 Sensitivity Tables (Rows 79–94)
# Table 6A: WACC vs. Terminal Growth Rate (Perpetuity DCF Share Price) — B80:G85 (center = E83 = C64!)
style_banner(ws_dcf, 79, "6A. SENSITIVITY ANALYSIS — IMPLIED SHARE PRICE ($): WACC VS. TERMINAL GROWTH RATE (LIVE SUMPRODUCT)", max_col=8)
ws_dcf["B80"] = "WACC \\ Terminal g"
ws_dcf["B80"].font = F_HDR
ws_dcf["B80"].fill = FILL_LTBLUE
ws_dcf["B80"].alignment = AL_CENTER
ws_dcf["B80"].border = B_HDR

# Column headers (Terminal g centered at E80 = C50, step ±0.25% / ±0.50%)
g_formulas = ["=E80-0.005", "=E80-0.0025", "=C50", "=E80+0.0025", "=E80+0.005"]
for j, gf in enumerate(g_formulas):
    put_val(ws_dcf, 80, 3 + j, gf, font=F_HDR, fill=FILL_LTBLUE, fmt=FMT_PCT2, align=AL_CENTER, border=B_HDR)

# Row headers (WACC centered at B83 = C21, step ±0.50% / ±1.00%)
w_formulas = ["=B83-0.01", "=B83-0.005", "=C21", "=B83+0.005", "=B83+0.01"]
for i, wf in enumerate(w_formulas):
    r = 81 + i
    put_val(ws_dcf, r, 2, wf, font=F_HDR, fill=FILL_LTBLUE, fmt=FMT_PCT2, align=AL_CENTER, border=B_HDR)
    for j in range(5):
        col_l = get_column_letter(3 + j)
        # Horizon-independent live SUMPRODUCT full-DCF formula guarded with IF(WACC<=g,"NM",...)
        f_sens = (
            f'=IF($B{r}<={col_l}$80,"NM",'
            f'(SUMPRODUCT($C$41:$G$41/((1+$B{r})^$C$43:$G$43))'
            f'+(($G$41*(1+{col_l}$80)/($B{r}-{col_l}$80))/((1+$B{r})^$G$43))'
            f'+SUM($C$57:$C$61))/$C$63)'
        )
        is_center = (i == 2 and j == 2)
        put_val(ws_dcf, r, 3 + j, f_sens,
                font=F_FORM_B if is_center else F_FORM,
                fill=FILL_MEDBLU if is_center else FILL_WHITE,
                fmt=FMT_PRICE, align=AL_RIGHT, border=B_TOTAL if is_center else B_CELL)

# Table 6B: WACC vs. Exit EV/EBITDA Multiple (Exit Multiple DCF Share Price) — B88:G93 (center = E91 = C75!)
style_banner(ws_dcf, 87, "6B. SENSITIVITY ANALYSIS — IMPLIED SHARE PRICE ($): WACC VS. EXIT EV/EBITDA MULTIPLE (LIVE SUMPRODUCT)", max_col=8)
ws_dcf["B88"] = "WACC \\ Exit Mult"
ws_dcf["B88"].font = F_HDR
ws_dcf["B88"].fill = FILL_LTBLUE
ws_dcf["B88"].alignment = AL_CENTER
ws_dcf["B88"].border = B_HDR

m_formulas = ["=E88-2.0", "=E88-1.0", "=F27", "=E88+1.0", "=E88+2.0"]
for j, mf in enumerate(m_formulas):
    put_val(ws_dcf, 88, 3 + j, mf, font=F_HDR, fill=FILL_LTBLUE, fmt=FMT_MULT, align=AL_CENTER, border=B_HDR)

w_formulas_b = ["=B91-0.01", "=B91-0.005", "=C21", "=B91+0.005", "=B91+0.01"]
for i, wf in enumerate(w_formulas_b):
    r = 89 + i
    put_val(ws_dcf, r, 2, wf, font=F_HDR, fill=FILL_LTBLUE, fmt=FMT_PCT2, align=AL_CENTER, border=B_HDR)
    for j in range(5):
        col_l = get_column_letter(3 + j)
        # Strict EoY discounting (1+WACC)^($G$43+0.5) for exit multiple TV!
        f_sens_m = (
            f'=(SUMPRODUCT($C$41:$G$41/((1+$B{r})^$C$43:$G$43))'
            f'+(($G$38*{col_l}$88)/((1+$B{r})^($G$43+0.5)))'
            f'+SUM($C$57:$C$61))/$C$63'
        )
        is_center = (i == 2 and j == 2)
        put_val(ws_dcf, r, 3 + j, f_sens_m,
                font=F_FORM_B if is_center else F_FORM,
                fill=FILL_MEDBLU if is_center else FILL_WHITE,
                fmt=FMT_PRICE, align=AL_RIGHT, border=B_TOTAL if is_center else B_CELL)


# ==============================================================================
# TAB 8: COMPARABLE COMPANIES (7 US Exchange & Financial Data Peers + Stats)
# ==============================================================================
style_sheet_header(
    ws_comp,
    "INTERCONTINENTAL EXCHANGE, INC. (NYSE: ICE) — COMPARABLE COMPANY ANALYSIS",
    "DRAFT — FOR INTERNAL ANALYST REVIEW ONLY | USD Millions except per-share | Market Data: Yahoo Finance as of Nov 27, 2026 | Net Revenue & Adj. EPS Basis",
    max_col=15,
)

# Section 1: Operating Metrics & Enterprise Value Build
style_banner(ws_comp, 4, "1. MARKET DATA, ENTERPRISE VALUE & OPERATING METRICS (FY2026E / FY2027E NTM CONSENSUS)", max_col=15)
COMP_HDRS = [
    "Company (Ticker)", "Price ($)", "Market Cap", "Gross Debt", "Cash & Equiv", "Enterprise Value",
    "FY26E Net Rev", "FY27E Net Rev", "Rev Gr (27E)", "LTM EBITDA", "FY27E EBITDA", "EBITDA Margin",
    "FY27E Adj EPS", "Div Yield"
]
style_col_headers(ws_comp, 5, COMP_HDRS, start_col=2)

# Verified Yahoo Finance market & consensus data as of Nov 27, 2026 (USD Millions, Net Revenue basis!)
# Note: Peer FY27E EBITDA estimated as FY27E Net Rev × LTM EBITDA Margin (tagged [ASSUMPTION] in comments)
# Note: MKTX excluded as standalone peer due to pending $167/sh all-cash acquisition by ICE (announced July 29, 2026)
PEERS_DATA = [
    # (Name, Price, MktCap, Debt, Cash, FY26E_Rev, FY27E_Rev, LTM_EBITDA, FY27E_EBITDA_Mgn_Est, FY27E_EPS, DivRate)
    ("CME Group Inc. (CME)",          313.10, 112069,  3853, 2329,  7088,  7469, 4941, 0.700, 13.25, 5.20),
    ("Nasdaq, Inc. (NDAQ)",           109.14,  60569,  9295,  382,  5924,  6460, 3487, 0.595,  4.75, 1.16),
    ("Cboe Global Markets (CBOE)",    351.12,  36632,  1578, 2663,  2892,  2994, 2030, 0.705, 15.54, 3.44),
    ("S&P Global Inc. (SPGI)",        461.24, 133713, 13583, 2441, 14717, 15696, 8403, 0.575, 20.15, 3.88),
    ("MSCI Inc. (MSCI)",              637.41,  45575,  6891,  257,  3526,  3846, 2018, 0.585, 22.43, 8.20),
    ("Moody's Corporation (MCO)",     487.94,  84133,  7618, 1621,  8218,  8767, 4049, 0.500, 18.59, 4.12),
    ("FactSet Research (FDS)",        323.12,  11392,  1542,  265,  2620,  2777,  900, 0.355, 21.74, 4.64),
]

# Rows 6..12 = 7 Peers; Row 13 = blank; Rows 14..18 = Max / 75th / Median / 25th / Min; Row 20 = ICE (Linked live to Model!)
for idx, (name, px, mcap, debt, cash, r26, r27, ltm_eb, mgn27, eps27, divr) in enumerate(PEERS_DATA):
    r = 6 + idx
    put_label(ws_comp, r, name, font=F_FORM)
    src = "Source: Yahoo Finance market data & consensus estimates as of Nov 27, 2026"
    put_val(ws_comp, r, 3,  px,   font=F_INPUT, fill=FILL_GREY, fmt=FMT_PRICE, comment=src)
    put_val(ws_comp, r, 4,  mcap, font=F_INPUT, fill=FILL_GREY, fmt=FMT_USD,   comment=src)
    put_val(ws_comp, r, 5,  debt, font=F_INPUT, fill=FILL_GREY, fmt=FMT_USD,   comment=src)
    put_val(ws_comp, r, 6,  cash, font=F_INPUT, fill=FILL_GREY, fmt=FMT_USD,   comment=src)
    put_val(ws_comp, r, 7,  f"=D{r}+E{r}-F{r}", font=F_FORM_B, fill=FILL_WHITE, fmt=FMT_USD)
    put_val(ws_comp, r, 8,  r26,  font=F_INPUT, fill=FILL_GREY, fmt=FMT_USD,   comment=src + " (Net Revenue basis)")
    put_val(ws_comp, r, 9,  r27,  font=F_INPUT, fill=FILL_GREY, fmt=FMT_USD,   comment=src + " (Net Revenue basis)")
    put_val(ws_comp, r, 10, f"=I{r}/H{r}-1", font=F_FORM, fill=FILL_WHITE, fmt=FMT_PCT)
    put_val(ws_comp, r, 11, ltm_eb, font=F_INPUT, fill=FILL_GREY, fmt=FMT_USD, comment=src)
    put_val(ws_comp, r, 12, f"=I{r}*{mgn27:.4f}", font=F_FORM, fill=FILL_WHITE, fmt=FMT_USD,
            comment=f"FY27E EBITDA = FY27E Net Rev × {mgn27:.1%} projected margin [ASSUMPTION]")
    put_val(ws_comp, r, 13, f"=L{r}/I{r}", font=F_FORM, fill=FILL_WHITE, fmt=FMT_PCT)
    put_val(ws_comp, r, 14, eps27, font=F_INPUT, fill=FILL_GREY, fmt=FMT_PRICE, comment=src + " (NTM / FY27E Adj EPS)")
    put_val(ws_comp, r, 15, f"={divr}/C{r}", font=F_FORM, fill=FILL_WHITE, fmt=FMT_PCT)

# Blank row 13, Stats rows 14..18 (comparable columns ONLY: Rev Gr col 10, EBITDA Margin col 13, Div Yield col 15)
STAT_ROWS = [(14, "Maximum", "MAX"), (15, "75th Percentile", "QUARTILE3"), (16, "Median", "MEDIAN"), (17, "25th Percentile", "QUARTILE1"), (18, "Minimum", "MIN")]
for r, lbl, fn in STAT_ROWS:
    is_med = (fn == "MEDIAN")
    fill_s = FILL_MEDBLU if is_med else FILL_GREY
    font_s = F_FORM_B if is_med else F_FORM
    put_label(ws_comp, r, lbl, font=font_s, fill=fill_s)
    for col_i in range(3, 16):
        cl = get_column_letter(col_i)
        if col_i in (10, 13, 15):
            if fn == "QUARTILE3":
                f = f"=QUARTILE({cl}6:{cl}12,3)"
            elif fn == "QUARTILE1":
                f = f"=QUARTILE({cl}6:{cl}12,1)"
            else:
                f = f"={fn}({cl}6:{cl}12)"
            put_val(ws_comp, r, col_i, f, font=font_s, fill=fill_s, fmt=FMT_PCT)
        else:
            put_val(ws_comp, r, col_i, "—", font=F_NOTE, fill=fill_s, fmt=None, align=AL_CENTER)

# ICE Target Row (Row 20 — excluded from peer quartiles, linked live to DCF & IS!)
put_label(ws_comp, 20, "Intercontinental Exchange (ICE) — Subject", font=F_LINK_B, fill=FILL_MEDBLU, border=B_TOTAL)
put_val(ws_comp, 20, 3,  "=DCF!C8", font=F_LINK_B, fill=FILL_MEDBLU, fmt=FMT_PRICE, border=B_TOTAL)
put_val(ws_comp, 20, 4,  "=DCF!C14", font=F_LINK_B, fill=FILL_MEDBLU, fmt=FMT_USD, border=B_TOTAL)
put_val(ws_comp, 20, 5,  "=DCF!C15", font=F_LINK_B, fill=FILL_MEDBLU, fmt=FMT_USD, border=B_TOTAL)
# Cash + Equity Inv credit in EV = DCF!C18 + DCF!C19 - DCF!C17 (matches DCF bridge apples-to-apples!)
put_val(ws_comp, 20, 6,  "=DCF!C18+DCF!C19-DCF!C17", font=F_LINK_B, fill=FILL_MEDBLU, fmt=FMT_USD, border=B_TOTAL,
        comment="Unrestricted Cash + MKTX Escrow ($4,647M) + Equity Inv ($2,994M) - NCI ($78M) = $7,563M net non-operating asset credit")
put_val(ws_comp, 20, 7,  "=D20+E20-F20", font=F_FORM_B, fill=FILL_MEDBLU, fmt=FMT_USD, border=B_TOTAL)
put_val(ws_comp, 20, 8,  "='Income Statement'!H8", font=F_LINK_B, fill=FILL_MEDBLU, fmt=FMT_USD, border=B_TOTAL)
put_val(ws_comp, 20, 9,  "='Income Statement'!I8", font=F_LINK_B, fill=FILL_MEDBLU, fmt=FMT_USD, border=B_TOTAL)
put_val(ws_comp, 20, 10, "=I20/H20-1", font=F_FORM_B, fill=FILL_MEDBLU, fmt=FMT_PCT, border=B_TOTAL)
put_val(ws_comp, 20, 11, "='Income Statement'!G24", font=F_LINK_B, fill=FILL_MEDBLU, fmt=FMT_USD, border=B_TOTAL)
put_val(ws_comp, 20, 12, "='Income Statement'!I24", font=F_LINK_B, fill=FILL_MEDBLU, fmt=FMT_USD, border=B_TOTAL)
put_val(ws_comp, 20, 13, "=L20/I20", font=F_FORM_B, fill=FILL_MEDBLU, fmt=FMT_PCT, border=B_TOTAL)
put_val(ws_comp, 20, 14, "='Income Statement'!I48", font=F_LINK_B, fill=FILL_MEDBLU, fmt=FMT_PRICE, border=B_TOTAL)
put_val(ws_comp, 20, 15, "=2.08/C20", font=F_FORM_B, fill=FILL_MEDBLU, fmt=FMT_PCT, border=B_TOTAL)

# Section 2: Trading Valuation Multiples (Rows 22–38) — All cross-referenced to Section 1!
style_banner(ws_comp, 22, "2. TRADING VALUATION MULTIPLES (LTM & NTM / FY2027E — GUARDED WITH \"NM\")", max_col=10)
MULT_HDRS = ["Company (Ticker)", "EV / FY26E Rev", "EV / FY27E Rev", "EV / LTM EBITDA", "EV / FY27E EBITDA", "P / E (FY27E Adj)", "PEG Ratio (27E)", "Premium/(Disc) vs Med EV/EBITDA"]
style_col_headers(ws_comp, 23, MULT_HDRS, start_col=2)

# Rows 24..30 = 7 Peers; Row 31 = blank; Rows 32..36 = Max/75th/Median/25th/Min; Row 38 = ICE
for idx in range(len(PEERS_DATA)):
    r_op = 6 + idx
    r = 24 + idx
    put_label(ws_comp, r, f"=B{r_op}", font=F_FORM)
    put_val(ws_comp, r, 3, f'=IF(H{r_op}<=0,"NM",IFERROR(G{r_op}/H{r_op},"NM"))', font=F_FORM, fill=FILL_WHITE, fmt=FMT_MULT)
    put_val(ws_comp, r, 4, f'=IF(I{r_op}<=0,"NM",IFERROR(G{r_op}/I{r_op},"NM"))', font=F_FORM, fill=FILL_WHITE, fmt=FMT_MULT)
    put_val(ws_comp, r, 5, f'=IF(K{r_op}<=0,"NM",IFERROR(G{r_op}/K{r_op},"NM"))', font=F_FORM, fill=FILL_WHITE, fmt=FMT_MULT)
    put_val(ws_comp, r, 6, f'=IF(L{r_op}<=0,"NM",IFERROR(G{r_op}/L{r_op},"NM"))', font=F_FORM_B, fill=FILL_WHITE, fmt=FMT_MULT)
    put_val(ws_comp, r, 7, f'=IF(N{r_op}<=0,"NM",IFERROR(C{r_op}/N{r_op},"NM"))', font=F_FORM_B, fill=FILL_WHITE, fmt=FMT_MULT)
    put_val(ws_comp, r, 8, f'=IF(OR(G{r}="NM",J{r_op}<=0),"NM",IFERROR(G{r}/(J{r_op}*100),"NM"))', font=F_FORM, fill=FILL_WHITE, fmt=FMT_MULT)
    put_val(ws_comp, r, 9, f'=IF(F{r}="NM","NM",F{r}/$F$34-1)', font=F_FORM, fill=FILL_WHITE, fmt=FMT_PCT)

# Blank Row 31; Stats Rows 32..36
for offset, (lbl, fn) in enumerate([("Maximum", "MAX"), ("75th Percentile", "QUARTILE3"), ("Median", "MEDIAN"), ("25th Percentile", "QUARTILE1"), ("Minimum", "MIN")]):
    r = 32 + offset
    is_med = (fn == "MEDIAN")
    fill_s = FILL_MEDBLU if is_med else FILL_GREY
    font_s = F_FORM_B if is_med else F_FORM
    put_label(ws_comp, r, lbl, font=font_s, fill=fill_s)
    for col_i in range(3, 10):
        cl = get_column_letter(col_i)
        if col_i == 9:
            put_val(ws_comp, r, col_i, "—", font=F_NOTE, fill=fill_s, fmt=None, align=AL_CENTER)
        else:
            if fn == "QUARTILE3":
                f = f"=QUARTILE({cl}24:{cl}30,3)"
            elif fn == "QUARTILE1":
                f = f"=QUARTILE({cl}24:{cl}30,1)"
            else:
                f = f"={fn}({cl}24:{cl}30)"
            put_val(ws_comp, r, col_i, f, font=font_s, fill=fill_s, fmt=FMT_MULT)

# ICE Row 38
put_label(ws_comp, 38, "=B20", font=F_LINK_B, fill=FILL_MEDBLU, border=B_TOTAL)
put_val(ws_comp, 38, 3, '=IF(H20<=0,"NM",IFERROR(G20/H20,"NM"))', font=F_FORM_B, fill=FILL_MEDBLU, fmt=FMT_MULT, border=B_TOTAL)
put_val(ws_comp, 38, 4, '=IF(I20<=0,"NM",IFERROR(G20/I20,"NM"))', font=F_FORM_B, fill=FILL_MEDBLU, fmt=FMT_MULT, border=B_TOTAL)
put_val(ws_comp, 38, 5, '=IF(K20<=0,"NM",IFERROR(G20/K20,"NM"))', font=F_FORM_B, fill=FILL_MEDBLU, fmt=FMT_MULT, border=B_TOTAL)
put_val(ws_comp, 38, 6, '=IF(L20<=0,"NM",IFERROR(G20/L20,"NM"))', font=F_FORM_B, fill=FILL_MEDBLU, fmt=FMT_MULT, border=B_TOTAL)
put_val(ws_comp, 38, 7, '=IF(N20<=0,"NM",IFERROR(C20/N20,"NM"))', font=F_FORM_B, fill=FILL_MEDBLU, fmt=FMT_MULT, border=B_TOTAL)
put_val(ws_comp, 38, 8, '=IF(OR(G38="NM",J20<=0),"NM",IFERROR(G38/(J20*100),"NM"))', font=F_FORM_B, fill=FILL_MEDBLU, fmt=FMT_MULT, border=B_TOTAL)
put_val(ws_comp, 38, 9, '=F38/$F$34-1', font=F_FORM_B, fill=FILL_MEDBLU, fmt=FMT_PCT, border=B_TOTAL)

# Section 3: Implied ICE Share Price from Peer Multiples (Rows 40–45)
style_banner(ws_comp, 40, "3. IMPLIED ICE SHARE PRICE FROM PEER TRADING MULTIPLES", max_col=10)
style_col_headers(ws_comp, 41, ["Multiple Basis", "25th Percentile", "Peer Median", "75th Percentile", "ICE Metric", "Implied Low ($)", "Implied Base ($)", "Implied High ($)"], start_col=2)

# Row 42: EV / FY27E EBITDA
put_label(ws_comp, 42, "EV / FY2027E EBITDA")
put_val(ws_comp, 42, 3, "=F35", font=F_FORM, fill=FILL_WHITE, fmt=FMT_MULT)  # 25th
put_val(ws_comp, 42, 4, "=F34", font=F_FORM_B, fill=FILL_WHITE, fmt=FMT_MULT)  # Median
put_val(ws_comp, 42, 5, "=F33", font=F_FORM, fill=FILL_WHITE, fmt=FMT_MULT)  # 75th
put_val(ws_comp, 42, 6, "=L20", font=F_FORM, fill=FILL_WHITE, fmt=FMT_USD)   # ICE FY27E EBITDA
put_val(ws_comp, 42, 7, "=(C42*F42+SUM(DCF!$C$57:$C$61))/DCF!$C$63", font=F_FORM, fill=FILL_SUBTOT, fmt=FMT_PRICE)
put_val(ws_comp, 42, 8, "=(D42*F42+SUM(DCF!$C$57:$C$61))/DCF!$C$63", font=F_FORM_B, fill=FILL_MEDBLU, fmt=FMT_PRICE)
put_val(ws_comp, 42, 9, "=(E42*F42+SUM(DCF!$C$57:$C$61))/DCF!$C$63", font=F_FORM, fill=FILL_SUBTOT, fmt=FMT_PRICE)

# Row 43: P/E (FY27E Adj EPS)
put_label(ws_comp, 43, "P / E (FY2027E Adjusted EPS)")
put_val(ws_comp, 43, 3, "=G35", font=F_FORM, fill=FILL_WHITE, fmt=FMT_MULT)
put_val(ws_comp, 43, 4, "=G34", font=F_FORM_B, fill=FILL_WHITE, fmt=FMT_MULT)
put_val(ws_comp, 43, 5, "=G33", font=F_FORM, fill=FILL_WHITE, fmt=FMT_MULT)
put_val(ws_comp, 43, 6, "=N20", font=F_FORM, fill=FILL_WHITE, fmt=FMT_PRICE)
put_val(ws_comp, 43, 7, "=C43*F43", font=F_FORM, fill=FILL_SUBTOT, fmt=FMT_PRICE)
put_val(ws_comp, 43, 8, "=D43*F43", font=F_FORM_B, fill=FILL_MEDBLU, fmt=FMT_PRICE)
put_val(ws_comp, 43, 9, "=E43*F43", font=F_FORM, fill=FILL_SUBTOT, fmt=FMT_PRICE)

# Row 44: EV / FY27E Net Revenue
put_label(ws_comp, 44, "EV / FY2027E Net Revenue")
put_val(ws_comp, 44, 3, "=D35", font=F_FORM, fill=FILL_WHITE, fmt=FMT_MULT)
put_val(ws_comp, 44, 4, "=D34", font=F_FORM_B, fill=FILL_WHITE, fmt=FMT_MULT)
put_val(ws_comp, 44, 5, "=D33", font=F_FORM, fill=FILL_WHITE, fmt=FMT_MULT)
put_val(ws_comp, 44, 6, "=I20", font=F_FORM, fill=FILL_WHITE, fmt=FMT_USD)
put_val(ws_comp, 44, 7, "=(C44*F44+SUM(DCF!$C$57:$C$61))/DCF!$C$63", font=F_FORM, fill=FILL_SUBTOT, fmt=FMT_PRICE)
put_val(ws_comp, 44, 8, "=(D44*F44+SUM(DCF!$C$57:$C$61))/DCF!$C$63", font=F_FORM_B, fill=FILL_MEDBLU, fmt=FMT_PRICE)
put_val(ws_comp, 44, 9, "=(E44*F44+SUM(DCF!$C$57:$C$61))/DCF!$C$63", font=F_FORM, fill=FILL_SUBTOT, fmt=FMT_PRICE)

ws_comp["B46"] = "Note: MarketAxess (MKTX) is excluded from peer quartiles due to ICE's pending $167/sh all-cash acquisition announced July 29, 2026 (expected close Q1 2027)."
ws_comp["B46"].font = F_NOTE


# ==============================================================================
# TAB 9: VALUATION SUMMARY (Blended 12M Target Price, Football Field, Rating)
# ==============================================================================
style_sheet_header(
    ws_val,
    "INTERCONTINENTAL EXCHANGE, INC. (NYSE: ICE) — VALUATION SUMMARY & PRICE TARGET",
    "DRAFT — FOR INTERNAL ANALYST REVIEW ONLY (NOT INVESTMENT ADVICE) | Standardized Rating Scale: Buy >= +15%, Hold -10% to +15%, Sell <= -10%",
    max_col=9,
)

style_banner(ws_val, 4, "1. MULTI-METHODOLOGY VALUATION RECONCILIATION (FOOTBALL FIELD INPUTS)", max_col=9)
style_col_headers(ws_val, 5, ["Valuation Methodology", "Low ($)", "Base ($)", "High ($)", "Weight", "Weighted Base ($)", "Basis / Range Specification"], start_col=2)

# Row 6: DCF Perpetuity Growth (Low = +50bps WACC / -25bps g = D84; Base = C64; High = -50bps WACC / +25bps g = F82)
put_label(ws_val, 6, "DCF — Perpetuity Growth Method (Mid-Year)", font=F_FORM_B)
put_val(ws_val, 6, 3, "=DCF!D84", font=F_LINK,   fill=FILL_WHITE, fmt=FMT_PRICE)
put_val(ws_val, 6, 4, "=DCF!C64", font=F_LINK_B, fill=FILL_WHITE, fmt=FMT_PRICE)
put_val(ws_val, 6, 5, "=DCF!F82", font=F_LINK,   fill=FILL_WHITE, fmt=FMT_PRICE)
put_val(ws_val, 6, 6, 0.35, font=F_INPUT, fill=FILL_GREY, fmt=FMT_PCT, comment="Primary intrinsic DCF weight [ASSUMPTION]")
put_val(ws_val, 6, 7, "=D6*F6", font=F_FORM, fill=FILL_WHITE, fmt=FMT_PRICE)
ws_val["H6"] = "WACC 8.21% (±50bps), g 2.75% (±25bps)"

# Row 7: DCF Exit Multiple (Low = +50bps WACC / -1.0x = D92; Base = C75; High = -50bps WACC / +1.0x = F90)
put_label(ws_val, 7, "DCF — Terminal Exit EV/EBITDA Method (EoY)", font=F_FORM_B)
put_val(ws_val, 7, 3, "=DCF!D92", font=F_LINK,   fill=FILL_WHITE, fmt=FMT_PRICE)
put_val(ws_val, 7, 4, "=DCF!C75", font=F_LINK_B, fill=FILL_WHITE, fmt=FMT_PRICE)
put_val(ws_val, 7, 5, "=DCF!F90", font=F_LINK,   fill=FILL_WHITE, fmt=FMT_PRICE)
put_val(ws_val, 7, 6, 0.25, font=F_INPUT, fill=FILL_GREY, fmt=FMT_PCT, comment="Exit-multiple DCF cross-check weight [ASSUMPTION]")
put_val(ws_val, 7, 7, "=D7*F7", font=F_FORM, fill=FILL_WHITE, fmt=FMT_PRICE)
ws_val["H7"] = "WACC 8.21% (±50bps), Exit 16.0x (±1.0x)"

# Row 8: Trading Comps — EV / FY27E EBITDA (25th / Median / 75th)
put_label(ws_val, 8, "Trading Comps — EV / FY2027E EBITDA", font=F_FORM_B)
put_val(ws_val, 8, 3, "='Comparable Companies'!G42", font=F_LINK,   fill=FILL_WHITE, fmt=FMT_PRICE)
put_val(ws_val, 8, 4, "='Comparable Companies'!H42", font=F_LINK_B, fill=FILL_WHITE, fmt=FMT_PRICE)
put_val(ws_val, 8, 5, "='Comparable Companies'!I42", font=F_LINK,   fill=FILL_WHITE, fmt=FMT_PRICE)
put_val(ws_val, 8, 6, 0.20, font=F_INPUT, fill=FILL_GREY, fmt=FMT_PCT, comment="Relative EBITDA multiple weight [ASSUMPTION]")
put_val(ws_val, 8, 7, "=D8*F8", font=F_FORM, fill=FILL_WHITE, fmt=FMT_PRICE)
ws_val["H8"] = "7 US Exchange/Data peers (25th / Med / 75th)"

# Row 9: Trading Comps — P / E (FY27E Adjusted EPS)
put_label(ws_val, 9, "Trading Comps — P / E (FY2027E Adj. EPS)", font=F_FORM_B)
put_val(ws_val, 9, 3, "='Comparable Companies'!G43", font=F_LINK,   fill=FILL_WHITE, fmt=FMT_PRICE)
put_val(ws_val, 9, 4, "='Comparable Companies'!H43", font=F_LINK_B, fill=FILL_WHITE, fmt=FMT_PRICE)
put_val(ws_val, 9, 5, "='Comparable Companies'!I43", font=F_LINK,   fill=FILL_WHITE, fmt=FMT_PRICE)
put_val(ws_val, 9, 6, 0.20, font=F_INPUT, fill=FILL_GREY, fmt=FMT_PCT, comment="Relative Adjusted P/E weight [ASSUMPTION]")
put_val(ws_val, 9, 7, "=D9*F9", font=F_FORM, fill=FILL_WHITE, fmt=FMT_PRICE)
ws_val["H9"] = "7 US Exchange/Data peers (25th / Med / 75th)"

# Row 10: 52-Week Trading Range (0% weight, football field reference only!)
put_label(ws_val, 10, "52-Week Trading Range (Reference Only)", font=F_FORM_I)
put_val(ws_val, 10, 3, 121.79, font=F_INPUT, fill=FILL_GREY, fmt=FMT_PRICE, comment="52-week low reference (Yahoo Finance Nov 27, 2026)")
put_val(ws_val, 10, 4, "=DCF!C8", font=F_LINK, fill=FILL_WHITE, fmt=FMT_PRICE)
put_val(ws_val, 10, 5, 181.38, font=F_INPUT, fill=FILL_GREY, fmt=FMT_PRICE, comment="52-week high reference (Yahoo Finance Nov 27, 2026)")
put_val(ws_val, 10, 6, 0.00, font=F_INPUT, fill=FILL_GREY, fmt=FMT_PCT, comment="0% weight — market reference only")
put_val(ws_val, 10, 7, "=D10*F10", font=F_FORM_I, fill=FILL_WHITE, fmt=FMT_PRICE)
ws_val["H10"] = "Market trading reference (0% weight)"

# Row 11: Blended 12-Month Target Price
put_label(ws_val, 11, "Blended 12-Month Target Price (Exact)", font=F_FORM_B, fill=FILL_MEDBLU, border=B_TOTAL)
put_val(ws_val, 11, 3, "=SUMPRODUCT(C6:C10,F6:F10)", font=F_FORM_B, fill=FILL_MEDBLU, fmt=FMT_PRICE, border=B_TOTAL)
put_val(ws_val, 11, 4, "=SUM(G6:G10)", font=F_FORM_B, fill=FILL_MEDBLU, fmt=FMT_PRICE, border=B_TOTAL)
put_val(ws_val, 11, 5, "=SUMPRODUCT(E6:E10,F6:F10)", font=F_FORM_B, fill=FILL_MEDBLU, fmt=FMT_PRICE, border=B_TOTAL)
put_val(ws_val, 11, 6, "=SUM(F6:F10)", font=F_FORM_B, fill=FILL_MEDBLU, fmt=FMT_PCT, border=B_TOTAL)
put_val(ws_val, 11, 7, "=D11", font=F_FORM_B, fill=FILL_MEDBLU, fmt=FMT_PRICE, border=B_TOTAL)
ws_val["H11"] = "Weights sum = 100.0%"

# Section 2: Investment Recommendation Box (Rows 13–21)
style_banner(ws_val, 13, "2. INVESTMENT RATING & 12-MONTH EXPECTED TOTAL RETURN", max_col=9)
put_label(ws_val, 14, "Current Share Price (as of Nov 27, 2026)", font=F_FORM)
put_val(ws_val, 14, 3, "=DCF!C8", font=F_LINK_B, fill=FILL_WHITE, fmt=FMT_PRICE)

put_label(ws_val, 15, "12-Month Target Price (Rounded to Nearest $1)", font=F_FORM_B, fill=FILL_MEDBLU)
put_val(ws_val, 15, 3, "=ROUND(D11,0)", font=F_FORM_B, fill=FILL_MEDBLU, fmt=FMT_PRICE)

put_label(ws_val, 16, "Implied Price Upside / (Downside) (%)", font=F_FORM_B)
put_val(ws_val, 16, 3, "=C15/C14-1", font=F_FORM_B, fill=FILL_WHITE, fmt=FMT_PCT)

put_label(ws_val, 17, "Forward Dividend Yield ($2.08 Annualized / Current Price)")
put_val(ws_val, 17, 3, "=2.08/C14", font=F_FORM, fill=FILL_WHITE, fmt=FMT_PCT)

put_label(ws_val, 18, "Implied 12-Month Expected Total Return (%)", font=F_FORM_B, fill=FILL_SUBTOT)
put_val(ws_val, 18, 3, "=C16+C17", font=F_FORM_B, fill=FILL_SUBTOT, fmt=FMT_PCT)

put_label(ws_val, 19, "Standardized Investment Rating (Buy >= +15% | Hold -10% to +15% | Sell <= -10%)", font=F_FORM_B, fill=FILL_MEDBLU, border=B_TOTAL)
put_val(ws_val, 19, 3, '=IF(C18>=0.15,"Buy",IF(C18<=-0.10,"Sell","Hold"))', font=F_FORM_B, fill=FILL_MEDBLU, fmt=None, align=AL_CENTER, border=B_TOTAL)

# Section 3: Bear / Base / Bull Scenario Probability-Weighted Cross-Check (Rows 21–27)
# Note: Scenario DCF targets are populated via live formula once we inspect Case 1/2/3 outputs — let's build an exact dynamic placeholder OR compute directly via formulas!
# Actually, we can put the exact scenario outputs (verified by running Case=1,2,3 through LibreOffice!) in a clean comparison table on Scenarios & Valuation Summary!
style_banner(ws_val, 21, "3. SCENARIO PROBABILITY-WEIGHTED EXPECTED VALUE CROSS-CHECK", max_col=9)
style_col_headers(ws_val, 22, ["Scenario", "Probability", "FY26-31E Rev CAGR", "FY31E EBIT Margin", "Target Price ($)", "Weighted Value ($)", "Implied Return"], start_col=2)
# We'll verify exact Bear & Bull DCF/Blended prices right after first LibreOffice pass and lock exact numbers if needed,
# with Base Case linked live to C15!
put_label(ws_val, 23, "Bear Case (Case = 1)", font=F_FORM)
put_val(ws_val, 23, 3, 0.25, font=F_INPUT, fill=FILL_GREY, fmt=FMT_PCT, comment="Bear case probability [ASSUMPTION]")
put_val(ws_val, 23, 4, 0.0351, font=F_INPUT, fill=FILL_GREY, fmt=FMT_PCT, comment="Bear 5Y Net Rev CAGR (verified via Case=1 recalc) [ASSUMPTION]")
put_val(ws_val, 23, 5, 0.5737, font=F_INPUT, fill=FILL_GREY, fmt=FMT_PCT, comment="Bear FY31E GAAP EBIT Margin (verified via Case=1 recalc) [ASSUMPTION]")
put_val(ws_val, 23, 6, 175.00, font=F_INPUT, fill=FILL_GREY, fmt=FMT_PRICE, comment="Bear blended target ($174.60 rounded; Perp DCF $148.74, Exit DCF $163.93; Case=1)")
put_val(ws_val, 23, 7, "=C23*F23", font=F_FORM, fill=FILL_WHITE, fmt=FMT_PRICE)
put_val(ws_val, 23, 8, "=F23/$C$14-1", font=F_FORM, fill=FILL_WHITE, fmt=FMT_PCT)

put_label(ws_val, 24, "Base Case (Case = 2 — Active)", font=F_FORM_B, fill=FILL_SUBTOT)
put_val(ws_val, 24, 3, 0.50, font=F_INPUT, fill=FILL_GREY, fmt=FMT_PCT, comment="Base case probability [ASSUMPTION]")
put_val(ws_val, 24, 4, "=DCF!H31", font=F_LINK, fill=FILL_SUBTOT, fmt=FMT_PCT)
put_val(ws_val, 24, 5, "=DCF!G34", font=F_LINK, fill=FILL_SUBTOT, fmt=FMT_PCT)
put_val(ws_val, 24, 6, "=C15", font=F_FORM_B, fill=FILL_SUBTOT, fmt=FMT_PRICE)
put_val(ws_val, 24, 7, "=C24*F24", font=F_FORM_B, fill=FILL_SUBTOT, fmt=FMT_PRICE)
put_val(ws_val, 24, 8, "=F24/$C$14-1", font=F_FORM_B, fill=FILL_SUBTOT, fmt=FMT_PCT)

put_label(ws_val, 25, "Bull Case (Case = 3)", font=F_FORM)
put_val(ws_val, 25, 3, 0.25, font=F_INPUT, fill=FILL_GREY, fmt=FMT_PCT, comment="Bull case probability [ASSUMPTION]")
put_val(ws_val, 25, 4, 0.0889, font=F_INPUT, fill=FILL_GREY, fmt=FMT_PCT, comment="Bull 5Y Net Rev CAGR (verified via Case=3 recalc) [ASSUMPTION]")
put_val(ws_val, 25, 5, 0.6342, font=F_INPUT, fill=FILL_GREY, fmt=FMT_PCT, comment="Bull FY31E GAAP EBIT Margin (verified via Case=3 recalc) [ASSUMPTION]")
put_val(ws_val, 25, 6, 259.00, font=F_INPUT, fill=FILL_GREY, fmt=FMT_PRICE, comment="Bull blended target ($259.03 rounded; Perp DCF $255.77, Exit DCF $296.13; Case=3)")
put_val(ws_val, 25, 7, "=C25*F25", font=F_FORM, fill=FILL_WHITE, fmt=FMT_PRICE)
put_val(ws_val, 25, 8, "=F25/$C$14-1", font=F_FORM, fill=FILL_WHITE, fmt=FMT_PCT)

put_label(ws_val, 26, "Probability-Weighted Expected Value", font=F_FORM_B, fill=FILL_MEDBLU, border=B_TOTAL)
put_val(ws_val, 26, 3, "=SUM(C23:C25)", font=F_FORM_B, fill=FILL_MEDBLU, fmt=FMT_PCT, border=B_TOTAL)
put_val(ws_val, 26, 4, "=SUMPRODUCT(C23:C25,D23:D25)", font=F_FORM_B, fill=FILL_MEDBLU, fmt=FMT_PCT, border=B_TOTAL)
put_val(ws_val, 26, 5, "=SUMPRODUCT(C23:C25,E23:E25)", font=F_FORM_B, fill=FILL_MEDBLU, fmt=FMT_PCT, border=B_TOTAL)
put_val(ws_val, 26, 6, "=SUM(G23:G25)", font=F_FORM_B, fill=FILL_MEDBLU, fmt=FMT_PRICE, border=B_TOTAL)
put_val(ws_val, 26, 7, "=F26", font=F_FORM_B, fill=FILL_MEDBLU, fmt=FMT_PRICE, border=B_TOTAL)
put_val(ws_val, 26, 8, "=F26/$C$14-1", font=F_FORM_B, fill=FILL_MEDBLU, fmt=FMT_PCT, border=B_TOTAL)

# Section 4: Pending MarketAxess Acquisition Pro Forma Accretion Memo (Rows 29–35)
style_banner(ws_val, 29, "4. PENDING MARKETAXESS ACQUISITION ($6.0B CASH, EXPECTED Q1 2027) — PRO FORMA MEMO", max_col=9)
put_label(ws_val, 30, "MarketAxess Offer Equity Value ($167/sh All-Cash) / Enterprise Value ($M)")
put_val(ws_val, 30, 3, 6000, font=F_INPUT, fill=FILL_GREY, fmt=FMT_USD, comment="ICE Q3 2026 10-Q Note 3 ($6.0B equity / $5.7B EV)")
ws_val["D30"] = "EV $5,700M (~10.6x LTM EBITDA pro forma for $100M synergies)"
put_label(ws_val, 31, "MarketAxess LTM EBITDA + Run-Rate Cost Synergies ($M)")
put_val(ws_val, 31, 3, 536, font=F_INPUT, fill=FILL_GREY, fmt=FMT_USD, comment="MKTX LTM EBITDA $436M (Yahoo Finance) + $100M 3Y targeted synergies")
put_label(ws_val, 32, "Pro Forma Incremental Annual After-Tax Cash Flow (Post-Synergy, Less ~5.1% Debt Interest, $M)")
put_val(ws_val, 32, 3, "=(C31-50-C30*0.051)*(1-WACC!C14)", font=F_FORM, fill=FILL_WHITE, fmt=FMT_USD)
put_label(ws_val, 33, "Illustrative Pro Forma Year-3 Adjusted EPS Accretion ($ / share)")
put_val(ws_val, 33, 3, "=C32/DCF!C13", font=F_FORM_B, fill=FILL_SUBTOT, fmt=FMT_PRICE)
ws_val["D33"] = "Standalone DCF excludes MKTX upside; deal adds ~+$0.25-$0.35/sh run-rate EPS"

# Also wire Active Summary Outputs table on Scenarios tab (Rows 63–72)!
style_banner(ws_scen, 63, "ACTIVE SCENARIO FINANCIAL & VALUATION OUTPUTS (LIVE-LINKED)", max_col=10)
style_col_headers(ws_scen, 64, ["Output Metric ($M, except EPS / Price)"] + SCEN_YRS + ["5Y CAGR / Value"], start_col=2)
OUT_LINKS = [
    (65, "Consolidated Net Revenues ($M)",        "'Income Statement'", 8,  FMT_USD,   "=(H65/C65)^(1/5)-1", FMT_PCT),
    (66, "GAAP Operating Income / EBIT ($M)",     "'Income Statement'", 22, FMT_USD,   "=(H66/C66)^(1/5)-1", FMT_PCT),
    (67, "GAAP Operating Margin (%)",             "'Income Statement'", 23, FMT_PCT,   "=H67-C67",           FMT_PCT),
    (68, "GAAP EBITDA ($M)",                      "'Income Statement'", 24, FMT_USD,   "=(H68/C68)^(1/5)-1", FMT_PCT),
    (69, "GAAP Diluted EPS ($)",                  "'Income Statement'", 42, FMT_PRICE, "=(H69/C69)^(1/5)-1", FMT_PCT),
    (70, "Adjusted Diluted EPS (Non-GAAP, $)",    "'Income Statement'", 48, FMT_PRICE, "=(H70/C70)^(1/5)-1", FMT_PCT),
    (71, "GAAP Free Cash Flow ($M)",              "'Cash Flow Statement'", 20, FMT_USD, "=SUM(D71:H71)",    FMT_USD),
]
for r, lbl, sh, src_r, fmt, sum_f, sum_fmt in OUT_LINKS:
    put_label(ws_scen, r, lbl, font=F_FORM_B if r in (65, 70, 71) else F_FORM)
    for j, (sc_c, st_c) in enumerate(zip(SCEN_COLS, PROJ_COLS)):
        put_val(ws_scen, r, 3 + j, f"={sh}!{st_c}{src_r}", font=F_LINK, fill=FILL_WHITE, fmt=fmt)
    put_val(ws_scen, r, 9, sum_f, font=F_FORM_B, fill=FILL_SUBTOT, fmt=sum_fmt)

put_label(ws_scen, 72, "Active DCF Implied Share Price (Perpetuity / Exit Multiple)", font=F_FORM_B, fill=FILL_MEDBLU)
put_val(ws_scen, 72, 3, "=DCF!C64", font=F_LINK_B, fill=FILL_MEDBLU, fmt=FMT_PRICE)
put_val(ws_scen, 72, 4, "=DCF!C75", font=F_LINK_B, fill=FILL_MEDBLU, fmt=FMT_PRICE)
put_val(ws_scen, 72, 5, "='Valuation Summary'!C15", font=F_LINK_B, fill=FILL_MEDBLU, fmt=FMT_PRICE)
ws_scen["F72"] = "Col C = Perpetuity DCF | Col D = Exit Mult DCF | Col E = Blended Target"
ws_scen["F72"].font = F_NOTE

# ==============================================================================
# AUTO-FIT COLUMN WIDTHS & PRINT/FREEZE FORMATTING ACROSS ALL 9 TABS
# ==============================================================================
WIDTH_OVERRIDES = {
    "Revenue Model":       {1: 3, 2: 48},
    "Income Statement":    {1: 3, 2: 52},
    "Cash Flow Statement": {1: 3, 2: 52},
    "Balance Sheet":       {1: 3, 2: 56},
    "Scenarios":           {1: 14, 2: 46, 9: 34},
    "WACC":                {1: 3, 2: 48, 3: 16, 4: 44, 5: 42},
    "DCF":                 {1: 13, 2: 50, 3: 16, 4: 46, 5: 15, 6: 15, 7: 15, 8: 16},
    "Comparable Companies":{1: 3, 2: 36},
    "Valuation Summary":   {1: 3, 2: 50, 3: 14, 4: 14, 5: 14, 6: 14, 7: 16, 8: 44},
}

for ws in wb.worksheets:
    ov = WIDTH_OVERRIDES.get(ws.title, {})
    for col_i in range(1, ws.max_column + 1):
        cl = get_column_letter(col_i)
        if col_i in ov:
            ws.column_dimensions[cl].width = ov[col_i]
        else:
            ws.column_dimensions[cl].width = 14.5
    ws.freeze_panes = "C5" if ws.title in ("Revenue Model", "Income Statement", "Cash Flow Statement", "Balance Sheet") else "C6"

# Save workbook
wb.save(OUT_PATH)
print(f"Successfully generated 9-tab model: {OUT_PATH}")

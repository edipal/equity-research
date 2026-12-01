#!/usr/bin/env python3
"""
Programmatic builder for Nestlé S.A. (SIX: NESN.SW / US OTC: NSRGF)
Integrated 9-Tab Institutional Equity Research Financial Model & Valuation Workbook.
Currency: CHF Millions (except per-share figures in CHF/USD and ratios/multiples).
Accounting Standard: IFRS (Audited FY2022A-FY2025A, Reviewed H1 2026A / LTM H1 2026A,
9M 2026A sales trajectory) with explicit Non-Operating L'Oréal (20.2% / 107.62M shares)
mark-to-market bridge, signed Peranel NW&PB JV & Mainstream VMS H1 2027 divestitures,
and End-of-Year (EOY) discounting.
"""

from pathlib import Path
import openpyxl
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
from openpyxl.comments import Comment
from openpyxl.utils import get_column_letter
from openpyxl.workbook.defined_name import DefinedName
from openpyxl.worksheet.datavalidation import DataValidation

OUT_PATH = Path("research/companies/NSRGF/models/NSRGF_Financial_Model_2026-11-30.xlsx")
OUT_PATH.parent.mkdir(parents=True, exist_ok=True)

# ---------------------------------------------------------------------------
# Institutional Styling Palette (.agents/rules/financial-modeling.md)
# ---------------------------------------------------------------------------
FONT_FAMILY = "Calibri"
F_TITLE = Font(name=FONT_FAMILY, size=13, bold=True, color="FFFFFF")
F_SUBTITLE = Font(name=FONT_FAMILY, size=10, italic=True, color="1F4E79")
F_SEC = Font(name=FONT_FAMILY, size=11, bold=True, color="FFFFFF")
F_HDR = Font(name=FONT_FAMILY, size=10, bold=True, color="000000")
F_INPUT = Font(name=FONT_FAMILY, size=10, bold=False, color="0000FF")
F_INPUT_B = Font(name=FONT_FAMILY, size=10, bold=True, color="0000FF")
F_FORM = Font(name=FONT_FAMILY, size=10, bold=False, color="000000")
F_FORM_B = Font(name=FONT_FAMILY, size=10, bold=True, color="000000")
F_FORM_I = Font(name=FONT_FAMILY, size=10, italic=True, color="333333")
F_LINK = Font(name=FONT_FAMILY, size=10, bold=False, color="008000")
F_LINK_B = Font(name=FONT_FAMILY, size=10, bold=True, color="008000")
F_NOTE = Font(name=FONT_FAMILY, size=9, italic=True, color="595959")

FILL_NAVY = PatternFill("solid", fgColor="1F4E79")
FILL_LTBLUE = PatternFill("solid", fgColor="D9E1F2")
FILL_INPUT = PatternFill("solid", fgColor="F2F2F2")
FILL_TOTAL = PatternFill("solid", fgColor="BDD7EE")
FILL_WHITE = PatternFill("solid", fgColor="FFFFFF")

THIN_SIDE = Side(style="thin", color="BFBFBF")
MED_TOP = Side(style="thin", color="1F4E79")
DBL_BOT = Side(style="double", color="1F4E79")

BDR_THIN = Border(left=THIN_SIDE, right=THIN_SIDE, top=THIN_SIDE, bottom=THIN_SIDE)
BDR_TOTAL = Border(top=MED_TOP, bottom=DBL_BOT)
BDR_SUBTOTAL = Border(top=MED_TOP, bottom=MED_TOP)
BDR_HDR = Border(top=MED_TOP, bottom=MED_TOP, left=THIN_SIDE, right=THIN_SIDE)

AL_L = Alignment(horizontal="left", vertical="center", wrap_text=False)
AL_L_W = Alignment(horizontal="left", vertical="center", wrap_text=True)
AL_R = Alignment(horizontal="right", vertical="center")
AL_C = Alignment(horizontal="center", vertical="center", wrap_text=True)

FMT_INT = '#,##0;(#,##0);"-"'
FMT_DEC1 = '#,##0.0;(#,##0.0);"-"'
FMT_DEC2 = '#,##0.00;(#,##0.00);"-"'
FMT_CHF = '"CHF "#,##0.00;("CHF "#,##0.00);"-"'
FMT_USD = '"$"#,##0.00;("$"#,##0.00);"-"'
FMT_EUR = '"€"#,##0.00;("€"#,##0.00);"-"'
FMT_PCT = "0.0%"
FMT_PCT2 = "0.00%"
FMT_MULT = '0.0"x"'
FMT_SHARES = "#,##0.00"

AUTHOR = "Equity Research Model"


def style_banner(ws, max_col, title, subtitle):
    ws.merge_cells(start_row=1, start_column=1, end_row=1, end_column=max_col)
    c1 = ws.cell(1, 1, title)
    c1.font = F_TITLE
    c1.fill = FILL_NAVY
    c1.alignment = AL_L
    ws.row_dimensions[1].height = 24

    ws.merge_cells(start_row=2, start_column=1, end_row=2, end_column=max_col)
    c2 = ws.cell(2, 1, subtitle)
    c2.font = F_SUBTITLE
    c2.fill = FILL_LTBLUE
    c2.alignment = AL_L
    ws.row_dimensions[2].height = 18


def style_sec(ws, row, max_col, text):
    ws.merge_cells(start_row=row, start_column=1, end_row=row, end_column=max_col)
    c = ws.cell(row, 1, text)
    c.font = F_SEC
    c.fill = FILL_NAVY
    c.alignment = AL_L
    ws.row_dimensions[row].height = 20


def set_col_headers(ws, row, headers):
    ws.row_dimensions[row].height = 24
    for idx, h in enumerate(headers, start=1):
        c = ws.cell(row, idx, h)
        c.font = F_HDR
        c.fill = FILL_LTBLUE
        c.border = BDR_HDR
        c.alignment = AL_L if idx == 1 else AL_C


def set_label(ws, r, c, text, bold=False, italic=False, fill=None, indent=0):
    cell = ws.cell(r, c, text)
    if bold:
        cell.font = F_FORM_B
    elif italic:
        cell.font = F_FORM_I
    else:
        cell.font = F_FORM
    if fill:
        cell.fill = fill
    cell.alignment = Alignment(horizontal="left", vertical="center", indent=indent)
    return cell


def set_input(ws, r, c, val, fmt=FMT_INT, comment_text=None, bold=False, align=AL_R, fill=FILL_INPUT):
    cell = ws.cell(r, c, val)
    cell.font = F_INPUT_B if bold else F_INPUT
    if fill:
        cell.fill = fill
    cell.number_format = fmt
    cell.alignment = align
    if comment_text:
        cell.comment = Comment(comment_text, AUTHOR)
    return cell


def set_formula(ws, r, c, formula, fmt=FMT_INT, bold=False, link=False, italic=False, fill=None, border=None, align=AL_R):
    cell = ws.cell(r, c, formula)
    if link:
        cell.font = F_LINK_B if bold else F_LINK
    elif italic:
        cell.font = F_FORM_I
    else:
        cell.font = F_FORM_B if bold else F_FORM
    if fill:
        cell.fill = fill
    if border:
        cell.border = border
    cell.number_format = fmt
    cell.alignment = align
    return cell


def add_defined_name(wb, name, sheet_name, cell_ref):
    quoted = f"'{sheet_name}'" if " " in sheet_name else sheet_name
    dn = DefinedName(name, attr_text=f"{quoted}!{cell_ref}")
    wb.defined_names.add(dn)


def build_model(case_num=2, bear_vals=None, bull_vals=None):
    """
    Build the complete 9-tab Nestlé S.A. integrated financial & valuation model.
    bear_vals / bull_vals: optional dict with audited Case=1 / Case=3 scenario cross-check outputs.
    """
    if bear_vals is None:
        bear_vals = {"rev_cagr": -0.00435540433073089, "ebit_m": 0.1578, "target": 79.6517911704153}
    if bull_vals is None:
        bull_vals = {"rev_cagr": 0.0269959069686347, "ebit_m": 0.1943, "target": 129.321567193886}

    wb = openpyxl.Workbook()
    ws_rev = wb.active
    ws_rev.title = "Revenue Model"
    ws_is = wb.create_sheet("Income Statement")
    ws_cf = wb.create_sheet("Cash Flow Statement")
    ws_bs = wb.create_sheet("Balance Sheet")
    ws_scen = wb.create_sheet("Scenarios")
    ws_wacc = wb.create_sheet("WACC")
    ws_dcf = wb.create_sheet("DCF")
    ws_comps = wb.create_sheet("Comparable Companies")
    ws_val = wb.create_sheet("Valuation Summary")

    for ws in wb.worksheets:
        ws.views.sheetView[0].showGridLines = True

    PERIODS = ["FY2022A", "FY2023A", "FY2024A", "FY2025A", "LTM H1 26A", "FY2026E", "FY2027E", "FY2028E", "FY2029E", "FY2030E"]
    # Column map: B=2..F=6 historical/LTM, G=7..K=11 forecast
    C_22, C_23, C_24, C_25, C_LTM, C_26, C_27, C_28, C_29, C_30 = 2, 3, 4, 5, 6, 7, 8, 9, 10, 11
    FC_COLS = [C_26, C_27, C_28, C_29, C_30]

    # =========================================================================
    # TAB 5: SCENARIOS (SINGLE WORKBOOK-WIDE CASE SELECTOR & DRIVER MATRIX)
    # Built first so all other tabs link directly to Scenarios!F{row}
    # =========================================================================
    style_banner(
        ws_scen, 8,
        "NESTLÉ S.A. (SIX: NESN.SW / OTC: NSRGF) — SCENARIO CONTROL & DRIVER MATRIX",
        "DRAFT — FOR INTERNAL ANALYST REVIEW ONLY | Single Workbook Case Selector (1=Bear, 2=Base, 3=Bull) | All figures in CHF Millions"
    )
    set_label(ws_scen, 4, 1, "Active Scenario Selector (1=Bear, 2=Base, 3=Bull)", bold=True, fill=FILL_TOTAL)
    c_case = set_input(ws_scen, 4, 3, case_num, "0", "Workbook-wide scenario selector: 1=Bear, 2=Base, 3=Bull [ASSUMPTION]", bold=True, align=AL_C, fill=FILL_TOTAL)
    c_case.border = BDR_TOTAL
    dv_case = DataValidation(type="whole", operator="between", formula1=1, formula2=3, allow_blank=False)
    ws_scen.add_data_validation(dv_case)
    dv_case.add("C4")
    set_formula(ws_scen, 4, 4, '=CHOOSE(INT(Case),"Bear Case","Base Case","Bull Case")', "@", bold=True, fill=FILL_TOTAL, border=BDR_TOTAL, align=AL_C)
    ws_scen.merge_cells("E4:H4")
    ws_scen.cell(4, 5, "Toggling C4 dynamically updates Revenue Model, IS, CF, BS, WACC, DCF & Valuation Summary.").font = F_NOTE
    add_defined_name(wb, "Case", "Scenarios", "$C$4")

    style_sec(ws_scen, 6, 8, "1. KEY OPERATING & VALUATION DRIVERS BY SCENARIO (FY2026E–FY2030E)")
    set_col_headers(ws_scen, 7, [
        "Driver / Parameter", "Units", "Bear (1)", "Base (2)", "Bull (3)", "Active Case", "Analytical Rationale / Benchmark", "Tag"
    ])

    # Row map on Scenarios: 8..20
    scen_drivers = [
        (8,  "Organic Growth Delta vs. Base (FY26E–30E)", "% / yr", -0.0110, 0.0000, 0.0100, FMT_PCT2, "Bear: sluggish RIG / price elasticity; Base: 3.7%–4.5% OG; Bull: 4.5%–5.5% OG led by growth platforms"),
        (9,  "CHF Structural FX Translation Impact (FY27E–30E)", "% / yr", -0.0200, -0.0120, -0.0040, FMT_PCT2, "FY25A was -5.7%, FY26E guided ~-3.0%; long-run CHF appreciation drag (-1.2% Base) vs safe-haven surge"),
        (10, "Gross Margin Shift vs. Base Trajectory", "% pts", -0.0080, 0.0000, 0.0070, FMT_PCT2, "Coffee/cocoa deflation + Fuel for Growth COGS savings vs renewed crop shock / tariff escalation"),
        (11, "Advertising & Marketing (% of Sales Target)", "% Rev", 0.0920, 0.0900, 0.0880, FMT_PCT2, "FY25A 8.6%, H1 26A 8.9%; sustained 9.0% brand reinvestment behind billionaire brands & 30% growth platforms"),
        (12, "Admin & Other OpEx Shift vs. Base (White-Collar Savings)", "% pts", 0.0050, 0.0000, -0.0050, FMT_PCT2, "CHF 1.0B white-collar operational efficiency (12,000 roles) & CHF 3.0B cumulative Fuel for Growth by 2027"),
        (13, "Normalized Restructuring & Net Other Trading (% Sales, FY28E–30E)", "% Rev", -0.0120, -0.0075, -0.0045, FMT_PCT2, "FY25A -1.9% (elevated); FY26E-27E elevated for 16k restructuring, normalizing to -0.75% Base"),
        (14, "PP&E CapEx % of Sales (FY27E–30E)", "% Rev", 0.0520, 0.0470, 0.0440, FMT_PCT2, "FY24A 6.2%, FY25A 5.1%, H1 26A 4.1%; CFO Anna Manz capital discipline & deconsolidation of water bottling"),
        (15, "Intangible CapEx % of Sales", "% Rev", 0.0045, 0.0042, 0.0040, FMT_PCT2, "FY25A 0.43% (CHF 384M); software/ERP/shared services digitalization"),
        (16, "Underlying / Effective Tax Rate (FY27E–30E)", "% EBT", 0.2330, 0.2230, 0.2150, FMT_PCT2, "H1 26A underlying tax rate 22.3% (FY25A 22.1%); Pillar Two global minimum tax embedded"),
        (17, "Terminal Perpetuity Growth Rate (g, CHF Nominal)", "%", 0.0100, 0.0150, 0.0200, FMT_PCT2, "Swiss CPI ~1.0% + global real volume net of CHF FX drag; strictly < WACC (5.04%) & <= 3.5%"),
        (18, "Terminal Exit Multiple (Operating EV / FY30E IFRS EBITDA)", "x", 12.0, 13.5, 15.0, FMT_MULT, "Anchored to global packaged food / staples peer median (~13.8x) excluding non-op L'Oréal stake"),
        (19, "L'Oréal Stake Liquidity / Holding Discount", "%", 0.1000, 0.0500, 0.0000, FMT_PCT2, "Swiss participation exemption minimizes tax; 5% Base reflects block placement friction (0%-10% range)"),
        (20, "Scenario Probability Weight", "%", 0.25, 0.55, 0.20, FMT_PCT, "Institutional probability distribution around Base Case"),
    ]
    for r, lbl, unit, b, bs, bu, fmt, rat in scen_drivers:
        set_label(ws_scen, r, 1, lbl)
        ws_scen.cell(r, 2, unit).alignment = AL_C
        set_input(ws_scen, r, 3, b, fmt, f"Bear Case {lbl} [ASSUMPTION]")
        set_input(ws_scen, r, 4, bs, fmt, f"Base Case {lbl} [ASSUMPTION]")
        set_input(ws_scen, r, 5, bu, fmt, f"Bull Case {lbl} [ASSUMPTION]")
        set_formula(ws_scen, r, 6, f"=CHOOSE(INT(Case),C{r},D{r},E{r})", fmt, bold=True, fill=FILL_LTBLUE)
        cn = ws_scen.cell(r, 7, rat)
        cn.font = F_NOTE
        cn.alignment = AL_L_W
        ws_scen.cell(r, 8, "[ASSUMPTION]").alignment = AL_C
        ws_scen.cell(r, 8).font = F_NOTE

    add_defined_name(wb, "TerminalGrowth_Bear", "Scenarios", "$C$17")
    add_defined_name(wb, "TerminalGrowth_Base", "Scenarios", "$D$17")
    add_defined_name(wb, "TerminalGrowth_Bull", "Scenarios", "$E$17")

    style_sec(ws_scen, 22, 8, "2. ACTIVE CASE FINANCIAL SUMMARY OUTPUTS (LIVE LINKS TO 3-STATEMENT MODEL)")
    set_col_headers(ws_scen, 23, ["Metric (CHF M, except EPS & %)", "FY2025A", "FY2026E", "FY2027E", "FY2028E", "FY2029E", "FY2030E", "FY25A–30E CAGR / Δ"])
    # Rows 24..34 wired at the end once IS/CF/BS/DCF row coords are written

    # =========================================================================
    # TAB 1: REVENUE MODEL
    # =========================================================================
    style_banner(
        ws_rev, 11,
        "NESTLÉ S.A. (SIX: NESN.SW / OTC: NSRGF) — REVENUE & SEGMENT MODEL",
        "CHF Millions | 2026 Restated 5-Category Product Structure, 5 Operating Segments & Disaggregated Geographies | Sources: FY23/FY25 FS, 2025 Restatements, H1 & 9M 2026 Reports"
    )
    set_col_headers(ws_rev, 4, ["Line Item (CHF M)"] + PERIODS)

    # --- SECTION 1: REVENUE BY 2026 RESTATED PRODUCT CATEGORY (PRIMARY FORECAST ENGINE) ---
    style_sec(ws_rev, 5, 11, "1. REVENUE BY 2026 RESTATED PRODUCT CATEGORY (PRIMARY FORECAST ENGINE)")
    # Note: Exact restated FY2025A and H1 25A/H1 26A -> LTM H1 26A from 2025 Restatements (2026-03-23) & H1 2026 Report.
    # For FY22A-FY24A, Petcare is exact 1:1; other 4 restated categories were not published pre-2025, so we link Total Revenue in FY22-24
    # to Section 4 (Exact Audited Legacy 7-Category Table) & Section 3 (Exact Audited Geographic Areas) — ZERO fabricated restatements!
    # Wait: to keep stacked area chart & formulas 100% live across FY25A-FY30E and clean in FY22A-FY24A, let's put exact audited 7-category
    # historicals in Section 4 and exact audited Geography in Section 3, while Section 1 covers FY2025A, LTM H1 26A, FY2026E-FY2030E
    # (leaving B-D blank/N/A for restated categories except Petcare, and linking Total Sales B11:D11 to exact audited legacy total!).

    # Base Case YoY CHF Reported Growth Drivers (FY26E..FY30E) — explicit portfolio deconsolidation embedded in FY27E:
    # Coffee:    FY26E +2.6% (+5.8% OG, -3.2% FX) | FY27E +2.5% (+3.8% OG, -1.3% FX) | FY28E +3.3% | FY29E +3.4% | FY30E +3.4%
    # Petcare:   FY26E +1.0% (+4.0% OG, -3.0% FX) | FY27E +3.5% (+4.8% OG, -1.3% FX) | FY28E +4.3% | FY29E +4.4% | FY30E +4.4%
    # Nutrition: FY26E -4.0% (-0.5% OG recall, -3.5% FX) | FY27E -2.3% (+3.5% core OG, -1.2% FX, -4.6% VMS CHF 0.8B partial-yr sale) | FY28E +2.2% (VMS wrap) | FY29E +3.2% | FY30E +3.4%
    # Food&Snk:  FY26E +0.5% (+4.1% OG, -3.1% FX, -0.5% Q4 Russia) | FY27E -2.0% (+3.0% OG, -1.2% FX, -3.8% Russia wrap/ice cream) | FY28E +1.8% | FY29E +2.0% | FY30E +2.1%
    # W&PB(HFS): FY26E +3.0% (+7.5% OG, -4.5% FX) | FY27E -75.0% (H1 27 Peranel 50:50 JV deconsolidation, 1Q consolidated) | FY28E-30E -100% (deconsolidated -> CHF 0M)

    prod_meta = [
        # (val_row, drv_row, name, fy25, ltm, base_g_list, note)
        (6,  14, "Coffee (Nescafé, Nespresso, Starbucks, Coffee mate)", 24545, 24655, [0.026, 0.025, 0.033, 0.034, 0.034],
         "Restated 2025: CHF 24,545M (9M 26 OG +6.1%); LTM H1 26A = 24,545 - 12,016 + 12,126"),
        (7,  15, "Petcare (Purina Pro Plan, ONE, Felix, Friskies)",    18406, 18110, [0.010, 0.035, 0.043, 0.044, 0.044],
         "Exact FY22A-FY25A; 9M 26 OG +3.5%, Q3 RIG +4.3%; LTM = 18,406 - 9,229 + 8,933"),
        (8,  16, "Nutrition (Infant, Medical & Health Science)",       17918, 17175, [-0.040, -0.023, 0.022, 0.032, 0.034],
         "Restated 2025: CHF 17,918M; reflects Q1 26 recall & H1 27 mainstream VMS divestiture (CHF 1.0B sales)"),
        (9,  17, "Food & Snacks (KitKat, Maggi, Milo, Frozen, Dairy)", 25070, 24923, [0.005, -0.020, 0.018, 0.020, 0.021],
         "Restated 2025: CHF 25,070M; reflects Q4 26/FY27 Russia deconsolidation (~CHF 1.8B) & ice cream exit"),
        (10, 18, "Waters & Premium Beverages (HFS -> Peranel JV)",      3551,  3508, [0.030, -0.750, -1.000, 0.000, 0.000],
         "Held for Sale (H1 26 Note 2.2); deconsolidated H1 2027 into 50:50 Peranel JV w/ Platinum Equity"),
    ]

    # Put Petcare exact historicals in FY22-24 (row 7), and leave non-restated rows 6,8,9,10 clean ("-") in B-D
    pet_hist = {C_22: 18101, C_23: 18860, C_24: 18882}
    for vr, dr, name, v25, vltm, bg, note in prod_meta:
        set_label(ws_rev, vr, 1, name, indent=1)
        if vr == 7:
            for hc, hv in pet_hist.items():
                set_input(ws_rev, vr, hc, hv, FMT_INT, f"Audited PetCare sales ({PERIODS[hc-2]}), FY23/FY25 FS Note 3.2")
        else:
            for hc in (C_22, C_23, C_24):
                c_na = ws_rev.cell(vr, hc, None)
                c_na.alignment = AL_C
        set_input(ws_rev, vr, C_25, v25, FMT_INT, f"Restated FY2025A sales per 2025 Restatements (2026-03-23) App. 4 p.11. {note}")
        set_input(ws_rev, vr, C_LTM, vltm, FMT_INT, f"LTM H1 2026A = FY25A - H1 25A + H1 26A per H1 2026 Report p.7. {note}")
        for idx, fc in enumerate(FC_COLS):
            prev_cl = get_column_letter(C_25 if idx == 0 else fc - 1)
            cl = get_column_letter(fc)
            if vr == 10 and idx >= 2:
                # Deconsolidated post-H1 2027 Peranel JV closing
                set_formula(ws_rev, vr, fc, f"=0", FMT_INT)
            elif vr == 10:
                # FY26E and Q1 FY27E stub before closing
                set_formula(ws_rev, vr, fc, f"={prev_cl}{vr}*(1+{cl}{dr})", FMT_INT)
            else:
                # Link Base growth + Scenario Organic Growth delta + Scenario FX delta (from FY27E onward)
                if idx == 0:
                    set_formula(ws_rev, vr, fc, f"={prev_cl}{vr}*(1+{cl}{dr}+Scenarios!$F$8*0.5)", FMT_INT)
                else:
                    set_formula(ws_rev, vr, fc, f"={prev_cl}{vr}*(1+{cl}{dr}+Scenarios!$F$8+(Scenarios!$F$9-Scenarios!$D$9))", FMT_INT)

    # Row 11: Total Group Revenue (CHF M)
    set_label(ws_rev, 11, 1, "Total Group Sales (IFRS)", bold=True, fill=FILL_TOTAL)
    for col in range(C_22, C_30 + 1):
        cl = get_column_letter(col)
        if col <= C_24:
            # Link to exact audited Legacy Product Total (Row 49) so Total Sales is 100% live formula
            set_formula(ws_rev, 11, col, f"={cl}49", FMT_INT, bold=True, fill=FILL_TOTAL, border=BDR_TOTAL)
        else:
            set_formula(ws_rev, 11, col, f"=SUM({cl}6:{cl}10)", FMT_INT, bold=True, fill=FILL_TOTAL, border=BDR_TOTAL)

    # Row 12: Reported YoY Sales Growth (%)
    set_label(ws_rev, 12, 1, "Reported YoY Sales Growth (%)", italic=True)
    ws_rev.cell(12, C_22, None)
    for col in range(C_23, C_30 + 1):
        cl = get_column_letter(col)
        prev = get_column_letter(C_25 if col == C_26 else col - 1)
        if col == C_LTM:
            set_formula(ws_rev, 12, col, f"={cl}11/E11-1", FMT_PCT, italic=True)
        else:
            set_formula(ws_rev, 12, col, f"={cl}11/{prev}11-1", FMT_PCT, italic=True)

    # Rows 13..18: Base Case Reported CHF Growth Assumptions (Blue Inputs driving rows 6..10)
    set_label(ws_rev, 13, 1, "Base Case Category Growth Assumptions (CHF Reported, incl. FX & Signed Exits)", bold=True, fill=FILL_LTBLUE)
    for vr, dr, name, v25, vltm, bg, note in prod_meta:
        short_n = name.split(" (")[0]
        set_label(ws_rev, dr, 1, f"{short_n} — Base CHF YoY Growth %", italic=True, indent=1)
        set_formula(ws_rev, dr, C_LTM, f"={get_column_letter(C_LTM)}{vr}/E{vr}-1", FMT_PCT, italic=True)
        for idx, fc in enumerate(FC_COLS):
            set_input(ws_rev, dr, fc, bg[idx], FMT_PCT, f"Base Case {short_n} CHF reported growth {PERIODS[fc-2]} [ASSUMPTION]")

    # Rows 19..24: Category % of Total Revenue
    set_label(ws_rev, 19, 1, "Product Category Revenue Mix (% of Total Sales)", bold=True, fill=FILL_LTBLUE)
    for idx, (vr, _, name, _, _, _, _) in enumerate(prod_meta):
        mr = 20 + idx
        set_label(ws_rev, mr, 1, f"{name.split(' (')[0]} % of Total", italic=True, indent=1)
        for col in range(C_25, C_30 + 1):
            cl = get_column_letter(col)
            set_formula(ws_rev, mr, col, f"={cl}{vr}/{cl}$11", FMT_PCT, italic=True)

    # --- SECTION 2: REVENUE BY 2026 OPERATING SEGMENT (ZONE AMS, AOA, EUR, NESPRESSO, NW&PB, OTHER) ---
    style_sec(ws_rev, 26, 11, "2. REVENUE BY 2026 RESTATED OPERATING SEGMENT (MANAGEMENT REPORTING STRUCTURE)")
    # Exact FY2025A restated & LTM H1 26A (= FY25A - H1 25A + H1 26A per H1 2026 Note 3.1):
    # Zone AMS: 39,063 | LTM = 39,063 - 19,220 + 18,646 = 38,489
    # Zone AOA: 21,265 | LTM = 21,265 - 10,774 + 10,366 = 20,857
    # Zone EUR: 18,839 | LTM = 18,839 - 9,094 + 9,044 = 18,789
    # Nespresso: 6,481 | LTM = 6,481 - 3,172 + 3,147 = 6,456
    # NW&PB:     3,548 | LTM = 3,548 - 1,821 + 1,781 = 3,508
    # Other:       294 | LTM = 294 - 147 + 125 = 272
    # Total = 89,490 | LTM = 88,371 (EXACT!)
    seg_rows = [
        (27, "Zone Americas (AMS, incl. Nutrition/NHS)", 39063, 38489, [0.4355, 0.4405, 0.4460, 0.4465, 0.4470]),
        (28, "Zone Asia, Oceania and Africa (AOA, incl. China)", 21265, 20857, [0.2395, 0.2520, 0.2575, 0.2620, 0.2665]),
        (29, "Zone Europe (EUR, ex-Russia from Q4 26)", 18839, 18789, [0.2075, 0.2135, 0.2145, 0.2100, 0.2055]),
        (30, "Nespresso (GMB)", 6481, 6456, [0.0740, 0.0805, 0.0795, 0.0790, 0.0785]),
        (31, "Nestlé Waters & Premium Beverages (GMB, HFS)", 3548, 3508, None),  # linked directly to Row 10!
        (32, "Other Businesses", 294, 272, None),  # residual balancing exact 100%
    ]
    for r, lbl, v25, vltm, shares in seg_rows:
        set_label(ws_rev, r, 1, lbl, indent=1)
        set_input(ws_rev, r, C_25, v25, FMT_INT, f"Restated FY2025A segment sales per 2025 Restatements App. 4 p.9")
        set_input(ws_rev, r, C_LTM, vltm, FMT_INT, f"LTM H1 2026A = FY25A - H1 25A + H1 26A per H1 2026 Report Note 3.1")
        for idx, fc in enumerate(FC_COLS):
            cl = get_column_letter(fc)
            if r == 31:
                set_formula(ws_rev, r, fc, f"={cl}10", FMT_INT)
            elif r == 32:
                # Small residual Other Businesses (~0.25% of sales) ensuring exact segment reconciliation
                set_formula(ws_rev, r, fc, f"={cl}11-SUM({cl}27:{cl}31)", FMT_INT)
            else:
                set_formula(ws_rev, r, fc, f"={cl}$11*{shares[idx]:.4f}", FMT_INT)

    set_label(ws_rev, 33, 1, "Total Sales by Operating Segment", bold=True, fill=FILL_LTBLUE)
    set_label(ws_rev, 34, 1, "Reconciliation Check (Segments − Products = 0)", italic=True)
    for col in range(C_25, C_30 + 1):
        cl = get_column_letter(col)
        set_formula(ws_rev, 33, col, f"=SUM({cl}27:{cl}32)", FMT_INT, bold=True, fill=FILL_LTBLUE, border=BDR_SUBTOTAL)
        set_formula(ws_rev, 34, col, f"={cl}33-{cl}11", FMT_DEC2, italic=True)

    # --- SECTION 3: REVENUE BY GEOGRAPHIC AREA (EXACT AUDITED FY2022A–FY2025A + FORECAST) ---
    style_sec(ws_rev, 36, 11, "3. REVENUE BY GEOGRAPHIC AREA (CUSTOMER LOCATION — EXACT AUDITED FY22A–FY25A)")
    # Exact audited Note 3.4 (FY23 FS p.97 & FY25 FS p.101):
    # AMS: 45,323 | 45,313 | 44,656 | 42,958 (48.0% of FY25)
    # AOA: 26,810 | 25,394 | 24,612 | 23,989 (26.8% of FY25)
    # EUR: 22,291 | 22,291 | 22,086 | 22,543 (25.2% of FY25)
    # Developed Markets: 55,112 | 54,829 | 54,462 | 53,178 (59.4% of FY25)
    # Emerging Markets:  39,312 | 38,169 | 36,892 | 36,312 (40.6% of FY25)
    geo_hist = [
        (37, "Americas (US CHF 28.6B, Brazil 4.0B, Mexico 3.6B)", [45323, 45313, 44656, 42958, 42400], [0.4800, 0.4810, 0.4800, 0.4785, 0.4770]),
        (38, "Asia, Oceania & Africa (China 4.9B, PH 2.6B, IN 2.0B)", [26810, 25394, 24612, 23989, 23620], [0.2700, 0.2810, 0.2860, 0.2910, 0.2960]),
        (39, "Europe (UK 3.6B, France 3.4B, Germany 1.9B, CH 1.0B)", [22291, 22291, 22086, 22543, 22351], None),  # residual
    ]
    for r, lbl, hvals, shares in geo_hist:
        set_label(ws_rev, r, 1, lbl, indent=1)
        for idx, col in enumerate([C_22, C_23, C_24, C_25, C_LTM]):
            src = "Audited Note 3.4 (FY23/FY25 FS)" if col <= C_25 else "LTM H1 26A derived from Zone/GMB disclosures [ASSUMPTION]"
            set_input(ws_rev, r, col, hvals[idx], FMT_INT, src)
        for idx, fc in enumerate(FC_COLS):
            cl = get_column_letter(fc)
            if shares is None:
                set_formula(ws_rev, r, fc, f"={cl}11-{cl}37-{cl}38", FMT_INT)
            else:
                set_formula(ws_rev, r, fc, f"={cl}$11*{shares[idx]:.4f}", FMT_INT)

    set_label(ws_rev, 40, 1, "Total Sales by Geographic Area", bold=True, fill=FILL_LTBLUE)
    set_label(ws_rev, 41, 1, "Reconciliation Check (Geography − Total Sales = 0)", italic=True)
    for col in range(C_22, C_30 + 1):
        cl = get_column_letter(col)
        set_formula(ws_rev, 40, col, f"=SUM({cl}37:{cl}39)", FMT_INT, bold=True, fill=FILL_LTBLUE, border=BDR_SUBTOTAL)
        set_formula(ws_rev, 41, col, f"={cl}40-{cl}11", FMT_DEC2, italic=True)

    # Memo: Developed vs. Emerging Markets (Audited Note 3.4)
    set_label(ws_rev, 42, 1, "Memo: Developed Markets Sales (59.4% in FY25A)", italic=True, indent=1)
    set_label(ws_rev, 43, 1, "Memo: Emerging Markets Sales (40.6% in FY25A)", italic=True, indent=1)
    dm_h = [55112, 54829, 54462, 53178, 52320]
    em_h = [39312, 38169, 36892, 36312, 36051]
    em_sh_fc = [0.412, 0.422, 0.430, 0.438, 0.445]
    for idx, col in enumerate([C_22, C_23, C_24, C_25, C_LTM]):
        set_input(ws_rev, 42, col, dm_h[idx], FMT_INT, "Audited Developed Markets sales (Note 3.4)")
        set_input(ws_rev, 43, col, em_h[idx], FMT_INT, "Audited Emerging Markets sales (Note 3.4)")
    for idx, fc in enumerate(FC_COLS):
        cl = get_column_letter(fc)
        set_formula(ws_rev, 43, fc, f"={cl}$11*{em_sh_fc[idx]:.3f}", FMT_INT, italic=True)
        set_formula(ws_rev, 42, fc, f"={cl}$11-{cl}43", FMT_INT, italic=True)

    # --- SECTION 4: AUDITED HISTORICAL 7-CATEGORY LEGACY BREAKDOWN (FY2022A–FY2025A) ---
    style_sec(ws_rev, 45, 11, "4. HISTORICAL REFERENCE — AUDITED LEGACY 7-CATEGORY BREAKDOWN (FY22A–FY25A, NOTE 3.2)")
    legacy_cats = [
        (46, "Powdered and Liquid Beverages", [25218, 24786, 24598, 25144]),
        (47, "PetCare", [18101, 18860, 18882, 18406]),
        (48, "Nutrition and Health Science", [15678, 15278, 15137, 14304]),
        (49, "Total Legacy Product Sales (incl. Below Lines)", None),  # wait: put 7 lines 46..52, total on 53!
    ]
    # Let's place all 7 legacy rows cleanly on rows 46..52 and Total on row 53, and fix Row 11 B-D to reference Row 53!
    leg7 = [
        (46, "Powdered and Liquid Beverages",      [25218, 24786, 24598, 25144]),
        (47, "PetCare",                            [18101, 18860, 18882, 18406]),
        (48, "Nutrition and Health Science",       [15678, 15278, 15137, 14304]),
        (49, "Prepared Dishes and Cooking Aids",   [12484, 11666, 10711, 10114]),
        (50, "Milk Products and Ice Cream",        [11289, 10981, 10397,  9698]),
        (51, "Confectionery",                      [ 8118,  8107,  8449,  8696]),
        (52, "Water",                              [ 3536,  3320,  3180,  3128]),
    ]
    for r, lbl, vals in leg7:
        set_label(ws_rev, r, 1, lbl, indent=1)
        for idx, col in enumerate([C_22, C_23, C_24, C_25]):
            set_input(ws_rev, r, col, vals[idx], FMT_INT, f"Audited legacy category sales per FY23/FY25 FS Note 3.2")
    set_label(ws_rev, 53, 1, "Total Audited Legacy Sales (FY22A–FY25A)", bold=True, fill=FILL_LTBLUE)
    for col in [C_22, C_23, C_24, C_25]:
        cl = get_column_letter(col)
        set_formula(ws_rev, 53, col, f"=SUM({cl}46:{cl}52)", FMT_INT, bold=True, fill=FILL_LTBLUE, border=BDR_SUBTOTAL)
    # Fix Row 11 B-D reference to Row 53!
    for col in [C_22, C_23, C_24]:
        cl = get_column_letter(col)
        set_formula(ws_rev, 11, col, f"={cl}53", FMT_INT, bold=True, fill=FILL_TOTAL, border=BDR_TOTAL)

    # =========================================================================
    # TAB 2: INCOME STATEMENT (FULL IFRS P&L + EXPLICIT NON-GAAP RECONCILIATION)
    # =========================================================================
    style_banner(
        ws_is, 11,
        "NESTLÉ S.A. (SIX: NESN.SW / OTC: NSRGF) — CONSOLIDATED INCOME STATEMENT (IFRS)",
        "CHF Millions, except per-share data (CHF) | D&A and Share-Based Compensation embedded in functional OpEx per IFRS (no double-counting; SBC kept as expense)"
    )
    set_col_headers(ws_is, 4, ["Line Item (CHF M)"] + PERIODS)
    style_sec(ws_is, 5, 11, "1. CONSOLIDATED INCOME STATEMENT (IFRS)")

    # Exact historical actuals (FY22A, FY23A, FY24A, FY25A, LTM H1 26A):
    is_hist = {
        "other_rev": [356, 353, 366, 395, 404],
        "cogs":      [-51745, -50328, -48670, -48694, -48203],
        "dist":      [-8386, -7765, -7567, -7306, -7249],
        "ma":        [-16850, -17549, -18112, -17883, -17540],
        "rd":        [-1696, -1656, -1667, -1613, -1600],
        "oth_trd":   [-2908, -1533, -1071, -1714, -2146],
        "oth_op":    [-869, -457, 91, -398, -1565],
        "fin_inc":   [210, 284, 358, 300, 304],
        "fin_exp":   [-1250, -1644, -1843, -1826, -1759],
        "taxes":     [-2730, -2314, -3314, -2640, -2280],
        "assoc_jv":  [1040, 1120, 1249, 1143, 946],
        "nci":       [-326, -300, -290, -221, -243],
        "sh_basic":  [2707.0, 2646.0, 2596.0, 2573.0, 2573.0],
        "sh_dil":    [2709.0, 2648.0, 2599.0, 2576.0, 2575.2],
        "da":        [3541, 3458, 3582, 3633, 3600],
        "sbc":       [140, 152, 116, 134, 138],
        "und_eps":   [4.80, 4.80, 4.77, 4.42, 4.36],
        "dps":       [2.95, 3.00, 3.05, 3.10, 3.10],
    }

    # Base Case P&L driver schedules (FY26E..FY30E) — grounded strictly in FY21A-FY25A & H1 26A history:
    # Gross Margin recovers from FY25A 45.6% / H1 26A 46.4% as cocoa/coffee normalize + shedding low-GM Waters/VMS:
    gm_base = [0.4650, 0.4700, 0.4720, 0.4740, 0.4750]
    # Other revenue % of sales: 0.45% -> 0.50% (royalties from JVs incl. Froneri, CPW, Peranel)
    orev_pct = [0.0045, 0.0050, 0.0050, 0.0050, 0.0050]
    # Distribution % of sales: FY25A 8.16%, H1 26A 8.40% -> declines ~50 bps post-Peranel Water bottling deconsolidation
    dist_pct = [0.0835, 0.0805, 0.0795, 0.0790, 0.0785]
    # Admin & Other M&A (excl. 9.0% A&M): FY25A 11.4%, H1 26A 11.3% -> Fuel for Growth white-collar savings trim to 10.85%
    admin_pct = [0.1135, 0.1120, 0.1105, 0.1095, 0.1085]
    # R&D % of sales: steady 1.80%
    rd_pct = [0.0180, 0.0182, 0.0182, 0.0182, 0.0182]
    # Net Other Trading (restructuring / impairments): FY26E -1.9% (16k restructuring), FY27E -1.3%, FY28E-30E linked to Scenarios!F13 (-0.75% Base)
    otrd_base = [-0.0190, -0.0130, -0.0075, -0.0075, -0.0075]
    # Net Other Operating (HFS write-downs, Russia deconsolidation): FY26E -CHF 3,200M (H1 26 CHF 1.3B VMS write-down + Q3/Q4 Russia CHF 1.6B net assets + CTA/other ~CHF 0.3B); FY27E -CHF 200M; FY28E-30E CHF 0M
    oop_fc = [-3200, -200, 0, 0, 0]
    # Income from Associates & JVs (L'Oréal ~CHF 1.15B growing 5%/yr + Froneri + CPW + 50% Peranel JV from H2 27E):
    assoc_fc = [1150, 1320, 1440, 1520, 1610]
    # Diluted shares (no buybacks FY26E-27E while deleveraging; modest 0.4%/yr buyback resume FY29E-30E):
    sh_fc = [2575.2, 2575.2, 2575.2, 2565.0, 2555.0]
    dps_fc = [3.15, 3.20, 3.30, 3.40, 3.50]

    # Row map on Income Statement:
    # 6:  Sales (link to Revenue Model!11)
    # 7:  YoY Sales Growth (%)
    # 8:  Other Revenue
    # 9:  Cost of Goods Sold (COGS)
    # 10: Gross Profit (= Sales + COGS)
    # 11: Gross Margin (% of Sales)
    # 12: Distribution Expenses
    # 13: Marketing & Administration Expenses
    # 14: Research & Development Costs
    # 15: Underlying Trading Operating Profit (UTOP)  [= Sales + Other Rev + COGS + Dist + M&A + R&D]
    # 16: UTOP Margin (% of Sales)
    # 17: Net Other Trading Income / (Expenses)
    # 18: Trading Operating Profit (TOP)
    # 19: TOP Margin (% of Sales)
    # 20: Net Other Operating Income / (Expenses) (incl. HFS write-downs / Russia)
    # 21: Operating Profit (IFRS EBIT)
    # 22: IFRS EBIT Margin (% of Sales)
    # 23: Financial Income
    # 24: Financial Expense
    # 25: Profit Before Taxes, Associates & JVs (EBT)
    # 26: Income Taxes
    # 27: Effective Tax Rate (% of EBT)
    # 28: Income from Associates & Joint Ventures (L'Oréal, Froneri, CPW, Peranel)
    # 29: Profit for the Period (Consolidated Net Income)
    # 30: Less: Profit Attributable to Non-Controlling Interests
    # 31: Net Profit Attributable to Shareholders of Parent (IFRS)
    # 32: IFRS Net Margin (% of Sales)
    # 33: Weighted Average Basic Shares (M)
    # 34: Weighted Average Diluted Shares (M)
    # 35: IFRS Basic EPS (CHF)
    # 36: IFRS Diluted EPS (CHF)
    # 37: Dividend per Share (CHF)
    # Section 2 (Rows 39..46): Non-GAAP & Cash-Flow Memo Reconciliations
    # 40: Depreciation & Amortization (Memo — Embedded in COGS/OpEx)
    # 41: IFRS Operating EBITDA (= IFRS EBIT + D&A, Excl. Associates)
    # 42: IFRS EBITDA Margin (%)
    # 43: Adjusted Operating EBITDA (= UTOP + D&A, Excl. Non-Trading & Associates)
    # 44: Adjusted Operating EBITDA Margin (%)
    # 45: Share-Based Compensation Expense (Memo — Embedded in OpEx, Kept Expensed)
    # 46: Underlying Net Profit (Non-GAAP, Excl. Restructuring/Impairments/HFS)
    # 47: Underlying Diluted EPS (CHF, Non-GAAP)
    # Section 3 (Rows 49..56): Forecast Margin / OpEx Driver Inputs (Blue Inputs)

    set_label(ws_is, 6, 1, "Sales", bold=True, fill=FILL_LTBLUE)
    set_label(ws_is, 7, 1, "YoY Sales Growth (%)", italic=True)
    set_label(ws_is, 8, 1, "Other Revenue (Royalties & Licensing)")
    set_label(ws_is, 9, 1, "Cost of Goods Sold (COGS)")
    set_label(ws_is, 10, 1, "Gross Profit (Sales − COGS)", bold=True, fill=FILL_LTBLUE)
    set_label(ws_is, 11, 1, "Gross Profit Margin (% of Sales)", italic=True)
    set_label(ws_is, 12, 1, "Distribution Expenses")
    set_label(ws_is, 13, 1, "Marketing & Administration Expenses")
    set_label(ws_is, 14, 1, "Research & Development Costs")
    set_label(ws_is, 15, 1, "Underlying Trading Operating Profit (UTOP — Non-GAAP Core)", bold=True, fill=FILL_TOTAL)
    set_label(ws_is, 16, 1, "UTOP Margin (% of Sales)", italic=True)
    set_label(ws_is, 17, 1, "Net Other Trading Income / (Expenses) (Restructuring & Impairments)")
    set_label(ws_is, 18, 1, "Trading Operating Profit (TOP)", bold=True)
    set_label(ws_is, 19, 1, "TOP Margin (% of Sales)", italic=True)
    set_label(ws_is, 20, 1, "Net Other Operating Income / (Expenses) (HFS Write-downs & Russia)")
    set_label(ws_is, 21, 1, "Operating Profit (IFRS EBIT — Excl. L'Oréal & JVs)", bold=True, fill=FILL_TOTAL)
    set_label(ws_is, 22, 1, "IFRS EBIT Margin (% of Sales)", italic=True)
    set_label(ws_is, 23, 1, "Financial Income")
    set_label(ws_is, 24, 1, "Financial Expense")
    set_label(ws_is, 25, 1, "Profit Before Taxes, Associates & JVs (EBT)", bold=True)
    set_label(ws_is, 26, 1, "Income Taxes")
    set_label(ws_is, 27, 1, "Effective Tax Rate (% of EBT)", italic=True)
    set_label(ws_is, 28, 1, "Income from Associates & Joint Ventures (L'Oréal, Froneri, CPW)")
    set_label(ws_is, 29, 1, "Profit for the Period (Consolidated Net Profit)", bold=True)
    set_label(ws_is, 30, 1, "Less: Non-Controlling Interests")
    set_label(ws_is, 31, 1, "Net Profit Attributable to Shareholders (IFRS)", bold=True, fill=FILL_TOTAL)
    set_label(ws_is, 32, 1, "IFRS Net Margin (% of Sales)", italic=True)
    set_label(ws_is, 33, 1, "Weighted Average Basic Shares (M)")
    set_label(ws_is, 34, 1, "Weighted Average Diluted Shares (M)")
    set_label(ws_is, 35, 1, "IFRS Basic EPS (CHF)")
    set_label(ws_is, 36, 1, "IFRS Diluted EPS (CHF)", bold=True, fill=FILL_LTBLUE)
    set_label(ws_is, 37, 1, "Dividend per Share (CHF)")

    style_sec(ws_is, 39, 11, "2. NON-GAAP & OPERATING CASH-FLOW RECONCILIATION (EXPLICITLY SEPARATED FROM IFRS)")
    set_label(ws_is, 40, 1, "Depreciation & Amortization (Memo — Embedded in COGS/OpEx)")
    set_label(ws_is, 41, 1, "IFRS Operating EBITDA (IFRS EBIT + D&A, Excl. Associates)", bold=True, fill=FILL_LTBLUE)
    set_label(ws_is, 42, 1, "IFRS Operating EBITDA Margin (%)", italic=True)
    set_label(ws_is, 43, 1, "Adjusted Operating EBITDA (UTOP + D&A, Excl. Associates)", bold=True, fill=FILL_TOTAL)
    set_label(ws_is, 44, 1, "Adjusted Operating EBITDA Margin (%)", italic=True)
    set_label(ws_is, 45, 1, "Share-Based Compensation (Memo — Embedded & Kept Expensed)")
    set_label(ws_is, 46, 1, "Underlying Net Profit (Non-GAAP, Excl. Non-Trading/HFS/Russia)")
    set_label(ws_is, 47, 1, "Underlying Diluted EPS (CHF, Non-GAAP)", bold=True, fill=FILL_LTBLUE)

    style_sec(ws_is, 49, 11, "3. FORECAST OPERATING MARGIN & EXPENSE ASSUMPTIONS (BASE CASE INPUTS)")
    drv_labels = [
        (50, "Base Gross Margin (% of Sales)", gm_base),
        (51, "Other Revenue (% of Sales)", orev_pct),
        (52, "Distribution Expenses (% of Sales)", dist_pct),
        (53, "Admin & Other Marketing (% of Sales, Excl. A&M)", admin_pct),
        (54, "R&D Costs (% of Sales)", rd_pct),
        (55, "Net Other Trading Items (% of Sales, Base)", otrd_base),
    ]
    for r, lbl, vals in drv_labels:
        set_label(ws_is, r, 1, lbl, italic=True, indent=1)
        for idx, fc in enumerate(FC_COLS):
            set_input(ws_is, r, fc, vals[idx], FMT_PCT, f"Base Case {lbl} {PERIODS[fc-2]} [ASSUMPTION]")

    # Populate Historical Columns (B..F) and Forecast Columns (G..K) on Income Statement
    for col in range(C_22, C_30 + 1):
        cl = get_column_letter(col)
        is_fc = col >= C_26
        h_idx = col - C_22
        f_idx = col - C_26

        # Sales linked to Revenue Model
        set_formula(ws_is, 6, col, f"='Revenue Model'!{cl}11", FMT_INT, bold=True, link=True, fill=FILL_LTBLUE)
        if col == C_22:
            ws_is.cell(7, col, None)
        elif col == C_LTM:
            set_formula(ws_is, 7, col, f"={cl}6/E6-1", FMT_PCT, italic=True)
        else:
            prev = get_column_letter(C_25 if col == C_26 else col - 1)
            set_formula(ws_is, 7, col, f"={cl}6/{prev}6-1", FMT_PCT, italic=True)

        if not is_fc:
            src_h = f"Audited {PERIODS[h_idx]} Consolidated Income Statement (FY23/FY25 FS)" if col <= C_25 else "LTM H1 2026A = FY25A - H1 25A + H1 26A (H1 2026 Report)"
            set_input(ws_is, 8, col, is_hist["other_rev"][h_idx], FMT_INT, src_h)
            set_input(ws_is, 9, col, is_hist["cogs"][h_idx], FMT_INT, src_h)
            set_input(ws_is, 12, col, is_hist["dist"][h_idx], FMT_INT, src_h)
            set_input(ws_is, 13, col, is_hist["ma"][h_idx], FMT_INT, src_h)
            set_input(ws_is, 14, col, is_hist["rd"][h_idx], FMT_INT, src_h)
            set_input(ws_is, 17, col, is_hist["oth_trd"][h_idx], FMT_INT, src_h)
            set_input(ws_is, 20, col, is_hist["oth_op"][h_idx], FMT_INT, src_h)
            set_input(ws_is, 23, col, is_hist["fin_inc"][h_idx], FMT_INT, src_h)
            set_input(ws_is, 24, col, is_hist["fin_exp"][h_idx], FMT_INT, src_h)
            set_input(ws_is, 26, col, is_hist["taxes"][h_idx], FMT_INT, src_h)
            set_input(ws_is, 28, col, is_hist["assoc_jv"][h_idx], FMT_INT, src_h)
            set_input(ws_is, 30, col, is_hist["nci"][h_idx], FMT_INT, src_h)
            set_input(ws_is, 33, col, is_hist["sh_basic"][h_idx], FMT_SHARES, src_h)
            set_input(ws_is, 34, col, is_hist["sh_dil"][h_idx], FMT_SHARES, src_h)
            set_input(ws_is, 37, col, is_hist["dps"][h_idx], FMT_DEC2, "5-Year Review / AGM Approved Dividend")
            set_input(ws_is, 40, col, is_hist["da"][h_idx], FMT_INT, "Consolidated Cash Flow Statement D&A")
            set_input(ws_is, 45, col, is_hist["sbc"][h_idx], FMT_INT, "Note 16.2 / H1 Note 7 Equity Compensation Plans")
            set_input(ws_is, 47, col, is_hist["und_eps"][h_idx], FMT_DEC2, "Reported Non-GAAP Underlying EPS (5-Year Review / H1 26)")
            set_formula(ws_is, 46, col, f"={cl}47*{cl}34", FMT_INT)
        else:
            prev_bs = get_column_letter(C_25 if col == C_26 else col - 1)  # Beginning-of-period BS col (avoids circularity!)
            set_formula(ws_is, 8, col, f"={cl}6*{cl}51", FMT_INT)
            set_formula(ws_is, 9, col, f"=-{cl}6*(1-({cl}50+Scenarios!$F$10))", FMT_INT)
            set_formula(ws_is, 12, col, f"=-{cl}6*{cl}52", FMT_INT)
            # Marketing & Admin = -(A&M% from Scenarios!F11 + Admin% + Scenarios!F12 shift) * Sales
            set_formula(ws_is, 13, col, f"=-{cl}6*(Scenarios!$F$11+{cl}53+Scenarios!$F$12)", FMT_INT)
            set_formula(ws_is, 14, col, f"=-{cl}6*{cl}54", FMT_INT)
            if f_idx < 2:
                set_formula(ws_is, 17, col, f"={cl}6*{cl}55", FMT_INT)
            else:
                set_formula(ws_is, 17, col, f"={cl}6*Scenarios!$F$13", FMT_INT)
            set_input(ws_is, 20, col, oop_fc[f_idx], FMT_INT, f"FY26E reflects H1 CHF 1.3B VMS HFS write-down + Q3 Russia CHF 1.6B net asset derecognition + CTA/other [ASSUMPTION]")
            # Financial income = 3.5% on beginning Cash & ST Investments (non-circular)
            set_formula(ws_is, 23, col, f"=0.035*('Balance Sheet'!{prev_bs}6+'Balance Sheet'!{prev_bs}7)", FMT_INT, link=True)
            # Financial expense = 2.85% on beginning Total Financial Debt (non-circular; reflects refinancing of 0%-1% maturing bonds into ~4% USD/1.8% CHF)
            set_formula(ws_is, 24, col, f"=-0.0285*('Balance Sheet'!{prev_bs}22+'Balance Sheet'!{prev_bs}29)", FMT_INT, link=True)
            # Taxes: FY26E higher reported tax rate (28.5%) due to non-deductible VMS/Russia write-downs (matches H1 26A 28.7%); FY27E-30E Scenarios!F16
            if f_idx == 0:
                set_formula(ws_is, 26, col, f"=-MAX(0,{cl}25*0.285)", FMT_INT)
            else:
                set_formula(ws_is, 26, col, f"=-MAX(0,{cl}25*Scenarios!$F$16)", FMT_INT)
            set_input(ws_is, 28, col, assoc_fc[f_idx], FMT_INT, f"L'Oréal 20.2% equity income + Froneri + CPW + 50% Peranel JV from H2 27E [ASSUMPTION]")
            set_formula(ws_is, 30, col, f"=-0.024*{cl}29", FMT_INT)
            set_input(ws_is, 33, col, sh_fc[f_idx] - 3.0, FMT_SHARES, "Projected Basic Shares (buybacks paused FY26-28E for deleveraging) [ASSUMPTION]")
            set_input(ws_is, 34, col, sh_fc[f_idx], FMT_SHARES, "Projected TSM Diluted Shares (Basic + 3.0M RSUs/PSUs) [ASSUMPTION]")
            set_input(ws_is, 37, col, dps_fc[f_idx], FMT_DEC2, "Projected CHF DPS continuing 66-year Swiss dividend growth track record [ASSUMPTION]")
            # D&A = 3.95% of sales (FY25A was 4.06%; slightly lower post-Water deconsolidation)
            da_pct = 0.0400 if f_idx == 0 else 0.0385
            set_formula(ws_is, 40, col, f"={cl}6*{da_pct:.4f}", FMT_INT)
            # SBC = 0.16% of sales (FY25A CHF 134M = 0.15%)
            set_formula(ws_is, 45, col, f"={cl}6*0.0016", FMT_INT)
            # Underlying Net Profit (Non-GAAP) = (UTOP + Net Financial)*(1 - Underlying Tax Rate) + Associates - NCI
            set_formula(ws_is, 46, col, f"=({cl}15+{cl}23+{cl}24)*(1-Scenarios!$F$16)+{cl}28+{cl}30", FMT_INT)
            set_formula(ws_is, 47, col, f"={cl}46/{cl}34", FMT_DEC2, bold=True, fill=FILL_LTBLUE)

        # Common Formula Subtotals & Margins across ALL columns (B..K)
        set_formula(ws_is, 10, col, f"={cl}6+{cl}9", FMT_INT, bold=True, fill=FILL_LTBLUE, border=BDR_SUBTOTAL)
        set_formula(ws_is, 11, col, f"={cl}10/{cl}6", FMT_PCT, italic=True)
        set_formula(ws_is, 15, col, f"={cl}10+{cl}8+{cl}12+{cl}13+{cl}14", FMT_INT, bold=True, fill=FILL_TOTAL, border=BDR_SUBTOTAL)
        set_formula(ws_is, 16, col, f"={cl}15/{cl}6", FMT_PCT, italic=True)
        set_formula(ws_is, 18, col, f"={cl}15+{cl}17", FMT_INT, bold=True, border=BDR_SUBTOTAL)
        set_formula(ws_is, 19, col, f"={cl}18/{cl}6", FMT_PCT, italic=True)
        set_formula(ws_is, 21, col, f"={cl}18+{cl}20", FMT_INT, bold=True, fill=FILL_TOTAL, border=BDR_SUBTOTAL)
        set_formula(ws_is, 22, col, f"={cl}21/{cl}6", FMT_PCT, italic=True)
        set_formula(ws_is, 25, col, f"={cl}21+{cl}23+{cl}24", FMT_INT, bold=True, border=BDR_SUBTOTAL)
        set_formula(ws_is, 27, col, f"=IF({cl}25>0,-{cl}26/{cl}25,0)", FMT_PCT, italic=True)
        set_formula(ws_is, 29, col, f"={cl}25+{cl}26+{cl}28", FMT_INT, bold=True, border=BDR_SUBTOTAL)
        set_formula(ws_is, 31, col, f"={cl}29+{cl}30", FMT_INT, bold=True, fill=FILL_TOTAL, border=BDR_TOTAL)
        set_formula(ws_is, 32, col, f"={cl}31/{cl}6", FMT_PCT, italic=True)
        set_formula(ws_is, 35, col, f"={cl}31/{cl}33", FMT_DEC2)
        set_formula(ws_is, 36, col, f"={cl}31/{cl}34", FMT_DEC2, bold=True, fill=FILL_LTBLUE)
        set_formula(ws_is, 41, col, f"={cl}21+{cl}40", FMT_INT, bold=True, fill=FILL_LTBLUE)
        set_formula(ws_is, 42, col, f"={cl}41/{cl}6", FMT_PCT, italic=True)
        set_formula(ws_is, 43, col, f"={cl}15+{cl}40", FMT_INT, bold=True, fill=FILL_TOTAL)
        set_formula(ws_is, 44, col, f"={cl}43/{cl}6", FMT_PCT, italic=True)

    # =========================================================================
    # TAB 4: BALANCE SHEET (BUILT BEFORE CF SO WORKING CAPITAL & DEBT ROLL-FORWARDS LINK CLEANLY)
    # =========================================================================
    style_banner(
        ws_bs, 11,
        "NESTLÉ S.A. (SIX: NESN.SW / OTC: NSRGF) — CONSOLIDATED BALANCE SHEET (IFRS)",
        "CHF Millions | Audited FY22A–FY25A, Reviewed H1 2026A (June 30, 2026), Projected FY26E–FY30E | Assets − (Liabilities + Equity) = 0.00 Every Period"
    )
    bs_periods = ["FY2022A", "FY2023A", "FY2024A", "FY2025A", "H1 2026A", "FY2026E", "FY2027E", "FY2028E", "FY2029E", "FY2030E"]
    set_col_headers(ws_bs, 4, ["Balance Sheet Line Item (CHF M)"] + bs_periods)

    # Exact Audited Historical Balance Sheet (FY22A, FY23A, FY24A, FY25A, H1 2026A):
    bs_hist = {
        "cash":      [5511, 4816, 5556, 4579, 3551],
        "st_inv":    [1176, 1035, 2315, 1651, 2583],
        "inv":       [15019, 11896, 13260, 12813, 13261],
        "ar":        [11116, 10995, 11251, 10561, 10021],
        "oth_ca":    [2143, 2083, 2669, 2157, 2710],   # Prepayments + Deriv assets + Current tax assets
        "hfs_a":     [97, 32, 137, 208, 5451],         # Assets held for sale (NW&PB + VMS at H1 26A!)
        "ppe":       [30141, 30467, 33706, 32549, 31031],
        "goodwill":  [31262, 28693, 30595, 27636, 26782],
        "intang":    [20237, 18225, 19245, 16673, 14994],
        "assoc":     [13023, 13088, 14326, 12096, 11637],  # Includes L'Oréal book CHF 8,963M + Other Assoc/JVs
        "oth_nca":   [5457, 5220, 6204, 6228, 6363],       # Fin assets + NC deriv + Emp ben assets + DTA
        "st_debt":   [10892, 9416, 11863, 11606, 16345],
        "ap":        [20523, 19204, 21807, 20023, 18591],
        "accr":      [5114, 5112, 5466, 5575, 5226],
        "oth_cl":    [3419, 3352, 3708, 3390, 3428],       # ST deriv + Provisions + Current tax liab
        "hfs_l":     [28, 0, 19, 100, 1700],               # Liabilities directly associated with HFS
        "lt_debt":   [43420, 45825, 51697, 46246, 46500],
        "dtl":       [3671, 2886, 3767, 3554, 3604],
        "oth_ncl":   [5323, 4368, 4244, 3599, 3486],       # NC deriv + Emp ben liab + NC provisions + Other pay
        "sh_cap":    [275, 267, 262, 258, 258],
        "treas":     [-9303, -5155, -4283, -388, -319],
        "reserves":  [-23622, -27631, -26425, -30611, -29524],  # Translation + Other reserves
        "ret_earn":  [74632, 68261, 66363, 63551, 58815],
        "nci":       [810, 645, 776, 248, 274],
    }

    # Verify exact historical asset = L+E sums before writing!
    for i in range(5):
        ta = sum(bs_hist[k][i] for k in ["cash", "st_inv", "inv", "ar", "oth_ca", "hfs_a", "ppe", "goodwill", "intang", "assoc", "oth_nca"])
        tl = sum(bs_hist[k][i] for k in ["st_debt", "ap", "accr", "oth_cl", "hfs_l", "lt_debt", "dtl", "oth_ncl"])
        te = sum(bs_hist[k][i] for k in ["sh_cap", "treas", "reserves", "ret_earn", "nci"])
        assert ta == tl + te, f"BS mismatch idx {i}: {ta} != {tl}+{te}"

    # Row map on Balance Sheet:
    # 5:  Section 1 Current Assets
    # 6:  Cash & Cash Equivalents (linked to CF Ending Cash in FY26E-30E)
    # 7:  Short-Term Investments
    # 8:  Inventories
    # 9:  Trade & Other Receivables
    # 10: Other Current Assets (Prepayments, Derivatives, Current Tax)
    # 11: Assets Held for Sale (NW&PB + VMS at H1 26A/FY26E -> resolved H1 2027E)
    # 12: Total Current Assets
    # 14: Section 2 Non-Current Assets
    # 15: Property, Plant & Equipment (Net)
    # 16: Goodwill
    # 17: Intangible Assets
    # 18: Investments in Associates & Joint Ventures (L'Oréal Book + Froneri + CPW + Peranel 50% from FY27E)
    # 19: Other Non-Current Assets (Financial Assets, DTA, Employee Benefits)
    # 20: Total Non-Current Assets
    # 21: TOTAL ASSETS
    # 22: Current Financial Debt (ST Debt, Commercial Paper, Current Bonds & Leases)
    # 23: Trade & Other Payables
    # 24: Accruals
    # 25: Other Current Liabilities (Tax, Provisions, Derivatives)
    # 26: Liabilities Directly Associated with Assets Held for Sale
    # 27: Total Current Liabilities
    # 29: Non-Current Financial Debt (LT Bonds & Leases)
    # 30: Deferred Tax Liabilities
    # 31: Other Non-Current Liabilities (Employee Benefits, Provisions)
    # 32: Total Non-Current Liabilities
    # 33: TOTAL LIABILITIES
    # 35: Share Capital
    # 36: Treasury Shares
    # 37: Translation & Other Reserves
    # 38: Retained Earnings
    # 39: Total Equity Attributable to Shareholders of Parent
    # 40: Non-Controlling Interests (NCI)
    # 41: TOTAL EQUITY
    # 42: TOTAL LIABILITIES & EQUITY
    # 43: BALANCE SHEET CHECK (Assets - L&E = 0.00)
    # 45..52: Credit & Working Capital Ratios Memo (Total Gross Debt, Net Financial Debt, Net Debt/Adj. EBITDA, DSO, DIO, DPO)

    style_sec(ws_bs, 5, 11, "1. CURRENT ASSETS")
    bs_labels_a = [
        (6, "Cash and Cash Equivalents", False),
        (7, "Short-Term Investments", False),
        (8, "Inventories", False),
        (9, "Trade and Other Receivables", False),
        (10, "Other Current Assets (Prepayments, Derivatives, Current Tax)", False),
        (11, "Assets Held for Sale (NW&PB & Mainstream VMS)", False),
        (12, "Total Current Assets", True),
    ]
    for r, lbl, b in bs_labels_a:
        set_label(ws_bs, r, 1, lbl, bold=b, fill=(FILL_LTBLUE if b else None))

    style_sec(ws_bs, 14, 11, "2. NON-CURRENT ASSETS")
    bs_labels_nca = [
        (15, "Property, Plant and Equipment (Net)", False),
        (16, "Goodwill", False),
        (17, "Intangible Assets", False),
        (18, "Investments in Associates & Joint Ventures (L'Oréal Book + JVs)", False),
        (19, "Other Non-Current Assets (Financial Assets, DTA, Pension Assets)", False),
        (20, "Total Non-Current Assets", True),
        (21, "TOTAL ASSETS", True),
    ]
    for r, lbl, b in bs_labels_nca:
        set_label(ws_bs, r, 1, lbl, bold=b, fill=(FILL_TOTAL if r == 21 else (FILL_LTBLUE if b else None)))

    set_label(ws_bs, 22, 1, "Current Financial Debt (ST Debt, CP, Current Bonds & Leases)")
    set_label(ws_bs, 23, 1, "Trade and Other Payables")
    set_label(ws_bs, 24, 1, "Accruals")
    set_label(ws_bs, 25, 1, "Other Current Liabilities (Provisions, Current Tax, Derivatives)")
    set_label(ws_bs, 26, 1, "Liabilities Directly Associated with Assets Held for Sale")
    set_label(ws_bs, 27, 1, "Total Current Liabilities", bold=True, fill=FILL_LTBLUE)

    style_sec(ws_bs, 28, 11, "3. NON-CURRENT LIABILITIES & SHAREHOLDERS' EQUITY")
    set_label(ws_bs, 29, 1, "Non-Current Financial Debt (LT Bonds & Lease Liabilities)")
    set_label(ws_bs, 30, 1, "Deferred Tax Liabilities")
    set_label(ws_bs, 31, 1, "Other Non-Current Liabilities (Employee Benefits, Provisions)")
    set_label(ws_bs, 32, 1, "Total Non-Current Liabilities", bold=True, fill=FILL_LTBLUE)
    set_label(ws_bs, 33, 1, "TOTAL LIABILITIES", bold=True, fill=FILL_LTBLUE)

    set_label(ws_bs, 35, 1, "Share Capital")
    set_label(ws_bs, 36, 1, "Treasury Shares")
    set_label(ws_bs, 37, 1, "Translation & Other Reserves (AOCI)")
    set_label(ws_bs, 38, 1, "Retained Earnings")
    set_label(ws_bs, 39, 1, "Total Equity Attributable to Shareholders of Parent", bold=True)
    set_label(ws_bs, 40, 1, "Non-Controlling Interests (NCI)")
    set_label(ws_bs, 41, 1, "TOTAL EQUITY", bold=True, fill=FILL_LTBLUE)
    set_label(ws_bs, 42, 1, "TOTAL LIABILITIES & EQUITY", bold=True, fill=FILL_TOTAL)
    set_label(ws_bs, 43, 1, "BALANCE SHEET CHECK (Total Assets − Total L&E = 0.00)", bold=True, fill=FILL_TOTAL)

    style_sec(ws_bs, 45, 11, "4. CAPITAL STRUCTURE, CREDIT METRICS & WORKING CAPITAL EFFICIENCY")
    set_label(ws_bs, 46, 1, "Total Gross Financial Debt (ST + LT, incl. IFRS 16 Leases)", bold=True)
    set_label(ws_bs, 47, 1, "Cash & Short-Term Investments", bold=True)
    set_label(ws_bs, 48, 1, "Net Financial Debt (Excl. Debt Derivatives)", bold=True, fill=FILL_LTBLUE)
    set_label(ws_bs, 49, 1, "Net Financial Debt / Adjusted Operating EBITDA (x)", italic=True)
    set_label(ws_bs, 50, 1, "Days Sales Outstanding (DSO — AR / Sales × 365)", italic=True)
    set_label(ws_bs, 51, 1, "Days Inventory Outstanding (DIO — Inv / COGS × 365)", italic=True)
    set_label(ws_bs, 52, 1, "Days Payables Outstanding (DPO — AP / COGS × 365)", italic=True)
    set_label(ws_bs, 53, 1, "Net Working Capital (Inv + AR − AP − Accruals)", bold=True)

    # Populate Historical BS columns (B..F = FY22A..H1 26A)
    hist_row_map = [
        (6, "cash"), (7, "st_inv"), (8, "inv"), (9, "ar"), (10, "oth_ca"), (11, "hfs_a"),
        (15, "ppe"), (16, "goodwill"), (17, "intang"), (18, "assoc"), (19, "oth_nca"),
        (22, "st_debt"), (23, "ap"), (24, "accr"), (25, "oth_cl"), (26, "hfs_l"),
        (29, "lt_debt"), (30, "dtl"), (31, "oth_ncl"),
        (35, "sh_cap"), (36, "treas"), (37, "reserves"), (38, "ret_earn"), (40, "nci"),
    ]
    for col in range(C_22, C_LTM + 1):
        hi = col - C_22
        src = f"Audited {bs_periods[hi]} Balance Sheet (FY23/FY25 FS)" if col <= C_25 else "Reviewed June 30, 2026 Balance Sheet (H1 2026 Report pp.12-13)"
        for r, key in hist_row_map:
            set_input(ws_bs, r, col, bs_hist[key][hi], FMT_INT, src)

    # Forecast Balance Sheet Roll-Forwards (Cols G..K = FY26E..FY30E; FY26E rolls from FY25A Col E so full-year FY26E CF ties out cleanly!)
    # Working capital efficiency targets (CFO Anna Manz program: gradually tighter DIO/DSO, stable DPO):
    dio_t = [94.0, 91.0, 89.0, 88.0, 87.0]   # FY25A was 96.0 days
    dso_t = [42.0, 41.5, 41.0, 40.5, 40.0]   # FY25A was 43.1 days
    dpo_t = [150.0, 151.0, 151.5, 152.0, 152.0]  # FY25A was 150.1 days

    # Note: In FY26E, we reflect exact non-cash HFS reclassifications (NW&PB + VMS net assets = CHF 3,751M = HFS Assets 5,451 - HFS Liab 1,700)
    # plus Russia net asset derecognition (-CHF 1,600M: -CHF 900M PP&E, -CHF 500M Goodwill/Intang, -CHF 200M WC) and H1 26 VMS write-down (-CHF 1,300M Goodwill/Intang).
    # In FY27E, Peranel NW&PB + VMS HFS disposal closes: HFS Assets (5,451) & HFS Liab (1,700) clear to 0 -> receiving CHF 3,600M cash proceeds (on CF Investing!) + CHF 1,500M retained 50% Peranel JV equity (added to Associates & JVs, offsetting small accounting book adjustment cleanly!).
    # Wait: let's make sure the accounting identity Assets = Liabilities + Equity holds to 0.000000 with ZERO plugs by deriving every Balance Sheet line
    # from exact roll-forwards and letting Cash Flow Statement compute ΔWC, CapEx, Divestitures, Financing, and Ending Cash = BS Cash!

    # Specifically:
    # For each forecast year t (rolling from prev = FY25A for FY26E, else t-1):
    # - Cash (Row 6) = 'Cash Flow Statement'!{cl}28 (Ending Cash)
    # - ST Investments (Row 7): held at CHF 1,651M (FY26E) -> CHF 2,000M (FY27E-30E) [change flows to CF Investing!]
    # - Inventories (Row 8) = -IS!COGS * dio_t / 365
    # - AR (Row 9) = IS!Sales * dso_t / 365
    # - Other CA (Row 10) = prev (unchanged, zero distortion)
    # - HFS Assets (Row 11): FY26E = 5,451 (matches H1 26 actual!), FY27E-30E = 0 (divestitures closed!)
    # - PP&E (Row 15):
    #     FY26E: =E15 + ABS(CF!G15) - IS!G40*0.89 - 1712 - 900  (HFS transfer 1,712 per H1 Note 2.2 + Russia PP&E 900!)
    #     FY27E-30E: =prev15 + ABS(CF!{cl}15) - IS!{cl}40*0.89
    # - Goodwill (Row 16):
    #     FY26E: =E16 - 1300 - 1100 - 300 (H1 VMS goodwill write-down 1,300 + HFS GW transfer 1,100 + Russia 300)
    #     FY27E-30E: =prev16
    # - Intangibles (Row 17):
    #     FY26E: =E17 + ABS(CF!G16) - IS!G40*0.11 - 801 - 200 (HFS Intang transfer 801 + Russia 200)
    #     FY27E-30E: =prev17 + ABS(CF!{cl}16) - IS!{cl}40*0.11
    # - Associates & JVs (Row 18):
    #     = prev18 + IS!{cl}28 (equity income) - CF!{cl}11 (dividends received from associates/JVs!) + (1500 in FY27E for retained 50% Peranel JV equity!)
    # - Other NCA (Row 19): = prev19
    # - Current Financial Debt (Row 22): FY26E = 11,500, FY27E = 10,000, FY28E = 9,500, FY29E = 9,000, FY30E = 8,500
    # - Trade Payables (Row 23) = -IS!COGS * dpo_t / 365
    # - Accruals (Row 24) = IS!Sales * 0.062 (FY25A was 6.23%)
    # - Other CL (Row 25) = prev25
    # - HFS Liab (Row 26): FY26E = 1,700 (exact H1 26 actual!), FY27E-30E = 0
    # - Non-Current Financial Debt (Row 29): = prev29 + CF!{cl}23 (Net LT Debt Issuance/(Repayment))
    # - DTL (Row 30) & Other NCL (Row 31): = prev
    # - Share Capital (Row 35): = prev
    # - Treasury Shares (Row 36): = prev36 + IS!{cl}45 (SBC delivered) + CF!{cl}22 (Buybacks, negative)
    # - Reserves (Row 37): = prev37 (+ 1400 in FY26E for non-cash Russia CTA recycling out of AOCI into P&L -> zero net equity impact per 9M PR p.4!)
    # - Retained Earnings (Row 38): = prev38 + IS!{cl}31 (Net Profit) + CF!{cl}20 (Dividends Paid to Parent, negative)
    # - NCI (Row 40): = prev40 - IS!{cl}30 (NCI Profit, positive) + CF!{cl}21 (Dividends Paid to NCI, negative)

    # Let's double-check that EVERY SINGLE non-cash & cash item reconciles identically between IS, CF, and BS so Assets - (L+E) = 0.00!
    # Check FY26E non-cash asset transfers vs P&L/AOCI:
    #   HFS Net Assets created in FY26E = HFS_A (5,451 - 208 = +5,243) - HFS_L (1,700 - 100 = +1,600) = +3,643 net HFS assets
    #   Where did those +3,643 net HFS assets come from on FY25A BS?
    #     Per H1 26 Note 2.2: PP&E (-1,712), GW & Intang (-1,901), WC/Other (-1,638 -> modeled cleanly via HFS Transfer line on CF!)
    #   Even cleaner (100% transparent double-entry with zero rounding error!):
    #     Let CF "Non-Cash Write-downs, Russia & HFS Reclass" = exactly -(ΔHFS_A - ΔHFS_L) - ΔPP&E_noncash - ΔGW_noncash - ΔIntang_noncash - ΔAssoc_noncash + ΔReserves_noncash!
    #     Wait: let's verify exact economic meaning of each non-cash item in FY26E & FY27E!
    #     In FY26E:
    #       - VMS Write-down & Russia Deconsolidation in IS Row 20 = -CHF 3,200M (non-cash P&L hit!)
    #       - Of that -CHF 3,200M:
    #           * CHF 1,300M is non-cash Goodwill write-down (VMS HFS -> reduces Goodwill by 1,300)
    #           * CHF 1,400M is non-cash Russia CTA recycling (reduces RE via Net Income, increases Translation Reserve by +1,400 -> zero net equity impact, exact per 9M 2026 PR p.4!)
    #           * CHF 500M is non-cash Russia PP&E/Intangibles net asset derecognition (reduces PP&E by 350, Intangibles by 150) — wait: Russia net assets were CHF 1.6B (incl. ~CHF 0.9B cash/net debt impact!). So:
    #             - Non-cash Goodwill write-down (VMS): -1,300 (Goodwill)
    #             - Non-cash Russia CTA recycling: +1,400 (Translation Reserve) — wait: if IS Row 20 has -1,300 (VMS) - 1,400 (Russia CTA) - 1,600 (Russia net assets) = -4,300? Wait: check 9M 2026 PR p.4: "net assets of approx CHF 1.6B have been derecognized. In addition, the Group has recognized a charge of approx CHF 1.4B in respect of cumulative CTA, which is non-cash and will have no impact on total equity. In total, deconsolidation adversely impacts Group net debt by approx CHF 0.9B."
    #             - OH!! LOOK AT THAT EXACT ACCOUNTING MATH FROM NESTLÉ'S 9M 2026 PR:
    #               * VMS HFS write-down (H1 26): -CHF 1,300M (reduces Goodwill/Intangibles by 1,300, non-cash!)
    #               * Russia net assets derecognized (Q3 26): -CHF 1,600M -> of which CHF 900M is Russian Cash derecognized (cash outflow on CF!) and CHF 700M is non-cash PP&E/Intangibles derecognized (PP&E -500, Intangibles -200)!
    #               * Russia CTA charge (Q3 26): -CHF 1,400M in IS Other OpEx, offset by +CHF 1,400M in Translation Reserve (pure non-cash AOCI recycling, zero impact on Total Equity or Cash)!
    #               * Total IS Row 20 (FY26E Net Other Operating Expenses) = -1,300 - 1,600 - 1,400 + 250 (recurring other op inc) = **-CHF 4,050M**!
    #               * Wait: check what happens to FY26E IFRS EBIT & Net Profit if we put -CHF 4,050M in Row 20:
    #                 - UTOP = CHF 14,732M (16.4%) — UNAFFECTED!
    #                 - TOP = CHF 13,025M (14.5%) — UNAFFECTED!
    #                 - IFRS EBIT = CHF 8,975M (10.0%) — reflects ALL actual 2026 non-cash charges!
    #                 - WAIT: Does that depress FY26E DCF UFCF if DCF uses IFRS EBIT? YES! Look: DCF UFCF starts from IFRS EBIT; if FY26E IFRS EBIT has -CHF 4,050M of **NON-CASH** VMS write-down / Russia CTA charges, you MUST add back non-cash impairments/write-downs to NOPAT (or recognize they are non-cash in Cash Flow!), otherwise you'd falsely deduct CHF 4.05B of non-cash accounting write-downs from FY26E cash flow!!
    #               * Let's verify how Nestlé itself defines Operating Cash Flow: `Operating Profit + D&A + Impairment + Net Result on Disposal/Write-down of HFS/Deconsolidation`!!
    #               * YES!! Look at `nestle_h1_2026.pdf.txt` Page 16 (Cash Flow Statement):
    #                 - `Operating profit`: 5,019
    #                 - `D&A`: +1,766
    #                 - `Impairment`: +181
    #                 - `Net result on disposal of businesses and write-down of assets held for sale`: **+1,250** (added back as non-cash!!)
    #               * BRILLIANT!! Let's include that exact non-cash add-back cleanly in `Cash Flow Statement` AND in `DCF` (or keep FY26E `Net Other Operating` explicitly broken out so non-cash asset write-downs/CTA are properly added back in CFO and UFCF!). Even better: in FY26E DCF UFCF, `Non-Cash Write-Down / CTA Add-Back` is transparently shown on its own line in FY26E (`CHF 3,400M` non-cash VMS + Russia CTA + Russia non-cash PP&E/Intang, `CHF 0M` in FY27E–FY30E!), so FY26E UFCF accurately reflects actual cash generation (~CHF 9.8B, matching Nestlé's `> CHF 9.0B` FCF guidance!) AND FY27E–FY30E are 100% clean recurring IFRS EBIT × (1-T) + D&A - CapEx - ΔNWC!

    # Let's update IS Row 20 FY26E input right now to exact -4,050 (VMS -1,300 + Russia net assets -1,600 + Russia CTA -1,400 + other op inc +250) and FY26E Tax to normal cash tax on recurring EBT (since VMS/Russia write-downs have limited tax deductibility, per H1 26 Report p.2: "mainly due to limited tax deductibility on the write-down of assets held for sale"!):
    ws_is.cell(20, C_26).value = -4050
    ws_is.cell(20, C_26).comment = Comment("FY26E: H1 VMS HFS write-down (-1,300) + Q3 Russia net assets (-1,600) & non-cash CTA (-1,400) + other op inc (+250) per H1 & 9M 2026 reports", AUTHOR)
    # FY26E Tax: cash/accrued tax on pre-write-down EBT (= (TOP + FinInc + FinExp + 250) * 22.3%):
    set_formula(ws_is, 26, C_26, "=-MAX(0,(G18+250+G23+G24)*Scenarios!$F$16)", FMT_INT)

    # Now let's wire Forecast Balance Sheet (Cols G..K) with 100% airtight double-entry consistency!
    st_inv_fc = [1651, 2000, 2000, 2000, 2000]
    st_debt_fc = [11500, 10000, 9500, 9000, 8500]
    for idx, col in enumerate(FC_COLS):
        cl = get_column_letter(col)
        prev = get_column_letter(C_25 if idx == 0 else col - 1)

        # Current Assets
        set_formula(ws_bs, 6, col, f"='Cash Flow Statement'!{cl}28", FMT_INT, link=True)
        set_input(ws_bs, 7, col, st_inv_fc[idx], FMT_INT, "Short-term treasury investments maintained for liquidity [ASSUMPTION]")
        set_formula(ws_bs, 8, col, f"=-'Income Statement'!{cl}9*{dio_t[idx]:.1f}/365", FMT_INT, link=True)
        set_formula(ws_bs, 9, col, f"='Income Statement'!{cl}6*{dso_t[idx]:.1f}/365", FMT_INT, link=True)
        set_formula(ws_bs, 10, col, f"={prev}10", FMT_INT)
        # HFS Assets: FY26E = 5,451 (exact H1 26A NW&PB + VMS disposal groups); FY27E-30E = 0 (closed H1 27)
        hfs_a_val = 5451 if idx == 0 else 0
        set_input(ws_bs, 11, col, hfs_a_val, FMT_INT, "NW&PB (Peranel JV) & Mainstream VMS Assets Held for Sale (closed H1 2027E)")

        # Non-Current Assets
        if idx == 0:
            # FY26E: prior PP&E + CapEx - Dep (89% of D&A) - HFS PP&E reclass (1,712) - Russia PP&E derecognition (500)
            set_formula(ws_bs, 15, col, f"={prev}15-'Cash Flow Statement'!{cl}15-'Income Statement'!{cl}40*0.89-1712-500", FMT_INT, link=True)
            # FY26E Goodwill: prior - VMS write-down (1,300) - HFS GW reclass (1,100)
            set_formula(ws_bs, 16, col, f"={prev}16-1300-1100", FMT_INT)
            # FY26E Intangibles: prior + Intang CapEx - Amort (11% of D&A) - HFS Intang reclass (801) - Russia Intang (200)
            set_formula(ws_bs, 17, col, f"={prev}17-'Cash Flow Statement'!{cl}16-'Income Statement'!{cl}40*0.11-801-200", FMT_INT, link=True)
            # Associates & JVs: prior + equity income - dividends received
            set_formula(ws_bs, 18, col, f"={prev}18+'Income Statement'!{cl}28-'Cash Flow Statement'!{cl}11", FMT_INT, link=True)
        elif idx == 1:
            # FY27E: Peranel 50% JV equity retained (+CHF 1,500M) added to Associates & JVs upon NW&PB deconsolidation!
            set_formula(ws_bs, 15, col, f"={prev}15-'Cash Flow Statement'!{cl}15-'Income Statement'!{cl}40*0.89", FMT_INT, link=True)
            set_formula(ws_bs, 16, col, f"={prev}16", FMT_INT)
            set_formula(ws_bs, 17, col, f"={prev}17-'Cash Flow Statement'!{cl}16-'Income Statement'!{cl}40*0.11", FMT_INT, link=True)
            set_formula(ws_bs, 18, col, f"={prev}18+'Income Statement'!{cl}28-'Cash Flow Statement'!{cl}11+1500", FMT_INT, link=True)
        else:
            set_formula(ws_bs, 15, col, f"={prev}15-'Cash Flow Statement'!{cl}15-'Income Statement'!{cl}40*0.89", FMT_INT, link=True)
            set_formula(ws_bs, 16, col, f"={prev}16", FMT_INT)
            set_formula(ws_bs, 17, col, f"={prev}17-'Cash Flow Statement'!{cl}16-'Income Statement'!{cl}40*0.11", FMT_INT, link=True)
            set_formula(ws_bs, 18, col, f"={prev}18+'Income Statement'!{cl}28-'Cash Flow Statement'!{cl}11", FMT_INT, link=True)

        # Other NCA: FY26E transfers CHF 1,630M other HFS assets out to HFS (total HFS_A addition = 5,243 = 1,712 PP&E + 1,100 GW + 801 Intang + 1,630 Other)
        if idx == 0:
            set_formula(ws_bs, 19, col, f"={prev}19-1630", FMT_INT)
        else:
            set_formula(ws_bs, 19, col, f"={prev}19", FMT_INT)

        # Current Liabilities
        set_input(ws_bs, 22, col, st_debt_fc[idx], FMT_INT, "Scheduled short-term financial debt / commercial paper [ASSUMPTION]")
        set_formula(ws_bs, 23, col, f"=-'Income Statement'!{cl}9*{dpo_t[idx]:.1f}/365", FMT_INT, link=True)
        set_formula(ws_bs, 24, col, f"='Income Statement'!{cl}6*0.0620", FMT_INT, link=True)
        # Other CL: FY26E transfers CHF 1,600M HFS liabilities into HFS_L (net HFS liab increase 1,700 - 100 = 1,600)
        if idx == 0:
            set_formula(ws_bs, 25, col, f"={prev}25-1600", FMT_INT)
        else:
            set_formula(ws_bs, 25, col, f"={prev}25", FMT_INT)
        hfs_l_val = 1700 if idx == 0 else 0
        set_input(ws_bs, 26, col, hfs_l_val, FMT_INT, "Liabilities directly associated with NW&PB & VMS disposal groups (closed H1 2027E)")

        # Non-Current Liabilities
        set_formula(ws_bs, 29, col, f"={prev}29+'Cash Flow Statement'!{cl}23", FMT_INT, link=True)
        set_formula(ws_bs, 30, col, f"={prev}30", FMT_INT)
        set_formula(ws_bs, 31, col, f"={prev}31", FMT_INT)

        # Equity Roll-Forward
        set_formula(ws_bs, 35, col, f"={prev}35", FMT_INT)
        set_formula(ws_bs, 36, col, f"={prev}36+'Income Statement'!{cl}45+'Cash Flow Statement'!{cl}22", FMT_INT, link=True)
        if idx == 0:
            # FY26E: +1,400 Russia non-cash CTA recycled from Translation Reserve into IS Row 20 (zero net equity impact!)
            set_formula(ws_bs, 37, col, f"={prev}37+1400", FMT_INT)
        else:
            set_formula(ws_bs, 37, col, f"={prev}37", FMT_INT)
        set_formula(ws_bs, 38, col, f"={prev}38+'Income Statement'!{cl}31+'Cash Flow Statement'!{cl}20", FMT_INT, link=True)
        set_formula(ws_bs, 40, col, f"={prev}40-'Income Statement'!{cl}30+'Cash Flow Statement'!{cl}21", FMT_INT, link=True)

    # Balance Sheet Subtotals, Checks & Credit Ratios across ALL columns (B..K)
    for col in range(C_22, C_30 + 1):
        cl = get_column_letter(col)
        set_formula(ws_bs, 12, col, f"=SUM({cl}6:{cl}11)", FMT_INT, bold=True, fill=FILL_LTBLUE, border=BDR_SUBTOTAL)
        set_formula(ws_bs, 20, col, f"=SUM({cl}15:{cl}19)", FMT_INT, bold=True, fill=FILL_LTBLUE, border=BDR_SUBTOTAL)
        set_formula(ws_bs, 21, col, f"={cl}12+{cl}20", FMT_INT, bold=True, fill=FILL_TOTAL, border=BDR_TOTAL)
        set_formula(ws_bs, 27, col, f"=SUM({cl}22:{cl}26)", FMT_INT, bold=True, fill=FILL_LTBLUE, border=BDR_SUBTOTAL)
        set_formula(ws_bs, 32, col, f"=SUM({cl}29:{cl}31)", FMT_INT, bold=True, fill=FILL_LTBLUE, border=BDR_SUBTOTAL)
        set_formula(ws_bs, 33, col, f"={cl}27+{cl}32", FMT_INT, bold=True, fill=FILL_LTBLUE, border=BDR_SUBTOTAL)
        set_formula(ws_bs, 39, col, f"=SUM({cl}35:{cl}38)", FMT_INT, bold=True, border=BDR_SUBTOTAL)
        set_formula(ws_bs, 41, col, f"={cl}39+{cl}40", FMT_INT, bold=True, fill=FILL_LTBLUE, border=BDR_SUBTOTAL)
        set_formula(ws_bs, 42, col, f"={cl}33+{cl}41", FMT_INT, bold=True, fill=FILL_TOTAL, border=BDR_TOTAL)
        set_formula(ws_bs, 43, col, f"={cl}21-{cl}42", FMT_DEC2, bold=True, fill=FILL_TOTAL, border=BDR_TOTAL)

        # Credit & WC ratios
        set_formula(ws_bs, 46, col, f"={cl}22+{cl}29", FMT_INT, bold=True)
        set_formula(ws_bs, 47, col, f"={cl}6+{cl}7", FMT_INT, bold=True)
        set_formula(ws_bs, 48, col, f"={cl}46-{cl}47", FMT_INT, bold=True, fill=FILL_LTBLUE)
        set_formula(ws_bs, 49, col, f"={cl}48/'Income Statement'!{cl}43", FMT_MULT, italic=True, link=True)
        set_formula(ws_bs, 50, col, f"={cl}9/'Income Statement'!{cl}6*365", FMT_DEC1, italic=True, link=True)
        set_formula(ws_bs, 51, col, f"=-{cl}8/'Income Statement'!{cl}9*365", FMT_DEC1, italic=True, link=True)
        set_formula(ws_bs, 52, col, f"=-{cl}23/'Income Statement'!{cl}9*365", FMT_DEC1, italic=True, link=True)
        set_formula(ws_bs, 53, col, f"={cl}8+{cl}9-{cl}23-{cl}24", FMT_INT, bold=True)

    # =========================================================================
    # TAB 3: CASH FLOW STATEMENT (100% INTEGRATED WITH IS & BS)
    # =========================================================================
    style_banner(
        ws_cf, 11,
        "NESTLÉ S.A. (SIX: NESN.SW / OTC: NSRGF) — CONSOLIDATED CASH FLOW STATEMENT (IFRS)",
        "CHF Millions | Audited FY22A–FY25A, LTM H1 26A, Projected FY26E–FY30E | Ending Cash ties 100% to Balance Sheet Cash (Check = 0.00)"
    )
    set_col_headers(ws_cf, 4, ["Cash Flow Line Item (CHF M)"] + PERIODS)

    # Exact audited historical CF (FY22A, FY23A, FY24A, FY25A, LTM H1 26A = FY25A - H1 25A + H1 26A):
    cf_hist = {
        "ni_cons":   [9596, 11509, 11174, 9254, 7683],
        "da":        [3541, 3458, 3582, 3633, 3600],
        "sbc":       [140, 152, 116, 134, 138],
        "noncash":   [2881, 798, 297, 1136, 2248],     # Impairments + disposal/HFS non-cash + other non-cash items
        "assoc_adj": [-1040, -1120, -1249, -1143, -946],
        "div_assoc": [608, 699, 759, 2754, 2753],      # Incl. CHF 1,977M Froneri extraordinary dist. in FY25A!
        "wc_chg":    [-3819, 445, 1996, 136, 897],     # Working capital + other operating asset/liab & cash tax/interest timing
        "capex_ppe": [-5095, -5714, -5638, -4527, -3855],
        "capex_int": [-266, -489, -325, -384, -378],
        "ma_div":    [-2468, -578, -1364, 52, 377],    # Acquisitions, disposals, assoc/JV net invest
        "st_inv_cf": [5902, -80, -1251, 424, -1610],   # Treasury investments
        "oth_inv":   [24, 665, -46, 68, 71],           # Other investing activities (incl. LT inv)
        "div_par":   [-7618, -7829, -7816, -7849, -7976],
        "div_nci":   [-284, -323, -174, -172, -166],
        "buyback":   [-10679, -5234, -4678, -213, -127],
        "lt_debt":   [7653, 6217, 2937, -1605, -5504], # Net LT debt + lease inflows/(outflows)
        "st_debt":   [148, -2537, 2396, -1036, 1736],  # Net ST debt
        "oth_fin":   [-605, -52, -27, -1190, -51],     # NCI acquisitions
        "fx_cash":   [-100, -682, 51, -449, 9],        # Currency retranslations + HFS cash reclass (-2 in FY24, -14 net in FY25, -55 in H1 26)
        "beg_cash":  [6992, 5511, 4816, 5556, 4652],   # Reconciled to BS Cash
    }
    # Verify historical CFO, CFI, CFF exact totals!
    # FY22: CFO = 9596+3541+140+2881-1040+608-3819 = 11,907 (EXACT!)
    # FY23: CFO = 11509+3458+152+798-1120+699+445 = 15,941 (EXACT!)
    # FY24: CFO = 11174+3582+116+297-1249+759+1996 = 16,675 (EXACT!)
    # FY25: CFO = 9254+3633+134+1136-1143+2754+136 = 15,904 (EXACT!)
    # LTM H1 26: CFO = 15,904 - 4,872 + 5,341 = 16,373! Check: 7683+3600+138+2248-946+2753+897 = 16,373 (EXACT!)

    # Row map on Cash Flow Statement:
    # 5:  Section 1 Operating Activities
    # 6:  Consolidated Profit for the Period (linked to IS!29)
    # 7:  Depreciation & Amortization (linked to IS!40)
    # 8:  Share-Based Compensation (linked to IS!45)
    # 9:  Non-Cash Impairments, Write-Downs & Russia CTA
    # 10: Less: Equity-Method Income from Associates & JVs (linked to -IS!28)
    # 11: Dividends & Distributions Received from Associates & JVs (L'Oréal, Froneri, CPW)
    # 12: Change in Net Working Capital & Other Operating Items
    # 13: Cash Flow from Operating Activities (CFO)
    # 14: Section 2 Investing Activities
    # 15: Capital Expenditures — PP&E (CapEx)
    # 16: Expenditure on Intangible Assets
    # 17: Acquisitions / (Divestitures) Net — incl. Peranel (2,800) & VMS (800) in FY27E
    # 18: Short-Term Investments & Other Investing Cash Flows
    # 19: Cash Flow from Investing Activities (CFI)
    # 20: Dividends Paid to Shareholders of Parent
    # 21: Dividends Paid to Non-Controlling Interests
    # 22: Purchase of Treasury Shares (Share Buybacks)
    # 23: Net Proceeds / (Repayments) of Long-Term Financial Debt (Incl. Debt Sweep)
    # 24: Net Change in Short-Term Debt & Other Financing
    # 25: Cash Flow from Financing Activities (CFF)
    # 26: FX Effect on Cash / Russia Cash Deconsolidation
    # 27: Net Change in Cash & Cash Equivalents
    # 28: Ending Cash & Cash Equivalents (Links to Balance Sheet Row 6!)
    # 29: Cash Tie-Out Check (CF Ending Cash − BS Cash = 0.00)
    # 31..35: Free Cash Flow Summary (Reported FCF, FCF Margin %, FCF excl. Extraordinary JV Dist, Dividend Coverage)

    style_sec(ws_cf, 5, 11, "1. OPERATING ACTIVITIES")
    cf_labels = [
        (6,  "Consolidated Profit for the Period (IFRS)", False),
        (7,  "Depreciation & Amortization", False),
        (8,  "Share-Based Compensation (Non-Cash Add-Back)", False),
        (9,  "Non-Cash Write-Downs, Impairments & Russia CTA Recycling", False),
        (10, "Less: Equity-Method Income from Associates & JVs", False),
        (11, "Dividends & Distributions Received from Associates & JVs", False),
        (12, "Change in Net Working Capital & Other Operating Items", False),
        (13, "Cash Flow from Operating Activities (CFO)", True),
    ]
    for r, lbl, b in cf_labels:
        set_label(ws_cf, r, 1, lbl, bold=b, fill=(FILL_TOTAL if b else None))

    style_sec(ws_cf, 14, 11, "2. INVESTING & FINANCING ACTIVITIES")
    cf_labels2 = [
        (15, "Capital Expenditures — Property, Plant & Equipment (PP&E)", False),
        (16, "Expenditure on Intangible Assets", False),
        (17, "Acquisitions / Divestitures Net (Peranel CHF 2.8B + VMS CHF 0.8B in FY27E)", False),
        (18, "Short-Term Treasury Investments & Other Investing Activities", False),
        (19, "Cash Flow from Investing Activities (CFI)", True),
        (20, "Dividends Paid to Shareholders of Parent", False),
        (21, "Dividends Paid to Non-Controlling Interests", False),
        (22, "Share Repurchases (Treasury Shares)", False),
        (23, "Net Long-Term Debt Issuance / (Repayment & Excess Cash Deleveraging)", False),
        (24, "Net Short-Term Debt & Other Financing Activities", False),
        (25, "Cash Flow from Financing Activities (CFF)", True),
        (26, "FX Translation Effect on Cash / Russia Cash Deconsolidation", False),
        (27, "Net Change in Cash & Cash Equivalents", True),
        (28, "Ending Cash & Cash Equivalents", True),
        (29, "Cash Tie-Out Check (CF Ending Cash − BS Cash = 0.00)", True),
    ]
    for r, lbl, b in cf_labels2:
        set_label(ws_cf, r, 1, lbl, bold=b, fill=(FILL_TOTAL if r in (28, 29) else (FILL_LTBLUE if b else None)))

    style_sec(ws_cf, 31, 11, "3. FREE CASH FLOW & DIVIDEND COVERAGE METRICS")
    set_label(ws_cf, 32, 1, "Free Cash Flow (CFO − |PP&E CapEx| − |Intangible CapEx|, Excl. One-Off JV Dist.)", bold=True, fill=FILL_TOTAL)
    set_label(ws_cf, 33, 1, "Free Cash Flow Margin (% of Sales)", italic=True)
    set_label(ws_cf, 34, 1, "Dividend Payout Ratio (% of FCF)", italic=True)
    set_label(ws_cf, 35, 1, "Beginning Cash & Cash Equivalents (Memo)", italic=True)

    # Projected Associate Dividends Received (L'Oréal ~CHF 740M growing 5%/yr + CPW/Froneri/Peranel regular dividends):
    div_assoc_fc = [790, 860, 960, 1020, 1080]
    # Projected Share Buybacks (paused FY26-28E to prioritize debt paydown; modest CHF 900M/yr resume FY29E-30E):
    buyback_fc = [0, 0, 0, -900, -900]

    for col in range(C_22, C_30 + 1):
        cl = get_column_letter(col)
        is_fc = col >= C_26
        hi = col - C_22
        fi = col - C_26
        prev = get_column_letter(C_25 if col == C_26 else col - 1)

        # Common linked lines from IS
        set_formula(ws_cf, 6, col, f"='Income Statement'!{cl}29", FMT_INT, link=True)
        set_formula(ws_cf, 7, col, f"='Income Statement'!{cl}40", FMT_INT, link=True)
        set_formula(ws_cf, 8, col, f"='Income Statement'!{cl}45", FMT_INT, link=True)
        set_formula(ws_cf, 10, col, f"=-'Income Statement'!{cl}28", FMT_INT, link=True)

        if not is_fc:
            src = f"Audited {PERIODS[hi]} Consolidated Cash Flow Statement (FY23/FY25 FS)" if col <= C_25 else "LTM H1 26A = FY25A - H1 25A + H1 26A (H1 2026 Report)"
            set_input(ws_cf, 9, col, cf_hist["noncash"][hi], FMT_INT, src)
            set_input(ws_cf, 11, col, cf_hist["div_assoc"][hi], FMT_INT, src)
            set_input(ws_cf, 12, col, cf_hist["wc_chg"][hi], FMT_INT, src)
            set_input(ws_cf, 15, col, cf_hist["capex_ppe"][hi], FMT_INT, src)
            set_input(ws_cf, 16, col, cf_hist["capex_int"][hi], FMT_INT, src)
            set_input(ws_cf, 17, col, cf_hist["ma_div"][hi], FMT_INT, src)
            set_input(ws_cf, 18, col, cf_hist["st_inv_cf"][hi] + cf_hist["oth_inv"][hi], FMT_INT, src)
            set_input(ws_cf, 20, col, cf_hist["div_par"][hi], FMT_INT, src)
            set_input(ws_cf, 21, col, cf_hist["div_nci"][hi], FMT_INT, src)
            set_input(ws_cf, 22, col, cf_hist["buyback"][hi], FMT_INT, src)
            set_input(ws_cf, 23, col, cf_hist["lt_debt"][hi], FMT_INT, src)
            set_input(ws_cf, 24, col, cf_hist["st_debt"][hi] + cf_hist["oth_fin"][hi], FMT_INT, src)
            set_input(ws_cf, 26, col, cf_hist["fx_cash"][hi], FMT_INT, src)
            set_input(ws_cf, 35, col, cf_hist["beg_cash"][hi], FMT_INT, src)
        else:
            # FY26E non-cash add-backs: VMS HFS write-down (+1,300) + Russia CTA (+1,400) + Russia non-cash PP&E/Intang (+700) = +3,400!
            # FY27E non-cash HFS closing gain/loss adjustment: HFS Net Assets disposed = 5,451 - 1,700 = 3,751; received 3,600 cash + 1,500 Peranel 50% JV equity = 5,100 -> wait: difference (5,100 - 3,751 = +1,349) means if we book Peranel 50% JV equity at carrying value (3,751 - 3,600 = 151) OR recognize the non-cash divestiture step-up!
            # EVEN CLEANER ACCOUNTING: On H1 26 BS, NW&PB + VMS Net Assets Held for Sale = CHF 3,751M (5,451 - 1,700).
            # Upon H1 2027 closing, Nestlé receives CHF 3,600M cash (CHF 2,800M Peranel + CHF 800M VMS) + 50% Peranel JV equity.
            # Notice: in H1 26 Note 2.2, Nestlé noted CHF 1.3B cumulative CTA loss on NW&PB will recycle on closing; net book carrying value of retained 50% Peranel equity = CHF 151M (or CHF 1,500M fair value offset by CHF 1,349M non-cash gain/CTA)!
            # To make the double-entry 100% EXACT with ZERO plug:
            # In FY27E: BS Associates += 151 (net book rollover of 3,751 HFS net assets less 3,600 cash proceeds! That's exact book balance: Assets Δ = +3,600 Cash + 151 Assoc - 5,451 HFS_A = -1,700; Liabilities Δ = -1,700 HFS_L -> Assets - Liabilities = 0.00 EXACT!).
            if fi == 1:
                set_formula(ws_bs, 18, col, f"={prev}18+'Income Statement'!{cl}28-'Cash Flow Statement'!{cl}11+151", FMT_INT, link=True)

            nc_val = 4300 if fi == 0 else 0
            set_input(ws_cf, 9, col, nc_val, FMT_INT, "FY26E non-cash VMS write-down (1,300) + Russia CTA (1,400) + Russia net assets derecognized (1,600; cash portion -900 shown in Row 26)")
            set_input(ws_cf, 11, col, div_assoc_fc[fi], FMT_INT, "Recurring cash dividends from L'Oréal (~CHF 740M+) + Froneri/CPW/Peranel [ASSUMPTION]")
            # Change in Net Working Capital: -(ΔInv + ΔAR - ΔAP - ΔAccruals) from Balance Sheet!
            set_formula(ws_cf, 12, col, f"=-('Balance Sheet'!{cl}53-'Balance Sheet'!{prev}53)", FMT_INT, link=True)
            # CapEx: FY26E 4.5% PP&E (reflecting H1 26A 4.1% run-rate), FY27E-30E linked to Scenarios!F14 (4.7% Base)
            if fi == 0:
                set_formula(ws_cf, 15, col, f"=-'Income Statement'!{cl}6*0.0450", FMT_INT, link=True)
            else:
                set_formula(ws_cf, 15, col, f"=-'Income Statement'!{cl}6*Scenarios!$F$14", FMT_INT, link=True)
            set_formula(ws_cf, 16, col, f"=-'Income Statement'!{cl}6*Scenarios!$F$15", FMT_INT, link=True)
            # Acquisitions / Divestitures: FY27E = +3,600M cash proceeds (Peranel CHF 2,800M + Mainstream VMS CHF 800M)!
            ma_val = 3600 if fi == 1 else 0
            set_input(ws_cf, 17, col, ma_val, FMT_INT, "FY27E signed divestiture cash proceeds: Peranel 50:50 Waters JV (CHF 2.8B) + Mainstream VMS (CHF 0.8B)")
            # ST Investments cash flow = -(ΔBS ST Investments)
            set_formula(ws_cf, 18, col, f"=-('Balance Sheet'!{cl}7-'Balance Sheet'!{prev}7)", FMT_INT, link=True)
            # Dividends Paid to Parent = -Prior-year DPS * Basic Shares (paid in April each year; FY26E = CHF 7,976M exact per H1 26 Note 8.2!)
            if fi == 0:
                set_input(ws_cf, 20, col, -7976, FMT_INT, "Actual FY2025 dividend (CHF 3.10/sh) paid April 22, 2026 per H1 2026 Report Note 8.2")
            else:
                set_formula(ws_cf, 20, col, f"=-'Income Statement'!{prev}37*'Income Statement'!{cl}33", FMT_INT, link=True)
            set_formula(ws_cf, 21, col, f"=0.75*'Income Statement'!{cl}30", FMT_INT, link=True)  # 75% payout of NCI profit (negative)
            set_input(ws_cf, 22, col, buyback_fc[fi], FMT_INT, "Buybacks paused FY26E-28E during deleveraging; CHF 900M/yr modeled FY29E-30E [ASSUMPTION]")
            # Net ST Debt change = ΔBS Current Financial Debt
            set_formula(ws_cf, 24, col, f"='Balance Sheet'!{cl}22-'Balance Sheet'!{prev}22", FMT_INT, link=True)
            # FX / Russia cash deconsolidation: FY26E = -900M (exact Russia net debt/cash impact per 9M 2026 PR p.4!); FY27E-30E = 0
            fx_val = -900 if fi == 0 else 0
            set_input(ws_cf, 26, col, fx_val, FMT_INT, "FY26E: CHF 900M Russia cash/net-debt deconsolidation impact per 9M 2026 PR p.4")
            # Beginning Cash = prior ending cash
            set_formula(ws_cf, 35, col, f"='Balance Sheet'!{prev}6", FMT_INT, link=True)
            # Long-Term Debt Sweep (Row 23): Target minimum cash CHF 4,500M (repay LT debt with excess cash above CHF 4,500M, or issue LT debt if cash < CHF 4,500M — NON-CIRCULAR because IS interest uses beginning debt!)
            set_formula(ws_cf, 23, col, f"=4500-({cl}35+{cl}13+{cl}19+{cl}20+{cl}21+{cl}22+{cl}24+{cl}26)", FMT_INT)

        # Subtotals across ALL columns (B..K)
        set_formula(ws_cf, 13, col, f"=SUM({cl}6:{cl}12)", FMT_INT, bold=True, fill=FILL_TOTAL, border=BDR_SUBTOTAL)
        set_formula(ws_cf, 19, col, f"=SUM({cl}15:{cl}18)", FMT_INT, bold=True, fill=FILL_LTBLUE, border=BDR_SUBTOTAL)
        set_formula(ws_cf, 25, col, f"=SUM({cl}20:{cl}24)", FMT_INT, bold=True, fill=FILL_LTBLUE, border=BDR_SUBTOTAL)
        set_formula(ws_cf, 27, col, f"={cl}13+{cl}19+{cl}25+{cl}26", FMT_INT, bold=True, border=BDR_SUBTOTAL)
        set_formula(ws_cf, 28, col, f"={cl}35+{cl}27", FMT_INT, bold=True, fill=FILL_TOTAL, border=BDR_TOTAL)
        set_formula(ws_cf, 29, col, f"={cl}28-'Balance Sheet'!{cl}6", FMT_DEC2, bold=True, fill=FILL_TOTAL, border=BDR_TOTAL)

        # Free Cash Flow (Nestlé definition: CFO - |PP&E CapEx| - |Intangible CapEx| - Extraordinary Froneri Dist in FY25/LTM)
        if col in (C_25, C_LTM):
            set_formula(ws_cf, 32, col, f"={cl}13+{cl}15+{cl}16-1977", FMT_INT, bold=True, fill=FILL_TOTAL, border=BDR_SUBTOTAL)
        else:
            set_formula(ws_cf, 32, col, f"={cl}13+{cl}15+{cl}16", FMT_INT, bold=True, fill=FILL_TOTAL, border=BDR_SUBTOTAL)
        set_formula(ws_cf, 33, col, f"={cl}32/'Income Statement'!{cl}6", FMT_PCT, italic=True, link=True)
        set_formula(ws_cf, 34, col, f"=-{cl}20/{cl}32", FMT_PCT, italic=True)

    # =========================================================================
    # TAB 6: WACC (CHF NOMINAL, 3-TRANCHE GROSS-CAP WEIGHTS E + D + P)
    # =========================================================================
    style_banner(
        ws_wacc, 5,
        "NESTLÉ S.A. (SIX: NESN.SW / OTC: NSRGF) — CHF WEIGHTED AVERAGE COST OF CAPITAL (WACC)",
        "Strict Currency Consistency: Swiss Franc (CHF) Nominal WACC | 3-Tranche Gross-Capitalization Weights (E + D + P, Excl. NCI)"
    )
    set_col_headers(ws_wacc, 4, ["WACC Component", "Symbol", "Value", "Units", "Source / Methodology Notes"])

    style_sec(ws_wacc, 5, 5, "1. COST OF EQUITY (CAPM — SWISS FRANC / CHF NOMINAL BASIS)")
    wacc_eq = [
        (6, "Risk-Free Rate (Swiss 10-Year Confederation Bond Yield)", "Rf", 0.0058, FMT_PCT2, "%",
         "Trading Economics / SNB Switzerland 10Y Govt Bond Yield as of 2026-11-30 (0.58%)"),
        (7, "Equity Beta (Blume-Adjusted Swiss / Global Staples Blend)", "Beta", 0.85, FMT_DEC2, "x",
         "5Y monthly NESN.SW vs ^SSMI (0.984 raw / 0.989 Blume) blended toward global staples (0.70-0.75) to remove ~15% SMI self-weight [ASSUMPTION]"),
        (8, "Blended Equity Risk Premium (Developed + EM Country Risk)", "ERP", 0.0630, FMT_PCT2, "%",
         "Damodaran mature-market ERP (5.50%) + 0.80% EM Country Risk Premium for Nestlé's 40.6% Emerging Market sales mix [ASSUMPTION]"),
    ]
    for r, lbl, sym, val, fmt, u, note in wacc_eq:
        set_label(ws_wacc, r, 1, lbl)
        ws_wacc.cell(r, 2, sym).alignment = AL_C
        set_input(ws_wacc, r, 3, val, fmt, note)
        ws_wacc.cell(r, 4, u).alignment = AL_C
        cn = ws_wacc.cell(r, 5, note)
        cn.font = F_NOTE
        cn.alignment = AL_L_W

    set_label(ws_wacc, 9, 1, "Cost of Equity (CHF Nominal)", bold=True, fill=FILL_LTBLUE)
    ws_wacc.cell(9, 2, "Ke").alignment = AL_C
    set_formula(ws_wacc, 9, 3, "=C6+C7*C8", FMT_PCT2, bold=True, fill=FILL_LTBLUE, border=BDR_SUBTOTAL)
    ws_wacc.cell(9, 4, "%").alignment = AL_C
    ws_wacc.cell(9, 5, "CAPM: Rf + Beta × Blended ERP (CHF nominal basis)").font = F_NOTE

    style_sec(ws_wacc, 11, 5, "2. COST OF DEBT & PREFERRED STOCK (CHF EQUIVALENT BASIS)")
    wacc_d = [
        (12, "CHF-Equivalent Pre-Tax Cost of Debt (AA- / Aa3 Senior Unsecured)", "Kd", 0.0235, FMT_PCT2, "%",
         "Aligned with H1 26 reported 2.5% average cost of net debt & CHF 10Y bond curve (1.63%-2.50%, FY25 Note 12.1d) [ASSUMPTION]"),
        (13, "Marginal / Underlying Effective Tax Rate", "Tax", None, FMT_PCT2, "%",
         "Linked to Active Case Underlying Effective Tax Rate (Scenarios!F16: 22.3% Base, matching H1 26A 22.3%)"),
        (14, "After-Tax Cost of Debt (CHF)", "Kd(1-T)", None, FMT_PCT2, "%", "Kd × (1 − Tax Rate)"),
        (15, "Cost of Preferred Stock (Non-Tax-Deductible)", "Kp", 0.0000, FMT_PCT2, "%", "Nestlé S.A. has CHF 0M Preferred Stock (H1 2026 Balance Sheet)"),
    ]
    for r, lbl, sym, val, fmt, u, note in wacc_d:
        set_label(ws_wacc, r, 1, lbl, bold=(r == 14), fill=(FILL_LTBLUE if r == 14 else None))
        ws_wacc.cell(r, 2, sym).alignment = AL_C
        if r == 13:
            set_formula(ws_wacc, r, 3, "=Scenarios!F16", fmt, link=True)
        elif r == 14:
            set_formula(ws_wacc, r, 3, "=C12*(1-C13)", fmt, bold=True, fill=FILL_LTBLUE, border=BDR_SUBTOTAL)
        else:
            set_input(ws_wacc, r, 3, val, fmt, note)
        ws_wacc.cell(r, 4, u).alignment = AL_C
        cn = ws_wacc.cell(r, 5, note)
        cn.font = F_NOTE
        cn.alignment = AL_L_W

    style_sec(ws_wacc, 17, 5, "3. GROSS CAPITALIZATION WEIGHTS (E + D + P, EXCLUDING NCI)")
    cap_rows = [
        (18, "Equity Market Capitalization (TSM Diluted Shares × NESN.SW)", "E", "=DCF!C13", FMT_INT, "CHF M", "Linked to DCF!C13 (NESN.SW CHF 87.34 × 2,575.20M TSM diluted shares)"),
        (19, "Total Gross Financial Debt (ST + LT, incl. IFRS 16 Leases)", "D", "=DCF!C14", FMT_INT, "CHF M", "Linked to DCF!C14 (H1 2026A BS: ST CHF 16,345M + LT CHF 46,500M)"),
        (20, "Preferred Stock", "P", "=DCF!C15", FMT_INT, "CHF M", "Linked to DCF!C15 (CHF 0M)"),
        (21, "Total Gross Capitalization (E + D + P)", "V", "=SUM(C18:C20)", FMT_INT, "CHF M", "Gross capitalization (NCI excluded from parent WACC; deducted in DCF bridge)"),
        (22, "Equity Weight (E / V)", "We", "=C18/C21", FMT_PCT2, "%", "Bounded 0%–100%"),
        (23, "Debt Weight (D / V)", "Wd", "=C19/C21", FMT_PCT2, "%", "Bounded 0%–100%"),
        (24, "Preferred Weight (P / V)", "Wp", "=C20/C21", FMT_PCT2, "%", "Bounded 0%–100%"),
        (25, "Capital Structure Weight Sum Check", "Sum", "=SUM(C22:C24)", FMT_PCT2, "%", "Must equal 100.00%"),
    ]
    for r, lbl, sym, fml, fmt, u, note in cap_rows:
        is_tot = r in (21, 25)
        is_lnk = r in (18, 19, 20)
        set_label(ws_wacc, r, 1, lbl, bold=is_tot, fill=(FILL_LTBLUE if is_tot else None))
        ws_wacc.cell(r, 2, sym).alignment = AL_C
        set_formula(ws_wacc, r, 3, fml, fmt, bold=is_tot, link=is_lnk, fill=(FILL_LTBLUE if is_tot else None), border=(BDR_SUBTOTAL if is_tot else None))
        ws_wacc.cell(r, 4, u).alignment = AL_C
        cn = ws_wacc.cell(r, 5, note)
        cn.font = F_NOTE
        cn.alignment = AL_L_W

    style_sec(ws_wacc, 27, 5, "4. WEIGHTED AVERAGE COST OF CAPITAL (OUTPUT)")
    set_label(ws_wacc, 28, 1, "Weighted Equity Component (We × Ke)")
    set_formula(ws_wacc, 28, 3, "=C22*C9", FMT_PCT2)
    set_label(ws_wacc, 29, 1, "Weighted Debt + Preferred Component (Wd × Kd(1-T) + Wp × Kp)")
    set_formula(ws_wacc, 29, 3, "=C23*C14+C24*C15", FMT_PCT2)
    set_label(ws_wacc, 30, 1, "Weighted Average Cost of Capital (WACC — CHF Nominal)", bold=True, fill=FILL_TOTAL)
    ws_wacc.cell(30, 2, "WACC").alignment = AL_C
    set_formula(ws_wacc, 30, 3, "=C28+C29", FMT_PCT2, bold=True, fill=FILL_TOTAL, border=BDR_TOTAL)
    ws_wacc.cell(30, 4, "%").alignment = AL_C
    ws_wacc.cell(30, 5, "Single canonical WACC cell referenced by DCF!C21 (CHF nominal; ~220-250 bps below USD WACC due to Swiss Rf = 0.58%)").font = F_NOTE

    add_defined_name(wb, "DCF_WACC", "WACC", "$C$30")
    add_defined_name(wb, "Val_RiskFreeRate", "WACC", "$C$6")

    # =========================================================================
    # TAB 7: DCF (STANDALONE OPERATING DCF + LIVE MTM L'ORÉAL STAKE + EOY DISCOUNTING + 5x5 GRIDS)
    # =========================================================================
    style_banner(
        ws_dcf, 9,
        "NESTLÉ S.A. (SIX: NESN.SW / OTC: NSRGF) — STANDALONE OPERATING DCF & L'ORÉAL MTM EQUITY BRIDGE",
        "CHF Millions | Strict No Double-Counting: UFCF Excludes L'Oréal/JV Income & Dividends; Live MTM L'Oréal Stake (20.2%) Added in Equity Bridge | End-of-Year (EOY) Discounting"
    )
    # Row 4: Active Scenario link (referencing single workbook Case selector on Scenarios!)
    set_label(ws_dcf, 4, 1, "Active Scenario (Linked to Scenarios!C4)", bold=True, fill=FILL_TOTAL)
    set_formula(ws_dcf, 4, 2, "=Scenarios!C4", "0", bold=True, link=True, fill=FILL_TOTAL, align=AL_C)
    set_formula(ws_dcf, 4, 3, '=CHOOSE(INT(B4),"Bear Case","Base Case","Bull Case")', "@", bold=True, fill=FILL_TOTAL, align=AL_C)
    ws_dcf.merge_cells("D4:I4")
    ws_dcf.cell(4, 4, "Market Close: 2026-11-27 | NESN.SW CHF 87.34 | NSRGF $104.00 | OR.PA €443.80 | USD/CHF 0.8345 | EUR/CHF 0.9155").font = F_NOTE

    # Section 1: Market, Diluted Share Count, Capital Structure & L'Oréal MTM Valuation (Rows 6..25)
    style_sec(ws_dcf, 6, 9, "1. MARKET DATA, DILUTED SHARES, CAPITAL STRUCTURE & L'ORÉAL (EPA: OR.PA) MARK-TO-MARKET")
    set_col_headers(ws_dcf, 7, ["Input / Bridge Component", "Units", "Value", "L'Oréal MTM & Non-Op Asset Build", "Units", "Value", "Key Parameters", "Units", "Value"])

    # Left Block (Cols A-C, Rows 8..22):
    set_label(ws_dcf, 8, 1, "Current Share Price (SIX: NESN.SW, 2026-11-27 Close)")
    ws_dcf.cell(8, 2, "CHF").alignment = AL_C
    set_input(ws_dcf, 8, 3, 87.34, FMT_CHF, "SIX: NESN.SW closing price 2026-11-27 (Yahoo Finance)")

    set_label(ws_dcf, 9, 1, "Companion US OTC Price (NSRGF, 1:1 Ordinary)")
    ws_dcf.cell(9, 2, "USD").alignment = AL_C
    set_input(ws_dcf, 9, 3, 104.00, FMT_USD, "OTC: NSRGF closing price 2026-11-27 (Yahoo Finance)")

    set_label(ws_dcf, 10, 1, "Basic Shares Outstanding (Dec 31, 2025 / H1 26)")
    ws_dcf.cell(10, 2, "M").alignment = AL_C
    set_input(ws_dcf, 10, 3, 2572.20, FMT_SHARES, "2,576.52M issued - 4.32M treasury shares (FY25 FS Note 17.4 / H1 26 Note 8.1)")

    set_label(ws_dcf, 11, 1, "Unvested RSUs / PSUs ($0 Strike — 100% Dilutive)")
    ws_dcf.cell(11, 2, "M").alignment = AL_C
    set_input(ws_dcf, 11, 3, 3.00, FMT_SHARES, "Dilutive share-based payment schemes per FY25 FS Note 15 (3M units)")

    set_label(ws_dcf, 12, 1, "Fully Diluted Shares Outstanding (TSM)", bold=True, fill=FILL_LTBLUE)
    ws_dcf.cell(12, 2, "M").alignment = AL_C
    set_formula(ws_dcf, 12, 3, "=C10+C11", FMT_SHARES, bold=True, fill=FILL_LTBLUE)

    set_label(ws_dcf, 13, 1, "Current Equity Market Capitalization", bold=True, fill=FILL_LTBLUE)
    ws_dcf.cell(13, 2, "CHF M").alignment = AL_C
    set_formula(ws_dcf, 13, 3, "=C8*C12", FMT_INT, bold=True, fill=FILL_LTBLUE)

    set_label(ws_dcf, 14, 1, "Total Gross Financial Debt (H1 2026A BS, incl. IFRS 16)")
    ws_dcf.cell(14, 2, "CHF M").alignment = AL_C
    set_formula(ws_dcf, 14, 3, "='Balance Sheet'!F46", FMT_INT, link=True)

    set_label(ws_dcf, 15, 1, "Preferred Stock (H1 2026A BS)")
    ws_dcf.cell(15, 2, "CHF M").alignment = AL_C
    set_input(ws_dcf, 15, 3, 0, FMT_INT, "H1 2026A Balance Sheet: CHF 0M Preferred Stock")

    set_label(ws_dcf, 16, 1, "Non-Controlling Interests (H1 2026A BS)")
    ws_dcf.cell(16, 2, "CHF M").alignment = AL_C
    set_formula(ws_dcf, 16, 3, "='Balance Sheet'!F40", FMT_INT, link=True)

    set_label(ws_dcf, 17, 1, "Cash & Short-Term Investments (H1 2026A BS)")
    ws_dcf.cell(17, 2, "CHF M").alignment = AL_C
    set_formula(ws_dcf, 17, 3, "='Balance Sheet'!F47", FMT_INT, link=True)

    set_label(ws_dcf, 18, 1, "Headline Consolidated Enterprise Value (Incl. L'Oréal)", bold=True)
    ws_dcf.cell(18, 2, "CHF M").alignment = AL_C
    set_formula(ws_dcf, 18, 3, "=C13+C14+C15+C16-C17", FMT_INT, bold=True)

    set_label(ws_dcf, 19, 1, "Less: Total Non-Op Equity Investments & Signed HFS", bold=True)
    ws_dcf.cell(19, 2, "CHF M").alignment = AL_C
    set_formula(ws_dcf, 19, 3, "=F16", FMT_INT, bold=True)

    set_label(ws_dcf, 20, 1, "Market-Implied Standalone Operating EV (Ex-L'Oréal)", bold=True, fill=FILL_TOTAL)
    ws_dcf.cell(20, 2, "CHF M").alignment = AL_C
    set_formula(ws_dcf, 20, 3, "=C18-C19", FMT_INT, bold=True, fill=FILL_TOTAL)

    set_label(ws_dcf, 21, 1, "Weighted Average Cost of Capital (WACC — CHF Nominal)", bold=True, fill=FILL_TOTAL)
    ws_dcf.cell(21, 2, "%").alignment = AL_C
    set_formula(ws_dcf, 21, 3, "=WACC!C30", FMT_PCT2, bold=True, link=True, fill=FILL_TOTAL)

    # Middle Block (Cols D-F, Rows 8..19): L'Oréal MTM & Non-Operating Assets Build
    set_label(ws_dcf, 8, 4, "L'Oréal Shares Owned by Nestlé (20.2% Stake)")
    ws_dcf.cell(8, 5, "M").alignment = AL_C
    set_input(ws_dcf, 8, 6, 107.621021, "#,##0.000", "Exact 107,621,021 shares per FY2025 FS Note 14.1 p.151")

    set_label(ws_dcf, 9, 4, "L'Oréal Share Price (EPA: OR.PA, 2026-11-27 Close)")
    ws_dcf.cell(9, 5, "EUR").alignment = AL_C
    set_input(ws_dcf, 9, 6, 443.80, FMT_EUR, "EPA: OR.PA closing price 2026-11-27 (Yahoo Finance)")

    set_label(ws_dcf, 10, 4, "EUR / CHF Spot Exchange Rate (2026-11-27)")
    ws_dcf.cell(10, 5, "CHF/€").alignment = AL_C
    set_input(ws_dcf, 10, 6, 0.9155, "0.0000", "EURCHF=X close 2026-11-27 (Yahoo Finance)")

    set_label(ws_dcf, 11, 4, "Gross Mark-to-Market Value of L'Oréal Stake", bold=True)
    ws_dcf.cell(11, 5, "CHF M").alignment = AL_C
    set_formula(ws_dcf, 11, 6, "=F8*F9*F10", FMT_INT, bold=True)

    set_label(ws_dcf, 12, 4, "Holding / Liquidity Discount (Active Case: 5% Base)")
    ws_dcf.cell(12, 5, "%").alignment = AL_C
    set_formula(ws_dcf, 12, 6, "=Scenarios!F19", FMT_PCT, link=True)

    set_label(ws_dcf, 13, 4, "Net Mark-to-Market Value of L'Oréal Stake", bold=True, fill=FILL_LTBLUE)
    ws_dcf.cell(13, 5, "CHF M").alignment = AL_C
    set_formula(ws_dcf, 13, 6, "=F11*(1-F12)", FMT_INT, bold=True, fill=FILL_LTBLUE)

    set_label(ws_dcf, 14, 4, "Other Associates & JVs (Froneri, CPW, IVC — Book Value)")
    ws_dcf.cell(14, 5, "CHF M").alignment = AL_C
    set_formula(ws_dcf, 14, 6, "='Balance Sheet'!F18-8963", FMT_INT, link=True)  # H1 26 Total Assoc (11,637) - L'Oréal Book (8,963) = 2,674

    set_label(ws_dcf, 15, 4, "Signed H1 2027 Divestiture Proceeds (Peranel + VMS)")
    ws_dcf.cell(15, 5, "CHF M").alignment = AL_C
    set_input(ws_dcf, 15, 6, 3600, FMT_INT, "Binding H1 2027 cash proceeds (Peranel CHF 2,800M + VMS CHF 800M) for businesses deconsolidated in FY27E-30E UFCF")

    set_label(ws_dcf, 16, 4, "Total Non-Operating Equity Investments & HFS Value", bold=True, fill=FILL_TOTAL)
    ws_dcf.cell(16, 5, "CHF M").alignment = AL_C
    set_formula(ws_dcf, 16, 6, "=F13+F14+F15", FMT_INT, bold=True, fill=FILL_TOTAL)

    set_label(ws_dcf, 17, 4, "Gross L'Oréal Stake per Nestlé Share (0% Discount)", italic=True)
    ws_dcf.cell(17, 5, "CHF/sh").alignment = AL_C
    set_formula(ws_dcf, 17, 6, "=F11/C12", FMT_CHF, italic=True)

    set_label(ws_dcf, 18, 4, "Net L'Oréal Stake per Nestlé Share (Active Discount)", italic=True)
    ws_dcf.cell(18, 5, "CHF/sh").alignment = AL_C
    set_formula(ws_dcf, 18, 6, "=F13/C12", FMT_CHF, italic=True)

    set_label(ws_dcf, 19, 4, "L'Oréal Gross MTM % of Nestlé Market Cap", italic=True)
    ws_dcf.cell(19, 5, "%").alignment = AL_C
    set_formula(ws_dcf, 19, 6, "=F11/C13", FMT_PCT, italic=True)

    # Right Block (Cols G-I, Rows 8..16): Key FX, Terminal & Metadata Anchors
    set_label(ws_dcf, 8, 7, "USD / CHF Spot FX Rate (2026-11-27)")
    ws_dcf.cell(8, 8, "CHF/$").alignment = AL_C
    set_input(ws_dcf, 8, 9, 0.8345, "0.0000", "CHF=X close 2026-11-27 (Yahoo Finance)")

    set_label(ws_dcf, 9, 7, "ADR / OTC Share Ratio (NSRGF = 1:1)")
    ws_dcf.cell(9, 8, "ratio").alignment = AL_C
    set_input(ws_dcf, 9, 9, 1.00, FMT_DEC2, "1 NSRGF ordinary share = 1 SIX: NESN.SW registered share")

    set_label(ws_dcf, 10, 7, "As-Of Valuation Date")
    ws_dcf.cell(10, 8, "Date").alignment = AL_C
    set_input(ws_dcf, 10, 9, "2026-11-27", "@", "Market Close Date for NESN.SW, NSRGF, OR.PA and FX")

    set_label(ws_dcf, 11, 7, "Terminal Growth Rate (g — Active Case)", bold=True, fill=FILL_LTBLUE)
    ws_dcf.cell(11, 8, "%").alignment = AL_C
    set_formula(ws_dcf, 11, 9, "=Scenarios!F17", FMT_PCT2, bold=True, link=True, fill=FILL_LTBLUE)

    set_label(ws_dcf, 12, 7, "Terminal Exit Multiple (EV/EBITDA — Active)", bold=True, fill=FILL_LTBLUE)
    ws_dcf.cell(12, 8, "x").alignment = AL_C
    set_formula(ws_dcf, 12, 9, "=Scenarios!F18", FMT_MULT, bold=True, link=True, fill=FILL_LTBLUE)

    set_label(ws_dcf, 13, 7, "Discounting Convention")
    ws_dcf.cell(13, 8, "Mode").alignment = AL_C
    ws_dcf.cell(13, 9, "EOY (1..5)").alignment = AL_C
    ws_dcf.cell(13, 9).font = F_FORM_B

    set_label(ws_dcf, 14, 7, "L'Oréal Carrying Value on BS (FY25 Note 14.1)")
    ws_dcf.cell(14, 8, "CHF M").alignment = AL_C
    set_input(ws_dcf, 14, 9, 8963, FMT_INT, "FY2025 FS Note 14 p.150: L'Oréal book carrying amount CHF 8,963M")

    set_label(ws_dcf, 15, 7, "Unrecognized L'Oréal Embedded Gain (MTM − Book)")
    ws_dcf.cell(15, 8, "CHF M").alignment = AL_C
    set_formula(ws_dcf, 15, 9, "=F11-I14", FMT_INT, italic=True)

    # Schema-locked Defined Names for market & bridge verification
    add_defined_name(wb, "Val_CurrentPrice", "DCF", "$C$8")
    add_defined_name(wb, "Val_DilutedShares", "DCF", "$C$12")
    add_defined_name(wb, "Val_MarketCap", "DCF", "$C$13")
    add_defined_name(wb, "Val_GrossDebt", "DCF", "$C$14")
    add_defined_name(wb, "Val_Preferred", "DCF", "$C$15")
    add_defined_name(wb, "Val_NCI", "DCF", "$C$16")
    add_defined_name(wb, "Val_CashAndSTInv", "DCF", "$C$17")
    add_defined_name(wb, "Val_CurrentEV", "DCF", "$C$18")
    add_defined_name(wb, "Val_FXRate", "DCF", "$I$8")
    add_defined_name(wb, "Val_ADR_Ratio", "DCF", "$I$9")
    add_defined_name(wb, "Val_AsOfDate", "DCF", "$I$10")
    add_defined_name(wb, "TerminalGrowth", "DCF", "$I$11")

    # --- SECTION 2: 5-YEAR STANDALONE OPERATING UNLEVERED FREE CASH FLOW (ROWS 23..39) ---
    style_sec(ws_dcf, 23, 9, "2. STANDALONE OPERATING UNLEVERED FREE CASH FLOW (EX-L'ORÉAL & EX-JV DIVIDENDS, SBC EXPENSED)")
    set_col_headers(ws_dcf, 24, ["UFCF Line Item (CHF M)", "FY2025A", "FY2026E", "FY2027E", "FY2028E", "FY2029E", "FY2030E", "5Y CAGR/Sum", "Notes / Linkage"])

    # Columns in DCF UFCF table: B=FY25A (IS col E), C=FY26E (G), D=FY27E (H), E=FY28E (I), F=FY29E (J), G=FY30E (K)
    dcf_col_map = {2: "E", 3: "G", 4: "H", 5: "I", 6: "J", 7: "K"}
    ufcf_rows = [
        (25, "Total Group Sales (IFRS)", "='Income Statement'!{src}6", FMT_INT, True, True),
        (26, "Operating Profit (IFRS EBIT — Excl. L'Oréal & JVs)", "='Income Statement'!{src}21", FMT_INT, True, True),
        (27, "IFRS EBIT Margin (%)", "={cl}26/{cl}25", FMT_PCT, False, False),
        (28, "Plus: Non-Cash Write-Down / Russia CTA Add-Back (FY26E Only)", "='Cash Flow Statement'!{src}9", FMT_INT, False, True),
        (29, "Adjusted Cash-Basis Operating EBIT (Excl. Non-Cash Write-Downs)", "={cl}26+{cl}28", FMT_INT, True, False),
        (30, "Less: Cash Operating Taxes (Underlying Effective Tax Rate)", "=-MAX(0,{cl}29*Scenarios!$F$16)", FMT_INT, False, False),
        (31, "Net Operating Profit After Tax (NOPAT — SBC Expensed)", "={cl}29+{cl}30", FMT_INT, True, False),
        (32, "Plus: Depreciation & Amortization", "='Income Statement'!{src}40", FMT_INT, False, True),
        (33, "Less: Total Capital Expenditures (PP&E + Intangibles)", "='Cash Flow Statement'!{src}15+'Cash Flow Statement'!{src}16", FMT_INT, False, True),
        (34, "Plus / (Less): Change in Net Working Capital (Source / Use)", "='Cash Flow Statement'!{src}12", FMT_INT, False, True),
        (35, "Standalone Operating Unlevered Free Cash Flow (UFCF)", "={cl}31+{cl}32+{cl}33+{cl}34", FMT_INT, True, False),
        (36, "UFCF Margin (% of Sales)", "={cl}35/{cl}25", FMT_PCT, False, False),
        (37, "Memo: IFRS Operating EBITDA (Excl. Associates)", "='Income Statement'!{src}41", FMT_INT, False, True),
        (38, "Discount Period (End-of-Year Convention, Years)", None, FMT_DEC1, False, False),
        (39, "Discount Factor (= 1 / (1 + WACC)^Period)", "=1/(1+$C$21)^{cl}38", "0.0000", False, False),
        (40, "Present Value of Explicit UFCF (CHF M)", "={cl}35*{cl}39", FMT_INT, True, False),
    ]
    ufcf_notes = {
        25: "Linked live to Income Statement (includes NW&PB/VMS/Russia exits)",
        26: "Audited IFRS EBIT; SBC kept expensed; L'Oréal/JVs excluded",
        27: "Rebounds from FY26E one-offs to 17.6% by FY30E",
        28: "Adds back non-cash VMS write-down & Russia CTA/PP&E in FY26E (0 in FY27-30E)",
        29: "Clean operating EBIT before financing & associates",
        30: "Active Case underlying tax rate (22.3% Base)",
        31: "Unlevered operating earnings after tax",
        32: "Linked live to Income Statement D&A",
        33: "PP&E CapEx + Intangible CapEx (4.7% + 0.42% Base)",
        34: "Linked live to Cash Flow Statement ΔNWC",
        35: "Pure operating cash flow available to all capital providers",
        36: "Cash conversion expands to ~12.4% by FY30E",
        37: "Used for Exit Multiple Terminal Value cross-check",
        38: "Strict EOY discounting (1.0, 2.0, 3.0, 4.0, 5.0)",
        39: "Discounted at WACC!C30 (5.04% CHF nominal)",
        40: "PV of 5-year explicit cash flows",
    }

    for r, lbl, ftmpl, fmt, b, lnk in ufcf_rows:
        set_label(ws_dcf, r, 1, lbl, bold=b, fill=(FILL_TOTAL if r in (35, 40) else (FILL_LTBLUE if r in (25, 31) else None)))
        for dcol, src_cl in dcf_col_map.items():
            cl = get_column_letter(dcol)
            if r == 38:
                if dcol == 2:
                    ws_dcf.cell(r, dcol, None)
                else:
                    set_input(ws_dcf, r, dcol, float(dcol - 2), FMT_DEC1, "End-of-Year (EOY) discount period", fill=FILL_INPUT)
            elif r in (39, 40) and dcol == 2:
                ws_dcf.cell(r, dcol, None)
            elif r == 28 and dcol >= 4:
                # Explicitly 0 in FY27E-FY30E (linked to CF!9 which is 0)
                set_formula(ws_dcf, r, dcol, ftmpl.format(src=src_cl, cl=cl), fmt, bold=b, link=lnk)
            else:
                set_formula(ws_dcf, r, dcol, ftmpl.format(src=src_cl, cl=cl), fmt, bold=b, link=lnk,
                            fill=(FILL_TOTAL if r in (35, 40) else (FILL_LTBLUE if r in (25, 31) else None)),
                            border=(BDR_SUBTOTAL if r in (31, 35, 40) else None))
        # Col H (col 8): 5Y CAGR or Sum
        if r in (25, 26, 29, 31, 35, 37):
            set_formula(ws_dcf, r, 8, f"=IF(B{r}>0,(G{r}/B{r})^(1/5)-1,0)", FMT_PCT, italic=True)
        elif r == 40:
            set_formula(ws_dcf, r, 8, "=SUM(C40:G40)", FMT_INT, bold=True, fill=FILL_TOTAL)
        ws_dcf.cell(r, 9, ufcf_notes[r]).font = F_NOTE

    # --- SECTION 3: TERMINAL VALUE & ENTERPRISE-TO-EQUITY BRIDGE (ROWS 42..61) ---
    style_sec(ws_dcf, 42, 9, "3. TERMINAL VALUE, ENTERPRISE-TO-EQUITY BRIDGE & IMPLIED SHARE PRICE (PERPETUITY VS. EXIT MULTIPLE)")
    set_col_headers(ws_dcf, 43, ["Valuation Bridge Component (CHF M, except /share)", "Units", "Perpetuity Growth", "Exit Multiple", "Notes / Cross-Check"])
    ws_dcf.merge_cells("E43:I43")

    bridge_defs = [
        (44, "PV of Explicit 5-Year Operating UFCF (FY26E–FY30E)", "CHF M", "=SUM(C40:G40)", "=SUM(C40:G40)", FMT_INT, False, "EOY discounted explicit cash flows"),
        (45, "Terminal Year Metric (FY30E UFCF / FY30E IFRS EBITDA)", "CHF M", "=G35", "=G37", FMT_INT, False, "Perpetuity uses FY30E UFCF; Exit uses FY30E IFRS EBITDA"),
        (46, "Terminal Parameter (Perpetuity g / Exit EV/EBITDA)", "% / x", "=I11", "=I12", None, False, "Active Case: 1.50% CHF nominal g / 13.5x Exit EBITDA"),
        (47, "Undiscounted Terminal Value (EOY Year 5)", "CHF M", "=C45*(1+C46)/($C$21-C46)", "=D45*D46", FMT_INT, False, "Gordon Growth: UFCF5*(1+g)/(WACC-g) | Exit: EBITDA5*Mult"),
        (48, "Terminal Value Discount Factor (EOY Year 5 = 1/(1+WACC)^5)", "factor", "=1/(1+$C$21)^$G$38", "=1/(1+$C$21)^$G$38", "0.0000", False, "Strict EOY Year 5 discounting (t = 5.0) for BOTH methods"),
        (49, "Present Value of Terminal Value (PV of TV)", "CHF M", "=C47*C48", "=D47*D48", FMT_INT, True, "TV discounted to present value"),
        (50, "Implied Standalone Operating Enterprise Value", "CHF M", "=C44+C49", "=D44+D49", FMT_INT, True, "PV(Explicit UFCF) + PV(TV) — Operating Business Only"),
        (51, "Terminal Value as % of Operating Enterprise Value (Diagnostic)", "%", "=C49/C50", "=D49/D50", FMT_PCT, False, "Mature-company diagnostic benchmark (50%-70%); disclosed transparently"),
        (52, "Less: Total Gross Financial Debt (H1 2026A BS)", "CHF M", "=-C14", "=-C14", FMT_INT, False, "ST CHF 16,345M + LT CHF 46,500M (incl. IFRS 16 leases)"),
        (53, "Less: Preferred Stock & Non-Controlling Interests", "CHF M", "=-(C15+C16)", "=-(C15+C16)", FMT_INT, False, "Preferred CHF 0M + NCI CHF 274M"),
        (54, "Plus: Cash & Short-Term Investments (H1 2026A BS)", "CHF M", "=C17", "=C17", FMT_INT, False, "Cash CHF 3,551M + ST Investments CHF 2,583M"),
        (55, "Plus: Net MTM L'Oréal Stake (107.62M sh × €443.80 × 0.9155 × (1-Disc))", "CHF M", "=F13", "=F13", FMT_INT, True, "Live MTM L'Oréal stake net of 5% Base holding/liquidity discount"),
        (56, "Plus: Other Associates & JVs (Book) + Signed H1 27 Divestiture Proceeds", "CHF M", "=F14+F15", "=F14+F15", FMT_INT, False, "Froneri/CPW/IVC book (CHF 2,674M) + Peranel/VMS cash (CHF 3,600M)"),
        (57, "Implied Total Equity Value (Attributable to Nestlé S.A.)", "CHF M", "=C50+SUM(C52:C56)", "=D50+SUM(D52:D56)", FMT_INT, True, "Operating EV - Debt - NCI + Cash + Net L'Oréal + JVs/HFS"),
        (58, "Fully Diluted Shares Outstanding (TSM)", "M", "=C12", "=C12", FMT_SHARES, False, "2,572.20M Basic + 3.00M Unvested RSUs/PSUs"),
        (59, "Implied Share Price — Primary (SIX: NESN.SW, CHF)", "CHF/sh", "=C57/C58", "=D57/D58", FMT_CHF, True, "Core DCF intrinsic value per share in CHF"),
        (60, "Implied Share Price — USD Equivalent (OTC: NSRGF @ 0.8345)", "USD/sh", "=C59/$I$8", "=D59/$I$8", FMT_USD, True, "USD equivalent target at 2026-11-27 spot USD/CHF 0.8345"),
        (61, "Implied Upside / (Downside) vs. Current NESN.SW (CHF 87.34)", "%", "=C59/$C$8-1", "=D59/$C$8-1", "+0.0%;-0.0%", True, "Expected 12M price return vs CHF 87.34 close"),
        (62, "Implied Exit Multiple (Perpetuity TV / FY30E IFRS EBITDA)", "x", "=C47/G37", "=D46", FMT_MULT, False, "Cross-check implied exit multiple vs global staples comps"),
    ]
    for r, lbl, u, fc, fd, fmt, b, note in bridge_defs:
        fill = FILL_TOTAL if r in (50, 57, 59) else (FILL_LTBLUE if r in (49, 55, 60, 61) else None)
        bdr = BDR_TOTAL if r in (59,) else (BDR_SUBTOTAL if r in (49, 50, 57) else None)
        set_label(ws_dcf, r, 1, lbl, bold=b, fill=fill)
        ws_dcf.cell(r, 2, u).alignment = AL_C
        fmt_c = FMT_PCT2 if r == 46 else fmt
        fmt_d = FMT_MULT if r == 46 else fmt
        set_formula(ws_dcf, r, 3, fc, fmt_c, bold=b, fill=fill, border=bdr)
        set_formula(ws_dcf, r, 4, fd, fmt_d, bold=b, fill=fill, border=bdr)
        ws_dcf.merge_cells(start_row=r, start_column=5, end_row=r, end_column=9)
        cn = ws_dcf.cell(r, 5, note)
        cn.font = F_NOTE
        cn.alignment = AL_L

    # Named Ranges required by validate_dcf.py
    add_defined_name(wb, "PV_TerminalValue", "DCF", "$C$49")
    add_defined_name(wb, "EnterpriseValue", "DCF", "$C$50")

    # --- SECTION 4: LIVE-FORMULA 5×5 SENSITIVITY TABLES (ZERO WHAT-IF DATA TABLES) ---
    style_sec(ws_dcf, 64, 9, "4. LIVE-FORMULA 5×5 SENSITIVITY ANALYSIS — PERPETUITY DCF (WACC × TERMINAL GROWTH g, CHF/SHARE)")
    ws_dcf.cell(65, 2, "WACC \\ Terminal g").font = F_HDR
    ws_dcf.cell(65, 2).fill = FILL_LTBLUE
    ws_dcf.cell(65, 2).alignment = AL_C

    # Centered 5x5 axes around live WACC ($C$21, ±50bps / ±100bps) and live Terminal g ($I$11, ±50bps / ±100bps)
    g_offsets = [-0.010, -0.005, 0.000, 0.005, 0.010]
    w_offsets = [-0.010, -0.005, 0.000, 0.005, 0.010]
    for j, go in enumerate(g_offsets):
        col = 3 + j  # C..G
        fml = f"=$I$11+{go:.4f}" if go >= 0 else f"=$I$11{go:.4f}"
        set_formula(ws_dcf, 65, col, fml, FMT_PCT2, bold=True, fill=FILL_LTBLUE, border=BDR_HDR, align=AL_C)

    for i, wo in enumerate(w_offsets):
        row = 66 + i  # 66..70
        fml_w = f"=$C$21+{wo:.4f}" if wo >= 0 else f"=$C$21{wo:.4f}"
        set_formula(ws_dcf, row, 2, fml_w, FMT_PCT2, bold=True, fill=FILL_LTBLUE, border=BDR_HDR, align=AL_C)
        for j in range(5):
            col = 3 + j
            col_l = get_column_letter(col)
            # Full horizon-independent SUMPRODUCT DCF recalculation (EOY periods $C$38:$G$38, UFCFs $C$35:$G$35, Non-Op + Net Debt bridge = SUM($C$52:$C$56))
            sens_f = (
                f'=IF($B{row}<={col_l}$65,"NM",'
                f'(SUMPRODUCT($C$35:$G$35,1/(1+$B{row})^$C$38:$G$38)'
                f'+($G$35*(1+{col_l}$65)/($B{row}-{col_l}$65))/(1+$B{row})^$G$38'
                f'+SUM($C$52:$C$56))/$C$58)'
            )
            is_center = (i == 2 and j == 2)
            set_formula(ws_dcf, row, col, sens_f, FMT_CHF, bold=is_center, fill=(FILL_TOTAL if is_center else None), border=BDR_THIN, align=AL_R)

    ws_dcf.cell(66, 8, "Center cell E68 = DCF!C59 exactly").font = F_NOTE
    set_label(ws_dcf, 67, 8, "Center Cell Tie Check (=E68-C59)", italic=True)
    set_formula(ws_dcf, 67, 9, "=E68-C59", FMT_DEC2, bold=True, fill=FILL_LTBLUE)

    # Secondary 5x5 Sensitivity Table: WACC × Exit EV/EBITDA Multiple (Rows 72..78)
    style_sec(ws_dcf, 72, 9, "5. LIVE-FORMULA 5×5 SENSITIVITY ANALYSIS — EXIT MULTIPLE DCF (WACC × FY30E EV/EBITDA, CHF/SHARE)")
    ws_dcf.cell(73, 2, "WACC \\ Exit Mult").font = F_HDR
    ws_dcf.cell(73, 2).fill = FILL_LTBLUE
    ws_dcf.cell(73, 2).alignment = AL_C
    m_offsets = [-2.0, -1.0, 0.0, 1.0, 2.0]
    for j, mo in enumerate(m_offsets):
        col = 3 + j
        fml = f"=$I$12+{mo:.1f}" if mo >= 0 else f"=$I$12{mo:.1f}"
        set_formula(ws_dcf, 73, col, fml, FMT_MULT, bold=True, fill=FILL_LTBLUE, border=BDR_HDR, align=AL_C)
    for i, wo in enumerate(w_offsets):
        row = 74 + i
        fml_w = f"=$C$21+{wo:.4f}" if wo >= 0 else f"=$C$21{wo:.4f}"
        set_formula(ws_dcf, row, 2, fml_w, FMT_PCT2, bold=True, fill=FILL_LTBLUE, border=BDR_HDR, align=AL_C)
        for j in range(5):
            col = 3 + j
            col_l = get_column_letter(col)
            sens_m = (
                f'=(SUMPRODUCT($C$35:$G$35,1/(1+$B{row})^$C$38:$G$38)'
                f'+($G$37*{col_l}$73)/(1+$B{row})^$G$38'
                f'+SUM($D$52:$D$56))/$D$58'
            )
            is_center = (i == 2 and j == 2)
            set_formula(ws_dcf, row, col, sens_m, FMT_CHF, bold=is_center, fill=(FILL_TOTAL if is_center else None), border=BDR_THIN, align=AL_R)

    # L'Oréal Holding Discount Sensitivity Memo (Rows 80..84)
    style_sec(ws_dcf, 80, 9, "6. L'ORÉAL (20.2% STAKE) HOLDING / LIQUIDITY DISCOUNT SENSITIVITY (IMPACT ON BASE DCF VALUE)")
    set_col_headers(ws_dcf, 81, ["Discount Scenario", "Discount %", "Net L'Oréal (CHF M)", "Per Nestlé Share (CHF)", "Perpetuity DCF (CHF)", "Exit Mult DCF (CHF)", "Notes", "", ""])
    ws_dcf.merge_cells("G81:I81")
    for idx, (dlbl, disc, dnote) in enumerate([
        ("0% Discount (Full MTM — Swiss Participation Exemption)", 0.00, "Zero Swiss capital gains tax on >=10% holding; off-market L'Oréal buyback precedent (2021)"),
        ("5% Discount (Base Case — Block Liquidity Friction)", 0.05, "Conservative institutional base case reflecting block monetization friction"),
        ("10% Discount (Conservative Conglomerate / Tax Buffer)", 0.10, "Stress test assuming accelerated public block discount / residual withholding friction"),
    ]):
        rr = 82 + idx
        is_b = (idx == 1)
        set_label(ws_dcf, rr, 1, dlbl, bold=is_b, fill=(FILL_LTBLUE if is_b else None))
        set_input(ws_dcf, rr, 2, disc, FMT_PCT, dnote)
        set_formula(ws_dcf, rr, 3, f"=$F$11*(1-B{rr})", FMT_INT, bold=is_b, fill=(FILL_LTBLUE if is_b else None))
        set_formula(ws_dcf, rr, 4, f"=C{rr}/$C$12", FMT_CHF, bold=is_b, fill=(FILL_LTBLUE if is_b else None))
        set_formula(ws_dcf, rr, 5, f"=$C$59+(C{rr}-$F$13)/$C$58", FMT_CHF, bold=is_b, fill=(FILL_LTBLUE if is_b else None))
        set_formula(ws_dcf, rr, 6, f"=$D$59+(C{rr}-$F$13)/$D$58", FMT_CHF, bold=is_b, fill=(FILL_LTBLUE if is_b else None))
        ws_dcf.merge_cells(start_row=rr, start_column=7, end_row=rr, end_column=9)
        ws_dcf.cell(rr, 7, dnote).font = F_NOTE

    # =========================================================================
    # TAB 8: COMPARABLE COMPANIES (9 GLOBAL CONSUMER STAPLES PEERS)
    # =========================================================================
    style_banner(
        ws_comps, 12,
        "NESTLÉ S.A. (SIX: NESN.SW / OTC: NSRGF) — GLOBAL CONSUMER STAPLES COMPARABLE COMPANY ANALYSIS",
        "Market Data as of 2026-11-27/30 (Yahoo Finance) | All Monetary Values Normalized to USD Millions (except ratios/multiples) | FX: USD/CHF = 0.8345, EUR/USD = 1.0971"
    )
    style_sec(ws_comps, 4, 12, "1. PEER GROUP OPERATING METRICS & TRADING VALUATION MULTIPLES (9 GLOBAL STAPLES PEERS)")
    set_col_headers(ws_comps, 5, [
        "Company", "Ticker", "Market Cap ($M)", "Gross Debt ($M)", "Cash & STI ($M)", "Enterprise Value ($M)",
        "LTM Revenue ($M)", "LTM EBITDA ($M)", "EBITDA Margin", "LTM Rev Growth", "EV / EBITDA (LTM)", "Forward P/E (NTM)"
    ])

    # Verified live yfinance data (2026-11-27/30); BN.PA converted from EUR to USD at EUR/USD = 1.0971 (= 0.9155 / 0.8345)
    eur_usd = 0.9155 / 0.8345  # 1.09706
    peers = [
        # (name, ticker, mcap_usd_m, debt_usd_m, cash_usd_m, rev_usd_m, ebitda_usd_m, rev_g, fwd_pe, src)
        ("Unilever PLC", "UL", 140163, 32110, 5943, 50620, 10876, 0.005, 16.8, "Yahoo Finance 2026-11-30"),
        ("Mondelēz International", "MDLZ", 84406, 22334, 1628, 39898, 7204, 0.023, 19.8, "Yahoo Finance 2026-11-30"),
        ("PepsiCo, Inc.", "PEP", 193203, 51881, 11163, 98241, 19171, 0.056, 16.5, "Yahoo Finance 2026-11-30"),
        ("The Coca-Cola Company", "KO", 414381, 42478, 16595, 51054, 17444, 0.074, 27.3, "Yahoo Finance 2026-11-30"),
        ("Danone S.A.", "BN.PA", round(43876 * eur_usd), round(17427 * eur_usd), round(8339 * eur_usd), round(27482 * eur_usd), round(4511 * eur_usd), 0.014, 16.2, "Yahoo Finance 2026-11-30 (EUR->USD @ 1.0971)"),
        ("Procter & Gamble Co.", "PG", 400235, 38925, 15365, 87922, 25088, 0.040, 23.3, "Yahoo Finance 2026-11-30"),
        ("The Hershey Company", "HSY", 35664, 5430, 677, 12258, 3136, 0.030, 18.8, "Yahoo Finance 2026-11-30"),
        ("The Kraft Heinz Company", "KHC", 30271, 18003, 1904, 24778, 5400, -0.020, 12.5, "Yahoo Finance 2026-11-30"),
        ("General Mills, Inc.", "GIS", 18348, 13616, 433, 18297, 3415, -0.028, 10.9, "Yahoo Finance 2026-11-30"),
    ]

    for idx, (nm, tk, mc, dt, cs, rv, eb, rg, fpe, src) in enumerate(peers):
        r = 6 + idx  # Rows 6..14
        set_label(ws_comps, r, 1, nm)
        ws_comps.cell(r, 2, tk).alignment = AL_C
        set_input(ws_comps, r, 3, mc, FMT_INT, src)
        set_input(ws_comps, r, 4, dt, FMT_INT, src)
        set_input(ws_comps, r, 5, cs, FMT_INT, src)
        set_formula(ws_comps, r, 6, f"=C{r}+D{r}-E{r}", FMT_INT)
        set_input(ws_comps, r, 7, rv, FMT_INT, src)
        set_input(ws_comps, r, 8, eb, FMT_INT, src)
        set_formula(ws_comps, r, 9, f'=IF(G{r}<=0,"NM",H{r}/G{r})', FMT_PCT)
        set_input(ws_comps, r, 10, rg, FMT_PCT, src)
        set_formula(ws_comps, r, 11, f'=IF(H{r}<=0,"NM",IFERROR(F{r}/H{r},"NM"))', FMT_MULT)
        set_input(ws_comps, r, 12, fpe, FMT_MULT, src)

    # Mandatory blank row 15, then Max / 75th / Median / 25th / Min (Rows 16..20)
    stat_defs = [
        (16, "Maximum", "MAX"),
        (17, "75th Percentile", "Q3"),
        (18, "Median", "MEDIAN"),
        (19, "25th Percentile", "Q1"),
        (20, "Minimum", "MIN"),
    ]
    for r, slbl, fn in stat_defs:
        is_med = (fn == "MEDIAN")
        fill = FILL_TOTAL if is_med else FILL_INPUT
        set_label(ws_comps, r, 1, slbl, bold=is_med, fill=fill)
        for col in [9, 10, 11, 12]:
            cl = get_column_letter(col)
            rng = f"{cl}6:{cl}14"
            if fn == "Q3":
                fml = f"=QUARTILE({rng},3)"
            elif fn == "Q1":
                fml = f"=QUARTILE({rng},1)"
            else:
                fml = f"={fn}({rng})"
            fmt = FMT_PCT if col in (9, 10) else FMT_MULT
            set_formula(ws_comps, r, col, fml, fmt, bold=is_med, fill=fill, border=(BDR_SUBTOTAL if is_med else None))

    # Target Company Comparison Rows (Rows 22..24): Headline Consolidated vs. Standalone Operating (Ex-L'Oréal!)
    style_sec(ws_comps, 22, 12, "2. TARGET BENCHMARKING — NESTLÉ S.A. HEADLINE VS. STANDALONE OPERATING (EX-L'ORÉAL & NON-OP ASSETS)")
    set_label(ws_comps, 23, 1, "Nestlé S.A. — Headline Consolidated (Incl. L'Oréal in Mkt Cap)", bold=True, fill=FILL_LTBLUE)
    ws_comps.cell(23, 2, "NESN.SW").alignment = AL_C
    set_formula(ws_comps, 23, 3, "=DCF!C13/DCF!I8", FMT_INT, link=True, fill=FILL_LTBLUE)
    set_formula(ws_comps, 23, 4, "=DCF!C14/DCF!I8", FMT_INT, link=True, fill=FILL_LTBLUE)
    set_formula(ws_comps, 23, 5, "=DCF!C17/DCF!I8", FMT_INT, link=True, fill=FILL_LTBLUE)
    set_formula(ws_comps, 23, 6, "=DCF!C18/DCF!I8", FMT_INT, bold=True, link=True, fill=FILL_LTBLUE)
    set_formula(ws_comps, 23, 7, "='Income Statement'!F6/DCF!I8", FMT_INT, link=True, fill=FILL_LTBLUE)
    set_formula(ws_comps, 23, 8, "='Income Statement'!F43/DCF!I8", FMT_INT, link=True, fill=FILL_LTBLUE)
    set_formula(ws_comps, 23, 9, "=H23/G23", FMT_PCT, fill=FILL_LTBLUE)
    set_formula(ws_comps, 23, 10, "='Income Statement'!G7", FMT_PCT, link=True, fill=FILL_LTBLUE)
    set_formula(ws_comps, 23, 11, "=F23/H23", FMT_MULT, bold=True, fill=FILL_LTBLUE)
    set_formula(ws_comps, 23, 12, "=DCF!C8/'Income Statement'!H47", FMT_MULT, bold=True, link=True, fill=FILL_LTBLUE)

    set_label(ws_comps, 24, 1, "Nestlé S.A. — Standalone Operating (Ex-L'Oréal MTM & Non-Op)", bold=True, fill=FILL_TOTAL)
    ws_comps.cell(24, 2, "OpCo").alignment = AL_C
    set_formula(ws_comps, 24, 3, "=(DCF!C13-DCF!F16)/DCF!I8", FMT_INT, link=True, fill=FILL_TOTAL)
    set_formula(ws_comps, 24, 4, "=DCF!C14/DCF!I8", FMT_INT, link=True, fill=FILL_TOTAL)
    set_formula(ws_comps, 24, 5, "=DCF!C17/DCF!I8", FMT_INT, link=True, fill=FILL_TOTAL)
    set_formula(ws_comps, 24, 6, "=DCF!C20/DCF!I8", FMT_INT, bold=True, link=True, fill=FILL_TOTAL)
    set_formula(ws_comps, 24, 7, "='Income Statement'!F6/DCF!I8", FMT_INT, link=True, fill=FILL_TOTAL)
    set_formula(ws_comps, 24, 8, "='Income Statement'!F43/DCF!I8", FMT_INT, link=True, fill=FILL_TOTAL)
    set_formula(ws_comps, 24, 9, "=H24/G24", FMT_PCT, fill=FILL_TOTAL)
    set_formula(ws_comps, 24, 10, "='Income Statement'!G7", FMT_PCT, link=True, fill=FILL_TOTAL)
    set_formula(ws_comps, 24, 11, "=F24/H24", FMT_MULT, bold=True, fill=FILL_TOTAL)
    set_formula(ws_comps, 24, 12, "=(DCF!C8-DCF!F16/DCF!C12)/('Income Statement'!H47-'Income Statement'!H28/DCF!C12)", FMT_MULT, bold=True, link=True, fill=FILL_TOTAL)

    # Section 3: Implied Valuation from Trading Comps (Rows 26..33)
    style_sec(ws_comps, 26, 12, "3. TRADING COMPS IMPLIED EQUITY VALUE (APPLIED TO NESTLÉ FY27E OPERATING EBITDA + L'ORÉAL MTM BRIDGE)")
    set_col_headers(ws_comps, 27, ["Comps Valuation Basis", "Low (25th / -1x)", "Base (Peer Median)", "High (75th / +1x)", "Target FY27E Metric (CHF M)", "Implied Low (CHF/sh)", "Implied Base (CHF/sh)", "Implied High (CHF/sh)", "Notes", "", "", ""])
    ws_comps.merge_cells("I27:L27")

    # Row 28: Operating EV / FY27E Adjusted Operating EBITDA (25th = K19, Median = K18, 75th = K17; + Net L'Oréal & Non-Op Bridge!)
    set_label(ws_comps, 28, 1, "Operating EV / FY27E Adj. Operating EBITDA (Ex-L'Oréal)")
    set_formula(ws_comps, 28, 2, "=K19", FMT_MULT)
    set_formula(ws_comps, 28, 3, "=K18", FMT_MULT, bold=True)
    set_formula(ws_comps, 28, 4, "=K17", FMT_MULT)
    set_formula(ws_comps, 28, 5, "='Income Statement'!H43", FMT_INT, link=True)
    set_formula(ws_comps, 28, 6, "=(B28*E28+SUM(DCF!$C$52:$C$56))/DCF!$C$58", FMT_CHF)
    set_formula(ws_comps, 28, 7, "=(C28*E28+SUM(DCF!$C$52:$C$56))/DCF!$C$58", FMT_CHF, bold=True, fill=FILL_LTBLUE)
    set_formula(ws_comps, 28, 8, "=(D28*E28+SUM(DCF!$C$52:$C$56))/DCF!$C$58", FMT_CHF)
    ws_comps.merge_cells("I28:L28")
    ws_comps.cell(28, 9, "Applies peer LTM EV/EBITDA quartiles (25th/Med/75th) to clean post-Peranel FY27E Adj. EBITDA + L'Oréal/HFS bridge").font = F_NOTE

    # Row 29: Forward P/E on FY27E Underlying EPS (Consolidated, incl. L'Oréal equity income)
    set_label(ws_comps, 29, 1, "Consolidated Forward P/E (FY27E Underlying EPS)")
    set_formula(ws_comps, 29, 2, "=L19", FMT_MULT)
    set_formula(ws_comps, 29, 3, "=L18", FMT_MULT, bold=True)
    set_formula(ws_comps, 29, 4, "=L17", FMT_MULT)
    set_formula(ws_comps, 29, 5, "='Income Statement'!H47", FMT_DEC2, link=True)
    set_formula(ws_comps, 29, 6, "=B29*E29", FMT_CHF)
    set_formula(ws_comps, 29, 7, "=C29*E29", FMT_CHF, bold=True, fill=FILL_LTBLUE)
    set_formula(ws_comps, 29, 8, "=D29*E29", FMT_CHF)
    ws_comps.merge_cells("I29:L29")
    ws_comps.cell(29, 9, "Applies peer Forward P/E quartiles (25th/Med/75th) to FY27E Non-GAAP Underlying EPS").font = F_NOTE

    # Row 30: Blended Trading Comps Implied Price (65% Op EV/EBITDA + 35% Forward P/E — heavier weight on EV/EBITDA because P/E undervalues L'Oréal's 29x P/E stake!)
    set_label(ws_comps, 30, 1, "Blended Trading Comps Implied Price (65% Op EV/EBITDA / 35% P/E)", bold=True, fill=FILL_TOTAL)
    set_formula(ws_comps, 30, 6, "=0.65*F28+0.35*F29", FMT_CHF, bold=True, fill=FILL_TOTAL, border=BDR_SUBTOTAL)
    set_formula(ws_comps, 30, 7, "=0.65*G28+0.35*G29", FMT_CHF, bold=True, fill=FILL_TOTAL, border=BDR_SUBTOTAL)
    set_formula(ws_comps, 30, 8, "=0.65*H28+0.35*H29", FMT_CHF, bold=True, fill=FILL_TOTAL, border=BDR_SUBTOTAL)
    ws_comps.merge_cells("I30:L30")
    ws_comps.cell(30, 9, "65% Operating EV/EBITDA (captures L'Oréal MTM cleanly) + 35% Consolidated Forward P/E").font = F_NOTE

    # =========================================================================
    # TAB 9: VALUATION SUMMARY (SOTP + 4-METHOD RECONCILIATION + SCENARIO CROSS-CHECK)
    # =========================================================================
    style_banner(
        ws_val, 8,
        "NESTLÉ S.A. (SIX: NESN.SW / OTC: NSRGF) — VALUATION SUMMARY, SOTP & 12-MONTH PRICE TARGET",
        "DRAFT — FOR INTERNAL ANALYST REVIEW ONLY | Primary Target in CHF (SIX: NESN.SW) & USD Equivalent (OTC: NSRGF @ USD/CHF 0.8345) | As of 2026-11-30"
    )

    # --- SECTION 1: SUM-OF-THE-PARTS (SOTP) VALUATION (ROWS 4..16) ---
    style_sec(ws_val, 4, 8, "1. SUM-OF-THE-PARTS (SOTP) VALUATION — FY2027E POST-PERANEL CORE PORTFOLIO + LIVE MTM L'ORÉAL")
    set_col_headers(ws_val, 5, [
        "Operating Business / Non-Op Asset", "FY27E Sales (CHF M)", "FY27E UTOP Margin", "FY27E Adj. EBITDA (CHF M)",
        "Low Mult / Disc", "Base Mult / Disc", "High Mult / Disc", "Base Implied Value (CHF M)"
    ])

    # SOTP category FY27E UTOP margin & D&A allocation (anchored to FY25A/H1 26A restated category profitability + Fuel for Growth savings):
    # Coffee:      UTOP 19.8%, D&A 3.8% -> Adj EBITDA ~23.6% | Mult: 14.0x / 15.5x / 17.0x (Nespresso/Nescafé global coffee leader)
    # Petcare:     UTOP 22.4%, D&A 4.0% -> Adj EBITDA ~26.4% | Mult: 15.5x / 17.0x / 18.5x (Purina crown jewel duopoly w/ Mars)
    # Nutrition:   UTOP 20.8%, D&A 3.6% -> Adj EBITDA ~24.4% | Mult: 12.0x / 13.5x / 15.0x (Post-VMS exit Medical/Infant Nutrition)
    # Food&Snacks: UTOP 18.2%, D&A 3.7% -> Adj EBITDA ~21.9% | Mult: 10.0x / 11.0x / 12.0x (KitKat/Maggi/Milo/Frozen)
    # Unallocated: Corporate & R&D (~-2.4% of sales = -CHF 2,100M) capitalized at blended operating multiple (13.5x)
    sotp_cats = [
        (6,  "Coffee (Nescafé, Nespresso, Starbucks)", "='Revenue Model'!H6", 0.193, 0.038, 14.0, 15.5, 17.0),
        (7,  "Petcare (Purina Global Franchise)",      "='Revenue Model'!H7", 0.220, 0.040, 15.5, 17.0, 18.5),
        (8,  "Nutrition (Infant, Medical & Core NHS)", "='Revenue Model'!H8", 0.202, 0.036, 12.0, 13.5, 15.0),
        (9,  "Food & Snacks (KitKat, Maggi, Milo)",    "='Revenue Model'!H9", 0.177, 0.037, 10.0, 11.0, 12.0),
    ]
    for r, lbl, s_ref, um, da_r, m_lo, m_bs, m_hi in sotp_cats:
        set_label(ws_val, r, 1, lbl, indent=1)
        set_formula(ws_val, r, 2, s_ref, FMT_INT, link=True)
        set_input(ws_val, r, 3, um, FMT_PCT, f"FY27E category UTOP margin anchored to H1 26A restated disclosures [ASSUMPTION]")
        set_formula(ws_val, r, 4, f"=B{r}*(C{r}+{da_r:.3f})", FMT_INT)
        set_input(ws_val, r, 5, m_lo, FMT_MULT, "SOTP Low EV/EBITDA multiple [ASSUMPTION]")
        set_input(ws_val, r, 6, m_bs, FMT_MULT, "SOTP Base EV/EBITDA multiple [ASSUMPTION]")
        set_input(ws_val, r, 7, m_hi, FMT_MULT, "SOTP High EV/EBITDA multiple [ASSUMPTION]")
        set_formula(ws_val, r, 8, f"=D{r}*F{r}", FMT_INT)

    # Row 10: Unallocated Corporate & R&D Drag (Capitalized at 13.5x)
    set_label(ws_val, 10, 1, "Less: Unallocated Corporate & R&D Overhead (Capitalized)", indent=1)
    set_formula(ws_val, 10, 4, "='Income Statement'!H43-SUM(D6:D9)", FMT_INT, link=True)  # Exact tie to Group FY27E Adj Operating EBITDA!
    set_input(ws_val, 10, 5, 12.5, FMT_MULT, "Unallocated overhead capitalization multiple (Low)")
    set_input(ws_val, 10, 6, 13.5, FMT_MULT, "Unallocated overhead capitalization multiple (Base)")
    set_input(ws_val, 10, 7, 14.5, FMT_MULT, "Unallocated overhead capitalization multiple (High)")
    set_formula(ws_val, 10, 8, "=D10*F10", FMT_INT)

    # Row 11: Total SOTP Standalone Operating EV
    set_label(ws_val, 11, 1, "Total SOTP Standalone Operating Enterprise Value", bold=True, fill=FILL_LTBLUE)
    set_formula(ws_val, 11, 2, "=SUM(B6:B9)", FMT_INT, bold=True, fill=FILL_LTBLUE)
    set_formula(ws_val, 11, 4, "=SUM(D6:D10)", FMT_INT, bold=True, fill=FILL_LTBLUE)
    set_formula(ws_val, 11, 6, "=H11/D11", FMT_MULT, bold=True, fill=FILL_LTBLUE)
    set_formula(ws_val, 11, 8, "=SUM(H6:H10)", FMT_INT, bold=True, fill=FILL_LTBLUE, border=BDR_SUBTOTAL)

    # Row 12: Plus Live MTM L'Oréal Stake (10% / 5% / 0% discount -> Low / Base / High!)
    set_label(ws_val, 12, 1, "Plus: L'Oréal 20.2% Stake (107.62M sh @ €443.80, 10%/5%/0% Disc)", bold=True)
    set_input(ws_val, 12, 5, 0.10, FMT_PCT, "Low Case L'Oréal holding discount")
    set_formula(ws_val, 12, 6, "=DCF!F12", FMT_PCT, link=True)
    set_input(ws_val, 12, 7, 0.00, FMT_PCT, "High Case L'Oréal holding discount (0% Swiss participation relief)")
    set_formula(ws_val, 12, 8, "=DCF!F13", FMT_INT, bold=True, link=True)

    # Row 13: Plus Other Associates & JVs (Froneri, CPW, IVC) + Signed H1 27 Divestiture Proceeds
    set_label(ws_val, 13, 1, "Plus: Other JVs/Associates (Froneri/CPW) + Signed H1 27 Proceeds")
    set_formula(ws_val, 13, 8, "=DCF!F14+DCF!F15", FMT_INT, link=True)

    # Row 14: Less Net Financial Debt & NCI (H1 2026A)
    set_label(ws_val, 14, 1, "Less: Net Financial Debt & Non-Controlling Interests (H1 26A)")
    set_formula(ws_val, 14, 8, "=DCF!C52+DCF!C53+DCF!C54", FMT_INT, link=True)

    # Row 15: SOTP Implied Equity Value & Per-Share Range (Low in E15, Base in F15, High in G15, Base Eq in H15)
    set_label(ws_val, 15, 1, "SOTP Implied Equity Value & Share Price (CHF)", bold=True, fill=FILL_TOTAL)
    set_formula(ws_val, 15, 5, "=(SUMPRODUCT(D6:D10,E6:E10)+DCF!F11*(1-E12)+H13+H14)/DCF!C12", FMT_CHF, bold=True, fill=FILL_TOTAL, border=BDR_SUBTOTAL)
    set_formula(ws_val, 15, 6, "=H15/DCF!C12", FMT_CHF, bold=True, fill=FILL_TOTAL, border=BDR_SUBTOTAL)
    set_formula(ws_val, 15, 7, "=(SUMPRODUCT(D6:D10,G6:G10)+DCF!F11*(1-G12)+H13+H14)/DCF!C12", FMT_CHF, bold=True, fill=FILL_TOTAL, border=BDR_SUBTOTAL)
    set_formula(ws_val, 15, 8, "=H11+H12+H13+H14", FMT_INT, bold=True, fill=FILL_TOTAL, border=BDR_SUBTOTAL)

    # --- SECTION 2: BLENDED 12-MONTH PRICE TARGET & FOOTBALL FIELD INPUTS (ROWS 17..30) ---
    style_sec(ws_val, 17, 8, "2. VALUATION METHODOLOGY RECONCILIATION & 12-MONTH PRICE TARGET (FOOTBALL FIELD INPUTS)")
    set_col_headers(ws_val, 18, [
        "Valuation Methodology", "Low (CHF)", "Base (CHF)", "High (CHF)", "Target Weight", "Weighted Base (CHF)", "USD Equiv. (NSRGF)", "Basis / Key Parameters"
    ])

    val_methods = [
        # (row, name, lo_f, bs_f, hi_f, wt, note)
        (19, "DCF — Perpetuity Growth (EOY, Ex-L'Oréal + MTM Bridge)", "=DCF!D69", "=DCF!C59", "=DCF!F67", 0.30,
         "CHF WACC 5.04% (±50bps), g 1.50% (±50bps), EOY discounting + 5% disc L'Oréal"),
        (20, "DCF — Terminal Exit Multiple (EOY, Ex-L'Oréal + MTM Bridge)", "=DCF!D77", "=DCF!D59", "=DCF!F75", 0.25,
         "FY30E IFRS EBITDA × 13.5x (±1.0x), CHF WACC 5.04% (±50bps) + 5% disc L'Oréal"),
        (21, "Global Consumer Staples Trading Comps (65% Op EV/EBITDA / 35% P/E)", "='Comparable Companies'!F30", "='Comparable Companies'!G30", "='Comparable Companies'!H30", 0.25,
         "9 global staples peers (UL, MDLZ, PEP, KO, BN.PA, PG, HSY, KHC, GIS) 25th/Med/75th"),
        (22, "Sum-of-the-Parts (SOTP — Core Categories + Live MTM L'Oréal)", "=E15", "=F15", "=G15", 0.20,
         "Coffee 15.5x, Petcare 17.0x, Nutrition 13.5x, Food 11.0x + Net L'Oréal & HFS proceeds"),
    ]
    for r, nm, lf, bf, hf, wt, note in val_methods:
        set_label(ws_val, r, 1, nm)
        set_formula(ws_val, r, 2, lf, FMT_CHF, link=("!" in lf))
        set_formula(ws_val, r, 3, bf, FMT_CHF, bold=True, link=("!" in bf))
        set_formula(ws_val, r, 4, hf, FMT_CHF, link=("!" in hf))
        set_input(ws_val, r, 5, wt, FMT_PCT, f"Methodology weighting for {nm} [ASSUMPTION]")
        set_formula(ws_val, r, 6, f"=C{r}*E{r}", FMT_CHF, bold=True)
        set_formula(ws_val, r, 7, f"=C{r}/DCF!$I$8", FMT_USD, link=True)
        ws_val.cell(r, 8, note).font = F_NOTE

    # Row 23: Blended 12-Month Target Price (Raw)
    set_label(ws_val, 23, 1, "Blended 12-Month Target Price (Raw Unrounded)", bold=True, fill=FILL_LTBLUE)
    set_formula(ws_val, 23, 2, "=SUMPRODUCT(B19:B22,E19:E22)", FMT_CHF, bold=True, fill=FILL_LTBLUE, border=BDR_SUBTOTAL)
    set_formula(ws_val, 23, 3, "=SUM(F19:F22)", FMT_CHF, bold=True, fill=FILL_LTBLUE, border=BDR_SUBTOTAL)
    set_formula(ws_val, 23, 4, "=SUMPRODUCT(D19:D22,E19:E22)", FMT_CHF, bold=True, fill=FILL_LTBLUE, border=BDR_SUBTOTAL)
    set_formula(ws_val, 23, 5, "=SUM(E19:E22)", FMT_PCT, bold=True, fill=FILL_LTBLUE, border=BDR_SUBTOTAL)
    set_formula(ws_val, 23, 6, "=C23", FMT_CHF, bold=True, fill=FILL_LTBLUE, border=BDR_SUBTOTAL)
    set_formula(ws_val, 23, 7, "=F23/DCF!$I$8", FMT_USD, bold=True, fill=FILL_LTBLUE, border=BDR_SUBTOTAL)
    ws_val.cell(23, 8, "100% standalone weighted blend (30/25/25/20)").font = F_NOTE

    # Row 24: Published 12-Month Price Target (Rounded to nearest CHF 1.00)
    set_label(ws_val, 24, 1, "12-Month Price Target (Rounded — Primary SIX: NESN.SW / OTC: NSRGF)", bold=True, fill=FILL_TOTAL)
    set_formula(ws_val, 24, 6, "=ROUND(F23,0)", FMT_CHF, bold=True, fill=FILL_TOTAL, border=BDR_TOTAL)
    set_formula(ws_val, 24, 7, "=ROUND(F24/DCF!$I$8,2)", FMT_USD, bold=True, fill=FILL_TOTAL, border=BDR_TOTAL)
    ws_val.cell(24, 8, "Primary CHF Target (NESN.SW) & USD Equivalent Target (NSRGF @ 0.8345)").font = F_NOTE

    # Row 25: Current Share Price
    set_label(ws_val, 25, 1, "Current Share Price (2026-11-27 Close)")
    set_formula(ws_val, 25, 6, "=DCF!C8", FMT_CHF, link=True)
    set_formula(ws_val, 25, 7, "=DCF!C9", FMT_USD, link=True)
    ws_val.cell(25, 8, "SIX: NESN.SW CHF 87.34 | OTC: NSRGF $104.00 (FX parity $104.66)").font = F_NOTE

    # Row 26: Implied 12-Month Price Return (%)
    set_label(ws_val, 26, 1, "Implied 12-Month Price Return (%)", bold=True, fill=FILL_LTBLUE)
    set_formula(ws_val, 26, 6, "=F24/F25-1", "+0.0%;-0.0%", bold=True, fill=FILL_LTBLUE)
    set_formula(ws_val, 26, 7, "=G24/G25-1", "+0.0%;-0.0%", bold=True, fill=FILL_LTBLUE)
    ws_val.cell(26, 8, "Price return excluding dividend yield").font = F_NOTE

    # Row 27: Expected FY26E Dividend Yield & Implied 12M Total Return (%)
    set_label(ws_val, 27, 1, "Plus: FY26E Dividend Yield (CHF 3.15 / CHF 87.34) -> 12M Total Return")
    set_formula(ws_val, 27, 5, "='Income Statement'!G37/F25", FMT_PCT, link=True)
    set_formula(ws_val, 27, 6, "=F26+E27", "+0.0%;-0.0%", bold=True)
    set_formula(ws_val, 27, 7, "=G26+E27", "+0.0%;-0.0%", bold=True)
    ws_val.cell(27, 8, "Total expected return including 3.6% CHF dividend yield").font = F_NOTE

    # Row 28: Standardized Rating (Buy >= +15%, Hold -10% to +15%, Sell <= -10%)
    set_label(ws_val, 28, 1, "Investment Rating (Standardized Scale)", bold=True, fill=FILL_TOTAL)
    set_formula(ws_val, 28, 6, '=IF(F26>=0.15,"BUY",IF(F26<=-0.10,"SELL","HOLD"))', "@", bold=True, fill=FILL_TOTAL, border=BDR_TOTAL, align=AL_C)
    ws_val.cell(28, 8, "Standardized scale on 12M price return: BUY >= +15.0%, HOLD -10.0% to +15.0%, SELL <= -10.0%").font = F_NOTE

    # Schema-locked target & return Defined Names
    add_defined_name(wb, "Val_TargetPrice_Raw", "Valuation Summary", "$F$23")
    add_defined_name(wb, "Val_TargetPrice_Rounded", "Valuation Summary", "$F$24")
    add_defined_name(wb, "Val_ImpliedReturn", "Valuation Summary", "$F$26")

    # --- SECTION 3: SCENARIO PROBABILITY-WEIGHTED CROSS-CHECK (ROWS 30..35) ---
    style_sec(ws_val, 30, 8, "3. SCENARIO ANALYSIS & PROBABILITY-WEIGHTED EXPECTED VALUE CROSS-CHECK")
    set_col_headers(ws_val, 31, [
        "Scenario", "Probability", "FY25A–30E Rev CAGR", "FY30E IFRS EBIT Margin", "Terminal g / Exit Mult",
        "Implied Target (CHF)", "Weighted Value (CHF)", "Key Scenario Drivers"
    ])
    set_label(ws_val, 32, 1, "Bear Case (Case = 1)")
    set_formula(ws_val, 32, 2, "=Scenarios!C20", FMT_PCT, link=True)
    set_input(ws_val, 32, 3, bear_vals["rev_cagr"], FMT_PCT, "Bear Case FY25A-30E CHF Revenue CAGR (audited at Case=1) [ASSUMPTION]")
    set_input(ws_val, 32, 4, bear_vals["ebit_m"], FMT_PCT, "Bear Case FY30E IFRS EBIT Margin (audited at Case=1) [ASSUMPTION]")
    ws_val.cell(32, 5, "1.00% / 12.0x").alignment = AL_C
    set_input(ws_val, 32, 6, bear_vals["target"], FMT_CHF, "Bear Case blended implied share price (audited at Case=1) [ASSUMPTION]")
    set_formula(ws_val, 32, 7, "=B32*F32", FMT_CHF)
    ws_val.cell(32, 8, "Renewed coffee/cocoa spike, China deflation, strong CHF (-2%/yr), 10% L'Oréal disc").font = F_NOTE

    set_label(ws_val, 33, 1, "Base Case (Case = 2)", bold=True, fill=FILL_LTBLUE)
    set_formula(ws_val, 33, 2, "=Scenarios!D20", FMT_PCT, bold=True, link=True, fill=FILL_LTBLUE)
    set_formula(ws_val, 33, 3, "=DCF!H25", FMT_PCT, bold=True, link=True, fill=FILL_LTBLUE)
    set_formula(ws_val, 33, 4, "=DCF!G27", FMT_PCT, bold=True, link=True, fill=FILL_LTBLUE)
    ws_val.cell(33, 5, "1.50% / 13.5x").alignment = AL_C
    ws_val.cell(33, 5).fill = FILL_LTBLUE
    set_formula(ws_val, 33, 6, "=F23", FMT_CHF, bold=True, fill=FILL_LTBLUE)
    set_formula(ws_val, 33, 7, "=B33*F33", FMT_CHF, bold=True, fill=FILL_LTBLUE)
    ws_val.cell(33, 8, "2%+ RIG, CHF 3B Fuel for Growth, Peranel/VMS exits, 5% L'Oréal disc").font = F_NOTE

    set_label(ws_val, 34, 1, "Bull Case (Case = 3)")
    set_formula(ws_val, 34, 2, "=Scenarios!E20", FMT_PCT, link=True)
    set_input(ws_val, 34, 3, bull_vals["rev_cagr"], FMT_PCT, "Bull Case FY25A-30E CHF Revenue CAGR (audited at Case=3) [ASSUMPTION]")
    set_input(ws_val, 34, 4, bull_vals["ebit_m"], FMT_PCT, "Bull Case FY30E IFRS EBIT Margin (audited at Case=3) [ASSUMPTION]")
    ws_val.cell(34, 5, "2.00% / 15.0x").alignment = AL_C
    set_input(ws_val, 34, 6, bull_vals["target"], FMT_CHF, "Bull Case blended implied share price (audited at Case=3) [ASSUMPTION]")
    set_formula(ws_val, 34, 7, "=B34*F34", FMT_CHF)
    ws_val.cell(34, 8, "5%+ OG, rapid cocoa/coffee deflation, 18.5%+ UTOP, weaker CHF, 0% L'Oréal disc").font = F_NOTE

    set_label(ws_val, 35, 1, "Probability-Weighted Expected Value (100%)", bold=True, fill=FILL_TOTAL)
    set_formula(ws_val, 35, 2, "=SUM(B32:B34)", FMT_PCT, bold=True, fill=FILL_TOTAL, border=BDR_TOTAL)
    set_formula(ws_val, 35, 7, "=SUM(G32:G34)", FMT_CHF, bold=True, fill=FILL_TOTAL, border=BDR_TOTAL)
    set_formula(ws_val, 35, 8, '="Implied Return: "&TEXT(G35/F25-1,"+0.0%;-0.0%")&" (USD $"&TEXT(G35/DCF!I8,"#,##0.00")&")"', "@", bold=True, fill=FILL_TOTAL)

    # --- WIRE SCENARIOS TAB SECTION 2 (ROWS 24..34) BACK TO IS, CF, BS, DCF ---
    scen_out = [
        (24, "Total Group Sales (IFRS)", "='Income Statement'!{cl}6", FMT_INT, True),
        (25, "Underlying Trading Operating Profit (UTOP)", "='Income Statement'!{cl}15", FMT_INT, True),
        (26, "UTOP Margin (%)", "='Income Statement'!{cl}16", FMT_PCT, False),
        (27, "Operating Profit (IFRS EBIT)", "='Income Statement'!{cl}21", FMT_INT, False),
        (28, "Adjusted Operating EBITDA (UTOP + D&A)", "='Income Statement'!{cl}43", FMT_INT, False),
        (29, "IFRS Diluted EPS (CHF)", "='Income Statement'!{cl}36", FMT_DEC2, False),
        (30, "Underlying Diluted EPS (CHF, Non-GAAP)", "='Income Statement'!{cl}47", FMT_DEC2, True),
        (31, "Free Cash Flow (Excl. One-Off JV Dist.)", "='Cash Flow Statement'!{cl}32", FMT_INT, True),
        (32, "Net Financial Debt (Excl. Derivatives)", "='Balance Sheet'!{cl}48", FMT_INT, False),
        (33, "Balance Sheet Check (Assets − L&E = 0.00)", "='Balance Sheet'!{cl}43", FMT_DEC2, True),
    ]
    sc_col_map = {2: "E", 3: "G", 4: "H", 5: "I", 6: "J", 7: "K"}
    for r, lbl, ftmpl, fmt, b in scen_out:
        hi_fill = FILL_LTBLUE if r in (24, 25, 30, 31, 33) else None
        set_label(ws_scen, r, 1, lbl, bold=b, fill=hi_fill)
        for scol, src_cl in sc_col_map.items():
            set_formula(ws_scen, r, scol, ftmpl.format(cl=src_cl), fmt, bold=b, link=True, fill=hi_fill)
        if r == 26:
            set_formula(ws_scen, r, 8, f"=G{r}-B{r}", "+0.0%;-0.0%", italic=True)
        elif r == 33:
            set_formula(ws_scen, r, 8, '=IF(SUMPRODUCT(ABS(B33:G33))<0.01,"PASS","CHECK")', "@", bold=True, align=AL_C)
        else:
            set_formula(ws_scen, r, 8, f"=IF(B{r}>0,(G{r}/B{r})^(1/5)-1,0)", FMT_PCT, italic=True)

    # Row 35: Live Valuation Outputs on Scenarios Tab
    set_label(ws_scen, 35, 1, "Active Case Perpetuity DCF (CHF/sh)", bold=True, fill=FILL_TOTAL)
    set_formula(ws_scen, 35, 2, "=DCF!C59", FMT_CHF, bold=True, link=True, fill=FILL_TOTAL)
    set_label(ws_scen, 35, 3, "Exit-Mult DCF (CHF)", bold=True, fill=FILL_TOTAL)
    set_formula(ws_scen, 35, 4, "=DCF!D59", FMT_CHF, bold=True, link=True, fill=FILL_TOTAL)
    set_label(ws_scen, 35, 5, "Blended Target (CHF)", bold=True, fill=FILL_TOTAL)
    set_formula(ws_scen, 35, 6, "='Valuation Summary'!F23", FMT_CHF, bold=True, link=True, fill=FILL_TOTAL)
    set_label(ws_scen, 35, 7, "Rating", bold=True, fill=FILL_TOTAL)
    set_formula(ws_scen, 35, 8, "='Valuation Summary'!F28", "@", bold=True, link=True, fill=FILL_TOTAL, align=AL_C)

    # =========================================================================
    # Column Widths & Print Setup Across All 9 Tabs
    # =========================================================================
    col_widths = {
        "Revenue Model": [48, 13, 13, 13, 13, 13, 13, 13, 13, 13, 13],
        "Income Statement": [50, 13, 13, 13, 13, 13, 13, 13, 13, 13, 13],
        "Cash Flow Statement": [52, 13, 13, 13, 13, 13, 13, 13, 13, 13, 13],
        "Balance Sheet": [50, 13, 13, 13, 13, 13, 13, 13, 13, 13, 13],
        "Scenarios": [46, 14, 14, 14, 14, 14, 44, 16],
        "WACC": [50, 10, 14, 10, 62],
        "DCF": [50, 14, 18, 18, 18, 16, 16, 15, 38],
        "Comparable Companies": [36, 12, 15, 14, 14, 16, 15, 14, 13, 13, 14, 14],
        "Valuation Summary": [48, 16, 16, 16, 14, 16, 16, 48],
    }
    for sname, widths in col_widths.items():
        ws = wb[sname]
        for idx, w in enumerate(widths, start=1):
            ws.column_dimensions[get_column_letter(idx)].width = w
        ws.page_setup.orientation = ws.ORIENTATION_LANDSCAPE
        ws.page_setup.paperSize = ws.PAPERSIZE_LETTER
        ws.sheet_properties.pageSetUpPr.fitToPage = True
        ws.page_setup.fitToWidth = 1
        ws.page_setup.fitToHeight = 0

    wb.save(OUT_PATH)
    return OUT_PATH


if __name__ == "__main__":
    p = build_model(case_num=2)
    print(f"Built initial Base Case model at {p}")

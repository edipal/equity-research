#!/usr/bin/env python3
"""
MSCI Inc. (NYSE: MSCI) — Institutional 3-Statement Financial & Valuation Model Generator
Valuation / Report Date: November 28, 2026
Primary Sources:
  - FY2025 Form 10-K (filed Feb 6, 2026), FY2023 Form 10-K (filed Feb 9, 2024)
  - Q3 2026 Form 10-Q (period ended Sep 30, 2026; filed Oct 20, 2026)
  - Q3 2026 Earnings Release & Call (Oct 20, 2026)
  - Market & Peer Data: Finviz / Investing.com / Digrin as of Nov 27, 2026

Builds 9 live-formula tabs:
  1. Revenue Model
  2. Income Statement
  3. Cash Flow Statement
  4. Balance Sheet
  5. Scenarios
  6. WACC
  7. DCF
  8. Comparable Companies
  9. Valuation Summary
"""

from pathlib import Path
import openpyxl
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
from openpyxl.utils import get_column_letter
from openpyxl.comments import Comment
from openpyxl.worksheet.datavalidation import DataValidation
from openpyxl.workbook.defined_name import DefinedName

OUT_PATH = Path("/home/antigravity/edipal/equity-research/research/companies/MSCI/models/MSCI_Financial_Model_2026-11-28.xlsx")

# Institutional Style Palette
FONT_NAME = "Calibri"
F_TITLE = Font(name=FONT_NAME, size=14, bold=True, color="FFFFFF")
F_SUBTITLE = Font(name=FONT_NAME, size=10, italic=True, color="D9E1F2")
F_HEADER = Font(name=FONT_NAME, size=10, bold=True, color="FFFFFF")
F_SEC_HDR = Font(name=FONT_NAME, size=10, bold=True, color="1F4E79")
F_INPUT = Font(name=FONT_NAME, size=10, bold=False, color="0000FF")
F_INPUT_B = Font(name=FONT_NAME, size=10, bold=True, color="0000FF")
F_FORM = Font(name=FONT_NAME, size=10, bold=False, color="000000")
F_FORM_B = Font(name=FONT_NAME, size=10, bold=True, color="000000")
F_LINK = Font(name=FONT_NAME, size=10, bold=False, color="008000")
F_LINK_B = Font(name=FONT_NAME, size=10, bold=True, color="008000")
F_LABEL = Font(name=FONT_NAME, size=10, bold=False, color="000000")
F_LABEL_B = Font(name=FONT_NAME, size=10, bold=True, color="000000")
F_ITAL = Font(name=FONT_NAME, size=9, italic=True, color="595959")
F_WARN = Font(name=FONT_NAME, size=9, bold=True, color="9C0006")

FILL_NAVY = PatternFill("solid", fgColor="1F4E79")
FILL_SUBHDR = PatternFill("solid", fgColor="D9E1F2")
FILL_TOTAL = PatternFill("solid", fgColor="F2F2F2")
FILL_KEY = PatternFill("solid", fgColor="BDD7EE")
FILL_INPUT = PatternFill("solid", fgColor="FFF2CC")
FILL_ALERT = PatternFill("solid", fgColor="FCE4D6")
FILL_GREEN = PatternFill("solid", fgColor="E2EFDA")
FILL_WHITE = PatternFill("solid", fgColor="FFFFFF")

THIN_GRAY = Side(style="thin", color="BFBFBF")
THIN_NAVY = Side(style="thin", color="1F4E79")
DOUBLE_NAVY = Side(style="double", color="1F4E79")

B_DATA = Border(bottom=Side(style="hair", color="D9D9D9"))
B_SUBTOT = Border(top=THIN_GRAY, bottom=THIN_NAVY)
B_TOTAL = Border(top=THIN_NAVY, bottom=DOUBLE_NAVY)
B_BOX = Border(left=THIN_GRAY, right=THIN_GRAY, top=THIN_GRAY, bottom=THIN_GRAY)

AL_LEFT = Alignment(horizontal="left", vertical="center", wrap_text=False)
AL_LEFT_W = Alignment(horizontal="left", vertical="center", wrap_text=True)
AL_RIGHT = Alignment(horizontal="right", vertical="center")
AL_CENTER = Alignment(horizontal="center", vertical="center", wrap_text=True)

# Number formats
FMT_CURR = "$#,##0.0;($#,##0.0);\"-\""
FMT_CURR0 = "$#,##0;($#,##0);\"-\""
FMT_PRICE = "$#,##0.00;($#,##0.00);\"-\""
FMT_NUM = "#,##0.0;(#,##0.0);\"-\""
FMT_SHS = "#,##0.00;(#,##0.00);\"-\""
FMT_PCT = "0.0%"
FMT_PCT2 = "0.00%"
FMT_MULT = "0.0\"x\""
FMT_INT = "#,##0"
FMT_DAYS = "0.0"

def style_banner(ws, max_col, title, subtitle):
    ws.merge_cells(start_row=1, start_column=1, end_row=1, end_column=max_col)
    ws.merge_cells(start_row=2, start_column=1, end_row=2, end_column=max_col)
    c1 = ws.cell(1, 1, title)
    c2 = ws.cell(2, 1, subtitle)
    c1.font = F_TITLE
    c2.font = F_SUBTITLE
    c1.alignment = Alignment(horizontal="left", vertical="center", indent=1)
    c2.alignment = Alignment(horizontal="left", vertical="center", indent=1)
    for r in (1, 2):
        for col in range(1, max_col + 1):
            ws.cell(r, col).fill = FILL_NAVY
    ws.row_dimensions[1].height = 24
    ws.row_dimensions[2].height = 17
    ws.views.sheetView[0].showGridLines = True

def style_section(ws, row, max_col, text):
    ws.merge_cells(start_row=row, start_column=1, end_row=row, end_column=max_col)
    c = ws.cell(row, 1, text)
    c.font = F_SEC_HDR
    c.alignment = Alignment(horizontal="left", vertical="center")
    for col in range(1, max_col + 1):
        ws.cell(row, col).fill = FILL_SUBHDR
        ws.cell(row, col).border = Border(top=THIN_NAVY, bottom=THIN_NAVY)
    ws.row_dimensions[row].height = 20

def style_col_headers(ws, row, headers, start_col=1):
    for i, h in enumerate(headers):
        c = ws.cell(row, start_col + i, h)
        c.font = F_HEADER
        c.fill = FILL_NAVY
        c.alignment = AL_LEFT if i == 0 else AL_CENTER
        c.border = Border(bottom=THIN_NAVY)
    ws.row_dimensions[row].height = 24

def set_cell(ws, r, c, val, fmt=None, font=F_FORM, align=AL_RIGHT, fill=None, border=None, comment=None):
    cell = ws.cell(r, c, val)
    cell.font = font
    cell.alignment = align
    if fmt:
        cell.number_format = fmt
    if fill:
        cell.fill = fill
    if border:
        cell.border = border
    if comment:
        cell.comment = Comment(comment, "Equity Research Analyst")
    return cell

def configure_print(ws, widths, freeze_cell="C5"):
    for idx, w in enumerate(widths, 1):
        ws.column_dimensions[get_column_letter(idx)].width = w
    if freeze_cell:
        ws.freeze_panes = freeze_cell
    ws.page_setup.orientation = ws.ORIENTATION_LANDSCAPE
    ws.page_setup.paperSize = ws.PAPERSIZE_LETTER
    ws.sheet_properties.pageSetUpPr.fitToPage = True
    ws.page_setup.fitToWidth = 1
    ws.page_setup.fitToHeight = 0

def add_defined_name(wb, name, sheet_name, cell_ref):
    quoted = f"'{sheet_name}'" if " " in sheet_name else sheet_name
    dn = DefinedName(name=name, attr_text=f"{quoted}!{cell_ref}")
    wb.defined_names[name] = dn

def build_workbook():
    wb = openpyxl.Workbook()
    # Remove default sheet
    wb.remove(wb.active)

    # Create all 9 canonical tabs
    ws_rev = wb.create_sheet("Revenue Model")
    ws_is  = wb.create_sheet("Income Statement")
    ws_cf  = wb.create_sheet("Cash Flow Statement")
    ws_bs  = wb.create_sheet("Balance Sheet")
    ws_sc  = wb.create_sheet("Scenarios")
    ws_wa  = wb.create_sheet("WACC")
    ws_dcf = wb.create_sheet("DCF")
    ws_cmp = wb.create_sheet("Comparable Companies")
    ws_val = wb.create_sheet("Valuation Summary")

    # Timeline columns used consistently across Rev, IS, CF, BS:
    # Col A: Line Item | Col B: Units/Notes | Col C: FY2022A | Col D: FY2023A | Col E: FY2024A
    # Col F: FY2025A   | Col G: LTM Q3 2026A (or Q3 2026A on BS)
    # Col H: FY2026E   | Col I: FY2027E | Col J: FY2028E | Col K: FY2029E | Col L: FY2030E | Col M: FY2031E
    YEARS_HDR = [
        "Line Item", "Basis / Notes",
        "FY2022A", "FY2023A", "FY2024A", "FY2025A", "LTM Q3 26A",
        "FY2026E", "FY2027E", "FY2028E", "FY2029E", "FY2030E", "FY2031E"
    ]
    BS_HDR = [
        "Line Item", "Basis / Notes",
        "FY2022A", "FY2023A", "FY2024A", "FY2025A", "Q3 2026A",
        "FY2026E", "FY2027E", "FY2028E", "FY2029E", "FY2030E", "FY2031E"
    ]

    # =========================================================================
    # TAB 5: SCENARIOS (Populate structure first so exact row refs are known!)
    # =========================================================================
    style_banner(ws_sc, 10,
        "MSCI INC. (NYSE: MSCI) — SCENARIO MANAGER & OPERATING ASSUMPTIONS",
        "DRAFT — FOR INTERNAL ANALYST REVIEW ONLY | Single Workbook-Wide Case Selector (1=Bear, 2=Base, 3=Bull) | All Monetary Values in USD Millions")

    # Row 4-6: Case Selector Control Panel
    style_section(ws_sc, 4, 10, "ACTIVE SCENARIO SELECTOR (WORKBOOK-WIDE CONTROL)")
    set_cell(ws_sc, 5, 1, "Active Scenario Case (1=Bear, 2=Base, 3=Bull)", font=F_LABEL_B, align=AL_LEFT, fill=FILL_KEY)
    set_cell(ws_sc, 5, 2, "Input (1-3)", font=F_ITAL, align=AL_CENTER, fill=FILL_KEY)
    set_cell(ws_sc, 5, 3, 2, fmt=FMT_INT, font=F_INPUT_B, align=AL_CENTER, fill=FILL_INPUT, border=B_BOX,
             comment="Workbook-wide Case selector: 1=Bear, 2=Base (default), 3=Bull. Validated integer 1-3.")
    set_cell(ws_sc, 5, 4, '=CHOOSE(C5,"BEAR CASE","BASE CASE","BULL CASE")', font=F_FORM_B, align=AL_CENTER, fill=FILL_KEY, border=B_BOX)
    ws_sc.merge_cells("E5:J5")
    set_cell(ws_sc, 5, 5, "All forecast drivers across Revenue Model, Income Statement, Cash Flow, Balance Sheet, and DCF switch dynamically via Case.", font=F_ITAL, align=AL_LEFT, fill=FILL_KEY)
    ws_sc.row_dimensions[5].height = 22

    dv_case = DataValidation(type="whole", operator="between", formula1="1", formula2="3", allow_blank=False)
    dv_case.error = "Case must be 1 (Bear), 2 (Base), or 3 (Bull)."
    dv_case.errorTitle = "Invalid Scenario Case"
    ws_sc.add_data_validation(dv_case)
    dv_case.add("C5")
    add_defined_name(wb, "Case", "Scenarios", "$C$5")

    # Scenario Driver Table (Rows 8 to 29)
    # Columns: A=Driver | B=Units | C=FY26E (All) | D=Bear (FY27-31) | E=Base (FY27-31) | F=Bull (FY27-31) | G=Active Driver | H=FY27E Active | I=FY31E Active | J=Rationale
    style_section(ws_sc, 7, 10, "SCENARIO ASSUMPTION MATRIX (FY2026E GUIDANCE ANCHORED; FY2027E-FY2031E EXPLICIT DRIVERS)")
    sc_hdrs = [
        "Operating / Valuation Driver", "Units",
        "FY2026E Base", "Bear Case", "Base Case", "Bull Case",
        "Active (Mid)", "FY2027E (Yr1)", "FY2031E (Yr5)", "Analytical Rationale & Source Basis"
    ]
    style_col_headers(ws_sc, 8, sc_hdrs)

    # Drivers table definition:
    # Each row: (row_idx, label, unit, fy26, bear, base, bull, yr1_adj, yr5_adj, fmt, note)
    # Where Active (Col G) = CHOOSE(Case, D, E, F)
    # FY27E (Col H) = G + yr1_adj, FY31E (Col I) = G + yr5_adj (linearly interpolated in statements or step-based!)
    # Even cleaner: Let's store explicit 5-year Bear/Base/Bull or clean Base + Step so Revenue Model & IS reference exact cells!
    drivers = [
        (9,  "Index — Recurring Subscriptions Growth",    "% YoY", 0.105, 0.055, 0.095, 0.125,  0.005, -0.010, FMT_PCT, "Q3 26 organic Run Rate +11.7%, 97.1% retention; Bear assumes active mgr budget cuts."),
        (10, "Index — Asset-Based Fees (ABF) Growth",     "% YoY", 0.255, 0.020, 0.115, 0.165,  0.020, -0.015, FMT_PCT, "9M26 +26.0% on $2.91T ETF AUM; Bear models -8% Yr1 equity drawdown then slow recovery."),
        (11, "Index — Non-Recurring Growth",              "% YoY", 0.200, 0.000, 0.040, 0.070,  0.000,  0.000, FMT_PCT, "Custom index build fees & one-off licensing; LTM $70.0M."),
        (12, "Analytics Segment Growth",                  "% YoY", 0.072, 0.040, 0.075, 0.105,  0.005, -0.005, FMT_PCT, "Q3 26 organic Run Rate +7.5%, record +63% net new sales; AI Connector & wealth ramp."),
        (13, "Sustainability & Climate Segment Growth",   "% YoY", 0.065, 0.015, 0.080, 0.135,  0.005, -0.005, FMT_PCT, "9M26 +5.3% (ESG drag) offset by First Street physical climate risk (closed Aug 2026)."),
        (14, "All Other — Private Assets Growth",         "% YoY", 0.075, 0.065, 0.130, 0.185,  0.005, -0.005, FMT_PCT, "PCS (Burgiss + Vantager) +19% Run Rate; Real Assets +2% awaiting CRE volume recovery."),
        (15, "Cost of Revenues (% of Revenue)",           "% Rev", 0.172, 0.185, 0.168, 0.158,  0.002, -0.002, FMT_PCT, "FY25 17.6%, 9M26 17.0%; AI content ops efficiencies reinvested into new datasets."),
        (16, "Selling & Marketing (% of Revenue)",        "% Rev", 0.102, 0.108, 0.101, 0.095,  0.000,  0.000, FMT_PCT, "FY25 10.2%, 9M26 10.1%; enterprise GTM across wealth, hedge fund & private capital."),
        (17, "Research & Development (% of Revenue)",     "% Rev", 0.056, 0.060, 0.057, 0.055,  0.001, -0.001, FMT_PCT, "FY25 5.7%, 9M26 5.5%; Fernandez Q3 26 call: reinvest AI savings into new products."),
        (18, "General & Administrative (% of Revenue)",   "% Rev", 0.056, 0.059, 0.053, 0.049,  0.001, -0.002, FMT_PCT, "FY25 5.7%, 9M26 6.3% (incl. 4 M&A deal costs & severance); modest G&A scale."),
        (19, "D&A (% of Revenue)",                        "% Rev", 0.057, 0.060, 0.055, 0.052,  0.001, -0.001, FMT_PCT, "FY26E guidance $195-$205M (5.7% rev); includes acquired intangibles & cap software."),
        (20, "Stock-Based Compensation (% of Revenue)",   "% Rev", 0.036, 0.038, 0.036, 0.034,  0.000,  0.000, FMT_PCT, "FY25 3.6% ($111.3M), 9M26 3.9%; kept explicitly inside GAAP & Adjusted EBITDA."),
        (21, "Normalized Effective Tax Rate",             "% EBT", 0.138, 0.200, 0.190, 0.185,  0.000,  0.000, FMT_PCT, "FY26E includes $88M Q1 discrete tax benefit; FY26 guide ex-discrete is 18.0%-19.5%."),
        (22, "Total CapEx + Cap Software (% of Revenue)", "% Rev", 0.047, 0.048, 0.044, 0.042,  0.001, -0.002, FMT_PCT, "FY26E guidance $160-$170M (4.7% rev); ~70% capitalized software / 30% PP&E."),
        (23, "Annual Share Repurchases ($M Base Pace)",   "$M",   1500.0, 800.0,1100.0,1450.0,  0.0,  200.0, FMT_CURR0,"9M26 actual $1,136M; Base funds buybacks organically out of post-dividend FCF above $250M min cash."),
        (24, "Dividend Per Share Annual Growth",          "% YoY", 0.139, 0.060, 0.110, 0.140,  0.000,  0.000, FMT_PCT, "FY26 dividend $8.20/sh (+13.9% YoY); 13-yr growth streak, ~40% FCF payout."),
        (25, "DCF Terminal Perpetuity Growth Rate (g)",   "% L-T", 0.0325,0.025, 0.0325,0.035,  0.000,  0.000, FMT_PCT2,"Long-term nominal GDP + pricing power proxy; strictly <= 3.5% and < WACC."),
        (26, "DCF Terminal Exit EV/EBITDA Multiple (Yr10)","x",    20.0,  17.0,  20.0,  23.0,   0.0,   0.0,  FMT_MULT,"Yr10 mature-growth (5%) exit multiple; cross-checked vs MCO 21.2x, NDAQ 20.0x, SPGI 17.9x."),
        (27, "Stage-2 Fade Rev Growth (Yr6 -> Yr10 Avg)", "% YoY", 0.065, 0.038, 0.065, 0.088,  0.015, -0.015, FMT_PCT, "Explicit 5-yr Stage-2 fade (FY32E-FY36E) bridging Yr5 growth smoothly to perpetuity g."),
    ]
    for r, lbl, unit, fy26, bear, base, bull, y1a, y5a, fmt, note in drivers:
        set_cell(ws_sc, r, 1, lbl, font=F_LABEL, align=AL_LEFT, border=B_DATA)
        set_cell(ws_sc, r, 2, unit, font=F_ITAL, align=AL_CENTER, border=B_DATA)
        set_cell(ws_sc, r, 3, fy26, fmt=fmt, font=F_INPUT, border=B_DATA, comment=f"FY2026E Assumption: {note}")
        set_cell(ws_sc, r, 4, bear, fmt=fmt, font=F_INPUT, border=B_DATA, comment=f"Bear Case [ASSUMPTION]: {note}")
        set_cell(ws_sc, r, 5, base, fmt=fmt, font=F_INPUT, border=B_DATA, comment=f"Base Case [ASSUMPTION]: {note}")
        set_cell(ws_sc, r, 6, bull, fmt=fmt, font=F_INPUT, border=B_DATA, comment=f"Bull Case [ASSUMPTION]: {note}")
        set_cell(ws_sc, r, 7, f"=CHOOSE(Case,D{r},E{r},F{r})", fmt=fmt, font=F_FORM_B, fill=FILL_KEY, border=B_DATA)
        # Yr1 and Yr5 active preview
        set_cell(ws_sc, r, 8, f"=G{r}+{y1a}" if y1a != 0 else f"=G{r}", fmt=fmt, font=F_FORM, border=B_DATA)
        set_cell(ws_sc, r, 9, f"=G{r}+{y5a}" if y5a != 0 else f"=G{r}", fmt=fmt, font=F_FORM, border=B_DATA)
        set_cell(ws_sc, r, 10, note, font=F_ITAL, align=AL_LEFT, border=B_DATA)
        ws_sc.row_dimensions[r].height = 18

    # Bear Case ABF Year-1 Drawdown Shock override (Row 28) — explicit shock for Bear case realism!
    set_cell(ws_sc, 28, 1, "Bear Case FY2027E Equity Drawdown ABF Shock", font=F_LABEL, align=AL_LEFT, border=B_DATA)
    set_cell(ws_sc, 28, 2, "% YoY", font=F_ITAL, align=AL_CENTER, border=B_DATA)
    set_cell(ws_sc, 28, 3, 0.0, fmt=FMT_PCT, font=F_INPUT, border=B_DATA)
    set_cell(ws_sc, 28, 4, -0.10, fmt=FMT_PCT, font=F_INPUT, border=B_DATA, comment="Bear case models -10% equity drawdown ABF shock in FY27E before modest recovery.")
    set_cell(ws_sc, 28, 5, 0.0, fmt=FMT_PCT, font=F_INPUT, border=B_DATA)
    set_cell(ws_sc, 28, 6, 0.0, fmt=FMT_PCT, font=F_INPUT, border=B_DATA)
    set_cell(ws_sc, 28, 7, "=CHOOSE(Case,D28,E28,F28)", fmt=FMT_PCT, font=F_FORM_B, fill=FILL_KEY, border=B_DATA)
    set_cell(ws_sc, 28, 8, "=G28", fmt=FMT_PCT, font=F_FORM, border=B_DATA)
    set_cell(ws_sc, 28, 9, 0.0, fmt=FMT_PCT, font=F_FORM, border=B_DATA)
    set_cell(ws_sc, 28, 10, "Captures asymmetric equity bear market risk on $916M LTM Asset-Based Fees.", font=F_ITAL, align=AL_LEFT, border=B_DATA)

    # Scenario Summary Output Table (Rows 31-39) — populated via formulas referencing IS, CF, DCF
    style_section(ws_sc, 30, 10, "ACTIVE SCENARIO FINANCIAL & VALUATION OUTPUT SUMMARY (LIVE LINKS)")
    style_col_headers(ws_sc, 31, ["Output Metric", "Units", "FY2025A", "LTM Q3 26A", "FY2026E", "FY2027E", "FY2029E", "FY2031E", "5Y CAGR / Δ", "Active Case Status"])
    sc_out_rows = [
        (32, "Total Operating Revenues", "$M", "='Income Statement'!F6", "='Income Statement'!G6", "='Income Statement'!H6", "='Income Statement'!I6", "='Income Statement'!K6", "='Income Statement'!M6", "=(H32/E32)^(1/5)-1", FMT_CURR, FMT_PCT),
        (33, "GAAP Operating Income (EBIT)", "$M", "='Income Statement'!F17", "='Income Statement'!G17", "='Income Statement'!H17", "='Income Statement'!I17", "='Income Statement'!K17", "='Income Statement'!M17", "=(H33/E33)^(1/5)-1", FMT_CURR, FMT_PCT),
        (34, "GAAP Operating Margin (%)", "%", "='Income Statement'!F18", "='Income Statement'!G18", "='Income Statement'!H18", "='Income Statement'!I18", "='Income Statement'!K18", "='Income Statement'!M18", "=H34-E34", FMT_PCT, "+0.0%;-0.0%;0.0%"),
        (35, "GAAP EBITDA", "$M", "='Income Statement'!F19", "='Income Statement'!G19", "='Income Statement'!H19", "='Income Statement'!I19", "='Income Statement'!K19", "='Income Statement'!M19", "=(H35/E35)^(1/5)-1", FMT_CURR, FMT_PCT),
        (36, "GAAP EBITDA Margin (%)", "%", "='Income Statement'!F20", "='Income Statement'!G20", "='Income Statement'!H20", "='Income Statement'!I20", "='Income Statement'!K20", "='Income Statement'!M20", "=H36-E36", FMT_PCT, "+0.0%;-0.0%;0.0%"),
        (37, "GAAP Diluted EPS", "$/sh", "='Income Statement'!F29", "='Income Statement'!G29", "='Income Statement'!H29", "='Income Statement'!I29", "='Income Statement'!K29", "='Income Statement'!M29", "=(H37/E37)^(1/5)-1", FMT_PRICE, FMT_PCT),
        (38, "Free Cash Flow (FCF)", "$M", "='Cash Flow Statement'!F23", "='Cash Flow Statement'!G23", "='Cash Flow Statement'!H23", "='Cash Flow Statement'!I23", "='Cash Flow Statement'!K23", "='Cash Flow Statement'!M23", "=(H38/E38)^(1/5)-1", FMT_CURR, FMT_PCT),
        (39, "Implied Share Price (50/50 Blended DCF)", "$/sh", "", "", "", "", "", "=DCF!C47", "=H39/WACC!C7-1", FMT_PRICE, "+0.0%;-0.0%;0.0%"),
    ]
    for r, lbl, unit, f_25, f_ltm, f_26, f_27, f_29, f_31, f_cagr, fmt_v, fmt_c in sc_out_rows:
        is_hl = (r == 39)
        fl = FILL_KEY if is_hl else None
        ft_l = F_LABEL_B if is_hl else F_LABEL
        ft_v = F_LINK_B if is_hl else F_LINK
        set_cell(ws_sc, r, 1, lbl, font=ft_l, align=AL_LEFT, fill=fl, border=B_TOTAL if is_hl else B_DATA)
        set_cell(ws_sc, r, 2, unit, font=F_ITAL, align=AL_CENTER, fill=fl, border=B_TOTAL if is_hl else B_DATA)
        for col, formula in [(3, f_25), (4, f_ltm), (5, f_26), (6, f_27), (7, f_29), (8, f_31)]:
            set_cell(ws_sc, r, col, formula if formula else "-", fmt=fmt_v if formula else None, font=ft_v if formula else F_ITAL, align=AL_RIGHT if formula else AL_CENTER, fill=fl, border=B_TOTAL if is_hl else B_DATA)
        set_cell(ws_sc, r, 9, f_cagr, fmt=fmt_c, font=F_FORM_B if is_hl else F_FORM, fill=fl, border=B_TOTAL if is_hl else B_DATA)
        set_cell(ws_sc, r, 10, '=CHOOSE(Case,"Bear Case Active","Base Case Active","Bull Case Active")', font=F_ITAL, align=AL_CENTER, fill=fl, border=B_TOTAL if is_hl else B_DATA)
        ws_sc.row_dimensions[r].height = 19

    configure_print(ws_sc, [38, 10, 12, 12, 12, 12, 12, 12, 12, 48], "C9")

    # =========================================================================
    # TAB 1: REVENUE MODEL
    # =========================================================================
    style_banner(ws_rev, 13,
        "MSCI INC. (NYSE: MSCI) — REVENUE MODEL (BY SEGMENT, TYPE & GEOGRAPHY)",
        "DRAFT — FOR INTERNAL ANALYST REVIEW ONLY | USD Millions | Historicals: FY2023 & FY2025 10-K, Q3 2026 10-Q | Projections Driven by Active Scenarios Case")
    style_col_headers(ws_rev, 4, YEARS_HDR)

    # Section A: Revenue by Segment & Type
    style_section(ws_rev, 5, 13, "A. OPERATING REVENUES BY SEGMENT & REVENUE TYPE ($M)")

    # Historicals [FY22, FY23, FY24, FY25, LTM Q3 26]
    # Verified exact from FY2023 10-K, FY2025 10-K, Q3 2026 10-Q:
    rev_hist = {
        "idx_rec": [723.5, 807.2, 882.4, 957.9, 1033.1],
        "idx_abf": [528.9, 591.2, 657.5, 770.7,  915.9],
        "idx_nr":  [ 50.8,  53.4,  56.3,  58.2,   70.0],
        "ana_rec": [562.2, 600.8, 658.6, 697.5,  736.9],
        "ana_nr":  [ 13.9,  15.2,  16.5,  16.9,   15.8],
        "sc_rec":  [222.8, 280.1, 318.8, 346.4,  361.6],
        "sc_nr":   [  5.5,   7.5,   7.8,   7.5,    6.2],
        "pa_rec":  [137.4, 170.2, 254.6, 276.9,  289.9],
        "pa_nr":   [  3.6,   3.4,   3.7,   2.4,    2.9],
    }

    # Helper to write segment revenue rows with dynamic FY26E-FY31E formulas linked to Scenarios!
    # Row layout on Revenue Model:
    # 6: Index - Recurring Subscriptions
    # 7: Index - Asset-Based Fees (ABF)
    # 8: Index - Non-Recurring
    # 9: Total Index Revenue
    # 10: Index YoY Growth (%)
    # 11: Analytics - Recurring Subscriptions
    # 12: Analytics - Non-Recurring
    # 13: Total Analytics Revenue
    # 14: Analytics YoY Growth (%)
    # 15: Sustainability & Climate - Recurring
    # 16: Sustainability & Climate - Non-Recurring
    # 17: Total Sustainability & Climate Revenue
    # 18: S&C YoY Growth (%)
    # 19: All Other - Private Assets - Recurring
    # 20: All Other - Private Assets - Non-Recurring
    # 21: Total Private Assets Revenue
    # 22: Private Assets YoY Growth (%)
    # 23: TOTAL OPERATING REVENUES
    # 24: Total YoY Revenue Growth (%)

    def write_rev_line(row, label, hist_vals, sc_row, fy26_sc_col="C", is_abf=False, step_profile=None):
        set_cell(ws_rev, row, 1, label, font=F_LABEL, align=AL_LEFT, border=B_DATA)
        set_cell(ws_rev, row, 2, "$M", font=F_ITAL, align=AL_CENTER, border=B_DATA)
        for i, v in enumerate(hist_vals):
            src_note = "SEC FY23/FY25 10-K & Q3 26 10-Q" if i < 4 else "LTM Q3 26 = FY25 + 9M26 - 9M25 (Q3 26 10-Q)"
            set_cell(ws_rev, row, 3 + i, v, fmt=FMT_CURR, font=F_INPUT, border=B_DATA, comment=src_note)
        # Col H (8) = FY2026E grows from FY2025A (Col F = 6) using Scenarios!C{sc_row}
        set_cell(ws_rev, row, 8, f"=F{row}*(1+Scenarios!${fy26_sc_col}${sc_row})", fmt=FMT_CURR, font=F_FORM, border=B_DATA)
        # Cols I..M (9..13) = FY2027E..FY2031E grow from prior col
        # step_profile gives offsets from Scenarios!$G${sc_row} for Yr1..Yr5
        if step_profile is None:
            step_profile = [0.005, 0.002, 0.0, -0.005, -0.010]
        for idx_y, col in enumerate(range(9, 14)):
            prev_l = get_column_letter(col - 1)
            off = step_profile[idx_y]
            if is_abf and idx_y == 0:
                # Include Bear Case Yr1 ABF drawdown shock Scenarios!$G$28
                f_str = f"={prev_l}{row}*(1+Scenarios!$G${sc_row}+{off}+Scenarios!$G$28)"
            else:
                sign = f"+{off}" if off > 0 else (f"{off}" if off < 0 else "")
                f_str = f"={prev_l}{row}*(1+Scenarios!$G${sc_row}{sign})"
            set_cell(ws_rev, row, col, f_str, fmt=FMT_CURR, font=F_FORM, border=B_DATA)
        ws_rev.row_dimensions[row].height = 18

    write_rev_line(6,  "  Index — Recurring Subscriptions", rev_hist["idx_rec"], 9,  step_profile=[0.005, 0.002, 0.0, -0.005, -0.010])
    write_rev_line(7,  "  Index — Asset-Based Fees (ABF)",  rev_hist["idx_abf"], 10, is_abf=True, step_profile=[0.020, 0.010, 0.0, -0.008, -0.015])
    write_rev_line(8,  "  Index — Non-Recurring",           rev_hist["idx_nr"],  11, step_profile=[0.0, 0.0, 0.0, 0.0, 0.0])

    # Row 9: Total Index
    set_cell(ws_rev, 9, 1, "Total Index Segment", font=F_LABEL_B, align=AL_LEFT, fill=FILL_TOTAL, border=B_SUBTOT)
    set_cell(ws_rev, 9, 2, "$M", font=F_ITAL, align=AL_CENTER, fill=FILL_TOTAL, border=B_SUBTOT)
    for col in range(3, 14):
        cl = get_column_letter(col)
        set_cell(ws_rev, 9, col, f"=SUM({cl}6:{cl}8)", fmt=FMT_CURR, font=F_FORM_B, fill=FILL_TOTAL, border=B_SUBTOT)
    # Row 10: Index YoY
    set_cell(ws_rev, 10, 1, "  Index YoY Growth (%)", font=F_ITAL, align=AL_LEFT)
    set_cell(ws_rev, 10, 2, "%", font=F_ITAL, align=AL_CENTER)
    set_cell(ws_rev, 10, 3, "-", font=F_ITAL, align=AL_CENTER)
    for col in range(4, 14):
        cl = get_column_letter(col)
        # Note: FY26E (col 8) YoY is vs FY25A (col 6), LTM (col 7) YoY vs FY25A (col 6)
        ref_col = "F" if col in (7, 8) else get_column_letter(col - 1)
        set_cell(ws_rev, 10, col, f"=IFERROR({cl}9/{ref_col}9-1,0)", fmt=FMT_PCT, font=F_ITAL)

    write_rev_line(11, "  Analytics — Recurring Subscriptions", rev_hist["ana_rec"], 12, step_profile=[0.005, 0.002, 0.0, -0.003, -0.005])
    write_rev_line(12, "  Analytics — Non-Recurring",           rev_hist["ana_nr"],  11, step_profile=[0.0, 0.0, 0.0, 0.0, 0.0])
    set_cell(ws_rev, 13, 1, "Total Analytics Segment", font=F_LABEL_B, align=AL_LEFT, fill=FILL_TOTAL, border=B_SUBTOT)
    set_cell(ws_rev, 13, 2, "$M", font=F_ITAL, align=AL_CENTER, fill=FILL_TOTAL, border=B_SUBTOT)
    for col in range(3, 14):
        cl = get_column_letter(col)
        set_cell(ws_rev, 13, col, f"=SUM({cl}11:{cl}12)", fmt=FMT_CURR, font=F_FORM_B, fill=FILL_TOTAL, border=B_SUBTOT)
    set_cell(ws_rev, 14, 1, "  Analytics YoY Growth (%)", font=F_ITAL, align=AL_LEFT)
    set_cell(ws_rev, 14, 2, "%", font=F_ITAL, align=AL_CENTER)
    set_cell(ws_rev, 14, 3, "-", font=F_ITAL, align=AL_CENTER)
    for col in range(4, 14):
        cl = get_column_letter(col)
        ref_col = "F" if col in (7, 8) else get_column_letter(col - 1)
        set_cell(ws_rev, 14, col, f"=IFERROR({cl}13/{ref_col}13-1,0)", fmt=FMT_PCT, font=F_ITAL)

    write_rev_line(15, "  Sustainability & Climate — Recurring",     rev_hist["sc_rec"], 13, step_profile=[0.005, 0.003, 0.0, -0.003, -0.005])
    write_rev_line(16, "  Sustainability & Climate — Non-Recurring", rev_hist["sc_nr"],  11, step_profile=[0.0, 0.0, 0.0, 0.0, 0.0])
    set_cell(ws_rev, 17, 1, "Total Sustainability & Climate Segment", font=F_LABEL_B, align=AL_LEFT, fill=FILL_TOTAL, border=B_SUBTOT)
    set_cell(ws_rev, 17, 2, "$M", font=F_ITAL, align=AL_CENTER, fill=FILL_TOTAL, border=B_SUBTOT)
    for col in range(3, 14):
        cl = get_column_letter(col)
        set_cell(ws_rev, 17, col, f"=SUM({cl}15:{cl}16)", fmt=FMT_CURR, font=F_FORM_B, fill=FILL_TOTAL, border=B_SUBTOT)
    set_cell(ws_rev, 18, 1, "  S&C YoY Growth (%)", font=F_ITAL, align=AL_LEFT)
    set_cell(ws_rev, 18, 2, "%", font=F_ITAL, align=AL_CENTER)
    set_cell(ws_rev, 18, 3, "-", font=F_ITAL, align=AL_CENTER)
    for col in range(4, 14):
        cl = get_column_letter(col)
        ref_col = "F" if col in (7, 8) else get_column_letter(col - 1)
        set_cell(ws_rev, 18, col, f"=IFERROR({cl}17/{ref_col}17-1,0)", fmt=FMT_PCT, font=F_ITAL)

    write_rev_line(19, "  All Other — Private Assets — Recurring",     rev_hist["pa_rec"], 14, step_profile=[0.005, 0.003, 0.0, -0.003, -0.005])
    write_rev_line(20, "  All Other — Private Assets — Non-Recurring", rev_hist["pa_nr"],  11, step_profile=[0.0, 0.0, 0.0, 0.0, 0.0])
    set_cell(ws_rev, 21, 1, "Total All Other — Private Assets Segment", font=F_LABEL_B, align=AL_LEFT, fill=FILL_TOTAL, border=B_SUBTOT)
    set_cell(ws_rev, 21, 2, "$M", font=F_ITAL, align=AL_CENTER, fill=FILL_TOTAL, border=B_SUBTOT)
    for col in range(3, 14):
        cl = get_column_letter(col)
        set_cell(ws_rev, 21, col, f"=SUM({cl}19:{cl}20)", fmt=FMT_CURR, font=F_FORM_B, fill=FILL_TOTAL, border=B_SUBTOT)
    set_cell(ws_rev, 22, 1, "  Private Assets YoY Growth (%)", font=F_ITAL, align=AL_LEFT)
    set_cell(ws_rev, 22, 2, "%", font=F_ITAL, align=AL_CENTER)
    set_cell(ws_rev, 22, 3, "-", font=F_ITAL, align=AL_CENTER)
    for col in range(4, 14):
        cl = get_column_letter(col)
        ref_col = "F" if col in (7, 8) else get_column_letter(col - 1)
        set_cell(ws_rev, 22, col, f"=IFERROR({cl}21/{ref_col}21-1,0)", fmt=FMT_PCT, font=F_ITAL)

    # Row 23: Total Operating Revenues
    set_cell(ws_rev, 23, 1, "TOTAL OPERATING REVENUES", font=F_LABEL_B, align=AL_LEFT, fill=FILL_KEY, border=B_TOTAL)
    set_cell(ws_rev, 23, 2, "$M", font=F_LABEL_B, align=AL_CENTER, fill=FILL_KEY, border=B_TOTAL)
    for col in range(3, 14):
        cl = get_column_letter(col)
        set_cell(ws_rev, 23, col, f"={cl}9+{cl}13+{cl}17+{cl}21", fmt=FMT_CURR, font=F_FORM_B, fill=FILL_KEY, border=B_TOTAL)
    set_cell(ws_rev, 24, 1, "Consolidated YoY Revenue Growth (%)", font=F_LABEL_B, align=AL_LEFT)
    set_cell(ws_rev, 24, 2, "%", font=F_ITAL, align=AL_CENTER)
    set_cell(ws_rev, 24, 3, "-", font=F_ITAL, align=AL_CENTER)
    for col in range(4, 14):
        cl = get_column_letter(col)
        ref_col = "F" if col in (7, 8) else get_column_letter(col - 1)
        set_cell(ws_rev, 24, col, f"=IFERROR({cl}23/{ref_col}23-1,0)", fmt=FMT_PCT, font=F_FORM_B)

    # Section B: Revenue Summary by Type (Recurring vs ABF vs Non-Recurring)
    style_section(ws_rev, 26, 13, "B. CONSOLIDATED REVENUE BY TYPE & MIX (%)")
    for r, lbl, f_tpl in [
        (27, "Total Recurring Subscriptions", "={c}6+{c}11+{c}15+{c}19"),
        (28, "Total Asset-Based Fees (ABF)",  "={c}7"),
        (29, "Total Non-Recurring Revenues",  "={c}8+{c}12+{c}16+{c}20"),
        (30, "Check: Sum by Type vs Total (Must = 0)", "=SUM({c}27:{c}29)-{c}23"),
        (31, "Recurring Subscriptions % of Total", "={c}27/{c}23"),
        (32, "Asset-Based Fees % of Total",        "={c}28/{c}23"),
    ]:
        is_chk = (r == 30)
        is_pct = (r >= 31)
        set_cell(ws_rev, r, 1, lbl, font=F_LABEL_B if is_chk else F_LABEL, align=AL_LEFT, fill=FILL_GREEN if is_chk else None, border=B_DATA)
        set_cell(ws_rev, r, 2, "$M" if not is_pct else "%", font=F_ITAL, align=AL_CENTER, fill=FILL_GREEN if is_chk else None, border=B_DATA)
        for col in range(3, 14):
            cl = get_column_letter(col)
            set_cell(ws_rev, r, col, f_tpl.format(c=cl), fmt=FMT_PCT if is_pct else FMT_CURR, font=F_FORM_B if is_chk else F_FORM, fill=FILL_GREEN if is_chk else None, border=B_DATA)

    # Section C: Geographic Revenue Breakdown (Verified FY2022-FY2025 from 10-K Note 13; LTM & Projected via mix shares)
    style_section(ws_rev, 34, 13, "C. GEOGRAPHIC REVENUE DISAGGREGATION ($M & RECONCILIATION)")
    geo_hist = {
        "amer": [1030.5, 1156.0, 1297.9, 1408.1],
        "emea": [ 863.2,  977.1, 1111.8, 1242.0],
        "apac": [ 354.9,  395.9,  446.5,  484.3],
    }
    # Rows 35-38: Americas, EMEA, Asia & Australia, Total Geographic Check
    # Americas share ~44.9%, EMEA ~39.6%, APAC ~15.5% (shifting slightly toward EMEA/APAC +0.1%/yr in forecast)
    for r, lbl, key, share_list in [
        (35, "Americas (US & Other Americas)",       "amer", [0.448, 0.448, 0.446, 0.444, 0.442, 0.440, 0.438]),
        (36, "EMEA (UK & Continental Europe / MEA)", "emea", [0.397, 0.397, 0.398, 0.399, 0.400, 0.401, 0.402]),
        (37, "Asia & Australia (Japan & APAC)",      "apac", None), # Residual = Total - Americas - EMEA for exact 0 check!
    ]:
        set_cell(ws_rev, r, 1, lbl, font=F_LABEL, align=AL_LEFT, border=B_DATA)
        set_cell(ws_rev, r, 2, "$M", font=F_ITAL, align=AL_CENTER, border=B_DATA)
        for i, v in enumerate(geo_hist[key]):
            set_cell(ws_rev, r, 3 + i, v, fmt=FMT_CURR, font=F_INPUT, border=B_DATA, comment="SEC FY2023 & FY2025 Form 10-K Note 13 (Geographic Information)")
        for idx_p, col in enumerate(range(7, 14)):
            cl = get_column_letter(col)
            if share_list is not None:
                set_cell(ws_rev, r, col, f"={cl}23*{share_list[idx_p]}", fmt=FMT_CURR, font=F_FORM, border=B_DATA)
            else:
                set_cell(ws_rev, r, col, f"={cl}23-{cl}35-{cl}36", fmt=FMT_CURR, font=F_FORM, border=B_DATA)

    set_cell(ws_rev, 38, 1, "Total Geographic Revenues", font=F_LABEL_B, align=AL_LEFT, fill=FILL_TOTAL, border=B_SUBTOT)
    set_cell(ws_rev, 38, 2, "$M", font=F_ITAL, align=AL_CENTER, fill=FILL_TOTAL, border=B_SUBTOT)
    for col in range(3, 14):
        cl = get_column_letter(col)
        set_cell(ws_rev, 38, col, f"=SUM({cl}35:{cl}37)", fmt=FMT_CURR, font=F_FORM_B, fill=FILL_TOTAL, border=B_SUBTOT)

    set_cell(ws_rev, 39, 1, "Reconciliation Check: Geographic vs Segment Total (Must = 0)", font=F_LABEL_B, align=AL_LEFT, fill=FILL_GREEN, border=B_TOTAL)
    set_cell(ws_rev, 39, 2, "$M", font=F_ITAL, align=AL_CENTER, fill=FILL_GREEN, border=B_TOTAL)
    for col in range(3, 14):
        cl = get_column_letter(col)
        set_cell(ws_rev, 39, col, f"=ROUND({cl}38-{cl}23,1)", fmt=FMT_CURR, font=F_FORM_B, fill=FILL_GREEN, border=B_TOTAL)

    configure_print(ws_rev, [42, 13] + [12]*11, "C5")

    # =========================================================================
    # TAB 2: INCOME STATEMENT
    # =========================================================================
    style_banner(ws_is, 13,
        "MSCI INC. (NYSE: MSCI) — CONSOLIDATED INCOME STATEMENT (GAAP & NON-GAAP MEMO)",
        "DRAFT — FOR INTERNAL ANALYST REVIEW ONLY | USD Millions (except Per-Share & Share Counts in Millions) | SBC Explicitly Included in GAAP & Adjusted EBITDA")
    style_col_headers(ws_is, 4, YEARS_HDR)
    style_section(ws_is, 5, 13, "CONSOLIDATED STATEMENTS OF INCOME (US GAAP)")

    # Row map on Income Statement:
    # 6: Operating Revenues (linked to Revenue Model!row 23)
    # 7: Revenue YoY Growth (%)
    # 8: Cost of Revenues (excl. D&A)
    # 9: Gross Profit (excl. D&A)
    # 10: Gross Margin (excl. D&A) %
    # 11: Selling & Marketing
    # 12: Research & Development
    # 13: General & Administrative
    # 14: Amortization of Intangible Assets
    # 15: Depreciation of PP&E
    # 16: Total Operating Expenses
    # 17: GAAP Operating Income (EBIT)
    # 18: GAAP Operating Margin (%)
    # 19: GAAP EBITDA (EBIT + D&A)
    # 20: GAAP EBITDA Margin (%)
    # 21: Interest Expense (on Beginning Debt to prevent circularity)
    # 22: Interest Income & Other (Net)
    # 23: Pre-Tax Income (EBT)
    # 24: Income Tax Provision
    # 25: Effective Tax Rate (%)
    # 26: GAAP Net Income
    # 27: GAAP Net Margin (%)
    # 28: Diluted Weighted-Average Shares (M)
    # 29: GAAP Diluted EPS ($/sh)
    # 30: Dividends Per Share ($/sh)
    # --- Memo / Non-GAAP Reconciliation (explicitly separated!) ---
    # 32: Stock-Based Compensation (embedded in OpEx above)
    # 33: M&A Integration / Non-Operating Adjustments
    # 34: Non-GAAP Adjusted EBITDA (MSCI definition — DOES NOT add back SBC)
    # 35: Non-GAAP Adjusted EBITDA Margin (%)
    # 36: Non-GAAP Adjusted Diluted EPS (ex-acq intangibles amort & discrete tax)

    # Exact historical data [FY22, FY23, FY24, FY25, LTM Q3 26]
    is_hist = {
        "cor":   [404.3, 446.6, 514.4, 550.4, 587.3],
        "sm":    [264.6, 276.2, 291.2, 319.8, 346.3],
        "rd":    [107.2, 132.1, 158.7, 177.6, 184.3],
        "ga":    [146.9, 154.0, 182.3, 180.2, 206.4],
        "amort": [ 91.1, 114.4, 164.0, 169.5, 171.8],
        "depr":  [ 26.9,  21.0,  17.0,  23.4,  26.1],
        "intx":  [-168.5,-179.9,-185.5,-209.9,-285.5], # interest expense (negative); LTM exact FY25+9M26-9M25
        "oth":   [   4.7, 164.4,  13.1,  -9.4,   9.2], # interest income & other (FY23 includes $143.0M Burgiss remeasurement gain)
        "tax":   [173.3, 220.5, 247.0, 292.0, 250.2],  # LTM tax = FY25 292.0 + 9M26 135.4 - 9M25 177.2 = 250.2 (incl. $88M Q1 26 discrete benefit)
        "shs":   [ 81.22, 79.84, 78.96, 76.64, 73.25], # diluted shares (LTM weighted avg)
        "dps":   [  4.58,  5.52,  6.40,  7.20,  7.95], # dividends per share declared/paid
        "sbc":   [ 58.1,  71.7,  95.2, 111.3, 126.1],  # embedded in OpEx
        "adj":   [  4.1,   3.0,   7.0,   0.0,   2.0],  # M&A integration / impairment
    }

    # Row 6: Revenue (green cross-sheet link)
    set_cell(ws_is, 6, 1, "Operating Revenues", font=F_LABEL_B, align=AL_LEFT, fill=FILL_TOTAL, border=B_SUBTOT)
    set_cell(ws_is, 6, 2, "$M", font=F_ITAL, align=AL_CENTER, fill=FILL_TOTAL, border=B_SUBTOT)
    for col in range(3, 14):
        cl = get_column_letter(col)
        set_cell(ws_is, 6, col, f"='Revenue Model'!{cl}23", fmt=FMT_CURR, font=F_LINK_B, fill=FILL_TOTAL, border=B_SUBTOT)

    # Row 7: YoY Growth
    set_cell(ws_is, 7, 1, "  YoY Growth (%)", font=F_ITAL, align=AL_LEFT)
    set_cell(ws_is, 7, 2, "%", font=F_ITAL, align=AL_CENTER)
    set_cell(ws_is, 7, 3, "-", font=F_ITAL, align=AL_CENTER)
    for col in range(4, 14):
        cl = get_column_letter(col)
        ref = "F" if col in (7, 8) else get_column_letter(col - 1)
        set_cell(ws_is, 7, col, f"=IFERROR({cl}6/{ref}6-1,0)", fmt=FMT_PCT, font=F_ITAL)

    # OpEx helper for rows 8, 11, 12, 13
    def write_opex_row(row, label, key, sc_row, step_arr):
        set_cell(ws_is, row, 1, label, font=F_LABEL, align=AL_LEFT, border=B_DATA)
        set_cell(ws_is, row, 2, "$M", font=F_ITAL, align=AL_CENTER, border=B_DATA)
        for i, v in enumerate(is_hist[key]):
            set_cell(ws_is, row, 3 + i, v, fmt=FMT_CURR, font=F_INPUT, border=B_DATA, comment="SEC FY23/FY25 10-K & Q3 26 10-Q")
        # FY26E (col 8)
        set_cell(ws_is, row, 8, f"=H6*Scenarios!$C${sc_row}", fmt=FMT_CURR, font=F_FORM, border=B_DATA)
        # FY27E-FY31E (cols 9..13)
        for idx_y, col in enumerate(range(9, 14)):
            cl = get_column_letter(col)
            off = step_arr[idx_y]
            sign = f"+{off}" if off > 0 else (f"{off}" if off < 0 else "")
            set_cell(ws_is, row, col, f"={cl}6*(Scenarios!$G${sc_row}{sign})", fmt=FMT_CURR, font=F_FORM, border=B_DATA)

    write_opex_row(8, "Cost of Revenues (excl. D&A)", "cor", 15, [0.002, 0.001, 0.0, -0.001, -0.002])

    # Row 9 & 10: Gross Profit & Margin (excl. D&A)
    set_cell(ws_is, 9, 1, "Gross Profit (excl. D&A)", font=F_LABEL_B, align=AL_LEFT, fill=FILL_TOTAL, border=B_SUBTOT)
    set_cell(ws_is, 9, 2, "$M", font=F_ITAL, align=AL_CENTER, fill=FILL_TOTAL, border=B_SUBTOT)
    set_cell(ws_is, 10, 1, "  Gross Margin (excl. D&A) (%)", font=F_ITAL, align=AL_LEFT)
    set_cell(ws_is, 10, 2, "%", font=F_ITAL, align=AL_CENTER)
    for col in range(3, 14):
        cl = get_column_letter(col)
        set_cell(ws_is, 9, col, f"={cl}6-{cl}8", fmt=FMT_CURR, font=F_FORM_B, fill=FILL_TOTAL, border=B_SUBTOT)
        set_cell(ws_is, 10, col, f"=IFERROR({cl}9/{cl}6,0)", fmt=FMT_PCT, font=F_ITAL)

    write_opex_row(11, "Selling & Marketing", "sm", 16, [0.0, 0.0, 0.0, 0.0, 0.0])
    write_opex_row(12, "Research & Development", "rd", 17, [0.001, 0.0005, 0.0, -0.0005, -0.001])
    write_opex_row(13, "General & Administrative", "ga", 18, [0.001, 0.0, -0.0005, -0.001, -0.002])

    # Rows 14 & 15: Amortization (86% of total D&A) & Depreciation (14% of total D&A)
    set_cell(ws_is, 14, 1, "Amortization of Intangible Assets", font=F_LABEL, align=AL_LEFT, border=B_DATA)
    set_cell(ws_is, 14, 2, "$M", font=F_ITAL, align=AL_CENTER, border=B_DATA)
    set_cell(ws_is, 15, 1, "Depreciation of PP&E", font=F_LABEL, align=AL_LEFT, border=B_DATA)
    set_cell(ws_is, 15, 2, "$M", font=F_ITAL, align=AL_CENTER, border=B_DATA)
    for i in range(5):
        set_cell(ws_is, 14, 3 + i, is_hist["amort"][i], fmt=FMT_CURR, font=F_INPUT, border=B_DATA, comment="SEC FY23/FY25 10-K & Q3 26 10-Q")
        set_cell(ws_is, 15, 3 + i, is_hist["depr"][i],  fmt=FMT_CURR, font=F_INPUT, border=B_DATA, comment="SEC FY23/FY25 10-K & Q3 26 10-Q")
    # FY26E: 86% Amort, 14% Depr of Scenarios!$C$19 * Rev
    set_cell(ws_is, 14, 8, "=H6*Scenarios!$C$19*0.86", fmt=FMT_CURR, font=F_FORM, border=B_DATA)
    set_cell(ws_is, 15, 8, "=H6*Scenarios!$C$19*0.14", fmt=FMT_CURR, font=F_FORM, border=B_DATA)
    for idx_y, col in enumerate(range(9, 14)):
        cl = get_column_letter(col)
        off = [0.001, 0.0005, 0.0, -0.0005, -0.001][idx_y]
        sign = f"+{off}" if off > 0 else (f"{off}" if off < 0 else "")
        set_cell(ws_is, 14, col, f"={cl}6*(Scenarios!$G$19{sign})*0.85", fmt=FMT_CURR, font=F_FORM, border=B_DATA)
        set_cell(ws_is, 15, col, f"={cl}6*(Scenarios!$G$19{sign})*0.15", fmt=FMT_CURR, font=F_FORM, border=B_DATA)

    # Row 16: Total Operating Expenses
    set_cell(ws_is, 16, 1, "Total Operating Expenses", font=F_LABEL_B, align=AL_LEFT, fill=FILL_TOTAL, border=B_SUBTOT)
    set_cell(ws_is, 16, 2, "$M", font=F_ITAL, align=AL_CENTER, fill=FILL_TOTAL, border=B_SUBTOT)
    for col in range(3, 14):
        cl = get_column_letter(col)
        set_cell(ws_is, 16, col, f"={cl}8+SUM({cl}11:{cl}15)", fmt=FMT_CURR, font=F_FORM_B, fill=FILL_TOTAL, border=B_SUBTOT)

    # Row 17 & 18: GAAP Operating Income (EBIT) & Margin
    set_cell(ws_is, 17, 1, "GAAP Operating Income (EBIT)", font=F_LABEL_B, align=AL_LEFT, fill=FILL_KEY, border=B_SUBTOT)
    set_cell(ws_is, 17, 2, "$M", font=F_LABEL_B, align=AL_CENTER, fill=FILL_KEY, border=B_SUBTOT)
    set_cell(ws_is, 18, 1, "  GAAP Operating Margin (%)", font=F_LABEL_B, align=AL_LEFT)
    set_cell(ws_is, 18, 2, "%", font=F_ITAL, align=AL_CENTER)
    for col in range(3, 14):
        cl = get_column_letter(col)
        set_cell(ws_is, 17, col, f"={cl}6-{cl}16", fmt=FMT_CURR, font=F_FORM_B, fill=FILL_KEY, border=B_SUBTOT)
        set_cell(ws_is, 18, col, f"=IFERROR({cl}17/{cl}6,0)", fmt=FMT_PCT, font=F_FORM_B)

    # Row 19 & 20: GAAP EBITDA & Margin
    set_cell(ws_is, 19, 1, "GAAP EBITDA (EBIT + D&A)", font=F_LABEL_B, align=AL_LEFT, fill=FILL_TOTAL, border=B_SUBTOT)
    set_cell(ws_is, 19, 2, "$M", font=F_ITAL, align=AL_CENTER, fill=FILL_TOTAL, border=B_SUBTOT)
    set_cell(ws_is, 20, 1, "  GAAP EBITDA Margin (%)", font=F_ITAL, align=AL_LEFT)
    set_cell(ws_is, 20, 2, "%", font=F_ITAL, align=AL_CENTER)
    for col in range(3, 14):
        cl = get_column_letter(col)
        set_cell(ws_is, 19, col, f"={cl}17+{cl}14+{cl}15", fmt=FMT_CURR, font=F_FORM_B, fill=FILL_TOTAL, border=B_SUBTOT)
        set_cell(ws_is, 20, col, f"=IFERROR({cl}19/{cl}6,0)", fmt=FMT_PCT, font=F_ITAL)

    # Row 21 & 22: Interest Expense & Interest Income/Other
    # Interest expense uses BEGINNING debt balance on Balance Sheet (Row 18) to avoid circularity!
    # Blended coupon: ~4.35% in FY26E (2025/2026 notes + revolver = ~$289M matching guidance $288-$291M), stepping up slightly to 4.50%/4.65% in FY29-31 as 2029/2030 notes refinance!
    set_cell(ws_is, 21, 1, "Interest Expense", font=F_LABEL, align=AL_LEFT, border=B_DATA)
    set_cell(ws_is, 21, 2, "$M", font=F_ITAL, align=AL_CENTER, border=B_DATA)
    set_cell(ws_is, 22, 1, "Interest Income & Other, Net", font=F_LABEL, align=AL_LEFT, border=B_DATA)
    set_cell(ws_is, 22, 2, "$M", font=F_ITAL, align=AL_CENTER, border=B_DATA)
    for i in range(5):
        set_cell(ws_is, 21, 3 + i, is_hist["intx"][i], fmt=FMT_CURR, font=F_INPUT, border=B_DATA, comment="SEC 10-K/10-Q Interest Expense")
        set_cell(ws_is, 22, 3 + i, is_hist["oth"][i],  fmt=FMT_CURR, font=F_INPUT, border=B_DATA, comment="SEC 10-K/10-Q Interest Income & Other (FY23 incl. $143.0M Burgiss gain)")
    # FY26E (col 8): beginning FY25A debt (BS!F18) + revolver draw -> guidance $289.5M; link to BS!G18 (Q3 26 actual debt) * 4.31% = $289.5M!
    # FY27E-FY31E (cols 9..13): prior year-end debt BS!{prev}18 * effective rate [4.35%, 4.35%, 4.55%, 4.75%, 4.95%]
    set_cell(ws_is, 21, 8, "=-'Balance Sheet'!G18*0.0431", fmt=FMT_CURR, font=F_FORM, border=B_DATA, comment="FY26E guided $288-$291M (Oct 20, 2026 release); linked to Q3 26 carrying debt.")
    int_rates = [0.0435, 0.0435, 0.0455, 0.0475, 0.0495]
    for idx_y, col in enumerate(range(9, 14)):
        prev_l = get_column_letter(col - 1)
        set_cell(ws_is, 21, col, f"=-'Balance Sheet'!{prev_l}18*{int_rates[idx_y]}", fmt=FMT_CURR, font=F_FORM, border=B_DATA)
    # Interest income on beginning cash (BS!row 6) at 3.5% yield
    set_cell(ws_is, 22, 8, "='Balance Sheet'!F6*0.025", fmt=FMT_CURR, font=F_FORM, border=B_DATA)
    for col in range(9, 14):
        prev_l = get_column_letter(col - 1)
        set_cell(ws_is, 22, col, f"='Balance Sheet'!{prev_l}6*0.035", fmt=FMT_CURR, font=F_FORM, border=B_DATA)

    # Row 23: Pre-Tax Income (EBT)
    set_cell(ws_is, 23, 1, "Income Before Provision for Income Taxes (EBT)", font=F_LABEL_B, align=AL_LEFT, fill=FILL_TOTAL, border=B_SUBTOT)
    set_cell(ws_is, 23, 2, "$M", font=F_ITAL, align=AL_CENTER, fill=FILL_TOTAL, border=B_SUBTOT)
    for col in range(3, 14):
        cl = get_column_letter(col)
        set_cell(ws_is, 23, col, f"={cl}17+{cl}21+{cl}22", fmt=FMT_CURR, font=F_FORM_B, fill=FILL_TOTAL, border=B_SUBTOT)

    # Row 24 & 25: Income Taxes & ETR
    set_cell(ws_is, 24, 1, "Provision for Income Taxes", font=F_LABEL, align=AL_LEFT, border=B_DATA)
    set_cell(ws_is, 24, 2, "$M", font=F_ITAL, align=AL_CENTER, border=B_DATA)
    set_cell(ws_is, 25, 1, "  Effective Tax Rate (%)", font=F_ITAL, align=AL_LEFT)
    set_cell(ws_is, 25, 2, "%", font=F_ITAL, align=AL_CENTER)
    for i in range(5):
        set_cell(ws_is, 24, 3 + i, is_hist["tax"][i], fmt=FMT_CURR, font=F_INPUT, border=B_DATA, comment="SEC 10-K/10-Q Tax Provision (LTM incl. $88M Q1 26 discrete restructuring benefit)")
    set_cell(ws_is, 24, 8, "=H23*Scenarios!$C$21", fmt=FMT_CURR, font=F_FORM, border=B_DATA)
    for col in range(9, 14):
        cl = get_column_letter(col)
        set_cell(ws_is, 24, col, f"={cl}23*Scenarios!$G$21", fmt=FMT_CURR, font=F_FORM, border=B_DATA)
    for col in range(3, 14):
        cl = get_column_letter(col)
        set_cell(ws_is, 25, col, f"=IFERROR({cl}24/{cl}23,0)", fmt=FMT_PCT, font=F_ITAL)

    # Row 26 & 27: GAAP Net Income & Margin
    set_cell(ws_is, 26, 1, "GAAP Net Income", font=F_LABEL_B, align=AL_LEFT, fill=FILL_KEY, border=B_TOTAL)
    set_cell(ws_is, 26, 2, "$M", font=F_LABEL_B, align=AL_CENTER, fill=FILL_KEY, border=B_TOTAL)
    set_cell(ws_is, 27, 1, "  GAAP Net Margin (%)", font=F_ITAL, align=AL_LEFT)
    set_cell(ws_is, 27, 2, "%", font=F_ITAL, align=AL_CENTER)
    for col in range(3, 14):
        cl = get_column_letter(col)
        set_cell(ws_is, 26, col, f"={cl}23-{cl}24", fmt=FMT_CURR, font=F_FORM_B, fill=FILL_KEY, border=B_TOTAL)
        set_cell(ws_is, 27, col, f"=IFERROR({cl}26/{cl}6,0)", fmt=FMT_PCT, font=F_ITAL)

    # Row 28 & 29 & 30: Diluted Shares, GAAP Diluted EPS, DPS
    set_cell(ws_is, 28, 1, "Weighted-Average Diluted Shares", font=F_LABEL, align=AL_LEFT, border=B_DATA)
    set_cell(ws_is, 28, 2, "M shs", font=F_ITAL, align=AL_CENTER, border=B_DATA)
    set_cell(ws_is, 29, 1, "GAAP Diluted Earnings Per Share (EPS)", font=F_LABEL_B, align=AL_LEFT, fill=FILL_KEY, border=B_TOTAL)
    set_cell(ws_is, 29, 2, "$/sh", font=F_LABEL_B, align=AL_CENTER, fill=FILL_KEY, border=B_TOTAL)
    set_cell(ws_is, 30, 1, "Dividends Per Share (Annualized)", font=F_LABEL, align=AL_LEFT, border=B_DATA)
    set_cell(ws_is, 30, 2, "$/sh", font=F_ITAL, align=AL_CENTER, border=B_DATA)
    for i in range(5):
        set_cell(ws_is, 28, 3 + i, is_hist["shs"][i], fmt=FMT_SHS, font=F_INPUT, border=B_DATA, comment="SEC 10-K/10-Q Diluted Shares")
        set_cell(ws_is, 30, 3 + i, is_hist["dps"][i], fmt=FMT_PRICE, font=F_INPUT, border=B_DATA, comment="SEC 10-K/10-Q Dividends Declared per Share")
    # Forecast diluted shares: FY26E = 72.70M (9M26 actual 72.8M, Q3 72.3M -> FY avg 72.65M); FY27E-31E shrink dynamically via Buybacks / Assumed Repurchase Price (+0.20M annual RSU dilution)
    set_cell(ws_is, 28, 8, 72.65, fmt=FMT_SHS, font=F_INPUT, border=B_DATA, comment="9M26 diluted avg 72.8M, Q3 72.3M; FY26E avg 72.65M [ASSUMPTION]")
    for idx_y, col in enumerate(range(9, 14)):
        prev_l = get_column_letter(col - 1)
        cl = get_column_letter(col)
        # Repurchase price grows 8% YoY from $637.41 so share retirement is realistic and non-circular
        rep_px = round(637.41 * (1.08 ** (idx_y + 1)), 2)
        set_cell(ws_is, 28, col, f"={prev_l}28-ABS('Cash Flow Statement'!{cl}27)/{rep_px}+0.20", fmt=FMT_SHS, font=F_FORM, border=B_DATA)

    # Forecast DPS: FY26E = $8.20 (actual declared $2.05/qtr); FY27E-31E grow at Scenarios!$G$24
    set_cell(ws_is, 30, 8, 8.20, fmt=FMT_PRICE, font=F_INPUT, border=B_DATA, comment="FY2026 declared quarterly dividend $2.05 x 4 = $8.20/sh (Q3 2026 Release)")
    for col in range(9, 14):
        prev_l = get_column_letter(col - 1)
        set_cell(ws_is, 30, col, f"={prev_l}30*(1+Scenarios!$G$24)", fmt=FMT_PRICE, font=F_FORM, border=B_DATA)

    for col in range(3, 14):
        cl = get_column_letter(col)
        set_cell(ws_is, 29, col, f"=IFERROR({cl}26/{cl}28,0)", fmt=FMT_PRICE, font=F_FORM_B, fill=FILL_KEY, border=B_TOTAL)

    # Section B: Explicit Non-GAAP Reconciliation Memo (Rows 31-37)
    style_section(ws_is, 31, 13, "NON-GAAP RECONCILIATION MEMO (SEPARATED EXPLICITLY FROM US GAAP)")
    set_cell(ws_is, 32, 1, "Stock-Based Compensation (Included in OpEx & Adj. EBITDA)", font=F_LABEL, align=AL_LEFT, border=B_DATA)
    set_cell(ws_is, 32, 2, "$M", font=F_ITAL, align=AL_CENTER, border=B_DATA)
    set_cell(ws_is, 33, 1, "M&A Integration / Impairment Adjustments", font=F_LABEL, align=AL_LEFT, border=B_DATA)
    set_cell(ws_is, 33, 2, "$M", font=F_ITAL, align=AL_CENTER, border=B_DATA)
    set_cell(ws_is, 34, 1, "Non-GAAP Adjusted EBITDA (Excl. D&A & M&A; Incl. SBC)", font=F_LABEL_B, align=AL_LEFT, fill=FILL_TOTAL, border=B_SUBTOT)
    set_cell(ws_is, 34, 2, "$M", font=F_ITAL, align=AL_CENTER, fill=FILL_TOTAL, border=B_SUBTOT)
    set_cell(ws_is, 35, 1, "  Non-GAAP Adjusted EBITDA Margin (%)", font=F_LABEL_B, align=AL_LEFT)
    set_cell(ws_is, 35, 2, "%", font=F_ITAL, align=AL_CENTER)
    set_cell(ws_is, 36, 1, "Non-GAAP Adjusted Net Income (Excl. Acq. Intang. Amort. & Discrete Tax)", font=F_LABEL, align=AL_LEFT, border=B_DATA)
    set_cell(ws_is, 36, 2, "$M", font=F_ITAL, align=AL_CENTER, border=B_DATA)
    set_cell(ws_is, 37, 1, "Non-GAAP Adjusted Diluted EPS", font=F_LABEL_B, align=AL_LEFT, fill=FILL_TOTAL, border=B_TOTAL)
    set_cell(ws_is, 37, 2, "$/sh", font=F_ITAL, align=AL_CENTER, fill=FILL_TOTAL, border=B_TOTAL)

    for i in range(5):
        set_cell(ws_is, 32, 3 + i, is_hist["sbc"][i], fmt=FMT_CURR, font=F_INPUT, border=B_DATA, comment="SEC 10-K/10-Q Cash Flow Statement SBC")
        set_cell(ws_is, 33, 3 + i, is_hist["adj"][i], fmt=FMT_CURR, font=F_INPUT, border=B_DATA, comment="MSCI Earnings Releases M&A integration/impairment add-back")
    set_cell(ws_is, 32, 8, "=H6*Scenarios!$C$20", fmt=FMT_CURR, font=F_FORM, border=B_DATA)
    set_cell(ws_is, 33, 8, 2.0, fmt=FMT_CURR, font=F_INPUT, border=B_DATA, comment="9M26 actual M&A integration adj $2.0M")
    for col in range(9, 14):
        cl = get_column_letter(col)
        set_cell(ws_is, 32, col, f"={cl}6*Scenarios!$G$20", fmt=FMT_CURR, font=F_FORM, border=B_DATA)
        set_cell(ws_is, 33, col, 0.0, fmt=FMT_CURR, font=F_INPUT, border=B_DATA)

    for col in range(3, 14):
        cl = get_column_letter(col)
        set_cell(ws_is, 34, col, f"={cl}19+{cl}33", fmt=FMT_CURR, font=F_FORM_B, fill=FILL_TOTAL, border=B_SUBTOT)
        set_cell(ws_is, 35, col, f"=IFERROR({cl}34/{cl}6,0)", fmt=FMT_PCT, font=F_FORM_B)
        # Adjusted Net Income: GAAP NI + after-tax acquired intangibles amort (~55% of amort) - discrete tax benefit ($88M in LTM & FY26E) - FY23 Burgiss gain ($143M)
        extra = ""
        if col == 4:   extra = "-143.0*(1-0.19)"
        elif col in (7, 8): extra = "-88.0"
        set_cell(ws_is, 36, col, f"={cl}26+({cl}14*0.55+{cl}33)*(1-0.19){extra}", fmt=FMT_CURR, font=F_FORM, border=B_DATA)
        set_cell(ws_is, 37, col, f"=IFERROR({cl}36/{cl}28,0)", fmt=FMT_PRICE, font=F_FORM_B, fill=FILL_TOTAL, border=B_TOTAL)

    configure_print(ws_is, [46, 13] + [12]*11, "C5")

    # =========================================================================
    # TAB 4: BALANCE SHEET (Exact SEC Historicals + Double-Entry Roll-Forwards)
    # =========================================================================
    style_banner(ws_bs, 13,
        "MSCI INC. (NYSE: MSCI) — CONSOLIDATED BALANCE SHEET (ASSETS, LIABILITIES & SHAREHOLDERS' DEFICIT)",
        "DRAFT — FOR INTERNAL ANALYST REVIEW ONLY | USD Millions | Note: Negative Shareholders' Equity Reflects $10.96B Cumulative Share Repurchases")
    style_col_headers(ws_bs, 4, BS_HDR)
    style_section(ws_bs, 5, 13, "ASSETS ($M)")

    # Exact SEC historicals [FY22, FY23, FY24, FY25, Q3 2026A] (in $M, exact 2-decimal precision from 10-K/10-Q!)
    bs_hist = {
        "cash":   [ 993.56,  461.69,  409.35,  515.33,  261.00],
        "ar":     [ 663.24,  839.56,  820.71,  986.71,  860.10],
        "oca":    [  91.17,  116.90,  113.96,  142.73,  177.80], # Prepaid tax + Prepaid & other current
        "ppe":    [  53.85,   55.92,   70.89,   87.30,   99.10],
        "rou":    [ 126.58,  115.24,  119.44,  112.87,  151.40],
        "gw":     [2229.67, 2887.69, 2915.17, 2923.36, 3047.80],
        "intang": [ 558.52,  956.23,  907.61,  832.51,  899.10],
        "onca":   [ 280.95,   84.99,   88.30,  101.66,   99.00], # FY22 incl. $214.39M Burgiss equity method inv + DTA + Other (exact 10-K balance)
        # Liabilities
        "apacc":  [ 367.64,  433.16,  462.23,  597.94,  538.20], # AP + Tax Pay + Accrued Comp + Curr Debt (FY22/23) + Other Accrued
        "defrev": [ 882.89, 1083.86, 1123.42, 1231.78, 1036.70],
        "ltdebt": [4503.23, 4496.83, 4510.82, 6202.29, 6716.90],
        "ltleas": [ 131.58,  120.13,  121.15,  107.53,  149.20],
        "dtl":    [  29.10,   27.03,   47.62,  101.64,   29.70],
        "oncl":   [  91.03,   96.97,  120.19,  115.83,  141.00],
        # Equity (Deficit)
        "csapic": [1517.21, 1589.01, 1685.03, 1803.87, 1920.90], # Common Stock + APIC
        "re":     [3473.19, 4179.68, 4780.30, 5427.60, 6079.40],
        "treas":  [-5938.12,-6447.10,-7334.29,-9834.44,-10958.20],
        "aoci":   [ -60.21,  -61.35,  -71.04,  -51.57,  -58.50],
    }

    # Exact row map on Balance Sheet:
    # 6: Cash & Cash Equivalents
    # 7: Accounts Receivable, Net
    # 8: Prepaid & Other Current Assets
    # 9: Total Current Assets
    # 10: Property, Equipment & Leasehold Improvements, Net
    # 11: Operating Lease Right-of-Use Assets
    # 12: Goodwill
    # 13: Intangible Assets, Net
    # 14: Deferred Tax & Other Non-Current Assets
    # 15: TOTAL ASSETS
    # 17: Accounts Payable & Accrued Liabilities
    # 18: Long-Term Debt (Carrying Value)  <-- WAIT put Current Liab first! Let's order cleanly:
    # 17: Accounts Payable & Accrued Liabilities
    # 18: Deferred Revenue (Current)
    # 19: Total Current Liabilities
    # 20: Long-Term Debt (Carrying Value)  <-- IMPORTANT: update IS row 21 reference to BS row 20!
    # 21: Long-Term Operating Lease Liabilities
    # 22: Deferred Tax Liabilities
    # 23: Other Non-Current Liabilities
    # 24: TOTAL LIABILITIES
    # 26: Common Stock & Additional Paid-in Capital
    # 27: Retained Earnings
    # 28: Treasury Stock, at Cost
    # 29: Accumulated Other Comprehensive Loss
    # 30: TOTAL SHAREHOLDERS' EQUITY (DEFICIT)
    # 31: TOTAL LIABILITIES & SHAREHOLDERS' EQUITY
    # 32: BALANCE SHEET CHECK (Assets - L&E; MUST = 0.0)
    # 33: CASH TIE-OUT CHECK (BS Cash - CF Ending Cash; MUST = 0.0)

    # Fix IS Row 21 debt reference from BS row 18 -> BS row 20 right now!
    ws_is.cell(21, 8).value = "=-'Balance Sheet'!G20*0.0431"
    for idx_y, col in enumerate(range(9, 14)):
        prev_l = get_column_letter(col - 1)
        ws_is.cell(21, col).value = f"=-'Balance Sheet'!{prev_l}20*{int_rates[idx_y]}"

    # Populate BS Assets
    def fill_bs_hist(r, lbl, key, comment_txt="SEC FY23/FY25 10-K & Q3 26 10-Q"):
        set_cell(ws_bs, r, 1, lbl, font=F_LABEL, align=AL_LEFT, border=B_DATA)
        set_cell(ws_bs, r, 2, "$M", font=F_ITAL, align=AL_CENTER, border=B_DATA)
        for i, v in enumerate(bs_hist[key]):
            set_cell(ws_bs, r, 3 + i, v, fmt=FMT_CURR, font=F_INPUT, border=B_DATA, comment=comment_txt)

    fill_bs_hist(6,  "Cash and Cash Equivalents", "cash")
    fill_bs_hist(7,  "Accounts Receivable, Net", "ar")
    fill_bs_hist(8,  "Prepaid Taxes & Other Current Assets", "oca")

    # FY26E (col 8) rolls from FY25A (col 6); FY27E-31E (cols 9..13) roll from prior col!
    # Row 6: Cash = Linked directly to Cash Flow Statement Ending Cash (Row 32)
    for col in range(8, 14):
        cl = get_column_letter(col)
        set_cell(ws_bs, 6, col, f"='Cash Flow Statement'!{cl}32", fmt=FMT_CURR, font=F_LINK, border=B_DATA)

    # Row 7: AR = Revenue * 112.0 / 365 (FY25 DSO 114.9d; modest collection improvement to 110d)
    dso_proj = [112.0, 111.0, 110.5, 110.0, 109.5, 109.0]
    for idx_p, col in enumerate(range(8, 14)):
        cl = get_column_letter(col)
        set_cell(ws_bs, 7, col, f"='Income Statement'!{cl}6*{dso_proj[idx_p]}/365", fmt=FMT_CURR, font=F_FORM, border=B_DATA)

    # Row 8: Prepaid & Other Current = 4.6% of Revenue
    for col in range(8, 14):
        cl = get_column_letter(col)
        set_cell(ws_bs, 8, col, f"='Income Statement'!{cl}6*0.046", fmt=FMT_CURR, font=F_FORM, border=B_DATA)

    # Row 9: Total Current Assets
    set_cell(ws_bs, 9, 1, "Total Current Assets", font=F_LABEL_B, align=AL_LEFT, fill=FILL_TOTAL, border=B_SUBTOT)
    set_cell(ws_bs, 9, 2, "$M", font=F_ITAL, align=AL_CENTER, fill=FILL_TOTAL, border=B_SUBTOT)
    for col in range(3, 14):
        cl = get_column_letter(col)
        set_cell(ws_bs, 9, col, f"=SUM({cl}6:{cl}8)", fmt=FMT_CURR, font=F_FORM_B, fill=FILL_TOTAL, border=B_SUBTOT)

    fill_bs_hist(10, "Property, Equipment & Leasehold Improvements, Net", "ppe")
    fill_bs_hist(11, "Operating Lease Right-of-Use Assets", "rou")
    fill_bs_hist(12, "Goodwill", "gw")
    fill_bs_hist(13, "Intangible Assets, Net", "intang")
    fill_bs_hist(14, "Deferred Tax & Other Non-Current Assets", "onca")

    # Non-Current Asset roll-forwards (FY26E rolls from FY25A col F; FY27E-31E roll from prior col)
    for col in range(8, 14):
        cl = get_column_letter(col)
        prev = "F" if col == 8 else get_column_letter(col - 1)
        # PP&E = Prior + PP&E CapEx (CF!row 18, negative -> -CF!18) - Depreciation (IS!row 15)
        set_cell(ws_bs, 10, col, f"={prev}10-'Cash Flow Statement'!{cl}18-'Income Statement'!{cl}15", fmt=FMT_CURR, font=F_FORM, border=B_DATA)
        # ROU Assets: Q3 26 actual $151.4M in FY26E, held flat thereafter (matched with LT Operating Lease Liab)
        set_cell(ws_bs, 11, col, "=G11" if col == 8 else f"={prev}11", fmt=FMT_CURR, font=F_FORM, border=B_DATA)
        # Goodwill: FY26E = Q3 26 actual $3,047.8M (captures $124.4M from 4 2026 deals), flat thereafter
        set_cell(ws_bs, 12, col, "=G12" if col == 8 else f"={prev}12", fmt=FMT_CURR, font=F_FORM, border=B_DATA)
        # Intangibles: Prior + Cap Software (-CF!row 19) + Acquired Intangibles ($103.7M in FY26E only) - Amortization (IS!row 14)
        acq_int = "+103.70" if col == 8 else ""
        set_cell(ws_bs, 13, col, f"={prev}13-'Cash Flow Statement'!{cl}19{acq_int}-'Income Statement'!{cl}14", fmt=FMT_CURR, font=F_FORM, border=B_DATA)
        # Other Non-Current Assets: flat at Q3 26 level
        set_cell(ws_bs, 14, col, "=G14" if col == 8 else f"={prev}14", fmt=FMT_CURR, font=F_FORM, border=B_DATA)

    # Row 15: Total Assets
    set_cell(ws_bs, 15, 1, "TOTAL ASSETS", font=F_LABEL_B, align=AL_LEFT, fill=FILL_KEY, border=B_TOTAL)
    set_cell(ws_bs, 15, 2, "$M", font=F_LABEL_B, align=AL_CENTER, fill=FILL_KEY, border=B_TOTAL)
    for col in range(3, 14):
        cl = get_column_letter(col)
        set_cell(ws_bs, 15, col, f"={cl}9+SUM({cl}10:{cl}14)", fmt=FMT_CURR, font=F_FORM_B, fill=FILL_KEY, border=B_TOTAL)

    # Liabilities Section
    style_section(ws_bs, 16, 13, "LIABILITIES ($M)")
    fill_bs_hist(17, "Accounts Payable & Accrued Liabilities", "apacc")
    fill_bs_hist(18, "Deferred Revenue (Current)", "defrev")

    # AP & Accrued = 40.5% of Cash OpEx (IS!8 + 11 + 12 + 13)
    # Deferred Revenue = 53.8% of Recurring Subscription Revenue ('Revenue Model'!row 27)
    for col in range(8, 14):
        cl = get_column_letter(col)
        set_cell(ws_bs, 17, col, f"=('Income Statement'!{cl}8+SUM('Income Statement'!{cl}11:{cl}13))*0.42", fmt=FMT_CURR, font=F_FORM, border=B_DATA)
        set_cell(ws_bs, 18, col, f"='Revenue Model'!{cl}27*0.538", fmt=FMT_CURR, font=F_FORM, border=B_DATA)

    set_cell(ws_bs, 19, 1, "Total Current Liabilities", font=F_LABEL_B, align=AL_LEFT, fill=FILL_TOTAL, border=B_SUBTOT)
    set_cell(ws_bs, 19, 2, "$M", font=F_ITAL, align=AL_CENTER, fill=FILL_TOTAL, border=B_SUBTOT)
    for col in range(3, 14):
        cl = get_column_letter(col)
        set_cell(ws_bs, 19, col, f"=SUM({cl}17:{cl}18)", fmt=FMT_CURR, font=F_FORM_B, fill=FILL_TOTAL, border=B_SUBTOT)

    fill_bs_hist(20, "Long-Term Debt (Carrying Value)", "ltdebt")
    fill_bs_hist(21, "Long-Term Operating Lease Liabilities", "ltleas")
    fill_bs_hist(22, "Deferred Tax Liabilities", "dtl")
    fill_bs_hist(23, "Other Non-Current Liabilities", "oncl")

    for col in range(8, 14):
        cl = get_column_letter(col)
        prev = "F" if col == 8 else get_column_letter(col - 1)
        # Debt rolls from prior + Net Debt Issuance (CF!row 26)
        set_cell(ws_bs, 20, col, f"={prev}20+'Cash Flow Statement'!{cl}26", fmt=FMT_CURR, font=F_FORM, border=B_DATA)
        set_cell(ws_bs, 21, col, "=G21" if col == 8 else f"={prev}21", fmt=FMT_CURR, font=F_FORM, border=B_DATA)
        set_cell(ws_bs, 22, col, "=G22" if col == 8 else f"={prev}22", fmt=FMT_CURR, font=F_FORM, border=B_DATA)
        set_cell(ws_bs, 23, col, "=G23" if col == 8 else f"={prev}23", fmt=FMT_CURR, font=F_FORM, border=B_DATA)

    set_cell(ws_bs, 24, 1, "TOTAL LIABILITIES", font=F_LABEL_B, align=AL_LEFT, fill=FILL_TOTAL, border=B_SUBTOT)
    set_cell(ws_bs, 24, 2, "$M", font=F_ITAL, align=AL_CENTER, fill=FILL_TOTAL, border=B_SUBTOT)
    for col in range(3, 14):
        cl = get_column_letter(col)
        set_cell(ws_bs, 24, col, f"={cl}19+SUM({cl}20:{cl}23)", fmt=FMT_CURR, font=F_FORM_B, fill=FILL_TOTAL, border=B_SUBTOT)

    # Shareholders' Equity (Deficit) Section
    style_section(ws_bs, 25, 13, "SHAREHOLDERS' EQUITY (DEFICIT) ($M)")
    fill_bs_hist(26, "Common Stock & Additional Paid-in Capital", "csapic")
    fill_bs_hist(27, "Retained Earnings", "re")
    fill_bs_hist(28, "Treasury Stock, at Cost", "treas")
    fill_bs_hist(29, "Accumulated Other Comprehensive Loss (AOCI)", "aoci")

    for col in range(8, 14):
        cl = get_column_letter(col)
        prev = "F" if col == 8 else get_column_letter(col - 1)
        # APIC += SBC (IS!32)
        set_cell(ws_bs, 26, col, f"={prev}26+'Income Statement'!{cl}32", fmt=FMT_CURR, font=F_FORM, border=B_DATA)
        # Retained Earnings += GAAP Net Income (IS!26) + Dividends Paid (CF!28, negative)
        set_cell(ws_bs, 27, col, f"={prev}27+'Income Statement'!{cl}26+'Cash Flow Statement'!{cl}28", fmt=FMT_CURR, font=F_FORM, border=B_DATA)
        # Treasury Stock += Share Repurchases (CF!27, negative -> becomes more negative!)
        set_cell(ws_bs, 28, col, f"={prev}28+'Cash Flow Statement'!{cl}27", fmt=FMT_CURR, font=F_FORM, border=B_DATA)
        # AOCI held flat at FY25A (or Q3 26A; wait if we roll FY26E from FY25A and keep AOCI=F29, no FX cash plug needed!)
        set_cell(ws_bs, 29, col, f"={prev}29", fmt=FMT_CURR, font=F_FORM, border=B_DATA)

    set_cell(ws_bs, 30, 1, "TOTAL SHAREHOLDERS' EQUITY (DEFICIT)", font=F_LABEL_B, align=AL_LEFT, fill=FILL_TOTAL, border=B_SUBTOT)
    set_cell(ws_bs, 30, 2, "$M", font=F_ITAL, align=AL_CENTER, fill=FILL_TOTAL, border=B_SUBTOT)
    set_cell(ws_bs, 31, 1, "TOTAL LIABILITIES & SHAREHOLDERS' EQUITY", font=F_LABEL_B, align=AL_LEFT, fill=FILL_KEY, border=B_TOTAL)
    set_cell(ws_bs, 31, 2, "$M", font=F_LABEL_B, align=AL_CENTER, fill=FILL_KEY, border=B_TOTAL)
    set_cell(ws_bs, 32, 1, "BALANCE CHECK: Assets - (Liab + Equity) [MUST = 0]", font=F_LABEL_B, align=AL_LEFT, fill=FILL_GREEN, border=B_SUBTOT)
    set_cell(ws_bs, 32, 2, "$M", font=F_LABEL_B, align=AL_CENTER, fill=FILL_GREEN, border=B_SUBTOT)
    set_cell(ws_bs, 33, 1, "CASH TIE-OUT CHECK: BS Cash - CF Ending Cash [MUST = 0]", font=F_LABEL_B, align=AL_LEFT, fill=FILL_GREEN, border=B_TOTAL)
    set_cell(ws_bs, 33, 2, "$M", font=F_LABEL_B, align=AL_CENTER, fill=FILL_GREEN, border=B_TOTAL)

    for col in range(3, 14):
        cl = get_column_letter(col)
        set_cell(ws_bs, 30, col, f"=SUM({cl}26:{cl}29)", fmt=FMT_CURR, font=F_FORM_B, fill=FILL_TOTAL, border=B_SUBTOT)
        set_cell(ws_bs, 31, col, f"={cl}24+{cl}30", fmt=FMT_CURR, font=F_FORM_B, fill=FILL_KEY, border=B_TOTAL)
        set_cell(ws_bs, 32, col, f"=ROUND({cl}15-{cl}31,2)", fmt=FMT_CURR, font=F_FORM_B, fill=FILL_GREEN, border=B_SUBTOT)
        set_cell(ws_bs, 33, col, f"=ROUND({cl}6-'Cash Flow Statement'!{cl}32,2)", fmt=FMT_CURR, font=F_FORM_B, fill=FILL_GREEN, border=B_TOTAL)

    # Memo Rows: Leverage & Principal Debt
    style_section(ws_bs, 35, 13, "CREDIT & CAPITAL STRUCTURE MEMO")
    set_cell(ws_bs, 36, 1, "Gross Debt Principal Face Value (Note 7)", font=F_LABEL, align=AL_LEFT, border=B_DATA)
    set_cell(ws_bs, 36, 2, "$M", font=F_ITAL, align=AL_CENTER, border=B_DATA)
    set_cell(ws_bs, 37, 1, "Net Debt (Gross Debt Principal less Cash)", font=F_LABEL_B, align=AL_LEFT, border=B_DATA)
    set_cell(ws_bs, 37, 2, "$M", font=F_ITAL, align=AL_CENTER, border=B_DATA)
    set_cell(ws_bs, 38, 1, "Gross Debt / GAAP EBITDA", font=F_LABEL, align=AL_LEFT, border=B_DATA)
    set_cell(ws_bs, 38, 2, "x", font=F_ITAL, align=AL_CENTER, border=B_DATA)
    set_cell(ws_bs, 39, 1, "Net Debt / GAAP EBITDA", font=F_LABEL, align=AL_LEFT, border=B_DATA)
    set_cell(ws_bs, 39, 2, "x", font=F_ITAL, align=AL_CENTER, border=B_DATA)
    princ_hist = [4540.0, 4530.0, 4545.0, 6250.0, 6760.0]
    for i, v in enumerate(princ_hist):
        set_cell(ws_bs, 36, 3 + i, v, fmt=FMT_CURR, font=F_INPUT, border=B_DATA, comment="SEC 10-K/10-Q Note 7 Gross Debt Principal")
    for col in range(8, 14):
        cl = get_column_letter(col)
        set_cell(ws_bs, 36, col, f"={cl}20+43.1", fmt=FMT_CURR, font=F_FORM, border=B_DATA)
    for col in range(3, 14):
        cl = get_column_letter(col)
        set_cell(ws_bs, 37, col, f"={cl}36-{cl}6", fmt=FMT_CURR, font=F_FORM_B, border=B_DATA)
        set_cell(ws_bs, 38, col, f"=IFERROR({cl}36/'Income Statement'!{cl}19,0)", fmt=FMT_MULT, font=F_FORM, border=B_DATA)
        set_cell(ws_bs, 39, col, f"=IFERROR({cl}37/'Income Statement'!{cl}19,0)", fmt=FMT_MULT, font=F_FORM, border=B_DATA)

    configure_print(ws_bs, [46, 13] + [12]*11, "C5")

    # =========================================================================
    # TAB 3: CASH FLOW STATEMENT (100% Double-Entry Tied to IS & BS!)
    # =========================================================================
    style_banner(ws_cf, 13,
        "MSCI INC. (NYSE: MSCI) — CONSOLIDATED STATEMENT OF CASH FLOWS",
        "DRAFT — FOR INTERNAL ANALYST REVIEW ONLY | USD Millions | Fully Reconciled to Income Statement & Balance Sheet (Zero Cash Discrepancy)")
    style_col_headers(ws_cf, 4, YEARS_HDR)
    style_section(ws_cf, 5, 13, "OPERATING ACTIVITIES ($M)")

    # Row map on Cash Flow Statement:
    # 6: GAAP Net Income (linked IS!26)
    # 7: Depreciation & Amortization (linked IS!14+IS!15)
    # 8: Stock-Based Compensation (linked IS!32)
    # 9: Change in Accounts Receivable (-(AR_t - AR_{t-1}))
    # 10: Change in Prepaid & Other Current Assets
    # 11: Change in AP & Accrued Liabilities
    # 12: Change in Deferred Revenue
    # 13: Deferred Taxes & Other Non-Cash / Operating Items
    # 14: NET CASH PROVIDED BY OPERATING ACTIVITIES (CFO)
    # 15:   CFO / Net Income Conversion (%)
    # --- Investing ---
    # 17: Capital Expenditures (PP&E)
    # 18: Capitalized Software Development Costs  <-- wait: BS!10 referenced CF!18 and BS!13 referenced CF!19! Let's align exact rows!
    # Let's place Investing section banner on Row 17, PP&E CapEx on Row 18, Cap Software on Row 19, Acquisitions on Row 20, Other Investing on Row 21, CFI on Row 22, FCF on Row 23!
    # Let's check BS references:
    #   BS!10 (PP&E) uses -'Cash Flow Statement'!{cl}18  -> Row 18 = PP&E CapEx (negative)!
    #   BS!13 (Intang) uses -'Cash Flow Statement'!{cl}19 -> Row 19 = Capitalized Software (negative)!
    #   BS!20 (LT Debt) uses +'Cash Flow Statement'!{cl}26 -> Row 26 = Net Debt Issuance / (Repayment)!
    #   BS!28 (Treasury) uses +'Cash Flow Statement'!{cl}27 -> Row 27 = Share Repurchases (negative)!
    #   BS!27 (Retained Earnings) uses +'Cash Flow Statement'!{cl}28 -> Row 28 = Dividends Paid (negative)!
    #   BS!6 (Cash) uses ='Cash Flow Statement'!{cl}32 -> Row 32 = Ending Cash & Equivalents!
    #   Scenarios!38 (FCF) uses ='Cash Flow Statement'!{cl}23 -> Row 23 = Free Cash Flow (FCF)!
    # PERFECT!! Every single cross-sheet reference lines up 100%!

    cf_hist = {
        "cfo":   [1095.4, 1236.0, 1501.6, 1588.4, 1614.8],
        "ppe":   [ -13.6,  -22.8,  -33.8,  -39.3,  -42.6],
        "capsw": [ -59.3,  -68.1,  -81.4,  -90.5, -117.6],
        "acq":   [   0.0, -727.3,  -27.5,    0.0, -174.7],
        "oinv":  [  -6.4,   -1.2,   -1.5,   -0.4,   -0.5],
        "debt":  [ 345.0,  -11.0,    0.0, 1714.0,  514.6], # net proceeds/(repayments)
        "buyb":  [-1397.5,-504.2, -885.3,-2484.3,-1881.5], # LTM buybacks (FY25 2484.3 + 9M26 1135.8 - 9M25 1738.6)
        "div":   [ -372.9,-441.0, -509.1, -556.5, -586.5],
        "ofin":  [   0.0,    2.3,  -15.9,  -18.8,  -21.0],
        "fx":    [ -18.5,    5.4,  -19.5,   -7.0,   -5.0],
        "beg_c": [1421.46, 993.56, 461.69, 409.35, 360.40], # ending cash exact matches BS!6
        "end_c": [ 993.56, 461.69, 409.35, 515.33, 261.00],
    }

    # Row 6, 7, 8: Net Income, D&A, SBC
    set_cell(ws_cf, 6, 1, "GAAP Net Income", font=F_LABEL_B, align=AL_LEFT, border=B_DATA)
    set_cell(ws_cf, 6, 2, "$M", font=F_ITAL, align=AL_CENTER, border=B_DATA)
    set_cell(ws_cf, 7, 1, "Depreciation & Amortization", font=F_LABEL, align=AL_LEFT, border=B_DATA)
    set_cell(ws_cf, 7, 2, "$M", font=F_ITAL, align=AL_CENTER, border=B_DATA)
    set_cell(ws_cf, 8, 1, "Stock-Based Compensation", font=F_LABEL, align=AL_LEFT, border=B_DATA)
    set_cell(ws_cf, 8, 2, "$M", font=F_ITAL, align=AL_CENTER, border=B_DATA)
    for col in range(3, 14):
        cl = get_column_letter(col)
        set_cell(ws_cf, 6, col, f"='Income Statement'!{cl}26", fmt=FMT_CURR, font=F_LINK, border=B_DATA)
        set_cell(ws_cf, 7, col, f"='Income Statement'!{cl}14+'Income Statement'!{cl}15", fmt=FMT_CURR, font=F_LINK, border=B_DATA)
        set_cell(ws_cf, 8, col, f"='Income Statement'!{cl}32", fmt=FMT_CURR, font=F_LINK, border=B_DATA)

    # Working Capital & Non-Cash Rows 9-13
    wc_labels = [
        (9,  "Change in Accounts Receivable"),
        (10, "Change in Prepaid & Other Current Assets"),
        (11, "Change in Accounts Payable & Accrued Liabilities"),
        (12, "Change in Deferred Revenue"),
        (13, "Deferred Taxes, Leases & Other Operating Items"),
    ]
    for r, lbl in wc_labels:
        set_cell(ws_cf, r, 1, lbl, font=F_LABEL, align=AL_LEFT, border=B_DATA)
        set_cell(ws_cf, r, 2, "$M", font=F_ITAL, align=AL_CENTER, border=B_DATA)

    # Historical WC lines (for FY22-LTM, compute exact BS changes for FY23-FY25 and residual in row 13 so CFO matches exact SEC CFO!)
    for col in range(3, 8):
        cl = get_column_letter(col)
        if col in (4, 5, 6): # FY23, FY24, FY25 have exact prior annual BS
            prev = get_column_letter(col - 1)
            set_cell(ws_cf, 9,  col, f"=-('Balance Sheet'!{cl}7-'Balance Sheet'!{prev}7)", fmt=FMT_CURR, font=F_FORM, border=B_DATA)
            set_cell(ws_cf, 10, col, f"=-('Balance Sheet'!{cl}8-'Balance Sheet'!{prev}8)", fmt=FMT_CURR, font=F_FORM, border=B_DATA)
            set_cell(ws_cf, 11, col, f"=('Balance Sheet'!{cl}17-'Balance Sheet'!{prev}17)", fmt=FMT_CURR, font=F_FORM, border=B_DATA)
            set_cell(ws_cf, 12, col, f"=('Balance Sheet'!{cl}18-'Balance Sheet'!{prev}18)", fmt=FMT_CURR, font=F_FORM, border=B_DATA)
        else:
            for r in (9, 10, 11, 12):
                set_cell(ws_cf, r, col, 0.0, fmt=FMT_CURR, font=F_ITAL, border=B_DATA)
        # Row 13 = exact SEC CFO - sum(6:12) for historicals so row 14 equals exact SEC CFO
        set_cell(ws_cf, 13, col, f"={cf_hist['cfo'][col-3]}-SUM({cl}6:{cl}12)", fmt=FMT_CURR, font=F_FORM, border=B_DATA, comment="Reconciles exact SEC GAAP CFO (deferred taxes, Burgiss non-cash gain in FY23, FX WC)")

    # Projected WC & Other Non-Cash (FY26E rolls from FY25A col F; FY27E-31E roll from prior col)
    # CRITICAL DOUBLE-ENTRY EXACTNESS:
    # In FY26E (col 8), include non-cash BS changes from 2026 acquisitions & Q1 tax restructuring:
    #   dROU (-dROU + dLTLease), dOtherNCA, dDTL, dOtherNCL, PLUS Acquisition purchase accounting non-cash offset (+228.1M GW+Intang - 174.7M cash paid = +53.4M non-cash liability/reclass)!
    # Wait: let's check exact accounting identity for ANY projected year col from prev:
    #   BS Assets_t - BS Assets_{t-1} = dCash + dAR + dOCA + (PPE_CapEx - Depr) + dROU + dGW + (CapSW + AcqIntang - Amort) + dONCA
    #   BS LiabEq_t - BS LiabEq_{t-1} = dAPAcc + dDefRev + NetDebtIss + dLTLeas + dDTL + dONCL + SBC + NI - Div - Buybacks + dAOCI
    # Therefore, for dCash = CFO + CFI + CFF to satisfy Assets - LiabEq = 0 IDENTICALLY:
    #   CFO + CFI + CFF = (NI + Depr + Amort + SBC - dAR - dOCA + dAPAcc + dDefRev + OtherOp)
    #                   + (-PPE_CapEx - CapSW - AcqCash)
    #                   + (NetDebtIss - Buybacks - Div)
    # Comparing LHS & RHS -> OtherOp MUST equal:
    #   (-dROU + dLTLeas) + (-dONCA + dDTL + dONCL) + (AcqCash - dGW - AcqIntang)!
    # CHECK THAT FOR FY27E-FY31E: dROU=0, dLTLeas=0, dONCA=0, dDTL=0, dONCL=0, Acq=0 -> OtherOp = 0.00 IDENTICALLY!!
    # AND FOR FY26E (where 4 real 2026 acquisitions closed & Q1 deferred tax restructuring dropped DTL by -$71.9M):
    #   (-dROU + dLTLeas) = -(151.4-112.87) + (149.2-107.53) = +3.14M (lease non-cash)
    #   (-dONCA + dDTL + dONCL) = -(99.0-101.64) + (29.7-101.64) + (141.0-115.83) = -44.13M (Q1 deferred tax restructuring + earnout liability!)
    #   (AcqCash - dGW - AcqIntang) = 174.70 - 124.44 - 103.70 = -53.44M -> wait: earnout fair value liability is ALREADY inside Other Non-Current Liabilities / Accrued!
    #   Let's put exact formula for Row 13 in FY26E = -('Balance Sheet'!H11-'Balance Sheet'!F11)+('Balance Sheet'!H21-'Balance Sheet'!F21)-('Balance Sheet'!H14-'Balance Sheet'!F14)+('Balance Sheet'!H22-'Balance Sheet'!F22)+('Balance Sheet'!H23-'Balance Sheet'!F23)+(ABS(H20)-('Balance Sheet'!H12-'Balance Sheet'!F12)-103.70)!
    #   AND in FY27E-FY31E, Row 13 = 0.0!
    # Let's check what FY26E CFO equals with that formula: NI (~$1,460M) + D&A ($202M) + SBC ($127M) + WC (~$10M) - $94M (Q1 deferred tax & lease/M&A non-cash) = ~$1,705M — RIGHT INSIDE FY2026 MANAGEMENT GUIDANCE ($1,655M–$1,705M)!!
    for col in range(8, 14):
        cl = get_column_letter(col)
        prev = "F" if col == 8 else get_column_letter(col - 1)
        set_cell(ws_cf, 9,  col, f"=-('Balance Sheet'!{cl}7-'Balance Sheet'!{prev}7)", fmt=FMT_CURR, font=F_FORM, border=B_DATA)
        set_cell(ws_cf, 10, col, f"=-('Balance Sheet'!{cl}8-'Balance Sheet'!{prev}8)", fmt=FMT_CURR, font=F_FORM, border=B_DATA)
        set_cell(ws_cf, 11, col, f"=('Balance Sheet'!{cl}17-'Balance Sheet'!{prev}17)", fmt=FMT_CURR, font=F_FORM, border=B_DATA)
        set_cell(ws_cf, 12, col, f"=('Balance Sheet'!{cl}18-'Balance Sheet'!{prev}18)", fmt=FMT_CURR, font=F_FORM, border=B_DATA)
        if col == 8:
            set_cell(ws_cf, 13, col,
                "=-('Balance Sheet'!H11-'Balance Sheet'!F11)+('Balance Sheet'!H21-'Balance Sheet'!F21)-('Balance Sheet'!H14-'Balance Sheet'!F14)+('Balance Sheet'!H22-'Balance Sheet'!F22)+('Balance Sheet'!H23-'Balance Sheet'!F23)+(-H20-('Balance Sheet'!H12-'Balance Sheet'!F12)-103.70)",
                fmt=FMT_CURR, font=F_FORM, border=B_DATA,
                comment="Non-cash Q1 2026 deferred tax restructuring (-$71.9M DTL), ROU/lease & 2026 M&A earnout/purchase accounting reconciliation.")
        else:
            set_cell(ws_cf, 13, col, 0.0, fmt=FMT_CURR, font=F_INPUT, border=B_DATA)

    # Row 14 & 15: CFO & Conversion
    set_cell(ws_cf, 14, 1, "Net Cash Provided by Operating Activities (CFO)", font=F_LABEL_B, align=AL_LEFT, fill=FILL_KEY, border=B_SUBTOT)
    set_cell(ws_cf, 14, 2, "$M", font=F_LABEL_B, align=AL_CENTER, fill=FILL_KEY, border=B_SUBTOT)
    set_cell(ws_cf, 15, 1, "  CFO / GAAP Net Income Conversion (%)", font=F_ITAL, align=AL_LEFT)
    set_cell(ws_cf, 15, 2, "%", font=F_ITAL, align=AL_CENTER)
    for col in range(3, 14):
        cl = get_column_letter(col)
        set_cell(ws_cf, 14, col, f"=SUM({cl}6:{cl}13)", fmt=FMT_CURR, font=F_FORM_B, fill=FILL_KEY, border=B_SUBTOT)
        set_cell(ws_cf, 15, col, f"=IFERROR({cl}14/{cl}6,0)", fmt=FMT_PCT, font=F_ITAL)

    # Investing Activities (Rows 17-23)
    style_section(ws_cf, 17, 13, "INVESTING ACTIVITIES & FREE CASH FLOW ($M)")
    set_cell(ws_cf, 18, 1, "Capital Expenditures — PP&E", font=F_LABEL, align=AL_LEFT, border=B_DATA)
    set_cell(ws_cf, 18, 2, "$M", font=F_ITAL, align=AL_CENTER, border=B_DATA)
    set_cell(ws_cf, 19, 1, "Capitalized Software Development Costs", font=F_LABEL, align=AL_LEFT, border=B_DATA)
    set_cell(ws_cf, 19, 2, "$M", font=F_ITAL, align=AL_CENTER, border=B_DATA)
    set_cell(ws_cf, 20, 1, "Acquisitions, Net of Cash Acquired", font=F_LABEL, align=AL_LEFT, border=B_DATA)
    set_cell(ws_cf, 20, 2, "$M", font=F_ITAL, align=AL_CENTER, border=B_DATA)
    set_cell(ws_cf, 21, 1, "Other Investing Activities", font=F_LABEL, align=AL_LEFT, border=B_DATA)
    set_cell(ws_cf, 21, 2, "$M", font=F_ITAL, align=AL_CENTER, border=B_DATA)

    for i in range(5):
        set_cell(ws_cf, 18, 3 + i, cf_hist["ppe"][i],   fmt=FMT_CURR, font=F_INPUT, border=B_DATA, comment="SEC 10-K/10-Q PP&E CapEx")
        set_cell(ws_cf, 19, 3 + i, cf_hist["capsw"][i], fmt=FMT_CURR, font=F_INPUT, border=B_DATA, comment="SEC 10-K/10-Q Capitalized Software")
        set_cell(ws_cf, 20, 3 + i, cf_hist["acq"][i],   fmt=FMT_CURR, font=F_INPUT, border=B_DATA, comment="SEC 10-K/10-Q Acquisitions (FY23 Burgiss/Trove; 9M26 Vantager/Compass/PM Insights/First Street)")
        set_cell(ws_cf, 21, 3 + i, cf_hist["oinv"][i],  fmt=FMT_CURR, font=F_INPUT, border=B_DATA)

    # FY26E: Total CapEx = Scenarios!$C$22 * Rev (26% PP&E, 74% Cap Software matching 9M26 split); Acq = -$174.7M (actual 9M26)
    set_cell(ws_cf, 18, 8, "=-'Income Statement'!H6*Scenarios!$C$22*0.26", fmt=FMT_CURR, font=F_FORM, border=B_DATA)
    set_cell(ws_cf, 19, 8, "=-'Income Statement'!H6*Scenarios!$C$22*0.74", fmt=FMT_CURR, font=F_FORM, border=B_DATA)
    set_cell(ws_cf, 20, 8, -174.7, fmt=FMT_CURR, font=F_INPUT, border=B_DATA, comment="Actual 9M 2026 acquisitions net of cash (Q3 2026 10-Q)")
    set_cell(ws_cf, 21, 8, 0.0, fmt=FMT_CURR, font=F_INPUT, border=B_DATA)
    for idx_y, col in enumerate(range(9, 14)):
        cl = get_column_letter(col)
        off = [0.001, 0.0005, 0.0, -0.001, -0.002][idx_y]
        sign = f"+{off}" if off > 0 else (f"{off}" if off < 0 else "")
        set_cell(ws_cf, 18, col, f"=-'Income Statement'!{cl}6*(Scenarios!$G$22{sign})*0.28", fmt=FMT_CURR, font=F_FORM, border=B_DATA)
        set_cell(ws_cf, 19, col, f"=-'Income Statement'!{cl}6*(Scenarios!$G$22{sign})*0.72", fmt=FMT_CURR, font=F_FORM, border=B_DATA)
        set_cell(ws_cf, 20, col, 0.0, fmt=FMT_CURR, font=F_INPUT, border=B_DATA, comment="No unannounced M&A modeled in base forecast [ASSUMPTION]")
        set_cell(ws_cf, 21, col, 0.0, fmt=FMT_CURR, font=F_INPUT, border=B_DATA)

    set_cell(ws_cf, 22, 1, "Net Cash Used in Investing Activities (CFI)", font=F_LABEL_B, align=AL_LEFT, fill=FILL_TOTAL, border=B_SUBTOT)
    set_cell(ws_cf, 22, 2, "$M", font=F_ITAL, align=AL_CENTER, fill=FILL_TOTAL, border=B_SUBTOT)
    set_cell(ws_cf, 23, 1, "Free Cash Flow (FCF = CFO - PP&E - Cap. Software)", font=F_LABEL_B, align=AL_LEFT, fill=FILL_KEY, border=B_TOTAL)
    set_cell(ws_cf, 23, 2, "$M", font=F_LABEL_B, align=AL_CENTER, fill=FILL_KEY, border=B_TOTAL)
    set_cell(ws_cf, 24, 1, "  Free Cash Flow Margin (% of Revenue)", font=F_LABEL_B, align=AL_LEFT)
    set_cell(ws_cf, 24, 2, "%", font=F_ITAL, align=AL_CENTER)
    for col in range(3, 14):
        cl = get_column_letter(col)
        set_cell(ws_cf, 22, col, f"=SUM({cl}18:{cl}21)", fmt=FMT_CURR, font=F_FORM_B, fill=FILL_TOTAL, border=B_SUBTOT)
        set_cell(ws_cf, 23, col, f"={cl}14+{cl}18+{cl}19", fmt=FMT_CURR, font=F_FORM_B, fill=FILL_KEY, border=B_TOTAL)
        set_cell(ws_cf, 24, col, f"=IFERROR({cl}23/'Income Statement'!{cl}6,0)", fmt=FMT_PCT, font=F_FORM_B)

    # Financing Activities (Rows 25-33)
    style_section(ws_cf, 25, 13, "FINANCING ACTIVITIES & CASH RECONCILIATION ($M)")
    set_cell(ws_cf, 26, 1, "Net Debt Proceeds / (Repayments)", font=F_LABEL, align=AL_LEFT, border=B_DATA)
    set_cell(ws_cf, 26, 2, "$M", font=F_ITAL, align=AL_CENTER, border=B_DATA)
    set_cell(ws_cf, 27, 1, "Share Repurchases (Treasury Stock)", font=F_LABEL, align=AL_LEFT, border=B_DATA)
    set_cell(ws_cf, 27, 2, "$M", font=F_ITAL, align=AL_CENTER, border=B_DATA)
    set_cell(ws_cf, 28, 1, "Cash Dividends Paid", font=F_LABEL, align=AL_LEFT, border=B_DATA)
    set_cell(ws_cf, 28, 2, "$M", font=F_ITAL, align=AL_CENTER, border=B_DATA)
    set_cell(ws_cf, 29, 1, "Other Financing & FX Effect on Cash", font=F_LABEL, align=AL_LEFT, border=B_DATA)
    set_cell(ws_cf, 29, 2, "$M", font=F_ITAL, align=AL_CENTER, border=B_DATA)
    set_cell(ws_cf, 30, 1, "Net Cash Used in Financing Activities (incl. FX)", font=F_LABEL_B, align=AL_LEFT, fill=FILL_TOTAL, border=B_SUBTOT)
    set_cell(ws_cf, 30, 2, "$M", font=F_ITAL, align=AL_CENTER, fill=FILL_TOTAL, border=B_SUBTOT)
    set_cell(ws_cf, 31, 1, "Beginning Cash & Cash Equivalents", font=F_LABEL, align=AL_LEFT, border=B_DATA)
    set_cell(ws_cf, 31, 2, "$M", font=F_ITAL, align=AL_CENTER, border=B_DATA)
    set_cell(ws_cf, 32, 1, "ENDING CASH & CASH EQUIVALENTS", font=F_LABEL_B, align=AL_LEFT, fill=FILL_KEY, border=B_TOTAL)
    set_cell(ws_cf, 32, 2, "$M", font=F_LABEL_B, align=AL_CENTER, fill=FILL_KEY, border=B_TOTAL)

    for i in range(5):
        set_cell(ws_cf, 26, 3 + i, cf_hist["debt"][i], fmt=FMT_CURR, font=F_INPUT, border=B_DATA, comment="SEC 10-K/10-Q Debt Proceeds/(Repayments)")
        set_cell(ws_cf, 27, 3 + i, cf_hist["buyb"][i], fmt=FMT_CURR, font=F_INPUT, border=B_DATA, comment="SEC 10-K/10-Q Share Repurchases")
        set_cell(ws_cf, 28, 3 + i, cf_hist["div"][i],  fmt=FMT_CURR, font=F_INPUT, border=B_DATA, comment="SEC 10-K/10-Q Dividends Paid")
        # Row 29 historical ensures exact Ending Cash = BS Cash
        cl = get_column_letter(3 + i)
        set_cell(ws_cf, 31, 3 + i, cf_hist["beg_c"][i], fmt=FMT_CURR, font=F_INPUT, border=B_DATA)
        set_cell(ws_cf, 29, 3 + i, f"={cf_hist['end_c'][i]}-{cl}31-{cl}14-{cl}22-SUM({cl}26:{cl}28)", fmt=FMT_CURR, font=F_FORM, border=B_DATA, comment="Tax withholding on RSUs, debt issuance costs & FX cash translation")

    # Projected Financing (FY26E rolls from FY25A col F; FY27E-31E roll from prior col)
    # FY26E: Net debt draw = +$514.61M (actual Q3 26 carrying debt 6,716.90 - FY25 6,202.29); Buybacks = -Scenarios!$C$23 (-$1,500M); Div = -DPS*Shares
    set_cell(ws_cf, 26, 8, 514.61, fmt=FMT_CURR, font=F_INPUT, border=B_DATA, comment="Actual 9M 2026 net revolver draw (Q3 2026 carrying debt $6,716.9M vs FY25 $6,202.3M)")
    set_cell(ws_cf, 27, 8, "=-Scenarios!$C$23", fmt=FMT_CURR, font=F_FORM, border=B_DATA)
    set_cell(ws_cf, 28, 8, "=-'Income Statement'!H30*'Income Statement'!H28", fmt=FMT_CURR, font=F_FORM, border=B_DATA)
    set_cell(ws_cf, 29, 8, 0.0, fmt=FMT_CURR, font=F_INPUT, border=B_DATA)
    set_cell(ws_cf, 31, 8, "=F32", fmt=FMT_CURR, font=F_FORM, border=B_DATA)

    for idx_y, col in enumerate(range(9, 14)):
        cl = get_column_letter(col)
        prev = get_column_letter(col - 1)
        set_cell(ws_cf, 26, col, 0.0, fmt=FMT_CURR, font=F_INPUT, border=B_DATA, comment="Gross debt maintained stable; buybacks funded organically from FCF [ASSUMPTION]")
        # Buybacks step up by $50M/yr along active case
        step_bb = idx_y * 50
        set_cell(ws_cf, 27, col, f"=-(Scenarios!$G$23+{step_bb})", fmt=FMT_CURR, font=F_FORM, border=B_DATA)
        set_cell(ws_cf, 28, col, f"=-'Income Statement'!{cl}30*'Income Statement'!{cl}28", fmt=FMT_CURR, font=F_FORM, border=B_DATA)
        set_cell(ws_cf, 29, col, 0.0, fmt=FMT_CURR, font=F_INPUT, border=B_DATA)
        set_cell(ws_cf, 31, col, f"={prev}32", fmt=FMT_CURR, font=F_FORM, border=B_DATA)

    for col in range(3, 14):
        cl = get_column_letter(col)
        set_cell(ws_cf, 30, col, f"=SUM({cl}26:{cl}29)", fmt=FMT_CURR, font=F_FORM_B, fill=FILL_TOTAL, border=B_SUBTOT)
        set_cell(ws_cf, 32, col, f"={cl}31+{cl}14+{cl}22+{cl}30", fmt=FMT_CURR, font=F_FORM_B, fill=FILL_KEY, border=B_TOTAL)

    configure_print(ws_cf, [46, 13] + [12]*11, "C5")

    # =========================================================================
    # TAB 6: WACC (Gross-Capitalization Weights E/(E+D+P), D/(E+D+P), P/(E+D+P))
    # =========================================================================
    style_banner(ws_wa, 6,
        "MSCI INC. (NYSE: MSCI) — WEIGHTED AVERAGE COST OF CAPITAL (WACC) BUILD",
        "DRAFT — FOR INTERNAL ANALYST REVIEW ONLY | Market Data as of November 27, 2026 | Gross-Debt Capitalization Weights (E + D + P)")
    style_col_headers(ws_wa, 4, ["WACC Component", "Units", "Value / Formula", "Weight / Basis", "Source / Primary Citation", "Notes"])

    # Market & Capital Structure Inputs (Rows 5-13)
    style_section(ws_wa, 5, 6, "1. MARKET DATA & CAPITAL STRUCTURE (GROSS DEBT BASIS)")
    wa_rows_1 = [
        (6,  "Valuation Date", "Date", "2026-11-28", "", "Market close Nov 27, 2026", "Pre-market analysis date", None, F_INPUT),
        (7,  "Current Share Price", "$/sh", 637.41, "Market Close", "Finviz / Investing.com (Nov 27, 2026)", "52W Range: $501.08 - $681.04", FMT_PRICE, F_INPUT_B),
        (8,  "Basic Shares Outstanding", "M shs", 71.700, "Period-End", "Q3 2026 Form 10-Q (Sep 30, 2026)", "71.7M common shares outstanding", FMT_SHS, F_INPUT),
        (9,  "Unvested RSUs / PSUs (Dilutive)", "M shs", 0.410, "Note 10", "FY2025 Form 10-K Note 10 (Dec 31, 2025)", "410k unvested share-based awards", FMT_SHS, F_INPUT),
        (10, "In-the-Money Exercisable Options (TSM Net)", "M shs", "=0.097*(1-549.83/C7)", "TSM @ $549.83", "FY2025 Form 10-K Note 10", "97k exercisable @ $549.83 WAEP; 518k unvested @ $682.32 OTM", FMT_SHS, F_FORM),
        (11, "Fully Diluted Shares Outstanding (TSM)", "M shs", "=SUM(C8:C10)", "TSM Diluted", "Calculated via Treasury Stock Method", "Reconciles closely to Q3 26 avg diluted 72.3M", FMT_SHS, F_FORM_B),
        (12, "Market Value of Equity (E)", "$M", "=C7*C11", "=C12/C15", "Diluted Shares x Current Share Price", "Gross-cap equity weight", FMT_CURR, F_FORM_B),
        (13, "Gross Debt Principal (D)", "$M", "='Balance Sheet'!G36", "=C13/C15", "Q3 2026 Form 10-Q Note 7 (Sep 30, 2026)", "$6,760.0M principal (excl. ASC 842 leases)", FMT_CURR, F_LINK),
        (14, "Preferred Equity (P)", "$M", 0.0, "=C14/C15", "Q3 2026 Form 10-Q (Sep 30, 2026)", "Zero preferred stock issued", FMT_CURR, F_INPUT),
        (15, "Total Gross Capitalization (E + D + P)", "$M", "=SUM(C12:C14)", "=SUM(D12:D14)", "Gross-Capitalization Denominator", "Weights sum identically to 100.0%", FMT_CURR, F_FORM_B),
    ]
    for r, lbl, unit, val, wt, src, note, fmt, fnt in wa_rows_1:
        is_tot = r in (11, 15)
        fl = FILL_TOTAL if is_tot else None
        bd = B_SUBTOT if is_tot else B_DATA
        set_cell(ws_wa, r, 1, lbl, font=F_LABEL_B if is_tot else F_LABEL, align=AL_LEFT, fill=fl, border=bd)
        set_cell(ws_wa, r, 2, unit, font=F_ITAL, align=AL_CENTER, fill=fl, border=bd)
        set_cell(ws_wa, r, 3, val, fmt=fmt, font=fnt, align=AL_RIGHT if fmt else AL_CENTER, fill=fl, border=bd, comment=f"{src}: {note}" if fnt in (F_INPUT, F_INPUT_B) else None)
        set_cell(ws_wa, r, 4, wt, fmt=FMT_PCT if isinstance(wt, str) and wt.startswith("=") else None, font=F_FORM_B if is_tot else F_FORM, align=AL_RIGHT if isinstance(wt, str) and wt.startswith("=") else AL_CENTER, fill=fl, border=bd)
        set_cell(ws_wa, r, 5, src, font=F_ITAL, align=AL_LEFT, fill=fl, border=bd)
        set_cell(ws_wa, r, 6, note, font=F_ITAL, align=AL_LEFT, fill=fl, border=bd)

    # Cost of Equity (CAPM)
    style_section(ws_wa, 16, 6, "2. COST OF EQUITY (CAPM) & COST OF DEBT")
    wa_rows_2 = [
        (17, "Risk-Free Rate (US 10-Year Treasury Yield)", "%", 0.04934, "Spot 10Y", "Investing.com / US Treasury (Nov 27, 2026)", "Live 10-Year US Treasury Yield = 4.934%", FMT_PCT2, F_INPUT),
        (18, "Equity Beta (5-Year Monthly Levered)", "Beta", 1.15, "5Y Monthly", "Finviz / Market Data (Nov 27, 2026)", "Reflects ABF equity-market beta & 3.2x leverage", "0.00", F_INPUT),
        (19, "Equity Risk Premium (US Implied ERP)", "%", 0.0450, "Implied ERP", "Damodaran Implied US ERP [ASSUMPTION]", "Normalized implied ERP in ~4.9% 10Y yield regime", FMT_PCT2, F_INPUT),
        (20, "Cost of Equity (Ke = Rf + Beta x ERP)", "%", "=C17+C18*C19", "=D12", "CAPM Formula", "Weighted by gross equity share", FMT_PCT2, F_FORM_B),
        (21, "Pre-Tax Cost of Debt (Kd = Rf + Credit Spread)", "%", "=C17+0.01125", "BBB- Pos", "MSCI 5.25% 2035 Notes priced @ T+112.5 bps", "Fitch BBB- (Positive outlook, 2026)", FMT_PCT2, F_FORM),
        (22, "Marginal Corporate Tax Rate", "%", 0.2100, "Statutory", "US Federal Corporate Tax Rate [ASSUMPTION]", "Used for interest tax shield on US debt", FMT_PCT2, F_INPUT),
        (23, "After-Tax Cost of Debt (Kd x (1 - t))", "%", "=C21*(1-C22)", "=D13", "After-Tax Borrowing Cost", "Weighted by gross debt share", FMT_PCT2, F_FORM_B),
        (24, "WEIGHTED AVERAGE COST OF CAPITAL (WACC)", "%", "=D12*C20+D13*C23+D14*0", "100.0%", "Gross-Cap Weighted Average Cost of Capital", "Named Range: DCF_WACC (linked live to DCF)", FMT_PCT2, F_FORM_B),
    ]
    for r, lbl, unit, val, wt, src, note, fmt, fnt in wa_rows_2:
        is_wacc = (r == 24)
        fl = FILL_KEY if is_wacc else (FILL_TOTAL if r in (20, 23) else None)
        bd = B_TOTAL if is_wacc else (B_SUBTOT if r in (20, 23) else B_DATA)
        set_cell(ws_wa, r, 1, lbl, font=F_LABEL_B if is_wacc or r in (20, 23) else F_LABEL, align=AL_LEFT, fill=fl, border=bd)
        set_cell(ws_wa, r, 2, unit, font=F_ITAL, align=AL_CENTER, fill=fl, border=bd)
        set_cell(ws_wa, r, 3, val, fmt=fmt, font=fnt, align=AL_RIGHT, fill=fl, border=bd, comment=f"{src}: {note}" if fnt == F_INPUT else None)
        set_cell(ws_wa, r, 4, wt, fmt=FMT_PCT if isinstance(wt, str) and wt.startswith("=") else None, font=F_FORM_B if is_wacc else F_FORM, align=AL_RIGHT if isinstance(wt, str) and wt.startswith("=") else AL_CENTER, fill=fl, border=bd)
        set_cell(ws_wa, r, 5, src, font=F_ITAL, align=AL_LEFT, fill=fl, border=bd)
        set_cell(ws_wa, r, 6, note, font=F_ITAL, align=AL_LEFT, fill=fl, border=bd)

    add_defined_name(wb, "DCF_WACC", "WACC", "$C$24")
    configure_print(ws_wa, [42, 10, 15, 14, 34, 44], "A5")

    # =========================================================================
    # TAB 7: DCF (10-Year Two-Stage Explicit DCF: Yrs 1-5 Live Linked + Yrs 6-10 Explicit Fade)
    # =========================================================================
    style_banner(ws_dcf, 12,
        "MSCI INC. (NYSE: MSCI) — 10-YEAR TWO-STAGE DISCOUNTED CASH FLOW (DCF) VALUATION",
        "DRAFT — FOR INTERNAL ANALYST REVIEW ONLY | USD Millions | Yrs 1-5 (FY27E-31E) Live-Linked to 3-Statement Model; Yrs 6-10 Explicit Fade | Mid-Year UFCF & Perp TV; End-of-Year Exit TV")

    dcf_hdrs = [
        "DCF Schedule Line Item", "Units",
        "FY2027E (Y1)", "FY2028E (Y2)", "FY2029E (Y3)", "FY2030E (Y4)", "FY2031E (Y5)",
        "FY2032E (Y6)", "FY2033E (Y7)", "FY2034E (Y8)", "FY2035E (Y9)", "FY2036E (Y10)"
    ]
    style_col_headers(ws_dcf, 4, dcf_hdrs)
    style_section(ws_dcf, 5, 12, "1. UNLEVERED FREE CASH FLOW (UFCF) PROJECTION — STAGE 1 (LIVE 3-STATEMENT) & STAGE 2 (FADE)")

    # Row map on DCF:
    # 6: Operating Revenues
    # 7: Revenue Growth (%)
    # 8: GAAP Operating Income (EBIT) (SBC kept as real expense!)
    # 9: GAAP EBIT Margin (%)
    # 10: Less: Normalized Cash Taxes on EBIT (EBIT x ETR)
    # 11: Net Operating Profit After Tax (NOPAT)
    # 12: Plus: Depreciation & Amortization
    # 13: Less: Capital Expenditures & Capitalized Software
    # 14: Less: Change in Net Working Capital (Negative = Cash Inflow from Deferred Rev!)
    # 15: UNLEVERED FREE CASH FLOW (UFCF)
    # 16:   Memo: GAAP EBITDA
    # 17: Mid-Year Discount Period (t - 0.5)
    # 18: Present Value Factor @ DCF_WACC
    # 19: PRESENT VALUE OF EXPLICIT UFCF

    dcf_row_defs = [
        (6,  "Operating Revenues", "$M", FMT_CURR, F_LABEL_B, False),
        (7,  "  YoY Revenue Growth (%)", "%", FMT_PCT, F_ITAL, False),
        (8,  "GAAP Operating Income (EBIT) [Incl. SBC]", "$M", FMT_CURR, F_LABEL, False),
        (9,  "  GAAP EBIT Margin (%)", "%", FMT_PCT, F_ITAL, False),
        (10, "Less: Cash Taxes on EBIT (Normalized ETR)", "$M", FMT_CURR, F_LABEL, False),
        (11, "Net Operating Profit After Tax (NOPAT)", "$M", FMT_CURR, F_LABEL_B, True),
        (12, "Plus: Depreciation & Amortization", "$M", FMT_CURR, F_LABEL, False),
        (13, "Less: CapEx & Capitalized Software", "$M", FMT_CURR, F_LABEL, False),
        (14, "Less: Change in Net Working Capital (- = Inflow)", "$M", FMT_CURR, F_LABEL, False),
        (15, "UNLEVERED FREE CASH FLOW (UFCF)", "$M", FMT_CURR, F_LABEL_B, True),
        (16, "  Memo: GAAP EBITDA", "$M", FMT_CURR, F_ITAL, False),
        (17, "Mid-Year Discount Period (t - 0.5)", "Yrs", "0.0", F_ITAL, False),
        (18, "Present Value Discount Factor @ WACC", "Factor", "0.0000", F_ITAL, False),
        (19, "Present Value of Explicit UFCF", "$M", FMT_CURR, F_LABEL_B, True),
    ]
    for r, lbl, unit, fmt, lfnt, is_sub in dcf_row_defs:
        fl = FILL_KEY if r in (15, 19) else (FILL_TOTAL if is_sub else None)
        bd = B_TOTAL if r in (15, 19) else (B_SUBTOT if is_sub else B_DATA)
        set_cell(ws_dcf, r, 1, lbl, font=lfnt, align=AL_LEFT, fill=fl, border=bd)
        set_cell(ws_dcf, r, 2, unit, font=F_ITAL, align=AL_CENTER, fill=fl, border=bd)

    # Columns 3..7 (C..G) = Stage 1: FY2027E..FY2031E -> LIVE GREEN LINKS to IS cols I..M (9..13)!
    for idx_y, col in enumerate(range(3, 8)):
        cl = get_column_letter(col)
        is_col = get_column_letter(9 + idx_y) # I, J, K, L, M
        set_cell(ws_dcf, 6,  col, f"='Income Statement'!{is_col}6", fmt=FMT_CURR, font=F_LINK_B, border=B_DATA)
        set_cell(ws_dcf, 7,  col, f"='Income Statement'!{is_col}7", fmt=FMT_PCT, font=F_LINK)
        set_cell(ws_dcf, 8,  col, f"='Income Statement'!{is_col}17", fmt=FMT_CURR, font=F_LINK, border=B_DATA)
        set_cell(ws_dcf, 9,  col, f"=IFERROR({cl}8/{cl}6,0)", fmt=FMT_PCT, font=F_ITAL)
        set_cell(ws_dcf, 10, col, f"=-{cl}8*Scenarios!$G$21", fmt=FMT_CURR, font=F_FORM, border=B_DATA)
        set_cell(ws_dcf, 11, col, f"={cl}8+{cl}10", fmt=FMT_CURR, font=F_FORM_B, fill=FILL_TOTAL, border=B_SUBTOT)
        set_cell(ws_dcf, 12, col, f"='Income Statement'!{is_col}14+'Income Statement'!{is_col}15", fmt=FMT_CURR, font=F_LINK, border=B_DATA)
        # CapEx + Cap Software (CF rows 18 + 19 are negative -> keep negative in row 13)
        set_cell(ws_dcf, 13, col, f"='Cash Flow Statement'!{is_col}18+'Cash Flow Statement'!{is_col}19", fmt=FMT_CURR, font=F_LINK, border=B_DATA)
        # Change in NWC cash impact = SUM(CF!9:12) (positive = cash inflow from deferred revenue; display as cash impact so UFCF = NOPAT + D&A + CapEx + WC_Cash_Flow)
        # Wait: let's label Row 14 clearly "Plus: Cash Flow from Working Capital (+ = Inflow)" so UFCF = SUM(11:14) cleanly without sign confusion!
        set_cell(ws_dcf, 14, col, f"=SUM('Cash Flow Statement'!{is_col}9:{is_col}12)", fmt=FMT_CURR, font=F_LINK, border=B_DATA)
        set_cell(ws_dcf, 15, col, f"=SUM({cl}11:{cl}14)", fmt=FMT_CURR, font=F_FORM_B, fill=FILL_KEY, border=B_TOTAL)
        set_cell(ws_dcf, 16, col, f"='Income Statement'!{is_col}19", fmt=FMT_CURR, font=F_LINK)

    ws_dcf.cell(14, 1).value = "Plus: Cash Flow from Net Working Capital (+ = Inflow)"

    # Columns 8..12 (H..L) = Stage 2: FY2032E..FY2036E (Y6..Y10 explicit smooth fade to maturity!)
    # Growth fades linearly from Scenarios!$G$27 + 0.015 (Y6) down to Scenarios!$G$27 - 0.015 (Y10)
    fade_offs = [0.015, 0.0075, 0.0, -0.0075, -0.015]
    for idx_y, col in enumerate(range(8, 13)):
        cl = get_column_letter(col)
        prev = get_column_letter(col - 1)
        fo = fade_offs[idx_y]
        sign = f"+{fo}" if fo > 0 else (f"{fo}" if fo < 0 else "")
        set_cell(ws_dcf, 6,  col, f"={prev}6*(1+Scenarios!$G$27{sign})", fmt=FMT_CURR, font=F_FORM_B, border=B_DATA)
        set_cell(ws_dcf, 7,  col, f"=IFERROR({cl}6/{prev}6-1,0)", fmt=FMT_PCT, font=F_ITAL)
        # EBIT Margin holds steady at Yr5 (G9) honoring Fernandez's reinvestment philosophy!
        set_cell(ws_dcf, 8,  col, f"={cl}6*$G$9", fmt=FMT_CURR, font=F_FORM, border=B_DATA)
        set_cell(ws_dcf, 9,  col, f"=IFERROR({cl}8/{cl}6,0)", fmt=FMT_PCT, font=F_ITAL)
        set_cell(ws_dcf, 10, col, f"=-{cl}8*Scenarios!$G$21", fmt=FMT_CURR, font=F_FORM, border=B_DATA)
        set_cell(ws_dcf, 11, col, f"={cl}8+{cl}10", fmt=FMT_CURR, font=F_FORM_B, fill=FILL_TOTAL, border=B_SUBTOT)
        # D&A = 5.4% of Rev, CapEx = -4.2% of Rev, NWC Cash Inflow = +4.0% of dRev (negative working capital)
        set_cell(ws_dcf, 12, col, f"={cl}6*0.054", fmt=FMT_CURR, font=F_FORM, border=B_DATA)
        set_cell(ws_dcf, 13, col, f"=-{cl}6*0.042", fmt=FMT_CURR, font=F_FORM, border=B_DATA)
        set_cell(ws_dcf, 14, col, f"=({cl}6-{prev}6)*0.040", fmt=FMT_CURR, font=F_FORM, border=B_DATA)
        set_cell(ws_dcf, 15, col, f"=SUM({cl}11:{cl}14)", fmt=FMT_CURR, font=F_FORM_B, fill=FILL_KEY, border=B_TOTAL)
        set_cell(ws_dcf, 16, col, f"={cl}8+{cl}12", fmt=FMT_CURR, font=F_FORM)

    # Discounting rows 17, 18, 19 across all 10 explicit years (Cols 3..12 = C..L)
    for t_idx, col in enumerate(range(3, 13), 1):
        cl = get_column_letter(col)
        set_cell(ws_dcf, 17, col, t_idx - 0.5, fmt="0.0", font=F_INPUT, border=B_DATA)
        set_cell(ws_dcf, 18, col, f"=1/(1+DCF_WACC)^{cl}17", fmt="0.0000", font=F_FORM, border=B_DATA)
        set_cell(ws_dcf, 19, col, f"={cl}15*{cl}18", fmt=FMT_CURR, font=F_FORM_B, fill=FILL_KEY, border=B_TOTAL)

    # Section 2: Terminal Value & Enterprise-to-Equity Value Bridge (Side-by-side Perpetuity vs Exit Multiple!)
    # Rows 22-48: Col C = Perpetuity Growth Method | Col E = Exit EV/EBITDA Multiple Method | Col G = Blended (50/50)
    style_section(ws_dcf, 21, 12, "2. TERMINAL VALUE & ENTERPRISE-TO-EQUITY VALUE BRIDGE (PERPETUITY GROWTH VS. EXIT MULTIPLE)")
    style_col_headers(ws_dcf, 22, [
        "Valuation Bridge Component", "Units",
        "Perpetuity Growth", "Notes", "Exit Multiple", "Notes", "Blended (50/50)",
        "", "", "", "", ""
    ])
    ws_dcf.merge_cells("G22:L22")

    # Key rows:
    # 24: WACC (Linked to DCF_WACC)
    # 25: Terminal Cash Flow / EBITDA (Year 10: L15 / L16)
    # 26: Terminal Growth Rate (g) / Exit EV/EBITDA Multiple   --> Named Range TerminalGrowth = DCF!$C$26
    # 27: Implied Terminal Exit Multiple / Implied Terminal Growth (Cross-Check!)
    # 28: Undiscounted Terminal Value
    # 29: Terminal Value Discount Period (N-0.5 = 9.5 Perp; N = 10.0 Exit)
    # 30: Sum of PV of Explicit 10Y UFCFs (C19:L19)
    # 31: Present Value of Terminal Value                      --> Named Range PV_TerminalValue = DCF!$C$31
    # 32: IMPLIED ENTERPRISE VALUE (EV)                        --> Named Range EnterpriseValue = DCF!$C$32
    # 33:   Terminal Value % of Enterprise Value (Diagnostic)
    # 34: Less: Gross Debt Principal (Note 7; Excl. Operating Leases)
    # 35: Less: Preferred Stock & Non-Controlling Interest
    # 36: Plus: Cash & Cash Equivalents
    # 37: Plus: Unconsolidated Equity Investments
    # 38: IMPLIED EQUITY VALUE
    # 39: Fully Diluted Shares Outstanding (TSM)
    # 40: IMPLIED SHARE PRICE ($/sh)
    # 41: Current Share Price (Nov 27, 2026)
    # 42: Implied Upside / (Downside) vs. Current Price (%)
    # 44: Memo: Blended DCF Share Price (50% Perp / 50% Exit) -> actually put on Row 47 to match Scenarios!39 or put Row 40 Col G = Blended and update Scenarios!39!
    # Let's put Blended DCF Share Price on Row 47 Col C AND Row 40 Col G so Scenarios!39 (`=DCF!C47`) works cleanly!

    bridge_defs = [
        (24, "Discount Rate (WACC)", "%", "=DCF_WACC", "Gross-cap WACC", "=DCF_WACC", "Gross-cap WACC", "=DCF_WACC", FMT_PCT2, F_LINK_B, False),
        (25, "Terminal Year Metric (Yr 10 UFCF / Yr 10 EBITDA)", "$M", "=L15", "FY2036E UFCF", "=L16", "FY2036E EBITDA", "", FMT_CURR, F_FORM, False),
        (26, "Terminal Growth Rate (g) / Exit Multiple", "% / x", "=Scenarios!$G$25", "Active Case g", "=Scenarios!$G$26", "Active Case Mult", "", FMT_PCT2, F_LINK_B, False),
        (27, "Cross-Check: Implied Exit Mult / Implied g", "x / %", "=IFERROR(C28/L16,0)", "Implied Yr10 EV/EBITDA", "=IFERROR((E28*DCF_WACC-L15)/(E28+L15),0)", "Implied Perp g", "", FMT_MULT, F_ITAL, False),
        (28, "Undiscounted Terminal Value", "$M", "=IF(C24<=C26,\"NM\",C25*(1+C26)/(C24-C26))", "Gordon Growth", "=E25*E26", "EBITDA x Exit Mult", "=(C28+E28)/2", FMT_CURR, F_FORM_B, False),
        (29, "Terminal Value Discount Period (Years)", "Yrs", 9.5, "Mid-Yr (N - 0.5)", 10.0, "End-of-Yr (N)", "", "0.0", F_INPUT, False),
        (30, "PV of Explicit 10-Year UFCF (FY27E-FY36E)", "$M", "=SUM(C19:L19)", "Mid-Yr Discounted", "=SUM(C19:L19)", "Mid-Yr Discounted", "=SUM(C19:L19)", FMT_CURR, F_FORM_B, True),
        (31, "PV of Terminal Value", "$M", "=IF(ISNUMBER(C28),C28/(1+C24)^C29,\"NM\")", "Mid-Yr PV Factor", "=E28/(1+E24)^E29", "End-of-Yr PV Factor", "=(C31+E31)/2", FMT_CURR, F_FORM_B, True),
        (32, "IMPLIED ENTERPRISE VALUE (EV)", "$M", "=C30+C31", "PV(UFCF)+PV(TV)", "=E30+E31", "PV(UFCF)+PV(TV)", "=(C32+E32)/2", FMT_CURR, F_FORM_B, True),
        (33, "  Terminal Value % of Enterprise Value", "%", "=IFERROR(C31/C32,0)", "50%-70% Benchmark", "=IFERROR(E31/E32,0)", "50%-70% Benchmark", "=IFERROR(G31/G32,0)", FMT_PCT, F_ITAL, False),
        (34, "Less: Gross Debt Principal (Excl. Op. Leases)", "$M", "=-WACC!C13", "Q3 26 Note 7", "=-WACC!C13", "Q3 26 Note 7", "=-WACC!C13", FMT_CURR, F_LINK, False),
        (35, "Less: Preferred Equity & NCI", "$M", "=-WACC!C14", "Zero Pref/NCI", "=-WACC!C14", "Zero Pref/NCI", "=-WACC!C14", FMT_CURR, F_LINK, False),
        (36, "Plus: Cash & Cash Equivalents", "$M", "='Balance Sheet'!G6", "Q3 26 Cash", "='Balance Sheet'!G6", "Q3 26 Cash", "='Balance Sheet'!G6", FMT_CURR, F_LINK, False),
        (37, "Plus: Unconsolidated Investments", "$M", 0.0, "None (Burgiss consol.)", 0.0, "None", 0.0, FMT_CURR, F_INPUT, False),
        (38, "IMPLIED EQUITY VALUE", "$M", "=C32+SUM(C34:C37)", "EV - Debt + Cash", "=E32+SUM(E34:E37)", "EV - Debt + Cash", "=(C38+E38)/2", FMT_CURR, F_FORM_B, True),
        (39, "Fully Diluted Shares Outstanding (TSM)", "M shs", "=WACC!C11", "TSM Diluted", "=WACC!C11", "TSM Diluted", "=WACC!C11", FMT_SHS, F_LINK, False),
        (40, "IMPLIED SHARE PRICE ($/sh)", "$/sh", "=C38/C39", "Perpetuity DCF", "=E38/E39", "Exit Multiple DCF", "=(C40+E40)/2", FMT_PRICE, F_FORM_B, True),
        (41, "Current Share Price (Nov 27, 2026)", "$/sh", "=WACC!C7", "Market Close", "=WACC!C7", "Market Close", "=WACC!C7", FMT_PRICE, F_LINK, False),
        (42, "Implied Upside / (Downside) vs. Current", "%", "=C40/C41-1", "vs. $637.41", "=E40/E41-1", "vs. $637.41", "=G40/G41-1", "+0.0%;-0.0%;0.0%", F_FORM_B, False),
    ]
    for r, lbl, unit, vc, nc, ve, ne, vg, fmt, fnt, is_key in bridge_defs:
        fl = FILL_KEY if r in (32, 38, 40) else (FILL_TOTAL if is_key else None)
        bd = B_TOTAL if r in (32, 38, 40) else (B_SUBTOT if is_key else B_DATA)
        set_cell(ws_dcf, r, 1, lbl, font=F_LABEL_B if is_key or r == 42 else F_LABEL, align=AL_LEFT, fill=fl, border=bd)
        set_cell(ws_dcf, r, 2, unit, font=F_ITAL, align=AL_CENTER, fill=fl, border=bd)
        fmt_e = FMT_MULT if r == 26 else (FMT_PCT2 if r == 27 else fmt)
        set_cell(ws_dcf, r, 3, vc, fmt=fmt, font=fnt, fill=fl, border=bd)
        set_cell(ws_dcf, r, 4, nc, font=F_ITAL, align=AL_LEFT, fill=fl, border=bd)
        set_cell(ws_dcf, r, 5, ve, fmt=fmt_e, font=fnt, fill=fl, border=bd)
        set_cell(ws_dcf, r, 6, ne, font=F_ITAL, align=AL_LEFT, fill=fl, border=bd)
        if vg != "":
            set_cell(ws_dcf, r, 7, vg, fmt=fmt, font=F_FORM_B if is_key or r == 42 else F_FORM, fill=fl, border=bd)

    # Row 44: Wait - let's check TV proportion diagnostic and defined names!
    add_defined_name(wb, "TerminalGrowth", "DCF", "$C$26")
    add_defined_name(wb, "PV_TerminalValue", "DCF", "$C$31")
    add_defined_name(wb, "EnterpriseValue", "DCF", "$C$32")

    # Row 47: Summary Blended DCF Share Price reference cell (referenced by Scenarios!39)
    set_cell(ws_dcf, 47, 1, "Blended DCF Implied Share Price (50% Perp / 50% Exit)", font=F_LABEL_B, align=AL_LEFT, fill=FILL_KEY, border=B_TOTAL)
    set_cell(ws_dcf, 47, 2, "$/sh", font=F_LABEL_B, align=AL_CENTER, fill=FILL_KEY, border=B_TOTAL)
    set_cell(ws_dcf, 47, 3, "=G40", fmt=FMT_PRICE, font=F_FORM_B, fill=FILL_KEY, border=B_TOTAL)
    set_cell(ws_dcf, 47, 4, "50% Perpetuity / 50% Exit Multiple", font=F_ITAL, align=AL_LEFT, fill=FILL_KEY, border=B_TOTAL)

    # =========================================================================
    # Section 3: TWO LIVE 5x5 SUMPRODUCT SENSITIVITY TABLES (ZERO What-If Data Tables!)
    # =========================================================================
    # Table 3A (Rows 50-56): WACC (rows 52-56: -100, -50, 0, +50, +100 bps) x Terminal Growth g (cols C..G: -100, -50, 0, +50, +100 bps)
    #   Wait: keep max g <= 3.75% / 4.25% so g < WACC always, and still guard with IF(WACC<=g,"NM",...)!
    #   Even better: use -50 bps / -25 bps / 0 / +25 bps / +50 bps for g (2.75%, 3.00%, 3.25%, 3.50%, 3.75% in Base Case!) so every step is institutionally tight and realistic!
    style_section(ws_dcf, 49, 12, "3. LIVE-FORMULA 5x5 SENSITIVITY ANALYSIS (SUMPRODUCT — ZERO WHAT-IF DATA TABLES)")

    # --- Grid 3A: Perpetuity Growth DCF Implied Share Price (WACC x Terminal Growth g) ---
    ws_dcf.merge_cells("A50:G50")
    set_cell(ws_dcf, 50, 1, "Table 3A: Perpetuity DCF Implied Share Price ($/sh) — WACC (Rows) vs. Terminal Growth Rate g (Cols)", font=F_SEC_HDR, align=AL_LEFT, fill=FILL_SUBHDR)
    set_cell(ws_dcf, 51, 1, "WACC \\ Terminal g", font=F_HEADER, align=AL_CENTER, fill=FILL_NAVY)
    set_cell(ws_dcf, 51, 2, "Step", font=F_HEADER, align=AL_CENTER, fill=FILL_NAVY)
    g_steps = [-0.0050, -0.0025, 0.0, 0.0025, 0.0050]
    w_steps = [-0.0100, -0.0050, 0.0, 0.0050, 0.0100]
    for i, gs in enumerate(g_steps):
        col = 3 + i
        sign = f"+{gs}" if gs > 0 else (f"{gs}" if gs < 0 else "")
        set_cell(ws_dcf, 51, col, f"=$C$26{sign}", fmt=FMT_PCT2, font=F_HEADER, align=AL_CENTER, fill=FILL_NAVY)

    for j, ws_off in enumerate(w_steps):
        r = 52 + j
        sign = f"+{ws_off}" if ws_off > 0 else (f"{ws_off}" if ws_off < 0 else "")
        set_cell(ws_dcf, r, 1, f"=$C$24{sign}", fmt=FMT_PCT2, font=F_FORM_B, align=AL_RIGHT, fill=FILL_SUBHDR, border=B_BOX)
        set_cell(ws_dcf, r, 2, f"{ws_off*10000:+.0f} bps", font=F_ITAL, align=AL_CENTER, fill=FILL_SUBHDR, border=B_BOX)
        for i in range(5):
            col = 3 + i
            cl = get_column_letter(col)
            # Exact live SUMPRODUCT formula matching Row 40 Col C to $0.00!
            # EV(w, g) = SUMPRODUCT($C$15:$L$15, 1/(1+$A{r})^$C$17:$L$17) + ($L$15*(1+{cl}$51)/($A{r}-{cl}$51))/(1+$A{r})^$C$29
            # Equity = EV + SUM($C$34:$C$37), Price = Equity / $C$39
            formula = (
                f'=IF($A{r}<={cl}$51,"NM",'
                f'(SUMPRODUCT($C$15:$L$15,1/(1+$A{r})^$C$17:$L$17)'
                f'+($L$15*(1+{cl}$51)/($A{r}-{cl}$51))/(1+$A{r})^$C$29'
                f'+SUM($C$34:$C$37))/$C$39)'
            )
            is_center = (i == 2 and j == 2)
            set_cell(ws_dcf, r, col, formula, fmt=FMT_PRICE, font=F_FORM_B if is_center else F_FORM,
                     fill=FILL_KEY if is_center else FILL_WHITE, border=B_BOX)

    # --- Grid 3B: Exit Multiple DCF Implied Share Price (WACC x Exit EV/EBITDA Multiple) ---
    ws_dcf.merge_cells("A58:G58")
    set_cell(ws_dcf, 58, 1, "Table 3B: Exit Multiple DCF Implied Share Price ($/sh) — WACC (Rows) vs. Yr10 Exit EV/EBITDA (Cols)", font=F_SEC_HDR, align=AL_LEFT, fill=FILL_SUBHDR)
    set_cell(ws_dcf, 59, 1, "WACC \\ Exit Mult", font=F_HEADER, align=AL_CENTER, fill=FILL_NAVY)
    set_cell(ws_dcf, 59, 2, "Step", font=F_HEADER, align=AL_CENTER, fill=FILL_NAVY)
    m_steps = [-4.0, -2.0, 0.0, 2.0, 4.0]
    for i, ms in enumerate(m_steps):
        col = 3 + i
        sign = f"+{ms}" if ms > 0 else (f"{ms}" if ms < 0 else "")
        set_cell(ws_dcf, 59, col, f"=$E$26{sign}", fmt=FMT_MULT, font=F_HEADER, align=AL_CENTER, fill=FILL_NAVY)

    for j, ws_off in enumerate(w_steps):
        r = 60 + j
        sign = f"+{ws_off}" if ws_off > 0 else (f"{ws_off}" if ws_off < 0 else "")
        set_cell(ws_dcf, r, 1, f"=$E$24{sign}", fmt=FMT_PCT2, font=F_FORM_B, align=AL_RIGHT, fill=FILL_SUBHDR, border=B_BOX)
        set_cell(ws_dcf, r, 2, f"{ws_off*10000:+.0f} bps", font=F_ITAL, align=AL_CENTER, fill=FILL_SUBHDR, border=B_BOX)
        for i in range(5):
            col = 3 + i
            cl = get_column_letter(col)
            formula = (
                f'=(SUMPRODUCT($C$15:$L$15,1/(1+$A{r})^$C$17:$L$17)'
                f'+($L$16*{cl}$59)/(1+$A{r})^$E$29'
                f'+SUM($E$34:$E$37))/$E$39'
            )
            is_center = (i == 2 and j == 2)
            set_cell(ws_dcf, r, col, formula, fmt=FMT_PRICE, font=F_FORM_B if is_center else F_FORM,
                     fill=FILL_KEY if is_center else FILL_WHITE, border=B_BOX)

    # --- Grid 3C: 50/50 Blended DCF Implied Share Price (WACC x Terminal g @ Active Exit Mult) ---
    ws_dcf.merge_cells("A66:G66")
    set_cell(ws_dcf, 66, 1, "Table 3C: Blended (50/50) DCF Implied Share Price ($/sh) — WACC (Rows) vs. Terminal g (Cols) @ Active Exit Mult", font=F_SEC_HDR, align=AL_LEFT, fill=FILL_SUBHDR)
    set_cell(ws_dcf, 67, 1, "WACC \\ Terminal g", font=F_HEADER, align=AL_CENTER, fill=FILL_NAVY)
    set_cell(ws_dcf, 67, 2, "Step", font=F_HEADER, align=AL_CENTER, fill=FILL_NAVY)
    for i in range(5):
        col = 3 + i
        cl = get_column_letter(col)
        set_cell(ws_dcf, 67, col, f"={cl}51", fmt=FMT_PCT2, font=F_HEADER, align=AL_CENTER, fill=FILL_NAVY)
    for j in range(5):
        r = 68 + j
        r_a = 52 + j
        r_b = 60 + j
        set_cell(ws_dcf, r, 1, f"=A{r_a}", fmt=FMT_PCT2, font=F_FORM_B, align=AL_RIGHT, fill=FILL_SUBHDR, border=B_BOX)
        set_cell(ws_dcf, r, 2, f"=B{r_a}", font=F_ITAL, align=AL_CENTER, fill=FILL_SUBHDR, border=B_BOX)
        for i in range(5):
            col = 3 + i
            cl = get_column_letter(col)
            is_center = (i == 2 and j == 2)
            # Average Table 3A cell and Table 3B center-multiple column (E) for same WACC row!
            set_cell(ws_dcf, r, col, f'=IF(ISNUMBER({cl}{r_a}),({cl}{r_a}+$E{r_b})/2,"NM")', fmt=FMT_PRICE,
                     font=F_FORM_B if is_center else F_FORM, fill=FILL_KEY if is_center else FILL_WHITE, border=B_BOX)

    configure_print(ws_dcf, [44, 11] + [13]*10, "C5")

    # =========================================================================
    # TAB 8: COMPARABLE COMPANIES (7 US-Listed Financial Info/Benchmark Peers)
    # =========================================================================
    style_banner(ws_cmp, 14,
        "MSCI INC. (NYSE: MSCI) — PUBLIC COMPARABLE COMPANIES ANALYSIS",
        "DRAFT — FOR INTERNAL ANALYST REVIEW ONLY | Synchronized Market Data as of November 27, 2026 (Finviz / SEC Filings) | USD Millions (except Share Price)")

    cmp_hdrs = [
        "Company Name", "Ticker", "Share Price", "Market Cap", "Net Debt", "Enterprise Value",
        "LTM Revenue", "LTM Rev Growth", "LTM EBITDA", "LTM EBITDA Margin",
        "LTM EV / Rev", "LTM EV / EBITDA", "Fwd P / E", "Beta"
    ]
    style_col_headers(ws_cmp, 4, cmp_hdrs)
    style_section(ws_cmp, 5, 14, "FINANCIAL INFORMATION, INDEX & ANALYTICS PEER GROUP (EXCL. MSCI IN SUMMARY STATS)")

    # Peers: (name, ticker, price, mcap, ev, ltm_rev, rev_g, ltm_ebitda, fwd_eps, beta, src_date)
    # Net Debt = EV - Mcap (computed cleanly as input so EV = Mcap + Net Debt formula!)
    peers = [
        ("S&P Global Inc.",              "SPGI", 461.24, 133710.0, 150320.0, 15911.0, 0.060, 8386.0, 20.16, 1.00, "Finviz Nov 27, 2026"),
        ("Moody's Corporation",          "MCO",  487.94,  84120.0,  90140.0,  8176.0, 0.090, 4247.0, 18.58, 1.27, "Finviz Nov 27, 2026"),
        ("Intercontinental Exchange",    "ICE",  178.49,  99750.0, 117650.0, 13478.0, 0.135, 7854.0,  8.92, 0.79, "Finviz Nov 27, 2026"),
        ("Nasdaq, Inc.",                 "NDAQ", 109.14,  60570.0,  69470.0,  9142.0, 0.119, 3468.0,  4.74, 0.93, "Finviz Nov 27, 2026"),
        ("Verisk Analytics, Inc.",       "VRSK", 203.76,  26140.0,  30210.0,  3177.0, 0.049, 1748.0,  8.70, 0.63, "Finviz Nov 27, 2026"),
        ("FactSet Research Systems",     "FDS",  323.12,  11390.0,  12660.0,  2476.0, 0.067,  969.0, 21.74, 0.68, "Finviz Nov 27, 2026"),
        ("Morningstar, Inc.",            "MORN", 239.24,   8880.0,  10210.0,  2621.0, 0.094,  838.0, 14.96, 0.85, "Finviz Nov 25, 2026"),
    ]

    for idx, (nm, tkr, px, mc, ev, rev, rg, ebitda, feps, beta, src) in enumerate(peers):
        r = 6 + idx
        nd = round(ev - mc, 1)
        set_cell(ws_cmp, r, 1, nm, font=F_LABEL, align=AL_LEFT, border=B_DATA)
        set_cell(ws_cmp, r, 2, tkr, font=F_LABEL_B, align=AL_CENTER, border=B_DATA)
        set_cell(ws_cmp, r, 3, px, fmt=FMT_PRICE, font=F_INPUT, border=B_DATA, comment=src)
        set_cell(ws_cmp, r, 4, mc, fmt=FMT_CURR0, font=F_INPUT, border=B_DATA, comment=src)
        set_cell(ws_cmp, r, 5, nd, fmt=FMT_CURR0, font=F_INPUT, border=B_DATA, comment=f"Net Debt + Pref/NCI implied by EV - MktCap ({src})")
        set_cell(ws_cmp, r, 6, f"=D{r}+E{r}", fmt=FMT_CURR0, font=F_FORM, border=B_DATA)
        set_cell(ws_cmp, r, 7, rev, fmt=FMT_CURR0, font=F_INPUT, border=B_DATA, comment=src)
        set_cell(ws_cmp, r, 8, rg, fmt=FMT_PCT, font=F_INPUT, border=B_DATA, comment=src)
        set_cell(ws_cmp, r, 9, ebitda, fmt=FMT_CURR0, font=F_INPUT, border=B_DATA, comment=src)
        set_cell(ws_cmp, r, 10, f"=IFERROR(I{r}/G{r},\"NM\")", fmt=FMT_PCT, font=F_FORM, border=B_DATA)
        set_cell(ws_cmp, r, 11, f"=IFERROR(F{r}/G{r},\"NM\")", fmt=FMT_MULT, font=F_FORM, border=B_DATA)
        set_cell(ws_cmp, r, 12, f"=IFERROR(F{r}/I{r},\"NM\")", fmt=FMT_MULT, font=F_FORM, border=B_DATA)
        set_cell(ws_cmp, r, 13, f"=IFERROR(C{r}/{feps},\"NM\")", fmt=FMT_MULT, font=F_FORM, border=B_DATA, comment=f"Fwd EPS ${feps:.2f} ({src})")
        set_cell(ws_cmp, r, 14, beta, fmt="0.00", font=F_INPUT, border=B_DATA, comment=src)

    # Mandatory Quartile Summary Statistics (Rows 14-18: Max, 75th, Median, 25th, Min)
    style_section(ws_cmp, 13, 14, "PEER GROUP SUMMARY STATISTICS (EXCLUDING SUBJECT COMPANY MSCI)")
    stat_defs = [
        (14, "Maximum",         "MAX"),
        (15, "75th Percentile", "PERCENTILE_75"),
        (16, "Median",          "MEDIAN"),
        (17, "25th Percentile", "PERCENTILE_25"),
        (18, "Minimum",         "MIN"),
    ]
    for r, lbl, fn in stat_defs:
        is_med = (r == 16)
        fl = FILL_KEY if is_med else FILL_TOTAL
        bd = B_SUBTOT if is_med else B_DATA
        set_cell(ws_cmp, r, 1, lbl, font=F_LABEL_B if is_med else F_LABEL, align=AL_LEFT, fill=fl, border=bd)
        set_cell(ws_cmp, r, 2, "Peers", font=F_ITAL, align=AL_CENTER, fill=fl, border=bd)
        for col, fmt in [(4, FMT_CURR0), (6, FMT_CURR0), (7, FMT_CURR0), (8, FMT_PCT), (9, FMT_CURR0), (10, FMT_PCT), (11, FMT_MULT), (12, FMT_MULT), (13, FMT_MULT), (14, "0.00")]:
            cl = get_column_letter(col)
            if fn == "PERCENTILE_75":
                f_s = f"=PERCENTILE({cl}6:{cl}12,0.75)"
            elif fn == "PERCENTILE_25":
                f_s = f"=PERCENTILE({cl}6:{cl}12,0.25)"
            else:
                f_s = f"={fn}({cl}6:{cl}12)"
            set_cell(ws_cmp, r, col, f_s, fmt=fmt, font=F_FORM_B if is_med else F_FORM, fill=fl, border=bd)

    # Subject Company MSCI Row (Row 20 — 100% live linked to WACC, BS, IS!)
    style_section(ws_cmp, 19, 14, "SUBJECT COMPANY BENCHMARKING (MSCI INC. — LIVE MODEL LINKS)")
    set_cell(ws_cmp, 20, 1, "MSCI Inc. (Subject Company)", font=F_LABEL_B, align=AL_LEFT, fill=FILL_KEY, border=B_TOTAL)
    set_cell(ws_cmp, 20, 2, "MSCI", font=F_LABEL_B, align=AL_CENTER, fill=FILL_KEY, border=B_TOTAL)
    set_cell(ws_cmp, 20, 3, "=WACC!C7", fmt=FMT_PRICE, font=F_LINK_B, fill=FILL_KEY, border=B_TOTAL)
    set_cell(ws_cmp, 20, 4, "=WACC!C12", fmt=FMT_CURR0, font=F_LINK_B, fill=FILL_KEY, border=B_TOTAL)
    set_cell(ws_cmp, 20, 5, "='Balance Sheet'!G37", fmt=FMT_CURR0, font=F_LINK_B, fill=FILL_KEY, border=B_TOTAL)
    set_cell(ws_cmp, 20, 6, "=D20+E20", fmt=FMT_CURR0, font=F_FORM_B, fill=FILL_KEY, border=B_TOTAL)
    set_cell(ws_cmp, 20, 7, "='Income Statement'!G6", fmt=FMT_CURR0, font=F_LINK_B, fill=FILL_KEY, border=B_TOTAL)
    set_cell(ws_cmp, 20, 8, "=IFERROR(('Income Statement'!G6/3056.0)-1,0)", fmt=FMT_PCT, font=F_FORM_B, fill=FILL_KEY, border=B_TOTAL, comment="LTM Q3 26 Rev $3,432.4M vs prior LTM Q3 25 $3,056.0M (+12.3% YoY)")
    set_cell(ws_cmp, 20, 9, "='Income Statement'!G19", fmt=FMT_CURR0, font=F_LINK_B, fill=FILL_KEY, border=B_TOTAL)
    set_cell(ws_cmp, 20, 10, "=IFERROR(I20/G20,\"NM\")", fmt=FMT_PCT, font=F_FORM_B, fill=FILL_KEY, border=B_TOTAL)
    set_cell(ws_cmp, 20, 11, "=IFERROR(F20/G20,\"NM\")", fmt=FMT_MULT, font=F_FORM_B, fill=FILL_KEY, border=B_TOTAL)
    set_cell(ws_cmp, 20, 12, "=IFERROR(F20/I20,\"NM\")", fmt=FMT_MULT, font=F_FORM_B, fill=FILL_KEY, border=B_TOTAL)
    set_cell(ws_cmp, 20, 13, "=IFERROR(C20/'Income Statement'!I37,\"NM\")", fmt=FMT_MULT, font=F_FORM_B, fill=FILL_KEY, border=B_TOTAL, comment="MSCI Price / FY2027E Adjusted Diluted EPS")
    set_cell(ws_cmp, 20, 14, "=WACC!C18", fmt="0.00", font=F_LINK_B, fill=FILL_KEY, border=B_TOTAL)

    # Row 21: MSCI Premium / (Discount) vs Peer Median
    set_cell(ws_cmp, 21, 1, "MSCI Premium / (Discount) vs. Peer Median", font=F_ITAL, align=AL_LEFT, border=B_DATA)
    set_cell(ws_cmp, 21, 2, "%", font=F_ITAL, align=AL_CENTER, border=B_DATA)
    for col in (11, 12, 13):
        cl = get_column_letter(col)
        set_cell(ws_cmp, 21, col, f"=IFERROR({cl}20/{cl}16-1,0)", fmt="+0.0%;-0.0%;0.0%", font=F_FORM_B, border=B_DATA)

    # Section 2: Implied MSCI Valuation from Peer Multiples (Rows 23-30)
    style_section(ws_cmp, 23, 14, "IMPLIED MSCI SHARE PRICE FROM PEER MULTIPLES (QUALITY-ADJUSTED & QUARTILE RANGES)")
    style_col_headers(ws_cmp, 24, [
        "Valuation Multiple Methodology", "MSCI Metric ($M / $)",
        "Low Multiple", "Selected Mid", "High Multiple",
        "Implied EV (Mid)", "Less: Net Debt", "Implied Equity (Mid)",
        "Low Price", "Mid Price", "High Price", "Implied Return (Mid)", "Basis / Justification", ""
    ])
    ws_cmp.merge_cells("M24:N24")

    # Selected Mid Multiples:
    # 1. FY2027E EV/EBITDA: Peer 75th LTM = 19.0x, MCO = 21.2x, MSCI current LTM = 24.9x -> Low 19.5x / Mid 22.5x / High 25.0x on FY27E GAAP EBITDA (IS!I19 ~$2,404M)!
    #    Check: 22.5 * 2,404 = $54,090M EV - $6,499M ND = $47,591M Equity / 72.12M = ~$660/sh!
    # 2. FY2027E P/E (Adjusted EPS): Peer Median 22.9x, MCO 26.3x -> Low 24.0x / Mid 27.5x / High 31.0x on FY27E Adj EPS (IS!I37 ~$23.40)!
    #    Check: 27.5 * $23.40 = ~$644/sh!
    # 3. FY2027E EV/Revenue: Peer Max 11.0x (MCO), MSCI current 15.3x (58% higher margin than peer median!) -> Low 12.0x / Mid 13.8x / High 15.5x on FY27E Rev (IS!I6 ~$3,925M)!
    #    Check: 13.8 * 3,925 = $54,165M EV - $6,499M ND = $47,666M / 72.12M = ~$661/sh!
    cmp_val_rows = [
        (25, "FY2027E EV / EBITDA", "='Income Statement'!I19", 19.5, 22.5, 25.0, True, "Modest premium to MCO (21.2x) for +950 bps superior EBITDA margin & 95% retention"),
        (26, "FY2027E P / E (Adjusted EPS)", "='Income Statement'!I37", 24.0, 27.5, 31.0, False, "Anchored to MCO (26.3x Fwd P/E) & SPGI/VRSK (~23x) with quality premium"),
        (27, "FY2027E EV / Revenue", "='Income Statement'!I6", 12.0, 13.8, 15.5, True, "Reflects MSCI's industry-leading 61%+ EBITDA margin (~950 bps above peer median)"),
    ]
    for r, lbl, metric_f, m_lo, m_mid, m_hi, is_ev, just in cmp_val_rows:
        set_cell(ws_cmp, r, 1, lbl, font=F_LABEL_B, align=AL_LEFT, border=B_DATA)
        set_cell(ws_cmp, r, 2, metric_f, fmt=FMT_CURR if is_ev else FMT_PRICE, font=F_LINK, border=B_DATA)
        set_cell(ws_cmp, r, 3, m_lo, fmt=FMT_MULT, font=F_INPUT, border=B_DATA, comment=just)
        set_cell(ws_cmp, r, 4, m_mid, fmt=FMT_MULT, font=F_INPUT_B, border=B_DATA, comment=just)
        set_cell(ws_cmp, r, 5, m_hi, fmt=FMT_MULT, font=F_INPUT, border=B_DATA, comment=just)
        if is_ev:
            set_cell(ws_cmp, r, 6, f"=B{r}*D{r}", fmt=FMT_CURR0, font=F_FORM, border=B_DATA)
            set_cell(ws_cmp, r, 7, "=-E20", fmt=FMT_CURR0, font=F_FORM, border=B_DATA)
            set_cell(ws_cmp, r, 8, f"=F{r}+G{r}", fmt=FMT_CURR0, font=F_FORM, border=B_DATA)
            set_cell(ws_cmp, r, 9, f"=(B{r}*C{r}-E20)/WACC!C11", fmt=FMT_PRICE, font=F_FORM, border=B_DATA)
            set_cell(ws_cmp, r, 10, f"=H{r}/WACC!C11", fmt=FMT_PRICE, font=F_FORM_B, fill=FILL_KEY, border=B_DATA)
            set_cell(ws_cmp, r, 11, f"=(B{r}*E{r}-E20)/WACC!C11", fmt=FMT_PRICE, font=F_FORM, border=B_DATA)
        else:
            set_cell(ws_cmp, r, 6, "-", font=F_ITAL, align=AL_CENTER, border=B_DATA)
            set_cell(ws_cmp, r, 7, "-", font=F_ITAL, align=AL_CENTER, border=B_DATA)
            set_cell(ws_cmp, r, 8, f"=J{r}*WACC!C11", fmt=FMT_CURR0, font=F_FORM, border=B_DATA)
            set_cell(ws_cmp, r, 9, f"=B{r}*C{r}", fmt=FMT_PRICE, font=F_FORM, border=B_DATA)
            set_cell(ws_cmp, r, 10, f"=B{r}*D{r}", fmt=FMT_PRICE, font=F_FORM_B, fill=FILL_KEY, border=B_DATA)
            set_cell(ws_cmp, r, 11, f"=B{r}*E{r}", fmt=FMT_PRICE, font=F_FORM, border=B_DATA)
        set_cell(ws_cmp, r, 12, f"=J{r}/C20-1", fmt="+0.0%;-0.0%;0.0%", font=F_FORM_B, border=B_DATA)
        ws_cmp.merge_cells(start_row=r, start_column=13, end_row=r, end_column=14)
        set_cell(ws_cmp, r, 13, just, font=F_ITAL, align=AL_LEFT, border=B_DATA)

    configure_print(ws_cmp, [28, 9, 11, 12, 11, 13, 12, 12, 12, 13, 11, 13, 14, 14], "C5")

    # =========================================================================
    # TAB 9: VALUATION SUMMARY (Weighted Target Price, Rating & Football Field)
    # =========================================================================
    style_banner(ws_val, 8,
        "MSCI INC. (NYSE: MSCI) — VALUATION SUMMARY, 12-MONTH PRICE TARGET & INVESTMENT RATING",
        "DRAFT — FOR INTERNAL ANALYST REVIEW ONLY | Valuation Date: November 28, 2026 | Rating Scale: Buy >= +15%, Hold -10% to +15%, Sell <= -10%")

    # Section 1: Weighted Target Price Build (Rows 4-13)
    style_section(ws_val, 4, 8, "1. WEIGHTED 12-MONTH PRICE TARGET RECONCILIATION (ACTIVE SCENARIO LIVE LINKS)")
    style_col_headers(ws_val, 5, [
        "Valuation Methodology", "Weight", "Low ($/sh)", "Base / Mid ($/sh)", "High ($/sh)",
        "Weighted Contribution", "Implied Return (Mid)", "Methodology Notes"
    ])

    # Weights:
    # 1. 10Y DCF — Exit Multiple Method (20.0x Yr10 EBITDA @ 9.43% WACC): 35%
    # 2. 10Y DCF — Perpetuity Growth Method (3.25% g @ 9.43% WACC):      25%
    # 3. Comparable Companies — FY2027E EV / EBITDA (22.5x):             25%
    # 4. Comparable Companies — FY2027E P / E (27.5x Adj. EPS):          15%
    # Total Weight = 100% (60% Intrinsic DCF / 40% Relative Comps)
    val_methods = [
        (6, "10-Year DCF — Exit Multiple (Yr10 EV/EBITDA)",  0.35, "=DCF!C64", "=DCF!E40", "=DCF!G60", "60% total DCF weight; captures franchise exit value at Yr10 maturity (20.0x)"),
        (7, "10-Year DCF — Perpetuity Growth (Gordon)",      0.25, "=DCF!C56", "=DCF!C40", "=DCF!G52", "Anchors intrinsic cash-flow floor in 4.93% US 10Y Treasury regime (g = 3.25%)"),
        (8, "Comparable Companies — FY2027E EV / EBITDA",    0.25, "='Comparable Companies'!I25", "='Comparable Companies'!J25", "='Comparable Companies'!K25", "Peer-relative benchmark (22.5x Mid; quality premium vs MCO 21.2x / SPGI 17.9x)"),
        (9, "Comparable Companies — FY2027E P / E (Adj.)",   0.15, "='Comparable Companies'!I26", "='Comparable Companies'!J26", "='Comparable Companies'!K26", "Earnings-based multiple (27.5x FY27E Adj EPS; vs MCO 26.3x Fwd P/E)"),
    ]
    for r, lbl, wt, f_lo, f_mid, f_hi, note in val_methods:
        set_cell(ws_val, r, 1, lbl, font=F_LABEL_B, align=AL_LEFT, border=B_DATA)
        set_cell(ws_val, r, 2, wt, fmt=FMT_PCT, font=F_INPUT, border=B_DATA, comment=note)
        set_cell(ws_val, r, 3, f_lo, fmt=FMT_PRICE, font=F_LINK, border=B_DATA)
        set_cell(ws_val, r, 4, f_mid, fmt=FMT_PRICE, font=F_LINK_B, border=B_DATA)
        set_cell(ws_val, r, 5, f_hi, fmt=FMT_PRICE, font=F_LINK, border=B_DATA)
        set_cell(ws_val, r, 6, f"=B{r}*D{r}", fmt=FMT_PRICE, font=F_FORM, border=B_DATA)
        set_cell(ws_val, r, 7, f"=D{r}/WACC!C7-1", fmt="+0.0%;-0.0%;0.0%", font=F_FORM, border=B_DATA)
        set_cell(ws_val, r, 8, note, font=F_ITAL, align=AL_LEFT, border=B_DATA)

    # Row 10: Blended 12-Month Target Price
    set_cell(ws_val, 10, 1, "BLENDED 12-MONTH PRICE TARGET", font=F_LABEL_B, align=AL_LEFT, fill=FILL_KEY, border=B_TOTAL)
    set_cell(ws_val, 10, 2, "=SUM(B6:B9)", fmt=FMT_PCT, font=F_FORM_B, fill=FILL_KEY, border=B_TOTAL)
    set_cell(ws_val, 10, 3, "=SUMPRODUCT(B6:B9,C6:C9)", fmt=FMT_PRICE, font=F_FORM_B, fill=FILL_KEY, border=B_TOTAL)
    set_cell(ws_val, 10, 4, "=SUM(F6:F9)", fmt=FMT_PRICE, font=F_FORM_B, fill=FILL_KEY, border=B_TOTAL)
    set_cell(ws_val, 10, 5, "=SUMPRODUCT(B6:B9,E6:E9)", fmt=FMT_PRICE, font=F_FORM_B, fill=FILL_KEY, border=B_TOTAL)
    set_cell(ws_val, 10, 6, "=SUM(F6:F9)", fmt=FMT_PRICE, font=F_FORM_B, fill=FILL_KEY, border=B_TOTAL)
    set_cell(ws_val, 10, 7, "=D10/WACC!C7-1", fmt="+0.0%;-0.0%;0.0%", font=F_FORM_B, fill=FILL_KEY, border=B_TOTAL)
    set_cell(ws_val, 10, 8, "60% Intrinsic DCF / 40% Quality-Adjusted Peer Comps", font=F_LABEL_B, align=AL_LEFT, fill=FILL_KEY, border=B_TOTAL)

    # Row 11-13: Current Price, Implied Return, Standardized Rating
    set_cell(ws_val, 11, 1, "Current Share Price (Close Nov 27, 2026)", font=F_LABEL, align=AL_LEFT, border=B_DATA)
    set_cell(ws_val, 11, 4, "=WACC!C7", fmt=FMT_PRICE, font=F_LINK_B, border=B_DATA)
    set_cell(ws_val, 11, 8, "NYSE closing price Nov 27, 2026 (Finviz / Investing.com)", font=F_ITAL, align=AL_LEFT, border=B_DATA)

    set_cell(ws_val, 12, 1, "Implied 12-Month Total Return (incl. 1.29% Div Yield)", font=F_LABEL, align=AL_LEFT, border=B_DATA)
    set_cell(ws_val, 12, 4, "=G10+('Income Statement'!H30/WACC!C7)", fmt="+0.0%;-0.0%;0.0%", font=F_FORM_B, border=B_DATA)
    set_cell(ws_val, 12, 8, "Price appreciation + $8.20/sh annualized dividend yield", font=F_ITAL, align=AL_LEFT, border=B_DATA)

    set_cell(ws_val, 13, 1, "STANDARDIZED INVESTMENT RATING", font=F_LABEL_B, align=AL_LEFT, fill=FILL_INPUT, border=B_TOTAL)
    set_cell(ws_val, 13, 4, '=IF(G10>=0.15,"BUY",IF(G10<=-0.10,"SELL","HOLD"))', font=F_FORM_B, align=AL_CENTER, fill=FILL_INPUT, border=B_TOTAL)
    set_cell(ws_val, 13, 7, "=G10", fmt="+0.0%;-0.0%;0.0%", font=F_FORM_B, fill=FILL_INPUT, border=B_TOTAL)
    set_cell(ws_val, 13, 8, "Standardized Thresholds: Buy >= +15%, Hold -10% to +15%, Sell <= -10%", font=F_LABEL_B, align=AL_LEFT, fill=FILL_INPUT, border=B_TOTAL)

    # Section 2: Football Field Valuation Ranges (Rows 15-22)
    style_section(ws_val, 15, 8, "2. FOOTBALL FIELD VALUATION RANGE SUMMARY ($/SHARE)")
    style_col_headers(ws_val, 16, ["Valuation Method / Reference", "Low ($/sh)", "Midpoint ($/sh)", "High ($/sh)", "Spread ($/sh)", "vs. Current (Mid)", "Source Reference", ""])
    ws_val.merge_cells("G16:H16")
    ff_rows = [
        (17, "52-Week Trading Range (Nov 2025 - Nov 2026)", 501.08, 637.41, 681.04, "Finviz 52W Low / Current / 52W High", True),
        (18, "10Y DCF — Perpetuity Growth (WACC +/-50bp, g +/-25bp)", "=DCF!D55", "=DCF!C40", "=DCF!F53", "DCF Tab Table 3A (Tight Institutional Band)", False),
        (19, "10Y DCF — Exit Multiple (18.0x - 22.0x @ WACC +/-50bp)", "=DCF!D63", "=DCF!E40", "=DCF!F61", "DCF Tab Table 3B (Tight Institutional Band)", False),
        (20, "Comparable Companies — FY2027E EV / EBITDA (19.5x-25.0x)", "='Comparable Companies'!I25", "='Comparable Companies'!J25", "='Comparable Companies'!K25", "Comparable Companies Row 25", False),
        (21, "Comparable Companies — FY2027E P / E (24.0x-31.0x)", "='Comparable Companies'!I26", "='Comparable Companies'!J26", "='Comparable Companies'!K26", "Comparable Companies Row 26", False),
        (22, "Comparable Companies — FY2027E EV / Revenue (12.0x-15.5x)", "='Comparable Companies'!I27", "='Comparable Companies'!J27", "='Comparable Companies'!K27", "Comparable Companies Row 27", False),
        (23, "Wall Street Consensus Target Range (11 Buy / 1 Hold)", 580.00, 696.94, 760.00, "Finviz / Street Consensus Mean $696.94 (Nov 27, 2026)", True),
    ]
    for r, lbl, lo, mid, hi, src, is_inp in ff_rows:
        set_cell(ws_val, r, 1, lbl, font=F_LABEL, align=AL_LEFT, border=B_DATA)
        set_cell(ws_val, r, 2, lo, fmt=FMT_PRICE, font=F_INPUT if is_inp else F_LINK, border=B_DATA)
        set_cell(ws_val, r, 3, mid, fmt=FMT_PRICE, font=F_INPUT_B if is_inp else F_LINK_B, border=B_DATA)
        set_cell(ws_val, r, 4, hi, fmt=FMT_PRICE, font=F_INPUT if is_inp else F_LINK, border=B_DATA)
        set_cell(ws_val, r, 5, f"=D{r}-B{r}", fmt=FMT_PRICE, font=F_FORM, border=B_DATA)
        set_cell(ws_val, r, 6, f"=C{r}/WACC!C7-1", fmt="+0.0%;-0.0%;0.0%", font=F_FORM, border=B_DATA)
        ws_val.merge_cells(start_row=r, start_column=7, end_row=r, end_column=8)
        set_cell(ws_val, r, 7, src, font=F_ITAL, align=AL_LEFT, border=B_DATA)

    # Section 3: Implied Valuation Multiples at Current Price vs. Target Price (Rows 25-31)
    style_section(ws_val, 25, 8, "3. IMPLIED TRADING MULTIPLES — CURRENT PRICE ($637.41) VS. 12M PRICE TARGET")
    style_col_headers(ws_val, 26, ["Implied Multiple", "Metric Basis", "At Current Price", "At 12M Target", "Peer Median (LTM)", "Delta vs. Current", "Commentary", ""])
    ws_val.merge_cells("G26:H26")
    mult_rows = [
        (27, "EV / LTM Revenue",          "LTM Q3 26A", "=(WACC!C7*WACC!C11+'Balance Sheet'!G37)/'Income Statement'!G6",  "=(D10*WACC!C11+'Balance Sheet'!G37)/'Income Statement'!G6",  "='Comparable Companies'!K16", "Reflects 61.4% EBITDA margin (+950 bps vs peers)"),
        (28, "EV / FY2027E Revenue",      "FY2027E",    "=(WACC!C7*WACC!C11+'Balance Sheet'!G37)/'Income Statement'!I6",  "=(D10*WACC!C11+'Balance Sheet'!G37)/'Income Statement'!I6",  "='Comparable Companies'!K16", "Compresses ~2.0x in 12 months on ~11% revenue growth"),
        (29, "EV / LTM GAAP EBITDA",      "LTM Q3 26A", "=(WACC!C7*WACC!C11+'Balance Sheet'!G37)/'Income Statement'!G19", "=(D10*WACC!C11+'Balance Sheet'!G37)/'Income Statement'!G19", "='Comparable Companies'!L16", "SBC kept inside GAAP & Adj. EBITDA (high quality)"),
        (30, "EV / FY2027E GAAP EBITDA",  "FY2027E",    "=(WACC!C7*WACC!C11+'Balance Sheet'!G37)/'Income Statement'!I19", "=(D10*WACC!C11+'Balance Sheet'!G37)/'Income Statement'!I19", "='Comparable Companies'!L16", "Near MCO (21.2x LTM) on forward EBITDA"),
        (31, "P / E (FY2027E Adj. EPS)",  "FY2027E",    "=WACC!C7/'Income Statement'!I37",                                 "=D10/'Income Statement'!I37",                                 "='Comparable Companies'!M16", "Consistent with 13%-15% long-term EPS compounding"),
        (32, "FCF Yield (FY2027E)",       "FY2027E",    "='Cash Flow Statement'!I23/(WACC!C7*WACC!C11)",                  "='Cash Flow Statement'!I23/(D10*WACC!C11)",                  0.042,                          "High cash conversion funding $1.2B/yr buybacks + $600M div"),
    ]
    for r, lbl, bas, f_cur, f_tgt, f_peer, cmt in mult_rows:
        is_pct = (r == 32)
        fmt = FMT_PCT2 if is_pct else FMT_MULT
        set_cell(ws_val, r, 1, lbl, font=F_LABEL_B, align=AL_LEFT, border=B_DATA)
        set_cell(ws_val, r, 2, bas, font=F_ITAL, align=AL_CENTER, border=B_DATA)
        set_cell(ws_val, r, 3, f_cur, fmt=fmt, font=F_FORM, border=B_DATA)
        set_cell(ws_val, r, 4, f_tgt, fmt=fmt, font=F_FORM_B, fill=FILL_TOTAL, border=B_DATA)
        set_cell(ws_val, r, 5, f_peer, fmt=fmt, font=F_LINK if isinstance(f_peer, str) else F_INPUT, border=B_DATA)
        set_cell(ws_val, r, 6, f"=D{r}-C{r}", fmt="+0.00%;-0.00%;0.00%" if is_pct else "+0.0\"x\";-0.0\"x\";0.0\"x\"", font=F_FORM, border=B_DATA)
        ws_val.merge_cells(start_row=r, start_column=7, end_row=r, end_column=8)
        set_cell(ws_val, r, 7, cmt, font=F_ITAL, align=AL_LEFT, border=B_DATA)

    configure_print(ws_val, [42, 11, 13, 14, 13, 15, 14, 44], "A5")

    OUT_PATH.parent.mkdir(parents=True, exist_ok=True)
    wb.save(OUT_PATH)
    print(f"Saved workbook to {OUT_PATH}")

if __name__ == "__main__":
    build_workbook()

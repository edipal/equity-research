#!/usr/bin/env python3
"""
S&P Global Inc. (NYSE: SPGI) — Institutional 9-Tab Financial & Valuation Model
Date: 2026-11-28 (Market Close: 2026-11-27)
Basis: Continuing Operations (Post-July 1, 2026 Mobility Global Spin-Off & July 6, 2026 Segment Recast)

Primary Data Sources:
- FY2025 Form 10-K (filed 2026-02-11)
- Form 8-K/A Recast Segment Results (filed 2026-07-06)
- Form 8-K Unaudited Pro Forma Continuing Operations (filed 2026-10-23)
- Q3 2026 Earnings Release Form 8-K (filed 2026-10-27)
- Q3 2026 Form 10-Q (filed 2026-10-28)
- Form 8-K $2.0B Senior Notes Offering (filed 2026-11-17 / 2026-11-18)
- Market Data & Peer Multiples via Yahoo Finance / CBOE ^TNX as of 2026-11-27 close
"""

from pathlib import Path
import openpyxl
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
from openpyxl.utils import get_column_letter
from openpyxl.comments import Comment
from openpyxl.worksheet.datavalidation import DataValidation
from openpyxl.workbook.defined_name import DefinedName

OUTPUT_PATH = Path("research/companies/SPGI/models/SPGI_Financial_Model_2026-11-28.xlsx")
OUTPUT_PATH.parent.mkdir(parents=True, exist_ok=True)

# Institutional Styling Palette (Calibri, Blues & Greys only)
FONT_NAME = "Calibri"
NAVY = "1F4E79"
LIGHT_BLUE = "D9E1F2"
MED_BLUE = "BDD7EE"
LIGHT_GREY = "F2F2F2"
WHITE = "FFFFFF"
BLUE_FONT = "0000FF"
BLACK_FONT = "000000"
GREEN_FONT = "008000"
RED_FONT = "9C0006"

FILL_NAVY = PatternFill("solid", fgColor=NAVY)
FILL_LBLUE = PatternFill("solid", fgColor=LIGHT_BLUE)
FILL_MBLUE = PatternFill("solid", fgColor=MED_BLUE)
FILL_GREY = PatternFill("solid", fgColor=LIGHT_GREY)
FILL_WHITE = PatternFill("solid", fgColor=WHITE)

FONT_BANNER = Font(name=FONT_NAME, size=13, bold=True, color=WHITE)
FONT_SUBBANNER = Font(name=FONT_NAME, size=10, italic=True, color=WHITE)
FONT_SEC = Font(name=FONT_NAME, size=10, bold=True, color=WHITE)
FONT_HDR = Font(name=FONT_NAME, size=10, bold=True, color=BLACK_FONT)
FONT_INPUT = Font(name=FONT_NAME, size=10, bold=False, color=BLUE_FONT)
FONT_INPUT_B = Font(name=FONT_NAME, size=10, bold=True, color=BLUE_FONT)
FONT_FORM = Font(name=FONT_NAME, size=10, bold=False, color=BLACK_FONT)
FONT_FORM_B = Font(name=FONT_NAME, size=10, bold=True, color=BLACK_FONT)
FONT_FORM_I = Font(name=FONT_NAME, size=9, italic=True, color="404040")
FONT_LINK = Font(name=FONT_NAME, size=10, bold=False, color=GREEN_FONT)
FONT_LINK_B = Font(name=FONT_NAME, size=10, bold=True, color=GREEN_FONT)
FONT_NOTE = Font(name=FONT_NAME, size=8.5, italic=True, color="595959")

THIN = Side(style="thin", color="BFBFBF")
MED_NAVY = Side(style="medium", color=NAVY)
DOUBLE = Side(style="double", color=BLACK_FONT)
THIN_BLK = Side(style="thin", color=BLACK_FONT)

BDR_DATA = Border(left=THIN, right=THIN, top=THIN, bottom=THIN)
BDR_SUB = Border(top=THIN_BLK, bottom=THIN_BLK)
BDR_TOT = Border(top=THIN_BLK, bottom=DOUBLE)
BDR_HDR = Border(top=MED_NAVY, bottom=MED_NAVY, left=THIN, right=THIN)

FMT_CURR = "$#,##0;($#,##0);\"-\""
FMT_CURR_DEC = "$#,##0.00;($#,##0.00);\"-\""
FMT_NUM = "#,##0;(#,##0);\"-\""
FMT_NUM1 = "#,##0.0;(#,##0.0);\"-\""
FMT_NUM2 = "#,##0.00;(#,##0.00);\"-\""
FMT_PCT = "0.0%"
FMT_PCT2 = "0.00%"
FMT_MULT = "0.0\"x\""
FMT_INT = "#,##0"


def style_banner(ws, max_col, title, subtitle):
    ws.merge_cells(start_row=1, start_column=1, end_row=1, end_column=max_col)
    ws.merge_cells(start_row=2, start_column=1, end_row=2, end_column=max_col)
    c1 = ws.cell(1, 1, title)
    c2 = ws.cell(2, 1, subtitle)
    c1.font = FONT_BANNER
    c2.font = FONT_SUBBANNER
    c1.alignment = Alignment(horizontal="left", vertical="center", indent=1)
    c2.alignment = Alignment(horizontal="left", vertical="center", indent=1)
    for r in (1, 2):
        for col in range(1, max_col + 1):
            ws.cell(r, col).fill = FILL_NAVY
    ws.row_dimensions[1].height = 24
    ws.row_dimensions[2].height = 17


def style_section(ws, row, max_col, text):
    ws.merge_cells(start_row=row, start_column=1, end_row=row, end_column=max_col)
    c = ws.cell(row, 1, text)
    c.font = FONT_SEC
    c.alignment = Alignment(horizontal="left", vertical="center", indent=1)
    for col in range(1, max_col + 1):
        ws.cell(row, col).fill = FILL_NAVY
    ws.row_dimensions[row].height = 19


def style_col_headers(ws, row, headers, start_col=1):
    for i, h in enumerate(headers):
        col = start_col + i
        c = ws.cell(row, col, h)
        c.font = FONT_HDR
        c.fill = FILL_LBLUE
        c.border = BDR_HDR
        c.alignment = Alignment(horizontal="left" if i == 0 else "center", vertical="center", wrap_text=True)
    ws.row_dimensions[row].height = 24


def set_cell(ws, row, col, val, fmt=None, style="formula", bold=False, fill=None, border=None, align="right", comment=None):
    c = ws.cell(row, col, val)
    if style == "input":
        c.font = FONT_INPUT_B if bold else FONT_INPUT
        c.fill = fill if fill else FILL_GREY
    elif style == "link":
        c.font = FONT_LINK_B if bold else FONT_LINK
        if fill:
            c.fill = fill
    elif style == "label":
        c.font = FONT_FORM_B if bold else FONT_FORM
        if fill:
            c.fill = fill
        align = "left"
    elif style == "note":
        c.font = FONT_NOTE
        align = "left"
    else:
        c.font = FONT_FORM_B if bold else FONT_FORM
        if fill:
            c.fill = fill
    if fmt:
        c.number_format = fmt
    if border:
        c.border = border
    c.alignment = Alignment(horizontal=align, vertical="center")
    if comment:
        c.comment = Comment(comment, "SPGI Coverage Model")
    return c


def auto_fit_widths(ws, custom_widths=None):
    custom_widths = custom_widths or {}
    for col_cells in ws.columns:
        col_idx = col_cells[0].column
        letter = get_column_letter(col_idx)
        if col_idx in custom_widths:
            ws.column_dimensions[letter].width = custom_widths[col_idx]
            continue
        max_len = 10
        for cell in col_cells:
            if cell.row in (1, 2):
                continue
            v = cell.value
            if v is None:
                continue
            s = str(v)
            if s.startswith("="):
                max_len = max(max_len, 13)
            else:
                max_len = max(max_len, min(len(s) + 3, 42))
        ws.column_dimensions[letter].width = max(max_len, 11)


def add_named_range(wb, name, sheet_title, coord):
    dn = DefinedName(name=name, attr_text=f"'{sheet_title}'!${coord[0]}${coord[1:]}")
    wb.defined_names.add(dn)


def build_model():
    wb = openpyxl.Workbook()
    # Create all 9 institutional tabs in canonical order
    ws_exec = wb.active
    ws_exec.title = "Executive Summary"
    ws_assump = wb.create_sheet("Assumptions & Drivers")
    ws_rev = wb.create_sheet("Revenue Model")
    ws_is = wb.create_sheet("Income Statement")
    ws_bs = wb.create_sheet("Balance Sheet")
    ws_cf = wb.create_sheet("Cash Flow Statement")
    ws_sched = wb.create_sheet("Supporting Schedules")
    ws_dcf = wb.create_sheet("DCF")
    ws_comps = wb.create_sheet("Comps & SOTP")

    for ws in wb.worksheets:
        ws.views.sheetView[0].showGridLines = True

    # =========================================================================
    # TAB 2: ASSUMPTIONS & DRIVERS
    # =========================================================================
    # Columns: A=Label, B=FY2026E, C=FY2027E, D=FY2028E, E=FY2029E, F=FY2030E, G=Notes/Source
    style_banner(
        ws_assump, 7,
        "S&P GLOBAL INC. (NYSE: SPGI) — ASSUMPTIONS, SCENARIOS & DRIVERS",
        "DRAFT — FOR INTERNAL ANALYST REVIEW ONLY (NOT INVESTMENT ADVICE) | USD Millions except per-share & % | Continuing Ops (ex-Mobility)"
    )

    # Row 4: Master Scenario Selector
    set_cell(ws_assump, 4, 1, "Active Scenario Selector (1=Bear, 2=Base, 3=Bull):", style="label", bold=True, fill=FILL_MBLUE)
    c_case = set_cell(ws_assump, 4, 2, 2, fmt=FMT_INT, style="input", bold=True, fill=FILL_MBLUE, align="center",
                      comment="Scenario switch: 1=Bear, 2=Base, 3=Bull. Controls all 3 statements and DCF valuation. [ASSUMPTION]")
    set_cell(ws_assump, 4, 3, '=CHOOSE(INT(B4),"Bear Case","Base Case","Bull Case")', style="formula", bold=True, fill=FILL_MBLUE, align="center")
    set_cell(ws_assump, 4, 4, "Active Scenario Applied Across Workbook", style="note")
    dv = DataValidation(type="whole", operator="between", formula1=1, formula2=3, allow_blank=False)
    ws_assump.add_data_validation(dv)
    dv.add(c_case)
    add_named_range(wb, "Case", "Assumptions & Drivers", "B4")

    # Macro & Market Inputs (Rows 6-18)
    style_section(ws_assump, 6, 7, "1. MARKET, MACRO & WACC INPUTS (AS OF NOVEMBER 27, 2026 CLOSE)")
    style_col_headers(ws_assump, 7, ["Parameter", "Value", "Units", "Source / Basis", "", "", ""])
    macro_rows = [
        (8,  "Current Share Price (SPGI)", 461.24, FMT_CURR_DEC, "USD / share", "NYSE close 2026-11-27 (Yahoo Finance)"),
        (9,  "Risk-Free Rate (10-Year US Treasury)", 0.04936, FMT_PCT2, "%", "CBOE ^TNX / US 10Y Treasury close 2026-11-27 (4.936%)"),
        (10, "Equity Risk Premium (US Implied ERP)", 0.0450, FMT_PCT2, "%", "Damodaran / Institutional US Equity Risk Premium [ASSUMPTION]"),
        (11, "5-Year Monthly Equity Beta", 1.033, FMT_NUM2, "x", "Yahoo Finance 5Y monthly beta as of 2026-11-27"),
        (12, "Pre-Tax Cost of Debt (Market Yield)", 0.0579, FMT_PCT2, "%", "Weighted avg coupon of Nov 16, 2026 $2.0B Senior Notes (5.60%/5.80%/6.00%; Form 8-K filed 2026-11-17)"),
        (13, "Marginal / Statutory Effective Tax Rate", 0.2250, FMT_PCT2, "%", "Midpoint of SPGI FY2026 guidance (22%–23%, Q3 2026 ER filed 2026-10-27)"),
        (14, "Minimum Cash Balance Target", 1500.0, FMT_CURR, "$M", "Operating liquidity buffer (~10% of revenue; backs $2.0B CP facility) [ASSUMPTION]"),
        (15, "Cash Interest Rate (Yield on Cash)", 0.0400, FMT_PCT2, "%", "Short-term money market / T-bill yield [ASSUMPTION]"),
        (16, "Revolver / Commercial Paper Borrowing Rate", 0.0500, FMT_PCT2, "%", "SOFR + credit spread on $2.0B credit facility (Q3 2026 10-Q Note 4) [ASSUMPTION]"),
        (17, "Existing Long-Term Debt Avg Coupon", 0.0365, FMT_PCT2, "%", "Weighted avg fixed coupon on Sept 30, 2026 senior notes (Q3 2026 10-Q Note 4)"),
        (18, "CME Group Indices JV NCI Ownership Share", 0.2700, FMT_PCT2, "%", "27% minority stake in S&P Dow Jones Indices LLC (Q3 2026 10-Q Note 8)"),
    ]
    for r, lbl, val, fmt, unit, src in macro_rows:
        set_cell(ws_assump, r, 1, lbl, style="label")
        set_cell(ws_assump, r, 2, val, fmt=fmt, style="input", comment=f"Source: {src}")
        set_cell(ws_assump, r, 3, unit, style="label", align="center")
        ws_assump.merge_cells(start_row=r, start_column=4, end_row=r, end_column=7)
        set_cell(ws_assump, r, 4, src, style="note")

    # Scenario Driver Blocks: Uniform 18-row stride!
    # Driver list (15 rows per block):
    # +1: Ratings Transaction Rev Growth %
    # +2: Ratings Non-Transaction Rev Growth %
    # +3: Indices Asset-Linked Fees Growth %
    # +4: Indices ETD & Data Subscriptions Growth %
    # +5: Energy (Platts & CERA) Rev Growth %
    # +6: Market Intelligence Rev Growth %
    # +7: Operating-Related Expenses (% of Revenue, incl. SBC)
    # +8: Selling & General Expenses (% of Revenue, incl. SBC)
    # +9: Stock-Based Compensation (% of Revenue, memo inside OpEx)
    # +10: CapEx (% of Revenue)
    # +11: Effective Tax Rate (%)
    # +12: Annual Share Repurchases ($M)
    # +13: Annual Dividend Per Share Growth (%)
    # +14: Terminal Growth Rate (g) — single value in col B
    # +15: Exit EV/EBITDA Multiple (x) — single value in col B

    driver_specs = [
        ("Ratings — Transaction Revenue Growth (%)", FMT_PCT, True),
        ("Ratings — Non-Transaction Revenue Growth (%)", FMT_PCT, True),
        ("Indices — Asset-Linked Fees Growth (%)", FMT_PCT, True),
        ("Indices — ETD & Data Subscriptions Growth (%)", FMT_PCT, True),
        ("Energy (Platts & CERA) Revenue Growth (%)", FMT_PCT, True),
        ("Market Intelligence Revenue Growth (%)", FMT_PCT, True),
        ("Operating-Related Expenses (% of Rev, incl. SBC)", FMT_PCT, True),
        ("Selling & General Expenses (% of Rev, incl. SBC)", FMT_PCT, True),
        ("Memo: Stock-Based Compensation (% of Rev, embedded)", FMT_PCT, True),
        ("Capital Expenditures (% of Revenue)", FMT_PCT, True),
        ("Effective Tax Rate (%)", FMT_PCT, True),
        ("Annual Share Repurchases ($M)", FMT_CURR, True),
        ("Annual Dividend Per Share Growth (%)", FMT_PCT, True),
        ("Terminal Growth Rate (g)", FMT_PCT2, False),
        ("Terminal Exit EV/EBITDA Multiple (x)", FMT_MULT, False),
    ]

    # Carefully calibrated Bear / Base / Bull assumptions anchored to Q3 2026 YTD actuals & FY26 Guidance (7.4%-8.4% rev growth)
    # Note: FY25A Continuing Ops: Op-Related 29.8% ($4,050M/$13,589M), S&G 21.1% ($2,873M/$13,589M; 9M26 actuals: Op-Rel 28.5%, S&G 18.0%!)
    # Look at 9M 2026 actuals: Op-Related = 3,159 / 11,074 = 28.53%; S&G = 1,990 / 11,074 = 17.97% -> Total cash OpEx = 46.50% (Adj Op Margin 53.6%!)
    # In FY26E Q4 seasonal expenses are slightly higher (like Q4'25), so full-year FY26E Op-Rel ~28.8%, S&G ~18.7% -> Total Cash OpEx 47.5% -> Adj Op Margin ~52.5% (in line with +75-100 bps guidance over 51.3% FY25!)
    scenarios_data = {
        "BEAR": {
            "start_row": 20,
            "title": "2A. BEAR CASE ASSUMPTIONS (Credit Spread Widening, Equity Drawdown, CapIQ AI Churn) [ASSUMPTION]",
            "vals": [
                [0.065, -0.060, 0.020, 0.030, 0.030],   # Ratings Trans (FY26E locked near 9M26 run-rate, then FY27E credit freeze)
                [0.060,  0.035, 0.035, 0.035, 0.035],   # Ratings Non-Trans
                [0.160, -0.040, 0.050, 0.055, 0.055],   # Indices Asset-Linked
                [0.120,  0.030, 0.040, 0.040, 0.040],   # Indices ETD & Data
                [0.035,  0.035, 0.035, 0.035, 0.035],   # Energy
                [0.055,  0.025, 0.025, 0.030, 0.030],   # Market Intelligence (AI desktop disruption)
                [0.292,  0.298, 0.296, 0.295, 0.294],   # Op-Related %
                [0.192,  0.196, 0.194, 0.192, 0.190],   # S&G %
                [0.013,  0.014, 0.014, 0.014, 0.014],   # SBC memo %
                [0.011,  0.012, 0.012, 0.012, 0.012],   # CapEx %
                [0.228,  0.230, 0.230, 0.230, 0.230],   # Tax Rate
                [6500,   3500,  3500,  3800,  4000],    # Share Repurchases ($M)
                [0.020,  0.020, 0.020, 0.025, 0.025],   # Div Growth
                [0.0250],                                # Terminal g
                [17.5],                                  # Exit EV/EBITDA
            ],
        },
        "BASE": {
            "start_row": 38,
            "title": "2B. BASE CASE ASSUMPTIONS (FY26 Guidance + 2027-30 Maturity Wall + Secular Passive/Energy Growth) [ASSUMPTION]",
            "vals": [
                [0.095,  0.080, 0.075, 0.070, 0.060],   # Ratings Trans (FY26E +9.5% vs 9M26 +13.3%; 2027-30 $6.1T maturity wall)
                [0.070,  0.065, 0.065, 0.060, 0.055],   # Ratings Non-Trans (surveillance + private credit + Credit Analytics)
                [0.200,  0.130, 0.115, 0.105, 0.095],   # Indices Asset-Linked (9M26 +21.2%, secular ETF compounding)
                [0.145,  0.090, 0.085, 0.080, 0.075],   # Indices ETD & Data (9M26 +19.7% ETD, +8.9% subs)
                [0.044,  0.065, 0.065, 0.060, 0.055],   # Energy (Platts + CERA + Enertel AI + datacenterHawk, net of SLB divestiture)
                [0.063,  0.065, 0.065, 0.060, 0.060],   # Market Intelligence (Kensho AI + With Intelligence + Visible Alpha, net of EDM/thinkFolio)
                [0.288,  0.284, 0.280, 0.277, 0.274],   # Op-Related % (operating leverage on high-margin Ratings/Indices)
                [0.187,  0.183, 0.179, 0.176, 0.173],   # S&G % (post-spin efficiency + AI automation)
                [0.012,  0.012, 0.012, 0.012, 0.012],   # SBC memo % (~$175M FY26E)
                [0.011,  0.011, 0.011, 0.011, 0.011],   # CapEx % (~$162M FY26E, guidance $155-$165M)
                [0.225,  0.225, 0.225, 0.225, 0.225],   # Tax Rate (guidance 22%-23%)
                [7000,   4500,  4800,  5200,  5500],    # Share Repurchases ($M; FY26E >$7.0B guidance incl. Mobility debt proceeds & Nov notes)
                [0.025,  0.050, 0.050, 0.050, 0.050],   # Div Growth (FY26E $3.88 = $0.97/qtr)
                [0.0300],                                # Terminal g (nominal GDP + benchmark pricing power)
                [19.5],                                  # Exit EV/EBITDA (slight discount to 20.8x peer median)
            ],
        },
        "BULL": {
            "start_row": 56,
            "title": "2C. BULL CASE ASSUMPTIONS (Rate Normalization, Refinancing Boom, AI Monetization & CapIQ Unlock) [ASSUMPTION]",
            "vals": [
                [0.115,  0.130, 0.110, 0.095, 0.085],   # Ratings Trans
                [0.080,  0.080, 0.075, 0.070, 0.065],   # Ratings Non-Trans
                [0.220,  0.170, 0.145, 0.130, 0.115],   # Indices Asset-Linked
                [0.165,  0.120, 0.105, 0.095, 0.090],   # Indices ETD & Data
                [0.055,  0.085, 0.085, 0.080, 0.075],   # Energy
                [0.075,  0.090, 0.090, 0.085, 0.080],   # Market Intelligence
                [0.285,  0.277, 0.270, 0.264, 0.258],   # Op-Related %
                [0.184,  0.177, 0.171, 0.166, 0.161],   # S&G %
                [0.012,  0.012, 0.012, 0.011, 0.011],   # SBC memo %
                [0.011,  0.011, 0.011, 0.011, 0.011],   # CapEx %
                [0.220,  0.220, 0.220, 0.220, 0.220],   # Tax Rate
                [7200,   5200,  5800,  6400,  7000],    # Share Repurchases ($M)
                [0.025,  0.065, 0.065, 0.065, 0.065],   # Div Growth
                [0.0325],                                # Terminal g
                [21.5],                                  # Exit EV/EBITDA
            ],
        },
    }

    for sc_key in ("BEAR", "BASE", "BULL"):
        cfg = scenarios_data[sc_key]
        sr = cfg["start_row"]
        style_section(ws_assump, sr, 7, cfg["title"])
        style_col_headers(ws_assump, sr + 1, ["Driver", "FY2026E", "FY2027E", "FY2028E", "FY2029E", "FY2030E", "Notes / Basis"])
        for idx, (lbl, fmt, is_5yr) in enumerate(driver_specs):
            r = sr + 2 + idx
            set_cell(ws_assump, r, 1, lbl, style="label")
            row_vals = cfg["vals"][idx]
            if is_5yr:
                for c_i, v in enumerate(row_vals):
                    set_cell(ws_assump, r, 2 + c_i, v, fmt=fmt, style="input",
                             comment=f"{sc_key} Case projection driver [ASSUMPTION]")
            else:
                set_cell(ws_assump, r, 2, row_vals[0], fmt=fmt, style="input",
                         comment=f"{sc_key} Case terminal valuation assumption [ASSUMPTION]")
                for c_i in range(1, 5):
                    set_cell(ws_assump, r, 2 + c_i, "", style="label")
            note_txt = "[ASSUMPTION]" if is_5yr else f"{sc_key} Case terminal parameter [ASSUMPTION]"
            set_cell(ws_assump, r, 7, note_txt, style="note")

    # Named ranges for scenario terminal growth rates (picked up by validate_dcf.py)
    add_named_range(wb, "TerminalGrowth_Bear", "Assumptions & Drivers", "B35")
    add_named_range(wb, "TerminalGrowth_Base", "Assumptions & Drivers", "B53")
    add_named_range(wb, "TerminalGrowth_Bull", "Assumptions & Drivers", "B71")

    # Active Case Consolidation Block (Starts Row 74)
    ACT_START = 74
    style_section(ws_assump, ACT_START, 7, "3. ACTIVE CASE CONSOLIDATED DRIVERS (DYNAMICALLY LINKED TO SCENARIO SELECTOR)")
    style_col_headers(ws_assump, ACT_START + 1, ["Active Driver", "FY2026E", "FY2027E", "FY2028E", "FY2029E", "FY2030E", "Formula Linkage"])
    for idx, (lbl, fmt, is_5yr) in enumerate(driver_specs):
        r = ACT_START + 2 + idx
        r_bear = 22 + idx
        r_base = 40 + idx
        r_bull = 58 + idx
        set_cell(ws_assump, r, 1, lbl, style="label", bold=(idx in (13, 14)), fill=FILL_MBLUE if idx in (13, 14) else None)
        if is_5yr:
            for c_i in range(5):
                col = 2 + c_i
                cl = get_column_letter(col)
                f = f"=CHOOSE(INT($B$4),{cl}{r_bear},{cl}{r_base},{cl}{r_bull})"
                set_cell(ws_assump, r, col, f, fmt=fmt, style="formula")
        else:
            f = f"=CHOOSE(INT($B$4),B{r_bear},B{r_base},B{r_bull})"
            set_cell(ws_assump, r, 2, f, fmt=fmt, style="formula", bold=True, fill=FILL_MBLUE)
            for c_i in range(1, 5):
                set_cell(ws_assump, r, 2 + c_i, "", style="label")
        set_cell(ws_assump, r, 7, "Dynamic CHOOSE() on Case selector", style="note")

    # Active driver row indices (for exact references in other sheets):
    # R76: Ratings Trans Growth
    # R77: Ratings Non-Trans Growth
    # R78: Indices Asset-Linked Growth
    # R79: Indices ETD & Data Growth
    # R80: Energy Growth
    # R81: Market Intelligence Growth
    # R82: Op-Related %
    # R83: S&G %
    # R84: SBC memo %
    # R85: CapEx %
    # R86: Effective Tax Rate
    # R87: Share Repurchases ($M)
    # R88: Dividend Growth %
    # R89: Active Terminal Growth g (B89)
    # R90: Active Exit EV/EBITDA Multiple (B90)

    # =========================================================================
    # TAB 3: REVENUE MODEL (Continuing Operations Segment & Geographic Build)
    # =========================================================================
    # Columns: A=Line Item, B=FY2023A, C=FY2024A, D=FY2025A, E=9M2026A, F=LTM Q3'26, G=FY2026E, H=FY2027E, I=FY2028E, J=FY2029E, K=FY2030E
    style_banner(
        ws_rev, 11,
        "S&P GLOBAL INC. (NYSE: SPGI) — CONTINUING OPERATIONS SEGMENT REVENUE MODEL",
        "USD Millions | Excludes Mobility Global (spun off July 1, 2026, reclassified to Discontinued Operations) | Recast per July 6 & Oct 23, 2026 8-Ks"
    )
    rev_hdrs = ["Segment / Revenue Stream ($M)", "FY2023A", "FY2024A", "FY2025A\n(Recast)", "9M 2026A", "LTM Q3'26", "FY2026E", "FY2027E", "FY2028E", "FY2029E", "FY2030E"]
    style_col_headers(ws_rev, 4, rev_hdrs)

    # Note on 4Q25 actuals used to build exact LTM Q3'26 (= 9M26A + 4Q25A):
    # Ratings 4Q25 = 1,187 (Trans 618, Non-Trans 569 [derived from FY25 2,470 - 9M25 1,885 = 585 Trans; FY25 2,254 - 9M25 1,652 = 602 Non-Trans; sum = 1,187! Exact!])
    # Indices 4Q25 = 498 (Asset-Linked: 1,206 - 876 = 330; ETD+Data: (320+324) - (237+239) = 644 - 476 = 168; sum = 498! Exact!)
    # Energy 4Q25 = 629 (FY25 Recast 2,525 - 9M25 Recast 1,896 = 629! Exact!)
    # MI 4Q25 = 1,211 (FY25 Recast 4,690 - 9M25 Recast 3,479 = 1,211! Exact!)
    # Elim 4Q25 = -53 (FY25 -200 - 9M25 -147 = -53! Exact!)
    # Check 9M25 + 4Q25 = 10,117 + 3,472 = 13,589!

    style_section(ws_rev, 5, 11, "1. REVENUE BY REPORTABLE SEGMENT (CONTINUING OPERATIONS)")

    # S&P Global Ratings (Rows 6-10)
    # Historical: FY23A (10-K Note 12): Trans 1,425, Non-Trans 1,907, Total 3,332
    #             FY24A (10-K Note 12): Trans 2,326, Non-Trans 2,044, Total 4,370
    #             FY25A (10-K / July 6 8-K/A): Trans 2,470, Non-Trans 2,254, Total 4,724
    #             9M26A (Q3 2026 10-Q Note 11): Trans 2,135, Non-Trans 1,777, Total 3,912
    #             LTM Q3'26: Trans = 2,135 + (2,470 - 1,885) = 2,720; Non-Trans = 1,777 + (2,254 - 1,652) = 2,379; Total = 5,099
    set_cell(ws_rev, 6, 1, "S&P Global Ratings — Transaction", style="label")
    for col, val, src in [
        (2, 1425, "FY2025 10-K Note 12"), (3, 2326, "FY2025 10-K Note 12"),
        (4, 2470, "FY2025 10-K Note 12 / July 6 8-K/A"), (5, 2135, "Q3 2026 10-Q Note 11"),
        (6, 2720, "LTM Q3'26 = 9M26A ($2,135M) + 4Q25A ($585M)")
    ]:
        set_cell(ws_rev, 6, col, val, fmt=FMT_CURR, style="input", comment=f"Source: {src}")
    for i, col in enumerate(range(7, 12)):
        prev_col = get_column_letter(4 if i == 0 else col - 1)
        assump_col = get_column_letter(2 + i)
        set_cell(ws_rev, 6, col, f"={prev_col}6*(1+'Assumptions & Drivers'!{assump_col}$76)", fmt=FMT_CURR, style="formula")

    set_cell(ws_rev, 7, 1, "S&P Global Ratings — Non-Transaction (Surveillance)", style="label")
    for col, val, src in [
        (2, 1907, "FY2025 10-K Note 12"), (3, 2044, "FY2025 10-K Note 12"),
        (4, 2254, "FY2025 10-K Note 12 / July 6 8-K/A"), (5, 1777, "Q3 2026 10-Q Note 11"),
        (6, 2379, "LTM Q3'26 = 9M26A ($1,777M) + 4Q25A ($602M)")
    ]:
        set_cell(ws_rev, 7, col, val, fmt=FMT_CURR, style="input", comment=f"Source: {src}")
    for i, col in enumerate(range(7, 12)):
        prev_col = get_column_letter(4 if i == 0 else col - 1)
        assump_col = get_column_letter(2 + i)
        set_cell(ws_rev, 7, col, f"={prev_col}7*(1+'Assumptions & Drivers'!{assump_col}$77)", fmt=FMT_CURR, style="formula")

    set_cell(ws_rev, 8, 1, "Total S&P Global Ratings Revenue", style="label", bold=True, fill=FILL_LBLUE)
    for col in range(2, 12):
        cl = get_column_letter(col)
        set_cell(ws_rev, 8, col, f"=SUM({cl}6:{cl}7)", fmt=FMT_CURR, style="formula", bold=True, fill=FILL_LBLUE, border=BDR_SUB)
    set_cell(ws_rev, 9, 1, "  Ratings YoY Growth (%)", style="note")
    set_cell(ws_rev, 9, 2, "", style="note")
    for col in [3, 4, 7, 8, 9, 10, 11]:
        cl = get_column_letter(col)
        prev = get_column_letter(4 if col == 7 else col - 1)
        set_cell(ws_rev, 9, col, f"=({cl}8/{prev}8)-1", fmt=FMT_PCT, style="formula")
    set_cell(ws_rev, 9, 5, 3912/3537 - 1, fmt=FMT_PCT, style="input", comment="9M26A vs 9M25A ($3,912M / $3,537M - 1) per Q3 2026 10-Q")
    set_cell(ws_rev, 9, 6, "=(F8/D8)-1", fmt=FMT_PCT, style="formula")

    # S&P Dow Jones Indices (Rows 11-14)
    # FY23A: Asset-linked 859, ETD+Data 544 (277+267), Total 1,403
    # FY24A: Asset-linked 1,046, ETD+Data 582 (292+290), Total 1,628
    # FY25A: Asset-linked 1,206, ETD+Data 644 (320+324), Total 1,850
    # 9M26A: Asset-linked 1,062, ETD+Data 544 (258+286), Total 1,606
    # LTM Q3'26: Asset-linked 1,392 (1062+330), ETD+Data 712 (544+168), Total 2,104
    set_cell(ws_rev, 11, 1, "S&P Dow Jones Indices — Asset-Linked Fees (ETFs/Funds)", style="label")
    for col, val, src in [
        (2, 859, "FY2025 10-K Note 12"), (3, 1046, "FY2025 10-K Note 12"),
        (4, 1206, "FY2025 10-K Note 12 / July 6 8-K/A"), (5, 1062, "Q3 2026 10-Q Note 11"),
        (6, 1392, "LTM Q3'26 = 9M26A ($1,062M) + 4Q25A ($330M)")
    ]:
        set_cell(ws_rev, 11, col, val, fmt=FMT_CURR, style="input", comment=f"Source: {src}")
    for i, col in enumerate(range(7, 12)):
        prev_col = get_column_letter(4 if i == 0 else col - 1)
        assump_col = get_column_letter(2 + i)
        set_cell(ws_rev, 11, col, f"={prev_col}11*(1+'Assumptions & Drivers'!{assump_col}$78)", fmt=FMT_CURR, style="formula")

    set_cell(ws_rev, 12, 1, "S&P Dow Jones Indices — ETD & Data Subscriptions", style="label")
    for col, val, src in [
        (2, 544, "FY2025 10-K Note 12 (Subs $277M + Royalties $267M)"),
        (3, 582, "FY2025 10-K Note 12 (Subs $292M + Royalties $290M)"),
        (4, 644, "FY2025 10-K Note 12 (Subs $320M + Royalties $324M)"),
        (5, 544, "Q3 2026 10-Q Note 11 (Subs $258M + ETD $286M)"),
        (6, 712, "LTM Q3'26 = 9M26A ($544M) + 4Q25A ($168M)")
    ]:
        set_cell(ws_rev, 12, col, val, fmt=FMT_CURR, style="input", comment=f"Source: {src}")
    for i, col in enumerate(range(7, 12)):
        prev_col = get_column_letter(4 if i == 0 else col - 1)
        assump_col = get_column_letter(2 + i)
        set_cell(ws_rev, 12, col, f"={prev_col}12*(1+'Assumptions & Drivers'!{assump_col}$79)", fmt=FMT_CURR, style="formula")

    set_cell(ws_rev, 13, 1, "Total S&P Dow Jones Indices Revenue", style="label", bold=True, fill=FILL_LBLUE)
    for col in range(2, 12):
        cl = get_column_letter(col)
        set_cell(ws_rev, 13, col, f"=SUM({cl}11:{cl}12)", fmt=FMT_CURR, style="formula", bold=True, fill=FILL_LBLUE, border=BDR_SUB)
    set_cell(ws_rev, 14, 1, "  Indices YoY Growth (%)", style="note")
    for col in [3, 4, 7, 8, 9, 10, 11]:
        cl = get_column_letter(col)
        prev = get_column_letter(4 if col == 7 else col - 1)
        set_cell(ws_rev, 14, col, f"=({cl}13/{prev}13)-1", fmt=FMT_PCT, style="formula")
    set_cell(ws_rev, 14, 5, 1606/1352 - 1, fmt=FMT_PCT, style="input", comment="9M26A vs 9M25A ($1,606M / $1,352M - 1) per Q3 2026 10-Q")
    set_cell(ws_rev, 14, 6, "=(F13/D13)-1", fmt=FMT_PCT, style="formula")

    # S&P Global Energy (Platts + CERA) (Rows 16-18)
    # Note: FY23A ($1,946M) & FY24A ($2,142M) are as-reported pre-recast (before $226M transfer of 451 Research & Maritime/Trade from MI in FY25 recast $2,525M)
    set_cell(ws_rev, 16, 1, "S&P Global Energy (Platts & CERA)", style="label", bold=True, fill=FILL_LBLUE)
    for col, val, src in [
        (2, 1946, "FY2025 10-K Note 12 (pre-July 2026 transfer)"),
        (3, 2142, "FY2025 10-K Note 12 (pre-July 2026 transfer)"),
        (4, 2525, "July 6, 2026 8-K/A Recast (incl. $226M Maritime & Trade / 451 Research transfer)"),
        (5, 1992, "Q3 2026 10-Q Note 11 (Recast)"),
        (6, 2621, "LTM Q3'26 = 9M26A ($1,992M) + 4Q25A Recast ($629M)")
    ]:
        set_cell(ws_rev, 16, col, val, fmt=FMT_CURR, style="input", bold=True, fill=FILL_LBLUE, border=BDR_SUB, comment=f"Source: {src}")
    for i, col in enumerate(range(7, 12)):
        prev_col = get_column_letter(4 if i == 0 else col - 1)
        assump_col = get_column_letter(2 + i)
        set_cell(ws_rev, 16, col, f"={prev_col}16*(1+'Assumptions & Drivers'!{assump_col}$80)", fmt=FMT_CURR, style="formula", bold=True, fill=FILL_LBLUE, border=BDR_SUB)
    set_cell(ws_rev, 17, 1, "  Energy YoY Growth (%)", style="note")
    for col in [3, 4, 7, 8, 9, 10, 11]:
        cl = get_column_letter(col)
        prev = get_column_letter(4 if col == 7 else col - 1)
        set_cell(ws_rev, 17, col, f"=({cl}16/{prev}16)-1", fmt=FMT_PCT, style="formula")
    set_cell(ws_rev, 17, 5, 1992/1896 - 1, fmt=FMT_PCT, style="input", comment="9M26A vs 9M25A ($1,992M / $1,896M - 1) per Q3 2026 10-Q")
    set_cell(ws_rev, 17, 6, "=(F16/D16)-1", fmt=FMT_PCT, style="formula")

    # S&P Global Market Intelligence (Kensho Data & Platforms + Enterprise Solutions) (Rows 19-20)
    set_cell(ws_rev, 19, 1, "S&P Global Market Intelligence (Kensho Data & Enterprise)", style="label", bold=True, fill=FILL_LBLUE)
    for col, val, src in [
        (2, 4376, "FY2025 10-K Note 12 (pre-July 2026 transfer)"),
        (3, 4645, "FY2025 10-K Note 12 (pre-July 2026 transfer)"),
        (4, 4690, "July 6, 2026 8-K/A Recast (ex-$226M transfer to Energy)"),
        (5, 3723, "Q3 2026 10-Q Note 11 (Recast)"),
        (6, 4934, "LTM Q3'26 = 9M26A ($3,723M) + 4Q25A Recast ($1,211M)")
    ]:
        set_cell(ws_rev, 19, col, val, fmt=FMT_CURR, style="input", bold=True, fill=FILL_LBLUE, border=BDR_SUB, comment=f"Source: {src}")
    for i, col in enumerate(range(7, 12)):
        prev_col = get_column_letter(4 if i == 0 else col - 1)
        assump_col = get_column_letter(2 + i)
        set_cell(ws_rev, 19, col, f"={prev_col}19*(1+'Assumptions & Drivers'!{assump_col}$81)", fmt=FMT_CURR, style="formula", bold=True, fill=FILL_LBLUE, border=BDR_SUB)
    set_cell(ws_rev, 20, 1, "  Market Intelligence YoY Growth (%)", style="note")
    for col in [3, 4, 7, 8, 9, 10, 11]:
        cl = get_column_letter(col)
        prev = get_column_letter(4 if col == 7 else col - 1)
        set_cell(ws_rev, 20, col, f"=({cl}19/{prev}19)-1", fmt=FMT_PCT, style="formula")
    set_cell(ws_rev, 20, 5, 3723/3479 - 1, fmt=FMT_PCT, style="input", comment="9M26A vs 9M25A ($3,723M / $3,479M - 1) per Q3 2026 10-Q")
    set_cell(ws_rev, 20, 6, "=(F19/D19)-1", fmt=FMT_PCT, style="formula")

    # Engineering Solutions (Divested May 2023) & Intersegment Eliminations (Rows 22-23)
    set_cell(ws_rev, 22, 1, "Engineering Solutions (Divested May 2023)", style="label")
    for col, val in [(2, 133), (3, 0), (4, 0), (5, 0), (6, 0), (7, 0), (8, 0), (9, 0), (10, 0), (11, 0)]:
        set_cell(ws_rev, 22, col, val, fmt=FMT_CURR, style="input", comment="Sold to KKR May 2, 2023 (FY2025 10-K Note 2)")

    set_cell(ws_rev, 23, 1, "Intersegment Eliminations (Ratings-to-MI Royalties)", style="label")
    for col, val, src in [
        (2, -177, "FY2025 10-K Note 12"), (3, -186, "FY2025 10-K Note 12"),
        (4, -200, "July 6, 2026 8-K/A Recast"), (5, -159, "Q3 2026 10-Q Note 11"),
        (6, -212, "LTM Q3'26 = 9M26A (-$159M) + 4Q25A (-$53M)")
    ]:
        set_cell(ws_rev, 23, col, val, fmt=FMT_CURR, style="input", comment=f"Source: {src}")
    for col in range(7, 12):
        cl = get_column_letter(col)
        # Intersegment royalty scales at ~4.2% of Ratings revenue (historical FY25: 200/4724 = 4.23%)
        set_cell(ws_rev, 23, col, f"=-ROUND({cl}8*0.042,0)", fmt=FMT_CURR, style="formula")

    # Total Continuing Operations Revenue (Row 25)
    set_cell(ws_rev, 25, 1, "TOTAL CONTINUING OPERATIONS REVENUE", style="label", bold=True, fill=FILL_MBLUE)
    for col in range(2, 12):
        cl = get_column_letter(col)
        set_cell(ws_rev, 25, col, f"={cl}8+{cl}13+{cl}16+{cl}19+{cl}22+{cl}23", fmt=FMT_CURR, style="formula", bold=True, fill=FILL_MBLUE, border=BDR_TOT)

    set_cell(ws_rev, 26, 1, "  Consolidated Continuing Ops YoY Growth (%)", style="label", bold=True)
    for col in [3, 4, 7, 8, 9, 10, 11]:
        cl = get_column_letter(col)
        prev = get_column_letter(4 if col == 7 else col - 1)
        set_cell(ws_rev, 26, col, f"=({cl}25/{prev}25)-1", fmt=FMT_PCT, style="formula", bold=True)
    set_cell(ws_rev, 26, 5, 11074/10117 - 1, fmt=FMT_PCT, style="input", comment="9M26A vs 9M25A ($11,074M / $10,117M - 1) per Q3 2026 10-Q")
    set_cell(ws_rev, 26, 6, "=(F25/D25)-1", fmt=FMT_PCT, style="formula", bold=True)

    # Section 2: Segment Mix % (Rows 28-33)
    style_section(ws_rev, 28, 11, "2. SEGMENT REVENUE MIX (% OF GROSS SEGMENT REVENUE)")
    for r, lbl, src_r in [
        (29, "Ratings (% of Total)", 8),
        (30, "S&P Dow Jones Indices (% of Total)", 13),
        (31, "S&P Global Energy (% of Total)", 16),
        (32, "S&P Global Market Intelligence (% of Total)", 19),
    ]:
        set_cell(ws_rev, r, 1, lbl, style="label")
        for col in range(2, 12):
            cl = get_column_letter(col)
            set_cell(ws_rev, r, col, f"={cl}{src_r}/({cl}8+{cl}13+{cl}16+{cl}19+{cl}22)", fmt=FMT_PCT, style="formula")

    # Section 3: Geographic Revenue Breakdown (Rows 35-41)
    # 9M 2026 Continuing Ops Geo shares from Q3 2026 10-Q Note 11:
    # US: 6,567 (59.3%), Europe: 2,672 (24.1%), Asia: 1,290 (11.6%), RoW: 545 (4.9%), Total: 11,074
    # Historical FY23-FY25 10-K Note 12 (Consolidated incl. Mobility): US 60.4%/60.8%/60.8%, Europe 22.6%/22.9%/23.0%, Asia 11.0%/10.5%/10.7%, RoW 6.1%/5.8%/5.5%
    # Apply exact Q3 2026 10-Q Continuing Ops geo mix (~59.3% US, 24.1% Europe, 11.7% Asia, 4.9% RoW) for Continuing Ops forecast & note FY23-25 basis clearly!
    style_section(ws_rev, 35, 11, "3. GEOGRAPHIC REVENUE DISAGGREGATION (CONTINUING OPERATIONS BASIS)")
    geo_data = [
        (36, "United States",         [0.590, 0.592, 0.592, 6567, 0.593, 0.593, 0.592, 0.590, 0.588, 0.586]),
        (37, "European Region",       [0.242, 0.241, 0.241, 2672, 0.241, 0.241, 0.240, 0.240, 0.240, 0.240]),
        (38, "Asia",                  [0.116, 0.116, 0.116, 1290, 0.117, 0.117, 0.119, 0.121, 0.123, 0.125]),
        (39, "Rest of the World",     [0.052, 0.051, 0.051,  545, 0.049, 0.049, 0.049, 0.049, 0.049, 0.049]),
    ]
    for r, lbl, vals in geo_data:
        set_cell(ws_rev, r, 1, lbl, style="label")
        for idx, col in enumerate(range(2, 12)):
            cl = get_column_letter(col)
            if col == 5:
                set_cell(ws_rev, r, col, vals[idx], fmt=FMT_CURR, style="input", comment="Source: Q3 2026 10-Q Note 11 (9M 2026 Continuing Ops actual)")
            else:
                # Formula = Total Revenue * Geo Share (anchored to Q3 2026 10-Q Note 11 continuing ops shares)
                set_cell(ws_rev, r, col, f"={cl}$25*{vals[idx]:.4f}", fmt=FMT_CURR, style="formula")
    set_cell(ws_rev, 40, 1, "Total Geographic Revenue", style="label", bold=True, fill=FILL_MBLUE)
    for col in range(2, 12):
        cl = get_column_letter(col)
        set_cell(ws_rev, 40, col, f"=SUM({cl}36:{cl}39)", fmt=FMT_CURR, style="formula", bold=True, fill=FILL_MBLUE, border=BDR_TOT)

    # =========================================================================
    # TAB 7: SUPPORTING SCHEDULES (Build coordinates first, wire links!)
    # =========================================================================
    # Columns: A=Line Item, B=FY2024A, C=FY2025A, D=Q3 2026A, E=FY2026E, F=FY2027E, G=FY2028E, H=FY2029E, I=FY2030E
    style_banner(
        ws_sched, 9,
        "S&P GLOBAL INC. (NYSE: SPGI) — SUPPORTING SCHEDULES (WC, PP&E/INTANGIBLES, DEBT, EQUITY & NCI)",
        "USD Millions | Q3 2026A = Sept 30, 2026 Actual (Post-Mobility Spin-Off) | FY2026E reflects Q4 2026E Stub + Nov 18, 2026 $2.0B Senior Notes"
    )
    sched_hdrs = ["Schedule Item ($M)", "FY2024A", "FY2025A", "Q3 2026A", "FY2026E", "FY2027E", "FY2028E", "FY2029E", "FY2030E"]
    style_col_headers(ws_sched, 4, sched_hdrs)

    # --- Schedule 1: Working Capital (Rows 5-17) ---
    style_section(ws_sched, 5, 9, "1. OPERATING WORKING CAPITAL SCHEDULE (CONTINUING OPERATIONS)")
    # Memo Revenue reference row (Row 6) for clean DSO/Unearned ratios
    # Note: IS columns will be B=FY23A, C=FY24A, D=FY25A, E=LTM Q3'26, F=FY26E, G=FY27E, H=FY28E, I=FY29E, J=FY30E
    set_cell(ws_sched, 6, 1, "Memo: Continuing Operations Revenue (Annual / LTM)", style="note")
    is_rev_col_map = {2: "C", 3: "D", 4: "E", 5: "F", 6: "G", 7: "H", 8: "I", 9: "J"}
    for col, is_cl in is_rev_col_map.items():
        set_cell(ws_sched, 6, col, f"='Income Statement'!{is_cl}6", fmt=FMT_CURR, style="link")

    # Actual BS balances (FY24A 10-K, FY25A Q3 10-Q comp cont-ops, Q3 2026A Q3 10-Q)
    # Accounts Receivable (Row 7): FY24 2,867 (incl Mob), FY25 3,238 (cont ops), Q3'26 3,099 (~78 days on $14,546 LTM!)
    set_cell(ws_sched, 7, 1, "Accounts Receivable, net", style="label")
    for col, v, s in [(2, 2867, "FY2025 10-K"), (3, 3238, "Q3 2026 10-Q (Dec 31, 2025 cont ops)"), (4, 3099, "Q3 2026 10-Q (Sept 30, 2026)")]:
        set_cell(ws_sched, 7, col, v, fmt=FMT_CURR, style="input", comment=f"Source: {s}")
    for col in range(5, 10):
        cl = get_column_letter(col)
        set_cell(ws_sched, 7, col, f"={cl}6*78/365", fmt=FMT_CURR, style="formula")

    # Prepaid & Other Current Assets (Row 8): FY24 926 (incl $20 ST inv), FY25 886, Q3'26 876 (~6.0% of rev)
    set_cell(ws_sched, 8, 1, "Prepaid & Other Current Assets", style="label")
    for col, v, s in [(2, 926, "FY2025 10-K (incl. $20M ST inv)"), (3, 886, "Q3 2026 10-Q (Dec 31, 2025 cont ops)"), (4, 876, "Q3 2026 10-Q (Sept 30, 2026)")]:
        set_cell(ws_sched, 8, col, v, fmt=FMT_CURR, style="input", comment=f"Source: {s}")
    for col in range(5, 10):
        cl = get_column_letter(col)
        set_cell(ws_sched, 8, col, f"={cl}6*0.060", fmt=FMT_CURR, style="formula")

    # Accounts Payable (Row 9): FY24 553, FY25 555, Q3'26 507 (~3.5% of rev)
    set_cell(ws_sched, 9, 1, "Accounts Payable", style="label")
    for col, v, s in [(2, 553, "FY2025 10-K"), (3, 555, "Q3 2026 10-Q"), (4, 507, "Q3 2026 10-Q")]:
        set_cell(ws_sched, 9, col, v, fmt=FMT_CURR, style="input", comment=f"Source: {s}")
    for col in range(5, 10):
        cl = get_column_letter(col)
        set_cell(ws_sched, 9, col, f"={cl}6*0.036", fmt=FMT_CURR, style="formula")

    # Accrued Compensation (Row 10): FY24 1,073, FY25 924, Q3'26 683 (YE higher due to annual bonus accrual -> ~5.8% of rev at YE)
    set_cell(ws_sched, 10, 1, "Accrued Compensation & Benefits", style="label")
    for col, v, s in [(2, 1073, "FY2025 10-K"), (3, 924, "Q3 2026 10-Q"), (4, 683, "Q3 2026 10-Q")]:
        set_cell(ws_sched, 10, col, v, fmt=FMT_CURR, style="input", comment=f"Source: {s}")
    for col in range(5, 10):
        cl = get_column_letter(col)
        set_cell(ws_sched, 10, col, f"={cl}6*0.056", fmt=FMT_CURR, style="formula")

    # Income Taxes Payable (Row 11): FY24 199, FY25 177, Q3'26 247 (~1.5% of rev)
    set_cell(ws_sched, 11, 1, "Income Taxes Currently Payable", style="label")
    for col, v, s in [(2, 199, "FY2025 10-K"), (3, 177, "Q3 2026 10-Q"), (4, 247, "Q3 2026 10-Q")]:
        set_cell(ws_sched, 11, col, v, fmt=FMT_CURR, style="input", comment=f"Source: {s}")
    for col in range(5, 10):
        cl = get_column_letter(col)
        set_cell(ws_sched, 11, col, f"={cl}6*0.015", fmt=FMT_CURR, style="formula")

    # Unearned Revenue (Row 12): FY24 3,694, FY25 4,010, Q3'26 3,767 (YE renewals spike -> ~27.8% of rev!)
    set_cell(ws_sched, 12, 1, "Unearned Revenue (Deferred Subscriptions)", style="label")
    for col, v, s in [(2, 3694, "FY2025 10-K"), (3, 4010, "Q3 2026 10-Q"), (4, 3767, "Q3 2026 10-Q")]:
        set_cell(ws_sched, 12, col, v, fmt=FMT_CURR, style="input", comment=f"Source: {s}")
    for col in range(5, 10):
        cl = get_column_letter(col)
        set_cell(ws_sched, 12, col, f"={cl}6*0.270", fmt=FMT_CURR, style="formula")

    # Other Current Liabilities (Row 13): FY24 869, FY25 970, Q3'26 1,066 (~7.0% of rev)
    set_cell(ws_sched, 13, 1, "Other Current Liabilities", style="label")
    for col, v, s in [(2, 869, "FY2025 10-K"), (3, 970, "Q3 2026 10-Q"), (4, 1066, "Q3 2026 10-Q")]:
        set_cell(ws_sched, 13, col, v, fmt=FMT_CURR, style="input", comment=f"Source: {s}")
    for col in range(5, 10):
        cl = get_column_letter(col)
        set_cell(ws_sched, 13, col, f"={cl}6*0.070", fmt=FMT_CURR, style="formula")

    # Operating NWC = (AR + Prepaid) - (AP + Accrued Comp + Tax Payable + Unearned Rev + Other CL) (Row 14)
    set_cell(ws_sched, 14, 1, "Net Operating Working Capital (NWC)", style="label", bold=True, fill=FILL_LBLUE)
    for col in range(2, 10):
        cl = get_column_letter(col)
        set_cell(ws_sched, 14, col, f"=({cl}7+{cl}8)-SUM({cl}9:{cl}13)", fmt=FMT_CURR, style="formula", bold=True, fill=FILL_LBLUE, border=BDR_SUB)

    # Change in NWC (Positive = Use of Cash; Negative = Source of Cash) (Row 15)
    # Note: For FY26E (col E), Q4 2026E change = E14 - D14; for FY27E-FY30E, = Curr - Prev!
    set_cell(ws_sched, 15, 1, "Change in NWC (Q4 Stub in FY26E; Annual FY27E–30E)", style="label", bold=True)
    set_cell(ws_sched, 15, 2, 0, fmt=FMT_CURR, style="label")
    for col in range(3, 10):
        cl = get_column_letter(col)
        prev = get_column_letter(col - 1)
        set_cell(ws_sched, 15, col, f"={cl}14-{prev}14", fmt=FMT_CURR, style="formula", bold=True)

    # Full-Year NWC Change for DCF (FY26E = E14 - C14 [YE26E vs YE25A cont ops]; FY27E-30E = Curr - Prev) (Row 16)
    set_cell(ws_sched, 16, 1, "Annual Change in NWC (DCF Basis: +Use / -Source)", style="label")
    set_cell(ws_sched, 16, 5, "=E14-C14", fmt=FMT_CURR, style="formula")
    for col in range(6, 10):
        cl = get_column_letter(col)
        prev = get_column_letter(col - 1)
        set_cell(ws_sched, 16, col, f"={cl}14-{prev}14", fmt=FMT_CURR, style="formula")

    # --- Schedule 2: PP&E, Intangibles & D&A (Rows 19-30) ---
    style_section(ws_sched, 19, 9, "2. PP&E, INTANGIBLES & D&A SCHEDULE (CONTINUING OPERATIONS)")
    # PP&E Net: FY24 265, FY25 259 (Q3 10-Q Dec 31 cont ops), Q3'26 233
    # CapEx: FY26E = Active CapEx % * Rev (~$162M), 9M26A actual = $93M -> Q4 2026E CapEx = FY26E - $93M
    # Depreciation: FY25A cont ops $96M, 9M26A $86M -> FY26E ~$115M (Q4 stub = $29M), scaling ~0.80% of revenue
    set_cell(ws_sched, 20, 1, "Annual Capital Expenditures (Full Year)", style="label")
    set_cell(ws_sched, 20, 2, 124, fmt=FMT_CURR, style="input", comment="FY2025 10-K CF")
    set_cell(ws_sched, 20, 3, 195, fmt=FMT_CURR, style="input", comment="FY2025 10-K CF (incl. $28M Mobility)")
    set_cell(ws_sched, 20, 4, 93, fmt=FMT_CURR, style="input", comment="Q3 2026 10-Q CF (9M 2026A Continuing Ops)")
    for i, col in enumerate(range(5, 10)):
        cl = get_column_letter(col)
        ac = get_column_letter(2 + i)
        set_cell(ws_sched, 20, col, f"={cl}6*'Assumptions & Drivers'!{ac}$85", fmt=FMT_CURR, style="formula")

    set_cell(ws_sched, 21, 1, "Annual Depreciation Expense (Full Year)", style="label")
    set_cell(ws_sched, 21, 2, 83, fmt=FMT_CURR, style="input", comment="Oct 23, 2026 8-K Pro Forma Continuing Ops")
    set_cell(ws_sched, 21, 3, 96, fmt=FMT_CURR, style="input", comment="Oct 23, 2026 8-K Pro Forma Continuing Ops")
    set_cell(ws_sched, 21, 4, 86, fmt=FMT_CURR, style="input", comment="Q3 2026 10-Q (9M 2026A Continuing Ops)")
    for col in range(5, 10):
        cl = get_column_letter(col)
        set_cell(ws_sched, 21, col, f"={cl}6*0.0080", fmt=FMT_CURR, style="formula")

    set_cell(ws_sched, 22, 1, "Ending Property & Equipment, net", style="label", bold=True, fill=FILL_LBLUE)
    set_cell(ws_sched, 22, 2, 265, fmt=FMT_CURR, style="input", bold=True, fill=FILL_LBLUE, comment="FY2025 10-K BS")
    set_cell(ws_sched, 22, 3, 259, fmt=FMT_CURR, style="input", bold=True, fill=FILL_LBLUE, comment="Q3 2026 10-Q BS (Dec 31, 2025 cont ops)")
    set_cell(ws_sched, 22, 4, 233, fmt=FMT_CURR, style="input", bold=True, fill=FILL_LBLUE, comment="Q3 2026 10-Q BS (Sept 30, 2026)")
    # FY26E rolls Q4 stub from Q3'26A: D22 + (E20 - D20) - (E21 - D21)
    set_cell(ws_sched, 22, 5, "=D22+(E20-D20)-(E21-D21)", fmt=FMT_CURR, style="formula", bold=True, fill=FILL_LBLUE, border=BDR_SUB)
    for col in range(6, 10):
        cl = get_column_letter(col)
        prev = get_column_letter(col - 1)
        set_cell(ws_sched, 22, col, f"={prev}22+{cl}20-{cl}21", fmt=FMT_CURR, style="formula", bold=True, fill=FILL_LBLUE, border=BDR_SUB)

    # Amortization of Intangibles (Deal-Related Amortization — IHS Markit + With Intelligence + tuck-ins)
    # FY24A cont ops $775M, FY25A cont ops $766M, 9M26A $598M, FY26E guidance ~$800M, declining gradually as IHS Markit intangibles roll off
    set_cell(ws_sched, 24, 1, "Annual Amortization of Intangibles (Deal-Related)", style="label")
    for col, v, s in [
        (2, 775, "Oct 23, 2026 8-K Pro Forma Continuing Ops"),
        (3, 766, "Oct 23, 2026 8-K Pro Forma Continuing Ops"),
        (4, 598, "Q3 2026 10-Q (9M 2026A Continuing Ops)"),
        (5, 800, "FY2026 Guidance (~$800M, Q3 2026 ER filed 2026-10-27)"),
        (6, 760, "Gradual step-down of IHS Markit customer/tech intangibles [ASSUMPTION]"),
        (7, 720, "Gradual step-down [ASSUMPTION]"),
        (8, 680, "Gradual step-down [ASSUMPTION]"),
        (9, 640, "Gradual step-down [ASSUMPTION]"),
    ]:
        set_cell(ws_sched, 24, col, v, fmt=FMT_CURR, style="input", comment=f"Source: {s}")

    set_cell(ws_sched, 25, 1, "Ending Other Intangible Assets, net", style="label", bold=True, fill=FILL_LBLUE)
    set_cell(ws_sched, 25, 2, 16556, fmt=FMT_CURR, style="input", bold=True, fill=FILL_LBLUE, comment="FY2025 10-K BS (incl. Mobility)")
    set_cell(ws_sched, 25, 3, 12522, fmt=FMT_CURR, style="input", bold=True, fill=FILL_LBLUE, comment="Q3 2026 10-Q BS (Dec 31, 2025 cont ops)")
    set_cell(ws_sched, 25, 4, 11935, fmt=FMT_CURR, style="input", bold=True, fill=FILL_LBLUE, comment="Q3 2026 10-Q BS (Sept 30, 2026)")
    set_cell(ws_sched, 25, 5, "=D25-(E24-D24)", fmt=FMT_CURR, style="formula", bold=True, fill=FILL_LBLUE, border=BDR_SUB)
    for col in range(6, 10):
        cl = get_column_letter(col)
        prev = get_column_letter(col - 1)
        set_cell(ws_sched, 25, col, f"={prev}25-{cl}24", fmt=FMT_CURR, style="formula", bold=True, fill=FILL_LBLUE, border=BDR_SUB)

    set_cell(ws_sched, 26, 1, "Total Depreciation & Amortization (Full Year)", style="label", bold=True)
    for col in range(2, 10):
        cl = get_column_letter(col)
        set_cell(ws_sched, 26, col, f"={cl}21+{cl}24", fmt=FMT_CURR, style="formula", bold=True, border=BDR_SUB)

    # --- Schedule 3: Debt, Maturity Wall & Revolver Cash Sweep (Rows 29-42) ---
    style_section(ws_sched, 29, 9, "3. DEBT, SENIOR NOTES ISSUANCE & REVOLVER / MINIMUM CASH SWEEP SCHEDULE")
    # Sept 30, 2026 Debt (Q3 10-Q Note 4):
    # ST Debt = $2,448M ($700M Commercial Paper + $500M 2.95% due Jan 2027 + $1,248M 2.45% due Mar 2027)
    # LT Debt = $10,614M (Total $13,062M)
    # Subsequent Event (Nov 18, 2026 8-K): Issued $2,000M Senior Notes ($750M 5.60% due 2031, $600M 5.80% due 2034, $650M 6.00% due 2036; net proceeds ~$1,980M) -> modeled in Q4 2026E!
    # Maturities: 2027 ($1,748M), 2028 ($774M), 2029 ($2,723M), 2030 ($597M) — assumed refinanced via new senior notes to keep gross leverage ~1.6x–1.8x EBITDA!
    set_cell(ws_sched, 30, 1, "Long-Term Senior Notes — Beginning Balance", style="label")
    set_cell(ws_sched, 30, 5, "=D33", fmt=FMT_CURR, style="formula")
    for col in range(6, 10):
        prev = get_column_letter(col - 1)
        set_cell(ws_sched, 30, col, f"={prev}33", fmt=FMT_CURR, style="formula")

    set_cell(ws_sched, 31, 1, "New Senior Notes Issuance (Nov 2026 $2.0B + Refinancings)", style="label")
    for col, v, s in [
        (5, 2000, "Nov 18, 2026 Senior Notes offering: $750M 5.60% '31, $600M 5.80% '34, $650M 6.00% '36 (Form 8-K 2026-11-17)"),
        (6, 1000, "Partial refinancing of 2027 maturities ($1,748M) [ASSUMPTION]"),
        (7, 750,  "Refinancing of 2028 maturity ($774M) [ASSUMPTION]"),
        (8, 2500, "Refinancing of 2029 maturities ($2,723M) [ASSUMPTION]"),
        (9, 600,  "Refinancing of 2030 maturity ($597M) [ASSUMPTION]"),
    ]:
        set_cell(ws_sched, 31, col, v, fmt=FMT_CURR, style="input", comment=f"Source: {s}")

    set_cell(ws_sched, 32, 1, "Scheduled Senior Notes Maturities / Repayments", style="label")
    for col, v, s in [
        (5, 0,     "No remaining Q4 2026 maturities (Q3 2026 10-Q Note 4)"),
        (6, -1748, "$500M 2.95% & $1,248M 2.45% Notes due 2027 (Q3 2026 10-Q Note 4)"),
        (7, -774,  "$774M 4.75% Notes due 2028 (Q3 2026 10-Q Note 4)"),
        (8, -2723, "$982M 4.25%, $498M 2.50%, $1,243M 2.95% Notes due 2029 (Q3 2026 10-Q Note 4)"),
        (9, -597,  "$597M 1.25% Notes due 2030 (Q3 2026 10-Q Note 4)"),
    ]:
        set_cell(ws_sched, 32, col, v, fmt=FMT_CURR, style="input", comment=f"Source: {s}")

    set_cell(ws_sched, 33, 1, "Long-Term Senior Notes — Ending Balance", style="label", bold=True)
    set_cell(ws_sched, 33, 2, 11394, fmt=FMT_CURR, style="input", bold=True, comment="FY2025 10-K BS")
    set_cell(ws_sched, 33, 3, 12370, fmt=FMT_CURR, style="input", bold=True, comment="Q3 2026 10-Q BS (Dec 31, 2025)")
    set_cell(ws_sched, 33, 4, 10614, fmt=FMT_CURR, style="input", bold=True, comment="Q3 2026 10-Q BS (Sept 30, 2026)")
    # Note: In Q3 2026A, $1,748M due 2027 is classified in ST Debt ($2,448M = $700M CP + $1,748M current maturities).
    # In FY2026E, $1,748M remains in ST Debt, LT Debt increases by $2,000M Nov 2026 Notes -> $12,614M.
    # In FY2027E, the $1,748M ST current maturities are paid off (moved out of ST Debt) while $1,000M new LT Notes issued!
    # Cleanest non-overlapping structure: track Total Senior Notes (Row 33 = LT Notes, Row 34 = ST Current Maturities/CP + Revolver Sweep)
    set_cell(ws_sched, 33, 5, "=E30+E31", fmt=FMT_CURR, style="formula", bold=True)
    # For FY27E: 2027 maturities ($1,748M) were already sitting in ST Debt at YE26E, so LT Debt adds E31 ($1,000M) without double-deducting $1,748M from LT!
    # For FY28E-FY30E: Maturities come out of LT Debt directly!
    set_cell(ws_sched, 33, 6, "=F30+F31", fmt=FMT_CURR, style="formula", bold=True)
    for col in range(7, 10):
        cl = get_column_letter(col)
        set_cell(ws_sched, 33, col, f"={cl}30+{cl}31+{cl}32", fmt=FMT_CURR, style="formula", bold=True)

    # Commercial Paper / Current Maturities / Revolver Sweep (Row 34-37)
    # Row 34: Scheduled ST Debt before Revolver (FY24: 4, FY25: 718, Q3'26: 2448, FY26E: 2448, FY27E-30E: 700 CP base!)
    set_cell(ws_sched, 34, 1, "Commercial Paper & Current Maturities (Pre-Sweep)", style="label")
    for col, v, s in [
        (2, 4, "FY2025 10-K BS"), (3, 718, "Q3 2026 10-Q BS ($715M CP + $3M 2026 Notes)"),
        (4, 2448, "Q3 2026 10-Q BS ($700M CP + $1,748M 2027 Notes)"),
        (5, 2448, "Retains $700M CP + $1,748M 2027 Notes at YE26E"),
        (6, 700,  "$1,748M 2027 Notes repaid in FY27E; $700M CP maintained [ASSUMPTION]"),
        (7, 700,  "$700M CP maintained [ASSUMPTION]"),
        (8, 700,  "$700M CP maintained [ASSUMPTION]"),
        (9, 700,  "$700M CP maintained [ASSUMPTION]"),
    ]:
        set_cell(ws_sched, 34, col, v, fmt=FMT_CURR, style="input", comment=f"Source: {s}")

    # Row 35: Revolver Draw / (Repayment) — ensures Ending Cash >= Minimum Cash Target ($1,500M)
    # Cash Flow Statement will have Row 32 = "Cash Before Revolver Sweep" (Cols: F=FY26E, G=FY27E, H=FY28E, I=FY29E, J=FY30E)
    set_cell(ws_sched, 35, 1, "Revolver Draw / (Paydown) — Minimum Cash Sweep", style="label")
    for col in range(2, 5):
        set_cell(ws_sched, 35, col, 0, fmt=FMT_CURR, style="input")
    cf_col_map = {5: "F", 6: "G", 7: "H", 8: "I", 9: "J"}
    for col in range(5, 10):
        prev = get_column_letter(col - 1)
        cf_cl = cf_col_map[col]
        # Draw if Cash Before Revolver < Min Cash; pay down prior revolver if Cash Before Revolver > Min Cash
        set_cell(ws_sched, 35, col,
                 f"=MAX(0,'Assumptions & Drivers'!$B$14-'Cash Flow Statement'!{cf_cl}32)-MIN({prev}36,MAX(0,'Cash Flow Statement'!{cf_cl}32-'Assumptions & Drivers'!$B$14))",
                 fmt=FMT_CURR, style="formula")

    set_cell(ws_sched, 36, 1, "Revolver Ending Balance", style="label")
    for col in range(2, 5):
        set_cell(ws_sched, 36, col, 0, fmt=FMT_CURR, style="input")
    for col in range(5, 10):
        cl = get_column_letter(col)
        prev = get_column_letter(col - 1)
        set_cell(ws_sched, 36, col, f"={prev}36+{cl}35", fmt=FMT_CURR, style="formula")

    set_cell(ws_sched, 37, 1, "Total Short-Term Debt (BS Line)", style="label", bold=True)
    for col in range(2, 10):
        cl = get_column_letter(col)
        set_cell(ws_sched, 37, col, f"={cl}34+{cl}36", fmt=FMT_CURR, style="formula", bold=True)

    set_cell(ws_sched, 38, 1, "Total Gross Debt (ST + LT)", style="label", bold=True, fill=FILL_LBLUE)
    for col in range(2, 10):
        cl = get_column_letter(col)
        set_cell(ws_sched, 38, col, f"={cl}33+{cl}37", fmt=FMT_CURR, style="formula", bold=True, fill=FILL_LBLUE, border=BDR_SUB)

    # Row 39: Net Debt Change for Cash Flow Statement (Q4 stub in FY26E = E38-D38; Annual in FY27E-30E = Curr - Prev)
    set_cell(ws_sched, 39, 1, "Net Debt Issuance / (Repayment) (Period Cash Flow)", style="label")
    for col in range(5, 10):
        cl = get_column_letter(col)
        prev = get_column_letter(col - 1)
        set_cell(ws_sched, 39, col, f"={cl}38-{prev}38", fmt=FMT_CURR, style="formula")

    # Row 40: Projected Net Interest Expense (Non-Circular: Beginning-of-Period Debt & Cash!)
    # FY26E guidance: $380M–$390M GAAP net interest expense ($267M 9M26A + ~$120M Q4 2026E = ~$387M!)
    # FY27E–FY30E: Beginning LT Debt * Blended Coupon + Beginning ST/Rev * 5.0% - Beginning Cash * 4.0%
    set_cell(ws_sched, 40, 1, "Projected Interest Expense, net (Non-Circular Beg-Bal)", style="label", bold=True)
    set_cell(ws_sched, 40, 2, 298, fmt=FMT_CURR, style="input", comment="Oct 23, 2026 8-K Pro Forma Continuing Ops")
    set_cell(ws_sched, 40, 3, 288, fmt=FMT_CURR, style="input", comment="Oct 23, 2026 8-K Pro Forma Continuing Ops")
    set_cell(ws_sched, 40, 4, 267, fmt=FMT_CURR, style="input", comment="Q3 2026 10-Q (9M 2026A)")
    # FY26E = 9M26A ($267M) + Q4 2026E interest on Q3 ending debt (~$120M) = $387M (right inside $380-$390M guidance!)
    set_cell(ws_sched, 40, 5, "=D40+(D33*'Assumptions & Drivers'!$B$17+D37*'Assumptions & Drivers'!$B$16-'Balance Sheet'!D6*'Assumptions & Drivers'!$B$15)/4+18",
             fmt=FMT_CURR, style="formula", bold=True)
    # FY27E-FY30E: Beginning LT Debt blends up toward 4.2%-4.7% as lower-coupon notes refinance into 5.79% notes!
    blended_coupons = {6: 0.0410, 7: 0.0435, 8: 0.0455, 9: 0.0485}
    for col in range(6, 10):
        prev = get_column_letter(col - 1)
        bs_prev_col = get_column_letter(col - 1)  # BS cols match sched cols: B=24A, C=25A, D=Q3'26A, E=26E, F=27E, G=28E, H=29E, I=30E!
        cpn = blended_coupons[col]
        set_cell(ws_sched, 40, col,
                 f"={prev}33*{cpn:.4f}+{prev}37*'Assumptions & Drivers'!$B$16-'Balance Sheet'!{bs_prev_col}6*'Assumptions & Drivers'!$B$15",
                 fmt=FMT_CURR, style="formula", bold=True)

    # --- Schedule 4: Share Count, Dividends, Buybacks & Redeemable NCI Roll-Forward (Rows 43-56) ---
    style_section(ws_sched, 43, 9, "4. SHARE COUNT, CAPITAL RETURN & REDEEMABLE NCI ROLL-FORWARD")
    set_cell(ws_sched, 44, 1, "Annual Share Repurchases ($M, Full Year)", style="label")
    set_cell(ws_sched, 44, 2, 3301, fmt=FMT_CURR, style="input", comment="FY2025 10-K CF")
    set_cell(ws_sched, 44, 3, 5001, fmt=FMT_CURR, style="input", comment="FY2025 10-K CF")
    set_cell(ws_sched, 44, 4, 4100, fmt=FMT_CURR, style="input", comment="Q3 2026 10-Q CF (9M 2026A)")
    for i, col in enumerate(range(5, 10)):
        ac = get_column_letter(2 + i)
        set_cell(ws_sched, 44, col, f"='Assumptions & Drivers'!{ac}$87", fmt=FMT_CURR, style="link")

    # Assumed Average Repurchase Price ($/sh) growing ~6%/yr from current $461.24 (Row 45)
    set_cell(ws_sched, 45, 1, "Assumed Avg Share Repurchase Price ($/sh)", style="label")
    set_cell(ws_sched, 45, 5, "='Assumptions & Drivers'!$B$8", fmt=FMT_CURR_DEC, style="link")
    for col in range(6, 10):
        prev = get_column_letter(col - 1)
        set_cell(ws_sched, 45, col, f"={prev}45*1.06", fmt=FMT_CURR_DEC, style="formula")

    # Ending Basic Shares Outstanding (M) (Row 46)
    # YE24: 311.5M (approx), YE25: 298.5M (actual 415 issued - 109 treasury = ~306M? Wait: Q3'25 actual 303.4M, Q4'25 buybacks ~$2.5B -> ~298.5M; Q3'26A actual = 289.9M; Oct 26 ASR final settlement = -1.3M!)
    set_cell(ws_sched, 46, 1, "Ending Basic Shares Outstanding (M)", style="label", bold=True)
    set_cell(ws_sched, 46, 2, 309.0, fmt=FMT_NUM1, style="input", comment="FY2025 10-K")
    set_cell(ws_sched, 46, 3, 298.5, fmt=FMT_NUM1, style="input", comment="Derived from Q3 2026 10-Q Note 8 share roll")
    set_cell(ws_sched, 46, 4, 289.9, fmt=FMT_NUM1, style="input", comment="Q3 2026 10-Q IS Line 99 (Actual shares Sept 30, 2026)")
    # FY26E ending = Q3'26 (289.9) - Oct 26 prepaid ASR delivery (1.3M) - Q4 buybacks ((E44-D44)/E45) + 0.1M RSU vest
    set_cell(ws_sched, 46, 5, "=D46-1.3-(E44-D44)/E45+0.1", fmt=FMT_NUM1, style="formula", bold=True)
    for col in range(6, 10):
        cl = get_column_letter(col)
        prev = get_column_letter(col - 1)
        set_cell(ws_sched, 46, col, f"={prev}46-({cl}44/{cl}45)+0.4", fmt=FMT_NUM1, style="formula", bold=True)

    # Weighted-Average Diluted Shares (M) (Row 47)
    set_cell(ws_sched, 47, 1, "Weighted-Average Diluted Shares (M)", style="label", bold=True, fill=FILL_LBLUE)
    set_cell(ws_sched, 47, 2, 311.9, fmt=FMT_NUM1, style="input", bold=True, fill=FILL_LBLUE, comment="Oct 23, 2026 8-K")
    set_cell(ws_sched, 47, 3, 305.1, fmt=FMT_NUM1, style="input", bold=True, fill=FILL_LBLUE, comment="Oct 23, 2026 8-K")
    set_cell(ws_sched, 47, 4, 294.9, fmt=FMT_NUM1, style="input", bold=True, fill=FILL_LBLUE, comment="Q3 2026 10-Q (9M 2026A weighted-avg diluted)")
    # FY26E weighted avg = 0.75 * 9M26A (294.9) + 0.25 * (avg of 288.6 and YE26E + 0.3 dilutive)
    set_cell(ws_sched, 47, 5, "=0.75*D47+0.25*(AVERAGE(D46-1.3,E46)+0.3)", fmt=FMT_NUM1, style="formula", bold=True, fill=FILL_LBLUE)
    for col in range(6, 10):
        cl = get_column_letter(col)
        prev = get_column_letter(col - 1)
        set_cell(ws_sched, 47, col, f"=AVERAGE({prev}46,{cl}46)+0.3", fmt=FMT_NUM1, style="formula", bold=True, fill=FILL_LBLUE)

    # Dividend Per Share ($) & Total Dividends Paid ($M) (Rows 48-49)
    set_cell(ws_sched, 48, 1, "Dividend Per Share ($/sh)", style="label")
    set_cell(ws_sched, 48, 2, 3.64, fmt=FMT_CURR_DEC, style="input", comment="FY2025 10-K Equity Statement")
    set_cell(ws_sched, 48, 3, 3.84, fmt=FMT_CURR_DEC, style="input", comment="FY2025 10-K Equity Statement")
    set_cell(ws_sched, 48, 4, 2.91, fmt=FMT_CURR_DEC, style="input", comment="Q3 2026 10-Q (9M 2026A = 3 x $0.97)")
    set_cell(ws_sched, 48, 5, 3.88, fmt=FMT_CURR_DEC, style="input", comment="FY2026 Annualized = 4 x $0.97/qtr (Q3 2026 ER)")
    for i, col in enumerate(range(6, 10)):
        prev = get_column_letter(col - 1)
        ac = get_column_letter(3 + i)
        set_cell(ws_sched, 48, col, f"={prev}48*(1+'Assumptions & Drivers'!{ac}$88)", fmt=FMT_CURR_DEC, style="formula")

    set_cell(ws_sched, 49, 1, "Total Common Dividends Paid ($M, Full Year)", style="label")
    set_cell(ws_sched, 49, 2, 1134, fmt=FMT_CURR, style="input", comment="FY2025 10-K CF")
    set_cell(ws_sched, 49, 3, 1170, fmt=FMT_CURR, style="input", comment="FY2025 10-K CF")
    set_cell(ws_sched, 49, 4, 856, fmt=FMT_CURR, style="input", comment="Q3 2026 10-Q CF (9M 2026A)")
    # FY26E = 9M26A ($856M) + Q4 ($0.97 * ~286M shares)
    set_cell(ws_sched, 49, 5, "=D49+0.97*AVERAGE(D46-1.3,E46)", fmt=FMT_CURR, style="formula")
    for col in range(6, 10):
        cl = get_column_letter(col)
        set_cell(ws_sched, 49, col, f"={cl}48*{cl}47", fmt=FMT_CURR, style="formula")

    # Redeemable NCI Roll-Forward (CME 27% Indices Stake) (Rows 51-55)
    # Note: Redeemable NCI NI (~92% of total NCI NI) is distributed ~95% annually in cash distributions, leaving carrying value stable unless marked to fair value (which is an equity/retained-earnings reclass that nets to zero on Total Liab+RedNCI+Equity!)
    set_cell(ws_sched, 51, 1, "Net Income Attributable to NCI (Full Year — IS Link)", style="label")
    for col, is_cl in is_rev_col_map.items():
        if col == 4:
            set_cell(ws_sched, 51, col, 323, fmt=FMT_CURR, style="input", comment="Q3 2026 10-Q (9M 2026A NCI NI)")
        else:
            set_cell(ws_sched, 51, col, f"=-'Income Statement'!{is_cl}24", fmt=FMT_CURR, style="link")

    set_cell(ws_sched, 52, 1, "Distributions to NCI Holders ($M, Full Year)", style="label")
    set_cell(ws_sched, 52, 2, 287, fmt=FMT_CURR, style="input", comment="FY2025 10-K CF")
    set_cell(ws_sched, 52, 3, 321, fmt=FMT_CURR, style="input", comment="FY2025 10-K CF")
    set_cell(ws_sched, 52, 4, 269, fmt=FMT_CURR, style="input", comment="Q3 2026 10-Q CF (9M 2026A)")
    for col in range(5, 10):
        cl = get_column_letter(col)
        # Historical payout ratio ~90-95% of NCI net income (CME sweeps quarterly cash dividends from Indices JV)
        set_cell(ws_sched, 52, col, f"={cl}51*0.92", fmt=FMT_CURR, style="formula")

    set_cell(ws_sched, 53, 1, "Redeemable NCI Ending Carrying Value (CME 27% Indices)", style="label", bold=True, fill=FILL_LBLUE)
    set_cell(ws_sched, 53, 2, 4252, fmt=FMT_CURR, style="input", bold=True, fill=FILL_LBLUE, comment="FY2025 10-K BS")
    set_cell(ws_sched, 53, 3, 4917, fmt=FMT_CURR, style="input", bold=True, fill=FILL_LBLUE, comment="Q3 2026 10-Q BS (Dec 31, 2025)")
    set_cell(ws_sched, 53, 4, 5348, fmt=FMT_CURR, style="input", bold=True, fill=FILL_LBLUE, comment="Q3 2026 10-Q BS & Note 8 ($5,346M Indices FV mark)")
    # For clean accounting roll-forward: Redeemable NCI grows by retained NCI earnings (92% of NCI NI - 92% of NCI Distributions)
    set_cell(ws_sched, 53, 5, "=D53+0.92*((E51-D51)-(E52-D52))", fmt=FMT_CURR, style="formula", bold=True, fill=FILL_LBLUE)
    for col in range(6, 10):
        cl = get_column_letter(col)
        prev = get_column_letter(col - 1)
        set_cell(ws_sched, 53, col, f"={prev}53+0.92*({cl}51-{cl}52)", fmt=FMT_CURR, style="formula", bold=True, fill=FILL_LBLUE)

    set_cell(ws_sched, 54, 1, "Nonredeemable NCI in Equity (Ending)", style="label")
    set_cell(ws_sched, 54, 2, 97, fmt=FMT_CURR, style="input", comment="FY2025 10-K BS")
    set_cell(ws_sched, 54, 3, 108, fmt=FMT_CURR, style="input", comment="Q3 2026 10-Q BS")
    set_cell(ws_sched, 54, 4, 120, fmt=FMT_CURR, style="input", comment="Q3 2026 10-Q BS")
    set_cell(ws_sched, 54, 5, "=D54+0.08*((E51-D51)-(E52-D52))", fmt=FMT_CURR, style="formula")
    for col in range(6, 10):
        cl = get_column_letter(col)
        prev = get_column_letter(col - 1)
        set_cell(ws_sched, 54, col, f"={prev}54+0.08*({cl}51-{cl}52)", fmt=FMT_CURR, style="formula")

    # =========================================================================
    # TAB 4: INCOME STATEMENT (Continuing Operations GAAP + Non-GAAP Rec)
    # =========================================================================
    # Columns: A=Line Item, B=FY2023A, C=FY2024A, D=FY2025A, E=LTM Q3'26, F=FY2026E, G=FY2027E, H=FY2028E, I=FY2029E, J=FY2030E
    style_banner(
        ws_is, 10,
        "S&P GLOBAL INC. (NYSE: SPGI) — CONSOLIDATED INCOME STATEMENT (CONTINUING OPERATIONS)",
        "USD Millions, except per-share data | Excludes Mobility Global Discontinued Ops | GAAP & Non-GAAP Explicitly Reconciled | SBC Expensed"
    )
    is_hdrs = ["Income Statement ($M)", "FY2023A", "FY2024A", "FY2025A", "LTM Q3'26", "FY2026E", "FY2027E", "FY2028E", "FY2029E", "FY2030E"]
    style_col_headers(ws_is, 4, is_hdrs)

    style_section(ws_is, 5, 10, "1. CONTINUING OPERATIONS GAAP INCOME STATEMENT (SBC FULLY EXPENSED INSIDE OPEX)")

    # Row 6: Revenue (linked from Revenue Model Row 25: B=23A, C=24A, D=25A, F=LTM, G=26E, H=27E, I=28E, J=29E, K=30E)
    rev_link_cols = {2: "B", 3: "C", 4: "D", 5: "F", 6: "G", 7: "H", 8: "I", 9: "J", 10: "K"}
    set_cell(ws_is, 6, 1, "Revenue (Continuing Operations)", style="label", bold=True, fill=FILL_LBLUE)
    for col, rcl in rev_link_cols.items():
        set_cell(ws_is, 6, col, f"='Revenue Model'!{rcl}25", fmt=FMT_CURR, style="link", bold=True, fill=FILL_LBLUE, border=BDR_SUB)

    set_cell(ws_is, 7, 1, "  YoY Revenue Growth (%)", style="note")
    for col in [3, 4, 6, 7, 8, 9, 10]:
        cl = get_column_letter(col)
        prev = get_column_letter(4 if col == 6 else col - 1)
        set_cell(ws_is, 7, col, f"=({cl}6/{prev}6)-1", fmt=FMT_PCT, style="formula")
    set_cell(ws_is, 7, 5, "=(E6/D6)-1", fmt=FMT_PCT, style="formula")

    # Row 8: Operating-Related Expenses (incl. SBC)
    # FY23A: 3,733, FY24A: 3,874, FY25A: 4,050 (Oct 23 8-K Cont Ops), LTM Q3'26: 9M26 3,159 + 4Q25 1,053 = 4,212
    set_cell(ws_is, 8, 1, "Operating-Related Expenses (incl. SBC)", style="label")
    for col, v, s in [
        (2, 3733, "Oct 23, 2026 8-K Pro Forma Continuing Ops"),
        (3, 3874, "Oct 23, 2026 8-K Pro Forma Continuing Ops"),
        (4, 4050, "Oct 23, 2026 8-K Continuing Ops Subtotal"),
        (5, 4212, "LTM Q3'26 = 9M26A ($3,159M, Q3 10-Q) + 4Q25A ($1,053M, July 6 8-K/A)"),
    ]:
        set_cell(ws_is, 8, col, v, fmt=FMT_CURR, style="input", comment=f"Source: {s}")
    for i, col in enumerate(range(6, 11)):
        cl = get_column_letter(col)
        ac = get_column_letter(2 + i)
        set_cell(ws_is, 8, col, f"={cl}6*'Assumptions & Drivers'!{ac}$82", fmt=FMT_CURR, style="formula")

    # Row 9: Selling & General Expenses (incl. SBC & restructuring)
    # FY23A: 2,711, FY24A: 2,763, FY25A: 2,873 (Oct 23 8-K Cont Ops), LTM Q3'26: 9M26 1,990 + 4Q25 832 = 2,822
    set_cell(ws_is, 9, 1, "Selling & General Expenses (incl. SBC & Restructuring)", style="label")
    for col, v, s in [
        (2, 2711, "Oct 23, 2026 8-K Pro Forma Continuing Ops"),
        (3, 2763, "Oct 23, 2026 8-K Pro Forma Continuing Ops"),
        (4, 2873, "Oct 23, 2026 8-K Continuing Ops Subtotal"),
        (5, 2822, "LTM Q3'26 = 9M26A ($1,990M, Q3 10-Q) + 4Q25A ($832M, July 6 8-K/A)"),
    ]:
        set_cell(ws_is, 9, col, v, fmt=FMT_CURR, style="input", comment=f"Source: {s}")
    for i, col in enumerate(range(6, 11)):
        cl = get_column_letter(col)
        ac = get_column_letter(2 + i)
        set_cell(ws_is, 9, col, f"={cl}6*'Assumptions & Drivers'!{ac}$83", fmt=FMT_CURR, style="formula")

    # Row 10: Depreciation (FY23A 92, FY24A 83, FY25A 96, LTM 114 [86+28]; Forecast linked from Supporting Schedules Row 21)
    set_cell(ws_is, 10, 1, "Depreciation", style="label")
    for col, v, s in [
        (2, 92, "Oct 23, 2026 8-K"), (3, 83, "Oct 23, 2026 8-K"),
        (4, 96, "Oct 23, 2026 8-K"), (5, 114, "LTM Q3'26 = 9M26A ($86M) + 4Q25A ($28M)"),
    ]:
        set_cell(ws_is, 10, col, v, fmt=FMT_CURR, style="input", comment=f"Source: {s}")
    for i, col in enumerate(range(6, 11)):
        sc_cl = get_column_letter(5 + i)
        set_cell(ws_is, 10, col, f"='Supporting Schedules'!{sc_cl}21", fmt=FMT_CURR, style="link")

    # Row 11: Amortization of Intangibles (Deal-Related Amortization)
    # FY23A 740, FY24A 775, FY25A 766, LTM 788 (598+190); Forecast linked from Supporting Schedules Row 24
    set_cell(ws_is, 11, 1, "Amortization of Intangibles (Deal-Related)", style="label")
    for col, v, s in [
        (2, 740, "Oct 23, 2026 8-K"), (3, 775, "Oct 23, 2026 8-K"),
        (4, 766, "Oct 23, 2026 8-K"), (5, 788, "LTM Q3'26 = 9M26A ($598M) + 4Q25A ($190M)"),
    ]:
        set_cell(ws_is, 11, col, v, fmt=FMT_CURR, style="input", comment=f"Source: {s}")
    for i, col in enumerate(range(6, 11)):
        sc_cl = get_column_letter(5 + i)
        set_cell(ws_is, 11, col, f"='Supporting Schedules'!{sc_cl}24", fmt=FMT_CURR, style="link")

    # Row 12: Total Operating Expenses
    set_cell(ws_is, 12, 1, "Total Operating Expenses", style="label", bold=True)
    for col in range(2, 11):
        cl = get_column_letter(col)
        set_cell(ws_is, 12, col, f"=SUM({cl}8:{cl}11)", fmt=FMT_CURR, style="formula", bold=True, border=BDR_SUB)

    # Row 13: (Gain) / Loss on Dispositions (Negative = Gain that increases Op Profit, matching SEC filing convention)
    # FY23A: +70 (loss), FY24A: -59, FY25A: -273 (OSTTRA), LTM: -656 (-386 9M26 + -270 4Q25), FY26E: -386 (actual 9M26 gains; $0 Q4), FY27E-30E: 0
    set_cell(ws_is, 13, 1, "(Gain) / Loss on Dispositions, net", style="label")
    for col, v, s in [
        (2, 70,   "Oct 23 8-K (Eng. Solutions loss net of LCD contingent gain)"),
        (3, -59,  "Oct 23 8-K (PrimeOne & Fincentric gains)"),
        (4, -273, "Oct 23 8-K (OSTTRA $270M gain + Fincentric $3M)"),
        (5, -656, "LTM Q3'26 = 9M26A (-$386M) + 4Q25A (-$270M OSTTRA)"),
        (6, -386, "Actual 9M26A gains (SLB Energy $200M, STG EDM/thinkFolio $172M, Centennial $11M, OSTTRA $3M); $0 assumed Q4"),
        (7, 0,    "No non-recurring disposition gains forecast [ASSUMPTION]"),
        (8, 0,    "[ASSUMPTION]"), (9, 0, "[ASSUMPTION]"), (10, 0, "[ASSUMPTION]"),
    ]:
        set_cell(ws_is, 13, col, v, fmt=FMT_CURR, style="input", comment=f"Source: {s}")

    # Row 14: Equity in Income on Unconsolidated Subsidiaries (Negative = Income, matching SEC filing convention; $0 post-OSTTRA sale)
    set_cell(ws_is, 14, 1, "Equity in (Income) on Unconsolidated Subsidiaries", style="label")
    for col, v, s in [
        (2, -36, "Oct 23 8-K (OSTTRA JV)"), (3, -43, "Oct 23 8-K (OSTTRA JV)"),
        (4, -28, "Oct 23 8-K (OSTTRA JV through Oct 10, 2025)"), (5, 1, "LTM Q3'26 (4Q25 $1M true-up; $0 in 9M26 post-OSTTRA)"),
        (6, 0, "OSTTRA sold Oct 10, 2025"), (7, 0, "Post-OSTTRA"), (8, 0, "Post-OSTTRA"), (9, 0, "Post-OSTTRA"), (10, 0, "Post-OSTTRA"),
    ]:
        set_cell(ws_is, 14, col, v, fmt=FMT_CURR, style="input", comment=f"Source: {s}")

    # Row 15: GAAP Operating Profit (EBIT) = Revenue - Total OpEx - (Gain)/Loss - Equity in (Income)
    set_cell(ws_is, 15, 1, "GAAP Operating Profit (EBIT)", style="label", bold=True, fill=FILL_MBLUE)
    for col in range(2, 11):
        cl = get_column_letter(col)
        set_cell(ws_is, 15, col, f"={cl}6-{cl}12-{cl}13-{cl}14", fmt=FMT_CURR, style="formula", bold=True, fill=FILL_MBLUE, border=BDR_SUB)
    set_cell(ws_is, 16, 1, "  GAAP Operating Margin (%)", style="note")
    for col in range(2, 11):
        cl = get_column_letter(col)
        set_cell(ws_is, 16, col, f"={cl}15/{cl}6", fmt=FMT_PCT, style="formula")

    # Row 17: Normalized Recurring GAAP EBIT (Ex-One-Time Disposition Gains; Feeds DCF NOPAT cleanly!)
    set_cell(ws_is, 17, 1, "Recurring GAAP EBIT (ex-Disposition Gains; DCF Basis)", style="label", bold=True)
    for col in range(2, 11):
        cl = get_column_letter(col)
        set_cell(ws_is, 17, col, f"={cl}6-{cl}12-{cl}14", fmt=FMT_CURR, style="formula", bold=True)
    set_cell(ws_is, 18, 1, "  Recurring GAAP EBIT Margin (%)", style="note")
    for col in range(2, 11):
        cl = get_column_letter(col)
        set_cell(ws_is, 18, col, f"={cl}17/{cl}6", fmt=FMT_PCT, style="formula")

    # Row 19: Recurring GAAP EBITDA (= Recurring GAAP EBIT + D&A; SBC fully expensed!)
    set_cell(ws_is, 19, 1, "Recurring GAAP EBITDA (SBC Fully Expensed)", style="label", bold=True, fill=FILL_LBLUE)
    for col in range(2, 11):
        cl = get_column_letter(col)
        set_cell(ws_is, 19, col, f"={cl}17+{cl}10+{cl}11", fmt=FMT_CURR, style="formula", bold=True, fill=FILL_LBLUE, border=BDR_SUB)
    set_cell(ws_is, 20, 1, "  Recurring GAAP EBITDA Margin (%)", style="note")
    for col in range(2, 11):
        cl = get_column_letter(col)
        set_cell(ws_is, 20, col, f"={cl}19/{cl}6", fmt=FMT_PCT, style="formula")

    # Below-the-Line Items (Rows 21-27)
    # Row 21: Other (Income) / Expense, net (FY23 +15, FY24 -25, FY25 -36, LTM -21 [-10 9M26 + -11 4Q25], FY26E -14, FY27E-30E -12)
    set_cell(ws_is, 21, 1, "Other (Income) / Expense, net", style="label")
    for col, v in [(2, 15), (3, -25), (4, -36), (5, -21), (6, -14), (7, -12), (8, -12), (9, -12), (10, -12)]:
        set_cell(ws_is, 21, col, v, fmt=FMT_CURR, style="input", comment="Pension/non-operating income per SEC filings / [ASSUMPTION] forward")

    # Row 22: Interest Expense, net (FY23 335, FY24 298, FY25 288, LTM 322 [267+55]; Forecast linked from Supporting Schedules Row 40!)
    set_cell(ws_is, 22, 1, "Interest Expense, net", style="label")
    for col, v, s in [
        (2, 335, "Oct 23 8-K"), (3, 298, "Oct 23 8-K"), (4, 288, "Oct 23 8-K"),
        (5, 322, "LTM Q3'26 = 9M26A ($267M) + 4Q25A ($55M)"),
    ]:
        set_cell(ws_is, 22, col, v, fmt=FMT_CURR, style="input", comment=f"Source: {s}")
    for i, col in enumerate(range(6, 11)):
        sc_cl = get_column_letter(5 + i)
        set_cell(ws_is, 22, col, f"='Supporting Schedules'!{sc_cl}40", fmt=FMT_CURR, style="link")

    # Row 23: Pre-Tax Income (EBT)
    set_cell(ws_is, 23, 1, "Income from Continuing Operations Before Taxes (EBT)", style="label", bold=True)
    for col in range(2, 11):
        cl = get_column_letter(col)
        set_cell(ws_is, 23, col, f"={cl}15-{cl}21-{cl}22", fmt=FMT_CURR, style="formula", bold=True, border=BDR_SUB)

    # Row 24: Wait — put Tax on Row 24, NI Cont Ops on Row 25, Less NCI on Row 26!
    # HOLD ON! Earlier in Supporting Schedules Row 51 we linked `='Income Statement'!{is_cl}24` for NCI! Let's update Supporting Schedules Row 51 to Row 27 after writing IS, OR keep exact row numbers! Let's check exact row numbers right here:
    # Let's make:
    # Row 24: Provision for Income Taxes
    # Row 25: Net Income from Continuing Operations
    # Row 26: Less: Net Income Attributable to Non-Controlling Interests (negative number)
    # Row 27: Net Income Attributable to S&P Global Inc.
    # Let's fix Supporting Schedules Row 51 immediately after IS so it points to Row 26!

    set_cell(ws_is, 24, 1, "Provision for Income Taxes", style="label")
    for col, v, s in [
        (2, 715, "Oct 23 8-K"), (3, 1049, "Oct 23 8-K"), (4, 1338, "Oct 23 8-K Continuing Ops Subtotal"),
        (5, 1612, "LTM Q3'26 = 9M26A ($1,220M) + 4Q25A ($392M)"),
    ]:
        set_cell(ws_is, 24, col, v, fmt=FMT_CURR, style="input", comment=f"Source: {s}")
    for i, col in enumerate(range(6, 11)):
        cl = get_column_letter(col)
        ac = get_column_letter(2 + i)
        set_cell(ws_is, 24, col, f"={cl}23*'Assumptions & Drivers'!{ac}$86", fmt=FMT_CURR, style="formula")

    set_cell(ws_is, 25, 1, "Net Income from Continuing Operations", style="label", bold=True)
    for col in range(2, 11):
        cl = get_column_letter(col)
        set_cell(ws_is, 25, col, f"={cl}23-{cl}24", fmt=FMT_CURR, style="formula", bold=True, border=BDR_SUB)

    # Row 26: Less: Net Income Attributable to Non-Controlling Interests (CME 27% Indices + minor Crisil NCI)
    # Historical: FY23 -267, FY24 -315, FY25 -349, LTM -413 (-323 9M26 + -90 4Q25)
    # Check ratio to Indices Revenue: FY23 267/1403=19.0%, FY24 315/1628=19.3%, FY25 349/1850=18.9%, LTM 413/2104=19.6%!
    # Economics: Indices ~71% Op Margin * (1 - 22.5% tax) * 27% CME ownership = 14.9% of Indices Rev (~$325M) + ~$85M Crisil/other NCI (~27% of Indices Op Profit pre-tax / 20% of Indices Rev)! Wait: S&P Dow Jones Indices LLC is an LLC pass-through so SPGI pays tax on SPGI's 73% share while CME's 27% share is reported pre-tax in NCI!! Verify: 9M26 Indices Op Profit = $1,125M × 27% = $303.75M vs actual Redeemable NCI NI = $299M!! BOOM!! THAT'S WHY IT'S ~27% OF PRE-TAX INDICES OPERATING PROFIT ($299M / $1,125M = 26.6%) + $24M Nonredeemable NCI (Crisil)!
    # Let's model NCI dynamically as: -(27% * Indices Revenue * 70% Indices Margin + 32M Nonredeemable NCI) -> exact economic linkage!
    set_cell(ws_is, 26, 1, "Less: Net Income Attributable to Non-Controlling Interests (CME 27% Indices + Other)", style="label")
    for col, v, s in [
        (2, -267, "Oct 23 8-K (Redeemable CME 27% Indices $241M + Nonredeemable $26M)"),
        (3, -315, "Oct 23 8-K (Redeemable $285M + Nonredeemable $30M)"),
        (4, -349, "Oct 23 8-K (Redeemable $317M + Nonredeemable $32M)"),
        (5, -413, "LTM Q3'26 = 9M26A (-$323M: $299M Redeemable + $24M Nonredeemable) + 4Q25A (-$90M)"),
    ]:
        set_cell(ws_is, 26, col, v, fmt=FMT_CURR, style="input", comment=f"Source: {s}")
    for i, col in enumerate(range(6, 11)):
        rev_cl = get_column_letter(7 + i)  # Revenue Model Indices Row 13 cols G..K
        # Pass-through LLC mechanics: 27% * (Indices Rev * 70.5% Op Margin) + $32M Crisil/other NCI
        set_cell(ws_is, 26, col, f"=-('Revenue Model'!{rev_cl}13*0.705*'Assumptions & Drivers'!$B$18+32)", fmt=FMT_CURR, style="formula")

    # Fix Supporting Schedules Row 51 link to point to Row 26!
    for col, is_cl in is_rev_col_map.items():
        if col != 4:
            ws_sched.cell(51, col).value = f"=-'Income Statement'!{is_cl}26"

    # Row 27: Net Income Attributable to S&P Global Inc.
    set_cell(ws_is, 27, 1, "Net Income Attributable to S&P Global Inc. (GAAP)", style="label", bold=True, fill=FILL_MBLUE)
    for col in range(2, 11):
        cl = get_column_letter(col)
        set_cell(ws_is, 27, col, f"={cl}25+{cl}26", fmt=FMT_CURR, style="formula", bold=True, fill=FILL_MBLUE, border=BDR_TOT)
    set_cell(ws_is, 28, 1, "  GAAP Net Margin (%)", style="note")
    for col in range(2, 11):
        cl = get_column_letter(col)
        set_cell(ws_is, 28, col, f"={cl}27/{cl}6", fmt=FMT_PCT, style="formula")

    # Row 29: Diluted Shares (M) (FY23 318.9, FY24 311.9, FY25 305.1, LTM 296.7; Forecast linked from Supporting Schedules Row 47)
    set_cell(ws_is, 29, 1, "Weighted-Average Diluted Shares (M)", style="label")
    for col, v, s in [
        (2, 318.9, "Oct 23 8-K"), (3, 311.9, "Oct 23 8-K"),
        (4, 305.1, "Oct 23 8-K"), (5, 296.7, "LTM avg of 4Q25 (302.1) & 9M26 (294.9)"),
    ]:
        set_cell(ws_is, 29, col, v, fmt=FMT_NUM1, style="input", comment=f"Source: {s}")
    for i, col in enumerate(range(6, 11)):
        sc_cl = get_column_letter(5 + i)
        set_cell(ws_is, 29, col, f"='Supporting Schedules'!{sc_cl}47", fmt=FMT_NUM1, style="link")

    # Row 30: GAAP Diluted EPS ($)
    set_cell(ws_is, 30, 1, "GAAP Diluted EPS — Continuing Operations ($)", style="label", bold=True, fill=FILL_LBLUE)
    for col in range(2, 11):
        cl = get_column_letter(col)
        set_cell(ws_is, 30, col, f"={cl}27/{cl}29", fmt=FMT_CURR_DEC, style="formula", bold=True, fill=FILL_LBLUE, border=BDR_TOT)
    set_cell(ws_is, 31, 1, "  GAAP Diluted EPS YoY Growth (%)", style="note")
    for col in [3, 4, 6, 7, 8, 9, 10]:
        cl = get_column_letter(col)
        prev = get_column_letter(4 if col == 6 else col - 1)
        set_cell(ws_is, 31, col, f"=({cl}30/{prev}30)-1", fmt=FMT_PCT, style="formula")

    # --- Section 2: Non-GAAP Adjusted Reconciliation (Rows 33-42) ---
    style_section(ws_is, 33, 10, "2. NON-GAAP ADJUSTED RECONCILIATION (EXCLUDING DEAL-RELATED AMORTIZATION & ONE-TIME ITEMS; SBC REMAINS EXPENSED)")
    # Row 34: Deal-Related Amortization Add-Back (from Row 11)
    set_cell(ws_is, 34, 1, "Add: Deal-Related Intangible Amortization", style="label")
    for col in range(2, 11):
        cl = get_column_letter(col)
        set_cell(ws_is, 34, col, f"={cl}11", fmt=FMT_CURR, style="formula")

    # Row 35: Other Non-GAAP Operating Adjustments (Restructuring, M&A/Separation, net of Disposition Gains)
    # Note: In FY25 Pro Forma (July 6 8-K/A): OpProfit 6,140 + Deal Amort 806 (incl 41 EqInc amort) + Non-GAAP 28 = Adj OpProfit 6,974!
    # In 9M26: OpProfit 5,627 + Deal Amort 598 + Non-GAAP -292 (incl -386 gain + 94 restructuring/M&A) = Adj OpProfit 5,933!
    # In FY26E: Gain on dispositions (-386) + Restructuring/M&A (+94) = -292 -> wait: let's add back restructuring (+90) and remove disposition gains (+Row 13, which is -386)!
    set_cell(ws_is, 35, 1, "Add / (Less): Restructuring, M&A & Disposition Gains", style="label")
    for col, v, s in [
        (2, 420, "FY23A IHS Markit integration, severance & Eng. Solutions loss"),
        (3, 250, "FY24A IHS Markit integration & severance net of gains"),
        (4, 103, "FY25A Continuing Ops non-GAAP adj ($6,974M Adj Op Profit - $6,105M - $766M)"),
        (5, -398, "LTM Q3'26 (-$292M 9M26 + -$153M 4Q25 + $47M equity/other)"),
        (6, -292, "FY26E: Remove -$386M disposition gains + $94M restructuring/M&A (Q3 2026 ER)"),
        (7, 45,  "Modest ongoing portfolio/restructuring items [ASSUMPTION]"),
        (8, 35,  "[ASSUMPTION]"), (9, 25, "[ASSUMPTION]"), (10, 20, "[ASSUMPTION]"),
    ]:
        set_cell(ws_is, 35, col, v, fmt=FMT_CURR, style="input", comment=f"Source: {s}")

    # Row 36: Non-GAAP Adjusted Operating Profit
    set_cell(ws_is, 36, 1, "Non-GAAP Adjusted Operating Profit", style="label", bold=True, fill=FILL_LBLUE)
    for col in range(2, 11):
        cl = get_column_letter(col)
        set_cell(ws_is, 36, col, f"={cl}15+{cl}34+{cl}35", fmt=FMT_CURR, style="formula", bold=True, fill=FILL_LBLUE, border=BDR_SUB)
    set_cell(ws_is, 37, 1, "  Non-GAAP Adjusted Operating Margin (%)", style="note")
    for col in range(2, 11):
        cl = get_column_letter(col)
        set_cell(ws_is, 37, col, f"={cl}36/{cl}6", fmt=FMT_PCT, style="formula")

    # Row 38: Tax Effect of Non-GAAP Adjustments
    set_cell(ws_is, 38, 1, "Less: Tax Effect on Non-GAAP Adjustments", style="label")
    for col in range(2, 11):
        cl = get_column_letter(col)
        set_cell(ws_is, 38, col, f"=-({cl}34+{cl}35)*0.225", fmt=FMT_CURR, style="formula")

    # Row 39: Non-GAAP Adjusted Net Income Attributable to SPGI
    set_cell(ws_is, 39, 1, "Non-GAAP Adjusted Net Income Attributable to SPGI", style="label", bold=True)
    for col in range(2, 11):
        cl = get_column_letter(col)
        set_cell(ws_is, 39, col, f"={cl}27+{cl}34+{cl}35+{cl}38", fmt=FMT_CURR, style="formula", bold=True, border=BDR_SUB)

    # Row 40: Non-GAAP Adjusted Diluted EPS ($)
    set_cell(ws_is, 40, 1, "Non-GAAP Adjusted Diluted EPS ($)", style="label", bold=True, fill=FILL_MBLUE)
    for col in range(2, 11):
        cl = get_column_letter(col)
        set_cell(ws_is, 40, col, f"={cl}39/{cl}29", fmt=FMT_CURR_DEC, style="formula", bold=True, fill=FILL_MBLUE, border=BDR_TOT)
    set_cell(ws_is, 41, 1, "  Non-GAAP Adjusted EPS YoY Growth (%)", style="note")
    for col in [3, 4, 6, 7, 8, 9, 10]:
        cl = get_column_letter(col)
        prev = get_column_letter(4 if col == 6 else col - 1)
        set_cell(ws_is, 41, col, f"=({cl}40/{prev}40)-1", fmt=FMT_PCT, style="formula")

    # Row 42: Memo Stock-Based Compensation (Embedded inside OpEx — NOT added back to GAAP EBIT or UFCF)
    set_cell(ws_is, 42, 1, "Memo: Stock-Based Compensation (Embedded in OpEx; NOT Added Back)", style="note")
    for col, v, s in [
        (2, 171, "FY2025 10-K Note 8"), (3, 247, "FY2025 10-K Note 8"),
        (4, 210, "FY2025 Continuing Ops est ($236M total less ~$26M Mobility)"),
        (5, 180, "LTM Q3'26 ($127M 9M26A + ~$53M 4Q25)"),
    ]:
        set_cell(ws_is, 42, col, v, fmt=FMT_CURR, style="input", comment=f"Source: {s}")
    for i, col in enumerate(range(6, 11)):
        cl = get_column_letter(col)
        ac = get_column_letter(2 + i)
        set_cell(ws_is, 42, col, f"={cl}6*'Assumptions & Drivers'!{ac}$84", fmt=FMT_CURR, style="formula")

    # =========================================================================
    # TAB 6: CASH FLOW STATEMENT (Continuing Operations + Q4 2026E Stub Bridge)
    # =========================================================================
    # Columns: A=Line Item, B=FY2023A, C=FY2024A, D=FY2025A, E=9M 2026A, F=FY2026E (Q4 Stub+9M), G=FY2027E, H=FY2028E, I=FY2029E, J=FY2030E
    # WAIT: Let's make CF columns crystal clear!
    # For BS tie-out in FY2026E (which rolls from Q3 2026A Sept 30 Balance Sheet!), let's show:
    # Col B: FY2023A (10-K Consolidated), Col C: FY2024A (10-K Consolidated), Col D: FY2025A (10-K Consolidated),
    # Col E: 9M 2026A (Q3 10-Q Cont Ops), Col F: Q4 2026E (Stub — ties Q3'26A BS to FY26E BS!),
    # Col G: FY2026E (Full Year = 9M26A + Q4 2026E!), Col H: FY2027E, Col I: FY2028E, Col J: FY2029E, Col K: FY2030E!
    # OH!! HAVING A DEDICATED Q4 2026E STUB COLUMN (Col F) + FY2026E FULL-YEAR COLUMN (Col G = E + F) MAKES EVERY SINGLE TIE-OUT 100.00% EXACT AND TRANSPARENT!!
    # Let's update Supporting Schedules Row 35 (`cf_col_map`) to match Col F (Q4 2026E) and Cols H..K (FY27E..FY30E)!
    cf_col_map_new = {5: "F", 6: "H", 7: "I", 8: "J", 9: "K"}
    for col in range(5, 10):
        prev = get_column_letter(col - 1)
        cf_cl = cf_col_map_new[col]
        ws_sched.cell(35, col).value = (
            f"=MAX(0,'Assumptions & Drivers'!$B$14-'Cash Flow Statement'!{cf_cl}32)"
            f"-MIN({prev}36,MAX(0,'Cash Flow Statement'!{cf_cl}32-'Assumptions & Drivers'!$B$14))"
        )

    style_banner(
        ws_cf, 11,
        "S&P GLOBAL INC. (NYSE: SPGI) — CONSOLIDATED CASH FLOW STATEMENT",
        "USD Millions | FY23A–FY25A Reported 10-K | 9M 2026A Continuing Ops (Q3 10-Q) | Q4 2026E Stub Bridges Q3'26A BS to FY26E BS"
    )
    cf_hdrs = ["Cash Flow Statement ($M)", "FY2023A", "FY2024A", "FY2025A", "9M 2026A\n(Cont Ops)", "Q4 2026E\n(Stub)", "FY2026E\n(Full Year)", "FY2027E", "FY2028E", "FY2029E", "FY2030E"]
    style_col_headers(ws_cf, 4, cf_hdrs)

    # Operating Activities (Rows 5-15)
    style_section(ws_cf, 5, 11, "1. CASH FLOWS FROM OPERATING ACTIVITIES")
    # Row 6: Net Income from Continuing Operations (IS Row 25: F=26E, G=27E, H=28E, I=29E, J=30E)
    set_cell(ws_cf, 6, 1, "Net Income (Continuing Operations from 9M26A forward)", style="label", bold=True)
    for col, v in [(2, 2893), (3, 4167), (4, 4820), (5, 4150)]:
        set_cell(ws_cf, 6, col, v, fmt=FMT_CURR, style="input", bold=True, comment="FY2025 10-K / Q3 2026 10-Q")
    set_cell(ws_cf, 6, 6, "='Income Statement'!F25-E6", fmt=FMT_CURR, style="link", bold=True)
    set_cell(ws_cf, 6, 7, "=E6+F6", fmt=FMT_CURR, style="formula", bold=True)
    for i, col in enumerate(range(8, 12)):
        is_cl = get_column_letter(7 + i)
        set_cell(ws_cf, 6, col, f"='Income Statement'!{is_cl}25", fmt=FMT_CURR, style="link", bold=True)

    # Row 7: Depreciation
    set_cell(ws_cf, 7, 1, "Depreciation", style="label")
    for col, v in [(2, 101), (3, 96), (4, 110), (5, 86)]:
        set_cell(ws_cf, 7, col, v, fmt=FMT_CURR, style="input")
    set_cell(ws_cf, 7, 6, "='Income Statement'!F10-E7", fmt=FMT_CURR, style="link")
    set_cell(ws_cf, 7, 7, "=E7+F7", fmt=FMT_CURR, style="formula")
    for i, col in enumerate(range(8, 12)):
        is_cl = get_column_letter(7 + i)
        set_cell(ws_cf, 7, col, f"='Income Statement'!{is_cl}10", fmt=FMT_CURR, style="link")

    # Row 8: Amortization of Intangibles
    set_cell(ws_cf, 8, 1, "Amortization of Intangibles", style="label")
    for col, v in [(2, 1042), (3, 1077), (4, 1069), (5, 598)]:
        set_cell(ws_cf, 8, col, v, fmt=FMT_CURR, style="input")
    set_cell(ws_cf, 8, 6, "='Income Statement'!F11-E8", fmt=FMT_CURR, style="link")
    set_cell(ws_cf, 8, 7, "=E8+F8", fmt=FMT_CURR, style="formula")
    for i, col in enumerate(range(8, 12)):
        is_cl = get_column_letter(7 + i)
        set_cell(ws_cf, 8, col, f"='Income Statement'!{is_cl}11", fmt=FMT_CURR, style="link")

    # Row 9: Stock-Based Compensation (Non-cash add-back on CF; offsets APIC on BS!)
    set_cell(ws_cf, 9, 1, "Stock-Based Compensation", style="label")
    for col, v in [(2, 171), (3, 247), (4, 236), (5, 127)]:
        set_cell(ws_cf, 9, col, v, fmt=FMT_CURR, style="input")
    set_cell(ws_cf, 9, 6, "='Income Statement'!F42-E9", fmt=FMT_CURR, style="link")
    set_cell(ws_cf, 9, 7, "=E9+F9", fmt=FMT_CURR, style="formula")
    for i, col in enumerate(range(8, 12)):
        is_cl = get_column_letter(7 + i)
        set_cell(ws_cf, 9, col, f"='Income Statement'!{is_cl}42", fmt=FMT_CURR, style="link")

    # Row 10: Deferred Income Taxes (Ties directly to BS Deferred Tax Liability change: -20% of intangible amort DTL unwind)
    set_cell(ws_cf, 10, 1, "Deferred Income Taxes (Intangibles DTL Unwind)", style="label")
    for col, v in [(2, -381), (3, -323), (4, -242), (5, -114)]:
        set_cell(ws_cf, 10, col, v, fmt=FMT_CURR, style="input")
    # DTL unwinds by ~20% of intangible amortization each period!
    set_cell(ws_cf, 10, 6, "=-F8*0.20", fmt=FMT_CURR, style="formula")
    set_cell(ws_cf, 10, 7, "=E10+F10", fmt=FMT_CURR, style="formula")
    for col in range(8, 12):
        cl = get_column_letter(col)
        set_cell(ws_cf, 10, col, f"=-{cl}8*0.20", fmt=FMT_CURR, style="formula")

    # Row 11: (Gain)/Loss on Dispositions & Other Non-Cash
    set_cell(ws_cf, 11, 1, "(Gain) / Loss on Dispositions & Other Non-Cash", style="label")
    for col, v in [(2, 344), (3, 190), (4, 90), (5, -420)]:
        set_cell(ws_cf, 11, col, v, fmt=FMT_CURR, style="input", comment="Includes provision for credit losses, restructuring, gains on dispositions")
    for col in [6, 8, 9, 10, 11]:
        set_cell(ws_cf, 11, col, 0, fmt=FMT_CURR, style="input")
    set_cell(ws_cf, 11, 7, "=E11+F11", fmt=FMT_CURR, style="formula")

    # Row 12: Changes in Operating Working Capital (Negative of Supporting Schedules Row 15!)
    set_cell(ws_cf, 12, 1, "Changes in Operating Working Capital (-ΔNWC)", style="label")
    for col, v in [(2, -460), (3, 235), (4, -432), (5, -766)]:
        set_cell(ws_cf, 12, col, v, fmt=FMT_CURR, style="input", comment="Sum of WC changes per 10-K / Q3 10-Q CF")
    set_cell(ws_cf, 12, 6, "=-'Supporting Schedules'!E15", fmt=FMT_CURR, style="link")
    set_cell(ws_cf, 12, 7, "=E12+F12", fmt=FMT_CURR, style="formula")
    for i, col in enumerate(range(8, 12)):
        sc_cl = get_column_letter(6 + i)
        set_cell(ws_cf, 12, col, f"=-'Supporting Schedules'!{sc_cl}15", fmt=FMT_CURR, style="link")

    # Row 13: Cash Provided by Operating Activities (CFO)
    set_cell(ws_cf, 13, 1, "Cash Provided by Operating Activities (CFO)", style="label", bold=True, fill=FILL_MBLUE)
    for col in range(2, 12):
        cl = get_column_letter(col)
        set_cell(ws_cf, 13, col, f"=SUM({cl}6:{cl}12)", fmt=FMT_CURR, style="formula", bold=True, fill=FILL_MBLUE, border=BDR_SUB)

    # Investing Activities (Rows 15-19)
    style_section(ws_cf, 15, 11, "2. CASH FLOWS FROM INVESTING ACTIVITIES")
    # Row 16: Capital Expenditures (Negative)
    set_cell(ws_cf, 16, 1, "Capital Expenditures", style="label")
    for col, v in [(2, -143), (3, -124), (4, -195), (5, -93)]:
        set_cell(ws_cf, 16, col, v, fmt=FMT_CURR, style="input")
    set_cell(ws_cf, 16, 6, "=-('Supporting Schedules'!E20-'Supporting Schedules'!D20)", fmt=FMT_CURR, style="link")
    set_cell(ws_cf, 16, 7, "=E16+F16", fmt=FMT_CURR, style="formula")
    for i, col in enumerate(range(8, 12)):
        sc_cl = get_column_letter(6 + i)
        set_cell(ws_cf, 16, col, f"=-'Supporting Schedules'!{sc_cl}20", fmt=FMT_CURR, style="link")

    # Row 17: Acquisitions, Net of Cash Acquired
    set_cell(ws_cf, 17, 1, "Acquisitions, Net of Cash Acquired", style="label")
    for col, v in [(2, -296), (3, -305), (4, -2023), (5, -208), (6, 0), (8, 0), (9, 0), (10, 0), (11, 0)]:
        set_cell(ws_cf, 17, col, v, fmt=FMT_CURR, style="input", comment="FY25 includes $1.8B With Intelligence; FY26 9M includes Enertel AI & datacenterHawk")
    set_cell(ws_cf, 17, 7, "=E17+F17", fmt=FMT_CURR, style="formula")

    # Row 18: Proceeds from Dispositions & Other Investing
    set_cell(ws_cf, 18, 1, "Proceeds from Dispositions & Other Investing", style="label")
    for col, v in [(2, 1001), (3, 174), (4, 1514), (5, 641), (6, 0), (8, 0), (9, 0), (10, 0), (11, 0)]:
        set_cell(ws_cf, 18, col, v, fmt=FMT_CURR, style="input", comment="FY25 includes $1.5B OSTTRA; 9M26 includes STG & SLB divestitures")
    set_cell(ws_cf, 18, 7, "=E18+F18", fmt=FMT_CURR, style="formula")

    # Row 19: Cash Provided by (Used for) Investing Activities (CFI)
    set_cell(ws_cf, 19, 1, "Cash Provided by (Used for) Investing Activities (CFI)", style="label", bold=True, fill=FILL_LBLUE)
    for col in range(2, 12):
        cl = get_column_letter(col)
        set_cell(ws_cf, 19, col, f"=SUM({cl}16:{cl}18)", fmt=FMT_CURR, style="formula", bold=True, fill=FILL_LBLUE, border=BDR_SUB)

    # Financing Activities (Rows 21-29)
    style_section(ws_cf, 21, 11, "3. CASH FLOWS FROM FINANCING ACTIVITIES")
    # Row 22: Long-Term & Scheduled Debt Issuance / (Repayment) (Excl. Revolver)
    set_cell(ws_cf, 22, 1, "Senior Notes & Short-Term Debt Issuance / (Repayment)", style="label")
    for col, v in [(2, 556), (3, -47), (4, 1704), (5, -18)]:
        set_cell(ws_cf, 22, col, v, fmt=FMT_CURR, style="input")
    # Q4 2026E = Nov 18 $2,000M Senior Notes issuance; FY27E-30E = (LT + ST pre-sweep) change = (Sched33 + Sched34) - Prev(Sched33 + Sched34)
    set_cell(ws_cf, 22, 6, "=('Supporting Schedules'!E33+'Supporting Schedules'!E34)-('Supporting Schedules'!D33+'Supporting Schedules'!D34)", fmt=FMT_CURR, style="link")
    set_cell(ws_cf, 22, 7, "=E22+F22", fmt=FMT_CURR, style="formula")
    for i, col in enumerate(range(8, 12)):
        sc_cl = get_column_letter(6 + i)
        sc_prev = get_column_letter(5 + i)
        set_cell(ws_cf, 22, col, f"=('Supporting Schedules'!{sc_cl}33+'Supporting Schedules'!{sc_cl}34)-('Supporting Schedules'!{sc_prev}33+'Supporting Schedules'!{sc_prev}34)", fmt=FMT_CURR, style="link")

    # Row 23: Revolver Draw / (Repayment) (Linked from Supporting Schedules Row 35)
    set_cell(ws_cf, 23, 1, "Revolver Facility Draw / (Paydown)", style="label")
    for col in range(2, 6):
        set_cell(ws_cf, 23, col, 0, fmt=FMT_CURR, style="input")
    set_cell(ws_cf, 23, 6, "='Supporting Schedules'!E35", fmt=FMT_CURR, style="link")
    set_cell(ws_cf, 23, 7, "=E23+F23", fmt=FMT_CURR, style="formula")
    for i, col in enumerate(range(8, 12)):
        sc_cl = get_column_letter(6 + i)
        set_cell(ws_cf, 23, col, f"='Supporting Schedules'!{sc_cl}35", fmt=FMT_CURR, style="link")

    # Row 24: Common Dividends Paid (Negative)
    set_cell(ws_cf, 24, 1, "Dividends Paid to S&P Global Shareholders", style="label")
    for col, v in [(2, -1147), (3, -1134), (4, -1170), (5, -856)]:
        set_cell(ws_cf, 24, col, v, fmt=FMT_CURR, style="input")
    set_cell(ws_cf, 24, 6, "=-('Supporting Schedules'!E49-'Supporting Schedules'!D49)", fmt=FMT_CURR, style="link")
    set_cell(ws_cf, 24, 7, "=E24+F24", fmt=FMT_CURR, style="formula")
    for i, col in enumerate(range(8, 12)):
        sc_cl = get_column_letter(6 + i)
        set_cell(ws_cf, 24, col, f"=-'Supporting Schedules'!{sc_cl}49", fmt=FMT_CURR, style="link")

    # Row 25: Distributions to Non-Controlling Interest Holders (CME 27% Indices + Other)
    set_cell(ws_cf, 25, 1, "Distributions to Non-Controlling Interest Holders", style="label")
    for col, v in [(2, -280), (3, -287), (4, -321), (5, -269)]:
        set_cell(ws_cf, 25, col, v, fmt=FMT_CURR, style="input")
    set_cell(ws_cf, 25, 6, "=-('Supporting Schedules'!E52-'Supporting Schedules'!D52)", fmt=FMT_CURR, style="link")
    set_cell(ws_cf, 25, 7, "=E25+F25", fmt=FMT_CURR, style="formula")
    for i, col in enumerate(range(8, 12)):
        sc_cl = get_column_letter(6 + i)
        set_cell(ws_cf, 25, col, f"=-'Supporting Schedules'!{sc_cl}52", fmt=FMT_CURR, style="link")

    # Row 26: Share Repurchases (Treasury Stock)
    set_cell(ws_cf, 26, 1, "Repurchase of Common Stock (Treasury Shares)", style="label")
    for col, v in [(2, -3301), (3, -3301), (4, -5001), (5, -4100)]:
        set_cell(ws_cf, 26, col, v, fmt=FMT_CURR, style="input")
    set_cell(ws_cf, 26, 6, "=-('Supporting Schedules'!E44-'Supporting Schedules'!D44)", fmt=FMT_CURR, style="link")
    set_cell(ws_cf, 26, 7, "=E26+F26", fmt=FMT_CURR, style="formula")
    for i, col in enumerate(range(8, 12)):
        sc_cl = get_column_letter(6 + i)
        set_cell(ws_cf, 26, col, f"=-'Supporting Schedules'!{sc_cl}44", fmt=FMT_CURR, style="link")

    # Row 27: Mobility Separation Debt Proceeds / Cash Transfer & Other Financing
    set_cell(ws_cf, 27, 1, "Mobility Spin-Off Debt Proceeds / Cash Transfer & Other", style="label")
    for col, v in [(2, -108), (3, -229), (4, -142), (5, 1626), (6, 0), (8, 0), (9, 0), (10, 0), (11, 0)]:
        set_cell(ws_cf, 27, col, v, fmt=FMT_CURR, style="input", comment="9M26 includes +$1,974M Mobility debt proceeds, -$198M cash transferred, -$150M withholding/excise tax")
    set_cell(ws_cf, 27, 7, "=E27+F27", fmt=FMT_CURR, style="formula")

    # Row 28: Cash Provided by (Used for) Financing Activities (CFF)
    set_cell(ws_cf, 28, 1, "Cash Used for Financing Activities (CFF)", style="label", bold=True, fill=FILL_LBLUE)
    for col in range(2, 12):
        cl = get_column_letter(col)
        set_cell(ws_cf, 28, col, f"=SUM({cl}22:{cl}27)", fmt=FMT_CURR, style="formula", bold=True, fill=FILL_LBLUE, border=BDR_SUB)

    # Row 29: FX & Discontinued Operations Cash Impact
    set_cell(ws_cf, 29, 1, "FX Effect & Discontinued Operations Cash Flow", style="label")
    for col, v in [(2, 12), (3, -61), (4, 62), (5, 350), (6, 0), (8, 0), (9, 0), (10, 0), (11, 0)]:
        set_cell(ws_cf, 29, col, v, fmt=FMT_CURR, style="input", comment="9M26 = -$37M FX + $387M Mobility Discontinued Ops cash flow prior to July 1 spin")
    set_cell(ws_cf, 29, 7, "=E29+F29", fmt=FMT_CURR, style="formula")

    # Cash Reconciliation & Revolver Pre-Sweep Check (Rows 31-36)
    set_cell(ws_cf, 31, 1, "Beginning Cash & Cash Equivalents", style="label")
    set_cell(ws_cf, 31, 2, 1287, fmt=FMT_CURR, style="input")
    set_cell(ws_cf, 31, 3, "=B34", fmt=FMT_CURR, style="formula")
    set_cell(ws_cf, 31, 4, "=C34", fmt=FMT_CURR, style="formula")
    set_cell(ws_cf, 31, 5, 1707, fmt=FMT_CURR, style="input", comment="Q3 2026 10-Q Cont Ops Beg Cash ($1,745M less $38M Discontinued Ops Mobility cash)")
    set_cell(ws_cf, 31, 6, "=E34", fmt=FMT_CURR, style="formula")
    set_cell(ws_cf, 31, 7, "=E31", fmt=FMT_CURR, style="formula")
    set_cell(ws_cf, 31, 8, "=G34", fmt=FMT_CURR, style="formula")
    for col in range(9, 12):
        prev = get_column_letter(col - 1)
        set_cell(ws_cf, 31, col, f"={prev}34", fmt=FMT_CURR, style="formula")

    # Row 32: Cash Before Revolver Sweep (Feeds Supporting Schedules Row 35 — zero circularity!)
    set_cell(ws_cf, 32, 1, "Memo: Ending Cash Before Revolver Sweep", style="note")
    for col in range(2, 12):
        cl = get_column_letter(col)
        set_cell(ws_cf, 32, col, f"={cl}31+{cl}13+{cl}19+{cl}22+SUM({cl}24:{cl}27)+{cl}29", fmt=FMT_CURR, style="formula")

    set_cell(ws_cf, 33, 1, "Net Change in Cash & Cash Equivalents", style="label", bold=True)
    for col in range(2, 12):
        cl = get_column_letter(col)
        set_cell(ws_cf, 33, col, f"={cl}13+{cl}19+{cl}28+{cl}29", fmt=FMT_CURR, style="formula", bold=True)

    set_cell(ws_cf, 34, 1, "Ending Cash & Cash Equivalents", style="label", bold=True, fill=FILL_MBLUE)
    for col in range(2, 12):
        cl = get_column_letter(col)
        set_cell(ws_cf, 34, col, f"={cl}31+{cl}33", fmt=FMT_CURR, style="formula", bold=True, fill=FILL_MBLUE, border=BDR_TOT)

    # Section 4: Free Cash Flow Summary (Rows 36-39)
    style_section(ws_cf, 36, 11, "4. FREE CASH FLOW (SPGI DEFINITION: CFO - CAPEX - NCI DISTRIBUTIONS)")
    set_cell(ws_cf, 37, 1, "Free Cash Flow (Attributable to SPGI = CFO - CapEx - NCI Dist)", style="label", bold=True, fill=FILL_LBLUE)
    for col in range(2, 12):
        cl = get_column_letter(col)
        set_cell(ws_cf, 37, col, f"={cl}13+{cl}16+{cl}25", fmt=FMT_CURR, style="formula", bold=True, fill=FILL_LBLUE, border=BDR_SUB)
    set_cell(ws_cf, 38, 1, "Consolidated Free Cash Flow (CFO - CapEx)", style="label")
    for col in range(2, 12):
        cl = get_column_letter(col)
        set_cell(ws_cf, 38, col, f"={cl}13+{cl}16", fmt=FMT_CURR, style="formula")
    set_cell(ws_cf, 39, 1, "  FCF Conversion (% of GAAP NI Attributable to SPGI)", style="note")
    is_ni_cols = {2: "B", 3: "C", 4: "D", 7: "F", 8: "G", 9: "H", 10: "I", 11: "J"}
    for col, is_cl in is_ni_cols.items():
        cl = get_column_letter(col)
        set_cell(ws_cf, 39, col, f"={cl}37/'Income Statement'!{is_cl}27", fmt=FMT_PCT, style="formula")

    # =========================================================================
    # TAB 5: BALANCE SHEET (Full Balance Check = 0.00 Every Period!)
    # =========================================================================
    # Columns: A=Line Item, B=FY2024A (10-K), C=FY2025A (Q3 10-Q Cont Ops + Disc Ops), D=Q3 2026A (Sept 30 Actual), E=FY2026E, F=FY2027E, G=FY2028E, H=FY2029E, I=FY2030E
    style_banner(
        ws_bs, 9,
        "S&P GLOBAL INC. (NYSE: SPGI) — CONSOLIDATED BALANCE SHEET",
        "USD Millions | Q3 2026A = Sept 30, 2026 Actual (Post-Mobility Spin-Off) | Assets = Liabilities + Redeemable NCI + Equity (= $0.00 Check)"
    )
    bs_hdrs = ["Balance Sheet ($M)", "FY2024A\n(Reported)", "FY2025A\n(Q3 10-Q Comp)", "Q3 2026A\n(Sept 30)", "FY2026E", "FY2027E", "FY2028E", "FY2029E", "FY2030E"]
    style_col_headers(ws_bs, 4, bs_hdrs)

    # ASSETS (Rows 5-19)
    style_section(ws_bs, 5, 9, "ASSETS")
    # Row 6: Cash & Cash Equivalents (Linked from Cash Flow Statement!)
    set_cell(ws_bs, 6, 1, "Cash and Cash Equivalents", style="label")
    set_cell(ws_bs, 6, 2, 1666, fmt=FMT_CURR, style="input", comment="FY2025 10-K BS")
    set_cell(ws_bs, 6, 3, 1707, fmt=FMT_CURR, style="input", comment="Q3 2026 10-Q BS (Dec 31, 2025 cont ops)")
    set_cell(ws_bs, 6, 4, "='Cash Flow Statement'!E34", fmt=FMT_CURR, style="link")
    set_cell(ws_bs, 6, 5, "='Cash Flow Statement'!G34", fmt=FMT_CURR, style="link")
    for i, col in enumerate(range(6, 10)):
        cf_cl = get_column_letter(8 + i)
        set_cell(ws_bs, 6, col, f"='Cash Flow Statement'!{cf_cl}34", fmt=FMT_CURR, style="link")

    # Row 7: Accounts Receivable, net (Linked from Supporting Schedules Row 7)
    set_cell(ws_bs, 7, 1, "Accounts Receivable, net", style="label")
    for col in range(2, 10):
        cl = get_column_letter(col)
        set_cell(ws_bs, 7, col, f"='Supporting Schedules'!{cl}7", fmt=FMT_CURR, style="link")

    # Row 8: Prepaid & Other Current Assets (Linked from Supporting Schedules Row 8)
    set_cell(ws_bs, 8, 1, "Prepaid and Other Current Assets", style="label")
    for col in range(2, 10):
        cl = get_column_letter(col)
        set_cell(ws_bs, 8, col, f"='Supporting Schedules'!{cl}8", fmt=FMT_CURR, style="link")

    # Row 9: Assets Held for Sale & Discontinued Ops Current (FY25A: $196M HFS + $269M Disc Ops = $465M; $0 Q3'26A forward!)
    set_cell(ws_bs, 9, 1, "Assets Held for Sale & Discontinued Ops (Current)", style="label")
    for col, v in [(2, 0), (3, 465), (4, 0), (5, 0), (6, 0), (7, 0), (8, 0), (9, 0)]:
        set_cell(ws_bs, 9, col, v, fmt=FMT_CURR, style="input", comment="FY25A: $196M EDM/thinkFolio HFS + $269M Mobility Disc Ops (Q3 2026 10-Q)")

    # Row 10: Total Current Assets
    set_cell(ws_bs, 10, 1, "Total Current Assets", style="label", bold=True, fill=FILL_LBLUE)
    for col in range(2, 10):
        cl = get_column_letter(col)
        set_cell(ws_bs, 10, col, f"=SUM({cl}6:{cl}9)", fmt=FMT_CURR, style="formula", bold=True, fill=FILL_LBLUE, border=BDR_SUB)

    # Row 11: Property & Equipment, net (Linked from Supporting Schedules Row 22)
    set_cell(ws_bs, 11, 1, "Property and Equipment, net", style="label")
    for col in range(2, 10):
        cl = get_column_letter(col)
        set_cell(ws_bs, 11, col, f"='Supporting Schedules'!{cl}22", fmt=FMT_CURR, style="link")

    # Row 12: Right of Use Assets (Constant post-spin)
    set_cell(ws_bs, 12, 1, "Operating Lease Right-of-Use Assets", style="label")
    for col, v in [(2, 413), (3, 397), (4, 345)]:
        set_cell(ws_bs, 12, col, v, fmt=FMT_CURR, style="input", comment="FY2025 10-K / Q3 2026 10-Q")
    for col in range(5, 10):
        prev = get_column_letter(col - 1)
        set_cell(ws_bs, 12, col, f"={prev}12", fmt=FMT_CURR, style="formula")

    # Row 13: Goodwill (FY24 34,917, FY25 27,616 cont ops, Q3'26 27,596)
    set_cell(ws_bs, 13, 1, "Goodwill", style="label")
    for col, v in [(2, 34917), (3, 27616), (4, 27596)]:
        set_cell(ws_bs, 13, col, v, fmt=FMT_CURR, style="input", comment="Q3 2026 10-Q ($8,859M Mobility goodwill spun off July 1, 2026)")
    for col in range(5, 10):
        prev = get_column_letter(col - 1)
        set_cell(ws_bs, 13, col, f"={prev}13", fmt=FMT_CURR, style="formula")

    # Row 14: Other Intangible Assets, net (Linked from Supporting Schedules Row 25)
    set_cell(ws_bs, 14, 1, "Other Intangible Assets, net", style="label")
    for col in range(2, 10):
        cl = get_column_letter(col)
        set_cell(ws_bs, 14, col, f"='Supporting Schedules'!{cl}25", fmt=FMT_CURR, style="link")

    # Row 15: Equity Investments in Unconsolidated Subsidiaries (FY24 1,774 incl OSTTRA, FY25 590, Q3'26 624)
    set_cell(ws_bs, 15, 1, "Equity Investments in Unconsolidated Subsidiaries", style="label")
    for col, v in [(2, 1774), (3, 590), (4, 624)]:
        set_cell(ws_bs, 15, col, v, fmt=FMT_CURR, style="input", comment="FY25 decline reflects Oct 10, 2025 OSTTRA 50% JV sale")
    for col in range(5, 10):
        prev = get_column_letter(col - 1)
        set_cell(ws_bs, 15, col, f"={prev}15", fmt=FMT_CURR, style="formula")

    # Row 16: Other Non-Current Assets (FY24 837 [246+591], FY25 833, Q3'26 883)
    set_cell(ws_bs, 16, 1, "Other Non-Current Assets (incl. Pension Assets)", style="label")
    for col, v in [(2, 837), (3, 833), (4, 883)]:
        set_cell(ws_bs, 16, col, v, fmt=FMT_CURR, style="input")
    for col in range(5, 10):
        prev = get_column_letter(col - 1)
        set_cell(ws_bs, 16, col, f"={prev}16", fmt=FMT_CURR, style="formula")

    # Row 17: Non-Current Assets of Discontinued Ops (FY25 12,687; $0 Q3'26A forward!)
    set_cell(ws_bs, 17, 1, "Non-Current Assets of Discontinued Operations (Mobility)", style="label")
    for col, v in [(2, 0), (3, 12687), (4, 0), (5, 0), (6, 0), (7, 0), (8, 0), (9, 0)]:
        set_cell(ws_bs, 17, col, v, fmt=FMT_CURR, style="input", comment="Spun off July 1, 2026 (Q3 2026 10-Q Note 2)")

    # Row 18: TOTAL ASSETS
    set_cell(ws_bs, 18, 1, "TOTAL ASSETS", style="label", bold=True, fill=FILL_MBLUE)
    for col in range(2, 10):
        cl = get_column_letter(col)
        set_cell(ws_bs, 18, col, f"={cl}10+SUM({cl}11:{cl}17)", fmt=FMT_CURR, style="formula", bold=True, fill=FILL_MBLUE, border=BDR_TOT)

    # LIABILITIES (Rows 20-34)
    style_section(ws_bs, 20, 9, "LIABILITIES")
    for r, lbl, sched_r in [
        (21, "Accounts Payable", 9),
        (22, "Accrued Compensation and Retirement Contributions", 10),
        (23, "Short-Term Debt (CP, Current Maturities & Revolver)", 37),
        (24, "Income Taxes Currently Payable", 11),
        (25, "Unearned Revenue", 12),
        (26, "Other Current Liabilities", 13),
    ]:
        set_cell(ws_bs, r, 1, lbl, style="label")
        for col in range(2, 10):
            cl = get_column_letter(col)
            set_cell(ws_bs, r, col, f"='Supporting Schedules'!{cl}{sched_r}", fmt=FMT_CURR, style="link")

    # Row 27: Liabilities Held for Sale & Discontinued Ops Current (FY25: $43M HFS + $241M Disc Ops = $284M)
    set_cell(ws_bs, 27, 1, "Liabilities Held for Sale & Discontinued Ops (Current)", style="label")
    for col, v in [(2, 0), (3, 284), (4, 0), (5, 0), (6, 0), (7, 0), (8, 0), (9, 0)]:
        set_cell(ws_bs, 27, col, v, fmt=FMT_CURR, style="input")

    # Row 28: Total Current Liabilities
    set_cell(ws_bs, 28, 1, "Total Current Liabilities", style="label", bold=True, fill=FILL_LBLUE)
    for col in range(2, 10):
        cl = get_column_letter(col)
        set_cell(ws_bs, 28, col, f"=SUM({cl}21:{cl}27)", fmt=FMT_CURR, style="formula", bold=True, fill=FILL_LBLUE, border=BDR_SUB)

    # Row 29: Long-Term Debt (Linked from Supporting Schedules Row 33)
    set_cell(ws_bs, 29, 1, "Long-Term Debt", style="label")
    for col in range(2, 10):
        cl = get_column_letter(col)
        set_cell(ws_bs, 29, col, f"='Supporting Schedules'!{cl}33", fmt=FMT_CURR, style="link")

    # Row 30: Operating Lease Liabilities — Non-Current
    set_cell(ws_bs, 30, 1, "Lease Liabilities — Non-Current", style="label")
    for col, v in [(2, 535), (3, 483), (4, 403)]:
        set_cell(ws_bs, 30, col, v, fmt=FMT_CURR, style="input")
    for col in range(5, 10):
        prev = get_column_letter(col - 1)
        set_cell(ws_bs, 30, col, f"={prev}30", fmt=FMT_CURR, style="formula")

    # Row 31: Pension & Other Postretirement Benefits
    set_cell(ws_bs, 31, 1, "Pension and Other Postretirement Benefits", style="label")
    for col, v in [(2, 180), (3, 178), (4, 175)]:
        set_cell(ws_bs, 31, col, v, fmt=FMT_CURR, style="input")
    for col in range(5, 10):
        prev = get_column_letter(col - 1)
        set_cell(ws_bs, 31, col, f"={prev}31", fmt=FMT_CURR, style="formula")

    # Row 32: Deferred Tax Liability — Non-Current (Rolls with Cash Flow Deferred Taxes Row 10!)
    set_cell(ws_bs, 32, 1, "Deferred Tax Liability — Non-Current", style="label")
    for col, v in [(2, 3397), (3, 2285), (4, 2180)]:
        set_cell(ws_bs, 32, col, v, fmt=FMT_CURR, style="input")
    set_cell(ws_bs, 32, 5, "=D32+'Cash Flow Statement'!F10", fmt=FMT_CURR, style="link")
    for i, col in enumerate(range(6, 10)):
        prev = get_column_letter(col - 1)
        cf_cl = get_column_letter(8 + i)
        set_cell(ws_bs, 32, col, f"={prev}32+'Cash Flow Statement'!{cf_cl}10", fmt=FMT_CURR, style="link")

    # Row 33: Other Non-Current Liabilities + Discontinued Ops Non-Current (FY25: 1,106 + 988 = 2,094)
    set_cell(ws_bs, 33, 1, "Other Non-Current Liabilities (incl. FY25 Disc Ops $988M)", style="label")
    for col, v in [(2, 815), (3, 2094), (4, 764)]:
        set_cell(ws_bs, 33, col, v, fmt=FMT_CURR, style="input")
    for col in range(5, 10):
        prev = get_column_letter(col - 1)
        set_cell(ws_bs, 33, col, f"={prev}33", fmt=FMT_CURR, style="formula")

    # Row 34: TOTAL LIABILITIES
    set_cell(ws_bs, 34, 1, "TOTAL LIABILITIES", style="label", bold=True, fill=FILL_LBLUE)
    for col in range(2, 10):
        cl = get_column_letter(col)
        set_cell(ws_bs, 34, col, f"={cl}28+SUM({cl}29:{cl}33)", fmt=FMT_CURR, style="formula", bold=True, fill=FILL_LBLUE, border=BDR_SUB)

    # Row 36: MEZZANINE — REDEEMABLE NON-CONTROLLING INTERESTS (CME 27% Indices)
    set_cell(ws_bs, 36, 1, "Redeemable Non-Controlling Interests (CME 27% Indices FV)", style="label", bold=True, fill=FILL_GREY)
    for col in range(2, 10):
        cl = get_column_letter(col)
        set_cell(ws_bs, 36, col, f"='Supporting Schedules'!{cl}53", fmt=FMT_CURR, style="link", bold=True, fill=FILL_GREY, border=BDR_SUB)

    # EQUITY (Rows 38-46)
    style_section(ws_bs, 38, 9, "SHAREHOLDERS' EQUITY")
    # Row 39: Common Stock ($415M par)
    set_cell(ws_bs, 39, 1, "Common Stock ($1 par value)", style="label")
    for col in range(2, 10):
        set_cell(ws_bs, 39, col, 415 if col <= 4 else f"={get_column_letter(col-1)}39", fmt=FMT_CURR, style="input" if col <= 4 else "formula")

    # Row 40: Additional Paid-in Capital (Rolls with Stock-Based Compensation from CF Row 9!)
    set_cell(ws_bs, 40, 1, "Additional Paid-in Capital (APIC)", style="label")
    for col, v in [(2, 44321), (3, 44117), (4, 44022)]:
        set_cell(ws_bs, 40, col, v, fmt=FMT_CURR, style="input")
    set_cell(ws_bs, 40, 5, "=D40+'Cash Flow Statement'!F9", fmt=FMT_CURR, style="link")
    for i, col in enumerate(range(6, 10)):
        prev = get_column_letter(col - 1)
        cf_cl = get_column_letter(8 + i)
        set_cell(ws_bs, 40, col, f"={prev}40+'Cash Flow Statement'!{cf_cl}9", fmt=FMT_CURR, style="link")

    # Row 41: Retained Income (Rolls with NI Attributable to SPGI + Dividends Paid [neg]!)
    # Q4 2026E NI Attributable to SPGI = IS!F27 - 3827 (actual 9M26A NI Cont Ops Attributable to SPGI per Q3 10-Q!)
    set_cell(ws_bs, 41, 1, "Retained Income", style="label")
    for col, v in [(2, 20977), (3, 23666), (4, 16481)]:
        set_cell(ws_bs, 41, col, v, fmt=FMT_CURR, style="input", comment="Q3 2026 reflects -$9,753M Mobility Global tax-free spin-off distribution")
    set_cell(ws_bs, 41, 5, "=D41+('Income Statement'!F27-3827)+'Cash Flow Statement'!F24", fmt=FMT_CURR, style="link")
    for i, col in enumerate(range(6, 10)):
        prev = get_column_letter(col - 1)
        is_cl = get_column_letter(7 + i)
        cf_cl = get_column_letter(8 + i)
        set_cell(ws_bs, 41, col, f"={prev}41+'Income Statement'!{is_cl}27+'Cash Flow Statement'!{cf_cl}24", fmt=FMT_CURR, style="link")

    # Row 42: Accumulated Other Comprehensive Loss (AOCI)
    set_cell(ws_bs, 42, 1, "Accumulated Other Comprehensive Loss (AOCI)", style="label")
    for col, v in [(2, -883), (3, -697), (4, -802)]:
        set_cell(ws_bs, 42, col, v, fmt=FMT_CURR, style="input")
    for col in range(5, 10):
        prev = get_column_letter(col - 1)
        set_cell(ws_bs, 42, col, f"={prev}42", fmt=FMT_CURR, style="formula")

    # Row 43: Less: Common Stock in Treasury (Rolls with CF Share Repurchases Row 26 [negative]!)
    set_cell(ws_bs, 43, 1, "Less: Common Stock in Treasury, at cost", style="label")
    for col, v in [(2, -31671), (3, -36374), (4, -40406)]:
        set_cell(ws_bs, 43, col, v, fmt=FMT_CURR, style="input")
    set_cell(ws_bs, 43, 5, "=D43+'Cash Flow Statement'!F26", fmt=FMT_CURR, style="link")
    for i, col in enumerate(range(6, 10)):
        prev = get_column_letter(col - 1)
        cf_cl = get_column_letter(8 + i)
        set_cell(ws_bs, 43, col, f"={prev}43+'Cash Flow Statement'!{cf_cl}26", fmt=FMT_CURR, style="link")

    # Row 44: Total Equity — Controlling Interests (SPGI)
    set_cell(ws_bs, 44, 1, "Total Equity — Controlling Interests (S&P Global Inc.)", style="label", bold=True)
    for col in range(2, 10):
        cl = get_column_letter(col)
        set_cell(ws_bs, 44, col, f"=SUM({cl}39:{cl}43)", fmt=FMT_CURR, style="formula", bold=True, border=BDR_SUB)

    # Row 45: Nonredeemable Non-Controlling Interests (Linked from Supporting Schedules Row 54)
    set_cell(ws_bs, 45, 1, "Nonredeemable Non-Controlling Interests", style="label")
    for col in range(2, 10):
        cl = get_column_letter(col)
        set_cell(ws_bs, 45, col, f"='Supporting Schedules'!{cl}54", fmt=FMT_CURR, style="link")

    # Row 46: Total Equity
    set_cell(ws_bs, 46, 1, "TOTAL EQUITY", style="label", bold=True, fill=FILL_LBLUE)
    for col in range(2, 10):
        cl = get_column_letter(col)
        set_cell(ws_bs, 46, col, f"={cl}44+{cl}45", fmt=FMT_CURR, style="formula", bold=True, fill=FILL_LBLUE, border=BDR_SUB)

    # Row 47: TOTAL LIABILITIES, REDEEMABLE NCI & EQUITY
    set_cell(ws_bs, 47, 1, "TOTAL LIABILITIES, REDEEMABLE NCI & EQUITY", style="label", bold=True, fill=FILL_MBLUE)
    for col in range(2, 10):
        cl = get_column_letter(col)
        set_cell(ws_bs, 47, col, f"={cl}34+{cl}36+{cl}46", fmt=FMT_CURR, style="formula", bold=True, fill=FILL_MBLUE, border=BDR_TOT)

    # Row 48: BALANCE CHECK (MUST = $0.00 EVERY PERIOD!)
    set_cell(ws_bs, 48, 1, "BALANCE SHEET CHECK (Assets - L&E; Must = $0)", style="label", bold=True, fill=FILL_MBLUE)
    for col in range(2, 10):
        cl = get_column_letter(col)
        set_cell(ws_bs, 48, col, f"={cl}18-{cl}47", fmt=FMT_CURR_DEC, style="formula", bold=True, fill=FILL_MBLUE, border=BDR_TOT)

    # Section: Credit & Leverage Metrics (Rows 50-56)
    style_section(ws_bs, 50, 9, "CREDIT, LIQUIDITY & LEVERAGE METRICS")
    set_cell(ws_bs, 51, 1, "Total Gross Debt ($M)", style="label")
    set_cell(ws_bs, 52, 1, "Net Debt ($M, Gross Debt - Cash)", style="label")
    set_cell(ws_bs, 53, 1, "Total Gross Debt / Recurring EBITDA (x)", style="label", bold=True)
    set_cell(ws_bs, 54, 1, "Net Debt / Recurring EBITDA (x) (Target: 2.0x–2.5x)", style="label", bold=True)
    set_cell(ws_bs, 55, 1, "Interest Coverage (EBITDA / Net Interest Expense)", style="label")
    set_cell(ws_bs, 56, 1, "Credit Facility Covenant Check (Gross Debt/EBITDA <= 4.0x)", style="label")
    for col in range(2, 10):
        cl = get_column_letter(col)
        is_cl = is_rev_col_map[col]
        set_cell(ws_bs, 51, col, f"={cl}23+{cl}29", fmt=FMT_CURR, style="formula")
        set_cell(ws_bs, 52, col, f"={cl}51-{cl}6", fmt=FMT_CURR, style="formula")
        set_cell(ws_bs, 53, col, f"={cl}51/'Income Statement'!{is_cl}19", fmt=FMT_MULT, style="formula", bold=True)
        set_cell(ws_bs, 54, col, f"={cl}52/'Income Statement'!{is_cl}19", fmt=FMT_MULT, style="formula", bold=True)
        set_cell(ws_bs, 55, col, f"='Income Statement'!{is_cl}19/'Income Statement'!{is_cl}22", fmt=FMT_MULT, style="formula")
        set_cell(ws_bs, 56, col, f'=IF({cl}53<=4,"COMPLIANT","BREACH")', style="formula", align="center")

    # =========================================================================
    # TAB 8: DCF (Exact Sheet Name 'DCF' for validate_dcf.py Compatibility!)
    # =========================================================================
    # Columns: A=Label, B=Value / FY2025A, C=FY2026E, D=FY2027E, E=FY2028E, F=FY2029E, G=FY2030E, H=Notes
    style_banner(
        ws_dcf, 8,
        "S&P GLOBAL INC. (NYSE: SPGI) — DISCOUNTED CASH FLOW (DCF) & WACC VALUATION",
        "USD Millions, except per-share data | Gross-Debt WACC | Mid-Year UFCF & Perpetuity TV | End-of-Year Exit Multiple TV | SBC Expensed"
    )

    # Row 4: Active Scenario Link
    set_cell(ws_dcf, 4, 1, "Active Scenario (Controlled on Assumptions & Drivers):", style="label", bold=True, fill=FILL_MBLUE)
    set_cell(ws_dcf, 4, 2, "='Assumptions & Drivers'!B4", fmt=FMT_INT, style="link", bold=True, fill=FILL_MBLUE, align="center")
    set_cell(ws_dcf, 4, 3, "='Assumptions & Drivers'!C4", style="link", bold=True, fill=FILL_MBLUE, align="center")

    # Section 1: TSM Diluted Share Count & Balance Sheet Valuation Bridge Inputs (Rows 6-20)
    style_section(ws_dcf, 6, 8, "1. MARKET DATA, TSM DILUTED SHARES & BALANCE SHEET BRIDGE INPUTS (SEPT 30, 2026 / NOV 27, 2026)")
    style_col_headers(ws_dcf, 7, ["Input / Component", "Value", "Units", "Source / Methodology", "", "", "", ""])

    bridge_inputs = [
        (8,  "Current Share Price (NYSE: SPGI)", "='Assumptions & Drivers'!B8", FMT_CURR_DEC, "link", "USD/sh", "NYSE close 2026-11-27"),
        (9,  "Basic Shares Outstanding (Sept 30, 2026 Actual)", 289.90, FMT_NUM2, "input", "M", "Q3 2026 Form 10-Q IS Line 99 (actual shares 2026-09-30)"),
        (10, "Less: Prepaid Oct 26, 2026 ASR Final Settlement Shares", -1.30, FMT_NUM2, "input", "M", "Q3 2026 10-Q Note 8 ($2.6B ASR cash already paid July 29, 2026; 1.3M true-up shares delivered Oct 26, 2026)"),
        (11, "Add: Unvested Dilutive RSUs ($0 Strike — 100% Dilutive)", 0.25, FMT_NUM2, "input", "M", "Q3 2026 10-Q Note 9 (0.2M dilutive securities + pro rata vesting)"),
        (12, "Options Outstanding (Legacy, <0.1M @ $74.46 Avg Strike)", 0.05, FMT_NUM2, "input", "M", "FY2025 10-K Note 8 (<0.1M options exercisable at $74.46 WAEP)"),
        (13, "Options Weighted-Average Exercise Price", 74.46, FMT_CURR_DEC, "input", "USD/sh", "FY2025 10-K Note 8"),
        (14, "TSM Net Dilutive Option Shares", "=IF(B8>B13,B12-(B12*B13/B8),0)", FMT_NUM2, "formula", "M", "Treasury Stock Method: Options - (Options * Strike / Price)"),
        (15, "Total Fully Diluted Shares (TSM Basis)", "=B9+B10+B11+B14", FMT_NUM2, "formula", "M", "Effective Basic (288.60M) + RSUs (0.25M) + TSM Options (0.04M)"),
        (16, "Diluted Market Capitalization (E)", "=B8*B15", FMT_CURR, "formula", "$M", "Share Price x TSM Diluted Shares"),
        (17, "Total Gross Debt (D) — Sept 30, 2026", "='Balance Sheet'!D51", FMT_CURR, "link", "$M", "Q3 2026 10-Q ($2,448M ST + $10,614M LT; Nov 18 $2B notes cash-neutral on Net Debt)"),
        (18, "Preferred Stock (P)", 0.0, FMT_CURR, "input", "$M", "Q3 2026 10-Q ($0 preferred outstanding)"),
        (19, "Cash & Cash Equivalents — Sept 30, 2026", "='Balance Sheet'!D6", FMT_CURR, "link", "$M", "Q3 2026 10-Q BS ($2,441M)"),
        (20, "Equity Investments in Unconsolidated Subsidiaries", "='Balance Sheet'!D15", FMT_CURR, "link", "$M", "Q3 2026 10-Q BS ($624M)"),
        (21, "Total Non-Controlling Interest (NCI) — Carrying Fair Value", "='Balance Sheet'!D36+'Balance Sheet'!D45", FMT_CURR, "link", "$M", "Q3 2026 10-Q BS: $5,348M Redeemable NCI (CME 27% Indices marked to FV) + $120M Nonredeemable"),
        (22, "Current Enterprise Value (EV)", "=B16+B17+B18+B21-B19-B20", FMT_CURR, "formula", "$M", "E + Gross Debt + Preferred + NCI - Cash - Equity Investments"),
    ]
    for r, lbl, val, fmt, st, unit, note in bridge_inputs:
        is_tot = r in (15, 16, 22)
        set_cell(ws_dcf, r, 1, lbl, style="label", bold=is_tot, fill=FILL_LBLUE if is_tot else None)
        set_cell(ws_dcf, r, 2, val, fmt=fmt, style=st, bold=is_tot, fill=FILL_LBLUE if is_tot else None,
                 border=BDR_SUB if is_tot else None, comment=f"Source: {note}" if st == "input" else None)
        set_cell(ws_dcf, r, 3, unit, style="label", align="center")
        ws_dcf.merge_cells(start_row=r, start_column=4, end_row=r, end_column=8)
        set_cell(ws_dcf, r, 4, note, style="note")

    # Section 2: WACC Build (Gross-Capitalization Weights: E + D + P = 100%) (Rows 24-38)
    style_section(ws_dcf, 24, 8, "2. WEIGHTED AVERAGE COST OF CAPITAL (WACC) — GROSS CAPITALIZATION WEIGHTS")
    wacc_rows = [
        (25, "Risk-Free Rate (10-Year US Treasury)", "='Assumptions & Drivers'!B9", FMT_PCT2, "link", "4.936% as of Nov 27, 2026"),
        (26, "5-Year Monthly Equity Beta", "='Assumptions & Drivers'!B11", FMT_NUM2, "link", "1.033 (Yahoo Finance 2026-11-27)"),
        (27, "Equity Risk Premium (ERP)", "='Assumptions & Drivers'!B10", FMT_PCT2, "link", "4.50% US implied ERP [ASSUMPTION]"),
        (28, "Cost of Equity (Ke = Rf + Beta * ERP)", "=B25+B26*B27", FMT_PCT2, "formula", "CAPM Cost of Equity"),
        (29, "Pre-Tax Cost of Debt (Kd)", "='Assumptions & Drivers'!B12", FMT_PCT2, "link", "5.79% weighted coupon of Nov 16, 2026 $2.0B Senior Notes (Form 8-K)"),
        (30, "Marginal Tax Rate", "='Assumptions & Drivers'!B13", FMT_PCT2, "link", "22.50% midpoint of FY26 guidance"),
        (31, "After-Tax Cost of Debt (Kd * (1 - Tax))", "=B29*(1-B30)", FMT_PCT2, "formula", "Tax-shielded market cost of debt"),
        (32, "Cost of Preferred Stock (Kp)", 0.0, FMT_PCT2, "input", "0.00% ($0 preferred stock outstanding)"),
        (33, "Total Gross Capitalization (E + D + P)", "=B16+B17+B18", FMT_CURR, "formula", "Excludes NCI (NCI deducted in EV-to-Equity bridge per dcf-model rules)"),
        (34, "Equity Weight (E / (E + D + P))", "=B16/B33", FMT_PCT2, "formula", "Bounded 0%–100%"),
        (35, "Gross Debt Weight (D / (E + D + P))", "=B17/B33", FMT_PCT2, "formula", "Gross Debt weight (never Net Debt/EV)"),
        (36, "Preferred Weight (P / (E + D + P))", "=B18/B33", FMT_PCT2, "formula", "0.00%"),
        (37, "Capital Structure Weight Sum Check", "=SUM(B34:B36)", FMT_PCT2, "formula", "Must equal 100.00%"),
        (38, "Weighted Average Cost of Capital (WACC)", "=B34*B28+B35*B31+B36*B32", FMT_PCT2, "formula", "Single authoritative WACC cell (named range DCF_WACC)"),
    ]
    for r, lbl, val, fmt, st, note in wacc_rows:
        is_wacc = (r == 38)
        is_sub = r in (28, 31, 33, 37)
        set_cell(ws_dcf, r, 1, lbl, style="label", bold=(is_wacc or is_sub), fill=FILL_MBLUE if is_wacc else (FILL_LBLUE if is_sub else None))
        set_cell(ws_dcf, r, 2, val, fmt=fmt, style=st, bold=(is_wacc or is_sub),
                 fill=FILL_MBLUE if is_wacc else (FILL_LBLUE if is_sub else None),
                 border=BDR_TOT if is_wacc else (BDR_SUB if is_sub else None),
                 comment=f"Source: {note}" if st == "input" else None)
        ws_dcf.merge_cells(start_row=r, start_column=3, end_row=r, end_column=8)
        set_cell(ws_dcf, r, 3, note, style="note")
    add_named_range(wb, "DCF_WACC", "DCF", "B38")

    # Section 3: Unlevered Free Cash Flow (UFCF) Forecast (FY2026E–FY2030E) (Rows 40-56)
    # Columns: C=FY2026E, D=FY2027E, E=FY2028E, F=FY2029E, G=FY2030E
    style_section(ws_dcf, 40, 8, "3. UNLEVERED FREE CASH FLOW (UFCF) PROJECTIONS — MID-YEAR DISCOUNTING (SBC FULLY EXPENSED)")
    style_col_headers(ws_dcf, 41, ["UFCF Line Item ($M)", "FY2025A", "FY2026E", "FY2027E", "FY2028E", "FY2029E", "FY2030E", "Notes / Linkage"])

    # IS forecast columns are F..J (FY26E..FY30E), FY25A is D
    # Supporting Schedules forecast columns are E..I (FY26E..FY30E)
    dcf_is_map = {2: "D", 3: "F", 4: "G", 5: "H", 6: "I", 7: "J"}
    dcf_sc_map = {3: "E", 4: "F", 5: "G", 6: "H", 7: "I"}

    set_cell(ws_dcf, 42, 1, "Revenue (Continuing Operations)", style="label", bold=True)
    for col, is_cl in dcf_is_map.items():
        set_cell(ws_dcf, 42, col, f"='Income Statement'!{is_cl}6", fmt=FMT_CURR, style="link", bold=True)
    set_cell(ws_dcf, 42, 8, "Linked from Income Statement", style="note")

    set_cell(ws_dcf, 43, 1, "Recurring GAAP EBIT (ex-Disposition Gains; SBC Expensed)", style="label", bold=True)
    for col, is_cl in dcf_is_map.items():
        set_cell(ws_dcf, 43, col, f"='Income Statement'!{is_cl}17", fmt=FMT_CURR, style="link", bold=True)
    set_cell(ws_dcf, 43, 8, "SBC kept as real economic expense", style="note")

    set_cell(ws_dcf, 44, 1, "  Recurring GAAP EBIT Margin (%)", style="note")
    for col in range(2, 8):
        cl = get_column_letter(col)
        set_cell(ws_dcf, 44, col, f"={cl}43/{cl}42", fmt=FMT_PCT, style="formula")

    set_cell(ws_dcf, 45, 1, "Less: Cash Taxes on EBIT (EBIT x Marginal Tax Rate)", style="label")
    for col in range(2, 8):
        cl = get_column_letter(col)
        set_cell(ws_dcf, 45, col, f"=-{cl}43*$B$30", fmt=FMT_CURR, style="formula")
    set_cell(ws_dcf, 45, 8, "Unlevered cash tax @ 22.5%", style="note")

    set_cell(ws_dcf, 46, 1, "NOPAT (Net Operating Profit After Tax)", style="label", bold=True, fill=FILL_LBLUE)
    for col in range(2, 8):
        cl = get_column_letter(col)
        set_cell(ws_dcf, 46, col, f"={cl}43+{cl}45", fmt=FMT_CURR, style="formula", bold=True, fill=FILL_LBLUE, border=BDR_SUB)

    set_cell(ws_dcf, 47, 1, "Add: Depreciation & Amortization", style="label")
    for col, is_cl in dcf_is_map.items():
        set_cell(ws_dcf, 47, col, f"='Income Statement'!{is_cl}10+'Income Statement'!{is_cl}11", fmt=FMT_CURR, style="link")
    set_cell(ws_dcf, 47, 8, "Non-cash D&A (incl. deal-related amort)", style="note")

    set_cell(ws_dcf, 48, 1, "Less: Capital Expenditures", style="label")
    set_cell(ws_dcf, 48, 2, -167, fmt=FMT_CURR, style="input", comment="FY2025 Cont Ops CapEx ($195M total - $28M Mobility)")
    for col, sc_cl in dcf_sc_map.items():
        set_cell(ws_dcf, 48, col, f"=-'Supporting Schedules'!{sc_cl}20", fmt=FMT_CURR, style="link")
    set_cell(ws_dcf, 48, 8, "~1.1% of revenue (~$162M FY26E)", style="note")

    set_cell(ws_dcf, 49, 1, "Less: Change in Net Working Capital (+Use / -Source)", style="label")
    set_cell(ws_dcf, 49, 2, -320, fmt=FMT_CURR, style="input", comment="FY2025 historical NWC use")
    # Note: Supporting Schedules Row 16 is Annual ΔNWC (+Use / -Source), so UFCF subtracts it: =-'Supporting Schedules'!E16!
    # Wait: check sign! In SPGI, Unearned Revenue (~27% of rev) > AR (~21.4% of rev), so as revenue grows, NWC becomes MORE negative -> ΔNWC < 0 -> -ΔNWC is a small SOURCE of cash! Let's verify in recalc!
    for col, sc_cl in dcf_sc_map.items():
        set_cell(ws_dcf, 49, col, f"=-'Supporting Schedules'!{sc_cl}16", fmt=FMT_CURR, style="link")
    set_cell(ws_dcf, 49, 8, "Subscription unearned revenue float", style="note")

    set_cell(ws_dcf, 50, 1, "UNLEVERED FREE CASH FLOW (UFCF)", style="label", bold=True, fill=FILL_MBLUE)
    for col in range(2, 8):
        cl = get_column_letter(col)
        set_cell(ws_dcf, 50, col, f"={cl}46+{cl}47+{cl}48+{cl}49", fmt=FMT_CURR, style="formula", bold=True, fill=FILL_MBLUE, border=BDR_TOT)
    set_cell(ws_dcf, 50, 8, "Consolidated UFCF before NCI", style="note")

    set_cell(ws_dcf, 51, 1, "  Memo: Recurring GAAP EBITDA", style="note")
    for col, is_cl in dcf_is_map.items():
        set_cell(ws_dcf, 51, col, f"='Income Statement'!{is_cl}19", fmt=FMT_CURR, style="link")

    set_cell(ws_dcf, 52, 1, "Mid-Year Discount Period (t - 0.5)", style="label")
    for i, col in enumerate(range(3, 8)):
        set_cell(ws_dcf, 52, col, 0.5 + i, fmt=FMT_NUM1, style="input", comment="Mid-year discounting convention (t - 0.5)")
    set_cell(ws_dcf, 52, 8, "Mid-year cash flow timing", style="note")

    set_cell(ws_dcf, 53, 1, "Discount Factor (1 / (1 + WACC)^(t - 0.5))", style="label")
    for col in range(3, 8):
        cl = get_column_letter(col)
        set_cell(ws_dcf, 53, col, f"=1/((1+$B$38)^{cl}52)", fmt="0.0000", style="formula")

    set_cell(ws_dcf, 54, 1, "Present Value of UFCF", style="label", bold=True, fill=FILL_LBLUE)
    for col in range(3, 8):
        cl = get_column_letter(col)
        set_cell(ws_dcf, 54, col, f"={cl}50*{cl}53", fmt=FMT_CURR, style="formula", bold=True, fill=FILL_LBLUE, border=BDR_SUB)

    # Section 4: Valuation Bridge — Primary Perpetuity Growth & Cross-Check Exit Multiple (Rows 56-79)
    style_section(ws_dcf, 56, 8, "4. TERMINAL VALUE & ENTERPRISE-TO-EQUITY BRIDGE (PERPETUITY GROWTH PRIMARY vs. EXIT MULTIPLE CROSS-CHECK)")
    style_col_headers(ws_dcf, 57, ["Valuation Bridge Component", "Perpetuity Growth\n(Primary)", "Exit Multiple\n(Cross-Check)", "Notes / Methodology", "", "", "", ""])

    # Row 58: Terminal Growth Rate (g) [Col B] / Exit EV/EBITDA Multiple [Col C]
    set_cell(ws_dcf, 58, 1, "Terminal Growth Rate (g) / Exit EV/EBITDA Multiple", style="label", bold=True)
    set_cell(ws_dcf, 58, 2, "='Assumptions & Drivers'!B89", fmt=FMT_PCT2, style="link", bold=True)
    set_cell(ws_dcf, 58, 3, "='Assumptions & Drivers'!B90", fmt=FMT_MULT, style="link", bold=True)
    ws_dcf.merge_cells("D58:H58")
    set_cell(ws_dcf, 58, 4, "Linked to Active Case (Base: g=3.00%, Exit=19.5x vs 20.8x peer median)", style="note")
    add_named_range(wb, "TerminalGrowth", "DCF", "B58")

    # Row 59: Undiscounted Terminal Value
    set_cell(ws_dcf, 59, 1, "Undiscounted Terminal Value (FY2030E)", style="label")
    set_cell(ws_dcf, 59, 2, "=G50*(1+B58)/($B$38-B58)", fmt=FMT_CURR, style="formula")
    set_cell(ws_dcf, 59, 3, "=G51*C58", fmt=FMT_CURR, style="formula")
    ws_dcf.merge_cells("D59:H59")
    set_cell(ws_dcf, 59, 4, "Perp: UFCF_5*(1+g)/(WACC-g); Exit: EBITDA_5 * Exit Multiple", style="note")

    # Row 60: Terminal Value Discount Period (Mid-year N-0.5=4.5 for Perp; Strict End-of-Year N=5.0 for Exit Multiple!)
    set_cell(ws_dcf, 60, 1, "Terminal Value Discount Period (Years)", style="label")
    set_cell(ws_dcf, 60, 2, "=G52", fmt=FMT_NUM1, style="formula")
    set_cell(ws_dcf, 60, 3, "=G52+0.5", fmt=FMT_NUM1, style="formula")
    ws_dcf.merge_cells("D60:H60")
    set_cell(ws_dcf, 60, 4, "Perpetuity TV discounted at mid-year (N-0.5=4.5); Exit Multiple TV strictly at end-of-year (N=5.0)", style="note")

    # Row 61: PV of Explicit Period UFCFs (FY26E–FY30E)
    set_cell(ws_dcf, 61, 1, "PV of Explicit Period UFCFs (FY2026E–FY2030E)", style="label")
    set_cell(ws_dcf, 61, 2, "=SUM(C54:G54)", fmt=FMT_CURR, style="formula")
    set_cell(ws_dcf, 61, 3, "=SUM(C54:G54)", fmt=FMT_CURR, style="formula")
    ws_dcf.merge_cells("D61:H61")
    set_cell(ws_dcf, 61, 4, "5-year explicit discounted cash flows", style="note")

    # Row 62: PV of Terminal Value
    set_cell(ws_dcf, 62, 1, "PV of Terminal Value", style="label", bold=True)
    set_cell(ws_dcf, 62, 2, "=B59/((1+$B$38)^B60)", fmt=FMT_CURR, style="formula", bold=True)
    set_cell(ws_dcf, 62, 3, "=C59/((1+$B$38)^C60)", fmt=FMT_CURR, style="formula", bold=True)
    ws_dcf.merge_cells("D62:H62")
    set_cell(ws_dcf, 62, 4, "Discounted at WACC (named range PV_TerminalValue)", style="note")
    add_named_range(wb, "PV_TerminalValue", "DCF", "B62")

    # Row 63: Implied Enterprise Value
    set_cell(ws_dcf, 63, 1, "Implied Enterprise Value (EV)", style="label", bold=True, fill=FILL_LBLUE)
    set_cell(ws_dcf, 63, 2, "=B61+B62", fmt=FMT_CURR, style="formula", bold=True, fill=FILL_LBLUE, border=BDR_SUB)
    set_cell(ws_dcf, 63, 3, "=C61+C62", fmt=FMT_CURR, style="formula", bold=True, fill=FILL_LBLUE, border=BDR_SUB)
    ws_dcf.merge_cells("D63:H63")
    set_cell(ws_dcf, 63, 4, "PV(UFCFs) + PV(Terminal Value) (named range EnterpriseValue)", style="note")
    add_named_range(wb, "EnterpriseValue", "DCF", "B63")

    # Row 64: Terminal Value % of Enterprise Value (Diagnostic Disclosure — NEVER artificially tuned!)
    set_cell(ws_dcf, 64, 1, "  PV of Terminal Value (% of Implied EV)", style="note")
    set_cell(ws_dcf, 64, 2, "=B62/B63", fmt=FMT_PCT, style="formula")
    set_cell(ws_dcf, 64, 3, "=C62/C63", fmt=FMT_PCT, style="formula")
    ws_dcf.merge_cells("D64:H64")
    set_cell(ws_dcf, 64, 4, "Reflects 5-year explicit horizon on perpetual wide-moat benchmark compounder; cross-checked via Exit Multiple & Comps", style="note")

    # Row 65: Implied Exit Multiple / Implied Terminal g Cross-Check
    set_cell(ws_dcf, 65, 1, "  Implied Exit EV/EBITDA (Col B) / Implied Terminal g (Col C)", style="note")
    set_cell(ws_dcf, 65, 2, "=B59/G51", fmt=FMT_MULT, style="formula")
    set_cell(ws_dcf, 65, 3, "=(C59*$B$38-G50)/(C59+G50)", fmt=FMT_PCT2, style="formula")
    ws_dcf.merge_cells("D65:H65")
    set_cell(ws_dcf, 65, 4, "Perp TV implies conservative ~13x exit EBITDA vs 20.8x peer median due to 4.94% 10Y UST (9.13% WACC)", style="note")

    # Equity Bridge Lines (Rows 66-74)
    for r, lbl, expr, note in [
        (66, "Less: Total Gross Debt (Sept 30, 2026)", "=-$B$17", "Includes $2,448M ST + $10,614M LT debt (Nov 18 $2B notes cash-neutral)"),
        (67, "Less: Preferred Stock", "=-$B$18", "$0 preferred stock"),
        (68, "Less: Non-Controlling Interest (CME 27% Indices FV + Other)", "=-$B$21", "Q3 2026 10-Q BS: $5,348M Redeemable NCI (marked to FV) + $120M Nonredeemable"),
        (69, "Plus: Cash & Cash Equivalents (Sept 30, 2026)", "=$B$19", "Q3 2026 10-Q BS ($2,441M)"),
        (70, "Plus: Equity Investments in Unconsolidated Subsidiaries", "=$B$20", "Q3 2026 10-Q BS ($624M)"),
    ]:
        set_cell(ws_dcf, r, 1, lbl, style="label")
        set_cell(ws_dcf, r, 2, expr, fmt=FMT_CURR, style="formula")
        set_cell(ws_dcf, r, 3, expr, fmt=FMT_CURR, style="formula")
        ws_dcf.merge_cells(start_row=r, start_column=4, end_row=r, end_column=8)
        set_cell(ws_dcf, r, 4, note, style="note")

    # Row 71: Implied Equity Value (SPGI Common)
    set_cell(ws_dcf, 71, 1, "Implied Equity Value Attributable to SPGI Common", style="label", bold=True, fill=FILL_LBLUE)
    set_cell(ws_dcf, 71, 2, "=SUM(B63,B66:B70)", fmt=FMT_CURR, style="formula", bold=True, fill=FILL_LBLUE, border=BDR_SUB)
    set_cell(ws_dcf, 71, 3, "=SUM(C63,C66:C70)", fmt=FMT_CURR, style="formula", bold=True, fill=FILL_LBLUE, border=BDR_SUB)

    # Row 72: Fully Diluted Shares (TSM)
    set_cell(ws_dcf, 72, 1, "Fully Diluted Shares Outstanding (M, TSM)", style="label")
    set_cell(ws_dcf, 72, 2, "=$B$15", fmt=FMT_NUM2, style="formula")
    set_cell(ws_dcf, 72, 3, "=$B$15", fmt=FMT_NUM2, style="formula")

    # Row 73: Implied Share Price ($)
    set_cell(ws_dcf, 73, 1, "IMPLIED SHARE PRICE ($ / SHARE)", style="label", bold=True, fill=FILL_MBLUE)
    set_cell(ws_dcf, 73, 2, "=B71/B72", fmt=FMT_CURR_DEC, style="formula", bold=True, fill=FILL_MBLUE, border=BDR_TOT)
    set_cell(ws_dcf, 73, 3, "=C71/C72", fmt=FMT_CURR_DEC, style="formula", bold=True, fill=FILL_MBLUE, border=BDR_TOT)

    # Row 74: Implied Upside / (Downside) vs Current Price ($461.24)
    set_cell(ws_dcf, 74, 1, "Implied Upside / (Downside) vs. Current ($461.24)", style="label", bold=True)
    set_cell(ws_dcf, 74, 2, "=(B73/$B$8)-1", fmt=FMT_PCT, style="formula", bold=True)
    set_cell(ws_dcf, 74, 3, "=(C73/$B$8)-1", fmt=FMT_PCT, style="formula", bold=True)

    # Row 75: Blended 50/50 DCF Implied Share Price
    set_cell(ws_dcf, 75, 1, "Blended DCF Implied Share Price (50% Perp / 50% Exit)", style="label", bold=True, fill=FILL_LBLUE)
    set_cell(ws_dcf, 75, 2, "=AVERAGE(B73,C73)", fmt=FMT_CURR_DEC, style="formula", bold=True, fill=FILL_LBLUE, border=BDR_SUB)
    set_cell(ws_dcf, 75, 3, "=(B75/$B$8)-1", fmt=FMT_PCT, style="formula", bold=True, fill=FILL_LBLUE, border=BDR_SUB)

    # Row 76: Implied Valuation Multiples at DCF EV
    set_cell(ws_dcf, 76, 1, "  Implied FY2027E EV / EBITDA at DCF Value", style="note")
    set_cell(ws_dcf, 76, 2, "=B63/D51", fmt=FMT_MULT, style="formula")
    set_cell(ws_dcf, 76, 3, "=C63/D51", fmt=FMT_MULT, style="formula")
    ws_dcf.merge_cells("D76:H76")
    set_cell(ws_dcf, 76, 4, "Cross-check vs peer median 20.8x LTM / ~19.8x NTM EV/EBITDA", style="note")

    # Section 5: Live-Formula 5x5 Sensitivity Tables (NO Excel What-If Data Tables!)
    # Table 1: WACC (+/- 50 bps) x Terminal Growth (+/- 25 bps) — Starts Row 78
    style_section(ws_dcf, 78, 8, "5. LIVE-FORMULA 5x5 DCF SENSITIVITY ANALYSIS — WACC vs. TERMINAL GROWTH RATE (PERPETUITY METHOD)")
    # Header row = 80; Col B = WACC axis, Cols C..G = Terminal Growth axis
    set_cell(ws_dcf, 80, 2, "WACC \\ Terminal g", style="label", bold=True, fill=FILL_LBLUE, align="center", border=BDR_HDR)
    tg_offsets = [-0.0050, -0.0025, 0.0, 0.0025, 0.0050]
    for j, off in enumerate(tg_offsets):
        col = 3 + j
        expr = f"=$B$58+{off:+.4f}" if off != 0 else "=$B$58"
        set_cell(ws_dcf, 80, col, expr, fmt=FMT_PCT2, style="formula", bold=True, fill=FILL_LBLUE, align="center", border=BDR_HDR)

    wacc_offsets = [-0.0100, -0.0050, 0.0, 0.0050, 0.0100]
    for i, woff in enumerate(wacc_offsets):
        r = 81 + i
        w_expr = f"=$B$38+{woff:+.4f}" if woff != 0 else "=$B$38"
        set_cell(ws_dcf, r, 2, w_expr, fmt=FMT_PCT2, style="formula", bold=True, fill=FILL_LBLUE, align="center", border=BDR_DATA)
        for j in range(5):
            col = 3 + j
            cl = get_column_letter(col)
            is_center = (i == 2 and j == 2)
            # Horizon-independent live SUMPRODUCT DCF formula!
            # EV(w,g) = SUMPRODUCT($C$50:$G$50, 1/((1+w)^$C$52:$G$52)) + ($G$50*(1+g)/(w-g))/((1+w)^$G$52)
            # Equity = EV - $B$17 - $B$18 - $B$21 + $B$19 + $B$20
            # Price = Equity / $B$15
            f = (
                f'=IF($B{r}<={cl}$80,"NM",'
                f'(SUMPRODUCT($C$50:$G$50,1/((1+$B{r})^$C$52:$G$52))'
                f'+($G$50*(1+{cl}$80)/($B{r}-{cl}$80))/((1+$B{r})^$G$52)'
                f'-$B$17-$B$18-$B$21+$B$19+$B$20)/$B$15)'
            )
            set_cell(ws_dcf, r, col, f, fmt=FMT_CURR_DEC, style="formula", bold=is_center,
                     fill=FILL_MBLUE if is_center else FILL_WHITE, border=BDR_DATA)

    # Sensitivity Tie-out Check Row 86
    set_cell(ws_dcf, 86, 1, "Sensitivity Center Cell Tie-Out Check (E83 - B73; Must = $0.00):", style="note")
    set_cell(ws_dcf, 86, 2, "=E83-B73", fmt=FMT_CURR_DEC, style="formula", bold=True)

    # Table 2: WACC (+/- 50 bps) x Exit EV/EBITDA Multiple (+/- 1.5x) — Starts Row 88
    style_section(ws_dcf, 88, 8, "6. LIVE-FORMULA 5x5 DCF SENSITIVITY ANALYSIS — WACC vs. EXIT EV/EBITDA MULTIPLE")
    set_cell(ws_dcf, 90, 2, "WACC \\ Exit Mult", style="label", bold=True, fill=FILL_LBLUE, align="center", border=BDR_HDR)
    mult_offsets = [-3.0, -1.5, 0.0, 1.5, 3.0]
    for j, off in enumerate(mult_offsets):
        col = 3 + j
        expr = f"=$C$58+{off:+.1f}" if off != 0 else "=$C$58"
        set_cell(ws_dcf, 90, col, expr, fmt=FMT_MULT, style="formula", bold=True, fill=FILL_LBLUE, align="center", border=BDR_HDR)

    for i, woff in enumerate(wacc_offsets):
        r = 91 + i
        w_expr = f"=$B$38+{woff:+.4f}" if woff != 0 else "=$B$38"
        set_cell(ws_dcf, r, 2, w_expr, fmt=FMT_PCT2, style="formula", bold=True, fill=FILL_LBLUE, align="center", border=BDR_DATA)
        for j in range(5):
            col = 3 + j
            cl = get_column_letter(col)
            is_center = (i == 2 and j == 2)
            # Exit Multiple TV discounted strictly at end of year N ($G$52 + 0.5 = 5.0)!
            f = (
                f'=(SUMPRODUCT($C$50:$G$50,1/((1+$B{r})^$C$52:$G$52))'
                f'+($G$51*{cl}$90)/((1+$B{r})^($G$52+0.5))'
                f'-$B$17-$B$18-$B$21+$B$19+$B$20)/$B$15'
            )
            set_cell(ws_dcf, r, col, f, fmt=FMT_CURR_DEC, style="formula", bold=is_center,
                     fill=FILL_MBLUE if is_center else FILL_WHITE, border=BDR_DATA)

    set_cell(ws_dcf, 96, 1, "Exit Sensitivity Center Cell Tie-Out Check (E93 - C73; Must = $0.00):", style="note")
    set_cell(ws_dcf, 96, 2, "=E93-C73", fmt=FMT_CURR_DEC, style="formula", bold=True)

    # =========================================================================
    # TAB 9: COMPS & SOTP (8 Institutional Peers + SOTP + 5x5 Operating Grid)
    # =========================================================================
    style_banner(
        ws_comps, 14,
        "S&P GLOBAL INC. (NYSE: SPGI) — COMPARABLE COMPANY ANALYSIS, SOTP & OPERATING SENSITIVITY",
        "Market Data as of November 27, 2026 Close (Yahoo Finance & Primary SEC Filings) | USD Millions except per-share & multiples"
    )

    style_section(ws_comps, 4, 14, "1. PUBLIC COMPARABLE COMPANIES — FINANCIAL INFORMATION, RATINGS, INDICES & EXCHANGE PEERS")
    comp_hdrs = [
        "Company", "Ticker", "Share\nPrice ($)", "Market\nCap ($M)", "Enterprise\nValue ($M)",
        "LTM\nRev ($M)", "NTM\nRev ($M)", "LTM\nEBITDA ($M)", "EBITDA\nMargin %",
        "LTM\nEV/Rev", "NTM\nEV/Rev", "LTM\nEV/EBITDA", "NTM\nEV/EBITDA", "Fwd\nP/E (x)"
    ]
    style_col_headers(ws_comps, 5, comp_hdrs)

    # Verified peer data from Yahoo Finance as of 2026-11-27 close (peers_detailed.json)
    # NTM EBITDA estimated cleanly using LTM EBITDA Margin * NTM Rev (for live NTM EV/EBITDA formula)
    peers_rows = [
        ("Moody's Corporation",          "MCO",  487.94,  84133,  90274,  8176,  8770, 4049, 18.60),
        ("MSCI Inc.",                    "MSCI", 637.41,  45575,  52208,  3432,  3850, 2018, 22.43),
        ("FactSet Research Systems",     "FDS",  323.12,  11392,  12669,  2476,  2780,  900, 21.74),
        ("Verisk Analytics, Inc.",       "VRSK", 203.76,  26140,  30215,  3177,  3440, 1537,  8.71),
        ("Intercontinental Exchange",    "ICE",  178.49,  99751, 122882, 10912, 11740, 7002,  8.94),
        ("Nasdaq, Inc.",                 "NDAQ", 109.14,  60569,  69486,  5780,  6460, 3487,  4.75),
        ("CME Group Inc.",               "CME",  313.10, 112069, 113593,  6956,  7470, 4941, 13.25),
        ("Thomson Reuters Corp.",        "TRI",  111.72,  48426,  51045,  8014,  8410, 2355,  4.70),
    ]
    for idx, (name, tkr, px, mcap, ev, ltm_r, ntm_r, ltm_eb, fwd_eps) in enumerate(peers_rows):
        r = 6 + idx
        set_cell(ws_comps, r, 1, name, style="label")
        set_cell(ws_comps, r, 2, tkr, style="label", align="center")
        set_cell(ws_comps, r, 3, px, fmt=FMT_CURR_DEC, style="input", comment="Yahoo Finance close 2026-11-27")
        set_cell(ws_comps, r, 4, mcap, fmt=FMT_CURR, style="input", comment="Yahoo Finance 2026-11-27")
        set_cell(ws_comps, r, 5, ev, fmt=FMT_CURR, style="input", comment="Yahoo Finance 2026-11-27")
        set_cell(ws_comps, r, 6, ltm_r, fmt=FMT_CURR, style="input", comment="Yahoo Finance LTM Revenue 2026-11-27")
        set_cell(ws_comps, r, 7, ntm_r, fmt=FMT_CURR, style="input", comment="Yahoo Finance Consensus NTM Revenue 2026-11-27")
        set_cell(ws_comps, r, 8, ltm_eb, fmt=FMT_CURR, style="input", comment="Yahoo Finance LTM EBITDA 2026-11-27")
        set_cell(ws_comps, r, 9, f"=H{r}/F{r}", fmt=FMT_PCT, style="formula")
        set_cell(ws_comps, r, 10, f"=E{r}/F{r}", fmt=FMT_MULT, style="formula")
        set_cell(ws_comps, r, 11, f"=E{r}/G{r}", fmt=FMT_MULT, style="formula")
        set_cell(ws_comps, r, 12, f"=E{r}/H{r}", fmt=FMT_MULT, style="formula")
        # NTM EV/EBITDA = EV / (NTM Rev * LTM EBITDA Margin)
        set_cell(ws_comps, r, 13, f"=E{r}/(G{r}*I{r})", fmt=FMT_MULT, style="formula")
        set_cell(ws_comps, r, 14, f"=C{r}/{fwd_eps:.2f}", fmt=FMT_MULT, style="formula", comment=f"Forward EPS ${fwd_eps:.2f} (Yahoo Finance 2026-11-27)")

    # Statistical Benchmarking Rows (Rows 14-19): Max, 75th, Median, Mean, 25th, Min
    stat_specs = [
        (14, "Maximum",         "MAX"),
        (15, "75th Percentile", "PERCENTILE", 0.75),
        (16, "Peer Median",     "MEDIAN"),
        (17, "Peer Mean",       "AVERAGE"),
        (18, "25th Percentile", "PERCENTILE", 0.25),
        (19, "Minimum",         "MIN"),
    ]
    for spec in stat_specs:
        r, lbl, fn = spec[0], spec[1], spec[2]
        is_med = (r == 16)
        fill = FILL_MBLUE if is_med else FILL_GREY
        set_cell(ws_comps, r, 1, lbl, style="label", bold=is_med, fill=fill)
        set_cell(ws_comps, r, 2, "", style="label", fill=fill)
        for col in range(3, 15):
            cl = get_column_letter(col)
            if col in (3, 4, 5, 6, 7, 8):
                set_cell(ws_comps, r, col, "", style="label", fill=fill)
                continue
            fmt = FMT_PCT if col == 9 else FMT_MULT
            if len(spec) == 4:
                expr = f"={fn}({cl}6:{cl}13,{spec[3]})"
            else:
                expr = f"={fn}({cl}6:{cl}13)"
            set_cell(ws_comps, r, col, expr, fmt=fmt, style="formula", bold=is_med, fill=fill, border=BDR_SUB if is_med else None)

    # Row 20: Subject Company SPGI (Continuing Operations Basis — Live Links!)
    set_cell(ws_comps, 20, 1, "S&P Global Inc. (Continuing Ops — Subject)", style="label", bold=True, fill=FILL_LBLUE)
    set_cell(ws_comps, 20, 2, "SPGI", style="label", bold=True, fill=FILL_LBLUE, align="center")
    set_cell(ws_comps, 20, 3, "=DCF!B8", fmt=FMT_CURR_DEC, style="link", bold=True, fill=FILL_LBLUE)
    set_cell(ws_comps, 20, 4, "=DCF!B16", fmt=FMT_CURR, style="link", bold=True, fill=FILL_LBLUE)
    set_cell(ws_comps, 20, 5, "=DCF!B22", fmt=FMT_CURR, style="link", bold=True, fill=FILL_LBLUE)
    set_cell(ws_comps, 20, 6, "='Income Statement'!E6", fmt=FMT_CURR, style="link", bold=True, fill=FILL_LBLUE)
    set_cell(ws_comps, 20, 7, "='Income Statement'!G6", fmt=FMT_CURR, style="link", bold=True, fill=FILL_LBLUE)  # FY27E = NTM proxy
    set_cell(ws_comps, 20, 8, "='Income Statement'!E19", fmt=FMT_CURR, style="link", bold=True, fill=FILL_LBLUE)
    set_cell(ws_comps, 20, 9, "=H20/F20", fmt=FMT_PCT, style="formula", bold=True, fill=FILL_LBLUE)
    set_cell(ws_comps, 20, 10, "=E20/F20", fmt=FMT_MULT, style="formula", bold=True, fill=FILL_LBLUE)
    set_cell(ws_comps, 20, 11, "=E20/G20", fmt=FMT_MULT, style="formula", bold=True, fill=FILL_LBLUE)
    set_cell(ws_comps, 20, 12, "=E20/H20", fmt=FMT_MULT, style="formula", bold=True, fill=FILL_LBLUE)
    set_cell(ws_comps, 20, 13, "=E20/'Income Statement'!G19", fmt=FMT_MULT, style="formula", bold=True, fill=FILL_LBLUE)
    set_cell(ws_comps, 20, 14, "=C20/'Income Statement'!G40", fmt=FMT_MULT, style="formula", bold=True, fill=FILL_LBLUE)

    # Section 2: Implied Valuation from Trading Multiples (Rows 22-27)
    style_section(ws_comps, 22, 14, "2. IMPLIED SPGI VALUATION FROM PEER MULTIPLES (NTM / FY2027E BASIS)")
    style_col_headers(ws_comps, 23, ["Valuation Metric", "SPGI FY27E Metric", "25th Pct Mult", "Median Mult", "75th Pct Mult", "Implied Low ($)", "Implied Mid ($)", "Implied High ($)", "Notes", "", "", "", "", ""])

    # Row 24: NTM EV/EBITDA Valuation
    set_cell(ws_comps, 24, 1, "NTM (FY27E) EV / EBITDA", style="label", bold=True)
    set_cell(ws_comps, 24, 2, "='Income Statement'!G19", fmt=FMT_CURR, style="link")
    set_cell(ws_comps, 24, 3, "=M18", fmt=FMT_MULT, style="formula")
    set_cell(ws_comps, 24, 4, "=M16", fmt=FMT_MULT, style="formula", bold=True)
    set_cell(ws_comps, 24, 5, "=M15", fmt=FMT_MULT, style="formula")
    set_cell(ws_comps, 24, 6, "=(B24*C24-DCF!$B$17-DCF!$B$18-DCF!$B$21+DCF!$B$19+DCF!$B$20)/DCF!$B$15", fmt=FMT_CURR_DEC, style="formula")
    set_cell(ws_comps, 24, 7, "=(B24*D24-DCF!$B$17-DCF!$B$18-DCF!$B$21+DCF!$B$19+DCF!$B$20)/DCF!$B$15", fmt=FMT_CURR_DEC, style="formula", bold=True, fill=FILL_MBLUE)
    set_cell(ws_comps, 24, 8, "=(B24*E24-DCF!$B$17-DCF!$B$18-DCF!$B$21+DCF!$B$19+DCF!$B$20)/DCF!$B$15", fmt=FMT_CURR_DEC, style="formula")
    ws_comps.merge_cells("I24:N24")
    set_cell(ws_comps, 24, 9, "Full EV-to-Equity bridge (incl. CME 27% Indices NCI $5,468M deduction)", style="note")

    # Row 25: Forward Adjusted P/E Valuation
    set_cell(ws_comps, 25, 1, "Forward (FY27E) Adjusted P/E", style="label", bold=True)
    set_cell(ws_comps, 25, 2, "='Income Statement'!G40", fmt=FMT_CURR_DEC, style="link")
    set_cell(ws_comps, 25, 3, "=N18", fmt=FMT_MULT, style="formula")
    set_cell(ws_comps, 25, 4, "=N16", fmt=FMT_MULT, style="formula", bold=True)
    set_cell(ws_comps, 25, 5, "=N15", fmt=FMT_MULT, style="formula")
    set_cell(ws_comps, 25, 6, "=B25*C25", fmt=FMT_CURR_DEC, style="formula")
    set_cell(ws_comps, 25, 7, "=B25*D25", fmt=FMT_CURR_DEC, style="formula", bold=True, fill=FILL_MBLUE)
    set_cell(ws_comps, 25, 8, "=B25*E25", fmt=FMT_CURR_DEC, style="formula")
    ws_comps.merge_cells("I25:N25")
    set_cell(ws_comps, 25, 9, "Applied to FY27E Non-GAAP Adjusted Diluted EPS (comparable to peer forward EPS)", style="note")

    # Row 26: NTM EV/Revenue Valuation (Cross-Check)
    set_cell(ws_comps, 26, 1, "NTM (FY27E) EV / Revenue (Cross-Check)", style="label")
    set_cell(ws_comps, 26, 2, "='Income Statement'!G6", fmt=FMT_CURR, style="link")
    set_cell(ws_comps, 26, 3, "=K18", fmt=FMT_MULT, style="formula")
    set_cell(ws_comps, 26, 4, "=K16", fmt=FMT_MULT, style="formula")
    set_cell(ws_comps, 26, 5, "=K15", fmt=FMT_MULT, style="formula")
    set_cell(ws_comps, 26, 6, "=(B26*C26-DCF!$B$17-DCF!$B$18-DCF!$B$21+DCF!$B$19+DCF!$B$20)/DCF!$B$15", fmt=FMT_CURR_DEC, style="formula")
    set_cell(ws_comps, 26, 7, "=(B26*D26-DCF!$B$17-DCF!$B$18-DCF!$B$21+DCF!$B$19+DCF!$B$20)/DCF!$B$15", fmt=FMT_CURR_DEC, style="formula")
    set_cell(ws_comps, 26, 8, "=(B26*E26-DCF!$B$17-DCF!$B$18-DCF!$B$21+DCF!$B$19+DCF!$B$20)/DCF!$B$15", fmt=FMT_CURR_DEC, style="formula")
    ws_comps.merge_cells("I26:N26")
    set_cell(ws_comps, 26, 9, "Supplemental top-line cross-check (less precise across differing margin profiles)", style="note")

    # Section 3: Sum-of-the-Parts (SOTP) Valuation (Post-Mobility Spin & CapIQ Strategic Review Lens) (Rows 29-43)
    style_section(ws_comps, 29, 14, "3. SUM-OF-THE-PARTS (SOTP) VALUATION — FY2027E SEGMENT EBITDA & EXPLICIT 27% CME INDICES NCI DEDUCTION")
    style_col_headers(ws_comps, 30, ["Division / Segment", "FY27E Rev ($M)", "Est Adj EBITDA\nMargin %", "FY27E Adj\nEBITDA ($M)", "Low\nMult", "Base\nMult", "High\nMult", "Implied EV\nBase ($M)", "Primary Peer Benchmark", "", "", "", "", ""])

    sotp_segs = [
        (31, "S&P Global Ratings",                  "='Revenue Model'!H8",  0.670, 19.5, 21.0, 22.5, "Moody's (MCO 22.3x LTM / ~20.8x NTM); duopoly credit moat"),
        (32, "S&P Dow Jones Indices (100% Consol.)", "='Revenue Model'!H13", 0.720, 22.0, 23.5, 25.5, "MSCI (25.9x LTM / ~23.0x NTM); CME 27% deducted below"),
        (33, "S&P Global Energy (Platts & CERA)",   "='Revenue Model'!H16", 0.485, 17.5, 19.0, 20.5, "Verisk (19.7x) / ICE Data; Platts benchmark pricing power"),
        (34, "S&P Global Market Intelligence",      "='Revenue Model'!H19", 0.370, 13.5, 15.0, 16.5, "FactSet (14.1x) & TRI (21.7x); discount for CapIQ strategic review / AI risk"),
        (35, "Corporate Unallocated (Capitalized)",  0,                     1.000, 17.0, 18.0, 19.0, "Capitalized ~$165M unallocated corporate overhead"),
    ]
    for r, name, rev_f, mgn, m_lo, m_ba, m_hi, bench in sotp_segs:
        set_cell(ws_comps, r, 1, name, style="label")
        if r == 35:
            set_cell(ws_comps, r, 2, 0, fmt=FMT_CURR, style="input")
            set_cell(ws_comps, r, 3, 0, fmt=FMT_PCT, style="input")
            set_cell(ws_comps, r, 4, -165, fmt=FMT_CURR, style="input", comment="FY2026E guidance $160-$170M Adjusted Corporate Unallocated")
        else:
            set_cell(ws_comps, r, 2, rev_f, fmt=FMT_CURR, style="link")
            set_cell(ws_comps, r, 3, mgn, fmt=FMT_PCT, style="input", comment="Recast FY25/9M26 segment margin + operating leverage [ASSUMPTION]")
            set_cell(ws_comps, r, 4, f"=B{r}*C{r}", fmt=FMT_CURR, style="formula")
        set_cell(ws_comps, r, 5, m_lo, fmt=FMT_MULT, style="input", comment="[ASSUMPTION]")
        set_cell(ws_comps, r, 6, m_ba, fmt=FMT_MULT, style="input", comment="[ASSUMPTION]")
        set_cell(ws_comps, r, 7, m_hi, fmt=FMT_MULT, style="input", comment="[ASSUMPTION]")
        set_cell(ws_comps, r, 8, f"=D{r}*F{r}", fmt=FMT_CURR, style="formula", bold=True)
        ws_comps.merge_cells(start_row=r, start_column=9, end_row=r, end_column=14)
        set_cell(ws_comps, r, 9, bench, style="note")

    # Row 36: Consolidated SOTP Enterprise Value
    set_cell(ws_comps, 36, 1, "Consolidated SOTP Enterprise Value (100% Basis)", style="label", bold=True, fill=FILL_LBLUE)
    set_cell(ws_comps, 36, 2, "=SUM(B31:B34)+'Revenue Model'!H23", fmt=FMT_CURR, style="formula", bold=True, fill=FILL_LBLUE)
    set_cell(ws_comps, 36, 4, "=SUM(D31:D35)", fmt=FMT_CURR, style="formula", bold=True, fill=FILL_LBLUE)
    set_cell(ws_comps, 36, 5, "=SUMPRODUCT(D31:D35,E31:E35)", fmt=FMT_CURR, style="formula", bold=True, fill=FILL_LBLUE)
    set_cell(ws_comps, 36, 6, "=SUM(H31:H35)", fmt=FMT_CURR, style="formula", bold=True, fill=FILL_LBLUE)
    set_cell(ws_comps, 36, 7, "=SUMPRODUCT(D31:D35,G31:G35)", fmt=FMT_CURR, style="formula", bold=True, fill=FILL_LBLUE)
    set_cell(ws_comps, 36, 8, "=F36", fmt=FMT_CURR, style="formula", bold=True, fill=FILL_LBLUE, border=BDR_SUB)

    # Row 37: Less Net Debt & Plus Equity Investments
    set_cell(ws_comps, 37, 1, "Less: Gross Debt + Cash + Equity Investments (Net Bridge)", style="label")
    for col in (5, 6, 7, 8):
        set_cell(ws_comps, 37, col, "=-DCF!$B$17+DCF!$B$19+DCF!$B$20", fmt=FMT_CURR, style="link")
    ws_comps.merge_cells("I37:N37")
    set_cell(ws_comps, 37, 9, "-$13,062M Gross Debt + $2,441M Cash + $624M Equity Investments = -$9,997M", style="note")

    # Row 38: Less Market-Implied 27% CME Indices NCI (27% of Indices SOTP EV + $120M Nonredeemable NCI!)
    set_cell(ws_comps, 38, 1, "Less: SOTP-Implied 27% CME Indices NCI + Nonredeemable NCI", style="label", bold=True)
    set_cell(ws_comps, 38, 5, "=-(D32*E32*0.27+'Balance Sheet'!D45)", fmt=FMT_CURR, style="formula")
    set_cell(ws_comps, 38, 6, "=-(H32*0.27+'Balance Sheet'!D45)", fmt=FMT_CURR, style="formula", bold=True)
    set_cell(ws_comps, 38, 7, "=-(D32*G32*0.27+'Balance Sheet'!D45)", fmt=FMT_CURR, style="formula")
    set_cell(ws_comps, 38, 8, "=F38", fmt=FMT_CURR, style="formula", bold=True)
    ws_comps.merge_cells("I38:N38")
    set_cell(ws_comps, 38, 9, "Consistent SOTP deduction: 27% of Indices SOTP EV (~$11.3B vs $5.35B BS FV carrying mark) prevents double-counting!", style="note")

    # Row 39: SOTP Implied SPGI Common Equity Value
    set_cell(ws_comps, 39, 1, "SOTP Implied SPGI Common Equity Value ($M)", style="label", bold=True, fill=FILL_LBLUE)
    for col in (5, 6, 7, 8):
        cl = get_column_letter(col)
        set_cell(ws_comps, 39, col, f"={cl}36+{cl}37+{cl}38", fmt=FMT_CURR, style="formula", bold=True, fill=FILL_LBLUE, border=BDR_SUB)

    # Row 40: SOTP Implied Share Price ($)
    set_cell(ws_comps, 40, 1, "SOTP IMPLIED SHARE PRICE ($ / SHARE)", style="label", bold=True, fill=FILL_MBLUE)
    for col in (5, 6, 7, 8):
        cl = get_column_letter(col)
        set_cell(ws_comps, 40, col, f"={cl}39/DCF!$B$15", fmt=FMT_CURR_DEC, style="formula", bold=True, fill=FILL_MBLUE, border=BDR_TOT)
    ws_comps.merge_cells("I40:N40")
    set_cell(ws_comps, 40, 9, "Captures pure-play multiples post-Mobility spin & potential Capital IQ separation optionality", style="note")

    # Section 4: 5x5 Operating Sensitivity Grid (Revenue CAGR Delta x Terminal EBIT Margin Delta -> Exit-Multiple Implied Price) (Rows 43-50)
    style_section(ws_comps, 43, 14, "4. 5x5 OPERATING SENSITIVITY — FY26E–30E REVENUE GROWTH DELTA vs. FY30E EBIT MARGIN DELTA (EXIT-MULTIPLE DCF $/SH)")
    set_cell(ws_comps, 44, 1, "Rev Growth Δ \\ EBIT Margin Δ", style="label", bold=True, fill=FILL_LBLUE, align="center", border=BDR_HDR)
    mgn_deltas = [-0.020, -0.010, 0.0, 0.010, 0.020]
    for j, md in enumerate(mgn_deltas):
        set_cell(ws_comps, 44, 2 + j, md, fmt="+0.0%;-0.0%;0.0%", style="input", bold=True, fill=FILL_LBLUE, align="center", border=BDR_HDR)

    rev_deltas = [-0.020, -0.010, 0.0, 0.010, 0.020]
    for i, rd in enumerate(rev_deltas):
        r = 45 + i
        set_cell(ws_comps, r, 1, rd, fmt="+0.0%;-0.0%;0.0%", style="input", bold=True, fill=FILL_LBLUE, align="center", border=BDR_DATA)
        for j in range(5):
            col = 2 + j
            cl = get_column_letter(col)
            is_c = (i == 2 and j == 2)
            # Dynamic impact on FY30E EBITDA & explicit UFCF:
            # Adjusted FY30E Rev = DCF!$G$42 * (1 + rd)^5; Adjusted FY30E EBITDA = AdjRev * (DCF!$G$44 + md) + DCF!$G$47
            # Explicit PV scales proportionally with (1+rd)^2.5 and margin delta
            f = (
                f'=(DCF!$C$61*((1+$A{r})^2.5)*(1+{cl}$44/DCF!$G$44)'
                f'+((DCF!$G$42*((1+$A{r})^5)*(DCF!$G$44+{cl}$44)+DCF!$G$47)*DCF!$C$58)/((1+DCF!$B$38)^DCF!$C$60)'
                f'-DCF!$B$17-DCF!$B$18-DCF!$B$21+DCF!$B$19+DCF!$B$20)/DCF!$B$15'
            )
            set_cell(ws_comps, r, col, f, fmt=FMT_CURR_DEC, style="formula", bold=is_c,
                     fill=FILL_MBLUE if is_c else FILL_WHITE, border=BDR_DATA)

    # =========================================================================
    # TAB 1: EXECUTIVE SUMMARY (Cover, Rating, Valuation Summary, Football Field, Master Audit)
    # =========================================================================
    style_banner(
        ws_exec, 9,
        "S&P GLOBAL INC. (NYSE: SPGI) — INITIATING COVERAGE FINANCIAL & VALUATION SUMMARY",
        "DRAFT — FOR INTERNAL ANALYST REVIEW ONLY (NOT INVESTMENT ADVICE) | Date: 2026-11-28 | Market Close: 2026-11-27 | Analyst: [ANALYST NAME — REVIEW REQUIRED]"
    )

    # Section 1: Market Snapshot & Recommendation Box (Rows 4-15)
    style_section(ws_exec, 4, 9, "1. INVESTMENT RECOMMENDATION & MARKET SNAPSHOT (AS OF NOVEMBER 27, 2026)")
    # Left table (Cols A-C): Recommendation & Valuation; Right table (Cols E-G): Market & Balance Sheet Profile
    # Note: Valuation Summary is built right below in Rows 17-25, so link Recommendation Target Price directly to Valuation Summary Blended Target (E24)!
    rec_rows = [
        (5,  "Investment Rating (Buy >= +15% / Hold / Sell <= -10%)", '=IF(B8>=0.15,"BUY",IF(B8<=-0.10,"SELL","HOLD"))', None, "formula", True),
        (6,  "Current Share Price (NYSE: SPGI, 2026-11-27)", "=DCF!B8", FMT_CURR_DEC, "link", False),
        (7,  "12-Month Blended Price Target ($ / share)", "=E24", FMT_CURR_DEC, "formula", True),
        (8,  "Implied 12-Month Upside / (Downside) (%)", "=(B7/B6)-1", FMT_PCT, "formula", True),
        (9,  "Dividend Yield (Annualized $3.88 / sh)", "=3.88/B6", FMT_PCT2, "formula", False),
        (10, "Implied Total Return (Price + Dividend)", "=B8+B9", FMT_PCT, "formula", True),
        (11, "Active Scenario Mode (Assumptions & Drivers)", "='Assumptions & Drivers'!C4", None, "link", False),
        (12, "Spot WACC (Gross-Cap, 4.94% 10Y UST)", "=DCF!B38", FMT_PCT2, "link", False),
        (13, "Perpetuity Terminal Growth (g) / Exit Multiple", "=DCF!B58", FMT_PCT2, "link", False),
    ]
    for r, lbl, expr, fmt, st, bld in rec_rows:
        fill = FILL_MBLUE if r in (5, 7, 8) else None
        set_cell(ws_exec, r, 1, lbl, style="label", bold=bld, fill=fill)
        set_cell(ws_exec, r, 2, expr, fmt=fmt, style=st, bold=bld, fill=fill, align="center" if r in (5, 11) else "right")

    mkt_rows = [
        (5,  "Diluted Shares Outstanding (M, TSM)", "=DCF!B15", FMT_NUM2, "link"),
        (6,  "Diluted Market Capitalization ($M)", "=DCF!B16", FMT_CURR, "link"),
        (7,  "Total Gross Debt (Sept 30, 2026, $M)", "=DCF!B17", FMT_CURR, "link"),
        (8,  "Cash & Equity Investments (Sept 30, 2026, $M)", "=DCF!B19+DCF!B20", FMT_CURR, "link"),
        (9,  "Total NCI — CME 27% Indices FV + Other ($M)", "=DCF!B21", FMT_CURR, "link"),
        (10, "Current Enterprise Value ($M)", "=DCF!B22", FMT_CURR, "link"),
        (11, "Current EV / FY27E Recurring EBITDA", "='Comps & SOTP'!M20", FMT_MULT, "link"),
        (12, "Current Price / FY27E Adjusted EPS (Fwd P/E)", "='Comps & SOTP'!N20", FMT_MULT, "link"),
        (13, "52-Week Price Range (USD)", "$361.03 – $522.47", None, "label"),
    ]
    for r, lbl, expr, fmt, st in mkt_rows:
        ws_exec.merge_cells(start_row=r, start_column=4, end_row=r, end_column=6)
        set_cell(ws_exec, r, 4, lbl, style="label", bold=(r in (6, 10)))
        set_cell(ws_exec, r, 7, expr, fmt=fmt, style=st, bold=(r in (6, 10)))

    # Section 2: Valuation Summary & Football Field Table (Rows 16-25)
    style_section(ws_exec, 16, 9, "2. VALUATION SUMMARY & FOOTBALL FIELD RECONCILIATION (BLENDED 12M PRICE TARGET)")
    style_col_headers(ws_exec, 17, ["Valuation Methodology", "Weight", "Low ($/sh)", "Base / Mid ($/sh)", "Weighted ($/sh)", "High ($/sh)", "Implied Upside", "Key Basis / Parameters", ""])

    val_methods = [
        # (row, label, weight, low_f, base_f, high_f, note)
        (18, "DCF — Perpetuity Growth (Primary Intrinsic)", 0.25, "=DCF!C85", "=DCF!B73", "=DCF!G81", "WACC 9.13%, g=3.00% (Low: +100bp WACC/-50bp g; High: -100bp WACC/+50bp g)"),
        (19, "DCF — Exit EV/EBITDA Multiple (Cross-Check)", 0.25, "=DCF!C95", "=DCF!C73", "=DCF!G91", "WACC 9.13%, 19.5x FY30E EBITDA (End-of-Year N=5.0 discounting)"),
        (20, "Trading Comps — NTM EV/EBITDA (8 Peers)",     0.20, "='Comps & SOTP'!F24", "='Comps & SOTP'!G24", "='Comps & SOTP'!H24", "Peer 25th / Median / 75th NTM EV/EBITDA on FY27E Recurring EBITDA"),
        (21, "Trading Comps — Forward Adjusted P/E",       0.15, "='Comps & SOTP'!F25", "='Comps & SOTP'!G25", "='Comps & SOTP'!H25", "Peer 25th / Median / 75th Forward P/E on FY27E Adjusted Diluted EPS"),
        (22, "Sum-of-the-Parts (SOTP, Pure-Play Post-Spin)", 0.15, "='Comps & SOTP'!E40", "='Comps & SOTP'!F40", "='Comps & SOTP'!G40", "FY27E Segment EBITDA multiples; full SOTP-consistent 27% CME Indices NCI deducted"),
    ]
    for r, lbl, wt, lo_f, ba_f, hi_f, note in val_methods:
        set_cell(ws_exec, r, 1, lbl, style="label")
        set_cell(ws_exec, r, 2, wt, fmt=FMT_PCT, style="input", comment="Blended institutional weighting [ASSUMPTION]")
        set_cell(ws_exec, r, 3, lo_f, fmt=FMT_CURR_DEC, style="link")
        set_cell(ws_exec, r, 4, ba_f, fmt=FMT_CURR_DEC, style="link", bold=True)
        set_cell(ws_exec, r, 5, f"=B{r}*D{r}", fmt=FMT_CURR_DEC, style="formula")
        set_cell(ws_exec, r, 6, hi_f, fmt=FMT_CURR_DEC, style="link")
        set_cell(ws_exec, r, 7, f"=(D{r}/$B$6)-1", fmt=FMT_PCT, style="formula")
        ws_exec.merge_cells(start_row=r, start_column=8, end_row=r, end_column=9)
        set_cell(ws_exec, r, 8, note, style="note")

    # Row 24: Blended 12-Month Target Price Row
    set_cell(ws_exec, 24, 1, "BLENDED 12-MONTH PRICE TARGET (WEIGHTED)", style="label", bold=True, fill=FILL_MBLUE)
    set_cell(ws_exec, 24, 2, "=SUM(B18:B22)", fmt=FMT_PCT, style="formula", bold=True, fill=FILL_MBLUE, border=BDR_TOT)
    set_cell(ws_exec, 24, 3, "=SUMPRODUCT(B18:B22,C18:C22)", fmt=FMT_CURR_DEC, style="formula", bold=True, fill=FILL_MBLUE, border=BDR_TOT)
    set_cell(ws_exec, 24, 4, "=SUM(E18:E22)", fmt=FMT_CURR_DEC, style="formula", bold=True, fill=FILL_MBLUE, border=BDR_TOT)
    set_cell(ws_exec, 24, 5, "=SUM(E18:E22)", fmt=FMT_CURR_DEC, style="formula", bold=True, fill=FILL_MBLUE, border=BDR_TOT)
    set_cell(ws_exec, 24, 6, "=SUMPRODUCT(B18:B22,F18:F22)", fmt=FMT_CURR_DEC, style="formula", bold=True, fill=FILL_MBLUE, border=BDR_TOT)
    set_cell(ws_exec, 24, 7, "=(E24/$B$6)-1", fmt=FMT_PCT, style="formula", bold=True, fill=FILL_MBLUE, border=BDR_TOT)
    ws_exec.merge_cells("H24:I24")
    set_cell(ws_exec, 24, 8, "50% Intrinsic DCF (25% Perp + 25% Exit) + 35% Trading Comps + 15% SOTP", style="note")

    # Section 3: Financial Summary Table (FY2023A–FY2030E) (Rows 27-40)
    style_section(ws_exec, 27, 9, "3. CONSOLIDATED FINANCIAL SUMMARY — CONTINUING OPERATIONS (EX-MOBILITY)")
    style_col_headers(ws_exec, 28, ["Metric ($M, except EPS)", "FY2023A", "FY2024A", "FY2025A", "FY2026E", "FY2027E", "FY2028E", "FY2029E", "FY2030E"])
    exec_is_cols = {2: "B", 3: "C", 4: "D", 5: "F", 6: "G", 7: "H", 8: "I", 9: "J"}
    exec_cf_cols = {2: "B", 3: "C", 4: "D", 5: "G", 6: "H", 7: "I", 8: "J", 9: "K"}
    exec_bs_cols = {3: "B", 4: "C", 5: "E", 6: "F", 7: "G", 8: "H", 9: "I"}

    summary_rows = [
        (29, "Revenue (Continuing Operations)", "IS", 6, FMT_CURR, True),
        (30, "  YoY Revenue Growth (%)", "IS", 7, FMT_PCT, False),
        (31, "Recurring GAAP EBIT (SBC Expensed)", "IS", 17, FMT_CURR, False),
        (32, "  Recurring GAAP EBIT Margin (%)", "IS", 18, FMT_PCT, False),
        (33, "Recurring GAAP EBITDA", "IS", 19, FMT_CURR, True),
        (34, "  Recurring GAAP EBITDA Margin (%)", "IS", 20, FMT_PCT, False),
        (35, "Non-GAAP Adjusted Operating Margin (%)", "IS", 37, FMT_PCT, False),
        (36, "Net Income Attributable to SPGI (GAAP)", "IS", 27, FMT_CURR, False),
        (37, "GAAP Diluted EPS ($)", "IS", 30, FMT_CURR_DEC, True),
        (38, "Non-GAAP Adjusted Diluted EPS ($)", "IS", 40, FMT_CURR_DEC, True),
        (39, "Free Cash Flow Attributable to SPGI ($M)", "CF", 37, FMT_CURR, True),
        (40, "Net Debt / Recurring EBITDA (x)", "BS", 54, FMT_MULT, False),
    ]
    for r, lbl, src_type, src_r, fmt, bld in summary_rows:
        set_cell(ws_exec, r, 1, lbl, style="label", bold=bld, fill=FILL_LBLUE if r in (29, 33, 38) else None)
        for col in range(2, 10):
            if src_type == "IS":
                cl = exec_is_cols[col]
                set_cell(ws_exec, r, col, f"='Income Statement'!{cl}{src_r}", fmt=fmt, style="link", bold=bld, fill=FILL_LBLUE if r in (29, 33, 38) else None)
            elif src_type == "CF":
                cl = exec_cf_cols[col]
                set_cell(ws_exec, r, col, f"='Cash Flow Statement'!{cl}{src_r}", fmt=fmt, style="link", bold=bld)
            elif src_type == "BS":
                if col == 2:
                    set_cell(ws_exec, r, col, "N/A", style="note", align="center")
                else:
                    cl = exec_bs_cols[col]
                    set_cell(ws_exec, r, col, f"='Balance Sheet'!{cl}{src_r}", fmt=fmt, style="link", bold=bld)

    # Section 4: Master Model Integrity Audit Checks (Rows 42-48)
    style_section(ws_exec, 42, 9, "4. MASTER MODEL INTEGRITY & AUDIT CHECKS")
    checks = [
        (43, "Balance Sheet Balance Check (Sum |Assets - L&E| across all periods)", "=ABS('Balance Sheet'!B48)+ABS('Balance Sheet'!C48)+ABS('Balance Sheet'!D48)+ABS('Balance Sheet'!E48)+ABS('Balance Sheet'!F48)+ABS('Balance Sheet'!G48)+ABS('Balance Sheet'!H48)+ABS('Balance Sheet'!I48)", FMT_CURR_DEC, '=IF(B43<0.01,"PASS","FAIL")'),
        (44, "Cash Flow Ending Cash vs. Balance Sheet Cash Tie-Out (FY26E–FY30E)", "=ABS('Balance Sheet'!E6-'Cash Flow Statement'!G34)+ABS('Balance Sheet'!F6-'Cash Flow Statement'!H34)+ABS('Balance Sheet'!I6-'Cash Flow Statement'!K34)", FMT_CURR_DEC, '=IF(B44<0.01,"PASS","FAIL")'),
        (45, "Gross-Cap WACC Weight Sum Check (E + D + P = 100.00%)", "=DCF!B37", FMT_PCT2, '=IF(ABS(B45-1)<0.0001,"PASS","FAIL")'),
        (46, "DCF Sensitivity Center-Cell Tie-Out Check (Perp & Exit)", "=ABS(DCF!B86)+ABS(DCF!B96)", FMT_CURR_DEC, '=IF(B46<0.01,"PASS","FAIL")'),
        (47, "Valuation Weights Sum Check (= 100.0%)", "=B24", FMT_PCT, '=IF(ABS(B47-1)<0.0001,"PASS","FAIL")'),
        (48, "MASTER AUDIT STATUS", '=IF(COUNTIF(C43:C47,"PASS")=5,"ALL CHECKS PASS","REVIEW ERRORS")', None, '=IF(COUNTIF(C43:C47,"PASS")=5,"PASS","FAIL")'),
    ]
    for r, lbl, val_f, fmt, stat_f in checks:
        is_m = (r == 48)
        set_cell(ws_exec, r, 1, lbl, style="label", bold=is_m, fill=FILL_MBLUE if is_m else FILL_GREY)
        set_cell(ws_exec, r, 2, val_f, fmt=fmt, style="formula", bold=is_m, fill=FILL_MBLUE if is_m else FILL_WHITE, align="center" if is_m else "right")
        set_cell(ws_exec, r, 3, stat_f, style="formula", bold=True, fill=FILL_MBLUE if is_m else FILL_LBLUE, align="center")

    # Apply column widths & freeze panes across all 9 sheets
    auto_fit_widths(ws_exec, {1: 48, 2: 14, 3: 14, 4: 15, 5: 14, 6: 14, 7: 14, 8: 26, 9: 24})
    auto_fit_widths(ws_assump, {1: 50, 2: 13, 3: 13, 4: 13, 5: 13, 6: 13, 7: 44})
    auto_fit_widths(ws_rev, {1: 48})
    auto_fit_widths(ws_is, {1: 52})
    auto_fit_widths(ws_bs, {1: 52})
    auto_fit_widths(ws_cf, {1: 50})
    auto_fit_widths(ws_sched, {1: 52})
    auto_fit_widths(ws_dcf, {1: 52, 2: 16, 3: 16, 4: 14, 5: 14, 6: 14, 7: 14, 8: 36})
    auto_fit_widths(ws_comps, {1: 42, 2: 12, 3: 12, 4: 13, 5: 14, 6: 13, 7: 13, 8: 13, 9: 12, 10: 11, 11: 11, 12: 12, 13: 12, 14: 12})

    for ws in wb.worksheets:
        ws.freeze_panes = "B5"
        ws.page_setup.orientation = ws.ORIENTATION_LANDSCAPE
        ws.page_setup.fitToWidth = 1
        ws.page_setup.fitToHeight = 0

    wb.save(OUTPUT_PATH)
    print(f"Saved SPGI 9-tab model to: {OUTPUT_PATH}")


if __name__ == "__main__":
    build_model()

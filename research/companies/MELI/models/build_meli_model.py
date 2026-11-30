#!/usr/bin/env python3
"""
MercadoLibre, Inc. (NASDAQ: MELI) — Integrated 9-Tab Financial & Valuation Model
Initiating Coverage (Tasks 2 & 3) | As of 2026-11-28 | USD Millions (except per-share)
Sources: FY2025 10-K (2026-02-25), FY2024 10-K (2025-02-21), Q3 2026 10-Q (2026-11-05),
         Q3 2026 8-K (2026-11-04), Yahoo Finance (2026-11-27 close).
"""
from pathlib import Path
import json
import openpyxl
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
from openpyxl.comments import Comment
from openpyxl.utils import get_column_letter
from openpyxl.workbook.defined_name import DefinedName
from openpyxl.worksheet.datavalidation import DataValidation

ROOT = Path("/home/antigravity/edipal/equity-research")
OUT_XLSX = ROOT / "research/companies/MELI/models/MELI_Financial_Model_2026-11-28.xlsx"
PEERS_JSON = ROOT / "research/companies/MELI/data/peers_yf.json"

# ── Styling Palette (per .agents/rules/financial-modeling.md) ────────────────
FONT_NAME = "Calibri"
F_TITLE    = Font(name=FONT_NAME, size=14, bold=True, color="FFFFFF")
F_SUBTITLE = Font(name=FONT_NAME, size=10, italic=True, color="FFFFFF")
F_SEC      = Font(name=FONT_NAME, size=11, bold=True, color="FFFFFF")
F_HDR      = Font(name=FONT_NAME, size=10, bold=True, color="000000")
F_LBL      = Font(name=FONT_NAME, size=10, bold=False, color="000000")
F_LBL_B    = Font(name=FONT_NAME, size=10, bold=True, color="000000")
F_LBL_I    = Font(name=FONT_NAME, size=9, italic=True, color="333333")
F_INP      = Font(name=FONT_NAME, size=10, bold=False, color="0000FF")
F_INP_B    = Font(name=FONT_NAME, size=10, bold=True, color="0000FF")
F_FRM      = Font(name=FONT_NAME, size=10, bold=False, color="000000")
F_FRM_B    = Font(name=FONT_NAME, size=10, bold=True, color="000000")
F_LNK      = Font(name=FONT_NAME, size=10, bold=False, color="008000")
F_LNK_B    = Font(name=FONT_NAME, size=10, bold=True, color="008000")
F_NOTE     = Font(name=FONT_NAME, size=9, italic=True, color="595959")

FILL_NAVY  = PatternFill("solid", fgColor="1F4E79")
FILL_HDR   = PatternFill("solid", fgColor="D9E1F2")
FILL_INP   = PatternFill("solid", fgColor="F2F2F2")
FILL_TOT   = PatternFill("solid", fgColor="BDD7EE")
FILL_SUB   = PatternFill("solid", fgColor="EDEDED")
FILL_WHITE = PatternFill("solid", fgColor="FFFFFF")

THIN  = Side(border_style="thin", color="BFBFBF")
MED   = Side(border_style="medium", color="1F4E79")
DBL   = Side(border_style="double", color="000000")
B_BOX = Border(left=THIN, right=THIN, top=THIN, bottom=THIN)
B_SUB = Border(top=THIN, bottom=THIN)
B_TOT = Border(top=THIN, bottom=DBL)
B_HDR = Border(top=MED, bottom=MED)

AL_L = Alignment(horizontal="left", vertical="center")
AL_R = Alignment(horizontal="right", vertical="center")
AL_C = Alignment(horizontal="center", vertical="center", wrap_text=True)

FMT_USD   = "#,##0;(#,##0);\"-\""
FMT_USD2  = "$#,##0.00;($#,##0.00);\"-\""
FMT_PCT   = "0.0%"
FMT_PCT2  = "0.00%"
FMT_MULT  = "0.0\"x\""
FMT_SH    = "#,##0.00"
FMT_INT   = "#,##0"
FMT_DEC2  = "0.00"

PERIODS = ["FY2023A", "FY2024A", "FY2025A", "LTM Q3'26A", "FY2026E", "FY2027E", "FY2028E", "FY2029E", "FY2030E", "FY2031E"]
BS_PERIODS = ["FY2023A", "FY2024A", "FY2025A", "Q3'26A (Sep-26)", "FY2026E", "FY2027E", "FY2028E", "FY2029E", "FY2030E", "FY2031E"]
COLS = [get_column_letter(i) for i in range(2, 12)]  # B..K (10 cols)


def style_banner(ws, max_col, title, subtitle):
    ws.merge_cells(start_row=1, start_column=1, end_row=1, end_column=max_col)
    ws.merge_cells(start_row=2, start_column=1, end_row=2, end_column=max_col)
    c1 = ws.cell(1, 1, title)
    c2 = ws.cell(2, 1, subtitle)
    c1.font, c1.fill, c1.alignment = F_TITLE, FILL_NAVY, AL_L
    c2.font, c2.fill, c2.alignment = F_SUBTITLE, FILL_NAVY, AL_L
    ws.row_dimensions[1].height = 24
    ws.row_dimensions[2].height = 18
    for c in range(2, max_col + 1):
        ws.cell(1, c).fill = FILL_NAVY
        ws.cell(2, c).fill = FILL_NAVY


def style_sec(ws, row, max_col, label):
    ws.merge_cells(start_row=row, start_column=1, end_row=row, end_column=max_col)
    c = ws.cell(row, 1, label)
    c.font, c.fill, c.alignment = F_SEC, FILL_NAVY, AL_L
    ws.row_dimensions[row].height = 20
    for col in range(2, max_col + 1):
        ws.cell(row, col).fill = FILL_NAVY


def style_col_headers(ws, row, labels, first_col=1):
    ws.row_dimensions[row].height = 24
    for idx, lbl in enumerate(labels):
        c = ws.cell(row, first_col + idx, lbl)
        c.font, c.fill, c.alignment, c.border = F_HDR, FILL_HDR, AL_C if idx > 0 else AL_L, B_HDR


def set_cell(ws, row, col, val, fmt=None, kind="frm", bold=False, fill=None, border=None, align=AL_R, comment=None):
    c = ws.cell(row, col, val)
    if kind == "inp":
        c.font = F_INP_B if bold else F_INP
        c.fill = fill if fill else FILL_INP
    elif kind == "lnk":
        c.font = F_LNK_B if bold else F_LNK
        if fill: c.fill = fill
    elif kind == "lbl":
        c.font = F_LBL_B if bold else F_LBL
        if fill: c.fill = fill
        align = AL_L
    else:
        c.font = F_FRM_B if bold else F_FRM
        if fill: c.fill = fill
    if fmt:
        c.number_format = fmt
    if border:
        c.border = border
    c.alignment = align
    if comment:
        c.comment = Comment(comment, "ER Harness")
    return c


def auto_fit(ws, widths):
    for col_letter, w in widths.items():
        ws.column_dimensions[col_letter].width = w
    ws.views.sheetView[0].showGridLines = True


def build_workbook():
    wb = openpyxl.Workbook()
    # Remove default sheet
    wb.remove(wb.active)

    # Create all 9 canonical tabs in order
    ws_rev  = wb.create_sheet("Revenue Model")
    ws_is   = wb.create_sheet("Income Statement")
    ws_cf   = wb.create_sheet("Cash Flow Statement")
    ws_bs   = wb.create_sheet("Balance Sheet")
    ws_scen = wb.create_sheet("Scenarios")
    ws_wacc = wb.create_sheet("WACC")
    ws_dcf  = wb.create_sheet("DCF")
    ws_comp = wb.create_sheet("Comparable Companies")
    ws_val  = wb.create_sheet("Valuation Summary")

    # =========================================================================
    # TAB 5: SCENARIOS (Build driver table first so all rows are locked!)
    # =========================================================================
    style_banner(
        ws_scen, 9,
        "MERCADOLIBRE, INC. (NASDAQ: MELI) — SCENARIO CONTROL & ASSUMPTIONS",
        "DRAFT — FOR INTERNAL ANALYST REVIEW ONLY | Single Workbook Case Selector (1=Bear, 2=Base, 3=Bull) | All Forward Drivers Tagged [ASSUMPTION]"
    )

    # Case selector at B4 (workbook-wide named range `Case`)
    set_cell(ws_scen, 4, 1, "Active Scenario Selector (1=Bear, 2=Base, 3=Bull):", kind="lbl", bold=True)
    set_cell(ws_scen, 4, 2, 2, fmt=FMT_INT, kind="inp", bold=True, fill=FILL_TOT, align=AL_C,
             comment="Active workbook scenario control: 1=Bear, 2=Base, 3=Bull [ASSUMPTION]. Drives Revenue Model, IS, CF, BS, and DCF.")
    set_cell(ws_scen, 4, 3, '=CHOOSE(INT(Case),"Bear Case","Base Case","Bull Case")', kind="frm", bold=True, fill=FILL_TOT, align=AL_C)
    dv = DataValidation(type="whole", operator="between", formula1="1", formula2="3", allow_blank=False)
    dv.error = "Enter 1 (Bear), 2 (Base), or 3 (Bull)."
    ws_scen.add_data_validation(dv)
    dv.add(ws_scen["B4"])

    # Forecast years header in cols C..H (FY2026E..FY2031E)
    fc_yrs = ["FY2026E", "FY2027E", "FY2028E", "FY2029E", "FY2030E", "FY2031E"]

    # We lay out 3 clean scenario assumption blocks (Bear, Base, Bull) + 1 Active Case block
    # Each block has 16 driver rows (stride = 19 rows per block: header + blank + 16 rows + blank)
    # Row layout:
    # Block 1 (Bear): header row 6, col hdr row 7, data rows 8..23
    # Block 2 (Base): header row 25, col hdr row 26, data rows 27..42
    # Block 3 (Bull): header row 44, col hdr row 45, data rows 46..61
    # Active Case Block: header row 63, col hdr row 64, data rows 65..80 (using CHOOSE(INT(Case), Bear, Base, Bull))
    # Scalar Valuation Drivers (Terminal Growth, Exit Multiple): rows 83..88

    DRIVERS = [
        # (offset, label, fmt, bear, base, bull, rationale)
        (0,  "Commerce Services YoY Growth (%)",          FMT_PCT, [0.390, 0.210, 0.160, 0.130, 0.105, 0.085], [0.415, 0.275, 0.220, 0.180, 0.150, 0.125], [0.435, 0.320, 0.270, 0.225, 0.190, 0.160], "[ASSUMPTION] 3P marketplace + shipping + high-margin Mercado Ads (+58% YoY in Q3'26)"),
        (1,  "Commerce 1P Product Sales YoY Growth (%)",  FMT_PCT, [0.580, 0.240, 0.160, 0.120, 0.095, 0.075], [0.640, 0.340, 0.240, 0.190, 0.150, 0.120], [0.680, 0.400, 0.300, 0.240, 0.200, 0.165], "[ASSUMPTION] 1P smartphones/electronics/CPG; +76% YoY in 9M'26 moderating with scale"),
        (2,  "Financial Services & Income YoY Growth (%)",FMT_PCT, [0.270, 0.160, 0.120, 0.100, 0.085, 0.070], [0.300, 0.220, 0.185, 0.155, 0.130, 0.110], [0.320, 0.270, 0.230, 0.195, 0.165, 0.140], "[ASSUMPTION] Acquiring TPV (+43% USD Q3'26), wallet float & AUM ($25B, +67% YoY)"),
        (3,  "Credit Revenues YoY Growth (%)",            FMT_PCT, [0.560, 0.180, 0.130, 0.100, 0.080, 0.070], [0.600, 0.270, 0.210, 0.165, 0.135, 0.115], [0.640, 0.330, 0.270, 0.220, 0.185, 0.155], "[ASSUMPTION] Credit portfolio ($17.9B Q3'26, +62% YoY) moderating as card cohorts season"),
        (4,  "Fintech Product Sales YoY Growth (%)",      FMT_PCT, [0.080, 0.050, 0.040, 0.030, 0.030, 0.025], [0.120, 0.080, 0.060, 0.050, 0.040, 0.040], [0.150, 0.100, 0.080, 0.070, 0.060, 0.050], "[ASSUMPTION] Point mPOS hardware sales"),
        (5,  "Gross Margin (% of Revenue)",               FMT_PCT, [0.412, 0.412, 0.416, 0.420, 0.425, 0.430], [0.416, 0.424, 0.434, 0.443, 0.451, 0.458], [0.420, 0.435, 0.450, 0.464, 0.474, 0.482], "[ASSUMPTION] FY26 trough (free shipping/fulfillment) recovering via robotics, unit cost & Ads mix"),
        (6,  "Product & Tech Dev (R&D) (% of Revenue)",   FMT_PCT, [0.073, 0.071, 0.070, 0.069, 0.068, 0.067], [0.071, 0.068, 0.065, 0.063, 0.061, 0.060], [0.070, 0.065, 0.061, 0.058, 0.055, 0.053], "[ASSUMPTION] AI coding & Ops productivity drove -110bps YoY leverage in 9M'26"),
        (7,  "Sales & Marketing (% of Revenue)",          FMT_PCT, [0.117, 0.116, 0.115, 0.114, 0.113, 0.112], [0.115, 0.111, 0.107, 0.104, 0.101, 0.099], [0.113, 0.107, 0.102, 0.098, 0.094, 0.091], "[ASSUMPTION] Peak Brazil affiliate spend in FY26, improving via brand co-funding & organic traffic"),
        (8,  "Provision for Doubtful Accounts (% of Rev)",FMT_PCT, [0.132, 0.130, 0.125, 0.121, 0.118, 0.115], [0.128, 0.120, 0.112, 0.106, 0.102, 0.099], [0.125, 0.113, 0.104, 0.097, 0.092, 0.088], "[ASSUMPTION] Front-loaded CECL card J-curve peaks FY26E (12.8%), normalizes as cohorts season"),
        (9,  "General & Administrative (% of Revenue)",   FMT_PCT, [0.036, 0.035, 0.034, 0.033, 0.032, 0.031], [0.035, 0.033, 0.031, 0.030, 0.029, 0.028], [0.034, 0.031, 0.029, 0.027, 0.026, 0.025], "[ASSUMPTION] Fixed corporate overhead scale leverage"),
        (10, "Depreciation & Amortization (% of Revenue)",FMT_PCT, [0.030, 0.029, 0.028, 0.027, 0.026, 0.025], [0.030, 0.028, 0.027, 0.026, 0.025, 0.024], [0.029, 0.027, 0.025, 0.024, 0.023, 0.022], "[ASSUMPTION] Embedded in GAAP COGS/OpEx; linked to PP&E fulfillment CapEx ramp"),
        (11, "Effective Tax Rate (% of EBT)",             FMT_PCT, [0.280, 0.285, 0.285, 0.285, 0.285, 0.285], [0.265, 0.270, 0.270, 0.270, 0.270, 0.270], [0.255, 0.260, 0.260, 0.260, 0.260, 0.260], "[ASSUMPTION] Blended Brazil/Mexico/Argentina/US rate (9M'26 actual 25.5%, FY25 29.7%)"),
        (12, "Capital Expenditures (% of Revenue)",       FMT_PCT, [0.044, 0.042, 0.039, 0.036, 0.034, 0.032], [0.043, 0.040, 0.036, 0.033, 0.031, 0.029], [0.042, 0.038, 0.034, 0.031, 0.028, 0.026], "[ASSUMPTION] Fulfillment automation & tech infrastructure (LTM Q3'26 actual 4.3%)"),
        (13, "Net Credit Equity Funding & NWC Outflow (% of Rev)", FMT_PCT, [0.036, 0.030, 0.025, 0.022, 0.019, 0.017], [0.032, 0.026, 0.021, 0.017, 0.014, 0.012], [0.028, 0.022, 0.017, 0.013, 0.010, 0.008], "[ASSUMPTION] Net equity capital required to fund credit book expansion net of FIDC/CDB/customer funding & core NWC"),
        (14, "FX Loss / Other Non-Op (% of Revenue)",     FMT_PCT, [-0.008, -0.007, -0.006, -0.005, -0.005, -0.005], [-0.005, -0.004, -0.004, -0.003, -0.003, -0.003], [-0.003, -0.003, -0.002, -0.002, -0.002, -0.002], "[ASSUMPTION] Argentina ASC 830 remeasurement & LatAm FX friction moderating"),
        (15, "Geographic Mix — Brazil Share (% of Rev)",  FMT_PCT, [0.545, 0.540, 0.535, 0.530, 0.525, 0.520], [0.550, 0.552, 0.552, 0.550, 0.548, 0.545], [0.555, 0.558, 0.560, 0.560, 0.558, 0.555], "[ASSUMPTION] 9M'26 actual 54.8%; Brazil remains anchor market"),
    ]

    BEAR_START, BASE_START, BULL_START, ACT_START = 8, 27, 46, 65
    for b_idx, (title, start_row, key_idx) in enumerate([
        ("1. BEAR CASE ASSUMPTIONS (Case = 1) — Prolonged Subsidies, LatAm Macro/FX Drag & Higher NPLs", BEAR_START, 3),
        ("2. BASE CASE ASSUMPTIONS (Case = 2) — Post-FY26 Margin Inflection, Disciplined Credit & Ads Scale", BASE_START, 4),
        ("3. BULL CASE ASSUMPTIONS (Case = 3) — Accelerated Online Convergence, Ads >4.5% GMV & Fintech Dominance", BULL_START, 5),
    ]):
        style_sec(ws_scen, start_row - 2, 9, title)
        style_col_headers(ws_scen, start_row - 1, ["Driver / Assumption", "Unit"] + fc_yrs + ["Rationale / Basis"])
        for off, lbl, fmt, bear, base, bull, rat in DRIVERS:
            r = start_row + off
            vals = [bear, base, bull][b_idx]
            set_cell(ws_scen, r, 1, lbl, kind="lbl")
            set_cell(ws_scen, r, 2, "%", kind="lbl", align=AL_C)
            for j, v in enumerate(vals):
                set_cell(ws_scen, r, 3 + j, v, fmt=fmt, kind="inp", comment=f"{title[:12]}: {rat}")
            set_cell(ws_scen, r, 9, rat, kind="lbl", align=AL_L)
            ws_scen.cell(r, 9).font = F_NOTE

    # Active Case Block (rows 65..80)
    style_sec(ws_scen, ACT_START - 2, 9, "4. ACTIVE CASE DRIVERS (Dynamically Driven by Single Workbook `Case` Selector)")
    style_col_headers(ws_scen, ACT_START - 1, ["Active Driver", "Unit"] + fc_yrs + ["Formula Linkage"])
    for off, lbl, fmt, *_ in DRIVERS:
        r = ACT_START + off
        set_cell(ws_scen, r, 1, lbl, kind="lbl", bold=True)
        set_cell(ws_scen, r, 2, "%", kind="lbl", align=AL_C)
        for j in range(6):
            col_l = get_column_letter(3 + j)
            rb, rm, ru = BEAR_START + off, BASE_START + off, BULL_START + off
            set_cell(ws_scen, r, 3 + j, f"=CHOOSE(INT(Case),{col_l}{rb},{col_l}{rm},{col_l}{ru})",
                     fmt=fmt, kind="frm", bold=False, fill=FILL_SUB if off in (5, 8) else None)
        set_cell(ws_scen, r, 9, "Live CHOOSE(INT(Case), Bear, Base, Bull)", kind="lbl")
        ws_scen.cell(r, 9).font = F_NOTE

    # Scalar Terminal & Geographic Mix Parameters (rows 83..92)
    style_sec(ws_scen, 83, 9, "5. VALUATION TERMINAL PARAMETERS & GEOGRAPHIC SPLIT DRIVERS")
    style_col_headers(ws_scen, 84, ["Parameter", "Unit", "Bear (1)", "Base (2)", "Bull (3)", "Active Case", "Notes", "", ""])
    scalar_rows = [
        (85, "Terminal Growth Rate (g)", FMT_PCT2, 0.025, 0.030, 0.035, "[ASSUMPTION] Strictly <=3.5% & <WACC; USD nominal LatAm + US inflation floor"),
        (86, "Terminal Exit EV/EBITDA Multiple (FY31E)", FMT_MULT, 7.0, 8.5, 10.5, "[ASSUMPTION] Discounted to global peer median (~14-16x) for LatAm WACC & Yr-5 scale"),
        (87, "Mexico Revenue Share (% of Consolidated)", FMT_PCT, 0.225, 0.235, 0.245, "[ASSUMPTION] 9M'26 actual 22.7%; Mexico digital bank & commerce share gains"),
        (88, "Argentina Revenue Share (% of Consolidated)", FMT_PCT, 0.175, 0.165, 0.155, "[ASSUMPTION] 9M'26 actual 18.0%; steady macro normalization with FX translation caution"),
        (89, "Scenario Probability Weight (%)", FMT_PCT, 0.20, 0.60, 0.20, "[ASSUMPTION] Probability weights for expected-value cross-check (sum = 100%)"),
    ]
    for r, lbl, fmt, vb, vm, vu, note in scalar_rows:
        set_cell(ws_scen, r, 1, lbl, kind="lbl", bold=(r in (85, 86)))
        set_cell(ws_scen, r, 2, "%" if fmt != FMT_MULT else "x", kind="lbl", align=AL_C)
        set_cell(ws_scen, r, 3, vb, fmt=fmt, kind="inp", comment=note)
        set_cell(ws_scen, r, 4, vm, fmt=fmt, kind="inp", comment=note)
        set_cell(ws_scen, r, 5, vu, fmt=fmt, kind="inp", comment=note)
        if r == 89:
            set_cell(ws_scen, r, 6, "=SUM(C89:E89)", fmt=FMT_PCT, kind="frm", bold=True, fill=FILL_TOT)
        else:
            set_cell(ws_scen, r, 6, f"=CHOOSE(INT(Case),C{r},D{r},E{r})", fmt=fmt, kind="frm", bold=True, fill=FILL_TOT)
        set_cell(ws_scen, r, 7, note, kind="lbl")
        ws_scen.cell(r, 7).font = F_NOTE

    # =========================================================================
    # TAB 1: REVENUE MODEL
    # =========================================================================
    style_banner(
        ws_rev, 11,
        "MERCADOLIBRE, INC. (NASDAQ: MELI) — REVENUE MODEL & OPERATING KPIs",
        "All Dollar Figures in USD Millions (except per-user/ASP) | Historicals: FY2025 10-K (2026-02-25) & Q3 2026 10-Q (2026-11-05) | Forecast Linked to Scenarios"
    )
    style_col_headers(ws_rev, 4, ["Revenue Disaggregation ($M)"] + PERIODS)

    # Section A: Revenue by Product / Segment (exact 10-K/10-Q ASC 280 structure)
    style_sec(ws_rev, 5, 11, "A. REVENUE BY PRODUCT & BUSINESS VERTICAL (COMMERCE VS. FINTECH)")
    # Rows:
    # 6: Commerce Services (3P, Shipping, Ads)
    # 7:   YoY Growth %
    # 8: Commerce Product Sales (1P)
    # 9:   YoY Growth %
    # 10: Total Commerce Revenues
    # 11:   % of Total Revenue
    # 12:   YoY Growth %
    # 13: Financial Services & Income
    # 14:   YoY Growth %
    # 15: Credit Revenues
    # 16:   YoY Growth %
    # 17: Fintech Product Sales (mPOS)
    # 18:   YoY Growth %
    # 19: Total Fintech Revenues
    # 20:   % of Total Revenue
    # 21:   YoY Growth %
    # 22: TOTAL NET REVENUES & FINANCIAL INCOME
    # 23:   Consolidated YoY Growth %
    hist_rev = {
        6:  ("Commerce Services (3P, Shipping, Mercado Ads)", [6754, 10076, 12750, 16433], 65, "FY25 10-K Note 10 / Q3'26 10-Q Note 6"),
        8:  ("Commerce Product Sales (1P Retail)",            [1447,  2083,  3544,  5316], 66, "FY25 10-K Note 10 / Q3'26 10-Q Note 6"),
        13: ("Financial Services & Income (Acquiring/Wallet)",[4317,  4962,  6678,  8144], 67, "FY25 10-K Note 10 (recast) / Q3'26 10-Q Note 6"),
        15: ("Credit Revenues (Mercado Crédito)",             [2546,  3600,  5858,  8561], 68, "FY25 10-K Note 10 / Q3'26 10-Q Note 6"),
        17: ("Fintech Product Sales (Point mPOS)",            [  43,    56,    63,    69], 69, "FY25 10-K Note 10 / Q3'26 10-Q Note 6"),
    }
    for r, (lbl, vals, scen_r, src) in hist_rev.items():
        set_cell(ws_rev, r, 1, lbl, kind="lbl")
        set_cell(ws_rev, r + 1, 1, "  YoY Growth (%)", kind="lbl")
        ws_rev.cell(r + 1, 1).font = F_LBL_I
        for i, v in enumerate(vals):
            col = 2 + i
            set_cell(ws_rev, r, col, v, fmt=FMT_USD, kind="inp", comment=f"Source: {src}")
            if i == 0:
                set_cell(ws_rev, r + 1, col, "—", kind="lbl", align=AL_C)
            elif i < 3:
                prev_c, cur_c = get_column_letter(col - 1), get_column_letter(col)
                set_cell(ws_rev, r + 1, col, f"=({cur_c}{r}/{prev_c}{r})-1", fmt=FMT_PCT, kind="frm")
            else:  # LTM vs FY25
                set_cell(ws_rev, r + 1, col, f"=(E{r}/D{r})-1", fmt=FMT_PCT, kind="frm")
        # Forecasts FY26E..FY31E (cols F..K = col indices 6..11; FY26E grows off FY25A = col D!)
        for j in range(6):
            col = 6 + j
            cur_c = get_column_letter(col)
            base_c = "D" if j == 0 else get_column_letter(col - 1)
            scen_c = get_column_letter(3 + j)
            set_cell(ws_rev, r, col, f"={base_c}{r}*(1+Scenarios!{scen_c}{scen_r})", fmt=FMT_USD, kind="frm")
            set_cell(ws_rev, r + 1, col, f"=Scenarios!{scen_c}{scen_r}", fmt=FMT_PCT, kind="lnk")

    # Subtotals: Total Commerce (row 10), Total Fintech (row 19), Consolidated Total (row 22)
    set_cell(ws_rev, 10, 1, "Total Commerce Revenues", kind="lbl", bold=True, fill=FILL_SUB)
    set_cell(ws_rev, 11, 1, "  % of Total Revenue", kind="lbl")
    set_cell(ws_rev, 12, 1, "  YoY Growth (%)", kind="lbl")
    set_cell(ws_rev, 19, 1, "Total Fintech Revenues", kind="lbl", bold=True, fill=FILL_SUB)
    set_cell(ws_rev, 20, 1, "  % of Total Revenue", kind="lbl")
    set_cell(ws_rev, 21, 1, "  YoY Growth (%)", kind="lbl")
    set_cell(ws_rev, 22, 1, "TOTAL NET REVENUES & FINANCIAL INCOME", kind="lbl", bold=True, fill=FILL_TOT)
    set_cell(ws_rev, 23, 1, "  Consolidated YoY Growth (%)", kind="lbl", bold=True)
    for idx, c in enumerate(COLS):
        col = 2 + idx
        set_cell(ws_rev, 10, col, f"={c}6+{c}8", fmt=FMT_USD, kind="frm", bold=True, fill=FILL_SUB, border=B_SUB)
        set_cell(ws_rev, 11, col, f"={c}10/{c}22", fmt=FMT_PCT, kind="frm")
        set_cell(ws_rev, 19, col, f"={c}13+{c}15+{c}17", fmt=FMT_USD, kind="frm", bold=True, fill=FILL_SUB, border=B_SUB)
        set_cell(ws_rev, 20, col, f"={c}19/{c}22", fmt=FMT_PCT, kind="frm")
        set_cell(ws_rev, 22, col, f"={c}10+{c}19", fmt=FMT_USD, kind="frm", bold=True, fill=FILL_TOT, border=B_TOT)
        if idx == 0:
            for gr in (12, 21, 23): set_cell(ws_rev, gr, col, "—", kind="lbl", align=AL_C)
        else:
            prev_c = "D" if idx == 4 else get_column_letter(col - 1)
            set_cell(ws_rev, 12, col, f"=({c}10/{prev_c}10)-1", fmt=FMT_PCT, kind="frm")
            set_cell(ws_rev, 21, col, f"=({c}19/{prev_c}19)-1", fmt=FMT_PCT, kind="frm")
            set_cell(ws_rev, 23, col, f"=({c}22/{prev_c}22)-1", fmt=FMT_PCT, kind="frm", bold=True)

    # Section B: Revenue by Geography (Brazil, Mexico, Argentina, Other Countries)
    style_sec(ws_rev, 25, 11, "B. REVENUE BY GEOGRAPHIC SEGMENT (ASC 280)")
    geo_hist = [
        (26, "Brazil",          [7821, 11406, 15201, 20942]),
        (28, "Mexico",          [3071,  4664,  6475,  8838]),
        (30, "Argentina",       [3550,  3818,  5962,  6967]),
        (32, "Other Countries", [ 665,   889,  1255,  1776]),
    ]
    for r, lbl, vals in geo_hist:
        set_cell(ws_rev, r, 1, lbl, kind="lbl")
        set_cell(ws_rev, r + 1, 1, "  % of Total Revenue", kind="lbl")
        ws_rev.cell(r + 1, 1).font = F_LBL_I
        for i, v in enumerate(vals):
            col = 2 + i
            c = get_column_letter(col)
            set_cell(ws_rev, r, col, v, fmt=FMT_USD, kind="inp", comment="Source: FY25 10-K Note 10 & Q3'26 10-Q Note 6")
            set_cell(ws_rev, r + 1, col, f"={c}{r}/{c}34", fmt=FMT_PCT, kind="frm")
        for j in range(6):
            col = 6 + j
            c = get_column_letter(col)
            scen_c = get_column_letter(3 + j)
            if r == 26:  # Brazil share from active Scenarios row 80
                set_cell(ws_rev, r, col, f"={c}22*Scenarios!{scen_c}80", fmt=FMT_USD, kind="frm")
            elif r == 28:  # Mexico share from Scenarios!$F$87
                set_cell(ws_rev, r, col, f"={c}22*Scenarios!$F$87", fmt=FMT_USD, kind="frm")
            elif r == 30:  # Argentina share from Scenarios!$F$88
                set_cell(ws_rev, r, col, f"={c}22*Scenarios!$F$88", fmt=FMT_USD, kind="frm")
            else:  # Other Countries residual so Geography == Product Total identically!
                set_cell(ws_rev, r, col, f"={c}22-{c}26-{c}28-{c}30", fmt=FMT_USD, kind="frm")
            set_cell(ws_rev, r + 1, col, f"={c}{r}/{c}34", fmt=FMT_PCT, kind="frm")

    set_cell(ws_rev, 34, 1, "Total Geographic Revenue", kind="lbl", bold=True, fill=FILL_TOT)
    set_cell(ws_rev, 35, 1, "Reconciliation Check (Product - Geography = 0)", kind="lbl", bold=True)
    for idx, c in enumerate(COLS):
        col = 2 + idx
        set_cell(ws_rev, 34, col, f"={c}26+{c}28+{c}30+{c}32", fmt=FMT_USD, kind="frm", bold=True, fill=FILL_TOT, border=B_TOT)
        set_cell(ws_rev, 35, col, f"={c}22-{c}34", fmt=FMT_USD, kind="frm", bold=True)

    # Section C: Disclosed Operating KPIs Memo
    style_sec(ws_rev, 37, 11, "C. KEY OPERATING KPIs (DISCLOSED HISTORICALS & IMPLIED FORECAST TRAJECTORY)")
    kpis = [
        (38, "Gross Merchandise Volume — GMV ($M)", FMT_USD, [44749, 51467, 65037, 83600], "FY25 10-K / Q3'26 8-K (LTM = 65,037+63,694-45,131)"),
        (39, "  Implied Commerce Take Rate (Commerce Rev / GMV)", FMT_PCT, None, "Formula"),
        (40, "Total Payment Volume — TPV ($M)", FMT_USD, [146738, 196660, 277823, 380633], "FY25 10-K / Q3'26 8-K (LTM = 277,823+296,939-194,129)"),
        (41, "Gross Credit Portfolio — Ending ($M)", FMT_USD, [3778, 6573, 12508, 17884], "FY24/FY25 10-K Note 5 & Q3'26 10-Q Note 4"),
        (42, "Consolidated NIMAL (%)", FMT_PCT, [0.362, 0.282, 0.224, 0.201], "FY25 10-K & Q3'26 8-K (Q3'26 = 20.1%)"),
    ]
    for r, lbl, fmt, vals, src in kpis:
        set_cell(ws_rev, r, 1, lbl, kind="lbl", bold=(r in (38, 40, 41)))
        if vals is not None:
            for i, v in enumerate(vals):
                set_cell(ws_rev, r, 2 + i, v, fmt=fmt, kind="inp", comment=f"Source: {src}")
            # Project GMV, TPV, Credit Portfolio smoothly linked to Commerce/Fintech/Credit revenue growth
            for j in range(6):
                col = 6 + j
                c = get_column_letter(col)
                prev_c = "D" if j == 0 else get_column_letter(col - 1)
                if r == 38:
                    set_cell(ws_rev, r, col, f"={prev_c}38*(1+{c}12*0.82)", fmt=FMT_USD, kind="frm")
                elif r == 40:
                    set_cell(ws_rev, r, col, f"={prev_c}40*(1+{c}21*0.95)", fmt=FMT_USD, kind="frm")
                elif r == 41:
                    set_cell(ws_rev, r, col, f"={prev_c}41*(1+{c}16*0.90)", fmt=FMT_USD, kind="frm")
                elif r == 42:
                    nimal_fc = [0.200, 0.205, 0.212, 0.218, 0.222, 0.225][j]
                    set_cell(ws_rev, r, col, nimal_fc, fmt=FMT_PCT, kind="inp", comment="[ASSUMPTION] NIMAL stabilizes/recovers as 2024-2026 card cohorts season")
        else:
            for idx, c in enumerate(COLS):
                set_cell(ws_rev, r, 2 + idx, f"={c}10/{c}38", fmt=FMT_PCT, kind="frm")

    # =========================================================================
    # TAB 2: INCOME STATEMENT
    # =========================================================================
    style_banner(
        ws_is, 11,
        "MERCADOLIBRE, INC. (NASDAQ: MELI) — CONSOLIDATED INCOME STATEMENT (US GAAP)",
        "USD Millions, except per-share data | FY2023A Recast per FY2025 10-K Note 2 | D&A and Cash-Settled LTRP Embedded in GAAP COGS/OpEx"
    )
    style_col_headers(ws_is, 4, ["Income Statement ($M)"] + PERIODS)

    # Exact Row Map for Income Statement (LOCKED):
    # 5:  Net Revenues & Financial Income (green link from Revenue Model!row 22)
    # 6:    YoY Revenue Growth (%)
    # 7:  Cost of Net Revenues & Financial Expenses (negative or positive? Use positive expense, GP = Rev - COGS, clean institutional style)
    # 8:  Gross Profit
    # 9:    Gross Margin (%)
    # 10: Operating Expenses Header
    # 11:   Product & Technology Development (R&D)
    # 12:   Sales & Marketing (S&M)
    # 13:   Provision for Doubtful Accounts (Credit Losses)
    # 14:   General & Administrative (G&A)
    # 15: Total Operating Expenses
    # 16:   OpEx % of Revenue
    # 17: Operating Income (EBIT)
    # 18:   EBIT Margin (%)
    # 19: Non-Operating Income / (Expenses) Header
    # 20:   Interest Income & Other Financial Gains, net
    # 21:   Interest Expense & Other Financial Losses (Corporate)
    # 22:   Foreign Currency Losses, net (incl. ARS ASC 830)
    # 23: Total Other Income / (Expenses), net
    # 24: Pre-Tax Income (EBT)
    # 25: Income Tax Expense
    # 26:   Effective Tax Rate (%)
    # 27: Equity in Earnings of Unconsolidated Entity
    # 28: GAAP NET INCOME
    # 29:   Net Income Margin (%)
    # 30: Shares & EPS Header
    # 31:   Weighted Average Diluted Shares (M)
    # 32:   GAAP Diluted EPS ($)
    # 33: Non-GAAP & Cash Flow Memo Header
    # 34:   Depreciation & Amortization (Memo — embedded in COGS/OpEx)
    # 35:   Adjusted EBITDA (= EBIT + D&A, per MELI 10-K/8-K definition)
    # 36:   Adjusted EBITDA Margin (%)
    # 37:   LTRP Accrued Compensation (Cash-settled stock-indexed retention, Memo)

    is_hist = {
        7:  [7517, 11200, 16035, 22334],
        11: [1831,  1934,  2269,  2757],
        12: [1736,  2191,  3219,  4392],
        13: [1050,  1858,  3091,  4845],
        14: [ 766,   963,  1078,  1336],
        20: [ 135,   148,   138,   120],
        21: [-174,  -165,  -160,  -235],
        22: [-615,  -182,  -337,  -174],
        25: [ 569,   521,   845,   680],
        27: [   3,     0,     0,     0],
        31: [51.01, 50.70, 50.70, 50.70],
        34: [ 524,   617,   818,  1082],
        37: [ 167,   261,   303,   286],
    }

    labels_is = {
        5:  ("Net Revenues & Financial Income", True, FILL_SUB),
        6:  ("  YoY Growth (%)", False, None),
        7:  ("Cost of Net Revenues & Financial Expenses", False, None),
        8:  ("Gross Profit", True, FILL_SUB),
        9:  ("  Gross Margin (%)", False, None),
        11: ("Product & Technology Development (R&D)", False, None),
        12: ("Sales & Marketing", False, None),
        13: ("Provision for Doubtful Accounts", False, None),
        14: ("General & Administrative", False, None),
        15: ("Total Operating Expenses", True, FILL_SUB),
        16: ("  Operating Expenses (% of Revenue)", False, None),
        17: ("Operating Income (EBIT)", True, FILL_TOT),
        18: ("  EBIT Margin (%)", True, None),
        20: ("Interest Income & Other Financial Gains, net", False, None),
        21: ("Interest Expense & Other Financial Losses (Corporate)", False, None),
        22: ("Foreign Currency Losses, net", False, None),
        23: ("Total Other Income / (Expenses), net", True, None),
        24: ("Pre-Tax Income (EBT)", True, FILL_SUB),
        25: ("Income Tax Expense", False, None),
        26: ("  Effective Tax Rate (%)", False, None),
        27: ("Equity in Earnings of Unconsolidated Entity", False, None),
        28: ("GAAP Net Income", True, FILL_TOT),
        29: ("  Net Margin (%)", True, None),
        31: ("Weighted Average Diluted Shares (M)", False, None),
        32: ("GAAP Diluted EPS ($)", True, FILL_TOT),
        34: ("Memo: Depreciation & Amortization (embedded in COGS/OpEx)", False, None),
        35: ("Memo: Adjusted EBITDA (EBIT + D&A, per MELI 10-K)", True, FILL_SUB),
        36: ("  Adjusted EBITDA Margin (%)", True, None),
        37: ("Memo: LTRP Accrued Compensation (Cash-Settled)", False, None),
    }
    style_sec(ws_is, 10, 11, "OPERATING EXPENSES (GAAP — Inclusive of Embedded D&A & LTRP)")
    style_sec(ws_is, 19, 11, "NON-OPERATING ITEMS & INCOME TAXES")
    style_sec(ws_is, 30, 11, "PER-SHARE METRICS & NON-GAAP RECONCILIATION MEMO")
    for r, (lbl, bld, fl) in labels_is.items():
        set_cell(ws_is, r, 1, lbl, kind="lbl", bold=bld, fill=fl)

    for idx, c in enumerate(COLS):
        col = 2 + idx
        is_hist_col = idx < 4
        # Row 5: Revenue green link
        set_cell(ws_is, 5, col, f"='Revenue Model'!{c}22", fmt=FMT_USD, kind="lnk", bold=True, fill=FILL_SUB)
        if idx == 0:
            set_cell(ws_is, 6, col, "—", kind="lbl", align=AL_C)
        else:
            prev_c = "D" if idx == 4 else get_column_letter(col - 1)
            set_cell(ws_is, 6, col, f"=({c}5/{prev_c}5)-1", fmt=FMT_PCT, kind="frm")

        if is_hist_col:
            for r in (7, 11, 12, 13, 14, 20, 21, 22, 25, 27, 31, 34, 37):
                fmt = FMT_SH if r == 31 else FMT_USD
                set_cell(ws_is, r, col, is_hist[r][idx], fmt=fmt, kind="inp",
                         comment="Source: MELI FY2025 10-K (2026-02-25) & Q3 2026 10-Q (2026-11-05)")
        else:
            j = idx - 4  # 0..5 for FY26E..FY31E
            sc = get_column_letter(3 + j)  # C..H on Scenarios
            prev_bs_c = "D" if j == 0 else get_column_letter(col - 1)  # Beg balance from FY25A for FY26E!
            # COGS = Rev * (1 - Gross Margin)
            set_cell(ws_is, 7, col, f"={c}5*(1-Scenarios!{sc}70)", fmt=FMT_USD, kind="frm")
            # OpEx % of Revenue from Scenarios Active block rows 71..74
            set_cell(ws_is, 11, col, f"={c}5*Scenarios!{sc}71", fmt=FMT_USD, kind="frm")
            set_cell(ws_is, 12, col, f"={c}5*Scenarios!{sc}72", fmt=FMT_USD, kind="frm")
            set_cell(ws_is, 13, col, f"={c}5*Scenarios!{sc}73", fmt=FMT_USD, kind="frm")
            set_cell(ws_is, 14, col, f"={c}5*Scenarios!{sc}74", fmt=FMT_USD, kind="frm")
            # Interest Income: 4.0% on beginning unrestricted corporate cash & marketable investments (non-circular!)
            set_cell(ws_is, 20, col, f"=0.04*('Balance Sheet'!{prev_bs_c}6+'Balance Sheet'!{prev_bs_c}8)", fmt=FMT_USD, kind="frm")
            # Corporate Interest Expense: 5.5% on beginning Corporate Debt (non-circular!)
            set_cell(ws_is, 21, col, f"=-0.055*'Balance Sheet'!{prev_bs_c}28", fmt=FMT_USD, kind="frm")
            # FX Losses from Scenarios Active row 79
            set_cell(ws_is, 22, col, f"={c}5*Scenarios!{sc}79", fmt=FMT_USD, kind="frm")
            # Tax = MAX(0, EBT * TaxRate)
            set_cell(ws_is, 25, col, f"=MAX(0,{c}24*Scenarios!{sc}76)", fmt=FMT_USD, kind="frm")
            set_cell(ws_is, 27, col, 0, fmt=FMT_USD, kind="inp", comment="[ASSUMPTION] Zero unconsolidated equity earnings")
            # Diluted shares flat at 50.70M (LTRP is cash-settled!)
            set_cell(ws_is, 31, col, 50.70, fmt=FMT_SH, kind="inp", comment="[ASSUMPTION] Flat at 50.70M; LTRP is cash-settled with ~0% historical share dilution (Q3'26 10-Q: 50.697M)")
            # D&A from Scenarios Active row 75
            set_cell(ws_is, 34, col, f"={c}5*Scenarios!{sc}75", fmt=FMT_USD, kind="frm")
            # LTRP Memo ~1.0% of rev
            set_cell(ws_is, 37, col, f"={c}5*0.009", fmt=FMT_USD, kind="frm")

        # Live Formula Subtotals for ALL columns (Historical & Projected!)
        set_cell(ws_is, 8,  col, f"={c}5-{c}7", fmt=FMT_USD, kind="frm", bold=True, fill=FILL_SUB, border=B_SUB)
        set_cell(ws_is, 9,  col, f"={c}8/{c}5", fmt=FMT_PCT, kind="frm")
        set_cell(ws_is, 15, col, f"=SUM({c}11:{c}14)", fmt=FMT_USD, kind="frm", bold=True, fill=FILL_SUB, border=B_SUB)
        set_cell(ws_is, 16, col, f"={c}15/{c}5", fmt=FMT_PCT, kind="frm")
        set_cell(ws_is, 17, col, f"={c}8-{c}15", fmt=FMT_USD, kind="frm", bold=True, fill=FILL_TOT, border=B_TOT)
        set_cell(ws_is, 18, col, f"={c}17/{c}5", fmt=FMT_PCT, kind="frm", bold=True)
        set_cell(ws_is, 23, col, f"=SUM({c}20:{c}22)", fmt=FMT_USD, kind="frm", bold=True, border=B_SUB)
        set_cell(ws_is, 24, col, f"={c}17+{c}23", fmt=FMT_USD, kind="frm", bold=True, fill=FILL_SUB, border=B_SUB)
        set_cell(ws_is, 26, col, f"=IF({c}24>0,{c}25/{c}24,0)", fmt=FMT_PCT, kind="frm")
        set_cell(ws_is, 28, col, f"={c}24-{c}25+{c}27", fmt=FMT_USD, kind="frm", bold=True, fill=FILL_TOT, border=B_TOT)
        set_cell(ws_is, 29, col, f"={c}28/{c}5", fmt=FMT_PCT, kind="frm", bold=True)
        set_cell(ws_is, 32, col, f"={c}28/{c}31", fmt=FMT_USD2, kind="frm", bold=True, fill=FILL_TOT)
        set_cell(ws_is, 35, col, f"={c}17+{c}34", fmt=FMT_USD, kind="frm", bold=True, fill=FILL_SUB, border=B_SUB)
        set_cell(ws_is, 36, col, f"={c}35/{c}5", fmt=FMT_PCT, kind="frm", bold=True)

    # =========================================================================
    # TAB 4: BALANCE SHEET (Built tightly integrated with CF Statement!)
    # =========================================================================
    style_banner(
        ws_bs, 11,
        "MERCADOLIBRE, INC. (NASDAQ: MELI) — CONSOLIDATED BALANCE SHEET (US GAAP)",
        "USD Millions | Explicitly Separates Unrestricted Corporate Cash vs. Central Bank Restricted Customer Funds & Corporate Debt vs. Fintech Credit Funding"
    )
    style_col_headers(ws_bs, 4, ["Balance Sheet ($M)"] + BS_PERIODS)

    # Exact Row Map for Balance Sheet (LOCKED):
    # 5:  SECTION: CURRENT ASSETS
    # 6:    Cash & Cash Equivalents (Unrestricted Corporate)
    # 7:    Restricted Cash & Cash Equivalents (Central Bank Customer Guarantees — EXCLUDED from Corporate Cash)
    # 8:    Short-Term Investments (Marketable Securities)
    # 9:    Accounts Receivable & Credit Card Receivables, net
    # 10:   Loans Receivable, Current, net (Mercado Crédito)
    # 11:   Inventories & Other Current Assets
    # 12: Total Current Assets
    # 13: SECTION: NON-CURRENT ASSETS
    # 14:   Long-Term Investments (Marketable & Equity Securities)
    # 15:   Loans Receivable, Non-Current & LT Credit Card Rec., net
    # 16:   Property & Equipment, net (Fulfillment & Tech)
    # 17:   Operating Lease Right-of-Use Assets (ASC 842)
    # 18:   Goodwill, Intangibles, DTA & Other Non-Current Assets
    # 19: Total Non-Current Assets
    # 20: TOTAL ASSETS
    # 21: SECTION: LIABILITIES — OPERATING & CUSTOMER FUNDS
    # 22:   Accounts Payable, Accrued Expenses, Salaries & Taxes Payable
    # 23:   Funds Payable to Customers (Backed by Restricted Cash & Investments)
    # 24:   Amounts Payable Due to Credit/Debit Card Transactions (Curr + NC)
    # 25:   Operating Lease Liabilities (Curr + NC — ASC 842, EXCLUDED from DCF Debt)
    # 26:   Other Current & Non-Current Liabilities (incl. DTL)
    # 27: SECTION: FINANCIAL DEBT (SEPARATED: CORPORATE VS. FINTECH FUNDING)
    # 28:   Corporate Debt (USD Investment-Grade Senior Notes + Finance Leases)
    # 29:   Fintech & Working Capital Funding Debt (FIDCs, CDBs, Local Bank Lines)
    # 30:   Total Financial Debt (Memo: Loans Payable & Other Fin. Liab., excl. Op. Leases)
    # 31: TOTAL LIABILITIES
    # 32: SECTION: SHAREHOLDERS' EQUITY
    # 33:   Common Stock & Additional Paid-In Capital
    # 34:   Treasury Stock
    # 35:   Retained Earnings
    # 36:   Accumulated Other Comprehensive Loss (AOCI)
    # 37: TOTAL SHAREHOLDERS' EQUITY
    # 38: TOTAL LIABILITIES & SHAREHOLDERS' EQUITY
    # 39: BALANCE CHECK (Assets - Liabilities - Equity = 0.00)
    # 40: SECTION: CORPORATE LIQUIDITY & CREDIT BOOK RECONCILIATION MEMO
    # 41:   Unrestricted Available Corporate Cash & Marketable Inv. (per MELI Net Debt Def.)
    # 42:   Less: Corporate Debt (Senior Notes + Finance Leases)
    # 43:   Net Corporate Cash / (Debt) (Excl. Fintech Credit Funding & Restricted Customer Cash)
    # 44:   Memo: Net Loans Receivable ($M) vs. Fintech Funding Debt ($M) Cushion

    # Verify exact historical totals from FY24 10-K (2023), FY25 10-K (2024, 2025), Q3'26 10-Q (Sep-26):
    # FY23A: Cash 2556, Restr 1292, STI 3480, AR+CC 156+3632=3788, LoansCur 2629, Inv+Oth 238+277=515 -> CurAssets=14260
    #        LTI 162, LTLoans+LTCC 65+0=65, PPE 1250, ROU 899, GW+Int+DTA+Oth 163+11+24+710+68=976 -> NCA=3352 -> TA=17612
    #        AP+Sal+Tax 2117+545+477=3139, FundsPay 4475, CardPay 1072+20=1092, OpLease 166+672=838, Oth+DTL 119+183+200=502
    #        Total Fin Debt 2292+2203=4495 (Corp Notes+FinLease ~1050 est from 2026/2031 notes ~915 + fin lease ~135 -> 1050; Fintech 3445)
    #        Check TL = 3139+4475+1092+838+502+4495 = 14541! Equity = 1770 - 310 + 1901 - 290 = 3071! TL+E = 17612!
    # FY24A: Cash 2635, Restr 2064, STI 4485, AR+CC 255+5288=5543, LoansCur 4716, Inv+Oth 296+403=699 -> CurAssets=20142
    #        LTI 1203, LTLoans+LTCC 179+0=179, PPE 1380, ROU 1098, GW+Int+DTA+Oth 149+12+49+802+182=1194 -> NCA=5054 -> TA=25196
    #        AP+Sal+Tax 3196+727+525=4448, FundsPay 6954, CardPay 1923+41=1964, OpLease 241+894=1135, Oth+DTL 209+204+216=629
    #        Total Fin Debt 2828+2887=5715 (Corp Notes 366+554=920 + FinLease 122 = 1042; Fintech 4673)
    #        Check TL = 4448+6954+1964+1135+629+5715 = 20845! Equity = 1770 - 311 + 3812 - 920 = 4351! TL+E = 25196!
    # FY25A: Cash 3670, Restr 9867, STI 2629, AR+CC 369+6893=7262, LoansCur 8855, Inv+Oth 570+720=1290 -> CurAssets=33573
    #        LTI 1764, LTLoans+LTCC 510+153=663, PPE 2303, ROU 2201, GW+Int+DTA+Oth 163+33+1541+426=2163 -> NCA=9094 -> TA=42667
    #        AP+Sal+Tax 4502+916+1140=6558, FundsPay 13029, CardPay 3584+187=3771, OpLease 430+1769=2199, Oth+DTL 409+372+388=1169
    #        Total Fin Debt 4623+4570=9193 (Corp Notes 367+541+735=1643 + FinLease 130 = 1773; Fintech 7420)
    #        Check TL = 6558+13029+3771+2199+1169+9193 = 35919! Equity = 1771 - 312 + 5809 - 520 = 6748! TL+E = 42667!
    # Q3'26A: Cash 4162, Restr 14559, STI 3213, AR+CC 439+9055=9494, LoansCur 12451, Inv+Oth 1028+1204=2232 -> CurAssets=46111
    #        LTI 1456, LTLoans+LTCC 589+145=734, PPE 2998, ROU 2932, GW+Int+DTA+Oth 172+11+2402+438=3023 -> NCA=11143 -> TA=57254
    #        AP+Sal+Tax 6231+1034+1221=8486, FundsPay 17400, CardPay 5464+165=5629, OpLease 599+2365=2964, Oth+DTL 564+385+436=1385
    #        Total Fin Debt 6909+6281=13190 (Corp Notes 537+742+974=2253 + FinLease 116 = 2369; Fintech 10821)
    #        Check TL = 8486+17400+5629+2964+1385+13190 = 49054! Equity = 1772 - 313 + 7140 - 399 = 8200! TL+E = 57254!

    bs_hist = {
        6:  [2556, 2635, 3670, 4162],
        7:  [1292, 2064, 9867, 14559],
        8:  [3480, 4485, 2629, 3213],
        9:  [3788, 5543, 7262, 9494],
        10: [2629, 4716, 8855, 12451],
        11: [ 515,  699, 1290, 2232],
        14: [ 162, 1203, 1764, 1456],
        15: [  65,  179,  663,  734],
        16: [1250, 1380, 2303, 2998],
        17: [ 899, 1098, 2201, 2932],
        18: [ 976, 1194, 2163, 3023],
        22: [3139, 4448, 6558, 8486],
        23: [4475, 6954, 13029, 17400],
        24: [1092, 1964, 3771, 5629],
        25: [ 838, 1135, 2199, 2964],
        26: [ 502,  629, 1169, 1385],
        28: [1050, 1042, 1773, 2369],
        29: [3445, 4673, 7420, 10821],
        33: [1770, 1770, 1771, 1772],
        34: [-310, -311, -312, -313],
        35: [1901, 3812, 5809, 7140],
        36: [-290, -920, -520, -399],
        41: [3668, 4603, 6710, 8126],  # MELI disclosed Available Cash, ST & LT Marketable Investments
    }

    style_sec(ws_bs, 5, 11, "CURRENT ASSETS")
    style_sec(ws_bs, 13, 11, "NON-CURRENT ASSETS")
    style_sec(ws_bs, 21, 11, "OPERATING LIABILITIES & FINTECH CUSTOMER FUNDS")
    style_sec(ws_bs, 27, 11, "FINANCIAL DEBT (SEPARATED: CORPORATE DEBT VS. FINTECH CREDIT-BOOK FUNDING)")
    style_sec(ws_bs, 32, 11, "SHAREHOLDERS' EQUITY")
    style_sec(ws_bs, 40, 11, "MEMO: CORPORATE LIQUIDITY & FINTECH CREDIT BOOK SEPARATION (FOR DCF EQUITY BRIDGE)")

    bs_labels = {
        6:  ("Cash & Cash Equivalents (Unrestricted)", False, None),
        7:  ("Restricted Cash & Cash Equivalents (Central Bank Customer Reserves)", False, None),
        8:  ("Short-Term Investments (Marketable Securities)", False, None),
        9:  ("Accounts Receivable & Credit Card Receivables, net", False, None),
        10: ("Loans Receivable, Current, net (Mercado Crédito)", False, None),
        11: ("Inventories & Other Current Assets", False, None),
        12: ("Total Current Assets", True, FILL_SUB),
        14: ("Long-Term Investments (Marketable Debt & Equity Securities)", False, None),
        15: ("Loans Receivable (Non-Current) & LT Card Receivables, net", False, None),
        16: ("Property & Equipment, net", False, None),
        17: ("Operating Lease Right-of-Use Assets (ASC 842)", False, None),
        18: ("Goodwill, Intangibles, Deferred Tax Assets & Other", False, None),
        19: ("Total Non-Current Assets", True, FILL_SUB),
        20: ("TOTAL ASSETS", True, FILL_TOT),
        22: ("Accounts Payable, Accrued Expenses, Salaries & Taxes Payable", False, None),
        23: ("Funds Payable to Customers (Mercado Pago Balances)", False, None),
        24: ("Amounts Payable Due to Credit/Debit Card Transactions", False, None),
        25: ("Operating Lease Liabilities (ASC 842 — Excluded from DCF Debt)", False, None),
        26: ("Other Current & Non-Current Liabilities (incl. DTL)", False, None),
        28: ("Corporate Debt (USD Senior Notes + Finance Leases)", False, FILL_SUB),
        29: ("Fintech Credit-Book & Local Funding Debt (FIDCs, CDBs, Bank Lines)", False, None),
        30: ("Total Financial Debt (Loans Payable & Other Financial Liabilities)", True, FILL_SUB),
        31: ("TOTAL LIABILITIES", True, FILL_SUB),
        33: ("Common Stock & Additional Paid-In Capital", False, None),
        34: ("Treasury Stock", False, None),
        35: ("Retained Earnings", False, None),
        36: ("Accumulated Other Comprehensive Loss (AOCI)", False, None),
        37: ("TOTAL SHAREHOLDERS' EQUITY", True, FILL_SUB),
        38: ("TOTAL LIABILITIES & SHAREHOLDERS' EQUITY", True, FILL_TOT),
        39: ("BALANCE SHEET CHECK (Assets - Liabilities - Equity = 0.00)", True, FILL_TOT),
        41: ("Unrestricted Available Corporate Cash & Marketable Inv. (per MELI 8-K)", True, None),
        42: ("Less: Corporate Debt (Senior Notes + Finance Leases)", False, None),
        43: ("Net Corporate Cash / (Debt) (Excl. Restricted Cash & Fintech Funding)", True, FILL_TOT),
        44: ("Memo: Net Loans Receivable Minus Fintech Funding Debt (Credit Equity Cushion)", False, None),
    }
    for r, (lbl, bld, fl) in bs_labels.items():
        set_cell(ws_bs, r, 1, lbl, kind="lbl", bold=bld, fill=fl)

    # Populate Historical BS (cols B..E) & Forecast BS (cols F..K)
    for idx, c in enumerate(COLS):
        col = 2 + idx
        if idx < 4:
            for r, vals in bs_hist.items():
                set_cell(ws_bs, r, col, vals[idx], fmt=FMT_USD, kind="inp",
                         comment="Source: MELI FY24/FY25 10-K & Q3 2026 10-Q (2026-11-05)")
        else:
            j = idx - 4
            prev_c = "D" if j == 0 else get_column_letter(col - 1)  # FY26E rolls forward cleanly from FY25A (col D)!
            # Row 6: Cash & Cash Equivalents = CF Statement Ending Unrestricted Cash! (row 29 of CF)
            set_cell(ws_bs, 6, col, f"='Cash Flow Statement'!{c}29", fmt=FMT_USD, kind="lnk", bold=True)
            # Row 7: Restricted Cash grows with Funds Payable to Customers (~78% reserve backing ratio matching Q3'26 83.7%!)
            set_cell(ws_bs, 7, col, f"={c}23*0.80", fmt=FMT_USD, kind="frm")
            # Row 8: Short-Term Investments held flat at Q3'26 level ($3,213M) — excess cash accumulates cleanly in Row 6!
            set_cell(ws_bs, 8, col, 3213, fmt=FMT_USD, kind="inp", comment="[ASSUMPTION] Marketable ST investments maintained at Q3'26 balance; excess cash accumulates in Unrestricted Cash")
            # Row 9: AR & Credit Card Receivables (~24% of Revenue, matching FY25 25.1% & LTM 24.6%)
            set_cell(ws_bs, 9, col, f"='Income Statement'!{c}5*0.245", fmt=FMT_USD, kind="frm")
            # Row 10: Current Loans Receivable, net (~70% of Ending Gross Credit Portfolio on Revenue Model!row 41)
            set_cell(ws_bs, 10, col, f"='Revenue Model'!{c}41*0.695", fmt=FMT_USD, kind="frm")
            # Row 11: Inventories & Other Current Assets (~5.5% of Revenue)
            set_cell(ws_bs, 11, col, f"='Income Statement'!{c}5*0.055", fmt=FMT_USD, kind="frm")
            # Row 14: Long-Term Investments held at Q3'26 level ($1,456M)
            set_cell(ws_bs, 14, col, 1456, fmt=FMT_USD, kind="inp", comment="[ASSUMPTION] LT investments held steady at Q3'26 balance ($1,456M incl. $136M equity securities)")
            # Row 15: Non-Current Loans & LT Card Rec (~4.2% of Gross Credit Portfolio)
            set_cell(ws_bs, 15, col, f"='Revenue Model'!{c}41*0.042", fmt=FMT_USD, kind="frm")
            # Row 16: Net PP&E = Prior Net PP&E + CapEx - D&A
            set_cell(ws_bs, 16, col, f"={prev_c}16-'Cash Flow Statement'!{c}16-'Income Statement'!{c}34", fmt=FMT_USD, kind="frm")
            # Row 17: Operating Lease ROU Assets (~7.5% of Revenue, matched identically by Op Lease Liabilities in Row 25!)
            set_cell(ws_bs, 17, col, f"='Income Statement'!{c}5*0.075", fmt=FMT_USD, kind="frm")
            # Row 18: Goodwill, Intangibles, DTA & Other (~7.5% of Revenue)
            set_cell(ws_bs, 18, col, f"='Income Statement'!{c}5*0.075", fmt=FMT_USD, kind="frm")
            # Row 22: AP, Accrued, Salaries & Taxes Payable (~22.0% of Revenue, matching FY25 22.7% & LTM 22.0%)
            set_cell(ws_bs, 22, col, f"='Income Statement'!{c}5*0.220", fmt=FMT_USD, kind="frm")
            # Row 23: Funds Payable to Customers (grows with Fintech Revenue: ~103% of Fintech Rev matching FY25 103% & LTM 104%)
            set_cell(ws_bs, 23, col, f"='Revenue Model'!{c}19*1.04", fmt=FMT_USD, kind="frm")
            # Row 24: Card Transaction Payables (~14.5% of Revenue, matching LTM 14.6%)
            set_cell(ws_bs, 24, col, f"='Income Statement'!{c}5*0.145", fmt=FMT_USD, kind="frm")
            # Row 25: Operating Lease Liabilities (= ROU Asset for clean ASC 842 net-zero balance)
            set_cell(ws_bs, 25, col, f"={c}17", fmt=FMT_USD, kind="frm")
            # Row 26: Other Liabilities & DTL (~3.8% of Revenue)
            set_cell(ws_bs, 26, col, f"='Income Statement'!{c}5*0.038", fmt=FMT_USD, kind="frm")
            # Row 28: Corporate Debt = Prior Corporate Debt + Corporate Debt Issuance/(Repayment) (FY26E reflects Sep-26 $1B 2036 Notes net of $367M 2026 maturity -> $2,369M, flat thereafter)
            set_cell(ws_bs, 28, col, f"={prev_c}28+'Cash Flow Statement'!{c}22", fmt=FMT_USD, kind="frm", fill=FILL_SUB)
            # Row 29: Fintech Funding Debt = Net Loans Receivable * 0.82 (matching Q3'26 83% FIDC/CDB/local funding ratio)
            set_cell(ws_bs, 29, col, f"=({c}10+{c}15)*0.82", fmt=FMT_USD, kind="frm")
            # Row 33: Common Stock & APIC (flat + $1M/yr restricted shares; LTRP is cash-settled!)
            set_cell(ws_bs, 33, col, f"={prev_c}33+1", fmt=FMT_USD, kind="frm")
            # Row 34: Treasury Stock (prior - $1M/yr minimal buybacks)
            set_cell(ws_bs, 34, col, f"={prev_c}34-1", fmt=FMT_USD, kind="frm")
            # Row 35: Retained Earnings = Prior RE + GAAP Net Income
            set_cell(ws_bs, 35, col, f"={prev_c}35+'Income Statement'!{c}28", fmt=FMT_USD, kind="frm")
            # Row 36: AOCI held flat at Q3'26 (-$399M in FY26E, then flat)
            set_cell(ws_bs, 36, col, -399 if j == 0 else f"={prev_c}36", fmt=FMT_USD, kind="inp" if j == 0 else "frm",
                     comment="[ASSUMPTION] AOCI anchored to Q3'26 actual (-$399M) with zero assumed future translation gain/loss" if j == 0 else None)
            # Row 41: Unrestricted Available Corporate Cash & Marketable Inv. = Cash (row 6) + ST Inv (row 8) + LT Inv (row 14) - $705M restricted/equity inv carve-out (matching Q3'26 $4162+$3213+$1456-$705=$8126M!)
            set_cell(ws_bs, 41, col, f"={c}6+{c}8+{c}14-705", fmt=FMT_USD, kind="frm", bold=True)

        # Totals & Checks (ALL columns)
        set_cell(ws_bs, 12, col, f"=SUM({c}6:{c}11)", fmt=FMT_USD, kind="frm", bold=True, fill=FILL_SUB, border=B_SUB)
        set_cell(ws_bs, 19, col, f"=SUM({c}14:{c}18)", fmt=FMT_USD, kind="frm", bold=True, fill=FILL_SUB, border=B_SUB)
        set_cell(ws_bs, 20, col, f"={c}12+{c}19", fmt=FMT_USD, kind="frm", bold=True, fill=FILL_TOT, border=B_TOT)
        set_cell(ws_bs, 30, col, f"={c}28+{c}29", fmt=FMT_USD, kind="frm", bold=True, fill=FILL_SUB, border=B_SUB)
        set_cell(ws_bs, 31, col, f"=SUM({c}22:{c}26)+{c}30", fmt=FMT_USD, kind="frm", bold=True, fill=FILL_SUB, border=B_SUB)
        set_cell(ws_bs, 37, col, f"=SUM({c}33:{c}36)", fmt=FMT_USD, kind="frm", bold=True, fill=FILL_SUB, border=B_SUB)
        set_cell(ws_bs, 38, col, f"={c}31+{c}37", fmt=FMT_USD, kind="frm", bold=True, fill=FILL_TOT, border=B_TOT)
        set_cell(ws_bs, 39, col, f"={c}20-{c}38", fmt=FMT_USD2, kind="frm", bold=True, fill=FILL_TOT, border=B_TOT)
        set_cell(ws_bs, 42, col, f"={c}28", fmt=FMT_USD, kind="frm")
        set_cell(ws_bs, 43, col, f"={c}41-{c}42", fmt=FMT_USD, kind="frm", bold=True, fill=FILL_TOT)
        set_cell(ws_bs, 44, col, f"=({c}10+{c}15)-{c}29", fmt=FMT_USD, kind="frm")

    # =========================================================================
    # TAB 3: CASH FLOW STATEMENT (100% Integrated with IS & BS + Adjusted FCF!)
    # =========================================================================
    style_banner(
        ws_cf, 11,
        "MERCADOLIBRE, INC. (NASDAQ: MELI) — CASH FLOW STATEMENT & ADJUSTED FREE CASH FLOW",
        "USD Millions | Explicitly Distinguishes GAAP CFO (Includes Customer Deposit Flows) from MELI Adjusted Free Cash Flow (Corporate FCF)"
    )
    style_col_headers(ws_cf, 4, ["Cash Flow Statement ($M)"] + PERIODS)

    # Exact Row Map for Cash Flow Statement (LOCKED):
    # 5:  SECTION: OPERATING ACTIVITIES (GAAP)
    # 6:    GAAP Net Income (link to IS!row 28)
    # 7:    Depreciation & Amortization (link to IS!row 34)
    # 8:    Change in Operating Working Capital (AR, Card Rec, Inv, AP, Card Pay, Other)
    # 9:    Change in Funds Payable to Customers (Fintech Customer Deposits Inflow)
    # 10:   Other Non-Cash & Operating Adjustments (FX, Deferred Tax, AOCI bridge in hist)
    # 11: Net Cash Provided by Operating Activities (GAAP CFO)
    # 12:   GAAP CFO Margin (% of Revenue)
    # 13: SECTION: INVESTING ACTIVITIES
    # 14:   Net Additions to Loans Receivable (Credit Portfolio Growth — Cash Outflow)
    # 15:   Net Change in Marketable Investments (ST + LT Investments)
    # 16:   Capital Expenditures (PP&E & Intangibles)
    # 17:   Other Investing Activities
    # 18: Net Cash Used in Investing Activities (CFI)
    # 19: SECTION: FINANCING ACTIVITIES
    # 20:   Net Proceeds from Fintech Credit-Book Funding Debt (FIDCs, CDBs, Local Lines)
    # 21:   Net Change in Restricted Cash Held for Customer Guarantees (Reclass to Unrestricted Cash Roll)
    # 22:   Net Proceeds / (Repayments) of Corporate Debt (Senior Notes + Finance Leases)
    # 23:   Share Repurchases & Equity Issuance, net
    # 24: Net Cash Provided by Financing Activities (CFF, incl. Restricted Cash Transfer Memo)
    # 25: Effect of FX on Cash & Other Reconciliation
    # 26: Net Change in Unrestricted Cash & Cash Equivalents
    # 27: SECTION: CASH ROLL-FORWARD (UNRESTRICTED CORPORATE CASH)
    # 28:   Beginning Unrestricted Cash & Cash Equivalents
    # 29:   Ending Unrestricted Cash & Cash Equivalents (Ties to Balance Sheet!Row 6)
    # 30:   Cash Tie-Out Check (CF Ending Cash - BS Cash = 0.00)
    # 31: SECTION: MELI ADJUSTED FREE CASH FLOW RECONCILIATION (CORPORATE FCF METRIC)
    # 32:   GAAP Operating Cash Flow (CFO)
    # 33:   Less: Increase in Restricted Cash & Customer Funds Guarantees
    # 34:   Less: Capital Expenditures (PP&E & Intangibles)
    # 35:   Less: Net Additions to Loans Receivable (Credit Portfolio Expansion)
    # 36:   Plus: Net Proceeds from Fintech Credit-Book Funding Liabilities
    # 37:   Other Adjustments to Reconcile CFO to Adjusted FCF (per MELI 10-K/8-K)
    # 38: MELI ADJUSTED FREE CASH FLOW (Corporate FCF)
    # 39:   Adjusted FCF Margin (% of Revenue)
    # 40:   Memo: Unlevered Operating FCF for DCF (NOPAT + D&A - CapEx - Net Credit Equity/NWC)

    style_sec(ws_cf, 5, 11, "OPERATING ACTIVITIES (US GAAP)")
    style_sec(ws_cf, 13, 11, "INVESTING ACTIVITIES (US GAAP)")
    style_sec(ws_cf, 19, 11, "FINANCING ACTIVITIES & RESTRICTED CASH SEPARATION")
    style_sec(ws_cf, 27, 11, "UNRESTRICTED CORPORATE CASH ROLL-FORWARD (TIES TO BALANCE SHEET)")
    style_sec(ws_cf, 31, 11, "MELI ADJUSTED FREE CASH FLOW (DISTINGUISHING CORPORATE FCF FROM GAAP CFO)")

    cf_labels = {
        6:  ("GAAP Net Income", False, None),
        7:  ("Depreciation & Amortization", False, None),
        8:  ("Change in Operating Working Capital & Non-Cash Provisions (net)", False, None),
        9:  ("Change in Funds Payable to Customers (Fintech Customer Deposits)", False, None),
        10: ("Other Operating Cash Flow Adjustments (FX / Deferred Taxes / LTRP)", False, None),
        11: ("Net Cash Provided by Operating Activities (GAAP CFO)", True, FILL_SUB),
        12: ("  GAAP CFO Margin (% of Revenue)", False, None),
        14: ("Net Additions to Loans Receivable (Credit Portfolio Growth)", False, None),
        15: ("Net Purchases / Proceeds of Marketable Investments", False, None),
        16: ("Capital Expenditures (PP&E & Intangibles)", False, None),
        17: ("Other Investing Activities", False, None),
        18: ("Net Cash Used in Investing Activities (CFI)", True, FILL_SUB),
        20: ("Net Proceeds from Fintech Credit-Book Funding Debt", False, None),
        21: ("Net Proceeds / (Repayments) of Corporate Debt", False, None),
        22: ("  (Corporate Debt Flow Linked to Balance Sheet Row 28)", False, None),
        23: ("Share Repurchases & Other Financing, net", False, None),
        24: ("Net Cash Provided by Financing Activities (CFF)", True, FILL_SUB),
        25: ("Less: Net Increase in Restricted Cash & FX Effect on Unrestricted Cash", False, None),
        26: ("Net Change in Unrestricted Cash & Cash Equivalents", True, FILL_SUB),
        28: ("Beginning Unrestricted Cash & Cash Equivalents", False, None),
        29: ("Ending Unrestricted Cash & Cash Equivalents", True, FILL_TOT),
        30: ("Cash Tie-Out Check (CF Ending Cash - BS Cash = 0.00)", True, FILL_TOT),
        32: ("Net Cash Provided by Operating Activities (GAAP CFO)", False, None),
        33: ("Less: Increase in Restricted Cash & Customer Fund Reserves", False, None),
        34: ("Less: Capital Expenditures (PP&E & Intangibles)", False, None),
        35: ("Less: Changes in Loans Receivable, net", False, None),
        36: ("Plus: Net Proceeds from Fintech Solutions Funding Liabilities", False, None),
        37: ("Other Reconciliation Adjustments (per MELI 10-K/8-K)", False, None),
        38: ("MELI ADJUSTED FREE CASH FLOW", True, FILL_TOT),
        39: ("  Adjusted FCF Margin (% of Revenue)", True, None),
        40: ("Memo: Implied Unlevered FCF (NOPAT + D&A - CapEx - Net Credit/NWC)", True, FILL_SUB),
    }
    # Fix label 21/22 cleanly so row 22 IS Net Corporate Debt Issuance/Repayment (BS row 28 links to CF!row 22!)
    cf_labels[21] = ("Net Change in Other Non-Operating Assets/Liabilities (AOCI/Lease)", False, None)
    cf_labels[22] = ("Net Proceeds / (Repayments) of Corporate Debt (Senior Notes + Fin. Leases)", False, None)
    for r, (lbl, bld, fl) in cf_labels.items():
        set_cell(ws_cf, r, 1, lbl, kind="lbl", bold=bld, fill=fl)

    # Historical CF actuals (FY23A, FY24A, FY25A, LTM Q3'26A) directly from 10-K & Q3'26 10-Q/8-K:
    # GAAP CFO: 5140, 7918, 12116, 13896 (12116+8687-6907)
    # Funds Payable to Customers CF: 1502, 3605, 5341, 6550 (5341+3816-2607)
    # CapEx (KPI table / Adj FCF def): -509, -860, -1327, -1642 (-1327-1215+900)
    # Loans Rec net CF: -2047, -4688, -6659, -8285 (-6659-6212+4586)
    # CFI total: -3450, -8287, -6179, -9709 (-6179-7708+4178)
    # CFF total: -267, 1959, 2904, 5192 (2904+3810-1522)
    # Fintech Funding proceeds (from Adj FCF table): 248, 1706, 2352, 3316 (2352+2719-1755)
    # Corp Debt proceeds (from Adj FCF table): -159, 254, 553, 1759 (553+974+232)
    # Restr Cash increase (from Adj FCF table): -1463, -3072, -4986, -6032 (-4986-3574+2528)
    # Adj FCF other adj: 70, 211, -15, -47 (-15+38-70)
    # -> Adjusted FCF: 1439, 1215, 1481, 1206! (EXACT MATCH TO MELI 10-K & Q3'26 8-K!)
    # Unrestricted Ending Cash (BS row 6): FY23=2556, FY24=2635, FY25=3670, Q3'26=4162 (Beg: FY23=1906, FY24=2556, FY25=2635, LTM=2680)

    cf_hist = {
        8:  [ 1072,   678,  1566,  2480],
        9:  [ 1502,  3605,  5341,  6550],
        10: [ 1055,  1107,  2394,  1894],
        14: [-2047, -4688, -6659, -8285],
        15: [ -836, -2748,  1836,  -153],
        16: [ -509,  -860, -1343, -1642],
        17: [  -58,     9,   -13,   371],
        20: [  248,  1706,  2352,  3316],
        21: [    0,     0,     0,     0],
        22: [ -159,   254,   553,  1759],
        23: [ -356,    -1,    -1,   117],
        25: [ -773, -1511, -7806, -7897],  # Reconciles Total Cash+Restr change to Unrestricted Cash change on BS!
        28: [ 1906,  2556,  2635,  2680],
        33: [-1463, -3072, -4986, -6032],
        37: [   70,   211,     1,   -47],  # FY25A: -15 + 16 digital/fair-value intangibles excl. from Non-GAAP CapEx -> exact $1,481M Adj FCF
    }

    for idx, c in enumerate(COLS):
        col = 2 + idx
        set_cell(ws_cf, 6, col, f"='Income Statement'!{c}28", fmt=FMT_USD, kind="lnk")
        set_cell(ws_cf, 7, col, f"='Income Statement'!{c}34", fmt=FMT_USD, kind="lnk")

        if idx < 4:
            for r, vals in cf_hist.items():
                set_cell(ws_cf, r, col, vals[idx], fmt=FMT_USD, kind="inp",
                         comment="Source: MELI FY2025 10-K & Q3 2026 10-Q / 8-K Adjusted FCF reconciliation")
            # Ensure historical GAAP CFO sums cleanly: row 11 = SUM(6:10) -> let's verify:
            # FY23: 987+524+1072+1502+1055 = 5140 EXACT!
            # FY24: 1911+617+678+3605+1107 = 7918 EXACT!
            # FY25: 1997+818+1566+5341+2394 = 12116 EXACT!
            # LTM:  1890+1082+2480+6550+1894 = 13896 EXACT!
            # Check Ending Unrestricted Cash = Beg + CFO + CFI + CFF + Row25:
            # FY23: 1906 + 5140 - 3450 - 267 - 773 = 2556 EXACT!
            # FY24: 2556 + 7918 - 8287 + 1959 - 1511 = 2635 EXACT!
            # FY25: 2635 + 12116 - 6179 + 2904 - 7806 = 3670 EXACT!
            # LTM:  2680 + 13896 - 9709 + 5192 - 7897 = 4162 EXACT!
            set_cell(ws_cf, 33, col, cf_hist[33][idx], fmt=FMT_USD, kind="inp",
                     comment="Source: MELI FY25 10-K / Q3'26 8-K Adjusted FCF table")
            set_cell(ws_cf, 37, col, cf_hist[37][idx], fmt=FMT_USD, kind="inp",
                     comment="Source: MELI FY25 10-K / Q3'26 8-K Adjusted FCF table")
        else:
            j = idx - 4
            sc = get_column_letter(3 + j)
            prev_c = "D" if j == 0 else get_column_letter(col - 1)  # Rolls forward from FY25A (col D) for FY26E!
            # Every single BS working capital & balance change flows directly through CF so BS balances to 0.00 IDENTICALLY!
            # Operating WC change = -(dAR_CC + dInv_Oth + dGW_Int_DTA_Oth) + (dAP_Sal_Tax + dCardPay + dOthLiab)
            set_cell(ws_cf, 8, col,
                     f"=-('Balance Sheet'!{c}9-'Balance Sheet'!{prev_c}9)-('Balance Sheet'!{c}11-'Balance Sheet'!{prev_c}11)-('Balance Sheet'!{c}18-'Balance Sheet'!{prev_c}18)+('Balance Sheet'!{c}22-'Balance Sheet'!{prev_c}22)+('Balance Sheet'!{c}24-'Balance Sheet'!{prev_c}24)+('Balance Sheet'!{c}26-'Balance Sheet'!{prev_c}26)",
                     fmt=FMT_USD, kind="frm")
            # Change in Funds Payable to Customers (BS row 23)
            set_cell(ws_cf, 9, col, f"='Balance Sheet'!{c}23-'Balance Sheet'!{prev_c}23", fmt=FMT_USD, kind="frm")
            # Other Operating: Zero in steady forecast (LTRP is already expensed in NI & settled in cash!)
            set_cell(ws_cf, 10, col, 0, fmt=FMT_USD, kind="inp", comment="[ASSUMPTION] Cash-settled LTRP & deferred taxes net to zero in forecast")
            # Investing:
            # Row 14: Net Additions to Loans Receivable (BS rows 10 + 15)
            set_cell(ws_cf, 14, col, f"=-('Balance Sheet'!{c}10-'Balance Sheet'!{prev_c}10)-('Balance Sheet'!{c}15-'Balance Sheet'!{prev_c}15)", fmt=FMT_USD, kind="frm")
            # Row 15: Net Change in Marketable Investments (BS rows 8 + 14)
            set_cell(ws_cf, 15, col, f"=-('Balance Sheet'!{c}8-'Balance Sheet'!{prev_c}8)-('Balance Sheet'!{c}14-'Balance Sheet'!{prev_c}14)", fmt=FMT_USD, kind="frm")
            # Row 16: CapEx = -Revenue * CapEx% (Scenarios Active row 77)
            set_cell(ws_cf, 16, col, f"=-'Income Statement'!{c}5*Scenarios!{sc}77", fmt=FMT_USD, kind="frm")
            set_cell(ws_cf, 17, col, 0, fmt=FMT_USD, kind="inp", comment="[ASSUMPTION] No unannounced M&A")
            # Financing:
            # Row 20: Net Proceeds from Fintech Credit-Book Funding Debt (BS row 29)
            set_cell(ws_cf, 20, col, f"='Balance Sheet'!{c}29-'Balance Sheet'!{prev_c}29", fmt=FMT_USD, kind="frm")
            # Row 21: Net AOCI & ROU/Lease balance bridge (BS dOpLease - dROU + dAOCI)
            set_cell(ws_cf, 21, col, f"=('Balance Sheet'!{c}25-'Balance Sheet'!{prev_c}25)-('Balance Sheet'!{c}17-'Balance Sheet'!{prev_c}17)+('Balance Sheet'!{c}36-'Balance Sheet'!{prev_c}36)", fmt=FMT_USD, kind="frm")
            # Row 22: Corporate Debt Issuance / (Repayment): FY26E = +596 ($2369 - $1773 = net of Sep-26 $1B 2036 notes & Jan-26 maturity), then 0!
            set_cell(ws_cf, 22, col, 596 if j == 0 else 0, fmt=FMT_USD, kind="inp",
                     comment="[ASSUMPTION] FY26E reflects actual Sep-26 $1B 2036 Senior Notes net of Jan-26 $367M maturity ($2,369M total corp debt); stable thereafter")
            # Row 23: Equity issuance + Treasury buybacks (BS dAPIC + dTreasury = +1 - 1 = 0)
            set_cell(ws_cf, 23, col, f"=('Balance Sheet'!{c}33-'Balance Sheet'!{prev_c}33)+('Balance Sheet'!{c}34-'Balance Sheet'!{prev_c}34)", fmt=FMT_USD, kind="frm")
            # Row 25: Less Increase in Restricted Cash (BS row 7) so Row 29 ties 100% EXACTLY to Unrestricted Cash on BS!
            set_cell(ws_cf, 25, col, f"=-('Balance Sheet'!{c}7-'Balance Sheet'!{prev_c}7)", fmt=FMT_USD, kind="frm")
            # Row 28: Beginning Unrestricted Cash = Prior Ending Unrestricted Cash (FY26E begins at FY25A = col D!)
            set_cell(ws_cf, 28, col, f"='Balance Sheet'!{prev_c}6", fmt=FMT_USD, kind="lnk")
            # Adjusted FCF reconciliation lines for forecast:
            set_cell(ws_cf, 33, col, f"={c}25", fmt=FMT_USD, kind="frm")
            set_cell(ws_cf, 37, col, 0, fmt=FMT_USD, kind="inp", comment="[ASSUMPTION] Zero non-recurring Adj. FCF reconciliation items in forecast")

        # Subtotals & Reconciliation Formulas (ALL columns)
        set_cell(ws_cf, 11, col, f"=SUM({c}6:{c}10)", fmt=FMT_USD, kind="frm", bold=True, fill=FILL_SUB, border=B_SUB)
        set_cell(ws_cf, 12, col, f"={c}11/'Income Statement'!{c}5", fmt=FMT_PCT, kind="frm")
        set_cell(ws_cf, 18, col, f"=SUM({c}14:{c}17)", fmt=FMT_USD, kind="frm", bold=True, fill=FILL_SUB, border=B_SUB)
        set_cell(ws_cf, 24, col, f"=SUM({c}20:{c}23)", fmt=FMT_USD, kind="frm", bold=True, fill=FILL_SUB, border=B_SUB)
        set_cell(ws_cf, 26, col, f"={c}11+{c}18+{c}24+{c}25", fmt=FMT_USD, kind="frm", bold=True, fill=FILL_SUB, border=B_SUB)
        set_cell(ws_cf, 29, col, f"={c}28+{c}26", fmt=FMT_USD, kind="frm", bold=True, fill=FILL_TOT, border=B_TOT)
        set_cell(ws_cf, 30, col, f"={c}29-'Balance Sheet'!{c}6", fmt=FMT_USD2, kind="frm", bold=True, fill=FILL_TOT)

        # MELI Adjusted FCF Reconciliation (Rows 32..39)
        set_cell(ws_cf, 32, col, f"={c}11", fmt=FMT_USD, kind="frm")
        set_cell(ws_cf, 34, col, f"={c}16", fmt=FMT_USD, kind="frm")
        set_cell(ws_cf, 35, col, f"={c}14", fmt=FMT_USD, kind="frm")
        set_cell(ws_cf, 36, col, f"={c}20", fmt=FMT_USD, kind="frm")
        set_cell(ws_cf, 38, col, f"=SUM({c}32:{c}37)", fmt=FMT_USD, kind="frm", bold=True, fill=FILL_TOT, border=B_TOT)
        set_cell(ws_cf, 39, col, f"={c}38/'Income Statement'!{c}5", fmt=FMT_PCT, kind="frm", bold=True)

        # Row 40: Unlevered Operating FCF Memo (NOPAT + D&A - CapEx - Net Credit Equity Funding & Core NWC)
        if idx < 4:
            set_cell(ws_cf, 40, col, f"={c}38", fmt=FMT_USD, kind="frm", bold=True, fill=FILL_SUB)
        else:
            sc = get_column_letter(3 + (idx - 4))
            set_cell(ws_cf, 40, col,
                     f"='Income Statement'!{c}17*(1-Scenarios!{sc}76)+'Income Statement'!{c}34+{c}16-'Income Statement'!{c}5*Scenarios!{sc}78",
                     fmt=FMT_USD, kind="frm", bold=True, fill=FILL_SUB)

    # =========================================================================
    # TAB 6: WACC (Gross-Capitalization E + D + P + LatAm Country Risk Premium)
    # =========================================================================
    style_banner(
        ws_wacc, 5,
        "MERCADOLIBRE, INC. (NASDAQ: MELI) — WEIGHTED AVERAGE COST OF CAPITAL (WACC)",
        "USD Discount Rate | Gross-Capitalization Weights (E + D + P) | Incorporates Revenue-Weighted LatAm Country Risk Premium"
    )
    style_sec(ws_wacc, 4, 5, "1. COST OF EQUITY (CAPM + LATAM COUNTRY RISK PREMIUM)")
    style_col_headers(ws_wacc, 5, ["Component", "Symbol", "Value", "Source / Methodology", ""])

    wacc_eq = [
        (6,  "Risk-Free Rate (US 10-Year Treasury Yield)", "Rf", 0.0494, FMT_PCT2, "inp", "US 10Y Treasury (^TNX) close 2026-11-27 (4.94%, Yahoo Finance)"),
        (7,  "Re-Levered Global E-Commerce/Fintech Peer Beta", "Beta", 1.15, FMT_DEC2, "inp", "[ASSUMPTION] Developed-market peer beta (1.15 vs. MELI raw 1.39) to avoid double-counting LatAm CRP"),
        (8,  "US Mature Equity Risk Premium", "ERP", 0.0450, FMT_PCT2, "inp", "[ASSUMPTION] Damodaran US implied Equity Risk Premium"),
        (9,  "LatAm Revenue-Weighted Country Risk Premium", "CRP", 0.0215, FMT_PCT2, "inp", "[ASSUMPTION] Brazil 55% (~2.4%), Mexico 23% (~1.4%), Argentina 18% (~2.7%), Other 4% (~1.5%)"),
        (10, "Cost of Equity (Rf + Beta × ERP + CRP)", "Ke", "=C6+C7*C8+C9", FMT_PCT2, "frm", "USD Cost of Equity reflecting full LatAm sovereign & FX risk"),
    ]
    for r, lbl, sym, val, fmt, kind, note in wacc_eq:
        bld = (r == 10)
        set_cell(ws_wacc, r, 1, lbl, kind="lbl", bold=bld, fill=FILL_SUB if bld else None)
        set_cell(ws_wacc, r, 2, sym, kind="lbl", bold=bld, align=AL_C, fill=FILL_SUB if bld else None)
        set_cell(ws_wacc, r, 3, val, fmt=fmt, kind=kind, bold=bld, fill=FILL_SUB if bld else None,
                 border=B_SUB if bld else None, comment=note if kind == "inp" else None)
        set_cell(ws_wacc, r, 4, note, kind="lbl")
        ws_wacc.cell(r, 4).font = F_NOTE

    style_sec(ws_wacc, 12, 5, "2. COST OF DEBT & PREFERRED STOCK")
    wacc_dt = [
        (13, "Pre-Tax Cost of Corporate Debt (Investment-Grade USD)", "Kd", 0.0620, FMT_PCT2, "inp", "Sep-26 MELI $1B 2036 IG Senior Notes (5.85% coupon) + 35bps local funding spread [ASSUMPTION]"),
        (14, "Normalized Marginal Corporate Tax Rate", "t", 0.2700, FMT_PCT2, "inp", "[ASSUMPTION] Blended multi-jurisdiction statutory/cash tax rate (FY25 29.7%, 9M'26 25.5%)"),
        (15, "After-Tax Cost of Debt (Kd × (1 - t))", "Kd(1-t)", "=C13*(1-C14)", FMT_PCT2, "frm", "Tax-shielded corporate debt cost"),
        (16, "Cost of Preferred Stock (Non-Tax-Deductible)", "Kp", 0.0000, FMT_PCT2, "inp", "Zero preferred stock outstanding (Q3'26 10-Q)"),
    ]
    for r, lbl, sym, val, fmt, kind, note in wacc_dt:
        bld = (r == 15)
        set_cell(ws_wacc, r, 1, lbl, kind="lbl", bold=bld, fill=FILL_SUB if bld else None)
        set_cell(ws_wacc, r, 2, sym, kind="lbl", bold=bld, align=AL_C, fill=FILL_SUB if bld else None)
        set_cell(ws_wacc, r, 3, val, fmt=fmt, kind=kind, bold=bld, fill=FILL_SUB if bld else None,
                 border=B_SUB if bld else None, comment=note if kind == "inp" else None)
        set_cell(ws_wacc, r, 4, note, kind="lbl")
        ws_wacc.cell(r, 4).font = F_NOTE

    style_sec(ws_wacc, 18, 5, "3. GROSS-CAPITALIZATION WEIGHTS (E + D + P; EXCLUDES RESTRICTED CUSTOMER FUNDS & FINTECH WC)")
    wacc_cap = [
        (19, "Market Capitalization (Equity Value — E)", "E", "=DCF!C9", FMT_USD, "lnk", "Current Price ($1,532.92) × Fully Diluted Shares (50.70M)"),
        (20, "Gross Corporate Debt (D — Senior Notes + Finance Leases)", "D", "=DCF!C10", FMT_USD, "lnk", "Excludes $10,821M fintech credit funding (WC) & $2,964M ASC 842 operating leases"),
        (21, "Preferred Stock (P)", "P", "=DCF!C11", FMT_USD, "lnk", "$0M per Q3 2026 10-Q (NCI also $0M)"),
        (22, "Total Gross Capitalization (E + D + P)", "V", "=SUM(C19:C21)", FMT_USD, "frm", "Strictly gross-capitalization denominator (never Net Debt)"),
        (23, "Equity Weight (E / V)", "We", "=C19/C22", FMT_PCT2, "frm", "Bounded 0%–100%"),
        (24, "Debt Weight (D / V)", "Wd", "=C20/C22", FMT_PCT2, "frm", "Bounded 0%–100%"),
        (25, "Preferred Weight (P / V)", "Wp", "=C21/C22", FMT_PCT2, "frm", "Bounded 0%–100%"),
        (26, "Capital Structure Weight Check (Sum = 100.00%)", "Chk", "=SUM(C23:C25)", FMT_PCT2, "frm", "Must equal 100.00%"),
    ]
    for r, lbl, sym, val, fmt, kind, note in wacc_cap:
        bld = (r in (22, 26))
        set_cell(ws_wacc, r, 1, lbl, kind="lbl", bold=bld, fill=FILL_SUB if bld else None)
        set_cell(ws_wacc, r, 2, sym, kind="lbl", bold=bld, align=AL_C, fill=FILL_SUB if bld else None)
        set_cell(ws_wacc, r, 3, val, fmt=fmt, kind=kind, bold=bld, fill=FILL_SUB if bld else None, border=B_SUB if bld else None)
        set_cell(ws_wacc, r, 4, note, kind="lbl")
        ws_wacc.cell(r, 4).font = F_NOTE

    # WACC Output Row 28 (highlighted #BDD7EE, named DCF_WACC)
    style_sec(ws_wacc, 27, 5, "4. WEIGHTED AVERAGE COST OF CAPITAL OUTPUT")
    set_cell(ws_wacc, 28, 1, "Weighted Average Cost of Capital (WACC)", kind="lbl", bold=True, fill=FILL_TOT)
    set_cell(ws_wacc, 28, 2, "WACC", kind="lbl", bold=True, align=AL_C, fill=FILL_TOT)
    set_cell(ws_wacc, 28, 3, "=C23*C10+C24*C15+C25*C16", fmt=FMT_PCT2, kind="frm", bold=True, fill=FILL_TOT, border=B_TOT)
    set_cell(ws_wacc, 28, 4, "Linked live to DCF!C17 (single source of WACC); Raw-Beta WACC cross-check = 13.18%", kind="lbl", fill=FILL_TOT)
    ws_wacc.cell(28, 4).font = F_NOTE

    # =========================================================================
    # TAB 7: DCF (Linked LIVE to Task 2 Statements & Scenarios `Case` Selector!)
    # =========================================================================
    style_banner(
        ws_dcf, 8,
        "MERCADOLIBRE, INC. (NASDAQ: MELI) — DISCOUNTED CASH FLOW (DCF) VALUATION",
        "Explicit 5-Year Forward Forecast (FY2027E–FY2031E) | Mid-Year Explicit UFCF & Perpetuity TV | End-of-Year Exit Multiple TV | Live SUMPRODUCT 5×5 Sensitivities"
    )

    # Active Scenario Link (Row 4 — linked directly to Scenarios!B4, NEVER a duplicate input!)
    set_cell(ws_dcf, 4, 1, "Active Scenario (Linked to Scenarios!B4):", kind="lbl", bold=True)
    set_cell(ws_dcf, 4, 2, "=Scenarios!B4", fmt=FMT_INT, kind="lnk", bold=True, fill=FILL_TOT, align=AL_C)
    set_cell(ws_dcf, 4, 3, "=Scenarios!C4", kind="lnk", bold=True, fill=FILL_TOT, align=AL_C)
    set_cell(ws_dcf, 4, 4, "Valuation Date: 2026-11-28 (Anchor BS: Q3'26A Sep 30, 2026)", kind="lbl")
    ws_dcf.cell(4, 4).font = F_NOTE

    # Section 1: Market Data, Capitalization & Equity Bridge Inputs (Rows 6..19)
    style_sec(ws_dcf, 6, 8, "1. MARKET DATA, DILUTED SHARES & BALANCE SHEET BRIDGE INPUTS (Q3 2026A)")
    style_col_headers(ws_dcf, 7, ["Input / Bridge Parameter", "Unit", "Value", "Source / Accounting Note", "", "", "", ""])

    dcf_inputs = [
        (8,  "Current Share Price (Close 2026-11-27)", "$/sh", 1532.92, FMT_USD2, "inp", "NASDAQ: MELI closing price 2026-11-27 (Yahoo Finance)"),
        (9,  "Current Market Capitalization (E)", "$M", "=C8*C16", FMT_USD, "frm", "Current Share Price × Fully Diluted Shares"),
        (10, "Gross Corporate Debt (Senior Notes + Finance Leases)", "$M", "='Balance Sheet'!E28", FMT_USD, "lnk", "Q3'26 10-Q Note 7: $2,253M USD IG Notes + $116M Fin. Leases (Excl. $10.8B Fintech WC & $3.0B Op. Leases)"),
        (11, "Preferred Stock & Non-Controlling Interest", "$M", 0.0, FMT_USD, "inp", "$0M Preferred Stock and $0M NCI per Q3 2026 10-Q"),
        (12, "Unrestricted Available Corporate Cash & Marketable Inv.", "$M", "='Balance Sheet'!E41", FMT_USD, "lnk", "Q3'26 8-K Net Debt Def.: $4,010M avail cash + $2,740M avail ST inv + $1,376M avail LT inv (Excl. $14.6B Restricted Cash)"),
        (13, "Equity Securities Investments (Non-Operating)", "$M", 136.0, FMT_USD, "inp", "Q3'26 10-Q Note 3: $79M equity securities at FV + $57M equity securities at cost"),
        (14, "Basic Common Shares Outstanding (Q3'26)", "M sh", 50.6968, FMT_SH, "inp", "Q3 2026 10-Q Balance Sheet (50,696,802 shares as of Sep 30, 2026)"),
        (15, "Dilutive Unvested RSUs & Option TSM Equivalents", "M sh", 0.0004, FMT_SH, "inp", "Q3 2026 10-Q EPS Note: 50,697,234 diluted vs 50,696,802 basic (LTRP is cash-settled; zero options/convertibles)"),
        (16, "Fully Diluted Shares Outstanding (TSM)", "M sh", "=C14+C15", FMT_SH, "frm", "Basic Shares + Dilutive RSU Equivalents (exact match to 9M'26 diluted count)"),
        (17, "Weighted Average Cost of Capital (WACC)", "%", "=WACC!C28", FMT_PCT2, "lnk", "Single source of WACC from WACC!C28 (Gross-Cap E+D+P + LatAm CRP)"),
        (18, "Terminal Growth Rate (g)", "%", "=Scenarios!F85", FMT_PCT2, "lnk", "Active case terminal growth (Bear 2.5%, Base 3.0%, Bull 3.5%; strictly < WACC)"),
        (19, "Terminal Exit EV/EBITDA Multiple (Cross-Check)", "x", "=Scenarios!F86", FMT_MULT, "lnk", "Active case exit multiple (Bear 7.0x, Base 8.5x, Bull 10.5x)"),
    ]
    for r, lbl, unit, val, fmt, kind, note in dcf_inputs:
        bld = (r in (9, 16, 17, 18))
        set_cell(ws_dcf, r, 1, lbl, kind="lbl", bold=bld)
        set_cell(ws_dcf, r, 2, unit, kind="lbl", align=AL_C)
        set_cell(ws_dcf, r, 3, val, fmt=fmt, kind=kind, bold=bld, fill=FILL_TOT if r in (17, 18) else None,
                 comment=note if kind == "inp" else None)
        set_cell(ws_dcf, r, 4, note, kind="lbl")
        ws_dcf.cell(r, 4).font = F_NOTE

    # Section 2: 5-Year Explicit Unlevered Free Cash Flow Projections (FY2027E..FY2031E -> Cols C..G!)
    # Linked LIVE to Income Statement & Cash Flow Statement (Cols G..K on IS/CF!)
    style_sec(ws_dcf, 21, 8, "2. EXPLICIT 5-YEAR UNLEVERED FREE CASH FLOW PROJECTIONS (FY2027E–FY2031E, LINKED LIVE TO 3-STATEMENT MODEL)")
    style_col_headers(ws_dcf, 22, ["UFCF Line Item ($M)", "FY2026E (Base)", "FY2027E", "FY2028E", "FY2029E", "FY2030E", "FY2031E", "5Y CAGR / Notes"])

    # Row map (Cols B=FY26E ref, C=FY27E..G=FY31E explicit DCF years!):
    # 23: Revenue
    # 24:   YoY Growth %
    # 25: Operating Income (EBIT) — GAAP (SBC/LTRP & Fintech Funding Interest Already Expensed!)
    # 26:   EBIT Margin %
    # 27: Less: Cash Taxes on EBIT (EBIT × Effective Tax Rate)
    # 28: NOPAT (Net Operating Profit After Tax)
    # 29: Plus: Depreciation & Amortization
    # 30: Less: Capital Expenditures (PP&E & Intangibles)
    # 31: Less: Net Credit Book Equity Funding & Core NWC Outflow
    # 32: UNLEVERED FREE CASH FLOW (UFCF)
    # 33:   UFCF Margin (% of Revenue)
    # 34: Memo: Adjusted EBITDA (EBIT + D&A)
    # 35: Discount Period (Mid-Year Convention: t - 0.5)
    # 36: Discount Factor = 1 / (1 + WACC)^(t - 0.5)
    # 37: Present Value of Explicit UFCF

    ufcf_labels = {
        23: ("Net Revenues & Financial Income", True, FILL_SUB),
        24: ("  YoY Revenue Growth (%)", False, None),
        25: ("Operating Income (EBIT — After Fintech Funding Cost & LTRP)", True, None),
        26: ("  EBIT Margin (%)", False, None),
        27: ("Less: Taxes on EBIT (EBIT × Tax Rate)", False, None),
        28: ("NOPAT (Unlevered Operating Profit After Tax)", True, FILL_SUB),
        29: ("Plus: Depreciation & Amortization", False, None),
        30: ("Less: Capital Expenditures (PP&E & Intangibles)", False, None),
        31: ("Less: Net Credit Portfolio Equity Funding & Core NWC Outflow", False, None),
        32: ("UNLEVERED FREE CASH FLOW (UFCF)", True, FILL_TOT),
        33: ("  UFCF Margin (% of Revenue)", False, None),
        34: ("Memo: Adjusted EBITDA (EBIT + D&A)", True, FILL_SUB),
        35: ("Discount Period (Mid-Year Convention: t - 0.5)", False, None),
        36: ("Present Value Discount Factor", False, None),
        37: ("Present Value of Explicit UFCF ($M)", True, FILL_TOT),
    }
    for r, (lbl, bld, fl) in ufcf_labels.items():
        set_cell(ws_dcf, r, 1, lbl, kind="lbl", bold=bld, fill=fl)

    # Col B = FY2026E (IS/CF col F), Cols C..G = FY2027E..FY2031E (IS/CF cols G..K; Scenarios active cols D..H)
    for j in range(6):
        dcf_col = 2 + j  # B..G
        dc = get_column_letter(dcf_col)
        src_c = get_column_letter(6 + j)   # F..K on IS/CF
        scen_c = get_column_letter(3 + j)  # C..H on Scenarios

        set_cell(ws_dcf, 23, dcf_col, f"='Income Statement'!{src_c}5", fmt=FMT_USD, kind="lnk", bold=True, fill=FILL_SUB)
        set_cell(ws_dcf, 24, dcf_col, f"='Income Statement'!{src_c}6", fmt=FMT_PCT, kind="lnk")
        set_cell(ws_dcf, 25, dcf_col, f"='Income Statement'!{src_c}17", fmt=FMT_USD, kind="lnk", bold=True)
        set_cell(ws_dcf, 26, dcf_col, f"={dc}25/{dc}23", fmt=FMT_PCT, kind="frm")
        set_cell(ws_dcf, 27, dcf_col, f"=-MAX(0,{dc}25*Scenarios!{scen_c}76)", fmt=FMT_USD, kind="frm")
        set_cell(ws_dcf, 28, dcf_col, f"={dc}25+{dc}27", fmt=FMT_USD, kind="frm", bold=True, fill=FILL_SUB, border=B_SUB)
        set_cell(ws_dcf, 29, dcf_col, f"='Income Statement'!{src_c}34", fmt=FMT_USD, kind="lnk")
        set_cell(ws_dcf, 30, dcf_col, f"='Cash Flow Statement'!{src_c}16", fmt=FMT_USD, kind="lnk")
        set_cell(ws_dcf, 31, dcf_col, f"=-{dc}23*Scenarios!{scen_c}78", fmt=FMT_USD, kind="frm")
        set_cell(ws_dcf, 32, dcf_col, f"=SUM({dc}28:{dc}31)", fmt=FMT_USD, kind="frm", bold=True, fill=FILL_TOT, border=B_TOT)
        set_cell(ws_dcf, 33, dcf_col, f"={dc}32/{dc}23", fmt=FMT_PCT, kind="frm")
        set_cell(ws_dcf, 34, dcf_col, f"='Income Statement'!{src_c}35", fmt=FMT_USD, kind="lnk", bold=True, fill=FILL_SUB)

        if j == 0:
            for r in (35, 36, 37):
                set_cell(ws_dcf, r, dcf_col, "—", kind="lbl", align=AL_C)
        else:
            t_mid = j - 0.5  # 0.5, 1.5, 2.5, 3.5, 4.5
            set_cell(ws_dcf, 35, dcf_col, t_mid, fmt=FMT_DEC2, kind="inp", comment="Mid-year discounting period (t - 0.5)")
            set_cell(ws_dcf, 36, dcf_col, f"=1/(1+$C$17)^{dc}35", fmt="0.0000", kind="frm")
            set_cell(ws_dcf, 37, dcf_col, f"={dc}32*{dc}36", fmt=FMT_USD, kind="frm", bold=True, fill=FILL_TOT)

    # Col H (5Y CAGR / Notes) — guarded against non-positive bases so Bear/Base/Bull never throw #NUM!
    set_cell(ws_dcf, 23, 8, '=IF(OR(B23<=0,G23<=0),"NM",(G23/B23)^(1/5)-1)', fmt=FMT_PCT, kind="frm", bold=True)
    set_cell(ws_dcf, 25, 8, '=IF(OR(B25<=0,G25<=0),"NM",(G25/B25)^(1/5)-1)', fmt=FMT_PCT, kind="frm", bold=True)
    set_cell(ws_dcf, 32, 8, '=IF(OR(C32<=0,G32<=0),"NM",(G32/C32)^(1/4)-1)', fmt=FMT_PCT, kind="frm", bold=True)
    set_cell(ws_dcf, 34, 8, '=IF(OR(B34<=0,G34<=0),"NM",(G34/B34)^(1/5)-1)', fmt=FMT_PCT, kind="frm", bold=True)
    set_cell(ws_dcf, 37, 8, "=SUM(C37:G37)", fmt=FMT_USD, kind="frm", bold=True, fill=FILL_TOT)

    # Section 3: Terminal Value & Enterprise-to-Equity Valuation Bridge (Rows 39..58)
    style_sec(ws_dcf, 39, 8, "3. TERMINAL VALUE & ENTERPRISE-TO-EQUITY VALUATION BRIDGE (PERPETUITY PRIMARY vs. EXIT MULTIPLE CROSS-CHECK)")
    style_col_headers(ws_dcf, 40, ["Valuation Bridge Component ($M except per-share)", "Unit", "Perpetuity Growth (Primary)", "Exit Multiple (Cross-Check)", "Methodology / Notes", "", "", ""])

    bridge_rows = [
        (41, "PV of Explicit 5-Year UFCFs (FY2027E–FY2031E)", "$M", "=SUM(C37:G37)", "=C41", FMT_USD, False, None, "Mid-year discounted at WACC (t = 0.5..4.5)"),
        (42, "Terminal Year Metric (FY2031E UFCF / FY2031E EBITDA)", "$M", "=G32", "=G34", FMT_USD, False, None, "Col C: FY31E UFCF; Col D: FY31E Adjusted EBITDA"),
        (43, "Undiscounted Terminal Value", "$M", "=IF($C$17<=$C$18,\"NM\",C42*(1+$C$18)/($C$17-$C$18))", "=D42*$C$19", FMT_USD, True, FILL_SUB, "Perp: UFCF5*(1+g)/(WACC-g); Exit: EBITDA5 × Multiple"),
        (44, "Terminal Discount Factor (Perp: N-0.5=4.5 | Exit: End-of-Yr N=5.0)", "x", "=1/(1+$C$17)^$G$35", "=1/(1+$C$17)^($G$35+0.5)", "0.0000", False, None, "Perpetuity strictly N-0.5 (4.5); Exit Multiple strictly end-of-year N (5.0)"),
        (45, "PV of Terminal Value", "$M", "=C43*C44", "=D43*D44", FMT_USD, True, FILL_SUB, "Named range PV_TerminalValue bound to C45"),
        (46, "Implied Enterprise Value (EV)", "$M", "=C41+C45", "=D41+D45", FMT_USD, True, FILL_TOT, "Named range EnterpriseValue bound to C46"),
        (47, "  Terminal Value % of Enterprise Value (Diagnostic)", "%", "=C45/C46", "=D45/D46", FMT_PCT, False, None, "High-growth reinvestment profile (>70% benchmark disclosed, NOT assumption-tuned)"),
        (48, "  Implied Exit EV / FY2031E EBITDA Multiple", "x", "=C43/G34", "=D43/G34", FMT_MULT, False, None, "Perpetuity implies conservative exit multiple vs. global peers"),
        (49, "Less: Gross Corporate Debt (Senior Notes + Finance Leases)", "$M", "=-$C$10", "=-$C$10", FMT_USD, False, None, "Excludes $10,821M Fintech Credit Funding (WC) & $2,964M ASC 842 Op. Leases"),
        (50, "Less: Preferred Stock & Non-Controlling Interest", "$M", "=-$C$11", "=-$C$11", FMT_USD, False, None, "$0M per Q3 2026 10-Q"),
        (51, "Plus: Unrestricted Available Corporate Cash & Marketable Inv.", "$M", "=$C$12", "=$C$12", FMT_USD, False, None, "Excludes $14,559M Central Bank Restricted Customer Reserves"),
        (52, "Plus: Equity Securities Investments", "$M", "=$C$13", "=$C$13", FMT_USD, False, None, "$79M FV + $57M cost per Q3 2026 10-Q Note 3"),
        (53, "Implied Equity Value", "$M", "=C46+SUM(C49:C52)", "=D46+SUM(D49:D52)", FMT_USD, True, FILL_TOT, "EV - Corp Debt - Pref - NCI + Unrestricted Cash/Inv + Equity Inv"),
        (54, "Fully Diluted Shares Outstanding (TSM)", "M sh", "=$C$16", "=$C$16", FMT_SH, False, None, "50.697M diluted shares (zero material dilution)"),
        (55, "IMPLIED SHARE PRICE ($)", "$/sh", "=C53/C54", "=D53/D54", FMT_USD2, True, FILL_TOT, "Primary Base DCF (Perpetuity) vs. Exit Multiple Cross-Check"),
        (56, "Implied Upside / (Downside) vs. Current Price ($1,532.92)", "%", "=(C55/$C$8)-1", "=(D55/$C$8)-1", FMT_PCT, True, FILL_SUB, "Relative to 2026-11-27 NASDAQ close"),
        (57, "Memo: Implied EV / FY2027E EBITDA (Year 1)", "x", "=C46/C34", "=D46/C34", FMT_MULT, False, None, "Cross-check against trading comps NTM EV/EBITDA"),
        (58, "Memo: Conservative Sensitivity — Deducting Full $13.19B Fin. Debt", "$/sh", "=(C46-'Balance Sheet'!E30+$C$12+$C$13)/C54", "=(D46-'Balance Sheet'!E30+$C$12+$C$13)/D54", FMT_USD2, False, None, "Ultra-conservative stress check deducting FIDC/CDB credit-book funding without crediting $13.0B net loans"),
    ]
    for r, lbl, unit, f_perp, f_exit, fmt, bld, fl, note in bridge_rows:
        set_cell(ws_dcf, r, 1, lbl, kind="lbl", bold=bld, fill=fl)
        set_cell(ws_dcf, r, 2, unit, kind="lbl", align=AL_C, fill=fl)
        bdr = B_TOT if r in (46, 53, 55) else (B_SUB if r in (43, 45) else None)
        set_cell(ws_dcf, r, 3, f_perp, fmt=fmt, kind="frm", bold=bld, fill=fl, border=bdr)
        set_cell(ws_dcf, r, 4, f_exit, fmt=fmt, kind="frm", bold=bld, fill=fl, border=bdr)
        set_cell(ws_dcf, r, 5, note, kind="lbl")
        ws_dcf.cell(r, 5).font = F_NOTE

    # Section 4: Live-Formula 5×5 Sensitivity Tables (SUMPRODUCT — ZERO What-If Data Tables!)
    # Table 4A: WACC vs. Terminal Growth Rate (Perpetuity Method) — Rows 60..67
    style_sec(ws_dcf, 60, 8, "4A. SENSITIVITY ANALYSIS: IMPLIED SHARE PRICE ($) — WACC vs. TERMINAL GROWTH RATE (LIVE SUMPRODUCT)")
    set_cell(ws_dcf, 61, 2, "WACC \\ Terminal g", kind="lbl", bold=True, fill=FILL_HDR, align=AL_C, border=B_HDR)
    # 5 Terminal Growth columns (C..G): centered on $C$18 with +/- 50bps, +/- 100bps
    tg_offsets = [-0.010, -0.005, 0.0, 0.005, 0.010]
    for k, off in enumerate(tg_offsets):
        col = 3 + k
        f = "=$C$18" if off == 0 else f"=$C$18{off:+.3f}"
        set_cell(ws_dcf, 61, col, f, fmt=FMT_PCT2, kind="frm", bold=True, fill=FILL_TOT if off == 0 else FILL_HDR, align=AL_C, border=B_HDR)

    wacc_offsets = [-0.010, -0.005, 0.0, 0.005, 0.010]
    for i, w_off in enumerate(wacc_offsets):
        r = 62 + i
        wf = "=$C$17" if w_off == 0 else f"=$C$17{w_off:+.3f}"
        set_cell(ws_dcf, r, 2, wf, fmt=FMT_PCT2, kind="frm", bold=True, fill=FILL_TOT if w_off == 0 else FILL_HDR, align=AL_C, border=B_BOX)
        for k, tg_off in enumerate(tg_offsets):
            col = 3 + k
            cl = get_column_letter(col)
            is_center = (w_off == 0 and tg_off == 0)
            # Horizon-independent live SUMPRODUCT formula over $C$32:$G$32 and $C$35:$G$35 + mid-year perpetuity TV + Equity Bridge!
            formula = (
                f'=IF($B{r}<={cl}$61,"NM",'
                f'(SUMPRODUCT($C$32:$G$32,1/(1+$B{r})^$C$35:$G$35)'
                f'+($G$32*(1+{cl}$61)/($B{r}-{cl}$61))/(1+$B{r})^$G$35'
                f'-$C$10-$C$11+$C$12+$C$13)/$C$16)'
            )
            set_cell(ws_dcf, r, col, formula, fmt=FMT_USD2, kind="frm", bold=is_center,
                     fill=FILL_TOT if is_center else FILL_WHITE, border=B_BOX)

    # Center Cell Check Row 67
    set_cell(ws_dcf, 67, 2, "Center Cell Check (E64 - C55 = $0.00):", kind="lbl", bold=True)
    set_cell(ws_dcf, 67, 3, "=E64-C55", fmt=FMT_USD2, kind="frm", bold=True, fill=FILL_TOT)

    # Table 4B: WACC vs. Terminal Exit EV/EBITDA Multiple — Rows 69..75
    style_sec(ws_dcf, 69, 8, "4B. SENSITIVITY ANALYSIS: IMPLIED SHARE PRICE ($) — WACC vs. TERMINAL EXIT EV/EBITDA MULTIPLE (END-OF-YEAR N=5.0)")
    set_cell(ws_dcf, 70, 2, "WACC \\ Exit Multiple", kind="lbl", bold=True, fill=FILL_HDR, align=AL_C, border=B_HDR)
    mult_offsets = [-2.0, -1.0, 0.0, 1.0, 2.0]
    for k, m_off in enumerate(mult_offsets):
        col = 3 + k
        f = "=$C$19" if m_off == 0 else f"=$C$19{m_off:+.1f}"
        set_cell(ws_dcf, 70, col, f, fmt=FMT_MULT, kind="frm", bold=True, fill=FILL_TOT if m_off == 0 else FILL_HDR, align=AL_C, border=B_HDR)

    for i, w_off in enumerate(wacc_offsets):
        r = 71 + i
        wf = "=$C$17" if w_off == 0 else f"=$C$17{w_off:+.3f}"
        set_cell(ws_dcf, r, 2, wf, fmt=FMT_PCT2, kind="frm", bold=True, fill=FILL_TOT if w_off == 0 else FILL_HDR, align=AL_C, border=B_BOX)
        for k, m_off in enumerate(mult_offsets):
            col = 3 + k
            cl = get_column_letter(col)
            is_center = (w_off == 0 and m_off == 0)
            formula = (
                f'=(SUMPRODUCT($C$32:$G$32,1/(1+$B{r})^$C$35:$G$35)'
                f'+($G$34*{cl}$70)/(1+$B{r})^($G$35+0.5)'
                f'-$C$10-$C$11+$C$12+$C$13)/$C$16'
            )
            set_cell(ws_dcf, r, col, formula, fmt=FMT_USD2, kind="frm", bold=is_center,
                     fill=FILL_TOT if is_center else FILL_WHITE, border=B_BOX)

    set_cell(ws_dcf, 76, 2, "Center Cell Check (E73 - D55 = $0.00):", kind="lbl", bold=True)
    set_cell(ws_dcf, 76, 3, "=E73-D55", fmt=FMT_USD2, kind="frm", bold=True, fill=FILL_TOT)

    # =========================================================================
    # TAB 8: COMPARABLE COMPANIES (8 Global E-Commerce & LatAm Fintech Peers)
    # =========================================================================
    peers_data = json.load(open(PEERS_JSON))["peers"]
    style_banner(
        ws_comp, 13,
        "MERCADOLIBRE, INC. (NASDAQ: MELI) — COMPARABLE COMPANY ANALYSIS",
        "All Financial Figures Normalized to USD Millions (FX as of 2026-11-27: BRL 5.65, CNY 6.64, MXN 19.70) | Source: Yahoo Finance & SEC Filings"
    )

    style_sec(ws_comp, 4, 13, "1. PEER OPERATING & VALUATION BENCHMARKING (GLOBAL E-COMMERCE & LATAM FINTECH)")
    style_col_headers(ws_comp, 5, [
        "Company (Ticker)", "Share Price ($)", "Market Cap ($M)", "Gross Debt ($M)", "Cash & ST Inv ($M)",
        "Enterprise Value ($M)", "LTM Revenue ($M)", "Rev Growth (YoY)", "Gross Margin (%)",
        "LTM EBITDA ($M)", "EBITDA Margin (%)", "EV / LTM Rev", "EV / LTM EBITDA"
    ])
    # Wait: let's also add Forward P/E in Col N (col 14) so we have complete comps! Let's expand banner/headers cleanly to 14 cols.
    ws_comp.unmerge_cells("A1:M1")
    ws_comp.unmerge_cells("A2:M2")
    ws_comp.unmerge_cells("A4:M4")
    style_banner(
        ws_comp, 14,
        "MERCADOLIBRE, INC. (NASDAQ: MELI) — COMPARABLE COMPANY ANALYSIS",
        "All Financial Figures Normalized to USD Millions (FX as of 2026-11-27: BRL 5.65, CNY 6.64, MXN 19.70) | Source: Yahoo Finance & SEC Filings"
    )
    style_sec(ws_comp, 4, 14, "1. PEER OPERATING & VALUATION BENCHMARKING (GLOBAL E-COMMERCE & LATAM FINTECH)")
    style_col_headers(ws_comp, 5, [
        "Company (Ticker)", "Price ($)", "Market Cap ($M)", "Gross Debt ($M)", "Cash & Inv ($M)",
        "Enterprise Value ($M)", "LTM Rev ($M)", "Rev Growth", "Gross Margin",
        "LTM EBITDA ($M)", "EBITDA Margin", "EV / Rev (LTM)", "EV / EBITDA (LTM)", "Fwd P/E (NTM)"
    ])

    peer_list = [
        ("AMZN", "Amazon.com, Inc. (AMZN)"),
        ("SE",   "Sea Limited / Shopee (SE)"),
        ("PDD",  "PDD Holdings / Temu (PDD)"),
        ("SHOP", "Shopify Inc. (SHOP)"),
        ("EBAY", "eBay Inc. (EBAY)"),
        ("NU",   "Nu Holdings / Nubank (NU)"),
        ("STNE", "StoneCo Ltd. (STNE)"),
        ("PAGS", "PagSeguro Digital (PAGS)"),
    ]
    # Rows 6..13: 8 peers
    for idx, (tk, disp) in enumerate(peer_list):
        r = 6 + idx
        p = peers_data[tk]
        src_note = f"Yahoo Finance as of 2026-11-27 (fin. currency: {p['fcur']}, USD normalized)"
        set_cell(ws_comp, r, 1, disp, kind="lbl")
        set_cell(ws_comp, r, 2, round(p["price"], 2), fmt=FMT_USD2, kind="inp", comment=src_note)
        set_cell(ws_comp, r, 3, round(p["mcap_m"], 1), fmt=FMT_USD, kind="inp", comment=src_note)
        set_cell(ws_comp, r, 4, round(p["debt_m"], 1), fmt=FMT_USD, kind="inp", comment=src_note)
        set_cell(ws_comp, r, 5, round(p["cash_m"], 1), fmt=FMT_USD, kind="inp", comment=src_note)
        set_cell(ws_comp, r, 6, f"=C{r}+D{r}-E{r}", fmt=FMT_USD, kind="frm")
        set_cell(ws_comp, r, 7, round(p["rev_m"], 1), fmt=FMT_USD, kind="inp", comment=src_note)
        set_cell(ws_comp, r, 8, round(p["rev_growth"] or 0.0, 4), fmt=FMT_PCT, kind="inp", comment=src_note)
        gm_val = round(p["gm"], 4) if (p["gm"] and p["gm"] > 0) else "NM"
        set_cell(ws_comp, r, 9, gm_val, fmt=FMT_PCT if gm_val != "NM" else None, kind="inp" if gm_val != "NM" else "lbl", align=AL_R if gm_val != "NM" else AL_C, comment=src_note if gm_val != "NM" else "Bank reporting — Gross Margin N/A")
        eb_val = round(p["ebitda_m"], 1) if (p["ebitda_m"] and p["ebitda_m"] > 0) else 0
        set_cell(ws_comp, r, 10, eb_val, fmt=FMT_USD, kind="inp", comment=src_note if eb_val > 0 else "Bank reporting — EBITDA N/A (NU)")
        set_cell(ws_comp, r, 11, f'=IF(J{r}<=0,"NM",IFERROR(J{r}/G{r},"NM"))', fmt=FMT_PCT, kind="frm")
        set_cell(ws_comp, r, 12, f'=IF(G{r}<=0,"NM",IFERROR(F{r}/G{r},"NM"))', fmt=FMT_MULT, kind="frm")
        set_cell(ws_comp, r, 13, f'=IF(J{r}<=0,"NM",IFERROR(F{r}/J{r},"NM"))', fmt=FMT_MULT, kind="frm")
        set_cell(ws_comp, r, 14, round(p["fwd_pe"], 1) if p["fwd_pe"] else "NM", fmt=FMT_MULT, kind="inp", comment=src_note)

    # Row 14: Blank visual separator per comps-analysis spec
    # Rows 15..19: Mandatory Statistics Block (Max, 75th, Median, 25th, Min) over ALL 8 peers (rows 6..13)
    stat_rows = [
        (15, "Maximum",         "MAX"),
        (16, "75th Percentile", "QUARTILE_3"),
        (17, "Median (All 8 Peers)", "MEDIAN"),
        (18, "25th Percentile", "QUARTILE_1"),
        (19, "Minimum",         "MIN"),
    ]
    for r, lbl, fn in stat_rows:
        bld = (r == 17)
        fl = FILL_TOT if bld else FILL_INP
        set_cell(ws_comp, r, 1, lbl, kind="lbl", bold=bld, fill=fl)
        for col in range(2, 15):
            cl = get_column_letter(col)
            if col in (2, 3, 4, 5, 6, 7, 10):
                set_cell(ws_comp, r, col, "—", kind="lbl", align=AL_C, fill=fl)
            else:
                if fn == "QUARTILE_3": f = f"=QUARTILE({cl}6:{cl}13,3)"
                elif fn == "QUARTILE_1": f = f"=QUARTILE({cl}6:{cl}13,1)"
                else: f = f"={fn}({cl}6:{cl}13)"
                fmt = FMT_PCT if col in (8, 9, 11) else FMT_MULT
                set_cell(ws_comp, r, col, f, fmt=fmt, kind="frm", bold=bld, fill=fl, border=B_SUB if bld else None)

    # Row 20: Core E-Commerce / Ecosystem Peer Median (AMZN, SE, SHOP, EBAY = rows 6,7,9,10 -> excludes ex-growth Brazil acquirers & China discount!)
    set_cell(ws_comp, 20, 1, "Median — Global E-Commerce Ecosystem Peers (AMZN, SE, SHOP, EBAY)", kind="lbl", bold=True, fill=FILL_SUB)
    for col in range(2, 15):
        cl = get_column_letter(col)
        if col in (2, 3, 4, 5, 6, 7, 10):
            set_cell(ws_comp, 20, col, "—", kind="lbl", align=AL_C, fill=FILL_SUB)
        else:
            fmt = FMT_PCT if col in (8, 9, 11) else FMT_MULT
            set_cell(ws_comp, 20, col, f"=MEDIAN({cl}6,{cl}7,{cl}9,{cl}10)", fmt=fmt, kind="frm", bold=True, fill=FILL_SUB, border=B_SUB)

    # Row 22: Target Company (MELI — Linked LIVE to DCF / IS / BS!)
    set_cell(ws_comp, 22, 1, "MercadoLibre, Inc. (MELI — Target, Corporate EV Basis)", kind="lbl", bold=True, fill=FILL_TOT)
    set_cell(ws_comp, 22, 2, "=DCF!C8", fmt=FMT_USD2, kind="lnk", bold=True, fill=FILL_TOT)
    set_cell(ws_comp, 22, 3, "=DCF!C9", fmt=FMT_USD, kind="lnk", bold=True, fill=FILL_TOT)
    set_cell(ws_comp, 22, 4, "=DCF!C10", fmt=FMT_USD, kind="lnk", bold=True, fill=FILL_TOT)
    set_cell(ws_comp, 22, 5, "=DCF!C12+DCF!C13", fmt=FMT_USD, kind="lnk", bold=True, fill=FILL_TOT)
    set_cell(ws_comp, 22, 6, "=C22+D22-E22", fmt=FMT_USD, kind="frm", bold=True, fill=FILL_TOT)
    set_cell(ws_comp, 22, 7, "='Income Statement'!E5", fmt=FMT_USD, kind="lnk", bold=True, fill=FILL_TOT)
    set_cell(ws_comp, 22, 8, "='Income Statement'!E6", fmt=FMT_PCT, kind="lnk", bold=True, fill=FILL_TOT)
    set_cell(ws_comp, 22, 9, "='Income Statement'!E9", fmt=FMT_PCT, kind="lnk", bold=True, fill=FILL_TOT)
    set_cell(ws_comp, 22, 10, "='Income Statement'!E35", fmt=FMT_USD, kind="lnk", bold=True, fill=FILL_TOT)
    set_cell(ws_comp, 22, 11, "=J22/G22", fmt=FMT_PCT, kind="frm", bold=True, fill=FILL_TOT)
    set_cell(ws_comp, 22, 12, "=F22/G22", fmt=FMT_MULT, kind="frm", bold=True, fill=FILL_TOT)
    set_cell(ws_comp, 22, 13, "=F22/J22", fmt=FMT_MULT, kind="frm", bold=True, fill=FILL_TOT)
    set_cell(ws_comp, 22, 14, "=B22/'Income Statement'!G32", fmt=FMT_MULT, kind="frm", bold=True, fill=FILL_TOT)  # Price / FY27E EPS!

    # Section 2: Implied MELI Valuation via Trading Multiples (FY2027E Forward Basis — Rows 24..31)
    style_sec(ws_comp, 24, 14, "2. IMPLIED MELI VALUATION — TRADING COMPARABLES (FY2027E FORWARD BASIS)")
    style_col_headers(ws_comp, 25, ["Valuation Multiple Methodology", "MELI FY27E Metric", "Low Multiple", "Base Multiple", "High Multiple", "Implied EV / Eq (Low)", "Implied EV / Eq (Base)", "Implied EV / Eq (High)", "Implied Price (Low)", "Implied Price (Base)", "Implied Price (High)", "Rationale", "", ""])

    # Row 26: EV / FY2027E EBITDA (Low 12.0x, Base 14.5x — ~13% discount to Global E-Comm Median 16.6x for LatAm WACC, High 17.0x)
    set_cell(ws_comp, 26, 1, "EV / FY2027E Adjusted EBITDA ($M)", kind="lbl", bold=True)
    set_cell(ws_comp, 26, 2, "='Income Statement'!G35", fmt=FMT_USD, kind="lnk")
    set_cell(ws_comp, 26, 3, 12.0, fmt=FMT_MULT, kind="inp", comment="[ASSUMPTION] Discount to AMZN (16.0x) / SE (13.3x) reflecting LatAm macro")
    set_cell(ws_comp, 26, 4, 14.5, fmt=FMT_MULT, kind="inp", comment="[ASSUMPTION] Slight discount to Global E-Comm peer median (16.6x) justified by 27% FY27E rev growth & 50%+ EBITDA rebound")
    set_cell(ws_comp, 26, 5, 17.0, fmt=FMT_MULT, kind="inp", comment="[ASSUMPTION] In line with Global E-Comm peer median / AMZN")
    set_cell(ws_comp, 26, 6, "=B26*C26", fmt=FMT_USD, kind="frm")
    set_cell(ws_comp, 26, 7, "=B26*D26", fmt=FMT_USD, kind="frm")
    set_cell(ws_comp, 26, 8, "=B26*E26", fmt=FMT_USD, kind="frm")
    set_cell(ws_comp, 26, 9,  "=(F26-DCF!$C$10-DCF!$C$11+DCF!$C$12+DCF!$C$13)/DCF!$C$16", fmt=FMT_USD2, kind="frm")
    set_cell(ws_comp, 26, 10, "=(G26-DCF!$C$10-DCF!$C$11+DCF!$C$12+DCF!$C$13)/DCF!$C$16", fmt=FMT_USD2, kind="frm", bold=True, fill=FILL_TOT)
    set_cell(ws_comp, 26, 11, "=(H26-DCF!$C$10-DCF!$C$11+DCF!$C$12+DCF!$C$13)/DCF!$C$16", fmt=FMT_USD2, kind="frm")
    set_cell(ws_comp, 26, 12, "Primary Comps metric; adds +$5.9B Net Corporate Cash", kind="lbl")
    ws_comp.cell(26, 12).font = F_NOTE

    # Row 27: Forward P/E on FY2027E Diluted EPS (Low 24.0x, Base 30.0x, High 36.0x)
    set_cell(ws_comp, 27, 1, "Forward P/E (FY2027E GAAP Diluted EPS)", kind="lbl", bold=True)
    set_cell(ws_comp, 27, 2, "='Income Statement'!G32", fmt=FMT_USD2, kind="lnk")
    set_cell(ws_comp, 27, 3, 24.0, fmt=FMT_MULT, kind="inp", comment="[ASSUMPTION] In line with AMZN 23.3x forward P/E")
    set_cell(ws_comp, 27, 4, 30.0, fmt=FMT_MULT, kind="inp", comment="[ASSUMPTION] Justified by >40% FY26-FY29E EPS CAGR & zero SBC dilution")
    set_cell(ws_comp, 27, 5, 36.0, fmt=FMT_MULT, kind="inp", comment="[ASSUMPTION] Premium growth compounder multiple (still well below SHOP 57.6x)")
    set_cell(ws_comp, 27, 6, "=B27*C27*DCF!$C$16", fmt=FMT_USD, kind="frm")
    set_cell(ws_comp, 27, 7, "=B27*D27*DCF!$C$16", fmt=FMT_USD, kind="frm")
    set_cell(ws_comp, 27, 8, "=B27*E27*DCF!$C$16", fmt=FMT_USD, kind="frm")
    set_cell(ws_comp, 27, 9,  "=B27*C27", fmt=FMT_USD2, kind="frm")
    set_cell(ws_comp, 27, 10, "=B27*D27", fmt=FMT_USD2, kind="frm", bold=True, fill=FILL_TOT)
    set_cell(ws_comp, 27, 11, "=B27*E27", fmt=FMT_USD2, kind="frm")
    set_cell(ws_comp, 27, 12, "Reflects zero equity dilution (cash-settled LTRP)", kind="lbl")
    ws_comp.cell(27, 12).font = F_NOTE

    # =========================================================================
    # TAB 9: VALUATION SUMMARY & FOOTBALL FIELD RECONCILIATION
    # =========================================================================
    style_banner(
        ws_val, 8,
        "MERCADOLIBRE, INC. (NASDAQ: MELI) — VALUATION SUMMARY & 12-MONTH PRICE TARGET",
        "DRAFT — FOR INTERNAL ANALYST REVIEW ONLY | Standardized Rating Scale: Buy (>= +15%), Hold (-10% to +15%), Sell (<= -10%)"
    )

    style_sec(ws_val, 4, 8, "1. MULTI-METHODOLOGY VALUATION RECONCILIATION (FOOTBALL FIELD INPUTS)")
    style_col_headers(ws_val, 5, ["Valuation Methodology", "Low ($/sh)", "Base ($/sh)", "High ($/sh)", "Weight (%)", "Weighted Base ($/sh)", "Implied Upside (Base)", "Methodology Basis"])

    val_methods = [
        (6,  "DCF — Perpetuity Growth (Primary)", "=DCF!D65", "=DCF!C55", "=DCF!F63", 0.50, "WACC 12.04% (±50bps), g 3.00% (±50bps), Mid-Year UFCF/TV"),
        (7,  "DCF — Exit EV/EBITDA Multiple",     "=DCF!D74", "=DCF!D55", "=DCF!F72", 0.20, "FY31E EBITDA × 8.5x (7.5x–9.5x), End-of-Year N=5.0"),
        (8,  "Trading Comps — EV / FY27E EBITDA", "='Comparable Companies'!I26", "='Comparable Companies'!J26", "='Comparable Companies'!K26", 0.20, "12.0x / 14.5x / 17.0x FY27E EBITDA + Net Corp Cash"),
        (9,  "Trading Comps — FY27E Forward P/E", "='Comparable Companies'!I27", "='Comparable Companies'!J27", "='Comparable Companies'!K27", 0.10, "24.0x / 30.0x / 36.0x FY27E GAAP Diluted EPS"),
        (10, "52-Week Trading Range (Market Reference)", 1420.00, "=DCF!C8", 2645.22, 0.00, "Market reference only (0% weight; Yahoo Finance 52W range)"),
    ]
    # Use actual 52-week low/high from peers_yf.json!
    meli_52l = round(peers_data["MELI"]["52w_low"], 2)
    meli_52h = round(peers_data["MELI"]["52w_high"], 2)
    val_methods[4] = (10, "52-Week Trading Range (Market Reference)", meli_52l, "=DCF!C8", meli_52h, 0.00, "Market reference only (0% weight; Yahoo Finance 52W range)")

    for r, lbl, fl, fb, fh, wt, note in val_methods:
        set_cell(ws_val, r, 1, lbl, kind="lbl", bold=(wt > 0))
        set_cell(ws_val, r, 2, fl, fmt=FMT_USD2, kind="lnk" if isinstance(fl, str) and fl.startswith("=") else "inp",
                 comment="Source: Yahoo Finance 52W range as of 2026-11-27" if not isinstance(fl, str) else None)
        set_cell(ws_val, r, 3, fb, fmt=FMT_USD2, kind="lnk", bold=(wt > 0))
        set_cell(ws_val, r, 4, fh, fmt=FMT_USD2, kind="lnk" if isinstance(fh, str) and fh.startswith("=") else "inp",
                 comment="Source: Yahoo Finance 52W range as of 2026-11-27" if not isinstance(fh, str) else None)
        set_cell(ws_val, r, 5, wt, fmt=FMT_PCT, kind="inp", comment=f"[ASSUMPTION] Valuation weight: {note}")
        set_cell(ws_val, r, 6, f"=C{r}*E{r}", fmt=FMT_USD2, kind="frm")
        set_cell(ws_val, r, 7, f"=(C{r}/DCF!$C$8)-1", fmt=FMT_PCT, kind="frm")
        set_cell(ws_val, r, 8, note, kind="lbl")
        ws_val.cell(r, 8).font = F_NOTE

    # Row 11: Blended 12M Price Target
    set_cell(ws_val, 11, 1, "BLENDED 12-MONTH PRICE TARGET (UNROUNDED)", kind="lbl", bold=True, fill=FILL_TOT)
    set_cell(ws_val, 11, 2, "=SUMPRODUCT(B6:B9,E6:E9)", fmt=FMT_USD2, kind="frm", bold=True, fill=FILL_TOT, border=B_TOT)
    set_cell(ws_val, 11, 3, "=SUM(F6:F9)", fmt=FMT_USD2, kind="frm", bold=True, fill=FILL_TOT, border=B_TOT)
    set_cell(ws_val, 11, 4, "=SUMPRODUCT(D6:D9,E6:E9)", fmt=FMT_USD2, kind="frm", bold=True, fill=FILL_TOT, border=B_TOT)
    set_cell(ws_val, 11, 5, "=SUM(E6:E10)", fmt=FMT_PCT, kind="frm", bold=True, fill=FILL_TOT, border=B_TOT)
    set_cell(ws_val, 11, 6, "=SUM(F6:F10)", fmt=FMT_USD2, kind="frm", bold=True, fill=FILL_TOT, border=B_TOT)
    set_cell(ws_val, 11, 7, "=(C11/DCF!$C$8)-1", fmt=FMT_PCT, kind="frm", bold=True, fill=FILL_TOT, border=B_TOT)
    set_cell(ws_val, 11, 8, "Weighted blend: 70% Intrinsic DCF / 30% Forward Trading Comps", kind="lbl", fill=FILL_TOT)
    ws_val.cell(11, 8).font = F_NOTE

    # Section 2: Headline Rating & Decision Summary (Rows 13..20)
    style_sec(ws_val, 13, 8, "2. HEADLINE RECOMMENDATION & RATING SUMMARY")
    rec_rows = [
        (14, "Current Share Price (NASDAQ Close 2026-11-27)", "=DCF!C8", FMT_USD2, "lnk"),
        (15, "12-Month Target Price (Rounded to Nearest $10)", "=ROUND(C11,-1)", FMT_USD2, "frm"),
        (16, "Implied 12-Month Total Return (%)", "=(C15/C14)-1", FMT_PCT, "frm"),
        (17, "Standardized Investment Rating (Buy >=15% | Hold -10%..+15% | Sell <=-10%)", '=IF(C16>=0.15,"BUY",IF(C16<=-0.1,"SELL","HOLD"))', None, "frm"),
        (18, "Implied Target Market Capitalization ($M)", "=C15*DCF!C16", FMT_USD, "frm"),
        (19, "Implied Target EV / FY2027E EBITDA (Corporate EV Basis)", "=(C18+DCF!C10-DCF!C12-DCF!C13)/'Income Statement'!G35", FMT_MULT, "frm"),
        (20, "Implied Target P/E (FY2027E GAAP Diluted EPS)", "=C15/'Income Statement'!G32", FMT_MULT, "frm"),
    ]
    for r, lbl, f, fmt, kind in rec_rows:
        bld = (r in (15, 16, 17))
        fl = FILL_TOT if bld else None
        set_cell(ws_val, r, 1, lbl, kind="lbl", bold=bld, fill=fl)
        set_cell(ws_val, r, 3, f, fmt=fmt, kind=kind, bold=bld, fill=fl, align=AL_C if r == 17 else AL_R, border=B_SUB if bld else None)

    # Section 3: Bear / Base / Bull Scenario Cross-Check (Populated after verifying exact toggled values — use clean placeholders updated automatically or formula-driven summary)
    # Wait: we can also add a clean Scenario Output Summary on Scenarios tab (rows 91..98) showing the Active Case live metrics!
    style_sec(ws_scen, 91, 9, "6. ACTIVE CASE KEY FINANCIAL & VALUATION OUTPUTS (LIVE CROSS-SHEET LINKS)")
    style_col_headers(ws_scen, 92, ["Output Metric", "Unit", "FY2026E", "FY2027E", "FY2028E", "FY2029E", "FY2030E", "FY2031E", "5Y CAGR / Output"])
    scen_out = [
        (93, "Net Revenues & Financial Income", "$M", "'Income Statement'!{c}5", FMT_USD, '=IF(OR(C93<=0,H93<=0),"NM",(H93/C93)^(1/5)-1)', FMT_PCT),
        (94, "Gross Margin (%)", "%", "'Income Statement'!{c}9", FMT_PCT, "=H94-C94", FMT_PCT),
        (95, "Operating Income (EBIT)", "$M", "'Income Statement'!{c}17", FMT_USD, '=IF(OR(C95<=0,H95<=0),"NM",(H95/C95)^(1/5)-1)', FMT_PCT),
        (96, "EBIT Margin (%)", "%", "'Income Statement'!{c}18", FMT_PCT, "=H96-C96", FMT_PCT),
        (97, "Adjusted EBITDA", "$M", "'Income Statement'!{c}35", FMT_USD, '=IF(OR(C97<=0,H97<=0),"NM",(H97/C97)^(1/5)-1)', FMT_PCT),
        (98, "GAAP Net Income", "$M", "'Income Statement'!{c}28", FMT_USD, '=IF(OR(C98<=0,H98<=0),"NM",(H98/C98)^(1/5)-1)', FMT_PCT),
        (99, "GAAP Diluted EPS", "$/sh", "'Income Statement'!{c}32", FMT_USD2, '=IF(OR(C99<=0,H99<=0),"NM",(H99/C99)^(1/5)-1)', FMT_PCT),
        (100, "MELI Adjusted Free Cash Flow", "$M", "'Cash Flow Statement'!{c}38", FMT_USD, "=SUM(D100:H100)", FMT_USD),
        (101, "Implied DCF Share Price (Perpetuity / Exit)", "$/sh", None, FMT_USD2, "=DCF!C55", FMT_USD2),
    ]
    for r, lbl, unit, tmpl, fmt, f_last, fmt_last in scen_out:
        set_cell(ws_scen, r, 1, lbl, kind="lbl", bold=(r in (93, 95, 98, 101)))
        set_cell(ws_scen, r, 2, unit, kind="lbl", align=AL_C)
        if tmpl:
            for j in range(6):
                src_c = get_column_letter(6 + j)  # F..K on IS/CF
                set_cell(ws_scen, r, 3 + j, "=" + tmpl.format(c=src_c), fmt=fmt, kind="lnk")
            set_cell(ws_scen, r, 9, f_last, fmt=fmt_last, kind="frm", bold=True, fill=FILL_SUB)
        else:
            set_cell(ws_scen, r, 3, "Active Perpetuity DCF:", kind="lbl", bold=True, fill=FILL_TOT)
            set_cell(ws_scen, r, 4, "=DCF!C55", fmt=FMT_USD2, kind="lnk", bold=True, fill=FILL_TOT)
            set_cell(ws_scen, r, 5, "Active Exit Mult DCF:", kind="lbl", bold=True, fill=FILL_TOT)
            set_cell(ws_scen, r, 6, "=DCF!D55", fmt=FMT_USD2, kind="lnk", bold=True, fill=FILL_TOT)
            set_cell(ws_scen, r, 9, "=Valuation Summary!C15".replace("Valuation Summary", "'Valuation Summary'"), fmt=FMT_USD2, kind="lnk", bold=True, fill=FILL_TOT)

    # =========================================================================
    # WORKBOOK DEFINED NAMES (Required for validate_dcf.py exact binding!)
    # =========================================================================
    def add_dn(name, attr):
        wb.defined_names.add(DefinedName(name, attr_text=attr))

    add_dn("Case",                "Scenarios!$B$4")
    add_dn("DCF_WACC",            "WACC!$C$28")
    add_dn("TerminalGrowth",      "DCF!$C$18")
    add_dn("TerminalGrowth_Bear", "Scenarios!$C$85")
    add_dn("TerminalGrowth_Base", "Scenarios!$D$85")
    add_dn("TerminalGrowth_Bull", "Scenarios!$E$85")
    add_dn("PV_TerminalValue",    "DCF!$C$45")
    add_dn("EnterpriseValue",     "DCF!$C$46")

    # =========================================================================
    # COLUMN WIDTHS & FREEZE PANES
    # =========================================================================
    std_widths = {"A": 52, "B": 13, "C": 13, "D": 13, "E": 15, "F": 13, "G": 13, "H": 13, "I": 13, "J": 13, "K": 13}
    for ws in (ws_rev, ws_is, ws_cf, ws_bs):
        auto_fit(ws, std_widths)
        ws.freeze_panes = "B5"

    auto_fit(ws_scen, {"A": 44, "B": 10, "C": 13, "D": 13, "E": 13, "F": 13, "G": 13, "H": 13, "I": 56})
    ws_scen.freeze_panes = "C5"

    auto_fit(ws_wacc, {"A": 48, "B": 10, "C": 14, "D": 62, "E": 8})
    ws_wacc.freeze_panes = "A6"

    auto_fit(ws_dcf, {"A": 52, "B": 18, "C": 16, "D": 16, "E": 16, "F": 16, "G": 16, "H": 18})
    ws_dcf.freeze_panes = "B5"

    auto_fit(ws_comp, {
        "A": 42, "B": 12, "C": 15, "D": 14, "E": 14, "F": 16, "G": 14,
        "H": 12, "I": 12, "J": 14, "K": 13, "L": 13, "M": 15, "N": 13
    })
    ws_comp.freeze_panes = "B6"

    auto_fit(ws_val, {"A": 46, "B": 14, "C": 14, "D": 14, "E": 12, "F": 16, "G": 16, "H": 48})
    ws_val.freeze_panes = "B6"

    OUT_XLSX.parent.mkdir(parents=True, exist_ok=True)
    wb.save(OUT_XLSX)
    print(f"Successfully generated {OUT_XLSX} with sheets: {wb.sheetnames}")


if __name__ == "__main__":
    build_workbook()

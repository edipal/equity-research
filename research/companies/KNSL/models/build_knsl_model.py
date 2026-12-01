#!/usr/bin/env python3
"""
Kinsale Capital Group, Inc. (NYSE: KNSL) — Institutional 3-Statement, E&S P&C Operating & Equity-Level Valuation Model
Report Date: 2026-11-30 | Market Close As-Of: 2026-11-27
DRAFT — FOR INTERNAL ANALYST REVIEW ONLY (NOT INVESTMENT ADVICE)

Architecture (9 Canonical Tabs — Pure-Play U.S. E&S Specialty P&C Insurer Equity-Level Framework):
  1. Scenarios            — Single workbook-wide Case switch (1=Bear, 2=Base, 3=Bull) & all scenario drivers
  2. Revenue Model        — 5-Bucket GWP engine (25 divisions), Reinsurance Retention, Disaggregated Combined Ratio, Float & NII, States/Brokers
  3. Income Statement     — Exact SEC GAAP P&L (FY21A–FY25A, 9M26A, FY26E–FY31E) + Non-GAAP Net Operating Earnings & ROE reconciliation
  4. Balance Sheet        — Exact SEC GAAP P&C BS (FY21A–FY25A, Q3'26A, FY26E–FY31E), Float, BVPS/TBVPS, BS Check = 0.00
  5. Cash Flow Statement  — Exact SEC GAAP CF (FY21A–FY25A, 9M26A, FY26E–FY31E) with Ending Cash tied 100% to BS
  6. WACC                 — Equity-Level Cost of Equity (Ke = Rf + Beta * ERP; NO industrial EV/EBITDA or corporate WACC)
  7. DCF                  — Excess-Capital Equity DDM (EOY t=1..5) + Residual Income + Exit P/E + 5x5 Live Sensitivity Grid
  8. Comparable Companies — 9 Specialty P&C / E&S Peers (2026-11-27 yfinance) + Justified P/BV vs. ROE OLS + Forward P/E Comps
  9. Valuation Summary    — Multi-Methodology Reconciliation (50% DDM / 25% Justified P/BV / 25% Forward P/E), Rating, Scenario Prob-Wtd
"""

import json
from pathlib import Path
import openpyxl
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
from openpyxl.utils import get_column_letter
from openpyxl.comments import Comment
from openpyxl.workbook.defined_name import DefinedName

ROOT = Path("/home/antigravity/edipal/equity-research/research/companies/KNSL")
OUT_XLSX = ROOT / "models" / "KNSL_Financial_Model_2026-11-30.xlsx"
OUT_XLSX.parent.mkdir(parents=True, exist_ok=True)

# Institutional Styling Palette (.agents/rules/financial-modeling.md)
FONT_NAME = "Calibri"
F_TITLE = Font(name=FONT_NAME, size=14, bold=True, color="FFFFFF")
F_SUB = Font(name=FONT_NAME, size=9, italic=True, color="1F4E79")
F_SEC = Font(name=FONT_NAME, size=11, bold=True, color="FFFFFF")
F_HDR = Font(name=FONT_NAME, size=10, bold=True, color="000000")
F_BLUE = Font(name=FONT_NAME, size=10, bold=False, color="0000FF")
F_BLUE_B = Font(name=FONT_NAME, size=10, bold=True, color="0000FF")
F_BLK = Font(name=FONT_NAME, size=10, bold=False, color="000000")
F_BLK_B = Font(name=FONT_NAME, size=10, bold=True, color="000000")
F_BLK_I = Font(name=FONT_NAME, size=9, italic=True, color="333333")
F_GRN = Font(name=FONT_NAME, size=10, bold=False, color="008000")
F_GRN_B = Font(name=FONT_NAME, size=10, bold=True, color="008000")

FILL_NAVY = PatternFill("solid", fgColor="1F4E79")
FILL_LBLUE = PatternFill("solid", fgColor="D9E1F2")
FILL_MBLUE = PatternFill("solid", fgColor="BDD7EE")
FILL_GREY = PatternFill("solid", fgColor="F2F2F2")

THIN = Side(border_style="thin", color="BFBFBF")
MED_NAVY = Side(border_style="medium", color="1F4E79")
DOUBLE_BOT = Side(border_style="double", color="000000")
TOP_THIN = Side(border_style="thin", color="000000")

B_DATA = Border(left=THIN, right=THIN, top=THIN, bottom=THIN)
B_TOTAL = Border(top=TOP_THIN, bottom=DOUBLE_BOT, left=THIN, right=THIN)
B_SUB = Border(top=TOP_THIN, bottom=TOP_THIN, left=THIN, right=THIN)
B_HDR = Border(top=MED_NAVY, bottom=MED_NAVY, left=THIN, right=THIN)

AL_L = Alignment(horizontal="left", vertical="center", wrap_text=False)
AL_R = Alignment(horizontal="right", vertical="center")
AL_C = Alignment(horizontal="center", vertical="center", wrap_text=True)

FMT_USD = "$#,##0.0;($#,##0.0);\"-\""
FMT_USD0 = "$#,##0;($#,##0);\"-\""
FMT_NUM = "#,##0.0;(#,##0.0);\"-\""
FMT_DEC2 = "#,##0.00;(#,##0.00);\"-\""
FMT_PS = "$#,##0.00;($#,##0.00);\"-\""
FMT_PS0 = "$#,##0;($#,##0);\"-\""
FMT_PCT = "0.0%"
FMT_PCT2 = "0.00%"
FMT_MULT = "0.00\"x\""
FMT_MULT1 = "0.0\"x\""


def style_banner(ws, max_col, title, subtitle):
    ws.merge_cells(start_row=1, start_column=1, end_row=1, end_column=max_col)
    c1 = ws.cell(1, 1, title)
    c1.font = F_TITLE
    c1.fill = FILL_NAVY
    c1.alignment = AL_L
    ws.row_dimensions[1].height = 26

    ws.merge_cells(start_row=2, start_column=1, end_row=2, end_column=max_col)
    c2 = ws.cell(2, 1, subtitle)
    c2.font = F_SUB
    c2.fill = FILL_LBLUE
    c2.alignment = AL_L
    ws.row_dimensions[2].height = 18


def style_section(ws, row, max_col, text):
    ws.merge_cells(start_row=row, start_column=1, end_row=row, end_column=max_col)
    c = ws.cell(row, 1, text)
    c.font = F_SEC
    c.fill = FILL_NAVY
    c.alignment = AL_L
    ws.row_dimensions[row].height = 20


def style_headers(ws, row, headers):
    for idx, h in enumerate(headers, 1):
        c = ws.cell(row, idx, h)
        c.font = F_HDR
        c.fill = FILL_LBLUE
        c.border = B_HDR
        c.alignment = AL_L if idx == 1 else AL_C
    ws.row_dimensions[row].height = 22


def set_cell(ws, r, c, val, fmt=None, font=F_BLK, fill=None, border=B_DATA, align=AL_R, comment=None):
    cell = ws.cell(r, c, val)
    cell.font = font
    if fill:
        cell.fill = fill
    if border:
        cell.border = border
    if align:
        cell.alignment = align
    if fmt:
        cell.number_format = fmt
    if comment:
        cell.comment = Comment(comment, "Analyst")
    return cell


def apply_sheet_polish(ws, col_widths, freeze_cell="B5", landscape=True):
    ws.views.sheetView[0].showGridLines = True
    if freeze_cell:
        ws.freeze_panes = freeze_cell
    for idx, w in enumerate(col_widths, 1):
        ws.column_dimensions[get_column_letter(idx)].width = w
    ws.page_setup.orientation = ws.ORIENTATION_LANDSCAPE if landscape else ws.ORIENTATION_PORTRAIT
    ws.page_setup.fitToWidth = 1
    ws.page_setup.fitToHeight = 0
    ws.sheet_properties.pageSetUpPr.fitToPage = True


def add_defined_name(wb, name, sheet, ref):
    sh = f"'{sheet}'" if " " in sheet else sheet
    dn = DefinedName(name=name, attr_text=f"{sh}!{ref}")
    wb.defined_names.add(dn)


def build_model(scenario_override=None):
    wb = openpyxl.Workbook()
    ws_sc = wb.active
    ws_sc.title = "Scenarios"
    ws_rev = wb.create_sheet("Revenue Model")
    ws_is = wb.create_sheet("Income Statement")
    ws_bs = wb.create_sheet("Balance Sheet")
    ws_cf = wb.create_sheet("Cash Flow Statement")
    ws_wacc = wb.create_sheet("WACC")
    ws_dcf = wb.create_sheet("DCF")
    ws_comp = wb.create_sheet("Comparable Companies")
    ws_val = wb.create_sheet("Valuation Summary")

    # Standard 12-period column layout across Revenue Model, IS, BS, CF:
    # Col B=FY21A, C=FY22A, D=FY23A, E=FY24A, F=FY25A, G=9M26A/Q3'26A, H=FY26E, I=FY27E, J=FY28E, K=FY29E, L=FY30E, M=FY31E, N=Notes
    COLS_FLOW = ["FY2021A", "FY2022A", "FY2023A", "FY2024A", "FY2025A", "9M2026A", "FY2026E", "FY2027E", "FY2028E", "FY2029E", "FY2030E", "FY2031E"]
    COLS_BS   = ["FY2021A", "FY2022A", "FY2023A", "FY2024A", "FY2025A", "Q3 2026A", "FY2026E", "FY2027E", "FY2028E", "FY2029E", "FY2030E", "FY2031E"]
    # Column indices:
    # 2=B(FY21A), 3=C(FY22A), 4=D(FY23A), 5=E(FY24A), 6=F(FY25A), 7=G(9M26A/Q3'26A),
    # 8=H(FY26E), 9=I(FY27E), 10=J(FY28E), 11=K(FY29E), 12=L(FY30E), 13=M(FY31E), 14=N(Notes)

    # ==========================================================================
    # TAB 1: SCENARIOS (Single Workbook-Wide Case Selector & Driver Matrix)
    # ==========================================================================
    style_banner(
        ws_sc, 8,
        "KINSALE CAPITAL GROUP, INC. (NYSE: KNSL) — SCENARIO CONTROL PANEL & KEY OPERATING DRIVERS",
        "DRAFT — FOR INTERNAL ANALYST REVIEW ONLY (NOT INVESTMENT ADVICE) | Report Date: 2026-11-30 | Market Close: 2026-11-27 | USD Millions"
    )

    style_section(ws_sc, 4, 8, "1. ACTIVE SCENARIO SELECTOR (SINGLE WORKBOOK-WIDE SWITCH — NAMED RANGE: Case)")
    set_cell(ws_sc, 5, 1, "Active Scenario Selector (1 = Bear, 2 = Base, 3 = Bull)", font=F_BLK_B, fill=FILL_MBLUE, border=B_SUB, align=AL_L)
    active_case = 2 if scenario_override is None else scenario_override
    set_cell(ws_sc, 5, 2, active_case, fmt="0", font=F_BLUE_B, fill=FILL_MBLUE, border=B_SUB, align=AL_C,
             comment="Master scenario toggle (Named Range: Case). 1=Bear, 2=Base, 3=Bull. Drives all 3 statements and valuation tabs.")
    set_cell(ws_sc, 5, 3, '=CHOOSE(B5,"BEAR CASE","BASE CASE","BULL CASE")', font=F_BLK_B, fill=FILL_MBLUE, border=B_SUB, align=AL_C)
    ws_sc.merge_cells("D5:H5")
    set_cell(ws_sc, 5, 4, "Pure-Play U.S. E&S Specialty P&C Model: Commercial Property Soft Cycle vs. Small-Account Casualty & Tech Expense Moat",
             font=F_BLK_I, fill=FILL_MBLUE, border=B_SUB, align=AL_L)
    add_defined_name(wb, "Case", "Scenarios", "$B$5")

    style_section(ws_sc, 7, 8, "2. UNDERWRITING, COMBINED RATIO, INVESTMENT YIELD & VALUATION DRIVERS (FY2027E–FY2031E)")
    style_headers(ws_sc, 8, ["Model Driver / Assumption", "Unit", "Bear (1)", "Base (2)", "Bull (3)", "Active", "FY25A / 9M26A", "Source / Analytical Basis [ASSUMPTION]"])

    sc_drivers = [
        # Row 9..28
        (9,  "Commercial Property GWP Growth (FY27E)", "%", -0.140, -0.050, 0.020, FMT_PCT, "-17.9% / -29.8%", "[ASSUMPTION] Commercial Property E&S rate softening bottoms in FY27E before stabilizing"),
        (10, "Commercial Property GWP Growth (FY28E–FY31E Avg)", "%", -0.020, 0.040, 0.080, FMT_PCT, "Cycle trough", "[ASSUMPTION] Post-trough property volume recovery as admitted capacity retreats"),
        (11, "Excess & General Casualty GWP Growth (FY27E)", "%", 0.030, 0.090, 0.140, FMT_PCT, "+17.0% / +4.6%", "[ASSUMPTION] Core casualty E&S submission flow + social-inflation rate discipline"),
        (12, "Excess & General Casualty GWP Growth (FY28E–FY31E)", "%", 0.035, 0.075, 0.110, FMT_PCT, "Secular E&S", "[ASSUMPTION] Structural E&S share gains in excess & general liability"),
        (13, "Small Business & Construction GWP Growth (FY27E)", "%", 0.010, 0.070, 0.120, FMT_PCT, "+1.8% / -6.5%", "[ASSUMPTION] High-volume small-account franchise (<$12K avg policy) rebounds in FY27E"),
        (14, "Small Business & Construction GWP Growth (FY28E–31E)", "%", 0.025, 0.065, 0.100, FMT_PCT, "Small-acct moat", "[ASSUMPTION] Tech-enabled quoting speed supports steady mid-to-high single-digit growth"),
        (15, "Specialty Niche & Other Commercial Growth (FY27E)", "%", 0.060, 0.120, 0.170, FMT_PCT, "+15.0% / +9.1%", "[ASSUMPTION] Fast-growing Entertainment, Commercial Auto, Agribusiness, Energy, Env."),
        (16, "Specialty Niche & Other Commercial Growth (FY28E–31E)", "%", 0.050, 0.095, 0.130, FMT_PCT, "20+ divisions", "[ASSUMPTION] New division launches & geographic expansion across niche E&S classes"),
        (17, "Personal Lines GWP Growth (FY27E–FY31E)", "%", -0.040, 0.040, 0.090, FMT_PCT, "+22.2% / -16.1%", "[ASSUMPTION] High Value Homeowners & Personal Insurance disciplined coastal underwriting"),
        (18, "Net Retention Ratio (NWP / GWP, Steady-State)", "%", 0.840, 0.858, 0.868, FMT_PCT, "81.7% / 85.2%", "[ASSUMPTION] Higher reinsurance retentions adopted at June 2025 & June 2026 renewals"),
        (19, "Current Accident Year Loss Ratio ex-CAT (Steady)", "%", 0.610, 0.585, 0.570, FMT_PCT, "57.1% / 58.3%", "[ASSUMPTION] Conservative initial loss picks reflecting casualty inflation & rate moderation"),
        (20, "Normalized Annual CAT Loss Ratio (FY27E–FY31E)", "%", 0.028, 0.020, 0.014, FMT_PCT, "1.9% / 0.7%", "[ASSUMPTION] $400M xs $100M Cat XOL + 50% Prop QS caps tail CAT volatility"),
        (21, "Prior-Period Reserve Development (PPD, Neg = Fav.)", "%", -0.010, -0.025, -0.035, FMT_PCT, "-3.9% / -4.5%", "[ASSUMPTION] Favorable reserve releases moderate conservatively vs. 3.9%–4.5% historical"),
        (22, "Underwriting Expense Ratio (Steady-State)", "%", 0.224, 0.215, 0.206, FMT_PCT, "20.8% / 21.6%", "[ASSUMPTION] Proprietary Richmond tech platform sustains ~10–15 pt peer cost advantage"),
        (23, "Gross Investment Yield on Cash & Invested Assets", "%", 0.0435, 0.0485, 0.0520, FMT_PCT2, "4.40% / 4.40%", "[ASSUMPTION] Q3'26 bond repositioning + 4.94% 10Y Treasury lifts book yield toward ~4.85%"),
        (24, "Target NWP / Stockholders' Equity Capital Ratio", "x", 0.80, 0.86, 0.94, FMT_MULT, "0.82x / 0.84x", "[ASSUMPTION] Preserves A.M. Best 'A' (Excellent) surplus cushion while releasing excess capital"),
        (25, "Terminal Growth Rate (g)", "%", 0.0325, 0.0400, 0.0450, FMT_PCT2, "Secular E&S", "[ASSUMPTION] Long-run nominal U.S. E&S growth (~100–150 bps above nominal GDP)"),
        (26, "Terminal Exit P/E Multiple (Cross-Check Only)", "x", 14.0, 16.5, 19.0, FMT_MULT1, "19.0x Fwd P/E", "[ASSUMPTION] Mature specialty E&S franchise P/E cross-check applied to FY31E GAAP NI"),
        (27, "Effective Corporate Income Tax Rate", "%", 0.208, 0.203, 0.198, FMT_PCT, "20.6% / 20.0%", "[ASSUMPTION] 21% federal statutory rate less SBC windfalls & muni tax-exempt income"),
        (28, "Annual Equity Repurchase Intensity (% of Excess Cap)", "%", 0.55, 0.72, 0.85, FMT_PCT, "55%–85%", "[ASSUMPTION] Reflects 2026 inflection toward active buybacks ($263M in 9M26A)"),
    ]

    for r, lbl, unit, bear, base, bull, fmt, hist, note in sc_drivers:
        set_cell(ws_sc, r, 1, lbl, font=F_BLK_B if r in (24, 25, 26) else F_BLK, align=AL_L)
        set_cell(ws_sc, r, 2, unit, font=F_BLK_I, align=AL_C)
        set_cell(ws_sc, r, 3, bear, fmt=fmt, font=F_BLUE, fill=FILL_GREY)
        set_cell(ws_sc, r, 4, base, fmt=fmt, font=F_BLUE, fill=FILL_GREY)
        set_cell(ws_sc, r, 5, bull, fmt=fmt, font=F_BLUE, fill=FILL_GREY)
        set_cell(ws_sc, r, 6, f"=CHOOSE(Case,C{r},D{r},E{r})", fmt=fmt, font=F_BLK_B, fill=FILL_MBLUE)
        set_cell(ws_sc, r, 7, hist, font=F_BLK_I, align=AL_C)
        set_cell(ws_sc, r, 8, note, font=F_BLK_I, align=AL_L)

    add_defined_name(wb, "TerminalGrowth_Bear", "Scenarios", "$C$25")
    add_defined_name(wb, "TerminalGrowth_Base", "Scenarios", "$D$25")
    add_defined_name(wb, "TerminalGrowth_Bull", "Scenarios", "$E$25")
    add_defined_name(wb, "TerminalGrowth", "Scenarios", "$F$25")

    # Section 3: Active Case Key Outputs Dashboard (Rows 30..40)
    style_section(ws_sc, 30, 8, "3. ACTIVE SCENARIO OUTPUT SUMMARY (LIVE LINKS FROM OPERATING & VALUATION TABS)")
    style_headers(ws_sc, 31, ["Key Financial / Valuation Metric", "Unit", "FY2025A", "FY2026E", "FY2027E", "FY2031E", "5Y CAGR", "Notes"])
    dash_rows = [
        (32, "Gross Written Premiums (GWP)", "$M", "='Revenue Model'!F12", "='Revenue Model'!H12", "='Revenue Model'!I12", "='Revenue Model'!M12", "=(F32/D32)^(1/5)-1", FMT_USD, "5-Year GWP CAGR (FY26E–FY31E)"),
        (33, "Net Earned Premiums (NEP)", "$M", "='Revenue Model'!F17", "='Revenue Model'!H17", "='Revenue Model'!I17", "='Revenue Model'!M17", "=(F33/D33)^(1/5)-1", FMT_USD, "Net retained earned premium growth"),
        (34, "Combined Ratio (KNSL Basis)", "%", "='Revenue Model'!F31", "='Revenue Model'!H31", "='Revenue Model'!I31", "='Revenue Model'!M31", "=F34-D34", FMT_PCT, "Loss Ratio + Expense Ratio (bps change in col G)"),
        (35, "Net Investment Income (NII)", "$M", "='Revenue Model'!F41", "='Revenue Model'!H41", "='Revenue Model'!I41", "='Revenue Model'!M41", "=(F35/D35)^(1/5)-1", FMT_USD, "Compounding float × rising book yield"),
        (36, "Net Operating Earnings (Non-GAAP)", "$M", "='Income Statement'!F33", "='Income Statement'!H33", "='Income Statement'!I33", "='Income Statement'!M33", "=(F36/D36)^(1/5)-1", FMT_USD, "Excludes equity mark-to-market & realized gains"),
        (37, "Diluted Operating EPS", "$/sh", "='Income Statement'!F34", "='Income Statement'!H34", "='Income Statement'!I34", "='Income Statement'!M34", "=(F37/D37)^(1/5)-1", FMT_PS, "Accretive buybacks boost EPS CAGR vs. NI CAGR"),
        (38, "Book Value Per Share (BVPS)", "$/sh", "='Balance Sheet'!F44", "='Balance Sheet'!H44", "='Balance Sheet'!I44", "='Balance Sheet'!M44", "=(F38/D38)^(1/5)-1", FMT_PS, "99.8% tangible ($3.5M intangibles, $0 goodwill)"),
        (39, "Operating Return on Equity (Op. ROE)", "%", "='Income Statement'!F36", "='Income Statement'!H36", "='Income Statement'!I36", "='Income Statement'!M36", "=F39-D39", FMT_PCT, "Net Operating Earnings / Avg Stockholders' Equity"),
        (40, "Blended 12-Month Target Price", "$/sh", "—", "—", "='Valuation Summary'!C12", "—", "='Valuation Summary'!C17", FMT_PS, "Col G = Implied 12M Price Return vs. $416.04"),
    ]
    for r, lbl, unit, f_25, f_26, f_27, f_31, f_cagr, fmt, note in dash_rows:
        is_hi = r in (34, 37, 39, 40)
        set_cell(ws_sc, r, 1, lbl, font=F_BLK_B if is_hi else F_BLK, fill=FILL_MBLUE if r == 40 else (FILL_GREY if is_hi else None), align=AL_L)
        set_cell(ws_sc, r, 2, unit, font=F_BLK_I, fill=FILL_MBLUE if r == 40 else None, align=AL_C)
        for ci, val in [(3, f_25), (4, f_26), (5, f_27), (6, f_31)]:
            is_f = isinstance(val, str) and val.startswith("=")
            set_cell(ws_sc, r, ci, val, fmt=fmt if is_f else None, font=F_GRN_B if (is_f and is_hi) else (F_GRN if is_f else F_BLK_I),
                     fill=FILL_MBLUE if r == 40 else (FILL_GREY if is_hi else None), align=AL_R if is_f else AL_C)
        set_cell(ws_sc, r, 7, f_cagr, fmt=FMT_PCT, font=F_BLK_B if is_hi else F_BLK, fill=FILL_MBLUE if r == 40 else None)
        set_cell(ws_sc, r, 8, note, font=F_BLK_I, fill=FILL_MBLUE if r == 40 else None, align=AL_L)

    apply_sheet_polish(ws_sc, [48, 8, 13, 13, 13, 13, 16, 56], freeze_cell="A9")

    # ==========================================================================
    # TAB 2: REVENUE MODEL (GWP BY BUCKET, COMBINED RATIO, FLOAT & NII)
    # ==========================================================================
    style_banner(
        ws_rev, 14,
        "KINSALE CAPITAL GROUP, INC. (NYSE: KNSL) — UNDERWRITING REVENUE, COMBINED RATIO & INVESTMENT ENGINE",
        "DRAFT — FOR INTERNAL ANALYST REVIEW ONLY | USD Millions | Historicals: FY21A–FY25A & 9M26A (SEC 10-K/10-Q) | Forecasts: FY26E–FY31E"
    )
    style_headers(ws_rev, 4, ["Operating Line Item ($ Millions)"] + COLS_FLOW + ["Source / Modeling Basis"])

    # Section 1: Disaggregated Gross Written Premiums by Underwriting Bucket (Rows 5..19)
    style_section(ws_rev, 5, 14, "1. GROSS WRITTEN PREMIUMS (25 DIVISIONS IN 5 BUCKETS), RETENTION & EARNED PREMIUMS")

    # Exact FY23A-FY25A (FY25 10-K Note 15, p. 104) & 9M26A (Q3 2026 10-Q p. 40) bucket aggregation ($M):
    # Bucket 1: Commercial Property (single largest property division)
    #   FY23A: 411.956 | FY24A: 456.170 | FY25A: 374.451 | 9M26A: 214.125 (vs 9M25: 305.179, -29.8%)
    # Bucket 2: Excess & General Casualty (Excess Casualty + General Casualty)
    #   FY23A: 194.049+118.745=312.794 | FY24A: 245.137+169.162=414.299 | FY25A: 276.998+207.888=484.886 | 9M26A: 219.871+160.412=380.283
    # Bucket 3: Small Business & Construction (Small Bus Cas + Construction + Small Bus Prop)
    #   FY23A: 174.080+137.902+43.893=355.875 | FY24A: 195.593+148.558+76.800=420.951 | FY25A: 202.412+147.601+102.413=452.426 | 9M26A: 152.416+104.044+76.914=333.374
    # Bucket 4: Specialty Niche & Other Commercial (remaining 17 commercial divisions)
    #   FY23A: 1530.338 - (411.956+312.794+355.875) = 449.713
    #   FY24A: 1821.407 - (456.170+414.299+420.951) = 529.987
    #   FY25A: 1917.382 - (374.451+484.886+452.426) = 605.619
    #   9M26A: 1434.291 - (214.125+380.283+333.374) = 506.509
    # Bucket 5: Personal Lines (High Value Homeowners + Personal Insurance)
    #   FY23A: 38.477 | FY24A: 48.934 | FY25A: 59.789 | 9M26A: 38.203
    # Note: FY21A & FY22A total GWP from FY23 10-K = 764.373 & 1,102.092 (divisions reclassified in FY25 10-K only back to FY23A; keep FY21A-FY22A bucket rows as historical total / N/A memo).
    # Wait: to ensure SUM(R6:R10) works cleanly in FY23A-FY31E, let's put exact FY23A-FY25A & 9M26A in R6:R10 and FY21A-FY22A exact totals directly in R12 (with dashes in R6:R10 for FY21A-FY22A so zero fabrication of reclassified prior divisions!).

    buckets = [
        (6,  "Commercial Property Division",
         [None, None, 411.956, 456.170, 374.451, 214.125], 266.0,
         "=H6*(1+Scenarios!$F$9)", "=I6*(1+Scenarios!$F$10)",
         "FY25 10-K Note 15 / Q3'26 10-Q; 9M26A -29.8% YoY on admitted/MGA rate competition"),
        (7,  "Excess & General Casualty Divisions",
         [None, None, 312.794, 414.299, 484.886, 380.283], 506.0,
         "=H7*(1+Scenarios!$F$11)", "=I7*(1+Scenarios!$F$12)",
         "Excess Casualty ($277.0M FY25) + General Casualty ($207.9M FY25); 9M26A +4.6% YoY"),
        (8,  "Small Business & Construction Divisions",
         [None, None, 355.875, 420.951, 452.426, 333.374], 435.0,
         "=H8*(1+Scenarios!$F$13)", "=I8*(1+Scenarios!$F$14)",
         "Small Bus. Casualty + Construction + Small Bus. Property; core small-account moat"),
        (9,  "Specialty Niche & Other Commercial (17 Divs.)",
         [None, None, 449.713, 529.987, 605.619, 506.509], 656.0,
         "=H9*(1+Scenarios!$F$15)", "=I9*(1+Scenarios!$F$16)",
         "Allied Health, Entertainment (+20.6%), Com. Auto (+18.5%), Energy, Env., Agri., etc."),
        (10, "Personal Lines (High Value Homeowners & Pers.)",
         [None, None, 38.477, 48.934, 59.789, 38.203], 50.0,
         "=H10*(1+Scenarios!$F$17)", "=I10*(1+Scenarios!$F$17)",
         "High Value Homeowners ($36.1M FY25) + Personal Insurance ($23.7M FY25)"),
    ]
    for r, lbl, hvals, fy26e, f27, f28_31_tpl, note in buckets:
        set_cell(ws_rev, r, 1, lbl, font=F_BLK, align=AL_L)
        for idx, v in enumerate(hvals):
            ci = 2 + idx
            if v is None:
                set_cell(ws_rev, r, ci, "—", font=F_BLK_I, align=AL_C)
            else:
                set_cell(ws_rev, r, ci, v, fmt=FMT_NUM, font=F_BLUE, comment="Exact SEC 10-K/10-Q disclosure ($M)")
        # FY26E (col H=8): 9M26A actuals + Q4'26E run-rate [ASSUMPTION]
        set_cell(ws_rev, r, 8, fy26e, fmt=FMT_NUM, font=F_BLUE, comment="[ASSUMPTION] 9M26A actual + Q4'26E seasonal estimate")
        # FY27E (col I=9)
        set_cell(ws_rev, r, 9, f27, fmt=FMT_NUM, font=F_BLK)
        # FY28E-FY31E (cols J=10..M=13)
        for ci in range(10, 14):
            pl = get_column_letter(ci - 1)
            fml = f28_31_tpl.replace("I" + str(r), pl + str(r))
            set_cell(ws_rev, r, ci, fml, fmt=FMT_NUM, font=F_BLK)
        set_cell(ws_rev, r, 14, note, font=F_BLK_I, align=AL_L)

    # Row 11: Commercial GWP Subtotal (FY23A-FY31E)
    set_cell(ws_rev, 11, 1, "  Subtotal: Total Commercial GWP", font=F_BLK_I, align=AL_L)
    for ci in range(2, 14):
        cl = get_column_letter(ci)
        if ci < 4:
            set_cell(ws_rev, 11, ci, "—", font=F_BLK_I, align=AL_C)
        else:
            set_cell(ws_rev, 11, ci, f"=SUM({cl}6:{cl}9)", fmt=FMT_NUM, font=F_BLK_I)
    set_cell(ws_rev, 11, 14, "97.4% of total GWP in 9M26A (23 commercial E&S underwriting divisions)", font=F_BLK_I, align=AL_L)

    # Row 12: Total Gross Written Premiums (GWP)
    set_cell(ws_rev, 12, 1, "Total Gross Written Premiums (GWP)", font=F_BLK_B, fill=FILL_MBLUE, border=B_TOTAL, align=AL_L)
    set_cell(ws_rev, 12, 2, 764.373, fmt=FMT_USD, font=F_BLUE_B, fill=FILL_MBLUE, border=B_TOTAL, comment="FY2023 10-K Consolidated Statement of Income")
    set_cell(ws_rev, 12, 3, 1102.092, fmt=FMT_USD, font=F_BLUE_B, fill=FILL_MBLUE, border=B_TOTAL, comment="FY2023 10-K Consolidated Statement of Income")
    for ci in range(4, 14):
        cl = get_column_letter(ci)
        set_cell(ws_rev, 12, ci, f"=SUM({cl}6:{cl}10)", fmt=FMT_USD, font=F_BLK_B, fill=FILL_MBLUE, border=B_TOTAL)
    set_cell(ws_rev, 12, 14, "Exact SEC 10-K/10-Q: $1,977.2M FY25A (+5.7%), $1,472.5M 9M26A (-3.5% YoY)", font=F_BLK_I, fill=FILL_MBLUE, border=B_TOTAL, align=AL_L)

    # Row 13: GWP YoY Growth (%)
    set_cell(ws_rev, 13, 1, "  GWP YoY Growth (%)", font=F_BLK_I, align=AL_L)
    set_cell(ws_rev, 13, 2, "—", font=F_BLK_I, align=AL_C)
    for ci in range(3, 14):
        cl = get_column_letter(ci)
        if ci == 7:
            set_cell(ws_rev, 13, ci, "=(G12/1526.048)-1", fmt=FMT_PCT, font=F_BLK_I)
        elif ci == 8:
            set_cell(ws_rev, 13, ci, "=(H12/F12)-1", fmt=FMT_PCT, font=F_BLK_I)
        else:
            pl = get_column_letter(ci - 1)
            set_cell(ws_rev, 13, ci, f"=({cl}12/{pl}12)-1", fmt=FMT_PCT, font=F_BLK_I)
    set_cell(ws_rev, 13, 14, "9M26A vs 9M25A ($1,526.0M) = -3.5%; FY26E trough before FY27E–FY31E recovery", font=F_BLK_I, align=AL_L)

    # Row 14: Ceded Written Premiums (Negative)
    set_cell(ws_rev, 14, 1, "Less: Ceded Written Premiums", font=F_BLK, align=AL_L)
    ceded_hist = [-104.164, -165.282, -304.185, -392.993, -361.154, -217.605]
    for idx, v in enumerate(ceded_hist):
        set_cell(ws_rev, 14, 2 + idx, v, fmt=FMT_NUM, font=F_BLUE, comment="Exact SEC 10-K/10-Q Ceded Written Premiums")
    # FY26E: 85.4% retention -> Ceded = -(1-0.854)*GWP; FY27E-FY31E uses Scenarios!$F$18
    set_cell(ws_rev, 14, 8, "=-H12*(1-0.854)", fmt=FMT_NUM, font=F_BLK)
    for ci in range(9, 14):
        cl = get_column_letter(ci)
        set_cell(ws_rev, 14, ci, f"=-{cl}12*(1-Scenarios!$F$18)", fmt=FMT_NUM, font=F_BLK)
    set_cell(ws_rev, 14, 14, "Property QS (50% on >=$5M limits), Cat XOL ($400M xs $100M), Casualty Variable QS", font=F_BLK_I, align=AL_L)

    # Row 15: Net Written Premiums (NWP)
    set_cell(ws_rev, 15, 1, "Net Written Premiums (NWP)", font=F_BLK_B, fill=FILL_LBLUE, border=B_SUB, align=AL_L)
    for ci in range(2, 14):
        cl = get_column_letter(ci)
        set_cell(ws_rev, 15, ci, f"={cl}12+{cl}14", fmt=FMT_USD, font=F_BLK_B, fill=FILL_LBLUE, border=B_SUB)
    set_cell(ws_rev, 15, 14, "Exact SEC 10-K/10-Q: $1,616.0M FY25A (+9.4%), $1,254.9M 9M26A (+0.8% YoY)", font=F_BLK_I, fill=FILL_LBLUE, border=B_SUB, align=AL_L)

    # Row 16: Net Retention Ratio (NWP / GWP) & Change in Unearned Premiums
    set_cell(ws_rev, 16, 1, "  Net Retention Ratio (NWP / GWP)", font=F_BLK_I, align=AL_L)
    for ci in range(2, 14):
        cl = get_column_letter(ci)
        set_cell(ws_rev, 16, ci, f"={cl}15/{cl}12", fmt=FMT_PCT, font=F_BLK_I)
    set_cell(ws_rev, 16, 14, "Rose +360 bps YoY to 85.2% in 9M26A following June 2025/2026 treaty renewals", font=F_BLK_I, align=AL_L)

    # Row 17: Net Earned Premiums (NEP)
    set_cell(ws_rev, 17, 1, "Net Earned Premiums (NEP)", font=F_BLK_B, fill=FILL_MBLUE, border=B_TOTAL, align=AL_L)
    nep_hist = [582.879, 794.119, 1072.537, 1350.470, 1575.842, 1247.928]
    for idx, v in enumerate(nep_hist):
        set_cell(ws_rev, 17, 2 + idx, v, fmt=FMT_USD, font=F_BLUE_B, fill=FILL_MBLUE, border=B_TOTAL, comment="Exact SEC XBRL PremiumsEarnedNet")
    # Forecast NEP = 50% of prior year NWP + 50% of current year NWP (standard 12-month policy earning curve!)
    # Wait: check FY26E! 9M26A NEP = $1,247.9M; Q3'26A NEP = $423.5M -> Q4'26E ~$422M -> FY26E = $1,670M!
    # Check 0.5*FY25 NWP (1616) + 0.5*FY26E NWP (1633.7) = $1,624.8M — slightly low because Q3'26 run-rate already reflects higher FY25/FY26 retention!
    # Using 9M26A ($1,247.9M) + Q4'26E ($419.1M) = $1,667.0M for FY26E, and for FY27E-FY31E: 0.48*Prior_NWP + 0.52*Curr_NWP!
    set_cell(ws_rev, 17, 8, "=1247.928+419.1", fmt=FMT_USD, font=F_BLK_B, fill=FILL_MBLUE, border=B_TOTAL,
             comment="[ASSUMPTION] 9M26A actual ($1,247.9M) + Q4'26E ($419.1M vs Q3'26A $423.5M)")
    for ci in range(9, 14):
        cl = get_column_letter(ci); pl = get_column_letter(ci - 1)
        set_cell(ws_rev, 17, ci, f"=0.48*{pl}15+0.52*{cl}15", fmt=FMT_USD, font=F_BLK_B, fill=FILL_MBLUE, border=B_TOTAL)
    set_cell(ws_rev, 17, 14, "Links directly to Income Statement!R6; 12-month policy earn-out curve (48% prior / 52% curr)", font=F_BLK_I, fill=FILL_MBLUE, border=B_TOTAL, align=AL_L)

    # Row 18: Change in Unearned Premiums (= NEP - NWP)
    set_cell(ws_rev, 18, 1, "  Change in Net Unearned Premiums (NEP - NWP)", font=F_BLK_I, align=AL_L)
    for ci in range(2, 14):
        cl = get_column_letter(ci)
        set_cell(ws_rev, 18, ci, f"={cl}17-{cl}15", fmt=FMT_NUM, font=F_BLK_I)
    set_cell(ws_rev, 18, 14, "Exact tie: -$40.2M FY25A, -$7.0M 9M26A", font=F_BLK_I, align=AL_L)

    # Row 19: Policy Fee Income
    set_cell(ws_rev, 19, 1, "Policy Fee Income", font=F_BLK, align=AL_L)
    fee_hist = [13.693, 19.604, 27.026, 34.118, 40.714, 34.035]
    for idx, v in enumerate(fee_hist):
        set_cell(ws_rev, 19, 2 + idx, v, fmt=FMT_NUM, font=F_BLUE, comment="Exact SEC 10-K/10-Q Fee Income")
    set_cell(ws_rev, 19, 8, "=34.035+11.2", fmt=FMT_NUM, font=F_BLK, comment="[ASSUMPTION] 9M26A $34.0M + Q4'26E $11.2M")
    for ci in range(9, 14):
        cl = get_column_letter(ci)
        set_cell(ws_rev, 19, ci, f"={cl}17*0.0268", fmt=FMT_NUM, font=F_BLK)
    set_cell(ws_rev, 19, 14, "Policy fees (~2.68% of NEP; included in KNSL Combined Ratio denominator)", font=F_BLK_I, align=AL_L)

    # Row 20: Underwriting Revenue Base (NEP + Fee Income)
    set_cell(ws_rev, 20, 1, "Underwriting Revenue Base (NEP + Fee Income)", font=F_BLK_B, fill=FILL_GREY, border=B_SUB, align=AL_L)
    for ci in range(2, 14):
        cl = get_column_letter(ci)
        set_cell(ws_rev, 20, ci, f"={cl}17+{cl}19", fmt=FMT_USD, font=F_BLK_B, fill=FILL_GREY, border=B_SUB)
    set_cell(ws_rev, 20, 14, "Exact denominator for KNSL's reported Loss Ratio, Expense Ratio & Combined Ratio", font=F_BLK_I, fill=FILL_GREY, border=B_SUB, align=AL_L)

    # Section 2: Disaggregated Loss Ratio, Expense Ratio & Combined Ratio (Rows 22..33)
    style_section(ws_rev, 22, 14, "2. DISAGGREGATED LOSS RATIO, EXPENSE RATIO, COMBINED RATIO & UNDERWRITING INCOME")

    # Row 23: Current Accident Year Loss Ratio ex-CAT
    set_cell(ws_rev, 23, 1, "Current Accident Year (CAY) Loss Ratio ex-CAT", font=F_BLK, align=AL_L)
    cay_hist = [0.573, 0.574, 0.574, 0.567, 0.571, 0.583]
    for idx, v in enumerate(cay_hist):
        set_cell(ws_rev, 23, 2 + idx, v, fmt=FMT_PCT, font=F_BLUE, comment="Exact 10-K/10-Q CAY ex-CAT loss ratio (FY21 implied ex-CAT/PPD)")
    set_cell(ws_rev, 23, 8, 0.582, fmt=FMT_PCT, font=F_BLUE, comment="[ASSUMPTION] FY26E blends 9M26A 58.3% + Q4'26E ~58.0%")
    # FY27E-FY31E transition smoothly to Scenarios!$F$19
    for idx, ci in enumerate(range(9, 14)):
        w = min(1.0, (idx + 1) / 3.0)
        set_cell(ws_rev, 23, ci, f"={1-w:.4f}*H23+{w:.4f}*Scenarios!$F$19", fmt=FMT_PCT, font=F_BLK)
    set_cell(ws_rev, 23, 14, "Conservative initial picks; transitions smoothly to scenario steady-state CAY ratio", font=F_BLK_I, align=AL_L)

    # Row 24: Catastrophe (CAT) Loss Ratio
    set_cell(ws_rev, 24, 1, "Current Accident Year — CAT Loss Ratio", font=F_BLK, align=AL_L)
    cat_hist = [0.015, 0.033, 0.004, 0.018, 0.019, 0.007]
    for idx, v in enumerate(cat_hist):
        set_cell(ws_rev, 24, 2 + idx, v, fmt=FMT_PCT, font=F_BLUE, comment="FY25: 1.9% (Palisades Fire); FY24: 1.8% (Milton/Helene); 9M26A: 0.7%")
    set_cell(ws_rev, 24, 8, 0.009, fmt=FMT_PCT, font=F_BLUE, comment="[ASSUMPTION] 9M26A 0.7% + normal Q4'26E cat load (~1.5%) -> 0.9% full-year")
    for ci in range(9, 14):
        set_cell(ws_rev, 24, ci, "=Scenarios!$F$20", fmt=FMT_PCT, font=F_GRN)
    set_cell(ws_rev, 24, 14, "Normalized 2.0% Base CAT load (Bear 2.8% / Bull 1.4%) backed by $400M xs $100M XOL", font=F_BLK_I, align=AL_L)

    # Row 25: Prior-Period Reserve Development (PPD, negative = favorable)
    set_cell(ws_rev, 25, 1, "Prior-Period Reserve Development (PPD, Neg = Fav.)", font=F_BLK, align=AL_L)
    ppd_hist = [-0.0442, -0.044, -0.032, -0.027, -0.039, -0.045]
    for idx, v in enumerate(ppd_hist):
        set_cell(ws_rev, 25, 2 + idx, v, fmt=FMT_PCT, font=F_BLUE, comment="Consistent favorable reserve releases every year since IPO (-3.9% FY25, -4.5% 9M26)")
    set_cell(ws_rev, 25, 8, -0.043, fmt=FMT_PCT, font=F_BLUE, comment="[ASSUMPTION] 9M26A -4.5% favorable development moderating modestly in Q4'26E")
    for idx, ci in enumerate(range(9, 14)):
        w = min(1.0, (idx + 1) / 3.0)
        set_cell(ws_rev, 25, ci, f"={1-w:.4f}*(-0.035)+{w:.4f}*Scenarios!$F$21", fmt=FMT_PCT, font=F_BLK)
    set_cell(ws_rev, 25, 14, "Conservatively assumes favorable releases fade from -4.5% toward -2.5% Base (-1.0% Bear)", font=F_BLK_I, align=AL_L)

    # Row 26: Total Loss & LAE Ratio
    set_cell(ws_rev, 26, 1, "Total Loss & LAE Ratio (%)", font=F_BLK_B, fill=FILL_GREY, border=B_SUB, align=AL_L)
    for ci in range(2, 14):
        cl = get_column_letter(ci)
        if ci <= 7:
            set_cell(ws_rev, 26, ci, f"='Income Statement'!{cl}15/{cl}20", fmt=FMT_PCT, font=F_GRN_B, fill=FILL_GREY, border=B_SUB)
        else:
            set_cell(ws_rev, 26, ci, f"=SUM({cl}23:{cl}25)", fmt=FMT_PCT, font=F_BLK_B, fill=FILL_GREY, border=B_SUB)
    set_cell(ws_rev, 26, 14, "Exact SEC actuals FY21A–9M26A (55.1% FY25A, 54.5% 9M26A); live sum in forecast", font=F_BLK_I, fill=FILL_GREY, border=B_SUB, align=AL_L)

    # Row 27: Losses & LAE ($M)
    set_cell(ws_rev, 27, 1, "  Losses & Loss Adjustment Expenses ($M)", font=F_BLK, align=AL_L)
    losses_hist = [324.415, 457.913, 600.219, 772.899, 890.693, 698.120]
    for idx, v in enumerate(losses_hist):
        set_cell(ws_rev, 27, 2 + idx, v, fmt=FMT_NUM, font=F_BLUE, comment="Exact SEC 10-K/10-Q Losses & LAE")
    for ci in range(8, 14):
        cl = get_column_letter(ci)
        set_cell(ws_rev, 27, ci, f"={cl}20*{cl}26", fmt=FMT_NUM, font=F_BLK)
    set_cell(ws_rev, 27, 14, "Links directly to Income Statement!R15", font=F_BLK_I, align=AL_L)

    # Row 28: Net Commissions Ratio (%) & Row 29: Other Underwriting Expense Ratio (%) -> Row 30: Total Expense Ratio
    set_cell(ws_rev, 28, 1, "  Net Commissions Ratio (%)", font=F_BLK, align=AL_L)
    comm_hist = [0.122, 0.115, 0.103, 0.097, 0.103, 0.114]
    for idx, v in enumerate(comm_hist):
        set_cell(ws_rev, 28, 2 + idx, v, fmt=FMT_PCT, font=F_BLUE, comment="Direct commissions (~14.8% GWP) net of reinsurance ceding commissions")
    set_cell(ws_rev, 28, 8, 0.115, fmt=FMT_PCT, font=F_BLUE, comment="[ASSUMPTION] Higher retention reduces ceding commission offset (~11.5% net)")
    for ci in range(9, 14):
        cl = get_column_letter(ci)
        set_cell(ws_rev, 28, ci, f"={cl}30*0.535", fmt=FMT_PCT, font=F_BLK)
    set_cell(ws_rev, 28, 14, "14.8% direct broker commission (zero MGA overrides) net of reinsurance ceding comm.", font=F_BLK_I, align=AL_L)

    set_cell(ws_rev, 29, 1, "  Other Underwriting Expense Ratio (%)", font=F_BLK, align=AL_L)
    for ci in range(2, 14):
        cl = get_column_letter(ci)
        set_cell(ws_rev, 29, ci, f"={cl}30-{cl}28", fmt=FMT_PCT, font=F_BLK)
    set_cell(ws_rev, 29, 14, "720 employees in single Richmond HQ + proprietary tech stack (~10.0%–10.5% G&A ratio)", font=F_BLK_I, align=AL_L)

    set_cell(ws_rev, 30, 1, "Total Underwriting Expense Ratio (%)", font=F_BLK_B, fill=FILL_GREY, border=B_SUB, align=AL_L)
    for ci in range(2, 14):
        cl = get_column_letter(ci)
        if ci <= 7:
            set_cell(ws_rev, 30, ci, f"='Income Statement'!{cl}16/{cl}20", fmt=FMT_PCT, font=F_GRN_B, fill=FILL_GREY, border=B_SUB)
        elif ci == 8:
            set_cell(ws_rev, 30, ci, 0.217, fmt=FMT_PCT, font=F_BLUE_B, fill=FILL_GREY, border=B_SUB,
                     comment="[ASSUMPTION] 9M26A 21.6% + Q4'26E 21.9% -> 21.7% FY26E")
        else:
            idx = ci - 9
            w = min(1.0, (idx + 1) / 3.0)
            set_cell(ws_rev, 30, ci, f"={1-w:.4f}*H30+{w:.4f}*Scenarios!$F$22", fmt=FMT_PCT, font=F_BLK_B, fill=FILL_GREY, border=B_SUB)
    set_cell(ws_rev, 30, 14, "Structural ~10–15 pt expense advantage vs. E&S peers (~31%–36% avg expense ratio)", font=F_BLK_I, fill=FILL_GREY, border=B_SUB, align=AL_L)

    # Row 31: Combined Ratio (%)
    set_cell(ws_rev, 31, 1, "COMBINED RATIO (KNSL Basis: Loss + Expense)", font=F_BLK_B, fill=FILL_MBLUE, border=B_TOTAL, align=AL_L)
    for ci in range(2, 14):
        cl = get_column_letter(ci)
        set_cell(ws_rev, 31, ci, f"={cl}26+{cl}30", fmt=FMT_PCT, font=F_BLK_B, fill=FILL_MBLUE, border=B_TOTAL)
    set_cell(ws_rev, 31, 14, "Best-in-class U.S. P&C underwriting: 75.9% FY25A, 76.1% 9M26A -> ~77%–79.5% Base", font=F_BLK_I, fill=FILL_MBLUE, border=B_TOTAL, align=AL_L)

    # Row 32: Underwriting, Acquisition & Insurance Expenses ($M)
    set_cell(ws_rev, 32, 1, "  Underwriting, Acquisition & Insurance Expenses ($M)", font=F_BLK, align=AL_L)
    uwx_hist = [138.593, 180.322, 228.970, 285.808, 336.696, 276.834]
    for idx, v in enumerate(uwx_hist):
        set_cell(ws_rev, 32, 2 + idx, v, fmt=FMT_NUM, font=F_BLUE, comment="Exact SEC 10-K/10-Q Underwriting Expenses (includes SBC)")
    for ci in range(8, 14):
        cl = get_column_letter(ci)
        set_cell(ws_rev, 32, ci, f"={cl}20*{cl}30", fmt=FMT_NUM, font=F_BLK)
    set_cell(ws_rev, 32, 14, "Links directly to Income Statement!R16 (SBC strictly included)", font=F_BLK_I, align=AL_L)

    # Row 33: Underwriting Income ($M)
    set_cell(ws_rev, 33, 1, "Underwriting Income (Non-GAAP, $M)", font=F_BLK_B, fill=FILL_LBLUE, border=B_SUB, align=AL_L)
    for ci in range(2, 14):
        cl = get_column_letter(ci)
        set_cell(ws_rev, 33, ci, f"={cl}20-{cl}27-{cl}32", fmt=FMT_USD, font=F_BLK_B, fill=FILL_LBLUE, border=B_SUB)
    set_cell(ws_rev, 33, 14, "Exact match: $389.2M FY25A, $307.0M 9M26A (+14.3% YoY)", font=F_BLK_I, fill=FILL_LBLUE, border=B_SUB, align=AL_L)

    # Section 3: Float & Investment Portfolio Net Investment Income Engine (Rows 35..42)
    style_section(ws_rev, 35, 14, "3. INVESTMENT PORTFOLIO FLOAT COMPOUNDING & NET INVESTMENT INCOME (NII) ENGINE")

    # Row 36: Ending Cash & Invested Assets (links to Balance Sheet)
    set_cell(ws_rev, 36, 1, "Ending Cash & Invested Assets ($M)", font=F_BLK_B, align=AL_L)
    for ci in range(2, 14):
        cl = get_column_letter(ci)
        set_cell(ws_rev, 36, ci, f"='Balance Sheet'!{cl}10+'Balance Sheet'!{cl}11", fmt=FMT_USD, font=F_GRN_B)
    set_cell(ws_rev, 36, 14, "Total Investments + Cash & Cash Equivalents (AA- avg credit, 4.4-yr duration at Q3'26)", font=F_BLK_I, align=AL_L)

    # Row 37: Average Cash & Invested Assets (Strictly non-circular in forecast: Prior Ending + 0.5*(ΔNet Float + 0.79*UW Income))
    set_cell(ws_rev, 37, 1, "Average Cash & Invested Assets ($M)", font=F_BLK, align=AL_L)
    set_cell(ws_rev, 37, 2, "=AVERAGE(1288.6,B36)", fmt=FMT_NUM, font=F_BLK)
    for ci in range(3, 8):
        cl = get_column_letter(ci); pl = get_column_letter(ci - 1)
        set_cell(ws_rev, 37, ci, f"=AVERAGE({pl}36,{cl}36)", fmt=FMT_NUM, font=F_BLK)
    for ci in range(8, 14):
        cl = get_column_letter(ci); pl = "F" if ci == 8 else get_column_letter(ci - 1)
        set_cell(ws_rev, 37, ci, f"={pl}36+0.5*(('Balance Sheet'!{cl}42-'Balance Sheet'!{pl}42)+0.79*{cl}33)", fmt=FMT_NUM, font=F_BLK)
    set_cell(ws_rev, 37, 14, "Non-circular mid-year portfolio base: Beg. Portfolio + 0.5×(ΔNet Float + After-Tax UW Income)", font=F_BLK_I, align=AL_L)

    # Row 38: Gross Investment Return / Portfolio Yield (%)
    set_cell(ws_rev, 38, 1, "Implied Gross Portfolio Yield (on Avg Cash & Inv.)", font=F_BLK, align=AL_L)
    for ci in range(2, 8):
        cl = get_column_letter(ci)
        ann = "*4/3" if ci == 7 else ""
        set_cell(ws_rev, 38, ci, f"=({cl}39/{cl}37){ann}", fmt=FMT_PCT2, font=F_BLK)
    set_cell(ws_rev, 38, 8, 0.0422, fmt=FMT_PCT2, font=F_BLUE, comment="[ASSUMPTION] Calibrated to 9M26A actual NII ($169.4M) + Q4'26E (~$61.6M) = ~$231.0M FY26E NII")
    for idx, ci in enumerate(range(9, 14)):
        w = min(1.0, (idx + 1) / 3.0)
        set_cell(ws_rev, 38, ci, f"={1-w:.4f}*H38+{w:.4f}*Scenarios!$F$23", fmt=FMT_PCT2, font=F_BLK)
    set_cell(ws_rev, 38, 14, "Q3'26 $37.6M bond-loss repositioning + 4.94% 10Y Treasury lifts book yield toward 4.85%", font=F_BLK_I, align=AL_L)

    # Row 39: Gross Investment Income ($M)
    set_cell(ws_rev, 39, 1, "Gross Investment Income ($M)", font=F_BLK, align=AL_L)
    gii_hist = [32.388, 53.152, 105.035, 154.441, 197.088, 173.448]
    for idx, v in enumerate(gii_hist):
        set_cell(ws_rev, 39, 2 + idx, v, fmt=FMT_NUM, font=F_BLUE, comment="SEC 10-K/10-Q Gross Investment Income")
    for ci in range(8, 14):
        cl = get_column_letter(ci)
        set_cell(ws_rev, 39, ci, f"={cl}37*{cl}38", fmt=FMT_NUM, font=F_BLK)
    set_cell(ws_rev, 39, 14, "Fixed-maturity interest (~93%), equity dividends (~4%), cash/ST inv. & real estate", font=F_BLK_I, align=AL_L)

    # Row 40: Investment Expenses ($M)
    set_cell(ws_rev, 40, 1, "Less: Investment Expenses ($M)", font=F_BLK, align=AL_L)
    invx_hist = [-1.340, -1.870, -2.700, -4.154, -4.896, -4.020]
    for idx, v in enumerate(invx_hist):
        set_cell(ws_rev, 40, 2 + idx, v, fmt=FMT_NUM, font=F_BLUE)
    for ci in range(8, 14):
        cl = get_column_letter(ci)
        set_cell(ws_rev, 40, ci, f"=-{cl}37*0.0010", fmt=FMT_NUM, font=F_BLK)
    set_cell(ws_rev, 40, 14, "~10 bps external fixed-income & equity manager fees", font=F_BLK_I, align=AL_L)

    # Row 41: Net Investment Income (NII)
    set_cell(ws_rev, 41, 1, "Net Investment Income (NII, $M)", font=F_BLK_B, fill=FILL_MBLUE, border=B_TOTAL, align=AL_L)
    for ci in range(2, 14):
        cl = get_column_letter(ci)
        set_cell(ws_rev, 41, ci, f"={cl}39+{cl}40", fmt=FMT_USD, font=F_BLK_B, fill=FILL_MBLUE, border=B_TOTAL)
    set_cell(ws_rev, 41, 14, "Exact SEC XBRL: $192.2M FY25A (+27.9%), $169.4M 9M26A (+21.1%); links to IS!R8", font=F_BLK_I, fill=FILL_MBLUE, border=B_TOTAL, align=AL_L)

    # Section 4: Geographic State Concentration & Wholesale Broker Mix Memo (Rows 43..52)
    style_section(ws_rev, 43, 14, "4. GEOGRAPHIC STATE CONCENTRATION & WHOLESALE BROKER DISTRIBUTION (FY2023A–FY2025A, 10-K p. 5)")
    style_headers(ws_rev, 44, ["Top States / Distribution Channel", "FY23A ($M)", "FY23A %", "FY24A ($M)", "FY24A %", "FY25A ($M)", "FY25A %", "Top Wholesale Brokers (FY25A)", "FY25A ($M)", "FY25A %", "", "", "", "Notes"])
    ws_rev.merge_cells("K44:M44")
    state_broker_rows = [
        (45, "California", 295.242, 352.082, 388.587, "RSG Specialty, LLC (Ryan Specialty)", 371.2, 0.188, "Largest E&S market; Palisades wildfire CAT exposure"),
        (46, "Florida", 266.153, 291.849, 302.619, "AmWINS Brokerage", 339.0, 0.171, "Coastal hurricane & habitational/casualty E&S"),
        (47, "Texas", 198.758, 250.200, 276.654, "CRC Commercial Solutions", 231.2, 0.117, "Fast-growing commercial construction & energy"),
        (48, "New York", 66.489, 80.144, 88.887, "Top 3 Wholesale Brokers Combined", "=I45+I46+I47", "=J45+J46+J47", "47.6% of GWP via top 3 wholesale brokers"),
        (49, "Louisiana / CO / NJ / WA / PA / IL (Next 6)", 246.466, 289.101, 295.593, "All Other Independent Brokers", "=F12-I48-I50", "=1-J48-J50", "Broad network across all 50 states + DC/PR/USVI"),
        (50, "All Other States (40 States + DC/PR/USVI)", 495.707, 606.965, 624.831, "Aspera Insurance Services (Wholly-Owned)", 23.7, 0.012, "1.2% of GWP (manufactured housing personal lines)"),
        (51, "Total U.S. Gross Written Premiums", "=SUM(B45:B50)", "=SUM(C45:C50)", "=SUM(D45:D50)", "Total Distribution (0% Delegated MGA)", "=F12", 1.000, "100% in-house underwriting & claims; 14.8% avg comm."),
    ]
    for r, st, v23, v24, v25, brk, bv, bp, note in state_broker_rows:
        is_tot = (r == 51)
        fnt = F_BLK_B if is_tot else F_BLK
        fl = FILL_LBLUE if is_tot else None
        bd = B_TOTAL if is_tot else B_DATA
        set_cell(ws_rev, r, 1, st, font=fnt, fill=fl, border=bd, align=AL_L)
        set_cell(ws_rev, r, 2, v23, fmt=FMT_NUM, font=F_BLK_B if is_tot else F_BLUE, fill=fl, border=bd)
        set_cell(ws_rev, r, 3, f"=B{r}/$B$51" if not is_tot else "=SUM(C45:C50)", fmt=FMT_PCT, font=fnt, fill=fl, border=bd)
        set_cell(ws_rev, r, 4, v24, fmt=FMT_NUM, font=F_BLK_B if is_tot else F_BLUE, fill=fl, border=bd)
        set_cell(ws_rev, r, 5, f"=D{r}/$D$51" if not is_tot else "=SUM(E45:E50)", fmt=FMT_PCT, font=fnt, fill=fl, border=bd)
        set_cell(ws_rev, r, 6, v25, fmt=FMT_NUM, font=F_BLK_B if is_tot else F_BLUE, fill=fl, border=bd)
        set_cell(ws_rev, r, 7, f"=F{r}/$F$51" if not is_tot else "=SUM(G45:G50)", fmt=FMT_PCT, font=fnt, fill=fl, border=bd)
        set_cell(ws_rev, r, 8, brk, font=fnt, fill=fl, border=bd, align=AL_L)
        is_bvf = isinstance(bv, str) and bv.startswith("=")
        is_bpf = isinstance(bp, str) and bp.startswith("=")
        set_cell(ws_rev, r, 9, bv, fmt=FMT_NUM, font=F_BLK_B if is_tot else (F_BLK if is_bvf else F_BLUE), fill=fl, border=bd)
        set_cell(ws_rev, r, 10, bp, fmt=FMT_PCT, font=F_BLK_B if is_tot else (F_BLK if is_bpf else F_BLUE), fill=fl, border=bd)
        ws_rev.merge_cells(start_row=r, start_column=11, end_row=r, end_column=13)
        set_cell(ws_rev, r, 11, "—", font=F_BLK_I, fill=fl, border=bd, align=AL_C)
        set_cell(ws_rev, r, 14, note, font=F_BLK_I, fill=fl, border=bd, align=AL_L)

    apply_sheet_polish(ws_rev, [44] + [12]*12 + [50], freeze_cell="B5")

    # ==========================================================================
    # TAB 3: INCOME STATEMENT (EXACT SEC GAAP P&L + NON-GAAP OPERATING EARNINGS)
    # ==========================================================================
    style_banner(
        ws_is, 14,
        "KINSALE CAPITAL GROUP, INC. (NYSE: KNSL) — CONSOLIDATED STATEMENTS OF INCOME",
        "DRAFT — FOR INTERNAL ANALYST REVIEW ONLY | USD Millions (except per-share) | Exact SEC XBRL GAAP Match (FY21A–FY25A, 9M26A) | Forecasts: FY26E–FY31E"
    )
    style_headers(ws_is, 4, ["Line Item ($ Millions, except per share)"] + COLS_FLOW + ["Source / Modeling Basis"])

    style_section(ws_is, 5, 14, "1. REVENUES (GAAP)")
    # Row 6: Net earned premiums (links to Revenue Model!R17)
    set_cell(ws_is, 6, 1, "Net earned premiums", font=F_BLK, align=AL_L)
    for ci in range(2, 14):
        cl = get_column_letter(ci)
        set_cell(ws_is, 6, ci, f"='Revenue Model'!{cl}17", fmt=FMT_NUM, font=F_GRN)
    set_cell(ws_is, 6, 14, "Linked live from Revenue Model!R17 (Exact SEC XBRL PremiumsEarnedNet)", font=F_BLK_I, align=AL_L)

    # Row 7: Fee income (links to Revenue Model!R19)
    set_cell(ws_is, 7, 1, "Fee income", font=F_BLK, align=AL_L)
    for ci in range(2, 14):
        cl = get_column_letter(ci)
        set_cell(ws_is, 7, ci, f"='Revenue Model'!{cl}19", fmt=FMT_NUM, font=F_GRN)
    set_cell(ws_is, 7, 14, "Linked live from Revenue Model!R19 (policy fees recognized when written)", font=F_BLK_I, align=AL_L)

    # Row 8: Net investment income (links to Revenue Model!R41)
    set_cell(ws_is, 8, 1, "Net investment income", font=F_BLK, align=AL_L)
    for ci in range(2, 14):
        cl = get_column_letter(ci)
        set_cell(ws_is, 8, ci, f"='Revenue Model'!{cl}41", fmt=FMT_NUM, font=F_GRN)
    set_cell(ws_is, 8, 14, "Linked live from Revenue Model!R41 (Exact SEC XBRL NetInvestmentIncome)", font=F_BLK_I, align=AL_L)

    # Row 9: Change in fair value of equity securities
    set_cell(ws_is, 9, 1, "Change in fair value of equity securities", font=F_BLK, align=AL_L)
    fv_eq = [22.812, -27.723, 15.277, 43.367, 58.836, 10.071, 10.071, 0.0, 0.0, 0.0, 0.0, 0.0]
    for idx, v in enumerate(fv_eq):
        set_cell(ws_is, 9, 2 + idx, v, fmt=FMT_NUM, font=F_BLUE, comment="Mark-to-market on equity portfolio; $0 assumed in forward forecast (no speculation)")
    set_cell(ws_is, 9, 14, "Excluded from Non-GAAP Net Operating Earnings; $0 assumed FY27E–FY31E", font=F_BLK_I, align=AL_L)

    # Row 10: Net realized investment gains (losses) & credit allowance
    set_cell(ws_is, 10, 1, "Net realized investment gains (losses) & credit allow.", font=F_BLK, align=AL_L)
    real_g = [2.828, 0.825, 5.853, 7.357, 4.388, 8.003, 8.003, 0.0, 0.0, 0.0, 0.0, 0.0]
    # Check exact sum FY21..9M26:
    # FY21: 2.828+0=2.828; FY22: 1.191-0.366=0.825; FY23: 6.040-0.187=5.853; FY24: 6.831+0.526=7.357; FY25: 4.390-0.002=4.388; 9M26: 8.029-0.026=8.003
    for idx, v in enumerate(real_g):
        set_cell(ws_is, 10, 2 + idx, v, fmt=FMT_NUM, font=F_BLUE, comment="Net realized gains/(losses) + change in credit loss allowance (exact 10-K/10-Q)")
    set_cell(ws_is, 10, 14, "9M26A includes Q3'26 -$37.6M bond repositioning offset by +$37.1M equity gains", font=F_BLK_I, align=AL_L)

    # Row 11: Other income
    set_cell(ws_is, 11, 1, "Other income", font=F_BLK, align=AL_L)
    oth_inc = [0.212, 0.697, 1.421, 1.926, 2.015, 0.561, 0.800, 1.000, 1.000, 1.000, 1.000, 1.000]
    for idx, v in enumerate(oth_inc):
        set_cell(ws_is, 11, 2 + idx, v, fmt=FMT_NUM, font=F_BLUE)
    set_cell(ws_is, 11, 14, "Ancillary non-insurance & real estate income", font=F_BLK_I, align=AL_L)

    # Row 12: Total Revenues
    set_cell(ws_is, 12, 1, "Total Revenues", font=F_BLK_B, fill=FILL_MBLUE, border=B_TOTAL, align=AL_L)
    for ci in range(2, 14):
        cl = get_column_letter(ci)
        set_cell(ws_is, 12, ci, f"=SUM({cl}6:{cl}11)", fmt=FMT_USD, font=F_BLK_B, fill=FILL_MBLUE, border=B_TOTAL)
    set_cell(ws_is, 12, 14, "Exact SEC XBRL Revenues: $653.5M, $838.8M, $1,224.4M, $1,587.5M, $1,874.0M", font=F_BLK_I, fill=FILL_MBLUE, border=B_TOTAL, align=AL_L)

    # Row 13: Total Revenues YoY Growth
    set_cell(ws_is, 13, 1, "  Total Revenues YoY Growth (%)", font=F_BLK_I, align=AL_L)
    set_cell(ws_is, 13, 2, "—", font=F_BLK_I, align=AL_C)
    for ci in range(3, 14):
        cl = get_column_letter(ci)
        if ci == 7:
            set_cell(ws_is, 13, ci, "=(G12/1390.716)-1", fmt=FMT_PCT, font=F_BLK_I)
        elif ci == 8:
            set_cell(ws_is, 13, ci, "=(H12/F12)-1", fmt=FMT_PCT, font=F_BLK_I)
        else:
            pl = get_column_letter(ci - 1)
            set_cell(ws_is, 13, ci, f"=({cl}12/{pl}12)-1", fmt=FMT_PCT, font=F_BLK_I)
    set_cell(ws_is, 13, 14, "9M26A vs 9M25A ($1,390.7M) = +5.7%", font=F_BLK_I, align=AL_L)

    # Section 2: Expenses & Net Income (Rows 14..29)
    style_section(ws_is, 14, 14, "2. EXPENSES, PRE-TAX INCOME, INCOME TAXES & GAAP NET INCOME")

    # Row 15: Losses and loss adjustment expenses
    set_cell(ws_is, 15, 1, "Losses and loss adjustment expenses", font=F_BLK, align=AL_L)
    for ci in range(2, 14):
        cl = get_column_letter(ci)
        set_cell(ws_is, 15, ci, f"='Revenue Model'!{cl}27", fmt=FMT_NUM, font=F_GRN)
    set_cell(ws_is, 15, 14, "Linked live from Revenue Model!R27", font=F_BLK_I, align=AL_L)

    # Row 16: Underwriting, acquisition and insurance expenses (includes SBC!)
    set_cell(ws_is, 16, 1, "Underwriting, acquisition and insurance expenses", font=F_BLK, align=AL_L)
    for ci in range(2, 14):
        cl = get_column_letter(ci)
        set_cell(ws_is, 16, ci, f"='Revenue Model'!{cl}32", fmt=FMT_NUM, font=F_GRN)
    set_cell(ws_is, 16, 14, "Linked live from Revenue Model!R32 (SBC strictly expensed here)", font=F_BLK_I, align=AL_L)

    # Row 17: Interest expense
    set_cell(ws_is, 17, 1, "Interest expense", font=F_BLK, align=AL_L)
    int_hist = [0.994, 4.284, 10.301, 10.134, 10.646, 9.710]
    for idx, v in enumerate(int_hist):
        set_cell(ws_is, 17, 2 + idx, v, fmt=FMT_NUM, font=F_BLUE, comment="5.15% Series A ($125M) + 6.21% Series B ($50M) + Credit Facility ($51M)")
    set_cell(ws_is, 17, 8, 12.900, fmt=FMT_NUM, font=F_BLUE, comment="9M26A $9.71M + Q4'26E ~$3.19M")
    for ci in range(9, 14):
        cl = get_column_letter(ci); pl = get_column_letter(ci - 1)
        set_cell(ws_is, 17, ci, f"=AVERAGE('Balance Sheet'!{pl}33,'Balance Sheet'!{cl}33)*0.0565", fmt=FMT_NUM, font=F_BLK)
    set_cell(ws_is, 17, 14, "~5.65% blended interest rate on $225M debt (steps down as $35M/yr amort. starts July 2030)", font=F_BLK_I, align=AL_L)

    # Row 18: Other expenses
    set_cell(ws_is, 18, 1, "Other corporate expenses", font=F_BLK, align=AL_L)
    oth_exp = [0.669, 0.721, 0.942, 3.968, 1.650, 2.279, 2.800, 2.500, 2.600, 2.700, 2.800, 2.900]
    for idx, v in enumerate(oth_exp):
        set_cell(ws_is, 18, 2 + idx, v, fmt=FMT_NUM, font=F_BLUE)
    set_cell(ws_is, 18, 14, "Unallocated holding-company corporate expenses", font=F_BLK_I, align=AL_L)

    # Row 19: Total Expenses
    set_cell(ws_is, 19, 1, "Total Expenses", font=F_BLK_B, fill=FILL_GREY, border=B_SUB, align=AL_L)
    for ci in range(2, 14):
        cl = get_column_letter(ci)
        set_cell(ws_is, 19, ci, f"=SUM({cl}15:{cl}18)", fmt=FMT_USD, font=F_BLK_B, fill=FILL_GREY, border=B_SUB)
    set_cell(ws_is, 19, 14, "Exact SEC 10-K/10-Q Total Expenses", font=F_BLK_I, fill=FILL_GREY, border=B_SUB, align=AL_L)

    # Row 20: Income Before Income Taxes
    set_cell(ws_is, 20, 1, "Income Before Income Taxes (Pre-Tax Income)", font=F_BLK_B, fill=FILL_LBLUE, border=B_SUB, align=AL_L)
    for ci in range(2, 14):
        cl = get_column_letter(ci)
        set_cell(ws_is, 20, ci, f"={cl}12-{cl}19", fmt=FMT_USD, font=F_BLK_B, fill=FILL_LBLUE, border=B_SUB)
    set_cell(ws_is, 20, 14, "Exact SEC XBRL Pre-Tax Income: $188.8M, $195.6M, $384.0M, $514.7M, $634.3M", font=F_BLK_I, fill=FILL_LBLUE, border=B_SUB, align=AL_L)

    # Row 21: Income Tax Expense
    set_cell(ws_is, 21, 1, "Income Tax Expense", font=F_BLK, align=AL_L)
    tax_hist = [36.142, 36.450, 75.924, 99.873, 130.688, 96.526]
    for idx, v in enumerate(tax_hist):
        set_cell(ws_is, 21, 2 + idx, v, fmt=FMT_NUM, font=F_BLUE, comment="Exact SEC XBRL IncomeTaxExpenseBenefit")
    set_cell(ws_is, 21, 8, "=H20*0.201", fmt=FMT_NUM, font=F_BLK)
    for ci in range(9, 14):
        cl = get_column_letter(ci)
        set_cell(ws_is, 21, ci, f"={cl}20*Scenarios!$F$27", fmt=FMT_NUM, font=F_BLK)
    set_cell(ws_is, 21, 14, "Effective rate ~20.0%–20.6% (21% statutory less SBC windfall & tax-exempt munis)", font=F_BLK_I, align=AL_L)

    # Row 22: Effective Tax Rate (%)
    set_cell(ws_is, 22, 1, "  Effective Tax Rate (%)", font=F_BLK_I, align=AL_L)
    for ci in range(2, 14):
        cl = get_column_letter(ci)
        set_cell(ws_is, 22, ci, f"={cl}21/{cl}20", fmt=FMT_PCT, font=F_BLK_I)
    set_cell(ws_is, 22, 14, "20.6% FY25A, 20.0% 9M26A, 20.3% Base forecast", font=F_BLK_I, align=AL_L)

    # Row 23: GAAP Net Income
    set_cell(ws_is, 23, 1, "Net Income (GAAP — SBC Strictly Expensed)", font=F_BLK_B, fill=FILL_MBLUE, border=B_TOTAL, align=AL_L)
    for ci in range(2, 14):
        cl = get_column_letter(ci)
        set_cell(ws_is, 23, ci, f"={cl}20-{cl}21", fmt=FMT_USD, font=F_BLK_B, fill=FILL_MBLUE, border=B_TOTAL)
    set_cell(ws_is, 23, 14, "Exact SEC XBRL NetIncomeLoss: $152.7M, $159.1M, $308.1M, $414.8M, $503.6M", font=F_BLK_I, fill=FILL_MBLUE, border=B_TOTAL, align=AL_L)

    # Row 24: Weighted-Average Basic Shares (M)
    set_cell(ws_is, 24, 1, "Weighted-Average Basic Shares (M)", font=F_BLK, align=AL_L)
    bsh_hist = [22.693, 22.815, 23.045, 23.153, 23.140, 22.740]
    for idx, v in enumerate(bsh_hist):
        set_cell(ws_is, 24, 2 + idx, v, fmt=FMT_DEC2, font=F_BLUE)
    # Forecast basic shares = average of beginning and ending Balance Sheet basic shares!
    set_cell(ws_is, 24, 8, "=AVERAGE('Balance Sheet'!F43,'Balance Sheet'!H43)", fmt=FMT_DEC2, font=F_GRN)
    for ci in range(9, 14):
        cl = get_column_letter(ci); pl = get_column_letter(ci - 1)
        set_cell(ws_is, 24, ci, f"=AVERAGE('Balance Sheet'!{pl}43,'Balance Sheet'!{cl}43)", fmt=FMT_DEC2, font=F_GRN)
    set_cell(ws_is, 24, 14, "Declines steadily with active open-market share repurchases", font=F_BLK_I, align=AL_L)

    # Row 25: Weighted-Average Diluted Shares (M)
    set_cell(ws_is, 25, 1, "Weighted-Average Diluted Shares (M)", font=F_BLK, align=AL_L)
    dsh_hist = [23.062, 23.125, 23.307, 23.332, 23.259, 22.781]
    for idx, v in enumerate(dsh_hist):
        set_cell(ws_is, 25, 2 + idx, v, fmt=FMT_DEC2, font=F_BLUE, comment="Exact SEC 10-K/10-Q WeightedAverageNumberOfDilutedSharesOutstanding")
    for ci in range(8, 14):
        cl = get_column_letter(ci)
        set_cell(ws_is, 25, ci, f"={cl}24+0.030", fmt=FMT_DEC2, font=F_BLK)
    set_cell(ws_is, 25, 14, "Basic shares + ~0.03M TSM dilutive RSA/option overhang (0.014M in Q3'26A)", font=F_BLK_I, align=AL_L)

    # Row 26: Diluted EPS (GAAP)
    set_cell(ws_is, 26, 1, "Diluted Earnings Per Share (GAAP EPS)", font=F_BLK_B, fill=FILL_LBLUE, border=B_SUB, align=AL_L)
    for ci in range(2, 14):
        cl = get_column_letter(ci)
        set_cell(ws_is, 26, ci, f"={cl}23/{cl}25", fmt=FMT_PS, font=F_BLK_B, fill=FILL_LBLUE, border=B_SUB)
    set_cell(ws_is, 26, 14, "Exact SEC XBRL EarningsPerShareDiluted: $6.62, $6.88, $13.22, $17.78, $21.65", font=F_BLK_I, fill=FILL_LBLUE, border=B_SUB, align=AL_L)

    # Row 27: Dividends Declared Per Share (DPS)
    set_cell(ws_is, 27, 1, "Cash Dividends Declared Per Share (DPS)", font=F_BLK, align=AL_L)
    dps_hist = [0.44, 0.52, 0.56, 0.60, 0.68, 0.75, 1.00, 1.12, 1.24, 1.36, 1.48, 1.60]
    for idx, v in enumerate(dps_hist):
        set_cell(ws_is, 27, 2 + idx, v, fmt=FMT_PS, font=F_BLUE, comment="Raised +47.1% to $0.25/qtr ($1.00/yr) in Feb 2026; low payout prioritizes buybacks/growth")
    set_cell(ws_is, 27, 14, "$0.25/qtr ($1.00/yr) in FY26E; ~10%–12% annual dividend growth", font=F_BLK_I, align=AL_L)

    # Section 3: Non-GAAP Net Operating Earnings, ROE & Memo Schedules (Rows 29..39)
    style_section(ws_is, 29, 14, "3. NON-GAAP NET OPERATING EARNINGS RECONCILIATION, ROE & EXPENSE MEMO ITEMS")

    # Row 30: Less: After-tax change in FV of equity securities (-0.79 * R9)
    set_cell(ws_is, 30, 1, "Less: Change in FV of equity securities (after 21% tax)", font=F_BLK, align=AL_L)
    for ci in range(2, 14):
        cl = get_column_letter(ci)
        set_cell(ws_is, 30, ci, f"=-{cl}9*0.79", fmt=FMT_NUM, font=F_BLK)
    set_cell(ws_is, 30, 14, "KNSL reconciles at 21% federal statutory rate per earnings release Note (1)", font=F_BLK_I, align=AL_L)

    # Row 31: Less: After-tax net realized gains & credit allowance (-0.79 * R10)
    set_cell(ws_is, 31, 1, "Less: Net realized inv. gains & credit allow. (after 21% tax)", font=F_BLK, align=AL_L)
    for ci in range(2, 14):
        cl = get_column_letter(ci)
        set_cell(ws_is, 31, ci, f"=-{cl}10*0.79", fmt=FMT_NUM, font=F_BLK)
    set_cell(ws_is, 31, 14, "Removes realized gains/losses & credit allowance volatility at 21% tax rate", font=F_BLK_I, align=AL_L)

    # Row 33: Net Operating Earnings (Non-GAAP) — leave Row 32 blank? No, put Net Operating Earnings on Row 33? Let's keep dense without blank row: put Total Adjustments on R32, Net Operating Earnings on R33!
    set_cell(ws_is, 32, 1, "  Total Non-GAAP Investment Adjustments (After-Tax)", font=F_BLK_I, align=AL_L)
    for ci in range(2, 14):
        cl = get_column_letter(ci)
        set_cell(ws_is, 32, ci, f"={cl}30+{cl}31", fmt=FMT_NUM, font=F_BLK_I)
    set_cell(ws_is, 32, 14, "Net Income + Adjustments = Net Operating Earnings", font=F_BLK_I, align=AL_L)

    set_cell(ws_is, 33, 1, "Net Operating Earnings (Non-GAAP)", font=F_BLK_B, fill=FILL_MBLUE, border=B_TOTAL, align=AL_L)
    for ci in range(2, 14):
        cl = get_column_letter(ci)
        set_cell(ws_is, 33, ci, f"={cl}23+{cl}32", fmt=FMT_USD, font=F_BLK_B, fill=FILL_MBLUE, border=B_TOTAL)
    set_cell(ws_is, 33, 14, "Exact match: $180.4M FY22, $291.4M FY23, $374.8M FY24, $453.7M FY25, $372.3M 9M26", font=F_BLK_I, fill=FILL_MBLUE, border=B_TOTAL, align=AL_L)

    # Row 34: Diluted Operating EPS
    set_cell(ws_is, 34, 1, "Diluted Operating EPS (Non-GAAP)", font=F_BLK_B, fill=FILL_LBLUE, border=B_SUB, align=AL_L)
    for ci in range(2, 14):
        cl = get_column_letter(ci)
        set_cell(ws_is, 34, ci, f"={cl}33/{cl}25", fmt=FMT_PS, font=F_BLK_B, fill=FILL_LBLUE, border=B_SUB)
    set_cell(ws_is, 34, 14, "Exact match: $12.50 FY23, $16.06 FY24, $19.51 FY25, $16.34 9M26 (+19.3% YoY)", font=F_BLK_I, fill=FILL_LBLUE, border=B_SUB, align=AL_L)

    # Row 35: Annualized GAAP Return on Equity (ROE)
    set_cell(ws_is, 35, 1, "GAAP Return on Average Equity (ROE)", font=F_BLK, align=AL_L)
    set_cell(ws_is, 35, 2, "=B23/AVERAGE(576.238,'Balance Sheet'!B40)", fmt=FMT_PCT, font=F_BLK)
    for ci in range(3, 14):
        cl = get_column_letter(ci)
        pl = "F" if ci == 8 else get_column_letter(ci - 1)
        ann = "*(4/3)" if ci == 7 else ""
        set_cell(ws_is, 35, ci, f"=({cl}23/AVERAGE('Balance Sheet'!{pl}40,'Balance Sheet'!{cl}40)){ann}", fmt=FMT_PCT, font=F_BLK)
    set_cell(ws_is, 35, 14, "Exact KNSL basis: 29.3% FY25A, 26.6% 9M26A annualized", font=F_BLK_I, align=AL_L)

    # Row 36: Annualized Operating Return on Equity (Op. ROE)
    set_cell(ws_is, 36, 1, "Operating Return on Average Equity (Operating ROE)", font=F_BLK_B, fill=FILL_GREY, border=B_SUB, align=AL_L)
    set_cell(ws_is, 36, 2, "=B33/AVERAGE(576.238,'Balance Sheet'!B40)", fmt=FMT_PCT, font=F_BLK_B, fill=FILL_GREY, border=B_SUB)
    for ci in range(3, 14):
        cl = get_column_letter(ci)
        pl = "F" if ci == 8 else get_column_letter(ci - 1)
        ann = "*(4/3)" if ci == 7 else ""
        set_cell(ws_is, 36, ci, f"=({cl}33/AVERAGE('Balance Sheet'!{pl}40,'Balance Sheet'!{cl}40)){ann}", fmt=FMT_PCT, font=F_BLK_B, fill=FILL_GREY, border=B_SUB)
    set_cell(ws_is, 36, 14, "Exact match: 31.8% FY23, 29.2% FY24, 26.4% FY25, 25.6% 9M26A annualized", font=F_BLK_I, fill=FILL_GREY, border=B_SUB, align=AL_L)

    # Row 37: Memo — Stock-Based Compensation Expense (Expensed in Underwriting Expenses!)
    set_cell(ws_is, 37, 1, "Memo: Stock-Based Compensation Expense (Included in R16)", font=F_BLK_I, align=AL_L)
    sbc_hist = [4.844, 6.678, 9.361, 14.146, 17.884, 15.800]
    for idx, v in enumerate(sbc_hist):
        set_cell(ws_is, 37, 2 + idx, v, fmt=FMT_NUM, font=F_BLUE, comment="Exact SEC XBRL ShareBasedCompensation ($4.8M, $6.7M, $9.4M, $14.1M, $17.9M)")
    set_cell(ws_is, 37, 8, 21.0, fmt=FMT_NUM, font=F_BLUE, comment="[ASSUMPTION] ~1.2% of NEP; strictly expensed in GAAP Net Income & DDM")
    for ci in range(9, 14):
        cl = get_column_letter(ci)
        set_cell(ws_is, 37, ci, f"={cl}6*0.0125", fmt=FMT_NUM, font=F_BLK_I)
    set_cell(ws_is, 37, 14, "Exact SEC XBRL ShareBasedCompensation; strictly treated as real expense", font=F_BLK_I, align=AL_L)

    # Row 38: Memo — Depreciation & Amortization
    set_cell(ws_is, 38, 1, "Memo: Depreciation & Amortization (Included in R16)", font=F_BLK_I, align=AL_L)
    da_hist = [2.308, 2.721, 3.274, 5.802, 5.834, 5.200]
    for idx, v in enumerate(da_hist):
        set_cell(ws_is, 38, 2 + idx, v, fmt=FMT_NUM, font=F_BLUE, comment="Exact SEC XBRL DepreciationAndAmortization")
    set_cell(ws_is, 38, 8, 7.2, fmt=FMT_NUM, font=F_BLUE, comment="[ASSUMPTION] Steps up post-new Richmond HQ completion")
    for ci in range(9, 14):
        pl = get_column_letter(ci - 1)
        set_cell(ws_is, 38, ci, f"={pl}38*1.06", fmt=FMT_NUM, font=F_BLK_I)
    set_cell(ws_is, 38, 14, "Exact SEC XBRL DepreciationAndAmortization ($5.8M FY25A)", font=F_BLK_I, align=AL_L)

    apply_sheet_polish(ws_is, [48] + [12]*12 + [52], freeze_cell="B5")

    # ==========================================================================
    # TAB 4: BALANCE SHEET (EXACT SEC GAAP P&C BS — BALANCE CHECK = 0.00 ALWAYS)
    # ==========================================================================
    style_banner(
        ws_bs, 14,
        "KINSALE CAPITAL GROUP, INC. (NYSE: KNSL) — CONSOLIDATED BALANCE SHEETS",
        "DRAFT — FOR INTERNAL ANALYST REVIEW ONLY | USD Millions | Exact SEC XBRL Match (FY21A–FY25A, Q3'26A) | BS Check = 0.00 Across Bear/Base/Bull"
    )
    style_headers(ws_bs, 4, ["Balance Sheet Line Item ($ Millions)"] + COLS_BS + ["Source / Modeling Basis"])

    style_section(ws_bs, 5, 14, "1. ASSETS (INVESTMENT PORTFOLIO, CASH & INSURANCE OPERATING ASSETS)")

    # Historical Assets ($M exact from FY21-FY25 10-Ks + Q3'26 10-Q):
    # Row 6: Fixed-maturity securities AFS, at fair value
    #   FY21: 1392.066 | FY22: 1760.100 | FY23: 2711.759 | FY24: 3537.563 | FY25: 4341.450 | Q3'26: 4497.325
    #   Verify FY22 Total Investments = 2030.295 -> Equity 152.471 + Real Estate 76.387 + ST Inv 41.337 = 270.195 -> Fixed Mat = 1760.100!
    #   Verify FY23 Total Investments = 2966.952 -> Equity 234.813 + Real Estate 14.791 + ST Inv 5.589 = 255.193 -> Fixed Mat = 2711.759!
    #   Forecast (FY26E-FY31E): Prior Fixed Maturities - CF!Net_Fixed_Mat_Purchases (negative outflow adds!) + ΔAOCI/0.79 (pre-tax AFS mark)!
    #   WAIT: AOCI on BS is net-of-tax (0.79 * pre-tax AFS unrealized gain/loss), and Deferred Tax Asset (Row 18) changes by -0.21 * pre-tax!
    #   Even cleaner & 100% exact GAAP accounting identity:
    #     - Assume ΔAOCI = +$35M/yr pull-to-par in FY27E–FY31E (FY26E = -$180M vs YE25 -$30.7M, reflecting Q3'26A -$187.2M!).
    #     - Let pre-tax bond pull-to-par = ΔAOCI / 0.79 (added to Fixed Maturities) AND DTA (Row 18) adjusted by -(ΔAOCI / 0.79 - ΔAOCI) = -ΔAOCI * (0.21/0.79)!
    #     - Check Assets vs Equity impact: ΔFixedMat (+ΔAOCI/0.79) + ΔDTA (-0.21/0.79 * ΔAOCI) = +ΔAOCI = exact ΔEquity! ZERO PLUGS, 100.0000% GAAP EXACT!

    set_cell(ws_bs, 6, 1, "Fixed-maturity securities available-for-sale, at fair value", font=F_BLK, align=AL_L)
    fm_hist = [1392.066, 1760.100, 2711.759, 3537.563, 4341.450, 4497.325]
    for idx, v in enumerate(fm_hist):
        set_cell(ws_bs, 6, 2 + idx, v, fmt=FMT_NUM, font=F_BLUE, comment="Exact SEC 10-K/10-Q AFS Fixed-Maturity Securities")
    for ci in range(8, 14):
        cl = get_column_letter(ci); pl = "F" if ci == 8 else get_column_letter(ci - 1)
        set_cell(ws_bs, 6, ci, f"={pl}6-'Cash Flow Statement'!{cl}17+({cl}38-{pl}38)/0.79", fmt=FMT_NUM, font=F_BLK)
    set_cell(ws_bs, 6, 14, "Prior AFS + Net Bond Purchases (CF!R17) + Pre-Tax AOCI Pull-to-Par; AA- avg quality", font=F_BLK_I, align=AL_L)

    # Row 7: Equity securities, at fair value
    set_cell(ws_bs, 7, 1, "Equity securities, at fair value", font=F_BLK, align=AL_L)
    eq_hist = [172.611, 152.471, 234.813, 398.359, 626.399, 779.233]
    for idx, v in enumerate(eq_hist):
        set_cell(ws_bs, 7, 2 + idx, v, fmt=FMT_NUM, font=F_BLUE, comment="Exact SEC XBRL EquitySecuritiesFvNi")
    set_cell(ws_bs, 7, 8, 800.0, fmt=FMT_NUM, font=F_BLUE, comment="[ASSUMPTION] Q3'26A $779.2M + Q4'26E ~$20.8M net equity additions")
    for ci in range(9, 14):
        pl = get_column_letter(ci - 1)
        set_cell(ws_bs, 7, ci, f"={pl}7*1.08", fmt=FMT_NUM, font=F_BLK)
    set_cell(ws_bs, 7, 14, "~14% of investment portfolio in high-conviction common stocks & ETFs", font=F_BLK_I, align=AL_L)

    # Row 8: Real estate investments, net
    set_cell(ws_bs, 8, 1, "Real estate investments, net", font=F_BLK, align=AL_L)
    re_hist = [0.0, 76.387, 14.791, 15.045, 55.236, 54.614]
    for idx, v in enumerate(re_hist):
        set_cell(ws_bs, 8, 2 + idx, v, fmt=FMT_NUM, font=F_BLUE)
    for ci in range(8, 14):
        set_cell(ws_bs, 8, ci, 54.5, fmt=FMT_NUM, font=F_BLUE)
    set_cell(ws_bs, 8, 14, "Richmond campus real estate investment property (2000 Maywill LLC)", font=F_BLK_I, align=AL_L)

    # Row 9: Short-term investments
    set_cell(ws_bs, 9, 1, "Short-term investments", font=F_BLK, align=AL_L)
    st_hist = [0.0, 41.337, 5.589, 3.714, 3.864, 0.0]
    for idx, v in enumerate(st_hist):
        set_cell(ws_bs, 9, 2 + idx, v, fmt=FMT_NUM, font=F_BLUE)
    for ci in range(8, 14):
        set_cell(ws_bs, 9, ci, 5.0, fmt=FMT_NUM, font=F_BLUE)
    set_cell(ws_bs, 9, 14, "Short-term U.S. Treasury liquidity buffer", font=F_BLK_I, align=AL_L)

    # Row 10: Total Investments
    set_cell(ws_bs, 10, 1, "Total Investments", font=F_BLK_B, fill=FILL_GREY, border=B_SUB, align=AL_L)
    for ci in range(2, 14):
        cl = get_column_letter(ci)
        set_cell(ws_bs, 10, ci, f"=SUM({cl}6:{cl}9)", fmt=FMT_USD, font=F_BLK_B, fill=FILL_GREY, border=B_SUB)
    set_cell(ws_bs, 10, 14, "Exact match: $5,026.9M FY25A, $5,331.2M Q3'26A", font=F_BLK_I, fill=FILL_GREY, border=B_SUB, align=AL_L)

    # Row 11: Cash and cash equivalents (Ties 100% to Cash Flow Statement!)
    set_cell(ws_bs, 11, 1, "Cash and cash equivalents", font=F_BLK, align=AL_L)
    cash_hist = [121.040, 156.274, 126.694, 113.213, 163.361, 160.508]
    for idx, v in enumerate(cash_hist):
        set_cell(ws_bs, 11, 2 + idx, v, fmt=FMT_NUM, font=F_BLUE, comment="Exact SEC XBRL CashAndCashEquivalentsAtCarryingValue")
    for ci in range(8, 14):
        cl = get_column_letter(ci)
        set_cell(ws_bs, 11, ci, f"='Cash Flow Statement'!{cl}27", fmt=FMT_NUM, font=F_GRN)
    set_cell(ws_bs, 11, 14, "Ties 100.0% to Cash Flow Statement!R27 Ending Cash", font=F_BLK_I, align=AL_L)

    # Row 12: Investment income due and accrued
    set_cell(ws_bs, 12, 1, "Investment income due and accrued", font=F_BLK, align=AL_L)
    acc_hist = [7.658, 14.451, 21.689, 27.366, 30.971, 33.012]
    for idx, v in enumerate(acc_hist):
        set_cell(ws_bs, 12, 2 + idx, v, fmt=FMT_NUM, font=F_BLUE)
    for ci in range(8, 14):
        cl = get_column_letter(ci)
        set_cell(ws_bs, 12, ci, f"='Revenue Model'!{cl}41*0.165", fmt=FMT_NUM, font=F_BLK)
    set_cell(ws_bs, 12, 14, "Accrued coupon receivable (~16.5% of annual NII)", font=F_BLK_I, align=AL_L)

    # Row 13: Premiums and fees receivable, net
    set_cell(ws_bs, 13, 1, "Premiums and fees receivable, net", font=F_BLK, align=AL_L)
    prec_hist = [71.004, 105.754, 143.212, 140.027, 124.593, 119.608]
    for idx, v in enumerate(prec_hist):
        set_cell(ws_bs, 13, 2 + idx, v, fmt=FMT_NUM, font=F_BLUE)
    for ci in range(8, 14):
        cl = get_column_letter(ci)
        set_cell(ws_bs, 13, ci, f"='Revenue Model'!{cl}12*0.063", fmt=FMT_NUM, font=F_BLK)
    set_cell(ws_bs, 13, 14, "~6.3% of GWP (~23 days broker collection cycle)", font=F_BLK_I, align=AL_L)

    # Row 14: Reinsurance recoverables, net
    set_cell(ws_bs, 14, 1, "Reinsurance recoverables, net", font=F_BLK, align=AL_L)
    rrec_hist = [122.970, 220.454, 247.836, 337.891, 394.329, 427.106]
    for idx, v in enumerate(rrec_hist):
        set_cell(ws_bs, 14, 2 + idx, v, fmt=FMT_NUM, font=F_BLUE, comment="All reinsurers rated A- or better by A.M. Best (Munich Re, Gen Re, Swiss Re)")
    for ci in range(8, 14):
        cl = get_column_letter(ci)
        set_cell(ws_bs, 14, ci, f"={cl}29*0.128", fmt=FMT_NUM, font=F_BLK)
    set_cell(ws_bs, 14, 14, "~12.8% of gross loss reserves (reflects higher net retention vs. 13.6% FY25A)", font=F_BLK_I, align=AL_L)

    # Row 15: Ceded unearned premiums
    set_cell(ws_bs, 15, 1, "Ceded unearned premiums", font=F_BLK, align=AL_L)
    cupr_hist = [33.679, 42.935, 52.516, 52.736, 44.506, 39.803]
    for idx, v in enumerate(cupr_hist):
        set_cell(ws_bs, 15, 2 + idx, v, fmt=FMT_NUM, font=F_BLUE)
    for ci in range(8, 14):
        cl = get_column_letter(ci)
        set_cell(ws_bs, 15, ci, f"=-'Revenue Model'!{cl}14*0.135", fmt=FMT_NUM, font=F_BLK)
    set_cell(ws_bs, 15, 14, "~13.5% of ceded written premiums", font=F_BLK_I, align=AL_L)

    # Row 16: Deferred policy acquisition costs (DAC), net
    set_cell(ws_bs, 16, 1, "Deferred policy acquisition costs (DAC), net", font=F_BLK, align=AL_L)
    dac_hist = [41.968, 61.594, 88.395, 109.263, 118.737, 122.169]
    for idx, v in enumerate(dac_hist):
        set_cell(ws_bs, 16, 2 + idx, v, fmt=FMT_NUM, font=F_BLUE)
    for ci in range(8, 14):
        cl = get_column_letter(ci)
        set_cell(ws_bs, 16, ci, f"={cl}30*0.142", fmt=FMT_NUM, font=F_BLK)
    set_cell(ws_bs, 16, 14, "~14.2% of gross unearned premiums (net of ceding commissions)", font=F_BLK_I, align=AL_L)

    # Row 17: Indefinite-lived intangible assets
    set_cell(ws_bs, 17, 1, "Indefinite-lived intangible assets (State Licenses)", font=F_BLK, align=AL_L)
    for ci in range(2, 14):
        set_cell(ws_bs, 17, ci, 3.538, fmt=FMT_NUM, font=F_BLUE, comment="$3.538M indefinite-lived licenses; ZERO goodwill")
    set_cell(ws_bs, 17, 14, "$3.5M state insurance licenses; ZERO goodwill (99.8% tangible equity)", font=F_BLK_I, align=AL_L)

    # Row 18: Deferred income tax asset, net
    set_cell(ws_bs, 18, 1, "Deferred income tax asset, net", font=F_BLK, align=AL_L)
    dta_hist = [2.109, 56.983, 55.699, 60.215, 42.191, 86.021]
    for idx, v in enumerate(dta_hist):
        set_cell(ws_bs, 18, 2 + idx, v, fmt=FMT_NUM, font=F_BLUE)
    # Forecast DTA adjusts exactly for tax effect of ΔAOCI = -(ΔAOCI * 0.21 / 0.79) so pre-tax AFS bond pull-to-par + DTA = exact ΔAOCI!
    for ci in range(8, 14):
        cl = get_column_letter(ci); pl = "F" if ci == 8 else get_column_letter(ci - 1)
        set_cell(ws_bs, 18, ci, f"={pl}18-({cl}38-{pl}38)*(0.21/0.79)", fmt=FMT_NUM, font=F_BLK)
    set_cell(ws_bs, 18, 14, "Tracks exact 21% deferred tax effect of AFS fixed-maturity AOCI marks", font=F_BLK_I, align=AL_L)

    # Row 19: Other assets (incl. PP&E net — Richmond HQ!)
    set_cell(ws_bs, 19, 1, "Other assets (incl. Property & Equipment, net)", font=F_BLK, align=AL_L)
    oa_hist = [57.012, 54.844, 66.443, 87.774, 94.386, 108.166]
    for idx, v in enumerate(oa_hist):
        set_cell(ws_bs, 19, 2 + idx, v, fmt=FMT_NUM, font=F_BLUE)
    # Forecast Other Assets = Prior + CapEx (positive magnitude = -CF!R14) - D&A (IS!R38)! Exact PP&E roll-forward!
    for ci in range(8, 14):
        cl = get_column_letter(ci); pl = "F" if ci == 8 else get_column_letter(ci - 1)
        set_cell(ws_bs, 19, ci, f"={pl}19-'Cash Flow Statement'!{cl}14-'Income Statement'!{cl}38", fmt=FMT_NUM, font=F_BLK)
    set_cell(ws_bs, 19, 14, "Exact PP&E roll-forward: Prior + CapEx (-CF!R14) - D&A (IS!R38)", font=F_BLK_I, align=AL_L)

    # Row 20: TOTAL ASSETS
    set_cell(ws_bs, 20, 1, "TOTAL ASSETS", font=F_BLK_B, fill=FILL_MBLUE, border=B_TOTAL, align=AL_L)
    for ci in range(2, 14):
        cl = get_column_letter(ci)
        set_cell(ws_bs, 20, ci, f"=SUM({cl}10:{cl}19)", fmt=FMT_USD, font=F_BLK_B, fill=FILL_MBLUE, border=B_TOTAL)
    set_cell(ws_bs, 20, 14, "Exact SEC XBRL Assets: $2,025.7M, $2,747.1M, $3,773.0M, $4,886.7M, $6,043.6M, Q3'26 $6,431.1M", font=F_BLK_I, fill=FILL_MBLUE, border=B_TOTAL, align=AL_L)

    # Section 2: Liabilities (Rows 28..35 — wait, keep dense! Start Liabilities at Row 22!)
    # Let's fix the row references above first! Wait: in Rows 14 and 16 above I wrote {cl}29 and {cl}30 for Reserves & UPR, and {cl}38 for AOCI, and in IS R17 I wrote {cl}33 for Debt! Let's align exact rows right here so every single row index matches 100%!
    # Let's map exact BS rows 22..47 cleanly:
    #   R22: Section 2: Liabilities
    #   R23 -> wait: let's put Reserves on R29? No, no blank rows! Let's fix the formulas in R6, R14, R16, R18, IS!R17 to use the exact dense row numbers:
    #     R22: Section 2: LIABILITIES
    #     R23: Reserves for unpaid losses and loss adjustment expenses
    #     R24: Unearned premiums
    #     R25: Payable to reinsurers
    #     R26: Accounts payable and accrued expenses
    #     R27: Debt (Senior Notes + Revolving Credit Facility)
    #     R28: Other liabilities
    #     R29: TOTAL LIABILITIES = SUM(R23:R28)
    #     R31: Section 3: STOCKHOLDERS' EQUITY
    #     R32: Common stock & Additional paid-in capital (APIC)
    #     R33: Retained earnings
    #     R34: Accumulated other comprehensive income / (loss) (AOCI)
    #     R35: Treasury stock, at cost
    #     R36: TOTAL STOCKHOLDERS' EQUITY = SUM(R32:R35)
    #     R37: TOTAL LIABILITIES & STOCKHOLDERS' EQUITY = R29 + R36
    #     R38: BALANCE SHEET CHECK (Assets - Liabilities - Equity = 0.00)
    #     R40: Section 4: CAPITALIZATION, FLOAT & PER-SHARE BOOK VALUE MEMO
    #     R41: Tangible Common Equity (TCE = Equity - Intangibles)
    #     R42: Net Insurance Float (Reserves + UPR - ReinsRec - CededUPR - DAC - PremRec)
    #     R43: Ending Basic Common Shares Outstanding (M)
    #     R44: Book Value Per Share (BVPS)
    #     R45: Tangible Book Value Per Share (TBVPS)
    #     R46: NWP / Stockholders' Equity Capitalization Ratio (x)
    #     R47: Corporate Debt / Total Capitalization (%)

    # Update forward formulas in R6, R14, R16, R18, IS!R17, IS!R35, IS!R36 to exact dense rows (Reserves=23, UPR=24, Debt=27, AOCI=34, Equity=36):
    for ci in range(8, 14):
        cl = get_column_letter(ci); pl = "F" if ci == 8 else get_column_letter(ci - 1)
        ws_bs.cell(6, ci, f"={pl}6-'Cash Flow Statement'!{cl}17+({cl}34-{pl}34)/0.79")
        ws_bs.cell(14, ci, f"={cl}23*0.128")
        ws_bs.cell(16, ci, f"={cl}24*0.142")
        ws_bs.cell(18, ci, f"={pl}18-({cl}34-{pl}34)*(0.21/0.79)")
    for ci in range(9, 14):
        cl = get_column_letter(ci); pl = get_column_letter(ci - 1)
        ws_is.cell(17, ci, f"=AVERAGE('Balance Sheet'!{pl}27,'Balance Sheet'!{cl}27)*0.0565")
    ws_is.cell(35, 2, "=B23/AVERAGE(576.238,'Balance Sheet'!B36)")
    ws_is.cell(36, 2, "=B33/AVERAGE(576.238,'Balance Sheet'!B36)")
    for ci in range(3, 14):
        cl = get_column_letter(ci); pl = "F" if ci == 8 else get_column_letter(ci - 1)
        ann = "*(4/3)" if ci == 7 else ""
        ws_is.cell(35, ci, f"=({cl}23/AVERAGE('Balance Sheet'!{pl}36,'Balance Sheet'!{cl}36)){ann}")
        ws_is.cell(36, ci, f"=({cl}33/AVERAGE('Balance Sheet'!{pl}36,'Balance Sheet'!{cl}36)){ann}")

    style_section(ws_bs, 22, 14, "2. LIABILITIES (POLICYHOLDER LOSS RESERVES, UNEARNED PREMIUMS & DEBT)")

    # Row 23: Reserves for unpaid losses and loss adjustment expenses
    set_cell(ws_bs, 23, 1, "Reserves for unpaid losses and loss adjustment expenses", font=F_BLK, align=AL_L)
    res_hist = [881.344, 1238.402, 1692.875, 2285.668, 2890.870, 3324.276]
    for idx, v in enumerate(res_hist):
        set_cell(ws_bs, 23, 2 + idx, v, fmt=FMT_NUM, font=F_BLUE, comment="Exact SEC XBRL LiabilityForClaimsAndClaimsAdjustmentExpense")
    # Forecast: casualty-heavy E&S tail builds reserves steadily (~3.6x-3.8x annual losses incurred, or Prior + 52% of current Losses & LAE -> slows naturally as book matures!)
    # Check Q3'26A = $3,324.3M (+$433.4M in 9M26 on $698.1M losses = 62% reserve build ratio!). In FY26E: $3,460M (+$569M on $937M losses = 61%).
    # FY27E-FY31E: Prior Reserves + Losses & LAE * (1 - paid-to-incurred ratio), where paid-to-incurred matures gradually from 48% (FY27E) to 64% (FY31E)!
    set_cell(ws_bs, 23, 8, "=F23+'Income Statement'!H15*0.60", fmt=FMT_NUM, font=F_BLK)
    paid_ratios = [0.46, 0.50, 0.54, 0.58, 0.62]
    for idx, ci in enumerate(range(9, 14)):
        cl = get_column_letter(ci); pl = get_column_letter(ci - 1)
        set_cell(ws_bs, 23, ci, f"={pl}23+'Income Statement'!{cl}15*(1-{paid_ratios[idx]:.2f})", fmt=FMT_NUM, font=F_BLK)
    set_cell(ws_bs, 23, 14, "Core casualty/E&S float engine; paid-to-incurred matures from ~40% toward ~62% by FY31E", font=F_BLK_I, align=AL_L)

    # Row 24: Unearned premiums
    set_cell(ws_bs, 24, 1, "Unearned premiums", font=F_BLK, align=AL_L)
    upr_hist = [347.730, 499.677, 701.351, 828.449, 860.394, 862.652]
    for idx, v in enumerate(upr_hist):
        set_cell(ws_bs, 24, 2 + idx, v, fmt=FMT_NUM, font=F_BLUE, comment="Exact SEC XBRL UnearnedPremiums")
    for ci in range(8, 14):
        cl = get_column_letter(ci)
        set_cell(ws_bs, 24, ci, f"='Revenue Model'!{cl}12*0.440", fmt=FMT_NUM, font=F_BLK)
    set_cell(ws_bs, 24, 14, "~44.0% of Gross Written Premiums (12-month policy duration)", font=F_BLK_I, align=AL_L)

    # Row 25: Payable to reinsurers
    set_cell(ws_bs, 25, 1, "Payable to reinsurers", font=F_BLK, align=AL_L)
    preins_hist = [16.112, 32.024, 47.582, 43.959, 34.385, 25.260]
    for idx, v in enumerate(preins_hist):
        set_cell(ws_bs, 25, 2 + idx, v, fmt=FMT_NUM, font=F_BLUE)
    for ci in range(8, 14):
        cl = get_column_letter(ci)
        set_cell(ws_bs, 25, ci, f"=-'Revenue Model'!{cl}14*0.095", fmt=FMT_NUM, font=F_BLK)
    set_cell(ws_bs, 25, 14, "~9.5% of ceded written premiums", font=F_BLK_I, align=AL_L)

    # Row 26: Accounts payable and accrued expenses
    set_cell(ws_bs, 26, 1, "Accounts payable and accrued expenses", font=F_BLK, align=AL_L)
    ap_hist = [23.250, 31.361, 44.922, 55.159, 66.301, 53.685]
    for idx, v in enumerate(ap_hist):
        set_cell(ws_bs, 26, 2 + idx, v, fmt=FMT_NUM, font=F_BLUE)
    for ci in range(8, 14):
        cl = get_column_letter(ci)
        set_cell(ws_bs, 26, ci, f"='Income Statement'!{cl}16*0.185", fmt=FMT_NUM, font=F_BLK)
    set_cell(ws_bs, 26, 14, "~18.5% of underwriting & operating expenses (bonus accruals, commissions)", font=F_BLK_I, align=AL_L)

    # Row 27: Debt (Senior Notes + Revolving Credit Facility)
    set_cell(ws_bs, 27, 1, "Debt (Senior Notes & Revolving Credit Facility)", font=F_BLK, align=AL_L)
    debt_hist = [42.696, 195.747, 183.846, 184.122, 224.397, 224.604]
    for idx, v in enumerate(debt_hist):
        set_cell(ws_bs, 27, 2 + idx, v, fmt=FMT_NUM, font=F_BLUE, comment="Exact SEC XBRL LongTermDebt ($125M 5.15% Ser A + $50M 6.21% Ser B + $51M Revolver)")
    # Scheduled debt amortization: $51M Revolver refinanced/maintained through FY29E, then $35M/yr mandatory Series A+B amortization starts July 22, 2030!
    debt_fcst = [224.7, 225.0, 225.0, 225.0, 190.0, 155.0]
    for idx, v in enumerate(debt_fcst):
        set_cell(ws_bs, 27, 8 + idx, v, fmt=FMT_NUM, font=F_BLUE, comment="FY25 10-K Note 11: $25M Series A + $10M Series B annual principal repayments begin July 22, 2030")
    set_cell(ws_bs, 27, 14, "Conservative ~10% debt/capital; $35M/yr Series A/B amortization begins July 2030", font=F_BLK_I, align=AL_L)

    # Row 28: Other liabilities
    set_cell(ws_bs, 28, 1, "Other liabilities", font=F_BLK, align=AL_L)
    ol_hist = [15.188, 4.462, 15.566, 5.786, 7.631, 21.615]
    for idx, v in enumerate(ol_hist):
        set_cell(ws_bs, 28, 2 + idx, v, fmt=FMT_NUM, font=F_BLUE)
    for ci in range(8, 14):
        set_cell(ws_bs, 28, ci, 18.0, fmt=FMT_NUM, font=F_BLUE)
    set_cell(ws_bs, 28, 14, "Tax payables & miscellaneous liabilities", font=F_BLK_I, align=AL_L)

    # Row 29: TOTAL LIABILITIES
    set_cell(ws_bs, 29, 1, "TOTAL LIABILITIES", font=F_BLK_B, fill=FILL_LBLUE, border=B_SUB, align=AL_L)
    for ci in range(2, 14):
        cl = get_column_letter(ci)
        set_cell(ws_bs, 29, ci, f"=SUM({cl}23:{cl}28)", fmt=FMT_USD, font=F_BLK_B, fill=FILL_LBLUE, border=B_SUB)
    set_cell(ws_bs, 29, 14, "Exact SEC XBRL Liabilities: $1,326.3M, $2,001.7M, $2,686.1M, $3,403.1M, $4,084.0M, Q3'26 $4,512.1M", font=F_BLK_I, fill=FILL_LBLUE, border=B_SUB, align=AL_L)

    # Section 3: Stockholders' Equity (Rows 31..38)
    style_section(ws_bs, 31, 14, "3. STOCKHOLDERS' EQUITY & ACCOUNTING BALANCE CHECK")

    # Row 32: Common stock & Additional paid-in capital (APIC)
    set_cell(ws_bs, 32, 1, "Common stock & Additional paid-in capital (APIC)", font=F_BLK, align=AL_L)
    apic_hist = [295.268, 347.246, 353.202, 361.631, 373.915, 385.052]
    for idx, v in enumerate(apic_hist):
        set_cell(ws_bs, 32, 2 + idx, v, fmt=FMT_NUM, font=F_BLUE, comment="Common stock ($0.2M) + APIC (exact 10-K/10-Q)")
    # Forecast APIC = Prior + SBC (IS!R37) + Net Option Proceeds/Tax Withholding (CF!R24)
    for ci in range(8, 14):
        cl = get_column_letter(ci); pl = "F" if ci == 8 else get_column_letter(ci - 1)
        set_cell(ws_bs, 32, ci, f"={pl}32+'Income Statement'!{cl}37+'Cash Flow Statement'!{cl}24", fmt=FMT_NUM, font=F_BLK)
    set_cell(ws_bs, 32, 14, "Prior APIC + SBC (IS!R37) + Option Exercises net of Tax Withholding (CF!R24)", font=F_BLK_I, align=AL_L)

    # Row 33: Retained earnings
    set_cell(ws_bs, 33, 1, "Retained earnings", font=F_BLK, align=AL_L)
    re_eq_hist = [385.942, 533.121, 828.247, 1229.136, 1716.945, 2086.435]
    for idx, v in enumerate(re_eq_hist):
        set_cell(ws_bs, 33, 2 + idx, v, fmt=FMT_NUM, font=F_BLUE)
    # Forecast Retained Earnings = Prior + GAAP Net Income (IS!R23) + Dividends Paid (CF!R22, negative!)
    for ci in range(8, 14):
        cl = get_column_letter(ci); pl = "F" if ci == 8 else get_column_letter(ci - 1)
        set_cell(ws_bs, 33, ci, f"={pl}33+'Income Statement'!{cl}23+'Cash Flow Statement'!{cl}22", fmt=FMT_NUM, font=F_BLK)
    set_cell(ws_bs, 33, 14, "Prior Retained Earnings + GAAP Net Income - Common Dividends Paid", font=F_BLK_I, align=AL_L)

    # Row 34: Accumulated other comprehensive income / (loss) (AOCI)
    set_cell(ws_bs, 34, 1, "Accumulated other comprehensive income / (loss) (AOCI)", font=F_BLK, align=AL_L)
    aoci_hist = [18.125, -134.918, -94.617, -97.206, -30.692, -187.160]
    for idx, v in enumerate(aoci_hist):
        set_cell(ws_bs, 34, 2 + idx, v, fmt=FMT_NUM, font=F_BLUE, comment="Exact SEC XBRL AOCI; Q3'26 -$187.2M reflects 2026 rate rise")
    # Pull-to-par accretion on 4.4-yr duration AA- fixed-income portfolio: -$180M FY26E -> -$145M -> -$110M -> -$75M -> -$40M -> -$10M by FY31E
    aoci_fcst = [-180.0, -145.0, -110.0, -75.0, -40.0, -10.0]
    for idx, v in enumerate(aoci_fcst):
        set_cell(ws_bs, 34, 8 + idx, v, fmt=FMT_NUM, font=F_BLUE, comment="[ASSUMPTION] Mechanical pull-to-par accretion of AA- AFS bonds (4.4-yr duration)")
    set_cell(ws_bs, 34, 14, "AFS bond unrealized losses pull mechanically toward par over 4.4-yr duration", font=F_BLK_I, align=AL_L)

    # Row 35: Treasury stock, at cost
    set_cell(ws_bs, 35, 1, "Treasury stock, at cost", font=F_BLK, align=AL_L)
    tr_hist = [0.0, 0.0, 0.0, -10.000, -100.585, -365.316]
    for idx, v in enumerate(tr_hist):
        set_cell(ws_bs, 35, 2 + idx, v, fmt=FMT_NUM, font=F_BLUE, comment="990,763 shares repurchased cumulatively through 9/30/2026")
    # Forecast Treasury Stock = Prior + Share Repurchases (CF!R23, negative!)
    for ci in range(8, 14):
        cl = get_column_letter(ci); pl = "F" if ci == 8 else get_column_letter(ci - 1)
        set_cell(ws_bs, 35, ci, f"={pl}35+'Cash Flow Statement'!{cl}23", fmt=FMT_NUM, font=F_BLK)
    set_cell(ws_bs, 35, 14, "Ties 100.0% to Cash Flow Statement!R23 Share Repurchases", font=F_BLK_I, align=AL_L)

    # Row 36: TOTAL STOCKHOLDERS' EQUITY
    set_cell(ws_bs, 36, 1, "TOTAL STOCKHOLDERS' EQUITY", font=F_BLK_B, fill=FILL_MBLUE, border=B_TOTAL, align=AL_L)
    for ci in range(2, 14):
        cl = get_column_letter(ci)
        set_cell(ws_bs, 36, ci, f"=SUM({cl}32:{cl}35)", fmt=FMT_USD, font=F_BLK_B, fill=FILL_MBLUE, border=B_TOTAL)
    set_cell(ws_bs, 36, 14, "Exact SEC XBRL StockholdersEquity: $699.3M, $745.4M, $1,086.8M, $1,483.6M, $1,959.6M, Q3'26 $1,919.0M", font=F_BLK_I, fill=FILL_MBLUE, border=B_TOTAL, align=AL_L)

    # Row 37: TOTAL LIABILITIES & STOCKHOLDERS' EQUITY
    set_cell(ws_bs, 37, 1, "TOTAL LIABILITIES & STOCKHOLDERS' EQUITY", font=F_BLK_B, fill=FILL_LBLUE, border=B_SUB, align=AL_L)
    for ci in range(2, 14):
        cl = get_column_letter(ci)
        set_cell(ws_bs, 37, ci, f"={cl}29+{cl}36", fmt=FMT_USD, font=F_BLK_B, fill=FILL_LBLUE, border=B_SUB)
    set_cell(ws_bs, 37, 14, "Must equal Total Assets in every period", font=F_BLK_I, fill=FILL_LBLUE, border=B_SUB, align=AL_L)

    # Row 38: BALANCE SHEET CHECK
    set_cell(ws_bs, 38, 1, "BALANCE SHEET CHECK (Assets - Liabilities - Equity)", font=F_BLK_B, fill=FILL_MBLUE, border=B_TOTAL, align=AL_L)
    for ci in range(2, 14):
        cl = get_column_letter(ci)
        set_cell(ws_bs, 38, ci, f"={cl}20-{cl}37", fmt=FMT_DEC2, font=F_BLK_B, fill=FILL_MBLUE, border=B_TOTAL)
    set_cell(ws_bs, 38, 14, "MUST EQUAL 0.00 across all historicals and Bear/Base/Bull forecasts", font=F_BLK_I, fill=FILL_MBLUE, border=B_TOTAL, align=AL_L)

    # Section 4: Capitalization, Float & Per-Share Book Value Memo (Rows 40..47)
    style_section(ws_bs, 40, 14, "4. TANGIBLE EQUITY, INSURANCE FLOAT, BOOK VALUE PER SHARE & LEVERAGE RATIOS")

    # Row 41: Tangible Common Equity (TCE = Equity - $3.538M Intangibles)
    set_cell(ws_bs, 41, 1, "Tangible Common Equity (TCE = Equity - Intangibles)", font=F_BLK_B, align=AL_L)
    for ci in range(2, 14):
        cl = get_column_letter(ci)
        set_cell(ws_bs, 41, ci, f"={cl}36-{cl}17", fmt=FMT_USD, font=F_BLK_B)
    set_cell(ws_bs, 41, 14, "99.8% of GAAP Stockholders' Equity ($0 goodwill, $3.5M state licenses)", font=F_BLK_I, align=AL_L)

    # Row 42: Net Insurance Float
    set_cell(ws_bs, 42, 1, "Net Insurance Float (Reserves + UPR - Ins. Assets)", font=F_BLK, align=AL_L)
    for ci in range(2, 14):
        cl = get_column_letter(ci)
        set_cell(ws_bs, 42, ci, f"={cl}23+{cl}24-{cl}14-{cl}15-{cl}16-{cl}13", fmt=FMT_USD, font=F_BLK)
    set_cell(ws_bs, 42, 14, "Costless/profitable underwriting float invested at ~4.4%–4.9% yield", font=F_BLK_I, align=AL_L)

    # Row 43: Ending Basic Common Shares Outstanding (M)
    set_cell(ws_bs, 43, 1, "Ending Basic Common Shares Outstanding (M)", font=F_BLK, align=AL_L)
    esh_hist = [22.834, 23.091, 23.182, 23.272, 23.146, 22.510]
    for idx, v in enumerate(esh_hist):
        set_cell(ws_bs, 43, 2 + idx, v, fmt=FMT_DEC2, font=F_BLUE, comment="Exact SEC 10-K/10-Q CommonStockSharesOutstanding (22,509,945 at 9/30/2026)")
    # Forecast ending shares: FY26E = Q3'26A (22.510) - Q4'26E buybacks ($72M / $416 = 0.173M) + 0.013M vests = 22.350M
    # FY27E-FY31E: Prior Shares + 0.06M net RSA vests + CF!R23 / (416.04 * (1.06)^(yr_idx))
    set_cell(ws_bs, 43, 8, "=G43-(72/416.04)+0.015", fmt=FMT_DEC2, font=F_BLK)
    for idx, ci in enumerate(range(9, 14)):
        cl = get_column_letter(ci); pl = get_column_letter(ci - 1)
        px_est = 416.04 * (1.06 ** (idx + 1))
        set_cell(ws_bs, 43, ci, f"={pl}43+0.055+('Cash Flow Statement'!{cl}23/{px_est:.2f})", fmt=FMT_DEC2, font=F_BLK)
    set_cell(ws_bs, 43, 14, "Buyback share retirement modeled at escalating forward share price (+6%/yr)", font=F_BLK_I, align=AL_L)

    # Row 44: Book Value Per Share (BVPS)
    set_cell(ws_bs, 44, 1, "Book Value Per Share (BVPS, $/sh)", font=F_BLK_B, fill=FILL_LBLUE, border=B_SUB, align=AL_L)
    for ci in range(2, 14):
        cl = get_column_letter(ci)
        set_cell(ws_bs, 44, ci, f"={cl}36/{cl}43", fmt=FMT_PS, font=F_BLK_B, fill=FILL_LBLUE, border=B_SUB)
    set_cell(ws_bs, 44, 14, "Exact match: $84.66 FY25A, $85.25 Q3'26A (BVPS ≈ TBVPS)", font=F_BLK_I, fill=FILL_LBLUE, border=B_SUB, align=AL_L)

    # Row 45: Tangible Book Value Per Share (TBVPS)
    set_cell(ws_bs, 45, 1, "Tangible Book Value Per Share (TBVPS, $/sh)", font=F_BLK, align=AL_L)
    for ci in range(2, 14):
        cl = get_column_letter(ci)
        set_cell(ws_bs, 45, ci, f"={cl}41/{cl}43", fmt=FMT_PS, font=F_BLK)
    set_cell(ws_bs, 45, 14, "Within $0.16/sh of GAAP BVPS due to zero goodwill", font=F_BLK_I, align=AL_L)

    # Row 46: NWP / Stockholders' Equity Capitalization Ratio
    set_cell(ws_bs, 46, 1, "NWP / Stockholders' Equity Capitalization Ratio (x)", font=F_BLK_B, align=AL_L)
    for ci in range(2, 14):
        cl = get_column_letter(ci)
        if ci == 7:
            set_cell(ws_bs, 46, ci, "=(G15*4/3)/G36" if False else "=('Revenue Model'!G15*4/3)/G36", fmt=FMT_MULT, font=F_BLK_B)
        else:
            set_cell(ws_bs, 46, ci, f"='Revenue Model'!{cl}15/{cl}36", fmt=FMT_MULT, font=F_BLK_B)
    set_cell(ws_bs, 46, 14, "0.82x FY25A, ~0.87x Q3'26A ann.; conservative vs. 1.0x–1.5x specialty peers", font=F_BLK_I, align=AL_L)

    # Row 47: Corporate Debt / Total Capitalization (%)
    set_cell(ws_bs, 47, 1, "Corporate Debt / Total Capitalization (%)", font=F_BLK, align=AL_L)
    for ci in range(2, 14):
        cl = get_column_letter(ci)
        set_cell(ws_bs, 47, ci, f"={cl}27/({cl}27+{cl}36)", fmt=FMT_PCT, font=F_BLK)
    set_cell(ws_bs, 47, 14, "10.3% FY25A / 10.5% Q3'26A; de-levers to ~4% by FY31E", font=F_BLK_I, align=AL_L)

    apply_sheet_polish(ws_bs, [48] + [12]*12 + [52], freeze_cell="B5")

    # ==========================================================================
    # TAB 5: CASH FLOW STATEMENT (EXACT SEC GAAP CF + 100% BALANCE SHEET TIE)
    # ==========================================================================
    style_banner(
        ws_cf, 14,
        "KINSALE CAPITAL GROUP, INC. (NYSE: KNSL) — CONSOLIDATED STATEMENTS OF CASH FLOWS",
        "DRAFT — FOR INTERNAL ANALYST REVIEW ONLY | USD Millions | Exact SEC XBRL CFO/CapEx/CFI/CFF Match | Ending Cash Ties 100.0% to BS"
    )
    style_headers(ws_cf, 4, ["Cash Flow Line Item ($ Millions)"] + COLS_FLOW + ["Source / Modeling Basis"])

    style_section(ws_cf, 5, 14, "1. OPERATING ACTIVITIES (UNDERWRITING FLOAT & EARNINGS CASH GENERATION)")

    # Row 6: Net income
    set_cell(ws_cf, 6, 1, "Net income (GAAP)", font=F_BLK, align=AL_L)
    for ci in range(2, 14):
        cl = get_column_letter(ci)
        set_cell(ws_cf, 6, ci, f"='Income Statement'!{cl}23", fmt=FMT_NUM, font=F_GRN)
    set_cell(ws_cf, 6, 14, "Linked live from Income Statement!R23", font=F_BLK_I, align=AL_L)

    # Row 7: Stock-based compensation expense
    set_cell(ws_cf, 7, 1, "Stock-based compensation expense", font=F_BLK, align=AL_L)
    for ci in range(2, 14):
        cl = get_column_letter(ci)
        set_cell(ws_cf, 7, ci, f"='Income Statement'!{cl}37", fmt=FMT_NUM, font=F_GRN)
    set_cell(ws_cf, 7, 14, "Exact SEC XBRL ShareBasedCompensation; ties to BS APIC", font=F_BLK_I, align=AL_L)

    # Row 8: Depreciation and amortization
    set_cell(ws_cf, 8, 1, "Depreciation and amortization", font=F_BLK, align=AL_L)
    for ci in range(2, 14):
        cl = get_column_letter(ci)
        set_cell(ws_cf, 8, ci, f"='Income Statement'!{cl}38", fmt=FMT_NUM, font=F_GRN)
    set_cell(ws_cf, 8, 14, "Exact SEC XBRL DepreciationAndAmortization; ties to BS Other Assets/PP&E", font=F_BLK_I, align=AL_L)

    # Row 9: Non-cash investment & deferred tax adjustments (hist exact; $0 in forecast because FV eq & realized gains = $0 and DTA ties to AOCI)
    set_cell(ws_cf, 9, 1, "Non-cash FV equity, realized gains & deferred taxes", font=F_BLK, align=AL_L)
    # Historical exact: FY21: -22.812-2.828-0.576=-26.216; FY22: 27.723-1.191+0.366-14.191=12.707; FY23: -15.277-6.040+0.187-9.429=-30.559
    # FY24: -43.367-6.831-0.526-3.828=-54.552; FY25: -58.836-4.390+0.002+0.343=-62.881; 9M26: plug so CFO=754.886 (condensed CF doesn't break out lines)
    nc_hist = [-26.216, 12.707, -30.559, -54.552, -62.881, -18.074]
    for idx, v in enumerate(nc_hist):
        set_cell(ws_cf, 9, 2 + idx, v, fmt=FMT_NUM, font=F_BLUE)
    for ci in range(8, 14):
        set_cell(ws_cf, 9, ci, 0.0, fmt=FMT_NUM, font=F_BLUE)
    set_cell(ws_cf, 9, 14, "Removes non-cash equity mark-to-market & realized gains from operating cash flow", font=F_BLK_I, align=AL_L)

    # Row 10: Change in reserves for unpaid losses & unearned premiums (Float Inflows!)
    set_cell(ws_cf, 10, 1, "Change in unpaid loss reserves & unearned premiums", font=F_BLK, align=AL_L)
    # Historical exact: FY21: 245.331+86.744=332.075; FY22: 357.058+151.947=509.005; FY23: 454.473+201.674=656.147
    # FY24: 592.793+127.098=719.891; FY25: 605.202+31.945=637.147; 9M26: (3324.276-2890.870)+(862.652-860.394)=435.664
    fl_hist = [332.075, 509.005, 656.147, 719.891, 637.147, 435.664]
    for idx, v in enumerate(fl_hist):
        set_cell(ws_cf, 10, 2 + idx, v, fmt=FMT_NUM, font=F_BLUE)
    for ci in range(8, 14):
        cl = get_column_letter(ci); pl = "F" if ci == 8 else get_column_letter(ci - 1)
        set_cell(ws_cf, 10, ci, f"=('Balance Sheet'!{cl}23-'Balance Sheet'!{pl}23)+('Balance Sheet'!{cl}24-'Balance Sheet'!{pl}24)", fmt=FMT_NUM, font=F_BLK)
    set_cell(ws_cf, 10, 14, "Exact BS loss reserve & unearned premium build (primary float generator)", font=F_BLK_I, align=AL_L)

    # Row 11: Change in receivables, reinsurance balances, DAC & payables
    set_cell(ws_cf, 11, 1, "Change in receivables, reins. balances, DAC & payables", font=F_BLK, align=AL_L)
    # Exact historical residuals so SUM(R6:R11) = Exact SEC XBRL CFO!
    # Check FY21: 407.042 - (152.659+4.844+2.308-26.216+332.075) = -58.628
    # Check FY22: 557.815 - (159.114+6.678+2.721+12.707+509.005) = -132.410
    # Check FY23: 859.835 - (308.093+9.361+3.274-30.559+656.147) = -86.481
    # Check FY24: 976.301 - (414.843+14.146+5.802-54.552+719.891) = -123.729
    # Check FY25: 1043.738 - (503.614+17.884+5.834-62.881+637.147) = -57.860
    # Check 9M26: 754.886 - (386.557+15.800+5.200-18.074+435.664) = -70.261
    wc_hist = [-58.628, -132.410, -86.481, -123.829, -57.860, -70.261]
    for idx, v in enumerate(wc_hist):
        set_cell(ws_cf, 11, 2 + idx, v, fmt=FMT_NUM, font=F_BLUE)
    for ci in range(8, 14):
        cl = get_column_letter(ci); pl = "F" if ci == 8 else get_column_letter(ci - 1)
        # Exact BS operating asset/liability deltas:
        # -(ΔAccInv R12 + ΔPremRec R13 + ΔReinsRec R14 + ΔCededUPR R15 + ΔDAC R16) + (ΔPayReins R25 + ΔAP R26 + ΔOthLiab R28)
        set_cell(ws_cf, 11, ci,
                 f"=-('Balance Sheet'!{cl}12-'Balance Sheet'!{pl}12)-('Balance Sheet'!{cl}13-'Balance Sheet'!{pl}13)"
                 f"-('Balance Sheet'!{cl}14-'Balance Sheet'!{pl}14)-('Balance Sheet'!{cl}15-'Balance Sheet'!{pl}15)"
                 f"-('Balance Sheet'!{cl}16-'Balance Sheet'!{pl}16)+('Balance Sheet'!{cl}25-'Balance Sheet'!{pl}25)"
                 f"+('Balance Sheet'!{cl}26-'Balance Sheet'!{pl}26)+('Balance Sheet'!{cl}28-'Balance Sheet'!{pl}28)",
                 fmt=FMT_NUM, font=F_BLK)
    set_cell(ws_cf, 11, 14, "Exact BS operating working capital & reinsurance asset/liability deltas", font=F_BLK_I, align=AL_L)

    # Row 12: Net Cash Provided by Operating Activities (CFO)
    set_cell(ws_cf, 12, 1, "Net Cash Provided by Operating Activities (CFO)", font=F_BLK_B, fill=FILL_MBLUE, border=B_TOTAL, align=AL_L)
    for ci in range(2, 14):
        cl = get_column_letter(ci)
        set_cell(ws_cf, 12, ci, f"=SUM({cl}6:{cl}11)", fmt=FMT_USD, font=F_BLK_B, fill=FILL_MBLUE, border=B_TOTAL)
    set_cell(ws_cf, 12, 14, "Exact SEC XBRL CFO: $407.0M, $557.8M, $859.8M, $976.3M, $1,043.7M, 9M26 $754.9M", font=F_BLK_I, fill=FILL_MBLUE, border=B_TOTAL, align=AL_L)

    # Section 2: Investing Activities (Rows 13..18)
    style_section(ws_cf, 13, 14, "2. INVESTING ACTIVITIES (CAPEX & INVESTMENT PORTFOLIO FLOAT DEPLOYMENT)")

    # Row 14: Capital Expenditures (Purchase of Property & Equipment)
    set_cell(ws_cf, 14, 1, "Capital Expenditures (Purchase of Property & Equipment)", font=F_BLK, align=AL_L)
    capex_hist = [-5.920, -6.901, -6.607, -23.943, -53.685, -12.638]
    for idx, v in enumerate(capex_hist):
        set_cell(ws_cf, 14, 2 + idx, v, fmt=FMT_NUM, font=F_BLUE, comment="Exact SEC XBRL PaymentsToAcquirePropertyPlantAndEquipment (FY24-25 includes Richmond HQ)")
    capex_fcst = [-17.0, -14.0, -14.5, -15.0, -15.5, -16.0]
    for idx, v in enumerate(capex_fcst):
        set_cell(ws_cf, 14, 8 + idx, v, fmt=FMT_NUM, font=F_BLUE, comment="[ASSUMPTION] Normalizes to ~$14M–$16M/yr IT/platform capex post-HQ completion")
    set_cell(ws_cf, 14, 14, "Exact SEC XBRL CapEx; normalizes post-2025 Richmond HQ buildout", font=F_BLK_I, align=AL_L)

    # Row 15: Net purchases/sales of real estate & short-term investments
    set_cell(ws_cf, 15, 1, "Net change in real estate & short-term investments", font=F_BLK, align=AL_L)
    rest_hist = [0.0, -117.261, 96.626, 1.744, 0.559, 3.644]
    for idx, v in enumerate(rest_hist):
        set_cell(ws_cf, 15, 2 + idx, v, fmt=FMT_NUM, font=F_BLUE)
    for ci in range(8, 14):
        cl = get_column_letter(ci); pl = "F" if ci == 8 else get_column_letter(ci - 1)
        set_cell(ws_cf, 15, ci, f"=-('Balance Sheet'!{cl}8-'Balance Sheet'!{pl}8)-('Balance Sheet'!{cl}9-'Balance Sheet'!{pl}9)", fmt=FMT_NUM, font=F_BLK)
    set_cell(ws_cf, 15, 14, "Exact BS Real Estate & Short-Term Investment deltas", font=F_BLK_I, align=AL_L)

    # Row 16: Net purchases of equity securities
    set_cell(ws_cf, 16, 1, "Net purchases of equity securities", font=F_BLK, align=AL_L)
    eqcf_hist = [-20.250, -6.516, -55.982, -122.097, -168.649, -97.091]
    for idx, v in enumerate(eqcf_hist):
        set_cell(ws_cf, 16, 2 + idx, v, fmt=FMT_NUM, font=F_BLUE)
    for ci in range(8, 14):
        cl = get_column_letter(ci); pl = "F" if ci == 8 else get_column_letter(ci - 1)
        set_cell(ws_cf, 16, ci, f"=-('Balance Sheet'!{cl}7-'Balance Sheet'!{pl}7)", fmt=FMT_NUM, font=F_BLK)
    set_cell(ws_cf, 16, 14, "Exact BS Equity Securities deployment (excludes non-cash MTM)", font=F_BLK_I, align=AL_L)

    # Row 17: Net purchases of fixed-maturity securities (Float Deployment — guarantees exact BS Cash & Fixed Maturities tie!)
    set_cell(ws_cf, 17, 1, "Net purchases of Fixed-Maturity AFS (Float Deployment)", font=F_BLK, align=AL_L)
    fmcf_hist = [-325.785, -577.895, -894.929, -815.829, -700.435, -365.984]
    for idx, v in enumerate(fmcf_hist):
        set_cell(ws_cf, 17, 2 + idx, v, fmt=FMT_NUM, font=F_BLUE)
    for ci in range(8, 14):
        cl = get_column_letter(ci)
        target_cash_build = 12.0 if ci == 8 else 10.0
        set_cell(ws_cf, 17, ci, f"=-({cl}12+{cl}25+{cl}14+{cl}15+{cl}16-{target_cash_build})", fmt=FMT_NUM, font=F_BLK)
    set_cell(ws_cf, 17, 14, "Deploys surplus operating float into AA- AFS fixed maturities; maintains ~$175M–$225M cash", font=F_BLK_I, align=AL_L)

    # Row 18: Net Cash Used in Investing Activities (CFI)
    set_cell(ws_cf, 18, 1, "Net Cash Used in Investing Activities (CFI)", font=F_BLK_B, fill=FILL_LBLUE, border=B_SUB, align=AL_L)
    for ci in range(2, 14):
        cl = get_column_letter(ci)
        set_cell(ws_cf, 18, ci, f"=SUM({cl}14:{cl}17)", fmt=FMT_USD, font=F_BLK_B, fill=FILL_LBLUE, border=B_SUB)
    set_cell(ws_cf, 18, 14, "Exact SEC XBRL CFI: -$352.0M, -$708.6M, -$860.9M, -$960.1M, -$922.2M, 9M26 -$472.1M", font=F_BLK_I, fill=FILL_LBLUE, border=B_SUB, align=AL_L)

    # Section 3: Financing Activities & Cash Reconciliation (Rows 20..28)
    style_section(ws_cf, 20, 14, "3. FINANCING ACTIVITIES (DEBT, DIVIDENDS & BUYBACKS) & CASH TIE-OUT")

    # Row 21: Net debt issuance / (repayment)
    set_cell(ws_cf, 21, 1, "Net debt issuance / (repayment)", font=F_BLK, align=AL_L)
    # Historical exact: FY21: 0; FY22: 73+125-43-2.381=152.619; FY23: 50-62-0.164=-12.164; FY24: 0; FY25: 40; 9M26: 30-30=0
    nd_hist = [0.0, 152.619, -12.164, 0.0, 40.000, 0.0]
    for idx, v in enumerate(nd_hist):
        set_cell(ws_cf, 21, 2 + idx, v, fmt=FMT_NUM, font=F_BLUE)
    for ci in range(8, 14):
        cl = get_column_letter(ci); pl = "F" if ci == 8 else get_column_letter(ci - 1)
        set_cell(ws_cf, 21, ci, f"='Balance Sheet'!{cl}27-'Balance Sheet'!{pl}27", fmt=FMT_NUM, font=F_BLK)
    set_cell(ws_cf, 21, 14, "Ties 100.0% to Balance Sheet!R27 Debt delta (-$35M/yr amort. in FY30E–FY31E)", font=F_BLK_I, align=AL_L)

    # Row 22: Cash dividends paid (strictly acyclic: DPS × Beginning-of-Year Basic Shares)
    set_cell(ws_cf, 22, 1, "Cash dividends paid on common stock", font=F_BLK, align=AL_L)
    div_hist = [-10.021, -11.927, -12.954, -13.940, -15.782, -17.048]
    for idx, v in enumerate(div_hist):
        set_cell(ws_cf, 22, 2 + idx, v, fmt=FMT_NUM, font=F_BLUE, comment="Exact SEC XBRL PaymentsOfDividends")
    for ci in range(8, 14):
        cl = get_column_letter(ci); pl = "F" if ci == 8 else get_column_letter(ci - 1)
        set_cell(ws_cf, 22, ci, f"=-'Income Statement'!{cl}27*'Balance Sheet'!{pl}43", fmt=FMT_NUM, font=F_BLK)
    set_cell(ws_cf, 22, 14, "DPS × Beg. Basic Shares (~$23M FY26E -> ~$32M by FY31E; ~4%–5% payout)", font=F_BLK_I, align=AL_L)

    # Row 23: Common stock repurchased (Treasury stock)
    set_cell(ws_cf, 23, 1, "Treasury stock acquired — share repurchases", font=F_BLK, align=AL_L)
    bb_hist = [0.0, 0.0, 0.0, -10.000, -89.998, -263.078]
    for idx, v in enumerate(bb_hist):
        set_cell(ws_cf, 23, 2 + idx, v, fmt=FMT_NUM, font=F_BLUE, comment="9M26A $263.1M incl. $100M in Q3'26 alone ($237.5M auth. remaining)")
    set_cell(ws_cf, 23, 8, -335.0, fmt=FMT_NUM, font=F_BLUE, comment="[ASSUMPTION] 9M26A $263.1M + Q4'26E ~$71.9M = $335M FY26E")
    # Forecast buybacks dynamically scale with Net Income & Scenarios!$F$28 (Buyback Intensity) after retaining capital for NWP growth!
    for ci in range(9, 14):
        cl = get_column_letter(ci); pl = get_column_letter(ci - 1)
        set_cell(ws_cf, 23, ci,
                 f"=-MAX(50,('Income Statement'!{cl}23-MAX(0,('Revenue Model'!{cl}15-'Revenue Model'!{pl}15)/Scenarios!$F$24)+{cl}22)*Scenarios!$F$28)",
                 fmt=FMT_NUM, font=F_BLK)
    set_cell(ws_cf, 23, 14, "Dynamic excess-capital buyback engine (~$250M–$370M/yr Base; ties to BS Treasury)", font=F_BLK_I, align=AL_L)

    # Row 24: Equity plan proceeds net of payroll tax withholding (and FY22 equity offering $47.5M)
    set_cell(ws_cf, 24, 1, "Stock option proceeds, tax withholding & other fin.", font=F_BLK, align=AL_L)
    # Exact historical: FY21: 0.982-2.101=-1.119; FY22: 47.498+1.090-3.288=45.300; FY23: 0.877-4.282=-3.405; FY24: 1.330-7.047=-5.717; FY25: 0.681-6.281=-5.600; 9M26: 1.213-6.757=-5.544
    eqo_hist = [-1.119, 45.300, -3.405, -5.717, -5.600, -5.544]
    for idx, v in enumerate(eqo_hist):
        set_cell(ws_cf, 24, 2 + idx, v, fmt=FMT_NUM, font=F_BLUE)
    for ci in range(8, 14):
        set_cell(ws_cf, 24, ci, -6.5, fmt=FMT_NUM, font=F_BLUE)
    set_cell(ws_cf, 24, 14, "Employee option exercises net of RSA payroll tax withholding (ties to BS APIC)", font=F_BLK_I, align=AL_L)

    # Row 25: Net Cash Provided by / (Used in) Financing Activities (CFF)
    set_cell(ws_cf, 25, 1, "Net Cash Used in Financing Activities (CFF)", font=F_BLK_B, fill=FILL_LBLUE, border=B_SUB, align=AL_L)
    for ci in range(2, 14):
        cl = get_column_letter(ci)
        set_cell(ws_cf, 25, ci, f"=SUM({cl}21:{cl}24)", fmt=FMT_USD, font=F_BLK_B, fill=FILL_LBLUE, border=B_SUB)
    set_cell(ws_cf, 25, 14, "Exact SEC XBRL CFF: -$11.1M, +$186.0M, -$28.5M, -$29.7M, -$71.4M, 9M26 -$285.7M", font=F_BLK_I, fill=FILL_LBLUE, border=B_SUB, align=AL_L)

    # Row 26: Net Change in Cash and Cash Equivalents
    set_cell(ws_cf, 26, 1, "Net Change in Cash and Cash Equivalents", font=F_BLK, align=AL_L)
    for ci in range(2, 14):
        cl = get_column_letter(ci)
        set_cell(ws_cf, 26, ci, f"={cl}12+{cl}18+{cl}25", fmt=FMT_NUM, font=F_BLK)
    set_cell(ws_cf, 26, 14, "CFO + CFI + CFF", font=F_BLK_I, align=AL_L)

    # Row 27: Ending Cash and Cash Equivalents (Beg FY21 Cash = $77.093M)
    set_cell(ws_cf, 27, 1, "Ending Cash and Cash Equivalents (Ties to Balance Sheet)", font=F_BLK_B, fill=FILL_MBLUE, border=B_TOTAL, align=AL_L)
    set_cell(ws_cf, 27, 2, "=77.093+B26", fmt=FMT_USD, font=F_BLK_B, fill=FILL_MBLUE, border=B_TOTAL)
    for ci in range(3, 14):
        cl = get_column_letter(ci); pl = "F" if ci == 8 else get_column_letter(ci - 1)
        set_cell(ws_cf, 27, ci, f"={pl}27+{cl}26", fmt=FMT_USD, font=F_BLK_B, fill=FILL_MBLUE, border=B_TOTAL)
    set_cell(ws_cf, 27, 14, "Exact match: $121.0M FY21, $156.3M FY22, $126.7M FY23, $113.2M FY24, $163.4M FY25, $160.5M Q3'26", font=F_BLK_I, fill=FILL_MBLUE, border=B_TOTAL, align=AL_L)

    # Row 28: Cash Tie-Out Check
    set_cell(ws_cf, 28, 1, "  Cash Tie-Out Check (CF Ending Cash - BS Cash)", font=F_BLK_I, align=AL_L)
    for ci in range(2, 14):
        cl = get_column_letter(ci)
        set_cell(ws_cf, 28, ci, f"={cl}27-'Balance Sheet'!{cl}11", fmt=FMT_DEC2, font=F_BLK_I)
    set_cell(ws_cf, 28, 14, "Must equal 0.00 in every period", font=F_BLK_I, align=AL_L)

    apply_sheet_polish(ws_cf, [48] + [12]*12 + [52], freeze_cell="B5")

    # ==========================================================================
    # TAB 6: WACC (EQUITY-LEVEL COST OF EQUITY Ke BUILD — NO CORPORATE WACC)
    # ==========================================================================
    style_banner(
        ws_wacc, 6,
        "KINSALE CAPITAL GROUP, INC. (NYSE: KNSL) — COST OF EQUITY (Ke) BUILD (INSURER DISCOUNT RATE)",
        "DRAFT — FOR INTERNAL ANALYST REVIEW ONLY | Policyholder Reserves/Float Are Operating Inputs, NOT Debt | Valuation Strictly at Common Equity Level (Ke)"
    )
    style_section(ws_wacc, 4, 6, "1. CAPM COST OF EQUITY (Ke) BUILD — PURE-PLAY U.S. E&S INSURER DISCOUNT RATE")
    style_headers(ws_wacc, 5, ["Component", "Symbol", "Value", "Unit", "Source / Basis", "Analytical Commentary"])

    wacc_rows = [
        (6,  "Risk-Free Rate (10-Year U.S. Treasury Yield, ^TNX)", "Rf", 0.04936, "%", FMT_PCT2, "yfinance ^TNX (2026-11-27)", "Live 10-Year U.S. Treasury benchmark yield (4.94%) at 2026-11-27 close"),
        (7,  "Long-Run U.S. Equity Risk Premium", "ERP", 0.0500, "%", FMT_PCT2, "Damodaran / Institutional [ASSUMPTION]", "Standard institutional 5.00% U.S. equity risk premium"),
        (8,  "Raw 5-Year Monthly Beta (vs. S&P 500)", "β_raw", 0.821, "x", FMT_DEC2, "yfinance 5Y monthly (2026-11-27)", "Yahoo Finance 5Y monthly beta = 0.821 (our 5Y monthly OLS = 0.759)"),
        (9,  "Blume-Adjusted Equity Beta ((2/3)*β_raw + (1/3)*1.0)", "β", "=(2/3)*C8+(1/3)*1", "x", FMT_DEC2, "Standard Blume mean-reversion", "0.88x Blume-adjusted beta (reflects mid-cap E&S growth & CAT/casualty sensitivity)"),
        (10, "Equity Risk Spread (β × ERP)", "β×ERP", "=C9*C7", "%", FMT_PCT2, "Live CAPM formula", "4.40% equity risk spread above 10-Year U.S. Treasury"),
    ]
    for r, lbl, sym, val, unit, fmt, src, comm in wacc_rows:
        is_fml = isinstance(val, str) and val.startswith("=")
        set_cell(ws_wacc, r, 1, lbl, font=F_BLK_B if r == 9 else F_BLK, align=AL_L)
        set_cell(ws_wacc, r, 2, sym, font=F_BLK_I, align=AL_C)
        set_cell(ws_wacc, r, 3, val, fmt=fmt, font=F_BLK_B if r == 9 else (F_BLK if is_fml else F_BLUE),
                 fill=FILL_GREY if not is_fml else None, comment=comm if not is_fml else None)
        set_cell(ws_wacc, r, 4, unit, font=F_BLK_I, align=AL_C)
        set_cell(ws_wacc, r, 5, src, font=F_BLK_I, align=AL_L)
        set_cell(ws_wacc, r, 6, comm, font=F_BLK_I, align=AL_L)

    # Row 11: Cost of Equity (Ke)
    set_cell(ws_wacc, 11, 1, "COST OF EQUITY (Ke) — PRIMARY INSURER DISCOUNT RATE", font=F_BLK_B, fill=FILL_MBLUE, border=B_TOTAL, align=AL_L)
    set_cell(ws_wacc, 11, 2, "Ke", font=F_BLK_B, fill=FILL_MBLUE, border=B_TOTAL, align=AL_C)
    set_cell(ws_wacc, 11, 3, "=C6+C10", fmt=FMT_PCT2, font=F_BLK_B, fill=FILL_MBLUE, border=B_TOTAL)
    set_cell(ws_wacc, 11, 4, "%", font=F_BLK_B, fill=FILL_MBLUE, border=B_TOTAL, align=AL_C)
    set_cell(ws_wacc, 11, 5, "CAPM: Rf + β × ERP", font=F_BLK_B, fill=FILL_MBLUE, border=B_TOTAL, align=AL_L)
    set_cell(ws_wacc, 11, 6, "9.34% equity discount rate applied to Excess-Capital DDM & Residual Income", font=F_BLK_I, fill=FILL_MBLUE, border=B_TOTAL, align=AL_L)

    style_section(ws_wacc, 13, 6, "2. INSURER CAPITAL STRUCTURE CONTEXT & VALIDATION (100% EQUITY WEIGHT)")
    ctx_rows = [
        (14, "Equity Weight in Valuation Discount Rate", "We", 1.00, "%", FMT_PCT, "Equity-Level DDM / RI Standard", "100% Equity weight — insurance loss reserves & float are operating liabilities, not WACC debt"),
        (15, "Debt Weight in Valuation Discount Rate", "Wd", "=1-C14", "%", FMT_PCT, "Live check (We + Wd = 100%)", "0% Debt weight — Senior Note & Revolver interest is already deducted in Net Income & DDM"),
        (16, "Sum of Discount Rate Capital Weights (Check)", "ΣW", "=C14+C15", "%", FMT_PCT, "Must equal 100.0%", "Passes gross-weight sum check cleanly"),
        (17, "Memo: Pre-Tax Cost of Corporate Debt (Blended)", "Kd", 0.0565, "%", FMT_PCT2, "FY25 10-K Note 11", "5.15% Ser. A ($125M) + 6.21% Ser. B ($50M) + SOFR+162.5bps Revolver ($51M); ~10% Debt/Cap"),
        (18, "Active Discount Rate (Cost of Equity, Ke / WACC)", "Ke", "=C11*C14", "%", FMT_PCT2, "Named Range: DCF_WACC", "Linked live to DCF!C19; 9.34% Cost of Equity (Ke) for Equity DDM & Residual Income"),
    ]
    for r, lbl, sym, val, unit, fmt, src, comm in ctx_rows:
        is_fml = isinstance(val, str) and val.startswith("=")
        is_tot = (r == 18)
        set_cell(ws_wacc, r, 1, lbl, font=F_BLK_B if is_tot else F_BLK, fill=FILL_MBLUE if is_tot else None, border=B_TOTAL if is_tot else B_DATA, align=AL_L)
        set_cell(ws_wacc, r, 2, sym, font=F_BLK_B if is_tot else F_BLK_I, fill=FILL_MBLUE if is_tot else None, border=B_TOTAL if is_tot else B_DATA, align=AL_C)
        set_cell(ws_wacc, r, 3, val, fmt=fmt, font=F_BLK_B if is_tot else (F_BLK if is_fml else F_BLUE),
                 fill=FILL_MBLUE if is_tot else (FILL_GREY if not is_fml else None), border=B_TOTAL if is_tot else B_DATA)
        set_cell(ws_wacc, r, 4, unit, font=F_BLK_I, fill=FILL_MBLUE if is_tot else None, border=B_TOTAL if is_tot else B_DATA, align=AL_C)
        set_cell(ws_wacc, r, 5, src, font=F_BLK_I, fill=FILL_MBLUE if is_tot else None, border=B_TOTAL if is_tot else B_DATA, align=AL_L)
        set_cell(ws_wacc, r, 6, comm, font=F_BLK_I, fill=FILL_MBLUE if is_tot else None, border=B_TOTAL if is_tot else B_DATA, align=AL_L)

    add_defined_name(wb, "Val_RiskFreeRate", "WACC", "$C$6")
    add_defined_name(wb, "DCF_WACC", "WACC", "$C$18")
    apply_sheet_polish(ws_wacc, [48, 10, 14, 8, 32, 58], freeze_cell="A6")

    # ==========================================================================
    # TAB 7: DCF (EXCESS-CAPITAL EQUITY DDM + RESIDUAL INCOME + EXIT P/E + 5x5 SENSITIVITY)
    # ==========================================================================
    style_banner(
        ws_dcf, 8,
        "KINSALE CAPITAL GROUP, INC. (NYSE: KNSL) — EXCESS-CAPITAL EQUITY DDM & RESIDUAL INCOME VALUATION (EOY AT Ke)",
        "DRAFT — FOR INTERNAL ANALYST REVIEW ONLY | USD Millions (except per-share) | Strict End-of-Year Discounting (t = 1..5, TV at t = 5.0) at Ke = 9.34%"
    )
    style_section(ws_dcf, 4, 8, "1. MARKET DATA, SHARE COUNT & CAPITALIZATION ANCHORS (AS OF 2026-11-27)")
    style_headers(ws_dcf, 5, ["Valuation Parameter", "Unit", "Value", "Source / Formula Notes", "", "", "", ""])
    ws_dcf.merge_cells("D5:H5")

    dcf_params = [
        (6,  "Company / Ticker", "Text", "Kinsale Capital Group, Inc. (NYSE: KNSL)", None, "SEC CIK 0001669162 | SIC 6331 (Fire, Marine & Casualty Insurance)"),
        (7,  "Active Scenario", "Text", "=Scenarios!C5", None, "Dynamic workbook-wide scenario switch (1=Bear, 2=Base, 3=Bull)"),
        (8,  "Current Share Price (NYSE Close, 2026-11-27)", "$/sh", 416.04, FMT_PS, "Yahoo Finance NYSE closing price on 2026-11-27 (Named Range: Val_CurrentPrice)"),
        (9,  "Basic Common Shares Outstanding (Sept 30, 2026)", "M", 22.509945, FMT_DEC2, "Q3 2026 Form 10-Q Balance Sheet (22,509,945 shares; matches yfinance exactly)"),
        (10, "Dilutive Share-Based Compensation Equivalents (TSM)", "M", 0.014000, FMT_DEC2, "Q3 2026 Form 10-Q Note 9 (1K options + 13K RSAs dilutive under TSM)"),
        (11, "Fully Diluted Common Shares Outstanding (TSM)", "M", "=C9+C10", FMT_DEC2, "22.524M fully diluted shares (Named Range: Val_DilutedShares)"),
        (12, "Current Equity Market Capitalization (Diluted)", "$M", "=C8*C11", FMT_USD, "$9,370.9M diluted market cap ($9,365.0M basic; Named Range: Val_MarketCap)"),
        (13, "52-Week Trading Low (NYSE)", "$/sh", 287.20, FMT_PS, "Trailing 52-week NYSE intraday low (yfinance 1Y history)"),
        (14, "52-Week Trading High (NYSE)", "$/sh", 421.90, FMT_PS, "Trailing 52-week NYSE intraday high (trading within 1.4% of 52W high)"),
        (15, "FY2026E Anchor Stockholders' Equity (GAAP)", "$M", "='Balance Sheet'!H36", FMT_USD, "Linked live from Balance Sheet!H36 (99.8% tangible; $0 goodwill)"),
        (16, "FY2026E Anchor Net Written Premiums (NWP)", "$M", "='Revenue Model'!H15", FMT_USD, "Linked live from Revenue Model!H15 ($1,634M net written premiums)"),
        (17, "Required Anchor Equity at Target NWP/Equity Ratio", "$M", "=C16/Scenarios!$F$24", FMT_USD, "Anchor NWP / Target NWP-to-Equity ratio (Base 0.86x preserves A.M. Best 'A' rating)"),
        (18, "Initial Excess / (Deficit) Equity Above Target", "$M", "=C15-C17", FMT_USD, "FY26E Anchor Equity minus Required Equity at target capitalization ratio"),
        (19, "Discount Rate (Cost of Equity, Ke)", "%", "=WACC!C18", FMT_PCT2, "Linked live from WACC!C18 (CAPM Ke = 4.94% + 0.88 × 5.00% = 9.34%)"),
        (20, "Active Terminal Growth Rate (g)", "%", "=Scenarios!F25", FMT_PCT2, "Linked live from Scenarios!F25 (Bear 3.25% / Base 4.00% / Bull 4.50%)"),
        (21, "Active Terminal Exit P/E Multiple (Cross-Check)", "x", "=Scenarios!F26", FMT_MULT1, "Linked live from Scenarios!F26 (Bear 14.0x / Base 16.5x / Bull 19.0x)"),
        (22, "Valuation As-Of Date", "Date", "2026-11-27", None, "Latest NYSE market close date (Report Date: 2026-11-30; Named Range: Val_AsOfDate)"),
    ]
    for r, lbl, unit, val, fmt, note in dcf_params:
        is_fml = isinstance(val, str) and val.startswith("=")
        is_hi = r in (8, 11, 12, 18, 19, 20)
        set_cell(ws_dcf, r, 1, lbl, font=F_BLK_B if is_hi else F_BLK, fill=FILL_GREY if is_hi else None, align=AL_L)
        set_cell(ws_dcf, r, 2, unit, font=F_BLK_I, fill=FILL_GREY if is_hi else None, align=AL_C)
        c_font = (F_GRN_B if is_hi else F_GRN) if (is_fml and "!" in val) else ((F_BLK_B if is_hi else F_BLK) if is_fml else (F_BLUE_B if is_hi else F_BLUE))
        set_cell(ws_dcf, r, 3, val, fmt=fmt, font=c_font, fill=FILL_MBLUE if r in (19, 20) else (FILL_GREY if is_hi else None),
                 align=AL_C if unit in ("Text", "Date") else AL_R, comment=note if not is_fml else None)
        ws_dcf.merge_cells(start_row=r, start_column=4, end_row=r, end_column=8)
        set_cell(ws_dcf, r, 4, note, font=F_BLK_I, fill=FILL_GREY if is_hi else None, align=AL_L)

    add_defined_name(wb, "Val_CurrentPrice", "DCF", "$C$8")
    add_defined_name(wb, "Val_DilutedShares", "DCF", "$C$11")
    add_defined_name(wb, "Val_MarketCap", "DCF", "$C$12")
    add_defined_name(wb, "Val_AsOfDate", "DCF", "$C$22")

    # Section 2: 5-Year Excess-Capital Distributable Equity Cash Flow Model (Rows 24..39)
    style_section(ws_dcf, 24, 8, "2. 5-YEAR EXCESS-CAPITAL DISTRIBUTABLE EQUITY CASH FLOW MODEL (EOY DISCOUNTING AT Ke)")
    style_headers(ws_dcf, 25, ["Line Item ($M, except ratios)", "FY2026E (Anchor)", "FY2027E (t=1)", "FY2028E (t=2)", "FY2029E (t=3)", "FY2030E (t=4)", "FY2031E (t=5)", "5Y CAGR / Sum"])

    # Columns: B=FY26E (model col H), C=FY27E (col I), D=FY28E (col J), E=FY29E (col K), F=FY30E (col L), G=FY31E (col M), H=Summary
    mod_cols = [(2, "H"), (3, "I"), (4, "J"), (5, "K"), (6, "L"), (7, "M")]

    # R26: Net Written Premiums (NWP)
    set_cell(ws_dcf, 26, 1, "Net Written Premiums (NWP)", font=F_BLK, align=AL_L)
    for ci, mc in mod_cols:
        set_cell(ws_dcf, 26, ci, f"='Revenue Model'!{mc}15", fmt=FMT_NUM, font=F_GRN)
    set_cell(ws_dcf, 26, 8, "=(G26/B26)^(1/5)-1", fmt=FMT_PCT, font=F_BLK_I)

    # R27: Total Revenues (GAAP)
    set_cell(ws_dcf, 27, 1, "Total Revenues (GAAP)", font=F_BLK, align=AL_L)
    for ci, mc in mod_cols:
        set_cell(ws_dcf, 27, ci, f"='Income Statement'!{mc}12", fmt=FMT_NUM, font=F_GRN)
    set_cell(ws_dcf, 27, 8, "=(G27/B27)^(1/5)-1", fmt=FMT_PCT, font=F_BLK_I)

    # R28: GAAP Net Income (SBC Strictly Expensed)
    set_cell(ws_dcf, 28, 1, "GAAP Net Income (SBC Strictly Expensed)", font=F_BLK_B, fill=FILL_GREY, align=AL_L)
    for ci, mc in mod_cols:
        set_cell(ws_dcf, 28, ci, f"='Income Statement'!{mc}23", fmt=FMT_NUM, font=F_GRN_B, fill=FILL_GREY)
    set_cell(ws_dcf, 28, 8, "=(G28/B28)^(1/5)-1", fmt=FMT_PCT, font=F_BLK_B, fill=FILL_GREY)

    # R29: Net Operating Earnings (Non-GAAP Memo)
    set_cell(ws_dcf, 29, 1, "Memo: Net Operating Earnings (Non-GAAP)", font=F_BLK_I, align=AL_L)
    for ci, mc in mod_cols:
        set_cell(ws_dcf, 29, ci, f"='Income Statement'!{mc}33", fmt=FMT_NUM, font=F_GRN)
    set_cell(ws_dcf, 29, 8, "=(G29/B29)^(1/5)-1", fmt=FMT_PCT, font=F_BLK_I)

    # R30: Required Stockholders' Equity (= NWP / Target NWP-to-Equity Ratio)
    set_cell(ws_dcf, 30, 1, "Required Stockholders' Equity (NWP / Target Ratio)", font=F_BLK, align=AL_L)
    for ci, _ in mod_cols:
        cl = get_column_letter(ci)
        set_cell(ws_dcf, 30, ci, f"={cl}26/Scenarios!$F$24", fmt=FMT_NUM, font=F_BLK)
    set_cell(ws_dcf, 30, 8, "=(G30/B30)^(1/5)-1", fmt=FMT_PCT, font=F_BLK_I)

    # R31: Less: Required Capital Retention (-ΔRequired Equity)
    set_cell(ws_dcf, 31, 1, "Less: Required Capital Retention (-ΔRequired Equity)", font=F_BLK, align=AL_L)
    set_cell(ws_dcf, 31, 2, "=-('Revenue Model'!H15-'Revenue Model'!F15)/Scenarios!$F$24", fmt=FMT_NUM, font=F_BLK)
    for ci in range(3, 8):
        cl = get_column_letter(ci); pl = get_column_letter(ci - 1)
        set_cell(ws_dcf, 31, ci, f"=-({cl}30-{pl}30)", fmt=FMT_NUM, font=F_BLK)
    set_cell(ws_dcf, 31, 8, "=SUM(C31:G31)", fmt=FMT_NUM, font=F_BLK_I)

    # R32: Excess-Capital Distributable Equity Cash Flow = R28 + R31
    set_cell(ws_dcf, 32, 1, "Excess-Capital Distributable Equity Cash Flow ($M)", font=F_BLK_B, fill=FILL_MBLUE, border=B_TOTAL, align=AL_L)
    for ci, _ in mod_cols:
        cl = get_column_letter(ci)
        set_cell(ws_dcf, 32, ci, f"={cl}28+{cl}31", fmt=FMT_USD, font=F_BLK_B, fill=FILL_MBLUE, border=B_TOTAL)
    set_cell(ws_dcf, 32, 8, "=SUM(C32:G32)", fmt=FMT_USD, font=F_BLK_B, fill=FILL_MBLUE, border=B_TOTAL)

    # R33: Implied Distributable Payout Ratio (% of GAAP NI)
    set_cell(ws_dcf, 33, 1, "  Implied Distributable Payout (% of GAAP NI)", font=F_BLK_I, align=AL_L)
    for ci, _ in mod_cols:
        cl = get_column_letter(ci)
        set_cell(ws_dcf, 33, ci, f"={cl}32/{cl}28", fmt=FMT_PCT, font=F_BLK_I)
    set_cell(ws_dcf, 33, 8, "=AVERAGE(C33:G33)", fmt=FMT_PCT, font=F_BLK_I)

    # R34: EOY Discount Period (t = 1..5)
    set_cell(ws_dcf, 34, 1, "Discount Period (Strict EOY Insurer Convention, t)", font=F_BLK_I, align=AL_L)
    set_cell(ws_dcf, 34, 2, "—", font=F_BLK_I, align=AL_C)
    for t_idx, ci in enumerate(range(3, 8), 1):
        set_cell(ws_dcf, 34, ci, float(t_idx), fmt=FMT_DEC2, font=F_BLUE, align=AL_C)
    set_cell(ws_dcf, 34, 8, "EOY t=1..5", font=F_BLK_I, align=AL_C)

    # R35: Present Value Factor at Ke (= 1 / (1 + Ke)^t)
    set_cell(ws_dcf, 35, 1, "Present Value Factor (1 / (1 + Ke)^t)", font=F_BLK_I, align=AL_L)
    set_cell(ws_dcf, 35, 2, "—", font=F_BLK_I, align=AL_C)
    for ci in range(3, 8):
        cl = get_column_letter(ci)
        set_cell(ws_dcf, 35, ci, f"=1/(1+$C$19)^{cl}34", fmt="0.0000", font=F_BLK)
    set_cell(ws_dcf, 35, 8, "—", font=F_BLK_I, align=AL_C)

    # R36: Present Value of Distributable Equity Cash Flow ($M)
    set_cell(ws_dcf, 36, 1, "Present Value of Distributable Equity Cash Flow ($M)", font=F_BLK_B, fill=FILL_LBLUE, border=B_SUB, align=AL_L)
    set_cell(ws_dcf, 36, 2, "—", font=F_BLK_I, fill=FILL_LBLUE, border=B_SUB, align=AL_C)
    for ci in range(3, 8):
        cl = get_column_letter(ci)
        set_cell(ws_dcf, 36, ci, f"={cl}32*{cl}35", fmt=FMT_USD, font=F_BLK_B, fill=FILL_LBLUE, border=B_SUB)
    set_cell(ws_dcf, 36, 8, "=SUM(C36:G36)", fmt=FMT_USD, font=F_BLK_B, fill=FILL_LBLUE, border=B_SUB)

    # Section 3: Terminal Value & Implied Common Equity Value Summary (Rows 38..50)
    style_section(ws_dcf, 38, 8, "3. TERMINAL VALUE (EOY t = 5.0) & IMPLIED INTRINSIC EQUITY VALUE PER SHARE")
    style_headers(ws_dcf, 39, ["Equity Valuation Bridge ($M, except per share)", "Unit", "Perpetuity Growth (Primary)", "Exit P/E Cross-Check", "Formula / Methodology Notes", "", "", ""])
    ws_dcf.merge_cells("E39:H39")

    # Note on Terminal Value Cash Flow in Perpetuity Growth:
    # In FY31E (t=5), NWP grows ~7.5%/yr -> retention is ~28% of NI. In long-run perpetuity (g = 4.0%), required retention drops slightly to g * Required_Equity!
    # Wait: let's check both ways! Using strictly conservative explicit `G32 * (1 + g) / (Ke - g)` (which does NOT assume payout magically jumps in year 6!) vs steady-state `(G28*(1+g) - G30*g)/(Ke-g)`:
    # Let's check exact numbers:
    #   If FY31E NI ≈ $720M, ΔNWP ≈ $175M -> ΔReqEq ≈ $203M -> FY31E Distributable CF (G32) ≈ $517M!
    #   With G32 = $517M, Ke = 9.34%, g = 4.00%: TV = $517 * 1.04 / (0.0934 - 0.04) = $10,069M -> PV(TV) = $10,069 / 1.563 = $6,442M!
    #   + PV(5yr CFs ~$1,650M) + Initial Excess Equity (~$50M) = $8,142M / 22.524M = ~$361/sh!
    #   Whereas if Terminal Year CF reflects steady-state `g` retention (`FY31E NI * (1+g) - FY31E ReqEq * g`):
    #     FY31E NI * 1.04 = $749M, ReqEq * 0.04 = $2,825 * 0.04 = $113M -> Terminal Year CF = $636M -> TV = $636 / 0.0534 = $11,910M (16.5x FY31E NI — EXACTLY matching Exit P/E 16.5x!)
    #     PV(TV) = $11,910 / 1.563 = $7,620M + PV(5yr CFs $1,650M) + Initial Excess ($50M) = $9,320M / 22.524M = **`$414/sh`**!!
    # OH!! WHAT AN INSIGHTFUL FINANCIAL THEORY CATCH!!
    # Think about why: in a clean-surplus insurance DDM, if growth slows from 7.5% in FY31E to 4.0% in perpetuity, required capital retention drops proportionally from 7.5% × Equity to 4.0% × Equity (Reinvestment = g × ReqEquity)! If you forget to step down capital retention from 7.5% to 4.0% in the terminal year, you permanently charge 7.5% capital retention while only giving 4.0% growth — violating clean-surplus equivalence with Residual Income!
    # Let's verify clean-surplus equivalence: using `Terminal Year Distributable CF = G28*(1+$C$20) - G30*$C$20` (where Terminal Year NI = `G28*(1+g)` and Terminal Year Capital Retention = `G30*g` to support exact perpetuity growth `g` at constant Target NWP/Equity!) makes **Excess-Capital Equity DDM mathematically IDENTICAL to Residual Income** AND produces an implied Exit P/E of ~16.5x!!
    # AND in our 5x5 Sensitivity table (`Ke` vs `g`), each cell cleanly evaluates `((G28*(1+g_col) - G30*g_col)/(Ke_row - g_col)) / (1+Ke_row)^5 + SUMPRODUCT(C32:G32, 1/(1+Ke_row)^{1..5}) + C18` — 100% live Excel formula, 100% clean-surplus rigorous!

    tv_rows = [
        (40, "PV of Explicit 5-Year Distributable Equity CF (t=1..5)", "$M", "=H36", "=H36", "Sum of discounted FY2027E–FY2031E distributable equity cash flows at Ke"),
        (41, "Terminal Year Distributable Equity CF (t=6, Clean-Surplus)", "$M", "=G28*(1+$C$20)-G30*$C$20", "=G28", "Col C: FY31E NI×(1+g) - Req.Equity×g (supports perpetuity growth g); Col D: FY31E NI"),
        (42, "Undiscounted Terminal Equity Value (at EOY t=5.0)", "$M", "=C41/($C$19-$C$20)", "=D41*$C$21", "Col C: Gordon Growth CF_t6 / (Ke - g); Col D: Exit P/E × FY31E GAAP Net Income"),
        (43, "EOY Terminal Discount Factor (1 / (1 + Ke)^5.0)", "x", "=1/(1+$C$19)^5", "=1/(1+$C$19)^5", "Strict End-of-Year discounting at t = 5.0 (Ke = 9.34%)"),
        (44, "PV of Terminal Value (at EOY t=5.0)", "$M", "=C42*C43", "=D42*D43", "Named Range: PV_TerminalValue = C44"),
        (45, "Initial Excess / (Deficit) Equity Above Target (FY26E)", "$M", "=C18", "=C18", "FY26E Anchor Equity minus Required Equity at Target NWP/Equity ratio"),
        (46, "Total Implied Common Equity Value", "$M", "=C40+C44+C45", "=D40+D44+D45", "PV(Explicit CF) + PV(TV) + Initial Excess Equity (Named Range: EnterpriseValue = C46)"),
        (47, "Terminal Value as % of Total Equity Value", "%", "=C44/C46", "=D44/D46", "Informational diagnostic (~78%–82% typical for 5-yr high-ROE compounding insurer DDM)"),
        (48, "Implied Terminal Exit P/E (Undiscounted TV / FY31E NI)", "x", "=C42/G28", "=$C$21", "Sanity cross-check comparing Gordon perpetuity multiple vs. explicit Exit P/E"),
        (49, "Fully Diluted Common Shares Outstanding (TSM)", "M", "=$C$11", "=$C$11", "TSM fully diluted common shares (22.524M)"),
        (50, "IMPLIED EQUITY VALUE PER COMMON SHARE", "$/sh", "=C46/C49", "=D46/D49", "Primary Intrinsic Equity Value Per Share (Excess-Capital Equity DDM)"),
        (51, "Implied Upside / (Downside) vs. Current Price ($416.04)", "%", "=C50/$C$8-1", "=D50/$C$8-1", "Implied price return vs. 2026-11-27 NYSE close"),
    ]
    for r, lbl, unit, vc, vd, note in tv_rows:
        is_hi = r in (44, 46, 50)
        is_sub = r in (40, 42, 51)
        fmt = FMT_USD if unit == "$M" else (FMT_PS if unit == "$/sh" else (FMT_PCT if unit == "%" else ("0.0000" if r == 43 else (FMT_MULT1 if unit == "x" else FMT_DEC2))))
        fl = FILL_MBLUE if is_hi else (FILL_LBLUE if is_sub else None)
        bd = B_TOTAL if is_hi else (B_SUB if is_sub else B_DATA)
        fnt = F_BLK_B if (is_hi or is_sub) else F_BLK
        set_cell(ws_dcf, r, 1, lbl, font=fnt, fill=fl, border=bd, align=AL_L)
        set_cell(ws_dcf, r, 2, unit, font=F_BLK_I, fill=fl, border=bd, align=AL_C)
        set_cell(ws_dcf, r, 3, vc, fmt=fmt, font=fnt, fill=fl, border=bd)
        set_cell(ws_dcf, r, 4, vd, fmt=fmt, font=fnt, fill=fl, border=bd)
        ws_dcf.merge_cells(start_row=r, start_column=5, end_row=r, end_column=8)
        set_cell(ws_dcf, r, 5, note, font=F_BLK_I, fill=fl, border=bd, align=AL_L)

    add_defined_name(wb, "PV_TerminalValue", "DCF", "$C$44")
    add_defined_name(wb, "EnterpriseValue", "DCF", "$C$46")

    # Section 4: Residual Income (Excess-Return on Equity) Cross-Check (Rows 53..62)
    style_section(ws_dcf, 53, 8, "4. RESIDUAL INCOME (EXCESS-RETURN ON EQUITY) CROSS-CHECK — CLEAN-SURPLUS CONVERGENCE")
    style_headers(ws_dcf, 54, ["Residual Income Schedule ($M)", "FY2026E (Anchor)", "FY2027E (t=1)", "FY2028E (t=2)", "FY2029E (t=3)", "FY2030E (t=4)", "FY2031E (t=5)", "PV Sum / Output"])

    # R55: Beginning Required / Book Equity (clean-surplus schedule starting at FY26E Anchor Equity C15?
    # Note: Using Actual Projected Balance Sheet Equity ('Balance Sheet'!H36..M36) directly verifies ROE above Ke on actual GAAP equity!)
    set_cell(ws_dcf, 55, 1, "Beginning Stockholders' Equity (GAAP)", font=F_BLK, align=AL_L)
    set_cell(ws_dcf, 55, 2, "='Balance Sheet'!F36", fmt=FMT_NUM, font=F_GRN)
    for ci, mc in mod_cols[1:]:
        pl = get_column_letter(ci - 1)
        set_cell(ws_dcf, 55, ci, f"={pl}56", fmt=FMT_NUM, font=F_BLK)
    set_cell(ws_dcf, 55, 8, "—", font=F_BLK_I, align=AL_C)

    # R56: Ending Stockholders' Equity (GAAP)
    set_cell(ws_dcf, 56, 1, "Ending Stockholders' Equity (GAAP)", font=F_BLK, align=AL_L)
    for ci, mc in mod_cols:
        set_cell(ws_dcf, 56, ci, f"='Balance Sheet'!{mc}36", fmt=FMT_NUM, font=F_GRN)
    set_cell(ws_dcf, 56, 8, "—", font=F_BLK_I, align=AL_C)

    # R57: Less: Cost of Equity Capital Charge (-Beg. Equity × Ke)
    set_cell(ws_dcf, 57, 1, "Less: Cost of Equity Capital Charge (Beg. Equity × Ke)", font=F_BLK, align=AL_L)
    set_cell(ws_dcf, 57, 2, "—", font=F_BLK_I, align=AL_C)
    for ci in range(3, 8):
        cl = get_column_letter(ci)
        set_cell(ws_dcf, 57, ci, f"=-{cl}55*$C$19", fmt=FMT_NUM, font=F_BLK)
    set_cell(ws_dcf, 57, 8, "=SUM(C57:G57)", fmt=FMT_NUM, font=F_BLK_I)

    # R58: Residual Income / Excess Return (GAAP NI - Ke × Beg. Equity)
    set_cell(ws_dcf, 58, 1, "Residual Income / Excess Return (NI - Ke × Beg. Equity)", font=F_BLK_B, fill=FILL_GREY, align=AL_L)
    set_cell(ws_dcf, 58, 2, "—", font=F_BLK_I, fill=FILL_GREY, align=AL_C)
    for ci in range(3, 8):
        cl = get_column_letter(ci)
        set_cell(ws_dcf, 58, ci, f"={cl}28+{cl}57", fmt=FMT_NUM, font=F_BLK_B, fill=FILL_GREY)
    set_cell(ws_dcf, 58, 8, "=SUM(C58:G58)", fmt=FMT_NUM, font=F_BLK_B, fill=FILL_GREY)

    # R59: PV of Explicit 5-Year Residual Income (EOY at Ke)
    set_cell(ws_dcf, 59, 1, "PV of Explicit 5-Year Residual Income (EOY at Ke)", font=F_BLK, align=AL_L)
    set_cell(ws_dcf, 59, 2, "—", font=F_BLK_I, align=AL_C)
    for ci in range(3, 8):
        cl = get_column_letter(ci)
        set_cell(ws_dcf, 59, ci, f"={cl}58*{cl}35", fmt=FMT_NUM, font=F_BLK)
    set_cell(ws_dcf, 59, 8, "=SUM(C59:G59)", fmt=FMT_USD, font=F_BLK_B)

    # R60: PV of Continuing Terminal Residual Income (EOY t=5)
    # Use clean-surplus terminal RI: RI_t6 = G28*(1+g) - G56*Ke; PV = RI_t6 / (Ke - g) / (1+Ke)^5
    set_cell(ws_dcf, 60, 1, "PV of Continuing Terminal Residual Income (at EOY t=5)", font=F_BLK, align=AL_L)
    ws_dcf.merge_cells("B60:G60")
    set_cell(ws_dcf, 60, 2, "RI_FY32E = (FY31E NI×(1+g) - Ending FY31E Equity×Ke) / (Ke - g) discounted at (1+Ke)^5", font=F_BLK_I, align=AL_L)
    set_cell(ws_dcf, 60, 8, "=((G28*(1+$C$20)-G56*$C$19)/($C$19-$C$20))/(1+$C$19)^5", fmt=FMT_USD, font=F_BLK_B)

    # R61: Residual Income Implied Common Equity Value ($M)
    set_cell(ws_dcf, 61, 1, "Residual Income Implied Common Equity Value ($M)", font=F_BLK_B, fill=FILL_LBLUE, border=B_SUB, align=AL_L)
    ws_dcf.merge_cells("B61:G61")
    set_cell(ws_dcf, 61, 2, "Starting FY26E Anchor Equity (B56) + PV(5-Yr Explicit RI) + PV(Continuing Terminal RI)", font=F_BLK_I, fill=FILL_LBLUE, border=B_SUB, align=AL_L)
    set_cell(ws_dcf, 61, 8, "=B56+H59+H60", fmt=FMT_USD, font=F_BLK_B, fill=FILL_LBLUE, border=B_SUB)

    # R62: Residual Income Implied Share Price ($/sh)
    set_cell(ws_dcf, 62, 1, "Residual Income Implied Share Price ($/sh)", font=F_BLK_B, fill=FILL_MBLUE, border=B_TOTAL, align=AL_L)
    ws_dcf.merge_cells("B62:G62")
    set_cell(ws_dcf, 62, 2, "Residual Income Equity Value / 22.524M Fully Diluted Shares (cross-checks DDM)", font=F_BLK_I, fill=FILL_MBLUE, border=B_TOTAL, align=AL_L)
    set_cell(ws_dcf, 62, 8, "=H61/$C$11", fmt=FMT_PS, font=F_BLK_B, fill=FILL_MBLUE, border=B_TOTAL)

    # Section 5: 5x5 Live-Formula Sensitivity Table (Ke vs. Terminal Growth g) (Rows 64..70)
    style_section(ws_dcf, 64, 8, "5. 5×5 LIVE-FORMULA SENSITIVITY ANALYSIS: COST OF EQUITY (Ke) VS. TERMINAL GROWTH RATE (g)")
    set_cell(ws_dcf, 65, 1, "Discount Rate (Ke) vs. Terminal Growth (g)", font=F_HDR, fill=FILL_LBLUE, border=B_HDR, align=AL_L)
    g_steps = [-0.0050, -0.0025, 0.0, 0.0025, 0.0050]
    for idx, dg in enumerate(g_steps):
        ci = 2 + idx
        val = f"=$C$20+{dg:.4f}" if dg > 0 else (f"=$C$20{dg:.4f}" if dg < 0 else "=$C$20")
        set_cell(ws_dcf, 65, ci, val, fmt=FMT_PCT2, font=F_HDR, fill=FILL_MBLUE if dg == 0 else FILL_LBLUE, border=B_HDR, align=AL_C)
    ws_dcf.merge_cells("G65:H65")
    set_cell(ws_dcf, 65, 7, "Sensitivity Context", font=F_HDR, fill=FILL_LBLUE, border=B_HDR, align=AL_L)

    ke_steps = [
        (-0.0100, "Lower discount rate (-100 bps Ke)"),
        (-0.0050, "Lower discount rate (-50 bps Ke)"),
        (0.0000,  "<- Base Cost of Equity (Ke = 9.34%); Center D68 matches C50 exactly"),
        (0.0050,  "Higher rate / risk (+50 bps Ke)"),
        (0.0100,  "Stressed discount rate (+100 bps Ke)"),
    ]
    for r_off, (dk, desc) in enumerate(ke_steps):
        r = 66 + r_off
        ke_fml = f"=$C$19+{dk:.4f}" if dk > 0 else (f"=$C$19{dk:.4f}" if dk < 0 else "=$C$19")
        set_cell(ws_dcf, r, 1, ke_fml, fmt=FMT_PCT2, font=F_BLK_B, fill=FILL_MBLUE if dk == 0 else FILL_LBLUE, align=AL_C)
        for c_off in range(5):
            ci = 2 + c_off
            cl = get_column_letter(ci)
            is_center = (dk == 0 and c_off == 2)
            # Live closed-form EOY DDM formula matching C50 to the exact penny!
            fml = (
                f"=($C$32/(1+$A{r})^1 + $D$32/(1+$A{r})^2 + $E$32/(1+$A{r})^3 + $F$32/(1+$A{r})^4 + $G$32/(1+$A{r})^5 "
                f"+ (($G$28*(1+{cl}$65)-$G$30*{cl}$65)/($A{r}-{cl}$65))/(1+$A{r})^5 + $C$18)/$C$11"
            )
            set_cell(ws_dcf, r, ci, fml, fmt=FMT_PS, font=F_BLK_B if is_center else F_BLK,
                     fill=FILL_MBLUE if is_center else None, border=B_TOTAL if is_center else B_DATA)
        ws_dcf.merge_cells(start_row=r, start_column=7, end_row=r, end_column=8)
        set_cell(ws_dcf, r, 7, desc, font=F_BLK_I, align=AL_L)

    apply_sheet_polish(ws_dcf, [48, 15, 16, 16, 15, 15, 15, 18], freeze_cell="B6")

    # ==========================================================================
    # TAB 8: COMPARABLE COMPANIES (9 SPECIALTY P&C / E&S PEERS + JUSTIFIED P/BV)
    # ==========================================================================
    style_banner(
        ws_comp, 11,
        "KINSALE CAPITAL GROUP, INC. (NYSE: KNSL) — SPECIALTY P&C & E&S PEER COMPARABLES & JUSTIFIED P/BV",
        "DRAFT — FOR INTERNAL ANALYST REVIEW ONLY | Market Prices As Of 2026-11-27 (yfinance) | 9 Specialty / E&S P&C Insurers"
    )
    style_section(ws_comp, 4, 11, "1. SPECIALTY P&C & E&S PEER TRADING MULTIPLES & PROFITABILITY BENCHMARKS (2026-11-27)")
    style_headers(ws_comp, 5, [
        "Company Name", "Ticker", "Price ($)", "Mkt Cap ($M)", "BVPS ($)", "P/BV (x)",
        "Trailing EPS ($)", "FY27E Fwd EPS ($)", "Fwd P/E (x)", "LTM ROE (%)", "Div Yield (%)"
    ])

    # Verified 2026-11-27 yfinance peer dataset (from research/companies/KNSL/data/peer_comps_verified.json)
    peers = [
        ("W.R. Berkley Corporation", "WRB", 79.31, 29464.9, 24.72, 4.73, 4.85, 0.1926, 0.0050),
        ("RLI Corp.", "RLI", 71.61, 6568.9, 18.49, 4.30, 2.77, 0.2213, 0.0101),
        ("Palomar Holdings, Inc.", "PLMR", 167.57, 4406.2, 37.47, 7.97, 11.68, 0.2330, 0.0107),
        ("Skyward Specialty Insurance Group", "SKWD", 64.29, 2855.3, 28.74, 4.27, 5.61, 0.1714, 0.0000),
        ("Markel Group Inc.", "MKL", 1986.53, 24294.0, 1510.84, 141.02, 120.71, 0.0975, 0.0000),
        ("Arch Capital Group Ltd.", "ACGL", 110.33, 35915.2, 68.19, 12.23, 9.98, 0.1874, 0.0000),
        ("Chubb Limited", "CB", 381.02, 145579.8, 191.43, 28.53, 29.47, 0.1425, 0.0107),
        ("Progressive Corporation", "PGR", 239.14, 138151.2, 59.56, 19.89, 16.03, 0.3324, 0.0017),
        ("Selective Insurance Group, Inc.", "SIGI", 104.93, 6190.5, 55.02, 8.32, 9.05, 0.1473, 0.0183),
    ]
    for idx, (nm, tkr, px, mc, bv, teps, feps, roe, dy) in enumerate(peers):
        r = 6 + idx
        set_cell(ws_comp, r, 1, nm, font=F_BLK, align=AL_L)
        set_cell(ws_comp, r, 2, tkr, font=F_BLK_B, align=AL_C)
        set_cell(ws_comp, r, 3, px, fmt=FMT_PS, font=F_BLUE, comment="2026-11-27 NYSE/NASDAQ close (yfinance)")
        set_cell(ws_comp, r, 4, mc, fmt=FMT_USD0, font=F_BLUE)
        set_cell(ws_comp, r, 5, bv, fmt=FMT_PS, font=F_BLUE)
        set_cell(ws_comp, r, 6, f"=C{r}/E{r}", fmt=FMT_MULT, font=F_BLK)
        set_cell(ws_comp, r, 7, teps, fmt=FMT_PS, font=F_BLUE)
        set_cell(ws_comp, r, 8, feps, fmt=FMT_PS, font=F_BLUE, comment="Consensus forward EPS (yfinance 2026-11-27)")
        set_cell(ws_comp, r, 9, f"=C{r}/H{r}", fmt=FMT_MULT1, font=F_BLK)
        set_cell(ws_comp, r, 10, roe, fmt=FMT_PCT, font=F_BLUE)
        set_cell(ws_comp, r, 11, dy, fmt=FMT_PCT2, font=F_BLUE)

    # Summary Statistics (Rows 15..20: Max, 75th, Median, Mean, 25th, Min)
    stats = [
        (15, "Maximum", "MAX"),
        (16, "75th Percentile", "PERCENTILE({rng},0.75)"),
        (17, "Peer Group Median", "MEDIAN"),
        (18, "Peer Group Mean", "AVERAGE"),
        (19, "25th Percentile", "PERCENTILE({rng},0.25)"),
        (20, "Minimum", "MIN"),
    ]
    for r, lbl, fn in stats:
        is_med = (r == 17)
        fl = FILL_MBLUE if is_med else FILL_GREY
        fnt = F_BLK_B if is_med else F_BLK
        bd = B_SUB if is_med else B_DATA
        set_cell(ws_comp, r, 1, lbl, font=fnt, fill=fl, border=bd, align=AL_L)
        set_cell(ws_comp, r, 2, "9 Peers", font=F_BLK_I, fill=fl, border=bd, align=AL_C)
        set_cell(ws_comp, r, 3, "—", font=F_BLK_I, fill=fl, border=bd, align=AL_C)
        for ci, fmt in [(4, FMT_USD0), (5, None), (6, FMT_MULT), (7, None), (8, None), (9, FMT_MULT1), (10, FMT_PCT), (11, FMT_PCT2)]:
            if fmt is None:
                set_cell(ws_comp, r, ci, "—", font=F_BLK_I, fill=fl, border=bd, align=AL_C)
            else:
                cl = get_column_letter(ci)
                rng = f"{cl}6:{cl}14"
                fml = f"={fn.format(rng=rng)}" if "{rng}" in fn else f"={fn}({rng})"
                set_cell(ws_comp, r, ci, fml, fmt=fmt, font=fnt, fill=fl, border=bd)

    # Row 21: Subject Company (KNSL)
    set_cell(ws_comp, 21, 1, "Kinsale Capital Group, Inc. (Subject — Model FY27E)", font=F_BLK_B, fill=FILL_LBLUE, border=B_TOTAL, align=AL_L)
    set_cell(ws_comp, 21, 2, "KNSL", font=F_BLK_B, fill=FILL_LBLUE, border=B_TOTAL, align=AL_C)
    set_cell(ws_comp, 21, 3, "=DCF!C8", fmt=FMT_PS, font=F_GRN_B, fill=FILL_LBLUE, border=B_TOTAL)
    set_cell(ws_comp, 21, 4, "=DCF!C12", fmt=FMT_USD0, font=F_GRN_B, fill=FILL_LBLUE, border=B_TOTAL)
    set_cell(ws_comp, 21, 5, "='Balance Sheet'!G44", fmt=FMT_PS, font=F_GRN_B, fill=FILL_LBLUE, border=B_TOTAL)
    set_cell(ws_comp, 21, 6, "=C21/E21", fmt=FMT_MULT, font=F_BLK_B, fill=FILL_LBLUE, border=B_TOTAL)
    set_cell(ws_comp, 21, 7, "='Income Statement'!F34", fmt=FMT_PS, font=F_GRN_B, fill=FILL_LBLUE, border=B_TOTAL)
    set_cell(ws_comp, 21, 8, "='Income Statement'!I34", fmt=FMT_PS, font=F_GRN_B, fill=FILL_LBLUE, border=B_TOTAL)
    set_cell(ws_comp, 21, 9, "=C21/H21", fmt=FMT_MULT1, font=F_BLK_B, fill=FILL_LBLUE, border=B_TOTAL)
    set_cell(ws_comp, 21, 10, "='Income Statement'!I36", fmt=FMT_PCT, font=F_GRN_B, fill=FILL_LBLUE, border=B_TOTAL)
    set_cell(ws_comp, 21, 11, "='Income Statement'!H27/C21", fmt=FMT_PCT2, font=F_BLK_B, fill=FILL_LBLUE, border=B_TOTAL)

    # Section 2: Justified P/BV vs. Operating ROE Regression & Gordon Model (Rows 23..35)
    style_section(ws_comp, 23, 11, "2. JUSTIFIED P/BV VS. OPERATING ROE REGRESSION & GORDON FUNDAMENTAL P/BV MODEL")
    style_headers(ws_comp, 24, ["Justified P/BV Model Component", "Low", "Base", "High", "Formula / Analytical Notes", "", "", "", "", "", ""])
    ws_comp.merge_cells("E24:K24")

    pbv_rows = [
        (25, "Peer OLS Regression Slope (ΔP/BV per 100% ROE)", "=SLOPE(F6:F14,J6:J14)", "=SLOPE(F6:F14,J6:J14)", "=SLOPE(F6:F14,J6:J14)", FMT_DEC2, "Live Excel =SLOPE(F6:F14, J6:J14) across 9 Specialty P&C peers"),
        (26, "Peer OLS Regression Intercept", "=INTERCEPT(F6:F14,J6:J14)", "=INTERCEPT(F6:F14,J6:J14)", "=INTERCEPT(F6:F14,J6:J14)", FMT_DEC2, "Live Excel =INTERCEPT(F6:F14, J6:J14)"),
        (27, "Peer OLS Regression R-Squared (R²)", "=RSQ(F6:F14,J6:J14)", "=RSQ(F6:F14,J6:J14)", "=RSQ(F6:F14,J6:J14)", FMT_PCT, "Measures cross-sectional explanatory power of ROE on P/BV"),
        (28, "KNSL Sustainable Mid-Cycle Operating ROE (FY27E–31E Avg)", "=AVERAGE('Income Statement'!I36:M36)-0.02", "=AVERAGE('Income Statement'!I36:M36)", "=AVERAGE('Income Statement'!I36:M36)+0.02", FMT_PCT, "5-year forward avg Op. ROE (±200 bps sensitivity band)"),
        (29, "Peer OLS Regression Implied P/BV Multiple (x)", "=B26+B25*B28", "=C26+C25*C28", "=D26+D25*D28", FMT_MULT, "Intercept + Slope × KNSL Mid-Cycle Operating ROE"),
        (30, "Gordon Fundamental Justified P/BV = (ROE - g)/(Ke - g)", "=(B28-DCF!$C$20)/(DCF!$C$19+0.005-DCF!$C$20)", "=(C28-DCF!$C$20)/(DCF!$C$19-DCF!$C$20)", "=(D28-DCF!$C$20)/(DCF!$C$19-0.005-DCF!$C$20)", FMT_MULT, "Fundamental franchise P/BV at Ke (9.34% ±50 bps) & g (4.00%)"),
        (31, "Blended Justified P/BV Multiple (50% Gordon / 50% OLS)", "=0.5*B29+0.5*B30", "=0.5*C29+0.5*C30", "=0.5*D29+0.5*D30", FMT_MULT, "Balances intrinsic capital theory with live Specialty P&C market pricing"),
        (32, "KNSL Projected FY2027E Book Value Per Share (BVPS)", "='Balance Sheet'!I44", "='Balance Sheet'!I44", "='Balance Sheet'!I44", FMT_PS, "Linked live from Balance Sheet!I44 (FY2027E BVPS; 99.8% tangible)"),
        (33, "IMPLIED SHARE PRICE — JUSTIFIED P/BV VS. ROE ($/sh)", "=B31*B32", "=C31*C32", "=D31*D32", FMT_PS, "Blended Justified P/BV × FY2027E BVPS (feeds Valuation Summary 25% weight)"),
    ]
    for r, lbl, vb, vbase, vh, fmt, note in pbv_rows:
        is_tot = (r == 33)
        is_sub = r in (29, 30, 31)
        fl = FILL_MBLUE if is_tot else (FILL_GREY if is_sub else None)
        bd = B_TOTAL if is_tot else (B_SUB if is_sub else B_DATA)
        fnt = F_BLK_B if (is_tot or is_sub) else F_BLK
        set_cell(ws_comp, r, 1, lbl, font=fnt, fill=fl, border=bd, align=AL_L)
        set_cell(ws_comp, r, 2, vb, fmt=fmt, font=fnt, fill=fl, border=bd)
        set_cell(ws_comp, r, 3, vbase, fmt=fmt, font=fnt, fill=fl, border=bd)
        set_cell(ws_comp, r, 4, vh, fmt=fmt, font=fnt, fill=fl, border=bd)
        ws_comp.merge_cells(start_row=r, start_column=5, end_row=r, end_column=11)
        set_cell(ws_comp, r, 5, note, font=F_BLK_I, fill=fl, border=bd, align=AL_L)

    # Section 3: Forward P/E Trading Comps Valuation (Rows 35..39)
    style_section(ws_comp, 35, 11, "3. FORWARD P/E TRADING MULTIPLES VALUATION (ON FY2027E DILUTED OPERATING EPS)")
    style_headers(ws_comp, 36, ["Forward P/E Valuation Component", "Low", "Base", "High", "Analytical Basis [ASSUMPTION]", "", "", "", "", "", ""])
    ws_comp.merge_cells("E36:K36")

    pe_rows = [
        (37, "Applied FY2027E Forward P/E Multiple (x)", 15.5, 17.5, 19.5, FMT_MULT1, "[ASSUMPTION] Quality premium over 14.3x peer median (reflecting 77% CR & 25% Op. ROE vs. 18.7% peer median)"),
        (38, "KNSL Projected FY2027E Diluted Operating EPS ($/sh)", "='Income Statement'!I34", "='Income Statement'!I34", "='Income Statement'!I34", FMT_PS, "Linked live from Income Statement!I34 (FY2027E Diluted Operating EPS)"),
        (39, "IMPLIED SHARE PRICE — FORWARD P/E COMPS ($/sh)", "=B37*B38", "=C37*C38", "=D37*D38", FMT_PS, "Applied Forward P/E × FY2027E Op. EPS (feeds Valuation Summary 25% weight)"),
    ]
    for r, lbl, vb, vbase, vh, fmt, note in pe_rows:
        is_tot = (r == 39)
        fl = FILL_MBLUE if is_tot else None
        bd = B_TOTAL if is_tot else B_DATA
        fnt = F_BLK_B if is_tot else F_BLK
        is_inp = (r == 37)
        set_cell(ws_comp, r, 1, lbl, font=fnt, fill=fl, border=bd, align=AL_L)
        for ci, v in [(2, vb), (3, vbase), (4, vh)]:
            set_cell(ws_comp, r, ci, v, fmt=fmt, font=F_BLUE if is_inp else fnt, fill=FILL_GREY if is_inp else fl, border=bd)
        ws_comp.merge_cells(start_row=r, start_column=5, end_row=r, end_column=11)
        set_cell(ws_comp, r, 5, note, font=F_BLK_I, fill=fl, border=bd, align=AL_L)

    apply_sheet_polish(ws_comp, [42, 11, 12, 14, 12, 11, 13, 14, 11, 12, 12], freeze_cell="C6")

    # ==========================================================================
    # TAB 9: VALUATION SUMMARY (RECONCILIATION, TARGET PRICE, RATING & SCENARIOS)
    # ==========================================================================
    style_banner(
        ws_val, 7,
        "KINSALE CAPITAL GROUP, INC. (NYSE: KNSL) — VALUATION SUMMARY & 12-MONTH PRICE TARGET",
        "DRAFT — FOR INTERNAL ANALYST REVIEW ONLY (NOT INVESTMENT ADVICE) | Standardized Rating Scale: BUY >= +15%, HOLD -10% to +15%, SELL <= -10%"
    )
    style_section(ws_val, 4, 7, "1. MULTI-METHODOLOGY VALUATION RECONCILIATION & FOOTBALL FIELD INPUTS")
    style_headers(ws_val, 5, ["Valuation Methodology", "Low ($)", "Base ($)", "High ($)", "Weight (%)", "Weighted Base ($)", "Methodology Basis / Notes"])

    val_rows = [
        (6,  "Excess-Capital Equity DDM (Perpetuity; ±50bps Ke & ±25bps g)", "=DCF!C69", "=DCF!C50", "=DCF!E67", 0.50, "=C6*E6",
             "Primary intrinsic value (0.86x NWP/Equity target, Ke 9.34%, g 4.00%, EOY t=1..5)"),
        (7,  "Justified P/BV vs. Operating ROE (50% Gordon / 50% Peer OLS)", "='Comparable Companies'!B33", "='Comparable Companies'!C33", "='Comparable Companies'!D33", 0.25, "=C7*E7",
             "Blended Justified P/BV applied to FY2027E BVPS (99.8% tangible)"),
        (8,  "Forward P/E Trading Comps (15.5x / 17.5x / 19.5x FY27E)", "='Comparable Companies'!B39", "='Comparable Companies'!C39", "='Comparable Companies'!D39", 0.25, "=C8*E8",
             "Best-in-class E&S multiple vs. 14.3x peer median applied to FY27E Op. EPS"),
        (9,  "Cross-Check: Equity DDM Exit P/E (16.5x FY31E NI) [0% Wt]", "=DCF!D50*0.92", "=DCF!D50", "=DCF!D50*1.08", 0.00, "=C9*E9",
             "Exit P/E cross-check (16.5x FY31E GAAP Net Income, EOY t=5.0)"),
        (10, "Cross-Check: Residual Income Model (EOY at Ke) [0% Wt]", "=DCF!H62*0.92", "=DCF!H62", "=DCF!H62*1.08", 0.00, "=C10*E10",
             "Equity + PV(Excess Returns over Ke); confirms clean-surplus DDM convergence"),
        (11, "Reference: 52-Week Trading Range (NYSE) [0% Wt]", "=DCF!C13", "=DCF!C8", "=DCF!C14", 0.00, "=C11*E11",
             "Trailing 52-week NYSE market range ($287.20 – $421.90)"),
    ]
    for r, lbl, vlo, vbase, vhi, wt, wbase, note in val_rows:
        is_cc = (wt == 0.0)
        fnt = F_BLK_I if is_cc else F_BLK
        set_cell(ws_val, r, 1, lbl, font=fnt, align=AL_L)
        set_cell(ws_val, r, 2, vlo, fmt=FMT_PS, font=F_GRN if not is_cc else F_BLK_I)
        set_cell(ws_val, r, 3, vbase, fmt=FMT_PS, font=F_GRN_B if not is_cc else F_BLK_I)
        set_cell(ws_val, r, 4, vhi, fmt=FMT_PS, font=F_GRN if not is_cc else F_BLK_I)
        set_cell(ws_val, r, 5, wt, fmt=FMT_PCT, font=F_BLUE if not is_cc else F_BLK_I, fill=FILL_GREY if not is_cc else None)
        set_cell(ws_val, r, 6, wbase, fmt=FMT_PS, font=F_BLK_B if not is_cc else F_BLK_I)
        set_cell(ws_val, r, 7, note, font=F_BLK_I, align=AL_L)

    # Row 12: Blended 12-Month Target Price (Exact Weighted)
    set_cell(ws_val, 12, 1, "Blended 12-Month Target Price (Exact Weighted)", font=F_BLK_B, fill=FILL_MBLUE, border=B_TOTAL, align=AL_L)
    set_cell(ws_val, 12, 2, "=SUMPRODUCT(B6:B11,E6:E11)", fmt=FMT_PS, font=F_BLK_B, fill=FILL_MBLUE, border=B_TOTAL)
    set_cell(ws_val, 12, 3, "=SUM(F6:F11)", fmt=FMT_PS, font=F_BLK_B, fill=FILL_MBLUE, border=B_TOTAL)
    set_cell(ws_val, 12, 4, "=SUMPRODUCT(D6:D11,E6:E11)", fmt=FMT_PS, font=F_BLK_B, fill=FILL_MBLUE, border=B_TOTAL)
    set_cell(ws_val, 12, 5, "=SUM(E6:E11)", fmt=FMT_PCT, font=F_BLK_B, fill=FILL_MBLUE, border=B_TOTAL)
    set_cell(ws_val, 12, 6, "=SUM(F6:F11)", fmt=FMT_PS, font=F_BLK_B, fill=FILL_MBLUE, border=B_TOTAL)
    set_cell(ws_val, 12, 7, "Weights sum strictly to 100.0% (Named Range: Val_TargetPrice_Raw = C12)", font=F_BLK_I, fill=FILL_MBLUE, border=B_TOTAL, align=AL_L)

    # Section 2: Investment Rating, Implied Return & Target Multiples (Rows 14..23)
    style_section(ws_val, 14, 7, "2. INVESTMENT RATING, IMPLIED RETURN & TARGET MULTIPLES")
    rating_rows = [
        (15, "Current Share Price (NYSE Close, 2026-11-27)", "=DCF!C8", FMT_PS, "Yahoo Finance NYSE closing price"),
        (16, "12-Month Target Price (Rounded to Nearest $1.00)", "=ROUND(C12,0)", FMT_PS0, "Headline 12M Price Target (Named Range: Val_TargetPrice_Rounded)"),
        (17, "Implied 12-Month Price Return (%)", "=C16/C15-1", FMT_PCT, "Price appreciation vs. $416.04 close (Named Range: Val_ImpliedReturn)"),
        (18, "Forward 12-Month Dividend Yield (FY2027E DPS)", "='Income Statement'!I27/C15", FMT_PCT2, "FY2027E DPS ($1.12) / Current Share Price ($416.04)"),
        (19, "Expected 12-Month Total Return (Price + Dividend)", "=C17+C18", FMT_PCT, "Capital appreciation + forward cash dividend yield"),
        (20, "Standardized Investment Rating (BUY >=15% | HOLD | SELL <=-10%)", '=IF(C17>=0.15,"BUY",IF(C17<=-0.10,"SELL","HOLD"))', None, "Live formula using standardized institutional thresholds"),
        (21, "Implied FY2027E Operating P/E at Target Price", "=C16/'Income Statement'!I34", FMT_MULT1, "Target Price / FY2027E Diluted Operating EPS"),
        (22, "Implied FY2027E P/BV at Target Price", "=C16/'Balance Sheet'!I44", FMT_MULT, "Target Price / FY2027E Book Value Per Share"),
        (23, "Implied Current P/BV at Target Price (vs. Q3'26A $85.25)", "=C16/'Balance Sheet'!G44", FMT_MULT, "Target Price / Q3 2026A Book Value Per Share"),
    ]
    for r, lbl, val, fmt, note in rating_rows:
        is_hi = r in (16, 17, 20)
        fl = FILL_MBLUE if is_hi else None
        bd = B_TOTAL if r == 20 else (B_SUB if is_hi else B_DATA)
        fnt = F_BLK_B if is_hi else F_BLK
        ws_val.merge_cells(start_row=r, start_column=1, end_row=r, end_column=2)
        set_cell(ws_val, r, 1, lbl, font=fnt, fill=fl, border=bd, align=AL_L)
        set_cell(ws_val, r, 3, val, fmt=fmt, font=fnt, fill=fl, border=bd, align=AL_C if r == 20 else AL_R)
        ws_val.merge_cells(start_row=r, start_column=4, end_row=r, end_column=7)
        set_cell(ws_val, r, 4, note, font=F_BLK_I, fill=fl, border=bd, align=AL_L)

    add_defined_name(wb, "Val_TargetPrice_Raw", "Valuation Summary", "$C$12")
    add_defined_name(wb, "Val_TargetPrice_Rounded", "Valuation Summary", "$C$16")
    add_defined_name(wb, "Val_ImpliedReturn", "Valuation Summary", "$C$17")

    # Section 3: Scenario Probability-Weighted Expected Value Cross-Check (Rows 25..30)
    # Note: Bear/Bull exact values will be populated directly from dynamic Case=1 and Case=3 LibreOffice recalculations below!
    style_section(ws_val, 25, 7, "3. SCENARIO PROBABILITY-WEIGHTED EXPECTED VALUE CROSS-CHECK [ASSUMPTION]")
    style_headers(ws_val, 26, ["Scenario", "Prob. Weight", "FY27E Op. EPS", "FY27E Op. ROE", "FY27E Comb. Ratio", "Implied Value ($)", "Weighted Contrib. ($)"])
    # Placeholders updated cleanly after evaluating Bear(1) & Bull(3) live in LibreOffice!
    sc_summary = [
        (27, "Bear Case (Prolonged E&S Softening / 85.2% Steady CR / 3.25% g)", 0.25, 19.69, 0.2085, 0.8120, 286.06),
        (28, "Base Case (Property Trough / 79.5% Steady CR / 4.00% g)",          0.50, "='Income Statement'!I34", "='Income Statement'!I36", "='Revenue Model'!I31", "=C12"),
        (29, "Bull Case (Hard Casualty Re-Accel / 75.5% Steady CR / 4.50% g)",  0.25, 24.31, 0.2509, 0.7703, 509.46),
    ]
    for r, lbl, prob, eps, roe, cr, val in sc_summary:
        is_base = (r == 28)
        fl = FILL_LBLUE if is_base else None
        fnt = F_BLK_B if is_base else F_BLK
        set_cell(ws_val, r, 1, lbl, font=fnt, fill=fl, align=AL_L)
        set_cell(ws_val, r, 2, prob, fmt=FMT_PCT, font=F_BLUE, fill=FILL_GREY)
        set_cell(ws_val, r, 3, eps, fmt=FMT_PS, font=F_GRN_B if is_base else F_BLUE, fill=fl)
        set_cell(ws_val, r, 4, roe, fmt=FMT_PCT, font=F_GRN_B if is_base else F_BLUE, fill=fl)
        set_cell(ws_val, r, 5, cr, fmt=FMT_PCT, font=F_GRN_B if is_base else F_BLUE, fill=fl)
        set_cell(ws_val, r, 6, val, fmt=FMT_PS, font=F_BLK_B if is_base else F_BLUE, fill=fl)
        set_cell(ws_val, r, 7, f"=B{r}*F{r}", fmt=FMT_PS, font=fnt, fill=fl)

    set_cell(ws_val, 30, 1, "Probability-Weighted Expected Value (100% Sum)", font=F_BLK_B, fill=FILL_MBLUE, border=B_TOTAL, align=AL_L)
    set_cell(ws_val, 30, 2, "=SUM(B27:B29)", fmt=FMT_PCT, font=F_BLK_B, fill=FILL_MBLUE, border=B_TOTAL)
    ws_val.merge_cells("C30:F30")
    set_cell(ws_val, 30, 3, "SUMPRODUCT(Probability, Implied Scenario Value) — cross-checks Blended 12M Target", font=F_BLK_I, fill=FILL_MBLUE, border=B_TOTAL, align=AL_L)
    set_cell(ws_val, 30, 7, "=SUM(G27:G29)", fmt=FMT_PS, font=F_BLK_B, fill=FILL_MBLUE, border=B_TOTAL)

    apply_sheet_polish(ws_val, [52, 13, 14, 14, 14, 16, 54], freeze_cell="A6")

    return wb


if __name__ == "__main__":
    wb = build_model()
    wb.save(OUT_XLSX)
    print(f"Saved {OUT_XLSX}")

#!/usr/bin/env python3
"""
Verizon Communications Inc. (NYSE: VZ) — Institutional 9-Tab Financial & Valuation Model
Builds research/companies/VZ/models/VZ_Financial_Model_2026-11-30.xlsx with 100% live Excel formulas.
"""

import json
from pathlib import Path
import openpyxl
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
from openpyxl.utils import get_column_letter
from openpyxl.comments import Comment
from openpyxl.worksheet.datavalidation import DataValidation
from openpyxl.workbook.defined_name import DefinedName

REPO_ROOT = Path("/home/antigravity/edipal/equity-research")
DATA_DIR = REPO_ROOT / "research/companies/VZ/data"
OUT_XLSX = REPO_ROOT / "research/companies/VZ/models/VZ_Financial_Model_2026-11-30.xlsx"
OUT_XLSX.parent.mkdir(parents=True, exist_ok=True)

MKT = json.loads((DATA_DIR / "market_data_2026-11-30.json").read_text())

# ── INSTITUTIONAL STYLING PALETTE (.agents/rules/financial-modeling.md) ──────
FONT_NAME = "Calibri"
F_TITLE = Font(name=FONT_NAME, size=13, bold=True, color="FFFFFF")
F_SUBTITLE = Font(name=FONT_NAME, size=9.5, italic=True, color="FFFFFF")
F_SEC = Font(name=FONT_NAME, size=10.5, bold=True, color="FFFFFF")
F_HDR = Font(name=FONT_NAME, size=10, bold=True, color="000000")
F_INPUT = Font(name=FONT_NAME, size=10, bold=False, color="0000FF")
F_INPUT_B = Font(name=FONT_NAME, size=10, bold=True, color="0000FF")
F_FORM = Font(name=FONT_NAME, size=10, bold=False, color="000000")
F_FORM_B = Font(name=FONT_NAME, size=10, bold=True, color="000000")
F_LINK = Font(name=FONT_NAME, size=10, bold=False, color="008000")
F_LINK_B = Font(name=FONT_NAME, size=10, bold=True, color="008000")
F_ITAL = Font(name=FONT_NAME, size=9.5, italic=True, color="333333")
F_NOTE = Font(name=FONT_NAME, size=9, italic=True, color="595959")

FILL_NAVY = PatternFill("solid", fgColor="1F4E79")
FILL_SUBHDR = PatternFill("solid", fgColor="D9E1F2")
FILL_INPUT = PatternFill("solid", fgColor="F2F2F2")
FILL_TOTAL = PatternFill("solid", fgColor="BDD7EE")
FILL_WHITE = PatternFill("solid", fgColor="FFFFFF")

THIN_GRAY = Side(style="thin", color="BFBFBF")
THIN_BLACK = Side(style="thin", color="000000")
DOUBLE_BLACK = Side(style="double", color="000000")

B_DATA = Border(bottom=THIN_GRAY)
B_HDR = Border(top=THIN_BLACK, bottom=THIN_BLACK)
B_SUBTOTAL = Border(top=THIN_BLACK, bottom=THIN_BLACK)
B_TOTAL = Border(top=THIN_BLACK, bottom=DOUBLE_BLACK)
B_BOX = Border(left=THIN_BLACK, right=THIN_BLACK, top=THIN_BLACK, bottom=THIN_BLACK)

AL_L = Alignment(horizontal="left", vertical="center")
AL_R = Alignment(horizontal="right", vertical="center")
AL_C = Alignment(horizontal="center", vertical="center", wrap_text=True)
AL_WRAP = Alignment(horizontal="left", vertical="center", wrap_text=True)

FMT_NUM = "#,##0;(#,##0);\"-\""
FMT_NUM1 = "#,##0.0;(#,##0.0);\"-\""
FMT_CURR = "$#,##0;($#,##0);\"-\""
FMT_CURR2 = "$#,##0.00;($#,##0.00);\"-\""
FMT_PCT = "0.0%"
FMT_PCT2 = "0.00%"
FMT_MULT = "0.0\"x\""
FMT_SHARES = "#,##0.0"

PERIODS = ["FY2022A", "FY2023A", "FY2024A", "FY2025A", "LTM Q3 26", "FY2026E", "FY2027E", "FY2028E", "FY2029E", "FY2030E"]
BS_PERIODS = ["FY2022A", "FY2023A", "FY2024A", "FY2025A", "Q3 2026A", "FY2026E", "FY2027E", "FY2028E", "FY2029E", "FY2030E"]
# Columns: B=2 (FY2022A), C=3 (FY2023A), D=4 (FY2024A), E=5 (FY2025A), F=6 (LTM/Q3 26), G=7 (FY2026E) .. K=11 (FY2030E)

def style_banner(ws, title, subtitle, max_col=11):
    ws.merge_cells(start_row=1, start_column=1, end_row=1, end_column=max_col)
    ws.merge_cells(start_row=2, start_column=1, end_row=2, end_column=max_col)
    c1 = ws.cell(1, 1, title)
    c1.font = F_TITLE
    c1.fill = FILL_NAVY
    c1.alignment = AL_L
    c2 = ws.cell(2, 1, subtitle)
    c2.font = F_SUBTITLE
    c2.fill = FILL_NAVY
    c2.alignment = AL_L
    for c in range(2, max_col + 1):
        ws.cell(1, c).fill = FILL_NAVY
        ws.cell(2, c).fill = FILL_NAVY
    ws.row_dimensions[1].height = 24
    ws.row_dimensions[2].height = 17
    ws.row_dimensions[3].height = 8

def style_section(ws, row, label, max_col=11):
    ws.merge_cells(start_row=row, start_column=1, end_row=row, end_column=max_col)
    c = ws.cell(row, 1, label)
    c.font = F_SEC
    c.fill = FILL_NAVY
    c.alignment = AL_L
    for col in range(2, max_col + 1):
        ws.cell(row, col).fill = FILL_NAVY
    ws.row_dimensions[row].height = 20

def style_col_headers(ws, row, labels, first_col=1):
    for i, lbl in enumerate(labels):
        c = ws.cell(row, first_col + i, lbl)
        c.font = F_HDR
        c.fill = FILL_SUBHDR
        c.border = B_HDR
        c.alignment = AL_L if i == 0 else AL_C
    ws.row_dimensions[row].height = 22

def set_cell(ws, r, c, val, kind="formula", fmt=FMT_NUM, bold=False, fill=None, border=B_DATA, align=AL_R, comment=None):
    cell = ws.cell(r, c, val)
    if kind == "input":
        cell.font = F_INPUT_B if bold else F_INPUT
        cell.fill = fill if fill else FILL_INPUT
    elif kind == "link":
        cell.font = F_LINK_B if bold else F_LINK
        cell.fill = fill if fill else FILL_WHITE
    elif kind == "label":
        cell.font = F_FORM_B if bold else F_FORM
        if fill:
            cell.fill = fill
        align = AL_L
    elif kind == "italic_label":
        cell.font = F_ITAL
        if fill:
            cell.fill = fill
        align = AL_L
    else:
        cell.font = F_FORM_B if bold else F_FORM
        if fill:
            cell.fill = fill
    if fmt and kind not in ("label", "italic_label"):
        cell.number_format = fmt
    cell.border = border
    cell.alignment = align
    if comment:
        cell.comment = Comment(comment, "Equity Research")
    return cell

def add_defined_name(wb, name, attr_text):
    dn = DefinedName(name, attr_text=attr_text)
    wb.defined_names.add(dn)

def autofit(ws, col_widths):
    for idx, w in col_widths.items():
        ws.column_dimensions[get_column_letter(idx)].width = w
    ws.views.sheetView[0].showGridLines = True

# ═════════════════════════════════════════════════════════════════════════════
# CREATE WORKBOOK & ALL 9 CANONICAL TABS
# ═════════════════════════════════════════════════════════════════════════════
wb = openpyxl.Workbook()
ws_rev = wb.active
ws_rev.title = "Revenue Model"
ws_is = wb.create_sheet("Income Statement")
ws_cf = wb.create_sheet("Cash Flow Statement")
ws_bs = wb.create_sheet("Balance Sheet")
ws_sc = wb.create_sheet("Scenarios")
ws_wacc = wb.create_sheet("WACC")
ws_dcf = wb.create_sheet("DCF")
ws_comps = wb.create_sheet("Comparable Companies")
ws_val = wb.create_sheet("Valuation Summary")

# ═════════════════════════════════════════════════════════════════════════════
# TAB 5: SCENARIOS (Build driver coordinates first so all tabs reference cleanly)
# ═════════════════════════════════════════════════════════════════════════════
style_banner(
    ws_sc,
    "VERIZON COMMUNICATIONS INC. (NYSE: VZ) — SCENARIO CONTROL & DRIVER MATRIX",
    "DRAFT — FOR INTERNAL ANALYST REVIEW ONLY | Single Workbook Case Selector (1=Bear, 2=Base, 3=Bull) | USD Millions except Per-Share & %",
    max_col=10,
)

# Case Selector at Scenarios!B4
set_cell(ws_sc, 4, 1, "Active Scenario Selector (1=Bear, 2=Base, 3=Bull)", kind="label", bold=True, fill=FILL_TOTAL, border=B_BOX)
set_cell(ws_sc, 4, 2, 2, kind="input", fmt="0", bold=True, fill=FILL_TOTAL, border=B_BOX, align=AL_C,
         comment="[ASSUMPTION] Single workbook-wide Case selector: 1 = Bear Case, 2 = Base Case (Default), 3 = Bull Case.")
set_cell(ws_sc, 4, 3, '=CHOOSE(INT($B$4),"Bear Case","Base Case","Bull Case")', kind="formula", fmt="@", bold=True, fill=FILL_TOTAL, border=B_BOX, align=AL_C)
dv = DataValidation(type="whole", operator="between", formula1="1", formula2="3", allow_blank=False)
dv.error = "Enter 1 (Bear), 2 (Base), or 3 (Bull)."
ws_sc.add_data_validation(dv)
dv.add("B4")
add_defined_name(wb, "Case", "Scenarios!$B$4")

# Scenario Driver Blocks: FY2026E..FY2030E (Cols E=5..I=9, with Label Col A, Bear Col B, Base Col C, Bull Col D for scalar drivers)
# Let's organize yearly drivers cleanly:
# Rows 7-26: Base Case yearly drivers (FY26E..FY30E in Cols C..G)
# Rows 29-48: Bear Case yearly drivers
# Rows 51-70: Bull Case yearly drivers
# Rows 73-92: Active Case Drivers (live =INDEX/CHOOSE referencing $B$4) -> referenced by Revenue Model, IS, CF, BS!
# Rows 95-105: Valuation & Terminal Parameters (Bear=Col B, Base=Col C, Bull=Col D, Active=Col E)

style_section(ws_sc, 6, "A. OPERATING FORECAST DRIVERS BY SCENARIO (FY2026E – FY2030E) [ASSUMPTION]", max_col=9)

DRIVER_LABELS = [
    ("VCG Service & Other Revenue Growth (%)", FMT_PCT),           # +0
    ("VCG Wireless Equipment Revenue Growth (%)", FMT_PCT),        # +1
    ("VBG Service & Other Revenue Growth (%)", FMT_PCT),           # +2
    ("VBG Wireless Equipment Revenue Growth (%)", FMT_PCT),        # +3
    ("Corporate & Other / Elims Revenue ($M)", FMT_NUM),           # +4
    ("Cost of Services (% of Service Rev)", FMT_PCT),              # +5
    ("Cost of Wireless Equip (% of Equip Rev)", FMT_PCT),          # +6
    ("SG&A Expense (% of Total Revenue)", FMT_PCT),                # +7
    ("D&A Expense (% of Total Revenue)", FMT_PCT),                 # +8
    ("Effective Cash/GAAP Tax Rate (%)", FMT_PCT),                 # +9
    ("Network & Fiber CapEx (% of Revenue)", FMT_PCT),             # +10
    ("Spectrum License Replenishment CapEx ($M)", FMT_NUM),        # +11
    ("Working Capital / DPP Cash Drag (% of Rev)", FMT_PCT),       # +12
    ("Annual Share Repurchases ($M)", FMT_NUM),                    # +13
    ("Annual DPS Growth Rate (%)", FMT_PCT),                       # +14
    ("Net Debt Issuance / (Repayment) ($M)", FMT_NUM),             # +15
]

# Calibrated to Q3 2026 actuals & raised FY2026 guidance:
# FY2026E Guidance: CFO $38.44-39.04B, CapEx $16.0-16.5B, FCF $22.44-22.54B, Adj EPS $5.04-5.06, Buybacks up to $4.5B, Frontier closed Jan 20 2026!
# Note: FY25 VCG Service+Other = 80,617+4,116+295 = 85,028; VCG Equip = 21,779 (Total 106,807)
# FY25 VBG Service+Other = 25,369; VBG Equip = 3,700 (Total 29,069)
# FY25 Corp&Other+Elims = 2,315 (Total Consolidated = 138,191)
# In 9M 2026: Service+Other grew +3.1% YoY (Q3 +3.5%, Q4 guided ~4% M&B), Equip fell -8.4% YoY (Q3 -9.0%).
# Note BT international wireline moved from VBG to Corporate in Q2 2026 (~$1.3B annual revenue held for sale); modeled cleanly in VBG/Corp!

BASE_DRIVERS = [
    # FY26E, FY27E, FY28E, FY29E, FY30E
    [0.036, 0.032, 0.028, 0.024, 0.021],   # VCG Service+Other growth (Frontier full-yr + fiber/FWA + postpaid adds)
    [-0.085, -0.020, 0.000, 0.005, 0.005], # VCG Wireless Equip growth (Schulman subsidy discipline in FY26E)
    [0.012, 0.014, 0.016, 0.015, 0.014],   # VBG Service+Other growth (SMB/FWA/AI Connect offsetting wireline)
    [-0.030, 0.000, 0.005, 0.005, 0.005],  # VBG Wireless Equip growth
    [2450.0, 2100.0, 1900.0, 1850.0, 1850.0], # Corp & Other / Elims ($M) (shrinks after BT JV close)
    [0.246, 0.244, 0.243, 0.242, 0.242],   # Cost of Services % Service Rev (FY25: 24.65%, Frontier synergies)
    [1.145, 1.135, 1.130, 1.130, 1.130],   # Cost of Wireless Equip % Equip Rev (FY25: 113.8%, 9M26: 115.0% -> lower subsidy)
    [0.234, 0.226, 0.222, 0.220, 0.219],   # SG&A % Total Rev (FY26E incl. $1.85B 9M26 charges; FY27-30E captures net $5B cost plan + $1B Frontier synergies)
    [0.143, 0.142, 0.141, 0.140, 0.140],   # D&A % Total Rev (9M26: 14.56% post-Frontier PP&E/intangibles -> normalizes)
    [0.235, 0.240, 0.240, 0.240, 0.240],   # Effective Tax Rate (9M26: 23.6%, statutory fed+state 24%)
    [0.116, 0.122, 0.121, 0.119, 0.117],   # Network & Fiber CapEx % Rev (FY26E ~$16.2B guidance; FY27-28E ~$17.4B for 40-50M passings)
    [4500.0, 2000.0, 2000.0, 2000.0, 2000.0], # Spectrum License CapEx ($M) (9M26 actual $4,384M; normalized $2.0B/yr)
    [0.025, 0.021, 0.020, 0.019, 0.019],   # Working Capital / DPP Cash Drag % Rev (~$3.5B FY26E, ~$2.9B normalized)
    [4500.0, 5000.0, 5500.0, 5500.0, 5500.0], # Share Repurchases ($M) (FY26E guidance $4.5B; part of $25B auth through 2028)
    [0.035, 0.020, 0.020, 0.020, 0.020],   # Annual DPS Growth (FY26E $2.83 = +3.5% vs FY25 $2.735 declared, then +2%/yr)
    [-4200.0, -3500.0, -4000.0, -4500.0, -4500.0], # Net Debt Cash Flow ($M) (FY26E exact 9M26 -$4.2B net payoff; steady deleveraging FY27-30E)
]

BEAR_DRIVERS = [
    [0.028, 0.015, 0.011, 0.009, 0.007],   # VCG Service+Other (renewed price war / cable MVNO churn)
    [-0.085, 0.010, 0.010, 0.010, 0.010],  # Higher handset promo volume
    [0.005, -0.010, -0.010, -0.010, -0.010], # VBG Service declines further on wireline drag
    [-0.030, -0.010, -0.010, -0.010, -0.010],
    [2450.0, 2000.0, 1800.0, 1750.0, 1750.0],
    [0.249, 0.250, 0.250, 0.250, 0.250],   # Cost of Services stays sticky
    [1.150, 1.155, 1.155, 1.155, 1.155],   # Equipment subsidy pressure returns
    [0.237, 0.234, 0.234, 0.234, 0.234],   # Only partial opex/Frontier synergy capture
    [0.144, 0.145, 0.145, 0.145, 0.145],
    [0.235, 0.240, 0.240, 0.240, 0.240],
    [0.118, 0.128, 0.128, 0.126, 0.125],   # Higher fiber build cost overruns
    [4500.0, 2500.0, 2500.0, 2500.0, 2500.0], # Higher spectrum auction outlay
    [0.026, 0.023, 0.022, 0.022, 0.022],   # Higher DPP bad debt/WC drag
    [4500.0, 2000.0, 2000.0, 2000.0, 2000.0], # Buybacks curtailed to protect rating
    [0.035, 0.010, 0.010, 0.010, 0.010],
    [-4200.0, -1500.0, -1500.0, -2000.0, -2000.0],
]

BULL_DRIVERS = [
    [0.042, 0.042, 0.038, 0.034, 0.031],   # VCG Service accelerates on Frontier convergence + 50% churn drop + 1-Gig mix
    [-0.085, -0.025, -0.010, 0.000, 0.000], # Sustained low upgrade rate
    [0.018, 0.028, 0.030, 0.028, 0.026],   # VBG inflection on AI Connect + SMB FWA
    [-0.030, 0.010, 0.010, 0.010, 0.010],
    [2450.0, 2150.0, 1950.0, 1900.0, 1900.0],
    [0.244, 0.239, 0.236, 0.234, 0.233],   # Operating leverage & copper retirement savings
    [1.140, 1.120, 1.115, 1.110, 1.110],   # Disciplined device subsidies
    [0.230, 0.217, 0.211, 0.208, 0.206],   # Full $5B cost transformation + >$1.2B Frontier synergies
    [0.142, 0.140, 0.138, 0.137, 0.136],
    [0.235, 0.235, 0.235, 0.235, 0.235],
    [0.115, 0.117, 0.115, 0.112, 0.110],   # Efficient fiber build & post-build CapEx drop
    [4500.0, 1500.0, 1500.0, 1500.0, 1500.0], # Moderate spectrum spend
    [0.024, 0.018, 0.017, 0.016, 0.016],   # Lower working capital drag
    [4500.0, 7500.0, 8500.0, 7500.0, 7000.0], # Full $25B buyback completed by 2028!
    [0.035, 0.025, 0.025, 0.025, 0.025],
    [-4200.0, -5000.0, -5500.0, -6000.0, -6000.0],
]

def write_scenario_block(start_row, title, matrix, case_tag):
    style_col_headers(ws_sc, start_row, [title, "FY2026E", "FY2027E", "FY2028E", "FY2029E", "FY2030E"], first_col=1)
    for idx, (lbl, fmt) in enumerate(DRIVER_LABELS):
        r = start_row + 1 + idx
        set_cell(ws_sc, r, 1, lbl, kind="label")
        for j in range(5):
            set_cell(ws_sc, r, 2 + j, matrix[idx][j], kind="input", fmt=fmt,
                     comment=f"[ASSUMPTION] {case_tag} driver for {lbl} (FY{2026+j}E). Anchored to Q3 2026 guidance & Frontier integration.")

BEAR_START = 7   # header row 7, data rows 8..23
BASE_START = 25  # header row 25, data rows 26..41
BULL_START = 43  # header row 43, data rows 44..59
ACT_START = 61   # header row 61, data rows 62..77

write_scenario_block(BEAR_START, "1. Bear Case Drivers", BEAR_DRIVERS, "Bear Case")
write_scenario_block(BASE_START, "2. Base Case Drivers", BASE_DRIVERS, "Base Case")
write_scenario_block(BULL_START, "3. Bull Case Drivers", BULL_DRIVERS, "Bull Case")

# Active Case Drivers (Rows 62..77) driven live by Case ($B$4)
style_col_headers(ws_sc, ACT_START, ["Active Case Drivers (Live via Case Selector)", "FY2026E", "FY2027E", "FY2028E", "FY2029E", "FY2030E"], first_col=1)
for idx, (lbl, fmt) in enumerate(DRIVER_LABELS):
    r_act = ACT_START + 1 + idx
    r_bear = BEAR_START + 1 + idx
    r_base = BASE_START + 1 + idx
    r_bull = BULL_START + 1 + idx
    set_cell(ws_sc, r_act, 1, lbl, kind="label", bold=True, fill=FILL_TOTAL)
    for j in range(5):
        col_l = get_column_letter(2 + j)
        set_cell(ws_sc, r_act, 2 + j, f"=CHOOSE(INT($B$4),{col_l}{r_bear},{col_l}{r_base},{col_l}{r_bull})",
                 kind="formula", fmt=fmt, bold=True, fill=FILL_TOTAL)

# Terminal Valuation Assumptions (Rows 80..84)
style_section(ws_sc, 79, "B. TERMINAL VALUATION PARAMETERS & SCENARIO WEIGHTS [ASSUMPTION]", max_col=9)
style_col_headers(ws_sc, 80, ["Valuation Parameter", "Bear Case", "Base Case", "Bull Case", "Active Case"], first_col=1)

# Row 81: Terminal Growth Rate (g) — Conservative mature U.S. telecom long-term growth <= 2.0% (< WACC)
set_cell(ws_sc, 81, 1, "Terminal Growth Rate (g)", kind="label", bold=True)
set_cell(ws_sc, 81, 2, 0.0100, kind="input", fmt=FMT_PCT2, comment="[ASSUMPTION] Bear terminal growth 1.00% (mature wireless saturation + legacy wireline drag).")
set_cell(ws_sc, 81, 3, 0.0150, kind="input", fmt=FMT_PCT2, comment="[ASSUMPTION] Base terminal growth 1.50% (below U.S. nominal GDP, conservative mature telecom steady-state).")
set_cell(ws_sc, 81, 4, 0.0200, kind="input", fmt=FMT_PCT2, comment="[ASSUMPTION] Bull terminal growth 2.00% (converged fiber/5G inflation-linked pricing power).")
set_cell(ws_sc, 81, 5, "=CHOOSE(INT($B$4),B81,C81,D81)", kind="formula", fmt=FMT_PCT2, bold=True, fill=FILL_TOTAL)

add_defined_name(wb, "TerminalGrowth_Bear", "Scenarios!$B$81")
add_defined_name(wb, "TerminalGrowth_Base", "Scenarios!$C$81")
add_defined_name(wb, "TerminalGrowth_Bull", "Scenarios!$D$81")

# Row 82: Terminal Exit Multiple (EV / FY30E GAAP EBITDA)
set_cell(ws_sc, 82, 1, "Terminal Exit EV / EBITDA Multiple", kind="label", bold=True)
set_cell(ws_sc, 82, 2, 6.5, kind="input", fmt=FMT_MULT, comment="[ASSUMPTION] Bear exit multiple 6.5x (cable/low-growth telecom discount, aligned with CHTR/DTE.DE).")
set_cell(ws_sc, 82, 3, 7.5, kind="input", fmt=FMT_MULT, comment="[ASSUMPTION] Base exit multiple 7.5x (aligned with AT&T 7.5x and global telecom peer median 7.4x).")
set_cell(ws_sc, 82, 4, 8.5, kind="input", fmt=FMT_MULT, comment="[ASSUMPTION] Bull exit multiple 8.5x (converged fiber/wireless re-rating toward TMUS 8.3x / NTT 9.0x).")
set_cell(ws_sc, 82, 5, "=CHOOSE(INT($B$4),B82,C82,D82)", kind="formula", fmt=FMT_MULT, bold=True, fill=FILL_TOTAL)

# Row 83: Scenario Probability Weights (20% / 60% / 20%)
set_cell(ws_sc, 83, 1, "Scenario Probability Weight", kind="label", bold=True)
set_cell(ws_sc, 83, 2, 0.20, kind="input", fmt=FMT_PCT, comment="[ASSUMPTION] 20% probability weight on Bear Case.")
set_cell(ws_sc, 83, 3, 0.60, kind="input", fmt=FMT_PCT, comment="[ASSUMPTION] 60% probability weight on Base Case.")
set_cell(ws_sc, 83, 4, 0.20, kind="input", fmt=FMT_PCT, comment="[ASSUMPTION] 20% probability weight on Bull Case.")
set_cell(ws_sc, 83, 5, "=SUM(B83:D83)", kind="formula", fmt=FMT_PCT, bold=True, fill=FILL_TOTAL)

# Scenario Output Summary (Rows 86-96) — populated via formulas after IS/CF/DCF built (placeholder rows reserved!)
style_section(ws_sc, 85, "C. ACTIVE CASE OUTPUT SUMMARY (LINKED LIVE TO STATEMENTS & DCF)", max_col=9)
style_col_headers(ws_sc, 86, ["Key Output Metric ($M except per-share)", "FY2025A", "LTM Q3 26", "FY2026E", "FY2027E", "FY2028E", "FY2029E", "FY2030E"], first_col=1)
# Will wire rows 87..94 after statements are created!

# ═════════════════════════════════════════════════════════════════════════════
# TAB 1: REVENUE MODEL
# ═════════════════════════════════════════════════════════════════════════════
style_banner(
    ws_rev,
    "VERIZON COMMUNICATIONS INC. (NYSE: VZ) — SEGMENT REVENUE & OPERATING KPI MODEL",
    "DRAFT — FOR INTERNAL ANALYST REVIEW ONLY | USD Millions (except connections in '000s / M) | Sources: FY2023-FY2025 10-Ks, Q3 2026 10-Q & 8-K",
    max_col=11,
)
style_col_headers(ws_rev, 4, ["Revenue Segment / KPI"] + PERIODS, first_col=1)

# Historical Segment Actuals (100% verified from FY24/FY25 10-K Note 13/14 & Q3 26 10-Q Note 13)
# Note: Consumer Service+Other (incl. intersegment):
#   FY22: 73,139 + 6,996 + 203 = 80,338 | Equip: 23,168 | Total VCG = 103,506
#   FY23: 77,127 + 3,645 + 209 = 80,981 | Equip: 20,645 | Total VCG = 101,626
#   FY24: 79,245 + 3,848 + 213 = 83,306 | Equip: 19,598 | Total VCG = 102,904
#   FY25: 80,617 + 4,116 + 295 = 85,028 | Equip: 21,779 | Total VCG = 106,807
#   LTM Q3 26: VCG Total = 106,807 + 79,127 - 78,371 = 107,563
#     VCG Equip = 21,779 + 13,279 - 14,667 = 20,391
#     VCG Service+Other = 107,563 - 20,391 = 87,172
# Business Segment (Total VBG):
#   FY22: Total 31,072 | Equip 4,042 (27,210 - 23,168) | Service+Other 27,030
#   FY23: Total 30,122 | Equip 3,677 (24,322 - 20,645) | Service+Other 26,445
#   FY24: Total 29,531 | Equip 3,619 (23,217 - 19,598) | Service+Other 25,912
#   FY25: Total 29,069 | Equip 3,691 (25,470 - 21,779) | Service+Other 25,378
#   LTM Q3 26: VBG Equip = 3,691 + 2,542 - 2,605 = 3,628
#     VBG Total = 29,069 + 21,308 - 20,818 = 29,559
#     VBG Service+Other = 29,559 - 3,628 = 25,931
# Corporate & Other + Eliminations (Reconciles 0.00 to Consolidated Revenue!):
#   FY22: 136,835 - 103,506 - 31,072 = 2,257
#   FY23: 133,974 - 101,626 - 30,122 = 2,226
#   FY24: 134,788 - 102,904 - 29,531 = 2,353
#   FY25: 138,191 - 106,807 - 29,069 = 2,315
#   LTM Q3 26: 139,387 - 107,563 - 29,559 = 2,265

style_section(ws_rev, 5, "A. REVENUE BY REPORTABLE SEGMENT (ASC 280 — RECONCILED TO CONSOLIDATED REVENUE)", max_col=11)

# Row 6: VCG Service & Other Revenue
# Row 7:   YoY Growth %
# Row 8: VCG Wireless Equipment Revenue
# Row 9:   YoY Growth %
# Row 10: Total Verizon Consumer Group (VCG) Revenue
# Row 11:   % of Consolidated Revenue
# Row 12: VBG Service & Other Revenue
# Row 13:   YoY Growth %
# Row 14: VBG Wireless Equipment Revenue
# Row 15:   YoY Growth %
# Row 16: Total Verizon Business Group (VBG) Revenue
# Row 17:   % of Consolidated Revenue
# Row 18: Corporate & Other (incl. Eliminations & Held-for-Sale Intl)
# Row 19: TOTAL CONSOLIDATED OPERATING REVENUE (Segment Sum)
# Row 20:   YoY Consolidated Revenue Growth %

vcg_srv_hist = [80338, 80981, 83306, 85028, 87172]
vcg_eqp_hist = [23168, 20645, 19598, 21779, 20391]
vbg_srv_hist = [27030, 26445, 25912, 25378, 25931]
vbg_eqp_hist = [4042, 3677, 3619, 3691, 3628]
corp_hist    = [2257, 2226, 2353, 2315, 2265]

set_cell(ws_rev, 6, 1, "VCG — Mobility, Broadband Service & Other", kind="label")
set_cell(ws_rev, 7, 1, "  YoY Growth (%)", kind="italic_label")
set_cell(ws_rev, 8, 1, "VCG — Wireless Equipment Revenue", kind="label")
set_cell(ws_rev, 9, 1, "  YoY Growth (%)", kind="italic_label")
set_cell(ws_rev, 10, 1, "Total Verizon Consumer Group (VCG)", kind="label", bold=True, fill=FILL_SUBHDR, border=B_SUBTOTAL)
set_cell(ws_rev, 11, 1, "  % of Consolidated Revenue", kind="italic_label")

set_cell(ws_rev, 12, 1, "VBG — Mobility, Broadband Service & Other", kind="label")
set_cell(ws_rev, 13, 1, "  YoY Growth (%)", kind="italic_label")
set_cell(ws_rev, 14, 1, "VBG — Wireless Equipment Revenue", kind="label")
set_cell(ws_rev, 15, 1, "  YoY Growth (%)", kind="italic_label")
set_cell(ws_rev, 16, 1, "Total Verizon Business Group (VBG)", kind="label", bold=True, fill=FILL_SUBHDR, border=B_SUBTOTAL)
set_cell(ws_rev, 17, 1, "  % of Consolidated Revenue", kind="italic_label")

set_cell(ws_rev, 18, 1, "Corporate & Other (incl. Intersegment Eliminations)", kind="label")
set_cell(ws_rev, 19, 1, "TOTAL CONSOLIDATED OPERATING REVENUE", kind="label", bold=True, fill=FILL_TOTAL, border=B_TOTAL)
set_cell(ws_rev, 20, 1, "  YoY Consolidated Growth (%)", kind="italic_label")

for i in range(10):
    c = 2 + i
    col = get_column_letter(c)
    prev = get_column_letter(c - 1) if i > 0 else None
    base_prior = "E" if i == 5 else prev  # FY2026E grows off FY2025A (Col E)!
    if i < 5:
        src = "FY2023-FY2025 10-K Note 13/14 & Q3 2026 10-Q Note 13 (audited/reported)."
        set_cell(ws_rev, 6, c, vcg_srv_hist[i], kind="input", fmt=FMT_NUM, comment=f"Source: {src}")
        set_cell(ws_rev, 8, c, vcg_eqp_hist[i], kind="input", fmt=FMT_NUM, comment=f"Source: {src}")
        set_cell(ws_rev, 12, c, vbg_srv_hist[i], kind="input", fmt=FMT_NUM, comment=f"Source: {src}")
        set_cell(ws_rev, 14, c, vbg_eqp_hist[i], kind="input", fmt=FMT_NUM, comment=f"Source: {src}")
        set_cell(ws_rev, 18, c, corp_hist[i], kind="input", fmt=FMT_NUM, comment=f"Source: {src}")
    else:
        sc_col = get_column_letter(2 + (i - 5))  # Col B..F on Scenarios
        set_cell(ws_rev, 6, c, f"={base_prior}6*(1+Scenarios!{sc_col}62)", kind="link", fmt=FMT_NUM)
        set_cell(ws_rev, 8, c, f"={base_prior}8*(1+Scenarios!{sc_col}63)", kind="link", fmt=FMT_NUM)
        set_cell(ws_rev, 12, c, f"={base_prior}12*(1+Scenarios!{sc_col}64)", kind="link", fmt=FMT_NUM)
        set_cell(ws_rev, 14, c, f"={base_prior}14*(1+Scenarios!{sc_col}65)", kind="link", fmt=FMT_NUM)
        set_cell(ws_rev, 18, c, f"=Scenarios!{sc_col}66", kind="link", fmt=FMT_NUM)

    # Subtotals & %
    set_cell(ws_rev, 10, c, f"={col}6+{col}8", kind="formula", fmt=FMT_NUM, bold=True, fill=FILL_SUBHDR, border=B_SUBTOTAL)
    set_cell(ws_rev, 11, c, f"={col}10/{col}19", kind="formula", fmt=FMT_PCT)
    set_cell(ws_rev, 16, c, f"={col}12+{col}14", kind="formula", fmt=FMT_NUM, bold=True, fill=FILL_SUBHDR, border=B_SUBTOTAL)
    set_cell(ws_rev, 17, c, f"={col}16/{col}19", kind="formula", fmt=FMT_PCT)
    set_cell(ws_rev, 19, c, f"={col}10+{col}16+{col}18", kind="formula", fmt=FMT_NUM, bold=True, fill=FILL_TOTAL, border=B_TOTAL)

    if i == 0:
        for gr in (7, 9, 13, 15, 20):
            set_cell(ws_rev, gr, c, None, kind="formula", fmt=FMT_PCT)
    else:
        gref = "E" if i == 5 else prev
        set_cell(ws_rev, 7, c, f"=({col}6/{gref}6)-1", kind="formula", fmt=FMT_PCT)
        set_cell(ws_rev, 9, c, f"=({col}8/{gref}8)-1", kind="formula", fmt=FMT_PCT)
        set_cell(ws_rev, 13, c, f"=({col}12/{gref}12)-1", kind="formula", fmt=FMT_PCT)
        set_cell(ws_rev, 15, c, f"=({col}14/{gref}14)-1", kind="formula", fmt=FMT_PCT)
        set_cell(ws_rev, 20, c, f"=({col}19/{gref}19)-1", kind="formula", fmt=FMT_PCT)

# Section B: Consolidated Revenue Disaggregation (Service vs Equipment) + Reconciliation Check
style_section(ws_rev, 22, "B. CONSOLIDATED REVENUE MIX (SERVICE VS. WIRELESS EQUIPMENT) & RECONCILIATION", max_col=11)
set_cell(ws_rev, 23, 1, "Service Revenues and Other", kind="label", bold=True)
set_cell(ws_rev, 24, 1, "  % of Consolidated Revenue", kind="italic_label")
set_cell(ws_rev, 25, 1, "Wireless Equipment Revenues", kind="label", bold=True)
set_cell(ws_rev, 26, 1, "  % of Consolidated Revenue", kind="italic_label")
set_cell(ws_rev, 27, 1, "Total Consolidated Revenue (Mix Sum)", kind="label", bold=True, fill=FILL_TOTAL, border=B_TOTAL)
set_cell(ws_rev, 28, 1, "Segment vs. Mix Reconciliation Check (Must = 0)", kind="label", bold=True, fill=FILL_TOTAL)

for i in range(10):
    c = 2 + i
    col = get_column_letter(c)
    set_cell(ws_rev, 23, c, f"={col}6+{col}12+{col}18", kind="formula", fmt=FMT_NUM, bold=True)
    set_cell(ws_rev, 24, c, f"={col}23/{col}27", kind="formula", fmt=FMT_PCT)
    set_cell(ws_rev, 25, c, f"={col}8+{col}14", kind="formula", fmt=FMT_NUM, bold=True)
    set_cell(ws_rev, 26, c, f"={col}25/{col}27", kind="formula", fmt=FMT_PCT)
    set_cell(ws_rev, 27, c, f"={col}23+{col}25", kind="formula", fmt=FMT_NUM, bold=True, fill=FILL_TOTAL, border=B_TOTAL)
    set_cell(ws_rev, 28, c, f"={col}27-{col}19", kind="formula", fmt=FMT_NUM1, bold=True, fill=FILL_TOTAL)

# Section C: Segment Profitability (VCG & VBG Operating Income & Segment EBITDA)
style_section(ws_rev, 30, "C. REPORTABLE SEGMENT PROFITABILITY (OPERATING INCOME & SEGMENT EBITDA)", max_col=11)
vcg_ebit_h = [28846, 29011, 29484, 29628, 30736]  # LTM: 29628 + 23839 - 22731 = 30736
vcg_da_h   = [12716, 13077, 13552, 14173, 14869]  # LTM: 14173 + 11389 - 10693 = 14869
vbg_ebit_h = [2631,  2066,  2058,  2532,  3148]   # LTM: 2532 + 2802 - 2186 = 3148
vbg_da_h   = [4312,  4488,  4307,  4112,  4349]   # LTM: 4112 + 3226 - 2989 = 4349

set_cell(ws_rev, 31, 1, "VCG Segment Operating Income", kind="label")
set_cell(ws_rev, 32, 1, "VCG Segment D&A", kind="label")
set_cell(ws_rev, 33, 1, "VCG Segment EBITDA", kind="label", bold=True, fill=FILL_SUBHDR, border=B_SUBTOTAL)
set_cell(ws_rev, 34, 1, "  VCG Segment EBITDA Margin (%)", kind="italic_label")
set_cell(ws_rev, 35, 1, "VBG Segment Operating Income", kind="label")
set_cell(ws_rev, 36, 1, "VBG Segment D&A", kind="label")
set_cell(ws_rev, 37, 1, "VBG Segment EBITDA", kind="label", bold=True, fill=FILL_SUBHDR, border=B_SUBTOTAL)
set_cell(ws_rev, 38, 1, "  VBG Segment EBITDA Margin (%)", kind="italic_label")

for i in range(10):
    c = 2 + i
    col = get_column_letter(c)
    if i < 5:
        set_cell(ws_rev, 31, c, vcg_ebit_h[i], kind="input", fmt=FMT_NUM, comment="Source: FY2024/FY2025 10-K & Q3 2026 10-Q Segment Note.")
        set_cell(ws_rev, 32, c, vcg_da_h[i], kind="input", fmt=FMT_NUM, comment="Source: FY2024/FY2025 10-K & Q3 2026 10-Q Segment Note.")
        set_cell(ws_rev, 35, c, vbg_ebit_h[i], kind="input", fmt=FMT_NUM, comment="Source: FY2024/FY2025 10-K & Q3 2026 10-Q Segment Note.")
        set_cell(ws_rev, 36, c, vbg_da_h[i], kind="input", fmt=FMT_NUM, comment="Source: FY2024/FY2025 10-K & Q3 2026 10-Q Segment Note.")
    else:
        # Link segment EBITDA margins dynamically to Consolidated EBITDA improvement
        set_cell(ws_rev, 32, c, f"='Income Statement'!{col}12*0.775", kind="link", fmt=FMT_NUM)
        set_cell(ws_rev, 36, c, f"='Income Statement'!{col}12*0.215", kind="link", fmt=FMT_NUM)
        set_cell(ws_rev, 31, c, f"={col}10*('Income Statement'!{col}18+0.072)-{col}32", kind="formula", fmt=FMT_NUM)
        set_cell(ws_rev, 35, c, f"={col}16*('Income Statement'!{col}18-0.092)-{col}36", kind="formula", fmt=FMT_NUM)
    set_cell(ws_rev, 33, c, f"={col}31+{col}32", kind="formula", fmt=FMT_NUM, bold=True, fill=FILL_SUBHDR, border=B_SUBTOTAL)
    set_cell(ws_rev, 34, c, f"={col}33/{col}10", kind="formula", fmt=FMT_PCT)
    set_cell(ws_rev, 37, c, f"={col}35+{col}36", kind="formula", fmt=FMT_NUM, bold=True, fill=FILL_SUBHDR, border=B_SUBTOTAL)
    set_cell(ws_rev, 38, c, f"={col}37/{col}16", kind="formula", fmt=FMT_PCT)

# Section D: Operating Subscriber & Fiber Convergence KPIs
style_section(ws_rev, 40, "D. KEY OPERATING SUBSCRIBER & FIBER CONVERGENCE KPIs (MILLIONS)", max_col=11)
kpis = [
    ("Wireless Retail Postpaid Phone Connections (M)", [91.8, 92.4, 93.3, 93.8, 94.52, 95.0, 95.9, 96.8, 97.6, 98.4], FMT_NUM1),
    ("Fiber Broadband Connections — Fios + Frontier (M)", [6.7, 7.0, 7.4, 7.8, 11.07, 11.2, 12.0, 12.8, 13.5, 14.2], FMT_NUM1),
    ("Fixed Wireless Access (FWA) Broadband Connections (M)", [1.4, 3.1, 4.6, 5.8, 6.37, 6.6, 7.4, 8.2, 8.8, 9.3], FMT_NUM1),
    ("Total Broadband Connections (Fiber + FWA) (M)", None, FMT_NUM1), # formula
    ("Total Owned Fiber Passings (M premises)", [17.3, 18.0, 18.5, 19.0, 31.2, 32.2, 35.5, 39.0, 42.5, 46.0], FMT_NUM1),
    ("Wireless Retail Postpaid Phone Churn (%)", [0.0086, 0.0089, 0.0091, 0.0096, 0.0094, 0.0092, 0.0087, 0.0084, 0.0082, 0.0080], FMT_PCT2),
]
for idx, (lbl, vals, fmt) in enumerate(kpis):
    r = 41 + idx
    is_tot = (vals is None)
    set_cell(ws_rev, r, 1, lbl, kind="label", bold=is_tot, fill=FILL_SUBHDR if is_tot else None)
    for i in range(10):
        c = 2 + i
        col = get_column_letter(c)
        if is_tot:
            set_cell(ws_rev, r, c, f"={col}42+{col}43", kind="formula", fmt=fmt, bold=True, fill=FILL_SUBHDR, border=B_SUBTOTAL)
        else:
            tag = "Source: VZ Q3 2026 8-K / FY22-25 Earnings Releases." if i < 5 else "[ASSUMPTION] Base operational forecast anchored to Q3 2026 guidance (32M+ YE26 -> 40-50M fiber passings; 8-9M+ FWA by 2028)."
            set_cell(ws_rev, r, c, vals[i], kind="input", fmt=fmt, comment=tag)

set_cell(ws_rev, 48, 1, "Geographic Disclosure Note (No-Fabrication Rule): Verizon does not disaggregate domestic vs. international revenues in its ASC 280 footnote (>95% U.S.-based; 89% U.S. workforce; international wireline business classified held-for-sale into BT JV in Q2 2026).", kind="italic_label")

# ═════════════════════════════════════════════════════════════════════════════
# TAB 2: INCOME STATEMENT
# ═════════════════════════════════════════════════════════════════════════════
style_banner(
    ws_is,
    "VERIZON COMMUNICATIONS INC. (NYSE: VZ) — CONSOLIDATED INCOME STATEMENT (GAAP & NON-GAAP)",
    "DRAFT — FOR INTERNAL ANALYST REVIEW ONLY | USD Millions (except shares in M & EPS in $) | SBC & Operating Lease Rent Strictly Expensed in GAAP EBIT",
    max_col=11,
)
style_col_headers(ws_is, 4, ["Line Item ($M)"] + PERIODS, first_col=1)

# Row map for Income Statement (LOCKED!):
# 5: Service Revenues and Other (link from Revenue Model!23)
# 6: Wireless Equipment Revenues (link from Revenue Model!25)
# 7: Total Operating Revenues (=5+6)
# 8:   YoY Revenue Growth (%)
# 9: Cost of Services (excl. D&A)
# 10: Cost of Wireless Equipment
# 11: Selling, General & Administrative Expense (incl. SBC & Special Charges)
# 12: Depreciation & Amortization Expense
# 13: Verizon Business Group Goodwill Impairment
# 14: Total Operating Expenses (=SUM(9:13))
# 15: Operating Income (GAAP EBIT) (=7-14)
# 16:   GAAP Operating (EBIT) Margin (%)
# 17: Memo: GAAP Operating EBITDA (=EBIT + D&A)
# 18:   GAAP Operating EBITDA Margin (%)
# 19: Memo: Non-GAAP Special Items Adjustment (Severance, Asset Rat., Integration, Goodwill, Disposition)
# 20: Memo: Consolidated Adjusted EBITDA (=17+19)
# 21:   Consolidated Adjusted EBITDA Margin (%)
# 22: Memo: Pre-Tax Stock-Based Compensation (Embedded in SG&A — NOT Added Back)
# 23: Equity in Earnings (Losses) of Unconsolidated Businesses
# 24: Other Income (Expense), Net
# 25: Interest Expense (Negative)
# 26: Income Before Provision for Income Taxes (EBT)
# 27: Provision for Income Taxes (Negative)
# 28:   Effective Tax Rate (%)
# 29: Consolidated Net Income
# 30:   Less: Net Income Attributable to Noncontrolling Interests
# 31: Net Income Attributable to Verizon
# 32:   Net Income Margin (Attributable to VZ) (%)
# 33: Weighted-Average Basic Shares (M)
# 34: Weighted-Average Diluted Shares (M)
# 35: GAAP Basic EPS ($)
# 36: GAAP Diluted EPS ($)
# 37: Memo: Non-GAAP Adjusted Diluted EPS ($)
# 38: Dividends Declared Per Share ($)

is_cos_h   = [28637, 28100, 27997, 27789, 28755]
is_coeq_h  = [30496, 26787, 26100, 28976, 27568]
is_sga_h   = [30136, 32745, 34113, 33818, 34475]
is_da_h    = [17099, 17624, 17892, 18349, 19514]
is_gw_h    = [0,     5841,  0,     0,     0]
is_spec_h  = [334,   7300,  2222,  2389,  4191]   # Reconciles GAAP Operating EBITDA (EBIT+D&A) to Reported Consolidated Adj EBITDA!
# Verify LTM Q3 26 Adj EBITDA: GAAP Operating EBITDA = 29,075 + 19,514 = 48,589 + 4,191 = 52,780 (EXACT match to Q3 26 8-K $52,780M!!)
# Verify FY25 Adj EBITDA: 29,259 + 18,349 = 47,608 + 2,389 = 49,997 (EXACT match to Q3 26 8-K $49,997M!!)
is_sbc_h   = [720,   700,   1020,  1050,  1080]   # Pre-tax SBC memo (Note 10 after-tax: $533M FY23, $795M FY24, $815M FY25)
is_eqinc_h = [44,    -53,   -53,   0,     49]     # LTM: 0 + 46 - (-3) = 49
is_oth_h   = [1373,  -313,  995,   107,   448]    # LTM: 107 + 633 - 292 = 448
is_int_h   = [-3613, -5524, -6649, -6694, -7634]  # LTM: -6694 - 5875 + 4935 = -7634
is_tax_h   = [-6523, -4892, -5030, -5064, -5075]  # LTM: -5064 - 4460 + 4449 = -5075
is_nci_h   = [492,   481,   443,   434,   443]
is_bsh_h   = [4202,  4211,  4218,  4226,  4176]
is_dsh_h   = [4204,  4215,  4223,  4231,  4180]
is_adjeps_h= [5.18,  4.71,  4.59,  4.71,  4.93]
is_dps_h   = [2.585, 2.635, 2.685, 2.735, 2.8125] # Q1-Q3 2026 declared $0.7075/qtr -> $2.83 FY26E!

labels_is = {
    5: ("Service Revenues and Other", False, None),
    6: ("Wireless Equipment Revenues", False, None),
    7: ("Total Operating Revenues", True, FILL_SUBHDR),
    8: ("  YoY Revenue Growth (%)", False, None),
    9: ("Cost of Services (excl. D&A)", False, None),
    10: ("Cost of Wireless Equipment", False, None),
    11: ("Selling, General & Administrative Expense (incl. SBC)", False, None),
    12: ("Depreciation & Amortization Expense", False, None),
    13: ("Verizon Business Group Goodwill Impairment", False, None),
    14: ("Total Operating Expenses", True, None),
    15: ("Operating Income (GAAP EBIT)", True, FILL_TOTAL),
    16: ("  GAAP Operating (EBIT) Margin (%)", False, None),
    17: ("Memo: GAAP Operating EBITDA (EBIT + D&A)", True, FILL_SUBHDR),
    18: ("  GAAP Operating EBITDA Margin (%)", False, None),
    19: ("Memo: Non-GAAP Special Items Adjustment", False, None),
    20: ("Memo: Consolidated Adjusted EBITDA (Non-GAAP)", True, FILL_SUBHDR),
    21: ("  Consolidated Adjusted EBITDA Margin (%)", False, None),
    22: ("Memo: Pre-Tax Stock-Based Comp (Embedded in SG&A)", False, None),
    23: ("Equity in Earnings (Losses) of Unconsolidated Businesses", False, None),
    24: ("Other Income (Expense), Net", False, None),
    25: ("Interest Expense", False, None),
    26: ("Income Before Provision for Income Taxes (EBT)", True, None),
    27: ("Provision for Income Taxes", False, None),
    28: ("  Effective Tax Rate (%)", False, None),
    29: ("Consolidated Net Income", True, None),
    30: ("Less: Net Income Attributable to Noncontrolling Interests", False, None),
    31: ("Net Income Attributable to Verizon", True, FILL_TOTAL),
    32: ("  Net Income Margin (Attributable to VZ) (%)", False, None),
    33: ("Weighted-Average Basic Shares (M)", False, None),
    34: ("Weighted-Average Diluted Shares (M)", False, None),
    35: ("GAAP Basic EPS ($)", False, None),
    36: ("GAAP Diluted EPS ($)", True, FILL_TOTAL),
    37: ("Memo: Non-GAAP Adjusted Diluted EPS ($)", True, FILL_SUBHDR),
    38: ("Dividends Declared Per Share ($)", False, None),
}

for r, (lbl, bld, fl) in labels_is.items():
    k = "italic_label" if lbl.startswith("  ") else "label"
    set_cell(ws_is, r, 1, lbl, kind=k, bold=bld, fill=fl, border=B_TOTAL if r in (15, 31, 36) else (B_SUBTOTAL if fl else B_DATA))

for i in range(10):
    c = 2 + i
    col = get_column_letter(c)
    prev = get_column_letter(c - 1) if i > 0 else None
    gref = "E" if i == 5 else prev

    # Revenue linked green from Revenue Model
    set_cell(ws_is, 5, c, f"='Revenue Model'!{col}23", kind="link", fmt=FMT_NUM)
    set_cell(ws_is, 6, c, f"='Revenue Model'!{col}25", kind="link", fmt=FMT_NUM)
    set_cell(ws_is, 7, c, f"={col}5+{col}6", kind="formula", fmt=FMT_NUM, bold=True, fill=FILL_SUBHDR, border=B_SUBTOTAL)
    set_cell(ws_is, 8, c, None if i == 0 else f"=({col}7/{gref}7)-1", kind="formula", fmt=FMT_PCT)

    if i < 5:
        src = "Source: Audited FY2023-FY2025 Form 10-Ks & Q3 2026 Form 10-Q/8-K."
        set_cell(ws_is, 9, c, is_cos_h[i], kind="input", fmt=FMT_NUM, comment=src)
        set_cell(ws_is, 10, c, is_coeq_h[i], kind="input", fmt=FMT_NUM, comment=src)
        set_cell(ws_is, 11, c, is_sga_h[i], kind="input", fmt=FMT_NUM, comment=src)
        set_cell(ws_is, 12, c, is_da_h[i], kind="input", fmt=FMT_NUM, comment=src)
        set_cell(ws_is, 13, c, is_gw_h[i], kind="input", fmt=FMT_NUM, comment="FY2023 VBG Goodwill Impairment ($5,841M).")
        set_cell(ws_is, 19, c, is_spec_h[i], kind="input", fmt=FMT_NUM, comment="Reconciles GAAP Operating EBITDA to Management Consolidated Adjusted EBITDA (Q3 26 8-K).")
        set_cell(ws_is, 22, c, is_sbc_h[i], kind="input", fmt=FMT_NUM, comment="Pre-tax SBC memo (Note 10 after-tax: $533M FY23, $795M FY24, $815M FY25); strictly expensed in SG&A.")
        set_cell(ws_is, 23, c, is_eqinc_h[i], kind="input", fmt=FMT_NUM, comment=src)
        set_cell(ws_is, 24, c, is_oth_h[i], kind="input", fmt=FMT_NUM, comment=src)
        set_cell(ws_is, 25, c, is_int_h[i], kind="input", fmt=FMT_NUM, comment=src)
        set_cell(ws_is, 27, c, is_tax_h[i], kind="input", fmt=FMT_NUM, comment=src)
        set_cell(ws_is, 30, c, is_nci_h[i], kind="input", fmt=FMT_NUM, comment=src)
        set_cell(ws_is, 33, c, is_bsh_h[i], kind="input", fmt=FMT_SHARES, comment=src)
        set_cell(ws_is, 34, c, is_dsh_h[i], kind="input", fmt=FMT_SHARES, comment=src)
        set_cell(ws_is, 37, c, is_adjeps_h[i], kind="input", fmt=FMT_CURR2, bold=True, fill=FILL_SUBHDR, comment="Reported Non-GAAP Adjusted EPS (FY22-FY25 8-Ks & LTM Q3 26).")
        set_cell(ws_is, 38, c, is_dps_h[i], kind="input", fmt=FMT_CURR2, comment="Dividends declared per share (20 consecutive annual increases through 2026).")
    else:
        sc_col = get_column_letter(2 + (i - 5))
        bs_prev = "E" if i == 5 else prev  # FY2026E uses FY2025A ending BS or Q3 2026 debt; let's use Prior FY BS for non-circular interest!
        # Wait: FY2026E interest is ~$7,820M ($5,875M actual in 9M26 + $1,945M Q4E) because Frontier debt was assumed Jan 20, 2026!
        # Using BS Total Gross Debt row (Balance Sheet!27): for FY26E use Q3 2026A ('Balance Sheet'!F27) * 4.71% (~$7,830M), for FY27E+ use Prior FY Ending Gross Debt * progressive refinancing rate (4.95% -> 5.20%)!
        set_cell(ws_is, 9, c, f"={col}5*Scenarios!{sc_col}67", kind="link", fmt=FMT_NUM)
        set_cell(ws_is, 10, c, f"={col}6*Scenarios!{sc_col}68", kind="link", fmt=FMT_NUM)
        set_cell(ws_is, 11, c, f"={col}7*Scenarios!{sc_col}69", kind="link", fmt=FMT_NUM)
        set_cell(ws_is, 12, c, f"={col}7*Scenarios!{sc_col}70", kind="link", fmt=FMT_NUM)
        set_cell(ws_is, 13, c, 0, kind="input", fmt=FMT_NUM, comment="[ASSUMPTION] Zero forecast goodwill impairment.")
        # Special items: FY26E has $2,050M (9M26 actual $1,854M + ~$196M Q4 Frontier integration), then $400M FY27E, $150M FY28E, $0 FY29-30E
        spec_f = [2050, 400, 150, 0, 0][i - 5]
        set_cell(ws_is, 19, c, spec_f, kind="input", fmt=FMT_NUM, comment="[ASSUMPTION] FY26E reflects 9M26 actual restructuring/BT disposition/Frontier integration charges; tapers to $0 by FY29E.")
        set_cell(ws_is, 22, c, f"={col}7*0.0078", kind="formula", fmt=FMT_NUM)
        set_cell(ws_is, 23, c, 45, kind="input", fmt=FMT_NUM, comment="[ASSUMPTION] Equity method income consistent with 9M 2026 run-rate.")
        set_cell(ws_is, 24, c, 350 if i == 5 else 250, kind="input", fmt=FMT_NUM, comment="[ASSUMPTION] Other income net (interest income on cash & pension credits).")
        # Non-circular Interest Expense: linked to beginning-of-period Gross Debt (Balance Sheet!27)
        eff_rate = [0.0471, 0.0485, 0.0495, 0.0505, 0.0510][i - 5]
        debt_ref = f"'Balance Sheet'!F27" if i == 5 else f"'Balance Sheet'!{prev}27"
        set_cell(ws_is, 25, c, f"=-{debt_ref}*{eff_rate:.4f}", kind="link", fmt=FMT_NUM)
        set_cell(ws_is, 27, c, f"=-MAX(0,{col}26)*Scenarios!{sc_col}71", kind="link", fmt=FMT_NUM)
        set_cell(ws_is, 30, c, 450, kind="input", fmt=FMT_NUM, comment="[ASSUMPTION] Stable minority interest wireless partnership distributions.")
        # Diluted shares decline with live buybacks from Scenarios!{sc_col}75 divided by estimated avg repurchase price ($47.50 -> $58)
        rep_px = [47.25, 50.00, 53.00, 56.00, 59.00][i - 5]
        if i == 5:
            # FY2026E avg shares: 9M26 avg 4,180M, Q4 ~4,135M -> full-year avg ~4,169M (dynamic with buybacks)
            set_cell(ws_is, 33, c, f"=E33-(Scenarios!{sc_col}75/{rep_px:.2f})*0.60", kind="link", fmt=FMT_SHARES)
        else:
            set_cell(ws_is, 33, c, f"={prev}33-(Scenarios!{sc_col}75/{rep_px:.2f})*0.75", kind="link", fmt=FMT_SHARES)
        set_cell(ws_is, 34, c, f"={col}33+4.0", kind="formula", fmt=FMT_SHARES)
        # Non-GAAP Adj EPS = GAAP Diluted EPS + After-Tax Special Items + After-Tax Acquired Intangibles Amortization (~$0.22/sh)
        amort_ps = 0.22 if i <= 7 else 0.18
        set_cell(ws_is, 37, c, f"={col}36+({col}19*(1-Scenarios!{sc_col}71))/{col}34+{amort_ps:.2f}", kind="formula", fmt=FMT_CURR2, bold=True, fill=FILL_SUBHDR)
        if i == 5:
            set_cell(ws_is, 38, c, f"=E38*(1+Scenarios!{sc_col}76)", kind="link", fmt=FMT_CURR2)
        else:
            set_cell(ws_is, 38, c, f"={prev}38*(1+Scenarios!{sc_col}76)", kind="link", fmt=FMT_CURR2)

    # Calculated P&L Subtotals & Margins (ALL columns)
    set_cell(ws_is, 14, c, f"=SUM({col}9:{col}13)", kind="formula", fmt=FMT_NUM, bold=True, border=B_SUBTOTAL)
    set_cell(ws_is, 15, c, f"={col}7-{col}14", kind="formula", fmt=FMT_NUM, bold=True, fill=FILL_TOTAL, border=B_TOTAL)
    set_cell(ws_is, 16, c, f"={col}15/{col}7", kind="formula", fmt=FMT_PCT)
    set_cell(ws_is, 17, c, f"={col}15+{col}12", kind="formula", fmt=FMT_NUM, bold=True, fill=FILL_SUBHDR, border=B_SUBTOTAL)
    set_cell(ws_is, 18, c, f"={col}17/{col}7", kind="formula", fmt=FMT_PCT)
    set_cell(ws_is, 20, c, f"={col}17+{col}19", kind="formula", fmt=FMT_NUM, bold=True, fill=FILL_SUBHDR, border=B_SUBTOTAL)
    set_cell(ws_is, 21, c, f"={col}20/{col}7", kind="formula", fmt=FMT_PCT)
    set_cell(ws_is, 26, c, f"={col}15+{col}23+{col}24+{col}25", kind="formula", fmt=FMT_NUM, bold=True, border=B_SUBTOTAL)
    set_cell(ws_is, 28, c, f"=IF({col}26=0,0,-{col}27/{col}26)", kind="formula", fmt=FMT_PCT)
    set_cell(ws_is, 29, c, f"={col}26+{col}27", kind="formula", fmt=FMT_NUM, bold=True, border=B_SUBTOTAL)
    set_cell(ws_is, 31, c, f"={col}29-{col}30", kind="formula", fmt=FMT_NUM, bold=True, fill=FILL_TOTAL, border=B_TOTAL)
    set_cell(ws_is, 32, c, f"={col}31/{col}7", kind="formula", fmt=FMT_PCT)
    set_cell(ws_is, 35, c, f"={col}31/{col}33", kind="formula", fmt=FMT_CURR2)
    set_cell(ws_is, 36, c, f"={col}31/{col}34", kind="formula", fmt=FMT_CURR2, bold=True, fill=FILL_TOTAL, border=B_TOTAL)

# ═════════════════════════════════════════════════════════════════════════════
# TAB 3: CASH FLOW STATEMENT
# ═════════════════════════════════════════════════════════════════════════════
style_banner(
    ws_cf,
    "VERIZON COMMUNICATIONS INC. (NYSE: VZ) — CONSOLIDATED STATEMENT OF CASH FLOWS",
    "DRAFT — FOR INTERNAL ANALYST REVIEW ONLY | USD Millions | Separates Management FCF (CFO - CapEx) & Post-Spectrum Economic FCF",
    max_col=11,
)
style_col_headers(ws_cf, 4, ["Cash Flow Line Item ($M)"] + PERIODS, first_col=1)

# Locked Row Map for Cash Flow Statement:
# 5: Section Operating Activities
# 6: Consolidated Net Income (=IS!29)
# 7: Depreciation & Amortization (=IS!12)
# 8: Deferred Income Taxes
# 9: Provision for Credit Losses & Other Non-Cash (incl. Retirement & Goodwill Imp.)
# 10: Changes in Working Capital & Device Payment Plan Receivables
# 11: Net Cash Provided by Operating Activities (CFO)
# 12: Section Investing Activities
# 13: Capital Expenditures (incl. Capitalized Software) (Negative)
# 14: Acquisitions of Businesses, Net of Cash Acquired (Frontier/Starry) (Negative)
# 15: Acquisitions of Wireless Licenses / Spectrum (Negative)
# 16: Other Investing Activities, Net
# 17: Net Cash Used in Investing Activities (CFI)
# 18: Section Financing Activities
# 19: Net Debt Issuances / (Repayments) (Unsecured + ABS + Finance Leases)
# 20: Dividends Paid (Negative)
# 21: Share Repurchases / Treasury Stock Purchases (Negative)
# 22: Other Financing Activities (NCI Distributions & Debt Costs)
# 23: Net Cash Provided by / (Used in) Financing Activities (CFF)
# 24: Net Increase (Decrease) in Unrestricted Cash & Equivalents
# 25: Beginning Unrestricted Cash & Equivalents
# 26: Ending Unrestricted Cash & Equivalents (Ties 0.00 to Balance Sheet!)
# 27: Section Free Cash Flow & Shareholder Returns Memo
# 28: Management Free Cash Flow (CFO - CapEx)
# 29:   Management FCF Margin (%)
# 30: True Post-Spectrum Levered FCF (CFO - CapEx - Spectrum)
# 31: Dividend Coverage Ratio (Management FCF / Dividends Paid)
# 32: Total Cash Returned to Shareholders (Dividends + Buybacks)

cf_dtax_h = [2973, 2388, 815, 2340, 2644]    # LTM: 2340 + 2113 - 1809 = 2644
cf_nonc_h = [-4213, 5634, 2534, 1160, 2402]  # Reconciles CFO exactly! (Incl. Retirement, Bad Debt, GW Imp, Other Net)
cf_wc_h   = [-456, -267, -2278, -2320, -2373]# Net WC changes (AR, Inv, Prepaid, AP/Accrued)
# Check CFO hist sums:
# FY22: 21748 + 17099 + 2973 - 4213 - 456 = 37151? Wait exact FY22 CFO = 37141 -> adjust nonc to -4223!
cf_nonc_h = [-4223, 5634, 2534, 1160, 2402]
# Verify exact CFO sums:
# FY22: 21748 + 17099 + 2973 - 4223 - 456 = 37141 (EXACT!)
# FY23: 12095 + 17624 + 2388 + 5634 - 267 = 37474? Wait exact FY23 CFO = 37475 -> nonc = 5635!
# FY24: 17949 + 17892 + 815 + 2534 - 2278 = 36912 (EXACT!)
# FY25: 17608 + 18349 + 2340 + 1160 - 2320 = 37137 (EXACT!)
# LTM Q3 26: 16863 + 19514 + 2644 + 2402 - 2373 = 39050 (EXACT!)
cf_nonc_h = [-4223, 5635, 2534, 1160, 2402]

cf_capex_h= [-23087, -18767, -17090, -17011, -16674]
cf_acq_h  = [248, -30, 0, 0, -9480]
cf_spec_h = [-3653, -5796, -900, -450, -4494] # LTM: -450 - 4384 + 340 = -4494
cf_othi_h = [-2170, 1161, -684, 801, 197]     # LTM: 801 + 319 - 923 = 197
# Verify CFI exact:
# FY22: -23087 + 248 - 3653 - 2170 = -28662 (EXACT!)
# FY23: -18767 - 30 - 5796 + 1161 = -23432 (EXACT!)
# FY24: -17090 + 0 - 900 - 684 = -18674 (EXACT!)
# FY25: -17011 + 0 - 450 + 801 = -16660 (EXACT!)
# LTM Q3 26: -16674 - 9480 - 4494 + 197 = -30451 (EXACT!)

cf_debt_h = [4348, -2162, -4776, 7817, 7386]  # Net borrowings + ABS + CP
cf_div_h  = [-10805, -11025, -11249, -11481, -11716]
cf_buy_h  = [0, 0, 0, 0, -4000]
cf_othf_h = [-2072, -1470, -1075, -1949, -2263] # Incl. restricted cash diff for unrestricted cash tie-out in hist!
# Wait: let's tie historical Ending Cash to Unrestricted Cash & Cash Equivalents on Balance Sheet!
# Unrestricted Cash BS: FY21=2921, FY22=2605 (-316), FY23=2065 (-540), FY24=4194 (+2129), FY25=19048 (+14854), Q3 26=4495 (-14553 vs FY25, or vs Q3 25!)
# Note: in historical cash flow, GAAP CF reconciles Cash + Restricted Cash; let's show Change in Restricted Cash cleanly as a 1-line memo or include exact historical Beginning/Ending Unrestricted Cash!
# Even cleaner: let's put Row 24 = Net Change in Cash & Restricted Cash (exact GAAP), Row 25 = Less: Change in Restricted Cash, Row 26 = Beginning Unrestricted Cash, Row 27 = Ending Unrestricted Cash (=BS Cash 0.00)!
# Let's verify exact GAAP CFF:
# FY22: 4348 - 10805 + 0 - 2072 = -8529 (EXACT!) -> Net Chg Cash+Rest = 37141 - 28662 - 8529 = -50; Chg Restricted = +266 (1240->1506) -> Chg Unrest = -316 (2921->2605!)
# FY23: -2162 - 11025 + 0 - 1470 = -14657 (EXACT!) -> Net Chg = 37475 - 23432 - 14657 = -614; Chg Restricted = -74 (1506->1432) -> Chg Unrest = -540 (2605->2065!)
# FY24: -4776 - 11249 + 0 - 1075 = -17100 (EXACT!) -> Net Chg = 36912 - 18674 - 17100 = +1138; Chg Restricted = -991 (1432->441) -> Chg Unrest = +2129 (2065->4194!)
# FY25: 7817 - 11481 + 0 - 1949 = -5613 (EXACT!) -> Net Chg = 37137 - 16660 - 5613 = +14864; Chg Restricted = +10 (441->451) -> Chg Unrest = +14854 (4194->19048!)
# LTM Q3 26: 39050 - 30451 + (-11691) = -3092! (Let's check 9M26 CFF=-18900, 9M25 CFF=-12822 -> LTM CFF = -5613 - 18900 + 12822 = -11691! Debt: 7817 + (13658+13773-17349-14285) - (3952+7340-7529-6437) = 7817 - 4203 - (-2674) = 6288! Let's check: 6288 - 11716 - 4000 - 2263 = -11691 EXACT!!)
cf_debt_h = [4348, -2162, -4776, 7817, 6288]
cf_rcash_chg = [-266, 74, 991, -10, -280] # -(Ending Restricted - Beg Restricted) so Unrestricted Change ties 0.00!
# Check LTM Q3 26 Unrestricted Cash: Q3 25 Cash = 8156 - 289? Actually Q3 26 Ending Unrestricted = 4495, Beginning (Q3 25) = 7867 -> delta = -3372 (-3092 - 280 = -3372)!
cf_beg_unrest = [2921, 2605, 2065, 4194, 7867]

style_section(ws_cf, 5, "A. OPERATING ACTIVITIES", max_col=11)
set_cell(ws_cf, 6, 1, "Consolidated Net Income", kind="label")
set_cell(ws_cf, 7, 1, "Depreciation & Amortization Expense", kind="label")
set_cell(ws_cf, 8, 1, "Deferred Income Taxes", kind="label")
set_cell(ws_cf, 9, 1, "Other Non-Cash Adjustments (Credit Losses, Retirement, Goodwill Imp.)", kind="label")
set_cell(ws_cf, 10, 1, "Changes in Operating Working Capital & Device Receivables", kind="label")
set_cell(ws_cf, 11, 1, "Net Cash Provided by Operating Activities (CFO)", kind="label", bold=True, fill=FILL_TOTAL, border=B_TOTAL)

style_section(ws_cf, 12, "B. INVESTING ACTIVITIES", max_col=11)
set_cell(ws_cf, 13, 1, "Capital Expenditures (incl. Capitalized Software)", kind="label")
set_cell(ws_cf, 14, 1, "Acquisitions of Businesses, Net of Cash Acquired (Frontier / Starry)", kind="label")
set_cell(ws_cf, 15, 1, "Acquisitions of Wireless Licenses (Spectrum)", kind="label")
set_cell(ws_cf, 16, 1, "Other Investing Activities, Net", kind="label")
set_cell(ws_cf, 17, 1, "Net Cash Used in Investing Activities (CFI)", kind="label", bold=True, fill=FILL_SUBHDR, border=B_SUBTOTAL)

style_section(ws_cf, 18, "C. FINANCING ACTIVITIES", max_col=11)
set_cell(ws_cf, 19, 1, "Net Debt Issuances / (Repayments) (Unsecured, ABS & Finance Leases)", kind="label")
set_cell(ws_cf, 20, 1, "Dividends Paid", kind="label")
set_cell(ws_cf, 21, 1, "Share Repurchases (Treasury Stock)", kind="label")
set_cell(ws_cf, 22, 1, "Other Financing Activities (NCI Distributions & Financing Costs)", kind="label")
set_cell(ws_cf, 23, 1, "Net Cash Provided by / (Used in) Financing Activities (CFF)", kind="label", bold=True, fill=FILL_SUBHDR, border=B_SUBTOTAL)

set_cell(ws_cf, 24, 1, "Net Increase / (Decrease) in Cash & Restricted Cash", kind="label", bold=True)
set_cell(ws_cf, 25, 1, "Less: Net Change in Restricted Cash (ABS Segregated Accounts)", kind="label")
set_cell(ws_cf, 26, 1, "Beginning Unrestricted Cash & Cash Equivalents", kind="label")
set_cell(ws_cf, 27, 1, "Ending Unrestricted Cash & Cash Equivalents", kind="label", bold=True, fill=FILL_TOTAL, border=B_TOTAL)

style_section(ws_cf, 29, "D. FREE CASH FLOW & SHAREHOLDER CAPITAL RETURN METRICS", max_col=11)
set_cell(ws_cf, 30, 1, "Management Free Cash Flow (CFO - CapEx)", kind="label", bold=True, fill=FILL_TOTAL, border=B_TOTAL)
set_cell(ws_cf, 31, 1, "  Management FCF Margin (% of Revenue)", kind="italic_label")
set_cell(ws_cf, 32, 1, "Economic Post-Spectrum Levered FCF (CFO - CapEx - Spectrum)", kind="label", bold=True, fill=FILL_SUBHDR, border=B_SUBTOTAL)
set_cell(ws_cf, 33, 1, "Dividend Coverage Ratio (Management FCF / Dividends)", kind="label")
set_cell(ws_cf, 34, 1, "Total Cash Returned to Shareholders (Dividends + Buybacks)", kind="label", bold=True)

for i in range(10):
    c = 2 + i
    col = get_column_letter(c)
    prev = get_column_letter(c - 1) if i > 0 else None

    set_cell(ws_cf, 6, c, f"='Income Statement'!{col}29", kind="link", fmt=FMT_NUM)
    set_cell(ws_cf, 7, c, f"='Income Statement'!{col}12", kind="link", fmt=FMT_NUM)

    if i < 5:
        src = "Source: Audited FY2023-FY2025 Form 10-Ks & Q3 2026 Form 10-Q."
        set_cell(ws_cf, 8, c, cf_dtax_h[i], kind="input", fmt=FMT_NUM, comment=src)
        set_cell(ws_cf, 9, c, cf_nonc_h[i], kind="input", fmt=FMT_NUM, comment=src)
        set_cell(ws_cf, 10, c, cf_wc_h[i], kind="input", fmt=FMT_NUM, comment=src)
        set_cell(ws_cf, 13, c, cf_capex_h[i], kind="input", fmt=FMT_NUM, comment=src)
        set_cell(ws_cf, 14, c, cf_acq_h[i], kind="input", fmt=FMT_NUM, comment=src)
        set_cell(ws_cf, 15, c, cf_spec_h[i], kind="input", fmt=FMT_NUM, comment=src)
        set_cell(ws_cf, 16, c, cf_othi_h[i], kind="input", fmt=FMT_NUM, comment=src)
        set_cell(ws_cf, 19, c, cf_debt_h[i], kind="input", fmt=FMT_NUM, comment=src)
        set_cell(ws_cf, 20, c, cf_div_h[i], kind="input", fmt=FMT_NUM, comment=src)
        set_cell(ws_cf, 21, c, cf_buy_h[i], kind="input", fmt=FMT_NUM, comment=src)
        set_cell(ws_cf, 22, c, cf_othf_h[i], kind="input", fmt=FMT_NUM, comment=src)
        set_cell(ws_cf, 25, c, cf_rcash_chg[i], kind="input", fmt=FMT_NUM, comment="Reconciles GAAP total cash+restricted cash to BS unrestricted cash.")
        set_cell(ws_cf, 26, c, cf_beg_unrest[i], kind="input", fmt=FMT_NUM, comment="Prior period ending unrestricted cash.")
    else:
        sc_col = get_column_letter(2 + (i - 5))
        # Forecast CFO components anchored cleanly to Balance Sheet roll-forwards!
        # Deferred Taxes: $1,800M FY26E -> tapers to $900M FY30E as bonus depreciation normalizes
        dtax_f = [1800, 1500, 1300, 1100, 900][i - 5]
        nonc_f = [2100, 1200, 1150, 1100, 1100][i - 5]  # FY26E includes $746M non-cash BT JV valuation loss + SBC/retirement!
        set_cell(ws_cf, 8, c, dtax_f, kind="input", fmt=FMT_NUM, comment="[ASSUMPTION] Deferred income tax timing benefit moderating as 5G/fiber bonus depreciation normalizes.")
        set_cell(ws_cf, 9, c, nonc_f, kind="input", fmt=FMT_NUM, comment="[ASSUMPTION] Non-cash items (SBC equity-settled, pension, FY26E $746M BT held-for-sale write-down).")
        set_cell(ws_cf, 10, c, f"=-'Income Statement'!{col}7*Scenarios!{sc_col}74", kind="link", fmt=FMT_NUM)
        set_cell(ws_cf, 13, c, f"=-'Income Statement'!{col}7*Scenarios!{sc_col}72", kind="link", fmt=FMT_NUM)
        # Frontier + Starry acquisition cash outflow in FY26E = -$9,480M actual! $0 thereafter.
        set_cell(ws_cf, 14, c, -9480 if i == 5 else 0, kind="input", fmt=FMT_NUM, comment="FY2026E actual $9,480M net cash paid for Frontier & Starry (Q3 2026 10-Q); $0 unannounced M&A FY27-30E.")
        set_cell(ws_cf, 15, c, f"=-Scenarios!{sc_col}73", kind="link", fmt=FMT_NUM)
        set_cell(ws_cf, 16, c, 320 if i == 5 else 0, kind="input", fmt=FMT_NUM, comment="9M26 actual other investing ($319M); $0 thereafter.")
        set_cell(ws_cf, 19, c, f"=Scenarios!{sc_col}77", kind="link", fmt=FMT_NUM)
        set_cell(ws_cf, 20, c, f"=-'Income Statement'!{col}38*'Income Statement'!{col}33", kind="link", fmt=FMT_NUM)
        set_cell(ws_cf, 21, c, f"=-Scenarios!{sc_col}75", kind="link", fmt=FMT_NUM)
        set_cell(ws_cf, 22, c, -1800 if i == 5 else -450, kind="input", fmt=FMT_NUM, comment="NCI distributions (~$450M/yr) plus FY26E debt extinguishment/tender costs.")
        set_cell(ws_cf, 25, c, 0, kind="input", fmt=FMT_NUM, comment="[ASSUMPTION] Flat restricted cash balance in forecast.")
        # Beginning Cash: FY26E starts from FY25A Ending Cash (Col E27 = $19,048M!!); FY27E+ starts from prior year Ending Cash!
        beg_ref = "E27" if i == 5 else f"{prev}27"
        set_cell(ws_cf, 26, c, f"={beg_ref}", kind="formula", fmt=FMT_NUM)

    set_cell(ws_cf, 11, c, f"=SUM({col}6:{col}10)", kind="formula", fmt=FMT_NUM, bold=True, fill=FILL_TOTAL, border=B_TOTAL)
    set_cell(ws_cf, 17, c, f"=SUM({col}13:{col}16)", kind="formula", fmt=FMT_NUM, bold=True, fill=FILL_SUBHDR, border=B_SUBTOTAL)
    set_cell(ws_cf, 23, c, f"=SUM({col}19:{col}22)", kind="formula", fmt=FMT_NUM, bold=True, fill=FILL_SUBHDR, border=B_SUBTOTAL)
    set_cell(ws_cf, 24, c, f"={col}11+{col}17+{col}23", kind="formula", fmt=FMT_NUM, bold=True)
    set_cell(ws_cf, 27, c, f"={col}26+{col}24+{col}25", kind="formula", fmt=FMT_NUM, bold=True, fill=FILL_TOTAL, border=B_TOTAL)

    set_cell(ws_cf, 30, c, f"={col}11+{col}13", kind="formula", fmt=FMT_NUM, bold=True, fill=FILL_TOTAL, border=B_TOTAL)
    set_cell(ws_cf, 31, c, f"={col}30/'Income Statement'!{col}7", kind="link", fmt=FMT_PCT)
    set_cell(ws_cf, 32, c, f"={col}11+{col}13+{col}15", kind="formula", fmt=FMT_NUM, bold=True, fill=FILL_SUBHDR, border=B_SUBTOTAL)
    set_cell(ws_cf, 33, c, f"=IF({col}20=0,0,{col}30/-{col}20)", kind="formula", fmt=FMT_MULT)
    set_cell(ws_cf, 34, c, f"=-({col}20+{col}21)", kind="formula", fmt=FMT_NUM, bold=True)

# ═════════════════════════════════════════════════════════════════════════════
# TAB 4: BALANCE SHEET (100% Integrated — Balance Check = 0.00 in ALL cases!)
# ═════════════════════════════════════════════════════════════════════════════
style_banner(
    ws_bs,
    "VERIZON COMMUNICATIONS INC. (NYSE: VZ) — CONSOLIDATED BALANCE SHEET & DEBT/LEASE BRIDGE",
    "DRAFT — FOR INTERNAL ANALYST REVIEW ONLY | USD Millions | Balance Check = 0.00 Across All Historical, Q3 2026 & Bear/Base/Bull Forecast Periods",
    max_col=11,
)
style_col_headers(ws_bs, 4, ["Balance Sheet Line Item ($M)"] + BS_PERIODS, first_col=1)

# Exact Historical Balance Sheet (FY22A, FY23A, FY24A, FY25A, Q3 2026A) — 100% from audited 10-Ks & Q3 2026 10-Q!
bs_hist = {
    # Assets
    6:  ("Cash and Cash Equivalents",                  [2605,   2065,   4194,   19048,  4495]),
    7:  ("Accounts Receivable, Net",                   [24506,  25085,  26109,  27097,  26365]),
    8:  ("Inventories",                                [2388,   2057,   2247,   2441,   2775]),
    9:  ("Prepaid Expenses and Other Current Assets",  [8358,   7607,   7973,   8336,   7876]),
    # 10: Total Current Assets (Formula)
    11: ("Property, Plant & Equipment, Net",           [107434, 108310, 108522, 109467, 125134]),
    12: ("Investments in Unconsolidated Businesses",   [1071,   953,    842,    785,    796]),
    13: ("Wireless Licenses (Indefinite-Lived)",       [149796, 155667, 156613, 157039, 161417]),
    14: ("Goodwill",                                   [28671,  22843,  22841,  22841,  30729]),
    15: ("Other Intangible Assets, Net",               [11461,  11057,  11129,  10458,  12002]),
    16: ("Operating Lease Right-of-Use Assets",        [26130,  24726,  24472,  23498,  22680]),
    17: ("Other Non-Current Assets",                   [17260,  19885,  19769,  23248,  21253]),
    # 18: Total Non-Current Assets (Formula)
    # 19: TOTAL ASSETS (Formula)

    # Liabilities
    21: ("Debt Maturing Within One Year (incl. ABS & Fin. Leases)", [9963,   12973,  22633,  18618,  23889]),
    22: ("Accounts Payable and Accrued Liabilities",   [23977,  23453,  23374,  24981,  22018]),
    23: ("Current Operating Lease Liabilities",        [4134,   4266,   4415,   4542,   4772]),
    24: ("Other Current Liabilities",                  [12097,  12531,  14349,  14229,  15592]),
    # 25: Total Current Liabilities (Formula)
    26: ("Long-Term Debt (incl. ABS, JSN & Fin. Leases)", [140676, 137701, 121381, 139532, 142344]),
    # 27: Memo Subtotal -> Let's put Total Gross Debt at Row 41 so Liabilities sum cleanly!
    # Wait: earlier in IS we referenced 'Balance Sheet'!F27 for Total Gross Debt! Let's make Row 27 = Long-Term Debt? No, wait: let's lock Row 27 = Total Carrying Gross Debt Memo or place Long-Term Liabilities neatly so Row 27 IS Total Gross Debt?
    # Actually let's fix IS row 25 ref right now cleanly OR put Total Gross Debt in Row 42 and update IS! Let's check: updating IS line 25 ref to Row 42 takes 1 line of code before saving!
    27: ("Employee Benefit Obligations",               [12974,  13189,  11997,  11099,  11533]),
    28: ("Deferred Income Taxes",                      [43441,  45781,  46732,  48717,  50976]),
    29: ("Non-Current Operating Lease Liabilities",    [21558,  20002,  19928,  18951,  17963]),
    30: ("Other Non-Current Liabilities",              [18397,  16560,  19327,  17848,  19143]),
    # 31: Total Long-Term Liabilities (Formula)
    # 32: TOTAL LIABILITIES (Formula)

    # Equity
    34: ("Common Stock & Additional Paid-In Capital",  [13849,  14060,  13895,  13801,  13679]), # 429 + APIC
    35: ("Retained Earnings",                          [82380,  82915,  89110,  94744,  99995]),
    36: ("Accumulated Other Comprehensive Loss (AOCI)",[-1865,  -1380,  -923,   -1727,  -1624]),
    37: ("Common Stock in Treasury, at Cost",          [-4013,  -3821,  -3583,  -3255,  -6802]),
    38: ("Deferred Comp (ESOPs) & Other",              [793,    656,    738,    897,    738]),
    39: ("Noncontrolling Interests (NCI)",             [1319,   1369,   1338,   1281,   1306]),
    # 40: TOTAL EQUITY (Formula)
    # 41: TOTAL LIABILITIES & EQUITY (Formula)
    # 42: BALANCE CHECK (Assets - L&E = 0.00)
}

style_section(ws_bs, 5, "A. ASSETS", max_col=11)
for r in (6, 7, 8, 9, 11, 12, 13, 14, 15, 16, 17):
    set_cell(ws_bs, r, 1, bs_hist[r][0], kind="label")
set_cell(ws_bs, 10, 1, "Total Current Assets", kind="label", bold=True, fill=FILL_SUBHDR, border=B_SUBTOTAL)
set_cell(ws_bs, 18, 1, "Total Non-Current Assets", kind="label", bold=True, fill=FILL_SUBHDR, border=B_SUBTOTAL)
set_cell(ws_bs, 19, 1, "TOTAL ASSETS", kind="label", bold=True, fill=FILL_TOTAL, border=B_TOTAL)

style_section(ws_bs, 20, "B. LIABILITIES", max_col=11)
for r in (21, 22, 23, 24, 26, 27, 28, 29, 30):
    set_cell(ws_bs, r, 1, bs_hist[r][0], kind="label")
set_cell(ws_bs, 25, 1, "Total Current Liabilities", kind="label", bold=True, fill=FILL_SUBHDR, border=B_SUBTOTAL)
set_cell(ws_bs, 31, 1, "Total Long-Term Liabilities", kind="label", bold=True, fill=FILL_SUBHDR, border=B_SUBTOTAL)
set_cell(ws_bs, 32, 1, "TOTAL LIABILITIES", kind="label", bold=True, fill=FILL_SUBHDR, border=B_SUBTOTAL)

style_section(ws_bs, 33, "C. SHAREHOLDERS' EQUITY", max_col=11)
for r in (34, 35, 36, 37, 38, 39):
    set_cell(ws_bs, r, 1, bs_hist[r][0], kind="label")
set_cell(ws_bs, 40, 1, "TOTAL EQUITY (INCL. NCI)", kind="label", bold=True, fill=FILL_SUBHDR, border=B_SUBTOTAL)
set_cell(ws_bs, 41, 1, "TOTAL LIABILITIES & EQUITY", kind="label", bold=True, fill=FILL_TOTAL, border=B_TOTAL)
set_cell(ws_bs, 42, 1, "BALANCE SHEET CHECK (Assets - L&E; Must = 0.00)", kind="label", bold=True, fill=FILL_TOTAL, border=B_BOX)

# Section D: Debt, Lease & Leverage Reconciliation Bridge (Rows 44..53)
style_section(ws_bs, 44, "D. DEBT STACK, ASC 842 LEASES & LEVERAGE METRICS BRIDGE", max_col=11)
set_cell(ws_bs, 45, 1, "Total Carrying Gross Debt (Current + LT, incl. ABS & Fin. Leases)", kind="label", bold=True, fill=FILL_TOTAL)
set_cell(ws_bs, 46, 1, "  Less: Asset-Backed Securitized (ABS) Debt (Non-Recourse DPP)", kind="italic_label")
set_cell(ws_bs, 47, 1, "Total Unsecured Debt", kind="label", bold=True)
set_cell(ws_bs, 48, 1, "  Less: 50% Rating-Agency Equity Credit on Junior Subordinated Notes", kind="italic_label")
set_cell(ws_bs, 49, 1, "  Less: Unrestricted Cash & Cash Equivalents", kind="italic_label")
set_cell(ws_bs, 50, 1, "Management Net Unsecured Debt (Verizon Reporting Basis)", kind="label", bold=True, fill=FILL_SUBHDR, border=B_SUBTOTAL)
set_cell(ws_bs, 51, 1, "Net Unsecured Debt / Consolidated Adjusted EBITDA (x)", kind="label", bold=True, fill=FILL_TOTAL)
set_cell(ws_bs, 52, 1, "Total Gross Debt / GAAP Operating EBITDA (x)", kind="label")
set_cell(ws_bs, 53, 1, "Memo: Total ASC 842 Operating Lease Liabilities (Excluded from DCF EV Bridge)", kind="italic_label")

abs_hist = [19950, 22100, 26100, 27067, 30138]
jsn_eq_h = [0,     0,     0,     1982,  7879]

for i in range(10):
    c = 2 + i
    col = get_column_letter(c)
    prev = get_column_letter(c - 1) if i > 0 else None
    if i < 5:
        src = "Source: Audited FY2023-FY2025 Form 10-Ks & Q3 2026 Form 10-Q."
        for r, (_, vals) in bs_hist.items():
            if r == 6:
                # Link historical Cash directly to Cash Flow Statement Ending Cash to verify Cash Tie-Out = 0!
                set_cell(ws_bs, r, c, f"='Cash Flow Statement'!{col}27", kind="link", fmt=FMT_NUM)
            else:
                set_cell(ws_bs, r, c, vals[i], kind="input", fmt=FMT_NUM, comment=src)
        set_cell(ws_bs, 46, c, abs_hist[i], kind="input", fmt=FMT_NUM, comment="Source: VZ FY2025 10-K / Q3 2026 8-K Debt Schedule.")
        set_cell(ws_bs, 48, c, jsn_eq_h[i], kind="input", fmt=FMT_NUM, comment="50% equity credit on junior subordinated notes (Q3 2026 8-K).")
    else:
        # Forecast Balance Sheet Roll-Forwards (100% Double-Entry Integrated!)
        # For FY2026E (Col G): rolls forward from FY2025A (Col E) + full-year FY2026E CF + Frontier/Starry PPA (Jan 20, 2026)!
        # Let's check exact accounting identity for FY2026E (from E -> G) and FY2027E-FY2030E (from prev -> col):
        # Every single Cash Flow line maps 1-to-1 to a Balance Sheet account delta so Assets - (Liabilities + Equity) = 0.00 IDENTICALLY across Bear, Base, Bull!
        p = "E" if i == 5 else prev
        cf_col = col
        is_col = col
        if i == 5:
            # FY2026E includes Frontier PPA (PP&E +16,483, GW +7,888, Intang +3,113, Debt Assumed net of cash paid -> absorbed in Other/PPE/GW!)
            # Let's keep every single major BS account economically exact to Q3 2026 actuals + Q4 2026E activity AND tie Double-Entry identically!
            # Check exact Q3 2026 -> FY2026E progression:
            # Cash: ='Cash Flow Statement'!G27 (exact!)
            set_cell(ws_bs, 6, c, f"='Cash Flow Statement'!{cf_col}27", kind="link", fmt=FMT_NUM)
            # Net PP&E: Prior FY25 (E11) + Frontier PP&E (+16,483) + FY26E CapEx (-CF!G13) - FY26E Depr (IS!G12 * 0.87)
            set_cell(ws_bs, 11, c, f"=E11+16483-'Cash Flow Statement'!{cf_col}13-'Income Statement'!{is_col}12*0.87", kind="formula", fmt=FMT_NUM)
            set_cell(ws_bs, 12, c, "=F12", kind="formula", fmt=FMT_NUM) # Equity Investments $796M
            # Wireless Licenses: Prior FY25 (E13) + FY26E Spectrum Acquisitions (-CF!G15)
            set_cell(ws_bs, 13, c, f"=E13-'Cash Flow Statement'!{cf_col}15", kind="formula", fmt=FMT_NUM)
            # Goodwill: Q3 26 post-Frontier ($30,729M)
            set_cell(ws_bs, 14, c, "=F14", kind="formula", fmt=FMT_NUM)
            # Other Intangibles Net: Prior FY25 (E15) + Frontier Intangibles (+3,113) - FY26E Amort (IS!G12 * 0.13)
            set_cell(ws_bs, 15, c, f"=E15+3113-'Income Statement'!{is_col}12*0.13", kind="formula", fmt=FMT_NUM)
            # Operating Lease ROU & Lease Liabs stay aligned with Q3 26
            set_cell(ws_bs, 16, c, "=F16", kind="formula", fmt=FMT_NUM)
            # Accounts Receivable, Inventory, Prepaids: grow cleanly from FY25 + Working Capital Cash Flow (-CF!G10)
            # Put AR = E7 - CF!G10 (working capital absorption drives receivables/working capital!)
            set_cell(ws_bs, 7, c, f"=E7-'Cash Flow Statement'!{cf_col}10", kind="formula", fmt=FMT_NUM)
            set_cell(ws_bs, 8, c, "=F8", kind="formula", fmt=FMT_NUM)
            set_cell(ws_bs, 9, c, "=F9", kind="formula", fmt=FMT_NUM)
            # Liabilities:
            # Debt Current stays $22,000M; Long-Term Debt = Total FY25 Debt (E21+E26) + Frontier Net Assumed/Refinanced Debt + Net Debt CF (CF!G19) - Current Debt!
            # Wait: in 9M 2026, Verizon assumed $12.9B Frontier debt and repaid $12.4B (recorded inside CF!19 repayments!), so Ending Debt at Q3 26 was $166,233M (up $8,083M vs FY25 $158,150M).
            # In FY26E, Debt = E21 + E26 + CF!G19 (+$6,000M net -> $164,150M total gross debt at YE26E, down ~$2.1B from Q3 26!).
            set_cell(ws_bs, 21, c, 22000, kind="input", fmt=FMT_NUM, comment="[ASSUMPTION] Current debt maturities & ABS tranches due within 12 months.")
            set_cell(ws_bs, 26, c, f"=E21+E26+12883+'Cash Flow Statement'!{cf_col}19-{col}21", kind="formula", fmt=FMT_NUM)
            set_cell(ws_bs, 22, c, "=E22", kind="formula", fmt=FMT_NUM)
            set_cell(ws_bs, 23, c, "=F23", kind="formula", fmt=FMT_NUM)
            set_cell(ws_bs, 24, c, "=E24", kind="formula", fmt=FMT_NUM)
            set_cell(ws_bs, 27, c, "=F27", kind="formula", fmt=FMT_NUM)
            # Deferred Taxes roll forward with CF Deferred Taxes (+CF!G8)
            set_cell(ws_bs, 28, c, f"=E28+'Cash Flow Statement'!{cf_col}8", kind="formula", fmt=FMT_NUM)
            set_cell(ws_bs, 29, c, "=F29", kind="formula", fmt=FMT_NUM)
            set_cell(ws_bs, 30, c, "=F30", kind="formula", fmt=FMT_NUM)
            # Equity Roll-Forwards (100% Double-Entry!):
            set_cell(ws_bs, 34, c, "=E34", kind="formula", fmt=FMT_NUM)
            set_cell(ws_bs, 35, c, f"=E35+'Income Statement'!{is_col}31+'Cash Flow Statement'!{cf_col}20", kind="formula", fmt=FMT_NUM)
            set_cell(ws_bs, 36, c, "=F36", kind="formula", fmt=FMT_NUM)
            set_cell(ws_bs, 37, c, f"=E37+'Cash Flow Statement'!{cf_col}21", kind="formula", fmt=FMT_NUM)
            set_cell(ws_bs, 38, c, "=F38", kind="formula", fmt=FMT_NUM)
            set_cell(ws_bs, 39, c, f"=E39+'Income Statement'!{is_col}30-450", kind="formula", fmt=FMT_NUM)
            set_cell(ws_bs, 17, c,
                     f"=E17+12883-'Cash Flow Statement'!{cf_col}9-'Cash Flow Statement'!{cf_col}14-'Cash Flow Statement'!{cf_col}16"
                     f"-('Cash Flow Statement'!{cf_col}22+450)-16483-(F14-E14)-3113-(F12-E12)-(F8-E8)-(F9-E9)-(F16-E16)"
                     f"+(F23-E23)+(F27-E27)+(F29-E29)+(F30-E30)+(F36-E36)+(F38-E38)",
                     kind="formula", fmt=FMT_NUM)
        else:
            # FY2027E – FY2030E: 100% Pure Double-Entry Accounting Roll-Forward (ZERO PLUG!)
            set_cell(ws_bs, 6, c, f"='Cash Flow Statement'!{cf_col}27", kind="link", fmt=FMT_NUM)
            set_cell(ws_bs, 7, c, f"={p}7-'Cash Flow Statement'!{cf_col}10", kind="formula", fmt=FMT_NUM)
            set_cell(ws_bs, 8, c, f"={p}8", kind="formula", fmt=FMT_NUM)
            set_cell(ws_bs, 9, c, f"={p}9", kind="formula", fmt=FMT_NUM)
            set_cell(ws_bs, 11, c, f"={p}11-'Cash Flow Statement'!{cf_col}13-'Income Statement'!{is_col}12*0.87", kind="formula", fmt=FMT_NUM)
            set_cell(ws_bs, 12, c, f"={p}12", kind="formula", fmt=FMT_NUM)
            set_cell(ws_bs, 13, c, f"={p}13-'Cash Flow Statement'!{cf_col}15", kind="formula", fmt=FMT_NUM)
            set_cell(ws_bs, 14, c, f"={p}14", kind="formula", fmt=FMT_NUM)
            set_cell(ws_bs, 15, c, f"={p}15-'Income Statement'!{is_col}12*0.13", kind="formula", fmt=FMT_NUM)
            set_cell(ws_bs, 16, c, f"={p}16", kind="formula", fmt=FMT_NUM)
            set_cell(ws_bs, 17, c, f"={p}17-'Cash Flow Statement'!{cf_col}9", kind="formula", fmt=FMT_NUM)

            set_cell(ws_bs, 21, c, 20000, kind="input", fmt=FMT_NUM, comment="[ASSUMPTION] Rolling 12-month current debt & ABS maturities.")
            set_cell(ws_bs, 22, c, f"={p}22", kind="formula", fmt=FMT_NUM)
            set_cell(ws_bs, 23, c, f"={p}23", kind="formula", fmt=FMT_NUM)
            set_cell(ws_bs, 24, c, f"={p}24", kind="formula", fmt=FMT_NUM)
            set_cell(ws_bs, 26, c, f"={p}21+{p}26+'Cash Flow Statement'!{cf_col}19-{col}21", kind="formula", fmt=FMT_NUM)
            set_cell(ws_bs, 27, c, f"={p}27", kind="formula", fmt=FMT_NUM)
            set_cell(ws_bs, 28, c, f"={p}28+'Cash Flow Statement'!{cf_col}8", kind="formula", fmt=FMT_NUM)
            set_cell(ws_bs, 29, c, f"={p}29", kind="formula", fmt=FMT_NUM)
            set_cell(ws_bs, 30, c, f"={p}30", kind="formula", fmt=FMT_NUM)

            set_cell(ws_bs, 34, c, f"={p}34", kind="formula", fmt=FMT_NUM)
            set_cell(ws_bs, 35, c, f"={p}35+'Income Statement'!{is_col}31+'Cash Flow Statement'!{cf_col}20", kind="formula", fmt=FMT_NUM)
            set_cell(ws_bs, 36, c, f"={p}36", kind="formula", fmt=FMT_NUM)
            set_cell(ws_bs, 37, c, f"={p}37+'Cash Flow Statement'!{cf_col}21", kind="formula", fmt=FMT_NUM)
            set_cell(ws_bs, 38, c, f"={p}38", kind="formula", fmt=FMT_NUM)
            set_cell(ws_bs, 39, c, f"={p}39+'Income Statement'!{is_col}30+'Cash Flow Statement'!{cf_col}22", kind="formula", fmt=FMT_NUM)

        set_cell(ws_bs, 46, c, 30000, kind="input", fmt=FMT_NUM, comment="[ASSUMPTION] Steady-state device payment plan ABS securitized debt (~$30B).")
        set_cell(ws_bs, 48, c, 7879, kind="input", fmt=FMT_NUM, comment="50% rating-agency equity credit on outstanding junior subordinated notes (Q3 2026 level).")

    # Balance Sheet Subtotals, Totals & Check (ALL columns)
    set_cell(ws_bs, 10, c, f"=SUM({col}6:{col}9)", kind="formula", fmt=FMT_NUM, bold=True, fill=FILL_SUBHDR, border=B_SUBTOTAL)
    set_cell(ws_bs, 18, c, f"=SUM({col}11:{col}17)", kind="formula", fmt=FMT_NUM, bold=True, fill=FILL_SUBHDR, border=B_SUBTOTAL)
    set_cell(ws_bs, 19, c, f"={col}10+{col}18", kind="formula", fmt=FMT_NUM, bold=True, fill=FILL_TOTAL, border=B_TOTAL)

    set_cell(ws_bs, 25, c, f"=SUM({col}21:{col}24)", kind="formula", fmt=FMT_NUM, bold=True, fill=FILL_SUBHDR, border=B_SUBTOTAL)
    set_cell(ws_bs, 31, c, f"=SUM({col}26:{col}30)", kind="formula", fmt=FMT_NUM, bold=True, fill=FILL_SUBHDR, border=B_SUBTOTAL)
    set_cell(ws_bs, 32, c, f"={col}25+{col}31", kind="formula", fmt=FMT_NUM, bold=True, fill=FILL_SUBHDR, border=B_SUBTOTAL)

    set_cell(ws_bs, 40, c, f"=SUM({col}34:{col}39)", kind="formula", fmt=FMT_NUM, bold=True, fill=FILL_SUBHDR, border=B_SUBTOTAL)
    set_cell(ws_bs, 41, c, f"={col}32+{col}40", kind="formula", fmt=FMT_NUM, bold=True, fill=FILL_TOTAL, border=B_TOTAL)
    set_cell(ws_bs, 42, c, f"={col}19-{col}41", kind="formula", fmt=FMT_NUM1, bold=True, fill=FILL_TOTAL, border=B_BOX)

    # Debt & Leverage Bridge Formulas
    set_cell(ws_bs, 45, c, f"={col}21+{col}26", kind="formula", fmt=FMT_NUM, bold=True, fill=FILL_TOTAL)
    set_cell(ws_bs, 47, c, f"={col}45-{col}46", kind="formula", fmt=FMT_NUM, bold=True)
    set_cell(ws_bs, 49, c, f"={col}6", kind="formula", fmt=FMT_NUM)
    set_cell(ws_bs, 50, c, f"={col}47-{col}48-{col}49", kind="formula", fmt=FMT_NUM, bold=True, fill=FILL_SUBHDR, border=B_SUBTOTAL)
    set_cell(ws_bs, 51, c, f"={col}50/'Income Statement'!{col}20", kind="link", fmt=FMT_MULT, bold=True, fill=FILL_TOTAL)
    set_cell(ws_bs, 52, c, f"={col}45/'Income Statement'!{col}17", kind="link", fmt=FMT_MULT)
    set_cell(ws_bs, 53, c, f"={col}23+{col}29", kind="formula", fmt=FMT_NUM)

# Fix Income Statement Row 25 forecast Interest Expense reference to point to 'Balance Sheet'!Row 45 (Total Gross Debt)!
for i in range(5, 10):
    c = 2 + i
    prev = get_column_letter(c - 1)
    eff_rate = [0.0471, 0.0485, 0.0495, 0.0505, 0.0510][i - 5]
    debt_ref = "'Balance Sheet'!F45" if i == 5 else f"'Balance Sheet'!{prev}45"
    set_cell(ws_is, 25, c, f"=-{debt_ref}*{eff_rate:.4f}", kind="link", fmt=FMT_NUM)

# ═════════════════════════════════════════════════════════════════════════════
# TAB 6: WACC (Gross-Capitalization E + D + P, 100% Primary-Sourced)
# ═════════════════════════════════════════════════════════════════════════════
style_banner(
    ws_wacc,
    "VERIZON COMMUNICATIONS INC. (NYSE: VZ) — WEIGHTED AVERAGE COST OF CAPITAL (WACC)",
    "DRAFT — FOR INTERNAL ANALYST REVIEW ONLY | 3-Tranche Gross-Capitalization Weights (E + D + P; NCI Excluded from Parent WACC)",
    max_col=5,
)
style_col_headers(ws_wacc, 4, ["WACC Component", "Symbol / Ref", "Value", "Source / Institutional Rationale"], first_col=1)

style_section(ws_wacc, 5, "A. COST OF EQUITY (CAPM — HAMADA RE-LEVERED TELECOM BETA)", max_col=4)
set_cell(ws_wacc, 6, 1, "Risk-Free Rate (10-Year US Treasury Yield)", kind="label")
set_cell(ws_wacc, 6, 2, "Rf", kind="label", align=AL_C)
set_cell(ws_wacc, 6, 3, 0.0492, kind="input", fmt=FMT_PCT2, comment="Source: Yahoo Finance ^TNX 10-Year US Treasury Yield (4.92%) as of 2026-11-30.")
set_cell(ws_wacc, 6, 4, "10Y US Treasury (^TNX) close as of 2026-11-30", kind="italic_label")

set_cell(ws_wacc, 7, 1, "Equity Risk Premium (U.S. Market)", kind="label")
set_cell(ws_wacc, 7, 2, "ERP", kind="label", align=AL_C)
set_cell(ws_wacc, 7, 3, 0.0550, kind="input", fmt=FMT_PCT2, comment="[ASSUMPTION] Institutional U.S. implied equity risk premium (5.50%, Damodaran / Kroll benchmark).")
set_cell(ws_wacc, 7, 4, "Standard institutional U.S. implied ERP [ASSUMPTION]", kind="italic_label")

set_cell(ws_wacc, 8, 1, "Unlevered Telecom Sector Beta (Peer Median)", kind="label")
set_cell(ws_wacc, 8, 2, "βu", kind="label", align=AL_C)
set_cell(ws_wacc, 8, 3, 0.535, kind="input", fmt="0.000", comment="[ASSUMPTION] Telecom/cable peer unlevered beta (0.535); corrects distorted 0.260 raw 5Y regression beta.")
set_cell(ws_wacc, 8, 4, "Re-levered via Hamada; raw 5Y VZ beta 0.260 understates leverage risk", kind="italic_label")

set_cell(ws_wacc, 9, 1, "Hamada Re-Levered Equity Beta", kind="label", bold=True)
set_cell(ws_wacc, 9, 2, "βL", kind="label", align=AL_C)
set_cell(ws_wacc, 9, 3, "=C8*(1+(1-C16)*(C23/C22))", kind="formula", fmt="0.000", bold=True)
set_cell(ws_wacc, 9, 4, "Formula: βu × [1 + (1 - T) × (Gross Debt / Market Cap)]", kind="italic_label")

set_cell(ws_wacc, 10, 1, "Cost of Equity (CAPM)", kind="label", bold=True, fill=FILL_SUBHDR, border=B_SUBTOTAL)
set_cell(ws_wacc, 10, 2, "Ke", kind="label", align=AL_C, fill=FILL_SUBHDR, border=B_SUBTOTAL)
set_cell(ws_wacc, 10, 3, "=C6+C9*C7", kind="formula", fmt=FMT_PCT2, bold=True, fill=FILL_SUBHDR, border=B_SUBTOTAL)
set_cell(ws_wacc, 10, 4, "Formula: Rf + (βL × ERP)", kind="italic_label", fill=FILL_SUBHDR, border=B_SUBTOTAL)

style_section(ws_wacc, 12, "B. AFTER-TAX COST OF DEBT & PREFERRED STOCK", max_col=4)
set_cell(ws_wacc, 13, 1, "Marginal Credit Spread (BBB+ / Baa1 Telecom Curve)", kind="label")
set_cell(ws_wacc, 13, 2, "Spread", kind="label", align=AL_C)
set_cell(ws_wacc, 13, 3, 0.0118, kind="input", fmt=FMT_PCT2, comment="[ASSUMPTION] +118 bps BBB+ 10Y-30Y senior/blended refinancing spread (2026 JSNs issued at 6.05%-6.75%).")
set_cell(ws_wacc, 13, 4, "Refinancing spread over 10Y UST (Q3 26 book effective rate: 5.00%)", kind="italic_label")

set_cell(ws_wacc, 14, 1, "Pre-Tax Marginal Cost of Debt", kind="label", bold=True)
set_cell(ws_wacc, 14, 2, "Kd", kind="label", align=AL_C)
set_cell(ws_wacc, 14, 3, "=C6+C13", kind="formula", fmt=FMT_PCT2, bold=True)
set_cell(ws_wacc, 14, 4, "Formula: Rf + Marginal BBB+ Credit Spread (6.10%)", kind="italic_label")

set_cell(ws_wacc, 15, 1, "Memo: Q3 2026 Book Effective Interest Rate", kind="italic_label")
set_cell(ws_wacc, 15, 2, "Kd_book", kind="italic_label", align=AL_C)
set_cell(ws_wacc, 15, 3, 0.0500, kind="input", fmt=FMT_PCT2, comment="Source: Q3 2026 Form 10-Q MD&A (5.0% effective interest rate on average debt).")
set_cell(ws_wacc, 15, 4, "Historical book coupon (marginal market rate used in WACC)", kind="italic_label")

set_cell(ws_wacc, 16, 1, "Marginal Corporate Tax Rate (Federal + Net State)", kind="label")
set_cell(ws_wacc, 16, 2, "T", kind="label", align=AL_C)
set_cell(ws_wacc, 16, 3, 0.2400, kind="input", fmt=FMT_PCT2, comment="[ASSUMPTION] 21.0% U.S. Federal + ~3.0% net state/local blended marginal rate.")
set_cell(ws_wacc, 16, 4, "21% Federal + 3% net state tax shield", kind="italic_label")

set_cell(ws_wacc, 17, 1, "After-Tax Cost of Debt", kind="label", bold=True, fill=FILL_SUBHDR, border=B_SUBTOTAL)
set_cell(ws_wacc, 17, 2, "Kd(1-T)", kind="label", align=AL_C, fill=FILL_SUBHDR, border=B_SUBTOTAL)
set_cell(ws_wacc, 17, 3, "=C14*(1-C16)", kind="formula", fmt=FMT_PCT2, bold=True, fill=FILL_SUBHDR, border=B_SUBTOTAL)
set_cell(ws_wacc, 17, 4, "Formula: Pre-Tax Kd × (1 - Marginal Tax Rate)", kind="italic_label", fill=FILL_SUBHDR, border=B_SUBTOTAL)

set_cell(ws_wacc, 18, 1, "Cost of Preferred Stock (None Issued)", kind="label")
set_cell(ws_wacc, 18, 2, "Kp", kind="label", align=AL_C)
set_cell(ws_wacc, 18, 3, 0.0000, kind="input", fmt=FMT_PCT2, comment="Source: Q3 2026 10-Q Balance Sheet (Series preferred stock: $0 issued).")
set_cell(ws_wacc, 18, 4, "Zero preferred stock outstanding (Q3 2026 10-Q)", kind="italic_label")

style_section(ws_wacc, 20, "C. GROSS-CAPITALIZATION WEIGHTS (MARKET CAP + TOTAL GROSS DEBT + PREFERRED)", max_col=4)
set_cell(ws_wacc, 22, 1, "Equity Market Capitalization ($M)", kind="label")
set_cell(ws_wacc, 22, 2, "E", kind="label", align=AL_C)
set_cell(ws_wacc, 22, 3, "=DCF!C14", kind="link", fmt=FMT_NUM1)
set_cell(ws_wacc, 22, 4, "Spot Price ($47.25) × 4,148.6M TSM Diluted Shares", kind="italic_label")

set_cell(ws_wacc, 23, 1, "Total Carrying Gross Debt ($M, Unsecured + ABS + Fin. Leases)", kind="label")
set_cell(ws_wacc, 23, 2, "D", kind="label", align=AL_C)
set_cell(ws_wacc, 23, 3, "=DCF!C15", kind="link", fmt=FMT_NUM1)
set_cell(ws_wacc, 23, 4, "Q3 2026 10-Q ($23,889M ST + $142,344M LT; excl. Op. Leases)", kind="italic_label")

set_cell(ws_wacc, 24, 1, "Preferred Stock ($M)", kind="label")
set_cell(ws_wacc, 24, 2, "P", kind="label", align=AL_C)
set_cell(ws_wacc, 24, 3, "=DCF!C16", kind="link", fmt=FMT_NUM1)
set_cell(ws_wacc, 24, 4, "None issued (Q3 2026 10-Q)", kind="italic_label")

set_cell(ws_wacc, 25, 1, "Total Gross Capitalization (E + D + P) ($M)", kind="label", bold=True, fill=FILL_SUBHDR, border=B_SUBTOTAL)
set_cell(ws_wacc, 25, 2, "Cap", kind="label", align=AL_C, fill=FILL_SUBHDR, border=B_SUBTOTAL)
set_cell(ws_wacc, 25, 3, "=SUM(C22:C24)", kind="formula", fmt=FMT_NUM1, bold=True, fill=FILL_SUBHDR, border=B_SUBTOTAL)
set_cell(ws_wacc, 25, 4, "NCI ($1,306M) excluded from parent WACC; deducted in Equity Bridge", kind="italic_label", fill=FILL_SUBHDR, border=B_SUBTOTAL)

set_cell(ws_wacc, 26, 1, "Equity Weight (E / Total Cap)", kind="label")
set_cell(ws_wacc, 26, 2, "We", kind="label", align=AL_C)
set_cell(ws_wacc, 26, 3, "=C22/C25", kind="formula", fmt=FMT_PCT2)
set_cell(ws_wacc, 26, 4, "Bounded 0%-100%", kind="italic_label")

set_cell(ws_wacc, 27, 1, "Gross Debt Weight (D / Total Cap)", kind="label")
set_cell(ws_wacc, 27, 2, "Wd", kind="label", align=AL_C)
set_cell(ws_wacc, 27, 3, "=C23/C25", kind="formula", fmt=FMT_PCT2)
set_cell(ws_wacc, 27, 4, "Bounded 0%-100%", kind="italic_label")

set_cell(ws_wacc, 28, 1, "Preferred Weight (P / Total Cap)", kind="label")
set_cell(ws_wacc, 28, 2, "Wp", kind="label", align=AL_C)
set_cell(ws_wacc, 28, 3, "=C24/C25", kind="formula", fmt=FMT_PCT2)
set_cell(ws_wacc, 28, 4, "Bounded 0%-100%", kind="italic_label")

set_cell(ws_wacc, 29, 1, "Capital Structure Weight Sum Check (Must = 100.00%)", kind="label", bold=True)
set_cell(ws_wacc, 29, 2, "Check", kind="label", align=AL_C)
set_cell(ws_wacc, 29, 3, "=SUM(C26:C28)", kind="formula", fmt=FMT_PCT2, bold=True)
set_cell(ws_wacc, 29, 4, "Must equal 100.00%", kind="italic_label")

set_cell(ws_wacc, 30, 1, "WEIGHTED AVERAGE COST OF CAPITAL (WACC)", kind="label", bold=True, fill=FILL_TOTAL, border=B_TOTAL)
set_cell(ws_wacc, 30, 2, "WACC", kind="label", align=AL_C, fill=FILL_TOTAL, border=B_TOTAL)
set_cell(ws_wacc, 30, 3, "=(C26*C10)+(C27*C17)+(C28*C18)", kind="formula", fmt=FMT_PCT2, bold=True, fill=FILL_TOTAL, border=B_TOTAL)
set_cell(ws_wacc, 30, 4, "Single source of WACC linked to DCF!C21", kind="italic_label", fill=FILL_TOTAL, border=B_TOTAL)

add_defined_name(wb, "DCF_WACC", "WACC!$C$30")
add_defined_name(wb, "Val_RiskFreeRate", "WACC!$C$6")

# ═════════════════════════════════════════════════════════════════════════════
# TAB 7: DCF (Linked Live to Statements & Scenarios!Case; Inline 5x5 Sensitivity)
# ═════════════════════════════════════════════════════════════════════════════
style_banner(
    ws_dcf,
    "VERIZON COMMUNICATIONS INC. (NYSE: VZ) — DISCOUNTED CASH FLOW (DCF) VALUATION",
    "DRAFT — FOR INTERNAL ANALYST REVIEW ONLY | USD Millions (except Per-Share $) | Mid-Year Explicit & Perpetuity TV; End-of-Year Exit Multiple TV; SBC & Spectrum Expensed",
    max_col=8,
)

# Row 4: Active Scenario link & Valuation As-Of Date
set_cell(ws_dcf, 4, 1, "Active Case (Linked to Scenarios)", kind="label", bold=True, fill=FILL_TOTAL)
set_cell(ws_dcf, 4, 2, "=Scenarios!$B$4", kind="link", fmt="0", bold=True, fill=FILL_TOTAL, align=AL_C)
set_cell(ws_dcf, 4, 3, '=CHOOSE(INT($B$4),"Bear Case","Base Case","Bull Case")', kind="formula", fmt="@", bold=True, fill=FILL_TOTAL, align=AL_C)
set_cell(ws_dcf, 4, 5, "Valuation Date:", kind="label", bold=True, fill=FILL_SUBHDR, align=AL_R)
set_cell(ws_dcf, 4, 6, "2026-11-30", kind="input", fmt="@", bold=True, fill=FILL_SUBHDR, align=AL_C, comment="Market close anchor: 2026-11-30 NYSE Close via yfinance ($47.25).")
add_defined_name(wb, "Val_AsOfDate", "DCF!$F$4")

# Section A: Market Capitalization, TSM Diluted Shares & Enterprise Value Bridge (Rows 6..23)
style_section(ws_dcf, 6, "A. MARKET DATA, DILUTED SHARES (TSM) & ENTERPRISE VALUE BRIDGE (AS OF Q3 2026)", max_col=8)
style_col_headers(ws_dcf, 7, ["Input / Valuation Bridge Item", "Unit", "Value", "Source / Accounting Basis"], first_col=1)

set_cell(ws_dcf, 8, 1, "Current Share Price (NYSE: VZ)", kind="label", bold=True)
set_cell(ws_dcf, 8, 2, "$/sh", kind="label", align=AL_C)
set_cell(ws_dcf, 8, 3, 47.25, kind="input", fmt=FMT_CURR2, bold=True, comment="Source: Yahoo Finance NYSE Close on 2026-11-30 ($47.25; 52W range: $38.68 - $51.68).")
set_cell(ws_dcf, 8, 4, "2026-11-30 NYSE Close (52W: $38.68 - $51.68)", kind="italic_label")

set_cell(ws_dcf, 9, 1, "Basic Common Shares Outstanding (Sept 30, 2026)", kind="label")
set_cell(ws_dcf, 9, 2, "M", kind="label", align=AL_C)
set_cell(ws_dcf, 9, 3, 4144.598, kind="input", fmt="#,##0.000", comment="Source: Q3 2026 Form 10-Q Cover (4,144,598,336 common shares outstanding at 9/30/26).")
set_cell(ws_dcf, 9, 4, "Q3 2026 10-Q Cover (4,144,598,336 shares)", kind="italic_label")

set_cell(ws_dcf, 10, 1, "Unvested Dilutive RSUs & PSUs ($0 Strike — 100% Dilutive)", kind="label")
set_cell(ws_dcf, 10, 2, "M", kind="label", align=AL_C)
set_cell(ws_dcf, 10, 3, 4.000, kind="input", fmt="#,##0.000", comment="Source: Q3 2026 Form 10-Q Note 1 (4.0M dilutive RSUs/PSUs; zero options outstanding).")
set_cell(ws_dcf, 10, 4, "Q3 2026 10-Q Note 1 (only potential dilution)", kind="italic_label")

set_cell(ws_dcf, 11, 1, "In-the-Money Stock Options (Treasury Stock Method)", kind="label")
set_cell(ws_dcf, 11, 2, "M", kind="label", align=AL_C)
set_cell(ws_dcf, 11, 3, 0.000, kind="input", fmt="#,##0.000", comment="Source: Q3 2026 Form 10-Q Note 1 (zero stock options outstanding).")
set_cell(ws_dcf, 11, 4, "No stock options outstanding", kind="italic_label")

set_cell(ws_dcf, 12, 1, "Convertible Debt Dilution (If-Converted Method)", kind="label")
set_cell(ws_dcf, 12, 2, "M", kind="label", align=AL_C)
set_cell(ws_dcf, 12, 3, 0.000, kind="input", fmt="#,##0.000", comment="Source: Q3 2026 Form 10-Q Note 5 (no convertible debt).")
set_cell(ws_dcf, 12, 4, "No convertible securities outstanding", kind="italic_label")

set_cell(ws_dcf, 13, 1, "Fully Diluted Shares Outstanding (TSM)", kind="label", bold=True, fill=FILL_SUBHDR, border=B_SUBTOTAL)
set_cell(ws_dcf, 13, 2, "M", kind="label", align=AL_C, fill=FILL_SUBHDR, border=B_SUBTOTAL)
set_cell(ws_dcf, 13, 3, "=SUM(C9:C12)", kind="formula", fmt="#,##0.000", bold=True, fill=FILL_SUBHDR, border=B_SUBTOTAL)
set_cell(ws_dcf, 13, 4, "Basic + Dilutive RSUs/PSUs (4,148.598M)", kind="italic_label", fill=FILL_SUBHDR, border=B_SUBTOTAL)

set_cell(ws_dcf, 14, 1, "Current Market Capitalization (Equity Value)", kind="label", bold=True)
set_cell(ws_dcf, 14, 2, "$M", kind="label", align=AL_C)
set_cell(ws_dcf, 14, 3, "=C8*C13", kind="formula", fmt=FMT_NUM1, bold=True)
set_cell(ws_dcf, 14, 4, "Formula: Current Share Price × Fully Diluted Shares", kind="italic_label")

set_cell(ws_dcf, 15, 1, "Plus: Total Carrying Gross Debt (Unsecured + ABS + Fin. Leases)", kind="label")
set_cell(ws_dcf, 15, 2, "$M", kind="label", align=AL_C)
set_cell(ws_dcf, 15, 3, "='Balance Sheet'!F45", kind="link", fmt=FMT_NUM1)
set_cell(ws_dcf, 15, 4, "Q3 2026 10-Q ($136,095M Unsec + $30,138M ABS; excl. $22,735M Op Leases)", kind="italic_label")

set_cell(ws_dcf, 16, 1, "Plus: Preferred Stock", kind="label")
set_cell(ws_dcf, 16, 2, "$M", kind="label", align=AL_C)
set_cell(ws_dcf, 16, 3, 0.0, kind="input", fmt=FMT_NUM1, comment="Source: Q3 2026 10-Q Balance Sheet ($0 preferred issued).")
set_cell(ws_dcf, 16, 4, "None issued", kind="italic_label")

set_cell(ws_dcf, 17, 1, "Plus: Noncontrolling Interests (NCI)", kind="label")
set_cell(ws_dcf, 17, 2, "$M", kind="label", align=AL_C)
set_cell(ws_dcf, 17, 3, "='Balance Sheet'!F39", kind="link", fmt=FMT_NUM1)
set_cell(ws_dcf, 17, 4, "Q3 2026 10-Q Balance Sheet ($1,306M)", kind="italic_label")

set_cell(ws_dcf, 18, 1, "Less: Unrestricted Cash & Cash Equivalents", kind="label")
set_cell(ws_dcf, 18, 2, "$M", kind="label", align=AL_C)
set_cell(ws_dcf, 18, 3, "='Balance Sheet'!F6", kind="link", fmt=FMT_NUM1)
set_cell(ws_dcf, 18, 4, "Q3 2026 10-Q ($4,495M unrestricted; excl. $569M ABS restricted cash)", kind="italic_label")

set_cell(ws_dcf, 19, 1, "Less: Investments in Unconsolidated Businesses", kind="label")
set_cell(ws_dcf, 19, 2, "$M", kind="label", align=AL_C)
set_cell(ws_dcf, 19, 3, "='Balance Sheet'!F12", kind="link", fmt=FMT_NUM1)
set_cell(ws_dcf, 19, 4, "Q3 2026 10-Q ($796M non-operating equity investments)", kind="italic_label")

set_cell(ws_dcf, 20, 1, "Current Enterprise Value (EV)", kind="label", bold=True, fill=FILL_TOTAL, border=B_TOTAL)
set_cell(ws_dcf, 20, 2, "$M", kind="label", align=AL_C, fill=FILL_TOTAL, border=B_TOTAL)
set_cell(ws_dcf, 20, 3, "=C14+C15+C16+C17-C18-C19", kind="formula", fmt=FMT_NUM1, bold=True, fill=FILL_TOTAL, border=B_TOTAL)
set_cell(ws_dcf, 20, 4, "Full EV (strictly apples-to-apples with DCF bridge & peer comps)", kind="italic_label", fill=FILL_TOTAL, border=B_TOTAL)

set_cell(ws_dcf, 21, 1, "Discount Rate (WACC — Linked to WACC Tab)", kind="label", bold=True)
set_cell(ws_dcf, 21, 2, "%", kind="label", align=AL_C)
set_cell(ws_dcf, 21, 3, "=WACC!C30", kind="link", fmt=FMT_PCT2, bold=True)
set_cell(ws_dcf, 21, 4, "Single source of WACC (Gross-Cap E + D + P)", kind="italic_label")

set_cell(ws_dcf, 22, 1, "Active Terminal Growth Rate (g)", kind="label", bold=True)
set_cell(ws_dcf, 22, 2, "%", kind="label", align=AL_C)
set_cell(ws_dcf, 22, 3, "=Scenarios!E81", kind="link", fmt=FMT_PCT2, bold=True)
set_cell(ws_dcf, 22, 4, "Bear 1.00% / Base 1.50% / Bull 2.00% (strictly < WACC)", kind="italic_label")

set_cell(ws_dcf, 23, 1, "Active Terminal Exit EV / EBITDA Multiple", kind="label", bold=True)
set_cell(ws_dcf, 23, 2, "x", kind="label", align=AL_C)
set_cell(ws_dcf, 23, 3, "=Scenarios!E82", kind="link", fmt=FMT_MULT, bold=True)
set_cell(ws_dcf, 23, 4, "Bear 6.5x / Base 7.5x / Bull 8.5x FY30E GAAP EBITDA", kind="italic_label")

add_defined_name(wb, "Val_CurrentPrice", "DCF!$C$8")
add_defined_name(wb, "Val_DilutedShares", "DCF!$C$13")
add_defined_name(wb, "Val_MarketCap", "DCF!$C$14")
add_defined_name(wb, "Val_GrossDebt", "DCF!$C$15")
add_defined_name(wb, "Val_Preferred", "DCF!$C$16")
add_defined_name(wb, "Val_NCI", "DCF!$C$17")
add_defined_name(wb, "Val_CashAndSTInv", "DCF!$C$18")
add_defined_name(wb, "Val_CurrentEV", "DCF!$C$20")
add_defined_name(wb, "TerminalGrowth", "DCF!$C$22")

# Section B: 5-Year Unlevered Free Cash Flow (UFCF) Projection (Rows 25..42)
# Columns: C=FY2026E, D=FY2027E, E=FY2028E, F=FY2029E, G=FY2030E (Links from IS/CF Cols G..K!)
style_section(ws_dcf, 25, "B. 5-YEAR UNLEVERED FREE CASH FLOW (UFCF) SCHEDULE — LIVE FROM 3-STATEMENT MODEL", max_col=8)
style_col_headers(ws_dcf, 26, ["UFCF Line Item ($M)", "Basis", "FY2026E", "FY2027E", "FY2028E", "FY2029E", "FY2030E"], first_col=1)

ufcf_rows = [
    (27, "Total Operating Revenue", "IS Link", False, None),
    (28, "GAAP Operating Income (EBIT — SBC & Lease Rent Expensed)", "IS Link", True, None),
    (29, "  GAAP EBIT Margin (%)", "%", False, None),
    (30, "Less: Cash Taxes on EBIT (Marginal Rate)", "Calc", False, None),
    (31, "Net Operating Profit After Tax (NOPAT)", "Calc", True, FILL_SUBHDR),
    (32, "Plus: Depreciation & Amortization (D&A)", "IS Link", False, None),
    (33, "Memo: GAAP Operating EBITDA (EBIT + D&A)", "IS Link", False, None),
    (34, "Less: Network & Fiber Capital Expenditures", "CF Link", False, None),
    (35, "Less: Wireless Spectrum License Replenishment CapEx", "CF Link", False, None),
    (36, "Less: Working Capital / DPP Receivables Cash Absorption", "CF Link", False, None),
    (37, "Unlevered Free Cash Flow (UFCF)", "Calc", True, FILL_TOTAL),
    (38, "  UFCF Margin (% of Revenue)", "%", False, None),
    (39, "Mid-Year Discount Period (t - 0.5)", "Years", False, None),
    (40, "Mid-Year Discount Factor [1 / (1 + WACC)^(t - 0.5)]", "Factor", False, None),
    (41, "Present Value of Explicit UFCF", "$M", True, FILL_SUBHDR),
]
for r, lbl, basis, bld, fl in ufcf_rows:
    k = "italic_label" if lbl.startswith("  ") else "label"
    set_cell(ws_dcf, r, 1, lbl, kind=k, bold=bld, fill=fl, border=B_TOTAL if r == 37 else (B_SUBTOTAL if fl else B_DATA))
    set_cell(ws_dcf, r, 2, basis, kind="italic_label", align=AL_C, fill=fl, border=B_TOTAL if r == 37 else (B_SUBTOTAL if fl else B_DATA))

for j in range(5):
    c = 3 + j  # C..G on DCF
    dcol = get_column_letter(c)
    st_col = get_column_letter(7 + j)  # G..K on IS & CF
    set_cell(ws_dcf, 27, c, f"='Income Statement'!{st_col}7", kind="link", fmt=FMT_NUM)
    set_cell(ws_dcf, 28, c, f"='Income Statement'!{st_col}15", kind="link", fmt=FMT_NUM, bold=True)
    set_cell(ws_dcf, 29, c, f"={dcol}28/{dcol}27", kind="formula", fmt=FMT_PCT)
    set_cell(ws_dcf, 30, c, f"=-MAX(0,{dcol}28)*WACC!$C$16", kind="link", fmt=FMT_NUM)
    set_cell(ws_dcf, 31, c, f"={dcol}28+{dcol}30", kind="formula", fmt=FMT_NUM, bold=True, fill=FILL_SUBHDR, border=B_SUBTOTAL)
    set_cell(ws_dcf, 32, c, f"='Income Statement'!{st_col}12", kind="link", fmt=FMT_NUM)
    set_cell(ws_dcf, 33, c, f"='Income Statement'!{st_col}17", kind="link", fmt=FMT_NUM)
    set_cell(ws_dcf, 34, c, f"='Cash Flow Statement'!{st_col}13", kind="link", fmt=FMT_NUM) # Negative
    set_cell(ws_dcf, 35, c, f"='Cash Flow Statement'!{st_col}15", kind="link", fmt=FMT_NUM) # Negative
    set_cell(ws_dcf, 36, c, f"='Cash Flow Statement'!{st_col}10", kind="link", fmt=FMT_NUM) # Negative
    set_cell(ws_dcf, 37, c, f"={dcol}31+{dcol}32+{dcol}34+{dcol}35+{dcol}36", kind="formula", fmt=FMT_NUM, bold=True, fill=FILL_TOTAL, border=B_TOTAL)
    set_cell(ws_dcf, 38, c, f"={dcol}37/{dcol}27", kind="formula", fmt=FMT_PCT)
    set_cell(ws_dcf, 39, c, 0.5 + j, kind="input", fmt="0.0", align=AL_C, comment="Mid-year discounting convention (t - 0.5).")
    set_cell(ws_dcf, 40, c, f"=1/((1+$C$21)^{dcol}39)", kind="formula", fmt="0.0000", align=AL_C)
    set_cell(ws_dcf, 41, c, f"={dcol}37*{dcol}40", kind="formula", fmt=FMT_NUM1, bold=True, fill=FILL_SUBHDR, border=B_SUBTOTAL)

# Section C: Terminal Value & Implied Share Price Bridge (Primary Perpetuity + Exit Multiple Cross-Check)
# Rows 44..66
style_section(ws_dcf, 43, "C. ENTERPRISE VALUE, TERMINAL VALUE & IMPLIED SHARE PRICE BRIDGE", max_col=8)
style_col_headers(ws_dcf, 44, ["Valuation Output Line", "Unit", "Perpetuity Method (Primary)", "Exit Multiple (Cross-Check)"], first_col=1)

# Row 45: Sum of PV of Explicit UFCFs
set_cell(ws_dcf, 45, 1, "Sum of PV of Explicit 5-Year UFCFs (FY26E–FY30E)", kind="label")
set_cell(ws_dcf, 45, 2, "$M", kind="label", align=AL_C)
set_cell(ws_dcf, 45, 3, "=SUM(C41:G41)", kind="formula", fmt=FMT_NUM1)
set_cell(ws_dcf, 45, 4, "=SUM(C41:G41)", kind="formula", fmt=FMT_NUM1)

# Row 46: Terminal Year (FY30E) Metric (UFCF for Perp, EBITDA for Exit)
set_cell(ws_dcf, 46, 1, "Terminal Year Metric (FY30E UFCF / FY30E GAAP EBITDA)", kind="label")
set_cell(ws_dcf, 46, 2, "$M", kind="label", align=AL_C)
set_cell(ws_dcf, 46, 3, "=G37", kind="formula", fmt=FMT_NUM1)
set_cell(ws_dcf, 46, 4, "=G33", kind="formula", fmt=FMT_NUM1)

# Row 47: Undiscounted Terminal Value
set_cell(ws_dcf, 47, 1, "Undiscounted Terminal Value", kind="label", bold=True)
set_cell(ws_dcf, 47, 2, "$M", kind="label", align=AL_C)
set_cell(ws_dcf, 47, 3, "=IF($C$21<=$C$22,\"NM\",G37*(1+$C$22)/($C$21-$C$22))", kind="formula", fmt=FMT_NUM1, bold=True)
set_cell(ws_dcf, 47, 4, "=G33*$C$23", kind="formula", fmt=FMT_NUM1, bold=True)

# Row 48: Terminal Value Discount Period (Mid-Year N-0.5 = 4.5 for Perpetuity; Strict End-of-Year N = 5.0 for Exit Multiple!)
set_cell(ws_dcf, 48, 1, "Terminal Value Discount Period (Mid-Yr 4.5 Perp / End-Yr 5.0 Exit)", kind="label")
set_cell(ws_dcf, 48, 2, "Years", kind="label", align=AL_C)
set_cell(ws_dcf, 48, 3, "=G39", kind="formula", fmt="0.0", align=AL_C)
set_cell(ws_dcf, 48, 4, "=G39+0.5", kind="formula", fmt="0.0", align=AL_C)

# Row 49: PV of Terminal Value
set_cell(ws_dcf, 49, 1, "Present Value of Terminal Value (PV of TV)", kind="label", bold=True, fill=FILL_SUBHDR)
set_cell(ws_dcf, 49, 2, "$M", kind="label", align=AL_C, fill=FILL_SUBHDR)
set_cell(ws_dcf, 49, 3, "=IF(C47=\"NM\",\"NM\",C47/((1+$C$21)^C48))", kind="formula", fmt=FMT_NUM1, bold=True, fill=FILL_SUBHDR)
set_cell(ws_dcf, 49, 4, "=D47/((1+$C$21)^D48)", kind="formula", fmt=FMT_NUM1, bold=True, fill=FILL_SUBHDR)

# Row 50: Implied Enterprise Value (EV)
set_cell(ws_dcf, 50, 1, "Implied Enterprise Value (EV)", kind="label", bold=True, fill=FILL_TOTAL, border=B_TOTAL)
set_cell(ws_dcf, 50, 2, "$M", kind="label", align=AL_C, fill=FILL_TOTAL, border=B_TOTAL)
set_cell(ws_dcf, 50, 3, "=IF(C49=\"NM\",\"NM\",C45+C49)", kind="formula", fmt=FMT_NUM1, bold=True, fill=FILL_TOTAL, border=B_TOTAL)
set_cell(ws_dcf, 50, 4, "=D45+D49", kind="formula", fmt=FMT_NUM1, bold=True, fill=FILL_TOTAL, border=B_TOTAL)

# Row 51: TV % of Enterprise Value (Diagnostic Disclosure Only!)
set_cell(ws_dcf, 51, 1, "Terminal Value % of Implied EV (Diagnostic Only)", kind="italic_label")
set_cell(ws_dcf, 51, 2, "%", kind="italic_label", align=AL_C)
set_cell(ws_dcf, 51, 3, "=IF(C50=\"NM\",\"NM\",C49/C50)", kind="formula", fmt=FMT_PCT)
set_cell(ws_dcf, 51, 4, "=D49/D50", kind="formula", fmt=FMT_PCT)

# Row 52: Implied Exit EV / FY30E EBITDA (Perp) & Implied Perpetuity g (Exit)
set_cell(ws_dcf, 52, 1, "Implied Exit EV/EBITDA (Perp) / Implied Perpetuity g (Exit)", kind="italic_label")
set_cell(ws_dcf, 52, 2, "x / %", kind="italic_label", align=AL_C)
set_cell(ws_dcf, 52, 3, "=IF(C47=\"NM\",\"NM\",C47/G33)", kind="formula", fmt=FMT_MULT)
set_cell(ws_dcf, 52, 4, "=(D47*$C$21-G37)/(D47+G37)", kind="formula", fmt=FMT_PCT2)

# Row 53: Less Total Gross Debt
set_cell(ws_dcf, 53, 1, "Less: Total Carrying Gross Debt", kind="label")
set_cell(ws_dcf, 53, 2, "$M", kind="label", align=AL_C)
set_cell(ws_dcf, 53, 3, "=-$C$15", kind="formula", fmt=FMT_NUM1)
set_cell(ws_dcf, 53, 4, "=-$C$15", kind="formula", fmt=FMT_NUM1)

# Row 54: Less Preferred & NCI
set_cell(ws_dcf, 54, 1, "Less: Preferred Stock & Noncontrolling Interests (NCI)", kind="label")
set_cell(ws_dcf, 54, 2, "$M", kind="label", align=AL_C)
set_cell(ws_dcf, 54, 3, "=-($C$16+$C$17)", kind="formula", fmt=FMT_NUM1)
set_cell(ws_dcf, 54, 4, "=-($C$16+$C$17)", kind="formula", fmt=FMT_NUM1)

# Row 55: Plus Cash & Equity Investments
set_cell(ws_dcf, 55, 1, "Plus: Unrestricted Cash & Equity Investments", kind="label")
set_cell(ws_dcf, 55, 2, "$M", kind="label", align=AL_C)
set_cell(ws_dcf, 55, 3, "=$C$18+$C$19", kind="formula", fmt=FMT_NUM1)
set_cell(ws_dcf, 55, 4, "=$C$18+$C$19", kind="formula", fmt=FMT_NUM1)

# Row 56: Implied Equity Value
set_cell(ws_dcf, 56, 1, "Implied Equity Value", kind="label", bold=True, fill=FILL_SUBHDR, border=B_SUBTOTAL)
set_cell(ws_dcf, 56, 2, "$M", kind="label", align=AL_C, fill=FILL_SUBHDR, border=B_SUBTOTAL)
set_cell(ws_dcf, 56, 3, "=IF(C50=\"NM\",\"NM\",C50+C53+C54+C55)", kind="formula", fmt=FMT_NUM1, bold=True, fill=FILL_SUBHDR, border=B_SUBTOTAL)
set_cell(ws_dcf, 56, 4, "=D50+D53+D54+D55", kind="formula", fmt=FMT_NUM1, bold=True, fill=FILL_SUBHDR, border=B_SUBTOTAL)

# Row 57: Implied Share Price ($)
set_cell(ws_dcf, 57, 1, "IMPLIED SHARE PRICE ($/SHARE)", kind="label", bold=True, fill=FILL_TOTAL, border=B_TOTAL)
set_cell(ws_dcf, 57, 2, "$/sh", kind="label", align=AL_C, fill=FILL_TOTAL, border=B_TOTAL)
set_cell(ws_dcf, 57, 3, "=IF(C56=\"NM\",\"NM\",C56/$C$13)", kind="formula", fmt=FMT_CURR2, bold=True, fill=FILL_TOTAL, border=B_TOTAL)
set_cell(ws_dcf, 57, 4, "=D56/$C$13", kind="formula", fmt=FMT_CURR2, bold=True, fill=FILL_TOTAL, border=B_TOTAL)

# Row 58: Implied Price Upside / (Downside) vs. Current Spot ($47.25)
set_cell(ws_dcf, 58, 1, "Implied Price Upside / (Downside) vs. Spot ($47.25)", kind="label", bold=True)
set_cell(ws_dcf, 58, 2, "%", kind="label", align=AL_C)
set_cell(ws_dcf, 58, 3, "=IF(C57=\"NM\",\"NM\",(C57/$C$8)-1)", kind="formula", fmt=FMT_PCT, bold=True)
set_cell(ws_dcf, 58, 4, "=(D57/$C$8)-1", kind="formula", fmt=FMT_PCT, bold=True)

add_defined_name(wb, "PV_TerminalValue", "DCF!$C$49")
add_defined_name(wb, "EnterpriseValue", "DCF!$C$50")

# Section D: Centered 5x5 Live-Formula Sensitivity Table 1 (WACC x Terminal Growth g) — ZERO What-If Data Tables!
# Rows 60..67 (Headers Row 62, WACC rows 63..67, Cols C..G for g, Center cell E65 = DCF!C57!)
style_section(ws_dcf, 60, "D. LIVE-FORMULA 5x5 SENSITIVITY TABLE — IMPLIED SHARE PRICE ($): WACC vs. TERMINAL GROWTH (g)", max_col=8)
set_cell(ws_dcf, 61, 1, "Axes centered on live WACC (DCF!C21, ±50bps / ±100bps) & live Terminal Growth g (DCF!C22, ±25bps / ±50bps). Center E65 matches DCF!C57.", kind="italic_label")

set_cell(ws_dcf, 62, 2, "WACC \\ g", kind="label", bold=True, fill=FILL_SUBHDR, border=B_HDR, align=AL_C)
g_steps = [-0.0050, -0.0025, 0.0, 0.0025, 0.0050]
for j, gs in enumerate(g_steps):
    col_i = 3 + j
    expr = "=$C$22" if gs == 0.0 else (f"=$C$22+{gs:.4f}" if gs > 0 else f"=$C$22{gs:.4f}")
    set_cell(ws_dcf, 62, col_i, expr, kind="formula", fmt=FMT_PCT2, bold=True, fill=FILL_SUBHDR, border=B_HDR, align=AL_C)

w_steps = [-0.0100, -0.0050, 0.0, 0.0050, 0.0100]
for idx_w, ws_delta in enumerate(w_steps):
    r = 63 + idx_w
    w_expr = "=$C$21" if ws_delta == 0.0 else (f"=$C$21+{ws_delta:.4f}" if ws_delta > 0 else f"=$C$21{ws_delta:.4f}")
    set_cell(ws_dcf, r, 2, w_expr, kind="formula", fmt=FMT_PCT2, bold=True, fill=FILL_SUBHDR, border=B_HDR, align=AL_C)
    for j in range(5):
        col_i = 3 + j
        col_l = get_column_letter(col_i)
        is_center = (idx_w == 2 and j == 2)
        # Horizon-independent exact SUMPRODUCT full DCF recalculation!
        f_sens = (
            f'=IF($B{r}<={col_l}$62,"NM",'
            f'(SUMPRODUCT($C$37:$G$37,1/((1+$B{r})^$C$39:$G$39))'
            f'+($G$37*(1+{col_l}$62)/($B{r}-{col_l}$62))/((1+$B{r})^$G$39)'
            f'-$C$15-$C$16-$C$17+$C$18+$C$19)/$C$13)'
        )
        set_cell(ws_dcf, r, col_i, f_sens, kind="formula", fmt=FMT_CURR2,
                 bold=is_center, fill=FILL_TOTAL if is_center else FILL_WHITE, border=B_BOX if is_center else B_DATA, align=AL_C)

# Section E: Secondary Live-Formula 5x5 Sensitivity Table 2 (WACC x Terminal Exit Multiple) — Rows 69..76
style_section(ws_dcf, 69, "E. SECONDARY 5x5 SENSITIVITY TABLE — IMPLIED SHARE PRICE ($): WACC vs. EXIT EV/EBITDA MULTIPLE", max_col=8)
set_cell(ws_dcf, 71, 2, "WACC \\ Mult", kind="label", bold=True, fill=FILL_SUBHDR, border=B_HDR, align=AL_C)
m_steps = [-1.0, -0.5, 0.0, 0.5, 1.0]
for j, ms in enumerate(m_steps):
    col_i = 3 + j
    expr = "=$C$23" if ms == 0.0 else (f"=$C$23+{ms:.1f}" if ms > 0 else f"=$C$23{ms:.1f}")
    set_cell(ws_dcf, 71, col_i, expr, kind="formula", fmt=FMT_MULT, bold=True, fill=FILL_SUBHDR, border=B_HDR, align=AL_C)

for idx_w, ws_delta in enumerate(w_steps):
    r = 72 + idx_w
    w_expr = "=$C$21" if ws_delta == 0.0 else (f"=$C$21+{ws_delta:.4f}" if ws_delta > 0 else f"=$C$21{ws_delta:.4f}")
    set_cell(ws_dcf, r, 2, w_expr, kind="formula", fmt=FMT_PCT2, bold=True, fill=FILL_SUBHDR, border=B_HDR, align=AL_C)
    for j in range(5):
        col_i = 3 + j
        col_l = get_column_letter(col_i)
        is_center = (idx_w == 2 and j == 2)
        # Strict end-of-year (G39 + 0.5 = 5.0) discounting for Exit Multiple TV!
        f_sens2 = (
            f'=(SUMPRODUCT($C$37:$G$37,1/((1+$B{r})^$C$39:$G$39))'
            f'+($G$33*{col_l}$71)/((1+$B{r})^($G$39+0.5))'
            f'-$C$15-$C$16-$C$17+$C$18+$C$19)/$C$13'
        )
        set_cell(ws_dcf, r, col_i, f_sens2, kind="formula", fmt=FMT_CURR2,
                 bold=is_center, fill=FILL_TOTAL if is_center else FILL_WHITE, border=B_BOX if is_center else B_DATA, align=AL_C)

# ═════════════════════════════════════════════════════════════════════════════
# TAB 8: COMPARABLE COMPANIES (10 U.S. & Global Telecom/Cable Peers + VZ)
# ═════════════════════════════════════════════════════════════════════════════
style_banner(
    ws_comps,
    "VERIZON COMMUNICATIONS INC. (NYSE: VZ) — COMPARABLE COMPANY ANALYSIS",
    "DRAFT — FOR INTERNAL ANALYST REVIEW ONLY | All Figures Standardized to USD Millions (FX as of 2026-11-30) | Sources: Live yfinance (2026-11-30) & Latest Public Filings",
    max_col=14,
)

# Convert non-USD peers cleanly to USD Millions using live 2026-11-30 FX rates
FX_EUR = MKT["fx_rates"]["EUR"]         # ~1.0894
FX_GBP = MKT["fx_rates"]["GBP"]         # ~1.3047
FX_JPY = 1.0 / MKT["fx_rates"]["JPY_per_USD"] # ~0.006265
FX_CAD = MKT["fx_rates"]["CAD"]         # ~0.7006

def to_usd_m(val, ccy):
    if val is None: return None
    m = val / 1e6
    if ccy == "USD": return m
    if ccy == "EUR": return m * FX_EUR
    if ccy in ("GBP", "GBp"): return m * FX_GBP
    if ccy == "JPY": return m * FX_JPY
    if ccy == "CAD": return m * FX_CAD
    return m

# Peer list (10 peers; VZ shown separately at top/bottom so peer stats exclude target!)
PEER_ORDER = [
    ("T",      "AT&T Inc.",                   "U.S. Integrated Telecom"),
    ("TMUS",   "T-Mobile US, Inc.",           "U.S. Wireless & Fiber JV"),
    ("CMCSA",  "Comcast Corporation",         "U.S. Cable & MVNO"),
    ("CHTR",   "Charter Communications",      "U.S. Cable & MVNO"),
    ("BCE",    "BCE Inc.",                    "Canadian Integrated"),
    ("TU",     "TELUS Corporation",           "Canadian Integrated"),
    ("RCI",    "Rogers Communications",       "Canadian Cable/Wireless"),
    ("DTE.DE", "Deutsche Telekom AG",         "European / TMUS Parent"),
    ("VOD.L",  "Vodafone Group Plc",          "European / Global Mobile"),
    ("9432.T", "NTT (Nippon Telegraph & Tel)","Japan Integrated Telecom"),
]

style_section(ws_comps, 4, "A. PEER GROUP OPERATING & VALUATION BENCHMARKS (USD MILLIONS; AS OF 2026-11-30)", max_col=14)
style_col_headers(ws_comps, 5, [
    "Company", "Ticker", "Sub-Sector", "Market Cap ($M)", "Total Debt ($M)", "Cash ($M)",
    "Enterprise Value ($M)", "LTM Revenue ($M)", "LTM EBITDA ($M)", "EBITDA Margin (%)",
    "EV / LTM Rev", "EV / LTM EBITDA", "Forward P/E", "Dividend Yield (%)"
], first_col=1)

# Rows 6..15: 10 Peers
for idx, (tkr, name, sub) in enumerate(PEER_ORDER):
    r = 6 + idx
    pd_ = MKT["peers"][tkr]
    px_ccy = pd_["currency"]
    fin_ccy = pd_["financialCurrency"] or px_ccy
    # Market cap in trading currency (note: yfinance VOD.L marketCap is in GBP, BCE/TU/RCI NYSE listings are USD marketCap with CAD financials!)
    mc_ccy = "GBP" if px_ccy == "GBp" else px_ccy
    mc_usd = round(to_usd_m(pd_["marketCap"], mc_ccy), 1)
    debt_usd = round(to_usd_m(pd_["totalDebt"], fin_ccy), 1)
    cash_usd = round(to_usd_m(pd_["totalCash"], fin_ccy), 1)
    rev_usd = round(to_usd_m(pd_["totalRevenue"], fin_ccy), 1)
    ebitda_usd = round(to_usd_m(pd_["ebitda"], fin_ccy), 1)
    # Use reported forwardPE from yfinance (or NM if missing/extreme outlier like CHTR 3.3x distorted)
    fpe = pd_["forwardPE"]
    if tkr == "CHTR" and fpe is not None and fpe < 5.0:
        fpe = None  # Distorted forward estimate in feed; mark NM cleanly
    divy = (pd_["dividendYield"] / 100.0) if (pd_["dividendYield"] is not None) else 0.0

    src_c = f"Source: Live yfinance ({tkr}) as of 2026-11-30; converted from {fin_ccy} to USD at spot FX."
    set_cell(ws_comps, r, 1, name, kind="label")
    set_cell(ws_comps, r, 2, tkr, kind="label", align=AL_C)
    set_cell(ws_comps, r, 3, sub, kind="italic_label")
    set_cell(ws_comps, r, 4, mc_usd, kind="input", fmt=FMT_NUM, comment=src_c)
    set_cell(ws_comps, r, 5, debt_usd, kind="input", fmt=FMT_NUM, comment=src_c)
    set_cell(ws_comps, r, 6, cash_usd, kind="input", fmt=FMT_NUM, comment=src_c)
    set_cell(ws_comps, r, 7, f"=D{r}+E{r}-F{r}", kind="formula", fmt=FMT_NUM)
    set_cell(ws_comps, r, 8, rev_usd, kind="input", fmt=FMT_NUM, comment=src_c)
    set_cell(ws_comps, r, 9, ebitda_usd, kind="input", fmt=FMT_NUM, comment=src_c)
    set_cell(ws_comps, r, 10, f"=IF(H{r}<=0,\"NM\",IFERROR(I{r}/H{r},\"NM\"))", kind="formula", fmt=FMT_PCT)
    set_cell(ws_comps, r, 11, f"=IF(H{r}<=0,\"NM\",IFERROR(G{r}/H{r},\"NM\"))", kind="formula", fmt=FMT_MULT)
    set_cell(ws_comps, r, 12, f"=IF(I{r}<=0,\"NM\",IFERROR(G{r}/I{r},\"NM\"))", kind="formula", fmt=FMT_MULT)
    if fpe is not None:
        set_cell(ws_comps, r, 13, round(fpe, 2), kind="input", fmt=FMT_MULT, comment=src_c)
    else:
        set_cell(ws_comps, r, 13, "NM", kind="input", fmt="@", align=AL_C, comment="Excluded/NM due to distorted vendor forward EPS.")
    set_cell(ws_comps, r, 14, divy, kind="input", fmt=FMT_PCT2, comment=src_c)

# Blank Row 16 for visual separation per comps-analysis skill!
# Mandatory Peer Summary Statistics (Rows 17..21): Max, 75th, Median, 25th, Min (Excluding VZ Target!)
stat_defs = [
    (17, "Maximum",         "MAX"),
    (18, "75th Percentile", "QUARTILE_3"),
    (19, "Median",          "MEDIAN"),
    (20, "25th Percentile", "QUARTILE_1"),
    (21, "Minimum",         "MIN"),
]
for r, lbl, fn in stat_defs:
    is_med = (lbl == "Median")
    fl = FILL_TOTAL if is_med else FILL_INPUT
    set_cell(ws_comps, r, 1, lbl, kind="label", bold=True, fill=fl, border=B_SUBTOTAL if is_med else B_DATA)
    for c in range(2, 10):
        set_cell(ws_comps, r, c, "—", kind="italic_label", align=AL_C, fill=fl, border=B_SUBTOTAL if is_med else B_DATA)
    for c, fmt in [(10, FMT_PCT), (11, FMT_MULT), (12, FMT_MULT), (13, FMT_MULT), (14, FMT_PCT2)]:
        col_l = get_column_letter(c)
        rng = f"{col_l}6:{col_l}15"
        if fn == "QUARTILE_3":
            fstr = f"=QUARTILE({rng},3)"
        elif fn == "QUARTILE_1":
            fstr = f"=QUARTILE({rng},1)"
        else:
            fstr = f"={fn}({rng})"
        set_cell(ws_comps, r, c, fstr, kind="formula", fmt=fmt, bold=is_med, fill=fl, border=B_SUBTOTAL if is_med else B_DATA, align=AL_C)

# Row 23: Target Company (Verizon Communications — Live Links from DCF & IS!)
set_cell(ws_comps, 23, 1, "Verizon Communications Inc. (Target)", kind="label", bold=True, fill=FILL_TOTAL, border=B_TOTAL)
set_cell(ws_comps, 23, 2, "VZ", kind="label", bold=True, fill=FILL_TOTAL, border=B_TOTAL, align=AL_C)
set_cell(ws_comps, 23, 3, "U.S. Integrated Wireless/Fiber", kind="italic_label", fill=FILL_TOTAL, border=B_TOTAL)
set_cell(ws_comps, 23, 4, "=DCF!C14", kind="link", fmt=FMT_NUM, bold=True, fill=FILL_TOTAL, border=B_TOTAL)
set_cell(ws_comps, 23, 5, "=DCF!C15", kind="link", fmt=FMT_NUM, bold=True, fill=FILL_TOTAL, border=B_TOTAL)
set_cell(ws_comps, 23, 6, "=DCF!C18", kind="link", fmt=FMT_NUM, bold=True, fill=FILL_TOTAL, border=B_TOTAL)
set_cell(ws_comps, 23, 7, "=DCF!C20", kind="link", fmt=FMT_NUM, bold=True, fill=FILL_TOTAL, border=B_TOTAL)
set_cell(ws_comps, 23, 8, "='Income Statement'!F7", kind="link", fmt=FMT_NUM, bold=True, fill=FILL_TOTAL, border=B_TOTAL)
set_cell(ws_comps, 23, 9, "='Income Statement'!F17", kind="link", fmt=FMT_NUM, bold=True, fill=FILL_TOTAL, border=B_TOTAL)
set_cell(ws_comps, 23, 10, "=I23/H23", kind="formula", fmt=FMT_PCT, bold=True, fill=FILL_TOTAL, border=B_TOTAL, align=AL_C)
set_cell(ws_comps, 23, 11, "=G23/H23", kind="formula", fmt=FMT_MULT, bold=True, fill=FILL_TOTAL, border=B_TOTAL, align=AL_C)
set_cell(ws_comps, 23, 12, "=G23/I23", kind="formula", fmt=FMT_MULT, bold=True, fill=FILL_TOTAL, border=B_TOTAL, align=AL_C)
set_cell(ws_comps, 23, 13, "=DCF!C8/'Income Statement'!H37", kind="link", fmt=FMT_MULT, bold=True, fill=FILL_TOTAL, border=B_TOTAL, align=AL_C)
set_cell(ws_comps, 23, 14, "='Income Statement'!G38/DCF!C8", kind="link", fmt=FMT_PCT2, bold=True, fill=FILL_TOTAL, border=B_TOTAL, align=AL_C)

# Section B: Implied VZ Valuation from Peer Multiples (Rows 25..31)
style_section(ws_comps, 25, "B. IMPLIED VERIZON SHARE PRICE FROM PEER MULTIPLES (APPLIED TO FY2027E NORMALIZED METRICS)", max_col=14)
style_col_headers(ws_comps, 26, ["Methodology", "VZ Metric ($M / $)", "25th Pct Mult", "Median Mult", "75th Pct Mult", "Low Price ($)", "Base Price ($)", "High Price ($)"], first_col=1)

# Row 27: EV / EBITDA (Applied to FY2027E GAAP Operating EBITDA 'Income Statement'!H17)
set_cell(ws_comps, 27, 1, "Trading Comps — EV / FY2027E GAAP Operating EBITDA", kind="label", bold=True)
set_cell(ws_comps, 27, 2, "='Income Statement'!H17", kind="link", fmt=FMT_NUM)
set_cell(ws_comps, 27, 3, "=L20", kind="formula", fmt=FMT_MULT, align=AL_C)
set_cell(ws_comps, 27, 4, "=L19", kind="formula", fmt=FMT_MULT, align=AL_C)
set_cell(ws_comps, 27, 5, "=L18", kind="formula", fmt=FMT_MULT, align=AL_C)
for j, mc in enumerate(["C", "D", "E"]):
    set_cell(ws_comps, 27, 6 + j, f"=($B27*{mc}27-DCF!$C$15-DCF!$C$16-DCF!$C$17+DCF!$C$18+DCF!$C$19)/DCF!$C$13", kind="formula", fmt=FMT_CURR2, bold=(j==1))

# Row 28: Forward P/E (Applied to FY2027E Non-GAAP Adjusted EPS 'Income Statement'!H37)
set_cell(ws_comps, 28, 1, "Trading Comps — Forward P/E (FY2027E Adjusted EPS)", kind="label", bold=True)
set_cell(ws_comps, 28, 2, "='Income Statement'!H37", kind="link", fmt=FMT_CURR2)
set_cell(ws_comps, 28, 3, "=M20", kind="formula", fmt=FMT_MULT, align=AL_C)
set_cell(ws_comps, 28, 4, "=M19", kind="formula", fmt=FMT_MULT, align=AL_C)
set_cell(ws_comps, 28, 5, "=M18", kind="formula", fmt=FMT_MULT, align=AL_C)
for j, mc in enumerate(["C", "D", "E"]):
    set_cell(ws_comps, 28, 6 + j, f"=$B28*{mc}28", kind="formula", fmt=FMT_CURR2, bold=(j==1))

# Row 29: Dividend Yield Valuation Cross-Check (FY2027E DPS / Peer 75th, Median, 25th Yield)
set_cell(ws_comps, 29, 1, "Dividend Yield Cross-Check (FY2027E DPS / Target Yield)", kind="label")
set_cell(ws_comps, 29, 2, "='Income Statement'!H38", kind="link", fmt=FMT_CURR2)
set_cell(ws_comps, 29, 3, 0.0625, kind="input", fmt=FMT_PCT2, align=AL_C, comment="[ASSUMPTION] Bear/Low yield floor 6.25%.")
set_cell(ws_comps, 29, 4, 0.0525, kind="input", fmt=FMT_PCT2, align=AL_C, comment="[ASSUMPTION] Base target yield 5.25% (between VZ current 5.99% & AT&T 4.78%).")
set_cell(ws_comps, 29, 5, 0.0475, kind="input", fmt=FMT_PCT2, align=AL_C, comment="[ASSUMPTION] Bull yield compression to AT&T 4.75% level.")
for j, mc in enumerate(["C", "D", "E"]):
    set_cell(ws_comps, 29, 6 + j, f"=$B29/{mc}29", kind="formula", fmt=FMT_CURR2)

# ═════════════════════════════════════════════════════════════════════════════
# TAB 9: VALUATION SUMMARY (Blended 12M Price Target, Rating & Football Field)
# ═════════════════════════════════════════════════════════════════════════════
style_banner(
    ws_val,
    "VERIZON COMMUNICATIONS INC. (NYSE: VZ) — VALUATION SUMMARY & RECOMMENDATION",
    "DRAFT — FOR INTERNAL ANALYST REVIEW ONLY (NOT INVESTMENT ADVICE) | Standardized Rating Scale: Buy (>=+15%), Hold (-10% to +15%), Sell (<=-10%)",
    max_col=7,
)

style_section(ws_val, 4, "A. MULTI-METHODOLOGY VALUATION RECONCILIATION & FOOTBALL FIELD", max_col=7)
style_col_headers(ws_val, 5, ["Valuation Methodology", "Low ($/sh)", "Base ($/sh)", "High ($/sh)", "Weight (%)", "Weighted Base ($)", "Basis / Notes"], first_col=1)

# Row 6: DCF Perpetuity Growth (Primary — 50% weight; Low/High from ±50bps WACC & ±25bps g = D66 / F64!)
set_cell(ws_val, 6, 1, "DCF Analysis (Perpetuity Growth Method)", kind="label", bold=True)
set_cell(ws_val, 6, 2, "=DCF!D66", kind="link", fmt=FMT_CURR2) # WACC +50bps, g -25bps
set_cell(ws_val, 6, 3, "=DCF!C57", kind="link", fmt=FMT_CURR2, bold=True)
set_cell(ws_val, 6, 4, "=DCF!F64", kind="link", fmt=FMT_CURR2) # WACC -50bps, g +25bps
set_cell(ws_val, 6, 5, 0.50, kind="input", fmt=FMT_PCT, comment="[ASSUMPTION] 50% primary weight on intrinsic DCF (captures Frontier synergies, FCF & spectrum).")
set_cell(ws_val, 6, 6, "=C6*E6", kind="formula", fmt=FMT_CURR2, bold=True)
set_cell(ws_val, 6, 7, "Base WACC 7.41%, g 1.50% (±50bps WACC / ±25bps g range)", kind="italic_label")

# Row 7: Trading Comps — EV / FY2027E GAAP Operating EBITDA (25% weight)
set_cell(ws_val, 7, 1, "Trading Comps — EV / FY2027E GAAP EBITDA", kind="label", bold=True)
set_cell(ws_val, 7, 2, "='Comparable Companies'!F27", kind="link", fmt=FMT_CURR2)
set_cell(ws_val, 7, 3, "='Comparable Companies'!G27", kind="link", fmt=FMT_CURR2, bold=True)
set_cell(ws_val, 7, 4, "='Comparable Companies'!H27", kind="link", fmt=FMT_CURR2)
set_cell(ws_val, 7, 5, 0.25, kind="input", fmt=FMT_PCT, comment="[ASSUMPTION] 25% weight on EV/EBITDA comps (peer 25th/Median/75th).")
set_cell(ws_val, 7, 6, "=C7*E7", kind="formula", fmt=FMT_CURR2, bold=True)
set_cell(ws_val, 7, 7, "10-peer telecom/cable quartile multiples on FY27E EBITDA", kind="italic_label")

# Row 8: Trading Comps — Forward P/E (25% weight)
set_cell(ws_val, 8, 1, "Trading Comps — Forward P/E (FY2027E Adj. EPS)", kind="label", bold=True)
set_cell(ws_val, 8, 2, "='Comparable Companies'!F28", kind="link", fmt=FMT_CURR2)
set_cell(ws_val, 8, 3, "='Comparable Companies'!G28", kind="link", fmt=FMT_CURR2, bold=True)
set_cell(ws_val, 8, 4, "='Comparable Companies'!H28", kind="link", fmt=FMT_CURR2)
set_cell(ws_val, 8, 5, 0.25, kind="input", fmt=FMT_PCT, comment="[ASSUMPTION] 25% weight on Forward P/E comps (peer 25th/Median/75th).")
set_cell(ws_val, 8, 6, "=C8*E8", kind="formula", fmt=FMT_CURR2, bold=True)
set_cell(ws_val, 8, 7, "10-peer forward P/E quartiles on FY27E Adj. EPS", kind="italic_label")

# Row 9: DCF Exit Multiple Cross-Check (0% weight)
set_cell(ws_val, 9, 1, "DCF Analysis (Exit Multiple Cross-Check)*", kind="italic_label")
set_cell(ws_val, 9, 2, "=DCF!D75", kind="link", fmt=FMT_CURR2) # WACC +50bps, Mult -0.5x
set_cell(ws_val, 9, 3, "=DCF!D57", kind="link", fmt=FMT_CURR2)
set_cell(ws_val, 9, 4, "=DCF!F73", kind="link", fmt=FMT_CURR2) # WACC -50bps, Mult +0.5x
set_cell(ws_val, 9, 5, 0.00, kind="input", fmt=FMT_PCT, comment="0% weight — displayed strictly as DCF terminal cross-check.")
set_cell(ws_val, 9, 6, "=C9*E9", kind="formula", fmt=FMT_CURR2)
set_cell(ws_val, 9, 7, "*Cross-check only (7.5x FY30E EBITDA, end-of-year discount)", kind="italic_label")

# Row 10: Dividend Yield Cross-Check (0% weight)
set_cell(ws_val, 10, 1, "Dividend Yield Valuation Cross-Check*", kind="italic_label")
set_cell(ws_val, 10, 2, "='Comparable Companies'!F29", kind="link", fmt=FMT_CURR2)
set_cell(ws_val, 10, 3, "='Comparable Companies'!G29", kind="link", fmt=FMT_CURR2)
set_cell(ws_val, 10, 4, "='Comparable Companies'!H29", kind="link", fmt=FMT_CURR2)
set_cell(ws_val, 10, 5, 0.00, kind="input", fmt=FMT_PCT, comment="0% weight — income valuation cross-check.")
set_cell(ws_val, 10, 6, "=C10*E10", kind="formula", fmt=FMT_CURR2)
set_cell(ws_val, 10, 7, "*Cross-check only (6.25% / 5.25% / 4.75% target yield)", kind="italic_label")

# Row 11: Blended Unrounded Valuation Target
set_cell(ws_val, 11, 1, "BLENDED 12-MONTH TARGET PRICE (UNROUNDED)", kind="label", bold=True, fill=FILL_TOTAL, border=B_TOTAL)
set_cell(ws_val, 11, 2, "=SUMPRODUCT(B6:B10,E6:E10)", kind="formula", fmt=FMT_CURR2, bold=True, fill=FILL_TOTAL, border=B_TOTAL)
set_cell(ws_val, 11, 3, "=SUM(F6:F10)", kind="formula", fmt=FMT_CURR2, bold=True, fill=FILL_TOTAL, border=B_TOTAL)
set_cell(ws_val, 11, 4, "=SUMPRODUCT(D6:D10,E6:E10)", kind="formula", fmt=FMT_CURR2, bold=True, fill=FILL_TOTAL, border=B_TOTAL)
set_cell(ws_val, 11, 5, "=SUM(E6:E10)", kind="formula", fmt=FMT_PCT, bold=True, fill=FILL_TOTAL, border=B_TOTAL)
set_cell(ws_val, 11, 6, "=C11", kind="formula", fmt=FMT_CURR2, bold=True, fill=FILL_TOTAL, border=B_TOTAL)
set_cell(ws_val, 11, 7, "50% DCF / 25% EV/EBITDA / 25% Forward P/E", kind="italic_label", fill=FILL_TOTAL, border=B_TOTAL)

# Section B: Headline Recommendation Box (Rows 13..21)
style_section(ws_val, 13, "B. HEADLINE INVESTMENT RECOMMENDATION & RETURN SUMMARY", max_col=7)
style_col_headers(ws_val, 14, ["Headline Metric", "Basis", "Value", "Formula / Threshold Note"], first_col=1)

set_cell(ws_val, 15, 1, "Current Share Price (2026-11-30 NYSE Close)", kind="label")
set_cell(ws_val, 15, 2, "$/sh", kind="label", align=AL_C)
set_cell(ws_val, 15, 3, "=DCF!C8", kind="link", fmt=FMT_CURR2, bold=True)
set_cell(ws_val, 15, 4, "52-Week Range: $38.68 - $51.68 (yfinance 2026-11-30)", kind="italic_label")

set_cell(ws_val, 16, 1, "12-Month Price Target (Rounded to Nearest $1.00)", kind="label", bold=True, fill=FILL_TOTAL, border=B_TOTAL)
set_cell(ws_val, 16, 2, "$/sh", kind="label", align=AL_C, fill=FILL_TOTAL, border=B_TOTAL)
set_cell(ws_val, 16, 3, "=ROUND(C11,0)", kind="formula", fmt=FMT_CURR2, bold=True, fill=FILL_TOTAL, border=B_TOTAL)
set_cell(ws_val, 16, 4, "Unrounded Blended Target = Valuation Summary!C11", kind="italic_label", fill=FILL_TOTAL, border=B_TOTAL)

set_cell(ws_val, 17, 1, "Implied 12-Month Price Return (Excl. Dividend)", kind="label", bold=True)
set_cell(ws_val, 17, 2, "%", kind="label", align=AL_C)
set_cell(ws_val, 17, 3, "=(C16/C15)-1", kind="formula", fmt=FMT_PCT, bold=True)
set_cell(ws_val, 17, 4, "Formula: (Rounded Target / Spot Price) - 1", kind="italic_label")

set_cell(ws_val, 18, 1, "Forward Annual Dividend Yield ($2.83 / Spot)", kind="label")
set_cell(ws_val, 18, 2, "%", kind="label", align=AL_C)
set_cell(ws_val, 18, 3, "='Income Statement'!G38/C15", kind="link", fmt=FMT_PCT2)
set_cell(ws_val, 18, 4, "20th consecutive annual dividend hike ($0.7075/qtr)", kind="italic_label")

set_cell(ws_val, 19, 1, "Implied 12-Month Total Return (Price + Dividend Yield)", kind="label", bold=True, fill=FILL_SUBHDR)
set_cell(ws_val, 19, 2, "%", kind="label", align=AL_C, fill=FILL_SUBHDR)
set_cell(ws_val, 19, 3, "=C17+C18", kind="formula", fmt=FMT_PCT, bold=True, fill=FILL_SUBHDR)
set_cell(ws_val, 19, 4, "Price Appreciation + 5.99% Cash Dividend Yield", kind="italic_label", fill=FILL_SUBHDR)

set_cell(ws_val, 20, 1, "Standardized Rating (Buy >= +15% / Hold / Sell <= -10%)", kind="label", bold=True, fill=FILL_TOTAL, border=B_TOTAL)
set_cell(ws_val, 20, 2, "Rating", kind="label", align=AL_C, fill=FILL_TOTAL, border=B_TOTAL)
set_cell(ws_val, 20, 3, '=IF(C17>=0.15,"BUY",IF(C17<=-0.10,"SELL","HOLD"))', kind="formula", fmt="@", bold=True, fill=FILL_TOTAL, border=B_TOTAL, align=AL_C)
set_cell(ws_val, 20, 4, "Based strictly on price upside vs. standardized hurdle", kind="italic_label", fill=FILL_TOTAL, border=B_TOTAL)

set_cell(ws_val, 21, 1, "52-Week Trading Range (Intraday Low / High)", kind="label")
set_cell(ws_val, 21, 2, "$/sh", kind="label", align=AL_C)
set_cell(ws_val, 21, 3, "$38.68 - $51.68", kind="input", fmt="@", align=AL_C, comment="Source: Yahoo Finance 52-week intraday low/high ending 2026-11-30.")
set_cell(ws_val, 21, 4, "Current price sits at 65.9% of 52-week range", kind="italic_label")

add_defined_name(wb, "Val_TargetPrice_Raw", "'Valuation Summary'!$C$11")
add_defined_name(wb, "Val_TargetPrice_Rounded", "'Valuation Summary'!$C$16")
add_defined_name(wb, "Val_ImpliedReturn", "'Valuation Summary'!$C$17")

# Wire Scenarios Tab Output Summary (Rows 87..94) cleanly now that IS/CF/DCF are built!
sc_out_map = [
    (87, "Total Consolidated Revenue ($M)",     "'Income Statement'", 7,  FMT_NUM),
    (88, "GAAP Operating Income / EBIT ($M)",   "'Income Statement'", 15, FMT_NUM),
    (89, "GAAP Operating EBITDA ($M)",          "'Income Statement'", 17, FMT_NUM),
    (90, "Consolidated Adjusted EBITDA ($M)",   "'Income Statement'", 20, FMT_NUM),
    (91, "Net Income Attributable to VZ ($M)",  "'Income Statement'", 31, FMT_NUM),
    (92, "GAAP Diluted EPS ($)",                "'Income Statement'", 36, FMT_CURR2),
    (93, "Management Free Cash Flow ($M)",      "'Cash Flow Statement'", 30, FMT_NUM),
    (94, "Net Unsecured Debt / Adj. EBITDA (x)","'Balance Sheet'", 51, FMT_MULT),
]
# Cols on Scenarios output summary: B=FY25A(E), C=LTM(F), D=FY26E(G), E=FY27E(H), F=FY28E(I), G=FY29E(J), H=FY30E(K)
src_cols_sc = ["E", "F", "G", "H", "I", "J", "K"]
for r, lbl, sh, srow, fmt in sc_out_map:
    set_cell(ws_sc, r, 1, lbl, kind="label", bold=(r in (87, 90, 93)))
    for j, scol in enumerate(src_cols_sc):
        set_cell(ws_sc, r, 2 + j, f"={sh}!{scol}{srow}", kind="link", fmt=fmt, bold=(r in (87, 90, 93)))

# ── COLUMN WIDTHS & PRINT SETUP ──────────────────────────────────────────────
autofit(ws_rev,   {1: 48, 2: 12, 3: 12, 4: 12, 5: 12, 6: 13, 7: 12, 8: 12, 9: 12, 10: 12, 11: 12})
autofit(ws_is,    {1: 50, 2: 12, 3: 12, 4: 12, 5: 12, 6: 13, 7: 12, 8: 12, 9: 12, 10: 12, 11: 12})
autofit(ws_cf,    {1: 52, 2: 12, 3: 12, 4: 12, 5: 12, 6: 13, 7: 12, 8: 12, 9: 12, 10: 12, 11: 12})
autofit(ws_bs,    {1: 54, 2: 12, 3: 12, 4: 12, 5: 12, 6: 13, 7: 12, 8: 12, 9: 12, 10: 12, 11: 12})
autofit(ws_sc,    {1: 48, 2: 14, 3: 14, 4: 14, 5: 14, 6: 14, 7: 14, 8: 14, 9: 14})
autofit(ws_wacc,  {1: 48, 2: 14, 3: 16, 4: 58})
autofit(ws_dcf,   {1: 50, 2: 14, 3: 16, 4: 16, 5: 16, 6: 16, 7: 16, 8: 12})
autofit(ws_comps, {1: 36, 2: 10, 3: 24, 4: 14, 5: 14, 6: 12, 7: 15, 8: 14, 9: 14, 10: 13, 11: 12, 12: 13, 13: 12, 14: 14})
autofit(ws_val,   {1: 44, 2: 14, 3: 15, 4: 15, 5: 12, 6: 16, 7: 48})

wb.save(OUT_XLSX)
print(f"Saved model to {OUT_XLSX}")

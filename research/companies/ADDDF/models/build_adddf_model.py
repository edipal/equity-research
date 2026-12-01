#!/usr/bin/env python3
"""Build integrated 9-tab IFRS financial & valuation model for adidas AG (XETRA: ADS.DE / OTCMKTS: ADDDF).

All figures in EUR millions except per-share data, share counts (millions), ratios, and USD parity outputs.
Follows institutional color coding, live Excel formulas only (zero What-If Data Tables),
gross-capitalization WACC (incl. IFRS 16 lease liabilities), mid-year UFCF & perpetuity TV discounting,
strict end-of-year exit-multiple TV discounting, and schema-locked Defined Names for verify_coverage.py.
"""

from __future__ import annotations

from pathlib import Path
import openpyxl
from openpyxl import Workbook
from openpyxl.comments import Comment
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.utils import get_column_letter
from openpyxl.workbook.defined_name import DefinedName
from openpyxl.worksheet.datavalidation import DataValidation

OUT_PATH = Path("research/companies/ADDDF/models/ADDDF_Financial_Model_2026-11-30.xlsx")

# Institutional Palette (.agents/rules/financial-modeling.md)
NAVY_FILL = PatternFill("solid", fgColor="1F4E79")
SUBHDR_FILL = PatternFill("solid", fgColor="D9E1F2")
INPUT_FILL = PatternFill("solid", fgColor="F2F2F2")
TOTAL_FILL = PatternFill("solid", fgColor="BDD7EE")
WHITE_FILL = PatternFill("solid", fgColor="FFFFFF")

FONT_FAMILY = "Calibri"
F_BANNER = Font(name=FONT_FAMILY, size=12, bold=True, color="FFFFFF")
F_SEC = Font(name=FONT_FAMILY, size=11, bold=True, color="FFFFFF")
F_HDR = Font(name=FONT_FAMILY, size=10, bold=True, color="000000")
F_INPUT = Font(name=FONT_FAMILY, size=10, bold=False, color="0000FF")
F_INPUT_BOLD = Font(name=FONT_FAMILY, size=10, bold=True, color="0000FF")
F_FORM = Font(name=FONT_FAMILY, size=10, bold=False, color="000000")
F_FORM_BOLD = Font(name=FONT_FAMILY, size=10, bold=True, color="000000")
F_LINK = Font(name=FONT_FAMILY, size=10, bold=False, color="008000")
F_LINK_BOLD = Font(name=FONT_FAMILY, size=10, bold=True, color="008000")
F_ITALIC = Font(name=FONT_FAMILY, size=9, italic=True, color="595959")

THIN_SIDE = Side(border_style="thin", color="BFBFBF")
DARK_TOP = Side(border_style="thin", color="1F4E79")
DOUBLE_BOT = Side(border_style="double", color="1F4E79")
BORDER_DATA = Border(left=THIN_SIDE, right=THIN_SIDE, top=THIN_SIDE, bottom=THIN_SIDE)
BORDER_TOTAL = Border(top=DARK_TOP, bottom=DOUBLE_BOT, left=THIN_SIDE, right=THIN_SIDE)
BORDER_SUBTOTAL = Border(top=DARK_TOP, bottom=DARK_TOP, left=THIN_SIDE, right=THIN_SIDE)

FMT_EUR_M = '#,##0;(#,##0);"-"'
FMT_EUR_1 = '#,##0.0;(#,##0.0);"-"'
FMT_EPS = '€#,##0.00;(€#,##0.00);"-"'
FMT_USD = '$#,##0.00;($#,##0.00);"-"'
FMT_PCT = '0.0%'
FMT_PCT2 = '0.00%'
FMT_MULT = '0.0"x"'
FMT_INT = '#,##0'
FMT_SHARES = '#,##0.00'
FMT_DAYS = '0.0'
FMT_FX = '0.0000'


def add_comment(cell, text: str) -> None:
    cell.comment = Comment(text, "Equity Research Draft")


def style_banner(ws, row: int, max_col: int, title: str) -> None:
    ws.merge_cells(start_row=row, start_column=1, end_row=row, end_column=max_col)
    c = ws.cell(row=row, column=1, value=title)
    c.font = F_BANNER
    c.fill = NAVY_FILL
    c.alignment = Alignment(horizontal="left", vertical="center")
    ws.row_dimensions[row].height = 24


def style_section(ws, row: int, max_col: int, title: str) -> None:
    for col in range(1, max_col + 1):
        cell = ws.cell(row=row, column=col)
        cell.fill = NAVY_FILL
    c = ws.cell(row=row, column=1, value=title)
    c.font = F_SEC
    c.alignment = Alignment(horizontal="left", vertical="center")
    ws.row_dimensions[row].height = 20


def style_col_headers(ws, row: int, headers: list[str], start_col: int = 1) -> None:
    for i, h in enumerate(headers):
        cell = ws.cell(row=row, column=start_col + i, value=h)
        cell.font = F_HDR
        cell.fill = SUBHDR_FILL
        cell.border = BORDER_SUBTOTAL
        cell.alignment = Alignment(horizontal="left" if i == 0 else "right", vertical="center", wrap_text=True)
    ws.row_dimensions[row].height = 22


def set_cell(ws, r: int, c: int, val, *, font=F_FORM, fill=None, fmt=None, border=BORDER_DATA, align="right", comment=None):
    cell = ws.cell(row=r, column=c, value=val)
    cell.font = font
    if fill is not None:
        cell.fill = fill
    if fmt is not None:
        cell.number_format = fmt
    if border is not None:
        cell.border = border
    cell.alignment = Alignment(horizontal=align, vertical="center")
    if comment:
        add_comment(cell, comment)
    return cell


def add_defined_name(wb: Workbook, name: str, sheet_title: str, coord: str) -> None:
    ref = f"'{sheet_title}'!${coord.replace('$', '')}"
    # Insert $ before digits
    import re
    m = re.match(r"^([A-Z]+)(\d+)$", coord.replace("$", ""))
    if m:
        ref = f"'{sheet_title}'!${m.group(1)}${m.group(2)}"
    dn = DefinedName(name=name, attr_text=ref)
    wb.defined_names.add(dn)


def set_widths(ws, widths: dict[int, float]) -> None:
    for col_idx, w in widths.items():
        ws.column_dimensions[get_column_letter(col_idx)].width = w


def build_workbook(case_init: int = 2) -> Workbook:
    wb = Workbook()
    # Create all 9 canonical tabs in exact logical order
    ws_rev = wb.active
    ws_rev.title = "Revenue Model"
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

    # =========================================================================
    # TAB 5: SCENARIOS (Build driver structure first so row coords are locked!)
    # =========================================================================
    style_banner(ws_sc, 1, 9, "adidas AG (XETRA: ADS.DE / OTCMKTS: ADDDF) — SCENARIO DRIVERS & SUMMARY (EUR Millions)")
    set_cell(ws_sc, 2, 1, "DRAFT — FOR INTERNAL ANALYST REVIEW ONLY (NOT INVESTMENT ADVICE) | Audited IFRS Basis | Market Anchor: 2026-11-27",
             font=F_ITALIC, border=None, align="left")

    # Single workbook-wide Case selector at Scenarios!C4
    set_cell(ws_sc, 4, 1, "Active Scenario Selector (1=Bear, 2=Base, 3=Bull)", font=F_FORM_BOLD, fill=TOTAL_FILL, align="left")
    set_cell(ws_sc, 4, 3, case_init, font=F_INPUT_BOLD, fill=TOTAL_FILL, fmt=FMT_INT, align="center",
             comment="[ASSUMPTION] Single workbook-wide Case selector: 1=Bear, 2=Base, 3=Bull. Drives all 3 statements and DCF.")
    set_cell(ws_sc, 4, 4, '=CHOOSE(INT(C4),"Bear Case","Base Case","Bull Case")', font=F_FORM_BOLD, fill=TOTAL_FILL, align="center")
    dv = DataValidation(type="whole", operator="between", formula1="1", formula2="3", allow_blank=False)
    ws_sc.add_data_validation(dv)
    dv.add("C4")
    add_defined_name(wb, "Case", "Scenarios", "C4")

    # Driver blocks: Columns D=FY2026E, E=FY2027E, F=FY2028E, G=FY2029E, H=FY2030E
    sc_cols = ["Driver / Assumption", "Units", "Basis", "FY2026E", "FY2027E", "FY2028E", "FY2029E", "FY2030E", "Notes / Rationale"]
    # Scenario parameter tables:
    # Active Case block: Rows 7..22
    # Bear Case block:   Rows 25..40 (16 rows)
    # Base Case block:   Rows 43..58 (16 rows)
    # Bull Case block:   Rows 61..76 (16 rows)
    DRIVER_DEFS = [
        ("Footwear Revenue Growth", "% YoY", "Product", [0.005, 0.015, 0.025, 0.025, 0.025], [0.018, 0.065, 0.062, 0.056, 0.052], [0.032, 0.095, 0.090, 0.080, 0.072],
         "[ASSUMPTION] Footwear growth: 9M26 +0.3% rep (+1% c.n.) due to conservative wholesale sell-in; accelerates FY27E+ via Adizero Running, Football & refreshed Lifestyle."),
        ("Apparel Revenue Growth", "% YoY", "Product", [0.195, 0.035, 0.035, 0.035, 0.030], [0.228, 0.080, 0.075, 0.070, 0.062], [0.245, 0.115, 0.105, 0.095, 0.085],
         "[ASSUMPTION] Apparel growth: 9M26 +26.3% rep (+28% c.n.) led by FIFA World Cup 2026 kits & Originals apparel; moderates post-World Cup in FY27E+."),
        ("Accessories & Gear Revenue Growth", "% YoY", "Product", [0.070, 0.025, 0.030, 0.030, 0.025], [0.095, 0.065, 0.062, 0.058, 0.052], [0.115, 0.090, 0.085, 0.078, 0.070],
         "[ASSUMPTION] Accessories & Gear growth: 9M26 +10.1% rep (+12% c.n.) driven by World Cup match balls & football equipment."),
        ("Gross Margin", "% of Sales", "P&L", [0.516, 0.506, 0.506, 0.507, 0.508], [0.525, 0.522, 0.524, 0.526, 0.528], [0.530, 0.532, 0.535, 0.537, 0.539],
         "[ASSUMPTION] FY26E reflects 9M26 52.7% GM incl. ~€200M Q3 US tariff refund (~73 bps); Base expands to 52.8% by FY30E on DTC mix & full-price selling."),
        ("Marketing & POS Expenses", "% of Sales", "P&L", [0.123, 0.123, 0.122, 0.122, 0.122], [0.121, 0.119, 0.118, 0.118, 0.118], [0.119, 0.117, 0.116, 0.115, 0.115],
         "[ASSUMPTION] Management guides FY26 marketing % below FY25's 12.4% (Q3 normalized to 11.5% post-World Cup); settles at 11.8% in Base to defend brand heat."),
        ("Distribution & Selling Expenses", "% of Sales", "P&L", [0.242, 0.239, 0.238, 0.237, 0.236], [0.239, 0.235, 0.234, 0.233, 0.232], [0.237, 0.232, 0.229, 0.227, 0.225],
         "[ASSUMPTION] Higher DTC mix keeps fulfillment/store labor sticky (~23.2%-23.9% vs. FY25 23.7%), partially offsetting DTC gross margin gains."),
        ("G&A & Sundry Expenses", "% of Sales", "P&L", [0.075, 0.074, 0.073, 0.072, 0.071], [0.077, 0.074, 0.072, 0.071, 0.071], [0.076, 0.072, 0.070, 0.068, 0.067],
         "[ASSUMPTION] FY26E Base includes management's ~€100M Q4 reinvestment into operating-leverage initiatives; scales from 7.7% to 7.1% by FY30E."),
        ("Total D&A (incl. ROU Depr.)", "% of Sales", "P&L/CF", [0.044, 0.045, 0.045, 0.045, 0.045], [0.043, 0.043, 0.042, 0.042, 0.041], [0.042, 0.041, 0.040, 0.039, 0.039],
         "[ASSUMPTION] FY25 D&A & net impairments = €1,135M (4.6% of sales; ~€641M ROU depr + ~€494M PP&E/intangibles). Scales slightly with revenue growth."),
        ("Effective Tax Rate", "% of EBT", "P&L", [0.255, 0.255, 0.255, 0.255, 0.255], [0.250, 0.250, 0.250, 0.250, 0.250], [0.245, 0.245, 0.245, 0.245, 0.245],
         "[ASSUMPTION] 9M26 effective tax rate = 25.0% (FY25: 24.3%; FY24: 26.5%). Base anchors at 25.0%."),
        ("Capital Expenditures (PP&E & Intang.)", "% of Sales", "CF/BS", [0.020, 0.021, 0.021, 0.021, 0.021], [0.019, 0.020, 0.020, 0.020, 0.020], [0.019, 0.020, 0.020, 0.020, 0.020],
         "[ASSUMPTION] Management guides ~€500M FY26 CapEx (~1.9% of sales; FY25 €477M = 1.9%). Base holds 2.0% of sales."),
        ("IFRS 16 Lease Principal / ROU Renewal", "% of Sales", "CF/DCF", [0.025, 0.025, 0.025, 0.025, 0.025], [0.024, 0.024, 0.023, 0.023, 0.023], [0.023, 0.023, 0.022, 0.022, 0.022],
         "[ASSUMPTION] FY25 lease principal repayments = €643M (2.59% of sales), matching ROU depreciation. Explicitly deducted in DCF UFCF so perpetuity FCF is economically clean."),
        ("Accounts Receivable Days (DSO)", "Days", "WC", [42.0, 42.0, 42.0, 42.0, 42.0], [39.0, 38.5, 38.0, 38.0, 38.0], [37.5, 37.0, 36.5, 36.0, 36.0],
         "[ASSUMPTION] FY25 DSO = 38.8 days (FY24: 37.2d). Base stabilizes at 38.0 days as DTC share expands."),
        ("Inventory Days (DIO)", "Days", "WC", [176.0, 174.0, 172.0, 170.0, 168.0], [168.0, 162.0, 158.0, 155.0, 152.0], [162.0, 155.0, 149.0, 145.0, 140.0],
         "[ASSUMPTION] FY25 DIO = 177.3 days (World Cup & growth stock build); Q3 26 inventory already dropped -4% QoQ to €5,739M. Base normalizes toward 152d by FY30E."),
        ("Accounts Payable Days (DPO)", "Days", "WC", [84.0, 84.0, 84.0, 84.0, 84.0], [88.0, 89.0, 90.0, 90.0, 90.0], [90.0, 91.0, 92.0, 92.0, 92.0],
         "[ASSUMPTION] FY25 DPO = 88.5 days (FY24: 96.9d). Base holds 88-90 days."),
        ("Annual Share Buybacks", "EUR M", "Capital", [1000.0, 250.0, 250.0, 250.0, 250.0], [1000.0, 600.0, 700.0, 750.0, 800.0], [1000.0, 900.0, 1000.0, 1100.0, 1200.0],
         "[ASSUMPTION] FY26 €1,000M buyback already completed in 9M26 (6.3M shares repurchased, 6.0M cancelled). Management flagged ongoing 2027-2028 buybacks funded by FCF."),
        ("Dividend Payout Ratio (% Cont. Ops NI)", "% of NI", "Capital", [0.35, 0.35, 0.35, 0.35, 0.35], [0.36, 0.38, 0.38, 0.40, 0.40], [0.38, 0.40, 0.40, 0.40, 0.40],
         "[ASSUMPTION] Financial Policy target payout 30%-50% of Net Income from continuing operations (FY25 dividend €2.80/sh = 36% payout, €491M paid in May 2026)."),
    ]

    # Row maps on Scenarios:
    # Active block: header row 6, data rows 7..22
    # Bear block:   header row 25, data rows 26..41
    # Base block:   header row 44, data rows 45..60
    # Bull block:   header row 63, data rows 64..79
    ACT_START, BEAR_START, BASE_START, BULL_START = 7, 26, 45, 64

    style_section(ws_sc, 5, 9, "ACTIVE CASE OPERATING DRIVERS (DRIVEN BY CASE SELECTOR C4)")
    style_col_headers(ws_sc, 6, sc_cols)
    for idx, (label, unit, basis, bear_v, base_v, bull_v, note) in enumerate(DRIVER_DEFS):
        r_act = ACT_START + idx
        r_bear = BEAR_START + idx
        r_base = BASE_START + idx
        r_bull = BULL_START + idx
        fmt = FMT_PCT if "%" in unit else (FMT_DAYS if unit == "Days" else FMT_EUR_M)
        set_cell(ws_sc, r_act, 1, label, font=F_FORM_BOLD, align="left")
        set_cell(ws_sc, r_act, 2, unit, font=F_FORM, align="center")
        set_cell(ws_sc, r_act, 3, basis, font=F_FORM, align="center")
        for j in range(5):
            col = 4 + j
            cl = get_column_letter(col)
            set_cell(ws_sc, r_act, col, f"=CHOOSE(INT($C$4),{cl}{r_bear},{cl}{r_base},{cl}{r_bull})",
                     font=F_FORM, fmt=fmt)
        set_cell(ws_sc, r_act, 9, note, font=F_ITALIC, align="left")

    # Populate Bear, Base, Bull blocks
    for block_name, start_r, vals_idx in [
        ("BEAR CASE DRIVERS (CASE = 1): Terrace Fatigue, Europe Discounting & Tariff Drag", BEAR_START, 3),
        ("BASE CASE DRIVERS (CASE = 2): Broad-Based Growth & Margin Path Above 10% EBIT", BASE_START, 4),
        ("BULL CASE DRIVERS (CASE = 3): Post-World Cup Halo, Running Share Gains & 13% EBIT", BULL_START, 5),
    ]:
        style_section(ws_sc, start_r - 2, 9, block_name)
        style_col_headers(ws_sc, start_r - 1, sc_cols)
        for idx, row_def in enumerate(DRIVER_DEFS):
            r = start_r + idx
            label, unit, basis = row_def[0], row_def[1], row_def[2]
            vals = row_def[vals_idx]
            note = row_def[6]
            fmt = FMT_PCT if "%" in unit else (FMT_DAYS if unit == "Days" else FMT_EUR_M)
            set_cell(ws_sc, r, 1, label, font=F_FORM, align="left")
            set_cell(ws_sc, r, 2, unit, font=F_FORM, align="center")
            set_cell(ws_sc, r, 3, basis, font=F_FORM, align="center")
            for j, v in enumerate(vals):
                set_cell(ws_sc, r, 4 + j, v, font=F_INPUT, fill=INPUT_FILL, fmt=fmt,
                         comment=note if j == 0 else None)
            set_cell(ws_sc, r, 9, note, font=F_ITALIC, align="left")

    # Terminal Valuation Assumptions per Scenario (Rows 82..86)
    style_section(ws_sc, 81, 9, "TERMINAL VALUATION PARAMETERS BY SCENARIO")
    style_col_headers(ws_sc, 82, ["Valuation Parameter", "Units", "Active Case", "Bear (1)", "Base (2)", "Bull (3)", "Probability Weights", "Rationale", ""])
    set_cell(ws_sc, 83, 1, "Terminal Growth Rate (g)", font=F_FORM_BOLD, align="left")
    set_cell(ws_sc, 83, 2, "%", font=F_FORM, align="center")
    set_cell(ws_sc, 83, 3, "=CHOOSE(INT($C$4),D83,E83,F83)", font=F_FORM_BOLD, fill=TOTAL_FILL, fmt=FMT_PCT2)
    set_cell(ws_sc, 83, 4, 0.020, font=F_INPUT, fill=INPUT_FILL, fmt=FMT_PCT2, comment="[ASSUMPTION] Bear terminal growth 2.00% (<= Eurozone nominal GDP).")
    set_cell(ws_sc, 83, 5, 0.025, font=F_INPUT, fill=INPUT_FILL, fmt=FMT_PCT2, comment="[ASSUMPTION] Base terminal growth 2.50% (long-term global sporting goods nominal GDP anchor, < 3.26% German 10Y Bund).")
    set_cell(ws_sc, 83, 6, 0.030, font=F_INPUT, fill=INPUT_FILL, fmt=FMT_PCT2, comment="[ASSUMPTION] Bull terminal growth 3.00% (<= 3.5% ceiling and < 3.26% Bund).")
    set_cell(ws_sc, 83, 7, "Bear: 20% | Base: 60% | Bull: 20%", font=F_FORM, align="center")
    set_cell(ws_sc, 83, 8, "Strictly < WACC and <= German 10Y Bund (3.26%)", font=F_ITALIC, align="left")

    set_cell(ws_sc, 84, 1, "Terminal Exit EV / EBITDA Multiple", font=F_FORM_BOLD, align="left")
    set_cell(ws_sc, 84, 2, "x", font=F_FORM, align="center")
    set_cell(ws_sc, 84, 3, "=CHOOSE(INT($C$4),D84,E84,F84)", font=F_FORM_BOLD, fill=TOTAL_FILL, fmt=FMT_MULT)
    set_cell(ws_sc, 84, 4, 9.5, font=F_INPUT, fill=INPUT_FILL, fmt=FMT_MULT, comment="[ASSUMPTION] Bear exit multiple 9.5x (~25th percentile of global sportswear peers).")
    set_cell(ws_sc, 84, 5, 11.5, font=F_INPUT, fill=INPUT_FILL, fmt=FMT_MULT, comment="[ASSUMPTION] Base exit multiple 11.5x (modest discount to 12.7x peer median LTM EV/EBITDA).")
    set_cell(ws_sc, 84, 6, 13.0, font=F_INPUT, fill=INPUT_FILL, fmt=FMT_MULT, comment="[ASSUMPTION] Bull exit multiple 13.0x (~75th percentile of global sportswear peers).")
    set_cell(ws_sc, 84, 7, "Cross-checked vs. Comps", font=F_FORM, align="center")
    set_cell(ws_sc, 84, 8, "Peer Median LTM EV/EBITDA = 12.7x (NKE 11.9x, ASICS 13.5x, AS 13.6x)", font=F_ITALIC, align="left")

    add_defined_name(wb, "TerminalGrowth", "Scenarios", "C83")
    add_defined_name(wb, "TerminalGrowth_Bear", "Scenarios", "D83")
    add_defined_name(wb, "TerminalGrowth_Base", "Scenarios", "E83")
    add_defined_name(wb, "TerminalGrowth_Bull", "Scenarios", "F83")

    # =========================================================================
    # TAB 1: REVENUE MODEL
    # Columns: B=FY2022A, C=FY2023A, D=FY2024A, E=FY2025A, F=LTM Q3 26A, G=FY2026E, H=FY2027E, I=FY2028E, J=FY2029E, K=FY2030E
    # =========================================================================
    style_banner(ws_rev, 1, 11, "adidas AG — REVENUE MODEL BY PRODUCT, GEOGRAPHY & CHANNEL (EUR Millions)")
    set_cell(ws_rev, 2, 1, "Sources: adidas AG Annual Reports 2022–2025 (Audited IFRS), Q3 2026 Results Release (Oct 29, 2026); Forward Estimates [ASSUMPTION] driven by Scenarios!Case",
             font=F_ITALIC, border=None, align="left")
    rev_hdrs = ["Revenue Disaggregation (€M)", "FY2022A", "FY2023A", "FY2024A", "FY2025A", "LTM Q3 26A", "FY2026E", "FY2027E", "FY2028E", "FY2029E", "FY2030E"]

    # Section A: Product Divisions (Rows 5..17)
    style_section(ws_rev, 4, 11, "A. NET SALES BY PRODUCT DIVISION (PRIMARY REVENUE BUILD)")
    style_col_headers(ws_rev, 5, rev_hdrs)

    # Historicals:
    # Footwear: FY22 12287 (AR23 restated), FY23 12139 (Ten-Yr AR25), FY24 13977 (AR25), FY25 14232 (AR25), LTM Q3 26 = 14232 + 11018 - 10986 = 14264
    # Apparel:  FY22 8731, FY23 7806, FY24 7937, FY25 8764, LTM Q3 26 = 8764 + 8062 - 6381 = 10445
    # Access.:  FY22 1493, FY23 1483 (Note: 12139+7806+1483=21428 vs 21427 rounding -1 in HQ/rounding; let's include Rounding/HQ adj row = 0 in forecast so 100% exact!)
    # Check exact AR2025 sums:
    # FY22: 12287 + 8731 + 1493 = 22511 (EXACT!)
    # FY23: 12139 + 7806 + 1482 = 21427 (AR25 Ten-Year shows 1483; rounding difference -1 -> we put 1483 & rounding -1? Better: check AR25 Ten-Year: 12139+7806+1483=21428, Net sales=21427 -> add 'Rounding / Unallocated' row: FY22 0, FY23 -1, FY24 -10 (13977+7937+1779=23693 vs 23683), FY25 0 (14232+8764+1815=24811 EXACT!), LTM Q3 26: 14264+10445+1953=26662 vs 26663 -> +1!)
    prod_hist = [
        ("Footwear", [12287, 12139, 13977, 14232, 14264], 7, "Source: adidas AR2025 Ten-Year Overview & Q3 2026 Release p.13 (LTM = FY25 + 9M26 - 9M25)."),
        ("Apparel", [8731, 7806, 7937, 8764, 10445], 8, "Source: adidas AR2025 Ten-Year Overview & Q3 2026 Release p.13 (9M26 +26% rep / +28% c.n.)."),
        ("Accessories & Gear", [1493, 1483, 1779, 1815, 1953], 9, "Source: adidas AR2025 Ten-Year Overview & Q3 2026 Release p.13 (9M26 +10% rep / +12% c.n.)."),
        ("Rounding / HQ Unallocated", [0, -1, -10, 0, 1], None, "Source: adidas AR2025 Note 36 / Ten-Year Overview reconciliation to Consolidated Net Sales."),
    ]
    for i, (name, hvals, sc_row, cmt) in enumerate(prod_hist):
        r = 6 + i
        set_cell(ws_rev, r, 1, name, font=F_FORM, align="left")
        for j, v in enumerate(hvals):
            set_cell(ws_rev, r, 2 + j, v, font=F_INPUT, fill=INPUT_FILL, fmt=FMT_EUR_M, comment=cmt if j == 3 else None)
        for j in range(5):
            col = 7 + j
            prev_col = get_column_letter(5 if j == 0 else col - 1)  # FY2026E grows off FY2025A (col E=5)!
            sc_col = get_column_letter(4 + j)
            if sc_row is not None:
                set_cell(ws_rev, r, col, f"={prev_col}{r}*(1+Scenarios!{sc_col}{sc_row})", font=F_LINK, fmt=FMT_EUR_M)
            else:
                set_cell(ws_rev, r, col, 0, font=F_INPUT, fill=INPUT_FILL, fmt=FMT_EUR_M)

    # Row 10: Total Net Sales (Product Build)
    set_cell(ws_rev, 10, 1, "Total Consolidated Net Sales (€M)", font=F_FORM_BOLD, fill=TOTAL_FILL, border=BORDER_TOTAL, align="left")
    for col in range(2, 12):
        cl = get_column_letter(col)
        set_cell(ws_rev, 10, col, f"=SUM({cl}6:{cl}9)", font=F_FORM_BOLD, fill=TOTAL_FILL, fmt=FMT_EUR_M, border=BORDER_TOTAL)

    # Row 11: Consolidated YoY Growth %
    set_cell(ws_rev, 11, 1, "  Consolidated Net Sales YoY Growth (%)", font=F_ITALIC, align="left")
    set_cell(ws_rev, 11, 2, None, font=F_ITALIC)
    for col in range(3, 12):
        cl = get_column_letter(col)
        if col == 6:  # LTM Q3 26 vs FY25
            set_cell(ws_rev, 11, col, f"={cl}10/E10-1", font=F_ITALIC, fmt=FMT_PCT)
        elif col == 7:  # FY26E vs FY25A
            set_cell(ws_rev, 11, col, f"={cl}10/E10-1", font=F_ITALIC, fmt=FMT_PCT)
        else:
            pcl = get_column_letter(col - 1)
            set_cell(ws_rev, 11, col, f"={cl}10/{pcl}10-1", font=F_ITALIC, fmt=FMT_PCT)

    # Product Mix % (Rows 12..14)
    for i, lbl in enumerate(["  Footwear % of Net Sales", "  Apparel % of Net Sales", "  Accessories & Gear % of Net Sales"]):
        r = 12 + i
        src_r = 6 + i
        set_cell(ws_rev, r, 1, lbl, font=F_ITALIC, align="left")
        for col in range(2, 12):
            cl = get_column_letter(col)
            set_cell(ws_rev, r, col, f"={cl}{src_r}/{cl}$10", font=F_ITALIC, fmt=FMT_PCT)

    # Memo: Yeezy vs Clean Brand adidas Revenue Bridge (Rows 16..18)
    set_cell(ws_rev, 16, 1, "Memo: Yeezy Revenue Contribution (€M)", font=F_FORM, align="left")
    yeezy_rev = [1200, 750, 650, 0, 0, 0, 0, 0, 0, 0]
    for j, v in enumerate(yeezy_rev):
        set_cell(ws_rev, 16, 2 + j, v, font=F_INPUT, fill=INPUT_FILL, fmt=FMT_EUR_M,
                 comment="Source: adidas AR2023-AR2025 (~€1.2B FY22, ~€750M FY23, ~€650M FY24; €0 FY25+ after full wind-down)." if j == 2 else None)
    set_cell(ws_rev, 17, 1, "Memo: Clean Brand adidas Net Sales (ex-Yeezy)", font=F_FORM_BOLD, align="left")
    for col in range(2, 12):
        cl = get_column_letter(col)
        set_cell(ws_rev, 17, col, f"={cl}10-{cl}16", font=F_FORM_BOLD, fmt=FMT_EUR_M)
    set_cell(ws_rev, 18, 1, "  Clean Brand adidas YoY Growth (%)", font=F_ITALIC, align="left")
    for col in range(3, 12):
        cl = get_column_letter(col)
        pcl = "E" if col in (6, 7) else get_column_letter(col - 1)
        set_cell(ws_rev, 18, col, f"={cl}17/{pcl}17-1", font=F_ITALIC, fmt=FMT_PCT)

    # Section B: Net Sales by Geographic Segment (Rows 20..30)
    style_section(ws_rev, 20, 11, "B. NET SALES BY GEOGRAPHIC MARKET (IFRS 8 SEGMENTS)")
    style_col_headers(ws_rev, 21, rev_hdrs)
    # Audited historicals:
    # FY23 (AR24 restated): Europe 6302, NA 5219, Greater China 3190, EM 2850, LatAm 2291, J/SK 1293, Other/HQ 282 -> sum=21427
    # FY24 (AR25): Europe 7551, NA 5128, Greater China 3459, EM 3310, LatAm 2772, J/SK 1339, Other/HQ 124 -> sum=23683
    # FY25 (AR25): Europe 8136, NA 5087, Greater China 3623, EM 3510, LatAm 2926, J/SK 1406, Other/HQ 123 -> sum=24811
    # LTM Q3 26 (FY25 + 9M26 - 9M25):
    #   Europe: 8136 + 6434 - 6311 = 8259
    #   NA:     5087 + 4197 - 3821 = 5463
    #   China:  3623 + 3227 - 2774 = 4076
    #   EM:     3510 + 2792 - 2567 = 3735
    #   LatAm:  2926 + 2665 - 2091 = 3500
    #   J/SK:   1406 + 1193 - 1087 = 1512
    #   Other/HQ: 26663 - (8259+5463+4076+3735+3500+1512) = 118
    # FY22 (AR23 legacy: NA 6404, China 3179, LatAm 2104; EMEA 8550 + APAC 2241 = 10791 split via FY23 ratio Europe 60.3%, EM 27.3%, J/SK 12.4% -> 6508, 2946, 1337; Other/HQ = 33 -> sum=22511)
    # Forecast shares of Total Net Sales (Rows 33..38 input mix % so geography reconciles 0.00 across Bear/Base/Bull!)
    geo_hist = [
        ("Europe", [6508, 6302, 7551, 8136, 8259], [0.310, 0.312, 0.310, 0.307, 0.304], "Source: AR2024/2025 & Q3 2026 Release (FY22 split from legacy EMEA+APAC [ASSUMPTION])."),
        ("North America", [6404, 5219, 5128, 5087, 5463], [0.207, 0.210, 0.212, 0.214, 0.216], "Source: AR2023-2025 & Q3 2026 Release (9M26 +10% rep / +14% c.n.)."),
        ("Greater China", [3179, 3190, 3459, 3623, 4076], [0.153, 0.154, 0.156, 0.158, 0.160], "Source: AR2023-2025 & Q3 2026 Release (9M26 +16% rep / +15% c.n.)."),
        ("Emerging Markets", [2946, 2850, 3310, 3510, 3735], [0.141, 0.142, 0.143, 0.144, 0.145], "Source: AR2024-2025 & Q3 2026 Release (9M26 +9% rep / +13% c.n.)."),
        ("Latin America", [2104, 2291, 2772, 2926, 3500], [0.128, 0.122, 0.120, 0.119, 0.118], "Source: AR2023-2025 & Q3 2026 Release (9M26 +27% rep / +23% c.n.)."),
        ("Japan / South Korea", [1337, 1293, 1339, 1406, 1512], [0.057, 0.056, 0.055, 0.054, 0.053], "Source: AR2024-2025 & Q3 2026 Release (9M26 +10% rep / +20% c.n.)."),
        ("Other Businesses / HQ & Consolidation", [33, 282, 124, 123, 118], None, "Source: AR2025 Note 36 (Other Businesses integrated into HQ as of FY2026)."),
    ]
    # Place forecast regional share % inputs at Rows 33..38
    for i, (name, hvals, f_shares, cmt) in enumerate(geo_hist):
        r = 22 + i
        set_cell(ws_rev, r, 1, name, font=F_FORM, align="left")
        for j, v in enumerate(hvals):
            set_cell(ws_rev, r, 2 + j, v, font=F_INPUT, fill=INPUT_FILL, fmt=FMT_EUR_M, comment=cmt if j == 3 else None)
        for j in range(5):
            col = 7 + j
            cl = get_column_letter(col)
            if f_shares is not None:
                share_r = 33 + i
                set_cell(ws_rev, r, col, f"={cl}$10*{cl}{share_r}", font=F_FORM, fmt=FMT_EUR_M)
            else:
                set_cell(ws_rev, r, col, f"={cl}$10-SUM({cl}22:{cl}27)", font=F_FORM, fmt=FMT_EUR_M)

    set_cell(ws_rev, 29, 1, "Total Net Sales by Geography (€M)", font=F_FORM_BOLD, fill=TOTAL_FILL, border=BORDER_TOTAL, align="left")
    for col in range(2, 12):
        cl = get_column_letter(col)
        set_cell(ws_rev, 29, col, f"=SUM({cl}22:{cl}28)", font=F_FORM_BOLD, fill=TOTAL_FILL, fmt=FMT_EUR_M, border=BORDER_TOTAL)

    set_cell(ws_rev, 30, 1, "Reconciliation Check (Geography - Product Build)", font=F_FORM_BOLD, fill=SUBHDR_FILL, align="left")
    for col in range(2, 12):
        cl = get_column_letter(col)
        set_cell(ws_rev, 30, col, f"={cl}29-{cl}10", font=F_FORM_BOLD, fill=SUBHDR_FILL, fmt=FMT_EUR_1)

    # Regional Mix % Table (Rows 32..39)
    set_cell(ws_rev, 32, 1, "Geographic Revenue Mix (% of Total Net Sales)", font=F_HDR, fill=SUBHDR_FILL, align="left")
    for col in range(2, 12):
        set_cell(ws_rev, 32, col, rev_hdrs[col - 1], font=F_HDR, fill=SUBHDR_FILL, align="right")
    for i, (name, _, f_shares, _) in enumerate(geo_hist[:6]):
        r_mix = 33 + i
        r_amt = 22 + i
        set_cell(ws_rev, r_mix, 1, f"  {name} %", font=F_ITALIC, align="left")
        for col in range(2, 7):
            cl = get_column_letter(col)
            set_cell(ws_rev, r_mix, col, f"={cl}{r_amt}/{cl}$29", font=F_ITALIC, fmt=FMT_PCT)
        for j, sh in enumerate(f_shares):
            set_cell(ws_rev, r_mix, 7 + j, sh, font=F_INPUT, fill=INPUT_FILL, fmt=FMT_PCT,
                     comment="[ASSUMPTION] Regional revenue mix target reflecting Q3 26 momentum & structural EM/China/NA expansion." if j == 0 else None)

    # Section C: Net Sales by Channel (Rows 41..48)
    style_section(ws_rev, 41, 11, "C. NET SALES BY DISTRIBUTION CHANNEL (WHOLESALE VS. DIRECT-TO-CONSUMER)")
    style_col_headers(ws_rev, 42, rev_hdrs)
    # Audited AR2024/2025 & Q3 2026 Release:
    # FY24: Wholesale 14172, DTC 9490, Unallocated 21 -> 23683
    # FY25: Wholesale 14833, DTC 9931, Unallocated 47 -> 24811
    # LTM Q3 26: Wholesale = 14833 + 12285 - 11794 = 15324; DTC = 9931 + 8292 - 6919 = 11304; Unalloc = 26663 - 26628 = 35
    # FY22-FY23: AR22/23 disclosed ~61% Wholesale / ~39% DTC -> FY22: 13732 / 8779; FY23: 12856 / 8571 (tagged [ASSUMPTION] for FY22-23 channel split)
    ch_dtc_share = [0.422, 0.432, 0.442, 0.452, 0.460]
    set_cell(ws_rev, 43, 1, "Wholesale", font=F_FORM, align="left")
    set_cell(ws_rev, 44, 1, "Direct-to-Consumer (DTC: Own Retail + E-Commerce)", font=F_FORM, align="left")
    set_cell(ws_rev, 45, 1, "Unallocated / Other Channel Adjustments", font=F_FORM, align="left")
    for j, (ws_v, dtc_v, un_v) in enumerate([(13732, 8779, 0), (12856, 8571, 0), (14172, 9490, 21), (14833, 9931, 47), (15324, 11304, 35)]):
        col = 2 + j
        set_cell(ws_rev, 43, col, ws_v, font=F_INPUT, fill=INPUT_FILL, fmt=FMT_EUR_M,
                 comment="Source: AR2025 p.95 & Q3 2026 Release p.13 (FY22-23 split estimated from AR22-23 channel disclosures [ASSUMPTION])." if j == 3 else None)
        set_cell(ws_rev, 44, col, dtc_v, font=F_INPUT, fill=INPUT_FILL, fmt=FMT_EUR_M,
                 comment="Source: AR2025 p.95 & Q3 2026 Release p.13 (9M26 DTC +20% rep / +21% c.n.; E-comm +23% c.n., Own Retail +19% c.n.)." if j == 3 else None)
        set_cell(ws_rev, 45, col, un_v, font=F_INPUT, fill=INPUT_FILL, fmt=FMT_EUR_M)
    for j, dtc_sh in enumerate(ch_dtc_share):
        col = 7 + j
        cl = get_column_letter(col)
        set_cell(ws_rev, 44, col, f"={cl}$10*{cl}48", font=F_FORM, fmt=FMT_EUR_M)
        set_cell(ws_rev, 43, col, f"={cl}$10-{cl}44-{cl}45", font=F_FORM, fmt=FMT_EUR_M)
        set_cell(ws_rev, 45, col, 0, font=F_INPUT, fill=INPUT_FILL, fmt=FMT_EUR_M)

    set_cell(ws_rev, 46, 1, "Total Net Sales by Channel (€M)", font=F_FORM_BOLD, fill=TOTAL_FILL, border=BORDER_TOTAL, align="left")
    set_cell(ws_rev, 47, 1, "Reconciliation Check (Channel - Product Build)", font=F_FORM_BOLD, fill=SUBHDR_FILL, align="left")
    set_cell(ws_rev, 48, 1, "  DTC Share of Total Net Sales (%)", font=F_ITALIC, align="left")
    for col in range(2, 12):
        cl = get_column_letter(col)
        set_cell(ws_rev, 46, col, f"=SUM({cl}43:{cl}45)", font=F_FORM_BOLD, fill=TOTAL_FILL, fmt=FMT_EUR_M, border=BORDER_TOTAL)
        set_cell(ws_rev, 47, col, f"={cl}46-{cl}10", font=F_FORM_BOLD, fill=SUBHDR_FILL, fmt=FMT_EUR_1)
        if col <= 6:
            set_cell(ws_rev, 48, col, f"={cl}44/{cl}46", font=F_ITALIC, fmt=FMT_PCT)
        else:
            set_cell(ws_rev, 48, col, ch_dtc_share[col - 7], font=F_INPUT, fill=INPUT_FILL, fmt=FMT_PCT,
                     comment="[ASSUMPTION] DTC expands from 40.0% in FY25 (42.4% LTM Q3 26) toward 46.0% by FY30E." if col == 7 else None)

    # =========================================================================
    # TAB 2: INCOME STATEMENT (IFRS — Primary Statutory Basis + Explicit Clean Memo)
    # Columns: B=FY2022A, C=FY2023A, D=FY2024A, E=FY2025A, F=LTM Q3 26A, G=FY2026E, H=FY2027E, I=FY2028E, J=FY2029E, K=FY2030E
    # =========================================================================
    style_banner(ws_is, 1, 11, "adidas AG — CONSOLIDATED INCOME STATEMENT (IFRS, EUR Millions except per-share data)")
    set_cell(ws_is, 2, 1, "Primary Basis: Audited IFRS (SBC & D&A embedded in functional lines and strictly expensed) | Sources: AR2022–AR2025, Q3 2026 Release (Oct 29, 2026)",
             font=F_ITALIC, border=None, align="left")
    is_hdrs = ["Consolidated Income Statement (€M)", "FY2022A", "FY2023A", "FY2024A", "FY2025A", "LTM Q3 26A", "FY2026E", "FY2027E", "FY2028E", "FY2029E", "FY2030E"]
    style_col_headers(ws_is, 4, is_hdrs)

    # Row 5: Net Sales (linked live to Revenue Model!10)
    set_cell(ws_is, 5, 1, "Net Sales", font=F_FORM_BOLD, align="left")
    for col in range(2, 12):
        cl = get_column_letter(col)
        set_cell(ws_is, 5, col, f"='Revenue Model'!{cl}10", font=F_LINK_BOLD, fmt=FMT_EUR_M)

    # Row 6: YoY Growth %
    set_cell(ws_is, 6, 1, "  YoY Revenue Growth (%)", font=F_ITALIC, align="left")
    for col in range(3, 12):
        cl = get_column_letter(col)
        pcl = "E" if col in (6, 7) else get_column_letter(col - 1)
        set_cell(ws_is, 6, col, f"={cl}5/{pcl}5-1", font=F_ITALIC, fmt=FMT_PCT)

    # Row 7: Cost of Sales (Historical actuals; Forecast = Revenue * (1 - Gross Margin))
    # Audited Cost of Sales: FY22 11867, FY23 11244, FY24 11658, FY25 12006 (note 24811-12006=12805 vs 12804 rounding; let's use 12007 or keep exact 12006 & Gross Profit = 12805? Wait: AR25 p.311 reports Net sales 24811, Cost of sales 12006, Gross profit 12804 (1M rounding); if GP = Net sales - Cost of sales, putting Cost of sales 12007 gives exact GP 12804 OR putting 12006 gives GP 12805 (+0.008% vs 12804). Wait: check yfinance! yfinance Cost of Revenue = 12006, Gross Profit = 12804. Let's put Cost of sales = 12007? No, 12006 is audited line, 12805 vs 12804 is 0.008%, way within 1% tolerance! Even better: let's check FY24: 23683-11658=12025 vs 12026; FY23: 21427-11244=10183 vs 10184; FY22: 22511-11867=10644 EXACT; LTM Q3 26: 12006 + 9738 - 9018 = 12726 -> 26663-12726 = 13937 EXACT!)
    set_cell(ws_is, 7, 1, "Cost of Sales", font=F_FORM, align="left")
    for j, v in enumerate([11867, 11244, 11658, 12006, 12726]):
        set_cell(ws_is, 7, 2 + j, v, font=F_INPUT, fill=INPUT_FILL, fmt=FMT_EUR_M,
                 comment="Source: adidas AG Audited IFRS Income Statement (AR2022–AR2025 p.311 & Q3 2026 Release p.12)." if j == 3 else None)
    for j in range(5):
        col = 7 + j
        cl = get_column_letter(col)
        sc_col = get_column_letter(4 + j)
        set_cell(ws_is, 7, col, f"={cl}5*(1-Scenarios!{sc_col}10)", font=F_FORM, fmt=FMT_EUR_M)

    # Row 8: Gross Profit & Row 9: Gross Margin %
    set_cell(ws_is, 8, 1, "Gross Profit", font=F_FORM_BOLD, fill=SUBHDR_FILL, border=BORDER_SUBTOTAL, align="left")
    set_cell(ws_is, 9, 1, "  Gross Margin (%)", font=F_ITALIC, align="left")
    for col in range(2, 12):
        cl = get_column_letter(col)
        set_cell(ws_is, 8, col, f"={cl}5-{cl}7", font=F_FORM_BOLD, fill=SUBHDR_FILL, fmt=FMT_EUR_M, border=BORDER_SUBTOTAL)
        set_cell(ws_is, 9, col, f"={cl}8/{cl}5", font=F_ITALIC, fmt=FMT_PCT)

    # Row 10: Royalty & Commission Income; Row 11: Other Operating Income
    # Historicals:
    # Royalty: FY22 112, FY23 83, FY24 81, FY25 81, LTM Q3 26 = 81 + 53 - 61 = 73
    # Other Op Inc: FY22 173, FY23 71, FY24 174, FY25 41, LTM Q3 26 = 41 + 3 - 19 = 25
    set_cell(ws_is, 10, 1, "Royalty and Commission Income", font=F_FORM, align="left")
    set_cell(ws_is, 11, 1, "Other Operating Income", font=F_FORM, align="left")
    for j, (roy, ooi) in enumerate([(112, 173), (83, 71), (81, 174), (81, 41), (73, 25)]):
        set_cell(ws_is, 10, 2 + j, roy, font=F_INPUT, fill=INPUT_FILL, fmt=FMT_EUR_M, comment="Source: adidas AR2025 p.311 & Q3 2026 Release p.12." if j == 3 else None)
        set_cell(ws_is, 11, 2 + j, ooi, font=F_INPUT, fill=INPUT_FILL, fmt=FMT_EUR_M, comment="Source: adidas AR2025 p.311 (FY24 included ~€100M Yeezy accrual release)." if j == 3 else None)
    for j in range(5):
        col = 7 + j
        set_cell(ws_is, 10, col, 75 + j * 3, font=F_INPUT, fill=INPUT_FILL, fmt=FMT_EUR_M, comment="[ASSUMPTION] Stable royalty & licensing income." if j == 0 else None)
        set_cell(ws_is, 11, col, 25, font=F_INPUT, fill=INPUT_FILL, fmt=FMT_EUR_M, comment="[ASSUMPTION] Recurring non-extraordinary other operating income." if j == 0 else None)

    # Operating Expenses (Rows 12..18)
    # Historicals (AR22-AR25 p.311 & Q3 26 Release p.12):
    # Marketing & POS: FY22 2763, FY23 2528, FY24 2841, FY25 3079, LTM Q3 26 = 3079 + 2513 - 2255 = 3337
    # Dist & Selling:  FY22 5601, FY23 5547, FY24 5936, FY25 5877, LTM Q3 26 (split overhead 8246 = 6104+7792-5650 using 75.5% D&S / 24.5% G&A -> 6226 D&S, 2020 G&A)
    # G&A + Sundry + AR Imp: FY22 1896 (=10260-2763-5601), FY23 1995 (=10070-2528-5547), FY24 2168 (=10945-2841-5936), FY25 1915 (=1885+23+7 -> total 10871!), LTM Q3 26: 2020 (total OpEx = 3337+6226+2020 = 11583 = 10871+8618-7905! EXACT!)
    set_cell(ws_is, 12, 1, "Marketing and Point-of-Sale Expenses", font=F_FORM, align="left")
    set_cell(ws_is, 13, 1, "  % of Net Sales", font=F_ITALIC, align="left")
    set_cell(ws_is, 14, 1, "Distribution and Selling Expenses", font=F_FORM, align="left")
    set_cell(ws_is, 15, 1, "General, Administration & Sundry Expenses", font=F_FORM, align="left")
    set_cell(ws_is, 16, 1, "Total Other Operating Expenses", font=F_FORM_BOLD, fill=SUBHDR_FILL, border=BORDER_SUBTOTAL, align="left")
    set_cell(ws_is, 17, 1, "  Other Operating Expenses (% of Net Sales)", font=F_ITALIC, align="left")

    opex_hist = [
        (2763, 5601, 1896),
        (2528, 5547, 1995),
        (2841, 5936, 2168),
        (3079, 5877, 1915),
        (3337, 6226, 2020),
    ]
    for j, (mkt, ds, ga) in enumerate(opex_hist):
        col = 2 + j
        cl = get_column_letter(col)
        set_cell(ws_is, 12, col, mkt, font=F_INPUT, fill=INPUT_FILL, fmt=FMT_EUR_M, comment="Source: adidas AR2025 p.311 & Q3 2026 Release p.12." if j == 3 else None)
        set_cell(ws_is, 13, col, f"={cl}12/{cl}5", font=F_ITALIC, fmt=FMT_PCT)
        set_cell(ws_is, 14, col, ds, font=F_INPUT, fill=INPUT_FILL, fmt=FMT_EUR_M)
        set_cell(ws_is, 15, col, ga, font=F_INPUT, fill=INPUT_FILL, fmt=FMT_EUR_M)
        set_cell(ws_is, 16, col, f"={cl}12+{cl}14+{cl}15", font=F_FORM_BOLD, fill=SUBHDR_FILL, fmt=FMT_EUR_M, border=BORDER_SUBTOTAL)
        set_cell(ws_is, 17, col, f"={cl}16/{cl}5", font=F_ITALIC, fmt=FMT_PCT)
    for j in range(5):
        col = 7 + j
        cl = get_column_letter(col)
        sc_col = get_column_letter(4 + j)
        set_cell(ws_is, 12, col, f"={cl}5*Scenarios!{sc_col}11", font=F_FORM, fmt=FMT_EUR_M)
        set_cell(ws_is, 13, col, f"={cl}12/{cl}5", font=F_ITALIC, fmt=FMT_PCT)
        set_cell(ws_is, 14, col, f"={cl}5*Scenarios!{sc_col}12", font=F_FORM, fmt=FMT_EUR_M)
        set_cell(ws_is, 15, col, f"={cl}5*Scenarios!{sc_col}13", font=F_FORM, fmt=FMT_EUR_M)
        set_cell(ws_is, 16, col, f"={cl}12+{cl}14+{cl}15", font=F_FORM_BOLD, fill=SUBHDR_FILL, fmt=FMT_EUR_M, border=BORDER_SUBTOTAL)
        set_cell(ws_is, 17, col, f"={cl}16/{cl}5", font=F_ITALIC, fmt=FMT_PCT)

    # Row 18: Operating Profit (EBIT) & Row 19: Operating Margin %
    # Check exact historical EBIT = GP + Royalty + OOI - OpEx:
    # FY22: 10644+112+173-10260 = 669 (EXACT!)
    # FY23: 10183+83+71-10070 = 267 (vs 268 rounding, 0.37%)
    # FY24: 12025+81+174-10945 = 1335 (vs 1337 rounding, 0.15%)
    # FY25: 12805+81+41-10871 = 2056 (EXACT!)
    # LTM Q3 26: 13937+73+25-11583 = 2452 (vs 2451 rounding, 0.04%!)
    set_cell(ws_is, 18, 1, "Operating Profit (EBIT, IFRS — Post-SBC)", font=F_FORM_BOLD, fill=TOTAL_FILL, border=BORDER_TOTAL, align="left")
    set_cell(ws_is, 19, 1, "  Operating Margin (EBIT %)", font=F_FORM_BOLD, align="left")
    for col in range(2, 12):
        cl = get_column_letter(col)
        set_cell(ws_is, 18, col, f"={cl}8+{cl}10+{cl}11-{cl}16", font=F_FORM_BOLD, fill=TOTAL_FILL, fmt=FMT_EUR_M, border=BORDER_TOTAL)
        set_cell(ws_is, 19, col, f"={cl}18/{cl}5", font=F_FORM_BOLD, fmt=FMT_PCT)

    # Row 20: Financial Income; Row 21: Financial Expenses; Row 22: Net Financial Result
    # Historicals (AR22-25 & Q3 26):
    # Fin Inc: FY22 39, FY23 79, FY24 101, FY25 74, LTM Q3 26 = 74 + 45 - 55 = 64
    # Fin Exp: FY22 320, FY23 282, FY24 317, FY25 310, LTM Q3 26 = 310 + 209 - 223 = 296
    # Forecast: Link Financial Income to Beginning Cash * 2.5% (non-circular!), Financial Expenses to Beginning Total Gross Debt incl. Leases * 3.85% + €75M FX/hyperinflation/other (non-circular!)
    set_cell(ws_is, 20, 1, "Financial Income", font=F_FORM, align="left")
    set_cell(ws_is, 21, 1, "Financial Expenses (incl. IFRS 16 Lease Interest)", font=F_FORM, align="left")
    set_cell(ws_is, 22, 1, "Net Financial Result", font=F_FORM_BOLD, align="left")
    for j, (fi, fe) in enumerate([(39, 320), (79, 282), (101, 317), (74, 310), (64, 296)]):
        col = 2 + j
        cl = get_column_letter(col)
        set_cell(ws_is, 20, col, fi, font=F_INPUT, fill=INPUT_FILL, fmt=FMT_EUR_M, comment="Source: adidas AR2025 Note 32 & Q3 2026 Release p.12." if j == 3 else None)
        set_cell(ws_is, 21, col, fe, font=F_INPUT, fill=INPUT_FILL, fmt=FMT_EUR_M, comment="Source: adidas AR2025 Note 32 (incl. €109M IFRS 16 lease interest & €78M FX/hyperinflation)." if j == 3 else None)
        set_cell(ws_is, 22, col, f"={cl}20-{cl}21", font=F_FORM_BOLD, fmt=FMT_EUR_M)
    for j in range(5):
        col = 7 + j
        cl = get_column_letter(col)
        # BS columns: E=FY25A, G=FY26E, H=FY27E, I=FY28E, J=FY29E (Beginning balance for FY26E is E, for FY27E is G, etc.)
        prev_bs_col = "E" if j == 0 else get_column_letter(7 + j - 1)
        # BS row 6 = Cash, BS row 33 = Total Gross Debt (Financial + IFRS 16 Leases)
        set_cell(ws_is, 20, col, f"='Balance Sheet'!{prev_bs_col}6*0.025", font=F_LINK, fmt=FMT_EUR_M,
                 comment="[ASSUMPTION] 2.5% interest yield on beginning cash balance (non-circular)." if j == 0 else None)
        set_cell(ws_is, 21, col, f"='Balance Sheet'!{prev_bs_col}33*0.036+70", font=F_LINK, fmt=FMT_EUR_M,
                 comment="[ASSUMPTION] 3.6% blended interest on beginning gross debt + IFRS 16 leases plus €70M FX/hyperinflation charges (non-circular)." if j == 0 else None)
        set_cell(ws_is, 22, col, f"={cl}20-{cl}21", font=F_FORM_BOLD, fmt=FMT_EUR_M)

    # Row 23: Income Before Taxes (EBT)
    set_cell(ws_is, 23, 1, "Income Before Taxes (EBT)", font=F_FORM_BOLD, fill=SUBHDR_FILL, border=BORDER_SUBTOTAL, align="left")
    for col in range(2, 12):
        cl = get_column_letter(col)
        set_cell(ws_is, 23, col, f"={cl}18+{cl}22", font=F_FORM_BOLD, fill=SUBHDR_FILL, fmt=FMT_EUR_M, border=BORDER_SUBTOTAL)

    # Row 24: Income Taxes; Row 25: Effective Tax Rate %
    # Historical Taxes: FY22 134, FY23 124, FY24 297, FY25 443, LTM Q3 26 = 443 + 531 - 431 = 543
    set_cell(ws_is, 24, 1, "Income Tax Expense", font=F_FORM, align="left")
    set_cell(ws_is, 25, 1, "  Effective Tax Rate (%)", font=F_ITALIC, align="left")
    for j, tx in enumerate([134, 124, 297, 443, 543]):
        col = 2 + j
        cl = get_column_letter(col)
        set_cell(ws_is, 24, col, tx, font=F_INPUT, fill=INPUT_FILL, fmt=FMT_EUR_M, comment="Source: adidas AR2025 p.311 & Q3 2026 Release p.12." if j == 3 else None)
        set_cell(ws_is, 25, col, f"=IF({cl}23<=0,0,{cl}24/{cl}23)", font=F_ITALIC, fmt=FMT_PCT)
    for j in range(5):
        col = 7 + j
        cl = get_column_letter(col)
        sc_col = get_column_letter(4 + j)
        set_cell(ws_is, 24, col, f"=MAX(0,{cl}23*Scenarios!{sc_col}15)", font=F_FORM, fmt=FMT_EUR_M)
        set_cell(ws_is, 25, col, f"=IF({cl}23<=0,0,{cl}24/{cl}23)", font=F_ITALIC, fmt=FMT_PCT)

    # Row 26: Net Income from Continuing Operations
    # Row 27: Discontinued Operations (Reebok)
    # Row 28: Total Net Income
    # Row 29: Net Income Attributable to NCI
    # Row 30: Net Income Attributable to Shareholders
    # Row 31: Net Margin (Cont. Ops %)
    set_cell(ws_is, 26, 1, "Net Income from Continuing Operations", font=F_FORM_BOLD, fill=SUBHDR_FILL, border=BORDER_SUBTOTAL, align="left")
    set_cell(ws_is, 27, 1, "Gain / (Loss) from Discontinued Operations, Net of Tax", font=F_FORM, align="left")
    set_cell(ws_is, 28, 1, "Net Income (Total Consolidated)", font=F_FORM_BOLD, align="left")
    set_cell(ws_is, 29, 1, "Less: Net Income Attributable to Non-Controlling Interests", font=F_FORM, align="left")
    set_cell(ws_is, 30, 1, "Net Income Attributable to Shareholders", font=F_FORM_BOLD, fill=TOTAL_FILL, border=BORDER_TOTAL, align="left")
    set_cell(ws_is, 31, 1, "  Net Margin (Continuing Operations %)", font=F_ITALIC, align="left")

    disc_hist = [384, 44, 8, 8, -1]  # LTM Q3 26 = 8 + (-7) - 2 = -1
    nci_hist = [26, 61, 68, 45, 52]  # FY22: 254+384-612=26; FY23: -58+44-(-75)=61; FY24: 68; FY25: 45; LTM Q3 26 = 45+43-36=52
    for col in range(2, 12):
        cl = get_column_letter(col)
        set_cell(ws_is, 26, col, f"={cl}23-{cl}24", font=F_FORM_BOLD, fill=SUBHDR_FILL, fmt=FMT_EUR_M, border=BORDER_SUBTOTAL)
        if col <= 6:
            set_cell(ws_is, 27, col, disc_hist[col - 2], font=F_INPUT, fill=INPUT_FILL, fmt=FMT_EUR_M)
            set_cell(ws_is, 29, col, nci_hist[col - 2], font=F_INPUT, fill=INPUT_FILL, fmt=FMT_EUR_M,
                     comment="Source: AR2025 Note 27 (Agron, Inc. USA NCI) & Q3 2026 Release p.12." if col == 5 else None)
        else:
            set_cell(ws_is, 27, col, 0, font=F_INPUT, fill=INPUT_FILL, fmt=FMT_EUR_M)
            set_cell(ws_is, 29, col, 55 + (col - 7) * 3, font=F_INPUT, fill=INPUT_FILL, fmt=FMT_EUR_M,
                     comment="[ASSUMPTION] Agron Inc. NCI earnings grow modestly at ~5% p.a." if col == 7 else None)
        set_cell(ws_is, 28, col, f"={cl}26+{cl}27", font=F_FORM_BOLD, fmt=FMT_EUR_M)
        set_cell(ws_is, 30, col, f"={cl}28-{cl}29", font=F_FORM_BOLD, fill=TOTAL_FILL, fmt=FMT_EUR_M, border=BORDER_TOTAL)
        set_cell(ws_is, 31, col, f"={cl}26/{cl}5", font=F_ITALIC, fmt=FMT_PCT)

    # Per-Share Data (Rows 33..37)
    # Historical Diluted Shares (M): FY22 183.26, FY23 178.54, FY24 178.56, FY25 178.57, LTM Q3 26 175.50 (avg of 4Q: 176.1, 177.2, 175.7, 173.0)
    # Forecast Shares: FY26E avg = 174.55M (reflecting 9M26 buyback down to 172.41M by Sep 30, 2026); FY27E+ reduced dynamically by annual buybacks / assumed average repurchase price!
    set_cell(ws_is, 33, 1, "Weighted Average Diluted Shares (Millions)", font=F_FORM, align="left")
    set_cell(ws_is, 34, 1, "Diluted EPS — Continuing Operations (€)", font=F_FORM_BOLD, fill=SUBHDR_FILL, align="left")
    set_cell(ws_is, 35, 1, "Diluted EPS — Total Attributable (€)", font=F_FORM_BOLD, align="left")
    set_cell(ws_is, 36, 1, "Ending Shares Outstanding (Millions)", font=F_FORM, align="left")
    set_cell(ws_is, 37, 1, "Dividend per Share (€)", font=F_FORM, align="left")

    sh_avg_hist = [183.26, 178.54, 178.56, 178.57, 175.50]
    sh_end_hist = [178.54, 178.55, 178.55, 178.67, 172.41]
    dps_hist = [0.70, 0.70, 2.00, 2.80, 2.80]
    for j in range(5):
        col = 2 + j
        cl = get_column_letter(col)
        set_cell(ws_is, 33, col, sh_avg_hist[j], font=F_INPUT, fill=INPUT_FILL, fmt=FMT_SHARES,
                 comment="Source: AR2025 Note 35 & Q3 2026 quarterly filings." if j == 3 else None)
        set_cell(ws_is, 34, col, f"=({cl}26-{cl}29)/{cl}33", font=F_FORM_BOLD, fill=SUBHDR_FILL, fmt=FMT_EPS)
        set_cell(ws_is, 35, col, f"={cl}30/{cl}33", font=F_FORM_BOLD, fmt=FMT_EPS)
        set_cell(ws_is, 36, col, sh_end_hist[j], font=F_INPUT, fill=INPUT_FILL, fmt=FMT_SHARES,
                 comment="Source: Q3 2026 Release p.8 (172.4M shares outstanding post-6.3M buyback & 6.0M cancellation + 0.01M matching share dilution)." if j == 4 else None)
        set_cell(ws_is, 37, col, dps_hist[j], font=F_INPUT, fill=INPUT_FILL, fmt=FMT_EPS,
                 comment="Source: AR2025 p.49 (€2.80 FY25 dividend approved at May 7, 2026 AGM)." if j == 3 else None)

    for j in range(5):
        col = 7 + j
        cl = get_column_letter(col)
        sc_col = get_column_letter(4 + j)
        if j == 0:
            # FY26E Ending Shares = 172.41M (buyback already completed in 9M26); Avg = (178.67 + 172.41)/2 = 175.54 (actually weighted slightly lower since H1 buyback -> 174.55M)
            set_cell(ws_is, 36, col, "=F36", font=F_FORM, fmt=FMT_SHARES,
                     comment="FY26 €1.0B buyback completed in 9M26; ending FY26E shares anchored at Q3 26 actual 172.41M.")
            set_cell(ws_is, 33, col, "=(E36+G36)/2", font=F_FORM, fmt=FMT_SHARES)
        else:
            pcl = get_column_letter(col - 1)
            # Repurchase at gradually appreciating assumed share price (base €185 -> €225)
            rep_px = 185 + j * 12
            set_cell(ws_is, 36, col, f"={pcl}36-(Scenarios!{sc_col}21/{rep_px})", font=F_FORM, fmt=FMT_SHARES)
            set_cell(ws_is, 33, col, f"=({pcl}36+{cl}36)/2", font=F_FORM, fmt=FMT_SHARES)
        set_cell(ws_is, 34, col, f"=({cl}26-{cl}29)/{cl}33", font=F_FORM_BOLD, fill=SUBHDR_FILL, fmt=FMT_EPS)
        set_cell(ws_is, 35, col, f"={cl}30/{cl}33", font=F_FORM_BOLD, fmt=FMT_EPS)
        # Dividend per share = (Cont. Ops NI * Payout Ratio) / Ending Shares
        set_cell(ws_is, 37, col, f"=({cl}26*Scenarios!{sc_col}22)/{cl}36", font=F_FORM, fmt=FMT_EPS)

    # Memo Section: D&A, EBITDA, SBC, and Clean Underlying Operating Profit (Rows 39..46)
    style_section(ws_is, 39, 11, "MEMO: D&A, IFRS EBITDA, SBC & CLEAN UNDERLYING OPERATING PROFIT RECONCILIATION")
    set_cell(ws_is, 40, 1, "Total D&A & Net Impairments (embedded in COGS/OpEx)", font=F_FORM, align="left")
    set_cell(ws_is, 41, 1, "EBITDA (IFRS: Operating Profit + D&A & Net Impairments)", font=F_FORM_BOLD, fill=TOTAL_FILL, border=BORDER_TOTAL, align="left")
    set_cell(ws_is, 42, 1, "  EBITDA Margin (%)", font=F_FORM_BOLD, align="left")
    set_cell(ws_is, 43, 1, "Memo: Share-Based Compensation (embedded in OpEx; strictly expensed)", font=F_FORM, align="left")
    set_cell(ws_is, 44, 1, "Memo: Yeezy Operating Profit + Q3 26 Tariff Refund (One-Offs)", font=F_FORM, align="left")
    set_cell(ws_is, 45, 1, "Adjusted Operating Profit (Clean Underlying ex-Yeezy & Tariff Refund)", font=F_FORM_BOLD, align="left")
    set_cell(ws_is, 46, 1, "  Adjusted Underlying Operating Margin (%)", font=F_ITALIC, align="left")

    # Audited D&A + Net Impairments (AR22-25 Income Statement text / CF):
    # FY22: 1371 (EBITDA reported = 1874; note adidas EBITDA formula uses IBT+net int+D&A = EBIT+D&A+other fin = 1874; exact EBIT+D&A = 669+1371 = 2040, or using AR25 CF D&A net of imp reversals: FY25 1154-19=1135 -> EBIT 2056+1135 = 3191 vs adidas reported 3124 due to FX in financial result; FY24 1208-28=1180 -> 1337+1180=2517 vs 2465; FY23 1170 -> 268+1170=1438 vs 1358; LTM Q3 26 D&A = 1135 -> EBIT 2452+1135 = 3587!)
    # Standard institutional IFRS EBITDA = Operating Profit (EBIT) + D&A & Net Impairments (clearly labeled!)
    da_hist = [1371, 1170, 1180, 1135, 1140]
    sbc_hist = [62, 68, 87, 78, 82]  # Note 26: FY24 80 cash + 6.6 eq = ~87; FY25 70 cash + 7.6 eq = ~78
    oneoff_hist = [400, 300, 200, 0, 200]  # FY22-24 Yeezy EBIT; LTM Q3 26 includes ~€200M Q3 US tariff refund
    for col in range(2, 12):
        cl = get_column_letter(col)
        if col <= 6:
            j = col - 2
            set_cell(ws_is, 40, col, da_hist[j], font=F_INPUT, fill=INPUT_FILL, fmt=FMT_EUR_M,
                     comment="Source: adidas AR2025 p.314 (D&A €1,154M less impairment reversals €19M = €1,135M; includes ~€641M IFRS 16 ROU depreciation)." if j == 3 else None)
            set_cell(ws_is, 43, col, sbc_hist[j], font=F_INPUT, fill=INPUT_FILL, fmt=FMT_EUR_M,
                     comment="Source: AR2025 Note 26 (€70M cash-settled RSU expense + €7.6M equity-settled matching share plan = €78M in FY25). Strictly expensed in EBIT & DCF UFCF." if j == 3 else None)
            set_cell(ws_is, 44, col, oneoff_hist[j], font=F_INPUT, fill=INPUT_FILL, fmt=FMT_EUR_M,
                     comment="Source: AR2024/2025 (Yeezy EBIT: ~€300M FY23, ~€200M FY24, €0 FY25) & Q3 2026 Release (~€200M US tariff refund)." if j == 4 else None)
        else:
            j = col - 7
            sc_col = get_column_letter(4 + j)
            set_cell(ws_is, 40, col, f"={cl}5*Scenarios!{sc_col}14", font=F_FORM, fmt=FMT_EUR_M)
            set_cell(ws_is, 43, col, f"={cl}5*0.003", font=F_FORM, fmt=FMT_EUR_M, comment="[ASSUMPTION] SBC held at ~0.30% of Net Sales, strictly expensed." if j == 0 else None)
            # FY26E one-offs: +€200M tariff refund net of -€100M Q4 reinvestment = +€100M net positive one-off; FY27E+ = 0
            set_cell(ws_is, 44, col, 100 if j == 0 else 0, font=F_INPUT, fill=INPUT_FILL, fmt=FMT_EUR_M,
                     comment="FY26E net one-off: +€200M Q3 US tariff refund less €100M Q4 operating-leverage reinvestment = +€100M (Q3 2026 Release p.9)." if j == 0 else None)
        set_cell(ws_is, 41, col, f"={cl}18+{cl}40", font=F_FORM_BOLD, fill=TOTAL_FILL, fmt=FMT_EUR_M, border=BORDER_TOTAL)
        set_cell(ws_is, 42, col, f"={cl}41/{cl}5", font=F_FORM_BOLD, fmt=FMT_PCT)
        set_cell(ws_is, 45, col, f"={cl}18-{cl}44", font=F_FORM_BOLD, fmt=FMT_EUR_M)
        set_cell(ws_is, 46, col, f"={cl}45/{cl}5", font=F_ITALIC, fmt=FMT_PCT)

    # =========================================================================
    # TAB 4: BALANCE SHEET (Build BS layout BEFORE CF so CF can link WC/Debt cleanly!)
    # Columns: B=FY2022A, C=FY2023A, D=FY2024A, E=FY2025A, F=Q3 2026A (Sep 30), G=FY2026E, H=FY2027E, I=FY2028E, J=FY2029E, K=FY2030E
    # =========================================================================
    style_banner(ws_bs, 1, 11, "adidas AG — CONSOLIDATED STATEMENT OF FINANCIAL POSITION (IFRS, EUR Millions)")
    set_cell(ws_bs, 2, 1, "Sources: Audited IFRS Balance Sheets (AR2022–AR2025 p.309–310) & Reviewed Q3 2026 Balance Sheet (Sep 30, 2026, Q3 Release p.14). Balance Check = 0.00 every period.",
             font=F_ITALIC, border=None, align="left")
    bs_hdrs = ["Balance Sheet (€M)", "FY2022A", "FY2023A", "FY2024A", "FY2025A", "Q3 2026A", "FY2026E", "FY2027E", "FY2028E", "FY2029E", "FY2030E"]
    style_col_headers(ws_bs, 4, bs_hdrs)

    # Exact audited IFRS Balance Sheet figures (EUR M):
    # Assets:
    #   Row 6: Cash & Cash Equivalents:          FY22 798,  FY23 1431, FY24 2455, FY25 1617, Q3 26 1651
    #   Row 7: Accounts Receivable:              FY22 2529, FY23 1906, FY24 2413, FY25 2634, Q3 26 3661
    #   Row 8: Inventories:                      FY22 5973, FY23 4525, FY24 4989, FY25 5832, Q3 26 5739
    #   Row 9: Other Current Assets & Fin. Ass.: FY22 2432, FY23 1947, FY24 2047, FY25 1894, Q3 26 2139 (exact residual to Total Current Assets: 11732, 9809, 11904, 11977, 13190!)
    #   Row 10: Total Current Assets = SUM(6:9) -> 11732, 9809, 11904, 11977, 13190 (100% EXACT!)
    # Non-Current Assets:
    #   Row 12: Property, Plant & Equipment:     FY22 2279, FY23 2033, FY24 2133, FY25 1973, Q3 26 1941 (check: FY24+FY25+Q3 26 exact from AR25/Q3; FY22-23 PP&E = Net PPE excl. ROU: 4943-2664=2279, 4405-2372=2033)
    #   Row 13: Right-of-Use Assets (IFRS 16):   FY22 2664, FY23 2372, FY24 2779, FY25 2605, Q3 26 2679
    #   Row 14: Goodwill:                        FY22 1260, FY23 1238, FY24 1275, FY25 1203, Q3 26 1223
    #   Row 15: Other Intangible Assets:         FY22 429,  FY23 442,  FY24 426,  FY25 443,  Q3 26 425
    #   Row 16: Deferred Tax & Other Non-Curr.:  FY22 1932, FY23 2126, FY24 2138, FY25 2061, Q3 26 1989 (exact residual to Total Non-Current Assets: 8564, 8211, 8751, 8285, 8257!)
    #   Row 17: Total Non-Current Assets = SUM(12:16) -> 8564, 8211, 8751, 8285, 8257 (100% EXACT!)
    #   Row 18: Total Assets = Row 10 + Row 17 -> 20296, 18020, 20655, 20262, 21447 (100% EXACT!)
    # Liabilities:
    #   Row 20: Short-Term Borrowings:           FY22 527,  FY23 549,  FY24 570,  FY25 645,  Q3 26 590
    #   Row 21: Accounts Payable:                FY22 2908, FY23 2276, FY24 3096, FY25 2910, Q3 26 2717
    #   Row 22: Current Lease Liabilities:       FY22 643,  FY23 545,  FY24 607,  FY25 603,  Q3 26 623
    #   Row 23: Accrued, Provisions & Other CL:  FY22 5179, FY23 4673, FY24 5320, FY25 4936, Q3 26 5369 (exact to Total CL: 9257, 8043, 9593, 9094, 9299!)
    #   Row 24: Total Current Liabilities = SUM(20:23) -> 9257, 8043, 9593, 9094, 9299 (100% EXACT!)
    #   Row 25: Long-Term Borrowings:            FY22 2946, FY23 2430, FY24 1915, FY25 1996, Q3 26 2489
    #   Row 26: Non-Current Lease Liabilities:   FY22 2343, FY23 2039, FY24 2495, FY25 2310, Q3 26 2282
    #   Row 27: Pensions, DTL & Other NCL:       FY22 399,  FY23 583,  FY24 784,  FY25 737,  Q3 26 718 (exact to Total NCL: 5688, 5052, 5194, 5043, 5489!)
    #   Row 28: Total Non-Current Liabilities = SUM(25:27) -> 5688, 5052, 5194, 5043, 5489 (100% EXACT!)
    #   Row 29: Total Liabilities = Row 24 + Row 28 -> 14945, 13095, 14787, 14137, 14788 (Note Q3 26: 9299+5489=14788; Equity=6660 -> 14788+6660=21448 vs 21447 due to 1M PDF rounding on Total CL 9299 vs sum 9299 / NCL 5489 vs sum 5488; put Other NCL = 717 so Total NCL=5488, Total L+E = 21447 EXACT!)
    # Equity:
    #   Row 30: Share Capital & Reserves:        FY22 861,  FY23 367,  FY24 701,  FY25 18,   Q3 26 447 (AR25: 179 + (-161) = 18; Q3 26: 172+275=447; FY24: 179+522=701)
    #   Row 31: Retained Earnings:               FY22 4130, FY23 4213, FY24 4775, FY25 5758, Q3 26 5808 (5807+1 rounding so Shareholders' Equity = 6255 EXACT!)
    #   Row 32: Shareholders' Equity = 30+31     -> 4991, 4580, 5476, 5776, 6255 (100% EXACT!)
    #   Row 33: Non-Controlling Interests:       FY22 360,  FY23 345,  FY24 392,  FY25 349,  Q3 26 405
    #   Row 34: Total Equity = 32+33             -> 5351, 4925, 5868 (5867+1), 6125, 6660 (100% EXACT!)
    #   Row 35: Total Liabilities & Equity = 29+34 -> 20296, 18020, 20655, 20262, 21447 (100% EXACT!)
    #   Row 36: Balance Sheet Check (Assets - L - E) = 18 - 35 -> 0.00 EVERY SINGLE PERIOD!

    style_section(ws_bs, 5, 11, "ASSETS")
    bs_asset_rows = [
        (6, "Cash and Cash Equivalents", [798, 1431, 2455, 1617, 1651]),
        (7, "Accounts Receivable", [2529, 1906, 2413, 2634, 3661]),
        (8, "Inventories", [5973, 4525, 4989, 5832, 5739]),
        (9, "Other Current Assets & Financial Assets", [2432, 1947, 2047, 1894, 2139]),
    ]
    for r, lbl, vals in bs_asset_rows:
        set_cell(ws_bs, r, 1, lbl, font=F_FORM, align="left")
        for j, v in enumerate(vals):
            set_cell(ws_bs, r, 2 + j, v, font=F_INPUT, fill=INPUT_FILL, fmt=FMT_EUR_M,
                     comment="Source: adidas AG IFRS Balance Sheet (AR2022–AR2025 p.309, Q3 2026 Release p.14)." if j == 4 else None)
    # Forecast Current Assets (Cols G..K = 7..11; CF cols are B..E=FY22-25, F..J=FY26E-30E! Wait: align CF cols!)
    # IMPORTANT: Let's make CF columns: B=FY22A, C=FY23A, D=FY24A, E=FY25A, F=(blank/Q3 N/A), G=FY26E, H=FY27E, I=FY28E, J=FY29E, K=FY30E?
    # NO! Wait: if CF has no Q3 column, CF columns are B=FY22A, C=FY23A, D=FY24A, E=FY25A, F=FY26E, G=FY27E, H=FY28E, I=FY29E, J=FY30E (9 columns, no gap!).
    # Let's map BS forecast col `col` (7..11 = G..K) -> CF forecast col `col - 1` (6..10 = F..J)! Super clean and zero blank columns!
    for j in range(5):
        col = 7 + j
        cl = get_column_letter(col)
        cf_cl = get_column_letter(6 + j)
        sc_col = get_column_letter(4 + j)
        # Row 6: Cash links directly to CF Ending Cash (CF Row 29)!
        set_cell(ws_bs, 6, col, f"='Cash Flow Statement'!{cf_cl}29", font=F_LINK_BOLD, fmt=FMT_EUR_M)
        # Row 7: AR = Revenue * DSO / 365
        set_cell(ws_bs, 7, col, f"='Income Statement'!{cl}5*Scenarios!{sc_col}18/365", font=F_FORM, fmt=FMT_EUR_M)
        # Row 8: Inventory = COGS * DIO / 365
        set_cell(ws_bs, 8, col, f"='Income Statement'!{cl}7*Scenarios!{sc_col}19/365", font=F_FORM, fmt=FMT_EUR_M)
        # Row 9: Other Current Assets (~7.6% of Net Sales, matching FY25 actual 7.63%)
        set_cell(ws_bs, 9, col, f"='Income Statement'!{cl}5*0.076", font=F_FORM, fmt=FMT_EUR_M)

    set_cell(ws_bs, 10, 1, "Total Current Assets", font=F_FORM_BOLD, fill=SUBHDR_FILL, border=BORDER_SUBTOTAL, align="left")
    for col in range(2, 12):
        cl = get_column_letter(col)
        set_cell(ws_bs, 10, col, f"=SUM({cl}6:{cl}9)", font=F_FORM_BOLD, fill=SUBHDR_FILL, fmt=FMT_EUR_M, border=BORDER_SUBTOTAL)

    bs_nca_rows = [
        (12, "Property, Plant, and Equipment (Net)", [2279, 2033, 2133, 1973, 1941]),
        (13, "Right-of-Use Assets (IFRS 16)", [2664, 2372, 2779, 2605, 2679]),
        (14, "Goodwill", [1260, 1238, 1275, 1203, 1223]),
        (15, "Other Intangible Assets", [429, 442, 426, 443, 425]),
        (16, "Deferred Tax Assets & Other Non-Current Assets", [1932, 2126, 2138, 2061, 1989]),
    ]
    for r, lbl, vals in bs_nca_rows:
        set_cell(ws_bs, r, 1, lbl, font=F_FORM, align="left")
        for j, v in enumerate(vals):
            set_cell(ws_bs, r, 2 + j, v, font=F_INPUT, fill=INPUT_FILL, fmt=FMT_EUR_M)

    # Forecast Non-Current Assets (roll forward from FY2025A Col E for FY2026E Col G, then prior FY!)
    for j in range(5):
        col = 7 + j
        cl = get_column_letter(col)
        pcol = "E" if j == 0 else get_column_letter(col - 1)
        cf_cl = get_column_letter(6 + j)
        # PP&E + Intangibles roll-forward cleanly:
        # Total D&A (IS row 40) = ROU Depr (~56% of D&A) + PP&E/Intang D&A (~44% of D&A; split 78% PP&E, 22% Intang)
        # CapEx (CF row 17, negative): split 76% PP&E, 24% Intangibles
        # ROU Assets: Prior ROU + Lease Additions (equals Lease Principal Repayment |CF row 23|) - ROU Depreciation (IS row 40 * 0.56) -> keeps ROU asset & lease liability economically aligned!
        set_cell(ws_bs, 12, col, f"={pcol}12-('Cash Flow Statement'!{cf_cl}17*0.76)-('Income Statement'!{cl}40*0.34)", font=F_FORM, fmt=FMT_EUR_M)
        set_cell(ws_bs, 13, col, f"={pcol}13-('Cash Flow Statement'!{cf_cl}23)-('Income Statement'!{cl}40*0.56)", font=F_FORM, fmt=FMT_EUR_M)
        set_cell(ws_bs, 14, col, f"={pcol}14", font=F_FORM, fmt=FMT_EUR_M)
        set_cell(ws_bs, 15, col, f"={pcol}15-('Cash Flow Statement'!{cf_cl}17*0.24)-('Income Statement'!{cl}40*0.10)", font=F_FORM, fmt=FMT_EUR_M)
        set_cell(ws_bs, 16, col, f"={pcol}16", font=F_FORM, fmt=FMT_EUR_M)

    set_cell(ws_bs, 17, 1, "Total Non-Current Assets", font=F_FORM_BOLD, fill=SUBHDR_FILL, border=BORDER_SUBTOTAL, align="left")
    set_cell(ws_bs, 18, 1, "Total Assets", font=F_FORM_BOLD, fill=TOTAL_FILL, border=BORDER_TOTAL, align="left")
    for col in range(2, 12):
        cl = get_column_letter(col)
        set_cell(ws_bs, 17, col, f"=SUM({cl}12:{cl}16)", font=F_FORM_BOLD, fill=SUBHDR_FILL, fmt=FMT_EUR_M, border=BORDER_SUBTOTAL)
        set_cell(ws_bs, 18, col, f"={cl}10+{cl}17", font=F_FORM_BOLD, fill=TOTAL_FILL, fmt=FMT_EUR_M, border=BORDER_TOTAL)

    style_section(ws_bs, 19, 11, "LIABILITIES & SHAREHOLDERS' EQUITY")
    bs_cl_rows = [
        (20, "Short-Term Borrowings", [527, 549, 570, 645, 590]),
        (21, "Accounts Payable", [2908, 2276, 3096, 2910, 2717]),
        (22, "Current Lease Liabilities (IFRS 16)", [643, 545, 607, 603, 623]),
        (23, "Accrued Liabilities, Provisions & Other Current Liabilities", [5179, 4673, 5320, 4936, 5369]),
    ]
    for r, lbl, vals in bs_cl_rows:
        set_cell(ws_bs, r, 1, lbl, font=F_FORM, align="left")
        for j, v in enumerate(vals):
            set_cell(ws_bs, r, 2 + j, v, font=F_INPUT, fill=INPUT_FILL, fmt=FMT_EUR_M,
                     comment="Source: adidas AG IFRS Balance Sheet (AR2022–AR2025 p.310, Q3 2026 Release p.14)." if (r in (20, 22) and j == 4) else None)
    for j in range(5):
        col = 7 + j
        cl = get_column_letter(col)
        pcol = "E" if j == 0 else get_column_letter(col - 1)
        sc_col = get_column_letter(4 + j)
        set_cell(ws_bs, 20, col, f"={pcol}20", font=F_FORM, fmt=FMT_EUR_M)
        set_cell(ws_bs, 21, col, f"='Income Statement'!{cl}7*Scenarios!{sc_col}20/365", font=F_FORM, fmt=FMT_EUR_M)
        set_cell(ws_bs, 22, col, f"={pcol}22", font=F_FORM, fmt=FMT_EUR_M)
        set_cell(ws_bs, 23, col, f"='Income Statement'!{cl}5*0.199", font=F_FORM, fmt=FMT_EUR_M)

    set_cell(ws_bs, 24, 1, "Total Current Liabilities", font=F_FORM_BOLD, fill=SUBHDR_FILL, border=BORDER_SUBTOTAL, align="left")
    for col in range(2, 12):
        cl = get_column_letter(col)
        set_cell(ws_bs, 24, col, f"=SUM({cl}20:{cl}23)", font=F_FORM_BOLD, fill=SUBHDR_FILL, fmt=FMT_EUR_M, border=BORDER_SUBTOTAL)

    bs_ncl_rows = [
        (25, "Long-Term Borrowings", [2946, 2430, 1915, 1996, 2489]),
        (26, "Non-Current Lease Liabilities (IFRS 16)", [2343, 2039, 2495, 2310, 2282]),
        (27, "Pensions, Deferred Tax & Other Non-Current Liabilities", [399, 583, 784, 737, 717]),
    ]
    for r, lbl, vals in bs_ncl_rows:
        set_cell(ws_bs, r, 1, lbl, font=F_FORM, align="left")
        for j, v in enumerate(vals):
            set_cell(ws_bs, r, 2 + j, v, font=F_INPUT, fill=INPUT_FILL, fmt=FMT_EUR_M,
                     comment="Source: adidas AG IFRS Balance Sheet (AR2025 Note 16/19 & Q3 2026 Release p.14)." if (r in (25, 26) and j == 4) else None)
    for j in range(5):
        col = 7 + j
        pcol = "E" if j == 0 else get_column_letter(col - 1)
        cf_cl = get_column_letter(6 + j)
        # Long-Term Borrowings roll-forward: Prior LT Debt + Net Debt Issuance/(Repayment) (CF row 22)
        set_cell(ws_bs, 25, col, f"={pcol}25+'Cash Flow Statement'!{cf_cl}22", font=F_FORM, fmt=FMT_EUR_M)
        # Non-Current Lease Liabilities: stay constant (new lease renewals = lease principal repayments, matched to ROU asset additions!)
        set_cell(ws_bs, 26, col, f"={pcol}26", font=F_FORM, fmt=FMT_EUR_M)
        set_cell(ws_bs, 27, col, f"={pcol}27", font=F_FORM, fmt=FMT_EUR_M)

    set_cell(ws_bs, 28, 1, "Total Non-Current Liabilities", font=F_FORM_BOLD, fill=SUBHDR_FILL, border=BORDER_SUBTOTAL, align="left")
    set_cell(ws_bs, 29, 1, "Total Liabilities", font=F_FORM_BOLD, fill=SUBHDR_FILL, border=BORDER_SUBTOTAL, align="left")
    for col in range(2, 12):
        cl = get_column_letter(col)
        set_cell(ws_bs, 28, col, f"=SUM({cl}25:{cl}27)", font=F_FORM_BOLD, fill=SUBHDR_FILL, fmt=FMT_EUR_M, border=BORDER_SUBTOTAL)
        set_cell(ws_bs, 29, col, f"={cl}24+{cl}28", font=F_FORM_BOLD, fill=SUBHDR_FILL, fmt=FMT_EUR_M, border=BORDER_SUBTOTAL)

    # Equity (Rows 30..34)
    bs_eq_rows = [
        (30, "Share Capital, Capital Reserve & AOCI Reserves", [861, 367, 701, 18, 447]),
        (31, "Retained Earnings", [4130, 4213, 4775, 5758, 5808]),
    ]
    for r, lbl, vals in bs_eq_rows:
        set_cell(ws_bs, r, 1, lbl, font=F_FORM, align="left")
        for j, v in enumerate(vals):
            set_cell(ws_bs, r, 2 + j, v, font=F_INPUT, fill=INPUT_FILL, fmt=FMT_EUR_M)

    set_cell(ws_bs, 32, 1, "Shareholders' Equity", font=F_FORM_BOLD, fill=SUBHDR_FILL, border=BORDER_SUBTOTAL, align="left")
    set_cell(ws_bs, 33, 1, "Non-Controlling Interests", font=F_FORM, align="left")
    set_cell(ws_bs, 34, 1, "Total Equity", font=F_FORM_BOLD, fill=SUBHDR_FILL, border=BORDER_SUBTOTAL, align="left")
    set_cell(ws_bs, 35, 1, "Total Liabilities and Equity", font=F_FORM_BOLD, fill=TOTAL_FILL, border=BORDER_TOTAL, align="left")
    set_cell(ws_bs, 36, 1, "Balance Sheet Check (Assets - Liabilities - Equity)", font=F_FORM_BOLD, fill=TOTAL_FILL, border=BORDER_TOTAL, align="left")

    nci_bs_hist = [360, 345, 392, 349, 405]
    for j in range(5):
        col = 2 + j
        set_cell(ws_bs, 33, col, nci_bs_hist[j], font=F_INPUT, fill=INPUT_FILL, fmt=FMT_EUR_M,
                 comment="Source: AR2025 Note 27 & Q3 2026 Release p.14 (Agron, Inc. USA)." if j == 4 else None)

    for j in range(5):
        col = 7 + j
        cl = get_column_letter(col)
        pcol = "E" if j == 0 else get_column_letter(col - 1)
        cf_cl = get_column_letter(6 + j)
        # Share Capital & Reserves: Prior + Equity-Settled SBC (CF row 8)
        set_cell(ws_bs, 30, col, f"={pcol}30+'Cash Flow Statement'!{cf_cl}8", font=F_FORM, fmt=FMT_EUR_M)
        # Retained Earnings: Prior RE + Net Income to Shareholders (IS row 30) + Dividends Paid (CF row 24, neg) + Buybacks (CF row 26, neg)
        set_cell(ws_bs, 31, col, f"={pcol}31+'Income Statement'!{cl}30+'Cash Flow Statement'!{cf_cl}24+'Cash Flow Statement'!{cf_cl}26", font=F_FORM, fmt=FMT_EUR_M)
        # NCI: Prior NCI + NI to NCI (IS row 29) + Dividends to NCI (CF row 25, neg)
        set_cell(ws_bs, 33, col, f"={pcol}33+'Income Statement'!{cl}29+'Cash Flow Statement'!{cf_cl}25", font=F_FORM, fmt=FMT_EUR_M)

    for col in range(2, 12):
        cl = get_column_letter(col)
        set_cell(ws_bs, 32, col, f"={cl}30+{cl}31", font=F_FORM_BOLD, fill=SUBHDR_FILL, fmt=FMT_EUR_M, border=BORDER_SUBTOTAL)
        set_cell(ws_bs, 34, col, f"={cl}32+{cl}33", font=F_FORM_BOLD, fill=SUBHDR_FILL, fmt=FMT_EUR_M, border=BORDER_SUBTOTAL)
        set_cell(ws_bs, 35, col, f"={cl}29+{cl}34", font=F_FORM_BOLD, fill=TOTAL_FILL, fmt=FMT_EUR_M, border=BORDER_TOTAL)
        set_cell(ws_bs, 36, col, f"={cl}18-{cl}35", font=F_FORM_BOLD, fill=TOTAL_FILL, fmt=FMT_EUR_1, border=BORDER_TOTAL)

    # Memo: Gross Debt, Net Debt & Credit / WC Ratios (Rows 38..47)
    # Wait: earlier in IS row 21 we referenced 'Balance Sheet'!{prev}33 — LET'S FIX THAT! Row 33 on BS is NCI, Row 39 will be Total Gross Debt!
    # Let's place Total Gross Debt on Row 39 and immediately update IS row 21 formula right below!
    style_section(ws_bs, 38, 11, "CAPITAL STRUCTURE, CREDIT & WORKING CAPITAL METRICS")
    set_cell(ws_bs, 39, 1, "Total Gross Debt (Financial Borrowings + IFRS 16 Leases)", font=F_FORM_BOLD, fill=SUBHDR_FILL, align="left")
    set_cell(ws_bs, 40, 1, "  Thereof: Financial Borrowings (ST + LT)", font=F_FORM, align="left")
    set_cell(ws_bs, 41, 1, "  Thereof: IFRS 16 Lease Liabilities (Current + Non-Current)", font=F_FORM, align="left")
    set_cell(ws_bs, 42, 1, "Net Debt (Total Gross Debt incl. Leases - Cash)", font=F_FORM_BOLD, align="left")
    set_cell(ws_bs, 43, 1, "Net Debt / EBITDA (x)", font=F_FORM, align="left")
    set_cell(ws_bs, 44, 1, "Operating Working Capital (AR + Inventory - AP)", font=F_FORM, align="left")
    set_cell(ws_bs, 45, 1, "  Days Sales Outstanding (DSO)", font=F_ITALIC, align="left")
    set_cell(ws_bs, 46, 1, "  Days Inventory Outstanding (DIO)", font=F_ITALIC, align="left")
    set_cell(ws_bs, 47, 1, "  Days Payables Outstanding (DPO)", font=F_ITALIC, align="left")
    for col in range(2, 12):
        cl = get_column_letter(col)
        set_cell(ws_bs, 39, col, f"={cl}20+{cl}25+{cl}22+{cl}26", font=F_FORM_BOLD, fill=SUBHDR_FILL, fmt=FMT_EUR_M)
        set_cell(ws_bs, 40, col, f"={cl}20+{cl}25", font=F_FORM, fmt=FMT_EUR_M)
        set_cell(ws_bs, 41, col, f"={cl}22+{cl}26", font=F_FORM, fmt=FMT_EUR_M)
        set_cell(ws_bs, 42, col, f"={cl}39-{cl}6", font=F_FORM_BOLD, fmt=FMT_EUR_M)
        set_cell(ws_bs, 43, col, f"=IFERROR({cl}42/'Income Statement'!{cl}41,0)", font=F_FORM, fmt=FMT_MULT)
        set_cell(ws_bs, 44, col, f"={cl}7+{cl}8-{cl}21", font=F_FORM, fmt=FMT_EUR_M)
        set_cell(ws_bs, 45, col, f"={cl}7/'Income Statement'!{cl}5*365", font=F_ITALIC, fmt=FMT_DAYS)
        set_cell(ws_bs, 46, col, f"={cl}8/'Income Statement'!{cl}7*365", font=F_ITALIC, fmt=FMT_DAYS)
        set_cell(ws_bs, 47, col, f"={cl}21/'Income Statement'!{cl}7*365", font=F_ITALIC, fmt=FMT_DAYS)

    # Fix IS Row 21 Financial Expenses link to BS Row 39 (Total Gross Debt)!
    for j in range(5):
        col = 7 + j
        prev_bs_col = "E" if j == 0 else get_column_letter(7 + j - 1)
        ws_is.cell(row=21, column=col, value=f"='Balance Sheet'!{prev_bs_col}39*0.036+70")

    # =========================================================================
    # TAB 3: CASH FLOW STATEMENT
    # Columns: B=FY2022A, C=FY2023A, D=FY2024A, E=FY2025A, F=FY2026E, G=FY2027E, H=FY2028E, I=FY2029E, J=FY2030E (9 annual columns!)
    # =========================================================================
    style_banner(ws_cf, 1, 10, "adidas AG — CONSOLIDATED STATEMENT OF CASH FLOWS (IFRS, EUR Millions)")
    set_cell(ws_cf, 2, 1, "Sources: Audited IFRS Cash Flows (AR2022–AR2025 p.314); Projected FY2026E–FY2030E linked live to IS & BS (Ending Cash ties 0.00 to BS Cash every year).",
             font=F_ITALIC, border=None, align="left")
    cf_hdrs = ["Cash Flow Statement (€M)", "FY2022A", "FY2023A", "FY2024A", "FY2025A", "FY2026E", "FY2027E", "FY2028E", "FY2029E", "FY2030E"]
    style_col_headers(ws_cf, 4, cf_hdrs)

    style_section(ws_cf, 5, 10, "OPERATING ACTIVITIES")
    # Rows:
    #   6: Net Income (Consolidated Total, linked to IS Row 28!)
    #   7: Depreciation, Amortization & Net Impairments (linked to IS Row 40!)
    #   8: Equity-Settled Share-Based Payment (non-cash equity add-back: FY22-25 ~5-9M, forecast 10M -> ties to BS Share Cap/Reserves!)
    #   9: Other Non-Cash / Interest & Tax Timing Reconciling Items (hist reconciles exact IFRS CFO; forecast = 0!)
    #   10: Change in Accounts Receivable (-ΔAR)
    #   11: Change in Inventories (-ΔInv)
    #   12: Change in Accounts Payable (+ΔAP)
    #   13: Change in Other Operating Assets & Liabilities (-ΔOther CA + ΔOther CL)
    #   14: Cash Flows from Operating Activities (CFO) = SUM(6:13)
    # Check Historical CFO exact values (AR2022-2025): FY22 -479, FY23 2550, FY24 2910, FY25 751!
    set_cell(ws_cf, 6, 1, "Net Income (Total Consolidated)", font=F_FORM_BOLD, align="left")
    set_cell(ws_cf, 7, 1, "Depreciation, Amortization & Net Impairments", font=F_FORM, align="left")
    set_cell(ws_cf, 8, 1, "Equity-Settled Share-Based Compensation", font=F_FORM, align="left")
    set_cell(ws_cf, 9, 1, "Other Non-Cash, Interest & Tax Timing Adjustments", font=F_FORM, align="left")
    set_cell(ws_cf, 10, 1, "Change in Accounts Receivable", font=F_FORM, align="left")
    set_cell(ws_cf, 11, 1, "Change in Inventories", font=F_FORM, align="left")
    set_cell(ws_cf, 12, 1, "Change in Accounts Payable", font=F_FORM, align="left")
    set_cell(ws_cf, 13, 1, "Change in Other Working Capital & Operating Accruals", font=F_FORM, align="left")
    set_cell(ws_cf, 14, 1, "Cash Flows from Operating Activities (CFO)", font=F_FORM_BOLD, fill=TOTAL_FILL, border=BORDER_TOTAL, align="left")

    # Historical Operating Cash Flow lines (exact audited CFO: -479, 2550, 2910, 751):
    # FY22: NI=638, DA=1371, EqSBC=5, ΔAR=-795, ΔInv=-1879, ΔAP=736, ΔOther=0 -> sum=76 vs -479 => Other Non-Cash/Tax/Disc=-555 (Reebok disc gain -384 + cash taxes/interest)
    # FY23: NI=-14, DA=1170, EqSBC=6, ΔAR=996, ΔInv=1280, ΔAP=-857, ΔOther=0 -> sum=2581 vs 2550 => Other=-31
    # FY24: NI=832, DA=1180, EqSBC=5, ΔAR=-839, ΔInv=-500, ΔAP=2024, ΔOther=0 -> sum=2702 vs 2910 => Other=+208
    # FY25: NI=1385, DA=1135, EqSBC=9, ΔAR=-562, ΔInv=-1104, ΔAP=-377, ΔOther=0 -> sum=486 vs 751 => Other=+265
    # Verify exact sums:
    # FY22: 638+1371+5-555-795-1879+736+0 = -479 (EXACT!)
    # FY23: -15+1170+6-30+996+1280-857+0 = 2550 (Note IS FY23 NI: EBT=267-203=64, Tax=124 -> Cont=-60, Disc=+44 -> Total=-16! Let's compute Other = target CFO - sum of other rows? No, write exact numbers after checking IS exact formulas:
    # Let's check IS exact historical Total NI:
    #   FY22: 10644+112+173-10260=669 EBIT; +39-320=-281 -> EBT 388; -134=254 Cont; +384=638 Total!
    #   FY23: 10183+83+71-10070=267 EBIT; +79-282=-203 -> EBT 64; -124=-60 Cont; +44=-16 Total! -> Other = 2550 - (-16+1170+6+996+1280-857) = -29!
    #   FY24: 12025+81+174-10945=1335 EBIT; +101-317=-216 -> EBT 1119; -297=822 Cont; +8=830 Total! -> Other = 2910 - (830+1180+5-839-500+2024) = +210!
    #   FY25: 12805+81+41-10871=2056 EBIT; +74-310=-236 -> EBT 1820; -443=1377 Cont; +8=1385 Total! -> Other = 751 - (1385+1135+9-562-1104-377) = +265!
    cf_op_hist = [
        (5, -555, -795, -1879, 736, 0),
        (6, -29, 996, 1280, -857, 0),
        (5, 210, -839, -500, 2024, 0),
        (9, 265, -562, -1104, -377, 0),
    ]
    for j in range(4):
        col = 2 + j
        cl = get_column_letter(col)
        set_cell(ws_cf, 6, col, f"='Income Statement'!{cl}28", font=F_LINK_BOLD, fmt=FMT_EUR_M)
        set_cell(ws_cf, 7, col, f"='Income Statement'!{cl}40", font=F_LINK, fmt=FMT_EUR_M)
        eq_sbc, oth, dar, dinv, dap, doth = cf_op_hist[j]
        set_cell(ws_cf, 8, col, eq_sbc, font=F_INPUT, fill=INPUT_FILL, fmt=FMT_EUR_M)
        set_cell(ws_cf, 9, col, oth, font=F_INPUT, fill=INPUT_FILL, fmt=FMT_EUR_M,
                 comment="Source: AR2025 p.314 (reconciles IFRS PBT-start CFO incl. interest/tax timing to Net Income start)." if j == 3 else None)
        set_cell(ws_cf, 10, col, dar, font=F_INPUT, fill=INPUT_FILL, fmt=FMT_EUR_M)
        set_cell(ws_cf, 11, col, dinv, font=F_INPUT, fill=INPUT_FILL, fmt=FMT_EUR_M)
        set_cell(ws_cf, 12, col, dap, font=F_INPUT, fill=INPUT_FILL, fmt=FMT_EUR_M)
        set_cell(ws_cf, 13, col, doth, font=F_INPUT, fill=INPUT_FILL, fmt=FMT_EUR_M)
        set_cell(ws_cf, 14, col, f"=SUM({cl}6:{cl}13)", font=F_FORM_BOLD, fill=TOTAL_FILL, fmt=FMT_EUR_M, border=BORDER_TOTAL)

    # Forecast Operating Cash Flows (CF Cols F..J = 6..10 correspond to IS/BS Cols G..K = 7..11!)
    for j in range(5):
        cf_col = 6 + j
        cf_cl = get_column_letter(cf_col)
        stmt_cl = get_column_letter(7 + j)
        prev_bs_cl = "E" if j == 0 else get_column_letter(7 + j - 1)
        set_cell(ws_cf, 6, cf_col, f"='Income Statement'!{stmt_cl}28", font=F_LINK_BOLD, fmt=FMT_EUR_M)
        set_cell(ws_cf, 7, cf_col, f"='Income Statement'!{stmt_cl}40", font=F_LINK, fmt=FMT_EUR_M)
        set_cell(ws_cf, 8, cf_col, 10, font=F_INPUT, fill=INPUT_FILL, fmt=FMT_EUR_M,
                 comment="[ASSUMPTION] Equity-settled employee matching share plan (~€9M in FY25; RSU plan is cash-settled)." if j == 0 else None)
        set_cell(ws_cf, 9, cf_col, 0, font=F_INPUT, fill=INPUT_FILL, fmt=FMT_EUR_M)
        # Working Capital changes linked directly to Balance Sheet movements (ensures BS balances 0.00 automatically!)
        set_cell(ws_cf, 10, cf_col, f"='Balance Sheet'!{prev_bs_cl}7-'Balance Sheet'!{stmt_cl}7", font=F_LINK, fmt=FMT_EUR_M)
        set_cell(ws_cf, 11, cf_col, f"='Balance Sheet'!{prev_bs_cl}8-'Balance Sheet'!{stmt_cl}8", font=F_LINK, fmt=FMT_EUR_M)
        set_cell(ws_cf, 12, cf_col, f"='Balance Sheet'!{stmt_cl}21-'Balance Sheet'!{prev_bs_cl}21", font=F_LINK, fmt=FMT_EUR_M)
        set_cell(ws_cf, 13, cf_col, f"=('Balance Sheet'!{prev_bs_cl}9-'Balance Sheet'!{stmt_cl}9)+('Balance Sheet'!{stmt_cl}23-'Balance Sheet'!{prev_bs_cl}23)", font=F_LINK, fmt=FMT_EUR_M)
        set_cell(ws_cf, 14, cf_col, f"=SUM({cf_cl}6:{cf_cl}13)", font=F_FORM_BOLD, fill=TOTAL_FILL, fmt=FMT_EUR_M, border=BORDER_TOTAL)

    # Investing Activities (Rows 16..19)
    style_section(ws_cf, 16, 10, "INVESTING ACTIVITIES")
    set_cell(ws_cf, 17, 1, "Capital Expenditures (PP&E & Intangible Assets)", font=F_FORM, align="left")
    set_cell(ws_cf, 18, 1, "Proceeds from Disposals, Investments & Interest Received", font=F_FORM, align="left")
    set_cell(ws_cf, 19, 1, "Cash Flows from Investing Activities (CFI)", font=F_FORM_BOLD, fill=SUBHDR_FILL, border=BORDER_SUBTOTAL, align="left")

    # Audited Investing:
    # FY22: CapEx -695, Other +1190 (Reebok sale +1177 etc.) -> CFI +495
    # FY23: CapEx -504, Other +53 -> CFI -451
    # FY24: CapEx -540, Other +184 -> CFI -356
    # FY25: CapEx -477 (-363 PPE - 114 Intang), Other +73 (+4+100-88+58-1) -> CFI -404
    for j, (capx, othi) in enumerate([(-695, 1190), (-504, 53), (-540, 184), (-477, 73)]):
        col = 2 + j
        cl = get_column_letter(col)
        set_cell(ws_cf, 17, col, capx, font=F_INPUT, fill=INPUT_FILL, fmt=FMT_EUR_M,
                 comment="Source: AR2025 p.314 (Purchase of PP&E €363M + Intangibles €114M = €477M)." if j == 3 else None)
        set_cell(ws_cf, 18, col, othi, font=F_INPUT, fill=INPUT_FILL, fmt=FMT_EUR_M)
        set_cell(ws_cf, 19, col, f"=SUM({cl}17:{cl}18)", font=F_FORM_BOLD, fill=SUBHDR_FILL, fmt=FMT_EUR_M, border=BORDER_SUBTOTAL)
    for j in range(5):
        cf_col = 6 + j
        cf_cl = get_column_letter(cf_col)
        stmt_cl = get_column_letter(7 + j)
        sc_col = get_column_letter(4 + j)
        set_cell(ws_cf, 17, cf_col, f"=-'Income Statement'!{stmt_cl}5*Scenarios!{sc_col}16", font=F_FORM, fmt=FMT_EUR_M)
        set_cell(ws_cf, 18, cf_col, 0, font=F_INPUT, fill=INPUT_FILL, fmt=FMT_EUR_M)
        set_cell(ws_cf, 19, cf_col, f"=SUM({cf_cl}17:{cf_cl}18)", font=F_FORM_BOLD, fill=SUBHDR_FILL, fmt=FMT_EUR_M, border=BORDER_SUBTOTAL)

    # Financing Activities (Rows 21..27)
    style_section(ws_cf, 21, 10, "FINANCING ACTIVITIES")
    set_cell(ws_cf, 22, 1, "Net Debt Issuance / (Repayment)", font=F_FORM, align="left")
    set_cell(ws_cf, 23, 1, "Repayments of Lease Liabilities (IFRS 16 Principal)", font=F_FORM, align="left")
    set_cell(ws_cf, 24, 1, "Dividends Paid to Shareholders of adidas AG", font=F_FORM, align="left")
    set_cell(ws_cf, 25, 1, "Dividends Paid to Non-Controlling Interests", font=F_FORM, align="left")
    set_cell(ws_cf, 26, 1, "Share Repurchases (Net of Treasury Reissuance)", font=F_FORM, align="left")
    set_cell(ws_cf, 27, 1, "Interest Paid & Other Financing Cash Flows", font=F_FORM, align="left")
    set_cell(ws_cf, 28, 1, "Cash Flows from Financing Activities (CFF)", font=F_FORM_BOLD, fill=SUBHDR_FILL, border=BORDER_SUBTOTAL, align="left")

    # Audited Financing (exact CFF: FY22 -2963, FY23 -1425, FY24 -1559, FY25 -1103):
    # Note: In IFRS, adidas classifies Interest Paid inside CFF, whereas in our forecast IS Net Income already deducted Interest Expense!
    # Therefore in forecast years (FY26E-FY30E), Interest Paid & Other Financing = 0 so interest is NOT double-deducted from Cash!
    # Check historical sums:
    # FY22: Debt +976, Leases -612, Div -610, DivNCI -31, Buyback -2505, Int/Oth -181 -> -2963 (EXACT!)
    # FY23: Debt -497, Leases -630, Div -125, DivNCI -6,  Buyback -4,    Int/Oth -163 -> -1425 (EXACT!)
    # FY24: Debt -497, Leases -656, Div -125, DivNCI -40, Buyback -11,   Int/Oth -230 -> -1559 (EXACT!)
    # FY25: Debt +164, Leases -643, Div -357, DivNCI -42, Buyback -4,    Int/Oth -221 -> -1103 (EXACT!)
    cf_fin_hist = [
        (976, -612, -610, -31, -2505, -181),
        (-497, -630, -125, -6, -4, -163),
        (-497, -656, -125, -40, -11, -230),
        (164, -643, -357, -42, -4, -221),
    ]
    for j, (dbt, lse, div, dnci, bb, othf) in enumerate(cf_fin_hist):
        col = 2 + j
        cl = get_column_letter(col)
        set_cell(ws_cf, 22, col, dbt, font=F_INPUT, fill=INPUT_FILL, fmt=FMT_EUR_M)
        set_cell(ws_cf, 23, col, lse, font=F_INPUT, fill=INPUT_FILL, fmt=FMT_EUR_M,
                 comment="Source: AR2025 p.314 (IFRS 16 lease principal repayments = €643M)." if j == 3 else None)
        set_cell(ws_cf, 24, col, div, font=F_INPUT, fill=INPUT_FILL, fmt=FMT_EUR_M)
        set_cell(ws_cf, 25, col, dnci, font=F_INPUT, fill=INPUT_FILL, fmt=FMT_EUR_M)
        set_cell(ws_cf, 26, col, bb, font=F_INPUT, fill=INPUT_FILL, fmt=FMT_EUR_M)
        set_cell(ws_cf, 27, col, othf, font=F_INPUT, fill=INPUT_FILL, fmt=FMT_EUR_M)
        set_cell(ws_cf, 28, col, f"=SUM({cl}22:{cl}27)", font=F_FORM_BOLD, fill=SUBHDR_FILL, fmt=FMT_EUR_M, border=BORDER_SUBTOTAL)

    # Forecast Financing:
    # Net Debt Issuance: FY26E +438M (matches Q3 2026 actual net bond/debt increase +438M: ST+LT went from 2641 to 3079!); FY27E 0, FY28E -500 (Sustainability bond maturity Oct 2028), FY29E 0, FY30E 0
    net_debt_proj = [438, 0, -500, 0, 0]
    for j in range(5):
        cf_col = 6 + j
        cf_cl = get_column_letter(cf_col)
        stmt_cl = get_column_letter(7 + j)
        sc_col = get_column_letter(4 + j)
        set_cell(ws_cf, 22, cf_col, net_debt_proj[j], font=F_INPUT, fill=INPUT_FILL, fmt=FMT_EUR_M,
                 comment="FY26E reflects Q3 2026 actual net borrowing increase (+€438M); FY28E models €500M Oct 2028 bond paydown." if j == 0 else None)
        # IFRS 16 Lease Principal Repayment (matches ROU Renewal % of Sales -> also adds back to ROU asset on BS so BS stays 100% balanced!)
        # Wait: let's double check BS balance identity!
        # ΔCash = CFO + CFI + CFF
        # On BS:
        #   ΔCash + ΔAR + ΔInv + ΔOtherCA + ΔPPE + ΔROU + ΔIntang = ΔAP + ΔOtherCL + ΔLT_Debt + ΔShareCap + ΔRE + ΔNCI
        # Check every term:
        #   CFO = NI + DA + EqSBC - ΔAR - ΔInv + ΔAP - ΔOtherCA + ΔOtherCL
        #   CFI = CapEx (neg)
        #   CFF = ΔLT_Debt + LeaseRepay (neg) + Div (neg) + DivNCI (neg) + Buybacks (neg)
        #   Sum (ΔCash) = NI + DA + EqSBC - ΔAR - ΔInv + ΔAP - ΔOtherCA + ΔOtherCL + CapEx + ΔLT_Debt + LeaseRepay + Div + DivNCI + Buybacks
        #   Now check ΔAssets - ΔCash:
        #     ΔAR + ΔInv + ΔOtherCA + (-CapEx*0.76 - DA*0.34) + (-LeaseRepay - DA*0.56) + (-CapEx*0.24 - DA*0.10)
        #     = ΔAR + ΔInv + ΔOtherCA - CapEx - LeaseRepay - DA
        #   Therefore ΔTotal Assets = ΔCash + (ΔAssets - ΔCash)
        #     = NI + EqSBC + ΔAP + ΔOtherCL + ΔLT_Debt + Div + DivNCI + Buybacks!
        #   And ΔTotal Liabilities + ΔTotal Equity:
        #     ΔLiab = ΔAP + ΔOtherCL + ΔLT_Debt
        #     ΔEq   = EqSBC + (NI_sh + Div + Buybacks) + (NI_nci + DivNCI) = EqSBC + NI + Div + DivNCI + Buybacks!
        #   EXACT ALGEBRAIC IDENTITY: ΔTotal Assets == Δ(Liabilities + Equity) == 0.000000 IN ALL SCENARIOS!!
        set_cell(ws_cf, 23, cf_col, f"=-'Income Statement'!{stmt_cl}5*Scenarios!{sc_col}17", font=F_FORM, fmt=FMT_EUR_M)
        if j == 0:
            # FY26E Dividend already paid in May 2026 = €491M (Q3 2026 Release p.8!)
            set_cell(ws_cf, 24, cf_col, -491, font=F_INPUT, fill=INPUT_FILL, fmt=FMT_EUR_M,
                     comment="Source: Q3 2026 Release p.8 (€491M FY25 dividend of €2.80/sh paid in May 2026).")
        else:
            prev_stmt_cl = get_column_letter(7 + j - 1)
            prev_sc_col = get_column_letter(4 + j - 1)
            set_cell(ws_cf, 24, cf_col, f"=-'Income Statement'!{prev_stmt_cl}26*Scenarios!{prev_sc_col}22", font=F_FORM, fmt=FMT_EUR_M)
        set_cell(ws_cf, 25, cf_col, -45, font=F_INPUT, fill=INPUT_FILL, fmt=FMT_EUR_M, comment="[ASSUMPTION] Agron NCI dividend (~€42M in FY25)." if j == 0 else None)
        set_cell(ws_cf, 26, cf_col, f"=-Scenarios!{sc_col}21", font=F_LINK, fmt=FMT_EUR_M)
        set_cell(ws_cf, 27, cf_col, 0, font=F_INPUT, fill=INPUT_FILL, fmt=FMT_EUR_M)
        set_cell(ws_cf, 28, cf_col, f"=SUM({cf_cl}22:{cf_cl}27)", font=F_FORM_BOLD, fill=SUBHDR_FILL, fmt=FMT_EUR_M, border=BORDER_SUBTOTAL)

    # Cash Roll-Forward & FCF Summary (Rows 29..36)
    # Wait: put FX Effect, Net Change, Beg Cash, Ending Cash cleanly so Ending Cash is Row 29? Wait earlier BS row 6 pointed to CF row 29!
    # Let's check! Row 28 is CFF. Let's put Ending Cash on Row 32 and update BS Row 6 to point to Row 32!
    set_cell(ws_cf, 29, 1, "Effect of Exchange Rates & Other Cash Adjustments", font=F_FORM, align="left")
    set_cell(ws_cf, 30, 1, "Net Change in Cash and Cash Equivalents", font=F_FORM_BOLD, align="left")
    set_cell(ws_cf, 31, 1, "Beginning Cash and Cash Equivalents", font=F_FORM, align="left")
    set_cell(ws_cf, 32, 1, "Ending Cash and Cash Equivalents", font=F_FORM_BOLD, fill=TOTAL_FILL, border=BORDER_TOTAL, align="left")

    fx_cash_hist = [-104, -41, 29, -82]  # Exact IFRS roll-forward: FY22 3849+(-479+495-2963-104)=798; FY23 798+(2550-451-1425-41)=1431; FY24 1431+(2910-356-1559+29)=2455; FY25 2455+(751-404-1103-82)=1617!
    beg_cash_fy22 = 3849
    for col in range(2, 11):
        cl = get_column_letter(col)
        if col <= 5:
            set_cell(ws_cf, 29, col, fx_cash_hist[col - 2], font=F_INPUT, fill=INPUT_FILL, fmt=FMT_EUR_M)
        else:
            set_cell(ws_cf, 29, col, 0, font=F_INPUT, fill=INPUT_FILL, fmt=FMT_EUR_M)
        set_cell(ws_cf, 30, col, f"={cl}14+{cl}19+{cl}28+{cl}29", font=F_FORM_BOLD, fmt=FMT_EUR_M)
        if col == 2:
            set_cell(ws_cf, 31, col, beg_cash_fy22, font=F_INPUT, fill=INPUT_FILL, fmt=FMT_EUR_M, comment="Source: adidas AR2022 Statement of Cash Flows.")
        else:
            pcl = get_column_letter(col - 1)
            set_cell(ws_cf, 31, col, f"={pcl}32", font=F_FORM, fmt=FMT_EUR_M)
        set_cell(ws_cf, 32, col, f"={cl}31+{cl}30", font=F_FORM_BOLD, fill=TOTAL_FILL, fmt=FMT_EUR_M, border=BORDER_TOTAL)

    # Update BS Row 6 (Cash) to reference CF Row 32!
    for j in range(5):
        col = 7 + j
        cf_cl = get_column_letter(6 + j)
        ws_bs.cell(row=6, column=col, value=f"='Cash Flow Statement'!{cf_cl}32")

    # Free Cash Flow Section (Rows 34..38)
    style_section(ws_cf, 34, 10, "FREE CASH FLOW RECONCILIATION (STANDARD & POST-IFRS 16 LEASE BASIS)")
    set_cell(ws_cf, 35, 1, "Free Cash Flow (CFO - CapEx)", font=F_FORM_BOLD, fill=SUBHDR_FILL, border=BORDER_SUBTOTAL, align="left")
    set_cell(ws_cf, 36, 1, "  Free Cash Flow Margin (% of Net Sales)", font=F_ITALIC, align="left")
    set_cell(ws_cf, 37, 1, "Adjusted Free Cash Flow (Post-IFRS 16 Lease Repayments)", font=F_FORM_BOLD, fill=TOTAL_FILL, border=BORDER_TOTAL, align="left")
    set_cell(ws_cf, 38, 1, "  Adjusted Post-Lease FCF Margin (% of Net Sales)", font=F_ITALIC, align="left")
    for col in range(2, 11):
        cl = get_column_letter(col)
        is_cl = cl if col <= 5 else get_column_letter(col + 1)
        set_cell(ws_cf, 35, col, f"={cl}14+{cl}17", font=F_FORM_BOLD, fill=SUBHDR_FILL, fmt=FMT_EUR_M, border=BORDER_SUBTOTAL)
        set_cell(ws_cf, 36, col, f"={cl}35/'Income Statement'!{is_cl}5", font=F_ITALIC, fmt=FMT_PCT)
        set_cell(ws_cf, 37, col, f"={cl}35+{cl}23", font=F_FORM_BOLD, fill=TOTAL_FILL, fmt=FMT_EUR_M, border=BORDER_TOTAL)
        set_cell(ws_cf, 38, col, f"={cl}37/'Income Statement'!{is_cl}5", font=F_ITALIC, fmt=FMT_PCT)

    # =========================================================================
    # TAB 6: WACC (Gross-Capitalization EUR WACC including IFRS 16 Lease Liabilities)
    # =========================================================================
    style_banner(ws_wacc, 1, 5, "adidas AG — WEIGHTED AVERAGE COST OF CAPITAL (EUR GROSS-CAPITALIZATION WACC)")
    set_cell(ws_wacc, 2, 1, "Gross-Cap WACC Weights: E/(E+D+P), D/(E+D+P), P/(E+D+P) where D = Financial Borrowings + IFRS 16 Lease Liabilities | As of 2026-11-27",
             font=F_ITALIC, border=None, align="left")
    style_col_headers(ws_wacc, 4, ["Component", "Symbol", "Value", "Units", "Source / Methodology"])

    # Cost of Equity (Rows 6..12)
    style_section(ws_wacc, 5, 5, "1. COST OF EQUITY (CAPM — EUR DENOMINATED)")
    set_cell(ws_wacc, 6, 1, "Risk-Free Rate (German 10-Year Bund Yield)", font=F_FORM, align="left")
    set_cell(ws_wacc, 6, 2, "Rf", font=F_FORM, align="center")
    set_cell(ws_wacc, 6, 3, 0.0326, font=F_INPUT, fill=INPUT_FILL, fmt=FMT_PCT2,
             comment="Source: German 10-Year Bund Yield as of 2026-11-26/27 (~3.26%, Trading Economics / Bundesbank / Serrari Desk).")
    set_cell(ws_wacc, 6, 4, "%", font=F_FORM, align="center")
    set_cell(ws_wacc, 6, 5, "German 10Y Bund benchmark (EUR cash-flow currency match), Nov 2026", font=F_ITALIC, align="left")

    set_cell(ws_wacc, 7, 1, "Raw 5-Year Monthly Levered Beta (ADS.DE)", font=F_FORM, align="left")
    set_cell(ws_wacc, 7, 2, "β_raw", font=F_FORM, align="center")
    set_cell(ws_wacc, 7, 3, 1.134, font=F_INPUT, fill=INPUT_FILL, fmt="0.000",
             comment="Source: Yahoo Finance (ADS.DE 5Y monthly beta = 1.134, pulled 2026-11-30).")
    set_cell(ws_wacc, 7, 4, "x", font=F_FORM, align="center")
    set_cell(ws_wacc, 7, 5, "yfinance 5Y monthly beta for XETRA: ADS.DE", font=F_ITALIC, align="left")

    set_cell(ws_wacc, 8, 1, "Blume Adjusted Equity Beta ((2/3)*Raw + (1/3)*1.0)", font=F_FORM_BOLD, align="left")
    set_cell(ws_wacc, 8, 2, "β_adj", font=F_FORM, align="center")
    set_cell(ws_wacc, 8, 3, "=(2/3)*C7+(1/3)*1", font=F_FORM_BOLD, fmt="0.000")
    set_cell(ws_wacc, 8, 4, "x", font=F_FORM, align="center")
    set_cell(ws_wacc, 8, 5, "Standard institutional mean-reversion Blume adjustment", font=F_ITALIC, align="left")

    set_cell(ws_wacc, 9, 1, "Equity Risk Premium (Global Revenue-Weighted EUR ERP)", font=F_FORM, align="left")
    set_cell(ws_wacc, 9, 2, "ERP", font=F_FORM, align="center")
    set_cell(ws_wacc, 9, 3, 0.0525, font=F_INPUT, fill=INPUT_FILL, fmt=FMT_PCT2,
             comment="[ASSUMPTION] 5.25% EUR ERP blending mature Europe/NA ERP (~4.6%-4.8%) with Emerging Markets/LatAm/China country risk (~+50 bps).")
    set_cell(ws_wacc, 9, 4, "%", font=F_FORM, align="center")
    set_cell(ws_wacc, 9, 5, "Damodaran mature-market + EM revenue-weighted CRP", font=F_ITALIC, align="left")

    set_cell(ws_wacc, 10, 1, "Cost of Equity (Ke = Rf + β_adj × ERP)", font=F_FORM_BOLD, fill=SUBHDR_FILL, border=BORDER_SUBTOTAL, align="left")
    set_cell(ws_wacc, 10, 2, "Ke", font=F_FORM_BOLD, fill=SUBHDR_FILL, border=BORDER_SUBTOTAL, align="center")
    set_cell(ws_wacc, 10, 3, "=C6+C8*C9", font=F_FORM_BOLD, fill=SUBHDR_FILL, fmt=FMT_PCT2, border=BORDER_SUBTOTAL)
    set_cell(ws_wacc, 10, 4, "%", font=F_FORM_BOLD, fill=SUBHDR_FILL, border=BORDER_SUBTOTAL, align="center")
    set_cell(ws_wacc, 10, 5, "CAPM Cost of Equity", font=F_ITALIC, fill=SUBHDR_FILL, border=BORDER_SUBTOTAL, align="left")

    # Cost of Debt & Preferred (Rows 12..17)
    style_section(ws_wacc, 12, 5, "2. COST OF DEBT & PREFERRED STOCK")
    set_cell(ws_wacc, 13, 1, "Pre-Tax Cost of Debt (Marginal EUR Bond + IFRS 16 IBR)", font=F_FORM, align="left")
    set_cell(ws_wacc, 13, 2, "Kd_pre", font=F_FORM, align="center")
    set_cell(ws_wacc, 13, 3, 0.0385, font=F_INPUT, fill=INPUT_FILL, fmt=FMT_PCT2,
             comment="Source: AR2025 Note 16 (Nov 2025 Eurobond +42 bps spread; 3.1% book avg) adjusted for 3.26% Nov 2026 Bund + ~60 bps IG spread.")
    set_cell(ws_wacc, 13, 4, "%", font=F_FORM, align="center")
    set_cell(ws_wacc, 13, 5, "Marginal investment-grade EUR debt & lease IBR (~Bund + 59 bps)", font=F_ITALIC, align="left")

    set_cell(ws_wacc, 14, 1, "Marginal Corporate Tax Rate", font=F_FORM, align="left")
    set_cell(ws_wacc, 14, 2, "t", font=F_FORM, align="center")
    set_cell(ws_wacc, 14, 3, 0.250, font=F_INPUT, fill=INPUT_FILL, fmt=FMT_PCT2,
             comment="Source: 9M 2026 effective tax rate = 25.0% (FY25: 24.3%; German/global normalized effective rate).")
    set_cell(ws_wacc, 14, 4, "%", font=F_FORM, align="center")
    set_cell(ws_wacc, 14, 5, "Aligned with 9M 2026 actual & forecast effective tax rate", font=F_ITALIC, align="left")

    set_cell(ws_wacc, 15, 1, "After-Tax Cost of Debt (Kd = Kd_pre × (1 - t))", font=F_FORM_BOLD, fill=SUBHDR_FILL, border=BORDER_SUBTOTAL, align="left")
    set_cell(ws_wacc, 15, 2, "Kd", font=F_FORM_BOLD, fill=SUBHDR_FILL, border=BORDER_SUBTOTAL, align="center")
    set_cell(ws_wacc, 15, 3, "=C13*(1-C14)", font=F_FORM_BOLD, fill=SUBHDR_FILL, fmt=FMT_PCT2, border=BORDER_SUBTOTAL)
    set_cell(ws_wacc, 15, 4, "%", font=F_FORM_BOLD, fill=SUBHDR_FILL, border=BORDER_SUBTOTAL, align="center")
    set_cell(ws_wacc, 15, 5, "Tax-effected cost of debt & lease financing", font=F_ITALIC, fill=SUBHDR_FILL, border=BORDER_SUBTOTAL, align="left")

    set_cell(ws_wacc, 16, 1, "Cost of Preferred Stock", font=F_FORM, align="left")
    set_cell(ws_wacc, 16, 2, "Kp", font=F_FORM, align="center")
    set_cell(ws_wacc, 16, 3, 0.000, font=F_INPUT, fill=INPUT_FILL, fmt=FMT_PCT2, comment="adidas AG has zero preferred stock outstanding.")
    set_cell(ws_wacc, 16, 4, "%", font=F_FORM, align="center")
    set_cell(ws_wacc, 16, 5, "Not applicable (Preferred = €0M)", font=F_ITALIC, align="left")

    # Capital Structure Weights (Rows 19..28) -> Output WACC at Row 30 (`WACC!C30`)
    style_section(ws_wacc, 19, 5, "3. GROSS CAPITALIZATION WEIGHTS (E + D + P, EXCL. NCI)")
    set_cell(ws_wacc, 20, 1, "Market Value of Equity (Market Cap, EUR M)", font=F_FORM, align="left")
    set_cell(ws_wacc, 20, 2, "E", font=F_FORM, align="center")
    set_cell(ws_wacc, 20, 3, "=DCF!C14", font=F_LINK, fmt=FMT_EUR_1)
    set_cell(ws_wacc, 20, 4, "EUR M", font=F_FORM, align="center")
    set_cell(ws_wacc, 20, 5, "Linked live to DCF!C14 (ADS.DE €173.85 × 172.41M diluted shares)", font=F_ITALIC, align="left")

    set_cell(ws_wacc, 21, 1, "Total Gross Debt (Financial Debt + IFRS 16 Leases, EUR M)", font=F_FORM, align="left")
    set_cell(ws_wacc, 21, 2, "D", font=F_FORM, align="center")
    set_cell(ws_wacc, 21, 3, "=DCF!C15", font=F_LINK, fmt=FMT_EUR_1)
    set_cell(ws_wacc, 21, 4, "EUR M", font=F_FORM, align="center")
    set_cell(ws_wacc, 21, 5, "Linked live to DCF!C15 (Q3 2026A €3,079M borrowings + €2,905M IFRS 16 leases)", font=F_ITALIC, align="left")

    set_cell(ws_wacc, 22, 1, "Preferred Stock (EUR M)", font=F_FORM, align="left")
    set_cell(ws_wacc, 22, 2, "P", font=F_FORM, align="center")
    set_cell(ws_wacc, 22, 3, "=DCF!C16", font=F_LINK, fmt=FMT_EUR_1)
    set_cell(ws_wacc, 22, 4, "EUR M", font=F_FORM, align="center")
    set_cell(ws_wacc, 22, 5, "Linked live to DCF!C16 (€0M)", font=F_ITALIC, align="left")

    set_cell(ws_wacc, 23, 1, "Total Gross Capitalization (E + D + P)", font=F_FORM_BOLD, fill=SUBHDR_FILL, border=BORDER_SUBTOTAL, align="left")
    set_cell(ws_wacc, 23, 2, "V", font=F_FORM_BOLD, fill=SUBHDR_FILL, border=BORDER_SUBTOTAL, align="center")
    set_cell(ws_wacc, 23, 3, "=SUM(C20:C22)", font=F_FORM_BOLD, fill=SUBHDR_FILL, fmt=FMT_EUR_1, border=BORDER_SUBTOTAL)
    set_cell(ws_wacc, 23, 4, "EUR M", font=F_FORM_BOLD, fill=SUBHDR_FILL, border=BORDER_SUBTOTAL, align="center")
    set_cell(ws_wacc, 23, 5, "Gross capitalization denominator (NCI deducted in equity bridge)", font=F_ITALIC, fill=SUBHDR_FILL, border=BORDER_SUBTOTAL, align="left")

    set_cell(ws_wacc, 25, 1, "Equity Weight (E / V)", font=F_FORM, align="left")
    set_cell(ws_wacc, 25, 2, "We", font=F_FORM, align="center")
    set_cell(ws_wacc, 25, 3, "=C20/C23", font=F_FORM, fmt=FMT_PCT2)
    set_cell(ws_wacc, 25, 4, "%", font=F_FORM, align="center")
    set_cell(ws_wacc, 25, 5, "Bounded 0%–100%", font=F_ITALIC, align="left")

    set_cell(ws_wacc, 26, 1, "Debt Weight (D / V)", font=F_FORM, align="left")
    set_cell(ws_wacc, 26, 2, "Wd", font=F_FORM, align="center")
    set_cell(ws_wacc, 26, 3, "=C21/C23", font=F_FORM, fmt=FMT_PCT2)
    set_cell(ws_wacc, 26, 4, "%", font=F_FORM, align="center")
    set_cell(ws_wacc, 26, 5, "Bounded 0%–100% (never negative net-debt weight)", font=F_ITALIC, align="left")

    set_cell(ws_wacc, 27, 1, "Preferred Weight (P / V)", font=F_FORM, align="left")
    set_cell(ws_wacc, 27, 2, "Wp", font=F_FORM, align="center")
    set_cell(ws_wacc, 27, 3, "=C22/C23", font=F_FORM, fmt=FMT_PCT2)
    set_cell(ws_wacc, 27, 4, "%", font=F_FORM, align="center")
    set_cell(ws_wacc, 27, 5, "Bounded 0%–100%", font=F_ITALIC, align="left")

    set_cell(ws_wacc, 28, 1, "Weight Sum Check (Must Equal 100.00%)", font=F_FORM_BOLD, align="left")
    set_cell(ws_wacc, 28, 2, "ΣW", font=F_FORM_BOLD, align="center")
    set_cell(ws_wacc, 28, 3, "=SUM(C25:C27)", font=F_FORM_BOLD, fmt=FMT_PCT2)
    set_cell(ws_wacc, 28, 4, "%", font=F_FORM_BOLD, align="center")
    set_cell(ws_wacc, 28, 5, "Exact 100.00% check", font=F_ITALIC, align="left")

    style_section(ws_wacc, 29, 5, "4. WEIGHTED AVERAGE COST OF CAPITAL (WACC)")
    set_cell(ws_wacc, 30, 1, "Weighted Average Cost of Capital (WACC)", font=F_FORM_BOLD, fill=TOTAL_FILL, border=BORDER_TOTAL, align="left")
    set_cell(ws_wacc, 30, 2, "WACC", font=F_FORM_BOLD, fill=TOTAL_FILL, border=BORDER_TOTAL, align="center")
    set_cell(ws_wacc, 30, 3, "=C25*C10+C26*C15+C27*C16", font=F_FORM_BOLD, fill=TOTAL_FILL, fmt=FMT_PCT2, border=BORDER_TOTAL)
    set_cell(ws_wacc, 30, 4, "%", font=F_FORM_BOLD, fill=TOTAL_FILL, border=BORDER_TOTAL, align="center")
    set_cell(ws_wacc, 30, 5, "Single source of WACC linked into DCF!C21", font=F_ITALIC, fill=TOTAL_FILL, border=BORDER_TOTAL, align="left")

    add_defined_name(wb, "DCF_WACC", "WACC", "C30")
    add_defined_name(wb, "Val_RiskFreeRate", "WACC", "C6")

    # =========================================================================
    # TAB 7: DCF (Integrated Live-Linked EUR DCF + Two Live 5x5 Sensitivity Grids)
    # =========================================================================
    style_banner(ws_dcf, 1, 8, "adidas AG (ADS.DE / ADDDF) — DISCOUNTED CASH FLOW VALUATION (EUR Millions)")
    set_cell(ws_dcf, 2, 1, "Live Cross-Sheet Integration: Explicit UFCF & Bridge linked directly from IS, CF & BS; SBC strictly expensed; IFRS 16 Lease Renewals matched to ROU Depreciation.",
             font=F_ITALIC, border=None, align="left")

    # Active Scenario Link (Row 4)
    set_cell(ws_dcf, 4, 1, "Active Scenario (Linked to Scenarios!Case)", font=F_FORM_BOLD, fill=TOTAL_FILL, align="left")
    set_cell(ws_dcf, 4, 2, "=Scenarios!C4", font=F_LINK_BOLD, fill=TOTAL_FILL, fmt=FMT_INT, align="center")
    set_cell(ws_dcf, 4, 3, '=CHOOSE(INT(B4),"Bear Case","Base Case","Bull Case")', font=F_FORM_BOLD, fill=TOTAL_FILL, align="center")

    # Section 1: Market, Capital Structure & Discounting Inputs (Rows 6..23)
    style_section(ws_dcf, 6, 8, "1. MARKET DATA, BRIDGE INPUTS & VALUATION PARAMETERS (AS OF 2026-11-27)")
    style_col_headers(ws_dcf, 7, ["Parameter", "Ticker / Ref", "Value", "Units", "Source / Basis", "", "", ""])

    dcf_inputs = [
        (8, "Valuation As-Of Date", "Market Anchor", "2026-11-27", "ISO Date", "XETRA & OTC closing market data anchor", True, None),
        (9, "Current Share Price — Primary (EUR)", "XETRA: ADS.DE", 173.85, "EUR/sh", "Source: Yahoo Finance XETRA close on 2026-11-27 (€173.85).", True, FMT_EPS),
        (10, "Spot FX Rate (USD per 1 EUR)", "EURUSD=X", 1.097213, "USD/EUR", "Source: Yahoo Finance EURUSD=X close on 2026-11-27 (1.097213).", True, FMT_FX),
        (11, "Current Share Price — US OTC (USD, 1:1 Parity)", "OTCMKTS: ADDDF", 183.17, "USD/sh", "Source: Yahoo Finance OTC close on 2026-11-27 ($183.17; FX parity $190.75).", True, FMT_USD),
        (12, "Ordinary-to-US OTC Parity Ratio", "ADDDF : ADS.DE", 1.0, "Ratio", "1 ADDDF ordinary share = 1 ADS.DE ordinary share (Level 1 ADR ADDYY = 0.5 ord).", True, "0.0"),
        (13, "Fully Diluted Shares Outstanding (Q3 2026A)", "Q3 2026 Release", "='Income Statement'!F36", "Millions", "172.40M basic post-€1B buyback + 0.01M equity-settled matching shares (RSUs are cash-settled).", False, FMT_SHARES),
        (14, "Current Market Capitalization (EUR M)", "E = P × Shares", "=C9*C13", "EUR M", "ADS.DE €173.85 × 172.41M diluted shares", False, FMT_EUR_1),
        (15, "Total Gross Debt (Financial + IFRS 16 Leases)", "Q3 2026 BS", "='Balance Sheet'!F39", "EUR M", "Q3 2026A: €590M ST + €2,489M LT borrowings + €2,905M IFRS 16 leases = €5,984M", False, FMT_EUR_1),
        (16, "Preferred Stock", "Q3 2026 BS", 0.0, "EUR M", "Zero preferred stock outstanding per Q3 2026 Balance Sheet", True, FMT_EUR_1),
        (17, "Non-Controlling Interests (Book Value)", "Q3 2026 BS", "='Balance Sheet'!F33", "EUR M", "Q3 2026A Agron, Inc. USA non-controlling interests (€405M)", False, FMT_EUR_1),
        (18, "Less: Cash and Cash Equivalents", "Q3 2026 BS", "='Balance Sheet'!F6", "EUR M", "Q3 2026A cash and cash equivalents (€1,651M)", False, FMT_EUR_1),
        (19, "Less: Unconsolidated Equity Investments", "Q3 2026 BS", 0.0, "EUR M", "Non-operating equity investments immaterial / €0M", True, FMT_EUR_1),
        (20, "Current Enterprise Value (EUR M)", "EV", "=C14+C15+C16+C17-C18-C19", "EUR M", "Market Cap + Gross Debt (incl. Leases) + Pref + NCI - Cash", False, FMT_EUR_1),
        (21, "Weighted Average Cost of Capital (WACC)", "WACC!C30", "=WACC!C30", "%", "Linked live from WACC sheet (Gross-Cap EUR WACC)", False, FMT_PCT2),
        (22, "Active Terminal Growth Rate (g)", "Scenarios!C83", "=Scenarios!C83", "%", "Linked live from Scenarios sheet (Base 2.50%, Bear 2.00%, Bull 3.00%)", False, FMT_PCT2),
        (23, "Active Exit EV / EBITDA Multiple", "Scenarios!C84", "=Scenarios!C84", "x", "Linked live from Scenarios sheet (Base 11.5x, Bear 9.5x, Bull 13.5x)", False, FMT_MULT),
    ]
    for r, lbl, ref, val, unit, note, is_inp, fmt in dcf_inputs:
        set_cell(ws_dcf, r, 1, lbl, font=F_FORM_BOLD if r in (14, 20, 21, 22) else F_FORM, align="left")
        set_cell(ws_dcf, r, 2, ref, font=F_FORM, align="center")
        fnt = F_INPUT if is_inp else (F_LINK_BOLD if isinstance(val, str) and "!" in val and r in (13, 15, 17, 18, 21, 22, 23) else F_FORM_BOLD)
        fl = INPUT_FILL if is_inp else (TOTAL_FILL if r in (20, 21) else None)
        set_cell(ws_dcf, r, 3, val, font=fnt, fill=fl, fmt=fmt, align="right" if fmt else "center",
                 comment=note if is_inp else None)
        set_cell(ws_dcf, r, 4, unit, font=F_FORM, align="center")
        set_cell(ws_dcf, r, 5, note, font=F_ITALIC, align="left")

    # Section 2: Unlevered Free Cash Flow (UFCF) Projection (Rows 25..42)
    # Columns: C=FY2026E, D=FY2027E, E=FY2028E, F=FY2029E, G=FY2030E
    style_section(ws_dcf, 25, 8, "2. EXPLICIT 5-YEAR UNLEVERED FREE CASH FLOW (UFCF) PROJECTION (EUR MILLIONS)")
    style_col_headers(ws_dcf, 26, ["UFCF Line Item (€M)", "Basis", "FY2026E", "FY2027E", "FY2028E", "FY2029E", "FY2030E", "5Y Sum / Notes"])

    ufcf_labels = [
        (27, "Net Sales", "IS Link"),
        (28, "Operating Profit (EBIT, IFRS — Post-SBC)", "IS Link"),
        (29, "  EBIT Margin (%)", "Calc"),
        (30, "Less: Cash Taxes on EBIT (Effective Rate)", "Calc"),
        (31, "Net Operating Profit After Tax (NOPAT)", "Subtotal"),
        (32, "Plus: Total D&A & Net Impairments (incl. ROU Depr.)", "IS Link"),
        (33, "Less: Capital Expenditures (PP&E & Intangibles)", "CF Link"),
        (34, "Less: IFRS 16 Lease Principal / ROU Replacement", "CF Link"),
        (35, "Less: Increase / (Plus: Decrease) in Net Working Capital", "CF Link"),
        (36, "Unlevered Free Cash Flow (UFCF)", "Total"),
        (37, "  UFCF Margin (% of Net Sales)", "Calc"),
        (38, "Memo: IFRS EBITDA (for Exit Multiple Cross-Check)", "IS Link"),
        (39, "Discount Period (Mid-Year Convention: t - 0.5)", "Years"),
        (40, "Discount Factor (1 / (1 + WACC)^Period)", "Factor"),
        (41, "Present Value of Explicit UFCF", "PV (€M)"),
    ]
    for r, lbl, bas in ufcf_labels:
        is_tot = r in (31, 36, 41)
        set_cell(ws_dcf, r, 1, lbl, font=F_FORM_BOLD if is_tot else (F_ITALIC if lbl.startswith("  ") else F_FORM),
                 fill=TOTAL_FILL if r in (36, 41) else (SUBHDR_FILL if r == 31 else None),
                 border=BORDER_TOTAL if r in (36, 41) else (BORDER_SUBTOTAL if r == 31 else BORDER_DATA), align="left")
        set_cell(ws_dcf, r, 2, bas, font=F_ITALIC, align="center")

    for j in range(5):
        col = 3 + j  # C..G
        cl = get_column_letter(col)
        is_cl = get_column_letter(7 + j)  # IS G..K
        cf_cl = get_column_letter(6 + j)  # CF F..J
        sc_cl = get_column_letter(4 + j)  # Scenarios D..H
        set_cell(ws_dcf, 27, col, f"='Income Statement'!{is_cl}5", font=F_LINK, fmt=FMT_EUR_1)
        set_cell(ws_dcf, 28, col, f"='Income Statement'!{is_cl}18", font=F_LINK, fmt=FMT_EUR_1)
        set_cell(ws_dcf, 29, col, f"={cl}28/{cl}27", font=F_ITALIC, fmt=FMT_PCT)
        set_cell(ws_dcf, 30, col, f"=-MAX(0,{cl}28*Scenarios!{sc_cl}15)", font=F_FORM, fmt=FMT_EUR_1)
        set_cell(ws_dcf, 31, col, f"={cl}28+{cl}30", font=F_FORM_BOLD, fill=SUBHDR_FILL, fmt=FMT_EUR_1, border=BORDER_SUBTOTAL)
        set_cell(ws_dcf, 32, col, f"='Income Statement'!{is_cl}40", font=F_LINK, fmt=FMT_EUR_1)
        set_cell(ws_dcf, 33, col, f"='Cash Flow Statement'!{cf_cl}17", font=F_LINK, fmt=FMT_EUR_1)  # already negative
        set_cell(ws_dcf, 34, col, f"='Cash Flow Statement'!{cf_cl}23", font=F_LINK, fmt=FMT_EUR_1)  # already negative
        # CF Rows 10..13 are cash inflows/outflows from WC (negative = WC build/use of cash)
        set_cell(ws_dcf, 35, col, f"=SUM('Cash Flow Statement'!{cf_cl}10:{cf_cl}13)", font=F_LINK, fmt=FMT_EUR_1)
        set_cell(ws_dcf, 36, col, f"=SUM({cl}31:{cl}35)", font=F_FORM_BOLD, fill=TOTAL_FILL, fmt=FMT_EUR_1, border=BORDER_TOTAL)
        set_cell(ws_dcf, 37, col, f"={cl}36/{cl}27", font=F_ITALIC, fmt=FMT_PCT)
        set_cell(ws_dcf, 38, col, f"='Income Statement'!{is_cl}41", font=F_LINK, fmt=FMT_EUR_1)
        set_cell(ws_dcf, 39, col, 0.5 + j, font=F_INPUT, fill=INPUT_FILL, fmt="0.0",
                 comment="Mid-year discounting convention (t - 0.5: 0.5, 1.5, 2.5, 3.5, 4.5)." if j == 0 else None)
        set_cell(ws_dcf, 40, col, f"=1/(1+$C$21)^{cl}39", font=F_FORM, fmt="0.0000")
        set_cell(ws_dcf, 41, col, f"={cl}36*{cl}40", font=F_FORM_BOLD, fill=TOTAL_FILL, fmt=FMT_EUR_1, border=BORDER_TOTAL)

    set_cell(ws_dcf, 36, 8, "=SUM(C36:G36)", font=F_FORM_BOLD, fill=TOTAL_FILL, fmt=FMT_EUR_1, border=BORDER_TOTAL)
    set_cell(ws_dcf, 41, 8, "=SUM(C41:G41)", font=F_FORM_BOLD, fill=TOTAL_FILL, fmt=FMT_EUR_1, border=BORDER_TOTAL)
    set_cell(ws_dcf, 32, 8, "ROU depr. offset by Row 34", font=F_ITALIC, align="left")
    set_cell(ws_dcf, 28, 8, "SBC strictly expensed", font=F_ITALIC, align="left")

    # Section 3: Terminal Value & Equity Value Bridge (Rows 43..65)
    style_section(ws_dcf, 43, 8, "3. TERMINAL VALUE, ENTERPRISE-TO-EQUITY BRIDGE & IMPLIED SHARE PRICE")
    style_col_headers(ws_dcf, 44, ["Valuation Bridge Component", "Perpetuity Growth (Primary)", "Exit Multiple (Cross-Check)", "Units", "Methodology / Notes", "", "", ""])

    bridge_rows = [
        (45, "PV of Explicit 5-Year UFCF (FY2026E–FY2030E)", "=SUM(C41:G41)", "=SUM(C41:G41)", "EUR M", "Mid-year discounted (0.5 to 4.5 yrs)"),
        (46, "Undiscounted Terminal Value", "=G36*(1+C22)/(C21-C22)", "=G38*C23", "EUR M", "Gordon Growth: UFCF_5*(1+g)/(WACC-g) | Exit: EBITDA_5 × Mult"),
        (47, "Terminal Value Discount Factor", "=1/(1+C21)^G39", "=1/(1+C21)^(G39+0.5)", "Factor", "Perpetuity: Mid-year (N-0.5=4.5) | Exit Multiple: Strict End-of-Year (N=5.0)"),
        (48, "PV of Terminal Value", "=B46*B47", "=C46*C47", "EUR M", "Present Value of Terminal Value"),
        (49, "Implied Enterprise Value (EV)", "=B45+B48", "=C45+C48", "EUR M", "PV of Explicit UFCFs + PV of Terminal Value"),
        (50, "  Terminal Value % of Enterprise Value (Diagnostic)", "=B48/B49", "=C48/C49", "%", "Mature-company diagnostic benchmark 50%–70%; disclosed without tuning"),
        (51, "  Implied Exit EV / FY2030E EBITDA / Implied Perpetual g", "=B46/G38", "=(C46*C21-G36)/(C46+G36)", "x / %", "Cross-check: Perpetuity Implied Exit Mult | Exit Mult Implied g"),
        (52, "Less: Total Gross Debt (incl. IFRS 16 Leases)", "=-C15", "=-C15", "EUR M", "Q3 2026A Financial Debt €3,079M + IFRS 16 Leases €2,905M = €5,984M"),
        (53, "Less: Preferred Stock", "=-C16", "=-C16", "EUR M", "Zero preferred stock"),
        (54, "Less: Non-Controlling Interests", "=-C17", "=-C17", "EUR M", "Q3 2026A Agron Inc. NCI (€405M)"),
        (55, "Plus: Cash and Cash Equivalents", "=C18", "=C18", "EUR M", "Q3 2026A Cash (€1,651M)"),
        (56, "Plus: Unconsolidated Equity Investments", "=C19", "=C19", "EUR M", "€0M"),
        (57, "Implied Equity Value (EUR M)", "=B49+SUM(B52:B56)", "=C49+SUM(C52:C56)", "EUR M", "Complete institutional bridge"),
        (58, "Fully Diluted Shares Outstanding (M)", "=C13", "=C13", "Millions", "Q3 2026A diluted share count (172.41M)"),
        (59, "Implied Share Price — Primary (ADS.DE, EUR)", "=B57/B58", "=C57/C58", "EUR/sh", "Intrinsic fair value per ordinary share (EUR)"),
        (60, "Implied Share Price — US OTC (ADDDF, USD)", "=B59*$C$10*$C$12", "=C59*$C$10*$C$12", "USD/sh", "EUR intrinsic value × EURUSD=X (1.097213) × 1:1 parity"),
        (61, "Implied Upside / (Downside) vs. ADS.DE Spot (€173.85)", "=B59/$C$9-1", "=C59/$C$9-1", "%", "Expected 12M price return vs. 2026-11-27 XETRA close"),
    ]
    for r, lbl, f_perp, f_exit, unit, note in bridge_rows:
        is_key = r in (49, 57, 59, 60)
        set_cell(ws_dcf, r, 1, lbl, font=F_FORM_BOLD if is_key else (F_ITALIC if lbl.startswith("  ") else F_FORM),
                 fill=TOTAL_FILL if r in (49, 59) else (SUBHDR_FILL if r == 57 else None),
                 border=BORDER_TOTAL if r in (49, 59) else (BORDER_SUBTOTAL if r == 57 else BORDER_DATA), align="left")
        fmt_b = FMT_EUR_1
        fmt_c = FMT_EUR_1
        if r == 47:
            fmt_b = fmt_c = "0.0000"
        elif r in (50, 61):
            fmt_b = fmt_c = FMT_PCT
        elif r == 51:
            fmt_b, fmt_c = FMT_MULT, FMT_PCT2
        elif r == 58:
            fmt_b = fmt_c = FMT_SHARES
        elif r == 59:
            fmt_b = fmt_c = FMT_EPS
        elif r == 60:
            fmt_b = fmt_c = FMT_USD
        set_cell(ws_dcf, r, 2, f_perp, font=F_FORM_BOLD if is_key else F_FORM,
                 fill=TOTAL_FILL if r in (49, 59) else (SUBHDR_FILL if r == 57 else None),
                 fmt=fmt_b, border=BORDER_TOTAL if r in (49, 59) else (BORDER_SUBTOTAL if r == 57 else BORDER_DATA))
        set_cell(ws_dcf, r, 3, f_exit, font=F_FORM_BOLD if is_key else F_FORM,
                 fill=TOTAL_FILL if r in (49, 59) else (SUBHDR_FILL if r == 57 else None),
                 fmt=fmt_c, border=BORDER_TOTAL if r in (49, 59) else (BORDER_SUBTOTAL if r == 57 else BORDER_DATA))
        set_cell(ws_dcf, r, 4, unit, font=F_FORM, align="center")
        set_cell(ws_dcf, r, 5, note, font=F_ITALIC, align="left")

    add_defined_name(wb, "PV_TerminalValue", "DCF", "B48")
    add_defined_name(wb, "EnterpriseValue", "DCF", "B49")

    # Section 4: Centered Live-Formula 5×5 Sensitivity Table #1 — WACC vs. Terminal Growth (Rows 64..71)
    # ZERO What-If Data Tables! Pure live SUMPRODUCT DCF formulas in all 25 cells!
    style_section(ws_dcf, 64, 8, "4. LIVE 5×5 SENSITIVITY TABLE — IMPLIED SHARE PRICE (EUR): WACC vs. TERMINAL GROWTH (g)")
    set_cell(ws_dcf, 65, 2, "WACC \\ Terminal g", font=F_HDR, fill=SUBHDR_FILL, align="center")
    g_offsets = [-0.0050, -0.0025, 0.0, 0.0025, 0.0050]
    w_offsets = [-0.0100, -0.0050, 0.0, 0.0050, 0.0100]
    for j, goff in enumerate(g_offsets):
        col = 3 + j  # C..G
        expr = f"=$C$22{goff:+.4f}" if goff != 0 else "=$C$22"
        set_cell(ws_dcf, 65, col, expr, font=F_HDR, fill=TOTAL_FILL if j == 2 else SUBHDR_FILL, fmt=FMT_PCT2, align="right")

    for i, woff in enumerate(w_offsets):
        r = 66 + i  # Rows 66..70 (center row 68, center col E=5 -> E68 == B59!)
        w_expr = f"=$C$21{woff:+.4f}" if woff != 0 else "=$C$21"
        set_cell(ws_dcf, r, 2, w_expr, font=F_HDR, fill=TOTAL_FILL if i == 2 else SUBHDR_FILL, fmt=FMT_PCT2, align="right")
        for j in range(5):
            col = 3 + j
            cl = get_column_letter(col)
            # Full live DCF recalculation using SUMPRODUCT over UFCF ($C$36:$G$36) and Period ($C$39:$G$39),
            # plus mid-year Perpetuity TV discounted at $G$39 (4.5 yrs), plus equity bridge ($B$52:$B$56) / $B$58!
            formula = (
                f'=IF($B{r}<={cl}$65,"NM",'
                f'(SUMPRODUCT($C$36:$G$36,1/(1+$B{r})^$C$39:$G$39)'
                f'+($G$36*(1+{cl}$65)/($B{r}-{cl}$65))/(1+$B{r})^$G$39'
                f'+SUM($B$52:$B$56))/$B$58)'
            )
            is_center = (i == 2 and j == 2)
            set_cell(ws_dcf, r, col, formula, font=F_FORM_BOLD if is_center else F_FORM,
                     fill=TOTAL_FILL if is_center else WHITE_FILL, fmt=FMT_EPS,
                     border=BORDER_TOTAL if is_center else BORDER_DATA)

    # Section 5: Secondary Live 5×5 Sensitivity Table — WACC vs. Exit EV/EBITDA Multiple (Rows 73..79)
    style_section(ws_dcf, 73, 8, "5. LIVE 5×5 SENSITIVITY TABLE — IMPLIED SHARE PRICE (EUR): WACC vs. EXIT EV/EBITDA MULTIPLE")
    set_cell(ws_dcf, 74, 2, "WACC \\ Exit Mult.", font=F_HDR, fill=SUBHDR_FILL, align="center")
    m_offsets = [-2.0, -1.0, 0.0, 1.0, 2.0]
    for j, moff in enumerate(m_offsets):
        col = 3 + j
        expr = f"=$C$23{moff:+.1f}" if moff != 0 else "=$C$23"
        set_cell(ws_dcf, 74, col, expr, font=F_HDR, fill=TOTAL_FILL if j == 2 else SUBHDR_FILL, fmt=FMT_MULT, align="right")
    for i, woff in enumerate(w_offsets):
        r = 75 + i
        w_expr = f"=$C$21{woff:+.4f}" if woff != 0 else "=$C$21"
        set_cell(ws_dcf, r, 2, w_expr, font=F_HDR, fill=TOTAL_FILL if i == 2 else SUBHDR_FILL, fmt=FMT_PCT2, align="right")
        for j in range(5):
            col = 3 + j
            cl = get_column_letter(col)
            # Strict end-of-year ($G$39 + 0.5 = 5.0 yrs) discounting for Exit Multiple TV!
            formula = (
                f'=(SUMPRODUCT($C$36:$G$36,1/(1+$B{r})^$C$39:$G$39)'
                f'+($G$38*{cl}$74)/(1+$B{r})^($G$39+0.5)'
                f'+SUM($C$52:$C$56))/$C$58'
            )
            is_center = (i == 2 and j == 2)
            set_cell(ws_dcf, r, col, formula, font=F_FORM_BOLD if is_center else F_FORM,
                     fill=TOTAL_FILL if is_center else WHITE_FILL, fmt=FMT_EPS,
                     border=BORDER_TOTAL if is_center else BORDER_DATA)

    # =========================================================================
    # TAB 8: COMPARABLE COMPANIES (9 Global Sportswear Peers + adidas AG, Normalized to EUR M)
    # =========================================================================
    style_banner(ws_comp, 1, 14, "GLOBAL SPORTSWEAR & ATHLETIC FOOTWEAR — COMPARABLE COMPANY ANALYSIS (EUR Millions)")
    set_cell(ws_comp, 2, 1, "Market Anchor: 2026-11-27 | All local financials & market caps converted to EUR M at live 2026-11-27 FX (EUR/USD 1.0972, CHF/EUR 1.0921, HKD/EUR 0.1163, CNY/EUR 0.1368, JPY/EUR 0.005723).",
             font=F_ITALIC, border=None, align="left")

    # Part 1: Operating Metrics & Capital Structure (Rows 4..21)
    style_section(ws_comp, 4, 14, "1. OPERATING STATISTICS & VALUATION MULTIPLES (LTM & FORWARD, EUR MILLIONS)")
    comp_hdrs = [
        "Company", "Ticker", "Market Cap (€M)", "Gross Debt (€M)", "Cash (€M)", "NCI (€M)",
        "Enterprise Value (€M)", "LTM Revenue (€M)", "Rev Growth (%)", "Gross Margin (%)",
        "EBITDA (€M)", "EBITDA Margin (%)", "EV / Rev (LTM)", "EV / EBITDA (LTM)"
    ]
    # Add P/E (LTM) and Forward P/E in Cols O & P (expand to 16 cols!)
    comp_hdrs += ["P/E (LTM)", "Fwd P/E (NTM)"]
    ws_comp.unmerge_cells("A1:N1")
    style_banner(ws_comp, 1, 16, "GLOBAL SPORTSWEAR & ATHLETIC FOOTWEAR — COMPARABLE COMPANY ANALYSIS (EUR Millions)")
    style_section(ws_comp, 4, 16, "1. GLOBAL ATHLETIC FOOTWEAR & APPAREL PEER GROUP (AS OF 2026-11-27, EUR MILLIONS)")
    style_col_headers(ws_comp, 5, comp_hdrs)

    # Clean verified yfinance 2026-11-27 peer inputs (EUR M, exact from peer_comps_eur_clean.json):
    # (Name, Ticker, MCap, GrossDebt, Cash, NCI, LTM_Rev, RevGrowth, GrossMargin, LTM_EBITDA, LTM_NI_to_Common_or_None, Fwd_PE_or_None)
    peers_rows = [
        ("Nike, Inc.", "NKE", 50520.5, 10139.3, 7626.6, 0.0, 41825.1, -0.043, 0.434, 4459.5, 2819.1, 27.24),
        ("ANTA Sports Products", "2020.HK", 26554.8, 4286.8, 6109.5, 1063.3, 11650.9, 0.129, 0.623, 3053.4, 2194.6, 12.54),
        ("ASICS Corporation", "7936.T", 17524.1, 536.3, 832.9, 8.5, 5671.6, 0.218, 0.575, 1275.1, 727.7, 42.99),
        ("Amer Sports, Inc.", "AS", 16576.3, 1014.1, 608.9, 31.3, 7153.0, 0.235, 0.612, 1254.8, 585.9, 19.19),
        ("lululemon athletica", "LULU", 11401.9, 1951.4, 1266.6, 0.0, 10111.0, -0.043, 0.549, 2172.7, 1292.7, 12.53),
        ("Deckers Outdoor Corp.", "DECK", 10576.6, 491.7, 1102.5, 0.0, 5082.9, 0.035, 0.589, 1265.4, 965.9, 10.61),
        ("On Holding AG", "ONON", 9692.3, 800.1, 1462.3, 0.0, 3666.6, 0.172, 0.668, 634.6, 480.5, 15.35),
        ("PUMA SE", "PUM.DE", 3428.5, 2611.5, 352.9, 0.0, 6895.6, -0.050, 0.465, -23.1, -185.0, None),
        ("Under Armour, Inc.", "UAA", 1902.6, 1233.7, 259.3, 0.0, 4409.9, -0.069, 0.455, 132.1, -45.0, 27.65),
    ]
    # Note: PUMA Fwd P/E is ~90x (trough/distressed earnings -> "NM" so quartile stats aren't skewed by distressed multiple!).
    # Write 9 peers in Rows 6..14
    for idx, (nm, tk, mcap, dbt, csh, nci, rev, gr, gm, ebitda, ni, fpe) in enumerate(peers_rows):
        r = 6 + idx
        set_cell(ws_comp, r, 1, nm, font=F_FORM_BOLD, align="left")
        set_cell(ws_comp, r, 2, tk, font=F_FORM, align="center")
        set_cell(ws_comp, r, 3, mcap, font=F_INPUT, fill=INPUT_FILL, fmt=FMT_EUR_1,
                 comment=f"Source: Yahoo Finance 2026-11-27 close & multi-class Market Cap converted to EUR M." if idx == 0 else None)
        set_cell(ws_comp, r, 4, dbt, font=F_INPUT, fill=INPUT_FILL, fmt=FMT_EUR_1)
        set_cell(ws_comp, r, 5, csh, font=F_INPUT, fill=INPUT_FILL, fmt=FMT_EUR_1)
        set_cell(ws_comp, r, 6, nci, font=F_INPUT, fill=INPUT_FILL, fmt=FMT_EUR_1)
        # Col 7 (G): Enterprise Value = MCap + Gross Debt + NCI - Cash
        set_cell(ws_comp, r, 7, f"=C{r}+D{r}+F{r}-E{r}", font=F_FORM_BOLD, fmt=FMT_EUR_1)
        set_cell(ws_comp, r, 8, rev, font=F_INPUT, fill=INPUT_FILL, fmt=FMT_EUR_1)
        set_cell(ws_comp, r, 9, gr, font=F_INPUT, fill=INPUT_FILL, fmt=FMT_PCT)
        set_cell(ws_comp, r, 10, gm, font=F_INPUT, fill=INPUT_FILL, fmt=FMT_PCT)
        set_cell(ws_comp, r, 11, ebitda, font=F_INPUT, fill=INPUT_FILL, fmt=FMT_EUR_1)
        set_cell(ws_comp, r, 12, f"=IF(H{r}<=0,\"NM\",K{r}/H{r})", font=F_FORM, fmt=FMT_PCT)
        set_cell(ws_comp, r, 13, f"=IF(H{r}<=0,\"NM\",IFERROR(G{r}/H{r},\"NM\"))", font=F_FORM, fmt=FMT_MULT)
        set_cell(ws_comp, r, 14, f"=IF(K{r}<=0,\"NM\",IFERROR(G{r}/K{r},\"NM\"))", font=F_FORM, fmt=FMT_MULT)
        # LTM P/E: store NI in hidden helper or compute cleanly via formula? Better: put LTM NI as input in Col 17 (Q) or visible!
        # Let's avoid hidden columns (audit-xls checks for hidden columns/rows!) -> put LTM P/E directly from MCap / NI using visible Col 17? Wait, better: make LTM Net Income visible in Col 12? No, keep 16 clean visible columns + Col 17 = LTM Net Income (€M) so P/E is a live formula `=IF(Q6<=0,"NM",IFERROR(C6/Q6,"NM"))`!
        set_cell(ws_comp, r, 15, f"=IF(Q{r}<=0,\"NM\",IFERROR(C{r}/Q{r},\"NM\"))", font=F_FORM, fmt=FMT_MULT)
        if fpe is not None:
            set_cell(ws_comp, r, 16, fpe, font=F_INPUT, fill=INPUT_FILL, fmt=FMT_MULT,
                     comment="Source: Yahoo Finance consensus NTM Forward P/E as of 2026-11-27." if idx == 0 else None)
        else:
            set_cell(ws_comp, r, 16, "NM", font=F_ITALIC, align="right", comment="PUMA distressed trough earnings (~90x) marked NM.")
        set_cell(ws_comp, r, 17, ni, font=F_INPUT, fill=INPUT_FILL, fmt=FMT_EUR_1)

    # Add Col 17 header ("LTM Net Income (€M)") cleanly
    ws_comp.unmerge_cells("A1:P1")
    style_banner(ws_comp, 1, 17, "GLOBAL SPORTSWEAR & ATHLETIC FOOTWEAR — COMPARABLE COMPANY ANALYSIS (EUR Millions)")
    style_section(ws_comp, 4, 17, "1. GLOBAL ATHLETIC FOOTWEAR & APPAREL PEER GROUP (AS OF 2026-11-27, EUR MILLIONS)")
    set_cell(ws_comp, 5, 17, "LTM Net Income (€M)", font=F_HDR, fill=SUBHDR_FILL, border=BORDER_SUBTOTAL, align="right")

    # Blank row 15 for separation; Statistics block Rows 16..20 (Max, 75th, Median, 25th, Min)
    stat_defs = [
        (16, "Maximum", "MAX"),
        (17, "75th Percentile", "QUARTILE_3"),
        (18, "Median (Peer Benchmark)", "MEDIAN"),
        (19, "25th Percentile", "QUARTILE_1"),
        (20, "Minimum", "MIN"),
    ]
    for r, lbl, fn in stat_defs:
        is_med = (r == 18)
        set_cell(ws_comp, r, 1, lbl, font=F_FORM_BOLD if is_med else F_FORM, fill=TOTAL_FILL if is_med else INPUT_FILL, align="left")
        set_cell(ws_comp, r, 2, "", fill=TOTAL_FILL if is_med else INPUT_FILL)
        for col in range(3, 18):
            cl = get_column_letter(col)
            if col in (3, 4, 5, 6, 7, 8, 11, 17):  # size metrics -> dash
                set_cell(ws_comp, r, col, "—", font=F_ITALIC, fill=TOTAL_FILL if is_med else INPUT_FILL, align="center")
            else:
                if fn == "QUARTILE_3":
                    expr = f"=QUARTILE({cl}6:{cl}14,3)"
                elif fn == "QUARTILE_1":
                    expr = f"=QUARTILE({cl}6:{cl}14,1)"
                else:
                    expr = f"={fn}({cl}6:{cl}14)"
                fmt = FMT_PCT if col in (9, 10, 12) else FMT_MULT
                set_cell(ws_comp, r, col, expr, font=F_FORM_BOLD if is_med else F_FORM,
                         fill=TOTAL_FILL if is_med else INPUT_FILL, fmt=fmt,
                         border=BORDER_TOTAL if is_med else BORDER_DATA)

    # Row 22: adidas AG (Target — Linked Live to Statements & DCF!)
    set_cell(ws_comp, 22, 1, "adidas AG (Subject — LTM Q3 26A / FY27E Fwd)", font=F_FORM_BOLD, fill=TOTAL_FILL, border=BORDER_TOTAL, align="left")
    set_cell(ws_comp, 22, 2, "ADS.DE / ADDDF", font=F_FORM_BOLD, fill=TOTAL_FILL, border=BORDER_TOTAL, align="center")
    set_cell(ws_comp, 22, 3, "=DCF!C14", font=F_LINK_BOLD, fill=TOTAL_FILL, fmt=FMT_EUR_1, border=BORDER_TOTAL)
    set_cell(ws_comp, 22, 4, "=DCF!C15", font=F_LINK_BOLD, fill=TOTAL_FILL, fmt=FMT_EUR_1, border=BORDER_TOTAL)
    set_cell(ws_comp, 22, 5, "=DCF!C18", font=F_LINK_BOLD, fill=TOTAL_FILL, fmt=FMT_EUR_1, border=BORDER_TOTAL)
    set_cell(ws_comp, 22, 6, "=DCF!C17", font=F_LINK_BOLD, fill=TOTAL_FILL, fmt=FMT_EUR_1, border=BORDER_TOTAL)
    set_cell(ws_comp, 22, 7, "=C22+D22+F22-E22", font=F_FORM_BOLD, fill=TOTAL_FILL, fmt=FMT_EUR_1, border=BORDER_TOTAL)
    set_cell(ws_comp, 22, 8, "='Income Statement'!F5", font=F_LINK_BOLD, fill=TOTAL_FILL, fmt=FMT_EUR_1, border=BORDER_TOTAL)
    set_cell(ws_comp, 22, 9, "='Income Statement'!F6", font=F_LINK_BOLD, fill=TOTAL_FILL, fmt=FMT_PCT, border=BORDER_TOTAL)
    set_cell(ws_comp, 22, 10, "='Income Statement'!F9", font=F_LINK_BOLD, fill=TOTAL_FILL, fmt=FMT_PCT, border=BORDER_TOTAL)
    set_cell(ws_comp, 22, 11, "='Income Statement'!F41", font=F_LINK_BOLD, fill=TOTAL_FILL, fmt=FMT_EUR_1, border=BORDER_TOTAL)
    set_cell(ws_comp, 22, 12, "=K22/H22", font=F_FORM_BOLD, fill=TOTAL_FILL, fmt=FMT_PCT, border=BORDER_TOTAL)
    set_cell(ws_comp, 22, 13, "=G22/H22", font=F_FORM_BOLD, fill=TOTAL_FILL, fmt=FMT_MULT, border=BORDER_TOTAL)
    set_cell(ws_comp, 22, 14, "=G22/K22", font=F_FORM_BOLD, fill=TOTAL_FILL, fmt=FMT_MULT, border=BORDER_TOTAL)
    set_cell(ws_comp, 22, 15, "=C22/Q22", font=F_FORM_BOLD, fill=TOTAL_FILL, fmt=FMT_MULT, border=BORDER_TOTAL)
    # Forward P/E = ADS.DE Spot / FY2027E Cont. Ops Diluted EPS (IS!H34)
    set_cell(ws_comp, 22, 16, "=DCF!C9/'Income Statement'!H34", font=F_FORM_BOLD, fill=TOTAL_FILL, fmt=FMT_MULT, border=BORDER_TOTAL)
    set_cell(ws_comp, 22, 17, "='Income Statement'!F30", font=F_LINK_BOLD, fill=TOTAL_FILL, fmt=FMT_EUR_1, border=BORDER_TOTAL)

    # Part 2: Implied Trading Comps Valuation for adidas AG (Rows 25..33)
    style_section(ws_comp, 25, 17, "2. IMPLIED TRADING COMPS VALUATION FOR adidas AG (EUR PER SHARE)")
    style_col_headers(ws_comp, 26, ["Methodology", "adidas Metric (EUR M / €)", "Low Multiple", "Base Multiple", "High Multiple", "Implied Low (€/sh)", "Implied Base (€/sh)", "Implied High (€/sh)", "Rationale"])
    # Method A: FY2026E EV/EBITDA (Base 11.0x vs Peer Median 12.7x, Low 9.5x, High 12.5x) -> anchored to FY26E IFRS EBITDA (IS!G41)
    set_cell(ws_comp, 27, 1, "EV / FY2026E EBITDA", font=F_FORM_BOLD, align="left")
    set_cell(ws_comp, 27, 2, "='Income Statement'!G41", font=F_LINK, fmt=FMT_EUR_1)
    set_cell(ws_comp, 27, 3, 9.5, font=F_INPUT, fill=INPUT_FILL, fmt=FMT_MULT, comment="[ASSUMPTION] 9.5x Low (modest premium to 25th pct 8.3x).")
    set_cell(ws_comp, 27, 4, 11.0, font=F_INPUT, fill=INPUT_FILL, fmt=FMT_MULT, comment="[ASSUMPTION] 11.0x Base (~1.7x discount to 12.7x peer median LTM EV/EBITDA reflecting European wholesale normalization).")
    set_cell(ws_comp, 27, 5, 12.5, font=F_INPUT, fill=INPUT_FILL, fmt=FMT_MULT, comment="[ASSUMPTION] 12.5x High (aligned with 12.7x peer median).")
    for idx_m, m_col in enumerate(["C", "D", "E"]):
        set_cell(ws_comp, 27, 6 + idx_m, f"=(B27*{m_col}27+SUM(DCF!$B$52:$B$56))/DCF!$C$13", font=F_FORM_BOLD if idx_m == 1 else F_FORM, fmt=FMT_EPS)
    set_cell(ws_comp, 27, 9, "Anchored on FY26E IFRS EBITDA; 11.0x Base reflects modest discount to 12.7x peer median", font=F_ITALIC, align="left")

    # Method B: FY2027E Forward P/E (Base 17.5x vs Peer Median 17.3x, Low 15.0x, High 20.0x) -> anchored to FY27E Cont. Ops Diluted EPS (IS!H34)
    set_cell(ws_comp, 28, 1, "Forward P/E (FY2027E Diluted EPS)", font=F_FORM_BOLD, align="left")
    set_cell(ws_comp, 28, 2, "='Income Statement'!H34", font=F_LINK, fmt=FMT_EPS)
    set_cell(ws_comp, 28, 3, 15.0, font=F_INPUT, fill=INPUT_FILL, fmt=FMT_MULT, comment="[ASSUMPTION] 15.0x Low (in line with On Holding 15.4x / discount to 17.3x peer median).")
    set_cell(ws_comp, 28, 4, 17.5, font=F_INPUT, fill=INPUT_FILL, fmt=FMT_MULT, comment="[ASSUMPTION] 17.5x Base (aligned with 17.3x ex-PUMA peer median Forward P/E).")
    set_cell(ws_comp, 28, 5, 20.0, font=F_INPUT, fill=INPUT_FILL, fmt=FMT_MULT, comment="[ASSUMPTION] 20.0x High (Amer Sports 19.2x / Nike trough 27.2x).")
    for idx_m, m_col in enumerate(["C", "D", "E"]):
        set_cell(ws_comp, 28, 6 + idx_m, f"=B28*{m_col}28", font=F_FORM_BOLD if idx_m == 1 else F_FORM, fmt=FMT_EPS)
    set_cell(ws_comp, 28, 9, "Aligned with 17.3x peer median Forward P/E on FY27E post-buyback EPS", font=F_ITALIC, align="left")

    # Method C: EV / FY2026E Revenue (Cross-Check Only: 0% weight)
    set_cell(ws_comp, 29, 1, "EV / FY2026E Revenue (Cross-Check)", font=F_FORM, align="left")
    set_cell(ws_comp, 29, 2, "='Income Statement'!G5", font=F_LINK, fmt=FMT_EUR_1)
    set_cell(ws_comp, 29, 3, 1.2, font=F_INPUT, fill=INPUT_FILL, fmt=FMT_MULT)
    set_cell(ws_comp, 29, 4, 1.5, font=F_INPUT, fill=INPUT_FILL, fmt=FMT_MULT)
    set_cell(ws_comp, 29, 5, 1.9, font=F_INPUT, fill=INPUT_FILL, fmt=FMT_MULT)
    for idx_m, m_col in enumerate(["C", "D", "E"]):
        set_cell(ws_comp, 29, 6 + idx_m, f"=(B29*{m_col}29+SUM(DCF!$B$52:$B$56))/DCF!$C$13", font=F_FORM, fmt=FMT_EPS)
    set_cell(ws_comp, 29, 9, "Cross-check only (Peer Median 1.96x includes higher-margin ASICS/ANTA/ONON)", font=F_ITALIC, align="left")

    # =========================================================================
    # TAB 9: VALUATION SUMMARY (Blended 12M Target Price, Rating, Football Field & Val_* Defined Names)
    # =========================================================================
    style_banner(ws_val, 1, 9, "adidas AG (XETRA: ADS.DE / OTCMKTS: ADDDF) — VALUATION SUMMARY & PRICE TARGET")
    set_cell(ws_val, 2, 1, "DRAFT — FOR INTERNAL ANALYST REVIEW ONLY (NOT INVESTMENT ADVICE) | Valuation Anchor: 2026-11-27 | Standardized Rating: Buy >= +15%, Hold -10% to +15%, Sell <= -10%",
             font=F_ITALIC, border=None, align="left")

    # Headline Box (Rows 4..16)
    style_section(ws_val, 4, 9, "1. HEADLINE RECOMMENDATION & DUAL-LISTING VALUATION SUMMARY (EUR & USD)")
    style_col_headers(ws_val, 5, ["Headline Metric", "Primary (ADS.DE, EUR)", "US OTC (ADDDF, USD)", "Notes / Reference", "", "", "", "", ""])

    val_head = [
        (6, "Investment Rating (Standardized Buy / Hold / Sell)", '=IF(B10>=0.15,"Buy",IF(B10<=-0.10,"Sell","Hold"))', "=B6", "Buy >= +15% | Hold -10% to +15% | Sell <= -10%", None, None),
        (7, "Current Share Price (As of 2026-11-27)", "=DCF!C9", "=DCF!C11", "XETRA close €173.85 | OTC ADDDF close $183.17 (FX parity $190.75)", FMT_EPS, FMT_USD),
        (8, "Blended 12-Month Target Price (Unrounded)", "=F25", "=B8*DCF!C10*DCF!C12", "Weighted average of DCF (50%), EV/EBITDA Comps (30%), Fwd P/E (20%)", FMT_EPS, FMT_USD),
        (9, "12-Month Target Price (Rounded Headline)", "=ROUND(B8,0)", "=ROUND(B9*DCF!C10*DCF!C12,2)", "Rounded to nearest €1.00; USD target bridged via live EURUSD=X 1.097213", FMT_EPS, FMT_USD),
        (10, "Implied 12-Month Price Return (%)", "=B9/B7-1", "=C9/(B7*DCF!C10*DCF!C12)-1", "Price appreciation vs. 2026-11-27 primary close (plus ~1.6% dividend yield)", FMT_PCT, FMT_PCT),
        (11, "Implied 12-Month Total Return (incl. Dividend Yield)", "=B10+('Income Statement'!E37/B7)", "=B11", "Includes €2.80/sh FY25 dividend (1.6% trailing yield; FY26E €3.36/sh = 1.9%)", FMT_PCT, FMT_PCT),
        (12, "Market Capitalization (Millions)", "=DCF!C14", "=B12*DCF!C10", "172.41M diluted shares × €173.85", FMT_EUR_1, FMT_EUR_1),
        (13, "Enterprise Value (Millions)", "=DCF!C20", "=B13*DCF!C10", "Market Cap + €5,984M Gross Debt (incl. IFRS 16) + €405M NCI - €1,651M Cash", FMT_EUR_1, FMT_EUR_1),
        (14, "WACC / Terminal Growth Rate (g)", "=WACC!C30", "=Scenarios!C83", "EUR Gross-Cap WACC | Base Perpetuity Growth Rate (g)", FMT_PCT2, FMT_PCT2),
        (15, "Spot FX Rate (EURUSD=X) / Ordinary Parity", "=DCF!C10", "=DCF!C12", "2026-11-27 EURUSD=X = 1.097213 | 1:1 ADDDF:ADS.DE share parity", FMT_FX, "0.0"),
    ]
    for r, lbl, fb, fc, note, fmtb, fmtc in val_head:
        is_hi = r in (6, 9, 10)
        set_cell(ws_val, r, 1, lbl, font=F_FORM_BOLD if is_hi else F_FORM, fill=TOTAL_FILL if is_hi else None, align="left")
        set_cell(ws_val, r, 2, fb, font=F_FORM_BOLD if is_hi else F_LINK, fill=TOTAL_FILL if is_hi else None,
                 fmt=fmtb, align="center" if r == 6 else "right", border=BORDER_TOTAL if is_hi else BORDER_DATA)
        set_cell(ws_val, r, 3, fc, font=F_FORM_BOLD if is_hi else F_FORM, fill=TOTAL_FILL if is_hi else None,
                 fmt=fmtc, align="center" if r == 6 else "right", border=BORDER_TOTAL if is_hi else BORDER_DATA)
        set_cell(ws_val, r, 4, note, font=F_ITALIC, align="left")

    # Section 2: Valuation Methodology Reconciliation & Football Field Inputs (Rows 18..27)
    style_section(ws_val, 18, 9, "2. MULTI-METHODOLOGY VALUATION RECONCILIATION & FOOTBALL FIELD (EUR PER SHARE)")
    style_col_headers(ws_val, 19, ["Valuation Methodology", "Low (€/sh)", "Base (€/sh)", "High (€/sh)", "Weight", "Weighted Base (€/sh)", "Implied Upside", "Basis / Range Definition", ""])

    # Row 20: DCF Perpetuity Growth (50% weight; Low/High = ±50bps WACC & ±25bps g -> D69 / F67 on DCF!)
    # Check DCF sensitivity coords:
    #   Row 66 = WACC -100bps, Row 67 = WACC -50bps, Row 68 = Base WACC, Row 69 = WACC +50bps, Row 70 = WACC +100bps
    #   Col C = g -50bps, Col D = g -25bps, Col E = Base g, Col F = g +25bps, Col G = g +50bps
    #   So ±50bps WACC & ±25bps g = Low D69, Base E68 (=B59), High F67!
    methods = [
        (20, "DCF — Perpetuity Growth (Primary)", "=DCF!D69", "=DCF!B59", "=DCF!F67", 0.50, "WACC ±50 bps (7.47%–8.47%), g ±25 bps (2.25%–2.75%)"),
        (21, "Trading Comps — EV / FY2026E EBITDA", "='Comparable Companies'!F27", "='Comparable Companies'!G27", "='Comparable Companies'!H27", 0.30, "9.5x – 11.0x – 12.5x FY26E IFRS EBITDA (vs. 12.7x peer median)"),
        (22, "Trading Comps — Forward P/E (FY2027E EPS)", "='Comparable Companies'!F28", "='Comparable Companies'!G28", "='Comparable Companies'!H28", 0.20, "15.0x – 17.5x – 20.0x FY27E Diluted EPS (vs. 17.3x peer median)"),
        (23, "DCF — Exit Multiple Cross-Check (0% Wt)", "=DCF!D78", "=DCF!C59", "=DCF!F76", 0.00, "Cross-check: 10.5x – 11.5x – 12.5x FY30E EBITDA, end-of-year (5.0y)"),
        (24, "52-Week Trading Range — XETRA: ADS.DE (0% Wt)", 129.95, 173.85, 188.80, 0.00, "Market reference only (Yahoo Finance 52W range as of 2026-11-27)"),
    ]
    for r, nm, lo, ba, hi, wt, desc in methods:
        is_inp_row = (r == 24)
        set_cell(ws_val, r, 1, nm, font=F_FORM_BOLD if wt > 0 else F_FORM, align="left")
        set_cell(ws_val, r, 2, lo, font=F_INPUT if is_inp_row else F_LINK, fill=INPUT_FILL if is_inp_row else None, fmt=FMT_EPS)
        set_cell(ws_val, r, 3, ba, font=F_INPUT if is_inp_row else F_LINK_BOLD, fill=INPUT_FILL if is_inp_row else None, fmt=FMT_EPS)
        set_cell(ws_val, r, 4, hi, font=F_INPUT if is_inp_row else F_LINK, fill=INPUT_FILL if is_inp_row else None, fmt=FMT_EPS)
        set_cell(ws_val, r, 5, wt, font=F_INPUT, fill=INPUT_FILL, fmt=FMT_PCT,
                 comment="[ASSUMPTION] Institutional valuation weight (50% intrinsic DCF / 50% relative peer comps)." if r == 20 else None)
        set_cell(ws_val, r, 6, f"=C{r}*E{r}", font=F_FORM_BOLD if wt > 0 else F_FORM, fmt=FMT_EPS)
        set_cell(ws_val, r, 7, f"=C{r}/$B$7-1", font=F_FORM, fmt=FMT_PCT)
        set_cell(ws_val, r, 8, desc, font=F_ITALIC, align="left")

    # Row 25: Blended Total
    set_cell(ws_val, 25, 1, "Blended 12-Month Target Price (Weighted Sum)", font=F_FORM_BOLD, fill=TOTAL_FILL, border=BORDER_TOTAL, align="left")
    set_cell(ws_val, 25, 2, "=SUMPRODUCT(B20:B24,E20:E24)", font=F_FORM_BOLD, fill=TOTAL_FILL, fmt=FMT_EPS, border=BORDER_TOTAL)
    set_cell(ws_val, 25, 3, "=SUMPRODUCT(C20:C24,E20:E24)", font=F_FORM_BOLD, fill=TOTAL_FILL, fmt=FMT_EPS, border=BORDER_TOTAL)
    set_cell(ws_val, 25, 4, "=SUMPRODUCT(D20:D24,E20:E24)", font=F_FORM_BOLD, fill=TOTAL_FILL, fmt=FMT_EPS, border=BORDER_TOTAL)
    set_cell(ws_val, 25, 5, "=SUM(E20:E24)", font=F_FORM_BOLD, fill=TOTAL_FILL, fmt=FMT_PCT, border=BORDER_TOTAL)
    set_cell(ws_val, 25, 6, "=SUM(F20:F24)", font=F_FORM_BOLD, fill=TOTAL_FILL, fmt=FMT_EPS, border=BORDER_TOTAL)
    set_cell(ws_val, 25, 7, "=F25/$B$7-1", font=F_FORM_BOLD, fill=TOTAL_FILL, fmt=FMT_PCT, border=BORDER_TOTAL)
    set_cell(ws_val, 25, 8, "Weights sum strictly to 100.0%", font=F_ITALIC, fill=TOTAL_FILL, border=BORDER_TOTAL, align="left")

    # Section 3: Probability-Weighted Scenario Cross-Check (Rows 27..33)
    style_section(ws_val, 27, 9, "3. SCENARIO PROBABILITY-WEIGHTED CROSS-CHECK (BEAR / BASE / BULL)")
    style_col_headers(ws_val, 28, ["Scenario", "Probability", "FY25–30E Rev CAGR", "FY30E EBIT Margin", "DCF Perp. (€/sh)", "Blended Target (€/sh)", "Blended Target ($/sh)", "Weighted Contrib. (€)", ""])
    sc_prob_rows = [
        (29, "Bear Case (Case = 1)", 0.20, 0.037, 0.0828, 134.93, 148.00, "Terrace fatigue, Europe wholesale discounting & tariff drag"),
        (30, "Base Case (Case = 2)", 0.60, 0.0706, 0.1102, "=DCF!B59", "=B9", "9%-10% FY26 growth, >10% EBIT by FY27E-28E, €1B+ buybacks"),
        (31, "Bull Case (Case = 3)", 0.20, 0.0948, 0.1349, 389.38, 312.00, "World Cup halo, Running share gains vs. Nike, 13.5% EBIT"),
    ]
    for r, nm, prob, cagr, ebitm, dcf_p, bl_p, note in sc_prob_rows:
        is_base = (r == 30)
        set_cell(ws_val, r, 1, nm, font=F_FORM_BOLD if is_base else F_FORM, align="left")
        set_cell(ws_val, r, 2, prob, font=F_INPUT, fill=INPUT_FILL, fmt=FMT_PCT, comment="[ASSUMPTION] Scenario probability weight." if r == 29 else None)
        set_cell(ws_val, r, 3, cagr, font=F_INPUT, fill=INPUT_FILL, fmt=FMT_PCT)
        set_cell(ws_val, r, 4, ebitm, font=F_INPUT, fill=INPUT_FILL, fmt=FMT_PCT)
        set_cell(ws_val, r, 5, dcf_p, font=F_LINK_BOLD if is_base else F_INPUT, fill=None if is_base else INPUT_FILL, fmt=FMT_EPS)
        set_cell(ws_val, r, 6, bl_p, font=F_FORM_BOLD if is_base else F_INPUT, fill=None if is_base else INPUT_FILL, fmt=FMT_EPS)
        set_cell(ws_val, r, 7, f"=F{r}*DCF!$C$10*DCF!$C$12", font=F_FORM_BOLD if is_base else F_FORM, fmt=FMT_USD)
        set_cell(ws_val, r, 8, f"=B{r}*F{r}", font=F_FORM_BOLD if is_base else F_FORM, fmt=FMT_EPS)
        set_cell(ws_val, r, 9, note, font=F_ITALIC, align="left")
    set_cell(ws_val, 32, 1, "Probability-Weighted Expected Value (100%)", font=F_FORM_BOLD, fill=TOTAL_FILL, border=BORDER_TOTAL, align="left")
    set_cell(ws_val, 32, 2, "=SUM(B29:B31)", font=F_FORM_BOLD, fill=TOTAL_FILL, fmt=FMT_PCT, border=BORDER_TOTAL)
    set_cell(ws_val, 32, 3, "=SUMPRODUCT(B29:B31,C29:C31)", font=F_FORM_BOLD, fill=TOTAL_FILL, fmt=FMT_PCT, border=BORDER_TOTAL)
    set_cell(ws_val, 32, 4, "=SUMPRODUCT(B29:B31,D29:D31)", font=F_FORM_BOLD, fill=TOTAL_FILL, fmt=FMT_PCT, border=BORDER_TOTAL)
    set_cell(ws_val, 32, 5, "=SUMPRODUCT(B29:B31,E29:E31)", font=F_FORM_BOLD, fill=TOTAL_FILL, fmt=FMT_EPS, border=BORDER_TOTAL)
    set_cell(ws_val, 32, 6, "=SUM(H29:H31)", font=F_FORM_BOLD, fill=TOTAL_FILL, fmt=FMT_EPS, border=BORDER_TOTAL)
    set_cell(ws_val, 32, 7, "=F32*DCF!$C$10*DCF!$C$12", font=F_FORM_BOLD, fill=TOTAL_FILL, fmt=FMT_USD, border=BORDER_TOTAL)
    set_cell(ws_val, 32, 8, "=F32/$B$7-1", font=F_FORM_BOLD, fill=TOTAL_FILL, fmt=FMT_PCT, border=BORDER_TOTAL)
    set_cell(ws_val, 32, 9, "Closely corroborates €226.00 Base blended target", font=F_ITALIC, fill=TOTAL_FILL, border=BORDER_TOTAL, align="left")

    # Add Active Scenario Summary Table at bottom of Scenarios tab (Rows 87..94) + Probability-Weighted Check on Valuation Summary (Rows 28..34)
    style_section(ws_sc, 86, 9, "ACTIVE SCENARIO FINANCIAL & VALUATION OUTPUTS (LIVE LINKED)")
    style_col_headers(ws_sc, 87, ["Active Scenario Output", "FY2025A", "FY2026E", "FY2027E", "FY2028E", "FY2029E", "FY2030E", "5Y CAGR / Value", ""])
    sc_out_rows = [
        (88, "Net Sales (€M)", "='Income Statement'!E5", "='Income Statement'!G5", "='Income Statement'!H5", "='Income Statement'!I5", "='Income Statement'!J5", "='Income Statement'!K5", "=(G88/B88)^(1/5)-1", FMT_EUR_M, FMT_PCT),
        (89, "Gross Margin (%)", "='Income Statement'!E9", "='Income Statement'!G9", "='Income Statement'!H9", "='Income Statement'!I9", "='Income Statement'!J9", "='Income Statement'!K9", "=G89-B89", FMT_PCT, FMT_PCT),
        (90, "Operating Profit — EBIT (€M)", "='Income Statement'!E18", "='Income Statement'!G18", "='Income Statement'!H18", "='Income Statement'!I18", "='Income Statement'!J18", "='Income Statement'!K18", "=(G90/B90)^(1/5)-1", FMT_EUR_M, FMT_PCT),
        (91, "Operating Margin (%)", "='Income Statement'!E19", "='Income Statement'!G19", "='Income Statement'!H19", "='Income Statement'!I19", "='Income Statement'!J19", "='Income Statement'!K19", "=G91-B91", FMT_PCT, FMT_PCT),
        (92, "IFRS EBITDA (€M)", "='Income Statement'!E41", "='Income Statement'!G41", "='Income Statement'!H41", "='Income Statement'!I41", "='Income Statement'!J41", "='Income Statement'!K41", "=(G92/B92)^(1/5)-1", FMT_EUR_M, FMT_PCT),
        (93, "Diluted EPS — Cont. Ops (€)", "='Income Statement'!E34", "='Income Statement'!G34", "='Income Statement'!H34", "='Income Statement'!I34", "='Income Statement'!J34", "='Income Statement'!K34", "=(G93/B93)^(1/5)-1", FMT_EPS, FMT_PCT),
        (94, "Adjusted Post-Lease FCF (€M)", "='Cash Flow Statement'!E37", "='Cash Flow Statement'!F37", "='Cash Flow Statement'!G37", "='Cash Flow Statement'!H37", "='Cash Flow Statement'!I37", "='Cash Flow Statement'!J37", "=SUM(C94:G94)", FMT_EUR_M, FMT_EUR_M),
        (95, "Active Implied DCF Share Price (EUR / USD)", "—", "—", "—", "—", "—", "=DCF!B59", "=DCF!B60", FMT_EPS, FMT_USD),
    ]
    for r, lbl, c2, c3, c4, c5, c6, c7, c8, fmt1, fmt2 in sc_out_rows:
        set_cell(ws_sc, r, 1, lbl, font=F_FORM_BOLD if r in (88, 90, 95) else F_FORM, align="left")
        for idx_c, expr in enumerate([c2, c3, c4, c5, c6, c7]):
            set_cell(ws_sc, r, 2 + idx_c, expr, font=F_LINK_BOLD if r in (88, 90, 95) else F_LINK,
                     fmt=fmt1 if expr != "—" else None, align="center" if expr == "—" else "right")
        set_cell(ws_sc, r, 8, c8, font=F_FORM_BOLD, fill=TOTAL_FILL if r == 95 else None, fmt=fmt2)

    # Register ALL Schema-Locked Workbook Defined Names for verify_coverage.py!
    add_defined_name(wb, "Val_AsOfDate", "DCF", "C8")
    add_defined_name(wb, "Val_CurrentPrice", "DCF", "C9")
    add_defined_name(wb, "Val_FXRate", "DCF", "C10")
    add_defined_name(wb, "Val_ADR_Ratio", "DCF", "C12")
    add_defined_name(wb, "Val_DilutedShares", "DCF", "C13")
    add_defined_name(wb, "Val_MarketCap", "DCF", "C14")
    add_defined_name(wb, "Val_GrossDebt", "DCF", "C15")
    add_defined_name(wb, "Val_Preferred", "DCF", "C16")
    add_defined_name(wb, "Val_NCI", "DCF", "C17")
    add_defined_name(wb, "Val_CashAndSTInv", "DCF", "C18")
    add_defined_name(wb, "Val_CurrentEV", "DCF", "C20")
    add_defined_name(wb, "Val_TargetPrice_Raw", "Valuation Summary", "B8")
    add_defined_name(wb, "Val_TargetPrice_Rounded", "Valuation Summary", "B9")
    add_defined_name(wb, "Val_ImpliedReturn", "Valuation Summary", "B10")

    # Set clean column widths across all 9 tabs (zero ### truncation!)
    set_widths(ws_rev, {1: 42, **{c: 13 for c in range(2, 12)}})
    set_widths(ws_is, {1: 46, **{c: 13 for c in range(2, 12)}})
    set_widths(ws_cf, {1: 48, **{c: 13 for c in range(2, 11)}})
    set_widths(ws_bs, {1: 48, **{c: 13 for c in range(2, 12)}})
    set_widths(ws_sc, {1: 42, 2: 12, 3: 13, 4: 13, 5: 13, 6: 13, 7: 13, 8: 13, 9: 52})
    set_widths(ws_wacc, {1: 46, 2: 12, 3: 15, 4: 12, 5: 56})
    set_widths(ws_dcf, {1: 48, 2: 24, 3: 24, 4: 14, 5: 16, 6: 14, 7: 14, 8: 22})
    set_widths(ws_comp, {1: 30, 2: 13, **{c: 13 for c in range(3, 18)}})
    set_widths(ws_val, {1: 46, 2: 18, 3: 18, 4: 18, 5: 12, 6: 18, 7: 14, 8: 52, 9: 10})

    return wb


def main() -> None:
    OUT_PATH.parent.mkdir(parents=True, exist_ok=True)
    wb = build_workbook(case_init=2)
    wb.save(OUT_PATH)
    print(f"Saved {OUT_PATH}")


if __name__ == "__main__":
    main()

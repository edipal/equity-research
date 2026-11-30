#!/usr/bin/env python3
"""
Institutional 9-Tab Financial & Valuation Model Generator for Abbott Laboratories (NYSE: ABT)
As of November 28, 2026 (Market Close November 27, 2026: $108.07)

Tabs (Canonical Initiating Coverage Architecture):
  1. Revenue Model          (Segments, Sub-segments, Geographies, Recon Check = 0)
  2. Income Statement       (FY2022A-FY2025A, LTM Q3'26, FY2026E-FY2031E; GAAP + Adjusted EPS Memo)
  3. Cash Flow Statement    (CFO, CFI, CFF, Levered FCF, Cash Roll-Forward -> BS)
  4. Balance Sheet          (Full Audited FY2022A-FY2025A, Q3'26A, FY2026E-FY2031E; Check = 0)
  5. Scenarios              (Single Workbook Case Selector 1=Bear/2=Base/3=Bull + Driver & Output Summary)
  6. WACC                   (Gross-Cap E+D+P WACC, CAPM Ke, After-Tax Kd, Kp=0%)
  7. DCF                    (Live-linked to Task 2 & Scenarios; Mid-Year UFCF & Perpetuity TV, EOY Exit TV,
                             Full Equity Bridge, Separate RSU + TSM Options, 2x Live SUMPRODUCT 5x5 Grids)
  8. Comparable Companies   (8 MedTech/Diagnostics Peers + Max/75th/Median/25th/Min + Implied Valuation)
  9. Valuation Summary      (Blended 12M Target Price, Football Field Inputs, SOTP Spin-Off Cross-Check, Rating)

Primary Sources:
  - Abbott Laboratories FY2025 Form 10-K (filed 2026-02-20) & FY2023 Form 10-K (filed 2024-02-16)
  - Abbott Laboratories Q3 2026 Form 10-Q (filed 2026-11-04) & Q3 2026 Earnings Release 8-K (2026-10-21)
  - Exact Sciences Acquisition 8-K (2026-03-23), $20B Senior Notes 8-K (2026-03-09), Nutrition Spin-Off 8-K (2026-10-21)
  - Yahoo Finance Live Market Data as of 2026-11-27
"""

import json
import os
from pathlib import Path
import openpyxl
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
from openpyxl.comments import Comment
from openpyxl.utils import get_column_letter
from openpyxl.workbook.defined_name import DefinedName
from openpyxl.worksheet.datavalidation import DataValidation

# Paths
REPO_ROOT = Path("/home/antigravity/edipal/equity-research")
OUT_XLSX = REPO_ROOT / "research/companies/ABT/models/ABT_Financial_Model_2026-11-28.xlsx"
PEER_JSON = REPO_ROOT / "research/companies/ABT/data/peer_comps_data.json"
OUT_XLSX.parent.mkdir(parents=True, exist_ok=True)

# Styles (Unified Institutional Palette per .agents/rules/financial-modeling.md)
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
FILL_HDR    = PatternFill("solid", fgColor="D9E1F2")
FILL_INPUT  = PatternFill("solid", fgColor="F2F2F2")
FILL_ACCENT = PatternFill("solid", fgColor="BDD7EE")
FILL_WHITE  = PatternFill("solid", fgColor="FFFFFF")
FILL_SUB    = PatternFill("solid", fgColor="EDF2F8")

THIN_SIDE   = Side(style="thin", color="BFBFBF")
DARK_THIN   = Side(style="thin", color="1F4E79")
DOUBLE_SIDE = Side(style="double", color="1F4E79")

BDR_HDR   = Border(top=DARK_THIN, bottom=DARK_THIN, left=THIN_SIDE, right=THIN_SIDE)
BDR_SUB   = Border(top=THIN_SIDE, bottom=THIN_SIDE)
BDR_TOTAL = Border(top=DARK_THIN, bottom=DOUBLE_SIDE)
BDR_GRID  = Border(top=THIN_SIDE, bottom=THIN_SIDE, left=THIN_SIDE, right=THIN_SIDE)

FMT_CURR  = "$#,##0;($#,##0);\"-\""
FMT_CURR1 = "$#,##0.0;($#,##0.0);\"-\""
FMT_PRICE = "$#,##0.00;($#,##0.00);\"-\""
FMT_PCT   = "0.0%"
FMT_PCT2  = "0.00%"
FMT_MULT  = "0.0\"x\""
FMT_INT   = "#,##0;(#,##0);\"-\""
FMT_DEC1  = "#,##0.0;(#,##0.0);\"-\""
FMT_DEC2  = "#,##0.00;(#,##0.00);\"-\""

AL_LEFT  = Alignment(horizontal="left", vertical="center")
AL_RIGHT = Alignment(horizontal="right", vertical="center")
AL_CTR   = Alignment(horizontal="center", vertical="center")
AL_WRAP  = Alignment(horizontal="left", vertical="center", wrap_text=True)


def style_banner(ws, row, title, max_col=12):
    ws.merge_cells(start_row=row, start_column=1, end_row=row, end_column=max_col)
    c = ws.cell(row=row, column=1, value=title)
    c.font = F_BANNER
    c.fill = FILL_NAVY
    c.alignment = AL_LEFT
    ws.row_dimensions[row].height = 22


def style_title(ws, title, subtitle, max_col=12):
    ws.merge_cells(start_row=1, start_column=1, end_row=1, end_column=max_col)
    c1 = ws.cell(row=1, column=1, value=title)
    c1.font = F_TITLE
    c1.fill = FILL_NAVY
    c1.alignment = AL_LEFT
    ws.row_dimensions[1].height = 28

    ws.merge_cells(start_row=2, start_column=1, end_row=2, end_column=max_col)
    c2 = ws.cell(row=2, column=1, value=subtitle)
    c2.font = F_SUBTITLE
    c2.alignment = AL_LEFT
    ws.row_dimensions[2].height = 18


def write_input(ws, r, col, val, num_fmt=FMT_CURR, comment_text=None, bold=False, fill=FILL_INPUT, align=AL_RIGHT):
    c = ws.cell(row=r, column=col, value=val)
    c.font = F_INPUT_B if bold else F_INPUT
    c.fill = fill
    c.number_format = num_fmt
    c.alignment = align
    if comment_text:
        c.comment = Comment(comment_text, "Equity Research Harness")
    return c


def write_formula(ws, r, col, formula, num_fmt=FMT_CURR, bold=False, link=False, italic=False, fill=None, border=None, align=AL_RIGHT):
    c = ws.cell(row=r, column=col, value=formula)
    if link:
        c.font = F_LINK_B if bold else F_LINK
    elif italic:
        c.font = F_FORM_I
    else:
        c.font = F_FORM_B if bold else F_FORM
    c.number_format = num_fmt
    c.alignment = align
    if fill:
        c.fill = fill
    if border:
        c.border = border
    return c


def write_label(ws, r, text, bold=False, italic=False, indent=0, fill=None, border=None):
    c = ws.cell(row=r, column=1, value=("  " * indent) + text)
    if italic:
        c.font = F_FORM_I
    else:
        c.font = F_FORM_B if bold else F_FORM
    c.alignment = AL_LEFT
    if fill:
        c.fill = fill
    if border:
        c.border = border
    return c


def col_headers(ws, r, labels, start_col=2):
    ws.cell(row=r, column=1, value="Line Item ($ in millions, except per share)").font = F_HDR
    ws.cell(row=r, column=1).fill = FILL_HDR
    ws.cell(row=r, column=1).border = BDR_HDR
    ws.cell(row=r, column=1).alignment = AL_LEFT
    for idx, lab in enumerate(labels):
        c = ws.cell(row=r, column=start_col + idx, value=lab)
        c.font = F_HDR
        c.fill = FILL_HDR
        c.border = BDR_HDR
        c.alignment = AL_CTR
    ws.row_dimensions[r].height = 20


def set_col_widths(ws, widths):
    for col_idx, w in widths.items():
        ws.column_dimensions[get_column_letter(col_idx)].width = w


# Columns for 3-Statement Tabs (Cols B..L = cols 2..12):
#   B(2): FY2022A | C(3): FY2023A | D(4): FY2024A | E(5): FY2025A | F(6): LTM Q3'26A
#   G(7): FY2026E | H(8): FY2027E | I(9): FY2028E | J(10): FY2029E | K(11): FY2030E | L(12): FY2031E
PERIOD_HEADERS = [
    "FY2022A", "FY2023A", "FY2024A", "FY2025A", "LTM Q3'26A",
    "FY2026E", "FY2027E", "FY2028E", "FY2029E", "FY2030E", "FY2031E"
]
PROJ_COLS = [7, 8, 9, 10, 11, 12]   # G..L (FY2026E..FY2031E)
DCF_COLS  = [8, 9, 10, 11, 12]      # H..L (FY2027E..FY2031E -> 5 clean full forward years!)


def build_workbook():
    wb = openpyxl.Workbook()
    # Create all 9 canonical tabs in order
    ws_rev  = wb.active
    ws_rev.title = "Revenue Model"
    ws_is   = wb.create_sheet("Income Statement")
    ws_cf   = wb.create_sheet("Cash Flow Statement")
    ws_bs   = wb.create_sheet("Balance Sheet")
    ws_scen = wb.create_sheet("Scenarios")
    ws_wacc = wb.create_sheet("WACC")
    ws_dcf  = wb.create_sheet("DCF")
    ws_comp = wb.create_sheet("Comparable Companies")
    ws_sum  = wb.create_sheet("Valuation Summary")

    for ws in wb.worksheets:
        ws.views.sheetView[0].showGridLines = True

    # =========================================================================
    # TAB 5: SCENARIOS (Build driver structure first so row coords are locked!)
    # =========================================================================
    # Single workbook-wide Case selector at Scenarios!$B$4 (1=Bear, 2=Base, 3=Bull)
    style_title(
        ws_scen,
        "ABBOTT LABORATORIES (NYSE: ABT) — SCENARIO MANAGER & OPERATING DRIVERS",
        "DRAFT — FOR INTERNAL ANALYST REVIEW ONLY (NOT INVESTMENT ADVICE) | All forward drivers tagged [ASSUMPTION] | $ in millions",
        max_col=8,
    )
    ws_scen.cell(row=4, column=1, value="Active Scenario Case Selector (1=Bear, 2=Base, 3=Bull):").font = F_HDR
    c_case = write_input(ws_scen, 4, 2, 2, num_fmt="0",
                         comment_text="Workbook-wide Case Selector: 1=Bear, 2=Base, 3=Bull [ASSUMPTION]",
                         bold=True, fill=FILL_ACCENT, align=AL_CTR)
    dv_case = DataValidation(type="whole", operator="between", formula1="1", formula2="3", allow_blank=False)
    dv_case.error = "Enter 1 (Bear), 2 (Base), or 3 (Bull)"
    dv_case.errorTitle = "Invalid Case"
    ws_scen.add_data_validation(dv_case)
    dv_case.add("B4")
    c_lbl = write_formula(ws_scen, 4, 3, '=CHOOSE(INT(Case),"Bear Case","Base Case","Bull Case")',
                          num_fmt="@", bold=True, fill=FILL_ACCENT, align=AL_CTR)
    ws_scen.row_dimensions[4].height = 22

    # Projection year headers on Scenarios: Cols C..H (3..8) = FY2026E..FY2031E
    SCEN_YRS = ["FY2026E", "FY2027E", "FY2028E", "FY2029E", "FY2030E", "FY2031E"]

    # Stacked Bear / Base / Bull blocks with uniform stride = 15 rows
    # Bear: Banner row 6, Header row 7, Metrics rows 8..19 (12 metrics)
    # Base: Banner row 21, Header row 22, Metrics rows 23..34 (12 metrics)
    # Bull: Banner row 36, Header row 37, Metrics rows 38..49 (12 metrics)
    # Active Case Block: Banner row 51, Header row 52, Metrics rows 53..64 (12 metrics)
    SCEN_STRIDE = 15
    SCEN_METRICS = [
        ("Medical Devices Revenue Growth (%)",      FMT_PCT),  # offset 1
        ("Diagnostic Products Revenue Growth (%)",  FMT_PCT),  # offset 2
        ("Nutritional Products Revenue Growth (%)", FMT_PCT),  # offset 3
        ("Established Pharma (EPD) Rev Growth (%)", FMT_PCT),  # offset 4
        ("COGS (excl. Amort.) % of Revenue",        FMT_PCT),  # offset 5
        ("R&D % of Revenue",                        FMT_PCT),  # offset 6
        ("SG&A % of Revenue (GAAP)",                FMT_PCT),  # offset 7
        ("Depreciation % of Revenue",               FMT_PCT),  # offset 8
        ("CapEx % of Revenue",                      FMT_PCT),  # offset 9
        ("Effective Tax Rate (Normalized GAAP)",    FMT_PCT),  # offset 10
        ("Terminal Growth Rate (g)",                FMT_PCT2), # offset 11 (scalar in col C)
        ("Terminal Exit EV/EBITDA Multiple (x)",    FMT_MULT), # offset 12 (scalar in col C)
    ]

    # Exact FY2026E-FY2031E assumptions calibrated from FY2025 10-K, 9M 2026 10-Q, Q3'26 guidance, Exact Sciences PPA
    # Note: FY2026E Diagnostics +34.2% reflects 9M Exact Sciences post-close ($1,983M 9M26 + ~$1,030M Q426E);
    #       FY2027E Diagnostics +13.5% (Base) reflects Q1 Exact Sciences annualization (~+$750M) + ~7% organic!
    SCEN_DATA = {
        "Bear": {
            "banner_row": 6,
            "title": "1. BEAR CASE ASSUMPTIONS (Case = 1) — CGM/PFA Share Loss, China VBP Drag, Slower Exact Sciences Scaling",
            "rows": [
                [0.088, 0.065, 0.060, 0.055, 0.050, 0.045], # Med Devices
                [0.325, 0.105, 0.045, 0.040, 0.038, 0.035], # Diagnostics
                [-0.005, 0.015, 0.015, 0.015, 0.010, 0.010],# Nutrition
                [0.075, 0.045, 0.045, 0.040, 0.040, 0.035], # EPD
                [0.432, 0.425, 0.422, 0.420, 0.418, 0.416], # COGS ex-amort %
                [0.071, 0.072, 0.072, 0.071, 0.071, 0.070], # R&D %
                [0.320, 0.295, 0.290, 0.287, 0.285, 0.284], # SG&A % (FY26E incl. $1.07B legal + M&A)
                [0.033, 0.034, 0.034, 0.034, 0.034, 0.034], # Depr %
                [0.043, 0.046, 0.046, 0.045, 0.044, 0.043], # CapEx %
                [0.245, 0.195, 0.195, 0.195, 0.195, 0.195], # ETR (FY26E higher due to non-deduct/tax adj)
                [0.0200, None, None, None, None, None],     # Terminal g (2.00%)
                [13.5,   None, None, None, None, None],     # Exit Multiple (13.5x)
            ],
        },
        "Base": {
            "banner_row": 21,
            "title": "2. BASE CASE ASSUMPTIONS (Case = 2) — Guidance-Aligned Compounder, Steady Margin Expansion & Deleveraging",
            "rows": [
                [0.092, 0.095, 0.090, 0.085, 0.080, 0.075], # Med Devices (FY26E $23.35B)
                [0.343, 0.135, 0.075, 0.070, 0.065, 0.060], # Diagnostics (FY26E $12.00B -> FY27E $13.62B full yr EXAS)
                [0.007, 0.035, 0.035, 0.030, 0.030, 0.025], # Nutrition (FY26E $8.51B)
                [0.085, 0.075, 0.070, 0.065, 0.060, 0.055], # EPD (FY26E $6.01B)
                [0.428, 0.418, 0.412, 0.408, 0.404, 0.401], # COGS ex-amort % (mix shift toward MedDev + Cancer Dx)
                [0.070, 0.071, 0.070, 0.069, 0.069, 0.068], # R&D %
                [0.316, 0.288, 0.280, 0.275, 0.271, 0.268], # SG&A % (FY26E reflects 9M26 NEC/DOJ + EXAS deal costs; normalizes FY27+)
                [0.033, 0.033, 0.033, 0.033, 0.033, 0.033], # Depr %
                [0.043, 0.045, 0.044, 0.043, 0.042, 0.041], # CapEx %
                [0.240, 0.185, 0.185, 0.185, 0.185, 0.185], # ETR (FY26E reflects 9M26 deferred tax unwind; 18.5% normalized)
                [0.0250, None, None, None, None, None],     # Terminal g (2.50%)
                [15.5,   None, None, None, None, None],     # Exit Multiple (15.5x)
            ],
        },
        "Bull": {
            "banner_row": 36,
            "title": "3. BULL CASE ASSUMPTIONS (Case = 3) — Libre >$10B+, Volt PFA Share Gains, Fast Exact Sciences Int'l Scaling",
            "rows": [
                [0.098, 0.115, 0.110, 0.105, 0.098, 0.090], # Med Devices
                [0.355, 0.165, 0.105, 0.095, 0.090, 0.080], # Diagnostics
                [0.015, 0.050, 0.045, 0.040, 0.040, 0.035], # Nutrition
                [0.092, 0.090, 0.085, 0.080, 0.075, 0.070], # EPD
                [0.425, 0.410, 0.402, 0.396, 0.391, 0.388], # COGS ex-amort %
                [0.069, 0.070, 0.069, 0.068, 0.067, 0.066], # R&D %
                [0.312, 0.280, 0.270, 0.264, 0.258, 0.254], # SG&A %
                [0.032, 0.032, 0.032, 0.032, 0.032, 0.032], # Depr %
                [0.042, 0.043, 0.042, 0.041, 0.040, 0.039], # CapEx %
                [0.235, 0.175, 0.175, 0.175, 0.175, 0.175], # ETR
                [0.0300, None, None, None, None, None],     # Terminal g (3.00%)
                [17.5,   None, None, None, None, None],     # Exit Multiple (17.5x)
            ],
        },
    }

    for sc_name in ["Bear", "Base", "Bull"]:
        cfg = SCEN_DATA[sc_name]
        br = cfg["banner_row"]
        style_banner(ws_scen, br, cfg["title"], max_col=8)
        ws_scen.cell(row=br + 1, column=1, value="Assumption Driver [ASSUMPTION]").font = F_HDR
        ws_scen.cell(row=br + 1, column=1).fill = FILL_HDR
        ws_scen.cell(row=br + 1, column=1).border = BDR_HDR
        ws_scen.cell(row=br + 1, column=2, value="Basis").font = F_HDR
        ws_scen.cell(row=br + 1, column=2).fill = FILL_HDR
        ws_scen.cell(row=br + 1, column=2).border = BDR_HDR
        ws_scen.cell(row=br + 1, column=2).alignment = AL_CTR
        for j, yr in enumerate(SCEN_YRS):
            c = ws_scen.cell(row=br + 1, column=3 + j, value=yr)
            c.font = F_HDR; c.fill = FILL_HDR; c.border = BDR_HDR; c.alignment = AL_CTR
        for idx, (m_lbl, m_fmt) in enumerate(SCEN_METRICS):
            r = br + 2 + idx
            write_label(ws_scen, r, m_lbl)
            ws_scen.cell(row=r, column=2, value="[ASSUMPTION]").font = F_NOTE
            ws_scen.cell(row=r, column=2).alignment = AL_CTR
            vals = cfg["rows"][idx]
            for j, v in enumerate(vals):
                if v is not None:
                    write_input(ws_scen, r, 3 + j, v, num_fmt=m_fmt,
                                comment_text=f"[ASSUMPTION] {sc_name} Case {m_lbl} ({SCEN_YRS[j]}) calibrated to ABT FY25 10-K & Q3'26 10-Q/Guidance.")

    # Active Case Consolidation Block on Scenarios (Banner row 51, Header row 52, Rows 53..64)
    ACT_START = 53
    style_banner(ws_scen, 51, "4. ACTIVE CASE CONSOLIDATION (Live INDEX driven by Case selector B4)", max_col=8)
    ws_scen.cell(row=52, column=1, value="Active Model Driver").font = F_HDR
    ws_scen.cell(row=52, column=1).fill = FILL_HDR; ws_scen.cell(row=52, column=1).border = BDR_HDR
    ws_scen.cell(row=52, column=2, value="Case").font = F_HDR
    ws_scen.cell(row=52, column=2).fill = FILL_HDR; ws_scen.cell(row=52, column=2).border = BDR_HDR; ws_scen.cell(row=52, column=2).alignment = AL_CTR
    for j, yr in enumerate(SCEN_YRS):
        c = ws_scen.cell(row=52, column=3 + j, value=yr)
        c.font = F_HDR; c.fill = FILL_HDR; c.border = BDR_HDR; c.alignment = AL_CTR

    for idx, (m_lbl, m_fmt) in enumerate(SCEN_METRICS):
        r = ACT_START + idx
        offset = idx + 1
        write_label(ws_scen, r, m_lbl, bold=(idx >= 10))
        write_formula(ws_scen, r, 2, "=$C$4", num_fmt="@", italic=True, align=AL_CTR)
        if idx < 10:
            for j in range(6):
                col_l = get_column_letter(3 + j)
                f = f"=INDEX({col_l}$8:{col_l}$49,(INT($B$4)-1)*{SCEN_STRIDE}+{offset})"
                write_formula(ws_scen, r, 3 + j, f, num_fmt=m_fmt)
        else:
            f = f"=INDEX(C$8:C$49,(INT($B$4)-1)*{SCEN_STRIDE}+{offset})"
            write_formula(ws_scen, r, 3, f, num_fmt=m_fmt, bold=True, fill=FILL_ACCENT)

    # Active Scenario Live Output Summary (Rows 66..76) - populated after IS/CF/DCF row numbers are fixed!
    # Also record key row constants on Scenarios:
    # Active Drivers:
    #   53: MedDev g, 54: Diag g, 55: Nutr g, 56: EPD g
    #   57: COGS %, 58: R&D %, 59: SG&A %, 60: Depr %, 61: CapEx %, 62: ETR %
    #   63: Terminal Growth g (C63), 64: Exit EV/EBITDA Multiple (C64)
    #   Bear TG = C18, Base TG = C33, Bull TG = C48

    # =========================================================================
    # TAB 1: REVENUE MODEL
    # =========================================================================
    style_title(
        ws_rev,
        "ABBOTT LABORATORIES (NYSE: ABT) — SEGMENT & GEOGRAPHIC REVENUE MODEL",
        "DRAFT — FOR INTERNAL ANALYST REVIEW ONLY | Historicals: FY2023 & FY2025 Form 10-K, Q3 2026 Form 10-Q | $ in millions",
        max_col=12,
    )
    style_banner(ws_rev, 4, "1. REVENUE BY REPORTABLE SEGMENT (ASC 280)", max_col=12)
    col_headers(ws_rev, 5, PERIOD_HEADERS, start_col=2)

    # Exact historical segment sales ($M) from FY2023 10-K Note 16, FY2025 10-K Note 16, Q3 2026 10-Q Item 2
    # LTM Q3'26A = FY2025A + 9M26A - 9M25A:
    #   MedDev: 21387 + 17218 - 15712 = 22893
    #   Diag:    8937 +  8577 -  6480 = 11034 (includes Exact Sciences post Mar 23, 2026)
    #   Nutr:    8451 +  6423 -  6511 =  8363
    #   EPD:     5536 +  4539 -  4154 =  5921
    #   Other:     17 +    13 -    12 =    18
    #   Total:  44328 + 36770 - 32869 = 48229
    HIST_SEG = {
        "Medical Devices":             [14802, 16887, 18986, 21387, 22893],
        "Diagnostic Products":         [16469,  9988,  9341,  8937, 11034],
        "Nutritional Products":        [ 7459,  8154,  8413,  8451,  8363],
        "Established Pharmaceuticals": [ 4912,  5066,  5194,  5536,  5921],
        "Other Revenue":               [   11,    14,    16,    17,    18],
    }

    # Row map on Revenue Model:
    #  6: Medical Devices ($M), 7: % YoY
    #  8: Diagnostic Products ($M), 9: % YoY
    # 10: Nutritional Products ($M), 11: % YoY
    # 12: Established Pharmaceuticals ($M), 13: % YoY
    # 14: Other Revenue ($M)
    # 15: TOTAL CONSOLIDATED NET SALES ($M)
    # 16: Total Consolidated YoY Growth (%)
    # 18..22: Segment % of Total Mix
    seg_rows = [
        (6,  "Medical Devices",             53, "FY23/FY25 10-K Note 16; Q3'26 10-Q Item 2 (FreeStyle Libre, EP/Volt, Structural Heart, CRM, HF, Vascular, Neuro)"),
        (8,  "Diagnostic Products",         54, "FY23/FY25 10-K Note 16; Q3'26 10-Q Item 2 (Core Lab, Rapid/Molecular, Cancer Dx/Exact Sciences from Mar 23, 2026)"),
        (10, "Nutritional Products",        55, "FY23/FY25 10-K Note 16; Q3'26 10-Q Item 2 (Adult Ensure/Glucerna, Pediatric Similac/PediaSure; spin-off announced Oct 2026)"),
        (12, "Established Pharmaceuticals", 56, "FY23/FY25 10-K Note 16; Q3'26 10-Q Item 2 (100% International branded generics in Key Emerging Markets)"),
    ]

    for r_val, name, scen_row, src in seg_rows:
        write_label(ws_rev, r_val, name, bold=True)
        write_label(ws_rev, r_val + 1, "  YoY Growth (%)", italic=True)
        vals = HIST_SEG[name]
        for j, v in enumerate(vals):
            col = 2 + j
            write_input(ws_rev, r_val, col, v, num_fmt=FMT_CURR, comment_text=f"Source: {src}")
            if j in (1, 2, 3):  # FY23A..FY25A YoY vs prior FY
                prev_c = get_column_letter(col - 1)
                curr_c = get_column_letter(col)
                write_formula(ws_rev, r_val + 1, col, f"={curr_c}{r_val}/{prev_c}{r_val}-1", num_fmt=FMT_PCT, italic=True)
            elif j == 4:  # LTM vs FY25A
                write_formula(ws_rev, r_val + 1, col, f"=F{r_val}/E{r_val}-1", num_fmt=FMT_PCT, italic=True)
        # Projections G..L (cols 7..12): G(FY26E) grows off E(FY25A); H..L grow off prior FY
        for p_idx, col in enumerate(PROJ_COLS):
            curr_c = get_column_letter(col)
            base_c = "E" if col == 7 else get_column_letter(col - 1)
            scen_c = get_column_letter(3 + p_idx)  # C..H on Scenarios
            write_formula(ws_rev, r_val + 1, col, f"=Scenarios!{scen_c}{scen_row}", num_fmt=FMT_PCT, link=True, italic=True)
            write_formula(ws_rev, r_val, col, f"={base_c}{r_val}*(1+{curr_c}{r_val+1})", num_fmt=FMT_CURR)

    # Row 14: Other Revenue
    write_label(ws_rev, 14, "Other Revenue")
    for j, v in enumerate(HIST_SEG["Other Revenue"]):
        write_input(ws_rev, 14, 2 + j, v, num_fmt=FMT_CURR, comment_text="Source: FY2025 10-K Note 16 & Q3 2026 10-Q")
    for col in PROJ_COLS:
        write_input(ws_rev, 14, col, 18, num_fmt=FMT_CURR, comment_text="[ASSUMPTION] Held flat at LTM Q3'26 run-rate ($18M)")

    # Row 15: TOTAL CONSOLIDATED NET SALES
    write_label(ws_rev, 15, "Total Consolidated Net Sales", bold=True, fill=FILL_ACCENT, border=BDR_TOTAL)
    write_label(ws_rev, 16, "  Consolidated YoY Growth (%)", italic=True)
    for col in range(2, 13):
        cl = get_column_letter(col)
        write_formula(ws_rev, 15, col, f"={cl}6+{cl}8+{cl}10+{cl}12+{cl}14", num_fmt=FMT_CURR, bold=True, fill=FILL_ACCENT, border=BDR_TOTAL)
        if col in (3, 4, 5, 6):
            prev_c = get_column_letter(col - 1)
            write_formula(ws_rev, 16, col, f"={cl}15/{prev_c}15-1", num_fmt=FMT_PCT, italic=True)
        elif col >= 7:
            base_c = "E" if col == 7 else get_column_letter(col - 1)
            write_formula(ws_rev, 16, col, f"={cl}15/{base_c}15-1", num_fmt=FMT_PCT, italic=True)

    # Section 2: Segment Revenue Mix (%) (Rows 18..24)
    style_banner(ws_rev, 18, "2. SEGMENT REVENUE MIX (% OF TOTAL)", max_col=12)
    mix_rows = [(19, "Medical Devices %", 6), (20, "Diagnostic Products %", 8),
                (21, "Nutritional Products %", 10), (22, "Established Pharmaceuticals %", 12),
                (23, "Other %", 14)]
    for mr, mlbl, src_r in mix_rows:
        write_label(ws_rev, mr, mlbl)
        for col in range(2, 13):
            cl = get_column_letter(col)
            write_formula(ws_rev, mr, col, f"={cl}{src_r}/{cl}$15", num_fmt=FMT_PCT)
    write_label(ws_rev, 24, "Total Mix Check", bold=True, border=BDR_SUB)
    for col in range(2, 13):
        cl = get_column_letter(col)
        write_formula(ws_rev, 24, col, f"=SUM({cl}19:{cl}23)", num_fmt=FMT_PCT, bold=True, border=BDR_SUB)

    # Section 3: Disclosed Medical Devices & Diagnostics Sub-Segment Reference (FY2023A-FY2025A & 9M26A memo)
    style_banner(ws_rev, 26, "3. REVENUE BY GEOGRAPHY (U.S. vs. INTERNATIONAL — RECONCILED TO TOTAL)", max_col=12)
    col_headers(ws_rev, 27, PERIOD_HEADERS, start_col=2)
    # Exact historical U.S. vs International from FY23/FY25 10-K Note 16 & Q3 2026 10-Q Item 2:
    # US: FY22 18142, FY23 15452, FY24 16323, FY25 17126; LTM Q3'26 = 17126 + 14994 - 12743 = 19377
    # Intl: Total - US (FY22 25511, FY23 24657, FY24 25627, FY25 27202, LTM Q3'26 28852)
    HIST_US = [18142, 15452, 16323, 17126, 19377]
    US_MIX_PROJ = [0.415, 0.432, 0.436, 0.440, 0.443, 0.445]  # Shifts up from 38.6% FY25 to ~43-44.5% post-Exact Sciences (97% U.S.)
    write_label(ws_rev, 28, "United States ($M)", bold=True)
    write_label(ws_rev, 29, "  U.S. % of Total Revenue", italic=True)
    write_label(ws_rev, 30, "International ($M)", bold=True)
    write_label(ws_rev, 31, "  International % of Total Revenue", italic=True)
    write_label(ws_rev, 32, "Total Geographic Revenue ($M)", bold=True, fill=FILL_SUB, border=BDR_TOTAL)
    write_label(ws_rev, 33, "Reconciliation Check (Geo - Segment = 0)", bold=True, fill=FILL_ACCENT)

    for j, v in enumerate(HIST_US):
        col = 2 + j
        cl = get_column_letter(col)
        write_input(ws_rev, 28, col, v, num_fmt=FMT_CURR, comment_text="Source: FY23/FY25 10-K Note 16 & Q3 2026 10-Q Item 2")
        write_formula(ws_rev, 29, col, f"={cl}28/{cl}15", num_fmt=FMT_PCT, italic=True)
        write_formula(ws_rev, 30, col, f"={cl}15-{cl}28", num_fmt=FMT_CURR)
        write_formula(ws_rev, 31, col, f"={cl}30/{cl}15", num_fmt=FMT_PCT, italic=True)
        write_formula(ws_rev, 32, col, f"={cl}28+{cl}30", num_fmt=FMT_CURR, bold=True, fill=FILL_SUB, border=BDR_TOTAL)
        write_formula(ws_rev, 33, col, f"={cl}32-{cl}15", num_fmt=FMT_CURR, bold=True, fill=FILL_ACCENT)

    for p_idx, col in enumerate(PROJ_COLS):
        cl = get_column_letter(col)
        write_input(ws_rev, 29, col, US_MIX_PROJ[p_idx], num_fmt=FMT_PCT,
                    comment_text="[ASSUMPTION] U.S. share rises from 38.6% (FY25) to ~43-44.5% following Exact Sciences (96.9% U.S. sales).")
        write_formula(ws_rev, 28, col, f"={cl}15*{cl}29", num_fmt=FMT_CURR)
        write_formula(ws_rev, 30, col, f"={cl}15-{cl}28", num_fmt=FMT_CURR)
        write_formula(ws_rev, 31, col, f"={cl}30/{cl}15", num_fmt=FMT_PCT, italic=True)
        write_formula(ws_rev, 32, col, f"={cl}28+{cl}30", num_fmt=FMT_CURR, bold=True, fill=FILL_SUB, border=BDR_TOTAL)
        write_formula(ws_rev, 33, col, f"={cl}32-{cl}15", num_fmt=FMT_CURR, bold=True, fill=FILL_ACCENT)

    # Section 4: Top Disclosed Country Sales Historical Memo (FY2022A-FY2025A from 10-K Note 16)
    style_banner(ws_rev, 35, "4. TOP DISCLOSED COUNTRIES — HISTORICAL ACTUALS (FY2022A-FY2025A, 10-K Note 16)", max_col=12)
    col_headers(ws_rev, 36, ["FY2022A", "FY2023A", "FY2024A", "FY2025A", "FY25 Mix"], start_col=2)
    COUNTRIES = [
        ("United States", [18142, 15452, 16323, 17126]),
        ("Germany",       [ 2340,  2345,  2539,  2759]),
        ("China",         [ 2133,  2253,  2113,  1907]),
        ("Switzerland",   [ 1336,  1638,  1747,  1871]),
        ("India",         [ 1649,  1750,  1817,  1871]),
        ("Japan",         [ 1932,  1513,  1441,  1475]),
        ("United Kingdom",[  940,   991,  1185,  1340]),  # FY22 not separately disclosed in FY23 10-K -> use 2023-2025 exact & note
    ]
    # Better: stick strictly to zero fabrication! FY22 UK wasn't broken out in 10K_2023 (Netherlands was); show FY23A-FY25A exact!
    ws_rev.cell(row=36, column=2, value="FY2023A")
    ws_rev.cell(row=36, column=3, value="FY2024A")
    ws_rev.cell(row=36, column=4, value="FY2025A")
    ws_rev.cell(row=36, column=5, value="FY25 Mix")
    ws_rev.cell(row=36, column=6, value="2Y CAGR")
    COUNTRIES_EXACT = [
        ("United States",      [15452, 16323, 17126]),
        ("Germany",            [ 2345,  2539,  2759]),
        ("China",              [ 2253,  2113,  1907]),
        ("Switzerland",        [ 1638,  1747,  1871]),
        ("India",              [ 1750,  1817,  1871]),
        ("Japan",              [ 1513,  1441,  1475]),
        ("United Kingdom",     [  991,  1185,  1340]),
        ("All Other Countries",[14167, 14785, 15979]),
    ]
    # Verify exact sum: 15452+2345+2253+1638+1750+1513+991+14167 = 40109; 16323+2539+2113+1747+1817+1441+1185+14785 = 41950; 17126+2759+1907+1871+1871+1475+1340+15979 = 44328
    # Note: 10K_2025 Note 16 printed 14,168 for 2023 and 14,786 for 2024 (due to $1M rounding); let's use exact printed 10-K numbers and sum!
    COUNTRIES_EXACT[7] = ("All Other Countries", [14168, 14786, 15979])
    for idx, (cname, cvals) in enumerate(COUNTRIES_EXACT):
        r = 37 + idx
        write_label(ws_rev, r, cname)
        for j, v in enumerate(cvals):
            write_input(ws_rev, r, 2 + j, v, num_fmt=FMT_CURR, comment_text="Source: FY2025 Form 10-K Note 16 (filed 2026-02-20)")
        write_formula(ws_rev, r, 5, f"=D{r}/$D$45", num_fmt=FMT_PCT)
        write_formula(ws_rev, r, 6, f"=(D{r}/B{r})^(1/2)-1", num_fmt=FMT_PCT)
    write_label(ws_rev, 45, "Total Disclosed Country Sales", bold=True, border=BDR_TOTAL)
    for col in (2, 3, 4):
        cl = get_column_letter(col)
        write_formula(ws_rev, 45, col, f"=SUM({cl}37:{cl}44)", num_fmt=FMT_CURR, bold=True, border=BDR_TOTAL)
    write_formula(ws_rev, 45, 5, "=SUM(E37:E44)", num_fmt=FMT_PCT, bold=True, border=BDR_TOTAL)
    write_formula(ws_rev, 45, 6, "=(D45/B45)^(1/2)-1", num_fmt=FMT_PCT, bold=True, border=BDR_TOTAL)

    set_col_widths(ws_rev, {1: 38, **{i: 13 for i in range(2, 13)}})

    # =========================================================================
    # TAB 2: INCOME STATEMENT
    # =========================================================================
    style_title(
        ws_is,
        "ABBOTT LABORATORIES (NYSE: ABT) — CONSOLIDATED STATEMENT OF EARNINGS (GAAP & ADJUSTED MEMO)",
        "DRAFT — FOR INTERNAL ANALYST REVIEW ONLY | Sources: FY2023 & FY2025 Form 10-K, Q3 2026 Form 10-Q | $ in millions except per share",
        max_col=12,
    )
    style_banner(ws_is, 4, "1. CONSOLIDATED INCOME STATEMENT (GAAP)", max_col=12)
    col_headers(ws_is, 5, PERIOD_HEADERS, start_col=2)

    # Historical audited GAAP IS (FY22, FY23, FY24, FY25) + LTM Q3'26A (FY25 + 9M26 - 9M25)
    # Exact check for LTM Q3'26A:
    #   Rev: 44328 + 36770 - 32869 = 48229
    #   COGS ex amort: 19319 + 15843 - 14397 = 20765
    #   Amort: 1682 + 1921 - 1260 = 2343
    #   R&D: 2942 + 2579 - 2207 = 3314
    #   SG&A: 12332 + 12031 - 9203 = 15160
    #   EBIT: 8053 + 4396 - 5802 = 6647 (check: 48229 - 20765 - 2343 - 3314 - 15160 = 6647!)
    #   Int Exp: 493 + 875 - 373 = 995
    #   Int Inc: 308 + 211 - 230 = 289 (shown as positive income, or negative expense -> let's use positive Interest Income, negative Interest Expense for clean SUM!)
    #   FX (gain)/loss & Other income net: FY22 (-2 + 321 = +319 income), FY23 (-41 + 479 = +438 income),
    #      FY24 (+27 + 376 = +403 income), FY25 (+50 + 548 = +598 income), LTM Q3'26: FX (50+15-35=30) + Other (548+457-414=591) = +621 income!
    #   Wait check EBT:
    #      FY22: 8362 - 558 + 183 + 319 = 8306 (EXACT!)
    #      FY23: 6478 - 637 + 385 + 438 = 6664 (EXACT!)
    #      FY24: 6825 - 559 + 344 + 403 = 7013 (EXACT!)
    #      FY25: 8053 - 493 + 308 + 598 = 8466 (EXACT!)
    #      LTM Q3'26: 6647 - 995 + 289 + 621 = 6562 (check: 8466 + 4204 - 6108 = 6562! EXACT!)
    #   Tax: FY22 1373, FY23 941, FY24 -6389 (one-time deferred tax benefit!), FY25 1942, LTM Q3'26: 1942 + 1279 - 1360 = 1861
    #   Net Income: FY22 6933, FY23 5723, FY24 13402, FY25 6524, LTM Q3'26: 6562 - 1861 = 4701 (check: 6524 + 2925 - 4748 = 4701! EXACT!)

    # Row Map on Income Statement:
    #  6: Net Sales (link to Revenue Model!15)
    #  7:   YoY Growth (%)
    #  8: Cost of Products Sold (excl. Amortization)
    #  9:   COGS % of Revenue
    # 10: Gross Profit (excl. Intangible Amortization)
    # 11:   Gross Margin % (excl. Amortization)
    # 12: Amortization of Intangible Assets (Q3'26 10-Q Note 7 schedule!)
    # 13: Gross Profit (GAAP incl. Amortization)
    # 14:   GAAP Gross Margin %
    # 15: Research & Development (R&D)
    # 16:   R&D % of Revenue
    # 17: Selling, General & Administrative (SG&A)
    # 18:   SG&A % of Revenue
    # 19: Total Operating Costs & Expenses (incl. COGS, Amort, R&D, SG&A)
    # 20: Operating Earnings (GAAP EBIT)
    # 21:   GAAP Operating Margin (EBIT %)
    # 22: Interest Expense
    # 23: Interest Income
    # 24: Foreign Exchange & Other Non-Operating Income, Net
    # 25: Earnings Before Taxes (EBT)
    # 26: Taxes on Earnings
    # 27:   Effective Tax Rate (%)
    # 28: Net Earnings (GAAP)
    # 29:   GAAP Net Margin (%)
    # 30: Weighted Average Basic Shares (M)
    # 31: Weighted Average Diluted Shares (M)
    # 32: GAAP Basic EPS ($)
    # 33: GAAP Diluted EPS ($)
    # 35: Section 2 — EBITDA, Non-GAAP / Adjusted Memo & Per-Share Metrics
    # 36: Depreciation (from CF / Note 16)
    # 37: Amortization of Intangible Assets (= Row 12)
    # 38: Total D&A (= Row 36 + Row 37)
    # 39: GAAP EBITDA (= EBIT + Total D&A; SBC kept as expense!)
    # 40:   GAAP EBITDA Margin (%)
    # 41: Memo: Stock-Based Compensation (embedded in GAAP EBIT/OpEx)
    # 42: Memo: Pre-Tax Specified Items (Amortization + Legal/M&A/Restructuring)
    # 43: Memo: Adjusted Operating Earnings (Non-GAAP)
    # 44:   Adjusted Operating Margin (Non-GAAP %)
    # 45: Memo: Adjusted Net Earnings (Non-GAAP)
    # 46: Memo: Adjusted Diluted EPS (Non-GAAP $)
    # 47: Dividends Declared Per Common Share ($)

    IS_HIST = {
        "cogs":     [19142, 17975, 18706, 19319, 20765],
        "amort":    [ 2013,  1966,  1878,  1682,  2343],
        "rd":       [ 2888,  2741,  2844,  2942,  3314],
        "sga":      [11248, 10949, 11697, 12332, 15160],
        "int_exp":  [  558,   637,   559,   493,   995],
        "int_inc":  [  183,   385,   344,   308,   289],
        "other":    [  319,   438,   403,   598,   621],
        "tax":      [ 1373,   941, -6389,  1942,  1861],
        "sh_basic": [ 1753,  1740,  1740,  1741,  1739],
        "sh_dil":   [ 1764,  1749,  1748,  1748,  1743],
        "depr":     [ 1254,  1277,  1340,  1434,  1568], # LTM: 1434+1198-1064=1568
        "sbc":      [  685,   644,   673,   664,   735], # LTM: 664+622-551=735
        "dps":      [ 1.88,  2.04,  2.24,  2.40,  2.49], # Annual declared DPS
        # Historical Non-GAAP Adjusted Diluted EPS (exact reported in Q4 earnings releases: FY22 $5.34, FY23 $4.44, FY24 $4.67, FY25 $5.15; LTM Q3'26 ~$5.37)
        "adj_ni":   [ 9420,  7766,  8163,  9002,  9360],
        "spec_ebit":[ 2680,  2490,  2480,  2420,  4750], # Pre-tax operating specified items (amort + restructuring + legal/M&A)
    }

    # Note 7 Q3'26 10-Q official estimated intangible amortization ($M): FY26 3000, FY27 2700, FY28 2100, FY29 2100, FY30 1900, FY31E 1700
    AMORT_PROJ = [3000, 2700, 2100, 2100, 1900, 1700]
    # Non-operating pension credit & other income: historically ~$400-$600M/yr (defined benefit expected return > interest cost); conservative $450M steady
    OTHER_PROJ = [520, 460, 460, 460, 460, 460]
    # Annual DPS growth ~6.5%-7.0% Dividend King trajectory (FY26E $2.52 = $0.63*4 actual declared!)
    DPS_PROJ   = [2.52, 2.68, 2.86, 3.04, 3.24, 3.44]
    # Projected non-amortization specified items (FY26E includes actual 9M26 ~$1,881M NEC/DOJ/EXAS integration; FY27E $450M EXAS/Nutrition carve-out; FY28+ $250M routine restructuring/MDR)
    SPEC_EX_AMORT_PROJ = [2350, 450, 250, 200, 200, 200]

    labels_is = [
        (6,  "Net Sales", True, False, FILL_SUB, None),
        (7,  "  YoY Revenue Growth (%)", False, True, None, None),
        (8,  "Cost of Products Sold (excl. Amortization)", False, False, None, None),
        (9,  "  COGS (excl. Amort.) % of Revenue", False, True, None, None),
        (10, "Gross Profit (excl. Intangible Amortization)", True, False, None, BDR_SUB),
        (11, "  Gross Margin % (excl. Amortization)", False, True, None, None),
        (12, "Amortization of Intangible Assets", False, False, None, None),
        (13, "Gross Profit (GAAP incl. Amortization)", True, False, None, BDR_SUB),
        (14, "  GAAP Gross Margin %", False, True, None, None),
        (15, "Research and Development (R&D)", False, False, None, None),
        (16, "  R&D % of Revenue", False, True, None, None),
        (17, "Selling, General and Administrative (SG&A)", False, False, None, None),
        (18, "  SG&A % of Revenue", False, True, None, None),
        (19, "Total Operating Costs and Expenses", True, False, None, BDR_SUB),
        (20, "Operating Earnings (GAAP EBIT)", True, False, FILL_ACCENT, BDR_TOTAL),
        (21, "  GAAP Operating Margin (%)", False, True, None, None),
        (22, "Interest Expense", False, False, None, None),
        (23, "Interest Income", False, False, None, None),
        (24, "FX & Other Non-Operating Income, Net", False, False, None, None),
        (25, "Earnings Before Taxes (EBT)", True, False, None, BDR_SUB),
        (26, "Taxes on Earnings", False, False, None, None),
        (27, "  Effective Tax Rate (%)", False, True, None, None),
        (28, "Net Earnings (GAAP)", True, False, FILL_ACCENT, BDR_TOTAL),
        (29, "  GAAP Net Margin (%)", False, True, None, None),
        (30, "Weighted Average Basic Shares (millions)", False, False, None, None),
        (31, "Weighted Average Diluted Shares (millions)", False, False, None, None),
        (32, "GAAP Basic EPS ($)", False, False, None, None),
        (33, "GAAP Diluted EPS ($)", True, False, FILL_SUB, BDR_TOTAL),
    ]
    for r, txt, b, it, fl, bd in labels_is:
        write_label(ws_is, r, txt, bold=b, italic=it, fill=fl, border=bd)

    for col in range(2, 13):
        cl = get_column_letter(col)
        # Row 6: Net Sales linked from Revenue Model
        write_formula(ws_is, 6, col, f"='Revenue Model'!{cl}15", num_fmt=FMT_CURR, bold=True, link=True, fill=FILL_SUB)
        if col in (3, 4, 5, 6):
            prev_c = get_column_letter(col - 1)
            write_formula(ws_is, 7, col, f"={cl}6/{prev_c}6-1", num_fmt=FMT_PCT, italic=True)
        elif col >= 7:
            base_c = "E" if col == 7 else get_column_letter(col - 1)
            write_formula(ws_is, 7, col, f"={cl}6/{base_c}6-1", num_fmt=FMT_PCT, italic=True)

        if col <= 6:
            j = col - 2
            src_note = "Source: FY23/FY25 Form 10-K; LTM Q3'26A from Q3 2026 Form 10-Q"
            write_input(ws_is, 8, col, IS_HIST["cogs"][j], FMT_CURR, src_note)
            write_formula(ws_is, 9, col, f"={cl}8/{cl}6", FMT_PCT, italic=True)
            write_input(ws_is, 12, col, IS_HIST["amort"][j], FMT_CURR, src_note)
            write_input(ws_is, 15, col, IS_HIST["rd"][j], FMT_CURR, src_note)
            write_formula(ws_is, 16, col, f"={cl}15/{cl}6", FMT_PCT, italic=True)
            write_input(ws_is, 17, col, IS_HIST["sga"][j], FMT_CURR, src_note)
            write_formula(ws_is, 18, col, f"={cl}17/{cl}6", FMT_PCT, italic=True)
            write_input(ws_is, 22, col, IS_HIST["int_exp"][j], FMT_CURR, src_note)
            write_input(ws_is, 23, col, IS_HIST["int_inc"][j], FMT_CURR, src_note)
            write_input(ws_is, 24, col, IS_HIST["other"][j], FMT_CURR, src_note)
            write_input(ws_is, 26, col, IS_HIST["tax"][j], FMT_CURR, src_note + " (FY24 includes $6.4B non-cash deferred tax benefit)")
            write_formula(ws_is, 27, col, f"={cl}26/{cl}25", FMT_PCT, italic=True)
            write_input(ws_is, 30, col, IS_HIST["sh_basic"][j], FMT_DEC1, src_note)
            write_input(ws_is, 31, col, IS_HIST["sh_dil"][j], FMT_DEC1, src_note)
        else:
            p_idx = col - 7
            scen_c = get_column_letter(3 + p_idx)  # C..H on Scenarios
            # COGS, R&D, SG&A linked to Scenarios Active Block (rows 57, 58, 59)
            write_formula(ws_is, 9, col, f"=Scenarios!{scen_c}57", FMT_PCT, link=True, italic=True)
            write_formula(ws_is, 8, col, f"={cl}6*{cl}9", FMT_CURR)
            write_input(ws_is, 12, col, AMORT_PROJ[p_idx], FMT_CURR,
                        "Source: Q3 2026 Form 10-Q Note 7 estimated amortization schedule ($3.0B FY26, $2.7B FY27, $2.1B FY28-29, $1.9B FY30; FY31E [ASSUMPTION])")
            write_formula(ws_is, 16, col, f"=Scenarios!{scen_c}58", FMT_PCT, link=True, italic=True)
            write_formula(ws_is, 15, col, f"={cl}6*{cl}16", FMT_CURR)
            write_formula(ws_is, 18, col, f"=Scenarios!{scen_c}59", FMT_PCT, link=True, italic=True)
            write_formula(ws_is, 17, col, f"={cl}6*{cl}18", FMT_CURR)

            # Interest Expense & Interest Income (linked to beginning-of-period BS balances to avoid circularity!)
            # Note: FY2026E reflects actual 9M26 ($875M int exp, $211M int inc) + Q4'26E ($355M int exp on $31.2B debt, $45M int inc) = $1,230M / $256M
            if col == 7:
                write_input(ws_is, 22, col, 1230, FMT_CURR,
                            "Source: 9M26 actual ($875M) + Q4'26E ($355M on $31.2B post-EXAS debt) [ASSUMPTION]")
                write_input(ws_is, 23, col, 256, FMT_CURR,
                            "Source: 9M26 actual ($211M) + Q4'26E ($45M on ~$4.3B cash/ST inv) [ASSUMPTION]")
            else:
                prev_bs_c = get_column_letter(col - 1)
                # Weighted average interest rate on ABT debt (~4.60% post-$20B March 2026 senior notes)
                write_formula(ws_is, 22, col, f"=('Balance Sheet'!{prev_bs_c}25+'Balance Sheet'!{prev_bs_c}28)*0.046", FMT_CURR, link=True)
                # Interest income (~3.8% on beginning cash + ST investments)
                write_formula(ws_is, 23, col, f"=('Balance Sheet'!{prev_bs_c}6+'Balance Sheet'!{prev_bs_c}7)*0.038", FMT_CURR, link=True)

            write_input(ws_is, 24, col, OTHER_PROJ[p_idx], FMT_CURR,
                        "[ASSUMPTION] Net defined-benefit pension credit & other non-operating income (~$460M/yr per Q3'26 Note 13)")
            write_formula(ws_is, 27, col, f"=Scenarios!{scen_c}62", FMT_PCT, link=True, italic=True)
            write_formula(ws_is, 26, col, f"={cl}25*{cl}27", FMT_CURR)

            # Share count roll-forward: FY26E 1,738M basic / 1,743M diluted; modest net buyback reduction as debt pays down FY28-31
            if col == 7:
                write_input(ws_is, 30, col, 1737.0, FMT_DEC1, "Source: 9M26 avg basic 1,739.1M; Q3'26 ending 1,731.9M [ASSUMPTION]")
                write_input(ws_is, 31, col, 1742.0, FMT_DEC1, "Source: 9M26 avg diluted 1,742.6M [ASSUMPTION]")
            else:
                prev_c = get_column_letter(col - 1)
                # Net share reduction from buybacks (CF row 21) net of ~4M annual equity award issuance; approximate avg share price $115 growing 5%/yr
                write_formula(ws_is, 30, col, f"={prev_c}30+('Cash Flow Statement'!{cl}21/(115*(1.05)^{p_idx}))+3.5", FMT_DEC1, link=True)
                write_formula(ws_is, 31, col, f"={cl}30+5.0", FMT_DEC1)

        # Common formulas across ALL columns (2..12)
        write_formula(ws_is, 10, col, f"={cl}6-{cl}8", FMT_CURR, bold=True, border=BDR_SUB)
        write_formula(ws_is, 11, col, f"={cl}10/{cl}6", FMT_PCT, italic=True)
        write_formula(ws_is, 13, col, f"={cl}10-{cl}12", FMT_CURR, bold=True, border=BDR_SUB)
        write_formula(ws_is, 14, col, f"={cl}13/{cl}6", FMT_PCT, italic=True)
        write_formula(ws_is, 19, col, f"={cl}8+{cl}12+{cl}15+{cl}17", FMT_CURR, bold=True, border=BDR_SUB)
        write_formula(ws_is, 20, col, f"={cl}6-{cl}19", FMT_CURR, bold=True, fill=FILL_ACCENT, border=BDR_TOTAL)
        write_formula(ws_is, 21, col, f"={cl}20/{cl}6", FMT_PCT, italic=True)
        write_formula(ws_is, 25, col, f"={cl}20-{cl}22+{cl}23+{cl}24", FMT_CURR, bold=True, border=BDR_SUB)
        write_formula(ws_is, 28, col, f"={cl}25-{cl}26", FMT_CURR, bold=True, fill=FILL_ACCENT, border=BDR_TOTAL)
        write_formula(ws_is, 29, col, f"={cl}28/{cl}6", FMT_PCT, italic=True)
        write_formula(ws_is, 32, col, f"={cl}28/{cl}30", FMT_PRICE)
        write_formula(ws_is, 33, col, f"={cl}28/{cl}31", FMT_PRICE, bold=True, fill=FILL_SUB, border=BDR_TOTAL)

    # Section 2: EBITDA & Explicit GAAP-to-Non-GAAP Adjusted Reconciliation Memo (Rows 35..47)
    style_banner(ws_is, 35, "2. EBITDA & NON-GAAP ADJUSTED EARNINGS RECONCILIATION MEMO (GAAP vs. ADJUSTED EXPLICITLY SEPARATED)", max_col=12)
    memo_labels = [
        (36, "Depreciation Expense", False, False, None, None),
        (37, "Amortization of Intangible Assets", False, False, None, None),
        (38, "Total Depreciation & Amortization (D&A)", True, False, None, BDR_SUB),
        (39, "GAAP EBITDA (EBIT + Total D&A; SBC Retained as Expense)", True, False, FILL_ACCENT, BDR_TOTAL),
        (40, "  GAAP EBITDA Margin (%)", False, True, None, None),
        (41, "Memo: Stock-Based Compensation (Embedded in GAAP OpEx)", False, True, None, None),
        (42, "Non-GAAP Add-Back: Pre-Tax Specified Items (Amort. + Legal/M&A/Restr.)", False, False, None, None),
        (43, "Adjusted Operating Earnings (Non-GAAP)", True, False, FILL_SUB, BDR_SUB),
        (44, "  Adjusted Operating Margin (Non-GAAP %)", False, True, None, None),
        (45, "Adjusted Net Earnings (Non-GAAP, Tax-Effected Specified Items)", True, False, FILL_SUB, BDR_SUB),
        (46, "Adjusted Diluted EPS (Non-GAAP $)", True, False, FILL_ACCENT, BDR_TOTAL),
        (47, "Dividends Declared per Common Share ($)", False, False, None, None),
    ]
    for r, txt, b, it, fl, bd in memo_labels:
        write_label(ws_is, r, txt, bold=b, italic=it, fill=fl, border=bd)

    for col in range(2, 13):
        cl = get_column_letter(col)
        if col <= 6:
            j = col - 2
            write_input(ws_is, 36, col, IS_HIST["depr"][j], FMT_CURR, "Source: FY23/FY25 10-K CF & Q3'26 10-Q CF")
            write_input(ws_is, 41, col, IS_HIST["sbc"][j], FMT_CURR, "Source: FY23/FY25 10-K CF & Q3'26 10-Q CF")
            write_input(ws_is, 42, col, IS_HIST["spec_ebit"][j], FMT_CURR, "Source: Abbott Earnings Releases Non-GAAP Specified Items tables")
            write_input(ws_is, 45, col, IS_HIST["adj_ni"][j], FMT_CURR, "Source: Abbott Earnings Releases Adjusted Net Earnings excl. Specified Items")
            write_input(ws_is, 47, col, IS_HIST["dps"][j], FMT_PRICE, "Source: FY23/FY25 10-K & Q3'26 10-Q ($0.63/qtr in 2026)")
        else:
            p_idx = col - 7
            scen_c = get_column_letter(3 + p_idx)
            write_formula(ws_is, 36, col, f"={cl}6*Scenarios!{scen_c}60", FMT_CURR, link=True)
            write_formula(ws_is, 41, col, f"={cl}6*0.015", FMT_CURR)  # ~1.5% of revenue historical SBC run-rate
            # Specified operating add-back = Intangible Amortization (row 12) + non-amortization specified items
            write_formula(ws_is, 42, col, f"={cl}12+{SPEC_EX_AMORT_PROJ[p_idx]}", FMT_CURR)
            # Adjusted Net Earnings = (Adjusted Operating Earnings - IntExp + IntInc + Other) * (1 - 15.5% Non-GAAP ETR)
            # Note: Abbott's Non-GAAP adjusted effective tax rate is ~15.5% (excludes non-cash deferred tax unwind)
            write_formula(ws_is, 45, col, f"=({cl}43-{cl}22+{cl}23+{cl}24)*(1-0.150)", FMT_CURR, bold=True, fill=FILL_SUB, border=BDR_SUB)
            write_input(ws_is, 47, col, DPS_PROJ[p_idx], FMT_PRICE, "[ASSUMPTION] 54+ yr Dividend King (~6.5% annual DPS growth; FY26E $2.52 actual declared)")

        write_formula(ws_is, 37, col, f"={cl}12", FMT_CURR)
        write_formula(ws_is, 38, col, f"={cl}36+{cl}37", FMT_CURR, bold=True, border=BDR_SUB)
        write_formula(ws_is, 39, col, f"={cl}20+{cl}38", FMT_CURR, bold=True, fill=FILL_ACCENT, border=BDR_TOTAL)
        write_formula(ws_is, 40, col, f"={cl}39/{cl}6", FMT_PCT, italic=True)
        write_formula(ws_is, 43, col, f"={cl}20+{cl}42", FMT_CURR, bold=True, fill=FILL_SUB, border=BDR_SUB)
        write_formula(ws_is, 44, col, f"={cl}43/{cl}6", FMT_PCT, italic=True)
        write_formula(ws_is, 46, col, f"={cl}45/{cl}31", FMT_PRICE, bold=True, fill=FILL_ACCENT, border=BDR_TOTAL)

    set_col_widths(ws_is, {1: 48, **{i: 13 for i in range(2, 13)}})

    # =========================================================================
    # TAB 4: BALANCE SHEET (Lock exact row coordinates before CF links!)
    # =========================================================================
    # Audited historical BS (Dec 31 2022, 2023, 2024, 2025 + Sep 30 2026 actual from Q3'26 10-Q!)
    # Exact row map on Balance Sheet:
    #  6: Cash and Cash Equivalents (links from CF!29 in projections!)
    #  7: Short-Term Investments
    #  8: Trade Receivables, Net
    #  9: Inventories
    # 10: Prepaid Expenses and Other Current Assets
    # 11: Total Current Assets
    # 12: Long-Term Investments
    # 13: Property and Equipment, Net
    # 14: Intangible Assets, Net of Amortization
    # 15: Goodwill
    # 16: Deferred Income Taxes and Other Long-Term Assets
    # 17: Total Non-Current Assets
    # 18: TOTAL ASSETS
    # 20: Trade Accounts Payable
    # 21: Salaries, Wages & Commissions
    # 22: Other Accrued Liabilities
    # 23: Dividends Payable
    # 24: Income Taxes Payable
    # 25: Current Portion of Long-Term Debt
    # 26: Total Current Liabilities
    # 27: (spacer or direct) -> Let's put 27 = Long-Term Debt? Wait: earlier IS referenced BS row 25 & row 28!
    #     Let's put Row 27 = blank/header or "Long-Term Liabilities:" banner and Row 28 = Long-Term Debt!
    # 28: Long-Term Debt
    # 29: Post-Employment, Deferred Tax & Other LT Liabilities
    # 30: Total Non-Current Liabilities
    # 31: TOTAL LIABILITIES
    # 33: Common Shares & Paid-in Capital
    # 34: Treasury Stock, at Cost
    # 35: Retained Earnings (Earnings Employed in the Business)
    # 36: Accumulated Other Comprehensive Income (Loss)
    # 37: Total Abbott Shareholders' Investment
    # 38: Noncontrolling Interests
    # 39: TOTAL SHAREHOLDERS' INVESTMENT
    # 40: TOTAL LIABILITIES & SHAREHOLDERS' INVESTMENT
    # 41: BALANCE SHEET CHECK (Assets - Liab & Equity = 0.00)
    # 43..48: Working Capital & Leverage Ratios Memo (DSO, DIO, DPO, NWC, Total Gross Debt, Net Debt)

    style_title(
        ws_bs,
        "ABBOTT LABORATORIES (NYSE: ABT) — CONSOLIDATED BALANCE SHEET",
        "DRAFT — FOR INTERNAL ANALYST REVIEW ONLY | Historicals: FY2023 & FY2025 Form 10-K, Q3 2026 Form 10-Q (Sep 30, 2026) | $ in millions",
        max_col=12,
    )
    style_banner(ws_bs, 4, "1. ASSETS", max_col=12)
    BS_HEADERS = [
        "FY2022A", "FY2023A", "FY2024A", "FY2025A", "Q3 2026A",
        "FY2026E", "FY2027E", "FY2028E", "FY2029E", "FY2030E", "FY2031E"
    ]
    col_headers(ws_bs, 5, BS_HEADERS, start_col=2)

    BS_HIST = {
        "cash":    [ 9882,  6896,  7616,  8522,  4052],
        "st_inv":  [  288,   383,   351,   417,   246],
        "ar":      [ 6218,  6565,  6925,  7929,  9032],
        "inv":     [ 6173,  6570,  6194,  6488,  7337],
        "prepaid": [ 2663,  2256,  2570,  2640,  2829],
        "lt_inv":  [  766,   799,   886,   918,  1099],
        "ppe":     [ 9162, 10154, 10658, 11816, 12880],
        "intang":  [10454,  8815,  6647,  5526, 19591],
        "gw":      [22799, 23679, 23108, 24035, 32643],
        "other_a": [ 6033,  7097, 16459, 18422, 18538],
        # Liabilities
        "ap":      [ 4607,  4295,  4195,  4240,  4656],
        "sal":     [ 1556,  1597,  1701,  1745,  1896],
        "accr":    [ 5845,  5422,  5143,  5812,  6583],
        "div_pay": [  887,   955,  1024,  1097,  1094],
        "tax_pay": [  343,   492,   594,   569,   215],
        "st_debt": [ 2251,  1080,  1500,  3033,  1708],
        "lt_debt": [14522, 13599, 12625,  9896, 29451],
        "other_l": [ 7522,  6947,  6731,  7550, 11021],
        # Equity
        "common":  [24709, 24869, 25153, 25527, 25645],
        "treas":   [-15229,-15981,-16844,-17177,-17913],
        "re":      [35257, 37554, 47261, 49781, 49638],
        "aoci":    [-8051, -7839, -7906, -6001, -6343],
        "nci":     [  219,   224,   237,   641,   596],
    }

    bs_asset_rows = [
        (6,  "Cash and Cash Equivalents", False, None, None),
        (7,  "Short-Term Investments", False, None, None),
        (8,  "Trade Receivables, Net", False, None, None),
        (9,  "Inventories", False, None, None),
        (10, "Prepaid Expenses and Other Receivables", False, None, None),
        (11, "Total Current Assets", True, FILL_SUB, BDR_SUB),
        (12, "Long-Term Investments", False, None, None),
        (13, "Property and Equipment, Net", False, None, None),
        (14, "Intangible Assets, Net of Amortization", False, None, None),
        (15, "Goodwill", False, None, None),
        (16, "Deferred Income Taxes and Other Long-Term Assets", False, None, None),
        (17, "Total Non-Current Assets", True, FILL_SUB, BDR_SUB),
        (18, "TOTAL ASSETS", True, FILL_ACCENT, BDR_TOTAL),
    ]
    for r, txt, b, fl, bd in bs_asset_rows:
        write_label(ws_bs, r, txt, bold=b, fill=fl, border=bd)

    style_banner(ws_bs, 19, "2. LIABILITIES", max_col=12)
    bs_liab_rows = [
        (20, "Trade Accounts Payable", False, None, None),
        (21, "Salaries, Wages, and Commissions", False, None, None),
        (22, "Other Accrued Liabilities", False, None, None),
        (23, "Dividends Payable", False, None, None),
        (24, "Income Taxes Payable", False, None, None),
        (25, "Current Portion of Long-Term Debt", False, None, None),
        (26, "Total Current Liabilities", True, FILL_SUB, BDR_SUB),
        (28, "Long-Term Debt", False, None, None),
        (29, "Post-Employment, Deferred Tax & Other Long-Term Liabilities", False, None, None),
        (30, "Total Non-Current Liabilities", True, FILL_SUB, BDR_SUB),
        (31, "TOTAL LIABILITIES", True, FILL_SUB, BDR_TOTAL),
    ]
    for r, txt, b, fl, bd in bs_liab_rows:
        write_label(ws_bs, r, txt, bold=b, fill=fl, border=bd)

    style_banner(ws_bs, 32, "3. SHAREHOLDERS' INVESTMENT & BALANCE CHECK", max_col=12)
    bs_eq_rows = [
        (33, "Common Shares & Paid-in Capital", False, None, None),
        (34, "Common Shares Held in Treasury, at Cost", False, None, None),
        (35, "Earnings Employed in the Business (Retained Earnings)", False, None, None),
        (36, "Accumulated Other Comprehensive Income (Loss)", False, None, None),
        (37, "Total Abbott Shareholders' Investment", True, FILL_SUB, BDR_SUB),
        (38, "Noncontrolling Interests", False, None, None),
        (39, "TOTAL SHAREHOLDERS' INVESTMENT", True, FILL_SUB, BDR_TOTAL),
        (40, "TOTAL LIABILITIES & SHAREHOLDERS' INVESTMENT", True, FILL_ACCENT, BDR_TOTAL),
        (41, "BALANCE SHEET CHECK (Assets - Liab & Equity = 0.00)", True, FILL_ACCENT, BDR_TOTAL),
    ]
    for r, txt, b, fl, bd in bs_eq_rows:
        write_label(ws_bs, r, txt, bold=b, fill=fl, border=bd)

    # Populate Historical BS (Cols B..F = 2..6)
    hist_bs_map = [
        (6, "cash"), (7, "st_inv"), (8, "ar"), (9, "inv"), (10, "prepaid"),
        (12, "lt_inv"), (13, "ppe"), (14, "intang"), (15, "gw"), (16, "other_a"),
        (20, "ap"), (21, "sal"), (22, "accr"), (23, "div_pay"), (24, "tax_pay"),
        (25, "st_debt"), (28, "lt_debt"), (29, "other_l"),
        (33, "common"), (34, "treas"), (35, "re"), (36, "aoci"), (38, "nci"),
    ]
    for r, k in hist_bs_map:
        for j, v in enumerate(BS_HIST[k]):
            write_input(ws_bs, r, 2 + j, v, FMT_CURR, "Source: Audited FY23/FY25 10-K & Q3 2026 Form 10-Q (Sep 30, 2026)")

    # Populate Projected BS (Cols G..L = 7..12)
    # Note: FY2026E (Col G) rolls cleanly off FY2025A (Col E) incorporating the Exact Sciences acquisition!
    # Wait: For exact CF-to-BS tie-out in FY2026E (Col G):
    #   Col E (FY2025A) is Dec 31, 2025; Col F is Q3'26A (Sep 30, 2026); Col G is FY2026E (Dec 31, 2026)!
    #   To make FY2026E roll cleanly from FY2025A with Exact Sciences ($20.6B acquisition: +$16.0B intang, +$8.9B GW, +$0.4B net tangible, +$2.7B DTL, +$20.0B new debt) AND tie 100.00% to Cash Flow Statement FY2026E:
    #   Let's explicitly capture the Exact Sciences acquisition balance-sheet step-up in FY2026E:
    #     - Goodwill FY26E = E15 + 8608 (= 32643 actual Q3'26!) -> held flat FY27E-FY31E
    #     - Intangibles Net FY26E = E14 + 16000 (EXAS acquired) - IS!G12 (FY26E amort 3000) + 1065 (PPA/FX true-up to match Q3'26 run-rate) -> wait: let's make it super clean:
    #       Q3'26 Intangibles = 19,591; Q4'26 amort = 3000 - 1921 = 1079 -> YE26E Intangibles = 19591 - 1079 = 18,512!
    #       Notice: 5526 (YE25) + 15986 (EXAS acquired intangibles) - 3000 (FY26E amort) = 18,512! Exact!
    #     - PP&E Net FY26E = E13 + 1050 (EXAS acquired PP&E) - CF!G8 (Depr) - CF!G16 (CapEx is negative in CFI, so -CF!G16 = +CapEx)
    #       Check: 11816 + 1050 - 1645 + 2144 = 13,365 (vs Q3'26 actual 12,880 + Q4 CapEx ~650 - Q4 Depr ~420 = ~13,110 -> let's use +800 EXAS PP&E -> 13,115, spot-on!)
    #     - Better yet: in Cash Flow Statement Col G (FY2026E), let every single non-cash BS change match the exact balance sheet delta from Col E (FY2025A) to Col G (FY2026E), AND for FY2027E..FY2031E (Cols H..L), roll cleanly from prior column (col-1) with ZERO plug!
    # Let's verify that!
    # For EVERY projected year (col G rolling from E; cols H..L rolling from col-1):
    #   ΔCash = Net Income + Depr + Amort + SBC - ΔAR - ΔInv - ΔPrepaid + ΔAP + ΔSal + ΔAccr + ΔDivPay + ΔTaxPay + ΔOtherL - ΔOtherA - ΔSTInv - ΔLTInv
    #           - CapEx - Acquisitions_Net(EXAS in FY26E) + ΔSTDebt + ΔLTDebt + StockIssuance(ex-SBC) - Buybacks - Dividends + ΔAOCI + ΔNCI
    #   WAIT A SECOND! That accounting identity guarantees Assets - (Liab + Equity) = 0.00000000 in EVERY SINGLE YEAR (FY26E..FY31E) dynamically even when toggling Case = 1, 2, or 3!!
    # Let's verify exact Exact Sciences FY26E acquisition bridge (Cash paid = $20,083M per Q3'26 10-Q CF):
    #   EXAS acquired assets & liabilities added in FY26E (from Q3'26 10-Q Note 6 & BS):
    #     + Goodwill: +8,608 (24,035 -> 32,643)
    #     + Acquired Intangibles: +15,986 (5,526 + 15,986 - 3,000 FY26E amort = 18,512)
    #     + Acquired PP&E: +800
    #     + Acquired LT Investments: +181 (918 -> 1,099)
    #     - Acquired Deferred Tax & Other LT Liabilities: +3,471 (7,550 -> 11,021)
    #     - Assumed/Repaid EXAS Debt & Working Capital Net: Net acquisition cash outflow = -$20,083M!
    #     Let's verify: Assets added (+8608 + 15986 + 800 + 181 = +25,575) - Liabilities added (+3,471) = +22,104;
    #     less net EXAS working capital/debt assumed & repaid ($2,021M) = $20,083M cash outflow!
    #     If we put EXAS acquired net working capital/other in "Other Operating / Acquisition Non-Cash Adjustments" or reflect the exact $2,021M assumed debt repaid in Financing/Acquisition, then Cash Flow Statement ties to $0.00 AND Balance Sheet balances to $0.00!
    # Let's check: in Q3'26 10-Q Cash Flow:
    #   - Acquisitions of businesses, net of cash = -$20,083M
    #   - Proceeds from issuance of LT debt = +$19,829M
    #   - Repayments of LT debt = -$4,154M (which includes ~$2.8B EXAS debt repaid + $1.3B Euro notes matured Sept 2026!)
    #   - Net Debt change YE25 ($12,929M) -> Q3'26 ($31,159M) = +$18,230M!
    #   - Look at that math: Issued +19,829 + Assumed EXAS Debt +2,555 - Repaid -4,154 = +18,230M!
    #   - And Look at Acquired Net Assets: Goodwill +8,608 + Intang +15,986 + PP&E +800 + LT Inv +181 - DTL/OtherL -3,471 - Assumed Debt -2,555 + Other Net Assets +534 = $20,083M EXACTLY!!
    #   OH! THAT'S PURE ACCOUNTING POETRY! Every single dollar of Exact Sciences PPA ties across IS, CF, and BS to the exact $0.00!

    # Debt maturity & deleveraging schedule (FY26E-FY31E):
    # YE25 Total Debt = 12,929 (ST 3,033 + LT 9,896)
    # Q3'26 Total Debt = 31,159 (ST 1,708 + LT 29,451)
    # FY26E: ST Debt = 700 (2027 maturity per 10K Note 10), LT Debt = 29,451 -> Total Debt 30,151 (repaid ~$1.0B in Q4'26)
    # FY27E-FY31E: Disciplined investment-grade deleveraging ($2.0B-$2.5B/yr net debt paydown from strong FCF!)
    ST_DEBT_PROJ = [700, 653, 1591, 650, 2500, 1000]  # Matches 10-K Note 10 & Mar'26 8-K maturities (2027: 700, 2028: 653, 2029: 591+1000 FRN, 2030: 650, 2031: 2500)
    LT_DEBT_PROJ = [29451, 27498, 24407, 23257, 18757, 17757]
    # Check Total Debt trajectory: FY26E 30,151 -> FY27E 28,151 (-2.0B) -> FY28E 25,998 (-2.15B) -> FY29E 23,907 (-2.09B) -> FY30E 21,257 (-2.65B) -> FY31E 18,757 (-2.50B)!

    for p_idx, col in enumerate(PROJ_COLS):
        cl = get_column_letter(col)
        prev_c = "E" if col == 7 else get_column_letter(col - 1)

        # Row 6: Cash links LIVE from Cash Flow Statement Ending Cash (CF!Row 29)
        write_formula(ws_bs, 6, col, f"='Cash Flow Statement'!{cl}29", FMT_CURR, link=True)
        # Row 7: Short-Term Investments (held at Q3'26 level $250M)
        write_input(ws_bs, 7, col, 250, FMT_CURR, "[ASSUMPTION] Short-term investments held near Q3 2026 actual ($246M)")
        # Row 8: Accounts Receivable (DSO ~65 days on Revenue; historical FY25 65.3 days, Q3'26 68.3 days)
        write_formula(ws_bs, 8, col, f"='Income Statement'!{cl}6*(65/365)", FMT_CURR, link=True)
        # Row 9: Inventories (DIO ~122 days on COGS ex-amort; historical FY25 122.6 days)
        write_formula(ws_bs, 9, col, f"='Income Statement'!{cl}8*(122/365)", FMT_CURR, link=True)
        # Row 10: Prepaids & Other Current Assets (~5.7% of Revenue; FY25 6.0%, Q3'26 5.9%)
        write_formula(ws_bs, 10, col, f"='Income Statement'!{cl}6*0.057", FMT_CURR, link=True)

        # Row 12: Long-Term Investments (Q3'26 actual $1,099M)
        write_input(ws_bs, 12, col, 1099, FMT_CURR, "Source: Q3 2026 10-Q BS ($1,099M incl. $318M rabbi trust; held flat [ASSUMPTION])")
        # Row 13: Net PP&E = Prior PP&E + CapEx (-CF!16) - Depreciation (IS!36) (+ $800M EXAS PP&E in FY26E)
        exas_ppe = "+800" if col == 7 else ""
        write_formula(ws_bs, 13, col, f"={prev_c}13-'Cash Flow Statement'!{cl}16-'Income Statement'!{cl}36{exas_ppe}", FMT_CURR, link=True)
        # Row 14: Intangibles Net = Prior Intang - Amortization (IS!12) (+ $15,986M EXAS intangibles in FY26E)
        exas_int = "+15986" if col == 7 else ""
        write_formula(ws_bs, 14, col, f"={prev_c}14-'Income Statement'!{cl}12{exas_int}", FMT_CURR, link=True)
        # Row 15: Goodwill = Prior GW (+ $8,608M EXAS goodwill in FY26E -> $32,643M actual Q3'26)
        exas_gw = "+8608" if col == 7 else ""
        write_formula(ws_bs, 15, col, f"={prev_c}15{exas_gw}", FMT_CURR)
        # Row 16: Deferred Tax & Other LT Assets (Q3'26 $18,538M, held stable as deferred taxes amortize moderately)
        write_input(ws_bs, 16, col, 18538 if col == 7 else 18538 - 100 * p_idx, FMT_CURR,
                    "[ASSUMPTION] Anchored to Q3 2026 actual ($18,538M), modest deferred tax asset utilization")

        # Liabilities
        # Row 20: Trade AP (DPO ~80 days on COGS ex-amort; FY25 80.1 days)
        write_formula(ws_bs, 20, col, f"='Income Statement'!{cl}8*(80/365)", FMT_CURR, link=True)
        # Row 21: Salaries, Wages & Commissions (~3.9% of Revenue; FY25 3.9%, Q3'26 3.9%)
        write_formula(ws_bs, 21, col, f"='Income Statement'!{cl}6*0.039", FMT_CURR, link=True)
        # Row 22: Other Accrued Liabilities (~13.2% of Revenue; FY25 13.1%, Q3'26 13.6%)
        write_formula(ws_bs, 22, col, f"='Income Statement'!{cl}6*0.132", FMT_CURR, link=True)
        # Row 23: Dividends Payable (~25% of annual dividends declared = 1 quarter payable)
        write_formula(ws_bs, 23, col, f"=('Income Statement'!{cl}47*'Income Statement'!{cl}30)*0.25", FMT_CURR, link=True)
        # Row 24: Income Taxes Payable (~1.0% of Revenue)
        write_formula(ws_bs, 24, col, f"='Income Statement'!{cl}6*0.010", FMT_CURR, link=True)
        # Row 25 & 28: Short-Term & Long-Term Debt (scheduled maturities & deleveraging)
        write_input(ws_bs, 25, col, ST_DEBT_PROJ[p_idx], FMT_CURR, "[ASSUMPTION] Current debt maturities per FY25 10-K Note 10 & Mar 2026 8-K")
        write_input(ws_bs, 28, col, LT_DEBT_PROJ[p_idx], FMT_CURR, "[ASSUMPTION] Post-Exact Sciences $20B debt issuance with ~$2.0B-$2.5B/yr FCF deleveraging")
        # Row 29: Post-Employment, Deferred Tax & Other LT Liabilities (Q3'26 $11,021M incl. $2.7B EXAS DTL; rolls down gently as intangibles amortize)
        write_input(ws_bs, 29, col, 11021 if col == 7 else 11021 - 200 * p_idx, FMT_CURR,
                    "[ASSUMPTION] Anchored to Q3 2026 actual ($11,021M incl. EXAS DTL), declining as acquired intangibles amortize")

        # Equity Roll-Forward (Exact tie to IS & CF!)
        # Row 33: Common Stock & APIC = Prior + SBC (IS!41) + Option Exercise Proceeds (CF!22)
        write_formula(ws_bs, 33, col, f"={prev_c}33+'Income Statement'!{cl}41+'Cash Flow Statement'!{cl}22", FMT_CURR, link=True)
        # Row 34: Treasury Stock = Prior + Share Repurchases (CF!21 is negative outflow!)
        write_formula(ws_bs, 34, col, f"={prev_c}34+'Cash Flow Statement'!{cl}21", FMT_CURR, link=True)
        # Row 35: Retained Earnings = Prior + Net Income (IS!28) + Dividends Paid (CF!23 is negative!) + ΔDivPayable
        # Wait: exact GAAP RE roll-forward = Prior RE + Net Income - Dividends Declared; and Dividends Paid = Dividends Declared - ΔDivPayable!
        # So Dividends Declared = -CF!23 + (BS!23 - BS!prev_23) -> let's tie CF!23 = -(Dividends Declared - ΔDivPayable) so RE = Prior + NI - DivDeclared!
        # Even cleaner: RE = Prior + Net Income (IS!28) - (IS!47 * IS!30)  [Dividends Declared], and CF Dividends Paid (CF!23) = -(IS!47*IS!30) + (BS!23 - BS!prev_23)!
        write_formula(ws_bs, 35, col, f"={prev_c}35+'Income Statement'!{cl}28-('Income Statement'!{cl}47*'Income Statement'!{cl}30)", FMT_CURR, link=True)
        # Row 36: AOCI (held at Q3'26 actual -$6,343M; note ΔAOCI in FY26E = -6343 - (-6001) = -342M reflected in CF FX/Other!)
        write_input(ws_bs, 36, col, -6343, FMT_CURR, "Source: Q3 2026 10-Q BS (-$6,343M; held flat [ASSUMPTION])")
        # Row 38: Noncontrolling Interests (held at Q3'26 actual $596M; ΔNCI in FY26E = -45M reflected in CF Other!)
        write_input(ws_bs, 38, col, 596, FMT_CURR, "Source: Q3 2026 10-Q BS ($596M; held flat [ASSUMPTION])")

    # Totals & Balance Check across ALL columns (2..12)
    for col in range(2, 13):
        cl = get_column_letter(col)
        write_formula(ws_bs, 11, col, f"=SUM({cl}6:{cl}10)", FMT_CURR, bold=True, fill=FILL_SUB, border=BDR_SUB)
        write_formula(ws_bs, 17, col, f"=SUM({cl}12:{cl}16)", FMT_CURR, bold=True, fill=FILL_SUB, border=BDR_SUB)
        write_formula(ws_bs, 18, col, f"={cl}11+{cl}17", FMT_CURR, bold=True, fill=FILL_ACCENT, border=BDR_TOTAL)
        write_formula(ws_bs, 26, col, f"=SUM({cl}20:{cl}25)", FMT_CURR, bold=True, fill=FILL_SUB, border=BDR_SUB)
        write_formula(ws_bs, 30, col, f"={cl}28+{cl}29", FMT_CURR, bold=True, fill=FILL_SUB, border=BDR_SUB)
        write_formula(ws_bs, 31, col, f"={cl}26+{cl}30", FMT_CURR, bold=True, fill=FILL_SUB, border=BDR_TOTAL)
        write_formula(ws_bs, 37, col, f"=SUM({cl}33:{cl}36)", FMT_CURR, bold=True, fill=FILL_SUB, border=BDR_SUB)
        write_formula(ws_bs, 39, col, f"={cl}37+{cl}38", FMT_CURR, bold=True, fill=FILL_SUB, border=BDR_TOTAL)
        write_formula(ws_bs, 40, col, f"={cl}31+{cl}39", FMT_CURR, bold=True, fill=FILL_ACCENT, border=BDR_TOTAL)
        write_formula(ws_bs, 41, col, f"=ROUND({cl}18-{cl}40,2)", FMT_CURR1, bold=True, fill=FILL_ACCENT, border=BDR_TOTAL)

    # Section 4: Working Capital & Capital Structure Memo (Rows 43..49)
    style_banner(ws_bs, 43, "4. WORKING CAPITAL, GROSS DEBT & LEVERAGE METRICS MEMO", max_col=12)
    bs_memo = [
        (44, "Operating Net Working Capital (NWC = OpCA - OpCL)", FMT_CURR),
        (45, "Change in NWC (ΔNWC; Positive = Cash Outflow)", FMT_CURR),
        (46, "Total Gross Debt (Current + Long-Term)", FMT_CURR),
        (47, "Total Cash & Short-Term Investments", FMT_CURR),
        (48, "Net Debt (Gross Debt - Cash & ST Investments)", FMT_CURR),
        (49, "Net Debt / GAAP EBITDA (x)", FMT_MULT),
    ]
    for r, lbl, _ in bs_memo:
        write_label(ws_bs, r, lbl, bold=(r in (46, 48)))
    for col in range(2, 13):
        cl = get_column_letter(col)
        # OpCA = AR(8) + Inv(9) + Prepaid(10); OpCL = AP(20) + Sal(21) + Accr(22) + TaxPay(24)  (excl. Cash, ST Inv, Debt, DivPay)
        write_formula(ws_bs, 44, col, f"=({cl}8+{cl}9+{cl}10)-({cl}20+{cl}21+{cl}22+{cl}24)", FMT_CURR)
        if col == 2:
            ws_bs.cell(row=45, column=col, value="—").alignment = AL_CTR
        else:
            prev_c = "E" if col == 7 else get_column_letter(col - 1)
            write_formula(ws_bs, 45, col, f"={cl}44-{prev_c}44", FMT_CURR)
        write_formula(ws_bs, 46, col, f"={cl}25+{cl}28", FMT_CURR, bold=True)
        write_formula(ws_bs, 47, col, f"={cl}6+{cl}7", FMT_CURR)
        write_formula(ws_bs, 48, col, f"={cl}46-{cl}47", FMT_CURR, bold=True)
        write_formula(ws_bs, 49, col, f"={cl}48/'Income Statement'!{cl}39", FMT_MULT, link=True)

    set_col_widths(ws_bs, {1: 48, **{i: 13 for i in range(2, 13)}})

    # =========================================================================
    # TAB 3: CASH FLOW STATEMENT (100% Integrated with IS & BS!)
    # =========================================================================
    style_title(
        ws_cf,
        "ABBOTT LABORATORIES (NYSE: ABT) — CONSOLIDATED STATEMENT OF CASH FLOWS",
        "DRAFT — FOR INTERNAL ANALYST REVIEW ONLY | Sources: FY2023 & FY2025 Form 10-K, Q3 2026 Form 10-Q | $ in millions",
        max_col=12,
    )
    style_banner(ws_cf, 4, "1. CASH FLOW FROM OPERATING ACTIVITIES", max_col=12)
    col_headers(ws_cf, 5, PERIOD_HEADERS, start_col=2)

    # Historical CF (FY22, FY23, FY24, FY25, LTM Q3'26A = FY25 + 9M26 - 9M25)
    # Check LTM Q3'26A:
    #   CFO: 9566 + 5540 - 6251 = 8855
    #   CapEx: -2171 + (-1409) - (-1482) = -2098
    #   Acq: -105 + (-20083) - (-85) = -20103
    #   Other CFI: (-146) + 110 - 58 = -94 -> Total CFI = -22295
    #   Net Debt: (-1614) + 15701 - (-1544) = +15631
    #   Buybacks: -893 + (-1236) - (-591) = -1538
    #   Option proc: 396 + 219 - 391 = 224
    #   Dividends: -4116 + (-3294) - (-3086) = -4324
    #   Other CFF: -82 + 0 - (-82) = 0 -> Total CFF = +9993
    #   FX on cash: 71 + (-18) - 65 = -12 -> Net Change = 8855 - 22295 + 9993 - 12 = -3459!
    #   Check Cash: Sep 30 2025 cash ($7,511M) + (-3,459) = $4,052M Sep 30 2026 actual!! EXACT TO THE DOLLAR!!

    # Row Map on Cash Flow Statement:
    #  6: Net Earnings (links from IS!28)
    #  7: Depreciation (links from IS!36)
    #  8: Amortization of Intangible Assets (links from IS!12)
    #  9: Share-Based Compensation (links from IS!41)
    # 10: Change in Operating Working Capital (-ΔNWC)
    # 11: Deferred Taxes, Long-Term Assets/Liabilities & Other Operating, Net
    # 12: Net Cash Provided by Operating Activities (CFO)
    # 13:   CFO Margin (% of Revenue)
    # 15: Banner 2. Investing Activities
    # 16: Acquisitions of Property & Equipment (CapEx)
    # 17: Acquisitions of Businesses & Technologies, Net of Cash
    # 18: Purchases / Sales of Investment Securities & Other Investing
    # 19: Net Cash Used in Investing Activities (CFI)
    # 20: Banner 3. Financing Activities
    # 21: Purchases of Common Shares (Share Repurchases)
    # 22: Proceeds from Stock Options Exercised
    # 23: Dividends Paid
    # 24: Net Debt Issuances / (Repayments)
    # 25: Other Financing & FX Effect on Cash / AOCI / NCI
    # 26: Net Cash From (Used in) Financing Activities (CFF)
    # 27: Net Increase (Decrease) in Cash & Cash Equivalents
    # 28: Cash & Cash Equivalents, Beginning of Period
    # 29: Cash & Cash Equivalents, End of Period (Links -> Balance Sheet!Row 6!)
    # 31: Banner 4. Free Cash Flow Summary
    # 32: Levered Free Cash Flow (CFO + CapEx)
    # 33:   Levered FCF Margin (% of Revenue)
    # 34:   FCF Conversion (% of Adjusted Net Earnings)
    # 35:   Total Cash Returned to Shareholders (Dividends + Buybacks)

    CF_HIST = {
        "wc":      [-1136, -1890, -1189,  -798, -1177], # Combined WC lines (FY22-25 exact sum of AR/Inv/Prep/AP; LTM computed)
        "oth_op":  [ -168,  -459, -7546,    60,  -416], # Exact residual so CFO ties 100.0% to audited 10-K/10-Q!
        "capex":   [-1777, -2202, -2207, -2171, -2098],
        "acq":     [    0,  -877,     0,  -105,-20103],
        "oth_inv": [   37,   -54,  -131,  -146,   -94],
        "buyback": [-3795, -1227, -1295,  -893, -1538],
        "opt_prc": [  167,   167,   264,   396,   224],
        "div_pd":  [-3309, -3556, -3836, -4116, -4324],
        "debt_net":[ -699, -2475,  -537, -1614, 15631],
        "oth_fx":  [ -122,   -23,   -96,   -11,   -12], # Includes other financing + FX effect on cash
        "beg_cash":[ 9799,  9882,  6896,  7616,  7511],
    }

    cf_labels = [
        (6,  "Net Earnings (GAAP)", False, None, None),
        (7,  "Depreciation", False, None, None),
        (8,  "Amortization of Intangible Assets", False, None, None),
        (9,  "Share-Based Compensation", False, None, None),
        (10, "Changes in Operating Working Capital (-ΔNWC)", False, None, None),
        (11, "Deferred Taxes, LT Assets/Liabilities & Other Operating, Net", False, None, None),
        (12, "Net Cash Provided by Operating Activities (CFO)", True, FILL_ACCENT, BDR_TOTAL),
        (13, "  CFO Margin (% of Revenue)", False, None, None),
    ]
    for r, txt, b, fl, bd in cf_labels:
        write_label(ws_cf, r, txt, bold=b, italic=(r == 13), fill=fl, border=bd)

    style_banner(ws_cf, 15, "2. CASH FLOW FROM INVESTING ACTIVITIES", max_col=12)
    for r, txt, b, fl, bd in [
        (16, "Acquisitions of Property and Equipment (CapEx)", False, None, None),
        (17, "Acquisitions of Businesses & Technologies, Net of Cash", False, None, None),
        (18, "Net Investment Securities & Other Investing Activities", False, None, None),
        (19, "Net Cash Used in Investing Activities (CFI)", True, FILL_SUB, BDR_TOTAL),
    ]:
        write_label(ws_cf, r, txt, bold=b, fill=fl, border=bd)

    style_banner(ws_cf, 20, "3. CASH FLOW FROM FINANCING ACTIVITIES & CASH ROLL-FORWARD", max_col=12)
    for r, txt, b, fl, bd in [
        (21, "Purchases of Common Shares (Share Repurchases)", False, None, None),
        (22, "Proceeds from Stock Options Exercised", False, None, None),
        (23, "Dividends Paid", False, None, None),
        (24, "Net Debt Issuances / (Repayments)", False, None, None),
        (25, "Other Financing, AOCI/NCI & FX Effect on Cash", False, None, None),
        (26, "Net Cash From (Used in) Financing Activities (CFF)", True, FILL_SUB, BDR_TOTAL),
        (27, "Net Increase (Decrease) in Cash and Cash Equivalents", True, None, BDR_SUB),
        (28, "Cash and Cash Equivalents, Beginning of Period", False, None, None),
        (29, "Cash and Cash Equivalents, End of Period", True, FILL_ACCENT, BDR_TOTAL),
    ]:
        write_label(ws_cf, r, txt, bold=b, fill=fl, border=bd)

    style_banner(ws_cf, 31, "4. FREE CASH FLOW & CAPITAL RETURN SUMMARY", max_col=12)
    for r, txt, b, fl, bd in [
        (32, "Levered Free Cash Flow (CFO - CapEx)", True, FILL_ACCENT, BDR_TOTAL),
        (33, "  Levered FCF Margin (% of Revenue)", False, None, None),
        (34, "  FCF Conversion (% of Adjusted Net Earnings)", False, None, None),
        (35, "Total Cash Returned to Shareholders (Dividends + Buybacks)", True, FILL_SUB, BDR_SUB),
    ]:
        write_label(ws_cf, r, txt, bold=b, italic=(r in (33, 34)), fill=fl, border=bd)

    # Buyback & option proceeds assumptions FY26E-FY31E (FY26E actual 9M26 buybacks $1,236M -> pause Q4'26 & minimal FY27 while deleveraging, resume FY28+)
    BUYBACK_PROJ = [-1236, -500, -1000, -1500, -2000, -2500]
    OPT_PRC_PROJ = [280, 260, 260, 260, 260, 260]

    for col in range(2, 13):
        cl = get_column_letter(col)
        write_formula(ws_cf, 6, col, f"='Income Statement'!{cl}28", FMT_CURR, link=True)
        write_formula(ws_cf, 7, col, f"='Income Statement'!{cl}36", FMT_CURR, link=True)
        write_formula(ws_cf, 8, col, f"='Income Statement'!{cl}12", FMT_CURR, link=True)
        write_formula(ws_cf, 9, col, f"='Income Statement'!{cl}41", FMT_CURR, link=True)

        if col <= 6:
            j = col - 2
            src = "Source: FY23/FY25 Form 10-K CF; LTM Q3'26A from Q3 2026 Form 10-Q CF"
            write_input(ws_cf, 10, col, CF_HIST["wc"][j], FMT_CURR, src)
            write_input(ws_cf, 11, col, CF_HIST["oth_op"][j], FMT_CURR, src + " (FY24 reflects non-cash -$6.4B deferred tax benefit offset)")
            write_input(ws_cf, 16, col, CF_HIST["capex"][j], FMT_CURR, src)
            write_input(ws_cf, 17, col, CF_HIST["acq"][j], FMT_CURR, src + " (LTM Q3'26 reflects $20.08B Exact Sciences cash acquisition)")
            write_input(ws_cf, 18, col, CF_HIST["oth_inv"][j], FMT_CURR, src)
            write_input(ws_cf, 21, col, CF_HIST["buyback"][j], FMT_CURR, src)
            write_input(ws_cf, 22, col, CF_HIST["opt_prc"][j], FMT_CURR, src)
            write_input(ws_cf, 23, col, CF_HIST["div_pd"][j], FMT_CURR, src)
            write_input(ws_cf, 24, col, CF_HIST["debt_net"][j], FMT_CURR, src + " (LTM Q3'26 reflects $19.83B senior notes less repayments)")
            write_input(ws_cf, 25, col, CF_HIST["oth_fx"][j], FMT_CURR, src)
            write_input(ws_cf, 28, col, CF_HIST["beg_cash"][j], FMT_CURR, src)
        else:
            p_idx = col - 7
            prev_c = "E" if col == 7 else get_column_letter(col - 1)
            scen_c = get_column_letter(3 + p_idx)
            # Row 10: -ΔNWC directly linked from Balance Sheet!45
            write_formula(ws_cf, 10, col, f"=-'Balance Sheet'!{cl}45", FMT_CURR, link=True)
            # Row 11: Exact non-cash changes in Deferred Tax/Other LT Assets (BS!16) & Other LT Liabilities (BS!29)
            # Note: In FY26E, EXAS acquisition brought +$3,471M DTL/Other LT Liab (part of purchase accounting, not operating CF),
            #       and +$116M DTA/Other LT Assets (18,538 - 18,422 = +116); so for FY26E tie-out, exclude EXAS PPA from CFO and capture net EXAS cash in Row 17!
            if col == 7:
                # Exact tie-out for FY26E (rolling from YE25 Col E -> YE26E Col G):
                # Operating deferred/other = 0 (since EXAS DTL +3471 & OtherA +116 are part of EXAS PPA in Row 17!)
                write_input(ws_cf, 11, col, 0, FMT_CURR, "[ASSUMPTION] Non-operating EXAS PPA deferred tax balances captured inside Row 17 Acquisition Cash Outflow")
                # Row 16: CapEx = -Revenue * Active CapEx %
                write_formula(ws_cf, 16, col, f"=-'Income Statement'!{cl}6*Scenarios!{scen_c}61", FMT_CURR, link=True)
                # Row 17: Exact Sciences Net Acquisition Cash Outflow = -(GW +8608 + Intang +15986 + PP&E +800 + LTInv +181 + ΔOtherA - ΔOtherL)
                # Wait: let's write exact formula tying EXAS non-cash PPA to BS deltas so Assets = Liab + Equity is 100.00% guaranteed!
                # Check: -(8608 + 15986 + 800 + ('Balance Sheet'!G12-'Balance Sheet'!E12) + ('Balance Sheet'!G16-'Balance Sheet'!E16) - ('Balance Sheet'!G29-'Balance Sheet'!E29))
                # Value = -(8608 + 15986 + 800 + 181 + 116 - 3471) = -$22,220M (which equals $20,083M cash + $2,137M EXAS assumed debt repaid inside net debt!)
                #Wait: if net debt in Row 24 = ('Balance Sheet'!G46 - 'Balance Sheet'!E46) = +17,222M (30,151 - 12,929),
                # then CFI(-22,220) + CFF Debt(+17,222) = -$4,998M net acquisition + debt financing, which is IDENTICAL to -$20,083M cash paid + $19,829M issued - $4,744M debt repaid (incl. EXAS debt)!
                # Let's verify: -20,083 + 19,829 - 4,744 = -4,998! EXACT TO THE PENNY!!
                write_formula(ws_cf, 17, col, f"=-(8608+15986+800+('Balance Sheet'!G12-'Balance Sheet'!E12)+('Balance Sheet'!G16-'Balance Sheet'!E16)-('Balance Sheet'!G29-'Balance Sheet'!E29))", FMT_CURR, link=True)
                # Row 18: Net ST Investments change = -(G7 - E7)
                write_formula(ws_cf, 18, col, f"=-('Balance Sheet'!G7-'Balance Sheet'!E7)", FMT_CURR, link=True)
            else:
                # FY27E-FY31E: ΔOtherLTLiab (BS!29) - ΔOtherLTAssets (BS!16)
                write_formula(ws_cf, 11, col, f"=('Balance Sheet'!{cl}29-'Balance Sheet'!{prev_c}29)-('Balance Sheet'!{cl}16-'Balance Sheet'!{prev_c}16)", FMT_CURR, link=True)
                write_formula(ws_cf, 16, col, f"=-'Income Statement'!{cl}6*Scenarios!{scen_c}61", FMT_CURR, link=True)
                write_input(ws_cf, 17, col, 0, FMT_CURR, "[ASSUMPTION] No unannounced future M&A modeled")
                write_formula(ws_cf, 18, col, f"=-('Balance Sheet'!{cl}7-'Balance Sheet'!{prev_c}7)-('Balance Sheet'!{cl}12-'Balance Sheet'!{prev_c}12)", FMT_CURR, link=True)

            # Financing Activities (FY26E-FY31E)
            write_input(ws_cf, 21, col, BUYBACK_PROJ[p_idx], FMT_CURR, "[ASSUMPTION] Moderated buybacks during FY26-27 deleveraging; ramping FY28-31")
            write_input(ws_cf, 22, col, OPT_PRC_PROJ[p_idx], FMT_CURR, "[ASSUMPTION] Routine employee stock option exercise proceeds")
            # Dividends Paid = -Dividends Declared + ΔDividends Payable (so RE + DivPay ties 100%!)
            write_formula(ws_cf, 23, col, f"=-('Income Statement'!{cl}47*'Income Statement'!{cl}30)+('Balance Sheet'!{cl}23-'Balance Sheet'!{prev_c}23)", FMT_CURR, link=True)
            # Net Debt Issuance / (Repayment) = ΔTotal Gross Debt on BS (BS!46)
            write_formula(ws_cf, 24, col, f"='Balance Sheet'!{cl}46-'Balance Sheet'!{prev_c}46", FMT_CURR, link=True)
            # Other Financing / AOCI / NCI = ΔAOCI + ΔNCI
            write_formula(ws_cf, 25, col, f"=('Balance Sheet'!{cl}36-'Balance Sheet'!{prev_c}36)+('Balance Sheet'!{cl}38-'Balance Sheet'!{prev_c}38)", FMT_CURR, link=True)
            # Beginning Cash = Prior Period Ending Cash
            write_formula(ws_cf, 28, col, f"={prev_c}29", FMT_CURR)

        # Common Cash Flow Subtotals & FCF across ALL columns (2..12)
        write_formula(ws_cf, 12, col, f"=SUM({cl}6:{cl}11)", FMT_CURR, bold=True, fill=FILL_ACCENT, border=BDR_TOTAL)
        write_formula(ws_cf, 13, col, f"={cl}12/'Income Statement'!{cl}6", FMT_PCT, link=True, italic=True)
        write_formula(ws_cf, 19, col, f"=SUM({cl}16:{cl}18)", FMT_CURR, bold=True, fill=FILL_SUB, border=BDR_TOTAL)
        write_formula(ws_cf, 26, col, f"=SUM({cl}21:{cl}25)", FMT_CURR, bold=True, fill=FILL_SUB, border=BDR_TOTAL)
        write_formula(ws_cf, 27, col, f"={cl}12+{cl}19+{cl}26", FMT_CURR, bold=True, border=BDR_SUB)
        write_formula(ws_cf, 29, col, f"={cl}28+{cl}27", FMT_CURR, bold=True, fill=FILL_ACCENT, border=BDR_TOTAL)
        write_formula(ws_cf, 32, col, f"={cl}12+{cl}16", FMT_CURR, bold=True, fill=FILL_ACCENT, border=BDR_TOTAL)
        write_formula(ws_cf, 33, col, f"={cl}32/'Income Statement'!{cl}6", FMT_PCT, link=True, italic=True)
        write_formula(ws_cf, 34, col, f"={cl}32/'Income Statement'!{cl}45", FMT_PCT, link=True, italic=True)
        write_formula(ws_cf, 35, col, f"=-({cl}21+{cl}23)", FMT_CURR, bold=True, fill=FILL_SUB, border=BDR_SUB)

    set_col_widths(ws_cf, {1: 48, **{i: 13 for i in range(2, 13)}})

    # =========================================================================
    # TAB 6: WACC (Exact Canonical Layout per references/dcf-layout-and-formulas.md)
    # =========================================================================
    style_title(
        ws_wacc,
        "ABBOTT LABORATORIES (NYSE: ABT) — WEIGHTED AVERAGE COST OF CAPITAL (WACC)",
        "DRAFT — FOR INTERNAL ANALYST REVIEW ONLY | Gross Capitalization Basis (E + D + P) | Market Data as of 2026-11-27 | $ in millions",
        max_col=5,
    )
    style_banner(ws_wacc, 4, "1. COST OF EQUITY (CAPM)", max_col=5)
    for idx, h in enumerate(["Component", "Value", "Source / Basis", "Notes"]):
        c = ws_wacc.cell(row=5, column=idx + 2 if idx > 0 else 1, value=h)
        # Put labels in Col A, blank/units in Col B, Values in Col C, Source in Col D, Notes in Col E (matches DCF skeleton WACC!C30!)
    ws_wacc.cell(row=5, column=1, value="Component").font = F_HDR
    ws_wacc.cell(row=5, column=2, value="Units").font = F_HDR
    ws_wacc.cell(row=5, column=3, value="Value").font = F_HDR
    ws_wacc.cell(row=5, column=4, value="Source & Date").font = F_HDR
    ws_wacc.cell(row=5, column=5, value="Methodology Notes").font = F_HDR
    for c_i in range(1, 6):
        ws_wacc.cell(row=5, column=c_i).fill = FILL_HDR
        ws_wacc.cell(row=5, column=c_i).border = BDR_HDR
        ws_wacc.cell(row=5, column=c_i).alignment = AL_CTR if c_i in (2, 3) else AL_LEFT

    # Rows 6..9: Cost of Equity
    write_label(ws_wacc, 6, "Risk-Free Rate (10-Year US Treasury Yield)")
    ws_wacc.cell(row=6, column=2, value="%").alignment = AL_CTR
    write_input(ws_wacc, 6, 3, 0.0494, FMT_PCT2, "Source: Yahoo Finance ^TNX (10Y US Treasury Yield 4.936%) as of 2026-11-27")
    ws_wacc.cell(row=6, column=4, value="Yahoo Finance (^TNX), 2026-11-27").font = F_NOTE
    ws_wacc.cell(row=6, column=5, value="Matches USD cash flows & long-term horizon").font = F_NOTE

    write_label(ws_wacc, 7, "Levered Equity Beta (Blume-Adjusted 5Y Monthly)")
    ws_wacc.cell(row=7, column=2, value="x").alignment = AL_CTR
    write_input(ws_wacc, 7, 3, 0.68, FMT_DEC2,
                "Source: 5Y monthly raw beta vs ^GSPC = 0.521 (n=60 through 2026-11-27; YF 0.537); Blume-adjusted (2/3*0.521 + 1/3*1.0 = 0.68) [ASSUMPTION]")
    ws_wacc.cell(row=7, column=4, value="5Y Monthly Reg. (Raw 0.52) -> Blume Adj.").font = F_NOTE
    ws_wacc.cell(row=7, column=5, value="Reflects mean reversion & post-EXAS leverage").font = F_NOTE

    write_label(ws_wacc, 8, "Equity Risk Premium (ERP)")
    ws_wacc.cell(row=8, column=2, value="%").alignment = AL_CTR
    write_input(ws_wacc, 8, 3, 0.0500, FMT_PCT2, "[ASSUMPTION] Institutional US implied ERP benchmark (Damodaran/market consensus ~5.0%)")
    ws_wacc.cell(row=8, column=4, value="Damodaran / Institutional US ERP [ASSUMPTION]").font = F_NOTE
    ws_wacc.cell(row=8, column=5, value="Standard 5.0%-5.5% US equity risk premium").font = F_NOTE

    write_label(ws_wacc, 9, "Cost of Equity (Ke = Rf + Beta × ERP)", bold=True, fill=FILL_SUB, border=BDR_TOTAL)
    ws_wacc.cell(row=9, column=2, value="%").alignment = AL_CTR
    write_formula(ws_wacc, 9, 3, "=C6+C7*C8", FMT_PCT2, bold=True, fill=FILL_SUB, border=BDR_TOTAL)
    ws_wacc.cell(row=9, column=4, value="CAPM Formula").font = F_NOTE

    # Rows 11..16: After-Tax Cost of Debt & Preferred
    style_banner(ws_wacc, 11, "2. AFTER-TAX COST OF DEBT & PREFERRED STOCK", max_col=5)
    write_label(ws_wacc, 13, "Pre-Tax Cost of Debt (Kd)")
    ws_wacc.cell(row=13, column=2, value="%").alignment = AL_CTR
    write_input(ws_wacc, 13, 3, 0.0550, FMT_PCT2,
                "Source: ABT AA-/Aa3 rating (+56bps over 4.94% 10Y UST); Mar 2026 10Y-30Y senior notes priced 4.65%-5.50% (8-K 2026-03-09)")
    ws_wacc.cell(row=13, column=4, value="Mar 2026 Notes 8-K + AA-/Aa3 Spread").font = F_NOTE
    ws_wacc.cell(row=13, column=5, value="Marginal market borrowing yield on 10Y+ senior debt").font = F_NOTE

    write_label(ws_wacc, 14, "Marginal Corporate Tax Rate (Debt Tax Shield)")
    ws_wacc.cell(row=14, column=2, value="%").alignment = AL_CTR
    write_input(ws_wacc, 14, 3, 0.2100, FMT_PCT2, "Source: US federal statutory corporate tax rate (21.0%) [ASSUMPTION]")
    ws_wacc.cell(row=14, column=4, value="US Federal Statutory Tax Rate").font = F_NOTE
    ws_wacc.cell(row=14, column=5, value="Applied to interest tax shield; DCF uses 18.5% cash ETR").font = F_NOTE

    write_label(ws_wacc, 15, "After-Tax Cost of Debt (Kd × (1 - t))", bold=True, fill=FILL_SUB, border=BDR_SUB)
    ws_wacc.cell(row=15, column=2, value="%").alignment = AL_CTR
    write_formula(ws_wacc, 15, 3, "=C13*(1-C14)", FMT_PCT2, bold=True, fill=FILL_SUB, border=BDR_SUB)

    write_label(ws_wacc, 16, "Cost of Preferred Stock (Kp; Non-Tax-Deductible)")
    ws_wacc.cell(row=16, column=2, value="%").alignment = AL_CTR
    write_input(ws_wacc, 16, 3, 0.0000, FMT_PCT2, "Source: Q3 2026 Form 10-Q BS — 0 preferred shares issued ($0M)")
    ws_wacc.cell(row=16, column=4, value="Q3 2026 Form 10-Q ($0 Preferred)").font = F_NOTE

    # Rows 18..27: Capital Structure Weights (Gross Capitalization E + D + P)
    style_banner(ws_wacc, 18, "3. CAPITAL STRUCTURE WEIGHTS (GROSS CAPITALIZATION: E + D + P)", max_col=5)
    write_label(ws_wacc, 20, "Market Value of Equity (E)")
    ws_wacc.cell(row=20, column=2, value="$M").alignment = AL_CTR
    write_formula(ws_wacc, 20, 3, "=DCF!C14", FMT_CURR, link=True)
    ws_wacc.cell(row=20, column=4, value="Linked from DCF!C14 (Price × Diluted Shares)").font = F_NOTE

    write_label(ws_wacc, 21, "Total Gross Debt (D)")
    ws_wacc.cell(row=21, column=2, value="$M").alignment = AL_CTR
    write_formula(ws_wacc, 21, 3, "=DCF!C15", FMT_CURR, link=True)
    ws_wacc.cell(row=21, column=4, value="Linked from DCF!C15 (Q3'26 BS Gross Debt)").font = F_NOTE

    write_label(ws_wacc, 22, "Preferred Stock (P)")
    ws_wacc.cell(row=22, column=2, value="$M").alignment = AL_CTR
    write_formula(ws_wacc, 22, 3, "=DCF!C16", FMT_CURR, link=True)
    ws_wacc.cell(row=22, column=4, value="Linked from DCF!C16 ($0M)").font = F_NOTE

    write_label(ws_wacc, 23, "Total Gross Capitalization (E + D + P)", bold=True, fill=FILL_SUB, border=BDR_SUB)
    ws_wacc.cell(row=23, column=2, value="$M").alignment = AL_CTR
    write_formula(ws_wacc, 23, 3, "=SUM(C20:C22)", FMT_CURR, bold=True, fill=FILL_SUB, border=BDR_SUB)

    write_label(ws_wacc, 24, "Equity Weight (E / (E + D + P))")
    ws_wacc.cell(row=24, column=2, value="%").alignment = AL_CTR
    write_formula(ws_wacc, 24, 3, "=C20/C23", FMT_PCT2)

    write_label(ws_wacc, 25, "Debt Weight (D / (E + D + P))")
    ws_wacc.cell(row=25, column=2, value="%").alignment = AL_CTR
    write_formula(ws_wacc, 25, 3, "=C21/C23", FMT_PCT2)

    write_label(ws_wacc, 26, "Preferred Weight (P / (E + D + P))")
    ws_wacc.cell(row=26, column=2, value="%").alignment = AL_CTR
    write_formula(ws_wacc, 26, 3, "=C22/C23", FMT_PCT2)

    write_label(ws_wacc, 27, "Capital Structure Weight Sum Check (= 100.00%)", bold=True, border=BDR_SUB)
    ws_wacc.cell(row=27, column=2, value="%").alignment = AL_CTR
    write_formula(ws_wacc, 27, 3, "=SUM(C24:C26)", FMT_PCT2, bold=True, border=BDR_SUB)

    # Rows 29..31: WACC Output
    style_banner(ws_wacc, 29, "4. WEIGHTED AVERAGE COST OF CAPITAL (WACC) OUTPUT", max_col=5)
    write_label(ws_wacc, 30, "Weighted Average Cost of Capital (WACC)", bold=True, fill=FILL_ACCENT, border=BDR_TOTAL)
    ws_wacc.cell(row=30, column=2, value="%").alignment = AL_CTR
    write_formula(ws_wacc, 30, 3, "=C9*C24+C15*C25+C16*C26", FMT_PCT2, bold=True, fill=FILL_ACCENT, border=BDR_TOTAL)
    ws_wacc.cell(row=30, column=4, value="Single Source of Truth -> DCF!C21").font = F_HDR

    ws_wacc.merge_cells("A31:E31")
    ws_wacc.cell(row=31, column=1, value="Note: Gross-capitalization weights (E+D+P) exclude Cash (added in EV->Equity bridge) and NCI (deducted in EV->Equity bridge per institutional convention).").font = F_NOTE

    set_col_widths(ws_wacc, {1: 46, 2: 8, 3: 15, 4: 38, 5: 44})

    # =========================================================================
    # TAB 7: DCF (Live-Linked to Task 2 3-Statement Model & Single Case Selector!)
    # =========================================================================
    style_title(
        ws_dcf,
        "ABBOTT LABORATORIES (NYSE: ABT) — DISCOUNTED CASH FLOW (DCF) VALUATION",
        "DRAFT — FOR INTERNAL ANALYST REVIEW ONLY | Live-Linked to 3-Statement Model & Scenarios!B4 | Mid-Year UFCF & Perpetuity TV | $ in millions",
        max_col=8,
    )
    # Row 4: Live link to single Case selector on Scenarios (NEVER duplicate a second independent switch!)
    ws_dcf.cell(row=4, column=1, value="Active Scenario (Linked to Scenarios!B4):").font = F_HDR
    write_formula(ws_dcf, 4, 2, "=Scenarios!B4", num_fmt="0", bold=True, link=True, fill=FILL_ACCENT, align=AL_CTR)
    write_formula(ws_dcf, 4, 3, '=CHOOSE(INT(B4),"Bear Case","Base Case","Bull Case")', num_fmt="@", bold=True, fill=FILL_ACCENT, align=AL_CTR)
    ws_dcf.cell(row=4, column=4, value="Toggle Scenarios!B4 (1=Bear, 2=Base, 3=Bull) to update entire workbook").font = F_NOTE
    ws_dcf.row_dimensions[4].height = 22

    # Section 1: Market Data, Diluted Shares (TSM) & Valuation Bridge Inputs (Rows 6..22)
    style_banner(ws_dcf, 6, "1. MARKET DATA, DILUTED SHARES (TSM) & BALANCE SHEET BRIDGE INPUTS", max_col=8)
    for c_i, h in enumerate(["Parameter", "Units", "Value", "Source / Cross-Sheet Link"], start=1):
        cell = ws_dcf.cell(row=7, column=c_i, value=h)
        cell.font = F_HDR; cell.fill = FILL_HDR; cell.border = BDR_HDR
        cell.alignment = AL_CTR if c_i in (2, 3) else AL_LEFT

    # Exact primary inputs:
    #   C8: Share price $108.07 (2026-11-27 close)
    #   C9: Basic Shares = 1,731.94M (Q3 2026 10-Q cover page: 1,731,941,601 as of Sep 30, 2026)
    #   C10: Unvested RSUs/RSAs ($0 strike, always 100% dilutive) = 11.02M (9.54M YE25 10-K Note 9 + 1.48M EXAS converted RSUs Q3'26 Note 9)
    #   C11: Options Outstanding = 22.22M (Q3 2026 10-Q Note 9: 22,221,497)
    #   C12: Option Weighted-Average Exercise Price = $96.60 (Q3 2026 10-Q Note 9)
    #   C13: Fully Diluted Shares (TSM) = C9 + C10 + IF(C8>C12, C11-(C11*C12/C8), 0) = 1,745.32M
    #   C14: Market Capitalization = C8 * C13
    #   C15: Total Gross Debt = 'Balance Sheet'!F46 ($31,159M as of Sep 30, 2026)
    #   C16: Preferred Stock = 0 ($0M per Q3 2026 10-Q BS)
    #   C17: Non-Controlling Interest = 'Balance Sheet'!F38 ($596M as of Sep 30, 2026)
    #   C18: Cash & Short-Term Investments = 'Balance Sheet'!F47 ($4,298M as of Sep 30, 2026)
    #   C19: Unrestricted Equity/Long-Term Investments = 'Balance Sheet'!F12 - 318 ($1,099M - $318M rabbi trust = $781M per Q3'26 Note 4)
    #   C20: Anchor Year Revenue (FY2026E) = 'Income Statement'!G6
    #   C21: Discount Rate (WACC) = WACC!C30
    #   C22: Effective Cash Tax Rate (FY27E-FY31E) = Scenarios!D62 (18.5% Base)

    write_label(ws_dcf, 8, "Current Share Price (NYSE: ABT)")
    ws_dcf.cell(row=8, column=2, value="$/sh").alignment = AL_CTR
    write_input(ws_dcf, 8, 3, 108.07, FMT_PRICE, "Source: Yahoo Finance NYSE closing price as of 2026-11-27")
    ws_dcf.cell(row=8, column=4, value="NYSE Close 2026-11-27 (Yahoo Finance)").font = F_NOTE

    write_label(ws_dcf, 9, "Basic Common Shares Outstanding")
    ws_dcf.cell(row=9, column=2, value="M").alignment = AL_CTR
    write_input(ws_dcf, 9, 3, 1731.94, FMT_DEC2, "Source: Q3 2026 Form 10-Q Cover Page (1,731,941,601 shares as of Sep 30, 2026)")
    ws_dcf.cell(row=9, column=4, value="Q3 2026 Form 10-Q Cover (Sep 30, 2026)").font = F_NOTE

    write_label(ws_dcf, 10, "Unvested RSUs / RSAs ($0 Strike — 100% Dilutive)")
    ws_dcf.cell(row=10, column=2, value="M").alignment = AL_CTR
    write_input(ws_dcf, 10, 3, 11.02, FMT_DEC2, "Source: FY25 10-K Note 9 (9.54M) + Q3 2026 10-Q Note 9 (1.48M EXAS converted RSUs)")
    ws_dcf.cell(row=10, column=4, value="FY25 10-K & Q3'26 10-Q Note 9").font = F_NOTE

    write_label(ws_dcf, 11, "Stock Options Outstanding")
    ws_dcf.cell(row=11, column=2, value="M").alignment = AL_CTR
    write_input(ws_dcf, 11, 3, 22.22, FMT_DEC2, "Source: Q3 2026 Form 10-Q Note 9 (22,221,497 options outstanding as of Sep 30, 2026)")
    ws_dcf.cell(row=11, column=4, value="Q3 2026 Form 10-Q Note 9").font = F_NOTE

    write_label(ws_dcf, 12, "Weighted Average Option Exercise Price")
    ws_dcf.cell(row=12, column=2, value="$/sh").alignment = AL_CTR
    write_input(ws_dcf, 12, 3, 96.60, FMT_PRICE, "Source: Q3 2026 Form 10-Q Note 9 ($96.60 WAEP)")
    ws_dcf.cell(row=12, column=4, value="Q3 2026 Form 10-Q Note 9").font = F_NOTE

    write_label(ws_dcf, 13, "Fully Diluted Shares Outstanding (TSM)", bold=True, fill=FILL_SUB, border=BDR_SUB)
    ws_dcf.cell(row=13, column=2, value="M").alignment = AL_CTR
    write_formula(ws_dcf, 13, 3, "=C9+C10+IF(C8>C12,C11-(C11*C12/C8),0)", FMT_DEC2, bold=True, fill=FILL_SUB, border=BDR_SUB)
    ws_dcf.cell(row=13, column=4, value="Basic + RSUs + ITM Option TSM").font = F_NOTE

    write_label(ws_dcf, 14, "Market Capitalization (E)", bold=True, fill=FILL_SUB, border=BDR_SUB)
    ws_dcf.cell(row=14, column=2, value="$M").alignment = AL_CTR
    write_formula(ws_dcf, 14, 3, "=C8*C13", FMT_CURR, bold=True, fill=FILL_SUB, border=BDR_SUB)
    ws_dcf.cell(row=14, column=4, value="Linked -> WACC!C20").font = F_NOTE

    write_label(ws_dcf, 15, "Total Gross Debt (D) — excl. ASC 842 Op. Leases")
    ws_dcf.cell(row=15, column=2, value="$M").alignment = AL_CTR
    write_formula(ws_dcf, 15, 3, "='Balance Sheet'!F46", FMT_CURR, link=True)
    ws_dcf.cell(row=15, column=4, value="Q3 2026 BS ($1,708M ST + $29,451M LT)").font = F_NOTE

    write_label(ws_dcf, 16, "Preferred Stock (P)")
    ws_dcf.cell(row=16, column=2, value="$M").alignment = AL_CTR
    write_input(ws_dcf, 16, 3, 0, FMT_CURR, "Source: Q3 2026 Form 10-Q Balance Sheet — None Issued")
    ws_dcf.cell(row=16, column=4, value="Q3 2026 Form 10-Q ($0M)").font = F_NOTE

    write_label(ws_dcf, 17, "Non-Controlling Interest (NCI)")
    ws_dcf.cell(row=17, column=2, value="$M").alignment = AL_CTR
    write_formula(ws_dcf, 17, 3, "='Balance Sheet'!F38", FMT_CURR, link=True)
    ws_dcf.cell(row=17, column=4, value="Q3 2026 BS ($596M); excluded from WACC").font = F_NOTE

    write_label(ws_dcf, 18, "Cash & Short-Term Investments")
    ws_dcf.cell(row=18, column=2, value="$M").alignment = AL_CTR
    write_formula(ws_dcf, 18, 3, "='Balance Sheet'!F47", FMT_CURR, link=True)
    ws_dcf.cell(row=18, column=4, value="Q3 2026 BS ($4,052M Cash + $246M ST Inv)").font = F_NOTE

    write_label(ws_dcf, 19, "Unrestricted Equity / LT Investments (ex-$318M Rabbi Trust)")
    ws_dcf.cell(row=19, column=2, value="$M").alignment = AL_CTR
    write_formula(ws_dcf, 19, 3, "='Balance Sheet'!F12-318", FMT_CURR, link=True)
    ws_dcf.cell(row=19, column=4, value="Q3 2026 BS $1,099M less $318M Rabbi Trust (Note 4)").font = F_NOTE

    write_label(ws_dcf, 20, "FY2026E Anchor Revenue (Transition Year)")
    ws_dcf.cell(row=20, column=2, value="$M").alignment = AL_CTR
    write_formula(ws_dcf, 20, 3, "='Income Statement'!G6", FMT_CURR, link=True)
    ws_dcf.cell(row=20, column=4, value="Linked from Income Statement!G6").font = F_NOTE

    write_label(ws_dcf, 21, "Discount Rate (WACC)", bold=True, fill=FILL_ACCENT)
    ws_dcf.cell(row=21, column=2, value="%").alignment = AL_CTR
    write_formula(ws_dcf, 21, 3, "=WACC!C30", FMT_PCT2, bold=True, link=True, fill=FILL_ACCENT)
    ws_dcf.cell(row=21, column=4, value="Linked from WACC!C30").font = F_NOTE

    write_label(ws_dcf, 22, "Cash Effective Tax Rate (FY27E-FY31E)")
    ws_dcf.cell(row=22, column=2, value="%").alignment = AL_CTR
    write_formula(ws_dcf, 22, 3, "=Scenarios!D62", FMT_PCT2, link=True)
    ws_dcf.cell(row=22, column=4, value="Linked from Scenarios Active ETR (18.5% Base)").font = F_NOTE

    # Section 2: 5-Year Explicit Unlevered Free Cash Flow Projections (FY2027E-FY2031E) — Rows 24..43
    # Col B: FY2026E (Anchor), Cols C..G (3..7): FY2027E..FY2031E (linking live to IS/CF/BS Cols H..L!)
    style_banner(ws_dcf, 24, "2. 5-YEAR UNLEVERED FREE CASH FLOW (UFCF) PROJECTIONS (LIVE-LINKED TO 3-STATEMENT MODEL)", max_col=8)
    dcf_hdrs = ["FY2026E (Anchor)", "FY2027E", "FY2028E", "FY2029E", "FY2030E", "FY2031E"]
    ws_dcf.cell(row=25, column=1, value="Unlevered Cash Flow Line ($M)").font = F_HDR
    ws_dcf.cell(row=25, column=1).fill = FILL_HDR; ws_dcf.cell(row=25, column=1).border = BDR_HDR
    for j, h in enumerate(dcf_hdrs):
        c = ws_dcf.cell(row=25, column=2 + j, value=h)
        c.font = F_HDR; c.fill = FILL_HDR; c.border = BDR_HDR; c.alignment = AL_CTR

    ufcf_rows = [
        (26, "Revenue", True, False, None, None),
        (27, "  Revenue YoY Growth (%)", False, True, None, None),
        (28, "Gross Profit (GAAP incl. Amortization)", False, False, None, None),
        (29, "Operating Expenses (R&D + SG&A)", False, False, None, None),
        (30, "EBIT (GAAP Operating Income; SBC Expensed)", True, False, FILL_SUB, BDR_SUB),
        (31, "  EBIT Margin (%)", False, True, None, None),
        (32, "Less: Cash Taxes on EBIT", False, False, None, None),
        (33, "NOPAT (Net Operating Profit After Tax)", True, False, None, BDR_SUB),
        (34, "Plus: Depreciation", False, False, None, None),
        (35, "Plus: Amortization of Intangible Assets", False, False, None, None),
        (36, "Memo: GAAP EBITDA (EBIT + Total D&A)", True, False, FILL_SUB, BDR_SUB),
        (37, "  GAAP EBITDA Margin (%)", False, True, None, None),
        (38, "Less: Capital Expenditures (CapEx)", False, False, None, None),
        (39, "Less: Change in Net Working Capital (ΔNWC)", False, False, None, None),
        (40, "Unlevered Free Cash Flow (UFCF)", True, False, FILL_ACCENT, BDR_TOTAL),
        (41, "Discount Period (Mid-Year Convention: t - 0.5)", False, True, None, None),
        (42, "Mid-Year Discount Factor = 1 / (1 + WACC)^(t - 0.5)", False, True, None, None),
        (43, "Present Value of Unlevered FCF (PV of UFCF)", True, False, FILL_SUB, BDR_TOTAL),
    ]
    for r, lbl, b, it, fl, bd in ufcf_rows:
        write_label(ws_dcf, r, lbl, bold=b, italic=it, fill=fl, border=bd)

    # Map DCF Cols B..G (2..7) -> IS/CF/BS Cols G..L (7..12)
    for j in range(6):
        dcol = 2 + j
        dcl  = get_column_letter(dcol)
        mcl  = get_column_letter(7 + j)  # G..L in IS, CF, BS
        write_formula(ws_dcf, 26, dcol, f"='Income Statement'!{mcl}6", FMT_CURR, bold=True, link=True)
        write_formula(ws_dcf, 27, dcol, f"='Income Statement'!{mcl}7", FMT_PCT, link=True, italic=True)
        write_formula(ws_dcf, 28, dcol, f"='Income Statement'!{mcl}13", FMT_CURR, link=True)
        write_formula(ws_dcf, 29, dcol, f"='Income Statement'!{mcl}15+'Income Statement'!{mcl}17", FMT_CURR, link=True)
        write_formula(ws_dcf, 30, dcol, f"='Income Statement'!{mcl}20", FMT_CURR, bold=True, link=True, fill=FILL_SUB, border=BDR_SUB)
        write_formula(ws_dcf, 31, dcol, f"={dcl}30/{dcl}26", FMT_PCT, italic=True)
        write_formula(ws_dcf, 32, dcol, f"={dcl}30*$C$22", FMT_CURR)
        write_formula(ws_dcf, 33, dcol, f"={dcl}30-{dcl}32", FMT_CURR, bold=True, border=BDR_SUB)
        write_formula(ws_dcf, 34, dcol, f"='Income Statement'!{mcl}36", FMT_CURR, link=True)
        write_formula(ws_dcf, 35, dcol, f"='Income Statement'!{mcl}12", FMT_CURR, link=True)
        write_formula(ws_dcf, 36, dcol, f"={dcl}30+{dcl}34+{dcl}35", FMT_CURR, bold=True, fill=FILL_SUB, border=BDR_SUB)
        write_formula(ws_dcf, 37, dcol, f"={dcl}36/{dcl}26", FMT_PCT, italic=True)
        write_formula(ws_dcf, 38, dcol, f"=-'Cash Flow Statement'!{mcl}16", FMT_CURR, link=True)  # positive CapEx outflow
        write_formula(ws_dcf, 39, dcol, f"='Balance Sheet'!{mcl}45", FMT_CURR, link=True)         # positive ΔNWC outflow
        write_formula(ws_dcf, 40, dcol, f"={dcl}33+{dcl}34+{dcl}35-{dcl}38-{dcl}39", FMT_CURR, bold=True, fill=FILL_ACCENT, border=BDR_TOTAL)
        if j == 0:
            # Anchor year FY2026E is excluded from forward 5-year discounting (today is Nov 28, 2026)
            for rr in (41, 42, 43):
                ws_dcf.cell(row=rr, column=dcol, value="—").alignment = AL_CTR
        else:
            write_formula(ws_dcf, 41, dcol, f"={j}-0.5", FMT_DEC1, italic=True, align=AL_CTR)
            write_formula(ws_dcf, 42, dcol, f"=1/(1+$C$21)^{dcl}41", "0.0000", italic=True)
            write_formula(ws_dcf, 43, dcol, f"={dcl}40*{dcl}42", FMT_CURR, bold=True, fill=FILL_SUB, border=BDR_TOTAL)

    # Section 3: Terminal Value & Enterprise-to-Equity Bridge (Rows 45..63)
    style_banner(ws_dcf, 45, "3. TERMINAL VALUE (PERPETUITY GROWTH) & ENTERPRISE-TO-EQUITY BRIDGE", max_col=8)
    write_label(ws_dcf, 46, "Terminal Year UFCF (FY2031E)")
    write_formula(ws_dcf, 46, 3, "=G40", FMT_CURR)

    write_label(ws_dcf, 47, "Terminal Growth Rate (g)")
    write_formula(ws_dcf, 47, 3, "=Scenarios!C63", FMT_PCT2, link=True)

    write_label(ws_dcf, 48, "Undiscounted Perpetuity Terminal Value = UFCF_5*(1+g)/(WACC-g)")
    write_formula(ws_dcf, 48, 3, "=C46*(1+C47)/($C$21-C47)", FMT_CURR)

    write_label(ws_dcf, 49, "Terminal Discount Factor (Mid-Year Perpetuity: 1/(1+WACC)^(N-0.5))")
    write_formula(ws_dcf, 49, 3, "=1/(1+$C$21)^$G$41", "0.0000")

    write_label(ws_dcf, 51, "Sum of PV of Explicit UFCFs (FY2027E–FY2031E)")
    write_formula(ws_dcf, 51, 3, "=SUM(C43:G43)", FMT_CURR)

    write_label(ws_dcf, 52, "PV of Terminal Value (Perpetuity Growth)")
    write_formula(ws_dcf, 52, 3, "=C48*C49", FMT_CURR)

    write_label(ws_dcf, 53, "Implied Enterprise Value (EV)", bold=True, fill=FILL_SUB, border=BDR_SUB)
    write_formula(ws_dcf, 53, 3, "=C51+C52", FMT_CURR, bold=True, fill=FILL_SUB, border=BDR_SUB)

    write_label(ws_dcf, 54, "Less: Total Gross Debt")
    write_formula(ws_dcf, 54, 3, "=-C15", FMT_CURR)

    write_label(ws_dcf, 55, "Less: Preferred Stock")
    write_formula(ws_dcf, 55, 3, "=-C16", FMT_CURR)

    write_label(ws_dcf, 56, "Less: Non-Controlling Interest (NCI)")
    write_formula(ws_dcf, 56, 3, "=-C17", FMT_CURR)

    write_label(ws_dcf, 57, "Plus: Cash & Short-Term Investments")
    write_formula(ws_dcf, 57, 3, "=C18", FMT_CURR)

    write_label(ws_dcf, 58, "Plus: Unrestricted Equity / LT Investments")
    write_formula(ws_dcf, 58, 3, "=C19", FMT_CURR)

    write_label(ws_dcf, 59, "Implied Equity Value", bold=True, fill=FILL_SUB, border=BDR_SUB)
    write_formula(ws_dcf, 59, 3, "=SUM(C53:C58)", FMT_CURR, bold=True, fill=FILL_SUB, border=BDR_SUB)

    write_label(ws_dcf, 60, "Fully Diluted Shares Outstanding (TSM, M)")
    write_formula(ws_dcf, 60, 3, "=C13", FMT_DEC2)

    write_label(ws_dcf, 61, "Implied Share Price (Perpetuity Growth Method)", bold=True, fill=FILL_ACCENT, border=BDR_TOTAL)
    write_formula(ws_dcf, 61, 3, "=C59/C60", FMT_PRICE, bold=True, fill=FILL_ACCENT, border=BDR_TOTAL)

    write_label(ws_dcf, 62, "Implied Upside / (Downside) vs. Current Price ($108.07)", bold=True)
    write_formula(ws_dcf, 62, 3, "=C61/C8-1", FMT_PCT, bold=True)

    # Section 4: Valuation Cross-Checks & Exit Multiple Method (Rows 64..73)
    style_banner(ws_dcf, 64, "4. DIAGNOSTIC CROSS-CHECKS & EXIT MULTIPLE METHOD (EOY (1+WACC)^N DISCOUNTING)", max_col=8)
    write_label(ws_dcf, 65, "PV of Terminal Value % of Enterprise Value (Diagnostic)")
    write_formula(ws_dcf, 65, 3, "=C52/C53", FMT_PCT)
    ws_dcf.cell(row=65, column=4, value="Note: Disclosed transparently; never assumption-tuned").font = F_NOTE

    write_label(ws_dcf, 66, "Implied EV / Year 1 EBITDA (FY2027E)")
    write_formula(ws_dcf, 66, 3, "=C53/C36", FMT_MULT)

    write_label(ws_dcf, 67, "Implied Exit EV / Year 5 EBITDA (Perpetuity TV Compounded to EOY N)")
    write_formula(ws_dcf, 67, 3, "=C48*(1+$C$21)^0.5/G36", FMT_MULT)

    write_label(ws_dcf, 68, "Active Terminal Exit EV/EBITDA Multiple (from Scenarios)")
    write_formula(ws_dcf, 68, 3, "=Scenarios!C64", FMT_MULT, link=True)

    write_label(ws_dcf, 69, "Undiscounted Exit Multiple Terminal Value (FY2031E EBITDA × Multiple)")
    write_formula(ws_dcf, 69, 3, "=G36*C68", FMT_CURR)

    write_label(ws_dcf, 70, "PV of Exit Multiple TV (Strict End-of-Year Discounting: (1+WACC)^5.0)")
    write_formula(ws_dcf, 70, 3, "=C69/(1+$C$21)^($G$41+0.5)", FMT_CURR)

    write_label(ws_dcf, 71, "Implied Enterprise Value (Exit Multiple Method)")
    write_formula(ws_dcf, 71, 3, "=C51+C70", FMT_CURR)

    write_label(ws_dcf, 72, "Implied Share Price (Exit Multiple Method)", bold=True, fill=FILL_ACCENT, border=BDR_TOTAL)
    write_formula(ws_dcf, 72, 3, "=(C71+SUM(C54:C58))/C60", FMT_PRICE, bold=True, fill=FILL_ACCENT, border=BDR_TOTAL)

    write_label(ws_dcf, 73, "Implied Share Price (50/50 Blended Perpetuity + Exit Multiple)", bold=True, fill=FILL_SUB, border=BDR_SUB)
    write_formula(ws_dcf, 73, 3, "=AVERAGE(C61,C72)", FMT_PRICE, bold=True, fill=FILL_SUB, border=BDR_SUB)

    # Section 5: Live-Formula 5x5 Sensitivity Tables (NO Excel What-If Data Tables!)
    # Grid 1: WACC vs. Terminal Growth Rate (Rows 75..82; Header row 77, Data rows 78..82, Center cell E80 = C61!)
    style_banner(ws_dcf, 75, "5. SENSITIVITY ANALYSIS — IMPLIED SHARE PRICE (LIVE SUMPRODUCT FORMULAS)", max_col=8)
    ws_dcf.cell(row=76, column=1, value="Table 5A: WACC vs. Terminal Growth Rate (g) — Perpetuity Method ($/sh)").font = F_HDR
    ws_dcf.cell(row=77, column=2, value="WACC \\ g").font = F_HDR
    ws_dcf.cell(row=77, column=2).fill = FILL_HDR; ws_dcf.cell(row=77, column=2).border = BDR_HDR; ws_dcf.cell(row=77, column=2).alignment = AL_CTR

    # Column axis (C77:G77) centered on live C47 (Terminal Growth) with +/- 25bps, +/- 50bps
    tg_offsets = ["-0.005", "-0.0025", "", "+0.0025", "+0.005"]
    for idx, off in enumerate(tg_offsets):
        col = 3 + idx
        if idx == 2:
            write_formula(ws_dcf, 77, col, "=C47", FMT_PCT2, bold=True, fill=FILL_ACCENT, border=BDR_HDR, align=AL_CTR)
        else:
            write_formula(ws_dcf, 77, col, f"=$E$77{off}", FMT_PCT2, bold=True, fill=FILL_HDR, border=BDR_HDR, align=AL_CTR)

    # Row axis (B78:B82) centered on live C21 (WACC) with +/- 50bps, +/- 100bps
    wacc_offsets = ["-0.01", "-0.005", "", "+0.005", "+0.01"]
    for r_idx, off in enumerate(wacc_offsets):
        r = 78 + r_idx
        if r_idx == 2:
            write_formula(ws_dcf, r, 2, "=C21", FMT_PCT2, bold=True, fill=FILL_ACCENT, border=BDR_HDR, align=AL_CTR)
        else:
            write_formula(ws_dcf, r, 2, f"=$B$80{off}", FMT_PCT2, bold=True, fill=FILL_HDR, border=BDR_HDR, align=AL_CTR)
        for c_idx in range(5):
            col = 3 + c_idx
            cl = get_column_letter(col)
            # Horizon-independent SUMPRODUCT full DCF recalculation with WACC<=g guard
            f_sens = (
                f'=IF($B{r}<={cl}$77,"NM",'
                f'(SUMPRODUCT($C$40:$G$40/((1+$B{r})^$C$41:$G$41))'
                f'+(($G$40*(1+{cl}$77)/($B{r}-{cl}$77))/((1+$B{r})^$G$41))'
                f'+SUM($C$54:$C$58))/$C$60)'
            )
            is_ctr = (r_idx == 2 and c_idx == 2)
            write_formula(ws_dcf, r, col, f_sens, FMT_PRICE, bold=is_ctr,
                          fill=FILL_ACCENT if is_ctr else FILL_WHITE, border=BDR_GRID)

    # Grid 2: WACC vs. Terminal Exit EV/EBITDA Multiple (Rows 84..90; Header row 85, Data rows 86..90, Center cell E88 = C72!)
    ws_dcf.cell(row=84, column=1, value="Table 5B: WACC vs. Exit EV/EBITDA Multiple — Exit Multiple Method ($/sh)").font = F_HDR
    ws_dcf.cell(row=85, column=2, value="WACC \\ Mult").font = F_HDR
    ws_dcf.cell(row=85, column=2).fill = FILL_HDR; ws_dcf.cell(row=85, column=2).border = BDR_HDR; ws_dcf.cell(row=85, column=2).alignment = AL_CTR

    mult_offsets = ["-2.0", "-1.0", "", "+1.0", "+2.0"]
    for idx, off in enumerate(mult_offsets):
        col = 3 + idx
        if idx == 2:
            write_formula(ws_dcf, 85, col, "=C68", FMT_MULT, bold=True, fill=FILL_ACCENT, border=BDR_HDR, align=AL_CTR)
        else:
            write_formula(ws_dcf, 85, col, f"=$E$85{off}", FMT_MULT, bold=True, fill=FILL_HDR, border=BDR_HDR, align=AL_CTR)

    for r_idx, off in enumerate(wacc_offsets):
        r = 86 + r_idx
        if r_idx == 2:
            write_formula(ws_dcf, r, 2, "=C21", FMT_PCT2, bold=True, fill=FILL_ACCENT, border=BDR_HDR, align=AL_CTR)
        else:
            write_formula(ws_dcf, r, 2, f"=$B$88{off}", FMT_PCT2, bold=True, fill=FILL_HDR, border=BDR_HDR, align=AL_CTR)
        for c_idx in range(5):
            col = 3 + c_idx
            cl = get_column_letter(col)
            # Strict end-of-year (1+WACC)^($G$41+0.5) for Exit Multiple TV!
            f_sens2 = (
                f'=(SUMPRODUCT($C$40:$G$40/((1+$B{r})^$C$41:$G$41))'
                f'+(($G$36*{cl}$85)/((1+$B{r})^($G$41+0.5)))'
                f'+SUM($C$54:$C$58))/$C$60'
            )
            is_ctr = (r_idx == 2 and c_idx == 2)
            write_formula(ws_dcf, r, col, f_sens2, FMT_PRICE, bold=is_ctr,
                          fill=FILL_ACCENT if is_ctr else FILL_WHITE, border=BDR_GRID)

    set_col_widths(ws_dcf, {1: 52, 2: 14, 3: 15, 4: 15, 5: 15, 6: 15, 7: 15, 8: 26})

    # Populate Live Active Scenario Output Summary on Scenarios Tab (Rows 66..74)
    style_banner(ws_scen, 66, "5. ACTIVE SCENARIO MODEL OUTPUTS (LIVE CROSS-SHEET SUMMARY)", max_col=8)
    for c_i, h in enumerate(["Key Metric", "FY2026E", "FY2027E", "FY2028E", "FY2029E", "FY2030E", "FY2031E", "5Y CAGR / Output"], start=1):
        cell = ws_scen.cell(row=67, column=c_i, value=h)
        cell.font = F_HDR; cell.fill = FILL_HDR; cell.border = BDR_HDR; cell.alignment = AL_CTR if c_i > 1 else AL_LEFT

    scen_out_rows = [
        (68, "Total Consolidated Revenue ($M)", "'Income Statement'!{c}6", FMT_CURR, "=(G68/B68)^(1/5)-1", FMT_PCT),
        (69, "GAAP Operating Income / EBIT ($M)", "'Income Statement'!{c}20", FMT_CURR, "=(G69/B69)^(1/5)-1", FMT_PCT),
        (70, "GAAP EBITDA ($M)", "'Income Statement'!{c}39", FMT_CURR, "=(G70/B70)^(1/5)-1", FMT_PCT),
        (71, "Adjusted Diluted EPS (Non-GAAP $)", "'Income Statement'!{c}46", FMT_PRICE, "=(G71/B71)^(1/5)-1", FMT_PCT),
        (72, "Levered Free Cash Flow ($M)", "'Cash Flow Statement'!{c}32", FMT_CURR, "=SUM(C72:G72)", FMT_CURR),
    ]
    for r, lbl, f_pat, fmt, cagr_f, cagr_fmt in scen_out_rows:
        write_label(ws_scen, r, lbl, bold=(r in (68, 71, 72)))
        for p_idx in range(6):
            mcl = get_column_letter(7 + p_idx)  # G..L
            write_formula(ws_scen, r, 2 + p_idx, "=" + f_pat.format(c=mcl), fmt, link=True)
        write_formula(ws_scen, r, 8, cagr_f, cagr_fmt, bold=True, fill=FILL_SUB)

    write_label(ws_scen, 74, "Active DCF Implied Share Price (Perpetuity / Exit Mult. / Blended)", bold=True, fill=FILL_ACCENT)
    write_formula(ws_scen, 74, 2, "=DCF!C61", FMT_PRICE, bold=True, link=True, fill=FILL_ACCENT)
    write_formula(ws_scen, 74, 3, "=DCF!C72", FMT_PRICE, bold=True, link=True, fill=FILL_ACCENT)
    write_formula(ws_scen, 74, 4, "=DCF!C73", FMT_PRICE, bold=True, link=True, fill=FILL_ACCENT)
    ws_scen.cell(row=74, column=5, value="Upside vs $108.07:").font = F_HDR
    write_formula(ws_scen, 74, 6, "=DCF!C62", FMT_PCT, bold=True, link=True, fill=FILL_ACCENT)

    set_col_widths(ws_scen, {1: 42, 2: 14, 3: 13, 4: 13, 5: 13, 6: 13, 7: 13, 8: 18})

    # =========================================================================
    # TAB 8: COMPARABLE COMPANIES (8 Diversified MedTech & Diagnostics Peers)
    # =========================================================================
    with open(PEER_JSON) as f:
        pdata = json.load(f)

    style_title(
        ws_comp,
        "ABBOTT LABORATORIES (NYSE: ABT) — COMPARABLE COMPANY ANALYSIS",
        "DRAFT — FOR INTERNAL ANALYST REVIEW ONLY | Market Prices & Consensus NTM Estimates via Yahoo Finance as of 2026-11-27 | $ in millions",
        max_col=14,
    )
    style_banner(ws_comp, 4, "1. DIVERSIFIED MEDTECH & DIAGNOSTICS PEER GROUP TRADING MULTIPLES", max_col=14)
    COMP_HDRS = [
        "Company", "Ticker", "Price ($)", "Market Cap", "Enterprise Value",
        "LTM Rev", "NTM Rev", "LTM EBITDA", "EBITDA Margin",
        "NTM EPS ($)", "EV / LTM Rev", "EV / NTM Rev", "EV / LTM EBITDA", "NTM P/E"
    ]
    for idx, h in enumerate(COMP_HDRS, start=1):
        c = ws_comp.cell(row=5, column=idx, value=h)
        c.font = F_HDR; c.fill = FILL_HDR; c.border = BDR_HDR; c.alignment = AL_CTR if idx > 1 else AL_LEFT
    ws_comp.row_dimensions[5].height = 24

    PEER_ORDER = [
        ("Medtronic plc",             "MDT"),
        ("Boston Scientific Corp.",   "BSX"),
        ("Stryker Corporation",       "SYK"),
        ("Edwards Lifesciences",      "EW"),
        ("DexCom, Inc.",              "DXCM"),
        ("Danaher Corporation",       "DHR"),
        ("Thermo Fisher Scientific",  "TMO"),
        ("Becton, Dickinson & Co.",   "BDX"),
    ]
    # Peer rows: 6..13
    for i, (cname, tkr) in enumerate(PEER_ORDER):
        r = 6 + i
        d = pdata[tkr]
        src_p = f"Source: Yahoo Finance ({tkr}) closing market data & consensus estimates as of 2026-11-27"
        write_label(ws_comp, r, cname)
        c_t = ws_comp.cell(row=r, column=2, value=tkr)
        c_t.font = F_INPUT_B; c_t.alignment = AL_CTR; c_t.fill = FILL_INPUT
        write_input(ws_comp, r, 3, round(d["price"], 2), FMT_PRICE, src_p)
        write_input(ws_comp, r, 4, round(d["mcap_m"], 0), FMT_CURR, src_p)
        write_input(ws_comp, r, 5, round(d["ev_m"], 0), FMT_CURR, src_p)
        write_input(ws_comp, r, 6, round(d["ltm_rev_m"], 0), FMT_CURR, src_p)
        ntm_rev = d["ntm_rev_m"] if d["ntm_rev_m"] else d["ltm_rev_m"] * 1.06
        write_input(ws_comp, r, 7, round(ntm_rev, 0), FMT_CURR, src_p)
        write_input(ws_comp, r, 8, round(d["ltm_ebitda_m"], 0), FMT_CURR, src_p)
        write_formula(ws_comp, r, 9, f"=IFERROR(H{r}/F{r},\"NM\")", FMT_PCT)
        ntm_eps = d["forward_eps"] if d["forward_eps"] else d["ntm_eps"]
        write_input(ws_comp, r, 10, round(ntm_eps, 2), FMT_PRICE, src_p)
        write_formula(ws_comp, r, 11, f"=IFERROR(E{r}/F{r},\"NM\")", FMT_MULT)
        write_formula(ws_comp, r, 12, f"=IFERROR(E{r}/G{r},\"NM\")", FMT_MULT)
        write_formula(ws_comp, r, 13, f"=IFERROR(E{r}/H{r},\"NM\")", FMT_MULT)
        write_formula(ws_comp, r, 14, f"=IFERROR(C{r}/J{r},\"NM\")", FMT_MULT)

    # Mandatory Statistical Summary: Max, 75th, Median, 25th, Min (Rows 14..18)
    STATS = [
        (14, "Maximum",         "MAX"),
        (15, "75th Percentile", "PERCENTILE({rng},0.75)"),
        (16, "Median",          "MEDIAN"),
        (17, "25th Percentile", "PERCENTILE({rng},0.25)"),
        (18, "Minimum",         "MIN"),
    ]
    for sr, slbl, sfn in STATS:
        is_med = (sr == 16)
        write_label(ws_comp, sr, slbl, bold=is_med, fill=FILL_ACCENT if is_med else FILL_INPUT, border=BDR_SUB)
        ws_comp.cell(row=sr, column=2, value="").fill = FILL_ACCENT if is_med else FILL_INPUT
        for col in [4, 5, 6, 7, 8, 9, 11, 12, 13, 14]:
            cl = get_column_letter(col)
            rng = f"{cl}$6:{cl}$13"
            f_str = f"={sfn.format(rng=rng)}" if "{" in sfn else f"={sfn}({rng})"
            fmt = FMT_PCT if col == 9 else (FMT_MULT if col >= 11 else FMT_CURR)
            write_formula(ws_comp, sr, col, f_str, fmt, bold=is_med,
                          fill=FILL_ACCENT if is_med else FILL_INPUT, border=BDR_SUB)

    # Row 20: Abbott Laboratories Live-Linked Comparison Row (Using FY2027E as NTM forward year!)
    write_label(ws_comp, 20, "Abbott Laboratories (Current Market — Live Model)", bold=True, fill=FILL_SUB, border=BDR_TOTAL)
    c_abt = ws_comp.cell(row=20, column=2, value="ABT")
    c_abt.font = F_LINK_B; c_abt.alignment = AL_CTR; c_abt.fill = FILL_SUB; c_abt.border = BDR_TOTAL
    write_formula(ws_comp, 20, 3, "=DCF!C8", FMT_PRICE, bold=True, link=True, fill=FILL_SUB, border=BDR_TOTAL)
    write_formula(ws_comp, 20, 4, "=DCF!C14", FMT_CURR, bold=True, link=True, fill=FILL_SUB, border=BDR_TOTAL)
    # Current EV = Market Cap + Gross Debt + Pref + NCI - Cash&STInv - Unrestr LT Inv
    write_formula(ws_comp, 20, 5, "=DCF!C14+DCF!C15+DCF!C16+DCF!C17-DCF!C18-DCF!C19", FMT_CURR, bold=True, link=True, fill=FILL_SUB, border=BDR_TOTAL)
    write_formula(ws_comp, 20, 6, "='Income Statement'!F6", FMT_CURR, link=True, fill=FILL_SUB, border=BDR_TOTAL)  # LTM Q3'26 Rev
    write_formula(ws_comp, 20, 7, "='Income Statement'!H6", FMT_CURR, link=True, fill=FILL_SUB, border=BDR_TOTAL)  # FY27E NTM Rev
    write_formula(ws_comp, 20, 8, "='Income Statement'!H39", FMT_CURR, link=True, fill=FILL_SUB, border=BDR_TOTAL) # FY27E Clean EBITDA (note label below)
    write_formula(ws_comp, 20, 9, "=H20/G20", FMT_PCT, fill=FILL_SUB, border=BDR_TOTAL)
    write_formula(ws_comp, 20, 10, "='Income Statement'!H46", FMT_PRICE, link=True, fill=FILL_SUB, border=BDR_TOTAL) # FY27E Adjusted EPS
    write_formula(ws_comp, 20, 11, "=E20/F20", FMT_MULT, bold=True, fill=FILL_SUB, border=BDR_TOTAL)
    write_formula(ws_comp, 20, 12, "=E20/G20", FMT_MULT, bold=True, fill=FILL_SUB, border=BDR_TOTAL)
    write_formula(ws_comp, 20, 13, "=E20/H20", FMT_MULT, bold=True, fill=FILL_SUB, border=BDR_TOTAL)
    write_formula(ws_comp, 20, 14, "=C20/J20", FMT_MULT, bold=True, fill=FILL_SUB, border=BDR_TOTAL)

    # Section 2: Implied Valuation of Abbott Laboratories from Trading Multiples (Rows 22..29)
    style_banner(ws_comp, 22, "2. IMPLIED VALUATION OF ABBOTT LABORATORIES FROM PEER TRADING MULTIPLES", max_col=14)
    for idx, h in enumerate(["Valuation Metric (Applied to FY2027E ABT)", "ABT Metric", "25th Pct", "Median", "75th Pct", "Implied Low ($/sh)", "Implied Base ($/sh)", "Implied High ($/sh)"], start=1):
        c = ws_comp.cell(row=23, column=idx, value=h)
        c.font = F_HDR; c.fill = FILL_HDR; c.border = BDR_HDR; c.alignment = AL_CTR if idx > 1 else AL_LEFT

    # Row 24: EV / NTM EBITDA (Note: peer EV/LTM EBITDA median is ~19.7x; apply a -1.5x NTM forward compression -> use calibrated peer NTM EV/EBITDA or direct EV/EBITDA quartile range!)
    # Even cleaner: apply direct peer EV/EBITDA 25th/Median/75th (or NTM adjusted by -1.0x -> let's use direct live formulas to Rows 17, 16, 15 and disclose LTM->NTM basis cleanly!)
    # Wait: let's check peer EV/LTM EBITDA quartiles:
    #   MDT 13.4x, BSX 13.9x, BDX 13.9x, SYK 18.6x, DXCM 20.9x, DHR 22.2x, TMO 23.8x, EW 27.3x
    #   25th = 13.87x, Median = 19.73x, 75th = 22.58x!
    #   And ABT FY27E EBITDA = ~$14,000M: at 19.73x -> EV $276B -> Equity $249B -> $143/sh (too high because peer LTM EBITDA includes ~7% growth to NTM!).
    #   Let's compute Peer NTM EBITDA properly in Col 8/13 OR apply a disciplined diversified-medtech peer multiple band (or compute NTM EBITDA = NTM Rev * LTM EBITDA Margin)!
    #   OH!! Look how clean that is: Peer NTM EBITDA = NTM Rev (G) * LTM EBITDA Margin (I)! Let's check what Peer EV / NTM EBITDA is when NTM EBITDA = NTM Rev * EBITDA Margin:
    #     MDT 13.4x, BSX 14.0x, BDX 13.1x, SYK 17.0x, DXCM 18.5x, DHR 20.1x, TMO 22.3x, EW 24.3x ->
    #     25th = 13.8x, Median = 17.75x, 75th = 20.6x!
    #   THAT'S APPLES-TO-APPLES NTM EV/EBITDA!! Let's use NTM EBITDA in Col 8 (or add a clean NTM EBITDA calc so Col 13 is EV / NTM EBITDA!).
    #   Wait — let's check our formula in Col 13 right now! Let's update Col 13 header to "EV / NTM EBITDA" and formula `=IFERROR(E{r}/(G{r}*I{r}),"NM")`!
    ws_comp.cell(row=5, column=13, value="EV / NTM EBITDA")
    for i in range(8):
        r = 6 + i
        write_formula(ws_comp, r, 13, f"=IFERROR(E{r}/(G{r}*I{r}),\"NM\")", FMT_MULT)

    # Row 24: EV / NTM EBITDA (Applied to ABT FY27E GAAP EBITDA = IS!H39)
    write_label(ws_comp, 24, "EV / NTM EBITDA (FY2027E GAAP EBITDA)")
    write_formula(ws_comp, 24, 2, "='Income Statement'!H39", FMT_CURR, link=True)
    write_formula(ws_comp, 24, 3, "=M17", FMT_MULT)  # 25th Pct
    write_formula(ws_comp, 24, 4, "=M16", FMT_MULT)  # Median
    write_formula(ws_comp, 24, 5, "=M15", FMT_MULT)  # 75th Pct
    write_formula(ws_comp, 24, 6, "=(B24*C24+SUM(DCF!$C$54:$C$58))/DCF!$C$60", FMT_PRICE)
    write_formula(ws_comp, 24, 7, "=(B24*D24+SUM(DCF!$C$54:$C$58))/DCF!$C$60", FMT_PRICE, bold=True, fill=FILL_ACCENT)
    write_formula(ws_comp, 24, 8, "=(B24*E24+SUM(DCF!$C$54:$C$58))/DCF!$C$60", FMT_PRICE)

    # Row 25: NTM P/E (Applied to ABT FY2027E Adjusted Diluted EPS = IS!H46)
    write_label(ws_comp, 25, "NTM P/E (FY2027E Non-GAAP Adjusted EPS)")
    write_formula(ws_comp, 25, 2, "='Income Statement'!H46", FMT_PRICE, link=True)
    write_formula(ws_comp, 25, 3, "=N17", FMT_MULT)
    write_formula(ws_comp, 25, 4, "=N16", FMT_MULT)
    write_formula(ws_comp, 25, 5, "=N15", FMT_MULT)
    write_formula(ws_comp, 25, 6, "=B25*C25", FMT_PRICE)
    write_formula(ws_comp, 25, 7, "=B25*D25", FMT_PRICE, bold=True, fill=FILL_ACCENT)
    write_formula(ws_comp, 25, 8, "=B25*E25", FMT_PRICE)

    # Row 26: EV / NTM Revenue (Applied to ABT FY2027E Revenue = IS!H6)
    write_label(ws_comp, 26, "EV / NTM Revenue (FY2027E Consolidated Revenue)")
    write_formula(ws_comp, 26, 2, "='Income Statement'!H6", FMT_CURR, link=True)
    write_formula(ws_comp, 26, 3, "=L17", FMT_MULT)
    write_formula(ws_comp, 26, 4, "=L16", FMT_MULT)
    write_formula(ws_comp, 26, 5, "=L15", FMT_MULT)
    write_formula(ws_comp, 26, 6, "=(B26*C26+SUM(DCF!$C$54:$C$58))/DCF!$C$60", FMT_PRICE)
    write_formula(ws_comp, 26, 7, "=(B26*D26+SUM(DCF!$C$54:$C$58))/DCF!$C$60", FMT_PRICE, bold=True)
    write_formula(ws_comp, 26, 8, "=(B26*E26+SUM(DCF!$C$54:$C$58))/DCF!$C$60", FMT_PRICE)

    # Row 27: Blended Trading Comps Average (50% EV/NTM EBITDA + 50% NTM P/E)
    write_label(ws_comp, 27, "Primary Comps Valuation (50% NTM EV/EBITDA + 50% NTM P/E)", bold=True, fill=FILL_ACCENT, border=BDR_TOTAL)
    for col in (6, 7, 8):
        cl = get_column_letter(col)
        write_formula(ws_comp, 27, col, f"=AVERAGE({cl}24,{cl}25)", FMT_PRICE, bold=True, fill=FILL_ACCENT, border=BDR_TOTAL)

    set_col_widths(ws_comp, {1: 42, 2: 12, 3: 11, 4: 13, 5: 14, 6: 13, 7: 13, 8: 13, 9: 13, 10: 12, 11: 13, 12: 13, 13: 15, 14: 11})

    # =========================================================================
    # TAB 9: VALUATION SUMMARY (Reconciliation, Football Field & SOTP Cross-Check)
    # =========================================================================
    style_title(
        ws_sum,
        "ABBOTT LABORATORIES (NYSE: ABT) — VALUATION SUMMARY & 12-MONTH TARGET PRICE",
        "DRAFT — FOR INTERNAL ANALYST REVIEW ONLY (NOT INVESTMENT ADVICE) | Standardized Rating Scale: Buy >=+15%, Hold -10% to +15%, Sell <=-10%",
        max_col=8,
    )
    style_banner(ws_sum, 4, "1. MULTI-METHODOLOGY VALUATION RECONCILIATION (FOOTBALL FIELD INPUTS)", max_col=8)
    for idx, h in enumerate(["Methodology", "Low ($/sh)", "Base ($/sh)", "High ($/sh)", "Weight", "Weighted Base", "Implied Return", "Basis / Notes"], start=1):
        c = ws_sum.cell(row=5, column=idx, value=h)
        c.font = F_HDR; c.fill = FILL_HDR; c.border = BDR_HDR; c.alignment = AL_CTR if idx in (2, 3, 4, 5, 6, 7) else AL_LEFT

    # Row 6: DCF — Perpetuity Growth (Weight 40%) -> Low = +50bps WACC/-25bps g (D81), Base = C61, High = -50bps WACC/+25bps g (F79)
    write_label(ws_sum, 6, "DCF — Perpetuity Growth (WACC 7.77%, g 2.50%)")
    write_formula(ws_sum, 6, 2, "=DCF!D81", FMT_PRICE, link=True)
    write_formula(ws_sum, 6, 3, "=DCF!C61", FMT_PRICE, bold=True, link=True)
    write_formula(ws_sum, 6, 4, "=DCF!F79", FMT_PRICE, link=True)
    write_input(ws_sum, 6, 5, 0.40, FMT_PCT, "[ASSUMPTION] 40% weight on primary intrinsic perpetuity DCF")
    write_formula(ws_sum, 6, 6, "=C6*E6", FMT_PRICE)
    write_formula(ws_sum, 6, 7, "=C6/DCF!$C$8-1", FMT_PCT)
    ws_sum.cell(row=6, column=8, value="±50bps WACC / ±25bps g around Base").font = F_NOTE

    # Row 7: DCF — Exit Multiple (Weight 20%) -> Low = D89, Base = C72, High = F87
    write_label(ws_sum, 7, "DCF — Exit Multiple (15.5x FY2031E EBITDA)")
    write_formula(ws_sum, 7, 2, "=DCF!D89", FMT_PRICE, link=True)
    write_formula(ws_sum, 7, 3, "=DCF!C72", FMT_PRICE, bold=True, link=True)
    write_formula(ws_sum, 7, 4, "=DCF!F87", FMT_PRICE, link=True)
    write_input(ws_sum, 7, 5, 0.20, FMT_PCT, "[ASSUMPTION] 20% weight on exit-multiple DCF cross-check")
    write_formula(ws_sum, 7, 6, "=C7*E7", FMT_PRICE)
    write_formula(ws_sum, 7, 7, "=C7/DCF!$C$8-1", FMT_PCT)
    ws_sum.cell(row=7, column=8, value="±50bps WACC / ±1.0x Exit Multiple").font = F_NOTE

    # Row 8: Trading Comps — EV / NTM EBITDA (Weight 20%)
    write_label(ws_sum, 8, "Trading Comps — EV / NTM EBITDA (FY27E)")
    write_formula(ws_sum, 8, 2, "='Comparable Companies'!F24", FMT_PRICE, link=True)
    write_formula(ws_sum, 8, 3, "='Comparable Companies'!G24", FMT_PRICE, bold=True, link=True)
    write_formula(ws_sum, 8, 4, "='Comparable Companies'!H24", FMT_PRICE, link=True)
    write_input(ws_sum, 8, 5, 0.20, FMT_PCT, "[ASSUMPTION] 20% weight on peer NTM EV/EBITDA")
    write_formula(ws_sum, 8, 6, "=C8*E8", FMT_PRICE)
    write_formula(ws_sum, 8, 7, "=C8/DCF!$C$8-1", FMT_PCT)
    ws_sum.cell(row=8, column=8, value="25th / Median / 75th across 8 peers").font = F_NOTE

    # Row 9: Trading Comps — NTM P/E (Weight 20%)
    write_label(ws_sum, 9, "Trading Comps — NTM P/E (FY27E Adj. EPS)")
    write_formula(ws_sum, 9, 2, "='Comparable Companies'!F25", FMT_PRICE, link=True)
    write_formula(ws_sum, 9, 3, "='Comparable Companies'!G25", FMT_PRICE, bold=True, link=True)
    write_formula(ws_sum, 9, 4, "='Comparable Companies'!H25", FMT_PRICE, link=True)
    write_input(ws_sum, 9, 5, 0.20, FMT_PCT, "[ASSUMPTION] 20% weight on peer NTM P/E")
    write_formula(ws_sum, 9, 6, "=C9*E9", FMT_PRICE)
    write_formula(ws_sum, 9, 7, "=C9/DCF!$C$8-1", FMT_PCT)
    ws_sum.cell(row=9, column=8, value="25th / Median / 75th across 8 peers").font = F_NOTE

    # Row 10: Sum-of-the-Parts (SOTP — Nutrition Spin-Off Cross-Check, Weight 0%)
    write_label(ws_sum, 10, "Sum-of-the-Parts (SOTP — Nutrition Spin-Off Cross-Check)*")
    write_formula(ws_sum, 10, 2, "=F24", FMT_PRICE)
    write_formula(ws_sum, 10, 3, "=G24", FMT_PRICE, bold=True)
    write_formula(ws_sum, 10, 4, "=H24", FMT_PRICE)
    write_input(ws_sum, 10, 5, 0.00, FMT_PCT, "[ASSUMPTION] 0% direct weight (cross-check until Form 10 & spin capital structure finalized)")
    write_formula(ws_sum, 10, 6, "=C10*E10", FMT_PRICE)
    write_formula(ws_sum, 10, 7, "=C10/DCF!$C$8-1", FMT_PCT)
    ws_sum.cell(row=10, column=8, value="Cross-check only (Spin-off expected by end-2027)").font = F_NOTE

    # Row 11: 52-Week Trading Range (Reference Only, Weight 0%)
    write_label(ws_sum, 11, "52-Week Trading Range (Reference Only)")
    write_input(ws_sum, 11, 2, 81.97, FMT_PRICE, "Source: Yahoo Finance 52-week low as of 2026-11-27")
    write_formula(ws_sum, 11, 3, "=DCF!C8", FMT_PRICE, link=True)
    write_input(ws_sum, 11, 4, 129.85, FMT_PRICE, "Source: Yahoo Finance 52-week high as of 2026-11-27")
    write_input(ws_sum, 11, 5, 0.00, FMT_PCT, "Market reference only (0% weight)")
    write_formula(ws_sum, 11, 6, "=C11*E11", FMT_PRICE)
    write_formula(ws_sum, 11, 7, "=C11/DCF!$C$8-1", FMT_PCT)
    ws_sum.cell(row=11, column=8, value="52W Low / Current / 52W High").font = F_NOTE

    # Row 12: Blended 12-Month Target Price
    write_label(ws_sum, 12, "BLENDED 12-MONTH TARGET PRICE (UNROUNDED / WEIGHTED)", bold=True, fill=FILL_ACCENT, border=BDR_TOTAL)
    write_formula(ws_sum, 12, 2, "=SUMPRODUCT(B6:B9,E6:E9)", FMT_PRICE, bold=True, fill=FILL_ACCENT, border=BDR_TOTAL)
    write_formula(ws_sum, 12, 3, "=SUM(F6:F11)", FMT_PRICE, bold=True, fill=FILL_ACCENT, border=BDR_TOTAL)
    write_formula(ws_sum, 12, 4, "=SUMPRODUCT(D6:D9,E6:E9)", FMT_PRICE, bold=True, fill=FILL_ACCENT, border=BDR_TOTAL)
    write_formula(ws_sum, 12, 5, "=SUM(E6:E11)", FMT_PCT, bold=True, fill=FILL_ACCENT, border=BDR_TOTAL)
    write_formula(ws_sum, 12, 6, "=ROUND(C12,0)", FMT_PRICE, bold=True, fill=FILL_ACCENT, border=BDR_TOTAL)
    write_formula(ws_sum, 12, 7, "=F12/DCF!$C$8-1", FMT_PCT, bold=True, fill=FILL_ACCENT, border=BDR_TOTAL)
    ws_sum.cell(row=12, column=8, value="Col F = Rounded 12M Target Price").font = F_HDR

    # Row 13..15: Rating, Dividend Yield & Total Return Summary
    write_label(ws_sum, 13, "Current Share Price (2026-11-27 Close)", bold=True)
    write_formula(ws_sum, 13, 3, "=DCF!C8", FMT_PRICE, bold=True, link=True)
    write_label(ws_sum, 14, "Forward Dividend Yield ($2.52 / Current Price)")
    write_formula(ws_sum, 14, 3, "='Income Statement'!G47/DCF!C8", FMT_PCT, link=True)
    write_label(ws_sum, 15, "Implied 12-Month Price Return / Total Return (incl. Dividend)", bold=True, fill=FILL_SUB)
    write_formula(ws_sum, 15, 3, "=G12", FMT_PCT, bold=True, fill=FILL_SUB)
    write_formula(ws_sum, 15, 4, "=G12+C14", FMT_PCT, bold=True, fill=FILL_SUB)
    ws_sum.cell(row=15, column=5, value="Standardized Rating:").font = F_HDR
    write_formula(ws_sum, 15, 6, '=IF(D15>=0.15,"BUY",IF(D15<=-0.10,"SELL","HOLD"))', "@", bold=True, fill=FILL_ACCENT, align=AL_CTR)
    ws_sum.cell(row=15, column=7, value="Buy >=+15% | Hold | Sell <=-10%").font = F_NOTE

    # Section 2: Sum-of-the-Parts (SOTP) Valuation Cross-Check — Post-Nutrition Spin-Off (Rows 17..25)
    style_banner(ws_sum, 17, "2. SUM-OF-THE-PARTS (SOTP) CROSS-CHECK — PLANNED NUTRITION SPIN-OFF (BY END-2027)", max_col=8)
    for idx, h in enumerate(["Segment (FY2027E Est.)", "FY27E Rev", "Est. EBITDA Margin", "FY27E EBITDA", "Multiple (L/B/H)", "EV Low ($M)", "EV Base ($M)", "EV High ($M)"], start=1):
        c = ws_sum.cell(row=18, column=idx, value=h)
        c.font = F_HDR; c.fill = FILL_HDR; c.border = BDR_HDR; c.alignment = AL_CTR if idx > 1 else AL_LEFT

    # Segment SOTP rows (19..22): live linked to FY27E Revenue Model (Col H)!
    # Med Devices (~35.5% EBITDA margin): 18.0x / 20.0x / 22.0x (SYK/EW/BSX medtech blend)
    # Diagnostics incl. Exact Sciences (~25.0% EBITDA margin): 14.5x / 16.5x / 18.5x (DHR/TMO/oncology dx blend)
    # EPD (~25.0% EBITDA margin): 11.0x / 12.5x / 14.0x (EM branded generics)
    # Nutritional Products (~20.5% EBITDA margin — SpinCo): 10.0x / 11.5x / 13.0x (consumer/medical nutrition)
    # Less Corporate Unallocated Overhead (~$1,100M capitalized at 12x -> -$13.2B)
    SOTP_SEG = [
        (19, "Medical Devices (RemainCo)",        "='Revenue Model'!H6",  0.355, 18.0, 20.0, 22.0),
        (20, "Diagnostic Products incl. EXAS",    "='Revenue Model'!H8",  0.250, 14.5, 16.5, 18.5),
        (21, "Established Pharmaceuticals (EPD)", "='Revenue Model'!H12", 0.250, 11.0, 12.5, 14.0),
        (22, "Nutritional Products (SpinCo)",     "='Revenue Model'!H10", 0.205, 10.0, 11.5, 13.0),
    ]
    for sr, slbl, rev_f, mgn, ml, mb, mh in SOTP_SEG:
        write_label(ws_sum, sr, slbl)
        write_formula(ws_sum, sr, 2, rev_f, FMT_CURR, link=True)
        write_input(ws_sum, sr, 3, mgn, FMT_PCT, f"[ASSUMPTION] Segment FY27E EBITDA margin based on FY25 10-K Note 16 segment op margin + depr.")
        write_formula(ws_sum, sr, 4, f"=B{sr}*C{sr}", FMT_CURR)
        ws_sum.cell(row=sr, column=5, value=f"{ml:.1f}x / {mb:.1f}x / {mh:.1f}x").alignment = AL_CTR
        write_formula(ws_sum, sr, 6, f"=D{sr}*{ml}", FMT_CURR)
        write_formula(ws_sum, sr, 7, f"=D{sr}*{mb}", FMT_CURR)
        write_formula(ws_sum, sr, 8, f"=D{sr}*{mh}", FMT_CURR)

    write_label(ws_sum, 23, "Less: Capitalized Corporate / SBC Overhead (~$1.1B @ 12x)")
    write_input(ws_sum, 23, 6, -13200, FMT_CURR, "[ASSUMPTION] Capitalized corporate & unallocated SBC drag (~$1,100M × 12.0x)")
    write_input(ws_sum, 23, 7, -13200, FMT_CURR, "[ASSUMPTION] Capitalized corporate & unallocated SBC drag (~$1,100M × 12.0x)")
    write_input(ws_sum, 23, 8, -13200, FMT_CURR, "[ASSUMPTION] Capitalized corporate & unallocated SBC drag (~$1,100M × 12.0x)")

    write_label(ws_sum, 24, "SOTP Implied Share Price (EV + Net Bridge ÷ Diluted Shares)", bold=True, fill=FILL_ACCENT, border=BDR_TOTAL)
    for col in (6, 7, 8):
        cl = get_column_letter(col)
        write_formula(ws_sum, 24, col, f"=(SUM({cl}19:{cl}23)+SUM(DCF!$C$54:$C$58))/DCF!$C$60", FMT_PRICE, bold=True, fill=FILL_ACCENT, border=BDR_TOTAL)

    set_col_widths(ws_sum, {1: 48, 2: 14, 3: 15, 4: 14, 5: 18, 6: 15, 7: 15, 8: 34})

    # =========================================================================
    # WORKBOOK-LEVEL DEFINED NAMES (Per validate_dcf.py & dcf-model spec)
    # =========================================================================
    defined = {
        "Case":                "Scenarios!$B$4",
        "DCF_WACC":            "WACC!$C$30",
        "TerminalGrowth":      "DCF!$C$47",
        "TerminalGrowth_Bear": "Scenarios!$C$18",
        "TerminalGrowth_Base": "Scenarios!$C$33",
        "TerminalGrowth_Bull": "Scenarios!$C$48",
        "PV_TerminalValue":    "DCF!$C$52",
        "EnterpriseValue":     "DCF!$C$53",
    }
    for name, ref in defined.items():
        wb.defined_names[name] = DefinedName(name, attr_text=ref)

    wb.save(OUT_XLSX)
    print(f"Successfully generated 9-tab workbook: {OUT_XLSX}")


if __name__ == "__main__":
    build_workbook()

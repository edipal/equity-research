#!/usr/bin/env python3
"""
Meta Platforms, Inc. (NASDAQ: META) — Integrated 9-Tab Financial & Valuation Model
Builds: research/companies/META/models/META_Financial_Model_2026-11-28.xlsx

Tabs (Tasks 2 + 3):
  1. Revenue Model
  2. Income Statement
  3. Cash Flow Statement
  4. Balance Sheet
  5. Scenarios
  6. WACC
  7. DCF
  8. Comparable Companies
  9. Valuation Summary

All historical figures verified from SEC EDGAR primary filings:
  - FY2024 Form 10-K (filed 2025-01-30)
  - FY2025 Form 10-K (filed 2026-01-29)
  - Q3 2026 Form 10-Q (filed 2026-10-22)
  - Forms 8-K (2026-10-21, 2026-10-29, 2026-11-05, 2026-11-12, 2026-11-23)
Market data: Yahoo Finance snapshot as of 2026-11-27 (META $628.96; ^TNX 4.936%).
"""

from pathlib import Path
import openpyxl
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
from openpyxl.utils import get_column_letter
from openpyxl.comments import Comment
from openpyxl.workbook.defined_name import DefinedName
from openpyxl.worksheet.datavalidation import DataValidation

OUT_PATH = Path("research/companies/META/models/META_Financial_Model_2026-11-28.xlsx")
OUT_PATH.parent.mkdir(parents=True, exist_ok=True)

# ---------------------------------------------------------------------------
# Institutional Style Palette (per .agents/rules/financial-modeling.md)
# ---------------------------------------------------------------------------
FONT_FAMILY = "Calibri"
F_NAVY_HDR = PatternFill("solid", fgColor="1F4E79")
F_SUB_HDR  = PatternFill("solid", fgColor="D9E1F2")
F_INPUT    = PatternFill("solid", fgColor="F2F2F2")
F_TOTAL    = PatternFill("solid", fgColor="BDD7EE")
F_WHITE    = PatternFill("solid", fgColor="FFFFFF")
F_WARN     = PatternFill("solid", fgColor="FFF2CC")

FONT_TITLE = Font(name=FONT_FAMILY, size=13, bold=True, color="FFFFFF")
FONT_SEC   = Font(name=FONT_FAMILY, size=10, bold=True, color="FFFFFF")
FONT_HDR   = Font(name=FONT_FAMILY, size=10, bold=True, color="000000")
FONT_BLUE  = Font(name=FONT_FAMILY, size=10, bold=False, color="0000FF")
FONT_BLUE_B= Font(name=FONT_FAMILY, size=10, bold=True, color="0000FF")
FONT_BLK   = Font(name=FONT_FAMILY, size=10, bold=False, color="000000")
FONT_BLK_B = Font(name=FONT_FAMILY, size=10, bold=True, color="000000")
FONT_BLK_I = Font(name=FONT_FAMILY, size=9, italic=True, color="333333")
FONT_GRN   = Font(name=FONT_FAMILY, size=10, bold=False, color="008000")
FONT_GRN_B = Font(name=FONT_FAMILY, size=10, bold=True, color="008000")

THIN = Side(style="thin", color="BFBFBF")
MED_NAVY = Side(style="medium", color="1F4E79")
DOUBLE = Side(style="double", color="000000")
TOP_THIN = Side(style="thin", color="000000")

B_GRID  = Border(left=THIN, right=THIN, top=THIN, bottom=THIN)
B_TOTAL = Border(top=TOP_THIN, bottom=DOUBLE, left=THIN, right=THIN)
B_SUB   = Border(top=TOP_THIN, bottom=TOP_THIN, left=THIN, right=THIN)
B_HDR   = Border(top=MED_NAVY, bottom=MED_NAVY, left=THIN, right=THIN)

AL_L = Alignment(horizontal="left", vertical="center")
AL_R = Alignment(horizontal="right", vertical="center")
AL_C = Alignment(horizontal="center", vertical="center", wrap_text=True)
AL_LW = Alignment(horizontal="left", vertical="center", wrap_text=True)

FMT_CURR  = "$#,##0;($#,##0);\"-\""
FMT_CURR2 = "$#,##0.00;($#,##0.00);\"-\""
FMT_INT   = "#,##0;(#,##0);\"-\""
FMT_DEC1  = "#,##0.0;(#,##0.0);\"-\""
FMT_DEC2  = "#,##0.00;(#,##0.00);\"-\""
FMT_PCT   = "0.0%"
FMT_PCT2  = "0.00%"
FMT_MULT  = "0.0\"x\""

# Column map for 10 annual columns: B..K (FY2022A..FY2031E)
YEARS = ["FY2022A", "FY2023A", "FY2024A", "FY2025A", "FY2026E",
         "FY2027E", "FY2028E", "FY2029E", "FY2030E", "FY2031E"]
# Col indices: FY2022A=2(B), FY2023A=3(C), FY2024A=4(D), FY2025A=5(E),
#              FY2026E=6(F), FY2027E=7(G), FY2028E=8(H), FY2029E=9(I),
#              FY2030E=10(J), FY2031E=11(K)
C = {yr: i + 2 for i, yr in enumerate(YEARS)}
CL = {yr: get_column_letter(i + 2) for i, yr in enumerate(YEARS)}


def add_banner(ws, max_col, title, subtitle):
    ws.merge_cells(start_row=1, start_column=1, end_row=1, end_column=max_col)
    c1 = ws.cell(1, 1, title)
    c1.font = FONT_TITLE
    c1.fill = F_NAVY_HDR
    c1.alignment = AL_L
    ws.row_dimensions[1].height = 26

    ws.merge_cells(start_row=2, start_column=1, end_row=2, end_column=max_col)
    c2 = ws.cell(2, 1, subtitle)
    c2.font = Font(name=FONT_FAMILY, size=9, italic=True, color="1F4E79")
    c2.fill = F_SUB_HDR
    c2.alignment = AL_L
    ws.row_dimensions[2].height = 18


def add_section_hdr(ws, row, max_col, text):
    ws.merge_cells(start_row=row, start_column=1, end_row=row, end_column=max_col)
    cell = ws.cell(row, 1, text)
    cell.font = FONT_SEC
    cell.fill = F_NAVY_HDR
    cell.alignment = AL_L
    ws.row_dimensions[row].height = 20


def add_col_headers(ws, row, labels, start_col=1):
    for i, lbl in enumerate(labels):
        cell = ws.cell(row, start_col + i, lbl)
        cell.font = FONT_HDR
        cell.fill = F_SUB_HDR
        cell.alignment = AL_L if i == 0 else AL_C
        cell.border = B_HDR
    ws.row_dimensions[row].height = 22


def set_cell(ws, r, c, val, fmt=None, font=FONT_BLK, fill=None, border=B_GRID, align=AL_R, comment=None):
    cell = ws.cell(r, c, val)
    cell.font = font
    if fill:
        cell.fill = fill
    if border:
        cell.border = border
    cell.alignment = align
    if fmt:
        cell.number_format = fmt
    if comment:
        cell.comment = Comment(comment, "Equity Research")
    return cell


def add_defined_name(wb, name, sheet_title, cell_ref):
    quoted = f"'{sheet_title}'" if " " in sheet_title else sheet_title
    dn = DefinedName(name, attr_text=f"{quoted}!{cell_ref}")
    wb.defined_names.add(dn)


def build_workbook():
    wb = openpyxl.Workbook()
    # Remove default sheet
    wb.remove(wb.active)

    ws_rev  = wb.create_sheet("Revenue Model")
    ws_is   = wb.create_sheet("Income Statement")
    ws_cf   = wb.create_sheet("Cash Flow Statement")
    ws_bs   = wb.create_sheet("Balance Sheet")
    ws_scen = wb.create_sheet("Scenarios")
    ws_wacc = wb.create_sheet("WACC")
    ws_dcf  = wb.create_sheet("DCF")
    ws_comp = wb.create_sheet("Comparable Companies")
    ws_val  = wb.create_sheet("Valuation Summary")

    for ws in wb.worksheets:
        ws.views.sheetView[0].showGridLines = True

    # =========================================================================
    # TAB 5: SCENARIOS (Build coordinate layout first so Tabs 1-4 & 7 reference it)
    # =========================================================================
    add_banner(
        ws_scen, 8,
        "META PLATFORMS, INC. (NASDAQ: META) — SCENARIO CONTROL & DRIVER SUMMARY",
        "DRAFT — FOR INTERNAL ANALYST REVIEW ONLY | Single Workbook-Wide Case Selector (1=Bear, 2=Base, 3=Bull) | $ in millions except per-share & %"
    )

    add_section_hdr(ws_scen, 4, 8, "1. ACTIVE SCENARIO SELECTOR (WORKBOOK-WIDE CONTROL)")
    set_cell(ws_scen, 5, 1, "Active Case Selector (1=Bear, 2=Base, 3=Bull)", font=FONT_BLK_B, fill=F_TOTAL, align=AL_L)
    set_cell(ws_scen, 5, 2, 2, fmt=FMT_INT, font=FONT_BLUE_B, fill=F_TOTAL, align=AL_C,
             comment="Workbook-wide Case selector (1=Bear, 2=Base, 3=Bull). Drives Revenue Model, Income Statement, Cash Flow, Balance Sheet, and DCF.")
    set_cell(ws_scen, 5, 3, '=CHOOSE(INT(B5),"Bear Case","Base Case","Bull Case")', font=FONT_BLK_B, fill=F_TOTAL, align=AL_C)
    ws_scen.merge_cells("D5:H5")
    set_cell(ws_scen, 5, 4, "Change cell B5 (named range: Case) to 1, 2, or 3 to dynamically switch all 3-statement projections and DCF valuation.",
             font=FONT_BLK_I, fill=F_INPUT, align=AL_L)

    dv_case = DataValidation(type="whole", operator="between", formula1="1", formula2="3", allow_blank=False)
    dv_case.error = "Enter 1 (Bear), 2 (Base), or 3 (Bull)."
    dv_case.errorTitle = "Invalid Scenario"
    ws_scen.add_data_validation(dv_case)
    dv_case.add("B5")
    add_defined_name(wb, "Case", "Scenarios", "$B$5")

    # Scenario Operating Driver Tables (FY2027E - FY2031E)
    # Columns: A=Metric, B=FY2027E, C=FY2028E, D=FY2029E, E=FY2030E, F=FY2031E, G=5Y Avg / Term, H=Rationale
    add_section_hdr(ws_scen, 7, 8, "2. SCENARIO OPERATING ASSUMPTIONS (FY2027E–FY2031E) [ASSUMPTION]")
    add_col_headers(ws_scen, 8, ["Driver / Scenario Block", "FY2027E", "FY2028E", "FY2029E", "FY2030E", "FY2031E", "5Y Avg", "Key Thesis Driver"])

    # Structured blocks:
    # Rows 9-11: FoA Advertising Revenue Growth % (Bear=9, Base=10, Bull=11)
    # Rows 12-14: FoA Other Revenue Growth % (Bear=12, Base=13, Bull=14)
    # Rows 15-17: Reality Labs Revenue Growth % (Bear=15, Base=16, Bull=17)
    # Rows 18-20: COGS % of Revenue (Bear=18, Base=19, Bull=20)
    # Rows 21-23: R&D % of Revenue (Bear=21, Base=22, Bull=23)
    # Rows 24-26: S&M % of Revenue (Bear=24, Base=25, Bull=26)
    # Rows 27-29: G&A % of Revenue (Bear=27, Base=28, Bull=29)
    # Rows 30-32: CapEx (PP&E) % of Revenue (Bear=30, Base=31, Bull=32)
    scen_drivers = [
        # (row, label, [27E, 28E, 29E, 30E, 31E], note)
        (9,  "FoA Advertising Growth — Bear", [0.110, 0.085, 0.070, 0.060, 0.050], "[ASSUMPTION] Macro ad slowdown, China tariff hit, EU DMA friction"),
        (10, "FoA Advertising Growth — Base", [0.180, 0.145, 0.120, 0.100, 0.085], "[ASSUMPTION] Advantage+ ROAS pricing + Threads/WhatsApp ad scaling"),
        (11, "FoA Advertising Growth — Bull", [0.220, 0.185, 0.155, 0.130, 0.110], "[ASSUMPTION] Muse agentic commerce & sustained +12–15% ad pricing"),

        (12, "FoA Other Revenue Growth — Bear", [0.250, 0.200, 0.150, 0.120, 0.100], "[ASSUMPTION] Slower WhatsApp Business API & Meta Verified adoption"),
        (13, "FoA Other Revenue Growth — Base", [0.450, 0.350, 0.280, 0.220, 0.180], "[ASSUMPTION] WhatsApp paid messaging & Business AI agent ramp"),
        (14, "FoA Other Revenue Growth — Bull", [0.600, 0.480, 0.380, 0.300, 0.240], "[ASSUMPTION] Breakout enterprise Business AI + Muse subscriptions"),

        (15, "Reality Labs Growth — Bear", [0.050, 0.050, 0.050, 0.050, 0.050], "[ASSUMPTION] Niche VR/wearables demand; slow AR commercialization"),
        (16, "Reality Labs Growth — Base", [0.250, 0.300, 0.250, 0.200, 0.150], "[ASSUMPTION] Ray-Ban/Oakley Meta AI glasses scaling"),
        (17, "Reality Labs Growth — Bull", [0.450, 0.500, 0.400, 0.350, 0.250], "[ASSUMPTION] Mass-market AI glasses + Orion AR inflection"),

        (18, "Cost of Revenue (% Rev) — Bear", [0.260, 0.300, 0.315, 0.310, 0.300], "[ASSUMPTION] Fixed AI D&A & cloud lease drag on slower revenue"),
        (19, "Cost of Revenue (% Rev) — Base", [0.235, 0.260, 0.268, 0.260, 0.250], "[ASSUMPTION] 5.5y server D&A wave peaks FY29E then leverages"),
        (20, "Cost of Revenue (% Rev) — Bull", [0.220, 0.240, 0.242, 0.232, 0.222], "[ASSUMPTION] Stronger top-line leverage over AI compute clusters"),

        (21, "R&D Expense (% Rev) — Bear", [0.335, 0.330, 0.320, 0.310, 0.300], "[ASSUMPTION] Elevated Superintelligence Labs & RL burn"),
        (22, "R&D Expense (% Rev) — Base", [0.305, 0.290, 0.275, 0.260, 0.248], "[ASSUMPTION] Disciplined headcount; AI/RL R&D leverages post-FY27E"),
        (23, "R&D Expense (% Rev) — Bull", [0.290, 0.270, 0.255, 0.240, 0.228], "[ASSUMPTION] Rapid operating leverage + RL losses narrow faster"),

        (24, "Marketing & Sales (% Rev) — Bear", [0.056, 0.055, 0.054, 0.053, 0.052], "[ASSUMPTION] Higher hardware/brand marketing to defend share"),
        (25, "Marketing & Sales (% Rev) — Base", [0.050, 0.048, 0.046, 0.045, 0.044], "[ASSUMPTION] Automated self-serve Advantage+ GTM efficiency"),
        (26, "Marketing & Sales (% Rev) — Bull", [0.048, 0.045, 0.043, 0.041, 0.040], "[ASSUMPTION] Peak self-serve advertising leverage"),

        (27, "G&A Expense (% Rev) — Bear", [0.080, 0.075, 0.072, 0.070, 0.068], "[ASSUMPTION] Persistent regulatory/litigation & youth-safety compliance"),
        (28, "G&A Expense (% Rev) — Base", [0.068, 0.062, 0.059, 0.057, 0.055], "[ASSUMPTION] Normalizes post-$9.89B Q3 2026 AG settlement charge"),
        (29, "G&A Expense (% Rev) — Bull", [0.062, 0.056, 0.053, 0.051, 0.049], "[ASSUMPTION] Clean regulatory resolution & G&A scale"),

        (30, "CapEx — PP&E (% Rev) — Bear", [0.540, 0.440, 0.350, 0.290, 0.250], "[ASSUMPTION] Committed $454.5B AI buildout weighs on lower revenue"),
        (31, "CapEx — PP&E (% Rev) — Base", [0.475, 0.370, 0.290, 0.235, 0.198], "[ASSUMPTION] Peak ~$144B FY27E tapering to ~20% steady-state FY31E"),
        (32, "CapEx — PP&E (% Rev) — Bull", [0.450, 0.355, 0.275, 0.220, 0.185], "[ASSUMPTION] Higher AI ROIC & revenue base absorb ~$145B–$110B CapEx"),
    ]
    for r, lbl, vals, note in scen_drivers:
        is_base = "Base" in lbl
        set_cell(ws_scen, r, 1, lbl, font=FONT_BLK_B if is_base else FONT_BLK, fill=F_INPUT if is_base else F_WHITE, align=AL_L)
        for j, v in enumerate(vals):
            set_cell(ws_scen, r, 2 + j, v, fmt=FMT_PCT, font=FONT_BLUE, fill=F_INPUT if is_base else F_WHITE, comment=note)
        set_cell(ws_scen, r, 7, f"=AVERAGE(B{r}:F{r})", fmt=FMT_PCT, font=FONT_BLK_B if is_base else FONT_BLK, fill=F_INPUT if is_base else F_WHITE)
        set_cell(ws_scen, r, 8, note, font=FONT_BLK_I, fill=F_WHITE, align=AL_L)

    # Active Driver Selection Table (Rows 34-43) using CHOOSE(INT(Case), Bear, Base, Bull)
    add_section_hdr(ws_scen, 34, 8, "3. ACTIVE SELECTED DRIVERS (DRIVEN BY CASE SELECTOR)")
    add_col_headers(ws_scen, 35, ["Active Selected Driver", "FY2027E", "FY2028E", "FY2029E", "FY2030E", "FY2031E", "5Y Avg", "Active Scenario"])
    active_map = [
        (36, "Active FoA Advertising Growth %", 9, 10, 11),
        (37, "Active FoA Other Revenue Growth %", 12, 13, 14),
        (38, "Active Reality Labs Growth %", 15, 16, 17),
        (39, "Active Cost of Revenue (% Rev)", 18, 19, 20),
        (40, "Active R&D Expense (% Rev)", 21, 22, 23),
        (41, "Active Marketing & Sales (% Rev)", 24, 25, 26),
        (42, "Active G&A Expense (% Rev)", 27, 28, 29),
        (43, "Active CapEx — PP&E (% Rev)", 30, 31, 32),
    ]
    for r, lbl, rb, rbase, rbull in active_map:
        set_cell(ws_scen, r, 1, lbl, font=FONT_BLK_B, fill=F_SUB_HDR, align=AL_L)
        for j in range(5):
            col_l = get_column_letter(2 + j)
            set_cell(ws_scen, r, 2 + j, f"=CHOOSE(INT($B$5),{col_l}{rb},{col_l}{rbase},{col_l}{rbull})",
                     fmt=FMT_PCT, font=FONT_BLK_B, fill=F_TOTAL)
        set_cell(ws_scen, r, 7, f"=AVERAGE(B{r}:F{r})", fmt=FMT_PCT, font=FONT_BLK_B, fill=F_TOTAL)
        set_cell(ws_scen, r, 8, '=$C$5', font=FONT_BLK_B, fill=F_SUB_HDR, align=AL_C)

    # Section 4: Active Scenario Financial Outputs Summary (linked after building IS/CF/DCF)
    add_section_hdr(ws_scen, 45, 8, "4. ACTIVE CASE OUTPUT SUMMARY (LIVE LINKS FROM STATEMENTS & DCF)")
    add_col_headers(ws_scen, 46, ["Key Output Metric ($M except per-share)", "FY2026E", "FY2027E", "FY2028E", "FY2029E", "FY2030E", "FY2031E", "5Y CAGR / Sum"])

    # =========================================================================
    # TAB 1: REVENUE MODEL
    # =========================================================================
    add_banner(
        ws_rev, 11,
        "META PLATFORMS, INC. (NASDAQ: META) — REVENUE & SEGMENT MODEL",
        "DRAFT — FOR INTERNAL ANALYST REVIEW ONLY | Historicals: FY2024–FY2025 10-K & Q3 2026 10-Q | FY2026E: 9M Actual + Q4 Midpoint Guidance | $ in millions"
    )
    add_col_headers(ws_rev, 4, ["Revenue Model ($M)"] + YEARS)

    # Section A: Segment Revenue (ASC 280)
    add_section_hdr(ws_rev, 5, 11, "A. REVENUE BY REPORTABLE SEGMENT & REVENUE STREAM (ASC 280)")
    # Rows:
    # 6: FoA — Advertising
    # 7:   YoY Growth %
    # 8: FoA — Other Revenue (WhatsApp Business & Meta Verified)
    # 9:   YoY Growth %
    # 10: Total Family of Apps (FoA) Revenue
    # 11:   FoA % of Total Revenue
    # 12: Reality Labs (RL) Revenue
    # 13:   YoY Growth %
    # 14:   RL % of Total Revenue
    # 15: TOTAL CONSOLIDATED REVENUE
    # 16:   Total YoY Growth %

    hist_foa_ad    = [113642, 131948, 160633, 196175, 249675] # 22A-25A actuals; 26E = 177,449 (9M) + 72,226 (Q4E)
    hist_foa_other = [808, 1058, 1722, 2584, 4271]            # 22A-25A actuals; 26E = 2,987 (9M) + 1,284 (Q4E)
    hist_rl        = [2159, 1896, 2146, 2207, 2266]           # 22A-25A actuals; 26E = 1,276 (9M) + 990 (Q4E)
    src_rev_notes  = [
        "Source: FY2024 Form 10-K (filed 2025-01-30), Note 15 / Segment Footnote ($M).",
        "Source: FY2025 Form 10-K (filed 2026-01-29), Item 7 & Note 15 ($M).",
        "Source: FY2025 Form 10-K (filed 2026-01-29), Item 7 & Note 15 ($M).",
        "Source: FY2025 Form 10-K (filed 2026-01-29), Item 7 & Note 15 ($M).",
        "[ASSUMPTION] 9M 2026 actuals (Q3 2026 10-Q filed 2026-10-22) + Q4 2026 guidance midpoint ($74.5B total rev per Oct 21, 2026 release)."
    ]

    set_cell(ws_rev, 6, 1, "Family of Apps — Advertising", font=FONT_BLK, align=AL_L)
    set_cell(ws_rev, 7, 1, "  % YoY Growth", font=FONT_BLK_I, align=AL_L)
    set_cell(ws_rev, 8, 1, "Family of Apps — Other (WhatsApp Business & Subscriptions)", font=FONT_BLK, align=AL_L)
    set_cell(ws_rev, 9, 1, "  % YoY Growth", font=FONT_BLK_I, align=AL_L)
    set_cell(ws_rev, 10, 1, "Total Family of Apps (FoA) Revenue", font=FONT_BLK_B, fill=F_SUB_HDR, align=AL_L)
    set_cell(ws_rev, 11, 1, "  FoA % of Total Revenue", font=FONT_BLK_I, align=AL_L)
    set_cell(ws_rev, 12, 1, "Reality Labs (RL) Revenue", font=FONT_BLK, align=AL_L)
    set_cell(ws_rev, 13, 1, "  % YoY Growth", font=FONT_BLK_I, align=AL_L)
    set_cell(ws_rev, 14, 1, "  RL % of Total Revenue", font=FONT_BLK_I, align=AL_L)
    set_cell(ws_rev, 15, 1, "Total Consolidated Revenue", font=FONT_BLK_B, fill=F_TOTAL, border=B_TOTAL, align=AL_L)
    set_cell(ws_rev, 16, 1, "  Total Revenue YoY Growth %", font=FONT_BLK_B, align=AL_L)

    for idx, yr in enumerate(YEARS):
        col = idx + 2
        col_l = get_column_letter(col)
        prev_l = get_column_letter(col - 1) if idx > 0 else None
        if idx < 5:
            set_cell(ws_rev, 6, col, hist_foa_ad[idx], fmt=FMT_CURR, font=FONT_BLUE, fill=F_INPUT, comment=src_rev_notes[idx])
            set_cell(ws_rev, 8, col, hist_foa_other[idx], fmt=FMT_CURR, font=FONT_BLUE, fill=F_INPUT, comment=src_rev_notes[idx])
            set_cell(ws_rev, 12, col, hist_rl[idx], fmt=FMT_CURR, font=FONT_BLUE, fill=F_INPUT, comment=src_rev_notes[idx])
            if idx == 0:
                set_cell(ws_rev, 7, col, None, fmt=FMT_PCT, font=FONT_BLK_I)
                set_cell(ws_rev, 9, col, None, fmt=FMT_PCT, font=FONT_BLK_I)
                set_cell(ws_rev, 13, col, None, fmt=FMT_PCT, font=FONT_BLK_I)
                set_cell(ws_rev, 16, col, None, fmt=FMT_PCT, font=FONT_BLK_B)
            else:
                set_cell(ws_rev, 7, col, f"=({col_l}6/{prev_l}6)-1", fmt=FMT_PCT, font=FONT_BLK_I)
                set_cell(ws_rev, 9, col, f"=({col_l}8/{prev_l}8)-1", fmt=FMT_PCT, font=FONT_BLK_I)
                set_cell(ws_rev, 13, col, f"=({col_l}12/{prev_l}12)-1", fmt=FMT_PCT, font=FONT_BLK_I)
                set_cell(ws_rev, 16, col, f"=({col_l}15/{prev_l}15)-1", fmt=FMT_PCT, font=FONT_BLK_B)
        else:
            # Projected FY2027E-FY2031E driven live by Scenarios!B36..F38
            scen_col = get_column_letter(idx - 5 + 2)  # B..F on Scenarios
            set_cell(ws_rev, 7, col, f"=Scenarios!{scen_col}36", fmt=FMT_PCT, font=FONT_GRN)
            set_cell(ws_rev, 6, col, f"={prev_l}6*(1+{col_l}7)", fmt=FMT_CURR, font=FONT_BLK)
            set_cell(ws_rev, 9, col, f"=Scenarios!{scen_col}37", fmt=FMT_PCT, font=FONT_GRN)
            set_cell(ws_rev, 8, col, f"={prev_l}8*(1+{col_l}9)", fmt=FMT_CURR, font=FONT_BLK)
            set_cell(ws_rev, 13, col, f"=Scenarios!{scen_col}38", fmt=FMT_PCT, font=FONT_GRN)
            set_cell(ws_rev, 12, col, f"={prev_l}12*(1+{col_l}13)", fmt=FMT_CURR, font=FONT_BLK)
            set_cell(ws_rev, 16, col, f"=({col_l}15/{prev_l}15)-1", fmt=FMT_PCT, font=FONT_BLK_B)

        set_cell(ws_rev, 10, col, f"={col_l}6+{col_l}8", fmt=FMT_CURR, font=FONT_BLK_B, fill=F_SUB_HDR, border=B_SUB)
        set_cell(ws_rev, 11, col, f"={col_l}10/{col_l}15", fmt=FMT_PCT, font=FONT_BLK_I)
        set_cell(ws_rev, 14, col, f"={col_l}12/{col_l}15", fmt=FMT_PCT, font=FONT_BLK_I)
        set_cell(ws_rev, 15, col, f"={col_l}10+{col_l}12", fmt=FMT_CURR, font=FONT_BLK_B, fill=F_TOTAL, border=B_TOTAL)

    # Section B: Revenue by User Geography
    add_section_hdr(ws_rev, 18, 11, "B. REVENUE BY USER GEOGRAPHY (10-K / 10-Q DISCLOSED REGIONS)")
    # Rows: 19=US&C, 20=Europe, 21=APAC, 22=RoW, 23=Total Geo, 24=Reconciliation Check (=0), 25-28=Regional Mix %
    geo_hist = {
        19: ("United States & Canada", [50150, 52888, 63207, 78866, 100592], [0.391, 0.388, 0.385, 0.382, 0.379]),
        20: ("Europe",                 [26681, 31210, 38361, 46569, 58190],  [0.226, 0.225, 0.224, 0.223, 0.222]),
        21: ("Asia-Pacific",           [27760, 36154, 45009, 53817, 68408],  [0.268, 0.270, 0.272, 0.274, 0.276]),
        22: ("Rest of World",          [12018, 14650, 17924, 21714, 29022],  None), # residual mix = 1 - sum(others)
    }
    # Verify FY26E geo sum: 100592 + 58190 + 68408 + 29022 = 256,212 (EXACT!)
    for r, (lbl, hvals, proj_mix) in geo_hist.items():
        set_cell(ws_rev, r, 1, lbl, font=FONT_BLK, align=AL_L)
        mix_r = r + 6  # rows 25..28
        set_cell(ws_rev, mix_r, 1, f"  {lbl} (% of Total)", font=FONT_BLK_I, align=AL_L)
        for idx in range(10):
            col = idx + 2
            col_l = get_column_letter(col)
            if idx < 5:
                set_cell(ws_rev, r, col, hvals[idx], fmt=FMT_CURR, font=FONT_BLUE, fill=F_INPUT, comment=src_rev_notes[idx])
                set_cell(ws_rev, mix_r, col, f"={col_l}{r}/{col_l}$23", fmt=FMT_PCT, font=FONT_BLK_I)
            else:
                if proj_mix is not None:
                    set_cell(ws_rev, mix_r, col, proj_mix[idx - 5], fmt=FMT_PCT, font=FONT_BLUE, fill=F_INPUT,
                             comment="[ASSUMPTION] Gradual international ARPP convergence in APAC & RoW.")
                else:
                    set_cell(ws_rev, mix_r, col, f"=1-SUM({col_l}25:{col_l}27)", fmt=FMT_PCT, font=FONT_BLK_I)
                set_cell(ws_rev, r, col, f"={col_l}$15*{col_l}{mix_r}", fmt=FMT_CURR, font=FONT_BLK)

    set_cell(ws_rev, 23, 1, "Total Revenue by Geography", font=FONT_BLK_B, fill=F_SUB_HDR, border=B_SUB, align=AL_L)
    set_cell(ws_rev, 24, 1, "Reconciliation Check (Segment - Geography = 0)", font=FONT_BLK_B, fill=F_TOTAL, align=AL_L)
    for idx in range(10):
        col = idx + 2
        col_l = get_column_letter(col)
        set_cell(ws_rev, 23, col, f"=SUM({col_l}19:{col_l}22)", fmt=FMT_CURR, font=FONT_BLK_B, fill=F_SUB_HDR, border=B_SUB)
        set_cell(ws_rev, 24, col, f"={col_l}15-{col_l}23", fmt=FMT_CURR2, font=FONT_BLK_B, fill=F_TOTAL)

    # Section C: Disclosed Operating KPIs (Family DAP, ARPP, Impressions, Price per Ad)
    add_section_hdr(ws_rev, 30, 11, "C. DISCLOSED FAMILY OF APPS OPERATING METRICS (KPIs)")
    # Rows: 31=DAP (B), 32=Annual FoA ARPP ($), 33=Ad Impressions YoY %, 34=Avg Price per Ad YoY %
    dap_vals  = [2.96, 3.19, 3.35, 3.58, 3.65, 3.74, 3.82, 3.89, 3.96, 4.02]
    impr_vals = [0.18, 0.28, 0.11, 0.12, 0.12, 0.08, 0.07, 0.06, 0.05, 0.045]
    px_vals   = [-0.16, -0.09, 0.10, 0.09, 0.135, 0.09, 0.07, 0.055, 0.048, 0.038]
    set_cell(ws_rev, 31, 1, "Family Daily Active People — DAP (Billions, Dec / Yr-End Avg)", font=FONT_BLK, align=AL_L)
    set_cell(ws_rev, 32, 1, "Implied Annual FoA Revenue per DAP — Annual ARPP ($)", font=FONT_BLK_B, align=AL_L)
    set_cell(ws_rev, 33, 1, "Ad Impressions Delivered (YoY %)", font=FONT_BLK, align=AL_L)
    set_cell(ws_rev, 34, 1, "Average Price per Ad (YoY %)", font=FONT_BLK, align=AL_L)
    for idx in range(10):
        col = idx + 2
        col_l = get_column_letter(col)
        c_note = "Source: FY2024–FY2025 10-K / Q3 2026 10-Q (Sep 2026 DAP = 3.64B)." if idx < 4 else "[ASSUMPTION] Forecast anchored on Sep 2026 DAP 3.64B (+3% YoY) & Q3 2026 impr +10% / price +14%."
        set_cell(ws_rev, 31, col, dap_vals[idx], fmt=FMT_DEC2, font=FONT_BLUE, fill=F_INPUT, comment=c_note)
        set_cell(ws_rev, 32, col, f"={col_l}10/({col_l}31*1000)", fmt=FMT_CURR2, font=FONT_BLK_B)
        set_cell(ws_rev, 33, col, impr_vals[idx], fmt=FMT_PCT, font=FONT_BLUE, fill=F_INPUT, comment=c_note)
        set_cell(ws_rev, 34, col, px_vals[idx], fmt=FMT_PCT, font=FONT_BLUE, fill=F_INPUT, comment=c_note)

    # =========================================================================
    # TAB 2: INCOME STATEMENT
    # =========================================================================
    add_banner(
        ws_is, 11,
        "META PLATFORMS, INC. (NASDAQ: META) — CONSOLIDATED INCOME STATEMENT (US GAAP)",
        "DRAFT — FOR INTERNAL ANALYST REVIEW ONLY | SBC Strictly Expensed in GAAP EBIT & UFCF | $ in millions except per-share data"
    )
    add_col_headers(ws_is, 4, ["Consolidated Income Statement ($M)"] + YEARS)

    # Historical IS actuals (FY22A-FY25A exact 10-K; FY26E = 9M actual + Q4 guidance midpoint $177.0B total costs)
    is_hist = {
        "cogs":   [25249, 25959, 30161, 36175, 48700],
        "rd":     [35338, 38483, 43873, 57372, 82500],
        "sm":     [15262, 12301, 11347, 11991, 13300],
        "ga":     [11816, 11408, 9740,  12152, 32500], # includes $9,890M Q3 2026 AG settlement charge
        "da":     [8686,  11178, 15498, 18616, 27600],
        "sbc":    [11992, 14027, 16690, 20427, 28500],
        "int_in": [461,   1639,  2517,  2123,  3450],
        "int_ex": [-185,  -446,  -715,  -1165, -3650],
        "other":  [-401,  -516,  -519,  1698,  -1350], # 22A: 461-185-401=-125; 23A: 1639-446-516=677; 24A: 2517-715-519=1283; 25A: 2123-1165+1698=2656
        "tax":    [5619,  8330,  8303,  25474, 4270],  # 26E reflects $8.03B Q1 CAMT benefit + ~17% Q4 rate
        "sh_bas": [2687,  2574,  2534,  2521,  2548],
        "sh_dil": [2702,  2629,  2614,  2574,  2573],
        "rl_ebit":[-13717,-16120,-17729,-19193,-17500],
    }

    # Row map for Income Statement:
    # 5: Revenue (green link from Revenue Model!15)
    # 6:   YoY Growth %
    # 7: Cost of Revenue
    # 8:   % of Revenue
    # 9: Gross Profit
    # 10:  Gross Margin %
    # 11: Research & Development
    # 12:  % of Revenue
    # 13: Marketing & Sales
    # 14:  % of Revenue
    # 15: General & Administrative
    # 16:  % of Revenue
    # 17: Total Costs & Expenses
    # 18: Operating Income (GAAP EBIT)
    # 19:  GAAP EBIT Margin %
    # 20: Memo: Depreciation & Amortization (embedded in COGS/OpEx)
    # 21: Memo: GAAP EBITDA (EBIT + D&A; SBC remains expensed)
    # 22:  GAAP EBITDA Margin %
    # 23: Memo: Stock-Based Compensation (embedded in COGS/OpEx)
    # 24:  SBC % of Revenue
    # 25: Interest Income
    # 26: Interest Expense
    # 27: Foreign Exchange & Other Income/(Expense), net
    # 28: Total Interest & Other Income/(Expense), net
    # 29: Income Before Income Taxes (EBT)
    # 30: Provision for Income Taxes
    # 31:  Effective Tax Rate %
    # 32: Net Income (GAAP)
    # 33:  Net Margin %
    # 34: Preferred Stock Dividends (6.50% Series A Mandatory Convertible)
    # 35: Net Income Available to Common Stockholders
    # 36: Weighted-Average Basic Shares (M)
    # 37: Weighted-Average Diluted Shares (M)
    # 38: Basic EPS ($)
    # 39: Diluted EPS ($)
    # 41: Section: Segment Operating Income Breakdown (Memo)
    # 42: Family of Apps Operating Income
    # 43:  FoA Operating Margin %
    # 44: Reality Labs Operating Loss
    # 45: Consolidated Operating Income Check (= Row 18)

    labels_is = [
        (5,  "Total Revenue", FONT_BLK_B, F_SUB_HDR, B_SUB),
        (6,  "  YoY Growth %", FONT_BLK_I, None, B_GRID),
        (7,  "Cost of Revenue", FONT_BLK, None, B_GRID),
        (8,  "  Cost of Revenue (% of Revenue)", FONT_BLK_I, None, B_GRID),
        (9,  "Gross Profit", FONT_BLK_B, F_SUB_HDR, B_SUB),
        (10, "  Gross Margin %", FONT_BLK_B, None, B_GRID),
        (11, "Research & Development", FONT_BLK, None, B_GRID),
        (12, "  R&D (% of Revenue)", FONT_BLK_I, None, B_GRID),
        (13, "Marketing & Sales", FONT_BLK, None, B_GRID),
        (14, "  S&M (% of Revenue)", FONT_BLK_I, None, B_GRID),
        (15, "General & Administrative", FONT_BLK, None, B_GRID),
        (16, "  G&A (% of Revenue)", FONT_BLK_I, None, B_GRID),
        (17, "Total Costs & Expenses", FONT_BLK_B, F_SUB_HDR, B_SUB),
        (18, "Operating Income (GAAP EBIT)", FONT_BLK_B, F_TOTAL, B_TOTAL),
        (19, "  GAAP EBIT Margin %", FONT_BLK_B, None, B_GRID),
        (20, "Memo: Depreciation & Amortization (Embedded in GAAP Costs)", FONT_BLK, None, B_GRID),
        (21, "Memo: GAAP EBITDA (EBIT + D&A; SBC Expensed)", FONT_BLK_B, F_SUB_HDR, B_SUB),
        (22, "  GAAP EBITDA Margin %", FONT_BLK_B, None, B_GRID),
        (23, "Memo: Stock-Based Compensation (Embedded in GAAP Costs)", FONT_BLK, None, B_GRID),
        (24, "  SBC (% of Revenue)", FONT_BLK_I, None, B_GRID),
        (25, "Interest Income", FONT_BLK, None, B_GRID),
        (26, "Interest Expense", FONT_BLK, None, B_GRID),
        (27, "FX & Other Income / (Expense), net", FONT_BLK, None, B_GRID),
        (28, "Total Interest & Other Income / (Expense), net", FONT_BLK_B, None, B_SUB),
        (29, "Income Before Income Taxes (EBT)", FONT_BLK_B, F_SUB_HDR, B_SUB),
        (30, "Provision for Income Taxes", FONT_BLK, None, B_GRID),
        (31, "  Effective Tax Rate %", FONT_BLK_I, None, B_GRID),
        (32, "Net Income (GAAP)", FONT_BLK_B, F_TOTAL, B_TOTAL),
        (33, "  GAAP Net Margin %", FONT_BLK_B, None, B_GRID),
        (34, "Less: Preferred Dividends (6.50% Series A Mandatory Conv.)", FONT_BLK, None, B_GRID),
        (35, "Net Income Attributable to Common Stockholders", FONT_BLK_B, F_SUB_HDR, B_SUB),
        (36, "Weighted-Average Basic Shares (M)", FONT_BLK, None, B_GRID),
        (37, "Weighted-Average Diluted Shares (M)", FONT_BLK_B, None, B_GRID),
        (38, "Basic EPS ($)", FONT_BLK, None, B_GRID),
        (39, "Diluted EPS ($)", FONT_BLK_B, F_TOTAL, B_TOTAL),
    ]
    for r, lbl, fnt, fl, brd in labels_is:
        set_cell(ws_is, r, 1, lbl, font=fnt, fill=fl, border=brd, align=AL_L)

    add_section_hdr(ws_is, 41, 11, "SEGMENT OPERATING INCOME MEMO (FoA vs. REALITY LABS)")
    set_cell(ws_is, 42, 1, "Family of Apps (FoA) Operating Income", font=FONT_BLK_B, align=AL_L)
    set_cell(ws_is, 43, 1, "  FoA Operating Margin %", font=FONT_BLK_I, align=AL_L)
    set_cell(ws_is, 44, 1, "Reality Labs (RL) Operating Loss", font=FONT_BLK, align=AL_L)
    set_cell(ws_is, 45, 1, "Consolidated Operating Income (FoA + RL)", font=FONT_BLK_B, fill=F_SUB_HDR, border=B_SUB, align=AL_L)

    # Projected parameters for IS (FY2027E-FY2031E)
    proj_sbc_pct = [0.102, 0.095, 0.088, 0.082, 0.078]
    proj_tax_rt  = [0.170, 0.170, 0.170, 0.170, 0.170] # Normalized 17% (matches Q3 2026 ex-AG ETR)
    proj_sh_bas  = [2598, 2612, 2608, 2595, 2580]      # Reflects 46M forward Class A settling in FY27E + RSU vest net of buyback resumption FY29E+
    proj_sh_dil  = [2625, 2640, 2635, 2620, 2605]
    proj_rl_ebit = [-16800, -16200, -15500, -14800, -14000]

    for idx, yr in enumerate(YEARS):
        col = idx + 2
        col_l = get_column_letter(col)
        prev_l = get_column_letter(col - 1) if idx > 0 else None

        # Revenue linked from Revenue Model
        set_cell(ws_is, 5, col, f"='Revenue Model'!{col_l}15", fmt=FMT_CURR, font=FONT_GRN_B, fill=F_SUB_HDR, border=B_SUB)
        set_cell(ws_is, 6, col, None if idx == 0 else f"=({col_l}5/{prev_l}5)-1", fmt=FMT_PCT, font=FONT_BLK_I)

        if idx < 5:
            note = src_rev_notes[idx]
            set_cell(ws_is, 7, col, is_hist["cogs"][idx], fmt=FMT_CURR, font=FONT_BLUE, fill=F_INPUT, comment=note)
            set_cell(ws_is, 8, col, f"={col_l}7/{col_l}5", fmt=FMT_PCT, font=FONT_BLK_I)
            set_cell(ws_is, 11, col, is_hist["rd"][idx], fmt=FMT_CURR, font=FONT_BLUE, fill=F_INPUT, comment=note)
            set_cell(ws_is, 12, col, f"={col_l}11/{col_l}5", fmt=FMT_PCT, font=FONT_BLK_I)
            set_cell(ws_is, 13, col, is_hist["sm"][idx], fmt=FMT_CURR, font=FONT_BLUE, fill=F_INPUT, comment=note)
            set_cell(ws_is, 14, col, f"={col_l}13/{col_l}5", fmt=FMT_PCT, font=FONT_BLK_I)
            set_cell(ws_is, 15, col, is_hist["ga"][idx], fmt=FMT_CURR, font=FONT_BLUE, fill=F_INPUT, comment=note)
            set_cell(ws_is, 16, col, f"={col_l}15/{col_l}5", fmt=FMT_PCT, font=FONT_BLK_I)
            set_cell(ws_is, 20, col, is_hist["da"][idx], fmt=FMT_CURR, font=FONT_BLUE, fill=F_INPUT, comment=note)
            set_cell(ws_is, 23, col, is_hist["sbc"][idx], fmt=FMT_CURR, font=FONT_BLUE, fill=F_INPUT, comment=note)
            set_cell(ws_is, 24, col, f"={col_l}23/{col_l}5", fmt=FMT_PCT, font=FONT_BLK_I)
            set_cell(ws_is, 25, col, is_hist["int_in"][idx], fmt=FMT_CURR, font=FONT_BLUE, fill=F_INPUT, comment=note)
            set_cell(ws_is, 26, col, is_hist["int_ex"][idx], fmt=FMT_CURR, font=FONT_BLUE, fill=F_INPUT, comment=note)
            set_cell(ws_is, 27, col, is_hist["other"][idx], fmt=FMT_CURR, font=FONT_BLUE, fill=F_INPUT, comment=note)
            set_cell(ws_is, 30, col, is_hist["tax"][idx], fmt=FMT_CURR, font=FONT_BLUE, fill=F_INPUT, comment=note)
            set_cell(ws_is, 31, col, f"={col_l}30/{col_l}29", fmt=FMT_PCT, font=FONT_BLK_I)
            # Preferred dividend: $12,500M issued Oct 29, 2026 (~2 months in FY26E = ~$135M)
            pref_div = 135 if idx == 4 else 0
            set_cell(ws_is, 34, col, pref_div, fmt=FMT_CURR, font=FONT_BLUE, fill=F_INPUT,
                     comment="6.50% Series A Mandatory Convertible Preferred Stock ($12.5B closed Oct 29, 2026; 2 months accrued in FY26E).")
            set_cell(ws_is, 36, col, is_hist["sh_bas"][idx], fmt=FMT_INT, font=FONT_BLUE, fill=F_INPUT, comment=note)
            set_cell(ws_is, 37, col, is_hist["sh_dil"][idx], fmt=FMT_INT, font=FONT_BLUE, fill=F_INPUT, comment=note)
            set_cell(ws_is, 44, col, is_hist["rl_ebit"][idx], fmt=FMT_CURR, font=FONT_BLUE, fill=F_INPUT, comment=note)
        else:
            p = idx - 5
            scen_col = get_column_letter(p + 2)  # B..F
            set_cell(ws_is, 8, col, f"=Scenarios!{scen_col}39", fmt=FMT_PCT, font=FONT_GRN)
            set_cell(ws_is, 7, col, f"={col_l}5*{col_l}8", fmt=FMT_CURR, font=FONT_BLK)
            set_cell(ws_is, 12, col, f"=Scenarios!{scen_col}40", fmt=FMT_PCT, font=FONT_GRN)
            set_cell(ws_is, 11, col, f"={col_l}5*{col_l}12", fmt=FMT_CURR, font=FONT_BLK)
            set_cell(ws_is, 14, col, f"=Scenarios!{scen_col}41", fmt=FMT_PCT, font=FONT_GRN)
            set_cell(ws_is, 13, col, f"={col_l}5*{col_l}14", fmt=FMT_CURR, font=FONT_BLK)
            set_cell(ws_is, 16, col, f"=Scenarios!{scen_col}42", fmt=FMT_PCT, font=FONT_GRN)
            set_cell(ws_is, 15, col, f"={col_l}5*{col_l}16", fmt=FMT_CURR, font=FONT_BLK)

            # D&A linked dynamically to Beginning Net PP&E (15.5% matches FY24-FY26 historical 15.3%-16.0% ratio post-5.5y server life extension)
            set_cell(ws_is, 20, col, f"='Balance Sheet'!{prev_l}14*0.155",
                     fmt=FMT_CURR, font=FONT_GRN)
            set_cell(ws_is, 24, col, proj_sbc_pct[p], fmt=FMT_PCT, font=FONT_BLUE, fill=F_INPUT,
                     comment="[ASSUMPTION] SBC % of revenue gradually leverages from 11.1% (FY26E) toward 7.8% (FY31E) as revenue outpaces headcount.")
            set_cell(ws_is, 23, col, f"={col_l}5*{col_l}24", fmt=FMT_CURR, font=FONT_BLK)
            # Interest income (4.0% on beginning Cash + Marketable Securities) & Interest expense (5.6% blended on beginning Total Debt — avoids circularity!)
            set_cell(ws_is, 25, col, f"=('Balance Sheet'!{prev_l}6+'Balance Sheet'!{prev_l}7)*0.040", fmt=FMT_CURR, font=FONT_GRN)
            set_cell(ws_is, 26, col, f"=-('Balance Sheet'!{prev_l}22+'Balance Sheet'!{prev_l}25)*0.056", fmt=FMT_CURR, font=FONT_GRN)
            set_cell(ws_is, 27, col, 0, fmt=FMT_CURR, font=FONT_BLUE, fill=F_INPUT, comment="[ASSUMPTION] Zero net FX / non-operating gains forecast.")
            set_cell(ws_is, 31, col, proj_tax_rt[p], fmt=FMT_PCT, font=FONT_BLUE, fill=F_INPUT,
                     comment="[ASSUMPTION] Normalized 17.0% effective tax rate matching Q3 2026 ex-AG underlying ETR.")
            set_cell(ws_is, 30, col, f"=MAX(0,{col_l}29*{col_l}31)", fmt=FMT_CURR, font=FONT_BLK)
            # Preferred dividend: 6.50% * Beginning Preferred Stock (converts mandatorily in Nov 2029 / FY29E -> 0 in FY30E-FY31E)
            set_cell(ws_is, 34, col, f"='Balance Sheet'!{prev_l}30*0.065", fmt=FMT_CURR, font=FONT_GRN)
            set_cell(ws_is, 36, col, proj_sh_bas[p], fmt=FMT_INT, font=FONT_BLUE, fill=F_INPUT,
                     comment="[ASSUMPTION] Incorporates 46M forward Class A share settlement in FY27E + RSU vesting, partially offset by buybacks from FY29E.")
            set_cell(ws_is, 37, col, proj_sh_dil[p], fmt=FMT_INT, font=FONT_BLUE, fill=F_INPUT,
                     comment="[ASSUMPTION] Diluted share count reflecting forward equity settlement and RSU overhang.")
            set_cell(ws_is, 44, col, proj_rl_ebit[p], fmt=FMT_CURR, font=FONT_BLUE, fill=F_INPUT,
                     comment="[ASSUMPTION] Reality Labs operating losses gradually moderate as AI glasses scale.")

        # Live formulas across all 10 columns
        set_cell(ws_is, 9,  col, f"={col_l}5-{col_l}7", fmt=FMT_CURR, font=FONT_BLK_B, fill=F_SUB_HDR, border=B_SUB)
        set_cell(ws_is, 10, col, f"={col_l}9/{col_l}5", fmt=FMT_PCT, font=FONT_BLK_B)
        set_cell(ws_is, 17, col, f"={col_l}7+{col_l}11+{col_l}13+{col_l}15", fmt=FMT_CURR, font=FONT_BLK_B, fill=F_SUB_HDR, border=B_SUB)
        set_cell(ws_is, 18, col, f"={col_l}5-{col_l}17", fmt=FMT_CURR, font=FONT_BLK_B, fill=F_TOTAL, border=B_TOTAL)
        set_cell(ws_is, 19, col, f"={col_l}18/{col_l}5", fmt=FMT_PCT, font=FONT_BLK_B)
        set_cell(ws_is, 21, col, f"={col_l}18+{col_l}20", fmt=FMT_CURR, font=FONT_BLK_B, fill=F_SUB_HDR, border=B_SUB)
        set_cell(ws_is, 22, col, f"={col_l}21/{col_l}5", fmt=FMT_PCT, font=FONT_BLK_B)
        set_cell(ws_is, 28, col, f"=SUM({col_l}25:{col_l}27)", fmt=FMT_CURR, font=FONT_BLK_B, border=B_SUB)
        set_cell(ws_is, 29, col, f"={col_l}18+{col_l}28", fmt=FMT_CURR, font=FONT_BLK_B, fill=F_SUB_HDR, border=B_SUB)
        set_cell(ws_is, 32, col, f"={col_l}29-{col_l}30", fmt=FMT_CURR, font=FONT_BLK_B, fill=F_TOTAL, border=B_TOTAL)
        set_cell(ws_is, 33, col, f"={col_l}32/{col_l}5", fmt=FMT_PCT, font=FONT_BLK_B)
        set_cell(ws_is, 35, col, f"={col_l}32-{col_l}34", fmt=FMT_CURR, font=FONT_BLK_B, fill=F_SUB_HDR, border=B_SUB)
        set_cell(ws_is, 38, col, f"={col_l}35/{col_l}36", fmt=FMT_CURR2, font=FONT_BLK)
        set_cell(ws_is, 39, col, f"={col_l}35/{col_l}37", fmt=FMT_CURR2, font=FONT_BLK_B, fill=F_TOTAL, border=B_TOTAL)

        set_cell(ws_is, 42, col, f"={col_l}18-{col_l}44", fmt=FMT_CURR, font=FONT_BLK_B)
        set_cell(ws_is, 43, col, f"={col_l}42/'Revenue Model'!{col_l}10", fmt=FMT_PCT, font=FONT_BLK_I)
        set_cell(ws_is, 45, col, f"={col_l}42+{col_l}44", fmt=FMT_CURR, font=FONT_BLK_B, fill=F_SUB_HDR, border=B_SUB)

    # =========================================================================
    # TAB 4: BALANCE SHEET (Layout carefully aligned with Cash Flow Statement)
    # =========================================================================
    add_banner(
        ws_bs, 11,
        "META PLATFORMS, INC. (NASDAQ: META) — CONSOLIDATED BALANCE SHEET (US GAAP)",
        "DRAFT — FOR INTERNAL ANALYST REVIEW ONLY | FY2026E Pro Forma for Oct–Nov 2026 Capital Raises ($12.5B Preferred + $24.7B USD/EUR Notes) | $ in millions"
    )
    add_col_headers(ws_bs, 4, ["Consolidated Balance Sheet ($M)"] + YEARS)

    # Exact Row Map for Balance Sheet:
    # 5:  Section: ASSETS
    # 6:  Cash and Cash Equivalents (FY22A-25A actual; FY26E-31E linked to Cash Flow Statement Ending Cash!)
    # 7:  Marketable Securities
    # 8:  Accounts Receivable, net
    # 9:  Prepaid Expenses and Other Current Assets
    # 10: Total Current Assets
    # 11: Non-Marketable Equity Investments (Scale AI $13.8B + Jio $5.8B + Hyperion JV)
    # 12: Property & Equipment, Gross
    # 13: Less: Accumulated Depreciation
    # 14: Property & Equipment, Net (= Gross - Accum Depr)
    # 15: Operating Lease Right-of-Use Assets
    # 16: Goodwill
    # 17: Other Non-Current Assets (incl. Intangibles)
    # 18: TOTAL ASSETS
    # 19: Section: LIABILITIES & STOCKHOLDERS' EQUITY
    # 20: Accounts Payable
    # 21: Operating Lease Liabilities, Current
    # 22: Short-Term / Current Portion of Long-Term Debt
    # 23: Accrued Expenses and Other Current Liabilities
    # 24: Total Current Liabilities
    # 25: Long-Term Debt (Non-Current)
    # 26: Operating Lease Liabilities, Non-Current
    # 27: Long-Term Income Taxes & Other Non-Current Liabilities
    # 28: TOTAL LIABILITIES
    # 29: Section: STOCKHOLDERS' EQUITY
    # 30: Preferred Stock (6.50% Series A Mandatory Convertible — $12.5B closed Oct 29, 2026)
    # 31: Common Stock & Additional Paid-In Capital (APIC)
    # 32: Retained Earnings
    # 33: Accumulated Other Comprehensive Income / (Loss)
    # 34: TOTAL STOCKHOLDERS' EQUITY
    # 35: TOTAL LIABILITIES & STOCKHOLDERS' EQUITY
    # 36: BALANCE CHECK (Total Assets - Total Liab & Equity = 0.00)
    # 38: Memo: Total Cash & Marketable Securities
    # 39: Memo: Total Gross Debt (Current + Long-Term)
    # 40: Memo: Net Debt / (Net Cash) excl. Preferred
    # 41: Memo: DSO (Days)
    # 42: Memo: DPO (Days)

    add_section_hdr(ws_bs, 5, 11, "ASSETS")
    bs_asset_rows = [
        (6,  "Cash and Cash Equivalents", FONT_BLK_B, None, B_GRID),
        (7,  "Marketable Securities", FONT_BLK, None, B_GRID),
        (8,  "Accounts Receivable, net", FONT_BLK, None, B_GRID),
        (9,  "Prepaid Expenses and Other Current Assets", FONT_BLK, None, B_GRID),
        (10, "Total Current Assets", FONT_BLK_B, F_SUB_HDR, B_SUB),
        (11, "Non-Marketable Equity Investments (Scale AI, Jio, Hyperion JV)", FONT_BLK, None, B_GRID),
        (12, "Property & Equipment, Gross", FONT_BLK, None, B_GRID),
        (13, "Less: Accumulated Depreciation", FONT_BLK, None, B_GRID),
        (14, "Property & Equipment, Net", FONT_BLK_B, F_SUB_HDR, B_SUB),
        (15, "Operating Lease Right-of-Use Assets", FONT_BLK, None, B_GRID),
        (16, "Goodwill", FONT_BLK, None, B_GRID),
        (17, "Other Non-Current Assets (incl. Intangibles)", FONT_BLK, None, B_GRID),
        (18, "TOTAL ASSETS", FONT_BLK_B, F_TOTAL, B_TOTAL),
    ]
    for r, lbl, fnt, fl, brd in bs_asset_rows:
        set_cell(ws_bs, r, 1, lbl, font=fnt, fill=fl, border=brd, align=AL_L)

    add_section_hdr(ws_bs, 19, 11, "LIABILITIES")
    bs_liab_rows = [
        (20, "Accounts Payable", FONT_BLK, None, B_GRID),
        (21, "Operating Lease Liabilities, Current", FONT_BLK, None, B_GRID),
        (22, "Current Portion of Long-Term Debt", FONT_BLK, None, B_GRID),
        (23, "Accrued Expenses and Other Current Liabilities", FONT_BLK, None, B_GRID),
        (24, "Total Current Liabilities", FONT_BLK_B, F_SUB_HDR, B_SUB),
        (25, "Long-Term Debt (Non-Current)", FONT_BLK, None, B_GRID),
        (26, "Operating Lease Liabilities, Non-Current", FONT_BLK, None, B_GRID),
        (27, "Long-Term Income Taxes & Other Non-Current Liabilities", FONT_BLK, None, B_GRID),
        (28, "TOTAL LIABILITIES", FONT_BLK_B, F_SUB_HDR, B_SUB),
    ]
    for r, lbl, fnt, fl, brd in bs_liab_rows:
        set_cell(ws_bs, r, 1, lbl, font=fnt, fill=fl, border=brd, align=AL_L)

    add_section_hdr(ws_bs, 29, 11, "STOCKHOLDERS' EQUITY & INTEGRITY CHECK")
    bs_eq_rows = [
        (30, "6.50% Series A Mandatory Convertible Preferred Stock", FONT_BLK, None, B_GRID),
        (31, "Common Stock & Additional Paid-In Capital (APIC)", FONT_BLK, None, B_GRID),
        (32, "Retained Earnings", FONT_BLK, None, B_GRID),
        (33, "Accumulated Other Comprehensive Income / (Loss)", FONT_BLK, None, B_GRID),
        (34, "TOTAL STOCKHOLDERS' EQUITY", FONT_BLK_B, F_SUB_HDR, B_SUB),
        (35, "TOTAL LIABILITIES & STOCKHOLDERS' EQUITY", FONT_BLK_B, F_TOTAL, B_TOTAL),
        (36, "BALANCE CHECK (Total Assets - Total Liab & Equity = 0.00)", FONT_BLK_B, F_TOTAL, B_TOTAL),
        (38, "Memo: Total Cash & Marketable Securities", FONT_BLK_B, None, B_GRID),
        (39, "Memo: Total Gross Debt (Current + Long-Term)", FONT_BLK_B, None, B_GRID),
        (40, "Memo: Net Debt / (Net Cash) (Gross Debt - Cash & Mkt Sec)", FONT_BLK_B, None, B_GRID),
        (41, "Memo: DSO (Accounts Receivable Days)", FONT_BLK_I, None, B_GRID),
        (42, "Memo: DPO (Accounts Payable Days)", FONT_BLK_I, None, B_GRID),
    ]
    for r, lbl, fnt, fl, brd in bs_eq_rows:
        set_cell(ws_bs, r, 1, lbl, font=fnt, fill=fl, border=brd, align=AL_L)

    # Verified historical BS actuals FY2022A-FY2025A (all tie to 0.00!)
    # Note: FY2022A from XBRL / FY2023 10-K:
    # Assets 2022: Cash 14,681 + MktSec 26,057 + AR 13,466 + Prep 5,345 = 59,549;
    #   Non-Mkt Eq 6,201 + Net PPE 79,518 (Gross 111,000 - Accum 31,482) + ROU 12,673 + GW 20,306 + Other 7,480 = 185,727!
    # Liab 2022: AP 4,990 + OpLeaseC 1,367 + STDebt 0 + Accr 20,669 = 27,026;
    #   LTDebt 9,923 + OpLeaseNC 15,301 + LTTax&Oth 7,764 = Total Liab 60,014!
    # Eq 2022: Pref 0 + APIC 64,444 + RE 64,799 + AOCI -3,530 = 125,713! Check: 60,014 + 125,713 = 185,727 (EXACT 0.00!)
    # Assets 2023 (FY24 10-K): Cash 41,862 + MktSec 23,541 + AR 16,169 + Prep 3,793 = 85,365;
    #   Non-Mkt 6,141 + Net PPE 96,587 (Gross 137,800 - Accum 41,213) + ROU 13,294 + GW 20,654 + Other 7,582 = 229,623!
    # Liab 2023: AP 4,849 + OpLeaseC 1,623 + STDebt 0 + Accr 25,488 = 31,960;
    #   LTDebt 18,385 + OpLeaseNC 17,226 + LTTax&Oth (7,514+1,370=8,884) = 76,455!
    # Eq 2023: APIC 73,253 + RE 82,070 + AOCI -2,155 = 153,168! Check: 76,455 + 153,168 = 229,623 (EXACT 0.00!)
    # Assets 2024 (FY25 10-K): Cash 43,889 + MktSec 33,926 + AR 16,994 + Prep 5,236 = 100,045;
    #   Non-Mkt 6,070 + Net PPE 121,346 (Gross 169,200 - Accum 47,854) + ROU 14,922 + GW 20,654 + Other 13,017 = 276,054!
    # Liab 2024: AP 7,687 + OpLeaseC 1,942 + STDebt 0 + Accr 23,967 = 33,596;
    #   LTDebt 28,826 + OpLeaseNC 18,292 + LTTax&Oth (9,987+2,716=12,703) = 93,417!
    # Eq 2024: APIC 83,228 + RE 102,506 + AOCI -3,097 = 182,637! Check: 93,417 + 182,637 = 276,054 (EXACT 0.00!)
    # Assets 2025 (FY25 10-K): Cash 35,873 + MktSec 45,719 + AR 19,769 + Prep 7,361 = 108,722;
    #   Non-Mkt 27,524 + Net PPE 176,400 (Gross 233,726 - Accum 57,326 — EXACT from Q3 10-Q Table 21!) + ROU 20,404 + GW 24,534 + Other 8,437 = 366,021!
    # Liab 2025: AP 8,894 + OpLeaseC 2,213 + STDebt 0 + Accr 30,729 = 41,836;
    #   LTDebt 58,744 + OpLeaseNC 22,940 + LTTax&Oth (21,005+4,253=25,258) = 148,778!
    # Eq 2025: APIC 95,793 + RE 121,179 + AOCI 271 = 217,243! Check: 148,778 + 217,243 = 366,021 (EXACT 0.00!)

    bs_hist = {
        6:  [14681, 41862, 43889, 35873],
        7:  [26057, 23541, 33926, 45719],
        8:  [13466, 16169, 16994, 19769],
        9:  [5345,  3793,  5236,  7361],
        11: [6201,  6141,  6070,  27524],
        12: [111000,137800,169200,233726],
        13: [-31482,-41213,-47854,-57326],
        15: [12673, 13294, 14922, 20404],
        16: [20306, 20654, 20654, 24534],
        17: [7480,  7582,  13017, 8437],
        20: [4990,  4849,  7687,  8894],
        21: [1367,  1623,  1942,  2213],
        22: [0,     0,     0,     0],
        23: [20669, 25488, 23967, 30729],
        25: [9923,  18385, 28826, 58744],
        26: [15301, 17226, 18292, 22940],
        27: [7764,  8884,  12703, 25258],
        30: [0,     0,     0,     0],
        31: [64444, 73253, 83228, 95793],
        32: [64799, 82070, 102506,121179],
        33: [-3530, -2155, -3097, 271],
    }

    # Populate Historical BS (FY2022A - FY2025A, cols B..E)
    for idx in range(4):
        col = idx + 2
        col_l = get_column_letter(col)
        note = src_rev_notes[idx]
        for r, vals in bs_hist.items():
            set_cell(ws_bs, r, col, vals[idx], fmt=FMT_CURR, font=FONT_BLUE, fill=F_INPUT, comment=note)

    # =========================================================================
    # TAB 3: CASH FLOW STATEMENT (Build alongside BS FY26E-FY31E roll-forwards so BS Cash = CF Ending Cash!)
    # =========================================================================
    add_banner(
        ws_cf, 11,
        "META PLATFORMS, INC. (NASDAQ: META) — CONSOLIDATED CASH FLOW STATEMENT (US GAAP)",
        "DRAFT — FOR INTERNAL ANALYST REVIEW ONLY | Ending Cash Links Directly to Balance Sheet | $ in millions"
    )
    add_col_headers(ws_cf, 4, ["Consolidated Cash Flow Statement ($M)"] + YEARS)

    # Row map for Cash Flow Statement:
    # 5:  OPERATING ACTIVITIES
    # 6:  Net Income (linked from IS!32)
    # 7:  Depreciation & Amortization (linked from IS!20)
    # 8:  Stock-Based Compensation (linked from IS!23)
    # 9:  Deferred Taxes, Impairments & Other Non-Cash
    # 10: Change in Working Capital (Operating Assets & Liabilities)
    # 11: Cash Flow from Operating Activities (CFO)
    # 13: INVESTING ACTIVITIES
    # 14: Capital Expenditures — Purchases of PP&E (% Rev driver below)
    # 15:   CapEx — Purchases of PP&E ($M, negative)  <-- WAIT let's put CapEx $ on row 15 and % Rev on row 14? Let's keep clean:
    # Let's check IS row 20 formula: referenced 'Cash Flow Statement'!{col_l}15*-0.5 -> YES! Put Purchases of PP&E ($M, negative) on Row 15!
    # 14:   CapEx (PP&E) % of Revenue (memo/driver)
    # 15: Purchases of Property & Equipment (CapEx)
    # 16: Net (Purchases) / Sales of Marketable Securities
    # 17: Non-Marketable Equity Investments & Acquisitions (Scale AI, etc.)
    # 18: Cash Flow from Investing Activities (CFI)
    # 20: FINANCING ACTIVITIES
    # 21: Proceeds from / (Repayment of) Debt, net
    # 22: Issuance of 6.50% Series A Mandatory Convertible Preferred Stock
    # 23: Issuance of Common Stock (Forward Sale Settlement in FY27E)
    # 24: Share Repurchases (Class A Common Stock)
    # 25: Cash Dividends Paid (Common & Preferred)
    # 26: Taxes Paid on Net Share Settlement & Finance Lease Principal / Other
    # 27: Cash Flow from Financing Activities (CFF)
    # 29: FX & Restricted Cash Adjustment
    # 30: Net Change in Cash & Cash Equivalents
    # 31: Beginning Cash & Cash Equivalents
    # 32: Ending Cash & Cash Equivalents (Ties to Balance Sheet Row 6!)
    # 34: FREE CASH FLOW METRICS
    # 35: Levered Free Cash Flow (CFO - CapEx)
    # 36:   Levered FCF Margin %
    # 37:   Memo: FCF ex-SBC (True Owner Earnings Check)

    add_section_hdr(ws_cf, 5, 11, "OPERATING ACTIVITIES")
    cf_rows = [
        (6,  "Net Income (GAAP)", FONT_BLK, None, B_GRID),
        (7,  "Depreciation & Amortization", FONT_BLK, None, B_GRID),
        (8,  "Stock-Based Compensation", FONT_BLK, None, B_GRID),
        (9,  "Deferred Taxes & Other Non-Cash Items", FONT_BLK, None, B_GRID),
        (10, "Changes in Operating Working Capital & Other", FONT_BLK, None, B_GRID),
        (11, "Cash Flow from Operating Activities (CFO)", FONT_BLK_B, F_SUB_HDR, B_SUB),
    ]
    for r, lbl, fnt, fl, brd in cf_rows:
        set_cell(ws_cf, r, 1, lbl, font=fnt, fill=fl, border=brd, align=AL_L)

    add_section_hdr(ws_cf, 13, 11, "INVESTING ACTIVITIES")
    cf_inv_rows = [
        (14, "  CapEx (Purchases of PP&E) as % of Revenue", FONT_BLK_I, None, B_GRID),
        (15, "Purchases of Property & Equipment (CapEx)", FONT_BLK, None, B_GRID),
        (16, "Net (Purchases) / Sales of Marketable Securities", FONT_BLK, None, B_GRID),
        (17, "Non-Marketable Equity Investments, M&A & Other Investing", FONT_BLK, None, B_GRID),
        (18, "Cash Flow from Investing Activities (CFI)", FONT_BLK_B, F_SUB_HDR, B_SUB),
    ]
    for r, lbl, fnt, fl, brd in cf_inv_rows:
        set_cell(ws_cf, r, 1, lbl, font=fnt, fill=fl, border=brd, align=AL_L)

    add_section_hdr(ws_cf, 20, 11, "FINANCING ACTIVITIES & CASH ROLL-FORWARD")
    cf_fin_rows = [
        (21, "Proceeds from / (Repayment of) Debt, net", FONT_BLK, None, B_GRID),
        (22, "Issuance of 6.50% Mandatory Convertible Preferred Stock", FONT_BLK, None, B_GRID),
        (23, "Issuance of Common Stock (Forward Equity Settlement)", FONT_BLK, None, B_GRID),
        (24, "Repurchases of Class A Common Stock", FONT_BLK, None, B_GRID),
        (25, "Cash Dividends Paid (Common & Preferred)", FONT_BLK, None, B_GRID),
        (26, "Net Share Settlement Taxes, Finance Leases & Other Financing", FONT_BLK, None, B_GRID),
        (27, "Cash Flow from Financing Activities (CFF)", FONT_BLK_B, F_SUB_HDR, B_SUB),
        (29, "FX Impact & Restricted Cash Reconciliation", FONT_BLK, None, B_GRID),
        (30, "Net Change in Cash & Cash Equivalents", FONT_BLK_B, F_SUB_HDR, B_SUB),
        (31, "Beginning Cash & Cash Equivalents", FONT_BLK, None, B_GRID),
        (32, "Ending Cash & Cash Equivalents (Links to Balance Sheet)", FONT_BLK_B, F_TOTAL, B_TOTAL),
    ]
    for r, lbl, fnt, fl, brd in cf_fin_rows:
        set_cell(ws_cf, r, 1, lbl, font=fnt, fill=fl, border=brd, align=AL_L)

    add_section_hdr(ws_cf, 34, 11, "FREE CASH FLOW SUMMARY")
    set_cell(ws_cf, 35, 1, "Levered Free Cash Flow (CFO + CapEx)", font=FONT_BLK_B, fill=F_TOTAL, border=B_TOTAL, align=AL_L)
    set_cell(ws_cf, 36, 1, "  Levered FCF Margin %", font=FONT_BLK_B, align=AL_L)
    set_cell(ws_cf, 37, 1, "  Memo: Levered FCF less SBC (Owner Cash Flow)", font=FONT_BLK_I, align=AL_L)

    # Historical CF (FY22A-FY25A exact 10-K totals)
    # 2022A: CFO 50,475 (NI 23,200 + DA 8,686 + SBC 11,992 + OtherNC 4,500 + WC 2,097); CFI -28,970 (CapEx -31,186 + MktSec 4,200 + Oth -1,984);
    #        CFF -22,136 (Debt 9,921 + Pref 0 + Eq 0 + Buyb -27,956 + Div 0 + Tax/Oth -4,101); FX/RC -1,289 -> Net -1,920 (16,601 -> 14,681)
    # 2023A: CFO 71,113 (NI 39,098 + DA 11,178 + SBC 14,027 + OtherNC 2,974 + WC 3,836); CFI -24,495 (CapEx -27,045 + MktSec 3,202 + Oth -652);
    #        CFF -19,500 (Debt 8,455 + Buyb -19,774 + Div 0 + Tax/Oth -8,181); FX/RC 63 -> Net +27,181 (14,681 -> 41,862)
    # 2024A: CFO 91,328 (NI 62,360 + DA 15,498 + SBC 16,690 + OtherNC -4,268 + WC 1,048); CFI -47,150 (CapEx -37,256 + MktSec -9,753 + Oth -141);
    #        CFF -40,781 (Debt 10,432 + Buyb -30,125 + Div -5,072 + Tax/Oth -16,016); FX/RC -1,370 -> Net +2,027 (41,862 -> 43,889)
    # 2025A: CFO 115,800 (NI 60,458 + DA 18,616 + SBC 20,427 + OtherNC 17,184 + WC -885); CFI -102,003 (CapEx -69,691 + MktSec -10,055 + Oth -22,257);
    #        CFF -20,370 (Debt 29,906 + Buyb -26,248 + Div -5,324 + Tax/Oth -18,704); FX/RC -1,443 -> Net -8,016 (43,889 -> 35,873)
    cf_hist = {
        9:  [4500,  2974,  -4268, 17184],
        10: [2097,  3836,  1048,  -885],
        15: [-31186,-27045,-37256,-69691],
        16: [4200,  3202,  -9753, -10055],
        17: [-1984, -652,  -141,  -22257],
        21: [9921,  8455,  10432, 29906],
        22: [0,     0,     0,     0],
        23: [0,     0,     0,     0],
        24: [-27956,-19774,-30125,-26248],
        25: [0,     0,     -5072, -5324],
        26: [-4101, -8181, -16016,-18704],
        29: [-1289, 63,    -1370, -1443],
    }

    for idx in range(4):
        col = idx + 2
        col_l = get_column_letter(col)
        prev_l = get_column_letter(col - 1) if idx > 0 else None
        note = src_rev_notes[idx]
        set_cell(ws_cf, 6, col, f"='Income Statement'!{col_l}32", fmt=FMT_CURR, font=FONT_GRN)
        set_cell(ws_cf, 7, col, f"='Income Statement'!{col_l}20", fmt=FMT_CURR, font=FONT_GRN)
        set_cell(ws_cf, 8, col, f"='Income Statement'!{col_l}23", fmt=FMT_CURR, font=FONT_GRN)
        for r, vals in cf_hist.items():
            set_cell(ws_cf, r, col, vals[idx], fmt=FMT_CURR, font=FONT_BLUE, fill=F_INPUT, comment=note)
        set_cell(ws_cf, 14, col, f"=-{col_l}15/'Income Statement'!{col_l}5", fmt=FMT_PCT, font=FONT_BLK_I)
        set_cell(ws_cf, 11, col, f"=SUM({col_l}6:{col_l}10)", fmt=FMT_CURR, font=FONT_BLK_B, fill=F_SUB_HDR, border=B_SUB)
        set_cell(ws_cf, 18, col, f"=SUM({col_l}15:{col_l}17)", fmt=FMT_CURR, font=FONT_BLK_B, fill=F_SUB_HDR, border=B_SUB)
        set_cell(ws_cf, 27, col, f"=SUM({col_l}21:{col_l}26)", fmt=FMT_CURR, font=FONT_BLK_B, fill=F_SUB_HDR, border=B_SUB)
        set_cell(ws_cf, 30, col, f"={col_l}11+{col_l}18+{col_l}27+{col_l}29", fmt=FMT_CURR, font=FONT_BLK_B, fill=F_SUB_HDR, border=B_SUB)
        if idx == 0:
            set_cell(ws_cf, 31, col, 16601, fmt=FMT_CURR, font=FONT_BLUE, fill=F_INPUT, comment="FY2021 ending Cash & Equivalents ($16,601M per 10-K).")
        else:
            set_cell(ws_cf, 31, col, f"={prev_l}32", fmt=FMT_CURR, font=FONT_BLK)
        set_cell(ws_cf, 32, col, f"={col_l}31+{col_l}30", fmt=FMT_CURR, font=FONT_BLK_B, fill=F_TOTAL, border=B_TOTAL)
        set_cell(ws_cf, 35, col, f"={col_l}11+{col_l}15", fmt=FMT_CURR, font=FONT_BLK_B, fill=F_TOTAL, border=B_TOTAL)
        set_cell(ws_cf, 36, col, f"={col_l}35/'Income Statement'!{col_l}5", fmt=FMT_PCT, font=FONT_BLK_B)
        set_cell(ws_cf, 37, col, f"={col_l}35-{col_l}8", fmt=FMT_CURR, font=FONT_BLK_I)

    # Now build INTEGRATED FY2026E–FY2031E Balance Sheet + Cash Flow Statement (cols F..K, idx 4..9)
    # Key accounting design for 100.00% guaranteed BS Balance = 0.00 in EVERY scenario (Bear/Base/Bull):
    #   - Every BS non-cash line rolls cleanly via explicit formula or input
    #   - Every CF line links directly to the exact Δ in BS lines:
    #       * NI (IS!32) -> Retained Earnings += NI - Common/Pref Div - Buybacks
    #       * D&A (IS!20) -> Accum Depr -= D&A
    #       * SBC (IS!23) -> APIC += SBC + Forward Equity Issuance - Net Share Settlement Taxes
    #       * CapEx (CF!15) -> Gross PP&E -= CF!15 (since CF!15 is negative)
    #       * Marketable Securities (CF!16) -> BS MktSec -= CF!16
    #       * Non-Mkt Inv (CF!17) -> BS NonMkt -= CF!17
    #       * Debt Net Issuance (CF!21) -> BS Total Debt += CF!21
    #       * Preferred Issuance (CF!22) -> BS Preferred += CF!22 (converts into APIC in FY29E non-cash!)
    #       * Working Capital & Other Non-Cash (CF!10) = -ΔAR - ΔPrepaid - ΔROU - ΔOtherAsset + ΔAP + ΔOpLeaseC + ΔAccrued + ΔOpLeaseNC + ΔLTTaxOther
    #         (Note: ΔROU = ΔOpLeaseC + ΔOpLeaseNC cancels out cleanly; any Δ in Deferred Tax / Long-Term Tax / AG Accrual flows straight through CFO!)
    #   - Therefore: ΔCash (CF!30) === ΔLiabilities + ΔEquity - ΔNonCashAssets IDENTICALLY -> Balance Check = 0.00 in ALL cases!

    # Projection assumptions for FY2026E..FY2031E (idx 4..9, i.e., 6 columns)
    # idx=4 is FY2026E (anchored tightly on Q3 2026 actuals + Oct-Nov 2026 8-Ks + Q4 guidance)
    bs_proj_dso      = [35.0, 34.5, 34.0, 33.5, 33.0, 32.5]  # AR days
    bs_proj_prep_pct = [0.056, 0.052, 0.048, 0.045, 0.043, 0.041]
    bs_proj_dpo      = [135.0, 120.0, 105.0, 95.0, 90.0, 88.0] # AP elevated in 2026 due to server CapEx payables ($19.1B at Q3 26)
    bs_proj_accr_pct = [0.165, 0.145, 0.135, 0.128, 0.122, 0.118] # FY26E elevated by AG settlement current accrual
    bs_proj_lttax_chg= [9500, 1500, 1000, 500, 0, 0] # FY26E includes $8.3B non-current AG legal accrual!
    bs_proj_oth_a_chg= [14656, 1500, 1000, 500, 500, 500] # FY26E reflects Q3 2026 Other Assets jump to $23.1B (up +$14.7B from $8.4B)
    bs_proj_rou_chg  = [8000, 12000, 12000, 10000, 8000, 6000] # Uncommenced data center leases commencing 2026-2031 (matched by OpLease Liab)

    cf_mktsec_chg    = [-25508, 15000, 5000, 0, -10000, -15000] # FY26E MktSec jumped $45.7B -> $71.2B (Q3 26 actual = +$25.5B outflow)
    cf_nonmkt_chg    = [-5100, -2500, -2000, -1500, -1500, -1500] # FY26E Non-Mkt grew $27.5B -> $32.6B (+$5.1B)
    cf_debt_net      = [49625, 10000, -5000, -8000, -10000, -10000] # FY26E: $25B May + $15B Nov USD + $9.875B Nov EUR - discount = +$49,625M -> Total Debt $108,369M!
    cf_pref_iss      = [12500, 0, 0, 0, 0, 0]                       # Oct 29, 2026: $12,500M 6.50% Mandatory Convertible Preferred Stock!
    cf_eq_iss        = [0, 28750, 0, 0, 0, 0]                       # 46M Forward Class A shares settled by Nov 2027 at $625/sh = $28,750M!
    cf_buybacks      = [0, 0, 0, -35000, -60000, -80000]            # Buybacks paused FY26E-28E during AI CapEx peak, resume strongly FY29E+!
    cf_dividends     = [-5550, -6450, -6750, -7050, -6600, -6900]   # Common + Preferred cash dividends (incl. $812.5M/yr pref div FY27E-29E)
    cf_nss_tax       = [-17000, -15500, -14500, -14000, -13500, -13000] # Taxes paid on net share settlement of employee RSUs (reduces APIC)

    for idx in range(4, 10):
        p = idx - 4  # 0..5 (FY26E..FY31E)
        col = idx + 2
        col_l = get_column_letter(col)
        prev_l = get_column_letter(col - 1)

        # ---- Cash Flow Statement Drivers ----
        set_cell(ws_cf, 6, col, f"='Income Statement'!{col_l}32", fmt=FMT_CURR, font=FONT_GRN)
        set_cell(ws_cf, 7, col, f"='Income Statement'!{col_l}20", fmt=FMT_CURR, font=FONT_GRN)
        set_cell(ws_cf, 8, col, f"='Income Statement'!{col_l}23", fmt=FMT_CURR, font=FONT_GRN)
        set_cell(ws_cf, 9, col, 0, fmt=FMT_CURR, font=FONT_BLUE, fill=F_INPUT,
                 comment="[ASSUMPTION] Non-cash deferred tax/other accruals captured in Balance Sheet working capital & LT tax roll-forward.")

        # CapEx: FY26E = $136,000M PP&E (+ ~$4B finance leases = $140B midpoint of $135-145B guidance); FY27E-31E from Scenarios!
        if idx == 4:
            set_cell(ws_cf, 14, col, f"=-{col_l}15/'Income Statement'!{col_l}5", fmt=FMT_PCT, font=FONT_BLK_I)
            set_cell(ws_cf, 15, col, -136000, fmt=FMT_CURR, font=FONT_BLUE, fill=F_INPUT,
                     comment="FY2026E PP&E purchases of $136.0B (+ ~$4.0B finance lease principal = $140.0B midpoint of $135B–$145B Q3 2026 guidance).")
        else:
            scen_col = get_column_letter(idx - 5 + 2)
            set_cell(ws_cf, 14, col, f"=Scenarios!{scen_col}43", fmt=FMT_PCT, font=FONT_GRN)
            set_cell(ws_cf, 15, col, f"=-'Income Statement'!{col_l}5*{col_l}14", fmt=FMT_CURR, font=FONT_BLK)

        set_cell(ws_cf, 16, col, cf_mktsec_chg[p], fmt=FMT_CURR, font=FONT_BLUE, fill=F_INPUT,
                 comment="FY26E reflects Q3 2026 actual marketable securities build ($45.7B->$71.2B); FY27E-31E treasury liquidity management [ASSUMPTION].")
        set_cell(ws_cf, 17, col, cf_nonmkt_chg[p], fmt=FMT_CURR, font=FONT_BLUE, fill=F_INPUT,
                 comment="FY26E reflects Q3 2026 non-marketable equity investments ($27.5B->$32.6B); ongoing AI ecosystem investments [ASSUMPTION].")
        set_cell(ws_cf, 21, col, cf_debt_net[p], fmt=FMT_CURR, font=FONT_BLUE, fill=F_INPUT,
                 comment="FY26E: $25B May 2026 + $15B Nov 5 USD + $9.875B (€9B) Nov 12 EUR Notes (net); FY27E+ scheduled debt management [ASSUMPTION].")
        set_cell(ws_cf, 22, col, cf_pref_iss[p], fmt=FMT_CURR, font=FONT_BLUE, fill=F_INPUT,
                 comment="Oct 29, 2026 closing of $12,500M 6.50% Series A Mandatory Convertible Preferred Stock (Form 8-K filed 2026-10-29).")
        set_cell(ws_cf, 23, col, cf_eq_iss[p], fmt=FMT_CURR, font=FONT_BLUE, fill=F_INPUT,
                 comment="Oct 26 / Nov 5, 2026 Forward Sale Agreements for 46M Class A shares at $625/sh ($28.75B gross), settling by Nov 19, 2027 [ASSUMPTION].")
        set_cell(ws_cf, 24, col, cf_buybacks[p], fmt=FMT_CURR, font=FONT_BLUE, fill=F_INPUT,
                 comment="Buybacks paused FY26E-28E during peak AI CapEx; resume FY29E+ as FCF inflects above $60B+ [ASSUMPTION].")
        set_cell(ws_cf, 25, col, cf_dividends[p], fmt=FMT_CURR, font=FONT_BLUE, fill=F_INPUT,
                 comment="Quarterly common dividend (~$5.4B/yr growing ~5%/yr) + $812.5M/yr preferred dividend through FY29E conversion [ASSUMPTION].")
        set_cell(ws_cf, 26, col, cf_nss_tax[p], fmt=FMT_CURR, font=FONT_BLUE, fill=F_INPUT,
                 comment="Cash taxes paid on net share settlement of employee RSUs (reduces APIC; $12.77B in 9M 2026 per Q3 10-Q) [ASSUMPTION].")
        set_cell(ws_cf, 29, col, 0, fmt=FMT_CURR, font=FONT_BLUE, fill=F_INPUT, comment="[ASSUMPTION] Zero FX cash translation forecast.")

        # ---- Balance Sheet Roll-Forwards (FY26E-FY31E) ----
        # Cash linked directly to CF Ending Cash!
        set_cell(ws_bs, 6, col, f"='Cash Flow Statement'!{col_l}32", fmt=FMT_CURR, font=FONT_GRN_B)
        set_cell(ws_bs, 7, col, f"={prev_l}7-'Cash Flow Statement'!{col_l}16", fmt=FMT_CURR, font=FONT_BLK)
        set_cell(ws_bs, 8, col, f"='Income Statement'!{col_l}5*{bs_proj_dso[p]}/365", fmt=FMT_CURR, font=FONT_BLK)
        set_cell(ws_bs, 9, col, f"='Income Statement'!{col_l}5*{bs_proj_prep_pct[p]}", fmt=FMT_CURR, font=FONT_BLK)
        set_cell(ws_bs, 11, col, f"={prev_l}11-'Cash Flow Statement'!{col_l}17", fmt=FMT_CURR, font=FONT_BLK)
        set_cell(ws_bs, 12, col, f"={prev_l}12-'Cash Flow Statement'!{col_l}15", fmt=FMT_CURR, font=FONT_BLK)
        set_cell(ws_bs, 13, col, f"={prev_l}13-'Income Statement'!{col_l}20", fmt=FMT_CURR, font=FONT_BLK)
        set_cell(ws_bs, 15, col, f"={prev_l}15+{bs_proj_rou_chg[p]}", fmt=FMT_CURR, font=FONT_BLK)
        set_cell(ws_bs, 16, col, f"={prev_l}16", fmt=FMT_CURR, font=FONT_BLK)
        set_cell(ws_bs, 17, col, f"={prev_l}17+{bs_proj_oth_a_chg[p]}", fmt=FMT_CURR, font=FONT_BLK)

        set_cell(ws_bs, 20, col, f"='Income Statement'!{col_l}7*{bs_proj_dpo[p]}/365", fmt=FMT_CURR, font=FONT_BLK)
        set_cell(ws_bs, 21, col, f"={prev_l}21+{int(bs_proj_rou_chg[p]*0.12)}", fmt=FMT_CURR, font=FONT_BLK)
        # Current Debt: $2,747M at FY26E (exact Q3 2026 10-Q), $3,500M thereafter
        st_debt = 2747 if idx == 4 else 3500
        set_cell(ws_bs, 22, col, st_debt, fmt=FMT_CURR, font=FONT_BLUE, fill=F_INPUT,
                 comment="Current maturities of senior notes ($2,747M per Q3 2026 10-Q; $3.5B scheduled annual maturities FY27E+ [ASSUMPTION]).")
        set_cell(ws_bs, 23, col, f"='Income Statement'!{col_l}5*{bs_proj_accr_pct[p]}", fmt=FMT_CURR, font=FONT_BLK)
        # LT Debt = Prior Total Debt + CF Debt Net Issuance - Current Debt
        set_cell(ws_bs, 25, col, f"=({prev_l}22+{prev_l}25)+'Cash Flow Statement'!{col_l}21-{col_l}22", fmt=FMT_CURR, font=FONT_BLK)
        set_cell(ws_bs, 26, col, f"={prev_l}26+{bs_proj_rou_chg[p] - int(bs_proj_rou_chg[p]*0.12)}", fmt=FMT_CURR, font=FONT_BLK)
        set_cell(ws_bs, 27, col, f"={prev_l}27+{bs_proj_lttax_chg[p]}", fmt=FMT_CURR, font=FONT_BLK)

        # Equity roll-forward:
        # Preferred Stock: $12,500M issued FY26E; mandatorily converts to Common APIC at end of FY29E (3-year term Nov 2026 -> Nov 2029)!
        if idx == 7:  # FY2029E mandatory conversion!
            set_cell(ws_bs, 30, col, 0, fmt=FMT_CURR, font=FONT_BLUE, fill=F_INPUT,
                     comment="Mandatory conversion of $12.5B 6.50% Series A Preferred Stock into common equity at 3-year maturity (Nov 2029).")
            set_cell(ws_bs, 31, col, f"={prev_l}31+{prev_l}30+'Income Statement'!{col_l}23+'Cash Flow Statement'!{col_l}23+'Cash Flow Statement'!{col_l}26",
                     fmt=FMT_CURR, font=FONT_BLK)
        else:
            set_cell(ws_bs, 30, col, f"={prev_l}30+'Cash Flow Statement'!{col_l}22", fmt=FMT_CURR, font=FONT_BLK)
            set_cell(ws_bs, 31, col, f"={prev_l}31+'Income Statement'!{col_l}23+'Cash Flow Statement'!{col_l}23+'Cash Flow Statement'!{col_l}26",
                     fmt=FMT_CURR, font=FONT_BLK)
        set_cell(ws_bs, 32, col, f"={prev_l}32+'Income Statement'!{col_l}32+'Cash Flow Statement'!{col_l}24+'Cash Flow Statement'!{col_l}25",
                 fmt=FMT_CURR, font=FONT_BLK)
        set_cell(ws_bs, 33, col, f"={prev_l}33", fmt=FMT_CURR, font=FONT_BLK)

        # Now link CF Working Capital & Other Operating Assets/Liabilities (Row 10) directly to BS deltas!
        # ΔOperating WC = -(ΔAR + ΔPrepaid + ΔROU + ΔOtherAssets) + (ΔAP + ΔOpLeaseC + ΔAccrued + ΔOpLeaseNC + ΔLTTaxOther)
        wc_formula = (
            f"=-('Balance Sheet'!{col_l}8-'Balance Sheet'!{prev_l}8)"
            f"-('Balance Sheet'!{col_l}9-'Balance Sheet'!{prev_l}9)"
            f"-('Balance Sheet'!{col_l}15-'Balance Sheet'!{prev_l}15)"
            f"-('Balance Sheet'!{col_l}17-'Balance Sheet'!{prev_l}17)"
            f"+('Balance Sheet'!{col_l}20-'Balance Sheet'!{prev_l}20)"
            f"+('Balance Sheet'!{col_l}21-'Balance Sheet'!{prev_l}21)"
            f"+('Balance Sheet'!{col_l}23-'Balance Sheet'!{prev_l}23)"
            f"+('Balance Sheet'!{col_l}26-'Balance Sheet'!{prev_l}26)"
            f"+('Balance Sheet'!{col_l}27-'Balance Sheet'!{prev_l}27)"
        )
        set_cell(ws_cf, 10, col, wc_formula, fmt=FMT_CURR, font=FONT_GRN)

        # Complete CF totals
        set_cell(ws_cf, 11, col, f"=SUM({col_l}6:{col_l}10)", fmt=FMT_CURR, font=FONT_BLK_B, fill=F_SUB_HDR, border=B_SUB)
        set_cell(ws_cf, 18, col, f"=SUM({col_l}15:{col_l}17)", fmt=FMT_CURR, font=FONT_BLK_B, fill=F_SUB_HDR, border=B_SUB)
        set_cell(ws_cf, 27, col, f"=SUM({col_l}21:{col_l}26)", fmt=FMT_CURR, font=FONT_BLK_B, fill=F_SUB_HDR, border=B_SUB)
        set_cell(ws_cf, 30, col, f"={col_l}11+{col_l}18+{col_l}27+{col_l}29", fmt=FMT_CURR, font=FONT_BLK_B, fill=F_SUB_HDR, border=B_SUB)
        set_cell(ws_cf, 31, col, f"={prev_l}32", fmt=FMT_CURR, font=FONT_BLK)
        set_cell(ws_cf, 32, col, f"={col_l}31+{col_l}30", fmt=FMT_CURR, font=FONT_BLK_B, fill=F_TOTAL, border=B_TOTAL)
        set_cell(ws_cf, 35, col, f"={col_l}11+{col_l}15", fmt=FMT_CURR, font=FONT_BLK_B, fill=F_TOTAL, border=B_TOTAL)
        set_cell(ws_cf, 36, col, f"={col_l}35/'Income Statement'!{col_l}5", fmt=FMT_PCT, font=FONT_BLK_B)
        set_cell(ws_cf, 37, col, f"={col_l}35-{col_l}8", fmt=FMT_CURR, font=FONT_BLK_I)

    # Complete Balance Sheet totals & checks across ALL 10 years
    for idx in range(10):
        col = idx + 2
        col_l = get_column_letter(col)
        set_cell(ws_bs, 10, col, f"=SUM({col_l}6:{col_l}9)", fmt=FMT_CURR, font=FONT_BLK_B, fill=F_SUB_HDR, border=B_SUB)
        set_cell(ws_bs, 14, col, f"={col_l}12+{col_l}13", fmt=FMT_CURR, font=FONT_BLK_B, fill=F_SUB_HDR, border=B_SUB)
        set_cell(ws_bs, 18, col, f"={col_l}10+{col_l}11+{col_l}14+{col_l}15+{col_l}16+{col_l}17", fmt=FMT_CURR, font=FONT_BLK_B, fill=F_TOTAL, border=B_TOTAL)
        set_cell(ws_bs, 24, col, f"=SUM({col_l}20:{col_l}23)", fmt=FMT_CURR, font=FONT_BLK_B, fill=F_SUB_HDR, border=B_SUB)
        set_cell(ws_bs, 28, col, f"={col_l}24+SUM({col_l}25:{col_l}27)", fmt=FMT_CURR, font=FONT_BLK_B, fill=F_SUB_HDR, border=B_SUB)
        set_cell(ws_bs, 34, col, f"=SUM({col_l}30:{col_l}33)", fmt=FMT_CURR, font=FONT_BLK_B, fill=F_SUB_HDR, border=B_SUB)
        set_cell(ws_bs, 35, col, f"={col_l}28+{col_l}34", fmt=FMT_CURR, font=FONT_BLK_B, fill=F_TOTAL, border=B_TOTAL)
        set_cell(ws_bs, 36, col, f"={col_l}18-{col_l}35", fmt=FMT_CURR2, font=FONT_BLK_B, fill=F_TOTAL, border=B_TOTAL)
        set_cell(ws_bs, 38, col, f"={col_l}6+{col_l}7", fmt=FMT_CURR, font=FONT_BLK_B)
        set_cell(ws_bs, 39, col, f"={col_l}22+{col_l}25", fmt=FMT_CURR, font=FONT_BLK_B)
        set_cell(ws_bs, 40, col, f"={col_l}39-{col_l}38", fmt=FMT_CURR, font=FONT_BLK_B)
        set_cell(ws_bs, 41, col, f"={col_l}8/'Income Statement'!{col_l}5*365", fmt=FMT_DEC1, font=FONT_BLK_I)
        set_cell(ws_bs, 42, col, f"={col_l}20/'Income Statement'!{col_l}7*365", fmt=FMT_DEC1, font=FONT_BLK_I)

    # Link Scenarios Section 4 Output Summary (rows 47-53) live to IS/CF!
    scen_out_specs = [
        (47, "Consolidated Revenue ($M)", "'Income Statement'!{c}5", FMT_CURR, "cagr"),
        (48, "GAAP EBIT ($M)", "'Income Statement'!{c}18", FMT_CURR, "cagr"),
        (49, "GAAP EBIT Margin (%)", "'Income Statement'!{c}19", FMT_PCT, "avg"),
        (50, "GAAP EBITDA ($M)", "'Income Statement'!{c}21", FMT_CURR, "cagr"),
        (51, "GAAP Net Income ($M)", "'Income Statement'!{c}32", FMT_CURR, "cagr"),
        (52, "Diluted EPS ($)", "'Income Statement'!{c}39", FMT_CURR2, "cagr"),
        (53, "Levered Free Cash Flow ($M)", "'Cash Flow Statement'!{c}35", FMT_CURR, "sum5"),
    ]
    for r, lbl, tmpl, fmt, agg in scen_out_specs:
        set_cell(ws_scen, r, 1, lbl, font=FONT_BLK_B, align=AL_L)
        # Cols B..G map to FY2026E..FY2031E (cols F..K on IS/CF)
        for j, yr_col in enumerate(["F", "G", "H", "I", "J", "K"]):
            set_cell(ws_scen, r, 2 + j, "=" + tmpl.format(c=yr_col), fmt=fmt, font=FONT_GRN)
        if agg == "cagr":
            set_cell(ws_scen, r, 8, f"=(G{r}/B{r})^(1/5)-1", fmt=FMT_PCT, font=FONT_BLK_B, fill=F_SUB_HDR)
        elif agg == "avg":
            set_cell(ws_scen, r, 8, f"=AVERAGE(C{r}:G{r})", fmt=FMT_PCT, font=FONT_BLK_B, fill=F_SUB_HDR)
        else:
            set_cell(ws_scen, r, 8, f"=SUM(C{r}:G{r})", fmt=FMT_CURR, font=FONT_BLK_B, fill=F_SUB_HDR)

    # =========================================================================
    # TAB 6: WACC (3-Tranche Gross Capitalization E + D + P)
    # =========================================================================
    add_banner(
        ws_wacc, 5,
        "META PLATFORMS, INC. (NASDAQ: META) — WEIGHTED AVERAGE COST OF CAPITAL (WACC)",
        "DRAFT — FOR INTERNAL ANALYST REVIEW ONLY | Gross-Capitalization Basis (E + D + P) | Market Data as of 2026-11-27"
    )
    add_col_headers(ws_wacc, 4, ["WACC Component", "Value", "Units", "Source / Methodology", "Notes"])

    # Section 1: Capital Structure (Gross Basis E + D + P)
    add_section_hdr(ws_wacc, 5, 5, "1. PRO FORMA CAPITAL STRUCTURE (GROSS BASIS: E + D + P)")
    set_cell(ws_wacc, 6, 1, "Current Share Price (2026-11-27 Close)", font=FONT_BLK, align=AL_L)
    set_cell(ws_wacc, 6, 2, 628.96, fmt=FMT_CURR2, font=FONT_BLUE, fill=F_INPUT, comment="Source: Yahoo Finance closing price as of 2026-11-27.")
    set_cell(ws_wacc, 6, 3, "$ / share", font=FONT_BLK_I, align=AL_C)
    set_cell(ws_wacc, 6, 4, "Yahoo Finance (2026-11-27)", font=FONT_BLK_I, align=AL_L)
    set_cell(ws_wacc, 6, 5, "NASDAQ: META closing price", font=FONT_BLK_I, align=AL_L)

    set_cell(ws_wacc, 7, 1, "Fully Diluted Shares Outstanding", font=FONT_BLK, align=AL_L)
    set_cell(ws_wacc, 7, 2, "='Income Statement'!F37", fmt=FMT_DEC1, font=FONT_GRN)
    set_cell(ws_wacc, 7, 3, "Millions", font=FONT_BLK_I, align=AL_C)
    set_cell(ws_wacc, 7, 4, "Q3 2026 Form 10-Q (filed 2026-10-22)", font=FONT_BLK_I, align=AL_L)
    set_cell(ws_wacc, 7, 5, "Q3 2026 GAAP diluted shares (2,556.2M basic + TSM RSUs)", font=FONT_BLK_I, align=AL_L)

    set_cell(ws_wacc, 8, 1, "Market Value of Equity (E)", font=FONT_BLK_B, fill=F_SUB_HDR, align=AL_L)
    set_cell(ws_wacc, 8, 2, "=B6*B7", fmt=FMT_CURR, font=FONT_BLK_B, fill=F_SUB_HDR)
    set_cell(ws_wacc, 8, 3, "$M", font=FONT_BLK_I, align=AL_C)
    set_cell(ws_wacc, 8, 4, "Price × Diluted Shares", font=FONT_BLK_I, align=AL_L)
    set_cell(ws_wacc, 8, 5, "Equity market capitalization", font=FONT_BLK_I, align=AL_L)

    set_cell(ws_wacc, 9, 1, "Total Gross Debt (D) — Pro Forma FY2026E", font=FONT_BLK, align=AL_L)
    set_cell(ws_wacc, 9, 2, "='Balance Sheet'!F39", fmt=FMT_CURR, font=FONT_GRN)
    set_cell(ws_wacc, 9, 3, "$M", font=FONT_BLK_I, align=AL_C)
    set_cell(ws_wacc, 9, 4, "Q3 2026 10-Q + Nov 5/12 2026 8-Ks", font=FONT_BLK_I, align=AL_L)
    set_cell(ws_wacc, 9, 5, "$83.7B Q3 debt + $15.0B USD + €9.0B ($9.87B) EUR notes", font=FONT_BLK_I, align=AL_L)

    set_cell(ws_wacc, 10, 1, "Preferred Stock (P) — 6.50% Series A Mandatory Conv.", font=FONT_BLK, align=AL_L)
    set_cell(ws_wacc, 10, 2, "='Balance Sheet'!F30", fmt=FMT_CURR, font=FONT_GRN)
    set_cell(ws_wacc, 10, 3, "$M", font=FONT_BLK_I, align=AL_C)
    set_cell(ws_wacc, 10, 4, "Form 8-K (filed 2026-10-29)", font=FONT_BLK_I, align=AL_L)
    set_cell(ws_wacc, 10, 5, "250M depositary shares × $50 liquidation preference", font=FONT_BLK_I, align=AL_L)

    set_cell(ws_wacc, 11, 1, "Total Gross Capitalization (V = E + D + P)", font=FONT_BLK_B, fill=F_TOTAL, border=B_TOTAL, align=AL_L)
    set_cell(ws_wacc, 11, 2, "=B8+B9+B10", fmt=FMT_CURR, font=FONT_BLK_B, fill=F_TOTAL, border=B_TOTAL)
    set_cell(ws_wacc, 11, 3, "$M", font=FONT_BLK_I, align=AL_C)
    set_cell(ws_wacc, 11, 4, "Gross capitalization basis (excludes NCI)", font=FONT_BLK_I, align=AL_L)
    set_cell(ws_wacc, 11, 5, "Ensures all weights strictly in [0%, 100%]", font=FONT_BLK_I, align=AL_L)

    set_cell(ws_wacc, 12, 1, "Equity Weight (E / V)", font=FONT_BLK, align=AL_L)
    set_cell(ws_wacc, 12, 2, "=B8/B11", fmt=FMT_PCT2, font=FONT_BLK)
    set_cell(ws_wacc, 12, 3, "%", font=FONT_BLK_I, align=AL_C)
    set_cell(ws_wacc, 12, 4, "E / (E + D + P)", font=FONT_BLK_I, align=AL_L)
    set_cell(ws_wacc, 12, 5, "Bounded 0%–100%", font=FONT_BLK_I, align=AL_L)

    set_cell(ws_wacc, 13, 1, "Debt Weight (D / V)", font=FONT_BLK, align=AL_L)
    set_cell(ws_wacc, 13, 2, "=B9/B11", fmt=FMT_PCT2, font=FONT_BLK)
    set_cell(ws_wacc, 13, 3, "%", font=FONT_BLK_I, align=AL_C)
    set_cell(ws_wacc, 13, 4, "D / (E + D + P)", font=FONT_BLK_I, align=AL_L)
    set_cell(ws_wacc, 13, 5, "Gross debt weight (>= 0%)", font=FONT_BLK_I, align=AL_L)

    set_cell(ws_wacc, 14, 1, "Preferred Weight (P / V)", font=FONT_BLK, align=AL_L)
    set_cell(ws_wacc, 14, 2, "=B10/B11", fmt=FMT_PCT2, font=FONT_BLK)
    set_cell(ws_wacc, 14, 3, "%", font=FONT_BLK_I, align=AL_C)
    set_cell(ws_wacc, 14, 4, "P / (E + D + P)", font=FONT_BLK_I, align=AL_L)
    set_cell(ws_wacc, 14, 5, "Series A mandatory convertible preferred", font=FONT_BLK_I, align=AL_L)

    set_cell(ws_wacc, 15, 1, "Capital Structure Weight Check (= 100.00%)", font=FONT_BLK_B, fill=F_SUB_HDR, align=AL_L)
    set_cell(ws_wacc, 15, 2, "=SUM(B12:B14)", fmt=FMT_PCT2, font=FONT_BLK_B, fill=F_SUB_HDR)
    set_cell(ws_wacc, 15, 3, "%", font=FONT_BLK_I, align=AL_C)
    set_cell(ws_wacc, 15, 4, "Must equal 100.00%", font=FONT_BLK_I, align=AL_L)
    set_cell(ws_wacc, 15, 5, "Verified", font=FONT_BLK_I, align=AL_L)

    # Section 2: Cost of Equity (CAPM)
    add_section_hdr(ws_wacc, 17, 5, "2. COST OF EQUITY (CAPM)")
    set_cell(ws_wacc, 18, 1, "Risk-Free Rate (10-Year U.S. Treasury ^TNX)", font=FONT_BLK, align=AL_L)
    set_cell(ws_wacc, 18, 2, 0.0494, fmt=FMT_PCT2, font=FONT_BLUE, fill=F_INPUT, comment="Source: Yahoo Finance ^TNX 10Y Treasury yield as of 2026-11-27 (4.936%).")
    set_cell(ws_wacc, 18, 3, "%", font=FONT_BLK_I, align=AL_C)
    set_cell(ws_wacc, 18, 4, "Yahoo Finance ^TNX (2026-11-27)", font=FONT_BLK_I, align=AL_L)
    set_cell(ws_wacc, 18, 5, "Exact yield 4.936%", font=FONT_BLK_I, align=AL_L)

    set_cell(ws_wacc, 19, 1, "Equity Beta (5-Year Monthly)", font=FONT_BLK, align=AL_L)
    set_cell(ws_wacc, 19, 2, 1.28, fmt=FMT_DEC2, font=FONT_BLUE, fill=F_INPUT, comment="Source: Yahoo Finance 5Y monthly beta for META as of 2026-11-27 (1.279).")
    set_cell(ws_wacc, 19, 3, "x", font=FONT_BLK_I, align=AL_C)
    set_cell(ws_wacc, 19, 4, "Yahoo Finance (2026-11-27)", font=FONT_BLK_I, align=AL_L)
    set_cell(ws_wacc, 19, 5, "Reflects mega-cap tech + AI CapEx cyclicality", font=FONT_BLK_I, align=AL_L)

    set_cell(ws_wacc, 20, 1, "Equity Risk Premium (ERP)", font=FONT_BLK, align=AL_L)
    set_cell(ws_wacc, 20, 2, 0.0500, fmt=FMT_PCT2, font=FONT_BLUE, fill=F_INPUT, comment="[ASSUMPTION] Institutional U.S. implied equity risk premium (5.00% standard benchmark).")
    set_cell(ws_wacc, 20, 3, "%", font=FONT_BLK_I, align=AL_C)
    set_cell(ws_wacc, 20, 4, "Damodaran / Institutional Benchmark [ASSUMPTION]", font=FONT_BLK_I, align=AL_L)
    set_cell(ws_wacc, 20, 5, "Standard 5.0%–5.5% U.S. ERP range", font=FONT_BLK_I, align=AL_L)

    set_cell(ws_wacc, 21, 1, "Cost of Equity (Ke)", font=FONT_BLK_B, fill=F_SUB_HDR, border=B_SUB, align=AL_L)
    set_cell(ws_wacc, 21, 2, "=B18+B19*B20", fmt=FMT_PCT2, font=FONT_BLK_B, fill=F_SUB_HDR, border=B_SUB)
    set_cell(ws_wacc, 21, 3, "%", font=FONT_BLK_I, align=AL_C)
    set_cell(ws_wacc, 21, 4, "Rf + Beta × ERP", font=FONT_BLK_I, align=AL_L)
    set_cell(ws_wacc, 21, 5, "CAPM Cost of Equity", font=FONT_BLK_I, align=AL_L)

    # Section 3: Cost of Debt & Preferred
    add_section_hdr(ws_wacc, 23, 5, "3. COST OF DEBT & PREFERRED STOCK")
    set_cell(ws_wacc, 24, 1, "Pre-Tax Cost of Debt (Kd)", font=FONT_BLK, align=AL_L)
    set_cell(ws_wacc, 24, 2, 0.0645, fmt=FMT_PCT2, font=FONT_BLUE, fill=F_INPUT, comment="Source: Nov 5, 2026 Form 8-K USD Senior Notes pricing (5.85%–7.50%, 10Y at 6.55%).")
    set_cell(ws_wacc, 24, 3, "%", font=FONT_BLK_I, align=AL_C)
    set_cell(ws_wacc, 24, 4, "Nov 5, 2026 Form 8-K (10Y USD Notes @ 6.55%)", font=FONT_BLK_I, align=AL_L)
    set_cell(ws_wacc, 24, 5, "Marginal 7–10Y senior unsecured debt yield", font=FONT_BLK_I, align=AL_L)

    set_cell(ws_wacc, 25, 1, "Marginal Statutory Tax Rate", font=FONT_BLK, align=AL_L)
    set_cell(ws_wacc, 25, 2, 0.2100, fmt=FMT_PCT2, font=FONT_BLUE, fill=F_INPUT, comment="U.S. federal statutory corporate tax rate (21.0%) applied to interest tax shield.")
    set_cell(ws_wacc, 25, 3, "%", font=FONT_BLK_I, align=AL_C)
    set_cell(ws_wacc, 25, 4, "U.S. Federal Statutory Rate", font=FONT_BLK_I, align=AL_L)
    set_cell(ws_wacc, 25, 5, "Applied to marginal debt interest shield", font=FONT_BLK_I, align=AL_L)

    set_cell(ws_wacc, 26, 1, "After-Tax Cost of Debt", font=FONT_BLK_B, fill=F_SUB_HDR, align=AL_L)
    set_cell(ws_wacc, 26, 2, "=B24*(1-B25)", fmt=FMT_PCT2, font=FONT_BLK_B, fill=F_SUB_HDR)
    set_cell(ws_wacc, 26, 3, "%", font=FONT_BLK_I, align=AL_C)
    set_cell(ws_wacc, 26, 4, "Pre-Tax Kd × (1 - Tax Rate)", font=FONT_BLK_I, align=AL_L)
    set_cell(ws_wacc, 26, 5, "Tax-adjusted cost of debt", font=FONT_BLK_I, align=AL_L)

    set_cell(ws_wacc, 27, 1, "Cost of Preferred Stock (Kp)", font=FONT_BLK, align=AL_L)
    set_cell(ws_wacc, 27, 2, 0.0650, fmt=FMT_PCT2, font=FONT_BLUE, fill=F_INPUT, comment="Source: Oct 29, 2026 Form 8-K — 6.50% Series A Mandatory Convertible Preferred dividend rate (non-tax-deductible).")
    set_cell(ws_wacc, 27, 3, "%", font=FONT_BLK_I, align=AL_C)
    set_cell(ws_wacc, 27, 4, "Oct 29, 2026 Form 8-K (METAM 6.50%)", font=FONT_BLK_I, align=AL_L)
    set_cell(ws_wacc, 27, 5, "Preferred dividends are non-tax-deductible", font=FONT_BLK_I, align=AL_L)

    # Section 4: WACC Summary
    add_section_hdr(ws_wacc, 29, 5, "4. WEIGHTED AVERAGE COST OF CAPITAL (WACC)")
    set_cell(ws_wacc, 30, 1, "Weighted Average Cost of Capital (WACC)", font=FONT_BLK_B, fill=F_TOTAL, border=B_TOTAL, align=AL_L)
    set_cell(ws_wacc, 30, 2, "=B12*B21+B13*B26+B14*B27", fmt=FMT_PCT2, font=FONT_BLK_B, fill=F_TOTAL, border=B_TOTAL)
    set_cell(ws_wacc, 30, 3, "%", font=FONT_BLK_I, align=AL_C)
    set_cell(ws_wacc, 30, 4, "(E/V × Ke) + (D/V × Kd*(1-t)) + (P/V × Kp)", font=FONT_BLK_I, align=AL_L)
    set_cell(ws_wacc, 30, 5, "Named Range: DCF_WACC", font=FONT_BLK_B, align=AL_L)
    add_defined_name(wb, "DCF_WACC", "WACC", "$B$30")

    # =========================================================================
    # TAB 7: DCF (Live Linked to Task 2 Statements + Scenarios!Case + WACC!DCF_WACC)
    # =========================================================================
    add_banner(
        ws_dcf, 8,
        "META PLATFORMS, INC. (NASDAQ: META) — DISCOUNTED CASH FLOW (DCF) VALUATION",
        "DRAFT — FOR INTERNAL ANALYST REVIEW ONLY | 5-Year Explicit Horizon (FY2027E–FY2031E) | Mid-Year UFCF & Perpetuity TV; End-of-Year Exit Multiple TV"
    )

    # Section 1: Valuation Parameters & Scenario Link (Rows 4-12)
    add_section_hdr(ws_dcf, 4, 8, "1. VALUATION PARAMETERS (LINKED TO SCENARIOS & WACC)")
    set_cell(ws_dcf, 5, 1, "Active Scenario (Linked to Scenarios!Case)", font=FONT_BLK_B, fill=F_SUB_HDR, align=AL_L)
    set_cell(ws_dcf, 5, 2, "=Scenarios!B5", fmt=FMT_INT, font=FONT_GRN_B, fill=F_TOTAL, align=AL_C)
    set_cell(ws_dcf, 5, 3, "=Scenarios!C5", font=FONT_GRN_B, fill=F_TOTAL, align=AL_C)

    set_cell(ws_dcf, 6, 1, "Weighted Average Cost of Capital (WACC)", font=FONT_BLK_B, align=AL_L)
    set_cell(ws_dcf, 6, 2, "=WACC!B30", fmt=FMT_PCT2, font=FONT_GRN_B, fill=F_SUB_HDR)
    ws_dcf.merge_cells("C6:H6")
    set_cell(ws_dcf, 6, 3, "Gross-capitalization 3-tranche WACC linked from WACC!B30 (DCF_WACC)", font=FONT_BLK_I, align=AL_L)

    set_cell(ws_dcf, 7, 1, "Terminal Growth Rate (Active g)", font=FONT_BLK_B, align=AL_L)
    set_cell(ws_dcf, 7, 2, "=E10", fmt=FMT_PCT2, font=FONT_BLK_B, fill=F_TOTAL)
    ws_dcf.merge_cells("C7:H7")
    set_cell(ws_dcf, 7, 3, "Active perpetuity growth rate (strictly < WACC and <= 3.50% long-term nominal GDP)", font=FONT_BLK_I, align=AL_L)

    set_cell(ws_dcf, 8, 1, "Exit EV / EBITDA Multiple (Active)", font=FONT_BLK_B, align=AL_L)
    set_cell(ws_dcf, 8, 2, "=E11", fmt=FMT_MULT, font=FONT_BLK_B, fill=F_TOTAL)
    ws_dcf.merge_cells("C8:H8")
    set_cell(ws_dcf, 8, 3, "Cross-checked against CapEx-adjusted peer trading multiples", font=FONT_BLK_I, align=AL_L)

    # Separate Scenario Terminal Parameter Block (Rows 9-11 — isolated from WACC Row 6!)
    set_cell(ws_dcf, 9, 1, "Scenario Terminal Parameters [ASSUMPTION]", font=FONT_HDR, fill=F_SUB_HDR, align=AL_L)
    set_cell(ws_dcf, 9, 2, "Bear Case", font=FONT_HDR, fill=F_SUB_HDR, align=AL_C)
    set_cell(ws_dcf, 9, 3, "Base Case", font=FONT_HDR, fill=F_SUB_HDR, align=AL_C)
    set_cell(ws_dcf, 9, 4, "Bull Case", font=FONT_HDR, fill=F_SUB_HDR, align=AL_C)
    set_cell(ws_dcf, 9, 5, "Active", font=FONT_HDR, fill=F_TOTAL, align=AL_C)

    set_cell(ws_dcf, 10, 1, "Terminal Growth Rate (g)", font=FONT_BLK_B, align=AL_L)
    set_cell(ws_dcf, 10, 2, 0.0250, fmt=FMT_PCT2, font=FONT_BLUE, fill=F_INPUT, comment="[ASSUMPTION] Bear terminal growth 2.50% (<= long-term nominal GDP).")
    set_cell(ws_dcf, 10, 3, 0.0325, fmt=FMT_PCT2, font=FONT_BLUE, fill=F_INPUT, comment="[ASSUMPTION] Base terminal growth 3.25% (<= long-term nominal GDP & Rf 4.94%).")
    set_cell(ws_dcf, 10, 4, 0.0350, fmt=FMT_PCT2, font=FONT_BLUE, fill=F_INPUT, comment="[ASSUMPTION] Bull terminal growth 3.50% (upper institutional bound <= Rf).")
    set_cell(ws_dcf, 10, 5, "=CHOOSE(INT(B5),B10,C10,D10)", fmt=FMT_PCT2, font=FONT_BLK_B, fill=F_TOTAL)

    set_cell(ws_dcf, 11, 1, "Exit EV / EBITDA Multiple", font=FONT_BLK_B, align=AL_L)
    set_cell(ws_dcf, 11, 2, 9.5,  fmt=FMT_MULT, font=FONT_BLUE, fill=F_INPUT, comment="[ASSUMPTION] Bear exit multiple 9.5x FY31E EBITDA.")
    set_cell(ws_dcf, 11, 3, 11.0, fmt=FMT_MULT, font=FONT_BLUE, fill=F_INPUT, comment="[ASSUMPTION] Base exit multiple 11.0x FY31E EBITDA (discount to 17.6x Mega-Cap LTM median).")
    set_cell(ws_dcf, 11, 4, 12.5, fmt=FMT_MULT, font=FONT_BLUE, fill=F_INPUT, comment="[ASSUMPTION] Bull exit multiple 12.5x FY31E EBITDA.")
    set_cell(ws_dcf, 11, 5, "=CHOOSE(INT(B5),B11,C11,D11)", fmt=FMT_MULT, font=FONT_BLK_B, fill=F_TOTAL)

    # Bind named ranges required by validate_dcf.py
    add_defined_name(wb, "TerminalGrowth_Bear", "DCF", "$B$10")
    add_defined_name(wb, "TerminalGrowth_Base", "DCF", "$C$10")
    add_defined_name(wb, "TerminalGrowth_Bull", "DCF", "$D$10")
    add_defined_name(wb, "TerminalGrowth",      "DCF", "$B$7")

    # Section 2: Unlevered Free Cash Flow (UFCF) Build — FY2027E to FY2031E (Rows 13-27)
    add_section_hdr(ws_dcf, 13, 8, "2. UNLEVERED FREE CASH FLOW (UFCF) PROJECTIONS (FY2027E–FY2031E) — LIVE LINKS FROM STATEMENTS")
    add_col_headers(ws_dcf, 14, ["UFCF Build ($M)", "FY2026E Base", "FY2027E", "FY2028E", "FY2029E", "FY2030E", "FY2031E", "5Y Sum / CAGR"])

    dcf_ufcf_labels = [
        (15, "Total Revenue", FONT_BLK_B, F_SUB_HDR, B_SUB),
        (16, "GAAP Operating Income (EBIT — SBC Expensed)", FONT_BLK_B, None, B_GRID),
        (17, "  Effective Cash Tax Rate (%)", FONT_BLK_I, None, B_GRID),
        (18, "Less: Cash Taxes on EBIT", FONT_BLK, None, B_GRID),
        (19, "NOPAT (Unlevered Operating Profit After Tax)", FONT_BLK_B, F_SUB_HDR, B_SUB),
        (20, "Plus: Depreciation & Amortization (D&A)", FONT_BLK, None, B_GRID),
        (21, "Less: Capital Expenditures (Purchases of PP&E)", FONT_BLK, None, B_GRID),
        (22, "Less: Increase in Net Working Capital (Operating WC Δ)", FONT_BLK, None, B_GRID),
        (23, "Unlevered Free Cash Flow (UFCF)", FONT_BLK_B, F_TOTAL, B_TOTAL),
        (24, "  Memo: GAAP EBITDA (EBIT + D&A)", FONT_BLK_B, None, B_GRID),
        (25, "Mid-Year Discount Period (t - 0.5)", FONT_BLK_I, None, B_GRID),
        (26, "Mid-Year Discount Factor (1 / (1 + WACC)^(t - 0.5))", FONT_BLK_I, None, B_GRID),
        (27, "Present Value of Explicit UFCF", FONT_BLK_B, F_SUB_HDR, B_SUB),
    ]
    for r, lbl, fnt, fl, brd in dcf_ufcf_labels:
        set_cell(ws_dcf, r, 1, lbl, font=fnt, fill=fl, border=brd, align=AL_L)

    # Col B = FY2026E (ref col F on IS/CF/BS); Cols C..G = FY2027E..FY2031E (ref cols G..K on IS/CF/BS)
    src_cols = ["F", "G", "H", "I", "J", "K"]
    for i, sc in enumerate(src_cols):
        col = i + 2  # B..G
        col_l = get_column_letter(col)
        set_cell(ws_dcf, 15, col, f"='Income Statement'!{sc}5", fmt=FMT_CURR, font=FONT_GRN_B, fill=F_SUB_HDR, border=B_SUB)
        set_cell(ws_dcf, 16, col, f"='Income Statement'!{sc}18", fmt=FMT_CURR, font=FONT_GRN_B)
        set_cell(ws_dcf, 17, col, f"='Income Statement'!{sc}31", fmt=FMT_PCT, font=FONT_GRN)
        set_cell(ws_dcf, 18, col, f"=-MAX(0,{col_l}16*{col_l}17)", fmt=FMT_CURR, font=FONT_BLK)
        set_cell(ws_dcf, 19, col, f"={col_l}16+{col_l}18", fmt=FMT_CURR, font=FONT_BLK_B, fill=F_SUB_HDR, border=B_SUB)
        set_cell(ws_dcf, 20, col, f"='Income Statement'!{sc}20", fmt=FMT_CURR, font=FONT_GRN)
        set_cell(ws_dcf, 21, col, f"='Cash Flow Statement'!{sc}15", fmt=FMT_CURR, font=FONT_GRN) # already negative
        prev_sc = get_column_letter(openpyxl.utils.column_index_from_string(sc) - 1)
        nwc_f = (
            f"=-('Balance Sheet'!{sc}8-'Balance Sheet'!{prev_sc}8)"
            f"-('Balance Sheet'!{sc}9-'Balance Sheet'!{prev_sc}9)"
            f"+('Balance Sheet'!{sc}20-'Balance Sheet'!{prev_sc}20)"
            f"+('Balance Sheet'!{sc}23-'Balance Sheet'!{prev_sc}23)"
        )
        set_cell(ws_dcf, 22, col, nwc_f, fmt=FMT_CURR, font=FONT_GRN)
        set_cell(ws_dcf, 23, col, f"={col_l}19+{col_l}20+{col_l}21+{col_l}22", fmt=FMT_CURR, font=FONT_BLK_B, fill=F_TOTAL, border=B_TOTAL)
        set_cell(ws_dcf, 24, col, f"='Income Statement'!{sc}21", fmt=FMT_CURR, font=FONT_GRN_B)

        if i == 0:
            set_cell(ws_dcf, 25, col, None, font=FONT_BLK_I)
            set_cell(ws_dcf, 26, col, None, font=FONT_BLK_I)
            set_cell(ws_dcf, 27, col, None, font=FONT_BLK_B, fill=F_SUB_HDR, border=B_SUB)
        else:
            t_mid = i - 0.5  # 0.5, 1.5, 2.5, 3.5, 4.5
            set_cell(ws_dcf, 25, col, t_mid, fmt=FMT_DEC1, font=FONT_BLUE, fill=F_INPUT, comment="Mid-year discounting convention (t - 0.5).")
            set_cell(ws_dcf, 26, col, f"=1/(1+$B$6)^{col_l}25", fmt="0.0000", font=FONT_BLK_I)
            set_cell(ws_dcf, 27, col, f"={col_l}23*{col_l}26", fmt=FMT_CURR, font=FONT_BLK_B, fill=F_SUB_HDR, border=B_SUB)

    # Column H (col 8) summaries for 5Y explicit period (C..G)
    set_cell(ws_dcf, 15, 8, "=(G15/B15)^(1/5)-1", fmt=FMT_PCT, font=FONT_BLK_B, fill=F_SUB_HDR)
    set_cell(ws_dcf, 16, 8, "=(G16/B16)^(1/5)-1", fmt=FMT_PCT, font=FONT_BLK_B)
    set_cell(ws_dcf, 23, 8, "=SUM(C23:G23)", fmt=FMT_CURR, font=FONT_BLK_B, fill=F_TOTAL, border=B_TOTAL)
    set_cell(ws_dcf, 24, 8, "=(G24/B24)^(1/5)-1", fmt=FMT_PCT, font=FONT_BLK_B)
    set_cell(ws_dcf, 27, 8, "=SUM(C27:G27)", fmt=FMT_CURR, font=FONT_BLK_B, fill=F_TOTAL, border=B_TOTAL)

    # Section 3: Terminal Value & Complete Enterprise-to-Equity Bridge (Rows 29-48)
    add_section_hdr(ws_dcf, 29, 8, "3. TERMINAL VALUE & COMPLETE ENTERPRISE-TO-EQUITY BRIDGE")
    add_col_headers(ws_dcf, 30, ["Valuation Bridge ($M except per-share)", "Perpetuity Growth Method", "Exit Multiple Method", "Notes / Discounting Convention", "", "", "", ""])
    ws_dcf.merge_cells("D30:H30")

    bridge_rows = [
        (31, "PV of Explicit 5-Year UFCFs (FY2027E–FY2031E)", "=H27", "=H27", FMT_CURR, FONT_BLK_B, F_SUB_HDR, "Mid-year discounted at t = 0.5, 1.5, 2.5, 3.5, 4.5"),
        (32, "Undiscounted Terminal Value (FY2031E)", "=G23*(1+$B$7)/($B$6-$B$7)", "=G24*$B$8", FMT_CURR, FONT_BLK, None, "Perp: UFCF_5*(1+g)/(WACC-g) | Exit: EBITDA_5 × Exit Multiple"),
        (33, "Terminal Value Discount Period (Years)", 4.5, 5.0, FMT_DEC1, FONT_BLUE, F_INPUT, "Perpetuity TV mid-year (N-0.5 = 4.5); Exit Multiple TV strictly end-of-year (N = 5.0)"),
        (34, "Present Value of Terminal Value", "=B32/(1+$B$6)^B33", "=C32/(1+$B$6)^C33", FMT_CURR, FONT_BLK_B, F_SUB_HDR, "Discounted consistently per DCF convention"),
        (35, "Implied Enterprise Value (EV)", "=B31+B34", "=C31+C34", FMT_CURR, FONT_BLK_B, F_TOTAL, "Sum of PV of Explicit UFCFs + PV of Terminal Value"),
        (36, "  Terminal Value as % of Enterprise Value", "=B34/B35", "=C34/C35", FMT_PCT, FONT_BLK_I, None, "Elevated TV % reflects near-term FY26–28 AI CapEx surge (disclosed, not assumption-tuned)"),
        (37, "  Implied Exit EV / FY2031E EBITDA (or Implied g)", "=B32/G24", "=(C32*$B$6-G23)/(C32+G23)", None, FONT_BLK_I, None, "Cross-check: Perpetuity implied exit multiple | Exit Multiple implied perpetual g"),
        (38, "Less: Total Gross Debt (Pro Forma FY2026E)", "=-'Balance Sheet'!F39", "=-'Balance Sheet'!F39", FMT_CURR, FONT_GRN, None, "Senior notes carrying value incl. Nov 2026 USD/EUR issues (ASC 842 op leases excluded)"),
        (39, "Less: Preferred Stock (6.50% Series A Mandatory Conv.)", "=-'Balance Sheet'!F30", "=-'Balance Sheet'!F30", FMT_CURR, FONT_GRN, None, "$12,500M liquidation preference (Oct 29, 2026 8-K)"),
        (40, "Less: Non-Controlling Interest (NCI)", 0, 0, FMT_CURR, FONT_BLUE, F_INPUT, "Zero NCI reported on Q3 2026 Form 10-Q Balance Sheet"),
        (41, "Plus: Cash & Marketable Securities (Pro Forma FY2026E)", "='Balance Sheet'!F38", "='Balance Sheet'!F38", FMT_CURR, FONT_GRN, None, "Pro forma year-end Cash + Marketable Securities"),
        (42, "Plus: Non-Operating Equity Investments", "='Balance Sheet'!F11", "='Balance Sheet'!F11", FMT_CURR, FONT_GRN, None, "Scale AI ($13.8B), Jio Platforms ($5.8B), Hyperion JV & other non-marketable equity"),
        (43, "Net Equity Bridge Adjustment (Cash + Inv - Debt - Pref)", "=SUM(B38:B42)", "=SUM(C38:C42)", FMT_CURR, FONT_BLK_B, F_SUB_HDR, "Total non-operating equity bridge adjustment"),
        (44, "Implied Equity Value", "=B35+B43", "=C35+C43", FMT_CURR, FONT_BLK_B, F_TOTAL, "EV + Net Equity Bridge Adjustment"),
        (45, "Fully Diluted Shares Outstanding (M)", "=WACC!B7", "=WACC!B7", FMT_DEC1, FONT_GRN, None, "Q3 2026 Form 10-Q diluted shares (2,573.0M)"),
        (46, "Implied Share Price ($)", "=B44/B45", "=C44/C45", FMT_CURR2, FONT_BLK_B, F_TOTAL, "Intrinsic DCF implied value per diluted share"),
        (47, "Current Share Price (2026-11-27)", "=WACC!B6", "=WACC!B6", FMT_CURR2, FONT_GRN, None, "NASDAQ: META closing price as of 2026-11-27"),
        (48, "Implied Upside / (Downside) %", "=(B46/B47)-1", "=(C46/C47)-1", FMT_PCT, FONT_BLK_B, F_SUB_HDR, "Implied return vs. current share price"),
    ]
    for r, lbl, fb, fc, fmt, fnt, fl, note in bridge_rows:
        brd = B_TOTAL if r in (35, 44, 46) else (B_SUB if r in (31, 34, 43) else B_GRID)
        set_cell(ws_dcf, r, 1, lbl, font=fnt, fill=fl, border=brd, align=AL_L)
        fmt_b = FMT_MULT if r == 37 else fmt
        fmt_c = FMT_PCT2 if r == 37 else fmt
        set_cell(ws_dcf, r, 2, fb, fmt=fmt_b, font=fnt, fill=fl, border=brd)
        set_cell(ws_dcf, r, 3, fc, fmt=fmt_c, font=fnt, fill=fl, border=brd)
        ws_dcf.merge_cells(start_row=r, start_column=4, end_row=r, end_column=8)
        set_cell(ws_dcf, r, 4, note, font=FONT_BLK_I, fill=F_WHITE, align=AL_L)

    # Named ranges for validator
    add_defined_name(wb, "PV_TerminalValue", "DCF", "$B$34")
    add_defined_name(wb, "EnterpriseValue",  "DCF", "$B$35")

    # Section 4: Inline 5x5 Live-Formula Sensitivity Tables (NO What-If Data Tables!)
    # Table A: WACC vs Terminal Growth Rate (Perpetuity Method) — Rows 50-57
    add_section_hdr(ws_dcf, 50, 8, "4. SENSITIVITY ANALYSIS — IMPLIED SHARE PRICE ($) (LIVE SUMPRODUCT FORMULAS)")
    set_cell(ws_dcf, 51, 1, "Table A: WACC vs. Terminal Growth Rate (Perpetuity Method)", font=FONT_BLK_B, fill=F_SUB_HDR, align=AL_L)
    ws_dcf.merge_cells("A51:G51")

    # Row 52: Corner header + 5 g values centered on $B$7 (±50bps, ±100bps) in cols B..F (cols 2..6)
    set_cell(ws_dcf, 52, 1, "WACC \\ Terminal Growth (g)", font=FONT_HDR, fill=F_SUB_HDR, border=B_HDR, align=AL_C)
    g_offsets = [-0.010, -0.005, 0.0, 0.005, 0.010]
    for j, off in enumerate(g_offsets):
        col = 2 + j
        f_g = f"=$B$7+{off}" if off > 0 else (f"=$B$7{off}" if off < 0 else "=$B$7")
        set_cell(ws_dcf, 52, col, f_g, fmt=FMT_PCT2, font=FONT_BLK_B, fill=F_TOTAL if off == 0 else F_SUB_HDR, border=B_HDR, align=AL_C)

    w_offsets = [-0.010, -0.005, 0.0, 0.005, 0.010]
    for i, woff in enumerate(w_offsets):
        r = 53 + i  # Rows 53..57 (Base row = 55)
        f_w = f"=$B$6+{woff}" if woff > 0 else (f"=$B$6{woff}" if woff < 0 else "=$B$6")
        set_cell(ws_dcf, r, 1, f_w, fmt=FMT_PCT2, font=FONT_BLK_B, fill=F_TOTAL if woff == 0 else F_SUB_HDR, border=B_GRID, align=AL_C)
        for j, goff in enumerate(g_offsets):
            col = 2 + j
            col_l = get_column_letter(col)
            sens_f = (
                f'=IF($A{r}<={col_l}$52,"NM",'
                f'(SUMPRODUCT($C$23:$G$23,1/(1+$A{r})^$C$25:$G$25)'
                f'+($G$23*(1+{col_l}$52)/($A{r}-{col_l}$52))/(1+$A{r})^$B$33'
                f'+$B$43)/$B$45)'
            )
            is_center = (woff == 0 and goff == 0)
            set_cell(ws_dcf, r, col, sens_f, fmt=FMT_CURR2,
                     font=FONT_BLK_B if is_center else FONT_BLK,
                     fill=F_TOTAL if is_center else F_WHITE, border=B_GRID, align=AL_R)

    # Table B: WACC vs Exit EV/EBITDA Multiple (Exit Multiple Method) — Rows 59-65
    set_cell(ws_dcf, 59, 1, "Table B: WACC vs. Exit EV / EBITDA Multiple (Exit Multiple Method — End-of-Year N=5.0)", font=FONT_BLK_B, fill=F_SUB_HDR, align=AL_L)
    ws_dcf.merge_cells("A59:G59")
    set_cell(ws_dcf, 60, 1, "WACC \\ Exit EV/EBITDA", font=FONT_HDR, fill=F_SUB_HDR, border=B_HDR, align=AL_C)
    m_offsets = [-2.0, -1.0, 0.0, 1.0, 2.0]
    for j, off in enumerate(m_offsets):
        col = 2 + j
        f_m = f"=$B$8+{off}" if off > 0 else (f"=$B$8{off}" if off < 0 else "=$B$8")
        set_cell(ws_dcf, 60, col, f_m, fmt=FMT_MULT, font=FONT_BLK_B, fill=F_TOTAL if off == 0 else F_SUB_HDR, border=B_HDR, align=AL_C)

    for i, woff in enumerate(w_offsets):
        r = 61 + i  # Rows 61..65 (Base row = 63)
        f_w = f"=$B$6+{woff}" if woff > 0 else (f"=$B$6{woff}" if woff < 0 else "=$B$6")
        set_cell(ws_dcf, r, 1, f_w, fmt=FMT_PCT2, font=FONT_BLK_B, fill=F_TOTAL if woff == 0 else F_SUB_HDR, border=B_GRID, align=AL_C)
        for j, moff in enumerate(m_offsets):
            col = 2 + j
            col_l = get_column_letter(col)
            sens_m = (
                f'=(SUMPRODUCT($C$23:$G$23,1/(1+$A{r})^$C$25:$G$25)'
                f'+($G$24*{col_l}$60)/(1+$A{r})^$C$33'
                f'+$C$43)/$C$45'
            )
            is_center = (woff == 0 and moff == 0)
            set_cell(ws_dcf, r, col, sens_m, fmt=FMT_CURR2,
                     font=FONT_BLK_B if is_center else FONT_BLK,
                     fill=F_TOTAL if is_center else F_WHITE, border=B_GRID, align=AL_R)

    # =========================================================================
    # TAB 8: COMPARABLE COMPANIES (8 Verified Public Peers as of 2026-11-27)
    # =========================================================================
    add_banner(
        ws_comp, 13,
        "META PLATFORMS, INC. (NASDAQ: META) — COMPARABLE COMPANY ANALYSIS",
        "DRAFT — FOR INTERNAL ANALYST REVIEW ONLY | Market Data: Yahoo Finance Close 2026-11-27 | $ in billions except share price & multiples"
    )
    add_col_headers(ws_comp, 4, [
        "Company", "Ticker", "Share Price ($)", "Market Cap ($B)", "Total Debt ($B)", "Cash & Sec ($B)",
        "Enterprise Value ($B)", "LTM Rev ($B)", "LTM EBITDA ($B)", "Rev Growth (%)", "EBITDA Margin (%)",
        "EV / LTM Rev", "EV / LTM EBITDA"
    ])
    # Wait: let's add Forward P/E too! Make it 14 columns (A..N)!
    ws_comp.unmerge_cells("A1:M1")
    ws_comp.unmerge_cells("A2:M2")
    add_banner(
        ws_comp, 14,
        "META PLATFORMS, INC. (NASDAQ: META) — COMPARABLE COMPANY ANALYSIS",
        "DRAFT — FOR INTERNAL ANALYST REVIEW ONLY | Market Data: Yahoo Finance Close 2026-11-27 | $ in billions except share price, EPS & multiples"
    )
    add_col_headers(ws_comp, 4, [
        "Company", "Ticker", "Price ($)", "Mkt Cap ($B)", "Gross Debt ($B)", "Cash ($B)",
        "EV ($B)", "LTM Rev ($B)", "LTM EBITDA ($B)", "Rev YoY %", "EBITDA Mgn",
        "EV / Rev", "EV / EBITDA", "Fwd P/E"
    ])

    # Verified Yahoo Finance 2026-11-27 peer data (8 peers: 5 Mega-Cap AI/Ad/Media + 3 Pure-Play Social)
    # (Name, Ticker, Price, MC_B, Debt_B, Cash_B, LTM_Rev_B, LTM_EBITDA_B, RevGr, FwdEPS)
    peers = [
        ("Alphabet Inc.",     "GOOGL", 274.96, 3380.4, 150.3, 265.1, 471.1, 185.5, 0.247, 15.30),
        ("Amazon.com, Inc.",  "AMZN",  254.12, 2747.8, 304.8, 114.2, 797.5, 183.7, 0.121, 10.93),
        ("Microsoft Corp.",   "MSFT",  492.85, 3660.0, 133.9,  64.5, 346.4, 205.7, 0.188, 24.23),
        ("Apple Inc.",        "AAPL",  358.54, 5210.4,  94.5,  56.7, 478.8, 171.5, 0.117, 10.57),
        ("Netflix, Inc.",     "NFLX",   60.93,  250.2,  17.5,   8.2,  49.7,  16.0, 0.118,  3.77),
        ("Reddit, Inc.",      "RDDT",   93.83,   18.1,   0.0,   3.0,   3.1,   0.9, 0.530,  9.10),
        ("Pinterest, Inc.",   "PINS",   20.32,   11.7,   1.2,   1.5,   4.7,   0.3, 0.119,  2.27),
        ("Snap Inc.",         "SNAP",    5.19,    9.0,   4.1,   2.8,   6.6,   0.2, 0.143,  0.79),
    ]
    peer_note = "Source: Yahoo Finance market close snapshot as of 2026-11-27."
    for idx, (nm, tk, px, mc, dbt, csh, rev, ebitda, rgr, feps) in enumerate(peers):
        r = 5 + idx  # Rows 5..12
        set_cell(ws_comp, r, 1, nm, font=FONT_BLK, align=AL_L)
        set_cell(ws_comp, r, 2, tk, font=FONT_BLK_B, align=AL_C)
        set_cell(ws_comp, r, 3, px, fmt=FMT_CURR2, font=FONT_BLUE, fill=F_INPUT, comment=peer_note)
        set_cell(ws_comp, r, 4, mc, fmt=FMT_DEC1, font=FONT_BLUE, fill=F_INPUT, comment=peer_note)
        set_cell(ws_comp, r, 5, dbt, fmt=FMT_DEC1, font=FONT_BLUE, fill=F_INPUT, comment=peer_note)
        set_cell(ws_comp, r, 6, csh, fmt=FMT_DEC1, font=FONT_BLUE, fill=F_INPUT, comment=peer_note)
        set_cell(ws_comp, r, 7, f"=D{r}+E{r}-F{r}", fmt=FMT_DEC1, font=FONT_BLK_B)
        set_cell(ws_comp, r, 8, rev, fmt=FMT_DEC1, font=FONT_BLUE, fill=F_INPUT, comment=peer_note)
        set_cell(ws_comp, r, 9, ebitda, fmt=FMT_DEC1, font=FONT_BLUE, fill=F_INPUT, comment=peer_note)
        set_cell(ws_comp, r, 10, rgr, fmt=FMT_PCT, font=FONT_BLUE, fill=F_INPUT, comment=peer_note)
        set_cell(ws_comp, r, 11, f"=IFERROR(I{r}/H{r},\"NM\")", fmt=FMT_PCT, font=FONT_BLK)
        set_cell(ws_comp, r, 12, f"=IFERROR(G{r}/H{r},\"NM\")", fmt=FMT_MULT, font=FONT_BLK)
        # Guard >35x sub-scale EBITDA outliers (SNAP 54x / PINS 38x) as "NM" so peer median isn't distorted by near-zero GAAP EBITDA
        set_cell(ws_comp, r, 13, f'=IF(OR(I{r}<=0,G{r}/I{r}>35),"NM",IFERROR(G{r}/I{r},"NM"))', fmt=FMT_MULT, font=FONT_BLK)
        set_cell(ws_comp, r, 14, f'=IFERROR(C{r}/{feps},"NM")', fmt=FMT_MULT, font=FONT_BLK)

    # Mandatory Peer Summary Statistics (Rows 14-18): Max, 75th Percentile, Median, 25th Percentile, Min
    stats_spec = [
        (14, "Peer Maximum",         "MAX"),
        (15, "Peer 75th Percentile", "PERCENTILE.INC_075"),
        (16, "Peer Median",          "MEDIAN"),
        (17, "Peer 25th Percentile", "PERCENTILE.INC_025"),
        (18, "Peer Minimum",         "MIN"),
    ]
    for r, lbl, fn in stats_spec:
        is_med = (fn == "MEDIAN")
        fl = F_TOTAL if is_med else F_INPUT
        fnt = FONT_BLK_B if is_med else FONT_BLK
        brd = B_TOTAL if is_med else B_GRID
        set_cell(ws_comp, r, 1, lbl, font=fnt, fill=fl, border=brd, align=AL_L)
        set_cell(ws_comp, r, 2, "", font=fnt, fill=fl, border=brd)
        for col in range(3, 15):
            cl = get_column_letter(col)
            if col in (3, 5, 6):
                set_cell(ws_comp, r, col, "", font=fnt, fill=fl, border=brd)
                continue
            rng = f"{cl}5:{cl}12"
            if fn == "PERCENTILE.INC_075":
                f_str = f'=IFERROR(PERCENTILE({rng},0.75),"NM")'
            elif fn == "PERCENTILE.INC_025":
                f_str = f'=IFERROR(PERCENTILE({rng},0.25),"NM")'
            else:
                f_str = f'=IFERROR({fn}({rng}),"NM")'
            fmt = FMT_DEC1 if col in (4, 7, 8, 9) else (FMT_PCT if col in (10, 11) else FMT_MULT)
            set_cell(ws_comp, r, col, f_str, fmt=fmt, font=fnt, fill=fl, border=brd)

    # Mega-Cap Tech / Digital Ad Core Sub-Group Median (Rows 5-9: GOOGL, AMZN, MSFT, AAPL, NFLX)
    set_cell(ws_comp, 19, 1, "Mega-Cap Peer Median (GOOGL/AMZN/MSFT/AAPL/NFLX)", font=FONT_BLK_B, fill=F_SUB_HDR, border=B_SUB, align=AL_L)
    set_cell(ws_comp, 19, 2, "CORE", font=FONT_BLK_B, fill=F_SUB_HDR, border=B_SUB, align=AL_C)
    for col in range(3, 15):
        cl = get_column_letter(col)
        if col in (3, 5, 6):
            set_cell(ws_comp, 19, col, "", font=FONT_BLK_B, fill=F_SUB_HDR, border=B_SUB)
            continue
        fmt = FMT_DEC1 if col in (4, 7, 8, 9) else (FMT_PCT if col in (10, 11) else FMT_MULT)
        set_cell(ws_comp, 19, col, f'=IFERROR(MEDIAN({cl}5:{cl}9),"NM")', fmt=fmt, font=FONT_BLK_B, fill=F_SUB_HDR, border=B_SUB)

    # META Benchmark Row (Row 21 — live linked from WACC / IS / BS!)
    set_cell(ws_comp, 21, 1, "Meta Platforms, Inc. (Pro Forma FY2026E / Current)", font=FONT_BLK_B, fill=F_TOTAL, border=B_TOTAL, align=AL_L)
    set_cell(ws_comp, 21, 2, "META", font=FONT_BLK_B, fill=F_TOTAL, border=B_TOTAL, align=AL_C)
    set_cell(ws_comp, 21, 3, "=WACC!B6", fmt=FMT_CURR2, font=FONT_GRN_B, fill=F_TOTAL, border=B_TOTAL)
    set_cell(ws_comp, 21, 4, "=WACC!B8/1000", fmt=FMT_DEC1, font=FONT_GRN_B, fill=F_TOTAL, border=B_TOTAL)
    set_cell(ws_comp, 21, 5, "=(WACC!B9+WACC!B10)/1000", fmt=FMT_DEC1, font=FONT_GRN_B, fill=F_TOTAL, border=B_TOTAL) # Gross Debt + Preferred
    set_cell(ws_comp, 21, 6, "='Balance Sheet'!F38/1000", fmt=FMT_DEC1, font=FONT_GRN_B, fill=F_TOTAL, border=B_TOTAL)
    set_cell(ws_comp, 21, 7, "=D21+E21-F21", fmt=FMT_DEC1, font=FONT_BLK_B, fill=F_TOTAL, border=B_TOTAL)
    set_cell(ws_comp, 21, 8, "='Income Statement'!F5/1000", fmt=FMT_DEC1, font=FONT_GRN_B, fill=F_TOTAL, border=B_TOTAL)
    set_cell(ws_comp, 21, 9, "='Income Statement'!F21/1000", fmt=FMT_DEC1, font=FONT_GRN_B, fill=F_TOTAL, border=B_TOTAL)
    set_cell(ws_comp, 21, 10, "='Income Statement'!F6", fmt=FMT_PCT, font=FONT_GRN_B, fill=F_TOTAL, border=B_TOTAL)
    set_cell(ws_comp, 21, 11, "=I21/H21", fmt=FMT_PCT, font=FONT_BLK_B, fill=F_TOTAL, border=B_TOTAL)
    set_cell(ws_comp, 21, 12, "=G21/H21", fmt=FMT_MULT, font=FONT_BLK_B, fill=F_TOTAL, border=B_TOTAL)
    set_cell(ws_comp, 21, 13, "=G21/I21", fmt=FMT_MULT, font=FONT_BLK_B, fill=F_TOTAL, border=B_TOTAL)
    set_cell(ws_comp, 21, 14, "=C21/'Income Statement'!G39", fmt=FMT_MULT, font=FONT_BLK_B, fill=F_TOTAL, border=B_TOTAL)

    # Section 2: Comps-Implied Valuation for META (Rows 23-29)
    add_section_hdr(ws_comp, 23, 14, "2. TRADING COMPS IMPLIED VALUATION FOR META PLATFORMS (FY2027E NTM METRICS)")
    add_col_headers(ws_comp, 24, [
        "Valuation Metric", "META FY27E Metric", "25th Pct / Low Mult", "Selected / Base Mult", "75th Pct / High Mult",
        "Low EV / Eq ($M)", "Base EV / Eq ($M)", "High EV / Eq ($M)", "Implied Low ($)", "Implied Base ($)", "Implied High ($)",
        "Rationale", "", ""
    ])
    ws_comp.merge_cells("L24:N24")

    # Row 25: NTM EV / EBITDA (FY2027E EBITDA = IS!G21)
    # Apply slight CapEx/governance discount to Mega-Cap peer median (17.7x): Low 10.5x, Base 12.5x, High 14.5x on NTM FY27E EBITDA (~$146B)
    # Wait: let's tie Low/Base/High transparently to peer quartiles or explicit CapEx-adjusted NTM multiple!
    # Look at FY27E EBITDA: ~$147B! At 12.5x EV/NTM EBITDA -> EV ~$1,838B + Net Bridge ~$12B = $1,850B / 2,573M = ~$719/sh!
    # And at 18.0x-20.0x NTM P/E on FY27E EPS (~$34-$35) -> ~$630-$700/sh!
    # Let's check exact Peer 25th/Median/75th of Forward P/E (Row 17/16/15 col N):
    # Peers Fwd P/E: GOOGL 18.0x, AMZN 23.3x, MSFT 20.3x, AAPL 33.9x, NFLX 16.2x, RDDT 10.3x, PINS 9.0x, SNAP 6.6x
    # All-8 Fwd P/E: 25th = ~10.0x, Median = ~17.1x, 75th = ~21.1x! Mega-Cap Median = 20.3x!
    # Let's use clean live peer-linked multiples with an explicit CapEx-adjusted EV/NTM EBITDA range (11.0x / 12.5x / 14.0x, noting 25%-30% discount to 17.7x LTM Mega-Cap median for 50% CapEx intensity!) AND live All-8 Peer Median / Mega-Cap P/E!
    set_cell(ws_comp, 25, 1, "EV / FY2027E (NTM) EBITDA", font=FONT_BLK_B, align=AL_L)
    set_cell(ws_comp, 25, 2, "='Income Statement'!G21", fmt=FMT_CURR, font=FONT_GRN)
    set_cell(ws_comp, 25, 3, 11.0, fmt=FMT_MULT, font=FONT_BLUE, fill=F_INPUT, comment="[ASSUMPTION] CapEx-adjusted NTM EV/EBITDA low multiple (~38% discount to 17.7x Mega-Cap LTM median).")
    set_cell(ws_comp, 25, 4, 12.5, fmt=FMT_MULT, font=FONT_BLUE, fill=F_INPUT, comment="[ASSUMPTION] CapEx-adjusted NTM EV/EBITDA base multiple (~29% discount to 17.7x Mega-Cap median reflecting 47.5% FY27E CapEx/Rev).")
    set_cell(ws_comp, 25, 5, 14.0, fmt=FMT_MULT, font=FONT_BLUE, fill=F_INPUT, comment="[ASSUMPTION] CapEx-adjusted NTM EV/EBITDA high multiple (~21% discount to Mega-Cap median).")
    set_cell(ws_comp, 25, 6, "=B25*C25+DCF!$B$43", fmt=FMT_CURR, font=FONT_BLK)
    set_cell(ws_comp, 25, 7, "=B25*D25+DCF!$B$43", fmt=FMT_CURR, font=FONT_BLK_B)
    set_cell(ws_comp, 25, 8, "=B25*E25+DCF!$B$43", fmt=FMT_CURR, font=FONT_BLK)
    set_cell(ws_comp, 25, 9,  "=F25/WACC!$B$7", fmt=FMT_CURR2, font=FONT_BLK)
    set_cell(ws_comp, 25, 10, "=G25/WACC!$B$7", fmt=FMT_CURR2, font=FONT_BLK_B, fill=F_TOTAL)
    set_cell(ws_comp, 25, 11, "=H25/WACC!$B$7", fmt=FMT_CURR2, font=FONT_BLK)
    ws_comp.merge_cells("L25:N25")
    set_cell(ws_comp, 25, 12, "Discounted vs 17.6x Mega-Cap median for heavy AI CapEx & D&A intensity", font=FONT_BLK_I, align=AL_L)

    # Row 26: Forward P/E (FY2027E Diluted EPS = IS!G39) — linked LIVE to Peer Median (N16) & Mega-Cap Median (N19) & 75th (N15)!
    set_cell(ws_comp, 26, 1, "Forward P/E (FY2027E Diluted EPS)", font=FONT_BLK_B, align=AL_L)
    set_cell(ws_comp, 26, 2, "='Income Statement'!G39", fmt=FMT_CURR2, font=FONT_GRN)
    set_cell(ws_comp, 26, 3, "=N16", fmt=FMT_MULT, font=FONT_BLK)  # All-8 Peer Median (~17.1x)
    set_cell(ws_comp, 26, 4, "=N19", fmt=FMT_MULT, font=FONT_BLK_B) # Mega-Cap Peer Median (~20.3x)
    set_cell(ws_comp, 26, 5, "=N15", fmt=FMT_MULT, font=FONT_BLK)  # 75th Percentile (~21.1x)
    set_cell(ws_comp, 26, 6, "=B26*C26*WACC!$B$7", fmt=FMT_CURR, font=FONT_BLK)
    set_cell(ws_comp, 26, 7, "=B26*D26*WACC!$B$7", fmt=FMT_CURR, font=FONT_BLK_B)
    set_cell(ws_comp, 26, 8, "=B26*E26*WACC!$B$7", fmt=FMT_CURR, font=FONT_BLK)
    set_cell(ws_comp, 26, 9,  "=B26*C26", fmt=FMT_CURR2, font=FONT_BLK)
    set_cell(ws_comp, 26, 10, "=B26*D26", fmt=FMT_CURR2, font=FONT_BLK_B, fill=F_TOTAL)
    set_cell(ws_comp, 26, 11, "=B26*E26", fmt=FMT_CURR2, font=FONT_BLK)
    ws_comp.merge_cells("L26:N26")
    set_cell(ws_comp, 26, 12, "Low = All-8 Median | Base = Mega-Cap Median (GOOGL/AMZN/MSFT/AAPL/NFLX) | High = 75th Pct", font=FONT_BLK_I, align=AL_L)

    # Row 27: EV / FY2027E Revenue (Cross-Check Only)
    set_cell(ws_comp, 27, 1, "EV / FY2027E Revenue (Cross-Check)", font=FONT_BLK, align=AL_L)
    set_cell(ws_comp, 27, 2, "='Income Statement'!G5", fmt=FMT_CURR, font=FONT_GRN)
    set_cell(ws_comp, 27, 3, "=L16", fmt=FMT_MULT, font=FONT_BLK) # All-8 Median (~5.1x)
    set_cell(ws_comp, 27, 4, "=L19", fmt=FMT_MULT, font=FONT_BLK) # Mega-Cap Median (~7.0x)
    set_cell(ws_comp, 27, 5, "=L15", fmt=FMT_MULT, font=FONT_BLK) # 75th Pct (~7.9x)
    set_cell(ws_comp, 27, 6, "=B27*C27+DCF!$B$43", fmt=FMT_CURR, font=FONT_BLK)
    set_cell(ws_comp, 27, 7, "=B27*D27+DCF!$B$43", fmt=FMT_CURR, font=FONT_BLK)
    set_cell(ws_comp, 27, 8, "=B27*E27+DCF!$B$43", fmt=FMT_CURR, font=FONT_BLK)
    set_cell(ws_comp, 27, 9,  "=F27/WACC!$B$7", fmt=FMT_CURR2, font=FONT_BLK)
    set_cell(ws_comp, 27, 10, "=G27/WACC!$B$7", fmt=FMT_CURR2, font=FONT_BLK)
    set_cell(ws_comp, 27, 11, "=H27/WACC!$B$7", fmt=FMT_CURR2, font=FONT_BLK)
    ws_comp.merge_cells("L27:N27")
    set_cell(ws_comp, 27, 12, "Cross-check only (does not penalize AI CapEx intensity)", font=FONT_BLK_I, align=AL_L)

    # =========================================================================
    # TAB 9: VALUATION SUMMARY & RATING RECONCILIATION
    # =========================================================================
    add_banner(
        ws_val, 8,
        "META PLATFORMS, INC. (NASDAQ: META) — VALUATION SUMMARY & 12-MONTH PRICE TARGET",
        "DRAFT — FOR INTERNAL ANALYST REVIEW ONLY (NOT INVESTMENT ADVICE) | Standardized Rating: Buy >= +15%, Hold -10% to +15%, Sell <= -10%"
    )

    add_section_hdr(ws_val, 4, 8, "1. MULTI-METHODOLOGY VALUATION RECONCILIATION & FOOTBALL FIELD INPUTS")
    add_col_headers(ws_val, 5, ["Valuation Methodology", "Low ($)", "Base ($)", "High ($)", "Weight", "Weighted Base ($)", "Implied Return", "Notes / Basis"])

    # Weighting: 30% DCF Perpetuity + 30% DCF Exit Multiple (60% Total DCF) + 20% Comps NTM EV/EBITDA + 20% Comps Fwd P/E (40% Total Comps) = 100%
    # Low/High for DCF Perpetuity = ±50bps WACC & ±50bps g from DCF sensitivity grid (DCF!C56 = WACC+50/g-50; DCF!E54 = WACC-50/g+50)
    # Low/High for DCF Exit Multiple = ±50bps WACC & ±1.0x mult (DCF!C64 = WACC+50/M-1x; DCF!E62 = WACC-50/M+1x)
    val_methods = [
        (6,  "DCF Analysis — Perpetuity Growth (g = 3.25%)",   "=DCF!C56", "=DCF!B46", "=DCF!E54", 0.30, "±50bps WACC & ±50bps g; mid-year UFCF & TV"),
        (7,  "DCF Analysis — Exit EV/EBITDA (11.0x FY31E)",   "=DCF!C64", "=DCF!C46", "=DCF!E62", 0.30, "±50bps WACC & ±1.0x exit mult; end-of-year N=5.0"),
        (8,  "Trading Comps — EV / FY2027E EBITDA (12.5x)",   "='Comparable Companies'!I25", "='Comparable Companies'!J25", "='Comparable Companies'!K25", 0.20, "11.0x–14.0x CapEx-adjusted NTM EBITDA"),
        (9,  "Trading Comps — Forward P/E (FY2027E EPS)",     "='Comparable Companies'!I26", "='Comparable Companies'!J26", "='Comparable Companies'!K26", 0.20, "All-8 Median to 75th Pct; Base = Mega-Cap Median"),
        (10, "Trading Comps — EV / FY2027E Revenue (Memo)",   "='Comparable Companies'!I27", "='Comparable Companies'!J27", "='Comparable Companies'!K27", 0.00, "Cross-check only (0% weight; ignores CapEx drag)"),
        (11, "52-Week Trading Range (Market Reference)",      479.80, "=WACC!B6", 796.25, 0.00, "Market reference only (0% weight; Yahoo Finance 52W)"),
    ]
    for r, lbl, fl, fb, fh, wt, note in val_methods:
        is_zero = (wt == 0.0)
        fnt = FONT_BLK_I if is_zero else FONT_BLK
        set_cell(ws_val, r, 1, lbl, font=fnt, align=AL_L)
        for col, expr in [(2, fl), (3, fb), (4, fh)]:
            if isinstance(expr, (int, float)):
                set_cell(ws_val, r, col, expr, fmt=FMT_CURR2, font=FONT_BLUE, fill=F_INPUT, comment="52-week range reference (Yahoo Finance 2026-11-27).")
            else:
                set_cell(ws_val, r, col, expr, fmt=FMT_CURR2, font=FONT_GRN if not is_zero else FONT_BLK_I)
        set_cell(ws_val, r, 5, wt, fmt=FMT_PCT, font=FONT_BLUE, fill=F_INPUT, comment="[ASSUMPTION] 60% DCF (30% Perp / 30% Exit) + 40% Comps (20% EV/EBITDA / 20% Fwd P/E).")
        set_cell(ws_val, r, 6, f"=C{r}*E{r}", fmt=FMT_CURR2, font=fnt)
        set_cell(ws_val, r, 7, f"=(C{r}/WACC!$B$6)-1", fmt=FMT_PCT, font=fnt)
        set_cell(ws_val, r, 8, note, font=FONT_BLK_I, align=AL_L)

    # Row 12: Blended 12-Month Target Price
    set_cell(ws_val, 12, 1, "BLENDED 12-MONTH PRICE TARGET", font=FONT_BLK_B, fill=F_TOTAL, border=B_TOTAL, align=AL_L)
    set_cell(ws_val, 12, 2, "=SUMPRODUCT(B6:B11,E6:E11)", fmt=FMT_CURR2, font=FONT_BLK_B, fill=F_TOTAL, border=B_TOTAL)
    set_cell(ws_val, 12, 3, "=SUM(F6:F11)", fmt=FMT_CURR2, font=FONT_BLK_B, fill=F_TOTAL, border=B_TOTAL)
    set_cell(ws_val, 12, 4, "=SUMPRODUCT(D6:D11,E6:E11)", fmt=FMT_CURR2, font=FONT_BLK_B, fill=F_TOTAL, border=B_TOTAL)
    set_cell(ws_val, 12, 5, "=SUM(E6:E11)", fmt=FMT_PCT, font=FONT_BLK_B, fill=F_TOTAL, border=B_TOTAL)
    set_cell(ws_val, 12, 6, "=SUM(F6:F11)", fmt=FMT_CURR2, font=FONT_BLK_B, fill=F_TOTAL, border=B_TOTAL)
    set_cell(ws_val, 12, 7, "=(C12/WACC!$B$6)-1", fmt=FMT_PCT, font=FONT_BLK_B, fill=F_TOTAL, border=B_TOTAL)
    set_cell(ws_val, 12, 8, "Exact weighted blend (60% DCF / 40% Comps)", font=FONT_BLK_B, fill=F_TOTAL, border=B_TOTAL, align=AL_L)

    # Section 2: Investment Recommendation Box (Rows 14-20)
    add_section_hdr(ws_val, 14, 8, "2. INVESTMENT RECOMMENDATION SUMMARY")
    rec_rows = [
        (15, "Current Share Price (2026-11-27)", "=WACC!B6", FMT_CURR2, "NASDAQ: META closing price"),
        (16, "12-Month Target Price (Rounded to Nearest $5)", "=ROUND(C12/5,0)*5", FMT_CURR2, "Exact blended model output rounded to nearest $5"),
        (17, "Implied 12-Month Price Return (%)", "=(B16/B15)-1", FMT_PCT, "Price appreciation vs. current share price"),
        (18, "Indicated Dividend Yield (%)", "=2.10/B15", FMT_PCT2, "Annualized ~$2.10/sh quarterly common dividend (~$5.4B/yr)"),
        (19, "Expected 12-Month Total Return (%)", "=B17+B18", FMT_PCT, "Price return + dividend yield"),
        (20, "STANDARDIZED ANALYST RATING (Buy / Hold / Sell)", '=IF(B19>=0.15,"Buy",IF(B19<=-0.10,"Sell","Hold"))', None, "Buy >= +15.0% | Hold -10.0% to +15.0% | Sell <= -10.0%"),
    ]
    for r, lbl, expr, fmt, note in rec_rows:
        is_key = r in (16, 19, 20)
        fl = F_TOTAL if is_key else F_WHITE
        fnt = FONT_BLK_B if is_key else FONT_BLK
        brd = B_TOTAL if r == 20 else B_GRID
        set_cell(ws_val, r, 1, lbl, font=fnt, fill=fl, border=brd, align=AL_L)
        set_cell(ws_val, r, 2, expr, fmt=fmt, font=fnt, fill=fl, border=brd, align=AL_C if r == 20 else AL_R)
        ws_val.merge_cells(start_row=r, start_column=3, end_row=r, end_column=8)
        set_cell(ws_val, r, 3, note, font=FONT_BLK_I, fill=F_WHITE, align=AL_L)

    # Section 3: Bear / Base / Bull Probability-Weighted Scenario Cross-Check (Rows 22-27)
    add_section_hdr(ws_val, 22, 8, "3. SCENARIO PROBABILITY-WEIGHTED CROSS-CHECK (20% BEAR / 60% BASE / 20% BULL)")
    add_col_headers(ws_val, 23, ["Scenario", "Probability", "FY26–31 Rev CAGR", "FY31E EBIT Mgn", "Implied Target ($)", "Weighted Value ($)", "Implied Return", "Scenario Thesis"])
    scen_check = [
        (24, "Bear Case", 0.20, 0.0763, 0.2800, 422.43, "Ad slowdown + $454B AI CapEx drag + EU DMA / Class C overhang"),
        (25, "Base Case", 0.60, "='DCF'!H15", "='Income Statement'!K19", "=C12", "Advantage+ +13.0% rev CAGR; CapEx peaks FY27E & normalizes to ~20%"),
        (26, "Bull Case", 0.20, 0.1680, 0.4610, 890.83, "Muse agentic AI & WhatsApp Business breakout + AI glasses inflection"),
    ]
    for r, lbl, prob, cagr, mgn, tgt, note in scen_check:
        set_cell(ws_val, r, 1, lbl, font=FONT_BLK_B, align=AL_L)
        set_cell(ws_val, r, 2, prob, fmt=FMT_PCT, font=FONT_BLUE, fill=F_INPUT, comment="[ASSUMPTION] Scenario probability weight.")
        set_cell(ws_val, r, 3, cagr, fmt=FMT_PCT, font=FONT_GRN if isinstance(cagr, str) else FONT_BLUE, fill=None if isinstance(cagr, str) else F_INPUT)
        set_cell(ws_val, r, 4, mgn, fmt=FMT_PCT, font=FONT_GRN if isinstance(mgn, str) else FONT_BLUE, fill=None if isinstance(mgn, str) else F_INPUT)
        set_cell(ws_val, r, 5, tgt, fmt=FMT_CURR2, font=FONT_BLK_B if isinstance(tgt, str) else FONT_BLUE, fill=F_SUB_HDR if isinstance(tgt, str) else F_INPUT)
        set_cell(ws_val, r, 6, f"=B{r}*E{r}", fmt=FMT_CURR2, font=FONT_BLK)
        set_cell(ws_val, r, 7, f"=(E{r}/WACC!$B$6)-1", fmt=FMT_PCT, font=FONT_BLK)
        set_cell(ws_val, r, 8, note, font=FONT_BLK_I, align=AL_L)

    set_cell(ws_val, 27, 1, "Probability-Weighted Expected Value", font=FONT_BLK_B, fill=F_TOTAL, border=B_TOTAL, align=AL_L)
    set_cell(ws_val, 27, 2, "=SUM(B24:B26)", fmt=FMT_PCT, font=FONT_BLK_B, fill=F_TOTAL, border=B_TOTAL)
    set_cell(ws_val, 27, 3, "", fill=F_TOTAL, border=B_TOTAL)
    set_cell(ws_val, 27, 4, "", fill=F_TOTAL, border=B_TOTAL)
    set_cell(ws_val, 27, 5, "=SUM(F24:F26)", fmt=FMT_CURR2, font=FONT_BLK_B, fill=F_TOTAL, border=B_TOTAL)
    set_cell(ws_val, 27, 6, "=SUM(F24:F26)", fmt=FMT_CURR2, font=FONT_BLK_B, fill=F_TOTAL, border=B_TOTAL)
    set_cell(ws_val, 27, 7, "=(F27/WACC!$B$6)-1", fmt=FMT_PCT, font=FONT_BLK_B, fill=F_TOTAL, border=B_TOTAL)
    set_cell(ws_val, 27, 8, "Cross-checks closely against Blended Target Price", font=FONT_BLK_B, fill=F_TOTAL, border=B_TOTAL, align=AL_L)

    # -------------------------------------------------------------------------
    # Auto-fit column widths & page setup across all 9 tabs
    # -------------------------------------------------------------------------
    col_widths = {
        "Revenue Model":       {1: 48, **{i: 14 for i in range(2, 12)}},
        "Income Statement":    {1: 50, **{i: 14 for i in range(2, 12)}},
        "Cash Flow Statement": {1: 50, **{i: 14 for i in range(2, 12)}},
        "Balance Sheet":       {1: 52, **{i: 14 for i in range(2, 12)}},
        "Scenarios":           {1: 42, 2: 13, 3: 13, 4: 13, 5: 13, 6: 13, 7: 13, 8: 52},
        "WACC":                {1: 44, 2: 16, 3: 12, 4: 38, 5: 44},
        "DCF":                 {1: 46, 2: 18, 3: 18, 4: 18, 5: 14, 6: 14, 7: 14, 8: 16},
        "Comparable Companies":{1: 38, 2: 9, 3: 11, 4: 13, 5: 13, 6: 11, 7: 12, 8: 12, 9: 13, 10: 11, 11: 12, 12: 11, 13: 13, 14: 11},
        "Valuation Summary":   {1: 44, 2: 13, 3: 13, 4: 13, 5: 11, 6: 16, 7: 14, 8: 48},
    }
    for ws in wb.worksheets:
        widths = col_widths.get(ws.title, {})
        for col_idx, w in widths.items():
            ws.column_dimensions[get_column_letter(col_idx)].width = w
        ws.page_setup.orientation = ws.ORIENTATION_LANDSCAPE
        ws.page_setup.fitToWidth = 1
        ws.page_setup.fitToHeight = 0
        ws.sheet_properties.pageSetUpPr.fitToPage = True

    wb.save(OUT_PATH)
    print(f"Saved 9-tab workbook to {OUT_PATH}")


if __name__ == "__main__":
    build_workbook()

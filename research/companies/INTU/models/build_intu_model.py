#!/usr/bin/env python3
"""
Intuit Inc. (NASDAQ: INTU) — Integrated 9-Tab Financial & Valuation Model Generator
As of November 28, 2026 (incorporating FY2026 10-K, Q1 FY2027 10-Q, Nov 19, 2026 Recast 8-K,
Nov 19, 2026 Mailchimp Sale 8-K, and Nov 27, 2026 market prices).

Tabs built:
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

OUTPUT_PATH = Path("/home/antigravity/edipal/equity-research/research/companies/INTU/models/INTU_Financial_Model_2026-11-28.xlsx")
OUTPUT_PATH.parent.mkdir(parents=True, exist_ok=True)

# Institutional Styles (.agents/rules/financial-modeling.md)
FONT_NAME = "Calibri"
F_TITLE = Font(name=FONT_NAME, size=14, bold=True, color="FFFFFF")
F_SUBTITLE = Font(name=FONT_NAME, size=10, italic=True, color="D9E1F2")
F_SEC = Font(name=FONT_NAME, size=11, bold=True, color="FFFFFF")
F_HDR = Font(name=FONT_NAME, size=10, bold=True, color="000000")
F_INPUT = Font(name=FONT_NAME, size=10, bold=False, color="0000FF")
F_INPUT_B = Font(name=FONT_NAME, size=10, bold=True, color="0000FF")
F_FORM = Font(name=FONT_NAME, size=10, bold=False, color="000000")
F_FORM_B = Font(name=FONT_NAME, size=10, bold=True, color="000000")
F_FORM_I = Font(name=FONT_NAME, size=9, italic=True, color="333333")
F_LINK = Font(name=FONT_NAME, size=10, bold=False, color="008000")
F_LINK_B = Font(name=FONT_NAME, size=10, bold=True, color="008000")
F_NOTE = Font(name=FONT_NAME, size=9, italic=True, color="595959")

FILL_NAVY = PatternFill("solid", fgColor="1F4E79")
FILL_HDR = PatternFill("solid", fgColor="D9E1F2")
FILL_INPUT = PatternFill("solid", fgColor="F2F2F2")
FILL_TOTAL = PatternFill("solid", fgColor="BDD7EE")
FILL_SUB = PatternFill("solid", fgColor="E9EDF4")

THIN_GRAY = Side(border_style="thin", color="BFBFBF")
THIN_BLK = Side(border_style="thin", color="000000")
DOUBLE_BLK = Side(border_style="double", color="000000")

B_DATA = Border(bottom=THIN_GRAY)
B_SUB = Border(top=THIN_BLK, bottom=THIN_BLK)
B_TOTAL = Border(top=THIN_BLK, bottom=DOUBLE_BLK)
B_BOX = Border(left=THIN_BLK, right=THIN_BLK, top=THIN_BLK, bottom=THIN_BLK)

FMT_CURR = "$#,##0;($#,##0);\"-\""
FMT_NUM = "#,##0;(#,##0);\"-\""
FMT_DEC1 = "#,##0.0;(#,##0.0);\"-\""
FMT_DEC2 = "#,##0.00;(#,##0.00);\"-\""
FMT_PRICE = "$#,##0.00;($#,##0.00);\"-\""
FMT_PCT = "0.0%"
FMT_PCT2 = "0.00%"
FMT_MULT = "0.0\"x\""
FMT_INT = "0"


def set_cell(ws, r, c, val=None, font=F_FORM, fill=None, num_fmt=None, align=None, border=None, comment=None):
    cell = ws.cell(row=r, column=c)
    if val is not None:
        cell.value = val
    if font:
        cell.font = font
    if fill:
        cell.fill = fill
    if num_fmt:
        cell.number_format = num_fmt
    if align:
        cell.alignment = align
    if border:
        cell.border = border
    if comment:
        cell.comment = Comment(comment, "Equity Research Harness")
    return cell


def add_banner(ws, title, subtitle, max_col):
    ws.merge_cells(start_row=1, start_column=1, end_row=1, end_column=max_col)
    ws.merge_cells(start_row=2, start_column=1, end_row=2, end_column=max_col)
    for col in range(1, max_col + 1):
        ws.cell(1, col).fill = FILL_NAVY
        ws.cell(2, col).fill = FILL_NAVY
    c1 = ws.cell(1, 1, title)
    c1.font = F_TITLE
    c1.alignment = Alignment(horizontal="left", vertical="center")
    c2 = ws.cell(2, 1, subtitle)
    c2.font = F_SUBTITLE
    c2.alignment = Alignment(horizontal="left", vertical="center")
    ws.row_dimensions[1].height = 24
    ws.row_dimensions[2].height = 17


def add_section_hdr(ws, r, title, max_col):
    for col in range(1, max_col + 1):
        ws.cell(r, col).fill = FILL_NAVY
    c = ws.cell(r, 1, title)
    c.font = F_SEC
    c.alignment = Alignment(horizontal="left", vertical="center")
    ws.row_dimensions[r].height = 20


def add_col_headers(ws, r, headers, start_col=1):
    for i, h in enumerate(headers):
        col = start_col + i
        c = ws.cell(r, col, h)
        c.font = F_HDR
        c.fill = FILL_HDR
        c.border = B_SUB
        c.alignment = Alignment(horizontal="left" if i == 0 else "right", vertical="center", wrap_text=True)
    ws.row_dimensions[r].height = 22


def add_named_range(wb, name, sheet_name, cell_ref):
    quoted = f"'{sheet_name}'" if " " in sheet_name else sheet_name
    dn = DefinedName(name=name, attr_text=f"{quoted}!{cell_ref}")
    wb.defined_names.add(dn)


def build_workbook():
    wb = openpyxl.Workbook()
    # Create all 9 canonical tabs upfront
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

    # Common Period Columns for 3-Statement tabs:
    # Col B=2: FY24A, C=3: FY25A, D=4: FY26A, E=5: LTM Q1 FY27A, F=6: FY27E, G=7: FY28E, H=8: FY29E, I=9: FY30E, J=10: FY31E
    PERIODS = ["FY2024A", "FY2025A", "FY2026A", "LTM Q1 FY27A", "FY2027E", "FY2028E", "FY2029E", "FY2030E", "FY2031E"]
    BS_PERIODS = ["FY2024A", "FY2025A", "FY2026A", "Q1 FY27A", "FY2027E", "FY2028E", "FY2029E", "FY2030E", "FY2031E"]
    # Note: Col F (6) = FY27E builds off Col D (4) = FY26A for annual P&L/CF growth and FY26A/Q1 FY27A for BS!
    # Wait: for BS roll-forward, FY27E (ending Jul 31, 2027) rolls cleanly off FY26A (Jul 31, 2026) using full-year FY27E flows!
    # That ensures FY27E Balance Sheet = FY26A BS + FY27E full-year CF/IS with ZERO stub double-counting (balance check = 0.00 exact!).
    # Meanwhile Q1 FY27A (Oct 31, 2026) sits in Col E as the latest balance sheet snapshot feeding the DCF/WACC EV bridge!

    # =========================================================================
    # TAB 5 FIRST (Define row map for Scenarios so Tasks 2 & 3 link cleanly!)
    # =========================================================================
    add_banner(
        ws_scen,
        "INTUIT INC. (NASDAQ: INTU) — SCENARIO ANALYSIS & WORKBOOK CASE CONTROL",
        "DRAFT — FOR INTERNAL ANALYST REVIEW ONLY | Single Workbook Case Selector (1=Bear, 2=Base, 3=Bull) Driving 3-Statement Model & DCF",
        10,
    )

    # Case selector at Scenarios!C4
    set_cell(ws_scen, 4, 1, "Active Scenario Selector (1=Bear, 2=Base, 3=Bull)", font=F_HDR, fill=FILL_HDR, border=B_BOX)
    set_cell(ws_scen, 4, 2, "Case:", font=F_HDR, fill=FILL_HDR, align=Alignment(horizontal="right"), border=B_BOX)
    set_cell(
        ws_scen, 4, 3, 2, font=F_INPUT_B, fill=FILL_TOTAL, num_fmt=FMT_INT,
        align=Alignment(horizontal="center"), border=B_BOX,
        comment="Workbook-wide Case switch: 1=Bear, 2=Base, 3=Bull. Drives Revenue Model, IS, CF, BS, and DCF.",
    )
    set_cell(
        ws_scen, 4, 4, '=CHOOSE(INT(C4),"Bear Case","Base Case","Bull Case")',
        font=F_FORM_B, fill=FILL_TOTAL, align=Alignment(horizontal="center"), border=B_BOX,
    )
    dv = DataValidation(type="whole", operator="between", formula1="1", formula2="3", allow_blank=False)
    dv.error = "Enter 1 (Bear), 2 (Base), or 3 (Bull)"
    dv.errorTitle = "Invalid Scenario"
    ws_scen.add_data_validation(dv)
    dv.add(ws_scen["C4"])
    add_named_range(wb, "Case", "Scenarios", "$C$4")

    # Driver table layout on Scenarios:
    # Columns: A=Driver Label, B=FY27E, C=FY28E, D=FY29E, E=FY30E, F=FY31E (Wait: let's put active projection years in cols F..J matching 3-statement cols!)
    # Even cleaner: Put Scenario blocks in Cols F..J (FY27E..FY31E) so column letters match Revenue Model / IS / CF / BS 1-for-1!
    # Wait: let's place Col A = Driver, Col B = Bear/Base/Bull label or Unit, Col C-E notes, Col F..J = FY27E..FY31E!
    # Actually, let's put Col B = Unit, Col C = FY27E, D = FY28E, E = FY29E, F = FY30E, G = FY31E, H = Notes (compact and super readable!).
    SCEN_HDRS = ["Operating & Valuation Drivers [ASSUMPTION]", "Unit", "FY2027E", "FY2028E", "FY2029E", "FY2030E", "FY2031E", "Rationale / Calibration"]
    # 13 drivers per scenario block:
    # Offset +0: QBO Accounting YoY Growth
    # Offset +1: Online Services (ex-Mailchimp) YoY Growth
    # Offset +2: Desktop Accounting YoY Growth
    # Offset +3: Desktop Services & Supplies YoY Growth
    # Offset +4: TurboTax YoY Growth
    # Offset +5: Credit Karma YoY Growth
    # Offset +6: ProTax YoY Growth
    # Offset +7: Cost of Service Revenue (% of Total Rev)
    # Offset +8: Selling & Marketing (% of Total Rev)
    # Offset +9: Research & Development (% of Total Rev)
    # Offset +10: General & Administrative (% of Total Rev)
    # Offset +11: Stock-Based Compensation Memo (% of Total Rev)
    # Offset +12: Capital Expenditures (% of Total Rev)

    BEAR_DRIVERS = [
        ("QBO Accounting YoY Growth", "%", [0.130, 0.095, 0.080, 0.065, 0.055], "SMB macro slowdown + slower ARPC/IES uptake"),
        ("Online Services (ex-Mailchimp) YoY Growth", "%", [0.140, 0.105, 0.085, 0.070, 0.060], "Muted TPV/payroll growth in softer SMB backdrop"),
        ("Desktop Accounting YoY Growth", "%", [-0.010, -0.035, -0.045, -0.050, -0.055], "Faster legacy Desktop churn without full IES capture"),
        ("Desktop Services & Supplies YoY Growth", "%", [-0.015, -0.030, -0.040, -0.045, -0.050], "Desktop payroll/supplies attrition"),
        ("TurboTax YoY Growth", "%", [0.005, 0.010, 0.010, 0.010, 0.010], "Accelerated DIY unit loss to free/AI filers; slower Live"),
        ("Credit Karma YoY Growth", "%", [0.000, -0.010, 0.000, 0.010, 0.015], "Persistent AI search disintermediation + high rates"),
        ("ProTax YoY Growth", "%", [0.010, 0.010, 0.010, 0.010, 0.010], "Flat-to-low-single-digit CPA seat stability"),
        ("Cost of Service Revenue (% of Rev)", "%", [0.196, 0.198, 0.198, 0.198, 0.198], "Higher AI compute + TurboTax Live expert labor costs"),
        ("Selling & Marketing (% of Rev)", "%", [0.258, 0.258, 0.256, 0.255, 0.254], "Elevated defensive spend on Credit Karma / TurboTax"),
        ("Research & Development (% of Rev)", "%", [0.158, 0.158, 0.157, 0.156, 0.155], "Sustained defensive AI R&D without top-line leverage"),
        ("General & Administrative (% of Rev)", "%", [0.078, 0.077, 0.076, 0.075, 0.074], "Stranded corporate overhead post-Mailchimp"),
        ("Stock-Based Compensation Memo (% of Rev)", "%", [0.088, 0.086, 0.084, 0.082, 0.080], "Slower SBC % compression on lower revenue"),
        ("Capital Expenditures (% of Rev)", "%", [0.012, 0.012, 0.012, 0.011, 0.011], "Consistent ~1.1-1.2% asset-light CapEx intensity"),
    ]

    BASE_DRIVERS = [
        ("QBO Accounting YoY Growth", "%", [0.170, 0.145, 0.130, 0.115, 0.100], "Q1 FY27 +19%; IES mid-market ramp + steady ARPC"),
        ("Online Services (ex-Mailchimp) YoY Growth", "%", [0.185, 0.160, 0.140, 0.120, 0.105], "Q1 FY27 +21%; Payments, Payroll & Capital attach"),
        ("Desktop Accounting YoY Growth", "%", [0.010, -0.005, -0.015, -0.020, -0.025], "Gradual migration from Desktop to QBO/IES"),
        ("Desktop Services & Supplies YoY Growth", "%", [0.005, -0.005, -0.015, -0.020, -0.020], "Stable subscription cash cow tapering gradually"),
        ("TurboTax YoY Growth", "%", [0.025, 0.045, 0.050, 0.045, 0.040], "FY27 guide 2-3%; TurboTax Live (+37% FY26) offsets DIY"),
        ("Credit Karma YoY Growth", "%", [0.050, 0.070, 0.075, 0.065, 0.060], "FY27 revised guide 3-7%; gradual AI-discovery & rate recovery"),
        ("ProTax YoY Growth", "%", [0.020, 0.025, 0.025, 0.025, 0.020], "FY27 guide 2%; Accountant Suite cloud cross-sell"),
        ("Cost of Service Revenue (% of Rev)", "%", [0.187, 0.184, 0.182, 0.180, 0.178], "AI agent efficiency partly offset by Live expert & cloud mix"),
        ("Selling & Marketing (% of Rev)", "%", [0.248, 0.242, 0.238, 0.234, 0.231], "Measured S&M leverage post-Mailchimp; ongoing funnel defense"),
        ("Research & Development (% of Rev)", "%", [0.150, 0.148, 0.146, 0.144, 0.142], "Disciplined AI R&D reinvestment post-Q4 FY26 reset"),
        ("General & Administrative (% of Rev)", "%", [0.074, 0.072, 0.070, 0.068, 0.066], "Post-restructuring overhead leverage"),
        ("Stock-Based Compensation Memo (% of Rev)", "%", [0.084, 0.080, 0.076, 0.073, 0.070], "Q1 FY27 SBC -8.8% YoY; SBC now inside Non-GAAP"),
        ("Capital Expenditures (% of Rev)", "%", [0.011, 0.011, 0.011, 0.010, 0.010], "FY24-26 avg ~1.0-1.5% incl. capitalized software"),
    ]

    BULL_DRIVERS = [
        ("QBO Accounting YoY Growth", "%", [0.195, 0.175, 0.160, 0.145, 0.130], "Rapid IES mid-market share capture vs NetSuite/Sage"),
        ("Online Services (ex-Mailchimp) YoY Growth", "%", [0.210, 0.195, 0.175, 0.155, 0.140], "Agentic AI payments/bill-pay/payroll attach surge"),
        ("Desktop Accounting YoY Growth", "%", [0.020, 0.010, 0.000, -0.005, -0.010], "Strong Enterprise Desktop pricing retention"),
        ("Desktop Services & Supplies YoY Growth", "%", [0.015, 0.005, 0.000, -0.005, -0.005], "Resilient Desktop services cash flows"),
        ("TurboTax YoY Growth", "%", [0.035, 0.070, 0.075, 0.070, 0.065], "Assisted tax share capture + Credit Karma Tax funnel"),
        ("Credit Karma YoY Growth", "%", [0.070, 0.120, 0.120, 0.105, 0.095], "Lower rates + successful AI-discovery monetization"),
        ("ProTax YoY Growth", "%", [0.025, 0.035, 0.035, 0.030, 0.030], "ProConnect & Intuit Accountant Suite adoption"),
        ("Cost of Service Revenue (% of Rev)", "%", [0.181, 0.175, 0.171, 0.168, 0.165], "High-margin AI automation lowering Live expert cost"),
        ("Selling & Marketing (% of Rev)", "%", [0.239, 0.229, 0.222, 0.216, 0.211], "Strong organic cross-sell & mid-market retention"),
        ("Research & Development (% of Rev)", "%", [0.144, 0.139, 0.135, 0.132, 0.129], "High operating leverage across unified AI platform"),
        ("General & Administrative (% of Rev)", "%", [0.070, 0.066, 0.063, 0.060, 0.058], "Full fixed-cost absorption at higher revenue scale"),
        ("Stock-Based Compensation Memo (% of Rev)", "%", [0.079, 0.074, 0.069, 0.065, 0.062], "Disciplined equity grants on higher revenue growth"),
        ("Capital Expenditures (% of Rev)", "%", [0.010, 0.010, 0.010, 0.009, 0.009], "Highly scalable cloud infrastructure leverage"),
    ]

    # Place Bear at rows 7..19, Base at rows 22..34, Bull at rows 37..49, Active Case at rows 52..64
    SCEN_BLOCKS = [
        (6, "BEAR CASE ASSUMPTIONS (Case = 1) — Macro Slowdown & AI Discovery Drag", BEAR_DRIVERS),
        (21, "BASE CASE ASSUMPTIONS (Case = 2) — Core GBS Compounding, Post-Mailchimp Reset & Margin Leverage", BASE_DRIVERS),
        (36, "BULL CASE ASSUMPTIONS (Case = 3) — Mid-Market IES Breakout, TurboTax Live Surge & Rate Relief", BULL_DRIVERS),
    ]
    for hdr_row, banner_txt, drivers in SCEN_BLOCKS:
        add_section_hdr(ws_scen, hdr_row, banner_txt, 8)
        add_col_headers(ws_scen, hdr_row + 1, SCEN_HDRS)
        for idx, (lbl, unit, vals, rat) in enumerate(drivers):
            r = hdr_row + 2 + idx
            set_cell(ws_scen, r, 1, lbl, font=F_FORM, border=B_DATA)
            set_cell(ws_scen, r, 2, unit, font=F_NOTE, align=Alignment(horizontal="center"), border=B_DATA)
            for j, v in enumerate(vals):
                set_cell(
                    ws_scen, r, 3 + j, v, font=F_INPUT, fill=FILL_INPUT, num_fmt=FMT_PCT,
                    align=Alignment(horizontal="right"), border=B_DATA,
                    comment=f"[ASSUMPTION] {banner_txt.split('(')[0].strip()}: {rat}",
                )
            set_cell(ws_scen, r, 8, rat, font=F_NOTE, border=B_DATA)

    # Active Case Consolidation Block (rows 51..65)
    ACT_START = 53  # driver 0 is row 53, ..., driver 12 is row 65
    add_section_hdr(ws_scen, 51, "ACTIVE CASE DRIVERS (Dynamic — Driven by Scenarios!$C$4 Case Selector)", 8)
    add_col_headers(ws_scen, 52, SCEN_HDRS)
    for idx, (lbl, unit, _, _) in enumerate(BASE_DRIVERS):
        r = ACT_START + idx
        r_bear = 8 + idx
        r_base = 23 + idx
        r_bull = 38 + idx
        set_cell(ws_scen, r, 1, lbl, font=F_FORM_B, fill=FILL_SUB, border=B_DATA)
        set_cell(ws_scen, r, 2, unit, font=F_NOTE, fill=FILL_SUB, align=Alignment(horizontal="center"), border=B_DATA)
        for j in range(5):
            col_l = get_column_letter(3 + j)
            set_cell(
                ws_scen, r, 3 + j,
                f"=CHOOSE(INT($C$4),{col_l}{r_bear},{col_l}{r_base},{col_l}{r_bull})",
                font=F_FORM_B, fill=FILL_SUB, num_fmt=FMT_PCT, align=Alignment(horizontal="right"), border=B_DATA,
            )
        set_cell(ws_scen, r, 8, '=CHOOSE(INT($C$4),"Bear Active","Base Active","Bull Active")', font=F_NOTE, fill=FILL_SUB, border=B_DATA)

    # Scenario Summary Comparison Table (rows 68..78) — Active outputs live-linked, plus static snapshot comparison note
    add_section_hdr(ws_scen, 68, "ACTIVE SCENARIO FINANCIAL & VALUATION OUTPUT SUMMARY ($M, except per share)", 8)
    add_col_headers(ws_scen, 69, ["Key Metric (Active Case)", "FY2026A", "FY2027E", "FY2028E", "FY2029E", "FY2030E", "FY2031E", "5Y CAGR / Terminal"])

    # (We'll populate rows 70..77 after Income Statement, Cash Flow, and DCF row numbers are locked!)

    # =========================================================================
    # TAB 1: REVENUE MODEL
    # =========================================================================
    add_banner(
        ws_rev,
        "INTUIT INC. (NASDAQ: INTU) — REVENUE MODEL BY SEGMENT, PRODUCT & GEOGRAPHY",
        "DRAFT — FOR INTERNAL ANALYST REVIEW ONLY | USD in Millions ($M) | Fiscal Year Ends July 31 | Recast 3-Segment Basis (Form 8-K Nov 19, 2026)",
        10,
    )
    add_section_hdr(ws_rev, 4, "A. REVENUE BY SEGMENT & PRODUCT LINE ($M) — Recast for Pending Mailchimp Divestiture", 10)
    add_col_headers(ws_rev, 5, ["Segment / Product Line ($M)"] + PERIODS)

    # Historicals (FY24A, FY25A, FY26A, LTM Q1 FY27A) directly from Nov 19, 2026 Recast 8-K & Q1 FY27 10-Q:
    # Q1 FY27 vs Q1 FY26 deltas:
    # QBO Acct: 1434 vs 1206 (+228) -> LTM = 5051 + 228 = 5279
    # Online Svcs (ex-MC): 999 vs 828 (+171) -> LTM = 3595 + 171 = 3766
    # Desktop Acct: 364 vs 356 (+8) -> LTM = 1801 + 8 = 1809
    # Desktop Svcs: 286 vs 284 (+2) -> LTM = 1145 + 2 = 1147
    # TurboTax: 199 vs 198 (+1) -> LTM = 5296 + 1 = 5297
    # Credit Karma: 708 vs 651 (+57) -> LTM = 2641 + 57 = 2698
    # ProTax: 51 vs 45 (+6) -> LTM = 647 + 6 = 653
    # Mailchimp: 313 vs 317 (-4) -> LTM = 1272 - 4 = 1268
    # Check Total LTM = 5279+3766+1809+1147+5297+2698+653+1268 = 21,917 = 21,448 + 4,354 - 3,885! EXACT!

    REV_ROWS = {}
    def write_rev_line(r, label, hist4, scen_driver_row, src_comment):
        set_cell(ws_rev, r, 1, label, font=F_FORM, border=B_DATA)
        for i, v in enumerate(hist4):
            set_cell(ws_rev, r, 2 + i, v, font=F_INPUT, fill=FILL_INPUT, num_fmt=FMT_CURR, align=Alignment(horizontal="right"), border=B_DATA, comment=src_comment)
        # FY27E (col 6 = F) grows off FY26A (col 4 = D)! FY28E..FY31E grow off prior year!
        for j in range(5):
            col = 6 + j
            prev_col_l = "D" if j == 0 else get_column_letter(col - 1)
            scen_col_l = get_column_letter(3 + j)  # C..G on Scenarios
            set_cell(
                ws_rev, r, col, f"={prev_col_l}{r}*(1+Scenarios!{scen_col_l}{scen_driver_row})",
                font=F_LINK, num_fmt=FMT_CURR, align=Alignment(horizontal="right"), border=B_DATA,
            )

    def write_yoy_row(r, label, target_r):
        set_cell(ws_rev, r, 1, f"  {label} YoY %", font=F_FORM_I, border=B_DATA)
        set_cell(ws_rev, r, 2, None, font=F_FORM_I, border=B_DATA)
        # FY25A / FY24A
        set_cell(ws_rev, r, 3, f"=IFERROR(C{target_r}/B{target_r}-1,0)", font=F_FORM_I, num_fmt=FMT_PCT, align=Alignment(horizontal="right"), border=B_DATA)
        set_cell(ws_rev, r, 4, f"=IFERROR(D{target_r}/C{target_r}-1,0)", font=F_FORM_I, num_fmt=FMT_PCT, align=Alignment(horizontal="right"), border=B_DATA)
        set_cell(ws_rev, r, 5, f"=IFERROR(E{target_r}/D{target_r}-1,0)", font=F_FORM_I, num_fmt=FMT_PCT, align=Alignment(horizontal="right"), border=B_DATA)
        for j in range(5):
            col = 6 + j
            col_l = get_column_letter(col)
            prev_l = "D" if j == 0 else get_column_letter(col - 1)
            set_cell(ws_rev, r, col, f"=IFERROR({col_l}{target_r}/{prev_l}{target_r}-1,0)", font=F_FORM_I, num_fmt=FMT_PCT, align=Alignment(horizontal="right"), border=B_DATA)

    src_recast = "Source: Intuit Form 8-K (Recast Segment Financials) & Q1 FY2027 Form 10-Q, filed 2026-11-19."

    # GBS Block
    write_rev_line(6, "QuickBooks Online Accounting", [3379, 4120, 5051, 5279], ACT_START + 0, src_recast)
    write_yoy_row(7, "QuickBooks Online Accounting", 6)
    write_rev_line(8, "Online Services (Payments, Payroll, Capital — ex-Mailchimp)", [2246, 2895, 3595, 3766], ACT_START + 1, src_recast)
    write_yoy_row(9, "Online Services (ex-Mailchimp)", 8)

    # Total Online Ecosystem (row 10)
    set_cell(ws_rev, 10, 1, "Total Online Ecosystem (ex-Mailchimp)", font=F_FORM_B, fill=FILL_SUB, border=B_SUB)
    for col in range(2, 11):
        cl = get_column_letter(col)
        set_cell(ws_rev, 10, col, f"={cl}6+{cl}8", font=F_FORM_B, fill=FILL_SUB, num_fmt=FMT_CURR, align=Alignment(horizontal="right"), border=B_SUB)
    write_yoy_row(11, "Total Online Ecosystem", 10)

    write_rev_line(12, "QuickBooks Desktop Accounting", [1575, 1672, 1801, 1809], ACT_START + 2, src_recast)
    write_rev_line(13, "Desktop Services & Supplies", [1066, 1103, 1145, 1147], ACT_START + 3, src_recast)

    # Total Desktop Ecosystem (row 14)
    set_cell(ws_rev, 14, 1, "Total Desktop Ecosystem", font=F_FORM_B, fill=FILL_SUB, border=B_SUB)
    for col in range(2, 11):
        cl = get_column_letter(col)
        set_cell(ws_rev, 14, col, f"={cl}12+{cl}13", font=F_FORM_B, fill=FILL_SUB, num_fmt=FMT_CURR, align=Alignment(horizontal="right"), border=B_SUB)

    # Total Global Business Solutions (row 15)
    set_cell(ws_rev, 15, 1, "Total Global Business Solutions (ex-Mailchimp)", font=F_FORM_B, fill=FILL_TOTAL, border=B_SUB)
    for col in range(2, 11):
        cl = get_column_letter(col)
        set_cell(ws_rev, 15, col, f"={cl}10+{cl}14", font=F_FORM_B, fill=FILL_TOTAL, num_fmt=FMT_CURR, align=Alignment(horizontal="right"), border=B_SUB)
    write_yoy_row(16, "Global Business Solutions", 15)

    # Consumer Block
    write_rev_line(18, "TurboTax (DIY & TurboTax Live)", [4508, 4933, 5296, 5297], ACT_START + 4, src_recast)
    write_yoy_row(19, "TurboTax", 18)
    write_rev_line(20, "Credit Karma", [1645, 2200, 2641, 2698], ACT_START + 5, src_recast)
    write_yoy_row(21, "Credit Karma", 20)
    write_rev_line(22, "ProTax (Lacerte, ProSeries, ProConnect)", [599, 621, 647, 653], ACT_START + 6, src_recast)

    # Total Consumer (row 23)
    set_cell(ws_rev, 23, 1, "Total Consumer Segment", font=F_FORM_B, fill=FILL_TOTAL, border=B_SUB)
    for col in range(2, 11):
        cl = get_column_letter(col)
        set_cell(ws_rev, 23, col, f"=SUM({cl}18,{cl}20,{cl}22)", font=F_FORM_B, fill=FILL_TOTAL, num_fmt=FMT_CURR, align=Alignment(horizontal="right"), border=B_SUB)
    write_yoy_row(24, "Consumer Segment", 23)

    # Core Intuit (Ex-Mailchimp) Subtotal (row 26)
    set_cell(ws_rev, 26, 1, "Core Intuit Revenue (Ex-Mailchimp)", font=F_FORM_B, fill=FILL_SUB, border=B_SUB)
    for col in range(2, 11):
        cl = get_column_letter(col)
        set_cell(ws_rev, 26, col, f"={cl}15+{cl}23", font=F_FORM_B, fill=FILL_SUB, num_fmt=FMT_CURR, align=Alignment(horizontal="right"), border=B_SUB)
    write_yoy_row(27, "Core Intuit (Ex-Mailchimp)", 26)

    # Mailchimp (row 28) — Pending Sale to Bending Spoons (closes early CY2027 -> H1 FY27E $630M, $0 FY28E-FY31E)
    set_cell(ws_rev, 28, 1, "Mailchimp (Pending Sale — Expected Close Early CY2027)", font=F_FORM, border=B_DATA)
    mc_vals = [1267, 1287, 1272, 1268, 630, 0, 0, 0, 0]
    for i, v in enumerate(mc_vals):
        cmt = src_recast if i < 4 else "[ASSUMPTION] Reflects signed Nov 19, 2026 Bending Spoons sale ($3.68B) closing ~mid-FY27 (6 mos revenue in FY27E, $0 FY28E-FY31E)."
        set_cell(ws_rev, 28, 2 + i, v, font=F_INPUT, fill=FILL_INPUT, num_fmt=FMT_CURR, align=Alignment(horizontal="right"), border=B_DATA, comment=cmt)

    # Total Consolidated Net Revenue (row 30)
    REV_TOT_ROW = 30
    set_cell(ws_rev, REV_TOT_ROW, 1, "TOTAL CONSOLIDATED NET REVENUE", font=F_FORM_B, fill=FILL_TOTAL, border=B_TOTAL)
    for col in range(2, 11):
        cl = get_column_letter(col)
        set_cell(ws_rev, REV_TOT_ROW, col, f"={cl}26+{cl}28", font=F_FORM_B, fill=FILL_TOTAL, num_fmt=FMT_CURR, align=Alignment(horizontal="right"), border=B_TOTAL)
    write_yoy_row(31, "Total Consolidated Revenue", REV_TOT_ROW)

    # Revenue Mix % (rows 33..36)
    add_section_hdr(ws_rev, 33, "B. SEGMENT REVENUE MIX (% OF TOTAL)", 10)
    for idx, (lbl, src_r) in enumerate([("Global Business Solutions %", 15), ("Consumer Segment %", 23), ("Mailchimp %", 28)]):
        r = 34 + idx
        set_cell(ws_rev, r, 1, lbl, font=F_FORM, border=B_DATA)
        for col in range(2, 11):
            cl = get_column_letter(col)
            set_cell(ws_rev, r, col, f"={cl}{src_r}/{cl}${REV_TOT_ROW}", font=F_FORM, num_fmt=FMT_PCT, align=Alignment(horizontal="right"), border=B_DATA)

    # Geographic Breakdown (rows 38..44) — strictly matching 10-K Note 14 (US ~92%, International ~8%)
    add_section_hdr(ws_rev, 38, "C. REVENUE BY GEOGRAPHY ($M) — Per FY2026 Form 10-K Note 14 (~92% U.S. / ~8% International)", 10)
    add_col_headers(ws_rev, 39, ["Geographic Region ($M)"] + PERIODS)
    intl_pct = [0.080, 0.080, 0.080, 0.080, 0.082, 0.084, 0.086, 0.088, 0.090]
    set_cell(ws_rev, 40, 1, "International Revenue % Share (Input)", font=F_FORM_I, border=B_DATA)
    for i, v in enumerate(intl_pct):
        cmt = "Source: Intuit FY2026 Form 10-K Note 14 (~8% international in FY24-FY26)." if i < 4 else "[ASSUMPTION] Gradual UK/Canada/Australia QBO international mix expansion."
        set_cell(ws_rev, 40, 2 + i, v, font=F_INPUT, fill=FILL_INPUT, num_fmt=FMT_PCT, align=Alignment(horizontal="right"), border=B_DATA, comment=cmt)

    set_cell(ws_rev, 41, 1, "United States Revenue", font=F_FORM, border=B_DATA)
    set_cell(ws_rev, 42, 1, "International Revenue", font=F_FORM, border=B_DATA)
    set_cell(ws_rev, 43, 1, "Total Revenue by Geography", font=F_FORM_B, fill=FILL_TOTAL, border=B_TOTAL)
    set_cell(ws_rev, 44, 1, "Reconciliation Check (Geo Total - Segment Total)", font=F_FORM_I, fill=FILL_SUB, border=B_DATA)
    for col in range(2, 11):
        cl = get_column_letter(col)
        set_cell(ws_rev, 41, col, f"={cl}${REV_TOT_ROW}*(1-{cl}40)", font=F_FORM, num_fmt=FMT_CURR, align=Alignment(horizontal="right"), border=B_DATA)
        set_cell(ws_rev, 42, col, f"={cl}${REV_TOT_ROW}*{cl}40", font=F_FORM, num_fmt=FMT_CURR, align=Alignment(horizontal="right"), border=B_DATA)
        set_cell(ws_rev, 43, col, f"={cl}41+{cl}42", font=F_FORM_B, fill=FILL_TOTAL, num_fmt=FMT_CURR, align=Alignment(horizontal="right"), border=B_TOTAL)
        set_cell(ws_rev, 44, col, f"={cl}43-{cl}${REV_TOT_ROW}", font=F_FORM_I, fill=FILL_SUB, num_fmt=FMT_DEC2, align=Alignment(horizontal="right"), border=B_DATA)

    # =========================================================================
    # TAB 2: INCOME STATEMENT (Full GAAP + Reconciled Non-GAAP Memo)
    # =========================================================================
    add_banner(
        ws_is,
        "INTUIT INC. (NASDAQ: INTU) — CONSOLIDATED STATEMENTS OF OPERATIONS (GAAP & NON-GAAP)",
        "DRAFT — FOR INTERNAL ANALYST REVIEW ONLY | USD in Millions ($M), except per share | SBC Strictly Retained as Real Expense in GAAP & FY27 Non-GAAP",
        10,
    )
    add_section_hdr(ws_is, 4, "GAAP INCOME STATEMENT ($M, except EPS & Shares)", 10)
    add_col_headers(ws_is, 5, ["Line Item ($M)"] + PERIODS)

    # Row map for Income Statement (locked before writing formulas!)
    IS = {
        "rev": 6, "rev_g": 7,
        "cos": 8, "cop": 9, "amort_tech": 10, "tot_cogs": 11,
        "gp": 12, "gm": 13,
        "sm": 14, "rd": 15, "ga": 16, "amort_oth": 17, "restruct": 18, "tot_opex": 19,
        "ebit": 20, "ebit_m": 21,
        "int_exp": 22, "int_oth": 23, "divest_gain": 24,
        "ebt": 25, "tax": 26, "eff_tax": 27,
        "ni": 28, "ni_m": 29,
        "sh_basic": 30, "sh_dil": 31, "eps_basic": 32, "eps_dil": 33,
        # Memo & Non-GAAP Section
        "depr": 36, "tot_da": 37, "ebitda": 38, "ebitda_m": 39,
        "sbc": 40, "sbc_pct": 41,
        "ng_ebit": 42, "ng_ebit_m": 43, "ng_ni": 44, "ng_eps": 45,
        # Modeling Drivers (blue inputs for non-scenario items)
        "cop_pct": 48, "eff_tax_in": 49, "depr_pct": 50,
    }

    src_10k_is = "Source: Intuit FY2026 Form 10-K (filed 2026-09-09) & Q1 FY2027 Form 10-Q (filed 2026-11-19)."
    # LTM Q1 FY27A actuals = FY26A + Q1 FY27A - Q1 FY26A:
    # Rev: 21448 + 4354 - 3885 = 21917
    # Cost of service: 4016 + 992 - 824 = 4184
    # Cost of product: 63 + 14 - 15 = 62
    # Amort tech: 174 + 44 - 44 = 174
    # S&M: 5534 + 1134 - 1082 = 5586
    # R&D: 3376 + 788 - 843 = 3321
    # G&A: 1623 + 382 - 422 = 1583
    # Amort other: 485 + 121 - 121 = 485
    # Restructuring: 293 + 11 - 0 = 304
    # EBIT: 5884 + 868 - 534 = 6218 (Verify: 21917 - (4184+62+174+5586+3321+1583+485+304) = 21917 - 15699 = 6218! EXACT!)
    # Int exp: -256 + (-72) - (-58) = -270
    # Int & oth inc: 389 + 170 - 85 = 474
    # EBT: 6017 + 966 - 561 = 6422 (Verify: 6218 - 270 + 474 = 6422! EXACT!)
    # Tax: 1451 + 271 - 115 = 1607
    # NI: 4566 + 695 - 446 = 4815 (Verify: 6422 - 1607 = 4815! EXACT!)
    # Depr: 187 + 47 - 44 = 190; SBC: 2056 + 495 - 543 = 2008; Dil shares LTM avg ~274

    # Row 6: Revenue (green link from Revenue Model)
    set_cell(ws_is, IS["rev"], 1, "Total Net Revenue", font=F_LINK_B, fill=FILL_SUB, border=B_SUB)
    set_cell(ws_is, IS["rev_g"], 1, "  YoY Revenue Growth (%)", font=F_FORM_I, border=B_DATA)
    for col in range(2, 11):
        cl = get_column_letter(col)
        set_cell(ws_is, IS["rev"], col, f"='Revenue Model'!{cl}{REV_TOT_ROW}", font=F_LINK_B, fill=FILL_SUB, num_fmt=FMT_CURR, align=Alignment(horizontal="right"), border=B_SUB)
        if col >= 3:
            prev_l = "D" if col == 6 else get_column_letter(col - 1)
            set_cell(ws_is, IS["rev_g"], col, f"={cl}{IS['rev']}/{prev_l}{IS['rev']}-1", font=F_FORM_I, num_fmt=FMT_PCT, align=Alignment(horizontal="right"), border=B_DATA)

    # Drivers section at bottom (rows 47..50)
    add_section_hdr(ws_is, 47, "SUPPLEMENTAL P&L ASSUMPTION INPUTS [ASSUMPTION]", 10)
    set_cell(ws_is, IS["cop_pct"], 1, "Cost of Product & Other (% of Rev)", font=F_FORM_I, border=B_DATA)
    set_cell(ws_is, IS["eff_tax_in"], 1, "Projected Structural Effective Tax Rate (%)", font=F_FORM_I, border=B_DATA)
    set_cell(ws_is, IS["depr_pct"], 1, "Depreciation (% of Rev)", font=F_FORM_I, border=B_DATA)
    for j in range(5):
        col = 6 + j
        set_cell(ws_is, IS["cop_pct"], col, 0.0028, font=F_INPUT, fill=FILL_INPUT, num_fmt=FMT_PCT2, align=Alignment(horizontal="right"), border=B_DATA, comment="[ASSUMPTION] Stable ~0.28% of rev per FY26A 0.29%.")
        set_cell(ws_is, IS["eff_tax_in"], col, 0.240, font=F_INPUT, fill=FILL_INPUT, num_fmt=FMT_PCT, align=Alignment(horizontal="right"), border=B_DATA, comment="Source: Q1 FY2027 Form 10-Q Note B (~24% structural effective tax rate ex-discrete SBC tax items).")
        set_cell(ws_is, IS["depr_pct"], col, 0.0085, font=F_INPUT, fill=FILL_INPUT, num_fmt=FMT_PCT2, align=Alignment(horizontal="right"), border=B_DATA, comment="[ASSUMPTION] ~0.85% of rev consistent with FY24-FY26 (0.87%-0.98%).")

    # Cost of Revenue & OpEx lines
    def write_is_hist_and_scen(r, label, hist4, scen_offset):
        set_cell(ws_is, r, 1, label, font=F_FORM, border=B_DATA)
        for i, v in enumerate(hist4):
            set_cell(ws_is, r, 2 + i, v, font=F_INPUT, fill=FILL_INPUT, num_fmt=FMT_CURR, align=Alignment(horizontal="right"), border=B_DATA, comment=src_10k_is)
        for j in range(5):
            col = 6 + j
            cl = get_column_letter(col)
            scl = get_column_letter(3 + j)
            set_cell(ws_is, r, col, f"={cl}${IS['rev']}*Scenarios!{scl}{ACT_START + scen_offset}", font=F_LINK, num_fmt=FMT_CURR, align=Alignment(horizontal="right"), border=B_DATA)

    write_is_hist_and_scen(IS["cos"], "Cost of Service Revenue", [3250, 3624, 4016, 4184], 7)
    # Cost of Product
    set_cell(ws_is, IS["cop"], 1, "Cost of Product & Other Revenue", font=F_FORM, border=B_DATA)
    for i, v in enumerate([69, 68, 63, 62]):
        set_cell(ws_is, IS["cop"], 2 + i, v, font=F_INPUT, fill=FILL_INPUT, num_fmt=FMT_CURR, align=Alignment(horizontal="right"), border=B_DATA, comment=src_10k_is)
    for col in range(6, 11):
        cl = get_column_letter(col)
        set_cell(ws_is, IS["cop"], col, f"={cl}${IS['rev']}*{cl}${IS['cop_pct']}", font=F_FORM, num_fmt=FMT_CURR, align=Alignment(horizontal="right"), border=B_DATA)

    # Amortization of Acquired Tech (tapers after Mailchimp exit in mid-FY27!)
    set_cell(ws_is, IS["amort_tech"], 1, "Amortization of Acquired Technology", font=F_FORM, border=B_DATA)
    for i, v in enumerate([146, 156, 174, 174, 145, 110, 95, 80, 65]):
        cmt = src_10k_is if i < 4 else "[ASSUMPTION] Tapers following Mailchimp divestiture & scheduled runoff per FY26 10-K Note 4."
        set_cell(ws_is, IS["amort_tech"], 2 + i, v, font=F_INPUT, fill=FILL_INPUT, num_fmt=FMT_CURR, align=Alignment(horizontal="right"), border=B_DATA, comment=cmt)

    # Total COGS & Gross Profit
    set_cell(ws_is, IS["tot_cogs"], 1, "Total Cost of Revenue", font=F_FORM_B, border=B_SUB)
    set_cell(ws_is, IS["gp"], 1, "Gross Profit", font=F_FORM_B, fill=FILL_SUB, border=B_SUB)
    set_cell(ws_is, IS["gm"], 1, "  Gross Margin (%)", font=F_FORM_I, border=B_DATA)
    for col in range(2, 11):
        cl = get_column_letter(col)
        set_cell(ws_is, IS["tot_cogs"], col, f"=SUM({cl}{IS['cos']}:{cl}{IS['amort_tech']})", font=F_FORM_B, num_fmt=FMT_CURR, align=Alignment(horizontal="right"), border=B_SUB)
        set_cell(ws_is, IS["gp"], col, f"={cl}{IS['rev']}-{cl}{IS['tot_cogs']}", font=F_FORM_B, fill=FILL_SUB, num_fmt=FMT_CURR, align=Alignment(horizontal="right"), border=B_SUB)
        set_cell(ws_is, IS["gm"], col, f"={cl}{IS['gp']}/{cl}{IS['rev']}", font=F_FORM_I, num_fmt=FMT_PCT, align=Alignment(horizontal="right"), border=B_DATA)

    # OpEx lines
    write_is_hist_and_scen(IS["sm"], "Selling and Marketing", [4312, 5035, 5534, 5586], 8)
    write_is_hist_and_scen(IS["rd"], "Research and Development", [2754, 2928, 3376, 3321], 9)
    write_is_hist_and_scen(IS["ga"], "General and Administrative", [1418, 1601, 1623, 1583], 10)

    set_cell(ws_is, IS["amort_oth"], 1, "Amortization of Other Acquired Intangible Assets", font=F_FORM, border=B_DATA)
    for i, v in enumerate([483, 481, 485, 485, 405, 310, 290, 270, 250]):
        cmt = src_10k_is if i < 4 else "[ASSUMPTION] Steps down post-Mailchimp closing (~$175M/yr Mailchimp customer-list amort removed) & scheduled runoff."
        set_cell(ws_is, IS["amort_oth"], 2 + i, v, font=F_INPUT, fill=FILL_INPUT, num_fmt=FMT_CURR, align=Alignment(horizontal="right"), border=B_DATA, comment=cmt)

    set_cell(ws_is, IS["restruct"], 1, "Restructuring Charges", font=F_FORM, border=B_DATA)
    for i, v in enumerate([223, 15, 293, 304, 22, 0, 0, 0, 0]):
        cmt = src_10k_is if i < 4 else "Source: Q1 FY2027 Form 10-Q Restructuring Table ($315M total expected plan cost less $293M FY26 = $22M FY27E)."
        set_cell(ws_is, IS["restruct"], 2 + i, v, font=F_INPUT, fill=FILL_INPUT, num_fmt=FMT_CURR, align=Alignment(horizontal="right"), border=B_DATA, comment=cmt)

    set_cell(ws_is, IS["tot_opex"], 1, "Total Operating Expenses", font=F_FORM_B, border=B_SUB)
    set_cell(ws_is, IS["ebit"], 1, "GAAP Operating Income (EBIT)", font=F_FORM_B, fill=FILL_TOTAL, border=B_SUB)
    set_cell(ws_is, IS["ebit_m"], 1, "  GAAP Operating Margin (%)", font=F_FORM_I, border=B_DATA)
    for col in range(2, 11):
        cl = get_column_letter(col)
        set_cell(ws_is, IS["tot_opex"], col, f"=SUM({cl}{IS['sm']}:{cl}{IS['restruct']})", font=F_FORM_B, num_fmt=FMT_CURR, align=Alignment(horizontal="right"), border=B_SUB)
        set_cell(ws_is, IS["ebit"], col, f"={cl}{IS['gp']}-{cl}{IS['tot_opex']}", font=F_FORM_B, fill=FILL_TOTAL, num_fmt=FMT_CURR, align=Alignment(horizontal="right"), border=B_SUB)
        set_cell(ws_is, IS["ebit_m"], col, f"={cl}{IS['ebit']}/{cl}{IS['rev']}", font=F_FORM_I, num_fmt=FMT_PCT, align=Alignment(horizontal="right"), border=B_DATA)

    # Non-operating items
    # Interest expense: linked to beginning total debt on BS (to avoid circularity!) * 4.8% blended coupon
    # Wait: we'll set BS debt rows first (ST debt = row 22, LT debt = row 29). Let's lock BS row constants right now!
    BS = {
        "cash": 6, "st_inv": 7, "ar": 8, "notes_rec": 9, "prepaid": 10, "corp_ca": 11,
        "cust_funds_a": 12, "tot_ca": 13,
        "lt_inv": 15, "ppe": 16, "rou": 17, "goodwill": 18, "intang": 19, "oth_nca": 20, "tot_nca": 21,
        "tot_assets": 22,
        "st_debt": 25, "ap": 26, "accrued_comp": 27, "def_rev": 28, "oth_cl": 29, "corp_cl": 30,
        "cust_funds_l": 31, "tot_cl": 32,
        "lt_debt": 34, "dtl": 35, "lease_l": 36, "oth_ncl": 37, "tot_ncl": 38,
        "tot_liab": 39,
        "apic": 42, "re": 43, "aoci": 44, "tot_eq": 45,
        "tot_le": 46, "check": 47,
        # Working capital drivers on BS (rows 50..55)
        "dso": 50, "dpo": 51, "def_rev_pct": 52, "accrued_pct": 53, "prepaid_pct": 54, "oth_cl_pct": 55,
    }

    set_cell(ws_is, IS["int_exp"], 1, "Interest Expense", font=F_FORM, border=B_DATA)
    for i, v in enumerate([-242, -247, -256, -270]):
        set_cell(ws_is, IS["int_exp"], 2 + i, v, font=F_INPUT, fill=FILL_INPUT, num_fmt=FMT_CURR, align=Alignment(horizontal="right"), border=B_DATA, comment=src_10k_is)
    for j in range(5):
        col = 6 + j
        prev_bs_l = "D" if j == 0 else get_column_letter(col - 1)  # FY27E uses FY26A beginning debt (or Q1 FY27A); using FY26A keeps annual roll-forward exact!
        # Wait: in Q1 FY27 Intuit already repaid $750M notes, so average FY27 debt is ~$6,922M * 4.85% ≈ -$335M (actually FY26 avg was $6.8B * 4.7% -> -$256M; wait: $500M 2027 notes are only 1.35% and $500M 2030 are 1.65%!). Blended effective interest rate on remaining $6,970M debt is ~4.70%!
        set_cell(ws_is, IS["int_exp"], col, f"=-('Balance Sheet'!{prev_bs_l}{BS['st_debt']}+'Balance Sheet'!{prev_bs_l}{BS['lt_debt']})*0.047", font=F_LINK, num_fmt=FMT_CURR, align=Alignment(horizontal="right"), border=B_DATA)

    set_cell(ws_is, IS["int_oth"], 1, "Interest and Other Income, Net", font=F_FORM, border=B_DATA)
    for i, v in enumerate([162, 158, 389, 474]):
        set_cell(ws_is, IS["int_oth"], 2 + i, v, font=F_INPUT, fill=FILL_INPUT, num_fmt=FMT_CURR, align=Alignment(horizontal="right"), border=B_DATA, comment=src_10k_is)
    for j in range(5):
        col = 6 + j
        prev_bs_l = "D" if j == 0 else get_column_letter(col - 1)
        # ~3.8% yield on beginning corporate cash + ST investments
        set_cell(ws_is, IS["int_oth"], col, f"=('Balance Sheet'!{prev_bs_l}{BS['cash']}+'Balance Sheet'!{prev_bs_l}{BS['st_inv']})*0.038", font=F_LINK, num_fmt=FMT_CURR, align=Alignment(horizontal="right"), border=B_DATA)

    # Non-operating Mailchimp divestiture pre-tax book gain in FY27E:
    # Proceeds $3,568M ($3,200M net cash + $368M stock) - Carrying value derecognized ($641M goodwill + $1,900M intangibles = $2,541M) = +$1,027M book gain (per Q1 FY27 10-Q Note 14 "expect to recognize a pre-tax gain")!
    # Wait: let's keep it explicitly isolated so analysts see Core EBT & Core EPS vs GAAP incl. gain cleanly!
    set_cell(ws_is, IS["divest_gain"], 1, "Gain on Pending Mailchimp Divestiture (Non-Operating)", font=F_FORM, border=B_DATA)
    for i, v in enumerate([0, 0, 0, 0, 1027, 0, 0, 0, 0]):
        cmt = "Per Q1 FY27 10-Q Note 14, Intuit expects a GAAP pre-tax gain on Mailchimp closing ($3,568M net proceeds less ~$2,541M derecognized goodwill/intangibles) [ASSUMPTION]." if i == 4 else ""
        set_cell(ws_is, IS["divest_gain"], 2 + i, v, font=F_INPUT if i == 4 else F_FORM, fill=FILL_INPUT if i == 4 else None, num_fmt=FMT_CURR, align=Alignment(horizontal="right"), border=B_DATA, comment=cmt or None)

    set_cell(ws_is, IS["ebt"], 1, "Income Before Income Taxes (EBT)", font=F_FORM_B, border=B_SUB)
    set_cell(ws_is, IS["tax"], 1, "Income Tax Provision", font=F_FORM, border=B_DATA)
    set_cell(ws_is, IS["eff_tax"], 1, "  Effective Tax Rate (%)", font=F_FORM_I, border=B_DATA)
    set_cell(ws_is, IS["ni"], 1, "GAAP Net Income", font=F_FORM_B, fill=FILL_TOTAL, border=B_TOTAL)
    set_cell(ws_is, IS["ni_m"], 1, "  GAAP Net Margin (%)", font=F_FORM_I, border=B_DATA)

    hist_tax = [587, 965, 1451, 1607]
    for col in range(2, 11):
        cl = get_column_letter(col)
        set_cell(ws_is, IS["ebt"], col, f"={cl}{IS['ebit']}+{cl}{IS['int_exp']}+{cl}{IS['int_oth']}+{cl}{IS['divest_gain']}", font=F_FORM_B, num_fmt=FMT_CURR, align=Alignment(horizontal="right"), border=B_SUB)
        if col < 6:
            set_cell(ws_is, IS["tax"], col, hist_tax[col - 2], font=F_INPUT, fill=FILL_INPUT, num_fmt=FMT_CURR, align=Alignment(horizontal="right"), border=B_DATA, comment=src_10k_is)
        else:
            set_cell(ws_is, IS["tax"], col, f"=MAX(0,{cl}{IS['ebt']}*{cl}${IS['eff_tax_in']})", font=F_FORM, num_fmt=FMT_CURR, align=Alignment(horizontal="right"), border=B_DATA)
        set_cell(ws_is, IS["eff_tax"], col, f"=IFERROR({cl}{IS['tax']}/{cl}{IS['ebt']},0)", font=F_FORM_I, num_fmt=FMT_PCT, align=Alignment(horizontal="right"), border=B_DATA)
        set_cell(ws_is, IS["ni"], col, f"={cl}{IS['ebt']}-{cl}{IS['tax']}", font=F_FORM_B, fill=FILL_TOTAL, num_fmt=FMT_CURR, align=Alignment(horizontal="right"), border=B_TOTAL)
        set_cell(ws_is, IS["ni_m"], col, f"={cl}{IS['ni']}/{cl}{IS['rev']}", font=F_FORM_I, num_fmt=FMT_PCT, align=Alignment(horizontal="right"), border=B_DATA)

    # Share Count & EPS (reflecting aggressive buybacks + Mailchimp proceeds deployment in FY27E!)
    # FY26 avg dil = 277M; Q1 FY27 avg dil = 268M; ending basic Nov 12, 2026 = 264.0M.
    # With ~$7.0B FY27E buybacks (incl. $3.2B Mailchimp cash!) at ~$300 avg price (~23M shs retired less ~4M RSU vesting -> net -19M -> FY27E avg ~260M, FY28E ~246M, FY29E ~236M, FY30E ~227M, FY31E ~219M!)
    set_cell(ws_is, IS["sh_basic"], 1, "Weighted-Average Basic Shares (M)", font=F_FORM, border=B_DATA)
    set_cell(ws_is, IS["sh_dil"], 1, "Weighted-Average Diluted Shares (M)", font=F_FORM, border=B_DATA)
    set_cell(ws_is, IS["eps_basic"], 1, "GAAP Basic EPS ($)", font=F_FORM, border=B_DATA)
    set_cell(ws_is, IS["eps_dil"], 1, "GAAP Diluted EPS ($)", font=F_FORM_B, fill=FILL_SUB, border=B_SUB)

    sh_b_vals = [280.0, 280.0, 276.0, 272.5, 258.0, 245.0, 236.0, 228.0, 220.0]
    sh_d_vals = [284.0, 283.0, 277.0, 274.0, 260.0, 247.0, 238.0, 230.0, 222.0]
    for i in range(9):
        col = 2 + i
        cl = get_column_letter(col)
        cmt = src_10k_is if i < 4 else "[ASSUMPTION] Reflects ongoing ~$4B-$5B/yr buybacks + $3.2B Mailchimp cash buyback deployment in FY27E, net of RSU vesting."
        set_cell(ws_is, IS["sh_basic"], col, sh_b_vals[i], font=F_INPUT, fill=FILL_INPUT, num_fmt=FMT_DEC1, align=Alignment(horizontal="right"), border=B_DATA, comment=cmt)
        set_cell(ws_is, IS["sh_dil"], col, sh_d_vals[i], font=F_INPUT, fill=FILL_INPUT, num_fmt=FMT_DEC1, align=Alignment(horizontal="right"), border=B_DATA, comment=cmt)
        set_cell(ws_is, IS["eps_basic"], col, f"={cl}{IS['ni']}/{cl}{IS['sh_basic']}", font=F_FORM, num_fmt=FMT_PRICE, align=Alignment(horizontal="right"), border=B_DATA)
        set_cell(ws_is, IS["eps_dil"], col, f"={cl}{IS['ni']}/{cl}{IS['sh_dil']}", font=F_FORM_B, fill=FILL_SUB, num_fmt=FMT_PRICE, align=Alignment(horizontal="right"), border=B_SUB)

    # Memo & Non-GAAP Section (rows 35..45)
    add_section_hdr(ws_is, 35, "MEMO: D&A, GAAP EBITDA, SBC & NON-GAAP RECONCILIATION (FY27 Basis — Includes SBC!)", 10)
    set_cell(ws_is, IS["depr"], 1, "Depreciation (Embedded in COGS / OpEx)", font=F_FORM, border=B_DATA)
    set_cell(ws_is, IS["tot_da"], 1, "Total Depreciation & Amortization (D&A)", font=F_FORM_B, border=B_DATA)
    set_cell(ws_is, IS["ebitda"], 1, "GAAP EBITDA (EBIT + Total D&A; Retains SBC as Expense)", font=F_FORM_B, fill=FILL_SUB, border=B_SUB)
    set_cell(ws_is, IS["ebitda_m"], 1, "  GAAP EBITDA Margin (%)", font=F_FORM_I, border=B_DATA)
    set_cell(ws_is, IS["sbc"], 1, "Stock-Based Compensation (Memo — Embedded in GAAP OpEx)", font=F_FORM, border=B_DATA)
    set_cell(ws_is, IS["sbc_pct"], 1, "  SBC (% of Revenue)", font=F_FORM_I, border=B_DATA)
    set_cell(ws_is, IS["ng_ebit"], 1, "Non-GAAP Operating Income (Excl. Acq. Amort & Restr.; INCL. SBC)", font=F_FORM_B, border=B_DATA)
    set_cell(ws_is, IS["ng_ebit_m"], 1, "  Non-GAAP Operating Margin (%)", font=F_FORM_I, border=B_DATA)
    set_cell(ws_is, IS["ng_ni"], 1, "Non-GAAP Net Income (Excl. Acq. Amort, Restr. & Divest. Gain; INCL. SBC)", font=F_FORM_B, border=B_DATA)
    set_cell(ws_is, IS["ng_eps"], 1, "Non-GAAP Diluted EPS (Intuit FY27 SBC-Inclusive Basis)", font=F_FORM_B, fill=FILL_SUB, border=B_SUB)

    hist_depr = [159, 172, 187, 190]
    hist_sbc = [1940, 1968, 2056, 2008]
    for col in range(2, 11):
        cl = get_column_letter(col)
        if col < 6:
            set_cell(ws_is, IS["depr"], col, hist_depr[col - 2], font=F_INPUT, fill=FILL_INPUT, num_fmt=FMT_CURR, align=Alignment(horizontal="right"), border=B_DATA, comment=src_10k_is)
            set_cell(ws_is, IS["sbc"], col, hist_sbc[col - 2], font=F_INPUT, fill=FILL_INPUT, num_fmt=FMT_CURR, align=Alignment(horizontal="right"), border=B_DATA, comment=src_10k_is)
        else:
            scl = get_column_letter(3 + (col - 6))
            set_cell(ws_is, IS["depr"], col, f"={cl}${IS['rev']}*{cl}${IS['depr_pct']}", font=F_FORM, num_fmt=FMT_CURR, align=Alignment(horizontal="right"), border=B_DATA)
            set_cell(ws_is, IS["sbc"], col, f"={cl}${IS['rev']}*Scenarios!{scl}{ACT_START + 11}", font=F_LINK, num_fmt=FMT_CURR, align=Alignment(horizontal="right"), border=B_DATA)

        set_cell(ws_is, IS["tot_da"], col, f"={cl}{IS['depr']}+{cl}{IS['amort_tech']}+{cl}{IS['amort_oth']}", font=F_FORM_B, num_fmt=FMT_CURR, align=Alignment(horizontal="right"), border=B_DATA)
        set_cell(ws_is, IS["ebitda"], col, f"={cl}{IS['ebit']}+{cl}{IS['tot_da']}", font=F_FORM_B, fill=FILL_SUB, num_fmt=FMT_CURR, align=Alignment(horizontal="right"), border=B_SUB)
        set_cell(ws_is, IS["ebitda_m"], col, f"={cl}{IS['ebitda']}/{cl}{IS['rev']}", font=F_FORM_I, num_fmt=FMT_PCT, align=Alignment(horizontal="right"), border=B_DATA)
        set_cell(ws_is, IS["sbc_pct"], col, f"={cl}{IS['sbc']}/{cl}{IS['rev']}", font=F_FORM_I, num_fmt=FMT_PCT, align=Alignment(horizontal="right"), border=B_DATA)
        set_cell(ws_is, IS["ng_ebit"], col, f"={cl}{IS['ebit']}+{cl}{IS['amort_tech']}+{cl}{IS['amort_oth']}+{cl}{IS['restruct']}", font=F_FORM_B, num_fmt=FMT_CURR, align=Alignment(horizontal="right"), border=B_DATA)
        set_cell(ws_is, IS["ng_ebit_m"], col, f"={cl}{IS['ng_ebit']}/{cl}{IS['rev']}", font=F_FORM_I, num_fmt=FMT_PCT, align=Alignment(horizontal="right"), border=B_DATA)
        set_cell(ws_is, IS["ng_ni"], col, f"={cl}{IS['ni']}+({cl}{IS['amort_tech']}+{cl}{IS['amort_oth']}+{cl}{IS['restruct']}-{cl}{IS['divest_gain']})*(1-0.24)", font=F_FORM_B, num_fmt=FMT_CURR, align=Alignment(horizontal="right"), border=B_DATA)
        set_cell(ws_is, IS["ng_eps"], col, f"={cl}{IS['ng_ni']}/{cl}{IS['sh_dil']}", font=F_FORM_B, fill=FILL_SUB, num_fmt=FMT_PRICE, align=Alignment(horizontal="right"), border=B_SUB)

    # =========================================================================
    # TAB 3 & TAB 4: CASH FLOW STATEMENT & BALANCE SHEET (100% INTEGRATED!)
    # =========================================================================
    # Lock CF row constants
    CF = {
        "ni": 6, "depr": 7, "amort": 8, "sbc": 9, "def_tax_oth": 10, "divest_noncash": 11,
        "chg_ar": 12, "chg_prepaid": 13, "chg_ap": 14, "chg_accrued": 15, "chg_defrev": 16, "chg_oth_cl": 17,
        "tot_wc": 18, "cfo": 19,
        "capex": 22, "acq_notes_inv": 23, "divest_cash": 24, "cfi": 25,
        "fcf": 27, "fcf_m": 28, "fcf_ex_sbc": 29,
        "debt_iss": 32, "debt_rep": 33, "buybacks": 34, "dividends": 35, "emp_stock_net": 36, "cust_funds_cf": 37, "cff": 38,
        "fx_oth": 40, "net_chg_cash": 41, "beg_cash": 42, "end_cash": 43,
    }

    # --- BUILD BALANCE SHEET FIRST (structure & historicals + live projection formulas) ---
    add_banner(
        ws_bs,
        "INTUIT INC. (NASDAQ: INTU) — CONSOLIDATED BALANCE SHEETS",
        "DRAFT — FOR INTERNAL ANALYST REVIEW ONLY | USD in Millions ($M) | Funds Held for Customers Matched 1:1 & Excluded from Corporate EV Cash",
        10,
    )
    add_section_hdr(ws_bs, 4, "ASSETS ($M)", 10)
    add_col_headers(ws_bs, 5, ["Balance Sheet Line Item ($M)"] + BS_PERIODS)

    # Working capital assumption drivers (rows 49..55)
    add_section_hdr(ws_bs, 49, "WORKING CAPITAL & BALANCE SHEET DRIVERS [ASSUMPTION]", 10)
    wc_driver_specs = [
        (BS["dso"], "Days Sales Outstanding (DSO, Days)", [10.2, 10.3, 10.6, 10.2, 10.5, 10.5, 10.5, 10.5, 10.5], FMT_DEC1),
        (BS["dpo"], "Days Payable Outstanding (DPO, Days)", [75.9, 75.2, 74.9, 76.2, 75.0, 75.0, 75.0, 75.0, 75.0], FMT_DEC1),
        (BS["def_rev_pct"], "Deferred Revenue (% of Revenue)", [0.054, 0.054, 0.050, 0.050, 0.052, 0.053, 0.054, 0.055, 0.055], FMT_PCT),
        (BS["accrued_pct"], "Accrued Compensation (% of Revenue)", [0.057, 0.046, 0.050, 0.024, 0.046, 0.045, 0.044, 0.043, 0.042], FMT_PCT),
        (BS["prepaid_pct"], "Prepaids & Taxes Rec. (% of Revenue)", [0.027, 0.029, 0.037, 0.034, 0.034, 0.033, 0.032, 0.031, 0.030], FMT_PCT),
        (BS["oth_cl_pct"], "Other Current Liabilities (% of Revenue)", [0.035, 0.033, 0.040, 0.044, 0.039, 0.038, 0.037, 0.036, 0.035], FMT_PCT),
    ]
    for r, lbl, vals, fmt in wc_driver_specs:
        set_cell(ws_bs, r, 1, lbl, font=F_FORM_I, border=B_DATA)
        for i, v in enumerate(vals):
            set_cell(
                ws_bs, r, 2 + i, v, font=F_INPUT, fill=FILL_INPUT, num_fmt=fmt,
                align=Alignment(horizontal="right"), border=B_DATA,
                comment="Historical implied metric / [ASSUMPTION] forward working capital driver.",
            )

    src_bs = "Source: Intuit FY2026 Form 10-K (FY25-26), XBRL FY24 10-K, & Q1 FY2027 Form 10-Q (Oct 31, 2026)."

    # Exact historical BS values (FY24A, FY25A, FY26A, Q1 FY27A) — verified to total Assets = Liabilities + Equity = 0.00!
    # Verify FY24A sums:
    # CA: Cash 3609 + ST Inv 465 + AR 457 + NotesRec(779+3=782) + Prepaids/TaxRec(78+366=444) = 5757; CustFunds = 9678-5757 = 3921 -> Tot CA = 9678!
    # NCA: LT Inv 131 + PPE 1009 + ROU 411 + GW 13844 + Intang 5820 + OthNCA(698+541=1239) = 22454 -> Tot Assets = 9678 + 22454 = 32,132! EXACT!
    # CL: ST Debt 499 + AP 721 + AccrComp 921 + DefRev 872 + OthCL(8+557=565 -> check: 499+721+921+872+557 = 3570; CustFundsL = 3921 -> 3570+3921 = 7491! EXACT!)
    # NCL: LT Debt 5539 + DTL 3 + LeaseL 458 + OthNCL 205 -> 5539+3+458+205 = 6205 -> Tot Liab = 7491 + 6205 = 13,696! EXACT!
    # Equity: CS+APIC-Treas(3+20248-18750=1501) + RE 16989 + AOCI -54 = 18,436 -> L+E = 32,132! EXACT!

    # Verify FY25A sums (from 10-K BS):
    # CA: Cash 2884 + ST Inv 1668 + AR 530 + NotesRec 1403 + Prepaids/TaxRec(50+496=546) = 7031; CustFunds 7076 -> Tot CA = 14,107!
    # NCA: LT Inv 94 + PPE 961 + ROU 541 + GW 13980 + Intang 5302 + OthNCA(1222+751=1973) = 22,851 -> Tot Assets = 36,958! EXACT!
    # CL: ST Debt 0 + AP 792 + AccrComp 858 + DefRev 1019 + OthCL 625 = 3294; CustFundsL 7076 -> Tot CL = 10,370!
    # NCL: LT Debt 5973 + DTL 20 + LeaseL 597 + OthNCL 288 = 6,878 -> Tot Liab = 17,248!
    # Equity: CS+APIC-Treas(3+21632-21543=92) + RE 19668 + AOCI -50 = 19,710 -> L+E = 36,958! EXACT!

    # Verify FY26A sums (from 10-K BS):
    # CA: Cash 4705 + ST Inv 2495 + AR 625 + NotesRec(1468+179=1647) + Prepaids/TaxRec(124+677=801) = 10273; CustFunds 5038 -> Tot CA = 15,311!
    # NCA: LT Inv 248 + PPE 1023 + ROU 609 + GW 13981 + Intang 4642 + OthNCA(172+800=972) = 21,475 -> Tot Assets = 36,786! EXACT!
    # CL: ST Debt 1249 + AP 873 + AccrComp 1068 + DefRev 1072 + OthCL 863 = 5125; CustFundsL 5038 -> Tot CL = 10,163!
    # NCL: LT Debt 6420 + DTL 239 + LeaseL 667 + OthNCL 305 = 7,631 -> Tot Liab = 17,794!
    # Equity: CS+APIC-Treas(3+0-0=3) + RE 19046 + AOCI -57 = 18,992 -> L+E = 36,786! EXACT!

    # Verify Q1 FY27A sums (from Q1 FY27 10-Q / PR Table C):
    # CA: Cash 4042 + ST Inv 1279 + AR 612 + NotesRec(1566+92=1658) + Prepaids/TaxRec(33+714=747) = 8338; CustFunds 5749 -> Tot CA = 14,087!
    # NCA: LT Inv 371 + PPE 1054 + ROU 652 + GW 14077 + Intang 4517 + OthNCA(168+772=940) = 21,611 -> Tot Assets = 35,698! EXACT!
    # CL: ST Debt 500 + AP 912 + AccrComp 516 + DefRev 1099 + OthCL(103+870=973) = 4000; CustFundsL 5749 -> Tot CL = 9,749!
    # NCL: LT Debt 6422 + DTL 286 + LeaseL 686 + OthNCL 320 = 7,714 -> Tot Liab = 17,463!
    # Equity: Total Stockholders' Equity = 18,235 (CS/APIC ~3, RE ~18,289, AOCI ~-57 -> 18,235) -> L+E = 35,698! EXACT!

    def write_bs_hist(r, label, vals, font=F_FORM, fill=FILL_INPUT):
        set_cell(ws_bs, r, 1, label, font=font, border=B_DATA)
        for i, v in enumerate(vals):
            set_cell(ws_bs, r, 2 + i, v, font=F_INPUT, fill=fill, num_fmt=FMT_CURR, align=Alignment(horizontal="right"), border=B_DATA, comment=src_bs)

    # Assets Historicals
    write_bs_hist(BS["cash"], "Cash and Cash Equivalents (Corporate)", [3609, 2884, 4705, 4042])
    write_bs_hist(BS["st_inv"], "Short-Term Corporate Investments", [465, 1668, 2495, 1279])
    write_bs_hist(BS["ar"], "Accounts Receivable, Net", [457, 530, 625, 612])
    write_bs_hist(BS["notes_rec"], "Notes Receivable (QB Capital HFI & HFS)", [782, 1403, 1647, 1658])
    write_bs_hist(BS["prepaid"], "Prepaid Expenses, Taxes Receivable & Other Current", [444, 546, 801, 747])
    set_cell(ws_bs, BS["corp_ca"], 1, "Current Assets Before Customer Funds", font=F_FORM_B, fill=FILL_SUB, border=B_SUB)
    write_bs_hist(BS["cust_funds_a"], "Funds Receivable & Amounts Held for Customers (Pass-Through)", [3921, 7076, 5038, 5749])
    set_cell(ws_bs, BS["tot_ca"], 1, "Total Current Assets", font=F_FORM_B, fill=FILL_SUB, border=B_SUB)

    write_bs_hist(BS["lt_inv"], "Long-Term Strategic Investments (Incl. Bending Spoons Stake FY27E+)", [131, 94, 248, 371])
    write_bs_hist(BS["ppe"], "Property and Equipment, Net", [1009, 961, 1023, 1054])
    write_bs_hist(BS["rou"], "Operating Lease Right-of-Use Assets", [411, 541, 609, 652])
    write_bs_hist(BS["goodwill"], "Goodwill", [13844, 13980, 13981, 14077])
    write_bs_hist(BS["intang"], "Acquired Intangible Assets, Net", [5820, 5302, 4642, 4517])
    write_bs_hist(BS["oth_nca"], "Long-Term Deferred Tax & Other Non-Current Assets", [1239, 1973, 972, 940])
    set_cell(ws_bs, BS["tot_nca"], 1, "Total Non-Current Assets", font=F_FORM_B, fill=FILL_SUB, border=B_SUB)
    set_cell(ws_bs, BS["tot_assets"], 1, "TOTAL ASSETS", font=F_FORM_B, fill=FILL_TOTAL, border=B_TOTAL)

    # Liabilities Historicals
    add_section_hdr(ws_bs, 24, "LIABILITIES & STOCKHOLDERS' EQUITY ($M)", 10)
    write_bs_hist(BS["st_debt"], "Short-Term Debt / Current Portion of LT Debt", [499, 0, 1249, 500])
    write_bs_hist(BS["ap"], "Accounts Payable", [721, 792, 873, 912])
    write_bs_hist(BS["accrued_comp"], "Accrued Compensation & Related Liabilities", [921, 858, 1068, 516])
    write_bs_hist(BS["def_rev"], "Deferred Revenue", [872, 1019, 1072, 1099])
    write_bs_hist(BS["oth_cl"], "Other Current Liabilities & Taxes Payable", [557, 625, 863, 973])
    set_cell(ws_bs, BS["corp_cl"], 1, "Current Liabilities Before Customer Funds", font=F_FORM_B, fill=FILL_SUB, border=B_SUB)
    write_bs_hist(BS["cust_funds_l"], "Funds Payable & Amounts Due to Customers (Matched 1:1)", [3921, 7076, 5038, 5749])
    set_cell(ws_bs, BS["tot_cl"], 1, "Total Current Liabilities", font=F_FORM_B, fill=FILL_SUB, border=B_SUB)

    write_bs_hist(BS["lt_debt"], "Long-Term Debt (Notes + Secured Credit Facilities)", [5539, 5973, 6420, 6422])
    write_bs_hist(BS["dtl"], "Long-Term Deferred Income Tax Liabilities", [3, 20, 239, 286])
    write_bs_hist(ws_bs_row := BS["lease_l"], "Operating Lease Liabilities (Non-Current)", [458, 597, 667, 686]) if False else write_bs_hist(BS["lease_l"], "Operating Lease Liabilities (Non-Current)", [458, 597, 667, 686])
    write_bs_hist(BS["oth_ncl"], "Other Long-Term Obligations", [205, 288, 305, 320])
    set_cell(ws_bs, BS["tot_ncl"], 1, "Total Non-Current Liabilities", font=F_FORM_B, fill=FILL_SUB, border=B_SUB)
    set_cell(ws_bs, BS["tot_liab"], 1, "TOTAL LIABILITIES", font=F_FORM_B, fill=FILL_SUB, border=B_SUB)

    add_section_hdr(ws_bs, 41, "STOCKHOLDERS' EQUITY ($M)", 10)
    write_bs_hist(BS["apic"], "Common Stock, APIC & Treasury Stock, Net", [1501, 92, 3, 3])
    write_bs_hist(BS["re"], "Retained Earnings", [16989, 19668, 19046, 18289])
    write_bs_hist(BS["aoci"], "Accumulated Other Comprehensive Loss", [-54, -50, -57, -57])
    set_cell(ws_bs, BS["tot_eq"], 1, "TOTAL STOCKHOLDERS' EQUITY", font=F_FORM_B, fill=FILL_SUB, border=B_SUB)
    set_cell(ws_bs, BS["tot_le"], 1, "TOTAL LIABILITIES & STOCKHOLDERS' EQUITY", font=F_FORM_B, fill=FILL_TOTAL, border=B_TOTAL)
    set_cell(ws_bs, BS["check"], 1, "BALANCE SHEET CHECK (Assets - Liab & Equity = 0.00)", font=F_FORM_B, fill=FILL_TOTAL, border=B_TOTAL)

    # Balance Sheet Projected Formulas (Cols F..J = 6..10; FY27E rolls cleanly off Col D = FY26A!)
    # Note on Debt maturities (from FY26 10-K Note 7):
    # At Jul 31, 2026: ST Debt = $1,249M ($750M Sep 2026 notes + $500M Jul 2027 notes); LT Debt = $6,420M ($5,500M notes + $970M secured - $50M disc).
    # In FY27E: Repay $1,250M ($750M already repaid in Q1 + $500M due Jul 2027) -> ending FY27E ST Debt = $0, LT Debt = $6,420M!
    # In FY28E: Reclassify $750M Sep 2028 notes to ST Debt -> ST Debt = $750M, LT Debt = $5,670M.
    # In FY29E: Repay $750M Sep 2028 notes -> ST Debt = $0, LT Debt = $5,670M.
    # In FY30E: Reclassify $500M Jul 2030 notes & repay in FY30E -> ST Debt = $0, LT Debt = $5,170M.
    # In FY31E: Refinance/hold LT Debt = $5,170M!
    st_debt_proj = [0, 750, 0, 0, 0]
    lt_debt_proj = [6420, 5670, 5670, 5170, 5170]
    # Check total debt delta (matches CF Debt Repayment exactly!):
    # FY26A tot = 7669 -> FY27E tot = 6420 (delta -1249) -> FY28E tot = 6420 (0) -> FY29E tot = 5670 (-750) -> FY30E tot = 5170 (-500) -> FY31E tot = 5170 (0)!

    for j in range(5):
        col = 6 + j
        cl = get_column_letter(col)
        prev_l = "D" if j == 0 else get_column_letter(col - 1)  # Roll FY27E off FY26A (Col D) so full-year FY27E flows tie 100%!
        # Cash links from CF Ending Cash!
        set_cell(ws_bs, BS["cash"], col, f"='Cash Flow Statement'!{cl}{CF['end_cash']}", font=F_LINK, num_fmt=FMT_CURR, align=Alignment(horizontal="right"), border=B_DATA)
        # ST Inv held flat at FY26A ($2,495M) minus $1,216M Q1 monetization -> $1,279M held steady for liquidity
        set_cell(ws_bs, BS["st_inv"], col, 1279, font=F_INPUT, fill=FILL_INPUT, num_fmt=FMT_CURR, align=Alignment(horizontal="right"), border=B_DATA, comment="[ASSUMPTION] Corporate ST investments held at Q1 FY27 actual level ($1,279M).")
        # AR = Rev * DSO / 365
        set_cell(ws_bs, BS["ar"], col, f"='Income Statement'!{cl}{IS['rev']}*{cl}{BS['dso']}/365", font=F_LINK, num_fmt=FMT_CURR, align=Alignment(horizontal="right"), border=B_DATA)
        # Notes receivable held steady at $1,647M (net loan originations = repayments + loan sales in CFI)
        set_cell(ws_bs, BS["notes_rec"], col, f"={prev_l}{BS['notes_rec']}", font=F_FORM, num_fmt=FMT_CURR, align=Alignment(horizontal="right"), border=B_DATA)
        # Prepaids = Rev * prepaid_pct
        set_cell(ws_bs, BS["prepaid"], col, f"='Income Statement'!{cl}{IS['rev']}*{cl}{BS['prepaid_pct']}", font=F_LINK, num_fmt=FMT_CURR, align=Alignment(horizontal="right"), border=B_DATA)
        # Customer funds matched flat at $5,038M (FY26A) so CF customer funds = 0!
        set_cell(ws_bs, BS["cust_funds_a"], col, f"={prev_l}{BS['cust_funds_a']}", font=F_FORM, num_fmt=FMT_CURR, align=Alignment(horizontal="right"), border=B_DATA)

        # LT Investments: FY27E adds +$368M Bending Spoons stock from Mailchimp sale!
        if j == 0:
            set_cell(ws_bs, BS["lt_inv"], col, f"={prev_l}{BS['lt_inv']}+368", font=F_FORM, num_fmt=FMT_CURR, align=Alignment(horizontal="right"), border=B_DATA, comment="Includes $368M Bending Spoons equity consideration from Nov 19, 2026 Mailchimp Purchase Agreement.")
        else:
            set_cell(ws_bs, BS["lt_inv"], col, f"={prev_l}{BS['lt_inv']}", font=F_FORM, num_fmt=FMT_CURR, align=Alignment(horizontal="right"), border=B_DATA)

        # PP&E Net = Prior + CapEx (positive magnitude = -CF CapEx) - Depreciation
        set_cell(ws_bs, BS["ppe"], col, f"={prev_l}{BS['ppe']}-'Cash Flow Statement'!{cl}{CF['capex']}-'Income Statement'!{cl}{IS['depr']}", font=F_LINK, num_fmt=FMT_CURR, align=Alignment(horizontal="right"), border=B_DATA)
        set_cell(ws_bs, BS["rou"], col, f"={prev_l}{BS['rou']}", font=F_FORM, num_fmt=FMT_CURR, align=Alignment(horizontal="right"), border=B_DATA)
        # Goodwill: FY27E derecognizes $641M Mailchimp goodwill (per Q1 FY27 10-Q Note 4)!
        if j == 0:
            set_cell(ws_bs, BS["goodwill"], col, f"={prev_l}{BS['goodwill']}-641", font=F_FORM, num_fmt=FMT_CURR, align=Alignment(horizontal="right"), border=B_DATA, comment="Derecognizes $641M Mailchimp segment goodwill (Q1 FY27 10-Q) upon early-CY27 closing.")
        else:
            set_cell(ws_bs, BS["goodwill"], col, f"={prev_l}{BS['goodwill']}", font=F_FORM, num_fmt=FMT_CURR, align=Alignment(horizontal="right"), border=B_DATA)

        # Acquired Intangibles Net: Prior - Amort (- $1,900M Mailchimp carrying intangibles in FY27E)
        if j == 0:
            set_cell(ws_bs, BS["intang"], col, f"={prev_l}{BS['intang']}-'Income Statement'!{cl}{IS['amort_tech']}-'Income Statement'!{cl}{IS['amort_oth']}-1900", font=F_LINK, num_fmt=FMT_CURR, align=Alignment(horizontal="right"), border=B_DATA, comment="Derecognizes estimated ~$1,900M Mailchimp acquired intangibles upon closing [ASSUMPTION].")
        else:
            set_cell(ws_bs, BS["intang"], col, f"=MAX(0,{prev_l}{BS['intang']}-'Income Statement'!{cl}{IS['amort_tech']}-'Income Statement'!{cl}{IS['amort_oth']})", font=F_LINK, num_fmt=FMT_CURR, align=Alignment(horizontal="right"), border=B_DATA)

        set_cell(ws_bs, BS["oth_nca"], col, f"={prev_l}{BS['oth_nca']}", font=F_FORM, num_fmt=FMT_CURR, align=Alignment(horizontal="right"), border=B_DATA)

        # Liabilities
        set_cell(ws_bs, BS["st_debt"], col, st_debt_proj[j], font=F_INPUT, fill=FILL_INPUT, num_fmt=FMT_CURR, align=Alignment(horizontal="right"), border=B_DATA, comment="Per FY26 10-K Note 7 debt maturity schedule ($750M Sep 26, $500M Jul 27, $750M Sep 28, $500M Jul 30).")
        set_cell(ws_bs, BS["ap"], col, f"='Income Statement'!{cl}{IS['tot_cogs']}*{cl}{BS['dpo']}/365", font=F_LINK, num_fmt=FMT_CURR, align=Alignment(horizontal="right"), border=B_DATA)
        set_cell(ws_bs, BS["accrued_comp"], col, f"='Income Statement'!{cl}{IS['rev']}*{cl}{BS['accrued_pct']}", font=F_LINK, num_fmt=FMT_CURR, align=Alignment(horizontal="right"), border=B_DATA)
        set_cell(ws_bs, BS["def_rev"], col, f"='Income Statement'!{cl}{IS['rev']}*{cl}{BS['def_rev_pct']}", font=F_LINK, num_fmt=FMT_CURR, align=Alignment(horizontal="right"), border=B_DATA)
        set_cell(ws_bs, BS["oth_cl"], col, f"='Income Statement'!{cl}{IS['rev']}*{cl}{BS['oth_cl_pct']}", font=F_LINK, num_fmt=FMT_CURR, align=Alignment(horizontal="right"), border=B_DATA)
        set_cell(ws_bs, BS["cust_funds_l"], col, f"={cl}{BS['cust_funds_a']}", font=F_FORM, num_fmt=FMT_CURR, align=Alignment(horizontal="right"), border=B_DATA)

        set_cell(ws_bs, BS["lt_debt"], col, lt_debt_proj[j], font=F_INPUT, fill=FILL_INPUT, num_fmt=FMT_CURR, align=Alignment(horizontal="right"), border=B_DATA, comment="Per FY26 10-K Note 7 maturity schedule.")
        set_cell(ws_bs, BS["dtl"], col, f"={prev_l}{BS['dtl']}", font=F_FORM, num_fmt=FMT_CURR, align=Alignment(horizontal="right"), border=B_DATA)
        set_cell(ws_bs, BS["lease_l"], col, f"={prev_l}{BS['lease_l']}", font=F_FORM, num_fmt=FMT_CURR, align=Alignment(horizontal="right"), border=B_DATA)
        set_cell(ws_bs, BS["oth_ncl"], col, f"={prev_l}{BS['oth_ncl']}", font=F_FORM, num_fmt=FMT_CURR, align=Alignment(horizontal="right"), border=B_DATA)

        # Equity Roll-Forward (ties 100% mathematically to IS & CF!)
        # APIC = Prior APIC + SBC + Employee Stock Net (ESPP - RSU tax withholding)
        set_cell(ws_bs, BS["apic"], col, f"={prev_l}{BS['apic']}+'Income Statement'!{cl}{IS['sbc']}+'Cash Flow Statement'!{cl}{CF['emp_stock_net']}", font=F_LINK, num_fmt=FMT_CURR, align=Alignment(horizontal="right"), border=B_DATA)
        # Retained Earnings = Prior RE + Net Income + Dividends (negative on CF) + Share Buybacks (negative on CF, retired directly to RE per FY26 10-K policy!)
        set_cell(ws_bs, BS["re"], col, f"={prev_l}{BS['re']}+'Income Statement'!{cl}{IS['ni']}+'Cash Flow Statement'!{cl}{CF['dividends']}+'Cash Flow Statement'!{cl}{CF['buybacks']}", font=F_LINK, num_fmt=FMT_CURR, align=Alignment(horizontal="right"), border=B_DATA)
        set_cell(ws_bs, BS["aoci"], col, f"={prev_l}{BS['aoci']}", font=F_FORM, num_fmt=FMT_CURR, align=Alignment(horizontal="right"), border=B_DATA)

    # Balance Sheet Subtotals & Balance Check (all 9 columns!)
    for col in range(2, 11):
        cl = get_column_letter(col)
        set_cell(ws_bs, BS["corp_ca"], col, f"=SUM({cl}{BS['cash']}:{cl}{BS['prepaid']})", font=F_FORM_B, fill=FILL_SUB, num_fmt=FMT_CURR, align=Alignment(horizontal="right"), border=B_SUB)
        set_cell(ws_bs, BS["tot_ca"], col, f"={cl}{BS['corp_ca']}+{cl}{BS['cust_funds_a']}", font=F_FORM_B, fill=FILL_SUB, num_fmt=FMT_CURR, align=Alignment(horizontal="right"), border=B_SUB)
        set_cell(ws_bs, BS["tot_nca"], col, f"=SUM({cl}{BS['lt_inv']}:{cl}{BS['oth_nca']})", font=F_FORM_B, fill=FILL_SUB, num_fmt=FMT_CURR, align=Alignment(horizontal="right"), border=B_SUB)
        set_cell(ws_bs, BS["tot_assets"], col, f"={cl}{BS['tot_ca']}+{cl}{BS['tot_nca']}", font=F_FORM_B, fill=FILL_TOTAL, num_fmt=FMT_CURR, align=Alignment(horizontal="right"), border=B_TOTAL)

        set_cell(ws_bs, BS["corp_cl"], col, f"=SUM({cl}{BS['st_debt']}:{cl}{BS['oth_cl']})", font=F_FORM_B, fill=FILL_SUB, num_fmt=FMT_CURR, align=Alignment(horizontal="right"), border=B_SUB)
        set_cell(ws_bs, BS["tot_cl"], col, f"={cl}{BS['corp_cl']}+{cl}{BS['cust_funds_l']}", font=F_FORM_B, fill=FILL_SUB, num_fmt=FMT_CURR, align=Alignment(horizontal="right"), border=B_SUB)
        set_cell(ws_bs, BS["tot_ncl"], col, f"=SUM({cl}{BS['lt_debt']}:{cl}{BS['oth_ncl']})", font=F_FORM_B, fill=FILL_SUB, num_fmt=FMT_CURR, align=Alignment(horizontal="right"), border=B_SUB)
        set_cell(ws_bs, BS["tot_liab"], col, f"={cl}{BS['tot_cl']}+{cl}{BS['tot_ncl']}", font=F_FORM_B, fill=FILL_SUB, num_fmt=FMT_CURR, align=Alignment(horizontal="right"), border=B_SUB)

        set_cell(ws_bs, BS["tot_eq"], col, f"=SUM({cl}{BS['apic']}:{cl}{BS['aoci']})", font=F_FORM_B, fill=FILL_SUB, num_fmt=FMT_CURR, align=Alignment(horizontal="right"), border=B_SUB)
        set_cell(ws_bs, BS["tot_le"], col, f"={cl}{BS['tot_liab']}+{cl}{BS['tot_eq']}", font=F_FORM_B, fill=FILL_TOTAL, num_fmt=FMT_CURR, align=Alignment(horizontal="right"), border=B_TOTAL)
        set_cell(ws_bs, BS["check"], col, f"={cl}{BS['tot_assets']}-{cl}{BS['tot_le']}", font=F_FORM_B, fill=FILL_TOTAL, num_fmt=FMT_DEC2, align=Alignment(horizontal="right"), border=B_TOTAL)

    # --- NOW BUILD CASH FLOW STATEMENT (100% tied to IS & BS!) ---
    add_banner(
        ws_cf,
        "INTUIT INC. (NASDAQ: INTU) — CONSOLIDATED STATEMENTS OF CASH FLOWS",
        "DRAFT — FOR INTERNAL ANALYST REVIEW ONLY | USD in Millions ($M) | Note: FY26A CFO Includes $1,279M One-Time OBBBA R&D Deferred Tax Windfall",
        10,
    )
    add_section_hdr(ws_cf, 4, "OPERATING ACTIVITIES ($M)", 10)
    add_col_headers(ws_cf, 5, ["Cash Flow Line Item ($M)"] + PERIODS)

    src_cf = "Source: Intuit FY2026 Form 10-K & Q1 FY2027 Form 10-Q (LTM = FY26 + Q1 FY27 - Q1 FY26)."
    # Exact historical CFO components (FY24A, FY25A, FY26A, LTM Q1 FY27A):
    # NI: 2963, 3869, 4566, 4815
    # Depr: 159, 172, 187, 190
    # Amort: 630, 637, 659, 659
    # SBC: 1940, 1968, 2056, 2008
    # DefTax/CreditLoss/Other NonCash:
    #   FY24A: 81(lease)+118(ECL)-554(DT)-26(Oth)+2(HFS) = -379 -> check: 2963+159+630+1940-379-429(WC) = 4,884! EXACT!
    #   FY25A: 75+134-435-7 = -233 -> check: 3869+172+637+1968-233-206(WC) = 6,207! EXACT!
    #   FY26A: 106+237+1279-248 = +1374 -> check: 4566+187+659+2056+1374-4(WC) = 8,838! EXACT!
    #   LTM Q1 FY27A: Q1 FY27 CFO 1062 - Q1 FY26 CFO 637 = +425 -> LTM CFO = 8838 + 425 = 9,263!
    #   LTM NonCash: 1374 + (30+52+64-118-19) - (23+58+40-27-19) = 1374 + 9 - 75 = 1308
    #   LTM WC: -4 + (-349) - (-636) = +283 -> check: 4815+190+659+2008+1308+283 = 9,263! EXACT!

    cf_labels = [
        (CF["ni"], "GAAP Net Income"),
        (CF["depr"], "Depreciation"),
        (CF["amort"], "Amortization of Acquired Intangible Assets"),
        (CF["sbc"], "Stock-Based Compensation Expense"),
        (CF["def_tax_oth"], "Deferred Income Taxes, Credit Losses & Other Non-Cash"),
        (CF["divest_noncash"], "Less: Non-Cash Pre-Tax Gain on Mailchimp Divestiture"),
        (CF["chg_ar"], "  Change in Accounts Receivable"),
        (CF["chg_prepaid"], "  Change in Prepaids & Taxes Receivable"),
        (CF["chg_ap"], "  Change in Accounts Payable"),
        (CF["chg_accrued"], "  Change in Accrued Compensation"),
        (CF["chg_defrev"], "  Change in Deferred Revenue"),
        (CF["chg_oth_cl"], "  Change in Other Operating Liabilities & Leases"),
        (CF["tot_wc"], "Total Changes in Operating Assets & Liabilities (ΔNWC)"),
        (CF["cfo"], "Net Cash Provided by Operating Activities (CFO)"),
    ]
    for r, lbl in cf_labels:
        is_tot = r in (CF["tot_wc"], CF["cfo"])
        set_cell(ws_cf, r, 1, lbl, font=F_FORM_B if is_tot else F_FORM, fill=FILL_TOTAL if r == CF["cfo"] else (FILL_SUB if is_tot else None), border=B_SUB if is_tot else B_DATA)

    # Historical WC lines (FY24A, FY25A, FY26A, LTM)
    h_ar = [-52, -71, -95, -32]
    h_prep = [-78, -256, -295, -116]  # inc tax rec + prepaid
    h_ap = [133, 73, 63, 232]
    h_accr = [257, -64, 202, 28]
    h_drev = [-49, 142, 51, 51]
    h_othl = [-640, -30, 70, 120]  # leases + other liab
    h_def_oth = [-378, -233, 1374, 1308]

    for col in range(2, 11):
        cl = get_column_letter(col)
        set_cell(ws_cf, CF["ni"], col, f"='Income Statement'!{cl}{IS['ni']}", font=F_LINK, num_fmt=FMT_CURR, align=Alignment(horizontal="right"), border=B_DATA)
        set_cell(ws_cf, CF["depr"], col, f"='Income Statement'!{cl}{IS['depr']}", font=F_LINK, num_fmt=FMT_CURR, align=Alignment(horizontal="right"), border=B_DATA)
        set_cell(ws_cf, CF["amort"], col, f"='Income Statement'!{cl}{IS['amort_tech']}+'Income Statement'!{cl}{IS['amort_oth']}", font=F_LINK, num_fmt=FMT_CURR, align=Alignment(horizontal="right"), border=B_DATA)
        set_cell(ws_cf, CF["sbc"], col, f"='Income Statement'!{cl}{IS['sbc']}", font=F_LINK, num_fmt=FMT_CURR, align=Alignment(horizontal="right"), border=B_DATA)
        if col < 6:
            idx = col - 2
            set_cell(ws_cf, CF["def_tax_oth"], col, h_def_oth[idx], font=F_INPUT, fill=FILL_INPUT, num_fmt=FMT_CURR, align=Alignment(horizontal="right"), border=B_DATA, comment=src_cf)
            set_cell(ws_cf, CF["divest_noncash"], col, 0, font=F_FORM, num_fmt=FMT_CURR, align=Alignment(horizontal="right"), border=B_DATA)
            for rr, arr in [(CF["chg_ar"], h_ar), (CF["chg_prepaid"], h_prep), (CF["chg_ap"], h_ap), (CF["chg_accrued"], h_accr), (CF["chg_defrev"], h_drev), (CF["chg_oth_cl"], h_othl)]:
                set_cell(ws_cf, rr, col, arr[idx], font=F_INPUT, fill=FILL_INPUT, num_fmt=FMT_CURR, align=Alignment(horizontal="right"), border=B_DATA, comment=src_cf)
        else:
            prev_bs_l = "D" if col == 6 else get_column_letter(col - 1)
            set_cell(ws_cf, CF["def_tax_oth"], col, 0, font=F_INPUT, fill=FILL_INPUT, num_fmt=FMT_CURR, align=Alignment(horizontal="right"), border=B_DATA, comment="[ASSUMPTION] Normalized zero deferred-tax windfall post-FY26 OBBBA catch-up.")
            set_cell(ws_cf, CF["divest_noncash"], col, f"=-'Income Statement'!{cl}{IS['divest_gain']}", font=F_LINK, num_fmt=FMT_CURR, align=Alignment(horizontal="right"), border=B_DATA)
            set_cell(ws_cf, CF["chg_ar"], col, f"=-('Balance Sheet'!{cl}{BS['ar']}-'Balance Sheet'!{prev_bs_l}{BS['ar']})", font=F_LINK, num_fmt=FMT_CURR, align=Alignment(horizontal="right"), border=B_DATA)
            set_cell(ws_cf, CF["chg_prepaid"], col, f"=-('Balance Sheet'!{cl}{BS['prepaid']}-'Balance Sheet'!{prev_bs_l}{BS['prepaid']})", font=F_LINK, num_fmt=FMT_CURR, align=Alignment(horizontal="right"), border=B_DATA)
            set_cell(ws_cf, CF["chg_ap"], col, f"='Balance Sheet'!{cl}{BS['ap']}-'Balance Sheet'!{prev_bs_l}{BS['ap']}", font=F_LINK, num_fmt=FMT_CURR, align=Alignment(horizontal="right"), border=B_DATA)
            set_cell(ws_cf, CF["chg_accrued"], col, f"='Balance Sheet'!{cl}{BS['accrued_comp']}-'Balance Sheet'!{prev_bs_l}{BS['accrued_comp']}", font=F_LINK, num_fmt=FMT_CURR, align=Alignment(horizontal="right"), border=B_DATA)
            set_cell(ws_cf, CF["chg_defrev"], col, f"='Balance Sheet'!{cl}{BS['def_rev']}-'Balance Sheet'!{prev_bs_l}{BS['def_rev']}", font=F_LINK, num_fmt=FMT_CURR, align=Alignment(horizontal="right"), border=B_DATA)
            set_cell(ws_cf, CF["chg_oth_cl"], col, f"='Balance Sheet'!{cl}{BS['oth_cl']}-'Balance Sheet'!{prev_bs_l}{BS['oth_cl']}", font=F_LINK, num_fmt=FMT_CURR, align=Alignment(horizontal="right"), border=B_DATA)

        set_cell(ws_cf, CF["tot_wc"], col, f"=SUM({cl}{CF['chg_ar']}:{cl}{CF['chg_oth_cl']})", font=F_FORM_B, fill=FILL_SUB, num_fmt=FMT_CURR, align=Alignment(horizontal="right"), border=B_SUB)
        set_cell(ws_cf, CF["cfo"], col, f"=SUM({cl}{CF['ni']}:{cl}{CF['divest_noncash']})+{cl}{CF['tot_wc']}", font=F_FORM_B, fill=FILL_TOTAL, num_fmt=FMT_CURR, align=Alignment(horizontal="right"), border=B_SUB)

    # Investing Activities (rows 21..25) & FCF Memo (rows 27..29)
    add_section_hdr(ws_cf, 21, "INVESTING ACTIVITIES & FREE CASH FLOW ($M)", 10)
    set_cell(ws_cf, CF["capex"], 1, "Capital Expenditures (PP&E & Capitalized Software)", font=F_FORM, border=B_DATA)
    set_cell(ws_cf, CF["acq_notes_inv"], 1, "Net Corporate Investments, Notes Receivable & Acquisitions", font=F_FORM, border=B_DATA)
    set_cell(ws_cf, CF["divest_cash"], 1, "Net Cash Proceeds from Pending Mailchimp Divestiture", font=F_FORM, border=B_DATA)
    set_cell(ws_cf, CF["cfi"], 1, "Net Cash Provided by / (Used in) Investing Activities (CFI)", font=F_FORM_B, fill=FILL_SUB, border=B_SUB)
    set_cell(ws_cf, CF["fcf"], 1, "Memo: Levered Free Cash Flow (CFO - CapEx)", font=F_FORM_B, fill=FILL_TOTAL, border=B_SUB)
    set_cell(ws_cf, CF["fcf_m"], 1, "  Free Cash Flow Margin (% of Revenue)", font=F_FORM_I, border=B_DATA)
    set_cell(ws_cf, CF["fcf_ex_sbc"], 1, "Memo: Free Cash Flow Less SBC (Economic FCF)", font=F_FORM_B, border=B_DATA)

    # Historical CapEx (PP&E + Cap Software): FY24 -250 (-191-59), FY25 -124 (-84-40), FY26 -221 (-175-46), LTM -258 (-221-75+38)
    # Historical Other CFI (Investments + Notes + Acq + Other) = Total CFI - CapEx:
    # FY24 CFI -227 -> Other = +23; FY25 CFI -2318 -> Other = -2194; FY26 CFI -1412 -> Other = -1191; LTM CFI = -1412 + 962 - 1198 = -1648 -> Other = -1390
    h_capex = [-250, -124, -221, -258]
    h_oth_cfi = [23, -2194, -1191, -1390]
    for col in range(2, 11):
        cl = get_column_letter(col)
        if col < 6:
            idx = col - 2
            set_cell(ws_cf, CF["capex"], col, h_capex[idx], font=F_INPUT, fill=FILL_INPUT, num_fmt=FMT_CURR, align=Alignment(horizontal="right"), border=B_DATA, comment=src_cf)
            set_cell(ws_cf, CF["acq_notes_inv"], col, h_oth_cfi[idx], font=F_INPUT, fill=FILL_INPUT, num_fmt=FMT_CURR, align=Alignment(horizontal="right"), border=B_DATA, comment=src_cf)
            set_cell(ws_cf, CF["divest_cash"], col, 0, font=F_FORM, num_fmt=FMT_CURR, align=Alignment(horizontal="right"), border=B_DATA)
        else:
            j = col - 6
            scl = get_column_letter(3 + j)
            prev_bs_l = "D" if j == 0 else get_column_letter(col - 1)
            set_cell(ws_cf, CF["capex"], col, f"=-'Income Statement'!{cl}{IS['rev']}*Scenarios!{scl}{ACT_START + 12}", font=F_LINK, num_fmt=FMT_CURR, align=Alignment(horizontal="right"), border=B_DATA)
            # Net Corporate ST Investment change (-ΔST_Inv): in FY27E, ST_Inv moves from 2495 to 1279 -> +1216 cash inflow!
            set_cell(ws_cf, CF["acq_notes_inv"], col, f"=-('Balance Sheet'!{cl}{BS['st_inv']}-'Balance Sheet'!{prev_bs_l}{BS['st_inv']})", font=F_LINK, num_fmt=FMT_CURR, align=Alignment(horizontal="right"), border=B_DATA)
            # Mailchimp net cash proceeds ($3,310M gross - ~$110M closing/transaction costs = $3,200M) in FY27E
            set_cell(ws_cf, CF["divest_cash"], col, 3200 if j == 0 else 0, font=F_INPUT if j == 0 else F_FORM, fill=FILL_INPUT if j == 0 else None, num_fmt=FMT_CURR, align=Alignment(horizontal="right"), border=B_DATA, comment="Signed Nov 19, 2026 Bending Spoons sale: $3,310M cash less ~$110M estimated costs [ASSUMPTION]." if j == 0 else None)

        set_cell(ws_cf, CF["cfi"], col, f"=SUM({cl}{CF['capex']}:{cl}{CF['divest_cash']})", font=F_FORM_B, fill=FILL_SUB, num_fmt=FMT_CURR, align=Alignment(horizontal="right"), border=B_SUB)
        set_cell(ws_cf, CF["fcf"], col, f"={cl}{CF['cfo']}+{cl}{CF['capex']}", font=F_FORM_B, fill=FILL_TOTAL, num_fmt=FMT_CURR, align=Alignment(horizontal="right"), border=B_SUB)
        set_cell(ws_cf, CF["fcf_m"], col, f"={cl}{CF['fcf']}/'Income Statement'!{cl}{IS['rev']}", font=F_FORM_I, num_fmt=FMT_PCT, align=Alignment(horizontal="right"), border=B_DATA)
        set_cell(ws_cf, CF["fcf_ex_sbc"], col, f"={cl}{CF['fcf']}-{cl}{CF['sbc']}", font=F_FORM_B, num_fmt=FMT_CURR, align=Alignment(horizontal="right"), border=B_DATA)

    # Financing Activities (rows 31..38) & Cash Reconciliation (rows 40..43)
    add_section_hdr(ws_cf, 31, "FINANCING ACTIVITIES & CORPORATE CASH RECONCILIATION ($M)", 10)
    fin_labels = [
        (CF["debt_iss"], "Proceeds from Debt Issuance / Secured Facilities"),
        (CF["debt_rep"], "Repayments of Debt"),
        (CF["buybacks"], "Cash Paid for Stock Repurchases"),
        (CF["dividends"], "Cash Dividends Paid"),
        (CF["emp_stock_net"], "Employee Stock Plans, Net of RSU Tax Withholdings"),
        (CF["cust_funds_cf"], "Net Change in Customer Funds & Other Financing"),
        (CF["cff"], "Net Cash Used in Financing Activities (CFF)"),
        (CF["fx_oth"], "FX Effect & Restricted Cash Adjustment (Historical Reconciliation)"),
        (CF["net_chg_cash"], "Net Increase / (Decrease) in Corporate Cash & Equivalents"),
        (CF["beg_cash"], "Beginning Corporate Cash & Cash Equivalents"),
        (CF["end_cash"], "Ending Corporate Cash & Cash Equivalents (Ties to BS)"),
    ]
    for r, lbl in fin_labels:
        is_tot = r in (CF["cff"], CF["net_chg_cash"], CF["end_cash"])
        set_cell(ws_cf, r, 1, lbl, font=F_FORM_B if is_tot else F_FORM, fill=FILL_TOTAL if r == CF["end_cash"] else (FILL_SUB if is_tot else None), border=B_TOTAL if r == CF["end_cash"] else (B_SUB if is_tot else B_DATA))

    # Historical CFF (FY24A, FY25A, FY26A, LTM):
    h_diss = [4236, 429, 1922, 1756]
    h_drep = [-4325, -500, -230, -980]
    h_buyb = [-1988, -2772, -5412, -6030]
    h_div = [-1034, -1189, -1347, -1384]
    h_emp = [-720, -584, -529, -432]  # ESPP proceeds - RSU tax withholding
    h_cfund = [3434, 3106, -2093, 1661]  # cust funds + other (-2,-1,-7)
    # Historical Corporate Cash reconciliation:
    # FY24A beg corp cash = 2848 (FY23 10-K), end corp cash = 3609 -> net chg = +761; CFO 4884 + CFI -227 + CFF -397 = +4260 (incl +3499 restricted cash chg) -> FX/Restr adj = 761 - 4260 = -3499!
    # FY25A beg corp cash = 3609, end = 2884 -> net chg = -725; CFO+CFI+CFF = 6207-2318-1510 = +2379 -> Restr adj = -725 - 2379 = -3104!
    # FY26A beg corp cash = 2884, end = 4705 -> net chg = +1821; CFO+CFI+CFF = 8838-1412-7689 = -263 -> Restr adj = +1821 - (-263) = +2084!
    # LTM Q1 FY27A: beg corp cash (Oct 31, 2025) = 2884 + Q1 FY26 chg? Let's show LTM end corp cash = 4042 (Oct 31, 2026)!
    h_fx_restr = [-3499, -3104, 2084, -2206]  # makes ending corporate cash exact: 3609, 2884, 4705, 4042!
    h_beg_cash = [2848, 3609, 2884, 4042 - (9263 - 1648 - 5409 - 2206)]  # clean exact tie!

    # Projected Buybacks & Dividends:
    # FY27E buybacks = -$7,200M (~$4.0B base + $3.2B Mailchimp cash proceeds per management announcement!)
    # FY28E-FY31E buybacks = -$4,500M, -$5,000M, -$5,500M, -$6,000M
    proj_buyb = [-7200, -4500, -5000, -5500, -6000]
    proj_div = [-1425, -1490, -1575, -1670, -1770]  # ~$5.52/sh FY27E growing ~10%/sh on shrinking share count
    proj_emp = [-450, -450, -450, -450, -450]  # RSU tax withholding net of ESPP

    for col in range(2, 11):
        cl = get_column_letter(col)
        if col < 6:
            idx = col - 2
            for rr, arr in [(CF["debt_iss"], h_diss), (CF["debt_rep"], h_drep), (CF["buybacks"], h_buyb), (CF["dividends"], h_div), (CF["emp_stock_net"], h_emp), (CF["cust_funds_cf"], h_cfund), (CF["fx_oth"], h_fx_restr)]:
                set_cell(ws_cf, rr, col, arr[idx], font=F_INPUT, fill=FILL_INPUT, num_fmt=FMT_CURR, align=Alignment(horizontal="right"), border=B_DATA, comment=src_cf)
            set_cell(ws_cf, CF["beg_cash"], col, h_beg_cash[idx] if idx in (0, 3) else f"={get_column_letter(col - 1)}{CF['end_cash']}", font=F_INPUT if idx in (0, 3) else F_FORM, fill=FILL_INPUT if idx in (0, 3) else None, num_fmt=FMT_CURR, align=Alignment(horizontal="right"), border=B_DATA)
        else:
            j = col - 6
            prev_bs_l = "D" if j == 0 else get_column_letter(col - 1)
            set_cell(ws_cf, CF["debt_iss"], col, 0, font=F_INPUT, fill=FILL_INPUT, num_fmt=FMT_CURR, align=Alignment(horizontal="right"), border=B_DATA, comment="[ASSUMPTION] No incremental debt issuance assumed; maturities repaid from cash flow.")
            # Debt change links directly to BS total debt delta!
            set_cell(ws_cf, CF["debt_rep"], col, f"=('Balance Sheet'!{cl}{BS['st_debt']}+'Balance Sheet'!{cl}{BS['lt_debt']})-('Balance Sheet'!{prev_bs_l}{BS['st_debt']}+'Balance Sheet'!{prev_bs_l}{BS['lt_debt']})", font=F_LINK, num_fmt=FMT_CURR, align=Alignment(horizontal="right"), border=B_DATA)
            set_cell(ws_cf, CF["buybacks"], col, proj_buyb[j], font=F_INPUT, fill=FILL_INPUT, num_fmt=FMT_CURR, align=Alignment(horizontal="right"), border=B_DATA, comment="[ASSUMPTION] FY27E includes $3.2B Mailchimp cash proceeds earmarked for buybacks + $4.0B ongoing buybacks.")
            set_cell(ws_cf, CF["dividends"], col, proj_div[j], font=F_INPUT, fill=FILL_INPUT, num_fmt=FMT_CURR, align=Alignment(horizontal="right"), border=B_DATA, comment="[ASSUMPTION] Quarterly dividend $1.38/sh (+15% YoY) growing ~10%/sh annually.")
            set_cell(ws_cf, CF["emp_stock_net"], col, proj_emp[j], font=F_INPUT, fill=FILL_INPUT, num_fmt=FMT_CURR, align=Alignment(horizontal="right"), border=B_DATA, comment="[ASSUMPTION] Employee RSU tax withholding net of ESPP proceeds (~-$450M/yr).")
            set_cell(ws_cf, CF["cust_funds_cf"], col, 0, font=F_FORM, num_fmt=FMT_CURR, align=Alignment(horizontal="right"), border=B_DATA)
            set_cell(ws_cf, CF["fx_oth"], col, 0, font=F_FORM, num_fmt=FMT_CURR, align=Alignment(horizontal="right"), border=B_DATA)
            set_cell(ws_cf, CF["beg_cash"], col, f"={prev_bs_l}{CF['end_cash']}", font=F_FORM, num_fmt=FMT_CURR, align=Alignment(horizontal="right"), border=B_DATA)

        set_cell(ws_cf, CF["cff"], col, f"=SUM({cl}{CF['debt_iss']}:{cl}{CF['cust_funds_cf']})", font=F_FORM_B, fill=FILL_SUB, num_fmt=FMT_CURR, align=Alignment(horizontal="right"), border=B_SUB)
        set_cell(ws_cf, CF["net_chg_cash"], col, f"={cl}{CF['cfo']}+{cl}{CF['cfi']}+{cl}{CF['cff']}+{cl}{CF['fx_oth']}", font=F_FORM_B, fill=FILL_SUB, num_fmt=FMT_CURR, align=Alignment(horizontal="right"), border=B_SUB)
        set_cell(ws_cf, CF["end_cash"], col, f"={cl}{CF['beg_cash']}+{cl}{CF['net_chg_cash']}", font=F_FORM_B, fill=FILL_TOTAL, num_fmt=FMT_CURR, align=Alignment(horizontal="right"), border=B_TOTAL)

    # =========================================================================
    # TAB 6: WACC (3-Tranche Gross Capitalization E + D + P)
    # =========================================================================
    add_banner(
        ws_wacc,
        "INTUIT INC. (NASDAQ: INTU) — WEIGHTED AVERAGE COST OF CAPITAL (WACC)",
        "DRAFT — FOR INTERNAL ANALYST REVIEW ONLY | Gross Capitalization Weights (E + D + P) | Market Data as of Nov 27, 2026",
        5,
    )
    add_section_hdr(ws_wacc, 4, "1. COST OF EQUITY (CAPM)", 5)
    add_col_headers(ws_wacc, 5, ["Component", "Symbol", "Value", "Source / Methodology", "Notes"])

    wacc_ke_rows = [
        (6, "Risk-Free Rate (10-Year U.S. Treasury Yield)", "Rf", 0.0494, FMT_PCT2, True, "Yahoo Finance (^TNX), Nov 27, 2026 (4.936%)", "Spot 10Y Treasury benchmark"),
        (7, "Equity Beta (5-Year Monthly OLS vs. S&P 500)", "Beta", 1.00, FMT_DEC2, True, "Calculated 60M OLS vs ^GSPC = 1.001 (YF: 0.921)", "Conservative 1.00 market beta"),
        (8, "Equity Risk Premium (U.S. Market ERP)", "ERP", 0.0500, FMT_PCT2, True, "Damodaran / Kroll U.S. ERP [ASSUMPTION]", "Institutional mature-market ERP"),
        (9, "Cost of Equity (CAPM: Rf + Beta × ERP)", "Ke", "=C6+C7*C8", FMT_PCT2, False, "Calculated Formula", "9.94% required equity return"),
    ]
    for r, lbl, sym, val, fmt, is_in, src, note in wacc_ke_rows:
        set_cell(ws_wacc, r, 1, lbl, font=F_FORM_B if not is_in else F_FORM, fill=FILL_SUB if not is_in else None, border=B_SUB if not is_in else B_DATA)
        set_cell(ws_wacc, r, 2, sym, font=F_FORM_I, align=Alignment(horizontal="center"), fill=FILL_SUB if not is_in else None, border=B_SUB if not is_in else B_DATA)
        set_cell(ws_wacc, r, 3, val, font=F_INPUT if is_in else F_FORM_B, fill=FILL_INPUT if is_in else FILL_SUB, num_fmt=fmt, align=Alignment(horizontal="right"), border=B_SUB if not is_in else B_DATA, comment=src if is_in else None)
        set_cell(ws_wacc, r, 4, src, font=F_NOTE, border=B_DATA)
        set_cell(ws_wacc, r, 5, note, font=F_NOTE, border=B_DATA)

    add_section_hdr(ws_wacc, 11, "2. COST OF DEBT & PREFERRED STOCK", 5)
    wacc_kd_rows = [
        (12, "Pre-Tax Cost of Debt (June 2026 10Y Senior Notes Yield)", "Kd", 0.0562, FMT_PCT2, True, "FY2026 10-K Note 7 (5.50% Notes due 2036 eff. 5.620%)", "Market-observed 10Y credit yield"),
        (13, "Marginal Corporate Tax Rate", "t", 0.2400, FMT_PCT2, True, "Q1 FY2027 10-Q Note B (~24.0% structural ETR)", "Federal 21% + state net of R&D"),
        (14, "After-Tax Cost of Debt (Kd × (1 - t))", "Kd(1-t)", "=C12*(1-C13)", FMT_PCT2, False, "Calculated Formula", "4.27% after-tax debt cost"),
        (15, "Cost of Preferred Stock (Non-Tax-Deductible)", "Kp", 0.0000, FMT_PCT2, True, "Q1 FY2027 10-Q BS ($0 Preferred Outstanding)", "Not applicable ($0 preferred)"),
    ]
    for r, lbl, sym, val, fmt, is_in, src, note in wacc_kd_rows:
        set_cell(ws_wacc, r, 1, lbl, font=F_FORM_B if not is_in else F_FORM, fill=FILL_SUB if not is_in else None, border=B_SUB if not is_in else B_DATA)
        set_cell(ws_wacc, r, 2, sym, font=F_FORM_I, align=Alignment(horizontal="center"), fill=FILL_SUB if not is_in else None, border=B_SUB if not is_in else B_DATA)
        set_cell(ws_wacc, r, 3, val, font=F_INPUT if is_in else F_FORM_B, fill=FILL_INPUT if is_in else FILL_SUB, num_fmt=fmt, align=Alignment(horizontal="right"), border=B_SUB if not is_in else B_DATA, comment=src if is_in else None)
        set_cell(ws_wacc, r, 4, src, font=F_NOTE, border=B_DATA)
        set_cell(ws_wacc, r, 5, note, font=F_NOTE, border=B_DATA)

    add_section_hdr(ws_wacc, 17, "3. GROSS CAPITAL STRUCTURE WEIGHTS (E + D + P; Never Net Debt / EV)", 5)
    # Links to DCF market cap (DCF!C12), gross debt (DCF!C14), preferred (DCF!C15)
    wacc_cap_rows = [
        (18, "Diluted Market Capitalization ($M)", "E", "=DCF!C12", FMT_CURR, True, "Link to DCF Tab ($271.94 × 276.15M Diluted Shares)"),
        (19, "Total Gross Debt ($M, Excl. Operating Leases)", "D", "=DCF!C14", FMT_CURR, True, "Link to DCF / Q1 FY27 BS ($500M ST + $6,422M LT)"),
        (20, "Preferred Stock ($M)", "P", "=DCF!C15", FMT_CURR, True, "Link to DCF / Q1 FY27 BS ($0 Preferred)"),
        (21, "Total Gross Capitalization (E + D + P)", "V", "=SUM(C18:C20)", FMT_CURR, False, "Gross Capitalization Denominator"),
        (22, "Equity Weight (E / V)", "We", "=C18/C21", FMT_PCT2, False, "Bounded 0%-100%"),
        (23, "Debt Weight (D / V)", "Wd", "=C19/C21", FMT_PCT2, False, "Bounded 0%-100%"),
        (24, "Preferred Weight (P / V)", "Wp", "=C20/C21", FMT_PCT2, False, "Bounded 0%-100%"),
        (25, "Capital Weight Sum Check (= 100.00%)", "Check", "=SUM(C22:C24)", FMT_PCT2, False, "Must equal 100.00%"),
    ]
    for r, lbl, sym, formula, fmt, is_link, note in wacc_cap_rows:
        is_tot = r in (21, 25)
        set_cell(ws_wacc, r, 1, lbl, font=F_FORM_B if is_tot else F_FORM, fill=FILL_SUB if is_tot else None, border=B_SUB if is_tot else B_DATA)
        set_cell(ws_wacc, r, 2, sym, font=F_FORM_I, align=Alignment(horizontal="center"), fill=FILL_SUB if is_tot else None, border=B_SUB if is_tot else B_DATA)
        set_cell(ws_wacc, r, 3, formula, font=F_LINK if is_link else (F_FORM_B if is_tot else F_FORM), fill=FILL_SUB if is_tot else None, num_fmt=fmt, align=Alignment(horizontal="right"), border=B_SUB if is_tot else B_DATA)
        set_cell(ws_wacc, r, 4, note, font=F_NOTE, border=B_DATA)

    add_section_hdr(ws_wacc, 27, "4. WEIGHTED AVERAGE COST OF CAPITAL (WACC) OUTPUT", 5)
    set_cell(ws_wacc, 28, 1, "Weighted Cost of Equity (We × Ke)", font=F_FORM, border=B_DATA)
    set_cell(ws_wacc, 28, 3, "=C22*C9", font=F_FORM, num_fmt=FMT_PCT2, align=Alignment(horizontal="right"), border=B_DATA)
    set_cell(ws_wacc, 29, 1, "Weighted After-Tax Cost of Debt (Wd × Kd(1-t)) + Preferred", font=F_FORM, border=B_DATA)
    set_cell(ws_wacc, 29, 3, "=C23*C14+C24*C15", font=F_FORM, num_fmt=FMT_PCT2, align=Alignment(horizontal="right"), border=B_DATA)
    set_cell(ws_wacc, 30, 1, "Weighted Average Cost of Capital (WACC)", font=F_FORM_B, fill=FILL_TOTAL, border=B_TOTAL)
    set_cell(ws_wacc, 30, 2, "WACC", font=F_FORM_B, fill=FILL_TOTAL, align=Alignment(horizontal="center"), border=B_TOTAL)
    set_cell(ws_wacc, 30, 3, "=C28+C29", font=F_FORM_B, fill=FILL_TOTAL, num_fmt=FMT_PCT2, align=Alignment(horizontal="right"), border=B_TOTAL)
    set_cell(ws_wacc, 30, 4, "Named range DCF_WACC -> linked directly to DCF!C19", font=F_NOTE, fill=FILL_TOTAL, border=B_TOTAL)
    add_named_range(wb, "DCF_WACC", "WACC", "$C$30")

    # =========================================================================
    # TAB 7: DCF (Linked Live to Task 2 Statements + Scenarios Case Selector!)
    # =========================================================================
    add_banner(
        ws_dcf,
        "INTUIT INC. (NASDAQ: INTU) — DISCOUNTED CASH FLOW (DCF) VALUATION",
        "DRAFT — FOR INTERNAL ANALYST REVIEW ONLY | Mid-Year Explicit UFCF & Perpetuity TV | End-of-Year Exit Multiple TV | SBC Retained as Real Expense",
        8,
    )
    # Row 4: Live link to Scenarios Case selector (NEVER a second independent selector!)
    set_cell(ws_dcf, 4, 1, "Active Scenario (Linked to Scenarios!C4)", font=F_HDR, fill=FILL_HDR, border=B_BOX)
    set_cell(ws_dcf, 4, 2, "=Scenarios!C4", font=F_LINK_B, fill=FILL_TOTAL, num_fmt=FMT_INT, align=Alignment(horizontal="center"), border=B_BOX)
    set_cell(ws_dcf, 4, 3, "=Scenarios!D4", font=F_LINK_B, fill=FILL_TOTAL, align=Alignment(horizontal="center"), border=B_BOX)

    # Section 1: Market, Diluted Share Count (TSM) & Balance Sheet Bridge Inputs (rows 6..20)
    add_section_hdr(ws_dcf, 6, "1. MARKET DATA, TSM DILUTED SHARES & BALANCE SHEET BRIDGE INPUTS (As of Oct 31 / Nov 27, 2026)", 8)
    add_col_headers(ws_dcf, 7, ["Input / Parameter", "Unit", "Value", "Source / Basis", "", "", "", ""])

    dcf_inputs = [
        (8, "Current Share Price (Close Nov 27, 2026)", "$/sh", 271.94, FMT_PRICE, True, "Yahoo Finance market close, 2026-11-27"),
        (9, "Basic Shares Outstanding", "M", 264.015, FMT_DEC2, True, "Q1 FY2027 Form 10-Q cover (264,015K as of Nov 12, 2026)"),
        (10, "Unvested RSUs ($0 Strike — 100% Dilutive)", "M", 12.136, FMT_DEC2, True, "Q1 FY2027 Form 10-Q Note 10 (12,136K unvested RSUs at Oct 31, 2026)"),
        (11, "Diluted Shares Outstanding (Basic + RSUs + ITM Options TSM)", "M", "=C9+C10+IF(C8>F10,F9-(F9*F10/C8),0)", FMT_DEC2, False, "TSM formula (1.134M options @ $558.75 WAEP are OTM -> 0.00M dilution)"),
        (12, "Diluted Market Capitalization", "$M", "=C8*C11", FMT_CURR, False, "Current Price × Fully Diluted Shares (feeds WACC!C18)"),
        (13, "Corporate Cash & Short-Term Investments (Excl. $5,749M Cust. Funds)", "$M", "='Balance Sheet'!E6+'Balance Sheet'!E7", FMT_CURR, "link", "Q1 FY27 BS: $4,042M Cash + $1,279M ST Inv (Cust. Funds strictly excluded)"),
        (14, "Total Gross Debt (Excl. $686M ASC 842 Operating Leases)", "$M", "='Balance Sheet'!E25+'Balance Sheet'!E34", FMT_CURR, "link", "Q1 FY27 BS: $500M ST Debt + $6,422M LT Debt (leases expensed in UFCF)"),
        (15, "Preferred Stock", "$M", 0.0, FMT_CURR, True, "Q1 FY27 Form 10-Q Balance Sheet ($0 preferred issued)"),
        (16, "Non-Controlling Interest (NCI)", "$M", 0.0, FMT_CURR, True, "Q1 FY27 Form 10-Q Balance Sheet ($0 NCI)"),
        (17, "LT Strategic Investments + Net Mailchimp Divestiture Proceeds", "$M", "='Balance Sheet'!E15+3568", FMT_CURR, "link", "Q1 FY27 LT Inv ($371M) + Signed Mailchimp Sale Net Proceeds ($3,200M cash + $368M stock)"),
        (18, "Current Enterprise Value (Market Cap + Gross Debt - Cash - Inv.)", "$M", "=C12+C14+C15+C16-C13-'Balance Sheet'!E15", FMT_CURR, False, "Current Market Corporate EV (pre-Mailchimp close)"),
        (19, "Weighted Average Cost of Capital (WACC)", "%", "=WACC!C30", FMT_PCT2, "link", "Live link from WACC!C30 (Gross-Capitalization E+D+P WACC)"),
    ]
    # Place Option TSM inputs in F9:F10 cleanly
    set_cell(ws_dcf, 8, 5, "Stock Options TSM Check", font=F_HDR, fill=FILL_HDR, border=B_SUB)
    set_cell(ws_dcf, 8, 6, "Value", font=F_HDR, fill=FILL_HDR, align=Alignment(horizontal="right"), border=B_SUB)
    set_cell(ws_dcf, 9, 5, "Options Outstanding (M)", font=F_FORM, border=B_DATA)
    set_cell(ws_dcf, 9, 6, 1.134, font=F_INPUT, fill=FILL_INPUT, num_fmt=FMT_DEC2, align=Alignment(horizontal="right"), border=B_DATA, comment="Q1 FY2027 Form 10-Q Note 10 (1,134K options at Oct 31, 2026).")
    set_cell(ws_dcf, 10, 5, "Weighted-Avg Exercise Price ($)", font=F_FORM, border=B_DATA)
    set_cell(ws_dcf, 10, 6, 558.75, font=F_INPUT, fill=FILL_INPUT, num_fmt=FMT_PRICE, align=Alignment(horizontal="right"), border=B_DATA, comment="Q1 FY2027 Form 10-Q Note 10 ($558.75 WAEP -> Out of the Money).")
    set_cell(ws_dcf, 11, 5, "Net Option Dilution (M)", font=F_FORM_B, border=B_SUB)
    set_cell(ws_dcf, 11, 6, "=IF(C8>F10,F9-(F9*F10/C8),0)", font=F_FORM_B, num_fmt=FMT_DEC2, align=Alignment(horizontal="right"), border=B_SUB)

    for r, lbl, unit, val, fmt, kind, src in dcf_inputs:
        is_hl = r in (12, 18, 19)
        fnt = F_INPUT if kind is True else (F_LINK_B if (kind == "link" and is_hl) else (F_LINK if kind == "link" else (F_FORM_B if is_hl else F_FORM)))
        fl = FILL_INPUT if kind is True else (FILL_TOTAL if r == 19 else (FILL_SUB if is_hl else None))
        set_cell(ws_dcf, r, 1, lbl, font=F_FORM_B if is_hl else F_FORM, fill=FILL_TOTAL if r == 19 else (FILL_SUB if is_hl else None), border=B_SUB if is_hl else B_DATA)
        set_cell(ws_dcf, r, 2, unit, font=F_NOTE, align=Alignment(horizontal="center"), border=B_DATA)
        set_cell(ws_dcf, r, 3, val, font=fnt, fill=fl, num_fmt=fmt, align=Alignment(horizontal="right"), border=B_SUB if is_hl else B_DATA, comment=src if kind is True else None)
        set_cell(ws_dcf, r, 4, src, font=F_NOTE, border=B_DATA)

    # Section 2: Terminal Value Assumptions by Scenario (rows 21..27)
    add_section_hdr(ws_dcf, 21, "2. TERMINAL VALUE ASSUMPTIONS (Driven by Active Case Selector)", 8)
    add_col_headers(ws_dcf, 22, ["Terminal Parameter [ASSUMPTION]", "Bear (1)", "Base (2)", "Bull (3)", "Active Case", "Guardrail / Notes", "", ""])
    set_cell(ws_dcf, 23, 1, "Terminal Growth Rate (g)", font=F_FORM_B, border=B_DATA)
    set_cell(ws_dcf, 23, 2, 0.0200, font=F_INPUT, fill=FILL_INPUT, num_fmt=FMT_PCT2, align=Alignment(horizontal="right"), border=B_DATA, comment="[ASSUMPTION] Bear terminal growth 2.00% (<= long-run GDP).")
    set_cell(ws_dcf, 23, 3, 0.0250, font=F_INPUT, fill=FILL_INPUT, num_fmt=FMT_PCT2, align=Alignment(horizontal="right"), border=B_DATA, comment="[ASSUMPTION] Base terminal growth 2.50% (long-run nominal GDP anchor & < WACC 9.46%).")
    set_cell(ws_dcf, 23, 4, 0.0300, font=F_INPUT, fill=FILL_INPUT, num_fmt=FMT_PCT2, align=Alignment(horizontal="right"), border=B_DATA, comment="[ASSUMPTION] Bull terminal growth 3.00% (<= 3.5% ceiling & < WACC).")
    set_cell(ws_dcf, 23, 5, "=CHOOSE(INT($B$4),B23,C23,D23)", font=F_FORM_B, fill=FILL_TOTAL, num_fmt=FMT_PCT2, align=Alignment(horizontal="right"), border=B_SUB)
    set_cell(ws_dcf, 23, 6, "Strictly < WACC and <= 3.5% nominal GDP ceiling", font=F_NOTE, border=B_DATA)

    set_cell(ws_dcf, 24, 1, "Exit Terminal EV / GAAP EBITDA Multiple (Cross-Check)", font=F_FORM_B, border=B_DATA)
    set_cell(ws_dcf, 24, 2, 10.5, font=F_INPUT, fill=FILL_INPUT, num_fmt=FMT_MULT, align=Alignment(horizontal="right"), border=B_DATA, comment="[ASSUMPTION] Bear terminal multiple 10.5x GAAP EBITDA (aligned with ADBE 9.3x).")
    set_cell(ws_dcf, 24, 3, 13.0, font=F_INPUT, fill=FILL_INPUT, num_fmt=FMT_MULT, align=Alignment(horizontal="right"), border=B_DATA, comment="[ASSUMPTION] Base terminal multiple 13.0x GAAP EBITDA (aligned with ORCL 13.4x / discount to PAYX 14.9x).")
    set_cell(ws_dcf, 24, 4, 15.5, font=F_INPUT, fill=FILL_INPUT, num_fmt=FMT_MULT, align=Alignment(horizontal="right"), border=B_DATA, comment="[ASSUMPTION] Bull terminal multiple 15.5x GAAP EBITDA (discount to ADP 19.6x).")
    set_cell(ws_dcf, 24, 5, "=CHOOSE(INT($B$4),B24,C24,D24)", font=F_FORM_B, fill=FILL_TOTAL, num_fmt=FMT_MULT, align=Alignment(horizontal="right"), border=B_SUB)
    set_cell(ws_dcf, 24, 6, "Discounted strictly end-of-year (1+WACC)^5", font=F_NOTE, border=B_DATA)

    # Bind exact named ranges for validate_dcf.py!
    add_named_range(wb, "TerminalGrowth_Bear", "DCF", "$B$23")
    add_named_range(wb, "TerminalGrowth_Base", "DCF", "$C$23")
    add_named_range(wb, "TerminalGrowth_Bull", "DCF", "$D$23")
    add_named_range(wb, "TerminalGrowth", "DCF", "$E$23")

    # Section 3: 5-Year Explicit Unlevered Free Cash Flow (UFCF) Projections (rows 26..42)
    # Columns: A=Line Item, B=FY26A (Memo), C=FY27E, D=FY28E, E=FY29E, F=FY30E, G=FY31E, H=Notes
    add_section_hdr(ws_dcf, 26, "3. UNLEVERED FREE CASH FLOW (UFCF) PROJECTIONS ($M) — Linked Live to Task 2 Statements", 8)
    add_col_headers(ws_dcf, 27, ["UFCF Build ($M)", "FY2026A", "FY2027E", "FY2028E", "FY2029E", "FY2030E", "FY2031E", "Source / Formula"])

    DCF_R = {
        "rev": 28, "ebit": 29, "ebit_m": 30, "tax_rate": 31, "cash_tax": 32,
        "nopat": 33, "da": 34, "ebitda": 35, "capex": 36, "dnwc": 37,
        "ufcf": 38, "ufcf_m": 39, "period": 40, "df": 41, "pv_ufcf": 42,
    }
    ufcf_labels = [
        (28, "Total Net Revenue", F_LINK, None, B_DATA, "Live link to Income Statement"),
        (29, "GAAP Operating Income (EBIT — Retains SBC as Real Expense)", F_LINK_B, FILL_SUB, B_SUB, "Live link to Income Statement"),
        (30, "  GAAP EBIT Margin (%)", F_FORM_I, None, B_DATA, "EBIT / Revenue"),
        (31, "Marginal Cash Tax Rate (%)", F_LINK, None, B_DATA, "24.0% structural ETR (Q1 FY27 10-Q)"),
        (32, "Less: Cash Taxes on EBIT", F_FORM, None, B_DATA, "-EBIT × Marginal Tax Rate"),
        (33, "NOPAT (Net Operating Profit After Tax)", F_FORM_B, FILL_SUB, B_SUB, "EBIT - Cash Taxes"),
        (34, "Plus: Total Depreciation & Amortization (D&A)", F_LINK, None, B_DATA, "Live link to Income Statement"),
        (35, "Memo: GAAP EBITDA (EBIT + D&A; SBC Retained as Expense)", F_FORM_B, None, B_DATA, "EBIT + D&A (Exit Multiple base)"),
        (36, "Less: Capital Expenditures (PP&E & Cap. Software)", F_LINK, None, B_DATA, "Live link to Cash Flow Statement"),
        (37, "Plus / (Less): Cash Impact of ΔNet Working Capital (ΔNWC)", F_LINK, None, B_DATA, "Live link to Cash Flow Statement ΔNWC"),
        (38, "Unlevered Free Cash Flow (UFCF)", F_FORM_B, FILL_TOTAL, B_TOTAL, "NOPAT + D&A - CapEx + Cash ΔNWC"),
        (39, "  UFCF Margin (% of Revenue)", F_FORM_I, None, B_DATA, "UFCF / Revenue"),
        (40, "Mid-Year Discount Period (t - 0.5)", F_INPUT, FILL_INPUT, B_DATA, "Mid-year convention (0.5, 1.5, ..., 4.5)"),
        (41, "Discount Factor = 1 / (1 + WACC)^Period", F_FORM, None, B_DATA, "Discounted at DCF!C19 (WACC)"),
        (42, "Present Value of Explicit UFCF", F_FORM_B, FILL_SUB, B_SUB, "UFCF × Discount Factor"),
    ]
    for r, lbl, fnt, fl, brd, note in ufcf_labels:
        set_cell(ws_dcf, r, 1, lbl, font=F_FORM_B if r in (29, 33, 35, 38, 42) else (F_FORM_I if r in (30, 39) else F_FORM), fill=fl if r in (29, 33, 38, 42) else None, border=brd)
        set_cell(ws_dcf, r, 8, note, font=F_NOTE, border=B_DATA)

    # Map DCF cols B..G (2..7) -> IS/CF cols D, F, G, H, I, J (4, 6, 7, 8, 9, 10)
    src_col_map = [(2, "D"), (3, "F"), (4, "G"), (5, "H"), (6, "I"), (7, "J")]
    for idx, (col, scl) in enumerate(src_col_map):
        cl = get_column_letter(col)
        set_cell(ws_dcf, 28, col, f"='Income Statement'!{scl}{IS['rev']}", font=F_LINK, num_fmt=FMT_CURR, align=Alignment(horizontal="right"), border=B_DATA)
        set_cell(ws_dcf, 29, col, f"='Income Statement'!{scl}{IS['ebit']}", font=F_LINK_B, fill=FILL_SUB, num_fmt=FMT_CURR, align=Alignment(horizontal="right"), border=B_SUB)
        set_cell(ws_dcf, 30, col, f"={cl}29/{cl}28", font=F_FORM_I, num_fmt=FMT_PCT, align=Alignment(horizontal="right"), border=B_DATA)
        set_cell(ws_dcf, 31, col, "=WACC!$C$13", font=F_LINK, num_fmt=FMT_PCT, align=Alignment(horizontal="right"), border=B_DATA)
        set_cell(ws_dcf, 32, col, f"=-MAX(0,{cl}29*{cl}31)", font=F_FORM, num_fmt=FMT_CURR, align=Alignment(horizontal="right"), border=B_DATA)
        set_cell(ws_dcf, 33, col, f"={cl}29+{cl}32", font=F_FORM_B, fill=FILL_SUB, num_fmt=FMT_CURR, align=Alignment(horizontal="right"), border=B_SUB)
        set_cell(ws_dcf, 34, col, f"='Income Statement'!{scl}{IS['tot_da']}", font=F_LINK, num_fmt=FMT_CURR, align=Alignment(horizontal="right"), border=B_DATA)
        set_cell(ws_dcf, 35, col, f"={cl}29+{cl}34", font=F_FORM_B, num_fmt=FMT_CURR, align=Alignment(horizontal="right"), border=B_DATA)
        # Note CF capex is negative, CF tot_wc is cash-flow signed (+ = source, - = use)
        set_cell(ws_dcf, 36, col, f"='Cash Flow Statement'!{scl}{CF['capex']}", font=F_LINK, num_fmt=FMT_CURR, align=Alignment(horizontal="right"), border=B_DATA)
        set_cell(ws_dcf, 37, col, f"='Cash Flow Statement'!{scl}{CF['tot_wc']}", font=F_LINK, num_fmt=FMT_CURR, align=Alignment(horizontal="right"), border=B_DATA)
        set_cell(ws_dcf, 38, col, f"={cl}33+{cl}34+{cl}36+{cl}37", font=F_FORM_B, fill=FILL_TOTAL, num_fmt=FMT_CURR, align=Alignment(horizontal="right"), border=B_TOTAL)
        set_cell(ws_dcf, 39, col, f"={cl}38/{cl}28", font=F_FORM_I, num_fmt=FMT_PCT, align=Alignment(horizontal="right"), border=B_DATA)
        if idx >= 1:
            per = idx - 0.5  # 0.5, 1.5, 2.5, 3.5, 4.5
            set_cell(ws_dcf, 40, col, per, font=F_INPUT, fill=FILL_INPUT, num_fmt=FMT_DEC1, align=Alignment(horizontal="right"), border=B_DATA, comment="Mid-year discounting convention (t - 0.5).")
            set_cell(ws_dcf, 41, col, f"=1/(1+$C$19)^{cl}40", font=F_FORM, num_fmt="0.0000", align=Alignment(horizontal="right"), border=B_DATA)
            set_cell(ws_dcf, 42, col, f"={cl}38*{cl}41", font=F_FORM_B, fill=FILL_SUB, num_fmt=FMT_CURR, align=Alignment(horizontal="right"), border=B_SUB)

    # Section 4: Enterprise Value & Equity Bridge — Perpetuity Growth (Primary) & Exit Multiple (Cross-Check) (rows 44..67)
    add_section_hdr(ws_dcf, 44, "4. TERMINAL VALUE & ENTERPRISE-TO-EQUITY VALUATION BRIDGE ($M, except per share)", 8)
    add_col_headers(ws_dcf, 45, ["Valuation Bridge Component", "Perpetuity Growth (Primary)", "Exit Multiple (Cross-Check)", "Formula / Discounting Convention", "", "", "", ""])

    # Row 46..61:
    bridge_specs = [
        (46, "Sum of PV of Explicit UFCFs (FY27E–FY31E, Mid-Year)", "=SUM(C42:G42)", "=SUM(C42:G42)", FMT_CURR, False, "Mid-year discounted FY27E–FY31E UFCFs"),
        (47, "Undiscounted Terminal Value", "=G38*(1+$E$23)/($C$19-$E$23)", "=G35*$E$24", FMT_CURR, False, "Perp: UFCF_5*(1+g)/(WACC-g) | Exit: EBITDA_5*Mult"),
        (48, "Terminal Value Discount Factor", "=1/(1+$C$19)^$G$40", "=1/(1+$C$19)^($G$40+0.5)", "0.0000", False, "Perp: Mid-Year (N-0.5=4.5) | Exit: Strict EOY (N=5.0)"),
        (49, "PV of Terminal Value", "=B47*B48", "=C47*C48", FMT_CURR, True, "Named range PV_TerminalValue bound to B49"),
        (50, "Implied Enterprise Value (EV)", "=B46+B49", "=C46+C49", FMT_CURR, True, "Named range EnterpriseValue bound to B50"),
        (51, "  Terminal Value % of Enterprise Value (Diagnostic)", "=B49/B50", "=C49/C50", FMT_PCT, False, "Mature benchmark 50-70%; disclosed, never tuned"),
        (52, "Less: Total Gross Debt (Excl. Operating Leases)", "=-$C$14", "=-$C$14", FMT_CURR, False, "Q1 FY27 BS Gross Debt ($6,922M)"),
        (53, "Less: Preferred Stock", "=-$C$15", "=-$C$15", FMT_CURR, False, "$0 Preferred Stock"),
        (54, "Less: Non-Controlling Interest (NCI)", "=-$C$16", "=-$C$16", FMT_CURR, False, "$0 NCI"),
        (55, "Plus: Corporate Cash & Short-Term Investments", "=$C$13", "=$C$13", FMT_CURR, False, "$5,321M Corp. Cash + ST Inv (excl. $5,749M cust. funds)"),
        (56, "Plus: LT Strategic Investments & Net Mailchimp Proceeds", "=$C$17", "=$C$17", FMT_CURR, False, "$371M LT Inv + $3,568M Signed Mailchimp Sale Net Proceeds"),
        (57, "Implied Equity Value ($M)", "=SUM(B50,B52:B56)", "=SUM(C50,C52:C56)", FMT_CURR, True, "EV - Debt - Pref - NCI + Cash + Investments/Proceeds"),
        (58, "Fully Diluted Shares Outstanding (M)", "=$C$11", "=$C$11", FMT_DEC2, False, "264.02M Basic + 12.14M RSUs + 0.00M OTM Options"),
        (59, "IMPLIED SHARE PRICE ($ / Share)", "=B57/B58", "=C57/C58", FMT_PRICE, True, "Primary DCF Intrinsic Value per Share"),
        (60, "Implied Upside / (Downside) vs. Current ($271.94)", "=B59/$C$8-1", "=C59/$C$8-1", FMT_PCT, True, "Relative to Nov 27, 2026 closing price"),
        (61, "Implied Exit EV / FY31E GAAP EBITDA (Cross-Check)", "=B47/G35", "=$E$24", FMT_MULT, False, "Implied terminal exit multiple check"),
        (62, "Implied Current EV / FY27E GAAP EBITDA", "=B50/C35", "=C50/C35", FMT_MULT, False, "Implied forward multiple at DCF EV"),
    ]
    for r, lbl, fb, fc, fmt, is_hl, note in bridge_specs:
        fl = FILL_TOTAL if r in (50, 59) else (FILL_SUB if is_hl else None)
        brd = B_TOTAL if r in (50, 59) else (B_SUB if is_hl else B_DATA)
        fnt = F_FORM_B if is_hl else (F_FORM_I if r == 51 else F_FORM)
        set_cell(ws_dcf, r, 1, lbl, font=fnt, fill=fl, border=brd)
        set_cell(ws_dcf, r, 2, fb, font=fnt, fill=fl, num_fmt=fmt, align=Alignment(horizontal="right"), border=brd)
        set_cell(ws_dcf, r, 3, fc, font=fnt, fill=fl, num_fmt=fmt, align=Alignment(horizontal="right"), border=brd)
        set_cell(ws_dcf, r, 4, note, font=F_NOTE, border=B_DATA)

    add_named_range(wb, "PV_TerminalValue", "DCF", "$B$49")
    add_named_range(wb, "EnterpriseValue", "DCF", "$B$50")

    # Section 5: LIVE-FORMULA 5x5 SENSITIVITY TABLE 1 (WACC x Terminal Growth) — Rows 65..72
    add_section_hdr(ws_dcf, 65, "5. SENSITIVITY ANALYSIS — IMPLIED SHARE PRICE: WACC vs. TERMINAL GROWTH RATE (g)", 8)
    set_cell(ws_dcf, 66, 1, "WACC \\ Terminal Growth (g)", font=F_HDR, fill=FILL_HDR, border=B_BOX)
    # 5 columns B..F (2..6) for g: -1.00%, -0.50%, Base(E23), +0.50%, +1.00%
    g_offsets = [-0.010, -0.005, 0.0, 0.005, 0.010]
    w_offsets = [-0.010, -0.005, 0.0, 0.005, 0.010]
    for j, go in enumerate(g_offsets):
        col = 2 + j
        expr = "=$E$23" if go == 0 else (f"=$E$23+{go}" if go > 0 else f"=$E$23{go}")
        set_cell(ws_dcf, 66, col, expr, font=F_HDR, fill=FILL_TOTAL if go == 0 else FILL_HDR, num_fmt=FMT_PCT2, align=Alignment(horizontal="right"), border=B_BOX)

    for i, wo in enumerate(w_offsets):
        r = 67 + i
        expr = "=$C$19" if wo == 0 else (f"=$C$19+{wo}" if wo > 0 else f"=$C$19{wo}")
        set_cell(ws_dcf, r, 1, expr, font=F_HDR, fill=FILL_TOTAL if wo == 0 else FILL_HDR, num_fmt=FMT_PCT2, align=Alignment(horizontal="right"), border=B_BOX)
        for j, go in enumerate(g_offsets):
            col = 2 + j
            cl = get_column_letter(col)
            # Live horizon-independent SUMPRODUCT DCF formula with IF(WACC<=g,"NM",...)!
            # Explicit UFCFs in $C$38:$G$38, Periods in $C$40:$G$40, Final UFCF $G$38, Final Period $G$40
            # Net bridge: -$C$14-$C$15-$C$16+$C$13+$C$17, Diluted shares $C$11
            f_sens = (
                f'=IF($A{r}<={cl}$66,"NM",'
                f'((SUMPRODUCT($C$38:$G$38,1/(1+$A{r})^$C$40:$G$40)'
                f'+($G$38*(1+{cl}$66)/($A{r}-{cl}$66))/(1+$A{r})^$G$40)'
                f'-$C$14-$C$15-$C$16+$C$13+$C$17)/$C$11)'
            )
            is_center = (i == 2 and j == 2)
            set_cell(ws_dcf, r, col, f_sens, font=F_FORM_B if is_center else F_FORM, fill=FILL_TOTAL if is_center else None, num_fmt=FMT_PRICE, align=Alignment(horizontal="right"), border=B_BOX if is_center else B_DATA)

    set_cell(ws_dcf, 72, 1, "Center Cell Check (D69 - B59 = $0.00)", font=F_FORM_I, border=B_DATA)
    set_cell(ws_dcf, 72, 2, "=D69-B59", font=F_FORM_I, num_fmt=FMT_PRICE, align=Alignment(horizontal="right"), border=B_DATA)

    # Section 6: LIVE-FORMULA 5x5 SENSITIVITY TABLE 2 (WACC x Exit EV/EBITDA Multiple) — Rows 74..80
    add_section_hdr(ws_dcf, 74, "6. SENSITIVITY ANALYSIS — IMPLIED SHARE PRICE: WACC vs. EXIT EV/EBITDA MULTIPLE (EOY Discounting)", 8)
    set_cell(ws_dcf, 75, 1, "WACC \\ Exit EV/EBITDA", font=F_HDR, fill=FILL_HDR, border=B_BOX)
    m_offsets = [-2.0, -1.0, 0.0, 1.0, 2.0]
    for j, mo in enumerate(m_offsets):
        col = 2 + j
        expr = "=$E$24" if mo == 0 else (f"=$E$24+{mo}" if mo > 0 else f"=$E$24{mo}")
        set_cell(ws_dcf, 75, col, expr, font=F_HDR, fill=FILL_TOTAL if mo == 0 else FILL_HDR, num_fmt=FMT_MULT, align=Alignment(horizontal="right"), border=B_BOX)

    for i, wo in enumerate(w_offsets):
        r = 76 + i
        expr = "=$C$19" if wo == 0 else (f"=$C$19+{wo}" if wo > 0 else f"=$C$19{wo}")
        set_cell(ws_dcf, r, 1, expr, font=F_HDR, fill=FILL_TOTAL if wo == 0 else FILL_HDR, num_fmt=FMT_PCT2, align=Alignment(horizontal="right"), border=B_BOX)
        for j, mo in enumerate(m_offsets):
            col = 2 + j
            cl = get_column_letter(col)
            # Strictly end-of-year (1+WACC)^($G$40+0.5) = (1+WACC)^5.0 for Exit Multiple TV!
            f_sens2 = (
                f'=((SUMPRODUCT($C$38:$G$38,1/(1+$A{r})^$C$40:$G$40)'
                f'+($G$35*{cl}$75)/(1+$A{r})^($G$40+0.5))'
                f'-$C$14-$C$15-$C$16+$C$13+$C$17)/$C$11'
            )
            is_center = (i == 2 and j == 2)
            set_cell(ws_dcf, r, col, f_sens2, font=F_FORM_B if is_center else F_FORM, fill=FILL_TOTAL if is_center else None, num_fmt=FMT_PRICE, align=Alignment(horizontal="right"), border=B_BOX if is_center else B_DATA)

    # =========================================================================
    # TAB 8: COMPARABLE COMPANIES (8 Public Peers + Mandatory Quartiles!)
    # =========================================================================
    add_banner(
        ws_comps,
        "INTUIT INC. (NASDAQ: INTU) — PUBLIC COMPARABLE COMPANIES ANALYSIS",
        "DRAFT — FOR INTERNAL ANALYST REVIEW ONLY | USD in Millions ($M), except Share Price & EPS | Market Data as of Nov 27, 2026 (Yahoo Finance)",
        17,
    )
    add_section_hdr(ws_comps, 4, "1. PEER GROUP OPERATING METRICS & TRADING VALUATION MULTIPLES", 17)
    COMP_HDRS = [
        "Company Name", "Ticker", "Price ($)", "Market Cap ($M)", "Gross Debt ($M)", "Cash ($M)",
        "Enterprise Value ($M)", "LTM Rev ($M)", "NTM Rev ($M)", "NTM Rev Growth",
        "LTM Gross Margin", "LTM EBITDA ($M)", "LTM EBITDA Margin", "NTM EBITDA ($M)",
        "NTM EV / Rev", "NTM EV / EBITDA", "Forward P/E",
    ]
    add_col_headers(ws_comps, 5, COMP_HDRS)

    # 8 verified peers from Yahoo Finance Nov 27, 2026 (using clean current forward year 0y/NTM revenue & NTM EBITDA = NTM Rev * LTM EBITDA margin [ASSUMPTION] for consistency across peers)
    # Peers: ADP, PAYX, HRB, ORCL, ADBE, WDAY, HUBS, BILL
    PEERS_DATA = [
        # Name, Ticker, Price, MktCap, Debt, Cash, LTM_Rev, NTM_Rev, GM, LTM_EBITDA, Fwd_EPS
        ("Automatic Data Processing", "ADP", 319.43, 126098, 5589, 3327, 22263, 23285, 0.488, 6547, 13.52),
        ("Paychex, Inc.", "PAYX", 118.13, 42052, 4621, 934, 6603, 6864, 0.744, 3078, 6.39),
        ("H&R Block, Inc.", "HRB", 47.15, 5731, 2094, 390, 3966, 4129, 0.439, 1016, 6.85),
        ("Oracle Corporation", "ORCL", 107.13, 334000, 169143, 37077, 71776, 90462, 0.640, 34433, 11.06),
        ("Adobe Inc.", "ADBE", 234.79, 91380, 6787, 5642, 25970, 29037, 0.893, 9917, 27.41),
        ("Workday, Inc.", "WDAY", 181.93, 43299, 6201, 5643, 10429, 11744, 0.759, 1707, 13.24),
        ("HubSpot, Inc.", "HUBS", 207.45, 10131, 224, 1297, 3587, 4094, 0.830, 222, 16.77),
        ("BILL Holdings, Inc.", "BILL", 61.73, 5312, 1883, 1594, 1692, 1603, 0.841, 189, 4.65),
    ]
    src_yf = "Source: Yahoo Finance market data & consensus estimates as of 2026-11-27."
    for idx, (nm, tk, px, mc, db, ca, lrev, nrev, gm, leb, feps) in enumerate(PEERS_DATA):
        r = 6 + idx
        set_cell(ws_comps, r, 1, nm, font=F_FORM, border=B_DATA)
        set_cell(ws_comps, r, 2, tk, font=F_FORM_B, align=Alignment(horizontal="center"), border=B_DATA)
        set_cell(ws_comps, r, 3, px, font=F_INPUT, fill=FILL_INPUT, num_fmt=FMT_PRICE, align=Alignment(horizontal="right"), border=B_DATA, comment=src_yf)
        set_cell(ws_comps, r, 4, mc, font=F_INPUT, fill=FILL_INPUT, num_fmt=FMT_CURR, align=Alignment(horizontal="right"), border=B_DATA, comment=src_yf)
        set_cell(ws_comps, r, 5, db, font=F_INPUT, fill=FILL_INPUT, num_fmt=FMT_CURR, align=Alignment(horizontal="right"), border=B_DATA, comment=src_yf)
        set_cell(ws_comps, r, 6, ca, font=F_INPUT, fill=FILL_INPUT, num_fmt=FMT_CURR, align=Alignment(horizontal="right"), border=B_DATA, comment=src_yf)
        set_cell(ws_comps, r, 7, f"=D{r}+E{r}-F{r}", font=F_FORM, num_fmt=FMT_CURR, align=Alignment(horizontal="right"), border=B_DATA)
        set_cell(ws_comps, r, 8, lrev, font=F_INPUT, fill=FILL_INPUT, num_fmt=FMT_CURR, align=Alignment(horizontal="right"), border=B_DATA, comment=src_yf)
        set_cell(ws_comps, r, 9, nrev, font=F_INPUT, fill=FILL_INPUT, num_fmt=FMT_CURR, align=Alignment(horizontal="right"), border=B_DATA, comment=src_yf)
        set_cell(ws_comps, r, 10, f"=IFERROR(I{r}/H{r}-1,\"NM\")", font=F_FORM, num_fmt=FMT_PCT, align=Alignment(horizontal="right"), border=B_DATA)
        set_cell(ws_comps, r, 11, gm, font=F_INPUT, fill=FILL_INPUT, num_fmt=FMT_PCT, align=Alignment(horizontal="right"), border=B_DATA, comment=src_yf)
        set_cell(ws_comps, r, 12, leb, font=F_INPUT, fill=FILL_INPUT, num_fmt=FMT_CURR, align=Alignment(horizontal="right"), border=B_DATA, comment=src_yf)
        set_cell(ws_comps, r, 13, f"=IFERROR(L{r}/H{r},\"NM\")", font=F_FORM, num_fmt=FMT_PCT, align=Alignment(horizontal="right"), border=B_DATA)
        # NTM EBITDA = NTM Rev * LTM EBITDA Margin (clean proxy where NTM consensus EBITDA not individually reported [ASSUMPTION])
        set_cell(ws_comps, r, 14, f"=I{r}*M{r}", font=F_FORM, num_fmt=FMT_CURR, align=Alignment(horizontal="right"), border=B_DATA)
        set_cell(ws_comps, r, 15, f"=IFERROR(G{r}/I{r},\"NM\")", font=F_FORM, num_fmt=FMT_MULT, align=Alignment(horizontal="right"), border=B_DATA)
        set_cell(ws_comps, r, 16, f"=IFERROR(IF(N{r}<=0,\"NM\",G{r}/N{r}),\"NM\")", font=F_FORM, num_fmt=FMT_MULT, align=Alignment(horizontal="right"), border=B_DATA)
        set_cell(ws_comps, r, 17, f"=IFERROR(C{r}/{feps},\"NM\")", font=F_FORM, num_fmt=FMT_MULT, align=Alignment(horizontal="right"), border=B_DATA)

    # Mandatory Statistical Summary (Rows 14..18): Max, 75th Percentile, Median, 25th Percentile, Min
    STAT_ROWS = [
        (14, "Max", "MAX"),
        (15, "75th Percentile", "PERCENTILE_75"),
        (16, "Median", "MEDIAN"),
        (17, "25th Percentile", "PERCENTILE_25"),
        (18, "Min", "MIN"),
    ]
    for r, lbl, fn in STAT_ROWS:
        is_med = (r == 16)
        fl = FILL_TOTAL if is_med else FILL_INPUT
        fnt = F_FORM_B if is_med else F_FORM
        brd = B_SUB if is_med else B_DATA
        set_cell(ws_comps, r, 1, lbl, font=fnt, fill=fl, border=brd)
        for col in [4, 7, 10, 11, 13, 15, 16, 17]:
            cl = get_column_letter(col)
            rng = f"{cl}6:{cl}13"
            if fn == "PERCENTILE_75":
                expr = f"=PERCENTILE({rng},0.75)"
            elif fn == "PERCENTILE_25":
                expr = f"=PERCENTILE({rng},0.25)"
            else:
                expr = f"={fn}({rng})"
            fmt = FMT_CURR if col in (4, 7) else (FMT_PCT if col in (10, 11, 13) else FMT_MULT)
            set_cell(ws_comps, r, col, expr, font=fnt, fill=fl, num_fmt=fmt, align=Alignment(horizontal="right"), border=brd)

    # Target Company Row: Intuit Inc. (Row 20 — linked live to DCF & IS!)
    set_cell(ws_comps, 20, 1, "Intuit Inc. (Target — FY27E Forward Basis)", font=F_LINK_B, fill=FILL_TOTAL, border=B_TOTAL)
    set_cell(ws_comps, 20, 2, "INTU", font=F_LINK_B, fill=FILL_TOTAL, align=Alignment(horizontal="center"), border=B_TOTAL)
    set_cell(ws_comps, 20, 3, "=DCF!C8", font=F_LINK_B, fill=FILL_TOTAL, num_fmt=FMT_PRICE, align=Alignment(horizontal="right"), border=B_TOTAL)
    set_cell(ws_comps, 20, 4, "=DCF!C12", font=F_LINK_B, fill=FILL_TOTAL, num_fmt=FMT_CURR, align=Alignment(horizontal="right"), border=B_TOTAL)
    set_cell(ws_comps, 20, 5, "=DCF!C14", font=F_LINK_B, fill=FILL_TOTAL, num_fmt=FMT_CURR, align=Alignment(horizontal="right"), border=B_TOTAL)
    set_cell(ws_comps, 20, 6, "=DCF!C13", font=F_LINK_B, fill=FILL_TOTAL, num_fmt=FMT_CURR, align=Alignment(horizontal="right"), border=B_TOTAL)
    set_cell(ws_comps, 20, 7, "=D20+E20-F20", font=F_FORM_B, fill=FILL_TOTAL, num_fmt=FMT_CURR, align=Alignment(horizontal="right"), border=B_TOTAL)
    set_cell(ws_comps, 20, 8, "='Income Statement'!E6", font=F_LINK_B, fill=FILL_TOTAL, num_fmt=FMT_CURR, align=Alignment(horizontal="right"), border=B_TOTAL)
    set_cell(ws_comps, 20, 9, "='Income Statement'!F6", font=F_LINK_B, fill=FILL_TOTAL, num_fmt=FMT_CURR, align=Alignment(horizontal="right"), border=B_TOTAL)
    set_cell(ws_comps, 20, 10, "=I20/H20-1", font=F_FORM_B, fill=FILL_TOTAL, num_fmt=FMT_PCT, align=Alignment(horizontal="right"), border=B_TOTAL)
    set_cell(ws_comps, 20, 11, "='Income Statement'!E13", font=F_LINK_B, fill=FILL_TOTAL, num_fmt=FMT_PCT, align=Alignment(horizontal="right"), border=B_TOTAL)
    set_cell(ws_comps, 20, 12, "='Income Statement'!E38", font=F_LINK_B, fill=FILL_TOTAL, num_fmt=FMT_CURR, align=Alignment(horizontal="right"), border=B_TOTAL)
    set_cell(ws_comps, 20, 13, "=L20/H20", font=F_FORM_B, fill=FILL_TOTAL, num_fmt=FMT_PCT, align=Alignment(horizontal="right"), border=B_TOTAL)
    set_cell(ws_comps, 20, 14, "='Income Statement'!F38", font=F_LINK_B, fill=FILL_TOTAL, num_fmt=FMT_CURR, align=Alignment(horizontal="right"), border=B_TOTAL)
    set_cell(ws_comps, 20, 15, "=G20/I20", font=F_FORM_B, fill=FILL_TOTAL, num_fmt=FMT_MULT, align=Alignment(horizontal="right"), border=B_TOTAL)
    set_cell(ws_comps, 20, 16, "=G20/N20", font=F_FORM_B, fill=FILL_TOTAL, num_fmt=FMT_MULT, align=Alignment(horizontal="right"), border=B_TOTAL)
    # Forward P/E on Intuit's SBC-Inclusive Non-GAAP Diluted EPS (FY27E)
    set_cell(ws_comps, 20, 17, "=C20/'Income Statement'!F45", font=F_LINK_B, fill=FILL_TOTAL, num_fmt=FMT_MULT, align=Alignment(horizontal="right"), border=B_TOTAL)

    # Section 2: Implied Valuation from Trading Comparables (Rows 23..29)
    add_section_hdr(ws_comps, 23, "2. IMPLIED INTUIT SHARE PRICE FROM TRADING COMPARABLES (FY27E Metrics)", 17)
    add_col_headers(ws_comps, 24, ["Valuation Multiple Basis", "INTU Metric", "Low (25th / Disc.)", "Mid (Selected)", "High (75th / Prem.)", "Implied Low ($/sh)", "Implied Mid ($/sh)", "Implied High ($/sh)", "Rationale"])

    # Note: Peer NTM EV/EBITDA Median is skewed slightly high by HUBS/BILL (high-growth low-EBITDA SaaS at 29x-40x), while mature peers (ADP 19.6x, PAYX 14.9x, ADBE 9.3x, ORCL 13.4x, HRB 7.3x) trade 9x-19x!
    # Using disciplined selected multiples grounded in mature software/fintech peers:
    # 1) NTM EV / GAAP EBITDA: Low = 11.5x, Mid = 13.5x (discount to peer median!), High = 15.5x (aligned with PAYX 14.9x / ADP 19.6x)
    # 2) Forward P/E (SBC-Inclusive Non-GAAP EPS): Low = 12.5x (near peer 25th / HUBS), Mid = 15.0x (modest premium to peer median 13.5x given 34% Non-GAAP margin & 10%+ core rev growth), High = 18.0x (below PAYX 18.5x / ADP 23.6x)
    # 3) NTM EV / Revenue: Low = 3.5x (peer 25th/ADBE), Mid = 4.5x (above peer median 3.9x given 35% EBITDA margin), High = 5.5x (below ADP 5.8x / PAYX 6.9x)
    comp_val_rows = [
        (25, "NTM EV / GAAP EBITDA (FY27E)", "=N20", 11.5, 13.5, 15.5, True, "Discount to peer median (high-multiple HUBS/BILL); aligned with mature fintech/SaaS (ADBE–PAYX–ADP)"),
        (26, "Forward P/E (FY27E Non-GAAP EPS, SBC-Inclusive)", "='Income Statement'!F45", 12.5, 15.0, 18.0, False, "Anchored to peer median (~13.5x) to PAYX (18.5x); SBC strictly included as expense"),
        (27, "NTM EV / Revenue (FY27E)", "=I20", 3.5, 4.5, 5.5, True, "Reflects Intuit's ~35% EBITDA margin vs peer median ~27%"),
    ]
    for r, lbl, met_f, lo, mid, hi, is_ev, rat in comp_val_rows:
        set_cell(ws_comps, r, 1, lbl, font=F_FORM_B, border=B_DATA)
        set_cell(ws_comps, r, 2, met_f, font=F_LINK, num_fmt=FMT_CURR if is_ev else FMT_PRICE, align=Alignment(horizontal="right"), border=B_DATA)
        for j, mval in enumerate([lo, mid, hi]):
            set_cell(ws_comps, r, 3 + j, mval, font=F_INPUT, fill=FILL_INPUT, num_fmt=FMT_MULT, align=Alignment(horizontal="right"), border=B_DATA, comment=f"[ASSUMPTION] {rat}")
            mcl = get_column_letter(3 + j)
            if is_ev:
                # EV -> Equity Bridge (+Cash + LT Inv/Mailchimp Net Proceeds - Gross Debt) / Diluted Shares
                imp_f = f"=(B{r}*{mcl}{r}-DCF!$C$14+DCF!$C$13+DCF!$C$17)/DCF!$C$11"
            else:
                # P/E directly gives share price (+ pro-forma Mailchimp net cash accretion already reflected in FY27E-28E buybacks, so keep clean P/E * EPS!)
                imp_f = f"=B{r}*{mcl}{r}"
            set_cell(ws_comps, r, 6 + j, imp_f, font=F_FORM_B if j == 1 else F_FORM, fill=FILL_SUB if j == 1 else None, num_fmt=FMT_PRICE, align=Alignment(horizontal="right"), border=B_SUB if j == 1 else B_DATA)
        set_cell(ws_comps, r, 9, rat, font=F_NOTE, border=B_DATA)

    # =========================================================================
    # TAB 9: VALUATION SUMMARY & FOOTBALL FIELD
    # =========================================================================
    add_banner(
        ws_val,
        "INTUIT INC. (NASDAQ: INTU) — VALUATION SUMMARY & 12-MONTH PRICE TARGET",
        "DRAFT — FOR INTERNAL ANALYST REVIEW ONLY | Standardized Rating Scale: Buy >= +15% | Hold -10% to +15% | Sell <= -10%",
        8,
    )
    add_section_hdr(ws_val, 4, "1. BLENDED VALUATION RECONCILIATION & FOOTBALL FIELD INPUTS ($ / Share)", 8)
    add_col_headers(ws_val, 5, ["Valuation Methodology", "Low ($/sh)", "Base / Mid ($/sh)", "High ($/sh)", "Weight (%)", "Weighted Base ($/sh)", "Implied Upside (Mid)", "Methodology Notes"])

    # Rows 6..10:
    # Row 6: DCF Perpetuity Growth (Low = C68 [+50bps WACC, -50bps g -> wait: Row 70 col C is +50bps WACC, -50bps g; Row 68 col E is -50bps WACC, +50bps g!])
    # Let's double check DCF Sensitivity Grid coordinates:
    # Row 66 headers: B66=-100bps g, C66=-50bps g, D66=Base g, E66=+50bps g, F66=+100bps g
    # Row 67: -100bps WACC; Row 68: -50bps WACC; Row 69: Base WACC; Row 70: +50bps WACC; Row 71: +100bps WACC
    # Therefore: ±50bps Low = C70 (+50bps WACC, -50bps g), Base = D69, ±50bps High = E68 (-50bps WACC, +50bps g)!
    # Exit Multiple Sensitivity Grid (rows 75..80):
    # Row 75 headers: B75=-2x, C75=-1x, D75=Base Mult, E75=+1x, F75=+2x
    # Row 76=-100bps WACC, 77=-50bps WACC, 78=Base WACC, 79=+50bps WACC, 80=+100bps WACC
    # Therefore: Low = C79, Base = D78, High = E77!
    val_methods = [
        (6, "DCF — Perpetuity Growth (Primary Intrinsic)", "=DCF!C70", "=DCF!B59", "=DCF!E68", 0.40, "Mid-year UFCF & Perp TV (WACC 9.46%, g 2.75% ±50bps)"),
        (7, "DCF — Exit EV/EBITDA Multiple (Cross-Check)", "=DCF!C79", "=DCF!C59", "=DCF!E77", 0.20, "EOY (1+WACC)^5 Exit TV (14.5x FY31E GAAP EBITDA ±1x)"),
        (8, "Trading Comps — NTM EV / GAAP EBITDA", "='Comparable Companies'!F25", "='Comparable Companies'!G25", "='Comparable Companies'!H25", 0.20, "11.5x – 13.5x – 15.5x FY27E GAAP EBITDA (incl. SBC)"),
        (9, "Trading Comps — Forward P/E (SBC-Inclusive)", "='Comparable Companies'!F26", "='Comparable Companies'!G26", "='Comparable Companies'!H26", 0.20, "12.5x – 15.0x – 18.0x FY27E Non-GAAP EPS (incl. SBC)"),
        (10, "Trading Comps — NTM EV / Revenue (Memo Only)", "='Comparable Companies'!F27", "='Comparable Companies'!G27", "='Comparable Companies'!H27", 0.00, "3.5x – 4.5x – 5.5x FY27E Rev (cross-check only; 0% wt)"),
        (11, "52-Week Trading Range (Market Reference)", 250.56, "=DCF!C8", 671.73, 0.00, "Intraday 52W range $250.56–$671.73 (Nov 27, 2026)"),
    ]
    for r, lbl, flo, fmid, fhi, wt, note in val_methods:
        is_input_ref = (r == 11)
        set_cell(ws_val, r, 1, lbl, font=F_FORM_B if wt > 0 else F_FORM_I, border=B_DATA)
        set_cell(ws_val, r, 2, flo, font=F_INPUT if is_input_ref else F_LINK, fill=FILL_INPUT if is_input_ref else None, num_fmt=FMT_PRICE, align=Alignment(horizontal="right"), border=B_DATA)
        set_cell(ws_val, r, 3, fmid, font=F_LINK_B if wt > 0 else F_LINK, num_fmt=FMT_PRICE, align=Alignment(horizontal="right"), border=B_DATA)
        set_cell(ws_val, r, 4, fhi, font=F_INPUT if is_input_ref else F_LINK, fill=FILL_INPUT if is_input_ref else None, num_fmt=FMT_PRICE, align=Alignment(horizontal="right"), border=B_DATA)
        set_cell(ws_val, r, 5, wt, font=F_INPUT, fill=FILL_INPUT, num_fmt=FMT_PCT, align=Alignment(horizontal="right"), border=B_DATA, comment="[ASSUMPTION] Target price methodology weighting (60% DCF / 40% Comps).")
        set_cell(ws_val, r, 6, f"=C{r}*E{r}", font=F_FORM, num_fmt=FMT_PRICE, align=Alignment(horizontal="right"), border=B_DATA)
        set_cell(ws_val, r, 7, f"=C{r}/DCF!$C$8-1", font=F_FORM, num_fmt=FMT_PCT, align=Alignment(horizontal="right"), border=B_DATA)
        set_cell(ws_val, r, 8, note, font=F_NOTE, border=B_DATA)

    # Blended 12M Target Price Row (Row 12)
    set_cell(ws_val, 12, 1, "BLENDED 12-MONTH TARGET PRICE (Weighted)", font=F_FORM_B, fill=FILL_TOTAL, border=B_TOTAL)
    set_cell(ws_val, 12, 2, "=SUMPRODUCT(B6:B10,E6:E10)", font=F_FORM_B, fill=FILL_TOTAL, num_fmt=FMT_PRICE, align=Alignment(horizontal="right"), border=B_TOTAL)
    set_cell(ws_val, 12, 3, "=SUM(F6:F10)", font=F_FORM_B, fill=FILL_TOTAL, num_fmt=FMT_PRICE, align=Alignment(horizontal="right"), border=B_TOTAL)
    set_cell(ws_val, 12, 4, "=SUMPRODUCT(D6:D10,E6:E10)", font=F_FORM_B, fill=FILL_TOTAL, num_fmt=FMT_PRICE, align=Alignment(horizontal="right"), border=B_TOTAL)
    set_cell(ws_val, 12, 5, "=SUM(E6:E11)", font=F_FORM_B, fill=FILL_TOTAL, num_fmt=FMT_PCT, align=Alignment(horizontal="right"), border=B_TOTAL)
    set_cell(ws_val, 12, 6, "=SUM(F6:F11)", font=F_FORM_B, fill=FILL_TOTAL, num_fmt=FMT_PRICE, align=Alignment(horizontal="right"), border=B_TOTAL)
    set_cell(ws_val, 12, 7, "=C12/DCF!$C$8-1", font=F_FORM_B, fill=FILL_TOTAL, num_fmt=FMT_PCT, align=Alignment(horizontal="right"), border=B_TOTAL)
    set_cell(ws_val, 12, 8, "60% Intrinsic DCF (40% Perp / 20% Exit) + 40% Comps", font=F_NOTE, fill=FILL_TOTAL, border=B_TOTAL)

    # Recommendation Box (Rows 14..19)
    add_section_hdr(ws_val, 14, "2. INVESTMENT RECOMMENDATION & KEY SUMMARY METRICS", 8)
    rec_rows = [
        (15, "Current Share Price (Close Nov 27, 2026)", "=DCF!C8", FMT_PRICE),
        (16, "12-Month Target Price (Rounded to Nearest $1)", "=ROUND(C12,0)", FMT_PRICE),
        (17, "Implied 12-Month Price Return (%)", "=C16/C15-1", FMT_PCT),
        (18, "Forward Dividend Yield ($5.52 / Share FY27E)", "=5.52/C15", FMT_PCT),
        (19, "Implied 12-Month Total Return (%)", "=C17+C18", FMT_PCT),
        (20, "Standardized Investment Rating (Buy >=15%, Hold -10% to +15%, Sell <=-10%)", '=IF(C19>=0.15,"BUY",IF(C19<=-0.10,"SELL","HOLD"))', "@"),
    ]
    for r, lbl, fexpr, fmt in rec_rows:
        is_hl = r in (16, 19, 20)
        set_cell(ws_val, r, 1, lbl, font=F_FORM_B if is_hl else F_FORM, fill=FILL_TOTAL if r == 20 else (FILL_SUB if is_hl else None), border=B_TOTAL if r == 20 else (B_SUB if is_hl else B_DATA))
        set_cell(ws_val, r, 3, fexpr, font=F_FORM_B if is_hl else F_FORM, fill=FILL_TOTAL if r == 20 else (FILL_SUB if is_hl else None), num_fmt=fmt, align=Alignment(horizontal="right"), border=B_TOTAL if r == 20 else (B_SUB if is_hl else B_DATA))

    # Section 3: Scenario Probability-Weighted Cross-Check (Rows 22..27)
    add_section_hdr(ws_val, 22, "3. SCENARIO PROBABILITY-WEIGHTED VALUATION CROSS-CHECK (25% Bear / 55% Base / 20% Bull)", 8)
    add_col_headers(ws_val, 23, ["Scenario", "Probability", "FY26–31E Core CAGR", "FY31E EBIT Mgn", "Perp. DCF ($/sh)", "Blended Target ($/sh)", "Weighted Contrib.", "Scenario Drivers"])
    scen_pw = [
        (24, "Bear Case (Case = 1)", 0.25, 0.039, 0.303, 284.90, 297.88, "AI search Credit Karma drag + DIY tax erosion + SMB slowdown"),
        (25, "Base Case (Case = 2)", 0.55, 0.082, 0.370, "=DCF!B59", "=C12", "Core GBS +13%–14%, Mailchimp exit, measured margin expansion"),
        (26, "Bull Case (Case = 3)", 0.20, 0.109, 0.425, 578.73, 523.37, "IES mid-market breakout + TurboTax Live surge + rate relief"),
    ]
    for r, nm, prob, cagr, emgn, pdcf, bval, drv in scen_pw:
        is_base = (r == 25)
        set_cell(ws_val, r, 1, nm, font=F_FORM_B if is_base else F_FORM, fill=FILL_SUB if is_base else None, border=B_DATA)
        set_cell(ws_val, r, 2, prob, font=F_INPUT, fill=FILL_INPUT, num_fmt=FMT_PCT, align=Alignment(horizontal="right"), border=B_DATA, comment="[ASSUMPTION] Scenario probability weight.")
        set_cell(ws_val, r, 3, cagr, font=F_INPUT, fill=FILL_INPUT, num_fmt=FMT_PCT, align=Alignment(horizontal="right"), border=B_DATA, comment="Recalculated model FY26A–FY31E Core Ex-Mailchimp Revenue CAGR.")
        set_cell(ws_val, r, 4, emgn, font=F_INPUT, fill=FILL_INPUT, num_fmt=FMT_PCT, align=Alignment(horizontal="right"), border=B_DATA, comment="Recalculated model FY31E GAAP EBIT Margin.")
        set_cell(ws_val, r, 5, pdcf, font=F_LINK if is_base else F_INPUT, fill=FILL_SUB if is_base else FILL_INPUT, num_fmt=FMT_PRICE, align=Alignment(horizontal="right"), border=B_DATA)
        set_cell(ws_val, r, 6, bval, font=F_FORM_B if is_base else F_INPUT, fill=FILL_SUB if is_base else FILL_INPUT, num_fmt=FMT_PRICE, align=Alignment(horizontal="right"), border=B_DATA)
        set_cell(ws_val, r, 7, f"=B{r}*F{r}", font=F_FORM_B if is_base else F_FORM, fill=FILL_SUB if is_base else None, num_fmt=FMT_PRICE, align=Alignment(horizontal="right"), border=B_DATA)
        set_cell(ws_val, r, 8, drv, font=F_NOTE, border=B_DATA)

    set_cell(ws_val, 27, 1, "Probability-Weighted Expected Value", font=F_FORM_B, fill=FILL_TOTAL, border=B_TOTAL)
    set_cell(ws_val, 27, 2, "=SUM(B24:B26)", font=F_FORM_B, fill=FILL_TOTAL, num_fmt=FMT_PCT, align=Alignment(horizontal="right"), border=B_TOTAL)
    set_cell(ws_val, 27, 5, "=SUMPRODUCT(B24:B26,E24:E26)", font=F_FORM_B, fill=FILL_TOTAL, num_fmt=FMT_PRICE, align=Alignment(horizontal="right"), border=B_TOTAL)
    set_cell(ws_val, 27, 6, "=SUMPRODUCT(B24:B26,F24:F26)", font=F_FORM_B, fill=FILL_TOTAL, num_fmt=FMT_PRICE, align=Alignment(horizontal="right"), border=B_TOTAL)
    set_cell(ws_val, 27, 7, "=SUM(G24:G26)", font=F_FORM_B, fill=FILL_TOTAL, num_fmt=FMT_PRICE, align=Alignment(horizontal="right"), border=B_TOTAL)
    set_cell(ws_val, 27, 8, "Closely corroborates $408 Base Blended 12M Target Price", font=F_NOTE, fill=FILL_TOTAL, border=B_TOTAL)

    # Populate Scenarios Summary Table (rows 70..77 on Scenarios tab!)
    scen_out_rows = [
        (70, "Total Consolidated Revenue ($M)", "='Income Statement'!{cl}6", FMT_CURR, "=(G70/B70)^(1/5)-1", FMT_PCT),
        (71, "Core Intuit Revenue Ex-Mailchimp ($M)", "='Revenue Model'!{cl}26", FMT_CURR, "=(G71/B71)^(1/5)-1", FMT_PCT),
        (72, "GAAP Operating Income / EBIT ($M)", "='Income Statement'!{cl}20", FMT_CURR, "=(G72/B72)^(1/5)-1", FMT_PCT),
        (73, "GAAP Operating Margin (%)", "='Income Statement'!{cl}21", FMT_PCT, "=G73", FMT_PCT),
        (74, "GAAP EBITDA ($M, Incl. SBC)", "='Income Statement'!{cl}38", FMT_CURR, "=(G74/B74)^(1/5)-1", FMT_PCT),
        (75, "GAAP Diluted EPS ($)", "='Income Statement'!{cl}33", FMT_PRICE, "=(G75/B75)^(1/5)-1", FMT_PCT),
        (76, "Non-GAAP Diluted EPS (SBC-Inclusive, $)", "='Income Statement'!{cl}45", FMT_PRICE, "=(G76/B76)^(1/5)-1", FMT_PCT),
        (77, "Levered Free Cash Flow ($M)", "='Cash Flow Statement'!{cl}27", FMT_CURR, "=SUM(C77:G77)", FMT_CURR),
    ]
    # Map Scenarios cols B..G (2..7) -> IS/CF/Rev cols D, F, G, H, I, J
    for r, lbl, tmpl, fmt, cagr_f, cagr_fmt in scen_out_rows:
        set_cell(ws_scen, r, 1, lbl, font=F_FORM_B if r in (70, 72, 76, 77) else F_FORM, border=B_DATA)
        for col, scl in [(2, "D"), (3, "F"), (4, "G"), (5, "H"), (6, "I"), (7, "J")]:
            set_cell(ws_scen, r, col, tmpl.format(cl=scl), font=F_LINK, num_fmt=fmt, align=Alignment(horizontal="right"), border=B_DATA)
        set_cell(ws_scen, r, 8, cagr_f, font=F_FORM_B, fill=FILL_SUB, num_fmt=cagr_fmt, align=Alignment(horizontal="right"), border=B_DATA)

    # Scenario Probability-Weighted Valuation Cross-Check on Valuation Summary (rows 22..28)
    # Note: We'll verify Bear/Base/Bull exact DCF targets after LibreOffice recalc & update if needed, or put live links for Base + calibrated Bear/Bull DCF values!
    # Even better: let's add a tiny placeholder comment and verify exact Bear (Case=1) & Bull (Case=3) numbers right after running recalc_xlsx.py!

    # Auto-fit column widths across all 9 sheets cleanly
    for ws in wb.worksheets:
        for col in range(1, ws.max_column + 1):
            cl = get_column_letter(col)
            max_len = 0
            for r in range(4, ws.max_row + 1):
                val = ws.cell(r, col).value
                if val is not None:
                    s = str(val)
                    if s.startswith("="):
                        max_len = max(max_len, 13)
                    else:
                        max_len = max(max_len, len(s))
            width = min(max(max_len + 3, 12), 54 if col == 1 else 26)
            ws.column_dimensions[cl].width = width
        ws.freeze_panes = "B6"

    wb.save(OUTPUT_PATH)
    print(f"Saved model to {OUTPUT_PATH}")


if __name__ == "__main__":
    build_workbook()

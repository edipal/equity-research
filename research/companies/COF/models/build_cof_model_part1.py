#!/usr/bin/env python3
"""Part 1 of COF Integrated Bank Financial Model Builder: Styling + Tabs 1-6 (Scenarios, Revenue Model, IS, BS, CF, RegCapital)."""

from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
from openpyxl.utils import get_column_letter
from openpyxl.comments import Comment
from openpyxl.worksheet.datavalidation import DataValidation
from cof_data import MARKET, HIST_COLS, PROJ_COLS, ALL_COLS, HIST_IS, HIST_BS, HIST_CF, SCENARIOS

# Institutional Blue/Grey Palette (.agents/rules/financial-modeling.md)
NAVY_FILL   = PatternFill("solid", fgColor="1F4E79")
SUBHDR_FILL = PatternFill("solid", fgColor="D9E1F2")
INPUT_FILL  = PatternFill("solid", fgColor="F2F2F2")
TOTAL_FILL  = PatternFill("solid", fgColor="BDD7EE")
WHITE_FILL  = PatternFill("solid", fgColor="FFFFFF")

F_TITLE  = Font(name="Calibri", size=13, bold=True, color="FFFFFF")
F_SEC    = Font(name="Calibri", size=11, bold=True, color="FFFFFF")
F_HDR    = Font(name="Calibri", size=10, bold=True, color="000000")
F_INPUT  = Font(name="Calibri", size=10, bold=False, color="0000FF")
F_INPUTB = Font(name="Calibri", size=10, bold=True, color="0000FF")
F_FORM   = Font(name="Calibri", size=10, bold=False, color="000000")
F_FORMB  = Font(name="Calibri", size=10, bold=True, color="000000")
F_LINK   = Font(name="Calibri", size=10, bold=False, color="008000")
F_LINKB  = Font(name="Calibri", size=10, bold=True, color="008000")
F_NOTE   = Font(name="Calibri", size=9, italic=True, color="595959")

THIN_SIDE = Side(style="thin", color="BFBFBF")
DARK_TOP  = Side(style="thin", color="1F4E79")
DBL_BOT   = Side(style="double", color="1F4E79")

B_DATA  = Border(bottom=Side(style="hair", color="D9D9D9"))
B_TOTAL = Border(top=DARK_TOP, bottom=DBL_BOT)
B_SUB   = Border(top=THIN_SIDE, bottom=THIN_SIDE)
B_BOX   = Border(left=THIN_SIDE, right=THIN_SIDE, top=THIN_SIDE, bottom=THIN_SIDE)

FMT_USD   = "#,##0;(#,##0);\"-\""
FMT_USD1  = "#,##0.0;(#,##0.0);\"-\""
FMT_EPS   = "$#,##0.00;($#,##0.00);\"-\""
FMT_PCT   = "0.0%"
FMT_PCT2  = "0.00%"
FMT_MULT  = "0.00\"x\""
FMT_SH    = "#,##0.0"

AL_L = Alignment(horizontal="left", vertical="center")
AL_R = Alignment(horizontal="right", vertical="center")
AL_C = Alignment(horizontal="center", vertical="center")


def style_banner(ws, row, title, max_col=13, is_title=False):
    ws.merge_cells(start_row=row, start_column=1, end_row=row, end_column=max_col)
    c = ws.cell(row, 1, title)
    c.font = F_TITLE if is_title else F_SEC
    c.fill = NAVY_FILL
    c.alignment = AL_L
    ws.row_dimensions[row].height = 24 if is_title else 20


def style_subhdr(ws, row, labels):
    for idx, val in enumerate(labels, 1):
        c = ws.cell(row, idx, val)
        c.font = F_HDR
        c.fill = SUBHDR_FILL
        c.alignment = AL_L if idx == 1 else AL_C
        c.border = B_SUB
    ws.row_dimensions[row].height = 20


def set_cell(ws, r, c, val, fmt=None, font=F_FORM, fill=None, align=AL_R, border=B_DATA, comment=None):
    cell = ws.cell(r, c, val)
    cell.font = font
    if fmt:
        cell.number_format = fmt
    if fill:
        cell.fill = fill
    if align:
        cell.alignment = align
    if border:
        cell.border = border
    if comment:
        cell.comment = Comment(comment, "Equity Research Harness")
    return cell


def set_col_widths(ws, widths):
    for col_idx, w in widths.items():
        ws.column_dimensions[get_column_letter(col_idx)].width = w
    ws.views.sheetView[0].showGridLines = True


def build_scenarios_tab(wb):
    ws = wb.create_sheet("Scenarios")
    style_banner(ws, 1, "CAPITAL ONE FINANCIAL CORPORATION (NYSE: COF) — SCENARIO CONTROL & DRIVERS", 8, True)
    ws.cell(2, 1, "DRAFT — FOR INTERNAL ANALYST REVIEW ONLY (NOT INVESTMENT ADVICE) | All Drivers [ASSUMPTION] unless cited").font = F_NOTE

    # Active Case Selector at B4
    ws.cell(4, 1, "Active Scenario Selector (1=Bear, 2=Base, 3=Bull)").font = F_FORMB
    set_cell(ws, 4, 2, 2, "0", F_INPUTB, TOTAL_FILL, AL_C, B_BOX,
             "Workbook Case Switch: 1=Bear Case, 2=Base Case, 3=Bull Case [ASSUMPTION]")
    set_cell(ws, 4, 3, '=CHOOSE(INT($B$4),"Bear Case","Base Case","Bull Case")', None, F_FORMB, TOTAL_FILL, AL_C, B_BOX)
    dv = DataValidation(type="whole", operator="between", formula1=1, formula2=3, allow_blank=False)
    ws.add_data_validation(dv)
    dv.add("B4")

    # Scalar Scenario Parameters (Rows 6-15)
    style_banner(ws, 6, "1. SCENARIO SCALAR PARAMETERS (VALUATION, CAPITAL & DIVIDEND POLICY)", 8)
    style_subhdr(ws, 7, ["Parameter", "Unit", "Bear (1)", "Base (2)", "Bull (3)", "Active Case", "Basis / Notes", ""])

    scalars = [
        (8,  "Target CET1 Capital Ratio Floor", "%", "target_cet1", FMT_PCT2, "200 bps buffer over 9.0% Fed min+SCB (locked through Jan 2028) [ASSUMPTION]"),
        (9,  "Annual Common DPS Growth Rate", "%", "dps_growth", FMT_PCT, "7% Base annual dividend step-up from $3.20/sh [ASSUMPTION]"),
        (10, "Equity Beta (5Y Monthly / Re-Rating)", "x", "beta", "0.00", "Live 5Y beta 1.09 (yfinance 2026-11-30); Bull 1.00 network re-rate [ASSUMPTION]"),
        (11, "Terminal Perpetuity Growth Rate (g)", "%", "term_g", FMT_PCT2, "Strictly <=3.5% nominal GDP ceiling and < Ke [ASSUMPTION]"),
        (12, "Terminal Exit P/E Multiple (Cross-Check)", "x", "exit_pe", FMT_MULT, "Applied to FY31E GAAP Net Income to Common [ASSUMPTION]"),
        (13, "Forward P/E Trading Comp Multiple (FY27E)", "x", "fwd_pe_mult", FMT_MULT, "10.5x Base vs 10.0x U.S. bank peer median [ASSUMPTION]"),
    ]
    for r, lbl, unit, key, fmt, note in scalars:
        set_cell(ws, r, 1, lbl, None, F_FORM, None, AL_L)
        set_cell(ws, r, 2, unit, None, F_FORM, None, AL_C)
        for ci, case_id in [(3, 1), (4, 2), (5, 3)]:
            set_cell(ws, r, ci, SCENARIOS[case_id][key], fmt, F_INPUT, INPUT_FILL, AL_R, B_DATA, f"Scenario {case_id} driver [ASSUMPTION]")
        set_cell(ws, r, 6, f"=INDEX(C{r}:E{r},1,INT($B$4))", fmt, F_FORMB, TOTAL_FILL, AL_R, B_SUB)
        set_cell(ws, r, 7, note, None, F_NOTE, None, AL_L)

    # Stacked Annual Operating Driver Blocks (Bear Rows 18-26, Base Rows 29-37, Bull Rows 40-48 -> Active Rows 51-59)
    driver_specs = [
        ("Credit Card Loan Growth (%)", "cc_loan_gr", FMT_PCT),
        ("Consumer Banking Loan Growth (%)", "cons_loan_gr", FMT_PCT),
        ("Commercial Banking Loan Growth (%)", "comm_loan_gr", FMT_PCT),
        ("Net Interest Margin (NIM on Avg IEA)", "nim", FMT_PCT2),
        ("Non-Interest Income Growth (%)", "nonii_gr", FMT_PCT),
        ("Provision Rate (% of Avg Loans)", "prov_rate", FMT_PCT2),
        ("Operating Expense ex-Mktg (% of Net Rev)", "opex_ex_mkt_r", FMT_PCT),
        ("Marketing Expense (% of Net Rev)", "mktg_r", FMT_PCT),
        ("Effective Tax Rate (%)", "tax_rate", FMT_PCT),
    ]
    block_starts = [(1, 17, "2A. BEAR CASE OPERATING ASSUMPTIONS (CASE = 1)"),
                    (2, 28, "2B. BASE CASE OPERATING ASSUMPTIONS (CASE = 2)"),
                    (3, 39, "2C. BULL CASE OPERATING ASSUMPTIONS (CASE = 3)")]
    for case_id, bstart, btitle in block_starts:
        style_banner(ws, bstart, btitle, 8)
        style_subhdr(ws, bstart + 1, ["Operating Driver [ASSUMPTION]"] + PROJ_COLS + ["Notes"])
        for idx, (lbl, key, fmt) in enumerate(driver_specs):
            r = bstart + 2 + idx
            set_cell(ws, r, 1, lbl, None, F_FORM, None, AL_L)
            for j, val in enumerate(SCENARIOS[case_id][key]):
                set_cell(ws, r, 2 + j, val, fmt, F_INPUT, INPUT_FILL, AL_R, B_DATA,
                         f"{SCENARIOS[case_id]['name']} {PROJ_COLS[j]} [ASSUMPTION]")

    # Active Case Consolidated Block (Rows 50-60) — uniform stride = 11 rows between blocks (19, 30, 41)
    style_banner(ws, 50, "3. ACTIVE CASE OPERATING DRIVERS (LIVE INDEX TOGGLE)", 8)
    style_subhdr(ws, 51, ["Active Scenario Operating Driver"] + PROJ_COLS + ["Formula"])
    for idx, (lbl, key, fmt) in enumerate(driver_specs):
        r = 52 + idx
        r_bear, r_base, r_bull = 19 + idx, 30 + idx, 41 + idx
        set_cell(ws, r, 1, lbl, None, F_FORMB, None, AL_L)
        for j in range(6):
            col_l = get_column_letter(2 + j)
            set_cell(ws, r, 2 + j, f"=CHOOSE(INT($B$4),{col_l}{r_bear},{col_l}{r_base},{col_l}{r_bull})",
                     fmt, F_FORMB, TOTAL_FILL if idx in (3, 5, 6) else WHITE_FILL, AL_R)
        set_cell(ws, r, 8, "Live CHOOSE(Case)", None, F_NOTE, None, AL_L)

    # Section 4: Live Scenario Output Summary (linked from IS, BS, RegCapital, Valuation Summary)
    style_banner(ws, 63, "4. ACTIVE CASE FINANCIAL & VALUATION OUTPUT SNAPSHOT", 8)
    style_subhdr(ws, 64, ["Key Output Metric (Active Case)"] + PROJ_COLS + ["Link Source"])
    snap_rows = [
        (65, "Total Net Revenue ($M)", "'Income Statement'!{c}13", FMT_USD),
        (66, "Pre-Provision Net Revenue (PPNR, $M)", "'Income Statement'!{c}23", FMT_USD),
        (67, "Provision for Credit Losses ($M)", "'Income Statement'!{c}14", FMT_USD),
        (68, "GAAP Net Income to Common ($M)", "'Income Statement'!{c}30", FMT_USD),
        (69, "GAAP Diluted EPS ($/sh)", "'Income Statement'!{c}32", FMT_EPS),
        (70, "Efficiency Ratio (%)", "'Income Statement'!{c}36", FMT_PCT),
        (71, "Return on Tangible Common Equity (ROTCE %)", "'Income Statement'!{c}39", FMT_PCT),
        (72, "CET1 Ratio (Basel III Standardized %)", "'RegCapital'!{c}12", FMT_PCT2),
        (73, "Tangible Book Value Per Share (TBVPS, $)", "'Balance Sheet'!{c}35", FMT_EPS),
        (74, "Balance Sheet Check (Must = 0.00)", "'Balance Sheet'!{c}31", FMT_USD1),
    ]
    for r, lbl, fpat, fmt in snap_rows:
        set_cell(ws, r, 1, lbl, None, F_FORMB if r in (65, 68, 69, 74) else F_FORM, None, AL_L)
        for j in range(6):
            # In IS/BS/RegCapital, columns are B=FY21..G=LTM3Q26, H=FY26E..M=FY31E
            c_let = get_column_letter(8 + j)
            set_cell(ws, r, 2 + j, "=" + fpat.format(c=c_let), fmt, F_LINKB if r in (68, 69, 74) else F_LINK,
                     TOTAL_FILL if r in (69, 74) else None)
        set_cell(ws, r, 8, "Live cross-sheet link", None, F_NOTE, None, AL_L)

    set_col_widths(ws, {1: 42, 2: 14, 3: 14, 4: 14, 5: 14, 6: 14, 7: 14, 8: 26})
    return ws


def build_revenue_model_tab(wb):
    ws = wb.create_sheet("Revenue Model")
    style_banner(ws, 1, "CAPITAL ONE FINANCIAL CORPORATION (NYSE: COF) — LOAN PORTFOLIO, NIM & SEGMENT REVENUE MODEL ($M)", 13, True)
    ws.cell(2, 1, "Historical Actuals: FY2021-FY2025 10-Ks & Q3 2026 10-Q/Supplement | Forecast: FY2026E-FY2031E [ASSUMPTION]").font = F_NOTE
    style_subhdr(ws, 4, ["Line Item ($ Millions, except % / ratios)"] + ALL_COLS)

    # Section 1: Period-End Loan Portfolio & Earning Assets
    style_banner(ws, 5, "1. PERIOD-END LOANS HELD FOR INVESTMENT & EARNING ASSET BASE", 13)
    labels_loans = [
        (6, "Credit Card Loans (Domestic + Personal + Intl)"),
        (7, "Consumer Banking Loans (Auto + Retail)"),
        (8, "Commercial Banking Loans (C&I + CRE)"),
        (9, "Total Loans Held for Investment (Period-End)"),
        (10, "  Total Loan Growth (YoY %)"),
        (11, "Average Loans Held for Investment"),
        (12, "Average Interest-Earning Assets (IEA)"),
        (13, "Net Interest Margin (NIM = NII / Avg IEA)"),
        (14, "Net Interest Income (NII)"),
    ]
    for r, lbl in labels_loans:
        set_cell(ws, r, 1, lbl, None, F_FORMB if r in (9, 14) else F_FORM, None, AL_L)

    for i in range(6):
        c = 2 + i
        cl = get_column_letter(c)
        src = f"SEC Filing ({HIST_COLS[i]})"
        set_cell(ws, 6, c, HIST_BS["loans_cc"][i], FMT_USD, F_INPUT, INPUT_FILL, AL_R, B_DATA, src)
        set_cell(ws, 7, c, HIST_BS["loans_cons"][i], FMT_USD, F_INPUT, INPUT_FILL, AL_R, B_DATA, src)
        set_cell(ws, 8, c, HIST_BS["loans_comm"][i], FMT_USD, F_INPUT, INPUT_FILL, AL_R, B_DATA, src)
        set_cell(ws, 9, c, f"=SUM({cl}6:{cl}8)", FMT_USD, F_FORMB, TOTAL_FILL, AL_R, B_TOTAL)
        set_cell(ws, 10, c, "—" if i == 0 else f"=IFERROR({cl}9/{get_column_letter(c-1)}9-1,0)", FMT_PCT, F_FORM, None, AL_R)
        set_cell(ws, 11, c, HIST_IS["avg_loans"][i], FMT_USD, F_INPUT, INPUT_FILL, AL_R, B_DATA, src)
        set_cell(ws, 12, c, HIST_IS["avg_iea"][i], FMT_USD, F_INPUT, INPUT_FILL, AL_R, B_DATA, src)
        set_cell(ws, 13, c, f"={cl}14/{cl}12", FMT_PCT2, F_FORM)
        set_cell(ws, 14, c, HIST_IS["nii"][i], FMT_USD, F_INPUT, INPUT_FILL, AL_R, B_TOTAL, src)

    # Projections FY26E..FY31E (Cols H=8 .. M=13; note FY26E grows off FY25A col F=6!)
    for j in range(6):
        c = 8 + j
        cl = get_column_letter(c)
        prev_l = "F" if j == 0 else get_column_letter(c - 1)  # FY26E anchors to FY25A (col F)
        sc_col = get_column_letter(2 + j)  # Scenarios col B..G
        set_cell(ws, 6, c, f"={prev_l}6*(1+Scenarios!{sc_col}$52)", FMT_USD, F_FORM)
        set_cell(ws, 7, c, f"={prev_l}7*(1+Scenarios!{sc_col}$53)", FMT_USD, F_FORM)
        set_cell(ws, 8, c, f"={prev_l}8*(1+Scenarios!{sc_col}$54)", FMT_USD, F_FORM)
        set_cell(ws, 9, c, f"=SUM({cl}6:{cl}8)", FMT_USD, F_FORMB, TOTAL_FILL, AL_R, B_TOTAL)
        set_cell(ws, 10, c, f"={cl}9/{prev_l}9-1", FMT_PCT, F_FORM)
        set_cell(ws, 11, c, f"=({prev_l}9+{cl}9)/2", FMT_USD, F_FORM)
        # Avg IEA = Avg Loans + Avg Cash/Securities (~1.335x Avg Loans as liquidity normalizes from 1.38x in 2025)
        iea_ratio = 1.335 if j == 0 else (1.320 if j == 1 else 1.310)
        set_cell(ws, 12, c, f"={cl}11*{iea_ratio}", FMT_USD, F_FORM, None, AL_R, B_DATA,
                 f"Avg IEA/Avg Loans ratio ({iea_ratio:.3f}x) reflecting liquidity deployment into buybacks [ASSUMPTION]")
        set_cell(ws, 13, c, f"=Scenarios!{sc_col}$55", FMT_PCT2, F_LINK)
        set_cell(ws, 14, c, f"={cl}12*{cl}13", FMT_USD, F_FORMB, TOTAL_FILL, AL_R, B_TOTAL)

    # Section 2: Non-Interest Income Breakdown
    style_banner(ws, 16, "2. NON-INTEREST INCOME & DISCOVER NETWORK SYNERGY BUILD", 13)
    for r, lbl in [
        (17, "Discount & Interchange Fees, Net (incl. Discover Network / Durbin-Exempt Debit)"),
        (18, "Service Charges & Other Customer-Related Fees (incl. PULSE & Brex SaaS)"),
        (19, "Net Securities Gains / (Losses) & Other Non-Interest Income"),
        (20, "Total Non-Interest Income"),
        (21, "  Non-Interest Income Growth (YoY %)"),
        (22, "Consolidated Total Net Revenue (NII + Non-Interest Income)"),
        (23, "  Total Net Revenue Growth (YoY %)"),
        (24, "  Memo: Annualized Discover Network + Cost Synergies Realized ($M) [ASSUMPTION]"),
    ]:
        set_cell(ws, r, 1, lbl, None, F_FORMB if r in (20, 22) else F_FORM, None, AL_L)

    for i in range(6):
        c = 2 + i
        cl = get_column_letter(c)
        src = f"SEC Filing ({HIST_COLS[i]})"
        set_cell(ws, 17, c, HIST_IS["nonii_inter"][i], FMT_USD, F_INPUT, INPUT_FILL, AL_R, B_DATA, src)
        set_cell(ws, 18, c, HIST_IS["nonii_svc"][i], FMT_USD, F_INPUT, INPUT_FILL, AL_R, B_DATA, src)
        set_cell(ws, 19, c, HIST_IS["nonii_other"][i], FMT_USD, F_INPUT, INPUT_FILL, AL_R, B_DATA, src)
        set_cell(ws, 20, c, f"=SUM({cl}17:{cl}19)", FMT_USD, F_FORMB, SUBHDR_FILL, AL_R, B_SUB)
        set_cell(ws, 21, c, "—" if i == 0 else f"={cl}20/{get_column_letter(c-1)}20-1", FMT_PCT, F_FORM)
        set_cell(ws, 22, c, f"={cl}14+{cl}20", FMT_USD, F_FORMB, TOTAL_FILL, AL_R, B_TOTAL)
        set_cell(ws, 23, c, "—" if i == 0 else f"={cl}22/{get_column_letter(c-1)}22-1", FMT_PCT, F_FORM)
        syn_hist = [0, 0, 0, 0, 650, 1450][i]
        set_cell(ws, 24, c, syn_hist, FMT_USD, F_INPUT, INPUT_FILL, AL_R, B_DATA, "Est. realized Discover synergies (Q3 26 ~$1.8B annualized run-rate)")

    for j in range(6):
        c = 8 + j
        cl = get_column_letter(c)
        prev_l = "F" if j == 0 else get_column_letter(c - 1)
        sc_col = get_column_letter(2 + j)
        set_cell(ws, 20, c, f"={prev_l}20*(1+Scenarios!{sc_col}$56)", FMT_USD, F_FORMB, SUBHDR_FILL, AL_R, B_SUB)
        # Allocate Non-II sublines dynamically (Interchange expands from 64% to 68% on Durbin-exempt debit + credit migration)
        inter_sh = 0.655 + 0.005 * j
        svc_sh = 0.245 - 0.002 * j
        set_cell(ws, 17, c, f"={cl}20*{inter_sh:.4f}", FMT_USD, F_FORM)
        set_cell(ws, 18, c, f"={cl}20*{svc_sh:.4f}", FMT_USD, F_FORM)
        set_cell(ws, 19, c, f"={cl}20-{cl}17-{cl}18", FMT_USD, F_FORM)
        set_cell(ws, 21, c, f"={cl}20/{prev_l}20-1", FMT_PCT, F_FORM)
        set_cell(ws, 22, c, f"={cl}14+{cl}20", FMT_USD, F_FORMB, TOTAL_FILL, AL_R, B_TOTAL)
        set_cell(ws, 23, c, f"={cl}22/{prev_l}22-1", FMT_PCT, F_FORM)
        syn_proj = [1800, 2500, 2700, 2800, 2850, 2900][j]
        set_cell(ws, 24, c, f"={syn_proj}*CHOOSE(INT(Scenarios!$B$4),0.80,1.00,1.15)", FMT_USD, F_FORM)

    # Section 3: Business Segment Net Revenue Reconciliation (0.00 to Consolidated)
    style_banner(ws, 26, "3. BUSINESS SEGMENT NET REVENUE RECONCILIATION (EXACT 0.00 TIE-OUT)", 13)
    for r, lbl in [
        (27, "Credit Card — Domestic Card (incl. Brex B2B from Apr 2026)"),
        (28, "Credit Card — Personal Loans & International Card (U.K./Canada)"),
        (29, "  Total Credit Card Segment Net Revenue"),
        (30, "Consumer Banking — Auto, Retail Bank & Global Payment Network (Discover/PULSE)"),
        (31, "Commercial Banking (C&I, Multifamily/CRE, Treasury & Capital Markets)"),
        (32, "Other (Corporate Treasury / ALM / Residual)"),
        (33, "Total Segment Net Revenue"),
        (34, "Segment Reconciliation Check (Must = 0.00)"),
    ]:
        set_cell(ws, r, 1, lbl, None, F_FORMB if r in (29, 33, 34) else F_FORM, None, AL_L)

    for i in range(6):
        c = 2 + i
        cl = get_column_letter(c)
        src = f"SEC Filing Segment Note ({HIST_COLS[i]})"
        set_cell(ws, 27, c, HIST_IS["rev_cc_dom"][i], FMT_USD, F_INPUT, INPUT_FILL, AL_R, B_DATA, src)
        set_cell(ws, 28, c, HIST_IS["rev_cc_other"][i], FMT_USD, F_INPUT, INPUT_FILL, AL_R, B_DATA, src)
        set_cell(ws, 29, c, f"={cl}27+{cl}28", FMT_USD, F_FORMB, SUBHDR_FILL, AL_R, B_SUB)
        set_cell(ws, 30, c, HIST_IS["rev_cons_nii"][i] + HIST_IS["rev_cons_fee"][i], FMT_USD, F_INPUT, INPUT_FILL, AL_R, B_DATA, src)
        set_cell(ws, 31, c, HIST_IS["rev_comm"][i], FMT_USD, F_INPUT, INPUT_FILL, AL_R, B_DATA, src)
        set_cell(ws, 32, c, HIST_IS["rev_other"][i], FMT_USD, F_INPUT, INPUT_FILL, AL_R, B_DATA, src)
        set_cell(ws, 33, c, f"={cl}29+{cl}30+{cl}31+{cl}32", FMT_USD, F_FORMB, TOTAL_FILL, AL_R, B_TOTAL)
        set_cell(ws, 34, c, f"={cl}33-{cl}22", FMT_USD1, F_FORMB, TOTAL_FILL)

    for j in range(6):
        c = 8 + j
        cl = get_column_letter(c)
        prev_l = "F" if j == 0 else get_column_letter(c - 1)
        # Consumer Banking & Commercial Banking scale with their loan books + GPN network fees; Credit Card absorbs residual so exact 0.00 tie
        set_cell(ws, 30, c, f"=({cl}7/{prev_l}7)*{prev_l}30*(1+0.035*{1 if j<2 else 0.5})", FMT_USD, F_FORM)
        set_cell(ws, 31, c, f"=({cl}8/{prev_l}8)*{prev_l}31", FMT_USD, F_FORM)
        set_cell(ws, 32, c, 50.0, FMT_USD, F_INPUT, INPUT_FILL, AL_R, B_DATA, "Corporate Treasury residual [ASSUMPTION]")
        set_cell(ws, 29, c, f"={cl}22-{cl}30-{cl}31-{cl}32", FMT_USD, F_FORMB, SUBHDR_FILL, AL_R, B_SUB)
        set_cell(ws, 28, c, f"={prev_l}28*1.02", FMT_USD, F_FORM)
        set_cell(ws, 27, c, f"={cl}29-{cl}28", FMT_USD, F_FORM)
        set_cell(ws, 33, c, f"={cl}29+{cl}30+{cl}31+{cl}32", FMT_USD, F_FORMB, TOTAL_FILL, AL_R, B_TOTAL)
        set_cell(ws, 34, c, f"={cl}33-{cl}22", FMT_USD1, F_FORMB, TOTAL_FILL)

    # Section 4: Geographic Revenue Breakdown (U.S. vs International [U.K. & Canada])
    style_banner(ws, 36, "4. GEOGRAPHIC NET REVENUE DISAGGREGATION (U.S. VS. INTERNATIONAL U.K./CANADA)", 13)
    for r, lbl in [
        (37, "United States Net Revenue"),
        (38, "International Net Revenue (U.K. & Canada Card)"),
        (39, "Total Net Revenue by Geography"),
        (40, "  United States % Share"),
    ]:
        set_cell(ws, r, 1, lbl, None, F_FORMB if r == 39 else F_FORM, None, AL_L)

    for i in range(6):
        c = 2 + i
        cl = get_column_letter(c)
        set_cell(ws, 38, c, HIST_IS["geo_intl"][i], FMT_USD, F_INPUT, INPUT_FILL, AL_R, B_DATA, f"10-K/10-Q International Card ({HIST_COLS[i]})")
        set_cell(ws, 37, c, f"={cl}22-{cl}38", FMT_USD, F_FORM)
        set_cell(ws, 39, c, f"={cl}37+{cl}38", FMT_USD, F_FORMB, TOTAL_FILL, AL_R, B_TOTAL)
        set_cell(ws, 40, c, f"={cl}37/{cl}39", FMT_PCT, F_FORM)

    for j in range(6):
        c = 8 + j
        cl = get_column_letter(c)
        prev_l = "F" if j == 0 else get_column_letter(c - 1)
        set_cell(ws, 38, c, f"={prev_l}38*1.04", FMT_USD, F_FORM)
        set_cell(ws, 37, c, f"={cl}22-{cl}38", FMT_USD, F_FORM)
        set_cell(ws, 39, c, f"={cl}37+{cl}38", FMT_USD, F_FORMB, TOTAL_FILL, AL_R, B_TOTAL)
        set_cell(ws, 40, c, f"={cl}37/{cl}39", FMT_PCT, F_FORM)

    set_col_widths(ws, {1: 48, **{k: 13 for k in range(2, 14)}})
    return ws


def build_income_statement_tab(wb):
    ws = wb.create_sheet("Income Statement")
    style_banner(ws, 1, "CAPITAL ONE FINANCIAL CORPORATION (NYSE: COF) — CONSOLIDATED BANK INCOME STATEMENT ($M)", 13, True)
    ws.cell(2, 1, "GAAP Basis (SBC Strictly Expensed in Salaries & Benefits) | Sources: FY2021-FY2025 10-Ks, Q3 2026 10-Q & Supplement").font = F_NOTE
    style_subhdr(ws, 4, ["Income Statement ($ Millions, except EPS / Shares)"] + ALL_COLS)

    rows_meta = [
        (5,  "Total Interest Income", F_FORM, None, B_DATA),
        (6,  "Total Interest Expense", F_FORM, None, B_DATA),
        (7,  "Net Interest Income (NII)", F_FORMB, SUBHDR_FILL, B_SUB),
        (8,  "Discount & Interchange Fees, Net", F_FORM, None, B_DATA),
        (9,  "Service Charges & Other Customer-Related Fees", F_FORM, None, B_DATA),
        (10, "Net Securities Gains / (Losses) & Other Non-Interest Income", F_FORM, None, B_DATA),
        (11, "Total Non-Interest Income", F_FORMB, SUBHDR_FILL, B_SUB),
        (13, "Total Net Revenue", F_FORMB, TOTAL_FILL, B_TOTAL),
        (14, "Provision for Credit Losses", F_FORM, None, B_DATA),
        (15, "Net Interest Income & Non-II After Provision", F_FORM, None, B_SUB),
        (17, "Marketing Expense", F_FORM, None, B_DATA),
        (18, "Salaries & Associate Benefits (incl. SBC strictly expensed)", F_FORM, None, B_DATA),
        (19, "Amortization of Intangibles (Discover & Brex)", F_FORM, None, B_DATA),
        (20, "Other Operating Expenses (Occupancy, Tech/Data, Prof Svcs, Integration)", F_FORM, None, B_DATA),
        (21, "Total Non-Interest Expense (NIE)", F_FORMB, SUBHDR_FILL, B_SUB),
        (23, "Pre-Provision Net Revenue (PPNR)", F_FORMB, None, B_SUB),
        (24, "Income Before Income Taxes (Continuing Operations)", F_FORMB, SUBHDR_FILL, B_SUB),
        (25, "Income Tax Provision", F_FORM, None, B_DATA),
        (26, "Income from Continuing Operations, Net of Tax", F_FORM, None, B_DATA),
        (27, "Income / (Loss) from Discontinued Operations, Net of Tax", F_FORM, None, B_DATA),
        (28, "Net Income", F_FORMB, SUBHDR_FILL, B_SUB),
        (29, "Less: Preferred Dividends, Participating Securities & Redemption Impacts", F_FORM, None, B_DATA),
        (30, "Net Income Available to Common Stockholders (GAAP)", F_FORMB, TOTAL_FILL, B_TOTAL),
        (31, "Weighted-Average Diluted Common Shares (M)", F_FORM, None, B_DATA),
        (32, "Diluted EPS (GAAP, $/sh)", F_FORMB, TOTAL_FILL, B_TOTAL),
        (33, "Adjusted Net Income to Common (Non-GAAP, Ex-Acq Amort/Integ/Day-2)", F_FORM, None, B_DATA),
        (34, "Adjusted Diluted EPS (Non-GAAP, $/sh)", F_FORMB, SUBHDR_FILL, B_SUB),
        (35, "Net Interest Margin (NIM %)", F_FORM, None, B_DATA),
        (36, "Efficiency Ratio (GAAP NIE / Net Revenue %)", F_FORM, None, B_DATA),
        (37, "Operating Efficiency Ratio (Ex-Marketing %)", F_FORM, None, B_DATA),
        (38, "Return on Average Common Equity (ROCE %)", F_FORM, None, B_DATA),
        (39, "Return on Average Tangible Common Equity (ROTCE %)", F_FORMB, TOTAL_FILL, B_SUB),
        (40, "Memo: Stock-Based Compensation (Expensed in Line 18)", F_FORM, None, B_DATA),
        (41, "Memo: Discover & Brex Integration Costs (Expensed in Line 20)", F_FORM, None, B_DATA),
        (42, "Memo: Common Dividends Declared Per Share ($/sh)", F_FORM, None, B_DATA),
    ]
    for r, lbl, fnt, fl, brd in rows_meta:
        set_cell(ws, r, 1, lbl, None, fnt, None, AL_L)

    # Historicals (Cols B=2 .. G=7)
    for i in range(6):
        c = 2 + i
        cl = get_column_letter(c)
        src = f"SEC Filing ({HIST_COLS[i]})"
        set_cell(ws, 5, c, HIST_IS["int_income"][i], FMT_USD, F_INPUT, INPUT_FILL, AL_R, B_DATA, src)
        set_cell(ws, 6, c, HIST_IS["int_expense"][i], FMT_USD, F_INPUT, INPUT_FILL, AL_R, B_DATA, src)
        set_cell(ws, 7, c, f"={cl}5-{cl}6", FMT_USD, F_FORMB, SUBHDR_FILL, AL_R, B_SUB)
        set_cell(ws, 8, c, f"='Revenue Model'!{cl}17", FMT_USD, F_LINK)
        set_cell(ws, 9, c, f"='Revenue Model'!{cl}18", FMT_USD, F_LINK)
        set_cell(ws, 10, c, f"='Revenue Model'!{cl}19", FMT_USD, F_LINK)
        set_cell(ws, 11, c, f"=SUM({cl}8:{cl}10)", FMT_USD, F_FORMB, SUBHDR_FILL, AL_R, B_SUB)
        set_cell(ws, 13, c, f"={cl}7+{cl}11", FMT_USD, F_FORMB, TOTAL_FILL, AL_R, B_TOTAL)
        set_cell(ws, 14, c, HIST_IS["provision"][i], FMT_USD, F_INPUT, INPUT_FILL, AL_R, B_DATA, src)
        set_cell(ws, 15, c, f"={cl}13-{cl}14", FMT_USD, F_FORM, None, AL_R, B_SUB)
        set_cell(ws, 17, c, HIST_IS["nie_mktg"][i], FMT_USD, F_INPUT, INPUT_FILL, AL_R, B_DATA, src)
        set_cell(ws, 18, c, HIST_IS["nie_sal"][i], FMT_USD, F_INPUT, INPUT_FILL, AL_R, B_DATA, src)
        set_cell(ws, 19, c, HIST_IS["nie_amort"][i], FMT_USD, F_INPUT, INPUT_FILL, AL_R, B_DATA, src)
        set_cell(ws, 20, c, HIST_IS["nie_other_op"][i], FMT_USD, F_INPUT, INPUT_FILL, AL_R, B_DATA, src)
        set_cell(ws, 21, c, f"=SUM({cl}17:{cl}20)", FMT_USD, F_FORMB, SUBHDR_FILL, AL_R, B_SUB)
        set_cell(ws, 23, c, f"={cl}13-{cl}21", FMT_USD, F_FORMB, None, AL_R, B_SUB)
        set_cell(ws, 24, c, f"={cl}13-{cl}14-{cl}21", FMT_USD, F_FORMB, SUBHDR_FILL, AL_R, B_SUB)
        set_cell(ws, 25, c, HIST_IS["tax"][i], FMT_USD, F_INPUT, INPUT_FILL, AL_R, B_DATA, src)
        set_cell(ws, 26, c, f"={cl}24-{cl}25", FMT_USD, F_FORM)
        set_cell(ws, 27, c, HIST_IS["disc_ops"][i], FMT_USD, F_INPUT, INPUT_FILL, AL_R, B_DATA, src)
        set_cell(ws, 28, c, f"={cl}26+{cl}27", FMT_USD, F_FORMB, SUBHDR_FILL, AL_R, B_SUB)
        set_cell(ws, 29, c, -(HIST_IS["pref_div"][i] + HIST_IS["part_other"][i]), FMT_USD, F_INPUT, INPUT_FILL, AL_R, B_DATA, src)
        set_cell(ws, 30, c, f"={cl}28+{cl}29", FMT_USD, F_FORMB, TOTAL_FILL, AL_R, B_TOTAL)
        set_cell(ws, 31, c, HIST_IS["dil_shares"][i], FMT_SH, F_INPUT, INPUT_FILL, AL_R, B_DATA, src)
        set_cell(ws, 32, c, f"={cl}30/{cl}31", FMT_EPS, F_FORMB, TOTAL_FILL, AL_R, B_TOTAL)
        set_cell(ws, 33, c, HIST_IS["adj_ni_comm"][i], FMT_USD, F_INPUT, INPUT_FILL, AL_R, B_DATA, "Reconciled Non-GAAP Adj NI (10-K/Q3 Supp Table 15)")
        set_cell(ws, 34, c, f"={cl}33/{cl}31", FMT_EPS, F_FORMB, SUBHDR_FILL, AL_R, B_SUB)
        set_cell(ws, 35, c, f"='Revenue Model'!{cl}13", FMT_PCT2, F_LINK)
        set_cell(ws, 36, c, f"={cl}21/{cl}13", FMT_PCT, F_FORM)
        set_cell(ws, 37, c, f"=({cl}21-{cl}17)/{cl}13", FMT_PCT, F_FORM)
        prev_l = cl if i == 0 else get_column_letter(c - 1)
        set_cell(ws, 38, c, f"={cl}30/(('Balance Sheet'!{prev_l}32+'Balance Sheet'!{cl}32)/2)", FMT_PCT, F_FORM)
        set_cell(ws, 39, c, f"={cl}30/(('Balance Sheet'!{prev_l}34+'Balance Sheet'!{cl}34)/2)", FMT_PCT, F_FORMB, TOTAL_FILL)
        set_cell(ws, 40, c, HIST_IS["sbc_memo"][i], FMT_USD, F_INPUT, INPUT_FILL, AL_R, B_DATA, src)
        set_cell(ws, 41, c, HIST_IS["integ_memo"][i], FMT_USD, F_INPUT, INPUT_FILL, AL_R, B_DATA, src)
        set_cell(ws, 42, c, HIST_IS["dps"][i], FMT_EPS, F_INPUT, INPUT_FILL, AL_R, B_DATA, src)

    # Projections FY26E..FY31E (Cols H=8 .. M=13)
    amort_sched = [1990.0, 1750.0, 1450.0, 1180.0, 920.0, 700.0]  # Discover & Brex intangible amortization roll-off [ASSUMPTION]
    integ_sched = [1480.0, 650.0, 150.0, 0.0, 0.0, 0.0]          # Discover & Brex integration expense roll-off [ASSUMPTION]
    for j in range(6):
        c = 8 + j
        cl = get_column_letter(c)
        prev_l = "F" if j == 0 else get_column_letter(c - 1)
        sc_col = get_column_letter(2 + j)
        # Interest Income & Expense derived consistently with NII from Revenue Model
        set_cell(ws, 7, c, f"='Revenue Model'!{cl}14", FMT_USD, F_LINKB, SUBHDR_FILL, AL_R, B_SUB)
        # Funding rate ~3.05% stabilizing at ~2.85% on Interest-Bearing Liabilities (~83% of Avg IEA)
        fund_r = [0.0308, 0.0298, 0.0290, 0.0285, 0.0285, 0.0285][j]
        set_cell(ws, 6, c, f"='Revenue Model'!{cl}12*0.825*{fund_r:.4f}", FMT_USD, F_FORM)
        set_cell(ws, 5, c, f"={cl}7+{cl}6", FMT_USD, F_FORM)
        set_cell(ws, 8, c, f"='Revenue Model'!{cl}17", FMT_USD, F_LINK)
        set_cell(ws, 9, c, f"='Revenue Model'!{cl}18", FMT_USD, F_LINK)
        set_cell(ws, 10, c, f"='Revenue Model'!{cl}19", FMT_USD, F_LINK)
        set_cell(ws, 11, c, f"=SUM({cl}8:{cl}10)", FMT_USD, F_FORMB, SUBHDR_FILL, AL_R, B_SUB)
        set_cell(ws, 13, c, f"={cl}7+{cl}11", FMT_USD, F_FORMB, TOTAL_FILL, AL_R, B_TOTAL)
        set_cell(ws, 14, c, f"='Revenue Model'!{cl}11*Scenarios!{sc_col}$57", FMT_USD, F_FORM)
        set_cell(ws, 15, c, f"={cl}13-{cl}14", FMT_USD, F_FORM, None, AL_R, B_SUB)
        set_cell(ws, 17, c, f"={cl}13*Scenarios!{sc_col}$59", FMT_USD, F_FORM)
        # Total OpEx ex-Mktg = Net Rev * Scenarios!opex_ex_mkt_r
        set_cell(ws, 19, c, amort_sched[j], FMT_USD, F_INPUT, INPUT_FILL, AL_R, B_DATA, "Scheduled Discover & Brex intangible amortization [ASSUMPTION]")
        set_cell(ws, 41, c, integ_sched[j], FMT_USD, F_INPUT, INPUT_FILL, AL_R, B_DATA, "Discover & Brex integration cost wind-down [ASSUMPTION]")
        set_cell(ws, 18, c, f"=({cl}13*Scenarios!{sc_col}$58-{cl}19-{cl}41)*0.56", FMT_USD, F_FORM)
        set_cell(ws, 20, c, f"=({cl}13*Scenarios!{sc_col}$58-{cl}19-{cl}41)*0.44+{cl}41", FMT_USD, F_FORM)
        set_cell(ws, 21, c, f"=SUM({cl}17:{cl}20)", FMT_USD, F_FORMB, SUBHDR_FILL, AL_R, B_SUB)
        set_cell(ws, 23, c, f"={cl}13-{cl}21", FMT_USD, F_FORMB, None, AL_R, B_SUB)
        set_cell(ws, 24, c, f"={cl}13-{cl}14-{cl}21", FMT_USD, F_FORMB, SUBHDR_FILL, AL_R, B_SUB)
        set_cell(ws, 25, c, f"=MAX(0,{cl}24*Scenarios!{sc_col}$60)", FMT_USD, F_FORM)
        set_cell(ws, 26, c, f"={cl}24-{cl}25", FMT_USD, F_FORM)
        set_cell(ws, 27, c, -7.0 if j == 0 else 0.0, FMT_USD, F_INPUT, INPUT_FILL, AL_R, B_DATA, "9M 2026 reported disc. ops (-$7M); $0 thereafter")
        set_cell(ws, 28, c, f"={cl}26+{cl}27", FMT_USD, F_FORMB, SUBHDR_FILL, AL_R, B_SUB)
        # Preferred dividends (~$215M after Series M $1B redemption) + participating securities (~$100M)
        pref_tot = -385.0 if j == 0 else -315.0
        set_cell(ws, 29, c, pref_tot, FMT_USD, F_INPUT, INPUT_FILL, AL_R, B_DATA, "Preferred div (~$215M post-Series M redemption) + participating (~$100M) [ASSUMPTION]")
        set_cell(ws, 30, c, f"={cl}28+{cl}29", FMT_USD, F_FORMB, TOTAL_FILL, AL_R, B_TOTAL)
        set_cell(ws, 31, c, f"='RegCapital'!{cl}21", FMT_SH, F_LINK)
        set_cell(ws, 32, c, f"={cl}30/{cl}31", FMT_EPS, F_FORMB, TOTAL_FILL, AL_R, B_TOTAL)
        # Adjusted NI = GAAP NI + after-tax (Amortization + Integration)
        set_cell(ws, 33, c, f"={cl}30+({cl}19+{cl}41)*(1-Scenarios!{sc_col}$60)", FMT_USD, F_FORM)
        set_cell(ws, 34, c, f"={cl}33/{cl}31", FMT_EPS, F_FORMB, SUBHDR_FILL, AL_R, B_SUB)
        set_cell(ws, 35, c, f"='Revenue Model'!{cl}13", FMT_PCT2, F_LINK)
        set_cell(ws, 36, c, f"={cl}21/{cl}13", FMT_PCT, F_FORM)
        set_cell(ws, 37, c, f"=({cl}21-{cl}17)/{cl}13", FMT_PCT, F_FORM)
        set_cell(ws, 38, c, f"={cl}30/(('Balance Sheet'!{prev_l}32+'Balance Sheet'!{cl}32)/2)", FMT_PCT, F_FORM)
        set_cell(ws, 39, c, f"={cl}30/(('Balance Sheet'!{prev_l}34+'Balance Sheet'!{cl}34)/2)", FMT_PCT, F_FORMB, TOTAL_FILL)
        set_cell(ws, 40, c, f"={cl}18*0.048", FMT_USD, F_FORM, None, AL_R, B_DATA, "SBC ~4.8% of Salaries (expensed in GAAP NIE) [ASSUMPTION]")
        set_cell(ws, 42, c, 3.20 if j == 0 else f"={prev_l}42*(1+Scenarios!$F$9)", FMT_EPS, F_INPUT if j == 0 else F_FORM, INPUT_FILL if j == 0 else None)

    set_col_widths(ws, {1: 52, **{k: 13 for k in range(2, 14)}})
    return ws


def build_balance_sheet_tab(wb):
    ws = wb.create_sheet("Balance Sheet")
    style_banner(ws, 1, "CAPITAL ONE FINANCIAL CORPORATION (NYSE: COF) — CONSOLIDATED BANK BALANCE SHEET ($M)", 13, True)
    ws.cell(2, 1, "Period-End Balances (LTM 3Q26 = Sept 30, 2026) | Balance Check = 0.00 across Bear/Base/Bull").font = F_NOTE
    style_subhdr(ws, 4, ["Balance Sheet ($ Millions, except per-share / shares)"] + ALL_COLS)

    bs_rows = [
        (5,  "Cash, Cash Equivalents & Restricted Cash", F_FORM, None, B_DATA),
        (6,  "  Memo: Restricted Cash (Included in Line 5)", F_FORM, None, B_DATA),
        (7,  "Investment Securities (AFS + HTM)", F_FORM, None, B_DATA),
        (8,  "Loans Held for Investment (Gross)", F_FORM, None, B_DATA),
        (9,  "Less: Allowance for Credit Losses (ACL)", F_FORM, None, B_DATA),
        (10, "Net Loans Held for Investment", F_FORMB, SUBHDR_FILL, B_SUB),
        (11, "Loans Held for Sale", F_FORM, None, B_DATA),
        (12, "Premises and Equipment, Net", F_FORM, None, B_DATA),
        (13, "Goodwill", F_FORM, None, B_DATA),
        (14, "Other Intangible Assets, Net", F_FORM, None, B_DATA),
        (15, "Interest Receivable & Other Assets", F_FORM, None, B_DATA),
        (16, "Total Assets", F_FORMB, TOTAL_FILL, B_TOTAL),
        (18, "Total Deposits", F_FORM, None, B_DATA),
        (19, "Securitized Debt Obligations", F_FORM, None, B_DATA),
        (20, "Senior, Subordinated Notes & Other Borrowings", F_FORM, None, B_DATA),
        (21, "Interest Payable & Other Liabilities", F_FORM, None, B_DATA),
        (22, "Total Liabilities", F_FORMB, SUBHDR_FILL, B_SUB),
        (24, "Preferred Stock (Carrying Value, Non-Cumulative Perpetual)", F_FORM, None, B_DATA),
        (25, "Common Stock & Additional Paid-In Capital (ex-Preferred)", F_FORM, None, B_DATA),
        (26, "Retained Earnings", F_FORM, None, B_DATA),
        (27, "Accumulated Other Comprehensive Income / (Loss) (AOCI)", F_FORM, None, B_DATA),
        (28, "Treasury Stock, at Cost", F_FORM, None, B_DATA),
        (29, "Total Stockholders' Equity", F_FORMB, SUBHDR_FILL, B_SUB),
        (30, "Total Liabilities & Stockholders' Equity", F_FORMB, TOTAL_FILL, B_TOTAL),
        (31, "Balance Sheet Check (Assets - L&E, Must = 0.00)", F_FORMB, TOTAL_FILL, B_TOTAL),
        (32, "Common Stockholders' Equity (Total Equity - Preferred)", F_FORM, None, B_DATA),
        (33, "DTL Offset on Goodwill & Intangibles (Per COF Supplement Table 15)", F_FORM, None, B_DATA),
        (34, "Tangible Common Equity (TCE, Reported Basis incl. DTL Offset)", F_FORMB, SUBHDR_FILL, B_SUB),
        (35, "Tangible Book Value Per Common Share (TBVPS, $/sh)", F_FORMB, TOTAL_FILL, B_TOTAL),
        (36, "Book Value Per Common Share (BVPS, $/sh)", F_FORM, None, B_DATA),
        (37, "Period-End Common Shares Outstanding (M)", F_FORM, None, B_DATA),
        (38, "Memo: Allowance Coverage Ratio (ACL / Gross Loans %)", F_FORM, None, B_DATA),
        (39, "Memo: Loans-to-Deposits Ratio (%)", F_FORM, None, B_DATA),
    ]
    for r, lbl, fnt, fl, brd in bs_rows:
        set_cell(ws, r, 1, lbl, None, fnt, None, AL_L)

    # Historicals (Cols B=2 .. G=7)
    for i in range(6):
        c = 2 + i
        cl = get_column_letter(c)
        src = f"SEC Filing ({HIST_COLS[i]})"
        set_cell(ws, 5, c, HIST_BS["cash_equiv"][i] + HIST_BS["restr_cash"][i], FMT_USD, F_INPUT, INPUT_FILL, AL_R, B_DATA, src + " (Cash + Restricted Cash per XBRL/CF)")
        set_cell(ws, 6, c, HIST_BS["restr_cash"][i], FMT_USD, F_INPUT, INPUT_FILL, AL_R, B_DATA, src + " (Memo: Restricted Cash included above)")
        set_cell(ws, 7, c, HIST_BS["inv_sec"][i], FMT_USD, F_INPUT, INPUT_FILL, AL_R, B_DATA, src)
        set_cell(ws, 8, c, f"='Revenue Model'!{cl}9", FMT_USD, F_LINK)
        set_cell(ws, 9, c, -HIST_BS["acl"][i], FMT_USD, F_INPUT, INPUT_FILL, AL_R, B_DATA, src)
        set_cell(ws, 10, c, f"={cl}8+{cl}9", FMT_USD, F_FORMB, SUBHDR_FILL, AL_R, B_SUB)
        set_cell(ws, 11, c, HIST_BS["loans_hfs"][i], FMT_USD, F_INPUT, INPUT_FILL, AL_R, B_DATA, src)
        set_cell(ws, 12, c, HIST_BS["ppe"][i], FMT_USD, F_INPUT, INPUT_FILL, AL_R, B_DATA, src)
        set_cell(ws, 13, c, HIST_BS["goodwill"][i], FMT_USD, F_INPUT, INPUT_FILL, AL_R, B_DATA, src)
        set_cell(ws, 14, c, HIST_BS["intangibles"][i], FMT_USD, F_INPUT, INPUT_FILL, AL_R, B_DATA, src)
        set_cell(ws, 15, c, HIST_BS["other_assets"][i], FMT_USD, F_INPUT, INPUT_FILL, AL_R, B_DATA, src)
        set_cell(ws, 16, c, f"={cl}5+{cl}7+{cl}10+SUM({cl}11:{cl}15)", FMT_USD, F_FORMB, TOTAL_FILL, AL_R, B_TOTAL)

        set_cell(ws, 18, c, HIST_BS["deposits"][i], FMT_USD, F_INPUT, INPUT_FILL, AL_R, B_DATA, src)
        set_cell(ws, 19, c, HIST_BS["sec_debt"][i], FMT_USD, F_INPUT, INPUT_FILL, AL_R, B_DATA, src)
        set_cell(ws, 20, c, HIST_BS["other_debt"][i], FMT_USD, F_INPUT, INPUT_FILL, AL_R, B_DATA, src)
        set_cell(ws, 21, c, HIST_BS["other_liab"][i], FMT_USD, F_INPUT, INPUT_FILL, AL_R, B_DATA, src)
        set_cell(ws, 22, c, f"=SUM({cl}18:{cl}21)", FMT_USD, F_FORMB, SUBHDR_FILL, AL_R, B_SUB)

        set_cell(ws, 24, c, HIST_BS["pref_stock"][i], FMT_USD, F_INPUT, INPUT_FILL, AL_R, B_DATA, src)
        set_cell(ws, 25, c, HIST_BS["comm_apic"][i], FMT_USD, F_INPUT, INPUT_FILL, AL_R, B_DATA, src)
        set_cell(ws, 26, c, HIST_BS["ret_earn"][i], FMT_USD, F_INPUT, INPUT_FILL, AL_R, B_DATA, src)
        set_cell(ws, 27, c, HIST_BS["aoci"][i], FMT_USD, F_INPUT, INPUT_FILL, AL_R, B_DATA, src)
        set_cell(ws, 28, c, HIST_BS["treasury"][i], FMT_USD, F_INPUT, INPUT_FILL, AL_R, B_DATA, src)
        set_cell(ws, 29, c, f"=SUM({cl}24:{cl}28)", FMT_USD, F_FORMB, SUBHDR_FILL, AL_R, B_SUB)
        set_cell(ws, 30, c, f"={cl}22+{cl}29", FMT_USD, F_FORMB, TOTAL_FILL, AL_R, B_TOTAL)
        set_cell(ws, 31, c, f"={cl}16-{cl}30", FMT_USD1, F_FORMB, TOTAL_FILL, AL_R, B_TOTAL)

        set_cell(ws, 32, c, f"={cl}29-{cl}24", FMT_USD, F_FORM)
        set_cell(ws, 33, c, HIST_BS["dtl_intang"][i], FMT_USD, F_INPUT, INPUT_FILL, AL_R, B_DATA, "DTL offset per COF Supplement Table 15")
        set_cell(ws, 34, c, f"={cl}32-{cl}13-{cl}14+{cl}33", FMT_USD, F_FORMB, SUBHDR_FILL, AL_R, B_SUB)
        set_cell(ws, 37, c, HIST_BS["eop_shares"][i], FMT_SH, F_INPUT, INPUT_FILL, AL_R, B_DATA, src)
        set_cell(ws, 35, c, f"={cl}34/{cl}37", FMT_EPS, F_FORMB, TOTAL_FILL, AL_R, B_TOTAL)
        set_cell(ws, 36, c, f"={cl}32/{cl}37", FMT_EPS, F_FORM)
        set_cell(ws, 38, c, f"=-{cl}9/{cl}8", FMT_PCT2, F_FORM)
        set_cell(ws, 39, c, f"={cl}8/{cl}18", FMT_PCT, F_FORM)

    # Projections FY26E..FY31E (Cols H=8 .. M=13) — Cash ties to CF Ending Cash (Row 24) and BS balances exactly to 0.00!
    for j in range(6):
        c = 8 + j
        cl = get_column_letter(c)
        prev_l = "F" if j == 0 else get_column_letter(c - 1)  # FY26E rolls forward from FY25A (col F)
        set_cell(ws, 6, c, 450.0, FMT_USD, F_INPUT, INPUT_FILL, AL_R, B_DATA, "Memo: Securitization restricted cash included in Line 5 [ASSUMPTION]")
        # Cash & Restricted Cash = Ending Total Cash (CF line 24) — exact CF tie-out!
        set_cell(ws, 5, c, f"='Cash Flow Statement'!{cl}24", FMT_USD, F_LINK)
        # Securities grow modestly (~2.5% YoY) from Q3 2026 base
        set_cell(ws, 7, c, 90500.0 if j == 0 else f"={prev_l}7*1.025", FMT_USD, F_INPUT if j == 0 else F_FORM, INPUT_FILL if j == 0 else None)
        set_cell(ws, 8, c, f"='Revenue Model'!{cl}9", FMT_USD, F_LINK)
        # Allowance coverage ~4.90% (Q3 26 = 4.92%) in Base, 5.25% Bear, 4.70% Bull
        set_cell(ws, 9, c, f"=-{cl}8*CHOOSE(INT(Scenarios!$B$4),0.0525,0.0490,0.0470)", FMT_USD, F_FORM)
        set_cell(ws, 10, c, f"={cl}8+{cl}9", FMT_USD, F_FORMB, SUBHDR_FILL, AL_R, B_SUB)
        set_cell(ws, 11, c, 650.0, FMT_USD, F_INPUT, INPUT_FILL)
        # PP&E rolls forward: Prior + CapEx (CF Row 13) - Deprec (CF Row 6)
        set_cell(ws, 12, c, f"={prev_l}12-'Cash Flow Statement'!{cl}13-'Cash Flow Statement'!{cl}6", FMT_USD, F_FORM)
        # Goodwill: FY26E reflects Brex +$3,371M (exact Q3 2026 $31,880M), flat thereafter
        set_cell(ws, 13, c, 31880.0 if j == 0 else f"={prev_l}13", FMT_USD, F_INPUT if j == 0 else F_FORM, INPUT_FILL if j == 0 else None)
        # Intangibles: FY26E = FY25 ($16,578M) + Brex Intangibles ($980M) - FY26E Amort; thereafter Prior - Amort
        set_cell(ws, 14, c, f"={prev_l}14+980-'Income Statement'!{cl}19" if j == 0 else f"=MAX(0,{prev_l}14-'Income Statement'!{cl}19)", FMT_USD, F_FORM)
        set_cell(ws, 15, c, 39800.0 if j == 0 else f"={prev_l}15*1.02", FMT_USD, F_INPUT if j == 0 else F_FORM, INPUT_FILL if j == 0 else None)
        set_cell(ws, 16, c, f"={cl}5+{cl}7+{cl}10+SUM({cl}11:{cl}15)", FMT_USD, F_FORMB, TOTAL_FILL, AL_R, B_TOTAL)

        # Liabilities: Deposits grow at ~1.035x Loans, Debt modest
        set_cell(ws, 18, c, f"={cl}8*1.035", FMT_USD, F_FORM)
        set_cell(ws, 19, c, 11500.0 if j == 0 else f"={prev_l}19*1.01", FMT_USD, F_INPUT if j == 0 else F_FORM, INPUT_FILL if j == 0 else None)
        set_cell(ws, 20, c, 39000.0 if j == 0 else f"={prev_l}20*1.015", FMT_USD, F_INPUT if j == 0 else F_FORM, INPUT_FILL if j == 0 else None)
        set_cell(ws, 21, c, 32800.0 if j == 0 else f"={prev_l}21*1.02", FMT_USD, F_INPUT if j == 0 else F_FORM, INPUT_FILL if j == 0 else None)
        set_cell(ws, 22, c, f"=SUM({cl}18:{cl}21)", FMT_USD, F_FORMB, SUBHDR_FILL, AL_R, B_SUB)

        # Equity Roll-Forward (100% Accounting Tied!)
        # Preferred: FY26E reflects Sept 2026 Series M $1B redemption ($4,419M exact), flat thereafter
        set_cell(ws, 24, c, 4419.0 if j == 0 else f"={prev_l}24", FMT_USD, F_INPUT if j == 0 else F_FORM, INPUT_FILL if j == 0 else None)
        # Common APIC: Prior + SBC + Brex Equity Issuance ($1,891M in FY26E) + Employee Stock Plans ($350M/yr)
        brex_eq = "+1891" if j == 0 else ""
        set_cell(ws, 25, c, f"={prev_l}25+'Income Statement'!{cl}40+350{brex_eq}", FMT_USD, F_FORM)
        # Retained Earnings: Prior + Net Income + Pref/Part + Common Div Paid (CF Row 19)
        set_cell(ws, 26, c, f"={prev_l}26+'Income Statement'!{cl}28+'Income Statement'!{cl}29+'Cash Flow Statement'!{cl}19", FMT_USD, F_FORM)
        # AOCI: Q3 2026 -$10,008M gradually pulls to par (+$1,000M/yr accretion as AFS bonds mature)
        set_cell(ws, 27, c, -9600.0 if j == 0 else f"=MIN(0,{prev_l}27+1000)", FMT_USD, F_INPUT if j == 0 else F_FORM, INPUT_FILL if j == 0 else None)
        # Treasury Stock: Prior + Share Repurchases (CF Row 21, negative!)
        set_cell(ws, 28, c, f"={prev_l}28+'Cash Flow Statement'!{cl}21", FMT_USD, F_FORM)
        set_cell(ws, 29, c, f"=SUM({cl}24:{cl}28)", FMT_USD, F_FORMB, SUBHDR_FILL, AL_R, B_SUB)
        set_cell(ws, 30, c, f"={cl}22+{cl}29", FMT_USD, F_FORMB, TOTAL_FILL, AL_R, B_TOTAL)
        set_cell(ws, 31, c, f"={cl}16-{cl}30", FMT_USD1, F_FORMB, TOTAL_FILL, AL_R, B_TOTAL)

        set_cell(ws, 32, c, f"={cl}29-{cl}24", FMT_USD, F_FORM)
        # DTL on Intangibles amortizes down proportionally with Intangibles (~24.5% tax rate)
        set_cell(ws, 33, c, f"={cl}14*0.245+300", FMT_USD, F_FORM)
        set_cell(ws, 34, c, f"={cl}32-{cl}13-{cl}14+{cl}33", FMT_USD, F_FORMB, SUBHDR_FILL, AL_R, B_SUB)
        set_cell(ws, 37, c, f"='RegCapital'!{cl}20", FMT_SH, F_LINK)
        set_cell(ws, 35, c, f"={cl}34/{cl}37", FMT_EPS, F_FORMB, TOTAL_FILL, AL_R, B_TOTAL)
        set_cell(ws, 36, c, f"={cl}32/{cl}37", FMT_EPS, F_FORM)
        set_cell(ws, 38, c, f"=-{cl}9/{cl}8", FMT_PCT2, F_FORM)
        set_cell(ws, 39, c, f"={cl}8/{cl}18", FMT_PCT, F_FORM)

    set_col_widths(ws, {1: 52, **{k: 13 for k in range(2, 14)}})
    return ws


def build_cash_flow_tab(wb):
    ws = wb.create_sheet("Cash Flow Statement")
    style_banner(ws, 1, "CAPITAL ONE FINANCIAL CORPORATION (NYSE: COF) — CONSOLIDATED CASH FLOW STATEMENT ($M)", 13, True)
    ws.cell(2, 1, "Exact Tie-Out to Balance Sheet Cash & Restricted Cash | Capital Return Driven by RegCapital CET1 Floor").font = F_NOTE
    style_subhdr(ws, 4, ["Cash Flow Statement ($ Millions)"] + ALL_COLS)

    cf_rows = [
        (5,  "Net Income", F_FORM),
        (6,  "Depreciation of Premises & Equipment (Non-Cash)", F_FORM),
        (7,  "Amortization of Intangibles (Non-Cash)", F_FORM),
        (8,  "Provision for Credit Losses & Reserve Adjustments", F_FORM),
        (9,  "Stock-Based Compensation", F_FORM),
        (10, "Working Capital & Other Operating Adjustments", F_FORM),
        (11, "Net Cash Provided by Operating Activities (CFO)", F_FORMB),
        (12, "Net Originations & Changes in Loans HFI / HFS", F_FORM),
        (13, "Purchases of Premises & Equipment (CapEx)", F_FORM),
        (14, "Net Investment Securities & Acquisitions (Brex Cash -$2.6B in FY26E)", F_FORM),
        (15, "Net Cash Used in Investing Activities (CFI)", F_FORMB),
        (16, "Net Change in Customer Deposits", F_FORM),
        (17, "Net Issuance / (Maturities) of Securitized & Other Debt", F_FORM),
        (18, "Preferred Stock Dividends & Redemptions", F_FORM),
        (19, "Common Stock Dividends Paid", F_FORM),
        (20, "Common Stock Plan Issuances & Other Financing", F_FORM),
        (21, "Common Stock Repurchases (Treasury Stock)", F_FORM),
        (22, "Net Cash Provided by / (Used in) Financing Activities (CFF)", F_FORMB),
        (23, "Beginning Cash, Cash Equivalents & Restricted Cash", F_FORM),
        (24, "Ending Cash, Cash Equivalents & Restricted Cash", F_FORMB),
        (25, "Cash Tie-Out Check vs. Balance Sheet (Must = 0.00)", F_FORMB),
    ]
    for r, lbl, fnt in cf_rows:
        set_cell(ws, r, 1, lbl, None, fnt, None, AL_L)

    for i in range(6):
        c = 2 + i
        cl = get_column_letter(c)
        src = f"SEC Filing ({HIST_COLS[i]})"
        ni_val = (HIST_IS["nii"][i] + HIST_IS["nonii_inter"][i] + HIST_IS["nonii_svc"][i] + HIST_IS["nonii_other"][i]
                  - HIST_IS["provision"][i] - HIST_IS["nie_mktg"][i] - HIST_IS["nie_sal"][i]
                  - HIST_IS["nie_amort"][i] - HIST_IS["nie_other_op"][i] - HIST_IS["tax"][i] + HIST_IS["disc_ops"][i])
        set_cell(ws, 5, c, f"='Income Statement'!{cl}28", FMT_USD, F_LINK)
        set_cell(ws, 6, c, HIST_CF["da"][i] - HIST_IS["nie_amort"][i], FMT_USD, F_INPUT, INPUT_FILL, AL_R, B_DATA, src)
        set_cell(ws, 7, c, f"='Income Statement'!{cl}19", FMT_USD, F_LINK)
        set_cell(ws, 8, c, f"='Income Statement'!{cl}14", FMT_USD, F_LINK)
        set_cell(ws, 9, c, f"='Income Statement'!{cl}40", FMT_USD, F_LINK)
        set_cell(ws, 10, c, HIST_CF["cfo"][i] - (ni_val + HIST_CF["da"][i] + HIST_IS["provision"][i] + HIST_IS["sbc_memo"][i]),
                 FMT_USD, F_INPUT, INPUT_FILL, AL_R, B_DATA, "Working capital & other CFO adjustments (reconciles exact CFO)")
        set_cell(ws, 11, c, f"=SUM({cl}5:{cl}10)", FMT_USD, F_FORMB, SUBHDR_FILL, AL_R, B_SUB)
        set_cell(ws, 13, c, HIST_CF["capex"][i], FMT_USD, F_INPUT, INPUT_FILL, AL_R, B_DATA, src)
        set_cell(ws, 12, c, HIST_CF["cfi"][i] - HIST_CF["capex"][i], FMT_USD, F_INPUT, INPUT_FILL, AL_R, B_DATA, "Net loans & investing cash flows")
        set_cell(ws, 14, c, 0.0, FMT_USD, F_INPUT, INPUT_FILL)
        set_cell(ws, 15, c, f"=SUM({cl}12:{cl}14)", FMT_USD, F_FORMB, SUBHDR_FILL, AL_R, B_SUB)
        set_cell(ws, 18, c, HIST_CF["pref_div_pd"][i], FMT_USD, F_INPUT, INPUT_FILL, AL_R, B_DATA, src)
        set_cell(ws, 19, c, HIST_CF["comm_div_pd"][i], FMT_USD, F_INPUT, INPUT_FILL, AL_R, B_DATA, src)
        set_cell(ws, 21, c, HIST_CF["buybacks"][i], FMT_USD, F_INPUT, INPUT_FILL, AL_R, B_DATA, src)
        set_cell(ws, 16, c, HIST_CF["cff"][i] - HIST_CF["pref_div_pd"][i] - HIST_CF["comm_div_pd"][i] - HIST_CF["buybacks"][i], FMT_USD, F_INPUT, INPUT_FILL, AL_R, B_DATA, "Net deposits & debt financing")
        set_cell(ws, 17, c, 0.0, FMT_USD, F_INPUT, INPUT_FILL)
        set_cell(ws, 20, c, 0.0, FMT_USD, F_INPUT, INPUT_FILL)
        set_cell(ws, 22, c, f"=SUM({cl}16:{cl}21)", FMT_USD, F_FORMB, SUBHDR_FILL, AL_R, B_SUB)
        set_cell(ws, 24, c, f"='Balance Sheet'!{cl}5", FMT_USD, F_LINKB, TOTAL_FILL, AL_R, B_TOTAL)
        set_cell(ws, 23, c, f"={cl}24-({cl}11+{cl}15+{cl}22)", FMT_USD, F_FORM)
        set_cell(ws, 25, c, f"={cl}24-'Balance Sheet'!{cl}5", FMT_USD1, F_FORMB, TOTAL_FILL, AL_R, B_TOTAL)

    # Projections FY26E..FY31E — exact accounting identity so BS Check = 0.00 across Bear/Base/Bull!
    for j in range(6):
        c = 8 + j
        cl = get_column_letter(c)
        prev_l = "F" if j == 0 else get_column_letter(c - 1)
        set_cell(ws, 5, c, f"='Income Statement'!{cl}28", FMT_USD, F_LINK)
        set_cell(ws, 6, c, 1520.0 * (1.03 ** j), FMT_USD, F_INPUT, INPUT_FILL, AL_R, B_DATA, "PP&E Depreciation [ASSUMPTION]")
        set_cell(ws, 7, c, f"='Income Statement'!{cl}19", FMT_USD, F_LINK)
        set_cell(ws, 8, c, f"=-('Balance Sheet'!{cl}9-'Balance Sheet'!{prev_l}9)", FMT_USD, F_FORM)
        set_cell(ws, 9, c, f"='Income Statement'!{cl}40", FMT_USD, F_LINK)
        set_cell(ws, 10, c, f"=('Balance Sheet'!{cl}21-'Balance Sheet'!{prev_l}21)-('Balance Sheet'!{cl}15-'Balance Sheet'!{prev_l}15)+('Balance Sheet'!{cl}27-'Balance Sheet'!{prev_l}27)", FMT_USD, F_FORM)
        set_cell(ws, 11, c, f"=SUM({cl}5:{cl}10)", FMT_USD, F_FORMB, SUBHDR_FILL, AL_R, B_SUB)

        set_cell(ws, 12, c, f"=-('Balance Sheet'!{cl}8-'Balance Sheet'!{prev_l}8)-('Balance Sheet'!{cl}11-'Balance Sheet'!{prev_l}11)", FMT_USD, F_FORM)
        set_cell(ws, 13, c, -1750.0 * (1.03 ** j), FMT_USD, F_INPUT, INPUT_FILL, AL_R, B_DATA, "Tech & premises CapEx [ASSUMPTION]")
        brex_intang = "-980" if j == 0 else ""
        set_cell(ws, 14, c, f"=-('Balance Sheet'!{cl}7-'Balance Sheet'!{prev_l}7)-('Balance Sheet'!{cl}13-'Balance Sheet'!{prev_l}13){brex_intang}", FMT_USD, F_FORM)
        set_cell(ws, 15, c, f"=SUM({cl}12:{cl}14)", FMT_USD, F_FORMB, SUBHDR_FILL, AL_R, B_SUB)

        set_cell(ws, 16, c, f"='Balance Sheet'!{cl}18-'Balance Sheet'!{prev_l}18", FMT_USD, F_FORM)
        set_cell(ws, 17, c, f"=('Balance Sheet'!{cl}19-'Balance Sheet'!{prev_l}19)+('Balance Sheet'!{cl}20-'Balance Sheet'!{prev_l}20)", FMT_USD, F_FORM)
        set_cell(ws, 18, c, f"='Income Statement'!{cl}29+('Balance Sheet'!{cl}24-'Balance Sheet'!{prev_l}24)", FMT_USD, F_FORM)
        set_cell(ws, 19, c, f"=-'RegCapital'!{cl}17", FMT_USD, F_LINK)
        brex_eq = "+1891" if j == 0 else ""
        set_cell(ws, 20, c, f"=350{brex_eq}", FMT_USD, F_FORM)
        set_cell(ws, 21, c, f"=-'RegCapital'!{cl}18", FMT_USD, F_LINK)
        set_cell(ws, 22, c, f"=SUM({cl}16:{cl}21)", FMT_USD, F_FORMB, SUBHDR_FILL, AL_R, B_SUB)

        set_cell(ws, 23, c, f"={prev_l}24", FMT_USD, F_FORM)
        set_cell(ws, 24, c, f"={cl}23+{cl}11+{cl}15+{cl}22", FMT_USD, F_FORMB, TOTAL_FILL, AL_R, B_TOTAL)
        set_cell(ws, 25, c, f"={cl}24-'Balance Sheet'!{cl}5", FMT_USD1, F_FORMB, TOTAL_FILL, AL_R, B_TOTAL)

    set_col_widths(ws, {1: 52, **{k: 13 for k in range(2, 14)}})
    return ws


def build_regcapital_tab(wb):
    ws = wb.create_sheet("RegCapital")
    style_banner(ws, 1, "CAPITAL ONE FINANCIAL CORPORATION (NYSE: COF) — BASEL III REGULATORY CAPITAL & EXCESS-CAPITAL DISTRIBUTION ($M)", 13, True)
    ws.cell(2, 1, "Category III Standardized Approach | Fed Minimum + SCB = 9.0% (Locked through Jan 1, 2028 per Q3 2026 10-Q)").font = F_NOTE
    style_subhdr(ws, 4, ["Regulatory Capital & Capital Return Schedule ($M, except %/shares)"] + ALL_COLS)

    rc_rows = [
        (5,  "Common Stockholders' Equity (GAAP)", F_FORM),
        (6,  "Less: AOCI Opt-Out Adjustment (Category III Exclusion)", F_FORM),
        (7,  "Less: Goodwill & Intangibles Deductions (Net of DTL)", F_FORM),
        (8,  "Basel III Standardized CET1 Capital (Pre-Excess Distribution)", F_FORMB),
        (9,  "Risk-Weighted Assets (RWA, Basel III Standardized)", F_FORM),
        (10, "  RWA Density (RWA / Total Assets %)", F_FORM),
        (11, "Ending Basel III CET1 Capital ($M)", F_FORMB),
        (12, "Ending Standardized CET1 Ratio (%)", F_FORMB),
        (13, "Regulatory Minimum CET1 (4.5% Min + 4.5% SCB)", F_FORM),
        (14, "Target Management CET1 Ratio Floor (Active Case)", F_FORM),
        (15, "Required CET1 Capital at Target Floor ($M)", F_FORM),
        (16, "Excess / (Deficit) CET1 Capital Above Target Floor ($M)", F_FORMB),
        (17, "Common Cash Dividends ($M)", F_FORM),
        (18, "Excess-Capital Common Share Repurchases ($M)", F_FORM),
        (19, "Total Distributable Equity Cash Flow (Dividends + Buybacks, $M)", F_FORMB),
        (20, "Period-End Common Shares Outstanding (M)", F_FORM),
        (21, "Weighted-Average Diluted Common Shares (M)", F_FORM),
        (22, "Modeled Avg Repurchase Price ($/sh) [ASSUMPTION]", F_FORM),
        (23, "Total Payout Ratio (% of GAAP Net Income to Common)", F_FORM),
    ]
    for r, lbl, fnt in rc_rows:
        set_cell(ws, r, 1, lbl, None, fnt, None, AL_L)

    for i in range(6):
        c = 2 + i
        cl = get_column_letter(c)
        src = f"SEC Filing ({HIST_COLS[i]})"
        set_cell(ws, 5, c, f"='Balance Sheet'!{cl}32", FMT_USD, F_LINK)
        set_cell(ws, 6, c, f"=-'Balance Sheet'!{cl}27", FMT_USD, F_LINK)
        set_cell(ws, 7, c, f"={cl}11-{cl}5-{cl}6", FMT_USD, F_FORM)
        set_cell(ws, 8, c, HIST_BS["cet1_cap"][i], FMT_USD, F_INPUT, INPUT_FILL, AL_R, B_DATA, src)
        set_cell(ws, 9, c, HIST_BS["rwa"][i], FMT_USD, F_INPUT, INPUT_FILL, AL_R, B_DATA, src)
        set_cell(ws, 10, c, f"={cl}9/'Balance Sheet'!{cl}16", FMT_PCT, F_FORM)
        set_cell(ws, 11, c, f"={cl}8", FMT_USD, F_FORMB, SUBHDR_FILL, AL_R, B_SUB)
        set_cell(ws, 12, c, f"={cl}11/{cl}9", FMT_PCT2, F_FORMB, TOTAL_FILL, AL_R, B_TOTAL)
        set_cell(ws, 13, c, 0.090, FMT_PCT2, F_INPUT, INPUT_FILL, AL_R, B_DATA, "4.5% Min + 4.5% SCB")
        set_cell(ws, 14, c, "=Scenarios!$F$8", FMT_PCT2, F_LINK)
        set_cell(ws, 15, c, f"={cl}9*{cl}14", FMT_USD, F_FORM)
        set_cell(ws, 16, c, f"={cl}11-{cl}15", FMT_USD, F_FORMB, SUBHDR_FILL)
        set_cell(ws, 17, c, -HIST_CF["comm_div_pd"][i], FMT_USD, F_INPUT, INPUT_FILL, AL_R, B_DATA, src)
        set_cell(ws, 18, c, -HIST_CF["buybacks"][i], FMT_USD, F_INPUT, INPUT_FILL, AL_R, B_DATA, src)
        set_cell(ws, 19, c, f"={cl}17+{cl}18", FMT_USD, F_FORMB, TOTAL_FILL, AL_R, B_TOTAL)
        set_cell(ws, 20, c, HIST_BS["eop_shares"][i], FMT_SH, F_INPUT, INPUT_FILL, AL_R, B_DATA, src)
        set_cell(ws, 21, c, HIST_IS["dil_shares"][i], FMT_SH, F_INPUT, INPUT_FILL, AL_R, B_DATA, src)
        set_cell(ws, 22, c, "—", None, F_FORM, None, AL_C)
        set_cell(ws, 23, c, f"={cl}19/'Income Statement'!{cl}30", FMT_PCT, F_FORM)

    # Projections FY26E..FY31E — Clean non-circular CET1 roll-forward!
    # Beginning CET1 (Prior) + Net Income to Common + SBC + Plan Issuances (+Intangible Amort DTL-net release) - Dividends - Buybacks = Ending CET1
    for j in range(6):
        c = 8 + j
        cl = get_column_letter(c)
        prev_l = "F" if j == 0 else get_column_letter(c - 1)
        # RWA scales with Total Loans HFI (~1.125x Gross Loans, matching Q3 2026: $520.4B / $462.5B = 1.125x!)
        set_cell(ws, 9, c, f"='Revenue Model'!{cl}9*1.125", FMT_USD, F_FORM, None, AL_R, B_DATA, "RWA/Loans = 1.125x (exact Q3 2026 ratio $520.4B/$462.5B)")
        set_cell(ws, 10, c, f"={cl}9/'Balance Sheet'!{cl}16", FMT_PCT, F_FORM)
        set_cell(ws, 13, c, 0.090, FMT_PCT2, F_INPUT, INPUT_FILL, AL_R, B_DATA, "4.5% min + 4.5% SCB (locked through Jan 1, 2028)")
        set_cell(ws, 14, c, "=Scenarios!$F$8", FMT_PCT2, F_LINK)
        set_cell(ws, 15, c, f"={cl}9*{cl}14", FMT_USD, F_FORM)

        # Common Cash Dividends = Prior Period-End Shares * DPS (non-circular!)
        set_cell(ws, 17, c, f"={prev_l}20*'Income Statement'!{cl}42" if j > 0 else f"=612.0*'Income Statement'!{cl}42", FMT_USD, F_FORM)

        # Pre-Buyback CET1 Capital:
        # FY26E: Starts from FY25A ($73,048M) + NI Common + SBC + Plan ($350) + Brex Equity ($1,891) - Brex Goodwill/Intang Net (-$4,100) + Amort Net Release (0.755*Amort) - Dividends
        # FY27E+: Prior Ending CET1 + NI Common + SBC + Plan ($350) + Amort Net Release (0.755*Amort) - Dividends
        if j == 0:
            set_cell(ws, 8, c, f"={prev_l}11+'Income Statement'!{cl}30+'Income Statement'!{cl}40+350+1891-4100+'Income Statement'!{cl}19*0.755-{cl}17", FMT_USD, F_FORMB)
            # FY26E actual/planned buybacks = $10,500M ($8.22B already done in 9M 2026 + ~$2.28B in Q4 2026E!)
            set_cell(ws, 18, c, f"=CHOOSE(INT(Scenarios!$B$4),9500,10500,11000)", FMT_USD, F_FORM, None, AL_R, B_DATA, "FY26E: $8.2B YTD through Q3 + ~$2.3B Q4E [ASSUMPTION]")
        else:
            set_cell(ws, 8, c, f"={prev_l}11+'Income Statement'!{cl}30+'Income Statement'!{cl}40+350+'Income Statement'!{cl}19*0.755-{cl}17", FMT_USD, F_FORMB)
            # FY27E+: Gradual excess-capital buyback glide over 5 years (45%, 55%, 70%, 85%, 100%) to reach Target CET1 Floor smoothly
            glide = [0.0, 0.45, 0.55, 0.70, 0.85, 1.00][j]
            set_cell(ws, 18, c, f"=MAX(0,({cl}8-{cl}15)*{glide:.2f})", FMT_USD, F_FORM, None, AL_R, B_DATA, f"Excess-capital buyback glide ({int(glide*100)}% of excess CET1 above target floor) [ASSUMPTION]")

        set_cell(ws, 11, c, f"={cl}8-{cl}18", FMT_USD, F_FORMB, SUBHDR_FILL, AL_R, B_SUB)
        set_cell(ws, 12, c, f"={cl}11/{cl}9", FMT_PCT2, F_FORMB, TOTAL_FILL, AL_R, B_TOTAL)
        set_cell(ws, 16, c, f"={cl}11-{cl}15", FMT_USD, F_FORMB, SUBHDR_FILL)
        set_cell(ws, 19, c, f"={cl}17+{cl}18", FMT_USD, F_FORMB, TOTAL_FILL, AL_R, B_TOTAL)

        # Link BS Equity reconciliation rows (5-7) for full transparency
        set_cell(ws, 5, c, f"='Balance Sheet'!{cl}32", FMT_USD, F_LINK)
        set_cell(ws, 6, c, f"=-'Balance Sheet'!{cl}27", FMT_USD, F_LINK)
        set_cell(ws, 7, c, f"={cl}11-{cl}5-{cl}6", FMT_USD, F_FORM)

        # Share Count Roll-Forward (Modeled Avg Repurchase Price steps up from $205 in FY26E toward target)
        rep_px = [205.0, 225.0, 245.0, 265.0, 285.0, 305.0][j]
        set_cell(ws, 22, c, rep_px, FMT_EPS, F_INPUT, INPUT_FILL, AL_R, B_DATA, "Est. avg repurchase price (FY26E ~$205 matching Q3 $209.63) [ASSUMPTION]")
        if j == 0:
            # FY26E EOP shares = FY25A (625.1M) + Brex issuance (10.6M) + SBC/Plan (4.5M) - Buyback shares
            set_cell(ws, 20, c, f"={prev_l}20+10.6+4.5-({cl}18/{cl}22)", FMT_SH, F_FORM)
        else:
            set_cell(ws, 20, c, f"={prev_l}20+3.5-({cl}18/{cl}22)", FMT_SH, F_FORM)
        # Diluted Avg Shares = Avg(Prior EOP, Current EOP) + 2.3M RSU dilution
        set_cell(ws, 21, c, f"=({prev_l}20+{cl}20)/2+2.3", FMT_SH, F_FORM)
        set_cell(ws, 23, c, f"={cl}19/'Income Statement'!{cl}30", FMT_PCT, F_FORM)

    set_col_widths(ws, {1: 52, **{k: 13 for k in range(2, 14)}})
    return ws

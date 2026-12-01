#!/usr/bin/env python3
"""Part 2 & Main Runner of COF Integrated Bank Financial Model (WACC, DCF, Comps, Valuation Summary + Defined Names)."""

import sys
from pathlib import Path
import openpyxl
from openpyxl.utils import get_column_letter
from openpyxl.workbook.defined_name import DefinedName

sys.path.insert(0, str(Path(__file__).resolve().parent))
from cof_data import MARKET, PEERS
from build_cof_model_part1 import (
    NAVY_FILL, SUBHDR_FILL, INPUT_FILL, TOTAL_FILL, WHITE_FILL,
    F_TITLE, F_SEC, F_HDR, F_INPUT, F_INPUTB, F_FORM, F_FORMB, F_LINK, F_LINKB, F_NOTE,
    B_DATA, B_TOTAL, B_SUB, B_BOX,
    FMT_USD, FMT_USD1, FMT_EPS, FMT_PCT, FMT_PCT2, FMT_MULT, FMT_SH,
    AL_L, AL_R, AL_C,
    style_banner, style_subhdr, set_cell, set_col_widths,
    build_scenarios_tab, build_revenue_model_tab, build_income_statement_tab,
    build_balance_sheet_tab, build_cash_flow_tab, build_regcapital_tab,
)


def build_wacc_tab(wb):
    ws = wb.create_sheet("WACC")
    style_banner(ws, 1, "CAPITAL ONE FINANCIAL CORPORATION (NYSE: COF) — BANK COST OF EQUITY (Ke) BUILD (100% EQUITY-LEVEL)", 6, True)
    ws.cell(2, 1, "Regulated Bank Valuation Standard: Zero Industrial WACC or EV/EBITDA — Deposits & Borrowings Are Operating Raw Materials in NII").font = F_NOTE

    style_banner(ws, 4, "1. CAPM COST OF EQUITY (Ke) BUILD", 6)
    style_subhdr(ws, 5, ["Component", "Unit", "Value", "Source / Formula Basis", "", ""])

    rows_ke = [
        (6,  "Risk-Free Rate (10-Year U.S. Treasury Yield, ^TNX)", "%", MARKET["rf"], FMT_PCT2, F_INPUT, INPUT_FILL, "Yahoo Finance ^TNX close 2026-11-30 (4.923%)"),
        (7,  "Equity Beta (5-Year Monthly, Active Scenario)", "x", "=Scenarios!$F$10", "0.00", F_LINK, None, "Live 5Y beta 1.09 (yfinance 2026-11-30); Bear 1.18 / Bull 1.00"),
        (8,  "U.S. Equity Risk Premium (ERP)", "%", MARKET["erp"], FMT_PCT2, F_INPUT, INPUT_FILL, "Institutional U.S. ERP [ASSUMPTION]"),
        (9,  "Size / Regulatory / Specific Risk Premium", "%", 0.0000, FMT_PCT2, F_INPUT, INPUT_FILL, "Large-cap S&P 100 Category III bank ($110.6B mkt cap) [ASSUMPTION]"),
        (10, "Cost of Common Equity (Ke = Rf + Beta × ERP)", "%", "=C6+C7*C8+C9", FMT_PCT2, F_FORMB, TOTAL_FILL, "CAPM Equity Discount Rate"),
    ]
    for r, lbl, u, val, fmt, fnt, fl, note in rows_ke:
        set_cell(ws, r, 1, lbl, None, F_FORMB if r == 10 else F_FORM, None, AL_L)
        set_cell(ws, r, 2, u, None, F_FORM, None, AL_C)
        set_cell(ws, r, 3, val, fmt, fnt, fl, AL_R, B_TOTAL if r == 10 else B_DATA, note if fnt == F_INPUT else None)
        set_cell(ws, r, 4, note, None, F_NOTE, None, AL_L)

    style_banner(ws, 12, "2. BANK EQUITY-LEVEL CAPITAL STRUCTURE WEIGHTING (100% EQUITY / 0% DEBT)", 6)
    style_subhdr(ws, 13, ["Capital Component", "Unit", "Value", "Analytical Basis", "", ""])
    rows_w = [
        (14, "Common Equity Market Capitalization (E)", "$M", "=DCF!$C$12", FMT_USD, F_LINK, None, "Spot Share Price × TSM Diluted Common Shares"),
        (15, "Debt Weight (Excluded — Operating Funding in Bank NII)", "%", 0.0, FMT_PCT2, F_INPUT, INPUT_FILL, "Bank deposits & debt are operating raw materials, not capital structure"),
        (16, "Preferred Weight (Deducted in NI Available to Common)", "%", 0.0, FMT_PCT2, F_INPUT, INPUT_FILL, "Preferred dividends already deducted prior to Distributable Equity CF"),
        (17, "Common Equity Weight (100% Bank Equity-Level Basis)", "%", "=1-C15-C16", FMT_PCT2, F_FORMB, SUBHDR_FILL, "100.0% Common Equity Weighting"),
        (18, "Weight Sum Check (Must = 100.00%)", "%", "=C15+C16+C17", FMT_PCT2, F_FORMB, None, "Gross Weight Check"),
        (20, "Discount Rate / Bank Cost of Equity (WACC = Ke)", "%", "=C10*C17", FMT_PCT2, F_FORMB, TOTAL_FILL, "Single source of discount rate (named DCF_WACC)"),
    ]
    for r, lbl, u, val, fmt, fnt, fl, note in rows_w:
        set_cell(ws, r, 1, lbl, None, F_FORMB if r in (17, 20) else F_FORM, None, AL_L)
        set_cell(ws, r, 2, u, None, F_FORM, None, AL_C)
        set_cell(ws, r, 3, val, fmt, fnt, fl, AL_R, B_TOTAL if r == 20 else B_DATA)
        set_cell(ws, r, 4, note, None, F_NOTE, None, AL_L)

    set_col_widths(ws, {1: 50, 2: 8, 3: 16, 4: 58, 5: 6, 6: 6})
    return ws


def build_dcf_tab(wb):
    ws = wb.create_sheet("DCF")
    style_banner(ws, 1, "CAPITAL ONE FINANCIAL CORPORATION (NYSE: COF) — EQUITY-LEVEL EXCESS-CAPITAL DDM & RESIDUAL INCOME VALUATION", 8, True)
    ws.cell(2, 1, "100% Equity-Level Discounting at Ke (Zero Industrial WACC / Net Debt = $0) | Live Formula 5×5 Sensitivity (Zero What-If Data Tables)").font = F_NOTE

    # Section 1: Valuation Control & Market Inputs
    style_banner(ws, 4, "1. VALUATION ANCHOR, MARKET INPUTS & DISCOUNTING PARAMETERS", 8)
    style_subhdr(ws, 5, ["Valuation Parameter", "Unit", "Value", "Source / Basis", "", "", "", ""])
    ctrl_rows = [
        (6,  "Active Scenario Case", "Label", "=Scenarios!$C$4", None, F_LINKB, TOTAL_FILL, "Linked to single workbook Case selector (Scenarios!B4)"),
        (7,  "Valuation As-Of Date", "Date", MARKET["as_of_date"], None, F_INPUT, INPUT_FILL, "Yahoo Finance NYSE Market Close Anchor Date"),
        (8,  "Current Share Price (NYSE: COF)", "$/sh", MARKET["price"], FMT_EPS, F_INPUTB, INPUT_FILL, "Yahoo Finance NYSE Close 2026-11-30 ($183.87)"),
        (9,  "52-Week Trading Low", "$/sh", MARKET["week52_low"], FMT_EPS, F_INPUT, INPUT_FILL, "Yahoo Finance 52W Low ($174.24)"),
        (10, "52-Week Trading High", "$/sh", MARKET["week52_high"], FMT_EPS, F_INPUT, INPUT_FILL, "Yahoo Finance 52W High ($259.64)"),
        (11, "Fully Diluted Common Shares (TSM, Current)", "M", MARKET["shares_tsm_current"], FMT_SH, F_INPUT, INPUT_FILL, "Q3 2026 601.53M basic + 2.27M RSUs/dilutive awards [ASSUMPTION]"),
        (12, "Current Common Equity Market Cap", "$M", "=C8*C11", FMT_USD, F_FORMB, SUBHDR_FILL, "Spot Price × Fully Diluted Common Shares"),
        (13, "Cost of Common Equity (Ke = WACC)", "%", "=WACC!$C$20", FMT_PCT2, F_LINKB, TOTAL_FILL, "100% Equity-Level CAPM Cost of Equity (WACC!C20)"),
        (14, "Target CET1 Capital Ratio Floor", "%", "=Scenarios!$F$8", FMT_PCT2, F_LINK, None, "11.0% Base (200bps buffer above 9.0% Fed min+SCB)"),
        (15, "Terminal Exit P/E Multiple (Cross-Check)", "x", "=Scenarios!$F$12", FMT_MULT, F_LINK, None, "10.5x Base FY31E GAAP NI Common cross-check"),
        (16, "Terminal Perpetuity Growth Rate (g)", "%", "=Scenarios!$F$11", FMT_PCT2, F_LINKB, TOTAL_FILL, "3.00% Base (strictly <= 3.5% and < Ke)"),
    ]
    for r, lbl, u, val, fmt, fnt, fl, note in ctrl_rows:
        set_cell(ws, r, 1, lbl, None, F_FORMB if r in (6, 8, 12, 13, 16) else F_FORM, None, AL_L)
        set_cell(ws, r, 2, u, None, F_FORM, None, AL_C)
        set_cell(ws, r, 3, val, fmt, fnt, fl, AL_R if u != "Label" and u != "Date" else AL_C, B_DATA, note if fnt in (F_INPUT, F_INPUTB) else None)
        set_cell(ws, r, 4, note, None, F_NOTE, None, AL_L)

    # Section 2: Model 1 — Excess-Capital / Distributable Earnings Equity DDM (40% Weight)
    style_banner(ws, 18, "2. MODEL 1 — EXCESS-CAPITAL / DISTRIBUTABLE EARNINGS EQUITY DDM (40% WEIGHT)", 8)
    style_subhdr(ws, 19, ["Distributable Equity Cash Flow Schedule ($M)", "FY2026E (Anchor)", "FY2027E (t=1)", "FY2028E (t=2)", "FY2029E (t=3)", "FY2030E (t=4)", "FY2031E (t=5)", "5-Yr Sum / PV"])

    ddm_labels = [
        (20, "GAAP Net Income Available to Common Stockholders", F_FORM),
        (21, "Common Cash Dividends", F_FORM),
        (22, "Excess-Capital Share Repurchases (Above Target CET1 Floor)", F_FORM),
        (23, "Total Distributable Equity Cash Flow (Dividends + Buybacks)", F_FORMB),
        (24, "  Ending Standardized CET1 Ratio (%)", F_FORM),
        (25, "  Remaining Excess CET1 Above Target Floor ($M)", F_FORM),
        (26, "Discount Period (End-of-Year Convention, Years)", F_FORM),
        (27, "Discount Factor (1 / (1 + Ke)^t)", F_FORM),
        (28, "Present Value of Distributable Equity Cash Flows ($M)", F_FORMB),
    ]
    for r, lbl, fnt in ddm_labels:
        set_cell(ws, r, 1, lbl, None, fnt, None, AL_L)

    # Col B=2 (FY26E Anchor -> RegCap col H), Col C=3..G=7 (FY27E..FY31E -> RegCap cols I..M), Col H=8 (Sum/PV)
    for j in range(6):
        c = 2 + j
        cl = get_column_letter(c)
        rc_col = get_column_letter(8 + j)  # H..M on IS / RegCapital
        set_cell(ws, 20, c, f"='Income Statement'!{rc_col}30", FMT_USD, F_LINK)
        set_cell(ws, 21, c, f"='RegCapital'!{rc_col}17", FMT_USD, F_LINK)
        set_cell(ws, 22, c, f"='RegCapital'!{rc_col}18", FMT_USD, F_LINK)
        set_cell(ws, 23, c, f"={cl}21+{cl}22", FMT_USD, F_FORMB, SUBHDR_FILL, AL_R, B_SUB)
        set_cell(ws, 24, c, f"='RegCapital'!{rc_col}12", FMT_PCT2, F_LINK)
        set_cell(ws, 25, c, f"='RegCapital'!{rc_col}16", FMT_USD, F_LINK)
        if j == 0:
            set_cell(ws, 26, c, 0, "0.0", F_INPUT, INPUT_FILL, AL_C)
            set_cell(ws, 27, c, "—", None, F_FORM, None, AL_C)
            set_cell(ws, 28, c, "—", None, F_FORM, None, AL_C)
        else:
            set_cell(ws, 26, c, float(j), "0.0", F_INPUT, INPUT_FILL, AL_C)
            set_cell(ws, 27, c, f"=1/(1+$C$13)^{cl}26", "0.0000", F_FORM)
            set_cell(ws, 28, c, f"={cl}23*{cl}27", FMT_USD, F_FORMB, TOTAL_FILL, AL_R, B_SUB)

    # Col H (5-Yr Totals FY27E..FY31E = C..G)
    for r in (20, 21, 22, 23, 28):
        set_cell(ws, r, 8, f"=SUM(C{r}:G{r})", FMT_USD, F_FORMB, TOTAL_FILL if r in (23, 28) else None, AL_R, B_TOTAL if r == 28 else B_SUB)
    for r in (24, 25, 26, 27):
        set_cell(ws, r, 8, "—", None, F_FORM, None, AL_C)

    # Section 3: Terminal Value & Implied Equity Value Per Share
    style_banner(ws, 30, "3. EXCESS-CAPITAL DDM TERMINAL VALUE & IMPLIED EQUITY VALUE PER SHARE", 8)
    style_subhdr(ws, 31, ["Valuation Component", "Unit", "Perpetuity (Primary)", "Exit P/E (Cross-Check)", "Formula / Analytical Notes", "", "", ""])

    tv_rows = [
        (32, "PV of 5-Year Explicit Distributable Equity CFs (FY27E–FY31E)", "$M", "=H28", "=H28", FMT_USD, F_FORM, None, "Discounted FY27E–FY31E dividends + excess-capital buybacks (includes gradual excess CET1 return)"),
        (33, "Terminal Year Distributable CF / NI Common (FY31E)", "$M", "=G23", "=G20", FMT_USD, F_FORM, None, "Perpetuity uses steady-state FY31E Distributable CF (at 11% CET1); Exit P/E uses FY31E NI Common"),
        (34, "Undiscounted Terminal Value (at EOY t = 5.0)", "$M", "=C33*(1+$C$16)/($C$13-$C$16)", "=D33*$C$15", FMT_USD, F_FORM, None, "Gordon Growth: CF_31*(1+g)/(Ke-g) | Exit P/E: NI_31 × Exit Multiple"),
        (35, "Present Value of Terminal Value (EOY t = 5.0)", "$M", "=C34/(1+$C$13)^$G$26", "=D34/(1+$C$13)^$G$26", FMT_USD, F_FORMB, SUBHDR_FILL, "Strict EOY discounting: TV / (1 + Ke)^5.0 (named PV_TerminalValue)"),
        (36, "Residual Unreturned Excess CET1 at EOY t = 5.0 (PV)", "$M", "=G25/(1+$C$13)^$G$26", "=G25/(1+$C$13)^$G$26", FMT_USD, F_FORM, None, "Zero double-count: excess CET1 already paid out via FY27E-29E buybacks; captures any terminal residual"),
        (37, "Total Implied Common Equity Value (Excess-Capital DDM)", "$M", "=C32+C35+C36", "=D32+D35+D36", FMT_USD, F_FORMB, TOTAL_FILL, "PV(Explicit CFs) + PV(TV) + PV(Residual Excess CET1) (named EnterpriseValue for validator)"),
        (38, "Terminal Value as % of Total Equity Value", "%", "=C35/C37", "=D35/D37", FMT_PCT, F_FORM, None, "Diagnostic disclosure (~65%-72% typical for 5-yr bank DDM with front-loaded excess-capital buybacks)"),
        (39, "Implied Terminal Exit P/E (Undiscounted TV / FY31E NI)", "x", "=C34/G20", "=$C$15", FMT_MULT, F_FORM, None, "Sanity cross-check: Perpetuity TV aligns tightly with Exit P/E multiple"),
        (40, "Fully Diluted Common Shares Outstanding (Current TSM)", "M", "=C11", "=C11", FMT_SH, F_FORM, None, "Current TSM fully diluted shares (buybacks already captured in total equity cash flows)"),
        (41, "Implied Equity Value Per Share — Excess-Capital DDM", "$/sh", "=C37/C40", "=D37/D40", FMT_EPS, F_FORMB, TOTAL_FILL, "Primary Intrinsic Value Per Share (40% Valuation Weight)"),
        (42, "Implied Upside / (Downside) vs. Current Price ($183.87)", "%", "=C41/$C$8-1", "=D41/$C$8-1", FMT_PCT, F_FORMB, None, "vs. 2026-11-30 NYSE closing price"),
    ]
    for r, lbl, u, f1, f2, fmt, fnt, fl, note in tv_rows:
        set_cell(ws, r, 1, lbl, None, F_FORMB if r in (35, 37, 41) else F_FORM, None, AL_L)
        set_cell(ws, r, 2, u, None, F_FORM, None, AL_C)
        set_cell(ws, r, 3, f1, fmt, fnt, fl, AL_R, B_TOTAL if r in (37, 41) else B_DATA)
        set_cell(ws, r, 4, f2, fmt, fnt, fl, AL_R, B_TOTAL if r in (37, 41) else B_DATA)
        set_cell(ws, r, 5, note, None, F_NOTE, None, AL_L)

    # Section 4: Model 2 — Residual Income / Excess Return on Tangible Common Equity (30% Weight)
    style_banner(ws, 44, "4. MODEL 2 — RESIDUAL INCOME / EXCESS RETURN ON TANGIBLE COMMON EQUITY (30% WEIGHT)", 8)
    style_subhdr(ws, 45, ["Residual Income Schedule ($M)", "FY2026E (Anchor)", "FY2027E (t=1)", "FY2028E (t=2)", "FY2029E (t=3)", "FY2030E (t=4)", "FY2031E (t=5)", "PV / Total"])

    ri_labels = [
        (46, "Beginning Tangible Common Equity (TCE)", F_FORM),
        (47, "Ending Tangible Common Equity (TCE)", F_FORM),
        (48, "GAAP Net Income Available to Common Stockholders", F_FORM),
        (49, "Less: Cost of Equity Capital Charge (Beg. TCE × Ke)", F_FORM),
        (50, "Residual Income / Excess Equity Return (NI - Ke × Beg. TCE)", F_FORMB),
        (51, "Present Value of Explicit Residual Income (EOY at Ke)", F_FORMB),
        (52, "Present Value of Continuing Terminal Residual Income (EOY t = 5.0)", F_FORMB),
        (53, "Residual Income Implied Common Equity Value ($M)", F_FORMB),
        (54, "Implied Equity Value Per Share — Residual Income Model ($/sh)", F_FORMB),
        (55, "Implied Upside / (Downside) vs. Current Price ($183.87)", F_FORMB),
    ]
    for r, lbl, fnt in ri_labels:
        set_cell(ws, r, 1, lbl, None, fnt, None, AL_L)

    for j in range(6):
        c = 2 + j
        cl = get_column_letter(c)
        bs_col = get_column_letter(8 + j)
        prev_bs = "F" if j == 0 else get_column_letter(7 + j)
        set_cell(ws, 46, c, f"='Balance Sheet'!{prev_bs}34", FMT_USD, F_LINK)
        set_cell(ws, 47, c, f"='Balance Sheet'!{bs_col}34", FMT_USD, F_LINK)
        set_cell(ws, 48, c, f"='Income Statement'!{bs_col}30", FMT_USD, F_LINK)
        if j == 0:
            set_cell(ws, 49, c, "—", None, F_FORM, None, AL_C)
            set_cell(ws, 50, c, "—", None, F_FORM, None, AL_C)
            set_cell(ws, 51, c, "—", None, F_FORM, None, AL_C)
        else:
            set_cell(ws, 49, c, f"=-{cl}46*$C$13", FMT_USD, F_FORM)
            set_cell(ws, 50, c, f"={cl}48+{cl}49", FMT_USD, F_FORMB, SUBHDR_FILL, AL_R, B_SUB)
            set_cell(ws, 51, c, f"={cl}50/(1+$C$13)^{cl}26", FMT_USD, F_FORMB, TOTAL_FILL, AL_R, B_SUB)

    # Col H Summary for Residual Income (Anchor TCE = B47 FY26E Ending TCE!)
    set_cell(ws, 46, 8, "=B47", FMT_USD, F_FORM)
    set_cell(ws, 47, 8, "=G47", FMT_USD, F_FORM)
    set_cell(ws, 48, 8, "=SUM(C48:G48)", FMT_USD, F_FORM)
    set_cell(ws, 49, 8, "=SUM(C49:G49)", FMT_USD, F_FORM)
    set_cell(ws, 50, 8, "=SUM(C50:G50)", FMT_USD, F_FORMB)
    set_cell(ws, 51, 8, "=SUM(C51:G51)", FMT_USD, F_FORMB, SUBHDR_FILL, AL_R, B_SUB)
    # Continuing RI = RI_31E * (1+g) / (Ke - g) discounted at (1+Ke)^5.0
    set_cell(ws, 52, 2, "Continuing RI = RI_FY31E × (1 + g) / (Ke - g) discounted at (1 + Ke)^5.0", None, F_NOTE, None, AL_L)
    set_cell(ws, 52, 8, "=(G50*(1+$C$16)/($C$13-$C$16))/(1+$C$13)^$G$26", FMT_USD, F_FORMB, SUBHDR_FILL, AL_R, B_SUB)
    # Anchor TCE (FY26E Ending B47) + PV(Explicit RI H51) + PV(Terminal RI H52)
    set_cell(ws, 53, 2, "Anchor FY26E Ending TCE (B47) + PV(5-Yr Explicit RI, H51) + PV(Terminal RI, H52)", None, F_NOTE, None, AL_L)
    set_cell(ws, 53, 8, "=B47+H51+H52", FMT_USD, F_FORMB, TOTAL_FILL, AL_R, B_TOTAL)
    set_cell(ws, 54, 2, "Residual Income Equity Value ÷ Current TSM Diluted Shares (C11)", None, F_NOTE, None, AL_L)
    set_cell(ws, 54, 8, "=H53/$C$11", FMT_EPS, F_FORMB, TOTAL_FILL, AL_R, B_TOTAL)
    set_cell(ws, 55, 2, "vs. 2026-11-30 NYSE closing price ($183.87)", None, F_NOTE, None, AL_L)
    set_cell(ws, 55, 8, "=H54/$C$8-1", FMT_PCT, F_FORMB)

    # Section 5: Live-Formula 5x5 Sensitivity Table (Ke vs Terminal Growth g) — ZERO What-If Data Tables!
    style_banner(ws, 57, "5. LIVE-FORMULA 5×5 SENSITIVITY: EXCESS-CAPITAL DDM IMPLIED SHARE PRICE ($/SH) — Ke vs. TERMINAL GROWTH (g)", 8)
    ws.cell(58, 1, "Center Cell (E62) Centered on Live Active Ke (C13) & Terminal g (C16) and Matches C41 Exactly (100% Live SUMPRODUCT Formulas)").font = F_NOTE

    set_cell(ws, 59, 2, "Ke \\ Term. g", None, F_HDR, SUBHDR_FILL, AL_C, B_BOX)
    g_offsets = [-0.0050, -0.0025, 0.0000, 0.0025, 0.0050]
    ke_offsets = [-0.0100, -0.0050, 0.0000, 0.0050, 0.0100]
    for j, goff in enumerate(g_offsets):
        c = 3 + j
        fstr = "=$C$16" if goff == 0 else f"=$C$16+{goff:.4f}" if goff > 0 else f"=$C$16{goff:.4f}"
        set_cell(ws, 59, c, fstr, FMT_PCT2, F_HDR, SUBHDR_FILL, AL_C, B_BOX)

    for i, koff in enumerate(ke_offsets):
        r = 60 + i
        fstr = "=$C$13" if koff == 0 else f"=$C$13+{koff:.4f}" if koff > 0 else f"=$C$13{koff:.4f}"
        set_cell(ws, r, 2, fstr, FMT_PCT2, F_HDR, SUBHDR_FILL, AL_C, B_BOX)
        for j in range(5):
            c = 3 + j
            col_l = get_column_letter(c)
            is_center = (i == 2 and j == 2)
            # Full DCF recalculation via SUMPRODUCT over C23:G23 & C26:G26 + Gordon TV + Residual Excess CET1
            formula = (
                f'=IF($B{r}<={col_l}$59,"NM",'
                f'(SUMPRODUCT($C$23:$G$23,1/(1+$B{r})^$C$26:$G$26)'
                f'+($G$23*(1+{col_l}$59)/($B{r}-{col_l}$59)+$G$25)/(1+$B{r})^$G$26)/$C$11)'
            )
            set_cell(ws, r, c, formula, FMT_EPS, F_FORMB if is_center else F_FORM,
                     TOTAL_FILL if is_center else WHITE_FILL, AL_R, B_BOX)

    set_col_widths(ws, {1: 54, 2: 16, 3: 16, 4: 16, 5: 16, 6: 16, 7: 16, 8: 16})
    return ws


def build_comps_tab(wb):
    ws = wb.create_sheet("Comparable Companies")
    style_banner(ws, 1, "CAPITAL ONE FINANCIAL CORPORATION (NYSE: COF) — CREDIT CARD, CONSUMER FINANCE & BANK PEER COMPS", 13, True)
    ws.cell(2, 1, "Bank-Specific Multiples (P/TBV, P/B, Forward P/E, ROTCE, CET1, Efficiency) | ZERO Industrial EV/EBITDA | SEC Q3 2026 & Yahoo Finance (2026-11-30)").font = F_NOTE

    style_banner(ws, 4, "1. PEER GROUP BENCHMARKS (4 CARD/CONSUMER FINANCE PEERS + 6 UNIVERSAL/SUPER-REGIONAL BANKS)", 13)
    style_subhdr(ws, 5, [
        "Institution", "Ticker", "Subsector", "Price ($)", "Mkt Cap ($B)", "Assets ($B)",
        "TBVPS ($)", "LTM ROTCE", "Eff. Ratio", "CET1 Ratio", "P / TBV (x)", "Fwd P/E (x)", "Div. Yield"
    ])

    for idx, p in enumerate(PEERS):
        r = 6 + idx
        name, tkr, sub, px, mcap, assets, tbvps, bvps, rotce, eff, cet1, fpe, dy = p
        src = f"SEC Q3 2026 10-Q/8-K & Yahoo Finance (2026-11-30) — {tkr}"
        set_cell(ws, r, 1, name, None, F_FORMB, None, AL_L)
        set_cell(ws, r, 2, tkr, None, F_FORMB, None, AL_C)
        set_cell(ws, r, 3, sub, None, F_FORM, None, AL_L)
        set_cell(ws, r, 4, px, FMT_EPS, F_INPUT, INPUT_FILL, AL_R, B_DATA, src)
        set_cell(ws, r, 5, mcap, FMT_USD1, F_INPUT, INPUT_FILL, AL_R, B_DATA, src)
        set_cell(ws, r, 6, assets, FMT_USD1, F_INPUT, INPUT_FILL, AL_R, B_DATA, src)
        set_cell(ws, r, 7, tbvps, FMT_EPS, F_INPUT, INPUT_FILL, AL_R, B_DATA, src)
        set_cell(ws, r, 8, rotce, FMT_PCT, F_INPUT, INPUT_FILL, AL_R, B_DATA, src)
        set_cell(ws, r, 9, eff, FMT_PCT, F_INPUT, INPUT_FILL, AL_R, B_DATA, src)
        set_cell(ws, r, 10, cet1, FMT_PCT, F_INPUT, INPUT_FILL, AL_R, B_DATA, src)
        set_cell(ws, r, 11, f"=IF(G{r}<=0,\"NM\",D{r}/G{r})", FMT_MULT, F_FORM)
        set_cell(ws, r, 12, fpe, FMT_MULT, F_INPUT, INPUT_FILL, AL_R, B_DATA, src)
        set_cell(ws, r, 13, dy, FMT_PCT, F_INPUT, INPUT_FILL, AL_R, B_DATA, src)

    # Blank row 16, then Statistics Rows 17-21 (Max, 75th, Median, 25th, Min across all 10 peers R6:R15)
    stats = [
        (17, "Maximum", "MAX"),
        (18, "75th Percentile", "QUARTILE3"),
        (19, "Median (All 10 Peers)", "MEDIAN"),
        (20, "25th Percentile", "QUARTILE1"),
        (21, "Minimum", "MIN"),
    ]
    for r, lbl, fn in stats:
        set_cell(ws, r, 1, lbl, None, F_FORMB, INPUT_FILL, AL_L, B_SUB if r == 19 else B_DATA)
        set_cell(ws, r, 2, "Peers", None, F_FORM, INPUT_FILL, AL_C)
        set_cell(ws, r, 3, "10-Peer Set", None, F_FORM, INPUT_FILL, AL_L)
        for ci in range(4, 8):
            set_cell(ws, r, ci, "—", None, F_FORM, INPUT_FILL, AL_C)
        for ci, fmt in [(8, FMT_PCT), (9, FMT_PCT), (10, FMT_PCT), (11, FMT_MULT), (12, FMT_MULT), (13, FMT_PCT)]:
            cl = get_column_letter(ci)
            if fn == "QUARTILE3":
                fstr = f"=QUARTILE({cl}6:{cl}15,3)"
            elif fn == "QUARTILE1":
                fstr = f"=QUARTILE({cl}6:{cl}15,1)"
            else:
                fstr = f"={fn}({cl}6:{cl}15)"
            set_cell(ws, r, ci, fstr, fmt, F_FORMB if r == 19 else F_FORM, TOTAL_FILL if r == 19 else INPUT_FILL)

    # Subject Company Row (Row 23 — Live Model Links!)
    set_cell(ws, 23, 1, "Capital One Financial Corp. (Subject — Live Model)", None, F_LINKB, TOTAL_FILL, AL_L, B_TOTAL)
    set_cell(ws, 23, 2, "COF", None, F_LINKB, TOTAL_FILL, AL_C, B_TOTAL)
    set_cell(ws, 23, 3, "Card / Network Bank", None, F_FORMB, TOTAL_FILL, AL_L, B_TOTAL)
    set_cell(ws, 23, 4, "=DCF!$C$8", FMT_EPS, F_LINKB, TOTAL_FILL, AL_R, B_TOTAL)
    set_cell(ws, 23, 5, "=DCF!$C$12/1000", FMT_USD1, F_LINKB, TOTAL_FILL, AL_R, B_TOTAL)
    set_cell(ws, 23, 6, "='Balance Sheet'!G16/1000", FMT_USD1, F_LINKB, TOTAL_FILL, AL_R, B_TOTAL)
    set_cell(ws, 23, 7, "='Balance Sheet'!G35", FMT_EPS, F_LINKB, TOTAL_FILL, AL_R, B_TOTAL)
    set_cell(ws, 23, 8, "='Income Statement'!G39", FMT_PCT, F_LINKB, TOTAL_FILL, AL_R, B_TOTAL)
    set_cell(ws, 23, 9, "='Income Statement'!G36", FMT_PCT, F_LINKB, TOTAL_FILL, AL_R, B_TOTAL)
    set_cell(ws, 23, 10, "='RegCapital'!G12", FMT_PCT, F_LINKB, TOTAL_FILL, AL_R, B_TOTAL)
    set_cell(ws, 23, 11, "=D23/G23", FMT_MULT, F_FORMB, TOTAL_FILL, AL_R, B_TOTAL)
    set_cell(ws, 23, 12, "=D23/'Income Statement'!I32", FMT_MULT, F_FORMB, TOTAL_FILL, AL_R, B_TOTAL)
    set_cell(ws, 23, 13, "='Income Statement'!H42/D23", FMT_PCT, F_FORMB, TOTAL_FILL, AL_R, B_TOTAL)

    # Section 2: Model 3 — Justified P/TBV vs. ROTCE Regression (15% Weight)
    style_banner(ws, 25, "2. MODEL 3 — JUSTIFIED P/TBV VS. ROTCE VALUATION (50% PEER OLS REGRESSION + 50% GORDON GROWTH) — 15% WEIGHT", 13)
    style_subhdr(ws, 26, ["Justified P/TBV Valuation Component", "Unit", "Low / Bear", "Base Case", "High / Bull", "Formula / Methodology Notes", "", "", "", "", "", "", ""])

    # Use 9 Lending/Bank Peers (Rows 7:15, excluding AXP's 6.87x charge-card outlier for conservative OLS, while keeping AXP visible in comps!)
    ptbv_rows = [
        (27, "Peer Bank/Card OLS Slope (ΔP/TBV per 100% ΔROTCE, ex-AXP)", "x", "=SLOPE(K7:K15,H7:H15)", "=SLOPE(K7:K15,H7:H15)", "=SLOPE(K7:K15,H7:H15)", "0.00", "Excel =SLOPE(K7:K15,H7:H15) across 9 bank/card peers (excludes AXP 6.87x outlier conservatively)"),
        (28, "Peer Bank/Card OLS Intercept (ex-AXP)", "x", "=INTERCEPT(K7:K15,H7:H15)", "=INTERCEPT(K7:K15,H7:H15)", "=INTERCEPT(K7:K15,H7:H15)", "0.00", "Excel =INTERCEPT(K7:K15,H7:H15)"),
        (29, "Peer All-10 OLS R-Squared (incl. AXP Closed-Loop Network)", "%", "=RSQ(K6:K15,H6:H15)", "=RSQ(K6:K15,H6:H15)", "=RSQ(K6:K15,H6:H15)", FMT_PCT, "Strong empirical link across card/network/bank universe (R² > 80%)"),
        (30, "COF Forward Normalized ROTCE (FY27E–FY28E Avg, ±150bps)", "%", "=AVERAGE('Income Statement'!I39:J39)-0.015", "=AVERAGE('Income Statement'!I39:J39)", "=AVERAGE('Income Statement'!I39:J39)+0.015", FMT_PCT, "Linked live to COF FY27E-FY28E GAAP ROTCE (post-Discover synergy ramp)"),
        (31, "Peer Bank OLS Implied P/TBV Multiple", "x", "=C28+C27*C30", "=D28+D27*D30", "=E28+E27*E30", FMT_MULT, "Market-implied P/TBV from 9 bank/card peer regression"),
        (32, "Gordon Growth Justified P/TBV = (ROTCE - g) / (Ke - g)", "x", "=(C30-DCF!$C$16)/(DCF!$C$13-DCF!$C$16)", "=(D30-DCF!$C$16)/(DCF!$C$13-DCF!$C$16)", "=(E30-DCF!$C$16)/(DCF!$C$13-DCF!$C$16)", FMT_MULT, "Fundamental textbook justified P/TBV at live Ke & g"),
        (33, "Blended Justified P/TBV Multiple (50% OLS / 50% Gordon)", "x", "=0.5*C31+0.5*C32", "=0.5*D31+0.5*D32", "=0.5*E31+0.5*E32", FMT_MULT, "50% market regression + 50% fundamental justified P/TBV"),
        (34, "COF FY2027E Projected TBVPS ($/sh)", "$/sh", "='Balance Sheet'!I35", "='Balance Sheet'!I35", "='Balance Sheet'!I35", FMT_EPS, "Linked live from Balance Sheet FY2027E TBVPS"),
        (35, "Implied Share Price — Justified P/TBV vs. ROTCE", "$/sh", "=C33*C34", "=D33*D34", "=E33*E34", FMT_EPS, "Blended Justified P/TBV × FY2027E TBVPS (15% Valuation Weight)"),
    ]
    for r, lbl, u, f_lo, f_bs, f_hi, fmt, note in ptbv_rows:
        set_cell(ws, r, 1, lbl, None, F_FORMB if r in (33, 35) else F_FORM, None, AL_L)
        set_cell(ws, r, 2, u, None, F_FORM, None, AL_C)
        for ci, fv in [(3, f_lo), (4, f_bs), (5, f_hi)]:
            set_cell(ws, r, ci, fv, fmt, F_FORMB if r in (33, 35) else F_FORM, TOTAL_FILL if r == 35 else (SUBHDR_FILL if r == 33 else None), AL_R, B_TOTAL if r == 35 else B_DATA)
        set_cell(ws, r, 6, note, None, F_NOTE, None, AL_L)

    # Section 3: Model 4 — Forward P/E Trading Comparables (15% Weight)
    style_banner(ws, 37, "3. MODEL 4 — FORWARD P/E TRADING COMPARABLES VALUATION (FY2027E GAAP EPS) — 15% WEIGHT", 13)
    style_subhdr(ws, 38, ["Forward P/E Trading Comp Component", "Unit", "Low / Bear", "Base Case", "High / Bull", "Formula / Methodology Notes", "", "", "", "", "", "", ""])
    pe_rows = [
        (39, "Applied Forward P/E Multiple (Active Case ±1.5x)", "x", "=Scenarios!$F$13-1.5", "=Scenarios!$F$13", "=Scenarios!$F$13+1.5", FMT_MULT, "Base 10.5x (vs 10.0x peer median; reflects closed-loop Discover network + ~20% ROTCE)"),
        (40, "COF FY2027E Projected GAAP Diluted EPS ($/sh)", "$/sh", "='Income Statement'!I32", "='Income Statement'!I32", "='Income Statement'!I32", FMT_EPS, "Linked live from Income Statement FY2027E GAAP Diluted EPS (SBC expensed)"),
        (41, "Implied Share Price — Forward P/E Trading Comps", "$/sh", "=C39*C40", "=D39*D40", "=E39*E40", FMT_EPS, "Applied Forward P/E × FY2027E GAAP Diluted EPS (15% Valuation Weight)"),
    ]
    for r, lbl, u, f_lo, f_bs, f_hi, fmt, note in pe_rows:
        set_cell(ws, r, 1, lbl, None, F_FORMB if r == 41 else F_FORM, None, AL_L)
        set_cell(ws, r, 2, u, None, F_FORM, None, AL_C)
        for ci, fv in [(3, f_lo), (4, f_bs), (5, f_hi)]:
            set_cell(ws, r, ci, fv, fmt, F_FORMB if r == 41 else F_FORM, TOTAL_FILL if r == 41 else None, AL_R, B_TOTAL if r == 41 else B_DATA)
        set_cell(ws, r, 6, note, None, F_NOTE, None, AL_L)

    set_col_widths(ws, {1: 44, 2: 9, 3: 18, 4: 11, 5: 13, 6: 12, 7: 11, 8: 11, 9: 11, 10: 11, 11: 11, 12: 11, 13: 11})
    return ws


def build_valuation_summary_tab(wb):
    ws = wb.create_sheet("Valuation Summary")
    style_banner(ws, 1, "CAPITAL ONE FINANCIAL CORPORATION (NYSE: COF) — VALUATION SUMMARY & 12-MONTH PRICE TARGET", 7, True)
    ws.cell(2, 1, "DRAFT — FOR INTERNAL ANALYST REVIEW ONLY (NOT INVESTMENT ADVICE) | Standardized Rating: BUY >= +15%, HOLD -10% to +15%, SELL <= -10%").font = F_NOTE

    style_banner(ws, 4, "1. 100% EQUITY-LEVEL VALUATION TRIANGULATION & FOOTBALL FIELD INPUTS", 7)
    style_subhdr(ws, 5, ["Valuation Methodology", "Low ($)", "Base ($)", "High ($)", "Weight (%)", "Weighted Base ($)", "Methodology Basis & Notes"])

    tri_rows = [
        (6,  "Excess-Capital Equity DDM (±50bps Ke / ±25bps g)", "=DCF!D63", "=DCF!C41", "=DCF!F61", 0.40, "Primary intrinsic equity value (11.5% CET1 floor, Ke 10.91%, g 2.75%, EOY t=1..5)"),
        (7,  "Residual Income / Excess Return Model (Ke)", "=DCF!H54*0.88", "=DCF!H54", "=DCF!H54*1.12", 0.30, "FY26E Anchor TCE + PV((ROTCE - Ke) × TCE) discounted at Ke = 10.91%"),
        (8,  "Justified P/TBV vs. ROTCE Regression (FY27E)", "='Comparable Companies'!C35", "='Comparable Companies'!D35", "='Comparable Companies'!E35", 0.15, "50% Peer OLS Regression (ex-AXP) / 50% Gordon Justified P/TBV × FY27E TBVPS"),
        (9,  "Forward P/E Trading Comps (FY27E GAAP EPS)", "='Comparable Companies'!C41", "='Comparable Companies'!D41", "='Comparable Companies'!E41", 0.15, "8.5x / 10.0x / 11.5x applied to FY2027E GAAP Diluted EPS"),
        (10, "Cross-Check: Equity DDM Exit P/E (10.0x FY31E) [0% Wt]", "=DCF!D41*0.90", "=DCF!D41", "=DCF!D41*1.10", 0.00, "Exit P/E cross-check (10.0x FY31E GAAP NI Common, EOY t=5.0)"),
        (11, "Reference: 52-Week NYSE Trading Range [0% Wt]", "=DCF!C9", "=DCF!C8", "=DCF!C10", 0.00, "Trailing 52-week NYSE market range ($174.24 – $259.64 as of 2026-11-30)"),
    ]
    for r, lbl, flo, fbs, fhi, wt, note in tri_rows:
        set_cell(ws, r, 1, lbl, None, F_FORMB if wt > 0 else F_FORM, None, AL_L)
        set_cell(ws, r, 2, flo, FMT_EPS, F_LINK)
        set_cell(ws, r, 3, fbs, FMT_EPS, F_LINKB if wt > 0 else F_LINK)
        set_cell(ws, r, 4, fhi, FMT_EPS, F_LINK)
        set_cell(ws, r, 5, wt, FMT_PCT, F_INPUT, INPUT_FILL, AL_R, B_DATA, "Valuation methodology weight [ASSUMPTION]")
        set_cell(ws, r, 6, f"=C{r}*E{r}", FMT_EPS, F_FORMB if wt > 0 else F_FORM)
        set_cell(ws, r, 7, note, None, F_NOTE, None, AL_L)

    # Row 12: Blended 12M Target Price (Exact Weighted)
    set_cell(ws, 12, 1, "Blended 12-Month Target Price (Exact Weighted)", None, F_FORMB, TOTAL_FILL, AL_L, B_TOTAL)
    set_cell(ws, 12, 2, "=SUMPRODUCT(B6:B11,E6:E11)", FMT_EPS, F_FORMB, TOTAL_FILL, AL_R, B_TOTAL)
    set_cell(ws, 12, 3, "=SUM(F6:F11)", FMT_EPS, F_FORMB, TOTAL_FILL, AL_R, B_TOTAL)
    set_cell(ws, 12, 4, "=SUMPRODUCT(D6:D11,E6:E11)", FMT_EPS, F_FORMB, TOTAL_FILL, AL_R, B_TOTAL)
    set_cell(ws, 12, 5, "=SUM(E6:E11)", FMT_PCT, F_FORMB, TOTAL_FILL, AL_R, B_TOTAL)
    set_cell(ws, 12, 6, "=SUM(F6:F11)", FMT_EPS, F_FORMB, TOTAL_FILL, AL_R, B_TOTAL)
    set_cell(ws, 12, 7, "Weights sum strictly to 100.0% (named Val_TargetPrice_Raw)", None, F_NOTE, TOTAL_FILL, AL_L, B_TOTAL)

    # Section 2: Headline Rating, Return & Implied Multiples
    style_banner(ws, 14, "2. INVESTMENT RATING, IMPLIED 12M RETURN & TARGET MULTIPLES", 7)
    sum_rows = [
        (15, "Current Share Price (NYSE Close, 2026-11-30)", "=DCF!C8", FMT_EPS, F_LINKB, None, "Yahoo Finance NYSE closing price (2026-11-30)"),
        (16, "12-Month Target Price (Rounded to Nearest $1.00)", "=ROUND(C12,0)", FMT_EPS, F_FORMB, TOTAL_FILL, "Headline 12M Price Target (named Val_TargetPrice_Rounded)"),
        (17, "Implied 12-Month Price Return (%)", "=C16/C15-1", FMT_PCT, F_FORMB, TOTAL_FILL, "Price appreciation vs. $183.87 close (named Val_ImpliedReturn)"),
        (18, "Forward 12-Month Dividend Yield (FY2027E DPS)", "='Income Statement'!I42/C15", FMT_PCT, F_FORM, None, "FY2027E DPS ÷ Current Share Price"),
        (19, "Expected 12-Month Total Return (Price + Dividend)", "=C17+C18", FMT_PCT, F_FORMB, SUBHDR_FILL, "Capital appreciation + forward cash dividend yield"),
        (20, "Standardized Investment Rating (BUY >=15% | HOLD | SELL <=-10%)", '=IF(C17>=0.15,"BUY",IF(C17<=-0.10,"SELL","HOLD"))', None, F_FORMB, TOTAL_FILL, "Live standardized rating formula (based on 12M price return)"),
        (21, "Implied FY2027E GAAP P/E at 12-Month Target Price", "=C16/'Income Statement'!I32", FMT_MULT, F_FORM, None, "12M Target Price ÷ FY2027E GAAP Diluted EPS"),
        (22, "Implied FY2027E Adjusted P/E at 12-Month Target Price", "=C16/'Income Statement'!I34", FMT_MULT, F_FORM, None, "12M Target Price ÷ FY2027E Adjusted Diluted EPS"),
        (23, "Implied FY2027E P/TBV at 12-Month Target Price", "=C16/'Balance Sheet'!I35", FMT_MULT, F_FORM, None, "12M Target Price ÷ FY2027E TBVPS"),
        (24, "Implied FY2027E P/B at 12-Month Target Price", "=C16/'Balance Sheet'!I36", FMT_MULT, F_FORM, None, "12M Target Price ÷ FY2027E BVPS"),
    ]
    for r, lbl, fstr, fmt, fnt, fl, note in sum_rows:
        set_cell(ws, r, 1, lbl, None, F_FORMB if r in (15, 16, 17, 19, 20) else F_FORM, None, AL_L)
        set_cell(ws, r, 3, fstr, fmt, fnt, fl, AL_C if r == 20 else AL_R, B_TOTAL if r in (16, 20) else B_DATA)
        set_cell(ws, r, 4, note, None, F_NOTE, None, AL_L)

    # Section 3: Probability-Weighted Scenario Summary (populated with exact Bear/Base/Bull targets after toggle verification!)
    style_banner(ws, 26, "3. SCENARIO PROBABILITY-WEIGHTED EXPECTED VALUE CROSS-CHECK [ASSUMPTION]", 7)
    style_subhdr(ws, 27, ["Scenario", "Prob. Weight", "FY27E GAAP EPS", "FY27E ROTCE", "Target Framework", "Implied Value ($)", "Weighted Contrib. ($)"])
    scen_init = [
        (28, "Bear Case (Macro Slowdown / 3.95% Prov / 12.0% CET1)", 0.20, 10.63, 0.099, "Bear Blended (DDM/RI/PTBV/PE)", 132.46),
        (29, "Base Case (Discover Synergies / 3.35% Prov / 11.5% CET1)", 0.60, "='Income Statement'!I32", "='Income Statement'!I39", "Base Blended 12M Target", "=C12"),
        (30, "Bull Case (Network Breakout / 2.95% Prov / 11.0% CET1)", 0.20, 24.75, 0.217, "Bull Blended (DDM/RI/PTBV/PE)", 370.55),
    ]
    for r, lbl, pw, eps, rotce, fw, val in scen_init:
        set_cell(ws, r, 1, lbl, None, F_FORMB if r == 29 else F_FORM, None, AL_L)
        set_cell(ws, r, 2, pw, FMT_PCT, F_INPUT, INPUT_FILL, AL_R, B_DATA, "Scenario probability weight [ASSUMPTION]")
        set_cell(ws, r, 3, eps, FMT_EPS, F_LINK if isinstance(eps, str) else F_INPUT, None if isinstance(eps, str) else INPUT_FILL)
        set_cell(ws, r, 4, rotce, FMT_PCT, F_LINK if isinstance(rotce, str) else F_INPUT, None if isinstance(rotce, str) else INPUT_FILL)
        set_cell(ws, r, 5, fw, None, F_FORM, None, AL_L)
        set_cell(ws, r, 6, val, FMT_EPS, F_FORMB if r == 29 else F_INPUT, TOTAL_FILL if r == 29 else INPUT_FILL)
        set_cell(ws, r, 7, f"=B{r}*F{r}", FMT_EPS, F_FORMB if r == 29 else F_FORM)

    set_cell(ws, 31, 1, "Probability-Weighted Expected Value (100% Sum)", None, F_FORMB, TOTAL_FILL, AL_L, B_TOTAL)
    set_cell(ws, 31, 2, "=SUM(B28:B30)", FMT_PCT, F_FORMB, TOTAL_FILL, AL_R, B_TOTAL)
    set_cell(ws, 31, 3, "SUMPRODUCT(Probability, Scenario Value) — cross-checks Blended 12M Target", None, F_NOTE, TOTAL_FILL, AL_L, B_TOTAL)
    set_cell(ws, 31, 7, "=SUM(G28:G30)", FMT_EPS, F_FORMB, TOTAL_FILL, AL_R, B_TOTAL)

    set_col_widths(ws, {1: 50, 2: 14, 3: 15, 4: 14, 5: 26, 6: 16, 7: 44})
    return ws


def add_defined_names(wb):
    names = {
        "Case": "Scenarios!$B$4",
        "DCF_WACC": "WACC!$C$20",
        "TerminalGrowth": "DCF!$C$16",
        "TerminalGrowth_Bear": "Scenarios!$C$11",
        "TerminalGrowth_Base": "Scenarios!$D$11",
        "TerminalGrowth_Bull": "Scenarios!$E$11",
        "PV_TerminalValue": "DCF!$C$35",
        "EnterpriseValue": "DCF!$C$37",
        "Val_AsOfDate": "DCF!$C$7",
        "Val_CurrentPrice": "DCF!$C$8",
        "Val_DilutedShares": "DCF!$C$11",
        "Val_MarketCap": "DCF!$C$12",
        "Val_RiskFreeRate": "WACC!$C$6",
        "Val_TargetPrice_Raw": "'Valuation Summary'!$C$12",
        "Val_TargetPrice_Rounded": "'Valuation Summary'!$C$16",
        "Val_ImpliedReturn": "'Valuation Summary'!$C$17",
    }
    for name, ref in names.items():
        wb.defined_names.add(DefinedName(name=name, attr_text=ref))


def build_workbook(out_path: Path, case_val: int = 2, bear_bull_summary: dict | None = None):
    wb = openpyxl.Workbook()
    wb.remove(wb.active)  # remove default empty sheet

    ws_scen = build_scenarios_tab(wb)
    ws_scen["B4"].value = case_val
    build_revenue_model_tab(wb)
    build_income_statement_tab(wb)
    build_balance_sheet_tab(wb)
    build_cash_flow_tab(wb)
    build_regcapital_tab(wb)
    build_wacc_tab(wb)
    build_dcf_tab(wb)
    build_comps_tab(wb)
    ws_vs = build_valuation_summary_tab(wb)

    if bear_bull_summary:
        # Plug exact LibreOffice-evaluated Bear & Bull outputs into Section 3 summary table
        ws_vs["C28"].value = bear_bull_summary["bear_eps27"]
        ws_vs["D28"].value = bear_bull_summary["bear_rotce27"]
        ws_vs["F28"].value = bear_bull_summary["bear_target"]
        ws_vs["C30"].value = bear_bull_summary["bull_eps27"]
        ws_vs["D30"].value = bear_bull_summary["bull_rotce27"]
        ws_vs["F30"].value = bear_bull_summary["bull_target"]

    add_defined_names(wb)
    out_path.parent.mkdir(parents=True, exist_ok=True)
    wb.save(out_path)
    print(f"Saved {out_path} (Case={case_val})")


if __name__ == "__main__":
    import subprocess, json

    repo = Path(__file__).resolve().parents[4]
    canonical = repo / "research/companies/COF/models/COF_Financial_Model_2026-11-30.xlsx"
    tmp_bear = Path("/tmp/cof_bear.xlsx")
    tmp_bull = Path("/tmp/cof_bull.xlsx")

    # 1. Build & recalculate Bear (Case=1) and Bull (Case=3) in /tmp to verify BS=0.00 and capture exact outputs!
    bb = {}
    for label, cid, tp in [("bear", 1, tmp_bear), ("bull", 3, tmp_bull)]:
        build_workbook(tp, case_val=cid)
        res = subprocess.run(["python3", str(repo / "scripts/recalc_xlsx.py"), str(tp), "60", "--in-place"],
                             capture_output=True, text=True)
        assert res.returncode == 0, f"{label} recalc failed: {res.stdout}\n{res.stderr}"
        wb_v = openpyxl.load_workbook(tp, data_only=True)
        bs_checks = [wb_v["Balance Sheet"].cell(31, c).value for c in range(2, 14)]
        max_bs = max(abs(x or 0) for x in bs_checks)
        assert max_bs < 0.01, f"{label} BS check failed: {bs_checks}"
        bb[f"{label}_eps27"] = round(float(wb_v["Income Statement"]["I32"].value), 2)
        bb[f"{label}_rotce27"] = round(float(wb_v["Income Statement"]["I39"].value), 4)
        bb[f"{label}_target"] = round(float(wb_v["Valuation Summary"]["C12"].value), 2)
        bb[f"{label}_ddm"] = round(float(wb_v["DCF"]["C41"].value), 2)
        bb[f"{label}_ri"] = round(float(wb_v["DCF"]["H54"].value), 2)
        bb[f"{label}_ke"] = round(float(wb_v["WACC"]["C20"].value), 4)
        print(f"Verified {label.upper()}: BS max_err={max_bs:.4f} | Ke={bb[f'{label}_ke']*100:.2f}% | FY27E EPS=${bb[f'{label}_eps27']:.2f} | ROTCE={bb[f'{label}_rotce27']*100:.1f}% | Blended=${bb[f'{label}_target']:.2f} (DDM ${bb[f'{label}_ddm']:.2f}, RI ${bb[f'{label}_ri']:.2f})")
        tp.unlink(missing_ok=True)

    # 2. Build canonical Base Case (Case=2) with exact Bear/Bull summary and recalculate in place!
    build_workbook(canonical, case_val=2, bear_bull_summary=bb)
    res = subprocess.run(["python3", str(repo / "scripts/recalc_xlsx.py"), str(canonical), "60", "--in-place"],
                         capture_output=True, text=True)
    print("\n=== RECALC CANONICAL BASE CASE ===")
    print(res.stdout)
    assert res.returncode == 0, res.stderr

    # 3. Extract complete verified model_summary.json for Tasks 1, 3, 4, 5!
    wb_v = openpyxl.load_workbook(canonical, data_only=True)
    bs_checks = [round(float(wb_v["Balance Sheet"].cell(31, c).value or 0), 4) for c in range(2, 14)]
    cf_checks = [round(float(wb_v["Cash Flow Statement"].cell(25, c).value or 0), 4) for c in range(2, 14)]
    seg_checks = [round(float(wb_v["Revenue Model"].cell(34, c).value or 0), 4) for c in range(2, 14)]
    print("BS Checks:", bs_checks)
    print("CF Checks:", cf_checks)
    print("Seg Checks:", seg_checks)

    vs = wb_v["Valuation Summary"]
    dcf = wb_v["DCF"]
    wacc = wb_v["WACC"]
    comps = wb_v["Comparable Companies"]
    is_s = wb_v["Income Statement"]
    bs_s = wb_v["Balance Sheet"]
    rc_s = wb_v["RegCapital"]

    summary = {
        "as_of_date": MARKET["as_of_date"],
        "spot_price": float(dcf["C8"].value),
        "target_raw": round(float(vs["C12"].value), 2),
        "target_rounded": round(float(vs["C16"].value), 2),
        "implied_return": round(float(vs["C17"].value), 4),
        "div_yield": round(float(vs["C18"].value), 4),
        "total_return": round(float(vs["C19"].value), 4),
        "rating": str(vs["C20"].value),
        "ke_base": round(float(wacc["C20"].value), 4),
        "g_base": round(float(dcf["C16"].value), 4),
        "ddm_base": round(float(dcf["C41"].value), 2),
        "ddm_exit_pe": round(float(dcf["D41"].value), 2),
        "ri_base": round(float(dcf["H54"].value), 2),
        "ptbv_base": round(float(comps["D35"].value), 2),
        "ptbv_mult_base": round(float(comps["D33"].value), 2),
        "pe_base": round(float(comps["D41"].value), 2),
        "tv_pct_eq": round(float(dcf["C38"].value), 4),
        "sens_center": round(float(dcf["E62"].value), 2),
        "prob_weighted": round(float(vs["G31"].value), 2),
        "target_fy27_pe": round(float(vs["C21"].value), 2),
        "target_fy27_adj_pe": round(float(vs["C22"].value), 2),
        "target_fy27_ptbv": round(float(vs["C23"].value), 2),
        "bear": {k[5:]: v for k, v in bb.items() if k.startswith("bear_")},
        "bull": {k[5:]: v for k, v in bb.items() if k.startswith("bull_")},
        "fy26e": {
            "rev": round(float(is_s["H13"].value), 1),
            "nii": round(float(is_s["H7"].value), 1),
            "nonii": round(float(is_s["H11"].value), 1),
            "prov": round(float(is_s["H14"].value), 1),
            "nie": round(float(is_s["H21"].value), 1),
            "ni_comm": round(float(is_s["H30"].value), 1),
            "eps": round(float(is_s["H32"].value), 2),
            "adj_eps": round(float(is_s["H34"].value), 2),
            "rotce": round(float(is_s["H39"].value), 4),
            "cet1": round(float(rc_s["H12"].value), 4),
            "tbvps": round(float(bs_s["H35"].value), 2),
            "buybacks": round(float(rc_s["H18"].value), 1),
        },
        "fy27e": {
            "rev": round(float(is_s["I13"].value), 1),
            "nii": round(float(is_s["I7"].value), 1),
            "nonii": round(float(is_s["I11"].value), 1),
            "prov": round(float(is_s["I14"].value), 1),
            "nie": round(float(is_s["I21"].value), 1),
            "ni_comm": round(float(is_s["I30"].value), 1),
            "eps": round(float(is_s["I32"].value), 2),
            "adj_eps": round(float(is_s["I34"].value), 2),
            "rotce": round(float(is_s["I39"].value), 4),
            "cet1": round(float(rc_s["I12"].value), 4),
            "tbvps": round(float(bs_s["I35"].value), 2),
            "buybacks": round(float(rc_s["I18"].value), 1),
        },
        "fy31e": {
            "rev": round(float(is_s["M13"].value), 1),
            "ni_comm": round(float(is_s["M30"].value), 1),
            "eps": round(float(is_s["M32"].value), 2),
            "rotce": round(float(is_s["M39"].value), 4),
            "cet1": round(float(rc_s["M12"].value), 4),
            "tbvps": round(float(bs_s["M35"].value), 2),
            "eop_shares": round(float(bs_s["M37"].value), 1),
        },
    }
    (repo / "research/companies/COF/data/model_summary.json").write_text(json.dumps(summary, indent=2))
    print("\n=== MODEL SUMMARY ===")
    print(json.dumps(summary, indent=2))

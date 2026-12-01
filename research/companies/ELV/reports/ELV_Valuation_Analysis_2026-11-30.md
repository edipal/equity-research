# DRAFT — FOR INTERNAL ANALYST REVIEW ONLY (NOT INVESTMENT ADVICE)

**VALUATION ANALYSIS: Elevance Health, Inc. (NYSE: ELV)**  
**Report Date:** 2026-11-30 (Market Close: 2026-11-27)  
**Prepared for Review By:** [ANALYST NAME — REVIEW REQUIRED]  
**Linked Audited Model:** [ELV_Financial_Model_2026-11-30.xlsx](file:///home/antigravity/edipal/equity-research/research/companies/ELV/models/ELV_Financial_Model_2026-11-30.xlsx)

---

## Executive Valuation Summary

| Headline Metric | Value | Source / Basis |
|---|---:|---|
| **Investment Rating** | **BUY** | Standardized Scale: Buy `>= +15.0%`, Hold `-10.0%` to `+15.0%`, Sell `<= -10.0%` |
| **Current Share Price (2026-11-27 Close)** | **\$393.22** | `yfinance` NYSE:ELV close (`2026-11-27`) |
| **52-Week Trading Range (Intraday)** | **\$274.84 – \$450.69** | `yfinance` 52W OHLCV (`2026-11-27`) |
| **12-Month Target Price (Headline Rounded)** | **\$513.00** | Unrounded Blended Target: **\$512.99** (`Valuation Summary!C11:C12`) |
| **Implied 12-Month Price Return** | **+30.5%** | Exact: `+30.46%` (`\$513.00 / \$393.22 - 1`) |
| **Forward Dividend Yield / Implied Total Return** | **1.75% / +32.2%** | FY2026E Dividend \$6.88/sh (`\$1.72/qtr`) → `+32.21%` Total Return |
| **Fully Diluted Shares (TSM)** | **217.37M** | 216.114M basic (Q3 26 10-Q) + 1.100M RSUs + 0.152M ITM options (FY25 10-K Note 15) |
| **Diluted Market Capitalization** | **\$85,473M** | \$393.22 × 217.366M diluted shares (`DCF!C12`) |
| **Total Corporate Gross Debt** | **\$30,757M** | Q3 2026 10-Q (`\$0` ST + `\$375M` Current LT + `\$30,382M` LT Debt) |
| **Parent Company Unrestricted Cash & Investments** | **\$2,416M** | Q3 2026 10-Q Liquidity, p. 51 (strictly excludes \$48,149M regulated float!) |
| **Noncontrolling Interests (NCI) / Preferred** | **\$113M / \$0M** | Q3 2026 10-Q Consolidated Balance Sheet |
| **Current Economic Enterprise Value (Parent-Adj.)** | **\$113,927M** | `Market Cap + Gross Debt + Pref + NCI - Parent Unrestricted Cash` (`DCF!C17`) |
| **WACC / Cost of Equity (Ke) / After-Tax Kd** | **7.85% / 9.06% / 4.47%** | Gross-Cap WACC (`WACC!C28`): Rf 4.934%, Blume β 0.75, ERP 5.50% |
| **Terminal Growth Rate (g) / Exit Multiple** | **2.50% / 10.0x** | Base Case (`Case = 2`); EOY discounting (`t = 5.0` for Terminal Value) |
| **Bear / Base / Bull Scenario Values** | **\$324 / \$513 / \$736** | 20% / 60% / 20% Probability-Weighted Expected Value: **\$519.80** (+32.2%) |

**Core Valuation Thesis:** Elevance Health trades at **12.1x our FY2027E Adjusted Diluted EPS of \$32.43** `[ASSUMPTION]` (13.0x consensus NTM P/E per `yfinance`)—an unwarranted discount to UnitedHealth Group (15.0x), the 8-peer healthcare median (15.5x), and Elevance's own intrinsic cash-generation power. With 2026 marking the cyclical earnings trough (FY2026E BER of 90.2% per reaffirmed Nov 10, 2026 guidance; GAAP EPS \$22.17 vs. `>= \$22.00` guidance; Adjusted EPS \$29.17 vs. `>= \$29.00` guidance), gradual multi-year Medicaid/Medicare Advantage margin recovery (-100 bps BER improvement to 89.2% by FY2030E), Carelon's compounding clinical/pharmacy flywheel, and disciplined share buybacks (~2.6%/year) support **+30.5% upside to \$513.00** with an asymmetric ~5:1 bull/bear skew (+\$343 bull upside vs. -\$69 bear downside).

---

## 1. Critical MCO Valuation Rigor: Parent Unrestricted Cash vs. Regulated Insurance Float

A frequent institutional modeling mistake in managed care valuation—and the exact reason automated market-data aggregators like Yahoo Finance misstate MCO Enterprise Values—is deducting **regulated insurance-subsidiary cash and fixed-maturity investments** from corporate debt:

- At September 30, 2026, Elevance Health held **\$50,565 million** in consolidated cash, cash equivalents, fixed-maturity securities, equity securities, and long-term investments (\$10,348M cash + \$27,498M current fixed-maturity/equity + \$12,719M long-term investments; Q3 2026 Form 10-Q).
- However, **\$48,149 million (95.2%)** of this balance sits inside regulated insurance subsidiaries backing **\$18,438 million of Medical Claims Payable (IBNR)** and mandatory state **NAIC Risk-Based Capital (RBC)** statutory requirements. It is legally restricted from parent distribution without state insurance-commissioner approval.
- Per the Q3 2026 Form 10-Q Liquidity & Capital Resources disclosure (p. 51), **Parent Company Unrestricted Cash, Cash Equivalents & Investments** available for general corporate use (debt service, dividends, buybacks, M&A) was exactly **\$2,416 million** (vs. \$2,572M at December 31, 2025 per FY2025 Form 10-K, p. 63).
- **Consistent Dual-Side Treatment in Our Model:**
  1. **Enterprise-to-Equity Bridge:** We deduct **ONLY \$2,416M** of Parent Unrestricted Cash against **\$30,757M** of Corporate Gross Debt and **\$113M** of NCI, yielding **Parent-Level Net Debt of \$28,341M** and **Current Economic EV of \$113,927M** (vs. Yahoo Finance's distorted \$77,981M).
  2. **DCF Unlevered Free Cash Flow (UFCF):** Because the \$48.15B regulated insurance float is *retained inside the enterprise* rather than deducted from Net Debt, the **Net Investment Income earned on that float** (\$2,194M FY2025A; \$2,506M 9M 2026A; \$3,150M FY2026E normalizing to \$2,950M–\$3,160M `[ASSUMPTION]`) is properly included in **Core Unlevered EBIT**—while simultaneously deducting **\$1,700M–\$2,200M/year of Statutory Float / NAIC RBC Investment Reinvestment** (`Cash Flow Statement` Row 17) required to maintain statutory surplus ratios as premiums grow! Stock-Based Compensation (\$280M–\$340M/year) remains strictly **expensed** inside GAAP Operating Expense and UFCF (never added back).

---

## 2. Weighted Average Cost of Capital (WACC) Build

We calculate WACC on a **3-tranche gross-capitalization (`E + D + P`) basis** (`WACC` tab, excluding NCI which is deducted in the equity bridge):

| WACC Component | Formula / Input | Value | Source & Rationale |
|---|---|---:|---|
| Risk-Free Rate (`Rf`) | US 10Y Treasury Yield (`^TNX`) | **4.93%** | Exact `4.934%` close on `2026-11-30` (`yfinance`) |
| Equity Beta (`β`) | Blume-Adjusted 5Y Monthly Beta | **0.75** | Exact Blume adjustment: `(2/3) × 0.626 + (1/3) × 1.00 = 0.751` `[ASSUMPTION]` |
| Equity Risk Premium (`ERP`) | Institutional US ERP | **5.50%** | Damodaran / Kroll long-term US institutional ERP `[ASSUMPTION]` |
| **Cost of Equity (`Ke`)** | `Rf + β × ERP` | **9.06%** | `4.934% + 0.75 × 5.50% = 9.059%` |
| Pre-Tax Cost of Debt (`Kd`) | 10Y UST + 95 bps A-/Baa2 Spread | **5.88%** | Corroborated by S&P `A-` / Moody's `Baa2` / Fitch `BBB+` & Sept 2025 Notes (`5.00%` 2036, `5.70%` 2055) `[ASSUMPTION]` |
| Marginal Tax Rate (`t`) | US Federal (21%) + Net State (~3%) | **24.00%** | Aligned with 9M 2026 effective tax rate (24.5%) & FY24 (24.5%) `[ASSUMPTION]` |
| **After-Tax Cost of Debt (`Kd(1-t)`)** | `5.884% × (1 - 24.0%)` | **4.47%** | Tax-shielded debt financing cost |
| Market Cap (`E`) / Weight (`We`) | \$85,472.8M / \$116,229.8M | **73.54%** | Diluted Market Cap (`$393.22 × 217.366M` TSM shares) |
| Gross Debt (`D`) / Weight (`Wd`) | \$30,757.0M / \$116,229.8M | **26.46%** | Q3 2026 Corporate Gross Debt (Preferred `P = \$0M`, `0.00%`) |
| **Weighted Average Cost of Capital (WACC)** | `We × Ke + Wd × Kd(1-t)` | **7.85%** | `73.54% × 9.059% + 26.46% × 4.472% = 7.845%` (`DCF_WACC`) |

---

## 3. Discounted Cash Flow (DCF) Valuation — Base Case (`Case = 2`)

### 5-Year Distributable Unlevered Free Cash Flow (UFCF) Schedule (`USD Millions`)

All explicit lines flow via live green cross-sheet links from `Income Statement` and `Cash Flow Statement` (zero duplicated drivers):

| UFCF Line Item (\$M) | FY2026E | FY2027E | FY2028E | FY2029E | FY2030E | 5Y Sum / CAGR |
|---|---:|---:|---:|---:|---:|---:|
| **Total Revenues (GAAP)** | 203,287 | 211,888 | 223,430 | 236,572 | 250,388 | **+5.35% CAGR** |
| Operating Income (GAAP Operating Gain — SBC Expensed) | 5,327 | 7,269 | 8,482 | 9,580 | 10,633 | 41,291 |
| (+) Net Investment Income on Regulated Float | 3,150 | 2,950 | 3,000 | 3,080 | 3,160 | 15,340 |
| (−) Amortization of Other Intangible Assets | (440) | (420) | (400) | (380) | (360) | (2,000) |
| **Core Unlevered EBIT (incl. Float Inv. Income)** | **8,037** | **9,799** | **11,082** | **12,280** | **13,433** | **54,631** |
| (−) Unlevered Cash Taxes (at 24.0% Marginal Rate) | (1,929) | (2,352) | (2,660) | (2,947) | (3,224) | (13,111) |
| **NOPAT (Net Operating Profit After Tax)** | **6,108** | **7,447** | **8,422** | **9,333** | **10,209** | **41,519** |
| (+) Total Depreciation & Amortization | 1,482 | 1,507 | 1,547 | 1,595 | 1,646 | 7,777 |
| (−) Capital Expenditures | (1,122) | (1,171) | (1,213) | (1,285) | (1,361) | (6,152) |
| (+/−) Working Capital & Policy Reserve Cash Flow | 1,798 | 406 | 642 | 803 | 859 | 4,507 |
| (−) Statutory Float / NAIC RBC Investment Retention | (2,200) | (1,800) | (1,750) | (1,700) | (1,700) | (9,150) |
| **Distributable Unlevered Free Cash Flow (UFCF)** | **6,065** | **6,389** | **7,648** | **8,746** | **9,653** | **38,501** |
| *Memo: Core EBITDA (Core EBIT + Total D&A)* | *9,519* | *11,307* | *12,629* | *13,875* | *15,079* | *62,408* |
| Discount Period (EOY Convention, Years) | 1.0 | 2.0 | 3.0 | 4.0 | 5.0 | — |
| Discount Factor (`1 / (1 + 7.85%)^t`) | 0.9273 | 0.8598 | 0.7972 | 0.7392 | 0.6854 | — |
| **Present Value of Explicit UFCF** | **5,624** | **5,493** | **6,097** | **6,465** | **6,617** | **30,296** |

### Terminal Value & Enterprise-to-Equity Bridge (EOY Discounting `t = 5.0`)

| Valuation Bridge Component (\$M, except per-share) | Perpetuity Growth (Primary, `g = 2.50%`) | Exit Multiple (Cross-Check, `10.0x`) |
|---|---:|---:|
| PV of Explicit 5-Year UFCFs (FY2026E–FY2030E) | \$30,296 | \$30,296 |
| Undiscounted Terminal Value (`t = 5.0`) | \$185,093 | \$150,792 |
| **PV of Terminal Value (`EOY t = 5.0`)** | **\$126,869** | **\$103,358** |
| **Implied Enterprise Value** | **\$157,165** | **\$133,654** |
| *Terminal Value % of Implied EV (Diagnostic Disclosure)* | *80.7%* | *77.3%* |
| *Implied Exit Multiple / Implied Perpetuity `g`* | *12.3x FY30E Core EBITDA* | *1.36% Implied `g`* |
| (−) Total Corporate Gross Debt (Q3 2026 10-Q) | (\$30,757) | (\$30,757) |
| (−) Preferred Stock & Noncontrolling Interests | (\$113) | (\$113) |
| (+) Parent Company Unrestricted Cash & Investments (Q3 2026 10-Q) | \$2,416 | \$2,416 |
| **Implied Equity Value** | **\$128,711** | **\$105,200** |
| ÷ Fully Diluted Shares Outstanding (TSM, Millions) | 217.366 | 217.366 |
| **Implied Share Price (\$)** | **\$592.25** | **\$484.02** |
| **Implied Upside vs. \$393.22 Current Price** | **+50.6%** | **+23.1%** |

> **Terminal Value Concentration Disclosure:** Perpetuity Terminal Value represents **80.7% of Implied EV** (above the `50%–70%` mature-company diagnostic benchmark flagged by `validate_dcf.py`). Rather than artificially tuning WACC or `g` to suppress this informational diagnostic, we retain our fundamental `7.85%` WACC and `2.50%` terminal growth rate and note the economic driver explicitly: FY2026E–FY2027E explicit UFCFs are cyclically depressed by peak 90.2% BER, the \$935M CMS notice accrual, and elevated statutory float retention, pushing normalized steady-state earnings power into FY2029E–FY2030E and beyond. Cross-checking via our conservative **10.0x Exit Multiple DCF (\$484.02, implying just 1.36% perpetuity growth)** and **Forward P/E Trading Comps (\$453.98)** balances terminal concentration cleanly.

### Live 5×5 Sensitivity Analyses (`DCF` Tab — Zero What-If Data Tables)

**Table A: Implied Share Price (\$) — WACC vs. Terminal Growth Rate (`g`) [Perpetuity Method]**

| WACC \ Terminal `g` | 2.00% | 2.25% | **2.50% (Base)** | 2.75% | 3.00% |
|---|---:|---:|---:|---:|---:|
| **6.85% (-100 bps)** | \$684.01 | \$722.27 | \$764.94 | \$812.82 | \$866.92 |
| **7.35% (-50 bps)** | \$605.09 | \$635.79 | \$669.66 | \$707.22 | \$749.09 |
| **7.85% (Base WACC)** | \$539.71 | \$564.81 | **[\$592.25]** | \$622.39 | \$655.64 |
| **8.35% (+50 bps)** | \$484.68 | \$505.52 | \$528.13 | \$552.77 | \$579.71 |
| **8.85% (+100 bps)** | \$437.73 | \$455.25 | \$474.15 | \$494.61 | \$516.81 |

**Table B: Implied Share Price (\$) — WACC vs. Terminal Exit EV / Core EBITDA Multiple**

| WACC \ Exit Multiple | 9.0x | 9.5x | **10.0x (Base)** | 10.5x | 11.0x |
|---|---:|---:|---:|---:|---:|
| **6.85% (-100 bps)** | \$460.97 | \$485.88 | \$510.79 | \$535.70 | \$560.61 |
| **7.35% (-50 bps)** | \$448.55 | \$472.89 | \$497.22 | \$521.56 | \$545.89 |
| **7.85% (Base WACC)** | \$436.47 | \$460.24 | **[\$484.02]** | \$507.80 | \$531.57 |
| **8.35% (+50 bps)** | \$424.70 | \$447.93 | \$471.17 | \$494.40 | \$517.63 |
| **8.85% (+100 bps)** | \$413.25 | \$435.95 | \$458.66 | \$481.36 | \$504.07 |

Notice that even at the **harshest sensitivity corner** (`WACC = 8.85%` + `Exit Multiple = 9.0x`), Elevance Health still implies **\$413.25/share (+5.1% above current \$393.22)**—underscoring exceptional intrinsic downside protection!

---

## 4. Comparable Company Analysis (`Comparable Companies` Tab)

Because automated data feeds subtract regulated insurance-subsidiary cash and investments from EV across pure-play MCOs (distorting EV/EBITDA for HUM, CNC, MOH, and ELV), **Forward P/E (NTM / FY2027E Adjusted EPS)** is the primary institutional relative valuation multiple for managed care, supplemented by **Parent-Adjusted Forward EV/Core EBITDA**:

| Statistic (8 Healthcare / 6 Pure-Play MCO Peers) | EBITDA Margin | EV / LTM Rev | EV / LTM EBITDA | NTM Forward P/E | Div. Yield |
|---|---:|---:|---:|---:|---:|
| Maximum | 20.1% | 2.0x | 16.9x | 21.9x | 3.22% |
| 75th Percentile | 4.6% | 0.6x | 15.9x | 19.9x | 2.38% |
| **Median (All 8 Peers: UNH, CI, CVS, HUM, CNC, MOH, HCA, CAH)** | **3.4%** | **0.3x** | **11.4x** | **15.5x** | **1.58%** |
| **Median (6 Pure-Play MCOs: UNH, CI, CVS, HUM, CNC, MOH)** | **3.4%** | **0.3x** | **11.2x** | **13.4x** | **1.58%** |
| 25th Percentile | 1.9% | 0.2x | 8.9x | 11.2x | 0.70% |
| Minimum | 0.8% | 0.1x | 5.2x | 8.2x | 0.00% |
| **Elevance Health (ELV — Parent-Adj. EV / Analyst FY27E P/E)** | **4.7%** | **0.6x** | **12.1x** | **12.1x** | **1.75%** |

*Source: `yfinance` market close `2026-11-27`; ELV from `Comparable Companies` tab Row 22.*

- **Applied Forward P/E Valuation (30% Weight):** Applying **14.0x** (a modest 1.0x discount to UnitedHealth at 15.0x and 1.5x discount to the 8-peer median of 15.5x, reflecting Carelon's smaller scale vs. Optum) to our **FY2027E Adjusted Diluted EPS of \$32.43** implies **\$453.98/share** (Low `12.0x` = **\$389.13**; High `16.0x` = **\$518.83**).
- **Applied Forward EV/Core EBITDA Valuation (10% Weight):** Applying **10.8x** (between HCA at 10.1x and UNH at 12.7x) to **FY2027E Core EBITDA of \$11,307M** less \$28,454M Parent Net Debt+NCI implies **\$430.87/share** (Low `9.5x` = **\$363.25**; High `12.0x` = **\$493.29**).

---

## 5. Blended 12-Month Price Target & Scenario Reconciliation

We assign **60% weight to intrinsic DCF** (40% Perpetuity Growth + 20% Exit Multiple) and **40% weight to relative Trading Comps** (30% Forward P/E + 10% Forward EV/Core EBITDA). Precedent M&A transactions receive **0% weight** as antitrust barriers (e.g., the blocked 2017 Anthem-Cigna transaction) make a strategic takeover of Elevance Health highly unlikely.

| Valuation Methodology | Low (\$) | Base (\$) | High (\$) | Weight | Weighted Base (\$) | Implied Return |
|---|---:|---:|---:|---:|---:|---:|
| DCF — Perpetuity Growth (`7.85%` WACC, `2.50%` `g`, EOY) | \$505.52 | \$592.25 | \$707.22 | 40% | \$236.90 | +50.6% |
| DCF — Exit Multiple (`10.0x` FY30E Core EBITDA, EOY) | \$447.93 | \$484.02 | \$521.56 | 20% | \$96.80 | +23.1% |
| Trading Comps — Forward P/E (`12x / 14x / 16x` FY27E Adj. EPS) | \$389.13 | \$453.98 | \$518.83 | 30% | \$136.19 | +15.5% |
| Trading Comps — Forward EV/Core EBITDA (`9.5x / 10.8x / 12.0x`) | \$363.25 | \$430.87 | \$493.29 | 10% | \$43.09 | +9.6% |
| *52-Week Trading Range (Reference Only)* | *\$274.84* | *\$393.22* | *\$450.69* | *0%* | *\$0.00* | — |
| **Blended 12-Month Target Price (Unrounded)** | **\$444.86** | **\$512.99** | **\$592.22** | **100%** | **\$512.99** | **+30.5%** |
| **Headline 12-Month Target Price (Rounded to \$1)** | **\$445.00** | **\$513.00** | **\$592.00** | **100%** | **\$513.00** | **+30.5% → BUY** |

### Scenario Probability-Weighted Expected Value Cross-Check (Verified Across Live `Case = 1, 2, 3`)

| Scenario | Prob. | FY26E–30E Rev CAGR | FY30E BER | FY30E Adj. EPS | DCF Perp (\$) | Blended Value (\$) | Weighted Contrib. (\$) |
|---|---:|---:|---:|---:|---:|---:|---:|
| **Bear Case (`Case = 1`)** | 20% | +2.39% | 90.1% | \$35.31 | \$323.40 | **\$324.00** | \$64.80 |
| **Base Case (`Case = 2`)** | 60% | +5.35% | 89.2% | \$48.64 | \$592.25 | **\$513.00** | \$307.80 |
| **Bull Case (`Case = 3`)** | 20% | +7.20% | 88.2% | \$65.02 | \$908.80 | **\$736.00** | \$147.20 |
| **Probability-Weighted Expected Value** | **100%** | — | — | — | — | **\$519.80** | **\$519.80 (+32.2%)** |

*Arithmetic verification: `0.20 × \$324.00 + 0.60 × \$513.00 + 0.20 × \$736.00 = \$64.80 + \$307.80 + \$147.20 = \$519.80`, tightly corroborating our **\$513.00** headline target.*

---

## 6. Key Catalysts & Valuation Risks

### Upcoming Catalysts (Next 12–18 Months)
1. **Q4 2026 Earnings & Initial FY2027 Guidance (Late January 2027):** Confirmation of FY2026 Adjusted EPS `>= \$29.00` and formal FY2027 BER improvement (`< 90.0%`) + double-digit Adjusted EPS growth guidance (`\$32.00+`) should drive multiple expansion from 12.1x toward 14.0x.
2. **State Medicaid Actuarial Rate Updates (1H 2027 — Jan 1 & Jul 1 Cycles):** Semiannual state Medicaid capitation renewals embedding 2025–2026 acuity experience will validate the Medicaid margin recovery slope.
3. **2027 Medicare Advantage Bid & CMS Advance Notice (Q1–Q2 2027):** Proof that Elevance's disciplined -15.5% 2026 MA pruning restored MA operating margins to target 3%–5% ranges, enabling selective growth re-entry.
4. **CVS Caremark Contract Renewal / Transition Announcement (1H 2027 ahead of Dec 31, 2027 Expiry):** Clarity on post-2027 CarelonRx fulfillment economics and specialty pharmacy margin expansion.
5. **Dividend Increase & Accelerated Buybacks (Jan 2027 & Ongoing):** Annual dividend step-up (targeting \$1.82/qtr / \$7.28 annual in FY2027E) plus deployment of the \$5.01B remaining buyback authorization.

### Quantified Valuation Risks
- **Bear Case Trigger (-\$69/sh / -17.6% to \$324.00):** OBBBA Medicaid work-requirement attrition + sticky medical cost trend keeping BER trapped above `90.1%` through FY2030E while 2028 CAA PBM reform compresses CarelonRx margins.
- **BER Sensitivity:** Every `+50 bps` permanent BER drag reduces FY2027E Adjusted EPS by ~\$3.05/sh and DCF Perpetuity value by ~\$48/sh `[ASSUMPTION]`.
- **Interest Rate / WACC Sensitivity:** Every `+50 bps` increase in WACC (from `7.85%` to `8.35%`) trims Perpetuity DCF value by ~\$64/sh (to \$528.13) and Exit Multiple DCF value by ~\$13/sh (to \$471.17).

---

*DRAFT — FOR INTERNAL ANALYST REVIEW ONLY (NOT INVESTMENT ADVICE). Analyst Review Sign-Off Required: `[ANALYST NAME — REVIEW REQUIRED]`.*

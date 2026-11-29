DRAFT — FOR INTERNAL ANALYST REVIEW ONLY (NOT INVESTMENT ADVICE)

# VALUATION ANALYSIS: Booking Holdings Inc. (NASDAQ: BKNG)

**Date:** November 28, 2026  
**Prepared for Review By:** [ANALYST NAME — REVIEW REQUIRED]  
**Current Share Price (2026-11-27 Close):** **$150.39** *(Split-adjusted post 25-for-1 forward split effected April 2, 2026)*  
**12-Month Target Price:** **$205.00** *(Implied Price Upside: **+36.3%** | Forward Dividend Yield: **1.12%** | Implied Total Return: **+37.4%**)*  
**Standardized Investment Rating:** **BUY** *(Threshold: Buy `>= +15.0%`, Hold `-10.0%` to `+15.0%`, Sell `<= -10.0%`)*  
**Linked Financial Model:** `research/companies/BKNG/models/BKNG_Financial_Model_2026-11-28.xlsx` *(Verified: 1,357 live formulas, 0 errors, `recalc_xlsx.py` PASS, `validate_dcf.py` PASS)*

---

## 1. Executive Valuation Summary

We initiate coverage of **Booking Holdings Inc. (NASDAQ: BKNG)** with a **BUY** rating and a **12-Month Target Price of $205.00**, implying **+36.3% price upside** (**+37.4% total return** including the $1.68/share annualized cash dividend) from the November 27, 2026 closing price of **$150.39**.

Booking Holdings shares have derated sharply over the past six months—falling ~32% from their 52-week high of $220.81 to trade near 52-week lows ($143.55)—following three overlapping overhangs: (1) a discrete **$1.0 billion pre-tax Q3 2026 charge** ($900 million revenue reduction + $100 million G&A accrual) linked to a U.S. FTC investigation at Priceline; (2) cautious **Q4 2026 room-night growth guidance of 1%–3% YoY** citing the Middle East conflict, elevated airfares, and localized European unrest; and (3) market anxiety regarding **generative AI travel agent disintermediation** (Google AI Mode / UCP launched August–September 2026 and conversational LLM trip planners).

At **$150.39/share** ($112.3 billion diluted market cap; $116.1 billion Enterprise Value), BKNG trades at just **9.5x FY2027E GAAP EBITDA** (`$12,232M` [ASSUMPTION]), **12.2x FY2027E GAAP Diluted EPS** (`$11.63` [ASSUMPTION]), and an extraordinary **~8.5% normalized Levered FCF yield**—multiples typically reserved for structurally impaired, low-margin cyclical businesses rather than the global #1 online travel marketplace boasting a **35%+ GAAP operating margin**, **mid-60% B2C direct mix**, **75% merchant gross bookings**, and **$9.1B+ annual Free Cash Flow** returned aggressively via share buybacks ($9.9B in 9M 2026 alone).

Our **blended 12-month target price of $205.00** (exact unrounded: **$204.77**) weights **60% Intrinsic DCF** (40% Perpetuity Growth at `$221.25/sh` + 20% Exit Multiple cross-check at `$208.92/sh`) and **40% Trading Comparables** (25% NTM EV/EBITDA at `12.5x` = `$189.72/sh` + 15% NTM GAAP P/E at `15.5x` = `$180.33/sh`). Notably, our **probability-weighted scenario expected value** (20% Bear `$139.78` / 60% Base `$204.77` / 20% Bull `$279.62`) computes to **$206.74/share**, independently reinforcing our $205.00 target.

---

## 2. Weighted Average Cost of Capital (WACC)

Following institutional gross-capitalization conventions (`WACC` tab), capital structure weights are computed on a **gross capitalization basis (`E + D + P`)** using diluted equity market value (`$112,308M`) and Q3 2026 carrying-value gross financial debt (`$20,061M`, strictly excluding `$6,450M` operating Deferred Merchant Bookings float and `$515M` ASC 842 operating leases). Non-controlling interest is `$0`.

| WACC Component | Value | Basis / Source |
|---|---:|---|
| Risk-Free Rate (`Rf`) | **4.94%** | U.S. 10-Year Treasury Yield (`^TNX`) close 2026-11-27 (`4.936%`, Yahoo Finance) |
| Equity Beta (`β`) | **1.153** | 5-Year monthly regression vs. S&P 500 (Yahoo Finance, 2026-11-27) |
| Equity Risk Premium (`ERP`) | **5.00%** | Institutional long-term U.S./global ERP `[ASSUMPTION]` |
| **Cost of Equity (`Ke = Rf + β × ERP`)** | **10.71%** | CAPM formula (`4.94% + 1.153 × 5.00%`) |
| Pre-Tax Cost of Debt (`Kd`) | **5.50%** | Anchored to May 2026 5.375% USD 10Y Senior Notes (eff. 5.47%, Q3 10-Q Note 9) & Nov 2026 EUR offering (Form 8-K, 2026-11-13) |
| Marginal Tax Rate (`t`) | **21.50%** | Base Case blended U.S./NL/Pillar Two ETR `[ASSUMPTION]` |
| **After-Tax Cost of Debt (`Kd × (1 - t)`)** | **4.32%** | `5.50% × (1 - 21.50%)` |
| Diluted Equity Market Cap (`E`) | **$112,308M** | `$150.39 × 746.78M` TSM diluted shares (**84.84%** weight) |
| Total Gross Debt (`D`, Sep 30, 2026) | **$20,061M** | Q3 2026 10-Q (`$1,987M` ST + `$18,074M` LT debt; **15.16%** weight) |
| Preferred Stock (`P`) | **$0M** | None outstanding (**0.00%** weight); Total Weights = **100.00%** |
| **Weighted Average Cost of Capital (WACC)** | **9.74%** | `(84.84% × 10.71%) + (15.16% × 4.32%)` |

---

## 3. Discounted Cash Flow (DCF) Analysis

Because the valuation date is **November 28, 2026** (33 days prior to FY2027), our 5-year explicit DCF forecast spans **FY2027E through FY2031E** (`DCF` tab), linked live to our integrated 3-statement model (`Income Statement`, `Cash Flow Statement`, `Balance Sheet`) and governed by the single `Scenarios` `Case` selector. Critically:
- **Stock-Based Compensation (SBC) is treated as a real economic operating expense** (~2.0% of revenue, `$600M–$750M/year`) inside GAAP EBIT and NOPAT—never added back to UFCF.
- **FY2027E UFCF explicitly absorbs the conservative `-$1,000M` cash settlement** of the Q3 2026 Priceline FTC accrual inside operating working capital, reducing intrinsic value by ~$1.28/share rather than ignoring the cash liability.
- **Discounting Conventions:** Explicit annual UFCFs are discounted on a **mid-year basis (`t - 0.5`: `0.5, 1.5, 2.5, 3.5, 4.5`)**; Perpetuity Terminal Value is discounted consistently on a **mid-year basis (`N - 0.5 = 4.5`)**; and the Exit Multiple Terminal Value cross-check is discounted strictly at **end-of-year (`N = 5.0`)**.

### Base Case 5-Year Explicit UFCF Schedule ($M) `[ASSUMPTION]`

| Line Item ($M) | FY2027E | FY2028E | FY2029E | FY2030E | FY2031E | 5Y Total / CAGR |
|---|---:|---:|---:|---:|---:|---:|
| **Total GAAP Revenue** | **$31,620** | **$33,832** | **$36,070** | **$38,318** | **$40,559** | **6.4% CAGR** |
| Operating Income (GAAP EBIT; SBC Expensed) | $10,994 | $11,900 | $12,777 | $13,665 | $14,582 | $63,918 |
| *GAAP Operating Margin (%)* | *34.8%* | *35.2%* | *35.4%* | *35.7%* | *35.9%* | *+118 bps* |
| Less: Cash Taxes on EBIT (21.5% ETR) | ($2,364) | ($2,559) | ($2,747) | ($2,938) | ($3,135) | ($13,742) |
| **NOPAT** | **$8,630** | **$9,342** | **$10,030** | **$10,727** | **$11,447** | **$50,176** |
| Plus: Depreciation & Amortization | $648 | $677 | $703 | $728 | $750 | $3,507 |
| Less: Capital Expenditures (1.2% of Rev) | ($379) | ($406) | ($433) | ($460) | ($487) | ($2,165) |
| Change in Operating Working Capital (incl. FY27 FTC & Float) | $74 | $1,095 | $1,134 | $1,170 | $1,184 | $4,656 |
| **Unlevered Free Cash Flow (UFCF)** | **$8,973** | **$10,707** | **$11,434** | **$12,165** | **$12,894** | **$56,173** |
| *Memo: GAAP EBITDA (for Exit Multiple)* | *$11,642* | *$12,577* | *$13,480* | *$14,393* | *$15,333* | *$67,424* |
| Mid-Year Discount Factor (`9.74% WACC`) | 0.9546x | 0.8699x | 0.7927x | 0.7224x | 0.6583x | — |
| **Present Value of Explicit UFCF** | **$8,565** | **$9,314** | **$9,064** | **$8,788** | **$8,488** | **$44,218** |

### Terminal Value & Enterprise-to-Equity Bridge (Base Case)

| Valuation Bridge Component ($M except per share) | Perpetuity Method (Primary) | Exit Multiple (Cross-Check) | Notes / Disclosure |
|---|---:|---:|---|
| **PV of Explicit 5-Year UFCFs (`FY27E–FY31E`)** | **$44,218** | **$44,218** | Mid-year discounted (`0.5`–`4.5` yrs) |
| Terminal Assumption `[ASSUMPTION]` | `g = 2.75%` | `12.0x` FY31E EBITDA | `g < WACC` & `<= 3.5%`; `12.0x` OTA-anchored |
| Undiscounted Terminal Value | $189,586 | $183,991 | Perp implies `12.36x` EBITDA; Exit implies `g = 2.57%` |
| Discount Period (Years) | 4.5 (Mid-Year) | 5.0 (End-of-Year) | Strictly distinct conventions |
| **Present Value of Terminal Value (PV of TV)** | **$124,807** | **$115,595** | Named range `PV_TerminalValue` |
| **Implied Enterprise Value (EV)** | **$169,025** | **$159,813** | Named range `EnterpriseValue` |
| *Terminal Value % of Enterprise Value (Diagnostic)* | ***73.8%*** | ***72.3%*** | *See TV Concentration Disclosure below* |
| Plus: Unrestricted Cash & ST Investments (Sep 30, 2026) | +$15,814 | +$15,814 | Excludes `$230M` restricted cash (Q3 2026 10-Q) |
| Plus: Long-Term Equity Investments (Sep 30, 2026) | +$435 | +$435 | `$278M` public + `$157M` private equity (Note 5) |
| Less: Total Gross Debt (Sep 30, 2026 Carrying Value) | ($20,061) | ($20,061) | Excludes operating leases & Deferred Merchant Bookings |
| Less: Preferred Stock & Non-Controlling Interest | $0 | $0 | None outstanding |
| **Implied Equity Value** | **$165,213** | **$156,001** | Net Cash Bridge = `-$3,812M` |
| Fully Diluted Shares (TSM, Split-Adjusted) | 746.78M | 746.78M | `743.70M` Basic (Oct 26) + `3.00M` RSU/PSU + `0.08M` Opt TSM |
| **Implied Share Price ($/share)** | **$221.25** | **$208.92** | Converging within 5.6% |
| **Implied Upside vs. Current Price ($150.39)** | **+47.1%** | **+38.9%** | Significant intrinsic margin of safety |

> **Terminal Value Concentration Disclosure:** Perpetuity TV represents **73.8% of Implied EV**—modestly above the 50%–70% mature-company diagnostic benchmark flagged by `validate_dcf.py`. In accordance with institutional valuation standards, we do **not** artificially raise WACC or cut `g` to force TV/EV below 70%. The 73.8% weight reflects two transparent economic drivers: (1) Booking's durable 6.4% revenue compounding and negative-working-capital float mean Year 5 UFCF (`$12.9B`) is 44% larger than Year 1 UFCF (`$9.0B`, which also absorbs the one-time `$1.0B` FTC settlement); and (2) cross-checking via an anchored `12.0x` end-of-year Exit EV/EBITDA multiple yields an independent valuation of **$208.92/share** (`72.3%` TV/EV, implying a conservative `2.57%` perpetuity growth rate). Note also that Booking's subsequent November 9/13, 2026 €3.55B Senior Notes offering is net-debt neutral (cash and debt increase equally).

### Centered 5×5 DCF Sensitivity Matrices (Live `SUMPRODUCT` Formulas)

#### Table A: Implied Share Price ($) — WACC vs. Terminal Growth Rate (`g`) (Perpetuity Method)
| WACC \ Terminal `g` | 1.75% | 2.25% | **2.75% (Base)** | 3.25% | 3.75% |
|---|---:|---:|---:|---:|---:|
| **8.74%** (-100 bps) | $227.96 | $242.16 | $258.74 | $278.34 | $301.88 |
| **9.24%** (-50 bps) | $212.46 | $224.57 | $238.55 | **$254.87** | $274.16 |
| **9.74% (Base)** | $198.90 | $209.33 | **[$221.25]** | $235.01 | $251.07 |
| **10.24%** (+50 bps) | $186.95 | **$196.01** | $206.27 | $218.00 | $231.54 |
| **10.74%** (+100 bps) | $176.33 | $184.25 | $193.16 | $203.27 | $214.82 |

*Core ±50 bps Perpetuity DCF Range: **$196.01 – $221.25 – $254.87**. Notably, even at the most punitive corner of the grid (`10.74%` WACC and `1.75%` terminal growth), Base Case DCF yields `$176.33/share` (+17.2% above current price).*

#### Table B: Implied Share Price ($) — WACC vs. Exit EV/EBITDA Multiple (EOY `N = 5.0`)
| WACC \ Exit Multiple | 10.0x | 11.0x | **12.0x (Base)** | 13.0x | 14.0x |
|---|---:|---:|---:|---:|---:|
| **8.74%** (-100 bps) | $190.53 | $204.03 | $217.54 | $231.04 | $244.55 |
| **9.24%** (-50 bps) | $186.78 | $199.98 | $213.17 | **$226.37** | $239.57 |
| **9.74% (Base)** | $183.12 | $196.02 | **[$208.92]** | $221.82 | $234.72 |
| **10.24%** (+50 bps) | $179.56 | **$192.17** | $204.78 | $217.39 | $230.00 |
| **10.74%** (+100 bps) | $176.08 | $188.41 | $200.74 | $213.07 | $225.40 |

---

## 4. Comparable Company Analysis (Trading Comps)

We benchmark Booking Holdings against **7 public online travel and asset-light global hospitality peers** (`Comparable Companies` tab; market prices as of November 27, 2026; TCOM financials converted from CNY at 6.6449 USD/CNY).

| Company | Ticker | Price ($) | Market Cap ($M) | Enterprise Value ($M) | LTM EBITDA Margin | EV / NTM Rev | EV / NTM EBITDA | NTM P/E |
|---|---|---:|---:|---:|---:|---:|---:|---:|
| Airbnb, Inc. | `ABNB` | $179.16 | $106,912 | $96,837 | 22.6% | 6.0x | 24.9x | 28.2x |
| Expedia Group, Inc. | `EXPE` | $246.62 | $29,243 | $29,365 | 19.3% | 1.7x | 8.4x | 9.9x |
| Trip.com Group Ltd. | `TCOM` | $40.69 | $25,623 | $17,714 | 17.4% | 1.6x | 9.0x | 9.9x |
| MakeMyTrip Limited | `MMYT` | $52.73 | $4,960 | $5,616 | 16.8% | 4.1x | 22.7x | 21.9x |
| Tripadvisor, Inc. | `TRIP` | $7.33 | $864 | $1,046 | 4.3% | 0.7x | 9.3x | 9.4x |
| Hilton Worldwide Holdings | `HLT` | $369.94 | $82,313 | $95,511 | 62.3% | 16.8x | 26.4x | 35.4x |
| Marriott International | `MAR` | $421.01 | $108,412 | $125,637 | 65.2% | 15.2x | 23.1x | 31.2x |
| **Maximum** | — | — | — | — | **65.2%** | **16.8x** | **26.4x** | **35.4x** |
| **75th Percentile** | — | — | — | — | **42.5%** | **10.6x** | **24.0x** | **29.7x** |
| **Median (All 7 Peers)** | — | — | — | — | **19.3%** | **4.1x** | **22.7x** | **21.9x** |
| **25th Percentile** | — | — | — | — | **17.1%** | **1.7x** | **9.2x** | **9.9x** |
| **Minimum** | — | — | — | — | **4.3%** | **0.7x** | **8.4x** | **9.4x** |
| *Pure-Play OTA Median (5 Peers)* | — | — | — | — | *17.4%* | *1.7x* | *9.3x* | *9.9x* |
| **Booking Holdings (Current)** | **`BKNG`** | **$150.39** | **$112,308** | **$116,120** | **37.0%*** | **3.6x** | **9.5x** | **12.2x** |

*\*BKNG LTM EBITDA margin reflects normalized LTM Adjusted EBITDA ($10,748M) / LTM Adjusted Revenue ($29,026M) for clean comparability; NTM metrics use Base Case FY2027E GAAP Revenue ($31,620M), GAAP EBITDA ($11,642M), and GAAP Diluted EPS ($11.63).*

### Multiple Selection & Premium/Discount Rationale `[ASSUMPTION]`
Booking Holdings currently trades at **9.5x NTM EV/EBITDA** and **12.2x NTM P/E**—virtually on top of lower-margin peers Expedia (`8.4x` EV/EBITDA, 19% margin) and Trip.com (`9.0x` EV/EBITDA, 17% margin), and at a staggering **58% discount** to the 7-peer median (`22.7x` EV/EBITDA) and **62% discount** to Airbnb (`24.9x` EV/EBITDA, 23% margin). While we believe Booking merits a meaningful **discount** to asset-light franchisors (`HLT 26.4x`, `MAR 23.1x`) and Airbnb (`24.9x`) due to paid-marketing intensity, EU DMA oversight, and AI top-of-funnel risk, pricing Booking at a 1.1x turn spread over Expedia despite **nearly double the EBITDA margin (37% vs. 19%)** and superior global scale is fundamentally mispriced.
- **Target NTM EV/EBITDA (`10.5x Low / 12.5x Base / 14.5x High`):** Applied to FY2027E GAAP EBITDA (`$11,642M`) less `$3,812M` net debt bridge ÷ `746.78M` shares = **$158.55 – $189.72 – $220.89/share**.
- **Target NTM GAAP P/E (`13.0x Low / 15.5x Base / 18.0x High`):** Applied to FY2027E GAAP Diluted EPS (`$11.63`) = **$151.24 – $180.33 – $209.41/share** (still ~22% below BKNG's 10-year historical average P/E of ~20x).

*(Precedent M&A Transactions: Assigned `0%` weight and omitted from target weighting per `task3-valuation.md`, as Booking Holdings is an ~$112B market-cap acquirer/global leader with no plausible near-term takeover catalyst.)*

---

## 5. Valuation Reconciliation, Football Field & Scenario Cross-Check

### Blended 12-Month Target Price (`Valuation Summary` Tab)

| Valuation Methodology | Low ($/sh) | Base ($/sh) | High ($/sh) | Weight | Weighted Base | Implied Upside |
|---|---:|---:|---:|---:|---:|---:|
| DCF — Perpetuity Growth (`9.74% WACC`, `2.75% g`) | $196.01 | $221.25 | $254.87 | 40% | $88.50 | +47.1% |
| DCF — Exit EV/EBITDA Multiple (`12.0x` EOY) | $192.17 | $208.92 | $226.37 | 20% | $41.78 | +38.9% |
| Trading Comps — NTM EV / GAAP EBITDA (`12.5x`) | $158.55 | $189.72 | $220.89 | 25% | $47.43 | +26.2% |
| Trading Comps — NTM GAAP Diluted P/E (`15.5x`) | $151.24 | $180.33 | $209.41 | 15% | $27.05 | +19.9% |
| *52-Week Trading Range (Reference Only)* | *$143.55* | *$150.39* | *$220.81* | *0%* | *$0.00* | — |
| **Blended 12-Month Target Price** | **$179.16** | **$204.77** | **$233.86** | **100%** | **$204.77** | **+36.2%** |
| **Rounded 12-Month Target Price** | — | **$205.00** | — | — | **Rating: BUY** | **+36.3% (+37.4% TR)** |

### Scenario Probability-Weighted Expected Value Cross-Check `[ASSUMPTION]`

| Scenario | Prob. | FY27E–31E Rev CAGR | FY31E GAAP EBIT Margin | DCF Perp ($/sh) | Blended Target ($/sh) | Weighted Contrib. | Key Scenario Drivers |
|---|---:|---:|---:|---:|---:|---:|---|
| **Bear Case (`Case=1`)** | 20% | 2.8% | 31.0% | $133.26 | $139.78 | $27.96 | AI agent disintermediation (+30 bps/yr marketing inflation), EU recession, DMA/take-rate erosion |
| **Base Case (`Case=2`)** | 60% | 6.4% | 35.9% | $221.25 | $204.77 | $122.86 | Steady 6%–7% revenue compounding, 84% merchant mix, Transformation savings offset AI spend |
| **Bull Case (`Case=3`)** | 20% | 9.7% | 39.6% | $324.12 | $279.62 | $55.92 | Connected Trip >20% mix, native AI monetization boosts direct share, rapid U.S./APAC/B2B gains |
| **Expected Value** | **100%** | — | — | — | — | **$206.74** | **+37.5% vs. $150.39 (Confirms $205 Target)** |

---

## 6. Key Catalysts & Risks to Price Target

### Upcoming 12-Month Catalysts
1. **Q4 2026 Earnings & FY2027 Outlook (Expected February 2027):** Confirmation that Q4 room-night growth (guided 1%–3% YoY) marked a trough tied to temporary October European unrest/Middle East disruption, paired with a healthy mid-single-digit+ FY2027 growth outlook.
2. **Unified B2B Division Launch & Separate Reporting (January 1, 2027):** Consolidation of Booking.com and Agoda B2B operations under a unified unit (announced Q3 2026 call), unlocking investor visibility into high-growth enterprise travel distribution.
3. **Final Priceline FTC Resolution (H1 2027E):** A definitive settlement within or below the $1.0 billion Q3 2026 accrual removes legal tail-risk uncertainty and allows Priceline to reintegrate into B2B initiatives.
4. **Full Run-Rate Transformation Program Savings ($550M Realized Exiting 2026/2027):** Demonstrates structural fixed-cost leverage even while funding elevated GenAI engineering investments.
5. **Aggressive Share Repurchase Execution ($12.4B Remaining Authorization as of Q3 2026):** Buying back ~7%–8% of diluted shares annually at ~12x forward earnings creates powerful EPS compounding (~15%+ FY27E–FY31E EPS CAGR in Base Case).

### Primary Quantified Risks to Target
- **AI Agent Disintermediation / Rising Marketing Intensity:** Every +100 bps permanent increase in Marketing Expense as a `%` of Revenue reduces FY2031E EBIT by ~$406M and Base DCF value by ~$11/share.
- **Prolonged European Macro & Geopolitical Travel Slowdown:** A Bear Case slowdown to 2.8% revenue CAGR with 31% EBIT margins compresses intrinsic value to **$133–$140/share** (-7% to -11% downside).
- **WACC / Rate Sensitivity:** Every +50 bps rise in WACC (from 9.74% to 10.24%) reduces Base Perpetuity DCF by ~`$15/share` (from `$221.25` to `$206.27`).
- **Adverse FTC / EU DMA / Spanish CNMC Rulings:** Final fines exceeding existing accruals ($1.0B FTC + $469M CNMC) or structural restrictions on preferred-partner ranking could compress take rates by 30–50 bps.

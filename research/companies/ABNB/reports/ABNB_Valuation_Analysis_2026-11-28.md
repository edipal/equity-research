DRAFT — FOR INTERNAL ANALYST REVIEW ONLY (NOT INVESTMENT ADVICE)

# VALUATION ANALYSIS: Airbnb, Inc. (NASDAQ: ABNB)

**Date:** November 28, 2026  
**Prepared for Review By:** [ANALYST NAME — REVIEW REQUIRED]  
**Rating:** **SELL** *(Valuation-Driven Call — Wide-Moat Franchise Trading Above SBC-Adjusted Intrinsic Value; Attractive Re-Entry Below $145.00)*  
**Current Share Price (2026-11-27 close):** $179.16 (Yahoo Finance)  
**12-Month Target Price:** **$155.00** (**-13.5%** Implied Total Return)  
**Scenario Target Range:** Bear **$104.00** (-42.0%) | Base **$155.00** (-13.5%) | Bull **$207.00** (+15.5%)  
**Model Reference:** `research/companies/ABNB/models/ABNB_Financial_Model_2026-11-28.xlsx` (9-tab live-formula workbook; verified via `recalc_xlsx.py` and `validate_dcf.py`)

---

## 1. EXECUTIVE VALUATION SUMMARY

We initiate coverage on Airbnb, Inc. (NASDAQ: ABNB) with a standardized **SELL** rating and a **12-month target price of $155.00**, implying **-13.5% downside** from the November 27, 2026 closing price of $179.16 (under our standardized scale: Buy >= +15.0%, Hold -10.0% to +15.0%, Sell <= -10.0%).

Our rating reflects **valuation discipline rather than business quality skepticism**. Airbnb operates one of the widest-moat two-sided marketplaces in global consumer internet—commanding ~90% direct/unpaid traffic, accelerating top-line momentum (Q3 2026 revenue +18.9% YoY to $4.87B; GBV +21.1% YoY to $27.72B), 83.1% GAAP gross margins, $12.59 billion in unrestricted corporate cash & short-term investments, and $14.7 billion in active share repurchase authorization. However, following a **+53.5% 12-month rally** (vs. +7.1% for the S&P 500), ABNB now trades at **31.0x LTM GAAP EV/EBITDA** (23.4x FY2027E GAAP EV/EBITDA) and **27.2x FY2027E GAAP P/E** in a **4.94% 10-Year US Treasury** environment. Crucially, investors relying solely on headline Non-GAAP Adjusted EBITDA (~19.6x LTM) overlook **$1.77 billion of annual Stock-Based Compensation (12.7% of LTM revenue)**—a real economic expense we strictly deduct in GAAP EBIT and DCF Unlevered Free Cash Flow.

Blending our four standalone valuation methodologies—50% Perpetuity Growth DCF ($135.91), 20% Terminal Exit Multiple DCF ($179.05), 15% Trading Comps FY2027E EV/GAAP EBITDA ($169.48), and 15% Trading Comps FY2027E GAAP P/E ($171.30)—yields an unrounded target of **$154.88**, rounding to **$155.00** (matching our 20%/60%/20% Bear/Base/Bull probability-weighted expected value of **$155.00** exactly). We view pullbacks below **$145.00** (approaching our strict SBC-expensed DCF range) as an attractive institutional entry point.

| Valuation Methodology | Low ($/sh) | Base ($/sh) | High ($/sh) | Weight | Weighted Base ($) | Implied Return |
|---|---|---|---|---|---|---|
| **DCF — Perpetuity Growth (Primary, SBC Expensed)** | $125.85 | $135.91 | $148.16 | 50% | $67.96 | -24.1% |
| **DCF — Exit Multiple (18.0x FY31E GAAP EBITDA, EOY)** | $161.54 | $179.05 | $197.30 | 20% | $35.81 | -0.1% |
| **Trading Comps — FY2027E EV / GAAP EBITDA (22.0x)** | $148.62 | $169.48 | $190.35 | 15% | $25.42 | -5.4% |
| **Trading Comps — FY2027E GAAP P/E (26.0x)** | $144.95 | $171.30 | $197.66 | 15% | $25.70 | -4.4% |
| *Trading Comps — FY2027E EV / Revenue (Cross-Check)* | *$149.71* | *$176.36* | *$203.00* | *0%* | *$0.00* | *-1.6%* |
| *52-Week Trading Range (Market Reference)* | *$115.53* | *$179.16* | *$197.87* | *0%* | *$0.00* | *0.0%* |
| **Blended 12-Month Target Price (Unrounded)** | **$139.27** | **$154.88** | **$171.74** | **100%** | **$154.88** | **-13.6%** |
| **Published 12-Month Target Price (Rounded)** | **$139.00** | **$155.00** | **$172.00** | **SELL** | **$155.00** | **-13.5%** |

*Source: Internal draft financial model (`ABNB_Financial_Model_2026-11-28.xlsx`, Valuation Summary tab) as of 2026-11-28. All forward figures `[ASSUMPTION]`.*

---

## 2. WEIGHTED AVERAGE COST OF CAPITAL (WACC) BUILD

We compute WACC strictly on a **gross-capitalization basis (`E + D + P`)**—never net debt—to prevent negative debt weights on Airbnb's net-cash balance sheet. Pass-through customer-held funds ($7,420M at Q3 2026) and ASC 842 operating lease liabilities ($272M at FY25 / ~$250M at Q3 26, whose rent is already expensed in UFCF) are strictly excluded from capital structure weights and enterprise value.

| WACC Component | Symbol | Value | Primary Source / Methodology |
|---|---|---|---|
| Risk-Free Rate (10Y US Treasury) | Rf | 4.94% | Yahoo Finance (`^TNX`) 2026-11-27 close (4.936%) |
| Equity Beta (5Y Monthly vs. S&P 500) | β | 1.22 | 60-month OLS regression (`ABNB` vs. `^GSPC`, Nov 2021–Nov 2026) = 1.216 |
| US Equity Risk Premium | ERP | 4.75% | Institutional implied US ERP benchmark `[ASSUMPTION]` |
| **Cost of Equity (`Rf + β × ERP`)** | **Ke** | **10.74%** | CAPM Cost of Equity |
| Pre-Tax Cost of Debt | Kd | 5.38% | Q3 2026 10-Q Note 7: 5.25% Senior Notes due 2036 effective rate |
| Marginal Corporate Tax Rate | t | 22.00% | 21.0% US Federal + ~1.0% blended state net of federal (FY2025 10-K) |
| **After-Tax Cost of Debt (`Kd × (1 - t)`)** | **Kd(1-t)** | **4.20%** | Tax-shielded debt cost |
| Market Value of Equity (Fully Diluted) | E | $109,632M | $179.16 × 611.92M TSM diluted shares (`97.77%` weight) |
| Total Gross Debt (Principal Face Value) | D | $2,500M | Q3 2026 10-Q Note 7 Senior Notes (`2.23%` weight) |
| Preferred Stock | P | $0M | Q3 2026 10-Q (`0.00%` weight) |
| **Weighted Average Cost of Capital** | **WACC** | **10.59%** | `(97.77% × 10.74%) + (2.23% × 4.20%)` |

---

## 3. DISCOUNTED CASH FLOW (DCF) VALUATION

### Explicit 5-Year Unlevered Free Cash Flow (FY2027E–FY2031E)

Because the valuation date is **November 28, 2026** (one month prior to FY2026 year-end), FY2026E ($14,401M revenue, anchored to 9M 2026 actuals of $11,155M plus Q4 guidance midpoint of $3,250M) serves as the current-year bridge, while the **five full forward years FY2027E–FY2031E** form our explicit DCF projection period (`t = 0.5, 1.5, 2.5, 3.5, 4.5` mid-year convention). Stock-Based Compensation ($1.8B–$2.5B/year) is retained strictly as a real operating expense inside GAAP EBIT and NOPAT.

| DCF Cash Flow Build ($M) `[ASSUMPTION]` | FY2026E (Bridge) | FY2027E (Yr 1) | FY2028E (Yr 2) | FY2029E (Yr 3) | FY2030E (Yr 4) | FY2031E (Yr 5) |
|---|---|---|---|---|---|---|
| **Revenue** | $14,401 | $16,305 | $18,242 | $20,184 | $22,125 | $24,073 |
| **GAAP Operating Income (EBIT — SBC Expensed)** | $3,456 | $4,158 | $4,926 | $5,672 | $6,461 | $7,222 |
| *GAAP EBIT Margin (%)* | *24.0%* | *25.5%* | *27.0%* | *28.1%* | *29.2%* | *30.0%* |
| Less: Cash Taxes on EBIT (18.5% -> 20.0%) | ($536) | ($769) | ($985) | ($1,134) | ($1,292) | ($1,444) |
| **NOPAT (EBIAT)** | **$2,921** | **$3,389** | **$3,940** | **$4,537** | **$5,168** | **$5,777** |
| Plus: Depreciation & Amortization | $86 | $98 | $109 | $121 | $133 | $144 |
| Less: Capital Expenditures (0.7% of Rev) | ($130) | ($114) | ($128) | ($141) | ($155) | ($169) |
| Less: Change in Operating NWC (+ Outflow / - Inflow) | ($58) | ($492) | ($494) | ($508) | ($504) | ($478) |
| **Unlevered Free Cash Flow (UFCF)** | **$2,935** | **$3,865** | **$4,417** | **$5,025** | **$5,650** | **$6,231** |
| *UFCF Margin (% of Revenue)* | *20.4%* | *23.7%* | *24.2%* | *24.9%* | *25.5%* | *25.9%* |
| Mid-Year Discount Period (Years) | Bridge | 0.5 | 1.5 | 2.5 | 3.5 | 4.5 |
| Discount Factor (`WACC = 10.59%`) | — | 0.9509 | 0.8599 | 0.7775 | 0.7031 | 0.6358 |
| **Present Value of Explicit UFCF** | **—** | **$3,675** | **$3,798** | **$3,907** | **$3,973** | **$3,961** |

*Note: Negative ΔNWC generates positive operating cash flow inflows ($478M–$508M/yr) because Airbnb's unearned fees and accrued payables expand faster than prepaids as GBV grows. Pass-through customer-held funds are excluded from NWC.*

### Terminal Value, Full Equity Bridge & TV % of EV Diagnostic Disclosure

| Valuation Bridge Component ($M except per-share) | Perpetuity Growth (Primary, g = 3.00%) | Exit Multiple (Cross-Check, 18.0x FY31E GAAP EBITDA) |
|---|---|---|
| PV of Explicit 5-Year UFCFs (FY2027E–FY2031E) | $19,314 | $19,314 |
| Undiscounted Terminal Value | $84,565 | $132,591 |
| TV Discounting Period (Mid-Year 4.5 vs. Strict EOY 5.0) | 4.5 yrs | 5.0 yrs |
| **PV of Terminal Value** | **$53,763** | **$80,159** |
| **Implied Enterprise Value** | **$73,077** | **$99,473** |
| *Terminal Value % of Enterprise Value (Diagnostic)* | *73.6%* | *80.6%* |
| Less: Total Gross Debt (Principal Face Value) | ($2,500) | ($2,500) |
| Less: Preferred Stock & Non-Controlling Interest | $0 | $0 |
| Plus: Unrestricted Corporate Cash & ST Investments* | $12,590 | $12,590 |
| **Implied Equity Value** | **$83,167** | **$109,563** |
| Divided by: Fully Diluted Shares (TSM, M)** | 611.92M | 611.92M |
| **Implied Share Price ($)** | **$135.91** | **$179.05** |
| **Implied Return vs. Current ($179.16)** | **-24.1%** | **-0.1%** |
| Cross-Check (Implied Exit EV/EBITDA / Implied g) | 11.5x FY31E GAAP EBITDA | 5.63% Implied Terminal g |

*\*Strictly excludes $7,420M pass-through customer-held funds matched 1-for-1 by customer funds payable (Q3 2026 10-Q).*  
*\*\*TSM Diluted Shares = 587.542M Basic (424.580M Class A + 162.962M Class B per Q3 2026 10-Q cover; excl. 9.2M non-economic Class H) + 22.400M Unvested Time-Based RSUs (32.0M RSUs per FY25 10-K Note 12 less 9.6M unearned market-condition CEO performance RSUs per Q3 2026 10-Q Note 11) + 1.978M ITM Option TSM (5.0M options @ $108.28 WAEP) = 611.920M.*

**Terminal Value Diagnostic Disclosure:** At 73.6% of EV under our Perpetuity Growth method, Terminal Value modestly exceeds the 50%–70% mature-company benchmark flagged by `validate_dcf.py`. We intentionally retain our fundamental operating assumptions, WACC (10.59%), and conservative terminal growth rate (3.00%, well below 4.94% Rf) rather than tuning inputs to silence the diagnostic warning. The >70% TV share is economically natural for an asset-light global marketplace compounding revenue at ~10.8% annually with expanding margins (+600 bps GAAP EBIT leverage through FY2031E). Cross-checking via our Exit Multiple method (18.0x FY31E GAAP EBITDA, strictly end-of-year discounted) yields $179.05—demonstrating that today's $179.16 stock price requires Airbnb to sustain an **18.0x GAAP EBITDA multiple five years out** (implying a 5.63% perpetual growth rate at 10.59% WACC), leaving minimal margin of safety if interest rates remain elevated or growth decelerates.

### Live 5×5 DCF Sensitivity Tables (Implied Share Price, $)

**Table A: Perpetuity Growth DCF — WACC vs. Terminal Growth Rate (`g`)**

| WACC \ Terminal `g` | 2.50% | 2.75% | **3.00% (Base)** | 3.25% | 3.50% |
|---|---|---|---|---|---|
| **9.59%** (-100 bps) | $146.30 | $150.11 | $154.21 | $158.63 | $163.42 |
| **10.09%** (-50 bps) | $137.65 | $140.92 | $144.41 | $148.16 | $152.20 |
| **10.59% (Base)** | $130.08 | $132.90 | **$135.91** | $139.13 | $142.56 |
| **11.09%** (+50 bps) | $123.39 | $125.85 | $128.47 | $131.24 | $134.21 |
| **11.59%** (+100 bps) | $117.45 | $119.61 | $121.89 | $124.31 | $126.88 |

**Table B: Exit Multiple DCF — WACC vs. FY2031E Exit EV/GAAP EBITDA Multiple**

| WACC \ Exit Multiple | 14.0x | 16.0x | **18.0x (Base)** | 20.0x | 22.0x |
|---|---|---|---|---|---|
| **9.59%** (-100 bps) | $155.41 | $170.64 | $185.87 | $201.10 | $216.34 |
| **10.09%** (-50 bps) | $152.64 | $167.53 | $182.42 | $197.30 | $212.19 |
| **10.59% (Base)** | $149.94 | $164.49 | **$179.05** | $193.60 | $208.16 |
| **11.09%** (+50 bps) | $147.31 | $161.54 | $175.77 | $190.00 | $204.23 |
| **11.59%** (+100 bps) | $144.74 | $158.66 | $172.57 | $186.49 | $200.40 |

---

## 4. COMPARABLE COMPANY ANALYSIS

We benchmark Airbnb against seven institutional peers spanning **Global OTAs** (`BKNG`, `EXPE`, `TCOM`), **Two-Sided Consumer Marketplaces** (`UBER`), and **Asset-Light Global Hotel Franchisors** (`HLT`, `MAR`, `H`), as of November 27, 2026 market close (Yahoo Finance / SEC Q3 2026 filings; TCOM converted from CNY at 6.6449).

| Company (Ticker) | Market Cap ($M) | Enterprise Value ($M) | NTM Rev Growth | Gross Margin | LTM EBITDA Margin | EV / NTM Rev | EV / LTM EBITDA | EV / NTM EBITDA | NTM P/E | FCF Yield |
|---|---|---|---|---|---|---|---|---|---|---|
| Booking Holdings (`BKNG`) | $111,845 | $116,092 | 12.0% | 87.2% | 35.0% | 3.7x | 11.8x | 10.5x | 12.3x | 8.2% |
| Expedia Group (`EXPE`) | $29,243 | $29,136 | 7.7% | 90.5% | 19.3% | 1.7x | 9.3x | 8.6x | 9.9x | 10.2% |
| Trip.com Group (`TCOM`) | $25,623 | $17,629 | 10.7% | 80.0% | 17.4% | 1.6x | 10.3x | 9.3x | 9.8x | 9.4% |
| Uber Technologies (`UBER`) | $136,052 | $143,721 | 18.4% | 41.4% | 13.9% | 2.1x | 18.4x | 15.5x | 15.2x | 6.6% |
| Hilton Worldwide (`HLT`) | $82,313 | $94,896 | 11.2% | 79.5% | 25.4% | 6.7x | 29.4x | 26.4x | 35.4x | 2.6% |
| Marriott Intl. (`MAR`) | $108,412 | $124,802 | 8.2% | 78.8% | 18.0% | 4.2x | 25.3x | 23.4x | 31.2x | 2.4% |
| Hyatt Hotels (`H`) | $17,545 | $21,480 | 8.2% | 46.2% | 12.8% | 2.8x | 23.6x | 21.8x | 37.8x | 2.8% |
| **Maximum** | — | — | **18.4%** | **90.5%** | **35.0%** | **6.7x** | **29.4x** | **26.4x** | **37.8x** | **10.2%** |
| **75th Percentile** | — | — | **11.6%** | **83.6%** | **22.4%** | **3.9x** | **24.4x** | **22.6x** | **33.3x** | **8.8%** |
| **Peer Median** | — | — | **10.7%** | **79.5%** | **18.0%** | **2.8x** | **18.4x** | **15.5x** | **15.2x** | **6.6%** |
| **25th Percentile** | — | — | **8.2%** | **62.5%** | **15.6%** | **1.9x** | **11.0x** | **9.9x** | **11.1x** | **2.7%** |
| **Minimum** | — | — | **7.7%** | **41.4%** | **12.8%** | **1.6x** | **9.3x** | **8.6x** | **9.8x** | **2.4%** |
| **Airbnb (`ABNB` — GAAP)** | **$109,632** | **$99,542** | **17.0%** | **83.1%** | **23.0%** | **6.1x** | **31.0x** | **23.4x** | **27.2x** | **4.5%** |

*Note: ABNB NTM Rev Growth reflects FY2027E ($16,305M) vs. LTM Q3 2026A ($13,933M). Precedent M&A transactions are excluded (0% weight) as an acquisition of a $110B founder-controlled (80.6% voting power) platform is not a viable catalyst.*

**Relative Multiple Justification:** Airbnb commands a clear structural premium over legacy OTAs (`BKNG` 10.5x NTM EV/EBITDA, `EXPE` 8.6x) due to its ~90% direct-traffic moat, higher top-line growth, and $10.1B net corporate cash fortress, but should trade at a modest discount to asset-light hotel franchisors (`HLT` 26.4x, `MAR` 23.4x) given STR regulatory overhang, higher SBC burden (12.7% of revenue), and dual-class governance risk. Accordingly, we apply **22.0x FY2027E GAAP EV/EBITDA** (`$169.48/sh`; range 19.0x–25.0x = `$148.62–$190.35`) and **26.0x FY2027E GAAP P/E** (`$171.30/sh`; range 22.0x–30.0x = `$144.95–$197.66`). Even at these generous relative multiples near the 75th percentile of peers, ABNB screens modestly overvalued at $179.16.

---

## 5. SCENARIO ANALYSIS & PROBABILITY-WEIGHTED EXPECTED VALUE

| Scenario (`Case`) | Prob. | 5Y Rev CAGR (26-31E) | FY31E GAAP EBIT % | FY31E Adj EBITDA % | Terminal `g` | Blended Target ($) | Weighted Contrib. | vs. $179.16 |
|---|---|---|---|---|---|---|---|---|
| **Bear Case (1)** | 20% | 5.6% | 23.6% | 36.0% | 2.25% | $103.70 | $20.74 | -42.1% |
| **Base Case (2)** | 60% | 10.8% | 30.0% | 41.1% | 3.00% | $154.88 | $92.93 | -13.6% |
| **Bull Case (3)** | 20% | 14.7% | 35.2% | 45.4% | 3.25% | $206.63 | $41.33 | +15.3% |
| **Expected Value** | **100%** | — | — | — | — | **$155.00** | **$155.00** | **-13.5%** |

---

## 6. KEY CATALYSTS & RISKS TO OUR RATING / TARGET PRICE

### Upcoming Catalysts (Next 12 Months)
1. **Q4 2026 / FY2026 Earnings Release (Est. February 10, 2027):** Key test of Q4 revenue guidance ($3.22B–$3.28B, +16%–18%), FY2027 initial revenue/margin outlook, RNPL cancellation trends (~19%), and deployment pace of the new $12.0B buyback.
2. **1H 2027 Native AI Trip-Planning Agent Launch:** Rollout of Airbnb's proprietary multi-modal AI agent led by CTO Ahmad Al-Dahle; strong guest conversion lift could trigger upside re-rating toward our Bull Case ($207).
3. **Amex Travel & Boutique Hotels Scaling (H1–H2 2027):** Evidence that Amex Travel (1M+ listings) and boutique hotel expansion across 60+ cities drive sustained high-margin new-guest acquisition.
4. **Sponsored Listings / Host Advertising Announcement (2027 Potential):** Any formal launch of paid host visibility / ad monetization would represent high-margin incremental take-rate upside not modeled in our Base Case.
5. **EU STR Regulation Enforcement & Spain/Barcelona Litigation Updates (2026–2027):** Ongoing enforcement of national registries in Spain and municipal restrictions across tier-1 European cities.

### Key Upside Risks (To Our SELL Rating)
- **Sustained High-Teens Top-Line Growth:** If Q3 2026's +19% revenue growth proves durable into FY2027E–FY2028E (+15%+ vs. Base +13.2%/+11.9%), our Bull Case ($207, +15.5% upside) becomes the primary trajectory.
- **10-Year Treasury Yield Decline:** A 100 bps drop in WACC (from 10.59% to 9.59%, e.g., if 10Y Treasury falls from 4.94% toward 3.95%) raises Perpetuity DCF value by ~$18–$20/share (from $135.91 to $154.21).
- **Accelerated Sponsored Listings Monetization or SBC Cap:** Introducing a 1%–2% of GBV high-margin ad layer or capping SBC below 10% of revenue would materially lift GAAP EBIT and intrinsic UFCF.

---
*DRAFT — FOR INTERNAL ANALYST REVIEW ONLY (NOT INVESTMENT ADVICE). Prepared November 28, 2026. Analyst sign-off required.*

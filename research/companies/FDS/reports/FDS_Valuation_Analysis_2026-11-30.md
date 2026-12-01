DRAFT — FOR INTERNAL ANALYST REVIEW ONLY (NOT INVESTMENT ADVICE)

# VALUATION ANALYSIS: FactSet Research Systems Inc. (NYSE: FDS | NASDAQ: FDS)

**Report Date:** November 30, 2026 | **Market Close / Valuation Date:** November 27, 2026  
**Prepared for Review By:** `[ANALYST NAME — REVIEW REQUIRED]`  
**Primary Model:** `research/companies/FDS/models/FDS_Financial_Model_2026-11-30.xlsx`

---

## EXECUTIVE VALUATION SUMMARY

| Headline Metric | Value | Notes / Source |
|---|---|---|
| **Investment Rating** | **Buy** | Standardized scale: Buy `>= +15.0%` / Hold `-10%` to `+15%` / Sell `<= -10%` |
| **Current Share Price (2026-11-27)** | **$323.12** | NYSE: FDS Market Close, November 27, 2026 (Yahoo Finance) |
| **12-Month Target Price** | **$402.00** | Rounded from `$402.40` unrounded 50/25/25 blended intrinsic value |
| **Implied 12-Month Price Return** | **+24.4%** | `+25.9%` Total Return including `1.5%` forward dividend yield (`$4.77` FY27E DPS) |
| **52-Week Price Range** | **$185.00 – $348.00** | Intraday 52W range through November 27, 2026 (prior peak `~$490` in FY24–FY25) |
| **Fully Diluted Shares (TSM)** | **35.77M** | `35.257M` basic (FY26 10-K BS) + `0.509M` unvested RSUs/PSUs (`$0` strike; Note 14) |
| **Equity Market Capitalization** | **$11,556.7M** | `$323.12 × 35.766M` fully diluted TSM shares (`$11.56B`) |
| **Total Gross Debt / Cash & ST Inv.** | **$1,370.0M / $265.3M** | Net Debt: `$1,104.7M` (`1.25x` FY26A GAAP EBITDA; FY26 10-K BS) |
| **Current Enterprise Value (EV)** | **$12,661.4M** | Market Cap + Gross Debt (`$1,370.0M`) - Cash & ST Inv. (`$265.3M`); `$0` Pref/NCI |
| **WACC (Gross-Cap 3-Tranche)** | **8.46%** | `4.94%` Rf (`^TNX`) + `0.80` Blume Beta × `5.00%` ERP; `6.09%` Pre-Tax Kd (`4.59%` AT) |
| **Bear / Base / Bull Scenario Range** | **$280.38 / $402.40 / $514.40** | `-13.2%` / `+24.5%` / `+59.2%` (Probability-weighted 20/60/20 EV: `$400.39`) |

**Core Valuation Thesis:** We initiate coverage of FactSet Research Systems Inc. (`NYSE: FDS`) with a **Buy** rating and a **12-month Price Target of `$402.00`** (`+24.4%` upside; `+25.9%` total return). Following a sharp multiple compression from `~$490` highs to an early-2026 trough of `$185.00` driven by generative AI terminal-disruption fears and temporary FY2026 GAAP margin dilution (`-395 bps` to `28.3%` from `$46.2M` restructuring and `$19.5M` CEO onboarding costs), FDS trades at just **`14.4x` LTM EV/EBITDA (`12.7x` FY27E EV/EBITDA)**, **`16.4x` FY27E Adjusted P/E**, and a **`6.1%` FY26A FCF yield (`6.5%` FY27E)** — a steep `~27%` EV/EBITDA discount to the `19.8x` Financial Data & Analytics peer median. Yet Q4 FY2026 results directly refuted the terminal-obsolescence narrative: Organic ASV accelerated to a three-year high of **`+7.0%` YoY (`$2,568.2M`)**, AI solutions ASV **more than doubled YoY**, average renewal contract duration rose **`~30%`**, and annual ASV retention held **`>95%`** (FY2026 Form 10-K; Q4 FY2026 Earnings Release). Even with Stock-Based Compensation strictly expensed in GAAP EBIT and DCF UFCF (zero SBC add-back), conservative End-of-Year (`EOY`) discounting, and a discounted `15.5x–16.0x` peer multiple, FDS offers a compelling `~2.5:1` asymmetric Bull/Bear risk-reward profile.

---

## 1. WEIGHTED AVERAGE COST OF CAPITAL (WACC)

We compute FactSet's WACC using **gross-capitalization weights** (`Market Cap E + Total Gross Debt D + Preferred Stock P`, strictly excluding Net Debt weights) anchored to live November 27, 2026 market inputs and FY2026 Form 10-K balance-sheet carrying values (`WACC` tab):

| WACC Component | Value | Source / Methodology |
|---|---|---|
| Risk-Free Rate (`Rf`) | **4.94%** | Live 10-Year U.S. Treasury Yield (`^TNX`) close on `2026-11-27` (`4.936%`) |
| 5-Year Monthly Raw Equity Beta (`β_raw`) | **0.69** | 59-month OLS regression of `FDS` vs. S&P 500 (`^GSPC`) total return (`0.6939`) |
| Blume-Adjusted Beta (`β_adj`) | **0.80** | `(2/3) × 0.6939 + (1/3) × 1.00 = 0.7959` (standard institutional mean reversion) |
| Equity Risk Premium (`ERP`) | **5.00%** | Standard U.S. mature-market implied ERP `[ASSUMPTION]` |
| **Cost of Equity (`Ke`)** | **8.92%** | `4.936% + 0.7959 × 5.00% = 8.916%` |
| Investment-Grade Credit Spread | **1.15%** | Moody's `Baa3` Stable (Sept 2025) / Fitch `BBB+` Stable (Apr 2026) 5–10Y IG spread |
| Pre-Tax Marginal Cost of Debt (`Kd`) | **6.09%** | `4.936% + 1.15% = 6.086%` (reflects March 2027 `$500M` Senior Notes refinancing yield) |
| Marginal Corporate Tax Rate | **24.70%** | `21.0%` U.S. federal statutory + `3.7%` state/local net of federal benefit (FY26 10-K Note 8) |
| **After-Tax Cost of Debt (`Kd_at`)** | **4.58%** | `6.086% × (1 - 24.70%) = 4.583%` |
| Equity Market Cap (`E`) / Weight | **$11,556.7M / 89.40%** | `35.766M` TSM diluted shares × `$323.12` |
| Total Gross Debt (`D`) / Weight | **$1,370.0M / 10.60%** | FY26 10-K BS carrying debt (`$499.4M` current + `$870.6M` LT; `$1,375M` principal) |
| Preferred Stock (`P`) / Weight | **$0.0M / 0.00%** | Zero preferred stock issued (FY26 10-K BS) |
| **Weighted Average Cost of Capital (WACC)** | **8.46%** | `(89.40% × 8.916%) + (10.60% × 4.583%) = 8.457%` (`Weights Sum = 100.00%`) |

---

## 2. DISCOUNTED CASH FLOW (DCF) VALUATION

### Operating Forecast & Unlevered Free Cash Flow (`FY2027E–FY2031E`) `[ASSUMPTION]`
Our Base Case (`Case = 2`) anchors FY2027E directly to FactSet's November 10, 2026 Investor Day reaffirmed guidance (`$2,614.9M` revenue vs. `$2,600M–$2,625M` guidance; `31.6%` GAAP operating margin vs. `31.0%–32.0%` guidance; `35.0%` Adjusted operating margin vs. `34.75%–35.25%` guidance) and compounds revenue at **`5.9%` CAGR (`FY26A–FY31E`)**, matching management's `~6%` medium-term organic growth algorithm. Critically, **Stock-Based Compensation (`$81M–$92M/yr`, `2.8%–3.1%` of revenue) is strictly expensed inside GAAP EBIT and NOPAT with zero add-back to UFCF**, representing an economically rigorous treatment of employee equity dilution. All explicit cash flows and terminal values are discounted using **strict End-of-Year (`EOY`) discounting (`t = 1.0, 2.0, 3.0, 4.0, 5.0`)**:

| DCF UFCF Build ($M) | FY2026A | FY2027E | FY2028E | FY2029E | FY2030E | FY2031E |
|---|---|---|---|---|---|---|
| **Total Revenue** | **$2,476.3** | **$2,614.9** | **$2,772.2** | **$2,944.6** | **$3,122.0** | **$3,303.0** |
| *YoY Revenue Growth (%)* | *6.7%* | *5.6%* | *6.0%* | *6.2%* | *6.0%* | *5.8%* |
| **GAAP Operating Income (EBIT)** *(SBC Expensed)* | **$700.0** | **$826.3** | **$898.2** | **$977.6** | **$1,052.1** | **$1,126.3** |
| *GAAP EBIT Margin (%)* | *28.3%* | *31.6%* | *32.4%* | *33.2%* | *33.7%* | *34.1%* |
| Less: Cash Taxes on EBIT *(19.5% FY27E -> 19.0%)* | $(125.2) | $(161.1) | $(170.7) | $(185.7) | $(199.9) | $(214.0) |
| **NOPAT (EBIAT)** | **$574.7** | **$665.2** | **$727.5** | **$791.9** | **$852.2** | **$912.3** |
| (+) Depreciation & Amortization | $180.8 | $172.6 | $169.1 | $164.9 | $165.5 | $168.5 |
| (-) Capital Expenditures *(PP&E + Cap. Software)* | $(114.7) | $(120.3) | $(124.7) | $(129.6) | $(134.2) | $(138.7) |
| (+/-) Working Capital Cash Impact (`-ΔNWC`) | $34.4 | $(10.1) | $7.0 | $7.6 | $11.6 | $11.3 |
| **Unlevered Free Cash Flow (UFCF)** | **$675.2** | **$707.4** | **$778.9** | **$834.8** | **$895.1** | **$953.4** |
| *UFCF Margin (% of Revenue)* | *27.3%* | *27.1%* | *28.1%* | *28.4%* | *28.7%* | *28.9%* |
| *Memo: GAAP Operating EBITDA (EBIT + D&A)* | *$880.8* | *$998.9* | *$1,067.3* | *$1,142.5* | *$1,217.6* | *$1,294.8* |
| Discount Factor (`1 / (1 + 8.46%)^t`, EOY) | N/A | 0.9220 | 0.8501 | 0.7838 | 0.7227 | 0.6664 |
| **Present Value of Explicit UFCF ($M)** | **N/A** | **$652.2** | **$662.1** | **$654.4** | **$646.9** | **$635.3** |

### Terminal Value, Enterprise-to-Equity Bridge & TV% Diagnostic Disclosure

| Valuation Bridge Component ($M except per-share) | Perpetuity Growth (50% Wt) | Exit Multiple (25% Wt) | Basis / Notes |
|---|---|---|---|
| **PV of Explicit UFCFs (FY2027E–FY2031E)** | **$3,250.9** | **$3,250.9** | 5-year EOY discounted operating cash flows |
| Terminal Parameter `[ASSUMPTION]` | `g = 2.75%` | `15.5x` FY31E EBITDA | `g < WACC` (`8.46%`) & `<= 3.5%`; `15.5x` vs `19.8x` peers |
| Undiscounted Terminal Value (FY2031E) | $17,166.2 | $20,069.1 | Gordon Growth vs. FY31E GAAP EBITDA (`$1,294.8M`) × `15.5x` |
| Terminal Discount Factor (`EOY t = 5.0`) | 0.6664 | 0.6664 | Strict End-of-Year `(1 + WACC)^5` |
| **PV of Terminal Value** | **$11,439.3** | **$13,373.7** | |
| **Implied Enterprise Value (EV)** | **$14,690.2** | **$16,624.6** | |
| *PV of Terminal Value as % of EV* | *77.9%* | *80.4%* | *Diagnostic disclosure (see note below)* |
| *Cross-Check: Implied Exit Multiple / Implied g* | *13.3x FY31E EBITDA* | *3.54% implied g* | *Conservative Perpetuity implied multiple vs. peers* |
| (-) Total Gross Debt | $(1,370.0) | $(1,370.0) | FY26 BS carrying debt (excl. ASC 842 operating leases) |
| (-) Preferred Stock & Non-Controlling Interest | $0.0 | $0.0 | None per FY26 10-K |
| (+) Cash, Equivalents & Short-Term Investments | $265.3 | $265.3 | `$233.3M` Cash + `$32.0M` ST Investments |
| **Implied Equity Value** | **$13,585.5** | **$15,519.9** | |
| Fully Diluted Common Shares (TSM, M) | 35.77 | 35.77 | `35.257M` basic + `0.509M` RSUs/PSUs (options OTM at WAEP `$340.43`) |
| **Implied Intrinsic Share Price ($/sh)** | **$379.84** | **$433.93** | |
| **Implied Upside vs. Current (`$323.12`)** | **+17.6%** | **+34.3%** | |

*Terminal Value Concentration Diagnostic Disclosure:* In our Base Case Perpetuity DCF, PV of Terminal Value equals **`77.9%`** of Enterprise Value (`80.4%` in Exit Multiple DCF), exceeding the `50%–70%` mature-company diagnostic benchmark flagged by `validate_dcf.py`. We intentionally retain our fundamental WACC (`8.46%`) and perpetuity growth (`2.75%`) assumptions rather than artificially tuning inputs to suppress this diagnostic warning. Elevated terminal value share is economically structural for high-retention (`>95%` ASV retention), capital-light subscription data franchises with 47 consecutive years of revenue growth and multi-decade asset longevity (e.g., CUSIP's 36-year useful life). Cross-checking the Perpetuity TV reveals an implied terminal exit multiple of only **`13.3x` FY31E GAAP EBITDA** — well below both FactSet's own historical average and the `19.8x` peer median — confirming that our Perpetuity DCF is conservative rather than aggressive.

### Live-Formula 5×5 DCF Sensitivity Tables (`DCF` Tab)

**Table A: Perpetuity Growth DCF — WACC vs. Terminal Growth Rate (`$/share`)**

| WACC \ Terminal `g` | 2.25% | 2.50% | **2.75% (Base)** | 3.00% | 3.25% |
|---|---|---|---|---|---|
| **7.46%** (-100 bps) | $427.95 | $447.31 | $468.74 | $492.57 | $519.23 |
| **7.96%** (-50 bps) | $386.99 | $402.75 | $420.02 | $439.03 | $460.06 |
| **8.46% (Base)** | $352.65 | $365.67 | **[$379.84]** | $395.31 | $412.27 |
| **8.96%** (+50 bps) | $323.43 | $334.35 | $346.15 | $358.94 | $372.86 |
| **9.46%** (+100 bps) | $298.29 | $307.55 | $317.50 | $328.22 | $339.81 |

**Table B: Exit Multiple DCF — WACC vs. Terminal Exit EV/EBITDA (`$/share`)**

| WACC \ Exit Multiple | 12.5x | 14.0x | **15.5x (Base)** | 17.0x | 18.5x |
|---|---|---|---|---|---|
| **7.46%** (-100 bps) | $378.41 | $416.31 | $454.21 | $492.11 | $530.01 |
| **7.96%** (-50 bps) | $369.87 | $406.90 | $443.93 | $480.96 | $518.00 |
| **8.46% (Base)** | $361.56 | $397.74 | **[$433.93]** | $470.11 | $506.30 |
| **8.96%** (+50 bps) | $353.46 | $388.83 | $424.19 | $459.55 | $494.92 |
| **9.46%** (+100 bps) | $345.58 | $380.15 | $414.71 | $449.27 | $483.83 |

---

## 3. COMPARABLE COMPANY ANALYSIS (`Comparable Companies` Tab)

We benchmark FactSet against **10 premier publicly traded Financial Data, Analytics, and Market Infrastructure peers** (market data via Yahoo Finance as of November 27, 2026; `LSEG.L` converted to USD at spot GBP/USD `1.3045`):

| Company | Ticker | Market Cap ($M) | EV ($M) | Rev Growth | LTM EBITDA Margin | EV / LTM Rev | EV / NTM Rev | EV / LTM EBITDA | Fwd P/E (NTM) | FCF Yield |
|---|---|---|---|---|---|---|---|---|---|---|
| S&P Global Inc. | `SPGI` | $133,948 | $150,324 | 7.1% | 51.6% | 9.2x | 9.6x | 17.9x | 22.9x | 4.6% |
| Moody's Corporation | `MCO` | $83,226 | $90,274 | 1.3% | 49.5% | 11.0x | 10.3x | 22.3x | 26.0x | 3.0% |
| MSCI Inc. | `MSCI` | $45,630 | $52,208 | 11.8% | 58.8% | 15.2x | 13.6x | 25.9x | 28.5x | 3.1% |
| London Stock Exchange Group | `LSEG.L` | $65,560 | $83,496 | 7.1% | 32.5% | 6.6x | 6.0x | 20.4x | 19.2x | 3.2% |
| Thomson Reuters Corp. | `TRI` | $46,718 | $51,045 | 10.8% | 29.4% | 6.4x | 6.1x | 21.7x | 23.0x | 2.9% |
| Morningstar, Inc. | `MORN` | $8,614 | $10,034 | 8.7% | 27.4% | 3.8x | 3.5x | 13.9x | 15.5x | 4.9% |
| Verisk Analytics, Inc. | `VRSK` | $26,076 | $30,215 | 5.2% | 48.4% | 9.5x | 8.8x | 19.7x | 23.3x | 4.2% |
| SS&C Technologies Holdings | `SSNC` | $18,478 | $25,660 | 8.1% | 32.2% | 3.8x | 3.6x | 11.9x | 10.2x | 7.9% |
| Intercontinental Exchange | `ICE` | $99,566 | $122,882 | 15.0% | 64.2% | 11.3x | 10.5x | 17.6x | 19.9x | 0.0% |
| Nasdaq, Inc. | `NDAQ` | $60,702 | $69,486 | 13.4% | 60.3% | 12.0x | 10.8x | 19.9x | 23.0x | 2.9% |
| **Maximum** | | — | — | **15.0%** | **64.2%** | **15.2x** | **13.6x** | **25.9x** | **28.5x** | **7.9%** |
| **75th Percentile** | | — | — | **11.6%** | **57.0%** | **11.2x** | **10.4x** | **21.3x** | **23.3x** | **4.5%** |
| **Peer Median** | | — | — | **8.4%** | **49.0%** | **9.4x** | **9.2x** | **19.8x** | **22.9x** | **3.1%** |
| **25th Percentile** | | — | — | **7.1%** | **32.3%** | **6.4x** | **6.0x** | **17.6x** | **19.3x** | **2.9%** |
| **Minimum** | | — | — | **1.3%** | **27.4%** | **3.8x** | **3.5x** | **11.9x** | **10.2x** | **0.0%** |
| **FactSet Research Systems (Model)** | **`FDS`** | **$11,557** | **$12,661** | **6.7%** | **35.6%** | **5.1x** | **4.8x** | **14.4x** | **16.4x** | **6.1%** |

**Relative Valuation Assessment & Multiple Selection:** FactSet trades at **`14.4x` LTM EV/GAAP EBITDA (`12.7x` FY27E)** and **`16.4x` FY27E Adjusted P/E**, representing a **`-27%` EV/EBITDA discount** and **`-28%` Forward P/E discount** to the peer median (`19.8x` EV/EBITDA / `22.9x` Fwd P/E), while generating **double the peer median FCF yield (`6.1%` vs. `3.1%`)**. A modest structural discount relative to high-margin proprietary-IP peers (`SPGI`, `MCO`, `MSCI`, `ICE`) is warranted given FactSet's smaller scale (`$2.48B` rev) and `~36%–38%` EBITDA margin vs. the `49.0%` peer median. However, FactSet's `>95%` ASV retention, `38.2%` FY27E EBITDA margin, and CUSIP monopoly merit a valuation above lower-margin peers `MORN` (`27.4%` margin, `13.9x`) and `SSNC` (`32.2%` margin, `11.9x`). Applying a disciplined **`16.0x` Base FY27E EV/EBITDA multiple** (`13.5x` Low / `18.5x` High — still a `~19%` discount to peer median and below the 25th quartile `17.6x`!) to FY27E GAAP EBITDA (`$998.9M`) implies **`$415.97/share`** (`$346.15` Low – `$485.79` High).

---

## 4. BLENDED VALUATION SUMMARY & SCENARIO RECONCILIATION

We weight our three standalone methodologies **50% DCF Perpetuity Growth / 25% DCF Exit Multiple / 25% Trading Comps** (assigning `0%` weight to M&A precedent transactions, as a near-term takeout of FactSet is not part of our standalone thesis):

| Valuation Methodology | Low ($/sh) | Base ($/sh) | High ($/sh) | Weight | Weighted Base | Implied vs. `$323.12` |
|---|---|---|---|---|---|---|
| DCF — Perpetuity Growth (`EOY`, `8.46%` WACC / `2.75%` `g`) | $334.35 | **$379.84** | $439.03 | 50% | $189.92 | +17.6% |
| DCF — Terminal Exit Multiple (`EOY`, `15.5x` FY31E EBITDA) | $388.83 | **$433.93** | $480.96 | 25% | $108.48 | +34.3% |
| Financial Data & Analytics Comps (`13.5x / 16.0x / 18.5x` FY27E) | $346.15 | **$415.97** | $485.79 | 25% | $103.99 | +28.7% |
| **Blended 12-Month Intrinsic Value (50% / 25% / 25%)** | **$350.92** | **$402.40** | **$461.20** | **100%** | **$402.40** | **+24.5%** |
| **Headline 12-Month Target Price (Rounded to $1)** | | **$402.00** | | | **$402.00** | **+24.4% -> BUY** |

### Bear / Base / Bull Probability-Weighted Cross-Check

| Scenario | Probability | FY26–31E Rev CAGR | FY31E GAAP EBIT Margin | Terminal `g` / Exit Mult | Implied Target ($/sh) | Weighted Contrib. | vs. Current |
|---|---|---|---|---|---|---|---|
| **Bear Case** (`Case = 1`) | 20% | 3.0% | 29.5% | `2.00%` / `13.0x` | **$280.38** | $56.08 | -13.2% |
| **Base Case** (`Case = 2`) | 60% | 5.9% | 34.1% | `2.75%` / `15.5x` | **$402.40** | $241.44 | +24.5% |
| **Bull Case** (`Case = 3`) | 20% | 7.5% | 37.2% | `3.25%` / `18.0x` | **$514.40** | $102.88 | +59.2% |
| **Probability-Weighted Expected Value** | **100%** | **5.6%** | **33.8%** | — | **$400.39** | **$400.39** | **+23.9%** |

The probability-weighted expected value (`$400.39`) aligns tightly with our `$402.00` blended 12-month target and reveals a highly favorable **`~2.5:1` Bull-to-Bear upside/downside ratio** (`+$191/sh` Bull upside vs. `-$43/sh` Bear downside).

---

## 5. KEY CATALYSTS & RISKS TO TARGET PRICE

### Upcoming 12-Month Catalysts
1. **Q1 FY2027 Earnings Release (Late December 2026):** First quarterly proof point against FY2027 guidance (`5.0%–6.5%` Organic ASV growth, `31.0%–32.0%` GAAP operating margin) — confirming post-restructuring GAAP margin rebound (`+300+ bps` YoY) and continued AI/MCP commercial traction.
2. **March 1, 2027 `$500M` Senior Notes Refinancing Execution:** Clean refinancing/partial retirement using FactSet's newly upsized `$1.5B` credit facility removes near-term balance sheet overhang and clarifies FY2027–FY2028 net interest run-rate.
3. **New Share Repurchase Authorization Reload (Mid-FY2027):** With `$356.0M` remaining under the December 2025 authorization as of August 31, 2026 and `$745.7M` FY2027E FCF generation, a fresh `$500M–$750M` buyback authorization should reinforce EPS compounding (`~3%–4%` annual share-count reduction).
4. **Enterprise AI & Consumption Pricing Proof Points (FY2027 Quarterly Prints):** Disclosing growing multi-year platform contract duration, rising AI ASV contribution, and LiquidityBook OMS cross-sell wins should catalyze multiple re-rating from `14.4x` toward `16.0x+` EV/EBITDA.

### Quantified Risks to Target Price
- **AI Seat Compression (`-$43/sh` Bear Case):** If Organic ASV decelerates to `2.5%–3.5%` and GAAP margins stagnate below `30%`, FDS compresses to `13.0x–13.5x` EBITDA (`~$280/sh`).
- **Higher-for-Longer Rates (`-$34/sh` per `+50 bps` WACC):** Every `+50 bps` rise in 10Y Treasury yields (`^TNX`) lowers Perpetuity DCF value by `~$34/share`.
- **Execution Friction Under New Leadership / ABA CUSIP Renegotiation:** Any stall in enterprise renewals or adverse regulatory challenge to CUSIP licensing would threaten FactSet's moat and terminal multiple.

---

*DRAFT — FOR INTERNAL ANALYST REVIEW ONLY (NOT INVESTMENT ADVICE). All figures reconcile directly to `research/companies/FDS/models/FDS_Financial_Model_2026-11-30.xlsx` (recalculated via LibreOffice, zero errors, `validate_dcf.py` PASS).*

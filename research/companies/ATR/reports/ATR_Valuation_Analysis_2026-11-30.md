> **DRAFT — FOR INTERNAL ANALYST REVIEW ONLY (NOT INVESTMENT ADVICE)**  
> **VALUATION ANALYSIS: AptarGroup, Inc. (NYSE: ATR | SEC CIK: 0000896622)**  
> **Report Date:** 2026-11-30 | **Market Close Date:** 2026-11-27  
> **Prepared for Review By:** [ANALYST NAME — REVIEW REQUIRED]  
> **Rating:** HOLD | **Current Price:** $146.35 | **12-Month Price Target:** $162.00 (+10.7% Price Return; +12.1% Total Return)

---

## Executive Valuation Summary

We initiate coverage on **AptarGroup, Inc. (`NYSE: ATR`)** with a **HOLD** rating and a **12-month Price Target of $162.00** (unrounded blended valuation: **$161.96**), representing **+10.7% implied price upside** from the November 27, 2026 closing price of **$146.35** (and **+12.1% total return** including Aptar's $2.00 annualized cash dividend, yielding 1.37%). Under our standardized rating framework (**BUY >= +15.0%**, **HOLD -10.0% to +15.0%**, **SELL <= -10.0%**), Aptar's risk/reward is balanced following a +31.9% rally off its 52-week low ($110.95) to within 1.5% of its 52-week high ($148.63).

All calculations link directly to our LibreOffice-recalculated, formula-audited 9-tab workbook (`research/companies/ATR/models/ATR_Financial_Model_2026-11-30.xlsx`; 1,596 live formulas, 0 errors, `validate_dcf.py` PASS, BS check = $0.00 across Bear/Base/Bull).

### Multi-Methodology Valuation Summary & Football Field

| Valuation Methodology | Low ($/sh) | Base ($/sh) | High ($/sh) | Weight | Weighted Base | Implied Return (Base) | Range Basis `[ASSUMPTION]` |
|---|---:|---:|---:|---:|---:|---:|---|
| **DCF — Perpetuity Growth (EOY, t = 5.0)** | $121.69 | $145.00 | $178.65 | 35.0% | $50.75 | -0.9% | WACC 7.98% (±50bps), g 2.50% (±50bps) |
| **DCF — Exit Multiple (EOY, t = 5.0)** | $155.21 | $170.79 | $187.04 | 25.0% | $42.70 | +16.7% | WACC 7.98% (±50bps), 13.0x FY30E EBITDA (±1.0x) |
| **Sum-of-the-Parts (FY2027E Segment EBITDA)** | $157.28 | $178.23 | $204.54 | 25.0% | $44.56 | +21.8% | Pharma 14.0–17.5x; Beauty 7.5–9.5x; Closures 8.0–10.0x |
| **Hybrid Trading Comps (FY2027E EBITDA)** | $142.61 | $159.73 | $177.64 | 15.0% | $23.96 | +9.1% | 11.1x (10-Peer Med) / 12.25x (Hybrid) / 13.5x (Pharma Med) |
| *52-Week Trading Range (Reference Only)* | *$110.95* | *$146.35* | *$148.63* | *0.0%* | *$0.00* | *0.0%* | *NYSE: ATR close as of 2026-11-27* |
| **Blended 12-Month Target (Unrounded)** | **$142.10** | **$161.96** | **$187.07** | **100.0%** | **$161.96** | **+10.7%** | **Probability-Weighted Cross-Check: $160.92** |
| **Official 12-Month Price Target (Rounded)** | — | **$162.00** | — | — | — | **+10.7%** | **Rating: HOLD (+12.1% Total Return w/ 1.37% Div Yield)** |

*Source: `ATR_Financial_Model_2026-11-30.xlsx` (`Valuation Summary` tab); market data via `yfinance` as of 2026-11-27.*

---

## 1. Capital Structure, Diluted Share Count & Enterprise Value Bridge

To ensure strict apples-to-apples comparability across DCF, SOTP, and Comparable Companies, we construct Aptar's diluted share count via the **Treasury Stock Method (TSM)** separating unvested RSUs/PSUs ($0 strike, 100% dilutive) from in-the-money stock options, and build a complete Enterprise-to-Equity bridge from the Q3 2026 Form 10-Q (as of September 30, 2026; filed 2026-10-30). Operating lease liabilities ($42.9M non-current + current portion) are explicitly excluded from debt per ASC 842 standards because operating lease rent ($22.7M in FY2025) is already expensed inside GAAP EBIT and UFCF.

| Capitalization & Valuation Bridge Component | Value | Units | Primary Source & Provenance |
|---|---:|---|---|
| **Current Share Price (NYSE: ATR)** | **$146.35** | $/share | `yfinance` close 2026-11-27 (52W: $110.95 – $148.63) |
| Basic Shares Outstanding | 63.389 | M shares | Q3 2026 Form 10-Q cover (63,388,980 as of Oct 26, 2026) |
| (+) Unvested RSUs & PSUs ($0 Strike) | 0.668 | M shares | Q3 2026 Form 10-Q Note 11 (248,455 time + 419,516 perf) |
| (+) Net Dilutive Stock Options (TSM) | 0.368 | M shares | 1,583,875 options @ $112.39 WAEP (`1.584 - 1.584*112.39/146.35`) |
| **Fully Diluted Shares Outstanding (TSM)** | **64.424** | **M shares** | Matches Q3 2026 weighted-avg diluted shares (64.15M) within 0.4% |
| **Equity Market Capitalization (E)** | **$9,428.5** | **$M** | `$146.35 × 64.424M` (Basic Mkt Cap = $9,277.0M) |
| (+) Total Gross Debt (ex. Operating Leases) | $1,375.4 | $M | Q3 2026 10-Q: $229.4M ST + $121.2M Curr LT + $1,024.7M LT |
| (+) Preferred Stock (P) | $0.0 | $M | Q3 2026 10-Q ($0 preferred stock) |
| (+) Total Non-Controlling Interest (incl. RNCI) | $46.9 | $M | Q3 2026 10-Q: $18.8M NCI + $28.0M BTY Redeemable NCI |
| (-) Cash & Short-Term Investments | $(212.3) | $M | Q3 2026 10-Q: $204.2M Cash + $8.1M ST Investments |
| (-) Unconsolidated Equity Investments | $(132.9) | $M | Q3 2026 10-Q: Goldrain (40%, ~$104M+), Sonmol, PureCycle/YAT |
| **Net Valuation Bridge (Debt + NCI - Cash - EqInv)** | **$1,077.1** | **$M** | Subtracted from Implied EV to derive Implied Equity Value |
| **Current Enterprise Value (EV)** | **$10,505.6** | **$M** | `13.0x` LTM Adj. EBITDA ($809.4M) / `11.3x` FY27E Adj. EBITDA ($928.0M) |

*Source: Q3 2026 Form 10-Q (filed 2026-10-30), `yfinance` (2026-11-27), `ATR_Financial_Model_2026-11-30.xlsx` (`WACC` & `DCF` tabs).*

---

## 2. Weighted Average Cost of Capital (WACC)

We calculate AptarGroup's WACC using **gross-capitalization weights** (`E + D + P = $10,803.9M`; strictly positive weights summing to 100.00%, excluding NCI from WACC since consolidated UFCFs are discounted at consolidated WACC and NCI is deducted in the equity bridge).

| WACC Component | Input / Output | Formula / Rationale | Source / Tag |
|---|---:|---|---|
| **Risk-Free Rate (Rf)** | **4.94%** | 10-Year U.S. Treasury Yield (`^TNX` = 4.936%) | `yfinance` close 2026-11-27 |
| **Equity Beta (Adjusted Hybrid)** | **0.65** | Anchored to 2Y weekly Blume beta (0.61) & hybrid peer median (0.64); avoids unrealistically low 0.29 raw 5Y OLS beta | `[ASSUMPTION]` / Market Regression |
| **Equity Risk Premium (ERP)** | **5.50%** | Long-term institutional U.S. equity risk premium | `[ASSUMPTION]` / Damodaran |
| **Cost of Equity (Ke)** | **8.52%** | `4.94% + (0.65 × 5.50%) = 8.515%` | CAPM Formula |
| **Pre-Tax Cost of Debt (Kd)** | **5.50%** | 10Y UST 4.94% + ~56 bps IG credit spread (ref: Nov 2025 4.75% 2031 Senior Notes & 4.9% Term Loan) | FY2025 10-K Note 7 `[ASSUMPTION]` |
| **Marginal Corporate Tax Rate** | **22.00%** | U.S. federal 21% + state & France/Germany statutory blend | FY2025 10-K Note 10 `[ASSUMPTION]` |
| **After-Tax Cost of Debt** | **4.29%** | `5.50% × (1 - 22.00%)` | Formula |
| **Equity Weight (`E / (E+D+P)`)** | **87.27%** | `$9,428.5M / $10,803.9M` | Gross-Cap Weight |
| **Gross Debt Weight (`D / (E+D+P)`)** | **12.73%** | `$1,375.4M / $10,803.9M` | Gross-Cap Weight |
| **Preferred Weight (`P / (E+D+P)`)** | **0.00%** | `$0.0M / $10,803.9M` | Gross-Cap Weight |
| **Weighted Average Cost of Capital (WACC)** | **7.98%** | `(87.27% × 8.515%) + (12.73% × 4.290%) = 7.977%` | **Model Output (`DCF_WACC`)** |

*Source: `ATR_Financial_Model_2026-11-30.xlsx` (`WACC` tab).*

---

## 3. Discounted Cash Flow (DCF) Valuation

### Operating & Unlevered Free Cash Flow (UFCF) Forecast (Base Case `[ASSUMPTION]`)

Our 5-year explicit forecast (**FY2026E–FY2030E**) flows live from the integrated 3-statement model (`Revenue Model`, `Income Statement`, `Cash Flow Statement`, `Balance Sheet`). Crucially, **Stock-Based Compensation (~$46M–$56M/year, 1.15% of sales) remains strictly expensed inside GAAP EBIT and UFCF** (never added back). All explicit annual UFCFs and both Terminal Value methodologies are discounted using **strict end-of-year (EOY) discounting (`t = 1.0, 2.0, 3.0, 4.0, 5.0`; Terminal Value at `t = 5.0`)**.

| Base Case DCF Build ($M) | FY2025A | FY2026E | FY2027E | FY2028E | FY2029E | FY2030E | 5Y Total / CAGR |
|---|---:|---:|---:|---:|---:|---:|---:|
| **Net Sales** | $3,777.2 | $4,027.5 | $4,245.0 | $4,461.9 | $4,673.1 | $4,880.0 | **+5.3% CAGR** |
| *YoY Revenue Growth %* | *+5.4%* | *+6.6%* | *+5.4%* | *+5.1%* | *+4.7%* | *+4.4%* | — |
| **Operating Income (GAAP EBIT; SBC Expensed)** | $501.0 | $524.4 | $602.4 | $671.0 | $728.7 | $795.1 | **+9.7% CAGR** |
| *GAAP EBIT Margin %* | *13.3%* | *13.0%* | *14.2%* | *15.0%* | *15.6%* | *16.3%* | *+300 bps* |
| Less: Unlevered Cash Taxes (22.0% Marginal Rate) | $(110.2) | $(115.4) | $(132.5) | $(147.6) | $(160.3) | $(174.9) | $(730.7) |
| **Net Operating Profit After Tax (NOPAT)** | **$390.8** | **$409.0** | **$469.9** | **$523.4** | **$568.4** | **$620.2** | **$2,590.8** |
| (+) Depreciation & Amortization | $287.4 | $305.3 | $310.3 | $315.1 | $322.7 | $327.3 | $1,580.7 |
| *Memo: GAAP EBITDA (SBC Expensed)* | *$788.4* | *$829.7* | *$912.7* | *$986.1* | *$1,051.4* | *$1,122.4* | *+7.3% CAGR* |
| (-) Capital Expenditures (7.2% → 5.5% of Sales) | $(270.4) | $(257.8) | $(254.7) | $(258.8) | $(261.7) | $(268.4) | $(1,301.3) |
| (+/-) Change in Net Working Capital | $(107.0) | $(22.0) | $(36.2) | $(34.4) | $(33.0) | $(32.2) | $(157.8) |
| **Unlevered Free Cash Flow (UFCF)** | **$300.8** | **$434.5** | **$489.2** | **$545.3** | **$596.4** | **$646.9** | **$2,712.3** |
| *UFCF Margin % of Sales* | *8.0%* | *10.8%* | *11.5%* | *12.2%* | *12.8%* | *13.3%* | *+530 bps* |
| Discount Period (EOY Convention) | — | 1.0 | 2.0 | 3.0 | 4.0 | 5.0 | — |
| Discount Factor (`WACC = 7.98%`) | — | 0.9261 | 0.8577 | 0.7943 | 0.7356 | 0.6813 | — |
| **Present Value of Explicit UFCF** | — | **$402.4** | **$419.6** | **$433.2** | **$438.8** | **$440.7** | **$2,134.7** |

*Source: `ATR_Financial_Model_2026-11-30.xlsx` (`DCF` tab). All FY2026E–FY2030E figures tagged `[ASSUMPTION]`.*

### Terminal Value, Enterprise-to-Equity Bridge & TV Concentration Disclosure

| Valuation Output ($M, except $/sh) | Perpetuity Growth (`g = 2.50%`) | Exit Multiple (`13.0x FY30E EBITDA`) | 50/50 Blended DCF |
|---|---:|---:|---:|
| PV of Explicit 5-Year UFCFs (FY2026E–FY2030E) | $2,134.7 | $2,134.7 | $2,134.7 |
| Undiscounted Terminal Value (EOY FY2030E) | $12,158.8 | $14,591.2 | $13,375.0 |
| Terminal Value Discount Period (EOY) | 5.0 yrs | 5.0 yrs | 5.0 yrs |
| **Present Value of Terminal Value** | **$8,283.7** | **$9,945.6** | **$9,114.7** |
| **Implied Enterprise Value (EV)** | **$10,418.4** | **$12,080.3** | **$11,249.4** |
| *Terminal Value % of EV (Diagnostic Disclosure)* | *79.5%* | *82.3%* | *81.0%* |
| *Implied Exit Multiple / Implied Terminal g* | *10.8x FY30E EBITDA* | *3.21% implied g* | — |
| Less: Net EV-to-Equity Bridge (`Debt + NCI - Cash - EqInv`) | $(1,077.1) | $(1,077.1) | $(1,077.1) |
| **Implied Equity Value** | **$9,341.3** | **$11,003.2** | **$10,172.2** |
| Fully Diluted Shares (TSM, M) | 64.424 | 64.424 | 64.424 |
| **Implied Value Per Share** | **$145.00** | **$170.79** | **$157.89** |
| **Implied Return vs. Current ($146.35)** | **-0.9%** | **+16.7%** | **+7.9%** |

> **Terminal Value Concentration Diagnostic (Transparent Disclosure):** Under both Perpetuity Growth (`79.5%` of EV) and Exit Multiple (`82.3%` of EV), Terminal Value exceeds the `50%–70%` mature-company diagnostic range flagged by `validate_dcf.py`. We intentionally retain our unadjusted fundamental WACC (`7.98%`) and terminal growth (`2.50%`) without artificial tuning: Aptar's high TV proportion reflects (i) a 5-year explicit forecast window during which high-margin Pharma cash flows are still scaling post-Injectables investment, (ii) durable 15–25+ year FDA/EMA DMF product lifecycles supporting long-duration cash generation beyond Year 5, and (iii) conservative EOY discounting (`t = 1..5`). Notice also that our Perpetuity DCF implies a very conservative **10.8x** exit multiple on FY2030E EBITDA (well below the 13.5x Pharma peer median), while our 13.0x Exit Multiple DCF implies a reasonable **3.21%** perpetual growth rate — bracketing fair value cleanly between **$145.00** and **$170.79**.

### Live-Formula 5×5 DCF Sensitivity Matrices (`SUMPRODUCT`, Centered on Base Case)

#### Grid A: Perpetuity Growth DCF — WACC vs. Terminal Growth Rate (`$/share`)

| WACC \ Terminal Growth (`g`) | **1.50%** | **2.00%** | **2.50% (Base)** | **3.00%** | **3.50%** |
|---|---:|---:|---:|---:|---:|
| **6.98%** (-100 bps) | $150.76 | $164.88 | $182.14 | $203.75 | $231.58 |
| **7.48%** (-50 bps) | $136.31 | $147.84 | $161.70 | $178.65 | $199.86 |
| **7.98% (Base WACC)** | $124.10 | $133.67 | **[$145.00]** | $158.60 | $175.23 |
| **8.48%** (+50 bps) | $113.64 | $121.69 | $131.09 | $142.21 | $155.56 |
| **8.98%** (+100 bps) | $104.59 | $111.44 | $119.34 | $128.57 | $139.49 |

#### Grid B: Exit Multiple DCF — WACC vs. Terminal Exit EV/EBITDA Multiple (`$/share`)

| WACC \ Exit EV/EBITDA | **11.0x** | **12.0x** | **13.0x (Base)** | **14.0x** | **15.0x** |
|---|---:|---:|---:|---:|---:|
| **6.98%** (-100 bps) | $154.23 | $166.66 | $179.10 | $191.53 | $203.97 |
| **7.48%** (-50 bps) | $150.59 | $162.74 | $174.89 | $187.04 | $199.19 |
| **7.98% (Base WACC)** | $147.05 | $158.92 | **[$170.79]** | $182.66 | $194.53 |
| **8.48%** (+50 bps) | $143.61 | $155.21 | $166.81 | $178.40 | $190.00 |
| **8.98%** (+100 bps) | $140.25 | $151.59 | $162.92 | $174.26 | $185.59 |

*Source: `ATR_Financial_Model_2026-11-30.xlsx` (`DCF` tab, Rows 48–63; center-cell reconciliation check = `$0.00` on both grids).*

---

## 4. Sum-of-the-Parts (SOTP) Valuation

Because AptarGroup combines a MedTech-grade pharmaceutical drug-delivery franchise (35%+ Adj. EBITDA margins) with two consumer packaging segments (12%–16% margins), **Sum-of-the-Parts (SOTP)** is essential to quantify the conglomerate valuation discount embedded in ATR's consolidated multiple. We value each segment on **FY2027E Segment Adjusted EBITDA** (`$928.0M` consolidated `[ASSUMPTION]`):

| Segment / Component | FY2027E Adj. EBITDA ($M) | Low Mult. | Base Mult. | High Mult. | Low EV ($M) | Base EV ($M) | High EV ($M) | Valuation Peer Anchor |
|---|---:|---:|---:|---:|---:|---:|---:|---|
| **Aptar Pharma** | $691.0 | 14.0x | **15.5x** | 17.5x | $9,673.3 | **$10,709.8** | $12,091.7 | Modest premium to STVN/1SXP/BDX (13.3–13.9x); 41% discount to WST (26.4x) despite superior 35.4% margin |
| **Aptar Beauty** | $185.2 | 7.5x | **8.5x** | 9.5x | $1,388.7 | **$1,573.9** | $1,759.1 | Slight discount to Packaging median (9.0x) for North America execution |
| **Aptar Closures** | $128.3 | 8.0x | **9.0x** | 10.0x | $1,026.2 | **$1,154.5** | $1,282.8 | In line with Specialty Packaging median (9.0x EV/EBITDA) |
| **Corporate & Other** | $(76.4) | 11.5x | **11.5x** | 11.5x | $(878.7) | **$(878.7)** | $(878.7) | Capitalized at blended group multiple |
| **Implied SOTP Enterprise Value** | **$928.0** | **12.1x** | **13.5x** | **15.4x** | **$11,209.6** | **$12,559.4** | **$14,254.8** | **Pharma alone ($10.71B) > Current Total EV ($10.51B)!** |
| Net EV-to-Equity Bridge | — | — | — | — | $(1,077.1) | **$(1,077.1)** | $(1,077.1) | Debt + NCI - Cash/ST Inv - Equity Inv |
| **Implied SOTP Equity Value ($M)** | — | — | — | — | **$10,132.4** | **$11,482.3** | **$13,177.7** | Divided by 64.424M TSM diluted shares |
| **Implied SOTP Share Price ($/sh)** | — | — | — | — | **$157.28** | **$178.23** | **$204.54** | **+21.8% Base SOTP Upside (25% Weight in PT)** |

*Source: `ATR_Financial_Model_2026-11-30.xlsx` (`Valuation Summary` tab, Section 1). All FY2027E estimates and SOTP multiples tagged `[ASSUMPTION]`.*

**Key SOTP Takeaway:** Aptar Pharma alone is worth **$10.71 billion** at 15.5x FY2027E EBITDA — meaning investors at $146.35 ($10.51B consolidated EV) are effectively acquiring **Aptar Beauty and Aptar Closures ($313M combined FY2027E EBITDA) for less than zero** net of corporate overhead! However, because management has consistently emphasized portfolio synergies (shared molding/procurement/cash generation) and no spin-off or breakup catalyst is on the horizon, we weight SOTP at **25%** rather than 100%, capturing hidden asset value while acknowledging persistent conglomerate discount dynamics.

---

## 5. Hybrid Comparable Company Analysis

We benchmark AptarGroup against **10 public peers** evenly split between **Tier 1: Pharma Drug Delivery & Primary Packaging** (`WST`, `STVN`, `1SXP.DE`, `GXI.DE`, `BDX`) and **Tier 2: Global Specialty Packaging** (`AMCR`, `BALL`, `SLGN`, `SON`, `CCK`) as of November 27, 2026 (`EUR/USD = 1.0904`). *(Sealed Air Corp., formerly `SEE`, was excluded due to its 2026 delisting/take-private.)*

| Peer Summary Statistics (LTM / NTM) | YoY Rev Growth | Gross Margin | LTM EBITDA Margin | EV / Revenue | EV / EBITDA | Forward P/E |
|---|---:|---:|---:|---:|---:|---:|
| **Maximum (All 10 Peers)** | +23.9% | 47.4% | 28.3% | 7.47x | 26.4x | 35.2x |
| **75th Percentile (All 10 Peers)** | +9.7% | 30.7% | 24.7% | 3.30x | 13.4x | 17.9x |
| **Median (All 10 Peers)** | **+7.1%** | **20.2%** | **15.9%** | **1.57x** | **11.1x** | **14.4x** |
| **25th Percentile (All 10 Peers)** | +2.5% | 19.9% | 14.6% | 1.39x | 9.3x | 11.3x |
| **Minimum (All 10 Peers)** | -5.3% | 17.0% | 13.8% | 1.26x | 7.6x | 8.5x |
| *Tier 1 Median — Pharma Drug Delivery (5 Peers)* | *+7.6%* | *31.2%* | *24.7%* | *3.31x* | *13.5x* | *18.7x* |
| *Tier 2 Median — Specialty Packaging (5 Peers)* | *+6.7%* | *19.8%* | *14.6%* | *1.38x* | *9.0x* | *10.9x* |
| **AptarGroup (`NYSE: ATR`) — Subject (LTM)** | **+5.7%** | **35.8%** | **20.3%** | **2.63x** | **13.0x** | **20.9x** |

*Source: `yfinance` (2026-11-27) & `ATR_Financial_Model_2026-11-30.xlsx` (`Comparable Companies` tab). ATR Gross Margin reflects ex-D&A basis; ATR Fwd P/E computed on FY2027E Adj. EPS ($7.00).*

Applying our hybrid trading multiples to FY2027E Consolidated Adjusted EBITDA (**$928.0M**):
- **Low (`11.06x`, 10-Peer Median):** EV = $10,264.8M → Equity = $9,187.7M → **$142.61/sh** (-2.6%)
- **Base (`12.25x`, Hybrid Pharma/Packaging Midpoint):** EV = $11,367.8M → Equity = $10,290.7M → **$159.73/sh** (+9.1%)
- **High (`13.49x`, Pharma Tier Median):** EV = $12,521.7M → Equity = $11,444.6M → **$177.64/sh** (+21.4%)

*Note on Precedent Transactions:* Because AptarGroup has no active strategic review or near-term M&A takeover catalyst (and maintains an investment-grade independent compounding strategy), Precedent M&A transactions receive **0% weight** in our standalone 12-month Price Target per institutional valuation guardrails.

---

## 6. Bear / Base / Bull Scenario Analysis & Probability-Weighted Cross-Check

Toggling our single workbook-wide `Case` switch (`Scenarios!C4`: `1=Bear`, `2=Base`, `3=Bull`) dynamically recalculates all 3 financial statements, Balance Sheet (`$0.00` check in all 3 cases), Cash Flow, SOTP, Comps, and DCF outputs:

| Scenario (`Case`) | Prob. | FY25–30E Rev CAGR | FY30E Adj. EBITDA Margin | FY30E Levered FCF | Perp / Exit DCF ($/sh) | Blended Implied Value | Weighted Contrib. | vs. Current ($146.35) |
|---|---:|---:|---:|---:|---:|---:|---:|---:|
| **Bear Case (`Case = 1`)** | 20% | +2.8% | 20.5% | $472.4M | $92.45 / $109.91 | **$119.86** ($120 PT) | $23.97 | **-18.1%** (SELL) |
| **Base Case (`Case = 2`)** | 60% | +5.3% | 23.4% | $688.2M | $145.00 / $170.79 | **$161.96** ($162 PT) | $97.18 | **+10.7%** (HOLD) |
| **Bull Case (`Case = 3`)** | 20% | +7.0% | 25.0% | $846.6M | $193.07 / $228.24 | **$198.83** ($199 PT) | $39.77 | **+35.9%** (BUY) |
| **Probability-Weighted EV** | **100%** | **+5.1%** | **23.1%** | — | — | **$160.92** | **$160.92** | **+10.0%** |

*Source: `ATR_Financial_Model_2026-11-30.xlsx` (`Scenarios` & `Valuation Summary` tabs). Arithmetic verified: `0.20 × $119.86 + 0.60 × $161.96 + 0.20 × $198.83 = $160.92`.*

- **Bull Case Drivers ($199/sh, +36.0%):** Post-destocking Pharma core sales accelerate to +8.3% 5Y CAGR on surging GLP-1/biologics PremiumCoat® injectables, Neffy global uptake, and CNS nasal launches; Pharma margins hit 38.0%; Beauty rebounds to 15.2% margin; CapEx falls to 5.0% of sales, unlocking $847M FCF and a 15.0x exit re-rating.
- **Base Case Drivers ($162/sh, +10.7%):** Pharma compounds at +6.3% 5Y CAGR (48.3% of FY30E sales, 36.2% margin), lifting consolidated Adjusted EBITDA margin +180 bps to 23.4%; CapEx normalizes to 5.5%; Levered FCF reaches $688M, funding 33+ years of dividend hikes and $1.16B cumulative buybacks over FY26E–FY30E.
- **Bear Case Drivers ($120/sh, -18.0%):** Oral GLP-1 substitution curbs injectable stopper growth, naloxone volumes remain depressed, European luxury beauty stagnates, and EUR weakness compresses USD earnings — holding consolidated margin flat near 20.5% and compressing exit valuation to 11.0x.

---

## 7. Key Upcoming Catalysts & Valuation Triggers (Next 12 Months)

| Timing | Catalyst / Event | What to Watch & Valuation Impact |
|---|---|---|
| **Feb 2027** | **Q4 & FY2026 Earnings Release + FY2027 Outlook** | Delivery against Q4 2026 Adj. EPS guidance ($1.39–$1.47, ETR 17.5%–19.5%), confirmation that emergency medicine (naloxone) destocking has fully lapped, and CEO Gael Touya's inaugural full-year FY2027 margin/CapEx outlook. |
| **H1 2027** | **Neffy & Systemic Nasal Commercial Ramp** | Prescription traction for ARS Pharmaceuticals' Neffy (intranasal epinephrine) in U.S./EU and CNS Spravato/pipeline milestones driving Prescription Drug core growth back into mid-to-high single digits. |
| **Q1–Q2 2027** | **North American Beauty Margin Recovery** | Evidence of Beauty Adjusted EBITDA margin inflecting back above 12.5%–13.0% (from 11.4% in Q3 2026) alongside BTY integration and prestige fragrance restocking. |
| **2027 (Ongoing)** | **Injectables High-Value Component Mix & GLP-1 Demand** | Sustained double-digit Injectables growth (+10%–13% core) and PremiumCoat® EU Annex 1 mix expansion vs. clinical readouts on oral small-molecule GLP-1 competitors. |
| **Q2–Q3 2027** | **Term Loan Refinancing ($141M due Jul 2027) & Buyback Pace** | Refinancing terms on July 2027 Term Loan and execution pace on the remaining $420M share repurchase authorization ($600M program). |

---
*DRAFT — FOR INTERNAL ANALYST REVIEW ONLY (NOT INVESTMENT ADVICE). Prepared for review by [ANALYST NAME — REVIEW REQUIRED].*

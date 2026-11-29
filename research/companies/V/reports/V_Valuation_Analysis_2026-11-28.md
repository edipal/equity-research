# DRAFT — FOR INTERNAL ANALYST REVIEW ONLY (NOT INVESTMENT ADVICE)

**VALUATION ANALYSIS: Visa Inc. (NYSE: V)**  
**Date:** 2026-11-28  
**Prepared for Review By:** [ANALYST NAME — REVIEW REQUIRED]  
**Rating:** **HOLD** | **12-Month Target Price:** **$421.00** | **Current Price (2026-11-27):** **$429.56**  
**Implied 12-Month Price Return:** **-2.0%** | **Implied 12-Month Total Return (incl. $3.12 Dividend):** **-1.3%**  
**Standardized Rating Scale:** Buy (`>= +15.0%`) | Hold (`-10.0%` to `+15.0%`) | Sell (`<= -10.0%`)

---

## Executive Valuation Summary

We initiate coverage on **Visa Inc. (NYSE: V)** with a **HOLD** rating and a **12-month Target Price of $421.00**, implying **-2.0% price return** (**-1.3% total return** including the newly hiked **$3.12** annual dividend, a 0.7% yield) from the November 27, 2026 closing price of **$429.56** (Yahoo Finance).

Our rating reflects a sharp divergence between **exceptional fundamental business quality** and **full market valuation** after a +28.7% 12-month rally to within 2.9% of Visa's 52-week high ($442.23) amid a **4.94%** 10-year U.S. Treasury yield environment:

- **Fundamental Quality (5.0/5 Moat):** Visa closed FY2026 with breakout performance—**$45,903M GAAP net revenue (+14.8% YoY)**, **$14.2B Value-Added Services (+30% constant dollars)**, **15B+ Visa Direct transactions (~$1.5T volume)**, **61.2% GAAP operating margin** (64.3% GAAP EBITDA margin), and **$22,057M levered FCF** (FY2026 Form 10-K, filed 2026-11-05; Q4 FY2026 Call, 2026-10-27).
- **Intrinsic DCF Valuation ($392.32 Perpetuity / $464.16 Exit Multiple):** At an **8.19% gross-capitalization WACC**, our 5-year mid-year DCF yields **$392.32/share** (-8.7%) under the Perpetuity Growth method (`g = 3.25%`, mid-year `N - 0.5 = 4.5` discounting, TV % of EV = 81.3% disclosed transparently) and **$464.16/share** (+8.1%) under the Exit Multiple method (`21.0x` FY2031E GAAP EBITDA, strictly end-of-year `(1+WACC)^5` discounting).
- **Relative Trading Comps ($410.64 EV/EBITDA / $394.97 NTM P/E):** Visa trades at **27.5x LTM GAAP EV/EBITDA** (**23.5x FY2027E GAAP EBITDA**) and **29.4x FY2027E Non-GAAP EPS** ($14.63 model estimate; 25.1x Yahoo Finance Street forward P/E) vs. pure-play duopoly peer **Mastercard (`MA`)** at **25.8x LTM EV/EBITDA** and **28.8x Forward P/E**, and the 7-peer payment group median of **10.6x EV/EBITDA** and **14.4x Forward P/E**. Applying a justified duopoly multiple band (`22.5x` FY27E EBITDA; `27.0x` FY27E Non-GAAP P/E) supports **$395–$411/share**.
- **Risk/Reward Skew Ahead of FY2027 Renewal & DOJ Discovery:** With ~25% of global payments volume renewing in FY2027, effective tax rate normalizing to ~19.0% (from 16.3% in FY2026), and active DOJ U.S. debit antitrust discovery, our scenario probability-weighted expected value stands at **$409.15/share** (25% Bear `$273.07` / 55% Base `$420.61` / 20% Bull `$547.72`), reinforcing a disciplined **HOLD** pending a more attractive entry multiple or DOJ clarity.

---

## 1. Discounted Cash Flow (DCF) Valuation

All DCF figures are linked live to our 3-statement financial model (`research/companies/V/models/V_Financial_Model_2026-11-28.xlsx`, tabs `WACC` and `DCF`), passing both `recalc_xlsx.py` (0 errors, 1,365 live formulas) and `validate_dcf.py` (`status: PASS`, 0 errors).

### 1.1 Gross-Capitalization WACC Build (`WACC` Tab)

Following institutional gross-capitalization standards (`E + D + P`, strictly non-negative weights summing to 100.00%):

| WACC Component | Value | Source / Methodology |
|---|---:|---|
| Risk-Free Rate (`Rf`, 10Y US Treasury) | 4.94% | Yahoo Finance `^TNX` (4.936%) as of 2026-11-27 |
| Equity Beta (5Y Monthly) | 0.79x | Yahoo Finance 5Y monthly beta = 0.786 as of 2026-11-27 (`MA` = 0.77) |
| Equity Risk Premium (`ERP`) | 4.25% | Implied US ERP in ~4.9% 10Y UST regime [ASSUMPTION] |
| **Cost of Equity (`Ke = Rf + Beta × ERP`)** | **8.30%** | `4.94% + 0.79 × 4.25% = 8.2975%` |
| Pre-Tax Cost of Debt (`Kd`) | 5.40% | AA-/Aa3 10Y yield (~4.94% UST + 46 bps spread) [ASSUMPTION] |
| Marginal Corporate Tax Rate | 21.0% | US federal statutory tax rate (FY2026 Form 10-K, Note 19) |
| **After-Tax Cost of Debt (`Kd × (1 - t)`)** | **4.27%** | `5.40% × (1 - 21.0%) = 4.2660%` |
| Market Value of Equity (`E`) | $805,184.9M | `$429.56 × 1,874.44M` fully diluted as-converted shares (TSM + if-converted) |
| Total Gross Debt (`D`) | $22,071.0M | FY2026 10-K BS carrying debt ($2,716M ST + $19,355M LT; no ASC 842 lease double-count) |
| Preferred Stock (`P`) | $0.0M | Series A/B/C Convertible Preferred ($507M carrying, 9M sh) included in `E` via if-converted test |
| **Total Capitalization (`E + D + P`)** | **$827,255.9M** | Equity Weight `97.33%` | Debt Weight `2.67%` | Preferred Weight `0.00%` (Sum `100.00%`) |
| **Weighted Average Cost of Capital (WACC)** | **8.19%** | `(97.33% × 8.30%) + (2.67% × 4.27%) = 8.1899%` |

### 1.2 Explicit 5-Year Unlevered Free Cash Flow Projections (Base Case, `Case = 2`)

Stock-Based Compensation (`~$1.0B–$1.5B/yr`, ~2.0% of net revenue) is **retained as a real economic operating expense** inside GAAP EBIT (never added back to UFCF). Explicit annual UFCFs are discounted using the **mid-year convention** (`t - 0.5`: `0.5, 1.5, 2.5, 3.5, 4.5`):

| UFCF Line Item ($M) | FY2026A | FY2027E | FY2028E | FY2029E | FY2030E | FY2031E |
|---|---:|---:|---:|---:|---:|---:|
| Net Revenue | $45,903.0 | $51,201.0 | $56,980.9 | $63,057.3 | $69,200.5 | $75,475.9 |
| **GAAP EBIT (incl. SBC expense)** | **$28,110.0** | **$32,973.4** | **$36,923.6** | **$41,176.5** | **$45,464.7** | **$49,889.6** |
| Less: Cash Taxes on EBIT (19.0% ETR) | — | ($6,265.0) | ($7,015.5) | ($7,823.5) | ($8,638.3) | ($9,479.0) |
| **NOPAT** | — | **$26,708.5** | **$29,908.1** | **$33,352.9** | **$36,826.4** | **$40,410.6** |
| Plus: Depreciation & Amortization | — | $1,587.2 | $1,766.4 | $1,891.7 | $2,076.0 | $2,264.3 |
| *Memo: GAAP EBITDA* | *$29,513.0* | *$34,560.7* | *$38,690.0* | *$43,068.2* | *$47,540.7* | *$52,153.8* |
| Less: Capital Expenditures (CapEx) | — | ($1,843.2) | ($2,051.3) | ($2,207.0) | ($2,422.0) | ($2,566.2) |
| Less: Change in Operating NWC (+ = outflow) | — | $995.5* | $1,030.7* | $1,070.4* | $1,077.7* | $1,087.6* |
| **Unlevered Free Cash Flow (UFCF)** | — | **$27,448.0** | **$30,654.0** | **$34,108.0** | **$37,558.1** | **$41,196.3** |
| Mid-Year Discount Period (`t - 0.5`) | — | 0.5 | 1.5 | 2.5 | 3.5 | 4.5 |
| Mid-Year Discount Factor (`WACC = 8.19%`) | — | 0.9614 | 0.8886 | 0.8214 | 0.7592 | 0.7017 |
| **Present Value of UFCF** | — | **$26,388.7** | **$27,240.0** | **$28,014.9** | **$28,513.4** | **$28,908.0** |

*\*Note: Visa operates with structural negative working capital (client incentive liabilities and accrued liabilities/deferred revenue exceed receivables/incentive assets), generating modest working-capital cash inflows (~$1.0B/yr) as gross volume scales [ASSUMPTION]. Source: Internal draft financial model (`V_Financial_Model_2026-11-28.xlsx`, `DCF` tab).*

### 1.3 Terminal Value, Equity Bridge & TV % of EV Diagnostic

| Valuation Bridge Component ($M, except per share) | Perpetuity Growth Method (`g = 3.25%`) | Exit Multiple Method (`21.0x FY31E EBITDA`) |
|---|---:|---:|
| Sum of PV of Explicit UFCFs (FY2027E–FY2031E) | $139,065.0 | $139,065.0 |
| Undiscounted Terminal Value | $861,045.8 | $1,095,230.8 |
| Terminal Discounting Convention | Mid-Year `(1 + 8.19%)^4.5` (`0.7017`) | End-of-Year `(1 + 8.19%)^5.0` (`0.6746`) |
| **PV of Terminal Value** | **$604,207.5** | **$738,878.6** |
| **Implied Enterprise Value** | **$743,272.5** | **$877,943.6** |
| Less: Total Gross Debt (FY2026A BS) | ($22,071.0) | ($22,071.0) |
| Less: Preferred Stock / NCI (Pref if-converted in shares) | $0.0 | $0.0 |
| Plus: Unrestricted Cash & Marketable Securities | $14,177.0 | $14,177.0 |
| **Implied Equity Value** | **$735,378.5** | **$870,049.6** |
| Fully Diluted Shares (TSM + If-Converted) | 1,874.44M | 1,874.44M |
| **Implied Share Price ($)** | **$392.32** | **$464.16** |
| **Implied Upside / (Downside) vs. $429.56** | **-8.7%** | **+8.1%** |
| *Diagnostic: TV % of Enterprise Value* | *81.3%* | *84.2%* |
| *Diagnostic: Implied EV / FY27E EBITDA* | *21.5x* | *25.4x* |
| *Diagnostic: Implied Exit EV / FY31E EBITDA* | *17.2x* | *21.0x* |

**TV % of EV Diagnostic Disclosure:** Under our 5-year explicit forecast, Terminal Value accounts for **81.3%** of Implied EV under the Perpetuity Growth method (exceeding the `50%–70%` mature-company diagnostic benchmark flagged by `validate_dcf.py`). Consistent with institutional valuation discipline, we **do NOT tune WACC or terminal growth `g`** to artificially compress TV/EV into `50%–70%`. A high terminal share is economically inherent to a wide-moat, asset-light secular compounder still growing revenue ~9%–10% in Year 5 with minimal CapEx (~3.4% of revenue). Indeed, the Perpetuity Growth TV implies a conservative **17.2x exit EV/EBITDA** (~8x below Visa's current multiple), which explains why the Exit Multiple cross-check (`21.0x` FY31E EBITDA, `$464.16/sh`) sits above Perpetuity (`$392.32/sh`) and justifies weighting both methodologies equally (35% / 35%).

### 1.4 Centered 5×5 Live-Formula DCF Sensitivity Matrices

**Table A: WACC vs. Terminal Growth Rate (`g`) — Implied Share Price ($)**

| WACC \ Terminal `g` | 2.25% | 2.75% | **3.25% (Base)** | 3.75% | 4.25% |
|---|---:|---:|---:|---:|---:|
| **7.19%** (-100 bps) | $404.60 | $443.89 | $493.16 | $556.75 | $641.97 |
| **7.69%** (-50 bps) | $366.84 | $398.40 | $437.05 | $485.53 | $548.09 |
| **8.19% (Base)** | $335.46 | $361.27 | **$392.32** | $430.36 | $478.05 |
| **8.69%** (+50 bps) | $308.95 | $330.41 | $355.82 | $386.36 | $423.79 |
| **9.19%** (+100 bps) | $286.28 | $304.35 | $325.47 | $350.47 | $380.53 |

*±50 bps sensitivity range around Base (`WACC 7.69%–8.69%`, `g 2.75%–3.75%`): **$330.41 – $392.32 – $485.53**.*

**Table B: WACC vs. Exit EV/EBITDA Multiple — Implied Share Price ($)**

| WACC \ Exit Multiple | 18.0x | 19.5x | **21.0x (Base)** | 22.5x | 24.0x |
|---|---:|---:|---:|---:|---:|
| **7.19%** (-100 bps) | $424.91 | $454.23 | $483.55 | $512.88 | $542.20 |
| **7.69%** (-50 bps) | $416.21 | $444.84 | $473.47 | $502.10 | $530.73 |
| **8.19% (Base)** | $407.79 | $435.75 | **$464.16** | $491.68 | $519.64 |
| **8.69%** (+50 bps) | $399.63 | $426.80 | $454.30 | $481.64 | $508.97 |
| **9.19%** (+100 bps) | $391.73 | $418.43 | $445.14 | $471.85 | $498.55 |

*±50 bps WACC & ±1.5x Exit Multiple range around Base: **$426.80 – $464.16 – $503.10** (exact formula at 7.69%/22.5x = $502.10–$503.10 per `DCF!F97`).*

---

## 2. Comparable Company Analysis (`Comparable Companies` Tab)

We benchmark Visa against **7 public global payments and fintech peers** as of November 27, 2026 (Yahoo Finance & SEC filings; Adyen EUR figures translated at EUR/USD = 1.0972). Peer summary statistics exclude Visa.

| Company | Ticker | Price ($) | Market Cap ($M) | EV ($M) | LTM Rev ($M) | EBITDA Margin | Rev Growth | EV / LTM Rev | EV / LTM EBITDA | Fwd P/E (NTM) |
|---|---|---:|---:|---:|---:|---:|---:|---:|---:|---:|
| Mastercard Inc. | MA | $666.96 | $581,040 | $594,514 | $36,288 | 63.5% | 14.0% | 16.4x | 25.8x | 28.8x |
| American Express Co. | AXP | $316.40 | $212,163 | $228,686 | $72,852 | NM* | 11.3% | 3.1x | NM* | 15.6x |
| PayPal Holdings | PYPL | $59.14 | $49,125 | $53,096 | $34,295 | 19.0% | 2.0% | 1.5x | 8.1x | 10.0x |
| Adyen N.V. (USD) | ADYEN.AS | $968.39 | $30,569 | $17,409 | $2,835 | 49.9% | 18.9% | 6.1x | 12.3x | 19.6x |
| Block, Inc. | XYZ | $77.68 | $46,959 | $46,249 | $25,646 | 6.1% | 9.9% | 1.8x | 29.4x | 14.4x |
| Global Payments | GPN | $97.04 | $25,680 | $43,814 | $11,494 | 43.0% | 63.7%† | 3.8x | 8.9x | 6.0x |
| Shift4 Payments | FOUR | $46.06 | $3,452 | $7,750 | $4,924 | 18.4% | 12.1% | 1.6x | 8.6x | 8.2x |
| **Visa Inc. (Target)** | **V** | **$429.56** | **$805,185** | **$813,079** | **$45,903** | **64.3%** | **14.8%** | **17.7x** | **27.5x** | **29.4x‡** |
| | | | | | | | | | | |
| **Maximum (Peers)** | — | — | $581,040 | $594,514 | $72,852 | 63.5% | 63.7% | **16.4x** | **29.4x** | **28.8x** |
| **75th Percentile** | — | — | $130,644 | $140,891 | $35,292 | 48.2% | 16.5% | **5.0x** | **22.4x** | **17.6x** |
| **Median (Peers)** | — | — | $46,959 | $46,249 | $25,646 | 31.0% | 12.1% | **3.1x** | **10.6x** | **14.4x** |
| **25th Percentile** | — | — | $28,125 | $30,612 | $8,209 | 18.6% | 10.6% | **1.7x** | **8.6x** | **9.1x** |
| **Minimum (Peers)** | — | — | $3,452 | $7,750 | $2,835 | 6.1% | 2.0% | **1.5x** | **8.1x** | **6.0x** |

*\*AXP is a bank-holding card issuer; EV/EBITDA is not meaningful (NM). †GPN YoY revenue growth reflects M&A (Worldpay combination). ‡Visa Fwd P/E shown on our model's conservative FY2027E Non-GAAP EPS of $14.63 (29.4x; Street consensus forward P/E on Yahoo Finance is 25.1x on ~$17.14 CY27E Street EPS). Source: Yahoo Finance (2026-11-27), Visa FY2026 Form 10-K.*

### Multiple Selection & Premium Justification

The broader payments median (`10.6x` EV/EBITDA, `14.4x` Fwd P/E) is heavily skewed by lower-margin merchant acquirers and digital wallets (`PYPL` 19% EBITDA margin, `XYZ` 6%, `FOUR` 18%, `GPN` leveraged M&A integration). Visa possesses **64.3% GAAP EBITDA margins** (68.1% ex-litigation), zero credit risk, and unmatched global network liquidity—warranting valuation squarely within the **Global Payment Network Duopoly tier** alongside **Mastercard (`MA`, 25.8x LTM EV/EBITDA, 28.8x Fwd P/E)**, tempered by a modest ~1x–2x discount for Visa's U.S. DOJ debit antitrust overhang:
- **EV / FY2027E GAAP EBITDA (`$34,561M`):** Applying **20.5x – 22.5x – 24.5x** (centered right at the peer 75th percentile of `22.4x`) yields **$373.76 – $410.64 – $447.51/share**.
- **FY2027E Non-GAAP P/E (`$14.63`):** Applying **24.0x – 27.0x – 29.5x** (~1.8x discount to `MA` 28.8x at midpoint) yields **$351.09 – $394.97 – $431.54/share**.
- **Precedent M&A Transactions:** Assigned **0% weight** (omitted from target blend) because Visa's ~$805B equity market capitalization precludes control-premium M&A buyouts.

---

## 3. Valuation Reconciliation, Target Price & Scenario Analysis (`Valuation Summary` Tab)

| Valuation Methodology | Low ($) | Base ($) | High ($) | Weight | Weighted Base ($) | Base Upside |
|---|---:|---:|---:|---:|---:|---:|
| DCF — Perpetuity Growth (`8.19%` WACC, `3.25%` `g`) | $330.41 | $392.32 | $485.53 | 35% | $137.31 | -8.7% |
| DCF — Exit EV/EBITDA Multiple (`21.0x` FY31E) | $426.80 | $464.16 | $503.10 | 35% | $162.46 | +8.1% |
| Trading Comps — EV / FY27E GAAP EBITDA (`20.5x–24.5x`) | $373.76 | $410.64 | $447.51 | 15% | $61.60 | -4.4% |
| Trading Comps — FY27E Non-GAAP P/E (`24.0x–29.5x`) | $351.09 | $394.97 | $431.54 | 15% | $59.25 | -8.1% |
| *52-Week Trading Range (Reference Only)* | *$293.89* | *$429.56* | *$442.23* | *0%* | *$0.00* | *0.0%* |
| **Blended 12-Month Target Price (Unrounded)** | **$373.75** | **$420.61** | **$477.88** | **100%** | **$420.61** | **-2.1%** |
| **Rounded 12-Month Target Price** | — | **$421.00** | — | — | — | **-2.0% (-1.3% TR)** |

### Scenario Probability-Weighted Expected Value Cross-Check

| Scenario | Probability | FY26–31E Rev CAGR | FY31E EBITDA Margin | Exit Multiple | Implied Target ($) | Weighted Contrib ($) |
|---|---:|---:|---:|---:|---:|---:|
| **Bear Case (`Case = 1`)** | 25% | 6.0% | 64.4% | 18.0x | $273.07 (-36.4%) | $68.27 |
| **Base Case (`Case = 2`)** | 55% | 10.5% | 69.1% | 21.0x | $420.61 (-2.1%) | $231.34 |
| **Bull Case (`Case = 3`)** | 20% | 13.7% | 71.3% | 23.5x | $547.72 (+27.5%) | $109.54 |
| **Probability-Weighted Expected Value** | **100%** | — | — | — | **$409.15 (-4.8%)** | **$409.15** |

*Arithmetic check: `0.25 × $273.07 + 0.55 × $420.61 + 0.20 × $547.72 = $68.27 + $231.34 + $109.54 = $409.15`, closely corroborating our **$421.00** blended target and **HOLD** stance.*

---

## 4. Key Catalysts & Risks to Target Price

### Upcoming Catalysts (Next 12–18 Months)
1. **Q1 FY2027 Earnings (Late January 2027):** First quarterly test of FY2027 low-double-digit revenue guidance, Q1 tax rate step-up (18.5%–19.0%), and final monthly volume driver disclosures before transitioning back to quarterly reporting.
2. **BioCatch Acquisition Closing (Expected by Q2 FY2027, March 2027):** Regulatory approval and financial accretion guidance for the $2.4B behavioral-biometrics fraud acquisition, further accelerating Visa's $14.2B VAS growth engine.
3. **FY2027 Large-Client Renewal Cycle (~25% of Global Volume):** Updates on client incentive trajectory as Visa renews major issuer portfolios; better-than-feared incentive discipline would support upside toward our Bull Case.
4. **DOJ U.S. Debit Antitrust Summary Judgment / Pre-Trial Milestones (2027):** Procedural rulings on market definition (general-purpose debit vs. broader digital payments) will heavily influence multiple expansion or compression.
5. **Stablecoin Settlement & Agentic Commerce Scaling (FY2027):** Expansion beyond the $25B stablecoin settlement run-rate and early commercial volume benchmarks from tokenized AI shopping agents.

### Key Risks to Our HOLD Rating
- **Upside Risks (Could Drive Outperformance Toward Bull $548):** Lower 10Y Treasury yields (<4.0% would drop WACC ~75 bps and lift Perpetuity DCF by +$60/sh); faster-than-modeled VAS/BioCatch and agentic commerce monetization sustaining 13%+ net revenue growth; favorable DOJ settlement or dismissal on summary judgment.
- **Downside Risks (Could Trigger Re-Rating Toward Bear $273):** Adverse DOJ debit injunction breaking U.S. debit volume/routing bundles; client incentives breaching 31%–32% of gross revenue during FY2027 renewals; macro recession hitting cross-border travel; or Capital One/Discover accelerated debit migration.

---

*DRAFT NOTICE: This document is an unapproved internal research draft (`DRAFT — FOR INTERNAL ANALYST REVIEW ONLY`) prepared for human analyst review. It does not constitute investment advice. Forward figures marked `[ASSUMPTION]` represent illustrative draft estimates reconciled to `V_Financial_Model_2026-11-28.xlsx`.*

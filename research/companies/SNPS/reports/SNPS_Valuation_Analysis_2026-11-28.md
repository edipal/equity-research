DRAFT — FOR INTERNAL ANALYST REVIEW ONLY (NOT INVESTMENT ADVICE)
VALUATION ANALYSIS: Synopsys, Inc. (NASDAQ: SNPS)
Date: November 28, 2026 (Market Data as of November 27, 2026 Close)
Prepared for Review By: [ANALYST NAME — REVIEW REQUIRED]
Companion Model: `research/companies/SNPS/models/SNPS_Financial_Model_2026-11-28.xlsx`

======================================

## 1. EXECUTIVE VALUATION SUMMARY & RATING

We initiate coverage of **Synopsys, Inc. (NASDAQ: SNPS)** with a **Buy** rating and a **12-month Price Target of $499.00**, representing **+18.8% upside** from the November 27, 2026 NASDAQ closing price of **$420.07** (standardized scale: `Buy >= +15.0%`, `Hold -10.0% to +15.0%`, `Sell <= -10.0%`).

| Summary Metric | Value | Source / Basis |
|---|---|---|
| **Rating** | **Buy** | Implied 12M return `+18.8%` (`>= +15.0%` hurdle) |
| **Current Share Price** | **$420.07** | NASDAQ close Nov 27, 2026 (Yahoo Finance) |
| **12-Month Target Price** | **$499.00** | Blended DCF (60%) & Trading Comps (40%); exact `$499.10` |
| **Implied 12-Month Return** | **+18.8%** | `$499.00 / $420.07 - 1` (no dividend) |
| **52-Week Trading Range** | **$362.55 – $539.48** | Yahoo Finance (as of Nov 27, 2026) |
| **Fully Diluted Valuation Shares (TSM)** | **196.094M** | `191.605M` basic (Q3 FY26 10-Q) + `4.318M` RSUs + `0.171M` ITM options |
| **Diluted Market Capitalization** | **$82,373.4M** | `$420.07 × 196.094M` |
| **Net Debt (Q3 FY26A, excl. Op Leases)** | **$6,429.7M** | `$10,037.4M` gross debt less `$3,607.7M` cash & ST investments |
| **Current Enterprise Value** | **$88,803.1M** | Diluted Market Cap + Net Debt (ASC 842 leases excluded) |
| **EV / FY2027E Revenue** | **8.0x** | vs. Cadence (`CDNS`) `11.5x` (-31% discount) & Peer Median `7.3x` |
| **EV / FY2027E GAAP EBITDA** | **21.7x** | vs. Cadence `31.9x` (-32% discount) & Peer Median `20.3x` |
| **P / FY2027E Non-GAAP EPS** | **21.3x** | Based on `$19.73` FY27E Non-GAAP EPS vs. Cadence `30.9x` |

### Core Valuation Thesis
At `$420.07`, the market prices Synopsys at a steep ~30% multiple discount to its direct EDA duopoly peer Cadence Design Systems (`21.7x` vs. `31.9x` EV/NTM EBITDA; `21.3x` vs. `30.9x` Forward P/E) due to three temporary overhangs: (1) post-Ansys balance sheet leverage (`$10.04B` gross debt / `$6.43B` net debt as of Q3 FY2026A), (2) GAAP earnings compression from `$1.61B` of annual non-cash acquisition intangible amortization, and (3) FY2025–H1 FY2026 execution slippage in Design IP. All three overhangs are visibly inflecting: Synopsys already repaid `$3.46B` of term loans in 9M FY2026A (and reaches near-net-cash neutrality by FY2028E), Design IP returned to +10.8% YoY growth in Q3 FY2026A backed by a >$1.0B AWS custom silicon pact, and management's September 2026 Investor Day guided FY2027E revenue to `$11.10B–$11.20B` (~44% Non-GAAP operating margin). Even with **Stock-Based Compensation ($1.02B–$1.32B/yr) fully expensed** in our DCF and an elevated **4.94% 10-year Treasury yield**, our blended valuation supports **$499.00/share**.

---

## 2. WACC BUILD (GROSS-CAPITALIZATION METHODOLOGY)

Following institutional gross-capitalization (`E + D + P`) standards (`WACC` tab of `SNPS_Financial_Model_2026-11-28.xlsx`), we exclude ASC 842 operating lease liabilities (`$804.4M`) from debt because operating lease rent is already expensed in Unlevered Free Cash Flow (avoiding double-counting), and we exclude immaterial negative non-controlling interest (`-$1.16M`) from parent WACC.

| WACC Component | Symbol | Value | Source & Rationale |
|---|---|---|---|
| Risk-Free Rate (10Y US Treasury) | Rf | **4.94%** | Live `^TNX` closing yield `4.936%` on Nov 27, 2026 (Yahoo Finance) |
| Equity Beta (5Y Monthly Blume-Adjusted) | Beta | **1.14** | 5Y monthly raw regression beta `1.206` (n=60 vs. S&P 500) Blume-adjusted (`0.67×1.206 + 0.33×1.0`) |
| Equity Risk Premium (US Institutional) | ERP | **4.50%** | `[ASSUMPTION]` Consistent with elevated `4.94%` Rf (`~9.44%` expected equity market return) |
| **Cost of Equity (CAPM)** | **Ke** | **10.07%** | `4.94% + 1.14 × 4.50%` |
| Pre-Tax Cost of Debt | Kd | **5.22%** | Weighted-average effective rate on `$10.0B` Senior Notes (Q3 FY26 10-Q Table 38) |
| Marginal Corporate Tax Rate | t | **21.00%** | US federal statutory corporate tax rate |
| **After-Tax Cost of Debt** | **Kd(AT)** | **4.12%** | `5.22% × (1 - 21.00%)` |
| Diluted Equity Market Cap (`E`) | E | **$82,373.4M** | `196.094M` TSM diluted shares × `$420.07` (`89.14%` weight) |
| Total Gross Debt (`D`, Q3 FY26A) | D | **$10,037.4M** | `$1,020.2M` ST + `$9,017.1M` LT carrying value (`10.86%` weight) |
| Preferred Stock (`P`) | P | **$0.0M** | `$0` outstanding per Q3 FY26 10-Q (`0.00%` weight) |
| **Total Gross Capitalization (`E+D+P`)** | **V** | **$92,410.8M** | Weights sum check `= 100.00%` |
| **Weighted Average Cost of Capital** | **WACC** | **9.42%** | `(89.14% × 10.07%) + (10.86% × 4.12%)` |

---

## 3. DISCOUNTED CASH FLOW (DCF) VALUATION

Because Synopsys's FY2026 ended October 31, 2026 (just 4 weeks prior to our November 28, 2026 valuation date), our 5-year explicit DCF projection window spans **FY2027E through FY2031E** (linked live to the `Income Statement`, `Cash Flow Statement`, `Balance Sheet`, and single `Scenarios!Case` selector). Key methodological disciplines:
- **SBC Retained as Real Economic Expense:** Stock-Based Compensation (`$1,022M` in FY27E scaling from `9.2%` to `7.7%` of revenue by FY31E) is fully deducted inside GAAP EBIT and GAAP EBITDA—it is **never** added back to Unlevered Free Cash Flow.
- **Exact Acquisition Amortization Schedule:** Acquired intangible amortization mirrors Q3 FY2026 Form 10-Q Table 26 (`$1,542.1M` FY27E, `$1,383.1M` FY28E, `$1,380.2M` FY29E, `$1,374.7M` FY30E, `$1,320.0M` FY31E `[ASSUMPTION]`).
- **Discounting Conventions:** Explicit UFCFs are discounted on a **mid-year basis** (`t = 0.5, 1.5, 2.5, 3.5, 4.5`). Perpetuity Growth Terminal Value is discounted consistently at **mid-year `N - 0.5 = 4.5`**, whereas Exit Multiple Terminal Value is discounted strictly at **end-of-year `N = 5.0`**.

### Base Case Explicit 5-Year UFCF Projection (`[ASSUMPTION]`, $ in millions)

| Line Item ($M) | FY2027E | FY2028E | FY2029E | FY2030E | FY2031E | 5Y Total |
|---|---|---|---|---|---|---|
| **Revenue** | **$11,106.4** | **$12,580.0** | **$14,115.7** | **$15,665.6** | **$17,191.7** | **$70,659.4** |
| YoY Revenue Growth (%) | 14.3% | 13.3% | 12.2% | 11.0% | 9.7% | 12.1% CAGR |
| **GAAP Operating Income (EBIT; SBC Expensed)** | **$2,322.9** | **$3,233.7** | **$4,068.5** | **$4,969.9** | **$5,883.3** | **$20,478.2** |
| GAAP EBIT Margin (%) | 20.9% | 25.7% | 28.8% | 31.7% | 34.2% | — |
| Less: Cash Taxes on EBIT (18.0% ETR) | (418.1) | (582.1) | (732.3) | (894.6) | (1,059.0) | (3,686.1) |
| **NOPAT** | **$1,904.7** | **$2,651.6** | **$3,336.1** | **$4,075.3** | **$4,824.3** | **$16,792.1** |
| Plus: Total D&A (Acq. Amort + PP&E Depr.) | 1,775.3 | 1,634.7 | 1,648.4 | 1,656.6 | 1,612.3 | 8,327.3 |
| Less: Capital Expenditures (2.3% → 2.0% of Rev) | (255.4) | (276.8) | (296.4) | (313.3) | (343.8) | (1,485.8) |
| Less: Δ Operating Net Working Capital (Benefit) | 131.5 | 136.0 | 144.6 | 149.2 | 145.9 | 707.2 |
| **Unlevered Free Cash Flow (UFCF)** | **$3,556.1** | **$4,145.6** | **$4,832.7** | **$5,567.9** | **$6,238.6** | **$24,340.9** |
| UFCF Margin (% of Revenue) | 32.0% | 33.0% | 34.2% | 35.5% | 36.3% | — |
| *Memo: GAAP EBITDA (SBC Expensed)* | *$4,098.2* | *$4,868.5* | *$5,716.8* | *$6,626.5* | *$7,495.6* | *$28,805.6* |
| Mid-Year Discount Period (`t - 0.5`) | 0.5 | 1.5 | 2.5 | 3.5 | 4.5 | — |
| Discount Factor (`WACC = 9.42%`) | 0.9560 | 0.8737 | 0.7985 | 0.7297 | 0.6669 | — |
| **Present Value of Explicit UFCF** | **$3,399.7** | **$3,622.0** | **$3,858.8** | **$4,063.0** | **$4,160.5** | **$19,102.0** |

### Enterprise-to-Equity Valuation Bridge: Perpetuity Growth vs. Exit Multiple

| Valuation Bridge ($M, except per-share) | Perpetuity Growth (g = 3.25%) | Exit Multiple (21.5x FY31E EBITDA) |
|---|---|---|
| PV of Explicit 5-Year UFCFs (FY27E–FY31E) | $19,102.0 | $19,102.0 |
| Undiscounted Terminal Value | $104,312.3 | $161,155.1 |
| Discounting Convention | Mid-Year (`t = 4.5`) | End-of-Year (`t = 5.0`) |
| **PV of Terminal Value** | **$69,564.8** | **$102,725.3** |
| **Implied Enterprise Value** | **$88,666.8** | **$121,827.4** |
| *Terminal Value % of Enterprise Value* | *78.5%* *(disclosed below)* | *84.3%* |
| *Implied Exit EV/EBITDA / Implied Perp. g* | *13.9x FY31E GAAP EBITDA* | *5.34% implied perpetual g* |
| Less: Total Gross Debt (Q3 FY26A, excl. Op Leases) | (10,037.4) | (10,037.4) |
| Less: Preferred Stock & Non-Controlling Interest | 0.0 | 0.0 |
| Plus: Cash & Short-Term Investments (Q3 FY26A) | 3,607.7 | 3,607.7 |
| **Implied Equity Value** | **$82,237.1** | **$115,397.7** |
| Fully Diluted Valuation Shares (TSM, M) | 196.094 | 196.094 |
| **Implied Share Price ($/share)** | **$419.38** | **$588.48** |
| **Implied Upside / (Downside) vs. $420.07** | **-0.2%** | **+40.1%** |

> **Terminal Value Concentration Disclosure (No Assumption-Tuning):** In our Base Case Perpetuity DCF, PV of Terminal Value represents **78.5% of Enterprise Value**, above the `50%–70%` mature-company diagnostic benchmark flagged by `validate_dcf.py`. We intentionally retain our fundamental operating, WACC (`9.42%`), and terminal growth (`3.25%`) assumptions rather than artificially tuning parameters to clear the diagnostic. The 78.5% TV concentration is economically expected for a wide-moat software compounder still growing ~10% in Year 5 (`FY2031E`) with expanding operating leverage and negative working capital; furthermore, our Perpetuity TV implies just **13.9x FY31E GAAP EBITDA**, demonstrating conservatism relative to our Exit Multiple cross-check (`21.5x`, `$588.48/sh`) and current trading multiples (`21.7x` SNPS / `31.9x` CDNS).

### Live-Formula 5×5 DCF Sensitivity Matrices (`DCF` Tab)

**Table A: Perpetuity Growth DCF ($/share) — WACC vs. Terminal Growth Rate (`g`)**

| WACC \ Terminal g | 2.75% | 3.00% | **3.25% (Base)** | 3.50% | 3.75% |
|---|---|---|---|---|---|
| **8.42%** (-100 bps) | $467.33 | $486.80 | $508.16 | $531.68 | $557.71 |
| **8.92%** (-50 bps) | $426.18 | $442.30 | $459.84 | $479.00 | $500.01 |
| **9.42% (Base)** | $391.21 | $404.74 | **$419.38** | $435.24 | $452.50 |
| **9.92%** (+50 bps) | $361.13 | $372.63 | $384.99 | $398.31 | $412.71 |
| **10.42%** (+100 bps) | $334.99 | $344.85 | $355.41 | $366.73 | $378.89 |

**Table B: Exit Multiple DCF ($/share) — WACC vs. Terminal Exit EV/EBITDA Multiple**

| WACC \ Exit Mult | 18.5x | 20.0x | **21.5x (Base)** | 23.0x | 24.5x |
|---|---|---|---|---|---|
| **8.42%** (-100 bps) | $538.92 | $577.19 | $615.45 | $653.72 | $691.98 |
| **8.92%** (-50 bps) | $527.00 | $564.39 | $601.78 | $639.18 | $676.57 |
| **9.42% (Base)** | $515.38 | $551.93 | **$588.48** | $625.03 | $661.58 |
| **9.92%** (+50 bps) | $504.08 | $539.80 | $575.53 | $611.25 | $646.98 |
| **10.42%** (+100 bps) | $493.07 | $527.99 | $562.91 | $597.84 | $632.76 |

---

## 4. COMPARABLE COMPANY ANALYSIS (`Comparable Companies` Tab)

We benchmark Synopsys against **7 public EDA, semiconductor IP, and mission-critical engineering/simulation software peers** (market data as of November 27, 2026; Dassault Systèmes converted at EUR/USD `1.0972`).

| Company | Ticker | Price ($) | Market Cap ($M) | Enterprise Value ($M) | NTM Rev ($M) | NTM Rev Growth | NTM EBITDA Margin | EV / NTM Rev | EV / NTM EBITDA | Forward P/E |
|---|---|---|---|---|---|---|---|---|---|---|
| Cadence Design Systems | CDNS | $303.91 | $83,386.5 | $84,655.8 | $7,336.7 | 19.6% | 36.2% | 11.5x | 31.9x | 30.9x |
| PTC Inc. | PTC | $196.85 | $21,461.7 | $23,025.7 | $3,137.3 | 14.8% | 38.2% | 7.3x | 19.2x | 19.6x |
| Autodesk, Inc. | ADSK | $251.88 | $52,391.0 | $55,381.0 | $9,266.0 | 14.4% | 29.4% | 6.0x | 20.3x | 17.7x |
| Bentley Systems | BSY | $43.37 | $13,116.7 | $14,172.6 | $1,839.0 | 11.6% | 30.2% | 7.7x | 25.5x | 27.5x |
| Dassault Systèmes SE | DSY.PA | $24.85 | $32,661.1 | $31,510.3 | $7,625.7 | 10.4% | 29.3% | 4.1x | 14.1x | 15.6x |
| Keysight Technologies | KEYS | $278.74 | $47,357.9 | $47,170.9 | $9,519.8 | 33.0% | 29.6% | 5.0x | 16.7x | 16.1x |
| Arm Holdings plc | ARM | $171.57 | $183,579.9 | $180,458.9 | $8,392.6 | 53.6% | 20.6% | 21.5x | 104.2x | 55.6x |
| **Maximum** | | | **$183,579.9** | **$180,458.9** | **$9,519.8** | **53.6%** | **38.2%** | **21.5x** | **104.2x** | **55.6x** |
| **75th Percentile** | | | **$67,888.8** | **$70,018.4** | **$8,829.3** | **26.3%** | **33.2%** | **9.6x** | **28.7x** | **29.2x** |
| **Median** | | | **$47,357.9** | **$47,170.9** | **$7,625.7** | **14.8%** | **29.6%** | **7.3x** | **20.3x** | **19.6x** |
| **25th Percentile** | | | **$27,061.4** | **$27,268.0** | **$5,237.0** | **13.0%** | **29.4%** | **5.5x** | **18.0x** | **16.9x** |
| **Minimum** | | | **$13,116.7** | **$14,172.6** | **$1,839.0** | **10.4%** | **20.6%** | **4.1x** | **14.1x** | **15.6x** |
| **Synopsys (Subject, FY27E)** | **SNPS** | **$420.07** | **$82,373.4** | **$88,803.1** | **$11,106.4** | **14.3%** | **36.9%** | **8.0x** | **21.7x** | **21.3x** |

### Multiple Justification & Implied Comps Values
Synopsys generates higher EBITDA margins (`36.9%` FY27E GAAP EBITDA with SBC expensed vs. `29.6%` peer median) and holds a wider structural moat than industrial CAD/PLM peers (`ADSK`, `DSY.PA`, `PTC`), yet trades at a ~31%–32% discount to direct EDA peer `CDNS` (`31.9x` EV/NTM EBITDA, `30.9x` Forward P/E). Applying target multiples that narrow roughly half of the Cadence valuation gap while preserving a disciplined post-M&A leverage/integration discount:
- **EV / FY2027E GAAP EBITDA (`$4,098.2M`):** Applied **`24.5x`** (midway between `20.3x` peer median and `28.7x` 75th percentile; still a 23% discount to `CDNS` `31.9x`) → **`$479.24/sh`** (25th–75th range: **`$342.91 – $566.94`**).
- **Forward P/E (`$19.73` FY2027E Non-GAAP EPS):** Applied **`26.0x`** (16% discount to `CDNS` `30.9x`, below `29.2x` 75th percentile) → **`$512.88/sh`** (25th–75th range: **`$334.06 – $575.90`**).

---

## 5. PRECEDENT TRANSACTIONS (CROSS-CHECK ONLY — 0% WEIGHT)

Recent landmark engineering-software M&A transactions underscore the strategic scarcity value of multiphysics and EDA assets:
- **Synopsys / ANSYS (closed Jul 2025, $34.9B EV):** ~`27x–30x` forward EBITDA / ~`14x` revenue.
- **Siemens / Altair Engineering (closed 2025, $10.6B EV):** ~`35x+` forward EBITDA / ~`16x` revenue.
- **Cadence / BETA CAE Systems (closed 2024, $1.24B EV):** ~`14x` revenue.

Applying an illustrative `25x–32x` (`28x` midpoint) control-multiple band to Synopsys FY2027E GAAP EBITDA implies **$489.69 – $552.39 – $635.99/sh**. However, because Synopsys is an `$80B+` global leader facing insurmountable antitrust barriers to a takeover, we assign **0% weight** to Precedent Transactions in our standalone 12-month Target Price and present it solely as a strategic scarcity cross-check on the Valuation Football Field.

---

## 6. VALUATION RECONCILIATION & SCENARIO ANALYSIS

### Blended 12-Month Target Price Derivation (`Valuation Summary` Tab)

| Valuation Methodology | Low ($/sh) | Base ($/sh) | High ($/sh) | Weight | Weighted Base |
|---|---|---|---|---|---|
| DCF — Perpetuity Growth (`WACC 9.42%`, `g 3.25%`) | $372.63 | $419.38 | $479.00 | 30% | $125.81 |
| DCF — Exit Multiple (`21.5x` FY31E GAAP EBITDA, EOY) | $539.80 | $588.48 | $639.18 | 30% | $176.54 |
| Trading Comps — EV / FY27E GAAP EBITDA (`24.5x`) | $342.91 | $479.24 | $566.94 | 25% | $119.81 |
| Trading Comps — Forward P/E (`26.0x` FY27E NG EPS) | $334.06 | $512.88 | $575.90 | 15% | $76.93 |
| Precedent M&A Cross-Check (`25x–32x` EBITDA)* | $489.69 | $552.39 | $635.99 | 0% | $0.00 |
| **Blended 12-Month Target Price** | **$409.57** | **$499.10** | **$563.58** | **100%** | **$499.10 → $499.00** |

### Bear / Base / Bull Scenario Cross-Check (Verified Against Live `Case` Toggle)

| Scenario | Probability | FY26–31E Rev CAGR | FY31E Non-GAAP OpM | Blended 12M Target | Weighted Contrib. |
|---|---|---|---|---|---|
| **Bear Case** (`Case = 1`) | 20% | 7.8% | 44.5% | **$353.33** (-15.9%) | $70.67 |
| **Base Case** (`Case = 2`) | 60% | 12.1% | 49.6% | **$499.10** (+18.8%) | $299.46 |
| **Bull Case** (`Case = 3`) | 20% | 15.2% | 52.6% | **$632.72** (+50.6%) | $126.54 |
| **Probability-Weighted Expected Value** | **100%** | | | | **$496.67 (+18.2%)** |

Arithmetic check: `0.20 × $353.33 + 0.60 × $499.10 + 0.20 × $632.72 = $70.67 + $299.46 + $126.54 = $496.67`, closely corroborating our **$499.00** Base Case 12-month Price Target and asymmetric risk/reward (`+50.6%` bull upside vs. `-15.9%` bear downside — a `3.2:1` upside/downside skew).

---

## 7. KEY CATALYSTS & VALUATION RISKS

### Upcoming Catalysts (Next 12 Months)
1. **Q4 & Full-Year FY2026 Earnings Release (Early December 2026):** Confirmation of raised FY2026E guidance (`$9.69B–$9.74B` rev, `$2.6B` FCF), sequential Design IP recovery ex-Processor IP, and formal FY2027 guidance reaffirmation (`$11.10B–$11.20B` rev, ~44% Non-GAAP operating margin).
2. **April 1, 2027 Senior Notes Maturity Retirement (`$1.0 Billion`):** Cash paydown of the 4.55% 2027 notes without refinancing will cut gross debt to `$9.0B` and drive net leverage below `1.0x` GAAP EBITDA, removing the balance-sheet overhang and supporting S&P rating upside.
3. **FY2027 Commercial Traction on Joint Synopsys-Ansys & AI Products:** Early enterprise ELA adoption of coupled 3D-IC electrothermal flows (`3DIC Compiler + RedHawk-SC`), CUDA-accelerated Ansys solvers (GTC March 2027), and initial milestones from the OpenAI `GPT-Synopsys` collaboration.
4. **Execution of `$1.0B` Share Repurchase Program & AWS "Factory 2" IP Milestones:** Visible EPS accretion from buybacks and evidence of Design IP segment adjusted operating margin recovering above 30%+.

### Key Risks to Target Price
- **Interest Rate / WACC Sensitivity:** Every `+50 bps` increase in WACC reduces Perpetuity DCF fair value by ~`$34/sh` (to `$384.99/sh`).
- **U.S.–China Export Control Re-Escalation:** Renewal risk around the BIS Affiliates Rule suspension (post-Nov 2026) could threaten up to ~`9.5%–10%` of revenue (`~$1.0B`).
- **Ansys Revenue Synergy & Design IP Execution Delays:** Failure to deliver Design IP margin recovery or cross-sell Ansys revenue synergies in FY2027–FY2028 would keep SNPS's multiple anchored near industrial software peers (`~20x` EBITDA, `$390–$410/sh`) rather than re-rating toward Cadence (`31.9x`).

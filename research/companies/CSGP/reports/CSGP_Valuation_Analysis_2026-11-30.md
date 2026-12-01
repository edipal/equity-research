# DRAFT — FOR INTERNAL ANALYST REVIEW ONLY (NOT INVESTMENT ADVICE)

# CoStar Group, Inc. (`NASDAQ: CSGP`) — Valuation Analysis

**Valuation Date (Market Close):** November 27, 2026 | **Report Date:** November 30, 2026  
**Prepared for Review By:** `[ANALYST NAME — REVIEW REQUIRED]`  
**Model Reference:** `research/companies/CSGP/models/CSGP_Financial_Model_2026-11-30.xlsx`

---

## Executive Valuation Summary

| Metric | Value | Source / Basis |
|---|---|---|
| **Rating** | **Buy** | Standardized Scale (`Buy >= +15.0%`, `Hold -10% to +15%`, `Sell <= -10%`) |
| **Current Share Price** | **$34.92** | `yfinance` closing price on November 27, 2026 |
| **12-Month Price Target** | **$45.00** | Rounded from **$45.28** blended raw exact (`40/20/20/20` weights) |
| **Implied 12-Month Return** | **+28.9%** | `$45.00 / $34.92 - 1` (`0.0%` dividend yield) |
| **52-Week Trading Range** | **$25.89 – $70.57** | `yfinance` 52-week range through November 27, 2026 |
| **Fully Diluted Shares (TSM)** | **403.49M** | `402.34M` basic (Q3 2026 10-Q) + `0.715M` RSUs + `0.44M` ITM options |
| **Market Capitalization** | **$14,090.0M** (`$14.09B`) | `$34.92 × 403.49M` TSM diluted shares |
| **Enterprise Value (Current)** | **$14,601.0M** (`$14.60B`) | Mkt Cap `$14,090.0M` + Gross Debt `$994.0M` + NCI `$17.0M` - Cash `$500.0M` |
| **Bear / Base / Bull Targets** | **$32.00 / $45.00 / $61.00** | `-8.4%` Bear / `+28.9%` Base / `+74.7%` Bull (`3.4:1` skew) |
| **WACC / Terminal `g` / Exit Mult.** | **8.73% / 2.75% / 16.5x** | Gross-Cap WACC (`^TNX 4.94%`, Blume β `0.82`, ERP `5.00%`); EOY discounting |

### Core Valuation Call
We initiate draft coverage on **CoStar Group, Inc. (`NASDAQ: CSGP`)** with a **Buy** rating and a **12-Month Price Target of $45.00** (`+28.9%` upside from the November 27, 2026 close of `$34.92`). Following a `>60%` equity de-rating triggered by peak `Homes.com` marketing spend (`$1.56B` total S&M in FY2025) and `$3.84B` of 2025 cash/stock M&A (Matterport and Domain), the public market is valuing CoStar as though its profit trough is permanent. Our Q3 2026 primary-filing audit proves the opposite: GAAP operating income inflected from `-$51.0M` in Q3 2025 to **+$84.0M** in Q3 2026 (`+$163.0M` in 9M 2026 vs. `-$121.0M` in 9M 2025), Residential Real Estate Adjusted EBITDA flipped positive (`+$32.0M` in 9M 2026, guided to `+$130M–$140M` for FY2026 with `+$98M–$108M` in Q4 alone), and our Sum-of-the-Parts (SOTP) math reveals that at `$34.92/sh` (`$14.60B` EV), the market values CoStar's **entire Residential Real Estate segment (`Apartments.com` + `Domain` + `Zonda` + `OnTheMarket` + `Homes.com`, `$2.14B` FY27E revenue)** at an implied stub EV of just **$382M (`0.2x` FY27E revenue)** once the Commercial Real Estate monopoly (`$812.5M` FY27E Adj. EBITDA) is valued at a peer-aligned `17.5x` multiple (`$14.22B`).

---

## 1. Multi-Methodology Valuation Summary

Our 12-month target price blends four institutional methodologies (`40%` DCF Perpetuity Growth, `20%` DCF Exit Multiple, `20%` Public Peer Trading Comparables, and `20%` Sum-of-the-Parts), capturing both intrinsic cash-flow compounding (with Stock-Based Compensation strictly expensed in UFCF and conservative EOY discounting) and relative/break-up value across CoStar's Commercial and Residential franchises:

| Methodology | Weight | Low ($/sh) | Base ($/sh) | High ($/sh) | Weighted Base ($/sh) | Key Valuation Basis |
|---|---:|---:|---:|---:|---:|---|
| **DCF — Perpetuity Growth Method** | **40%** | $35.70 | **$40.38** | $46.40 | $16.15 | WACC `8.73%`, `g = 2.75%`, EOY, SBC expensed |
| **DCF — Exit Multiple Method** | **20%** | $48.45 | **$52.34** | $56.39 | $10.47 | `16.5x` FY30E GAAP EBITDA (`$1,712.1M`), EOY |
| **Trading Comps — EV / FY27E Adj. EBITDA** | **20%** | $35.36 | **$42.48** | $52.34 | $8.50 | `15.5x` Peer Median (`13.0x–19.0x` IQR) × `$1,136.4M` |
| **Sum-of-the-Parts (SOTP)** | **20%** | $43.10 | **$50.81** | $59.04 | $10.16 | CRE `17.5x` FY27E Adj. EBITDA + Res `3.2x` FY27E Rev |
| **Blended 12-Month Target (Raw Exact)** | **100%** | **$39.66** | **$45.28** | **$52.12** | **$45.28** | **Rounded Target Price: $45.00 (+28.9%)** |
| *Cross-Check: Trading Comps EV/FY27E Rev* | *0%* | *$33.83* | *$40.02* | *$53.17* | *$0.00* | *Margin-adjusted (`3.3x–5.1x`) sanity check* |

*Source: `CSGP_Financial_Model_2026-11-30.xlsx` (`Valuation Summary` tab). All forward estimates `[ASSUMPTION]`.*

At our **$45.00** Target Price, CoStar trades at **16.4x FY2027E Adjusted EBITDA** (`$1,136.4M`) and **4.4x FY2027E Revenue** (`$4,289.1M`)—a modest `0.9x` EBITDA premium to the 10-peer median (`15.5x`) and a steep discount to pure-play vertical data and property-portal leaders (`VRSK 19.6x`, `SPGI 17.3x`, `REA.AX 21.2x`, `G24.DE 17.1x`).

---

## 2. Weighted Average Cost of Capital (`WACC`)

We compute WACC strictly on a **3-tranche gross-capitalization basis (`E + D + P`, excluding NCI)** per institutional valuation standards (`WACC` tab):

| Component | Symbol | Value | Primary Source / Methodology |
|---|---|---:|---|
| **Risk-Free Rate (10Y U.S. Treasury)** | `Rf` | **4.94%** | `yfinance ^TNX` closing yield (`4.936%`) on November 27, 2026 |
| **Raw 5-Year Monthly Beta** | `β_raw` | **0.731** | 5-year monthly OLS regression `CSGP` vs. `^GSPC` (`n = 59` months) |
| **Blume-Adjusted Beta** | `β_adj` | **0.820** | `(2/3) × 0.7307 + (1/3) × 1.0000 = 0.8205` |
| **Equity Risk Premium** | `ERP` | **5.00%** | Institutional U.S. mature-market ERP `[ASSUMPTION]` |
| **Cost of Equity (`Rf + β_adj × ERP`)** | **`Ke`** | **9.04%** | `4.936% + 0.8205 × 5.00% = 9.038%` |
| **Pre-Tax Cost of Debt** | `Kd_pre` | **5.85%** | Implied YTM on `$1,000M` `2.800%` Senior Notes due Jul 2030 (`$900M` Level-2 Fair Value, Q3 2026 10-Q Note 5; `+91 bps` IG spread) |
| **Marginal Corporate Tax Rate** | `T` | **26.00%** | Statutory federal + state tax rate per Q3 2026 guidance |
| **After-Tax Cost of Debt** | **`Kd_at`** | **4.33%** | `5.85% × (1 - 26.0%) = 4.329%` |
| **Market Value of Equity (`E`)** | `E` | **$14,090.0M** | `$34.92 × 403.49M` TSM diluted shares (`93.41%` weight) |
| **Total Gross Debt (`D`)** | `D` | **$994.0M** | Q3 2026 BS Long-Term Debt carrying value (`$1,000M` face; excl. ASC 842 op leases; `6.59%` weight) |
| **Preferred Stock (`P`)** | `P` | **$0.0M** | Zero preferred outstanding (`0.00%` weight; NCI `$17.0M` deducted in equity bridge) |
| **Total Gross Capitalization (`E + D + P`)** | `V_cap` | **$15,084.0M** | Weight sum check `= 100.00%` |
| **Weighted Average Cost of Capital** | **`WACC`** | **8.73%** | `93.41% × 9.04% + 6.59% × 4.33% = 8.728%` |

---

## 3. Discounted Cash Flow (`DCF`) Valuation

### Modeling Guardrails & Economic Rigor
1. **SBC Strictly Expensed (Zero Add-Back):** Unlike sell-side "Adjusted FCF" models that add back Stock-Based Compensation (`$152M` FY26E; `3.8%` of revenue FY27E–FY30E) without fully penalizing share count, our DCF deducts 100% of SBC inside GAAP EBIT and UFCF.
2. **Closed-Asset Scope (Pending Vexcel Modeled Separately):** Our 5-year explicit cash flows (FY2026E–FY2030E) reflect **owned, closed businesses as of Q3 2026**—including Matterport (Feb 2025), Domain (Aug 2025), and Zonda (Aug 2026)—aligning apples-to-apples with Q3 2026 Balance Sheet cash (`$500.0M`) and gross debt (`$994.0M`). The pending `$730M` **Vexcel** acquisition (signed Oct 26, 2026; subject to HSR antitrust clearance; closing 1H 2027) is analyzed transparently in Section 6 below so neither future earnings nor acquisition cost is double-counted or omitted.
3. **Conservative End-of-Year (EOY) Discounting:** Explicit UFCFs (`t = 1, 2, 3, 4, 5`) and both Terminal Value methods (`(1 + WACC)^5`) are discounted strictly at End-of-Year periods.

### Explicit 5-Year Base Case UFCF Schedule ($M) `[ASSUMPTION]`

| Line Item ($M) | FY2026E | FY2027E | FY2028E | FY2029E | FY2030E | 5Y Total |
|---|---:|---:|---:|---:|---:|---:|
| **Revenue** | **$3,762.7** | **$4,289.1** | **$4,773.0** | **$5,276.1** | **$5,795.5** | **$23,896.5** |
| **GAAP Operating Income (EBIT — SBC Expensed)** | **$294.2** | **$569.5** | **$838.1** | **$1,097.1** | **$1,367.1** | **$4,166.1** |
| *GAAP EBIT Margin (%)* | *7.8%* | *13.3%* | *17.6%* | *20.8%* | *23.6%* | *17.4%* |
| Less: Cash Taxes on EBIT (`26.0%`) | ($76.5) | ($148.1) | ($217.9) | ($285.3) | ($355.5) | ($1,083.2) |
| **NOPAT** | **$217.7** | **$421.4** | **$620.2** | **$811.9** | **$1,011.7** | **$3,082.9** |
| Plus: Depreciation & Amortization | $356.0 | $392.0 | $380.0 | $362.0 | $345.0 | $1,835.0 |
| *Memo: GAAP EBITDA (SBC Expensed)* | *$650.2* | *$961.5* | *$1,218.1* | *$1,459.1* | *$1,712.1* | *$6,001.1* |
| Less: Total Capital Expenditures (Campuses + Core) | ($252.8) | ($146.5) | ($124.1) | ($137.2) | ($150.7) | ($811.3) |
| Plus/(Less): Working Capital Cash Impact | ($78.4) | $12.2 | $10.7 | $10.9 | $10.9 | ($33.7) |
| **Unlevered Free Cash Flow (UFCF)** | **$242.5** | **$679.1** | **$886.8** | **$1,047.6** | **$1,216.9** | **$4,072.9** |
| *UFCF Margin (% of Revenue)* | *6.4%* | *15.8%* | *18.6%* | *19.9%* | *21.0%* | *17.0%* |
| EOY Discount Factor (`WACC = 8.73%`) | `0.9197` | `0.8459` | `0.7780` | `0.7155` | `0.6581` | — |
| **Present Value of Explicit UFCF** | **$223.1** | **$574.4** | **$689.9** | **$749.6** | **$800.8** | **$3,037.8** |

### Terminal Value, Equity Bridge & Diagnostic Disclosure

| Bridge Component ($M, except per-share) | Perpetuity Growth (`g = 2.75%`) | Exit Multiple (`16.5x` FY30E GAAP EBITDA) |
|---|---:|---:|
| PV of Explicit 5-Year UFCFs | $3,037.8 | $3,037.8 |
| Undiscounted Terminal Value | $20,919.7 | $28,250.2 |
| **PV of Terminal Value (EOY, `t = 5.0`)** | **$13,766.9** | **$18,590.9** |
| **Implied Enterprise Value (EV)** | **$16,804.7** | **$21,628.7** |
| *Terminal Value % of Enterprise Value* | *81.9%* | *86.0%* |
| Less: Total Gross Debt (Q3 2026 Carrying) | ($994.0) | ($994.0) |
| Less: Preferred Stock & NCI | ($17.0) | ($17.0) |
| Plus: Cash & Marketable Securities | $500.0 | $500.0 |
| **Implied Equity Value** | **$16,293.7** | **$21,117.7** |
| Fully Diluted Shares (TSM, M) | 403.49 | 403.49 |
| **Implied Share Price ($/sh)** | **$40.38** (`+15.6%`) | **$52.34** (`+49.9%`) |
| *Cross-Check Implied Multiple / Growth* | *12.2x FY30E GAAP EBITDA* | *4.05% implied perpetual `g`* |

**Terminal Value Concentration Diagnostic Disclosure:** Under our Base Case Perpetuity Growth DCF, Terminal Value accounts for **81.9% of Enterprise Value** (above the `50%–70%` mature-company diagnostic benchmark flagged by `validate_dcf.py`). We retain our fundamental `8.73%` WACC and conservative `2.75%` perpetuity growth rate without artificially tuning assumptions: the elevated TV share is economically driven by CoStar's **2026–2027 margin inflection** (FY26E UFCF is temporarily depressed at `$242.5M` by `$155M` final Richmond campus CapEx and H1 2026 `Homes.com` marketing, before expanding `5.0x` to `$1,216.9M` by FY30E). Notice that our Perpetuity Growth TV implies a highly conservative **12.2x FY30E GAAP EBITDA** (`~10.8x` Adjusted EBITDA)—far below vertical data/portal peers (`15.5x–19.6x`)—which is why our Exit Multiple DCF (`16.5x` FY30E GAAP EBITDA → `$52.34/sh`) and SOTP (`$50.81/sh`) provide essential upside cross-checks.

### Live 5×5 DCF Sensitivity Matrices (`DCF` Tab)

#### Table A: Perpetuity Growth Implied Share Price ($) — WACC × Terminal Growth (`g`)
| WACC \ Terminal `g` | 2.25% | 2.50% | **2.75% (Base)** | 3.00% | 3.25% |
|---|---:|---:|---:|---:|---:|
| **7.73% (-100 bps)** | $45.54 | $47.43 | $49.50 | $51.80 | $54.34 |
| **8.23% (-50 bps)** | $41.40 | $42.93 | $44.60 | **$46.40** | $48.43 |
| **8.73% (Base WACC)** | $37.86 | $39.11 | **[$40.38]** | $41.93 | $43.54 |
| **9.23% (+50 bps)** | $34.81 | **$35.70** | $36.93 | $38.13 | $39.44 |
| **9.73% (+100 bps)** | $32.16 | $33.03 | $33.94 | $34.93 | $36.01 |

*(Note: Exact center cell `E58 = $40.38` matches `DCF!C50` with `$0.00` variance; ±50bp WACC / ±25bp `g` range = `$35.70 – $46.40`.)*

#### Table B: Exit Multiple Implied Share Price ($) — WACC × FY30E GAAP EBITDA Multiple
| WACC \ Exit Mult. | 14.5x | 15.5x | **16.5x (Base)** | 17.5x | 18.5x |
|---|---:|---:|---:|---:|---:|
| **7.73% (-100 bps)** | $48.66 | $51.59 | $54.52 | $57.45 | $60.38 |
| **8.23% (-50 bps)** | $47.62 | $50.48 | $53.35 | **$56.39** | $59.08 |
| **8.73% (Base WACC)** | $46.61 | $49.48 | **[$52.34]** | $55.21 | $58.07 |
| **9.23% (+50 bps)** | $45.64 | **$48.45** | $51.25 | $54.05 | $56.86 |
| **9.73% (+100 bps)** | $44.71 | $47.45 | $50.19 | $52.94 | $55.68 |

---

## 4. Comparable Company Analysis (`Comparable Companies` Tab)

We benchmark CoStar against **10 live-verified public peers** spanning Global Digital Property/Auto Marketplaces (`ZG`, `RMV.L`, `G24.DE`, `REA.AX`, `AUTO.L`, `CARG`) and Proprietary Financial/Vertical Information Monopolies (`VRSK`, `SPGI`, `FDS`, `MORN`), all USD-normalized using live FX rates as of November 27–30, 2026 (`GBPUSD 1.3041`, `EURUSD 1.0886`, `AUDUSD 0.6615`):

| Company | Ticker | Mkt Cap ($M) | EV ($M) | LTM Rev ($M) | NTM Rev ($M) | LTM EBITDA ($M) | Gross Mgn | EBITDA Mgn | EV / NTM Rev | EV / LTM EBITDA |
|---|---|---:|---:|---:|---:|---:|---:|---:|---:|---:|
| Zillow Group | `ZG` | $6,662 | $6,432 | $2,858 | $3,084 | $218 | 72.5% | 7.6% | 2.1x | 29.5x |
| Rightmove plc | `RMV.L` | $4,918 | $4,880 | $573 | $630 | $383 | 100.0% | 66.9% | 7.7x | 12.7x |
| Scout24 SE | `G24.DE` | $6,266 | $6,929 | $802 | $929 | $406 | 75.5% | 50.7% | 7.5x | 17.1x |
| REA Group Ltd. | `REA.AX` | $14,079 | $13,869 | $1,308 | $1,338 | $656 | 65.7% | 50.1% | 10.4x | 21.2x |
| Auto Trader Group | `AUTO.L` | $5,241 | $5,711 | $809 | $870 | $527 | 79.9% | 65.1% | 6.6x | 10.8x |
| Verisk Analytics | `VRSK` | $26,076 | $30,151 | $3,177 | $3,435 | $1,537 | 70.2% | 48.4% | 8.8x | 19.6x |
| S&P Global | `SPGI` | $133,948 | $145,090 | $16,293 | $15,696 | $8,403 | 71.0% | 51.6% | 9.2x | 17.3x |
| FactSet Research | `FDS` | $11,329 | $12,606 | $2,476 | $2,777 | $900 | 50.6% | 36.4% | 4.5x | 14.0x |
| Morningstar | `MORN` | $8,614 | $9,949 | $2,621 | $2,830 | $719 | 63.1% | 27.4% | 3.5x | 13.8x |
| CarGurus | `CARG` | $2,894 | $2,911 | $994 | $1,097 | $281 | 92.1% | 28.3% | 2.7x | 10.4x |
| **Maximum** | — | — | — | — | — | — | **100.0%** | **66.9%** | **10.4x** | **29.5x** |
| **75th Percentile** | — | — | — | — | — | — | **78.8%** | **51.4%** | **8.5x** | **19.0x** |
| **Peer Median** | — | — | — | — | — | — | **71.8%** | **49.3%** | **7.0x** | **15.5x** |
| **25th Percentile** | — | — | — | — | — | — | **66.8%** | **30.3%** | **3.8x** | **13.0x** |
| **Minimum** | — | — | — | — | — | — | **50.6%** | **7.6%** | **2.1x** | **10.4x** |
| **CoStar Group (NTM FY27E)** | **`CSGP`** | **$14,090** | **$14,601** | **$3,674** | **$4,289** | **$1,136*** | **78.3%** | **26.5%*** | **3.4x** | **12.8x*** |

*\*CSGP NTM EBITDA shown on FY2027E Adjusted EBITDA (`$1,136.4M`) basis to reflect post-trough run-rate earnings after Q4 2026's `$285M` (`$1.14B` annualized) exit rate. Source: `yfinance` & `CSGP_Financial_Model_2026-11-30.xlsx`.*

**Implied Comps Valuation:** Applying the peer interquartile EV/EBITDA range (**25th `13.0x` / Median `15.5x` / 75th `19.0x`**) to CSGP's FY2027E Adjusted EBITDA (`$1,136.4M`) and deducting Net Debt + NCI (`$511.0M`) yields **$35.36 – $42.48 – $52.34/share**. Notably, CSGP currently trades at just **12.8x FY2027E Adjusted EBITDA** and **3.4x FY2027E Revenue**—below the 25th percentile of its peer group despite delivering superior double-digit organic growth (`14%` FY27E) and `78%+` gross margins.

---

## 5. Sum-of-the-Parts (`SOTP`) Valuation (`SOTP Valuation` Tab)

Because CoStar's consolidated P&L still masks the stark contrast between its high-margin Commercial Real Estate monopoly and its inflecting Residential Real Estate portfolio, SOTP is indispensable for revealing the market's mispricing:

| Segment | Valuation Metric | FY27E Metric ($M) | Low Mult. | Base Mult. | High Mult. | Low EV ($M) | Base EV ($M) | High EV ($M) |
|---|---|---:|---:|---:|---:|---:|---:|---:|
| **Commercial Real Estate Core** *(CoStar, LoopNet, STR, Matterport, Visual Lease)* | FY27E Adj. EBITDA | $812.5 | 15.5x | **17.5x** | 19.5x | $12,593.5 | **$14,218.5** | $15,843.5 |
| **Residential Real Estate** *(Apartments.com, Domain, Zonda, OnTheMarket, Homes.com)* | FY27E Revenue | $2,122.7 | 2.5x | **3.2x** | 4.0x | $5,306.8 | **$6,792.7** | $8,490.9 |
| **Total SOTP Enterprise Value** | — | — | — | — | — | **$17,900.3** | **$21,011.2** | **$24,334.4** |
| Less: Gross Debt (`$994.0M`) + NCI (`$17.0M`) + Cash (`$500.0M`) | — | — | — | — | — | ($511.0) | **($511.0)** | ($511.0) |
| **Implied SOTP Equity Value ($M)** | — | — | — | — | — | **$17,389.3** | **$20,500.2** | **$23,823.4** |
| **Implied SOTP Share Price ($/sh, `403.49M` shs)** | — | — | — | — | — | **$43.10** | **$50.81** | **$59.04** |

**The Asymmetric SOTP Proof:** Valuing Commercial Real Estate at `17.5x` FY27E Adjusted EBITDA (a discount to `VRSK 19.6x` and in line with `SPGI 17.3x` and `G24.DE 17.1x`) yields **$14,218.5M**—accounting for **97.4%** of CoStar's entire current Enterprise Value (`$14,601.0M`). That implies the market currently assigns just **$382.5M (`0.2x` FY27E revenue)** to the entire Residential Real Estate segment, even though CoStar paid **$2,727M in cash** for **Domain (`$1,912M`)** and **Zonda (`$815M`)** alone over the past 15 months—before even counting the multi-billion-dollar **Apartments.com** crown jewel or `Homes.com`'s `31,000+` agent subscriber base!

---

## 6. Bear / Base / Bull Scenario Analysis & Pending Vexcel Overlay

### Scenario Probability-Weighted Cross-Check `[ASSUMPTION]`

| Scenario | Prob. | FY25–30E Rev CAGR | FY28E Adj. EBITDA | FY30E GAAP EBIT Mgn | WACC / `g` / Exit | Blended Target | Implied Return | Weighted Contrib. |
|---|---:|---:|---:|---:|---|---:|---:|---:|
| **Bear Case (Case 1)** | 25% | 9.3% | $1,078.7M | 15.4% | 8.73% / 2.25% / 14.0x | **$32.00** | -8.4% | $8.00 |
| **Base Case (Case 2)** | 55% | 12.3% | $1,404.4M | 23.6% | 8.73% / 2.75% / 16.5x | **$45.00** | +28.9% | $24.75 |
| **Bull Case (Case 3)** | 20% | 15.1% | $1,762.0M | 31.0% | 8.73% / 3.00% / 19.0x | **$61.00** | +74.7% | $12.20 |
| **Probability-Weighted EV** | **100%** | — | — | — | — | **$44.95** | **+28.7%** | **$44.95 → $45.00** |

### Pending M&A Pro Forma Overlay — Vexcel Group (`$730M` Cash, Closing 1H 2027)
On October 26, 2026, CoStar agreed to acquire **Vexcel Group** (survey-grade aerial imagery & LiDAR, `$140M+` LTM revenue growing `>30% YoY`, `~20%` Adjusted EBITDA margin) for **$730M in cash** (`5.2x` LTM revenue / `~4.0x` FY27E revenue), expected to close in 1H 2027 pending HSR/foreign regulatory clearance (Form 8-K, October 27, 2026; Q3 2026 10-Q, Note 15). Because Q3 2026 cash stands at `$500M`, management plans to fund closing with cash on hand plus a temporary `~$450M` draw on its undrawn `$1.1B` revolving credit facility. Even including `$730M` of incremental net debt, pro forma FY2027E Net Debt / Adjusted EBITDA remains conservative at **~1.1x** (`($511M + $730M) / ($1,136M + $36M) = 1.06x`), fully repayable within 12–15 months out of surging FY27E–FY28E FCF (`$842M–$1,082M/yr`), while adding a high-growth AI aerial data moat that we treat as **NPV-neutral to modestly accretive** once cross-sold through CoStar's 2,000-person sales force.

---

## 7. Key Catalysts & Risks to Price Target

### Upcoming 12-Month Catalysts
1. **Q4 2026 Earnings & FY2027 Guidance (Late February 2027):** Confirmation of Q4 2026 Residential Adjusted EBITDA inflection (`$98M–$108M` guided in one quarter = `~$400M+` annualized run rate) and formal FY2027 guidance showcasing CFO Robin Rossmann's `$200M+` cost-reduction program.
2. **FY2027 CapEx Step-Down & FCF Surge (Q1–Q4 2027):** With the Richmond campus completed in July 2026, campus CapEx falls from `$579M` (FY24) and `$307M` (FY25) to `~$35M` in FY27E, lifting Levered FCF from `$41M` (FY25) to `$842M+` in FY27E.
3. **Vexcel HSR Antitrust Clearance & Closing (1H 2027):** Regulatory approval, clean revolver financing, and initial cross-sell roadmap for AI-derived property attributes across 500M properties.
4. **Remaining `$832M` Buyback Execution (Ongoing 2026–2027):** Continued opportunistic share repurchases under the `$1.5B` authorization following `16.5M` shares retired in 9M 2026.

### Primary Downside Risks to Target Price
- **Homes.com Traffic & Agent Churn Post-Marketing Cut:** Faster-than-expected organic traffic erosion or agent cancellations as national TV spend declines could push CoStar toward our **$32.00 Bear Case**.
- **Zillow–Redfin Rentals Pressure on `Apartments.com`:** Rising multifamily customer acquisition costs or slower net new bookings in U.S. rentals.
- **M&A Integration Fatigue & Leverage Perception:** Any stumble integrating Zonda (`$815M`) or Vexcel (`$730M`)—or renewed unbudgeted M&A—would delay multiple re-rating back toward the `15.5x` peer median.
- **Higher-for-Longer CRE Rate Stress:** A further spike in 10Y Treasury yields above `5.50%` would raise WACC by `+50–100 bps` (cutting DCF PGM by `$3.50–$6.50/sh`) and weigh on CRE brokerage seat growth.

---

*DRAFT — FOR INTERNAL ANALYST REVIEW ONLY (NOT INVESTMENT ADVICE). All forward projections are tagged `[ASSUMPTION]` and must be independently verified by a licensed research analyst prior to any external publication.*

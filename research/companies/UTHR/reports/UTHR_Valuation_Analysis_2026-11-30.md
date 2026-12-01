**DRAFT — FOR INTERNAL ANALYST REVIEW ONLY (NOT INVESTMENT ADVICE)**

# VALUATION ANALYSIS: United Therapeutics Corporation (NASDAQ: UTHR)

**Date:** November 30, 2026 (Market Anchor: November 27, 2026)  
**Prepared for Review By:** [ANALYST NAME — REVIEW REQUIRED]  
**Rating:** **Buy** | **Current Share Price (2026-11-27 Close):** **$597.72** | **12-Month Price Target:** **$705.00** (**+17.9%**)  
**52-Week Range:** $455.63 – $614.23 | **Market Cap (Fully Diluted, TSM):** $27,378.5M ($27.38B) | **Enterprise Value:** $23,842.8M ($23.84B)  
**Model Reference:** `research/companies/UTHR/models/UTHR_Financial_Model_2026-11-30.xlsx` (9 tabs, 1,366 live formulas, 0 errors)

---

## 1. EXECUTIVE VALUATION SUMMARY

We initiate coverage of **United Therapeutics Corporation (`NASDAQ: UTHR`)** with a **Buy** rating and a **12-month Price Target of $705.00** (blended raw value $706.10, rounded to nearest $5), implying **+17.9% upside** (+17.95% exact) from the November 27, 2026 closing price of **$597.72**. Our rating follows the standardized institutional threshold (`Buy >= +15.0%`, `Hold -10.0% to +15.0%`, `Sell <= -10.0%`).

Our valuation blends two institutional methodologies anchored directly to our live 3-statement financial model:
1. **Discounted Cash Flow — Perpetuity Growth (60% Weight):** **$705.21/share** (`+18.0%` upside; sensitivity range `$622.74 – $819.68` at ±50 bps WACC and ±50 bps `g`), using an **8.63% WACC** (gross-capitalization CAPM, 100% equity weight given $0 gross debt) and a **2.50% perpetuity terminal growth rate**, with **Stock-Based Compensation (SBC) strictly expensed** in GAAP EBIT and Unlevered FCF, and 100% of Organ Manufacturing R&D and CapEx burdened against cash flows.
2. **Trading Comparables — FY2027E EV/EBITDA (40% Weight):** **$707.42/share** (`+18.4%` upside; 25th–75th range `$654.20 – $810.95`), applying the 9-peer biopharmaceutical median multiple of **16.7x EV/EBITDA** to our Base Case FY2027E EBITDA of **$1,729.7 million** and adding **$3,535.7 million** of Q3 2026A cash and marketable securities ($77.19/share net cash).

| Valuation Methodology | Low ($/sh) | Base ($/sh) | High ($/sh) | Weight | Implied Upside (Base) | Weighted Base ($/sh) |
|---|---:|---:|---:|---:|---:|---:|
| **DCF — Perpetuity Growth (WACC 8.63%, g 2.50%)** | $622.74 | $705.21 | $819.68 | **60%** | +18.0% | $423.13 |
| **Trading Comps — FY2027E EV/EBITDA (15.3x–19.4x)** | $654.20 | $707.42 | $810.95 | **40%** | +18.4% | $282.97 |
| DCF — Exit Multiple Cross-Check (12.5x–14.5x FY31E) | $728.36 | $785.05 | $844.12 | 0% | +31.3% | $0.00 |
| Trading Comps — Forward P/E Cross-Check (Ex-Cash) | $488.16 | $544.98 | $578.62 | 0% | -8.8% | $0.00 |
| 52-Week Trading Range (Reference Only) | $455.63 | $597.72 | $614.23 | 0% | 0.0% | $0.00 |
| **Blended 12-Month Target Price (Raw / Rounded)** | **$635.32** | **$706.10** | **$816.19** | **100%** | **+17.9%** | **$705.00 (Rounded)** |

*Source: `UTHR_Financial_Model_2026-11-30.xlsx` (`Valuation Summary`, `DCF`, `Comparable Companies` tabs); Yahoo Finance as of 2026-11-27. All forward projections `[ASSUMPTION]`.*

At **$597.72**, the market values UTHR at just **13.8x FY2027E EV/EBITDA**—a **17% discount** to the 9-peer median of **16.7x**—despite UTHR's superior FY2027E EBITDA margin (**48.1%** vs. 33.4% peer median), re-monopolized PH-ILD franchise through 2042 following the October 13, 2026 Liquidia settlement, and two major 2027 FDA launch catalysts (*Nebulized Tyvaso* in IPF on April 26, 2027 and once-daily *ralinepag* in PAH post-ScinoPharm remediation), while assigning effectively **$0 option value** to UTHR's three clinical-stage Organ Manufacturing platforms (*UKidney*, *UThymoKidney*, *UHeart*, *miroliverELAP*).

---

## 2. WACC & CAPITAL STRUCTURE METHODOLOGY

We compute WACC strictly on a **gross-capitalization basis (`E + D + P`)** per institutional standards (never `Net Debt / EV`, which distorts WACC for net-cash companies). With **$0.0 million** in Total Gross Debt (the $2.5 billion 2025 Credit Agreement extended through April 2031 is completely undrawn as of September 30, 2026; ASC 842 operating lease liabilities are excluded because lease rent is fully expensed in UFCF) and **$0.0 million** in Preferred Stock, UTHR's capital structure is **100.0% Equity** and **WACC equals Cost of Equity (`Ke`) at 8.63%** (`8.6327%` exact):

| WACC Component | Symbol | Value | Source & Rationale |
|---|---|---:|---|
| Risk-Free Rate (10-Year US Treasury) | Rf | **4.94%** | Yahoo Finance `^TNX` closing yield on 2026-11-27 (4.936%) |
| Levered Equity Beta (Blume-Adjusted 5Y Monthly) | β | **0.6714** | 60-month regression vs. S&P 500 (`market_data.json`: raw 0.5072; Blume = 2/3 × 0.5072 + 1/3 × 1.0) |
| Equity Risk Premium (US Implied) | ERP | **5.50%** | Institutional US ERP (Damodaran / Duff & Phelps) `[ASSUMPTION]` |
| **Cost of Equity (CAPM = Rf + β × ERP)** | **Ke** | **8.63%** | 4.94% + 0.6714 × 5.50% = 8.6327% |
| Pre-Tax Cost of Debt | Kd | 5.94% | Rf + 100 bps investment-grade spread on undrawn 2025 Credit Agreement `[ASSUMPTION]` |
| Marginal Corporate Tax Rate | t | 22.00% | 21% Federal + ~1% net state / R&D credit adjusted (FY25A GAAP ETR = 22.1%) `[ASSUMPTION]` |
| After-Tax Cost of Debt | Kd(1-t) | 4.63% | 5.94% × (1 - 22.0%) |
| Market Value of Equity (Fully Diluted TSM) | E | $27,378.5M | $597.72 × 45.805M diluted shares (`100.00%` weight) |
| Total Gross Debt / Preferred Stock | D / P | $0.0M / $0.0M | Q3 2026 Form 10-Q Balance Sheet (`0.00%` weight) |
| **Weighted Average Cost of Capital (WACC)** | **WACC** | **8.63%** | **100.00% × 8.63% + 0.00% × 4.63% = 8.63%** |

*Source: `UTHR_Financial_Model_2026-11-30.xlsx` (`WACC` tab); Q3 2026 Form 10-Q; `market_data.json`.*

---

## 3. DISCOUNTED CASH FLOW (DCF) ANALYSIS

### 3.1 Explicit 5-Year Unlevered Free Cash Flow Projections (FY2027E–FY2031E)

Because our valuation date stamp is November 30, 2026 (only 31 days remaining in FY2026), we model FY2026E (`$3,236.7M` revenue, explicitly reflecting the Q3 2026 `$133.6M` Thymmune IPR&D charge, the November 3, 2026 `$525.0M` Arena ralinepag royalty buyout in R&D, and the October 13, 2026 `+$330.4M` Liquidia settlement gain in Other Income) as the base anchor year and discount **five full forward fiscal years (FY2027E–FY2031E)** using the **mid-year convention (`t = 0.5, 1.5, 2.5, 3.5, 4.5`)**. Stock-Based Compensation (~$162M–$188M/year) is **strictly expensed** in GAAP EBIT and is **never added back** to UFCF.

| Base Case UFCF Schedule ($M) `[ASSUMPTION]` | FY2026E | FY2027E | FY2028E | FY2029E | FY2030E | FY2031E | 5Y CAGR |
|---|---:|---:|---:|---:|---:|---:|---:|
| **Revenue** | **$3,236.7** | **$3,596.0** | **$4,201.0** | **$4,764.0** | **$5,199.0** | **$5,519.0** | **11.3%** |
| Gross Profit | $2,790.0 | $3,164.5 | $3,730.5 | $4,259.0 | $4,663.5 | $4,956.1 | 12.2% |
| *Gross Margin (%)* | *86.2%* | *88.0%* | *88.8%* | *89.4%* | *89.7%* | *89.8%* | *+360 bps* |
| Less: Research & Development (incl. Organ Mfg R&D) | $1,322.1 | $701.2 | $798.2 | $881.3 | $935.8 | $982.4 | — |
| Less: SG&A (incl. Embedded SBC — Strictly Expensed) | $695.9 | $845.1 | $957.8 | $1,048.1 | $1,117.8 | $1,159.0 | — |
| **Operating Income (GAAP EBIT)** | **$772.0** | **$1,618.2** | **$1,974.5** | **$2,329.6** | **$2,609.9** | **$2,814.7** | **14.8%*** |
| Less: Cash Taxes on EBIT (22.0% Marginal Rate) | — | $356.0 | $434.4 | $512.5 | $574.2 | $619.2 | — |
| **NOPAT** | — | **$1,262.2** | **$1,540.1** | **$1,817.1** | **$2,035.7** | **$2,195.5** | **14.8%*** |
| Plus: Depreciation & Amortization (D&A) | $100.3 | $111.5 | $126.0 | $142.9 | $150.8 | $160.1 | — |
| *Memo: EBITDA (GAAP EBIT + D&A; SBC Expensed)* | *$872.4* | *$1,729.7* | *$2,100.5* | *$2,472.5* | *$2,760.7* | *$2,974.7* | *14.5%** |
| Less: Capital Expenditures (CapEx) | $517.9 | $413.5 | $420.1 | $404.9 | $374.3 | $342.2 | — |
| Less: Change in Net Working Capital (8.0% of ΔRev) | — | $28.7 | $48.4 | $45.0 | $34.8 | $25.6 | — |
| **Unlevered Free Cash Flow (UFCF)** | — | **$931.4** | **$1,197.6** | **$1,510.0** | **$1,777.4** | **$1,987.7** | **20.9%*** |
| Mid-Year Discount Period (t) | — | 0.5 | 1.5 | 2.5 | 3.5 | 4.5 | — |
| Mid-Year Discount Factor (`WACC = 8.63%`) | — | 0.9594 | 0.8832 | 0.8130 | 0.7484 | 0.6889 | — |
| **PV of Explicit UFCF ($M)** | — | **$893.6** | **$1,057.7** | **$1,227.7** | **$1,330.2** | **$1,369.4** | **Sum: $5,878.6** |

*\*4-year CAGR (FY2027E–FY2031E) for EBIT, NOPAT, EBITDA, and UFCF to exclude one-time FY2026E Thymmune/Arena R&D items. Source: `UTHR_Financial_Model_2026-11-30.xlsx` (`DCF` tab).*

### 3.2 Terminal Value, Enterprise-to-Equity Bridge & TV Concentration Disclosure

- **Perpetuity Growth Method (Primary):** Applying `g = 2.50%` (strictly `< WACC` and `<=` long-run nominal GDP) to FY2031E UFCF (`$1,987.7M`) yields Undiscounted Terminal Value at mid-year `t = 4.5` of **$33,222.8 million** (`$1,987.7M × 1.025 / (8.6327% - 2.50%)`). Discounting consistently at mid-year `(1 + WACC)^4.5` yields **PV of Terminal Value = $22,888.0 million**.
  - **Enterprise Value:** `$5,878.6M + $22,888.0M = $28,766.6 million`.
  - **TV % of EV Diagnostic Disclosure (`79.6%`):** Terminal value accounts for **79.6%** of Base Case Enterprise Value—above the mature-company 50%–70% diagnostic band. Rather than artificially tuning WACC or `g`, we disclose explicitly that this concentration is economically driven by (i) the steep FY2027E–FY2031E commercial ramp of *Nebulized Tyvaso* in IPF/PPF and once-daily *ralinepag*, and (ii) front-loaded Organ Manufacturing R&D and CapEx depressing early-year UFCF. Crucially, the implied exit multiple compounded to `t = 5.0` is a conservative **11.6x FY2031E EBITDA**—a 30% discount to the 9-peer median of 16.7x!
- **Exit Multiple Method (Cross-Check):** Applying a conservative **13.5x** exit EV/EBITDA multiple to FY2031E EBITDA (`$2,974.7M`) and discounting **strictly at end-of-year `(1 + WACC)^5.0`** yields PV of Exit TV of `$26,545.2 million`, Enterprise Value of `$32,423.8 million`, and an **Implied Share Price of $785.05** (`+31.3%` upside)—validating that our primary Perpetuity DCF (`$705.21`) is conservative.
- **Complete Enterprise-to-Equity Bridge & TSM Diluted Shares:**
  - `Implied EV ($28,766.6M)` `- Gross Debt ($0.0M)` `- Preferred ($0.0M)` `- NCI ($0.0M)` `+ Cash & Marketable Securities ($3,535.7M: $1,188.9M Cash + $879.0M Current Mkt Inv + $1,467.8M Non-Current AFS Debt Securities per Q3 2026 10-Q)` `+ Non-Operating Equity Investments ($0.0M; conservatively excludes $90.1M illiquid private biotech stakes)` `= Implied Equity Value of $32,302.3 million`.
  - **Fully Diluted Shares (TSM at $597.72):** `42.589M` Basic (Q3 2026 10-Q cover, Oct 28, 2026) `+ 1.419M` Unvested RSUs (`$0` strike, 100% dilutive, Q3 10-Q Note 9) `+ 1.797M` Net ITM Option Dilution (`2.887M` options @ `$225.66` WAEP) `= 45.805M` Fully Diluted Shares.
  - **Base DCF Implied Share Price:** `$32,302.3M ÷ 45.805M = $705.21/share` (`+18.0%` upside). *(Note: Post-Q3 2026 announced cash outlays for the Nov 3 Arena buyout `-$525.0M` net of the Oct 19 Liquidia receipt `+$185.0M` and H1 2027 Liquidia receivables `+$145.4M` represent a net `-$194.6M` or `-$4.25/sh` impact, substantially offset by Q4 2026E organic FCF of `~$215M`, leaving year-end FY2026E Total Cash & Marketable Securities at `$3,430.2M`.)*

### 3.3 Live-Formula 5×5 Sensitivity Analysis (`WACC × Terminal Growth g`)

| Implied Share Price ($/sh) | g = 1.50% | g = 2.00% | **g = 2.50% (Base)** | g = 3.00% | g = 3.50% |
|---|---:|---:|---:|---:|---:|
| **WACC = 7.63% (-100 bps)** | $724.63 | $773.19 | $831.20 | $901.74 | $989.35 |
| **WACC = 8.13% (-50 bps)** | $674.25 | $714.82 | $762.60 | $819.68 | $889.08 |
| **WACC = 8.63% (Base)** | $630.97 | $665.29 | **$705.21** | $752.22 | $808.39 |
| **WACC = 9.13% (+50 bps)** | $593.38 | $622.74 | $656.51 | $695.80 | $742.06 |
| **WACC = 9.63% (+100 bps)** | $560.45 | $585.78 | $614.67 | $647.91 | $686.57 |

*Source: `UTHR_Financial_Model_2026-11-30.xlsx` (`DCF` tab, rows 72–77; 100% live `SUMPRODUCT` formulas, center cell `E75 = $705.21` exact match).*

---

## 4. COMPARABLE COMPANY ANALYSIS

We benchmark UTHR against **nine profitable rare-disease and large-cap biopharmaceutical peers** (`VRTX`, `REGN`, `INCY`, `BMRN`, `ALNY`, `EXEL`, `GILD`, `AMGN`, `BIIB`), all synchronized to **November 27, 2026 closing prices** with full Enterprise Value constructed uniformly as `Market Cap + Total Gross Debt - Cash & Short-Term Investments`. *(Note: argenx SE `ARGX` is excluded from peer summary statistics due to a raw feed EUR/USD EV distortion and extreme growth-outlier profile at 30.3x EV/EBITDA.)*

| Company (Ticker) | Price ($) | Mkt Cap ($M) | Enterprise Value ($M) | LTM Rev ($M) | Rev Gr (%) | Gross Margin | EBITDA Margin | EV / LTM Rev | EV / LTM EBITDA | Fwd P/E (NTM) |
|---|---:|---:|---:|---:|---:|---:|---:|---:|---:|---:|
| Vertex Pharmaceuticals (VRTX) | $534.57 | $135,534 | $135,709 | $12,952 | 11.8% | 54.8% | 39.4% | 10.5x | 26.6x | 26.8x |
| Regeneron Pharmaceuticals (REGN) | $992.14 | $100,832 | $94,238 | $16,896 | 36.3% | 46.7% | 33.4% | 5.6x | 16.7x | 13.7x |
| Incyte Corporation (INCY) | $122.63 | $24,996 | $21,179 | $6,011 | 14.0% | 56.0% | 33.9% | 3.5x | 10.4x | 14.3x |
| BioMarin Pharmaceutical (BMRN) | $67.94 | $13,161 | $16,615 | $3,655 | 32.0% | 53.2% | 23.4% | 4.5x | 19.4x | 10.8x |
| Alnylam Pharmaceuticals (ALNY) | $162.70 | $21,792 | $21,201 | $5,013 | 16.7% | 77.3% | 20.6% | 4.2x | 20.5x | 16.4x |
| Exelixis, Inc. (EXEL) | $67.61 | $16,498 | $15,768 | $2,497 | 10.2% | 96.3% | 41.3% | 6.3x | 15.3x | 15.8x |
| Gilead Sciences (GILD) | $177.00 | $219,540 | $237,819 | $30,988 | 6.8% | 79.9% | 47.3% | 7.7x | 16.2x | 17.4x |
| Amgen Inc. (AMGN) | $474.08 | $256,435 | $297,252 | $38,903 | 8.5% | 72.5% | 45.3% | 7.6x | 16.9x | 18.9x |
| Biogen Inc. (BIIB) | $264.20 | $39,054 | $45,552 | $10,297 | 10.6% | 75.8% | 32.1% | 4.4x | 13.8x | 16.3x |
| **Maximum** | — | — | — | — | **36.3%** | **96.3%** | **47.3%** | **10.5x** | **26.6x** | **26.8x** |
| **75th Percentile** | — | — | — | — | **16.7%** | **77.3%** | **41.3%** | **7.6x** | **19.4x** | **17.4x** |
| **Peer Median** | — | — | — | — | **11.8%** | **72.5%** | **33.9%** | **5.6x** | **16.7x** | **16.3x** |
| **25th Percentile** | — | — | — | — | **10.2%** | **54.8%** | **32.1%** | **4.4x** | **15.3x** | **14.3x** |
| **Minimum** | — | — | — | — | **6.8%** | **46.7%** | **20.6%** | **3.5x** | **10.4x** | **10.8x** |
| **UTHR (LTM Q3 2026A)** | **$597.72** | **$27,379** | **$23,843** | **$3,188** | **0.2%** | **86.3%** | **44.5%** | **7.5x** | **16.8x** | **19.2x** |
| **UTHR (FY2027E Base)** | **$597.72** | **$27,379** | **$23,843** | **$3,596** | **11.1%** | **88.0%** | **48.1%** | **6.6x** | **13.8x** | **19.2x** |

*Source: `UTHR_Financial_Model_2026-11-30.xlsx` (`Comparable Companies` tab); Yahoo Finance 2026-11-27 closing prices (`market_data.json`). UTHR LTM EBITDA = $1,417.1M (GAAP EBIT $1,321.1M + D&A $96.0M); FY2027E EBITDA = $1,729.7M; FY2027E Diluted EPS = $31.20.*

**Relative Valuation Interpretation:** Applying the peer median **16.7x EV/EBITDA** (`25th: 15.3x`, `75th: 19.4x`) to UTHR's FY2027E EBITDA of **$1,729.7 million** plus $3,535.7 million in Cash & Marketable Securities yields **$707.42/share** (range **$654.20 – $810.95**). Notably, UTHR's FY2027E EBITDA margin (**48.1%**) exceeds the highest peer in the entire 9-company cohort (Gilead at 47.3%) and beats the peer median (33.9%) by **+1,420 bps**, while its 11.3% 5-year revenue CAGR matches the peer median (11.8%) with zero debt—justifying at least peer-median valuation multiples. On an ex-cash Forward P/E cross-check (backing out after-tax interest income from FY2027E EPS to avoid double-counting cash, applying peer median 16.3x, and adding back $77.19/share net cash), implied value is **$544.98/share** ($488.16–$578.62)—reflecting the higher GAAP R&D burden of Organ Manufacturing (~$250M+/year expensed through EPS with $0 near-term earnings contribution).

---

## 5. SCENARIO ANALYSIS (BEAR / BASE / BULL)

| Scenario `[ASSUMPTION]` | Prob. Weight | FY26E–31E Rev CAGR | FY2031E Rev ($M) | FY2031E EBITDA ($M) | FY2031E EBITDA Margin | Term. `g` | DCF Implied Price ($/sh) | Implied Return | Weighted Contrib. |
|---|---:|---:|---:|---:|---:|---:|---:|---:|---:|
| **Bear Case (Case = 1)** | 20% | 3.6% | $3,871.0 | $1,803.9 | 46.6% | 2.00% | **$425.79** | -28.8% | $85.16 |
| **Base Case (Case = 2)** | 60% | 11.3% | $5,519.0 | $2,974.7 | 53.9% | 2.50% | **$705.21** | +18.0% | $423.13 |
| **Bull Case (Case = 3)** | 20% | 16.9% | $7,079.0 | $4,120.0 | 58.2% | 3.00% | **$1,023.44** | +71.2% | $204.69 |
| **Probability-Weighted EV** | **100%** | **10.9%** | **$5,499.8** | **$2,969.6** | **54.0%** | — | **$712.97** | **+19.3%** | **$712.97** |

*Source: `UTHR_Financial_Model_2026-11-30.xlsx` (`Scenarios` tab). All three scenarios verified at $0.00 Balance Sheet check and $0.00 Cash Tie-Out check.*

- **Bear Case ($425.79, -28.8%):** Slow IPF uptake due to 4x-daily nebulizer burden and payer step-edits through generic pirfenidone / *Jascayd*; ScinoPharm CRL delays ralinepag >12 months into H2 2028; steeper *Yutrepia* and *Winrevair* PAH share erosion; elevated R&D (20%+) and SG&A (24%).
- **Base Case ($705.21, +18.0%):** FDA approves Nebulized Tyvaso for IPF on April 26, 2027 with solid add-on adoption; Liquidia's PH-ILD exit restores Tyvaso DPI double-digit growth; ~6-month ralinepag CRL buffer shifts commercial launch to Q1 2028E (zero royalties post-Arena buyout); *TETON-PPF* supports H2 2028 expansion; $1.2B–$1.4B/year buybacks retire ~14% of shares by FY2031E; minimal FY2031E Organ Manufacturing revenue ($25M nominal).
- **Bull Case ($1,023.44, +71.2%):** Rapid IPF/PPF penetration backed by *Tyvaso DPI* IPF Phase 3 follow-on; ScinoPharm clears cGMP in time for on-time June 2027 ralinepag approval; early positive *EXPAND* (*UKidney*) BLA pathway validates $100M+ initial FY2031E organ revenue and multi-billion-dollar terminal runway.

---

## 6. KEY CATALYSTS & RISKS TO PRICE TARGET

### Key Dated Catalysts (Next 12–18 Months)
1. **Q4 2026 / FY2026 Earnings & ASR Execution (February 2027):** Final settlement of the September 2026 ASR, initial deployment under the October 2026 $2.0 billion repurchase authorization, and first full quarter post-Liquidia PH-ILD label removal.
2. **Nebulized Tyvaso IPF sNDA FDA PDUFA Date (April 26, 2027):** Landmark regulatory decision unlocking a ~100,000-patient U.S. IPF market at 95%+ product gross margins; accompanied by Liquidia's final $72.7M settlement installment (April 30, 2027).
3. **Ralinepag PAH NDA FDA PDUFA Date (June 24, 2027):** Resolution of ScinoPharm Taiwan OAI inspection status or CRL timeline confirmation; EMA regulatory review progress for Nebulized Tyvaso IPF (Grupo Ferrer MAA accepted Oct 2026).
4. **TETON-PPF Phase 3 Topline Data Readout (2H 2027):** 754-patient pivotal trial targeting ~200,000 U.S. PPF patients—potential 2x expansion of UTHR's fibrotic lung franchise.
5. **Organ Manufacturing Clinical Milestones (2027):** Interim safety/graft-survival updates from *EXPAND* (*UKidney*), *EXTEND* (*UThymoKidney*), *EXPRESS* (*UHeart*), and Phase 2 initiation of *miroliverELAP*.

### Key Downside Risks to Our $705.00 Target
1. **IPF Regulatory/Reimbursement Friction:** Any FDA label restriction or unfavorable Medicare Part B/D coverage decision for Nebulized Tyvaso in IPF (~$100–$180/sh downside risk).
2. **Extended Ralinepag Manufacturing Delay:** Prolonged ScinoPharm OAI remediation delaying launch beyond 2028 (~$35–$55/sh downside).
3. **Accelerated PAH Erosion & IRA/MFN Pricing Pressure:** Faster *Winrevair*/*Yutrepia* share capture in Group 1 PAH or federal MFN price caps compressing net treprostinil realizations (~$60–$110/sh downside).
4. **Discount Rate Expansion:** A +100 bps rise in WACC (to 9.63%) lowers Base DCF value from $705.21 to $614.67 (-$90.54/share).

---

*DRAFT — FOR INTERNAL ANALYST REVIEW ONLY (NOT INVESTMENT ADVICE). Prepared for Review By: [ANALYST NAME — REVIEW REQUIRED].*

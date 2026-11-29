**DRAFT — FOR INTERNAL ANALYST REVIEW ONLY (NOT INVESTMENT ADVICE)**

# VALUATION ANALYSIS: Walmart Inc. (NASDAQ: WMT)

- **Date:** November 28, 2026
- **Prepared for Review By:** `[ANALYST NAME — REVIEW REQUIRED]`
- **Rating:** **SELL** *(Standardized Scale: Buy ≥ +15%, Hold -10% to +15%, Sell ≤ -10%)*
- **Current Share Price:** **$133.13** *(Market Close, November 27, 2026 — Walmart IR)*
- **12-Month Price Target:** **$108.00** *(Rounded from $107.71 Blended Target)*
- **Implied Price Return:** **-18.9%** | **Forward Dividend Yield:** **0.74%** *($0.99/sh FY2027)* | **12M Expected Total Return:** **-18.1%**
- **Scenario Range (Bear / Base / Bull):** **$74.08 / $107.71 / $136.52** *(Probability-Weighted Expected Value: $105.06)*
- **Linked Financial Model:** `research/companies/WMT/models/WMT_Financial_Model_2026-11-28.xlsx` *(9 tabs, 1,312 live formulas, `recalc_xlsx.py` PASS / `validate_dcf.py` PASS)*

---

## 1. Executive Valuation Summary

Walmart Inc. (`NASDAQ: WMT`) is an extraordinary operational franchise—commanding a 5.0/5.0 omnichannel grocery moat, $745.2 billion in trailing-twelve-month revenue (LTM Q3 FY2027), 15.4% Return on Investment, and a rapidly compounding high-margin ecosystem led by Walmart Connect advertising (+37% U.S. in Q3 FY2027) and recurring membership fees (+17% globally). Yet **great companies are not automatically great stocks at any price**. Following a +26.8% 52-week rally and its January 2026 inclusion in the Nasdaq-100 Index, WMT trades at **$133.13** per share—representing **46.2x FY2027E Adjusted EPS ($2.88)**, **40.5x FY2028E Adjusted EPS ($3.29)**, **20.3x NTM EV/EBITDA**, and **~81x LTM Free Cash Flow**—against a **4.94% 10-year U.S. Treasury yield**.

Every fundamental valuation methodology in our institutional framework points materially below the current share price:
- **DCF — Perpetuity Growth (30% weight):** **$79.14/share** (Low–High range **$66.83 – $96.56** at WACC `7.39%` and terminal growth `g = 3.00%`). Even modeling steady-state EBIT margin expansion from 4.18% (FY2026A) to 5.39% (FY2031E) and CapEx tapering from 4.00% to 2.90% of net sales, intrinsic unlevered cash flows cannot mathematically support a $1.12 trillion enterprise value at a ~5% risk-free rate.
- **DCF — Exit EV/EBITDA Multiple (35% weight):** **$119.55/share** (Low–High range **$107.77 – $131.87** at `18.5x` FY2031E EBITDA of `$70.1B`, strictly discounted end-of-year at `N = 5.0`).
- **Trading Comps — NTM EV/EBITDA (20% weight):** **$124.34/share** at a quality-adjusted **`19.0x`** NTM EV/EBITDA multiple (Range **$89.76 – $141.59**, spanning Peer 75th percentile `14.0x` to quality bull `21.5x`).
- **Trading Comps — NTM P/E (15% weight):** **$115.05/share** at a quality-adjusted **`35.0x`** FY2028E EPS of `$3.29` (Range **$63.12 – $131.48**, spanning Peer Median `19.2x` to `40.0x`).

Blending these four methodologies yields a **12-Month Target Price of $108.00** (-18.9% price return; **-18.1% total return** including the $0.99 dividend), warranting a **SELL** rating under our standardized institutional scale. Our **$105.06** probability-weighted scenario value (25% Bear `$74.08`, 55% Base `$107.71`, 20% Bull `$136.52`) closely corroborates the $108.00 target. We would constructively revisit Walmart as a core long-term compounder upon a valuation reset into the **$100–$105 entry zone** (~30x–32x forward EPS).

---

## 2. WACC Build (Gross-Capitalization Methodology)

Per institutional DCF standards, WACC is constructed on **gross capitalization (`E + D + P`)** using November 27, 2026 market yields and Q3 FY2027 balance-sheet debt (`$64,292M`, excluding ASC 842 operating lease obligations because operating lease rent is already expensed in GAAP EBIT/UFCF; Noncontrolling Interest of `$6,538M` is excluded from parent WACC and deducted in the equity bridge):

| WACC Component | Value | Basis / Source |
|---|---:|---|
| Risk-Free Rate ($R_f$) | **4.94%** | 10-Year U.S. Treasury yield close, Nov 27, 2026 (YCharts / Morningstar) |
| Equity Beta ($\beta$) | **0.53** | 5-Year monthly beta vs. S&P 500 (S&P Global Market Intelligence, Nov 27, 2026) |
| Equity Risk Premium (ERP) | **5.00%** | Institutional U.S. implied ERP `[ASSUMPTION]` |
| Size / Specific Risk Premium | **0.00%** | $1.06T mega-cap AA-rated issuer `[ASSUMPTION]` |
| **Cost of Equity ($K_e$)** | **7.59%** | `4.94% + 0.53 × 5.00%` |
| Pre-Tax Cost of Debt ($K_d$) | **5.40%** | 10Y UST `4.94%` + `46 bps` AA/Aa2/AA spread (Fitch AA affirmed Oct 2, 2026) |
| Marginal Corporate Tax Rate ($t$) | **24.00%** | FY2027 guidance midpoint (`23.5%–24.5%`, Q3 FY27 Form 8-K) |
| **After-Tax Cost of Debt** | **4.10%** | `5.40% × (1 - 24.0%)` |
| Market Cap ($E$) / Weight | **$1,061,472M / 94.29%** | `$133.13 × 7,973.2M` fully diluted shares (`7,920M` basic + `53.2M` RSUs/PSUs) |
| Gross Debt ($D$) / Weight | **$64,292M / 5.71%** | Q3 FY27 BS (`ST Borr + LTD + Finance Leases`; ex-operating leases) |
| Preferred Stock ($P$) / Weight | **$0M / 0.00%** | FY26 Form 10-K Note 3 (none issued or outstanding) |
| **Weighted Average Cost of Capital (WACC)** | **7.39%** | `(94.29% × 7.59%) + (5.71% × 4.10%)` — Named Range `DCF_WACC` |

*Source: `WMT_Financial_Model_2026-11-28.xlsx` (`WACC` tab).*

---

## 3. Discounted Cash Flow (DCF) Valuation

### Operating & Unlevered Free Cash Flow Projections (Base Case `[ASSUMPTION]`)

All explicit UFCF inputs link live from the integrated 3-statement model (`Income Statement`, `Cash Flow Statement`, `Balance Sheet`), retaining Stock-Based Compensation (`~0.50%` of revenue, `$3.8B–$4.5B/yr`) as a real economic operating expense:

| Metric ($M, except per-share) | FY2026A | FY2027E | FY2028E | FY2029E | FY2030E | FY2031E | 5Y CAGR / Sum |
|---|---:|---:|---:|---:|---:|---:|---:|
| **Total Revenues** | **$713,163** | **$754,088** | **$790,374** | **$826,518** | **$862,518** | **$897,843** | **4.7% CAGR** |
| *YoY Revenue Growth (%)* | *4.7%* | *5.7%* | *4.8%* | *4.6%* | *4.4%* | *4.1%* | — |
| **GAAP Operating Income (EBIT)** | **$29,825** | **$33,685** | **$37,444** | **$41,147** | **$44,862** | **$48,393** | **10.2% CAGR** |
| *GAAP Operating Margin (%)* | *4.18%* | *4.47%* | *4.74%* | *4.98%* | *5.20%* | *5.39%* | *+121 bps* |
| Less: Cash Taxes on EBIT | — | $(7,748) | $(8,987) | $(9,875) | $(10,767) | $(11,614) | — |
| **NOPAT** | — | **$25,937** | **$28,457** | **$31,272** | **$34,095** | **$36,779** | **$156,541** |
| Plus: Depreciation & Amortization | $14,203 | $16,041 | $17,582 | $19,189 | $20,608 | $21,705 | $95,125 |
| Less: Capital Expenditures | $(26,642) | $(29,844) | $(28,521) | $(27,355) | $(26,399) | $(25,692) | $(137,811) |
| Plus: Working Capital Cash Flow | $752 | $1,484 | $1,630 | $1,714 | $1,547 | $1,624 | $7,999 |
| **Unlevered Free Cash Flow (UFCF)** | — | **$13,618** | **$19,148** | **$24,820** | **$29,851** | **$34,417** | **$121,854** |
| *Memo: GAAP EBITDA* | *$44,028* | *$49,726* | *$55,025* | *$60,336* | *$65,470* | *$70,099* | *9.7% CAGR* |
| *Mid-Year Discount Period ($t - 0.5$)* | — | *0.5* | *1.5* | *2.5* | *3.5* | *4.5* | — |
| **PV of Explicit UFCF (at 7.39% WACC)** | — | **$13,142** | **$17,207** | **$20,768** | **$23,259** | **$24,970** | **$99,346** |

*Source: `WMT_Financial_Model_2026-11-28.xlsx` (`Income Statement`, `Cash Flow Statement`, `DCF` tabs).*

### Terminal Value & Enterprise-to-Equity Valuation Bridge

| Bridge Component ($M except per-share) | Perpetuity Growth (Primary) | Exit Multiple (Cross-Check) | Discounting / Methodology Note |
|---|---:|---:|---|
| Terminal Parameter | **g = 3.00%** | **18.5x FY31E EBITDA** | Strictly `g < WACC` (`3.00% < 7.39%`) & `g <= 3.5%` |
| PV of Explicit UFCFs (FY27E–FY31E) | $99,346 | $99,346 | Mid-year (`0.5` to `4.5`) |
| Undiscounted Terminal Value | $807,348 | $1,296,837 | `UFCF5*(1+g)/(WACC-g)` vs. `EBITDA5 × 18.5x` |
| Terminal Discount Factor | 0.7255 | 0.7001 | **Mid-Year (`N-0.5=4.5`)** vs. **End-of-Year (`N=5.0`)** |
| **PV of Terminal Value** | **$585,742** | **$907,920** | Perpetuity TV = **85.5% of EV** (see diagnostic below) |
| **Implied Enterprise Value (EV)** | **$685,088** | **$1,007,266** | Implied FY27E EV/EBITDA: `13.8x` vs. `20.3x` |
| Less: Total Gross Debt (ex-Op Leases) | $(64,292) | $(64,292) | Q3 FY27 BS (`Balance Sheet!F45`) |
| Less: Preferred Stock | $0 | $0 | FY26 10-K Note 3 |
| Less: Noncontrolling Interest | $(6,538) | $(6,538) | Q3 FY27 BS (`$293M` Redeemable + `$6,245M` Nonredeemable) |
| Plus: Cash & Cash Equivalents | $13,432 | $13,432 | Q3 FY27 BS (`Balance Sheet!F6`) |
| Plus: Equity Investments (L1 + L2) | $3,300 | $3,300 | Q2 FY27 10-Q `$3,641M` less Q3 `$341M` fair-value loss `[ASSUMPTION]` |
| **Implied Equity Value** | **$630,990** | **$953,168** | — |
| Fully Diluted Shares (M) | 7,973.2 | 7,973.2 | `7,920.0M` Q3 basic + `53.2M` unvested RSUs/PSUs |
| **Implied Share Price ($)** | **$79.14** | **$119.55** | **-40.6% (Perpetuity) / -10.2% (Exit Multiple)** |

*TV % of EV Diagnostic Disclosure:* Under Perpetuity Growth, PV of Terminal Value represents **85.5% of Implied EV**—above the 50%–70% mature-company diagnostic benchmark flagged by `validate_dcf.py`. Per strict valuation discipline, we **do not** artificially tune WACC or `g` to compress this ratio. The elevated terminal share is economically driven by Walmart's front-loaded FY2027E–FY2029E automation CapEx cycle ($29.8B–$27.4B/year, suppressing explicit-period UFCF) combined with Walmart's low 7.39% WACC. We explicitly cross-check this intrinsic cash-flow floor ($79.14) against both our Exit Multiple DCF ($119.55, which implies a 4.5% perpetual growth rate) and public trading comparables ($82.35–$124.34).

### Live-Formula 5×5 Sensitivity Tables

**Table A: Perpetuity Growth DCF Implied Share Price ($) — WACC vs. Terminal Growth Rate ($g$)**

| WACC \ Terminal $g$ | **2.50%** | **2.75%** | **3.00% (Base)** | **3.25%** | **3.50%** |
|---|---:|---:|---:|---:|---:|
| **6.39% (-100 bps)** | $92.06 | $98.19 | $105.23 | $113.38 | $122.95 |
| **6.89% (-50 bps)** | $80.50 | $85.20 | $90.50 | $96.54 | $103.46 |
| **7.39% (Base WACC)** | $71.31 | $75.01 | **$79.14** | $83.76 | $88.98 |
| **7.89% (+50 bps)** | $63.83 | $66.81 | $70.10 | $73.75 | $77.81 |
| **8.39% (+100 bps)** | $57.62 | $60.07 | $62.75 | $65.69 | $68.92 |

**Table B: Exit Multiple DCF Implied Share Price ($) — WACC vs. Terminal FY31E EV/EBITDA**

| WACC \ Exit EV/EBITDA | **15.5x** | **17.0x** | **18.5x (Base)** | **20.0x** | **21.5x** |
|---|---:|---:|---:|---:|---:|
| **6.39% (-100 bps)** | $105.98 | $115.66 | $125.33 | $135.01 | $144.68 |
| **6.89% (-50 bps)** | $103.50 | $112.95 | $122.40 | $131.85 | $141.30 |
| **7.39% (Base WACC)** | $101.08 | $110.31 | **$119.55** | $128.78 | $138.01 |
| **7.89% (+50 bps)** | $98.73 | $107.75 | $116.77 | $125.79 | $134.81 |
| **8.39% (+100 bps)** | $96.44 | $105.26 | $114.07 | $122.89 | $131.70 |

*Note: Every single cell in Table A (even at 6.39% WACC and 3.50% terminal growth = $122.95) sits below WMT's $133.13 current share price, illustrating the magnitude of growth expectations embedded in the market price.*

---

## 4. Comparable Company Analysis

We benchmark Walmart against six primary U.S. retail, omnichannel, club, and grocery peers using November 25–27, 2026 market prices and S&P Global Market Intelligence / SEC EDGAR financials (`Comparable Companies` tab):

| Company (Ticker) | Share Price | Market Cap ($B) | EV ($B) | LTM EBITDA % | NTM EV/EBITDA | NTM P/E |
|---|---:|---:|---:|---:|---:|---:|
| Amazon.com (`AMZN`) | $254.12 | $2,747.3B | $2,937.9B | 23.0% | 13.8x | 25.7x |
| Costco Wholesale (`COST`) | $1,097.81 | $486.5B | $475.4B | 4.7% | 30.7x | 48.2x |
| Target Corp (`TGT`) | $172.21 | $78.0B | $92.6B | 8.1% | 9.9x | 17.9x |
| The Kroger Co. (`KR`) | $69.36 | $41.0B | $63.4B | 5.4% | 7.8x | 13.0x |
| BJ's Wholesale (`BJ`) | $101.68 | $12.8B | $15.5B | 4.3% | 14.1x | 20.5x |
| Dollar General (`DG`) | $138.84 | $30.6B | $44.8B | 8.2% | 12.0x | 17.4x |
| **Maximum** | — | **$2,747.3B** | **$2,937.9B** | **23.0%** | **30.7x** | **48.2x** |
| **75th Percentile** | — | **$384.3B** | **$379.7B** | **8.2%** | **14.0x** | **24.4x** |
| **Median** | — | **$59.5B** | **$78.0B** | **6.8%** | **12.9x** | **19.2x** |
| **25th Percentile** | — | **$33.2B** | **$49.5B** | **4.9%** | **10.4x** | **17.5x** |
| **Minimum** | — | **$12.8B** | **$15.5B** | **4.3%** | **7.8x** | **13.0x** |
| **Walmart Inc. (`WMT`)** | **$133.13** | **$1,061.5B** | **$1,115.6B** | **6.6%** | **20.3x** | **40.5x** |

*Sources: SEC Form 10-K/10-Q/8-K filings; StockAnalysis / S&P Global Market Intelligence as of November 25–27, 2026.*

**Relative Valuation Takeaway:** Walmart trades at a **+57% NTM EV/EBITDA premium** (`20.3x` vs. `12.9x` peer median) and a **+111% NTM P/E premium** (`40.5x` vs. `19.2x` median), trailing only Costco (`30.7x` EV/EBITDA / `48.2x` P/E). While Walmart clearly merits a structural premium over Target (`9.9x`), Kroger (`7.8x`), and Dollar General (`12.0x`) due to its 21% grocery share, 15.4% ROI, and 37% U.S. ad growth, we believe a **quality-adjusted fair multiple of `19.0x` NTM EV/EBITDA ($124.34/sh) and `35.0x` NTM P/E ($115.05/sh)** properly reflects both Walmart's improved profit mix and its lower ROIC (15.3% vs. Costco's 35.8%) and heavier CapEx burden. Precedent M&A transactions are excluded (0% weight) because Walmart's $1.06T scale and 44.1% Walton family voting control make a takeover inapplicable.

---

## 5. Valuation Reconciliation, Scenarios & Catalysts

### Blended 12-Month Target Price Reconciliation

| Valuation Methodology | Low ($) | Base ($) | High ($) | Weight | Weighted Base ($) | Base vs. Current |
|---|---:|---:|---:|---:|---:|---:|
| DCF — Perpetuity Growth (`7.39%` WACC, `3.00%` $g$) | $66.81 | $79.14 | $96.54 | 30% | $23.74 | -40.6% |
| DCF — Exit EV/EBITDA Multiple (`18.5x` FY31E) | $107.75 | $119.55 | $131.85 | 35% | $41.84 | -10.2% |
| Trading Comps — NTM EV/EBITDA (`14.0x–21.5x`) | $89.76 | $124.34 | $141.59 | 20% | $24.87 | -6.6% |
| Trading Comps — NTM P/E (`19.2x–40.0x` FY28E) | $63.12 | $115.05 | $131.48 | 15% | $17.26 | -13.6% |
| 52-Week Trading Range *(Reference Only)* | $98.88 | $133.13 | $135.16 | 0% | $0.00 | 0.0% |
| **Blended 12-Month Target Price** | **$85.17** | **$107.71** | **$123.14** | **100%** | **$107.71 → $108.00** | **-18.9%** |

### Scenario Probability-Weighted Cross-Check

| Scenario | Prob. | FY26–31E Rev CAGR | FY31E EBIT Margin | FY31E EPS | Implied Target | Weighted Contrib. |
|---|---:|---:|---:|---:|---:|---:|
| **Bear Case (`Case=1`)** | 25% | 3.09% | 4.23% | $3.09 | $74.08 | $18.52 |
| **Base Case (`Case=2`)** | 55% | 4.71% | 5.39% | $4.48 | $107.71 | $59.24 |
| **Bull Case (`Case=3`)** | 20% | 5.81% | 6.38% | $5.76 | $136.52 | $27.30 |
| **Probability-Weighted Value** | **100%** | — | — | — | — | **$105.06 (-21.1%)** |

### Key Catalysts & Upside/Downside Triggers (Next 12 Months)
1. **Q4 FY2027 Earnings & FY2028 Initial Guidance (February 18, 2027):** Critical test of whether management guides FY2028 constant-currency operating income growth above 8%–10% while lapping Q2 FY2027's ~$2.9B IEEPA tariff refund and absorbing Sam's Club $120 bundle fee allocation headwinds.
2. **Walmart Connect + VIZIO + Vibe.co Ad Acceleration:** Sustaining 30%+ U.S. retail media/CTV growth toward $8.5B–$9.0B in FY2028 is essential to defend WMT's 40x+ forward P/E.
3. **CapEx Peak vs. FCF Inflection:** Evidence that CapEx moderates from 4.0% of sales in FY2027E toward 3.5%–3.6% in FY2028E would unlock $22B+ annual FCF and narrow the gap between Perpetuity DCF and market price.
4. **PhonePe IPO Catalyst / SBC Overhang:** A potential PhonePe public listing in India could crystallize hidden international asset value but may also trigger recognition of a portion of the ~$3B unrecognized subsidiary SBC disclosed in FY2026 10-K Note 3.
5. **Upside Risk to Our SELL Call:** Should 10-year Treasury yields fall sharply below 4.0% (lowering WMT's WACC toward 6.4%) while Walmart sustains >12% annual EPS compounding and Costco-like 45x+ multiple persistence, shares could reach our Bull Case ($136.52+).

---
*Disclaimer: DRAFT — FOR INTERNAL ANALYST REVIEW ONLY (NOT INVESTMENT ADVICE). All forward projections and valuation weightings marked `[ASSUMPTION]` reflect analyst estimates subject to review.*

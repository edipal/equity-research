**DRAFT — FOR INTERNAL ANALYST REVIEW ONLY (NOT INVESTMENT ADVICE)**

# VALUATION ANALYSIS: CME Group Inc. (NASDAQ: CME)

- **Date:** November 28, 2026 | **Prepared for Review By:** `[ANALYST NAME — REVIEW REQUIRED]`
- **Rating:** **HOLD** *(Standardized Scale: Buy ≥ +15.0%, Hold −10.0% to +15.0%, Sell ≤ −10.0% 12-Month Expected Total Return)*
- **Current Share Price:** **\$313.10** *(closing price November 27, 2026; Yahoo Finance)* | **52-Week Range:** \$218.31 – \$329.16
- **12-Month Price Target:** **\$310.00** *(−1.0% price return + ~3.7% forward regular + variable dividend yield = **+2.7% expected 12-month total return**)*
- **Suggested Accumulation / Entry Price:** **\$278.00** *(implies ≥ +15.0% expected 12M total return hurdle)*
- **Bear / Base / Bull Blended 12M Targets:** **\$248.00 / \$310.00 / \$361.00** *(Probability-Weighted Expected Value: **\$304.70**, −2.7%)*
- **Source Model:** `research/companies/CME/models/CME_Financial_Model_2026-11-28.xlsx` *(9 tabs; verified via `recalc_xlsx.py` — 1,327 live formulas, 0 errors, 0 uncached — and `validate_dcf.py` — PASS)*

---

## 1. EXECUTIVE VALUATION SUMMARY

We initiate coverage of **CME Group Inc. (NASDAQ: CME)** with a **HOLD** rating and a **\$310.00 12-month Price Target** (+2.7% expected 12-month total return including an estimated \$11.50/share combined regular and annual variable dividend, or ~3.7% forward yield). CME Group possesses one of the widest economic moats in global financial services (Moat 5.0/5): a vertically integrated multi-asset derivatives monopoly delivering \$100 billion per day in client margin efficiencies, industry-leading **70.4% LTM GAAP EBITDA margins**, minimal balance sheet leverage (**0.7x Gross Debt / EBITDA**), a fast-growing **27% equity stake in S&P Dow Jones Indices LLC**, and a 34-quarter growth streak in Market Data (+20% YoY in Q3 2026).

However, following a ~43% rally off its 52-week low (\$218.31) and a ~20% post-Q3 surge from \$261.98 on September 30, 2026 to \$313.10 on November 27, 2026, CME's valuation now fully prices in its record FY2026 volume trajectory and near-term catalysts. At **\$313.10**, CME trades at **25.4x LTM GAAP EPS** (\$12.31), **24.6x FY2027E GAAP EPS** (\$12.75), **23.7x FY2027E Non-GAAP Adjusted EPS** (\$13.22), and **21.6x LTM EV/EBITDA** (even after crediting \$7.5 billion SOTP fair value for CME's 27% S&P Dow Jones Indices stake)—a ~4.1x EV/EBITDA premium to the 17.5x global exchange peer median. Our blended valuation—weighting **60% Intrinsic DCF** (40% Perpetuity Growth at \$294.04 + 20% Exit Multiple at \$326.99) and **40% Forward Trading Comparables** (20% EV/FY27E EBITDA at \$326.70 + 20% P/FY27E GAAP EPS at \$305.94)—yields an unrounded value of **\$309.54** (**\$310.00** rounded). We view pullbacks toward **\$275–\$278** as highly attractive institutional accumulation opportunities.

| Valuation Methodology | Low (\$/sh) | Base (\$/sh) | High (\$/sh) | Weight (%) | Weighted Base (\$) | Implied Price Return |
|---|---:|---:|---:|---:|---:|---:|
| **DCF — Perpetuity Growth** *(WACC ±50bps, g ±50bps)* | \$252.59 | **\$294.04** | \$355.78 | 40.0% | \$117.62 | −6.1% |
| **DCF — Exit Multiple** *(WACC ±50bps, Exit 18.5x–20.5x)* | \$303.65 | **\$326.99** | \$352.66 | 20.0% | \$65.40 | +4.4% |
| **Trading Comps — EV / FY2027E EBITDA** *(16.1x–22.0x; Base 20.5x)* | \$260.10 | **\$326.70** | \$349.31 | 20.0% | \$65.34 | +4.3% |
| **Trading Comps — Forward P / FY2027E GAAP EPS** *(19.1x–26.0x; Base 24.0x)* | \$243.23 | **\$305.94** | \$331.44 | 20.0% | \$61.19 | −2.3% |
| *52-Week Trading Range (Reference Only)* | *\$218.31* | *\$313.10* | *\$329.16* | *0.0%* | *\$0.00* | *0.0%* |
| **Blended 12-Month Price Target (Unrounded / Rounded)** | **\$262.79** | **\$309.54 → \$310.00** | **\$348.99** | **100.0%** | **\$309.54** | **−1.0% (+2.7% Total)** |

*Source: `CME_Financial_Model_2026-11-28.xlsx` (`Valuation Summary`, `DCF`, `Comparable Companies` tabs); current share price \$313.10 as of Nov 27, 2026. All forward projections tagged `[ASSUMPTION]`.*

---

## 2. CRITICAL EXCHANGE ACCOUNTING & VALUATION ARCHITECTURE

Valuing a regulated central counterparty (CCP) exchange requires four explicit adjustments to avoid severe analytical errors:

1. **Exclusion of Pass-Through Clearing Member Collateral (\$155.2 Billion):** As of September 30, 2026 (Q3 2026 Form 10-Q), CME held **\$155,179.7 million** in cash performance bonds and guaranty fund contributions on Current Assets, matched identically by **\$155,179.7 million** on Current Liabilities. This collateral belongs to clearing members and is **strictly excluded** from corporate cash in our Enterprise-to-Equity bridge. Only unrestricted **Corporate Cash (\$2,198.5M) + Marketable Securities (\$131.0M) = \$2,329.5 million** is credited as corporate cash (note: CME also held \$225.0M deposited at FICC inside Other Current Assets, conservatively left in working capital).
2. **Inclusion of Recurring Net Clearing Collateral Interest Spread in Economic UFCF:** While GAAP records clearing collateral reinvestment interest (\$4,151.5M in 9M 2026) and interest distributed back to clearing firms (~\$3,774M in 9M 2026) below Operating Income, the net retention spread (~33 bps on \$147B average balances in Q3 2026, or ~\$495M–\$505M annualized) is an integral, recurring economic cash flow generated by CME Clearing's SIFMU Federal Reserve account. Because clearing collateral is excluded from the equity bridge, including the normalized pre-tax net collateral spread (**\$460M in FY2027E moderating to \$415M in FY2031E** `[ASSUMPTION]`) inside Economic EBIT / UFCF captures this value cleanly with zero double-counting (while excluding interest earned on corporate cash, since corporate cash IS credited in the equity bridge).
3. **Fair SOTP Valuation of 27% S&P Dow Jones Indices LLC Equity Stake (\$7.5 Billion):** CME accounts for its 27% ownership in S&P Dow Jones Indices LLC (plus 33% CFETS and 51% FanDuel Prediction Markets JV) under the equity method, recording \$371.7M in FY2025 and \$391.1M LTM Q3 2026 below Operating Income—with carrying book value of only ~\$1.46B (FY2025 Form 10-K). Because unconsolidated JV earnings are excluded from UFCF, crediting only historical book value would materially undervalue CME. With Cboe's 25-year S&P 500 license renewal triggering royalty escalations beginning in **2027** (five years ahead of the prior 2032 schedule; Q3 2026 Earnings Call), we estimate CME's JV equity earnings will step up from \$405M (FY26E) to \$465M (FY27E). Applying a conservative ~16x FY27E pre-tax (~21x after-tax) multiple—a discount to S&P Global/MSCI index peer multiples—values CME's 27% S&P DJI stake at **\$7,350M** plus **\$150M** for CFETS/FanDuel, totaling **\$7,500.0 million** in the Equity Investments bridge line `[ASSUMPTION]`.
4. **Stock-Based Compensation & ASC 842 Operating Leases:** SBC (~\$95M–\$140M/yr, ~1.45% of revenue) is retained as a **real economic expense** inside GAAP EBIT and UFCF (never added back). ASC 842 operating lease liabilities (\$320.4M) are excluded from Gross Debt because operating lease rent is already expensed in UFCF; only Senior Notes (\$3,425.1M) plus Finance Lease liabilities (\$44.0M) = **\$3,469.1M Total Gross Debt** are deducted. All 4,584 Series G preferred shares converted to Class A common on March 5, 2026, leaving **\$0.0M Preferred Stock** and **\$0.0M NCI**. Fully diluted shares equal **358.461M** (357.424M Class A basic at Sept 30, 2026 + 1.037M unvested \$0-strike RSUs/PSUs; 0 options outstanding).

---

## 3. WACC BUILD & INTRINSIC DCF VALUATION

### Gross-Capitalization WACC (`WACC` Tab)

| WACC Component | Value | Source / Methodology |
|---|---:|---|
| Risk-Free Rate (`Rf`) | **4.94%** | 10-Year U.S. Treasury Yield (`^TNX` = 4.936% close, Nov 27, 2026; Yahoo Finance) |
| Equity Beta (`β`) | **0.65** | `[ASSUMPTION]` Institutional peer-informed / Blume-adjusted blend (raw 5Y monthly beta 0.13–0.18 distorted by crisis-hedging flows; Blume 0.42; exchange peer median ~0.68) |
| Equity Risk Premium (`ERP`) | **5.00%** | `[ASSUMPTION]` Institutional US implied ERP |
| **Cost of Equity (`Ke`)** | **8.19%** | `Rf + β × ERP = 4.94% + 0.65 × 5.00%` |
| Pre-Tax Cost of Debt (`Kd`) | **5.35%** | S&P `AA-` / Moody's `Aa3` Stable (~41 bps spread over 10Y UST; aligns with Q3 2026 10-Q Note 11 Level 2 bond fair values) |
| Marginal Tax Rate (`t`) | **24.00%** | 21.0% US Federal statutory + ~3.0% net state/local (FY2025 10-K Note 9) |
| **After-Tax Cost of Debt** | **4.07%** | `5.35% × (1 - 24.00%)` |
| Market Cap (`E`) / Weight | \$112,234.1M / **97.00%** | Gross-capitalization basis `E / (E + D + P)` |
| Total Gross Debt (`D`) / Weight | \$3,469.1M / **3.00%** | Senior Notes \$3,425.1M + Finance Leases \$44.0M (`D / (E + D + P)`) |
| Preferred Stock (`P`) / Weight | \$0.0M / **0.00%** | Converted March 5, 2026 (`Weight Sum = 100.00%`) |
| **Weighted Average Cost of Capital (WACC)** | **8.07%** | `(97.00% × 8.19%) + (3.00% × 4.07%)` — well within 7.0%–9.0% AA- institutional range |

### 5-Year Base Case UFCF Projections & Valuation Bridge (`DCF` Tab)

Anchored on near-complete FY2026E (\$7,165.2M revenue, +9.9% YoY; \$4,698.7M GAAP EBIT), our 5-year explicit DCF covers **FY2027E–FY2031E** (discounted at mid-year periods `0.5, 1.5, 2.5, 3.5, 4.5` given our November 28, 2026 valuation date):

| Base Case DCF Schedule (\$M, except per-share) | FY2026E (Anchor) | FY2027E | FY2028E | FY2029E | FY2030E | FY2031E |
|---|---:|---:|---:|---:|---:|---:|
| Total Revenue | 7,165.2 | 7,675.3 | 8,173.8 | 8,662.4 | 9,143.5 | 9,619.7 |
| GAAP Operating Income (EBIT — SBC Expensed) | 4,698.7 | 5,072.8 | 5,443.9 | 5,802.4 | 6,157.6 | 6,511.9 |
| Plus: Net Clearing Collateral Interest Spread (Pre-Tax) | 495.0 | 460.0 | 445.0 | 430.0 | 420.0 | 415.0 |
| **Economic EBIT** | **5,193.7** | **5,532.8** | **5,888.9** | **6,232.4** | **6,577.6** | **6,926.9** |
| Less: Cash Taxes (23.2% Effective Rate) | (1,204.9) | (1,283.6) | (1,366.2) | (1,445.9) | (1,526.0) | (1,607.0) |
| **Economic NOPAT** | **3,988.7** | **4,249.2** | **4,522.7** | **4,786.5** | **5,051.6** | **5,319.9** |
| Plus: Total D&A (Property + Purchased Intangibles) | 331.9 | 329.6 | 323.4 | 324.4 | 325.4 | 326.4 |
| Less: Capital Expenditures (~1.2%–1.3% of Rev) | (86.0) | (99.8) | (106.3) | (103.9) | (109.7) | (115.4) |
| Less / Plus: Change in Net Working Capital | (145.6) | (46.8) | (45.2) | (44.3) | (43.7) | (43.2) |
| **Unlevered Free Cash Flow (UFCF)** | **4,089.1** | **4,432.2** | **4,694.6** | **4,962.6** | **5,223.6** | **5,487.6** |
| Mid-Year Discount Period (`t - 0.5`) | — | 0.5 | 1.5 | 2.5 | 3.5 | 4.5 |
| Mid-Year Discount Factor (`WACC = 8.07%`) | — | 0.962 | 0.890 | 0.824 | 0.762 | 0.705 |
| **Present Value of Explicit UFCF** | — | **4,263.7** | **4,179.0** | **4,087.8** | **3,981.6** | **3,864.1** |

- **Perpetuity Growth Method (40% weight):** Using **g = 3.00%** (strictly ≤ 3.5% and < 8.07% WACC), Undiscounted TV = `\$5,487.6M × 1.030 / (8.07% - 3.00%) = \$111,539.7M`. Discounted consistently at mid-year perpetuity `N - 0.5 = 4.5`, **PV of TV = \$78,664.5M** + **PV of Explicit UFCF = \$20,376.3M** → **Implied EV = \$99,040.8M** (implying a reasonable **17.0x** end-of-year FY31E Exit EV/EBITDA). Bridging to Equity Value (`-\$3,469.1M` Gross Debt `+ \$2,329.5M` Corporate Cash `+ \$7,500.0M` S&P DJI & JV Fair Value) = **\$105,401.2M ÷ 358.461M shares = \$294.04/share** (−6.1%).
- **Terminal Value Concentration Disclosure:** PV of Terminal Value represents **79.4% of Implied EV**, above the 50%–70% mature-company diagnostic benchmark (`validate_dcf.py` diagnostic warning). Consistent with institutional discipline, we **do NOT tune WACC or `g`** to clear this diagnostic: a 79% TV share is an inherent mathematical property of a 5-year DCF on an ultra-high-margin (67%+ EBIT), capital-light (1.2% CapEx/Rev), perpetual financial utility with a 6.1% revenue CAGR. We cross-check directly via the Exit Multiple Method and Trading Comparables below.
- **Exit Multiple Method Cross-Check (20% weight):** Applying **19.5x** to FY2031E GAAP EBITDA (\$6,838.3M) yields Undiscounted TV = \$133,347.5M. Discounted strictly at **end-of-year `N = 5.0`** (`(1+8.07%)^5`), PV of Exit TV = **\$90,474.8M** + PV Explicit UFCF (\$20,376.3M) = **Implied EV \$110,851.1M** → **Implied Equity Value \$117,211.5M = \$326.99/share** (+4.4%).

### 5×5 Live-Formula Sensitivity Analysis (WACC vs. Terminal Growth Rate)

| WACC \ Terminal `g` | 2.00% | 2.50% | **3.00% (Base)** | 3.50% | 4.00% |
|---|---:|---:|---:|---:|---:|
| **7.07% (−100 bps)** | \$302.51 | \$328.55 | \$361.00 | \$402.55 | \$457.65 |
| **7.57% (−50 bps)** | \$277.21 | \$298.23 | \$323.85 | \$355.78 | \$396.65 |
| **8.07% (Base WACC)** | \$256.08 | \$273.36 | **[\$294.04]** | \$319.25 | \$350.66 |
| **8.57% (+50 bps)** | \$238.18 | \$252.59 | \$269.58 | \$289.93 | \$314.74 |
| **9.07% (+100 bps)** | \$222.81 | \$234.98 | \$249.16 | \$265.88 | \$285.91 |

*Source: Live `SUMPRODUCT` sensitivity grid (`DCF!B82:G87`); center cell `E85` (\$294.04) matches `DCF!C65` exactly. Note: 4.00% column shown strictly for symmetric ±100 bps grid stress-testing around 3.00% base.*

---

## 4. COMPARABLE COMPANY ANALYSIS (`Comparable Companies` Tab)

We benchmark CME against **7 publicly traded global exchanges and electronic fixed-income trading venues** (market data as of November 27, 2026; non-USD peers converted at EUR/USD 1.0972 and GBP/USD 1.3107; Deutsche Börse excluded from quantitative EV due to Clearstream/Eurex banking collateral distortion in cash balances):

| Company | Ticker | Mkt Cap (\$M) | EV (\$M) | LTM Rev (\$M) | LTM EBITDA (\$M) | EBITDA Margin | Rev Growth | LTM EV/Rev | LTM EV/EBITDA | NTM P/E |
|---|---|---:|---:|---:|---:|---:|---:|---:|---:|---:|
| Intercontinental Exchange | `ICE` | 99,751 | 122,882 | 10,912 | 7,002 | 64.2% | 14.7% | 11.3x | 17.5x | 20.0x |
| London Stock Exchange Grp | `LSEG.L` | 65,501 | 77,698 | 12,660 | 4,121 | 32.5% | 6.7% | 6.1x | 18.9x | 19.1x |
| Nasdaq, Inc. | `NDAQ` | 60,569 | 69,486 | 5,780 | 3,487 | 60.3% | 12.6% | 12.0x | 19.9x | 23.0x |
| Cboe Global Markets | `CBOE` | 36,632 | 35,547 | 5,278 | 2,030 | 38.5% | 19.0% | 6.7x | 17.5x | 22.6x |
| Tradeweb Markets | `TW` | 27,484 | 26,230 | 2,280 | 1,566 | 68.7% | 14.9% | 11.5x | 16.7x | 27.2x |
| Euronext N.V. | `ENX.PA` | 19,108 | 20,984 | 2,276 | 1,362 | 59.8% | 24.9% | 9.2x | 15.4x | 18.4x |
| MarketAxess Holdings | `MKTX` | 5,826 | 5,512 | 872 | 436 | 50.0% | 0.8% | 6.3x | 12.6x | 19.1x |
| **Maximum** | — | — | — | — | — | **68.7%** | **24.9%** | **12.0x** | **19.9x** | **27.2x** |
| **75th Percentile** | — | — | — | — | — | **62.2%** | **17.0%** | **11.4x** | **18.2x** | **22.8x** |
| **Peer Median** | — | — | — | — | — | **59.8%** | **14.7%** | **9.2x** | **17.5x** | **20.0x** |
| **25th Percentile** | — | — | — | — | — | **44.2%** | **9.7%** | **6.5x** | **16.1x** | **19.1x** |
| **Minimum** | — | — | — | — | — | **32.5%** | **0.8%** | **6.1x** | **12.6x** | **18.4x** |
| **CME Group (EV Net of S&P DJI)** | **`CME`** | **112,234** | **105,874** | **6,972** | **4,911** | **70.4%** | **9.9%** | **15.2x** | **21.6x** | **24.6x** |

*Source: Yahoo Finance (Nov 27, 2026) and `CME_Financial_Model_2026-11-28.xlsx`. CME EV deducts \$2,329.5M corporate cash and \$7,500M S&P DJI JV fair value for apples-to-apples operating comparison; CME NTM P/E based on FY2027E GAAP EPS (\$12.75).*

- **Relative Valuation Synthesis:** CME justifies a durable quality premium over the 17.5x EV/EBITDA and 20.0x NTM P/E peer medians due to its #1 EBITDA margin (70.4% vs 59.8% peer median), lowest leverage (0.7x vs ICE 3.4x / NDAQ 2.7x), and 3.7%+ dividend yield. Applying **20.5x FY2027E GAAP EBITDA** (\$5,402.4M) + \$6,360.4M net cash/JV bridge yields **\$326.70/share** (Low \$260.10 at 16.1x; High \$349.31 at 22.0x). Applying **24.0x FY2027E GAAP Diluted EPS** (\$12.75) yields **\$305.94/share** (Low \$243.23 at 19.1x; High \$331.44 at 26.0x). No Precedent Transactions are weighted (0% weight) because large-scale exchange M&A involving CME is highly unlikely under antitrust/regulatory constraints.

---

## 5. SCENARIO ANALYSIS, CATALYSTS & RISKS

| Scenario (`Case`) | Prob. | FY26E–31E Rev CAGR | FY31E EBIT Margin | DCF Perp (\$) | DCF Exit (\$) | Blended 12M Target (\$) | Weighted Contrib. (\$) | Implied Price Return |
|---|---:|---:|---:|---:|---:|---:|---:|---:|
| **Bear Case (`Case = 1`)** | 25% | 2.8% | 63.2% | \$216.09 | \$235.16 | **\$248.00** | \$62.00 | −20.8% |
| **Base Case (`Case = 2`)** | 55% | 6.1% | 67.7% | \$294.04 | \$326.99 | **\$310.00** | \$170.50 | −1.0% |
| **Bull Case (`Case = 3`)** | 20% | 8.8% | 70.4% | \$356.67 | \$420.87 | **\$361.00** | \$72.20 | +15.3% |
| **Probability-Weighted EV** | **100%** | — | — | — | — | — | **\$304.70** | **−2.7%** |

*Check: `0.25 × \$248.00 + 0.55 × \$310.00 + 0.20 × \$361.00 = \$62.00 + \$170.50 + \$72.20 = \$304.70` (exact match to `Valuation Summary!F28`).*

### Key Dated Catalysts (Next 12–18 Months)
1. **December 7, 2026 — Launch of CME Securities Clearing:** Positions CME ahead of the SEC's mandatory U.S. Treasury and Repo central clearing regime alongside BrokerTec and Treasury Link.
2. **December 2026 — CFTC Perpetuals Litigation Briefing & Compute Futures Decision:** Court briefing on CME's challenge to perpetual futures classification and CFTC 40.3 review outcome for H100/B200 Compute Futures.
3. **February 2027 — FY2026 Earnings & Annual Variable Dividend Declaration:** Confirmation of full-year FY2026 record revenue (~\$7.17B) and declaration of the FY2026 annual variable dividend (~**\$6.25–\$6.50/share** `[ASSUMPTION]`, payable March 2027).
4. **March 2027 — C-Suite Succession Execution:** Lynne Fitzpatrick assumes CEO role and Jack Tobin becomes CFO, while Terry Duffy transitions to Executive Chairman through December 31, 2027.
5. **Late 2027 — Google Cloud Primary Market Migration Launch:** First live derivatives markets begin migrating to Google Cloud's Aurora, Illinois private cloud region, unlocking dual co-location + cloud-managed revenue opportunities.

### Quantified Upside & Downside Risks to Target Price
- **Upside Triggers (toward \$361 Bull Target):** Persistent macro/geopolitical volatility sustaining >32M+ ADV; faster-than-expected SEC Treasury clearing capture at CME Securities Clearing; Market Data sustaining 14%–16% growth; Fed keeping short-term rates >3.5% preserving \$500M+/yr collateral spread.
- **Downside Triggers (toward \$248 Bear Target):** Multi-year low-volatility regime pulling ADV flat/down; FMX/LCH gaining >5%–10% U.S. SOFR/Treasury futures share forcing rate fee concessions; aggressive Fed rate cuts compressing collateral spread toward \$310M; or Google Cloud migration delays / dual-run cost overruns compressing GAAP operating margin toward 63%.

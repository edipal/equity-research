> **DRAFT — FOR INTERNAL ANALYST REVIEW ONLY (NOT INVESTMENT ADVICE)**  
> **Analyst:** [ANALYST NAME — REVIEW REQUIRED]  
> **Date:** November 28, 2026  
> **Subject:** Hermès International SCA (`HRMS.PA` / `RMS.PA`) — Institutional Valuation Analysis (Task 3)  
> **Workbook Reference:** [HRMS_Financial_Model_2026-11-28.xlsx](file:///home/antigravity/edipal/equity-research/research/companies/HRMS.PA/models/HRMS_Financial_Model_2026-11-28.xlsx) (`Case = 2`, Base Case, 1,322 live formulas, 0 errors, `validate_dcf.py` PASS)

---

# Hermès International SCA (`HRMS.PA`)
## Valuation Analysis & Target Price Recommendation

### Executive Valuation Verdict

| Headline Valuation Metric | Value | Notes / Verification |
|---|---|---|
| **Initiation Rating** | **HOLD** | Standardized scale: `Buy >= +15.0%` \| `Hold -10.0% to +15.0%` \| `Sell <= -10.0%` |
| **Current Share Price** | **€1,283.50** | Euronext Paris close, November 27, 2026 (52W range: €1,213.00–€2,300.00) |
| **Blended 12-Month Target Price** | **€1,444.94** | Weighted: 35% DCF Perpetuity + 35% DCF Exit Multiple + 30% Luxury Comps |
| **Implied Price Return** | **+12.6%** | +14.0% total return incl. 1.4% ordinary dividend yield (€18.00 FY25A) |
| **Probability-Weighted Expected Value** | **€1,441.57** | 25% Bear (€1,097.79) / 50% Base (€1,444.94) / 25% Bull (€1,778.61) (+12.3%) |
| **Fully Diluted Shares / Market Cap** | **104.97M / €134,729M** | 104.74M basic + 0.23M unvested free employee shares (zero options) |
| **Current Implied Enterprise Value** | **€121,560M** | Market Cap €134,729M + Debt €5M + NCI €2M − Restated Cash €12,931M − Assoc €245M |
| **WACC / Terminal Growth / Exit Mult** | **8.45% / 3.00% / 20.0x** | Gross-cap CAPM WACC (German 10Y Bund 3.25%, Blume β 1.094, ERP 4.75%) |
| **Constructive Accumulate Zone** | **≤ €1,250.00** | At ≤ €1,250 (near Committee €1,220 entry), upside exceeds +15.6% (**Buy** threshold) |

We initiate coverage of **Hermès International SCA (`HRMS.PA`)** with a **HOLD** rating and a **€1,444.94** 12-month target price, implying **+12.6%** capital appreciation (+14.0% total return including the €18.00/share ordinary dividend) from the November 27, 2026 close of €1,283.50. Following a 44.2% share-price drawdown from its 52-week peak of €2,300.00, Hermès now trades at **24.5x FY2027E P/E** and **16.5x FY2026E EV/Adjusted EBITDA** — an extraordinary historical compression from its 5-year average P/E of 48x–55x and a striking discount to ultra-luxury scarcity peers Ferrari (34.8x Fwd P/E, 29.4x EV/EBITDA) and Brunello Cucinelli (36.1x Fwd P/E, 23.2x EV/EBITDA).

Nevertheless, our disciplined valuation synthesis keeps us **2.4 percentage points shy of a Buy rating** at €1,283.50. While Exit-Multiple DCF (€1,646.91) and 75th-percentile Luxury Comps (€1,539.68–€1,670.40) highlight clear medium-term upside, a strict 5-year Perpetuity Growth DCF (€1,105.73 at 8.45% WACC and 3.00% `g`) demonstrates that the current valuation still requires sustained multi-decade compounding above GDP in an environment where Greater China luxury spending remains depressed (+1.6% cFX in 9M 2026), non-leather métiers contracted in Q3 2026 (RTW -2.0%, Watches -6.0%), and French fiscal risk persists. Notably, our **2.7:1 Bull-to-Bear risk/reward skew** (+38.6% Bull vs -14.5% Bear) makes Hermès a premier **buy-on-weakness candidate**, crossing our +15.0% Buy hurdle at **€1,250** (and offering **+18.4% upside** at the Investment Committee's €1,220.00 watchlist entry level).

---

## 1. WACC Derivation & IFRS 16 Consistency Framework

### Gross-Capitalization WACC Build (`WACC` Tab)

| WACC Component | Formula / Value | Source & Analytical Justification |
|---|---|---|
| **Risk-Free Rate (`Rf`)** | **3.25%** | German 10-Year Bund yield (Nov 26, 2026, Trading Economics/ECB) — AAA Eurozone sovereign benchmark for a global EUR issuer deriving >90% of revenue outside France. *(French 10Y OAT at ~4.85% is evaluated via our +100 bps WACC sensitivity.)* |
| **Raw 5-Year Historical Beta (`β_raw`)** | **1.14x** | StockAnalysis / Euronext Paris (`RMS.PA`, Nov 28, 2026); elevated by the 2025–2026 luxury de-rating versus luxury peer median beta of 0.92x. |
| **Blume-Adjusted Beta (`β_adj`)** | **1.094x** | `= 0.67 × 1.14 + 0.33 × 1.00`; standard institutional mean-reversion adjustment preventing single-cycle volatility from distorting long-term discount rates. |
| **Equity Risk Premium (`ERP`)** | **4.75%** | Damodaran Western Europe / mature Eurozone ERP benchmark (2026) `[ASSUMPTION]`. |
| **Size / Liquidity Premium** | **0.00%** | CAC 40 & Euro Stoxx 50 mega-cap (€134.7B diluted market cap). |
| **Cost of Equity (`Ke`)** | **8.45%** | `= 3.25% + 1.094 × 4.75% = 8.4455%`. |
| **Pre-Tax Cost of Debt (`Kd_pre`)** | **4.25%** | `Rf (3.25%) + 100 bps` AA+ EUR corporate credit spread `[ASSUMPTION]`. |
| **Normalized Effective Tax Rate (`T`)** | **28.50%** | Normalized post-surtax consolidated ETR (FY2027E+); excludes temporary 2025–2026 French exceptional tax surtax. |
| **After-Tax Cost of Debt (`Kd`)** | **3.04%** | `= 4.25% × (1 - 28.50%)`. |
| **Gross Capitalization Weights (`E+D+P`)** | **E: 99.996% \| D: 0.004% \| P: 0.00%** | Equity `€134,729M` + Gross Financial Debt `€5M` (ex-IFRS 16 leases) + Preferred `€0M` = `€134,734M`. Weight Sum Check = **100.00% PASS**. |
| **Weighted Average Cost of Capital (`WACC`)** | **8.45%** (`8.4453%`) | Effectively equals `Ke` due to virtually debt-free balance sheet. |

### Strict IFRS 16 Accounting Consistency
Hermès carries **€2,279 million** of IFRS 16 lease liabilities (€345M current + €1,934M non-current as of H1 2026) matched against €1,934M of Right-of-Use (ROU) assets, and defines its primary **Adjusted Free Cash Flow** after deducting IFRS 16 lease repayments (€332M in FY2025A). To eliminate double-counting across WACC, UFCF, and the Equity Bridge:
1. **In UFCF:** We treat store lease rent as an operating cash outflow by adding back **only PP&E & Intangible D&A** (excluding ROU depreciation, which serves as the exact proxy for annual cash lease repayments). We also do **not** add back Stock-Based Compensation (SBC, €132M in FY25A) because free employee shares represent a real economic compensation cost.
2. **In WACC & Equity Bridge:** Consistent with deducting cash rent inside UFCF, we **exclude IFRS 16 lease liabilities (€2,279M)** from Gross Debt (using €5M pure financial borrowings per H1 2026 Balance Sheet) and value Hermès on **Adjusted EBITDA (ex-ROU D&A)**.

---

## 2. Discounted Cash Flow (DCF) Analysis (`DCF` Tab)

### Base Case Unlevered Free Cash Flow Projection (FY2025A–FY2030E, €M)

| Line Item (€M) | FY2025A | FY2026E | FY2027E | FY2028E | FY2029E | FY2030E | 5Y Sum / CAGR |
|---|---:|---:|---:|---:|---:|---:|---:|
| **Consolidated Revenue** | **16,002** | **16,570** | **17,861** | **19,375** | **20,963** | **22,579** | **+7.1% CAGR** |
| **Recurring Operating Income (EBIT)** | **6,569** | **6,766** | **7,355** | **8,096** | **8,811** | **9,565** | **+7.8% CAGR** |
| *EBIT Margin (%)* | *41.1%* | *40.8%* | *41.2%* | *41.8%* | *42.0%* | *42.4%* | *+130 bps* |
| Effective Cash Tax Rate (%) | 33.4% | 34.5% | 28.5% | 28.5% | 28.5% | 28.5% | -490 bps |
| **NOPAT (EBIAT)** | **4,375** | **4,432** | **5,259** | **5,788** | **6,300** | **6,839** | — |
| (+) PP&E & Intangible D&A (ex-ROU) | 594 | 630 | 679 | 736 | 797 | 858 | — |
| (–) Operating CapEx | (1,161) | (1,160) | (1,161) | (1,259) | (1,258) | (1,355) | — |
| (–/+) Change in Net Working Capital (CF Sign) | (233) | (76) | (59) | (85) | (81) | (87) | — |
| **Unlevered Free Cash Flow (UFCF)** | **3,575** | **3,825** | **4,717** | **5,180** | **5,757** | **6,255** | **€25,735M Sum** |
| *Memo: Adjusted EBITDA (ex-ROU)* | *7,163* | *7,382* | *8,046* | *8,825* | *9,612* | *10,420* | *+7.8% CAGR* |
| Mid-Year Discount Period (`t - 0.5`) | — | 0.50 | 1.50 | 2.50 | 3.50 | 4.50 | — |
| Present Value Factor (`@ 8.45% WACC`) | — | 0.9603 | 0.8855 | 0.8165 | 0.7529 | 0.6943 | — |
| **Present Value of UFCF (€M)** | — | **3,673** | **4,177** | **4,230** | **4,335** | **4,342** | **€20,758M PV** |

*Source: Recalculated `HRMS_Financial_Model_2026-11-28.xlsx` (`DCF` & `Income Statement` tabs, Base Case `Case = 2`). Forward figures `[ASSUMPTION]`.*

### Dual Terminal Value & Enterprise-to-Equity Valuation Bridge (Base Case)

| Valuation Component (€M, except per-share) | Perpetuity Growth (`g = 3.00%`) | Exit Multiple (`20.0x FY30E EBITDA`) | Blended DCF (50/50) |
|---|---:|---:|---:|
| **PV of Explicit UFCFs (FY2026E–FY2030E)** | **20,758** | **20,758** | **20,758** |
| Undiscounted Terminal Value (FY2030E) | 118,308 | 208,406 | 163,357 |
| Terminal Discounting Convention | Mid-Year `(1+WACC)^4.5` | End-of-Year `(1+WACC)^5.0` | — |
| **PV of Terminal Value** | **82,142** | **138,949** | **110,546** |
| **Implied Enterprise Value (EV)** | **102,900** | **159,707** | **131,304** |
| *Terminal Value % of EV (Transparent Disclosure)* | *79.8%* | *87.0%* | *84.2%* |
| (–) Gross Financial Debt (ex-IFRS 16 Leases, H1 26A) | (5) | (5) | (5) |
| (–) Preferred Equity | 0 | 0 | 0 |
| (–) Non-Controlling Interests (H1 26A) | (2) | (2) | (2) |
| (+) Restated Cash & Cash Investments (H1 26A) | 12,931 | 12,931 | 12,931 |
| (+) Equity-Accounted Associates (H1 26A Book Proxy) | 245 | 245 | 245 |
| **Implied Equity Value (€M)** | **116,069** | **172,876** | **144,473** |
| ÷ Fully Diluted Shares (TSM, M) | 104.97 | 104.97 | 104.97 |
| **Implied Share Price (€)** | **€1,105.73** | **€1,646.91** | **€1,376.32** |
| **Implied Upside / (Downside) vs €1,283.50** | **-13.8%** | **+28.3%** | **+7.2%** |
| *Cross-Check: Implied Exit Mult / Implied Perpetual `g`* | *11.4x FY30E EBITDA* | *5.29% Implied `g`* | — |

**Critical Analytical Note on Terminal Value Concentration (79.8% of EV) & The 5-Year Cliff Effect:**  
As flagged by `validate_dcf.py`, PV of Terminal Value represents **79.8%** of Perpetuity Enterprise Value (above the 50%–70% mature-company rule of thumb). Rather than artificially inflating WACC or depressing `g` to force TV/EV below 70%, we disclose this structural reality transparently: Hermès is a 189-year-old, 41%-EBIT-margin compounder reinvesting heavily into French leather workshops (25→28 sites by 2030) with multi-decade brand longevity. Notice the economic tension revealed by our cross-check:
- The **Perpetuity Growth DCF** (€1,105.73) mechanically drops growth from +7.8% in FY2030E straight down to 3.00% in FY2031E, which implies an ultra-punitive exit multiple of **11.4x FY30E Adjusted EBITDA** (roughly matching Kering's turnaround multiple and less than half Hermès's 10-year historical average of ~28x).
- Conversely, the **Exit Multiple DCF** (€1,646.91 at 20.0x FY30E Adjusted EBITDA — anchored conservatively between Richemont at 17.0x and Brunello Cucinelli at 23.2x, and far below Ferrari at 29.4x) implies a 5.29% perpetual growth equivalent, reflecting a 10–15 year fade-down rather than a Year-5 cliff.
- Weighting both methods equally (35% Perpetuity / 35% Exit Multiple) alongside 30% Trading Comps balances intrinsic cash-flow discipline against realistic terminal scarcity value.

### Live 5×5 DCF Sensitivity Matrices (`DCF` Tab — `SUMPRODUCT` Formulas)

#### Table A: Perpetuity DCF Implied Share Price (€) — WACC vs. Terminal Growth (`g`)

| WACC \ Terminal `g` | 2.50% | 2.75% | **3.00% (Base)** | 3.25% | 3.50% |
|---|---:|---:|---:|---:|---:|
| **7.45% (-100 bps)** | €1,221.95 | €1,271.85 | €1,327.36 | €1,389.48 | €1,459.47 |
| **7.95% (-50 bps)** | €1,120.67 | €1,160.96 | €1,205.33 | €1,254.42 | €1,309.03 |
| **8.45% (Base WACC)** | €1,036.44 | €1,069.57 | **€1,105.73** | €1,145.38 | €1,189.03 |
| **8.95% (+50 bps)** | €965.31 | €992.95 | €1,022.92 | €1,055.51 | €1,091.10 |
| **9.45% (+100 bps)** | €904.45 | €927.80 | €952.97 | €980.17 | €1,009.66 |

*(Center cell `€1,105.73` reconciles with `DCF!C44` to `€0.00` exact match. Note: If French 10Y OAT sovereign stress raised EUR WACC by +100 bps to 9.45%, Perpetuity fair value would decline ~14% to €952.97.)*

#### Table B: Exit Multiple DCF Implied Share Price (€) — WACC vs. FY30E Exit EV/EBITDA

| WACC \ Exit Multiple | 16.0x | 18.0x | **20.0x (Base)** | 22.0x | 24.0x |
|---|---:|---:|---:|---:|---:|
| **7.45% (-100 bps)** | €1,437.16 | €1,575.81 | €1,714.45 | €1,853.10 | €1,991.74 |
| **7.95% (-50 bps)** | €1,409.29 | €1,544.76 | €1,680.22 | €1,815.69 | €1,951.15 |
| **8.45% (Base WACC)** | €1,382.17 | €1,514.54 | **€1,646.91** | €1,779.28 | €1,911.65 |
| **8.95% (+50 bps)** | €1,355.77 | €1,485.13 | €1,614.49 | €1,743.85 | €1,873.21 |
| **9.45% (+100 bps)** | €1,330.07 | €1,456.50 | €1,582.93 | €1,709.37 | €1,835.80 |

*(Center cell `€1,646.91` reconciles with `DCF!D44` to `€0.00` exact match.)*

---

## 3. Comparable Company Valuation (`Comparable Companies` Tab)

### Peer Group Multiple & Operating Quality Summary (Nov 24–27, 2026)

| Statistic (7 Listed Luxury Peers) | EV / LTM Rev | EV / LTM EBITDA | LTM P/E | Fwd P/E | EBIT Margin | 3Y Fwd Rev CAGR |
|---|---:|---:|---:|---:|---:|---:|
| **Maximum** | 9.9x | 29.4x | 43.7x | 36.1x | 29.4% | 10.4% |
| **75th Percentile (Ultra-Luxury Benchmark)** | **4.6x** | **20.2x** | **36.0x** | **29.4x** | **25.8%** | **8.5%** |
| **Median (All 7 Peers)** | 3.5x | 12.8x | 22.0x | 23.3x | 21.8% | 7.1% |
| **25th Percentile** | 2.6x | 11.7x | 17.6x | 16.9x | 18.5% | 4.6% |
| **Minimum** | 2.2x | 10.0x | 13.9x | 14.1x | 11.3% | 3.0% |
| **Hermès International (Current @ €1,283.50)** | **7.5x** | **16.5x** | **29.8x** | **24.5x** | **40.8%** | **8.1%** |

*Source: StockAnalysis / S&P Global MI (Nov 24–27, 2026); `Comparable Companies` tab. Hermès EV/EBITDA uses FY26E Adjusted EBITDA (€7,382M) and Fwd P/E uses FY27E Diluted EPS (€52.46).*

### Implied Relative Valuation on FY2027E Metrics
Because Hermès delivers nearly **double the peer median EBIT margin** (41% vs 21.8%) with #1 balance sheet quality and zero wholesale cyclicality, we benchmark relative fair value at the **75th percentile** of the 7-peer group (20.2x EV/EBITDA and 29.4x Forward P/E — still a 16%–31% discount to Ferrari and Brunello Cucinelli):
- **FY2027E EV / Adjusted EBITDA (75th Pct = 20.2x × €8,046M + €13,169M Net Cash/Assoc ÷ 104.97M shares):** **€1,670.40/sh** (Median 12.8x = €1,110.12; Cucinelli 23.2x = €1,903.83).
- **FY2027E Forward P/E (75th Pct = 29.4x × €52.46 EPS):** **€1,539.68/sh** (Median 23.3x = €1,222.30; Ferrari 34.8x = €1,825.58).

---

## 4. Blended 12-Month Target Price & Scenario Analysis (`Valuation Summary` Tab)

### Weighted Valuation Methodology Reconciliation

| Methodology | Weight | Low (€) | Mid / Base (€) | High (€) | Weighted Contribution (€) | Implied Upside (Mid) |
|---|---:|---:|---:|---:|---:|---:|
| **DCF — Perpetuity Growth (`8.45%` WACC, `3.00%` g)** | 35% | €992.95 | €1,105.73 | €1,254.42 | €387.01 | -13.8% |
| **DCF — Exit Multiple (`20.0x` FY30E Adj. EBITDA)** | 35% | €1,485.13 | €1,646.91 | €1,815.69 | €576.42 | +28.3% |
| **Trading Comps — FY27E EV/EBITDA (75th Pct)** | 15% | €1,110.12 | €1,670.40 | €1,903.83 | €250.56 | +30.1% |
| **Trading Comps — FY27E Forward P/E (75th Pct)** | 15% | €1,222.30 | €1,539.68 | €1,825.58 | €230.95 | +20.0% |
| **Precedent M&A Transactions** | 0% | — | — | — | €0.00 | Excluded (SCA Shield) |
| **BLENDED 12-MONTH TARGET PRICE** | **100%** | **€1,217.19** | **€1,444.94** | **€1,633.95** | **€1,444.94** | **+12.6% (HOLD)** |

### Bear / Base / Bull Scenario Comparison (Verified via Live `Case` Toggle)

| Scenario (Probability Weight) | FY25–30E Rev CAGR | FY30E EBIT Margin | DCF Perp (€) | DCF Exit (€) | Blended 12M Target (€) | Implied Return | Implied Rating |
|---|---:|---:|---:|---:|---:|---:|---|
| **Bear Case (25%)** — China slump, tariffs, sticky French tax | 3.8% | 38.6% | €787.55 | €1,120.09 | **€1,097.79** | **-14.5%** | Sell |
| **Base Case (50%)** — Leather +8–9.5%, RTW rebound, tax normalizes | 7.1% | 42.4% | €1,105.73 | €1,646.91 | **€1,444.94** | **+12.6%** | **Hold** |
| **Bull Case (25%)** — China recovery, Couture/Wales Bonner hit | 9.9% | 44.5% | €1,359.09 | €2,243.19 | **€1,778.61** | **+38.6%** | Buy |
| **Probability-Weighted Expected Value** | **7.0%** | **42.0%** | **€1,089.52** | **€1,664.28** | **€1,441.57** | **+12.3%** | **Hold** |

### Investment Conclusion & Upgrade / Downgrade Triggers
- **Upgrade to BUY (`>= +15%` upside):** Triggered either by (1) a tactical share-price pullback to **≤ €1,250** (offering +15.6%+ to our €1,445 target; +18.4% at €1,220 Committee entry), or (2) fundamental proof of non-leather recovery (RTW returning to >+5% cFX following the January 2027 Grace Wales Bonner & Couture launches) combined with confirmation that the French corporate tax surtax sunsets in FY2027.
- **Downgrade to SELL (`<= -10%`):** Triggered if Greater China drags APAC ex-Japan negative (> -5% cFX), US consumer spending cracks, or Leather Goods decelerates below +5% cFX (signaling demand saturation beyond workshop capacity).

---
*End of Task 3 — Valuation Analysis (Draft for Internal Analyst Review).*

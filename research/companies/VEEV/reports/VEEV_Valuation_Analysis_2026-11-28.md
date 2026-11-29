**DRAFT — FOR INTERNAL ANALYST REVIEW ONLY (NOT INVESTMENT ADVICE)**

# VALUATION ANALYSIS: Veeva Systems Inc. (NYSE: VEEV)

**Date:** November 28, 2026  
**Prepared for Review By:** [ANALYST NAME — REVIEW REQUIRED]  
**Current Share Price (as of Nov 27, 2026):** $271.60  
**12-Month Target Price:** $249.00 (Blended: $249.39)  
**Implied 12-Month Return:** -8.3%  
**Standardized Investment Rating:** **HOLD** *(Buy >= +15.0% | Hold -10.0% to +15.0% | Sell <= -10.0%)*  
**Supporting Financial Model:** `research/companies/VEEV/models/VEEV_Financial_Model_2026-11-28.xlsx` (9 tabs; `recalc_xlsx.py`: 0 errors, 0 uncached across 1,494 formulas; `validate_dcf.py`: PASS)

---

## 1. EXECUTIVE VALUATION SUMMARY

We initiate coverage on **Veeva Systems Inc. (NYSE: VEEV)** with a **HOLD** rating and a **12-month Target Price of $249.00** (-8.3% implied downside from the November 27, 2026 NYSE closing price of $271.60). Our valuation blends two intrinsic Discounted Cash Flow approaches (60% total weight: 30% Perpetuity Growth DCF, 30% Exit Multiple DCF) with two relative Trading Comparables benchmarks (40% total weight: 25% NTM EV/GAAP EBITDA, 15% Forward Non-GAAP P/E), while displaying NTM EV/Revenue and the 52-week trading range as cross-checks (0% weight).

**Core Valuation Thesis — Extraordinary Moat, Fully Priced in a ~5% Rate Regime:**  
Veeva is one of the highest-quality vertical cloud software compounders in public equity markets—combining an institutional "Rule of 60" financial engine (16.3% FY2026 revenue growth + 43.4% levered FCF margin; 44.9% Non-GAAP operating margin), a fortress debt-free balance sheet ($7,242.9M cash and short-term investments as of July 31, 2026, representing $42.47 per diluted share), dominant incumbency across R&D/Quality Cloud (bolstered by IQVIA's October 2026 clinical standardization), and strong Vault CRM retention (14 of the top 20 global biopharmas committed). However, at **$271.60** ($46.32B TSM diluted market cap; $39.08B enterprise value; **9.9x NTM EV/Revenue**, **29.5x NTM EV/GAAP EBITDA**, **26.7x NTM Non-GAAP P/E**), the stock already discounts near-flawless execution toward management's $6.0 billion calendar 2030 revenue goal—leaving minimal margin of safety against a **4.94% 10-year U.S. Treasury yield** and ongoing Salesforce Life Sciences Cloud competition. We view **$230–$245/share** as a compelling risk-adjusted accumulation zone where intrinsic upside exceeds our +15% Buy hurdle.

| Valuation Methodology | Low ($/sh) | Base ($/sh) | High ($/sh) | Weight | Weighted Base | Implied Return |
|---|---:|---:|---:|---:|---:|---:|
| **DCF — Perpetuity Growth** (WACC 9.35%, g 3.00%) | $175.15 | $190.16 | $209.18 | 30% | $57.05 | -30.0% |
| **DCF — Exit Multiple** (25.0x FY31E GAAP EBITDA) | $267.95 | $290.09 | $313.17 | 30% | $87.03 | +6.8% |
| **Trading Comps — NTM EV / GAAP EBITDA** (27.3x) | $218.68 | $254.58 | $290.49 | 25% | $63.65 | -6.3% |
| **Trading Comps — Forward Non-GAAP P/E** (27.4x) | $179.53 | $277.80 | $284.91 | 15% | $41.67 | +2.3% |
| *Trading Comps — NTM EV / Revenue (Cross-Check)* | *$187.83* | *$211.25* | *$245.01* | *0%* | *$0.00* | *-22.2%* |
| *52-Week Trading Range (Nov 2025 – Nov 2026)* | *$148.05* | *$271.60* | *$325.99* | *0%* | *$0.00* | *0.0%* |
| **BLENDED 12-MONTH PRICE TARGET** | **$214.53** | **$249.39** | **$272.06** | **100%** | **$249.39** | **-8.2%** |
| **Rounded 12-Month Target Price / Rating** | | **$249.00** | | | **HOLD** | **-8.3%** |

*Source: Internal draft financial model (`VEEV_Financial_Model_2026-11-28.xlsx`, `Valuation Summary` tab); market data as of Nov 27, 2026. All forward projections represent `[ASSUMPTION]`.*

---

## 2. CAPITAL STRUCTURE, TSM DILUTED SHARES & WACC BUILD

### Enterprise Value & Treasury Stock Method (TSM) Diluted Shares
Per Q2 FY2027 Form 10-Q (filed August 27, 2026), Veeva reported **161.835M basic shares** outstanding as of July 31, 2026, **3.772M unvested RSUs** ($0 strike; 100% dilutive), and **14.922M stock options** at a weighted-average exercise price of **$181.57** (Note 10). At the November 27, 2026 share price of $271.60, TSM net option dilution equals **4.946M shares** (`14.922M - 14.922M × $181.57 / $271.60`), yielding **170.553M fully diluted shares** and a **fully diluted market capitalization of $46,322.3M**. Subtracting **$7,242.9M** in cash, cash equivalents ($1,812.0M), and short-term investments ($5,430.9M)—with **$0.0M financial debt**, **$0.0M preferred stock**, and **$0.0M NCI**—produces a current Enterprise Value of **$39,079.3M**. Consistent with ASC 842 DCF standards, operating lease liabilities ($151.7M total as of July 31, 2026) are excluded from EV because operating lease rent is fully expensed inside GAAP EBIT and UFCF.

### Gross-Capitalization WACC (`WACC` Tab)
We compute WACC strictly on a gross-capitalization (`E + D + P`) basis:
* **Risk-Free Rate (`Rf`):** **4.94%** (U.S. 10-Year Treasury Yield `^TNX` / FRED `DGS10` as of November 27, 2026).
* **Equity Beta (`β`):** **0.88** (5-year monthly beta `0.881` per Yahoo Finance as of November 27, 2026, reflecting defensive, recurring life sciences demand).
* **Equity Risk Premium (`ERP`):** **5.00%** `[ASSUMPTION]` (institutional U.S. ERP benchmark).
* **Company/Size Risk Premium:** **0.00%** `[ASSUMPTION]` ($46B diluted market cap, $7.2B net cash, decade-plus GAAP profitability).
* **Cost of Equity (`Ke`):** `4.94% + 0.881 × 5.00% =` **9.35%**.
* **Debt & Preferred Weights:** With $0.0M gross financial debt and $0.0M preferred stock, `Equity Weight = 100.00%`, `Debt Weight = 0.00%`, `Preferred Weight = 0.00%` (sum = `100.00%`). Illustrative pre-tax `Kd` of 5.75% (`4.37%` after-tax at 24.0% marginal rate) carries zero weight.
* **Calculated WACC (`WACC!C30`):** **9.35%**.

---

## 3. DISCOUNTED CASH FLOW (DCF) ANALYSIS

Our DCF links live to Task 2's 3-statement Base Case (`FY2027E–FY2031E`), retaining **Stock-Based Compensation ($472.7M in FY2026; 13.8% -> 12.2% of projected revenue) as a real economic expense** inside GAAP EBIT and Unlevered Free Cash Flow (UFCF).

### Base Case Explicit 5-Year UFCF Projections `[ASSUMPTION]`
| ($ in Millions) | FY2027E | FY2028E | FY2029E | FY2030E | FY2031E | 5Y Sum / CAGR |
|---|---:|---:|---:|---:|---:|---:|
| **Revenue** | **$3,706.3** | **$4,227.5** | **$4,779.0** | **$5,361.4** | **$5,973.4** | **13.3% CAGR** |
| YoY Growth (%) | 16.0% | 14.1% | 13.0% | 12.2% | 11.4% | |
| **GAAP EBIT (SBC Expensed)** | **$1,157.8** | **$1,388.9** | **$1,645.3** | **$1,922.8** | **$2,232.3** | **$8,347.1** |
| GAAP EBIT Margin (%) | 31.2% | 32.9% | 34.4% | 35.9% | 37.4% | 34.4% Avg |
| Less: Cash Taxes (23.5% ETR) | (272.1) | (326.4) | (386.6) | (451.9) | (524.6) | |
| **NOPAT (EBIAT)** | **$885.7** | **$1,062.5** | **$1,258.7** | **$1,470.9** | **$1,707.7** | **$6,385.5** |
| Plus: D&A | 48.2 | 55.0 | 57.3 | 64.3 | 71.7 | |
| Less: CapEx (0.9% of Rev) | (33.4) | (38.0) | (43.0) | (48.3) | (53.8) | |
| Plus/(Less): Δ Operating Working Capital | 60.4 | 74.7 | 83.2 | 91.6 | 93.3 | |
| **Unlevered Free Cash Flow (UFCF)** | **$960.9** | **$1,154.1** | **$1,356.2** | **$1,578.6** | **$1,818.9** | **$6,868.7** |
| UFCF Margin (% of Revenue) | 25.9% | 27.3% | 28.4% | 29.4% | 30.5% | |
| Mid-Year Discount Period (`t - 0.5`) | 0.5 | 1.5 | 2.5 | 3.5 | 4.5 | |
| Discount Factor (`WACC = 9.35%`) | 0.9563 | 0.8745 | 0.7998 | 0.7314 | 0.6689 | |
| **PV of Explicit UFCF** | **$918.9** | **$1,009.3** | **$1,084.7** | **$1,154.6** | **$1,216.6** | **$5,383.9** |
| *Memo: GAAP EBITDA (SBC Expensed)* | *$1,206.0* | *$1,443.9* | *$1,702.6* | *$1,987.1* | *$2,304.0* | *$8,643.6* |

### Dual Terminal Value Bridge & Diagnostic Disclosure
* **Method A — Perpetuity Growth (`g = 3.00%`, mid-year `t = 4.5` discounting):**  
  Undiscounted TV = `$1,818.9M × 1.030 / (9.345% - 3.00%) = $29,595.4M` -> PV of TV = **`$19,805.1M`**. Combined with `$5,383.9M` PV of explicit UFCFs, Implied EV = **`$25,189.0M`** (`TV % of EV = 78.6%`). Adding `$7,242.9M` net cash yields Implied Equity Value of **`$32,432.0M`**, or **`$190.16/share`** (-30.0% vs. $271.60).  
  *Diagnostic Note on TV Concentration (78.6% vs. 50%–70% mature benchmark):* Consistent with institutional modeling discipline, we do **not** manipulate WACC or terminal growth to force TV/EV inside 50%–70%. Because Veeva compounds revenue at 11.4% in FY2031E with 30%+ UFCF margins and minimal CapEx, a 5-year explicit horizon naturally places ~79% of intrinsic value beyond Year 5—and truncating a 11%–12% vertical-cloud compounder straight to 3.0% perpetual growth in Year 6 makes Perpetuity DCF a deliberately conservative lower-bound floor.
* **Method B — Exit Multiple (`25.0x` FY2031E GAAP EBITDA, strict end-of-year `t = 5.0` discounting):**  
  Undiscounted TV = `$2,304.0M × 25.0x = $57,599.2M` -> PV of TV (`÷ 1.09345^5.0`) = **`$36,849.1M`**. Combined with `$5,383.9M` explicit PV, Implied EV = **`$42,233.0M`** -> Equity Value **`$49,475.9M`** -> **`$290.09/share`** (+6.8% vs. $271.60). Applying a 25.0x exit multiple embeds ~9.3 turns of multiple compression from Veeva's current 34.3x LTM GAAP EV/EBITDA and sits well below the 31.9x NTM EV/EBITDA median of pure-play vertical SaaS peers today.

### 5×5 DCF Sensitivity Matrices (Live `SUMPRODUCT` Formulas, `DCF` Tab)

**Table A: Perpetuity Growth Implied Share Price ($) — WACC vs. Terminal Growth (`g`)**
| WACC \ Terminal `g` | 2.50% | 2.75% | **3.00% (Base)** | 3.25% | 3.50% |
|---:|---:|---:|---:|---:|---:|
| **8.35% (-100 bps)** | $202.98 | $210.42 | $218.56 | $227.49 | $237.36 |
| **8.85% (-50 bps)** | $189.91 | $196.18 | $202.99 | $210.42 | $218.55 |
| **9.35% (Base WACC)** | $178.79 | $184.15 | **[$190.16]** | $196.18 | $202.99 |
| **9.85% (+50 bps)** | $169.21 | $173.84 | $178.79 | $184.15 | $189.90 |
| **10.35% (+100 bps)** | $160.87 | $164.90 | $169.21 | $173.83 | $178.79 |

*(Note: Center cell `DCF!E69` = `$190.16`, matching `DCF!C58` identically; minor rounding differences across diagonal cells reflect exact unrounded WACC 9.345% in live Excel.)*

**Table B: Exit Multiple Implied Share Price ($) — WACC vs. Exit FY31E EV/EBITDA**
| WACC \ Exit Mult | 21.0x | 23.0x | **25.0x (Base)** | 27.0x | 29.0x |
|---:|---:|---:|---:|---:|---:|
| **8.35% (-100 bps)** | $264.99 | $283.09 | $301.20 | $319.30 | $337.40 |
| **8.85% (-50 bps)** | $259.65 | $277.33 | $295.01 | $312.69 | $330.37 |
| **9.35% (Base WACC)** | $254.55 | $272.32 | **[$290.09]** | $307.86 | $325.63 |
| **9.85% (+50 bps)** | $249.68 | $267.07 | $284.46 | $301.85 | $319.24 |
| **10.35% (+100 bps)** | $245.03 | $262.06 | $279.08 | $296.10 | $313.12 |

---

## 4. COMPARABLE COMPANY ANALYSIS (`Comparable Companies` Tab)

We benchmark Veeva against **8 public peers** spanning two logical cohorts: (a) **5 pure-play vertical SaaS category leaders** (`BSY`, `TYL`, `GWRE`, `MANH`, `ADSK`) that share Veeva's high switching costs and regulated/mission-critical industry dominance, and (b) **3 direct life sciences software/data rivals** (`CRM`, `IQV`, `CERT`). Market data as of November 27, 2026 (Yahoo Finance / NYSE).

| Ticker | Company | Category | EV ($M) | Rev Gr. | GM % | EBITDA % | NTM EV/Rev | NTM EV/EBITDA | Fwd P/E |
|---|---|---|---:|---:|---:|---:|---:|---:|---:|
| `BSY` | Bentley Systems | Vertical SaaS | $14,500 | 12.2% | 82.4% | 30.2% | 7.9x | 25.4x | 27.5x |
| `TYL` | Tyler Technologies | Vertical SaaS | $17,400 | 8.7% | 47.7% | 19.2% | 6.4x | 31.9x | 27.2x |
| `GWRE` | Guidewire Software | Vertical SaaS | $12,300 | 15.3% | 64.2% | 11.1% | 7.3x | 51.2x | 28.2x |
| `MANH` | Manhattan Associates | Vertical SaaS | $14,600 | 11.0% | 55.9% | 25.4% | 11.4x | 42.3x | 41.0x |
| `ADSK` | Autodesk | Vertical SaaS | $55,400 | 16.6% | 92.5% | 29.4% | 6.1x | 19.9x | 17.7x |
| `CRM` | Salesforce | LS CRM Rival | $194,100 | 10.8% | 77.3% | 29.4% | 4.0x | 13.2x | 12.4x |
| `IQV` | IQVIA Holdings | LS Tech/Data | $55,100 | 8.0% | 33.1% | 18.0% | 3.0x | 16.1x | 17.6x |
| `CERT` | Certara | LS Software | $1,800 | 4.4% | 62.4% | 23.8% | 4.0x | 15.8x | 28.0x |
| | **Maximum (All 8)** | | **$194,100** | **16.6%** | **92.5%** | **30.2%** | **11.4x** | **51.2x** | **41.0x** |
| | **75th Percentile (All 8)** | | **$55,175** | **13.0%** | **78.6%** | **29.4%** | **7.4x** | **34.5x** | **28.1x** |
| | **Median (All 8)** | | **$16,000** | **10.9%** | **63.3%** | **24.6%** | **6.2x** | **22.7x** | **27.4x** |
| | **25th Percentile (All 8)** | | **$13,950** | **8.5%** | **53.9%** | **18.9%** | **4.0x** | **16.0x** | **17.7x** |
| | **Minimum (All 8)** | | **$1,800** | **4.4%** | **33.1%** | **11.1%** | **3.0x** | **13.2x** | **12.4x** |
| | *Pure-Play Vertical SaaS Median (5)* | | *$14,600* | *12.2%* | *64.2%* | *25.4%* | *7.3x* | *31.9x* | *27.5x* |
| **`VEEV`** | **Veeva Systems (Current TSM)** | **LS Vert SaaS** | **$39,079** | **16.0%** | **75.0%** | **31.1%** | **9.9x** | **29.5x** | **26.7x** |

* **Relative Positioning & Premium Justification:** Veeva outscores the 8-peer median across every fundamental dimension—growing +510 bps faster (16.0% vs. 10.9% median), generating +1,170 bps higher gross margin (75.0% vs. 63.3%), and +650 bps higher GAAP EBITDA margin (31.1% vs. 24.6%), all with zero debt. Consequently, applying the midpoint between the 8-peer median (22.7x) and pure-play Vertical SaaS median (31.9x)—**27.3x NTM EV/GAAP EBITDA** on Veeva's **$1,324.9M** NTM GAAP EBITDA plus $7,242.9M net cash—implies **`$254.58/share`** (range `$218.68–$290.49`). Similarly, applying the 8-peer median **27.4x Forward P/E** to Veeva's **$10.16** NTM Non-GAAP EPS implies **`$277.80/share`** (range `$179.53–$284.91`).
* **Precedent M&A Cross-Check (0% Weight):** Historical vertical-software and life sciences SaaS take-privates (e.g., Dassault's 2019 acquisition of Medidata at ~$5.8B / ~8.5x NTM Rev; Thoma Bravo/Vista vertical SaaS buyouts at ~8x–11x Rev) confirm strong strategic floor value, but given Veeva's $44B+ market cap, PBC charter, and founder-CEO 9.4% stake, near-term M&A is highly unlikely; thus Precedent Transactions receive **0% weight**.

---

## 5. SCENARIO ANALYSIS & PROBABILITY-WEIGHTED CROSS-CHECK

| Scenario (`Scenarios` Tab) | Prob. | FY26–31E Rev CAGR | FY31E GAAP EBIT % | FY31E Rev ($M) | Perp DCF | Exit Mult DCF | Blended Target | Weighted Contrib. |
|---|---:|---:|---:|---:|---:|---:|---:|---:|
| **Bear Case (Case 1)** | 20% | 8.9% | 32.1% | $4,894.5 | $143.08 | $184.19 | **$194.73** | $38.95 |
| **Base Case (Case 2)** | 55% | 13.3% | 37.4% | $5,973.4 | $190.16 | $290.09 | **$249.39** | $137.16 |
| **Bull Case (Case 3)** | 25% | 16.8% | 41.3% | $6,933.2 | $242.45 | $399.43 | **$303.97** | $75.99 |
| **Probability-Weighted EV** | **100%** | **13.3%** | **37.3%** | **$5,996.4** | | | **$252.10** | **$252.10** |

The probability-weighted expected value (**$252.10**, `-7.2%` vs. $271.60) corroborates our **$249.00 HOLD** target cleanly, illustrating an asymmetric short-term risk/reward skew at $271.60 (-28% Bear downside vs. +12% Bull blended upside / +47% Bull exit-multiple upside).

---

## 6. KEY CATALYSTS & RISKS TO TARGET PRICE

### Upcoming Catalysts (Next 12 Months)
1. **Q3 FY2027 Earnings Release (December 3, 2026):** Management already pre-announced meet-or-exceed on November 5; focus will be on Q4 FY2027 guidance, Vault CRM go-lives, and early Vault AI bookings.
2. **Additional Top-20 Biopharma Vault CRM & EDC Selections (H1 2027):** Locking in a 15th/16th top-20 CRM commitment or displacing Medidata in another top-20 Vault EDC enterprise win would reinforce bull-case durability.
3. **IQVIA Clinical Operations Go-Live & Pull-Through (FY2027–FY2028):** Initial revenue ramp from IQVIA's October 2026 enterprise standardization on Veeva CTMS, eTMF, Study Startup, and Site Connect.
4. **Vault AI & Veeva Falcon Commercial Pricing Rollout (2027):** Concrete disclosure of agentic AI attach rates and Falcon consumption pricing could expand the $6B 2030 ceiling.
5. **Opportunistic $2.0B Share Buyback Execution (FY2027–FY2028):** ~$1.36B remaining authorization provides downside valuation support on pullbacks below $240.

### Key Upside & Downside Risks to Our $249.00 Target
* **Upside Risks (Could Drive Upgrade to Buy):** Faster-than-modeled Vault AI / Falcon agentic labor monetization adding $300M–$500M+ incremental ARR by FY30; 10-year Treasury yields retreating from 4.94% toward 4.00% (-100 bps WACC lifts Perpetuity DCF by +$28/share); or a share price pullback toward $230–$240 creating >+15% upside.
* **Downside Risks (Could Trigger Downgrade to Sell):** Additional top-20 pharma CRM defections to Salesforce Agentforce Life Sciences beyond the ~5–6 already lost; AI-driven field-rep seat compression outpacing agentic pricing; or protracted biotech clinical trial slowdown compressing R&D Cloud growth toward low double digits.

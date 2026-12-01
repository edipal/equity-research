# DRAFT — FOR INTERNAL ANALYST REVIEW ONLY (NOT INVESTMENT ADVICE)

**VALUATION ANALYSIS: The Estée Lauder Companies Inc. (NYSE: EL)**  
**Valuation Date:** 2026-11-30 (NYSE Close; prior trading day 2026-11-27 close: $111.67)  
**Prepared for Review By:** [ANALYST NAME — REVIEW REQUIRED]  
**Investment Rating:** **Sell**  
**Current Share Price:** **$114.94** (52-Week Range: **$66.22 – $121.64**)  
**12-Month Price Target:** **$94.00** (Unrounded Blended Target: **$94.29**)  
**Implied 12-Month Price Return:** **-18.2%** (Dividend Yield: 1.2% at $1.40/sh annualized; Implied Total Return: -17.0%)  
**Model Reference:** `research/companies/EL/models/EL_Financial_Model_2026-11-30.xlsx`  

---

## 1. EXECUTIVE VALUATION SUMMARY

We initiate coverage on **The Estée Lauder Companies Inc. (NYSE: EL)** with a **Sell** rating and a **12-month Price Target of $94.00** (unrounded: **$94.29**), implying **-18.2% downside** from the November 30, 2026 closing price of **$114.94**.

Our cautious valuation call is **not** a bearish rejection of CEO Stéphane de La Faverie's *Beauty Reimagined* turnaround. On the contrary, our Base Case financial model gives Estée Lauder **full credit** for executing management's November 2, 2026 raised FY2027 guidance and November 4, 2026 Shanghai Capital Markets Day Fiscal 2030 Ambition: we project a **4.9% 5-year revenue CAGR** ($15,049M in FY2026A to $19,118M in FY2031E), gross margin expansion to **77.3%** (inside management's 76%–78% FY2030 target), GAAP/Adjusted operating margin recovery to **17.2% in FY2030E** and **17.6% in FY2031E** (inside the 16.5%–18.5% FY2030 target), effective tax rate improvement to **29.0%**, and a 2.2x expansion in Levered Free Cash Flow from $1,316M (FY2026A) to $2,967M (FY2031E) `[ASSUMPTION]`.

Rather, our **Sell** rating reflects **valuation discipline after a +73.6% rally off the 52-week low ($66.22)**. At $114.94 per share—translating to a diluted Market Capitalization of **$42,273.8M** and an Enterprise Value of **$46,326.8M**—the market already values EL at **33.5x FY2027E Adjusted EPS ($3.43)**, **25.9x FY2028E Adjusted EPS ($4.44)**, and **17.4x LTM Adjusted EBITDA ($2,668M)**. That represents a **+54% forward P/E premium** over the 10-peer Global Prestige Beauty & Personal Care median (21.8x) and prices in virtually our entire **Bull Case ($117.00, +1.8% upside)**, leaving highly asymmetric downside toward our **Bear Case ($69.00, -40.0%)** if China macro, Hainan travel retail, tariffs, or M·A·C/Makeup margins disappoint.

| Valuation Methodology | Low ($/sh) | Base ($/sh) | High ($/sh) | Weight | Weighted Base ($/sh) | Implied Return (Base) |
|---|---:|---:|---:|---:|---:|---:|
| **DCF — Perpetuity Growth (Primary, 10.32% WACC, 2.75% g)** | $63.98 | $72.88 | $84.47 | 50% | $36.44 | -36.6% |
| **Trading Comps — EV / FY2028E Adjusted EBITDA (15.2x Median)** | $96.61 | $128.28 | $143.48 | 30% | $38.48 | +11.6% |
| **Trading Comps — Forward P/E on FY2028E Adj. EPS (21.8x Median)** | $78.56 | $96.82 | $118.52 | 20% | $19.36 | -15.8% |
| *DCF — Exit Multiple Cross-Check (15.5x FY31E EBITDA, N=5.0)* | *$109.01* | *$118.49* | *$128.36* | *0%* | *$0.00* | *+3.1%* |
| *Precedent M&A Transactions (Cross-Check Only — Lauder ~82% Vote)* | *N/A* | *N/A* | *N/A* | *0%* | *$0.00* | *N/A* |
| **Blended 12-Month Price Target (Unrounded / Rounded)** | **$76.68** | **$94.29** | **$108.98** | **100%** | **$94.29 → $94.00** | **-18.2%** |

*Source: `EL_Financial_Model_2026-11-30.xlsx` (`Valuation Summary` tab). Standardized Rating Scale: Buy (`>= +15.0%`), Hold (`-10.0% to +15.0%`), Sell (`<= -10.0%`).*

---

## 2. WEIGHTED AVERAGE COST OF CAPITAL (WACC)

We compute WACC on a **gross-capitalization basis (`E + D + P`)** per institutional standards, excluding ASC 842 operating lease liabilities ($1,949M as of Q1 FY2027, since operating lease rent is fully expensed inside GAAP EBIT and UFCF) and excluding Non-Controlling Interest ($0M as of Q1 FY2027):

| WACC Component | Symbol | Value | Source / Methodology |
|---|---|---:|---|
| Risk-Free Rate (10-Year US Treasury Yield) | `Rf` | **4.92%** | CBOE `^TNX` close (4.923%) on 2026-11-30 (`yfinance`) |
| Levered Equity Beta (5Y Monthly vs. S&P 500) | `β` | **1.23** | `yfinance` 5Y monthly beta for NYSE: EL as of 2026-11-30 |
| Equity Risk Premium (US Implied ERP) | `ERP` | **5.25%** | `[ASSUMPTION]` Institutional Damodaran US implied ERP benchmark |
| **Cost of Equity (`Ke = Rf + β × ERP`)** | **`Ke`** | **11.38%** | `4.92% + 1.23 × 5.25% = 11.3775%` |
| Pre-Tax Cost of Debt (Senior Unsecured YTM) | `Kd` | **5.65%** | `[ASSUMPTION]` `Rf` (4.92%) + ~73 bps IG credit spread (vs. 2034–53 notes 5.0%–5.75%) |
| Marginal Corporate Tax Rate | `t` | **26.00%** | `[ASSUMPTION]` 21% US federal + 5% state/foreign tax shield |
| **After-Tax Cost of Debt (`Kd × (1 - t)`)** | **`Kd(1-t)`** | **4.18%** | `5.65% × (1 - 26.0%) = 4.181%` |
| Market Value of Equity (Diluted TSM) | `E` | **$42,273.8M** | `$114.94 × 367.79M` diluted shares (**85.36%** weight) |
| Total Gross Financial Debt (Q1 FY27) | `D` | **$7,251.0M** | Q1 FY27 10-Q: $503M current + $6,748M LT debt (**14.64%** weight) |
| Preferred Stock | `P` | **$0.0M** | Q1 FY27 10-Q (**0.00%** weight; `Kp = 0.00%`) |
| **Total Gross Capitalization (`E + D + P`)** | **`V`** | **$49,524.8M** | Weight sum check = **100.00%** |
| **Weighted Average Cost of Capital (WACC)** | **`WACC`** | **10.32%** | `(85.36% × 11.38%) + (14.64% × 4.18%) = 10.324%` |

*Note on Beta & Rate Regime:* Estée Lauder's 1.23 beta reflects five years of elevated drawdowns and China/travel-retail cyclicality relative to lower-beta CPG staples (PG 0.36, CL 0.31, UL 0.46) and European beauty leader L'Oréal (0.85). Combined with a 4.92% 10-year Treasury yield, the resulting 10.32% WACC sets a high bar for back-loaded turnaround cash flows—demonstrating why valuation multiple expansion cannot substitute for near-term free cash flow yield in a ~5% risk-free rate environment.

---

## 3. DISCOUNTED CASH FLOW (DCF) ANALYSIS

### Explicit 5-Year Unlevered Free Cash Flow (`FY2027E–FY2031E`, Base Case)
All explicit cash flow lines link directly via live formulas from `Income Statement`, `Cash Flow Statement`, and `Balance Sheet`. **Stock-Based Compensation ($318M–$344M/yr, ~1.8%–2.0% of revenue) is strictly retained as a real economic expense inside GAAP EBIT and UFCF**—never added back.

| Base Case UFCF Bridge ($M) | FY2027E | FY2028E | FY2029E | FY2030E | FY2031E | 5Y Total |
|---|---:|---:|---:|---:|---:|---:|
| **Net Sales** | **$15,913** | **$16,745** | **$17,565** | **$18,366** | **$19,118** | **$87,707** |
| *YoY Revenue Growth %* | *+5.7%* | *+5.2%* | *+4.9%* | *+4.6%* | *+4.1%* | *4.9% CAGR* |
| **GAAP Operating Income (EBIT — Incl. SBC & PRGP)** | **$1,896** | **$2,534** | **$2,881** | **$3,159** | **$3,365** | **$13,834** |
| *GAAP EBIT Margin %* | *11.9%* | *15.1%* | *16.4%* | *17.2%* | *17.6%* | *15.8% Avg* |
| Less: Cash Taxes on EBIT (33.5% → 28.5% ETR) | ($635) | ($798) | ($864) | ($916) | ($959) | ($4,173) |
| **NOPAT** | **$1,261** | **$1,736** | **$2,016** | **$2,243** | **$2,406** | **$9,661** |
| Plus: Depreciation & Amortization (D&A) | $780 | $787 | $790 | $808 | $822 | $3,987 |
| Less: Capital Expenditures (4.0% → 3.5% of Rev) | ($637) | ($636) | ($650) | ($661) | ($669) | ($3,253) |
| Less: Change in Net Working Capital (ΔNWC) | ($238) | $14 | $78 | $58 | $71 | ($16) |
| **Unlevered Free Cash Flow (UFCF)** | **$1,166** | **$1,901** | **$2,235** | **$2,448** | **$2,630** | **$10,380** |
| *UFCF Margin %* | *7.3%* | *11.4%* | *12.7%* | *13.3%* | *13.8%* | *11.8% Avg* |
| Mid-Year Discount Period (`t - 0.5`) | 0.5 | 1.5 | 2.5 | 3.5 | 4.5 | — |
| Mid-Year Discount Factor (`WACC = 10.32%`) | 0.9520 | 0.8630 | 0.7822 | 0.7090 | 0.6426 | — |
| **Present Value of Explicit UFCF** | **$1,110** | **$1,640** | **$1,748** | **$1,736** | **$1,690** | **$7,925** |

*Source: `EL_Financial_Model_2026-11-30.xlsx` (`DCF` tab). Positive ΔNWC in FY27E ($238M outflow) reflects working capital rebuild and PRGP severance cash payouts consistent with management's $1.4B–$1.5B FY27 CFO guidance; FY28E–FY31E reflect modest DIO optimization (194 → 178 days).*

### Terminal Value, Enterprise-to-Equity Bridge & TV Concentration Disclosure
- **Perpetuity Growth Method (Primary, `g = 2.75%`, Mid-Year `N - 0.5 = 4.5` Discounting):**
  - `Undiscounted TV = $2,630M × (1.0275) / (10.324% - 2.75%) = $35,680M`
  - `PV of Terminal Value = $35,680M / (1.10324)^4.5 = $22,932M`
  - `Implied Enterprise Value = $7,925M + $22,932M = $30,857M`
  - **TV % of EV Diagnostic Disclosure (`74.3%`):** Terminal Value represents **74.3% of Implied EV**—modestly above the 50%–70% mature-company diagnostic benchmark flagged by `validate_dcf.py`. This concentration is mathematically normal for an early-inflection turnaround whose UFCF more than doubles between FY2027E ($1,166M, weighed down by $220M PRGP restructuring charges and $238M working capital outflow) and normalized FY2031E ($2,630M). In strict accordance with institutional modeling discipline, we do **not** artificially alter WACC or `g` to force TV/EV below 70%; instead, we cross-check thoroughly via Exit Multiple TV and 10-peer trading comps.
  - **Implied End-of-Year Exit Multiple:** Compounding mid-year perpetuity TV by `(1 + WACC)^0.5` yields an implied end-of-year exit multiple of **9.0x FY31E GAAP EBITDA ($4,187M)**—reflecting the heavy discount imposed by a 10.32% WACC.
  - **Complete Equity Bridge & TSM Diluted Shares:**
    - `Implied EV ($30,856.8M) - Gross Debt ($7,251.0M) - Preferred ($0.0M) - NCI ($0.0M) + Cash ($3,198.0M) + Equity Inv ($0.0M) = Implied Equity Value ($26,803.8M)`
    - `TSM Diluted Shares = 362.33M Basic (247.82M Class A + 114.51M Class B as of Oct 26, 2026) + 5.46M Unvested RSUs ($0 strike) + 0.00M OTM Options (8.65M @ $169.68 WAEP) = 367.79M`
    - **Implied Base DCF Share Price (Perpetuity):** **`$72.88`** (`-36.6%` vs. `$114.94`).
- **Exit Multiple Cross-Check (`15.5x` FY31E GAAP EBITDA, End-of-Year `N = 5.0` Discounting):**
  - `Undiscounted Exit TV = $4,187M × 15.5x = $64,897M`, discounted strictly at `(1.10324)^5.0` → `PV of Exit TV = $39,707M`
  - `Implied EV = $47,631M` → `Implied Equity Value = $43,578M` → **`$118.49/sh`** (`+3.1%` vs. `$114.94`).
  - **Key Insight:** Even applying the full 15.5x mature peer multiple to normalized FY2031E EBITDA (five years out!) yields only `$118.49`—just +3.1% above today's $114.94 share price!

### 5×5 Live-Formula DCF Sensitivity Matrices ($/share)

**Table A: Perpetuity DCF — WACC vs. Terminal Growth Rate (`g`)** *(Center Cell = `$72.88`)*

| WACC \ Terminal `g` | 1.75% | 2.25% | **2.75% (Base)** | 3.25% | 3.75% |
|---|---:|---:|---:|---:|---:|
| **9.32% (-100 bps)** | $75.38 | $80.27 | $85.90 | $92.45 | $100.18 |
| **9.82% (-50 bps)** | $69.91 | $74.12 | $78.93 | $84.47 | $90.92 |
| **10.32% (Base WACC)** | $65.07 | $68.73 | **$72.88** | $77.61 | $83.06 |
| **10.82% (+50 bps)** | $60.77 | $63.98 | $67.58 | $71.66 | $76.32 |
| **11.32% (+100 bps)** | $56.92 | $59.75 | $62.90 | $66.45 | $70.47 |

**Table B: Exit Multiple DCF — WACC vs. FY2031E Exit EV/EBITDA** *(Center Cell = `$118.49`)*

| WACC \ Exit Multiple | 13.5x | 14.5x | **15.5x (Base)** | 16.5x | 17.5x |
|---|---:|---:|---:|---:|---:|
| **9.32% (-100 bps)** | $109.47 | $116.76 | $124.05 | $131.34 | $138.63 |
| **9.82% (-50 bps)** | $106.98 | $114.10 | $121.23 | $128.36 | $135.48 |
| **10.32% (Base WACC)** | $104.56 | $111.52 | **$118.49** | $125.45 | $132.42 |
| **10.82% (+50 bps)** | $102.20 | $109.01 | $115.82 | $122.63 | $129.44 |
| **11.32% (+100 bps)** | $99.90 | $106.56 | $113.22 | $119.87 | $126.53 |

---

## 4. COMPARABLE COMPANY ANALYSIS (10 GLOBAL PEERS)

We benchmark Estée Lauder against 10 global prestige beauty, luxury, specialty retail, and personal care peers converted to USD as of November 30, 2026 (`EUR/USD = 1.0894`, `JPY/USD = 0.006265`, `yfinance`):

| Company (Ticker) | Market Cap ($M) | EV ($M) | LTM Rev ($M) | Rev Growth | Gross Margin | EBITDA Margin | EV / LTM Rev | EV / LTM EBITDA | Forward P/E |
|---|---:|---:|---:|---:|---:|---:|---:|---:|---:|
| L'Oréal S.A. (`OR.PA`) | $259,191 | $272,988 | $49,411 | +5.8% | 74.4% | 22.8% | 5.5x | 24.2x | 29.2x |
| LVMH (`MC.PA`) | $211,534 | $238,701 | $86,764 | -2.9% | 66.4% | 25.2% | 2.8x | 10.9x | 16.6x |
| e.l.f. Beauty (`ELF`) | $6,845 | $7,414 | $1,939 | +51.4% | 71.8% | 14.0% | 3.8x | 27.4x | 27.6x |
| Coty Inc. (`COTY`) | $3,878 | $6,667 | $5,785 | -1.4% | 62.6% | 13.5% | 1.2x | 8.6x | 16.0x |
| Ulta Beauty (`ULTA`) | $27,783 | $30,094 | $12,956 | +8.9% | 43.1% | 14.9% | 2.3x | 15.6x | 20.2x |
| Beiersdorf AG (`BEI.DE`) | $19,258 | $16,282 | $10,476 | -4.5% | 57.1% | 16.4% | 1.6x | 9.5x | 20.4x |
| Shiseido Co. (`4911.T`) | $10,435 | $11,843 | $6,373 | +8.1% | 78.1% | 12.5% | 1.9x | 14.9x | 33.6x |
| Procter & Gamble (`PG`) | $400,884 | $424,444 | $87,922 | +4.0% | 50.6% | 28.5% | 4.8x | 16.9x | 23.3x |
| Unilever PLC (`UL`) | $140,550 | $169,058 | $55,148 | +0.5% | 47.1% | 21.5% | 3.1x | 14.3x | 16.9x |
| Colgate-Palmolive (`CL`) | $78,459 | $84,563 | $21,285 | +4.6% | 60.6% | 23.7% | 4.0x | 16.8x | 24.1x |
| **Maximum** | — | — | — | **+51.4%** | **78.1%** | **28.5%** | **5.5x** | **27.4x** | **33.6x** |
| **75th Percentile** | — | — | — | **+7.5%** | **70.4%** | **23.5%** | **3.9x** | **16.9x** | **26.7x** |
| **Median** | — | — | — | **+4.3%** | **61.6%** | **19.0%** | **2.9x** | **15.2x** | **21.8x** |
| **25th Percentile** | — | — | — | **-0.9%** | **52.2%** | **14.2%** | **2.0x** | **11.8x** | **17.7x** |
| **Minimum** | — | — | — | **-4.5%** | **43.1%** | **12.5%** | **1.2x** | **8.6x** | **16.0x** |
| **Estée Lauder (`EL` — LTM/FY27E)** | **$42,274** | **$46,327** | **$15,283** | **+5.7%** | **76.0%** | **17.5%*** | **3.0x** | **17.4x*** | **33.5x*** |

*\*EL LTM EBITDA margin (17.5%) and EV/LTM EBITDA (17.4x) reflect Non-GAAP Adjusted EBITDA ($2,668M); GAAP LTM EBITDA ($1,806M) implies 25.7x EV/EBITDA. EL Forward P/E reflects $114.94 / FY27E Adjusted EPS ($3.43).*

### Relative Valuation Implication
To avoid penalizing Estée Lauder for trough FY2026–FY2027 PRGP transition earnings, we apply peer multiples generously to **FY2028E normalized post-PRGP run-rate metrics** (`$3,366M` Adjusted EBITDA and `$4.44` Adjusted Diluted EPS):
- **EV / FY2028E Adjusted EBITDA:** 25th (`11.8x`) = **$96.61** | Median (`15.2x`) = **$128.28** | 75th (`16.9x`) = **$143.48**.
- **Forward P/E on FY2028E Adjusted EPS:** 25th (`17.7x`) = **$78.56** | Median (`21.8x`) = **$96.82** | 75th (`26.7x`) = **$118.52**.

Notice the sharp divergence between EV/EBITDA (`$128.28`) and Forward P/E (`$96.82`): Estée Lauder's structurally elevated effective tax rate (**31.5% in FY2028E**, vs. 21%–24% for peers) and $7.25B gross debt interest burden compress net earnings conversion per dollar of EBITDA. Blending both multiples (30% EV/EBITDA + 20% Forward P/E) alongside our 50% Perpetuity DCF captures both EL's improving EBITDA power and its below-the-line tax/interest drag.

---

## 5. SCENARIO ANALYSIS & PROBABILITY-WEIGHTED CROSS-CHECK

| Scenario | Prob. | 5Y Rev CAGR | FY31E GM | FY31E EBIT Margin | Term. `g` | Blended Target ($/sh) | Weighted Contrib. | vs. Spot ($114.94) |
|---|---:|---:|---:|---:|---:|---:|---:|---:|
| **Bear Case (`Case = 1`)** | 25% | +2.6% | 75.2% | 14.2% | 2.25% | **$68.52 → $69.00** | $17.13 | -40.0% |
| **Base Case (`Case = 2`)** | 50% | +4.9% | 77.3% | 17.6% | 2.75% | **$94.29 → $94.00** | $47.15 | -18.2% |
| **Bull Case (`Case = 3`)** | 25% | +7.1% | 78.5% | 20.0% | 3.00% | **$116.87 → $117.00** | $29.22 | +1.8% |
| **Probability-Weighted EV** | **100%** | **+4.9%** | **77.1%** | **17.4%** | **2.69%** | **$93.49** | **$93.49** | **-18.7%** |

*Arithmetic check: `0.25 × $68.52 + 0.50 × $94.29 + 0.25 × $116.87 = $17.13 + $47.145 + $29.2175 = $93.49` — aligning within 0.8% of our `$94.00` headline 12-month Price Target.*

---

## 6. KEY CATALYSTS & VALUATION RISKS (12–18 MONTHS)

### Upcoming Dated Catalysts
1. **Q2 FY2027 Earnings Release (~Early February 2027):** Crucial test of holiday selling season velocity (historically EL's largest quarter), M·A·C Sephora/Kohl's sell-through, Double 11 (Singles' Day) Mainland China performance, and initial Forest Essentials consolidation impact.
2. **March 15, 2027 Senior Note Maturity ($500M, 3.15%):** First major post-reset debt retirement—will confirm management's commitment to retiring debt out of FCF rather than refinancing at ~5.5%+.
3. **Q3 / Q4 FY2027 Earnings (~May & August 2027):** Verification of PRGP substantial completion (10,000 position reduction), FY2027 CFO delivery ($1.4B–$1.5B guidance), and initial FY2028 guidance confirming the step-change margin jump toward 15%+ promised at the Nov 4, 2026 Shanghai CMD.
4. **FY2027 Annual Intangible Impairment Test (April 1, 2027):** Critical watchpoint for TOM FORD ($1,805M carrying value, 19% cushion), Too Faced ($62M, 13% cushion), and Dr.Jart+ ($37M, 4% cushion) if Treasury yields remain near ~5%.

### Upside Risks to Our Sell Rating
- **Faster-Than-Modeled China & Travel Retail Rebound:** If Mainland China prestige beauty grows >8%–10% annually and Asian travel retail restocks sharply, EL could surpass 7% organic revenue growth and hit 18%–20% operating margins ahead of FY2030, driving shares toward our **$117.00 Bull Case** or higher.
- **Interest Rate Decline / Multiple Re-Rating:** A 100 bps decline in the 10-year Treasury yield (`Rf` falling from 4.92% to 3.92%) paired with beta compression toward L'Oréal's 0.85 would reduce WACC by ~150–200 bps, lifting Perpetuity DCF value above $105–$120/share.
- **Sustained Fragrance Hypergrowth (+15%–20%):** Continued breakout growth at Le Labo, Jo Malone London, and TOM FORD could permanently mix-shift EL's gross and operating margins higher than modeled.

### Downside Risks Supporting Our Sell Rating
- **Tariff Escalation or China Macro Relapse:** Renewed U.S.–China tariffs or Chinese consumer weakness (26.1% destination sales exposure) would derail the top-line recovery and expose EL's 33.5x FY27E P/E multiple to severe de-rating toward **$69.00**.
- **PRGP Reinvestment Leakage:** Rising customer acquisition costs on TikTok Shop and Amazon Premium Beauty could absorb a larger share of the $1.2B gross PRGP savings than expected, stalling operating margins near 13%–14%.

---
*DRAFT — FOR INTERNAL ANALYST REVIEW ONLY (NOT INVESTMENT ADVICE). Analyst Sign-Off: `[ANALYST NAME — REVIEW REQUIRED]`.*

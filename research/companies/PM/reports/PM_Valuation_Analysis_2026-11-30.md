DRAFT — FOR INTERNAL ANALYST REVIEW ONLY (NOT INVESTMENT ADVICE)

# VALUATION ANALYSIS: Philip Morris International Inc. (NYSE: PM)

**Report Date:** November 30, 2026 | **Market Data As Of:** November 27, 2026  
**Prepared for Review By:** [ANALYST NAME — REVIEW REQUIRED]  
**Financial Model Source:** `research/companies/PM/models/PM_Financial_Model_2026-11-30.xlsx` (`recalc_xlsx.py`: 1,331 formulas, 0 errors; `validate_dcf.py`: PASS, 0 errors)

---

## Executive Valuation Summary

We initiate draft coverage of **Philip Morris International Inc. (NYSE: PM)** with a **HOLD** rating and a **12-Month Price Target of $197.00** (blended unrounded fair value **$196.72**), implying **+4.9% price upside** from the November 27, 2026 closing price of **$187.80** and a **+8.3% 12-month total shareholder return** inclusive of PMI's **3.4% annualized dividend yield** ($6.40/share following Q3 2026's 8.8% quarterly increase to $1.60). Under our standardized institutional rating framework (**Buy >= +15.0%**, **Hold -10.0% to +15.0%**, **Sell <= -10.0%**), PM sits cleanly in **HOLD** territory: operational execution is undeniably best-in-class, with Smoke-Free Business (SFB) surpassing 41.7% of LTM net revenues and 6.8% projected 5-year revenue CAGR, but following a +19.3% 1-year share rally to **17.3x FY2026E GAAP EV/EBITDA** and **22.3x FY2026E Adjusted P/E**, the market has already priced in substantial re-rating from legacy tobacco (10.2x median EV/EBITDA) toward global defensive consumer staples (15.6x median EV/EBITDA).

| Valuation Headline Metric | Value | Source / Formula |
|---|---|---|
| **Investment Rating** | **Hold** | Standardized Scale (Buy >= +15%, Hold -10% to +15%, Sell <= -10%) |
| **Current Share Price (2026-11-27 Close)** | **$187.80** | Yahoo Finance (`NYSE: PM`) |
| **12-Month Price Target (Rounded / Raw)** | **$197.00 / $196.72** | Weighted Blend: 50% DCF Perp / 25% DCF Exit / 25% Comps |
| **Implied 12-Month Price Return** | **+4.9%** | `($197.00 / $187.80) - 1` |
| **Forward Annualized Dividend Yield** | **3.4%** | `$6.40 / $187.80` (Q3 2026 dividend raised +8.8% to $1.60/qtr) |
| **Implied 12-Month Total Return** | **+8.3%** | `+4.9%` Price Return + `3.4%` Dividend Yield |
| **52-Week Trading Range (Intraday)** | **$146.35 – $214.35** | Yahoo Finance (Low 2025-12-04; High 2026-10-30) |
| **Fully Diluted Shares (TSM)** | **1,564.42M** | 1,558.66M Basic (Q3 26 10-Q) + 5.76M RSUs/PSUs (FY25 10-K Note 8) |
| **Market Capitalization (Fully Diluted)** | **$293,798M ($293.8B)** | `$187.80 × 1,564.42M` |
| **Total Gross Debt (Q3 2026A)** | **$47,562M ($47.6B)** | Q3 2026 10-Q (ST $2,525M + Curr LT $3,328M + LT $41,709M; ex-Op Leases) |
| **Cash & Cash Equivalents (Q3 2026A)** | **$6,683M ($6.7B)** | Q3 2026 10-Q Balance Sheet |
| **Net Debt (Q3 2026A)** | **$40,879M ($40.9B)** | `2.18x` LTM GAAP EBITDA / `2.11x` FY26E GAAP EBITDA |
| **Noncontrolling Interests / Equity Investments** | **$1,992M / $1,975M** | Q3 2026 10-Q Balance Sheet & Note 13 |
| **Current Enterprise Value (Full Bridge)** | **$334,694M ($334.7B)** | `MCap + Gross Debt + Pref ($0) + NCI - Cash - Equity Inv.` |

---

## 1. WACC Build (Gross-Capitalization Methodology)

We derive PMI's Weighted Average Cost of Capital (**WACC = 7.44%**, exact `7.4353%`) strictly on a **3-tranche gross-capitalization basis (`E + D + P`)** per institutional standards—never using Net Debt / EV and excluding Noncontrolling Interests from parent capital weights (NCI is deducted explicitly in the Enterprise-to-Equity bridge).

| WACC Component | Value | Basis / Source |
|---|---:|---|
| Risk-Free Rate ($R_f$) | 4.94% | 10-Year U.S. Treasury Yield (`^TNX` close `4.936%` on 2026-11-27) |
| Equity Risk Premium ($ERP$) | 5.00% | Institutional U.S. forward ERP benchmark `[ASSUMPTION]` |
| Levered Equity Beta ($\beta$) | 0.60 | Blume-adjusted 5Y defensive global tobacco/CPG beta `[ASSUMPTION]` |
| **Cost of Equity ($K_e = R_f + \beta \times ERP$)** | **7.94%** | `4.94% + 0.60 × 5.00%` |
| Pre-Tax Marginal Cost of Debt ($K_d$) | 5.50% | 10Y UST `4.94%` + `~56 bps` A2/A- spread (Apr 2026 10Y USD notes priced `4.875%`) `[ASSUMPTION]` |
| Marginal Corporate Tax Rate | 21.50% | Aligned to PMI FY2026 effective tax rate guidance (`~21.5%`, Q3 2026 Release) |
| **After-Tax Cost of Debt ($K_d \times (1 - T)$)** | **4.32%** | `5.50% × (1 - 21.50%)` |
| Market Cap ($E$, Fully Diluted) | $293,798M | **86.07%** of Total Gross Capital ($341,360M) |
| Total Gross Debt ($D$, Q3 2026A) | $47,562M | **13.93%** of Total Gross Capital ($341,360M) |
| Preferred Stock ($P$) | $0M | **0.00%** of Total Gross Capital (Check Sum = `100.00%`) |
| **Weighted Average Cost of Capital (WACC)** | **7.44%** | `(86.07% × 7.94%) + (13.93% × 4.32%) = 7.4353%` |

---

## 2. Discounted Cash Flow (DCF) Analysis

### Explicit 5-Year Operating & UFCF Projections (`FY2026E–FY2030E`, Base Case)

Our Base Case projects a **6.8% 5-year revenue CAGR** (`$40,648M` in FY2025A → `$56,481M` in FY2030E), anchored directly within PMI's CAGNY 2026 medium-term organic target (6%–8%) and driven by Smoke-Free Business compounding at a 13.0% CAGR (`41.5%` → `55.1%` of net revenues by FY2030E) while International Combustibles deliver modest pricing-led stability (`+5.6%` in FY26E tapering to `-0.7%` by FY30E). GAAP EBIT margins expand +590 bps over five years (`36.6%` FY25A → `39.6%` FY26E → `42.5%` FY30E) as higher-margin SFB scales and FY2025 non-recurring charges roll off. Crucially, **Stock-Based Compensation (`$254M` in FY25A, `~$284M–$367M` in FY26E–FY30E) remains strictly expensed** inside GAAP EBIT and Unlevered Free Cash Flow (never added back). All explicit annual UFCFs (`t = 1.0..5.0`) and Terminal Values (`t = 5.0`) are discounted strictly on an **End-of-Year (EOY)** basis.

| DCF Projection Line Item ($M) `[ASSUMPTION]` | FY2025A | FY2026E | FY2027E | FY2028E | FY2029E | FY2030E | 5Y CAGR |
|---|---:|---:|---:|---:|---:|---:|---:|
| Net Revenues | $40,648 | $43,695 | $46,805 | $50,043 | $53,277 | $56,481 | 6.8% |
| GAAP Operating Income (EBIT, SBC Expensed) | $14,892 | $17,303 | $18,909 | $20,618 | $22,323 | $24,004 | 10.0% |
| *GAAP EBIT Margin (%)* | *36.6%* | *39.6%* | *40.4%* | *41.2%* | *41.9%* | *42.5%* | *+590 bps* |
| Less: Unlevered Cash Taxes on EBIT (21.5%) | ($2,937) | ($3,720) | ($4,065) | ($4,433) | ($4,799) | ($5,161) | — |
| **NOPAT** | **$11,955** | **$13,583** | **$14,844** | **$16,185** | **$17,524** | **$18,843** | **9.5%** |
| Plus: Depreciation & Amortization | $1,996 | $2,054 | $2,106 | $2,152 | $2,184 | $2,259 | — |
| Less: Capital Expenditures | ($1,569) | ($1,529) | ($1,591) | ($1,601) | ($1,652) | ($1,694) | — |
| Plus / (Less): Change in Working Capital (`-ΔNWC`) | ($1,808) | ($784) | $202 | $220 | $232 | $245 | — |
| **Unlevered Free Cash Flow (UFCF)** | **$10,574** | **$13,323** | **$15,561** | **$16,955** | **$18,288** | **$19,653** | **10.2%** *(4Y)* |
| *Memo: GAAP EBITDA (SBC Expensed)* | *$16,888* | *$19,357* | *$21,016* | *$22,769* | *$24,507* | *$26,263* | *9.2%* |
| Discount Period (EOY Convention, Years) | — | 1.0 | 2.0 | 3.0 | 4.0 | 5.0 | — |
| Discount Factor (`1 / (1 + 7.4353%)^t`) | — | 0.9308 | 0.8664 | 0.8064 | 0.7506 | 0.6987 | — |
| **Present Value of Explicit UFCF ($M)** | — | **$12,401** | **$13,481** | **$13,673** | **$13,727** | **$13,731** | **Sum: $67,014** |

### Terminal Value, Equity Bridge & Diagnostic Disclosure

| Valuation Bridge Component ($M, except $/sh) | Perpetuity Growth (Primary: `g = 2.50%`) | Exit Multiple (Cross-Check: `15.0x` EBITDA) |
|---|---:|---:|
| PV of Explicit 5-Year UFCFs (`FY26E–FY30E`, EOY) | $67,014 | $67,014 |
| Undiscounted Terminal Value (`t = 5.0`) | $408,180 | $393,952 |
| **PV of Terminal Value (`1 / (1 + WACC)^5.0`)** | **$285,179** | **$275,238** |
| **Implied Enterprise Value (EV)** | **$352,192** | **$342,252** |
| *Terminal Value % of EV (Diagnostic Disclosure)* | *81.0%* | *80.4%* |
| Less: Total Gross Debt (Q3 2026A) | ($47,562) | ($47,562) |
| Less: Preferred Stock ($0) & Noncontrolling Interests | ($1,992) | ($1,992) |
| Plus: Cash ($6,683M) & Non-Operating Equity Investments ($1,975M) | $8,658 | $8,658 |
| **Implied Equity Value** | **$311,296** | **$301,356** |
| Divided By: Fully Diluted Shares (TSM, Millions) | 1,564.42 | 1,564.42 |
| **Implied Share Price ($/share)** | **$198.99** | **$192.63** |
| **Implied Upside / (Downside) vs. $187.80** | **+6.0%** | **+2.6%** |
| Cross-Check Implied Metric | Implied Exit Multiple: `15.5x` FY30E EBITDA | Implied Perpetuity `g`: `2.33%` |

> **Terminal Value Concentration Disclosure:** Present value of Terminal Value represents **81.0% of Implied EV** under Perpetuity Growth (and **80.4%** under Exit Multiple)—above the `50%–70%` mature-company diagnostic benchmark flagged by `validate_dcf.py`. We explicitly retain our fundamental inputs (`WACC = 7.44%`, `g = 2.50%`) without artificial tuning because an `~80%` TV share is mathematically normal for a low-beta, A2/A- defensive global compounder discounted at `~7.4%` with a 5-year explicit horizon and durable double-digit SFB reinvestment runway. Cross-checking via our `15.0x` Terminal EV/EBITDA Exit Multiple (`$192.63/sh`, implied `g = 2.33%`) and forward trading comps (`$195.51–$197.41/sh`) confirms tight convergence across all methodologies.

### 5×5 Live-Formula DCF Sensitivity Analysis (WACC × Terminal Growth `g`)

| WACC \ Terminal Growth (`g`) | 2.00% | 2.25% | **2.50% (Base)** | 2.75% | 3.00% |
|---|---:|---:|---:|---:|---:|
| **6.44%** (-100 bps) | $229.45 | $242.63 | $257.49 | $274.37 | $293.70 |
| **6.94%** (-50 bps) | $202.99 | $213.38 | $224.94 | $237.87 | $252.46 |
| **7.44% (Base WACC)** | $181.41 | $189.77 | **$198.99** | $209.18 | $220.52 |
| **7.94%** (+50 bps) | $163.47 | $170.33 | $177.82 | $186.03 | $195.07 |
| **8.44%** (+100 bps) | $148.33 | $154.04 | $160.22 | $166.96 | $174.31 |

*(Secondary WACC × Exit Multiple sensitivity: at Base WACC 7.44%, 13.0x–17.0x FY30E EBITDA implies **$169.17 – $192.63 – $216.09/share**.)*

---

## 3. Comparable Company Analysis

Because PMI's 41.7% Smoke-Free Business mix and 6.8% revenue growth profile straddle legacy tobacco and elite global consumer staples, we benchmark PM against **7 public peers** spanning **4 Global Tobacco Majors** (`MO`, `BTI`, `IMBBY`, `JAPAY`) and **3 Global Defensive CPG / Beverage Leaders** (`KO`, `PEP`, `MDLZ`). All figures are translated to USD at November 27, 2026 spot rates (`GBPUSD = 1.3082`, `USDJPY = 159.68`) and sourced from primary SEC filings and latest FY2026/H1 2026 corporate releases.

| Company (Ticker) | Cohort | Price ($) | Mkt Cap ($M) | EV ($M) | LTM Rev ($M) | Rev Gr. % | Gross Mgn % | EBITDA Mgn % | EV / EBITDA | P / E |
|---|---|---:|---:|---:|---:|---:|---:|---:|---:|---:|
| Altria Group (MO) | Global Tobacco | $76.89 | $128,329 | $149,693 | $23,517 | 1.0% | 63.4% | 48.0% | 13.3x | 15.8x |
| British American Tobacco (BTI) | Global Tobacco | $60.40 | $138,799 | $179,672 | $33,503 | 2.1% | 82.2% | 47.8% | 11.2x | 13.7x |
| Imperial Brands (IMBBY) | Global Tobacco | $45.92 | $36,277 | $48,216 | $11,094 | 2.1% | 63.0% | 53.8% | 8.1x | 10.3x |
| Japan Tobacco (JAPAY) | Global Tobacco | $18.04 | $64,042 | $69,678 | $24,330 | 6.0% | 56.0% | 31.1% | 9.2x | 15.9x |
| The Coca-Cola Company (KO) | Global CPG | $97.40 | $420,184 | $448,276 | $51,054 | 6.5% | 62.3% | 32.0% | 27.4x | 28.7x |
| PepsiCo, Inc. (PEP) | Global CPG | $144.60 | $197,668 | $238,874 | $98,241 | 4.6% | 54.2% | 19.1% | 12.8x | 18.1x |
| Mondelez International (MDLZ) | Global CPG | $67.77 | $86,746 | $106,861 | $39,898 | 3.5% | 34.3% | 17.2% | 15.6x | 21.3x |
| **Maximum (All 7 Peers)** | — | — | — | — | — | **6.5%** | **82.2%** | **53.8%** | **27.4x** | **28.7x** |
| **75th Percentile (All 7 Peers)** | — | — | — | — | — | **5.3%** | **63.2%** | **47.9%** | **14.4x** | **19.7x** |
| **Median (All 7 Peers)** | — | — | — | — | — | **3.5%** | **62.3%** | **32.0%** | **12.8x** | **18.1x** |
| **25th Percentile (All 7 Peers)** | — | — | — | — | — | **2.1%** | **55.1%** | **25.1%** | **10.2x** | **14.7x** |
| **Minimum (All 7 Peers)** | — | — | — | — | — | **1.0%** | **34.3%** | **17.2%** | **8.1x** | **10.3x** |
| *Sub-Group Median: Global Tobacco* | *4 Peers* | — | — | — | — | *2.1%* | *63.2%* | *47.9%* | *10.2x* | *14.7x* |
| *Sub-Group Median: Global CPG* | *3 Peers* | — | — | — | — | *4.6%* | *54.2%* | *19.1%* | *15.6x* | *21.3x* |
| **Philip Morris Intl (PM) — LTM Q3 26A** | **Target (LTM)** | **$187.80** | **$293,798** | **$334,694** | **$43,138** | **6.1%** | **67.7%** | **43.4%** | **17.9x** | **27.4x** |
| **Philip Morris Intl (PM) — FY2026E** | **Target (FY26E)** | **$187.80** | **$293,798** | **$334,694** | **$43,695** | **7.5%** | **68.4%** | **44.3%** | **17.3x** | **22.3x** *(Adj.)* |

### Relative Valuation Interpretation & Premium Justification
PM clearly deserves a structural multiple premium over legacy tobacco (`10.2x` EV/EBITDA) given its ~3x faster revenue growth (`+6.8%` 5Y CAGR vs. `2.1%` tobacco median) and >41% smoke-free mix, and deserves a modest premium to `PEP`/`MDLZ` (`12.8x–15.6x`) given its vastly superior `44%–46%` EBITDA margin (vs. `17%–19%`) and `68%–70%` gross margin—while warranting a discount to `KO` (`27.4x`) due to tobacco regulatory/excise tail risk and ~$41B net debt. Applying **16.5x FY2027E GAAP EBITDA** (`$21,016M`, range `15.0x–18.0x`) implies **$195.51/share** (`$175.36–$215.66`), and applying **21.5x FY2027E Adjusted Diluted EPS** (`$9.18`, range `19.5x–23.5x`, right at the `21.3x` CPG median) implies **$197.41/share** (`$179.05–$215.78`).

---

## 4. Valuation Reconciliation, Scenarios & Football Field

### Blended 12-Month Price Target Derivation

| Valuation Methodology | Low ($/sh) | Base ($/sh) | High ($/sh) | Weight | Weighted Base | Implied Return |
|---|---:|---:|---:|---:|---:|---:|
| DCF — Perpetuity Growth (`7.44%` WACC, `2.50%` `g`, EOY) | $170.33 | $198.99 | $237.87 | 50% | $99.49 | +6.0% |
| DCF — Exit Multiple (`15.0x` FY30E EBITDA, EOY) | $176.53 | $192.63 | $209.40 | 25% | $48.16 | +2.6% |
| Trading Comps — EV / FY2027E GAAP EBITDA (`15.0x–18.0x`) | $175.36 | $195.51 | $215.66 | 15% | $29.33 | +4.1% |
| Trading Comps — P / FY2027E Adj. EPS (`19.5x–23.5x`) | $179.05 | $197.41 | $215.78 | 10% | $19.74 | +5.1% |
| *Cross-Check: Pure-Play Tobacco Median EV/EBITDA (0% Wt)* | *$82.37* | *$110.97* | *$152.10* | *0%* | *$0.00* | *-40.9%* |
| *Reference: 52-Week Intraday Trading Range (0% Wt)* | *$146.35* | *$187.80* | *$214.35* | *0%* | *$0.00* | *0.0%* |
| **Blended 12-Month Price Target (Unrounded → Rounded)** | **$173.51** | **$196.72 → $197.00** | **$225.21** | **100%** | **$196.72** | **+4.9%** *(Rounded)* |

### Scenario Analysis & Probability-Weighted Cross-Check (Dynamic `Case` Switch Verified)

| Scenario | Prob. | 5Y Rev CAGR | FY30E EBIT Mgn | FY30E SFB Mix | Implied Value ($/sh) | Weighted Contrib. | vs. $187.80 |
|---|---:|---:|---:|---:|---:|---:|---:|
| **Bear Case (`Case = 1`)** | 20% | 3.5% | 38.0% | 53.5% | $140.99 | $28.20 | -24.9% |
| **Base Case (`Case = 2`)** | 60% | 6.8% | 42.5% | 55.1% | $196.72 | $118.03 | +4.8% |
| **Bull Case (`Case = 3`)** | 20% | 9.3% | 45.8% | 56.8% | $248.26 | $49.65 | +32.2% |
| **Probability-Weighted Expected Value** | **100%** | **6.6%** | **42.3%** | **55.1%** | **$195.88** | **$195.88** | **+4.3%** |

*Check:* `0.20 × $140.99 + 0.60 × $196.72 + 0.20 × $248.26 = $195.88/share`—within `$0.84` of our `$196.72` unrounded (`$197.00` rounded) Blended 12M Price Target!

---

## 5. Key Catalysts & Risks to Price Target

### Upcoming 12–18 Month Catalysts
1. **Q4 2026 Earnings & FY2027 Guidance (February 2027):** Key proof point on (a) whether International Smoke-Free re-accelerates in Q4 2026 post-Japan shipment phasing, (b) consumer elasticity during ZYN's U.S. transition to 20-pouch flagship cans, and (c) achievement of management's `~2.0x` Net Debt / Adjusted EBITDA target (unlocking potential FY2027E–FY2028E share buyback resumption).
2. **U.S. FDA PMTA Decision on IQOS ILUMA (2027E `[ASSUMPTION]`):** Regulatory authorization for bladeless *IQOS ILUMA* in the United States (filed October 2023) represents the single largest upside re-rating catalyst toward our Bull Case ($248/sh).
3. **ZYN ULTRA & U.S. Capacity Expansion Cadence (H1–H2 2027):** Commercial scaling of the 11 FDA-authorized *ZYN ULTRA* variants plus Aurora, Colorado capacity coming online to defend >70% U.S. value share against BAT's *Velo Plus*.
4. **European & Japanese Excise Policy Updates (2027):** Clarity on EU Tobacco Excise Directive (TED) harmonization proposals and post-October 2026 Japanese HTU consumer demand stabilization.

### Key Risks to Target Price
- **Downside Risks (toward Bear Case $141/sh):** Sustained U.S. modern oral price competition eroding ZYN margins; multi-year delay in *IQOS ILUMA* FDA approval; aggressive EU HTU excise parity legislation; sharp USD appreciation or Russia/Megapolis asset loss.
- **Upside Risks (toward Bull Case $248/sh):** Faster-than-expected *IQOS ILUMA* U.S. FDA PMTA approval in H1 2027; rapid international ZYN and VEEV scaling lifting SFB toward >60% of revenue ahead of 2030; earlier share buyback authorization as Net Debt/EBITDA drops below 1.8x in FY2027E.

---
*DRAFT — FOR INTERNAL ANALYST REVIEW ONLY (NOT INVESTMENT ADVICE). All model outputs reconciled to `research/companies/PM/models/PM_Financial_Model_2026-11-30.xlsx`.*

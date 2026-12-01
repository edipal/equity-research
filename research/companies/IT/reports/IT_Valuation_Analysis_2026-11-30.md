# DRAFT — FOR INTERNAL ANALYST REVIEW ONLY (NOT INVESTMENT ADVICE)

**VALUATION ANALYSIS: Gartner, Inc. (NYSE: IT)**  
**Report Date:** `2026-11-30` | **Market Close:** `2026-11-27`  
**Prepared for Review By:** `[ANALYST NAME — REVIEW REQUIRED]`  
**Model Reference:** `research/companies/IT/models/IT_Financial_Model_2026-11-30.xlsx` (`1,335` live formulas, `0` errors, `0` uncached, `validate_dcf.py` PASS)  

---

## 1. Executive Valuation Summary & Rating

We initiate coverage on **Gartner, Inc. (`NYSE: IT`)** with a **Buy** rating and a **12-Month Price Target of `$277.00`** (unrounded `$277.01`), representing **`+48.5%` implied upside** from the November 27, 2026 closing price of **`$186.56`** (`0.0%` dividend yield; capital returned exclusively via share repurchases).

| Valuation Snapshot (as of 2026-11-27 Close) | Value | Source / Methodology |
|---|---:|---|
| **Investment Rating** | **Buy** | Standardized Scale (`Buy >= +15%`, `Hold -10%..+15%`, `Sell <= -10%`) |
| **Current Share Price** | **$186.56** | NYSE: IT Close (`2026-11-27`, Yahoo Finance); `-68.1%` off `$584.01` 5Y High |
| **12-Month Price Target (Rounded)** | **$277.00** | Unrounded `$277.01` (`50%` DCF PG / `25%` DCF Exit / `25%` Comps) |
| **Implied 12-Month Return** | **+48.5%** | Capital appreciation only (`$277.00 / $186.56 - 1`) |
| **52-Week Trading Range** | **$124.25 – $256.90** | Low `2026-06-22` / High `2025-12-17` (Yahoo Finance) |
| **Fully Diluted Shares (TSM)** | **63.881M** | `63.081M` Basic (Q3 10-Q) + `0.800M` RSUs + `0.000M` OTM SARs (`$346.07` WAEP) |
| **Market Capitalization (Diluted)** | **$11,917.7M** | `$186.56 × 63.881M` fully diluted shares |
| **Total Gross Debt (Carrying Value)** | **$2,980.6M** | Q3 2026 10-Q BS (`$3,000.0M` fixed-rate principal; ex-ASC 842 leases) |
| **Less: Cash & Cash Equivalents** | **$1,633.1M** | Q3 2026 10-Q BS (`66%` held outside U.S.) |
| **Net Debt** | **$1,347.5M** | `0.9x` LTM GAAP EBITDA (`$1,493.5M`) / `0.8x` Adj. EBITDA |
| **Current Enterprise Value (EV)** | **$13,265.2M** | Market Cap + Gross Debt (`$2,980.6M`) + Pref (`$0`) + NCI (`$0`) - Cash (`$1,633.1M`) |
| **Current Multiples (LTM / FY27E)** | **8.9x / 8.5x EV/EBITDA** | `11.2x` Consensus Fwd P/E (`$16.62`); `10.9%` LTM FCF Yield (`$1,294.9M`) |
| **WACC / Perpetuity `g` / Exit Mult** | **8.79% / 2.25% / 10.5x** | Gross-Cap WACC (`E+D+P`), EOY Discounting (`t=1..5`), SBC Strictly Expensed |

### Blended Multi-Methodology Reconciliation

| Valuation Methodology | Weight | Low ($/sh) | Base ($/sh) | High ($/sh) | Weighted Base | Implied Return | Key Drivers / Range |
|---|---:|---:|---:|---:|---:|---:|---|
| **DCF — Perpetuity Growth** | **50%** | $259.25 | **$297.74** | $349.99 | $148.87 | +59.6% | WACC `8.79%` (`±50 bps`), `g = 2.25%` (`±50 bps`), EOY |
| **DCF — Exit Multiple** | **25%** | $240.21 | **$265.21** | $291.27 | $66.30 | +42.2% | WACC `8.79%` (`±50 bps`), `10.5x` (`±1.0x`) FY30E GAAP EBITDA |
| **Trading Comparables** | **25%** | $210.74 | **$247.34** | $283.95 | $61.84 | +32.6% | `9.5x / 11.0x / 12.5x` FY27E GAAP EBITDA (`$1,558.9M`) |
| *52-Week Trading Range (Memo)* | *0%* | *$124.25* | *$186.56* | *$256.90* | *$0.00* | *0.0%* | *Cross-check only (0% weight)* |
| **Blended 12M Target (Unrounded)** | **100%** | **$242.36** | **$277.01** | **$318.80** | **$277.01** | **+48.5%** | **50% DCF PG / 25% DCF Exit / 25% Comps** |
| **12-Month Price Target (Rounded)** | **100%** | **$242.00** | **$277.00** | **$319.00** | **$277.00** | **+48.5%** | **Rating: BUY (`>= +15.0%`)** |

*Source: `IT_Financial_Model_2026-11-30.xlsx` (`Valuation Summary` tab). All forward assumptions tagged `[ASSUMPTION]`.*

---

## 2. Weighted Average Cost of Capital (WACC) Build

We construct Gartner's WACC strictly on **Gross Capitalization Weights (`E + D + P`)** — never Net Debt — ensuring all capital weights remain bounded within `0%–100%` and sum to exactly `100.00%` (`WACC` tab).

| WACC Component | Value | Basis / Source Citation |
|---|---:|---|
| Risk-Free Rate (`Rf`) | **4.94%** (`4.936%`) | 10-Year U.S. Treasury Yield (`^TNX`, `2026-11-27` close, Yahoo Finance) |
| Raw 5-Year Monthly Beta (`IT` vs. `^GSPC`) | **0.97** (`0.9685`) | 60-month regression (Nov 2021 – Nov 2026; Yahoo raw beta `0.912`) |
| Blume-Adjusted Beta (`2/3 × Raw + 1/3 × 1.0`) | **0.98** (`0.9790`) | Standard institutional mean-reversion adjustment |
| Equity Risk Premium (`ERP`) | **5.00%** | Institutional U.S. forward Equity Risk Premium `[ASSUMPTION]` |
| **Cost of Equity (`Ke = Rf + Beta × ERP`)** | **9.83%** | `4.936% + 0.9790 × 5.00% = 9.831%` |
| Investment-Grade Credit Spread | **+121 bps** (`1.214%`) | Moody's `Baa3` / S&P `BBB-` / Fitch `BBB` IG corporate spread `[ASSUMPTION]` |
| Pre-Tax Marginal Cost of Debt (`Kd`) | **6.15%** | `4.936% + 1.214%` (cross-checked vs. Nov 2025 `5.60%` 2035 Senior Notes) |
| Normalized Marginal Tax Rate | **24.5%** | FY2025 10-K Note 12 (`24.7%` FY25 GAAP ETR; U.S. Fed + State + Foreign) `[ASSUMPTION]` |
| **After-Tax Cost of Debt (`Kd × (1 - t)`)** | **4.64%** | `6.15% × (1 - 0.245) = 4.643%` |
| Market Value of Equity (`E`) / Weight | **$11,917.7M / 79.99%** | `E / (E + D + P)` |
| Total Gross Debt (`D`) / Weight | **$2,980.6M / 20.01%** | `D / (E + D + P)` (ex-ASC 842 operating lease liabilities) |
| Preferred Stock (`P`) / Weight | **$0.0M / 0.00%** | `$0` preferred issued/outstanding (Q3 2026 10-Q) |
| **Weighted Average Cost of Capital (WACC)** | **8.79%** | `(79.99% × 9.831%) + (20.01% × 4.643%) = 8.793%` (`DCF_WACC`) |

---

## 3. Discounted Cash Flow (DCF) Valuation

### Operating & UFCF Architecture (SBC Strictly Expensed; Live-Linked to 3-Statement Model)

All explicit 5-year cash flows (`FY2026E–FY2030E`) link live from the `Income Statement`, `Cash Flow Statement`, and `Balance Sheet` tabs and toggle automatically via the single workbook `Case` selector (`Scenarios!C4`). Key methodological guardrails enforced:
- **Zero SBC Add-Back:** Stock-Based Compensation (`$160.9M` in FY2026E rising to `$187.8M` in FY2030E, `~2.45%–2.50%` of revenue) remains **fully expensed** inside GAAP EBIT (`$1,300.4M → $1,777.6M`) and DCF UFCF. We do NOT inflate FCF by adding back non-cash SBC.
- **Exclusion of One-Time Divestiture Gain:** FY2026E Recurring GAAP EBIT (`$1,300.4M`) explicitly removes the `$6.8M` non-recurring pre-tax gain from the February 5, 2026 Digital Markets divestiture so NOPAT reflects pure ongoing earnings power.
- **Exact Intangible Amortization Schedule:** Acquired intangible amortization follows Q3 2026 Form 10-Q Note 3 exactly (`$80.1M`, `$79.2M`, `$77.8M`, `$77.7M`, `$20.3M`), capturing the FY2030E step-down cleanly without distorting EBITDA or UFCF.
- **Prepaid Subscription Negative-NWC Float:** Working capital cash flows (`+$54.2M` to `+$78.0M/yr` in Base Case) flow live from the Balance Sheet (`Fees Receivable` at `92.5` DSO, `Deferred Commissions` at `7.9%` of Insights, `AP/Accrued` at `18.8%` of revenue, and `Deferred Revenue` at `55.5%–56.8%` of Insights revenue).
- **End-of-Year (`EOY`) Discounting:** Explicit UFCFs (`t = 1, 2, 3, 4, 5`) and both Terminal Value methods (`t = 5.0`) are discounted strictly at End-of-Year using `WACC = 8.79%`.

| Base Case UFCF Projection ($M) `[ASSUMPTION]` | FY2026E | FY2027E | FY2028E | FY2029E | FY2030E | 5Y Total |
|---|---:|---:|---:|---:|---:|---:|
| Total Consolidated Revenue | $6,435.8 | $6,662.1 | $6,972.7 | $7,320.6 | $7,667.1 | $35,058.3 |
| Recurring GAAP EBIT (SBC Expensed) | $1,300.4 | $1,376.4 | $1,487.6 | $1,602.4 | $1,777.6 | $7,544.4 |
| Less: Cash Taxes (`24.5%`) | ($318.6) | ($337.2) | ($364.5) | ($392.6) | ($435.5) | ($1,848.4) |
| **NOPAT (EBIAT)** | **$981.8** | **$1,039.2** | **$1,123.1** | **$1,209.8** | **$1,342.1** | **$5,696.0** |
| (+) Depreciation & Amortization | $179.9 | $182.5 | $185.8 | $191.2 | $139.1 | $878.5 |
| *Memo: Recurring GAAP EBITDA (SBC Expensed)* | *$1,480.2* | *$1,558.9* | *$1,673.5* | *$1,793.5* | *$1,916.8* | *$8,422.9* |
| (-) Capital Expenditures (`1.5%–1.6%` Rev) | ($96.5) | ($106.6) | ($111.6) | ($117.1) | ($122.7) | ($554.5) |
| (+/-) Change in Net Working Capital (Float) | +$85.4 | +$89.8 | +$118.7 | +$128.4 | +$132.1 | +$554.4 |
| **Unlevered Free Cash Flow (UFCF)** | **$1,150.5** | **$1,204.9** | **$1,316.1** | **$1,412.3** | **$1,490.6** | **$6,574.4** |
| UFCF Margin (% of Revenue) | 17.9% | 18.1% | 18.9% | 19.3% | 19.4% | 18.8% |
| EOY Discount Factor (`WACC = 8.79%`) | 0.9192 | 0.8449 | 0.7766 | 0.7138 | 0.6561 | — |
| **Present Value of Explicit UFCF** | **$1,057.5** | **$1,018.0** | **$1,022.1** | **$1,008.2** | **$978.0** | **$5,083.8** |

### Terminal Value, Equity Bridge & Diagnostic Disclosure

| Enterprise-to-Equity Bridge ($M, except per-share) | Perpetuity Growth (`g = 2.25%`) | Exit Multiple (`10.5x` EBITDA) |
|---|---:|---:|
| PV of Explicit 5-Year UFCF (`FY2026E–FY2030E`) | $5,083.8 | $5,083.8 |
| Undiscounted Terminal Value (End of FY2030E) | $23,293.8 | $20,126.1 |
| EOY Year 5 Discount Factor (`1 / 1.0879^5`) | 0.6561 | 0.6561 |
| **Present Value of Terminal Value (PV of TV)** | **$15,283.8** | **$13,205.4** |
| **Implied Enterprise Value (EV)** | **$20,367.6** | **$18,289.2** |
| *Terminal Value % of EV (Diagnostic — Untuned)* | *75.0%* | *72.2%* |
| Less: Total Gross Debt (Q3 2026A BS; ex-Leases) | ($2,980.6) | ($2,980.6) |
| Less: Preferred Stock & NCI | $0.0 | $0.0 |
| Plus: Cash & Cash Equivalents (Q3 2026A BS) | +$1,633.1 | +$1,633.1 |
| **Implied Equity Value** | **$19,020.1** | **$16,941.8** |
| Fully Diluted Shares (TSM) | 63.881M | 63.881M |
| **Implied Share Price ($/share)** | **$297.74** | **$265.21** |
| Implied Upside vs. Current (`$186.56`) | **+59.6%** | **+42.2%** |
| Implied Terminal Exit EV / FY30E EBITDA | 12.2x | 10.5x |

> **Terminal Value Concentration Disclosure (`75.0%` of EV):** Consistent with research-integrity guardrails, we did **not** tune WACC or terminal growth `g` to force TV `%` of EV inside the `50%–70%` mature-company diagnostic band flagged by `validate_dcf.py`. Gartner's `75.0%` TV share reflects the natural math of a capital-light subscription franchise (`1.6%` CapEx/Rev) compounding UFCF at `+6.7%/yr` over a 5-year explicit window at an `8.79%` WACC (`2.25%` perpetuity `g`, conservatively below long-term nominal U.S. GDP). Cross-checking via our conservative `10.5x` Exit Multiple (`$265.21/sh`) and Trading Comps (`$247.34/sh`) confirms substantial intrinsic value support without excessive terminal-value reliance.

### Live-Formula 5×5 Sensitivity Analysis (`WACC × Terminal Growth`, $/share)

| WACC \ Terminal `g` | 1.25% | 1.75% | **2.25% (Base)** | 2.75% | 3.25% |
|---|---:|---:|---:|---:|---:|
| **7.79% (-100 bps)** | $308.81 | $330.67 | $356.47 | $387.38 | $425.10 |
| **8.29% (-50 bps)** | $284.81 | $303.22 | $324.67 | $349.99 | $380.34 |
| **8.79% (Base WACC)** | $263.99 | $279.67 | **[$297.74]** | $318.80 | $343.67 |
| **9.29% (+50 bps)** | $245.78 | $259.25 | $274.65 | $292.39 | $313.07 |
| **9.79% (+100 bps)** | $229.70 | $241.38 | $254.62 | $269.73 | $287.15 |

*Notice that even in the most punitive corner of the Base Case sensitivity matrix (`9.79%` WACC / `1.25%` terminal `g`), implied intrinsic value is **`$229.70/sh` (`+23.1%` above `$186.56`)** — confirming that the current market price embeds negative structural growth rather than discount-rate sensitivity.*

---

## 4. Comparable Company Analysis (10 Enterprise Info Services & Research Peers)

We benchmark Gartner against **10 public peers** spanning premium information-services platforms (`SPGI`, `MCO`, `MSCI`, `VRSK`, `TRI`), financial/investment research workflow peers (`FDS`, `MORN`), pure-play IT research (`FORR`), and IT/federal advisory consultancies (`ACN`, `BAH`). All market data are verified from Yahoo Finance as of the November 27, 2026 close (`Comparable Companies` tab).

| Company | Ticker | Price ($) | Market Cap ($M) | Enterprise Value ($M) | LTM Rev ($M) | Rev Growth | Gross Margin | EBITDA Margin | EV / LTM Rev | EV / LTM EBITDA | Fwd P/E |
|---|---|---:|---:|---:|---:|---:|---:|---:|---:|---:|---:|
| **Gartner, Inc. (Target)** | **IT** | **$186.56** | **$11,918** | **$13,265** | **$6,444** | **-0.8%** | **70.2%** | **23.2%** | **2.1x** | **8.9x** | **11.2x** |
| S&P Global Inc. | SPGI | $461.24 | $133,948 | $150,320 | $16,293 | +6.8% | 71.0% | 51.6% | 9.2x | 17.9x | 22.9x |
| Moody's Corporation | MCO | $487.94 | $83,226 | $90,274 | $8,176 | +0.8% | 74.6% | 49.5% | 11.0x | 22.3x | 26.0x |
| MSCI Inc. | MSCI | $637.41 | $45,630 | $52,213 | $3,432 | +12.4% | 82.9% | 58.8% | 15.2x | 25.9x | 28.5x |
| Verisk Analytics | VRSK | $203.76 | $26,076 | $30,213 | $3,177 | +5.3% | 70.2% | 48.4% | 9.5x | 19.7x | 23.3x |
| FactSet Research | FDS | $323.12 | $11,329 | $12,670 | $2,476 | +6.3% | 50.6% | 36.4% | 5.1x | 14.1x | 14.8x |
| Thomson Reuters | TRI | $111.72 | $46,718 | $51,053 | $8,014 | +10.6% | 39.7% | 29.4% | 6.4x | 21.7x | 23.0x |
| Morningstar, Inc. | MORN | $234.44 | $8,614 | $10,034 | $2,621 | +8.9% | 63.1% | 27.4% | 3.8x | 13.9x | 15.5x |
| Forrester Research | FORR | $9.16 | $168 | $124 | $373 | -8.7% | 56.9% | 3.2% | 0.3x | 10.3x | 10.2x |
| Accenture plc | ACN | $241.84 | $140,802 | $145,109 | $74,183 | +6.2% | 32.0% | 18.1% | 2.0x | 10.8x | 15.0x |
| Booz Allen Hamilton | BAH | $88.85 | $10,355 | $14,913 | $10,981 | -3.9% | 22.6% | 11.2% | 1.4x | 12.2x | 12.9x |
| **Maximum** | — | — | — | — | — | **+12.4%** | **82.9%** | **58.8%** | **15.2x** | **25.9x** | **28.5x** |
| **75th Percentile** | — | — | — | — | — | **+8.4%** | **70.8%** | **49.2%** | **9.4x** | **21.2x** | **23.2x** |
| **Median (10 Peers)** | — | — | — | — | — | **+6.2%** | **60.0%** | **32.9%** | **5.7x** | **16.0x** | **19.2x** |
| **25th Percentile** | — | — | — | — | — | **+1.9%** | **42.5%** | **20.4%** | **2.4x** | **12.6x** | **14.8x** |
| **Minimum** | — | — | — | — | — | **-8.7%** | **22.6%** | **3.2%** | **0.3x** | **10.3x** | **10.2x** |

*Source: Yahoo Finance (`2026-11-27` close); Gartner LTM metrics linked from `IT_Financial_Model_2026-11-30.xlsx` (`Comparable Companies` tab).*

### Relative Multiple Justification (`11.0x` Applied Target Multiple)

Gartner currently trades at **`8.9x` LTM GAAP EBITDA** — below even distressed pure-play peer Forrester (`10.3x`, `-8.7%` revenue decline, `3.2%` margin), IT systems integrator Accenture (`10.8x`), and federal contractor Booz Allen (`12.2x`, `-3.9%` revenue decline) — despite commanding a **`70.2%` GAAP Gross Margin** (75th percentile of peers!) and **`23.2%` GAAP EBITDA margin** (`25.5%` Adjusted) with `>100%` FCF conversion. Because Gartner's near-term top-line growth (`+2.5%` CV) and GAAP EBITDA margin (`23%–25%`) trail the elite financial-data monopolies (`SPGI/MCO/MSCI/VRSK` at `18x–26x`), we apply a disciplined **`11.0x` target multiple** (`9.5x` Low / `12.5x` High) to FY2027E Recurring GAAP EBITDA (`$1,558.9M`) — representing a **`31%` discount to the 10-peer median (`16.0x`)** and a **`13%` discount to the 25th percentile (`12.6x`)**, aligned squarely with the research/advisory sub-group (`ACN 10.8x`, `BAH 12.2x`, `MORN 13.9x`, `FDS 14.1x`). This yields **`$247.34/sh`** (`$210.74 – $283.95`).

---

## 5. Scenario Analysis & Probability-Weighted Expected Value

All three scenarios run live through `Scenarios!C4` (`Case 1/2/3`) with `0.0000` Balance Sheet check across every period:

| Scenario | Prob. | FY25A–30E Rev CAGR | FY30E GAAP EBITDA % | DCF PG ($/sh) | DCF Exit ($/sh) | Blended Value ($/sh) | Return vs. `$186.56` | Weighted Contrib. |
|---|---:|---:|---:|---:|---:|---:|---:|---:|
| **Bear Case (Case 1 — GenAI Erosion)** | **25%** | -1.6% | 17.5% | $126.07 | $119.99 | **$145.72** | -21.9% | $36.43 |
| **Base Case (Case 2 — Gradual Recovery)** | **55%** | +3.4% | 25.0% | $297.74 | $265.21 | **$277.01** | +48.5% | $152.35 |
| **Bull Case (Case 3 — AI Governance)** | **20%** | +6.2% | 29.2% | $444.50 | $420.98 | **$398.48** | +113.6% | $79.70 |
| **Probability-Weighted Expected Value** | **100%** | — | — | — | — | **$268.48** | **+43.9%** | **$268.48** |

*Arithmetic verification: `0.25 × $145.72 + 0.55 × $277.01 + 0.20 × $398.48 = $36.43 + $152.36 + $79.70 = $268.48/sh` (`+43.9%` expected return), strongly corroborating our `$277.00` blended 12-month target price and `2.2:1` Base-to-Bear upside/downside skew.*

---

## 6. Key Catalysts & Risk Triggers (12–18 Months)

1. **Q4 2026 Earnings & FY2027 Initial Guidance (Expected Early February 2027):** First full-year clean post-Digital Markets reporting and initial FY2027 CV growth outlook; crossing `+3.5%–4.0%` ex-federal CV growth and holding `>=99%` wallet retention would catalyze immediate multiple re-rating from `8.5x` toward `11x+`.
2. **Anniversarying U.S. Federal / DOGE Headwind (Q1–Q2 2027):** With U.S. Federal already reduced to a `30 bps` drag in Q3 2026 (down from `~300 bps` in FY2025), clean year-over-year comparisons in 1H 2027 remove the largest optical drag on headline GTS CV growth.
3. **`AskGartner` Renewal & Pricing Realization (H1 2027):** Tracking renewal uplift among heavy `AskGartner` enterprise accounts and full realization of the November 2, 2026 `~3%` price increase provides the definitive empirical test of the GenAI moat thesis.
4. **Continued Opportunistic Buybacks (`$1.1B` Remaining Authorization):** Deploying `$950M–$1,100M/yr` at depressed `9x` EBITDA / `11x` P/E multiples retires another `~7%–8%` of shares annually, driving mid-teens GAAP EPS compounding (`$14.03` FY26E → `$16.11` FY27E → `$26.73` FY30E) even on `~4%` revenue growth.
5. **Downside Thesis-Breaker Watchpoints:** Two consecutive quarters of decelerating ex-federal CV (`<1.5%`), GTS wallet retention relapsing below `95%`, or GAAP EBITDA margin slipping below `21.0%` would validate the Bear Case (`$145.72`) and require rating downgrade.

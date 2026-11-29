# DRAFT — FOR INTERNAL ANALYST REVIEW ONLY (NOT INVESTMENT ADVICE)

**VALUATION ANALYSIS: O'Reilly Automotive, Inc. (NASDAQ: ORLY)**  
**Date:** November 28, 2026  
**Prepared for Review By:** [ANALYST NAME — REVIEW REQUIRED]  
**Model Reference:** `research/companies/ORLY/models/ORLY_Financial_Model_2026-11-28.xlsx` (Verified via `recalc_xlsx.py`: 0 errors, 1,372 live formulas, 0 uncached; `validate_dcf.py`: PASS, 0 errors)  
**Market Data As Of:** November 27, 2026 (NASDAQ Close: **$96.28**; 10-Year U.S. Treasury `^TNX`: **4.94%**)

---

## 1. EXECUTIVE VALUATION SUMMARY & RATING

We initiate coverage on **O'Reilly Automotive, Inc. (`NASDAQ: ORLY`)** with a **HOLD** rating and a **12-Month Price Target of $89.00** (implying **-7.6%** return from the November 27, 2026 closing price of **$96.28**; standardized rating thresholds: **Buy >= +15.0%**, **Hold -10.0% to +15.0%**, **Sell <= -10.0%**).

O'Reilly is unequivocally the highest-quality operator in the North American automotive aftermarket—supported by a 5-star moat anchored in its 32-DC / 399-Hub same-day distribution architecture, its structural crossing past **50.1% Professional (DIFM)** LTM revenue mix, **121.8% AP-to-inventory** supplier financing float, **33 consecutive years** of positive comparable store sales (+7.2% in Q3 2026; 12.8% two-year stack), and disciplined store expansion stepping up to **225–235** net new stores in FY2026E and **265–275** in FY2027E. However, at **$96.28** (**26.6x FY2027E P/E** and **18.1x FY2027E EV/EBITDA** vs. AutoZone at 17.7x P/E / 14.7x EV/EBITDA and Home Depot at 23.0x P/E / 16.4x EV/EBITDA), the equity already discounts near-flawless execution in a ~4.94% 10-year Treasury rate regime. With blended valuation at **$88.57** (rounded **$89.00**) and probability-weighted expected value at **$89.80** (-6.7%), we view risk/reward as balanced at current levels and highlight the **$80–$85** zone (or **<23x forward P/E**) as a far more compelling institutional entry point.

| Valuation Methodology | Low ($/sh) | Base ($/sh) | High ($/sh) | Weight | Weighted Base | Implied Return vs. $96.28 |
|---|---:|---:|---:|---:|---:|---:|
| **DCF — Perpetuity Growth** (WACC 8.06%, g 3.00%) | $54.59 | $66.14 | $83.35 | 15% | $9.92 | -31.3% |
| **DCF — Exit Multiple** (18.0x FY30E EBITDA) | $82.42 | $91.61 | $101.20 | 35% | $32.06 | -4.8% |
| **Trading Comps — EV / NTM EBITDA** (14.2x–20.0x) | $73.57 | $95.80 | $107.48 | 25% | $23.95 | -0.5% |
| **Trading Comps — NTM P/E** (19.0x–27.5x FY27E EPS) | $68.86 | $90.56 | $99.62 | 25% | $22.64 | -5.9% |
| *52-Week Trading Range (Cross-Check Only)* | *$82.73* | *$96.28* | *$101.70* | *0%* | *$0.00* | *+0.0%* |
| **Blended 12-Month Implied Valuation (Unrounded)** | **$72.64** | **$88.57** | **$99.70** | **100%** | **$88.57** | **-8.0%** |
| **12-Month Price Target (Rounded) / Rating** | **$73.00** | **$89.00** | **$100.00** | **HOLD** | **$89.00** | **-7.6%** |

*Source: Internal draft model (`ORLY_Financial_Model_2026-11-28.xlsx`, `Valuation Summary` tab) `[ASSUMPTION]`. Precedent M&A transactions are assigned 0% weight (excluded) because an $85B EV category leader is an acquirer, not a plausible takeover target.*

---

## 2. WEIGHTED AVERAGE COST OF CAPITAL (WACC) BUILD

We compute O'Reilly's WACC using a strict **3-tranche gross capitalization structure (`E + D + P`)** per institutional standards (`WACC` tab):

- **Fully Diluted Share Count (TSM):** Per Q3 2026 Form 10-Q (cover page as of November 2, 2026), basic shares outstanding total **802.049 million**. Per Note 12 (as of September 30, 2026), **8.071 million** employee stock options are outstanding at a weighted-average strike price of **$51.18** (0 unvested RSUs, 0 convertibles). Under the Treasury Stock Method at $96.28, option proceeds ($413.1M) repurchase 4.290M shares, adding **3.781 million** net dilutive shares for **805.830 million fully diluted shares** and a diluted equity market capitalization (`E`) of **$77,585.3 million**.
- **Gross Debt (`D`) & Preferred (`P`):** Gross balance-sheet debt carrying value is **$7,711.5 million** as of September 30, 2026 (Q3 2026 Form 10-Q; principal $7,750.0M across 12 Senior Notes tranches + $450M commercial paper). ASC 842 operating lease liabilities ($2,584.9M total) are **excluded** from debt because lease rent is fully expensed inside EBIT and UFCF (preventing double-counting). Preferred stock (`P`) is **$0.0 million**. Total Gross Capitalization (`E + D + P`) equals **$85,296.8 million** (**90.96% Equity / 9.04% Debt / 0.00% Preferred**; weight sum = 100.00%).
- **Cost of Equity (`Ke`):** Risk-free rate of **4.94%** (10-Year U.S. Treasury `^TNX` close on 2026-11-27) + Blume-adjusted beta of **0.701** (`0.67 × 0.554 raw 5Y yfinance beta + 0.33 × 1.00`; 5Y monthly OLS regression vs. S&P 500 = `0.514`) × institutional U.S. Equity Risk Premium of **5.00%** `[ASSUMPTION]` = **8.45% (`8.446%`)**.
- **After-Tax Cost of Debt (`Kd`):** Pre-tax marginal 10-year debt yield of **5.40%** `[ASSUMPTION]` (reflecting O'Reilly's BBB/Baa1 credit profile and its March/August 2026 Senior Note issuances: 5.10% due 2036 and 5.55% due 2037; +46 bps over 10Y UST) × `(1 - 22.7% FY26E effective tax rate)` = **4.17% (`4.174%`)**.
- **Base Case WACC:** `(90.96% × 8.446%) + (9.04% × 4.174%) = 7.682% + 0.377% =` **8.06% (`8.060%`)**.

---

## 3. DISCOUNTED CASH FLOW (DCF) ANALYSIS

Our 5-year DCF (`DCF` tab) links directly to Task 2's 3-statement model (`Income Statement`, `Cash Flow Statement`, `Balance Sheet`) and shares the single workbook `Case` selector on `Scenarios`. Stock-based compensation (~$38M–$48M/yr, 0.2% of sales) remains **expensed as a real economic cost** inside EBIT and UFCF.

### Base Case Explicit UFCF Projections (FY2026E–FY2030E) `[ASSUMPTION]`
| Line Item ($M) | FY2025A | FY2026E | FY2027E | FY2028E | FY2029E | FY2030E |
|---|---:|---:|---:|---:|---:|---:|
| **Revenue** | $17,782.0 | $19,239.6 | $20,461.8 | $21,655.8 | $22,835.1 | $23,997.6 |
| **Operating Income (EBIT)** | $3,460.6 | $3,828.7 | $4,092.4 | $4,396.1 | $4,681.2 | $4,967.5 |
| Less: Cash Taxes on EBIT | ($749.7) | ($869.1) | ($941.2) | ($1,011.1) | ($1,076.7) | ($1,142.5) |
| **NOPAT** | **$2,710.9** | **$2,959.6** | **$3,151.1** | **$3,385.0** | **$3,604.5** | **$3,825.0** |
| Plus: D&A | $511.2 | $557.9 | $613.9 | $649.7 | $707.9 | $743.9 |
| Less: Capital Expenditures | ($1,168.8) | ($1,346.8) | ($1,350.5) | ($1,299.3) | ($1,278.8) | ($1,247.9) |
| Less/Plus: Δ Operating NWC *(+ = Cash Inflow)* | ($285.5) | $78.4 | $115.8 | $103.4 | $103.9 | $107.9 |
| **Unlevered Free Cash Flow (UFCF)** | **$1,767.8** | **$2,249.2** | **$2,530.3** | **$2,838.7** | **$3,137.5** | **$3,428.9** |
| *UFCF Margin (% of Sales)* | *9.9%* | *11.7%* | *12.4%* | *13.1%* | *13.7%* | *14.3%* |
| *Memo: GAAP EBITDA* | *$3,971.8* | *$4,386.6* | *$4,706.2* | *$5,045.8* | *$5,389.1* | *$5,711.4* |
| Mid-Year Period (`t - 0.5`) | — | 0.5 | 1.5 | 2.5 | 3.5 | 4.5 |
| **PV of Explicit UFCF (@ 8.06% WACC)** | — | **$2,163.7** | **$2,252.6** | **$2,338.8** | **$2,392.2** | **$2,418.7** |

*Note: Positive ΔNWC cash inflows in FY26E–FY30E reflect O'Reilly's structural ~122% AP-to-inventory supplier finance moat, whereby new store inventory is >100% funded by 360-day vendor payables.*

### Terminal Value, Discounting Conventions & Equity Bridge
- **PV of Explicit 5-Year UFCFs (`t = 0.5..4.5`):** **$11,566.0 million**.
- **Perpetuity Growth Method (`g = 3.00%`, mid-year `(1 + WACC)^4.5` discounting):**
  - Undiscounted Terminal Value = `$3,428.9M × 1.030 / (8.060% - 3.000%) = $69,801.2M`
  - PV of Terminal Value (`t = 4.5`) = **$49,246.6M** → **Implied EV = $60,812.5M**
  - Equity Bridge: `$60,812.5M EV - $7,711.5M Gross Debt + $194.4M Cash = $53,295.5M Equity Value ÷ 805.83M shares =` **$66.14/share** (`-31.3%` vs. $96.28).
  - **Diagnostic Disclosure (TV % of EV = 81.0%):** Terminal value represents **81.0%** of Implied EV, exceeding the 50%–70% mature-company diagnostic benchmark (`validate_dcf.py` informational warning). We **explicitly retain fundamental assumptions without tuning WACC or `g`**: the elevated TV proportion reflects (i) front-loaded growth CapEx ($6.52B cumulative over FY26E–FY30E, or ~6.0% of sales vs. ~3.0% D&A, funding 1,340 new stores and new DCs) and (ii) O'Reilly's long-duration reinvestment runway. Moreover, applying `g = 3.00%` directly to Year-5 UFCF (which still bears ~$500M+ of growth CapEx above D&A) implies a harsh **12.2x terminal EV/EBITDA multiple**—below peer median (13.2x)—which is why we assign 15% weight to Perpetuity DCF and 35% weight to Exit Multiple DCF (50% total DCF weight).
- **Exit Multiple Cross-Check (`18.0x` FY30E EBITDA, strict end-of-year `(1 + WACC)^5` discounting):**
  - Undiscounted Terminal Value = `$5,711.4M × 18.0x = $102,805.7M`
  - PV of Terminal Value (`t = 5.0`) = **$69,774.7M** → **Implied EV = $81,340.7M** (implied perpetuity `g = 4.57%`)
  - Equity Bridge: `$81,340.7M EV - $7,711.5M Debt + $194.4M Cash = $73,823.6M ÷ 805.83M shares =` **$91.61/share** (`-4.8%` vs. $96.28).

### Centered 5×5 DCF Sensitivity Matrices (Live `SUMPRODUCT` Formulas)

**Table A: Perpetuity Growth Method — Implied Share Price ($) [Base Center = $66.14]**

| WACC \ Terminal g | 2.00% | 2.50% | **3.00% (Base)** | 3.50% | 4.00% |
|---|---:|---:|---:|---:|---:|
| **7.06%** (-100 bps) | $68.48 | $75.74 | $84.79 | $96.39 | $111.77 |
| **7.56%** (-50 bps) | $61.43 | $67.29 | $74.44 | $83.35 | $94.75 |
| **8.06% (Base)** | $55.56 | $60.37 | **$66.14** | $73.17 | $81.93 |
| **8.56%** (+50 bps) | $50.58 | $54.59 | $59.33 | $65.00 | $71.92 |
| **9.06%** (+100 bps) | $46.30 | $49.70 | $53.65 | $58.31 | $63.89 |

**Table B: Exit Multiple Method — Implied Share Price ($) [Base Center = $91.61]**

| WACC \ Exit EV/EBITDA | 15.0x | 16.5x | **18.0x (Base)** | 19.5x | 21.0x |
|---|---:|---:|---:|---:|---:|
| **7.06%** (-100 bps) | $80.96 | $88.52 | $96.08 | $103.64 | $111.20 |
| **7.56%** (-50 bps) | $79.04 | $86.43 | $93.81 | $101.20 | $108.58 |
| **8.06% (Base)** | $77.18 | $84.40 | **$91.61** | $98.83 | $106.04 |
| **8.56%** (+50 bps) | $75.37 | $82.42 | $89.47 | $96.52 | $103.57 |
| **9.06%** (+100 bps) | $73.60 | $80.49 | $87.38 | $94.27 | $101.16 |

---

## 4. COMPARABLE COMPANY ANALYSIS

We benchmark O'Reilly against **7 verified public peers** spanning direct North American automotive aftermarket rivals (`AZO`, `GPC`, `AAP`, `LKQ`) and premier high-ROIC hardlines/needs-based specialty retailers (`TSCO`, `HD`, `LOW`) as of November 27, 2026 (`Comparable Companies` tab):

| Company (Ticker) | Share Price | Market Cap ($M) | EV ($M) | Gross Margin | EBIT Margin | EV / NTM Rev | EV / NTM EBITDA | NTM P/E |
|---|---:|---:|---:|---:|---:|---:|---:|---:|
| AutoZone (`AZO`) | $3,399.21 | $54,708 | $67,533 | 51.7% | 17.7% | 3.1x | 14.7x | 17.7x |
| Genuine Parts (`GPC`) | $124.00 | $17,095 | $23,166 | 37.7% | 5.9% | 0.9x | 10.8x | 15.2x |
| Advance Auto Parts (`AAP`) | $45.90 | $2,772 | $5,286 | 45.1% | 4.4% | 0.6x | 8.4x | 13.3x |
| LKQ Corp. (`LKQ`) | $19.86 | $5,013 | $9,795 | 38.1% | 6.6% | 0.7x | 7.6x | 8.5x |
| Tractor Supply (`TSCO`) | $40.01 | $20,748 | $27,269 | 36.3% | 8.7% | 1.6x | 13.7x | 19.4x |
| Home Depot (`HD`) | $362.15 | $361,372 | $421,375 | 32.6% | 11.9% | 2.4x | 16.4x | 23.0x |
| Lowe's (`LOW`) | $236.46 | $132,665 | $170,953 | 32.4% | 10.9% | 1.8x | 13.2x | 18.6x |
| **Maximum** | — | — | — | **51.7%** | **17.7%** | **3.1x** | **16.4x** | **23.0x** |
| **75th Percentile** | — | — | — | **41.6%** | **11.4%** | **2.1x** | **14.2x** | **19.0x** |
| **Peer Median** | — | — | — | **37.7%** | **8.7%** | **1.6x** | **13.2x** | **17.7x** |
| **25th Percentile** | — | — | — | **34.4%** | **6.2%** | **0.8x** | **9.6x** | **14.3x** |
| **Minimum** | — | — | — | **32.4%** | **4.4%** | **0.6x** | **7.6x** | **8.5x** |
| **O'Reilly (`ORLY` — Model Live)** | **$96.28** | **$77,585** | **$85,102** | **51.8%** | **19.8%** | **4.2x** | **18.1x** | **26.6x** |

*Source: Yahoo Finance (`yfinance`) market data & consensus NTM estimates as of 2026-11-27; ORLY metrics linked live to internal model (FY2027E NTM Revenue $20,461.8M, NTM EBITDA $4,706.2M, NTM Diluted EPS $3.62; EV excludes ASC 842 operating leases).*

**Premium Justification & Implied Comps Ranges:** O'Reilly commands a clear operating premium over every peer—ranking #1 in EBIT margin (**19.8%** vs. **8.7%** peer median and **17.7%** at AutoZone), #1 in LTM revenue growth (**+9.0%** 9M26 YoY), and #1 in U.S. DIFM execution (>10% Pro comps). Accordingly, valuing O'Reilly at peer median multiples (13.2x EV/EBITDA = $67.60/sh) would unfairly penalize its structural superiority. We anchor our Base Comps multiples at **18.0x FY2027E EV/EBITDA** (+1.6x above Home Depot's 16.4x and +3.3x above AutoZone's 14.7x, yielding **$95.80/sh**; range 14.2x 75th pct = **$73.57** to 20.0x = **$107.48**) and **25.0x FY2027E P/E** (+2.0x above Home Depot's 23.0x, modest compression from current 26.6x, yielding **$90.56/sh**; range 19.0x 75th pct = **$68.86** to 27.5x = **$99.62**).

---

## 5. SCENARIO PROBABILITY-WEIGHTED CROSS-CHECK `[ASSUMPTION]`

| Scenario | Probability | FY25A–FY30E Rev CAGR | FY30E EBIT Margin | Implied 12M Target | Weighted Contribution | Return vs. $96.28 |
|---|---:|---:|---:|---:|---:|---:|
| **Bear Case** | 20% | 3.9% | 18.5% | $68.00 | $13.60 | -29.4% |
| **Base Case** | 60% | 6.2% | 20.7% | $89.00 | $53.40 | -7.6% |
| **Bull Case** | 20% | 7.5% | 21.8% | $114.00 | $22.80 | +18.4% |
| **Probability-Weighted Expected Value** | **100%** | **6.0%** | **20.5%** | **$89.80** | **$89.80** | **-6.7%** |

*Arithmetic check: `0.20 × $68.00 + 0.60 × $89.00 + 0.20 × $114.00 = $13.60 + $53.40 + $22.80 = $89.80`, corroborating our **$89.00** Blended Base Target Price and **HOLD** rating.*

---

## 6. KEY CATALYSTS & RISKS TO TARGET PRICE

### Upcoming Catalysts (Next 12 Months)
1. **Q4 2026 Earnings & Formal FY2027 Guidance (Early February 2027):** Confirmation of full-year FY2026 comps (5.5%–6.5% guide), EPS ($3.25–$3.35), and formalization of the accelerated **265–275 net new store** rollout and SG&A-per-store outlook for FY2027.
2. **Share Repurchase Authorization Top-Up (Q4 2026 / Q1 2027):** With only **$727 million** remaining under the current repurchase authorization as of October 28, 2026 (after $3.67B YTD buybacks), a new $2.0B–$3.0B Board authorization is an imminent capital-return catalyst.
3. **Dallas Metroplex #2 DC & Stafford, VA Mid-Atlantic Ramp (2027):** Proof of Northeast/Mid-Atlantic Pro market-share capture and accelerated store productivity from new DC capacity.
4. **AutoZone & Advance Auto Parts Competitive Prints (Q1–Q3 2027):** Monitoring whether AAP's store closures continue feeding high-margin Pro volume to O'Reilly or whether AAP stabilization narrows O'Reilly's comp spread.

### Key Upside & Downside Risks to Target Price
- **Downside Risks:** (1) Multiple de-rating from 26.6x P/E toward 20x–22x if comps normalize from 7% back to 3% (~$15–$20/sh impact); (2) Sticky store wage & casualty insurance inflation preventing SG&A leverage; (3) Abrupt tariff escalation without full retail pass-through; (4) Long-term BEV adoption pressuring terminal multiple sentiment; (5) Higher-for-longer interest rates (>5.5% 10Y UST) lifting WACC and debt refinancing costs.
- **Upside Risks (to our Hold rating):** (1) Sustained >10% Pro comp momentum well into FY2027E driving FY27E EPS above $3.85; (2) Faster-than-modeled Mexico & Canada store profitability; (3) Decline in 10-year Treasury yields toward ~4.0% compressing WACC by ~75–100 bps (+$10–$14/sh DCF upside).

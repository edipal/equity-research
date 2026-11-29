# DRAFT — FOR INTERNAL ANALYST REVIEW ONLY (NOT INVESTMENT ADVICE)

**VALUATION ANALYSIS: ServiceNow, Inc. (NYSE: NOW)**  
**Date:** November 28, 2026  
**Prepared for Review By:** [ANALYST NAME — REVIEW REQUIRED]  
**Rating:** **HOLD** | **Current Price (2026-11-27 Close):** **$92.80** | **12-Month Target Price:** **$106.00** (**+14.2% Implied Upside**)  
**Standardized Rating Scale:** `Buy >= +15.0%` | `Hold -10.0% to +15.0%` | `Sell <= -10.0%`  
**Model Reference:** `research/companies/NOW/models/NOW_Financial_Model_2026-11-28.xlsx` (Verified via `recalc_xlsx.py` — 1,401 live formulas, 0 errors, 0 uncached; `validate_dcf.py` — `PASS`)

---

## 1. Executive Valuation Summary

We initiate coverage of **ServiceNow, Inc. (NYSE: NOW)** with a **HOLD** rating and a **12-month Price Target of $106.00**, implying **+14.2%** upside from the November 27, 2026 closing price of **$92.80** (all prices and share counts split-adjusted following the December 17, 2025 5-for-1 stock split).

At $92.80—down 47.0% from its 52-week high of $175.00 and ~38% below its pre-Q3 earnings level (~$150)—ServiceNow trades at **5.0x FY2027E EV/Revenue** and **19.7x FY2027E Non-GAAP P/E**, its lowest valuation multiple in nearly a decade. On a relative basis against large-cap enterprise SaaS and cloud infrastructure peers, shares look modestly undervalued ($108–$110/share implied on 6.0x NTM Revenue and 23.0x NTM Non-GAAP P/E). However, when we value ServiceNow intrinsically on a **rigorous, SBC-expensed 5-year Discounted Cash Flow (DCF) model** under today's elevated **4.94% 10-Year US Treasury yield** (yielding a **9.70% gross-capitalization WACC**), Perpetuity Growth DCF (`g = 3.00%`) yields **$90.95/share (-2.0%)**, while our Exit Multiple cross-check (`20.0x FY2031E GAAP EBITDA`, end-of-year discounted) yields **$128.41/share (+38.4%)**.

Blending 50% Intrinsic DCF (35% Perpetuity Growth + 15% Exit Multiple) and 50% Relative Trading Comparables (25% EV/NTM Revenue + 25% NTM Non-GAAP P/E) produces an unrounded fair value of **$105.79/share** (rounded to **$106.00/share**, **+14.2%** upside), corroborated almost identically by our probability-weighted Bear/Base/Bull expected value of **$106.30/share (+14.6%)**. Because expected upside sits just beneath our +15.0% Buy hurdle amid unresolved near-term overhangs—specifically Q4 2026 cRPO growth deceleration to 18.5% CC, digestion of $12.5+ billion in 2025–2026 M&A (Armis, Moveworks, Veza), and persistent ~15% SBC dilution—we believe a disciplined **HOLD** rating is warranted pending clearer evidence of organic cRPO re-acceleration above 19%–20% and stable gross margins.

---

## 2. Weighted Average Cost of Capital (WACC) Analysis

Following institutional gross-capitalization methodology (`Total Capital = E + D + P`; operating lease liabilities excluded from debt because lease rent is fully expensed inside UFCF; non-controlling interest = $0), we compute a Base Case **WACC of 9.70%** (`WACC` tab):

| WACC Component | Value | Source / Methodology |
|---|---:|---|
| **Risk-Free Rate ($R_f$)** | **4.94%** | U.S. 10-Year Treasury Yield as of Nov 27, 2026 (FRED `DGS10` / Trading Economics) |
| **Equity Beta ($\beta$)** | **0.984** | 5-Year monthly observed equity beta for NOW (Yahoo Finance, Nov 27, 2026) |
| **Equity Risk Premium (ERP)** | **5.25%** | Institutional U.S. implied ERP mid-range (Damodaran / Kroll) `[ASSUMPTION]` |
| **Cost of Equity ($K_e = R_f + \beta \times \text{ERP}$)** | **10.11%** | CAPM formula (`4.94% + 0.984 × 5.25%`) |
| **Pre-Tax Cost of Debt ($K_d$)** | **5.65%** | Marginal 10Y IG yield (Q3 2026 10-Q Note 11: May 2026 2036 Senior Notes = 5.68% eff.) |
| **Marginal Tax Rate** | **21.00%** | U.S. federal statutory / ServiceNow long-term normalized tax rate `[ASSUMPTION]` |
| **After-Tax Cost of Debt** | **4.46%** | `5.65% × (1 - 21.0%)` |
| **Diluted Market Value of Equity ($E$)** | **$97,440M** | `$92.80 × 1,050.0M` TSM diluted shares (ties to Q4 2026 1.05B guidance) |
| **Total Gross Debt ($D$)** | **$7,524M** | Q3 2026 10-Q: `$2,086M` Commercial Paper + `$5,438M` Senior Notes (carrying) |
| **Preferred Stock ($P$)** | **$0M** | Q3 2026 10-Q Balance Sheet (no preferred issued/outstanding) |
| **Total Gross Capitalization ($E + D + P$)** | **$104,964M** | Equity Weight **92.83%** | Debt Weight **7.17%** | Preferred Weight **0.00%** |
| **Weighted Average Cost of Capital (WACC)** | **9.70%** | `(92.83% × 10.11%) + (7.17% × 4.46%)` |

*Key Insight:* The ~87 bps rise in 10-Year Treasury yields during 2026 (to 4.94%) is a primary mechanical driver of ServiceNow's compressed DCF value; each 50 bps reduction in WACC adds ~$7.40/share (+8%) to Perpetuity DCF value.

---

## 3. Discounted Cash Flow (DCF) Valuation

### Explicit 5-Year Unlevered Free Cash Flow Projections (`FY2027E–FY2031E`, Base Case `[ASSUMPTION]`)

Because FY2026E is ~91% complete as of November 28, 2026 (Q1–Q3 actuals reported; FY2026E anchored to management's $15.785B subscription revenue and 10% GAAP operating margin guidance), our 5-year explicit DCF discounts the **five full forward fiscal years `FY2027E–FY2031E`** (`t = 1..5`, mid-year convention `t - 0.5 = 0.5, 1.5, 2.5, 3.5, 4.5`). **Crucially, Stock-Based Compensation ($2.7B–$3.7B/year) is kept strictly as a real economic expense inside GAAP EBIT and is NEVER added back to Unlevered Free Cash Flow**, eliminating the artificial inflation common in sell-side SaaS DCF models.

| DCF Line Item ($M, except %) | FY2026E (Base) | FY2027E (Y1) | FY2028E (Y2) | FY2029E (Y3) | FY2030E (Y4) | FY2031E (Y5) | 5Y Total / CAGR |
|---|---:|---:|---:|---:|---:|---:|---:|
| **Total Revenue** | **$16,247** | **$19,078** | **$22,115** | **$25,303** | **$28,572** | **$31,836** | **14.4% CAGR** |
| *YoY Revenue Growth (%)* | *22.4%* | *17.4%* | *15.9%* | *14.4%* | *12.9%* | *11.4%* | — |
| **GAAP Operating Income (EBIT — SBC Expensed)** | **$1,646** | **$2,546** | **$3,699** | **$4,947** | **$6,246** | **$7,451** | **35.3% CAGR** |
| *GAAP EBIT Margin (%)* | *10.1%* | *13.3%* | *16.7%* | *19.6%* | *21.9%* | *23.4%* | *+1,327 bps* |
| Less: Cash Taxes on EBIT (21.0% FY27E–31E) | (379) | (535) | (777) | (1,039) | (1,312) | (1,565) | (5,227) |
| **NOPAT** | **$1,267** | **$2,011** | **$2,922** | **$3,908** | **$4,934** | **$5,886** | **$19,662** |
| Plus: Total D&A (PP&E + Acquired Intangibles) | 1,422 | 1,560 | 1,570 | 1,580 | 1,570 | 1,440 | 7,720 |
| Less: Capital Expenditures (3.5% of Rev) | (487) | (668) | (774) | (886) | (1,000) | (1,114) | (4,442) |
| Less: $\Delta$ Net Working Capital *(Neg. = Deferred Rev Inflow)* | 538 | 859 | 934 | 917 | 979 | 952 | 4,640 |
| **Unlevered Free Cash Flow (UFCF — SBC Expensed)** | **$2,740** | **$3,763** | **$4,652** | **$5,519** | **$6,483** | **$7,164** | **$27,581** |
| *Economic UFCF Margin (%)* | *16.9%* | *19.7%* | *21.0%* | *21.8%* | *22.7%* | *22.5%* | — |
| *Memo: GAAP EBITDA (SBC Expensed)* | *$3,068* | *$4,106* | *$5,269* | *$6,527* | *$7,816* | *$8,891* | *23.7% CAGR* |
| Mid-Year Discount Factor (`WACC = 9.70%`) | — | 0.9548 | 0.8704 | 0.7934 | 0.7233 | 0.6594 | — |
| **Present Value of Explicit UFCF** | — | **$3,593** | **$4,049** | **$4,379** | **$4,689** | **$4,723** | **$21,431** |

*Source: ServiceNow Financial Model (`DCF` tab, Base Case `Case = 2`), all forward projections `[ASSUMPTION]`.*

### Terminal Value & Enterprise-to-Equity Valuation Bridge

| Valuation Bridge Component ($M, except $/sh) | Perpetuity Growth (Primary) | Exit Multiple (Cross-Check) | Methodology & Balance Sheet Source |
|---|---:|---:|---|
| Sum of PV of Explicit UFCFs (FY2027E–FY2031E) | $21,431 | $21,431 | Mid-year discounting (`t - 0.5 = 0.5` to `4.5`) |
| Terminal Parameter | `g = 3.00%` | `20.0x FY31E EBITDA` | `g <= 3.5%` & `< WACC`; `20.0x` GAAP EBITDA |
| Undiscounted Terminal Value | $110,084 | $177,822 | Perp: `$7,164×1.03/(9.70%-3.00%)` \| Mult: `$8,891×20x` |
| Discount Period (Years) | `4.5` (Mid-Year) | `5.0` (End-of-Year) | Consistent mid-year Perp; strict EOY Exit Mult |
| **PV of Terminal Value** | **$72,584** | **$111,916** | — |
| **Implied Enterprise Value (EV)** | **$94,015** | **$133,347** | `PV(UFCFs) + PV(TV)` |
| *Diagnostic: PV of Terminal Value % of EV* | *77.2%* | *83.9%* | *Disclosed below (growth-weighted profile)* |
| *Implied Exit EV / FY2031E GAAP EBITDA* | *12.4x* | *20.0x* | *Perpetuity TV implies conservative 12.4x exit* |
| Less: Total Gross Debt (Q3 2026A, ex-Op. Leases) | (7,524) | (7,524) | Q3 2026 10-Q: `$2,086M` CP + `$5,438M` Notes |
| Less: Preferred Stock & NCI | 0 | 0 | Q3 2026 10-Q: `$0` |
| Plus: Cash & Marketable Securities (Cash + ST + LT) | 6,961 | 6,961 | Q3 2026 10-Q: `$2,393 + $2,214 + $2,354` |
| Plus: Non-Operating Strategic Equity Investments | 2,050 | 2,050 | Q3 2026 10-Q: Strategic Equity Portfolio |
| **Implied Equity Value** | **$95,502** | **$134,834** | `EV + $1,487M Net Non-Op Cash & Investments` |
| Fully Diluted Shares (TSM, Millions) | 1,050.0 | 1,050.0 | Q3 2026 10-Q / Q4 2026 Guidance (`1.05B`) |
| **Implied Value Per Share ($)** | **$90.95** | **$128.41** | **Perp: -2.0% vs. $92.80 \| Exit Mult: +38.4%** |

**Terminal Value Concentration Diagnostic Disclosure:** Under our primary Perpetuity Growth DCF, PV of Terminal Value accounts for **77.2% of Enterprise Value**, exceeding the `50%–70%` mature-company diagnostic benchmark (`validate_dcf.py` warning). We intentionally retain our fundamental operating assumptions and do not tune WACC or `g` to suppress this diagnostic: for a compounding enterprise software platform still growing revenue >11% in Year 5 (`FY2031E`) while digesting near-term acquisition amortization and AI cloud investments in Years 1–3, a 75%–80% terminal value weight is economically expected. Notably, our Perpetuity TV implies a conservative **12.4x FY2031E GAAP EBITDA** exit multiple—well below our 20.0x Exit Multiple cross-check ($128.41/share) and Microsoft's current 18.1x LTM EBITDA—explaining why Perpetuity DCF serves as a disciplined valuation floor.

### Two-Way DCF Sensitivity Matrix (WACC vs. Terminal Growth Rate `g`, Implied $/Share)

| WACC \ Terminal `g` | `2.00%` | `2.50%` | **`3.00%` (Base)** | `3.50%` | `4.00%` |
|---|---:|---:|---:|---:|---:|
| **8.70%** (`-100 bps`) | $93.66 | $99.79 | $107.00 | $115.59 | $126.00 |
| **9.20%** (`-50 bps`) | $87.10 | $92.29 | $98.33 | $105.42 | $113.87 |
| **9.70% (Base WACC)** | $81.39 | $85.84 | **[$90.95]** | $96.89 | $103.87 |
| **10.20%** (`+50 bps`) | $76.39 | $80.23 | $84.61 | $89.64 | $95.48 |
| **10.70%** (`+100 bps`) | $71.96 | $75.31 | $79.09 | $83.40 | $88.35 |

*DCF Perpetuity Sensitivity Range (`±50 bps` WACC and `±50 bps` g): **$80.23 – $90.95 – $105.42/share**. Exit Multiple Sensitivity Range (`±50 bps` WACC and `±2.0x` EBITDA multiple): **$115.36 – $128.41 – $142.03/share**.*

---

## 4. Comparable Company Analysis

We benchmark ServiceNow against **8 U.S.-listed enterprise SaaS, workflow, AI platform, and cloud observability peers** using live closing prices and calendarized CY2027E (NTM) consensus estimates as of November 27, 2026 (`Comparable Companies` tab):

| Company (Ticker) | Price ($) | MCap ($B) | EV ($B) | LTM Rev ($B) | NTM Rev ($B) | LTM Rev Gr | Gross Margin | EBITDA Margin | EV / LTM Rev | EV / NTM Rev | NTM Non-GAAP P/E |
|---|---:|---:|---:|---:|---:|---:|---:|---:|---:|---:|---:|
| Salesforce (`CRM`) | $198.21 | $163.1 | $194.1 | $43.94 | $50.74 | 10.8% | 77.3% | 29.4% | 4.4x | 3.8x | 12.4x |
| Workday (`WDAY`) | $181.93 | $43.3 | $43.9 | $10.43 | $11.74 | 11.2% | 75.9% | 16.4% | 4.2x | 3.7x | 13.7x |
| Atlassian (`TEAM`) | $145.95 | $36.8 | $36.9 | $6.91 | $8.05 | 23.7% | 85.8% | 9.9% | 5.3x | 4.6x | 21.8x |
| Adobe (`ADBE`) | $234.79 | $91.4 | $92.5 | $25.97 | $29.04 | 12.9% | 89.3% | 38.2% | 3.6x | 3.2x | 8.6x |
| Oracle (`ORCL`) | $107.13 | $334.0 | $461.4 | $71.78 | $114.45 | 29.6% | 64.0% | 48.0% | 6.4x | 4.0x | 9.7x |
| Microsoft (`MSFT`) | $492.85 | $3,660.0 | $3,729.4 | $346.44 | $436.98 | 18.8% | 67.7% | 59.4% | 10.8x | 8.5x | 20.3x |
| Datadog (`DDOG`) | $165.75 | $59.8 | $55.9 | $4.28 | $5.53 | 35.2% | 79.6% | 4.0% | 13.1x | 10.1x | 52.1x |
| Snowflake (`SNOW`) | $276.29 | $97.5 | $97.8 | $5.43 | $8.19 | 35.1% | 67.0% | -19.1% | 18.0x | 11.9x | 89.4x |
| **Maximum** | **$492.85** | **$3,660.0** | **$3,729.4** | **$346.44** | **$436.98** | **35.2%** | **89.3%** | **59.4%** | **18.0x** | **11.9x** | **89.4x** |
| **75th Percentile** | **$245.17** | **$205.8** | **$260.9** | **$50.90** | **$66.67** | **31.0%** | **81.2%** | **40.7%** | **11.3x** | **8.9x** | **29.4x** |
| **Peer Median** | **$190.07** | **$94.5** | **$95.2** | **$18.20** | **$20.39** | **21.3%** | **76.6%** | **22.9%** | **5.9x** | **4.3x** | **17.0x** |
| **25th Percentile** | **$160.80** | **$55.7** | **$52.9** | **$6.54** | **$8.16** | **12.5%** | **67.5%** | **8.4%** | **4.4x** | **3.8x** | **11.7x** |
| **Minimum** | **$107.13** | **$36.8** | **$36.9** | **$4.28** | **$5.53** | **10.8%** | **64.0%** | **-19.1%** | **3.6x** | **3.2x** | **8.6x** |
| **ServiceNow (`NOW`)** | **$92.80** | **$97.4** | **$96.0** | **$15.43** | **$19.08** | **22.4%** | **73.1%** | **17.9%** | **6.2x** | **5.0x** | **19.7x** |

*Source: Yahoo Finance market data & consensus estimates as of November 27, 2026; ServiceNow metrics linked live from Model Base Case.*

**Relative Multiple Justification:** Traditional seat-based SaaS peers (`CRM`, `WDAY`, `ADBE`) have compressed to 3.2x–3.8x NTM Revenue and 8.6x–13.7x NTM P/E due to ~11%–13% growth and AI disruption fears, whereas high-growth AI/consumption platforms (`MSFT`, `DDOG`, `SNOW`) command 8.5x–11.9x NTM Revenue and 20.3x–89.4x NTM P/E. ServiceNow sits squarely between these cohorts: its 17.4% FY2027E revenue growth, 98% gross renewal rate, $29.7B RPO backlog, and 35%–36% Non-GAAP FCF margin ("Rule of 53+") justify a modest premium to the 4.3x peer median—specifically **6.0x FY2027E EV/Revenue** (range `5.0x–7.0x`, implying **$92.26 – $110.43 – $128.60/share**) and **23.0x FY2027E Non-GAAP P/E** on `$4.71` EPS (range `19.0x–27.0x`, implying **$89.49 – $108.33 – $127.17/share**).

---

## 5. Valuation Reconciliation, Target Price & Scenario Cross-Check

### Blended 12-Month Target Price Derivation (`Valuation Summary` Tab)

| Valuation Methodology | Low ($/sh) | Base ($/sh) | High ($/sh) | Weight | Weighted Base | Implied Return vs. $92.80 |
|---|---:|---:|---:|---:|---:|---:|
| **DCF — Perpetuity Growth (SBC Expensed, `WACC 9.70% / g 3.0%`)** | $80.23 | **$90.95** | $105.42 | **35%** | $31.83 | -2.0% |
| **DCF — Exit EV/EBITDA Multiple (`20.0x FY31E`, EOY)** | $115.36 | **$128.41** | $142.03 | **15%** | $19.26 | +38.4% |
| **Trading Comps — EV / NTM Revenue (`5.0x–7.0x FY27E`)** | $92.26 | **$110.43** | $128.60 | **25%** | $27.61 | +19.0% |
| **Trading Comps — NTM Non-GAAP P/E (`19x–27x FY27E`)** | $89.49 | **$108.33** | $127.17 | **25%** | $27.08 | +16.7% |
| *52-Week Trading Range (Market Reference Only)* | *$81.24* | *$92.80* | *$175.00* | *0%* | *$0.00* | — |
| *Precedent Enterprise SaaS M&A Cross-Check (`7x–9x NTM Rev`)*\* | *$128.60* | *$146.77* | *$164.94* | *0%* | *$0.00* | *+58.2%* |
| **Blended 12-Month Target Price (Unrounded / Rounded)** | **$90.82** | **$105.79 → $106.00** | **$122.14** | **100%** | **$105.79** | **+14.2% (HOLD)** |

*\*Precedent M&A is assigned **0% weight** in our standalone price target because a control takeover of a ~$96B market-cap platform is highly unlikely; shown strictly as an illustrative strategic-value cross-check.*

### Probability-Weighted Scenario Cross-Check (`Scenarios!Case` Live Runs)

| Scenario | Prob. | FY26E–31E Rev CAGR | FY31E GAAP EBIT % | DCF Perp ($/sh) | DCF Mult ($/sh) | Blended Value ($/sh) | Weighted Contrib. | Upside / (Downside) |
|---|---:|---:|---:|---:|---:|---:|---:|---:|
| **Bear Case (`Case = 1`)** | 25% | 10.4% | 17.1% | $56.70 | $73.37 | **$82.00** | $20.50 | -11.6% |
| **Base Case (`Case = 2`)** | 50% | 14.4% | 23.4% | $90.95 | $128.41 | **$105.79** | $52.90 | +14.0% |
| **Bull Case (`Case = 3`)** | 25% | 17.7% | 27.4% | $128.86 | $192.46 | **$131.63** | $32.91 | +41.8% |
| **Expected Value (100%)** | **100%** | — | — | — | — | — | **$106.30** | **+14.6%** |

The probability-weighted expected value of **$106.30** aligns within $0.30 of our **$106.00** Blended 12-Month Target Price, confirming an asymmetric medium-term risk/reward (+41.8% Bull vs. -11.6% Bear) that nonetheless falls fractionally short of a high-conviction Buy until near-term cRPO and integration visibility improves.

---

## 6. Key Catalysts & Risks to Price Target

### Upcoming Catalysts (Next 6–12 Months)
1. **Wells Fargo TMT Summit (Dec 8, 2026) & Barclays Global Tech Conference (Dec 9, 2026):** CFO Gina Mastantuono fireside appearances; potential commentary on Q4 bookings pacing, AI ACV tracking toward $1.7B, and commercial paper paydown priorities.
2. **Q4 2026 Earnings & Initial FY2027 Guidance (Late January 2027):** The single largest catalyst. Beating the 18.5% CC cRPO guide (delivering >=19.5%–20.0%) and issuing FY2027 subscription revenue growth guidance of >=18% with stable 80%–81% Non-GAAP subscription gross margin could trigger a rapid re-rating toward $115–$125+.
3. **Armis & Veza Native Platform Integration Milestones (H1 2027 / Knowledge 2027 in May 2027):** First full-year cross-sell metrics for Autonomous Security and AI Passport across ServiceNow's 8,700 enterprise accounts.
4. **Commercial Paper Paydown & Potential Treasury Yield Retracement (FY2027):** Retiring $1.1B+ of commercial paper from ~$6.5B+ operating cash flow restores net-cash optics; any 50 bps decline in 10Y Treasury yields lifts Perpetuity DCF fair value by ~$7.40/share.

### Quantified Risks to Price Target
- **Downside Risk (to Bear Case $82.00 / -11.6%):** Q4 2026 cRPO misses 18.5% or FY2027 organic growth guides below 15%; Non-GAAP subscription gross margin breaks below 78% on third-party AI inference costs; or federal/DOGE contract non-renewals hit the 12%-of-revenue federal channel partner.
- **Upside Risk (to Bull Case $131.63 / +41.8%):** AI Assist Packs consumption drives NRR re-acceleration, AI ACV doubles again in FY2027 toward $3B+, and Autonomous Security (Armis + Veza) unlocks a second high-growth multi-billion-dollar platform pillar.

---

*DISCLAIMER: DRAFT — FOR INTERNAL ANALYST REVIEW ONLY (NOT INVESTMENT ADVICE). All forward projections, WACC inputs, and target multiples are explicitly tagged `[ASSUMPTION]` and require licensed analyst review prior to external use.*

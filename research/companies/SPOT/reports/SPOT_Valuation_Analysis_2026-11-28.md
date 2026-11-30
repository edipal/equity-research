DRAFT — FOR INTERNAL ANALYST REVIEW ONLY (NOT INVESTMENT ADVICE)

# VALUATION ANALYSIS: Spotify Technology S.A. (NYSE: SPOT)

**Date:** November 28, 2026  
**Prepared for Review By:** [ANALYST NAME — REVIEW REQUIRED]  
**Rating:** **HOLD** *(Standardized Scale: Buy ≥ +15.0% | Hold −10.0% to +15.0% | Sell ≤ −10.0%)*  
**Current Price:** **$620.38 USD** / **€565.41 EUR** *(NYSE close Nov 27, 2026; live EUR/USD = 1.0972)*  
**12-Month Price Target:** **$568.00 USD** / **€517.68 EUR** *(Implied 12M Return: **−8.4%**)*  
**Scenario Range (Blended):** **Bear $353** (−43.0%) | **Base $568** (−8.4%) | **Bull $760** (+22.4%)  
**Model Reference:** `research/companies/SPOT/models/SPOT_Financial_Model_2026-11-28.xlsx` *(9 tabs, 1,325 live formulas, 0 errors, `validate_dcf.py`: PASS)*

---

## 1. Executive Valuation Summary

We initiate coverage on **Spotify Technology S.A. (`NYSE: SPOT`)** with a **HOLD** rating and a **12-month blended price target of $568.00 USD (€517.68 EUR)**, implying **−8.4% downside** from the November 27, 2026 closing price of $620.38 USD (€565.41 EUR).

Spotify is executing exceptionally well on its structural profitability transformation—scaling to **788 million MAUs** and **306 million Premium Subscribers** in Q3 2026, expanding gross margin to **33.1% LTM** (Q4 2026E guidance: **33.8%**), generating **€3.19 billion** in LTM Free Cash Flow, retiring all **€1.304 billion** of Exchangeable Notes in cash in March 2026, and amassing **€9.89 billion** in cash and short-term investments plus **€1.07 billion** in long-term strategic equity investments (primarily its ~9% Tencent Music Entertainment stake). Our Base Case models Spotify executing solidly on CFO Christian Luiga's May 2026 Investor Day 2030 framework—compounding revenue at **11.8% (FY2026E–FY2031E)** to **€34.02 billion**, expanding consolidated gross margin to **37.5%**, lifting IFRS operating margin to **22.5%** (21.4% by FY2030E, keeping Stock-Based Compensation and Social Charges strictly expensed), and doubling annual Unlevered Free Cash Flow to **€6.41 billion** by FY2031E.

However, following a sharp **+27.3% post-Q3 share rally** (from $487.38 at Q3 close on September 30, 2026 to $620.38 on November 27, 2026), the market already prices in near-flawless multi-year execution. At **$620.38**, `SPOT` commands a diluted market capitalization of **€118.18 billion ($129.67 billion)** and an Enterprise Value of **€107.23 billion ($117.65 billion)**—equating to **5.70x LTM EV/Revenue** (vs. peer median 2.81x), **37.5x LTM EV/EBITDA** (**27.7x FY2027E EV/EBITDA** vs. peer median 14.4x / 75th percentile 17.8x), and **38.7x FY2027E P/E** (vs. peer median 16.0x). Our blended valuation—weighting **50% DCF Perpetuity Growth ($510.84)**, **25% DCF Exit Multiple ($706.22)**, and **25% FY2027E EV/EBITDA Trading Comps ($545.75)**—yields **$568.41 (rounded: $568.00 USD / €517.68 EUR)**, closely corroborated by our probability-weighted Bear/Base/Bull expected value of **$563.63**. We view Spotify as a premier wide-moat compounder (4.8–5.0/5.0 moat) whose near-term risk/reward is fully valued; pullbacks toward **$480–$510** (aligned with our Perpetuity DCF intrinsic anchor of $511) would represent an attractive asymmetric entry point.

---

## 2. WACC Derivation (Currency-Consistent EUR Basis)

Because Spotify reports audited IFRS financial statements and generates free cash flows measured in **Euros (€)**, our DCF cash flows and discount rate are constructed strictly in **EUR** to preserve Fisher / Covered Interest Parity consistency (discounting EUR cash flows at the 4.94% U.S. 10-Year Treasury yield would artificially distort intrinsic value by ~167 bps).

| WACC Component | Value | Source / Methodology |
|---|---:|---|
| **Risk-Free Rate ($R_f$, EUR Benchmark)** | **3.27%** | 10-Year German Bund yield as of Nov 27, 2026 (Bundesbank / Investing.com) |
| **Equity Beta ($\beta$)** | **1.25** | Forward-adjusted blend: Yahoo Finance 5Y raw 1.464 (Blume 1.31), 3Y post-profitability weekly 0.86, streaming/media peer median 1.24 `[ASSUMPTION]` |
| **Equity Risk Premium (ERP)** | **5.00%** | Damodaran mature developed-market ERP reflecting U.S./European revenue weighting `[ASSUMPTION]` |
| **Cost of Equity ($K_e = R_f + \beta \times \text{ERP}$)** | **9.52%** | `3.27% + 1.25 × 5.00% = 9.52%` |
| **Pre-Tax Cost of Debt ($K_d$)** | **4.50%** | Indicative EUR investment-grade rate (Bund 3.27% + 123 bps spread) `[ASSUMPTION]` |
| **Marginal Statutory Tax Rate ($t$)** | **23.87%** | Luxembourg City combined CIT (17.12%) + MBT (6.75%) per FY2025 Form 20-F Item 10.E |
| **After-Tax Cost of Debt ($K_d(1-t)$)** | **3.43%** | `4.50% × (1 − 23.87%) = 3.43%` |
| **Diluted Market Cap ($E$)** | **€118,184M** | `209.022M` diluted shares × `€565.41` (`$620.38 / 1.0972`) |
| **Total Gross Financial Debt ($D$)** | **€0M** | US$1.5B Exchangeable Notes retired in cash March 15, 2026 (Q3 2026 6-K Note 15); IFRS 16 office leases (€452M) excluded per ASC 842/IFRS 16 no-double-count convention |
| **Preferred Stock ($P$)** | **€0M** | Zero preferred stock outstanding (Q3 2026 6-K) |
| **Gross Capitalization Weights ($E / D / P$)** | **100.0% / 0.0% / 0.0%** | Strictly gross capitalization (`E + D + P`); sum check = `100.00%` |
| **Weighted Average Cost of Capital (WACC)** | **9.52%** | Linked live via `DCF_WACC` (`WACC!C30`) |

---

## 3. Discounted Cash Flow (DCF) Analysis

### Explicit 5-Year Unlevered Free Cash Flow Projections (`FY2027E–FY2031E`)

Because our valuation date is **November 28, 2026** (over 90% through FY2026), FY2026E (€19,479M revenue, €2,854M EBIT, €3,184M FCF, anchored to 9M 2026 actuals plus Q4 2026 management guidance) serves as our base run-rate year, and **FY2027E–FY2031E** form our 5 explicit forward DCF projection years—avoiding double-counting cash already realized on the September 30, 2026 Balance Sheet. Stock-Based Compensation (~1.55% of revenue) and Social Charges remain fully expensed inside IFRS EBIT and UFCF.

| Explicit UFCF Build (Base Case, € Millions) | FY2027E | FY2028E | FY2029E | FY2030E | FY2031E | 5-Year Total |
|---|---:|---:|---:|---:|---:|---:|
| **Total Revenue** | 22,186 | 25,121 | 28,086 | 31,071 | 34,019 | 140,483 |
| **IFRS Operating Income (EBIT — SBC Expensed)** | 3,742 | 4,661 | 5,659 | 6,657 | 7,661 | 28,379 |
| *Operating Margin (%)* | *16.9%* | *18.6%* | *20.1%* | *21.4%* | *22.5%* | *20.2%* |
| Less: Cash Taxes on EBIT (24.0% Rate) `[ASSUMPTION]` | (898) | (1,119) | (1,358) | (1,598) | (1,839) | (6,811) |
| **Net Operating Profit After Tax (NOPAT)** | **2,844** | **3,542** | **4,301** | **5,059** | **5,822** | **21,568** |
| Plus: Depreciation & Amortization | 133 | 146 | 157 | 168 | 177 | 781 |
| Less: Capital Expenditures (0.35% of Revenue) `[ASSUMPTION]` | (78) | (88) | (98) | (109) | (119) | (492) |
| Plus: Working Capital Cash Inflow (−ΔNWC) | 498 | 535 | 531 | 540 | 528 | 2,632 |
| **Unlevered Free Cash Flow (UFCF)** | **3,397** | **4,135** | **4,891** | **5,658** | **6,409** | **24,490** |
| *Memo: IFRS EBITDA (SBC Expensed)* | *3,876* | *4,807* | *5,816* | *6,824* | *7,838* | *29,160* |
| Mid-Year Discount Period ($t - 0.5$) | 0.5 | 1.5 | 2.5 | 3.5 | 4.5 | — |
| Discount Factor at WACC = 9.52% | 0.9555 | 0.8725 | 0.7966 | 0.7274 | 0.6642 | — |
| **Present Value of Explicit UFCF (€M)** | **3,246** | **3,608** | **3,896** | **4,116** | **4,256** | **19,123** |

*Source: `SPOT_Financial_Model_2026-11-28.xlsx` (`DCF` tab, linked live to `Income Statement`, `Cash Flow Statement`, `Balance Sheet`, `Scenarios`). Note: Negative working capital (upfront deferred subscription revenue + accrued rights-holder fees exceeding receivables) generates a structural operating cash inflow as Spotify scales.*

### Enterprise-to-Equity Valuation Bridge & Diluted Shares (TSM)

- **Fully Diluted Share Count (`209.022M` shares):** Basic ordinary shares outstanding as of September 30, 2026 of **205.525M** (`210,741,268` issued minus `5,215,814` treasury shares; Q3 2026 Form 6-K Note 13) + **1.257M** unvested RSUs (`$0` strike, 100% dilutive; Note 14) + **2.239M** in-the-money stock options via Treasury Stock Method (`3.973M` options at `$270.69` weighted-average strike vs. `$620.38` share price; Note 14) + `0.000M` Exchangeable Notes (settled in cash March 15, 2026).
- **Net Non-Operating Assets (`+€10,954M` / `+€52.41` per share / `+$57.50` USD per share):** Cash & Cash Equivalents (**€6,032M**) + Short-Term Investments (**€3,856M**) + Long-Term Strategic Equity Investments (**€1,066M**, comprising ~9% TME stake carried at €990M plus DistroKid/other at €76M per Q3 2026 Form 6-K Note 19) − Total Gross Financial Debt (**€0M**) − Preferred (**€0M**) − NCI (**€0M**).

| DCF Valuation Bridge (€M except per-share) | Perpetuity Growth (Primary, $g = 3.00\%$) | Exit Multiple Cross-Check (21.0x FY31E EBITDA) |
|---|---:|---:|
| PV of Explicit 5-Year UFCFs (`FY2027E–FY2031E`, mid-year) | €19,123 | €19,123 |
| Undiscounted Terminal Value | €101,239 | €164,596 |
| Terminal Discounting Convention | Mid-Year (`t = 4.5`) | End-of-Year (`t = 5.0`) |
| Terminal Discount Factor (WACC = 9.52%) | 0.6642 | 0.6346 |
| **PV of Terminal Value** | **€67,240** | **€104,460** |
| **Implied Enterprise Value (€M)** | **€86,363** | **€123,583** |
| *Terminal Value % of Enterprise Value (Diagnostic)* | *77.9%* | *84.5%* |
| Plus: Cash & Short-Term Investments | €9,888 | €9,888 |
| Plus: Long-Term Equity Investments (TME & DistroKid) | €1,066 | €1,066 |
| Less: Total Gross Financial Debt / Preferred / NCI | (€0) | (€0) |
| **Implied Equity Value (€M)** | **€97,317** | **€134,537** |
| Fully Diluted Shares Outstanding (M, TSM) | 209.022 | 209.022 |
| **Implied Share Price — Native EUR (€)** | **€465.58** | **€643.65** |
| **Implied Share Price — NYSE USD (@ 1.0972 FX)** | **$510.84** | **$706.22** |
| **Implied Upside / (Downside) vs. $620.38** | **−17.7%** | **+13.8%** |
| *Cross-Check: Implied Exit Multiple / Implied Perpetuity $g$* | *12.9x FY31E EBITDA* | *5.42% Implied $g$* |

*Diagnostic Disclosure on Terminal Value Concentration:* In our primary Perpetuity Growth DCF, Terminal Value represents **77.9% of Enterprise Value**, above the 50%–70% mature-company diagnostic benchmark (`validate_dcf.py` advisory). Consistent with institutional discipline, we do **not** artificially raise WACC or cut $g$ to force TV/EV below 70%. The elevated TV weight reflects Spotify's genuine economic profile: UFCF nearly doubles across the explicit 5-year expansion window (€3.40B in FY27E to €6.41B in FY31E) as gross margins expand from 33.3% to 37.5% and operating leverage peaks in Years 4–5. Notably, our primary perpetuity TV implies a conservative **12.9x FY2031E exit EV/EBITDA** (below current peer median of 14.4x), whereas our 21.0x Exit Multiple cross-check implies an aggressive 5.42% perpetuity growth rate—highlighting why blending both DCF methods alongside Trading Comps produces a balanced institutional anchor.

### 5×5 Live-Formula Sensitivity Analysis (Implied NYSE Share Price, USD)

**Table 3A: Perpetuity Growth DCF — WACC vs. Terminal Growth Rate ($g$)** *(Base center cell = **$510.84**)*

| WACC \ Terminal $g$ | 2.00% | 2.50% | **3.00% (Base)** | 3.50% | 4.00% |
|---|---:|---:|---:|---:|---:|
| **8.52%** (−100 bps) | $524.61 | $556.80 | $594.82 | $640.41 | $696.09 |
| **9.02%** (−50 bps) | $490.49 | $517.66 | $549.33 | $586.74 | $631.61 |
| **9.52% (Base)** | $460.94 | $484.11 | **[$510.84]** | $542.02 | $578.83 |
| **10.02%** (+50 bps) | $435.08 | $455.05 | $477.86 | $504.17 | $534.85 |
| **10.52%** (+100 bps) | $412.28 | $429.63 | $449.28 | $471.73 | $497.62 |

**Table 3B: Exit Multiple DCF — WACC vs. FY2031E Exit EV/EBITDA Multiple** *(Base center cell = **$706.22**)*

| WACC \ Exit EV/EBITDA | 17.0x | 19.0x | **21.0x (Base)** | 23.0x | 25.0x |
|---|---:|---:|---:|---:|---:|
| **8.52%** (−100 bps) | $613.28 | $674.08 | $734.88 | $795.68 | $856.48 |
| **9.02%** (−50 bps) | $601.18 | $660.75 | $720.33 | $779.90 | $839.47 |
| **9.52% (Base)** | $589.45 | $647.84 | **[$706.22]** | $764.61 | $822.99 |
| **10.02%** (+50 bps) | $578.08 | $635.31 | $692.54 | $749.77 | $807.00 |
| **10.52%** (+100 bps) | $567.05 | $623.16 | $679.27 | $735.38 | $791.49 |

*Source: Live `SUMPRODUCT` sensitivity tables in `SPOT_Financial_Model_2026-11-28.xlsx` (`DCF` tab rows 69–82).*

---

## 4. Comparable Companies Analysis

We benchmark Spotify against **8 publicly traded global streaming, music-rights, live-entertainment, and consumer-subscription peers** standardized to USD as of November 27, 2026 (Yahoo Finance): **Netflix (`NFLX`)**, **Tencent Music Entertainment (`TME`)**, **SiriusXM (`SIRI`)**, **Warner Music Group (`WMG`)**, **Universal Music Group (`UMG.AS`)**, **Live Nation (`LYV`)**, **Walt Disney (`DIS`)**, and **Duolingo (`DUOL`)**.

| Company (Ticker) | Market Cap ($M) | EV ($M) | LTM Rev ($M) | LTM EBITDA ($M) | Rev Growth | Gross Margin | EBIT Margin | EV / LTM Rev | EV / LTM EBITDA | Forward P/E |
|---|---:|---:|---:|---:|---:|---:|---:|---:|---:|---:|
| Netflix (`NFLX`) | 250,198 | 259,505 | 49,735 | 15,957 | 11.8% | 50.7% | 31.3% | 5.22x | 16.3x | 16.2x |
| Tencent Music (`TME`) | 16,461 | 14,459 | 5,178 | 1,371 | 5.6% | 44.1% | 22.5% | 2.79x | 10.5x | 10.1x |
| SiriusXM (`SIRI`) | 11,107 | 20,404 | 8,597 | 2,540 | (0.3%) | 47.5% | 22.3% | 2.37x | 8.0x | 10.3x |
| Warner Music (`WMG`) | 17,043 | 21,363 | 7,437 | 1,705 | 7.1% | 46.3% | 17.4% | 2.87x | 12.5x | 16.4x |
| Universal Music (`UMG.AS`) | 34,409 | 39,900 | 14,066 | 2,420 | 5.3% | 41.7% | 16.1% | 2.84x | 16.5x | 15.9x |
| Live Nation (`LYV`) | 42,989 | 46,637 | 27,878 | 2,140 | 18.9% | 25.4% | 5.1% | 1.67x | 21.8x | 96.4x |
| Walt Disney (`DIS`) | 217,330 | 258,539 | 102,344 | 22,558 | 15.5% | 38.0% | 16.6% | 2.53x | 11.5x | 14.9x |
| Duolingo (`DUOL`) | 7,329 | 6,039 | 1,182 | 167 | 13.7% | 72.8% | 12.7% | 5.11x | 36.3x | 20.1x |
| **Maximum** | **250,198** | **259,505** | **102,344** | **22,558** | **18.9%** | **72.8%** | **31.3%** | **5.22x** | **36.3x** | **96.4x** |
| **75th Percentile** | **86,574** | **99,612** | **33,342** | **5,894** | **14.2%** | **48.3%** | **22.3%** | **3.43x** | **17.8x** | **17.4x** |
| **Median** | **25,726** | **30,632** | **11,332** | **2,280** | **9.5%** | **45.2%** | **17.0%** | **2.81x** | **14.4x** | **16.0x** |
| **25th Percentile** | **15,122** | **18,918** | **6,872** | **1,621** | **5.5%** | **40.8%** | **15.2%** | **2.49x** | **11.2x** | **13.7x** |
| **Minimum** | **7,329** | **6,039** | **1,182** | **167** | **(0.3%)** | **25.4%** | **5.1%** | **1.67x** | **8.0x** | **10.1x** |
| **Spotify (`SPOT`, LTM Q3'26A)** | **129,673** | **117,654** | **20,639** | **3,134** | **16.3%** | **33.1%** | **14.6%** | **5.70x** | **37.5x** | **38.7x** |
| **Spotify (`SPOT`, FY2027E Base)** | **129,673** | **117,654** | **24,343** | **4,252** | **13.9%** | **34.4%** | **16.9%** | **4.83x** | **27.7x** | **38.7x** |

*Source: Yahoo Finance market close Nov 27, 2026 (`Comparable Companies` tab), standardized to USD via EUR/USD = 1.0972 and CNY/USD = 0.1505. SPOT LTM/FY27E converted at 1.0972.*

**Multiple Selection & Premium Justification:** Spotify merits a substantial valuation premium over the 14.4x peer median and 17.8x 75th percentile EV/EBITDA multiple due to its superior top-line visibility (+12%–14% vs. 9.5% peer median), rapid operating-margin expansion (+780 bps over FY2026E–FY2031E), negative working capital cash generation (>100% FCF conversion vs. capital-intensive SVOD content amortization at NFLX/DIS), and debt-free balance sheet. Applying a **24.0x Base multiple** (range **18.0x–28.0x** `[ASSUMPTION]`, sitting above Live Nation 21.8x and below hyper-growth Duolingo 36.3x) to FY2027E EBITDA (€3,876M) yields an implied equity value of **€497.40 EUR / $545.75 USD** (Low $423.69 / High $627.12). Cross-checking at **4.5x FY2027E EV/Revenue** (midpoint between 75th percentile 3.43x and NFLX/DUOL ~5.1x–5.2x) implies **$581.58 USD** (0% weight).

*(Precedent M&A Transactions are assigned 0% weight because co-founders Daniel Ek and Martin Lorentzon control 69.3% of voting power via beneficiary certificates and Spotify's ~$130B enterprise scale renders a takeover catalyst remote.)*

---

## 5. Valuation Reconciliation, 12M Price Target & Scenario Analysis

| Valuation Methodology | Low ($) | Base ($) | High ($) | Weight | Weighted Base ($) | Base (€) |
|---|---:|---:|---:|---:|---:|---:|
| **DCF — Perpetuity Growth** (WACC 9.52%, $g$ 3.00%) | $455.05 | $510.84 | $586.74 | **50%** | $255.42 | €465.58 |
| **DCF — Exit Multiple** (21.0x FY31E EBITDA, $t = 5.0$) | $641.63 | $706.22 | $773.56 | **25%** | $176.56 | €643.65 |
| **Trading Comps — FY27E EV / EBITDA** (18x–28x) | $423.69 | $545.75 | $627.12 | **25%** | $136.44 | €497.40 |
| *Cross-Check: Trading Comps FY27E EV / Rev (3.5x–5.2x)* | *$465.12* | *$581.58* | *$663.11* | *0%* | *$0.00* | *€530.05* |
| *Reference: 52-Week Trading Range* | *$405.00* | *$620.38* | *$635.00* | *0%* | *$0.00* | *€565.41* |
| **Blended 12-Month Price Target** | **$493.85** | **$568.41** | **$643.54** | **100%** | **$568.41 → $568.00** | **€517.68** |

### Bear / Base / Bull Probability-Weighted Cross-Check

| Scenario (Live `Case` Toggle) | Probability | FY26–31E Rev CAGR | FY31E EBIT Margin | Perp DCF ($) | Exit DCF ($) | Blended Value ($) | Weighted Contrib. ($) |
|---|---:|---:|---:|---:|---:|---:|---:|
| **Bear Case (`Case = 1`)** — Label Floors & Bundling | 20% | 7.2% | 16.3% | $308.38 | $372.98 | **$353.36** | $70.67 |
| **Base Case (`Case = 2`)** — Investor Day Execution | 60% | 11.8% | 22.5% | $510.84 | $706.22 | **$568.41** | $341.05 |
| **Bull Case (`Case = 3`)** — Mid-Teens & Superfan | 20% | 14.7% | 26.6% | $677.89 | $1,055.20 | **$759.53** | $151.91 |
| **Probability-Weighted Expected Value** | **100%** | — | — | — | — | — | **$563.63** |

*Verification:* `0.20 × $353.36 + 0.60 × $568.41 + 0.20 × $759.53 = $70.67 + $341.05 + $151.91 = $563.63` (within 0.8% of our $568.00 blended target).

---

## 6. Key Catalysts & Quantified Valuation Risks

### Upcoming Catalysts (Next 12 Months)
1. **Q4 2026 Earnings Release (Early February 2027):** Key test of Spotify's ambitious Q4 guidance (818M MAU, 316M Premium Subscribers, €5.2B revenue, **33.8% gross margin**, **€820M operating income**) and formal FY2027 OpEx moderation commentary.
2. **Global Audiobooks Expansion Execution (Q4 2026–H1 2027):** Rollout from 22 to >180 markets (>350,000 titles across >120 languages) and adoption velocity of paid **Audiobooks+** recurring add-ons.
3. **Licensed AI Remix / Cover Add-On Launch (H1 2027):** Commercial monetization rollout following the May 2026 Universal Music Group AI licensing framework; measurable ARPU uplift could trigger upward estimate revisions.
4. **Spotify Ad Exchange (SAX) Double-Digit Ad Re-Acceleration (Q4 2026–FY2027):** Sustained >12%–15% constant-currency Ad-Supported growth and gross margin crossing 20%+ would validate the programmatic turnaround.
5. **Accelerated Capital Return:** Deployment of the remaining **$1.88 billion** share repurchase authorization (as of Sept 30, 2026) and potential further authorization expansion in mid-2027.

### Quantified Valuation Sensitivities & Risks
- **Upside Risks (Bull Case $760 / +22%):** Faster superfan add-on attach (Audiobooks+, AI Remix, Reserved ticketing) pushing annual ARPU growth to 4%–6% and Gross Margin above 40% could lift FY2031E EBIT above €10B and justify >$750/share.
- **Downside Risks (Bear Case $353 / −43%):** Each **−100 bps** in terminal gross margin reduces our Perpetuity DCF fair value by roughly **~$22/share**; each **+50 bps** rise in EUR WACC (e.g., if German 10Y Bunds move toward 3.8%) trims fair value by **~$33/share**. YouTube's reported 2027 audiobook launch or tougher 2027–2028 label renewal terms represent the primary structural downside triggers.
- **FX Sensitivity:** Every **+5% move in EUR/USD** (stronger Euro vs. USD) translates directly into **+5% higher USD fair value per NYSE share** (and vice versa), partially offset by lower EUR-translated U.S. revenue.

---

*DRAFT — FOR INTERNAL ANALYST REVIEW ONLY (NOT INVESTMENT ADVICE). Prepared for review by [ANALYST NAME — REVIEW REQUIRED].*

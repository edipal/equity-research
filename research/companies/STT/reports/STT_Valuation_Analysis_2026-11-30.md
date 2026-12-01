# DRAFT — FOR INTERNAL ANALYST REVIEW ONLY (NOT INVESTMENT ADVICE)

**VALUATION ANALYSIS & PRICE TARGET DERIVATION: State Street Corporation (NYSE: STT)**  
**Report Date:** November 30, 2026 *(Market Close: November 27, 2026)*  
**Prepared for Review By:** [ANALYST NAME — REVIEW REQUIRED]  
**Linked Financial Model:** `research/companies/STT/models/STT_Financial_Model_2026-11-30.xlsx` *(10-tab integrated custody bank model; 1,490 live formulas; 0 errors; `validate_dcf.py` PASS)*

---

## Executive Valuation Summary

We initiate coverage on **State Street Corporation (`NYSE: STT`)** with a **`HOLD`** rating and a **12-Month Target Price of `$184`** *(raw blended value: `$184.45`)*, representing **`+11.7%` implied price return** (and **`+14.1%` total expected return** including our `$3.85` FY2027E cash dividend, `2.3%` forward yield) from the **November 27, 2026 NYSE closing price of `$164.69`**.

| Headline Valuation Metric | Value | Source / Analytical Basis |
|---|---|---|
| **Investment Rating** | **HOLD** | Standardized scale: Buy `>= +15.0%` \| Hold `-10.0% to +15.0%` \| Sell `<= -10.0%` |
| **Current Share Price (`2026-11-27` Close)** | **$164.69** | Yahoo Finance NYSE Close (52-Week Range: `$116.14 – $195.93`) |
| **12-Month Target Price (Rounded / Raw)** | **$184 / $184.45** | `40%` Excess-Capital DDM + `30%` Residual Income + `30%` Trading Comps |
| **Implied 12-Month Price / Total Return** | **+11.7% / +14.1%** | `+11.7%` capital appreciation + `2.3%` FY2027E dividend yield (`$3.85/sh`) |
| **Diluted Shares / Equity Market Cap** | **277.3M / $45.7B** | `272.83M` Q3 2026 basic + `4.47M` unvested DSAs/RSUs (`$45,669M`) |
| **Cost of Equity (`Ke` / WACC Equivalent) / Terminal `g`** | **11.18% / 3.00%** | `4.936%` `^TNX` + `1.249` Blume Beta × `5.00%` ERP (`WACC = 11.18%` equity-only); strict EOY discounting |
| **Implied Multiples at `$184` Target** | **12.4x P/E \| 2.72x P/TBV** | On FY2027E GAAP Diluted EPS (`$14.89`) & FY2027E TBVPS (`$67.59`) |
| **Scenario Range (Bear / Base / Bull)** | **$106 / $184 / $255** | Probability-Weighted Expected Value (`20/60/20`): **`$182.92`** |

### Why Bank Equity-Level Valuation (Strictly Zero Industrial EV/EBITDA or Corporate WACC)
For a U.S. G-SIB custody bank, `$311.7B` of institutional client deposits and `$25.1B` of TLAC long-term debt are **operating funding inputs**, not capital-structure debt. Applying industrial Enterprise Value / EBITDA or corporate WACC is analytically invalid because interest income (`$8.4B` 9M26) and deposit interest expense (`$5.9B` 9M26) are core operating P&L lines. Accordingly, we value State Street strictly on a **100% equity-level basis**, keeping **Stock-Based Compensation (`$268M` FY25; `$292M` FY26E) strictly expensed**, deducting **Preferred Stock Dividends (`$267M/yr` run-rate across Series G/I/J/K/L)** to arrive at GAAP Net Income Available to Common, and discounting equity cash flows strictly at **CAPM Cost of Equity (`Ke = 11.18%`)** under End-of-Year (`EOY t = 1..5`) convention.

---

## 1. Cost of Equity (`Ke`) Build

| CAPM Component | Value | Source / Methodology |
|---|---:|---|
| Risk-Free Rate (`Rf` — U.S. 10-Year Treasury `^TNX`) | **4.936%** | Yahoo Finance `^TNX` closing yield on `2026-11-27` |
| Raw 5-Year Monthly Equity Beta (`STT` vs. `^GSPC`) | **1.374** | Yahoo Finance 5Y Beta `1.374` *(verified vs. 5Y monthly OLS `1.366`)* |
| Blume-Adjusted Equity Beta (`(2/3) × Raw + (1/3) × 1.0`) | **1.249** | Institutional mean-reversion adjustment toward `1.00` |
| Equity Risk Premium (`ERP`) `[ASSUMPTION]` | **5.00%** | Institutional U.S. large-cap equity risk premium |
| **CAPM Cost of Equity (`Ke = Rf + Blume Beta × ERP`)** | **11.18%** | Exact `11.183%`; applied strictly to DDM, Residual Income, and Gordon P/TBV |

*(Note: On the `WACC` tab of `STT_Financial_Model_2026-11-30.xlsx`, Equity Weight is set to `100.00%` and Operating Debt Weight to `0.00%` so `DCF_WACC = Ke = 11.18%` cleanly without distorting the hurdle rate with bank deposit liabilities.)*

---

## 2. Method 1 (`40%` Weight): Excess-Capital Equity DDM

Because custody banks hold huge balances of low-risk-weight central bank cash (`$138.4B` at 3Q26) and U.S. Treasuries (`$108.1B` AFS/HTM), **State Street's Tier 1 Leverage Ratio (`5.5%` at 3Q26 vs. `4.0%` regulatory minimum and `5.35%` Base management floor) — NOT its Standardized CET1 Ratio (`11.0%` vs. `8.0%` Fed minimum and `10.5%` Base target) — is the binding capital constraint across all five forecast years (`FY2027E–FY2031E`)**. Our `RegCapital` engine explicitly models both constraints simultaneously (`Binding Capital Retention = MAX(ΔRWA × Target CET1%, ΔAdjAvgAssets × Target Tier 1 Lev%)`) so every dollar of projected dividends and buybacks respects real-world G-SIB capital floors.

### Distributable Equity Cash Flow Schedule (`FY2027E–FY2031E`, Base Case `[ASSUMPTION]`)

| Component ($M, except Per-Share & %) | FY2026E Anchor | FY2027E (t=1) | FY2028E (t=2) | FY2029E (t=3) | FY2030E (t=4) | FY2031E (t=5) |
|---|---:|---:|---:|---:|---:|---:|
| Consolidated Total Revenue (GAAP) | $15,908 | $16,723 | $17,585 | $18,498 | $19,464 | $20,487 |
| GAAP Net Income Available to Common | $3,764 | $4,013 | $4,339 | $4,691 | $5,068 | $5,475 |
| Plus: Non-Cash Intangibles Amort. CET1 Benefit | $219 | $180 | $180 | $180 | $180 | $180 |
| Less: Binding Regulatory Capital Retention (Tier 1 Lev) | ($1,994) | ($765) | ($795) | ($827) | ($860) | ($895) |
| **Excess-Capital Distributable Equity Cash Flow** | **$1,989** | **$3,428** | **$3,724** | **$4,043** | **$4,388** | **$4,760** |
| Implied Distributable Payout Ratio (% NI Common) | 52.8% | 85.4% | 85.8% | 86.2% | 86.6% | 86.9% |
| EOY Discount Factor (`1 / (1 + 11.183%)^t`) | — | 0.8994 | 0.8090 | 0.7276 | 0.6544 | 0.5886 |
| **Present Value of Distributable Equity CF ($M)** | **—** | **$3,083** | **$3,013** | **$2,942** | **$2,872** | **$2,802** |

### Excess-Capital DDM Equity Value Bridge (`Ke = 11.18%`, `g = 3.00%`, EOY `t = 5.0`)
- **PV of 5-Year Explicit Distributable Cash Flows (`FY27E–FY31E`):** `$14,710.5M`
- **Undiscounted Terminal Equity Value (`$4,760M × 1.03 / (11.183% - 3.00%)`):** `$59,913.8M` *(implies conservative `10.9x` FY31E P/E)*
- **PV of Terminal Equity Value (strict EOY `t = 5.0`):** `$35,266.7M` *(**69.6%** of Total Equity Value — cleanly inside the `50%–70%` mature diagnostic benchmark)*
- **Plus: Initial Excess Capital Above Tighter Target Floor (`FY26E` Anchor):** `+$672.8M` *(Tier 1 Leverage surplus above `5.35%` floor)*
- **Total Implied Common Equity Value:** **`$50,650.0M`** ÷ `277.30M` diluted shares = **`$182.65/sh`** (`+10.9%` vs. `$164.69`).
- **Exit P/E Terminal Cross-Check (`12.5x` FY31E NI Common `$5,475M`, EOY `t = 5.0`):** **`$200.73/sh`** (`+21.9%` vs. `$164.69`).

### Live 5×5 Excess-Capital DDM Sensitivity Grid (`Ke` × Terminal Growth `g`)

| Cost of Equity (`Ke`) \ Terminal `g` | 2.00% | 2.50% | **3.00% (Base)** | 3.50% | 4.00% |
|---|---:|---:|---:|---:|---:|
| **10.18%** (`-100 bps`) | $188.68 | $197.94 | $208.49 | $220.63 | $234.72 |
| **10.68%** (`-50 bps`) | $177.58 | $185.63 | $194.73 | **$205.09** | $217.01 |
| **11.18% (Base `Ke`)** | $167.70 | $174.75 | **`$182.65`** | $191.59 | $201.77 |
| **11.68%** (`+50 bps`) | $158.85 | **$165.06** | $171.97 | $179.74 | $188.51 |
| **12.18%** (`+100 bps`) | $150.87 | $156.37 | $162.46 | $169.26 | $176.89 |

*(DDM `±50 bps` Low / Base / High Football Field range: **`$165.06 – $182.65 – $205.09`**.)*

---

## 3. Method 2 (`30%` Weight): Residual Income / Excess Return Model

To corroborate our Excess-Capital DDM under clean-surplus bank accounting, we compute intrinsic equity value as **Anchor Tangible Common Equity (`FY2026E TCE`) plus the Present Value of Excess Returns above `Ke = 11.18%`**:

$$\text{Equity Value} = \text{TCE}_0 + \sum_{t=1}^{5} \frac{\text{NI}_{\text{Common},t} - K_e \cdot \text{TCE}_{t-1}}{(1 + K_e)^t} + \frac{\text{RI}_5 (1+g)/(K_e - g)}{(1 + K_e)^5}$$

- **Anchor Ending Tangible Common Equity (`FY2026E TCE`):** `$16,608.0M`
- **PV of 5-Year Explicit Residual Income (`FY27E–FY31E`, ROTCE expanding `23.5% → 26.3%`, excess spread `+12.3% → +15.1%` above `Ke`):** `$10,031.2M`
- **PV of Terminal Residual Income (Perpetuity at `g = 3.00%`, EOY `t = 5.0`):** `$23,213.6M`
- **Total Residual Income Equity Value:** **`$49,852.8M`** ÷ `277.30M` diluted shares = **`$179.78/sh`** (`+9.2%` vs. `$164.69`; `±10%` range **`$161.80 – $197.76`**).
- **Tight Intrinsic Convergence:** Excess-Capital DDM (`$182.65`) and Residual Income (`$179.78`) converge within **1.6%**, validating clean surplus discipline across `IS`, `BS`, `CF`, and `RegCapital`.

---

## 4. Method 3 (`30%` Weight): Custody & Trust Bank Trading Comparables

We benchmark State Street against **9 institutional peers** — direct global custodians (**`BNY`**, **`NTRS`**), money-center custody/institutional G-SIBs (**`JPM`**, **`MS`**, **`GS`**, **`BAC`**, **`C`**), RIA custodian (**`SCHW`**), and asset manager (**`BLK`**) — using `2026-11-27` NYSE closes and Q3 2026 SEC XBRL tangible common equity:

| Peer (Ticker) | Price ($) | Mkt Cap ($B) | TBVPS ($) | P/TBV | LTM ROTCE | Fwd P/E | Eff. Ratio | Div Yield |
|---|---:|---:|---:|---:|---:|---:|---:|---:|
| BNY (`BNY`) | $149.66 | $102.9B | $24.76 | 6.04x | 36.9% | 14.3x | 68.2% | 1.41% |
| Northern Trust (`NTRS`) | $169.35 | $30.7B | $64.99 | 2.61x | 20.3% | 13.0x | 75.9% | 1.89% |
| JPMorgan Chase (`JPM`) | $322.96 | $870.7B | $106.25 | 3.04x | 22.5% | 12.7x | 57.8% | 1.86% |
| Morgan Stanley (`MS`) | $170.88 | $267.5B | $53.96 | 3.17x | 23.5% | 12.7x | 66.4% | 2.34% |
| Goldman Sachs (`GS`) | $812.87 | $234.6B | $349.71 | 2.32x | 21.1% | 11.2x | 61.9% | 2.21% |
| Charles Schwab (`SCHW`) | $94.06 | $162.3B | $14.95 | 6.29x | 39.7% | 12.1x | 49.0% | 1.36% |
| Bank of America (`BAC`) | $49.07 | $339.7B | $29.29 | 1.68x | 15.2% | 9.4x | 61.9% | 2.28% |
| Citigroup (`C`) | $115.59 | $191.3B | $101.05 | 1.14x | 7.8% | 9.0x | 64.7% | 2.08% |
| BlackRock (`BLK`) *(ex-P/TBV)* | $1,166.96 | $180.5B | -$27.24 | NM | NM | 18.0x | 67.5% | 1.96% |
| **9-Peer Median** | **—** | **—** | **—** | **2.82x** | **21.8%** | **12.7x** | **64.7%** | **1.96%** |
| **State Street (`STT` — Subject)** | **$164.69** | **$45.7B** | **$59.69** | **2.76x** | **21.5%** *(FY27E: 23.5%)* | **11.1x** *(Model FY27E)* | **69.8%** *(FY27E: 67.0%)* | **2.33%** |

- **Method 3a (`15%` Weight) — Justified P/TBV vs. ROTCE Regression:** An OLS regression across the 8 positive-TBV bank peers yields an extraordinary **`R² = 96.4%`** (`P/TBV = -0.713 + 17.16 × ROTCE`). At State Street's projected FY2027E ROTCE of **`23.5%`**, the peer OLS implies **`3.32x` P/TBV**, while the theoretical Gordon formula `(23.5% - 3.00%) / (11.18% - 3.00%)` implies **`2.51x` P/TBV**. Blending 50/50 gives a disciplined **Justified P/TBV of `2.91x`** × FY2027E TBVPS (`$67.59`) = **`$196.92/sh`** (`±10%` range `$177.23 – $216.61`).
- **Method 3b (`15%` Weight) — Forward P/E Comps:** Applying **`12.5x`** (a `-0.2x` discount to the `12.7x` peer median, `-1.8x` below `BNY` at `14.3x`, and `-0.5x` below `NTRS` at `13.0x`) to FY2027E GAAP Diluted EPS (`$14.89`) yields **`$186.09/sh`** (range `11.2x–14.0x`: `$166.73 – $208.42`).

---

## 5. Blended 12-Month Target Price & Scenario Probability Cross-Check

| Valuation Methodology | Weight | Low ($) | Base ($) | High ($) | Weighted Base ($) |
|---|---:|---:|---:|---:|---:|
| Excess-Capital Equity DDM (Perpetuity, `Ke=11.18%`, `g=3.00%`) | 40% | $165.06 | $182.65 | $205.09 | $73.06 |
| Residual Income / Excess Return Model (`EOY` at `Ke=11.18%`) | 30% | $161.80 | $179.78 | $197.76 | $53.93 |
| Justified P/TBV vs. ROTCE (`2.91x` × FY27E TBVPS `$67.59`) | 15% | $177.23 | $196.92 | $216.61 | $29.54 |
| Forward P/E Trading Comps (`12.5x` × FY27E GAAP EPS `$14.89`) | 15% | $166.73 | $186.09 | $208.42 | $27.91 |
| *Cross-Check: DDM Exit P/E (`12.5x` FY31E NI Common)* | *0%* | *$180.66* | *$200.73* | *$220.81* | *$0.00* |
| *Reference: 52-Week NYSE Trading Range* | *0%* | *$116.14* | *$164.69* | *$195.93* | *$0.00* |
| **Blended 12-Month Target Price (Exact / Rounded)** | **100%** | **$166.16** | **$184.45 → $184** | **$205.12** | **$184.45** |

### Bear / Base / Bull Probability-Weighted Cross-Check (`20% / 60% / 20%`)

| Scenario | Prob. | FY27E Rev ($M) | FY27E EPS | FY27E ROTCE | Implied Value | Weighted Contrib. |
|---|---:|---:|---:|---:|---:|---:|
| **Bear Case** *(Market slump, -150bps cuts, `0.94%` term NIM, `5.50%` T1Lev)* | 20% | $15,907 | $12.72 | 20.3% | $105.95 | $21.19 |
| **Base Case** *(6.5% AUC/A, 8.0% AUM, `1.08%` term NIM, `5.35%` T1Lev)* | 60% | $16,723 | $14.89 | 23.5% | $184.45 | $110.67 |
| **Bull Case** *(Alpha/Wealth surge, `1.18%` term NIM, `5.25%` T1Lev)* | 20% | $17,320 | $16.37 | 25.7% | $255.30 | $51.06 |
| **Probability-Weighted Expected Value (100% Sum)** | **100%** | — | — | — | — | **$182.92** |

---

## 6. Key Catalysts & Risk Factors to Rating

### Upcoming Catalysts (Next 12–18 Months)
1. **Q4 2026 Earnings & FY2027 Guidance (January 2027):** Confirmation of clean GAAP operating leverage (zero repositioning charges for a third straight quarter), `~32%+` full-year FY2026 pre-tax margin, and initial FY2027 NII / expense guidance.
2. **Conversion of `$332M` (`$2.98T` AUC/A) Servicing Backlog (1H–2H 2027):** Phased onboarding of signed Alpha and alternatives mandates sustaining `+5%` to `+6%` servicing fee growth.
3. **State Street Wealth Services Follow-On RIA Mandates (2027):** Additional top-tier RIA custody announcements following the Q3 2026 landmark debut win.
4. **2027 Federal Reserve Stress Test / SCB Reset & Dividend Hike (June 2027):** Potential preservation of the `2.5%` SCB floor and `1.0%` G-SIB surcharge supporting another `+7%` to `+10%` dividend increase and `$2.0B+` annual buybacks.
5. **Active / Private-Credit ETF Scaling (`ALLW`, `PRIV`, `PRAB`, `MyPaycheck`):** Sustained `+$100B+` annual SSIM ETF net inflows supporting higher blended management fee realization.

### What Would Make Us Upgrade to BUY or Downgrade to SELL
- **Upgrade to BUY (`>= +15%` upside):** Either (a) a market pullback to **`<= $158–$160/sh`** (`<10.7x` FY27E P/E) with fundamentals intact, or (b) sustained `35%+` GAAP pre-tax margins and accelerating Alpha/Wealth Services revenue wins warranting multiple re-rating toward `BNY` (`13.5x–14.0x` P/E).
- **Downgrade to SELL (`<= -10%` downside):** A global equity bear market combined with rapid Fed/ECB rate cuts compressing NIM below `0.95%` or a Tier 1 Leverage squeeze forcing a halt to common share repurchases.

---

*DRAFT — FOR INTERNAL ANALYST REVIEW ONLY (NOT INVESTMENT ADVICE). Prepared from verified primary SEC filings (`FY2025 10-K`, `Q3 2026 10-Q`, `Q3 2026 Addendum`) and market data as of November 27, 2026. All forward projections tagged `[ASSUMPTION]`.*

# DRAFT — FOR INTERNAL ANALYST REVIEW ONLY (NOT INVESTMENT ADVICE)

# Valuation Analysis — The Bank of New York Mellon Corporation (NYSE: BNY)

- **Company:** The Bank of New York Mellon Corporation (`NYSE: BNY`, formerly `BK`; CIK `0001390777`)
- **Report Date:** 2026-11-30 (Market Data As-Of Close: 2026-11-27)
- **Analyst:** [ANALYST NAME — REVIEW REQUIRED]
- **Current Share Price:** **$149.66** (NYSE Close, 2026-11-27) | **52-Week Range:** `$109.27 – $165.84`
- **Diluted Common Shares / Market Cap:** `680.32M` shares (`672.90M` basic + `7.42M` dilutive RSUs/PSUs) / **$101,817M** (`$101.8B`)
- **Investment Rating:** **HOLD** (Constructive Bias — 141 bps below strict `+15.0%` BUY threshold)
- **12-Month Target Price:** **$170.00** (Exact Weighted: `$170.26` | Prob.-Weighted: `$171.66`)
- **Implied 12-Month Price Return / Total Return:** **+13.6%** / **+15.3%** (incl. `1.76%` FY27E dividend yield on `$2.63` FY27E DPS)
- **Discount Rate (WACC / Cost of Equity `Ke`):** **9.48%** (`9.481%`; `Rf = 4.936%`, `Beta = 1.01`, `ERP = 4.50%`) | **Terminal Growth Rate (`g`):** **3.50%**
- **Linked Financial Model:** `research/companies/BNY/models/BNY_Financial_Model_2026-11-30.xlsx` (`1,472` live formulas, `0` errors, `0` uncached, BS Check `0.00` across Bear/Base/Bull; `validate_dcf.py` status: `PASS`)

---

## 1. Executive Valuation Summary & Rating Decision

We initiate coverage on **The Bank of New York Mellon Corporation (`NYSE: BNY`)** with a **HOLD** rating and a **12-month price target of $170.00** (exact weighted blend `$170.26`), implying **+13.6% price appreciation** and **+15.3% total return** (including a `1.76%` forward FY2027E dividend yield) from the November 27, 2026 NYSE closing price of **$149.66**. Under our standardized institutional rating framework (`BUY >= +15.0%`, `HOLD -10.0% to +15.0%`, `SELL <= -10.0%`), BNY sits just **141 bps below our `BUY` threshold**, reflecting a **constructive fundamental bias** balanced against valuation discipline after a `+188%` three-year share-price rerating (`$52.05` YE23 to `$149.66`).

### Five-Method Equity-Level Valuation Blend (Base Case)

| Valuation Methodology | Weight | Implied Price | Weighted Contrib. | Implied Return | Low Range | High Range |
|---|---:|---:|---:|---:|---:|---:|
| **1. Excess-Capital Equity DDM (Gordon Perpetuity)** | 30.0% | **$180.76** | $54.23 | +20.8% | $169.36 | $194.24 |
| **2. Residual Income (Excess Return on TCE)** | 20.0% | **$177.69** | $35.54 | +18.7% | $159.92 | $199.01 |
| **3. Excess-Capital Equity DDM (Terminal Exit P/E)** | 15.0% | **$168.98** | $25.35 | +12.9% | $160.17 | $177.80 |
| **4. Justified P/TBV vs. ROTCE (50% OLS / 50% Gordon)** | 15.0% | **$159.05** | $23.86 | +6.3% | $154.35 | $163.75 |
| **5. Forward P/E Trading Comps (15.0x FY27E GAAP EPS)** | 20.0% | **$156.46** | $31.29 | +4.5% | $140.82 | $172.11 |
| **Blended 12-Month Target Price (Exact Weighted)** | **100.0%** | **$170.26** | **$170.26** | **+13.8%** | **$158.13** | **$183.73** |
| **Headline 12-Month Target Price (Rounded to Nearest $1)** | — | **$170.00** | — | **+13.6%** | — | — |
| *Memo: 52-Week Trading Range (Reference Only)* | *0.0%* | *$149.66* | — | *0.0%* | *$109.27* | *$165.84* |

*(Source: Recalculated `BNY_Financial_Model_2026-11-30.xlsx`, `Valuation Summary` tab; Market close as of 2026-11-27.)*

At our `$170.00` target price, BNY would trade at **16.3x FY2027E GAAP Diluted EPS (`$10.43`)**, **4.70x FY2027E TBVPS (`$36.20`)**, and **2.67x FY2027E GAAP BVPS (`$63.66`)**. Notably, our two intrinsic present-value frameworks — Excess-Capital Equity DDM (`$180.76`) and Residual Income (`$177.69`) — converge within **`1.7%`** of one another, confirming mathematical rigor and highlighting meaningful multi-year compounding value if BNY sustains `30%+` ROTCE and `150–200 bps` of annual positive operating leverage. Conversely, relative market-multiple methods — Justified P/TBV (`$159.05`) and Forward P/E (`$156.46`) — anchor near-term expectations because BNY already commands a **`+3.7x` forward P/E premium** over State Street (`10.6x`) and **`+1.4x–1.8x`** over Northern Trust (`13.0x`), JPMorgan (`12.6x`), and Morgan Stanley (`12.5x`).

---

## 2. Equity-Level Bank Valuation Methodology & Cost of Equity (`Ke`) Build

**Why Industrial WACC / EV-to-EBITDA Are Strictly Inapplicable:** For a Global Systemically Important Custody Bank (**G-SIB**), institutional custody deposits (`$335.4B`), repurchase agreements (`$25.1B`), and TLAC long-term debt (`$33.3B`) are core operating funding inputs reinvested directly into central-bank reserves (`$110.5B`) and AAA/AA- sovereign/agency securities (`$152.0B`) to generate Net Interest Income. Enterprise Value (`EV`) and corporate WACC are economically meaningless for banks. Accordingly, we value BNY strictly at the **Common Equity level** using an equity-level **CAPM Cost of Equity (`Ke`)**, strictly deducting **Preferred Stock Dividends** (`$252M/yr` run-rate post-Series F/H redemptions) before arriving at Common Equity Cash Flows, and strictly treating **Stock-Based Compensation** (`~$670M` FY26E) as a real economic operating expense (never added back to distributable cash flows).

### Cost of Equity (`Ke`) CAPM Build (`WACC` Tab)

| CAPM Component | Base Case | Bear Case | Bull Case | Primary Source & Rationale |
|---|---:|---:|---:|---|
| **Risk-Free Rate (`Rf`)** | **4.936%** | 4.936% | 4.936% | Exact U.S. 10-Year Treasury Yield (`^TNX`) close on `2026-11-27` (Yahoo Finance) |
| **Equity Beta (`β`)** | **1.01x** | 1.01x | 1.01x | Yahoo Finance 5Y Monthly Beta (`1.006` → `1.01`); lower than STT (`1.37`), GS (`1.27`), MS (`1.22`) |
| **Equity Risk Premium (`ERP`)** | **4.50%** | 4.50% | 4.50% | Institutional U.S. implied ERP (Damodaran/Kroll `[ASSUMPTION]`, consistent with JPM/MS models) |
| **Scenario Risk Spread Adjustment** | **0.00%** | +0.50% | -0.50% | Stress / rerating risk-premium spread `[ASSUMPTION]` |
| **Cost of Equity (`Ke`)** | **9.48%** | **9.98%** | **8.98%** | Base `Ke = 4.936% + 1.01 × 4.50% = 9.481%` (Named: `DCF_WACC`) |
| **Terminal Growth Rate (`g`)** | **3.50%** | **2.75%** | **4.00%** | Nominal global financial-asset / custody fee growth (`<` nominal GDP) `[ASSUMPTION]` |
| **`Ke - g` Capitalization Spread** | **5.98%** | **7.23%** | **4.98%** | Strictly positive across all scenarios (`validate_dcf.py` verified) |

---

## 3. Excess-Capital Equity DDM & Residual Income Cross-Check (`DCF` Tab)

### Binding Capital Constraint Mechanics (Custody Bank Specificity)
Unlike commercial lending banks whose capital return is constrained primarily by Standardized CET1 RWA, BNY holds `$110.5B` in zero-risk-weight central-bank deposits and `$152.0B` in AAA/AA- sovereign/agency securities. Consequently, BNY's **binding regulatory capital constraint is the Tier 1 Leverage Ratio** (`5.7%` actual at Q3 2026 vs. management's `5.5%–6.0%` target range and `4.0%` consolidated / `5.0%` well-capitalized bank subsidiary minimums), while Standardized CET1 sits comfortably at **`11.0%`** (`+246 bps` above its `8.5%` regulatory minimum = `4.5%` base + `2.5%` SCB + `1.5%` Method 2 G-SIB).

In our Base Case (`FY27E–FY31E`), our model dynamically computes the **maximum of CET1 capital required to hold `11.0%` Standardized CET1 and CET1 capital required to hold `5.75%` Tier 1 Leverage** (given `$4,259M` perpetual preferred stock and `3.5%/yr` balance-sheet/RWA growth). Because BNY earns **`30.6%–35.5%` ROTCE** while requiring only **`3.5%` annual asset growth** (and benefits from `+$220M/yr` of AFS AOCI pull-to-par accretion plus scheduled intangible amortization release), BNY needs to retain only **`~9%–12%` of common earnings** to fund organic growth — releasing **`~88%–91%` of Net Income Applicable to Common** as economic **Distributable Common Equity Cash Flow** (discounted strictly using **EOY convention `t = 1..5`, Terminal Value at `t = 5.0`**).

### Explicit 5-Year Excess-Capital Equity DDM Schedule (Base Case, `$M`)

| DDM Line Item ($M) | FY27E (t=1) | FY28E (t=2) | FY29E (t=3) | FY30E (t=4) | FY31E (t=5) | 5Y Total |
|---|---:|---:|---:|---:|---:|---:|
| Net Income Applicable to Common | $6,895 | $7,519 | $8,153 | $8,794 | $9,438 | $40,799 |
| Less: Required Capital Retention (Binding T1 Lev) | $(855) | $(689) | $(724) | $(763) | $(801) | $(3,833) |
| **Distributable Common Equity CF (Economic)** | **$6,040** | **$6,831** | **$7,428** | **$8,031** | **$8,636** | **$36,966** |
| *Economic Distributable Payout Ratio (%)* | *87.6%* | *90.8%* | *91.1%* | *91.3%* | *91.5%* | *90.6%* |
| EOY Discount Factor (`Ke = 9.481%`) | 0.9134 | 0.8343 | 0.7621 | 0.6961 | 0.6358 | — |
| **PV of Explicit Distributable Cash Flow** | **$5,517** | **$5,699** | **$5,661** | **$5,590** | **$5,491** | **$27,957** |

### Terminal Value Concentration & Cross-Check Disclosure
- **Gordon Perpetuity Method (`30%` weight):** Terminal Value at end of FY31E = `$149,453M` → PV at EOY `t = 5.0` = **`$95,019M` (`77.3%` of Total Implied Common Equity Value `$122,976M`)** → **`$180.76/share`** (`+20.8%` upside; implied terminal exit P/E = **`15.84x`**).
- **Mandatory TV% Benchmark Disclosure:** At **`77.3%`** of implied equity value, terminal value exceeds the `50%–70%` mature-industrial guideline flagged by `validate_dcf.py`. We intentionally do **not** artificially manipulate `Ke` or `g` to suppress this informational diagnostic; rather, `75%–80%` TV concentration is structurally normal for a 242-year-old perpetual custody franchise compounding earnings at `~7%–8%` over a 5-year explicit window, and we rigorously cross-check it via **Residual Income (`$177.69`)**, **Exit P/E (`$168.98` at `14.5x`, implying `2.98%` perpetual `g`)**, and **Market Comps (`$156.46–$159.05`)**.
- **Residual Income Cross-Check (`20%` weight):** Beginning FY26E TCE (`$22,090M`) + PV of Explicit Residual Income (`$22,185M`) + PV of Terminal Residual Income (`$76,609M`) = **`$120,883M`**, or **`$177.69/share`** (`+18.7%` upside) — within `1.7%` of Excess-Capital Equity DDM.

### 5×5 Live-Formula Sensitivity Matrix — Cost of Equity (`Ke`) vs. Terminal Growth (`g`) (`$/share`)

| Cost of Equity (`Ke`) \ Terminal `g` | 2.50% | 3.00% | **3.50% (Base)** | 4.00% | 4.50% |
|---|---:|---:|---:|---:|---:|
| **8.48% (-100 bps)** | $187.05 | $201.04 | $217.82 | $238.36 | $264.05 |
| **8.98% (-50 bps)** | $172.26 | $183.87 | $197.60 | $214.08 | $234.24 |
| **9.48% (Base `Ke`)** | $159.60 | $169.36 | **$180.76** | $194.24 | $210.42 |
| **9.98% (+50 bps)** | $148.63 | $156.94 | $166.53 | $177.72 | $190.95 |
| **10.48% (+100 bps)** | $139.04 | $146.18 | $154.34 | $163.75 | $174.74 |

*(Source: Live-formula 5×5 grid in `BNY_Financial_Model_2026-11-30.xlsx`, `DCF!C59:G63`.)*

---

## 4. Relative Valuation: Justified P/TBV vs. ROTCE Regression & Forward P/E Comps

### Peer Group Benchmarking (`Comparable Companies` Tab, Prices as of 2026-11-27)

| Company | Ticker | Group | Price | Mkt Cap ($B) | FY27E EPS | Fwd P/E | Q3 26 TBVPS | P/TBV | ROTCE | CET1 | Div Yield |
|---|---|---|---:|---:|---:|---:|---:|---:|---:|---:|---:|
| State Street Corp. | STT | Custody Bank | $164.69 | $44.8 | $15.53 | 10.6x | $75.77 | 2.17x | 18.9% | 11.0% | 2.2% |
| Northern Trust Corp. | NTRS | Custody Bank | $169.35 | $30.7 | $13.05 | 13.0x | $69.87 | 2.42x | 20.3% | 12.5% | 2.1% |
| JPMorgan Chase | JPM | Universal G-SIB | $322.96 | $857.7 | $25.57 | 12.6x | $112.64 | 2.87x | 21.6% | 13.9% | 2.0% |
| Morgan Stanley | MS | Wealth / G-SIB | $170.88 | $267.1 | $13.64 | 12.5x | $53.96 | 3.17x | 25.4% | 14.9% | 2.7% |
| Goldman Sachs | GS | Cap. Mkts G-SIB | $812.87 | $234.5 | $74.35 | 10.9x | $349.91 | 2.32x | 22.4% | 14.5% | 2.5% |
| Citigroup Inc. | C | Universal G-SIB | $115.59 | $214.0 | $13.06 | 8.9x | $101.59 | 1.14x | 11.5% | 13.2% | 2.3% |
| Charles Schwab | SCHW | Wealth / Custody | $94.06 | $162.3 | $7.80 | 12.1x | $14.95 | 6.29x | 40.8% | 9.8% | 1.4% |
| BlackRock, Inc. | BLK | Asset Mgmt / Tech | $1,166.96 | $180.2 | $64.95 | 18.0x | N/M | N/M | N/M | N/M | 2.0% |
| Intercontinental Exch. | ICE | Market Infra | $178.49 | $99.8 | $8.94 | 20.0x | N/M | N/M | N/M | N/M | 1.2% |
| Nasdaq, Inc. | NDAQ | Market Infra | $109.14 | $60.6 | $4.75 | 23.0x | N/M | N/M | N/M | N/M | 1.1% |
| **Maximum (All Peers)** | — | — | — | **$857.7** | — | **23.0x** | — | **6.29x** | **40.8%** | **14.9%** | **2.7%** |
| **75th Percentile** | — | — | — | **$229.4** | — | **16.7x** | — | **3.02x** | **23.9%** | **14.2%** | **2.3%** |
| **Median (All Peers)** | — | — | — | **$171.3** | — | **12.6x** | — | **2.42x** | **21.6%** | **13.2%** | **2.1%** |
| **25th Percentile** | — | — | — | **$69.8** | — | **11.2x** | — | **2.25x** | **19.6%** | **11.8%** | **1.5%** |
| **Minimum (All Peers)** | — | — | — | **$30.7** | — | **8.9x** | — | **1.14x** | **11.5%** | **9.8%** | **1.1%** |
| **BNY (Subject — Base)** | **BNY** | **Global Custody G-SIB** | **$149.66** | **$101.8** | **$10.43** | **14.3x** | **$32.22** | **4.65x** | **30.6%** | **11.0%** | **1.8%** |

- **Justified P/TBV vs. ROTCE (`15%` weight → `$159.05/share`):** Across the 7 banking, custody, and wealth peers (`C`, `STT`, `NTRS`, `JPM`, `GS`, `MS`, `SCHW`), a live Excel OLS regression of `P/TBV` on `ROTCE` delivers an exceptional **`R² = 97.3%`** (`Slope = 17.86x`, `Intercept = -1.192x`). At BNY's Base Case FY2027E ROTCE of **`30.6%`**, the empirical OLS regression implies **`4.28x` P/TBV** (`$154.99` on FY27E TBVPS of `$36.20`), while theoretical Gordon Growth `P/TBV = (30.6% - 3.50%) / (9.48% - 3.50%)` implies **`4.53x` P/TBV** (`$163.11`). Blending `50% OLS / 50% Gordon` yields **`4.39x` P/TBV** → **`$159.05/share`**.
- **Forward P/E Trading Comps (`20%` weight → `$156.46/share`):** Pure custody peers trade at an average `11.8x` (`STT 10.6x`, `NTRS 13.0x`), Universal/Wealth G-SIBs trade at `12.5x–12.6x` (`MS`, `JPM`), while pure-play Asset Management & Market Infrastructure peers (`BLK`, `ICE`, `NDAQ`) command `18.0x–23.0x`. Given BNY's hybrid franchise (`~75%` fee revenue, `51.4%` MWS margin, `30%+` ROTCE, and minimal credit risk), we assign a justified Base Case multiple of **`15.0x` FY2027E GAAP EPS (`$10.43`)** → **`$156.46/share`** (range `13.5x–16.5x` = `$140.81–$172.10`).

---

## 5. Scenario Analysis (Bear / Base / Bull) & Risk/Reward Profile

| Scenario | Prob. | FY27E Rev ($M) | FY27E PTM | FY27E EPS | FY27E ROTCE | `Ke` | Term. `g` | Target Price | Implied Return | Implied Rating |
|---|---:|---:|---:|---:|---:|---:|---:|---:|---:|---|
| **Bear Case (Case = 1)** | 20% | $23,050 | 36.3% | $9.20 | 26.7% | 9.98% | 2.75% | **$105.37** | **-29.8%** | SELL |
| **Base Case (Case = 2)** | 60% | $23,855 | 38.8% | $10.43 | 30.6% | 9.48% | 3.50% | **$170.26** | **+13.6%** | **HOLD** |
| **Bull Case (Case = 3)** | 20% | $24,502 | 40.2% | $11.33 | 33.6% | 8.98% | 4.00% | **$242.12** | **+61.7%** | BUY |
| **Probability-Weighted** | **100%** | **$23,823** | **38.6%** | **$10.36** | **30.4%** | **9.48%** | **3.45%** | **$171.66** | **+14.7%** | **HOLD** |

- **Asymmetric Upside/Downside Skew (`2.1:1` Bull/Bear Ratio):** Bull-case upside (`+$92.46/sh`, `+61.7%`) exceeds Bear-case downside (`-$44.29/sh`, `-29.8%`) by more than 2-to-1 because BNY's fee-heavy business model and `~85%–95%` capital-return engine provide strong fundamental floor support even under stress.
- **Upgrade / Downgrade Triggers:** We would upgrade BNY to **BUY** on an entry below **`$147.80`** (`>= +15.0%` price upside to `$170`), or upon clearer evidence in Q4 2026 / Q1 2027 results that SEC Treasury clearing and Pershing Wove/Archer monetization can sustain **`>= 7%` consolidated fee growth** alongside `>= 250 bps` of positive operating leverage in FY2027. Conversely, a stall in positive operating leverage (`< 100 bps`), sudden Tier 1 Leverage compression below `5.5%`, or sharper-than-expected NII decline (`> -5%` YoY) would warrant revisiting downside risks.

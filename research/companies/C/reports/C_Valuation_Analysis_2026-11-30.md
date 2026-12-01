# Citigroup Inc. (NYSE: C) — Valuation Analysis & Price Target Methodology

**DRAFT — FOR INTERNAL ANALYST REVIEW ONLY (NOT INVESTMENT ADVICE)**

| Headline Valuation Metric | Audited Model Output (`C_Financial_Model_2026-11-30.xlsx`) |
|---|---|
| **Valuation Reference Date** | **November 30, 2026** (NYSE Close) |
| **Current Share Price** | **$117.12** (52-Week Range: $102.01 – $147.96) |
| **Fully Diluted Shares / Market Cap** | **1,690.4M** (1,655.2M Basic + 35.2M TSM Awards) \| **$198.0B** ($193.9B Basic) |
| **12-Month Target Price (Rounded / Exact)** | **$143.00** (Exact Weighted Blend: **$143.05**) |
| **Implied 12-Month Price Return / Total Return** | **+22.1%** Price Return \| **+24.6%** Total Return (incl. 2.5% FY27E Div. Yield) |
| **Standardized Investment Rating** | **BUY** (`BUY >= +15%` \| `HOLD -10% to +15%` \| `SELL <= -10%`) |
| **Valuation Architecture** | **100% Equity-Level Bank Framework (`Ke = 10.64%`, Terminal Growth Rate `g = 2.75%`) — ZERO Corporate WACC or EV/EBITDA** |
| **Bear / Base / Bull Scenario Targets** | Bear: **$87.09** (-25.6%) \| Base: **$143.05** (+22.1%) \| Bull: **$202.75** (+73.1%) |
| **Probability-Weighted Expected Value (20/60/20)** | **$143.80** (+22.8% vs. Spot — tightly confirms $143.00 Target) |
| **Implied Multiples at $143.00 Target** | **10.92x** FY2027E GAAP P/E \| **1.25x** FY2027E P/TBV \| **1.11x** FY2027E P/B |
| **Analyst** | `[ANALYST NAME — REVIEW REQUIRED]` |

---

## 1. Bank-Specific Valuation Architecture (Why 100% Equity-Level `Ke` Is Mandatory)

For a regulated Global Systemically Important Bank (G-SIB) such as **Citigroup Inc. (`NYSE: C`)**, industrial valuation conventions (**Unlevered Free Cash Flow**, **Corporate WACC**, and **EV/EBITDA**) are **economically invalid and strictly excluded**:
1. **Deposits and wholesale debt are raw materials, not capital structure:** Citigroup carries $1,505B in deposits and $407B in short- and long-term borrowings (`Q3 2026 Form 10-Q`), whose interest expense ($83.1B LTM) is already netted inside **Net Interest Income (NII)**. Calculating Enterprise Value by adding bank debt to market capitalization produces meaningless distortions.
2. **Regulatory capital (Basel III Standardized CET1) is the binding cash-flow constraint:** Unlike industrial corporations where free cash flow equals `NOPAT + D&A - CapEx - ΔNWC`, a bank's distributable cash flow to common shareholders equals **Common Stockholders' Earnings (Available to Common) minus capital retained to support Risk-Weighted Asset (RWA) growth** at its binding management CET1 floor (`12.25%` Base Case vs. `11.60%` regulatory minimum).
3. **Stock-Based Compensation (SBC) is strictly expensed:** All compensation awards ($2,259M in FY2025; ~2.5% of projected revenues) remain fully expensed inside Operating Expenses and Common Stockholders' Earnings, while unvested dilutive awards (35.2M shares per `Q3 2026 Form 10-Q`) are captured in our 1,690.4M TSM fully diluted share count.

Accordingly, we triangulate Citigroup's intrinsic equity value exclusively at the **Common Equity Level** using four complementary, live-formula institutional bank methodologies inside `research/companies/C/models/C_Financial_Model_2026-11-30.xlsx`:
- **Model 1 (40% Weight):** Excess-Capital Equity Dividend Discount Model (DDM) discounted at `Ke = 10.64%` with Base Terminal Growth Rate `g = 2.75%`
- **Model 2 (30% Weight):** Residual Income / Excess Return on Tangible Common Equity Model discounted at `Ke = 10.64%`
- **Model 3 (15% Weight):** Justified P/TBV vs. RoTCE Regression (50% Live 10-Peer OLS / 50% Gordon Justified P/TBV)
- **Model 4 (15% Weight):** Forward P/E Trading Multiples Comps (9.5x / 10.5x / 11.5x FY2027E GAAP Diluted EPS)

---

## 2. Cost of Common Equity (`Ke`) CAPM Build

| CAPM Component | Value | Source & Institutional Rationale |
|---|---:|---|
| **Risk-Free Rate (`Rf`)** | **4.923%** | Live U.S. 10-Year Treasury Yield (`^TNX`) close on November 30, 2026 (`Yahoo Finance`) |
| **Raw 5-Year Monthly Equity Beta** | **1.214x** | 60-month OLS regression of Citigroup (`C`) monthly total returns vs. S&P 500 (`^GSPC`), Nov 2021–Nov 2026 (`Yahoo Finance` reported beta = 1.154x) |
| **Blume-Adjusted Forward Beta** | **1.143x** | Standard institutional mean-reversion adjustment `(2/3 × 1.2139) + (1/3 × 1.0000)`, capturing lower structural risk post-consumer exits and simplification `[ASSUMPTION]` |
| **U.S. Equity Risk Premium (`ERP`)** | **5.00%** | Institutional U.S. large-cap ERP benchmark `[ASSUMPTION]` |
| **CAPM Cost of Equity (`Ke`)** | **10.64%** | `4.923% + (1.1426 × 5.00%) = 10.636%` (`WACC!C20`, named `DCF_WACC`) |
| **Valuation Capital Weights** | **100.0% Equity / 0.0% Debt** | Zero corporate WACC debt; preferred stock dividends ($1.23B–$1.33B/yr) deducted prior to Common Earnings |

---

## 3. Model 1: Excess-Capital Equity DDM (40% Weight — Base Value: **$148.72/sh**)

### 3.1 Explicit Distributable Equity Cash Flow Schedule (FY2027E–FY2031E, Base Case)
Using strict **End-of-Year (EOY) discounting (`t = 1..5`)** at `Ke = 10.64%` and Terminal Growth Rate `g = 2.75%`, we project Common Stockholders' Earnings, subtract capital retained for 3.2% annual Standardized RWA growth at our prudent **12.25% Base Case CET1 floor** (+65 bps management buffer above the 11.60% regulatory minimum), and discount the resulting Distributable Equity Cash Flows (Common Dividends + Excess-Capital Share Repurchases):

| Excess-Capital DDM Line Item ($M) | FY2026E (Anchor) | FY2027E (`t=1`) | FY2028E (`t=2`) | FY2029E (`t=3`) | FY2030E (`t=4`) | FY2031E (`t=5`) | 5-Yr Total |
|---|---:|---:|---:|---:|---:|---:|---:|
| **Common Stockholders' Earnings (Available to Common)** | $19,794 | $21,439 | $23,032 | $24,450 | $25,947 | $27,570 | **$122,437** |
| Ending Standardized RWA ($M) | $1,242,119 | $1,281,867 | $1,322,887 | $1,365,219 | $1,408,906 | $1,453,991 | — |
| Less: Capital Retained for RWA Growth (`ΔRWA × 12.25%`) | $6,118 | $4,869 | $5,025 | $5,186 | $5,352 | $5,523 | **$25,954** |
| **Distributable Equity Cash Flow** | **$20,848** | **$16,570** | **$18,007** | **$19,264** | **$20,596** | **$22,047** | **$96,483** |
| *— Common Cash Dividends* | *$4,348* | *$4,576* | *$4,697* | *$4,800* | *$4,886* | *$4,954* | *$23,913* |
| *— Excess-Capital Share Repurchases* | *$16,500* | *$11,994* | *$13,310* | *$14,464* | *$15,709* | *$17,093* | *$72,570* |
| Discount Factor (`1 / (1 + 10.636%)^t`) | — | 0.9039 | 0.8170 | 0.7384 | 0.6674 | 0.6033 | — |
| **PV of Distributable Equity Cash Flow ($M)** | — | **$14,977** | **$14,711** | **$14,225** | **$13,746** | **$13,300** | **$70,959** |

*Note: FY2026E Anchor reflects 9M26 actual buybacks ($13,300M) + 4Q26E ($3,200M) and common dividends ($4,348M). Ongoing explicit years (`t = 1..5`) distribute strictly `Common Earnings - ΔRWA × 12.25%`, preventing any double-counting of Initial Excess CET1 credited once at `t = 0`. Consolidated GAAP Net Income (before preferred dividends) is $21,119M (FY26E), $22,667M (FY27E), $24,259M (FY28E), $25,677M (FY29E), $27,175M (FY30E), and $28,797M (FY31E).*

### 3.2 Terminal Value Bridge & Exit P/E Cross-Check

| Valuation Component ($M, except per-share) | Perpetuity Growth (Primary) | Exit P/E Cross-Check (10.5x) | Formula / Basis |
|---|---:|---:|---|
| **PV of 5-Yr Explicit Distributable CFs (FY27E–FY31E)** | **$70,959** | **$70,959** | Sum of discounted explicit equity CFs (`DCF!H29`) |
| Terminal Year Metric (FY31E Dist. CF / Common Earnings) | $22,047 | $27,570 | FY31E Distributable CF vs. FY31E Common Stockholders' Earnings |
| Undiscounted Terminal Value (at EOY `t = 5.0`) | $287,252 | $289,481 | `CF_31 × (1 + 2.75%) / (10.636% - 2.75%)` vs. `10.5x × Common_31` |
| **Present Value of Terminal Value (EOY `t = 5.0`)** | **$173,290** | **$174,635** | Strict EOY discounting `TV / (1 + 10.636%)^5` |
| **Initial Excess CET1 Capital (FY26E Anchor)** | **$7,146** | **$7,146** | FY26E CET1 ($159.3B, 12.83%) minus 12.25% Floor ($152.2B) |
| **Total Implied Common Equity Value ($M)** | **$251,395** | **$252,740** | `PV(Explicit) + PV(TV) + Initial Excess CET1` |
| Terminal Value as % of Total Equity Value | **68.9%** | **69.1%** | Squarely inside mature-company 50%–70% benchmark (`validate_dcf`: 0 warnings!) |
| Implied Terminal Exit P/E (`TV / FY31E Common Earnings`) | **10.42x** | **10.50x** | Virtually identical to 10.43x U.S. bank peer median! |
| Fully Diluted Common Shares (M) | 1,690.4 | 1,690.4 | 1,655.2M Q3 2026 EOP Basic + 35.2M TSM Unvested Awards |
| **Implied Equity Value Per Share ($/sh)** | **$148.72** | **$149.52** | **+27.0% Upside** (Perpetuity) \| **+27.7% Upside** (Exit P/E) |

### 3.3 Live-Formula 5×5 Sensitivity Analysis (`Ke` vs. Terminal Growth `g`)
Every cell below is evaluated via an explicit live Excel recalculation (`DCF!B59:F63`, zero What-If Data Tables; center cell `D61 = $148.72`, verifying `0.00` variance vs. `DCF!C42`):

| Cost of Equity (`Ke`) \ Terminal `g` | `1.75%` (-100 bps) | `2.25%` (-50 bps) | **`2.75%` (Base)** | `3.25%` (+50 bps) | `3.75%` (+100 bps) |
|---|---:|---:|---:|---:|---:|
| **`9.64%`** (-100 bps) | $153.58 | $161.33 | $170.20 | $180.47 | $192.47 |
| **`10.14%`** (-50 bps) | $144.42 | $151.12 | $158.73 | $167.45 | $177.53 |
| **`10.64%` (Base `Ke`)** | $136.30 | $142.14 | **$148.72** | $156.20 | $164.75 |
| **`11.14%`** (+50 bps) | $129.05 | $134.17 | $139.91 | $146.37 | $153.71 |
| **`11.64%`** (+100 bps) | $122.53 | $127.06 | $132.09 | $137.73 | $144.07 |

**Key Sensitivity Insight:** Even in the harshest corner of the matrix (`Ke = 11.64%`, `g = 1.75%`), Citigroup's Excess-Capital DDM implied value is **$122.53/sh (+4.6% above the current $117.12 spot price)**, underscoring compelling downside valuation support near tangible book value!

---

## 4. Model 2: Residual Income / Excess Return Model (30% Weight — Base Value: **$139.18/sh**)

To cross-check Excess-Capital DDM without relying on payout timing assumptions, our **Residual Income (Economic Profit) Model** anchors directly to **FY2026E Ending Tangible Common Equity ($169,814M)** and adds the present value of annual excess equity returns (`Common Earnings - Ke × Beginning TCE`) discounted at `Ke = 10.64%`:

| Residual Income Schedule ($M) | FY2026E (Anchor) | FY2027E (`t=1`) | FY2028E (`t=2`) | FY2029E (`t=3`) | FY2030E (`t=4`) | FY2031E (`t=5`) | PV / Total |
|---|---:|---:|---:|---:|---:|---:|---:|
| Beginning Tangible Common Equity (TCE) | $169,618 | $169,814 | $177,390 | $185,187 | $193,240 | $201,562 | **$169,814** *(Anchor)* |
| Common Stockholders' Earnings (Available to Common) | $19,794 | $21,439 | $23,032 | $24,450 | $25,947 | $27,570 | $122,437 |
| Less: Equity Capital Charge (`Beg. TCE × 10.64%`) | — | $(18,062) | $(18,868) | $(19,697) | $(20,553) | $(21,438) | $(98,618) |
| **Residual Income (`NI - Ke × Beg. TCE`)** | — | **$3,378** | **$4,164** | **$4,753** | **$5,394** | **$6,131** | **$23,819** |
| **PV of Explicit Residual Income (`t=1..5`)** | — | **$3,053** | **$3,402** | **$3,509** | **$3,600** | **$3,699** | **$17,263** |
| **PV of Continuing Terminal Residual Income** | — | — | — | — | — | — | **$48,195** |
| **Total Implied Common Equity Value ($M)** | — | — | — | — | — | — | **$235,272** |
| **Implied Equity Value Per Share ($/sh)** | — | — | — | — | — | — | **$139.18** |

*Value Decomposition:* **72.2%** of Residual Income equity value is already backed by **hard FY2026E Tangible Common Equity ($169.8B / $100.46 per diluted share)**, with **7.3%** ($17.3B) from 5-year explicit excess returns and only **20.5%** ($48.2B) from continuing terminal excess returns—highlighting exceptional valuation safety.

---

## 5. Model 3 & Model 4: Justified P/TBV Regression & Forward P/E Comps (30% Combined Weight)

### 5.1 Justified P/TBV vs. RoTCE Regression (15% Weight — Base Value: **$141.29/sh**)
Across our **10 verified U.S. bank peers** (`JPM`, `BAC`, `WFC`, `GS`, `MS`, `USB`, `PNC`, `COF`, `STT`, `NTRS` as of 2026-11-30), live Excel OLS regression of **P/TBV on LTM RoTCE** demonstrates a remarkably tight linear relationship (**`R² = 86.0%`**, `Slope = 16.07x`, `Intercept = -0.734x`):
- **Peer OLS Regression Implied P/TBV (at Citi FY2027E RoTCE of 12.35%):** `-0.734 + (16.07 × 12.35%)` = **`1.25x`** (Low at 10.85% RoTCE: `1.01x`; High at 13.85% RoTCE: `1.49x`).
- **Theoretical Gordon Justified P/TBV (`(RoTCE - g) / (Ke - g)`):** `(12.35% - 2.75%) / (10.636% - 2.75%)` = **`1.22x`** (Low: `1.03x`; High: `1.41x`).
- **Blended Target P/TBV Multiple (50% OLS / 50% Gordon):** **`1.23x`** (Range: `1.02x – 1.45x`).
- **Implied Equity Value (× FY2027E TBVPS of $114.51):** Low **$116.65** | **Base $141.29** | High **$165.93**.

### 5.2 Forward P/E Trading Comps (15% Weight — Base Value: **$137.45/sh**)
U.S. money-center, universal, and custody peers trade at a median **10.43x Forward P/E** (25th percentile: 10.05x; 75th percentile: 12.24x; `JPM` 12.60x, `MS` 12.62x, `GS` 11.17x, `WFC` 10.18x, `BAC` 9.39x). Applying a disciplined **9.5x / 10.5x / 11.5x** forward P/E band to our **FY2027E GAAP Diluted EPS of $13.09** yields:
- **Implied Equity Value:** Low **$124.36** | **Base $137.45** | High **$150.54**.

---

## 6. Valuation Triangulation, Football Field & Scenario Analysis

### 6.1 Weighted Valuation Summary (Football Field Inputs)

| Valuation Methodology | Weight | Low ($) | Base ($) | High ($) | Weighted Base ($) | Implied vs. $117.12 |
|---|---:|---:|---:|---:|---:|---:|
| **1. Excess-Capital Equity DDM (±50 bps `Ke` & `g`)** | **40.0%** | $134.17 | **$148.72** | $167.45 | $59.49 | +27.0% |
| **2. Residual Income / Excess Return Model (`Ke`)** | **30.0%** | $122.48 | **$139.18** | $155.88 | $41.75 | +18.8% |
| **3. Justified P/TBV vs. RoTCE Regression (FY27E)** | **15.0%** | $116.65 | **$141.29** | $165.93 | $21.19 | +20.6% |
| **4. Forward P/E Trading Comps (9.5x–11.5x FY27E)** | **15.0%** | $124.36 | **$137.45** | $150.54 | $20.62 | +17.4% |
| *Cross-Check: Equity DDM Exit P/E (10.5x FY31E)* | *0.0%* | *$134.57* | *$149.52* | *$164.47* | *$0.00* | *+27.7%* |
| *Reference: 52-Week NYSE Trading Range* | *0.0%* | *$102.01* | *$117.12* | *$147.96* | *$0.00* | *0.0%* |
| **Blended 12-Month Target Price (Exact / Rounded)** | **100.0%** | **$126.56** | **$143.05 ($143)** | **$161.22** | **$143.05** | **+22.1% (BUY)** |

### 6.2 Bear / Base / Bull Scenario Analysis (Probability-Weighted Cross-Check)

| Scenario (Probability) | Key Operating & Capital Assumptions | FY27E EPS | FY27E RoTCE | Target CET1 | Implied Value ($) | Return vs. Spot |
|---|---|---:|---:|---:|---:|---:|
| **Bear Case (20%)** | U.S. recession; 165 bps prov/loans; Markets -1%, Services +3.5%; slow cost-out (-15 bps/yr); 12.60% CET1 floor; `g = 2.25%` | $10.63 | 10.1% | 12.60% | **$87.09** | **-25.6%** |
| **Base Case (60%)** | Investor Day execution; 128 bps prov/loans; Services +6.0%, Wealth +6.5%; -65 bps/yr efficiency; 12.25% CET1; `g = 2.75%` | **$13.09** | **12.4%** | **12.25%** | **$143.05** | **+22.1%** |
| **Bull Case (20%)** | 2020 Consent Orders lifted in 2027; Banamex IPO premium; IB/Wealth boom; 105 bps prov; 11.85% CET1; `g = 3.25%` | $15.06 | 14.1% | 11.85% | **$202.75** | **+73.1%** |
| **Probability-Weighted EV** | **20% Bear + 60% Base + 20% Bull (`Valuation Summary!G30`)** | — | — | — | **$143.80** | **+22.8%** |

**Risk/Reward Asymmetry:** Citigroup offers a highly favorable **~2.9x Bull-to-Bear upside/downside skew** (+$85.63 Bull upside vs. -$30.03 Bear downside from $117.12), anchored by hard Q3 2026 TBVPS of $101.59, accelerating Services/Wealth earnings, and a $30 billion buyback engine retiring ~5%–6% of the share count annually.

---
*DRAFT — FOR INTERNAL ANALYST REVIEW ONLY (NOT INVESTMENT ADVICE). All figures verified against `research/companies/C/models/C_Financial_Model_2026-11-30.xlsx` (`recalc_xlsx`: 1,388 formulas, 0 errors; `validate_dcf`: PASS, 0 errors, 0 warnings).*

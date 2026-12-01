**DRAFT — FOR INTERNAL ANALYST REVIEW ONLY (NOT INVESTMENT ADVICE)**

# VALUATION ANALYSIS: WELLS FARGO & COMPANY (NYSE: WFC)

**Report Date:** November 30, 2026 | **Market Data As Of:** November 27, 2026 (NYSE Close)  
**Prepared for Review By:** `[ANALYST NAME — REVIEW REQUIRED]`  
**Model Reference:** `research/companies/WFC/models/WFC_Financial_Model_2026-11-30.xlsx`

---

## EXECUTIVE VALUATION SUMMARY

| Headline Metric | Value | Notes / Benchmark |
|---|---:|---|
| **Investment Rating** | **BUY** | Standardized Scale: `BUY >= +15%` / `HOLD -10% to +15%` / `SELL <= -10%` |
| **Current Share Price (`2026-11-27`)** | **$82.28** | NYSE Closing Price (52-Week Range: `$72.78 – $97.76`) |
| **12-Month Target Price** | **$103.00** | Exact Weighted Blended Value: `$102.59` |
| **Implied 12-Month Price Return** | **+25.2%** | Price appreciation vs. `$82.28` close |
| **Forward Dividend Yield (FY2027E)** | **2.5%** | FY2027E DPS `$2.09` / `$82.28` (`$2.00` current annualized rate) |
| **Expected 12-Month Total Return** | **+27.7%** | Price return + forward dividend yield |
| **Market Capitalization (Diluted)** | **$249.9B** | `3,037.0M` TSM diluted shares (`$247.0B` basic on `3,001.6M` shares) |
| **Active Discount Rate (`Ke` / Bank WACC)** | **9.74%** | `100%` Equity CAPM `Ke`: `4.936%` `^TNX` + `0.960` Blume Beta × `5.00%` ERP |
| **Terminal Growth Rate (`g`)** | **3.00%** | Bear `2.50%` / Base `3.00%` / Bull `3.50%` (strictly `< Ke` and `<= 3.5%`) |
| **Target FY2027E Multiples** | **13.0x P/E \| 2.00x P/TBV** | `1.70x` FY2027E P/B (`$60.51` BVPS; `$51.59` TBVPS; `$7.94` GAAP EPS) |

We initiate coverage of **Wells Fargo & Company (`NYSE: WFC`)** with a **BUY** rating and a **12-month Target Price of $103.00** (`+25.2%` implied price return; `+27.7%` expected total return including the `2.5%` forward dividend yield). Following the historic **June 3, 2025 removal of the Federal Reserve's $1.95 trillion asset cap**, the **March 5, 2026 termination of the remaining 2018 Fed consent order**, and **S&P Global's September 29, 2026 upgrade to `'A-'`**, Wells Fargo has decisively exited seven years of regulatory balance-sheet paralysis. Yet after pulling back `15.8%` from its `$97.76` 52-week high—largely on Q3 2026 interest-rate-driven AOCI volatility (`-$8.2B` sequential rate mark) and modest capital markets seasonality—shares trade at just **`10.4x` FY2027E GAAP EPS (`$7.94`)** and **`1.59x` FY2027E TBVPS (`$51.59`)** (`1.85x` Q3 2026 TBVPS `$44.46`). Our 100% equity-level bank valuation triangulation demonstrates that the market is underpricing Wells Fargo's structural trajectory toward **17.0%–17.3% ROTCE** (`16.5%` FY2026E, `17.3%` FY2031E; aligned with CEO Charlie Scharf's `17%–18%` medium-term target), its **lowest-in-class `8.50%` binding CET1 minimum** among Big-4 G-SIBs, and its **`$18B–$25B/year` excess-capital distribution engine**.

---

## 1. BANK VALUATION ARCHITECTURE (STRICTLY 100% EQUITY-LEVEL)

Institutional valuation of commercial and universal banks differs fundamentally from industrial corporate valuation:
- **No Industrial EV/EBITDA or Corporate WACC:** For a G-SIB bank, customer deposits (`$1,502.7B`), repurchase agreements (`$220.5B`), and senior debt (`$182.9B`) are operating raw materials used to fund interest-earning loans and securities—not financing capital separable from enterprise operations. Interest expense is an operating cost deducted directly in Net Interest Income (`NII`), rendering Enterprise Value, EBITDA, and blended Debt/Equity corporate WACC analytically invalid.
- **100% Equity Cost of Capital (`Ke = 9.74%` active discount rate):** Every cash-flow and excess-return model is discounted strictly at Wells Fargo's CAPM Cost of Equity (`Ke`), treating Stock-Based Compensation (`$1.48B` FY2025A, `$1.54B` FY2026E) strictly as a real GAAP economic expense inside Personnel and deducting Preferred Stock Dividends (`$1.00B/yr`) before arriving at Common Stockholders' Earnings (`Net Income Applicable to Common Stock`).

### Cost of Equity (`Ke`) Build (`WACC` Tab)

| CAPM Component | Value | Source & Basis |
|---|---:|---|
| Risk-Free Rate (`Rf` — 10-Year U.S. Treasury `^TNX`) | **4.936%** | Yahoo Finance `^TNX` closing yield as of `2026-11-27` |
| Raw 5-Year Monthly Equity Beta (`WFC` vs. `^GSPC`) | **0.941** | 60-month OLS return regression (`2021–2026`, Yahoo Finance) |
| Blume-Adjusted Beta (`2/3 × Raw + 1/3 × 1.00`) | **0.960** | Standard institutional mean-reversion adjustment |
| Equity Risk Premium (`ERP`) | **5.00%** | Institutional U.S. large-cap ERP `[ASSUMPTION]` |
| **Cost of Equity (`Ke` = Active Discount Rate / Bank WACC)** | **9.74%** | `4.936% + (0.9603 × 5.00%) = 9.738%` (`100%` Equity Weight) |

---

## 2. MULTI-METHODOLOGY VALUATION TRIANGULATION

We triangulate Wells Fargo's 12-month intrinsic value across four complementary equity-level methodologies weighted `40% / 30% / 15% / 15%`:

| Valuation Methodology | Low ($) | Base ($) | High ($) | Weight | Weighted Base ($) | Key Basis / Parameters |
|---|---:|---:|---:|---:|---:|---|
| **1. Excess-Capital Equity DDM** | $92.97 | **$105.35** | $122.02 | **40%** | **$42.14** | `10.25%` CET1 floor, `Ke = 9.74%`, `g = 3.00%`, EOY `t=1..5` |
| **2. Residual Income / Excess Return** | $91.84 | **$104.36** | $116.88 | **30%** | **$31.31** | `FY26E Anchor TCE $137.8B + PV((ROTCE - Ke) × TCE)` |
| **3. Justified P/TBV vs. ROTCE** | $90.66 | **$103.01** | $116.56 | **15%** | **$15.45** | `2.00x` blended (`50%` Peer OLS / `50%` Gordon) × `$51.59` FY27E TBVPS |
| **4. Forward P/E Trading Comps** | $79.35 | **$91.26** | $103.16 | **15%** | **$13.69** | `10.0x / 11.5x / 13.0x` applied to `$7.94` FY2027E GAAP EPS |
| *Cross-Check: DDM Exit P/E (`11.5x` FY31E)* | *$90.43* | *$100.48* | *$110.53* | *0%* | *$0.00* | *Terminal cross-check (`11.5x` FY31E NI Common, EOY `t=5`)* |
| *Reference: 52-Week NYSE Trading Range* | *$72.78* | *$82.28* | *$97.76* | *0%* | *$0.00* | *Trailing 52-week NYSE market range as of `2026-11-27`* |
| **Blended 12-Month Target Price (Exact)** | **$90.06** | **$102.59** | **$116.82** | **100%** | **$102.59** | **Rounded Headline 12M Target: `$103.00` (`+25.2%` / BUY)** |

*Source: Internal draft model `WFC_Financial_Model_2026-11-30.xlsx` (`Valuation Summary`, `DCF`, `Comparable Companies` tabs), Yahoo Finance (`2026-11-27`).*

### Method 1: Excess-Capital Equity Dividend Discount Model (`40%` Weight — `$105.35/sh`)

In a regulated G-SIB bank, free cash flow to equity equals **GAAP Net Income Applicable to Common Stock** less the incremental CET1 capital required to fund annual Risk-Weighted Asset (`RWA`) expansion at management's binding target CET1 floor (**`10.25%`** Base Case, midpoint of management's `10.0%–10.5%` target and `+175 bps` above WFC's `8.50%` regulatory minimum). Because we conservatively exclude management's disclosed `~7%` potential Basel III Endgame RWA reduction from Base Case projections, our capital distribution forecast retains meaningful regulatory upside optionality.

| Excess-Capital DDM Schedule ($M) | FY2026E (Anchor) | FY2027E (t=1) | FY2028E (t=2) | FY2029E (t=3) | FY2030E (t=4) | FY2031E (t=5) | 5Y Total / PV |
|---|---:|---:|---:|---:|---:|---:|---:|
| Common Stockholders' Earnings (Post-Pref. Div.) | $22,839 | $23,309 | $25,064 | $26,928 | $28,909 | $31,012 | $135,221 |
| Ending Standardized RWAs | $1,358,000 | $1,409,604 | $1,463,169 | $1,518,769 | $1,576,483 | $1,636,389 | $1,636,389 |
| Less: Capital Retained for RWA Growth (`10.25%`) | — | $(5,289) | $(5,490) | $(5,699) | $(5,916) | $(6,140) | $(28,535) |
| **Distributable Equity Cash Flow** | **$18,031** | **$18,019** | **$19,573** | **$21,229** | **$22,993** | **$24,871** | **$106,686** |
| *Memo: Common Dividends / Buybacks* | *$6,031 / $12,000* | *$6,178 / $11,842* | *$6,348 / $13,225* | *$6,502 / $14,727* | *$6,639 / $16,354* | *$6,754 / $18,118* | *$32,420 / $74,267* |
| EOY Discount Factor (`Ke = 9.74%`) | — | 0.9113 | 0.8304 | 0.7567 | 0.6896 | 0.6284 | — |
| **PV of Explicit Distributable CFs ($M)** | — | **$16,421** | **$16,254** | **$16,065** | **$15,856** | **$15,629** | **$80,223** |

* **Perpetuity Terminal Value (`g = 3.00%`, EOY `t = 5.0`):** Undiscounted TV = `$24,871M × 1.03 / (9.738% - 3.00%) = $380,213M` → **PV of TV = `$238,918M`** (implying a reasonable `12.3x` FY2031E Exit P/E!).
* **Initial Excess CET1 Capital (`FY26E Anchor`):** `+$820M` (`10.31%` FY26E CET1 vs. `10.25%` Base target).
* **Total Implied Common Equity Value:** `$80,223M + $238,918M + $820M = $319,961M` ÷ `3,037.0M` diluted shares = **`$105.35/share`** (`+28.0%` upside).
* **Terminal Value Concentration Diagnostic Disclosure:** Terminal value represents **`74.7%`** of total implied equity value—above the `50%–70%` mature-industrial heuristic, which is completely normal for a 5-year bank DDM where excess capital compounds steadily alongside RWA growth. Rather than artificially tuning `Ke` or `g`, we transparently disclose this concentration and cross-check against our **Exit P/E Terminal Value (`11.5x` FY31E NI = `$100.48/sh`)**, Residual Income (`$104.36/sh`), and Trading Comps (`$91.26–$103.01/sh`).

#### 5×5 Excess-Capital DDM Sensitivity Matrix (`Ke` vs. Terminal Growth `g`, `$/share`)

| Cost of Equity (`Ke`) \ Terminal `g` | **2.00%** | **2.50%** | **3.00% (Base)** | **3.50%** | **4.00%** |
|---|---:|---:|---:|---:|---:|
| **8.74% (`-100 bps`)** | $108.97 | $115.94 | $124.12 | $133.87 | $145.67 |
| **9.24% (`-50 bps`)** | $101.25 | $107.14 | $113.98 | $122.02 | $131.59 |
| **9.74% (Base `Ke`)** | $94.52 | $99.56 | **$105.35** | $112.07 | $119.96 |
| **10.24% (`+50 bps`)** | $88.62 | $92.97 | $97.92 | $103.61 | $110.20 |
| **10.74% (`+100 bps`)** | $83.39 | $87.18 | $91.45 | $96.31 | $101.89 |

Notably, even in the most adverse grid cell (`Ke = 10.74%`, `g = 2.00%`), WFC's implied intrinsic value (`$83.39`) still exceeds the November 27, 2026 market price (`$82.28`), highlighting strong downside valuation support.

### Method 2: Residual Income / Excess Return Model (`30%` Weight — `$104.36/sh`)

The Residual Income model anchors intrinsic value directly on **Starting Tangible Common Equity (`$137,815M` FY2026E anchor)** plus the present value of economic profits generated above Wells Fargo's `9.74%` Cost of Equity (`(ROTCE - Ke) × Beginning TCE`). Because Wells Fargo generates a sustained **+665 bps to +756 bps ROTCE spread** (`16.4%`–`17.3%` vs. `9.74%` `Ke`), every dollar of retained tangible capital compounds intrinsic equity value:
- **FY2026E Anchor Tangible Common Equity:** `$137,815M` (`43.5%` of total equity value—providing substantial tangible balance-sheet ballast vs. DDM's terminal value sensitivity!)
- **PV of 5-Year Explicit Residual Income (`FY27E–FY31E`):** `$44,507M` (`14.0%`)
- **PV of Continuing Terminal Residual Income (`g = 3.00%`, EOY `t = 5`):** `$134,631M` (`42.5%`)
- **Residual Income Implied Common Equity Value:** **`$316,953M`** ÷ `3,037.0M` shares = **`$104.36/share`**—converging within **`0.94%` (`$0.99/sh`)** of our Excess-Capital DDM (`$105.35/sh`)!

### Method 3: Justified P/TBV vs. ROTCE Regression (`15%` Weight — `$103.01/sh`)

Across our 9-bank U.S. peer universe (`JPM`, `BAC`, `C`, `GS`, `MS`, `USB`, `PNC`, `TFC`, `COF`), an Ordinary Least Squares (`OLS`) regression of trading `P/TBV` against `LTM ROTCE` produces an exceptionally tight empirical fit (**`R² = 87.5%`**, **`Slope = 11.915`**, **`Intercept = +0.029`**):
- **Peer OLS Implied P/TBV** at WFC's FY27E–FY28E average ROTCE (`16.48%`): `0.029 + 11.915 × 16.48% =` **`1.99x`**
- **Gordon Growth Justified P/TBV** `(ROTCE - g) / (Ke - g)` = `(16.48% - 3.00%) / (9.738% - 3.00%) =` **`2.00x`**
- **Blended Justified P/TBV (`2.00x`) × FY2027E TBVPS (`$51.59`):** **`$103.01/share`** (Low `$90.66` at `-150 bps` ROTCE; High `$116.56` at `+150 bps` ROTCE).

### Method 4: Forward P/E Trading Comparables (`15%` Weight — `$91.26/sh`)

The 9-peer U.S. banking universe trades at a **median Forward P/E of `10.0x`** (25th percentile `9.4x`, 75th percentile `11.2x`, with premier compounders JPM and MS at `12.6x` and GS at `11.2x`). Applying **`11.5x`** Base Forward P/E (`10.0x` Bear / `13.0x` Bull)—a modest `1.5x` premium to peer median reflecting WFC's `11.3%` 5Y EPS CAGR, `8.50%` lowest-in-class G-SIB capital floor, and post-cap domestic growth—to FY2027E GAAP Diluted EPS (`$7.94`) yields **`$91.26/share`** (Range: `$79.35 – $103.16`).

---

## 3. SCENARIO ANALYSIS & PROBABILITY-WEIGHTED EXPECTED VALUE

| Scenario (`Case`) | Prob. | FY27E Rev ($M) | FY27E Eff. (%) | FY27E EPS ($) | FY27E ROTCE | FY31E ROTCE | Target CET1 | Implied Value ($) | Weighted Contrib. |
|---|---:|---:|---:|---:|---:|---:|---:|---:|---:|
| **Bear Case (`Case 1`)** | 20% | $88,833 | 62.5% | $6.69 | 14.0% | 11.9% | 10.75% | **$68.19** (`-17.4%`) | $13.64 |
| **Base Case (`Case 2`)** | 60% | $92,588 | 61.9% | $7.94 | 16.4% | 17.3% | 10.25% | **$102.59** (`+25.2%`) | $61.55 |
| **Bull Case (`Case 3`)** | 20% | $95,106 | 61.5% | $8.55 | 17.6% | 20.8% | 10.00% | **$130.09** (`+58.0%`) | $26.02 |
| **Probability-Weighted EV** | **100%** | — | — | — | — | — | — | **$101.21** (`+23.0%`) | **$101.21** |

*Note: All three scenarios pass `Assets - Liabilities - Equity = 0.00` identically across FY2023A–FY2031E. Probability-weighted expected value (`$101.21`) closely corroborates our `$103.00` (`$102.59` raw) 12-month Target Price, revealing a highly favorable **~3.4:1 Bull-to-Bear upside/downside skew** (`+$47.81` Bull upside vs. `-$14.09` Bear downside).*

---

## 4. KEY CATALYSTS & RISKS TO PRICE TARGET

### Upcoming 12-Month Catalysts
1. **Q4 2026 Earnings & FY2027 Guidance (January 2027):** Confirmation of FY2026 `~$50.0B` NII and `~$55.7B` expense guidance alongside initial FY2027 positive operating leverage guidance and explicit path toward `17%–18%` ROTCE.
2. **Basel III Endgame Final Rulemaking (1H 2027):** Formal codification of revised U.S. capital rules could unlock management's estimated **`~7%` RWA reduction (`~$94B` RWA relief / `~+75 bps` CET1)**, accelerating share repurchases above our `$12B–$15B/yr` Base Case.
3. **2027 Federal Reserve CCAR Stress Test & SCB Announcement (June 2027):** Preservation of WFC's elite `2.50%` SCB (keeping its `8.50%` CET1 minimum intact) alongside another `+7%–10%` common dividend hike.
4. **CIB Top-5 U.S. Investment Bank Share Gains & OCC AML/BSA Closure (2027):** Sustained double-digit M&A/ECM fee expansion and eventual termination of the September 2024 OCC formal agreement would remove the last lingering legacy regulatory overhang.

### Key Risks to Our $103.00 Price Target
1. **U.S. Credit Cycle / CRE Office & Card Deterioration:** An increase in consolidated credit provisions from our `50 bps` Base assumption to `75 bps+` (Bear Case) cuts FY2027E EPS to `$6.69` and equity value toward `$68/sh`.
2. **Interest Rate & AOCI Capital Volatility:** A sharp backup in 10Y Treasury yields above `5.50%` would deepen AFS AOCI losses (`-$16.5B` at Q3 2026), pressuring Standardized CET1 below `10.0%` and temporarily throttling share repurchases; conversely, rapid Fed easing (`-200 bps`) would compress NIM below `2.30%`.
3. **G-SIB Surcharge Migration (`1.50% -> 2.00%`):** Rapid post-cap Markets repo growth could lift WFC's Method 2 G-SIB score into the `2.00%` bucket, raising its CET1 minimum to `9.00%` and reducing excess-capital payout capacity.

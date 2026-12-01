# Kinsale Capital Group, Inc. (NYSE: KNSL) — Valuation Analysis

> **DRAFT — FOR INTERNAL ANALYST REVIEW ONLY (NOT INVESTMENT ADVICE)**  
> **Analyst:** [ANALYST NAME — REVIEW REQUIRED]  
> **Report Date:** 2026-11-30 | **Valuation As-Of Date:** 2026-11-27 (NYSE Close)  
> **Rating:** **HOLD** | **Current Price:** **$416.04** | **12-Month Target Price:** **$394** (Blended `$394.29`)  
> **Implied 12-Month Price Return:** **-5.3%** | **Expected 12M Total Return:** **-5.0%** (incl. `0.27%` fwd div. yield)  
> **52-Week Range:** `$287.20 – $421.90` | **Diluted Shares (TSM):** `22.524M` | **Diluted Market Cap:** `$9,370.9M`  
> **WACC / Terminal Growth:** **9.34% / 4.00%** *(Equity-Level Ke, 100% Equity Weight)* | **Exit P/E:** **16.5x**  
> **Linked Financial Model:** `research/companies/KNSL/models/KNSL_Financial_Model_2026-11-30.xlsx` (1,342 live formulas; `0` errors; LibreOffice recalculated)

---

## 1. Executive Valuation Summary & Rating Determination

We initiate draft coverage on **Kinsale Capital Group, Inc. (`NYSE: KNSL`)** with a **HOLD** rating and a **12-Month Target Price of $394** (exact weighted blended value: `$394.29`; Probability-Weighted Expected Value: `$396.03`), representing **-5.3% price return** (**-5.0% total return** including `$1.12/sh` FY2027E cash dividends) from the 2026-11-27 NYSE closing price of **$416.04**. Under our standardized institutional rating thresholds (**BUY `>= +15%`**, **HOLD `-10%` to `+15%`**, **SELL `<= -10%`**), KNSL squarely merits a **HOLD**.

### Why Strictly Equity-Level Valuation (NO Industrial EV/EBITDA or Corporate WACC)
For a pure-play P&C insurance carrier, policyholder loss reserves (`$3,324.3M`) and unearned premiums (`$862.7M`) are operating float inputs—not financial leverage—while investment income (`$230.8M` FY2026E) is an integral operating revenue stream. Accordingly, industrial Enterprise Value, EBITDA, and blended debt/equity WACC are economically invalid. We value Kinsale strictly at the **Common Equity level** discounted at the **Cost of Equity (`Ke = 9.34%`)** using three complementary institutional insurer methodologies plus two clean-surplus cross-checks:

| Valuation Methodology | Low ($) | Base ($) | High ($) | Weight | Weighted Base ($) | Methodology Basis |
|---|---:|---:|---:|---:|---:|---|
| **1. Excess-Capital Equity DDM (Perpetuity)** | $375.25 | **$423.40** | $487.09 | **50.0%** | $211.70 | Primary intrinsic equity value (`0.86x` target NWP/Equity, `Ke = 9.34%`, `g = 4.00%`, EOY `t = 1..5`) |
| **2. Justified P/BV vs. Operating ROE** | $292.95 | **$340.36** | $394.56 | **25.0%** | $85.09 | `50%` Gordon (`3.41x`) / `50%` 9-Peer OLS (`3.17x`, `R² = 65.5%`) = `3.29x` × FY27E BVPS (`$103.50`) |
| **3. Forward P/E Trading Comps (FY27E)** | $345.43 | **$390.00** | $434.57 | **25.0%** | $97.50 | Quality-adjusted `17.5x` (`15.5x–19.5x`) vs. `14.3x` peer median × FY27E Op. EPS (`$22.29`) |
| *Cross-Check: Equity DDM Exit P/E (`16.5x`)* | *$386.37* | *$419.97* | *$453.56* | *0.0%* | *$0.00* | `16.5x` FY31E GAAP Net Income (`$730.3M`), EOY `t = 5.0` at `Ke = 9.34%` |
| *Cross-Check: Residual Income Model* | *$342.43* | *$372.21* | *$401.98* | *0.0%* | *$0.00* | Starting FY26E Equity + PV(5-Yr Excess Returns over `Ke`) + PV(Terminal RI) |
| *Reference: 52-Week NYSE Range* | *$287.20* | *$416.04* | *$421.90* | *0.0%* | *$0.00* | Trailing 52-week NYSE market range (trading `1.4%` off 52W high) |
| **Blended 12-Month Target Price (Exact)** | **$347.22** | **$394.29** | **$450.83** | **100.0%** | **$394.29** | **Headline Rounded Target: $394 (-5.3% Implied Price Return → HOLD)** |

*Source: `KNSL_Financial_Model_2026-11-30.xlsx` (`Valuation Summary` tab); Yahoo Finance (2026-11-27).*

**Implied Valuation Multiples at $394 Target Price:** `17.7x` FY2027E Diluted Operating EPS (`$22.29`), `3.81x` FY2027E BVPS (`$103.50`), and `4.62x` Q3 2026A BVPS (`$85.25`)—down modestly from `18.7x` FY2027E P/E and `4.88x` current P/BV at `$416.04`.

---

## 2. Cost of Equity (`Ke`) Build

Following institutional CAPM standards for public P&C insurers (`WACC` tab, 100% Equity Weight / 0% Debt Weight, since senior note and credit facility interest is already expensed before Net Income):

| Component | Symbol | Value | Source / Analytical Basis |
|---|---|---:|---|
| Risk-Free Rate (10-Year U.S. Treasury, `^TNX`) | $R_f$ | **4.94%** (`4.936%`) | Live Yahoo Finance `^TNX` close on 2026-11-27 |
| Long-Run U.S. Equity Risk Premium | $ERP$ | **5.00%** | Standard Damodaran / institutional U.S. ERP `[ASSUMPTION]` |
| Raw 5-Year Monthly Equity Beta (vs. S&P 500) | $\beta_{\text{raw}}$ | **0.821** | Yahoo Finance 5Y monthly beta as of 2026-11-27 (5Y OLS = `0.759`) |
| **Blume-Adjusted Equity Beta** | $\beta$ | **0.881** | Formula: $\frac{2}{3}(0.821) + \frac{1}{3}(1.000) = 0.8807$ |
| Equity Risk Spread ($\beta \times ERP$) | $\beta \times ERP$ | **4.40%** | Live CAPM formula |
| **Cost of Equity (Primary Discount Rate)** | **$K_e$** | **9.34%** (`9.339%`) | **$K_e = R_f + \beta \times ERP = 4.936\% + 0.8807 \times 5.00\%$** |

*Memo:* Blended pre-tax cost of Kinsale's `$224.6M` corporate debt is `~5.65%` (`5.15%` Series A Notes, `6.21%` Series B Notes, `SOFR + 162.5 bps` Revolving Credit Facility; FY2025 Form 10-K, Note 11). Capital weights in the valuation discount rate sum strictly to `100.0%` (`We = 100%`, `Wd = 0%`).

---

## 3. Primary Intrinsic Valuation: Excess-Capital Equity DDM (50% Weight)

### Clean-Surplus Excess-Capital Mechanics
Unlike a generic dividend model that penalizes low-dividend compounders like Kinsale (`0.24%` cash dividend yield), an **Excess-Capital Equity DDM** measures the true economic cash flow available to common stockholders each year—whether distributed via dividends, open-market share repurchases, or retained surplus—after funding the statutory equity required to back underwriting growth at a conservative target **NWP / Stockholders' Equity capitalization ratio of `0.86x`** (Base Case; Bear `0.80x` / Bull `0.94x`, consistent with Kinsale's `0.82x` FY2025A actual and `A.M. Best "A" (Excellent)` surplus cushion). Stock-based compensation (`$21.0M` FY2026E growing to `$28.5M` FY2031E) is **strictly expensed** in GAAP Net Income and Equity Cash Flows.

All explicit 5-year cash flows (`FY2027E–FY2031E`, `t = 1..5`) and Terminal Value (`t = 5.0`) are discounted on a strict **End-of-Year (EOY)** insurer convention at `Ke = 9.34%`:

| Excess-Capital Equity DDM Schedule ($M) | FY2026E (Anchor) | FY2027E (t=1) | FY2028E (t=2) | FY2029E (t=3) | FY2030E (t=4) | FY2031E (t=5) | 5Y Sum / CAGR |
|---|---:|---:|---:|---:|---:|---:|---:|
| Net Written Premiums (NWP) | $1,633.7 | $1,764.4 | $1,896.2 | $2,038.4 | $2,192.1 | $2,357.9 | +7.6% CAGR |
| GAAP Net Income (SBC Strictly Expensed) | $508.5 | $493.7 | $550.5 | $611.2 | $669.5 | $730.3 | +7.5% CAGR |
| Required Equity (NWP / `0.86x` Target) | $1,899.7 | $2,051.6 | $2,204.9 | $2,370.3 | $2,548.9 | $2,741.7 | +7.6% CAGR |
| Less: Required Capital Retention ($-\Delta\text{Req. Eq.}$) | -$20.6 | -$152.0 | -$153.2 | -$165.4 | -$178.6 | -$192.8 | -$842.0 |
| **Excess-Capital Distributable Equity CF** | **$487.9** | **$341.7** | **$397.3** | **$445.8** | **$491.0** | **$537.4** | **$2,213.2** |
| *Implied Distributable Payout (% of GAAP NI)* | *96.0%* | *69.2%* | *72.2%* | *72.9%* | *73.3%* | *73.6%* | *72.2% Avg* |
| EOY Discount Factor ($1 / (1 + 9.34\%)^t$) | — | 0.9146 | 0.8365 | 0.7650 | 0.6997 | 0.6399 | EOY `t=1..5` |
| **PV of Distributable Equity Cash Flow** | — | **$312.5** | **$332.3** | **$341.0** | **$343.5** | **$343.9** | **$1,673.2** |

### Terminal Value, Clean-Surplus Bridge & Disclosure
In perpetuity (`t = 6`), as NWP growth moderates from `7.6%` in FY2031E to our **`g = 4.00%`** terminal rate `[ASSUMPTION]`, required capital retention steps down proportionally to $g \times \text{Required Equity}_{t=5} = 4.00\% \times \$2,741.7\text{M} = \$109.7\text{M}$, yielding a clean-surplus Terminal Year Distributable CF of:

$$\text{CF}_{t=6} = \text{NI}_{\text{FY31E}}(1 + g) - \text{Req. Equity}_{\text{FY31E}} \times g = \$730.3(1.04) - \$2,741.7(0.04) = \$649.8\text{M}$$

- **Undiscounted Perpetuity Terminal Value:** $\$649.8\text{M} / (9.339\% - 4.00\%) = \$12,171.0\text{M}$ (**Implied Terminal Exit P/E = `16.7x` FY2031E Net Income**—virtually identical to our explicit `16.5x` Exit P/E cross-check!).
- **PV of Terminal Value (EOY `t = 5.0`):** $\$12,171.0\text{M} \times 0.6399 = \$7,787.9\text{M}$ (`81.7%` of Total Implied Equity Value). *Informational Disclosure:* Terminal value exceeds the `50%–70%` mature-industrial heuristic strictly because a high-ROE (`21%–25%`), 7.5%-growth E&S compounder generates substantial perpetual franchise value beyond year 5; we do not artificially tune `Ke` or `g` and instead cross-check directly against Exit P/E (`$419.97`), Residual Income (`$372.21`), Justified P/BV (`$340.36`), and Forward P/E (`$390.00`).
- **Initial FY2026E Excess Equity Above Target:** $\$1,975.1\text{M} - \$1,899.7\text{M} = +\$75.4\text{M}$.
- **Total Implied Common Equity Value:** $\$1,673.2\text{M} + \$7,787.9\text{M} + \$75.4\text{M} = \mathbf{\$9,536.6\text{M}}$.
- **Per-Share Intrinsic Value (`22.524M` TSM Diluted Shares):** **`$423.40`** (`+1.8%` vs. `$416.04`).

### Clean-Surplus Cross-Checks (0% Weight)
1. **Exit P/E Cross-Check (`16.5x` FY31E Net Income):** Undiscounted TV = `$12,049.5M` → PV(TV) = `$7,710.7M` → Total Equity Value = `$9,459.4M` → **`$419.97/share`** (within `0.8%` of Perpetuity DDM `$423.40`!).
2. **Residual Income (Excess-Return on Equity) Model:** Starting FY2026E GAAP Equity (`$1,975.1M`) + PV(5-Year Explicit Residual Income over `Ke = 9.34%`: `$1,422.5M`) + PV(Continuing Terminal Residual Income: `$4,986.1M`) = `$8,383.7M` → **`$372.21/share`**. Notice why Residual Income sits slightly below Excess-Capital DDM (`$372.21` vs. `$423.40`): because actual projected GAAP balance sheet equity compounds faster than required `0.86x` statutory equity (`NWP/Equity` drifts from `0.83x` to `0.64x` by FY2031E as management deploys `72%` of excess capital via buybacks rather than `100%`), holding surplus cash/bonds earning `4.85%` pre-tax (`3.9%` after-tax) vs. `9.34%` `Ke`. This cleanly captures the exact capital-efficiency tension confronting Kinsale if buybacks lag surplus generation!

### 5×5 Live-Formula Sensitivity Analysis (`Ke` vs. Terminal Growth `g`)

| Cost of Equity ($K_e$) \ Terminal $g$ | **3.50%** | **3.75%** | **4.00% (Base)** | **4.25%** | **4.50%** |
|---|---:|---:|---:|---:|---:|
| **8.34%** (-100 bps) | $485.35 | $504.19 | $525.19 | $548.77 | $575.41 |
| **8.84%** (-50 bps) | $437.94 | $452.71 | $469.01 | **$487.09** | $507.25 |
| **9.34% (Base $K_e$)** | $398.69 | $410.49 | **$423.40** | $437.58 | $453.22 |
| **9.84%** (+50 bps) | $365.67 | **$375.25** | $385.64 | $396.96 | $409.35 |
| **10.34%** (+100 bps) | $337.52 | $345.39 | $353.87 | $363.06 | $373.02 |

*Source: `KNSL_Financial_Model_2026-11-30.xlsx` (`DCF!A65:F70`). Center cell (`$423.40`) matches Base Case DDM exactly; ±50 bps `Ke` / ±25 bps `g` defines our `$375.25 – $487.09` football field range.*

---

## 4. Relative Valuation: Specialty P&C Comps, Justified P/BV & Forward P/E (50% Weight)

### Specialty P&C / E&S Peer Trading Multiples (as of 2026-11-27)

| Company | Ticker | Price ($) | Mkt Cap ($M) | BVPS ($) | P/BV (x) | Trailing EPS | FY27E Fwd EPS | Fwd P/E (x) | LTM ROE (%) | Div. Yield |
|---|---|---:|---:|---:|---:|---:|---:|---:|---:|---:|
| W.R. Berkley Corp. | WRB | $79.31 | $29,465 | $24.72 | 3.21x | $4.73 | $4.85 | 16.4x | 19.3% | 0.50% |
| RLI Corp. | RLI | $71.61 | $6,569 | $18.49 | 3.87x | $4.30 | $2.77 | 25.9x | 22.1% | 1.01% |
| Palomar Holdings | PLMR | $167.57 | $4,406 | $37.47 | 4.47x | $7.97 | $11.68 | 14.3x | 23.3% | 1.07% |
| Skyward Specialty | SKWD | $64.29 | $2,855 | $28.74 | 2.24x | $4.27 | $5.61 | 11.5x | 17.1% | 0.00% |
| Markel Group | MKL | $1,986.53 | $24,294 | $1,510.84 | 1.31x | $141.02 | $120.71 | 16.5x | 9.8% | 0.00% |
| Arch Capital Group | ACGL | $110.33 | $35,915 | $68.19 | 1.62x | $12.23 | $9.98 | 11.1x | 18.7% | 0.00% |
| Chubb Limited | CB | $381.02 | $145,580 | $191.43 | 1.99x | $28.53 | $29.47 | 12.9x | 14.2% | 1.07% |
| Progressive Corp. | PGR | $239.14 | $138,151 | $59.56 | 4.02x | $19.89 | $16.03 | 14.9x | 33.2% | 0.17% |
| Selective Insurance | SIGI | $104.93 | $6,191 | $55.02 | 1.91x | $8.32 | $9.05 | 11.6x | 14.7% | 1.83% |
| **75th Percentile** | — | — | $35,915 | — | **3.87x** | — | — | **16.4x** | **22.1%** | **1.07%** |
| **9-Peer Median** | — | — | **$24,294** | — | **2.24x** | — | — | **14.3x** | **18.7%** | **0.50%** |
| **9-Peer Mean** | — | — | $43,714 | — | **2.74x** | — | — | **15.0x** | **19.2%** | **0.63%** |
| **25th Percentile** | — | — | $6,191 | — | **1.91x** | — | — | **11.6x** | **14.7%** | **0.00%** |
| **Kinsale (Model FY27E)** | **KNSL** | **$416.04** | **$9,371** | **$85.25** | **4.88x** | **$19.51** | **$22.29** | **18.7x** | **23.3%** | **0.24%** |

*Source: Yahoo Finance (2026-11-27); `Comparable Companies` tab. Note: KNSL Trailing EPS = FY2025A Op. EPS (`$19.51`); FY27E Fwd EPS = Model FY27E Op. EPS (`$22.29`); ROE = Model FY27E Op. ROE (`23.3%`).*

### Justified P/BV vs. Operating ROE Valuation (25% Weight → `$340.36`)
Across our 9 Specialty P&C peers, cross-sectional OLS regression of P/BV on ROE yields a highly intuitive relationship:

$$\text{Implied P/BV} = 0.037 + 14.083 \times \text{ROE} \quad (R^2 = 65.5\%)$$

- Applying KNSL's projected 5-year mid-cycle Operating ROE (`22.2%` average FY2027E–FY2031E, `±200 bps` band) to the Peer OLS regression implies **`3.17x` P/BV** (`2.88x–3.45x`).
- Independently, the Gordon Fundamental P/BV formula $\frac{\text{ROE} - g}{K_e - g} = \frac{22.21\% - 4.00\%}{9.34\% - 4.00\%}$ implies **`3.41x` P/BV** (`2.78x–4.18x` at `±50 bps` `Ke` and `±200 bps` ROE).
- Blending 50% Gordon / 50% Peer OLS yields **`3.29x` Justified P/BV** (`2.83x–3.81x`), which applied to FY2027E BVPS (`$103.50`) produces **`$340.36/share`** (`$292.95 – $394.56`). **Analytical Insight:** This explains why KNSL faces valuation friction at `$416.04` (`4.88x` current P/BV)—the market is extrapolating peak ~28%–30% ROE indefinitely, whereas normal equity compounding and property softening naturally moderate Operating ROE toward `21%–23%`.

### Forward P/E Trading Comps Valuation (25% Weight → `$390.00`)
Applying a **`17.5x`** Base multiple (`15.5x` Low / `19.5x` High `[ASSUMPTION]`)—a justified `+3.2x` quality premium over the `14.3x` Specialty P&C peer median (reflecting KNSL's 77%–79% combined ratio, `23%` FY27E Op. ROE, and zero-MGA tech moat)—to our FY2027E Diluted Operating EPS of **`$22.29`** yields **`$390.00/share`** (`$345.43 – $434.57`).

---

## 5. Scenario Analysis (Bear / Base / Bull) & Key Investment Debates

| Scenario | Prob. | Key Underwriting & Macro Drivers | FY27E Op. EPS | FY27E Op. ROE | FY27E / Steady CR | Implied Value ($) | Return vs. $416.04 |
|---|---:|---|---:|---:|---:|---:|---:|
| **Bear Case (Case 1)** | 25% | Commercial Property `-14%` FY27E; Casualty slows to `+1–4%`; CAY loss `61.0%`, CAT `2.8%`, PPD `-1.0%`; `g = 3.25%` | $19.69 | 20.9% | 81.2% / 85.2% | **$286.06** | **-31.3% (SELL)** |
| **Base Case (Case 2)** | 50% | Property troughs `-5%` FY27E then `+4%`; Casualty/Niche `+7–12%`; CAY `58.5%`, CAT `2.0%`, PPD `-2.5%`; `g = 4.00%` | $22.29 | 23.3% | 78.8% / 79.5% | **$394.29** | **-5.3% (HOLD)** |
| **Bull Case (Case 3)** | 25% | Property stabilizes `+2%` FY27E; Casualty/Niche surges `+12–17%`; CAY `57.0%`, CAT `1.4%`, PPD `-3.5%`; `g = 4.50%` | $24.31 | 25.1% | 77.0% / 75.5% | **$509.46** | **+22.3% (BUY)** |
| **Prob.-Weighted EV** | **100%** | `SUMPRODUCT(Probability, Implied Scenario Value)` | **$22.15** | **23.1%** | **78.9%** | **$396.03** | **-4.8%** |

*Source: `KNSL_Financial_Model_2026-11-30.xlsx` (`Scenarios` & `Valuation Summary` tabs, recalculated live in LibreOffice across Cases 1, 2, and 3).*

### What Would Change Our Rating?
- **Upgrade to BUY (`>= +15%` upside, Entry `<$345` or Target `>$480`):** (1) Evidence of Commercial Property GWP stabilization ahead of mid-2027 coupled with Casualty/Specialty re-accelerating back above `+12%` YoY; (2) sustained sub-`76%` combined ratios even with normalized CAT losses; or (3) a market pullback toward `~$335–$345` (`~3.3x` FY27E BVPS / `~15.0x` FY27E Op. EPS), offering an asymmetric entry into a best-in-class E&S compounder.
- **Downgrade to SELL (`<= -10%` downside, Price `>$440` or Target `<$375`):** (1) Broadening casualty rate softening pulling Excess & General Casualty GWP negative; (2) adverse prior-year reserve development on 2020–2024 casualty accident years (social inflation spillover beyond 2016–2019 construction defect); or (3) multiple expansion above `5.2x` P/BV without top-line re-acceleration.

---

*DRAFT — FOR INTERNAL ANALYST REVIEW ONLY (NOT INVESTMENT ADVICE).*

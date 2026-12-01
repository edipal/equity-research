# Chubb Limited (NYSE: CB) — Institutional Equity-Level Valuation Analysis

**DRAFT — FOR INTERNAL ANALYST REVIEW ONLY (NOT INVESTMENT ADVICE)**  
**Analyst:** `[ANALYST NAME — REVIEW REQUIRED]` | **Report Date:** `2026-11-30` | **Market Close As-Of:** `2026-11-27`  
**Rating:** **HOLD** | **12-Month Target Price:** **$429** (`$429.00` exact) | **Current Price:** **$381.02**  
**Implied 12M Price Return:** **+12.6%** (`+13.7%` Total Return incl. `1.13%` FY27E Div. Yield)

---

## 1. Valuation Executive Summary & Methodology Architecture

We value **Chubb Limited (`NYSE: CB`)** strictly at the **Common Equity level** discounted at the **Cost of Equity (`Ke = 8.80%`)** — explicitly rejecting industrial EV/EBITDA and corporate WACC frameworks. For global P&C and Life insurers, policyholder reserves (`$91.8B` unpaid losses, `$28.6B` unearned premiums, `$21.1B` future policy benefits at Q3 2026) and insurance float (`$88.0B`) are **core operating funding inputs** that generate underwriting profit and investment spread, not corporate financial debt. Consequently, enterprise-value multiples misclassify operating liabilities and distort intrinsic value.

Our **12-Month Target Price of $429** (`$429.00` exact) is derived from a tightly convergent **3-methodology institutional blend** — cross-checked against both a **Residual Income (Excess-Return on Tangible Equity)** model and an **Exit P/E** terminal valuation:

| Valuation Methodology | Weight | Low ($) | Base ($) | High ($) | Weighted Base ($) | Key Parameters / Basis |
|---|---:|---:|---:|---:|---:|---|
| **Excess-Capital Equity DDM (Perpetuity)** | **50%** | $383.14 | **$433.11** | $498.61 | $216.56 | `Ke = 8.80%`, `g = 3.25%`, `1.06x` NPW/TCE target, EOY `t = 1..5`; Low/High `±50bps Ke / ±25bps g` |
| **Justified P/TBV vs. ROTE Regression** | **25%** | $382.20 | **$429.12** | $484.04 | $107.28 | `2.69x` blended multiple (`50%` Gordon `3.13x` / `50%` Peer OLS `2.25x`) × FY27E TBVPS (`$159.57`) |
| **Forward P/E Trading Comps (FY27E)** | **25%** | $373.93 | **$420.67** | $467.41 | $105.17 | `12.0x / 13.5x / 15.0x` vs. `13.08x` peer median × FY27E Core Op EPS (`$31.16`) |
| *Cross-Check: Equity DDM Exit P/E* | *0%* | *$377.51* | *$410.34* | *$443.17* | *$0.00* | `12.5x` FY31E GAAP NI (`$15,173M`), discounted EOY `t = 5.0` at `Ke = 8.80%` |
| *Cross-Check: Residual Income Model* | *0%* | *$423.00* | *$459.78* | *$496.56* | *$0.00* | Anchor FY26E TCE + PV(Explicit & Terminal Excess Returns over `8.80% Ke`) |
| *Reference: 52-Week NYSE Trading Range* | *0%* | *$288.40* | *$381.02* | *$384.26* | *$0.00* | Trailing 12M market range (`yfinance`, as of `2026-11-27`) |
| **Blended 12-Month Target Price (Exact / Rounded)** | **100%** | **$380.60** | **$429.00** | **$487.17** | **$429.00 ($429)** | **Implied Price Return: `+12.6%` (`+13.7%` Total Return) → HOLD** |

*Source: Audited Equity Research Model (`CB_Financial_Model_2026-11-30.xlsx`, `Valuation Summary` tab).*

### Rating Determination (`HOLD` — Standardized Institutional Scale)
Under our standardized rating scale (**BUY `>= +15%`**, **HOLD `-10%` to `+15%`**, **SELL `<= -10%`**), our **$429** 12-month target price implies **`+12.6%`** capital appreciation (`+12.59%` exact) from the `2026-11-27` NYSE close of **`$381.02`**, placing Chubb solidly in **HOLD** territory (just `2.4` percentage points shy of a BUY rating). While Chubb's fundamental compounding trajectory is best-in-class — and our `$429` target stands **`+14.2%` above the Street consensus mean target of `$375.61`** (`23` analysts, `yfinance`) — the stock has already rallied to within `0.8%` of its 52-week high (`$384.26`, `3.00x` Q3 2026 TBVPS). Discipline dictates awaiting either a technical pullback below **`$373`** (`>= +15%` upside) or evidence that North America Commercial P&C pricing holds firmer than our conservative normalization curve.

---

## 2. Cost of Equity (`Ke`) Derivation (CAPM — 100% Equity Weight)

We build Chubb's equity discount rate strictly via CAPM (`WACC` tab):

$$\text{Cost of Equity } (K_e) = R_f + \beta \times \text{ERP} = 4.936\% + 0.773 \times 5.00\% = \mathbf{8.80\%}$$

| CAPM Component | Value | Source / Analytical Justification |
|---|---:|---|
| **Risk-Free Rate (`Rf`)** | **4.94%** (`4.936%`) | Live 10-Year U.S. Treasury yield (`^TNX`) at `2026-11-27` market close (`yfinance`). |
| **Equity Risk Premium (`ERP`)** | **5.00%** | Standard long-run institutional U.S. equity risk premium `[ASSUMPTION]`. |
| **Raw 5-Year Weekly Beta (`β_raw`)** | **0.36x** | 5-year weekly OLS regression (`CB` vs. `^GSPC`, Nov 2021–Nov 2026); `yfinance` 5Y monthly beta = `0.29x`. |
| **Blume-Adjusted Beta (`β_blume`)** | **0.57x** | Standard Bloomberg/Blume mean-reversion formula: `(2/3) × 0.360 + (1/3) × 1.0 = 0.573x`. |
| **Actuarial Tail-Risk Adjustment (`Δβ_tail`)** | **+0.20x** | `[ASSUMPTION]` Captures low-frequency catastrophe, long-tail casualty social inflation, and China/Huatai EM tail risk understated by benign-cycle backward-looking equity regressions. |
| **Adopted Fundamental Equity Beta (`β`)** | **0.77x** | `0.573 + 0.200 = 0.773x` — sits cleanly in institutional global P&C insurer beta bounds (`0.65x–0.85x`). |
| **Adopted Discount Rate (WACC / Cost of Equity `Ke`)** | **8.80%** | Applied across Excess-Capital Equity DDM, Residual Income, and Gordon Justified P/TBV (`100%` equity weight; corporate debt interest `$764M–$937M` is already expensed before Equity Cash Flow). |

*Note on Capital Structure Context:* Chubb carries `$19,086M` of total corporate debt (`20.7%` Debt-to-Total-Capitalization at Q3 2026) at a `~4.45%` average pre-tax coupon (`~3.58%` after-tax). Debt service is fully deducted inside GAAP Net Income (`Income Statement!R18`) prior to computing Distributable Equity Cash Flow, ensuring zero double-counting or WACC distortion.

---

## 3. Primary Valuation: Excess-Capital Equity DDM (50% Weight — `$433.11`)

Unlike industrial unlevered FCF, an insurer's distributable cash flow to common shareholders (dividends plus share repurchases) equals **GAAP Net Income Attributable to Chubb** (with Stock-Based Compensation strictly expensed, `$399M` FY25A / `$390M–$498M` FY26E–FY31E) **minus Required Tangible Common Equity Capital Retention** needed to back premium/reserve growth at a target AA- / A++ rating capitalization ratio, **plus non-cash after-tax purchased intangible amortization** (which reduces GAAP Net Income without consuming tangible statutory equity).

### Capitalization Anchor & Clean-Surplus Calibration
- **Target Capitalization Ratio (`NPW / TCE`):** Set at **`1.06x`** in our Base Case (`0.98x` Bear / `1.15x` Bull) — closely aligned with the classic `1:1` P&C premium-to-surplus gold standard and Chubb's actual FY2025A ratio (`1.11x`; LTM Q3 2026 `1.17x` GAAP TCE / `0.99x` ex-AOCI).
- **Initial Excess / (Deficit) Capital (`FY2026E` Anchor):** Anchor FY2026E NPW (`$57,548M`) divided by `1.06x` requires `$54,291M` of TCE versus projected FY2026E GAAP TCE of `$51,313M` (which conservatively deducts `-$8,600M` of rate-driven AOCI!), resulting in an initial anchor adjustment of **`-$2,978M`** (`-$7.72/share`). Rather than aggressively crediting AOCI pull-to-par up front, we treat this conservatively as an initial deduction.

### 5-Year Excess-Capital Distributable Equity Cash Flow Schedule (`DCF` Tab — Base Case)

| Line Item ($M, except ratios & per-share) | FY26E (Anchor) | FY27E (`t=1`) | FY28E (`t=2`) | FY29E (`t=3`) | FY30E (`t=4`) | FY31E (`t=5`) | 5Y Sum / CAGR |
|---|---:|---:|---:|---:|---:|---:|---:|
| Consolidated Net Premiums Written (NPW) | $57,548 | $61,104 | $64,909 | $68,982 | $73,345 | $78,020 | +6.3% CAGR |
| GAAP Total Revenues | $62,779 | $66,266 | $70,561 | $75,297 | $80,258 | $85,566 | +6.4% CAGR |
| **GAAP Net Income to Chubb (SBC Expensed)** | **$11,114** | **$11,581** | **$12,213** | **$13,103** | **$14,108** | **$15,173** | **+6.4% CAGR** |
| Required Tangible Common Equity (`NPW / 1.06x`) | $54,291 | $57,645 | $61,235 | $65,078 | $69,193 | $73,604 | +6.3% CAGR |
| Less: Required Capital Retention (`-ΔReq. TCE`) | -$2,553 | -$3,355 | -$3,590 | -$3,843 | -$4,116 | -$4,410 | -$19,313 |
| Plus: After-Tax Purchased Intangibles Amort. | +$231 | +$203 | +$193 | +$179 | +$168 | +$158 | +$900 |
| **Excess-Capital Distributable Equity CF** | **$8,793** | **$8,429** | **$8,816** | **$9,439** | **$10,160** | **$10,921** | **$47,764** |
| *Implied Distributable Payout (% of GAAP NI)* | *79.1%* | *72.8%* | *72.2%* | *72.0%* | *72.0%* | *72.0%* | *72.2% Avg* |
| EOY Discount Factor (`1 / (1 + 8.80%)^t`) | — | 0.9191 | 0.8448 | 0.7764 | 0.7136 | 0.6559 | EOY |
| **Present Value of Distributable Equity CF** | **—** | **$7,747** | **$7,447** | **$7,329** | **$7,250** | **$7,163** | **$36,936** |

### Terminal Value, Bridge & TV Concentration Disclosure
- **PV of 5-Year Explicit Distributable Cash Flows (`t = 1..5`):** `$36,936M`
- **Terminal Value (Perpetuity, `g = 3.25%`):** `$10,921M × (1 + 3.25%) / (8.80% - 3.25%) = $203,072M` undiscounted -> discounted strictly End-of-Year at `(1 + 8.80%)^5.0` = **`$133,178M`**
- **Initial Anchor Excess / (Deficit) TCE:** `-$2,978M`
- **Total Implied Common Equity Value:** `$36,936M + $133,178M - $2,978M =` **`$167,136M`**
- **Fully Diluted Common Shares (TSM):** **`385.90M`** (`382.08M` Oct 20 basic + `3.82M` Q3'26 dilutive SBC plans)
- **Implied Equity Value Per Share (Perpetuity Primary):** **`$433.11`** (`+13.7%` vs. `$381.02`)
- **Explicit Terminal Value Concentration Disclosure:** Terminal value represents **`79.7%`** of Total Implied Common Equity Value — above the generic `50%–70%` mature-industrial heuristic because a regulated P&C/Life insurer retains `~28%` of earnings every year during the explicit window to fund compounding float and statutory capital, back-loading equity distributions into the perpetual steady state. In full accordance with institutional guardrails, we **never artificially tune `Ke` or `g`** to clear this informational benchmark; instead, we verify its economic reasonableness via two direct cross-checks:
  1. **Implied Exit P/E Check:** Our undiscounted perpetuity Terminal Value (`$203.1B`) implies **`13.38x`** FY2031E GAAP Net Income (`$15,173M`) — virtually identical to today's `13.08x` P&C peer median NTM P/E! Applying a conservative **`12.5x`** Exit P/E cross-check yields **`$410.34/share`** (`+7.7%`).
  2. **Residual Income (Excess-Return on Tangible Equity) Cross-Check:** Starting FY26E Anchor TCE (`$51,313M`) + PV of 5-Yr Explicit Residual Income (`$28,539M`, where Chubb earns `17.8%–21.4%` Core ROTE vs. `8.80% Ke`) + PV of Continuing Terminal Residual Income (`$97,574M`) = `$177,426M` / `385.90M` = **`$459.78/share`** (`+20.7%`), confirming that Chubb's persistent `~900–1,250 bps` excess return spread over `Ke` underpins intrinsic value comfortably above `$430`.

### 5×5 Live-Formula Sensitivity Matrix (`Ke` vs. Terminal Growth `g`)

| Cost of Equity (`Ke`) \ Terminal `g` | `2.75%` | `3.00%` | **`3.25%` (Base)** | `3.50%` | `3.75%` |
|---|---:|---:|---:|---:|---:|
| **`7.80%` (`-100 bps`)** | $493.88 | $515.14 | $538.74 | $565.07 | $594.64 |
| **`8.30%` (`-50 bps`)** | $444.71 | $461.67 | $480.32 | **$498.61** | $523.73 |
| **`8.80%` (Base `Ke`)** | $403.65 | $417.56 | **$433.11** | $450.00 | $468.58 |
| **`9.30%` (`+50 bps`)** | $368.93 | **$383.14** | $393.36 | $407.18 | $422.25 |
| **`9.80%` (`+100 bps`)** | $339.21 | $349.14 | $359.86 | $371.45 | $384.02 |

*Source: Audited Model `DCF!A66:F71` (live EOY formulas; center cell `D69 = $433.11` matches `C51` to `$0.00`). Note: Low (`C70 = $383.14` at `+50bps Ke / -25bps g`) and High (`E68 = $498.61` at `-50bps Ke / +25bps g`) flow directly into the Valuation Summary & Football Field.*

---

## 4. Relative Valuation: Justified P/TBV vs. ROTE (25% Weight — `$429.12`) & Forward P/E (25% Weight — `$420.67`)

### 4.1 Justified P/TBV vs. Core Operating ROTE Regression (`Comparable Companies` Tab)
For P&C insurers, **Price-to-Tangible-Book-Value (`P/TBV`)** is structurally governed by **Return on Tangible Common Equity (`ROTE`)** relative to `Ke` and long-run growth `g`. To balance fundamental theory against live market pricing, we blend **50% Gordon Growth Justified P/TBV** with **50% Empirical Peer OLS Regression** across all 9 U.S./global P&C peers (`PGR`, `TRV`, `ALL`, `ACGL`, `WRB`, `HIG`, `CINF`, `AIG`, `MKL`):
- **Chubb Forward Sustainable Core ROTE (`FY27E–FY28E` Avg):** **`20.6%`** (`21.4%` FY27E, `19.9%` FY28E; Bear `-150 bps` = `19.1%`, Bull `+150 bps` = `22.1%`).
- **Theoretical Gordon Growth Justified P/TBV:** `(20.6% - 3.25%) / (8.80% - 3.25%) =` **`3.13x`** (`2.62x` Low at `+50bps Ke` / `3.74x` High at `-50bps Ke`).
- **Empirical Peer OLS Regression (`R² = 43.9%`):** Across all 9 peers (`P/TBV` median `2.29x` on `19.8%` median LTM ROTE), live Excel `SLOPE` (`5.49`) and `INTERCEPT` (`1.12`) imply **`2.25x`** P/TBV at Chubb's `20.6%` forward ROTE (`2.17x` Low / `2.33x` High).
- **Blended Justified P/TBV Multiple (`50% / 50%`):** **`2.69x`** (`2.40x` Low / `3.03x` High).
- **Implied Equity Value Per Share:** Applied to Chubb's **FY2027E TBVPS of `$159.57`** (which benefits from both retained earnings compounding and scheduled pull-to-par AOCI recovery):
  - **Base:** `2.69x × $159.57 =` **`$429.12`** (`+12.6%`) | **Low:** `$382.20` | **High:** `$484.04`.

### 4.2 Forward P/E Trading Comps Valuation (`Comparable Companies` Tab)
- Across our 9-peer P&C cohort, **NTM Forward P/E spans `9.43x` (`AIG`) to `20.93x` (`CINF`)**, with a **Peer Median of `13.08x`** (`75th percentile 16.35x`; `25th percentile 10.27x`). High-quality specialty/underwriting compounders trade well above median (`PGR 14.92x`, `WRB 16.35x`, `MKL 16.46x`, `TRV 13.08x`).
- Given Chubb's superior `84%–86%` combined ratio, `21%+` Core ROTE, double-digit Asian Life growth, and 33-year Dividend Aristocrat status, we apply a modest **`13.5x`** Base target multiple (`12.0x` Low / `15.0x` High — only `+0.4x` above the peer median) to our **FY2027E Core Operating Diluted EPS of `$31.16`**:
  - **Base:** `13.5x × $31.16 =` **`$420.67`** (`+10.4%`) | **Low:** `$373.93` | **High:** `$467.41`.

---

## 5. Dynamic Scenario Analysis & Probability-Weighted Value (`Case = 1 / 2 / 3`)

All three scenarios run dynamically through our 9-tab workbook via the master `Case` switch (`Scenarios!B5`), maintaining exact `0.00` Balance Sheet checks in every period:

| Scenario (`Case`) | Prob. Wt | Steady P&C CR | CAT Load | Target FI Yield | Terminal `g` | FY27E Core EPS | FY27E Core ROTE | Blended Value ($) | Return vs. `$381.02` | Implied Rating |
|---|---:|---:|---:|---:|---:|---:|---:|---:|---:|---|
| **Bear (`Case = 1`)** | 20% | 92.7% | 7.5% | 4.90% | 2.75% | $24.98 | 17.4% | **$309.21 ($309)** | **-18.9%** | SELL |
| **Base (`Case = 2`)** | **60%** | **86.8%** | **5.8%** | **5.55%** | **3.25%** | **$31.16** | **21.4%** | **$429.00 ($429)** | **+12.6%** | **HOLD** |
| **Bull (`Case = 3`)** | 20% | 82.1% | 4.5% | 6.00% | 3.75% | $36.46 | 24.8% | **$560.16 ($560)** | **+47.0%** | BUY |
| **Prob-Weighted** | **100%** | — | — | — | — | — | — | **$431.28** | **+13.2%** | **HOLD** |

- **Bear Case (`$309`, `-18.9%`):** Commercial property and casualty rates soften sharply while social inflation pushes CAY ex-CAT loss ratio to `58.5%`, CAT load rises to `7.5%`, favorable PPD drops to `-1.0%` (pushing steady-state combined ratio to `92.7%`), and Fed rate cuts compress fixed-income yield to `4.90%`. Even in this severe stress scenario, Chubb remains highly profitable (`17.4%` Core ROTE, `$24.98` FY27E Core EPS), providing strong downside valuation support around `~2.0x` FY27E TBVPS (`$156.26`).
- **Base Case (`$429`, `+12.6%`):** Gradual commercial underwriting normalization (`84.5%` FY26E -> `86.8%` FY29E–FY31E) is more than offset by `+100 bps` fixed-income reinvestment yield roll-up (`5.2%` -> `5.55%`), `10.5%` Life NPW compounding, and `~$5.1B–$6.7B`/yr share repurchases, driving `~10.9%` FY27E–FY31E Core Operating EPS CAGR and `~15.5%` TBVPS compounding.
- **Bull Case (`$560`, `+47.0%`):** Commercial pricing holds firm, benign CATs (`4.5%`) and AI-enabled expense leverage keep combined ratio at `82.1%`, higher-for-longer yields lift book yield to `6.0%`, and Asian Life/Overseas General compound at `10%–14%`, generating `$36.46` FY27E Core EPS and `24.8%` Core ROTE.

---

## 6. Target Multiples, Catalysts & Rating Upgrade / Downgrade Triggers

At our **$429** 12-Month Target Price, Chubb trades at:
- **`13.8x`** FY2027E Core Operating EPS (`$31.16`; `14.0x` FY2027E GAAP EPS `$30.68`)
- **`2.69x`** FY2027E TBVPS (`$159.57`) and **`1.90x`** FY2027E BVPS (`$225.91`)
- **`1.00%`** target dividend yield (`1.13%` at current `$381.02` on FY27E DPS `$4.29`)

### Upcoming Catalysts & Triggers
1. **Q4 / FY2026 Earnings Release (Late Jan / Early Feb 2027):** Key watchpoints are NA Commercial renewal rate vs. loss-cost trend, Q4 CAT losses, fixed-income book yield progression above `5.2%`, and FY2027 share repurchase cadence.
2. **May 2027 Annual General Meeting (Zurich):** Expected **34th consecutive annual dividend increase** (`~+6.5%` to `$4.34–$4.36/yr`) and fresh share repurchase authorization renewal.
3. **Actionable Upgrade Trigger (to BUY):** Share price pullback below **`$373`** (`>= +15%` upside to `$429`), OR sustained `<84.5%` combined ratio paired with NA Commercial NPW re-accelerating above `+4%` YoY.
4. **Actionable Downgrade Trigger (to SELL):** Rally above **`$477`** (`<= -10%` downside), OR adverse long-tail casualty reserve charges flipping net PPD unfavorable (`>0%` of NPE).

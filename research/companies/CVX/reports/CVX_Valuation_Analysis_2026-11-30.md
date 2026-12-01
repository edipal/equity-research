# CHEVRON CORPORATION (NYSE: CVX) — VALUATION ANALYSIS & FINANCIAL PROJECTIONS

> **DRAFT — FOR INTERNAL ANALYST REVIEW ONLY (NOT INVESTMENT ADVICE)**
> **Analyst:** `[ANALYST NAME — REVIEW REQUIRED]` | **Report Date:** `2026-11-30` | **Market Close:** `2026-11-27`
> **Model Reference:** `research/companies/CVX/models/CVX_Financial_Model_2026-11-30.xlsx` (`1,272` live formulas, `0` errors)

---

## 1. Executive Valuation Summary & Recommendation

| Headline Valuation Metric | Value | Basis / Source |
|---|---|---|
| **Investment Rating** | **SELL** | Standardized Scale: `BUY >= +15%` \| `HOLD -10% to +15%` \| `SELL <= -10%` |
| **12-Month Price Target (Rounded / Exact)** | **$185** ($184.76) | 50% DCF Perp + 25% FY27E EV/EBITDA + 25% FY27E P/E |
| **Current Share Price (2026-11-27 Close)** | **$212.45** | NYSE Close via `yfinance` (52W: $146.49–$236.48) |
| **Implied Price Return / Total Return** | **-12.9% / -9.6%** | Total Return includes 3.35% cash dividend yield ($7.12/sh) |
| **DCF Intrinsic Value — Perpetuity Growth** | **$192.18** (-9.5%) | WACC `8.59%`, Terminal `g = 2.00%`, EOY `t = 5.0` |
| **DCF Intrinsic Value — Exit Multiple** | **$174.96** (-17.6%) | `6.8x` FY2030E EBITDA (`$55,555M`), EOY `t = 5.0` |
| **Peer Comps — EV / FY27E EBITDA (7.25x)** | **$196.91** (-7.3%) | Range `$175.15–$218.67` (`6.5x–8.0x` on `$57,013M` EBITDA) |
| **Peer Comps — FY27E Forward P/E (13.5x)** | **$157.76** (-25.7%) | Range `$140.23–$175.28` (`12.0x–15.0x` on `$11.69` EPS) |
| **Probability-Weighted DCF (25/55/20)** | **$185.43** (-12.7%) | Bear `$64.31` / Base `$192.18` / Bull `$318.27` |

**Core Valuation Thesis:** Chevron is an elite integrated energy operator currently trading at a **peak-cycle multiple on peak-cycle commodity margins**. Following 2026's geopolitical Brent surge ($94/bbl YTD; $88.89/bbl spot) and record 98% U.S. refinery utilization, CVX trades at **$212.45/sh** ($417.5B diluted Market Cap; $443.9B EV), or **7.6x LTM EV/EBITDA** vs. **4.7x** for global peers and **5.4x** for U.S. large-cap peers. At $212.45, our DCF implies the market is capitalizing a **~$82–$84/bbl perpetual Brent crude environment**. Under disciplined mid-cycle normalization ($80/bbl FY2027E → $75/bbl FY2029E–FY2030E), Chevron's genuine structural improvements (Guyana 30% ramp, TCO FGP cash dividend inflection, $3B–$4B cost cuts, and 50% Bakken midstream reduction) elevate mid-cycle FCF to **$27B–$30B/yr**—supporting **$185/sh** blended fair value, but leaving **-12.9% downside** from current market levels.

---

## 2. Capital Structure, Diluted Share Count & Enterprise Value Bridge

All balance sheet bridge inputs are anchored strictly to Chevron's **Q3 2026 Form 10-Q (as of September 30, 2026, filed November 5, 2026)** and **FY2025 Form 10-K Note 22** for Treasury Stock Method (TSM) dilution:

| Capital Structure & EV Component | Value | Units | Source / Accounting Policy |
|---|---:|---|---|
| Current Share Price (2026-11-27 Close) | $212.45 | $/sh | NYSE Close (`yfinance`) |
| Basic Common Shares (Ex-14M Benefit Plan Trust) | 1,951.25 | M | Q3 2026 Earnings Release Att. 1 / `yfinance` |
| Unvested Share-Settled RSUs + Performance Shares | 4.67 | M | FY25 10-K Note 22 (`2.719M` RSU + `1.953M` PSU; $0 strike) |
| Net Dilutive Options (TSM: 22.164M @ $123.78 WAEP) | 9.25 | M | `22.164 * (1 - 123.78/212.45)` (FY25 10-K Note 22) |
| **Fully Diluted Shares Outstanding (TSM)** | **1,965.17** | **M** | Aligns closely with Q3'26 wtd-avg diluted (`1,962.9M`) |
| **Diluted Market Capitalization (`E`)** | **$417,501** | **$M** | `$212.45 × 1,965.17M` |
| (+) Total Gross Debt (`D`: ST $731M + LT $32,803M) | $33,534 | $M | Q3 2026 10-Q (incl. finance leases; excl. ASC 842 op. leases) |
| (+) Preferred Stock (`P`) | $0 | $M | Q3 2026 10-Q (None issued) |
| (+) Noncontrolling Interests (`NCI`) | $5,650 | $M | Q3 2026 10-Q (incl. ~$4.7B HESM pending YE26 exit) |
| (-) Unrestricted Cash & Short-Term Investments | ($12,804) | $M | Q3 2026 10-Q ($13,919M incl. restricted less $1,115M Note 3) |
| (-) Non-Operating Equity Investments | $0 | $M | **Zero Double-Counting Policy** (see below) |
| **Current Enterprise Value (`EV`)** | **$443,881** | **$M** | `Net Debt = $20,730M` (`9.6%` Net Debt Ratio; `0.4x` CFFO) |

**Zero Double-Counting Policy for Equity Affiliates ($42,265M Carrying Value):** Chevron's `Investments and Advances` ($42.3B at Q3 2026) represents operating joint ventures—primarily **Tengizchevroil (50%)**, **CPChem (50%)**, **GS Caltex (50%)**, **Angola LNG (36.4%)**, and **CPC (15%)**—whose earnings (`$3.0B` FY25A; `$4.97B` 9M'26A) and excess cash distributions (`+$2.28B` FY25A; `+$0.80B` 9M'26A) are **already fully included inside Consolidated EBIT, NOPAT, and DCF UFCF**. Deducting or adding back the $42.3B book carrying value in the EV/Equity bridge would double-count those exact cash flows; therefore, non-operating equity investments are set strictly to **$0M**.

---

## 3. Five-Year Financial Forecast Summary (Base Case: FY2026E–FY2030E)

Our Base Case transitions Dated Brent from FY2026E's geopolitical average (**$92.5/bbl**, anchoring 9M 2026A $94.0/bbl + Q4 spot ~$88.9/bbl) down to **$80.0/bbl** in FY2027E, **$76.0/bbl** in FY2028E, and **$75.0/bbl** mid-cycle in FY2029E–FY2030E, while worldwide production expands from **3,723 kboe/d** (FY2025A) to **4,520 kboe/d** (FY2030E, +3.9% CAGR) and structural cost reductions lower consolidated cash OpEx + SG&A from ~$35.4B (FY2026E) to $31.6B–$32.0B (FY2028E–FY2030E):

| Base Case Forecast ($M, except per-share/bbl) | FY2025A | FY2026E | FY2027E | FY2028E | FY2029E | FY2030E |
|---|---:|---:|---:|---:|---:|---:|
| Benchmark Brent Crude ($/bbl) `[ASSUMPTION]` | $69.1 | $92.5 | $80.0 | $76.0 | $75.0 | $75.0 |
| Worldwide Net Production (kboe/d) | 3,723 | 4,000 | 4,145 | 4,290 | 4,415 | 4,520 |
| Sales & Other Operating Revenues | $184,432 | $233,735 | $204,209 | $197,620 | $198,096 | $200,152 |
| Income from Equity Affiliates | 3,000 | 6,531 | 5,821 | 5,523 | 5,533 | 5,686 |
| **Total Revenues & Other Income** | **$189,031** | **$242,116** | **$211,230** | **$204,343** | **$204,829** | **$207,038** |
| Operating Income (EBIT — SBC Expensed) | $20,960 | $44,091 | $33,042 | $29,850 | $30,070 | $31,055 |
| DD&A | 20,132 | 24,072 | 23,971 | 24,178 | 24,347 | 24,500 |
| **GAAP EBITDA (SBC Expensed)** | **$41,092** | **$68,163** | **$57,013** | **$54,028** | **$54,417** | **$55,555** |
| *EBITDA Margin (%)* | *21.7%* | *28.1%* | *27.0%* | *26.4%* | *26.6%* | *26.8%* |
| **Net Income Attributable to CVX** | **$12,299** | **$30,132** | **$22,406** | **$20,175** | **$20,367** | **$21,102** |
| **Diluted EPS ($/sh)** | **$6.63** | **$15.29** | **$11.69** | **$10.83** | **$11.26** | **$12.02** |
| Cash Flow from Operations (CFFO) | $33,939 | $55,460 | $48,469 | $46,112 | $46,076 | $46,781 |
| Capital Expenditures | ($17,347) | ($18,000) | ($18,500) | ($18,800) | ($19,000) | ($19,200) |
| **Free Cash Flow (CFFO - CapEx)** | **$16,592** | **$37,460** | **$29,969** | **$27,312** | **$27,076** | **$27,581** |
| Cash Dividends + Share Repurchases | $24,527 | $24,831 | $26,753 | $27,481 | $28,159 | $28,807 |

*Source: Audited `CVX_Financial_Model_2026-11-30.xlsx` (`Income Statement`, `Cash Flow Statement`, `Revenue Model` tabs). Note: FY2026E reflects core operating run-rate excluding the one-time non-cash $3B–$4B special accounting charge upon expected Q4 2026 closing of the Hess Midstream LP deconsolidation (Q3 2026 10-Q Note 19).*

---

## 4. Discounted Cash Flow (DCF) Valuation

### 4.1 Gross-Capitalization WACC Build (`8.59%`)
Per institutional best practice, WACC weights are calculated strictly on **Gross Capitalization (`E + D + P`)** excluding NCI (which is deducted in the equity bridge):

| WACC Component | Value | Basis / Source |
|---|---:|---|
| Risk-Free Rate (`Rf` — 10Y US Treasury `^TNX`) | **4.94%** | `yfinance` close `4.936%` on 2026-11-27 |
| Equity Beta (Through-Cycle Adjusted Supermajor) | **0.80x** | Normalized supermajor cycle beta `[ASSUMPTION]` (raw 5Y `0.45x` distorted by 2022 energy/tech inverse correlation) |
| Equity Risk Premium (`ERP`) | **5.00%** | Damodaran / Kroll institutional U.S. ERP `[ASSUMPTION]` |
| **Cost of Equity (`Ke = Rf + Beta × ERP`)** | **8.94%** | CAPM Cost of Equity |
| Pre-Tax Cost of Debt (`Kd` — `AA-`/`Aa2` Marginal Yield) | **5.55%** | 10Y UST `4.94%` + ~61 bps credit spread (FY25 Note 20 notes `4.8%–5.7%`) `[ASSUMPTION]` |
| Marginal Tax Rate (`t` — Debt Tax Shield) | **24.00%** | 21% U.S. Federal + ~3% state/blended marginal shield `[ASSUMPTION]` |
| **After-Tax Cost of Debt (`Kd × (1 - t)`)** | **4.22%** | Tax-adjusted cost of debt |
| Equity Weight (`E / (E+D+P)`) / Debt Weight (`D / (E+D+P)`) | **92.57% / 7.43%** | `$417,501M` Equity / `$33,534M` Gross Debt (`$0` Pref; Sum = `100.00%`) |
| **Weighted Average Cost of Capital (`WACC`)** | **8.59%** | `92.57% × 8.94% + 7.43% × 4.22%` (`WACC!C30`) |

### 4.2 Explicit 5-Year UFCF & Terminal Value Breakdown (EOY Discounting, `t = 1..5`)

| DCF Cash Flow Schedule ($M) | FY2026E | FY2027E | FY2028E | FY2029E | FY2030E |
|---|---:|---:|---:|---:|---:|
| Operating Income (EBIT — SBC Expensed) | $44,091 | $33,042 | $29,850 | $30,070 | $31,055 |
| Less: Cash Taxes on EBIT | (12,566) | (9,582) | (8,657) | (8,720) | (9,006) |
| **NOPAT** | **$31,525** | **$23,460** | **$21,194** | **$21,350** | **$22,049** |
| Plus: DD&A | 24,072 | 23,971 | 24,178 | 24,347 | 24,500 |
| Plus: Equity Affiliate Cash Distribution Adj. | 1,100 | 1,200 | 900 | 600 | 400 |
| Less: Capital Expenditures | (18,000) | (18,500) | (18,800) | (19,000) | (19,200) |
| Plus/(Less): Change in Operating Working Capital | (1,929) | 1,274 | 141 | (121) | (122) |
| **Unlevered Free Cash Flow (UFCF)** | **$36,768** | **$31,404** | **$27,613** | **$27,175** | **$27,627** |
| Discount Factor (`1 / (1 + 8.59%)^t`, EOY) | 0.9209 | 0.8481 | 0.7810 | 0.7192 | 0.6623 |
| **Present Value of Explicit UFCF** | **$33,860** | **$26,633** | **$21,565** | **$19,545** | **$18,298** |

| Enterprise-to-Equity Value Bridge ($M, except per-share) | Perpetuity Growth (`g = 2.00%`) | Exit Multiple (`6.8x` FY30E EBITDA) |
|---|---:|---:|
| PV of Explicit 5-Year UFCF (`FY2026E–FY2030E`) | $119,901 | $119,901 |
| Undiscounted Terminal Value (`FY2030E`) | $427,764 | $377,774 |
| **PV of Terminal Value (`EOY t = 5.0`)** | **$283,318** | **$250,208** |
| **Implied Enterprise Value (`EV`)** | **$403,219** | **$370,109** |
| *Terminal Value % of EV (Diagnostic)* | *70.3%* | *67.6%* |
| *Cross-Check (Implied Exit EV/EBITDA / Implied g)* | *7.70x* | *1.17%* |
| Less: Total Gross Debt (`Q3 2026A`) | ($33,534) | ($33,534) |
| Less: Preferred Stock / Noncontrolling Interests (`Q3 2026A`) | ($5,650) | ($5,650) |
| Plus: Unrestricted Cash & ST Investments (`Q3 2026A`) | $12,804 | $12,804 |
| Plus: Non-Operating Equity Investments (Zero Double-Count) | $0 | $0 |
| **Implied Equity Value** | **$376,839** | **$343,729** |
| Fully Diluted Shares Outstanding (`TSM`) | 1,965.17M | 1,965.17M |
| **Implied Intrinsic Share Price (`$/sh`)** | **$192.18** | **$174.96** |
| Implied Upside / (Downside) vs. `$212.45` | **-9.5%** | **-17.6%** |

**Diagnostic Disclosure on Terminal Value Concentration (`70.3%`):** Perpetuity TV accounts for `70.3%` of implied EV—just 30 bps above the standard `50%–70%` mature-company diagnostic benchmark—reflecting Chevron's multi-decade reserve life (`10.6B BOE` proved reserves; 20–40 year Guyana, TCO, Gorgon, and Gulf of America asset lives) and heavy ongoing reinvestment ($18B–$19B/yr CapEx). In strict accordance with valuation discipline, we **do not** manipulate WACC or `g` to force TV% below 70%; instead, we cross-check directly against Exit Multiple DCF (`67.6%` TV/EV → `$174.96/sh`) and Peer Trading Comps (`$157.76–$196.91/sh`), all of which converge tightly around **$175–$197/sh**.

---

## 5. Five-by-Five Live DCF Sensitivity Matrices

### 5.1 Perpetuity Growth Sensitivity: Implied Share Price (`WACC` vs. `Terminal g`)

| WACC \ Terminal `g` | 1.50% | 1.75% | **2.00% (Base)** | 2.25% | 2.50% |
|---|---:|---:|---:|---:|---:|
| **7.59%** (-100 bps) | $213.68 | $221.37 | $229.75 | $238.91 | $248.98 |
| **8.09%** (-50 bps) | $196.15 | $202.50 | $209.36 | $216.81 | $224.94 |
| **8.59% (Base)** | **$181.07** | **$186.41** | **$192.18** | **$198.40** | **$205.13** |
| **9.09%** (+50 bps) | $167.97 | $172.52 | $177.41 | $182.65 | $188.30 |
| **9.59%** (+100 bps) | $156.49 | $160.41 | $164.60 | $169.07 | $173.86 |

### 5.2 Exit Multiple Sensitivity: Implied Share Price (`WACC` vs. `Exit EV/EBITDA`)

| WACC \ Exit Multiple | 5.8x | 6.3x | **6.8x (Base)** | 7.3x | 7.8x |
|---|---:|---:|---:|---:|---:|
| **7.59%** (-100 bps) | $163.48 | $173.28 | $183.07 | $192.87 | $202.66 |
| **8.09%** (-50 bps) | $159.78 | $169.36 | $178.94 | $188.53 | $198.11 |
| **8.59% (Base)** | **$156.20** | **$165.58** | **$174.96** | **$184.33** | **$193.71** |
| **9.09%** (+50 bps) | $152.74 | $161.91 | $171.09 | $180.26 | $189.43 |
| **9.59%** (+100 bps) | $149.40 | $158.37 | $167.33 | $176.30 | $185.27 |

*Source: `CVX_Financial_Model_2026-11-30.xlsx` (`DCF` tab live `SUMPRODUCT` matrices; center cells `D47 = $192.18` and `D56 = $174.96` tie identically to `C40` and `E40` with `$0.0000` check error).*

---

## 6. Relative Valuation (Peer Comps) & Football Field Reconciliation

Applying institutional relative multiples anchored between U.S. supermajor/large-cap E&P peers (`XOM 8.8x`, `COP 5.9x`, `EOG 5.0x`, `OXY 4.9x` LTM EV/EBITDA; `XOM 12.8x`, `COP 11.9x` Fwd P/E) and European integrated majors (`SHEL 4.6x`, `TTE 4.5x`, `BP 3.3x`) to Chevron's normalized **FY2027E** mid-cycle earnings (`EBITDA $57,013M`; `Diluted EPS $11.69`):

| Valuation Methodology | Low ($/sh) | Base ($/sh) | High ($/sh) | Weight | Weighted Base | Range Rationale |
|---|---:|---:|---:|---:|---:|---|
| **DCF — Perpetuity Growth (WACC 8.59%, g 2.0%)** | $172.52 | **$192.18** | $216.81 | **50%** | $96.09 | ±50 bps WACC & ±25 bps g (`DCF` Table 1) |
| DCF — Exit Multiple (6.8x FY30E EBITDA) | $161.91 | $174.96 | $188.53 | 0% | $0.00 | Cross-check only (0% weight to avoid DCF double-count) |
| **Trading Comps — EV / FY27E EBITDA (6.5x–8.0x)** | $175.15 | **$196.91** | $218.67 | **25%** | $49.23 | `7.25x` Base (discount to XOM `8.8x`; premium to EU `4.5x`) |
| **Trading Comps — FY27E Fwd P/E (12.0x–15.0x)** | $140.23 | **$157.76** | $175.28 | **25%** | $39.44 | `13.5x` Base (slight premium to CVX `12.9x`/XOM `12.8x` Fwd) |
| 52-Week Trading Range (Reference) | $146.49 | $212.45 | $236.48 | 0% | $0.00 | Market context (`yfinance` 252-day range) |
| Wall Street Consensus Mean Target (Reference) | $185.00 | $241.63 | $275.00 | 0% | $0.00 | External street reference (`yfinance` mean `$241.63`) |
| **Blended 12-Month Target Price** | **$165.11** | **$184.76** | **$206.89** | **100%** | **$184.76** | **Headline Rounded Target: `$185/sh` (-12.9%)** |

---

## 7. Bear / Base / Bull Scenario Analysis & Rating Triggers

| Scenario (`Case` Switch) | Prob. | Mid-Cycle Brent | FY30E Prod (kboe/d) | FY30E EBITDA ($M) | FY30E EPS | FY30E FCF ($M) | DCF Value ($/sh) | vs. $212.45 |
|---|---:|---:|---:|---:|---:|---:|---:|---:|
| **Bear Case (`Case = 1`)** | 25% | $60.0/bbl | 4,120 | $27,480 | $0.68 | $8,675 | **$64.31** | -69.7% |
| **Base Case (`Case = 2`)** | 55% | $75.0/bbl | 4,520 | $55,555 | $12.02 | $27,581 | **$192.18** | -9.5% |
| **Bull Case (`Case = 3`)** | 20% | $88.0/bbl | 4,800 | $79,625 | $22.80 | $43,503 | **$318.27** | +49.8% |
| **Probability-Weighted Expected DCF** | **100%** | **$73.85/bbl** | **4,476** | — | — | — | **$185.43** | **-12.7%** |

### What Would Make Us Upgrade to HOLD or BUY (Disconfirming Triggers)
1. **Structurally Tighter Crude Floor (>$85/bbl Sustained):** Persistent OPEC+ cohesion, faster-than-expected U.S. shale decline rates, or prolonged Middle East supply loss anchoring long-dated Brent futures >$85/bbl would pull intrinsic value toward our **$318 Bull Case**.
2. **Pullback to Mid-Cycle Entry Valuation (<$165/sh):** A 20%–25% valuation reset toward ~$160/sh (~6.0x mid-cycle EBITDA, ~4.4% dividend yield) would create an attractive **BUY** entry point into Chevron's superior Guyana/TCO/Permian FCF engine.
3. **Accelerated Volume & Cost Upside:** Faster Stabroek debottlenecking beyond 1.7M gross b/d, seamless Venezuela JV doubling (+$7B program) under durable U.S. licensing, and cost reductions exceeding $4B+.

---

*DISCLAIMER: DRAFT — FOR INTERNAL ANALYST REVIEW ONLY (NOT INVESTMENT ADVICE).*

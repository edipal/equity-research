**DRAFT — FOR INTERNAL ANALYST REVIEW ONLY (NOT INVESTMENT ADVICE)**

# VALUATION ANALYSIS: Ball Corporation (NYSE: BALL)

**Report Date:** 2026-11-30 | **Valuation As-Of Date (Market Close):** 2026-11-27  
**Prepared for Review By:** `[ANALYST NAME — REVIEW REQUIRED]`  
**Model File:** `research/companies/BALL/models/BALL_Financial_Model_2026-11-30.xlsx`

---

## Executive Valuation Summary

We initiate coverage on **Ball Corporation (`NYSE: BALL`)** with a **Hold** rating and a **12-Month Price Target of \$73.50** (raw blended intrinsic/relative value: **\$73.52**), implying **+9.6% price upside** (and **+10.8% total return** including the \$0.80/share / 1.2% annual dividend yield) from the November 27, 2026 closing price of **\$67.05**.

| Headline Metric | Value | Source / Methodology |
|---|---|---|
| **Standardized Investment Rating** | **Hold** | `-10.0%` to `+15.0%` expected 12-month price return band (`Buy >= +15%`, `Sell <= -10%`) |
| **Current Share Price (2026-11-27 Close)** | **\$67.05** | NYSE closing price via `yfinance`; 52-Week Range: **\$46.65 – \$69.58** |
| **12-Month Price Target (Rounded / Raw)** | **\$73.50** (\$73.52 raw) | Blended 50% DCF Perpetuity / 25% DCF Exit Multiple / 25% Global Rigid Packaging Comps |
| **Implied 12M Price Return / Total Return** | **+9.6% / +10.8%** | `(\$73.50 / \$67.05 - 1)` + `1.2%` dividend yield (\$0.80 annualized) |
| **TSM Diluted Shares Outstanding** | **262.33M** | 260.29M Basic (Q3 26 10-Q cover, Oct 30, 2026) + 1.11M RSUs + 0.93M ITM Options TSM |
| **Diluted Market Capitalization** | **\$17,589M** (\$17.59B) | `\$67.05 × 262.33M` diluted shares |
| **Current Enterprise Value (EV)** | **\$24,221M** (\$24.22B) | Market Cap \$17,589M + Gross Debt \$7,284M + NCI \$20M − Cash \$410M − Equity Affiliates \$262M |
| **Current Valuation Multiples** | **11.56x LTM EV/Adj. EBITDA** | 1.60x LTM EV/Rev; 14.18x FY2027E Comp. EPS (\$4.73); 10.25x FY2027E EV/Adj. EBITDA |
| **WACC / Base Terminal `g` / Base Exit Multiple** | **8.24% / 2.50% / 10.0x** | Gross-Cap WACC (`^TNX` 4.94% Rf, Blume Beta 0.953, ERP 5.00%, Ba1/BB+ Kd 6.20%); EOY discounting |

**Why Hold?** Ball's fundamental transformation into a pure-play global aluminum packaging champion post-Aerospace is working: Q3 2026 global aluminum shipments grew +4.7% YoY, 9M 2026 Comparable Operating Earnings rose +6.4% YoY to \$1,271 million despite Millersburg start-up costs, the \$475 million non-cash U.K. pension buy-out permanently de-risked legacy liabilities, and normalized FCF (\$1.0B–\$1.7B/year FY26E–FY30E) powers a compounding buyback flywheel. However, at **\$67.05** (+43.7% above its 52-week low of \$46.65 and just 3.6% below its \$69.58 52-week high), the market already prices BALL at **11.56x LTM Adjusted EBITDA**—a full **3.0x premium** to the 10-peer global rigid packaging median (8.57x) and **2.4x above Crown Holdings (`CCK`, 9.16x)**. With 10-year Treasuries at 4.94% anchoring WACC at 8.24% and near-term working-capital drag from aluminum tariff pass-throughs, risk/reward is balanced at current levels. We would look to become constructive on pullbacks toward the low-\$60s or on accelerating North American conversion margin inflection.

---

## 1. WACC Build (Gross-Capitalization Methodology)

Following institutional gross-capitalization standards (`E + D + P`, excluding Noncontrolling Interests from WACC and deducting NCI explicitly in the Equity Bridge, and excluding ASC 842 operating lease liabilities from Gross Debt since lease rent is expensed in UFCF), we derive a Base Case **WACC of 8.24%**:

| WACC Component | Value | Source / Calculation |
|---|---:|---|
| Risk-Free Rate (`Rf`) — 10Y U.S. Treasury (`^TNX`) | **4.94%** (4.936%) | `yfinance` `^TNX` closing yield as of 2026-11-27 |
| Raw 5-Year Monthly Equity Beta (`BALL` vs. `^GSPC`) | **0.929x** | 60-month OLS monthly return regression ending Nov 2026 |
| Blume-Adjusted Equity Beta (`2/3 × Raw + 1/3 × 1.0`) | **0.953x** | Matches `yfinance` reported Beta (`0.95x`) |
| Equity Risk Premium (`ERP`) | **5.00%** | Institutional long-term U.S. ERP `[ASSUMPTION]` |
| **CAPM Cost of Equity (`Ke = Rf + Beta × ERP`)** | **9.70%** | `4.936% + 0.953 × 5.00% = 9.70%` |
| Pre-Tax Marginal Cost of Debt (`Kd`) | **6.20%** | Ba1/BB+ marginal 10Y USD yield (+126 bps vs. 10Y UST; aligned with 5.50%–6.00% 2029/2033 notes) `[ASSUMPTION]` |
| Marginal Corporate Tax Rate (`t`) | **24.00%** | 21% U.S. federal statutory + ~3% state/blended marginal shield `[ASSUMPTION]` |
| **After-Tax Cost of Debt (`Kd × (1 - t)`)** | **4.71%** | `6.20% × (1 - 24.00%) = 4.71%` |
| Diluted Equity Market Cap (`E`) | **\$17,589M** | **70.72%** Gross-Cap Weight (`$67.05 × 262.33M` shares) |
| Total Carrying Gross Debt (`D`) | **\$7,284M** | **29.28%** Gross-Cap Weight (Q3 2026 BS: \$895M ST + \$6,389M LT) |
| Preferred Stock (`P`) | **\$0M** | **0.00%** Gross-Cap Weight (Weight Sum Check = **100.00%**) |
| **Blended Weighted Average Cost of Capital (WACC)** | **8.24%** | `(70.72% × 9.70%) + (29.28% × 4.71%) = 8.24%` |

*Source: `BALL_Financial_Model_2026-11-30.xlsx` (`WACC` tab); Q3 2026 Form 10-Q Note 15; `yfinance` close 2026-11-27.*

---

## 2. Discounted Cash Flow (DCF) Valuation — Base Case

Our 5-year explicit DCF (`FY2026E–FY2030E`) links live to our integrated 3-statement model (`Income Statement`, `Cash Flow Statement`, `Balance Sheet`) and single workbook-wide `Scenarios!Case` selector. Key institutional guardrails:
- **SBC Strictly Expensed:** Stock-based compensation (\$32M–\$40M/yr) remains fully expensed inside GAAP EBIT and NOPAT with **zero SBC add-back** in UFCF.
- **FY2026E Non-Cash UK Pension Settlement Adjustment:** FY2026E GAAP EBIT (\$994M) includes the one-time, completely non-cash \$475M Q3 2026 U.K. pension buy-out settlement (an AOCI reclassification with zero cash outflow). We add back that \$475M non-cash settlement before computing unlevered cash taxes so FY2026E UFCF accurately reflects cash operating economics (`$1,186M`), with `$0` adjustment in FY2027E–FY2030E.
- **Strict End-of-Year (EOY) Discounting:** Explicit UFCFs are discounted at `t = 1.0, 2.0, 3.0, 4.0, 5.0` and both Perpetuity Growth TV and Exit Multiple TV are discounted strictly at `t = 5.0` (`(1 + WACC)^5.0`).

### 5-Year Base Case Unlevered Free Cash Flow (UFCF) Build (\$M)

| Line Item (\$M) | FY2026E | FY2027E | FY2028E | FY2029E | FY2030E |
|---|---:|---:|---:|---:|---:|
| Consolidated Net Sales | \$15,496 | \$15,649 | \$16,223 | \$16,818 | \$17,421 |
| GAAP Operating Income (EBIT — SBC Expensed) | \$994 | \$1,665 | \$1,834 | \$1,973 | \$2,137 |
| Plus: Non-Cash UK Pension Buy-Out Settlement | \$475 | \$0 | \$0 | \$0 | \$0 |
| **Cash Operating EBIT** | **\$1,469** | **\$1,665** | **\$1,834** | **\$1,973** | **\$2,137** |
| Effective Cash Tax Rate (%) | 21.5% | 22.0% | 22.0% | 22.0% | 22.0% |
| **NOPAT (Zero SBC Add-Back)** | **\$1,153** | **\$1,299** | **\$1,431** | **\$1,539** | **\$1,667** |
| Plus: Depreciation & Amortization | \$646 | \$673 | \$694 | \$715 | \$735 |
| Less: Capital Expenditures | \$(620) | \$(642) | \$(633) | \$(622) | \$(610) |
| Less: Change in Net Working Capital (+ Source / − Use) | \$7 | \$50 | \$85 | \$51 | \$14 |
| **Unlevered Free Cash Flow (UFCF)** | **\$1,186** | **\$1,380** | **\$1,577** | **\$1,683** | **\$1,807** |
| EOY Discount Factor (`WACC = 8.24%`, `t = 1..5`) | 0.9239 | 0.8535 | 0.7885 | 0.7285 | 0.6730 |
| **Present Value of Explicit UFCF** | **\$1,096** | **\$1,178** | **\$1,244** | **\$1,226** | **\$1,216** |
| *Memo: GAAP EBITDA (Exit Multiple Anchor)* | *\$1,640* | *\$2,338* | *\$2,528* | *\$2,688* | *\$2,872* |

*Source: `BALL_Financial_Model_2026-11-30.xlsx` (`DCF` tab). All forward projections `[ASSUMPTION]`.*

### Dual Terminal Value & Complete Enterprise-to-Equity Bridge

| Valuation Bridge Component (\$M, except per-share) | Perpetuity Growth (`g = 2.50%`) | Exit Multiple (`10.0x FY30E EBITDA`) |
|---|---:|---:|
| PV of Explicit 5-Year UFCF (`FY2026E–FY2030E`) | \$5,959 | \$5,959 |
| Undiscounted Terminal Value (`FY2030E`) | \$32,262 | \$28,720 |
| **PV of Terminal Value (EOY `t = 5.0`)** | **\$21,714** | **\$19,332** |
| **Implied Enterprise Value (EV)** | **\$27,673** | **\$25,291** |
| *Terminal Value % of Enterprise Value (Diagnostic)* | *78.5%* | *76.4%* |
| Less: Total Gross Debt (Q3 2026 BS Carrying; excl. Operating Leases) | \$(7,284) | \$(7,284) |
| Less: Preferred Stock (\$0) & Noncontrolling Interests (ORG 20% Benepack) | \$(20) | \$(20) |
| Plus: Cash & Cash Equivalents (Q3 2026 BS) | \$410 | \$410 |
| Plus: Equity Method Investments (Q3 2026 Note 13 Affiliates) | \$262 | \$262 |
| **Implied Equity Value** | **\$21,041** | **\$18,659** |
| Divided by: TSM Fully Diluted Shares (M) | 262.33 | 262.33 |
| **Implied Intrinsic Share Price** | **\$80.21** | **\$71.13** |
| **Implied Upside / (Downside) vs. \$67.05** | **+19.6%** | **+6.1%** |
| *Cross-Check: Implied Exit Multiple / Implied Terminal `g`* | *11.2x FY30E EBITDA* | *1.83% Perpetual `g`* |

**Terminal Value Concentration Disclosure:** Present Value of Terminal Value represents **78.5%** of EV under Perpetuity Growth (and **76.4%** under Exit Multiple), modestly above the 50%–70% mature-company diagnostic benchmark flagged by `validate_dcf.py`. We explicitly retain our fundamental WACC (`8.24%`) and terminal growth (`2.50%`) assumptions rather than tuning parameters to clear the warning: the elevated TV share economically reflects (i) elevated near-term FY2026E–FY2027E growth CapEx (\$620M–\$642M/yr for Millersburg, Baruth, and Uttar Pradesh plants), (ii) the multi-decade useful life and recurring cash-flow durability of global aluminum can plants, and (iii) an explicit 5-year projection horizon. Cross-checking against Exit Multiple DCF (\$71.13) and Trading Comps (\$62.54) prevents terminal-value over-reliance in our blended target.

---

## 3. Two-Way Live DCF Sensitivity Matrices

Both 5×5 matrices use live, horizon-independent Excel `SUMPRODUCT` formulas (zero What-If Data Tables), with center cells matching Base DCF outputs to the exact penny:

### Table A: Perpetuity Growth DCF — WACC vs. Terminal Growth Rate (`g`) (Implied Share Price, \$)

| WACC \ Terminal `g` | 1.50% | 2.00% | **2.50% (Base)** | 3.00% | 3.50% |
|---|---:|---:|---:|---:|---:|
| **7.24%** (`-100 bps`) | \$83.95 | \$92.60 | \$103.09 | \$116.04 | \$132.46 |
| **7.74%** (`-50 bps`) | \$74.92 | \$82.06 | \$90.55 | **\$100.84** *(High)* | \$113.56 |
| **8.24% (Base)** | \$67.24 | \$73.20 | **[\$80.21]** | \$88.55 | \$98.65 |
| **8.74%** (`+50 bps`) | \$60.62 | **\$65.67** *(Low)* | \$71.52 | \$78.40 | \$86.59 |
| **9.24%** (`+100 bps`) | \$54.86 | \$59.18 | \$64.13 | \$69.88 | \$76.63 |

### Table B: Exit Multiple DCF — WACC vs. Terminal Exit EV/EBITDA Multiple (Implied Share Price, \$)

| WACC \ Exit Multiple | 9.0x | 9.5x | **10.0x (Base)** | 10.5x | 11.0x |
|---|---:|---:|---:|---:|---:|
| **7.24%** (`-100 bps`) | \$67.56 | \$71.42 | \$75.28 | \$79.14 | \$83.00 |
| **7.74%** (`-50 bps`) | \$65.64 | \$69.41 | \$73.18 | **\$76.95** *(High)* | \$80.72 |
| **8.24% (Base)** | \$63.76 | \$67.44 | **[\$71.13]** | \$74.81 | \$78.50 |
| **8.74%** (`+50 bps`) | \$61.93 | **\$65.53** *(Low)* | \$69.13 | \$72.73 | \$76.33 |
| **9.24%** (`+100 bps`) | \$60.15 | \$63.67 | \$67.19 | \$70.71 | \$74.23 |

*Source: `BALL_Financial_Model_2026-11-30.xlsx` (`DCF` tab rows 43–57; live `SUMPRODUCT` formulas verified via LibreOffice recalculation).*

---

## 4. Comparable Company Analysis (Global Rigid Packaging Peers)

We benchmark Ball against **10 active publicly traded global rigid packaging and container peers** (live `yfinance` market data as of 2026-11-27 close; `SEE` / Sealed Air excluded following delisting/acquisition; `AMCR` reflects post-Berry Global scale; `SW` reflects Smurfit WestRock):

| Company | Ticker | Price (\$) | Mkt Cap (\$M) | EV (\$M) | LTM Rev (\$M) | LTM EBITDA (\$M) | EBITDA Mgn | EV/Rev (LTM) | EV/EBITDA (LTM) | Fwd P/E (NTM) |
|---|---|---:|---:|---:|---:|---:|---:|---:|---:|---:|
| Crown Holdings, Inc. | `CCK` | \$125.27 | \$13,405 | \$18,833 | \$13,765 | \$2,110 | 15.3% | 1.37x | 8.93x | 13.65x |
| Ardagh Metal Packaging | `AMBP` | \$4.57 | \$2,699 | \$6,803 | \$6,257 | \$780 | 12.5% | 1.09x | 8.72x | 15.62x |
| Amcor plc | `AMCR` | \$45.56 | \$20,968 | \$35,870 | \$23,890 | \$3,473 | 14.5% | 1.50x | 10.33x | 10.90x |
| Silgan Holdings Inc. | `SLGN` | \$42.63 | \$4,449 | \$8,672 | \$6,713 | \$982 | 14.6% | 1.29x | 8.83x | 10.40x |
| Graphic Packaging | `GPK` | \$11.90 | \$3,572 | \$8,767 | \$8,639 | \$1,042 | 12.1% | 1.01x | 8.41x | 12.61x |
| Sonoco Products Co. | `SON` | \$49.09 | \$4,805 | \$9,232 | \$7,371 | \$1,216 | 16.5% | 1.25x | 7.59x | 8.42x |
| O-I Glass, Inc. | `OI` | \$4.97 | \$740 | \$5,280 | \$6,330 | \$801 | 12.7% | 0.83x | 6.59x | 5.86x |
| Packaging Corp. of America | `PKG` | \$251.23 | \$22,511 | \$26,233 | \$9,823 | \$2,079 | 21.2% | 2.67x | 12.62x | 17.60x |
| International Paper Co. | `IP` | \$34.29 | \$18,107 | \$27,644 | \$24,178 | \$3,974 | 16.4% | 1.14x | 6.96x | 12.43x |
| Smurfit WestRock plc | `SW` | \$43.59 | \$22,827 | \$36,153 | \$31,484 | \$4,502 | 14.3% | 1.15x | 8.03x | 13.51x |
| **Maximum** | | | | | | | **21.2%** | **2.67x** | **12.62x** | **17.60x** |
| **75th Percentile** | | | | | | | **16.2%** | **1.35x** | **8.90x** | **13.62x** |
| **Median (10-Peer Benchmark)** | | | | | | | **14.6%** | **1.20x** | **8.57x** | **12.52x** |
| **25th Percentile** | | | | | | | **13.1%** | **1.10x** | **7.70x** | **10.53x** |
| **Minimum** | | | | | | | **12.1%** | **0.83x** | **6.59x** | **5.86x** |
| **Ball Corporation (Subject)** | **`BALL`** | **\$67.05** | **\$17,589** | **\$24,221** | **\$15,135** | **\$2,096** | **13.8%** | **1.60x** | **11.56x** | **14.18x** |

*Source: `BALL_Financial_Model_2026-11-30.xlsx` (`Comparable Companies` tab); `yfinance` live market close 2026-11-27. Peer EV computed via formula `Market Cap + Total Debt - Cash`.*

**Multiple Selection & Implied Comps Valuation:** Applying a **9.0x – 9.75x – 10.5x** EV/EBITDA multiple range to BALL's **FY2027E Adjusted EBITDA of \$2,363 million** yields an implied share price range of **\$55.79 – \$62.54 – \$69.30**. Our **9.75x Base multiple** represents a justified **+1.18x premium** over the 10-peer median (8.57x) and **+0.82x premium** over Crown Holdings (`CCK`, 8.93x formula EV/EBITDA) to reward Ball's #1 global beverage can scale, pure-play aluminum ESG profile (zero plastics or cyclical transit packaging dilution), and superior buyback capital return—while staying disciplined below `AMCR` (10.33x) and `PKG` (12.62x, 21.2% EBITDA margin). As a secondary cross-check (0% weight), applying **13.5x–16.5x** (15.0x Base) to FY2027E Comparable Diluted EPS (\$4.73) implies **\$63.90 – \$71.01 – \$78.11/share**.

---

## 5. Valuation Reconciliation & Scenario Analysis

### Blended 12-Month Target Price Derivation (50% / 25% / 25%)

| Valuation Methodology | Low (\$ / sh) | Base (\$ / sh) | High (\$ / sh) | Weight | Weighted Base | Implied EV / FY27E EBITDA |
|---|---:|---:|---:|---:|---:|---:|
| **DCF — Perpetuity Growth (`8.24%` WACC, `2.50%` `g`, EOY)** | \$65.67 | \$80.21 | \$100.84 | **50%** | \$40.10 | 11.7x |
| **DCF — Exit Multiple (`10.0x` FY30E EBITDA, EOY)** | \$65.53 | \$71.13 | \$76.95 | **25%** | \$17.78 | 10.7x |
| **Global Rigid Packaging Comps (`9.0x–10.5x` FY27E EBITDA)** | \$55.79 | \$62.54 | \$69.30 | **25%** | \$15.64 | 9.8x |
| **Blended 12-Month Valuation (Weighted Average)** | **\$63.16** | **\$73.52** | **\$86.98** | **100%** | **\$73.52** | **11.0x** |
| **Rounded 12-Month Price Target** | | **\$73.50** | | | **+9.6%** | **Rating: HOLD** |
| *Memo Cross-Check: Forward P/E (`13.5x–16.5x` FY27E Comp EPS)* | *\$63.90* | *\$71.01* | *\$78.11* | *0%* | *\$0.00* | *N/A* |
| *Memo Cross-Check: 52-Week Trading Range* | *\$46.65* | *\$67.05* | *\$69.58* | *0%* | *\$0.00* | *N/A* |

*Source: `BALL_Financial_Model_2026-11-30.xlsx` (`Valuation Summary` tab).*

### Bear / Base / Bull Probability-Weighted Scenario Cross-Check

| Scenario | Probability | FY25A–30E Rev CAGR | FY30E Adj. EBITDA Mgn | Blended Implied Value | Implied Return vs. \$67.05 | Weighted Contrib. |
|---|---:|---:|---:|---:|---:|---:|
| **Bear Case (`Case = 1`)** — Tariff Volume Drag & 9.0x Exit | 25% | 3.15% | 14.60% | **\$41.89** | -37.5% | \$10.47 |
| **Base Case (`Case = 2`)** — Pure-Play Compounding & Buybacks | 55% | 5.77% | 16.60% | **\$73.52** | +9.7% | \$40.44 |
| **Bull Case (`Case = 3`)** — Substrate Shift & EM Ramp (11.0x) | 20% | 7.52% | 17.70% | **\$100.60** | +50.0% | \$20.12 |
| **Probability-Weighted Expected Value** | **100%** | **5.46%** | **16.32%** | **\$71.03** | **+5.9%** | **\$71.03** |

*Arithmetic check: `(0.25 × \$41.89) + (0.55 × \$73.52) + (0.20 × \$100.60) = \$10.47 + \$40.44 + \$20.12 = \$71.03`, confirming our \$73.50 rounded target and **Hold** stance.*

---

## 6. Key Catalysts & Valuation Risks (Next 12–18 Months)

### Upcoming Catalysts
1. **Q4 & FY2026 Earnings Release (Early February 2027):** Confirmation of Q4 seasonal working-capital unwind (`> \$900M` FY2026E FCF), delivery of `>= \$800M` FY2026 shareholder returns, `10%+` FY2026 Comparable EPS growth, and initial FY2027E volume/CapEx guidance.
2. **March 2027 Refinancing of \$623M 1.50% EUR Senior Notes:** Execution spread and EUR vs. USD funding mix will set medium-term interest-cost trajectory.
3. **Millersburg, Oregon Ramp & BPNCA Margin Inflection (H1 2027):** Elimination of \$106M 9M 2026 plant start-up/operating drag under new BPNCA President Carey Causey should restore North American segment margins toward 11.5%–12.0%.
4. **Benepack Europe Synergy Realization & Baruth / Uttar Pradesh Milestones (2027):** Proof of EVA-accretive returns on EMEA expansion under Scott Vail.

### Asymmetric Upside / Downside Triggers
- **Upgrade to Buy (`>= +15%` upside):** Share price pullback below **\$63.00** without fundamental deterioration, OR faster-than-modeled BPNCA/EMEA volume growth (`> 4%`) driving FY2027E Adjusted EBITDA above \$2.50B.
- **Downgrade to Sell (`<= -10%` downside):** U.S. aluminum tariff pass-through causing >2% North American beverage can volume contraction, renewed working-capital/factoring stress, or multiple compression toward Crown (`CCK`, ~9.0x) without offsetting EBITDA growth.

---
*DRAFT — FOR INTERNAL ANALYST REVIEW ONLY (NOT INVESTMENT ADVICE). Prepared for review by `[ANALYST NAME — REVIEW REQUIRED]`.*

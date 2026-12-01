DRAFT — FOR INTERNAL ANALYST REVIEW ONLY (NOT INVESTMENT ADVICE)

# VALUATION ANALYSIS: Cardinal Health, Inc. (NYSE: CAH)

**Report Date:** `2026-11-30` | **Valuation / Market Close As-Of Date:** `2026-11-27`  
**Prepared for Review By:** `[ANALYST NAME — REVIEW REQUIRED]`  
**Financial Model Reference:** `research/companies/CAH/models/CAH_Financial_Model_2026-11-30.xlsx`

---

## 1. Headline Investment Rating & Valuation Snapshot

We initiate coverage on **Cardinal Health, Inc. (`NYSE: CAH`)** with a **`HOLD`** rating and a **12-Month Price Target of `$282.00`** (`$282.49` exact blended formula), implying **`-0.3%`** price return (**`+0.4%`** total return including the `$2.06/sh` / `0.73%` indicated dividend yield) from the November 27, 2026 closing price of **`$282.86`**. Under our standardized institutional rating thresholds (`Buy >= +15.0%`, `Hold -10.0% to +15.0%`, `Sell <= -10.0%`), Cardinal Health's shares are fairly valued following a **+57.5%** rally off their 52-week low (`$179.64`) to within `1.2%` of their 52-week high (`$286.29`).

| Headline Metric | Value | Basis / Primary Source |
|---|---:|---|
| **Investment Rating** | **HOLD** | Standardized scale (`-10.0%` to `+15.0%` 12M expected price return) |
| **Current Share Price (`2026-11-27` Close)** | **$282.86** | `yfinance` closing price (`2026-11-27`); 52W Range: `$179.64 – $286.29` |
| **12-Month Target Price (Rounded / Raw)** | **$282.00** (`$282.49`) | Weighted: 40% DCF Perp., 20% DCF Exit, 25% Trading Comps, 15% SOTP |
| **Implied 12M Price Return / Total Return** | **-0.3% / +0.4%** | Includes `0.73%` dividend yield (`$2.06/sh`; Dividend Aristocrat) |
| **Fully Diluted Shares (TSM)** | **233.44M** | `231.14M` Basic (`Q1 FY27 10-Q`) + `1.10M` RSUs + `1.20M` PSUs (`FY26 10-K Note 14`) |
| **Diluted Market Capitalization** | **$66,029.9M** (`$66.03B`) | `$282.86 × 233.44M` diluted shares |
| **Total Gross Financial Debt (`Q1 FY27A`)** | **$8,815.0M** | `Q1 FY27 10-Q`: `$1,886M` ST/Current + `$6,929M` LT Obligations |
| **Cash & Equivalents (`Q1 FY27A`)** | **$5,264.0M** | `Q1 FY27 10-Q` Balance Sheet as of Sept 30, 2026 |
| **Non-Controlling Interest (`Q1 FY27A`)** | **$159.0M** | `Q1 FY27 10-Q` Balance Sheet (`ION` minority equity; Preferred = `$0M`) |
| **Current Financial Enterprise Value (EV)** | **$69,739.9M** (`$69.74B`) | `Market Cap + Gross Debt + Pref + NCI - Cash - Eq. Investments` |
| **WACC / Base Terminal Growth (`g`)** | **7.73% / 2.50%** | Gross-cap CAPM WACC (`Rf 4.936%`, `ERP 4.75%`, `Beta 0.68`, `Kd_AT 4.46%`) |
| **Bear / Base / Bull Blended Values** | **$178.18 / $282.49 / $394.51** | Probability-Weighted Expected Value (20/60/20): **$284.03** (`+0.4%`) |

*Source: Cardinal Health FY2026 Form 10-K (2026-08-11), Q1 FY2027 Form 10-Q (2026-11-05), yfinance (2026-11-27), internal draft model (`CAH_Financial_Model_2026-11-30.xlsx`).*

---

## 2. Discounted Cash Flow (DCF) Analysis

### A. Gross-Capitalization WACC Build (`7.73%`)

We compute WACC strictly on a **3-tranche gross capitalization basis (`E + D + P`, never Net Debt)**, excluding Non-Controlling Interest from WACC and deducting NCI explicitly in the enterprise-to-equity bridge (`WACC` tab):

| WACC Component | Symbol | Value | Methodology & Primary Source |
|---|---|---:|---|
| Risk-Free Rate (10-Year US Treasury) | `Rf` | **4.936%** | `yfinance ^TNX` closing yield as of `2026-11-27` |
| Equity Risk Premium (US Institutional) | `ERP` | **4.75%** | `[ASSUMPTION]` Damodaran / Kroll long-term implied U.S. ERP |
| Raw 5-Year Monthly Beta | `Beta_Raw` | **0.521** | `yfinance` 5Y monthly beta as of `2026-11-27` |
| Applied Equity Beta (Blume-Adjusted) | `Beta` | **0.68** | Live formula: `0.67 × 0.521 + 0.33 × 1.00 = 0.679` |
| **Cost of Equity (CAPM)** | **`Ke`** | **8.16%** | `4.936% + 0.679 × 4.75% = 8.162%` |
| Pre-Tax Marginal Cost of Debt | `Kd_Pre` | **5.65%** | `[ASSUMPTION]` 10Y Treasury + ~71 bps BBB/Baa2 spread (2035 5.15%, 2054 5.75% notes) |
| Marginal U.S. Federal Statutory Tax Rate | `Tax_M` | **21.00%** | `FY2026 Form 10-K`, Note 8 |
| **After-Tax Cost of Debt** | **`Kd_AT`** | **4.46%** | `5.65% × (1 - 21.0%) = 4.464%` |
| Cost of Preferred Stock | `Kp` | **0.00%** | `$0M` Preferred Stock issued (`Q1 FY27 10-Q`) |
| Gross Equity Weight (`E / (E+D+P)`) | `We` | **88.22%** | `$66,029.9M / $74,844.9M` |
| Gross Debt Weight (`D / (E+D+P)`) | `Wd` | **11.78%** | `$8,815.0M / $74,844.9M` (Preferred Weight = `0.00%`; Sum = `100.00%`) |
| **Weighted Average Cost of Capital** | **`WACC`** | **7.73%** | `(88.22% × 8.16%) + (11.78% × 4.46%) = 7.726%` |

### B. 5-Year Normalized Operating UFCF Forecast (`FY2027E–FY2031E`)

Our explicit forecast anchors directly to Cardinal Health's raised FY2027 guidance (`$12.80–$13.00` Non-GAAP EPS; our Base FY2027E Non-GAAP EPS = **`$12.94`**) and incorporates the CVS Health renewal through June 2032. **Stock-Based Compensation (Corporate RSUs/PSUs + Specialty Alliance Units) is strictly expensed** inside GAAP EBIT and UFCF (never added back). All forward projections are tagged `[ASSUMPTION]`:

| Operating UFCF Line Item ($M) | FY2027E | FY2028E | FY2029E | FY2030E | FY2031E | 5-Year Total |
|---|---:|---:|---:|---:|---:|---:|
| Revenue | $268,357 | $282,503 | $296,252 | $309,474 | $322,105 | $1,478,690 |
| **GAAP Operating Earnings (EBIT; SBC Expensed)** | **$3,107** | **$3,594** | **$4,070** | **$4,543** | **$4,980** | **$20,294** |
| *GAAP EBIT Margin %* | *1.16%* | *1.27%* | *1.37%* | *1.47%* | *1.55%* | *1.36% avg* |
| Less: Unlevered Cash Taxes (Active GAAP Rate) | ($621) | ($737) | ($834) | ($954) | ($1,046) | ($4,192) |
| **NOPAT** | **$2,485** | **$2,857** | **$3,235** | **$3,589** | **$3,934** | **$16,101** |
| Plus: Depreciation & Amortization (D&A) | $1,027 | $1,032 | $1,036 | $1,039 | $1,041 | $5,176 |
| *Memo: GAAP EBITDA (EBIT + D&A)* | *$4,134* | *$4,626* | *$5,106* | *$5,583* | *$6,021* | *$25,470* |
| Less: Capital Expenditures (CapEx) | ($698) | ($706) | ($741) | ($743) | ($773) | ($3,660) |
| Plus: Operating Working Capital Float (Excl. Opioid) | $466 | $365 | $346 | $321 | $298 | $1,797 |
| **Normalized Operating UFCF (Excl. Opioid)** | **$3,281.0** | **$3,548.3** | **$3,877.5** | **$4,207.3** | **$4,500.4** | **$19,414.5** |
| Mid-Year Discount Period (`t - 0.5`) | 0.5 | 1.5 | 2.5 | 3.5 | 4.5 | — |
| Mid-Year Discount Factor (`WACC = 7.73%`) | 0.9635 | 0.8944 | 0.8302 | 0.7707 | 0.7154 | — |
| **Present Value of Explicit Operating UFCF** | **$3,161.2** | **$3,173.6** | **$3,219.3** | **$3,242.6** | **$3,219.4** | **$16,016.1** |

*Source: Internal draft financial model (`CAH_Financial_Model_2026-11-30.xlsx`, `DCF` tab). All forecast figures `[ASSUMPTION]`.*

### C. Zero-Double-Counting Opioid & Specialty Alliance Bridge + Terminal Value Disclosure

A critical modeling trap in Cardinal Health is double-counting its **$3.9 billion** remaining opioid settlement accrual (`Q1 FY2027 Form 10-Q`) or projecting finite opioid settlements into perpetuity. We resolve this cleanly:
1. **Zero Opioid Double-Counting:** Annual NOSA opioid cash payments (`-$385M` FY27E, `-$340M/yr` FY28E–FY38E) flow through our 3-statement GAAP Cash Flow Statement and reduce Balance Sheet liabilities, but are **excluded from DCF Operating UFCF** so FY2031E terminal UFCF (`$4,500.4M`) represents clean, sustainable perpetuity operating cash flow. We then deduct the **Present Value of all remaining opioid payments through 2038 (`$2,748.2M`**, computed live via `$197M/(1+Kd)^0.5 + PV(5.65%, 11, -$336.36)/(1+Kd)^1`) **exactly once** in the DCF Implied Equity Bridge.
2. **Vested Liability-Classified Specialty Alliance Units (`$1,277.0M`):** Per FY2026 Form 10-K Note 9, physician rollover units representing the ~24% minority stake in **The Specialty Alliance** (GI Alliance + Solaris Health) are liability-classified under ASC 718 at a recurring Level 3 fair value of **`$1,277.0M`**. We deduct this equity-like claim cleanly in the DCF bridge alongside Balance Sheet NCI (`$159.0M`), while continuing to expense ongoing unvested unit amortization (`$250M` tapering to `$95M`) inside GAAP EBIT.
3. **Terminal Value Concentration Disclosure (`79.8%` of EV):** Under our un-tuned Base Case (`WACC = 7.73%`, `g = 2.50%`), **PV of Perpetuity Terminal Value (`$63,148.0M`, discounted consistently at mid-year `t = 4.5`)** represents **`79.8%`** of Implied Operating EV (`$79,164.1M`) — above the `50%–70%` mature-company diagnostic benchmark. Rather than artificially inflating WACC or lowering `g` to clear an informational warning, we retain our fundamental inputs and note the economic driver: Cardinal Health's explicit FY27E–FY31E GAAP EBIT is temporarily burdened by front-loaded acquisition intangible amortization (`$530M` tapering to `$410M`) and Specialty Alliance vesting (`$250M` tapering to `$95M`), causing normalized UFCF to compound at `+8.2%` annually through FY31E before stabilizing. We cross-check rigorously against **Exit Multiple TV (`13.5x` FY31E GAAP EBITDA, discounted strictly at EOY `t = 5.0`)**, which implies **`$275.49/sh`** (implied perpetuity `g = 2.07%`; Perpetuity TV implies a `14.7x` FY31E GAAP EBITDA exit multiple).

| DCF Valuation Bridge ($M except per-share) | Perpetuity Growth (`g = 2.50%`, Mid-Year `t=4.5`) | Exit Multiple (`13.5x`, Strict EOY `t=5.0`) |
|---|---:|---:|
| PV of Explicit 5-Year Operating UFCFs (`FY27E–FY31E`) | $16,016.1 | $16,016.1 |
| PV of Terminal Value | $63,148.0 | $56,029.2 |
| **Implied Operating Enterprise Value (EV)** | **$79,164.1** | **$72,045.3** |
| *Terminal Value % of Operating EV* | *79.8%* | *77.8%* |
| Less: Total Gross Financial Debt (`Q1 FY27A`) | ($8,815.0) | ($8,815.0) |
| Less: Preferred Stock (`$0M`) & Non-Controlling Interest (`$159M`) | ($159.0) | ($159.0) |
| Less: PV of Remaining Opioid Settlements (Zero Double-Count) | ($2,748.2) | ($2,748.2) |
| Less: Vested Liability-Classified Specialty Alliance Units (`Note 9`) | ($1,277.0) | ($1,277.0) |
| Plus: Cash & Cash Equivalents (`Q1 FY27A`) | $5,264.0 | $5,264.0 |
| **Implied Equity Value Attributable to CAH Common** | **$71,428.9** | **$64,310.2** |
| Fully Diluted Shares Outstanding (TSM, M) | 233.44 | 233.44 |
| **Implied Share Price ($/sh)** | **$305.99** | **$275.49** |
| *Implied Upside / (Downside) vs. `$282.86`* | *+8.2%* | *-2.6%* |

### D. Centered 5×5 Live DCF Sensitivity Matrix (`WACC × Terminal Growth g`)

| WACC \ Terminal `g` | `1.50%` | `2.00%` | **`2.50%`** | `3.00%` | `3.50%` |
|---|---:|---:|---:|---:|---:|
| **`6.73%`** (`-100 bps`) | $316.46 | $347.54 | $385.97 | $434.71 | $498.57 |
| **`7.23%`** (`-50 bps`) | $285.94 | $311.17 | $341.74 | **$379.55** | $427.50 |
| **`7.73%` (Base WACC)** | $260.32 | $281.16 | **`$305.99`** | $336.07 | $373.26 |
| **`8.23%`** (`+50 bps`) | $238.53 | **$255.98** | $276.48 | $300.91 | $330.51 |
| **`8.73%`** (`+100 bps`) | $219.75 | $234.55 | $251.72 | $271.90 | $295.93 |

*Center cell (`$305.99`) matches live DCF Perpetuity output to `$0.00`. DCF ±50 bps Low/Base/High range: **`$255.98 – $305.99 – $379.55`**. Exit Multiple ±1.0x / ±50 bps range: **`$251.84 – $275.49 – $300.15`**.*

---

## 3. Comparable Company Analysis (8 Active Listed Peers)

We benchmark Cardinal Health against **8 active listed pharmaceutical distribution and medical-surgical supply peers** (`yfinance` as of `2026-11-27`; note `PDCO` and `OMI` are delisted/taken private):

| Company | Ticker | Price ($) | Mkt Cap ($M) | EV ($M) | LTM Rev ($M) | Gross Margin | EBITDA Margin | EV / Rev | EV / EBITDA (LTM) | Forward P/E |
|---|---|---:|---:|---:|---:|---:|---:|---:|---:|---:|
| McKesson Corp. | `MCK` | $1,075.66 | $124,192 | $131,804 | $418,794 | 3.6% | 1.7% | 0.3x | 18.1x | 20.5x |
| Cencora, Inc. | `COR` | $354.34 | $67,459 | $76,234 | $337,403 | 3.8% | 1.7% | 0.2x | 13.3x | 16.3x |
| Medline Inc. | `MDLN` | $41.19 | $54,210 | $52,803 | $30,683 | 27.6% | 8.8% | 1.7x | 19.6x | 26.7x |
| Henry Schein, Inc. | `HSIC` | $89.25 | $9,866 | $15,145 | $13,727 | 31.1% | 8.0% | 1.1x | 13.8x | 14.9x |
| Becton, Dickinson & Co. | `BDX` | $219.36 | $59,469 | $75,618 | $19,462 | 47.0% | 28.0% | 3.9x | 13.9x | 15.4x |
| Baxter International | `BAX` | $26.79 | $13,860 | $20,665 | $11,613 | 37.9% | 15.8% | 1.8x | 11.3x | 13.1x |
| Solventum Corp. | `SOLV` | $87.30 | $14,837 | $19,656 | $8,162 | 55.6% | 12.3% | 2.4x | 19.6x | 11.6x |
| CVS Health Corp. | `CVS` | $82.61 | $105,697 | $166,299 | $418,160 | 12.6% | 4.1% | 0.4x | 9.6x | 9.5x |
| **Cardinal Health (Model)** | **`CAH`** | **$282.86** | **$66,030** | **$69,740** | **$257,752** | **3.9%** | **1.4%*** | **0.3x** | **19.0x*** | **21.9x**† |
| **Peer Maximum** | — | — | — | — | — | 55.6% | 28.0% | 3.9x | 19.6x | 26.7x |
| **Peer 75th Percentile** | — | — | — | — | — | 40.2% | 13.2% | 1.9x | 18.4x | 17.4x |
| **Peer Median (All 8)** | — | — | — | — | — | **29.4%** | **8.4%** | **1.4x** | **13.8x** | **15.1x** |
| **Peer 25th Percentile** | — | — | — | — | — | 10.4% | 3.5% | 0.4x | 12.8x | 12.7x |
| **Peer Minimum** | — | — | — | — | — | 3.6% | 1.7% | 0.2x | 9.6x | 9.5x |
| **Big-3 Pharma Avg (`MCK`, `COR`)** | — | — | — | — | — | **3.7%** | **1.7%** | **0.3x** | **15.7x** | **18.4x** |

*Source: yfinance as of 2026-11-27 close; CAH from `CAH_Financial_Model_2026-11-30.xlsx`. \*CAH LTM GAAP EBITDA ($3,668M) yields 19.0x LTM GAAP EV/EBITDA (16.9x FY27E GAAP EBITDA of $4,134M; yfinance LTM adjusted EV/EBITDA = 15.7x). †CAH P / FY27E Non-GAAP Diluted EPS ($12.94).*

- **Relative Valuation Takeaway:** At `21.9x` FY2027E Non-GAAP EPS (`$12.94`) and `16.9x` FY2027E GAAP EBITDA (`$4,134M`), CAH now trades at a **+19% P/E premium** to the Big-3 Pharma average (`18.4x`: MCK `20.5x`, COR `16.3x`) and a **+7% EV/EBITDA premium** to Big-3 peers (`15.7x`). Applying the Big-3 Pharma EV/EBITDA band (`12.8x / 15.7x / 18.4x` to FY27E GAAP EBITDA of `$4,134M` less financial Net Debt & NCI — opioid liabilities are symmetrically embedded in Big-3 peer EVs) yields **`$210.59 / $261.65 / $310.58`**. Applying the Big-3 Forward P/E band (`16.3x COR / 18.4x Big-3 Avg / 20.5x MCK` to FY27E Non-GAAP EPS of `$12.94`) yields **`$210.91 / $238.14 / $265.38`**. Blending 50/50 produces our **Trading Comps range of `$210.75 – $249.90 – $287.98`**.

---

## 4. Sum-of-the-Parts (SOTP) Valuation Cross-Check

Because Cardinal Health combines three distinct risk/growth profiles, we cross-check consolidated multiples against a 3-segment SOTP (`Valuation Summary` tab):

| Segment / Adjustment | FY27E Rev ($M) | FY27E Seg. Profit ($M) | Low Mult | Base Mult | High Mult | Base EV ($M) | Anchor / Peer Justification |
|---|---:|---:|---:|---:|---:|---:|---|
| **Pharma & Specialty Solutions** | $247,749 | $3,097 | 16.5x | 18.0x | 19.5x | $55,743 | Big-3 oligopoly + Specialty Alliance MSOs (`MCK ~19x / COR ~15x EBIT`) |
| **GMPD (Medical Products & Dist.)** | $13,037 | $211 | 12.0x | 14.0x | 16.0x | $2,957 | Turnaround medical supply asset (discount to `MDLN`, near `BAX`/`HSIC`) |
| **Other (NPHS, at-Home, OptiFreight)** | $7,673 | $840 | 20.0x | 22.0x | 24.0x | $18,484 | `+18.8%` FY27E profit growth, `10.95%` margin theranostics/home-health jewels |
| Unallocated Corporate / Spec. Unit Drag | $0 | ($298) | 12.0x | 11.0x | 10.0x | ($3,272) | Capitalized restructuring (`$85M`) + Specialty Alliance unit comp (`$213M`) |
| **Total SOTP Enterprise Value** | **$268,459** | **$3,851** | — | **19.2x** | — | **$73,912** | Low EV `$66,867M` / High EV `$80,956M` |
| Net Bridge Adjustments (Debt, NCI, Opioid PV, Spec Units, Cash) | — | — | — | — | — | ($7,735) | Identical zero-double-count bridge from DCF |
| **SOTP Implied Equity Value / Price** | — | — | **$253.31** | **$283.49** | **$313.67** | **$66,177** | **Base `$283.49/sh` (`+0.2%` vs. `$282.86`)** |

---

## 5. Multi-Methodology Reconciliation, Scenarios & Football Field

We weight our four standalone methodologies **40% DCF Perpetuity / 20% DCF Exit Multiple / 25% Trading Comps / 15% SOTP** (`0%` weight to 52-week range reference; Precedent M&A excluded as control take-out of a $66B Fortune 15 distributor is not an active thesis catalyst):

| Valuation Methodology | Low ($/sh) | Base ($/sh) | High ($/sh) | Weight | Weighted Base | vs. `$282.86` |
|---|---:|---:|---:|---:|---:|---:|
| **DCF — Perpetuity Growth (`g = 2.50%`)** | $255.98 | $305.99 | $379.55 | 40% | $122.40 | +8.2% |
| **DCF — Exit Multiple (`13.5x` EOY `t=5.0`)** | $251.84 | $275.49 | $300.15 | 20% | $55.10 | -2.6% |
| **Trading Comparables (50% EV/EBITDA + 50% P/E)** | $210.75 | $249.90 | $287.98 | 25% | $62.47 | -11.7% |
| **Sum-of-the-Parts (3-Segment SOTP)** | $253.31 | $283.49 | $313.67 | 15% | $42.52 | +0.2% |
| *52-Week Trading Range (Reference Only)* | *$179.64* | *$282.86* | *$286.29* | *0%* | *$0.00* | *0.0%* |
| **Blended 12-Month Price Target** | **$243.44** | **$282.49** | **$330.89** | **100%** | **$282.49** | **-0.1%** |
| **Rounded 12-Month Target Price (`HOLD`)** | — | **$282.00** | — | — | **$282.00** | **-0.3%** |

### Scenario Probability-Weighted Cross-Check (Verified Across Case 1 / 2 / 3 in LibreOffice)

| Scenario | Probability | FY26–31E Rev CAGR | FY31E GAAP EBIT Margin | DCF Perp. ($/sh) | Blended Value ($/sh) | Weighted Contribution | Key Scenario Triggers `[ASSUMPTION]` |
|---|---:|---:|---:|---:|---:|---:|---|
| **Bear Case (Case 1)** | 20% | 2.82% | 1.01% | $153.07 | **$178.18** | $35.64 | GLP-1/IRA margin squeeze, GMPD stalls ~1.3%, MSO integration drag, `g = 2.0%` |
| **Base Case (Case 2)** | 60% | 4.85% | 1.55% | $305.99 | **$282.49** | $169.49 | Raised FY27 guidance met (`$12.94` Non-GAAP EPS), CVS locked to FY32, `g = 2.5%` |
| **Bull Case (Case 3)** | 20% | 6.33% | 1.92% | $487.87 | **$394.51** | $78.90 | Specialty MSO & NPHS theranostics boom, GMPD >3.5% margin, `g = 3.0%` |
| **Probability-Weighted EV** | **100%** | — | — | — | — | **$284.03** | **Aligns within `$1.54` (`+0.5%`) of Base Blended Target (`$282.49`)** |

---

## 6. Key Catalysts & Risks to Price Target

### Upcoming Catalysts (Next 6–18 Months)
1. **Definitive CVS Health Agreement Execution (`Q2–Q3 FY2027`):** Conversion of the October 1, 2026 binding LOI into final multi-year contracts through June 30, 2032, confirming fee/margin stability.
2. **AdaptHealth Diabetes Health Closing (`Feb 2027 / Q3 FY2027`):** Expected closure of the `$235M` acquisition (following Oregon Health Authority review), scaling `at-Home Solutions` above `$5.0B` annualized revenue.
3. **Q2 & Q3 FY2027 Earnings Prints (`Feb & May 2027`):** Proof points on GMPD sequential recovery from Q1's `$33M` toward the `$200M–$220M` FY2027 target, plus Solaris Health full-year anniversary accretion.
4. **Indianapolis Robotics Distribution Center Launch (`CY2027`):** Operational ramp of Cardinal Health's flagship automated distribution facility supporting long-term SG&A leverage.
5. **NPHS Theranostics CDMO Milestones & Specialty Alliance Call Window (`FY2027–Jan 2028`):** New FDA radioligand therapy approvals driving NPHS high-margin dispensing growth and approaching January 2028 call window on the remaining 27% GI Alliance / 24% Specialty Alliance minority equity.

### Key Upside & Downside Risks to Our `$282.00` Target
- **Upside Risks (Could Drive Upgrade to `BUY`):** Faster-than-modeled NPHS theranostics/radiopharma profit surge (>20% CAGR), GMPD structural margin breakthrough above `3.0%`, or broader multiple expansion toward McKesson's `20.5x+` Forward P/E / `18.1x` EV/EBITDA.
- **Downside Risks (Could Trigger `SELL`):** Adverse resolution of the **`$1.56B` IRS tax NOPA disputes** (FY2015–FY2020 captive insurance NOL & Patient Recovery), additional MSO goodwill impairments following FY2026's `$184M` Navista/ION write-down, harsher IRA Part B MSO reimbursement pressure in 2028, or working capital DPO compression.

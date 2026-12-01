DRAFT — FOR INTERNAL ANALYST REVIEW ONLY (NOT INVESTMENT ADVICE)

# VALUATION ANALYSIS: Charles River Laboratories International, Inc. (NYSE: CRL)

**Report Date:** November 30, 2026 | **Valuation Date (Market Close):** November 27, 2026  
**Prepared for Review By:** [ANALYST NAME — REVIEW REQUIRED]  
**Model Reference:** `research/companies/CRL/models/CRL_Financial_Model_2026-11-30.xlsx` (1,344 Live Formulas | 0 Errors | `validate_dcf.py` PASS)

---

## Executive Valuation Summary

| Headline Metric | Value | Notes / Source |
|---|---:|---|
| **Investment Rating** | **SELL** | Standardized Scale: Buy >= +15%, Hold -10% to +15%, Sell <= -10% |
| **Current Share Price (2026-11-27 Close)** | **$337.39** | NYSE Close 2026-11-27 (`yfinance`); 52W Range: $146.20 – $379.63 |
| **12-Month Target Price (Rounded)** | **$227.00** | Raw Blended: $227.40 (50% DCF PGR / 25% DCF Exit / 25% Comps) |
| **Implied 12-Month Return** | **-32.7%** | $227.00 / $337.39 - 1 |
| **Diluted Shares (TSM)** | **48.845M** | 47.917M Basic (Q3'26 10-Q) + 0.704M RSUs + 0.224M ITM Options |
| **Diluted Market Capitalization** | **$16,479.8M** | $337.39 × 48.845M |
| **Total Gross Financial Debt & Finance Leases** | **$2,446.6M** | Q3 2026A BS Carrying ($3.1M curr + $2,443.5M LT; ex-Op Leases) |
| **Total Noncontrolling Interests (NCI)** | **$48.3M** | Q3 2026A BS: $43.2M Redeemable NCI + $5.1M Permanent NCI |
| **Less: Unrestricted Cash & Equivalents** | **$(200.4)M** | Q3 2026A BS Cash (excludes $21.6M restricted cash; VC inv $0 bridge) |
| **Current Enterprise Value (EV)** | **$18,774.2M** | MCap $16,479.8M + Debt $2,446.6M + NCI $48.3M - Cash $200.4M |

We initiate coverage on **Charles River Laboratories International, Inc. (NYSE: CRL)** with a **SELL** rating and a **12-month Price Target of $227.00** (-32.7% implied downside vs. the November 27, 2026 close of $337.39). Our call reflects disciplined valuation realism rather than skepticism over the company's operational turnaround. Management's execution under CEO Birgit Girshick, CFO Glenn Coleman, and the Elliott-refreshed Board has been genuinely impressive: divesting loss-making CDMO/Cell Solutions and non-core European Discovery assets lifted Q3 2026 Non-GAAP operating margins +330 bps YoY to 23.0% (Manufacturing Solutions hit 38.6%), DSA net book-to-bill exceeded 1.0x for four straight quarters (1.09x in Q3 2026), and vertically integrating K.F. (Cambodia) Ltd. de-risked NHP supply.

However, equity valuation is a function of price paid relative to intrinsic cash-flow generation. After rallying **+130.8%** from its May 19, 2026 trough ($146.20) and **+89.4%** over the past 12 months, CRL now trades at **29.5x FY2026E Non-GAAP EPS ($11.45)**, **26.7x FY2027E Non-GAAP EPS ($12.63)**, and **18.6x FY2027E GAAP EBITDA ($1,008.3M)**—a steep premium to pure-play CRO peers (IQV 17.6x, LH 15.6x, DGX 14.7x) despite a **4.936% 10-Year Treasury yield** (`^TNX`) that drives a **10.27% Gross-Cap WACC**. Even when we credit CRL with hitting nearly all of its September 2026 Investor Day targets (5.9% 2027E–2030E revenue CAGR, 23.6% FY2030E Non-GAAP operating margin, and $890M FY2030E Levered FCF), intrinsic value on a strictly SBC-expensed basis stands far below $337.39.

---

## 1. Cost of Capital (Gross-Cap WACC Build)

We construct WACC strictly on a **Gross-Capitalization basis (`E + D + P = 100%`)**, excluding Noncontrolling Interests from parent WACC (deducting total NCI of $48.3M explicitly in the Enterprise-to-Equity bridge).

| WACC Component | Value | Source / Methodology |
|---|---:|---|
| Risk-Free Rate (`Rf`) | **4.936%** | 10-Year US Treasury Yield (`^TNX`) Close 2026-11-27 (`yfinance`) |
| Raw 5-Year Monthly Equity Beta | 1.3425x | 59-Month OLS Regression CRL vs. `^GSPC` (Nov 2021–Nov 2026; `yf` 1.338x) |
| Blume-Adjusted Equity Beta | **1.2283x** | `(2/3) × 1.3425 + (1/3) × 1.00` (institutional mean-reversion adjustment) |
| Equity Risk Premium (`ERP`) | **5.00%** | `[ASSUMPTION]` Institutional long-run US ERP |
| **Cost of Equity (`Ke`)** | **11.08%** | `4.936% + 1.2283 × 5.00% = 11.078%` |
| Pre-Tax Marginal Cost of Debt (`Kd`) | **6.40%** | Q3 2026 10-Q Note 10 Senior Notes YTMs (5.8%–6.2%) + SOFR Revolver (~Ba2/BB+ +146 bps) |
| Marginal Corporate Tax Rate | **25.00%** | `[ASSUMPTION]` 21% US Federal + ~4% blended state/foreign statutory rate |
| **After-Tax Cost of Debt (`Kd × (1-t)`)** | **4.80%** | `6.40% × (1 - 25.00%)` |
| Market Capitalization (`E`) | $16,479.8M | **87.07%** Equity Weight (`E / (E + D + P)`) |
| Total Gross Debt & Finance Leases (`D`) | $2,446.6M | **12.93%** Debt Weight (`D / (E + D + P)`) |
| Preferred Stock (`P`) | $0.0M | **0.00%** Preferred Weight |
| **Gross-Cap WACC (`DCF_WACC`)** | **10.27%** | `87.07% × 11.078% + 12.93% × 4.800% = 10.266%` |

*Source: `WACC` tab of `CRL_Financial_Model_2026-11-30.xlsx`; Yahoo Finance as of 2026-11-27; Q3 2026 Form 10-Q.*

---

## 2. Discounted Cash Flow (DCF) Valuation

Our integrated DCF links live to our 3-statement model (`Income Statement`, `Cash Flow Statement`, `Balance Sheet`) and single workbook scenario switch (`Scenarios!Case`), uses **End-of-Year (EOY) discounting (`t = 1..5`)**, and treats **Stock-Based Compensation ($80.6M LTM; ~2.0%–2.1% of projected revenue) strictly as a real economic expense** inside GAAP EBIT and Unlevered Free Cash Flow (zero SBC add-back).

### Base Case 5-Year Unlevered Free Cash Flow Projection (`$M`, `[ASSUMPTION]`)

| UFCF Bridge ($M) | FY2026E | FY2027E | FY2028E | FY2029E | FY2030E | 5Y Sum |
|---|---:|---:|---:|---:|---:|---:|
| Consolidated Revenue | $3,949.0 | $4,082.4 | $4,338.7 | $4,598.5 | $4,848.9 | $21,817.5 |
| *YoY Reported Growth (%)* | *-1.7%* | *+3.4%* | *+6.3%* | *+6.0%* | *+5.4%* | *+5.3% CAGR* |
| **GAAP Operating Income (EBIT — SBC Expensed)** | **$607.9** | **$728.8** | **$842.8** | **$950.9** | **$1,048.0** | **$4,178.3** |
| *GAAP EBIT Margin (%)* | *15.4%* | *17.8%* | *19.4%* | *20.7%* | *21.6%* | — |
| *Memo: Non-GAAP Operating Margin (%)* | *21.2%* | *22.0%* | *22.7%* | *23.2%* | *23.6%* | — |
| Less: Cash Taxes on EBIT (24.0% Norm. Rate) | $(145.9) | $(174.9) | $(202.3) | $(228.2) | $(251.5) | $(1,002.8) |
| **NOPAT** | **$462.0** | **$553.9** | **$640.5** | **$722.7** | **$796.5** | **$3,175.5** |
| Plus: Total Depreciation & Amortization (D&A) | $280.7 | $279.5 | $285.3 | $290.7 | $295.1 | $1,431.3 |
| Less: Capital Expenditures (4.8%–5.2% Rev) | $(189.6) | $(212.3) | $(225.6) | $(229.9) | $(242.4) | $(1,099.8) |
| Less/Plus: Change in Operating NWC | $(107.6) | $18.7 | $12.7 | $0.4 | $1.6 | $(74.2) |
| **Unlevered Free Cash Flow (UFCF)** | **$445.5** | **$639.8** | **$712.9** | **$783.9** | **$850.7** | **$3,432.8** |
| *Memo: GAAP EBITDA (SBC Expensed)* | *$888.5* | *$1,008.3* | *$1,128.1* | *$1,241.6* | *$1,343.1* | *$5,609.7* |
| Discount Factor (`1 / (1 + 10.266%)^t`, EOY) | 0.9069 | 0.8225 | 0.7459 | 0.6765 | 0.6135 | — |
| **Present Value of Explicit UFCF** | **$404.0** | **$526.2** | **$531.7** | **$530.3** | **$521.9** | **$2,514.1** |

### Terminal Value, Equity Bridge & TV % of EV Diagnostic

| DCF Output Reconciliation ($M, except per share) | Perpetuity Growth (Primary, `g = 3.00%`) | Exit Multiple (`17.0x` FY30E GAAP EBITDA) |
|---|---:|---:|
| Undiscounted Terminal Value (FY2030E) | $12,059.4 | $22,833.4 |
| Present Value of Terminal Value (EOY `t = 5.0`) | $7,398.0 | $14,007.5 |
| Present Value of 5-Year Explicit UFCFs | $2,514.1 | $2,514.1 |
| **Implied Enterprise Value (EV)** | **$9,912.1** | **$16,521.6** |
| *Terminal Value % of Implied EV (Diagnostic Disclosure)* | *74.6%* | *84.8%* |
| Less: Gross Debt ($2,446.6M) + NCI ($48.3M) + Pref ($0.0M) | $(2,494.8) | $(2,494.8) |
| Plus: Unrestricted Cash ($200.4M) + Equity Inv ($0.0M) | $200.4 | $200.4 |
| **Implied Equity Value** | **$7,617.7** | **$14,227.1** |
| **Implied Share Price (÷ 48.845M TSM Diluted Shares)** | **$155.96** | **$291.27** |
| **Implied Return vs. Current Price ($337.39)** | **-53.8%** | **-13.7%** |
| *Implied Terminal EV / FY2030E GAAP EBITDA (Cross-Check)* | *9.0x* | *17.0x* |

**TV % of EV Diagnostic Disclosure (`74.6%`):** Terminal value represents `74.6%` of Perpetuity Growth Enterprise Value, modestly above the `50%–70%` mature-company diagnostic benchmark flagged by `validate_dcf.py`. We intentionally retain our fundamental `10.27%` WACC and `3.00%` terminal growth rate rather than tuning assumptions to suppress the warning. The `74.6%` concentration reflects CRL's multi-year operating margin expansion trajectory (from 15.4% FY2026E GAAP EBIT margin to 21.6% by FY2030E as *Create the Future* savings and NHP vertical integration compound cash flows into the outer years). Furthermore, the Perpetuity Growth terminal value implies an exit multiple of just **`9.0x` FY2030E GAAP EBITDA**—explaining why we cross-check rigorously against a 25%-weighted Exit Multiple DCF (`17.0x` → `$291.27/sh`) and 25%-weighted Trading Comps (`$306.40/sh`).

### Live 5×5 Sensitivity Matrix — Implied Share Price (`WACC × Terminal Growth g`)

| WACC \ Terminal `g` | 2.00% | 2.50% | **3.00% (Base)** | 3.50% | 4.00% |
|---|---:|---:|---:|---:|---:|
| **9.27%** | $162.95 | $175.38 | $189.79 | $206.70 | $226.82 |
| **9.77%** | $148.79 | $159.42 | $171.62 | $185.77 | $202.37 |
| **10.27% (Base)** | $136.34 | $145.52 | **$155.96** | $167.94 | $181.83 |
| **10.77%** | $125.33 | $133.31 | $142.32 | $152.57 | $164.34 |
| **11.27%** | $115.51 | $122.50 | $130.34 | $139.19 | $149.26 |

### Live 5×5 Sensitivity Matrix — Implied Share Price (`WACC × Exit EV/EBITDA Multiple`)

| WACC \ Exit Multiple | 15.0x | 16.0x | **17.0x (Base)** | 18.0x | 19.0x |
|---|---:|---:|---:|---:|---:|
| **9.27%** | $270.80 | $288.46 | $306.12 | $323.77 | $341.43 |
| **9.77%** | $264.08 | $281.34 | $298.60 | $315.85 | $333.11 |
| **10.27% (Base)** | $257.54 | $274.40 | **$291.27** | $308.14 | $325.01 |
| **10.77%** | $251.16 | $267.65 | $284.14 | $300.64 | $317.13 |
| **11.27%** | $244.95 | $261.08 | $277.20 | $293.33 | $309.45 |

---

## 3. Comparable Company Analysis (10 CRO & Life Sciences Tools Peers)

We benchmark CRL against **10 USD-denominated public peers** synchronized to the **November 27, 2026 market close**: six CRO / Diagnostic / Biosimulation peers (`IQV`, `ICLR`, `MEDP`, `LH`, `DGX`, `CERT`) and four Life Sciences Tools leaders (`TMO`, `DHR`, `A`, `RVTY`).

| Statistical Summary (10 Peers, 2026-11-27) | EBITDA Margin | EV / LTM Rev | EV / LTM EBITDA | Forward P/E |
|---|---:|---:|---:|---:|
| **Maximum** | 32.2% | 7.2x | 26.6x | 30.4x |
| **75th Percentile** | 26.1% | 6.4x | 23.8x | 25.2x |
| **Median** | **23.1%** | **4.9x** | **21.1x** | **24.2x** |
| **25th Percentile** | 18.5% | 3.0x | 17.3x | 19.7x |
| **Minimum** | 5.8% | 2.2x | 14.7x | 17.4x |
| **CRL @ $337.39 (FY2027E NTM Basis)** | **24.7%E** | **4.6xE** | **18.6xE** | **26.7xE** |

*Source: `Comparable Companies` tab (`CRL_Financial_Model_2026-11-30.xlsx`); Yahoo Finance 2026-11-27 close. `ICLR` LTM EV/EBITDA (37.2x) flagged NM due to non-recurring EBITDA depression.*

### Implied Trading Comps Valuation of CRL

Because CRL is a hybrid business (~60% cyclical preclinical DSA CRO + ~40% higher-multiple RMS and 38.6%-margin Manufacturing QC Tools), applying pure-play Life Sciences Tools multiples (22x–26x EBITDA) overstates fair value while pure-play diagnostics/CRO multiples (15x–17x) understate post-CDMO portfolio quality. Accordingly, we apply:
- **EV / FY2027E GAAP EBITDA (`$1,008.3M`):** Applied Base **`18.5x`** (Low = 25th Percentile `17.3x` → `$310.24/sh`; Base = `18.5x` → **`$334.94/sh`**; High = Peer Median `21.1x` → `$388.62/sh`) — **50% comps weight**.
- **Forward P/E on FY2027E Non-GAAP EPS (`$12.63`):** Applied Base **`22.0x`** (Low = 25th Percentile `19.7x` → `$248.40/sh`; Base = `22.0x` → **`$277.86/sh`**; High = Peer Median `24.2x` → `$305.71/sh`) — **50% comps weight**.
- **Blended Trading Comps Implied Share Price:** Low **`$279.32`** | **Base `$306.40`** | High **`$347.16`** (`-9.2%` vs. `$337.39` at Base).

---

## 4. Blended Valuation Reconciliation & Scenario Analysis

### Multi-Methodology Target Price Derivation

| Methodology | Weight | Low ($/sh) | Base ($/sh) | Weighted Base | High ($/sh) | Implied Return (Base) |
|---|---:|---:|---:|---:|---:|---:|
| DCF — Perpetuity Growth (`10.27%` WACC, `3.00%` g) | **50%** | $133.31 | **$155.96** | $77.98 | $185.77 | -53.8% |
| DCF — Exit Multiple (`17.0x` FY30E GAAP EBITDA) | **25%** | $267.65 | **$291.27** | $72.82 | $315.85 | -13.7% |
| Trading Comps — CRO & Life Sci Tools (NTM EBITDA / P/E) | **25%** | $279.32 | **$306.40** | $76.60 | $347.16 | -9.2% |
| **BLENDED 12-MONTH PRICE TARGET** | **100%** | **$203.40** | **$227.40** | **$227.40** | **$258.64** | **-32.6%** |
| **Published 12-Month Target Price (Rounded)** | — | — | **$227.00** | — | — | **-32.7% (SELL)** |

*(Precedent M&A transactions are assigned **0% weight** as CRL is an acquirer—not a takeover target—following completion of its May 2025–November 2025 Elliott Strategic Review.)*

### Bear / Base / Bull Scenario Comparison & Probability-Weighted Cross-Check

| Scenario | Prob. | 2026E–30E Rev CAGR | FY30E Non-GAAP OM | FY30E Non-GAAP EPS | DCF PGR ($/sh) | DCF Exit ($/sh) | Comps ($/sh) | Blended Value ($/sh) | Weighted Contrib. |
|---|---:|---:|---:|---:|---:|---:|---:|---:|---:|
| **Bear Case (`Case=1`)** | 20% | +1.9% | 20.8% | $13.06 | $98.81 | $184.75 | $267.66 | **$162.51** ($163) | $32.50 |
| **Base Case (`Case=2`)** | 60% | +5.3% | 23.6% | $17.95 | $155.96 | $291.27 | $306.40 | **$227.40** ($227) | $136.44 |
| **Bull Case (`Case=3`)** | 20% | +7.3% | 25.9% | $22.34 | $202.55 | $400.22 | $337.80 | **$285.78** ($286) | $57.16 |
| **Probability-Weighted Expected Value** | **100%** | — | — | — | — | — | — | **$226.10** | **$226.10** |

The probability-weighted expected value of **$226.10/share** ties within 0.4% of our **$227.00** blended target price. Notably, even our **Bull Case** blended valuation (**$286.00/share**, -15.2%) sits below CRL's current `$337.39` share price—underscoring the asymmetric downside risk after CRL's +131% rally off its May 2026 trough.

---

## 5. Key Catalysts & Valuation Triggers (Next 12–18 Months)

1. **Q4 2026 Earnings & Initial FY2027 Guidance (February 2027):** First full-year 2027 outlook incorporating full-year CDMO/European Discovery divestiture laps, K.F. Cambodia ~$0.60 Non-GAAP EPS accretion, and *Create the Future™* Year-1 savings. Any cautious FY2027 organic growth (<5%) or margin guide (<22.5% Non-GAAP) is a primary negative catalyst for multiple compression.
2. **Frontage Bioanalysis & DMPK Acquisition Close (1H 2027):** Regulatory, Tigermed/Frontage shareholder, and Cayman Court approvals for the $470M cash take-private carve-out. Financing via the revolving credit facility will push gross leverage toward ~2.8x–3.0x, testing investor appetite for balance-sheet re-leveraging.
3. **DSA Net Book-to-Bill Sustainability (Quarterly 2027):** Sustaining DSA net book-to-bill >=1.05x–1.10x is essential to validate 6%+ FY2028E organic growth; any slip back below 1.0x on biotech funding softness would rapidly unwind the 2026 re-rating.
4. **FDA NAMs Implementation Milestones (2027–2028):** Additional FDA final guidance waiving routine non-human primate or rodent toxicology studies for monoclonal antibody INDs poses an ongoing valuation-multiple overhang across DSA and RMS.
5. **10-Year US Treasury Yield Trajectory (`^TNX`):** Every ±50 bps move in WACC shifts CRL's DCF Perpetuity Growth value by ~$15–$20/share (~10%–12%) and directly alters biotech capital-markets velocity.

---

*DRAFT — FOR INTERNAL ANALYST REVIEW ONLY (NOT INVESTMENT ADVICE). Prepared for review by [ANALYST NAME — REVIEW REQUIRED]. All forward projections are `[ASSUMPTION]` derived from `CRL_Financial_Model_2026-11-30.xlsx`.*

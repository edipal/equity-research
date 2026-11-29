**DRAFT — FOR INTERNAL ANALYST REVIEW ONLY (NOT INVESTMENT ADVICE)**

# VALUATION ANALYSIS: Moody's Corporation (NYSE: MCO)

**Date:** November 28, 2026  
**Prepared for Review By:** [ANALYST NAME — REVIEW REQUIRED]  
**Rating:** **HOLD** *(Standardized Scale: Buy >= +15.0% | Hold -10.0% to +15.0% | Sell <= -10.0%)*  
**Current Price (NYSE Close, Nov 27, 2026):** **$487.94**  
**12-Month Target Price:** **$480.00** *(Implied Price Return: -1.6% | Dividend Yield: +0.84% | Implied 12M Total Return: -0.8%)*  
**Scenario Target Range:** Bear **$362.00** (-25.8%) | Base **$480.00** (-1.6%) | Bull **$582.00** (+19.3%) | Probability-Weighted Expected Value: **$476.80**  
**Model Reference:** `research/companies/MCO/models/MCO_Financial_Model_2026-11-28.xlsx` *(verified via `recalc_xlsx.py`: 0 errors, 1,168 formulas, 0 uncached; `validate_dcf.py`: PASS)*

---

## 1. EXECUTIVE VALUATION SUMMARY

We initiate coverage of **Moody's Corporation (NYSE: MCO)** with a **HOLD** rating and a **12-month target price of $480.00**, implying **-1.6% price return (-0.8% total return including the $4.12/share annual dividend)** from the November 27, 2026 NYSE closing price of **$487.94**.

Moody's is indisputably one of the highest-quality financial infrastructure franchises in public equity markets. Its dual-engine model — combining a regulated credit-ratings duopoly (MIS; 63.6% FY2025 / 66.6% 9M 2026 Adjusted Operating Margin) with a 99%-recurring vertical risk software and data franchise (MA; $3,688M ARR, +8% YoY, 35.3% Q3 2026 Adjusted Operating Margin) — drives **50.6% LTM GAAP EBITDA margins**, **36.4% LTM FCF margins ($2,977M)**, and consistent ~2.5%–3.0% annual share-count reduction. Looking ahead, the **2027–2029 global corporate debt refinancing wall** (~$1.2T leveraged maturities; ~$2.95T global corporate peak in 2028), **$800B–$1.0T annual hyperscaler AI infrastructure capex**, and **60%+ private-credit ratings expansion** underpin an attractive **8.7% FY2025–FY2030E Base Case revenue CAGR** ($7,718M to $11,735M) and **14.8% GAAP Diluted EPS CAGR** ($13.67 to $27.20; `[ASSUMPTION]`).

However, **valuation already reflects much of this fundamental excellence** in a macro regime marked by a **4.94% U.S. 10-year Treasury yield** (up ~85 bps YoY) and emerging late-cycle credit cracks (Q3 2026 MIS high-yield and leveraged loan revenues fell 40% and 27% YoY, while Moody's own guidance projects U.S. HY spreads widening toward ~300 bps and global speculative-grade defaults rising toward 3.8%). At **21.7x LTM EV/EBITDA** (our full equity-method-adjusted EV of $89.9B / $4,140M LTM GAAP EBITDA; 22.3x unadjusted EV per yfinance) and **25.4x FY2027E Non-GAAP Adjusted EPS ($19.22)**, MCO offers balanced risk/reward. We would look to become constructive on pullbacks toward **$415–$430** (~18x–19x NTM EBITDA, >15% implied upside) or upon a sustained decline in 10-year Treasury yields toward ~4.0%–4.25%.

### Multi-Methodology Valuation Reconciliation

| Valuation Methodology | Low ($) | Base ($) | High ($) | Weight | Weighted Base ($) | Key Parameters / Basis |
|---|---:|---:|---:|---:|---:|---|
| **DCF — Perpetuity Growth** | $299.96 | **$335.67** | $380.76 | 25% | $83.92 | WACC 9.69%, g = 3.25% (±50 bps WACC / ±25 bps g) |
| **DCF — Exit EV/EBITDA Multiple** | $500.32 | **$534.83** | $570.72 | 35% | $187.19 | WACC 9.69%, 20.5x FY30E EBITDA (±50 bps / ±1.0x) |
| **Trading Comps — EV / FY27E EBITDA** | $462.87 | **$531.11** | $585.70 | 25% | $132.78 | 18.0x–22.5x (Base 20.5x) on $4,750M FY27E EBITDA |
| **Trading Comps — Forward P/E** | $441.96 | **$509.22** | $557.26 | 15% | $76.38 | 23.0x–29.0x (Base 26.5x) on $19.22 FY27E Adj. EPS |
| *52-Week Trading Range (Reference)* | *$402.30* | *$487.94* | *$546.90* | *0%* | *$0.00* | *Market price context only (M&A unlikely)* |
| **Blended 12-Month Target Price** | **$432.12** | **$480.27** | **$524.95** | **100%** | **$480.00** *(Rounded)* | **Implied Return: -1.6% Price / -0.8% Total → HOLD** |

*Source: `MCO_Financial_Model_2026-11-28.xlsx` (`Valuation Summary` tab), NYSE close Nov 27, 2026. All forward projections and methodology weights are `[ASSUMPTION]`.*

---

## 2. DISCOUNTED CASH FLOW (DCF) VALUATION

### A. Weighted Average Cost of Capital (`WACC` Tab — Gross-Capitalization `E + D + P`)

We compute WACC strictly on **gross capitalization** (`Market Cap E + Total Gross Debt D + Preferred Stock P`, excluding Noncontrolling Interests from parent WACC and deducting NCI in the DCF equity bridge):

| WACC Component | Value | Source / Rationale |
|---|---:|---|
| Risk-Free Rate (`Rf`) | **4.94%** | U.S. 10-Year Treasury Yield as of Nov 27, 2026 (FRED DGS10 / Trading Economics) |
| Adjusted Equity Beta (`β`) | **1.15** | Normalized between MCO raw 5Y monthly beta (1.30, yfinance; Bloomberg adj. 1.20) & SPGI (1.03), reflecting 46% recurring MA mix `[ASSUMPTION]` |
| Equity Risk Premium (`ERP`) | **4.50%** | Institutional implied U.S. ERP in a ~4.9% Rf regime `[ASSUMPTION]` |
| **Cost of Equity (`Ke = Rf + β × ERP`)** | **10.12%** | `4.94% + 1.15 × 4.50%` |
| Pre-Tax Cost of Debt (`Kd`) | **5.85%** | S&P `A-` / Fitch `BBB+` 10Y USD yield (~91 bps spread over 4.94% UST); Nov 2026 Euro notes issued at 4.125% `[ASSUMPTION]` |
| Marginal Tax Rate (`T`) | **24.00%** | Matches MCO FY2026 ETR guidance midpoint (23%–25%; Q3 2026 Earnings Release) |
| **After-Tax Cost of Debt (`Kd × (1-T)`)** | **4.45%** | `5.85% × (1 - 24.0%)` |
| Market Cap (`E` — TSM Diluted) | **$84,918M** | `$487.94 × 174.033M` fully diluted shares (`92.47%` weight) |
| Total Gross Debt (`D` — 3Q26 Carrying) | **$6,911M** | Q3 2026 10-Q ($568M current + $6,343M LT; `7.53%` weight; Principal $7,120M) |
| Preferred Stock (`P`) | **$0M** | None outstanding (`0.00%` weight) |
| **Weighted Average Cost of Capital (WACC)** | **9.69%** | `(92.47% × 10.12%) + (7.53% × 4.45%)` — Capitalization weights sum to `100.00%` |

### B. Explicit 5-Year Unlevered Free Cash Flow (UFCF) Projections (`DCF` Tab)

Explicit UFCF flows live via cross-sheet formulas from `Income Statement` and `Cash Flow Statement`. Crucially, **Stock-Based Compensation ($233M LTM; projected 2.9% of revenue) is retained as a real economic operating expense inside GAAP EBIT and UFCF** (never added back). Operating lease rent is likewise expensed inside GAAP EBIT, and ASC 842 operating lease liabilities ($581M at 3Q26) are properly excluded from EV debt to prevent double-counting.

| Base Case UFCF Build ($M) | FY2026E | FY2027E | FY2028E | FY2029E | FY2030E |
|---|---:|---:|---:|---:|---:|
| Revenue | $8,324 | $9,065 | $9,972 | $10,869 | $11,735 |
| GAAP Operating Income (EBIT — Retains SBC) | $3,762 | $4,224 | $4,767 | $5,304 | $5,832 |
| Less: Cash Taxes on EBIT (24.0%) | ($903) | ($1,014) | ($1,144) | ($1,273) | ($1,400) |
| **NOPAT (EBIAT)** | **$2,859** | **$3,210** | **$3,623** | **$4,031** | **$4,433** |
| Plus: Depreciation & Amortization | $499 | $526 | $558 | $587 | $610 |
| Less: Capital Expenditures | ($449) | ($408) | ($399) | ($413) | ($434) |
| Plus/(Less): Operating Working Capital Cash Flow | $108 | $27 | ($17) | ($18) | ($22) |
| **Unlevered Free Cash Flow (UFCF)** | **$3,018** | **$3,355** | **$3,765** | **$4,187** | **$4,587** |
| *Memo: GAAP EBITDA (Retains SBC)* | *$4,262* | *$4,750* | *$5,325* | *$5,891* | *$6,443* |
| Mid-Year Discount Period (`t - 0.5`) | 0.5 | 1.5 | 2.5 | 3.5 | 4.5 |
| **Present Value of Explicit UFCF (at 9.69% WACC)** | **$2,882** | **$2,921** | **$2,988** | **$3,029** | **$3,025** |

*Source: `MCO_Financial_Model_2026-11-28.xlsx` (`DCF!C25:G37`). Sum of Explicit UFCF PVs = **$14,845M** (`DCF!C41`).*

### C. Terminal Value, TV Concentration Disclosure & Enterprise-to-Equity Bridge

- **Perpetuity Growth Method (`g = 3.25%`, mid-year TV discounted at `N - 0.5 = 4.5`):**
  - `Undiscounted TV = $4,587M × 1.0325 / (9.69% - 3.25%) = $73,558M` *(implies 11.4x FY30E EBITDA)*
  - `PV of Terminal Value = $48,519M` (**76.6% of Enterprise Value**).
  - **Mandatory Diagnostic Disclosure:** Terminal Value represents **76.6% of EV** (above the 50%–70% mature-company diagnostic benchmark flagged by `validate_dcf.py`). Consistent with institutional discipline, **we do NOT manipulate WACC or `g` to force TV/EV below 70%**. The elevated TV share is an expected mathematical consequence of a 5-year explicit horizon for a high-ROIC, asset-light compounder growing UFCF at 11.0% annually through FY2030E, compounded by a capped 3.25% perpetuity growth rate against a 4.94% risk-free rate. This structural limitation of a 5-year perpetuity DCF — which implies only 11.4x exit EBITDA vs. MCO's 15-year average trading multiple of 18x–24x — explains why Perpetuity DCF implies **$335.67/share** and why we cross-check rigorously against Exit Multiple DCF (**$534.83/share**) and Trading Comps (**$509–$531/share**).
- **Exit Multiple Method (`20.5x FY30E GAAP EBITDA`, strictly discounted at EOY `N = 5.0`):**
  - `Undiscounted TV = $6,443M × 20.5x = $132,072M`
  - `PV of Terminal Value = $83,178M` (84.9% of EV) → `Implied EV = $98,022M` → **Implied Share Price = $534.83** (+9.6% vs. current price).
- **Complete Equity Bridge (Per Q3 2026 Form 10-Q, Sep 30, 2026):**
  - Less: Total Gross Debt **-$6,911M** ($568M current + $6,343M LT carrying value; note Nov 12, 2026 €500M 4.125% Senior Notes pre-fund the 2027 maturity and are net-debt neutral)
  - Less: Preferred Stock **$0M** & Noncontrolling Interests **-$144M**
  - Plus: Cash & Short-Term Investments **+$1,621M** ($1,513M cash + $108M ST investments)
  - Plus: Investments in Non-Consolidated Affiliates **+$489M** (Q3 2026 10-Q Table 60; CCXI 30% equity method + other affiliates)
  - **Net Bridge Adjustment:** **-$4,945M** → Perpetuity Equity Value **$58,418M** (`$335.67/sh`); Exit Multiple Equity Value **$93,077M** (`$534.83/sh`).
- **Treasury Stock Method Diluted Shares (`174.033M`):** `172.424M` basic shares (Sep 30, 2026) + `1.395M` unvested RSUs & target PSUs (`$0` strike, 100% dilutive) + `0.214M` net ITM option dilution (`0.600M` options at `$313.90` WAEP per FY2025 10-K Table 144).

### D. 5×5 DCF Sensitivity Matrices (Live `SUMPRODUCT` Formulas on `DCF` Tab)

**Perpetuity Growth Sensitivity — Implied Share Price ($): WACC × Terminal Growth (`g`)**
- Center cell (`9.69% WACC`, `3.25% g`) = **$335.67** (exact match to `DCF!C50`).
- `±50 bps WACC / ±25 bps g` range: **$299.96 – $335.67 – $380.76**.
- Full `±100 bps WACC / ±50 bps g` range (`8.69%–10.69%` WACC, `2.75%–3.75%` g): **$271 – $442/share** (illustrating acute rate sensitivity: a 100 bps drop in 10Y Treasury yields to ~3.94% lifts Perpetuity DCF by +$70–$105/share).

**Exit Multiple Sensitivity — Implied Share Price ($): WACC × Exit EV/EBITDA Multiple**
- Center cell (`9.69% WACC`, `20.5x`) = **$534.83** (exact match to `DCF!D50`).
- `±50 bps WACC / ±1.0x Multiple` range: **$500.32 – $534.83 – $570.72**.

---

## 3. COMPARABLE COMPANY ANALYSIS (`Comparable Companies` Tab)

We benchmark Moody's against **7 pure-play credit ratings, index, risk analytics, financial data, and credit bureau peers** as of November 27, 2026 (`yfinance`):

| Company | Ticker | Price ($) | Market Cap ($M) | Enterprise Value ($M) | LTM Rev ($M) | LTM EBITDA ($M) | EBITDA Margin | YoY Rev Growth | EV / LTM Rev | EV / LTM EBITDA | Forward P/E |
|---|---|---:|---:|---:|---:|---:|---:|---:|---:|---:|---:|
| S&P Global Inc. | SPGI | $461.24 | $133,710 | $150,320 | $16,290 | $8,400 | 51.6% | 6.8% | 9.2x | 17.9x | 22.9x |
| MSCI Inc. | MSCI | $637.41 | $45,570 | $52,210 | $3,430 | $2,020 | 58.9% | 12.4% | 15.2x | 25.9x | 28.4x |
| Verisk Analytics | VRSK | $203.76 | $26,140 | $30,210 | $3,180 | $1,540 | 48.4% | 5.3% | 9.5x | 19.6x | 23.4x |
| FactSet Research | FDS | $323.12 | $11,390 | $12,670 | $2,480 | $900 | 36.3% | 6.3% | 5.1x | 14.1x | 14.9x |
| Morningstar (DBRS) | MORN | $234.44 | $8,700 | $10,030 | $2,620 | $720 | 27.5% | 8.9% | 3.8x | 13.9x | 15.7x |
| Equifax Inc. | EFX | $185.45 | $21,700 | $26,860 | $6,590 | $2,030 | 30.8% | 9.6% | 4.1x | 13.2x | 19.6x |
| TransUnion | TRU | $79.30 | $15,120 | $19,920 | $5,040 | $1,600 | 31.7% | 12.2% | 4.0x | 12.5x | 14.9x |
| **Maximum** | | | **$133,710** | **$150,320** | **$16,290** | **$8,400** | **58.9%** | **12.4%** | **15.2x** | **25.9x** | **28.4x** |
| **75th Percentile** | | | **$35,855** | **$41,210** | **$5,815** | **$2,025** | **50.0%** | **10.9%** | **9.4x** | **18.8x** | **23.1x** |
| **Median** | | | **$21,700** | **$26,860** | **$3,430** | **$1,600** | **36.3%** | **8.9%** | **5.1x** | **14.1x** | **19.6x** |
| **25th Percentile** | | | **$13,255** | **$16,295** | **$2,900** | **$1,220** | **31.3%** | **6.6%** | **4.0x** | **13.6x** | **15.3x** |
| **Minimum** | | | **$8,700** | **$10,030** | **$2,480** | **$720** | **27.5%** | **5.3%** | **3.8x** | **12.5x** | **14.9x** |
| **Moody's (Live Model)** | **MCO** | **$487.94** | **$84,918** | **$89,863** | **$8,176** | **$4,140** | **50.6%** | **7.9%** | **11.0x** | **21.7x** | **25.4x** |

*Source: Yahoo Finance (`yfinance`) as of Nov 27, 2026; MCO row linked live to `MCO_Financial_Model_2026-11-28.xlsx` (MCO EV deducts $489M non-consolidated affiliates; Forward P/E on $19.22 FY27E Adj. EPS).*

**Premium Justification & Implied Valuation:** Moody's commands a structural premium over the 7-peer median (14.1x EV/EBITDA; 19.6x Forward P/E) because credit bureaus (`EFX`, `TRU`) and desktop vendors (`FDS`, `MORN`) carry far lower margins (27.5%–36.3% EBITDA margin vs. MCO's 50.6% LTM / 52.4% FY27E) and weaker regulatory barriers. Within the top-quartile wide-moat peer subset (`SPGI` 17.9x, `VRSK` 19.6x, `MSCI` 25.9x), applying **20.5x Base EV/FY27E GAAP EBITDA** (`18.0x–22.5x` range) implies **$531.11/share** (`$462.87–$585.70`), and applying **26.5x Base Forward P/E** (`23.0x–29.0x`) on FY27E Adjusted EPS ($19.22) implies **$509.22/share** (`$441.96–$557.26`). Precedent M&A transactions are assigned **0% weight** as Moody's is a standalone $90B+ duopoly franchise with negligible near-term takeover likelihood.

---

## 4. SCENARIO ANALYSIS & PROBABILITY-WEIGHTED CROSS-CHECK

| Scenario | Prob. | FY25–30E Rev CAGR | FY30E GAAP EBITDA Margin | FY30E GAAP EPS | DCF Perp ($) | DCF Exit ($) | Blended Target ($) | Weighted Contrib. |
|---|---:|---:|---:|---:|---:|---:|---:|---:|
| **Bear Case (Case = 1)** | 20% | 4.7% | 51.4% | $19.53 | $232.81 | $350.35 | **$362.00** | $72.40 |
| **Base Case (Case = 2)** | 60% | 8.7% | 54.9% | $27.20 | $335.67 | $534.83 | **$480.00** | $288.00 |
| **Bull Case (Case = 3)** | 20% | 11.7% | 57.3% | $34.43 | $418.82 | $709.23 | **$582.00** | $116.40 |
| **Probability-Weighted EV** | **100%** | | | | | | **$476.80** | **$476.80** |

*Source: Exact live-toggled outputs from `MCO_Financial_Model_2026-11-28.xlsx` (`Case = 1, 2, 3`). Probability weights `[ASSUMPTION]`.*

The probability-weighted expected value (**$476.80**) reconciles within **0.7%** of our **$480.00** blended 12-month target price, reinforcing our **HOLD** recommendation.

---

## 5. KEY CATALYSTS & RISKS TO TARGET PRICE

### Upcoming Catalysts (Next 12 Months)
1. **Q4 2026 Earnings & Initial FY2027 Guidance (February 2027):** Key test of whether MIS issuance guidance captures the steepening 2027–2029 refinancing wall and whether MA organic ARR growth sustains 8%–9%+ under new MA CEO Christina Kosmowski.
2. **Federal Reserve & ECB Rate Trajectory / 10-Year Treasury Yield Path (1H 2027):** Every 50 bps decline in 10-year yields lifts MCO's DCF valuation by ~$35–$45/share and unlocks pent-up speculative-grade corporate refinancing and sponsor M&A issuance.
3. **Private Credit & AI Infrastructure Issuance Momentum (2027):** Continued 40%–60% expansion in private-credit ratings/fund finance and hyperscaler AI debt issuance ($1T projected 2027 capex).
4. **MA Margin Expansion & Brookfield Place HQ Consolidation (2027):** Proof of MA Adjusted Operating Margin clearing 35%–36% post-divestitures and elimination of duplicative NY HQ rent.

### Key Upside & Downside Risks to Our $480 Target
- **Upside Risks (to Bull $582):** Faster-than-expected disinflation and 10Y Treasury retreat below 4.25%; M&A/LBO leveraged-finance supercycle; rapid GenAI ARPU uplift across MA Research & Insights and Decision Solutions.
- **Downside Risks (to Bear $362):** Credit-spread widening >450 bps on U.S. HY or Middle East energy shock freezing global bond issuance (replaying 2022); 10Y Treasury yields breaching 5.50%; seat-based AI pricing compression in MA Research & Insights; aggressive KBRA/DBRS share capture in private credit ratings.

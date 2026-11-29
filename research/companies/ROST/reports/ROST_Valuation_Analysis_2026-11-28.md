**DRAFT — FOR INTERNAL ANALYST REVIEW ONLY (NOT INVESTMENT ADVICE)**

# VALUATION ANALYSIS: Ross Stores, Inc. (`ROST`)

- **Rating:** **SELL** *(Standardized Scale: Buy >= +15.0% | Hold -10.0% to +15.0% | Sell <= -10.0%)*
- **12-Month Target Price:** **$188.00** *(Blended 65% Intrinsic DCF / 35% Trading Comps)*
- **Current Share Price:** **$224.21** *(NASDAQ close as of 2026-11-27)*
- **Implied Price Return / Total Return:** **-16.2% Price Return / -15.3% Total Return** *(incl. +0.9% FY2027E dividend yield)*
- **Market Cap / Clean EV:** **$71.36B Market Cap / $68.20B Clean EV** *(Q3 FY2026A Net Cash: +$3.16B, ex-ASC 842 operating leases)*
- **Model Source:** [`ROST_Financial_Model_2026-11-28.xlsx`](../models/ROST_Financial_Model_2026-11-28.xlsx) *(1,748 live formulas, `recalc_xlsx.py` exit `0`, `validate_dcf.py` `PASS`)*
- **Date:** 2026-11-28 | **Prepared for Review By:** `[ANALYST NAME — REVIEW REQUIRED]`

---

## 1. EXECUTIVE VALUATION SUMMARY & INVESTMENT CALL

Ross Stores, Inc. (`ROST`) is one of the highest-quality, widest-moat retail compounders in the U.S. public markets—combining $25.2B in LTM sales, ~13% normalized operating margins, ~90% vendor trade-credit inventory funding, a $3.16B net-cash balance sheet, and a visible 10-year store runway toward 3,600 locations. Under CEO Jim Conroy, operational momentum has surged in FY2026 (+11% 9M comparable store sales, record 115 new store openings, and strong Northeast entry productivity).

**Yet great businesses are not always attractive stocks at any price.** Following a powerful rally to **$224.21** (~24.9x our FY2027E EPS of $9.01 and ~16.1x Clean EV/FY2027E EBITDA—exceeding global off-price leader TJX at 15.4x NTM EV/EBITDA), ROST shares now price in near-perfection (our **Bull Case Blended Target is $227.32**) in an elevated **4.94% 10-Year Treasury** discount-rate environment (`WACC = 9.12%`). Moreover, FY2026E GAAP EPS ($8.78 Base Case; guidance $8.75–$8.84) is boosted by a **non-recurring $253M (~$0.60/share) Q2 FY2026 IEEPA tariff refund**; lapping this windfall will create headline optical GAAP EPS deceleration in FY2027E (+2.6% GAAP vs. +10.1% ex-IEEPA adjusted) just as comparable store sales normalize against a formidable 15% two-year stack.

Our multi-methodology valuation yields a **12-month Target Price of $188.00** (supported by a **$186.62** probability-weighted Bear/Base/Bull expected value), implying **-16.2% price downside (-15.3% total return)** and meriting a disciplined, valuation-driven **SELL** rating. We view **$180–$188** as an attractive long-term accumulation zone where investors can own this wide-moat franchise with a proper margin of safety.

| Valuation Methodology | Low ($) | Base ($) | High ($) | Weight | Weighted Base ($) | Implied vs. $224.21 |
|---|---:|---:|---:|---:|---:|---:|
| **DCF — Perpetuity Growth (Mid-Year)** | $150.40 | **$165.72** | $185.11 | 45% | $74.57 | -26.1% |
| **DCF — Exit EV/EBITDA Multiple (EOY)** | $197.10 | **$212.39** | $228.32 | 20% | $42.48 | -5.3% |
| **Trading Comps — NTM EV/EBITDA (13.0x–16.0x)** | $182.75 | **$202.70** | $222.64 | 20% | $40.54 | -9.6% |
| **Trading Comps — NTM P/E (19.3x–25.2x)** | $174.27 | **$202.73** | $227.27 | 15% | $30.41 | -9.6% |
| *52-Week Trading Range (Reference Only)* | *$174.90* | *$224.21* | *$254.74* | *0%* | *$0.00* | *0.0%* |
| **Blended 12-Month Target Price** | **$169.79** | **$188.00** | **$207.58** | **100%** | **$188.00** | **-16.2%** |

*Note: Precedent M&A Transactions are assigned **0% weight** as strategic M&A is not a realistic catalyst for a $71B off-price leader. All projections tagged `[ASSUMPTION]`.*

---

## 2. WEIGHTED AVERAGE COST OF CAPITAL (WACC)

We compute WACC on the `WACC` tab strictly using **3-tranche gross capitalization weights (`E + D + P`)**—excluding ASC 842 operating lease liabilities ($3,899.4M as of Oct 31, 2026) from Debt because operating lease rent is already fully expensed in GAAP EBIT and Unlevered Free Cash Flow (avoiding double-counting):

| Component | Symbol | Value | Basis & Primary Source |
|---|---|---:|---|
| Risk-Free Rate (10Y US Treasury) | `Rf` | **4.94%** | Yahoo Finance `^TNX` closing yield on 2026-11-27 (`4.936%`) |
| Equity Beta (5Y Monthly vs. S&P 500) | `Beta` | **0.85** | 60-month monthly regression vs. `^GSPC` = `0.841`; Yahoo Finance 5Y Beta = `0.847` |
| US Equity Risk Premium | `ERP` | **5.00%** | Institutional US mature-market ERP `[ASSUMPTION]` |
| **Cost of Equity (CAPM)** | **`Ke`** | **9.19%** | `4.94% + 0.85 × 5.00%` |
| Pre-Tax Cost of Debt (Market Yield) | `Kd` | **5.74%** | `4.94%` 10Y UST + `80 bps` investment-grade credit spread (A2/BBB+) `[ASSUMPTION]` |
| Marginal Corporate Tax Rate | `T` | **24.50%** | FY2025 Form 10-K effective federal + state rate (`24.5%`) |
| **After-Tax Cost of Debt** | **`Kd(1-T)`** | **4.33%** | `5.74% × (1 - 24.50%)` |
| Equity Market Cap (`318.256M × $224.21`) | `E` | **$71,356.2M** | **98.59%** of Gross Capital (`$72,375.0M`) |
| Gross Financial Debt (Senior Notes) | `D` | **$1,018.8M** | **1.41%** of Gross Capital (Q3 FY26A 8-K: `$241.6M` curr + `$777.3M` LT) |
| Preferred Stock | `P` | **$0.0M** | **0.00%** of Gross Capital |
| **Weighted Average Cost of Capital** | **`WACC`** | **9.12%** | `98.59% × 9.19% + 1.41% × 4.33%` (Named Range `DCF_WACC`) |

---

## 3. DISCOUNTED CASH FLOW (DCF) VALUATION

### Explicit Forecast Horizon & Accounting Rigor (`FY2027E–FY2031E`)

Because the report date (2026-11-28) sits ten months into FY2026 (ending January 30, 2027), our explicit 5-year DCF discounts the **five full forward fiscal years `FY2027E–FY2031E`** directly linked from the 3-statement model. This cleanly avoids (1) double-counting 9M FY2026 cash flows already reflected in the October 31, 2026 cash balance (`$4,180.0M`), and (2) distorting Year 1 explicit UFCF with the non-recurring Q2 FY2026 `$253M` IEEPA tariff refund. Consistent with institutional best practices:
- **Stock-Based Compensation (`~0.78%` of revenue, `$215M–$274M/yr`) is treated as a real economic expense** inside GAAP EBIT/NOPAT (never added back to UFCF).
- **Mid-year discounting (`t - 0.5`: `0.5, 1.5, 2.5, 3.5, 4.5`)** is applied to explicit annual UFCFs and consistently to **Perpetuity Growth Terminal Value (`N - 0.5 = 4.5`)**.
- **Strict end-of-year discounting (`N = 5.0`)** is applied to **Exit Multiple Terminal Value**.

### Base Case Explicit Unlevered Free Cash Flow Schedule (`$M`, `[ASSUMPTION]`)

| Line Item ($M) | FY2027E | FY2028E | FY2029E | FY2030E | FY2031E | 5Y Total |
|---|---:|---:|---:|---:|---:|---:|
| Revenue | $27,562.8 | $29,445.9 | $31,323.6 | $33,247.5 | $35,178.2 | $156,758.1 |
| *YoY Growth (%)* | *+7.3%* | *+6.8%* | *+6.4%* | *+6.1%* | *+5.8%* | *+6.3% CAGR* |
| Operating Income (EBIT — SBC Expensed) | $3,610.7 | $3,916.3 | $4,228.7 | $4,554.9 | $4,819.4 | $21,130.0 |
| *EBIT Margin (%)* | *13.1%* | *13.3%* | *13.5%* | *13.7%* | *13.7%* | *13.5% avg* |
| Less: Cash Taxes on EBIT (24.3%) | ($877.4) | ($951.7) | ($1,027.6) | ($1,106.8) | ($1,171.1) | ($5,134.6) |
| **NOPAT** | **$2,733.3** | **$2,964.6** | **$3,201.1** | **$3,448.1** | **$3,648.3** | **$15,995.4** |
| Plus: Depreciation & Amortization | $620.2 | $662.5 | $704.8 | $748.1 | $791.5 | $3,527.1 |
| *Memo: EBITDA (SBC Expensed)* | *$4,230.9* | *$4,578.8* | *$4,933.5* | *$5,303.0* | *$5,610.9* | *$24,657.1* |
| Less: Capital Expenditures | ($992.3) | ($942.3) | ($939.7) | ($997.4) | ($1,020.2) | ($4,891.8) |
| Plus/(Less): Operating NWC Cash Inflow | $45.3 | $45.1 | $45.0 | $46.2 | $45.9 | $227.4 |
| **Unlevered Free Cash Flow (UFCF)** | **$2,406.5** | **$2,730.0** | **$3,011.2** | **$3,244.9** | **$3,465.5** | **$14,858.1** |
| Discount Factor (Mid-Year at 9.12%) | 0.9573 | 0.8773 | 0.8039 | 0.7367 | 0.6752 | — |
| **PV of Explicit UFCF** | **$2,303.7** | **$2,395.0** | **$2,420.8** | **$2,390.6** | **$2,339.7** | **$11,849.9** |

### Terminal Value & Complete Enterprise-to-Equity Bridge (Base Case)

- **Primary — Perpetuity Growth Method (`g = 2.75%`, strictly `< WACC 9.12%` and `<= 3.5%`):**
  - Undiscounted Terminal Value: `$3,465.5M × (1.0275) / (9.1216% - 2.7500%) = $55,885.1M` (implies `10.0x` FY2031E EBITDA)
  - PV of Terminal Value (Mid-Year `N - 0.5 = 4.5`): `$55,885.1M / (1.091216)^4.5 = $37,730.9M`
  - **Implied Enterprise Value:** `$11,849.9M + $37,730.9M = $49,580.7M`
  - **Terminal Value Concentration Disclosure:** PV of Terminal Value represents **76.1% of Implied EV** (above the `50%–70%` mature-company diagnostic benchmark). We intentionally retain our fundamental `WACC (9.12%)` and `g (2.75%)` rather than artificially tuning inputs: elevated TV weight reflects Ross's durable multi-decade compounding runway (still ~1,225 stores below its 3,600 domestic target) and a standard 5-year explicit window. We cross-check rigorously via Exit Multiple TV and Trading Comps below.
  - **Enterprise-to-Equity Bridge (Q3 FY2026A, Oct 31, 2026):**
    - Implied Enterprise Value: `$49,580.7M`
    - Less: Gross Financial Debt (Senior Notes, ex-leases): `-$1,018.8M`
    - Less: Preferred Stock & NCI: `$0.0M`
    - Plus: Unrestricted Cash & Equivalents: `+$4,180.0M` (Net Cash `+$3,161.1M` or `+$9.93/sh`)
    - **Implied Equity Value:** **`$52,741.9M`** ÷ **`318.256M`** diluted shares (`316.410M` basic + `1.846M` dilutive RSUs/PSAs + `0` options) = **`$165.72 / share`** (`-26.1%` vs. `$224.21`).
- **Cross-Check — Exit Multiple Method (`14.5x` FY2031E EBITDA, End-of-Year `N = 5.0` Discounting):**
  - Undiscounted Exit TV: `$5,610.9M × 14.5x = $81,358.4M` -> PV at `N = 5.0` (`0.6463`): **`$52,583.3M`** (`81.6%` of EV)
  - Implied EV: `$64,433.2M` -> Implied Equity Value: `$67,594.4M` -> **`$212.39 / share`** (`-5.3%` vs. `$224.21`). Notice that justifying `$212.39` requires an implied perpetual growth rate of **`4.66%`**—above long-term U.S. nominal GDP—highlighting how demanding current equity valuations are in a ~5% Treasury regime.

### Live 5×5 DCF Sensitivity Matrices (Centered on Base `WACC = 9.12%`, `g = 2.75%`, `Exit = 14.5x`)

**Table A: Perpetuity Growth DCF — Implied Share Price (`$`):**

| WACC \ Terminal `g` | 2.25% | 2.50% | **2.75%** | 3.00% | 3.25% |
|---|---:|---:|---:|---:|---:|
| **8.12%** | $181.48 | $187.75 | $194.61 | $202.14 | $210.44 |
| **8.62%** | $168.04 | $173.27 | $178.94 | $185.11 | $191.86 |
| **9.12% (Base)** | $156.56 | $160.97 | **[$165.72]** | $170.86 | $176.44 |
| **9.62%** | $146.64 | $150.40 | $154.43 | $158.77 | $163.45 |
| **10.12%** | $137.98 | $141.22 | $144.68 | $148.38 | $152.35 |

*Notice that even in the most bullish corner of the 5×5 perpetuity grid (`WACC = 8.12%`, `g = 3.25%`), implied value reaches `$210.44`—still `-6.1%` below `$224.21`!*

**Table B: Exit Multiple DCF — Implied Share Price (`$`):**

| WACC \ Exit EV/EBITDA | 12.5x | 13.5x | **14.5x** | 15.5x | 16.5x |
|---|---:|---:|---:|---:|---:|
| **8.12%** | $197.18 | $209.11 | $221.05 | $232.98 | $244.91 |
| **8.62%** | $193.34 | $205.00 | $216.66 | $228.32 | $239.98 |
| **9.12% (Base)** | $189.60 | $201.00 | **[$212.39]** | $223.78 | $235.18 |
| **9.62%** | $185.96 | $197.10 | $208.23 | $219.37 | $230.51 |
| **10.12%** | $182.41 | $193.30 | $204.18 | $215.07 | $225.96 |

---

## 4. COMPARABLE COMPANY ANALYSIS (`Comparable Companies` Tab)

We benchmark ROST against **7 public off-price and value-oriented U.S. retail peers** (`TJX`, `BURL`, `OLLI`, `FIVE`, `TGT`, `DG`, `DLTR`), computing Clean EV (`Market Cap + Gross Financial Debt ex-ASC 842 Leases - Cash`) consistently across every company (as of 2026-11-27 close):

| Company | Ticker | Clean EV ($M) | LTM Rev Gr | LTM EBITDA Margin | EV / LTM EBITDA | EV / NTM EBITDA | NTM P/E |
|---|---|---:|---:|---:|---:|---:|---:|
| The TJX Companies | `TJX` | $155,010 | +5.5% | 14.8% | 16.8x | 15.4x | 25.2x |
| Burlington Stores | `BURL` | $17,036 | +8.4% | 11.8% | 11.8x | 10.5x | 19.3x |
| Ollie's Bargain Outlet | `OLLI` | $5,302 | +9.1% | 15.1% | 12.5x | 10.7x | 18.6x |
| Five Below | `FIVE` | $10,656 | +22.9% | 18.5% | 10.8x | 9.2x | 19.3x |
| Target Corporation | `TGT` | $87,804 | +7.1% | 8.5% | 9.5x | 8.9x | 17.6x |
| Dollar General | `DG` | $33,612 | +5.2% | 8.1% | 9.5x | 9.0x | 16.6x |
| Dollar Tree | `DLTR` | $30,110 | +6.9% | 14.4% | 10.4x | 9.5x | 18.6x |
| **Maximum** | — | — | **+22.9%** | **18.5%** | **16.8x** | **15.4x** | **25.2x** |
| **75th Percentile** | — | — | **+8.8%** | **15.0%** | **12.2x** | **10.6x** | **19.3x** |
| **Median (All 7 Peers)** | — | — | **+7.1%** | **14.4%** | **10.8x** | **9.5x** | **18.6x** |
| **25th Percentile** | — | — | **+6.2%** | **10.2%** | **10.0x** | **9.1x** | **18.1x** |
| **Minimum** | — | — | **+5.2%** | **8.1%** | **9.5x** | **8.9x** | **16.6x** |
| *Pure-Play Off-Price Median (TJX/BURL/OLLI/FIVE)* | — | — | *+8.8%* | *15.0%* | *12.2x* | *10.6x* | *19.3x* |
| **Ross Stores (Subject — Adj. Ex-IEEPA / FY27E)** | **`ROST`** | **$68,195** | **+14.0%** | **15.0%** | **18.0x** | **16.1x** | **24.9x** |

**Relative Valuation Takeaway:** ROST currently trades at **18.0x LTM Adj. EV/EBITDA** (`16.1x` FY2027E EV/EBITDA) and **24.9x FY2027E P/E**—a massive **+52% to +70% premium** to the 7-peer median (`9.5x` NTM EV/EBITDA, `18.6x` NTM P/E) and even **above global off-price leader TJX** (`15.4x` NTM EV/EBITDA) despite TJX's superior global diversification and 2.5x revenue scale. While Ross legitimately deserves a substantial quality premium over mass/dollar retailers (reflecting its 15%+ EBITDA margin, zero e-commerce drag, and $3.16B net cash), applying a disciplined **13.0x–14.5x–16.0x NTM EV/EBITDA** range (`$182.75–$202.70–$222.64`) and **19.3x–22.5x–25.2x NTM P/E** range (`$174.27–$202.73–$227.27`) places fair relative value near **`~$203/share`**—still **`-9.6%` below** the current share price.

---

## 5. SCENARIO ANALYSIS (PROBABILITY-WEIGHTED CROSS-CHECK)

| Scenario | Probability | FY26E–31E Rev CAGR | FY31E Adj. EBIT Margin | DCF Perpetuity ($) | Blended Target ($) | Weighted Contrib. ($) |
|---|---:|---:|---:|---:|---:|---:|
| **Bear Case (`Case = 1`)** | 20% | 3.5% | 11.4% | $112.89 | **$141.79** | $28.36 |
| **Base Case (`Case = 2`)** | 60% | 6.5% | 13.7% | $165.72 | **$188.00** | $112.80 |
| **Bull Case (`Case = 3`)** | 20% | 8.7% | 15.5% | $208.22 | **$227.32** | $45.46 |
| **Probability-Weighted Expected Value** | **100%** | **6.3%** | **13.6%** | **$163.65** | **$186.62** | **$186.62** |

*Exact verification: `0.20 × $141.79 + 0.60 × $188.00 + 0.20 × $227.32 = $186.62` (within 0.7% of our `$188.00` 12M Target Price!). Risk/reward is distinctly asymmetric: Bull Case offers only `+1.4%` upside (`$227.32`), whereas Bear Case carries `-36.8%` downside (`$141.79`).*

---

## 6. UPCOMING CATALYSTS & KEY RISKS TO OUR SELL RATING

### Dated Catalysts (Next 12 Months)
1. **Q4 FY2026 Earnings & Initial FY2027 Guidance (Est. Early March 2027):** Critical test of whether management guides FY2027 comps back to Ross's historical 3%–4% range (potentially disappointing momentum buyers extrapolating FY2026's +11% 9M comps) and how Wall Street digests optically flat GAAP EPS comparisons lapping the `$0.60` IEEPA tariff refund.
2. **April 2027 Debt Maturity & Capital Return Update ($241.8M 4.70% Senior Notes):** Routine cash retirement of April 2027 notes + FY2027 dividend increase announcement (typically March).
3. **Randleman, NC Distribution Center Opening (FY2027):** Operational startup of Ross's ninth distribution center may create temporary 20–30 bps distribution-cost deleverage (mirroring the -25 bps FY2025 Buckeye, AZ DC startup headwind) before supporting Northeast store scaling.
4. **Macro Interest Rates & Trade Policy (Ongoing 2027):** Movement in the 10-Year Treasury yield (`4.94%`) and any new Congressional/Section 301 apparel tariffs directly drive both WACC and merchandise margins.

### Key Upside Risks to Our SELL Rating (What Could Prove Us Wrong)
1. **Sustained High-Single-Digit Comps (+6%–8% in FY2027):** If CEO Jim Conroy's brand-modernization and Northeast expansion sustain >5%–6% comps through FY2027 (matching our Bull Case), operating leverage could push EBIT margins above 14.5%–15.0% and support `$227+` fair value.
2. **Sharp Decline in 10-Year Treasury Yields (Toward 3.75%–4.00%):** Every `-100 bps` decline in WACC (from `9.12%` to `8.12%`) lifts our Perpetuity DCF by `+$28.89/share` (to `$194.61`) and lifts blended fair value toward `$210+`.
3. **Accelerated Store Growth & Multiple Sustainment:** Sustained `25x+` P/E multiples driven by defensive rotation into U.S.-centric quality retail during a broader consumer slowdown could keep ROST trading above intrinsic value for longer than 12 months.

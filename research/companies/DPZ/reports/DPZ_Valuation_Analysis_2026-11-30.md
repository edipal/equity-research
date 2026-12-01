# DRAFT — FOR INTERNAL ANALYST REVIEW ONLY (NOT INVESTMENT ADVICE)

# VALUATION ANALYSIS: Domino's Pizza, Inc. (NASDAQ: DPZ)

**Report Date:** November 30, 2026  
**Market Close Reference:** November 27, 2026 (`$358.30/share`)  
**SEC CIK:** `0001286681`  
**Prepared for Review By:** `[ANALYST NAME — REVIEW REQUIRED]`  
**Financial Model Source:** `research/companies/DPZ/models/DPZ_Financial_Model_2026-11-30.xlsx` (`1,411` live formulas; `0` errors; `0` uncached; Balance Sheet check `= 0.00` across Bear, Base, and Bull)

---

## 1. EXECUTIVE VALUATION SUMMARY & RATING

We initiate coverage on **Domino's Pizza, Inc. (`NASDAQ: DPZ`)** with a **`HOLD`** rating and a **12-month Price Target of `$407.00`** (blended unrounded `$406.97`), implying **`+13.6%` price appreciation** from the November 27, 2026 NASDAQ close of **`$358.30`** (`+15.8%` expected 12-month total shareholder return inclusive of the `$7.96/share` annualized forward dividend, or `2.2%` yield). Under our standardized institutional rating scale (`Buy >= +15.0%`, `Hold -10.0% to +15.0%`, `Sell <= -10.0%` 12-month expected price return), DPZ sits just below our `Buy` threshold.

| Headline Valuation Metric | Value | Source / Basis |
|---|---|---|
| **Rating** | **HOLD** | Standardized scale (`-10.0%` to `+15.0%` 12M price return) |
| **Current Share Price** | **`$358.30`** | NASDAQ Close, November 27, 2026 (Yahoo Finance) |
| **12-Month Target Price** | **`$407.00`** | Rounded from `$406.97` blended (50% Perp / 25% Exit / 25% Comps) |
| **Implied 12M Price Return / TSR** | **`+13.6%` / `+15.8%`** | Includes `$7.96/sh` (`2.2%`) FY2026E dividend yield |
| **52-Week Trading Range** | **`$282.00 – $442.35`** | Trailing 52 weeks through November 27, 2026 |
| **Fully Diluted Shares (TSM)** | **`33.154M`** | `32.896M` Basic + `0.228M` RSUs + `0.030M` TSM ITM Options |
| **Market Capitalization** | **`$11,879.0M`** (`$11.88B`) | `$358.30 × 33.154M` diluted shares |
| **Total Gross Financial Debt** | **`$4,885.9M`** | Q3 FY2026 10-Q Current + LT Debt (excl. `$235.9M` ASC 842 op leases) |
| **Less: Unrestricted Cash** | **`$229.0M`** | Q3 FY2026 10-Q Unrestricted Cash ONLY (excl. `$168.0M` Restricted & `$98.0M` Ad Fund) |
| **Less: Non-Operating Investments** | **`$15.2M`** | Q3 FY2026 10-Q Level 1 fair value of DPC Dash (HKEX: 1405) stake |
| **Current Enterprise Value (EV)** | **`$16,520.7M`** (`$16.52B`) | `$11,879.0M + $4,885.9M - $229.0M - $15.2M` |
| **LTM / FY2027E EV / EBITDA** | **`15.2x` / `13.9x`** | LTM GAAP EBITDA `$1,089.0M` / FY2027E GAAP EBITDA `$1,186.4M` |
| **LTM / FY2027E P / E** | **`19.6x` / `16.9x`** | LTM Diluted EPS `$18.24` / FY2027E Diluted EPS `$21.21` |
| **WACC / Terminal `g` / Exit Multiple** | **`8.28%` / `2.50%` / `16.0x`** | Gross-cap WACC (`E + D + P`), EOY discounting `[ASSUMPTION]` |

**Core Valuation Takeaway:** Following Berkshire Hathaway's full Q1 2026 liquidation (`3.35M` shares) and a cyclical deceleration in U.S. same-store sales (`+0.4%` in 9M FY2026) due to low-income consumer basket compression, DPZ has de-rated to `13.9x` FY2027E EV/EBITDA and `16.9x` FY2027E P/E—a meaningful discount to QSR franchisor peers (`16.8x` median EV/EBITDA; `20.7x` median NTM P/E). On an intrinsic cash-flow basis, however, elevated 10-year Treasury yields (`^TNX = 4.94%`) and Domino's approaching **`$1,319.0M` July 2027 securitized debt maturity wall** (rolling fixed `4.12%–4.33%` coupons into `~5.85%` refinancing rates) push WACC to **`8.28%`** and anchor our Perpetuity Growth DCF right near current market value (`$354.94/share`). Blending intrinsic Perpetuity DCF (`50%`), Exit Multiple DCF (`25%`, `$468.40`), and Trading Comparables (`25%`, `$449.59`) yields a balanced **`$407.00`** target (`+13.6%`), supporting a patient **`HOLD`** while awaiting either a clearer U.S. SSS re-acceleration above `+2.5%`, clean execution of the July 2027 ABS refinancing, or a more opportunistic entry below `$350`.

---

## 2. WEIGHTED AVERAGE COST OF CAPITAL (WACC)

We compute DPZ's discount rate strictly on a **gross-capitalization basis (`E + D + P`)**—never net debt—linking Market Cap (`E`), Total Gross Financial Debt (`D`, excluding ASC 842 operating lease liabilities), and Preferred Stock (`P = $0.0M`) directly from the Q3 FY2026 balance sheet and `DCF` tab (`WACC` tab):

| WACC Component | Value | Basis / Citation |
|---|---|---|
| Risk-Free Rate (`Rf`) | **`4.94%`** (`4.936%`) | 10-Year U.S. Treasury Yield (`^TNX`) Close, Nov 27, 2026 |
| Raw 5-Year Monthly Beta | `0.967` | Yahoo Finance 5-Year Monthly Regression vs. S&P 500 |
| Blume-Adjusted Beta | **`0.98`** (`0.978`) | `=(2/3) × 0.967 + (1/3) × 1.000` |
| Equity Risk Premium (`ERP`) | **`5.00%`** | Institutional U.S. equity risk premium `[ASSUMPTION]` |
| **Cost of Equity (`Ke`)** | **`9.83%`** (`9.826%`) | `4.936% + 0.978 × 5.00%` |
| Securitized Debt Embedded Coupon (Memo) | `3.82%` | Weighted-avg coupon across 7 fixed-rate WBS tranches (`$4,766.1M` par) |
| WBS ABS Credit Spread over 10Y UST | `0.91%` (`91 bps`) | Anchored to Sep 2025 7Y ABS Notes (`5.217%`) + UST move `[ASSUMPTION]` |
| **Pre-Tax Marginal Cost of Debt (`Kd`)** | **`5.85%`** | `4.936% + 0.914%` (marginal refinancing yield; strictly `> Rf`) |
| Marginal Corporate Tax Rate | `22.50%` | `21.0%` U.S. Federal + `1.5%` net state (9M FY2026 ETR `22.4%`) `[ASSUMPTION]` |
| **After-Tax Cost of Debt** | **`4.53%`** (`4.534%`) | `5.85% × (1 - 22.50%)` |
| Equity Market Value (`E`) / Weight | `$11,879.0M` / **`70.86%`** | `E / (E + D + P)` where Total Cap = `$16,764.9M` |
| Total Gross Financial Debt (`D`) / Weight | `$4,885.9M` / **`29.14%`** | `D / (E + D + P)` (excl. `$235.9M` ASC 842 op leases) |
| Preferred Stock (`P`) / Weight | `$0.0M` / **`0.00%`** | Zero preferred stock outstanding (Q3 FY2026 10-Q) |
| **Gross-Capitalization WACC** | **`8.28%`** (`8.284%`) | `70.86% × 9.826% + 29.14% × 4.534%` |

**Why Marginal `Kd` (`5.85%`) vs. Embedded Coupon (`3.82%`):** While Domino's legacy 2017–2021 fixed-rate asset-backed securitization notes carry an attractive `3.82%` weighted-average coupon (`$182.3M` contractual cash interest across `$4,766.1M` par), corporate WACC must reflect the *current marginal cost of capital* rather than historical sunk coupons (using `3.82%` below the `4.94%` risk-free rate would understate debt risk). In our Income Statement, by contrast, projected interest expense models the exact step-up from DPZ's legacy `4.08%` effective GAAP borrowing rate in FY2026E to `5.25%` by FY2031E as the `$1,319.0M` July 2027 notes and subsequent 2028–2031 tranches refinance.

---

## 3. DISCOUNTED CASH FLOW (DCF) VALUATION

### 3.1 Explicit 5-Year Unlevered Free Cash Flow Projections (`FY2027E – FY2031E`, Base Case)

Explicit UFCF lines flow via live cross-sheet links directly from our integrated 3-statement model (`Income Statement`, `Cash Flow Statement`, `Balance Sheet`), with **Stock-Based Compensation (`~0.9%` of revenue, `$46M–$58M/yr`) strictly expensed inside GAAP EBIT and UFCF** and operating lease rent fully expensed in EBIT. We apply **End-of-Year (EOY) discounting (`t = 1, 2, 3, 4, 5`)** starting from year-end FY2026 (34 days from our November 30, 2026 report date):

| UFCF Line Item (`$M`) | FY2026E (Base) | FY2027E (`t=1`) | FY2028E (`t=2`) | FY2029E (`t=3`) | FY2030E (`t=4`) | FY2031E (`t=5`) | 5Y CAGR / Sum |
|---|---:|---:|---:|---:|---:|---:|---:|
| Total Consolidated Revenue | `$5,108.2` | `$5,334.2` | `$5,617.5` | `$5,906.3` | `$6,197.0` | `$6,486.8` | `+4.9%` |
| **GAAP EBIT (SBC Strictly Expensed)** | `$1,028.8` | `$1,090.4` | `$1,172.1` | `$1,254.1` | `$1,337.6` | `$1,416.2` | `+6.6%` |
| Less: Cash Taxes on EBIT (`22.5%`) `[ASSUMPTION]` | `($231.5)` | `($245.3)` | `($263.7)` | `($282.2)` | `($301.0)` | `($318.6)` | — |
| **NOPAT** | `$797.3` | `$845.1` | `$908.4` | `$971.9` | `$1,036.6` | `$1,097.5` | `+6.6%` |
| Plus: Depreciation & Amortization (`1.8%` Rev) | `$91.9` | `$96.0` | `$101.1` | `$106.3` | `$111.5` | `$116.8` | — |
| *Memo: GAAP EBITDA (SBC Expensed)* | *`$1,120.8`* | *`$1,186.4`* | *`$1,273.2`* | *`$1,360.4`* | *`$1,449.1`* | *`$1,532.9`* | *`+6.5%`* |
| Less: Capital Expenditures (`2.2%–2.3%` Rev) | `($112.4)` | `($122.7)` | `($129.2)` | `($129.9)` | `($136.3)` | `($142.7)` | — |
| Less: Increase / (Plus: Decrease) in NWC | `$4.4` | `($3.0)` | `($3.5)` | `($3.6)` | `($3.6)` | `($3.6)` | — |
| **Unlevered Free Cash Flow (UFCF)** | **`$781.3`** | **`$815.4`** | **`$876.7`** | **`$944.7`** | **`$1,008.2`** | **`$1,068.0`** | **`$4,713.0`** |
| EOY Discount Factor (`WACC = 8.28%`) | — | `0.9235` | `0.8529` | `0.7876` | `0.7274` | `0.6717` | — |
| **Present Value of Explicit UFCF** | — | **`$753.0`** | **`$747.7`** | **`$744.1`** | **`$733.3`** | **`$717.4`** | **`$3,695.5`** |

### 3.2 Terminal Value, Diagnostic Disclosure & Enterprise-to-Equity Bridge

| Valuation Bridge Component (`$M` except per-share) | Perpetuity Growth (`g = 2.50%`) | Exit Multiple (`16.0x` FY31E EBITDA) |
|---|---:|---:|
| PV of 5-Year Explicit UFCFs (`FY2027E–FY2031E`, EOY) | `$3,695.5` | `$3,695.5` |
| Undiscounted Terminal Value (`FY2031E`) | `$18,928.5` | `$24,527.1` |
| **PV of Terminal Value (EOY Discounted at `t = 5`)** | **`$12,713.7`** | **`$16,474.1`** |
| **Implied Enterprise Value (EV)** | **`$16,409.2`** | **`$20,169.6`** |
| *Terminal Value % of EV (Diagnostic Disclosure)* | *`77.5%`* | *`81.7%`* |
| *Cross-Check: Implied Terminal Exit Multiple / Implied `g`* | *`12.3x` FY31E EBITDA* | *`3.77%` implied `g`* |
| Less: Total Gross Financial Debt (Q3 FY2026; excl. ASC 842 leases) | `($4,885.9)` | `($4,885.9)` |
| Less: Preferred Stock & Non-Controlling Interest | `$0.0` | `$0.0` |
| Plus: Unrestricted Cash & Cash Equivalents (Strictly excl. Restricted & Ad Fund) | `$229.0` | `$229.0` |
| Plus: Non-Operating Equity Investments (DPC Dash Fair Value) | `$15.2` | `$15.2` |
| **Implied Equity Value** | **`$11,767.5`** | **`$15,527.9`** |
| Fully Diluted Shares Outstanding (TSM, M) | `33.154M` | `33.154M` |
| **Implied Share Price (`$/share`)** | **`$354.94`** | **`$468.40`** |
| **Implied Upside / (Downside) vs. `$358.30`** | **`-0.9%`** | **`+30.7%`** |

**Terminal Value Concentration Diagnostic (`77.5%` of EV):** Under our fundamental WACC (`8.28%`) and conservative long-term terminal growth rate (`2.50%`), the PV of Terminal Value accounts for `77.5%` of implied Enterprise Value—above the `50%–70%` mature-company diagnostic benchmark flagged by `validate_dcf.py`. In strict accordance with valuation discipline, we **do not** artificially tune WACC or `g` to compress this ratio. Rather, high terminal value weight is economically intrinsic to a capital-light, `99.2%`-franchised global QSR compounder with `~6.5%` 5-year EBITDA CAGR and low CapEx intensity (`2.2%` of sales), where steady-state franchise cash flows persist for decades. Notably, our Perpetuity Growth TV implies a conservative **`12.3x` FY2031E EBITDA exit multiple**—well below DPZ's current `15.2x` LTM EV/EBITDA and the `16.8x` QSR peer median—explaining why the Perpetuity DCF (`$354.94`) sits meaningfully below the `16.0x` Exit Multiple DCF (`$468.40`) and Trading Comps (`$449.59`).

**Strict Liquidity & Debt Bridge Hygiene:** Domino's Q3 FY2026 balance sheet holds `$168.0M` of securitization `Restricted cash and cash equivalents` (earmarked for debt service/interest reserves under the Master Issuer indenture) and `$98.0M` of `Advertising fund assets, restricted` (offset by `$96.6M` of DNAF liabilities). We **strictly exclude both restricted pools** from unrestricted cash, crediting only the **`$229.0M`** of unrestricted corporate cash and **`$15.2M`** of Level 1 DPC Dash shares. Similarly, we exclude `$235.9M` of ASC 842 operating lease liabilities from Gross Financial Debt (`$4,885.9M`) because operating lease rent is already fully expensed in GAAP EBIT and UFCF, preventing double-counting.

### 3.3 5×5 Live-Formula DCF Sensitivity Analysis (`WACC × Terminal g` & `WACC × Exit Multiple`)

**Table A — Implied Share Price (`$/share`): WACC vs. Terminal Growth Rate (`g`)** *(Base center cell **`$354.94`**)*

| WACC \ Terminal `g` | `1.50%` | `2.00%` | **`2.50%` (Base)** | `3.00%` | `3.50%` |
|---|---:|---:|---:|---:|---:|
| **`7.28%`** (`-100 bps`) | `$372.36` | `$412.15` | `$460.25` | `$519.58` | `$594.60` |
| **`7.78%`** (`-50 bps`) | `$330.71` | `$363.55` | `$402.60` | **`$449.82`** *(High)* | `$508.06` |
| **`8.28%` (Base)** | `$295.22` | `$322.70` | **`$354.94`** *(Base)* | `$393.28` | `$439.63` |
| **`8.78%`** (`+50 bps`) | `$264.61` | **`$287.89`** *(Low)* | `$314.87` | `$346.52` | `$384.16` |
| **`9.28%`** (`+100 bps`) | `$237.95` | `$257.87` | `$280.72` | `$307.21` | `$338.29` |

**Table B — Implied Share Price (`$/share`): WACC vs. Terminal Exit EV/EBITDA Multiple** *(Base center cell **`$468.40`**)*

| WACC \ Exit Multiple | `14.0x` | `15.0x` | **`16.0x` (Base)** | `17.0x` | `18.0x` |
|---|---:|---:|---:|---:|---:|
| **`7.28%`** (`-100 bps`) | `$430.06` | `$462.59` | `$495.12` | `$527.66` | `$560.19` |
| **`7.78%`** (`-50 bps`) | `$418.01` | `$449.79` | `$481.58` | **`$513.36`** *(High)* | `$545.15` |
| **`8.28%` (Base)** | `$406.28` | `$437.34` | **`$468.40`** *(Base)* | `$499.46` | `$530.51` |
| **`8.78%`** (`+50 bps`) | `$394.86` | **`$425.21`** *(Low)* | `$455.56` | `$485.92` | `$516.27` |
| **`9.28%`** (`+100 bps`) | `$383.75` | `$413.41` | `$443.07` | `$472.74` | `$502.40` |

---

## 4. COMPARABLE COMPANY ANALYSIS

We benchmark Domino's against **9 publicly traded QSR, pizza, and scale restaurant peers** (as of November 27, 2026 market close; source: SEC filings and Yahoo Finance):

| Company (Ticker) | Price (`$`) | Mkt Cap (`$M`) | EV (`$M`) | LTM Rev (`$M`) | Rev Growth | LTM EBITDA (`$M`) | EBITDA Margin | EV / LTM Rev | EV / LTM EBITDA | P/E (LTM) | P/E (NTM) |
|---|---:|---:|---:|---:|---:|---:|---:|---:|---:|---:|---:|
| McDonald's (`MCD`) | `$282.62` | `$199,469` | `$252,819` | `$27,782` | `+1.1%` | `$15,075` | `54.3%` | `9.1x` | `16.8x` | `22.4x` | `20.7x` |
| Yum! Brands (`YUM`) | `$166.97` | `$44,791` | `$55,437` | `$8,797` | `+3.8%` | `$3,060` | `34.8%` | `6.3x` | `18.1x` | `13.4x` | `24.9x` |
| Restaurant Brands (`QSR`) | `$76.66` | `$26,705` | `$41,367` | `$9,775` | `+3.1%` | `$2,947` | `30.1%` | `4.2x` | `14.0x` | `16.8x` | `17.3x` |
| The Wendy's Co. (`WEN`) | `$8.75` | `$1,673` | `$5,352` | `$2,201` | `-0.5%` | `$425` | `19.3%` | `2.4x` | `12.6x` | `17.5x` | `17.6x` |
| Wingstop (`WING`) | `$156.75` | `$4,241` | `$5,412` | `$730` | `+5.3%` | `$237` | `32.4%` | `7.4x` | `22.9x` | `34.8x` | `31.3x` |
| Papa John's (`PZZA`) | `$20.89` | `$688` | `$1,575` | `$1,914` | `-10.5%` | `$205` | `10.7%` | `0.8x` | `7.7x` | `27.5x` | `20.4x` |
| Chipotle (`CMG`) | `$37.32` | `$47,209` | `$51,905` | `$12,714` | `+9.6%` | `$2,261` | `17.8%` | `4.1x` | `23.0x` | `34.2x` | `28.2x` |
| Darden (`DRI`) | `$243.26` | `$27,523` | `$35,893` | `$13,367` | `+5.1%` | `$2,142` | `16.0%` | `2.7x` | `16.8x` | `23.6x` | `19.6x` |
| Starbucks (`SBUX`) | `$108.80` | `$124,043` | `$142,615` | `$37,911` | `-4.5%` | `$5,746` | `15.2%` | `3.8x` | `24.8x` | `48.8x` | `29.2x` |
| **Maximum** | — | — | — | — | **`+9.6%`** | — | **`54.3%`** | **`9.1x`** | **`24.8x`** | **`48.8x`** | **`31.3x`** |
| **75th Percentile** | — | — | — | — | **`+5.1%`** | — | **`32.4%`** | **`6.3x`** | **`22.9x`** | **`34.2x`** | **`28.2x`** |
| **Peer Median** | — | — | — | — | **`+3.1%`** | — | **`19.3%`** | **`4.1x`** | **`16.8x`** | **`23.6x`** | **`20.7x`** |
| **25th Percentile** | — | — | — | — | **`-0.5%`** | — | **`16.0%`** | **`2.7x`** | **`14.0x`** | **`17.5x`** | **`19.6x`** |
| **Minimum** | — | — | — | — | **`-10.5%`** | — | **`10.7%`** | **`0.8x`** | **`7.7x`** | **`13.4x`** | **`17.3x`** |
| **Domino's Pizza (`DPZ`)** | **`$358.30`** | **`$11,879`** | **`$16,521`** | **`$5,066`** | **`+2.6%`** | **`$1,089`** | **`21.5%`** | **`3.3x`** | **`15.2x`** | **`19.6x`** | **`16.9x`** |

**Relative Valuation Takeaways:**
- Domino's trades at **`15.2x` LTM EV/EBITDA** (`13.9x` FY2027E) and **`16.9x` FY2027E P/E**—a `1.6x` turn EV/EBITDA discount and `3.8x` turn P/E discount to QSR/restaurant peer medians (`16.8x` EV/EBITDA, `20.7x` NTM P/E)—despite delivering `21.5%` consolidated GAAP EBITDA margins (above the `19.3%` peer median even *with* low-margin Supply Chain dough sales and zero-margin DNAF pass-throughs) and commanding `#1` U.S. QSR pizza market share (`23.3%`, vs. struggling direct pizza peer `PZZA` at `10.7%` EBITDA margin and `-10.5%` sales growth).
- Applying peer 25th / Median / 75th quartiles to DPZ's FY2027E metrics (`$1,186.4M` EBITDA; `$21.21` Diluted EPS) yields:
  - **EV / EBITDA (`14.0x / 16.8x / 22.9x`):** Low **`$362.53`** | Base **`$460.15`** | High **`$678.90`**
  - **Forward P/E (`19.6x / 20.7x / 28.2x`):** Low **`$416.01`** | Base **`$439.03`** | High **`$598.06`**
  - **Blended Trading Comps (50/50):** Low **`$389.27`** | Base **`$449.59`** | High **`$638.48`**

---

## 5. BLENDED 12-MONTH PRICE TARGET & SCENARIO RECONCILIATION

We weight standalone intrinsic cash flows at **`75%`** (`50%` DCF Perpetuity Growth + `25%` DCF Exit Multiple) and relative market valuation at **`25%`** (Trading Comparables). Precedent M&A transactions are excluded (`0%` weight) because a strategic takeover of Domino's is unlikely given its `$16.5B` enterprise value and whole-business securitization covenants.

| Valuation Methodology | Low (`$`) | Base (`$`) | High (`$`) | Weight | Weighted Base (`$`) | Range Basis |
|---|---:|---:|---:|---:|---:|---|
| **DCF — Perpetuity Growth (`g = 2.50%`)** | `$287.89` | `$354.94` | `$449.82` | `50%` | `$177.47` | `±50 bps` WACC & `±50 bps` `g` |
| **DCF — Exit Multiple (`16.0x` FY31E EBITDA)** | `$425.21` | `$468.40` | `$513.36` | `25%` | `$117.10` | `±50 bps` WACC & `±1.0x` Multiple |
| **Trading Comparables (50% EV/EBITDA + 50% P/E)** | `$389.27` | `$449.59` | `$638.48` | `25%` | `$112.40` | 9-peer 25th / Median / 75th |
| **Blended 12-Month Implied Value (Unrounded)** | **`$347.57`** | **`$406.97`** | **`$512.87`** | **`100%`** | **`$406.97`** | **Rounded Target: `$407.00` (`+13.6%`)** |

### Bear / Base / Bull Probability-Weighted Cross-Check

Toggling the single workbook `Case` selector (`1=Bear, 2=Base, 3=Bull`) recalculates all 3 statements, debt/cash schedules, and valuation bridges simultaneously (Balance Sheet check `= 0.00` in every case):

| Scenario | Prob. | FY26E–31E Rev CAGR | FY27E EPS | FY31E EBITDA Margin | DCF Perp (`$`) | DCF Exit (`$`) | Comps (`$`) | Blended Price (`$`) | Weighted Contrib. |
|---|---:|---:|---:|---:|---:|---:|---:|---:|---:|
| **Bear Case (Case 1)** | `20%` | `+2.6%` | `$18.52` | `21.5%` | `$228.92` | `$302.37` | `$397.31` | **`$289.38`** (`-19.3%`) | `$57.88` |
| **Base Case (Case 2)** | `60%` | `+4.9%` | `$21.21` | `23.6%` | `$354.94` | `$468.40` | `$449.59` | **`$406.97`** (`+13.6%`) | `$244.18` |
| **Bull Case (Case 3)** | `20%` | `+7.0%` | `$23.51` | `24.7%` | `$487.32` | `$640.51` | `$492.65` | **`$526.95`** (`+47.1%`) | `$105.39` |
| **Probability-Weighted EV** | **`100%`** | — | — | — | — | — | — | — | **`$407.45`** |

The probability-weighted expected value (**`$407.45`**) aligns within `$0.45` (`0.1%`) of our **`$407.00`** blended 12-month Price Target, confirming balanced risk/reward (`~2.4x` Bull/Bear upside-to-downside skew from `$358.30`, tempered by near-term earnings/refinancing visibility).

---

## 6. KEY CATALYSTS & VALUATION RISKS

### Upcoming Catalysts (Next 12 Months)
1. **Q4 FY2026 Earnings & FY2027 Guidance (Expected Late February 2027):** First full-year report under CEO Joe Jordan; critical read on Q4 U.S. SSS recovery (`+0.8%` FY26E Base), "The Domino" individual-occasion traction on DoorDash/Uber Eats, and FY2027 U.S. net store opening guidance (`150+` Base vs. lowered FY26 `125–150`).
2. **Annual Meeting & Executive Chairman Transition (April 2027):** Former CEO Russell Weiner formally succeeds retiring Executive Chairman David Brandon, cementing board continuity.
3. **`$1,319.0M` Whole-Business Securitization Refinancing (H1 2027, Ahead of July 2027 ARD):** Refinancing of the `$940.0M` 2017 Ten-Year Notes (`4.118%`) and `$379.0M` 2018 9.25-Year Notes (`4.328%`) is the single largest financial-market catalyst of 2027; locking in an all-in coupon `<5.50%` and clarifying leverage targets (`~4.0x–4.5x`) would remove a primary multiple overhang.
4. **DomOS & AI Store Orchestration National Rollout (Mid-to-Late 2027):** Proof of store-level labor savings and franchisee EBITDA recovery (`>$165K` avg U.S. store EBITDA) to re-accelerate domestic unit openings toward `175+`.

### Primary Downside & Upside Risks
- **Downside Risks (Toward Bear `$289`):** (1) Protracted low-income consumer check compression keeping U.S. SSS `< +1.0%`; (2) Credit spread widening or Treasury yields `>5.5%` lifting July 2027 ABS refinancing coupons above `6.5%` (every `+100 bps` in WACC reduces Perpetuity DCF by `~$79/sh`); (3) Deeper store closures at international master franchisee Domino's Pizza Enterprises (DPE); (4) Dairy/cheese commodity spikes compressing franchisee store-level margins and stalling new builds.
- **Upside Risks (Toward Bull `$527`):** (1) DoorDash + Uber Eats surpassing `$1.0B+` incremental retail sales ahead of schedule alongside "The Domino" check lift driving U.S. SSS `>= +4.0%`; (2) Faster international turnaround in China (DPC Dash), India (Jubilant), and DPE; (3) U.S. 10-year Treasury yields retreating toward `4.0%`, reducing WACC by `50–100 bps` and unlocking `+$40–$95/share` of DCF expansion.

---

*DISCLAIMER: DRAFT — FOR INTERNAL ANALYST REVIEW ONLY (NOT INVESTMENT ADVICE). All forward projections and valuation parameters are tagged `[ASSUMPTION]` and staged solely for internal analyst review pending human sign-off.*

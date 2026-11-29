**DRAFT — FOR INTERNAL ANALYST REVIEW ONLY (NOT INVESTMENT ADVICE)**

# VALUATION ANALYSIS: STRYKER CORPORATION (NYSE: SYK)

- **Date:** November 28, 2026
- **Prepared for Review By:** `[ANALYST NAME — REVIEW REQUIRED]`
- **Rating:** **HOLD** *(Standardized Scale: Buy >= +15.0%, Hold -10.0% to +15.0%, Sell <= -10.0%)*
- **Current Share Price (Close November 27, 2026):** **$334.27** (52-Week Range: `$267.00 – $389.33`)
- **12-Month Price Target:** **$361.00** (`+8.0%` Capital Upside | `+9.0%` Total Return incl. `1.1%` Dividend Yield)
- **Valuation Range (Low / Base / High):** **`$315.58 – $360.55 – $410.12`** (Bear/Base/Bull Targets: **`$278.26 / $360.55 / $431.33`**)
- **Model File:** `research/companies/SYK/models/SYK_Financial_Model_2026-11-28.xlsx` (9 tabs; verified via `recalc_xlsx.py` — 0 errors, 1,489 live formulas, 0 uncached — and `validate_dcf.py` — `PASS`)

---

## 1. EXECUTIVE VALUATION SUMMARY & RATING RATIONALE

We initiate coverage of **Stryker Corporation (NYSE: SYK)** with a **HOLD** rating and a **12-month Price Target of $361.00**, representing **+8.0% capital appreciation** (`+9.0%` total return including the `$3.52/sh` annualized dividend) from the November 27, 2026 closing price of `$334.27`.

Stryker possesses one of the widest economic moats in global MedTech — anchored by 3,000+ installed Mako robotic systems, an unmatched turnkey Ambulatory Surgery Center (ASC) product suite, durable ~9% organic growth in MedSurg & Neurotechnology, and fresh optionality in soft-tissue robotics via its October 2026 CMR Surgical alliance. However, following the post-Q3 2026 pullback (~10% drop on lowered full-year 2026 organic growth guidance of 6.5%–7.0% and Adjusted EPS of `$14.80–$14.90`), the shares at `$334.27` (`20.5x` FY2027E Adjusted P/E and `18.9x` LTM Adjusted EV/EBITDA) trade broadly in line with intrinsic fair value in a **4.94% 10-year U.S. Treasury rate environment (`WACC = 8.35%`)**. Near-term overhangs — U.S./EMEA hip and knee market deceleration (~2.5% growth amid payer prior-authorization friction), Peripheral Vascular/Inari supply constraints (`$293M` Q3 2026 goodwill impairment), residual ERP/post-cyber operational friction, and the January 1, 2027 CEO transition from Kevin Lobo to Spencer Stiles — limit immediate multiple expansion. On a risk-adjusted basis, we view **`$310–$315/sh`** (where implied upside clears our `+15%` Buy hurdle) as a more compelling entry point for long-term accumulation.

### Multi-Methodology Valuation Reconciliation (50% Intrinsic DCF / 50% Relative Comps)

| Valuation Methodology | Low ($/sh) | Base ($/sh) | High ($/sh) | Weight | Weighted Base ($) | Implied Return |
|---|---:|---:|---:|---:|---:|---:|
| **DCF — Perpetuity Growth** (`WACC 8.35%`, `g 3.00%`) | `$308.10` | **`$352.84`** | `$412.12` | 30% | `$105.85` | +5.6% |
| **DCF — Exit EV/EBITDA Multiple** (`16.5x` FY31E EBITDA) | `$361.56` | **`$390.68`** | `$420.99` | 20% | `$78.14` | +16.9% |
| **Trading Comps — NTM EV/Adj. EBITDA** (`15.0x–20.0x`, Base `17.5x`) | `$293.92` | **`$347.96`** | `$402.00` | 25% | `$86.99` | +4.1% |
| **Trading Comps — NTM Adjusted P/E** (`19.0x–25.0x`, Base `22.0x`) | `$309.44` | **`$358.30`** | `$407.16` | 25% | `$89.57` | +7.2% |
| *Trading Comps — NTM EV/Revenue (`4.5x–6.0x`, Cross-Check)* | *`$310.17`* | *`$363.13`* | *`$423.66`* | *0%* | *`$0.00`* | *+8.6%* |
| *52-Week Trading Range (Reference Only)* | *`$267.00`* | *`$334.27`* | *`$389.33`* | *0%* | *`$0.00`* | *0.0%* |
| **Blended 12-Month Target Price** | **`$315.58`** | **`$360.55`** | **`$410.12`** | **100%** | **`$360.55`** | **+7.9%** |
| **Rounded 12-Month Target Price** | — | **`$361.00`** | — | — | — | **+8.0% (HOLD)** |

*(Note: Precedent M&A transactions are omitted from target weighting [0% weight] as Stryker is a `$127B+` strategic acquirer rather than a takeover candidate. Source: Internal draft model `SYK_Financial_Model_2026-11-28.xlsx`, `Valuation Summary` tab.)*

---

## 2. DISCOUNTED CASH FLOW (DCF) VALUATION

### A. Weighted Average Cost of Capital (WACC = 8.35%)

We compute WACC using **3-tranche gross capitalization weights (`E + D + P`)** per institutional standards (never `Net Debt / EV`, excluding ASC 842 operating lease liabilities from debt since lease rent is expensed in EBIT/UFCF):

| WACC Component | Value | Source & Methodology |
|---|---:|---|
| Risk-Free Rate (`Rf`) | **4.94%** | 10-Year US Treasury Yield (`^TNX` close November 27, 2026: `4.936%`, Yahoo Finance) |
| Equity Beta (`β`) | **0.774** | 5-Year Monthly Beta vs. S&P 500 (Yahoo Finance, November 27, 2026) |
| Equity Risk Premium (`ERP`) | **5.00%** | `[ASSUMPTION]` Institutional U.S. ERP calibrated to ~5% risk-free rate regime |
| **Cost of Equity (`Ke`)** | **8.81%** | `4.94% + 0.774 × 5.00%` |
| Pre-Tax Marginal Cost of Debt (`Kd`) | **5.65%** | 4.94% 10Y UST + ~71 bps A-/Baa1 credit spread (2035 senior note issued at 5.20%; Q3 2026 10-Q Note 8) |
| Marginal Corporate Tax Rate (`t`) | **23.00%** | 21.0% US Federal statutory + ~2.0% net state tax rate (FY2025 10-K Note 11) |
| **After-Tax Cost of Debt** | **4.35%** | `5.65% × (1 - 23.0%)` |
| Market Value of Equity (`E`) | **$128,558M** | `$334.27 × 384.59M` TSM fully diluted shares (`89.59%` weight) |
| Total Gross Debt (`D`) | **$14,930M** | Q3 2026 10-Q (`$754M` ST + `$14,176M` LT; `10.41%` weight) |
| Preferred Stock (`P`) | **$0M** | Q3 2026 10-Q (`0.00%` weight; NCI `$0M`) |
| **Weighted Average Cost of Capital (WACC)** | **8.35%** | `(89.59% × 8.81%) + (10.41% × 4.35%)` |

### B. 5-Year Unlevered Free Cash Flow (UFCF) Forecast (FY2027E–FY2031E)

Because FY2026 is ~92% elapsed as of November 28, 2026 (Q3 2026 actuals already reported), our explicit 5-year DCF discounts **FY2027E–FY2031E** cash flows using the **mid-year convention (`t = 0.5, 1.5, 2.5, 3.5, 4.5`)** from the Q3 2026 balance-sheet bridge. All UFCF lines link live to the integrated 3-statement model, with **Stock-Based Compensation (`~1.0%` of revenue) retained as a real economic expense in GAAP EBIT**:

| Base Case UFCF Bridge ($M) `[ASSUMPTION]` | FY2026E (Base) | FY2027E | FY2028E | FY2029E | FY2030E | FY2031E | 5Y Total / CAGR |
|---|---:|---:|---:|---:|---:|---:|---:|
| **Net Sales** | `$26,878` | `$29,029` | `$31,422` | `$33,897` | `$36,389` | `$38,891` | **7.7% CAGR** |
| **GAAP Operating Income (EBIT)** | `$5,367` | `$6,704` | `$7,669` | `$8,709` | `$9,683` | `$10,694` | **14.8% CAGR** |
| *GAAP EBIT Margin (%)* | *20.0%* | *23.1%* | *24.4%* | *25.7%* | *26.6%* | *27.5%* | *25.5% Avg* |
| Less: Cash Taxes on EBIT | `($993)` | `($1,173)` | `($1,342)` | `($1,568)` | `($1,743)` | `($1,925)` | — |
| **NOPAT** | **`$4,374`** | **`$5,531`** | **`$6,327`** | **`$7,141`** | **`$7,940`** | **`$8,769`** | **`$35,709`** |
| Plus: D&A (PP&E Depr + Intang Amort) | `$1,221` | `$1,237` | `$1,247` | `$1,259` | `$1,271` | `$1,284` | — |
| Less: Capital Expenditures (CapEx) | `($860)` | `($900)` | `($943)` | `($1,017)` | `($1,092)` | `($1,167)` | — |
| Less: Change in Net Operating Working Capital | `($296)` | `($251)` | `($253)` | `($221)` | `($168)` | `($114)` | — |
| **Unlevered Free Cash Flow (UFCF)** | **`$4,439`** | **`$5,617`** | **`$6,378`** | **`$7,162`** | **`$7,952`** | **`$8,772`** | **`$35,880`** |
| *UFCF Margin (% of Net Sales)* | *16.5%* | *19.3%* | *20.3%* | *21.1%* | *21.9%* | *22.6%* | *21.0% Avg* |
| Mid-Year Discount Factor (`WACC = 8.35%`) | — | `0.9607` | `0.8867` | `0.8184` | `0.7554` | `0.6972` | — |
| **Present Value of Explicit UFCF** | — | **`$5,396`** | **`$5,655`** | **`$5,861`** | **`$6,006`** | **`$6,115`** | **`$29,531`** |

*(Note: Small rounding differences in display table; exact unrounded 5Y PV of Explicit UFCF = `$29,531.3M` per `DCF!H44`.)*

### C. Terminal Value, Equity Bridge & TV `%` of EV Diagnostic Disclosure

- **Perpetuity Growth Method (Primary, `g = 3.00%`):** Undiscounted Terminal Value = `$8,772M × 1.03 / (8.346% - 3.00%) = $169,004M`. Discounted consistently at **mid-year `N - 0.5 = 4.5` years**, PV of Terminal Value = **`$117,826M`**. Adding PV of Explicit UFCF (`$29,531M`) yields **Implied Enterprise Value = `$147,357M`**. Deducting Net Debt (`$14,930M` Gross Debt less `$3,271M` Cash = `$11,659M`; `$0` Preferred, `$0` NCI, `$0` Equity Investments) yields **Implied Equity Value = `$135,698M`**, or **`$352.84/sh`** across **384.59M TSM fully diluted shares** (`380.70M` basic + `0.802M` unvested RSUs/PSUs + `3.091M` net ITM options from `10.363M` options @ `$234.56` WAEP; FY2025 10-K Item 12 & Q3 2026 10-Q).
- **TV `%` of EV Diagnostic Disclosure (`80.0%`):** Terminal Value represents **80.0% of Enterprise Value** under the 5-year Perpetuity DCF (above the `50%–70%` mature-company diagnostic benchmark). Per disciplined institutional practice, we **do not artificially tune WACC or `g`** to force TV/EV below 70%. The elevated TV share is an expected mathematical feature of a durable high-ROIC MedTech compounder growing ~7.7% annually over a 5-year explicit window while deploying CapEx and working capital to support expanding Mako, MedSurg, and Vascular franchises. Importantly, our Perpetuity TV implies a conservative **14.1x Terminal Exit EV/FY2031E EBITDA** — well below both Stryker's current `18.9x` LTM Adjusted EBITDA multiple and the `16.3x` MedTech peer median — confirming that our intrinsic estimate is fundamentally disciplined rather than terminal-value inflated.
- **Exit Multiple Method (Cross-Check, `16.5x` FY2031E EBITDA):** Applying `16.5x` (aligned with the `16.3x` peer median) to FY2031E GAAP EBITDA (`$11,978M`) produces an Undiscounted TV of `$197,644M`. Discounted strictly at **end-of-year `N = 5.0` years**, PV of TV = `$132,379M`, Implied EV = `$161,910M`, Implied Equity Value = `$150,251M`, and **Implied Share Price = `$390.68/sh`** (`+16.9%` upside; implied perpetual growth `3.74%`).

### D. 5×5 DCF Sensitivity Matrix (Live `SUMPRODUCT` — WACC vs. Terminal Growth `g`)

| WACC \ Terminal `g` | 2.50% | 2.75% | **3.00% (Base)** | 3.25% | 3.50% |
|---|---:|---:|---:|---:|---:|
| **7.35%** (-100 bps) | `$398.98` | `$418.95` | `$441.23` | `$466.22` | `$494.47` |
| **7.85%** (-50 bps) | `$358.67` | `$374.74` | `$392.47` | **`$412.12`** | `$434.04` |
| **8.35% (Base)** | `$325.27` | `$338.44` | **`$352.84`** | `$368.65` | `$386.09` |
| **8.85%** (+50 bps) | `$297.14` | **`$308.10`** | `$319.99` | `$332.95` | `$347.12` |
| **9.35%** (+100 bps) | `$273.13` | `$282.37` | `$292.34` | `$303.12` | `$314.82` |

*Perpetuity DCF Core Range (`±50 bps WACC`, `±25 bps g`): **`$308.10 – $352.84 – $412.12`**. Every 50 bps reduction in WACC (e.g., if 10Y Treasury yields ease from 4.94% toward 4.44%) adds ~`$35–$40/sh` (~11%) to intrinsic value.*

---

## 3. COMPARABLE PUBLIC COMPANIES ANALYSIS

We benchmark Stryker against **8 large-cap U.S.-listed MedTech and surgical robotics peers** spanning orthopaedics (`ZBH`), diversified surgical/interventional MedTech (`MDT`, `BSX`, `BDX`, `ABT`, `JNJ`), structural heart (`EW`), and pure-play surgical robotics (`ISRG`) using verified November 27, 2026 market data:

| Company (Ticker) | Price ($) | Market Cap ($B) | EV ($B) | LTM Rev ($B) | LTM EBITDA Mgn | EV / LTM Rev | EV / LTM EBITDA | NTM P/E |
|---|---:|---:|---:|---:|---:|---:|---:|---:|
| Zimmer Biomet (`ZBH`) | `$110.43` | `$20.9` | `$28.2` | `$8.57` | 29.6% | `3.3x` | `11.1x` | `12.3x` |
| Medtronic (`MDT`) | `$95.41` | `$122.0` | `$141.4` | `$37.94` | 28.0% | `3.7x` | `13.3x` | `14.9x` |
| Boston Scientific (`BSX`) | `$45.25` | `$65.6` | `$77.0` | `$21.07` | 26.4% | `3.7x` | `13.8x` | `14.5x` |
| Becton Dickinson (`BDX`) | `$219.36` | `$59.5` | `$75.7` | `$19.46` | 28.0% | `3.9x` | `13.9x` | `15.4x` |
| Abbott Labs (`ABT`) | `$108.07` | `$187.2` | `$214.3` | `$48.23` | 23.8% | `4.4x` | `18.7x` | `18.2x` |
| Johnson & Johnson (`JNJ`) | `$275.51` | `$663.2` | `$690.7` | `$99.33` | 34.7% | `7.0x` | `20.0x` | `23.7x` |
| Edwards Lifesciences (`EW`) | `$106.00` | `$60.9` | `$57.0` | `$6.67` | 31.3% | `8.5x` | `27.3x` | `31.3x` |
| Intuitive Surgical (`ISRG`) | `$430.18` | `$149.1` | `$145.1` | `$11.58` | 38.6% | `12.5x` | `32.5x` | `34.5x` |
| **Peer Maximum** | — | `$663.2` | `$690.7` | `$99.33` | **38.6%** | **`12.5x`** | **`32.5x`** | **`34.5x`** |
| **Peer 75th Percentile** | — | `$158.6` | `$162.4` | `$40.51` | **32.2%** | **`7.4x`** | **`21.8x`** | **`25.6x`** |
| **Peer Median** | — | **`$93.8`** | **`$109.2`** | **`$20.27`** | **28.8%** | **`4.2x`** | **`16.3x`** | **`16.8x`** |
| **Peer 25th Percentile** | — | `$60.6` | `$71.0` | `$10.83` | **27.6%** | **`3.7x`** | **`13.7x`** | **`14.8x`** |
| **Peer Minimum** | — | `$20.9` | `$28.2` | `$6.67` | **23.8%** | **`3.3x`** | **`11.1x`** | **`12.3x`** |
| **Stryker (`SYK` — Subject)** | **`$334.27`** | **`$128.6`** | **`$140.2`** | **`$26.30`** | **28.3% (Adj)** | **`5.3x`** | **`18.9x`** | **`20.5x`** |

*(Source: Yahoo Finance market close November 27, 2026; SYK linked live to `Comparable Companies` tab.)*

**Relative Multiple Justification & Implied Valuation:** Stryker merits a **modest premium to diversified MedTech medians (`16.3x` EV/EBITDA; `16.8x` NTM P/E)** given its superior 7.7% projected organic revenue CAGR (vs. ~4%–5% for `ZBH`, `MDT`, `BDX`), Mako robotic installed-base moat, and consistent +30–50 bps annual Adjusted operating margin expansion — while appropriately trading at a substantial discount to pure-play surgical robotics (`ISRG` at `32.5x` EV/EBITDA / `34.5x` NTM P/E) due to its larger traditional implant and hospital capital mix.
- **NTM EV / Adjusted EBITDA (`15.0x – 17.5x – 20.0x` on FY2027E Adjusted EBITDA of `$8,313M`):** Implies **`$293.92 – $347.96 – $402.00/sh`** (`+4.1%` at Base `17.5x`).
- **NTM Adjusted P/E (`19.0x – 22.0x – 25.0x` on FY2027E Adjusted Diluted EPS of `$16.29`):** Implies **`$309.44 – $358.30 – $407.16/sh`** (`+7.2%` at Base `22.0x`).

---

## 4. BEAR / BASE / BULL SCENARIO ANALYSIS & PROBABILITY-WEIGHTED CROSS-CHECK

| Scenario | Prob. | FY26–31E Rev CAGR | FY31E GAAP EBIT Margin | Perpetuity DCF ($) | Exit Mult DCF ($) | Blended Target ($) | Weighted Contrib ($) | vs. Current (`$334.27`) |
|---|---:|---:|---:|---:|---:|---:|---:|---:|
| **Bear Case (`Case = 1`)** | 20% | 5.0% | 22.8% | `$232.00` | `$256.46` | **`$278.26`** | `$55.65` | -16.8% |
| **Base Case (`Case = 2`)** | 60% | 7.7% | 27.5% | `$352.84` | `$390.68` | **`$360.55`** | `$216.33` | +7.9% |
| **Bull Case (`Case = 3`)** | 20% | 9.5% | 30.5% | `$453.88` | `$520.49` | **`$431.33`** | `$86.27` | +29.0% |
| **Probability-Weighted EV** | **100%** | **7.5%** | **27.2%** | — | — | **`$358.25`** | **`$358.25`** | **+7.2%** |

*The probability-weighted expected value (`$358.25/sh`) aligns within 0.7% of our `$361.00` 12-month Price Target, confirming a balanced risk/reward profile (`+29.0%` Bull upside vs. `-16.8%` Bear downside, ~1.7:1 skew — constructive long term, but short of our `+15%` Base Buy hurdle).*

---

## 5. KEY CATALYSTS & RISKS TO PRICE TARGET

### Upcoming Catalysts (Next 12–18 Months)
1. **Q4 2026 Earnings & Initial FY2027 Guidance (Late January 2027):** First full-year outlook under incoming CEO Spencer Stiles; proving organic growth can re-accelerate back toward `7.5%–8.5%` with `>=26.7%` Adjusted operating margin would rebuild multiple confidence.
2. **CMR Surgical Alliance Close & U.S. Versius Plus Launch (Q4 2026 – H1 2027):** Closing the `$400M` preferred equity investment and commencing exclusive U.S. Versius Plus hospital/ASC commercial placements opens a `$12B+` soft-tissue robotics adjacency.
3. **Mako RPS Handheld Robotics ASC Ramp (H1–H2 2027):** Full-year commercial pull-through following the July 2026 release, defending and expanding Stryker's ASC knee/hip share against JNJ VELYS and SNN CORI.
4. **Inari Medical Supply Normalization & Execution of `$3.0B` Share Buyback (2027):** Restoring double-digit Peripheral Vascular organic growth post-impairment while retiring ~1% of diluted shares annually.
5. **10-Year Treasury Yield Moderation:** A 50 bps decline in U.S. 10Y yields (`4.94% → 4.44%`) lifts our Perpetuity DCF fair value from `$353` to `$392/sh` (`+17%`).

### Key Risks to Price Target
- **Downside Risks (Toward Bear `$278`):** Prolonged U.S. commercial payer prior-authorization friction keeping hip/knee market growth stuck at `<=2%`; renewed bilateral U.S. import tariffs compressing gross margins by 75–150 bps; secondary Inari Medical goodwill impairment or Penumbra CAVT share losses; or a disruptive ERP/cyber incident.
- **Upside Risks (Toward Bull `$431`):** Faster-than-expected U.S. elective joint volume rebound in H1 2027; breakout Versius Plus U.S. placements accelerating a soft-tissue robotics re-rating; or faster Federal Reserve easing compressing WACC toward `7.5%`.

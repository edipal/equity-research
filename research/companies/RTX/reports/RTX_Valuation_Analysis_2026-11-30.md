# DRAFT — FOR INTERNAL ANALYST REVIEW ONLY (NOT INVESTMENT ADVICE)
# VALUATION ANALYSIS: RTX CORPORATION (NYSE: RTX)

**Date:** November 30, 2026 | **Valuation / Market Close Date:** November 27, 2026
**Prepared for Review By:** [ANALYST NAME — REVIEW REQUIRED]
**Linked Model:** `research/companies/RTX/models/RTX_Financial_Model_2026-11-30.xlsx`

---

## 1. EXECUTIVE VALUATION SUMMARY & RATING

We initiate coverage on **RTX Corporation (`NYSE: RTX`)** with a **`HOLD`** rating and a **12-month Price Target of `$190.00`** (`$190.37` unrounded), representing **`-4.3%` implied price return** (`-2.9%` total return including `1.4%` indicated dividend yield) from the November 27, 2026 closing share price of **`$198.48`**.

| Headline Valuation Metric | Value | Source / Basis |
|---|---|---|
| **Rating (Standardized Scale)** | **HOLD** | `BUY >= +15%` \| `HOLD -10% to +15%` \| `SELL <= -10%` |
| **Current Share Price (2026-11-27)** | **$198.48** | `yfinance` NYSE: RTX close (`2026-11-27`) |
| **12-Month Target Price** | **$190.00** | Blended `60%` DCF / `40%` Hybrid Comps (`$190.37` unrounded) |
| **Implied 12-Month Return** | **-4.3%** | `-2.9%` total return incl. `$2.78/sh` (`1.4%`) dividend yield |
| **52-Week Trading Range** | **$166.74 – $226.88** | Low `2025-12-03` / High `2026-08-10` (`yfinance`) |
| **Diluted Shares Outstanding (TSM)** | **1,368.1M** | `1,349.44M` basic + `8.35M` RSUs + `10.31M` TSM SARs/Opts |
| **Diluted Market Capitalization** | **$271,542M ($271.5B)** | `$198.48 × 1,368.11M` diluted shares |
| **Total Gross Debt (Q3 2026A)** | **$37,379M ($37.4B)** | `$210M` ST + `$5,679M` Curr LTD + `$31,490M` LTD (`Q3 26 10-Q`) |
| **Noncontrolling Interest (incl. RNCI)** | **$1,742M ($1.7B)** | `$1,714M` NCI + `$28M` Redeemable NCI (`Q3 26 10-Q`) |
| **Cash & Cash Equivalents (Q3 2026A)** | **$9,173M ($9.2B)** | `Q3 2026 Form 10-Q` Balance Sheet (Sep 30, 2026) |
| **Net Debt (Gross Debt - Cash)** | **$28,206M ($28.2B)** | `1.8x` LTM Q3 26A GAAP EBITDA (`$15,676M`) |
| **Current Enterprise Value (EV)** | **$301,490M ($301.5B)** | `Mkt Cap + Gross Debt + Pref ($0) + NCI - Cash` |
| **Bear / Base / Bull Implied Value** | **$142.00 / $190.00 / $238.00** | Live model `Case` toggle (`-28.5%` / `-4.3%` / `+19.9%`) |
| **Prob.-Weighted Expected Value** | **$190.03** | `25%` Bear / `50%` Base / `25%` Bull (`SUMPRODUCT`) |

**Core Valuation Call:** RTX is executing extraordinarily well operationally—having retired `93%` of its `$2.8B` GTF powder-metal customer compensation accrual (`$0.2B` remaining at Q3 2026), expanded Raytheon margins by `+510 bps` since FY2023, and built a historic **`$340 billion` firm backlog** (`+26.9%` YTD, reinforced by up to `$74.4B` in Q3/Q4 2026 DoW Critical Munitions UCAs). However, after a `+61%` TSR surge in 2025 and further appreciation to `$198.48` (`$301.5B` EV, `19.2x` LTM GAAP EBITDA, `22.9x` FY27E Adjusted P/E), these operational inflections are **fully discounted** in a `4.94%` 10-Year Treasury yield regime (`WACC = 8.02%`). With risk/reward evenly balanced between our `$142` Bear Case (`-28.5%`) and `$238` Bull Case (`+19.9%`), we initiate at **HOLD** and await a more attractive entry point below `$165/share` (`>= +15%` upside).

---

## 2. WEIGHTED AVERAGE COST OF CAPITAL (WACC) BUILD

Per institutional DCF standards, we compute RTX's WACC using **3-tranche gross capitalization weights (`E + D + P`)**, explicitly excluding Noncontrolling Interest (`$1,742M`) from parent WACC (consolidated UFCFs are discounted at consolidated WACC, and NCI is deducted in the Enterprise-to-Equity bridge).

| WACC Component | Value | Methodology & Primary Source |
|---|---:|---|
| Risk-Free Rate (`Rf`) | **4.94%** | U.S. 10-Year Treasury Yield (`^TNX` = `4.936%` close `2026-11-27`, `yfinance`) |
| Fundamental Equity Beta (`β`) | **0.75** | `[ASSUMPTION]` Blended `52%` Commercial A&D (`~0.95` median) / `48%` Defense Blume-adj (`~0.52`); raw 5Y `yfinance` beta `0.28` distorted by 2023 idiosyncratic GTF drop |
| Equity Risk Premium (`ERP`) | **4.75%** | `[ASSUMPTION]` Institutional U.S. implied ERP (`4.50%–5.00%` range) |
| **Cost of Equity (`Ke`)** | **8.50%** | `= 4.936% + 0.75 × 4.75%` |
| Pre-Tax Marginal Cost of Debt (`Kd`) | **5.85%** | `[ASSUMPTION]` `^TNX 4.94% + ~91 bps` BBB+/Baa1 10Y IG spread (embedded avg coupon `4.50%`, `12Y` avg maturity per `FY25 10-K`, Note 9) |
| Marginal Corporate Tax Rate (`t`) | **22.50%** | `[ASSUMPTION]` `21.0%` federal statutory + `1.5%` blended state net of federal benefit |
| **After-Tax Cost of Debt** | **4.53%** | `= 5.85% × (1 - 22.50%)` |
| Preferred Stock Cost (`Kp`) | **0.00%** | Zero preferred stock outstanding (`Q3 2026 10-Q`) |
| Equity Weight (`E / (E + D + P)`) | **87.90%** | `$271,542M / ($271,542M + $37,379M + $0M)` |
| Gross Debt Weight (`D / (E + D + P)`) | **12.10%** | `$37,379M / $308,921M` (excludes ASC 842 operating leases) |
| **Weighted Average Cost of Capital (WACC)** | **8.02%** | `= (87.90% × 8.50%) + (12.10% × 4.53%)` |

---

## 3. DISCOUNTED CASH FLOW (DCF) VALUATION

Our integrated DCF links directly via live cross-sheet formulas to the 3-statement model (`FY2026E–FY2030E`). Crucially, **Stock-Based Compensation (`$603M–$790M/yr`) remains strictly expensed** in GAAP EBIT and Unlevered Free Cash Flow (never added back), and ASC 842 operating lease liabilities (`$1,495M` NC) are excluded from the debt bridge because operating lease rent is already expensed inside UFCF.

### 3.1 Explicit 5-Year Unlevered Free Cash Flow (Base Case, `Case = 2`)

| UFCF Component ($ Millions) | FY2026E | FY2027E | FY2028E | FY2029E | FY2030E | 5Y Total / CAGR |
|---|---:|---:|---:|---:|---:|---:|
| **Total Net Sales** | **$97,285** | **$105,355** | **$113,149** | **$120,430** | **$127,339** | **7.5% (5Y)** |
| **GAAP Operating Income (EBIT — SBC Expensed)** | **$11,078** | **$13,254** | **$15,429** | **$17,321** | **$19,141** | **+360 bps** |
| *GAAP EBIT Margin %* | *11.4%* | *12.6%* | *13.6%* | *14.4%* | *15.0%* | — |
| Less: Cash Taxes on EBIT (`EBIT × ETR`) | ($2,016) | ($2,545) | ($3,024) | ($3,464) | ($3,828) | — |
| **NOPAT** | **$9,062** | **$10,709** | **$12,405** | **$13,857** | **$15,313** | — |
| Plus: Total Depreciation & Amortization | $4,429 | $4,539 | $4,642 | $4,731 | $4,811 | — |
| *Memo: GAAP EBITDA (`EBIT + D&A`)* | *$15,508* | *$17,793* | *$20,071* | *$22,053* | *$23,952* | *18.8% FY30E* |
| Less: Capital Expenditures & Intangible Additions | ($3,269) | ($3,616) | ($3,744) | ($3,842) | ($3,915) | — |
| Less: Change in NWC & GTF Accrual Runoff | ($1,093) | ($92) | $76 | $207 | $9 | — |
| **Unlevered Free Cash Flow (UFCF)** | **$9,130** | **$11,540** | **$13,378** | **$14,953** | **$16,218** | **$65,219** |
| *UFCF Margin %* | *9.4%* | *11.0%* | *11.8%* | *12.4%* | *12.7%* | — |
| Mid-Year Discount Period (`t - 0.5`) | 0.5 | 1.5 | 2.5 | 3.5 | 4.5 | — |
| Discount Factor (`WACC = 8.02%`) | 0.9622 | 0.8907 | 0.8246 | 0.7634 | 0.7067 | — |
| **Present Value of Explicit UFCF** | **$8,784** | **$10,279** | **$11,032** | **$11,414** | **$11,461** | **$52,970** |

*Source: RTX_Financial_Model_2026-11-30.xlsx (`DCF` tab). All forecast figures represent internal draft estimates `[ASSUMPTION]`.*

### 3.2 Terminal Value, Equity Bridge & TV% Diagnostic Disclosure

We evaluate Terminal Value under both **Perpetuity Growth** (`g = 2.75%`, discounted at mid-year `t = 4.5` consistent with mid-year UFCF) and **Exit Multiple** (`15.5x` FY2030E GAAP EBITDA, discounted strictly at end-of-year `t = 5.0`):

| Valuation Bridge ($ Millions, except per share) | Perpetuity Growth (`g = 2.75%`) | Exit Multiple (`15.5x` EOY `t = 5.0`) |
|---|---:|---:|
| PV of Explicit 5-Year UFCFs (`FY26E–FY30E`) | $52,970 | $52,970 |
| Terminal Year Metric (`FY30E UFCF` / `FY30E GAAP EBITDA`) | $16,218 | $23,952 |
| Undiscounted Terminal Value | $316,000 | $371,259 |
| Terminal Value Discount Factor (`t = 4.5` vs. `t = 5.0`) | 0.7067 | 0.6799 |
| **Present Value of Terminal Value (PV of TV)** | **$223,310** | **$252,431** |
| **Implied Enterprise Value (EV)** | **$276,280** | **$305,401** |
| *Terminal Value % of Implied EV (Diagnostic)* | *80.8%* | *82.7%* |
| Less: Total Gross Debt (Q3 2026A BS) | ($37,379) | ($37,379) |
| Less: Preferred Stock (`$0M`) & Noncontrolling Interest (`$1,742M`) | ($1,742) | ($1,742) |
| Plus: Cash & Cash Equivalents (Q3 2026A BS) | $9,173 | $9,173 |
| **Implied Equity Value ($M)** | **$246,332** | **$275,453** |
| Divided by: Fully Diluted Shares (TSM, M) | 1,368.1 | 1,368.1 |
| **Implied Equity Value per Share ($/sh)** | **$180.22** | **$201.35** |
| **Implied Return vs. Current Price ($198.48)** | **-9.2%** | **+1.4%** |
| Cross-Check Metric (Implied Exit EV/EBITDA / Implied `g`) | **13.2x** FY30E EBITDA | **3.50%** Implied `g` |

> **Terminal Value Concentration Disclosure:** Present Value of Terminal Value accounts for **`80.8%`** of Implied EV under Perpetuity Growth (`82.7%` under Exit Multiple), above the `50%–70%` mature-company diagnostic benchmark. Rather than artificially inflating WACC or depressing `g` to clear an informational warning, we retain fundamental assumptions and highlight the economic driver: RTX is a long-cycle aerospace & defense platform currently absorbing elevated FY2026 working capital and the final `$0.7B` GTF powder-metal cash runoff while investing in `$340B` backlog capacity, causing UFCF to step up by `+78%` from FY2026E (`$9.1B`) to FY2030E (`$16.2B`). Cross-checking confirms discipline: our Perpetuity TV implies a conservative **`13.2x` FY2030E GAAP EBITDA** exit multiple (well below the current `15.7x` hybrid peer median and `17.5x` 50/50 sub-sector blend).

### 3.3 Live-Formula 5×5 Sensitivity Matrices

**Table A: Implied Share Price — WACC vs. Perpetuity Terminal Growth Rate (`g`)**
*(Center cell `[8.02% WACC, 2.75% g]` = **`$180.22`**)*

| WACC \ Terminal `g` | 2.25% | 2.50% | **2.75%** | 3.00% | 3.25% |
|---|---:|---:|---:|---:|---:|
| **7.02%** | $205.10 | $215.95 | $228.07 | $241.69 | $257.13 |
| **7.52%** | $183.33 | $192.02 | $201.63 | $212.30 | $224.22 |
| **8.02% (Base)** | $165.33 | $172.43 | **$180.22** | $188.77 | $198.22 |
| **8.52%** | $150.21 | $156.11 | $162.52 | $169.51 | $177.17 |
| **9.02%** | $137.33 | $142.29 | $147.65 | $153.46 | $159.77 |

**Table B: Implied Share Price — WACC vs. Terminal Exit EV/EBITDA Multiple (EOY `t = 5.0`)**
*(Center cell `[8.02% WACC, 15.5x]` = **`$201.35`**)*

| WACC \ Exit Multiple | 13.5x | 14.5x | **15.5x** | 16.5x | 17.5x |
|---|---:|---:|---:|---:|---:|
| **7.02%** | $186.15 | $198.62 | $211.09 | $223.56 | $236.04 |
| **7.52%** | $181.79 | $193.97 | $206.16 | $218.34 | $230.52 |
| **8.02% (Base)** | $177.54 | $189.45 | **$201.35** | $213.26 | $225.16 |
| **8.52%** | $173.41 | $185.04 | $196.67 | $208.31 | $219.94 |
| **9.02%** | $169.38 | $180.75 | $192.12 | $203.49 | $214.86 |

---

## 4. COMPARABLE COMPANY ANALYSIS (HYBRID A&D PEER GROUP)

We benchmark RTX against 9 institutional peers (`5` Commercial Aerospace & Aftermarket leaders + `4` U.S. Defense Primes), sourced live via `yfinance` as of November 27, 2026 (`SAF.PA` converted at `1.0910 EUR/USD`):

| Company | Ticker | Sub-Sector | Price ($) | Mkt Cap ($M) | EV ($M) | LTM Rev ($M) | EBITDA Margin | LTM EV/EBITDA | Fwd P/E |
|---|---|---|---:|---:|---:|---:|---:|---:|---:|
| GE Aerospace | GE | Commercial A&D | $323.94 | $334,741 | $345,768 | $52,580 | 22.1% | 29.8x | 34.8x |
| Safran S.A. (USD) | SAF.PA | Commercial A&D | $331.23 | $136,282 | $136,964 | $36,554 | 18.2% | 20.5x | 24.1x |
| TransDigm Group | TDG | Commercial A&D | $1,175.32 | $64,173 | $96,812 | $10,564 | 50.7% | 18.1x | 21.0x |
| HEICO Corp. | HEI | Commercial A&D | $342.89 | $47,915 | $50,899 | $5,165 | 28.5% | 34.5x | 47.4x |
| Honeywell Intl.* | HON | Commercial A&D | $228.48 | $72,535 | $83,848 | $37,719 | 23.9% | 9.3x | 23.1x |
| Lockheed Martin | LMT | Defense Prime | $605.88 | $139,968 | $154,539 | $79,077 | 12.5% | 15.7x | 18.2x |
| Northrop Grumman | NOC | Defense Prime | $561.47 | $79,785 | $93,388 | $43,560 | 16.8% | 12.8x | 18.8x |
| General Dynamics | GD | Defense Prime | $363.36 | $98,167 | $102,690 | $56,506 | 12.1% | 15.1x | 19.2x |
| L3Harris Tech. | LHX | Defense Prime | $266.09 | $49,544 | $59,534 | $23,322 | 18.2% | 14.0x | 19.5x |
| **Maximum (All 9 Peers)** | — | — | — | — | — | — | **50.7%** | **34.5x** | **47.4x** |
| **75th Percentile** | — | — | — | — | — | — | **23.9%** | **20.5x** | **24.1x** |
| **Median (All 9 Peers)** | — | — | — | — | — | — | **18.2%** | **15.7x** | **21.0x** |
| **25th Percentile** | — | — | — | — | — | — | **16.8%** | **14.0x** | **19.2x** |
| **Minimum (All 9 Peers)** | — | — | — | — | — | — | **12.1%** | **9.3x** | **18.2x** |
| **Commercial A&D Median (5)** | — | — | — | — | — | — | **23.9%** | **20.5x** | **24.1x** |
| **Defense Prime Median (4)** | — | — | — | — | — | — | **14.6%** | **14.5x** | **19.0x** |
| **RTX Corp. (Subject — Model)** | **RTX** | **Hybrid (52/48)** | **$198.48** | **$271,542** | **$301,490** | **$95,987** | **16.3% (GAAP)** | **19.2x (LTM) / 16.9x (FY27E)** | **22.9x (FY27E)** |

*Source: yfinance live data as of 2026-11-27; RTX linked directly to `RTX_Financial_Model_2026-11-30.xlsx` (`Comparable Companies` tab).*

### Relative Valuation Implication
Because RTX earns ~50% of profits from commercial aerospace (which commands a `20.5x` median EV/EBITDA and `24.1x` Forward P/E) and ~50% from defense (`14.5x` median EV/EBITDA and `19.0x` Forward P/E), a **50/50 hybrid peer blend** yields **`17.5x` LTM EV/EBITDA** (`16.5x` on forward FY2027E GAAP EBITDA after a `-1.0x` forward step-down) and **`21.5x` Forward P/E**:
- **Hybrid EV / FY2027E GAAP EBITDA (`$17,793M`):** Applying `14.5x` (Defense Median) / `16.5x` (Hybrid Forward Base) / `18.5x` (`+1.0x` Commercial-leaning) implies **`$167.26 / $192.98 / $218.99`** per share.
- **Hybrid Forward P/E (`$8.66` FY2027E Non-GAAP Adjusted EPS, consistent with peer street consensus ex-acquisition amortization):** Applying `19.0x` (Defense Median) / `21.5x` (Hybrid Blend) / `24.1x` (Commercial Median) implies **`$164.12 / $186.51 / $208.91`** per share.

---

## 5. BLENDED TARGET PRICE, FOOTBALL FIELD & SCENARIO ANALYSIS

We weight standalone intrinsic DCF at **`60%`** (`30%` Perpetuity Growth + `30%` Exit Multiple) and Hybrid Trading Comps at **`40%`** (`20%` EV/FY27E EBITDA + `20%` Forward P/E). Precedent M&A transactions receive **`0%` weight** because RTX's `$301.5B` enterprise value and national-security antitrust barriers preclude a strategic takeover.

| Valuation Methodology | Low ($/sh) | Base ($/sh) | High ($/sh) | Weight | Weighted Base | Range Basis |
|---|---:|---:|---:|---:|---:|---|
| DCF — Perpetuity Growth (`8.02%` WACC, `2.75%` `g`) | $156.11 | $180.22 | $212.30 | 30% | $54.06 | `±50 bps` WACC, `±25 bps` `g` |
| DCF — Exit Multiple (`15.5x` FY30E EBITDA, EOY `t=5`) | $185.04 | $201.35 | $218.34 | 30% | $60.41 | `±50 bps` WACC, `±1.0x` Exit Mult |
| Trading Comps — Hybrid EV / FY27E GAAP EBITDA | $167.26 | $192.98 | $218.99 | 20% | $38.60 | `14.5x` – `16.5x` – `18.5x` |
| Trading Comps — Hybrid Forward P/E (FY27E Adj. EPS) | $164.12 | $186.51 | $208.91 | 20% | $37.30 | `19.0x` – `21.5x` – `24.1x` |
| 52-Week Trading Range (Reference Only) | $166.74 | $198.48 | $226.88 | 0% | $0.00 | Market reference (`yfinance`) |
| **Blended 12-Month Target Price (Unrounded / Rounded)** | **$168.62** | **$190.37** | **$214.77** | **100%** | **$190.37 → $190.00** | **-4.3% vs. $198.48 → HOLD** |

### Scenario Analysis & Probability-Weighted Cross-Check

| Scenario (`Case`) | Prob. | FY25–30E Rev CAGR | FY30E GAAP EBIT % | FY30E FCF ($M) | Implied Price ($/sh) | vs. Current ($198.48) | Weighted Contrib. |
|---|---:|---:|---:|---:|---:|---:|---:|
| **Bear Case (`Case = 1`)** | 25% | 5.3% | 12.3% | $13,396 | **$141.73 ($142)** | **-28.5% (SELL)** | $35.43 |
| **Base Case (`Case = 2`)** | 50% | 7.5% | 15.0% | $17,790 | **$190.37 ($190)** | **-4.3% (HOLD)** | $95.19 |
| **Bull Case (`Case = 3`)** | 25% | 9.2% | 17.1% | $21,463 | **$237.66 ($238)** | **+19.9% (BUY)** | $59.42 |
| **Prob.-Weighted Expected Value** | **100%** | **7.4%** | **14.9%** | **$17,610** | **$190.03** | **-4.3%** | **$190.03** |

---

## 6. KEY CATALYSTS & RISKS TO TARGET PRICE

### Upcoming Dated Catalysts (Next 12 Months)
1. **December 11, 2026 — U.S. Continuing Resolution Expiration & FY2027 Defense Appropriations:** Passage of full-year appropriations funding the `$74.4B` Tomahawk/AMRAAM/SM-6/SM-3 UCAs and Golden Dome (`$24.4B`) removes defense budget overhang.
2. **Late January 2027 — Q4 2026 Earnings & Initial FY2027 Guidance:** Confirmation of FY2026 `$9.0B–$9.2B+` FCF delivery, clean close-out of the `$0.2B` GTF powder-metal accrual, and inaugural FY2027 FCF outlook (`$11.5B–$12.5B` expected).
3. **1H 2027 — Definitization of DoW Critical Munitions UCAs & EO 14372 Clarity:** Final contract pricing terms on Tomahawk/AMRAAM/SM-6 and regulatory clarity on defense buyback eligibility (`$1.5B` FY27E buybacks modeled in Base Case).
4. **2027 — GTF Advantage Commercial Service Entry & Pratt & Whitney ROS Inflection:** Demonstrating `>11%–12%` Pratt & Whitney operating margins as powder-metal MRO drag fades is the key trigger for multiple re-rating toward GE/Safran.

### Upside & Downside Risks to Our $190.00 Target
- **Upside Risks (Toward `$238` Bull Case):** (1) U.S. 10Y Treasury yields declining `-75 to -100 bps` toward `4.0%` (adds `+$25–$35/sh` to DCF alone); (2) faster Pratt & Whitney aftermarket drop-through pushing consolidated GAAP EBIT margins above `16%–17%`; (3) major Golden Dome interceptor contract wins above Base expectations.
- **Downside Risks (Toward `$142` Bear Case):** (1) Renewed airline bankruptcies or commercial air-traffic slowdown from sustained fuel shocks; (2) adverse definitization or supply-chain bottlenecks on Raytheon's fixed-price/UCA munitions ramp; (3) enforcement of EO 14372 dividend/buyback caps or an adverse DCMA CAS legal ruling (`>$6.1B` asserted claims).

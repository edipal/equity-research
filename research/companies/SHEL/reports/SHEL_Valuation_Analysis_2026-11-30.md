DRAFT — FOR INTERNAL ANALYST REVIEW ONLY (NOT INVESTMENT ADVICE)

# VALUATION ANALYSIS: Shell plc (NYSE: SHEL / LSE: SHEL.L)

**Report Date:** 2026-11-30  
**Market Valuation Date:** 2026-11-27 Close  
**Prepared for Review By:** `[ANALYST NAME — REVIEW REQUIRED]`  
**Companion Model:** `research/companies/SHEL/models/SHEL_Financial_Model_2026-11-30.xlsx`

---

## 1. EXECUTIVE VALUATION SUMMARY & RATING

We initiate coverage on **Shell plc (`NYSE: SHEL`, 2:1 USD ADR)** with a **`Buy`** rating and a **12-month Price Target of `$115.00` per ADR** (raw blended valuation `$115.30/ADR`; equivalent to `£43.87` / `4,387p` per `LSE: SHEL.L` ordinary share at `GBP/USD 1.3107`), implying **`+20.5%` price upside** from the November 27, 2026 closing price of **`$95.47` per ADR** (`£36.43` / `3,643p` on LSE; 52-week range `$68.62 – $109.37`). Combined with Shell's progressive annualized dividend yield of **`3.3%`** (`$3.1248/ADR` annualized from the Q3 2026 `$0.3906` ordinary quarterly dividend), our target implies a **`+23.7%` 12-month total expected return**—comfortably exceeding our `>= +15.0%` Buy rating hurdle.

| Headline Valuation Metric (Per NYSE: SHEL 2:1 ADR) | Value | Basis / Citation |
|---|---:|---|
| **Investment Rating** | **Buy** | Standardized scale: Buy `>= +15%`, Hold `-10% to +15%`, Sell `<= -10%` |
| **Current Share Price (`NYSE: SHEL` ADR)** | **`$95.47`** | Close `2026-11-27` (`yfinance`); `LSE: SHEL.L £36.43` (`3,643p`, `GBP/USD 1.3107`) |
| **52-Week Trading Range (`NYSE: SHEL` ADR)** | **`$68.62 – $109.37`** | `yfinance` 52W OHLCV ending `2026-11-27` |
| **12-Month Target Price (`NYSE: SHEL` ADR)** | **`$115.00`** | Rounded from `$115.30` blended (50% DCF Perp / 25% DCF Exit / 25% Comps) |
| **Implied 12-Month Price Return / Total Return** | **`+20.5%` / `+23.7%`** | Price upside `+20.5%` + FY2026E annualized dividend yield `3.3%` (`$3.12/ADR`) |
| **Diluted ADR-Equivalent Shares (`2:1` Ratio)** | **`2,888.4M` ADRs** | `5,776.8M` diluted ord (`5,729.5M` issued + `47.3M` dilutive PSAs/RSAs; Q3 26 6-K) |
| **Diluted Market Capitalization (`E`)** | **`$275,756M` (`$275.8B`)** | `$95.47 × 2,888.4M` diluted ADRs |
| **Total Gross Debt (`D`, incl. IFRS 16 Leases)** | **`$76,075M` (`$76.1B`)** | Q3 2026 6-K (`$41,928M` financial debt + `$34,147M` IFRS 16 lease liabilities) |
| **Cash & Cash Equivalents** | **`$36,425M` (`$36.4B`)** | Q3 2026 6-K Balance Sheet (Sept 30, 2026) |
| **Non-Controlling Interest (`NCI`) / Preferred** | **`$1,078M` / `$0M`** | Q3 2026 6-K Balance Sheet |
| **Current Enterprise Value (`EV`)** | **`$316,484M` (`$316.5B`)** | `MCap + Gross Debt + Pref + NCI - Cash` (`Net Debt incl. leases $39,733M`; `ex-leases $5,586M`) |
| **WACC / Terminal `g` / Exit Multiple (Base)** | **`8.12%` / `1.50%` / `5.25x`** | Gross-cap USD WACC (`Rf 4.94%`, `Beta 0.85`, `ERP 5.0%`, `Kd 5.65%`) |
| **Bear / Base / Bull Implied Price (`25/50/25`)** | **`$63.12` / `$115.30` / `$171.68`** | Probability-weighted expected value: **`$116.35/ADR`** |

### Critical Accounting & Per-ADR Basis Conventions
1. **Strict `2:1` ADR Conversion:** Every `NYSE: SHEL` American Depositary Share represents **2 ordinary shares** (`€0.07` par). All valuation outputs (Market Cap, Target Price, DCF per share, Comps implied value, and headline EPS/DPS) are expressed strictly on a **per-ADR (`2:1`) basis**, whereas primary IFRS Income Statement historical EPS is reconciled directly to Shell's Form 20-F per-ordinary-share XBRL filings (`$2.85`, `$2.53`, `$3.00` for FY2023A–FY2025A → `$5.70`, `$5.06`, `$6.00` per ADR).
2. **IFRS 16 Lease & Operating JV Consistency:** Under IFRS 16, Shell capitalizes `$34,147` million of shipping, terminal, and retail leases inside Total Debt (`$76,075` million) and adds back ROU depreciation inside IFRS EBITDA. Accordingly, we include **full gross debt (`$76,075` million)** in both WACC and the Enterprise-to-Equity bridge AND deduct **`$4,400` million/yr** of steady-state IFRS 16 lease renewal CapEx inside DCF UFCF so economic free cash flow is never overstated. Similarly, because Shell's `$27,562` million in Joint Ventures & Associates (LNG Canada 40%, QatarEnergy JVs, Oman) already flow into Consolidated EBITDA and UFCF, non-operating equity investments in the EV bridge are set to `$0` to prevent double-counting.
3. **Stock-Based Compensation Strictly Expensed:** Equity-settled SBC (`$774` million in FY2025; projected `$800–$875` million/yr `[ASSUMPTION]`) remains fully expensed inside IFRS EBIT and DCF UFCF.

---

## 2. MULTI-METHODOLOGY VALUATION RECONCILIATION (50% / 25% / 25%)

Our 12-month Price Target blends three complementary standalone methodologies: **50% DCF Perpetuity Growth** (capturing Shell's multi-decade LNG, deepwater, and Montney cash flow durability), **25% DCF Exit Multiple** (anchoring terminal value to observable integrated energy trading multiples), and **25% Trading Comparables** across 10 global oil & gas peers. Precedent M&A transactions receive **`0%` weight** because a takeover of a `$276` billion supermajor is not a realistic near-term catalyst.

| Valuation Methodology | Low ($/ADR) | Base ($/ADR) | High ($/ADR) | Weight | Weighted Base | Basis / Range Definition |
|---|---:|---:|---:|---:|---:|---|
| **DCF — Perpetuity Growth (Mid-Year)** | $113.64 | $126.71 | $143.09 | 50% | $63.36 | WACC `8.12%` (`±50 bps`), Terminal `g` `1.50%` (`±25 bps`) |
| **DCF — Exit Multiple (Strict EOY)** | $101.54 | $112.26 | $123.43 | 25% | $28.07 | `5.25x` FY2031E EBITDA (`±0.50x`), WACC `±50 bps`, EOY `t=5.0` |
| **Integrated Oil & Gas Comps (10 Peers)** | $76.92 | $95.53 | $117.83 | 25% | $23.88 | Equal-weighted EV/EBITDA (`4.98x`), EV/DACF (`5.89x`), Fwd P/E (`9.10x`) on FY27E |
| **Blended 12-Month Implied Value** | **$101.44** | **$115.30** | **$131.86** | **100%** | **$115.30** | **Rounded 12M Target: `$115.00` (`+20.5%` upside → `Buy`)** |
| *Cross-Check: 52-Week Trading Range* | *$68.62* | *$95.47* | *$109.37* | *0%* | *$0.00* | *Market reference only (`yfinance` ending 2026-11-27)* |
| *Cross-Check: Comps EV/EBITDA Alone* | *$79.69* | *$101.13* | *$116.48* | *0%* | *$0.00* | *Peer 25th (`4.06x`) / Median (`4.98x`) / 75th (`5.65x`) on FY27E EBITDA* |

---

## 3. WACC CONSTRUCTION (GROSS-CAPITALIZATION USD BASIS)

Because Shell reports its audited IFRS statements in USD and trades actively on the NYSE (`SHEL`), we discount USD unlevered free cash flows at a currency-matched **USD WACC of `8.12%`** built on **gross-capitalization weights (`E + D + P`)**:

| WACC Component | Input / Formula | Value | Source & Institutional Rationale |
|---|---|---:|---|
| Risk-Free Rate (`Rf`) | US 10-Year Treasury (`^TNX`) | `4.94%` | Exact `yfinance` `^TNX` close (`4.936%`) on `2026-11-27` |
| Integrated Energy Equity Beta (`β`) | Peer-Anchored Blume Beta | `0.85x` | `[ASSUMPTION]` Raw 5Y beta (`0.12x`) is distorted low by 2022/2026 oil-shock inverse equity correlation; `0.85x` reflects fundamental cyclical energy risk |
| Equity Risk Premium (`ERP`) | Implied Global/US ERP | `5.00%` | `[ASSUMPTION]` Institutional implied equity risk premium |
| **Cost of Equity (`Ke`)** | **`Rf + β × ERP`** | **`9.19%`** | `4.94% + 0.85 × 5.00%` |
| Pre-Tax Cost of Debt (`Kd`) | Aa2 / A+ / AA- Corporate Yield | `5.65%` | `4.94%` US 10Y + `71 bps` Aa2/A+ spread (Moody's `Aa2`, S&P `A+` Positive, Fitch `AA-`) |
| Marginal Corporate Tax Rate (`T`) | UK Statutory Corporate Rate | `25.00%` | Applicable to Shell plc / Shell International Finance debt tax shield |
| **After-Tax Cost of Debt (`Kd_AT`)** | **`Kd × (1 - T)`** | **`4.24%`** | `5.65% × (1 - 25.0%)` |
| Market Value of Equity (`E`) | `$95.47 × 2,888.4M` ADRs | `$275,756M` (`78.38%`) | Gross capitalization denominator `E + D + P = $351,831M` |
| Total Gross Debt (`D`) | Incl. `$34,147M` IFRS 16 Leases | `$76,075M` (`21.62%`) | Q3 2026 BS Total Debt (never Net Debt; NCI deducted in equity bridge) |
| Preferred Stock (`P`) | Q3 2026 Balance Sheet | `$0M` (`0.00%`) | Weights sum strictly to `100.00%` |
| **Weighted Average Cost of Capital** | **`(E/V)×Ke + (D/V)×Kd_AT`** | **`8.12%`** | **`78.38% × 9.19% + 21.62% × 4.24% = 8.12%`** |

---

## 4. DISCOUNTED CASH FLOW (DCF) ANALYSIS

### Explicit 5-Year Forward Forecast (`FY2027E–FY2031E`, Anchored Post-FY2026E Spike)
Rather than extrapolating the 2026 geopolitical oil spike (`$95.44/bbl` Brent spot; FY2026E revenue `$352.0B`, IFRS EBITDA `$84.4B`), our DCF starts on **January 1, 2027 (`FY2027E–FY2031E`)**—avoiding double-counting already-earned 2026 cash flows—and mean-reverts Base Case Brent cleanly from `$92/bbl` (FY26E) to **`$80/bbl` (FY27E)**, **`$76/bbl` (FY28E)**, and **`$75/bbl` (FY29E–FY31E)** `[ASSUMPTION]`. Base Case TTF/LNG normalizes from `$13.5/MMBtu` to **`$10.2–$10.8/MMBtu`** through the 2027–2028 global LNG supply wave while Shell's LNG sales grow `4.5%` p.a. (`75.5 → 94.1 mtpa`), ARC Resources contributes its full `~370 kboe/d` Canadian Montney run-rate, and cash CapEx remains disciplined at **`$21.5B–$22.0B/yr`** per CMD25 guidance.

| Base Case UFCF Schedule ($M) | FY2027E | FY2028E | FY2029E | FY2030E | FY2031E | 5-Year Total / Avg |
|---|---:|---:|---:|---:|---:|---:|
| **Consolidated Revenue** | 316,833 | 309,686 | 314,633 | 321,697 | 329,171 | 1,592,019 |
| **Operating Income (IFRS EBIT, SBC Expensed)** | 41,582 | 40,239 | 42,465 | 45,497 | 47,933 | 217,717 |
| Less: Cash Taxes on EBIT (`37.0%–37.5%` ETR) | (15,386) | (15,090) | (15,924) | (17,061) | (17,975) | (81,436) |
| **NOPAT** | **26,197** | **25,149** | **26,541** | **28,436** | **29,958** | **136,281** |
| (+) Depreciation, Depletion & Amortization | 25,209 | 24,836 | 24,633 | 24,480 | 24,408 | 123,567 |
| *Memo: IFRS EBITDA (`21.1%–22.0%` Margin)* | *66,792* | *65,075* | *67,098* | *69,977* | *72,342* | *341,284* |
| (-) Total Cash Capital Expenditure (PP&E + JVs) | (21,800) | (21,500) | (21,500) | (22,000) | (22,000) | (108,800) |
| (-) IFRS 16 Lease Renewals (Economic ROU CapEx) | (4,400) | (4,400) | (4,400) | (4,400) | (4,400) | (22,000) |
| (+/-) Changes in Operating Working Capital | 1,988 | 327 | (201) | (328) | (279) | 1,507 |
| **Unlevered Free Cash Flow (UFCF)** | **27,194** | **24,412** | **25,073** | **26,188** | **27,688** | **130,555** |
| Mid-Year Discount Period (`t - 0.5`) | 0.5 | 1.5 | 2.5 | 3.5 | 4.5 | — |
| Present Value of Explicit UFCF (`@ 8.12%` WACC) | **26,153** | **21,715** | **20,627** | **19,927** | **19,486** | **`$107,909M`** |

### Terminal Value, Bridge & TV Concentration Disclosure
- **Primary — Perpetuity Growth (`50%` weight):** At `g = 1.50%` (conservative below 2.5% nominal GDP reflecting long-term oil transition offset by LNG/Marketing durability), undiscounted Perpetuity TV equals `$424,578` million (`$27,688M × 1.015 / (8.12% - 1.50%)`), implying a sensible **`5.87x` terminal EV/FY2031E EBITDA** multiple (below U.S. supermajors `6.9x–8.0x`). Discounted consistently at **mid-year `N - 0.5 = 4.5`**, PV of Terminal Value is **`$298,811` million**, yielding **Implied Enterprise Value of `$406,719` million**. Deducting Gross Debt (`-$76,075M`) and NCI (`-$1,078M`) and adding Cash (`+$36,425M`) yields **Implied Equity Value of `$365,991` million**, or **`$126.71` per ADR** (`+32.7%` upside).
  - **TV `%` of EV Diagnostic Disclosure:** PV of Terminal Value represents **`73.5%`** of Perpetuity Enterprise Value—slightly above the `50%–70%` mature-company diagnostic benchmark (`validate_dcf.py` informational warning). Per strict analytical discipline, we do **not** artificially tune WACC or `g` to suppress this diagnostic; the `73.5%` share economically reflects Shell's long-lived 30-year LNG liquefaction assets (LNG Canada Phases 1 & 2, Qatar NFE/NFS, Montney inventory) and our conservative deduction of `$4.4B/yr` IFRS 16 lease CapEx during the 5-year explicit window, and is directly cross-checked by our Exit Multiple DCF (`$112.26/ADR`) and Trading Comps (`$95.53/ADR`).
- **Cross-Check — Exit Multiple (`25%` weight):** Applying a **`5.25x` Exit EV/EBITDA** multiple to FY2031E IFRS EBITDA (`$72,342M`) produces undiscounted TV of `$379,794` million. Discounted strictly at **end-of-year `N = 5.0`** (`(1 + 8.12%)^5.0`), PV of Exit TV is **`$257,060` million**, yielding Implied EV of `$364,969` million, Equity Value of `$324,241` million, and **`$112.26` per ADR** (`+17.6%` upside).

### Live 5×5 DCF Sensitivity Matrices (Per NYSE: SHEL ADR)

**Table 4A: Perpetuity DCF Sensitivity — WACC vs. Terminal Growth Rate (`g`) (`DCF!B74:G79`)**

| WACC \ Terminal `g` | `1.00%` | `1.25%` | **`1.50%` (Base)** | `1.75%` | `2.00%` |
|---|---:|---:|---:|---:|---:|
| **`7.12%`** (`-100 bps`) | $140.20 | $145.44 | $151.16 | $157.40 | $164.25 |
| **`7.62%`** (`-50 bps`) | $128.78 | $133.18 | $137.93 | **$143.09** | $148.71 |
| **`8.12%` (Base)** | $118.97 | $122.70 | **`$126.71`** | $131.04 | $135.72 |
| **`8.62%`** (`+50 bps`) | $110.45 | **$113.64** | $117.06 | $120.73 | $124.68 |
| **`9.12%`** (`+100 bps`) | $102.98 | $105.74 | $108.69 | $111.83 | $115.20 |

**Table 4B: Exit Multiple DCF Sensitivity — WACC vs. Terminal Exit EV/EBITDA Multiple (`DCF!B83:G88`)**

| WACC \ Exit Multiple | `4.25x` | `4.75x` | **`5.25x` (Base)** | `5.75x` | `6.25x` |
|---|---:|---:|---:|---:|---:|
| **`7.12%`** (`-100 bps`) | $99.56 | $108.44 | $117.32 | $126.20 | $135.08 |
| **`7.62%`** (`-50 bps`) | $97.41 | $106.08 | $114.75 | **$123.43** | $132.10 |
| **`8.12%` (Base)** | $95.30 | $103.78 | **`$112.26`** | $120.73 | $129.21 |
| **`8.62%`** (`+50 bps`) | $93.26 | **$101.54** | $109.82 | $118.11 | $126.39 |
| **`9.12%`** (`+100 bps`) | $91.26 | $99.36 | $107.45 | $115.55 | $123.64 |

---

## 5. COMPARABLE COMPANY ANALYSIS (10 INTEGRATED OIL & GAS PEERS)

We benchmark Shell against 10 global integrated oil, gas, and scale E&P peers (`XOM`, `CVX`, `TTE`, `BP`, `COP`, `EQNR`, `E`, `CNQ`, `SU`, `EOG`), converting EUR (`1.0972`), CAD (`0.7020`), and NOK (`0.1025`) financials at November 27, 2026 spot FX and computing apples-to-apples Enterprise Value (`MCap + Gross Debt + Pref + NCI - Cash`).

| Statistical Benchmark (10 Peers) | EBITDA Margin | EV / EBITDA (LTM) | EV / DACF (LTM) | Forward P/E | FCF Yield | Div Yield |
|---|---:|---:|---:|---:|---:|---:|
| **Maximum** | 54.1% | 8.01x | 9.73x | 13.04x | 20.8% | 4.8% |
| **75th Percentile** | 45.1% | 5.65x | 7.25x | 11.83x | 11.9% | 4.5% |
| **Median** | **31.8%** | **4.98x** | **5.89x** | **9.10x** | **9.5%** | **3.6%** |
| **25th Percentile** | 24.3% | 4.06x | 4.83x | 7.65x | 7.3% | 2.9% |
| **Minimum** | 19.0% | 1.88x | 3.96x | 7.10x | 6.5% | 2.7% |
| **Shell plc (`SHEL` — LTM Q3 2026A)** | **23.0%** | **4.29x** | **5.13x** | **11.00x*** | **11.3%** | **3.3%** |

*\*Shell Forward P/E reflects `$95.47` current ADR price divided by our conservative normalized FY2027E `$8.68/ADR` diluted EPS (`$80/b` Brent vs. `$95/b` spot); on Street FY2026E–2027E consensus (`yfinance`), SHEL trades at `8.6x` Forward P/E.*

Applying peer quartiles to Shell's **normalized FY2027E** metrics (`EBITDA $66,787M`, `DACF $59,185M`, `Diluted ADR EPS $8.68`):
- **EV / FY2027E EBITDA (`4.06x / 4.98x / 5.65x`):** `$79.69` (Low) / **`$101.13` (Base)** / `$116.48` (High)
- **EV / FY2027E DACF (`4.83x / 5.89x / 7.25x`):** `$84.72` (Low) / **`$106.51` (Base)** / `$134.36` (High)
- **Forward P/E (`7.65x / 9.10x / 11.83x`):** `$66.35` (Low) / **`$78.96` (Base)** / `$102.64` (High)
- **Composite Comps Implied Valuation (`25%` Weight):** **`$76.92` (Low) / `$95.53` (Base) / `$117.83` (High)**

Notice that even on normalized mid-cycle earnings (`$80/bbl` FY27E Brent vs. `$95/bbl` spot), Shell's cash-flow-based peer multiples (`EV/EBITDA $101.13` and `EV/DACF $106.51`) already imply meaningful re-rating upside, while Shell's `~45%` EV/EBITDA discount to U.S. supermajors (`XOM 8.01x`, `CVX 6.86x`) represents substantial multi-year valuation optionality as management executes its buyback flywheel.

---

## 6. BEAR / BASE / BULL SCENARIO ANALYSIS & PROBABILITY WEIGHTING

| Scenario (Workbook `Case`) | Prob. | Mid-Cycle Brent | Mid-Cycle LNG | Terminal `g` / Exit | FY27E EBITDA | FY31E ADR EPS | Blended Value | Weighted Contrib. |
|---|---:|---:|---:|---|---:|---:|---:|---:|
| **Bear Case (`Case = 1`)** | 25% | `$60.00/b` | `$8.00/MMBtu` | `0.75%` / `4.50x` | `$50.4B` | `$5.55` | **`$63.12`** | `$15.78` |
| **Base Case (`Case = 2`)** | 50% | `$75.00/b` | `$10.50/MMBtu` | `1.50%` / `5.25x` | `$66.8B` | `$12.82` | **`$115.30`** | `$57.65` |
| **Bull Case (`Case = 3`)** | 25% | `$86.00/b` | `$12.20/MMBtu` | `2.25%` / `6.00x` | `$80.2B` | `$21.88` | **`$171.68`** | `$42.92` |
| **Probability-Weighted Expected Value** | **100%** | **`$74.00/b`** | **`$10.30/MMBtu`** | — | — | — | **`$116.35`** | **`$116.35`** |

The probability-weighted expected value of **`$116.35/ADR`** (`+21.9%` upside) aligns closely with our `$115.00` Base Case Target Price, confirming an attractive ~2.4:1 Bull-to-Bear risk/reward skew (`+$76.21` Bull upside vs. `-$32.35` Bear downside from `$95.47`).

---

## 7. KEY CATALYSTS & INVESTMENT RISKS

### Dated Catalysts (Next 12–18 Months)
1. **February 4, 2027 — Q4 2026 & Full-Year 2026 Earnings Release:** First full quarter incorporating ARC Resources (`~370 kboe/d`), confirmation of `$5.0B` Q4 buyback completion, 2027 CapEx guidance (`$20–$22B`), and annual `4%+` dividend increase announcement (Q3 2026 Form 6-K Ex-99.3).
2. **Q4 2026 – Q1 2027 — Non-Core Divestment Closings (`~$3.2B+` Cash Proceeds):** Closing of Solenergi/Sprng Energy India (`$1.8B`), RISEC (`$715M`), Cyprus Aphrodite (`up to $720M`), and European onshore renewables exits, reinforcing balance-sheet liquidity and capital discipline (Q3 2026 Form 6-K, p. 3–4).
3. **H1 2027 — ARC Resources Synergy & FCF/Share Accretion Proof Points:** Management guided ARC Resources to be accretive to FCF per share starting in 2027 alongside Canadian Montney-to-Kitimat integration milestones.
4. **FY2027 — Sustained `$14B–$17B` Annual Share Buyback Flywheel:** Ongoing retirement of `~5.5%–6.5%` of shares per year driving `>10%` FCF/share CAGR toward CMD25's 2030 target.

### Principal Downside Risks to Target Price
- **Sustained Crude Collapse (`<$65/bbl` Brent):** Every `-$10/bbl` move in Brent reduces Shell's annual CFFO by roughly `$4.5–$5.5` billion `[ASSUMPTION]`, pulling implied equity value toward our `$63.12` Bear Case.
- **Severe 2027–2028 LNG Glut (`<$8/MMBtu` TTF/JKM):** Faster-than-expected global liquefaction ramp alongside weak Asian industrial demand could compress Integrated Gas margins.
- **Middle East Conflict Escalation / Qatari Outages:** Prolonged disruption to Qatari LNG/GTL shipping lanes could impair physical Integrated Gas volumes.
- **Dutch Supreme Court Climate Ruling / UK Fiscal Tightening:** Adverse judicial or tax rulings could widen Shell's European valuation discount.

---

*DRAFT — FOR INTERNAL ANALYST REVIEW ONLY (NOT INVESTMENT ADVICE). All forward estimates are tagged `[ASSUMPTION]` and subject to human analyst sign-off prior to any external use.*

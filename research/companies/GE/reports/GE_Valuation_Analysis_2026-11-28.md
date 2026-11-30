**DRAFT — FOR INTERNAL ANALYST REVIEW ONLY (NOT INVESTMENT ADVICE)**

# VALUATION ANALYSIS: GE Aerospace (NYSE: GE)

- **Date:** November 28, 2026
- **Current Share Price:** $323.94 (NYSE Close as of November 27, 2026, Yahoo Finance)
- **12-Month Target Price:** **$288.00** (Blended Exact: $287.81)
- **Implied 12-Month Price Return:** **-11.1%** | **Total Return (incl. 0.6% Div. Yield):** **-10.5%**
- **Standardized Investment Rating:** **SELL** *(Scale: Buy >= +15.0% | Hold -10.0% to +15.0% | Sell <= -10.0%)*
- **Linked Financial Model:** `research/companies/GE/models/GE_Financial_Model_2026-11-28.xlsx` *(9 tabs, 1,443 live formulas, verified 0 errors via `recalc_xlsx.py` & PASS via `validate_dcf.py`)*
- **Prepared for Review By:** `[ANALYST NAME — REVIEW REQUIRED]`

---

## 1. EXECUTIVE VALUATION SUMMARY

GE Aerospace owns arguably the highest-quality industrial franchise in public markets—a **5.0/5.0 economic moat** powering ~75% of commercial airline departures, backed by **`$212.1B` in Remaining Performance Obligations** (`$178.7B` high-margin services as of Q3 2026), **27%+ CES segment operating margins**, and a proven lean operating culture (`FLIGHT DECK`) under Chairman & CEO Larry Culp. Our Base Case projects **Adjusted Revenue compounding at an 8.4% CAGR from FY2026E (`$50.6B`, +19.5% YoY) to FY2031E (`$75.7B`)**, with **Core Aerospace Operating Margins expanding +430 bps to 25.9%** and **Non-GAAP Free Cash Flow more than doubling from `$8.2B` (FY26E, CFOA - Net CapEx) to `$18.2B` (FY31E)**.

**However, a great business is not automatically a great stock at any price.** At **$323.94/share** (`$337.7B` TSM diluted market cap, `$347.0B` Core EV), GE Aerospace trades at **`29.4x` LTM Core EV/EBITDA** (a **+45% premium** to our 7-peer aerospace propulsion & aftermarket median of `20.3x`) and **`35.0x` FY2027E Adjusted P/E** (`33.1x` on Street forward EPS vs. `24.5x` peer median) amidst an elevated **`4.94%` 10-Year US Treasury yield** (`9.63%` WACC). Our multi-methodology valuation—blending **55% Intrinsic DCF** (20% Perpetuity Growth + 35% Exit Multiple) and **45% Forward Trading Comparables** (25% FY2027E EV/EBITDA + 20% FY2027E P/E)—derives a **12-Month Target Price of $288.00 (-11.1% downside)**, triggering a standardized **SELL** rating. We view `$260–$280` (aligned with the Investment Committee's `$260.00` disciplined entry target and our low-to-mid blended range) as a far more attractive risk-adjusted entry point.

| Valuation Methodology | Weight | Low ($/sh) | Base ($/sh) | High ($/sh) | Weighted Base | Implied Return |
|---|---:|---:|---:|---:|---:|---:|
| **DCF — Perpetuity Growth** (WACC 9.63%, g 3.00%) | 20% | $186.63 | **$212.99** | $248.65 | $42.60 | -34.3% |
| **DCF — Exit Multiple** (WACC 9.63%, 22.0x FY31E EBITDA) | 35% | $299.87 | **$332.55** | $366.62 | $116.39 | +2.7% |
| **Trading Comps — FY2027E EV/EBITDA** (17.8x / 22.7x / 25.1x) | 25% | $243.75 | **$298.73** | $347.45 | $74.68 | -7.8% |
| **Trading Comps — FY2027E Forward P/E** (22.7x / 29.2x / 33.6x) | 20% | $221.87 | **$270.70** | $328.77 | $54.14 | -16.4% |
| *52-Week Trading Range (Market Reference)* | *0%* | *$268.91* | *$323.94* | *$388.84* | *$0.00* | *0.0%* |
| *Wall Street Consensus Target (Yahoo Finance Reference)* | *0%* | *$280.00* | *$378.43* | *$440.00* | *$0.00* | *+16.8%* |
| **BLENDED 12-MONTH TARGET PRICE** | **100%** | **$245.54** | **$287.81** | **$329.88** | **$287.81 → $288.00** | **-11.1%** |

*Note: Low/High ranges in the table reflect ±50 bps WACC & ±50 bps g (DCF Perpetuity), ±50 bps WACC & ±2.0x Exit Multiple (DCF Exit), and peer quartile ranges (Comps). Precedent M&A transactions are assigned 0% weight because GE Aerospace ($338B market cap) is not an acquisition target. All projections tagged `[ASSUMPTION]`.*

---

## 2. WEIGHTED AVERAGE COST OF CAPITAL (WACC) BUILD

We construct WACC strictly on a **Gross Capitalization basis (`E + D + P`)** per institutional standards, excluding Non-Controlling Interest (`$229M`, deducted in the Enterprise-to-Equity bridge) and avoiding Net Debt weights:

| WACC Component | Symbol | Value | Source / Methodology |
|---|---|---:|---|
| Risk-Free Rate (10-Year US Treasury) | $R_f$ | **4.94%** | Yahoo Finance `^TNX` close `4.936%` as of 2026-11-27 |
| Levered Equity Beta (Standalone Aerospace) | $\beta$ | **1.05** | `[ASSUMPTION]` Anchored to propulsion/aftermarket peers (median 1.02); raw 5Y GE beta (`1.41`) reflects pre-2024 conglomerate spin-offs |
| Equity Risk Premium (US Implied) | $ERP$ | **4.75%** | `[ASSUMPTION]` Damodaran implied US ERP in ~4.9% $R_f$ regime |
| **Cost of Equity (CAPM)** | **$K_e$** | **9.93%** | `4.94% + 1.05 × 4.75%` |
| Pre-Tax Cost of Debt | $K_d$ | **5.50%** | `[ASSUMPTION]` 10Y UST `4.94%` + ~56 bps Moody's A2 / S&P A- spread (Q3 2026 10-Q p. 9) |
| Marginal Corporate Tax Rate | $t$ | **21.00%** | US Federal statutory rate for debt interest tax shield |
| **After-Tax Cost of Debt** | **$K_d(1-t)$** | **4.35%** | `5.50% × (1 - 21.0%)` |
| Market Value of Equity ($323.94 × 1,042.4M TSM sh) | $E$ | **$337,682M** | **94.59%** weight (`E / (E + D + P)`) |
| Total Gross Debt (Q3 2026A ST + LT Borrowings) | $D$ | **$19,326M** | **5.41%** weight (Q3 2026 10-Q Note 10; excludes ASC 842 operating leases) |
| Preferred Stock | $P$ | **$0M** | **0.00%** weight (fully redeemed in 2023; FY2025 10-K) |
| **Weighted Average Cost of Capital (WACC)** | **WACC** | **9.63%** | `(94.59% × 9.93%) + (5.41% × 4.35%)` |

*Sensitivity Note: Applying GE's raw 5-year historical beta of `1.41` (which incorporates 2021–2024 pre-spin conglomerate volatility) would lift $K_e$ to `11.64%` and WACC to `11.24%`, reducing DCF intrinsic value by a further ~18–22%.*

---

## 3. DISCOUNTED CASH FLOW (DCF) VALUATION

### 3.1 Core Aerospace UFCF Projections (FY2027E–FY2031E Base Case)

Because the valuation date is **November 28, 2026** (eleven months into FY2026), we anchor FY2026E to management's raised Q3 2026 guidance (`$50.6B` Adjusted Revenue, `$10.9B` Core EBIT) and discount the **five full forward fiscal years FY2027E–FY2031E** using the **mid-year convention** (`t = 0.5, 1.5, 2.5, 3.5, 4.5`). **Stock-Based Compensation (`~0.9%` of revenue) is retained as a real operating expense inside Core EBIT/UFCF** (never added back), and run-off insurance cash flows (ERAC/UFLIC) are excluded alongside both insurance investment securities (`$35.9B`) and insurance liabilities (`$34.1B`) to prevent balance-sheet distortion.

| Core Aerospace UFCF Build ($M) `[ASSUMPTION]` | FY2026E (Anchor) | FY2027E | FY2028E | FY2029E | FY2030E | FY2031E | 5Y CAGR / Sum |
|---|---:|---:|---:|---:|---:|---:|---:|
| Adjusted Revenue (ex-Insurance) | $50,585 | $56,124 | $61,480 | $66,535 | $71,316 | $75,740 | **8.4% CAGR** |
| *YoY Growth %* | *+19.5%* | *+11.0%* | *+9.5%* | *+8.2%* | *+7.2%* | *+6.2%* | — |
| Core Aerospace EBIT (incl. SBC) | $10,924 | $12,658 | $14,472 | $16,232 | $17,996 | $19,633 | **12.4% CAGR** |
| *Core EBIT Margin %* | *21.6%* | *22.6%* | *23.5%* | *24.4%* | *25.2%* | *25.9%* | *+430 bps* |
| Less: Cash Taxes on Core EBIT (19.0%) | ($1,966) | ($2,405) | ($2,750) | ($3,084) | ($3,419) | ($3,730) | — |
| **NOPAT** | **$8,958** | **$10,253** | **$11,722** | **$13,148** | **$14,577** | **$15,903** | — |
| Plus: Depreciation & Amortization | $1,315 | $1,459 | $1,598 | $1,730 | $1,854 | $1,969 | — |
| *Memo: Core Aerospace EBITDA (Margin %)* | *$12,239 (24.2%)* | *$14,117 (25.2%)* | *$16,071 (26.1%)* | *$17,962 (27.0%)* | *$19,850 (27.8%)* | *$21,602 (28.5%)* | **12.0% CAGR** |
| Less: Net Capital Expenditures | ($1,489) | ($1,756) | ($1,867) | ($1,898) | ($1,968) | ($2,021) | — |
| Less: Change in Operating NWC (+ = Outflow) | ($569) | $1,375* | $1,397* | $1,284* | $1,252* | $1,134* | — |
| **Unlevered Free Cash Flow (UFCF)** | **$8,215** | **$11,332** | **$12,851** | **$14,264** | **$15,715** | **$16,985** | **$71,147M Sum** |
| Mid-Year Discount Period ($t - 0.5$) | Anchor | 0.5 | 1.5 | 2.5 | 3.5 | 4.5 | — |
| Mid-Year Discount Factor (at 9.63% WACC) | — | 0.9551 | 0.8712 | 0.7947 | 0.7249 | 0.6612 | — |
| **Present Value of Explicit UFCF** | — | **$10,823** | **$11,196** | **$11,336** | **$11,392** | **$11,231** | **$55,978M** |

*(Note: Structural negative operating working capital in aerospace—where progress collections, LTSA contract liabilities, and sales discount accruals expand faster than net receivables/inventories as services scale—provides a modest recurring working-capital tailwind of ~$1.1B–$1.4B/yr across FY27E–FY31E, consistent with GE Aerospace's >100% FCF conversion track record.)*

### 3.2 Terminal Value, Diagnostic Disclosure & Complete Equity Bridge

| Bridge Component ($M except per-share) | Perpetuity Growth (g = 3.00%) | Exit Multiple (22.0x FY31E EBITDA) |
|---|---:|---:|
| Sum of PV of Explicit UFCFs (FY2027E–FY2031E) | $55,978 | $55,978 |
| Undiscounted Terminal Value | $264,007 *(at t = 4.5)* | $475,250 *(at t = 5.0)* |
| Terminal Discounting Basis | Mid-Year `(1 + 9.63%)^4.5` | Strict End-of-Year `(1 + 9.63%)^5.0` |
| **PV of Terminal Value** | **$174,568** *(75.7% of EV)* | **$299,986** *(84.3% of EV)* |
| **Implied Enterprise Value (EV)** | **$230,546** | **$355,964** |
| Less: Total Gross Debt (Q3 2026A, Note 10) | ($19,326) | ($19,326) |
| Less: Preferred Stock | $0 | $0 |
| Less: Non-Controlling Interest (Q3 2026A BS) | ($229) | ($229) |
| Plus: Operating Cash & ST Time Deposits (Q3 2026A) | $10,264 | $10,264 |
| Plus: Non-Operating Equity Investments | $0 | $0 |
| **Implied Equity Value** | **$221,255** | **$346,673** |
| Fully Diluted Shares — TSM (`1,033.35M` basic + `3.87M` RSUs/PSUs + `5.20M` ITM options) | 1,042.42M | 1,042.42M |
| **Implied Share Price** | **$212.99** *(-34.3%)* | **$332.55** *(+2.7%)* |

**Terminal Value Concentration Disclosure (`75.9%` of EV):** Perpetuity TV accounts for **`75.9%`** of implied Enterprise Value (exact model figure from `DCF!C66`), exceeding the `50%–70%` mature-company diagnostic benchmark. Per institutional discipline, we **do NOT tune WACC or `g`** to force TV/EV inside `50%–70%`. Instead, we disclose the economic driver transparently: GE Aerospace's installed base of >10,000 LEAP engines and impending GE9X widebody fleet will still be entering their highest-margin 1st and 2nd shop-visit waves well beyond Year 5 (2031–2040). Because a 5-year Perpetuity Growth model compresses the implied exit EV/EBITDA to **`12.86x`** (a steep discount to the `20.3x` aerospace peer median), we assign **20% weight to Perpetuity Growth** (pure high-rate intrinsic floor) and **35% weight to Exit Multiple DCF** (`22.0x` FY2031E EBITDA = `$332.55/sh`).

### 3.3 Live-Formula 5×5 Sensitivity Tables

#### Grid 1: Perpetuity Growth Implied Share Price (`WACC` vs. `Terminal Growth g`)

| WACC \ Terminal g | 2.00% | 2.50% | **3.00% (Base)** | 3.50% | 4.00% |
|---|---:|---:|---:|---:|---:|
| **8.63%** (-100 bps) | $219.63 | $234.74 | $252.53 | $273.79 | $299.65 |
| **9.13%** (-50 bps) | $203.49 | $216.27 | $231.14 | $248.65 | $269.57 |
| **9.63% (Base)** | $189.48 | $200.41 | **[$212.99]** | $227.62 | $244.85 |
| **10.13%** (+50 bps) | $177.20 | $186.63 | $197.39 | $209.76 | $224.16 |
| **10.63%** (+100 bps) | $166.35 | $174.55 | $183.84 | $194.42 | $206.60 |

#### Grid 2: Exit Multiple Implied Share Price (`WACC` vs. `FY2031E Exit EV/EBITDA`)

| WACC \ Exit Multiple | 18.0x | 20.0x | **22.0x (Base)** | 24.0x | 26.0x |
|---|---:|---:|---:|---:|---:|
| **8.63%** (-100 bps) | $292.50 | $319.91 | $347.31 | $374.72 | $402.12 |
| **9.13%** (-50 bps) | $286.27 | $313.05 | $339.83 | $366.62 | $393.40 |
| **9.63% (Base)** | $280.20 | $306.37 | **[$332.55]** | $358.73 | $384.91 |
| **10.13%** (+50 bps) | $274.29 | $299.87 | $325.46 | $351.05 | $376.64 |
| **10.63%** (+100 bps) | $268.53 | $293.55 | $318.56 | $343.58 | $368.59 |

*Key Takeaway: Even in Grid 2 (Exit Multiple DCF), justifying GE's current `$323.94` price requires holding a `22x` exit multiple five years out at a `9.63%` WACC—leaving virtually zero upside if multiples mean-revert toward the `20.3x` peer median (`$306.37`) or if WACC rises +50 bps (`$299.87` at `20x`).*

---

## 4. COMPARABLE COMPANY ANALYSIS

We benchmark GE Aerospace against **7 global aerospace propulsion and aftermarket peers**, with all European peers (`RR.L`, `SAF.PA`, `MTX.DE`) translated to USD at November 27, 2026 spot FX (`1.0972 USD/EUR`, `1.3107 USD/GBP`) to guarantee currency consistency:

| Company (Ticker) | Market Cap ($M) | Enterprise Value ($M) | LTM Rev ($M) | Rev Growth | Gross Margin | LTM EBITDA ($M) | EBITDA Margin | EV / EBITDA (LTM) | Forward P/E |
|---|---:|---:|---:|---:|---:|---:|---:|---:|---:|
| RTX Corporation (RTX) | $267,837 | $297,538 | $95,987 | 11.1% | 21.1% | $16,960 | 17.7% | 17.5x | 24.5x |
| Rolls-Royce Holdings (RR.L) | $140,279 | $137,512 | $30,363 | 20.6% | 28.8% | $6,681 | 22.0% | 20.6x | 25.8x |
| Safran SA (SAF.PA) | $138,306 | $136,592 | $36,832 | 16.0% | 46.8% | $6,719 | 18.2% | 20.3x | 24.4x |
| MTU Aero Engines (MTX.DE) | $20,918 | $22,133 | $10,449 | 13.6% | 18.0% | $1,567 | 15.0% | 14.1x | 17.1x |
| TransDigm Group (TDG) | $64,161 | $96,722 | $10,557 | 22.6% | 59.7% | $5,357 | 50.7% | 18.1x | 21.0x |
| Howmet Aerospace (HWM) | $86,455 | $90,569 | $9,731 | 29.4% | 36.6% | $3,057 | 31.4% | 29.6x | 32.7x |
| HEICO Corporation (HEI) | $47,921 | $50,221 | $5,177 | 23.1% | 40.4% | $1,474 | 28.5% | 34.1x | 47.4x |
| **Maximum** | — | — | — | **29.4%** | **59.7%** | — | **50.7%** | **34.1x** | **47.4x** |
| **75th Percentile** | — | — | — | **22.9%** | **43.6%** | — | **30.0%** | **25.1x** | **29.2x** |
| **Peer Median** | — | — | — | **20.6%** | **36.6%** | — | **22.0%** | **20.3x** | **24.5x** |
| **25th Percentile** | — | — | — | **14.8%** | **25.0%** | — | **18.0%** | **17.8x** | **22.7x** |
| **Minimum** | — | — | — | **11.1%** | **18.0%** | — | **15.0%** | **14.1x** | **17.1x** |
| **GE Aerospace (GE) — Core LTM / FY27E** | **$337,682** | **$346,973** | **$49,398** | **19.5%** | **31.1%** | **$11,802** | **23.9%** | **29.4x** | **35.0x*** |

*\*Source: Yahoo Finance market data as of 2026-11-27; GE Aerospace LTM Core Adjusted Revenue `$49,398M` & Core EBITDA `$11,802M` from Q3 2026 10-Q; GE Forward P/E = `$323.94 / $9.25` our FY2027E Adjusted EPS (`35.0x`; `33.1x` on Street consensus FY27E EPS).*

### Relative Valuation Interpretation
- **Justified Quality Premium — Already Over-Discounted:** GE Aerospace clearly merits a **meaningful premium to the `20.3x` peer median** (and well above RTX `17.5x` and MTU `14.1x`) given its 75% commercial flight coverage, 27%+ CES margins, and `$212B` backlog. Applying a **22.7x FY2027E EV/EBITDA multiple** (exact midpoint between Peer Median `20.3x` and 75th Percentile `25.1x`) to our FY2027E Core EBITDA (`$14,117M`) yields **$298.73/share (-7.8%)**; applying the **75th Percentile Forward P/E (`29.2x`)** to FY2027E Adjusted EPS (`$9.25`) yields **$270.70/share (-16.4%)**.
- Even awarding GE Aerospace a top-quartile aerospace valuation leaves `-8%` to `-16%` downside from `$323.94`, confirming that today's share price reflects scarcity-multiple exuberance (comparable to smaller pure-play component monopolies HWM `29.6x` and HEI `34.1x` that lack GE's negative-margin OE engine ramp and `$34.1B` legacy LTC insurance overhang).

---

## 5. SCENARIO ANALYSIS & PROBABILITY-WEIGHTED CROSS-CHECK

Toggling the single `Case` selector (`Scenarios!B4`) across Bear (`Case=1`), Base (`Case=2`), and Bull (`Case=3`) yields fully reconciled 3-statement and DCF outputs:

| Scenario | Probability | FY26E–31E Adj. Rev CAGR | FY31E Core EBIT Margin | DCF Perpetuity | DCF Exit Multiple | Blended 12M Target | Weighted Contrib. | Implied Return |
|---|---:|---:|---:|---:|---:|---:|---:|---:|
| **Bear Case** (`Case=1`) | 20% | 5.5% | 22.7% | $147.91 | $213.70 | **$217.89** | $43.58 | -32.7% |
| **Base Case** (`Case=2`) | 60% | 8.4% | 25.9% | $212.99 | $332.55 | **$287.81** | $172.69 | -11.2% |
| **Bull Case** (`Case=3`) | 20% | 10.7% | 29.0% | $280.42 | $463.12 | **$362.23** | $72.45 | +11.8% |
| **Probability-Weighted EV** | **100%** | — | — | — | — | — | **$288.71** | **-10.9%** |

*Notice the striking asymmetric skew at `$323.94`: even our **Bull Case** (10.7% 5Y CAGR, 29.0% Core EBIT margin, 25.0x exit multiple) generates only **+11.8% upside (`$362.23`)**, whereas our **Bear Case** (traffic slowdown + multiple compression to 18.0x) exposes investors to **-32.7% downside (`$217.89`)** — an unfavorable ~`1:3` upside-to-downside ratio at current prices.*

---

## 6. CATALYSTS, PRO FORMA CPP NOTE & KEY RISKS TO OUR RATING

### Upcoming 12–18 Month Catalysts
1. **Q4 2026 Earnings & Formal FY2027 Guidance (Late January 2027):** Key test of whether commercial services growth decelerates gracefully to low-double-digits and whether FY2027 EPS guidance clears lofty buy-side expectations (`>$9.50`).
2. **LEAP-1B Durability Kit Fleet Rollout (Q1 2027):** Fleet introduction on Boeing 737 MAX engines; field durability confirmation directly impacts LTSA margin trajectory.
3. **Antitrust Review & Closing of `$11.75B` Consolidated Precision Products (CPP) Acquisition (H2 2027):** Planned funding (`~$7B` cash + `~$4.75B` new debt) will raise gross debt toward `~$24B` and test antitrust remedies regarding CPP's third-party OEM customers. *(Standalone projections exclude unclosed CPP pending private financial disclosure; assuming CPP trades at ~14–16x EBITDA `[ASSUMPTION]`, the deal could add `~$750M–$850M` EBITDA while absorbing `$11.75B` of net cash/debt—broadly value-neutral near-term with long-term supply-chain de-risking upside.)*
4. **Boeing 777X Certification & GE9X Entry-into-Service Updates (2027):** Timing dictates near-term OE launch loss drag (`~$300M–$500M`/yr).
5. **CEO Succession Clarity (2027):** Larry Culp's current contract runs through 2027 (extendable to 2028); any succession announcement will be a major sentiment catalyst.

### Key Upside Risks to Our SELL Rating
- **Sustained >15% Services Growth Through 2028:** If global RPKs remain buoyant and P&W GTF groundings extend longer than expected, CFM56 shop visits and LEAP spare-parts pricing could push FY2027E EPS above `$9.80–$10.00`.
- **10-Year Treasury Yield Decline (`4.94% → 4.00%`):** A -100 bps drop in WACC (`9.63% → 8.63%`) lifts our Blended Target by ~`$22–$30/sh` toward `$310–$318`, narrowing downside to Hold territory.
- **Accretive CPP Synergies & Accelerated Buybacks:** Faster-than-expected `$20B` buyback execution or transformative CPP casting synergies could sustain GE's scarcity premium.

---
*Disclaimer: DRAFT — FOR INTERNAL ANALYST REVIEW ONLY. Not investment advice or a solicitation to buy or sell any security.*

> **DRAFT — FOR INTERNAL ANALYST REVIEW ONLY (NOT INVESTMENT ADVICE)**
> All forward projections, scenario parameters, and valuation multiples are labeled `[ASSUMPTION]` unless cited to audited SEC filings or market data. Stage for human analyst review prior to external use.

# VALUATION ANALYSIS: Novo Nordisk A/S (`NYSE: NVO` / `CPH: NOVO-B.CO`)

**Report Date:** 2026-11-30 | **Market Close:** 2026-11-27 | **Prepared for Review By:** `[ANALYST NAME — REVIEW REQUIRED]`
**Model Workbook:** [`NVO_Financial_Model_2026-11-30.xlsx`](../models/NVO_Financial_Model_2026-11-30.xlsx) (`1,722` live formulas, `0` errors, `0` uncached, `BS Check = 0.00` across Bear/Base/Bull)

---

## 1. EXECUTIVE VALUATION SUMMARY

We initiate coverage on **Novo Nordisk A/S (`NYSE: NVO` 1:1 USD ADR / `CPH: NOVO-B.CO`)** with a **Buy** rating and a blended 12-month Target Price of **`$57.00`** per NYSE ADR (`$57.27` unrounded; **`+39.4%` price upside** vs. `$41.07` close on `2026-11-27`, or **`+43.6%` total expected return** including the `4.2%` forward cash dividend yield) and **`DKK 390.00`** per Copenhagen Class B share (`DKK 390.14` unrounded; **`+39.0%` price upside** vs. `DKK 280.60` close at spot FX `6.8126 DKK/USD`).

Following a `-72.3%` peak-to-trough drawdown from June 2024 (`$148.15` / `DKK 1,033.20`), Novo Nordisk trades at **`8.7x` FY2026E Core EBITDA** (`9.2x` FY2027E trough EBITDA) and **`13.3x` FY2027E Adjusted Diluted EPS** — a **`-41%` EV/EBITDA discount** and **`-24%` Forward P/E discount** to our 10-company Global Large-Cap Biopharma peer group (`14.7x` median EV/EBITDA; `17.4x` median NTM P/E) despite generating **`80.3%` adjusted gross margins (`+610 bps` vs. peer median)** and **`48.8%` Core EBITDA margins (`+890 bps` vs. peer median)**. At `$41.07`, the market is effectively pricing permanent structural FCF contraction (`~-2%` to `-3%` perpetual decline), over-penalizing the well-telegraphed January 2027 U.S. pricing reset while under-crediting three tangible value drivers: (1) first-mover commercial breakout of **`Wegovy®` pill** (`DKK 5,394M` Q3 2026 / `DKK 10,868M` 9M 2026 across 8 countries); (2) post-peak **CapEx moderation** from `DKK 60.1B` (FY2025) to `~DKK 50B` (FY2026E) and `~DKK 27.5B–38.5B` (FY2027E–FY2031E), unlocking `DKK 95B–119B` in annual FCF by FY2028E–FY2031E; and (3) next-generation patent-cliff bridges (`CagriSema` FDA decision H1 2027, Phase 3 `zenagamtide`/amycretin, `efruxifermin` MASH, and `Frehemgo®`).

| Headline Valuation Metric | `NYSE: NVO` (USD 1:1 ADR) | `CPH: NOVO-B.CO` (DKK Home) | Notes / Source |
|---|---:|---:|---|
| **Investment Rating** | **Buy** | **Buy** | Standardized scale: Buy `>= +15%`, Hold `-10% to +15%`, Sell `<= -10%` |
| **Current Share Price (2026-11-27 Close)** | **`$41.07`** | **`DKK 280.60`** | Yahoo Finance close `2026-11-27`; Spot FX `DKK=X = 6.8126` |
| **Blended 12M Target Price (Raw)** | `$57.27` | `DKK 390.14` | 50% DCF Perp / 25% DCF Exit / 25% Global Biopharma Comps |
| **Blended 12M Target Price (Headline Rounded)** | **`$57.00`** | **`DKK 390.00`** | Rounded to nearest `$1` / `DKK 5` |
| **Implied 12M Price Return %** | **`+39.4%`** | **`+39.0%`** | Exact return vs. `2026-11-27` close (`+38.8%` on `$57` rounded) |
| **Forward Cash Dividend Yield (FY2026E)** | `4.2%` | `4.2%` | `DKK 11.70` DPS floor (`~50%` payout policy; FY25A `DKK 11.70`) |
| **Implied 12M Total Expected Return %** | **`+43.6%`** | **`+43.2%`** | Price appreciation + forward dividend yield |
| **Probability-Weighted Scenario Value** | **`$57.56`** | **`DKK 392.12`** | `25%` Bear (`$35.41`) / `55%` Base (`$57.27`) / `20%` Bull (`$86.04`) |

---

## 2. WEIGHTED AVERAGE COST OF CAPITAL (DKK NOMINAL GROSS-CAP WACC)

Because Novo Nordisk's audited IFRS financial statements and projected Unlevered Free Cash Flows (UFCF) are denominated in **Danish Kroner (DKK)**, we construct a currency-matched **DKK Nominal Gross-Capitalization WACC** (`WACC` tab, output cell `WACC!C30 = 7.53%`, named `DCF_WACC`). Consistent with institutional DCF discipline, capital weights are computed strictly on **gross capitalization (`Market Cap + Total Gross Borrowings + Preferred Stock = 100.0%`)**, never net debt.

| WACC Component | Value | Weight / Basis | Source / Rationale |
|---|---:|---:|---|
| **Risk-Free Rate (`Rf`)** | **`3.07%`** | DKK Nominal | Danish 10-Year Government Bond yield (`2026-11-27/30`, Danmarks Nationalbank / TradingEconomics) |
| **Blume-Adjusted Equity Beta (`β`)** | **`0.95`** | `2/3 Raw + 1/3(1.0)` | `[ASSUMPTION]` Blended between 5Y monthly Blume (`0.77`) & 2Y weekly Blume (`1.10`) vs. `^GSPC` |
| **Equity Risk Premium (`ERP`)** | **`5.25%`** | Denmark AAA | Damodaran developed-market AAA sovereign ERP (`0.00%` country risk premium) |
| **Cost of Equity (`Ke`)** | **`8.06%`** | `Rf + β × ERP` | `3.07% + 0.95 × 5.25% = 8.0575%` |
| **Pre-Tax Cost of Debt (`Kd`)** | **`3.45%`** | DKK / EUR Hedged | FY2025 Form 20-F Note 4.6 Eurobond schedule (`EUR 16.3B`, 10Y tranches `3.375%–3.625%`) |
| **Marginal Corporate Tax Rate** | **`22.00%`** | Denmark Statutory | Danish statutory rate (`22.0%`; aligns with FY2026 ETR guidance `21%–23%`) |
| **After-Tax Cost of Debt** | **`2.69%`** | `Kd × (1 - Tax)` | `3.45% × (1 - 22.0%) = 2.6910%` |
| **Diluted Equity Market Cap (`E`)** | `DKK 1,234,994M` | **`90.18%`** | `$41.07 × 6.8126 × 4,413.95M` TSM diluted shares (`$181.3B`) |
| **Total Gross Borrowings (`D`)** | `DKK 134,480M` | **`9.82%`** | Q3 2026 Form 6-K App. 3: `117,742M` NC + `16,738M` Curr (incl. `8,403M` IFRS 16 leases) |
| **Preferred Stock (`P`)** | `DKK 0M` | **`0.00%`** | Q3 2026 Form 6-K App. 3 (`NCI = DKK 0M`) |
| **Total Gross Capitalization (`E+D+P`)** | `DKK 1,369,474M` | **`100.00%`** | Weight sum check `= 100.00%` |
| **DKK Nominal Gross-Cap WACC** | **`7.53%`** | **`(90.18%×8.06%)+(9.82%×2.69%)`** | Linked live into `DCF!C21` (`DCF_WACC`) |

---

## 3. DISCOUNTED CASH FLOW (DCF) VALUATION (`FY2027E–FY2031E`)

### Horizon Selection, Operating Assumptions & SBC Discipline

Because our valuation date (`2026-11-27`) sits roughly one month prior to FY2027, anchoring the 5-year explicit DCF cleanly on **`FY2027E–FY2031E`** (following our `FY2026E` current-year bridge incorporating 9M 2026 actuals and the one-time Q1 2026 `DKK 26,760M` 340B accounting reversal) eliminates stub-year and accounting-reversal distortion while explicitly modeling **both** the **January 1, 2027 U.S. IRA (`$274/mo`) + WAC (`$675/mo`) pricing cliff** (Year 1) and the **2031 EU/Japan semaglutide LOE** (Year 5). **Stock-Based Compensation (`DKK 1,800M–2,400M/yr`) is treated strictly as a real economic operating expense** embedded in IFRS EBIT and UFCF (zero SBC add-back!). Recurring intangible/BD additions (`DKK 4,500M–5,000M/yr`) are deducted alongside PP&E CapEx to reflect ongoing pipeline replenishment.

| Base Case Explicit UFCF Build (DKK Millions) `[ASSUMPTION]` | FY2027E | FY2028E | FY2029E | FY2030E | FY2031E | 5Y Total / Avg |
|---|---:|---:|---:|---:|---:|---:|
| **Net Sales (IFRS / Underlying)** | 308,232 | 325,661 | 345,802 | 364,559 | 366,164 | `+4.4%` CAGR |
| **Operating Profit (IFRS EBIT — SBC Expensed)** | 122,484 | 133,773 | 146,220 | 157,454 | 155,586 | `+6.2%` CAGR |
| *EBIT Margin %* | *39.7%* | *41.1%* | *42.3%* | *43.2%* | *42.5%* | *41.8% Avg* |
| **Core EBITDA (= EBIT + Recurring D&A)** | 143,444 | 155,266 | 168,352 | 180,421 | 178,654 | `+5.6%` CAGR |
| Less: Cash Taxes on EBIT (`22.0%` ETR) | (26,946) | (29,430) | (32,168) | (34,640) | (34,229) | (157,414) |
| **NOPAT** | **95,537** | **104,343** | **114,051** | **122,814** | **121,357** | **558,103** |
| Plus: Recurring Depreciation & Amortisation | 20,960 | 21,494 | 22,131 | 22,967 | 23,068 | 110,620 |
| Less: PP&E Capital Expenditures (`12.5% → 7.5%`) | (38,529) | (34,194) | (31,122) | (29,165) | (27,462) | (160,473) |
| Less: Recurring Intangible / BD Additions | (4,500) | (5,000) | (5,000) | (5,000) | (5,000) | (24,500) |
| Plus / (Less): Change in Net Working Capital | (8,052) | 4,033 | 4,132 | 3,932 | 1,680 | 5,725 |
| **Unlevered Free Cash Flow (UFCF)** | **65,416** | **90,675** | **104,192** | **115,549** | **113,643** | **489,475** |
| *UFCF Margin (% of Sales)* | *21.2%* | *27.8%* | *30.1%* | *31.7%* | *31.0%* | *28.4% Avg* |
| Mid-Year Discount Period (`t - 0.5`) | `0.5` | `1.5` | `2.5` | `3.5` | `4.5` | — |
| Discount Factor (`WACC = 7.53%`) | `0.9644` | `0.8968` | `0.8340` | `0.7756` | `0.7213` | — |
| **Present Value of Explicit UFCF (DKKM)** | **63,084** | **81,319** | **86,897** | **89,621** | **81,972** | **402,894** |

*Source: `NVO_Financial_Model_2026-11-30.xlsx` (`DCF` tab, cached LibreOffice values).*

### Terminal Value, TV% Diagnostic Disclosure & Complete Equity Bridge

* **Perpetuity Growth Method (50% Weight, `g = 1.75%`, Mid-Year `t = 4.5`):** We select a conservative perpetuity terminal growth rate of **`1.75%`** (132 bps below the `3.07%` Danish 10Y risk-free rate and well below long-term nominal GDP) specifically to price the **2032 U.S. semaglutide patent expiry** drag offset by post-2030 `Zenagamtide`, `CagriSema`, `Efruxifermin`, and `Rare Disease` growth. Undiscounted TV = `113,643 × 1.0175 / (7.53% - 1.75%) = DKK 2,000,451M`; discounted consistently at mid-year `4.5` years = **`DKK 1,411,665M`** (or `DKK 1,408,665M` exact unrounded -> **Implied EV = `DKK 1,811,559M`**).
  * **TV `%` of EV Disclosure (`77.9%`):** Terminal value accounts for **`77.9%`** of implied Enterprise Value (above the `50%–70%` mature-company diagnostic benchmark). Per institutional valuation discipline, we **do not** artificially raise WACC or cut `g` to force TV/EV inside `50%–70%`. The `77.9%` TV weight reflects two genuine economic drivers: (1) depressed Year 1 (`FY2027E`) explicit UFCF (`DKK 65.4B`) during the peak of the U.S. pricing reset, working-capital WAC unwind (`-DKK 8.1B`), and still-elevated CapEx (`DKK 38.5B`), and (2) strong post-CapEx steady-state FCF generation (`DKK 113.6B` in FY2031E). Crucially, the implied exit EV/EBITDA multiple of our Perpetuity TV is just **`11.0x` FY2031E EBITDA** — well below the `14.7x` peer median — and cross-checks tightly against our Exit Multiple DCF (`$53.76`) and Trading Comps (`$60.67`).
* **Exit Multiple Method (25% Weight, `10.5x` FY2031E EBITDA, Strict EOY `t = 5.0`):** Undiscounted Exit TV = `178,654 × 10.5x = DKK 1,875,867M`; discounted strictly at end-of-year `5.0` (`(1 + 7.53%)^5`) = **`DKK 1,304,358M`** → **Implied EV = `DKK 1,707,252M`**.
* **Enterprise-to-Equity Bridge & TSM Diluted Shares (Q3 2026A BS):**
  * Less: Total Gross Borrowings (`DKK 134,480M`, incl. `8,403M` IFRS 16 leases — 100% consistent with IFRS 16 EBITDA & UFCF where lease rent is not expensed in OpEx)
  * Less: Preferred Stock (`DKK 0M`) and Non-Controlling Interest (`DKK 0M`)
  * Plus: Cash at Bank (`DKK 44,151M`) + Marketable Securities (`DKK 2,201M`) + Investments in Associated Companies (`DKK 219M`) = **`+DKK 46,571M`** (Net Bridge Adjustment = **`-DKK 87,909M`**)
  * **Fully Diluted Shares (TSM):** `4,409.25M` basic shares (`4,465.00M` issued less `55.755M` treasury as of Nov 2, 2026; Q3 2026 6-K p. 13) + `4.70M` unvested RSUs (`$0` strike; FY2025 Note 4.1/5.1) + `0.00M` stock options = **`4,413.95M` diluted shares**.
  * **Implied Perpetuity Equity Value:** `DKK 1,723,650M` → **`DKK 390.50/sh`** / **`$57.32/ADR`** (`+39.6%`).
  * **Implied Exit Multiple Equity Value:** `DKK 1,619,343M` → **`DKK 366.22/sh`** / **`$53.76/ADR`** (`+30.9%`).

### Live-Formula 5×5 Sensitivity Tables (`NYSE: NVO`, USD per 1:1 ADR)

**Table 3A: WACC (`±50/100 bps`) vs. Perpetuity Terminal Growth Rate `g` (`±50/100 bps`)**

| WACC \ Terminal `g` | `0.75%` | `1.25%` | **`1.75%` (Base)** | `2.25%` | `2.75%` |
|---|---:|---:|---:|---:|---:|
| `6.53%` (`-100 bps`) | `$59.18` | `$64.04` | `$69.91` | `$77.15` | `$86.31` |
| `7.03%` (`-50 bps`) | `$54.23` | `$58.24` | `$63.02` | `$68.79` | `$75.92` |
| **`7.53%` (Base WACC)** | `$50.00` | `$53.37` | **`[$57.32]`** | `$62.02` | `$67.70` |
| `8.03%` (`+50 bps`) | `$46.36` | `$49.22` | `$52.53` | `$56.42` | `$61.04` |
| `8.53%` (`+100 bps`) | `$43.18` | `$45.63` | `$48.45` | `$51.71` | `$55.53` |

*Notably, even at the harshest stress corner (`WACC = 8.53%`, `g = 0.75%`), Base Case intrinsic value is `$43.18` — still `+5.1%` above the `$41.07` market close! Range (`±50 bps` WACC & `g`): **`$49.22 – $57.32 – $68.79`**.*

**Table 3B: WACC (`±50/100 bps`) vs. FY2031E Terminal Exit EV/EBITDA Multiple (`±1.0x/2.0x`)**

| WACC \ Exit Multiple | `8.5x` | `9.5x` | **`10.5x` (Base)** | `11.5x` | `12.5x` |
|---|---:|---:|---:|---:|---:|
| `6.53%` (`-100 bps`) | `$47.50` | `$51.83` | `$56.16` | `$60.49` | `$64.82` |
| `7.03%` (`-50 bps`) | `$46.48` | `$50.71` | `$54.94` | `$59.17` | `$63.40` |
| **`7.53%` (Base WACC)** | `$45.49` | `$49.62` | **`[$53.76]`** | `$57.89` | `$62.02` |
| `8.03%` (`+50 bps`) | `$44.53` | `$48.56` | `$52.60` | `$56.64` | `$60.68` |
| `8.53%` (`+100 bps`) | `$43.59` | `$47.53` | `$51.48` | `$55.42` | `$59.37` |

*Range (`±50 bps` WACC & `±1.0x` Exit Multiple): **`$48.56 – $53.76 – $59.17`**.*

---

## 4. COMPARABLE COMPANY ANALYSIS (10 GLOBAL LARGE-CAP BIOPHARMA PEERS)

We benchmark Novo Nordisk against **10 global large-cap biopharma peers** (`LLY`, `AZN`, `NVS`, `RO.SW`, `JNJ`, `ABBV`, `MRK`, `SNY`, `GSK`, `AMGN`) as of `2026-11-27` market close (USD Millions; `Comparable Companies` tab):

| Company (Ticker) | Price (USD) | Mkt Cap ($M) | EV ($M) | Rev Growth | Gross Margin | EBITDA Margin | EV / Rev (LTM) | EV / EBITDA (LTM) | Fwd P/E (NTM) | Div Yield |
|---|---:|---:|---:|---:|---:|---:|---:|---:|---:|---:|
| Eli Lilly (`LLY`) | $1,392.38 | 1,243,667 | 1,284,874 | 38.6% | 83.6% | 53.8% | 14.9x | 27.6x | 27.3x | 0.5% |
| AstraZeneca (`AZN`) | $183.69 | 283,756 | 311,148 | 6.7% | 81.8% | 34.1% | 5.0x | 14.6x | 16.2x | 1.7% |
| Novartis (`NVS`) | $154.08 | 292,385 | 330,032 | 2.1% | 77.6% | 41.8% | 6.0x | 14.3x | 17.0x | 3.0% |
| Roche (`RO.SW`, USD eq.) | $494.67 | 395,089 | 427,204 | -1.2% | 74.2% | 38.1% | 5.7x | 14.9x | 18.7x | 2.4% |
| Johnson & Johnson (`JNJ`) | $275.51 | 661,592 | 690,661 | 5.9% | 67.8% | 34.7% | 7.0x | 20.0x | 23.7x | 1.9% |
| AbbVie (`ABBV`) | $291.88 | 519,421 | 586,520 | 10.3% | 73.7% | 48.2% | 8.9x | 18.4x | 17.9x | 2.4% |
| Merck (`MRK`) | $141.32 | 350,163 | 392,695 | 4.7% | 75.2% | 43.8% | 5.8x | 13.3x | 15.8x | 2.5% |
| Sanofi (`SNY`) | $53.34 | 128,585 | 142,257 | 15.7% | 74.3% | 29.0% | 2.8x | 9.6x | 9.8x | 4.5% |
| GSK (`GSK`) | $50.95 | 102,253 | 122,577 | 4.0% | 73.8% | 34.3% | 3.7x | 10.7x | 10.2x | 3.6% |
| Amgen (`AMGN`) | $474.08 | 260,219 | 301,036 | 7.2% | 70.9% | 45.9% | 7.7x | 16.9x | 21.9x | 2.1% |
| **Maximum** | — | — | — | **38.6%** | **83.6%** | **53.8%** | **14.9x** | **27.6x** | **27.3x** | **4.5%** |
| **75th Percentile** | — | — | — | **9.5%** | **77.0%** | **45.4%** | **7.5x** | **18.0x** | **21.1x** | **2.9%** |
| **Median** | — | — | — | **6.3%** | **74.2%** | **39.9%** | **5.9x** | **14.7x** | **17.4x** | **2.4%** |
| **25th Percentile** | — | — | — | **4.2%** | **73.7%** | **34.4%** | **5.2x** | **13.5x** | **15.9x** | **1.9%** |
| **Minimum** | — | — | — | **-1.2%** | **67.8%** | **29.0%** | **2.8x** | **9.6x** | **9.8x** | **0.5%** |
| **Novo Nordisk (`NVO`, Target)** | **$41.07** | **181,281** | **194,185** | **0.4%** | **80.3%** | **48.8%** | **4.3x** | **8.7x** | **13.3x** | **4.2%** |

*Source: Yahoo Finance market close `2026-11-27`, peer SEC filings, and `NVO_Financial_Model_2026-11-30.xlsx` (`Comparable Companies` tab).*

Applying peer **25th / Median / 75th percentile** multiples to Novo Nordisk's **FY2027E (post-reset trough)** Core EBITDA (`DKK 143,444M`) and Adjusted Diluted EPS (`DKK 21.07`) yields:
* **EV / EBITDA (`13.5x / 14.7x / 18.0x`):** `$61.71` (25th) / **`$67.43` (Median)** / `$83.14` (75th) per NVO ADR.
* **Forward P/E (`15.9x / 17.4x / 21.1x`):** `$49.26` (25th) / **`$53.91` (Median)** / `$65.11` (75th) per NVO ADR.
* **Blended Trading Comps (`50% EV/EBITDA + 50% NTM P/E`):** **`$55.49` (25th)** / **`$60.67` (Median, `DKK 413.32`)** / **`$74.12` (75th)** per NVO ADR!

---

## 5. VALUATION RECONCILIATION, TARGET PRICE & SCENARIO CROSS-CHECK

We blend our three independent standalone methodologies using institutional weights (`50%` DCF Perpetuity Growth / `25%` DCF Exit Multiple / `25%` Global Biopharma Comps; Precedent M&A assigned `0%` weight because Novo Holdings' `77.3%` voting control precludes any takeover).

| Valuation Methodology | Weight | Low (USD) | Base (USD) | High (USD) | Weighted Base (USD) | Base (DKK) | Implied Return |
|---|---:|---:|---:|---:|---:|---:|---:|
| **DCF — Perpetuity Growth (`7.53%` WACC, `1.75%` g)** | `50%` | `$49.22` | `$57.32` | `$68.79` | `$28.66` | `DKK 390.50` | `+39.6%` |
| **DCF — Exit Multiple (`10.5x` FY31E EBITDA, EOY)** | `25%` | `$48.56` | `$53.76` | `$59.17` | `$13.44` | `DKK 366.22` | `+30.9%` |
| **Global Biopharma Comps (`50%` EV/EBITDA + `50%` P/E)** | `25%` | `$55.49` | `$60.67` | `$74.12` | `$15.17` | `DKK 413.32` | `+47.7%` |
| **Blended 12-Month Valuation (100%)** | **`100%`** | **`$50.62`** | **`$57.27`** | **`$67.72`** | **`$57.27`** | **`DKK 390.14`** | **`+39.4%`** |
| **Headline Rounded 12-Month Target Price** | — | — | **`$57.00`** | — | — | **`DKK 390.00`** | **`+38.8%`** |

### Bear / Base / Bull Probability-Weighted Scenario Cross-Check

Toggling the single workbook `Case` selector (`Scenarios!B5`) confirms `BS Check = 0.00` and `Min Cash >= DKK 18.3B` across all three scenarios:

| Scenario (`Case`) | Probability | FY26E–31E Adj Rev CAGR | FY31E EBIT Margin | Implied Value (USD) | Implied Value (DKK) | Return vs. `$41.07` | Weighted Contrib. (USD) |
|---|---:|---:|---:|---:|---:|---:|---:|
| **Bear Case (`Case 1`)** | `25%` | `-3.0%` | `38.3%` | `$35.41` | `DKK 241.20` | `-13.8%` | `$8.85` |
| **Base Case (`Case 2`)** | `55%` | `+3.4%` | `42.5%` | `$57.27` | `DKK 390.14` | `+39.4%` | `$31.50` |
| **Bull Case (`Case 3`)** | `20%` | `+8.8%` | `46.5%` | `$86.04` | `DKK 586.13` | `+109.5%` | `$17.21` |
| **Probability-Weighted Expected Value** | **`100%`** | — | — | **`$57.56`** | **`DKK 392.12`** | **`+40.1%`** | **`$57.56`** |

The `$57.56` probability-weighted expected value reconciles within `$0.29` (`0.5%`) of our `$57.27` blended target (`$57.00` rounded) and demonstrates an asymmetric **~2.9:1 Base/Bear and ~7.9:1 Bull/Bear risk/reward skew** at `$41.07`.

---

## 6. KEY UPCOMING CATALYSTS & VALUATION RISKS

### Dated Catalysts (Q4 2026 – H2 2028)
1. **Jan 1, 2027:** Effective date of U.S. IRA Medicare Part D `$274/month` MFP, voluntary `$675/month` WAC list-price cut across `Wegovy®`/`Ozempic®`, and incoming CFO **Luigi La Corte** assuming office.
2. **Feb 2027 (FY2026 Full-Year Results & Initial FY2027 Guidance):** Critical clearing event quantifying FY2027 net price vs. volume elasticity, working-capital WAC unwind, and updated CapEx/FCF trajectory.
3. **H1 2027 (`CagriSema` & `Frehemgo®` FDA Decisions + `Ozempic®` Pill 25 mg U.S. Decision):** Major regulatory de-risking milestones across both operating segments.
4. **H1–H2 2027 (`Efruxifermin` Phase 3 MASH F2–F3, `CagriSema` REDEFINE 3/11, `UBT251` Phase 2, `Amylin 355` Phase 2):** High-impact pipeline readouts validating post-2031 revenue replacement.
5. **H2 2028 (`Zenagamtide` Oral AMAZE 9 & Subcutaneous AMAZE 7 / AMBITION 7 Phase 3 Readouts):** Pivotal commercial bridge ahead of 2031–2032 semaglutide LOE.

### Quantified Valuation Risks
* **U.S. Net Pricing Downside:** Each incremental `-5%` permanent cut to FY2027E–FY2031E net realized U.S. pricing reduces Base DCF fair value by `~$6.50–$7.50/ADR` `[ASSUMPTION]`.
* **WACC & Sovereign Yield Sensitivity:** A `+100 bps` rise in Danish 10Y yields / WACC (`7.53% → 8.53%`) reduces Perpetuity DCF fair value from `$57.32` to `$48.45` (`-$8.87/ADR`).
* **Pipeline Failure (`CagriSema`/`Zenagamtide`):** Removing `50%` of projected FY2027E–FY2031E Next-Gen revenue and lowering `g` to `1.00%` pushes blended value toward our Bear Case (`$35.41/ADR`, `-13.8%` downside).

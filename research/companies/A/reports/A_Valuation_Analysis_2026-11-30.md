# VALUATION ANALYSIS — AGILENT TECHNOLOGIES, INC. (NYSE: A)

> **DRAFT — FOR INTERNAL ANALYST REVIEW ONLY (NOT INVESTMENT ADVICE)**
> **Analyst:** `[ANALYST NAME — REVIEW REQUIRED]` | **Report Date:** `2026-11-30` | **Valuation As-Of Date:** `2026-11-27`
> **Primary Model Reference:** `research/companies/A/models/A_Financial_Model_2026-11-30.xlsx` (`1,342` live formulas, `0` errors)

---

## 1. Executive Valuation Scorecard

| Valuation Metric | Value | Notes / Basis |
|---|---|---|
| **Investment Rating** | **HOLD** | Standardized Scale: `Buy >= +15%` \| `Hold -10% to +15%` \| `Sell <= -10%` |
| **Current Share Price (`2026-11-27`)** | **$180.05** | NYSE Close (`2026-11-27`, Yahoo Finance) |
| **12-Month Target Price (Rounded)** | **$164.00** | Unrounded Blended Target: **$164.19** (`55%` DCF / `45%` Peer Comps) |
| **Implied 12-Month Price Return** | **-8.9%** | `($164.00 / $180.05) - 1 = -8.91%` |
| **Implied 12-Month Total Return** | **-8.3%** | Includes `0.6%` forward dividend yield (`$1.07` FY27E DPS) |
| **52-Week Trading Range** | **$107.98 – $188.99** | Low `2026-05-20` / High `2026-11-24` (Yahoo Finance) |
| **TSM Fully Diluted Shares** | **284.12M** | `281.85M` basic + `2.04M` RSUs/LTPP + `0.23M` net ITM options |
| **Market Capitalization (Diluted)** | **$51,156.3M** | `$180.05 × 284.123M` diluted shares |
| **Enterprise Value (EV)** | **$52,830.3M** | MCap `$51,156.3M` + Gross Debt `$3,650.0M` − Cash `$1,847.0M` − LT Eq. Inv. `$129.0M` |
| **WACC / Terminal Growth (`g`) / Exit Mult** | **9.69% / 3.00% / 21.0x** | `Rf 4.94%`, `Beta 1.14`, `ERP 4.50%`, Gross Weights `93.3% E / 6.7% D` |
| **Bear / Base / Bull Targets** | **$122 / $164 / $199** | `-32.2%` / `-8.9%` / `+10.5%` (Probability-Weighted Expected Value: **`$162.25`**) |

### Valuation Conclusion

Agilent's operational trajectory is unambiguously strong — FY2026P closed at `$7,551M` revenue (+6.6% core) with `22.6%` GAAP operating margin (`27.4%` Non-GAAP), and FY2027 guidance (`$8.00B–$8.15B` revenue, `$6.73–$6.86` Non-GAAP EPS) confirms durable momentum across biopharma replacements, CrossLab recurring services, Biocare pathology, and PFAS environmental testing. However, following a **+66.7% surge since May 2026**, shares at **$180.05** (`26.6x` FY27E Non-GAAP P/E, `26.7x` LTM GAAP EV/EBITDA, `23.5x` FY27E GAAP EV/EBITDA) trade above both our intrinsic DCF Exit Multiple valuation (`$167.87`) and DCF Perpetuity Growth floor (`$95.54`), and squarely in-line with peer multiples (`$172.15–$180.31`). Blending **55% Intrinsic DCF** (`45%` Exit Multiple + `10%` Perpetuity Growth) and **45% Trading Comps** (`25%` FY27E EV/EBITDA + `20%` FY27E Non-GAAP P/E) produces a 12-month target price of **$164.00 (-8.9%)**, supporting a **HOLD** rating.

---

## 2. Enterprise Value Bridge & TSM Diluted Share Count

Per Agilent's October 31, 2026 Preliminary Consolidated Balance Sheet (Q4 FY2026 Form 8-K, filed `2026-11-23`) and FY2025 Form 10-K Note 5 (Share-Based Compensation):

### 2.1 Treasury Stock Method (TSM) Diluted Share Count
- **Basic Common Shares Outstanding (Oct 31, 2026):** `281.849M` (`281,849,415` shares)
- **Unvested RSUs & Performance Awards (LTPP, `$0` strike):** `2.040M` (100% dilutive; FY25 Form 10-K Note 5)
- **Employee Stock Options Outstanding:** `0.914M` options at `$134.00` weighted-average exercise price → Net TSM dilution at `$180.05` = `0.914M × (1 − $134.00 / $180.05) = 0.234M` shares
- **Total TSM Fully Diluted Shares:** **`284.123M`** (`284.1M`)

### 2.2 Enterprise Value Bridge (`USD Millions`)

| Bridge Component | Amount ($M) | Source / Accounting Treatment |
|---|---:|---|
| **Diluted Market Capitalization (`$180.05 × 284.123M`)** | **$51,156.3** | Yahoo Finance (`2026-11-27`) × TSM Diluted Shares |
| (+) Short-Term Debt (Current Maturities — incl. `$600M` 2027 Notes) | $603.0 | Q4 FY26 Form 8-K Balance Sheet (Oct 31, 2026) |
| (+) Long-Term Debt (2029–2034 Senior Unsecured Notes) | $3,047.0 | Q4 FY26 Form 8-K Balance Sheet (Oct 31, 2026) |
| **Total Gross Debt** | **$3,650.0** | Operating leases excluded (rent expensed in GAAP EBIT/UFCF per ASC 842) |
| (+) Preferred Stock & Non-Controlling Interest | $0.0 | None issued / outstanding |
| (−) Cash and Cash Equivalents | ($1,847.0) | Excludes `$2M` restricted cash in Other Assets |
| (−) Long-Term Equity Investments (Non-Operating) | ($129.0) | Marketable & non-marketable equity securities (FY25 10-K Note 1) |
| **Current Enterprise Value (EV)** | **$52,830.3** | Net Debt = `$1,803.0M` (`0.91x` FY26P GAAP EBITDA) |

---

## 3. WACC Build & Capital Structure (`WACC = 9.69%`)

We compute Agilent's discount rate strictly on **gross-capitalization weights (`E + D + P = 100.0%`)** using live market parameters as of `2026-11-27`:

| WACC Component | Value | Source / Analytical Justification |
|---|---:|---|
| **Risk-Free Rate (`Rf`)** | **4.94%** | US 10-Year Treasury Yield (`^TNX`) close `4.936%` on `2026-11-27` (`4.939%` on `2026-11-30`) |
| **Equity Beta (`β`)** | **1.14** | `[ASSUMPTION]` Blume-adjusted from 5Y monthly OLS vs. S&P 500 (`1.205` raw; Yahoo raw `1.24`; peer median `1.12`) |
| **Equity Risk Premium (`ERP`)** | **4.50%** | `[ASSUMPTION]` Institutional US implied ERP benchmark (Damodaran range `4.3%–4.8%`) |
| **Cost of Equity (`Ke = Rf + β × ERP`)** | **10.07%** | `4.94% + 1.14 × 4.50%` |
| **Pre-Tax Marginal Cost of Debt (`Kd`)** | **5.45%** | `[ASSUMPTION]` US 10Y UST (`4.94%`) + ~51 bps BBB+/Baa1 IG spread (June 2026 2032 Notes priced at `4.90%`) |
| **Marginal Corporate Tax Rate** | **21.00%** | US federal statutory tax rate applied to USD senior notes interest shield |
| **After-Tax Cost of Debt (`Kd × (1 - t)`)** | **4.31%** | `5.45% × (1 − 21.0%)` |
| **Equity Weight (`E / (E + D + P)`)** | **93.34%** | `$51,156.3M / $54,806.3M` |
| **Gross Debt Weight (`D / (E + D + P)`)** | **6.66%** | `$3,650.0M / $54,806.3M` (Preferred Weight = `0.00%`) |
| **Weighted Average Cost of Capital (WACC)** | **9.69%** | `93.34% × 10.07% + 6.66% × 4.31%` |

**Senior Notes Maturity Profile:** Agilent's `$3,650M` carrying debt comprises six fixed-rate senior note tranches (`$600M` 4.20% due Sep 2027 [current], `$500M` 2.75% due Sep 2029, `$500M` 2.10% due Jun 2030, `$850M` 2.30% due Mar 2031, `$600M` 4.90% due Jan 2032 [issued June 25, 2026 for Biocare], and `$600M` 4.75% due Sep 2034) with a low **`3.42%` weighted-average coupon**, plus `$1.5B` undrawn revolver capacity through June 2028.

---

## 4. Discounted Cash Flow (DCF) Valuation

### 4.1 Explicit Unlevered Free Cash Flow (UFCF) Projections (`FY2027E–FY2031E`)

Consistent with strict institutional standards, **Stock-Based Compensation (`$146M–$175M/yr`, ~`1.7%–1.8%` of revenue) is kept fully expensed inside GAAP EBIT and UFCF**, and cash flows are discounted on an **End-of-Year (EOY) convention (`t = 1.0, 2.0, 3.0, 4.0, 5.0`, with Terminal Value discounted at `t = 5.0`)**:

| UFCF Line Item ($M) | FY2026P | FY2027E (Yr 1) | FY2028E (Yr 2) | FY2029E (Yr 3) | FY2030E (Yr 4) | FY2031E (Yr 5) | 5Y CAGR |
|---|---:|---:|---:|---:|---:|---:|---:|
| **Net Revenue** | 7,551.0 | 8,116.3 | 8,677.7 | 9,235.1 | 9,782.5 | 10,314.0 | +6.4% |
| **GAAP Operating Income (EBIT, SBC Expensed)** | 1,705.0 | 1,931.7 | 2,169.4 | 2,401.1 | 2,621.7 | 2,826.0 | +10.6% |
| *GAAP EBIT Margin (%)* | *22.6%* | *23.8%* | *25.0%* | *26.0%* | *26.8%* | *27.4%* | *+480 bps* |
| (−) Cash Taxes on EBIT (at GAAP ETR `16.0%–18.5%`) | (272.4) | (309.1) | (358.0) | (403.4) | (445.7) | (522.8) | — |
| **NOPAT** | **1,432.6** | **1,622.6** | **1,811.5** | **1,997.7** | **2,176.0** | **2,303.2** | **+10.0%** |
| (+) Depreciation & Amortization | 273.0 | 316.5 | 329.8 | 341.7 | 352.2 | 361.0 | — |
| (−) Capital Expenditures (`4.5% → 3.8%` of Rev) | (354.0) | (365.2) | (373.1) | (378.6) | (381.5) | (391.9) | — |
| (−) Change in Operating Net Working Capital (`ΔNWC`) | (150.0) | 51.6 | (48.4) | (47.2) | (47.7) | (45.7) | — |
| **Unlevered Free Cash Flow (UFCF)** | **1,201.6** | **1,625.5** | **1,719.7** | **1,913.6** | **2,099.0** | **2,226.6** | **+8.2%*** |
| *UFCF Margin (% of Revenue)* | *15.9%* | *20.0%* | *19.8%* | *20.7%* | *21.5%* | *21.6%* | — |
| EOY Discount Factor (`@ 9.69% WACC`) | — | 0.9117 | 0.8312 | 0.7578 | 0.6909 | 0.6299 | — |
| **Present Value of Explicit UFCF** | — | **1,482.0** | **1,429.4** | **1,450.1** | **1,450.1** | **1,402.4** | **Sum: $7,214.0M** |
| *Memo: GAAP EBITDA (Exit Multiple Base)* | *1,978.0* | *2,248.2* | *2,499.2* | *2,742.8* | *2,973.9* | *3,187.0* | *+10.0%* |

*\*UFCF CAGR shown over explicit FY2027E–FY2031E window (`+8.2%`). Source: `A_Financial_Model_2026-11-30.xlsx` (`DCF` tab).*

### 4.2 Terminal Value, Equity Bridge & TV% Diagnostic Disclosure

| Valuation Bridge Component ($M, except $/sh) | Perpetuity Growth Method (`g = 3.00%`) | Exit Multiple Method (`21.0x` FY31E EBITDA) |
|---|---:|---:|
| PV of Explicit UFCFs (FY2027E–FY2031E) | $7,214.0 | $7,214.0 |
| Undiscounted Terminal Value (EOY FY31E, `t = 5.0`) | $34,300.5 | $66,927.4 |
| Discount Factor (`1 / (1 + 9.69%)^5.0`) | 0.6299 | 0.6299 |
| **PV of Terminal Value** | **$21,604.4** | **$42,154.7** |
| **Implied Enterprise Value (EV)** | **$28,818.4** | **$49,368.7** |
| *Terminal Value % of EV (Diagnostic)* | *75.0%* | *85.4%* |
| (−) Total Gross Debt | ($3,650.0) | ($3,650.0) |
| (+) Cash & Cash Equivalents | $1,847.0 | $1,847.0 |
| (+) Long-Term Equity Investments | $129.0 | $129.0 |
| **Implied Equity Value** | **$27,144.4** | **$47,694.7** |
| TSM Fully Diluted Shares (M) | 284.12 | 284.12 |
| **Implied Share Price ($/sh)** | **$95.54** | **$167.87** |
| **Implied Return vs. `$180.05`** | **-46.9%** | **-6.8%** |
| Cross-Check Metric | Implied Exit EV/EBITDA: **`10.8x`** | Implied Terminal `g`: **`6.15%`** |

**Diagnostic Disclosure on Terminal Value Concentration & Rate Sensitivity:**
In our Perpetuity Growth DCF, Terminal Value represents **75.0% of Implied Enterprise Value** (above the `50%–70%` mature-company diagnostic band), and `85.4%` in our Exit Multiple DCF. We explicitly **retain our fundamental WACC (`9.69%`) and terminal growth (`3.00%`) assumptions rather than artificially tuning parameters**. The stark gap between Perpetuity Growth (`$95.54`, implying just `10.8x` terminal FY31E EV/EBITDA) and Exit Multiple (`$167.87` at `21.0x` FY31E GAAP EBITDA — a `2.4x` discount to today's `23.4x` peer median) illustrates a critical market reality: with the US 10-Year Treasury at **`4.94%`**, a 5-year Gordon Growth model severely penalizes durable compounders by collapsing growth immediately to `3.0%` in Year 6 at a `15.0x` terminal FCF multiple. Accordingly, we anchor intrinsic valuation primarily on the **Exit Multiple DCF (`45%` weight)** while retaining **Perpetuity Growth (`10%` weight)** as a disciplined rate-sensitivity floor.

### 4.3 Live 5×5 DCF Sensitivity Tables (`DCF` Tab Rows 58–71)

#### Table A: Perpetuity Growth Implied Share Price (`WACC × Terminal Growth g`)

| WACC \ Terminal `g` | `2.50%` | `2.75%` | **`3.00%`** | `3.25%` | `3.50%` |
|---|---:|---:|---:|---:|---:|
| **`8.69%` (-100 bps)** | $105.82 | $109.65 | $113.81 | $118.35 | $123.33 |
| **`9.19%` (-50 bps)** | $97.27 | $100.47 | $103.93 | $107.69 | $111.77 |
| **`9.69%` (Base WACC)** | $89.90 | $92.62 | **$95.54** | $98.68 | $102.08 |
| **`10.19%` (+50 bps)** | $83.50 | $85.83 | $88.31 | $90.98 | $93.85 |
| **`10.69%` (+100 bps)** | $77.89 | $79.89 | $82.03 | $84.32 | $86.76 |

#### Table B: Exit Multiple Implied Share Price (`WACC × FY31E Exit EV/EBITDA`)

| WACC \ Exit EV/EBITDA | `17.0x` | `19.0x` | **`21.0x`** | `23.0x` | `25.0x` |
|---|---:|---:|---:|---:|---:|
| **`8.69%` (-100 bps)** | $145.94 | $160.73 | $175.52 | $190.32 | $205.11 |
| **`9.19%` (-50 bps)** | $142.73 | $157.19 | $171.64 | $186.10 | $200.56 |
| **`9.69%` (Base WACC)** | $139.61 | $153.74 | **$167.87** | $182.00 | $196.13 |
| **`10.19%` (+50 bps)** | $136.56 | $150.38 | $164.19 | $178.00 | $191.81 |
| **`10.69%` (+100 bps)** | $133.60 | $147.11 | $160.61 | $174.11 | $187.62 |

---

## 5. Comparable Company Valuation

We benchmark Agilent against eight direct Life Sciences Tools & Analytical Instruments peers as of `2026-11-27` (excluding Agilent from peer statistics; `Comparable Companies` tab):

| Company (Ticker) | Share Price | Market Cap ($M) | Enterprise Value ($M) | LTM Rev ($M) | Gross Margin | LTM EBITDA Margin | EV / LTM Rev | EV / LTM EBITDA | NTM P/E |
|---|---:|---:|---:|---:|---:|---:|---:|---:|---:|
| Thermo Fisher (`TMO`) | $683.04 | 253,080 | 288,390 | 47,351 | 41.3% | 25.6% | 6.1x | 23.8x | 24.6x |
| Danaher (`DHR`) | $228.89 | 161,031 | 183,131 | 25,608 | 59.4% | 32.2% | 7.2x | 22.2x | 24.6x |
| Waters (`WAT`)* | $460.88 | 45,300 | 50,220 | 5,610 | 55.4% | 31.3% | 9.0x | 28.6x | 27.9x |
| Mettler-Toledo (`MTD`) | $1,680.49 | 33,425 | 35,395 | 4,198 | 59.2% | 29.8% | 8.4x | 28.3x | 31.6x |
| Revvity (`RVTY`) | $151.27 | 16,888 | 19,068 | 2,942 | 55.9% | 30.7% | 6.5x | 21.1x | 25.4x |
| Bruker (`BRKR`) | $57.28 | 8,748 | 10,368 | 3,513 | 49.1% | 15.7% | 3.0x | 18.8x | 23.6x |
| Bio-Rad (`BIO`)* | $362.17 | 9,739 | 9,439 | 2,593 | 52.2% | 15.8% | 3.6x | 23.0x | 36.6x |
| Illumina (`ILMN`) | $205.74 | 31,108 | 32,078 | 4,539 | 67.7% | 25.2% | 7.1x | 28.1x | 33.3x |
| **Peer 75th Percentile** | — | — | — | — | **59.3%** | **30.9%** | **7.5x** | **28.2x** | **32.0x** |
| **Peer Median** | — | — | — | — | **55.7%** | **27.7%** | **6.8x** | **23.4x** | **26.6x** |
| **Peer 25th Percentile** | — | — | — | — | **51.4%** | **22.8%** | **5.5x** | **21.9x** | **24.6x** |
| **Agilent (`A`, FY26P / FY27E)** | **$180.05** | **51,156** | **52,830** | **7,551** | **54.6%** | **26.2%** | **7.0x** | **26.7x** | **26.6x** |

*\*Data hygiene notes: `WAT` Market Cap calculated from verified `98.29M` shares × `$460.88` = `$45,300M` + `$4,920M` net debt = `$50,220M` EV (correcting Yahoo Finance's post-merger double-counted shares glitch); `BIO` reflects `26.89M` total Class A+B diluted shares.*

**Implied Forward Peer Valuation for Agilent:**
1. **EV / FY2027E GAAP EBITDA (`$2,248.2M`):** Applying **`22.5x`** (range `20.0x–25.5x`, modestly below the `23.4x` LTM peer median for forward 1Y roll) implies **`$172.15`** (`$152.36 – $195.89`).
2. **FY2027E Non-GAAP P/E (`$6.77`):** Applying the exact peer median **`26.65x`** (25th–75th range `24.6x–32.0x`) implies **`$180.31`** (`$166.44 – $216.68`).

---

## 6. Blended Price Target, Football Field & Scenario Analysis

### 6.1 Methodology Weighting & Target Price Synthesis (`Valuation Summary` Tab)

| Valuation Methodology | Parameters | Implied Low | Implied Mid | Implied High | Weight | Weighted Value |
|---|---|---:|---:|---:|---:|---:|
| **DCF — Exit Multiple Method** | WACC `9.69%`, `21.0x` FY31E GAAP EBITDA (`17x–25x`) | $139.61 | **$167.87** | $196.13 | **45%** | $75.54 |
| **DCF — Perpetuity Growth Method** | WACC `9.69%`, `g = 3.00%` (`2.50%–3.50%`) | $89.90 | **$95.54** | $102.08 | **10%** | $9.55 |
| **Trading Comps — EV / FY27E EBITDA** | `22.5x` Applied (`20.0x–25.5x` range) | $152.36 | **$172.15** | $195.89 | **25%** | $43.04 |
| **Trading Comps — FY27E Non-GAAP P/E** | `26.6x` Peer Median (`24.6x–32.0x` IQR) | $166.44 | **$180.31** | $216.68 | **20%** | $36.06 |
| **Blended 12-Month Target Price** | **55% Intrinsic DCF / 45% Relative Comps** | **$143.18** | **$164.19** | **$190.76** | **100%** | **$164.19 → $164.00** |

### 6.2 Bear / Base / Bull Scenario Valuation (`Scenarios!C4` Verified Across Cases 1, 2 & 3)

| Scenario (Probability) | Key Operating & Multiple Drivers | FY27E Rev | FY31E Rev | FY31E GAAP EBIT % | Exit Mult / `g` | Target Price | Implied Return |
|---|---|---:|---:|---:|---:|---:|---:|
| **Bear Case (25%)** | China tariff/localization drag, NIH cuts, Biocare lag; GAAP EBIT stalls at `21.5%` | $7,891M | $8,835M | 21.5% | `17.5x` / `2.50%` | **$122.00** | **-32.2%** |
| **Base Case (50%)** | FY27 guidance met (`$8.12B` / `$6.77` NG EPS), Infinity III + Ignite lift EBIT to `27.4%` | $8,116M | $10,314M | 27.4% | `21.0x` / `3.00%` | **$164.00** | **-8.9%** |
| **Bull Case (25%)** | Biopharma super-cycle, China stimulus rebound, Ignite upside lifts EBIT to `30.5%` | $8,290M | $11,323M | 30.5% | `24.0x` / `3.25%` | **$199.00** | **+10.5%** |
| **Prob.-Weighted Expected Value** | `25% Bear / 50% Base / 25% Bull` | **$8,103M** | **$10,196M** | **26.7%** | — | **$162.25** | **-9.9%** |

**Risk/Reward Asymmetry:** From `$180.05`, downside to our Bear Case (`-$58/sh`, `-32.2%`) exceeds upside to our Bull Case (`+$19/sh`, `+10.5%`) by roughly **3.1-to-1**. Even in our Bull Case (requiring `8.4%` 5-year revenue CAGR, `+790 bps` GAAP EBIT margin expansion to `30.5%`, and a `24.0x` exit multiple), implied upside is just `+10.5%` — below our `+15%` Buy threshold. We therefore maintain a **HOLD** rating and would look to become constructive on pullbacks toward **`$140–$150`**, where the implied return exceeds `+15%` and forward P/E resets to `~21x–22x`.

---

*DISCLAIMER: DRAFT — FOR INTERNAL ANALYST REVIEW ONLY (NOT INVESTMENT ADVICE). Analyst review required: `[ANALYST NAME — REVIEW REQUIRED]`.*

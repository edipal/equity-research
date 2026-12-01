# DRAFT — FOR INTERNAL ANALYST REVIEW ONLY (NOT INVESTMENT ADVICE)

**VALUATION ANALYSIS: NOVARTIS AG (NYSE: NVS / SIX: NOVN.SW)**  
**Report Date:** `2026-11-30` | **Market Close As-Of:** `2026-11-27`  
**Prepared for Review By:** `[ANALYST NAME — REVIEW REQUIRED]`  
**Primary Model:** `research/companies/NVS/models/NVS_Financial_Model_2026-11-30.xlsx` (`1,443` live formulas; `0` errors; `0` uncached; `validate_dcf.py`: `PASS`)

---

## 1. Executive Valuation Summary & Rating

We initiate coverage on **Novartis AG (`NYSE: NVS` 1:1 USD ADR / `SIX: NOVN.SW`)** with a **`HOLD`** rating and a **12-Month Price Target of `$164.00`** per NYSE ADR (raw blended target `$164.38`; SIX Swiss Exchange equivalent **`CHF 136.86`** at spot `0.8345` CHF/USD), implying **`+6.4%` capital upside** vs. the `2026-11-27` closing price of **`$154.08`** (`NOVN.SW: CHF 128.50`). Inclusive of Novartis's progressive annual cash dividend (`CHF 3.70` paid in March 2026; modeled `CHF 3.85` / `$4.61` in FY2026E, `~3.0%–3.1%` yield), total 12-month expected return is `~9.5%` — solidly within our standardized **`HOLD` (`-10.0%` to `+15.0%`)** band.

| Valuation Metric | Value | Notes / Source |
|---|---|---|
| **Rating (Standardized Scale)** | **HOLD** | Buy `>= +15.0%` \| Hold `-10.0%` to `+15.0%` \| Sell `<= -10.0%` |
| **Current Price (`2026-11-27` Close)** | **`$154.08`** | NYSE: `NVS` 1:1 USD ADR (`SIX: NOVN.SW CHF 128.50`) |
| **12-Month Price Target (Rounded)** | **`$164.00`** | Raw blended `$164.38` \| SIX Equivalent: `CHF 136.86` |
| **Implied 12-Month Price Return** | **`+6.4%`** | Plus `~3.0%–3.1%` dividend yield (`~9.5%` total return) |
| **52-Week Trading Range (`NVS`)** | `$128.91 – $170.46` | Yahoo Finance (`2025-11-28` to `2026-11-27`) |
| **Fully Diluted Shares (`TSM`)** | `1,897.6M` | `1,888.62M` basic (Sep 30, 2026) + `9.0M` RSUs/PSUs (`0` options) |
| **Market Capitalization** | `$292,385M` (`$292.4B`) | `$154.08 × 1,897.62M` diluted shares |
| **Total Gross Financial Debt (`Q3 2026A`)** | `$46,349M` (`$46.3B`) | `$36,699M` NC + `$9,650M` C (excl. `$1,961M` IFRS 16 leases) |
| **Less: Cash & Marketable Securities** | `($8,975M)` (`$9.0B`) | `$8,870M` Cash + `$105M` Marketable Securities (Sep 30, 2026) |
| **Net Debt (`Q3 2026A` Reported)** | **`$37,374M` (`$37.4B`)** | Exact match to Q3 2026 Form 6-K (p. 51); up `+$15.4B` YTD post-Avidity |
| **Plus: Non-Controlling Interests / Less: Associates** | `+$336M / -$63M` | Q3 2026 Form 6-K Consolidated Balance Sheet (p. 20) |
| **Current Enterprise Value (`EV`)** | **`$330,032M` (`$330.0B`)** | `14.3x` LTM Core EBITDA (`$23.1B`) \| `13.9x` FY27E Core EBITDA (`$23.8B`) |
| **Scenario Range (Bear / Base / Bull)** | **`$121.44` / `$164.38` / `$221.93`** | Probability-Weighted EV (`25% / 50% / 25%`): **`$168.03`** (`+9.1%`) |

---

## 2. Multi-Methodology Valuation Reconciliation

Our `$164.00` 12-month Price Target blends three institutional methodologies (`75%` intrinsic DCF / `25%` relative trading comps) to capture both Novartis's long-duration patent-protected cash flows and its current large-cap biopharma peer valuation context. Precedent M&A transactions are assigned `0%` weight because Novartis (`$292B` Market Cap) is an acquirer rather than a realistic takeover target.

| Valuation Methodology | Low (`$/sh`) | Base (`$/sh`) | High (`$/sh`) | Weight | Weighted Base | Basis / Range Definition |
|---|---:|---:|---:|---:|---:|---|
| **DCF — Perpetuity Growth (`EOY`, `g = 2.50%`, `WACC = 7.61%`)** | `$143.79` | **`$173.23`** | `$216.94` | `50.0%` | `$86.62` | Low: `WACC +50bps, g -50bps`; High: `WACC -50bps, g +50bps` |
| **DCF — Exit Multiple (`EOY`, `13.5x` FY30E IFRS EBITDA)** | `$146.56` | **`$160.63`** | `$175.30` | `25.0%` | `$40.16` | Low: `WACC +50bps, 12.5x`; High: `WACC -50bps, 14.5x` |
| **Trading Comps — Blended NTM EV/EBITDA & NTM P/E** | `$97.19` | **`$150.41`** | `$184.22` | `25.0%` | `$37.60` | 10 Global Biopharma peers: 25th / Median / 75th quartiles |
| *52-Week Trading Range (Reference Cross-Check Only)* | *$128.91* | *$154.08* | *$170.46* | *0.0%* | *$0.00* | *NYSE: NVS intraday low/high (2025-11-28 to 2026-11-27)* |
| **Weighted Blended 12-Month Valuation** | **`$132.83`** | **`$164.38`** | **`$198.35`** | **`100.0%`** | **`$164.38`** | **Rounded 12M Price Target: `$164.00` (`+6.4%`, `HOLD`)** |

*Source: Internal draft model (`NVS_Financial_Model_2026-11-30.xlsx`, `Valuation Summary` tab) [ASSUMPTION].*

---

## 3. Weighted Average Cost of Capital (WACC) Build — USD Gross-Cap Basis

Because Novartis reports statutory IFRS financial statements directly in **USD** and trades via a 1:1 USD ADR on the NYSE, we construct a clean USD **gross-capitalization WACC** (`E + D + P = 100.00%`; excluding `$336M` NCI, which is deducted in the enterprise-to-equity bridge).

| WACC Component | Value | Source / Institutional Methodology |
|---|---:|---|
| **Risk-Free Rate (`Rf`)** | **`4.94%`** | US 10-Year Treasury Yield (`^TNX`: `4.936%` close on `2026-11-27`) |
| **Raw 5-Year Monthly Beta (`NVS`)** | `0.453` | Yahoo Finance (`2026-11-27`) — defensive large-cap pharma beta |
| **Blume-Adjusted Beta (`2/3 Raw + 1/3 × 1.0`)** | **`0.635`** | Institutional mean-reversion adjustment preventing artificially low `Ke` `[ASSUMPTION]` |
| **US Equity Risk Premium (`ERP`)** | `5.00%` | Damodaran / Kroll mature USD market benchmark `[ASSUMPTION]` |
| **Cost of Equity (`Ke = Rf + Beta × ERP`)** | **`8.11%`** | `4.936% + (0.6353 × 5.00%) = 8.113%` |
| **Pre-Tax Marginal Cost of Debt (`Kd`)** | **`5.30%`** | Anchored in Novartis Nov 12, 2026 `$5.5B` USD notes (`5.20%` 2032, `5.30%` 2034, `5.50%` 2037; AA-/Aa3) |
| **Marginal Effective Tax Rate** | `16.50%` | Swiss OECD Pillar Two `15%` floor + global jurisdictional mix `[ASSUMPTION]` |
| **After-Tax Cost of Debt (`Kd × (1 - t)`)** | **`4.43%`** | `5.30% × (1 - 16.50%) = 4.426%` |
| **Equity Weight (`E / (E + D + P)`)** | **`86.32%`** | `$292,385M / ($292,385M + $46,349M + $0M)` |
| **Gross Debt Weight (`D / (E + D + P)`)** | **`13.68%`** | `$46,349M / $338,734M` (Preferred Stock = `$0M`, `0.00%` weight) |
| **Base Case WACC** | **`7.61%`** | `(86.32% × 8.113%) + (13.68% × 4.426%) = 7.608%` (`Bear: 8.11%`, `Bull: 7.11%`) |

---

## 4. Discounted Cash Flow (DCF) Analysis (`FY2026E–FY2030E`, EOY Discounting)

### 4.1 Explicit 5-Year Unlevered Free Cash Flow (UFCF) Projections

Our DCF links live to the integrated 3-statement model (`Income Statement`, `Cash Flow Statement`, `Balance Sheet`) and enforces three strict institutional accounting guardrails:
1. **Share-Based Compensation Strictly Expensed:** SBC (`$1,330M` in FY2025A; `~2.2%–2.4%` of net sales in FY26E–FY30E) remains fully expensed inside statutory IFRS EBIT and is **never** added back to UFCF.
2. **Recurring Pipeline Replenishment Deducted:** Alongside PP&E CapEx (`2.8%` of net sales, `$1.56B–$1.90B/yr`), we explicitly deduct **recurring in-licensing & intangible asset replenishment (`2.8%–3.0%` of net sales, `$1.67B–$1.90B/yr`)** — avoiding the common biopharma DCF pitfall of adding back `$3.6B–$3.8B/yr` of acquired intangible amortization while treating pipeline replenishment as free.
3. **End-of-Year (`EOY`) Discounting (`t = 1.0..5.0` and `t = 5.0` for Terminal Value):** Both explicit annual UFCFs and both Terminal Value methods (Perpetuity Growth and Exit Multiple) are discounted on a consistent end-of-year convention.

| DCF UFCF Build (`USD Millions`) | FY2025A | FY2026E | FY2027E | FY2028E | FY2029E | FY2030E | 5Y Sum |
|---|---:|---:|---:|---:|---:|---:|---:|
| **Net Sales** | `$54,532` | `$55,687` | `$58,238` | `$61,821` | `$65,119` | `$67,693` | `$308,558` |
| **Statutory IFRS Operating Income (EBIT, SBC Expensed)** | `$17,644` | `$14,406` | `$17,676` | `$19,720` | `$21,648` | `$23,415` | `$96,865` |
| Less: Unlevered Cash Taxes (`18.5%` FY26E; `16.5%` FY27–30E) | `($2,573)` | `($2,665)` | `($2,917)` | `($3,254)` | `($3,572)` | `($3,864)` | `($16,271)` |
| **Net Operating Profit After Tax (NOPAT)** | **`$15,071`** | **`$11,741`** | **`$14,760`** | **`$16,466`** | **`$18,076`** | **`$19,552`** | **`$80,594`** |
| Plus: Pure Depreciation & Amortization (PP&E, ROU, Intang.) | `$4,744` | `$5,012` | `$5,183` | `$5,317` | `$5,405` | `$5,415` | `$26,332` |
| Plus: Non-Cash Impairments (`$1.94B` del-desiran in FY26E) | `$581` | `$2,550` | `$400` | `$400` | `$400` | `$400` | `$4,150` |
| Less: Capital Expenditures (PP&E, `2.8%` of sales) | `($1,548)` | `($1,559)` | `($1,631)` | `($1,731)` | `($1,823)` | `($1,895)` | `($8,640)` |
| Less: Recurring In-Licensing / Intangible Replenishment (`2.8%–3.0%`) | `($2,352)` | `($1,671)` | `($1,631)` | `($1,731)` | `($1,823)` | `($1,895)` | `($8,751)` |
| Plus / (Less): Working Capital Cash Flow (`ΔNWC`) | `($2,176)` | `($292)` | `($529)` | `($677)` | `($600)` | `($461)` | `($2,558)` |
| **Unlevered Free Cash Flow (UFCF)** | **`$14,320`** | **`$15,781`** | **`$16,552`** | **`$18,044`** | **`$19,635`** | **`$21,116`** | **`$91,128`** |
| *UFCF Margin (% of Net Sales)* | *26.3%* | *28.3%* | *28.4%* | *29.2%* | *30.2%* | *31.2%* | *29.5%* |
| *Memo: Statutory IFRS EBITDA (IFRS EBIT + Pure D&A)* | *$22,388* | *$19,418* | *$22,859* | *$25,036* | *$27,053* | *$28,831* | *$123,197* |
| EOY Discount Factor (`WACC = 7.61%`, `t = 1.0..5.0`) | — | `0.9293` | `0.8636` | `0.8025` | `0.7458` | `0.6931` | — |
| **Present Value of Explicit UFCF** | — | **`$14,665`** | **`$14,294`** | **`$14,481`** | **`$14,644`** | **`$14,635`** | **`$72,719`** |

*Source: FY2025 Form 20-F & internal draft model (`NVS_Financial_Model_2026-11-30.xlsx`, `DCF` tab) [ASSUMPTION].*

### 4.2 Terminal Value, Enterprise-to-Equity Bridge & TV Concentration Disclosure

| Valuation Bridge Component (`USD Millions`, except per share) | Perpetuity Growth (`g = 2.50%`) | Exit Multiple (`13.5x` FY30E IFRS EBITDA) |
|---|---:|---:|
| PV of Explicit 5-Year UFCF (`FY2026E–FY2030E`) | `$72,719` | `$72,719` |
| Undiscounted Terminal Value (at EOY `t = 5.0`) | `$423,713` | `$389,215` |
| **PV of Terminal Value (EOY Discounting `(1 + 7.61%)^5.0`)** | **`$293,661`** | **`$269,749`** |
| **Implied Enterprise Value (EV)** | **`$366,380`** | **`$342,468`** |
| *Terminal Value % of EV (Diagnostic)* | *80.2%* | *78.8%* |
| *Implied Exit EV / FY30E IFRS EBITDA* | *14.7x* | *13.5x* |
| Less: Total Gross Financial Debt (Sep 30, 2026, excl. leases) | `($46,349)` | `($46,349)` |
| Less: Preferred Stock | `$0` | `$0` |
| Less: Non-Controlling Interests (Sep 30, 2026) | `($336)` | `($336)` |
| Plus: Cash & Marketable Securities (Sep 30, 2026) | `$8,975` | `$8,975` |
| Plus: Equity Investments in Associates (Sep 30, 2026) | `$63` | `$63` |
| **Implied Equity Value** | **`$328,733`** | **`$304,821`** |
| Fully Diluted Shares Outstanding (`M`) | `1,897.6` | `1,897.6` |
| **Implied Intrinsic Value per Share (`USD / 1:1 ADR`)** | **`$173.23`** (`+12.4%`) | **`$160.63`** (`+4.3%`) |

> **Terminal Value Concentration Diagnostic Disclosure:** Under our 5-year explicit forecast horizon (`FY2026E–FY2030E`), Present Value of Terminal Value accounts for **`80.2%` of EV** (`78.8%` under Exit Multiple), above the `50%–70%` generic mature-company diagnostic band. In accordance with institutional valuation discipline, we **do NOT artificially inflate WACC or depress `g`** to force TV/EV below `70%`. Instead, we disclose that an `~80%` TV share is economically structural for a large-cap innovative biopharma company compounding at `~5%` with a `7.61%` USD WACC over a 5-year explicit window (where multi-billion-dollar launches such as `Rhapsido`, `ianalumab`, `abelacimab`, `farabursen`, and `del-brax` reach peak cash generation post-2030). Cross-checking Perpetuity Growth (`14.7x` implied FY30E exit IFRS EBITDA) against our Exit Multiple DCF (`13.5x` → `$160.63`) and 10-peer trading comps (`14.0x` median → `$150.41`) confirms valuation consistency within a tight `$150–$173` corridor.

### 4.3 Live-Formula 5×5 DCF Sensitivity Matrices (Per Share, USD)

**Table A: WACC vs. Terminal Growth Rate (`g`) — Base Center Cell = `$173.23` (`DCF!C50:G54`, Check = `$0.00`)**

| WACC \ Terminal `g` | `1.50%` | `2.00%` | **`2.50%` (Base)** | `3.00%` | `3.50%` |
|---|---:|---:|---:|---:|---:|
| **`6.61%` (`-100 bps`)** | `$180.14` | `$198.44` | `$221.19` | `$250.25` | `$288.66` |
| **`7.11%` (`-50 bps`)** | `$161.89` | `$176.65` | `$194.61` | **`$216.94`** *(High)* | `$245.46` |
| **`7.61%` (Base WACC)** | `$146.64` | `$158.75` | **`[$173.23]`** | `$190.86` | `$212.78` |
| **`8.11%` (`+50 bps`)** | `$133.70` | **`$143.79`** *(Low)* | `$155.68` | `$169.90` | `$187.20` |
| **`8.61%` (`+100 bps`)** | `$122.58` | `$131.10` | `$141.00` | `$152.68` | `$166.63` |

**Table B: WACC vs. Exit EV / FY30E IFRS EBITDA Multiple — Base Center Cell = `$160.63` (`DCF!C59:G63`, Check = `$0.00`)**

| WACC \ Exit EV/EBITDA | `11.5x` | `12.5x` | **`13.5x` (Base)** | `14.5x` | `15.5x` |
|---|---:|---:|---:|---:|---:|
| **`6.61%` (`-100 bps`)** | `$146.45` | `$157.49` | `$168.52` | `$179.55` | `$190.59` |
| **`7.11%` (`-50 bps`)** | `$142.97` | `$153.75` | `$164.52` | **`$175.30`** *(High)* | `$186.08` |
| **`7.61%` (Base WACC)** | `$139.57` | `$150.10` | **`[$160.63]`** | `$171.16` | `$181.69` |
| **`8.11%` (`+50 bps`)** | `$136.27` | **`$146.56`** *(Low)* | `$156.85` | `$167.14` | `$177.42` |
| **`8.61%` (`+100 bps`)** | `$133.05` | `$143.11` | `$153.16` | `$163.22` | `$173.27` |

*Source: Live-formula `SUMPRODUCT` grids on `NVS_Financial_Model_2026-11-30.xlsx` (`DCF` tab; zero Excel What-If Data Tables) [ASSUMPTION].*

---

## 5. Comparable Company Analysis (10 Large-Cap Global Biopharma Peers)

We benchmark Novartis against **10 global large-cap innovative biopharma peers** (`LLY`, `ABBV`, `JNJ`, `MRK`, `AZN`, `RO.SW` [converted to USD at `0.8345` CHF/USD], `SNY`, `GSK`, `BMY`, `PFE`) as of `2026-11-27` market close.

| Company (Ticker) | Price (USD) | Mkt Cap ($B) | EV ($B) | LTM Rev ($B) | Rev Growth | Gross Margin | EBITDA Margin | EV / Rev (LTM) | EV / EBITDA (LTM) | Forward P/E (NTM) | Div Yield |
|---|---:|---:|---:|---:|---:|---:|---:|---:|---:|---:|---:|
| Eli Lilly (`LLY`) | `$1,392.38` | `$1,243.7` | `$1,284.9` | `$86.5` | `+38.6%` | `83.6%` | `53.8%` | `14.9x` | `27.6x` | `27.3x` | `0.5%` |
| AbbVie (`ABBV`) | `$291.88` | `$513.1` | `$586.5` | `$66.0` | `+10.3%` | `73.7%` | `48.3%` | `8.9x` | `18.4x` | `17.9x` | `2.4%` |
| Johnson & Johnson (`JNJ`) | `$275.51` | `$661.6` | `$690.7` | `$99.3` | `+5.9%` | `67.8%` | `34.7%` | `7.0x` | `20.0x` | `23.7x` | `2.0%` |
| Merck & Co. (`MRK`) | `$141.32` | `$350.2` | `$392.7` | `$67.4` | `+4.7%` | `75.2%` | `43.8%` | `5.8x` | `13.3x` | `15.8x` | `2.5%` |
| AstraZeneca (`AZN`) | `$183.69` | `$283.8` | `$311.1` | `$62.4` | `+6.7%` | `81.8%` | `34.1%` | `5.0x` | `14.6x` | `16.2x` | `1.7%` |
| Roche Holding (`RO.SW`, USD eq.) | `$494.67` | `$395.1` | `$427.2` | `$75.4` | `-1.2%` | `74.2%` | `38.1%` | `5.7x` | `14.9x` | `18.7x` | `2.4%` |
| Sanofi (`SNY`) | `$53.34` | `$128.6` | `$142.3` | `$51.0` | `+15.7%` | `74.3%` | `29.0%` | `2.8x` | `9.6x` | `9.8x` | `4.5%` |
| GSK plc (`GSK`) | `$50.95` | `$102.3` | `$122.6` | `$33.5` | `+4.0%` | `73.8%` | `34.3%` | `3.7x` | `10.7x` | `10.2x` | `3.6%` |
| Bristol-Myers Squibb (`BMY`) | `$61.12` | `$125.5` | `$157.2` | `$50.0` | `+6.9%` | `70.5%` | `36.5%` | `3.1x` | `8.6x` | `9.2x` | `4.1%` |
| Pfizer (`PFE`) | `$28.52` | `$162.2` | `$212.0` | `$63.6` | `-0.4%` | `74.9%` | `39.2%` | `3.3x` | `8.5x` | `9.6x` | `6.0%` |
| **Maximum** | — | — | — | — | **`+38.6%`** | **`83.6%`** | **`53.8%`** | **`14.9x`** | **`27.6x`** | **`27.3x`** | **`6.0%`** |
| **75th Percentile** | — | — | — | — | **`+9.5%`** | **`75.1%`** | **`42.6%`** | **`6.7x`** | **`17.5x`** | **`18.5x`** | **`4.0%`** |
| **Peer Median** | — | — | — | — | **`+6.3%`** | **`74.2%`** | **`37.3%`** | **`5.3x`** | **`14.0x`** | **`16.0x`** | **`2.4%`** |
| **25th Percentile** | — | — | — | — | **`+4.2%`** | **`73.7%`** | **`34.4%`** | **`3.4x`** | **`9.9x`** | **`9.9x`** | **`2.1%`** |
| **Minimum** | — | — | — | — | **`-1.2%`** | **`67.8%`** | **`29.0%`** | **`2.8x`** | **`8.5x`** | **`9.2x`** | **`0.5%`** |
| **Novartis AG (`NVS`, Core Basis)** | **`$154.08`** | **`$292.4`** | **`$330.0`** | **`$55.4`** | **`+2.1%` (FY26E)** | **`77.6%`** | **`41.8%`** | **`6.0x`** | **`14.3x`** | **`17.0x` (Model) / `15.0x` (Cons.)** | **`3.0%`** |

*Source: Yahoo Finance (`2026-11-27` close), Novartis Q3 2026 Form 6-K, and `NVS_Financial_Model_2026-11-30.xlsx` (`Comparable Companies` tab).*

**Relative Valuation Takeaway:** Novartis's superior `77.6%` gross margin and `41.8%` LTM Core EBITDA margin (`+450 bps` above peer median `37.3%`) justify its premium over LOE-pressured European/US value pharma peers (`SNY`, `GSK`, `BMY`, `PFE` at `8.5x–10.7x` EV/EBITDA and `9.2x–10.2x` P/E). At `14.3x` LTM Core EV/EBITDA (`13.9x` FY27E) vs. the `14.0x` peer median, Novartis trades squarely in line with quality peers (`MRK` `13.3x`, `AZN` `14.6x`, `RO.SW` `14.9x`), supporting our blended comps-implied median value of **`$150.41`** (`EV/EBITDA $155.42` + `Forward P/E $145.40`, 25th–75th range `$97.19–$184.22`).

---

## 6. Bear / Base / Bull Scenario Analysis

| Scenario (`Scenarios!Case`) | Prob. | FY26–30E Sales CAGR | FY30E Net Sales | FY30E Core Margin | WACC / `g` / Exit Mult. | DCF Perp. | DCF Exit | Blended Value | vs. `$154.08` |
|---|---:|---:|---:|---:|---|---:|---:|---:|---:|
| **Bear Case (`Case = 1`)** | `25%` | `+2.5%` | `$61.0B` | `38.7%` | `8.11%` / `2.00%` / `12.0x` | `$116.98` | `$117.76` | **`$121.44`** | **`-21.2%`** (`SELL`) |
| **Base Case (`Case = 2`)** | `50%` | **`+5.0%`** | **`$67.7B`** | **`41.2%`** | **`7.61%` / `2.50%` / `13.5x`** | **`$173.23`** | **`$160.63`** | **`$164.38`** | **`+6.7%`** (`HOLD`) |
| **Bull Case (`Case = 3`)** | `25%` | `+7.4%` | `$74.4B` | `43.2%` | `7.11%` / `3.00%` / `15.0x` | `$256.28` | `$210.10` | **`$221.93`** | **`+44.0%`** (`BUY`) |
| **Probability-Weighted Expected Value** | **`100%`** | **`+5.0%`** | — | **`41.1%`** | — | — | — | **`$168.03`** | **`+9.1%`** (`HOLD`) |

*Source: Audited 3-case live recalculation of `NVS_Financial_Model_2026-11-30.xlsx` (`BS Check = $0.00` in every period across all 3 cases) [ASSUMPTION].*

---

## 7. Key Catalysts & Risks to 12-Month Price Target

**Upside Catalysts (Path to Bull Case `$222/sh`):**
1. **FDA Accelerated Approval of `del-zota` (DMD44, H1 2027):** Validates the `$12.0B` Avidity AOC platform and mitigates investor skepticism following the Q3 2026 `del-desiran` HARBOR setback.
2. **Global Approvals & Commercial Breakout of `Rhapsido` (RMS) and `ianalumab` (Sjögren's):** Confirms multi-blockbuster immunology/neuroscience franchise expansion beyond `$4B` by FY30E.
3. **`Pluvicto` mHSPC & `Kisqali` eBC Outperformance:** Faster referral penetration in mHSPC and sustained NATALEE OS share gains driving `+6%–7%` net sales growth and `42%+` Core Operating Margin.
4. **Faster Post-Avidity Deleveraging:** Accelerated free cash flow conversion (`>$20B/yr`) reducing Net Debt below `$20B` by FY28E and enabling larger share buybacks.

**Downside Risks (Path to Bear Case `$121/sh`):**
1. **Steeper-than-Modeled LOE & US IRA Pricing Pressure:** Faster international Entresto erosion, earlier Jakavi generic entry, or aggressive Medicare MFP discounts on Cosentyx/Kisqali/Kesimpta.
2. **Additional Avidity IPR&D Write-Downs (`$5.5B` residual del-desiran + `$3.8B` del-zota/del-brax):** Any FDA Complete Response Letter on `del-zota` or regulatory pushback on `del-brax` biomarker approval.
3. **Clinical Setbacks in `abelacimab` (FXI/XIa), `Rhapsido` HS/Food Allergy, or `AAA817`:** Further late-stage failures following 2026's pelacarsen HORIZON and del-desiran HARBOR misses.
4. **US Pharmaceutical Tariffs & FX Volatility:** `43%` of Novartis net sales occur in the US while `17%` of operating costs are CHF-denominated (`CHF` appreciation compresses USD operating margins).

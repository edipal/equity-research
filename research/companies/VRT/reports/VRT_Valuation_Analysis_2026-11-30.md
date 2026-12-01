# Valuation Analysis: Vertiv Holdings Co (`NYSE: VRT`)

**DRAFT — FOR INTERNAL ANALYST REVIEW ONLY (NOT INVESTMENT ADVICE)**
- **Report Date:** `2026-11-30` | **Market Close:** `2026-11-27` (`$178.71`)
- **Prepared for Review By:** `[ANALYST NAME — REVIEW REQUIRED]`
- **Model Reference:** [VRT_Financial_Model_2026-11-30.xlsx](../models/VRT_Financial_Model_2026-11-30.xlsx) (`1,365` live formulas; `0` errors; `0` uncached; `validate_dcf.py` PASS)
- **Primary Filings:** FY2025 Form 10-K (filed `2026-02-13`), Q3 2026 Form 10-Q & Earnings Release 8-K (filed `2026-10-28`), UIG Closing Form 8-K (filed `2026-10-27`), Dividend Form 8-K (filed `2026-11-13`), Yahoo Finance market & peer feeds (`2026-11-27` close).

---

## 1. Executive Valuation Summary & Rating Determination

We initiate coverage of **Vertiv Holdings Co (`NYSE: VRT`)** with a **HOLD** rating and a **12-month Price Target of `$169.00`** (`$169.21` unrounded), representing **`-5.4%`** implied price return (`-5.2%` total return including the `0.22%` dividend yield following the November 13, 2026 60% dividend hike to `$0.40/share`) relative to the November 27, 2026 NYSE closing price of **`$178.71`** (`52-Week Range: $147.82 – $379.93`).

| Valuation Summary Metric | Value | Source / Methodology |
|---|---|---|
| **Investment Rating** | **HOLD** | Standardized scale: `BUY >= +15.0%`, `HOLD -10.0%..+15.0%`, `SELL <= -10.0%` |
| **Current Share Price (`2026-11-27`)** | **`$178.71`** | Yahoo Finance NYSE close (`-53.0%` below `$379.93` 52W high) |
| **12-Month Target Price (Rounded)** | **`$169.00`** | Blended `50% DCF PGM / 25% DCF Exit / 25% Trading Comps` (`$169.21` raw) |
| **Implied 12M Price Return / Total Return** | **`-5.4%` / `-5.2%`** | `($169.00 / $178.71 - 1) = -5.43%`; `+0.22%` dividend yield (`$0.40/sh`) |
| **Fully Diluted Shares (TSM)** | **`392.68M`** | Q3 2026 10-Q: `385.03M` basic + `2.08M` RSUs + `5.57M` net ITM options |
| **Market Capitalization** | **`$70,176M`** | `$178.71 × 392.68M` fully diluted shares |
| **Reported Enterprise Value (Q3 2026 BS)** | **`$69,393M`** | `$70,176M` Mkt Cap + `$2,929M` Gross Debt `- $3,712M` Cash & ST Inv |
| **Pro Forma Enterprise Value (Post-UIG)** | **`$70,843M`** | Reported EV + `$1,450M` upfront cash paid Oct 26–27, 2026 for UIG |
| **Blended Bear / Base / Bull Values** | **`$91.39` / `$169.21` / `$244.47`** | Prob-Weighted Expected Value (`25% / 50% / 25%`): **`$168.57`** (`-5.7%`) |

### The Core Valuation Tension: Extraordinary Operating Velocity vs. High-Beta Rate Hurdle

At **`$178.71`**, Vertiv sits at the intersection of two sharply divergent valuation frameworks:
1. **On Relative Multiples & Exit-Multiple DCF, Vertiv Looks Compelling Post-Drawdown:** Following a `-53.0%` drawdown from its May 2026 peak (`$379.93`) driven by surging 10-year Treasury yields (`4.94%`) and AI-CapEx fatigue, Vertiv trades at **`14.5x` Pro Forma EV / FY2027E GAAP EBITDA (`$4,895M`)** and **`19.2x` FY2027E Non-GAAP Adjusted Diluted EPS (`$9.30`)** — right at the 10-peer industrial median (`20.0x` LTM EV/EBITDA; `19.1x` Forward P/E) despite delivering **`+43.2%` FY2026E** and **`+27.6%` FY2027E** projected revenue growth (vs. `22.3%` peer median) and industry-leading `26.4%` FY2027E GAAP EBITDA margins (vs. `18.5%` peer median). Applying peer-median `20.0x` EV/EBITDA to FY2027E GAAP EBITDA yields **`$247.63/sh`** (`+38.6%` upside), while our Exit-Multiple DCF (`17.0x` FY2030E GAAP EBITDA) yields **`$214.98/sh`** (`+20.3%` upside).
2. **On Pure Intrinsic Perpetuity DCF (`50%` Weight), Elevated WACC (`13.24%`) Imposes Strict Discipline:** Under CAPM using the live `4.94%` 10-year Treasury yield (`^TNX`), Vertiv's Blume-adjusted equity beta of **`1.74`** (from Yahoo Finance 5Y monthly beta `2.108`), and a `5.00%` ERP, Vertiv's gross-capitalization **WACC is `13.24%`**. Even modeling an ambitious Base Case (`22.3%` 5-year revenue CAGR from `$10.23B` FY25A to `$27.98B` FY30E, GAAP EBIT margin expanding `+767 bps` to `25.6%`, and a `3.50%` perpetuity terminal growth rate), the `9.74%` (`WACC - g`) spread implies a terminal FCF multiple of just `10.6x` (`7.0x` implied exit EV/EBITDA) and a Perpetuity Growth DCF value of **`$107.12/sh`** (`-40.1%` vs. spot).
3. **Why HOLD Is the Honest Institutional Call:** Blending `50%` DCF Perpetuity Growth (`$107.12`), `25%` DCF Exit Multiple (`$214.98`), and `25%` Trading Comps (`$247.63`) produces **`$169.21` (`$169.00` rounded, `-5.4%`)**, virtually identical to our probability-weighted scenario value (**`$168.57`**) and our Forward P/E cross-check (**`$177.80`**). Rather than artificially suppressing WACC or inflating `g` above `3.50%` to force a `BUY`, our valuation honestly quantifies what `$178.71` prices in: **either sustained double-digit AI infrastructure compounding beyond FY2030E, OR meaningful equity beta compression (`1.74 -> ~1.25`) as Vertiv matures into an investment-grade industrial compounder alongside Eaton (`1.14` beta) and Schneider Electric (`1.20` beta).**

---

## 2. Financial Forecast Summary (Base Case, US GAAP Primary)

All financial projections below (`[ASSUMPTION]`) link directly to `VRT_Financial_Model_2026-11-30.xlsx` (`Case = 2`, Base Case). Stock-Based Compensation (`$45.9M` FY25A → `$120.3M` FY30E) is **strictly expensed** in GAAP SG&A, GAAP EBIT, GAAP EBITDA, and DCF UFCF.

| Consolidated Metric ($M, except per-share) | FY2023A | FY2024A | FY2025A | LTM Q3 26A | FY2026E | FY2027E | FY2028E | FY2029E | FY2030E |
|---|---|---|---|---|---|---|---|---|---|
| **Consolidated Net Sales** | **6,863.2** | **8,011.8** | **10,229.9** | **13,116.6** | **14,555.3** | **18,572.7** | **22,260.8** | **25,403.2** | **27,975.4** |
| *YoY Revenue Growth (%)* | *—* | *16.7%* | *27.7%* | *28.2%* | *42.3%* | *27.6%* | *19.9%* | *14.1%* | *10.1%* |
| Americas Segment | 3,844.5 | 4,500.6 | 6,386.3 | 8,760.3 | 9,941.2 | 12,991.1 | 15,767.8 | 18,133.0 | 20,029.1 |
| Asia Pacific Segment | 1,527.8 | 1,717.8 | 2,019.2 | 2,504.9 | 2,672.2 | 3,260.0 | 3,786.8 | 4,233.5 | 4,623.1 |
| EMEA Segment | 1,490.9 | 1,793.4 | 1,824.4 | 1,851.4 | 1,941.8 | 2,321.6 | 2,706.1 | 3,036.7 | 3,323.2 |
| **Gross Profit (GAAP)** | **2,400.5** | **2,934.2** | **3,715.2** | **4,999.4** | **5,618.3** | **7,317.7** | **8,904.3** | **10,237.5** | **11,330.0** |
| *Gross Margin (%)* | *35.0%* | *36.6%* | *36.3%* | *38.1%* | *38.6%* | *39.4%* | *40.0%* | *40.3%* | *40.5%* |
| **Operating Income (GAAP EBIT)** | **872.2** | **1,367.4** | **1,829.7** | **2,641.7** | **3,139.5** | **4,334.5** | **5,452.1** | **6,398.9** | **7,151.4** |
| *GAAP EBIT Margin (%)* | *12.7%* | *17.1%* | *17.9%* | *20.1%* | *21.6%* | *23.3%* | *24.5%* | *25.2%* | *25.6%* |
| **Adjusted Operating Profit (Non-GAAP)** | **1,053.5** | **1,551.6** | **2,089.7** | **3,045.6** | **3,541.5** | **4,709.5** | **5,802.1** | **6,723.9** | **7,461.4** |
| *Adjusted Operating Margin (%)* | *15.4%* | *19.4%* | *20.4%* | *23.2%* | *24.3%* | *25.4%* | *26.1%* | *26.5%* | *26.7%* |
| **GAAP EBITDA (SBC Expensed)** | **1,143.2** | **1,644.4** | **2,138.3** | **3,061.4** | **3,574.4** | **4,895.3** | **6,078.6** | **7,086.0** | **7,888.0** |
| *GAAP EBITDA Margin (%)* | *16.7%* | *20.5%* | *20.9%* | *23.3%* | *24.6%* | *26.4%* | *27.3%* | *27.9%* | *28.2%* |
| **Net Income (GAAP)** | **460.2** | **495.8** | **1,332.8** | **2,098.0** | **2,448.3** | **3,292.9** | **4,188.5** | **5,000.4** | **5,676.1** |
| **GAAP Diluted EPS ($)** | **$1.19** | **$1.28** | **$3.41** | **$5.34** | **$6.23** | **$8.42** | **$10.79** | **$12.99** | **$14.87** |
| **Adjusted Diluted EPS (Non-GAAP $)** | **$1.78** | **$2.85** | **$4.20** | **$6.39** | **$7.19** | **$9.30** | **$11.62** | **$13.76** | **$15.61** |
| **Operating Cash Flow (CFO)** | **900.5** | **1,319.3** | **2,113.8** | **3,665.5** | **3,725.7** | **3,682.1** | **4,584.8** | **5,578.9** | **6,413.1** |
| **Free Cash Flow (CFO less CapEx)** | **772.6** | **1,152.3** | **1,893.8** | **3,147.2** | **3,143.4** | **2,994.9** | **3,827.9** | **4,791.4** | **5,573.9** |
| *Current Deferred Revenue (Prepayments)* | *638.9* | *1,063.3* | *1,814.7* | *4,120.5* | *3,566.0* | *3,993.1* | *4,340.9* | *4,572.6* | *4,755.8* |
| *Net Debt / (Net Cash) ($M)* | *2,160.5* | *1,700.6* | *1,085.1* | *(783.2)* | *(227.0)* | *(2,571.5)* | *(5,475.1)* | *(9,066.2)* | *(13,161.4)* |

*Source: Vertiv FY2025 Form 10-K (filed 2026-02-13), Q3 2026 Form 10-Q (filed 2026-10-28), and internal draft model (`[ASSUMPTION]` for FY2026E–FY2030E). LTM Q3 26A YoY growth compares LTM Q3 26A vs. FY25A.*

---

## 3. WACC Build (Gross Capitalization)

We construct WACC strictly on **Gross Capitalization (`E + D + P`)** weights so net cash never produces negative debt weights:

| WACC Component | Value | Source / Calculation |
|---|---|---|
| Risk-Free Rate (`Rf`, 10Y US Treasury `^TNX`) | **`4.94%`** (`4.936%`) | Yahoo Finance `^TNX` closing yield on `2026-11-27` |
| Raw Historical 5Y Monthly Equity Beta | **`2.108`** | Yahoo Finance `VRT` 5Y monthly beta vs. S&P 500 (2Y weekly = `2.176`) |
| Blume-Adjusted Equity Beta | **`1.739`** (`1.74`) | `(2/3) × 2.108 + (1/3) × 1.000` |
| Equity Risk Premium (`ERP`) | **`5.00%`** | Institutional US ERP `[ASSUMPTION]` |
| **Cost of Equity (`Ke`)** | **`13.63%`** | `4.936% + 1.739 × 5.00%` |
| Pre-Tax Cost of Debt (`Kd`) | **`5.12%`** | Weighted-average nominal coupon on `$2,955.2M` senior notes (Q3 2026 10-Q Note 6) |
| Marginal Corporate Tax Rate | **`24.00%`** | Blended US Federal + State/Foreign statutory rate `[ASSUMPTION]` |
| **After-Tax Cost of Debt** | **`3.89%`** | `5.12% × (1 - 24.00%)` |
| Market Value of Equity (`E`) | **`$70,176.1M`** (`95.99%`) | `$178.71 × 392.68M` fully diluted shares |
| Total Gross Debt (`D`, Q3 2026 BS) | **`$2,928.5M`** (`4.01%`) | `$3.4M` current + `$2,925.1M` LT debt, net (`$0` Preferred Stock) |
| **Gross-Capitalization WACC** | **`13.24%`** | `95.99% × 13.63% + 4.01% × 3.89%` |

---

## 4. Discounted Cash Flow (DCF) Valuation & Sensitivity Analysis

### 4.1 Explicit 5-Year UFCF & Terminal Value Bridge (EOY Discounting `t = 1..5`)

| DCF Component ($M, except per-share) | FY2026E | FY2027E | FY2028E | FY2029E | FY2030E | 5Y Total / Terminal |
|---|---|---|---|---|---|---|
| GAAP EBIT (SBC Fully Expensed) | 3,139.5 | 4,334.5 | 5,452.1 | 6,398.9 | 7,151.4 | 26,476.4 |
| Less: Cash Taxes on EBIT | (675.0) | (1,018.6) | (1,308.5) | (1,535.7) | (1,716.3) | (6,254.2) |
| **NOPAT** | **2,464.5** | **3,315.9** | **4,143.6** | **4,863.2** | **5,435.1** | **20,222.2** |
| Plus: Depreciation & Amortization | 434.9 | 560.8 | 626.5 | 687.1 | 736.6 | 3,045.9 |
| Less: CapEx & Capitalized Software | (592.2) | (699.2) | (770.9) | (802.5) | (854.3) | (3,719.0) |
| Plus / (Less): Change in Operating NWC | 772.6 | (257.2) | (330.5) | (220.4) | (119.8) | (155.2) |
| **Unlevered Free Cash Flow (UFCF)** | **3,079.7** | **2,920.4** | **3,668.8** | **4,527.4** | **5,197.6** | **19,393.9** |
| EOY Discount Factor (`WACC = 13.24%`) | 0.8831 | 0.7798 | 0.6887 | 0.6082 | 0.5371 | — |
| **Present Value of Explicit UFCF** | **2,719.7** | **2,277.4** | **2,526.6** | **2,753.3** | **2,791.4** | **13,068.4** |

*Note: Exact Excel `DCF!H35` = `$13,068.4M`; FY26E UFCF `$3,079.7M` reflects deferred-revenue cash inflows normalizing to modest NWC outflows FY27E–FY30E.*

| Enterprise-to-Equity Valuation Bridge ($M, except per-share) | Perpetuity Growth (PGM) | Exit Multiple (EMM) |
|---|---|---|
| PV of Explicit 5-Year UFCFs (`FY2026E–FY2030E`) | `$13,068.4` | `$13,068.4` |
| Terminal Assumption (`g = 3.50%` / `17.0x` FY30E GAAP EBITDA `$7,888M`) | `3.50%` | `17.0x` |
| Undiscounted Terminal Value (at EOY Year 5) | `$55,235.3` | `$134,095.3` |
| **PV of Terminal Value (EOY `t = 5.0`, `WACC = 13.24%`)** | **`$29,664.1`** | **`$72,016.0`** |
| **Implied Enterprise Value** | **`$42,732.5`** | **`$85,084.4`** |
| *Terminal Value % of Enterprise Value (Diagnostic)* | *`69.4%` (within 50%–70%)* | *`84.6%`* |
| *Implied Exit EV / FY2030E GAAP EBITDA* | *`7.0x`* | *`17.0x`* |
| Less: Total Gross Debt (Q3 2026 BS) | `($2,928.5)` | `($2,928.5)` |
| Plus: Cash & Short-Term Investments (Q3 2026 BS) | `$3,711.7` | `$3,711.7` |
| Less: Subsequent Event UIG Cash Paid (Closed Oct 26–27, 2026) | `($1,450.0)` | `($1,450.0)` |
| **Implied Equity Value** | **`$42,065.7`** | **`$84,417.6`** |
| Fully Diluted Shares (TSM, M) | `392.68` | `392.68` |
| **Implied Share Price ($/sh)** | **`$107.12`** | **`$214.98`** |
| **Implied Upside / (Downside) vs. `$178.71`** | **`-40.1%`** | **`+20.3%`** |

### 4.2 Two-Way Live Sensitivity Grids & Reverse-DCF Beta Insight

**Table 4A: Perpetuity Growth DCF Implied Share Price (`$/sh`) — WACC vs. Terminal Growth (`g`)**

| WACC \ Terminal `g` | `2.50%` | `3.00%` | **`3.50%` (Base)** | `4.00%` | `4.50%` |
|---|---|---|---|---|---|
| **`11.24%`** (`-200 bps` — Peer-like Beta `~1.34`) | `$124.59` | `$130.60` | **`$137.37`** | `$145.09` | `$153.95` |
| **`12.24%`** (`-100 bps`) | `$110.70` | `$115.34` | **`$120.50`** | `$126.29` | `$132.83` |
| **`13.24%` (Base WACC)** | `$99.43` | `$103.09` | **`[$107.12]`** | `$111.60` | `$116.58` |
| **`14.24%`** (`+100 bps`) | `$90.10` | `$93.05` | **`$96.27`** | `$99.80` | `$103.70` |
| **`15.24%`** (`+200 bps`) | `$82.26` | `$84.67` | **`$87.28`** | `$90.13` | `$93.24` |

*Note: Exact center cell (`13.24%` / `3.50%`) in `DCF!D67` = `$107.12`; `±100 bps` WACC / `±50 bps` g range = `$93.05 – $126.29` (read live from `DCF!C68` and `DCF!E66`).*

**Reverse-DCF & Beta-Compression Takeaway:** Notice how sensitive intrinsic value is to Vertiv's beta and Treasury yields. If Vertiv sustains execution through 2027 and its Blume-adjusted beta compresses from `1.74` toward electrical-peer median `1.20` (`WACC -> 10.65%`), Base PGM DCF rises to `~$145/sh` and Exit Multiple DCF rises to `~$241/sh`, lifting our Blended Target above `$208/sh` (`BUY`). Conversely, at today's `13.24%` WACC, justifying `$178.71` on pure PGM DCF requires `>28%` 5-year revenue CAGR combined with `>28%` operating margins (essentially our Bull Case!).

---

## 5. Comparable Company Analysis (10 Electrical, Thermal & Data-Center Peers)

All 10 peers are marked to `2026-11-27` closing prices and converted to USD at spot FX (`EUR/USD = 1.0972`, `CHF/USD = 1.1983`).

| Company | Ticker | Price ($) | Market Cap ($M) | EV ($M) | LTM Rev ($M) | Rev Gr % | Gross Mgn % | EBITDA Mgn % | EV / Rev | EV / EBITDA | Fwd P/E |
|---|---|---|---|---|---|---|---|---|---|---|---|
| Eaton Corporation plc | `ETN` | $325.92 | 126,620 | 146,724 | 31,984 | 28.0% | 35.2% | 22.1% | 4.6x | 20.8x | 19.8x |
| Schneider Electric SE | `SU.PA` | $241.60 | 141,976 | 159,851 | 46,129 | 9.8% | 42.1% | 20.3% | 3.5x | 17.1x | 17.5x |
| Johnson Controls Int'l | `JCI` | $137.16 | 82,323 | 92,359 | 25,666 | 10.4% | 37.1% | 17.6% | 3.6x | 20.5x | 18.5x |
| Trane Technologies plc | `TT` | $406.13 | 88,900 | 91,890 | 23,227 | 17.7% | 35.0% | 19.4% | 4.0x | 20.4x | 22.9x |
| Carrier Global Corp. | `CARR` | $54.55 | 44,631 | 55,153 | 22,792 | 12.3% | 24.4% | 14.3% | 2.4x | 17.0x | 17.1x |
| nVent Electric plc | `NVT` | $107.47 | 17,367 | 18,591 | 5,295 | 43.7% | 36.2% | 22.0% | 3.5x | 16.0x | 15.3x |
| Modexus Solutions (fka Modine) | `MOD` | $140.85 | 7,493 | 8,209 | 3,628 | 34.6% | 21.8% | 13.6% | 2.3x | 16.6x | 13.7x |
| GE Vernova Inc. | `GEV` | $735.31 | 194,620 | 182,004 | 44,040 | 26.8% | 21.8% | 11.5% | 4.1x | 36.1x | 28.0x |
| Quanta Services, Inc. | `PWR` | $580.60 | 87,483 | 92,680 | 37,289 | 57.4% | 15.8% | 10.0% | 2.5x | 24.8x | 26.6x |
| ABB Ltd | `ABBN.SW` | $78.78 | 142,105 | 144,489 | 36,962 | 14.3% | 40.1% | 19.9% | 3.9x | 19.6x | 25.8x |
| **Maximum** | — | — | — | — | — | **57.4%** | **42.1%** | **22.1%** | **4.6x** | **36.1x** | **28.0x** |
| **75th Percentile** | — | — | — | — | — | **33.0%** | **36.8%** | **20.2%** | **3.9x** | **20.7x** | **25.1x** |
| **Peer Median** | — | — | — | — | — | **22.3%** | **35.1%** | **18.5%** | **3.6x** | **20.0x** | **19.1x** |
| **25th Percentile** | — | — | — | — | — | **12.8%** | **22.4%** | **13.8%** | **2.7x** | **17.0x** | **17.2x** |
| **Minimum** | — | — | — | — | — | **9.8%** | **15.8%** | **10.0%** | **2.3x** | **16.0x** | **13.7x** |
| **Vertiv Holdings Co (Subject, LTM / PF EV)** | **`VRT`** | **$178.71** | **70,176** | **70,843** | **13,117** | **42.3%\*** | **38.1%** | **23.3%** | **5.4x** | **23.1x** | **19.2x** |

*\*VRT Rev Growth shows FY26E projected YoY growth (`42.3%`); Q3 2026 YoY reported growth was `61.2%` (`55.0%` organic). VRT Forward P/E = `$178.71 / $9.30` FY27E Adj. Diluted EPS (`19.2x`). Source: Yahoo Finance (`2026-11-27`) and Vertiv model.*

**Comps Implied Valuation (`FY2027E GAAP EBITDA = $4,895.3M`, PF Net Debt = `$666.8M`, `392.68M` Shares):**
- **Low (25th Percentile `17.0x`):** Implied EV `$83,209M` → Implied Equity `$82,542M` → **`$210.20/sh`** (`+17.6%`)
- **Base (Peer Median `20.0x`):** Implied EV `$97,906M` → Implied Equity `$97,239M` → **`$247.63/sh`** (`+38.6%`)
- **High (75th Percentile `20.7x`):** Implied EV `$101,386M` → Implied Equity `$100,719M` → **`$256.49/sh`** (`+43.5%`)
- **Cross-Check (Peer Median Forward P/E `19.1x` × FY27E Adj. EPS `$9.30`):** **`$177.80/sh`** (`-0.5%`, `0%` weight)

---

## 6. Valuation Reconciliation, Football Field & Scenario Cross-Check

| Valuation Methodology | Low ($/sh) | Base ($/sh) | High ($/sh) | Weight | Weighted Base ($) | Implied Return |
|---|---|---|---|---|---|---|
| **DCF — Perpetuity Growth (EOY, `WACC 13.24%`, `g 3.50%`)** | `$93.05` | **`$107.12`** | `$126.29` | **50%** | `$53.56` | `-40.1%` |
| **DCF — Exit Multiple (EOY, `17.0x` FY30E GAAP EBITDA)** | `$190.73` | **`$214.98`** | `$241.12` | **25%** | `$53.75` | `+20.3%` |
| **Trading Comps — FY2027E EV/EBITDA (`20.0x` Peer Median)** | `$210.20` | **`$247.63`** | `$256.49` | **25%** | `$61.91` | `+38.6%` |
| *Cross-Check Only: Forward P/E (`19.1x` × FY27E Adj. EPS)* | *`$160.02`* | *`$177.80`* | *`$195.58`* | *0%* | *`$0.00`* | *`-0.5%`* |
| **Blended 12-Month Target Price** | **`$146.76`** | **`$169.21`** | **`$187.55`** | **100%** | **`$169.21`** | **`-5.3%`** |
| **Headline 12-Month Target Price (Rounded to $1)** | — | **`$169.00`** | — | — | — | **`-5.4%` (`HOLD`)** |

### Scenario Probability-Weighted Cross-Check (`25% Bear / 50% Base / 25% Bull`)

| Scenario (`Case`) | Prob. | 5Y Rev CAGR | FY30E EBIT % | DCF PGM ($) | DCF Exit ($) | Comps ($) | Blended Value ($) | Weighted Contrib. ($) |
|---|---|---|---|---|---|---|---|---|
| **Bear Case (`Case 1`)** | 25% | 12.9% | 19.4% | `$57.87` | `$100.22` | `$149.62` | **`$91.39`** (`-48.9%`) | `$22.85` |
| **Base Case (`Case 2`)** | 50% | 22.3% | 25.6% | `$107.12` | `$214.98` | `$247.63` | **`$169.21`** (`-5.3%`) | `$84.61` |
| **Bull Case (`Case 3`)** | 25% | 29.3% | 28.8% | `$149.31` | `$354.21` | `$325.06` | **`$244.47`** (`+36.8%`) | `$61.12` |
| **Probability-Weighted Expected Value** | **100%** | **21.7%** | **24.8%** | **`$105.35`** | **`$221.10`** | **`$242.49`** | **`$168.57`** (`-5.7%`) | **`$168.57`** |

---

## 7. Key Catalysts & Risks to Price Target

- **Upside Catalysts (Path to `$215–$245+`):** (1) **Feb 2027 FY2026 10-K Backlog Print & FY2027 Guidance** demonstrating `>$20B` backlog and `>25%` FY27E organic growth; (2) **Interest-Rate & Beta Normalization** (`10Y UST < 4.25%` and beta compressing toward `1.25–1.35`); (3) **NVIDIA Vera Rubin / Rubin Ultra 800 VDC Volume Orders** validating content-per-MW gains; (4) **UIG Behind-the-Meter Microgrid Wins** unlocking large gigawatt campus pull-through.
- **Downside Risks (Path to `$91–$130`):** (1) **Hyperscaler AI CapEx Digestion (`2027–2028`)** compressing organic growth to single digits and exposing high fixed-capacity investments; (2) **In-House Hyperscaler Thermal/Power Disintermediation** or OCP MGX 1.2 standardization eroding hardware gross margins; (3) **Higher-for-Longer Interest Rates (`^TNX > 5.5%`)** pushing WACC above `14%`; (4) **M&A Execution / Integration Friction** across seven 2025–2026 acquisitions culminating in the `$1.45B` UIG transaction.

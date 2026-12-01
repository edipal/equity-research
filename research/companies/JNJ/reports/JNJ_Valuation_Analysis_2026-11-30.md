DRAFT — FOR INTERNAL ANALYST REVIEW ONLY (NOT INVESTMENT ADVICE)

# VALUATION ANALYSIS: JOHNSON & JOHNSON (NYSE: JNJ)

**Report Date:** 2026-11-30  
**Market Close Reference:** 2026-11-27  
**Prepared for Review By:** `[ANALYST NAME — REVIEW REQUIRED]`  
**Model Reference:** `research/companies/JNJ/models/JNJ_Financial_Model_2026-11-30.xlsx` (1,542 live formulas; 0 errors; 0 uncached)

---

## 1. EXECUTIVE VALUATION SUMMARY

| Metric | Value | Source / Basis |
|---|---|---|
| **Rating** | **HOLD** | Standardized Scale: Buy >= +15%, Hold -10% to +15%, Sell <= -10% |
| **12-Month Target Price** | **$268.00** | Exact Blended: `$268.30` (35% DCF Perp / 15% DCF Exit / 25% Comps / 25% SOTP) |
| **Current Share Price** | **$275.51** | `yfinance` NYSE close on 2026-11-27 |
| **Implied 12M Price Return** | **-2.7%** (`-2.73%`) | `$268.00 / $275.51 - 1` |
| **Indicated Dividend Yield** | **1.95%** (`$5.36/sh`) | `$1.34/qtr` (64th consecutive annual increase, announced 2026-04-14) |
| **Implied 12M Total Return** | **-0.8%** (`-0.78%`) | Price Return `-2.73%` + Dividend Yield `+1.95%` |
| **52-Week Trading Range** | **$199.91 – $290.25** | `yfinance` 52-week range as of 2026-11-27 |
| **Diluted Shares (TSM)** | **2,463.6M** | Basic `2,407.31M` (Q3 26 10-Q) + `14.25M` RSUs/PSUs + `42.02M` ITM Option TSM |
| **Diluted Market Cap** | **$678,739M ($678.7B)** | `$275.51 × 2,463.57M` diluted shares *(Basic Market Cap: `$663.2B`)* |
| **Total Gross Financial Debt** | **$44,651M ($44.7B)** | Q3 2026 Form 10-Q (`$8,852M` ST + `$35,799M` LT) |
| **Cash & Marketable Securities** | **$17,228M ($17.2B)** | Q3 2026 Form 10-Q (`$16,910M` Cash + `$318M` Mkt Sec) |
| **Net Financial Debt** | **$27,423M ($27.4B)** | `0.83x` LTM Q3 2026A GAAP EBITDA (`$33,160M`) |
| **Current Enterprise Value** | **$706,162M ($706.2B)** | Diluted Market Cap + Gross Debt - Cash & Mkt Sec *(Basic EV: `$690.7B`)* |
| **WACC / Terminal Growth (`g`)** | **7.34% / 2.50%** | Gross-cap WACC (`93.83% E / 6.17% D`); `Rf = 4.94%`, `Beta = 0.55`, `ERP = 4.75%` |
| **Bear / Base / Bull Values** | **$223.00 / $268.00 / $319.00** | Probability-Weighted Expected Value (20/55/25): **`$271.75`** (`-1.4%`) |

### Investment Call Rationale
We initiate coverage on Johnson & Johnson (`NYSE: JNJ`) with a **HOLD** rating and a **12-month Target Price of `$268.00`** (`-2.7%` implied price return; `-0.8%` total return including the `1.95%` dividend yield). Fundamentally, J&J has executed an exceptional operational and strategic turnaround over the past 24 months: the company absorbed a `-$2.74 billion` (`-56.4%`) nine-month collapse in `STELARA` while accelerating consolidated top-line growth to `+7.4%` in 9M 2026 (`$101.2B` FY2026E guidance midpoint), secured a watershed July 27, 2026 `$5.5 billion` proposed ovarian talc settlement following a favorable MDL specific-causation ruling, obtained U.S. FDA market authorization for its `OTTAVA` surgical robotic system in Q3 2026, and advanced the planned mid-2027 separation of DePuy Synthes Orthopaedics. However, after rallying `+37.8%` off its 52-week low (`$199.91`) to `$275.51`, JNJ now trades at **`20.0x` LTM EV/EBITDA** (`21.3x` on our diluted EV / core LTM GAAP EBITDA) and **`23.0x` FY2027E Adjusted P/E** (`23.7x` `yfinance` NTM P/E) — a `30%–35%` valuation premium over both Large-Cap Biopharma (`15.1x` EV/EBITDA) and MedTech (`16.2x` EV/EBITDA) peer medians. At `$275.51`, the market has largely priced in post-Stelara compounding and talc resolution, leaving balanced risk/reward (`-19.1%` Bear downside vs. `+15.8%` Bull upside) around our `$268.00` blended intrinsic valuation.

---

## 2. CONSOLIDATED FINANCIAL PROJECTIONS SUMMARY (`FY2022A–FY2030E`)

All projections below reflect the active **Base Case (`Case = 2`)** in `JNJ_Financial_Model_2026-11-30.xlsx` (`[ASSUMPTION]`). Stock-Based Compensation (`$1,354M` FY25A; `~1.4%` of sales) and D&A are embedded in GAAP functional lines and **SBC is strictly expensed** in Core GAAP EBIT, GAAP EBITDA, and DCF UFCF.

| Metric ($M, except per-share) | FY22A | FY23A | FY24A | FY25A | LTM Q3 26A | FY26E | FY27E | FY28E | FY29E | FY30E |
|---|---:|---:|---:|---:|---:|---:|---:|---:|---:|---:|
| **Consolidated Revenue** | **$79,990** | **$85,159** | **$88,821** | **$94,193** | **$99,335** | **$101,230** | **$109,038** | **$117,791** | **$126,321** | **$133,867** |
| *YoY Revenue Growth %* | *—* | *+6.5%* | *+4.3%* | *+6.0%* | *+5.5%* | *+7.5%* | *+7.7%* | *+8.0%* | *+7.2%* | *+6.0%* |
| Innovative Medicine Revenue | $52,563 | $54,759 | $56,964 | $60,401 | $64,330 | $65,675 | $71,872 | $78,619 | $85,171 | $90,942 |
| MedTech Revenue | $27,427 | $30,400 | $31,857 | $33,792 | $35,005 | $35,556 | $37,166 | $39,172 | $41,150 | $42,925 |
| **Gross Profit (GAAP)** | **$55,394** | **$58,606** | **$61,350** | **$63,937** | **$67,113** | **$68,533** | **$74,364** | **$80,922** | **$87,288** | **$93,038** |
| *Gross Margin %* | *69.3%* | *68.8%* | *69.1%* | *67.9%* | *67.6%* | *67.7%* | *68.2%* | *68.7%* | *69.1%* | *69.5%* |
| **Core GAAP Operating Income (EBIT)** | **$20,230** | **$21,696** | **$21,038** | **$25,515** | **$25,069** | **$26,927** | **$30,640** | **$34,277** | **$37,770** | **$40,963** |
| *Core GAAP EBIT Margin %* | *25.3%* | *25.5%* | *23.7%* | *27.1%* | *25.2%* | *26.6%* | *28.1%* | *29.1%* | *29.9%* | *30.6%* |
| **GAAP EBITDA (SBC Expensed)** | **$27,200** | **$29,182** | **$28,377** | **$33,018** | **$33,160** | **$34,823** | **$38,817** | **$42,758** | **$46,486** | **$49,799** |
| *GAAP EBITDA Margin %* | *34.0%* | *34.3%* | *31.9%* | *35.1%* | *33.4%* | *34.4%* | *35.6%* | *36.3%* | *36.8%* | *37.2%* |
| **GAAP Net Income (Cont. Ops)** | **$16,370** | **$13,326** | **$14,066** | **$26,804** | **$16,095** | **$16,296** | **$24,441** | **$28,095** | **$31,428** | **$34,552** |
| **GAAP Net Income (Total)** | **$17,941** | **$35,153** | **$14,066** | **$26,804** | **$16,095** | **$16,296** | **$24,441** | **$28,095** | **$31,428** | **$34,552** |
| **GAAP Diluted EPS (Total)** | **$6.73** | **$13.73** | **$5.79** | **$11.03** | **$6.58** | **$6.70** | **$10.07** | **$11.63** | **$13.07** | **$14.45** |
| **Non-GAAP Adjusted Diluted EPS** | **$10.15** | **$9.92** | **$9.98** | **$10.79** | **$10.65** | **$10.96** | **$11.97** | **$13.33** | **$14.70** | **$16.03** |
| **Cash Flow from Operations (CFO)** | **$21,194** | **$22,791** | **$24,266** | **$24,530** | **$26,159** | **$30,231** | **$32,858** | **$37,457** | **$41,924** | **$46,374** |
| Capital Expenditures (CapEx) | $(4,009) | $(4,543) | $(4,424) | $(4,832) | $(5,569) | $(5,062) | $(5,234) | $(5,536) | $(5,811) | $(6,024) |
| **Levered Free Cash Flow (FCF)** | **$17,185** | **$18,248** | **$19,842** | **$19,698** | **$20,590** | **$25,170** | **$27,625** | **$31,921** | **$36,114** | **$40,350** |
| Dividends Per Share (`$/sh`) | $4.45 | $4.70 | $4.91 | $5.14 | $5.28 | $5.32 | $5.56 | $5.84 | $6.14 | $6.45 |
| Net Debt (`$M`) | $17,361 | $6,405 | $12,112 | $27,831 | $27,423 | $22,082 | $10,162 | $(4,447) | $(20,975) | $(39,656) |

*Note: FY2023 Total GAAP Net Income (`$35,153M`) includes `$21,827M` from Kenvue discontinued operations; FY2025 GAAP Net Income (`$26,804M`) includes `~$7.0B` Q1 2025 talc reserve reversal; FY2026E GAAP Net Income (`$16,296M`) absorbs the Q3 2026 `$5.5B` talc settlement charge and `$1.0B` Firefly Bio IPR&D charge. Sources: FY2023 & FY2025 Form 10-K, Q3 2026 Form 10-Q, Analyst Model `[ASSUMPTION]`.*

---

## 3. WACC BUILD & CAPITAL STRUCTURE ANALYSIS

Per institutional standards, WACC weights are computed strictly on **Gross Capitalization (`Market Cap + Total Gross Debt + Preferred Stock`)** — never Net Debt/EV — keeping all weights bounded `0%–100%` and summing to `100.00%`:

| WACC Component | Value | Source / Methodology |
|---|---|---|
| Risk-Free Rate (`Rf`) | **4.94%** (`4.936%`) | 10-Year US Treasury Yield (`^TNX` close on 2026-11-27) |
| Equity Risk Premium (`ERP`) | **4.75%** | Institutional US long-term ERP (Damodaran / Kroll) `[ASSUMPTION]` |
| Applied Equity Beta (`Beta`) | **0.55** | Blume-adjusted (`0.67 × 0.20 raw + 0.33 = 0.46`) calibrated toward hybrid Pharma/MedTech peer beta (`0.42–0.57`) `[ASSUMPTION]` |
| **Cost of Equity (`Ke = Rf + Beta × ERP`)** | **7.55%** | CAPM required equity return |
| Pre-Tax Marginal Cost of Debt (`Kd_Pre`) | **5.25%** | 10Y Treasury (`4.94%`) + `~31 bps` AAA corporate spread (S&P `AAA` / Moody's `Aaa`) `[ASSUMPTION]` |
| Marginal U.S. Statutory Tax Rate | **21.0%** | FY2025 Form 10-K Note 8 |
| **After-Tax Cost of Debt (`Kd_AT`)** | **4.15%** | `5.25% × (1 - 21.0%)` |
| Diluted Equity Weight (`E / (E + D + P)`) | **93.83%** | `$678,739M / $723,390M` |
| Gross Debt Weight (`D / (E + D + P)`) | **6.17%** | `$44,651M / $723,390M` *(Preferred Stock = `$0M`, `0.00%`)* |
| **Weighted Average Cost of Capital (WACC)** | **7.34%** | `(93.83% × 7.55%) + (6.17% × 4.15%)` |

---

## 4. DISCOUNTED CASH FLOW (DCF) VALUATION & TALC TREATMENT

### Accounting Rigor: Avoiding Double-Counting of Talc Litigation Liabilities
As of September 27, 2026 (Q3 2026 Form 10-Q Note 11), Johnson & Johnson carries **`$9.0 billion`** (present value) in total talc litigation reserves, incorporating the July 27, 2026 `$5.5 billion` proposed ovarian settlement (first payment `<= $3.0 billion` in 2027, remainder in 2028+) plus executed settlements and defense costs. To prevent double-counting:
1. **Explicit-Period UFCF (`FY2026E–FY2029E`):** We deduct scheduled **after-tax talc cash settlement outflows** explicitly inside DCF explicit cash flows (`FY26E: -$790M`, `FY27E: -$2,370M`, `FY28E: -$1,975M`, `FY29E: -$1,185M`; cumulative `-$6,320M` after-tax, PV `~$5.4B`).
2. **Normalized Terminal Year (`FY2030E`):** Talc cash outflows drop to **`$0`** in `FY2030E` so Terminal Value capitalizes **100% clean, recurring operating UFCF** (`$37,451M`) without erroneously perpetuating a one-time legal settlement.
3. **Enterprise-to-Equity Bridge:** Because talc cash outflows are fully captured in explicit UFCF, the DCF equity bridge deducts **strictly financial Gross Debt (`$44,651M`)** and adds **Cash & Marketable Securities (`$17,228M`)** (`Net Debt = $27,423M`) — zero double-counting!

### Explicit UFCF & Valuation Bridge (Base Case, `WACC = 7.34%`, `g = 2.50%`, `Exit Mult = 16.5x`)

| DCF Component ($M) | FY2026E | FY2027E | FY2028E | FY2029E | FY2030E |
|---|---:|---:|---:|---:|---:|
| Core GAAP EBIT (SBC Expensed) | $26,927 | $30,640 | $34,277 | $37,770 | $40,963 |
| Less: Normalized Cash Taxes (`15.5%–17.5%`) | $(4,174) | $(5,362) | $(5,998) | $(6,610) | $(7,169) |
| **NOPAT** | **$22,754** | **$25,278** | **$28,279** | **$31,160** | **$33,795** |
| Plus: Depreciation & Amortization | $7,896 | $8,178 | $8,481 | $8,716 | $8,835 |
| Less: Capital Expenditures (CapEx) | $(5,062) | $(5,234) | $(5,536) | $(5,811) | $(6,024) |
| Plus / (Less): Change in Net Working Capital | $560 | $865 | $971 | $945 | $845 |
| Less: Scheduled After-Tax Talc Settlement Outflows | $(790) | $(2,370) | $(1,975) | $(1,185) | $0 |
| **Unlevered Free Cash Flow (UFCF)** | **$25,359** | **$26,716** | **$30,220** | **$33,825** | **$37,451** |
| Mid-Year Discount Period (`t - 0.5`) | `0.5` | `1.5` | `2.5` | `3.5` | `4.5` |
| Present Value Discount Factor (`7.34%` WACC) | `0.9652` | `0.8992` | `0.8377` | `0.7804` | `0.7270` |
| **Present Value of Explicit UFCF** | **$24,476** | **$24,023** | **$25,314** | **$26,396** | **$27,238** |

| Bridge Summary ($M, except per-share) | Perpetuity Growth (Primary, `g = 2.50%`) | Exit Multiple (Cross-Check, `16.5x`) |
|---|---:|---:|
| Sum of PV of Explicit 5-Year UFCF | $127,447 | $127,447 |
| Undiscounted Terminal Value | $793,435 | $821,678 |
| TV Discounting Basis | Mid-Year (`t = 4.5`, DF `0.7270`) | Strict EOY (`t = 5.0`, DF `0.7018`) |
| **Present Value of Terminal Value** | **$576,851** | **$576,663** |
| **Implied Enterprise Value (EV)** | **$704,297** | **$704,110** |
| *Terminal Value % of EV (Diagnostic Disclosure)* | *81.9%* | *81.9%* |
| Less: Total Gross Financial Debt (Q3 2026A) | $(44,651) | $(44,651) |
| Plus: Cash & Marketable Securities (Q3 2026A) | $17,228 | $17,228 |
| **Implied Equity Value** | **$676,874** | **$676,687** |
| Fully Diluted Shares (TSM, Millions) | 2,463.6 | 2,463.6 |
| **Implied Intrinsic Value per Share** | **$274.75** | **$274.68** |
| Implied Upside / (Downside) vs. `$275.51` | `-0.3%` | `-0.3%` |
| Cross-Check Implied Multiple / Implied `g` | `15.93x` FY30E EBITDA | `2.66%` implied `g` |

**Terminal Value Concentration Diagnostic Disclosure:** Terminal Value represents **`81.9%`** of implied Enterprise Value in both the Perpetuity Growth (`$274.75`) and Exit Multiple (`$274.68`) methods — exceeding the `50%–70%` mature-company diagnostic benchmark. Rather than artificially tuning WACC or `g` to obscure this concentration, we retain our fundamental inputs and note its clear economic driver: J&J combines a low AAA cost of capital (`7.34%`) with a 5-year explicit window burdened by `$6.3B` of non-recurring after-tax talc settlement outflows and heavy FY26E–FY28E commercial launch investments (`TREMFYA` IBD, `CAPLYTA`, `ICOTYDE`, `IMAAVY`, `OTTAVA`), resulting in substantial cash flow compounding beyond Year 5. Reassuringly, Perpetuity Growth (`$274.75`, implying `15.93x` FY30E EBITDA) and Exit Multiple (`$274.68` at `16.5x`, implying `2.66%` `g`) converge within **`$0.07` per share**!

### 5×5 Live-Formula DCF Sensitivity Analysis (WACC vs. Terminal Growth `g`)

| WACC \ Terminal `g` | `2.00%` | `2.25%` | **`2.50%` (Base)** | `2.75%` | `3.00%` |
|---|---:|---:|---:|---:|---:|
| **`6.34%`** (-100 bps) | $312.90 | $330.18 | $349.71 | $371.96 | $397.54 |
| **`6.84%`** (-50 bps) | $279.18 | $292.76 | $307.91 | $324.90 | $344.11 |
| **`7.34%` (Base)** | $251.79 | $262.71 | **[$274.75]** | $288.11 | $303.01 |
| **`7.84%`** (+50 bps) | $229.09 | $238.04 | $247.82 | $258.56 | $270.41 |
| **`8.34%`** (+100 bps) | $209.99 | $217.43 | $225.51 | $234.31 | $243.93 |

*(Center cell `$274.75` matches DCF Base Case exactly; ±50 bps WACC / ±25 bps `g` defines DCF Perpetuity range of `$238.04 – $324.90`. Exit Multiple sensitivity across `6.84%–7.84%` WACC and `15.5x–17.5x` Exit Multiple defines `$254.83 – $295.35`.)*

---

## 5. COMPARABLE COMPANY ANALYSIS (10 HYBRID PEERS)

Because J&J blends Large-Cap Biopharma (`64%` of revenue) and Large-Cap MedTech (`36%`), we benchmark against **6 Biopharma peers** (`LLY`, `ABBV`, `MRK`, `AMGN`, `PFE`, `BMY`) and **4 MedTech peers** (`ABT`, `SYK`, `MDT`, `BSX`) using `2026-11-27` `yfinance` market data:

| Peer Benchmark Group | EV / LTM Rev | EV / LTM EBITDA | Forward P/E (NTM) | Gross Margin | EBITDA Margin |
|---|---:|---:|---:|---:|---:|
| Maximum (All 10 Peers) | 14.9x | 27.6x | 27.3x | 83.6% | 53.8% |
| 75th Percentile (All 10 Peers) | 8.5x | 18.5x | 18.7x | 74.6% | 46.1% |
| **Median (All 10 Peers)** | **5.5x** | **15.3x** | **16.9x** | **71.5%** | **37.8%** |
| 25th Percentile (All 10 Peers) | 3.7x | 13.4x | 14.6x | 66.3% | 28.2% |
| Minimum (All 10 Peers) | 3.1x | 8.5x | 9.1x | 57.2% | 23.8% |
| *Biopharma Sub-Group Median (6 Peers)* | *6.7x* | *15.1x* | *16.9x* | *74.3%* | *44.6%* |
| *MedTech Sub-Group Median (4 Peers)* | *4.1x* | *16.2x* | *16.6x* | *65.4%* | *27.2%* |
| **Johnson & Johnson (Current, `$275.51`)** | **7.1x** | **21.3x*** | **23.0x** | **67.6%** | **33.4%** |

*\*JNJ EV/LTM EBITDA shown on Diluted EV `$706.2B` ÷ Core GAAP LTM EBITDA `$33.16B` (`21.3x`; `yfinance` Basic EV/EBITDA is `20.0x`), and Forward P/E on `$275.51` ÷ FY27E Adjusted EPS `$11.97` (`23.0x`; `yfinance` NTM P/E is `23.7x`).*

- **Applied Quality-Adjusted Trading Multiples:** J&J merits a clear multiple premium over the `15.3x` EV/EBITDA and `16.9x` P/E medians due to its AAA credit rating, 64-year Dividend King status, and clean post-Stelara growth profile — aligning closely with top-tier quality peers (`ABBV 18.4x`, `SYK 18.6x`, `ABT 18.8x`).
  - **EV / FY2027E GAAP EBITDA (`$38,817M`):** `15.3x` Low = `$230.52` | **`18.0x` Base = `$272.49`** | `20.0x` High = `$304.00`
  - **P / FY2027E Adjusted Diluted EPS (`$11.97`):** `16.9x` Low = `$202.00` | **`21.5x` Base = `$257.32`** | `23.7x` High = `$283.65`
  - **Blended Trading Comps (50/50):** Low **`$216.26`** | **Base `$264.91`** | High **`$293.83`**

---

## 6. SUM-OF-THE-PARTS (SOTP) VALUATION & DEPUY SYNTHES SEPARATION

To explicitly capture the planned **mid-2027 separation of DePuy Synthes Orthopaedics** and separate J&J's two distinct healthcare engines, we apply segment-specific FY2027E EBITDA multiples and deduct both Financial Net Debt (`$27,423M`) and the **After-Tax Present Value of the Q3 2026 `$9.0B` Talc Reserve (`$7,110M`)**:

| Segment / Component | FY27E Rev ($M) | FY27E EBITDA ($M) | Base Mult | Base EV ($M) | Peer Benchmark Rationale |
|---|---:|---:|---:|---:|---|
| **Innovative Medicine** | $71,872 | $29,827 | **17.5x** | **$521,969** | Quality Big Pharma tier (`ABBV 18.4x`, `AMGN 16.9x`; Med `15.1x`) |
| **Core MedTech (ex-Ortho)** | $27,198 | $7,752 | **18.5x** | **$143,403** | Premier Cardio/Surgery/Vision MedTech (`ABT 18.8x`, `SYK 18.6x`) |
| **DePuy Synthes Orthopaedics** | $9,968 | $2,193 | **12.0x** | **$26,314** | Standalone Ortho separation value (`$23.0B–$29.6B` range) |
| **Unallocated Corporate** | $0 | $(1,300) | **15.0x** | **$(19,500)** | Capitalized corporate overhead `[ASSUMPTION]` |
| **Total SOTP Enterprise Value** | **$109,038** | **$38,471** | **17.5x** | **$672,186** | Blended SOTP EV/EBITDA `17.47x` |
| Less: Net Debt (`$27,423M`) & After-Tax Talc PV (`$7,110M`) | — | — | — | **$(34,533)** | Full debt + after-tax talc liability adjustment (no double-count) |
| **SOTP Implied Equity Value / Share Price** | — | — | — | **$637,653 / $258.83** | **Low `$227.52` | Base `$258.83` | High `$290.15`** |

---

## 7. BLENDED TARGET PRICE RECONCILIATION & SCENARIO ANALYSIS

| Valuation Methodology | Low ($/sh) | Base ($/sh) | High ($/sh) | Weight | Weighted Base |
|---|---:|---:|---:|---:|---:|
| DCF Analysis — Perpetuity Growth (`g = 2.50%`) | $238.04 | $274.75 | $324.90 | 35% | $96.16 |
| DCF Analysis — Exit Multiple (`16.5x` FY30E EBITDA) | $254.83 | $274.68 | $295.35 | 15% | $41.20 |
| Trading Comparables (`FY27E EV/EBITDA & Adj. P/E`) | $216.26 | $264.91 | $293.83 | 25% | $66.23 |
| Sum-of-the-Parts (`IM + Core MedTech + DePuy Ortho`) | $227.52 | $258.83 | $290.15 | 25% | $64.71 |
| *52-Week Trading Range (Reference Only)* | *$199.91* | *$275.51* | *$290.25* | *0%* | *$0.00* |
| *Street Consensus Target Range (22 Analysts, Reference)* | *$190.00* | *$279.85* | *$320.00* | *0%* | *$0.00* |
| **Blended 12-Month Target Price** | **$232.48** | **$268.30** | **$304.01** | **100%** | **$268.30 → $268.00** |

### Scenario Probability-Weighted Cross-Check

| Scenario | Probability | FY25–30E Rev CAGR | FY30E EBIT Margin | Implied Value | Weighted Contrib. | Key Drivers |
|---|---:|---:|---:|---:|---:|---|
| **Bear Case (`Case = 1`)** | 20% | 5.2% | 27.1% | **$223.00** (`-19.1%`) | $44.60 | Talc `<95%` opt-in delay, EP PFA share loss, heavier IRA MFP & Pillar Two tax |
| **Base Case (`Case = 2`)** | 55% | 7.2% | 30.6% | **$268.00** (`-2.7%`) | $147.40 | Post-Stelara re-acceleration, `$5.5B` talc settlement executes, steady OTTAVA ramp |
| **Bull Case (`Case = 3`)** | 25% | 9.1% | 33.4% | **$319.00** (`+15.8%`) | $79.75 | `ICOTYDE`/`IMAAVY`/`CAPLYTA`/`OTTAVA` breakout, premium DePuy Synthes exit |
| **Probability-Weighted Expected Value** | **100%** | **7.3%** | **30.6%** | **$271.75** (`-1.4%`) | **$271.75** | Reconciles tightly (+1.4%) with `$268.00` Blended Target Price |

---

## 8. KEY CATALYSTS & UPSIDE / DOWNSIDE TRIGGERS (NEXT 12–18 MONTHS)

1. **Q4 2026 Earnings & FY2027 Guidance (January 2027):** Confirmation of FY2026E `$101.2B` sales / `$11.10` adjusted EPS delivery and initial FY2027E guide demonstrating post-Stelara acceleration (`+7%–8%` sales growth).
2. **Ovarian Talc Settlement `>=95%` Claimant Participation Confirmation (H1 2027):** Formal verification of claimant participation threshold and initial payment (`<= $3.0B` in 2027), permanently removing tort-system tail risk.
3. **DePuy Synthes Orthopaedics Separation Terms & Form 10 / Sale Announcement (H1–Mid 2027):** Clarity on tax-free spin-off vs. strategic/PE sale (`~$20B–$26B` implied EV), stranded cost mitigation, and potential capital return or debt paydown.
4. **FDA Approvals & Commercial Launches (`ICOTYDE`, `OTTAVA`, `RYBREVANT FASPRO` HNSCC, `CAPLYTA` Bipolar Mania) (FY2027):** Early launch trajectory of oral IL-23 `ICOTYDE` in psoriasis and initial hospital installations of `OTTAVA` robotic surgical systems.
5. **MedTech Electrophysiology & Abiomed Re-Acceleration (Q4 2026 – H2 2027):** Stabilization of Biosense Webster PFA market share and recovery of Abiomed `Impella` growth back to high-single/double digits after Q3 2026's `-2.3%` pause.

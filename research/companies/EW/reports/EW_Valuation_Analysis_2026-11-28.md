> **DRAFT — FOR INTERNAL ANALYST REVIEW ONLY (NOT INVESTMENT ADVICE)**
>
> **VALUATION ANALYSIS: Edwards Lifesciences Corporation (NYSE: EW)**
> **Date:** November 28, 2026 | **Market Data Close:** November 27, 2026 (`$106.00`)
> **Prepared for Review By:** [ANALYST NAME — REVIEW REQUIRED]
> **Rating:** **HOLD** | **12-Month Target Price:** **$97.00** | **Implied Return:** **-8.5%**
> **Companion Model:** `research/companies/EW/models/EW_Financial_Model_2026-11-28.xlsx` (`recalc_xlsx.py`: 0 errors / 1,471 formulas; `validate_dcf.py`: PASS)

---

## 1. Executive Valuation Summary & Rating

We initiate coverage of **Edwards Lifesciences Corporation (NYSE: EW)** with a **HOLD** rating and a **12-month Target Price of $97.00** per share, representing **-8.5% implied downside** from the November 27, 2026 closing price of **$106.00** (standardized rating scale: **Buy** `>= +15.0%`, **Hold** `-10.0% to +15.0%`, **Sell** `<= -10.0%`).

Our rating reflects a classic institutional tension between **world-class business quality** and **full near-term valuation**:
- **Fundamental Excellence (5.0/5 Wide Moat):** Following the September 2024 Critical Care divestiture ($4.2B), Edwards is the premier pure-play structural heart compounder, delivering 78.0% GAAP gross margins, ~10% projected top-line growth (FY2026E–FY2031E CAGR of 9.7% in our Base Case), a fortress net-cash balance sheet ($4.64B cash & short-term investments vs. $598.8M gross debt), and an unmatched 2025–2026 catalyst sweep (EARLY TAVR FDA approval, finalized September 2026 CMS TAVR NCD, SAPIEN M3 TMVR approval, PASCAL Tricuspid approval, and positive PROGRESS moderate-AS *NEJM* trial data).
- **Valuation Discipline at 4.94% 10-Year Treasury Yield:** EW shares have rallied +21% from ~$87 in mid-October to $106.00 (near their 52-week intraday high of $108.00) ahead of the December 4, 2026 Investor Conference. At $106.00, EW trades at **31.0x FY2027E Adjusted EPS ($3.42)** and **28.1x LTM Adjusted EBITDA**—a steep premium to broad MedTech peers (median 15.4x NTM P/E and 13.9x EV/EBITDA) against a **4.94% 10-year Treasury yield** (`^TNX`, Nov 27, 2026) that pushes Edwards' CAPM WACC to **9.05%**.
- **Blended Valuation & Entry Discipline:** Weighting **50% Intrinsic DCF** (25% Perpetuity Growth at `$77.89` + 25% Exit Multiple at `$113.88` = `$95.88` blended DCF) and **50% Quality-Adjusted Trading Comps** (25% EV/FY27E EBITDA at 22.0x = `$98.85` + 25% NTM P/E at 29.0x = `$99.18` = `$99.02` comps average) yields **$97.46** (rounded to **$97.00**), closely confirmed by our probability-weighted Bear/Base/Bull expected value of **$96.81**. Pullbacks toward our watchlist reference zone of **$80.00–$85.00** (or `$88.00` initial entry watch) would restore an asymmetric `>= +15%` Buy setup.

| Valuation Methodology | Weight | Low ($/sh) | Base ($/sh) | High ($/sh) | Weighted Base | Key Parameter Basis `[ASSUMPTION]` |
|---|---:|---:|---:|---:|---:|---|
| DCF — Perpetuity Growth (Primary) | 25% | $68.65 | $77.89 | $90.75 | $19.47 | WACC 9.05% (±50bps), g 3.00% (±50bps), Mid-Yr |
| DCF — Exit Multiple (Cross-Check) | 25% | $103.12 | $113.88 | $125.10 | $28.47 | WACC 9.05% (±50bps), 21.0x FY31E EBITDA (±2x), EoY |
| Trading Comps — Quality-Adj EV/EBITDA | 25% | $86.36 | $98.85 | $111.35 | $24.71 | 19.0x / 22.0x / 25.0x FY27E EBITDA ($2,420.1M) |
| Trading Comps — Quality-Adj NTM P/E | 25% | $85.50 | $99.18 | $109.44 | $24.80 | 25.0x / 29.0x / 32.0x FY27E Adj. EPS ($3.42) |
| Precedent M&A / EV/Rev Cross-Check* | 0% | $84.96 | $100.50 | $117.34 | $0.00 | 0% weight — takeout unlikely ($61B cap + FTC block) |
| **Blended Valuation / 12M Target Price** | **100%** | **$85.91** | **$97.46** | **$109.16** | **$97.46 → $97.00** | **Implied Return vs. $106.00: -8.5% → HOLD** |

*\*Per institutional control-premium guardrails, precedent M&A receives 0% weight because Edwards is a $61B standalone leader and active FTC antitrust enforcement (January 2026 JenaValve injunction) makes strategic consolidation highly unlikely.*

---

## 2. Weighted Average Cost of Capital (WACC) Build

Following strict gross-capitalization methodology (`E + D + P`, bounding all weights `0%–100%` and excluding NCI from parent WACC while deducting NCI in the equity bridge), Edwards' WACC is **9.05%** (`WACC!C30`):

| WACC Component | Symbol | Value | Source & Methodology |
|---|---|---:|---|
| Risk-Free Rate (10-Year US Treasury) | $R_f$ | 4.94% | `^TNX` closing yield 4.936% on Nov 27, 2026 (`yfinance`) |
| Levered Equity Beta (5Y Monthly) | $\beta$ | 0.832 | 5-year monthly regression beta vs. S&P 500 (`yfinance`, Nov 27, 2026) |
| Equity Risk Premium (US Mature Market) | $ERP$ | 5.00% | Damodaran / Kroll long-term implied US ERP `[ASSUMPTION]` |
| **Cost of Equity (CAPM)** | **$K_e$** | **9.10%** | $4.94\% + 0.832 \times 5.00\% = 9.10\%$ |
| Pre-Tax Cost of Debt (Market YTM) | $K_d$ | 5.45% | $R_f$ 4.94% + ~51 bps IG MedTech spread (4.30% Notes due 2028) `[ASSUMPTION]` |
| Marginal Corporate Tax Rate | $t$ | 21.00% | US federal statutory corporate tax rate (FY2025 10-K Note 19) |
| **After-Tax Cost of Debt** | **$K_d(1-t)$** | **4.31%** | $5.45\% \times (1 - 21.0\%) = 4.31\%$ |
| Fully Diluted Market Capitalization (`E`) | $E$ | $61,603.4M | $106.00 × 581.16M TSM diluted shares (`99.04%` weight) |
| Total Gross Debt (`D`, Excl. ASC 842 Leases) | $D$ | $598.8M | Q3 2026 10-Q carrying value ($600.0M face; `0.96%` weight) |
| Preferred Stock (`P`) | $P$ | $0.0M | Q3 2026 10-Q (`0.00%` weight) |
| **Total Gross Capitalization (`E + D + P`)** | **$V$** | **$62,202.2M** | **Weights sum = `100.00%`** |
| **Weighted Average Cost of Capital (WACC)** | **WACC** | **9.05%** | $(99.04\% \times 9.10\%) + (0.96\% \times 4.31\%) = 9.05\%$ |

---

## 3. Discounted Cash Flow (DCF) Analysis

### 3.1 Explicit 5-Year Unlevered Free Cash Flow (FY2027E–FY2031E)

Because this initiation is dated **November 28, 2026** (with ~11 months of FY2026 already completed and reflected in Q3 2026 cash), our explicit 5-year DCF horizon discounts purely forward cash flows from **FY2027E through FY2031E** using the **mid-year convention** (`t = 0.5, 1.5, 2.5, 3.5, 4.5`). Stock-Based Compensation (`~2.4%–2.6%` of sales) is strictly retained as a real economic expense inside GAAP EBIT/UFCF (never added back), and ASC 842 operating lease rent remains expensed in EBIT (hence operating lease liabilities of $105.7M are NOT deducted in the equity bridge).

| Base Case UFCF Schedule ($M) `[ASSUMPTION]` | FY2026E (Base Yr) | FY2027E | FY2028E | FY2029E | FY2030E | FY2031E | 5Y Total / CAGR |
|---|---:|---:|---:|---:|---:|---:|---:|
| Net Sales | $6,800.7 | $7,527.6 | $8,308.8 | $9,130.0 | $9,976.8 | $10,811.7 | 9.7% CAGR |
| *YoY Revenue Growth (%)* | *12.1%* | *10.7%* | *10.4%* | *9.9%* | *9.3%* | *8.4%* | — |
| GAAP EBIT (SBC Expensed) | $1,742.3* | $2,220.6 | $2,542.5 | $2,885.1 | $3,242.5 | $3,600.3 | 15.6% CAGR |
| *GAAP EBIT Margin (%)* | *25.6%* | *29.5%* | *30.6%* | *31.6%* | *32.5%* | *33.3%* | *31.5% Avg* |
| Less: Cash Taxes on EBIT (18.5% FY27E–31E) | ($470.4) | ($410.8) | ($470.4) | ($533.7) | ($599.9) | ($666.1) | — |
| **NOPAT** | **$1,271.9** | **$1,809.8** | **$2,072.1** | **$2,351.3** | **$2,642.6** | **$2,934.2** | — |
| Plus: Depreciation & Amortization | $175.5 | $199.5 | $224.3 | $251.1 | $277.4 | $302.7 | — |
| *Memo: GAAP EBITDA* | *$1,917.8* | *$2,420.1* | *$2,766.8* | *$3,136.1* | *$3,519.8* | *$3,903.0* | — |
| Less: Capital Expenditures | ($285.6) | ($316.2) | ($332.4) | ($356.1) | ($379.1) | ($410.8) | — |
| Less: Change in Net Working Capital (ΔNWC) | ($217.5) | ($31.0) | ($48.0) | ($56.6) | ($84.3) | ($93.3) | — |
| **Unlevered Free Cash Flow (UFCF)** | **$944.3** | **$1,662.2** | **$1,916.1** | **$2,189.7** | **$2,456.6** | **$2,732.8** | **$10,957.4** |
| *UFCF Margin (% of Sales)* | *13.9%* | *22.1%* | *23.1%* | *24.0%* | *24.6%* | *25.3%* | *23.8% Avg* |
| Discount Period (Mid-Year `t - 0.5`) | Base Yr | 0.5 | 1.5 | 2.5 | 3.5 | 4.5 | — |
| Discount Factor (`WACC = 9.05%`) | — | 0.9576 | 0.8781 | 0.8052 | 0.7384 | 0.6771 | — |
| **Present Value of Explicit UFCF** | **—** | **$1,591.7** | **$1,682.5** | **$1,763.2** | **$1,813.9** | **$1,850.4** | **$8,701.7** |

*\*Note: FY2026E GAAP EBIT includes $223.1M of actual 9M 2026 special operating charges (incl. $220.2M Q3 IPR&D impairment); Adjusted FY2026E Operating Margin is 28.9% ($1,965.4M), matching CFO guidance at the high end of 28%–29%. Note also minor rounding differences between table display and full-precision Excel (`DCF!C42` PV UFCF = `$8,835.1M` reflecting exact DSO/DIO/DPO ΔNWC flows in `Balance Sheet`).*

### 3.2 Terminal Value, TV Concentration Disclosure & Equity Bridge

- **Perpetuity Growth Method (Primary — Mid-Year Perpetuity `N - 0.5 = 4.5`):** Using a **3.00%** terminal growth rate (`<= 3.5%` institutional cap and `< 4.94%` 10-year Treasury yield) and **9.05%** WACC, undiscounted Terminal Value is **$47,584.7M** (`$2,732.8M × 1.03 / (9.05% - 3.00%)` on exact Excel UFCF), discounting at `(1.0905)^4.5` to **$32,220.6M**. Combined with PV of Explicit UFCFs (**$8,835.1M**), Implied Enterprise Value is **$41,055.7M**.
  - **TV % of EV Diagnostic Disclosure:** Terminal Value represents **78.5% of Implied EV**, above the `50%–70%` mature-company diagnostic benchmark (`validate_dcf.py` warning). Per disciplined valuation standards, we **do NOT tune WACC or terminal growth `g`** to force TV/EV below 70%. The 78.5% concentration is economically expected for a high-growth structural heart compounder still growing ~8.4% in Year 5 (FY2031E) with multi-decade penetration runway across moderate AS (PROGRESS) and TMTT. We cross-check rigorously via Exit Multiple DCF and Trading Comps below.
  - Note also that the Perpetuity TV implies a conservative **12.2x FY2031E Exit EV/EBITDA**—well below high-moat MedTech peers—highlighting why pure Gordon Growth under a 4.94% Treasury rate establishes a conservative intrinsic floor (**$77.89/share**).
- **Exit Multiple Method (Cross-Check — Strict End-of-Year `N = 5.0`):** Applying **21.0x** Base Exit EV/EBITDA (a disciplined discount to EW's current ~28x LTM EBITDA and ISRG's 32.5x, reflecting Year-5 maturation) to FY2031E GAAP EBITDA (**$3,903.0M**) yields **$81,963.5M** undiscounted TV, discounted strictly at `(1.0905)^5.0` to **$53,138.6M**. Total EV is **$61,973.7M**, implying **$113.88/share** (`+7.4%` vs. `$106.00`; implies 5.46% perpetuity growth).
- **Complete Enterprise-to-Equity Bridge (Q3 2026 10-Q, as of Sept 30, 2026):**
  - Plus Cash & Short-Term Marketable Securities: **+$4,644.7M** (`$3,110.8M` cash + `$1,533.9M` ST marketable debt securities)
  - Plus Equity & Long-Term Investments: **+$262.6M** (`$221.8M` equity method/marketable/non-marketable equity investments + `$40.8M` LT debt securities per Note 5)
  - Less Total Gross Debt: **-$598.8M** (`$600.0M` principal 4.300% Senior Notes due June 2028; ASC 842 leases excluded)
  - Less Preferred Stock: **$0.0M** | Less Non-Controlling Interest (Consolidated VIE): **-$100.4M**
  - **Net Equity Bridge Adjustment:** **+$4,208.1M**
- **Fully Diluted Share Count (Treasury Stock Method at $106.00):** `575.6M` basic shares (9/30/26) + `3.5M` unvested RSUs (`$0` strike, FY25 10-K Note 16) + `2.06M` net ITM option dilution (`9.4M` options @ `$82.78` WAEP) = **581.16M diluted shares**.
- **Implied Share Prices:** Perpetuity DCF = **`$77.89`** (`-26.5%`) | Exit Multiple DCF = **`$113.88`** (`+7.4%`) | **50/50 Blended DCF = `$95.88`** (`-9.5%`).

### 3.3 Live-Formula 5×5 DCF Sensitivity Matrices

#### Table A: Implied Share Price ($) — WACC vs. Terminal Growth Rate (`g`) *(Center Cell = $77.89)*
| WACC \ Terminal g | 2.00% | 2.50% | **3.00% (Base)** | 3.50% | 4.00% |
|---|---:|---:|---:|---:|---:|
| **8.05%** | $80.04 | $85.50 | $92.03 | $100.01 | $109.95 |
| **8.55%** | $74.40 | $78.95 | $84.32 | $90.75 | $98.60 |
| **9.05% (Base)** | $69.56 | $73.41 | **[$77.89]** | $83.17 | $89.50 |
| **9.55%** | $65.37 | $68.65 | $72.43 | $76.84 | $82.04 |
| **10.05%** | $61.70 | $64.53 | $67.76 | $71.48 | $75.82 |

#### Table B: Implied Share Price ($) — WACC vs. Terminal Exit EV/EBITDA Multiple *(Center Cell = $113.88)*
| WACC \ Exit Multiple | 17.0x | 19.0x | **21.0x (Base)** | 23.0x | 25.0x |
|---|---:|---:|---:|---:|---:|
| **8.05%** | $100.32 | $109.44 | $118.56 | $127.68 | $136.80 |
| **8.55%** | $98.37 | $107.28 | $116.19 | $125.10 | $134.01 |
| **9.05% (Base)** | $96.46 | $105.17 | **[$113.88]** | $122.59 | $131.30 |
| **9.55%** | $94.61 | $103.12 | $111.63 | $120.15 | $128.66 |
| **10.05%** | $92.81 | $101.13 | $109.45 | $117.77 | $126.09 |

---

## 4. Comparable Company Analysis

We benchmark Edwards against **7 large-cap MedTech peers** (`MDT`, `ABT`, `BSX`, `SYK`, `ISRG`, `ZBH`, `BDX`) using verified closing market prices and consensus forward EPS as of **November 27, 2026** (`yfinance`).

| Company | Ticker | Price ($) | EV ($B) | Gross Margin | EBITDA Margin | Rev Growth | EV / LTM Rev | EV / LTM EBITDA | NTM P/E |
|---|---|---:|---:|---:|---:|---:|---:|---:|---:|
| Medtronic plc | MDT | $95.41 | $142.0 | 65.1% | 28.0% | 4.5% | 3.7x | 13.4x | 14.9x |
| Abbott Laboratories | ABT | $108.07 | $214.9 | 57.2% | 23.8% | 14.5% | 4.5x | 18.8x | 18.2x |
| Boston Scientific Corp. | BSX | $45.25 | $77.2 | 68.0% | 26.4% | 1.4% | 3.7x | 13.9x | 14.5x |
| Stryker Corporation | SYK | $334.27 | $139.4 | 65.7% | 28.6% | 7.6% | 5.3x | 18.6x | 20.5x |
| Intuitive Surgical, Inc. | ISRG | $430.18 | $145.2 | 66.6% | 38.6% | 21.7% | 12.5x | 32.5x | 34.5x |
| Zimmer Biomet Holdings | ZBH | $110.43 | $28.1 | 69.3% | 29.7% | 3.1% | 3.3x | 11.1x | 12.3x |
| Becton, Dickinson & Co. | BDX | $219.36 | $75.6 | 47.4% | 28.0% | 5.4% | 3.9x | 13.9x | 15.4x |
| **Maximum** | — | — | **$214.9** | **69.3%** | **38.6%** | **21.7%** | **12.5x** | **32.5x** | **34.5x** |
| **75th Percentile** | — | — | **$143.6** | **67.3%** | **29.1%** | **11.1%** | **4.9x** | **18.7x** | **19.4x** |
| **Median** | — | — | **$139.4** | **65.7%** | **28.0%** | **5.4%** | **3.9x** | **13.9x** | **15.4x** |
| **25th Percentile** | — | — | **$76.4** | **61.1%** | **27.2%** | **3.8%** | **3.7x** | **13.6x** | **14.7x** |
| **Minimum** | — | — | **$28.1** | **47.4%** | **23.8%** | **1.4%** | **3.3x** | **11.1x** | **12.3x** |
| **Edwards Lifesciences (Subject)** | **EW** | **$106.00** | **$57.4** | **78.0%** | **30.6%*** | **12.1%** | **8.6x** | **28.1x*** | **31.0x** |

*\*EW LTM EBITDA uses Adjusted Operating Income + D&A ($2,040.2M, ex-$428M one-time litigation/impairment charges, SBC retained) for apples-to-apples peer comparability; EW NTM P/E = $106.00 / $3.42 FY27E Adjusted EPS.*

**Multiple Justification `[ASSUMPTION]`:** Applying the broad peer median (13.9x EV/EBITDA / 15.4x P/E) would unfairly penalize Edwards, as its **78.0% gross margin leads all 7 peers by +870 to +3,060 bps** and its **~10%–12% organic revenue growth is roughly double the peer median (5.4%)**. Conversely, Edwards should trade at a clear discount to **Intuitive Surgical (`ISRG`: 32.5x EV/EBITDA, 34.5x NTM P/E)** given ISRG's faster 21.7% top-line growth and 38.6% EBITDA margin. Positioning Edwards squarely in the **quality-adjusted upper tier between SYK (18.6x / 20.5x) and ISRG (32.5x / 34.5x)**—specifically **22.0x FY2027E EBITDA ($2,420.1M → $98.85/sh)** and **29.0x FY2027E Adjusted EPS ($3.42 → $99.18/sh, ~1.8x PEG)**—captures Edwards' superior structural heart moat without extrapolating peak multiples.

---

## 5. Scenario Analysis (Bear / Base / Bull)

Toggling the single workbook `Case` selector (`Scenarios!C4`) produces three fully integrated operating and valuation scenarios:

| Scenario | Prob. | FY26E–31E Rev CAGR | FY31E EBIT Margin | FY27E Adj. EPS | DCF Blended (50/50) | Comps Implied | Scenario Target | Weighted Contrib. |
|---|---:|---:|---:|---:|---:|---:|---:|---:|
| **Bear Case (`Case=1`)** | 25% | 6.5% | 28.1% | $3.02 | $65.50 | $76.96 | **$71.23** | $17.81 |
| **Base Case (`Case=2`)** | 55% | 9.7% | 33.3% | $3.42 | $95.88 | $99.02 | **$97.46** | $53.60 |
| **Bull Case (`Case=3`)** | 20% | 12.8% | 37.3% | $3.83 | $131.98 | $121.98 | **$126.98** | $25.40 |
| **Probability-Weighted EV** | **100%** | **9.5%** | **32.8%** | **$3.40** | **$95.51** | **$98.10** | **$96.81** | **$96.81 (-8.7%)** |

- **Bear Case ($71.23, -32.8%):** Cath-lab and echo workflow bottlenecks hold TAVR to 4.5%–5.5% growth; TMTT scales slower ($1.45B by 2030 vs. $2.0B goal) amid Abbott TriClip/MitraClip defense and Commander M safety scrutiny; Section 232 tariffs compress gross margin toward 77.2%; multiples compress to 19x EBITDA / 25x P/E.
- **Base Case ($97.46 → $97.00, -8.5%):** TAVR sustains 7.0%–8.5% volume-led growth on EARLY TAVR + finalized 2026 CMS NCD + gradual 2028–2029 PROGRESS moderate-AS uptake; TMTT reaches $1.95B by 2030; GAAP EBIT margin expands ~80–100 bps/yr to 33.3% by FY31E.
- **Bull Case ($126.98, +19.8%):** Rapid asymptomatic and moderate-AS referral activation pushes TAVR to 10%–11.5% growth; TMTT exceeds $2.3B by 2030 across EVOQUE, PASCAL TR, and SAPIEN M3 RESILIA; operating leverage drives 37.3% EBIT margin and sustains premium 25x EBITDA / 32x P/E multiples.

---

## 6. Key Catalysts & Risk Factors to Our Valuation

### Upcoming Catalysts (Next 6–18 Months)
1. **December 4, 2026 — Annual Investor Conference (NYSE):** Initial FY2027 revenue/EPS guidance, explicit PROGRESS moderate-AS FDA submission timeline, and CMS NCD implementation roadmap.
2. **Q1–Q2 2027 — Commercial Ramp of PASCAL Precision TR & SAPIEN M3:** First full quarters of U.S. tricuspid TEER commercialization (approved Oct 2026) and transseptal TMVR adoption following lot-isolated Commander M resolution.
3. **2027 — CMS TAVR NCD Site Expansion & Asymptomatic Procedure Inflection:** Hospital centers operationalize streamlined heart-team evaluation and updated volume requirements under the Sept 10, 2026 finalized NCD.
4. **2H 2027–2028 — FDA PMA Review for Moderate Aortic Stenosis (PROGRESS):** Formal label expansion targeting a moderate-AS patient pool nearly 2x larger than severe AS (ACTIVATE study).
5. **2027–2028 — Valencia, Spain Manufacturing Facility & RESILIA Rollout:** European valve capacity expansion and RESILIA tissue integration across SAPIEN M3 and next-gen TMTT platforms.

### Primary Valuation Risks (Upside & Downside)
- **Downside Risks:** (1) Conservative Dec 4, 2026 FY2027 guidance sparking multiple contraction from 31x NTM P/E; (2) U.S. Section 232 medical device tariffs impacting Costa Rica/Singapore/Ireland supply chains (~100–200 bps gross margin risk `[ASSUMPTION]`); (3) Persistent cath-lab staffing bottlenecks capping TAVR growth below 7%; (4) Escalation of the Oct 2026 Commander M delivery system FDA alert; (5) Further 10-year Treasury yield increases above 5.25% compressing long-duration MedTech DCFs (-$5 to -$6/share per +50 bps WACC).
- **Upside Risks to Our Hold Rating:** (1) Faster-than-modeled asymptomatic TAVR & PROGRESS moderate-AS adoption re-accelerating TAVR back to 10%+ growth; (2) 10-year Treasury yields retreating below 4.25% (lowering WACC to ~8.3% and lifting Perpetuity DCF toward $90+); (3) Accelerated TMTT gross margin expansion ahead of 2030 $2B target.

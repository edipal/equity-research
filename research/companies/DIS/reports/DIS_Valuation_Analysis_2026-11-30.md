# VALUATION ANALYSIS: The Walt Disney Company (NYSE: DIS)

> **DRAFT — FOR INTERNAL ANALYST REVIEW ONLY (NOT INVESTMENT ADVICE)**
> **Date:** November 30, 2026 | **Prepared for Review By:** `[ANALYST NAME — REVIEW REQUIRED]`
> **Market Data As Of:** November 27, 2026 (NYSE Close: **$127.24**) | **Model File:** `research/companies/DIS/models/DIS_Financial_Model_2026-11-30.xlsx`

---

## 1. Executive Valuation Summary & Rating

We initiate coverage on **The Walt Disney Company (`NYSE: DIS`)** with a **HOLD** rating and a **12-Month Price Target of $134.00** (rounded from **$134.04** unrounded), implying **+5.3%** price upside (**+6.9%** total return including the declared **$2.00/share** FY2027 annual dividend, a 1.57% yield) from the November 27, 2026 closing price of **$127.24** (52-week range: **$92.19–$127.48**). Our standardized rating scale assigns **BUY** (`>= +15.0%`), **HOLD** (`-10.0%` to `+15.0%`), and **SELL** (`<= -10.0%`).

| Valuation Metric | Value | Source / Basis |
|---|---|---|
| **Investment Rating** | **HOLD** | Standardized scale (`-10.0%` to `+15.0%` 12M return) |
| **Current Share Price (2026-11-27 Close)** | **$127.24** | Yahoo Finance (`yfinance`, NYSE: DIS) |
| **12-Month Price Target (Rounded / Raw)** | **$134.00 / $134.04** | 50% Perpetuity DCF (`$120.51`) + 50% Trading Comps (`$147.56`) |
| **Implied 12-Month Price Return / Total Return** | **+5.3% / +6.9%** | Includes declared FY2027E dividend of `$2.00/sh` (`1.57%` yield) |
| **52-Week Trading Range** | **$92.19 – $127.48** | Yahoo Finance (`2026-11-27`) — currently trading at 99.8% of 52W high |
| **Fully Diluted Shares (TSM)** | **1,734.63M** | `1,708.03M` basic (Nov 11, 2026) + `24.00M` unvested RSUs + `2.60M` net ITM options |
| **Fully Diluted Market Capitalization** | **$220.7B ($220,715M)** | `$127.24 × 1,734.63M` TSM diluted shares |
| **Total Gross Debt (FY2026A)** | **$44,473M** | FY2026 10-K (`$7,331M` current + `$37,142M` LT; excl. ASC 842 operating leases) |
| **Noncontrolling Interests (FY2026A)** | **$7,105M** | FY2026 10-K (Hearst 18% & NFL 10% ESPN, ~30% FuboTV, 57% Shanghai, 52% HKDL) |
| **Unrestricted Cash & Equivalents (FY2026A)** | **$6,679M** | FY2026 10-K Balance Sheet (excludes `$164M` restricted cash) |
| **Equity & Other Investments (FY2026A)** | **$6,266M** | FY2026 10-K Note 5 (`$3,815M` JioStar/CTV equity-method + `$2,451M` Epic Games/other) |
| **Current Enterprise Value (EV)** | **$259.3B ($259,348M)** | `MCap + Gross Debt + NCI - Cash - Equity & Other Investments` |
| **WACC / Terminal Growth (`g`) / Exit Multiple** | **9.65% / 2.75% / 11.5x** | Gross-cap WACC (`4.94%` 10Y UST `^TNX`), EOY discounting (`t = 5.0`) |
| **Bear / Base / Bull Blended Targets** | **$98 (-23.0%) / $134 (+5.3%) / $168 (+32.0%)** | Prob-weighted expected value (`25%/50%/25%`): **$133.41 (+4.9%)** |

**Core Valuation Takeaway:** Disney's operational recovery is unmistakable — FY2026 revenue crossed **$102.3 billion**, Entertainment SVOD achieved an **11.5%** full-year operating margin (**$2,568 million** OI, +97% YoY), Experiences posted record **$11,191 million** operating income (28.3% margin), and the March 2026 CEO succession to Josh D'Amaro and Dana Walden removed governance overhang. However, following a **+38.0%** rally off its 52-week low ($92.19) to **$127.24**, DIS trades at **11.7x** FY2026A Core EBITDA (**10.6x** FY2027E) and **16.0x** our FY2027E Non-GAAP Adjusted EPS ($7.96), broadly reflecting management's FY2027 guidance (~8% recast SOI growth, ~$11B FCF, $9B buybacks). At a **9.65%** WACC (driven by a **4.94%** 10-year Treasury yield) and elevated **$9.0B–$9.5B/yr** multi-year Experiences capital intensity, intrinsic Perpetuity DCF yields **$120.51/share** (-5.3%), while Trading Comps (**$147.56/share**, +16.0%) and Sum-of-the-Parts (**$145.02/share**, +14.0%) highlight longer-term re-rating potential once CapEx moderates post-2029. The blended 50/50 target of **$134.00** (+5.3%) justifies a disciplined **HOLD**, with attractive entry risk/reward emerging on pullbacks below **$116/share** (>= +15% upside).

---

## 2. Discounted Cash Flow (DCF) Analysis

### 2.1 WACC Build (Gross-Capitalization Basis, as of November 27, 2026)

We compute Disney's WACC using strict gross-capitalization weights (`E + D + P`, excluding Noncontrolling Interests from parent WACC while deducting NCI cleanly in the enterprise-to-equity bridge).

| WACC Component | Value | Source / Rationale |
|---|---|---|
| Risk-Free Rate (`Rf`) | **4.94%** | US 10-Year Treasury Yield (`^TNX`) closing `4.936%` on 2026-11-27 |
| Equity Beta (`β`) | **1.28** | Blume-adjusted `(2/3 × 1.426 + 1/3 × 1.00)` from 5Y raw beta `1.426` (`yfinance`) `[ASSUMPTION]` |
| Equity Risk Premium (`ERP`) | **4.50%** | US implied equity risk premium benchmark `[ASSUMPTION]` |
| **Cost of Equity (`Ke = Rf + β × ERP`)** | **10.70%** | `4.94% + 1.28 × 4.50%` |
| Pre-Tax Marginal Cost of Debt (`Kd`) | **5.75%** | `4.94%` Rf + `~80 bps` A/A2 credit spread (Note 8 Feb 2026 issuance) `[ASSUMPTION]` |
| Marginal Corporate Tax Rate | **23.00%** | 21% US federal + ~2% net state (aligned with FY27E guide "low 20s") `[ASSUMPTION]` |
| **After-Tax Cost of Debt (`Kd × (1 - t)`)** | **4.43%** | `5.75% × (1 - 23.0%)` |
| Cost of Preferred Stock (`Kp`) | **0.00%** | `$0` preferred stock outstanding (FY2026 10-K) |
| Equity Weight (`E / (E + D + P)`) | **83.23%** | `$220,715M / $265,188M` |
| Debt Weight (`D / (E + D + P)`) | **16.77%** | `$44,473M / $265,188M` |
| Preferred Weight (`P / (E + D + P)`) | **0.00%** | `$0M / $265,188M` (Weights sum = `100.00%`) |
| **Weighted Average Cost of Capital (WACC)** | **9.65%** | `83.23% × 10.70% + 16.77% × 4.43%` |

### 2.2 Explicit 5-Year Unlevered Free Cash Flow (UFCF) Projections (`FY2027E–FY2031E`, Base Case `[ASSUMPTION]`)

All explicit UFCF rows link live from our integrated 3-statement model (`Income Statement`, `Cash Flow Statement`, `Balance Sheet`), with **Stock-Based Compensation (`$1.66B–$2.06B/yr`) strictly expensed** inside operating costs (never added back to UFCF) and operating lease rent fully expensed (so ASC 842 lease liabilities are excluded from gross debt to avoid double-counting).

| ($ in millions) | FY2027E | FY2028E | FY2029E | FY2030E | FY2031E | 5-Year Total |
|---|---|---|---|---|---|---|
| **Total Consolidated Revenues** | **$107,154** | **$113,634** | **$120,278** | **$126,661** | **$132,749** | **$600,476** |
| *YoY Revenue Growth (%)* | *4.7%* | *6.0%* | *5.8%* | *5.3%* | *4.8%* | *5.3% CAGR* |
| **Core Pre-Restructuring EBIT (SBC Expensed)** | **$18,480** | **$21,040** | **$23,796** | **$26,274** | **$28,572** | **$118,162** |
| *Core EBIT Margin (%)* | *17.2%* | *18.5%* | *19.8%* | *20.7%* | *21.5%* | *19.7% Avg* |
| Less: Cash Taxes on EBIT (`23.0%`) | ($4,250) | ($4,839) | ($5,473) | ($6,043) | ($6,572) | ($27,177) |
| **NOPAT** | **$14,230** | **$16,201** | **$18,323** | **$20,231** | **$22,000** | **$90,985** |
| Plus: Depreciation & Amortization | $6,001 | $6,250 | $6,495 | $6,713 | $6,903 | $32,361 |
| *Memo: Core EBITDA (SBC Expensed)* | *$24,481* | *$27,290* | *$30,291* | *$32,987* | *$35,475* | *$150,524* |
| Less: Capital Expenditures | ($9,001) | ($9,432) | ($9,502) | ($9,246) | ($8,761) | ($45,942) |
| Plus/(Less): Net Content & Working Capital | ($224) | $39 | $3 | $122 | $82 | $22 |
| **Unlevered Free Cash Flow (UFCF)** | **$11,005** | **$13,058** | **$15,319** | **$17,820** | **$20,224** | **$77,426** |
| *UFCF Margin (%)* | *10.3%* | *11.5%* | *12.7%* | *14.1%* | *15.2%* | *12.9% Avg* |
| Discount Period (EOY Convention) | 1.0 | 2.0 | 3.0 | 4.0 | 5.0 | — |
| Discount Factor (`1 / (1 + 9.65%)^t`) | 0.9120 | 0.8318 | 0.7586 | 0.6918 | 0.6309 | — |
| **Present Value of Explicit UFCF** | **$10,037** | **$10,861** | **$11,620** | **$12,328** | **$12,760** | **$57,607** |

### 2.3 Terminal Value, Enterprise-to-Equity Bridge & TV Concentration Disclosure

Both Perpetuity Growth TV (`g = 2.75%`, strictly `< WACC` and `<= 3.5%`) and Exit Multiple TV (`11.5x` FY31E Core EBITDA, cross-check only) are discounted strictly at **EOY `t = 5.0`**.

| Valuation Bridge Line Item ($M, except per-share) | Perpetuity Growth (Primary, `g = 2.75%`) | Exit Multiple (Cross-Check, `11.5x`) |
|---|---|---|
| PV of Explicit 5-Year UFCF (`FY27E–FY31E`) | $57,607 | $57,607 |
| Undiscounted Terminal Value (`FY31E`) | $301,244 | $407,957 |
| **PV of Terminal Value (`t = 5.0`, `WACC = 9.65%`)** | **$190,070** | **$257,401** |
| **Implied Enterprise Value (EV)** | **$247,677** | **$315,008** |
| *Terminal Value % of Enterprise Value (Diagnostic)* | *76.7%* | *81.7%* |
| *Implied Exit EV/EBITDA / Implied Perpetuity `g`* | *8.5x FY31E EBITDA* | *4.47% Implied `g`* |
| Less: Total Gross Debt (`FY26A` Balance Sheet) | ($44,473) | ($44,473) |
| Less: Preferred Stock | $0 | $0 |
| Less: Noncontrolling Interests (`FY26A` Balance Sheet) | ($7,105) | ($7,105) |
| Plus: Unrestricted Cash & Cash Equivalents (`FY26A`) | $6,679 | $6,679 |
| Plus: Equity-Method & Other Non-Operating Investments (`FY26A`) | $6,266 | $6,266 |
| **Implied Equity Value Attributable to Disney** | **$209,044** | **$276,375** |
| Fully Diluted Shares Outstanding (TSM, M) | 1,734.63 | 1,734.63 |
| **Implied Intrinsic Share Price ($/sh)** | **$120.51** | **$159.33** |
| **Implied Upside / (Downside) vs. $127.24 Close** | **-5.3%** | **+25.2%** |

> **Terminal Value Concentration Disclosure (`76.7%` of EV):** Our Perpetuity DCF produces a Terminal Value equal to **76.7%** of Enterprise Value, modestly above the `50%–70%` mature-company diagnostic benchmark. Rather than artificially tuning WACC or `g` to suppress this informational warning, we retain our fundamental assumptions and highlight the two economic drivers: (1) Disney is in the midst of an extraordinary **$45.9 billion** 5-year CapEx cycle (`FY27E–FY31E`) to double Disney Cruise Line and expand global theme park lands (`$2.5B–$3.2B/yr` above D&A), which depresses near-term explicit UFCF while compounding post-2031 earnings power; and (2) SVOD and efficiency savings back-weight UFCF from `$11.0B` in FY27E to `$20.2B` in FY31E. Note that our Perpetuity TV implies a conservative **8.5x** FY31E Core EBITDA exit multiple — well below Disney's current **11.7x** LTM multiple and our **11.5x** Exit Multiple cross-check (**$159.33/sh**), which underscores why blending Perpetuity DCF (`50%`) with Trading Comps (`50%`) yields a more balanced 12-month target than Perpetuity DCF alone.

### 2.4 Centered 5×5 Live-Formula DCF Sensitivity Matrix (`WACC × Terminal Growth g`)

| WACC \ Terminal `g` | **2.25%** | **2.50%** | **2.75% (Base)** | **3.00%** | **3.25%** |
|---|---|---|---|---|---|
| **8.65%** | $134.98 | $140.29 | $146.06 | $152.34 | $159.20 |
| **9.15%** | $122.98 | $127.46 | $132.28 | $137.50 | $143.17 |
| **9.65% (Base)** | $112.61 | $116.42 | **$120.51** | $124.91 | $129.65 |
| **10.15%** | $103.56 | $106.84 | $110.34 | $114.09 | $118.10 |
| **10.65%** | $95.60 | $98.44 | $101.47 | $104.69 | $108.12 |

*DCF Perpetuity Low / Base / High Range (`±50 bps WACC`, `±25 bps g`): **$106.84 – $120.51 – $137.50**.*

### 2.5 Secondary 5×5 DCF Sensitivity Matrix (`WACC × Terminal Exit EV/EBITDA Multiple`)

| WACC \ Exit Multiple | **9.5x** | **10.5x** | **11.5x (Base)** | **12.5x** | **13.5x** |
|---|---|---|---|---|---|
| **8.65%** | $140.23 | $153.74 | $167.25 | $180.76 | $194.27 |
| **9.15%** | $136.83 | $150.03 | $163.24 | $176.44 | $189.64 |
| **9.65% (Base)** | $133.52 | $146.42 | **$159.33** | $172.23 | $185.13 |
| **10.15%** | $130.30 | $142.91 | $155.52 | $168.14 | $180.75 |
| **10.65%** | $127.16 | $139.49 | $151.82 | $164.15 | $176.48 |

---

## 3. Comparable Company Analysis

We benchmark Disney against **8 actively trading peers** across Streaming (`NFLX`, `SPOT`), Diversified Media & Parks (`CMCSA`, `FUN`), Live Sports Media (`FOXA`, `TKO`), and Ocean Cruise Leisure (`RCL`, `CCL`) as of **November 27, 2026** (Yahoo Finance; `SPOT` converted EUR→USD at `1.0911`; `WBD` excluded due to Oct 2026 delisting).

| Company (Ticker) | Price ($) | Market Cap ($M) | Enterprise Value ($M) | LTM Rev ($M) | Rev Growth | EBITDA Margin | EV / LTM Rev | EV / LTM EBITDA | Forward P/E | FCF Yield |
|---|---|---|---|---|---|---|---|---|---|---|
| Netflix (`NFLX`) | $60.93 | $250,198 | $259,505 | $49,735 | 11.8% | 32.1% | 5.2x | 16.3x | 16.2x | 4.6% |
| Comcast (`CMCSA`) | $26.08 | $92,610 | $172,853 | $123,005 | -6.1% | 27.3% | 1.4x | 5.2x | 7.4x | 18.7% |
| Fox Corp (`FOXA`) | $65.62 | $37,266 | $40,495 | $17,959 | 22.3% | 24.7% | 2.3x | 9.1x | 12.3x | 7.6% |
| Spotify (`SPOT`)* | $620.38 | $127,504 | $120,269 | $20,524 | 16.3% | 14.7% | 5.9x | 39.8x | 36.2x | 2.6% |
| TKO Group (`TKO`) | $193.70 | $36,532 | $46,361 | $5,542 | 21.5% | 32.5% | 8.4x | 25.7x | 44.2x | 2.3% |
| Royal Caribbean (`RCL`) | $315.35 | $84,347 | $106,874 | $19,135 | 8.8% | 37.4% | 5.6x | 14.9x | 15.4x | 4.8% |
| Carnival Corp (`CCL`) | $28.15 | $37,851 | $61,793 | $27,593 | 3.5% | 26.4% | 2.2x | 8.5x | 10.9x | 6.2% |
| Six Flags (`FUN`) | $11.28 | $1,154 | $6,183 | $2,914 | -11.0% | 25.6% | 2.1x | 8.3x | NM | -1.6% |
| **Maximum** | — | — | — | — | **22.3%** | **37.4%** | **8.4x** | **39.8x** | **44.2x** | **18.7%** |
| **75th Percentile** | — | — | — | — | **17.6%** | **32.2%** | **5.7x** | **18.6x** | **26.2x** | **6.6%** |
| **Peer Median** | — | — | — | — | **10.3%** | **26.8%** | **3.7x** | **12.0x** | **15.4x** | **4.7%** |
| **25th Percentile** | — | — | — | — | **1.1%** | **25.4%** | **2.2x** | **8.4x** | **11.6x** | **2.5%** |
| **Minimum** | — | — | — | — | **-11.0%** | **14.7%** | **1.4x** | **5.2x** | **7.4x** | **-1.6%** |
| **Disney (`DIS`, FY26A / FY27E)** | **$127.24** | **$220,715** | **$259,348** | **$102,344** | **8.4%** | **21.6%** | **2.5x** | **11.7x** | **16.0x** | **4.8%** |

*Source: Yahoo Finance (`yfinance`, 2026-11-27); DIS FY2026 10-K & internal draft model. DIS Forward P/E (`16.0x`) uses Base FY2027E Adjusted EPS (`$7.96`).*

**Implied DIS Share Price from Peer EV/EBITDA Multiples (`FY2027E Core EBITDA = $24,481M`):**
- **25th Percentile (`8.43x`):** Implied EV `$206,388M` → Implied Equity `$167,755M` → **`$96.71/sh`** (-24.0%)
- **Peer Median (`12.03x` — Base Comps Valuation):** Implied EV `$294,600M` → Implied Equity `$255,967M` → **`$147.56/sh`** (+16.0%)
- **75th Percentile (`18.63x`):** Implied EV `$455,999M` → Implied Equity `$417,366M` → **`$240.60/sh`** (+89.1%)

Disney currently trades at **11.7x** LTM Core EBITDA (slight discount to the **12.0x** peer median) and **16.0x** our FY2027E Adjusted EPS (modest premium to the **15.4x** peer median). Applying the peer median **12.03x** to FY2027E Core EBITDA (`$24,481M`) implies **$147.56/share**, reflecting Disney's superior Parks/Cruise franchise quality balanced against lower consolidated EBITDA margin (`21.6%` vs. `26.8%` peer median) and linear media exposure.

---

## 4. Sum-of-the-Parts (SOTP) Valuation Cross-Check (`0%` Weight)

To verify whether a conglomerate discount masks hidden asset value, we value Disney's four distinct economic engines on FY2027E segment EBITDA (retaining 100% consolidated ESPN and Asia Theme Parks EBITDA in Enterprise Value while deducting 100% of Noncontrolling Interests of **$7,105 million** in the equity bridge):

| SOTP Component | FY2027E EBITDA ($M) | Low / Base / High Multiple | Low EV ($M) | Base EV ($M) | High EV ($M) | Benchmark Peer Rationale |
|---|---|---|---|---|---|---|
| **Disney Experiences** (Parks, Resorts, Cruise, CP) | $15,439 | 11.0x / **12.5x** / 14.0x | $169,826 | **$192,984** | $216,142 | Premium parks/cruise moat (`RCL 14.9x`, `FUN 8.3x`) |
| **Entertainment SVOD** (Disney+ / Hulu) | $3,981 | 12.0x / **15.0x** / 18.0x | $47,767 | **$59,709** | $71,651 | Scaling 12%→18% margin SVOD (`NFLX 16.3x`) |
| **Entertainment Linear, Content & Fubo** | $2,937 | 4.5x / **5.5x** / 6.5x | $13,217 | **$16,154** | $19,091 | Cord-cutting runoff multiple (`CMCSA 5.2x`) |
| **Sports — ESPN Consolidated (100%)** | $3,521 | 7.5x / **9.0x** / 10.5x | $26,406 | **$31,688** | $36,969 | Live sports & ESPN Unlimited (`FOXA 9.1x`) |
| **Corporate & Unallocated Overhead (Ex-D&A)** | ($1,150) | 10.0x / **9.0x** / 8.0x | ($11,500) | **($10,350)** | ($9,200) | Capitalized shared corporate overhead |
| **Total SOTP Implied Enterprise Value** | **$24,727** | **11.7x Blended** | **$245,716** | **$290,184** | **$334,652** | — |
| Less: Gross Debt (`$44,473M`) + NCI (`$7,105M`) | — | — | ($51,578) | ($51,578) | ($51,578) | FY2026 10-K Balance Sheet |
| Plus: Cash (`$6,679M`) + Investments (`$6,266M`) | — | — | $12,945 | $12,945 | $12,945 | Includes JioStar 37% & Epic Games 10% |
| **SOTP Implied Equity Value ($M)** | — | — | **$207,083** | **$251,551** | **$296,019** | — |
| **SOTP Implied Share Price ($/sh)** | — | — | **$119.38** | **$145.02** | **$170.65** | **+14.0% Base vs. $127.24 Close** |

Notably, **Disney Experiences alone ($193.0 billion Base EV)** accounts for **74.4%** of Disney's entire current Enterprise Value ($259.3B), implying the market values Entertainment SVOD, Studios, Linear, and ESPN collectively at just ~$66B (~6.4x combined EBITDA) — providing solid downside valuation support even though a modest conglomerate discount keeps near-term upside capped without faster FCF conversion.

---

## 5. Valuation Reconciliation, Target Price & Scenario Analysis

| Valuation Methodology | Low ($/sh) | Base ($/sh) | High ($/sh) | Weight (%) | Weighted Base ($/sh) |
|---|---|---|---|---|---|
| **DCF — Perpetuity Growth (`WACC 9.65%, g 2.75%, EOY`)** | $106.84 | **$120.51** | $137.50 | **50%** | **$60.26** |
| **Trading Comps (`FY27E Core EBITDA @ 12.03x Median`)** | $96.71 | **$147.56** | $240.60 | **50%** | **$73.78** |
| DCF — Exit Multiple Cross-Check (`11.5x FY31E EBITDA`) | $142.91 | $159.33 | $176.44 | 0% | $0.00 |
| Sum-of-the-Parts (SOTP) Cross-Check (`11.7x Blended`) | $119.38 | $145.02 | $170.65 | 0% | $0.00 |
| **Blended 12-Month Price Target (Unrounded / Rounded)** | **$101.77** | **$134.04** | **$189.05** | **100%** | **$134.04 → $134.00** |

### Bear / Base / Bull Probability-Weighted Cross-Check `[ASSUMPTION]`

| Scenario | Probability | FY26A–FY31E Rev CAGR | FY31E Core EBITDA Margin | Perpetuity DCF ($/sh) | Comps Median ($/sh) | Blended Value ($/sh) | Weighted Contrib. |
|---|---|---|---|---|---|---|---|
| **Bear Case (`Case = 1`)** | 25% | 2.2% ($114.2B) | 23.0% | $62.65 | $132.55 | **$97.60 ($98)** | $24.40 |
| **Base Case (`Case = 2`)** | 50% | 5.3% ($132.7B) | 26.7% | $120.51 | $147.56 | **$134.04 ($134)** | $67.02 |
| **Bull Case (`Case = 3`)** | 25% | 7.3% ($145.8B) | 29.6% | $174.02 | $161.92 | **$167.97 ($168)** | $41.99 |
| **Probability-Weighted Expected Value** | **100%** | — | — | — | — | — | **$133.41 (+4.9%)** |

Exact `SUMPRODUCT` verification: `0.25 × $97.60 + 0.50 × $134.04 + 0.25 × $167.97 = $133.41`, aligning within 0.4% of our **$134.00** blended 12-month Price Target and confirming **HOLD**.

---

## 6. Key Catalysts & Risks to Target Price

### Upcoming 12-Month Catalysts
1. **December 2026 — Unified Disney+ / Hulu App Launch & *Avengers: Doomsday* Theatrical Release:** Full app unification (including live TV and select sports) tests churn reduction and ad-tier yield while *Avengers: Doomsday* anchors Q1/Q2 FY2027 Content Sales and Consumer Products licensing.
2. **February 2027 — Q1 FY2027 Earnings (First Quarter Under Recast Segments) & Super Bowl LXI:** First reporting period under the new Consumer Products–in–Entertainment structure (`~$5.4B` Q1 SOI guidance) plus Super Bowl LXI on ABC/ESPN driving Q2 Sports advertising surge.
3. **FY2027 — Potential $1.0B Disneyland Paris Tax Valuation Allowance Release:** Disclosed in FY2026 10-K Note 9 as "reasonably possible" in FY2027 (non-cash GAAP EPS boost, though excluded from DCF cash flows).
4. **FY2027–FY2028 — $9.0B Share Repurchase Execution & $3.0B Efficiency Program Tracking:** Retiring ~65–70M shares annually (~4% of diluted float) compounds Adjusted EPS growth toward mid-teens even through the Experiences CapEx peak.

### Upgrade / Downgrade Triggers
- **Upgrade to BUY (`>= +15%`):** Share price pullback below **$116.50** with fundamentals intact, OR SVOD operating margins accelerating past 15% ahead of schedule alongside an inflection in Shanghai/Hong Kong park attendance (supporting PT >= `$146`).
- **Downgrade to SELL (`<= -10%`):** Domestic park attendance declining due to Epic Universe share loss or U.S. recession, cash content spend breaching $28B without offsetting revenue, or linear/ESPN affiliate erosion dragging FY2027E SOI below $20.0B (supporting PT <= `$114`).

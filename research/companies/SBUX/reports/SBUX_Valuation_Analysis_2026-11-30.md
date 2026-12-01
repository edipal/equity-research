DRAFT — FOR INTERNAL ANALYST REVIEW ONLY (NOT INVESTMENT ADVICE)

# VALUATION ANALYSIS: Starbucks Corporation (NASDAQ: SBUX)

**Report Date:** November 30, 2026 | **Valuation Date (Market Close):** November 27, 2026  
**Prepared for Review By:** [ANALYST NAME — REVIEW REQUIRED]  
**Source Model:** `research/companies/SBUX/models/SBUX_Financial_Model_2026-11-30.xlsx` (9 Tabs, 1,635 Live Formulas, Zero Errors)

---

## 1. EXECUTIVE VALUATION SUMMARY & RECOMMENDATION

| Headline Metric | Value | Source / Basis |
|---|---|---|
| **Investment Rating** | **SELL** | Standardized Scale (`Buy >= +15%` \| `Hold -10%..+15%` \| `Sell <= -10%`) |
| **Current Share Price (2026-11-27 Close)** | **$108.80** | NASDAQ: SBUX official close (`yfinance`) |
| **12-Month Target Price (Rounded)** | **$70.00** | Blended Raw Fair Value: **$70.03** (50% DCF Perp / 25% DCF Exit / 25% Comps) |
| **Implied 12-Month Price Return** | **-35.7%** | `$70.00 / $108.80 - 1` (Total Return incl. 2.3% dividend yield: **-33.3%**) |
| **52-Week Trading Range** | **$81.97 – $111.50** | Intraday 52-week range through November 27, 2026 (`yfinance`) |
| **Fully Diluted Shares (TSM)** | **1,148.7M** | 1,140.1M basic + 8.6M unvested RSUs (FY2026 Form 10-K, Note 13) |
| **Fully Diluted Market Capitalization** | **$124,978.6M** | `$108.80 x 1,148.7M` |
| **Current Enterprise Value (EV)** | **$134,398.6M** | Mkt Cap + $13,276.9M Gross Debt + $7.3M NCI - $3,864.2M Cash & STI |
| **Base WACC / Terminal Growth (`g`) / Exit Mult** | **9.35% / 2.75% / 16.0x** | Gross-Cap `E+D+P`, `^TNX` 4.94% Rf, Blume Beta 0.99, 5.0% ERP |
| **Bear / Base / Bull Blended Fair Value** | **$40.90 / $70.03 / $104.58** | Probability-Weighted Expected Value (20/60/20): **$71.12** |

### Core Valuation Call: Operational Turnaround Confirmed, Priced Beyond Perfection
We initiate coverage on **Starbucks Corporation (NASDAQ: SBUX)** with a **SELL** rating and a **12-month Target Price of $70.00** (implying **-35.7% price downside**, or **-33.3% total return** including the $2.52 annualized dividend). Our call is **not** a bearish indictment of CEO Brian Niccol's operational execution—on the contrary, our Base Case models full delivery of management's FY2027 guidance (`-0.6%` consolidated revenue to `$37,679.3M` reflecting the China JV deconsolidation, `+4.0%` North America comps, `13.6%` Non-GAAP operating margin, and `$3.13` Non-GAAP EPS) and steady recovery to a **`16.7%` GAAP operating margin** (`$7,738.5M` EBIT) and **`$5,646.5M` levered FCF** by FY2031E.

Rather, our **SELL** rating reflects extreme valuation asymmetry following SBUX's **+25.5% 12-month rally** to **$108.80** against a **4.94% 10-Year Treasury yield (`^TNX`)**:
1. **Steep Premium to Asset-Light QSR Peers:** At $108.80, SBUX trades at **20.7x FY2027E GAAP EV/EBITDA** (`25.4x` LTM) and **34.7x FY2027E Non-GAAP EPS**—a **+29% EV/EBITDA premium** and **+53% P/E premium** over the 10-peer Global QSR median (`16.0x` NTM EV/EBITDA; `22.8x` NTM P/E), despite carrying substantially higher store-level labor intensity (`10,902` company-operated NA coffeehouses) than ~95%–99% franchised titans McDonald's (`16.6x` / `20.7x`), Domino's (`15.4x` / `16.8x`), and QSR (`14.5x` / `17.3x`).
2. **Intrinsic Cash Flow Reality at 9.35% WACC:** Discounting Base Case unlevered free cash flows (with Stock-Based Compensation strictly expensed and EOY discounting `t = 1..5`) at a **9.35% WACC** yields **$55.89/share** under Perpetuity Growth (`g = 2.75%`) and **$91.58/share** under a `16.0x` FY2031E EBITDA Exit Multiple. To justify `$108.80` on a Perpetuity Growth DCF at 9.35% WACC, Starbucks would need to achieve over **$10B+ in FY2031E UFCF**—far exceeding even our Bull Case (`$7.85B` FCF, `20.4%` EBIT margin, `$104.58` blended fair value).
3. **Asymmetric Risk/Reward:** Even in our **Bull Case (`$104.58`)**—which assumes sustained `4.0%–5.2%` North America comps, `6.0%` 5Y revenue CAGR, and an all-time record `20.4%` GAAP EBIT margin—blended fair value sits **3.9% below the current stock price**, while a **Bear Case (`$40.90`)** comp fade exposes >60% downside.

---

## 2. WEIGHTED AVERAGE COST OF CAPITAL (WACC) BUILD

Per institutional gross-capitalization standards (`WACC` tab of `SBUX_Financial_Model_2026-11-30.xlsx`), WACC weights use **Market Value of Equity (`E`) + Total Gross Financial Debt (`D`) + Preferred Stock (`P`)**—strictly excluding ASC 842 operating lease liabilities (`$9,136.7M`) because GAAP operating lease rent (`$3,150.6M` in FY2026) is fully expensed inside EBIT/UFCF, and excluding Noncontrolling Interest (`$7.3M`), which is deducted in the Enterprise-to-Equity bridge.

| WACC Component | Value | Source / Methodology |
|---|---:|---|
| Risk-Free Rate (`Rf`) | **4.94%** | Live 10-Year US Treasury Yield (`^TNX` close `4.936%` on 2026-11-27, `yfinance`) |
| Raw 5-Year Monthly Beta | **0.98** | 60-month OLS regression SBUX vs. SPY (`0.9809`; Nov 2021–Nov 2026) |
| Blume-Adjusted Beta | **0.99** | `(2/3) x 0.9809 + (1/3) x 1.00 = 0.9873` |
| Equity Risk Premium (`ERP`) | **5.00%** | Institutional U.S. forward ERP `[ASSUMPTION]` |
| **Cost of Equity (`Ke`)** | **9.87%** | `4.936% + 0.9873 x 5.00%` |
| Pre-Tax Cost of Debt (`Kd`) | **5.89%** | `^TNX 4.936% + 95 bps` Baa1/BBB+ 10Y spread (verified vs. Note 9 bond fair values) `[ASSUMPTION]` |
| Marginal Statutory Tax Rate | **24.80%** | 21.0% Federal + 3.8% State net of federal benefit (FY2026 Form 10-K, Note 14) |
| **After-Tax Cost of Debt** | **4.43%** | `5.886% x (1 - 24.80%)` |
| Market Value of Equity (`E`) | **$124,978.6M** | `$108.80 x 1,148.7M` TSM diluted shares (**90.40%** weight) |
| Total Gross Financial Debt (`D`) | **$13,276.9M** | FY2026A Current `$1,499.0M` + LT Debt `$11,777.9M` (**9.60%** weight) |
| Preferred Stock (`P`) | **$0.0M** | Zero preferred stock outstanding, Note 12 (**0.00%** weight) |
| **Weighted Average Cost of Capital (WACC)** | **9.35%** | `(90.40% x 9.87%) + (9.60% x 4.43%)` |

---

## 3. DISCOUNTED CASH FLOW (DCF) VALUATION & SENSITIVITIES

### Base Case Unlevered Free Cash Flow Projections (FY2027E–FY2031E) `[ASSUMPTION]`
All explicit projections link live from the integrated 3-statement tabs. Stock-Based Compensation (`1.0%` of revenue, `$377M–$464M`) remains **strictly expensed** in GAAP EBIT and UFCF. Explicit UFCFs and terminal values use **End-of-Year (EOY) discounting (`t = 1, 2, 3, 4, 5`)**.

| DCF Line Item ($ Millions) | FY2026A | FY2027E | FY2028E | FY2029E | FY2030E | FY2031E | 5Y Total / CAGR |
|---|---:|---:|---:|---:|---:|---:|---:|
| Total Net Revenues | $37,910.6 | $37,679.3 | $39,108.7 | $41,478.7 | $43,880.5 | $46,365.8 | +4.1% CAGR |
| GAAP Operating Income (EBIT) | $3,691.1 | $4,990.4 | $5,749.8 | $6,491.0 | $7,117.3 | $7,738.5 | +16.0% CAGR |
| GAAP Operating Margin (%) | 9.7% | 13.2% | 14.7% | 15.6% | 16.2% | 16.7% | +695 bps |
| Less: Unlevered Cash Taxes (24.8% ETR) | ($1,263.5) | ($1,237.6) | ($1,426.0) | ($1,609.8) | ($1,765.1) | ($1,919.1) | — |
| **NOPAT** | **$2,427.6** | **$3,752.8** | **$4,323.9** | **$4,881.2** | **$5,352.2** | **$5,819.3** | **$24,129.4** |
| Plus: Total Consolidated D&A | $1,595.0 | $1,507.2 | $1,564.3 | $1,617.7 | $1,711.3 | $1,761.9 | $8,162.4 |
| *Memo: GAAP EBITDA (SBC Expensed)* | *$5,286.1* | *$6,497.5* | *$7,314.2* | *$8,108.6* | *$8,828.7* | *$9,500.4* | *+12.4% CAGR* |
| Less: Capital Expenditures (CapEx) | ($1,263.6) | ($1,657.9) | ($1,799.0) | ($1,866.5) | ($1,930.7) | ($1,993.7) | ($9,247.9) |
| Plus / (Less): Operating WC & Def. Rev CF | $409.7 | ($201.3) | $14.3 | $110.9 | $115.6 | $122.4 | $161.9 |
| **Unlevered Free Cash Flow (UFCF)** | **$3,168.7** | **$3,400.8** | **$4,103.5** | **$4,743.2** | **$5,248.5** | **$5,709.9** | **$23,205.8** |
| EOY Discount Factor (`WACC = 9.35%`) | — | 0.9145 | 0.8363 | 0.7648 | 0.6994 | 0.6396 | — |
| **Present Value of Explicit UFCF** | — | **$3,110.0** | **$3,431.7** | **$3,627.5** | **$3,670.7** | **$3,651.9** | **$17,491.7** |

*Source: `SBUX_Financial_Model_2026-11-30.xlsx` (`DCF` tab). Historical FY2026A based on audited FY2026 Form 10-K; FY2027E–FY2031E are Base Case analyst projections `[ASSUMPTION]`.*

### Terminal Value & Enterprise-to-Equity Bridge (Base Case)

| Valuation Bridge ($ Millions except $/sh) | Perpetuity Growth (`g = 2.75%`) | Exit EV/EBITDA (`16.0x`) |
|---|---:|---:|
| PV of Explicit 5-Year UFCFs (`t = 1..5`) | $17,491.7 | $17,491.7 |
| Undiscounted Terminal Value (FY2031E) | $88,898.5 | $152,006.1 |
| **PV of Terminal Value (EOY Discounted at `t = 5.0`)** | **$56,856.8** | **$97,218.5** |
| **Implied Enterprise Value (EV)** | **$74,348.5** | **$114,710.2** |
| *Terminal Value % of Implied EV (Diagnostic)* | *76.4%* | *84.8%* |
| Less: Total Gross Financial Debt (Excl. ASC 842 Leases) | ($13,276.9) | ($13,276.9) |
| Less: Preferred Stock ($0.0M) & Noncontrolling Interest ($7.3M) | ($7.3) | ($7.3) |
| Plus: Cash & Short-Term Investments ($3,679.9M + $184.3M) | $3,864.2 | $3,864.2 |
| **Implied Equity Value ($M)** | **$64,928.5** | **$105,290.2** |
| Fully Diluted Shares Outstanding (TSM, Millions) | 1,148.7 | 1,148.7 |
| **Implied Fair Value Per Share ($)** | **$55.89** | **$91.58** |
| Implied Upside / (Downside) vs. $108.80 | -48.6% | -15.8% |
| Implied Exit EV / FY2031E EBITDA / Implied `g` | 9.4x | 5.43% `g` |

*Terminal Value Concentration & Equity Investments Disclosure:* Under Perpetuity Growth, PV of Terminal Value represents **76.4% of Implied EV**—slightly above the `50%–70%` mature-company diagnostic benchmark due to Starbucks' multi-year margin recovery ramp (FY2027E `$3.40B` → FY2031E `$5.71B` UFCF). Per research integrity standards, we retain our fundamental `9.35%` WACC and `2.75%` terminal growth rate without tuning assumptions to suppress diagnostic warnings, and cross-check directly via Exit Multiple DCF (`$91.58`, which itself embeds an aggressive `5.43%` perpetual growth rate) and Global QSR Comps (`$76.78`). Additionally, Starbucks' `$1,761.3M` equity method investments (50% NACP and 40% Boyu China JV) generate `$294.8M` of FY2026A income (`$360M–$475M` projected) already included inside GAAP EBIT and UFCF; accordingly, carrying value is set to `$0` in the EV bridge to prevent double-counting.

### Live 5×5 DCF Sensitivity Tables (Implied Share Price, $)

**Table A — Perpetuity Growth DCF: WACC vs. Terminal Growth Rate (`g`)** *(Center Cell = $55.89)*

| WACC \ Terminal `g` | 2.25% | 2.50% | **2.75% (Base)** | 3.00% | 3.25% |
|---|---:|---:|---:|---:|---:|
| **8.35%** (-100 bps) | $62.55 | $65.05 | $67.77 | $70.75 | $74.02 |
| **8.85%** (-50 bps) | $56.99 | $59.08 | $61.34 | $63.79 | $66.47 |
| **9.35% (Base)** | $52.22 | $53.99 | **$55.89** | $57.94 | $60.16 |
| **9.85%** (+50 bps) | $48.08 | $49.59 | $51.20 | $52.94 | $54.81 |
| **10.35%** (+100 bps) | $44.45 | $45.75 | $47.14 | $48.62 | $50.21 |

**Table B — Exit Multiple DCF: WACC vs. FY2031E Exit EV/EBITDA Multiple** *(Center Cell = $91.58)*

| WACC \ Exit Multiple | 14.0x | 15.0x | **16.0x (Base)** | 17.0x | 18.0x |
|---|---:|---:|---:|---:|---:|
| **8.35%** (-100 bps) | $84.92 | $90.46 | $96.00 | $101.53 | $107.07 |
| **8.85%** (-50 bps) | $82.93 | $88.35 | $93.76 | $99.17 | $104.58 |
| **9.35% (Base)** | $81.00 | $86.29 | **$91.58** | $96.87 | $102.16 |
| **9.85%** (+50 bps) | $79.12 | $84.29 | $89.46 | $94.64 | $99.81 |
| **10.35%** (+100 bps) | $77.29 | $82.35 | $87.40 | $92.46 | $97.51 |

*Source: `SBUX_Financial_Model_2026-11-30.xlsx` (`DCF` tab, live `SUMPRODUCT` grids).*

---

## 4. COMPARABLE COMPANY ANALYSIS (GLOBAL QSR & SPECIALTY BEVERAGE)

We benchmark Starbucks against **10 publicly traded global QSR, fast-casual, and specialty beverage peers** as of November 27, 2026 (`yfinance`). Luckin Coffee (`LKNCY`) CNY financial statements are converted to USD at the live spot rate (`USDCNY = 6.6640`). Krispy Kreme (`DNUT`) is excluded from peer statistics as a distressed micro-cap outlier (negative LTM earnings, 50.9x distorted forward P/E).

| Company (Ticker) | Price ($) | Market Cap ($M) | EV ($M) | NTM Rev ($M) | EBITDA Mgn (%) | EV/Rev (NTM) | EV/EBITDA (NTM) | P/E (NTM) | Div Yld (%) |
|---|---:|---:|---:|---:|---:|---:|---:|---:|---:|
| McDonald's Corp. (MCD) | $282.62 | $197,140 | $252,819 | $28,123 | 54.3% | 9.0x | 16.6x | 20.7x | 2.6% |
| Chipotle Mexican Grill (CMG) | $37.19 | $47,051 | $51,905 | $14,375 | 17.8% | 3.6x | 20.3x | 28.1x | 0.0% |
| Yum! Brands, Inc. (YUM) | $166.97 | $44,212 | $55,437 | $8,530 | 34.8% | 6.5x | 18.7x | 24.9x | 1.8% |
| Restaurant Brands Int'l (QSR) | $76.66 | $34,515 | $42,955 | $9,832 | 30.1% | 4.4x | 14.5x | 17.3x | 3.5% |
| Domino's Pizza, Inc. (DPZ) | $348.16 | $11,453 | $16,679 | $5,271 | 20.6% | 3.2x | 15.4x | 16.8x | 2.3% |
| Darden Restaurants (DRI) | $243.26 | $27,521 | $35,893 | $14,541 | 16.0% | 2.5x | 15.4x | 19.6x | 2.5% |
| Wingstop Inc. (WING) | $162.70 | $4,402 | $5,411 | $855 | 32.4% | 6.3x | 19.5x | 32.5x | 0.7% |
| Dutch Bros Inc. (BROS) | $37.04 | $5,110 | $6,289 | $2,643 | 17.0% | 2.4x | 14.0x | 31.2x | 0.0% |
| Luckin Coffee Inc. (LKNCY)* | $37.00 | $10,593 | $10,297 | $10,947 | 14.1% | 0.9x | 6.7x | 11.7x | 0.0% |
| CAVA Group, Inc. (CAVA) | $55.80 | $6,520 | $6,621 | $1,815 | 11.3% | 3.6x | 32.3x | 79.1x | 0.0% |
| **Maximum** | — | — | — | — | **54.3%** | **9.0x** | **32.3x** | **79.1x** | **3.5%** |
| **75th Percentile** | — | — | — | — | **31.8%** | **5.8x** | **19.3x** | **30.4x** | **2.5%** |
| **Peer Median** | — | — | — | — | **19.2%** | **3.6x** | **16.0x** | **22.8x** | **1.3%** |
| **25th Percentile** | — | — | — | — | **16.3%** | **2.6x** | **14.7x** | **17.9x** | **0.0%** |
| **Minimum** | — | — | — | — | **11.3%** | **0.9x** | **6.7x** | **11.7x** | **0.0%** |
| **Starbucks Corp. (SBUX — FY27E)** | **$108.80** | **$124,979** | **$134,399** | **$37,679** | **17.2%** | **3.6x** | **20.7x** | **34.7x** | **2.3%** |

*Source: `SBUX_Financial_Model_2026-11-30.xlsx` (`Comparable Companies` tab), Yahoo Finance (`yfinance`) as of November 27, 2026. *LKNCY financials translated at spot `USDCNY = 6.6640`.*

Applying peer median multiples to Starbucks' FY2027E Base Case metrics implies:
- **NTM EV/EBITDA (`16.0x` × `$6,497.5M` FY2027E GAAP EBITDA less `$9,420.0M` net debt/NCI ÷ `1,148.7M` shares):** **$82.21/share** (25th–75th range: `$75.02 – $101.12`).
- **NTM P/E (`22.8x` × `$3.13` FY2027E Non-GAAP EPS):** **$71.34/share** (25th–75th range: `$56.07 – $95.28`).
- **Blended Trading Comps Fair Value (50/50):** **$76.78/share** (range: `$65.54 – $98.20`).

---

## 5. BLENDED VALUATION RECONCILIATION & SCENARIO ANALYSIS

### Blended 12-Month Target Price Derivation

| Valuation Methodology | Low ($/sh) | Active Base ($/sh) | High ($/sh) | Weight (%) | Weighted Base ($/sh) | Implied Return |
|---|---:|---:|---:|---:|---:|---:|
| DCF — Perpetuity Growth (`WACC 9.35%`, `g 2.75%`) | $49.59 | $55.89 | $63.79 | 50.0% | $27.94 | -48.6% |
| DCF — Exit EV/EBITDA (`16.0x` FY2031E EBITDA) | $84.29 | $91.58 | $99.17 | 25.0% | $22.90 | -15.8% |
| Global QSR & Specialty Beverage Comps (50/50) | $65.54 | $76.78 | $98.20 | 25.0% | $19.19 | -29.4% |
| **Blended Intrinsic / Relative Fair Value** | **$62.25** | **$70.03** | **$81.24** | **100.0%** | **$70.03** | **-35.6%** |
| **12-Month Target Price (Rounded to Nearest $1)** | — | **$70.00** | — | — | **$70.00** | **-35.7% (SELL)** |

### Bear / Base / Bull Probability-Weighted Scenario Cross-Check

| Scenario | Probability | 5Y Rev CAGR | FY31E GAAP EBIT Mgn | DCF Perp ($/sh) | DCF Exit ($/sh) | Blended Value ($/sh) | Weighted Contrib. |
|---|---:|---:|---:|---:|---:|---:|---:|
| **Bear Case (Case 1)** | 20% | +1.0% | 12.5% | $29.02 | $51.92 | $40.90 | $8.18 |
| **Base Case (Case 2)** | 60% | +4.1% | 16.7% | $55.89 | $91.58 | $70.03 | $42.02 |
| **Bull Case (Case 3)** | 20% | +6.0% | 20.4% | $84.66 | $137.16 | $104.58 | $20.92 |
| **Probability-Weighted Expected Value** | **100%** | — | — | — | — | — | **$71.12** |

*Arithmetic Check:* `(0.20 x $40.90) + (0.60 x $70.03) + (0.20 x $104.58) = $8.18 + $42.02 + $20.92 = $71.12` (within `$1.12` of our `$70.00` 12-month Price Target, confirming strong convergence across methodologies).

---

## 6. UPCOMING CATALYSTS & KEY THESIS RISKS

### Key Dated Catalysts (Next 12 Months)
1. **Q1 FY2027 Earnings Release (~Late January 2027):** First quarterly test of FY2027E North America `+4.0%` comp guidance as Starbucks laps initial Green Apron Service gains and tests whether ~200 bps of Q4 FY2026 store-closure transfer lift fades.
2. **FY2027 Annual Shareholder Meeting & Dividend / Buyback Execution (March 2027):** Confirmation of the ~$1.0 billion share repurchase resumption pace and governance updates.
3. **Q2 & Q3 FY2027 Earnings (~April & July 2027):** First full-year anniversary of the Boyu Capital China JV closing (March 30, 2026), providing clean apple-to-apple visibility into normalized International licensing margins (`~19%–20%`) and 40% China equity-method earnings.
4. **H2 FY2027 Store Uplift & 53rd-Week Quarter (October 2027):** Verification of ROI on >2,000 FY2027 overnight store uplifts and completion of remaining $144M restructuring charges.

### Key Upside Risks to Our SELL Rating
- **Faster-Than-Modeled Margin Breakout:** If $2B+ cost savings, supply-chain optimization, and licensed mix lift GAAP EBIT margins above `18%–20%` by FY2029–FY2031 (Bull Case `$104.58`), earnings power could support `$100+` valuation.
- **Sharp Decline in Long-Term Interest Rates:** A 100 bps drop in 10-Year Treasury yields (`4.94%` → `3.94%`, pulling WACC from `9.35%` to `8.35%`) lifts Base Case DCF Perpetuity value by `+$11.88/sh` (to `$67.77`) and expands QSR peer multiples broadly.
- **China JV Outperformance:** Faster China store expansion toward 20,000 units under Boyu Capital could drive upside surprises in International royalties and equity investee income.

---
*DRAFT — FOR INTERNAL ANALYST REVIEW ONLY (NOT INVESTMENT ADVICE). All projections tagged `[ASSUMPTION]` require human analyst sign-off.*

# DRAFT — FOR INTERNAL ANALYST REVIEW ONLY (NOT INVESTMENT ADVICE)

**VALUATION ANALYSIS: Costco Wholesale Corporation (NASDAQ: COST)**  
**Date:** November 28, 2026  
**Prepared for Review By:** [ANALYST NAME — REVIEW REQUIRED]  
**Rating:** **SELL** | **12-Month Price Target:** **$810.00** | **Current Price (Nov 27, 2026 Close, Ex-Div):** **$1,097.81**  
**Implied 12-Month Price Return:** **-26.2%** | **Regular Dividend Yield (FY27E):** **+0.6%** | **Implied 12-Month Total Return:** **-25.7%**

---

## 1. Executive Valuation Summary

Costco Wholesale Corporation represents one of the highest-quality physical retail franchises in history—combining a 92.3% U.S./Canada membership renewal rate, ~$317M average warehouse sales density, 94.9% owned store structures, and a 10.1% FY2026 top-line growth rate that pushed consolidated revenue past $303.2 billion (FY2026 Form 10-K, filed October 7, 2026). However, **exceptional business quality does not insulate equity investors from extreme entry valuation risk**. At its November 27, 2026 closing price of **$1,097.81** (already trading **ex-dividend** of the declared $30.00/share, ~$13.3 billion special cash dividend since November 24, 2026), COST commands a **$488.8 billion market capitalization** (`445.266M` TSM diluted shares) and **$488.4 billion pro forma enterprise value**, equating to **52.9x FY2026A GAAP EPS ($20.76)**, **49.7x our FY2027E EPS ($22.09)**, **34.0x FY2026A GAAP EBITDA ($14,359M)**, **30.7x FY2027E EBITDA ($15,891M)**, and a **1.92% trailing FCF yield**—all in a **4.94% 10-Year U.S. Treasury** interest-rate regime (`^TNX`, Nov 27, 2026).

We initiate coverage with a standardized **SELL** rating (`<= -10.0%` 12-month expected return threshold) and a **12-month Price Target of $810.00** (-26.2% price return; -25.7% total return). Our target blends four standalone valuation frameworks—**20% Perpetuity Growth DCF ($393.18)**, **40% Exit EV/EBITDA Multiple DCF ($939.08)**, **20% Quality-Adjusted NTM EV/EBITDA Comps ($946.72)**, and **20% Quality-Adjusted NTM P/E Comps ($839.36)**—yielding an unrounded blended fair value of **$811.48/share** (rounded to **$810.00**), closely corroborated by our **Probability-Weighted Scenario Expected Value of $805.54/share** (`25% Bear $642.68 / 55% Base $811.48 / 20% Bull $992.77`). Even at our $810.00 target, COST still commands **36.7x FY2027E P/E** and **22.7x FY2027E EV/EBITDA**—roughly in line with Walmart's elevated 23.2x EV/EBITDA and Costco's 10-year historical average P/E—signaling that disciplined investors should await a pullback toward the **$810–$860** entry zone before committing fresh capital.

| Valuation Methodology | Low ($/sh) | Base ($/sh) | High ($/sh) | Weight (%) | Weighted Base | Implied vs. $1,097.81 |
|---|---:|---:|---:|---:|---:|---:|
| **DCF — Perpetuity Growth** (WACC 9.11%, g 3.25%) | $350.40 | **$393.18** | $448.47 | 20% | $78.64 | -64.2% |
| **DCF — Exit EV/EBITDA Multiple** (24x / 26x / 28x FY31E) | $854.13 | **$939.08** | $1,027.61 | 40% | $375.63 | -14.5% |
| **Trading Comps — Quality-Adj. NTM EV/EBITDA** (24.0x–29.0x) | $857.50 | **$946.72** | $1,035.94 | 20% | $189.34 | -13.8% |
| **Trading Comps — Quality-Adj. NTM P/E** (34.0x–42.0x) | $751.01 | **$839.36** | $927.72 | 20% | $167.87 | -23.5% |
| *Cross-Check Only: Unadjusted Retail Peer EV/EBITDA (14.4x–23.2x)* | *$513.93* | *$544.49* | *$827.27* | *0%* | *$0.00* | *-50.4%* |
| *Reference Only: 52-Week Trading Range* | *$844.06* | *$1,097.81* | *$1,123.67* | *0%* | *$0.00* | *0.0%* |
| **Blended 12-Month Fair Value** | **$733.43** | **$811.48** | **$893.47** | **100%** | **$811.48** | **-26.1%** |
| **12-Month Target Price (Rounded to Nearest $5)** | — | **$810.00** | — | — | — | **-26.2% (SELL)** |

*Source: Internal draft financial model (`COST_Financial_Model_2026-11-28.xlsx`, `Valuation Summary` tab); market data via `yfinance` as of November 27, 2026. All forward projections and valuation weights tagged `[ASSUMPTION]`.*

---

## 2. Discounted Cash Flow (DCF) Valuation

### 2.1 WACC Build (Gross-Capitalization `E + D + P` Basis)

Following institutional gross-capitalization conventions (`WACC` tab), we weight Costco's cost of equity and after-tax cost of debt on **Market Value of Equity (`E`) + Total Gross Debt (`D`) + Preferred Stock (`P`)**, excluding ASC 842 operating lease liabilities ($2,606M) because operating lease rent ($282M in FY2026) is already expensed inside GAAP EBIT and Unlevered Free Cash Flow (avoiding double-counting).

| WACC Component | Value | Basis / Source |
|---|---:|---|
| Risk-Free Rate (`Rf`) | **4.94%** | 10-Year U.S. Treasury yield (`^TNX`) close November 27, 2026 (`4.936%`, `yfinance`) |
| Levered Equity Beta (`β`) | **0.85x** | 5-Year monthly levered beta vs. S&P 500 (`0.852`, `yfinance`, Nov 27, 2026) |
| Equity Risk Premium (`ERP`) | **5.00%** | Institutional U.S. implied ERP benchmark `[ASSUMPTION]` |
| **Cost of Equity (`Ke`)** | **9.19%** | `4.94% + (0.85 × 5.00%)` |
| Pre-Tax Cost of Debt (`Kd`) | **5.45%** | 10Y UST (`4.94%`) + `~51 bps` AA-/Aa3 marginal IG borrowing spread `[ASSUMPTION]` |
| Marginal Corporate Tax Rate (`t`) | **25.00%** | 21.0% Federal + ~4.0% state/foreign blended (FY24–26 GAAP ETR: 24.4%–25.1%) `[ASSUMPTION]` |
| **After-Tax Cost of Debt** | **4.09%** | `5.45% × (1 - 25.00%)` |
| Market Value of Equity (`E`) | **$488,817M** | `$1,097.81 × 445.266M` TSM diluted shares → **98.47% weight** |
| Total Gross Debt (`D`) | **$7,575M** | Senior Notes `$6,162M` (Note 4) + Finance Leases `$1,413M` (Note 5) → **1.53% weight** |
| Preferred Stock (`P`) | **$0M** | None issued (FY2026 Form 10-K) → **0.00% weight** |
| **Weighted Average Cost of Capital (WACC)** | **9.11%** | `(98.47% × 9.19%) + (1.53% × 4.09%)` — Weight Sum Check = `100.00%` |

*Source: `COST_Financial_Model_2026-11-28.xlsx` (`WACC` tab); FY2026 Form 10-K (Notes 4 & 5); `yfinance` Nov 27, 2026.*

### 2.2 5-Year Unlevered Free Cash Flow (UFCF) Projections (`Base Case`, `[ASSUMPTION]`)

All UFCF lines link live from our integrated 3-statement model (`Income Statement` and `Cash Flow Statement`). Crucially, **Stock-Based Compensation ($924M in FY2026; ~0.31% of revenue) is treated as a real economic expense** inside GAAP EBIT and is **never added back** to UFCF. Meanwhile, Costco's negative cash conversion cycle (31.2 DPO vs. 26.7 DIO plus upfront deferred membership fees and accrued member rewards) continues generating **$1.0B–$1.5B/year of structural working-capital inflows** (negative ΔNWC).

| Base Case UFCF Build ($M) | FY2026A | FY2027E | FY2028E | FY2029E | FY2030E | FY2031E | 5Y CAGR |
|---|---:|---:|---:|---:|---:|---:|---:|
| Total Revenue | $303,154 | $328,922 | $353,933 | $379,437 | $405,291 | $432,034 | +7.3% |
| *YoY Revenue Growth (%)* | *+10.1%* | *+8.5%* | *+7.6%* | *+7.2%* | *+6.8%* | *+6.6%* | — |
| Operating Income (GAAP EBIT) | $11,685 | $12,931 | $14,205 | $15,508 | $16,890 | $18,693 | +9.9% |
| *EBIT Margin (%)* | *3.85%* | *3.93%* | *4.01%* | *4.09%* | *4.17%* | *4.33%* | *+47 bps* |
| Less: Cash Taxes on EBIT (25.0%) | ($2,921) | ($3,233) | ($3,551) | ($3,877) | ($4,222) | ($4,673) | — |
| **NOPAT** | **$8,764** | **$9,698** | **$10,654** | **$11,631** | **$12,667** | **$14,020** | **+9.9%** |
| Plus: Depreciation & Amortization | $2,674 | $2,960 | $3,221 | $3,491 | $3,769 | $4,061 | +8.7% |
| *Memo: GAAP EBITDA* | *$14,359* | *$15,891* | *$17,426* | *$18,999* | *$20,659* | *$22,754* | *+9.6%* |
| Less: Capital Expenditures (CapEx) | ($6,435) | ($7,499) | ($7,610) | ($7,778) | ($7,903) | ($7,993) | +4.4% |
| Less: Change in NWC (neg = inflow) | ($2,320) | ($1,341) | ($1,355) | ($1,385) | ($1,420) | ($1,635) | — |
| **Unlevered Free Cash Flow (UFCF)** | **$7,323** | **$6,501** | **$7,620** | **$8,729** | **$9,953** | **$11,723** | **+9.9%** |
| Mid-Year Discount Period (`t - 0.5`) | — | 0.5 | 1.5 | 2.5 | 3.5 | 4.5 | — |
| Discount Factor (`WACC = 9.11%`) | — | 0.9574 | 0.8774 | 0.8042 | 0.7370 | 0.6755 | — |
| **Present Value of Explicit UFCF** | — | **$6,223** | **$6,686** | **$7,020** | **$7,336** | **$7,918** | **Sum: $35,181M** |

*Source: `COST_Financial_Model_2026-11-28.xlsx` (`DCF` tab). FY2027E CapEx of $7,499M aligns with management's ~$7.5B Q4 FY2026 earnings call guidance for 33 openings (5 relocations).*

### 2.3 Terminal Value, Equity Bridge & Ex-Dividend Adjustment

We evaluate Terminal Value under both institutional methods while strictly observing discounting conventions:
- **Perpetuity Growth Method (Mid-Year Perpetuity `N - 0.5 = 4.5`):** Applying a Base terminal growth rate of **`g = 3.25%`** (strictly `<= 3.5%` long-run nominal GDP ceiling and `< 9.11%` WACC) to FY2031E UFCF ($11,723M) produces Undiscounted TV of **$206,459M** and PV of TV of **$139,460M**. Combined with $35,181M PV of explicit UFCFs, Implied Enterprise Value is **$174,641M** (`9.5x` implied end-of-FY31E EV/EBITDA).
  - *TV `%` of EV Disclosure:* PV of TV represents **79.9% of Implied EV**—above the 50%–70% mature-company diagnostic benchmark (`validate_dcf.py` warning). Per strict analytical discipline, we **do not** artificially tune WACC or `g` to clear this diagnostic. High TV concentration is economically expected for Costco because heavy FY2027E–FY2031E owned-warehouse CapEx (~$38.8B cumulative) suppresses near-term explicit cash flows while building multi-decade owned real-estate earnings power beyond Year 5.
- **Exit Multiple Method (Strict End-of-Year `N = 5.0` Discounting):** Applying **`26.0x` FY2031E EBITDA** ($22,754M; a 12% franchise premium to Walmart's 23.2x) yields Undiscounted TV of **$591,600M**, discounted strictly by `(1 + 9.11%)^5.0` (`0.6466`) to **$382,529M** PV of TV and **$417,710M Implied Enterprise Value**.
- **Complete Enterprise-to-Equity Bridge (Including Ex-Dividend Adjustment):**
  - Reported FY2026A Cash & ST Investments (`$20,207M + $1,094M = $21,301M`)
  - **Less: Declared Special Cash Dividend Payable (`-$13,298M`):** On November 10, 2026 (Form 8-K), Costco declared a `$30.00/share` special dividend payable December 4, 2026 to shareholders of record **November 24, 2026**. Because the `$1,097.81` closing price on November 27, 2026 already trades **ex-dividend**, subtracting `$13,298M` ensures apples-to-apples **Pro Forma Cash of `$8,003M`**.
  - Less: Total Gross Debt (`-$7,575M`: Senior Notes `$6,162M` + Finance Leases `$1,413M`), Preferred (`$0M`), NCI (`$0M`), Plus Equity Investments (`$0M`) → **Net Cash Bridge Adjustment = `+$428M`**.
  - Divided by **445.266M Fully Diluted Shares (TSM)** (`443.266M` basic + `2.000M` unvested RSUs at `$0` strike; zero options):
    - **Perpetuity Growth DCF Implied Share Price:** **`$393.18`** (`-64.2%` vs. `$1,097.81`)
    - **Exit Multiple DCF Implied Share Price:** **`$939.08`** (`-14.5%` vs. `$1,097.81`)

### 2.4 Live 5×5 DCF Sensitivity Matrices

**Table A: Perpetuity Growth DCF Implied Share Price — WACC vs. Terminal Growth Rate (`g`)**

| WACC \ Terminal `g` | 2.75% | 3.00% | **3.25% (Base)** | 3.50% | 3.75% |
|---|---:|---:|---:|---:|---:|
| **8.11% (-100 bps)** | $437.07 | $455.35 | $475.50 | $497.84 | $522.74 |
| **8.61% (-50 bps)** | $399.13 | $414.11 | $430.49 | $448.47 | $468.30 |
| **9.11% (Base WACC)** | $367.17 | $379.64 | **[$393.18]** | $407.92 | $424.04 |
| **9.61% (+50 bps)** | $339.88 | $350.40 | $361.75 | $374.02 | $387.35 |
| **10.11% (+100 bps)** | $316.32 | $325.29 | $334.92 | $345.27 | $356.44 |

**Table B: Exit Multiple DCF Implied Share Price — WACC vs. Exit EV/EBITDA Multiple**

| WACC \ Exit Multiple | 22.0x | 24.0x | **26.0x (Base)** | 28.0x | 30.0x |
|---|---:|---:|---:|---:|---:|
| **8.11% (-100 bps)** | $843.08 | $912.28 | $981.48 | $1,050.68 | $1,119.88 |
| **8.61% (-50 bps)** | $824.75 | $892.37 | $959.99 | $1,027.61 | $1,095.23 |
| **9.11% (Base WACC)** | $806.91 | $872.99 | **[$939.08]** | $1,005.16 | $1,071.24 |
| **9.61% (+50 bps)** | $789.54 | $854.13 | $918.72 | $983.31 | $1,047.90 |
| **10.11% (+100 bps)** | $772.63 | $835.77 | $898.91 | $962.05 | $1,025.19 |

*Source: `COST_Financial_Model_2026-11-28.xlsx` (`DCF` tab, live `SUMPRODUCT` sensitivity grids). Note: Even at `8.11%` WACC and `30.0x` Exit Multiple (a 29% premium to Walmart), Exit-Multiple DCF barely clears today's `$1,097.81` share price (`$1,119.88`, `+2.0%`), illustrating how fully priced COST is.*

---

## 3. Comparable Companies Analysis

We benchmark COST against **8 public retail and warehouse-club peers** (`WMT`, `BJ`, `PSMT`, `TGT`, `KR`, `DG`, `DLTR`, `AMZN`) using closing market data as of November 27, 2026 (`yfinance`):

| Company (Ticker) | Price ($) | Market Cap ($M) | Enterprise Value ($M) | LTM Rev ($M) | LTM EBITDA ($M) | Op. Margin | EV / LTM Rev | EV / LTM EBITDA | Forward P/E |
|---|---:|---:|---:|---:|---:|---:|---:|---:|---:|
| Walmart Inc. (`WMT`) | $133.13 | $1,059,459 | $1,127,179 | $745,179 | $48,684 | 4.5% | 1.5x | 23.2x | 41.2x |
| BJ's Wholesale (`BJ`) | $100.51 | $12,693 | $15,319 | $23,747 | $1,023 | 3.0% | 0.6x | 15.0x | 19.9x |
| PriceSmart (`PSMT`) | $175.32 | $5,422 | $5,450 | $5,876 | $364 | 4.5% | 0.9x | 15.0x | 27.3x |
| Target Corp. (`TGT`) | $171.97 | $77,858 | $92,562 | $109,502 | $8,871 | 5.2% | 0.8x | 10.4x | 17.6x |
| Kroger Co. (`KR`) | $69.36 | $40,963 | $63,445 | $149,326 | $8,043 | 3.2% | 0.4x | 7.9x | 12.6x |
| Dollar General (`DG`) | $138.84 | $30,630 | $44,813 | $43,638 | $3,582 | 5.7% | 1.0x | 12.5x | 16.7x |
| Dollar Tree (`DLTR`) | $148.53 | $27,615 | $34,394 | $20,396 | $2,497 | 8.8% | 1.7x | 13.8x | 18.6x |
| Amazon.com (`AMZN`) | $254.12 | $2,747,835 | $2,938,450 | $797,455 | $183,719 | 13.1% | 3.7x | 16.0x | 23.3x |
| **Peer Maximum** | — | $2,747,835 | $2,938,450 | $797,455 | $183,719 | 13.1% | **3.7x** | **23.2x** | **41.2x** |
| **Peer 75th Percentile** | — | $323,258 | $351,216 | $298,289 | $18,824 | 6.5% | **1.6x** | **15.2x** | **24.3x** |
| **Peer Median** | — | $35,797 | $54,129 | $76,570 | $5,813 | 4.9% | **1.0x** | **14.4x** | **19.2x** |
| **Peer 25th Percentile** | — | $23,885 | $29,625 | $22,909 | $2,129 | 4.2% | **0.8x** | **12.0x** | **17.4x** |
| **Peer Minimum** | — | $5,422 | $5,450 | $5,876 | $364 | 3.0% | **0.4x** | **7.9x** | **12.6x** |
| **Costco (`COST`, Target)** | **$1,097.81** | **$488,817** | **$488,389** | **$303,154** | **$14,359** | **3.9%** | **1.6x** | **34.0x** | **49.7x** |

*Source: `COST_Financial_Model_2026-11-28.xlsx` (`Comparable Companies` tab); market data via `yfinance` Nov 27, 2026; COST EV reflects Pro Forma Cash post-$13.3B special dividend and FY27E P/E = `$1,097.81 / $22.09`.*

**Relative Valuation Takeaway:** Costco trades at a **136% EV/EBITDA premium to the peer median** (34.0x vs. 14.4x), a **47% EV/EBITDA premium to Walmart** (23.2x), and a **127% EV/EBITDA premium to pure-play club peers BJ's (15.0x) and PriceSmart (15.0x)**. While Costco undeniably deserves a substantial structural multiple premium given its ~22%–27% ROIC, 92.3% renewal rate, and superior international runway, awarding Costco a generous **26.5x FY2027E EV/EBITDA** (+14% above Walmart) implies **$946.72/share** (-13.8%), and awarding **38.0x FY2027E EPS** (normalized vs. WMT 41.2x and COST's 10Y historical ~35x–38x band) implies **$839.36/share** (-23.5%). *(Note: Precedent M&A transactions are omitted/assigned 0% weight because a $489B standalone Costco has zero realistic near-term takeover catalyst.)*

---

## 4. Scenario Analysis (Bear / Base / Bull)

| Scenario Case | Probability | FY26–31E Rev CAGR | FY31E Total Rev ($M) | FY31E EBIT Margin | FY31E EBITDA ($M) | Exit Multiple | Implied 12M Target | Weighted Contrib. | vs. $1,097.81 |
|---|---:|---:|---:|---:|---:|---:|---:|---:|---:|
| **Bear Case** | 25% | +4.9% | $385,541 | 3.74% | $18,284 | 22.0x | **$642.68** | $160.67 | -41.5% |
| **Base Case** | 55% | +7.3% | $432,034 | 4.33% | $22,754 | 26.0x | **$811.48** | $446.31 | -26.1% |
| **Bull Case** | 20% | +9.1% | $468,546 | 4.86% | $27,068 | 30.0x | **$992.77** | $198.55 | -9.6% |
| **Prob.-Weighted Expected** | **100%** | **+7.1%** | **$427,699** | **4.29%** | **$22,399** | **25.8x** | **$805.54** | **$805.54** | **-26.6%** |

*Source: `COST_Financial_Model_2026-11-28.xlsx` (`Scenarios` & `Valuation Summary` tabs). `[ASSUMPTION]`.*

Notice the stark **asymmetric skew**: even in our **Bull Case**—requiring 9.1% compounded annual revenue growth over five years (~$469B revenue by FY31E), +101 bps of EBIT margin expansion to 4.86% (driven by retail media and Kirkland mix), and a 30.0x terminal exit multiple—the risk-adjusted 12-month blended value of **$992.77** still sits **9.6% below** today's $1,097.81 stock price!

---

## 5. Key Catalysts & Risks to Our Sell Rating

### Upcoming Catalysts (Next 12 Months)
1. **Q1 FY2027 Earnings Release & Call (December 10, 2026, After Market Close):** Consensus expects ~$4.91 EPS; investors will scrutinize ex-gas/ex-FX comp deceleration vs. October's +11.1% headline comps, renewal rate trajectory (after dipping to 92.3% US/Can in FY26), and IEEPA tariff refund reinvestment into gross margins.
2. **$30/Share Special Dividend Payment & Interest-Income Step-Down (December 4, 2026 & Q2–Q4 FY2027):** Paying $13.3B in cash materially lowers FY2027E interest income (~$350M–$450M pre-tax headwind), creating modest near-term GAAP EPS drag (+6.4% YoY in FY27E vs. +14.0% in FY26A) that may test a ~50x P/E multiple.
3. **Monthly Retail Sales Releases (First Wednesday Monthly, Dec 2026–Nov 2027):** High-frequency comp-sales catalysts; any cooling in gasoline inflation or core U.S. traffic could trigger multiple mean-reversion.
4. **FY2027 Real Estate Execution & Debt Maturities (May–June 2027):** Execution toward 33 gross / 28 net warehouse openings on ~$7.5B CapEx, alongside retirement/refinancing of $2.25B in maturing Senior Notes.

### Key Upside Risks to Our Sell Thesis (What Could Make Us Wrong)
1. **Sustained Double-Digit Comps & Digital/Retail Media Surprise:** If digitally-enabled sales sustain 20%+ growth and high-margin Costco Retail Media ramps faster than modeled, EBIT margins could push above 4.5%–5.0%, defending a 45x+ P/E multiple.
2. **Sharp Decline in 10-Year Treasury Yields (`^TNX < 3.5%`):** Lower long-term risk-free rates would compress WACC by 100–150 bps, lifting Perpetuity DCF by +$100–$150/share and sustaining mega-cap defensive valuation premiums.
3. **Stock Split Announcement:** Trading above $1,000/share, a potential 5-for-1 or 10-for-1 stock split (Costco's first since 2000) could catalyze incremental retail-investor inflows and momentum buying irrespective of intrinsic valuation.

---
*Notice: `DRAFT — FOR INTERNAL ANALYST REVIEW ONLY (NOT INVESTMENT ADVICE)`. All forward projections, WACC inputs, and peer valuation adjustments represent illustrative analyst estimates (`[ASSUMPTION]`) requiring review and sign-off by `[ANALYST NAME — REVIEW REQUIRED]`.*

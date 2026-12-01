# DRAFT — FOR INTERNAL ANALYST REVIEW ONLY (NOT INVESTMENT ADVICE)

# Blackstone Inc. (NYSE: BX) — Institutional Valuation Analysis (Task 3)

| Valuation Metric | Value | Basis / Source |
|---|---|---|
| **Valuation / Report Date** | **November 30, 2026** | Latest NYSE Market Close: **November 27, 2026** |
| **Current Share Price (`NYSE: BX`)** | **$121.96** | `yfinance` closing price (`2026-11-27`) |
| **52-Week Trading Range** | **$101.73 – $165.14** | `yfinance` intraday 52W range (`2025-11-27` to `2026-11-27`) |
| **Total Economic Diluted Shares** | **1,243.4M** | Q3 2026 DE Shares (`799.7M` Participating Common + `443.7M` Holdings Units) |
| **Total Economic Market Cap** | **$151.6B** (`$151,646M`) | `$121.96 × 1,243.405M` DE Shares |
| **12-Month Target Price (Rounded)** | **$128** (`$128.16` exact) | Blended: `40%` Equity DCF (`$119.12`) / `35%` SOTP (`$135.66`) / `25%` Comps (`$132.11`) |
| **Implied 12-Month Price Return** | **+5.0%** | `($128 / $121.96) - 1` |
| **Forward FY2027E Dividend Yield** | **4.8%** (`$5.89/sh`) | Variable dividend (`~85%` common DE payout) |
| **Expected 12-Month Total Return** | **+9.8%** | `+5.0%` price upside `+ 4.8%` forward dividend yield |
| **Standardized Investment Rating** | **HOLD** | Scale: `BUY >= +15%`, `HOLD -10% to +15%`, `SELL <= -10%` |
| **WACC (Equity-Level Cost of Equity `Ke`)** | **11.44%** | `Rf 4.94% (^TNX)` + `Adj. Beta 1.30 × ERP 5.00%` |
| **Terminal Growth Rate (`g`)** | **4.5%** | Secular private-markets compounding (`3.5%` Bear / `4.5%` Base / `5.0%` Bull) |
| **Scenario Values (Bear / Base / Bull)** | **$75** / **$128** / **$206** | Prob-Weighted (`20% / 60% / 20%`): **$133** (`+9.1%`) |
| **Prepared for Review By** | `[ANALYST NAME — REVIEW REQUIRED]` | Linked 100% live to `BX_Financial_Model_2026-11-30.xlsx` |

---

## 1. Alternative Asset Manager Valuation Framework (Methodological Rigor)

Standard corporate industrial valuation tools (`EV/EBITDA` and unlevered FCF discounted at industrial WACC) systematically break down when applied to alternative asset managers like Blackstone Inc. (`NYSE: BX`). Our institutional valuation architecture enforces **four non-negotiable domain principles**:

1. **Strict Separation of Consolidated Fund VIEs:** Under GAAP (`ASC 810`), Blackstone consolidates certain managed investment funds (`$5.80B` of fund assets and `$443M` of non-recourse fund borrowings at Q3 2026; Q3'26 PR p. 31), inflating GAAP Investments (`$33.85B`) and Loans Payable (`$13.40B`). We strictly **exclude** consolidated fund VIE debt and assets, anchoring our balance sheet valuation on Blackstone's **Deconsolidated Corporate Balance Sheet** (`$3,038M` Cash + `$10,155M` Corporate Treasury & Other Investments + `$3,061M` GP/Fund Co-Investments + `75%` After-Tax Net Accrued Performance Revenues [`$5,447M` on `$7,263M` pre-tax NAPR] − `$13,076M` Corporate Senior Notes at Par = **`+$8,625M` or `+$6.94/DE share`**). *(Note: Blackstone's November 2, 2026 issuance of `$1.1B` Senior Notes adds `+$1.1B` cash and `+$1.1B` debt — net neutral to Deconsolidated Net Balance Sheet Value.)*
2. **Total Economic Share Count Consistency (`1,243.4M` DE Shares):** We never mix GAAP Class A Common Shares (`760.1M` issued / `799.7M` participating) with consolidated firmwide FRE or DE. Every per-share earnings metric, market capitalization (`$151.6B`), DCF value, SOTP value, and peer multiple uses Blackstone's **Total Distributable Earnings Shares Outstanding (`1,243.405M` as of Q3 2026)**, which treats exchangeable Blackstone Holdings Partnership Units (`443.7M`) on a fully diluted 1:1 parity basis.
3. **Strict Expensing of Equity-Based Compensation (`SBC`):** Management's headline FRE (`$6,439M` LTM) and Headline DE (`$7,703M` LTM) add back `$1,603M` of Equity-Based Compensation (`20.8%` of headline DE). In reality, SBC is a recurring economic claim on shareholder cash flows that has grown at a `25%+` CAGR since FY2021 (`$637M` → `$1,603M` LTM). Our primary Equity-Level DCF **strictly deducts after-tax SBC** from Distributable Earnings so we never overstate intrinsic value.
4. **Equity-Level Triangulation (Zero Industrial EV/EBITDA):** We triangulate Blackstone's 12-month target price across three domain-appropriate methodologies:
   - **40% Equity-Level DCF (SBC Strictly Expensed)** discounted at CAPM WACC / Cost of Equity (`Ke = 11.44%`),
   - **35% Sum-of-the-Parts (SOTP)** separating recurring Fee-Related Earnings (`FRE`) from cyclical Net Realizations (`PRE`) plus Deconsolidated Net Balance Sheet Value, and
   - **25% Alternative Asset Manager Trading Comps** (`P / FY2027E Headline DE`) across 8 public peers (`APO`, `KKR`, `ARES`, `CG`, `TPG`, `BN`, `OWL`, `BAM`).

---

## 2. Financial Forecast Summary (FY2021A–FY2031E, Base Case)

All historical figures (`FY2021A–FY2025A` and `Q3'26 LTM`) match SEC Form 10-K/10-Q XBRL filings and Earnings Supplements verbatim; forward projections (`FY2026E–FY2031E`) are tagged `[ASSUMPTION]` and flow dynamically from `Scenarios` (`Case = 2`, Base):

| Metric ($M unless noted) | FY2022A | FY2023A | FY2024A | FY2025A | Q3'26 LTM | FY2026E | FY2027E | FY2028E | FY2029E | FY2030E | FY2031E |
|---|---|---|---|---|---|---|---|---|---|---|---|
| **Total AUM ($B)** | `$974.7` | `$1,040.2` | `$1,127.2` | `$1,274.9` | `$1,368.3` | `$1,418.9` | `$1,569.1` | `$1,736.6` | `$1,923.5` | `$2,132.0` | `$2,364.9` |
| **Fee-Earning AUM ($B)** | `$718.4` | `$762.6` | `$830.7` | `$921.7` | `$989.7` | `$1,019.7` | `$1,123.0` | `$1,237.8` | `$1,365.6` | `$1,507.9` | `$1,666.4` |
| **Segment Mgmt Fees, Net** | `$6,282.9` | `$6,663.2` | `$7,133.6` | `$8,016.0` | `$8,604.8` | `$8,533.2` | `$9,440.4` | `$10,383.5` | `$11,430.5` | `$12,593.4` | `$13,886.0` |
| **Fee-Related Perf. Rev (FRPR)** | `$1,449.5` | `$858.5` | `$2,135.9` | `$1,825.4` | `$2,428.1` | `$2,329.6` | `$2,571.1` | `$2,833.0` | `$3,124.2` | `$3,448.3` | `$3,809.2` |
| **Fee-Related Earnings (FRE)** | **`$4,412.6`** | **`$4,349.3`** | **`$5,282.1`** | **`$5,737.5`** | **`$6,438.8`** | **`$6,441.6`** | **`$7,140.9`** | **`$7,877.0`** | **`$8,696.4`** | **`$9,609.0`** | **`$10,626.0`** |
| *FRE Margin (%)* | *57.1%* | *57.8%* | *57.0%* | *58.3%* | *58.4%* | *59.3%* | *59.5%* | *59.6%* | *59.7%* | *59.9%* | *60.0%* |
| **Total Net Realizations (PRE)** | `$3,043.5` | `$1,276.0` | `$1,428.3` | `$2,144.6` | `$2,151.1` | `$2,190.8` | `$3,047.7` | `$3,965.2` | `$4,388.5` | `$4,860.6` | `$5,387.6` |
| **Headline DE (Mgmt Non-GAAP)** | **`$6,632.7`** | **`$5,060.9`** | **`$5,966.8`** | **`$7,110.7`** | **`$7,702.6`** | **`$7,573.3`** | **`$8,946.1`** | **`$10,405.1`** | **`$11,500.5`** | **`$12,721.5`** | **`$14,083.5`** |
| *Less: After-Tax SBC* | `-$706.7` | `-$824.6` | `-$975.6` | `-$1,206.9` | `-$1,338.2` | `-$1,315.2` | `-$1,454.3` | `-$1,600.2` | `-$1,762.2` | `-$1,942.3` | `-$2,142.5` |
| **SBC-Adj. Economic DE (DCF)** | **`$5,926.0`** | **`$4,236.3`** | **`$4,991.2`** | **`$5,903.8`** | **`$6,364.4`** | **`$6,258.1`** | **`$7,491.8`** | **`$8,804.9`** | **`$9,738.2`** | **`$10,779.3`** | **`$11,941.1`** |
| **Total DE Shares (M)** | `1,206.4` | `1,216.6` | `1,222.5` | `1,228.8` | `1,243.4` | `1,245.3` | `1,252.7` | `1,260.3` | `1,267.8` | `1,275.4` | `1,283.1` |
| **Headline DE / Econ. Share ($)** | **`$5.50`** | **`$4.16`** | **`$4.88`** | **`$5.79`** | **`$6.20`** | **`$6.08`** | **`$7.14`** | **`$8.26`** | **`$9.07`** | **`$9.97`** | **`$10.98`** |
| **Economic DE / Share ($)** | `$4.91` | `$3.48` | `$4.08` | `$4.80` | `$5.12` | `$5.03` | `$5.98` | `$6.99` | `$7.68` | `$8.45` | `$9.31` |
| **Variable Dividend / Share ($)** | `$4.40` | `$3.35` | `$3.95` | `$4.74` | `$5.06` | `$5.02` | `$5.89` | `$6.81` | `$7.48` | `$8.23` | `$9.05` |
| **GAAP Total Revenues ($M)** | `$8,517.7` | `$8,022.8` | `$13,230.0` | `$14,450.3` | `$16,084.7` | `$15,516.7` | `$18,207.3` | `$21,061.3` | `$23,175.3` | `$25,525.5` | `$28,140.0` |
| **GAAP Net Income to BX ($M)** | `$1,747.6` | `$1,390.9` | `$2,776.5` | `$3,019.2` | `$3,556.5` | `$3,453.9` | `$4,188.6` | `$4,971.1` | `$5,508.4` | `$6,107.9` | `$6,777.0` |
| **GAAP Diluted EPS (Class A)** | `$2.36` | `$1.84` | `$3.62` | `$3.87` | `$4.49` | `$4.32` | `$5.19` | `$6.10` | `$6.69` | `$7.35` | `$8.07` |

*Source: Historicals from Blackstone FY2025 10-K, Q3 2026 10-Q, Q3 2026 / Q4 2025 / Q4 2023 Earnings Releases; FY2026E–FY2031E from `BX_Financial_Model_2026-11-30.xlsx` (`Case = 2`, Base) `[ASSUMPTION]`.*

---

## 3. Cost of Equity (`Ke`) Build (CAPM)

Because Blackstone is an equity-dominant (`92.1%` equity / `7.9%` corporate senior notes) alternative asset manager whose corporate interest expense is deducted directly inside Distributable Earnings (and whose consolidated fund VIE debt is non-recourse), we discount equity-level Distributable Cash Flows at Blackstone's **CAPM Cost of Equity (`Ke`)**:

| Component | Base Case | Bear Case | Bull Case | Source / Justification |
|---|---|---|---|---|
| **Risk-Free Rate (`Rf`)** | **4.94%** | `4.94%` | `4.94%` | US 10-Year Treasury Yield (`^TNX`), `2026-11-27` close (`4.936%`) |
| **Raw 5-Year Historical Beta** | *1.53* | *1.53* | *1.53* | `yfinance` 5Y monthly regression vs. S&P 500 (`1.534`) |
| **Adjusted Forward Beta** | **1.30** | `1.45` | `1.15` | Blume-adjusted forward beta reflecting `47%` perpetual FEAUM & `A+/A+` credit `[ASSUMPTION]` |
| **Equity Risk Premium (`ERP`)** | **5.00%** | `5.00%` | `5.00%` | Damodaran long-term US implied ERP `[ASSUMPTION]` |
| **CAPM Cost of Equity (`Ke`)** | **11.44%** | **12.19%** | **10.69%** | `Ke = Rf + Beta × ERP` (`4.936% + 1.30 × 5.00% = 11.44%`) |

*(Corporate Debt Credit Memo: Blackstone maintains `A+/A+` ratings from S&P and Fitch, `$13,076M` of deconsolidated Senior Notes at par with `~3.85%` weighted-average coupon maturing 2027–2052, marginal 5–7 year funding of `5.65%–5.90%` per the Nov 2, 2026 `$1.1B` offering, and a `$4.3B` revolving credit facility maturing Oct 2030 with `$3.6B` undrawn.)*

---

## 4. Methodology #1 — Equity-Level DCF (SBC Strictly Expensed; 40% Weight)

Because our valuation date is **November 30, 2026** (with Q1–Q3 2026 dividends of `$3.57/sh` already paid), `FY2026E` serves as our current anchor year and our explicit 5-year forecast discounts **`FY2027E–FY2031E` (`t = 1..5`)** on a **strict end-of-year (EOY) convention** (`TV` discounted at `(1 + Ke)^5.0`):

### 4.1 Explicit 5-Year Economic Cash Flow & Intrinsic Value Bridge (Base Case)

| DCF Valuation Bridge (`$M`, except per share) | Perpetuity Method (`g = 4.5%`) | Exit Multiple Cross-Check (`17.5x` FY31E) | Notes / Economic Basis |
|---|---|---|---|
| **FY2027E SBC-Adj. Economic DE (`t = 1.0`)** | `$7,491.8` (`PV: $6,723.0`) | `$7,491.8` (`PV: $6,723.0`) | `DF = 0.8974` |
| **FY2028E SBC-Adj. Economic DE (`t = 2.0`)** | `$8,804.9` (`PV: $7,090.3`) | `$8,804.9` (`PV: $7,090.3`) | `DF = 0.8053` |
| **FY2029E SBC-Adj. Economic DE (`t = 3.0`)** | `$9,738.2` (`PV: $7,037.3`) | `$9,738.2` (`PV: $7,037.3`) | `DF = 0.7226` |
| **FY2030E SBC-Adj. Economic DE (`t = 4.0`)** | `$10,779.3` (`PV: $6,989.9`) | `$10,779.3` (`PV: $6,989.9`) | `DF = 0.6485` |
| **FY2031E SBC-Adj. Economic DE (`t = 5.0`)** | `$11,941.1` (`PV: $6,948.9`) | `$11,941.1` (`PV: $6,948.9`) | `DF = 0.5819` |
| **PV of Explicit 5-Year Cash Flows** | **`$34,789.3`** | **`$34,789.3`** | `23.5%` of Perpetuity Equity Value |
| **Undiscounted Terminal Value (EOY `t = 5.0`)** | `$179,909.6` | `$208,969.2` | Perp: `11,941.1×1.045 / (11.44%-4.5%)`; Exit: `17.5x` |
| **PV of Terminal Value (Strict `(1 + Ke)^5.0`)** | **`$104,694.8`** | **`$121,604.6`** | **`70.7%`** of Intrinsic Value *(disclosed below)* |
| **Plus: Deconsolidated Net Balance Sheet (Q3'26)** | **`+$8,625.2`** | **`+$8,625.2`** | Cash + Corp Inv + GP Inv + 75% NAPR − Debt Par |
| **Total Implied Intrinsic Equity Value** | **`$148,109.4`** | **`$165,019.2`** | Divided by `1,243.405M` Total DE Shares |
| **Implied Intrinsic Share Price** | **`$119.12`** | **`$132.72`** | Implied Exit Multiple `15.1x` (Perp.) / Implied `g = 5.4%` (Exit) |
| **Implied Upside / (Downside) vs. `$121.96`** | **`-2.3%`** | **`+8.8%`** | Excludes `4.8%` forward FY27E dividend yield |

> **Terminal Value Concentration Disclosure:** Present Value of Terminal Value represents **`70.7%`** of Total Intrinsic Equity Value in the Perpetuity DCF (modestly above the `50%–70%` mature-company diagnostic benchmark). Rather than artificially tuning `Ke` or `g`, we disclose this transparently: as an asset-light, high-margin compounder scaling FEAUM at `~10.3%` annually with `47%` perpetual capital, terminal cash flows naturally account for ~70% of intrinsic value. Cross-checking against our `17.5x` Exit Multiple (`$132.72`), SOTP (`$135.66`), and Trading Comps (`$132.11`) confirms that our Perpetuity DCF is the most conservative leg of our valuation — primarily because it strictly expenses `$1.3B–$2.1B/year` of after-tax SBC.

### 4.2 DCF 5×5 Live-Formula Sensitivity Matrix (`Ke` vs. Terminal Growth `g`, `$/sh`)

| Cost of Equity (`Ke`) \ Terminal `g` | `3.50%` | `4.00%` | **`4.50%` (Base)** | `5.00%` | `5.50%` |
|---|---|---|---|---|---|
| **`10.44%` (-100 bps)** | `$122.46` | `$130.69` | `$140.30` | `$151.68` | `$165.36` |
| **`10.94%` (-50 bps)** | `$114.23` | `$121.22` | `$129.31` | `$138.77` | `$149.97` |
| **`11.44%` (Base)** | `$106.96` | `$112.95` | **`$119.12`** | `$127.79` | `$137.09` |
| **`11.94%` (+50 bps)** | `$100.51` | `$105.66` | `$111.53` | `$118.29` | `$126.15` |
| **`12.44%` (+100 bps)** | `$94.74` | `$99.19` | `$104.24` | `$110.00` | `$116.64` |

*(Note: Center cell `DCF!D58 = $119.12` matches exact Base Case Perpetuity DCF `$119.12`. Note `11.44%` row uses exact `11.436%` from `^TNX 4.936%`.)*

---

## 5. Methodology #2 — Sum-of-the-Parts (SOTP) Valuation (35% Weight)

Institutional alternative asset manager analysts value **Fee-Related Earnings (FRE)** at a premium recurring-annuity multiple, **Net Realizations (PRE)** at a lower cyclical multiple, and add **Deconsolidated Net Balance Sheet Value** directly:

| SOTP Component | FY2027E Metric ($M) | Target Multiple (Base) | Implied Value ($M) | Per DE Share ($) | % of Total | Bear Mult. Value ($) | Bull Mult. Value ($) |
|---|---|---|---|---|---|---|---|
| **Fee-Related Earnings (FY27E Pre-Tax FRE)** | `$7,140.9` | **`19.0x`** | `$135,677` | **`$109.12`** | `80.4%` | `$89.02` (`15.5x`) | `$129.22` (`22.5x`) |
| **Net Realizations (FY27E Net PRE + Principal)** | `$3,047.5` | **`8.0x`** | `$24,380` | **`$19.61`** | `14.5%` | `$14.70` (`6.0x`) | `$24.51` (`10.0x`) |
| **Deconsolidated Net Balance Sheet (Q3'26)** | `$8,625.2` | **`1.0x`** | `$8,625` | **`$6.94`** | `5.1%` | `$6.24` (`0.9x`) | `$7.63` (`1.1x`) |
| **Total SOTP Implied Equity Value** | — | **`18.9x` FY27E DE** | **`$168,682`** | **`$135.66`** | **`100.0%`** | **`$109.96`** | **`$161.36`** |

### 5.1 SOTP 5×5 Live-Formula Sensitivity Matrix (`FRE Multiple` vs. `PRE Multiple`, `$/sh`)

| FRE Multiple \ PRE Multiple | `6.0x` | `7.0x` | **`8.0x` (Base)** | `9.0x` | `10.0x` |
|---|---|---|---|---|---|
| **`16.0x`** | `$113.53` | `$115.98` | `$118.43` | `$120.88` | `$123.33` |
| **`17.5x`** | `$122.14` | `$124.59` | `$127.05` | `$129.50` | `$131.95` |
| **`19.0x` (Base)** | `$130.76` | `$133.21` | **`$135.66`** | `$138.11` | `$140.56` |
| **`20.5x`** | `$139.37` | `$141.82` | `$144.27` | `$146.72` | `$149.17` |
| **`22.0x`** | `$147.99` | `$150.44` | `$152.89` | `$155.34` | `$157.79` |

---

## 6. Methodology #3 — Alternative Asset Manager Trading Comps (25% Weight)

We benchmark Blackstone against all eight publicly traded global alternative asset managers (`APO`, `KKR`, `ARES`, `CG`, `TPG`, `BN`, `OWL`, `BAM`) using November 27, 2026 closing prices, Q3 2026 SEC operational filings, and consensus FY26E/FY27E DE/ANI per share:

| Peer / Statistic | Ticker | Price ($) | Econ. Mkt Cap ($B) | Q3'26 AUM ($B) | Q3'26 FEAUM ($B) | FRE Margin | Div. Yield | FY26E P/DE | FY27E P/DE | Mkt Cap / FEAUM |
|---|---|---|---|---|---|---|---|---|---|---|
| Apollo Global Management | `APO` | `$122.97` | `$72.6` | `$1,070.0` | `$880.0` | `58.4%` | `1.83%` | `14.4x` | `11.6x` | `8.3%` |
| KKR & Co. Inc. | `KKR` | `$95.78` | `$87.9` | `$804.4` | `$647.9` | `70.0%` | `0.81%` | `11.4x` | `13.3x` | `13.6%` |
| Ares Management Corp. | `ARES` | `$136.46` | `$45.3` | `$690.6` | `$416.4` | `42.5%` | `3.96%` | `24.2x` | `19.6x` | `10.9%` |
| The Carlyle Group Inc. | `CG` | `$40.70` | `$14.4` | `$479.0` | `$334.4` | `47.0%` | `3.44%` | `11.2x` | `8.4x` | `4.3%` |
| TPG Inc. | `TPG` | `$48.59` | `$18.7` | `$345.7` | `$189.5` | `50.0%` | `4.82%` | `17.4x` | `13.5x` | `9.9%` |
| Brookfield Corporation | `BN` | `$41.37` | `$92.1` | `$1,050.0` | `$682.0` | `57.0%` | `0.68%` | `14.9x` | `12.4x` | `13.5%` |
| Blue Owl Capital Inc. | `OWL` | `$9.37` | `$14.8` | `$329.9` | `$192.2` | `58.8%` | `9.77%` | `10.5x` | `9.6x` | `7.7%` |
| Brookfield Asset Management | `BAM` | `$53.56` | `$85.6` | `$1,050.0` | `$682.0` | `57.5%` | `3.75%` | `28.8x` | `24.7x` | `12.5%` |
| **All-8 Peer Group — Max** | — | — | `$92.1` | `$1,070.0` | `$880.0` | `70.0%` | `9.77%` | `28.8x` | `24.7x` | `13.6%` |
| **All-8 Peer Group — 75th Pct.** | — | — | `$86.2` | `$1,050.0` | `$682.0` | `58.5%` | `4.18%` | `19.1x` | `15.0x` | `12.8%` |
| **All-8 Peer Group — Median** | — | — | **`$59.0`** | **`$747.5`** | **`$532.2`** | **`57.3%`** | **`3.60%`** | **`14.6x`** | **`12.9x`** | **`10.4%`** |
| **All-8 Peer Group — Mean** | — | — | `$53.9` | `$727.5` | `$503.1` | `55.2%` | `3.63%` | `16.6x` | `14.1x` | `10.1%` |
| **All-8 Peer Group — 25th Pct.** | — | — | `$17.7` | `$445.7` | `$298.9` | `49.3%` | `1.58%` | `11.3x` | `11.1x` | `8.1%` |
| **All-8 Peer Group — Min** | — | — | `$14.4` | `$329.9` | `$189.5` | `42.5%` | `0.68%` | `10.5x` | `8.4x` | `4.3%` |
| **Fee-Centric Subset Mean (`BAM/ARES/TPG`)** | — | — | `$49.9` | `$695.4` | `$429.3` | `50.0%` | `4.18%` | **`23.4x`** | **`19.2x`** | `11.1%` |
| **Blackstone Inc. (Model Base)** | **`BX`** | **`$121.96`** | **`$151.6`** | **`$1,368.3`** | **`$989.7`** | **`58.4%`** | **`4.15%`** | **`20.1x`** | **`17.1x`** | **`15.3%`** |

- **Target Multiple Justification (`18.5x` FY2027E Headline DE = `$132.11/sh`):** We apply **`18.5x`** to our Base Case FY2027E Headline DE of `$7.14/share` (Range: `15.0x` Low = `$107.12` to `21.5x` High = `$153.54`). An `18.5x` multiple represents a disciplined `+5.6x` premium over the broad 8-peer median (`12.9x`, which is dragged down by insurance-balance-sheet / spread-earnings multiples at `APO` `11.6x`, `KKR` `13.3x`, and `BN` `12.4x`, plus `CG` `8.4x` and `OWL` `9.6x`), justified by Blackstone's #1 global scale (`$1.37T` AUM), asset-light insurance model, `58.4%` FRE margin, `47%` perpetual FEAUM, and S&P 500 membership — while remaining a prudent `-0.7x` discount to the pure fee-centric subset mean (`19.2x` across `BAM`/`ARES`/`TPG`) given Blackstone's higher carry cyclicality and legacy CRE exposure.

---

## 7. Blended Valuation Reconciliation & Bear/Base/Bull Scenarios

### 7.1 Blended 12-Month Target Price & Football Field Summary

| Valuation Methodology | Weight | Low ($) | Base ($) | High ($) | Weighted Base ($) | Implied vs. `$121.96` |
|---|---|---|---|---|---|---|
| **Equity-Level DCF (SBC Expensed, Perpetuity)** | **40%** | `$105.66` | **`$119.12`** | `$138.77` | `$47.65` | `-2.3%` |
| **Sum-of-the-Parts (FY27E FRE + PRE + Net BS)** | **35%** | `$109.96` | **`$135.66`** | `$161.36` | `$47.48` | `+11.2%` |
| **Peer Trading Comps (`P / FY27E Headline DE`)** | **25%** | `$107.12` | **`$132.11`** | `$153.54` | `$33.03` | `+8.3%` |
| *Cross-Check: DCF Exit Multiple (`17.5x` FY31E)* | *0%* | *$119.45* | *$132.72* | *$145.99* | *—* | *+8.8%* |
| *Cross-Check: `P / FY27E FRE` (`18x–25x`)* | *0%* | *$102.60* | *$122.55* | *$142.50* | *—* | *+0.5%* |
| *Reference: 52-Week Trading Range* | *0%* | *$101.73* | *$121.96* | *$165.14* | *—* | *—* |
| **Blended 12-Month Target Price (Exact / Rounded)** | **100%** | **`$107.53`** | **`$128.16` → `$128`** | **`$150.37`** | **`$128.16`** | **`+5.0%` (HOLD)** |

### 7.2 Bear / Base / Bull Scenario Analysis (Full Dynamic Model Runs)

| Scenario | Prob. | Key Operating & Rate Assumptions | `Ke` / `g` | FY27E FRE ($M) | FY27E DE / Sh | Blended Target ($) | Implied Return | Rating |
|---|---|---|---|---|---|---|---|---|
| **Bear Case (`Case 1`)** | **20%** | Rates >`5.25%`, CRE stagnation (`1.5%` RE FEAUM gr.), Credit slows (`8.0%`), muted carry (`0.22%` AUM), high SBC (`16.5%`) | `12.19%` / `3.5%` | `$5,893` | `$5.20` | **`$75`** | **`-38.5%`** | `SELL` |
| **Base Case (`Case 2`)** | **60%** | Steady compounding (`13.5%` Credit, `11.5%` PE, `5.5%` RE), gradual carry recovery (`0.38%`), SBC `14.5%` | **`11.44%` / `4.5%`** | **`$7,141`** | **`$7.14`** | **`$128`** | **`+5.0%`** | **`HOLD`** |
| **Bull Case (`Case 3`)** | **20%** | Rates ease `<4.0%`, AI data center/power carry boom (`0.54%` AUM), BREIT inflows surge (`9.5%` RE gr.), SBC leverage (`13.0%`) | `10.69%` / `5.0%` | `$8,483` | `$9.25` | **`$206`** | **`+68.9%`** | `BUY` |
| **Probability-Weighted** | **100%** | `20% Bear + 60% Base + 20% Bull` | — | — | — | **`$133`** | **`+9.1%`** | **`HOLD`** |

---

## 8. Key Catalysts & Upgrade / Downgrade Triggers

- **Near-Term Catalysts (Next 6–12 Months):**
  1. **Q4 2026 Earnings Release (~Late January 2027):** Verification of management's Q3 call guidance for a major Q4 carry realization step-up (contracted carry alone exceeding Q3 total net realizations of `$332M`) and return to double-digit base management fee growth entering 2027.
  2. **AI Digital Infrastructure Monetizations & `BXDC` Scaling:** Closing of BXDC's `$5.0B` AWS triple-net transaction (expected Q4'26, full rental income Q1'27) plus QTS/AirTrunk valuation marks and BIP FRPR crystallizations.
  3. **Retail Wealth Flow Inflection:** Stabilization of BCRED net flows alongside sustained record inflows in BXPE (`$2.9B` Q3), BXINFRA (`$1.1B` Q3), and BREIT.
  4. **US 10-Year Treasury Trajectory:** A sustained retreat in `^TNX` below `4.25%` would simultaneously lower `Ke` (`-70 bps` → `+$14/sh` on DCF), unlock CRE realizations, and trigger an immediate valuation re-rating.
- **What Would Upgrade Us to BUY (`>= +15%` upside):** A market pullback toward **`$108–$111`** (`<15.5x` FY27E DE / below our SBC-expensed DCF value of `$119`), OR a clear step-down in 10Y yields alongside accelerating carry realizations and SBC discipline (`<13%` of fee revenue).
- **What Would Downgrade Us to SELL (`<= -10%` downside):** US 10Y yields breaking above `5.50%`, escalating BCRED/private credit non-accruals or sustained quarterly gating, or a material slowdown in hyperscaler AI data center leasing.

---

*`DRAFT — FOR INTERNAL ANALYST REVIEW ONLY (NOT INVESTMENT ADVICE)`. Reconciled 100% to `research/companies/BX/models/BX_Financial_Model_2026-11-30.xlsx` (`recalc_xlsx` 0 errors; `validate_dcf` PASS). Prepared for `[ANALYST NAME — REVIEW REQUIRED]` on November 30, 2026.*

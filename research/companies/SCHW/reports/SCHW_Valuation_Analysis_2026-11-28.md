**DRAFT — FOR INTERNAL ANALYST REVIEW ONLY (NOT INVESTMENT ADVICE)**

# VALUATION ANALYSIS: The Charles Schwab Corporation (NYSE / TXSE: SCHW)

**Date:** 2026-11-28
**Prepared for Review By:** [ANALYST NAME — REVIEW REQUIRED]
**Rating:** **BUY** *(Standardized Scale: Buy ≥ +15%, Hold -10% to +15%, Sell ≤ -10% 12M Expected Total Return)*
**Current Share Price:** **$94.06** *(NYSE Close, 2026-11-27)* | **12-Month Target Price:** **$114.00**
**Implied Price Upside:** **+21.2%** | **FY2027E Dividend Yield:** **1.5%** | **Expected 12M Total Return:** **+22.7%**
**Linked Financial Model:** `research/companies/SCHW/models/SCHW_Financial_Model_2026-11-28.xlsx` *(9-Tab Audited Workbook; `recalc_xlsx.py` = 0 errors / 0 uncached formulas; `validate_dcf.py` = PASS)*

---

## 1. Executive Valuation Summary & Recommendation

We initiate coverage on **The Charles Schwab Corporation (`SCHW`)** with a **BUY** rating and a **12-month target price of $114.00**, representing **+21.2% share price upside** and **+22.7% expected total return** (including our FY2027E dividend of $1.44/share) from the November 27, 2026 NYSE closing price of **$94.06**.

At $94.06, the equity market values Schwab at just **12.3x our FY2027E Adjusted Diluted EPS of $7.68** (12.1x Street consensus NTM EPS of $7.80) and **4.49x FY2027E TBVPS of $20.94**—despite a wide-moat $13.3 trillion client-asset franchise delivering **54.0% FY2027E GAAP / 55.9% Adjusted Pre-Tax Margins**, **40.7% Non-GAAP ROTCE**, **~5.4% annualized Core Net New Assets (NNA) growth**, and **~14%–15% projected Adjusted EPS compounding** through FY2031E (`[ASSUMPTION]`). Schwab trades at a steep ~44% P/E discount to high-margin digital brokerage peers (`IBKR` at 23.6x; `HOOD` at 19.9x) and even slightly below Morgan Stanley (`MS` at 12.5x), despite generating ~1,800 bps higher pre-tax margins and carrying zero investment banking cyclicality.

### Multi-Methodology Valuation Reconciliation (Broker-Bank Framework)

Because Schwab is a chartered broker-bank whose bank deposits ($244.1B), brokerage payables ($125.2B), and FHLB advances ($2.0B) are operating funding liabilities rather than corporate enterprise debt, **industrial EV/EBITDA multiples do not apply**. Our valuation anchors cleanly on three institutional broker-bank methodologies (reconciled live on the `Valuation Summary` tab):

| Valuation Methodology | Low ($) | Base ($) | High ($) | Weight | Weighted Base ($) | Key Anchor / Driver |
|---|---:|---:|---:|---:|---:|---|
| **Forward Adjusted P/E** | $103.64 | **$115.16** | $126.67 | 40% | $46.06 | FY2027E Adj. EPS $7.68 × 13.5x / **15.0x** / 16.5x `[ASSUMPTION]` |
| **Excess-Capital Distributable Equity DCF** | $106.61 | **$120.07** | $138.03 | 35% | $42.02 | Ke 9.93%, g 3.00% (±50 bps Ke & g range) `[ASSUMPTION]` |
| **P/TBV vs. ROTCE (Gordon Justified)** | $92.05 | **$102.53** | $113.00 | 25% | $25.63 | FY2027E TBVPS $20.94 × 4.40x / **4.90x** / 5.40x `[ASSUMPTION]` |
| *Cross-Check: DCF Exit P/E (FY31E NI × 14–16x)* | *$115.74* | *$124.21* | *$133.03* | *0%* | *$0.00* | *End-of-Year 5 discounting `(1+Ke)^5.0`* |
| *Cross-Check: Broad Peer NTM P/E Quartiles* | *$76.41* | *$81.41* | *$124.32* | *0%* | *$0.00* | *25th (10.0x) / Med (10.6x) / 75th (16.2x) incl. IBDs* |
| *Reference: 52-Week NYSE Trading Range* | *$65.88* | *$94.06* | *$111.73* | *0%* | *$0.00* | *Market reference as of 2026-11-27* |
| **Blended 12-Month Target Price (Exact)** | **$101.78** | **$113.72** | **$127.23** | **100%** | **$113.72** | **Rounded 12M Target: $114.00 (+21.2% / BUY)** |

*At our $114.00 target price, SCHW implies **14.8x FY2027E Adjusted Diluted EPS ($7.68)** and **5.44x FY2027E TBVPS ($20.94)**—a well-supported multiple for a ~41% ROTCE compounder returning $9.8B–$13.1B annually to common stockholders across FY2027E–FY2031E.*

---

## 2. Excess-Capital Distributable Equity DCF Analysis

### Cost of Equity & Corporate WACC Build (`WACC` Tab)
For a regulated broker-bank, operating funding liabilities (bank sweep deposits, client payables, FHLB advances) are integral to Net Interest Revenue, and all interest expense plus preferred dividends are already deducted prior to arriving at Net Income Available to Common Stockholders. Accordingly, **Excess-Capital Distributable Equity Cash Flows** are discounted at the **CAPM Cost of Equity (`Ke = 9.93%`)**. For full capital-structure transparency, we also compute **Corporate Gross-Capitalization WACC (`9.07%`)** over Parent Common Equity (`E`), Corporate Senior Long-Term Debt (`D`), and Preferred Stock (`P`):

| Capital Component | Input / Formula | Value | Primary Source / Basis |
|---|---|---:|---|
| Risk-Free Rate (`Rf`) | 10Y US Treasury Yield (`^TNX`) | **4.94%** | Yahoo Finance close 4.936% on 2026-11-27 |
| Levered Equity Beta (`β`) | Forward-Looking Adjusted Beta | **0.95** | `[ASSUMPTION]` Raw 5Y monthly beta 0.72 (yf 0.75); Blume + peer rate calibration (peer median 1.12) |
| Equity Risk Premium (`ERP`) | Institutional US Implied ERP | **5.25%** | `[ASSUMPTION]` Institutional US ERP range (5.0%–5.5%) |
| **Cost of Equity (`Ke`)** | `Rf + β × ERP` | **9.93%** | **Active Discount Rate for Excess-Capital Equity DCF** |
| Pre-Tax Cost of Corporate Debt (`Kd`) | Senior Notes Yield | **5.55%** | Form 8-K (2026-11-12): $1.3B 5.334% '30 & $1.4B 5.732% '34 Notes (S&P A-) |
| Marginal Tax Rate (`t`) | Federal + State Statutory | **23.50%** | `[ASSUMPTION]` FY2025 GAAP ETR 22.8%, 9M 2026 23.0% |
| After-Tax Cost of Debt (`Kd(1-t)`) | `5.55% × (1 - 23.5%)` | **4.25%** | Corporate senior debt basis |
| Cost of Preferred Stock (`Kp`) | Weighted-Avg Coupon | **5.05%** | Q3 2026 10-Q Note 15 (Series D/F/H/J/K/L, non-tax-deductible) |
| Capital Weights (`E / D / P`) | `$163.7B / $23.8B / $6.2B` | **84.5% / 12.3% / 3.2%** | Gross-Cap Parent Basis (Excl. Deposits/FHLB; sum = 100.00%) |
| **Corporate Gross-Cap WACC** | `Ke·We + Kd(1-t)·Wd + Kp·Wp` | **9.07%** | Reference corporate WACC (`WACC!C30`) |

### 5-Year Forward Distributable Equity Cash Flows (`FY2027E–FY2031E`, Base Case)
Because 11 months of FY2026 have already elapsed as of November 28, 2026 (Q1–Q3 2026 reported + October 2026 monthly release), we anchor FY2026E as `t = 0` and discount the **five full forward fiscal years FY2027E–FY2031E** using the **mid-year convention (`t = 0.5, 1.5, 2.5, 3.5, 4.5`)**. Stock-Based Compensation (`$372M–$460M/yr`) remains fully expensed inside GAAP Net Income.

| Excess-Capital Equity CF ($M) | FY2026E (Anchor) | FY2027E | FY2028E | FY2029E | FY2030E | FY2031E |
|---|---:|---:|---:|---:|---:|---:|
| Total Net Revenues | $28,033 | $30,989 | $33,419 | $35,538 | $37,828 | $40,302 |
| GAAP Net Income Avail. to Common | $10,741 | $12,501 | $13,822 | $14,877 | $16,023 | $17,270 |
| (+) After-Tax Acquired Intangibles Amort.* | $428 | $417 | $405 | $394 | $383 | $371 |
| (−) Required Tier 1 Capital Retention (7.0% T1LR) | ($1,769) | ($1,825) | ($1,931) | ($2,043) | ($2,161) | ($2,287) |
| (+) Natural AOCI Burn-Down Credit (50% Haircut) | $92 | $850 | $850 | $800 | $700 | $600 |
| (−) Net Growth CapEx Over D&A | ($65) | ($61) | ($66) | ($71) | ($75) | ($78) |
| **Excess-Capital Distributable Equity CF** | **$9,426** | **$11,882** | **$13,080** | **$13,957** | **$14,869** | **$15,876** |
| *Distributable Payout % of GAAP NI Common* | *87.8%* | *95.0%* | *94.6%* | *93.8%* | *92.8%* | *91.9%* |
| Mid-Year Discount Period (`t - 0.5`) | — | 0.5 | 1.5 | 2.5 | 3.5 | 4.5 |
| Mid-Year Discount Factor (`Ke = 9.93%`) | — | 0.9538 | 0.8676 | 0.7893 | 0.7180 | 0.6532 |
| **PV of Distributable Equity CF** | — | **$11,333** | **$11,349** | **$11,016** | **$10,676** | **$10,370** |

*\*Note: Acquired intangible assets (net of DTLs) are already deducted in full from regulatory Tier 1 Capital; non-cash purchase-accounting amortization therefore releases zero regulatory drag and adds back to distributable capital generation.*

### Terminal Value, Equity Bridge & Diagnostic Cross-Check
- **Sum of PV of Explicit Equity CFs (FY2027E–FY2031E):** **$54,743 million**
- **Perpetuity Growth Terminal Value (`g = 3.00%`, strictly ≤ nominal US GDP):** `$15,876M × 1.03 / (9.93% - 3.00%) = $236,053 million` undiscounted → discounted consistently at mid-year `t = 4.5` (`0.6532`) = **$154,181 million** PV of Terminal Value.
- **Implied Common Equity Value:** `$54,743M + $154,181M + $0 Initial Excess Capital = $208,924 million`.
- **Fully Diluted TSM Shares (`1,740.03M`):** `1,726.01M` basic (Oct 30, 2026 10-Q) + `9.00M` unvested RSUs (`$0` strike) + `5.02M` ITM option net dilution (`13.0M` options @ `$57.77` strike, FY25 10-K Note 21).
- **Implied Base DCF Share Price (Perpetuity):** **`$120.07`** (**+27.7%** upside vs. $94.06).
- **Terminal Value Concentration Diagnostic Disclosure:** PV of Terminal Value equals **73.8%** of total DCF value—slightly above the 50%–70% mature-company diagnostic band (`validate_dcf.py` warning). Consistent with institutional discipline, **we do not tune `Ke` or `g` to clear this diagnostic**: a ~74% TV share reflects Schwab's durable 5%–6% secular Core NNA compounding and multi-decade RIA custody runway. Cross-checking against **Exit P/E** (`15.0x` FY2031E GAAP Net Income of `$17,270M` = `$259,050M`, discounted strictly at end-of-year `t = 5.0` → `$161,406M` PV + `$54,743M` explicit = `$216,149M` → **`$124.21/share`**; implied end-of-year-5 Exit P/E from Perpetuity is an even more conservative **14.3x**) confirms our Perpetuity valuation is well-grounded and conservative.

### 5×5 Live-Formula DCF Sensitivity Matrix (`Cost of Equity Ke` × `Terminal Growth g`)

| Ke \ Terminal g | 2.00% | 2.50% | **3.00% (Base)** | 3.50% | 4.00% |
|---|---:|---:|---:|---:|---:|
| **8.93%** (-100 bps) | $123.61 | $131.20 | $140.08 | $150.59 | $163.24 |
| **9.43%** (-50 bps) | $115.35 | $121.82 | $129.30 | $138.03 | $148.38 |
| **9.93% (Base Ke)** | $108.14 | $113.70 | **[$120.07]** | $127.43 | $136.02 |
| **10.43%** (+50 bps) | $101.79 | $106.61 | $112.09 | $118.35 | $125.59 |
| **10.93%** (+100 bps) | $96.14 | $100.36 | $105.11 | $110.50 | $116.67 |

*Notably, even at the harshest corner (`10.93% Ke`, `2.00% g`), intrinsic value ($96.14) exceeds today's $94.06 share price—highlighting strong valuation downside protection.*

---

## 3. Comparable Company Analysis & P/TBV–ROTCE Framework

We benchmark Schwab against **7 publicly traded U.S. brokerage, wealth management, and institutional custody peers** (`IBKR`, `HOOD`, `MS`, `RJF`, `LPLA`, `AMP`, `STT`) using live November 27, 2026 market prices, consensus NTM EPS, and latest quarterly SEC filings (`Comparable Companies` tab):

| Company (Ticker) | Price ($) | Mkt Cap ($B) | LTM Rev ($B) | Pre-Tax Margin | Fwd P/E (NTM) | P / TBV | LTM ROTCE | Sub-Sector Cohort |
|---|---:|---:|---:|---:|---:|---:|---:|---|
| Interactive Brokers (`IBKR`) | $78.23 | $133.3 | $11.5 | 48.2% | 23.6x | 5.70x | 18.9% | Digital Active Broker |
| Robinhood Markets (`HOOD`) | $67.92 | $61.2 | $5.1 | 47.3% | 19.9x | 5.82x | 21.4% | Digital Retail / Fintech |
| Morgan Stanley (`MS`) | $170.88 | $267.1 | $74.8 | 35.5% | 12.5x | 3.16x | 23.5% | Wirehouse / Wealth |
| State Street (`STT`) | $164.69 | $44.8 | $15.5 | 30.1% | 10.6x | 2.84x | 21.8% | Institutional Custody Bank |
| Raymond James (`RJF`) | $165.15 | $31.6 | $11.3 | 19.5% | 10.1x | 3.13x | 16.8% | Regional Wealth / IBD |
| Ameriprise Financial (`AMP`) | $507.12 | $44.0 | $19.8 | 26.8% | 9.8x | 8.62x | 81.5% | Advised Wealth / AM |
| LPL Financial (`LPLA`) | $278.77 | $21.7 | $20.4 | 9.2% | 9.5x | NM | NM | Independent Broker-Dealer |
| **Peer Maximum** | — | — | — | **48.2%** | **23.6x** | **8.62x** | **81.5%** | — |
| **Peer 75th Percentile** | — | — | — | **41.4%** | **16.2x** | **5.79x** | **23.1%** | — |
| **Peer Median** | — | — | — | **30.1%** | **10.6x** | **4.43x** | **20.4%** | — |
| **Peer 25th Percentile** | — | — | — | **23.2%** | **10.0x** | **3.14x** | **17.4%** | — |
| **Peer Minimum** | — | — | — | **9.2%** | **9.5x** | **2.84x** | **16.8%** | — |
| **Charles Schwab (`SCHW`)** | **$94.06** | **$163.7** | **$27.1** | **51.0%** | **12.3x*** | **5.89x** | **40.6%** | **Scale Broker-Bank / RIA #1** |

*\*SCHW Forward P/E of 12.3x is computed on our FY2027E Adjusted Diluted EPS of $7.68 (12.1x on Yahoo Finance consensus NTM EPS of $7.80).*

### Multiple & P/TBV Justification
- **Forward Adjusted P/E (`15.0x` Base, Range `13.5x–16.5x` → `$103.64–$115.16–$126.67`):** While the broad peer median is 10.6x, that cohort includes low-margin advisor-payout IBDs (`LPLA` 9.2% pre-tax margin; `RJF` 19.5%) and legacy insurers/custody banks (`AMP`, `STT`). Schwab's true profitability peers—digital scaled brokerages (`IBKR` 48.2% margin at 23.6x; `HOOD` 47.3% at 19.9x)—trade at **20x–24x**. Applying a **15.0x** target multiple (~31% discount to the `IBKR`/`HOOD` average to account for Schwab's bank-balance-sheet rate sensitivity, and a ~20% premium to `MS` for ~1,800 bps superior margins and zero IB volatility) yields **$115.16/share**.
- **P/TBV vs. ROTCE (`4.90x` Base on FY2027E TBVPS `$20.94` → `$92.05–$102.53–$113.00`):** Under the Gordon bank valuation identity `P/TBV = (ROTCE - g) / (Ke - g)`, Schwab's projected FY2027E ROTCE of **40.7%** (as TCE expands rapidly from $15.97/sh at Q3'26 to $20.94/sh at YE27E via retained earnings and AOCI burn-down) implies a theoretical multiple of `5.44x`. Applying a conservative **10% haircut (`0.90x` factor)** for residual AOCI rate sensitivity yields a justified **4.90x FY2027E P/TBV**, or **$102.53/share**.
- **Precedent Transactions (Not Weighted — `0%`):** Given Schwab's ~$164B market capitalization and Category III banking status, near-term strategic M&A takeover is highly unlikely; therefore, precedent M&A multiples carry 0% weight in our standalone price target.

---

## 4. Bear / Base / Bull Scenario Analysis & Probability-Weighted Cross-Check

All three scenarios run dynamically off the single workbook `Case` selector (`Scenarios!C4`), maintaining zero balance-sheet discrepancy across every period:

| Scenario | Prob. Weight | FY27E NIM | Core NNA Rate | FY27E Adj. EPS | Target P/E | Blended Target ($) | Upside / (Downside) | Weighted Contrib. |
|---|---:|---:|---:|---:|---:|---:|---:|---:|
| **Bear Case (Case = 1)** | 20% | 2.82% | 3.8% | $6.16 | 12.0x | **$74.00** | -21.3% | $14.80 |
| **Base Case (Case = 2)** | 60% | 3.15% | 5.4% | $7.68 | 15.0x | **$114.00** | +21.2% | $68.40 |
| **Bull Case (Case = 3)** | 20% | 3.32% | 6.5% | $8.76 | 17.5x | **$147.00** | +56.3% | $29.40 |
| **Probability-Weighted EV** | **100%** | — | — | — | — | **$112.60** | **+19.7%** | **$112.60** |

*The probability-weighted expected value of **$112.60** (+19.7%) aligns tightly with our **$114.00** Base 12-month target, offering an asymmetric **2.6x Bull-to-Bear risk/reward skew** (+56.3% upside vs. -21.3% downside).*

---

## 5. Key Catalysts & Risks to Price Target

### Upcoming Catalysts (Next 12 Months)
1. **Q4 2026 Earnings & Full-Year 2027 Financial Outlook (January 2027):** Confirmation of Q4 NIM expansion (+25–30 bps YoY per CFO guidance), ~800 bps FY2026 operating leverage, and formal FY2027 "mid-teens EPS growth" guidance.
2. **Continued Record Monthly Core NNA Prints (Monthly Activity Reports):** Sustained 5.5%–6.0%+ annualized Core NNA (following record $66.5B October 2026 inflows) and stabilization/growth of transactional sweep cash ($485.8B Oct 2026).
3. **TD Bank IDA Fixed-Tranche Repricing & Bank Loan Expansion (FY2027):** Roll-off of $10.6B Year 1 fixed BDA balances yielding just 0.23% into ~3.5%+ yields (~$300M+ incremental BDA fee lift) alongside 30%+ PAL lending growth.
4. **Accelerated Buyback Execution & Dividend Growth (FY2027):** Deployment of the remaining $10.63B share repurchase authorization (we model ~$7.4B FY27E buybacks) plus an expected ~12% January 2027 dividend increase to $0.36/quarter.
5. **Commercial Scaling of Forge Global Private Markets, Schwab Crypto™ & Proprietary Long/Short Solution (H1–H2 2027):** Re-opening throttled tax-advantaged long/short capacity and monetizing private-market & digital-asset engagement across 40.4M accounts.

### Key Downside Risks to Target Price
1. **Aggressive Federal Reserve Rate Cuts:** Every 25 bps cut in Fed Funds reduces annualized NIR by ~$250M–$300M plus ~$25M BDA (Fall Business Update Slide 31); a rapid 150 bps easing cycle would compress FY27E NIM toward 2.82% and EPS toward $6.16 (Bear Case: $74.00).
2. **Renewed Cash Sorting or Regulatory Sweep-Rate Mandates:** A sharp drop in low-cost bank sweep deposits (~$40M NIR per $1B) or adverse cash-sweep litigation forcing materially higher sweep yields.
3. **Equity Bear Market & Trading Volume Normalization:** Every 1% drop in the S&P 500 reduces annualized AMAF by ~$40M, and every 100K drop in DATs reduces trading revenue by ~$40M.
4. **Renewed Long-End Yield Spike & Basel III Endgame Final Rule:** A surge in 10Y Treasury yields well above 5.5% would widen AOCI losses (currently -$11.2B) and slow buybacks under the proposed 5-year AOCI phase-in rule.

---

*DRAFT — FOR INTERNAL ANALYST REVIEW ONLY (NOT INVESTMENT ADVICE). Prepared for review by `[ANALYST NAME — REVIEW REQUIRED]` on `2026-11-28`. All forward figures tagged `[ASSUMPTION]` are linked directly to `SCHW_Financial_Model_2026-11-28.xlsx`.*

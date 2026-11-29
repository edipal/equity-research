# DRAFT — FOR INTERNAL ANALYST REVIEW ONLY (NOT INVESTMENT ADVICE)

**VALUATION ANALYSIS: Mastercard Incorporated (NYSE: MA)**  
**Date:** November 28, 2026  
**Prepared for Review By:** `[ANALYST NAME — REVIEW REQUIRED]`  
**Current Price (Nov 27, 2026 Close):** **$666.96** | **12-Month Price Target:** **$660.00** (`-1.0%` price return; `+0.6%` forward dividend yield = **`-0.5%` total expected return**)  
**Standardized Rating:** **HOLD** *(Buy `>= +15.0%` | Hold `-10.0%` to `+15.0%` | Sell `<= -10.0%`)*  
**Accompanying Model:** `research/companies/MA/models/MA_Financial_Model_2026-11-28.xlsx` (9 tabs; `recalc_xlsx.py`: PASS, 1,312 formulas, 0 errors, 0 uncached; `validate_dcf.py`: PASS)

---

## 1. Executive Valuation Summary

We initiate coverage of **Mastercard Incorporated (NYSE: MA)** with a **HOLD** rating and a **12-month Price Target of $660.00** (blended unrounded fair value: **$661.83**), implying **-1.0% price downside** and **-0.5% total expected 12-month return** (including a 0.59% forward dividend yield) from the November 27, 2026 closing price of **$666.96**.

Mastercard remains one of the highest-quality structural compounders in global public equities—boasting a 5.0/5 two-sided network moat, 14.0% YoY Q3 2026 net revenue growth ($9,807M), 18.6% YoY growth in Value-Added Services & Solutions (now 41.4% of net revenue), 59.8% GAAP operating margin, and >50% ROIC. However, following a +44% rally off its 52-week low ($463.04) to near its 52-week high ($681.99) amid an elevated **4.94% 10-Year US Treasury yield**, MA currently trades at **26.5x LTM EV/EBITDA**, **22.2x FY2027E EV/EBITDA**, and **29.1x FY2027E GAAP P/E**. At these levels, the market already prices in durable ~11%–12% revenue compounding and >60% GAAP operating margins. Our disciplined 60% DCF / 40% Quality-Adjusted Comps blend yields a balanced risk/reward (`Bear: $518.97 [-22.2%]` vs. `Bull: $765.66 [+14.8%]`), warranting a **HOLD** rating while awaiting either a more attractive valuation entry point or faster-than-modeled Value-Added Services and cross-border inflection.

| Valuation Methodology | Low ($/sh) | Base ($/sh) | High ($/sh) | Weight | Weighted Base ($) | Range / Basis Definition |
|---|---:|---:|---:|---:|---:|---|
| **DCF — Perpetuity Growth** | $499.46 | $571.01 | $667.32 | 40% | $228.40 | WACC 8.57% (±50 bps), `g` = 3.50% (±25 bps) `[ASSUMPTION]` |
| **DCF — Exit EV/EBITDA Multiple** | $736.21 | $782.77 | $831.18 | 20% | $156.55 | 22.5x FY2031E EBITDA (±1.0x), WACC 8.57% (±50 bps) `[ASSUMPTION]` |
| **Trading Comps — NTM EV/EBITDA** | $645.21 | $721.80 | $798.40 | 25% | $180.45 | 21.5x–24.0x–26.5x FY2027E EBITDA (vs. Visa 24.7x) `[ASSUMPTION]` |
| **Trading Comps — NTM P/E** | $585.40 | $642.80 | $700.19 | 15% | $96.42 | 25.5x–28.0x–30.5x FY2027E GAAP EPS (vs. Visa 28.2x) `[ASSUMPTION]` |
| *52-Week Trading Range (Reference)* | *$463.04* | *$666.96* | *$681.99* | *0%* | *$0.00* | *Reference only (Yahoo Finance, 2026-11-27)* |
| **Blended 12M Target (Unrounded)** | **$596.14** | **$661.83** | **$737.79** | **100%** | **$661.83** | **Rounded to nearest $5: $660.00 (-1.0% / -0.5% Total)** |

*Source: Internal draft financial model (`MA_Financial_Model_2026-11-28.xlsx`, `Valuation Summary` tab), Mastercard Q3 2026 Form 10-Q, Yahoo Finance as of November 27, 2026. Precedent M&A transactions are assigned 0% weight because strategic acquisition of Mastercard (~$583B market cap) is not feasible/applicable.*

---

## 2. Discounted Cash Flow (DCF) Valuation

Our DCF model is linked 100% live to Mastercard's integrated 3-statement model (`Revenue Model`, `Income Statement`, `Cash Flow Statement`, `Balance Sheet`) and controlled by the single workbook-wide `Case` selector on `Scenarios`. Because the valuation date is November 28, 2026 (with 9M 2026 reported and FY2026 nearly complete), `FY2026E` serves as our current-year bridge anchor (`$37,463M` net revenue, `+14.2% YoY`, consistent with 9M 2026A `$27,482M` + Q4 2026 guidance), and our explicit 5-year DCF horizon covers **FY2027E–FY2031E**. Stock-Based Compensation (~1.8% of revenue) is treated strictly as a real economic expense within GAAP EBIT and Unlevered FCF.

### 2.1 Weighted Average Cost of Capital (WACC — Gross-Capitalization Basis)

| WACC Component | Value | Basis & Primary Citation |
|---|---:|---|
| Risk-Free Rate ($R_f$) | **4.94%** | 10-Year US Treasury Yield (`^TNX`) close 4.936% as of Nov 27, 2026 (Yahoo Finance) |
| Levered Equity Beta ($\beta$) | **0.85x** | Blume-adjusted 5Y monthly beta (raw 5Y monthly regression vs. S&P 500 = 0.714x) `[ASSUMPTION]` |
| Equity Risk Premium (ERP) | **4.50%** | Institutional implied US ERP benchmark in a ~4.9% rate regime `[ASSUMPTION]` |
| **Cost of Equity ($K_e = R_f + \beta \times \text{ERP}$)** | **8.77%** | CAPM output (`4.94% + 0.85 × 4.50% = 8.765%`) |
| Pre-Tax Cost of Debt ($K_d$) | **4.85%** | MA 2026 senior note issuance effective yields (4.50%–5.06%, Q3 2026 10-Q Note 16; Aa3/A+) |
| Normalized Marginal Tax Rate | **20.5%** | Post-Pillar 2 effective tax rate (aligned with management FY26 20%–21% guidance) `[ASSUMPTION]` |
| **After-Tax Cost of Debt** | **3.86%** | `4.85% × (1 − 20.5%) = 3.856%` |
| Market Value of Equity ($E$) | **$583,325M** | `$666.96 × 874.60M` TSM diluted shares (`871.18M` basic + `2.50M` RSUs/PSUs + `0.92M` ITM options) |
| Total Gross Debt ($D$) | **$23,938M** | Sep 30, 2026 Balance Sheet (`$1,749M` ST + `$22,189M` LT; gross basis, never net debt) |
| Preferred Stock ($P$) | **$0M** | Q3 2026 10-Q Balance Sheet (`Kp = 0.00%`) |
| **Capital Weights ($E / D / P$)** | **96.06% / 3.94% / 0.00%** | Gross capitalization `E + D + P = $607,263M` (sum = `100.00%`) |
| **Consolidated WACC** | **8.57%** | `(96.06% × 8.765%) + (3.94% × 3.856%) = 8.5715%` |

### 2.2 Explicit 5-Year Unlevered FCF Projections (Base Case, $M)

| Line Item ($M) | FY2026E (Bridge) | FY2027E | FY2028E | FY2029E | FY2030E | FY2031E |
|---|---:|---:|---:|---:|---:|---:|
| **Net Revenue** | $37,463 | $42,131 | $46,983 | $51,961 | $56,942 | $62,008 |
| *YoY Growth (%)* | *14.2%* | *12.5%* | *11.5%* | *10.6%* | *9.6%* | *8.9%* |
| **GAAP EBIT (SBC Expensed)** | $22,291 | $25,321 | $28,425 | $31,592 | $34,735 | $37,949 |
| *GAAP EBIT Margin (%)* | *59.5%* | *60.1%* | *60.5%* | *60.8%* | *61.0%* | *61.2%* |
| Less: Cash Taxes on EBIT (20.5%) | ($4,458) | ($5,191) | ($5,827) | ($6,476) | ($7,121) | ($7,780) |
| **NOPAT** | **$17,833** | **$20,130** | **$22,598** | **$25,116** | **$27,614** | **$30,170** |
| Plus: Depreciation & Amortization | $1,311 | $1,475 | $1,644 | $1,819 | $1,993 | $2,170 |
| *Memo: GAAP EBITDA* | *$23,602* | *$26,796* | *$30,069* | *$33,411* | *$36,728* | *$40,119* |
| Less: Total CapEx (4.0% of Rev) | ($1,499) | ($1,685) | ($1,879) | ($2,078) | ($2,278) | ($2,480) |
| Less: Net Working Capital & LT Incentive Outflow | ($970) | ($505) | ($528) | ($540) | ($538) | ($549) |
| **Unlevered Free Cash Flow (UFCF)** | **$16,675** | **$19,414** | **$21,835** | **$24,316** | **$26,791** | **$29,310** |
| Mid-Year Discount Period (`t - 0.5`) | — | 0.5 | 1.5 | 2.5 | 3.5 | 4.5 |
| Mid-Year Discount Factor (`WACC = 8.57%`) | — | 0.9597 | 0.8839 | 0.8141 | 0.7499 | 0.6907 |
| **PV of Explicit UFCF ($M)** | — | **$18,632** | **$19,300** | **$19,796** | **$20,090** | **$20,245** |

*Source: `MA_Financial_Model_2026-11-28.xlsx`, `DCF` tab `[ASSUMPTION]`. Sum of PV of Explicit UFCFs (FY2027E–FY2031E) = **$98,064.3M**.*

### 2.3 Terminal Value, Enterprise-to-Equity Bridge & TV Concentration Disclosure

- **Perpetuity Growth Method (Primary DCF, 40% total weight):** Applying a **`3.50%` terminal growth rate** (`<= 3.50%` institutional guardrail, reflecting long-run nominal global GDP + residual digital commerce shift) yields an undiscounted terminal value of **$598,176M** (`$29,310.3M × 1.035 / (8.5715% − 3.50%)`). Discounted consistently at mid-year `(1 + WACC)^4.5`, **PV of Terminal Value = $413,147M** and **Implied Enterprise Value = $511,211M**.
- **TV % of EV Diagnostic Disclosure:** PV of Terminal Value represents **80.8% of Enterprise Value**, above the `50%–70%` mature-company diagnostic benchmark flagged by `validate_dcf.py`. In strict accordance with institutional methodology, we **do not** manipulate WACC or terminal growth to force TV/EV inside 50%–70%. Rather, 80.8% TV concentration is the natural mathematical consequence of valuing a high-ROIC, ~11% CAGR secular compounder over a 5-year explicit horizon where Year 5 UFCF is still growing ~9% YoY. Crucially, the perpetuity TV implies a conservative end-of-year exit multiple of only **15.5x FY2031E EBITDA**—substantially below current duopoly multiples (22x–27x)—which is why we cross-check and blend with the Exit Multiple Method and Trading Comps.
- **Exit Multiple Method (Cross-Check, 20% total weight):** Applying a **22.5x FY2031E EBITDA** exit multiple (a ~9%–15% maturation discount vs. Visa's current 24.7x NTM / 27.8x LTM EV/EBITDA) yields an undiscounted TV of **$902,681M**. Discounted strictly at **end-of-year `(1 + WACC)^5` (NEVER `4.5`)**, **PV of Exit Multiple TV = $598,325M** and **Implied Enterprise Value = $696,390M**.
- **Complete Enterprise-to-Equity Bridge (Sep 30, 2026 Balance Sheet):**
  - Less: Total Gross Debt **$(23,938)M** | Less: Preferred Stock **$0M** | Less: Non-Controlling Interest **$0M** *(reported NCI is -$13M deficit / immaterial)*
  - Plus: Unrestricted Cash & Short-Term Investments **+$10,464M** (`$10,147M` cash + `$317M` ST investments; restricted cash excluded)
  - Plus: Equity Investments **+$1,671M** (`$57M` marketable + `$1,614M` nonmarketable per Q3 2026 10-Q Note 12)
  - **Net Bridge Adjustment:** **$(11,803)M** *(Note: ASC 842 operating lease liabilities are NOT deducted because GAAP EBIT/UFCF already expenses operating lease rent.)*
  - **Perpetuity Implied Equity Value:** **$499,408M** ÷ `874.60M` diluted shares = **$571.01/share** (`-14.4%` vs. `$666.96`)
  - **Exit Multiple Implied Equity Value:** **$684,587M** ÷ `874.60M` diluted shares = **$782.77/share** (`+17.4%` vs. `$666.96`)

### 2.4 DCF 5×5 Sensitivity Matrix (WACC vs. Terminal Growth — Implied Share Price $)

| WACC \ Terminal g | 3.00% | 3.25% | **3.50% (Base)** | 3.75% | 4.00% |
|---|---:|---:|---:|---:|---:|
| **7.57%** | $645.00 | $677.85 | $714.73 | $756.44 | $803.98 |
| **8.07%** | $579.92 | $606.03 | $635.00 | **$667.32** | $703.61 |
| **8.57% (Base)** | $526.54 | $547.73 | **[$571.01]** | $596.71 | $625.21 |
| **9.07%** | $481.97 | **$499.46** | $518.52 | $539.37 | $562.28 |
| **9.57%** | $444.19 | $458.83 | $474.69 | $491.90 | $510.66 |

*(Source: Live `SUMPRODUCT` sensitivity formulas on `DCF` tab, `MA_Financial_Model_2026-11-28.xlsx`, cells `DCF!B77:G82`. DCF Perpetuity Low/Base/High range at ±50 bps WACC / ±25 bps g: **`$499.46 – $571.01 – $667.32`**.)*

---

## 3. Comparable Companies Analysis

We benchmark Mastercard against **7 publicly traded global payment network and payments infrastructure peers** as of November 27, 2026 (`Comparable Companies` tab):

| Company | Ticker | Price ($) | Mkt Cap ($M) | EV ($M) | LTM Rev ($M) | EBITDA Margin | LTM EV/EBITDA | NTM EV/EBITDA | NTM P/E |
|---|---|---:|---:|---:|---:|---:|---:|---:|---:|
| **Visa Inc.** | V | $429.56 | $811,868 | $821,001 | $45,903 | 64.3% | 27.8x | 24.7x | 28.2x |
| **American Express Co.** | AXP | $316.40 | $212,162 | $212,162 | $68,200 | NM | NM | NM | 16.1x |
| **Adyen N.V. (ADR)** | ADYEY | $9.62 | $30,367 | $18,373 | $2,584 | 49.9% | 14.2x | 11.6x | 19.0x |
| **Corpay, Inc.** | CPAY | $458.30 | $29,318 | $37,940 | $5,230 | 56.7% | 12.8x | 11.2x | 14.4x |
| **PayPal Holdings, Inc.** | PYPL | $59.14 | $49,125 | $53,096 | $34,295 | 19.0% | 8.1x | 7.6x | 10.0x |
| **Global Payments Inc.** | GPN | $97.04 | $25,680 | $44,651 | $11,494 | 43.0% | 9.0x | 8.4x | 6.0x |
| **FIS** | FIS | $28.21 | $14,541 | $34,650 | $12,938 | 28.6% | 9.4x | 8.8x | 5.2x |
| **Maximum** | — | — | $811,868 | $821,001 | — | **64.3%** | **27.8x** | **24.7x** | **28.2x** |
| **75th Percentile** | — | — | $130,644 | $132,629 | — | **55.0%** | **13.9x** | **11.5x** | **17.5x** |
| **Peer Median** | — | — | **$30,367** | **$44,651** | — | **46.5%** | **11.1x** | **10.0x** | **14.4x** |
| **25th Percentile** | — | — | $27,499 | $36,295 | — | **32.2%** | **9.1x** | **8.5x** | **8.0x** |
| **Minimum** | — | — | $14,541 | $18,373 | — | **19.0%** | **8.1x** | **7.6x** | **5.2x** |
| **Mastercard (Subject)** | **MA** | **$666.96** | **$583,325** | **$595,128** | **$36,288** | **62.0%** | **26.5x** | **22.2x** | **29.1x** |

*Source: SEC 10-K/10-Q filings (V FY2026 10-K; MA/AXP/PYPL/GPN/FIS/CPAY Q3 2026 filings) & Yahoo Finance market data as of Nov 27, 2026. AXP is a regulated bank/lender with balance-sheet deposit/debt funding, so EBITDA and EV/EBITDA are properly reported as `NM`.*

### Relative Valuation Interpretation
Broader peer medians (`10.0x` NTM EV/EBITDA, `14.4x` NTM P/E) are heavily compressed by legacy/levered merchant & banking processors (`GPN`, `FIS`, `PYPL`) facing margin headwinds and lower structural moats. Mastercard's true economic peer is **Visa (`V`)**, which trades at **24.7x NTM EV/EBITDA** and **28.2x NTM P/E** with 64.3% EBITDA margins. Mastercard justifies trading near parity with Visa—our quality-adjusted multiple ranges of **21.5x–24.0x–26.5x FY2027E EBITDA** (`$645.21–$721.80–$798.40`) and **25.5x–28.0x–30.5x FY2027E GAAP EPS** (`$585.40–$642.80–$700.19`) reflect MA's superior VAS mix (41%–42% vs. V ~25%–30%) and international growth balanced against Visa's slight margin and scale edge.

---

## 4. Scenario Analysis (Bear / Base / Bull Probability-Weighted Cross-Check)

Running Cases 1, 2, and 3 through the identical 60% DCF / 40% Comps valuation framework yields a tightly aligned probability-weighted expected value of **$652.08** (`-2.2%` vs. current price), corroborating our **$660.00 Target Price** and **HOLD** rating:

| Scenario | Probability | FY25–31E Rev CAGR | FY31E EBIT Margin | DCF Perp ($/sh) | DCF Exit ($/sh) | Blended Target ($/sh) | Weighted Contrib. ($) | Implied Return |
|---|---:|---:|---:|---:|---:|---:|---:|---:|
| **Bear Case (Case = 1)** | 25% | 8.3% | 57.5% | $390.72 | $546.36 | **$518.97** | $129.74 | -22.2% |
| **Base Case (Case = 2)** | 50% | 11.2% | 61.2% | $571.01 | $782.77 | **$661.83** | $330.92 | -0.8% |
| **Bull Case (Case = 3)** | 25% | 13.5% | 63.5% | $673.30 | $1,019.26 | **$765.66** | $191.42 | +14.8% |
| **Probability-Weighted** | **100%** | — | — | — | — | — | **$652.08** | **-2.2%** |

*Source: `MA_Financial_Model_2026-11-28.xlsx`, `Scenarios` & `Valuation Summary` tabs `[ASSUMPTION]`.*

---

## 5. Key Catalysts & Risks to Price Target

### Upcoming Catalysts (Next 12 Months)
1. **Q4 2026 Earnings & Formal FY2027 Guidance (Late January 2027):** First full-year outlook under CFO Ling Hai and CBO Sachin Mehra; key focus on FY2027 VAS organic growth (>15%?) and rebate-to-gross-assessment trajectory.
2. **BVNK Stablecoin & Recorded Future Cross-Sell Traction (H1 2027):** Initial revenue/bookings disclosures demonstrating commercial monetization of BVNK on-chain settlement rails and Mastercard Threat Intelligence across enterprise banks.
3. **U.S. Interchange Litigation & Regulatory Milestones (2027):** Judicial rulings on the revised merchant interchange settlement, opt-out cases, and Congressional momentum (or lack thereof) on the Credit Card Competition Act (CCCA).
4. **Mastercard Foundation Share Restriction Expiration (May 1, 2027):** Expiration of historical transfer restrictions on the Foundation's 7.4% Class A stake (65.2M shares); orderly disposition communication will be closely monitored.
5. **10-Year US Treasury Yield Trajectory (2027):** Given MA's ~80.8% terminal value sensitivity, a 50 bps decline in 10Y Treasury yields (from 4.94% to ~4.44%) lifts our Perpetuity DCF fair value by **+$63/share (+11%)** to ~$634, potentially shifting the risk/reward back toward Buy.

### Key Upside & Downside Risks to Our $660 Target
- **Upside Risks (Why Stock Could Outperform Our HOLD):** (1) Federal Reserve / Treasury rate cuts compressing WACC toward 8.0%; (2) VAS organic growth sustaining >18%–20% through FY2028E via Recorded Future, Commerce Media, and BVNK; (3) faster-than-expected cross-border travel and agentic AI commerce monetization.
- **Downside Risks (Why Stock Could Underperform):** (1) Global consumer slowdown compressing cross-border volume growth into mid-single digits; (2) adverse CCCA legislation or U.S./EU regulatory caps on network/interchange fees; (3) escalating bank rebate competition (already +18%–21% YoY in 2026) eroding net payment network yields; (4) further rise in 10Y Treasury yields above 5.25%–5.50%.

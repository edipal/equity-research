DRAFT — FOR INTERNAL ANALYST REVIEW ONLY (NOT INVESTMENT ADVICE)

# VALUATION ANALYSIS: Monster Beverage Corporation (NASDAQ: MNST)

**Date:** November 28, 2026  
**Prepared for Review By:** [ANALYST NAME — REVIEW REQUIRED]  
**Current Share Price (Nov 27, 2026 close):** $42.59 (post-Aug 11, 2026 2-for-1 split)  
**12-Month Target Price:** **$37.50** (unrounded blended value: $37.63)  
**Implied 12-Month Total Return:** **-12.0%** (0.0% dividend yield)  
**Investment Rating:** **SELL** *(Standardized Scale: Buy >= +15.0% | Hold -10.0% to +15.0% | Sell <= -10.0%)*  
**Disciplined Entry / Margin-of-Safety Zone:** $32.00 – $34.50 (anchored to Perpetuity DCF intrinsic value of $32.04 and watchlist entry target of $34.50)

---

## 1. EXECUTIVE VALUATION SUMMARY

Monster Beverage Corporation ("MNST") is undeniably one of the highest-quality compounding franchises in global consumer staples—combining a 4.8/5 distribution moat via The Coca-Cola Company's global bottling system, surging international scale (47% of Q3 2026 net sales, +28.1% YoY), ~29%–31% GAAP operating margins, zero funded bank debt, and $4.63 billion in cash and marketable debt securities (Q3 2026 Form 10-Q, filed November 6, 2026). Our Base Case forecast actually models **above-consensus fundamentals**, projecting FY2026E revenue of $9,864.5 million (+18.9% YoY; EPS $1.16 vs. $1.15 Street) and FY2027E revenue of $10,976.7 million (+11.3% YoY; EPS $1.36 vs. $1.30 Street), scaling to $15,148.3 million revenue and $4,983.8 million GAAP EBITDA by FY2031E (8.9% 5-year CAGR [ASSUMPTION]).

**Despite this fundamental excellence, MNST's current valuation ($42.59; $84.31B diluted market cap; $79.68B enterprise value) leaves no margin of safety in a 4.94% 10-year U.S. Treasury rate environment.** At **27.9x LTM EV/EBITDA** and **31.3x FY2027E P/E**, MNST trades at a **71% EV/EBITDA premium** and **55% NTM P/E premium** to global beverage peers (median 16.3x EV/EBITDA and 20.2x NTM P/E) and at a higher EV/EBITDA multiple than mega-cap partner The Coca-Cola Company (27.4x). Blending our 5-year Discounted Cash Flow analysis (50% total weight: 30% Perpetuity Growth at $32.04 and 20% Exit EV/EBITDA at $41.25) with quality-adjusted Trading Comparables (50% total weight: 25% FY2027E EV/EBITDA at $39.65 and 25% FY2027E P/E at $39.43) yields a **Blended 12-Month Target Price of $37.50** ($37.63 unrounded), implying **-12.0% downside** and warranting a **SELL** rating under our standardized threshold (`<= -10.0%`). Our probability-weighted scenario expected value (25% Bear $28.67 / 55% Base $37.63 / 20% Bull $45.99) independently corroborates this conclusion at **$37.06 (-13.0%)**. We would look to become constructive on pullbacks into the **$32.00–$34.50** zone.

---

## 2. WEIGHTED AVERAGE COST OF CAPITAL (WACC)

Following institutional gross-capitalization conventions (`WACC` tab of `MNST_Financial_Model_2026-11-28.xlsx`), WACC is constructed on an `E + D + P` gross-capital basis (excluding cash from the denominator so net-cash companies never exhibit negative debt weights; MNST has zero preferred stock and zero non-controlling interest).

| WACC Component | Value | Basis / Primary Source |
|---|---|---|
| Risk-Free Rate ($R_f$) | **4.94%** | 10-Year U.S. Treasury yield as of Nov 27, 2026 (U.S. Treasury / FRED `DGS10`) |
| Raw 5-Year Monthly Beta | **0.51** | StockAnalysis / MarketBeat (as of Nov 23, 2026) |
| Blume-Adjusted Beta ($0.67 \beta + 0.33$) | **0.67** | Standard institutional mean-reversion adjustment `[ASSUMPTION]` |
| Equity Risk Premium (ERP) | **5.00%** | Damodaran / institutional U.S. equity risk premium `[ASSUMPTION]` |
| **Cost of Equity ($K_e$)** | **8.30%** | $4.94\% + 0.6717 \times 5.00\%$ |
| Pre-Tax Cost of Debt ($K_d$) | **6.20%** | $R_f$ (4.94%) + 126 bps investment-grade RCF spread `[ASSUMPTION]` |
| Marginal / Effective Tax Rate | **24.0%** | Projected effective tax rate (FY2024A 24.1%; 9M 2026A 24.2%) |
| **After-Tax Cost of Debt** | **4.71%** | $6.20\% \times (1 - 24.0\%)$ |
| Diluted Market Cap ($E$) | **$84,307.9M** | $42.59 × 1,979.5M TSM diluted shares (**99.995%** weight) |
| Total Gross Debt ($D$, Finance Leases) | **$4.1M** | $0 bank debt + $4.1M finance leases, Q3 2026 10-Q (**0.005%** weight) |
| Preferred Stock ($P$) | **$0.0M** | None outstanding (**0.00%** weight) |
| **Weighted Average Cost of Capital (WACC)** | **8.30%** | Gross-capitalization weighted sum (`DCF_WACC` named range) |

*Note on Beta & Rate Sensitivity:* Even if an analyst applied MNST's unadjusted raw beta of 0.51 (`WACC = 7.49%`), the Perpetuity DCF implied share price (~$37.80) would still remain ~11% below the current $42.59 share price—demonstrating that today's equity price embeds aggressive long-duration growth expectations regardless of beta methodology.

---

## 3. DISCOUNTED CASH FLOW (DCF) VALUATION

### Explicit 5-Year Unlevered Free Cash Flow Schedule (Base Case, FY2027E–FY2031E)
All explicit UFCF lines flow dynamically via live cross-sheet links from the 3-statement model (`Income Statement`, `Cash Flow Statement`, `Balance Sheet`, and `Scenarios`). Stock-Based Compensation (~1.3% of revenue) is retained as a **real economic expense** within GAAP EBIT and NOPAT (not added back). Explicit annual UFCFs are discounted using the **mid-year convention** (`t - 0.5`: `0.5, 1.5, 2.5, 3.5, 4.5`).

| Line Item ($M) | FY2026E (Base) | FY2027E (Y1) | FY2028E (Y2) | FY2029E (Y3) | FY2030E (Y4) | FY2031E (Y5) | 5Y Sum / CAGR |
|---|---|---|---|---|---|---|---|
| Net Sales | $9,864.5 | $10,976.7 | $12,051.4 | $13,116.2 | $14,147.6 | $15,148.3 | **+8.9% CAGR** |
| GAAP Operating Income (EBIT) | $2,890.3 | $3,293.0 | $3,699.8 | $4,092.2 | $4,456.5 | $4,786.9 | +10.6% CAGR |
| *EBIT Margin (%)* | *29.3%* | *30.0%* | *30.7%* | *31.2%* | *31.5%* | *31.6%* | *+230 bps* |
| Less: Cash Taxes (@ 24.0%) | ($693.7) | ($790.3) | ($887.9) | ($982.1) | ($1,069.6) | ($1,148.9) | ($4,878.8) |
| **NOPAT (EBIAT)** | **$2,196.6** | **$2,502.7** | **$2,811.8** | **$3,110.1** | **$3,386.9** | **$3,638.0** | **$15,449.6** |
| Plus: Depreciation & Amortization | $128.2 | $142.7 | $156.7 | $170.5 | $183.9 | $196.9 | $850.7 |
| Less: Capital Expenditures | ($148.0) | ($175.6) | ($192.8) | ($209.9) | ($212.2) | ($227.2) | ($1,017.7) |
| Less: Change in Net Working Capital | ($162.8) | ($158.3) | ($153.1) | ($152.2) | ($148.5) | ($145.4) | ($757.4) |
| **Unlevered Free Cash Flow (UFCF)** | **$2,014.1** | **$2,311.5** | **$2,622.6** | **$2,918.6** | **$3,210.1** | **$3,462.3** | **$14,525.1** |
| *Memo: GAAP EBITDA* | *$3,018.5* | *$3,435.7* | *$3,856.4* | *$4,262.8* | *$4,640.4* | *$4,983.8* | *+10.6% CAGR* |
| Mid-Year Discount Factor (@ 8.30%) | — | 0.9609 | 0.8873 | 0.8193 | 0.7565 | 0.6986 | — |
| **PV of Explicit UFCF ($M)** | — | **$2,221.2** | **$2,327.0** | **$2,391.2** | **$2,428.6** | **$2,418.6** | **$11,786.5** |

*Source: Internal draft financial model (`MNST_Financial_Model_2026-11-28.xlsx`, `DCF` tab), anchored to FY2025 10-K & Q3 2026 10-Q. All forward figures `[ASSUMPTION]`.*

### Terminal Value, Full Equity Bridge & Diagnostic Disclosure
- **Method A — Perpetuity Growth Method (Primary DCF, 30% Target Weight):** Applying a **3.00% terminal growth rate** (`g`, reflecting global emerging-market energy tailwinds while remaining strictly below WACC and the 4.94% 10Y Treasury yield) yields undiscounted Terminal Value of **$67,308.4 million** (`$3,462.3M × 1.03 / (8.30% - 3.00%)`), or an implied terminal exit multiple of **13.5x FY2031E EBITDA**. Discounted consistently on a mid-year perpetuity basis at `(1 + 8.30%)^4.5`, PV of Terminal Value equals **$47,018.0 million**, resulting in **Implied Enterprise Value of $58,804.5 million**.
  - *TV Concentration Diagnostic Disclosure:* PV of Terminal Value represents **80.0% of Enterprise Value**, above the 50%–70% mature-company diagnostic benchmark (triggering a standard disclosure warning in `validate_dcf.py`). Consistent with institutional discipline, **we did NOT artificially tune WACC or `g` to force TV/EV below 70%**: for a structurally high-growth, asset-light international compounder expanding ~9% annually through Year 5, ~80% TV concentration is economically normal and is transparently cross-checked below against Exit Multiple DCF and Trading Comparables.
- **Method B — Exit EV/EBITDA Multiple Cross-Check (20% Target Weight):** Applying a **19.5x terminal exit multiple** to FY2031E GAAP EBITDA ($4,983.8M)—representing a premium to current beverage peer median (16.3x) and 75th percentile (17.5x) to acknowledge MNST's superior margin/ROIC profile, yet a disciplined compression from today's 27.9x as growth matures toward 7%—yields undiscounted TV of **$97,183.9 million**. Discounted strictly on an **end-of-year** basis at `(1 + 8.30%)^5.0`, PV of Exit Multiple TV equals **$65,235.8 million**, resulting in **Implied Enterprise Value of $77,022.3 million** (implying a 4.57% perpetuity growth rate, underscoring how elevated a ~20x terminal multiple is in a 5% rate world).
- **Complete Enterprise-to-Equity Value Bridge (Q3 2026 Actuals, Sep 30, 2026):**
  - Less: Total Gross Debt (Finance Leases; $0 bank debt; ASC 842 operating leases NOT deducted as rent is expensed in EBIT): **($4.1M)**
  - Less: Preferred Stock ($0.0M) & Non-Controlling Interest ($0.0M): **$0.0M**
  - Plus: Cash & Equivalents ($2,148.4M) + Short-Term Investments ($1,555.9M): **+$3,704.3M**
  - Plus: Long-Term Marketable Debt Securities (U.S. Treasuries & IG corporate bonds, Q3 2026 10-Q Note 4): **+$927.0M**
  - **Total Net Cash Addition:** **+$4,627.2M**
  - **TSM Fully Diluted Shares:** `1,957.5M` basic + `4.0M` unvested RSUs/PSUs + `18.0M` net TSM ITM options (`36.2M` options @ `$21.40` WAEP) = **`1,979.5M`** (reconciling closely to Q3 2026 10-Q actual diluted average of `1,980.1M`).
  - **Implied Share Price — Perpetuity Growth DCF:** `$63,431.7M / 1,979.5M` = **`$32.04`** (**`-24.8%`** vs. `$42.59`).
  - **Implied Share Price — Exit Multiple DCF:** `$81,649.5M / 1,979.5M` = **`$41.25`** (**`-3.2%`** vs. `$42.59`).

### Centered 5×5 DCF Sensitivity Table (Perpetuity Method — Implied Share Price, $)

| WACC \ Terminal `g` | 2.50% | 2.75% | **3.00% (Base)** | 3.25% | 3.50% |
|---|---|---|---|---|---|
| **7.30%** (-100 bps) | $35.65 | $37.21 | $38.96 | $40.92 | $43.15 |
| **7.80%** (-50 bps) | $32.50 | $33.75 | $35.14 | $36.68 | $38.40 |
| **8.30% (Base)** | $29.89 | $30.92 | **[$32.04]** | $33.28 | $34.65 |
| **8.80%** (+50 bps) | $27.70 | $28.55 | $29.48 | $30.49 | $31.60 |
| **9.30%** (+100 bps) | $25.83 | $26.55 | $27.33 | $28.17 | $29.08 |

*Source: `MNST_Financial_Model_2026-11-28.xlsx`, `DCF` tab (live `SUMPRODUCT` sensitivity formulas; center cell `$32.04` matches Base DCF exactly).*

**Key Takeaway from Sensitivity Grid:** Only in the extreme upper-right corner (`WACC = 7.30%` combined with `g = 3.50%`) does Perpetuity DCF reach `$43.15`—barely above today's `$42.59` price—confirming that current market pricing leaves virtually zero downside cushion against interest-rate or growth normalization.

---

## 4. COMPARABLE COMPANIES ANALYSIS

We benchmark MNST against **seven global NARTD beverage and high-margin consumer staples peers** (`KO`, `PEP`, `KDP`, `CELH`, `CCEP`, `MDLZ`, `PG`), using market data as of **November 27, 2026** and latest SEC filings (`Comparable Companies` tab):

| Company (Ticker) | Share Price | Mkt Cap ($B) | EV ($B) | LTM Rev ($B) | LTM EBITDA ($B) | Gross Margin | Op. Margin | EV / LTM Rev | EV / LTM EBITDA | NTM P/E |
|---|---|---|---|---|---|---|---|---|---|---|
| The Coca-Cola Co. (KO) | $97.40 | $420.8 | $448.0 | $51.05 | $16.36 | 62.0% | 30.0% | 8.8x | 27.4x | 28.0x |
| PepsiCo, Inc. (PEP) | $144.60 | $197.1 | $238.0 | $98.20 | $19.20 | 54.0% | 16.0% | 2.4x | 12.4x | 16.8x |
| Keurig Dr Pepper (KDP) | $35.45 | $50.6 | $87.9 | $23.10 | $5.40 | 50.0% | 18.0% | 3.8x | 16.3x | 14.0x |
| Celsius Holdings (CELH) | $30.21 | $7.6 | $9.3 | $3.20 | $0.70 | 48.0% | 21.0% | 2.9x | 13.3x | 18.1x |
| Coca-Cola Europacific (CCEP) | $118.06 | $51.8 | $63.0 | $21.40 | $3.50 | 36.0% | 14.0% | 2.9x | 18.0x | 21.3x |
| Mondelez Int'l (MDLZ) | $67.77 | $85.8 | $106.5 | $39.90 | $7.20 | 34.0% | 15.0% | 2.7x | 14.8x | 20.2x |
| Procter & Gamble (PG) | $172.86 | $400.7 | $425.2 | $87.90 | $25.10 | 51.0% | 25.0% | 4.8x | 16.9x | 23.3x |
| **Maximum** | — | **$420.8** | **$448.0** | **$98.20** | **$25.10** | **62.0%** | **30.0%** | **8.8x** | **27.4x** | **28.0x** |
| **75th Percentile** | — | **$298.9** | **$331.6** | **$69.48** | **$17.78** | **52.5%** | **23.0%** | **4.3x** | **17.5x** | **22.3x** |
| **Median** | — | **$85.8** | **$106.5** | **$39.90** | **$7.20** | **50.0%** | **18.0%** | **2.9x** | **16.3x** | **20.2x** |
| **25th Percentile** | — | **$51.2** | **$75.5** | **$22.25** | **$4.45** | **42.0%** | **15.5%** | **2.8x** | **14.0x** | **17.5x** |
| **Minimum** | — | **$7.6** | **$9.3** | **$3.20** | **$0.70** | **34.0%** | **14.0%** | **2.4x** | **12.4x** | **14.0x** |
| **Monster Beverage (MNST)** | **$42.59** | **$84.3** | **$79.7** | **$9.58** | **$2.85** | **55.3%** | **28.5%** | **8.3x** | **27.9x** | **31.3x** |
| *MNST Prem./(Disc.) vs. Median* | — | — | — | — | — | *+530 bps* | *+1,050 bps* | *+182%* | *+71%* | *+55%* |

*Source: Market data as of Nov 27, 2026 & latest SEC filings (`Comparable Companies` tab).*

### Quality-Adjusted Comps Implied Valuation (FY2027E NTM Basis)
Monster clearly merits a structural valuation premium over peer medians (16.3x EV/EBITDA; 20.2x P/E) given its ~2x faster top-line growth (~11.3% FY2027E vs. peers ~4%–5%), superior 30.0% FY2027E operating margin (matching KO), asset-light 1.6% CapEx intensity, and $4.63B net-cash balance sheet. However, direct energy peer **Celsius Holdings (`CELH`)** trades at just **13.3x EV/EBITDA and 18.1x NTM P/E** following U.S. competitive volatility, while **KO** trades at **27.4x EV/EBITDA and 28.0x NTM P/E** with greater multi-category diversification and a 2.1% dividend yield. Accordingly, we apply quality-adjusted forward multiples:
- **EV / FY2027E EBITDA (`$3,435.7M` + `$4,627.2M` net cash):** Low `17.5x` (peer 75th pct) → **$32.66** | Base **`21.5x`** (+23% premium to 75th pct; -21% discount to KO LTM) → **$39.65** | High `25.0x` → **$45.73** `[ASSUMPTION]`.
- **FY2027E NTM P/E (`$1.36` split-adjusted EPS):** Low `22.3x` (peer 75th pct) → **$30.31** | Base **`29.0x`** (modest premium to KO's 28.0x for faster EPS growth) → **$39.43** | High `33.5x` → **$45.55** `[ASSUMPTION]`.

---

## 5. VALUATION RECONCILIATION, TARGET PRICE & SCENARIOS

### Blended 12-Month Price Target Reconciliation

| Valuation Methodology | Low ($) | Base ($) | High ($) | Weight | Weighted Base ($) |
|---|---|---|---|---|---|
| DCF Analysis — Perpetuity Growth (Mid-Year; WACC 8.30%, `g` 3.00%) | $28.55 | $32.04 | $36.68 | 30% | $9.61 |
| DCF Analysis — Exit EV/EBITDA (End-of-Year; 19.5x FY31E EBITDA) | $37.12 | $41.25 | $45.55 | 20% | $8.25 |
| Trading Comps — EV / FY2027E EBITDA (17.5x–21.5x–25.0x) | $32.66 | $39.65 | $45.73 | 25% | $9.91 |
| Trading Comps — FY2027E NTM P/E (22.3x–29.0x–33.5x) | $30.31 | $39.43 | $45.55 | 25% | $9.86 |
| Precedent Beverage M&A Cross-Check (20x–24x LTM EBITDA)* | $31.17 | $34.06 | $36.94 | 0% | $0.00 |
| 52-Week Trading Range Reference ($35.43–$50.17) | $35.43 | $42.59 | $50.17 | 0% | $0.00 |
| **Blended 12-Month Target Price (Unrounded)** | **$31.73** | **$37.63** | **$42.93** | **100%** | **$37.63** |
| **12-Month Target Price (Rounded to Nearest $0.50)** | — | **$37.50** | — | — | **-12.0% → SELL** |

*\*Precedent M&A assigned 0% weight as near-term control buyout is unlikely given TCCC's 20.9% strategic stake and MNST's $84B equity value.*

### Probability-Weighted Scenario Cross-Check (Bear / Base / Bull)

| Scenario | Prob. | FY26E–31E Rev CAGR | FY31E GM / EBITDA Margin | FY31E Diluted EPS | DCF Perp / Exit ($) | Blended Target ($) | Weighted Contrib. | Implied Return |
|---|---|---|---|---|---|---|---|---|
| **Bear Case (Case 1)** | 25% | +5.3% | 53.0% / 27.3% | $1.49 | $21.55 / $25.63 | **$28.67** | $7.17 | -32.7% |
| **Base Case (Case 2)** | 55% | +8.9% | 56.0% / 32.9% | $2.14 | $32.04 / $41.25 | **$37.63** | $20.70 | -11.6% |
| **Bull Case (Case 3)** | 20% | +11.6% | 57.8% / 36.1% | $2.68 | $42.73 / $57.24 | **$45.99** | $9.20 | +8.0% |
| **Expected Value** | **100%** | — | — | — | — | **$37.06** | **$37.06** | **-13.0%** |

*Verify arithmetic: $0.25 \times \$28.67 + 0.55 \times \$37.63 + 0.20 \times \$45.99 = \$7.1675 + \$20.6965 + \$9.1980 = \$37.062$ (exact match to `Valuation Summary!C27`).*

---

## 6. KEY CATALYSTS & RISKS TO OUR SELL RATING

### Upcoming Catalysts (Next 12 Months)
1. **Q4 2026 Earnings & Full-Year 2026 Results (~Feb 25, 2027):** First quarterly test of the **November 1, 2026 U.S. frontline price increase**—will validate whether domestic price realization offsets Midwest aluminum tariff inflation and international mix dilution on gross margin (54.7% in Q3 2026).
2. **Rodney Sacks Employee Retirement (Dec 31, 2026) & Post-Founder Governance Transition:** Investors will watch for any strategic or operational shifts as co-founder Rodney Sacks concludes his formal advisory role and Hilton Schlosberg (age 73) leads alongside regional CEOs Rob Gehring and Guy Carling.
3. **2027 Innovation Rollout & FLRT™ U.S. Velocity (H1 2027):** Retail scanner performance of Monster's female-focused wellness brand FLRT™ and Ultra extensions against Alani Nu (+56% retail sales in Q2 2026) and KDP's Ghost/C4.
4. **Capital Allocation Deployment ($800M Buyback Authorization + $4.63B Cash Pile):** Pace of share repurchases under the August 2024 ($300M remaining) and May 2026 ($500M remaining) authorizations, or announcement of an accelerated repurchase / second tender offer.

### Upside Risks to Our Sell Rating (What Could Prove Us Wrong)
1. **Sustained >15% International & Emerging-Market Hypergrowth:** If EMEA, India, China, and Latin America compound well above our 12%–15% Base trajectory (mirroring our Bull Case 11.6% consolidated CAGR), EBITDA could exceed $6.2B by FY2031E, lifting fair value to ~$46.00 (+8% upside).
2. **Sharp Decline in 10-Year Treasury Yields (Rate Tailwind):** A 100 bps drop in U.S. 10-year yields from 4.94% toward ~3.94% would reduce MNST's WACC from 8.30% to ~7.30%, adding ~$6.90/share (+21%) to Perpetuity DCF value alone (`$38.96` at `g = 3.0%`).
3. **Faster-Than-Modeled Gross Margin Recovery (>57%) or Major Accretive Tender Offer:** Aluminum tariff relief paired with sticky Nov 2026 U.S. pricing could drive gross margins back above 57%, while deploying $3B–$4B of excess net cash into an accretive share repurchase would boost EPS by 4%–5%.

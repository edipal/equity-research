# DRAFT — FOR INTERNAL ANALYST REVIEW ONLY (NOT INVESTMENT ADVICE)

# VALUATION ANALYSIS: Insulet Corporation (NASDAQ: PODD)

**Date:** November 30, 2026  
**Valuation / Market Anchor Date:** November 27, 2026  
**Prepared for Review By:** `[ANALYST NAME — REVIEW REQUIRED]`  
**Model Reference:** `research/companies/PODD/models/PODD_Financial_Model_2026-11-30.xlsx` (Recalculated via LibreOffice; 1,344 live formulas, 0 errors, `validate_dcf.py` PASS)

---

## EXECUTIVE VALUATION SUMMARY

| Headline Metric | Value | Source / Basis |
|---|---|---|
| **Investment Rating** | **Buy** | Standardized scale: Buy (`>= +15.0%`), Hold (`-10.0%` to `+15.0%`), Sell (`<= -10.0%`) |
| **12-Month Target Price** | **\$231.00** *(Unrounded: \$231.36)* | 50% Perpetuity DCF + 30% FY27E EV/EBITDA + 20% FY27E EV/Revenue |
| **Current Share Price** | **\$138.90** | NASDAQ Close as of November 27, 2026 (Yahoo Finance) |
| **Implied 12-Month Return** | **+66.3%** *(Unrounded: +66.6%)* | `(\$231.00 / \$138.90) - 1` (0.0% dividend yield) |
| **52-Week Trading Range** | **\$126.40 – \$325.00** | Yahoo Finance as of November 27, 2026 (-57.3% below 52W high) |
| **Fully Diluted Shares (TSM)** | **69.97M** | 69.371M basic (Oct 27, 2026 10-Q) + 0.600M RSUs/PSUs + 0.000M ITM options |
| **Market Capitalization** | **\$9,719.0M** | `\$138.90 × 69.971M` diluted shares |
| **Total Gross Debt / Cash** | **\$962.1M / \$584.4M** | Q3 2026 Form 10-Q Balance Sheet (Net Debt: \$377.7M; Preferred/NCI: \$0.0M) |
| **Current Enterprise Value** | **\$10,096.7M** | `\$9,719.0M + \$962.1M - \$584.4M` (3.2x LTM Rev; 14.6x LTM GAAP EBITDA) |
| **WACC / Terminal Growth (`g`)** | **9.70% / 3.00%** | Gross-cap WACC (`Rf 4.94%`, `β 1.05`, `ERP 5.00%`, `Kd 6.20%`); Base `g = 3.00%` |
| **Scenario Range (Bear / Base / Bull)** | **\$160.20 / \$231.36 / \$299.11** | Probability-Weighted Expected Value: **\$230.68** (+66.1%) |

### Key Valuation Takeaways
1. **Severe Quality/Governance De-Rating Disconnect:** Insulet shares have declined **57.3%** from their 52-week high (\$325.00) to \$138.90 following the March and May 2026 voluntary cannula medical device corrections (MDCs), the July 2026 `Hu v. Insulet` securities class action, and CFO transition optics. Yet operationally, 9M 2026 revenue surged **+25.0% YoY** (\$2,405.4M), Q3 2026 GAAP gross margin hit a record **75.1%** (74.2% adj.), and management reaffirmed FY2026 GAAP revenue growth guidance of **22%–23%** on November 24, 2026 while launching a **\$1.0 billion share repurchase program** (\$400M planned in Q4 2026).
2. **Deep Discount to Intrinsic Cash Flow Value:** At \$138.90, PODD trades at just **3.2x LTM EV/Revenue** (2.6x FY27E) and **14.6x LTM GAAP EBITDA** (9.8x FY27E)—a dramatic discount to Diabetes & High-Growth MedTech peers (LTM medians: **4.7x EV/Revenue** and **18.3x EV/EBITDA**) despite growing roughly twice as fast with a 72%–75% gross margin profile. Our primary perpetuity DCF—strictly expensing Stock-Based Compensation (SBC) in GAAP EBIT and UFCF and applying a 9.70% WACC—yields **\$236.97/share** (+70.6%).
3. **Tight Multi-Methodology Convergence & Asymmetric Risk/Reward:** Blending our Perpetuity DCF (\$236.97, 50% weight), FY27E EV/GAAP EBITDA Comps (\$223.68 at 15.5x, 30% weight), and FY27E EV/Revenue Comps (\$228.84 at 4.2x, 20% weight) generates a 12-month Target Price of **\$231.00** (+66.3%), closely corroborated by our probability-weighted scenario expected value of **\$230.68** and Forward P/E cross-check (\$217.16 at 22.0x FY27E GAAP EPS of \$9.87). Even under our Bear Case DCF (10.4% Rev CAGR, 22.7% terminal EBIT margin, 2.50% `g`), intrinsic value stands at **\$130.51/share** (-6.0% downside), framing a compelling ~11:1 upside-to-downside skew.

---

## 1. FINANCIAL PROJECTION SUMMARY (BASE CASE)

Our 3-statement financial model projects full fiscal years **FY2026E–FY2031E** anchored on FY2025A actuals (Form 10-K filed February 18, 2026) and 9M 2026 actuals / reaffirmed FY2026 guidance (Q3 2026 Form 10-Q & Form 8-K, November 4 & November 24, 2026). Because 11 months of FY2026 have elapsed as of November 27, 2026, our DCF explicitly discounts the five full forward fiscal years **FY2027E–FY2031E** to eliminate double-counting of FY2026 cash flows. All forward estimates are analyst projections `[ASSUMPTION]`.

| Metric (\$M, except per share) | FY2023A | FY2024A | FY2025A | LTM Q3'26A | FY2026E | FY2027E | FY2028E | FY2029E | FY2030E | FY2031E |
|---|---:|---:|---:|---:|---:|---:|---:|---:|---:|---:|
| **U.S. Omnipod** | 1,251.0 | 1,509.3 | 1,919.8 | 2,197.9 | 2,265.4 | 2,616.5 | 2,969.7 | 3,311.2 | 3,642.4 | 3,952.0 |
| **International Omnipod** | 410.1 | 523.4 | 754.3 | 974.9 | 1,022.1 | 1,267.4 | 1,508.2 | 1,741.9 | 1,959.7 | 2,165.5 |
| **Drug Delivery** | 36.0 | 38.9 | 34.1 | 16.5 | 20.5 | 18.4 | 17.5 | 17.5 | 17.5 | 17.5 |
| **Total Revenue** | **1,697.1** | **2,071.6** | **2,708.1** | **3,189.3** | **3,307.9** | **3,902.3** | **4,495.4** | **5,070.7** | **5,619.5** | **6,134.9** |
| *YoY Revenue Growth (%)* | *N/A* | *22.1%* | *30.7%* | *17.8%* | *22.1%* | *18.0%* | *15.2%* | *12.8%* | *10.8%* | *9.2%* |
| **GAAP Gross Profit** | 1,159.9 | 1,445.7 | 1,939.9 | 2,292.4 | 2,394.9 | 2,868.2 | 3,326.6 | 3,772.6 | 4,203.4 | 4,601.2 |
| *GAAP Gross Margin (%)* | *68.3%* | *69.8%* | *71.6%* | *71.9%* | *72.4%* | *73.5%* | *74.0%* | *74.4%* | *74.8%* | *75.0%* |
| **GAAP Operating Income (EBIT)** | **220.1** | **308.9** | **473.8** | **587.9** | **658.3** | **897.5** | **1,132.8** | **1,374.2** | **1,629.7** | **1,840.5** |
| *GAAP Operating Margin (%)* | *13.0%* | *14.9%* | *17.5%* | *18.4%* | *19.9%* | *23.0%* | *25.2%* | *27.1%* | *29.0%* | *30.0%* |
| **GAAP EBITDA (SBC Expensed)** | **292.9** | **389.7** | **564.2** | **693.4** | **770.7** | **1,034.1** | **1,294.7** | **1,551.6** | **1,820.7** | **2,042.9** |
| *GAAP EBITDA Margin (%)* | *17.3%* | *18.8%* | *20.8%* | *21.7%* | *23.3%* | *26.5%* | *28.8%* | *30.6%* | *32.4%* | *33.3%* |
| **Memo: SBC (Embedded in OpEx)** | 48.4 | 69.3 | 62.7 | 81.8 | 82.7 | 93.7 | 103.4 | 111.6 | 118.0 | 122.7 |
| **GAAP Net Income** | **206.4** | **418.3** | **247.2** | **428.8** | **499.7** | **671.8** | **860.2** | **1,064.0** | **1,284.9** | **1,478.3** |
| **GAAP Diluted EPS (\$)** | **\$2.94** | **\$5.78** | **\$3.48** | **\$6.15** | **\$7.21** | **\$9.87** | **\$12.84** | **\$16.09** | **\$19.65** | **\$22.83** |
| **Cash from Operations (CFO)** | 145.7 | 430.2 | 569.3 | 509.0 | 599.3 | 844.3 | 1,074.9 | 1,294.6 | 1,548.6 | 1,751.5 |
| **Capital Expenditures** | (75.6) | (124.9) | (191.6) | (249.0) | (215.0) | (214.6) | (215.8) | (223.1) | (224.8) | (233.1) |
| **Levered Free Cash Flow** | **70.1** | **305.3** | **377.7** | **260.0** | **384.3** | **629.6** | **859.1** | **1,071.5** | **1,323.8** | **1,518.4** |
| *Unlevered FCF (DCF Basis)* | *—* | *—* | *—* | *—* | *—* | **545.3** | **752.1** | **937.3** | **1,158.3** | **1,316.2** |

*(Source: FY2025 Form 10-K, Q3 2026 Form 10-Q, and `PODD_Financial_Model_2026-11-30.xlsx` `[ASSUMPTION]` for FY2026E–FY2031E. Note: FY2024 GAAP Net Income included a one-time \$179.4M DTA valuation allowance release; FY2025 included a \$123.9M convertible debt extinguishment loss.)*

---

## 2. DISCOUNTED CASH FLOW (DCF) VALUATION

### A. Weighted Average Cost of Capital (WACC) Build

We calculate WACC using **gross-capitalization weights** (`Market Cap + Total Gross Debt + Preferred Stock`, strictly bounded `0%–100%`, summing to `100.00%`; excluding operating leases under ASC 842 since lease rent is expensed in EBIT/UFCF).

| WACC Component | Value | Source / Methodology |
|---|---:|---|
| Risk-Free Rate (`Rf`) | **4.94%** | 10-Year U.S. Treasury yield (`^TNX`, 4.936%) close as of November 27, 2026 |
| Equity Beta (`β`) | **1.05** | Yahoo Finance 5-Year Monthly Beta vs. S&P 500 (`peers_yf.json`) |
| Equity Risk Premium (`ERP`) | **5.00%** | Institutional U.S. large-cap implied ERP (`[ASSUMPTION]`) |
| **Cost of Equity (`Ke`)** | **10.19%** | `4.94% + 1.05 × 5.00%` |
| Pre-Tax Cost of Debt (`Kd`) | **6.20%** | Blended YTM across 6.50% Senior Notes due 2033 & swapped TLB (~5.22%) (`[ASSUMPTION]`) |
| Marginal Tax Rate (`t`) | **23.00%** | 21.0% U.S. Federal statutory + 2.0% state net of federal benefit (`[ASSUMPTION]`) |
| **After-Tax Cost of Debt (`Kd(1-t)`)** | **4.77%** | `6.20% × (1 - 23.00%)` |
| Market Capitalization (`E`) | \$9,719.0M | **90.99%** gross-capitalization weight (`\$138.90 × 69.971M` diluted shares) |
| Total Gross Debt (`D`) | \$962.1M | **9.01%** gross-capitalization weight (Q3 2026 BS: \$19.1M current + \$943.0M LT) |
| Preferred Stock (`P`) | \$0.0M | **0.00%** gross-capitalization weight |
| **Weighted Average Cost of Capital (WACC)** | **9.70%** | `(90.99% × 10.19%) + (9.01% × 4.77%) = 9.27% + 0.43%` |

### B. Explicit 5-Year UFCF, Terminal Value & Enterprise-to-Equity Bridge

- **SBC Discipline:** Stock-based compensation (\$93.7M in FY27E rising to \$122.7M in FY31E, ~2.0%–2.4% of revenue) is **strictly expensed** inside GAAP EBIT and NOPAT—it is NOT added back to UFCF.
- **Discounting Conventions:** Explicit FY2027E–FY2031E UFCFs are discounted on a **mid-year convention** (`t = 0.5, 1.5, 2.5, 3.5, 4.5`). Perpetuity Growth Terminal Value (`g = 3.00%`, strictly `<= 3.50%` and `< WACC`) is consistently discounted at mid-year `N - 0.5 = 4.5`. Our Exit Multiple cross-check (`13.0x` FY31E GAAP EBITDA) is discounted strictly at **end-of-year `N = 5.0`**.
- **Terminal Value Concentration Disclosure:** Under Base Case assumptions (`WACC = 9.70%`, `g = 3.00%`), PV of Terminal Value represents **78.6% of Enterprise Value**, above the 50%–70% mature-company diagnostic band. In accordance with institutional discipline, we **do not** artificially tune WACC or `g` to force TV/EV below 70%; the 78.6% concentration reflects Insulet's elevated near-term reinvestment (Costa Rica/Malaysia CapEx + working capital) and secular double-digit compounding runway in Type 2 and international diabetes markets. Cross-checking implied terminal value confirms conservative economics: our perpetuity TV implies an exit multiple of just **9.9x FY31E GAAP EBITDA**—well below the current MedTech peer median of 18.3x and our 13.0x Exit Multiple DCF cross-check (**\$285.29/share**).

| DCF Valuation Bridge (Base Case, \$M) | Perpetuity Growth (Primary) | Exit Multiple (Cross-Check) |
|---|---:|---:|
| PV of Explicit 5-Year UFCFs (FY27E–FY31E, mid-year) | \$3,624.2 | \$3,624.2 |
| Terminal Year Metric (FY31E UFCF / FY31E GAAP EBITDA) | \$1,316.2 | \$2,042.9 |
| Terminal Parameter (`g = 3.00%` / `13.0x Exit Multiple`) | 3.00% | 13.0x |
| Undiscounted Terminal Value | \$20,227.7 | \$26,558.0 |
| PV of Terminal Value (`t = 4.5` Perp / `t = 5.0` Exit) | \$13,334.6 | \$16,715.5 |
| **Implied Enterprise Value (\$M)** | **\$16,958.8** | **\$20,339.8** |
| *Terminal Value % of EV / Implied FY31E Exit Multiple* | *78.6% / 9.9x* | *82.2% / 13.0x* |
| Less: Total Gross Debt (Q3 2026A BS Carrying) | (962.1) | (962.1) |
| Less: Preferred Stock & Non-Controlling Interest | 0.0 | 0.0 |
| Plus: Cash & Cash Equivalents (Q3 2026A BS) | 584.4 | 584.4 |
| Plus: Non-Operating Equity Investments *(conservative \$0)* | 0.0 | 0.0 |
| **Implied Equity Value (\$M)** | **\$16,581.1** | **\$19,962.1** |
| Fully Diluted Shares (TSM, M) | 69.971 | 69.971 |
| **Implied Share Price (\$)** | **\$236.97** | **\$285.29** |
| **Implied Upside vs. \$138.90 Spot** | **+70.6%** | **+105.4%** |

### C. Live 5×5 Sensitivity Analysis (`WACC × Terminal Growth Rate g`)

*(Every cell recalculates the full DCF dynamically via live `SUMPRODUCT` formulas in `DCF!B64:G69`; center cell `\$236.97` matches Base DCF to `\$0.00`.)*

| WACC \ Terminal Growth (`g`) | 2.00% | 2.50% | **3.00% (Base)** | 3.50% | 4.00% |
|---|---:|---:|---:|---:|---:|
| **8.70%** (-100 bps) | \$244.38 | \$261.28 | \$281.14 | \$304.81 | \$333.53 |
| **9.20%** (-50 bps) | \$226.32 | \$240.64 | \$257.27 | **\$276.81** | \$300.11 |
| **9.70% (Base)** | \$210.62 | \$222.88 | **[\$236.97]** | \$253.33 | \$272.57 |
| **10.20%** (+50 bps) | \$196.84 | **\$207.44** | \$219.51 | \$233.38 | \$249.48 |
| **10.70%** (+100 bps) | \$184.66 | \$193.89 | \$204.32 | \$216.20 | \$229.85 |

Our `±50 bps` WACC / `±50 bps` `g` core DCF range is **\$207.44 – \$236.97 – \$276.81**. Notably, even at the most punitive stress corner (`10.70%` WACC and `2.00%` `g`), implied intrinsic value is **\$184.66/share**—still **+32.9% above** the November 27, 2026 close of \$138.90.

---

## 3. COMPARABLE COMPANY ANALYSIS (TRADING COMPS)

We benchmark Insulet against **10 public Diabetes & High-Growth MedTech peers** (`DXCM`, `MMED`, `TNDM`, `BBNX`, `ISRG`, `EW`, `SYK`, `BSX`, `ABT`, `MDT`) using consistent EV construction (`Market Cap + Gross Debt - Cash`) and `"NM"` guards for negative-EBITDA peers (`TNDM`, `BBNX`) so quartile statistics are uncorrupted.

| Company (Ticker) | Price (\$) | Mkt Cap (\$M) | EV (\$M) | LTM Rev (\$M) | Rev Gr % | Gross Margin | EBITDA Margin | EV / LTM Rev | EV / LTM EBITDA |
|---|---:|---:|---:|---:|---:|---:|---:|---:|---:|
| DexCom (`DXCM`) | \$82.51 | 30,772 | 30,347 | 5,104 | 11.2% | 63.4% | 29.4% | 5.9x | 20.2x |
| MiniMed Group (`MMED`) | \$18.92 | 5,323 | 5,175 | 3,292 | 9.3% | 57.0% | 9.6% | 1.6x | 16.3x |
| Tandem Diabetes (`TNDM`) | \$17.77 | 1,240 | 1,534 | 1,076 | 13.8% | 56.6% | -0.7% | 1.4x | NM |
| Beta Bionics (`BBNX`) | \$16.16 | 879 | 645 | 127 | 30.3% | 58.6% | -70.6% | 5.1x | NM |
| Intuitive Surgical (`ISRG`) | \$428.83 | 148,651 | 144,608 | 11,578 | 21.7% | 66.6% | 38.6% | 12.5x | 32.3x |
| Edwards Lifesciences (`EW`) | \$104.94 | 60,341 | 56,400 | 6,675 | 10.5% | 78.0% | 31.4% | 8.4x | 26.9x |
| Stryker (`SYK`) | \$326.80 | 124,410 | 136,572 | 26,300 | 7.6% | 65.7% | 28.6% | 5.2x | 18.2x |
| Boston Scientific (`BSX`) | \$44.80 | 64,936 | 76,280 | 21,070 | 1.4% | 68.0% | 26.4% | 3.6x | 13.7x |
| Abbott Labs (`ABT`) | \$106.23 | 183,984 | 211,124 | 48,229 | 14.5% | 57.2% | 23.8% | 4.4x | 18.4x |
| Medtronic (`MDT`) | \$94.74 | 121,186 | 140,520 | 37,945 | 4.5% | 65.1% | 28.0% | 3.7x | 13.2x |
| **Maximum** | — | — | — | — | **30.3%** | **78.0%** | **38.6%** | **12.5x** | **32.3x** |
| **75th Percentile** | — | — | — | — | **14.3%** | **66.4%** | **29.2%** | **5.8x** | **21.9x** |
| **Peer Median** | — | — | — | — | **10.9%** | **64.3%** | **27.2%** | **4.7x** | **18.3x** |
| **25th Percentile** | — | — | — | — | **8.0%** | **57.5%** | **13.2%** | **3.6x** | **15.7x** |
| **Minimum** | — | — | — | — | **1.4%** | **56.6%** | **-70.6%** | **1.4x** | **13.2x** |
| **Insulet (`PODD`) — Spot** | **\$138.90** | **9,719** | **10,097** | **3,189** | **22.1%** | **71.9%** | **21.7%** | **3.2x** | **14.6x** |

*(Source: Yahoo Finance `peers_yf.json` as of November 30, 2026; PODD linked to `PODD_Financial_Model_2026-11-30.xlsx` at November 27, 2026 spot close \$138.90; PODD Rev Growth shows FY26E guided +22.1%.)*

### Applied Multiple Justification (Deliberate Overhang Discount)
Despite outgrowing the peer median by >1,100 bps (+22.1% FY26E / +18.0% FY27E vs. 10.9% peer median) with superior gross margins (71.9% LTM / 73.5% FY27E vs. 64.3% median), we apply **discounted** forward multiples relative to LTM peer medians to reflect temporary governance, MDC quality, and `Hu v. Insulet` litigation overhangs:
- **FY2027E EV / GAAP EBITDA (`13.0x / 15.5x / 18.0x` on \$1,034.1M):** Applying 15.5x (~15% discount to the 18.3x LTM peer median) yields EV of \$16,028.6M, Equity Value of \$15,650.9M, and **\$223.68/share** (range: \$186.73–\$260.63).
- **FY2027E EV / Revenue (`3.5x / 4.2x / 5.0x` on \$3,902.3M):** Applying 4.2x (~11% discount to the 4.7x LTM peer median) yields EV of \$16,389.6M, Equity Value of \$16,011.9M, and **\$228.84/share** (range: \$189.80–\$273.45).
- **FY2027E Forward P/E Cross-Check (`18.0x / 22.0x / 26.0x` on \$9.87 GAAP Diluted EPS):** Yields **\$217.16/share** (range: \$177.68–\$256.64; unweighted cross-check).

*Note on Precedent M&A Transactions:* While strategic diabetes/MedTech acquisitions (e.g., J&J/Abiomed at ~14x+ LTM revenue, Abbott/Exact Sciences, Boston Scientific/Axonics) routinely command 25%–40%+ control premiums, near-term M&A is **not** a core catalyst in our standalone thesis; accordingly, precedent transactions receive **0% weight** in our 12-month Price Target.

---

## 4. VALUATION RECONCILIATION & SCENARIO ANALYSIS

### Blended 12-Month Target Price Derivation

| Valuation Methodology | Low (\$) | Base (\$) | High (\$) | Weight | Weighted Base (\$) | Implied Return |
|---|---:|---:|---:|---:|---:|---:|
| **DCF Analysis (Perpetuity Growth, Primary)** | \$207.44 | \$236.97 | \$276.81 | **50%** | \$118.49 | +70.6% |
| **Trading Comps (FY27E EV / GAAP EBITDA)** | \$186.73 | \$223.68 | \$260.63 | **30%** | \$67.10 | +61.0% |
| **Trading Comps (FY27E EV / Revenue)** | \$189.80 | \$228.84 | \$273.45 | **20%** | \$45.77 | +64.7% |
| DCF Analysis (Exit Multiple Cross-Check, 13.0x) | \$261.32 | \$285.29 | \$310.26 | 0% | \$0.00 | +105.4% |
| Trading Comps (FY27E Forward P/E Cross-Check) | \$177.68 | \$217.16 | \$256.64 | 0% | \$0.00 | +56.3% |
| **Blended 12-Month Target Price (Unrounded)** | **\$197.70** | **\$231.36** | **\$271.28** | **100%** | **\$231.36** | **+66.6%** |
| **HEADLINE 12-MONTH PRICE TARGET (Rounded)** | **\$198.00** | **\$231.00** | **\$271.00** | — | **\$231.00** | **+66.3%** |

### Probability-Weighted Scenario Cross-Check (`Case = 1, 2, 3`)

Each scenario was individually toggled and recalculated through LibreOffice with 0 errors and `0.00` balance sheet check:

| Scenario (`Case`) | Probability | FY25A–31E Rev CAGR | FY31E EBIT Margin | DCF Value (\$) | Blended Target (\$) | Weighted Contrib. (\$) | Implied Return |
|---|---:|---:|---:|---:|---:|---:|---:|
| **Bear Case (1)** | 20% | 10.4% | 22.7% | \$130.51 | \$160.20 | \$32.04 | +15.3% |
| **Base Case (2)** | 60% | 14.6% | 30.0% | \$236.97 | \$231.36 | \$138.81 | +66.6% |
| **Bull Case (3)** | 20% | 17.7% | 35.0% | \$348.40 | \$299.11 | \$59.82 | +115.3% |
| **Expected Value** | **100%** | **14.4%** | **29.5%** | **\$237.96** | **\$230.68** | **\$230.68** | **+66.1%** |

- **Bear Case (20%):** GLP-1/GIP adoption slows Type 2 starts; Tandem Mobi/Sigi, Beta Bionics iLet, and Sequel twiist pressure U.S. pricing and PBM rebates; lingering MDC reputational drag caps gross margin at 72.2% and terminal EBIT margin at 22.7% (`g = 2.50%`, DCF \$130.51 / Blended \$160.20).
- **Base Case (60%):** Meets reaffirmed FY2026 guidance (+22.1% rev), compounds revenue at 14.6% through FY2031E (\$6.13B) on steady Type 2 & international Omnipod 5/6 adoption, expands GAAP gross margin to 75.0% and GAAP EBIT margin to 30.0% (`g = 3.00%`, DCF \$236.97 / Blended \$231.36 -> **\$231.00**).
- **Bull Case (20%):** Accelerated Type 2 MDI conversion catalyzed by Omnipod 6 and fully closed-loop `FCL (T2)` (`EVOLVE` pivotal), sustained >20% international growth, and Costa Rica/Malaysia scale driving 76.8% GM and 35.0% EBIT margin (`g = 3.50%`, DCF \$348.40 / Blended \$299.11).

---

## 5. KEY CATALYSTS & VALUATION RISKS

### Upcoming Catalysts (Next 12–18 Months)
1. **Q4 2026 Earnings & FY2027 Initial Guidance (Expected February 2027):** Confirmation of FY2026 guidance delivery (+22%–23% GAAP rev), execution of the **\$400M Q4 2026 share buyback** (~4% of market cap at current prices!), and initial FY2027 margin/growth outlook led by incoming CFO **Todd Trapp** (effective December 7, 2026).
2. **`Hu v. Insulet` Motion to Dismiss Filing (February 15, 2027):** Legal milestone following the December 10, 2026 amended complaint; dismissal or narrowing of claims would remove a primary sentiment overhang (Q3 2026 Form 10-Q, Note 11).
3. **Omnipod 6 (`STRIVE2`) & Fully Closed-Loop Type 2 (`EVOLVE`) Clinical Readouts & FDA Submissions (2027):** Both trials completed enrollment in Q3 2026; positive pivotal data and FDA filings will solidify Insulet's multi-year product lead over tubed/patch rivals.
4. **Abbott FreeStyle Libre 3 Plus U.S. Integration & Costa Rica Plant Commissioning (2027–2028):** Expanding U.S. CGM optionality alongside high-volume Costa Rica capacity to sustain 74%–75% gross margins.

### Downside Valuation Risks
1. **Repeat Quality / FDA Recall Event:** Any further Pod cannula defects or FDA warning letters would invalidate the recovery thesis and compress multiples toward our Bear DCF (\$130.51) or lower.
2. **Faster-Than-Modeled U.S. Omnipod Deceleration:** U.S. Omnipod slowed to +14.7% YoY in Q3 2026 (vs. +20.6% 9M 2026); if U.S. growth slips toward single digits in FY2027 due to GLP-1 drag or Tandem/Beta Bionics/Sequel share gains, multiple re-rating will stall.
3. **Working Capital & Cash Conversion Drag:** Sustained elevation in DSO (78.9 days in Q3 2026) and DIO (225 days) would depress free cash flow conversion relative to GAAP net income.

---

*DRAFT — FOR INTERNAL ANALYST REVIEW ONLY (NOT INVESTMENT ADVICE). Analyst Review Sign-Off: `[ANALYST NAME — REVIEW REQUIRED]`.*

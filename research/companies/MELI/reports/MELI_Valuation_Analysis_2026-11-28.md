DRAFT — FOR INTERNAL ANALYST REVIEW ONLY (NOT INVESTMENT ADVICE)

# VALUATION ANALYSIS: MercadoLibre, Inc. (NASDAQ: MELI)

**Date:** 2026-11-28  
**Prepared for Review By:** [ANALYST NAME — REVIEW REQUIRED]  
**Rating:** **BUY** *(Standardized Scale: Buy ≥ +15.0% | Hold -10.0% to +15.0% | Sell ≤ -10.0%)*  
**Current Price (Close 2026-11-27):** **$1,532.92** | **12-Month Target Price:** **$2,050.00** (**+33.7%** Implied Return)  
**52-Week Range:** $1,333.54 – $2,342.00 | **Market Cap:** $77,715M | **Corporate EV:** $71,822M *(Consolidated EV: $82,643M)*  
**Linked Audited Workbook:** `research/companies/MELI/models/MELI_Financial_Model_2026-11-28.xlsx` (`recalc_xlsx.py`: 0 errors / 0 uncached across 1,457 formulas; `validate_dcf.py`: PASS)

---

## 1. EXECUTIVE VALUATION SUMMARY

We initiate coverage on **MercadoLibre, Inc. (NASDAQ: MELI)** with a **BUY** rating and a **12-month Price Target of $2,050.00**, implying **+33.7%** upside from the November 27, 2026 NASDAQ closing price of $1,532.92. Following a ~35% pullback from its 52-week high ($2,342.00)—triggered by Q3 2026 operating margin compression to 6.3% amid deliberate fulfillment/free-shipping/credit-card investments and macro volatility following Brazil's October 25, 2026 presidential run-off—MELI trades at just **1.86x LTM Corporate EV/Revenue**, **11.3x FY2027E Corporate EV/EBITDA**, and **21.6x FY2027E GAAP Diluted EPS ($71.12)** `[ASSUMPTION]`. That valuation prices in permanent margin impairment despite 45.1% YoY Q3 2026 USD revenue growth, positive September 2026 variable contribution on Brazil R$19–R$79 free shipments, stable 7.0% 15–90 day credit NPLs, and virtually zero equity dilution (50.70M diluted shares due to cash-settled LTRP).

Our **$2,050.00** 12-month target blends four live-formula valuation methodologies anchored strictly to our audited 9-tab financial model (70% Intrinsic DCF / 30% Forward Trading Comparables):

| Valuation Methodology | Low ($/sh) | Base ($/sh) | High ($/sh) | Weight | Weighted Base | Implied Upside | Key Parameter Basis |
|---|---:|---:|---:|---:|---:|---:|---|
| **DCF — Perpetuity Growth (Primary)** | $1,772.29 | **$1,951.09** | $2,174.20 | **50%** | $975.55 | +27.3% | WACC 12.04% (±50bps), g 3.00% (±50bps), Mid-Year UFCF/TV |
| **DCF — Exit EV/EBITDA Multiple** | $2,084.24 | **$2,337.79** | $2,602.02 | **20%** | $467.56 | +52.5% | FY31E EBITDA ($19.04B) × 8.5x (7.5x–9.5x), End-of-Yr N=5.0 |
| **Trading Comps — EV / FY27E EBITDA** | $1,631.93 | **$1,947.69** | $2,263.46 | **20%** | $389.54 | +27.1% | 12.0x / 14.5x / 17.0x FY27E EBITDA ($6,389M) + Net Corp Cash |
| **Trading Comps — FY27E Forward P/E** | $1,706.92 | **$2,133.65** | $2,560.38 | **10%** | $213.37 | +39.2% | 24.0x / 30.0x / 36.0x FY27E GAAP Diluted EPS ($71.12) |
| *52-Week Trading Range (Reference)* | *$1,333.54* | *$1,532.92* | *$2,342.00* | *0%* | *$0.00* | *0.0%* | *Market reference only (Yahoo Finance, 2026-11-27)* |
| **Blended 12M Target (Unrounded)** | **$1,797.50** | **$2,046.00** | **$2,316.24** | **100%** | **$2,046.00** | **+33.5%** | **Rounded to Nearest $10: $2,050.00 (+33.7%) → BUY** |

*Precedent M&A Transactions are assigned 0% weight (excluded as a standalone target driver) given MELI's $77.7B market capitalization and zero likelihood of near-term strategic takeover.*

---

## 2. CRITICAL ACCOUNTING & BALANCE SHEET BRIDGE SEPARATION

Evaluating MercadoLibre requires cleanly separating **corporate liquidity and corporate debt** from **regulated fintech customer funds and credit-book working capital funding**, directly mirroring MELI's Q3 2026 Form 10-Q (Note 3, Note 4, Note 7) and Q3 2026 Form 8-K Non-GAAP definitions:

1. **Unrestricted Corporate Cash vs. Restricted Central Bank Reserves:** As of September 30, 2026, MELI held **$14,559M** in Restricted Cash & Cash Equivalents ($12,430M Central Bank of Brazil mandatory guarantees, $946M Mexico CNBV, $451M Chile CMF, $354M Argentina BCRA, $289M securitization VIEs, $86M Meli Dólar) backing **$17,400M** of Funds Payable to Customers. We **strictly exclude** all $14,559M of restricted cash from our Equity Bridge. Instead, we credit only **$8,126M** of Unrestricted Available Corporate Cash & Marketable Investments ($4,010M available cash + $2,740M available ST investments + $1,376M available LT marketable debt investments per MELI's Q3 2026 8-K Net Debt reconciliation) plus **$136M** of non-operating Equity Securities ($79M FV + $57M cost, Q3 2026 10-Q Note 3).
2. **Corporate Debt vs. Fintech Credit-Book Funding & ASC 842 Operating Leases:** Total balance sheet financial debt (`Loans payable and other financial liabilities`) stood at **$13,190M** as of September 30, 2026, excluding **$2,964M** of ASC 842 operating lease liabilities (excluded from DCF debt to avoid double-counting lease rent already expensed in EBIT/UFCF). Of that $13,190M:
   - **$2,369M is Corporate Debt:** $2,253M investment-grade USD Senior Notes ($537M 3.125% 2031s, $742M 4.900% 2033s, $974M 5.850% 2036s issued Sep 2026) + $116M finance leases.
   - **$10,821M is Fintech Credit-Book & Local Funding Debt:** $4,164M non-recourse FIDC/trust securitizations + $3,119M Brazilian CDBs/Financial Bills + $3,538M local bank loans and commercial/promissory notes directly financing MELI's **$13,040M net Loans Receivable** ($17,884M gross minus $4,844M allowance—a positive **+$2,219M net credit-book equity cushion**).
   - **Consistency with P&L & Cash Flows:** Because fintech funding interest expense is ALREADY deducted *above* EBIT inside `Cost of net revenues and financial expenses`, and net credit-book equity funding (`-ΔLoans Receivable + ΔFintech Funding`) is explicitly deducted inside our Unlevered Free Cash Flow (matching MELI's Adjusted FCF definition), our primary Equity Bridge deducts **$2,369M Corporate Debt** and adds **$8,126M Unrestricted Cash/Investments + $136M Equity Investments** (**Net Corporate Cash = +$5,893M**). As an ultra-conservative stress check (`DCF!C58`), even if we deducted the *entire* $13,190M of consolidated financial debt without crediting a single dollar for the $13,040M net loan portfolio, Base Perpetuity DCF still yields **$1,737.64/share (+13.4% above current price)**.
3. **GAAP CFO vs. MELI Adjusted Free Cash Flow:** GAAP Operating Cash Flow ($12,116M in FY2025; $13,896M LTM Q3 2026) is inflated by customer deposit inflows ($5.3B–$6.6B/yr). Our model explicitly reconciles GAAP CFO to **MELI Adjusted Free Cash Flow** ($1,481M FY2025; $1,206M LTM Q3 2026; expanding to $2,024M FY2026E, $3,588M FY2027E, and $13,118M FY2031E as credit book expansion moderates from +62% YoY toward steady-state compounding).

---

## 3. WACC METHODOLOGY (GROSS-CAPITALIZATION + LATAM COUNTRY RISK PREMIUM)

Our USD discount rate (`WACC` tab, cell `C28`) uses strictly gross-capitalization weights (`E + D + P`) and incorporates a revenue-weighted Latin American Country Risk Premium (`CRP`) so emerging-market sovereign and FX risks are properly priced:

| WACC Component | Value | Source / Analytical Basis |
|---|---:|---|
| Risk-Free Rate (`Rf`) | **4.94%** | US 10-Year Treasury Yield (`^TNX`), close 2026-11-27 (Yahoo Finance) |
| Re-Levered E-Commerce/Fintech Peer Beta (`β`) | **1.15** | Developed-market peer beta `[ASSUMPTION]` (avoids double-counting LatAm CRP embedded in MELI's raw 1.39 regression beta) |
| US Mature Equity Risk Premium (`ERP`) | **4.50%** | Damodaran US implied ERP `[ASSUMPTION]` |
| LatAm Revenue-Weighted Country Risk Premium (`CRP`) | **2.15%** | Brazil 55% (~2.4%), Mexico 23% (~1.4%), Argentina 18% (~2.7%), Other 4% (~1.5%) `[ASSUMPTION]` |
| **Cost of Equity (`Ke = Rf + β × ERP + CRP`)** | **12.27%** | Full USD LatAm equity hurdle rate |
| Pre-Tax Cost of Corporate Debt (`Kd`) | **6.20%** | MELI Sep 2026 $1B 2036 IG Senior Notes (5.85%) + 35bps local spread `[ASSUMPTION]` |
| Normalized Marginal Tax Rate (`t`) | **27.00%** | Multi-jurisdiction blended rate (FY25 29.7%, 9M'26 25.5%) `[ASSUMPTION]` |
| **After-Tax Cost of Debt (`Kd × (1 - t)`)** | **4.53%** | Tax-shielded corporate debt cost |
| Market Cap (`E`) / Corporate Debt (`D`) / Pref (`P`) | $77,715M / $2,369M / $0M | Total Gross Capitalization `V = $80,084M` (`We = 97.04%`, `Wd = 2.96%`, `Wp = 0.00%`; sum = `100.00%`) |
| **Weighted Average Cost of Capital (`WACC`)** | **12.04%** | Single source of WACC (`DCF_WACC = WACC!C28`); Raw-beta WACC stress check = 13.18% |

---

## 4. DISCOUNTED CASH FLOW (DCF) VALUATION

Because the valuation date (`2026-11-28`) sits 33 days before FY2027 begins, our 5-year explicit DCF projects **five full forward fiscal years (`FY2027E–FY2031E`)** linked live to our 3-statement model, avoiding any distortion from counting already-elapsed FY2026 cash flows. Stock-based / LTRP compensation is treated strictly as a real cash operating expense (never added back).

### Base Case Explicit Unlevered Free Cash Flow Schedule ($M) `[ASSUMPTION]`

| Line Item ($M) | FY2026E (Ref) | FY2027E | FY2028E | FY2029E | FY2030E | FY2031E | 5Y CAGR |
|---|---:|---:|---:|---:|---:|---:|---:|
| **Net Revenues & Financial Income** | $41,978 | $53,362 | $64,755 | $75,968 | $86,812 | $97,153 | **18.3%** |
| *YoY Revenue Growth (%)* | *45.3%* | *27.1%* | *21.4%* | *17.3%* | *14.3%* | *11.9%* | — |
| **Operating Income (EBIT)** | $2,803 | $4,895 | $7,689 | $10,615 | $13,693 | $16,711 | **42.9%** |
| *EBIT Margin (%)* | *6.7%* | *9.2%* | *11.9%* | *14.0%* | *15.8%* | *17.2%* | *+1,050 bps* |
| Less: Cash Taxes on EBIT (27.0%) | ($743) | ($1,322) | ($2,076) | ($2,866) | ($3,697) | ($4,512) | — |
| **NOPAT** | $2,060 | $3,573 | $5,613 | $7,749 | $9,996 | $12,199 | — |
| Plus: Depreciation & Amortization | $1,259 | $1,494 | $1,748 | $1,975 | $2,170 | $2,332 | — |
| Less: Capital Expenditures | ($1,805) | ($2,134) | ($2,331) | ($2,507) | ($2,691) | ($2,817) | — |
| Less: Net Credit Equity Funding & Core NWC | ($1,343) | ($1,377) | ($1,347) | ($1,276) | ($1,198) | ($1,166) | — |
| **Unlevered Free Cash Flow (UFCF)** | **$171** | **$1,556** | **$3,683** | **$5,941** | **$8,277** | **$10,547** | **61.4% (4Y)** |
| *Memo: Adjusted EBITDA* | *$4,063* | *$6,389* | *$9,438* | *$12,590* | *$15,863* | *$19,042* | *36.2%* |
| Mid-Year Discount Period (`t - 0.5`) | — | 0.50 | 1.50 | 2.50 | 3.50 | 4.50 | — |
| **Present Value of Explicit UFCF (@ 12.04%)** | — | **$1,470** | **$3,106** | **$4,472** | **$5,561** | **$6,325** | **Sum: $20,934M** |

### Terminal Value, TV Concentration Disclosure & Equity Bridge

- **Perpetuity Growth Method (Primary — `g = 3.00%`, mid-year `N - 0.5 = 4.5` discounting):**
  - Undiscounted Terminal Value = `$10,547M × 1.03 / (12.04% - 3.00%) = $120,213M` (implies a highly conservative **6.3x FY2031E EBITDA** exit multiple!)
  - PV of Terminal Value (`@ t = 4.5`) = `$72,092M` (**77.5% of EV**)
  - *Terminal Value Diagnostic Disclosure:* PV of Terminal Value equals **77.5%** of Implied EV (`$93,026M`), exceeding the `50%–70%` mature-company diagnostic benchmark flagged by `validate_dcf.py`. Per institutional discipline, we **do not** artificially alter WACC or `g` to force TV/EV into 50%–70%. The elevated TV share is economically driven by (i) MELI's FY2026–FY2027 margin trough and heavy credit-book equity funding outlays depressing near-term Year 1–2 UFCFs, and (ii) MELI still compounding revenue at ~12% in Year 5 (`FY2031E`). Cross-checking via our conservative **8.5x Exit EV/EBITDA Multiple** (discounted strictly at end-of-year `N = 5.0`) yields an even higher implied EV of `$112,630M` (**$2,337.79/sh**), confirming that our Perpetuity DCF ($1,951.09/sh) is conservative rather than aggressive.
- **Complete Equity Bridge (Perpetuity Primary):**
  - Implied Enterprise Value: **`$93,026M`**
  - Less: Gross Corporate Debt: **`($2,369M)`** | Less: Preferred & NCI: **`$0M`**
  - Plus: Unrestricted Corporate Cash & Marketable Inv.: **`+$8,126M`** | Plus: Equity Investments: **`+$136M`**
  - Implied Equity Value: **`$98,919M`** ÷ `50.697M` Fully Diluted Shares = **`$1,951.09 / share`** (**+27.3%** upside).

### 5×5 Live-Formula DCF Sensitivity Matrix (WACC vs. Terminal Growth Rate — Implied Share Price $)

| WACC \ Terminal Growth (`g`) | 2.00% | 2.50% | **3.00% (Base)** | 3.50% | 4.00% |
|---|---:|---:|---:|---:|---:|
| **11.04%** (-100 bps) | $2,006.85 | $2,100.33 | $2,205.46 | $2,324.53 | $2,460.52 |
| **11.54%** (-50 bps) | $1,896.31 | $1,978.69 | $2,070.72 | $2,174.20 | $2,291.41 |
| **12.04% (Base WACC)** | $1,796.97 | $1,869.99 | **[$1,951.09]** | $2,041.69 | $2,143.56 |
| **12.54%** (+50 bps) | $1,707.22 | $1,772.29 | $1,844.18 | $1,924.02 | $2,013.22 |
| **13.04%** (+100 bps) | $1,625.77 | $1,684.03 | $1,748.09 | $1,818.87 | $1,897.49 |

*Remarkably, EVERY SINGLE CELL in the 5×5 Base Case sensitivity grid—even at `13.04%` WACC and `2.00%` terminal growth (`$1,625.77`)—exceeds the current `$1,532.92` market price, illustrating a compelling margin of safety once operating margins inflect off the FY2026 trough.*

---

## 5. COMPARABLE COMPANY ANALYSIS

We benchmark MELI against **8 USD-normalized global e-commerce and LatAm fintech peers** (Yahoo Finance market data as of 2026-11-27; local financials translated at spot FX: BRL 5.65, CNY 6.64, MXN 19.70):

| Company (Ticker) | Market Cap ($M) | Enterprise Value ($M) | LTM Rev ($M) | YoY Rev Growth | Gross Margin | EBITDA Margin | EV / LTM Rev | EV / LTM EBITDA | Fwd P/E (NTM) |
|---|---:|---:|---:|---:|---:|---:|---:|---:|---:|
| Amazon.com (AMZN) | $2,747,835 | $2,938,450 | $797,455 | 12.1% | 51.4% | 23.0% | 3.7x | 16.0x | 23.3x |
| Sea Limited / Shopee (SE) | $42,329 | $37,667 | $30,319 | 43.4% | 45.0% | 9.3% | 1.2x | 13.3x | 14.5x |
| PDD Holdings / Temu (PDD) | $125,871 | $58,059 | $67,848 | 0.1% | 56.7% | 23.3% | 0.9x | 3.7x | 7.0x |
| Shopify (SHOP) | $182,403 | $177,864 | $14,167 | 31.6% | 47.5% | 18.3% | 12.6x | 68.7x | 57.6x |
| eBay (EBAY) | $49,752 | $54,986 | $12,394 | 13.7% | 72.2% | 25.7% | 4.4x | 17.3x | 16.5x |
| Nu Holdings / Nubank (NU) | $62,466 | $53,144 | $9,103 | 34.4% | NM | NM | 5.8x | NM | 12.0x |
| StoneCo (STNE) | $1,840 | $3,942 | $2,415 | 1.7% | 70.0% | 47.8% | 1.6x | 3.4x | 3.6x |
| PagSeguro (PAGS) | $2,272 | $2,124 | $3,499 | -0.7% | 51.7% | 47.0% | 0.6x | 1.3x | 4.6x |
| **Maximum** | — | — | — | **43.4%** | **72.2%** | **47.8%** | **12.6x** | **68.7x** | **57.6x** |
| **75th Percentile** | — | — | — | **32.3%** | **63.3%** | **36.3%** | **4.8x** | **16.6x** | **18.2x** |
| **Median (All 8 Peers)** | — | — | — | **12.9%** | **51.7%** | **23.3%** | **2.7x** | **13.3x** | **13.3x** |
| **25th Percentile** | — | — | — | **1.3%** | **49.4%** | **20.7%** | **1.1x** | **3.5x** | **6.4x** |
| **Minimum** | — | — | — | **-0.7%** | **45.0%** | **9.3%** | **0.6x** | **1.3x** | **3.6x** |
| **Global E-Comm Peer Median (AMZN/SE/SHOP/EBAY)** | — | — | — | **22.7%** | **49.4%** | **20.7%** | **4.1x** | **16.6x** | **19.9x** |
| **MercadoLibre (MELI — LTM Corporate EV)** | **$77,715** | **$71,822** | **$38,523** | **33.3%** | **42.0%** | **10.2%** | **1.9x** | **18.2x** | **21.6x (FY27E)** |

**Multiple Justification:** All-8-peer medians are pulled down by ex-growth single-country Brazilian acquirers (`STNE`, `PAGS`, ~0%–2% growth) and China geopolitical discounts (`PDD`). Against **Global E-Commerce Ecosystem peers (`AMZN`, `SE`, `SHOP`, `EBAY` — median 16.6x LTM EV/EBITDA, 22.7% rev growth)**, we apply a conservative **14.5x FY2027E EV/EBITDA** (~13% discount to global e-commerce peers for LatAm sovereign risk, yielding **$1,947.69/sh**) and **30.0x FY2027E GAAP EPS** (reflecting MELI's >40% FY26–FY29E EPS CAGR and zero equity dilution, yielding **$2,133.65/sh**).

---

## 6. SCENARIO ANALYSIS & PROBABILITY-WEIGHTED CROSS-CHECK

| Scenario (`Case`) | Prob. | FY26–31E Rev CAGR | FY31E EBIT Margin | Term. `g` / Exit | Perp DCF ($/sh) | Blended Target ($/sh) | vs. Current ($1,532.92) | Weighted Contrib. |
|---|---:|---:|---:|---|---:|---:|---:|---:|
| **Bear Case (1)** | 20% | 12.5% | 10.5% | 2.5% / 7.0x | $718.53 | **$950.00** | -38.0% | $190.00 |
| **Base Case (2)** | 60% | 18.3% | 17.2% | 3.0% / 8.5x | $1,951.09 | **$2,050.00** | +33.7% | $1,230.00 |
| **Bull Case (3)** | 20% | 22.9% | 22.5% | 3.5% / 10.5x | $3,490.31 | **$3,400.00** | +121.8% | $680.00 |
| **Probability-Weighted Expected Value** | **100%** | — | — | — | — | **$2,100.00** | **+37.0%** | **$2,100.00** |

The probability-weighted expected value (**$2,100.00**, +37.0%) aligns tightly with our **$2,050.00** Base blended target and highlights an attractive **~3.2:1 Bull-to-Bear upside/downside skew** (+$1,867 upside vs. -$583 downside).

---

## 7. KEY CATALYSTS & RISKS TO PRICE TARGET

### Upcoming Catalysts (Next 12 Months)
1. **Q4 2026 Earnings Release (Est. Late Feb 2027):** Peak holiday absorption of the +20% QoQ Q3 2026 fulfillment capacity expansion—first clear proof point of operating margin inflection above 7.5%–8.5%.
2. **Brazil R$19–R$79 Shipping & Affiliate Margin Leverage (H1 2027):** Having turned variable-contribution positive in September 2026, scaling low-ASP volume and brand-cofunded affiliate spend should drive sequential Commerce margin expansion.
3. **Credit Card Cohort Seasoning & NIMAL Stabilization (FY2027):** As 2024–2025 Brazil/Mexico card cohorts mature into NIMAL-positive territory, provisions as a % of revenue should peak (~12.8% FY26E) and step down toward 12.0% in FY27E.
4. **Mexican Full Banking License Approval & Mercado Ads Acceleration (2027):** Regulatory approval in Mexico unlocks payroll deposits and lower funding costs, while Netflix/TikTok off-platform commerce media partnerships sustain 40%–50%+ high-margin ad growth.
5. **Post-Election Brazilian Fiscal Clarity & Selic Rate Path (H1 2027):** Stabilization in BRL and Brazilian long-end rates would directly compress MELI's equity risk premium and unwind the post-October 2026 multiple de-rating.

### Primary Risks to Target Price
- **Prolonged Margin Compression:** Competitive escalation from Shopee, Temu, TikTok Shop, or Amazon could force permanent shipping/marketing subsidies, capping EBIT margins near 10% (Bear Case: $950).
- **Credit Cycle Deterioration:** A sharp Brazilian/Argentine recession pushing 15–90d NPLs above 9%–10% on the $17.9B loan book would spike CECL provisions and consume Adjusted FCF.
- **LatAm FX Shock:** A 15%–20% BRL/MXN/ARS devaluation directly reduces USD-translated revenue and earnings (per FY25 10-K sensitivity, -10% LatAm FX reduces revenue by ~9% and net income by ~14%).

---

*DRAFT — FOR INTERNAL ANALYST REVIEW ONLY (NOT INVESTMENT ADVICE). Prepared for review by [ANALYST NAME — REVIEW REQUIRED].*

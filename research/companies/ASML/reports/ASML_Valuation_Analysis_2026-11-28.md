# DRAFT — FOR INTERNAL ANALYST REVIEW ONLY (NOT INVESTMENT ADVICE)

**VALUATION ANALYSIS: ASML Holding N.V. (`Euronext Amsterdam: ASML.AS` / `NASDAQ: ASML`)**  
**Date:** 2026-11-28  
**Prepared for Review By:** [ANALYST NAME — REVIEW REQUIRED]  
**Rating:** **HOLD** *(Constructive Hold — +14.4% Price Upside / +15.0% Total Return in EUR; +13.9% Price Upside in USD)*  
**12-Month Target Price:** **€1,370.00 (`ASML.AS`)** | **$1,510.00 (`NASDAQ: ASML`)** *(at spot EUR/USD = 1.0972)*  
**Current Share Price (2026-11-27 Close):** **€1,198.00 (`ASML.AS`)** | **$1,325.82 (`NASDAQ: ASML`)**  
**Model Source:** `research/companies/ASML/models/ASML_Financial_Model_2026-11-28.xlsx` *(1,343 live formulas; `recalc_xlsx.py`: `success`, 0 errors; `validate_dcf.py`: `PASS`)*

---

## 1. Executive Valuation Summary & Rating Rationale

We initiate coverage on **ASML Holding N.V.** with a **HOLD** rating and a **12-month target price of €1,370.00 per ordinary share on Euronext Amsterdam (`ASML.AS`)** and **$1,510.00 per New York Registry Share on NASDAQ (`ASML`)**, converted at the live November 27, 2026 `EUR/USD` exchange rate of **1.0972**. Against the November 27, 2026 closing prices of **€1,198.00 (`ASML.AS`)** and **$1,325.82 (`NASDAQ: ASML`)**, our target implies **+14.4% price upside (+15.0% total return including the 0.7% FY26E dividend yield)** in EUR and **+13.9% price upside (+14.6% total return)** in USD. Under our standardized institutional rating scale (`Buy >= +15.0%`, `Hold -10.0% to +15.0%`, `Sell <= -10.0%`), ASML sits just shy of the Buy hurdle following its +30.0% year-to-date rally from €921.40 at year-end 2025.

| Dual-Listing Headline Metric | Euronext Amsterdam (`ASML.AS`, EUR) | NASDAQ Registry (`ASML`, USD) | Basis / Source |
|---|---:|---:|---|
| **Current Share Price (2026-11-27 Close)** | **€1,198.00** | **$1,325.82** | Yahoo Finance close 2026-11-27 (`EUR/USD` = 1.0972) |
| **Blended 12M Target Price (Unrounded)** | €1,373.46 | $1,506.96 | 60% DCF (30% Perp / 30% Exit) + 40% Trading Comps |
| **12-Month Target Price (Rounded)** | **€1,370.00** | **$1,510.00** | Rounded to nearest €10 / $10 |
| **Implied 12M Price Return** | **+14.4%** | **+13.9%** | Target vs. Nov 27 close |
| **Expected FY26E Dividend Yield** | +0.7% (€8.10/sh) | +0.7% ($8.89/sh) | Progressive quarterly dividend (€1.88/qtr interim in Q2/Q3) |
| **Expected 12M Total Return** | **+15.0%** | **+14.6%** | Price Return + Dividend Yield |
| **Probability-Weighted Expected Value** | **€1,368.08** | **$1,501.06** | 25% Bear (€1,019) / 50% Base (€1,373) / 25% Bull (€1,707) |
| **Standardized Investment Rating** | **HOLD** | **HOLD** | Constructive Hold; Buy entry below ~€1,150 |

**Why Constructive Hold Rather Than Buy?** Fundamentally, ASML is executing an extraordinary AI-driven earnings inflection: FY2026E revenue is on track to surge **+35.8% YoY to €44,375M** (anchored by 9M 2026A actuals of €29,755M + Q4 2026 guidance midpoint €14.7B), already hitting the low end of its 2030 Capital Markets Day range (€44–€60B) four years early, while 2027E capacity expands +30% across both Low-NA EUV and ArFi. However, our rigorous multi-methodology valuation highlights an important valuation tension: our **Perpetuity Growth DCF (€1,184.06)** sits virtually at spot (€1,198.00), while our **Exit Multiple DCF (€1,515.79)** and **Forward Trading Comps (€1,391–€1,426)** point to +16%–27% upside. Given near-term geopolitical headline risk around the proposed US MATCH Act (potentially targeting China DUV servicing) and reduced order visibility following ASML's cessation of quarterly bookings disclosures in Q1 2026, we maintain a disciplined **HOLD** while identifying clear catalysts (notably the **June 10, 2027 Capital Markets Day**) that could unlock a re-rating toward our €1,710 Bull Case.

---

## 2. Financial Forecast Summary (Base Case — EUR Millions)

Our 5-year Base Case (`Case = 2`) is anchored in audited FY2023–FY2025 Form 20-F financials, 9M 2026 actuals, Q4 2026 guidance, and ASML's announced +30% 2027 capacity expansion, while incorporating realistic WFE cyclical moderation in FY2029E (+4.4% growth) before TSMC's 2030 High-NA EUV HVM inflection (+9.9% in FY2030E) `[ASSUMPTION]`:

| Metric (€M, except per-share) | FY2023A | FY2024A | FY2025A | FY2026E | FY2027E | FY2028E | FY2029E | FY2030E | 25A–30E CAGR |
|---|---:|---:|---:|---:|---:|---:|---:|---:|---:|
| **Net System Sales** | 21,938.6 | 21,768.7 | 24,474.3 | 32,135.0 | 42,759.8 | 52,498.0 | 53,878.5 | 59,147.2 | **19.3%** |
| **Installed Base Management (IBM)** | 5,619.9 | 6,494.2 | 8,193.0 | 12,240.0 | 14,320.8 | 16,182.5 | 17,962.6 | 19,938.5 | **19.5%** |
| **Total Net Sales** | **27,558.5** | **28,262.9** | **32,667.3** | **44,375.0** | **57,080.6** | **68,680.5** | **71,841.1** | **79,085.7** | **19.3%** |
| *YoY Revenue Growth (%)* | *—* | *+2.6%* | *+15.6%* | *+35.8%* | *+28.6%* | *+20.3%* | *+4.6%* | *+10.1%* | — |
| **Gross Profit** | 14,136.1 | 14,492.0 | 17,258.0 | 24,761.2 | 32,254.8 | 39,865.0 | 42,031.6 | 47,059.5 | **22.2%** |
| *Gross Margin (%)* | *51.3%* | *51.3%* | *52.8%* | *55.8%* | *56.5%* | *58.0%* | *58.5%* | *59.5%* | *+670 bps* |
| **Operating Income (EBIT)** | **9,042.3** | **9,022.6** | **11,301.4** | **18,548.8** | **24,487.6** | **30,631.5** | **32,256.6** | **36,458.5** | **26.4%** |
| *EBIT Margin (%)* | *32.8%* | *31.9%* | *34.6%* | *41.8%* | *42.9%* | *44.6%* | *44.9%* | *46.1%* | *+1,150 bps* |
| **GAAP EBITDA (SBC Expensed)** | 9,782.1 | 9,941.2 | 12,327.3 | 19,613.8 | 26,028.8 | 32,623.2 | 34,483.7 | 38,989.2 | **25.9%** |
| **GAAP Net Income** | 7,839.0 | 7,571.6 | 9,609.4 | 16,403.9 | 21,085.2 | 26,450.5 | 28,142.9 | 31,967.2 | **27.2%** |
| **GAAP Diluted EPS (€)** | **€19.89** | **€19.24** | **€24.71** | **€42.73** | **€55.65** | **€70.74** | **€76.29** | **€87.85** | **28.9%** |
| **Levered Free Cash Flow (FCF)** | 3,247.2 | 9,083.1 | 11,027.3 | 17,414.4 | 20,849.5 | 27,085.6 | 27,413.1 | 32,407.3 | **24.1%** |
| **Net Cash / (Net Debt) (€M)** | 2,378.5 | 8,053.7 | 8,931.0 | 15,224.1 | 24,986.4 | 40,095.3 | 54,728.8 | 73,528.3 | Fortress BS |

*Source: ASML FY2025 Form 20-F (2026-02-25); Q3 2026 Form 6-K (2026-10-14); Author's Model (`ASML_Financial_Model_2026-11-28.xlsx`) `[ASSUMPTION]`.*  
*Note: FY2026E GAAP Net Income includes the actual Q3 2026 €509.7M (€423.1M after-tax, ~€1.10/sh) non-operating Mistral AI revaluation gain; Core FY2026E Diluted EPS ex-Mistral is €41.63.*

---

## 3. WACC Build (Gross-Capitalization EUR Basis)

We compute ASML's Weighted Average Cost of Capital strictly in **native reporting currency (EUR)** on a **3-tranche gross-capitalization basis (`E + D + P`)**, avoiding net-debt distortion for a €10.0B net-cash balance sheet:

| WACC Component | Value | Basis / Primary Source |
|---|---:|---|
| Risk-Free Rate (`Rf`) | **3.27%** | German 10-Year Bund yield (2026-11-27 close; AAA Eurozone benchmark; NL 10Y = 3.38%) |
| Equity Beta (5Y Monthly, Blume-Adjusted) | **1.22** | Yahoo Finance 5Y monthly raw beta `1.33` -> Blume-adjusted `2/3 × 1.33 + 1/3 × 1.00 = 1.22` |
| Eurozone / Developed-Market ERP | **5.00%** | `[ASSUMPTION]` Standard institutional developed-market ERP (5.0%–6.0% band) |
| **Cost of Equity (`Ke = Rf + β × ERP`)** | **9.37%** | `3.27% + 1.22 × 5.00%` |
| Pre-Tax Cost of Debt (`Kd`) | **3.85%** | `[ASSUMPTION]` 10Y Bund 3.27% + 58 bps investment-grade (A2/A+) EUR senior notes spread |
| Effective Tax Rate | **17.00%** | ASML Q3 2026 Form 6-K FY2026 annualized ETR guidance (~17%, Dutch Innovation Box) |
| **After-Tax Cost of Debt (`Kd × (1 - T)`)** | **3.20%** | `3.85% × (1 - 17.0%)` |
| Market Value of Equity (`E`) | €459,433.0M | €1,198.00 (`ASML.AS`) × 383.5M diluted shares (Q3 2026 Form 6-K) — **99.42% weight** |
| Total Gross Debt (`D`) | €2,698.0M | Q3 2026 actual (€1,963M LT + €735M current May-27 Notes; excl. op. leases & contract liab.) — **0.58% weight** |
| Preferred Stock (`P`) | €0.0M | Zero preferred stock — **0.00% weight** |
| **Weighted Average Cost of Capital (WACC)** | **9.33%** | `(99.42% × 9.37%) + (0.58% × 3.20%)` |

---

## 4. Discounted Cash Flow (DCF) Valuation

Our DCF links directly to live 3-statement projections (`Income Statement`, `Cash Flow Statement`, `Balance Sheet`) with Stock-Based Compensation retained as a real economic expense in GAAP EBIT and Operating Net Working Capital incorporating customer contract liabilities (down payments). Explicit annual UFCFs (`FY2026E–FY2030E`) are discounted using the **mid-year convention (`t - 0.5`: 0.5, 1.5, 2.5, 3.5, 4.5)**, **Perpetuity Growth Terminal Value** (`g = 3.25%`, strictly `<= 3.5%` and `<= Rf`) is discounted consistently at **mid-year `(1 + WACC)^4.5`**, and **Exit Multiple Terminal Value** (`19.0×` FY2030E EBITDA) is discounted strictly at **end-of-year `(1 + WACC)^5`**.

### Explicit 5-Year UFCF Schedule & Enterprise-to-Equity Bridge (Base Case, €M)

| DCF Line Item (€M, except per-share) | FY2026E | FY2027E | FY2028E | FY2029E | FY2030E | 5Y Total |
|---|---:|---:|---:|---:|---:|---:|
| Operating Income (EBIT — SBC Expensed) | 18,548.8 | 24,487.6 | 30,631.5 | 32,256.6 | 36,458.5 | 142,383.0 |
| Less: Cash Taxes on EBIT (17.0%) | (3,153.3) | (4,162.9) | (5,207.4) | (5,483.6) | (6,197.9) | (24,205.1) |
| **NOPAT** | **15,395.5** | **20,324.7** | **25,424.1** | **26,773.0** | **30,260.6** | **118,177.9** |
| Plus: Depreciation & Amortization | 1,065.0 | 1,541.4 | 1,991.7 | 2,227.1 | 2,530.7 | 9,355.9 |
| Less: Capital Expenditures | (1,863.8) | (2,739.9) | (3,090.6) | (2,873.6) | (3,005.3) | (13,573.2) |
| Less: Change in Operating NWC | 2,254.8 | 858.8 | 1,601.3 | (218.4) | 759.6 | 5,256.1 |
| **Unlevered Free Cash Flow (UFCF)** | **16,851.6** | **19,985.0** | **25,926.5** | **25,908.1** | **30,545.6** | **119,216.8** |
| *Mid-Year Discount Factor (at 9.33% WACC)* | *0.9564* | *0.8748* | *0.8001* | *0.7318* | *0.6694* | — |
| **Present Value of Explicit UFCF (€M)** | **16,116.5** | **17,482.5** | **20,744.2** | **18,960.3** | **20,446.6** | **93,741.0** |

| Enterprise-to-Equity Valuation Bridge (€M) | Perpetuity Growth (g = 3.25%) | Exit Multiple (19.0× FY30E EBITDA) | Blended DCF (50/50) |
|---|---:|---:|---:|
| PV of Explicit 5-Year UFCFs (`FY26E–FY30E`) | 93,741.0 | 93,741.0 | 93,741.0 |
| Undiscounted Terminal Value (`FY30E`) | 518,308.6 | 740,794.8 | 629,551.7 |
| PV of Terminal Value *(4.5 yrs Perp / 5.0 yrs Exit)* | 346,940.5 | 474,160.2 | 410,550.4 |
| **Implied Enterprise Value (EV)** | **440,681.5** | **567,901.2** | **504,291.4** |
| *Memo: PV of Terminal Value % of EV* | *78.7%* | *83.5%* | *81.4%* |
| *Memo: Implied FY30E Exit EV/EBITDA Multiple* | *13.3×* | *19.0×* | *16.1×* |
| Less: Total Gross Debt (Q3 2026 Actual) | (2,698.0) | (2,698.0) | (2,698.0) |
| Plus: Cash & Short-Term Investments (Q3 2026 Actual) | 12,735.1 | 12,735.1 | 12,735.1 |
| Plus: Non-Operating Equity Inv. *(Mistral €2.24B + Zeiss €1.13B)* | 3,368.6 | 3,368.6 | 3,368.6 |
| **Implied Equity Value (€M)** | **454,087.2** | **581,306.9** | **517,697.1** |
| Fully Diluted Shares Outstanding (Q3 2026, M) | 383.5 | 383.5 | 383.5 |
| **Implied Share Price — `ASML.AS` (EUR)** | **€1,184.06** | **€1,515.79** | **€1,349.92** |
| **Implied Share Price — `NASDAQ: ASML` (USD)** | **$1,299.15** | **$1,663.12** | **$1,481.14** |
| **Implied Upside / (Downside) vs. €1,198.00** | **-1.2%** | **+26.5%** | **+12.7%** |

*Terminal Value Concentration Disclosure:* Under our 5-year explicit forecast horizon, PV of Terminal Value accounts for **78.7%** of Perpetuity EV (and 83.5% of Exit Multiple EV), exceeding the `50%–70%` mature-company diagnostic benchmark flagged by `validate_dcf.py`. Rather than artificially tuning WACC or `g` to clear this warning, we retain our fundamental assumptions and explicitly disclose the driver: ASML is an open-ended secular monopoly compounding UFCF at >16% annually through 2030 as High-NA EUV and 12-inch reticles scale into the 2030s. Crucially, notice that the Perpetuity TV implies only **13.3× FY2030E EBITDA** — a substantial discount to current semicap peer medians (~23.1× LTM EV/EBITDA), which explains why the Exit Multiple DCF (€1,515.79 at 19.0×) is meaningfully higher and why blending both DCF methods (30% Perpetuity / 30% Exit Multiple) provides balanced intrinsic triangulation.

### Two-Way DCF Sensitivity Grids (Implied `ASML.AS` Share Price in EUR — Live `SUMPRODUCT` Formulas)

**Perpetuity Growth Method (`WACC` vs. Terminal Growth Rate `g`):**

| WACC \ g | 2.25% | 2.75% | **3.25% (Base)** | 3.75% | 4.25% |
|---|---:|---:|---:|---:|---:|
| **8.33%** | €1,219.07 | €1,307.65 | €1,413.66 | €1,542.79 | €1,703.54 |
| **8.83%** | €1,127.46 | €1,201.39 | €1,288.55 | €1,392.87 | €1,519.93 |
| **9.33% (Base)** | €1,048.83 | €1,111.31 | **€1,184.06** | €1,269.84 | €1,372.49 |
| **9.83%** | €980.61 | €1,033.99 | €1,095.48 | €1,167.08 | €1,251.50 |
| **10.33%** | €920.86 | €966.91 | €1,019.45 | €1,079.97 | €1,150.44 |

**Exit Multiple Method (`WACC` vs. FY2030E Exit EV/EBITDA Multiple):**

| WACC \ Exit Multiple | 15.0× | 17.0× | **19.0× (Base)** | 21.0× | 23.0× |
|---|---:|---:|---:|---:|---:|
| **8.33%** | €1,307.33 | €1,443.60 | €1,579.86 | €1,716.13 | €1,852.40 |
| **8.83%** | €1,281.07 | €1,414.23 | €1,547.40 | €1,680.56 | €1,813.72 |
| **9.33% (Base)** | €1,255.49 | €1,385.64 | **€1,515.79** | €1,645.93 | €1,776.08 |
| **9.83%** | €1,230.59 | €1,357.80 | €1,485.01 | €1,612.23 | €1,739.44 |
| **10.33%** | €1,206.34 | €1,330.69 | €1,455.05 | €1,579.40 | €1,703.76 |

---

## 5. Comparable Company Analysis (8 Global WFE & Semicap Peers)

We benchmark ASML against **8 premier global Wafer Fab Equipment (WFE) and Dutch/process-control peers** using live November 27, 2026 Yahoo Finance closing data converted to EUR Millions (`EUR/USD = 1.0972`, `JPY/EUR = 0.005723`):

| Company | Ticker | Market Cap (€M) | EV (€M) | LTM Rev (€M) | LTM EBITDA (€M) | Gross Margin | EBIT Margin | EV / LTM Rev | EV / LTM EBITDA | NTM P/E (Fwd) |
|---|---|---:|---:|---:|---:|---:|---:|---:|---:|---:|
| Applied Materials | `AMAT` | 232,927 | 230,193 | 31,394 | 10,863 | 50.0% | 32.9% | 7.3× | 21.2× | 13.0× |
| Lam Research | `LRCX` | 219,376 | 216,003 | 23,813 | 9,220 | 51.1% | 37.0% | 9.1× | 23.4× | 15.7× |
| KLA Corporation | `KLAC` | 167,274 | 168,415 | 13,221 | 5,997 | 61.5% | 42.6% | 12.7× | 28.1× | 19.9× |
| Tokyo Electron | `8035.T` | 106,485 | 103,166 | 16,776 | 5,268 | 46.4% | 28.3% | 6.1× | 19.6× | NM* |
| ASM International | `ASM.AS` | 30,183 | 28,943 | 3,723 | 1,292 | 51.9% | 31.2% | 7.8× | 22.4× | 17.9× |
| BE Semiconductor | `BESI.AS` | 11,099 | 11,106 | 885 | 371 | 64.7% | 40.5% | 12.6× | 30.0× | 21.5× |
| Nova Ltd. | `NVMI` | 8,895 | 8,648 | 912 | 297 | 57.4% | 30.1% | 9.5× | 29.1× | 22.1× |
| Onto Innovation | `ONTO` | 7,982 | 8,184 | 1,196 | 359 | 56.4% | 22.7% | 6.8× | 22.8× | 13.9× |
| **Maximum** | — | **232,927** | **230,193** | **31,394** | **10,863** | **64.7%** | **42.6%** | **12.7×** | **30.0×** | **22.1×** |
| **75th Percentile** | — | **180,300** | **180,312** | **18,535** | **6,803** | **58.4%** | **37.8%** | **10.3×** | **28.4×** | **20.7×** |
| **Peer Median** | — | **68,334** | **66,055** | **8,472** | **3,280** | **54.1%** | **32.1%** | **8.4×** | **23.1×** | **17.9×** |
| **25th Percentile** | — | **10,548** | **10,492** | **1,125** | **368** | **50.8%** | **29.7%** | **7.2×** | **22.1×** | **14.8×** |
| **Minimum** | — | **7,982** | **8,184** | **885** | **297** | **46.4%** | **22.7%** | **6.1×** | **19.6×** | **13.0×** |
| **ASML Holding N.V.** | **`ASML.AS`** | **459,433** | **446,027** | **39,474** | **16,242** | **54.3%** | **38.6%** | **11.3×** | **27.5×** | **21.5×** |

*Source: Yahoo Finance closing data 2026-11-27; ASML LTM Q3 2026 per Q3 2026 Form 6-K and Model FY27E Diluted EPS (€55.65).*  
*\*Note: Tokyo Electron (`8035.T`) Yahoo Finance forward EPS contains an unadjusted stock-split anomaly and is marked `"NM"`.*

**Relative Multiple Selection & Premium Rationale:** ASML currently trades at **27.5× LTM EV/EBITDA** (between peer Median 23.1× and 75th percentile 28.4×) and **21.5× our FY2027E EPS (€55.65)** (aligned with high-margin peers `KLAC` 19.9×, `BESI` 21.5×, and `NVMI` 22.1×). Because ASML is the **sole global EUV monopolist** with superior 2027E growth (+28.6% YoY), expanding gross margins (56.5% -> 59.5%), and €10.0B net cash, we apply:
- **20.5× FY2027E EBITDA (€26,029M)** *(Range: 18.0× Low / 23.0× High)* -> **€1,426.32/sh** *(Range: €1,256.64 – €1,596.00)*.
- **25.0× FY2027E Diluted EPS (€55.65)** *(~18% monopoly premium over KLAC/BESI/NVMI; Range: 17.9× Peer Median Low / 28.0× High)* -> **€1,391.21/sh** *(Range: €994.44 – €1,558.16)*.
- *Precedent M&A Transactions:* Assigned **0% weight** — at a €460B market capitalization and sovereign European strategic status, a control takeover of ASML is legally and practically impossible.

---

## 6. Valuation Reconciliation & Scenario Analysis

### Multi-Methodology Football Field Reconciliation (60% DCF / 40% Comps)

| Valuation Methodology | Low (€) | Base (€) | High (€) | Weight | Weighted Base (€) | Base ($ USD) | Implied Return (EUR) |
|---|---:|---:|---:|---:|---:|---:|---:|
| DCF — Perpetuity Growth (`WACC 9.33%, g 3.25%`) | €1,033.99 | €1,184.06 | €1,392.87 | 30% | €355.22 | $1,299.15 | -1.2% |
| DCF — Exit Multiple (`19.0× FY30E EBITDA`) | €1,357.80 | €1,515.79 | €1,680.56 | 30% | €454.74 | $1,663.12 | +26.5% |
| Trading Comps — `EV / FY2027E EBITDA` (`20.5×`) | €1,256.64 | €1,426.32 | €1,596.00 | 20% | €285.26 | $1,564.96 | +19.1% |
| Trading Comps — `Forward FY2027E P/E` (`25.0×`) | €994.44 | €1,391.21 | €1,558.16 | 20% | €278.24 | $1,526.44 | +16.1% |
| 52-Week Trading Range *(Reference Only)* | €866.40 | €1,198.00 | €1,741.00 | 0% | €0.00 | $1,314.45 | 0.0% |
| **Blended 12-Month Target Price** | **€1,167.75** | **€1,373.46** | **€1,552.86** | **100%** | **€1,373.46** | **$1,506.96** | **+14.6%** |
| **Rounded 12-Month Target Price** | — | **€1,370.00** | — | — | **€1,370.00** | **$1,510.00** | **+14.4%** |

### Bear / Base / Bull Scenario Cross-Check (`Scenarios` Tab Live Toggles)

| Scenario | Prob. | 25A–30E Rev CAGR | FY30E Rev (€B) | FY30E GM | FY30E EPS | Blended Target (€) | Target ($) | Implied Return | Weighted Contrib. (€) |
|---|---:|---:|---:|---:|---:|---:|---:|---:|---:|
| **Bear (`Case 1`)** | 25% | 15.1% | €66.0B | 57.5% | €69.00 | **€1,018.73** | $1,117.75 | -15.0% | €254.68 |
| **Base (`Case 2`)** | 50% | 19.3% | €79.1B | 59.5% | €87.85 | **€1,373.46** | $1,506.96 | +14.6% | €686.73 |
| **Bull (`Case 3`)** | 25% | 22.8% | €91.1B | 61.0% | €105.50 | **€1,706.67** | $1,872.56 | +42.5% | €426.67 |
| **Prob.-Weighted** | **100%** | **19.1%** | **€78.8B** | **59.4%** | **€87.55** | **€1,368.08** | **$1,501.06** | **+14.2%** | **€1,368.08** |

---

## 7. Key Upcoming Catalysts & Valuation Risks

### Dated Catalysts (Next 12 Months)
1. **January 27, 2027 — Q4 & FY2026 Annual Earnings + Annual Backlog Disclosure:** First full backlog update since ASML stopped publishing quarterly bookings; Q4 revenue execution vs. €14.2–€15.2B guidance and initial FY2027 revenue/margin outlook (ASML Financial Calendar).
2. **February 24, 2027 — Publication of FY2026 Annual Report (Form 20-F):** Full audited system unit, ASP, customer concentration, and regional breakdown for 2026.
3. **Q1–Q2 2027 — Intel 14A Risk Production & High-NA 90%+ Fleet Availability Confirmation:** Validates commercial HVM readiness of `EXE:5200B` and triggers broader High-NA multi-unit ordering ahead of Samsung's 2028 DRAM ramp.
4. **June 10, 2027 — ASML Capital Markets Day (Major Catalyst):** Management has formally confirmed it will update its long-term 2030/2032 financial model (currently €44–€60B revenue, 56%–60% GM — already eclipsed by FY2026E run-rate). A revised €65–€85B+ 2030/2032 target could catalyze an immediate multiple expansion toward our Bull Case.

### Quantified Valuation Risks
1. **US MATCH Act / China Servicing Restrictions (-€150 to -€220/sh downside `[ASSUMPTION]`):** Prohibiting ASML from servicing installed Chinese DUV fleets (~15%–20% of revenue) would compress FY27–FY28E IBM revenue and high-margin service profits, pulling valuation toward our €1,020 Bear Case.
2. **AI CapEx Digestion / 2028–2029 Air-Pocket (-€200 to -€300/sh):** If hyperscaler AI ROI disappoints and Memory/Foundry CapEx resets downward just as ASML brings +30%–60% incremental EUV/ArFi capacity online, gross margins could drop 200–300 bps on fixed-cost deleverage.
3. **WACC / Rate Sensitivity (+/-€115/sh per 50 bps WACC):** Each +50 bps increase in German 10Y Bund yields or equity risk premium reduces Perpetuity DCF intrinsic value by ~€89–€104/sh (nearly -8%).
4. **Upside Risk to Our Hold Rating (+€300+/sh):** Confirmed >30% 2028 capacity expansion paired with firm 2029–2030 customer slot orders, a watered-down or shelved MATCH Act, and a €75B+ June 2027 CMD revenue target would lift fair value cleanly into the €1,600–€1,710 range.

DRAFT — FOR INTERNAL ANALYST REVIEW ONLY (NOT INVESTMENT ADVICE)

# VALUATION ANALYSIS: Shopify Inc. (NASDAQ: SHOP)

**Date:** November 28, 2026  
**Prepared for Review By:** [ANALYST NAME — REVIEW REQUIRED]  
**Current Share Price (Close 2026-11-27):** $141.78  
**12-Month Price Target:** **$107.00** (Implied Return: **-24.5%**)  
**Standardized Rating:** **SELL** *(Buy >= +15.0% | Hold -10.0% to +15.0% | Sell <= -10.0%)*  
**Fully Diluted Shares (TSM):** 1,295.04M | **Fully Diluted Market Cap:** $183,611M ($183.6B) | **Core Operating EV:** $172,911M ($172.9B)  
**Source Model:** `research/companies/SHOP/models/SHOP_Financial_Model_2026-11-28.xlsx` *(1,728 live formulas; `recalc_xlsx.py` PASS, `validate_dcf.py` PASS)*

---

## 1. EXECUTIVE VALUATION SUMMARY

Shopify Inc. ("Shopify") is an extraordinary, wide-moat global commerce franchise—facilitating $378.4 billion in FY2025 GMV (+29.5% YoY) and $119.1 billion in Q3 2026 GMV (+29.5% YoY), expanding GAAP operating income +66% YoY in Q3 2026 to a 15.2% margin, generating 21.8% quarterly FCF margins, and holding **$10.70 billion in cash, fixed-income securities, and strategic equity investments against $0 financial debt** (Q3 2026 Form 10-Q, filed 2026-11-03).

However, institutional equity research requires separating **business quality (elite 4.9/5 moat)** from **stock valuation**. At **$141.78 per share** (NASDAQ close November 27, 2026), Shopify trades at **12.2x LTM Core EV/Revenue**, **9.0x FY2027E Core EV/Revenue**, **82.5x LTM GAAP EV/EBITDA**, and **57.6x Forward P/E** in a **4.94% 10-Year US Treasury yield regime** (`^TNX`). Across our 8-company USD commerce, enterprise SaaS, and embedded-payments peer group, the median trades at **2.9x NTM EV/Revenue** (75th percentile: 3.3x; max: 3.8x) and **19.0x LTM EV/EBITDA** (75th percentile: 28.6x; max: 31.9x).

Even under constructive Base Case operating assumptions—projecting **18.7% 5-year Revenue CAGR** (FY2026E $15,372M → FY2031E $36,042M), **+880 bps of GAAP EBIT margin expansion** (14.3% → 23.1%, fully expensing Stock-Based Compensation), **22.9% FY2031E Levered FCF margin**, a **25.0x FY2031E Exit EV/EBITDA multiple**, **8.0x FY2027E NTM Revenue** (~2.4x peer 75th percentile), and **40.0x FY2027E GAAP EBITDA**—our multi-methodology valuation yields a **Blended 12-Month Price Target of $107.00** (exact $107.04), implying **-24.5% downside** and a **SELL** rating under our standardized rating framework. Our scenario probability-weighted expected value (**20% Bear $66 / 60% Base $107 / 20% Bull $154 = $108.20/share**, -23.7%) independently corroborates this valuation conclusion. We view a pullback toward **$100–$115/share** as the appropriate institutional entry zone to own this premier compounder with an adequate margin of safety.

---

## 2. DISCOUNTED CASH FLOW (DCF) VALUATION

### A. Weighted Average Cost of Capital (`WACC` Tab — Gross Capitalization `E + D + P`)
Following institutional gross-capitalization WACC methodology, we weight capital tranches strictly on Market Value of Equity (`E`), Total Gross Financial Debt (`D`), and Preferred Stock (`P`), excluding ASC 842 operating lease liabilities ($188M as of Q3 2026, since lease rent is already expensed inside GAAP EBIT/UFCF):

| WACC Component | Value | Basis / Source |
|---|---:|---|
| Risk-Free Rate (`Rf`) | **4.94%** | 10-Year US Treasury Yield (`^TNX` = 4.936%, close 2026-11-27) |
| Adjusted Equity Beta | **1.40** | `[ASSUMPTION]` 2Y–3Y Blume-adjusted monthly regression vs S&P 500 (1.31–1.47); 8-peer median 1.45; excludes 2021–22 COVID distortion (5Y raw 2.66) |
| Equity Risk Premium (`ERP`) | **4.50%** | `[ASSUMPTION]` Damodaran implied US ERP in ~5% Treasury yield regime |
| **Cost of Equity (`Ke`)** | **11.24%** | `4.94% + 1.40 × 4.50%` |
| Pre-Tax Cost of Debt (`Kd`) | 7.50% | Q3 2026 10-Q Note 8: RBC $100M revolver effective rate ($0 drawn) |
| Marginal Tax Rate (`t`) | 19.00% | `[ASSUMPTION]` Normalized blended global statutory tax rate |
| After-Tax Cost of Debt | 6.08% | `7.50% × (1 - 19.0%)` |
| Fully Diluted Market Cap (`E`) | $183,611M | `$141.78 × 1,295.04M` TSM diluted shares |
| Total Gross Financial Debt (`D`) | $0M | 0.125% Convertible Notes matured Nov 2025 ($0 debt; $188M leases excluded) |
| Preferred Stock (`P`) | $0M | Q3 2026 10-Q ($0 preferred shares) |
| **Capitalization Weights (`We / Wd / Wp`)** | **100.0% / 0.0% / 0.0%** | Sum check = 100.00% |
| **Weighted Average Cost of Capital (`WACC`)** | **11.24%** | Named range `DCF_WACC` (`WACC!C28`) |

### B. Explicit 5-Year Unlevered Free Cash Flow (`FY2027E–FY2031E`, Base Case `[ASSUMPTION]`)
Because our valuation date is November 28, 2026, `FY2026E` ($15,372M revenue, anchored on 9M 2026 actuals plus Q4 2026 management guidance) serves as our base/bridge year, and we discount the **five full forward fiscal years `FY2027E–FY2031E`** using the mid-year convention (`t = 0.5, 1.5, 2.5, 3.5, 4.5`). Crucially, **Stock-Based Compensation is treated strictly as a real economic expense** inside GAAP EBIT and UFCF (never added back to UFCF without equivalent cash dilution cost):

| Unlevered FCF Build ($M) | FY2026E (Base) | FY2027E | FY2028E | FY2029E | FY2030E | FY2031E | 5Y Total / CAGR |
|---|---:|---:|---:|---:|---:|---:|---:|
| Total Revenue | $15,372 | $19,183 | $23,305 | $27,568 | $31,844 | $36,042 | 18.6% CAGR |
| GAAP Operating Income (EBIT) | $2,204 | $3,193 | $4,380 | $5,660 | $7,007 | $8,333 | 30.5% CAGR |
| *GAAP EBIT Margin (%)* | *14.3%* | *16.6%* | *18.8%* | *20.5%* | *22.0%* | *23.1%* | *+880 bps* |
| Less: Cash Taxes on EBIT | ($375) | ($575) | ($810) | ($1,075) | ($1,331) | ($1,583) | — |
| **NOPAT** | **$1,829** | **$2,618** | **$3,570** | **$4,584** | **$5,676** | **$6,749** | — |
| Plus: D&A | $29 | $38 | $47 | $55 | $64 | $72 | — |
| Less: Capital Expenditures | ($23) | ($48) | ($58) | ($69) | ($80) | ($90) | — |
| Plus/(Less): Change in Operating NWC | $243 | $185 | $175 | $124 | $148 | $193 | — |
| **Unlevered Free Cash Flow (UFCF)** | **$2,078** | **$2,794** | **$3,733** | **$4,694** | **$5,808** | **$6,925** | **$23,954** |
| *UFCF Margin (%)* | *13.5%* | *14.6%* | *16.0%* | *17.0%* | *18.2%* | *19.2%* | — |
| Memo: GAAP EBITDA | $2,233 | $3,231 | $4,426 | $5,715 | $7,071 | $8,405 | — |
| Mid-Year Discount Period (`t - 0.5`) | Base | 0.5 | 1.5 | 2.5 | 3.5 | 4.5 | — |
| Discount Factor (`WACC = 11.24%`) | — | 0.9481 | 0.8523 | 0.7662 | 0.6888 | 0.6192 | — |
| **Present Value of Explicit UFCF** | — | **$2,649** | **$3,182** | **$3,597** | **$4,001** | **$4,288** | **$17,716** |

### C. Terminal Value, Complete Enterprise-to-Equity Bridge & TV Diagnostic Disclosure
We compute **both** Terminal Value methods with exact discounting discipline—**mid-year `N - 0.5 = 4.5`** for Perpetuity Growth TV and **strict end-of-year `N = 5.0`** for Exit Multiple TV—and apply the full balance-sheet equity bridge cleanly separating Cash & Marketable Securities, Long-Term Fixed Income, and Strategic Equity Investments:

| Valuation Bridge ($M except per-share) | Method 1: Perpetuity Growth (`g = 3.25%`) | Method 2: Exit Multiple (`25.0x` FY31E EBITDA) |
|---|---:|---:|
| PV of Explicit 5-Year UFCFs (`FY27E–FY31E`) | $17,716 | $17,716 |
| Undiscounted Terminal Value | $89,483 | $210,118 |
| TV Discount Factor (`t = 4.5` Perp / `t = 5.0` Exit) | 0.6192 | 0.5871 |
| **Present Value of Terminal Value** | **$55,407** | **$123,355** |
| *Terminal Value % of Implied EV (Diagnostic)* | *75.8% (Perp)* | *87.4% (Exit)* |
| **Implied Enterprise Value (EV)** | **$73,123** | **$141,072** |
| *Implied Terminal EV / FY31E EBITDA* | *10.6x* | *25.0x* |
| Less: Total Gross Financial Debt (excl. ASC 842 leases) | $0 | $0 |
| Less: Preferred Stock & NCI | $0 | $0 |
| Plus: Cash & Short-Term Marketable Securities (Q3 26A) | $4,727 | $4,727 |
| Plus: Long-Term Fixed-Income Investments (Q3 26A) | $524 | $524 |
| Plus: Strategic Equity & Other Inv. + Flexport (Q3 26A) | $5,449 | $5,449 |
| **Implied Equity Value** | **$83,823** | **$151,772** |
| Fully Diluted Shares (TSM: 1,286.52M Basic + 4.35M RSU + 4.17M Opt) | 1,295.04M | 1,295.04M |
| **Implied Share Price ($/share)** | **$64.73** | **$117.19** |
| *Implied Upside / (Downside) vs. $141.78* | *-54.3%* | *-17.3%* |

**Diagnostic Disclosure on Terminal Value Concentration (`75.8%` of EV):** `validate_dcf.py` flags a standard diagnostic warning that Perpetuity Terminal Value represents `75.8%` of EV (above the `50%–70%` mature-company benchmark). We deliberately retain our fundamental WACC (`11.24%`) and terminal growth (`3.25%`) rather than artificially tuning inputs to clear the diagnostic. Because Shopify is compounding revenue at ~18.6% annually and still growing ~13.2% in Year 5 (`FY2031E`), cash flows are structurally back-end weighted. Moreover, truncating a 13% grower immediately to 3.25% perpetuity after Year 5 implies an artificially depressed 10.6x terminal EV/EBITDA multiple; accordingly, we assign **45% weight to the Exit Multiple DCF ($117.19)** and **15% weight to the Perpetuity Growth DCF ($64.73)**.

### D. Live-Formula 5×5 Sensitivity Tables (`DCF` Tab)

**1. Perpetuity Growth DCF — WACC vs. Terminal Growth Rate (`$/share`, Center = `$64.73`):**

| WACC \ Terminal Growth (`g`) | 2.75% | 3.00% | **3.25% (Base)** | 3.50% | 3.75% |
|---|---:|---:|---:|---:|---:|
| **10.24% (-100 bps)** | $69.59 | $71.34 | $73.22 | $75.24 | $77.41 |
| **10.74% (-50 bps)** | $65.56 | $67.07 | $68.69 | $70.41 | $72.26 |
| **11.24% (Base WACC)** | $62.01 | $63.33 | **$64.73** | $66.22 | $67.80 |
| **11.74% (+50 bps)** | $58.86 | $60.01 | $61.24 | $62.53 | $63.91 |
| **12.24% (+100 bps)** | $56.05 | $57.06 | $58.14 | $59.27 | $60.48 |

**2. Exit Multiple DCF — WACC vs. FY2031E Exit EV/EBITDA Multiple (`$/share`, Center = `$117.19`):**

| WACC \ FY31E Exit Multiple | 20.0x | 22.5x | **25.0x (Base)** | 27.5x | 30.0x |
|---|---:|---:|---:|---:|---:|
| **10.24% (-100 bps)** | $102.01 | $111.97 | $121.94 | $131.90 | $141.87 |
| **10.74% (-50 bps)** | $100.05 | $109.79 | $119.53 | $129.28 | $139.02 |
| **11.24% (Base WACC)** | $98.14 | $107.67 | **$117.19** | $126.72 | $136.24 |
| **11.74% (+50 bps)** | $96.29 | $105.60 | $114.92 | $124.23 | $133.54 |
| **12.24% (+100 bps)** | $94.48 | $103.59 | $112.70 | $121.81 | $130.91 |

*Key Insight:* Even at the top-right corner of our Exit Multiple sensitivity grid (**10.24% WACC and 30.0x FY31E GAAP EBITDA**), implied intrinsic value reaches **$141.87/share**—essentially equal to today's **$141.78** market price—demonstrating the severe lack of valuation margin of safety at current levels.

---

## 3. COMPARABLE COMPANY ANALYSIS (`Comparable Companies` Tab)

We benchmark Shopify against **8 USD-reporting public peers** spanning global e-commerce marketplaces (`AMZN`, `MELI`), enterprise commerce SaaS (`CRM`, `ADBE`), vertical commerce & POS/payments (`XYZ`, `TOST`), cross-border DTC enablement (`GLBE`), and SMB web/commerce infrastructure (`GDDY`) as of market close November 27, 2026:

| Company | Ticker | Mkt Cap ($M) | Core EV ($M) | LTM Rev ($M) | NTM Rev ($M) | Rev Gr (%) | Gross Mgn | EBITDA Mgn | FCF Mgn | Rule of 40 | EV/LTM Rev | EV/NTM Rev | EV/LTM EBITDA |
|---|---|---:|---:|---:|---:|---:|---:|---:|---:|---:|---:|---:|---:|
| Amazon.com | AMZN | $2,747,835 | $2,938,450 | $797,455 | $960,548 | 12.1% | 51.4% | 23.0% | -4.4% | 7.7% | 3.7x | 3.1x | 16.0x |
| MercadoLibre | MELI | $77,714 | $86,500 | $38,523 | $53,775 | 45.1% | 46.7% | 10.2% | -6.7% | 38.4% | 2.2x | 1.6x | 21.9x |
| Salesforce | CRM | $163,127 | $194,100 | $43,938 | $50,737 | 10.8% | 77.3% | 29.4% | 40.4% | 51.2% | 4.4x | 3.8x | 15.0x |
| Adobe | ADBE | $91,380 | $92,525 | $25,970 | $29,037 | 12.9% | 89.3% | 38.2% | 36.0% | 48.9% | 3.6x | 3.2x | 9.3x |
| Block (Square) | XYZ | $46,959 | $46,213 | $25,646 | $29,210 | 9.9% | 47.7% | 6.1% | 3.3% | 13.2% | 1.8x | 1.6x | 29.3x |
| Global-E Online | GLBE | $6,413 | $6,089 | $1,202 | $1,737 | 42.3% | 44.6% | 17.9% | 20.0% | 62.3% | 5.1x | 3.5x | 28.3x |
| Toast | TOST | $20,143 | $18,258 | $7,152 | $8,889 | 21.3% | 27.1% | 8.0% | 6.7% | 28.0% | 2.6x | 2.1x | 31.9x |
| GoDaddy | GDDY | $12,500 | $15,177 | $5,181 | $5,529 | 8.9% | 63.7% | 27.5% | 28.3% | 37.2% | 2.9x | 2.7x | 10.6x |
| **Maximum** | — | — | — | — | — | **45.1%** | **89.3%** | **38.2%** | **40.4%** | **62.3%** | **5.1x** | **3.8x** | **31.9x** |
| **75th Percentile** | — | — | — | — | — | **26.6%** | **67.1%** | **28.0%** | **30.2%** | **49.5%** | **3.9x** | **3.3x** | **28.6x** |
| **Median** | — | — | — | — | — | **12.5%** | **49.6%** | **20.5%** | **13.4%** | **37.8%** | **3.2x** | **2.9x** | **19.0x** |
| **25th Percentile** | — | — | — | — | — | **10.6%** | **46.2%** | **9.7%** | **1.4%** | **24.3%** | **2.5x** | **1.9x** | **13.9x** |
| **Minimum** | — | — | — | — | — | **8.9%** | **27.1%** | **6.1%** | **-6.7%** | **7.7%** | **1.8x** | **1.6x** | **9.3x** |
| **Shopify (Core EV*)** | **SHOP** | **$183,611** | **$172,911** | **$14,167** | **$19,183** | **33.0%** | **47.5%** | **14.8%** | **18.8%** | **51.8%** | **12.2x** | **9.0x** | **82.5x** |

*Source: Yahoo Finance closing prices (2026-11-27), SEC filings, and internal SHOP model. Rule of 40 = YoY Revenue Growth + LTM FCF Margin. SHOP Core EV deducts $4,727M cash/ST securities, $524M LT fixed income, and $5,449M strategic equity investments.*

**Relative Valuation Takeaway:** Shopify clearly deserves a substantial premium over the peer group—its **51.8% Rule of 40** (`33.0%` FY26E growth + `18.8%` LTM FCF margin) beats the peer 75th percentile (49.5%) and dwarfs the peer median (37.8%). However, at **9.0x FY27E Core EV/Revenue** (more than **3.1x the peer median** of 2.9x and **2.4x the peer maximum** of 3.8x) and **82.5x LTM GAAP EV/EBITDA**, the market is already over-paying for that superiority. Applying generous growth-adjusted multiples of **6.5x–8.0x–9.5x FY2027E Revenue** implies **$96.28–$118.50–$140.72/share**, while **34.0x–40.0x–46.0x FY2027E GAAP EBITDA** implies **$84.83–$99.81–$114.78/share**.

---

## 4. BLENDED PRICE TARGET, FOOTBALL FIELD & SCENARIO CROSS-CHECK

| Valuation Methodology | Metric / Basis | Low ($/sh) | Base ($/sh) | High ($/sh) | Weight | Weighted Base | Implied Return |
|---|---|---:|---:|---:|---:|---:|---:|
| DCF — Exit Multiple (Primary DCF) | 22.5x–25.0x–27.5x FY31E EBITDA | $105.60 | $117.19 | $129.28 | 45% | $52.74 | -17.3% |
| DCF — Perpetuity Growth | WACC ±50bps / g 3.00%–3.50% | $60.01 | $64.73 | $70.41 | 15% | $9.71 | -54.3% |
| Trading Comps — EV / NTM Revenue | 6.5x–8.0x–9.5x FY27E Revenue | $96.28 | $118.50 | $140.72 | 25% | $29.63 | -16.4% |
| Trading Comps — EV / NTM EBITDA | 34.0x–40.0x–46.0x FY27E EBITDA | $84.83 | $99.81 | $114.78 | 15% | $14.97 | -29.6% |
| Precedent M&A Cross-Check* | 9.0x–11.0x–13.0x LTM Revenue | $98.45 | $120.33 | $142.21 | 0% | $0.00 | -15.1% |
| **Blended 12-Month Intrinsic Value** | **Weighted Sum (100%)** | **$93.32** | **$107.04** | **$121.13** | **100%** | **$107.04** | **-24.5%** |
| **12-Month Price Target (Rounded)** | **SELL (<= -10.0% Threshold)** | — | **$107.00** | — | — | **$107.00** | **-24.5%** |

*\*Precedent M&A assigned 0% weight per institutional control-premium guardrail; near-term acquisition is highly unlikely given $183.6B market cap and CEO Tobias Lütke's 40.02% Founder Share voting control.*

### Scenario Probability-Weighted Expected Value Cross-Check `[ASSUMPTION]`

| Scenario | Probability | FY26E–31E Rev CAGR | FY31E EBIT Mgn | FY31E Exit Mult. | Implied Target ($/sh) | Weighted Contrib. | vs. $141.78 |
|---|---:|---:|---:|---:|---:|---:|---:|
| **Bear Case (Case 1)** | 20% | 11.4% | 15.4% | 20.0x | $66.00 | $13.20 | -53.4% |
| **Base Case (Case 2)** | 60% | 18.7% | 23.1% | 25.0x | $107.00 | $64.20 | -24.5% |
| **Bull Case (Case 3)** | 20% | 24.1% | 27.6% | 30.0x | $154.00 | $30.80 | +8.6% |
| **Probability-Weighted EV** | **100%** | — | — | — | **$108.20** | **$108.20** | **-23.7%** |

---

## 5. KEY CATALYSTS & RISKS TO OUR SELL RATING

### Key Upcoming Catalysts (Next 12 Months)
1. **Black Friday / Cyber Monday (BFCM) 2026 GMV Release (Early Dec 2026):** Typically ~12% of Q4 GMV; critical real-time gauge of holiday consumer resilience and Shop Pay share.
2. **Q4 / FY2026 Earnings & FY2027 Outlook (Feb 2027):** Key test of whether Q4 revenue beats "low-thirties" guidance and whether Q1/FY2027 revenue growth decelerates below 25% against tough comps.
3. **Agentic Commerce / UCP Monetization Milestones (H1 2027):** Commercial traction of Universal Commerce Protocol across Google/OpenAI shopping surfaces and whether Shopify captures incremental take-rate lift.
4. **Remaining $2.52B Buyback Execution Pace (FY2027):** Repurchase cadence above $140/share vs. opportunistic deployment on pullbacks.
5. **10-Year Treasury Yield Trajectory (`^TNX`):** Any sustained move above 5.25% pressures long-duration 58x P/E software valuations; conversely, a drop toward 4.0% would relieve multiple compression.

### Key Upside Risks to Our SELL Rating (What Could Prove Us Wrong)
1. **Sustained >25%–30% Revenue Growth Through FY2028:** Faster-than-modeled enterprise replatforming, Europe/APAC share gains, and B2B GMV scaling could push results toward our Bull Case ($154/share).
2. **AI-Driven Operating Leverage Beyond 27% GAAP EBIT Margins:** If flat headcount + Sidekick automation drive OpEx below 20% of revenue while monetizing AI tools at SaaS margins, intrinsic value expands materially.
3. **Sharp Interest Rate Cuts (WACC Compression):** A 150–200 bps decline in 10Y Treasury yields would lower WACC toward ~9.5%, adding $25–$35/share to intrinsic DCF value.
4. **Monetization / Re-Rating of $5.45B Strategic Equity Portfolio:** Major appreciation or liquidity events in Affirm ($1.41B), Global-E ($0.88B), Klaviyo ($0.29B), Flexport ($0.54B), or private AI/fintech holdings ($2.31B).

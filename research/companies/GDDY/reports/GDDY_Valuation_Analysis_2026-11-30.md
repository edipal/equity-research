DRAFT — FOR INTERNAL ANALYST REVIEW ONLY (NOT INVESTMENT ADVICE)

# VALUATION ANALYSIS: GoDaddy Inc. (NYSE: GDDY)

**Date:** 2026-11-30 (Market Anchor: 2026-11-27 NYSE Close)
**Prepared for Review By:** [ANALYST NAME — REVIEW REQUIRED]
**Linked Financial Model:** `research/companies/GDDY/models/GDDY_Financial_Model_2026-11-30.xlsx`

---

## 1. EXECUTIVE VALUATION SUMMARY & RECOMMENDATION

We initiate coverage of **GoDaddy Inc. (NYSE: GDDY)** with a **BUY** rating and a **12-Month Price Target of $155.00** (unrounded blended valuation: $154.68), representing **+50.4% implied upside** from the November 27, 2026 NYSE closing price of **$103.07** (52-week range: $71.59–$131.74; Market Cap: **$12,672.0M** / $12.67B; Enterprise Value: **$15,306.0M** / $15.31B).

| Headline Valuation Metric | Value | Source / Basis |
|---|---|---|
| **Standardized Rating** | **BUY** | Implied Return >= +15.0% (`+50.4%`) |
| **Current Share Price (2026-11-27 Close)** | **$103.07** | NYSE Close via `yfinance` (2026-11-27) |
| **12-Month Target Price (Rounded)** | **$155.00** | Unrounded Blended Target: `$154.68` |
| **Implied 12-Month Return** | **+50.4%** | `($155.00 / $103.07) - 1` |
| **52-Week Trading Range** | **$71.59 – $131.74** | `yfinance` 52W intraday low/high (2026-11-27) |
| **Fully Diluted Shares (TSM, Q3 2026)** | **122.945M** | `122.328M` Basic + `0.515M` RSUs + `0.102M` Option TSM |
| **Current Market Capitalization** | **$12,672.0M** | `$103.07 × 122.945M` diluted shares |
| **Current Enterprise Value (EV)** | **$15,306.0M** | Mkt Cap + `$3,810.7M` Gross Debt - `$1,119.8M` Cash - `$56.9M` Equity Inv |
| **WACC / Terminal Growth (`g`) / Exit Mult** | **8.79% / 2.50% / 11.0x** | Gross-Cap WACC (`Rf 4.94%`, `Beta 0.941`, `ERP 5.50%`) |
| **Bear / Base / Bull Blended Targets** | **$103.42 / $154.68 / $213.68** | Prob-Weighted Expected Value (20/60/20): **`$156.23`** (`+51.6%`) |

**Core Valuation Thesis:** At $103.07 (down ~22% from its 52-week high), GoDaddy trades at just **10.9x LTM GAAP EV/EBITDA** (**8.9x LTM Non-GAAP NEBITDA**), **8.7x LTM True Post-SBC P/FCF** (**11.5% Post-SBC FCF yield**; 14.0% Management FCF yield), and **11.9x FY2027E GAAP P/E** ($8.66 GAAP Diluted EPS). Crucially, our rigorous **Bear Case ($103.42/sh)** — which explicitly assumes AI website-builder disruption slows A&C growth to ~4%, Core slows to ~1%, GAAP EBIT margins compress by 340 bps to 22.9%, and terminal growth drops to 2.00% — sits directly at today's spot price! In other words, investors at $103.07 are buying a mission-critical 85%-retention SMB franchise with $3.53B of negative-working-capital deferred revenue float and a ~$1.4B+/year buyback engine at its **downside floor**, receiving GoDaddy Airo's $100M+ annualized bookings inflection and ICANN's 2026 gTLD expansion wave as essentially free call options.

---

## 2. GAAP VS. NON-GAAP & SBC ACCOUNTING DISCIPLINE

A critical institutional distinction in valuing GoDaddy is the spread between **Management's Non-GAAP metrics** (which exclude Stock-Based Compensation of ~$280M–$318M/year) and **True Economic Post-SBC Cash Flow**:

| Cash Flow & Earnings Metric ($M, except %) | FY2024A | FY2025A | LTM Q3 26 | FY2026E | FY2027E | FY2030E |
|---|---|---|---|---|---|---|
| Total Revenue | $4,573.2 | $4,951.1 | $5,180.6 | $5,248.9 | $5,522.0 | $6,341.7 |
| **GAAP Operating Income (EBIT — Post-SBC)** | **$893.5** | **$1,127.3** | **$1,332.5** | **$1,380.5** | **$1,496.5** | **$1,801.0** |
| *GAAP EBIT Margin (%)* | *19.5%* | *22.8%* | *25.7%* | *26.3%* | *27.1%* | *28.4%* |
| **GAAP EBITDA (EBIT + D&A — Post-SBC)** | **$1,028.8** | **$1,243.9** | **$1,409.5** | **$1,448.7** | **$1,562.7** | **$1,877.1** |
| Plus: Stock-Based Compensation (Embedded in OpEx) | $299.9 | $317.8 | $289.6 | $283.4 | $281.6 | $285.4 |
| Plus: Restructuring & Other Non-GAAP Adj. | $67.2 | $24.2 | $29.0 | $20.7 | $16.0 | $17.7 |
| **Normalized EBITDA (NEBITDA — Non-GAAP)** | **$1,395.9** | **$1,585.9** | **$1,728.1** | **$1,752.9** | **$1,860.4** | **$2,180.2** |
| *NEBITDA Margin (%)* | *30.5%* | *32.0%* | *33.4%* | *33.4%* | *33.7%* | *34.4%* |
| GAAP Operating Cash Flow (CFO) | $1,287.7 | $1,599.4 | $1,772.3 | $1,758.8 | $1,722.5 | $1,825.5 |
| Less: Capital Expenditures (CapEx) | ($26.6) | ($23.9) | ($28.5) | ($31.5) | ($33.1) | ($38.1) |
| **Management Non-GAAP FCF (Pre-SBC, +Restruct)** | **$1,355.5** | **$1,613.6** | **$1,768.2** | **$1,743.0** | **$1,700.4** | **$1,800.1** |
| **True Post-SBC Levered FCF (CFO - CapEx - SBC)** | **$961.2** | **$1,257.7** | **$1,454.2** | **$1,443.8** | **$1,407.7** | **$1,502.1** |
| *True Post-SBC FCF Margin (%)* | *21.0%* | *25.4%* | *28.1%* | *27.5%* | *25.5%* | *23.7%* |

*Source: FY2025 Form 10-K, Q3 2026 Form 10-Q/8-K, Internal Draft Model (`GDDY_Financial_Model_2026-11-30.xlsx`). Forward years `[ASSUMPTION]`.*

**Key Analytical Takeaways:**
1. **SBC Is Strictly Expensed in Our DCF:** Unlike sell-side notes that value GoDaddy on pre-SBC Management FCF (~$1.74B–$1.80B), our DCF strictly deducts SBC (~$282M–$285M/yr) inside GAAP EBIT and NEVER adds it back to UFCF. Positively, management is curbing SBC dilution (9M 2026 SBC fell 11.7% YoY to $212.8M; Q3 2026 fell 15.5% YoY to 5.0% of revenue).
2. **DTA Cash Tax Shield Normalization Explicitly Modeled:** GoDaddy paid just $16.5M in cash income taxes in FY2025 (~1.5% of EBIT) and guided ~$30M for FY2026 due to $845.7M of remaining Deferred Tax Assets on its Q3 2026 Balance Sheet. In our model, effective cash taxes step up smoothly from **5.0% (FY2026E) -> 11.5% (FY2027E) -> 17.5% (FY2028E) -> 21.5% (FY2029E) -> 23.5% steady-state (FY2030E)** as DTAs burn down, preventing any artificial inflation of Terminal Year UFCF.

---

## 3. WEIGHTED AVERAGE COST OF CAPITAL (WACC) BUILD

We compute a 3-tranche gross-capitalization WACC (`Market Cap E + Gross Principal Debt D + Preferred P = 100.0%`, excluding NCI per institutional standards) anchored on live November 27, 2026 market data:

| WACC Component | Symbol | Value | Source / Methodology |
|---|---|---|---|
| Risk-Free Rate (US 10Y Treasury) | `Rf` | **4.94%** | US 10Y Treasury (`^TNX`) close 2026-11-27 (`4.936%`) |
| Levered Equity Beta (5Y Monthly) | `Beta` | **0.941** | `yfinance` 5-year monthly beta vs. S&P 500 (2026-11-27) |
| Equity Risk Premium | `ERP` | **5.50%** | Institutional US ERP `[ASSUMPTION]` |
| **Cost of Equity (CAPM)** | **`Ke`** | **10.12%** | `4.94% + 0.941 × 5.50%` |
| Pre-Tax Cost of Debt | `Kd` | **5.75%** | Weighted market refinancing yield across BB+ debt stack `[ASSUMPTION]` |
| Marginal Corporate Tax Rate | `T` | **24.00%** | 21.0% federal + 3.0% blended state/foreign `[ASSUMPTION]` |
| **After-Tax Cost of Debt** | **`Kd(AT)`** | **4.37%** | `5.75% × (1 - 24.0%)` |
| Market Capitalization (`E`) | `We` | **76.88%** | `$12,672.0M / $16,482.7M` Gross Capitalization |
| Total Gross Principal Debt (`D`) | `Wd` | **23.12%** | `$3,810.7M / $16,482.7M` (Q3 2026 face value; $0 Preferred) |
| **Weighted Average Cost of Capital** | **`WACC`** | **8.79%** | `(76.88% × 10.12%) + (23.12% × 4.37%)` |

*Source: `WACC` tab in `GDDY_Financial_Model_2026-11-30.xlsx`, `yfinance` (2026-11-27), Q3 2026 Form 8-K.*

---

## 4. DISCOUNTED CASH FLOW (DCF) VALUATION (STRICTLY POST-SBC)

### Explicit 5-Year Post-SBC Unlevered Free Cash Flow Schedule (Base Case)

| DCF Line Item ($M) | FY2025A | FY2026E | FY2027E | FY2028E | FY2029E | FY2030E |
|---|---|---|---|---|---|---|
| Total Revenue | $4,951.1 | $5,248.9 | $5,522.0 | $5,795.7 | $6,067.2 | $6,341.7 |
| *YoY Growth (%)* | *8.3%* | *6.0%* | *5.2%* | *5.0%* | *4.7%* | *4.5%* |
| **GAAP Operating Income (EBIT — Post-SBC)** | **$1,127.3** | **$1,380.5** | **$1,496.5** | **$1,605.4** | **$1,698.8** | **$1,801.0** |
| *GAAP EBIT Margin (%)* | *22.8%* | *26.3%* | *27.1%* | *27.7%* | *28.0%* | *28.4%* |
| Effective Cash Tax Rate (DTA Normalization) | 1.5% | 5.0% | 11.5% | 17.5% | 21.5% | 23.5% |
| Less: Cash Taxes on EBIT | ($16.9) | ($69.0) | ($172.1) | ($280.9) | ($365.2) | ($423.2) |
| **NOPAT (Post-SBC)** | **$1,110.4** | **$1,311.4** | **$1,324.4** | **$1,324.5** | **$1,333.6** | **$1,377.8** |
| Plus: Depreciation & Amortization | $116.6 | $68.2 | $66.3 | $69.5 | $72.8 | $76.1 |
| Less: Capital Expenditures | ($23.9) | ($31.5) | ($33.1) | ($34.8) | ($36.4) | ($38.1) |
| Plus: Change in Net Working Capital (Def Rev Float) | $103.0 | $209.6 | $161.5 | $162.8 | $161.3 | $163.2 |
| **Unlevered Free Cash Flow (UFCF — Post-SBC)** | **$1,306.1** | **$1,557.8** | **$1,519.1** | **$1,522.0** | **$1,531.3** | **$1,579.0** |
| Mid-Year Discount Period (`t - 0.5`) | — | 0.5 | 1.5 | 2.5 | 3.5 | 4.5 |
| Present Value of Explicit UFCF (at 8.79% WACC) | — | **$1,493.5** | **$1,338.8** | **$1,232.9** | **$1,140.2** | **$1,078.8** |

### Terminal Value & Enterprise-to-Equity Bridge

| Valuation Bridge Line ($M, except per share) | Perpetuity Growth (Primary) | Exit Multiple (Cross-Check) |
|---|---|---|
| PV of Explicit 5-Year UFCFs (`t = 0.5` to `4.5`) | $6,284.2 | $6,284.2 |
| Terminal Assumption (`g` / FY30E GAAP EBITDA Multiple) | `2.50%` | `11.0x` |
| Undiscounted Terminal Value | $25,792.4 | $20,648.1 |
| Terminal Value Discount Period (Mid-Year `4.5` vs. End-of-Year `5.0`) | 4.5 yrs | 5.0 yrs |
| **PV of Terminal Value** | **$17,622.3** | **$13,551.9** |
| **Implied Enterprise Value (EV)** | **$23,906.5** | **$19,836.1** |
| *Terminal Value % of EV (Diagnostic Disclosure)* | *73.7%* | *68.3%* |
| Less: Total Gross Principal Debt (Q3 2026) | ($3,810.7) | ($3,810.7) |
| Less: Preferred Stock & NCI | $0.0 | $0.0 |
| Plus: Cash & Equivalents (Q3 2026) | $1,119.8 | $1,119.8 |
| Plus: Non-Operating Equity Investments (Q3 2026 Note 2) | $56.9 | $56.9 |
| **Implied Equity Value** | **$21,272.5** | **$17,202.1** |
| Divided by: TSM Diluted Shares (Q3 2026) | 122.945M | 122.945M |
| **Implied Share Price ($/sh)** | **$173.02** | **$139.92** |
| **Implied Upside vs. Current Price ($103.07)** | **+67.9%** | **+35.8%** |

**Diagnostic Disclosure on Terminal Value Concentration (`73.7%` of EV):** Under the Perpetuity Growth method (`WACC = 8.79%`, `g = 2.50%`), PV of Terminal Value represents **73.7%** of Implied EV — slightly above the 50%–70% mature-company diagnostic band. We intentionally retain fundamental WACC and `g` assumptions rather than tuning parameters to clear a diagnostic warning. This slightly elevated TV weight reflects GoDaddy's long-duration recurring subscription annuity (85%–90% retention) combined with modest 5-year compounding. Cross-checking via our strict end-of-year Exit Multiple DCF (`11.0x` FY30E GAAP EBITDA -> `TV% = 68.3%`, `$139.92/sh`, implied `g = 1.46%`) and Trading Comps (`$137.46–$143.12/sh`) confirms substantial intrinsic undervaluation across every lens.

### 5×5 Live-Formula DCF Sensitivity Matrix (WACC × Terminal Growth `g`)

| WACC \ Terminal `g` | 1.50% | 2.00% | **2.50% (Base)** | 3.00% | 3.50% |
|---|---|---|---|---|---|
| **7.79%** | $178.77 | $192.34 | $208.49 | $228.00 | $252.07 |
| **8.29%** | $164.48 | $175.87 | $189.22 | $205.11 | $224.31 |
| **8.79% (Base)** | $152.15 | $161.82 | **$173.02** | $186.17 | $201.80 |
| **9.29%** | $141.40 | $149.69 | $159.21 | $170.24 | $183.17 |
| **9.79%** | $131.95 | $139.13 | $147.29 | $156.65 | $167.51 |

*Source: `DCF` tab rows 71–76 (`GDDY_Financial_Model_2026-11-30.xlsx`). Notably, even at the most punitive corner (`WACC = 9.79%`, `g = 1.50%`), intrinsic value ($131.95) still sits **+28.0% above** today's $103.07 spot price!*

---

## 5. COMPARABLE COMPANY ANALYSIS & PRECEDENT M&A CROSS-CHECK

We benchmark GoDaddy against **10 live public peers** spanning domain registries (`VRSN`), SMB website/commerce platforms (`WIX`, `SHOP`, `XYZ`, `INTU`), developer/edge infrastructure (`GTLB`, `AKAM`, `NET`), and mature high-FCF subscription buyback compounders (`DBX`, `GEN`), using live market data as of **2026-11-27** (`yfinance`):

| Company (Ticker) | Price ($) | EV ($M) | LTM Rev ($M) | Rev Gr (%) | Gross Mgn | GAAP EBITDA Mgn | EV / LTM Rev | EV / GAAP EBITDA | Fwd P/E |
|---|---|---|---|---|---|---|---|---|---|
| VeriSign (VRSN) | $320.20 | $30,312 | $1,732 | 5.7% | 88.6% | 69.6% | 17.5x | 25.2x | 29.5x |
| Wix.com (WIX) | $65.25 | $3,821 | $2,199 | 12.9% | 66.6% | -7.1% | 1.7x | NM | 10.7x |
| Shopify (SHOP) | $141.78 | $171,534 | $14,167 | 31.6% | 47.5% | 18.3% | 12.1x | 66.3x | 55.6x |
| Block (XYZ) | $77.68 | $45,864 | $25,646 | 9.9% | 47.7% | 6.1% | 1.8x | 29.1x | 14.3x |
| Intuit (INTU) | $271.94 | $73,669 | $21,917 | 12.1% | 80.6% | 32.8% | 3.4x | 10.2x | 10.4x |
| GitLab (GTLB) | $45.57 | $6,444 | $1,055 | 21.3% | 85.9% | -5.6% | 6.1x | NM | 44.5x |
| Akamai (AKAM) | $90.62 | $19,501 | $4,390 | 6.4% | 56.4% | 23.6% | 4.4x | 18.8x | 13.6x |
| Cloudflare (NET) | $296.79 | $118,475 | $2,733 | 39.2% | 71.9% | -0.2% | 43.4x | NM | 178.0x |
| Dropbox (DBX) | $37.14 | $10,538 | $2,535 | 0.5% | 79.9% | 32.6% | 4.2x | 12.8x | 10.7x |
| Gen Digital (GEN) | $30.47 | $25,331 | $5,228 | 12.2% | 77.4% | 47.8% | 4.8x | 10.1x | 9.0x |
| **Maximum** | — | — | — | **39.2%** | **88.6%** | **69.6%** | **43.4x** | **66.3x** | **178.0x** |
| **75th Percentile** | — | — | — | **19.2%** | **80.5%** | **32.8%** | **10.6x** | **27.1x** | **40.8x** |
| **Median (All 10 Peers)** | — | — | — | **12.2%** | **74.7%** | **20.9%** | **4.6x** | **18.8x** | **14.0x** |
| **25th Percentile** | — | — | — | **7.3%** | **58.9%** | **1.4%** | **3.6x** | **11.5x** | **10.7x** |
| **Minimum** | — | — | — | **0.5%** | **47.5%** | **-7.1%** | **1.7x** | **10.1x** | **9.0x** |
| **Core Mature 5 Median (INTU/AKAM/DBX/GEN/WIX)** | — | — | — | **12.1%** | **77.4%** | **32.6%** | **4.2x** | **11.5x** | **10.7x** |
| **GoDaddy (GDDY) — GAAP / Post-SBC** | **$103.07** | **$15,306** | **$5,181** | **6.0%** | **63.7%** | **27.2%** | **3.0x** | **10.9x** | **11.9x*** |
| *Memo: GoDaddy — Non-GAAP NEBITDA Basis* | *$103.07* | *$15,306* | *$5,181* | *6.0%* | *63.7%* | *33.4%* | *3.0x* | *8.9x* | *9.2x** |

*Note: GDDY Fwd P/E `11.9x` is GAAP FY2027E EPS (`$8.66`); `9.2x` reflects `yfinance` street consensus Non-GAAP Forward P/E. Source: `Comparable Companies` tab (`GDDY_Financial_Model_2026-11-30.xlsx`), `yfinance` (2026-11-27).*

**Comps Valuation Derivation:** Because GoDaddy's growth (~5%–6%) and GAAP EBITDA margin (~27%–28%) align most closely with mature recurring-software compounders (`DBX` 12.8x, `AKAM` 18.8x, `INTU` 10.2x, `GEN` 10.1x; All-Peer Median `18.8x`, Core 5 Median `11.5x`), we apply a disciplined **10.5x–14.5x (Base 12.5x) FY2027E GAAP EV/EBITDA** (`$1,562.7M` -> **`$137.46/sh` Base**, `$112.04–$162.88` range) and **10.5x–14.5x (Base 12.5x) FY2027E Post-SBC P/FCF** (`$1,407.7M` -> **`$143.12/sh` Base**, `$120.22–$166.02` range).

**Precedent M&A Cross-Check (0% Weight):** In October 2024, Permira (with General Atlantic and Accel) took **Squarespace (`SQSP`)** private at $46.50/share (**$7.2B EV**, **~7.1x LTM Revenue**). Discounting aggressively to **3.2x–4.5x (Base 3.8x) LTM Revenue** for GoDaddy's higher Core domain mix implies **$113.42–$168.19/sh (Base $138.70)**. Because near-term M&A is unlikely for a $15.3B EV S&P 500 issuer, we assign **0% weight** to precedent M&A in our standalone 12-month Price Target and display it strictly as a valuation floor cross-check.

---

## 6. BLENDED VALUATION RECONCILIATION & SCENARIO ANALYSIS

### Multi-Methodology Football Field & Blended Target Price

| Valuation Methodology | Low ($/sh) | Base ($/sh) | High ($/sh) | Weight | Weighted Base | Implied Return |
|---|---|---|---|---|---|---|
| DCF Analysis — Perpetuity Growth (Post-SBC) | $149.69 | **$173.02** | $205.11 | 45% | $77.86 | +67.9% |
| DCF Analysis — Exit EBITDA Multiple (11.0x FY30E) | $127.08 | **$139.92** | $153.29 | 15% | $20.99 | +35.8% |
| Trading Comps — FY2027E GAAP EV/EBITDA (12.5x) | $112.04 | **$137.46** | $162.88 | 25% | $34.37 | +33.4% |
| Trading Comps — FY2027E Post-SBC P/FCF (12.5x) | $120.22 | **$143.12** | $166.02 | 15% | $21.47 | +38.9% |
| Precedent M&A Cross-Check (SQSP Context)* | $113.42 | $138.70 | $168.19 | 0% | $0.00 | +34.6% |
| **Blended 12-Month Target Price (Unrounded)** | **$132.47** | **$154.68** | **$180.92** | **100%** | **$154.68** | **+50.1%** |
| **12-Month Target Price (Rounded to $1.00)** | — | **$155.00** | — | — | — | **+50.4% (BUY)** |

### Bear / Base / Bull Scenario Probability-Weighted Cross-Check

| Scenario | Probability | FY25–30E Rev CAGR | FY30E EBIT Mgn | FY30E UFCF ($M) | Blended Target | Weighted Contrib. |
|---|---|---|---|---|---|---|
| **Bear Case (Case = 1)** | 20% | 2.59% | 22.9% | $1,038.6 | **$103.42** | $20.68 |
| **Base Case (Case = 2)** | 60% | 5.08% | 28.4% | $1,579.0 | **$154.68** | $92.81 |
| **Bull Case (Case = 3)** | 20% | 7.01% | 34.7% | $2,168.0 | **$213.68** | $42.74 |
| **Probability-Weighted Expected Value** | **100%** | — | — | — | — | **$156.23 (+51.6%)** |

*Source: `Valuation Summary` tab (`GDDY_Financial_Model_2026-11-30.xlsx`). Arithmetic verified: `0.20 × $103.42 + 0.60 × $154.68 + 0.20 × $213.68 = $156.23`.*

---

## 7. UPCOMING CATALYSTS & KEY RISKS TO PRICE TARGET

### Key Catalysts (Next 12 Months)
1. **GoDaddy Investor Night (December 1, 2026 — Tempe, AZ):** Immediate near-term catalyst where management will refresh multi-year financial targets (post-2026 NEBITDA margin & FCF/share trajectory), showcase Airo AI Builder / Developer Platform demos, and address AI disruption concerns directly (Q3 2026 Form 8-K).
2. **Q4 / FY2026 Earnings Release & FY2027 Guidance (February 2027):** Confirmation of finishing at the high end of FY2026 revenue guidance ($5.215B–$5.255B), >33% NEBITDA margin, ~$1.8B Mgmt FCF, and refreshed share-repurchase authorization (only $854.2M remained at Sept 30, 2026 under the $3.0B April 2025 buyback program).
3. **Airo Monetization Inflection & Airo AI Builder Adoption (Q1–Q4 2027):** Scaling Airo annualized bookings from $100M+ toward $200M–$300M+ would visibly re-accelerate A&C revenue growth back above 10% YoY and dispel the AI bear narrative.
4. **ICANN 2026 New gTLD Expansion Program & `.ai` Domain Demand (2026–2027):** GoDaddy Registry's $17.5M application investment positions it to win new brand and generic TLD back-end contracts, offsetting `.co`/`.us` runoff.

### Key Risks to Target Price
- **A&C Deceleration Below 7% YoY:** Would validate AI website-builder disintermediation fears and compress GDDY toward Bear Case (`$103.42`).
- **Debt Refinancing Spread Widening (2027–2029):** Higher-for-longer rates pushing refinancing yields above 7.0% would reduce equity FCF by ~$45M–$60M annually.
- **Faster Cash Tax Step-Up or SBC Re-Acceleration:** If SBC rebounds above 6.5% of revenue or IRS audits curtail DTA utilization, post-SBC FCF conversion would fall below 23% of revenue.

*DRAFT — FOR INTERNAL ANALYST REVIEW ONLY (NOT INVESTMENT ADVICE). Prepared for review by [ANALYST NAME — REVIEW REQUIRED].*

DRAFT — FOR INTERNAL ANALYST REVIEW ONLY (NOT INVESTMENT ADVICE)
VALUATION ANALYSIS: Adobe Inc. (NASDAQ: ADBE)
Date: November 28, 2026
Prepared for Review By: [ANALYST NAME — REVIEW REQUIRED]
Linked Financial Model: `research/companies/ADBE/models/ADBE_Financial_Model_2026-11-28.xlsx` (9 Tabs; Recalculated & Validated PASS)

================================================================================
1. EXECUTIVE VALUATION SUMMARY & RATING
================================================================================

- **Investment Rating:** **BUY** *(Standardized Scale: Buy >= +15.0%, Hold -10.0% to +15.0%, Sell <= -10.0%)*
- **Current Share Price (as of November 27, 2026 close):** **$234.79** *(NASDAQ / Yahoo Finance; 52-week range: $190.12 – $362.71)*
- **12-Month Target Price:** **$350.00** *(Blended unrounded: $351.30; **+49.1% implied upside**)*
- **Scenario Targets (Bear / Base / Bull):** **$225.00 (-4.2%)** / **$350.00 (+49.1%)** / **$450.00 (+91.7%)** *(Probability-Weighted Expected Value: **$338.75**, **+44.3%**)*
- **Core Valuation Parameters:** Gross-Capitalization WACC = **11.35%** (`Rf = 4.94%`, `Beta = 1.38`, `ERP = 5.00%`, `After-Tax Kd = 4.27%`); Base Terminal Growth `g` = **3.00%**; Base Exit Multiple = **11.5x** FY2031E GAAP EBITDA (SBC strictly expensed).

### Why the Market Has Over-Penalized ADBE at $234.79
Following a ~33% YTD share-price drawdown in 2026, Adobe trades at just **3.55x LTM EV/Revenue**, **9.2x LTM GAAP EV/EBITDA**, **8.3x FY2027E Non-GAAP P/E** (`$28.24`), and an **11.6% LTM Levered Free Cash Flow yield**—valuation multiples typically reserved for structurally shrinking legacy hardware or low-margin IT outsourcers. Our Bear Case DCF (`Case = 1`, where 5-year revenue CAGR collapses to **3.2%**, terminal growth falls to **2.0%**, and GAAP EBIT margin erodes 560 bps to **31.5%**) yields **$228.77** (Perpetuity) and **$219.09** (8.5x Exit Multiple), averaging **~$225/share**. In other words, at **$234.79**, the public market is already pricing in severe generative AI disruption and permanent seat erosion. Even under conservative Base Case assumptions—explicitly decelerating top-line growth from 11.9% in FY2026E to **6.6% by FY2031E** (7.8% 5Y CAGR), compressing GAAP gross margins by 130 bps from FY2025 peaks for AI compute costs, strictly expensing **$2.1B–$2.9B/year of Stock-Based Compensation**, and applying a **11.35% WACC** plus a **21%–44% valuation discount** to enterprise SaaS peers—Adobe's fundamental value stands at **$350/share (+49.1%)**.

---

================================================================================
2. VALUATION RECONCILIATION & WEIGHTING FRAMEWORK
================================================================================

All figures below are pulled directly from the LibreOffice-recalculated `Valuation Summary`, `DCF`, and `Comparable Companies` tabs of `ADBE_Financial_Model_2026-11-28.xlsx`.

| Valuation Methodology | Low ($/sh) | Base ($/sh) | High ($/sh) | Weight | Weighted Base | Implied Return (Base) | Key Assumptions / Rationale |
|---|---:|---:|---:|---:|---:|---:|---|
| **DCF — Perpetuity Growth** | $325.56 | **$359.23** | $401.97 | **40%** | $143.69 | +53.0% | WACC 11.35%, g 3.00% (±50 bps sensitivity); SBC expensed; TV = 69.7% EV |
| **DCF — Exit EV/EBITDA Multiple** | $348.88 | **$379.19** | $410.74 | **20%** | $75.84 | +61.5% | 11.5x FY31E GAAP EBITDA (EOY discounted); ±50 bps WACC, ±1.0x mult |
| **Comps — EV / FY27E GAAP EBITDA** | $290.25 | **$334.07** | $392.49 | **20%** | $66.81 | +42.3% | 10.0x / **11.5x** / 13.5x (~44% discount to 8-peer SaaS median 20.7x) |
| **Comps — FY27E Non-GAAP P/E** | $282.43 | **$324.79** | $381.28 | **20%** | $64.96 | +38.3% | 10.0x / **11.5x** / 13.5x (~21% discount to 8-peer Fwd P/E median 14.6x) |
| *Cross-Check: EV / FY27E Revenue* | *$280.77* | *$332.83* | *$384.89* | *0%* | *$0.00* | *+41.8%* | *3.8x / 4.5x / 5.2x (~17% below peer median 5.45x); cross-check only* |
| *Reference: 52-Week Trading Range* | *$190.12* | *$234.79* | *$362.71* | *0%* | *$0.00* | *0.0%* | *NASDAQ 52-week range as of 2026-11-27* |
| **Blended Value (Unrounded)** | **$314.82** | **$351.30** | **$397.70** | **100%** | **$351.30** | **+49.6%** | **60% Intrinsic DCF + 40% AI-Discounted Trading Comps** |
| **12-Month Target Price (Rounded)** | | **$350.00** | | | **$350.00** | **+49.1%** | **Standardized Rating: BUY (>= +15.0% threshold)** |

**Precedent Transactions Note (0% Weight):** At a ~$91.4B market capitalization and ~$92.2B enterprise value, Adobe is not a realistic near-term M&A takeover target—particularly given global antitrust scrutiny demonstrated during the blocked Figma transaction. Accordingly, precedent M&A multiples (which embed 20%–40% control premiums) are excluded (`0%` weight) from our standalone 12-month Target Price.

---

================================================================================
3. DISCOUNTED CASH FLOW (DCF) METHODOLOGY & WACC BUILD
================================================================================

### 3.1 Gross-Capitalization WACC Build (`WACC` Tab)
We calculate Adobe's cost of capital on a strict **gross-capitalization basis (`E + D + P`)** as of November 27, 2026:

| WACC Component | Value | Source / Basis |
|---|---:|---|
| Risk-Free Rate (`Rf`) | **4.94%** | 10-Year US Treasury (`^TNX`) close = 4.936% on 2026-11-27 |
| Equity Beta (`β`) | **1.38x** | Yahoo Finance 5Y monthly levered Beta (1.383); left unadjusted to reflect elevated 2026 AI risk |
| Equity Risk Premium (`ERP`) | **5.00%** | Institutional US implied ERP [ASSUMPTION] |
| **Cost of Equity (`Ke`)** | **11.84%** | `4.94% + (1.38 × 5.00%)` |
| Pre-Tax Cost of Debt (`Kd`) | **5.40%** | Effective yield on Adobe's Jan 2025 5.30% 2035 Senior Notes (Q3 FY26 10-Q Note 14) |
| Marginal Tax Rate | **21.0%** | US federal statutory rate [ASSUMPTION] |
| **After-Tax Cost of Debt** | **4.27%** | `5.40% × (1 - 21.0%)` |
| Market Value of Equity (`E`) | **$91,497.7M** | `$234.79 × 389.7M` fully diluted TSM shares (389.2M basic + 0.5M dilutive RSUs per Q3 10-Q) |
| Total Gross Debt (`D`) | **$6,363.0M** | Q3 FY2026 10-Q carrying debt ($1,597M ST + $4,766M LT; excludes $399M ASC 842 operating leases) |
| Preferred Stock (`P`) | **$0.0M** | Q3 FY2026 10-Q ($0 preferred issued) |
| Capital Weights (`E/V` / `D/V` / `P/V`) | **93.50% / 6.50% / 0.00%** | Total Gross Capitalization = `$97,860.7M` (sum = 100.00%) |
| **Weighted Average Cost of Capital (WACC)** | **11.35%** | `(93.50% × 11.84%) + (6.50% × 4.27%)` |

### 3.2 Explicit 5-Year UFCF Projections (FY2027E – FY2031E, Base Case)
Because our valuation date (November 28, 2026) coincides with the completion of Adobe's FY2026 (ended ~Nov 27, 2026), our 5-year explicit DCF period cleanly spans **FY2027E through FY2031E** with zero stub-period distortion. Crucially, **Stock-Based Compensation ($2.1B–$2.9B/year) is NOT added back to UFCF**—treating equity dilution strictly as a real economic cash cost inside GAAP EBIT and NOPAT.

| UFCF Line Item ($M) | FY2027E | FY2028E | FY2029E | FY2030E | FY2031E | 5Y Total / Avg |
|---|---:|---:|---:|---:|---:|---:|
| Total Revenue | $28,984 | $31,417 | $33,870 | $36,312 | $38,708 | $169,291 |
| *YoY Revenue Growth %* | *9.0%* | *8.4%* | *7.8%* | *7.2%* | *6.6%* | *7.8% CAGR* |
| **GAAP EBIT (SBC Expensed)** | **$10,485** | **$11,492** | **$12,555** | **$13,561** | **$14,559** | **$62,652** |
| *GAAP EBIT Margin %* | *36.2%* | *36.6%* | *37.1%* | *37.3%* | *37.6%* | *37.0% Avg* |
| Less: Cash Taxes on EBIT (21.0%) | ($2,202) | ($2,413) | ($2,637) | ($2,848) | ($3,057) | ($13,157) |
| **NOPAT** | **$8,283** | **$9,079** | **$9,918** | **$10,713** | **$11,502** | **$49,495** |
| Plus: Depreciation & Amortization | $899 | $974 | $1,050 | $1,126 | $1,200 | $5,248 |
| Less: Capital Expenditures (1.2% Rev) | ($348) | ($377) | ($406) | ($436) | ($464) | ($2,032) |
| Plus: Cash Flow from NWC / Def. Rev | $655 | $665 | $667 | $664 | $660 | $3,311 |
| **Unlevered Free Cash Flow (UFCF)** | **$9,489** | **$10,341** | **$11,229** | **$12,068** | **$12,897** | **$56,023** |
| *UFCF Margin %* | *32.7%* | *32.9%* | *33.2%* | *33.2%* | *33.3%* | *33.1% Avg* |
| Mid-Year Discount Period (`t - 0.5`) | 0.5 | 1.5 | 2.5 | 3.5 | 4.5 | — |
| Discount Factor (`WACC = 11.35%`) | 0.9477 | 0.8511 | 0.7643 | 0.6864 | 0.6164 | — |
| **PV of Explicit UFCF** | **$8,992** | **$8,801** | **$8,582** | **$8,283** | **$7,950** | **$42,608** |

### 3.3 Terminal Value & Complete Equity Bridge (Base Case)
- **Perpetuity Growth Method (Primary, `g = 3.00%`, discounted at mid-year `4.5`):**
  - Undiscounted Terminal Value = `$12,896.8M × 1.03 / (11.35% - 3.00%)` = **$159,154.0M** (implies a conservative **10.1x** FY2031E GAAP EBITDA!).
  - PV of Terminal Value (`1 / 1.1135^4.5`) = **$98,108.9M** (**69.7%** of Enterprise Value — organically inside the 50%–70% mature-company diagnostic benchmark!).
  - Implied Enterprise Value = `$42,608.3M + $98,108.9M` = **$140,717.2M**.
  - Less: Total Gross Debt (`-$6,363.0M`) + Cash & Short-Term Investments (`+$5,639.0M`) = **Implied Equity Value of $139,993.2M**.
  - Divided by `389.7M` Fully Diluted TSM Shares = **$359.23 / share (+53.0% upside)**.
- **Exit Multiple Method (Cross-Check, `11.5x` FY2031E GAAP EBITDA `$15,759M`, discounted strictly at EOY `5.0`):**
  - Undiscounted Terminal Value = **$181,226.4M** -> PV of TV (`1 / 1.1135^5.0`) = **$105,884.9M** (71.3% of EV).
  - Implied Enterprise Value = **$148,493.2M** -> Implied Equity Value = **$147,769.2M** -> **$379.19 / share (+61.5% upside)** (implied perpetuity `g = 3.95%`).

### 3.4 Two-Way DCF Sensitivity Tables (Live `SUMPRODUCT` Formulas)

**Table A — Perpetuity Growth Method: WACC vs. Terminal Growth Rate (`g`) — Implied Share Price ($)**

| WACC \ Terminal `g` | 2.00% | 2.50% | **3.00% (Base)** | 3.50% | 4.00% |
|---|---:|---:|---:|---:|---:|
| **10.35%** | $369.56 | $387.46 | $407.79 | $431.09 | $458.06 |
| **10.85%** | $348.72 | $364.35 | $381.96 | **$401.97** | $424.91 |
| **11.35% (Base)** | $330.12 | $343.85 | **$359.23** | $376.57 | $396.27 |
| **11.85%** | $313.41 | **$325.56** | $339.08 | $354.22 | $371.29 |
| **12.35%** | $298.32 | $309.13 | $321.09 | $334.40 | $349.30 |

*Note: Even at the harsh bottom-left corner (`WACC = 12.35%`, `g = 2.00%`), Base Case intrinsic value is **$298.32 (+27.1% above current $234.79)**.*

**Table B — Exit Multiple Method: WACC vs. Terminal Exit EV/EBITDA Multiple — Implied Share Price ($)**

| WACC \ Exit Multiple | 9.5x | 10.5x | **11.5x (Base)** | 12.5x | 13.5x |
|---|---:|---:|---:|---:|---:|
| **10.35%** | $344.73 | $369.45 | $394.17 | $418.88 | $443.60 |
| **10.85%** | $338.25 | $362.42 | $386.58 | **$410.74** | $434.91 |
| **11.35% (Base)** | $331.93 | $355.56 | **$379.19** | $402.81 | $426.44 |
| **11.85%** | $325.78 | **$348.88** | $371.98 | $395.08 | $418.19 |
| **12.35%** | $319.77 | $342.36 | $364.96 | $387.55 | $410.15 |

---

================================================================================
4. COMPARABLE COMPANY ANALYSIS (`Comparable Companies` Tab)
================================================================================

We benchmark Adobe against **8 profitable large-cap enterprise SaaS peers** using verified market data as of **November 27, 2026** (Yahoo Finance / NASDAQ). High-growth negative-EBITDA design rival **Figma (`FIG`, $17.73, MCap $9.5B, LTM Rev $1.40B +42.8%, EV/Rev 5.6x, EBITDA -$545M NM, Fwd P/E 44.3x)** and **HubSpot (`HUBS`, $207.45, EV/Rev 2.5x, EV/EBITDA 40.9x, Fwd P/E 12.4x)** are tracked separately as qualitative context.

| Company | Ticker | Price ($) | Market Cap ($M) | Enterprise Value ($M) | LTM Rev ($M) | Rev Gr % | EBITDA Margin % | EV / LTM Rev | EV / LTM EBITDA | Fwd P/E |
|---|---|---:|---:|---:|---:|---:|---:|---:|---:|---:|
| Salesforce | CRM | $198.21 | $163,127 | $194,100 | $43,938 | 10.8% | 29.4% | 4.4x | 15.0x | 12.4x |
| Oracle | ORCL | $107.13 | $334,000 | $466,066 | $71,776 | 29.6% | 48.0% | 6.5x | 13.5x | 9.7x |
| ServiceNow | NOW | $92.80 | $96,319 | $100,127 | $15,431 | 20.5% | 21.0% | 6.5x | 31.0x | 19.3x |
| Intuit | INTU | $271.94 | $71,648 | $74,038 | $21,917 | 12.1% | 32.8% | 3.4x | 10.3x | 10.1x |
| Microsoft | MSFT | $492.85 | $3,660,000 | $3,729,422 | $346,445 | 18.8% | 59.4% | 10.8x | 18.1x | 20.3x |
| Autodesk | ADSK | $251.88 | $52,391 | $55,381 | $8,097 | 16.6% | 29.4% | 6.8x | 23.3x | 17.7x |
| Workday | WDAY | $181.93 | $43,299 | $43,857 | $10,429 | 11.2% | 16.4% | 4.2x | 25.7x | 13.7x |
| DocuSign | DOCU | $80.71 | $15,085 | $14,490 | $3,361 | 9.4% | 13.1% | 4.3x | 32.8x | 15.5x |
| **Maximum** | | | **$3,660,000** | **$3,729,422** | **$346,445** | **29.6%** | **59.4%** | **10.8x** | **32.8x** | **20.3x** |
| **75th Percentile** | | | **$205,845** | **$262,092** | **$50,898** | **19.2%** | **36.6%** | **6.6x** | **27.0x** | **18.1x** |
| **Median** | | | **$83,984** | **$87,083** | **$18,674** | **14.4%** | **29.4%** | **5.5x** | **20.7x** | **14.6x** |
| **25th Percentile** | | | **$50,118** | **$52,500** | **$9,846** | **11.1%** | **19.8%** | **4.3x** | **14.7x** | **11.8x** |
| **Minimum** | | | **$15,085** | **$14,490** | **$3,361** | **9.4%** | **13.1%** | **3.4x** | **10.3x** | **9.7x** |
| **Adobe Inc. (Subject)** | **ADBE** | **$234.79** | **$91,498** | **$92,222** | **$25,970** | **12.9%** | **38.6%** | **3.6x** | **9.2x** | **8.3x** |

**Relative Valuation Takeaway:** Adobe delivers **38.6% LTM GAAP EBITDA margins** (above the 75th percentile of peers at 36.6% and +920 bps above the 29.4% peer median) and **12.9% YoY revenue growth**, yet trades at the **lowest EV/EBITDA multiple (9.2x)** and **lowest Forward P/E (8.3x)** in the entire 8-company peer set—even below slower-growing DocuSign (9.4% growth, 13.1% EBITDA margin, 15.5x Fwd P/E) and Intuit (12.1% growth, 10.3x EV/EBITDA). Recognizing that Adobe's AI seat-erosion debate and C-suite transition justify a meaningful discount to peer medians until ARR growth stabilizes, we apply a conservative **11.5x FY2027E GAAP EBITDA** (~44% discount to peer median 20.7x -> **$334.07/sh**) and **11.5x FY2027E Non-GAAP P/E** (~21% discount to peer median 14.6x -> **$324.79/sh**).

---

================================================================================
5. SCENARIO ANALYSIS (BEAR / BASE / BULL)
================================================================================

All three scenarios are live-modeled via the single `Case` selector (`Scenarios!C5`) in `ADBE_Financial_Model_2026-11-28.xlsx`:

| Scenario | Prob. | FY26E–31E Rev CAGR | FY31E Rev ($M) | FY31E GAAP EBIT % | Terminal `g` / Exit Mult | Target Price ($/sh) | Implied Return | Weighted Contrib. |
|---|---:|---:|---:|---:|---:|---:|---:|---:|
| **Bear Case (`Case=1`)** | 25% | 3.2% | $31,184 | 31.5% | 2.00% / 8.5x | **$225.00** | -4.2% | $56.25 |
| **Base Case (`Case=2`)** | 55% | 7.8% | $38,708 | 37.6% | 3.00% / 11.5x | **$350.00** | +49.1% | $192.50 |
| **Bull Case (`Case=3`)** | 20% | 11.2% | $45,142 | 42.5% | 3.50% / 14.5x | **$450.00** | +91.7% | $90.00 |
| **Prob.-Weighted Expected** | **100%** | — | — | — | — | **$338.75** | **+44.3%** | **$338.75** |

The risk/reward skew is compellingly asymmetric: downside to our harsh Bear Case ($225) is just **-4.2%**, versus **+49.1%** upside to our Base Case ($350) and **+91.7%** upside to our Bull Case ($450)—an upside-to-downside ratio exceeding **10:1** on intrinsic DCF.

---

================================================================================
6. KEY CATALYSTS & RISKS TO TARGET PRICE
================================================================================

### Upcoming Catalysts (Next 12 Months)
1. **CEO Handoff to Anil Chakravarthy (December 1, 2026):** Formal leadership transition with Shantanu Narayen moving to Executive Chair; clarity on permanent CFO appointment and Creativity & Productivity leadership structure.
2. **Q4 FY2026 Earnings Release & FY2027 Initial Guidance (December 9, 2026):** Critical proof point on Q4 seasonal RPO/cRPO step-up, confirmation of 10.2%+ FY2026 Total ARR growth, and first FY2027 revenue/ARR/margin framework under CEO Chakravarthy.
3. **Topaz Labs Acquisition Close (Q4 FY2026 / Early FY2027):** Integration of AI video/image upscaling models into Premiere Pro and Firefly Video.
4. **AI-First ARR Crossing $1.0 Billion Milestone (H1 FY2027E [ASSUMPTION]):** Scaling AI-first ARR from >$650M (+150% YoY in Q3 FY26) toward $1B+ alongside accelerating Firefly credit consumption and Acrobat Studio adoption.
5. **Accelerated Share Repurchases at Depressed Multiples (FY2027E):** Execution under the $24.55B remaining April 2026 buyback authorization—retiring ~7%–8% of market cap annually at current ~$235 stock prices.

### Key Quantified Risks to Our $350 Target Price
1. **Structural Creative Cloud Seat Contraction:** Every 100 bps reduction in 5-year revenue CAGR reduces Base DCF value by ~$18–$22/share; Bear Case 3.2% CAGR lowers value to ~$225/share.
2. **AI Compute & Partner-Model Gross Margin Compression:** Sustained video inference and third-party model licensing fees driving GAAP gross margin down to 86.0% (vs. 88.0% Base) trims FY2031E EBIT by ~$775M (~$20/share impact).
3. **WACC / Discount Rate Sensitivity:** Every +50 bps increase in WACC reduces Perpetuity DCF value by ~$19–$22/share (11.85% WACC -> $339.08 Base).
4. **C-Suite Transition Disruption & Freemium Conversion Lag:** Failure to stabilize Net New ARR or fill permanent CFO / Creativity President roles cleanly could prolong Adobe's valuation multiple compression below 10x P/E.

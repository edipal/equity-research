DRAFT — FOR INTERNAL ANALYST REVIEW ONLY (NOT INVESTMENT ADVICE)

# VALUATION ANALYSIS: SAP SE (NYSE: SAP | XETRA: SAP.DE)

**Date:** November 28, 2026  
**Prepared for Review By:** [ANALYST NAME — REVIEW REQUIRED]  
**Rating:** **HOLD** *(Standardized Scale: Buy >= +15.0%, Hold -10.0% to +15.0%, Sell <= -10.0%)*  
**Current Price (Nov 27, 2026):** **€195.64** (`XETRA: SAP.DE`) | **$213.65** (`NYSE ADR: SAP`, 1:1) | Live FX: **1.0972 USD/EUR**  
**12-Month Target Price:** **€224.11** (`XETRA: SAP.DE`, **+14.5%**) | **$245.89** (`NYSE ADR: SAP`, **+15.1%**)  
**52-Week Range:** €127.50 – €219.65 (`SAP.DE`) | $144.97 – $251.53 (`SAP` ADR)  
**Market Cap / Enterprise Value (Current):** €225.4B ($247.4B) / €216.5B ($237.6B)  
**Primary Model:** [`SAP_Financial_Model_2026-11-28.xlsx`](../models/SAP_Financial_Model_2026-11-28.xlsx) *(Verified: `recalc_xlsx.py` 0 errors / 0 uncached formulas; `validate_dcf.py` PASS)*

---

## 1. EXECUTIVE VALUATION SUMMARY & RECOMMENDATION

We initiate coverage of **SAP SE (`XETRA: SAP.DE` / `NYSE: SAP`)** with a **HOLD** rating and a **12-month blended target price of €224.11 per share ($245.89 per NYSE ADR at 1.0972 USD/EUR)**, implying **+14.5% price upside** on the primary Frankfurt XETRA listing (+15.8% total return inclusive of SAP's €2.50/share / ~1.3% annual dividend yield; +15.1% implied upside on the NYSE ADR due to minor XETRA/NYSE close timing spread). Under our standardized institutional rating discipline (`Buy >= +15.0%` price upside on primary native listing), SAP falls just 45 basis points shy of a Buy rating at €195.64 ($213.65).

Our **HOLD** stance reflects an honest tug-of-war between **compelling intrinsic cash-flow compounding** and **compressed enterprise SaaS peer multiples**:
1. **Intrinsic DCF Value Supports Higher Prices (€228.98 Perpetuity / €254.79 Exit Multiple):** Driven by SAP's €24.14B Current Cloud Backlog (+26% cc in Q3 2026), multi-year ECC-to-S/4HANA Cloud migration runway, and asset-light FCF trajectory (€8.24B FY25A → €10.51B FY26E → €17.99B FY30E `[ASSUMPTION]`), our Base Case Perpetuity DCF (`WACC 8.30%`, `g 2.50%`) yields **€228.98 ($251.24, +17.0%)**, and our 15.0x FY30E Exit EV/EBITDA cross-check yields **€254.79 ($279.56, +30.2%)**.
2. **Compressed Global Software Comps Cap Near-Term Re-Rating (€183.67 Peer Median):** Amid 2026 investor concerns over AI seat compression and higher sovereign yields (Germany 10Y Bund 3.27%, US 10Y Treasury 4.93%), our 7-company enterprise software peer group trades at a median **13.6x NTM EV/EBITDA** (and 4.0x NTM EV/Revenue) — implying **€183.67 ($201.52, -6.1%)** for SAP at peer median NTM EV/EBITDA. While SAP's wide moat (5.0/5), ~87% predictable revenue share, and superior FCF margin justify a premium to peer median, relative multiple compression tempers near-term upside.
3. **Constructive Entry Discipline:** Following a strong post-Q3 rally off its July 2026 low (€127.50 / $144.97) and a modest pullback on November 26–27 media reports of a potential ≥10,000-role AI restructuring, we view pullbacks toward **€185–€187 ($203–$205 ADR)** — where implied upside cleanly exceeds **+20%** — as an attractive entry point to upgrade to Buy.

---

## 2. DISCOUNTED CASH FLOW (DCF) VALUATION (`WACC` & `DCF` TABS)

### A. Weighted Average Cost of Capital (WACC = 8.30%, EUR Native)

We construct SAP's EUR WACC using **gross-capitalization weights (`E + D + P`)** per institutional standards (excluding Non-Controlling Interest from parent WACC and deducting NCI in the equity bridge):

| WACC Component | Value | Basis / Source |
|---|---:|---|
| Risk-Free Rate (`Rf`) | **3.27%** | Germany 10-Year Bund yield (3.2683%) on Nov 27, 2026 (Trading Economics / Investing.com) |
| Levered Equity Beta (`β`) | **0.95** | `[ASSUMPTION]` Blended institutional beta (5Y raw beta 0.70, Blume-adj 0.80, enterprise SaaS peer median 1.05) |
| Equity Risk Premium (`ERP`) | **5.50%** | `[ASSUMPTION]` Developed-market / Eurozone ERP (Damodaran benchmark) |
| **Cost of Equity (`Ke`)** | **8.50%** | `3.27% + 0.95 × 5.50% = 8.495%` |
| Pre-Tax Marginal Cost of Debt (`Kd`) | **4.00%** | `[ASSUMPTION]` 3.27% Bund + 73 bps A+/A1 EUR IG spread (FY25 effective debt rate 3.23% per 20-F Note E.3) |
| Marginal Tax Rate (`t`) | **28.50%** | Aligned with Q3 2026 Non-IFRS ETR guidance (~29%) & German statutory tax rate |
| **After-Tax Cost of Debt** | **2.86%** | `4.00% × (1 - 28.50%)` |
| Market Capitalization (`E`) | **€225,436M** | €195.64 (`SAP.DE`) × 1,152.3M diluted shares (1,145.3M basic + 7.0M RSUs; 0 options) |
| Total Gross Financial Debt (`D`) | **€8,285M** | Bonds + Commercial Paper (ex-€1,735M IFRS 16 leases since lease principal is deducted in UFCF) |
| Preferred Stock (`P`) | **€0M** | None outstanding per FY2025 Form 20-F & Q3 2026 Form 6-K |
| Gross-Cap Weights (`E / D / P`) | **96.46% / 3.54% / 0.00%** | Sum = **100.00%** (bounded 0%–100%) |
| **Weighted Average Cost of Capital (WACC)** | **8.30%** | **`8.2952%`** (`96.46% × 8.495% + 3.54% × 2.860%`) |

### B. 5-Year Explicit Unlevered Free Cash Flow (Base Case, EUR Millions)

All explicit UFCF lines link live from Task 2's 3-statement model. **Stock-Based Compensation (SBC, ~3.8%–4.2% of revenue) is retained as a real operating expense inside IFRS EBIT and is NOT added back to UFCF.** IFRS 16 lease principal payments (-€280M to -€320M/yr) are deducted from UFCF so operating lease liabilities are not double-counted in the debt bridge. Cash flows are discounted using the **mid-year convention (`t - 0.5`: 0.5 to 4.5)**.

| Metric (€ Millions) `[ASSUMPTION]` | FY2026E | FY2027E | FY2028E | FY2029E | FY2030E |
|---|---:|---:|---:|---:|---:|
| Total Revenue | 40,447 | 44,876 | 49,655 | 54,610 | 59,651 |
| *YoY Revenue Growth (%)* | *9.9%* | *11.0%* | *10.6%* | *10.0%* | *9.2%* |
| **IFRS Operating Profit (EBIT, SBC Expensed)** | **11,365** | **13,440** | **16,033** | **18,632** | **21,263** |
| *IFRS Operating Margin (%)* | *28.1%* | *29.9%* | *32.3%* | *34.1%* | *35.6%* |
| (-) Cash Taxes on EBIT (28.5% ETR) | (3,239) | (3,830) | (4,569) | (5,310) | (6,060) |
| **NOPAT** | **8,126** | **9,610** | **11,464** | **13,322** | **15,203** |
| (+) Depreciation & Amortization | 1,335 | 1,436 | 1,589 | 1,693 | 1,849 |
| *Memo: IFRS EBITDA* | *12,699* | *14,876* | *17,622* | *20,325* | *23,112* |
| (-) Net Capital Expenditures (~2.0% of Rev) | (809) | (898) | (993) | (1,092) | (1,193) |
| (-) IFRS 16 Lease Liability Principal Payments | (280) | (290) | (300) | (310) | (320) |
| (+/-) Working Capital & Contract Liabilities CF | 987 | 1,039 | 1,105 | 1,069 | 1,021 |
| **Unlevered Free Cash Flow (UFCF)** | **9,358** | **10,897** | **12,864** | **14,682** | **16,560** |
| Mid-Year Discount Period (`t - 0.5`) | 0.5 | 1.5 | 2.5 | 3.5 | 4.5 |
| Present Value of Explicit UFCF (@ 8.30% WACC) | **8,993** | **9,669** | **10,540** | **11,108** | **11,623** |

*Source: Internal draft financial model (`SAP_Financial_Model_2026-11-28.xlsx`, `DCF` tab).*

### C. Terminal Value, Complete Equity Bridge & TV Concentration Disclosure

- **Perpetuity Growth Method (Primary, `g = 2.50%`, Mid-Year `N - 0.5 = 4.5` Discounting):**
  - Sum of PV of Explicit 5-Year UFCF: **€51,933M**
  - Undiscounted Terminal Value (`€16,560M × 1.025 / (8.2952% - 2.50%)`): **€292,904M** (implying a conservative **12.6x FY30E Exit EV/EBITDA** — below current peer median!)
  - PV of Terminal Value (discounted at `(1 + 8.2952%)^4.5`): **€203,004M**
  - **Implied Enterprise Value:** **€254,937M**
  - **Terminal Value Diagnostic Disclosure:** PV of Terminal Value represents **79.6% of Enterprise Value**, exceeding the 50%–70% mature-company diagnostic benchmark (flagged cleanly as an informational warning by `validate_dcf.py`). Consistent with institutional modeling integrity, we **do NOT artificially adjust WACC or `g`** to force TV/EV below 70%. The 79.6% concentration directly reflects SAP's double-digit top-line compounding (~10.1% 5Y CAGR), expanding operating margins (28.1% → 35.6% by FY30E), and ~€16.6B terminal UFCF run-rate; we mitigate terminal reliance via our Exit Multiple DCF cross-check and Trading Comps.
- **Complete Enterprise-to-Equity Bridge (Exact Q3 2026 BS & Audited FY25 20-F Note D.6):**
  - Implied Enterprise Value (Perpetuity): **€254,937M**
  - `(-)` Total Gross Financial Debt (ex-IFRS 16 leases): **-€8,285M**
  - `(-)` Preferred Stock: **€0M**
  - `(-)` Non-Controlling Interests (9/30/2026 BS): **-€513M**
  - `(+)` Cash & Short-Term Financial Assets (9/30/2026 BS: €9,364M + €1,633M): **+€10,997M**
  - `(+)` Non-Operating Equity Investments (Sapphire Ventures & Assoc., audited 2025 20-F Note D.6): **+€6,716M** *(conservative vs €8,300M Q3 2026 non-current other financial assets)*
  - **Net Equity Bridge Adjustment:** **+€8,915M**
  - **Implied Equity Value (Perpetuity):** **€263,852M** ÷ **1,152.3M** diluted shares = **€228.98/sh (`SAP.DE`)** | **$251.24/ADR (`SAP`)** (**+17.0%** vs €195.64).
- **Exit Multiple Cross-Check (`15.0x` FY30E EBITDA, Strictly End-of-Year `(1 + WACC)^5.0` Discounting):**
  - Undiscounted Terminal Value (`€23,112M × 15.0x`): **€346,685M** → PV at `(1 + 8.2952%)^5.0` = **€232,750M** (81.8% of EV)
  - Implied EV: **€284,683M** → Implied Equity Value: **€293,598M** → **€254.79/sh (`SAP.DE`)** | **$279.56/ADR (`SAP`)** (**+30.2%**).

### D. Live 5×5 DCF Sensitivity Matrix — Implied `SAP.DE` Share Price (EUR)

| WACC \ Terminal Growth (`g`) | 1.50% | 2.00% | **2.50% (Base)** | 3.00% | 3.50% |
|---|---:|---:|---:|---:|---:|
| **7.30%** | €235.81 | €253.96 | €275.90 | €302.95 | €337.13 |
| **7.80%** | €217.33 | €232.36 | €250.22 | €271.81 | €298.42 |
| **8.30% (Base)** | €201.59 | €214.20 | **€228.98** | €246.55 | €267.79 |
| **8.80%** | €188.01 | €198.71 | €211.12 | €225.67 | €242.96 |
| **9.30%** | €176.18 | €185.36 | €195.90 | €208.11 | €222.42 |

*Key Sensitivity Takeaway:* Even under a +50 bps WACC increase (8.80%) and -50 bps lower terminal growth (2.00%), intrinsic DCF value holds at **€198.71** — slightly above SAP's current €195.64 share price, illustrating favorable downside protection. Conversely, a -50 bps WACC / +50 bps `g` shift unlocks **€271.81 (+38.9%)**.

---

## 3. COMPARABLE COMPANY ANALYSIS (`Comparable Companies` TAB)

We benchmark SAP against **7 global enterprise software and cloud application peers** (`ORCL`, `MSFT`, `WDAY`, `CRM`, `NOW`, `INTU`, `ADBE`) using verified Yahoo Finance market and consensus feeds as of November 27, 2026:

| Company (Ticker) | Market Cap ($M) | Enterprise Value ($M) | LTM Rev Growth | Gross Margin | EBITDA Margin | FCF Margin | EV / LTM Rev | EV / NTM Rev | EV / LTM EBITDA | EV / NTM EBITDA | Fwd P/E* |
|---|---:|---:|---:|---:|---:|---:|---:|---:|---:|---:|---:|
| Oracle (`ORCL`) | 334,000 | 466,066 | 29.6% | 64.0% | 48.0% | -63.9% | 6.5x | 4.2x | 13.5x | 8.7x | 9.7x |
| Microsoft (`MSFT`) | 3,660,000 | 3,729,422 | 18.8% | 67.7% | 59.4% | 0.9% | 10.8x | 8.5x | 18.1x | 14.4x | 20.3x |
| Workday (`WDAY`) | 43,299 | 43,857 | 11.2% | 75.9% | 16.4% | 30.6% | 4.2x | 3.9x | 25.7x | 23.9x | 13.7x |
| Salesforce (`CRM`) | 163,127 | 194,100 | 10.8% | 77.3% | 29.4% | 40.4% | 4.4x | 4.0x | 15.0x | 13.6x | 12.4x |
| ServiceNow (`NOW`) | 96,319 | 100,127 | 20.5% | 73.1% | 21.0% | 37.3% | 6.5x | 5.6x | 31.0x | 26.9x | 19.3x |
| Intuit (`INTU`) | 71,648 | 74,038 | 12.1% | 80.6% | 32.8% | 31.6% | 3.4x | 3.1x | 10.3x | 9.4x | 10.1x |
| Adobe (`ADBE`) | 91,380 | 92,525 | 12.9% | 89.3% | 38.2% | 36.0% | 3.6x | 3.3x | 9.3x | 8.7x | 8.6x |
| | | | | | | | | | | | |
| **Maximum** | — | — | **29.6%** | **89.3%** | **59.4%** | **40.4%** | **10.8x** | **8.5x** | **31.0x** | **26.9x** | **20.3x** |
| **75th Percentile** | — | — | **19.7%** | **79.0%** | **43.1%** | **36.6%** | **6.5x** | **4.9x** | **21.9x** | **19.1x** | **16.5x** |
| **Peer Median** | — | — | **12.9%** | **75.9%** | **32.8%** | **31.6%** | **4.4x** | **4.0x** | **15.0x** | **13.6x** | **12.4x** |
| **25th Percentile** | — | — | **11.7%** | **70.4%** | **25.2%** | **15.8%** | **3.9x** | **3.6x** | **11.9x** | **9.0x** | **9.9x** |
| **Minimum** | — | — | **10.8%** | **64.0%** | **16.4%** | **-63.9%** | **3.4x** | **3.1x** | **9.3x** | **8.7x** | **8.6x** |
| **SAP SE (Target)** | **247,348** | **237,567** | **9.9%** | **72.8%** | **30.3%** | **22.9%** | **5.5x** | **4.8x** | **18.1x** | **14.6x** | **23.8x*** |

*\*Accounting Basis Warning (GAAP/IFRS vs. Non-GAAP): US SaaS peers' Yahoo Finance Forward P/E ratios reflect Non-GAAP EPS excluding Stock-Based Compensation, whereas SAP SE's 23.8x Forward P/E is on an IFRS (SBC-expensed) basis (and SAP includes SBC in Non-IFRS operating profit since 2024). Consequently, EV/EBITDA (where GAAP/IFRS EBITDA is consistently compared) is our primary peer valuation multiple.*

- **Implied SAP Valuation on Peer NTM EV/EBITDA (applied to SAP FY27E IFRS EBITDA of €14,876M + €8,915M Net Bridge ÷ 1,152.3M diluted shares):**
  - **25th Percentile (`9.0x`):** **€124.59** ($136.70 ADR)
  - **Peer Median (`13.6x`):** **€183.67** ($201.52 ADR, **-6.1%**)
  - **75th Percentile (`19.1x`):** **€254.95** ($279.73 ADR, **+30.3%**)
- **Relative Multiple Assessment:** SAP currently trades at **14.6x FY27E IFRS EBITDA** — a modest +1.0x premium to the 13.6x peer median, which is amply justified by SAP's unmatched mission-critical ERP switching costs, accelerating FY27E revenue profile (+11.0% vs decelerating legacy SaaS peers), and asset-light FCF conversion compared to negative/low-FCF AI infrastructure spenders (`ORCL`, `MSFT`).

---

## 4. VALUATION RECONCILIATION & SCENARIO ANALYSIS (`Valuation Summary` TAB)

### A. Blended 12-Month Target Price Reconciliation

Consistent with `task3-valuation.md`, Precedent M&A Transactions receive **0% weight** because SAP SE (€225B market cap, Europe's flagship sovereign tech champion) is not a plausible near-term takeover target.

| Valuation Methodology | Low (€) | Base (€) | High (€) | Weight | Weighted Base (€) | Base ($ ADR) |
|---|---:|---:|---:|---:|---:|---:|
| **DCF — Perpetuity Growth** *(Primary, ±50bp WACC/g)* | €198.71 | **€228.98** | €271.81 | **50%** | €114.49 | $251.24 |
| **DCF — Exit EV/EBITDA Multiple** *(14x–16x, ±50bp WACC)* | €229.02 | **€254.79** | €283.39 | **25%** | €63.70 | $279.56 |
| **Trading Comps — NTM EV/EBITDA** *(25th / Med / 75th)* | €124.59 | **€183.67** | €254.95 | **25%** | €45.92 | $201.52 |
| Trading Comps — NTM EV/Revenue *(Cross-Check)* | €148.74 | €163.54 | €199.28 | 0% | €0.00 | $179.44 |
| 52-Week Market Range *(SAP.DE Reference)* | €127.50 | €195.64 | €219.65 | 0% | €0.00 | $214.66 |
| **BLENDED 12-MONTH TARGET PRICE** | **€187.76** | **€224.11** | **€270.49** | **100%** | **€224.11** | **$245.89** |

- **Current Price (Nov 27, 2026):** `€195.64` (`SAP.DE`) / `$213.65` (`SAP` ADR)
- **Implied 12-Month Price Return:** **`+14.5%`** (EUR `SAP.DE`) | **`+15.1%`** (USD `SAP` ADR) → **Rating: HOLD**

### B. Bear / Base / Bull Scenario Probability-Weighted Cross-Check

| Scenario | Probability | FY25–30E Rev CAGR | FY30E IFRS EBIT Margin | Terminal `g` | Implied `SAP.DE` (€) | Implied `SAP` ADR ($) | Upside / (Downside) | Weighted Contrib. (€) |
|---|---:|---:|---:|---:|---:|---:|---:|---:|
| **Bear Case (Case 1)** | 20% | 5.5% | 28.6% | 2.00% | €147.05 | $161.34 | -24.8% | €29.41 |
| **Base Case (Case 2)** | 60% | 10.1% | 35.6% | 2.50% | €224.11 | $245.89 | +14.5% | €134.47 |
| **Bull Case (Case 3)** | 20% | 12.6% | 39.9% | 3.00% | €291.33 | $319.65 | +48.9% | €58.27 |
| **Probability-Weighted Expected Value** | **100%** | — | — | — | **€222.14** | **$243.73** | **+13.5%** | **€222.14** |

*Arithmetic verification:* `0.20 × €147.05 + 0.60 × €224.11 + 0.20 × €291.33 = €29.41 + €134.47 + €58.27 = €222.14` (`$243.73` ADR) — tightly corroborating our €224.11 blended price target!

---

## 5. KEY CATALYSTS & RISKS TO PRICE TARGET

### Upcoming 12-Month Catalysts
1. **Q4 / FY2026 Full-Year Results & FY2027 Formal Guidance (Late January 2027):** Confirmation of FY2026 ~€10B FCF delivery, updated Total Cloud Backlog (TCB vs. €77.3B FY25), and quantification of FY2027 total revenue acceleration and OpEx leverage (80%–90% of revenue growth).
2. **Clarity on Reported AI Workforce Restructuring (Q4 2026 – Q1 2027):** Formal disclosure of scope, cost, and annualized run-rate savings from the November 2026 reported ≥10,000-role AI restructuring review (near-term cash/IFRS charge vs. multi-year operating margin expansion above 36%).
3. **ECC 2027 Mainstream Maintenance Countdown (H1–H2 2027):** Approaching the December 31, 2027 cutoff for ECC 6.0 mainstream support should drive an inflection in late-stage enterprise RISE with SAP contract signings across remaining unmigrated Global 2000 customers.
4. **Joule Work & Business Data Cloud Monetization Milestones (SAP Sapphire May 2027):** Evidence of AI Unit consumption revenue scaling alongside Reltio/Dremio/Prior Labs integration into BDC — critical to disproving the AI seat-compression bear narrative.
5. **€10 Billion Share Repurchase Program Execution (Through Dec 31, 2027):** Remaining ~€5.8B buyback authorization (after €4.2B completed through 9/30/2026) provides strong downside technical support and ~2%–3% annual share-count accretion.

### Key Risks to Target Price
- **Downside Risks (Toward Bear €147.05 / $161.34):** Prolonged enterprise software multiple de-rating if AI agents compress FUE seat counts; steeper on-premises Software Support attrition (>12%/yr) following the July 2026 EU antitrust settlement; disruptive labor friction or execution missteps in a 2027 workforce restructuring; or cloud gross margin erosion from AI compute/hyperscaler costs.
- **Upside Risks (Toward Bull €291.33 / $319.65):** Faster-than-expected Joule AI Unit consumption and Business Data Cloud attach rates pushing Cloud ERP Suite growth >25% through 2028; structural OpEx savings expanding IFRS EBIT margin toward 40%; and software multiple re-rating back toward 18x–20x NTM EV/EBITDA as Eurozone bond yields ease.

---
*DRAFT — FOR INTERNAL ANALYST REVIEW ONLY (NOT INVESTMENT ADVICE). All forward projections represent illustrative draft assumptions (`[ASSUMPTION]`) subject to analyst sign-off.*

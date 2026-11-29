# DRAFT — FOR INTERNAL ANALYST REVIEW ONLY (NOT INVESTMENT ADVICE)

**VALUATION ANALYSIS: Abbott Laboratories (NYSE: ABT)**  
**Date:** November 28, 2026  
**Prepared for Review By:** [ANALYST NAME — REVIEW REQUIRED]  
**Current Share Price:** $108.07 (NYSE Close November 27, 2026)  
**12-Month Target Price:** **$131.00** (Unrounded Weighted Base: $131.17)  
**Implied 12-Month Return:** **+21.2%** Price Appreciation | **+23.5%** Total Return (incl. 2.3% Forward Dividend Yield)  
**Standardized Investment Rating:** **BUY** *(Scale: Buy ≥ +15.0% | Hold -10.0% to +15.0% | Sell ≤ -10.0%)*  

---

## 1. Executive Valuation Summary

We initiate coverage on **Abbott Laboratories (NYSE: ABT)** with a **BUY** rating and a **12-Month Target Price of $131.00**, implying **+21.2% price upside** and **+23.5% expected total return** (including the $2.52 annualized Dividend King payout, 2.33% current yield) from the November 27, 2026 closing price of **$108.07**.

At $108.07 per share ($188.6 billion fully diluted market capitalization; $215.3 billion current enterprise value incorporating September 30, 2026 post-Exact Sciences gross debt of $31,159 million), Abbott trades at **15.4x FY2027E GAAP EBITDA** and **18.6x FY2027E Non-GAAP Adjusted Diluted EPS** ($5.80) — a material **13%–17% discount** to our diversified MedTech and Diagnostics peer group median (**17.7x EV/NTM EBITDA** and **22.5x NTM P/E**). We believe this discount reflects temporary investor indigestion around three transitional 2026 events: (i) elevated post-Exact Sciences gross leverage ($20.0 billion senior notes issued March 2026), (ii) GAAP earnings noise from $1.07 billion in Q3 2026 NEC/DOJ formula settlements and $3.0 billion in stepped-up FY2026E intangible amortization, and (iii) near-term FreeStyle Libre comparable growth moderation (+7.7% in 9M 2026 off an ~$8 billion run-rate).

Our multi-methodology valuation — triangulating intrinsic Discounted Cash Flow (Perpetuity Growth and Exit Multiple) alongside relative trading comparables (EV/NTM EBITDA and NTM P/E) and cross-checked by a post-Nutrition Spin-Off Sum-of-the-Parts (SOTP) model — demonstrates compelling risk-adjusted upside as Abbott executes rapid deleveraging (Net Debt/EBITDA falling from ~2.3x YE26E to <1.0x by FY2028E), realizes Exact Sciences operating leverage, and separates its slower-growth Nutrition business into a standalone public company by year-end 2027.

| Valuation Methodology | Low ($/sh) | Base ($/sh) | High ($/sh) | Weight | Weighted Base | Implied Upside vs. $108.07 | Basis / Key Parameters |
|---|---:|---:|---:|---:|---:|---:|---|
| **DCF — Perpetuity Growth** | $111.65 | **$128.74** | $151.47 | 40% | $51.50 | +19.1% | WACC 7.77% (±50bps), g 2.50% (±25bps) `[ASSUMPTION]` |
| **DCF — Exit Multiple** | $129.66 | **$141.21** | $153.28 | 20% | $28.24 | +30.7% | 15.5x FY2031E EBITDA (±1.0x), EOY `(1+WACC)^5` `[ASSUMPTION]` |
| **Trading Comps — EV / NTM EBITDA** | $95.33 | **$126.47** | $149.66 | 20% | $25.29 | +17.0% | Peer 25th (13.8x) / Median (17.7x) / 75th (20.7x) × FY27E EBITDA |
| **Trading Comps — NTM P/E** | $88.61 | **$130.69** | $146.19 | 20% | $26.14 | +20.9% | Peer 25th (15.3x) / Median (22.5x) / 75th (25.2x) × FY27E Adj. EPS |
| **Sum-of-the-Parts (Nutrition Spin-Off)* ** | $119.60 | **$136.84** | $154.09 | 0% | $0.00 | +26.6% | Cross-check only (0% weight pending Form 10 & spin debt split) |
| **52-Week Trading Range (Reference)** | $81.97 | $108.07 | $129.85 | 0% | $0.00 | — | NYSE 52-week low / current / high as of 2026-11-27 |
| **Blended 12-Month Target Price** | **$108.58** | **$131.17** | **$150.41** | **100%** | **$131.00** *(Rounded)* | **+21.2% Price / +23.5% Total** | **Rating: BUY** |

*Source: `ABT_Financial_Model_2026-11-28.xlsx` (`Valuation Summary` tab, recalculated via LibreOffice and validated via `validate_dcf.py`).*

---

## 2. Discounted Cash Flow (DCF) Analysis

### 2.1 WACC Derivation (Gross-Capitalization Basis: `E + D + P`)

We compute Abbott's Weighted Average Cost of Capital strictly on a **gross-capitalization basis (`E + D + P`)** per institutional standards, excluding unrestricted cash (added back in the equity bridge) and Non-Controlling Interest (deducted in the equity bridge):

| WACC Component | Value | Source & Rationale |
|---|---:|---|
| Risk-Free Rate ($R_f$) | **4.94%** | 10-Year US Treasury Yield (`^TNX` = 4.936%, Yahoo Finance, 2026-11-27) |
| Levered Equity Beta ($\beta$) | **0.68** | 5Y monthly raw beta vs. S&P 500 = 0.521 ($n=60$, through Nov 2026; YF 0.537), Blume-adjusted ($2/3 \times 0.521 + 1/3 \times 1.0 = 0.68$) `[ASSUMPTION]` |
| Equity Risk Premium (ERP) | **5.00%** | Institutional US implied ERP benchmark (Damodaran) `[ASSUMPTION]` |
| **Cost of Equity ($K_e$)** | **8.34%** | $4.94\% + 0.68 \times 5.00\%$ |
| Pre-Tax Cost of Debt ($K_d$) | **5.50%** | AA-/Aa3 rating (+56 bps over 10Y UST); Mar 9, 2026 senior notes priced 4.65% (10Y) to 5.50% (30Y) (Form 8-K) |
| Marginal Corporate Tax Rate | **21.00%** | US federal statutory corporate tax rate applied to debt tax shield `[ASSUMPTION]` |
| **After-Tax Cost of Debt** | **4.35%** | $5.50\% \times (1 - 21.0\%)$ |
| Preferred Stock ($P$ / $K_p$) | **$0M / 0.00%** | Zero preferred shares issued (Q3 2026 Form 10-Q Balance Sheet) |
| Market Value of Equity ($E$) | **$188,617M** | $108.07 \times 1,745.32\text{M}$ TSM diluted shares (**85.82%** weight) |
| Total Gross Debt ($D$) | **$31,159M** | $1,708M current + $29,451M long-term debt as of Sep 30, 2026 (**14.18%** weight; excludes ASC 842 op. leases) |
| **Total Gross Capitalization** | **$219,776M** | Weight sum check = **100.00%** |
| **Weighted Average Cost of Capital (WACC)** | **7.77%** | $(85.82\% \times 8.34\%) + (14.18\% \times 4.35\%)$ |

### 2.2 Explicit 5-Year Unlevered Free Cash Flow Projections (`FY2027E–FY2031E`)

Because the valuation date is November 28, 2026 (11 months into transitional FY2026E), our 5-year explicit DCF forecast spans the five clean full forward fiscal years **`FY2027E–FY2031E`** linked live from the integrated 3-statement model (`Income Statement`, `Cash Flow Statement`, `Balance Sheet`), treating Stock-Based Compensation (~1.5% of revenue) strictly as a real GAAP operating expense (never added back to UFCF). Explicit UFCFs are discounted under the **mid-year convention** ($t - 0.5$: 0.5, 1.5, 2.5, 3.5, 4.5).

| Base Case UFCF Build ($ in millions) `[ASSUMPTION]` | FY2026E *(Anchor)* | FY2027E | FY2028E | FY2029E | FY2030E | FY2031E |
|---|---:|---:|---:|---:|---:|---:|
| **Consolidated Revenue** | **$49,892** | **$54,479** | **$58,563** | **$62,680** | **$66,841** | **$70,963** |
| *YoY Revenue Growth (%)* | *+12.6%* | *+9.2%* | *+7.5%* | *+7.0%* | *+6.6%* | *+6.2%* |
| **GAAP EBIT (SBC Expensed)** | **$6,280** | **$9,449** | **$11,838** | **$13,445** | **$15,211** | **$16,963** |
| *GAAP EBIT Margin (%)* | *12.6%* | *17.3%* | *20.2%* | *21.4%* | *22.8%* | *23.9%* |
| Less: Cash Taxes on EBIT (18.5% Normalized ETR) | $(1,162) | $(1,748) | $(2,190) | $(2,487) | $(2,814) | $(3,138) |
| **NOPAT** | **$5,118** | **$7,701** | **$9,648** | **$10,957** | **$12,397** | **$13,825** |
| Plus: Depreciation (3.3% of Revenue) | $1,646 | $1,798 | $1,933 | $2,068 | $2,206 | $2,342 |
| Plus: Intangible Amortization *(Q3'26 Note 7 sched.)* | $3,000 | $2,700 | $2,100 | $2,100 | $1,900 | $1,700 |
| *Memo: GAAP EBITDA (Margin %)* | *$10,926 (21.9%)* | *$13,947 (25.6%)* | *$15,871 (27.1%)* | *$17,613 (28.1%)* | *$19,317 (28.9%)* | *$21,005 (29.6%)* |
| Less: Capital Expenditures (4.5%→4.1% of Rev) | $(2,145) | $(2,452) | $(2,577) | $(2,695) | $(2,807) | $(2,909) |
| Less: Change in Net Working Capital ($\Delta\text{NWC}$) | $(1,458) | $(411) | $(377) | $(389) | $(389) | $(390) |
| **Unlevered Free Cash Flow (UFCF)** | **$6,161** | **$9,336** | **$10,727** | **$12,042** | **$13,306** | **$14,567** |
| Mid-Year Discount Period ($t - 0.5$) | — | 0.5 | 1.5 | 2.5 | 3.5 | 4.5 |
| Mid-Year Discount Factor (at 7.77% WACC) | — | 0.9633 | 0.8938 | 0.8294 | 0.7696 | 0.7141 |
| **Present Value of UFCF** | **—** | **$8,993** | **$9,588** | **$9,987** | **$10,240** | **$10,402** |

### 2.3 Terminal Value, Complete Equity Bridge & Diagnostic Disclosure

- **Primary Perpetuity Growth Method ($g = 2.50\%$ `[ASSUMPTION]`):**
  - Undiscounted Perpetuity TV $= \$14,567\text{M} \times (1 + 2.50\%) / (7.77\% - 2.50\%) = \mathbf{\$283,107\text{M}}$.
  - Discounted consistently at mid-year $(1 + 7.77\%)^{4.5}$ (`0.7141`): **PV of Terminal Value = $202,157M**.
  - **Implied Enterprise Value = $49,206M (PV Explicit) + $202,157M (PV TV) = $251,363M**.
  - **TV % of EV Diagnostic Disclosure:** PV of Terminal Value represents **80.4%** of Enterprise Value — above the 50%–70% mature-company diagnostic band flagged by `validate_dcf.py`. Per disciplined valuation standards, we do **not** artificially tune WACC or $g$ to suppress this warning. The elevated TV concentration is economically driven by two structural factors: (1) Abbott's low investment-grade WACC (7.77%) coupled with durable high-single-digit MedTech/Cancer Diagnostics growth, and (2) explicit-period CapEx/working-capital reinvestment during Exact Sciences integration and Libre manufacturing expansion. Cross-checking via our Exit Multiple method confirms conservatism: the Perpetuity TV implies an end-of-year exit multiple of just **14.0x FY2031E EBITDA** (compounded 0.5 years to EOY 2031), well below the current peer median of **17.7x NTM EBITDA**.
- **Cross-Check Exit Multiple Method (15.5x FY2031E EBITDA `[ASSUMPTION]`):**
  - Undiscounted Exit Multiple TV $= \$21,005\text{M} \times 15.5\text{x} = \$325,578\text{M}$.
  - Discounted strictly at **end-of-year** $(1 + 7.77\%)^{5.0}$ (`0.6879`): **PV of Exit TV = $223,952M** → **Implied EV = $273,158M** → **Implied Equity Value = $246,482M** → **$141.21/share**.
- **Complete Enterprise-to-Equity Valuation Bridge (Sep 30, 2026 Balance Sheet):**
  - Implied EV (Perpetuity): **$251,363M**
  - Less: Total Gross Debt (excl. ASC 842 operating leases): **$(31,159)M**
  - Less: Preferred Stock: **$0M**
  - Less: Non-Controlling Interest (NCI): **$(596)M**
  - Plus: Cash & Short-Term Investments ($4,052M cash + $246M ST inv.): **+$4,298M**
  - Plus: Unrestricted Equity / Long-Term Investments ($1,099M BS less $318M rabbi trust per Q3'26 Note 4): **+$781M**
  - **Implied Equity Value = $224,687M**
  - **Fully Diluted Shares (TSM):** `1,731.94M` basic (Q3'26 10-Q cover) + `11.02M` unvested RSUs (`$0` strike, 100% dilutive: 9.54M YE25 + 1.48M EXAS converted RSUs) + `2.36M` net ITM option dilution (`22.22M` options at `$96.60` WAEP per Q3'26 Note 9) = **`1,745.32M` diluted shares**.
  - **Implied Share Price (Perpetuity Base) = $128.74** (`+19.1%` vs. `$108.07`).

### 2.4 DCF 5×5 Live Sensitivity Matrices (`DCF` Tab)

**Table 2A: Perpetuity Method — WACC vs. Terminal Growth Rate ($g$) (`$/share`):**

| WACC \ Terminal $g$ | 2.00% | 2.25% | **2.50% (Base)** | 2.75% | 3.00% |
|---|---:|---:|---:|---:|---:|
| **6.77%** | $146.39 | $154.07 | $162.65 | $172.30 | $183.22 |
| **7.27%** | $130.95 | $137.11 | $143.91 | $151.47 | $159.91 |
| **7.77% (Base)** | $118.19 | $123.23 | **$128.74** | $134.80 | $141.49 |
| **8.27%** | $107.47 | $111.65 | $116.19 | $121.15 | $126.57 |
| **8.77%** | $98.34 | $101.85 | $105.65 | $109.77 | $114.24 |

**Table 2B: Exit Multiple Method — WACC vs. FY2031E Exit EV/EBITDA Multiple (`$/share`):**

| WACC \ Exit Multiple | 13.5x | 14.5x | **15.5x (Base)** | 16.5x | 17.5x |
|---|---:|---:|---:|---:|---:|
| **6.77%** | $130.67 | $139.34 | $148.01 | $156.69 | $165.36 |
| **7.27%** | $127.62 | $136.09 | $144.56 | $153.04 | $161.51 |
| **7.77% (Base)** | $124.65 | $132.93 | **$141.21** | $149.48 | $157.76 |
| **8.27%** | $121.77 | $129.85 | $137.94 | $146.03 | $154.11 |
| **8.77%** | $118.95 | $126.85 | $134.76 | $142.66 | $150.56 |

---

## 3. Comparable Company Analysis

We benchmark Abbott against **8 large-cap MedTech, Structural Heart, Diabetes Care, and Diagnostics peers** using live closing market prices and consensus NTM estimates as of November 27, 2026 (`Yahoo Finance`):

| Company (Ticker) | Price ($) | Market Cap ($M) | Enterprise Value ($M) | NTM Rev ($M) | EBITDA Margin | EV / NTM Rev | EV / NTM EBITDA | NTM P/E |
|---|---:|---:|---:|---:|---:|---:|---:|---:|
| Medtronic (`MDT`) | $95.41 | $122,043 | $141,995 | $37,927 | 28.0% | 3.7x | 13.4x | 14.9x |
| Boston Scientific (`BSX`) | $45.25 | $65,589 | $77,176 | $20,849 | 26.4% | 3.7x | 14.0x | 14.5x |
| Stryker (`SYK`) | $334.27 | $127,254 | $139,416 | $28,722 | 28.6% | 4.9x | 17.0x | 20.5x |
| Edwards Lifesciences (`EW`) | $106.00 | $60,950 | $57,110 | $7,480 | 31.4% | 7.6x | 24.3x | 31.3x |
| DexCom (`DXCM`) | $85.15 | $31,757 | $31,332 | $5,773 | 29.4% | 5.4x | 18.5x | 27.1x |
| Danaher (`DHR`) | $228.89 | $161,031 | $183,143 | $28,273 | 32.2% | 6.5x | 20.1x | 24.6x |
| Thermo Fisher (`TMO`) | $683.04 | $253,077 | $288,520 | $50,520 | 25.6% | 5.7x | 22.3x | 24.6x |
| Becton, Dickinson (`BDX`) | $219.36 | $59,469 | $75,618 | $20,618 | 28.0% | 3.7x | 13.1x | 15.4x |
| **Maximum** | — | **$253,077** | **$288,520** | **$50,520** | **32.2%** | **7.6x** | **24.3x** | **31.3x** |
| **75th Percentile** | — | **$135,698** | **$152,282** | **$31,023** | **29.9%** | **5.9x** | **20.7x** | **25.2x** |
| **Peer Median** | — | **$93,816** | **$108,296** | **$24,561** | **28.3%** | **5.1x** | **17.7x** | **22.5x** |
| **25th Percentile** | — | **$60,580** | **$71,001** | **$17,334** | **27.6%** | **3.7x** | **13.8x** | **15.3x** |
| **Minimum** | — | **$31,757** | **$31,332** | **$5,773** | **25.6%** | **3.7x** | **13.1x** | **14.5x** |
| **Abbott Laboratories (`ABT` — Model FY27E)** | **$108.07** | **$188,617** | **$215,293** | **$54,479** | **25.6%** | **4.0x** | **15.4x** | **18.6x** |

*Source: Yahoo Finance closing data as of 2026-11-27; ABT NTM metrics linked to FY2027E Base Case (`Comparable Companies` tab).*

**Relative Valuation Takeaway:** Abbott trades roughly 2.3x turns below peer median on EV/NTM EBITDA (15.4x vs. 17.7x) and 3.9x turns below peer median on NTM P/E (18.6x vs. 22.5x), despite projecting +7.2% 5-year revenue CAGR (FY26E–FY31E) and +11.8% 5-year Adjusted EPS CAGR. Applying peer median multiples directly to FY2027E yields **$126.47/sh** (EV/NTM EBITDA) and **$130.69/sh** (NTM P/E).

---

## 4. Scenario Analysis & Sum-of-the-Parts (SOTP) Cross-Check

### 4.1 Bear / Base / Bull Scenario Summary (`Scenarios` Tab — Single Live `Case` Switch)

| Metric `[ASSUMPTION]` | Bear Case (`Case = 1`) | Base Case (`Case = 2`) | Bull Case (`Case = 3`) |
|---|---:|---:|---:|
| Scenario Probability Weight | 20% | 60% | 20% |
| FY2026E–FY2031E Revenue CAGR | 4.6% | **7.3%** | 9.2% |
| FY2031E Revenue ($M) | $61,949 | **$70,963** | $77,967 |
| FY2031E GAAP EBITDA Margin (%) | 26.4% | **29.6%** | 32.4% |
| FY2031E Adjusted Diluted EPS ($) | $7.16 | **$9.52** | $11.73 |
| Terminal Growth ($g$) / Exit EV/EBITDA Multiple | 2.00% / 13.5x | **2.50% / 15.5x** | 3.00% / 17.5x |
| DCF Perpetuity Implied Share Price | $87.57 | **$128.74** | $177.01 |
| DCF Exit Multiple Implied Share Price | $94.81 | **$141.21** | $192.27 |
| **Blended Scenario Target Price (Rounded)** | **$100.00** | **$131.00** | **$166.00** |
| Implied Price Return vs. $108.07 | -7.5% | **+21.2%** | +53.6% |

**Probability-Weighted Expected Value Cross-Check:**
$$(20\% \times \$100.00) + (60\% \times \$131.00) + (20\% \times \$166.00) = \$20.00 + \$78.60 + \$33.20 = \mathbf{\$131.80/\text{share}}$$
This probability-weighted expected value (**$131.80**) aligns within 0.6% of our **$131.00** Base 12-Month Target Price, exhibiting an attractive **~3.3:1 upside-to-downside skew** (+$57.93 Bull upside vs. -$8.07 Bear downside, cushioned by Abbott's 2.33% Dividend King yield).

### 4.2 Sum-of-the-Parts (SOTP) Nutrition Spin-Off Cross-Check (0% Direct Weight)

Following Abbott's October 21, 2026 announcement of its planned tax-free spin-off of Nutritional Products by year-end 2027, we value RemainCo Abbott and Nutrition SpinCo separately on FY2027E segment EBITDA (`Valuation Summary` rows 17–24):
- **Medical Devices (RemainCo):** $25,568M rev × 35.5% EBITDA margin = $9,077M EBITDA × 20.0x Base (18.0x–22.0x) = **$181.5B EV**
- **Diagnostic Products incl. Exact Sciences (RemainCo):** $13,624M rev × 25.0% EBITDA margin = $3,406M EBITDA × 16.5x Base (14.5x–18.5x) = **$56.2B EV**
- **Established Pharmaceuticals (RemainCo):** $6,457M rev × 25.0% EBITDA margin = $1,614M EBITDA × 12.5x Base (11.0x–14.0x) = **$20.2B EV**
- **Nutritional Products (SpinCo):** $8,808M rev × 20.5% EBITDA margin = $1,806M EBITDA × 11.5x Base (10.0x–13.0x) = **$20.8B EV**
- **Less: Capitalized Corporate / SBC Overhead:** **$(13.2)B** → **Consolidated SOTP Base EV = $265.5B** → Less Net Bridge ($26.7B) ÷ 1,745.3M shares = **$136.84/share** (range: **$119.60–$154.09**). We assign 0% direct weight pending Form 10 filing and spin-off debt/litigation allocation, but note ~$6/share in incremental re-rating optionality.

---

## 5. Key Catalysts & Valuation Risks (Next 12–18 Months)

### Upcoming Value-Unlocking Catalysts
1. **Q4 2026 Earnings & FY2027 Full-Year Guidance (January 2027):** Delivery of $1.62–$1.67 Q4 Adjusted EPS ($5.50–$5.55 FY26) and maiden FY2027 guidance showing clean post-Exact Sciences margin accretion and rapid debt paydown.
2. **Volt PFA & TactiFlex Duo U.S. Commercial Ramp (H1–H2 2027):** Acceleration of Electrophysiology revenue (+15% in 9M 2026) as Volt PFA (FDA-approved Dec 2025) and dual-energy TactiFlex Duo (FDA-approved Sep 2026) capture EnSite X accounts.
3. **Nutrition Spin-Off Form 10 Filing & Tax Ruling Milestones (Mid-to-Late 2027):** Clarification of Nutrition SpinCo capital structure, NEC litigation indemnification, and RemainCo MedTech multiple re-rating toward ~20x+ NTM P/E.
4. **Exact Sciences Commercial & International Expansion (2027):** SimpleScreen™ CRC blood-test adoption alongside Cologuard Plus™ rescreening and initial rollout of Oncotype DX / Cancerguard across Abbott's 160-country international diagnostics footprint.

### Key Downside Valuation Risks
1. **Unreserved NEC Litigation Tail:** Adverse jury verdicts or global settlement outlays materially above Q3 2026's $670M charge across remaining federal MDL-3026 / state NEC claims.
2. **FreeStyle Libre Structural Slowdown:** Sustained CGM comparable growth below 6%–7% due to Dexcom G7/Stelo competition or PBM rebate escalation.
3. **Exact Sciences Integration Friction & Higher-for-Longer Yields:** Slower cancer diagnostics margin expansion or 10Y Treasury yields rising toward 5.5%+ (each +50 bps in WACC reduces Perpetuity DCF fair value by ~$12–$15/share).
4. **China VBP Expansion & FX Headwinds:** Further provincial IVD price cuts in China or USD appreciation eroding 58% international revenue.

---

*DRAFT — FOR INTERNAL ANALYST REVIEW ONLY (NOT INVESTMENT ADVICE). All forward projections and valuation parameters are analyst estimates tagged `[ASSUMPTION]` grounded in Abbott Laboratories' FY2025 Form 10-K, Q3 2026 Form 10-Q, Form 8-K filings, and Yahoo Finance market data as of November 27, 2026.*

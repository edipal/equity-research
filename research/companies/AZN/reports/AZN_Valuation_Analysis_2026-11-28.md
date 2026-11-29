DRAFT — FOR INTERNAL ANALYST REVIEW ONLY (NOT INVESTMENT ADVICE)

# VALUATION ANALYSIS: AstraZeneca PLC (NYSE / LSE / STO: AZN)

**Date:** 2026-11-28  
**Prepared for Review By:** [ANALYST NAME — REVIEW REQUIRED]  
**Rating:** **HOLD** (Standardized Scale: Buy >= +15.0% | Hold -10.0% to +15.0% | Sell <= -10.0%)  
**Current Share Price (2026-11-27 NYSE Close, 1:1 Ordinary Share):** **$183.69**  
**12-Month Price Target:** **$201.00** (**+9.4%** implied price return | **+11.2%** total return incl. ~1.8% dividend yield)  
**52-Week Trading Range:** $155.62 – $208.62 | **Diluted Market Cap:** $286.8B ($284.9B Basic) | **Enterprise Value:** $309.9B  
**Model Workbook:** [`AZN_Financial_Model_2026-11-28.xlsx`](../models/AZN_Financial_Model_2026-11-28.xlsx) (`recalc_xlsx.py`: 1,396 formulas, 0 errors, 0 uncached | `validate_dcf.py`: **PASS**)

---

## 1. EXECUTIVE VALUATION SUMMARY

We initiate coverage of **AstraZeneca PLC (`AZN`)** with a **HOLD** rating and a **12-month Price Target of $201.00 per Ordinary Share**, representing **+9.4% upside** (+11.2% total return including a projected ~$3.30/share FY2026E dividend, 1.8% yield) from the November 27, 2026 NYSE closing price of **$183.69**.

AstraZeneca possesses arguably the highest-quality diversified R&D franchise in global large-cap biopharma (4.8/5.0 moat rating), combining 16+ blockbuster medicines, zero single-product concentration above 13% of revenue, a best-in-class ADC and oncology combination portfolio (*Tagrisso*, *Imfinzi*, *Enhertu*, *Datroway*, *sonesitatug vedotin*, plus the October 2026 $2B Summit Therapeutics *ivonescimab* collaboration), a resilient Alexion rare-disease franchise (*Ultomiris* + newly approved *Klygefa*), and a newly approved first-in-class hypertension blockbuster (*Baxfendy*). Our Base Case models **$80.39 billion in FY2030E revenue (6.5% 5-year CAGR)** [ASSUMPTION]—delivering right on management's flagship **$80 billion Ambition 2030**—while expanding IFRS Operating Margin from 23.4% (FY2025A) to **30.5%** (FY2030E) and Core (Non-IFRS) Operating Margin from 31.5% to **36.7%**.

However, at **$183.69** (~14.6x LTM EBITDA / ~16.2x Forward P/E vs. large-cap pharma peer medians of 14.1x EV/EBITDA and 16.9x Forward P/E), much of this operational excellence is already priced in, especially as near-term free cash flow absorbs elevated capital intensity (~$3.3B–$3.6B/yr PP&E CapEx for the $50B U.S. manufacturing onshoring program plus ~$2.8B–$3.0B/yr recurring intangible/pipeline licensing additions) alongside 2026–2027 *Farxiga*, *Lynparza*, and *Calquence* IRA/LOE headwinds. Our blended valuation yields **$201.20** (rounded **$201.00**), corroborated by a **Bear / Base / Bull probability-weighted expected value of $198.61 (+8.1%)**. We view pullbacks toward **$165–$174** (>15%–22% upside to our $201 target) as an attractive entry zone to upgrade to Buy.

| Valuation Methodology | Low ($) | Base / Mid ($) | High ($) | Weight | Weighted Base ($) | Notes |
|---|---:|---:|---:|---:|---:|---|
| **DCF — Perpetuity Growth (Primary)** | $172.55 | $204.75 | $251.70 | 40% | $81.90 | WACC 7.84%, `g` 2.50% (range ±50 bps WACC & `g`) |
| **DCF — Exit EV/EBITDA Multiple** | $196.79 | $221.90 | $249.49 | 20% | $44.38 | 14.0x FY30E EBITDA, EoY discounted (range ±50 bps / ±1.0x) |
| **Trading Comps — EV / EBITDA** | $157.31 | $184.80 | $251.66 | 20% | $36.96 | 8 global peers (25th / Med 14.1x / 75th) on FY26E EBITDA |
| **Trading Comps — Forward P/E** | $163.33 | $189.81 | $220.28 | 20% | $37.96 | 8 global peers (25th / Med 16.9x / 75th) on FY27E Core EPS |
| *52-Week Trading Range (Reference)* | *$155.62* | *$183.69* | *$208.62* | *0%* | *$0.00* | *NYSE Ordinary Share closing range (12M ended 2026-11-27)* |
| **Blended 12-Month Target Price** | **$172.49** | **$201.20** | **$245.55** | **100%** | **$201.20** | **Rounded 12M Target: $201.00 (+9.4%) → HOLD** |

*Source: Audited `AZN_Financial_Model_2026-11-28.xlsx` (`Valuation Summary` tab, Base Case `Case = 2`). Precedent M&A assigned 0% weight as mega-cap biopharma acquisition of a $285B FTSE 100 flagship is unlikely.*

---

## 2. WEIGHTED AVERAGE COST OF CAPITAL (WACC)

Following institutional gross-capitalization methodology (`E + D + P`, excluding NCI which is deducted in the equity bridge), we compute a **WACC of 7.84%** (`WACC!C30`):

| WACC Component | Value | Source / Methodology |
|---|---:|---|
| Risk-Free Rate (`Rf`) | 4.94% | 10-Year U.S. Treasury (`^TNX`) close 4.936% on 2026-11-27 (Yahoo Finance) |
| Adjusted Equity Beta | 0.70x | Institutional Blume-adjusted pharma beta [ASSUMPTION] (raw 5Y `AZN`/SPX = 0.21 distorted by US mega-cap tech; `AZN.L`/FTSE 100 = 0.91) |
| Equity Risk Premium (`ERP`) | 4.75% | Developed-market implied ERP benchmark [ASSUMPTION] |
| **Cost of Equity (`Ke`)** | **8.27%** | `4.94% + 0.70 × 4.75%` |
| Pre-Tax Cost of Debt (`Kd`) | 5.40% | 4.94% UST + ~46 bps A1/A+ pharma spread (Moody's A1 / S&P A+, FY25 20-F Note 28) [ASSUMPTION] |
| Marginal Tax Rate | 20.00% | Midpoint of AZN FY2026 Core Tax guidance (18%–22%, Q3 2026 Form 6-K) [ASSUMPTION] |
| **After-Tax Cost of Debt** | **4.32%** | `5.40% × (1 - 20.0%)` |
| Market Value of Equity (`E`) | $286,758M | `$183.69 × 1,561.1M` diluted ordinary shares (89.3% gross weight) |
| Total Gross Debt (`D`) | $34,191M | Q3 2026A `$31,414M` borrowings + `$2,777M` IFRS 16 leases (10.7% gross weight) |
| Preferred Stock (`P`) | $0M | None outstanding (0.0% weight; weight sum = 100.00%) |
| **Weighted Average Cost of Capital (WACC)** | **7.84%** | `(89.3% × 8.27%) + (10.7% × 4.32%)` |

---

## 3. DISCOUNTED CASH FLOW (DCF) VALUATION

### Explicit 5-Year Unlevered Free Cash Flow (Base Case, FY2026E–FY2030E)

Our DCF pulls explicit operating lines live from the integrated 3-statement model (`Income Statement` and `Cash Flow Statement`). Crucially, to avoid overstating pharma free cash flow, we: (1) **retain Stock-Based Compensation ($750M–$965M/yr) as a real operating expense inside IFRS EBIT** (no add-back); and (2) **explicitly deduct BOTH PP&E CapEx ($3.27B–$3.62B/yr) AND recurring Intangible / Pipeline Licensing Additions ($2.81B–$3.02B/yr)** to offset the large acquired-intangible amortization add-back (~$4.6B–$4.7B/yr).

| UFCF Line Item ($M) [ASSUMPTION] | FY2026E | FY2027E | FY2028E | FY2029E | FY2030E | 5Y Total / CAGR |
|---|---:|---:|---:|---:|---:|---:|
| Total Revenue | 62,820 | 66,537 | 71,174 | 75,873 | 80,388 | 6.5% CAGR |
| Reported IFRS EBIT (incl. SBC expense) | 15,979 | 17,700 | 19,759 | 22,100 | 24,516 | 100,055 |
| *IFRS EBIT Margin (%)* | *25.4%* | *26.6%* | *27.8%* | *29.1%* | *30.5%* | *+710 bps* |
| Less: Cash Taxes on EBIT (19%–20%) | (3,036) | (3,451) | (3,952) | (4,420) | (4,903) | (19,763) |
| **NOPAT** | **12,943** | **14,248** | **15,808** | **17,680** | **19,613** | **80,292** |
| Plus: Total D&A & Impairment (PP&E + ROU + Intang.) | 6,156 | 6,321 | 6,548 | 6,829 | 7,074 | 32,928 |
| *Memo: Reported EBITDA* | *22,136* | *24,021* | *26,307* | *28,928* | *31,591* | *132,983* |
| Less: PP&E CapEx ($50B U.S. buildout) | (3,267) | (3,460) | (3,559) | (3,642) | (3,617) | (17,545) |
| Less: Recurring Intangible / Pipeline Additions | (3,015) | (2,928) | (2,847) | (2,883) | (2,814) | (14,487) |
| Plus / (Less): Change in Net Working Capital | 174 | (67) | (47) | (117) | (11) | (68) |
| **Unlevered Free Cash Flow (UFCF)** | **12,992** | **14,115** | **15,903** | **17,866** | **20,245** | **81,120** |
| *UFCF Margin (% of Revenue)* | *20.7%* | *21.2%* | *22.3%* | *23.5%* | *25.2%* | — |
| Mid-Year Discount Period (`t - 0.5`) | 0.5 | 1.5 | 2.5 | 3.5 | 4.5 | — |
| Mid-Year Discount Factor (`WACC = 7.84%`) | 0.9629 | 0.8929 | 0.8279 | 0.7677 | 0.7119 | — |
| **Present Value of Explicit UFCF** | **12,510** | **12,603** | **13,167** | **13,716** | **14,412** | **$66,408M** |

### Terminal Value, Diagnostic Disclosure & Complete Equity Bridge

- **Perpetuity Growth Method (Primary):** At `g = 2.50%` (strictly `< WACC` of `7.84%` and `<= 3.5%` long-term nominal GDP cap), undiscounted Terminal Value is `$20,245M × 1.025 / (7.84% - 2.50%) = $388,253M` (implying a conservative **12.29x FY2030E EBITDA exit multiple**, well below the 14.1x current peer median). Discounted consistently at mid-year `(1 + 7.84%)^4.5` (`DF = 0.7119`), **PV of Terminal Value = $276,388M**, yielding **Enterprise Value = $342,796M**.
- **Terminal Value Concentration Disclosure (`80.6%` of EV):** PV of Terminal Value represents **80.6% of Enterprise Value**, above the 50%–70% mature-company diagnostic benchmark (`validate_dcf.py` informational warning). Rather than artificially tuning WACC or `g` to clear this benchmark, we retain our fundamental inputs and disclose the clear economic driver: AstraZeneca is currently executing a historic 2026–2030 capital reinvestment cycle ($50B U.S. manufacturing onshoring + ~$3B/yr pipeline licensing additions = **$32.0B combined CapEx over FY26E–FY30E**) that depresses near-term UFCF to build multi-decade post-2030 patent-protected biologic/ADC cash flows. Importantly, our **12.29x implied exit EV/EBITDA** confirms the Perpetuity TV is conservative relative to trading peers (14.1x median).
- **Exit Multiple Method (Cross-Check):** Applying **14.0x** to FY2030E EBITDA (`$31,591M`) produces `$442,268M` undiscounted TV. Discounted strictly at **end-of-year `(1 + 7.84%)^5.0`** (`DF = 0.6855`), PV of TV = `$303,173M` → **Enterprise Value = $369,581M**.
- **Complete Equity Bridge (Q3 2026A Balance Sheet, 30 Sep 2026):**
  - Less Total Gross Debt (Borrowings `$31,414M` + IFRS 16 Leases `$2,777M`): **-$34,191M**
  - Less Preferred Stock: **$0M** | Less Non-Controlling Interests: **-$86M**
  - Plus Cash & Short-Term Investments (`$7,936M` Cash + `$230M` ST Investments): **+$8,166M**
  - Plus Non-Current Equity Investments & Associates/JVs (`$2,676M` + `$268M`): **+$2,944M** *(Note: the October 2026 $2.0B Summit Therapeutics investment swaps cash for equity investment, leaving the net bridge EV-neutral.)*
  - **Net Bridge Adjustment:** **-$23,167M**
  - **Implied Equity Value:** **$319,629M** (Perpetuity) | **$346,414M** (Exit Multiple)
  - **Fully Diluted Ordinary Shares (`1,551.1M` Basic + `10.0M` Unvested PSP/RSUs at $0 strike):** **1,561.1M**
  - **Implied Share Price:** **$204.75 (+11.5%)** via Perpetuity Growth | **$221.90 (+20.8%)** via Exit Multiple

### Live 5×5 DCF Sensitivity Matrix (WACC × Terminal Growth Rate `g`)

| WACC \ Terminal `g` | 1.50% | 2.00% | **2.50% (Base)** | 3.00% | 3.50% |
|---|---:|---:|---:|---:|---:|
| **6.84%** | $211.56 | $231.42 | $255.86 | $286.65 | $326.64 |
| **7.34%** | $191.92 | $208.12 | $227.66 | $251.70 | $281.99 |
| **7.84% (Base)** | $175.39 | $188.81 | **[$204.75]** | $223.97 | $247.62 |
| **8.34%** | $161.28 | $172.55 | $185.76 | $201.44 | $220.36 |
| **8.84%** | $149.09 | $158.68 | $169.78 | $182.78 | $198.21 |

*Source: Live `SUMPRODUCT` sensitivity grid (`DCF!B66:G71`). Exact center cell (`E69 = $204.75`) reconciles to `DCF!C59` with `$0.00` variance.*

---

## 4. COMPARABLE COMPANY ANALYSIS (8 GLOBAL LARGE-CAP PHARMA PEERS)

We benchmark AstraZeneca against 8 global large-cap innovative biopharmaceutical peers (`LLY`, `JNJ`, `ABBV`, `RHHBY`, `MRK`, `NVS`, `NVO`, `BMY`), FX-normalized to USD as of November 27, 2026 (`Comparable Companies` tab):

| Statistical Summary (8 Peers) | EV / LTM Rev | EV / LTM EBITDA | Forward P/E | Gross Margin | Oper. Margin |
|---|---:|---:|---:|---:|---:|
| **Maximum** | 14.9x | 27.6x | 27.3x | 83.6% | 51.3% |
| **75th Percentile** | 7.4x | 18.8x | 19.6x | 77.2% | 40.2% |
| **Median** | **5.8x** | **14.1x** | **16.9x** | **74.7%** | **34.6%** |
| **25th Percentile** | 5.1x | 12.1x | 14.5x | 72.9% | 32.9% |
| **Minimum** | 3.1x | 7.3x | 9.1x | 67.8% | 26.6% |
| **AstraZeneca (Live Model)** | **5.0x** | **14.6x** | **16.4x** | **81.9%** | **32.8% (Core)** |

*Source: `Comparable Companies` tab (`AZN_Financial_Model_2026-11-28.xlsx`), Yahoo Finance USD-normalized market data as of 2026-11-27. AZN Forward P/E based on FY2027E Core Diluted EPS ($11.24).*

**Relative Valuation Interpretation:** AstraZeneca trades at **14.6x LTM EV/EBITDA** and **16.4x FY2027E Core P/E**—virtually in line with peer medians (**14.1x EV/EBITDA**, **16.9x Forward P/E**) and directly alongside European/U.S. innovative peers Novartis (13.7x / 15.5x), Roche (14.5x / 18.2x), and Merck (13.3x / 15.8x), while commanding a deserved premium over patent-cliff peers BMY (8.6x / 9.1x) and Novo Nordisk's post-2026 reset (7.3x / 11.7x). Applying peer medians yields **$184.80/sh on EV/EBITDA** ($157.31–$251.66 IQR) and **$189.81/sh on Forward P/E** ($163.33–$220.28 IQR). Given AstraZeneca's superior 6.5% 5Y revenue CAGR and 81.9% gross margin, a modest premium toward the upper half of peers is justified over 12–24 months once *Farxiga*/*Lynparza* LOEs pass peak drag in FY2027.

---

## 5. BEAR / BASE / BULL SCENARIO ANALYSIS

| Scenario | Prob. | FY30E Rev ($M) | 5Y Rev CAGR | FY30E IFRS EBIT Mgn | Perp. DCF ($) | Blended Target ($) | Weighted Contrib. |
|---|---:|---:|---:|---:|---:|---:|---:|
| **Bear Case (`Case = 1`)** | 25% | $70,736 | 3.8% | 25.7% | $134.96 | $151.17 | $37.79 |
| **Base Case (`Case = 2`)** | 55% | $80,388 | 6.5% | 30.5% | $204.75 | $201.20 | $110.66 |
| **Bull Case (`Case = 3`)** | 20% | $88,363 | 8.5% | 33.5% | $275.09 | $250.81 | $50.16 |
| **Probability-Weighted EV** | **100%** | — | — | — | — | **$198.61 (+8.1%)** | **$198.61** |

*Source: Exact live-model toggle verification (`Scenarios!C4` = 1, 2, 3) & `Valuation Summary` tab.*

---

## 6. KEY UPCOMING CATALYSTS & RISKS TO TARGET

### Key 12–18 Month Catalysts
1. **FY2026 Full-Year Results & FY2027 Guidance (February 9, 2027):** First full-year look at *Baxfendy* U.S. launch trajectory, *Calquence* IRA 2027 MFP net pricing guidance, and FY2027 Core Operating Margin expansion.
2. **Sonesitatug Vedotin (Sone-Ve) FDA PDUFA Decision (H1 2027):** Following FDA Priority Review granted November 19, 2026 in 2L+ CLDN18.2+ gastric/GEJ cancer—AstraZeneca's first wholly-owned $3B–$5B ADC.
3. **Baxfendy EU Approval & Commercial Ramp (H1 2027):** Formal EC approval following November 16, 2026 CHMP positive opinion plus Phase III CKD/aldosteronism readouts supporting $5B+ peak sales.
4. **2027 Pivotal Phase III Readout Wave (>$20B Peak Potential per Management):** Adjuvant breast cancer (*CAMBRIA* for *Etcamah*), *tozorakimab* COPD filings, *rilvegostomig* (PD-1/TIGIT) & *saruparib* (PARP1) Phase III updates, *Datroway* + *ivonescimab* combo readouts, and oral GLP-1 (*AZD5004*) Phase IIb/III data.

### Key Risks to Our $201.00 Price Target
- **Downside Risks (toward $151 Bear Case):** Faster *Farxiga* EU/EM generic erosion or adverse January 2027 *Lynparza* U.S. ANDA trial outcome; steeper-than-modeled *Calquence* 2027 IRA MFP discount; major Phase III failures in the 2027 readout cohort; escalating U.S. Section 232 tariffs or China geopolitical/VBP shocks; abrupt Pascal Soriot CEO departure.
- **Upside Risks (toward $251 Bull Case):** Blockbuster *Baxfendy* launch exceeding $1B in Year 1–2; transformative overall survival wins from *Datroway*/*Sone-Ve* + Summit's *ivonescimab*; competitive Phase IIb/III oral obesity (*AZD5004* / CSPC) data re-rating AZN's multiple toward 18x–20x Forward P/E; or declining 10Y Treasury yields compressing WACC by 50–75 bps (+$23–$35/share DCF sensitivity).

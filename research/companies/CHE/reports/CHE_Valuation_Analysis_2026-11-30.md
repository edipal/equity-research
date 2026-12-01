# DRAFT — FOR INTERNAL ANALYST REVIEW ONLY (NOT INVESTMENT ADVICE)

**VALUATION ANALYSIS: Chemed Corporation (NYSE: CHE)**  
**Report Date:** 2026-11-30 | **Market Close:** 2026-11-27  
**Prepared for Review By:** `[ANALYST NAME — REVIEW REQUIRED]`  
**Source Model:** `research/companies/CHE/models/CHE_Financial_Model_2026-11-30.xlsx`  

---

## Executive Valuation Summary

| Headline Metric | Value | Basis / Source |
|---|---:|---|
| **Investment Rating** | **HOLD** | Standardized scale (`Buy >= +15%`, `Hold -10% to +15%`, `Sell <= -10%`) |
| **Current Share Price (2026-11-27 Close)** | **$563.86** | NYSE / Yahoo Finance (`52W Range: $365.21 – $566.58`) |
| **12-Month Price Target (Rounded)** | **$614.00** | Blended 40% DCF PGR / 20% DCF Exit / 20% Comps / 20% SOTP (`$614.30` raw) |
| **Implied 12-Month Price Return** | **+8.9%** | `($614.00 / $563.86) - 1` (`~+9.3%` total return incl. `~0.4%` div. yield) |
| **Diluted Shares Outstanding (TSM)** | **13.222M** | `13.015M` basic (Q3 2026 10-Q) + `0.039M` PSUs + `0.168M` ITM option TSM |
| **Market Capitalization (Diluted)** | **$7,455.4M** | `$563.86 × 13.222M` diluted shares |
| **Net Debt (Q3 2026A Actual)** | **$187.6M** | `$236.0M` Gross Debt (revolver) − `$48.4M` Cash (`0.4x` LTM GAAP EBITDA) |
| **Current Enterprise Value (EV)** | **$7,643.0M** | `17.4x` LTM GAAP EBITDA (`$438.4M`) / `14.3x` FY2027E GAAP EBITDA (`$535.4M`) |
| **Bear / Base / Bull Scenario Targets** | **$446 / $614 / $742** | `-20.9%` / `+8.9%` / `+31.6%` vs. current share price |

### Investment Call & Risk/Reward Framing
We initiate coverage on **Chemed Corporation (`NYSE: CHE`)** with a **`HOLD`** rating and a **12-month Price Target of `$614.00`** (`+8.9%` implied price return from the `2026-11-27` close of `$563.86`). Fundamentally, Chemed is firing on all cylinders: under new VITAS CEO Joel Wherley, the 2025 Florida Medicare Cap headwind (`$27.2M` in FY2025) has been completely eliminated for FY2026 (`$0` accrued in Florida; Q3 2026 ADC surged `+9.4%` YoY to `24,428` and Adjusted EBITDA ex-Cap jumped `+31.4%` YoY to `$92.5M`), while Roto-Rooter deployed `$96.1M` across six franchise re-acquisitions led by `$60.6M` for RotoCo in California (`$50–$55M` pre-acquisition revenue), and management retired `1.235M` shares (`~8.6%` of the share base) over the trailing 12 months at a highly accretive `$427.62/sh` average (Q3 2026 Form 8-K & Form 10-Q).

However, the equity market has already rewarded this operational inflection: shares have rallied **`+54.4%`** off their 52-week low (`$365.21`) to sit just `0.5%` below their 52-week high (`$566.58`). At `17.4x` LTM GAAP EBITDA (with Stock-Based Compensation strictly expensed) and `19.1x` FY2027E Adjusted EPS (`21.6x` FY2027E GAAP EPS), valuation offers an attractive quality hold but falls short of our `+15.0%` Buy hurdle rate in a `4.94%` 10-year Treasury (`^TNX`) environment. We view `$490–$520/share` (`>= +18%` upside) as a compelling entry point to accumulate this premier dual-segment compounder.

---

## 1. Discounted Cash Flow (DCF) Analysis (`60%` Combined Weight)

### 1.1 Gross-Capitalization WACC Build (`WACC = 8.04%`)
We construct Chemed's WACC strictly on **gross capitalization (`E + D + P`)**, avoiding negative-weight Net Debt distortions and excluding ASC 842 operating lease liabilities (`$156.2M` as of Q3 2026) because lease rent is fully expensed inside GAAP EBIT and UFCF:

| WACC Component | Value | Source / Methodology |
|---|---:|---|
| Risk-Free Rate (`Rf`) | **4.94%** | Spot 10-Year U.S. Treasury Yield (`^TNX` close on `2026-11-27`: `4.936%`) |
| Raw 5-Year Monthly Beta (vs. `^GSPC`) | **0.465** | 60-month OLS total-return regression through `2026-11-27` (`yfinance`) |
| Blume-Adjusted Beta | **0.644** | `(2/3) × 0.4654 + (1/3) × 1.000` (institutional mean reversion) |
| Equity Risk Premium (`ERP`) | **5.00%** | Standard U.S. institutional ERP `[ASSUMPTION]` |
| **Cost of Equity (`Ke`)** | **8.15%** | `4.936% + 0.6436 × 5.00%` |
| Pre-Tax Cost of Debt (`Kd`) | **5.75%** | April 2026 Credit Agreement: `SOFR (~4.75%) + 100 bps` spread (Q3 2026 10-Q Note 5) |
| Marginal Corporate Tax Rate | **24.50%** | Aligned with FY2026 guidance (`24.5%`) and FY2024 actual (`24.4%`) |
| **After-Tax Cost of Debt (`Kd × (1-T)`)** | **4.34%** | `5.75% × (1 - 24.5%)` |
| Gross Equity Weight (`E / (E + D + P)`) | **96.93%** | `$7,455.4M / ($7,455.4M + $236.0M + $0.0M)` |
| Gross Debt Weight (`D / (E + D + P)`) | **3.07%** | `$236.0M / $7,691.4M` (`Preferred = 0.00%`) |
| **Weighted Average Cost of Capital (WACC)** | **8.04%** | `(96.93% × 8.15%) + (3.07% × 4.34%)` |

### 1.2 5-Year Unlevered Free Cash Flow Projections (Base Case `[ASSUMPTION]`)
Critically, our UFCF projection **keeps 100% of Stock-Based Compensation strictly expensed** inside GAAP EBIT (`$41.0M–$50.3M/yr`, `~1.4%–1.5%` of revenue — zero SBC add-back!) and applies **End-of-Year (EOY) discounting (`t = 1.0, 2.0, 3.0, 4.0, 5.0`)**:

| DCF UFCF Schedule ($M) | FY2026E | FY2027E | FY2028E | FY2029E | FY2030E | 5Y Total |
|---|---:|---:|---:|---:|---:|---:|
| Consolidated Revenue | $2,735.8 | $2,968.9 | $3,159.8 | $3,349.6 | $3,541.1 | — |
| *YoY Revenue Growth (%)* | *+8.1%* | *+8.5%* | *+6.4%* | *+6.0%* | *+5.7%* | *7.0% CAGR* |
| **GAAP Operating Income (EBIT — SBC Expensed)** | **$395.5** | **$459.7** | **$509.3** | **$554.0** | **$600.7** | **$2,519.2** |
| *GAAP EBIT Margin (%)* | *14.5%* | *15.5%* | *16.1%* | *16.5%* | *17.0%* | — |
| Less: Cash Taxes on EBIT (`24.5%`) | ($96.9) | ($112.6) | ($124.8) | ($135.7) | ($147.2) | ($617.2) |
| **NOPAT** | **$298.6** | **$347.0** | **$384.5** | **$418.3** | **$453.5** | **$1,902.0** |
| Plus: Depreciation & Amortization (D&A) | $69.8 | $75.7 | $79.6 | $83.7 | $87.8 | $396.6 |
| Less: Capital Expenditures (`2.5%` of Rev) | ($68.4) | ($74.2) | ($79.0) | ($83.7) | ($88.5) | ($393.9) |
| Change in Operating NWC (Cash Flow Impact) | ($7.4) | $11.8 | $7.8 | $8.5 | $4.2 | $24.9 |
| **Unlevered Free Cash Flow (UFCF — Zero SBC Add-Back)** | **$292.5** | **$360.3** | **$393.0** | **$426.8** | **$457.0** | **$1,929.6** |
| *Memo: GAAP EBITDA (SBC Expensed)* | *$465.3* | *$535.4* | *$588.9* | *$637.8* | *$688.5* | — |
| EOY Discount Factor (`@ 8.04%` WACC) | 0.9256 | 0.8567 | 0.7930 | 0.7340 | 0.6794 | — |
| **Present Value of Explicit UFCF** | **$270.8** | **$308.6** | **$311.7** | **$313.3** | **$310.5** | **$1,514.8** |

*Source: `CHE_Financial_Model_2026-11-30.xlsx` (`DCF` tab). All forward lines represent internal analyst estimates `[ASSUMPTION]`.*

### 1.3 Terminal Value, Equity Bridge & TV `%` of EV Disclosure
- **DCF — Perpetuity Growth Method (`40%` target weight; Base `g = 3.00%` `[ASSUMPTION]`):**
  - Undiscounted Terminal Value = `$457.0M × (1.030) / (8.037% - 3.000%) = $9,344.4M` (implies a conservative **`13.6x` FY2030E GAAP EBITDA** exit multiple — a `~3.0x` discount to Chemed's current `17.4x` LTM and `16.6x` 10-peer median!).
  - PV of Terminal Value (EOY `t = 5.0`) = `$9,344.4M / (1.08037)^5 = $6,348.8M` (`80.7%` of EV).
  - **TV `%` of EV Diagnostic Disclosure:** At `80.7%`, PV of Terminal Value sits above the `50%–70%` mature-company diagnostic benchmark flagged by `validate_dcf.py`. We explicitly **retain** our fundamental `8.04%` WACC and `3.00%` terminal growth rate rather than artificially tuning parameters to suppress the diagnostic warning; the `80.7%` weight reflects Chemed's durable, low-CapEx, multi-decade demographic compounding profile over a 5-year explicit window and is directly cross-checked by the implied `13.6x` terminal EBITDA multiple and our Exit Multiple, Trading Comps, and SOTP valuations.
  - Implied Enterprise Value = `$1,514.8M + $6,348.8M = $7,863.6M`.
  - Less Net Debt (`$236.0M` Gross Debt − `$48.4M` Cash = `$187.6M`) = Implied Equity Value **`$7,676.0M`**.
  - Divided by `13.222M` TSM Diluted Shares = **`$580.54/share`** (`+3.0%` vs. `$563.86`).
- **DCF — Terminal Exit Multiple Method (`20%` target weight; Base `15.5x` FY2030E GAAP EBITDA `[ASSUMPTION]`):**
  - Undiscounted Terminal Value = `$688.5M × 15.5x = $10,672.1M`.
  - PV of Terminal Value (EOY `t = 5.0`) = `$7,250.8M` (`82.7%` of EV).
  - Implied Enterprise Value = `$1,514.8M + $7,250.8M = $8,765.7M` → Equity Value **`$8,578.1M`** → **`$648.77/share`** (`+15.1%` vs. `$563.86`).

### 1.4 Live 5×5 DCF Sensitivity Tables (`DCF` Tab — Zero What-If Data Tables)

**Table 1A: Implied Share Price (`$/sh`) — WACC vs. Terminal Perpetuity Growth (`g`)**

| WACC \ Terminal `g` | 2.00% | 2.50% | **3.00% (Base)** | 3.50% | 4.00% |
|---|---:|---:|---:|---:|---:|
| **7.04%** (`-100 bps`) | $601.82 | $659.43 | $731.31 | $823.51 | $946.06 |
| **7.54%** (`-50 bps`) | $544.73 | $591.06 | $647.61 | $718.16 | $808.65 |
| **8.04% (Base)** | $497.12 | $535.06 | **$580.54** | $636.05 | $705.30 |
| **8.54%** (`+50 bps`) | $456.81 | $488.36 | $525.61 | $570.26 | $624.75 |
| **9.04%** (`+100 bps`) | $422.24 | $448.82 | $479.80 | $516.37 | $560.21 |

**Table 1B: Implied Share Price (`$/sh`) — WACC vs. Terminal Exit EV/EBITDA Multiple**

| WACC \ Exit Multiple | 13.5x | 14.5x | **15.5x (Base)** | 16.5x | 17.5x |
|---|---:|---:|---:|---:|---:|
| **7.04%** (`-100 bps`) | $604.05 | $641.11 | $678.18 | $715.24 | $752.30 |
| **7.54%** (`-50 bps`) | $590.85 | $627.06 | $663.27 | $699.48 | $735.69 |
| **8.04% (Base)** | $578.01 | $613.39 | **$648.77** | $684.15 | $719.53 |
| **8.54%** (`+50 bps`) | $565.50 | $600.08 | $634.65 | $669.22 | $703.79 |
| **9.04%** (`+100 bps`) | $553.33 | $587.12 | $620.91 | $654.69 | $688.48 |

*Source: `CHE_Financial_Model_2026-11-30.xlsx` (`DCF` tab, live `SUMPRODUCT` cells `C56:G60` and `C65:G69`). Core `±50 bps` DCF PGR range: `$488.36 – $718.16`; DCF Exit range: `$600.08 – $699.48`.*

---

## 2. Comparable Company Analysis (`20%` Target Weight)

We benchmark Chemed against **10 live-verified public peers** as of the `2026-11-27` close, evenly balanced across **5 Hospice / Post-Acute Care peers** (`ADUS`, `ENSG`, `PNTG`, `EHC`, `BTSG` — noting `AMED` was delisted following its 2025 acquisition by UnitedHealth/Optum) and **5 Home Services / Route-Based peers** (`ROL`, `FTDR`, `FIX`, `WSO`, `POOL`). For strict apples-to-apples comparability under ASC 842, financial Gross Debt excludes operating lease liabilities for both Chemed and all peers:

| Company (Ticker) | Sub-Sector | Price (11/27) | EV ($M) | LTM Rev ($M) | LTM EBITDA ($M) | EBITDA Mgn | EV / LTM Rev | EV / LTM EBITDA | Fwd P/E |
|---|---|---:|---:|---:|---:|---:|---:|---:|---:|
| Addus HomeCare (`ADUS`) | Hospice / Post-Acute | $123.58 | $2,226 | $1,502 | $173 | 11.5% | 1.5x | 12.9x | 16.3x |
| The Ensign Group (`ENSG`) | Hospice / Post-Acute | $185.24 | $10,618 | $5,674 | $622 | 11.0% | 1.9x | 17.1x | 21.1x |
| The Pennant Group (`PNTG`) | Hospice / Post-Acute | $35.16 | $1,459 | $1,175 | $84 | 7.1% | 1.2x | 17.5x | 22.3x |
| Encompass Health (`EHC`) | Hospice / Post-Acute | $139.23 | $17,065 | $6,338 | $1,521 | 24.0% | 2.7x | 11.2x | 20.2x |
| BrightSpring Health (`BTSG`) | Hospice / Post-Acute | $64.92 | $14,391 | $15,251 | $694 | 4.5% | 0.9x | 20.7x | 26.7x |
| Rollins, Inc. (`ROL`) | Home Services | $38.37 | $18,941 | $3,988 | $867 | 21.7% | 4.7x | 21.8x | 31.2x |
| Frontdoor, Inc. (`FTDR`) | Home Services | $93.83 | $6,914 | $2,185 | $527 | 24.1% | 3.2x | 13.1x | 18.2x |
| Comfort Systems (`FIX`) | Home Services | $1,128.64 | $37,312 | $12,543 | $2,272 | 18.1% | 3.0x | 16.4x | 16.8x |
| Watsco, Inc. (`WSO`) | Home Services | $312.00 | $11,646 | $7,437 | $692 | 9.3% | 1.6x | 16.8x | 24.2x |
| Pool Corporation (`POOL`) | Home Services | $218.20 | $8,852 | $5,448 | $638 | 11.7% | 1.6x | 13.9x | 19.0x |
| **Maximum (All 10 Peers)** | — | — | — | — | — | **24.1%** | **4.7x** | **21.8x** | **31.2x** |
| **75th Percentile (All 10)** | — | — | — | — | — | **20.8%** | **2.9x** | **17.4x** | **23.7x** |
| **Median (All 10 Peers)** | — | — | — | — | — | **11.6%** | **1.7x** | **16.6x** | **20.7x** |
| **25th Percentile (All 10)** | — | — | — | — | — | **9.7%** | **1.5x** | **13.3x** | **18.4x** |
| **Minimum (All 10 Peers)** | — | — | — | — | — | **4.5%** | **0.9x** | **11.2x** | **16.3x** |
| *Hospice / Post-Acute Median* | *5 Peers* | — | — | — | — | *11.0%* | *1.5x* | *17.1x* | *21.1x* |
| *Home Services Median* | *5 Peers* | — | — | — | — | *18.1%* | *3.0x* | *16.4x* | *19.0x* |
| **Chemed (`CHE`, GAAP Basis)** | **Hospice + Home** | **$563.86** | **$7,643** | **$2,661** | **$438** | **16.5%** | **2.9x** | **17.4x** | **19.1x*** |

*Source: Yahoo Finance (`yfinance`) as of `2026-11-27` close; `CHE_Financial_Model_2026-11-30.xlsx` (`Comparable Companies` tab). *CHE Forward P/E shown on FY2027E Adjusted EPS (`$29.45`) for comparability with peer consensus Forward P/E; on FY2027E GAAP EPS (`$26.16`), CHE trades at `21.6x`.*

**Trading Comps Implied Valuation (`FY2027E / NTM GAAP EBITDA = $535.4M`):** Applying NTM-stepped multiples anchored to the 10-peer distribution (`12.9x` Low / `15.5x` Base / `16.8x` High) yields implied Enterprise Values of `$6,906M` / `$8,298M` / `$8,994M` and implied share prices (less `$187.6M` Net Debt ÷ `13.222M` shares) of **`$508.13` Low / `$613.41` Base / `$666.05` High**.

---

## 3. Sum-of-the-Parts (SOTP) Valuation (`20%` Target Weight)

Because VITAS (`65%` of revenue) and Roto-Rooter (`35%` of revenue) share virtually no operational synergies and command distinct sub-sector peer benchmarks, SOTP valuation provides an essential institutional anchor (`SOTP Valuation` tab):

| SOTP Segment / Component | FY2027E Rev ($M) | FY2027E EBITDA Margin | FY2027E EBITDA ($M) | Low / Base / High Mult | Base Implied EV ($M) |
|---|---:|---:|---:|---:|---:|
| **VITAS Healthcare** (#1 U.S. Hospice) | $1,931.3 | 18.6% | $359.2 | `14.0x / 16.5x / 18.5x` | **$5,927.1** |
| **Roto-Rooter** (Plumbing, Drain & Water Rest.) | $1,037.6 | 22.8% | $236.6 | `13.5x / 15.8x / 17.8x` | **$3,737.8** |
| **Less: Corporate Overhead (incl. 100% GAAP SBC)** | $0.0 | (2.0%) | ($60.4) | `14.0x / 15.0x / 16.0x` | **($906.3)** |
| **Total Implied Enterprise Value (SOTP)** | **$2,968.9** | **18.0%** | **$535.4** | **`13.8x / 16.4x / 18.5x`** | **$8,758.6** |
| Less: Current Net Debt (Q3 2026A) | — | — | — | — | ($187.6) |
| **Implied SOTP Equity Value** | — | — | — | — | **$8,571.0** |
| **Implied SOTP Share Price (`÷ 13.222M` shares)** | — | — | — | **`$543.73` / `$648.23` / `$733.78`** | **$648.23** |

*Source: `CHE_Financial_Model_2026-11-30.xlsx` (`SOTP Valuation` tab). Note: Segment EBITDA sums exactly to Consolidated FY2027E GAAP EBITDA (`$535.4M`).*

---

## 4. Blended Valuation Reconciliation & Scenario Cross-Check

| Valuation Methodology | Low ($/sh) | Base ($/sh) | High ($/sh) | Weight | Weighted Base |
|---|---:|---:|---:|---:|---:|
| **DCF — Perpetuity Growth** (`WACC 8.04%`, `g 3.00% ±50bps`) | $488.36 | $580.54 | $718.16 | 40% | $232.22 |
| **DCF — Terminal Exit Multiple** (`15.5x` FY30E GAAP EBITDA) | $600.08 | $648.77 | $699.48 | 20% | $129.75 |
| **Trading Comparables** (`15.5x` FY27E GAAP EBITDA vs. 10 Peers) | $508.13 | $613.41 | $666.05 | 20% | $122.68 |
| **Sum-of-the-Parts (SOTP)** (VITAS `16.5x` + Roto-Rooter `15.8x`) | $543.73 | $648.23 | $733.78 | 20% | $129.65 |
| **Blended 12-Month Intrinsic Value** | **$525.73** | **$614.30** | **$707.12** | **100%** | **$614.30** |
| **Rounded 12-Month Price Target** | — | **$614.00** | — | — | **+8.9% (HOLD)** |

### Bear / Base / Bull Scenario Probability-Weighted Cross-Check

| Scenario (`Case`) | Prob. | 5Y Rev CAGR | FY30E GAAP EBITDA Mgn | FY30E GAAP EPS | Blended Implied Value | Return vs. `$563.86` | Weighted Contrib. |
|---|---:|---:|---:|---:|---:|---:|---:|
| **Bear Case (1)** | 20% | +4.1% | 16.3% | $26.05 | **$446.00** | -20.9% | $89.20 |
| **Base Case (2)** | 60% | +7.0% | 19.4% | $38.76 | **$614.00** | +8.9% | $368.40 |
| **Bull Case (3)** | 20% | +8.6% | 21.4% | $48.93 | **$742.00** | +31.6% | $148.40 |
| **Probability-Weighted EV** | **100%** | — | — | — | **$606.00** | **+7.5%** | **$606.00** |

*Arithmetic check: `0.20 × $446.00 + 0.60 × $614.00 + 0.20 × $742.00 = $89.20 + $368.40 + $148.40 = $606.00` — closely confirming our `$614.00` blended target and `HOLD` rating.*

---

## 5. Key Catalysts & Risks to Price Target

### Upcoming 12-Month Catalysts
1. **Q4 2026 Earnings & Initial FY2027 Guidance (Late February 2027):** First full-quarter contribution from the `$60.6M` RotoCo California franchise acquisition (`$50–$55M` annualized revenue), confirmation that FY2026 Adjusted EPS met/exceeded the `$25.75` high end, and FY2027 VITAS ADC / Medicare Cap cushion outlook.
2. **CMS FY2028 Proposed & Final Hospice Payment Rules (April & July 2027):** Annual Medicare hospice rate update (following FY2027's `+2.3%` final rule effective October 1, 2026) and potential extension of CMS's hospice enrollment moratorium in high-fraud states.
3. **RotoCo Integration & Water Restoration Margin Inflection (H2 2027):** Progress toward management's 12–18 month roadmap to bring newly acquired Sacramento, San Diego, and Central California territories up to company-owned branch margins (`21%–24%+`) via water restoration rollout.
4. **Revolver Paydown & New Share Repurchase Authorization (H1 2027):** With only `$73.7M` remaining on the buyback authorization as of September 30, 2026 and revolver debt projected to fall rapidly in FY2027E, a Board reload of `$300M–$500M` in repurchase capacity is a key capital-return signal.
5. **May 2027 Annual Meeting Governance Response:** Compensation Committee revisions following the failed May 2026 Say-on-Pay vote (`38.8%` approval).

### Quantified Upside & Downside Risks to Target
- **Upside Risk (`+$80 to +$128/sh` toward Bull `$742`):** Sustained `8%–10%` VITAS ADC growth with zero Florida Medicare Cap, faster-than-expected Roto-Rooter margin recovery back to `24%+` as digital marketing normalizes and RotoCo scales water restoration, or a `-50 bps` decline in 10-year Treasury yields (`WACC` to `7.54%` adds `+$67/sh` to DCF PGR).
- **Downside Risk (`-$118 to -$168/sh` toward Bear `$446`):** Re-emergence of a `$20M–$30M` Florida or California Medicare Cap liability at VITAS, persistent PE-driven paid-search inflation keeping Roto-Rooter EBITDA margins stuck below `20%`, adverse CMS hospice reimbursement cuts (`<1.5%` update), or a `+50 bps` rise in `^TNX` (`WACC` to `8.54%` trims `-$55/sh` from DCF PGR).

---

*DRAFT — FOR INTERNAL ANALYST REVIEW ONLY (NOT INVESTMENT ADVICE). Prepared for review by `[ANALYST NAME — REVIEW REQUIRED]` on `2026-11-30`.*

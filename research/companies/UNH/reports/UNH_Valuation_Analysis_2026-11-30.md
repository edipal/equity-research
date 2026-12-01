DRAFT — FOR INTERNAL ANALYST REVIEW ONLY (NOT INVESTMENT ADVICE)

# VALUATION ANALYSIS: UnitedHealth Group Incorporated (NYSE: UNH)

**Report Date:** 2026-11-30 | **Market Close Reference:** 2026-11-27  
**Prepared for Review By:** [ANALYST NAME — REVIEW REQUIRED]  
**Model Source:** `research/companies/UNH/models/UNH_Financial_Model_2026-11-30.xlsx` (`1,576` live formulas, `0` errors, `validate_dcf.py` PASS)

---

## 1. Executive Valuation Summary & Rating Box

| Headline Valuation Metric | Value | Notes / Basis |
|---|---|---|
| **Investment Rating** | **BUY** | Standardized Scale: BUY >= +15% \| HOLD -10% to +15% \| SELL <= -10% |
| **12-Month Price Target** | **$451.00** *(Unrounded: $451.40)* | 40% DCF Perp / 20% DCF Exit / 20% Comps / 20% SOTP |
| **Current Share Price (2026-11-27)** | **$351.41** | 52-Week Range: $255.97 – $461.62 |
| **Implied 12-Month Price Return** | **+28.3%** | Plus 2.64% Forward Dividend Yield ($9.28/sh) = **+31.0% Total Return** |
| **Diluted Market Capitalization** | **$316,798.0M** ($316.8B) | 901.505M TSM Diluted Shares (896.023M basic + 5.0M RSUs + 0.482M ITM options) |
| **Current Economic Enterprise Value** | **$397,378.0M** ($397.4B) | Market Cap + $74,331M Gross Debt + $7,449M NCI - **$1,200M Parent Cash ONLY** |
| **Scenario Valuation Range** | **$272.56 – $451.40 – $607.62** | Bear (25%) / Base (55%) / Bull (20%) → Prob.-Weighted: **$437.94** |

**Core Valuation Thesis:** Following November 2026's `-19.8%` policy-driven drawdown (`$412.02` to `$330.48`, closing at `$351.41` on November 27), UnitedHealth trades at just **`15.2x` FY2027E Base GAAP EPS (`$23.07`)** and **`11.2x` FY2027E Economic EV/EBITDA** (on a strict statutory-float-excluded EV basis) — despite delivering three consecutive 2026 guidance raises (`FY2026E` Adjusted EPS `>= $20.50`), `-180 bps` YoY MCR improvement in 9M 2026 (`86.3%`), and `+35%` YoY operating cash flow expansion (`$25.1B` 9M 2026). Even under deliberately conservative assumptions — **strict End-of-Year (`EOY`) discounting**, **deducting ONLY `$1,200M` of Parent Unrestricted Cash**, **keeping Stock-Based Compensation strictly expensed in UFCF**, **charging `$1.8B–$3.1B/yr` of statutory RBC capital retention**, and **capping FY2030E GAAP EBIT margin at `8.16%`** (`-55 bps` below FY2023's `8.71%` peak) — our 40/20/20/20 triangulation yields a **12-Month Target Price of `$451.00`** (**`+28.3%` price upside**, **`+31.0%` total return**), supporting a high-conviction **BUY** rating.

---

## 2. Critical Managed Care Rigor: Statutory Float Cash Rule & Equity Bridge

A pervasive analytical error in managed care valuation is deducting total consolidated cash and marketable securities (`$86,613M` at Q3 2026, or `$28,549M` cash & short-term investments) from financial debt. As confirmed in **`Q3 2026 Form 10-Q` (p. 24)** and **`FY2025 Form 10-K` (Note 10)**:
- Consolidated cash (`$25,845M`), short-term investments (`$2,704M`), and long-term investments (`$58,064M`) sit overwhelmingly inside state-regulated insurance and HMO subsidiaries backing **`$39,352M` of Medical Costs Payable** (`$26.7B` IBNR reserves) and **`$43.1B` of aggregate statutory capital and surplus** (`$23.2B` regulatory minimum).
- Only **`$1,200M` (`$1.2 billion`)** of cash and cash equivalents was **available for general corporate use at the parent holding company** as of September 30, 2026.

Accordingly, our Enterprise-to-Equity Valuation Bridge deducts **ONLY `$1,200M` Parent Unrestricted Cash** (`$80,580M` Net Financial Claims deducted from Enterprise Value):

| Enterprise-to-Equity Bridge Component | Amount ($M) | Primary Filing Source (As of September 30, 2026) |
|---|---:|---|
| Diluted Market Capitalization (`901.505M` TSM shares × `$351.41`) | $316,798.0 | Q3 2026 10-Q cover (`896.023M` basic) + FY25 10-K Note 11 (`5.0M` RSUs + `0.482M` ITM opt.) |
| Plus: Total Gross Financial Debt (ST `$5,617M` + LT `$68,714M`) | $74,331.0 | Q3 2026 Form 10-Q Condensed Consolidated Balance Sheet |
| Plus: Preferred Stock | $0.0 | Q3 2026 Form 10-Q ($0 issued or outstanding) |
| Plus: Noncontrolling Interests (Equity `$6,033M` + Redeemable `$1,416M`) | $7,449.0 | Q3 2026 Form 10-Q (physician practice JVs & minority stakes) |
| Less: **Parent / Non-Regulated Unrestricted Cash ONLY** | **($1,200.0)** | **Q3 2026 Form 10-Q p. 24 (`$1.2B` available for general corporate use; excludes `$85.4B` regulated float)** |
| **Current Economic Enterprise Value (EV)** | **$397,378.0** | **Net Non-Equity Claims Deducted from EV = $80,580.0M** |

*(Note: ASC 842 operating lease liabilities are excluded from financial debt because operating lease rent is already expensed in GAAP EBIT and UFCF, preventing double-counting.)*

---

## 3. Gross-Capitalization WACC Build (`7.68%`)

We compute WACC strictly on **Gross Capitalization (`E + D + P`)** per institutional standards, excluding NCI from parent WACC (consolidated UFCFs discounted at consolidated WACC; NCI deducted explicitly in the equity bridge):

| WACC Component | Value | Methodology & Primary Source |
|---|---:|---|
| Risk-Free Rate (`Rf`) | **4.94%** | Live 10-Year U.S. Treasury Yield (`^TNX`) as of 2026-11-30 (`4.936%`) |
| Raw 5-Year Monthly Beta vs. `^GSPC` | 0.558x | 60-month OLS regression through 2026-11-27 (`yfinance` reported: `0.52`) |
| **Blume-Adjusted Equity Beta** | **0.71x** | `(2/3) × 0.558 + (1/3) × 1.00 = 0.705` (mean-reversion adjustment) |
| Equity Risk Premium (`ERP`) | **5.00%** | U.S. large-cap institutional ERP `[ASSUMPTION]` |
| **Cost of Equity (`Ke`)** | **8.46%** | `4.94% + (0.705 × 5.00%)` |
| Pre-Tax Cost of Debt (`Kd_pre`) | **5.75%** | Moody's `A2` / S&P `A+` / Fitch `A` (all Neg Outlook, Q3 2026 10-Q); `Rf + ~81 bps` |
| Marginal Statutory Tax Rate | **24.00%** | `21.0%` U.S. federal + `~3.0%` blended state `[ASSUMPTION]` |
| **After-Tax Cost of Debt (`Kd_at`)** | **4.37%** | `5.75% × (1 - 24.0%)` |
| Equity Weight (`E / (E + D + P)`) | **81.00%** | `$316,798M / $391,129M` (bounded `0%–100%`) |
| Debt Weight (`D / (E + D + P)`) | **19.00%** | `$74,331M / $391,129M` (Preferred Weight `= 0.00%`; sum `= 100.00%`) |
| **Weighted Average Cost of Capital (WACC)** | **7.68%** | `(81.00% × 8.46%) + (19.00% × 4.37%)` |

---

## 4. Discounted Cash Flow (DCF) Valuation — EOY Discounting & SBC Strictly Expensed

### Explicit 5-Year Base Case UFCF Projections (`FY2026E–FY2030E`, $ Millions)

| UFCF Component | FY2026E | FY2027E | FY2028E | FY2029E | FY2030E | 5-Year Sum |
|---|---:|---:|---:|---:|---:|---:|
| Consolidated GAAP Revenue | $450,795 | $467,936 | $496,662 | $529,468 | $564,076 | $2,508,937 |
| GAAP EBIT *(SBC Strictly Expensed)* | $27,471 | $31,078 | $35,725 | $40,541 | $46,005 | $180,820 |
| NOPAT (`EBIT × (1 - Effective Tax Rate)`) | $21,840 | $24,240 | $27,687 | $31,217 | $35,424 | $140,408 |
| Plus: Depreciation & Amortization | $4,238 | $4,399 | $4,669 | $4,977 | $5,302 | $23,584 |
| Less: Capital Expenditures | ($3,471) | ($3,650) | ($3,924) | ($4,183) | ($4,400) | ($19,627) |
| Less: Statutory RBC Capital & NWC Retention | ($1,803) | ($2,199) | ($2,583) | ($2,859) | ($3,102) | ($12,547) |
| **Unlevered Free Cash Flow (UFCF)** | **$20,803** | **$22,790** | **$25,849** | **$29,152** | **$33,224** | **$131,818** |
| EOY Discount Period (`t`) | 1.0 | 2.0 | 3.0 | 4.0 | 5.0 | — |
| **Present Value of UFCF (`@ 7.68%` WACC)** | **$19,318** | **$19,653** | **$20,700** | **$21,679** | **$22,945** | **$104,296** |

### Dual Terminal Value Bridge & TV Concentration Disclosure

- **Perpetuity Growth Method (Primary — 40% Blend Weight; `g = 2.50%`, EOY `N = 5`):**
  - PV of Explicit UFCFs: `$104,295.9M` | PV of Terminal Value: `$453,590.9M` (**`81.3%` of EV**)
  - Implied Enterprise Value: `$557,886.9M` (Implied Terminal Exit EV/EBITDA: **`12.80x`**)
  - Less Net Financial Claims (`$80,580.0M`) → Implied Equity Value `$477,306.9M` → **`$529.46/share`** (`Low: $453.12`, `High: $631.54`)
  - **Terminal Value Concentration Disclosure (`validate_dcf.py` Informational Diagnostic):** Terminal value accounts for **`81.3%`** of DCF Perpetuity Enterprise Value — above the `50%–70%` mature-company diagnostic band. In strict accordance with institutional modeling discipline, **we DO NOT tune WACC or terminal growth `g` to artificially suppress this diagnostic**. The `81.3%` TV share reflects two genuine economic realities: (1) UNH's low-beta defensive cost of capital (`7.68%` WACC vs. `2.50%` perpetual `g`, leaving a `5.18%` capitalization spread), and (2) gradual multi-year margin recovery through FY2030E from FY2025's trough (`4.24%` → `8.16%` EBIT margin). We cross-check this directly via our **Exit Multiple DCF (`$439.00`)**, **Trading Comps (`$377.78`)**, and **SOTP (`$381.32`)**, keeping Perpetuity Growth weighted at `40%`.
- **Exit Multiple Method (Cross-Check — 20% Blend Weight; `10.5x` FY2030E EBITDA, EOY `N = 5`):**
  - PV of Explicit UFCFs: `$104,295.9M` | PV of Exit TV: `$372,046.1M` (Implied Perpetual `g = 1.43%` — highly conservative!)
  - Implied Enterprise Value: `$476,342.0M` → Implied Equity Value `$395,762.0M` → **`$439.00/share`** (`Low: $389.51`, `High: $490.62`).

### Live-Formula 5×5 Sensitivity Table #1: WACC × Terminal Growth (`g`) — Implied Share Price

| WACC \\ Terminal g | **2.00%** | **2.25%** | **2.50%** | **2.75%** | **3.00%** |
|---|---:|---:|---:|---:|---:|
| 6.69% | $610.29 | $644.53 | $682.85 | $726.04 | $775.09 |
| 7.18% | $540.47 | $567.75 | $597.94 | $631.54 | $669.15 |
| **7.69% (Base)** | $482.96 | $505.14 | **$529.46** | $556.23 | $585.87 |
| 8.19% | $434.80 | $453.12 | $473.05 | $494.82 | $518.69 |
| 8.69% | $393.87 | $409.22 | $425.81 | $443.80 | $463.37 |

### Live-Formula 5×5 Sensitivity Table #2: WACC × Exit EV/EBITDA Multiple — Implied Share Price

| WACC \\ Exit EV/EBITDA | **8.5x** | **9.5x** | **10.5x** | **11.5x** | **12.5x** |
|---|---:|---:|---:|---:|---:|
| 6.69% | $379.74 | $420.92 | $462.10 | $503.28 | $544.46 |
| 7.18% | $369.94 | $410.17 | $450.40 | $490.62 | $530.85 |
| **7.69% (Base)** | $360.39 | $399.70 | **$439.00** | $478.31 | $517.61 |
| 8.19% | $351.10 | $389.51 | $427.91 | $466.32 | $504.72 |
| 8.69% | $342.06 | $379.59 | $417.11 | $454.64 | $492.17 |

---

## 5. Managed Care & Healthcare Services Comparable Companies (`20%` Weight)

To eliminate Yahoo Finance's regulated-float EV distortion (which deducts statutory insurance reserves from debt and produces broken `1x–5x` EV/EBITDA multiples for pure-play insurers), our peer set computes **Economic EV on a consistent Parent / Non-Regulated Cash basis** across 8 public peers (`yfinance` as of `2026-11-30`):

| Company (Ticker) | Price | Market Cap ($M) | Economic EV ($M) | LTM Rev ($M) | EBITDA Margin | Fwd P/E | LTM EV/EBITDA | LTM EV/Rev |
|---|---:|---:|---:|---:|---:|---:|---:|---:|
| Elevance Health, Inc. (ELV) | $390.06 | $84,275 | $112,616 | $201,832 | 4.3% | 12.9x | 12.9x | 0.56x |
| The Cigna Group (CI) | $272.28 | $71,746 | $98,688 | $286,317 | 4.5% | 8.2x | 7.7x | 0.34x |
| CVS Health Corporation (CVS) | $82.49 | $105,544 | $175,341 | $418,158 | 4.1% | 9.5x | 10.1x | 0.42x |
| Humana Inc. (HUM) | $408.73 | $49,090 | $61,365 | $154,185 | 2.0% | 21.9x | 20.2x | 0.40x |
| Centene Corporation (CNC) | $66.06 | $32,704 | $47,346 | $180,409 | 2.6% | 11.9x | 10.1x | 0.26x |
| Molina Healthcare, Inc. (MOH) | $205.23 | $10,713 | $14,163 | $42,080 | 0.8% | 21.2x | 40.2x | 0.34x |
| Oscar Health, Inc. (OSCR) | $27.27 | $8,472 | $8,554 | $17,472 | 5.5% | 10.7x | 8.9x | 0.49x |
| Alignment Healthcare, Inc. (ALHC) | $6.72 | $1,407 | $1,588 | $4,942 | 1.5% | 12.0x | 21.2x | 0.32x |
| **UnitedHealth Group Incorporated (Subject) (UNH)** | **$351.41** | **$316,798** | **$397,378** | **$449,662** | **6.3%** | **15.2x** | **14.1x** | **0.88x** |

- **Peer Statistics (Excluding UNH):** Median Fwd P/E **`12.0x`** (`25th: 10.4x`, `75th: 15.0x`); Median Economic LTM EV/EBITDA **`11.5x`** (`25th: 9.8x`, `75th: 20.4x`, elevated by Humana/Molina trough earnings).
- **Applied Multiples & Implied UNH Value `[ASSUMPTION]`:**
  - **FY2027E GAAP P/E (`$23.07` EPS):** Applying **`14.5x / 16.5x / 18.5x`** (modest premium to peer 75th percentile `15.0x` warranted by Optum's `~50%` non-regulated earnings mix and superior `20%+` ROE, while remaining below UNH's `~19x` 5-year historical mean) implies **`$334.45 / $380.58 / $426.71`**.
  - **FY2027E Economic EV/EBITDA (`$35,476M` EBITDA):** Applying **`10.5x / 11.8x / 13.0x`** (aligned with peer median Economic EV/EBITDA) implies **`$323.81 / $374.97 / $422.19`**.
  - **50/50 Blended Comps Implied Share Price:** **`$377.78`** (`Low: $329.13`, `High: $424.45`).

---

## 6. UnitedHealthcare vs. Optum Sum-of-the-Parts (`SOTP`, `20%` Weight)

Valuing UNH's four operating segments on distinct peer-anchored **FY2027E Segment EBITDA** multiples isolates Optum's embedded healthcare-services value from UHC's regulated MCO underwriting multiple (Segment D&A allocated strictly via `Q3 2026 Form 10-Q` Note 9 actual shares: UHC `18.2%`, Optum Health `23.6%`, Optum Insight `40.9%`, Optum Rx `17.3%`):

| Operating Segment | FY27E EBIT ($M) | FY27E D&A ($M) | FY27E EBITDA ($M) | Low Mult | Base Mult | High Mult | Base EV ($M) |
|---|---:|---:|---:|---:|---:|---:|---:|
| UnitedHealthcare (Managed Care Insurance) | $14,662.5 | $800.5 | $15,463.0 | 8.5x | 9.5x | 10.5x | $146,898.5 |
| Optum Health (Value-Based Care & Care Delivery) | $4,582.5 | $1,038.1 | $5,620.6 | 11.5x | 13.0x | 14.5x | $73,067.4 |
| Optum Insight (HCIT, Analytics & Optum Financial) | $5,237.9 | $1,799.0 | $7,036.9 | 14.5x | 16.5x | 18.5x | $116,109.2 |
| Optum Rx (PBM & Specialty Pharmacy Services) | $6,594.7 | $761.0 | $7,355.7 | 10.5x | 12.0x | 13.5x | $88,268.3 |
| **Total Consolidated SOTP** | **$31,077.6** | **$4,398.6** | **$35,476.2** | **10.5x** | **11.96x** | **13.1x** | **$424,343.3** |

Deducting `$74,331M` Gross Debt and `$7,449M` NCI and adding back `$1,200M` Parent Unrestricted Cash (`-$80,580M` net claims) yields an Implied SOTP Equity Value of **`$343,763.3M`**, or **`$381.32/share`** (`Low: $326.97`, `High: $435.68`). Notably, Optum alone accounts for **`~61%` of Base SOTP Enterprise Value** (`$260B+` EV), confirming that at `$351.41` the market is effectively pricing UnitedHealthcare's `#1` U.S. insurance franchise at a steep discount (`~7.5x` FY27E EBITDA).

---

## 7. Blended 12-Month Price Target Triangulation & Scenario Cross-Check

| Valuation Methodology | Low ($/sh) | Base ($/sh) | High ($/sh) | Weight | Weighted Base | Implied Upside |
|---|---:|---:|---:|---:|---:|---:|
| DCF — Perpetuity Growth (`7.68%` WACC, `2.50%` g, EOY) | $453.12 | $529.46 | $631.54 | 40% | $211.78 | +50.7% |
| DCF — Exit Multiple (`10.5x` FY30E EBITDA, EOY) | $389.51 | $439.00 | $490.62 | 20% | $87.80 | +24.9% |
| Managed Care & Healthcare Services Comps (FY27E) | $329.13 | $377.78 | $424.45 | 20% | $75.56 | +7.5% |
| UHC vs. Optum Sum-of-the-Parts (FY27E Segment EBITDA) | $326.97 | $381.32 | $435.68 | 20% | $76.26 | +8.5% |
| **Blended 12-Month Target Price (Unrounded)** | **$390.37** | **$451.40** | **$522.77** | **100%** | **$451.40** | **+28.5%** |
| **Headline 12-Month Target Price (Rounded)** | **$390.00** | **$451.00** | **$523.00** | — | **$451.00** | **+28.3% (BUY)** |

### Bear / Base / Bull Scenario Probability-Weighted Cross-Check

| Scenario | Prob. | FY30E MCR | FY30E EBIT Margin | Term. `g` / Exit | Implied Target | Weighted Contrib. | Upside / (Downside) |
|---|---:|---:|---:|---:|---:|---:|---:|
| **Bear Case (Case 1)** | 25% | 88.0% | 5.9% | 2.00% / 9.0x | $272.56 | $68.14 | -22.4% |
| **Base Case (Case 2)** | 55% | 85.8% | 8.2% | 2.50% / 10.5x | $451.40 | $248.27 | +28.5% |
| **Bull Case (Case 3)** | 20% | 84.8% | 9.6% | 2.75% / 12.0x | $607.62 | $121.52 | +72.9% |
| **Probability-Weighted Expected Value** | **100%** | — | — | — | — | **$437.94** | **+24.6%** |

The asymmetric risk/reward skew is compelling: **+73.0% Bull upside vs. -22.3% Bear downside (a `3.3:1` Bull/Bear ratio)**, with our Bear target (`$272.56`) closely bounded by UNH's March 2026 52-week trough (`$255.97`).

---

## 8. Key Catalysts & Valuation Risks

### Upcoming Dated Catalysts
1. **January 19, 2027 — CMS RADV Audit Proposed Rule Comment Deadline:** Clarification of scope, sampling methodology, and retroactive effective dates could rapidly remove the November 2026 overhang.
2. **Late January 2027 — Q4 2026 Earnings & Formal FY2027 Guidance:** Confirmation of `>= $20.50` FY2026 Adjusted EPS (our Base: `$20.67`), `40.0%` debt-to-capital achievement, Banmédica close, and initial FY2027 EPS growth guide (`~$24+` Adjusted).
3. **February–April 2027 — CMS 2028 Medicare Advantage Advance & Final Rate Notices:** First clean post-V28 rate update cycle (with V28 100% phased in by 2026), setting the stage for 2028 MA margin expansion.
4. **H1 2027 — Accelerated Buyback Deployment & DOJ/FCA Procedural Milestones:** Execution of the Board's newly expanded `50M`-share repurchase authorization (`Q3 2026 Form 10-Q`, Note 6) alongside federal court ruling on the Special Master's pro-UNH FCA summary-judgment recommendation.

### Key Downside Risks to Target Price
- **Severe CMS RADV Extrapolation Clawbacks** or adverse **DOJ Medicare settlement** (`-$20` to `-$45/sh` equity impact under Bear stress).
- **Persistent Medical Cost Trend >10%** pushing FY2027E MCR above `88.0%` (`-100 bps` MCR ≈ `-$3.00/sh` annual EPS).
- **Bipartisan PBM Spread/Vertical-Ownership Legislation** compressing Optum Rx margins below `3.5%`.
- **Credit Rating Downgrade** (Moody's `A2` / S&P `A+` Negative Outlooks) elevating funding costs and constraining buybacks.

---

*Disclosures: DRAFT — FOR INTERNAL ANALYST REVIEW ONLY (NOT INVESTMENT ADVICE). All forward projections, scenario weights, and applied valuation multiples are explicit analyst estimates `[ASSUMPTION]` derived from live formulas in `UNH_Financial_Model_2026-11-30.xlsx`. Historical figures verified against SEC EDGAR CIK `0000731766` and `yfinance` as of November 27–30, 2026.*

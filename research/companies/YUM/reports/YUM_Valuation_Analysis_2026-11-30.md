# DRAFT — FOR INTERNAL ANALYST REVIEW ONLY (NOT INVESTMENT ADVICE)

# VALUATION ANALYSIS: Yum! Brands, Inc. (NYSE: YUM)

**Date:** November 30, 2026  
**Market Close Reference:** November 27, 2026  
**Prepared for Review By:** `[ANALYST NAME — REVIEW REQUIRED]`

| Headline Valuation Metric | Value | Source / Basis |
|---|---|---|
| **Investment Rating** | **Hold** | Standardized Scale (`Buy >= +15%`, `Hold -10% to +15%`, `Sell <= -10%`) |
| **Current Share Price (2026-11-27)** | **$166.97** | Yahoo Finance close (`52W Range: $134.26 – $170.14`) |
| **12-Month Price Target** | **$165.00** | Rounded from `$165.40` blended (`60%` DCF Perpetuity / `40%` Blended Comps) |
| **Implied 12-Month Price Return** | **-1.2%** | `+0.6%` Total Return incl. `$3.00` (`1.80%`) indicated annual dividend |
| **Diluted Shares (TSM) / Market Cap** | **271.4M / $45,317M** | `268.259M` basic (Q3 2026 10-Q) + `1.100M` RSUs/PSUs + `2.048M` option/SAR TSM |
| **Net Financial Debt / Current EV** | **$9,492M / $54,809M** | `$11,600M` gross financial debt - `$2,108M` unrestricted cash (excl. `$1,257M` ASC 842 leases) |
| **Bear / Base / Bull Implied Value** | **$120.39 / $165.40 / $195.46** | Probability-weighted cross-check (`20/60/20`): **`$162.41`** |

---

## 1. Executive Valuation Summary

We initiate coverage on **Yum! Brands, Inc. (`NYSE: YUM`)** with a **`Hold`** rating and a **12-month Price Target of `$165.00`**, implying **`-1.2%` price return** (`+0.6%` total return including Yum!'s `$3.00/share`, `1.80%` indicated annual dividend) from the November 27, 2026 closing price of `$166.97`.

Yum! Brands has executed an exceptional strategic pivot in 2026—divesting its lagging Pizza Hut business for `$2.7 billion` gross (`$2,380 million` net cash proceeds; `$1,683 million` pre-tax gain) to refocus strictly on its two elite, `96.7%`-franchised QSR compounding engines (**KFC** and **Taco Bell**, alongside Habit Burger & Grill) powered by its proprietary **Byte by Yum!** AI technology stack (`64%` digital mix). However, following a strong rally to within `1.9%` of its 52-week high (`$170.14`), the market has largely priced in both the Pizza Hut simplification and Taco Bell's rapid Q4 recovery from the July 2026 cyclospora lettuce outbreak. At `$166.97`, YUM trades at **`18.8x` LTM EV / Core EBITDA** (`$54,809M` EV ÷ `$2,915M` LTM Core EBITDA ex-Pizza Hut gain), **`19.1x` FY2027E EV / Core EBITDA** (`$2,875M` clean post-Pizza Hut run-rate), and **`27.2x` FY2027E Diluted EPS** (`$6.13`)—a meaningful premium to the 8-peer global QSR median (`15.9x` LTM EV/EBITDA; `19.1x` Forward P/E). With intrinsic DCF value (`$170.19` Perpetuity Growth; `$164.73` Exit Multiple) and relative comps (`$158.21` blended) converging tightly around the current share price—and a `$1.67 billion` 2027 refinancing wall resetting pandemic-era debt higher alongside `4.94%` 10-year Treasury yields—we view risk/reward as balanced and await a more attractive entry point (`~$140–$145`) or evidence of sustained `9%+` post-Pizza Hut Core Operating Profit acceleration.

All valuation figures reconcile directly to live Excel formulas in `research/companies/YUM/models/YUM_Financial_Model_2026-11-30.xlsx` (`WACC`, `DCF`, `Comparable Companies`, and `Valuation Summary` tabs).

---

## 2. Capital Structure, Diluted Shares & Accounting Treatment

Institutional valuation of Yum! Brands requires four precise balance-sheet and accounting adjustments verified against the Q3 2026 Form 10-Q (filed 2026-11-06) and FY2025 Form 10-K (filed 2026-02-20):

1. **Treasury Stock Method (TSM) Diluted Shares (`271.4M`):** Starting from `268,258,657` (`268.259M`) basic common shares outstanding on the Q3 2026 Form 10-Q cover page (as of October 30, 2026), we add `1.100M` unvested RSUs and PSUs (`$0` strike, 100% dilutive; FY2025 10-K Note 16, p. 94) and `2.048M` net dilutive shares from `5.973M` stock options and SARs outstanding at a `$109.71` weighted-average exercise price (`5.973 - 5.973 × 109.71 / 166.97`), yielding **`271.407M` fully diluted shares** and a Diluted Market Capitalization of **`$45,317M`**.
2. **Financial Debt vs. ASC 842 Operating Leases (`$11,600M` Gross Debt; `$9,492M` Net Debt):** At September 30, 2026, Yum! carried `$2,141M` of Short-Term Borrowings (reflecting `$884M` Feb 2027 Securitization Notes, `$750M` Jun 2027 Subsidiary Senior Notes, and `$484M` springing-maturity Term Loan A reclassification) plus `$9,459M` of Long-Term Debt (`$11,600M` total carrying value, including `$144M` finance leases net of `$53M` debt issuance costs), `$0` Preferred Stock, and `$0` Non-Controlling Interest. Unrestricted Cash & Cash Equivalents surged to **`$2,108M`** following receipt of `$2,380M` in Pizza Hut divestiture proceeds (excluding `$191M` restricted cash held primarily in Taco Bell securitization reserves inside Prepaids & Other Current Assets), yielding **Net Financial Debt of `$9,492M`** and **Current Enterprise Value of `$54,809M`**. Separately, Yum! carries **`$1,257M` of ASC 842 Operating Lease Liabilities** (`~$103M` current + `$1,154M` non-current; `$1,197M` offsetting ROU Asset). Because our GAAP EBITDA and DCF UFCF already expense operating lease rent (`$158M` in FY2025), excluding ASC 842 lease liabilities from EV prevents double-counting.
3. **Exclusion of One-Time `$1,683M` Pizza Hut Divestiture Gain from Year 1 DCF UFCF:** Because the Pizza Hut divestitures did not qualify as discontinued operations under ASC 205-20, Q3 2026 GAAP Operating Profit includes a non-cash **`$1,683M` pre-tax gain**. Because the `$2,380M` cash proceeds from the sale are already sitting inside September 30, 2026 Unrestricted Cash (`$2,108M`, credited directly in our EV-to-Equity bridge), our DCF Year 1 (`FY2026E`) UFCF links strictly to **Core Operating Income Ex-Pizza Hut Gain (`$2,603M`)**, eliminating any double-counting of divestiture proceeds.
4. **Stock-Based Compensation Strictly Expensed & Advertising Pass-Through Transparency:** Stock-Based Compensation (`$70M` in FY2025; `$67M` LTM; `~0.9%` of projected revenue) remains strictly expensed inside GAAP Operating Income, Core EBITDA, and DCF UFCF. Franchise advertising contributions (`$1,796M` FY2025; `$1,818M` LTM) are matched `100%` against franchise advertising expense as zero-margin pass-throughs.

---

## 3. WACC Build (`7.22%`)

We compute Yum! Brands' Weighted Average Cost of Capital on **gross-capitalization weights (`E + D + P`)** per institutional standards (`WACC` tab):

| WACC Component | Symbol | Input / Formula | Value | Primary Source / Rationale |
|---|---|---|---:|---|
| Risk-Free Rate | `Rf` | Live 10Y US Treasury (`^TNX`) | **4.94%** | Yahoo Finance `^TNX` close `4.936%` on 2026-11-27 |
| Equity Beta | `β` | Blume-adjusted 5Y monthly | **0.68** | `[ASSUMPTION]` Yahoo Finance raw 5Y beta `0.527` -> Blume `0.685`, rounded `0.68` |
| Equity Risk Premium | `ERP` | US Implied ERP | **4.50%** | `[ASSUMPTION]` Damodaran / institutional US implied ERP consensus |
| **Cost of Equity** | **`Ke`** | `Rf + β × ERP` | **8.00%** | `4.936% + 0.68 × 4.50% = 7.996%` |
| Pre-Tax Cost of Debt | `Kd` | Blended Marginal Borrowing Yield | **5.40%** | `[ASSUMPTION]` Sep 2025 TB Securitization (`4.82%–5.05%`) + YUM Unsec (`5.38%–5.75%`) |
| Marginal Tax Rate | `t` | Normalized Effective Tax Rate | **22.00%** | `[ASSUMPTION]` Aligned to YUM `21%–23%` ex-Special Items ETR |
| **After-Tax Cost of Debt** | **`Kd(1-t)`** | `5.40% × (1 - 22.0%)` | **4.21%** | `5.40% × 0.78 = 4.212%` |
| Diluted Market Cap (`E`) | `E` | `$166.97 × 271.407M` | `$45,317M` | **79.62%** Gross Capitalization Weight (`E / (E + D + P)`) |
| Gross Financial Debt (`D`) | `D` | Q3 2026 Form 10-Q BS | `$11,600M` | **20.38%** Gross Capitalization Weight (`D / (E + D + P)`) |
| Preferred Stock (`P`) | `P` | Q3 2026 Form 10-Q BS | `$0M` | **0.00%** Weight (Total Weights = `100.00%`) |
| **Weighted Average Cost of Capital** | **`WACC`** | **`We×Ke + Wd×Kd(1-t)`** | **7.22%** | **`79.62% × 7.996% + 20.38% × 4.212% = 7.225%`** |

---

## 4. Discounted Cash Flow (DCF) Valuation

### Base Case Operating & UFCF Projections (`FY2026E–FY2030E`) `[ASSUMPTION]`

All explicit cash flows link live from the integrated 3-statement model (`Income Statement`, `Cash Flow Statement`, `Balance Sheet`) with **SBC strictly expensed** and discounted on a strict **end-of-year (EOY) basis (`t = 1.0, 2.0, 3.0, 4.0, 5.0` and Terminal Value at `t = 5.0`)**:

| UFCF Build ($M, Base Case) | FY2025A | FY2026E | FY2027E | FY2028E | FY2029E | FY2030E | 5Y CAGR |
|---|---:|---:|---:|---:|---:|---:|---:|
| **Total Consolidated Revenues (GAAP)** | $8,214 | $8,448 | $8,339 | $8,948 | $9,560 | $10,166 | **+4.4%** |
| *Memo: Core Revenues Ex-Pizza Hut* | *$7,207* | *$7,739* | *$8,339* | *$8,948* | *$9,560* | *$10,166* | ***+7.1%*** |
| **Core Operating Income (Ex-PH Gain; SBC Exp.)** | $2,574 | $2,603 | $2,625 | $2,937 | $3,262 | $3,594 | **+6.9%** |
| *Core Operating Margin (%)* | *31.3%* | *30.8%* | *31.5%* | *32.8%* | *34.1%* | *35.3%* | *+400 bps* |
| Less: Normalized Cash Taxes on Core EBIT (`22.0%`) | — | ($573) | ($577) | ($646) | ($718) | ($791) | — |
| **NOPAT (EBIAT)** | — | **$2,030** | **$2,047** | **$2,291** | **$2,544** | **$2,803** | — |
| Plus: Total D&A | $206 | $237 | $250 | $268 | $277 | $295 | +7.4% |
| Less: Capital Expenditures | ($371) | ($397) | ($367) | ($376) | ($382) | ($386) | +0.8% |
| Plus / (Less): Change in Net Working Capital | — | ($35) | ($1) | $6 | $6 | $6 | — |
| **Unlevered Free Cash Flow (UFCF)** | — | **$1,835** | **$1,929** | **$2,190** | **$2,445** | **$2,718** | **+10.3%*** |
| *Memo: Core EBITDA Ex-PH Gain (SBC Exp.)* | *$2,780* | *$2,840* | *$2,875* | *$3,205* | *$3,540* | *$3,889* | *+6.9%* |
| *Memo: Core Diluted EPS Ex-PH Gain ($)* | *$5.55* | *$7.39* | *$6.13* | *$7.07* | *$8.14* | *$9.31* | *+10.9%* |

*\*UFCF CAGR shown over explicit 4-year FY2026E–FY2030E horizon (`+10.3%`); Core Operating Income compounds at `+11.0%` CAGR over the clean post-Pizza Hut FY2027E–FY2030E window (exceeding management's `>=8%` algorithm as Taco Bell rebounds and corporate G&A scales down).*

### Terminal Value, Equity Bridge & Diagnostic Disclosure

- **Perpetuity Growth Method (Primary — `60%` target weight):**
  - Terminal Growth Rate `g = 3.00%` (`[ASSUMPTION]`, strictly `< WACC 7.22%` and `<= 3.50%` ceiling, reflecting `~2.5%` global nominal inflation plus `~0.5%` perpetual international franchise unit/pricing power across 151 countries).
  - Undiscounted Perpetuity TV = `$2,718M × 1.0300 / (0.07225 - 0.0300) = $66,264M` (implying `17.0x` FY2030E Core EBITDA).
  - Discounted at strict EOY `t = 5.0` (`1 / 1.07225^5 = 0.7055`): **PV of Terminal Value = `$46,750M`** + **PV of 5-Year Explicit UFCFs = `$8,933M`** -> **Implied Enterprise Value = `$55,684M`**.
  - **TV `%` of EV Diagnostic Disclosure (`84.0%`):** Terminal value accounts for **`84.0%`** of implied EV, above the `50%–70%` mature-company diagnostic benchmark (`validate_dcf.py` informational warning). Consistent with institutional discipline, we do **not** artificially raise WACC or cut `g` to obscure this ratio; rather, `84.0%` reflects the mathematical reality of a `96.7%`-franchised perpetual royalty compounder discounted over a standard 5-year explicit window at `7.22%` WACC (`~4.2%` `WACC - g` spread) with near-zero terminal CapEx reinvestment. We cross-check rigorously against Exit Multiple TV and Trading Comps below.
  - **Enterprise-to-Equity Bridge:** `$55,684M` EV - `$11,600M` Gross Financial Debt + `$2,108M` Unrestricted Cash = **`$46,192M` Implied Equity Value** ÷ `271.407M` TSM diluted shares = **`$170.19/share`** (`+1.9%` vs. `$166.97`).
- **Exit Multiple Method Cross-Check (`0%` target weight; EOY `t = 5.0`):** Applying **`16.5x`** (`[ASSUMPTION]`, modest `+0.6x` premium to 8-peer LTM median `15.9x` reflecting post-Pizza Hut franchise quality) to FY2030E Core EBITDA (`$3,889M`) yields `$64,167M` Undiscounted TV (`$45,271M` PV at `t = 5.0`), `$54,204M` Implied EV, `$44,712M` Implied Equity Value, and **`$164.73/share`**—converging within **`3.2%`** of our Perpetuity Growth DCF (`$170.19`) and confirming an implied perpetuity growth rate of `2.86%`.

### Live-Formula 5×5 DCF Sensitivity Matrix (`WACC × Terminal Growth g`, $/sh)

| WACC \ Terminal `g` | `2.50%` | `2.75%` | **`3.00%` (Base)** | `3.25%` | `3.50%` |
|---|---:|---:|---:|---:|---:|
| **`6.22%` (-100 bps)** | $202.65 | $217.85 | $235.39 | $255.89 | $280.15 |
| **`6.72%` (-50 bps)** | $173.89 | $185.38 | $198.41 | $213.32 | $230.54 |
| **`7.22%` (Base WACC)** | $151.22 | $160.18 | **`$170.19`** | $181.47 | $194.26 |
| **`7.72%` (+50 bps)** | $132.90 | $140.05 | $147.96 | $156.75 | $166.58 |
| **`8.22%` (+100 bps)** | $117.79 | $123.61 | $129.99 | $137.01 | $144.77 |

*DCF Core Sensitivity Range (`±50 bps` WACC and `±25 bps` g around Base): **`$140.05 – $170.19 – $213.32`**. Center cell matches `DCF!C54` identically (`$0.00` check).*

---

## 5. Comparable Company Analysis (8 Global QSR & Franchised Peers)

All peer Enterprise Values are standardized on a **financial-debt basis (excluding ASC 842 operating lease liabilities)** as of November 27, 2026 (`Comparable Companies` tab):

| Company | Ticker | Price ($) | Market Cap ($M) | Net Fin. Debt + NCI ($M) | EV ($M) | LTM Rev ($M) | LTM EBITDA ($M) | EBITDA Margin | EV / LTM Rev | EV / LTM EBITDA | Fwd P / E | Div. Yield |
|---|---|---:|---:|---:|---:|---:|---:|---:|---:|---:|---:|---:|
| McDonald's Corp. | `MCD` | $282.62 | $199,469 | $38,627 | $238,096 | $27,781 | $15,072 | 54.3% | 8.6x | 15.8x | 20.7x | 2.7% |
| Restaurant Brands Intl. | `QSR` | $76.66 | $35,088 | $12,299 | $47,387 | $9,775 | $2,945 | 30.1% | 4.8x | 16.1x | 17.3x | 3.2% |
| Domino's Pizza, Inc. | `DPZ` | $358.30 | $11,787 | $4,657 | $16,444 | $5,066 | $1,077 | 21.3% | 3.2x | 15.3x | 17.4x | 1.9% |
| Chipotle Mexican Grill | `CMG` | $37.32 | $47,209 | ($899) | $46,309 | $12,713 | $2,291 | 18.0% | 3.6x | 20.2x | 28.2x | 0.0% |
| Starbucks Corp. | `SBUX` | $108.80 | $124,043 | $9,420 | $133,463 | $37,911 | $5,680 | 15.0% | 3.5x | 23.5x | 29.2x | 2.3% |
| The Wendy's Company | `WEN` | $8.75 | $1,673 | $2,369 | $4,042 | $2,201 | $456 | 20.7% | 1.8x | 8.9x | 17.6x | 6.4% |
| Wingstop Inc. | `WING` | $156.75 | $4,241 | $1,107 | $5,347 | $730 | $232 | 31.8% | 7.3x | 23.0x | 31.3x | 0.8% |
| Yum China Holdings | `YUMC` | $52.72 | $17,653 | $617 | $18,270 | $12,709 | $1,937 | 15.2% | 1.4x | 9.4x | 15.6x | 1.8% |
| **Maximum** | — | — | — | — | — | — | — | **54.3%** | **8.6x** | **23.5x** | **31.3x** | **6.4%** |
| **75th Percentile** | — | — | — | — | — | — | — | **30.5%** | **5.5x** | **20.9x** | **28.5x** | **2.9%** |
| **Median (8 Peers)** | — | — | — | — | — | — | — | **21.0%** | **3.6x** | **15.9x** | **19.1x** | **2.1%** |
| **25th Percentile** | — | — | — | — | — | — | — | **17.3%** | **2.9x** | **13.8x** | **17.4x** | **1.6%** |
| **Minimum** | — | — | — | — | — | — | — | **15.0%** | **1.4x** | **8.9x** | **15.6x** | **0.0%** |
| **Yum! Brands (Subject)** | **`YUM`** | **$166.97** | **$45,317** | **$9,492** | **$54,809** | **$8,797** | **$2,915*** | **33.1%** | **6.2x** | **18.8x** | **27.2x** | **1.8%** |

*\*YUM LTM EBITDA = `$2,915M` Core EBITDA ex-Pizza Hut divestiture gain (SBC expensed); Forward P/E = `$166.97 ÷ $6.13` FY2027E post-Pizza Hut EPS.*

### Relative Valuation Derivation (Clean Post-Pizza Hut FY2027E Run-Rate)

Because FY2027E is Yum!'s first clean full year without Pizza Hut, we apply justified multiples directly to FY2027E Core EBITDA (`$2,875M`) and FY2027E Diluted EPS (`$6.13`):
- **EV / FY2027E Core EBITDA (`17.5x – 19.0x – 20.5x` `[ASSUMPTION]`):** A `+3.1x` Base premium over the 8-peer LTM median (`15.9x`) is warranted by Yum!'s post-Pizza Hut `96.7%` franchised mix, `34.5%` FY27E Core EBITDA margin (`+1,350 bps` above peer median), and `+6%–7%` global unit growth (faster than MCD `~4%` and QSR `~4.5%`). Implied Share Price: **`$150.37 – $166.27 – $182.16`**.
- **Forward P / E (`22.0x – 24.5x – 27.0x` `[ASSUMPTION]`):** Positioned between MCD (`20.7x`) and high-growth franchisors/fast-casual (`CMG 28.2x`, `WING 31.3x`), reflecting Yum!'s `+10%–12%` post-Pizza Hut levered EPS compounding algorithm. Implied Share Price: **`$134.81 – $150.14 – $165.46`**.
- **Blended Trading Comps (50% EV/EBITDA + 50% Fwd P/E; `40%` target weight):** **`$142.59 – $158.21 – $173.81`**. *(Precedent M&A transactions are omitted from target weighting [`0%`] because Yum! is a `$45B` acquirer/divestor with no near-term takeover catalyst.)*

---

## 6. Valuation Reconciliation, Target Price & Scenario Analysis

### Blended 12-Month Price Target Reconciliation (`Valuation Summary` Tab)

| Valuation Methodology | Low ($/sh) | Base ($/sh) | High ($/sh) | Weight | Weighted Base ($/sh) |
|---|---:|---:|---:|---:|---:|
| **DCF Analysis — Perpetuity Growth (Primary)** | $140.05 | **$170.19** | $213.32 | **60%** | **$102.12** |
| **Trading Comps — Blended (50% EV/EBITDA, 50% P/E)** | $142.59 | **$158.21** | $173.81 | **40%** | **$63.28** |
| *DCF Analysis — Exit EV/EBITDA Multiple (Cross-Check)* | *$140.71* | *$164.73* | *$191.50* | *0%* | *$0.00* |
| *52-Week Trading Range (Market Reference)* | *$134.26* | *$166.97* | *$170.14* | *0%* | *$0.00* |
| **Blended 12-Month Price Target (Unrounded / Rounded)** | **$141.07** | **$165.40 -> $165.00** | **$197.52** | **100%** | **$165.40** |

At our **`$165.00` 12-month Price Target** (`-1.2%` price return; `+0.6%` total return incl. `1.80%` dividend yield -> **`Hold`** rating), Yum! Brands would trade at **`18.9x` FY2027E EV / Core EBITDA** (`$54,274M` target EV ÷ `$2,875M`) and **`26.9x` FY2027E Diluted EPS** (`$6.13`).

### Scenario Analysis & Probability-Weighted Cross-Check (`20% Bear / 60% Base / 20% Bull`)

| Scenario (Model `Case` Switch) | Prob. | FY25–30E Rev CAGR | FY30E Core EBIT Mgn | FY30E Core EPS | Implied Value ($/sh) | Weighted Contrib. | Key Fundamental Drivers `[ASSUMPTION]` |
|---|---:|---:|---:|---:|---:|---:|---|
| **Bear Case (`Case = 1`)** | 20% | +1.6% | 32.5% | $6.85 | **$120.39** | $24.08 | China deflation (`+4%` KFC rev), U.S. beef/traffic drag (`14.8%` rest. margin), `g=2.25%` (`Sell`) |
| **Base Case (`Case = 2`)** | 60% | +4.4% | 35.3% | $9.31 | **$165.40** | $99.24 | Post-PH `+7.1%` core rev CAGR, Taco Bell recovery, `13.8%->12.6%` G&A, `g=3.00%` (`Hold`) |
| **Bull Case (`Case = 3`)** | 20% | +6.1% | 37.2% | $11.25 | **$195.46** | $39.09 | KFC `+9–10%` int'l surge, Voice AI check lift (`19.8%` rest. margin), `g=3.25%` (`Buy`) |
| **Probability-Weighted Expected Value** | **100%** | — | — | — | — | **$162.41** | Aligns tightly (`-1.6%`) with `$165.00` rounded Price Target |

---

## 7. Key Catalysts & Risks to Price Target

### Upcoming Catalysts (Next 12 Months)
1. **Q4 FY2026 Earnings & FY2027E Clean "New Yum!" Guidance (Early February 2027):** First full quarter entirely free of Pizza Hut; validates Taco Bell's post-cyclospora U.S. SSS rebound (`+2%–4%`), Taco Bell restaurant margins (`21.5%–23.5%` guided), and post-divestiture corporate G&A run-rate.
2. **2027 Debt Refinancing & Capital Deployment Execution (Q1–Q2 2027):** Addressing `$884M` Feb 2027 Taco Bell Securitization Notes and `$750M` Jun 2027 Subsidiary Notes (eliminating the Term Loan A springing maturity) while deploying remaining `$3.85B` buyback authorization.
3. **KFC Brand Refresh & Voice AI Milestone (`1,500+` Stores by YE 2026 / Top 20 Markets 2027):** Evidence that KFC's boneless/sauces/beverage menu stabilizes KFC U.S. (`-6%` Q3) and that Voice AI (`+1.5%` sales lift) expands into KFC drive-thrus.
4. **Yum China Store Growth & KFC China Royalty Acceleration (Quarterly 2027):** Monitoring Yum China's `>2,400` annual net new store pace and any trigger of A&R MLA financial growth incentives.

### Key Upside & Downside Risks to Target
- **Upside Risks (Could Upgrade to `Buy`):** Faster corporate G&A elimination post-Pizza Hut (`<12.0%` of revenue by FY28E), Taco Bell U.S. SSS re-accelerating back above `+6%` on Voice AI + Live Más Café, or a pullback in the 10-year Treasury yield (`-50 bps` WACC adds `+$28.22/share` to DCF value!).
- **Downside Risks (Could Downgrade to `Sell`):** Renewed China consumer deflation / RMB devaluation, persistent U.S. QSR value wars eroding Taco Bell margins below `21%`, or `10Y UST >5.4%` lifting refinancing spreads on `$3.7B` of 2027–2028 maturities (`+50 bps` WACC reduces DCF value by `-$22.23/share`).

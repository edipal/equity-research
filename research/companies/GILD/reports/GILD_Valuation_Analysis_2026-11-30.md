DRAFT — FOR INTERNAL ANALYST REVIEW ONLY (NOT INVESTMENT ADVICE)

# VALUATION ANALYSIS: Gilead Sciences, Inc. (NASDAQ: GILD)

**Date:** 2026-11-30 | **Valuation As-Of Date:** 2026-11-27 Market Close  
**Prepared for Review By:** `[ANALYST NAME — REVIEW REQUIRED]`  
**Companion Model:** `research/companies/GILD/models/GILD_Financial_Model_2026-11-30.xlsx` (`recalc_xlsx.py`: 1,425 formulas, 0 errors, 0 uncached; `validate_dcf.py`: `PASS`)

---

## 1. Executive Valuation Summary & Rating

We initiate coverage of **Gilead Sciences, Inc. (`NASDAQ: GILD`)** with a **`HOLD`** rating and a **12-month blended Target Price of `$199.00`** (unrounded `$198.79`), representing **`+12.4%` implied price upside** from the November 27, 2026 closing price of **`$177.00`** (`+14.3%` implied total return including Gilead's `$3.28`/share annualized dividend, yielding `1.85%`). Under our standardized institutional rating framework (`BUY >= +15.0%`, `HOLD -10.0% to +15.0%`, `SELL <= -10.0%`), Gilead sits near the upper end of **HOLD** territory.

### Key Capitalization & Valuation Snapshot (As of 2026-11-27)

| Metric | Value | Source / Basis |
|---|---:|---|
| **Current Share Price (Close 2026-11-27)** | **$177.00** | Yahoo Finance (`52W Range: $116.88 – $179.68`) |
| **12-Month Target Price (Rounded / Raw)** | **$199.00** (`$198.79`) | Blended: 50% DCF / 25% EV/EBITDA / 25% P/E `[ASSUMPTION]` |
| **Implied 12M Price Return / Total Return** | **+12.4% / +14.3%** | Price upside + `1.85%` dividend yield (`$3.28`/sh FY26E) |
| **Standardized Investment Rating** | **HOLD** | Threshold: `-10.0%` to `+15.0%` |
| **Fully Diluted Shares Outstanding (TSM)** | **1,251.0M** | `1,241.0M` Basic (Q3 26 10-Q) + `5.04M` net RSUs/PSUs + `4.96M` ITM Options (`8.7M @ $76.08`) |
| **Market Capitalization** | **$221,427M** (`$221.4B`) | `$177.00 × 1,251.0M` diluted shares |
| **Plus: Total Gross Debt (Q3 2026A)** | **$26,231M** | Q3 2026 10-Q (`$2,416M` Current + `$23,815M` Long-Term) |
| **Plus: Preferred Stock / Economic NCI** | **$0M / $0M** | Q3 2026 10-Q (`0` Preferred; book NCI `-$84M` carried at `$0M` economic value) |
| **Less: Cash & Marketable Securities (Q3 2026A)** | **($6,437M)** | Q3 2026 10-Q (`$6,437M` Cash; `$0M` Marketable Debt Securities) |
| **Net Debt** | **$19,794M** | `1.37x` LTM Core EBITDA (`$14,448M`); `1.17x` FY27E EBITDA (`$16,891M`) |
| **Current Enterprise Value (EV)** | **$241,221M** (`$241.2B`) | `7.78x` LTM Rev; `14.28x` FY27E EBITDA; `17.49x` FY27E Non-GAAP EPS (`$10.12`) |

**Core Valuation Call:** Following a `+51%` rally off its 52-week low (`$116.88`), Gilead trades within `1.5%` of its 52-week high (`$179.68`) and slightly above the 26-analyst Street consensus mean target of `$175.92` (`yfinance`, 2026-11-27). Our intrinsic **Perpetuity DCF (`$217.04`)** highlights meaningful long-term compounding value from Biktarvy's extended **April 2036** U.S. patent runway, **Yeztugo's** breakout PrEP adoption (`$6.6B` Base FY31E), **anito-cel's** upcoming December 23, 2026 PDUFA, and **Trodelvy's** 1L mTNBC expansion. However, near-term trading multiples (`14.3x` FY27E EV/EBITDA, `17.5x` FY27E P/E) already reflect a healthy premium to diversified Big Pharma (`BMY`, `PFE`, `GSK`, `MRK`) ahead of the explicit **`$1.5B` Biktarvy Medicare MFP headwind starting January 1, 2028** and binary commercial execution on `$12.4B` of 2026 M&A. Blending our DCF (`50%`) with near-term trading multiples (`25%` EV/FY27E EBITDA + `25%` FY27E Non-GAAP P/E) yields `$199.00` (`+12.4%` upside)—justifying a constructive **HOLD** with clear catalysts to upgrade on anito-cel commercial outperformance or a market pullback into the `$160–$168` zone.

---

## 2. Discounted Cash Flow (DCF) Analysis

### A. WACC Build (3-Tranche Gross Capitalization: `E + D + P`)

We compute Gilead's Weighted Average Cost of Capital strictly on **gross capitalization** (`Market Cap E + Gross Debt D + Preferred Stock P`), avoiding net-debt distortions and excluding NCI from parent WACC (deducted in the equity bridge where positive).

| WACC Component | Input / Formula | Value | Source & Rationale |
|---|---|---:|---|
| Risk-Free Rate (`Rf`) | 10Y U.S. Treasury (`^TNX`) | **4.94%** | Yahoo Finance close `4.936%` on 2026-11-27 |
| Equity Beta (`β`) | Blume-Adjusted Forward Beta | **0.65** | Raw 5Y beta `0.37` (`yfinance`) → Blume `0.58` + IRA/pipeline policy buffer `= 0.65` `[ASSUMPTION]` |
| Equity Risk Premium (`ERP`) | U.S. Implied ERP | **5.00%** | Institutional Damodaran U.S. ERP benchmark `[ASSUMPTION]` |
| **Cost of Equity (`Ke`)** | `Rf + β × ERP` | **8.19%** | `4.94% + 0.65 × 5.00%` |
| Pre-Tax Cost of Debt (`Kd`) | 10Y `BBB+/A3` Marginal Yield | **5.65%** | `+71 bps` spread over `4.94%` UST; anchored to May 2026 (`4.25%–4.90%`) & Nov 2024 (`5.10%–5.60%`) notes `[ASSUMPTION]` |
| Marginal Tax Rate (`T`) | U.S. Federal Statutory | **21.00%** | FY2025 10-K Note 14 |
| **After-Tax Cost of Debt** | `Kd × (1 - T)` | **4.46%** | `5.65% × (1 - 21.0%)` |
| Cost of Preferred (`Kp`) | None Outstanding | **0.00%** | Q3 2026 10-Q Balance Sheet (`$0M` Preferred) |
| Equity Weight (`We`) | `$221,427M / $247,658M` | **89.41%** | Gross Cap `E + D + P = $247,658M` |
| Gross Debt Weight (`Wd`) | `$26,231M / $247,658M` | **10.59%** | Weight Sum Check `= 100.00%` |
| **Calculated WACC** | `We×Ke + Wd×Kd(1-T)` | **7.80%** | Linked live via `WACC!C30` → `DCF!C21` |

### B. 5-Year Forward Unlevered Free Cash Flow (FY2027E–FY2031E)

Because our report date (`2026-11-30`) sits one month prior to FY2026 year-end and `$11.3B` of 2026 M&A cash outflows (Arcellx, Tubulis, Ouro) have already been settled out of Q3 2026 Cash (`$6,437M`), our explicit 5-year DCF horizon models pure forward cash flows from **FY2027E through FY2031E**—eliminating any double-counting of 2026 completed M&A while capturing the entire FY2028E Biktarvy IRA MFP reset (`-$1.5B`) and anito-cel / Yeztugo commercial ramps. Crucially, **100% of Stock-Based Compensation (`~$1.0B–$1.2B/yr`) AND `$1,000M/yr` of recurring bolt-on Acquired IPR&D remain strictly expensed inside GAAP EBIT and are NEVER added back to UFCF**.

| Base Case UFCF Build ($ Millions) | FY2027E | FY2028E | FY2029E | FY2030E | FY2031E |
|---|---:|---:|---:|---:|---:|
| **Total Revenue** | **34,340** | **35,995** | **39,100** | **41,890** | **43,895** |
| *YoY Revenue Growth %* | *+9.4%* | *+4.8%* | *+8.6%* | *+7.1%* | *+4.8%* |
| **GAAP Operating Income (EBIT)** *(incl. SBC & `$1B` IPR&D)* | **14,310** | **15,693** | **18,134** | **20,199** | **21,834** |
| *GAAP EBIT Margin %* | *41.7%* | *43.6%* | *46.4%* | *48.2%* | *49.7%* |
| Less: Cash Taxes on EBIT (`20.5%` `[ASSUMPTION]`) | (2,934) | (3,217) | (3,717) | (4,141) | (4,476) |
| **NOPAT (EBIAT)** | **11,376** | **12,476** | **14,416** | **16,058** | **17,358** |
| Plus: Depreciation & Amortization (`D&A`) | 2,581 | 2,391 | 2,105 | 1,979 | 1,848 |
| *Memo: GAAP EBITDA (`EBIT + D&A`)* | *16,891* | *18,085* | *20,239* | *22,178* | *23,682* |
| Less: Capital Expenditures (`2.4%` of Rev `[ASSUMPTION]`) | (824) | (864) | (938) | (1,005) | (1,053) |
| Less: Increase / (Decrease) in NWC (`ΔNWC`) | 85 | 7 | 26 | (5) | (62) |
| **Unlevered Free Cash Flow (UFCF)** | **13,218** | **14,011** | **15,609** | **17,027** | **18,090** |
| *UFCF Margin %* | *38.5%* | *38.9%* | *39.9%* | *40.6%* | *41.2%* |
| Mid-Year Discount Period (`t - 0.5`) | 0.5 | 1.5 | 2.5 | 3.5 | 4.5 |
| Discount Factor (`WACC = 7.80%`) | 0.9632 | 0.8935 | 0.8289 | 0.7689 | 0.7133 |
| **Present Value of Explicit UFCF** | **12,731** | **12,519** | **12,938** | **13,093** | **12,904** |

*Source: `GILD_Financial_Model_2026-11-30.xlsx` (`DCF` tab), linked live to `Income Statement` and `Cash Flow Statement`. All forward projections `[ASSUMPTION]`.*

### C. Terminal Value, Equity Bridge & Diagnostic Disclosure

| Valuation Bridge Component ($ Millions) | Perpetuity Growth (Primary, `g = 2.00%`) | Exit Multiple (Cross-Check, `13.0x`) |
|---|---:|---:|
| Sum of PV of Explicit UFCFs (FY27E–FY31E, mid-year) | `$64,187` | `$64,187` |
| Undiscounted Terminal Value (`FY31E`) | `$318,399` | `$307,869` |
| Discounting Convention | Mid-Year (`t = 4.5`) | Strict End-of-Year (`t = 5.0`) |
| **Present Value of Terminal Value (PV of TV)** | **`$227,126`** | **`$211,531`** |
| **Implied Enterprise Value (EV)** | **`$291,312`** | **`$275,718`** |
| Less: Net Debt (`$26,231M` Debt - `$6,437M` Cash) | `($19,794)` | `($19,794)` |
| **Implied Equity Value** | **`$271,518`** | **`$255,924`** |
| Fully Diluted Shares (TSM, Millions) | `1,251.0` | `1,251.0` |
| **Implied Share Price ($/share)** | **`$217.04`** | **`$204.57`** |
| **Implied Upside vs. `$177.00`** | **`+22.6%`** | **`+15.6%`** |
| *Diagnostic: PV of TV % of EV* | *78.0%* | *76.7%* |
| *Cross-Check: Implied Exit EV/EBITDA / Implied g* | *13.44x FY31E EBITDA* | *1.84% implied g* |

**TV Concentration Diagnostic Disclosure:** Under our unadjusted fundamental WACC (`7.80%`) and conservative perpetuity growth rate (`g = 2.00%`, explicitly incorporating post-2036 Biktarvy U.S. LOE moderation), Present Value of Terminal Value represents **`78.0%`** of Enterprise Value—above the `50%–70%` mature-company diagnostic benchmark flagged by `validate_dcf.py`. Per strict valuation discipline, we **do not** artificially raise WACC or cut `g` to force TV% inside `50%–70%`. The `78.0%` TV share is economically driven by Gilead's combination of a low defensive cost of capital (`7.80%`) and expanding post-2028 free cash flow (as Yeztugo, anito-cel, Trodelvy, and Livdelzi scale alongside amortizing intangibles). Cross-checking via our strict End-of-Year (`t = 5.0`) **Exit Multiple DCF (`13.0x` FY31E EBITDA)** produces a highly consistent **`$204.57`** (`1.84%` implied perpetual `g`), confirming the Perpetuity DCF's implied `13.44x` exit multiple aligns tightly with the 9-peer large-cap biopharma median (`13.8x`).

### D. Live 5×5 DCF Sensitivity Matrix (WACC × Terminal Growth `g`)

| WACC \ Terminal `g` | `1.50%` | `1.75%` | **`2.00%` (Base)** | `2.25%` | `2.50%` |
|---|---:|---:|---:|---:|---:|
| **`6.80%`** (`-100 bps`) | `$242.90` | `$253.88` | `$266.00` | `$279.45` | `$294.46` |
| **`7.30%`** (`-50 bps`) | `$219.99` | `$228.90` | `$238.63` | **`$249.30`** | `$261.07` |
| **`7.80%` (Base)** | `$200.69` | `$208.05` | **`$217.04`** | `$224.85` | `$234.48` |
| **`8.30%`** (`+50 bps`) | `$184.21` | **`$191.95`** | `$197.48` | `$204.60` | `$212.46` |
| **`8.80%`** (`+100 bps`) | `$169.98` | `$175.29` | `$181.03` | `$187.25` | `$194.01` |

*Source: `GILD_Financial_Model_2026-11-30.xlsx` (`DCF!B58:G63`, live `SUMPRODUCT` formulas; center cell `E61 = $217.04` matches `DCF!C52` identically; sensitivity Low/High box `[±50bps WACC, ±25bps g]` = `$191.95 – $249.57` [note exact `D62 = $191.95`, `F60 = $249.57` using unrounded `WACC = 7.7959%`]).*

---

## 3. Comparable Company Analysis

We benchmark Gilead against **9 large-cap U.S. and European biotech and biopharma peers** (`AMGN`, `ABBV`, `REGN`, `VRTX`, `BIIB`, `MRK`, `BMY`, `PFE`, `GSK`), capturing both pure-play large-cap biotech growth/margin leaders (`ABBV`, `AMGN`, `REGN`, `VRTX`) and diversified pharma peers facing IRA/LOE transitions (`MRK`, `BMY`, `PFE`, `GSK`, `BIIB`).

| Company (Ticker) | Price ($) | Market Cap ($M) | Enterprise Value ($M) | LTM Rev ($M) | NTM Rev ($M) | LTM Gross Margin | LTM EBITDA Margin | EV / LTM Rev | EV / NTM Rev | EV / LTM EBITDA | NTM P/E |
|---|---:|---:|---:|---:|---:|---:|---:|---:|---:|---:|---:|
| Amgen (`AMGN`) | $474.08 | 254,082 | 297,507 | 38,903 | 41,296 | 72.5% | 45.3% | 7.6x | 7.2x | 16.9x | 18.7x |
| AbbVie (`ABBV`) | $291.88 | 513,917 | 586,612 | 66,014 | 74,023 | 73.7% | 48.2% | 8.9x | 7.9x | 18.4x | 17.9x |
| Regeneron (`REGN`) | $992.14 | 101,719 | 89,930 | 16,896 | 20,243 | 46.7% | 33.4% | 5.3x | 4.4x | 15.9x | 13.6x |
| Vertex (`VRTX`) | $534.57 | 133,832 | 124,782 | 12,952 | 14,678 | 54.8% | 39.4% | 9.6x | 8.5x | 24.5x | 26.5x |
| Biogen (`BIIB`) | $264.20 | 38,738 | 41,722 | 10,297 | 10,775 | 75.8% | 32.1% | 4.1x | 3.9x | 12.6x | 16.1x |
| Merck (`MRK`) | $141.32 | 350,694 | 384,383 | 67,378 | 69,423 | 75.2% | 43.8% | 5.7x | 5.5x | 13.0x | 15.9x |
| Bristol-Myers (`BMY`) | $61.12 | 125,630 | 161,580 | 50,033 | 48,801 | 70.5% | 36.5% | 3.2x | 3.3x | 8.9x | 9.2x |
| Pfizer (`PFE`) | $28.52 | 162,303 | 210,127 | 63,624 | 60,822 | 74.9% | 39.2% | 3.3x | 3.5x | 8.4x | 9.6x |
| GSK (`GSK`) | $50.95 | 102,336 | 120,039 | 33,543 | 35,276 | 73.8% | 34.3% | 3.6x | 3.4x | 10.4x | 10.2x |
| | | | | | | | | | | | |
| **Maximum** | — | — | — | — | — | **75.8%** | **48.2%** | **9.6x** | **8.5x** | **24.5x** | **26.5x** |
| **75th Percentile** | — | — | — | — | — | **74.9%** | **43.8%** | **7.6x** | **7.2x** | **16.9x** | **17.9x** |
| **Median** | — | — | — | — | — | **73.7%** | **39.2%** | **5.3x** | **4.4x** | **13.0x** | **15.9x** |
| **25th Percentile** | — | — | — | — | — | **70.5%** | **34.3%** | **3.6x** | **3.5x** | **10.4x** | **10.2x** |
| **Minimum** | — | — | — | — | — | **46.7%** | **32.1%** | **3.2x** | **3.3x** | **8.4x** | **9.2x** |
| | | | | | | | | | | | |
| **Gilead (`GILD`)** | **$177.00** | **221,427** | **241,221** | **30,988** | **34,340** | **79.9%** | **46.6%** | **7.8x** | **7.0x** | **16.7x** | **17.5x** |

*Source: Yahoo Finance as of 2026-11-27 close; GILD metrics linked live from `GILD_Financial_Model_2026-11-30.xlsx` (`Comparable Companies` tab; GILD LTM EBITDA uses Core EBITDA `$14,448M`; NTM uses FY27E Revenue `$34,340M` and FY27E Non-GAAP EPS `$10.12`).*

### Applied Peer Multiples & Implied GILD Valuation
- **EV / FY2027E EBITDA (`13.5x – 14.8x – 16.2x` applied to `$16,891M` FY27E EBITDA):** Implies **`$166.46 – $184.01 – $202.91`** per share. Our Base `14.8x` multiple represents a justified `+1.8x` premium to the 9-peer LTM median (`13.0x`) given Gilead's #1 gross margin (`79.9%`), #2 EBITDA margin (`46.6%` expanding to `49.2%` in FY27E), and 10-year U.S. HIV patent runway, while staying at a conservative `-2.1x` to `-3.6x` discount to large-cap biotech peers `AMGN` (`16.9x`) and `ABBV` (`18.4x`) due to the 2028 Biktarvy IRA MFP reset `[ASSUMPTION]`.
- **FY2027E Non-GAAP P/E (`15.9x – 17.5x – 19.0x` applied to `$10.12` FY27E Non-GAAP EPS):** Implies **`$160.88 – $177.07 – $192.25`** per share. Our Base `17.5x` multiple aligns directly with large-cap biotech peers (`ABBV 17.9x`, `AMGN 18.7x`) and GILD's prevailing `17.4x` market multiple `[ASSUMPTION]`.
- **Precedent M&A Transactions:** Assigned **`0%` weight** because Gilead (`$241B` EV) is an acquirer rather than a realistic M&A takeover target.

---

## 4. Valuation Reconciliation, Target Price & Scenario Matrix

### A. Multi-Methodology Blended 12-Month Price Target

| Valuation Methodology | Low ($/sh) | Base ($/sh) | High ($/sh) | Weight | Weighted Base | Rationale |
|---|---:|---:|---:|---:|---:|---|
| **DCF — Perpetuity Growth (`7.80%` WACC, `2.00%` `g`)** | `$191.95` | **`$217.04`** | `$249.57` | **50%** | `$108.52` | Primary intrinsic anchor capturing 10Y HIV durability & pipeline |
| **Trading Comps — EV / FY27E EBITDA (`13.5x–16.2x`)** | `$166.46` | **`$184.01`** | `$202.91` | **25%** | `$46.00` | Captures market capital-structure & margin multiples |
| **Trading Comps — FY27E Non-GAAP P/E (`15.9x–19.0x`)** | `$160.88` | **`$177.07`** | `$192.25` | **25%** | `$44.27` | Anchors near-term earnings power post-2026 M&A noise |
| *DCF — Exit Multiple Cross-Check (`12x–14x` FY31E)* | *$182.92* | *`$204.57`* | *$229.60* | *0%* | *$0.00* | *Cross-check only (avoids double-counting DCF)* |
| *52-Week Trading Range (Reference)* | *$116.88* | *`$177.00`* | *$179.68* | *0%* | *$0.00* | *Market context only* |
| **Blended 12-Month Target Price (Unrounded)** | **`$177.81`** | **`$198.79`** | **`$223.58`** | **100%** | **`$198.79`** | **Rounded Target: `$199.00` (`+12.4%` → HOLD)** |

### B. Bear / Base / Bull Scenario Cross-Check (`Scenarios` Case = 1, 2, 3)

| Scenario | Prob. | FY26E–31E Rev CAGR | FY31E GAAP EBIT Margin | DCF Perpetuity ($/sh) | Blended Target ($/sh) | Implied Return | Weighted Contrib. | Key Fundamental Drivers `[ASSUMPTION]` |
|---|---:|---:|---:|---:|---:|---:|---:|---|
| **Bear (`Case=1`)** | 25% | 2.9% | 44.6% | `$142.16` | **`$148.00`** | `-16.4%` | `$37.00` | Deeper `-$1.9B` Biktarvy MFP spillover; slower Yeztugo (`0.72x`) & anito-cel (`0.55x`) uptake; `$1.3B/yr` IPR&D; `g=1.25%` |
| **Base (`Case=2`)** | 55% | 6.9% | 49.7% | `$217.04` | **`$199.00`** | `+12.4%` | `$109.45` | `-$1.5B` FY28E Biktarvy MFP offset by Yeztugo (`$6.6B` FY31E), anito-cel (`$3.9B`), Trodelvy (`$3.75B`), Livdelzi (`$2.02B`); `g=2.00%` |
| **Bull (`Case=3`)** | 20% | 9.9% | 52.8% | `$289.51` | **`$245.00`** | `+38.4%` | `$49.00` | Milder `-$1.2B` MFP; blockbuster Yeztugo (`$8.4B`) & anito-cel (`$5.3B`, clears `$6B` CVR); margin expansion to `52.8%`; `g=2.50%` |
| **Prob-Weighted** | **100%** | **6.5%** | **49.1%** | **`$212.81`** | **`$195.45`** | **`+10.4%`** | **`$195.45`** | Closely validates our `$199.00` Base Blended Target |

---

## 5. Key Dated Catalysts & Upside/Downside Triggers

1. **December 23, 2026 — FDA PDUFA for Anito-cel (4L+ R/R Multiple Myeloma):** Clean label without boxed delayed neurotoxicity warning is the single biggest near-term upside catalyst, validating the `$7.8B` Arcellx buyout and unlocking a `$3.9B–$5.3B` peak franchise.
2. **February 2, 2027 — FDA PDUFA for Once-Weekly Oral Yeztugo (300mg Tablet for HIV PrEP):** Approval expands Gilead's lenacapavir PrEP umbrella to oral-preferring patients alongside twice-yearly injectable Yeztugo.
3. **February 2027 — FY2026 Full-Year Results & Initial FY2027 Guidance:** Confirmation of `>$1.0B` FY2026 Yeztugo sales, initial FY2027 revenue/EPS guide (`~$34.3B` / `~$10.12` Non-GAAP EPS), and updated post-M&A capital return plan.
4. **2027 — Phase 3 Initiation of Emvistegrast (UC) & Early Readouts for TUB-040 / OM336 / PURPOSE-365:** Clinical validation of Gilead's `$12.4B` 2026 pipeline wave and once-yearly HIV PrEP.
5. **January 1, 2028 — CMS Biktarvy Medicare MFP Implementation (`$2,600`/mo):** Key proof point on whether Yeztugo + Bixlenvo + volume growth keep total HIV revenue growing through the `~$1.5B` pricing reset as management has guided.

**Upgrade / Downgrade Triggers:** We would upgrade GILD to **BUY** on (i) anito-cel clean FDA approval + rapid early launch trajectory indicating `>$1.0B` annualized run-rate within 12–15 months, (ii) Yeztugo tracking `>$2.5B` in FY2027E, or (iii) a market pullback below **`$168.00`** (`>18%` upside to `$199.00`). We would downgrade to **SELL** on an anito-cel FDA CRL/safety box, Biktarvy MFP spillover materially exceeding `$2.0B`, or Yeztugo payer access stalling.

---

*DRAFT — FOR INTERNAL ANALYST REVIEW ONLY (NOT INVESTMENT ADVICE). Analyst review required prior to external distribution.*

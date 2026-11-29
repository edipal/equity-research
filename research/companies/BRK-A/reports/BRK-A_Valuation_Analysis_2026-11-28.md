DRAFT — FOR INTERNAL ANALYST REVIEW ONLY (NOT INVESTMENT ADVICE)

# VALUATION ANALYSIS: BERKSHIRE HATHAWAY INC. (`NYSE: BRK-A` / `BRK-B`)

- **Date:** November 28, 2026
- **Prepared for Review By:** `[ANALYST NAME — REVIEW REQUIRED]`
- **Rating:** **HOLD** *(Standardized Scale: Buy >= +15.0% | Hold -10.0% to +15.0% | Sell <= -10.0%)*
- **12-Month Target Price:** **USD 861,000** per Class A Share (`BRK-A`) | **USD 574.00** per Class B Share (`BRK-B`)
- **Current Market Price (Nov 27, 2026 Close):** **USD 872,790** (`BRK-A`) | **USD 580.79** (`BRK-B`)
- **Implied 12-Month Return:** **-1.4%** (`BRK-A`) / **-1.2%** (`BRK-B`)
- **Valuation Range (Bear / Base / Bull):** **USD 762,187** (-12.7%) | **USD 860,727** (-1.4%) | **USD 960,708** (+10.1%) per Class A Share (**USD 508.12 / USD 573.82 / USD 640.47** per Class B Share)
- **Model File:** `research/companies/BRK-A/models/BRK-A_Financial_Model_2026-11-28.xlsx` *(1,522 live formulas; `recalc_xlsx.py` PASS, 0 errors, 0 uncached; `validate_dcf.py` PASS, 0 errors)*

---

## 1. EXECUTIVE VALUATION SUMMARY & INVESTMENT STANCE

We initiate coverage on **Berkshire Hathaway Inc. (`BRK-A` / `BRK-B`)** with a **HOLD** rating and a 12-month target price of **USD 861,000 per Class A share** (**USD 574.00 per Class B share**), representing **-1.4% implied return** from the November 27, 2026 closing price of USD 872,790 (`BRK-B`: USD 580.79). Our valuation blends four mutually reinforcing methodologies anchored to Berkshire's unique conglomerate structure: **Two-Column Sum-of-the-Parts (`SOTP`, 40% weight)**, **Operating Business + Float-Return DCF (`30%` weight)**, **Forward Price-to-Book (`20%` weight)**, and **Forward Operating P/E (`10%` weight)**, with **Exit-Multiple DCF (`0%` weight)** as an independent cross-check.

Berkshire Hathaway possesses an extraordinary economic moat (`4.8–5.0/5.0`), fortified by USD 761.4 billion in GAAP shareholders' equity, USD 352.3 billion in net Insurance & Other cash and U.S. Treasury Bills (plus USD 4.7 billion at BNSF/BHE), USD 335.5 billion in marketable equity securities, and USD 178.5 billion in negative-cost insurance float (Q3 2026 Form 10-Q, filed November 9, 2026). Moreover, CEO Greg Abel's inaugural year in 2026 has decisively validated management continuity—closing USD 16.2 billion in tangible-asset acquisitions (**OxyChem** and **Taylor Morrison**), resuming USD 14.4 billion of 9M 2026 share repurchases (including USD 9.6 billion in Q3 2026 at an average Class A price of ~USD 751,342), and growing 9M 2026 Operating Earnings 8.0% YoY to USD 37.03 billion. However, following a sharp ~16% rally above Q3 2026's repurchase levels, `BRK-A` now trades at **1.63x Q3 2026 Book Value** (USD 536,590/sh; versus its 10-year historical average of ~1.42x) and **26.2x LTM Operating EPS** (USD 32,921/sh on weighted average shares / USD 33,349/sh on ending Oct 28 shares). At current prices, Berkshire's valuation closely reflects intrinsic value, leaving limited 12-month multiple expansion upside. We view pullbacks toward **USD 740,000–760,000 (`BRK-B`: USD 493–507)**—directly aligned with Greg Abel's Q3 2026 buyback floor and ~1.30x–1.35x forward book value—as an attractive long-term entry zone.

### Multi-Methodology Valuation Reconciliation

| Methodology | Weight | Low (`BRK-A`) | Base (`BRK-A`) | High (`BRK-A`) | Base (`BRK-B`) | Weighted Base (`BRK-A`) | Key Anchor / Basis `[ASSUMPTION]` |
|---|---:|---:|---:|---:|---:|---:|---|
| **Two-Column SOTP** | 40% | $752,711 | $857,033 | $930,557 | $571.36 | $342,813 | Col 1 Net Investments ($495.1B) + Col 2 Op Subs ($718.8B) |
| **Operating DCF (Perpetuity)** | 30% | $774,513 | $871,377 | $1,019,944 | $580.92 | $261,413 | WACC 7.73%, g 3.00%, ±50bps sensitivity range |
| **Forward Price / Book (P/B)** | 20% | $775,840 | $862,045 | $948,249 | $574.70 | $172,409 | 1.35x / 1.50x / 1.65x FY2027E BVPS ($574,697) |
| **Forward Operating P/E** | 10% | $735,805 | $840,920 | $928,516 | $560.61 | $84,092 | 21.0x / 24.0x / 26.5x FY2027E Operating EPS ($35,038) |
| **DCF Exit Multiple (Cross-Check)** | 0% | $786,290 | $854,663 | $923,037 | $569.78 | $0 | 13.5x FY2031E Op EBITDA ($71.9B), EOY discounted |
| **Blended Intrinsic Value** | **100%** | **$762,187** | **$860,727** | **$960,708** | **$573.82** | **$860,727** | **Rounded 12M Target: $861,000 (`BRK-B`: $574.00)** |

*Source: Cached model outputs from `BRK-A_Financial_Model_2026-11-28.xlsx` (`Valuation Summary` tab); share count 1,416,346.4 equivalent Class A shares as of Oct 28, 2026 (Q3 2026 Form 10-Q Cover).*

---

## 2. TWO-COLUMN SUM-OF-THE-PARTS (SOTP) VALUATION (40% WEIGHT)

Berkshire's balance sheet and operating subsidiaries are best valued via a clean **"Two-Column" SOTP** that strictly eliminates double-counting between investment assets and operating earnings:

### Column 1 — Net Shareholder Cash & Investments (Base: USD 495.1B / USD 349,556 per Class A Share)

| Column 1 Component | Q3 2026 Balance ($M) | Low Mult | Base Mult | High Mult | Base Value ($M) | Per Class A ($) |
|---|---:|---:|---:|---:|---:|---:|
| Net Cash & U.S. Treasury Bills (Ins/Other $352.3B + RUE $4.7B) | $356,946 | 1.00x | 1.00x | 1.00x | $356,946 | $252,019 |
| Fixed Maturity Securities (Fair Value, Note 3) | $17,082 | 1.00x | 1.00x | 1.00x | $17,082 | $12,061 |
| Marketable Equity Securities (Fair Value, Note 4) | $335,515 | 0.90x | 1.00x | 1.05x | $335,515 | $236,888 |
| Equity-Method Stakes (OXY $14.66B + KHC $7.40B + Berkadia $0.46B) | $22,515 | 0.90x | 1.00x | 1.05x | $22,515 | $15,897 |
| Less: Deferred Tax Liability on Unrealized Equity Gains (21% Stat.) | $(47,681) | 1.00x | 0.75x | 0.50x | $(35,761) | $(25,249) |
| Less: Insurance Float Liability (100% Matched to Ins. Operations) | $(178,500) | 1.00x | 1.00x | 1.00x | $(178,500) | $(126,029) |
| Less: Parent Berkshire Senior Debt ($20.4B) & NCI ($2.3B) | $(22,705) | 1.00x | 1.00x | 1.00x | $(22,705) | $(16,031) |
| **Subtotal — Column 1 (Net Shareholder Investments)** | — | — | — | — | **$495,092** | **$349,556** |

*Note: We apply a 75% present-value factor in the Base Case to the USD 47.7B statutory deferred tax liability (100% Bear / 50% Bull) because Berkshire holds core equities (KO, AXP, AAPL, Moody's, Japanese trading houses) for multi-decade horizons. BHFC debt ($18.2B) funds Clayton's $30.9B loan portfolio and Marmon's railcars, while BNSF ($23.5B) and BHE ($61.5B) debt is non-recourse and reflected in their Column 2 equity multiples.*

### Column 2 — Wholly Owned Operating Pillars (Base: USD 718.8B / USD 507,477 per Class A Share)

| Operating Pillar | FY2027E Net Earnings ($M) `[ASSUMPTION]` | Low P/E | Base P/E | High P/E | Base Equity Value ($M) | Peer Benchmark Rationale |
|---|---:|---:|---:|---:|---:|---|
| **Insurance Operations** (UW + After-Tax Float Yield) | $10,582 | 12.5x | 14.5x | 16.0x | $153,433 | Between CB (12.9x) & PGR (14.9x); AAA scale & negative float cost |
| **BNSF Railway** | $6,441 | 18.0x | 20.5x | 22.0x | $132,038 | Slight discount to UNP (20.7x) & CSX (21.9x) on OR convergence |
| **Berkshire Hathaway Energy (BHE, 100% Owned)** | $4,949 | 15.5x | 18.0x | 19.5x | $89,090 | Discount to NEE (19.4x) for PacifiCorp wildfire risk; PTC/AI load |
| **MSR + Pilot + OxyChem + Taylor Morrison** | $19,678 | 15.5x | 18.0x | 20.0x | $354,203 | High-margin PCC/Lubrizol/Marmon/OxyChem blended with Pilot/McLane |
| **Corporate Overhead (Net Unallocated)** | $(800) | 14.0x | 12.5x | 10.0x | $(10,000) | Lean Omaha corporate headquarters |
| **Subtotal — Column 2 (Operating Subsidiaries)** | **$40,850** | — | **17.6x** | — | **$718,764** | **Per Class A: $507,477** |
| **Total SOTP Equity Value (Col 1 + Col 2)** | — | — | — | — | **$1,213,856** | **$857,033 / Class A ($571.36 / Class B)** |

---

## 3. DISCOUNTED CASH FLOW (DCF) VALUATION & WACC BUILD (30% WEIGHT)

### Gross-Capitalization WACC Build (`WACC` Tab — 7.73%)
Following institutional gross-capitalization (`E + D + P`) standards, our WACC integrates verified November 27, 2026 market parameters with Berkshire's Q3 2026 balance sheet:
- **Cost of Equity (`Ke = 8.15%`):** Risk-free rate of **4.94%** (10Y U.S. Treasury `^TNX`, Nov 27, 2026) + Blume-adjusted beta of **0.713** (`0.67 × 0.571 raw 5Y beta + 0.33 × 1.00`) × institutional Equity Risk Premium of **4.50%** `[ASSUMPTION]`.
- **After-Tax Cost of Debt (`3.79%`):** Consolidated weighted pre-tax debt cost of **4.80%** (Q3 2026 10-Q Note 16: BNSF 4.8%, BHE 4.4%–4.9%, BHFC 3.6%, parent JPY 1.4%, new 2026 BHE term debt 5.8%) × `(1 - 21.0% federal statutory tax rate)`.
- **Gross Capitalization Weights (`E + D + P = USD 1,367.0B`):** Market Cap `E` = USD 1,236.17B (**90.43%**) + Total Consolidated Gross Debt `D` = USD 130.78B (**9.57%**) + Preferred `P` = USD 0 (**0.00%**). Noncontrolling interest (USD 2.26B) is excluded from parent WACC and deducted in the equity bridge.
- **Resulting WACC:** `(90.43% × 8.15%) + (9.57% × 3.79%) =` **`7.73%`**.

### Zero-Double-Counting Operating + Float-Return UFCF & Bridge (`DCF` Tab)
To ensure **zero double-counting** with Berkshire's USD 356.9B cash/T-bill hoard and USD 358.0B equity/equity-method holdings, explicit 5-year UFCFs (`FY2027E–FY2031E`) capture strictly **Non-Investment Operating Business EBIT** (Insurance Underwriting + BNSF + BHE + MSR/Pilot) **plus** the pre-tax T-bill return on Berkshire's **Insurance Float** (`Float × 3.7%`), taxed at the consolidated effective operating tax rate (`19.0%`), plus D&A, less CapEx, plus net float/working-capital inflows—while **100% of Insurance Float (`-USD 178.5B`)**, **100% of Consolidated Gross Debt (`-USD 130.8B`)**, **Full 21% Unrealized Equity DTL (`-USD 47.7B`)**, and **NCI (`-USD 2.3B`)** are deducted in the Equity Bridge against gross Cash/T-Bills, Bonds, Equities, and Equity-Method stakes:

| DCF Summary ($M, except per-share) | FY2027E | FY2028E | FY2029E | FY2030E | FY2031E | 5Y Total / Bridge |
|---|---:|---:|---:|---:|---:|---:|
| Non-Investment Operating Revenues | $402,944 | $421,297 | $440,516 | $460,641 | $481,715 | $2,207,113 |
| Operating Business + Float-Return EBIT | $49,927 | $52,337 | $54,867 | $57,522 | $60,309 | $274,962 |
| NOPAT (`19.0%` Effective Operating Tax Rate) | $40,441 | $42,393 | $44,442 | $46,593 | $48,850 | $222,719 |
| Plus: Depreciation & Amortization | $15,794 | $16,532 | $17,304 | $18,113 | $18,959 | $86,702 |
| Less: Capital Expenditures (BHE, BNSF, MSR) | $(23,371) | $(24,435) | $(25,550) | $(26,717) | $(27,939) | $(128,012) |
| Plus: Net Float Growth & Operating WC Inflow | $4,459 | $4,487 | $4,515 | $4,541 | $4,567 | $22,569 |
| **Operating + Float-Return UFCF** | **$37,323** | **$38,977** | **$40,711** | **$42,530** | **$44,437** | **$203,978** |
| Mid-Year Discount Factor (`WACC = 7.73%`) | 0.9634 | 0.8943 | 0.8301 | 0.7705 | 0.7152 | — |
| **PV of Explicit UFCFs (Mid-Year)** | **$35,958** | **$34,857** | **$33,795** | **$32,771** | **$31,783** | **$169,172** |

- **Perpetuity Terminal Value (`g = 3.00%`, Mid-Year `t = 4.5`):** Undiscounted TV = `USD 44,437M × 1.03 / (7.73% - 3.00%) = USD 967,722M` -> PV of TV = **USD 692,165M** -> **Operating Enterprise Value = USD 861,338M**.
  - *Terminal Value Concentration Disclosure:* PV of TV represents **80.4% of Operating EV**, above the 50%–70% mature-company diagnostic band. We intentionally retain fundamental assumptions rather than tuning WACC or `g` to force TV% down: elevated terminal weight reflects Berkshire's heavy regulated reinvestment phase in FY2027E–FY2031E (USD 128.0B of cumulative CapEx at BHE/BNSF/OxyChem against USD 86.7B of D&A) and low 7.73% cost of capital. Crucially, the perpetuity TV implies an **Exit EV/FY31E Operating EBITDA multiple of 13.5x**, identically matching our independent Exit-Multiple DCF cross-check (**USD 837.7B EV**, end-of-year discounted at `(1.0773)^5`, yielding **USD 854,663/Class A**).
- **Complete Equity Bridge (Q3 2026 Balance Sheet):** Operating EV (`$861,338M`) + Net Cash & T-Bills (`$356,946M`) + Fixed Maturities (`$17,082M`) + Marketable Equities (`$335,515M`) + Equity-Method Stakes (`$22,515M`) - Full 21% Investment DTL (`-$47,681M`) - 100% Insurance Float (`-$178,500M`) - Consolidated Gross Debt (`-$130,783M`) - NCI (`-$2,260M`) = **Implied Equity Value of USD 1,234,172M** -> **USD 871,377 per Class A Share (`BRK-B`: USD 580.92; -0.2% vs. current)**.

### DCF 5×5 Sensitivity Matrix — Implied Class A Share Price (`BRK-A`, USD)

| WACC \ Terminal `g` | 2.00% | 2.50% | **3.00% (Base)** | 3.50% | 4.00% |
|---|---:|---:|---:|---:|---:|
| **6.73% (-100 bps)** | $890,132 | $952,556 | $1,031,716 | $1,135,383 | $1,277,025 |
| **7.23% (-50 bps)** | $830,989 | $880,658 | $942,069 | $1,019,944 | $1,121,930 |
| **7.73% (Base WACC)** | $782,172 | $822,510 | **$871,377** | $931,796 | $1,008,414 |
| **8.23% (+50 bps)** | $741,194 | $774,513 | $814,203 | $862,284 | $921,732 |
| **8.73% (+100 bps)** | $706,308 | $734,223 | $767,008 | $806,063 | $853,375 |

*Center cell (`$871,377`) matches Base Perpetuity DCF identically (`Diff = $0.00`). DCF Low/Base/High range (±50 bps WACC & ±50 bps g): `$774,513 – $871,377 – $1,019,944`.*

---

## 4. COMPARABLE COMPANY BENCHMARKING (P/B 20% WEIGHT & OPERATING P/E 10% WEIGHT)

Across our 10-peer cross-sector benchmark (`PGR`, `CB`, `TRV`, `ALL`, `MKL`, `AIG`, `UNP`, `CSX`, `NEE`, `BN` via Yahoo Finance as of Nov 27, 2026), peer medians stand at **2.56x Price/Book** (Insurance/Conglomerate 6-peer median: **2.11x**) and **14.0x Forward P/E** (Insurance/Conglomerate median: **13.0x**; Class I Rail peers `UNP`/`CSX`: **20.7x–21.9x**; Regulated Utility `NEE`: **19.4x**).
- **Forward P/B Valuation (20% Weight):** Berkshire structurally trades at a lower P/B than pure-play P&C insurers (`PGR` 4.02x, `TRV` 2.88x) because ~46% of its book value sits in low-ROE U.S. Treasury Bills and unlevered equity holdings. Applying a **1.50x Base multiple** (range **1.35x–1.65x**, modest premium to Berkshire's 10-year average of ~1.42x reflecting 100% BHE ownership and Abel's active buybacks) to projected **FY2027E BVPS of USD 574,697** yields **USD 862,045 per Class A share** (`BRK-B`: USD 574.70; range USD 775,840–USD 948,249).
- **Forward Operating P/E Valuation (10% Weight):** Conversely, Berkshire commands a premium Operating P/E versus pure-play P&C peers because GAAP/Operating Earnings exclude undistributed "look-through" retained earnings of Apple, Alphabet, American Express, Coca-Cola, and Japan's trading houses (~USD 12–15B/year of unrecorded economic earnings `[ASSUMPTION]`). Applying **24.0x** (range **21.0x–26.5x**) to **FY2027E Operating EPS of USD 35,038** yields **USD 840,920 per Class A share** (`BRK-B`: USD 560.61; range USD 735,805–USD 928,516).

---

## 5. SCENARIO ANALYSIS, CATALYSTS & KEY RISKS TO TARGET PRICE

### Probability-Weighted Scenario Cross-Check
Weighting our Bear (25%: **USD 762,187**, -12.7%), Base (55%: **USD 860,727**, -1.4%), and Bull (20%: **USD 960,708**, +10.1%) outcomes produces a **probability-weighted expected value of USD 856,088 per Class A share** (`BRK-B`: USD 570.73; **-1.9%**), closely corroborating our **USD 861,000** target price and **HOLD** rating.

### Key Upcoming Catalysts (Next 12–18 Months)
1. **Q4 2026 / FY2026 Earnings & Greg Abel's Second Annual Letter (Late Feb / Early Mar 2027):** First full-year operating report card under Abel, including Q4 2026 buyback pacing above USD 800K/sh, OxyChem/Taylor Morrison integration metrics, and updated Japanese investment disclosures.
2. **PacifiCorp Washington Utility Sale Closing (H1 2027) & Oregon Supreme Court *James* Wildfire Appeal:** Receipt of USD 1.9B cash proceeds from Portland General Electric and definitive appellate resolution of PacifiCorp wildfire class-action exposure.
3. **BNSF Operating Ratio Progress & GEICO PIF Growth Inflection (FY2027 Quarters):** Evidence that BNSF narrows its operating ratio below 63.5% toward Union Pacific and GEICO re-accelerates policy growth without surrendering a sub-92% combined ratio.
4. **Opportunistic Deployment of USD 352B+ Liquidity Pile:** Either an "elephant" acquisition during market volatility or stepped-up USD 20B+ annual share repurchases on equity pullbacks.

### Key Upside & Downside Risks to Target
- **Upside Risks (to Bull Target USD 961K / +10%):** Higher-for-longer short-term Treasury yields (>4.25% preserving USD 23B+ investment income), a major value-accretive USD 30B–50B acquisition at trough multiples, or a broad rally in Apple, Alphabet, and American Express lifting BVPS >12%.
- **Downside Risks (to Bear Target USD 762K / -13%):** Aggressive Fed rate cuts (-150 bps cutting pre-tax cash interest by >USD 5B/yr), a severe U.S. hurricane/catastrophe season or prolonged GEICO margin squeeze (CR >95%), an adverse Oregon Supreme Court wildfire ruling at PacifiCorp, or post-Buffett multiple de-rating toward 1.35x P/B.

---

*DRAFT — FOR INTERNAL ANALYST REVIEW ONLY (NOT INVESTMENT ADVICE).*

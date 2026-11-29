**DRAFT — FOR INTERNAL ANALYST REVIEW ONLY (NOT INVESTMENT ADVICE)**

# VALUATION ANALYSIS: Kongsberg Gruppen ASA (`Oslo Børs: KOG.OL` / `OTC: NSKFF`)

**Date:** 2026-11-28
**Prepared for Review By:** `[ANALYST NAME — REVIEW REQUIRED]`
**Recommendation:** **SELL** *(Standardized Scale: Buy >= +15.0%, Hold -10.0% to +15.0%, Sell <= -10.0%)*
**Current Price (2026-11-27):** Oslo Børs `KOG.OL` **NOK 356.30** (**USD 36.32** Oslo parity at live USD/NOK 9.8090 as of 2026-11-28) | U.S. OTC `NSKFF` **USD 33.44** *(thin-volume OTC last trade: 874 avg. daily shares, -7.9% discount to Oslo parity)*
**12-Month Price Target:** **NOK 315.00** (**USD 32.11** at USD/NOK 9.8090)
**Implied 12-Month Return (vs. Oslo `KOG.OL`):** **-11.6% Capital Return** | **+0.9% Forward Dividend Yield** | **-10.7% Total Return**
**Linked Financial Model:** `research/companies/NSKFF/models/NSKFF_Financial_Model_2026-11-28.xlsx` *(QA Verified: `recalc_xlsx.py` 1,194 formulas, 0 errors, 0 uncached; `validate_dcf.py` PASS)*

---

## 1. EXECUTIVE VALUATION SUMMARY

Kongsberg Gruppen ASA ("KONGSBERG") is one of Europe's highest-quality pure-play defence and ocean/space technology franchises following the 23 April 2026 demerger of Kongsberg Maritime ASA (`KMAR`). Its record **MNOK 174.2 billion APM order backlog** (4.26x LTM APM revenue), category-defining positions in NASAMS (18 nations), NSM/JSM missiles, PROTECTOR RWS (~80% share), and HUGIN deep-water AUVs, structurally negative net working capital (MNOK -12,870 operating NWC at Q3 2026), and 49.9% stake in Patria (plus 50% JVs in KSAT, KTA, and KTDC) justify a meaningful structural valuation premium over diversified European and U.S. defence primes.

However, at **NOK 356.30** (`KOG.OL`, Market Cap MNOK 313,405 / USD 31.95B; Enterprise Value MNOK 306,470 net of cash and equity-method investments), the market already prices in near-flawless execution of management's stretch Capital Markets Day (CMD) ambitions (**NOK 100 billion revenue in 2029**). Trading at **38.8x LTM IFRS EV/EBITDA**, **25.1x our FY2027E EV/EBITDA**, and **35.5x our FY2027E P/E**—vs. pure-play European and U.S. defence peer medians of **16.5x LTM EV/EBITDA**, **14.2x NTM EV/EBITDA**, and **19.7x Forward P/E**—KONGSBERG leaves an asymmetric risk/reward skew over the next 12 months.

Our multi-methodology valuation blends **70% intrinsic DCF** (40% Perpetuity Growth at WACC 7.84% and `g = 3.00%` → **NOK 301.85**; 30% Terminal Exit Multiple at `17.0x` FY2031E EBITDA → **NOK 355.31**) and **30% Trading Comparables** (20% NTM FY2027E EV/EBITDA at a Nordic high-growth defence premium of `21.5x` → **NOK 306.10**; 10% Forward P/E at the 75th peer percentile of `26.5x` → **NOK 266.17**). This yields a blended 12-month target price of **NOK 315.17 → rounded NOK 315.00 / share (USD 32.11)**, implying **-11.6% capital downside (-10.7% total return including 0.9% forward dividend yield)** relative to Oslo primary `KOG.OL` NOK 356.30. We therefore initiate coverage with a **SELL** rating, noting that a pullback into the **NOK 260–275 (USD 26.50–28.00)** zone—consistent with our Bear-to-Base DCF lower bound—would re-establish an attractive institutional entry point for this premier moat.

---

## 2. WEIGHTED AVERAGE COST OF CAPITAL (WACC) BUILD

We construct a native NOK WACC on the `WACC` tab using **gross-capitalization weights (`E + D + P = 100.00%`)**, strictly excluding non-controlling interests (`MNOK 1,188`) from parent WACC and deducting NCI in the enterprise-to-equity bridge:

| WACC Component | Value | Basis / Source |
|---|---:|---|
| **Risk-Free Rate (`Rf`)** | **4.13%** | Norway 10-Year Government Bond yield as of 2026-11-28 (World Government Bonds / Investing.com) |
| **Equity Risk Premium (`ERP`)** | **5.00%** | Mature AAA sovereign Nordic/European equity risk premium `[ASSUMPTION]` (Damodaran benchmark) |
| **Fundamental Re-Levered Equity Beta (`β`)** | **0.75** | Fundamental defence-tech beta `[ASSUMPTION]` (adjusting raw 2Y `KOG.OL` beta of 0.17 and peer median 0.28—distorted by counter-cyclical war rallies—for high-duration growth multiple sensitivity) |
| **Cost of Equity (`Ke = Rf + β × ERP`)** | **7.88%** | `4.13% + 0.75 × 5.00%` |
| **Pre-Tax Cost of Debt (`Kd`)** | **5.15%** | `4.13% Rf + 102 bps` credit spread consistent with Nordic Credit Rating **`A-`** (`BBB+` standalone; Q3 2026 Report, p. 6) |
| **Statutory Tax Rate (Norway)** | **22.00%** | Norwegian statutory corporate income tax rate |
| **After-Tax Cost of Debt (`Kd × (1 - t)`)** | **4.02%** | `5.15% × (1 - 22.0%)` |
| **Market Value of Equity (`E`)** | **MNOK 313,405** | `NOK 356.30 × 879.61M` split-adjusted shares (`98.90%` weight) |
| **Total Gross Debt (`D`, incl. IFRS 16 Leases)** | **MNOK 3,477** | MNOK 1,100 bonds/loans + MNOK 2,377 IFRS 16 leases (Q3 2026 Report, p. 15; `1.10%` weight) |
| **Preferred Stock (`P`)** | **MNOK 0** | None outstanding (`0.00%` weight) |
| **Total Gross Capitalization (`E + D + P`)** | **MNOK 316,882** | `98.90% + 1.10% + 0.00% = 100.00%` |
| **Calculated WACC (`DCF_WACC`)** | **7.84%** | `(98.90% × 7.88%) + (1.10% × 4.02%)` |

---

## 3. DISCOUNTED CASH FLOW (DCF) VALUATION

### Explicit 5-Year Forecast (`FY2027E–FY2031E`) & Modeling Conventions `[ASSUMPTION]`
Because our valuation date (`2026-11-28`) sits just 33 days before year-end 2026, our 5-year explicit DCF forecast spans **FY2027E through FY2031E**, avoiding double-counting 9M 2026 cash flows already captured on the 30 September 2026 balance sheet. All UFCF lines link live via cross-sheet formulas to the 3-statement tabs (`Income Statement` and `Cash Flow Statement`) and share the single `Scenarios!Case` selector:

- **Revenue Trajectory (Base Case):** IFRS consolidated revenue expands from MNOK 31,562 (FY2025A) and MNOK 43,394 (FY2026E, +37.5%) to **MNOK 59,227 (FY2027E)**, **MNOK 84,613 (FY2029E; MNOK 87,955 APM — ~88% of management's NOK 100B CMD ambition)**, and **MNOK 102,761 (FY2031E; MNOK 106,820 APM)**, representing a **14.8% 4-year CAGR (FY27E–FY31E)** and **18.8% 5-year CAGR (FY26E–FY31E)**.
- **Profitability & CapEx:** IFRS EBITDA margin expands from 20.1% (LTM Q3 2026A) to **21.8% by FY2031E** (IFRS EBIT margin reaching **18.1%**, comfortably above CMD's `>16%` target) as Zone 5 matures and new capacity ramps. Total CapEx (PP&E + capitalized internal development) remains elevated at **7.0% (FY2027E)** and **6.5% (FY2028E)** during the Poland/Virginia/Australia factory build-out, tapering to **4.2% by FY2031E**.
- **Working Capital Discipline:** Customer contract liabilities (prepayments) gradually moderate from 93.6% of LTM IFRS revenue (Q3 2026A) to **59.5% by FY2031E**, keeping operating NWC structurally negative (`MNOK -16,647` by FY2031E) while ensuring working-capital inflows normalize realistically rather than artificially inflating terminal FCF.
- **Discounting & IFRS 16 Consistency:** Explicit UFCFs are discounted using **mid-year periods (`0.5, 1.5, 2.5, 3.5, 4.5`)**. Perpetuity Growth Terminal Value (`g = 3.00%`, strictly `<= 3.5%` and `< WACC`) is discounted consistently at **mid-year `(1 + WACC)^4.5`**. Exit Multiple Terminal Value (`17.0x` FY2031E EBITDA) is discounted strictly at **end-of-year `(1 + WACC)^5.0`**. Full IFRS D&A (including IFRS 16 lease depreciation) is added back in UFCF, matched consistently by deducting full gross interest-bearing debt including IFRS 16 lease liabilities (`MNOK 3,477`) in the equity bridge.

| Explicit UFCF Build (MNOK, Base Case) | FY2027E | FY2028E | FY2029E | FY2030E | FY2031E | 5Y Total |
|---|---:|---:|---:|---:|---:|---:|
| IFRS Consolidated Revenue | 59,227 | 73,055 | 84,613 | 94,389 | 102,761 | 414,045 |
| IFRS EBITDA | 12,201 | 15,415 | 18,192 | 20,482 | 22,402 | 88,691 |
| IFRS EBIT | 9,950 | 12,565 | 14,892 | 16,896 | 18,600 | 72,903 |
| Less: Cash Taxes (@ 22.0% Statutory) | (2,189) | (2,764) | (3,276) | (3,717) | (4,092) | (16,039) |
| **NOPAT** | **7,761** | **9,801** | **11,616** | **13,179** | **14,508** | **56,864** |
| (+) Depreciation & Amortisation | 2,251 | 2,849 | 3,300 | 3,587 | 3,802 | 15,788 |
| (-) Total CapEx (PP&E + Cap. Dev) | (4,146) | (4,749) | (4,231) | (4,248) | (4,316) | (21,689) |
| (+/-) Change in Operating NWC (Cash Impact) | 2,203 | 778 | 247 | 272 | 129 | 3,629 |
| **Unlevered Free Cash Flow (UFCF)** | **8,069** | **8,679** | **10,932** | **12,790** | **14,123** | **54,593** |
| Mid-Year Discount Period (`t - 0.5`) | 0.5 | 1.5 | 2.5 | 3.5 | 4.5 | — |
| Discount Factor (`WACC = 7.84%`) | 0.9630 | 0.8930 | 0.8281 | 0.7679 | 0.7121 | — |
| **PV of Explicit UFCF** | **7,770** | **7,750** | **9,052** | **9,821** | **10,056** | **44,450** |

### Enterprise-to-Equity Bridge & Terminal Value Diagnostic Disclosure

| Valuation Bridge (MNOK except Per-Share) | Perpetuity Growth (Primary, `g=3.00%`) | Exit Multiple (Cross-Check, `17.0x`) |
|---|---:|---:|
| PV of Explicit 5-Year UFCFs (`FY2027E–FY2031E`) | 44,450 | 44,450 |
| Undiscounted Terminal Value (`FY2031E`) | 300,670 | 380,831 |
| **PV of Terminal Value** *(Perp: `t=4.5`; Exit: `t=5.0`)* | **214,104** | **261,126** |
| **Implied Enterprise Value (EV)** | **258,554** | **305,576** |
| *Diagnostic: PV of Terminal Value (% of EV)* | *82.8%* | *85.5%* |
| *Cross-Check: Implied Terminal EV/EBITDA / Implied Perp `g`* | *13.4x* | *3.61%* |
| (+) Cash & Cash Equivalents (Q3 2026A) | 6,365 | 6,365 |
| (-) Total Gross Debt (Loans + IFRS 16 Leases) | (3,477) | (3,477) |
| (-) Preferred Stock | 0 | 0 |
| (-) Non-Controlling Interests (Zone 5 10% & Other) | (1,188) | (1,188) |
| (+) Equity-Method Investments (Patria 49.9% + KSAT/KTA Book) | 5,235 | 5,235 |
| **Implied Equity Value (MNOK)** | **265,489** | **312,511** |
| Fully Diluted Shares Outstanding (Millions) | 879.61 | 879.61 |
| **Implied Share Price — Oslo Børs `KOG.OL` (NOK)** | **NOK 301.85** | **NOK 355.31** |
| **Implied Share Price — U.S. OTC `NSKFF` (USD @ 9.8090)** | **USD 30.77** | **USD 36.22** |
| **Implied Return vs. Current `KOG.OL` (NOK 356.30)** | **-15.3%** | **-0.3%** |

> **Diagnostic Disclosure on Terminal Value Concentration (82.8% of EV) & Equity-Method Assets:**
> 1. **TV % of EV (82.8%):** Above the `50%–70%` mature-company diagnostic benchmark (`validate_dcf.py` warning). Per institutional standards, we **do not** artificially tune WACC or `g` to force TV/EV into `50%–70%`. The elevated terminal share reflects KONGSBERG's genuine economic profile: heavy front-loaded 2027–2028 capacity CapEx (`MNOK 8.9B`) depresses near-term UFCF before long-duration missile and air-defence cash flows compound in 2029–2031+. Notably, our Perpetuity TV implies a conservative **13.4x FY2031E EV/EBITDA** (below European/US peer median 14.2x NTM / 16.5x LTM), confirming the terminal valuation is disciplined rather than aggressive.
> 2. **Patria (49.9%) & 50/50 JVs (KSAT/KTA/KTDC) Carrying vs. Fair Value:** Our bridge links live to the Q3 2026 Balance Sheet carrying value of **MNOK 5,235**. Because these unconsolidated associates generated **MNOK 905 in LTM net income** (Patria alone EUR 3.5B backlog, +31% revenue growth), valuing them at a standalone 15x P/E (~MNOK 13,575) would add approximately **+MNOK 8,340 (+NOK 9.48 / share)**—a transparent upside cushion that still leaves Perpetuity DCF (~NOK 311) well below NOK 356.30.

### Centered 5×5 Live-Formula Sensitivity Tables (`SUMPRODUCT`, NOK / Share)

**Table A: WACC vs. Terminal Growth Rate (`g`) — Perpetuity Growth Method**

| WACC \ Terminal `g` | 2.00% | 2.50% | **3.00% (Base)** | 3.50% | 4.00% |
|---|---:|---:|---:|---:|---:|
| **6.84% (-100 bps)** | NOK 311.1 | NOK 341.4 | NOK 379.7 | NOK 429.4 | NOK 496.7 |
| **7.34% (-50 bps)** | NOK 282.2 | NOK 306.4 | NOK 336.3 | NOK 373.9 | NOK 422.8 |
| **7.84% (Base WACC)** | NOK 258.2 | NOK 278.0 | **NOK 301.9** | NOK 331.2 | NOK 368.3 |
| **8.34% (+50 bps)** | NOK 238.0 | NOK 254.4 | NOK 273.9 | NOK 297.4 | NOK 326.3 |
| **8.84% (+100 bps)** | NOK 220.8 | NOK 234.6 | NOK 250.7 | NOK 269.9 | NOK 293.0 |

*(±50 bps Core Perpetuity DCF Range: **NOK 254.42 – NOK 301.85 – NOK 373.92**)*

**Table B: WACC vs. Terminal Exit EV/EBITDA Multiple — Exit Multiple Method**

| WACC \ Exit Multiple | 13.0x | 15.0x | **17.0x (Base)** | 19.0x | 21.0x |
|---|---:|---:|---:|---:|---:|
| **6.84% (-100 bps)** | NOK 297.0 | NOK 333.7 | NOK 370.3 | NOK 406.9 | NOK 443.6 |
| **7.34% (-50 bps)** | NOK 290.9 | NOK 326.7 | NOK 362.7 | NOK 398.7 | NOK 434.6 |
| **7.84% (Base WACC)** | NOK 285.1 | NOK 320.2 | **NOK 355.3** | NOK 390.4 | NOK 425.6 |
| **8.34% (+50 bps)** | NOK 279.5 | NOK 313.8 | NOK 348.1 | NOK 382.5 | NOK 416.8 |
| **8.84% (+100 bps)** | NOK 274.0 | NOK 307.6 | NOK 341.2 | NOK 374.7 | NOK 408.3 |

---

## 4. COMPARABLE COMPANIES ANALYSIS (8 PURE-PLAY DEFENCE PEERS)

Following the Kongsberg Maritime spin-off, we benchmark KONGSBERG exclusively against **8 pure-play European and U.S. aerospace & defence peers** (all market data via Yahoo Finance as of 2026-11-27, converted to MNOK at live spot FX):

| Company (Ticker) | Market Cap (MNOK) | EV (MNOK) | Rev Growth (YoY) | EBITDA Margin | LTM EV/EBITDA | NTM EV/EBITDA | Fwd P/E |
|---|---:|---:|---:|---:|---:|---:|---:|
| Saab AB (`SAAB-B.ST`) | 331,132 | 327,964 | 29.5% | 12.5% | 29.7x | 22.9x | 64.6x |
| Rheinmetall AG (`RHM.DE`) | 395,111 | 433,942 | 36.4% | 20.4% | 16.2x | 11.2x | 16.2x |
| BAE Systems (`BA.L`) | 724,415 | 807,801 | 7.7% | 12.8% | 16.7x | 13.6x | 20.2x |
| Thales S.A. (`HO.PA`) | 526,185 | 531,639 | 6.7% | 13.4% | 16.2x | 14.2x | 19.3x |
| Leonardo S.p.A. (`LDO.MI`) | 322,103 | 371,182 | 18.1% | 12.8% | 12.7x | 10.9x | 18.0x |
| Hensoldt AG (`HAG.DE`) | 102,867 | 105,719 | 17.6% | 14.1% | 25.2x | 21.1x | 32.6x |
| Lockheed Martin (`LMT`) | 1,372,878 | 1,515,482 | 11.3% | 12.5% | 15.7x | 14.2x | 18.2x |
| RTX Corporation (`RTX`) | 2,627,213 | 2,935,637 | 11.1% | 17.7% | 17.6x | 16.1x | 24.5x |
| **Maximum** | **2,627,213** | **2,935,637** | **36.4%** | **20.4%** | **29.7x** | **22.9x** | **64.6x** |
| **75th Percentile** | **886,531** | **984,721** | **21.0%** | **15.0%** | **19.5x** | **17.4x** | **26.5x** |
| **Median** | **460,648** | **482,791** | **14.5%** | **13.1%** | **16.5x** | **14.2x** | **19.7x** |
| **25th Percentile** | **328,875** | **360,378** | **10.3%** | **12.7%** | **16.1x** | **13.0x** | **18.1x** |
| **Minimum** | **102,867** | **105,719** | **6.7%** | **12.5%** | **12.7x** | **10.9x** | **16.2x** |
| **KONGSBERG (`KOG.OL`) — Target** | **313,405** | **306,470** | **36.5% (27E)** | **20.1% (LTM)** | **38.8x** | **25.1x** | **35.5x** |

**Premium Justification & Implied Comps Values:** KONGSBERG leads the entire peer set in combined revenue growth (`+36.5%` FY27E vs. peer median `14.5%`) and EBITDA profitability (`20.1%` LTM / `20.6%` FY27E vs. peer median `13.1%`), warranting a substantial premium to the 14.2x peer median. Applying a **21.5x Nordic high-growth defence NTM EV/EBITDA multiple** (positioned directly between German pure-play sensor peer Hensoldt at 21.1x and Nordic peer Saab at 22.9x) to our FY2027E IFRS EBITDA of MNOK 12,201 implies **NOK 306.10 / share (USD 31.21)**—still **-14.1% below** today's NOK 356.30! Applying the **75th-percentile Forward P/E (`26.5x`)** to our FY2027E Diluted EPS of NOK 10.03 implies **NOK 266.17 / share (USD 27.14)**.

**Precedent Transactions (0% Weight):** Precedent defence M&A transactions are assigned **0% weight** in our standalone 12-month target because the Kingdom of Norway's **50.004% strategic majority ownership** legally and politically precludes a change-of-control acquisition.

---

## 5. VALUATION RECONCILIATION, SCENARIOS & CATALYSTS

| Valuation Methodology | Low (NOK) | Base (NOK) | High (NOK) | Weight | Weighted Base (NOK) | Base (USD) | vs. KOG.OL |
|---|---:|---:|---:|---:|---:|---:|---:|
| DCF — Perpetuity Growth (WACC 7.84%, `g=3.00%`) | 254.42 | 301.85 | 373.92 | 40% | 120.74 | $30.77 | -15.3% |
| DCF — Terminal Exit Multiple (`17.0x` FY31E EBITDA) | 313.78 | 355.31 | 398.66 | 30% | 106.59 | $36.22 | -0.3% |
| Trading Comps — NTM EV/EBITDA (`21.5x` FY27E) | 248.56 | 306.10 | 324.93 | 20% | 61.22 | $31.21 | -14.1% |
| Trading Comps — Forward P/E (`26.5x` FY27E EPS) | 197.82 | 266.17 | 350.92 | 10% | 26.62 | $27.14 | -25.3% |
| 52-Week Trading Range (`KOG.OL` Reference Only) | 229.75 | 356.30 | 421.05 | 0% | 0.00 | $36.32 | 0.0% |
| **Blended 12-Month Target Price (Unrounded)** | **265.40** | **315.17** | **369.25** | **100%** | **315.17** | **$32.13** | **-11.5%** |
| **Rounded 12-Month Price Target** | — | **NOK 315.00** | — | — | **NOK 315.00** | **$32.11** | **-11.6%** |

### Scenario Probability-Weighted Cross-Check `[ASSUMPTION]`

| Scenario | Prob. | FY29E APM Rev | FY31E EBITDA Margin | Perp DCF (NOK) | Blended Target (NOK) | Blended (USD) | Weighted Contrib. (NOK) |
|---|---:|---:|---:|---:|---:|---:|---:|
| **Bear Case (`Case=1`)** | 25% | MNOK 69,474 | 19.8% | NOK 168.11 | NOK 201.99 | $20.59 | NOK 50.50 |
| **Base Case (`Case=2`)** | 50% | MNOK 87,955 | 21.8% | NOK 301.85 | NOK 315.17 | $32.13 | NOK 157.59 |
| **Bull Case (`Case=3`)** | 25% | MNOK 103,138 | 23.5% | NOK 463.83 | NOK 444.36 | $45.30 | NOK 111.09 |
| **Probability-Weighted Expected Value** | **100%** | **MNOK 87,130** | **21.7%** | **NOK 298.91** | **NOK 319.17** | **$32.54** | **NOK 319.17 (-10.4%)** |

*(Exact arithmetic cross-check: `0.25 × 201.99 + 0.50 × 315.17 + 0.25 × 444.36 = 50.50 + 157.59 + 111.09 = NOK 319.17` — aligning within 1.3% of our NOK 315.00 target price!)*

### Key 12-Month Catalysts & Risks to Our SELL Rating

**Upcoming Dated Catalysts (Watchlist):**
1. **FY2026 Full-Year Results & 2027 Outlook (Early February 2027):** Verification of Q4 2026 NOK 12B backlog delivery execution, Zone 5 margin trajectory, and post-demerger standalone ordinary dividend proposal.
2. **Poland C-UAS/USV Factory Commissioning & European Sky Shield / NASAMS Tenders (H1–H2 2027):** Order-intake cadence vs. peak 2.06x Q3 2026 book-to-bill will dictate whether investors sustain >25x NTM EV/EBITDA multiples.
3. **U.S. FY2027–FY2028 NDAA Appropriations (Zone 5 FAMM/ERAM, USAF JSM, USMC NMESIS, Sonatech):** Potential multi-hundred-million-USD follow-on production awards in the U.S. defence channel.
4. **3SM Supersonic Strike Missile & KTDC Thales JV Operational Milestones (2027):** Key long-duration R&D and NATO tactical communications milestones.

**Key Upside Risks to Our SELL Rating (What Could Make Us Wrong):**
1. **Full CMD Execution (`NOK 100B` by 2029 — Bull Case NOK 444):** Faster-than-modeled Zone 5 industrialization and NATO emergency replenishment could drive FY2027E revenue toward Street's NOK 67B+ consensus and sustain >22x NTM EV/EBITDA multiples.
2. **Explicit Market Re-Rating of Patria (49.9%) / KSAT (50%):** A potential partial IPO or mark-to-market crystallization of Patria/Nammo (~NOK 9.5–12.0/sh hidden fair value above our balance-sheet book bridge).
3. **Further Geopolitical Escalation in Europe or Indo-Pacific:** Renewed defence-sector multiple expansion similar to Q1–Q2 2026 when `KOG.OL` peaked at NOK 421.05.

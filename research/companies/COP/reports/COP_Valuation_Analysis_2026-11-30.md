# CONOCOPHILLIPS (NYSE: COP) — VALUATION ANALYSIS & FINANCIAL PROJECTIONS

> **DRAFT — FOR INTERNAL ANALYST REVIEW ONLY (NOT INVESTMENT ADVICE)**
> **Analyst:** `[ANALYST NAME — REVIEW REQUIRED]` | **Report Date:** `2026-11-30` | **Market Close:** `2026-11-27`
> **Model Reference:** `research/companies/COP/models/COP_Financial_Model_2026-11-30.xlsx` (`1,173` live formulas, `0` errors, `validate_dcf.py` PASS)

---

## 1. Executive Valuation Summary & Recommendation

| Headline Valuation Metric | Value | Basis / Source |
|---|---|---|
| **Investment Rating** | **Buy** | Standardized Scale: `Buy >= +15%` \| `Hold -10% to +15%` \| `Sell <= -10%` |
| **12-Month Price Target (Rounded / Exact)** | **$169** ($169.23) | 50% DCF Perp + 25% DCF Exit Multiple + 25% E&P/Major Comps |
| **Current Share Price (2026-11-27 Close)** | **$136.80** | NYSE Close via `yfinance` (52W: `$86.40 – $154.28`) |
| **Implied Price Return / Total Return** | **+23.5% / +26.3%** | Total Return includes 2.72% cash dividend yield (`$3.72/sh`) |
| **DCF Intrinsic Value — Perpetuity Growth (50%)** | **$186.56** (+36.4%) | WACC `8.95%`, Terminal `g = 2.00%`, EOY `t = 5.0` (Range: `$168.05–$209.53`) |
| **DCF Intrinsic Value — Exit Multiple (25%)** | **$160.95** (+17.7%) | `6.5x` FY2030E EBITDA (`$34,541M`), EOY `t = 5.0` (Range: `$148.25–$174.18`) |
| **Peer Trading Comps Blended (25%)** | **$142.86** (+4.4%) | 40% EV/EBITDA (`6.5x`), 40% EV/DACF (`7.0x`), 20% P/CFPS (`6.75x`) on FY27E |
| **Probability-Weighted DCF (25/55/20)** | **$184.03** (+34.5%) | Bear `$109.98` / Base `$186.56` / Bull `$269.62` |

**Core Valuation Thesis:** ConocoPhillips offers a compelling asymmetric entry point into the world's premier pure-play upstream portfolio ahead of an unprecedented **~$7 billion multi-year free cash flow inflection by 2029–2030**. At **$136.80/sh** (`$162.7B` diluted market cap; `$176.0B` EV), COP trades at just **5.8x LTM EV/EBITDA** (`7.3x` LTM EV/DACF)—a **1.8x–3.0x discount** to U.S. integrated peers Chevron (`7.6x`) and ExxonMobil (`8.8x`) and only a modest premium to shorter-inventory U.S. shale peers (`5.0x–5.8x`). Crucially, our Base Case does **not** extrapolate 2026's geopolitical oil spike (`$85.29/bbl` YTD WTI / `$91.48/bbl` YTD Brent); instead, we normalize WTI to **$74/bbl in FY2027E** and **$70/bbl mid-cycle in FY2029E–FY2030E** (`$75/bbl` Brent). Even under conservative mid-cycle commodity normalization, Willow's early-2029 startup (>75% fabricated as of Q3 2026), Qatar NFE/NFS & Port Arthur LNG ramps, >$2.0B of combined Marathon Oil synergies and YE2026 cost cuts, and a `$2.35B` major-project CapEx roll-off drive FCF from `$7.2B` (FY25A) and `$12.9B` (FY27E) to **$18.1B by FY2030E**—supporting a blended 12-month price target of **$169/sh (+23.5% price return; +26.3% total return)** and an initial **Buy** rating.

---

## 2. Capital Structure, Diluted Share Count & Enterprise Value Bridge

All balance sheet bridge items are anchored strictly to ConocoPhillips's **Q3 2026 Form 10-Q (as of September 30, 2026, filed November 5, 2026)**, **Q3 2026 Form 8-K Exhibit 99.2**, and **FY2025 Form 10-K Note 14** for Treasury Stock Method (TSM) dilution:

| Capital Structure & EV Component | Value | Units | Source / Accounting Policy |
|---|---:|---|---|
| Current Share Price (2026-11-27 Close) | $136.80 | $/sh | NYSE Close (`yfinance`); 52W Range `$86.40 – $154.28` |
| Ending Basic Common Shares (Sept. 30, 2026) | 1,182.34 | M | Q3 2026 8-K Ex. 99.2 (`1,182,335k` ending shares) |
| Unvested / Outstanding Stock-Settled RSUs | 6.26 | M | FY25 10-K Note 14 (`6,257,001` RSUs @ `$0` strike; 100% dilutive) |
| Net Dilutive Options (TSM: 0.965M @ $48.17 WAEP) | 0.63 | M | `0.964725 * (1 - 48.17/136.80)` (FY25 10-K Note 14) |
| **Fully Diluted Shares Outstanding (TSM)** | **1,189.22** | **M** | Zero convertible debt; aligns with Q3'26 wtd-avg diluted (`1,195.9M`) |
| **Diluted Market Capitalization (`E`)** | **$162,685** | **$M** | `$136.80 × 1,189.22M` (`87.49%` of Gross Cap) |
| (+) Total Gross Debt (`D`: ST `$878M` + LT `$22,384M`) | $23,262 | $M | Q3 2026 10-Q (incl. finance leases; excl. ASC 842 op. leases; `12.51%`) |
| (+) Preferred Stock (`P`) | $0 | $M | Q3 2026 10-Q (None issued) |
| (+) Noncontrolling Interests (`NCI`) | $0 | $M | Q3 2026 10-Q (Zero NCI) |
| (-) Unrestricted Cash & Short-Term Investments | ($9,929) | $M | Q3 2026 10-Q (`$7,765M` Cash + `$2,164M` ST Inv; excl. `$452M` restricted) |
| (-) Non-Operating Equity Investments | $0 | $M | **Zero Double-Counting Policy** (see below) |
| **Current Enterprise Value (`EV`)** | **$176,018** | **$M** | `Net Debt = $13,333M` (`0.44x` Net Debt / LTM EBITDA; `A-/A2/A`) |

**Zero Double-Counting Policy for Operating Equity Affiliates ($9,242M Carrying Value):** At September 30, 2026, COP carried `$9,242M` of equity method investments (within `$10,598M` Investments and Long-Term Receivables)—principally **APLNG (47.5%, ~$4.9B)**, **Qatar LNG N3/NFE/NFS (~$2.56B)**, and **Port Arthur LNG Phase 1 (30%, ~$1.75B)**. Because affiliate equity earnings (`$1,335M` FY25A; `$934M` 9M 2026A) and excess cash distributions (`+$200M` FY25A) are **already fully captured inside Consolidated EBIT, NOPAT, and DCF UFCF**, deducting their book carrying value from EV would double-count those exact cash flows. Accordingly, non-operating equity investments are strictly **$0M** in the bridge.

---

## 3. Five-Year Financial Forecast Summary (Base Case: FY2026E–FY2030E)

Our Base Case transitions benchmark WTI from FY2026E's geopolitical average (**$84.50/bbl**, anchoring 9M 2026A `$85.29` + Q4 spot `$83.08`) down to **$74.00/bbl** in FY2027E, **$71.00/bbl** in FY2028E, and **$70.00/bbl** mid-cycle in FY2029E–FY2030E (Dated Brent `$91.50 → $79.00 → $76.00 → $75.00/bbl`; Henry Hub `$3.15 → $3.75/MMBtu`). Stock-Based Compensation (`$340M–$360M/yr`) remains **strictly expensed** in GAAP EBIT and DCF UFCF:

| Base Case Forecast ($M, except per-share/bbl/MBOED) | FY2023A | FY2024A | FY2025A | LTM Q3'26A | FY2026E | FY2027E | FY2028E | FY2029E | FY2030E |
|---|---:|---:|---:|---:|---:|---:|---:|---:|---:|
| Benchmark WTI Crude ($/bbl) `[ASSUMPTION]` | $77.60 | $75.76 | $64.74 | $79.10 | $84.50 | $74.00 | $71.00 | $70.00 | $70.00 |
| Benchmark Brent Crude ($/bbl) `[ASSUMPTION]` | $82.49 | $79.86 | $68.10 | $84.50 | $91.50 | $79.00 | $76.00 | $75.00 | $75.00 |
| Worldwide Net Production (MBOED) | 1,826 | 1,987 | 2,375 | 2,295 | 2,306 | 2,391 | 2,455 | 2,605 | 2,699 |
| **Total Revenues (Sales & Other Operating)** | **$56,141** | **$54,745** | **$58,944** | **$67,749** | **$70,976** | **$65,450** | **$65,420** | **$70,109** | **$72,933** |
| Equity in Earnings of Affiliates | 1,720 | 1,705 | 1,335 | 1,217 | 1,693 | 1,958 | 2,282 | 2,470 | 2,585 |
| Combined Revenues, Equity Earnings & Other Income | 58,574 | 56,953 | 61,548 | 69,818 | 73,096 | 67,896 | 68,248 | 73,190 | 76,204 |
| Operating Income (EBIT — SBC Expensed) | $17,068 | $14,455 | $13,511 | $18,389 | $20,848 | $17,833 | $17,812 | $19,562 | $20,802 |
| DD&A | 8,270 | 9,599 | 11,500 | 11,893 | 11,883 | 12,055 | 12,261 | 13,182 | 13,739 |
| **GAAP EBITDA (SBC Expensed)** | **$25,338** | **$24,054** | **$25,011** | **$30,282** | **$32,731** | **$29,888** | **$30,073** | **$32,744** | **$34,541** |
| *GAAP EBITDA Margin (% of Sales)* | *45.1%* | *43.9%* | *42.4%* | *44.7%* | *46.1%* | *45.7%* | *46.0%* | *46.7%* | *47.4%* |
| GAAP EBITDAX (+ Exploration) | $25,736 | $24,409 | $25,418 | $30,664 | $33,081 | $30,248 | $30,438 | $33,114 | $34,916 |
| **GAAP Net Income** | **$10,957** | **$9,245** | **$7,988** | **$11,557** | **$13,182** | **$11,197** | **$11,230** | **$12,422** | **$13,328** |
| **GAAP Diluted EPS ($/sh)** | **$9.06** | **$7.81** | **$6.35** | **$9.49** | **$10.95** | **$9.71** | **$10.12** | **$11.68** | **$13.31** |
| Cash Flow from Operations (CFO) | $19,965 | $20,124 | $19,796 | $23,242 | $25,681 | $24,399 | $24,716 | $26,793 | $28,266 |
| Debt-Adjusted Cash Flow (DACF) | $20,566 | $20,727 | $20,454 | $23,794 | $26,236 | $24,968 | $25,330 | $27,561 | $29,056 |
| Capital Expenditures & Investments | ($11,248) | ($12,118) | ($12,553) | ($12,128) | ($12,000) | ($11,500) | ($11,000) | ($10,300) | ($10,200) |
| **Free Cash Flow (CFO - CapEx)** | **$8,717** | **$8,006** | **$7,243** | **$11,114** | **$13,681** | **$12,899** | **$13,716** | **$16,493** | **$18,066** |
| Shareholder Distributions (Div + Buybacks) | $10,983 | $9,109 | $9,013 | $10,531 | $11,556 | $10,980 | $11,864 | $14,736 | $16,960 |
| Ending Unrestricted Cash & ST Inv. | $6,606 | $6,114 | $6,981 | $9,929 | $10,224 | $11,365 | $12,621 | $13,686 | $14,193 |

*Source: Historicals FY23A–FY25A from FY2025 Form 10-K (filed 2026-02-17); LTM Q3 2026A from Q3 2026 Form 10-Q (filed 2026-11-05); Forecasts FY26E–FY30E `[ASSUMPTION]` from `COP_Financial_Model_2026-11-30.xlsx`.*

---

## 4. Discounted Cash Flow (DCF) Valuation & WACC Build

### Gross-Capitalization WACC (`8.95%`)

Using strict gross-capitalization weights (`E + D + P`, never Net Debt/EV):
- **Risk-Free Rate (`Rf`):** **`4.94%`** — Live 10-Year U.S. Treasury (`^TNX`) closing yield on `2026-11-27` (`yfinance`).
- **Equity Beta (`0.93` Blume-Adjusted):** ConocoPhillips's trailing 5-year monthly raw beta (`0.19`) is heavily distorted by the inverse correlation of the 2022 and 2026 oil supply shocks against the S&P 500. Over a full **10-year through-cycle window (`n = 120` months, 2016–2026)**, COP's raw regression beta is **`0.892`**, yielding a Blume-adjusted beta of `(2/3) × 0.892 + (1/3) × 1.0 =` **`0.928` (`0.93`)**—properly reflecting unhedged commodity-cycle risk.
- **Equity Risk Premium (`ERP`):** **`5.00%`** → **Cost of Equity (`Ke`) = `4.94% + 0.928 × 5.00% = 9.58%`**.
- **After-Tax Cost of Debt (`Kd`):** COP's `A-/A2/A` (Stable) senior unsecured 10Y credit spread of **`+91 bps`** over `4.94%` UST yields **`5.85%` pre-tax Kd** (cross-checked against long-dated COP 2048–2065 bonds trading ~`6.25%–6.45%` YTW). Applying a **`23.0%`** U.S. federal + state corporate debt tax shield yields **`4.50%` after-tax Kd**.
- **Gross-Cap Weights:** Equity `$162,685M` (`87.49%`) + Gross Debt `$23,262M` (`12.51%`) + Preferred `$0M` (`0.00%`) = `$185,947M` (`100.00%`).
- **`WACC = (87.49% × 9.58%) + (12.51% × 4.50%) = 8.95%`**.

### Explicit 5-Year UFCF, EOY Discounting & Dual Terminal Value

Applying strict **End-of-Year (EOY) discounting (`t = 1.0, 2.0, 3.0, 4.0, 5.0` and TV discounted at `(1 + 8.95%)^5.0`)** with SBC strictly expensed in EBIT/UFCF:

| DCF Component (Base Case, $M except $/sh) | FY2026E | FY2027E | FY2028E | FY2029E | FY2030E | Perpetuity (`g=2.00%`) | Exit Mult (`6.5x`) |
|---|---:|---:|---:|---:|---:|---:|---:|
| Unlevered Free Cash Flow (UFCF) | $13,863 | $13,028 | $13,902 | $16,854 | $18,469 | — | — |
| EOY Discount Factor (`1 / (1 + 8.95%)^t`) | 0.9179x | 0.8425x | 0.7733x | 0.7098x | 0.6515x | 0.6515x | 0.6515x |
| **Present Value of Explicit UFCF** | **$12,724** | **$10,976** | **$10,750** | **$11,962** | **$12,032** | **$58,445** | **$58,445** |
| Undiscounted Terminal Value (FY2030E) | — | — | — | — | — | $271,046 | $224,518 |
| **PV of Terminal Value (EOY `t = 5.0`)** | — | — | — | — | — | **$176,581** | **$146,269** |
| **Implied Enterprise Value (EV)** | — | — | — | — | — | **$235,026** | **$204,714** |
| *Terminal Value % of EV (Diagnostic)* | — | — | — | — | — | *75.1%* | *71.4%* |
| Less: Net Debt (`$23,262M` Debt - `$9,929M` Cash) | — | — | — | — | — | ($13,333) | ($13,333) |
| **Implied Equity Value** | — | — | — | — | — | **$221,693** | **$191,381** |
| **Implied Intrinsic Share Price (`÷ 1,189.22M`)** | — | — | — | — | — | **$186.56** | **$160.95** |
| *Implied Return vs. Current (`$136.80`)* | — | — | — | — | — | *+36.4%* | *+17.7%* |

**Terminal Value Concentration Disclosure (`75.1%` of EV):** Perpetuity Terminal Value represents **`75.1%`** of Enterprise Value—modestly above the `50%–70%` mature-company diagnostic band. We explicitly retain fundamental assumptions rather than tuning WACC or `g` to force TV% down: this concentration is **economically structural**, because COP is spending peak major-project CapEx (`$11.0B–$12.0B/yr`) in Years 1–3 (`2026–2028`) ahead of Willow's early-2029 first oil and LNG ramp, shifting the post-CapEx cash-harvest surge (`$18.5B/yr` UFCF) into Years 4–5 and beyond. Cross-checking against our **6.5x Exit Multiple DCF (`$160.95/sh`, +17.7%)** and **FY27E Trading Comps (`$142.86/sh`)** confirms robust valuation support without relying solely on perpetuity math.

### Live-Formula 5×5 DCF Sensitivity Matrix (`WACC × Terminal Growth g`, $/sh)

| WACC \ Terminal `g` | 1.50% | 1.75% | **2.00% (Base)** | 2.25% | 2.50% |
|---|---:|---:|---:|---:|---:|
| **7.95% (-100 bps)** | $206.20 | $213.37 | $221.13 | $229.58 | $238.80 |
| **8.45% (-50 bps)** | $189.95 | $195.99 | $202.50 | **$209.53*** | $217.15 |
| **8.95% (Base)** | $175.90 | $181.04 | **[$186.56]** | $192.49 | $198.87 |
| **9.45% (+50 bps)** | $163.62 | **$168.05*** | $172.77 | $177.82 | $183.24 |
| **9.95% (+100 bps)** | $152.81 | $156.65 | $160.73 | $165.08 | $169.71 |

*\*Note: Exact model sensitivity cells (`DCF!C43:G47`) verified against `DCF!C37 = $186.56`; ±50 bps WACC / ±25 bps g football field range = `$168.05 – $209.53`.*

---

## 5. E&P & Oil Major Trading Comparables (`25%` Target Weight)

We benchmark ConocoPhillips against **10 active global E&P and Oil Major peers** (`EOG`, `FANG`, `DVN` [combined with `CTRA` following their May 7, 2026 all-stock merger], `OXY`, `APA`, `OVV`, `CNQ`, `XOM`, `CVX`, `SHEL`) using live November 27, 2026 market data (`yfinance`; `CNQ` CAD financials converted at spot `CADUSD = 0.7020`):

| Peer Group Summary (2026-11-27) | EV / EBITDA | EV / DACF | P / CFPS | Fwd P/E | Div. Yield |
|---|---:|---:|---:|---:|---:|
| **ConocoPhillips (COP) — Current LTM** | **5.8x** | **7.4x** | **7.0x** | **14.1x (FY27E)** | **2.72%** |
| Maximum (All 10 Peers) | 8.8x | 9.6x | 9.4x | 13.0x | 3.80% |
| 75th Percentile (All 10 Peers) | 6.7x | 7.0x | 6.3x | 11.0x | 3.20% |
| **Median (All 10 Peers)** | **5.2x** | **5.8x** | **5.1x** | **8.8x** | **2.82%** |
| 25th Percentile (All 10 Peers) | 4.7x | 5.2x | 4.7x | 8.5x | 2.28% |
| Minimum (All 10 Peers) | 3.1x | 4.3x | 3.6x | 7.2x | 1.94% |
| *Median — Pure-Play E&P Sub-Group (7 Peers)* | *5.0x* | *5.8x* | *5.0x* | *8.6x* | *2.59%* |

**Applied Multiples on Normalized FY2027E Cash Flows (`$74/bbl` WTI / `$79/bbl` Brent):** Because COP combines >20B BOE sub-$40/bbl resource duration, single-A balance sheet strength, and low-decline Willow/Surmont/LNG longevity—superior to pure short-cycle U.S. shale peers (`5.0x–5.8x`) yet lacking XOM/CVX's downstream scale (`7.6x–8.8x`)—we apply target multiples aligned with long-life peer Canadian Natural (`CNQ`, `7.0x` EV/EBITDA / `7.2x` EV/DACF / `6.5x` P/CFPS):
- **EV / FY27E EBITDA (`6.5x` Base; `5.5x–7.5x` range on `$29,888M`):** **`$152.14/sh`** (`$127.01 – $177.27`, 40% comps weight)
- **EV / FY27E DACF (`7.0x` Base; `6.0x–8.0x` range on `$24,968M`):** **`$135.75/sh`** (`$114.76 – $156.75`, 40% comps weight)
- **P / FY27E CFPS (`6.75x` Base; `5.5x–8.0x` range on `$24,399M` CFO):** **`$138.54/sh`** (`$112.88 – $164.19`, 20% comps weight)
- **Blended Trading Comps Implied Price:** **`$142.86/sh`** (`$118.23 – $167.50`).

---

## 6. Blended 12-Month Price Target & Scenario Cross-Check

| Valuation Methodology | Low ($/sh) | Base ($/sh) | High ($/sh) | Weight | Weighted Base |
|---|---:|---:|---:|---:|---:|
| DCF — Perpetuity Growth (`8.95%` WACC, `2.00%` g, EOY) | $168.05 | $186.56 | $209.53 | 50% | $93.28 |
| DCF — Exit Multiple (`6.5x` FY30E EBITDA, EOY) | $148.25 | $160.95 | $174.18 | 25% | $40.24 |
| E&P & Oil Major Trading Comps (FY27E EV/EBITDA, EV/DACF, P/CFPS) | $118.23 | $142.86 | $167.50 | 25% | $35.72 |
| **Blended 12-Month Price Target (Exact → Rounded)** | **$150.65** | **$169.23 → $169** | **$190.18** | **100%** | **$169.23** |

- **Probability-Weighted DCF Cross-Check (`25% Bear / 55% Base / 20% Bull`):**
  - `0.25 × $109.98 + 0.55 × $186.56 + 0.20 × $269.62 = $27.50 + $102.61 + $53.92 =` **`$184.03/sh`** (`+34.5%` vs. `$136.80`), confirming strong positive skew even with a 25% probability assigned to a `$58` WTI Bear trough.

---

## 7. Key Upcoming Catalysts & Valuation Risks

### Upcoming Dated Catalysts
1. **Q4 2026 / YE2026:** Expected closing of BP Kirkuk (Iraq) 42% oil-field redevelopment JV (`$0.4B`); confirmation of >$1.0B run-rate structural cost/margin reduction completion and $5.0B disposition program wrap-up.
2. **Early February 2027 (Q4 2026 Earnings & FY2027 Guidance):** First full-year operating budget under CEO Andy O'Brien and CFO Konnie Haynes-Welsh; verification of FY2027 CapEx step-down (`~$11.5B` vs. `$12.0B`) and buyback pace.
3. **H1–H2 2027 (Willow Module Sealift & Port Arthur LNG Phase 1 Startup):** Critical-path transport of >75%-fabricated Willow processing modules to Alaska's North Slope and first LNG from Port Arthur Phase 1 (30% equity) plus Qatar NFE ramp.
4. **Early 2029 (Willow First Oil):** Major cash-flow inflection unlocking ~$4B incremental annual FCF (~$7B cumulative 2026–2029 FCF inflection).

### Key Valuation Risks
- **Downside Commodity Shock (`$58` WTI Bear Case → `$109.98/sh`, `-19.6%`):** Rapid Middle East de-escalation or OPEC+ spare-capacity return compressing WTI below $60/bbl.
- **Willow Cost Overruns or 2027 Sealift Delay:** Every $1B of Willow overrun or 12-month first-oil delay trims DCF value by ~$3–$6/sh.
- **Escalating Middle East / Qatar Conflict:** Physical damage or shipping disruption affecting QatarEnergy LNG N3/NFE/NFS (`$2.56B` carrying value).
- **2027–2029 Global LNG Oversupply:** Narrowing TTF/JKM–Henry Hub spreads compressing commercial LNG margins on COP's 13 MTPA offtake book.

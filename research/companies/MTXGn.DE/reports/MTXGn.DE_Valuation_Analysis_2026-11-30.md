DRAFT — FOR INTERNAL ANALYST REVIEW ONLY (NOT INVESTMENT ADVICE)

# VALUATION ANALYSIS: MTU Aero Engines AG (XETRA: MTX.DE | Workspace Ticker: MTXGn.DE)

**Report Date:** 2026-11-30 | **Market Close:** 2026-11-27  
**Prepared for Review By:** [ANALYST NAME — REVIEW REQUIRED]  
**Currency & Accounting Standard:** EUR (€ Millions, except per-share data) | IFRS (Non-SEC German DAX Issuer, ISIN `DE000A0D9PT0`)  
**Linked Financial Model:** `research/companies/MTXGn.DE/models/MTXGn.DE_Financial_Model_2026-11-30.xlsx` (`recalc_xlsx.py`: 0 errors / 1,410 formulas; `validate_dcf.py`: PASS)

---

## 1. EXECUTIVE VALUATION SUMMARY & RECOMMENDATION

| Metric | Value | Source / Basis |
|---|---|---|
| **Investment Rating** | **BUY** | Standardized scale: Buy ≥ +15.0%, Hold -10.0% to +15.0%, Sell ≤ -10.0% |
| **Current Share Price (2026-11-27)** | **€353.90** | XETRA close (`MTX.DE`, Yahoo Finance; 52W Range: €265.20 – €400.21) |
| **12-Month Target Price** | **€431.00** | Rounded from €430.89 blended target (50% DCF / 25% EV/EBITDA / 25% P/E) |
| **Implied 12-Month Upside** | **+21.8%** | (€431.00 / €353.90 − 1); excludes ~1.3%–1.8% prospective dividend yield |
| **Fully Diluted Shares** | **53.871M** | 53.909M issued − 0.039M treasury; €600M 2033 CB anti-dilutive at €578.29 |
| **Market Capitalization** | **€19,064.9M (€19.06B)** | €353.90 × 53.871M shares |
| **Net Financial Debt (Model Bridge)** | **€1,107.0M** | €2,670.0M Gross Debt (€2,200M Corp + €470M IFRS 16) − €1,563.0M Cash (Sep 30, 2026) |
| **Enterprise Value (EV)** | **€20,228.9M (€20.23B)** | Market Cap €19,064.9M + Gross Debt €2,670.0M + NCI €57.0M − Cash €1,563.0M |
| **EUR WACC / Terminal Growth (`g`)** | **7.78% / 2.50%** | German 10Y Bund 3.25%, Beta 0.95, ERP 5.50%, Kd 4.00%, Tax 29.5%; EOY `t = 5.0` |
| **Bear / Base / Bull Blended Values** | **€343.35 / €430.89 / €519.72** | Probability-weighted EV (20%/60%/20%): **€431.15** (+21.8%) |

We initiate coverage of **MTU Aero Engines AG** with a **BUY** rating and a **12-Month Target Price of €431.00** (+21.8% upside from the November 27, 2026 XETRA close of €353.90). Despite delivering record FY2025 results (€8,717M Adjusted Revenue, +16% YoY; €1,351M Adjusted EBIT, 15.5% margin) and surpassing €1.0B in 9M Adjusted EBIT for the first time in 2026 (€1,042M, +5% YoY; 9M FCF up +67% to €466M), MTU trades at just **11.2x LTM IFRS EV/EBITDA** (9.9x FY2027E EV/EBITDA) and **17.3x FY2027E P/E**—a steep **~30%–42% discount** to global aero propulsion peers (8-peer median: **19.3x LTM EV/EBITDA**, **24.4x Forward P/E**; closest European peer Safran at 20.5x EV/EBITDA / 24.3x Forward P/E).

We believe this valuation disconnect is driven by two temporary overhangs that are now clearing: (1) cash flow depression from the 2023 Pratt & Whitney GTF powder metal fleet management plan—which management confirmed at its **November 30, 2026 Capital Markets Day** will conclude its final ~$250M (~€225M) cash outflow in FY2026, unlocking a step-change **2027 free cash flow turnaround** from €542.5M (54.6% CCR) in FY2026E to **€906.6M (81.4% CCR)** in FY2027E and **€1,390.6M (91.7% CCR)** by FY2030E [ASSUMPTION]—and (2) short-term market hesitation over next-generation GTF investment intensity and CEO/CFO board turnover. As MTU pivots to net cash in FY2027E and steps its dividend payout ratio back from 20% (€3.60/sh) toward **40% of Adjusted Net Income**, we see compelling asymmetric risk/reward (~+47% Bull vs. -3% Bear).

---

## 2. FINANCIAL FORECAST SUMMARY (BASE CASE, EUR MILLIONS)

All figures are extracted directly from the audited, LibreOffice-recalculated `MTXGn.DE_Financial_Model_2026-11-30.xlsx` (`Case = 2`). Historical figures match MTU Aero Engines AG FY2022–FY2025 Annual Reports and 9M 2026 Quarterly Statement; FY2026E–FY2030E figures are draft model projections `[ASSUMPTION]`.

| Metric (€M, except per-share) | FY2022A | FY2023A | FY2024A | FY2025A | LTM 9M26A | FY2026E | FY2027E | FY2028E | FY2029E | FY2030E |
|---|---|---|---|---|---|---|---|---|---|---|
| **Reported IFRS Revenue** | 5,330.0 | 5,363.0 | 7,411.0 | 8,763.0 | 9,523.0 | 9,612.3 | 10,636.5 | 11,636.8 | 12,598.9 | 13,520.6 |
| **Adjusted Revenue** | 5,330.0 | 6,326.0 | 7,488.0 | 8,717.0 | 9,555.0 | 9,612.3 | 10,636.5 | 11,636.8 | 12,598.9 | 13,520.6 |
| *YoY Adjusted Growth (%)* | *—* | *+18.7%* | *+18.4%* | *+16.4%* | *+9.6%* | *+10.3%* | *+10.7%* | *+9.4%* | *+8.3%* | *+7.3%* |
| Commercial OEM Revenue | 1,335.0 | 1,675.0 | 1,919.0 | 2,260.0 | 2,240.0 | 2,321.0 | 2,529.9 | 2,752.5 | 2,972.7 | 3,180.8 |
| Military OEM Revenue | 496.0 | 538.0 | 612.0 | 614.0 | 668.0 | 695.0 | 750.7 | 807.0 | 861.8 | 917.8 |
| Commercial MRO Revenue | 3,616.0 | 4,225.0 | 5,066.0 | 5,960.0 | 6,767.0 | 6,722.9 | 7,496.0 | 8,230.6 | 8,930.2 | 9,600.0 |
| **Reported IFRS EBIT (incl. JVs)** | 508.0 | (161.0) | 955.0 | 1,379.0 | 1,350.0 | 1,415.5 | 1,573.5 | 1,740.1 | 1,906.8 | 2,062.2 |
| **Adjusted EBIT** | 655.0 | 818.0 | 1,050.0 | 1,351.0 | 1,398.0 | 1,415.5 | 1,573.5 | 1,740.1 | 1,906.8 | 2,062.2 |
| *Adjusted EBIT Margin (%)* | *12.3%* | *12.9%* | *14.0%* | *15.5%* | *14.6%* | *14.7%* | *14.8%* | *15.0%* | *15.1%* | *15.3%* |
| **IFRS EBITDA** | 865.0 | 171.0 | 1,433.0 | 1,794.0 | 1,805.0 | 1,857.7 | 2,041.5 | 2,240.5 | 2,436.0 | 2,630.1 |
| *IFRS EBITDA Margin (%)* | *16.2%* | *3.2%* | *19.3%* | *20.5%* | *19.0%* | *19.3%* | *19.2%* | *19.3%* | *19.3%* | *19.5%* |
| **Net Income Attributable (IFRS)** | 331.0 | (102.0) | 633.0 | 1,015.0 | 928.0 | 981.1 | 1,100.2 | 1,234.9 | 1,371.0 | 1,500.0 |
| **Diluted EPS (IFRS, €)** | €6.01 | (€1.90) | €11.49 | €18.42 | €17.23 | €18.21 | €20.42 | €22.92 | €25.45 | €27.84 |
| **Free Cash Flow (CFO − CapEx)** | 347.0 | 365.0 | 74.0 | 333.0 | 565.0 | 542.5 | 906.6 | 1,060.0 | 1,229.0 | 1,390.6 |
| *MTU IR-Defined Cash Flow (Memo)* | *326.0* | *352.0* | *183.0* | *378.0* | *565.0* | *542.5* | *906.6* | *1,060.0* | *1,229.0* | *1,390.6* |
| **Cash Conversion Rate (CCR %)** | 68.5% | 59.3% | 24.0% | 39.0% | 56.6% | 54.6% | 81.4% | 84.9% | 88.7% | 91.7% |
| **Net Financial Debt / (Net Cash)** | 479.0 | 389.0 | 682.0 | 739.0 | 1,107.0 | 354.2 | (291.2) | (1,003.2) | (1,780.1) | (2,628.1) |
| **Dividend per Share (€)** | €3.20 | €2.00 | €2.20 | €3.60 | €3.60 | €4.61 | €6.20 | €8.11 | €9.78 | €11.26 |

*Note: Forecast IFRS Revenue/EBIT converges with Adjusted Revenue/EBIT assuming zero new special items post-2025. Share-Based Compensation remains strictly expensed in IFRS EBIT and DCF UFCF. Net Debt in FY22A–FY25A reflects Gross Debt incl. leases minus Cash & Equivalents; 9M 2026A Net Debt (€1,107.0M) = €2,670.0M Gross Debt (€2,200M Corp + €470M IFRS 16) − €1,563.0M Cash.*

---

## 3. DISCOUNTED CASH FLOW (DCF) VALUATION

### A. EUR Gross-Capitalization WACC Build (`WACC` Tab)
We calculate WACC strictly in **EUR** using gross capitalization weights (`E + D + P`, bounded `0%–100%`, summing to `100.00%`; Non-Controlling Interest is excluded from parent WACC and deducted in the equity bridge):

| WACC Component | Value | Source / Analytical Basis |
|---|---|---|
| Risk-Free Rate (`Rf` — German 10Y Bund) | **3.25%** | Late Nov 2026 German 10Y Bund yield (3.21%–3.28%, ING Think / Morningstar / Investing.com) |
| Equity Beta (`β`) | **0.95** | Blume-adjusted aerospace beta (`MTX.DE` 5Y raw beta 0.846 per YF; Safran 0.94) `[ASSUMPTION]` |
| Equity Risk Premium (`ERP`) | **5.50%** | Mature Western Europe / Germany institutional ERP `[ASSUMPTION]` |
| **Cost of Equity (`Ke`)** | **8.48%** | `3.25% + 0.95 × 5.50% = 8.475%` |
| Pre-Tax Cost of Debt (`Kd`) | **4.00%** | MTU €750M 3.875% Sep 2031 Senior Notes trading at 3.97% YTW (Moody's `Baa2` / Fitch `BBB`) |
| Marginal German Corporate Tax Rate (`t`) | **29.50%** | 15.0% corporate + 5.5% solidarity + ~13.7% Munich trade tax |
| **After-Tax Cost of Debt (`Kd(1-t)`)** | **2.82%** | `4.00% × (1 − 29.50%) = 2.820%` |
| Market Cap (`E`) / Gross Debt (`D`) / Pref (`P`) | **€19,064.9M / €2,670.0M / €0.0M** | Total Gross Capitalization = **€21,734.9M** |
| Capital Structure Weights (`E / D / P`) | **87.72% / 12.28% / 0.00%** | Sum = `100.00%` (gross debt includes €470M IFRS 16 leases) |
| **Weighted Average Cost of Capital (WACC)** | **7.78%** | `87.72% × 8.475% + 12.28% × 2.820% = 7.78%` |

### B. 5-Year Unlevered Free Cash Flow (UFCF) & Terminal Value (`DCF` Tab)
Explicit annual UFCFs (`FY2026E–FY2030E`) link live from the 3-statement model, retaining Share-Based Compensation as an operating expense and explicitly deducting MTU's final **€225.0M GTF powder metal cash settlement** in FY2026E. Consistent with EOY discounting (`t = 1.0 .. 5.0`), both Perpetuity Growth Terminal Value (`g = 2.50%`) and Exit Multiple Terminal Value (`14.0x` FY2030E EBITDA) are discounted strictly at **`t = 5.0`** (`1 / (1 + 7.78%)^5.0 = 0.6875`).

| UFCF & Valuation Bridge (€M) | FY2026E | FY2027E | FY2028E | FY2029E | FY2030E | 5Y Total |
|---|---|---|---|---|---|---|
| EBIT (incl. JVs, SBC Expensed) | 1,415.5 | 1,573.5 | 1,740.1 | 1,906.8 | 2,062.2 | 8,698.1 |
| Less: Cash Taxes on EBIT (26.5%) | (375.1) | (417.0) | (461.1) | (505.3) | (546.5) | (2,305.0) |
| **NOPAT** | **1,040.4** | **1,156.5** | **1,279.0** | **1,401.5** | **1,515.7** | **6,393.1** |
| Plus: Depreciation & Amortization | 442.2 | 468.0 | 500.4 | 529.2 | 567.9 | 2,507.6 |
| Less: Total CapEx (PP&E & Intangibles) | (519.1) | (510.6) | (523.7) | (541.8) | (567.9) | (2,663.0) |
| Working Capital Cash Flow (ex-GTF) | (32.1) | (134.4) | (134.1) | (110.9) | (90.1) | (501.6) |
| Less: GTF Powder Metal Cash Outflow | (225.0) | 0.0 | 0.0 | 0.0 | 0.0 | (225.0) |
| **Unlevered Free Cash Flow (UFCF)** | **706.4** | **979.6** | **1,121.6** | **1,278.0** | **1,425.6** | **5,511.2** |
| EOY Discount Period (`t`) | 1.0 | 2.0 | 3.0 | 4.0 | 5.0 | — |
| Discount Factor (`WACC = 7.78%`) | 0.9278 | 0.8608 | 0.7987 | 0.7410 | 0.6875 | — |
| **PV of Explicit UFCF** | **655.4** | **843.2** | **895.8** | **947.0** | **980.2** | **4,321.8** |

**Enterprise-to-Equity Bridge (Base Case — Perpetuity Growth vs. Exit Multiple Cross-Check):**
- **PV of Explicit 5-Year UFCF:** **€4,321.8M**
- **Perpetuity Growth Terminal Value (`g = 2.50%`, Primary):** Undiscounted TV = `€1,425.6M × 1.025 / (7.78% − 2.50%)` = **€27,673.7M** (implies a conservative **10.5x FY2030E EV/EBITDA**). Discounted at EOY `t = 5.0` → **PV of TV = €19,027.0M**.
  - *TV Concentration Disclosure:* Terminal Value represents **81.5% of Implied EV** (€23,348.8M), above the `50%–70%` mature-company diagnostic benchmark. Rather than artificially inflating WACC or depressing `g` to force TV% inside 50%–70%, we retain fundamental EUR assumptions and disclose the exact economic drivers: (1) FY2026E UFCF is temporarily depressed by the final €225M GTF cash settlement and peak Fort Worth/Munich CapEx, and (2) MTU's post-2027 cash inflection and 25–50 year engine aftermarket lifecycles naturally weight intrinsic cash generation beyond Year 5. Cross-checking against Exit Multiple TV (`14.0x` FY30E EBITDA → €528.56/sh) and trading comps confirms our Perpetuity DCF (€411.81/sh) is conservative.
- **Enterprise-to-Equity Bridge (Exact Accounting Integrity):**
  - Implied Enterprise Value (Perpetuity): **€23,348.8M**
  - Less: Corporate Financial Debt (**-€2,200.0M**) & IFRS 16 Lease Liabilities (**-€470.0M**) = Total Gross Debt **-€2,670.0M**
  - Less: Non-Controlling Interests (**-€57.0M**) | Preferred Stock (**€0.0M**)
  - Plus: Cash & Cash Equivalents (**+€1,563.0M**)
  - Plus: Non-Operating Equity Investments (**€0.0M**) — *Note: MTU's €664M equity-method JV carrying value (MTU Zhuhai, EME Aero) is NOT added back because JV profits (€107M FY25A) are already consolidated inside MTU's EBIT and UFCF, preventing double-counting.*
  - **Implied Equity Value:** **€22,184.8M** ÷ **53.871M** fully diluted shares (`€600M 2033 CB` anti-dilutive at €578.29 strike, included in Gross Debt) = **€411.81 per share** (+16.4% vs. €353.90).
  - *Unfunded Pension Sensitivity Note:* MTU's €648M unfunded pension provision is treated as an operating liability (service cost expensed in EBIT, consistent with MTU's own Net Financial Debt definition). Deducting the after-tax pension liability (€457M at 29.5% tax) as debt-like would trim intrinsic value by €8.48/share to €403.33/share—still leaving +14.0% DCF upside and +19.4% blended upside.

### C. Live 5×5 DCF Sensitivity Matrix (`WACC × Terminal Growth g`, €/share)

| WACC \ Terminal Growth (`g`) | **1.50%** | **2.00%** | **2.50% (Base)** | **3.00%** | **3.50%** |
|---|---|---|---|---|---|
| **6.78% (-100 bps)** | €427.47 | €467.79 | €517.53 | €580.43 | €662.51 |
| **7.28% (-50 bps)** | €386.82 | €419.55 | €459.13 | **€507.95** | €569.68 |
| **7.78% (Base WACC)** | €352.68 | €379.69 | **[€411.81]** | €450.66 | €498.58 |
| **8.28% (+50 bps)** | €323.59 | **€346.20** | €372.71 | €404.25 | €442.38 |
| **8.78% (+100 bps)** | €298.53 | €317.67 | €339.86 | €365.89 | €396.85 |

*Highlighted center cell (`€411.81`) matches `DCF!C57` identically. Base DCF Low / Base / High range (`±50 bps WACC & ±50 bps g`): **€346.20 – €411.81 – €507.95**.*

---

## 4. COMPARABLE COMPANY ANALYSIS (`Comparable Companies` Tab)

We benchmark MTU against **8 global aerospace propulsion, aftermarket, and European defense peers** normalized to EUR at 2026-11-27 close FX (`EUR/USD = 1.0972`, `GBP/EUR = 1.1904`; Source: Yahoo Finance).

| Company | Ticker | Mkt Cap (€M) | EV (€M) | LTM Rev (€M) | LTM EBITDA (€M) | EBITDA Mgn | EV/Rev (LTM) | EV/EBITDA (LTM) | Trailing P/E | Forward P/E |
|---|---|---|---|---|---|---|---|---|---|---|
| Safran S.A. | SAF.PA | 125,806 | 125,538 | 33,569 | 6,124 | 18.2% | 3.7x | 20.5x | 32.7x | 24.3x |
| GE Aerospace | GE | 305,086 | 315,124 | 47,918 | 10,587 | 22.1% | 6.6x | 29.8x | 36.2x | 34.8x |
| Rolls-Royce Holdings | RR.L | 128,858 | 127,214 | 27,575 | 6,067 | 22.0% | 4.6x | 21.0x | 36.8x | 26.1x |
| RTX Corporation | RTX | 244,107 | 272,764 | 87,483 | 15,457 | 17.7% | 3.1x | 17.6x | 32.3x | 24.5x |
| Howmet Aerospace | HWM | 78,795 | 82,545 | 8,869 | 2,786 | 31.4% | 9.3x | 29.6x | 42.6x | 32.7x |
| TransDigm Group | TDG | 58,476 | 88,237 | 9,622 | 4,882 | 50.7% | 9.2x | 18.1x | 33.1x | 21.0x |
| Airbus SE | AIR.PA | 154,814 | 156,461 | 76,629 | 8,971 | 11.7% | 2.0x | 17.4x | 25.2x | 22.6x |
| BAE Systems plc | BA.L | 67,411 | 74,828 | 34,974 | 4,468 | 12.8% | 2.1x | 16.7x | 27.7x | 20.2x |
| **Maximum** | — | — | — | — | — | **50.7%** | **9.3x** | **29.8x** | **42.6x** | **34.8x** |
| **75th Percentile** | — | — | — | — | — | **24.4%** | **7.2x** | **23.1x** | **36.4x** | **27.7x** |
| **Peer Median (8 Peers)** | — | — | — | — | — | **20.1%** | **4.2x** | **19.3x** | **32.9x** | **24.4x** |
| **25th Percentile** | — | — | — | — | — | **16.4%** | **2.9x** | **17.6x** | **31.1x** | **22.2x** |
| **Minimum** | — | — | — | — | — | **11.7%** | **2.0x** | **16.7x** | **25.2x** | **20.2x** |
| **MTU Aero Engines (Subject)** | **MTX.DE** | **19,065** | **20,229** | **9,523** | **1,805** | **19.0%** | **2.1x** | **11.2x** | **19.2x** | **17.3x (FY27E)** |

**Applied Peer-Discounted Multiples Rationale (`[ASSUMPTION]`):**
- **FY2027E EV/EBITDA (Base 13.0x | Range 11.5x–14.5x):** Represents a **~32% structural discount** to the 8-peer LTM EV/EBITDA median (19.3x) and ~37% discount to Safran (20.5x), explicitly penalizing MTU for its ~68% lower-margin MRO revenue mix and Pratt & Whitney concentration. Applying 13.0x to FY2027E IFRS EBITDA (€2,041.5M) yields EV €26,539.5M → Equity €25,375.5M → **€471.05/sh** (Range: **€414.21 – €527.90**).
- **FY2027E Diluted P/E (Base 21.0x | Range 18.0x–24.0x):** Represents a **~14% discount** to peer forward P/E median (24.4x) and Safran (24.3x), consistent with MTU's pre-powder-metal historical multiple band as cash conversion rebounds >80%. Applying 21.0x to FY2027E Diluted EPS (€20.42) yields **€428.88/sh** (Range: **€367.62 – €490.15**).

---

## 5. VALUATION RECONCILIATION, SCENARIOS & CATALYSTS

### A. Blended 12-Month Target Price (`Valuation Summary` Tab)

| Valuation Methodology | Weight | Low (€) | Base (€) | High (€) | Weighted Base (€) | Basis / Notes |
|---|---|---|---|---|---|---|
| **DCF — Perpetuity Growth (Primary)** | **50%** | €346.20 | €411.81 | €507.95 | €205.91 | EUR WACC 7.78%, `g = 2.50%`, EOY `t = 5.0` |
| **Trading Comps — FY2027E EV/EBITDA** | **25%** | €414.21 | €471.05 | €527.90 | €117.76 | 11.5x / 13.0x / 14.5x FY27E EBITDA (€2,041.5M) |
| **Trading Comps — FY2027E Diluted P/E** | **25%** | €367.62 | €428.88 | €490.15 | €107.22 | 18.0x / 21.0x / 24.0x FY27E EPS (€20.42) |
| DCF — Exit EV/EBITDA (Cross-Check) | 0% | €457.99 | €528.56 | €611.46 | €0.00 | 13.0x / 14.0x / 15.0x FY30E EBITDA (0% weight) |
| 52-Week Trading Range (Reference) | 0% | €265.20 | €353.90 | €400.21 | €0.00 | XETRA 52W close range through 2026-11-27 |
| **Blended 12-Month Target Price** | **100%** | **€368.55** | **€430.89** | **€508.49** | **€430.89** | **Rounded Headline Target: €431.00 (+21.8% → BUY)** |

### B. Bear / Base / Bull Scenario Cross-Check

| Scenario | Prob. | FY25-30E Rev CAGR | FY30E EBIT Mgn | FY30E FCF (€M) | DCF Value (€) | Blended Value (€) | Weighted Contrib. | Implied Return |
|---|---|---|---|---|---|---|---|---|
| **Bear Case (`Case=1`)** | 20% | +6.4% | 13.5% | €1,070.3M | €293.48 | **€343.35** | €68.67 | -3.0% |
| **Base Case (`Case=2`)** | 60% | +9.2% | 15.3% | €1,390.6M | €411.81 | **€430.89** | €258.53 | +21.8% |
| **Bull Case (`Case=3`)** | 20% | +11.8% | 16.6% | €1,675.6M | €539.72 | **€519.72** | €103.94 | +46.9% |
| **Probability-Weighted EV** | **100%** | **+9.2%** | **15.2%** | — | **€413.73** | **€431.15** | **€431.15** | **+21.8%** |

### C. Key 12-Month Catalysts & Risks to Target Price
- **Catalysts:** (1) **FY2026 Full-Year Results & FY2027 Guidance (Feb 2027)** — First official FY2027 FCF/CCR outlook post-GTF powder metal settlement plus significant dividend hike toward 30%–40% payout; (2) **Q1/H1 2027 Cash Conversion Print (Apr/Jul 2027)** — Demonstrating >75%–80% quarterly CCR without GTF drag, triggering institutional multiple re-rating toward peers; (3) **GTF Advantage Fleet Ramp & AOG Reduction (H1–H2 2027)** — Validating 2x time-on-wing durability; (4) **European Defense / EJ200 & UAV Order Wins (2027)** — Incremental awards above zero-FCAS CMD baseline.
- **Key Risks to Target:** Renewed GTF technical/durability issues or extended AOG compensation into 2027; EUR appreciation toward USD/EUR 1.22+ (-€20M EBIT / -€300M rev per 5¢ move); slower MRO margin expansion at Fort Worth/Jinwan; or heavier-than-expected upfront next-gen GTF investment weighing on 2028–2030 FCF.

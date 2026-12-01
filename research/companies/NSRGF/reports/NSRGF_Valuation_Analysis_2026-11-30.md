**DRAFT — FOR INTERNAL ANALYST REVIEW ONLY (NOT INVESTMENT ADVICE)**

# VALUATION ANALYSIS: NESTLÉ S.A. (`SIX: NESN.SW` / `OTC: NSRGF`)

- **Report Date:** 2026-11-30 *(Market Close: 2026-11-27)*
- **Prepared for Review By:** `[ANALYST NAME — REVIEW REQUIRED]`
- **Rating (Standardized Scale):** **BUY** *(>= +15.0% 12-Month Expected Price Return Threshold)*
- **Current Share Price (`SIX: NESN.SW`, 2026-11-27 Close):** **CHF 87.34** *(52-Week Range: CHF 69.03 – CHF 88.12)*
- **12-Month Price Target:** **CHF 103.00** *(**+17.9%** price return; **+21.5%** total return incl. 3.6% FY26E dividend yield of CHF 3.15)*
- **Companion US OTC (`NSRGF`, 1:1 Ordinary Share) FX Parity @ `USD/CHF 0.8345`:** Spot Close **USD 104.00** *(FX parity USD 104.66; 52W USD 87.18 – USD 105.38)* | Implied 12M FX Parity **USD 123.43** *(**+18.7%** vs. USD 104.00)*
- **Scenario Implied Targets:** **Bear CHF 80.00 (`-8.4%`)** | **Base CHF 103.00 (`+17.9%`)** | **Bull CHF 129.00 (`+47.7%`)**
- **Linked Financial Model:** `research/companies/NSRGF/models/NSRGF_Financial_Model_2026-11-30.xlsx` *(9 canonical tabs, 1,413 live formulas, 0 errors, 0 uncached, `validate_dcf.py` PASS)*

---

## 1. EXECUTIVE VALUATION SUMMARY

We initiate coverage on **Nestlé S.A. (`SIX: NESN.SW` / `OTC: NSRGF`)** with a **BUY** rating and a 12-month blended price target of **CHF 103.00** (implied USD 123.43 parity for `NSRGF` at `USD/CHF = 0.8345`), representing **+17.9% price upside** (**+21.5% total return** including the `3.6%` FY26E CHF dividend yield) from the 2026-11-27 close of **CHF 87.34**.

The central valuation mispricing in Nestlé stems from the market valuing its standalone operating business at essentially **peer-median multiples (`13.2x` LTM Adjusted Operating EBITDA vs. global consumer staples median `12.9x`)** despite:
1. **A Massive Unrecognized Non-Operating Asset Cushion — L'Oréal (`20.2%` Stake):** Nestlé owns **107,621,021 shares** of L'Oréal S.A. (`EPA: OR.PA`; FY2025 FS Note 14.1, p. 151). At `OR.PA = €443.80` and `EUR/CHF = 0.9155` (2026-11-27 close), this stake has a **gross mark-to-market value of CHF 43,726 million (`CHF 16.98/share`, or `19.4%` of Nestlé's CHF 224.9 billion market capitalization)**—over **CHF 34.8 billion** above its CHF 8,963 million historical equity-method carrying value. Applying a conservative `5.0%` holding/liquidity discount yields **CHF 41,540 million (`CHF 16.13/share`)**, plus **CHF 2,674 million** carrying value for other Associates & JVs (**Froneri**, **Cereal Partners Worldwide**, **IVC Evidensia**) and **CHF 3,600 million** in signed H1 2027 cash proceeds from the **Peranel 50:50 Waters JV (`CHF 2.8B`)** and **Mainstream VMS sale (`CHF 0.8B`)**. Backing these **CHF 47,814 million** in non-operating assets out of Nestlé's CHF 281.9 billion headline EV exposes a **Market-Implied Standalone Operating EV of just CHF 234.1 billion (`13.2x` LTM Adj. Operating EBITDA; `12.6x` FY27E Adj. Operating EBITDA)**.
2. **Visible Volume-Led (RIG) Operational Inflection:** Under CEO Philipp Navratil and Chairman Pablo Isla, quarterly Real Internal Growth (`RIG`) has accelerated sequentially from `0.2%` (H1 25) → `1.2%` (Q1 26) → `1.8%` (Q2 26) → **`2.8%` (Q3 26)**—positive across every operating segment—while coffee/cocoa COGS deflation and **CHF 3.0 billion** in cumulative **Fuel for Growth** savings (`CHF 1.7B` achieved through H1 26) position UTOP margins to expand `+240 bps` from `16.1%` (FY25A) to **`18.5%`** by FY30E `[ASSUMPTION]`.
3. **Rapid Balance Sheet Deleveraging:** Pausing share buybacks through FY28E, harvesting **CHF 3.6 billion** in signed H1 2027 divestiture proceeds, and sustaining `CHF 9.7B–12.6B` annual Free Cash Flow reduce Net Financial Debt from **CHF 56.7B (`3.19x` Adj. EBITDA)** at H1 2026A to **CHF 45.5B (`2.44x`)** in FY27E and **CHF 37.4B (`1.77x`)** by FY30E `[ASSUMPTION]`.

### Blended Valuation Reconciliation (`Valuation Summary` Tab)

| Valuation Methodology | Weight | Low (CHF) | Base (CHF) | High (CHF) | Weighted Base (CHF) | OTC Parity (USD) | Key Basis / Parameters |
|---|---:|---:|---:|---:|---:|---:|---|
| **DCF — Perpetuity Growth (EOY)** | 30% | 95.48 | **121.61** | 168.27 | 36.48 | 145.73 | CHF WACC `5.04%` (±50 bps), `g = 1.50%` (±50 bps), EOY discounting + Net L'Oréal/HFS |
| **DCF — Terminal Exit Multiple (EOY)** | 25% | 90.55 | **98.85** | 107.52 | 24.71 | 118.46 | FY30E IFRS EBITDA × `13.5x` (±1.0x), CHF WACC `5.04%` (±50 bps) + Net L'Oréal/HFS |
| **Global Staples Trading Comps** | 25% | 78.84 | **85.19** | 101.30 | 21.30 | 102.08 | 65% Op EV/FY27E EBITDA (`12.9x` Med) + 35% Fwd P/E (`16.8x` Med) across 9 peers |
| **Sum-of-the-Parts (SOTP)** | 20% | 89.33 | **100.31** | 111.29 | 20.06 | 120.21 | Coffee `15.5x`, Petcare `17.0x`, Nutrition `13.5x`, Food `11.0x` + Net L'Oréal & HFS |
| **Blended 12M Target (Raw)** | **100%** | **88.85** | **102.55** | **124.94** | **102.55** | **122.89** | **100% Standalone Multi-Methodology Blend** |
| **Published 12M Target (Rounded)** | — | — | **CHF 103.00** | — | **CHF 103.00** | **123.43** | **+17.9% Price Return / +21.5% Total Return → BUY** |

*Source: `NSRGF_Financial_Model_2026-11-30.xlsx` (`Valuation Summary` tab); market close 2026-11-27 (`NESN.SW CHF 87.34`, `NSRGF USD 104.00`, `USD/CHF = 0.8345`). All forward metrics `[ASSUMPTION]`.*

---

## 2. CHF NOMINAL WACC BUILD (`WACC` TAB)

To preserve strict currency consistency with Nestlé's audited IFRS Swiss franc financial statements and primary `SIX: NESN.SW` listing, all cash flows and discount rates are constructed strictly in **CHF nominal terms** using 3-tranche **gross-capitalization weights (`E + D + P`, excluding NCI)**:

| WACC Component | Symbol | Value | Source / Institutional Rationale |
|---|---|---:|---|
| Swiss 10-Year Confederation Bond Yield | `Rf` | `0.58%` | Trading Economics / SNB 10Y Swiss sovereign yield as of 2026-11-30 |
| Equity Beta (Blume-Adjusted Blend) | `Beta` | `0.85x` | 5Y monthly `NESN.SW` vs. `^SSMI` (`0.984` raw / `0.989` Blume) blended toward global staples (`0.70–0.75`) to strip out Nestlé's ~15% SMI self-weight `[ASSUMPTION]` |
| Blended Equity Risk Premium (DM + EM CRP) | `ERP` | `6.30%` | Damodaran mature-market ERP (`5.50%`) + `0.80%` revenue-weighted Emerging Market Country Risk Premium (40.6% EM sales mix) `[ASSUMPTION]` |
| **Cost of Equity (CHF Nominal)** | **`Ke`** | **`5.94%`** | `= 0.58% + 0.85 × 6.30%` |
| CHF-Equivalent Pre-Tax Cost of Debt | `Kd` | `2.35%` | Aligned with H1 26 reported `2.5%` average cost of net debt & Nestlé AA-/Aa3 CHF 10Y bond curve (`1.63%–2.50%`, FY25 Note 12.1d) `[ASSUMPTION]` |
| Underlying Effective Tax Rate | `Tax` | `22.30%` | Active Case effective tax rate (matches H1 26A underlying `22.3%`, FY25A `22.1%`) |
| **After-Tax Cost of Debt (CHF)** | **`Kd(1-T)`** | **`1.83%`** | `= 2.35% × (1 - 22.30%)` |
| Equity Market Capitalization (TSM Diluted) | `E` | `CHF 224,918M` | `78.16%` weight (`CHF 87.34 × 2,575.20M` TSM diluted shares) |
| Total Gross Financial Debt (incl. IFRS 16) | `D` | `CHF 62,845M` | `21.84%` weight (H1 2026A BS: ST `CHF 16,345M` + LT `CHF 46,500M`) |
| Preferred Stock | `P` | `CHF 0M` | `0.00%` weight (H1 2026A BS; sum of weights `= 100.00%`) |
| **CHF Nominal WACC** | **`WACC`** | **`5.04%`** | `= (78.16% × 5.94%) + (21.84% × 1.83%)` *(~220–250 bps below USD WACC due to Swiss low inflation/Rf)* |

---

## 3. STANDALONE OPERATING DCF & L'ORÉAL MTM EQUITY BRIDGE (`DCF` TAB)

### Strict Separation & No Double-Counting Architecture

Nestlé reports **Income from Associates & Joint Ventures** (`CHF 1,143M` in FY25A; `CHF 507M` in H1 26A) **below Operating Profit (EBIT)** on its IFRS Income Statement. Our DCF builds 5-year Unlevered Free Cash Flow (`UFCF`) strictly from **Standalone Operating Profit (IFRS EBIT)**—where Share-Based Compensation (`CHF 134M–152M/yr`) remains strictly expensed and L'Oréal / Froneri / CPW equity income and dividends are **100% excluded**. In FY26E, we transparently add back the **CHF 4,300 million** non-cash VMS held-for-sale write-down (`CHF 1.3B`) and Russian deconsolidation net-asset/CTA accounting charges (`CHF 3.0B`, matching Nestlé's cash flow statement add-backs) so FY26E cash flow reflects true recurring operational generation (`CHF 9,905M` UFCF; `CHF 9,727M` levered FCF vs. `> CHF 9.0B` guidance). Cash flows are discounted using strict **End-of-Year (`EOY`) discounting (`t = 1.0, 2.0, 3.0, 4.0, 5.0`)**.

### Base Case 5-Year Standalone Operating UFCF Projection (`CHF Millions`)

| Line Item (`CHF M`) | FY2025A | FY2026E | FY2027E | FY2028E | FY2029E | FY2030E | 5Y CAGR |
|---|---:|---:|---:|---:|---:|---:|---:|
| **Total Group Sales (IFRS)** | **89,490** | **89,827** | **87,465** | **89,044** | **91,886** | **94,886** | **+1.2%** |
| Operating Profit (IFRS EBIT — Excl. L'Oréal/JVs) | 12,277 | 9,020 | 13,908 | 15,253 | 16,062 | 16,823 | +6.5% |
| *Plus: FY26E Non-Cash Write-Down / Russia CTA* | *1,136* | *4,300* | *0* | *0* | *0* | *0* | *—* |
| Cash-Basis Operating EBIT (SBC Expensed) | 13,413 | 13,320 | 13,908 | 15,253 | 16,062 | 16,823 | +4.6% |
| Less: Cash Operating Taxes (`22.3%` Base) | (2,991) | (2,970) | (3,102) | (3,401) | (3,582) | (3,752) | — |
| **NOPAT (Excl. Associates & JVs)** | **10,422** | **10,350** | **10,807** | **11,852** | **12,480** | **13,072** | **+4.6%** |
| Plus: Depreciation & Amortization | 3,633 | 3,593 | 3,367 | 3,428 | 3,538 | 3,653 | +0.1% |
| Less: Total CapEx (PP&E + Intangibles) | (4,911) | (4,420) | (4,478) | (4,559) | (4,705) | (4,858) | -0.2% |
| Plus/(Less): Change in Net Working Capital | 136 | 382 | 492 | 471 | 407 | 380 | — |
| **Standalone Operating UFCF** | **9,280** | **9,905** | **10,188** | **11,192** | **11,720** | **12,246** | **+5.7%** |
| *EOY Discount Period (Years)* | *—* | *1.0* | *2.0* | *3.0* | *4.0* | *5.0* | *—* |
| *EOY Discount Factor (`WACC = 5.04%`)* | *—* | *0.9520* | *0.9064* | *0.8629* | *0.8215* | *0.7821* | *—* |
| **Present Value of Explicit UFCF** | — | **9,430** | **9,234** | **9,657** | **9,628** | **9,578** | **Sum: 47,528** |

*Note: FY2027E sales decline `-2.6%` solely due to signed deconsolidations of NW&PB (`Peranel JV`, ~CHF 3.6B), Mainstream VMS (`CHF 1.0B`), and full-year Russia wrap (`CHF 1.8B`); retained core portfolio compounds at `+3.9%–4.5%` OG (`+2.8%–3.3%` CHF). All projections `[ASSUMPTION]`.*

### Enterprise-to-Equity Bridge & Terminal Value Diagnostic (`CHF Millions`)

| Valuation Bridge Line Item (`CHF M`, except per share) | Perpetuity Growth (`g = 1.50%`) | Exit Multiple (`13.5x` EBITDA) |
|---|---:|---:|
| PV of Explicit 5-Year Operating UFCF (`FY26E–FY30E`, EOY) | 47,528 | 47,528 |
| Undiscounted Terminal Value (`EOY Year 5`) | 351,367 | 276,432 |
| Present Value of Terminal Value (`EOY t = 5.0`, `5.04%` WACC) | **274,812** | **216,204** |
| **Implied Standalone Operating Enterprise Value** | **322,340** | **263,732** |
| *Terminal Value % of Operating EV (Diagnostic)* | *85.3%* | *82.0%* |
| Less: Total Gross Financial Debt (H1 2026A BS, incl. IFRS 16 Leases) | (62,845) | (62,845) |
| Less: Preferred Stock (`0`) & Non-Controlling Interests (`274`) | (274) | (274) |
| Plus: Cash & Short-Term Investments (H1 2026A BS) | 6,134 | 6,134 |
| **Plus: Net MTM L'Oréal Stake (`107.62M` sh × `€443.80` × `0.9155` × `95%`)** | **41,540** | **41,540** |
| Plus: Other Associates/JVs (`2,674` Book) + Signed H1 27 Divestiture Proceeds (`3,600`) | 6,274 | 6,274 |
| **Implied Total Equity Value Attributable to Nestlé S.A.** | **313,169** | **254,561** |
| Fully Diluted Shares Outstanding (TSM: `2,572.20M` Basic + `3.00M` RSUs) | 2,575.20M | 2,575.20M |
| **Implied Share Price — Primary (`SIX: NESN.SW`, CHF)** | **CHF 121.61** | **CHF 98.85** |
| **Implied Share Price — USD Equivalent (`OTC: NSRGF` @ `0.8345`)** | **$145.73** | **$118.46** |
| Implied Exit Multiple (`TV / FY30E IFRS EBITDA`) | `17.2x` | `13.5x` |

**Terminal Value Concentration Diagnostic Disclosure:** Terminal Value represents **`85.3%`** of Standalone Operating EV under the Perpetuity Growth method (`82.0%` under Exit Multiple), above the standard `50%–70%` mature-company diagnostic benchmark. This elevation is a **mathematical consequence of Swiss franc nominal interest rates (`Rf = 0.58%`, `WACC = 5.04%`)** over a standard 5-year explicit horizon for a perpetual consumer-staples franchise—NOT an aggressive terminal growth rate (`g = 1.50%`, representing `354 bps` spread below WACC). In strict adherence to institutional valuation discipline, we retain fundamental CHF WACC and `g` rather than artificially inflating discount rates, and balance Perpetuity DCF (`30%` weight) with Exit Multiple DCF (`25%` weight, `CHF 98.85`), Global Trading Comps (`25%` weight, `CHF 85.19`), and SOTP (`20%` weight, `CHF 100.31`).

### Live 5×5 Perpetuity DCF Sensitivity Matrix (`WACC × Terminal Growth g`, CHF/Share)

| WACC \ Terminal `g` | `0.50%` | `1.00%` | **`1.50%` (Base)** | `2.00%` | `2.50%` |
|---|---:|---:|---:|---:|---:|
| `4.04%` (`-100 bps`) | CHF 126.28 | CHF 145.16 | CHF 171.49 | CHF 210.74 | CHF 275.52 |
| `4.54%` (`-50 bps`) | CHF 109.98 | CHF 123.92 | CHF 142.44 | CHF 168.27 | CHF 206.78 |
| **`5.04%` (Base)** | **CHF 97.27** | **CHF 107.93** | **[CHF 121.61]** | **CHF 139.79** | **CHF 165.13** |
| `5.54%` (`+50 bps`) | CHF 87.09 | CHF 95.48 | CHF 105.94 | CHF 119.36 | CHF 137.19 |
| `6.04%` (`+100 bps`) | CHF 78.75 | CHF 85.50 | CHF 93.72 | CHF 103.99 | CHF 117.16 |

### L'Oréal Holding / Liquidity Discount Sensitivity (`20.2%` Stake = `107.62M` Shares)

| Discount Assumption | Net L'Oréal Value (`CHF M`) | Per Nestlé Share (`CHF`) | Implied Perpetuity DCF (`CHF`) | Implied Exit-Mult DCF (`CHF`) |
|---|---:|---:|---:|---:|
| `0%` Discount (Full MTM — Swiss Participation Relief) | 43,726 | CHF 16.98 | CHF 122.46 | CHF 99.70 |
| **`5%` Discount (Base Case — Block Liquidity Friction)** | **41,540** | **CHF 16.13** | **CHF 121.61** | **CHF 98.85** |
| `10%` Discount (Conservative Tax/Conglomerate Buffer) | 39,354 | CHF 15.28 | CHF 120.76 | CHF 98.00 |

---

## 4. GLOBAL CONSUMER STAPLES TRADING COMPARABLES (`Comparable Companies` TAB)

Benchmarking Nestlé against **9 global consumer staples peers** (`UL`, `MDLZ`, `PEP`, `KO`, `BN.PA`, `PG`, `HSY`, `KHC`, `GIS`) using Yahoo Finance market data as of `2026-11-27/30` (normalized to USD millions):

| Company | Ticker | Mkt Cap ($M) | EV ($M) | LTM Rev ($M) | EBITDA Margin | LTM Rev Growth | LTM EV/EBITDA | Fwd P/E |
|---|---|---:|---:|---:|---:|---:|---:|---:|
| Unilever PLC | `UL` | 140,163 | 166,330 | 50,620 | 21.5% | +0.5% | 15.3x | 16.8x |
| Mondelēz International | `MDLZ` | 84,406 | 105,112 | 39,898 | 18.1% | +2.3% | 14.6x | 19.8x |
| PepsiCo, Inc. | `PEP` | 193,203 | 233,921 | 98,241 | 19.5% | +5.6% | 12.2x | 16.5x |
| The Coca-Cola Company | `KO` | 414,381 | 440,264 | 51,054 | 34.2% | +7.4% | 25.2x | 27.3x |
| Danone S.A. | `BN.PA` | 48,135 | 58,105 | 30,150 | 16.4% | +1.4% | 11.7x | 16.2x |
| Procter & Gamble Co. | `PG` | 400,235 | 423,795 | 87,922 | 28.5% | +4.0% | 16.9x | 23.3x |
| The Hershey Company | `HSY` | 35,664 | 40,417 | 12,258 | 25.6% | +3.0% | 12.9x | 18.8x |
| The Kraft Heinz Company | `KHC` | 30,271 | 46,370 | 24,778 | 21.8% | -2.0% | 8.6x | 12.5x |
| General Mills, Inc. | `GIS` | 18,348 | 31,531 | 18,297 | 18.7% | -2.8% | 9.2x | 10.9x |
| **Maximum** | — | — | — | — | **34.2%** | **+7.4%** | **25.2x** | **27.3x** |
| **75th Percentile** | — | — | — | — | **25.6%** | **+4.0%** | **15.3x** | **19.8x** |
| **Peer Median** | — | — | — | — | **21.5%** | **+2.3%** | **12.9x** | **16.8x** |
| **25th Percentile** | — | — | — | — | **18.7%** | **+0.5%** | **11.7x** | **16.2x** |
| **Minimum** | — | — | — | — | **16.4%** | **-2.8%** | **8.6x** | **10.9x** |
| *Nestlé — Headline Consolidated* | `NESN.SW` | *269,524* | *337,811* | *105,897* | *20.1%* | *+0.4%* | *15.9x* | *19.1x* |
| **Nestlé — Standalone OpCo (Ex-L'Oréal)** | **`OpCo`** | **212,228** | **280,514** | **105,897** | **20.1%** | **+0.4%** | **13.2x** | **16.9x** |

- **Key Relative Takeaway:** On a naive consolidated basis (`15.9x` EV/EBITDA, `19.1x` FY27E Underlying P/E), Nestlé appears to trade at a 2–3x premium to packaged food peers. **Once the CHF 47.8B in non-operating L'Oréal MTM & JV/HFS value is stripped out, Nestlé's core Operating Business trades at just `13.2x` LTM Adj. Operating EBITDA (`16.9x` ex-L'Oréal P/E)**—virtually identical to the 9-peer median (`12.9x` / `16.8x`) despite Purina Petcare and Nespresso/Nescafé representing ~48% of Group sales!
- Applying peer 25th/Median/75th multiples (`11.7x / 12.9x / 15.3x` EV/EBITDA on FY27E Adj. Operating EBITDA `CHF 18,613M` + L'Oréal/HFS bridge = `CHF 81.30 / CHF 89.59 / CHF 106.97`, weighted 65%; plus `16.2x / 16.8x / 19.8x` Fwd P/E on FY27E Underlying EPS `CHF 4.58` = `CHF 74.26 / CHF 77.01 / CHF 90.77`, weighted 35%) yields our conservative **Blended Comps range of CHF 78.84 – CHF 85.19 – CHF 101.30**.

---

## 5. SUM-OF-THE-PARTS (SOTP) VALUATION (`Valuation Summary` TAB)

Valuing Nestlé's post-Peranel / post-VMS **FY2027E four core product pillars** at category-appropriate institutional multiples plus live MTM non-operating assets yields **`CHF 100.31/share`** (`Low CHF 89.33 – High CHF 111.29`):

| Business Pillar / Asset | FY27E Sales (`CHF M`) | FY27E Adj. EBITDA (`CHF M`) | Applied Multiple (Low / Base / High) | Base Implied EV (`CHF M`) | Per Share (`CHF`) |
|---|---:|---:|---:|---:|---:|
| **Coffee** (Nescafé, Nespresso, Starbucks) | 25,813 | 5,963 | `14.0x / 15.5x / 17.0x` | 92,423 | CHF 35.89 |
| **Petcare** (Purina Global Franchise) | 19,241 | 5,003 | `15.5x / 17.0x / 18.5x` | 85,044 | CHF 33.02 |
| **Nutrition** (Infant, Medical & Core NHS) | 16,806 | 4,000 | `12.0x / 13.5x / 15.0x` | 53,997 | CHF 20.97 |
| **Food & Snacks** (KitKat, Maggi, Milo, Frozen) | 24,691 | 5,284 | `10.0x / 11.0x / 12.0x` | 58,124 | CHF 22.57 |
| *Less: Unallocated Corporate & R&D Overhead* | *—* | *(1,637)* | *`12.5x / 13.5x / 14.5x`* | *(22,093)* | *(CHF 8.58)* |
| **Total SOTP Standalone Operating EV** | **86,551** | **18,613** | **Implied `14.4x`** | **267,494** | **CHF 103.87** |
| **Plus: L'Oréal 20.2% Stake (Net of 5% Base Disc)** | — | — | `10% / 5% / 0% Disc` | **41,540** | **CHF 16.13** |
| Plus: Other JVs (`2,674`) + Signed H1 27 Proceeds (`3,600`) | — | — | Book / Signed Cash | 6,274 | CHF 2.44 |
| Less: Net Financial Debt (`56,711`) & NCI (`274`) | — | — | H1 2026A Actuals | (56,985) | (CHF 22.13) |
| **Total SOTP Implied Equity Value** | — | — | **Low CHF 89.33 / High CHF 111.29** | **258,323** | **CHF 100.31** |

---

## 6. SCENARIO ANALYSIS & PROBABILITY-WEIGHTED EXPECTED VALUE

| Scenario (Workbook `Case` Selector) | Prob. | FY25A–30E CHF Rev CAGR | FY30E UTOP Margin | FY30E IFRS EBIT Margin | Terminal `g` / Exit | Implied Target (`CHF`) | Weighted Contrib. (`CHF`) |
|---|---:|---:|---:|---:|---:|---:|---:|
| **Bear Case (`Case = 1`)** | 25% | `-0.4%` | `17.0%` | `15.8%` | `1.00%` / `12.0x` | **CHF 79.65** *(Rnd CHF 80)* | CHF 19.91 |
| **Base Case (`Case = 2`)** | 55% | `+1.2%` | `18.5%` | `17.7%` | `1.50%` / `13.5x` | **CHF 102.55** *(Rnd CHF 103)* | CHF 56.41 |
| **Bull Case (`Case = 3`)** | 20% | `+2.7%` | `19.9%` | `19.4%` | `2.00%` / `15.0x` | **CHF 129.32** *(Rnd CHF 129)* | CHF 25.86 |
| **Probability-Weighted Expected Value** | **100%** | — | — | — | — | — | **CHF 102.18 (`+17.0%`)** |

*The probability-weighted expected value (`CHF 102.18` / `$122.45` USD) aligns within `0.8%` of our `CHF 103.00` blended target and reflects a highly asymmetric **2.1x Bull-to-Bear risk/reward skew** (`+CHF 41.66` Bull upside vs. `-CHF 7.34` Bear downside from `CHF 87.34`), buffered by the `CHF 16.13/sh` L'Oréal stake and `3.6%` CHF dividend yield.*

---

## 7. KEY CATALYSTS & RISKS TO PRICE TARGET

### Dated Catalysts (Next 12–18 Months)
1. **FY2026 Full-Year Results & 2027 Post-Divestiture Guidance (February 2027):** Confirmation of `>= 2.0%` Q4 2026 RIG, `>= 16.4%` FY26 UTOP margin, `> CHF 9.0B` FCF, and dividend raise to `CHF 3.15` (+1.6%, 67th consecutive year).
2. **H1 2027 Closing of Peranel (NW&PB 50:50 JV) & Mainstream VMS Sale (Q1–Q2 2027):** Receipt of **CHF 3.6 billion** combined cash proceeds (`CHF 2.8B` Platinum Equity + `CHF 0.8B` Yellow Wood), immediate Net Debt drop toward `CHF 45B` (`2.4x`), and `+30–40 bps` structural UTOP margin mix uplift.
3. **H2 2026 – FY2027E Cocoa & Green Coffee COGS Deflation Flow-Through:** Visible `+50–100 bps` Gross Margin expansion as lower hedged arabica/robusta and cocoa costs replace peak 2025 inventory.
4. **Remaining Ice Cream Divestiture to Froneri & Potential L'Oréal Stake Optionality (2027):** Additional non-core cash recycling accelerating deleveraging toward `~2.0x` Net Debt/EBITDA and unlocking buyback resumption by FY29E.

### Key Downside Risks to Target
- **Renewed Commodity or Tariff Shock:** Re-acceleration in green coffee/cocoa futures or US import tariffs preventing Gross Margin recovery past `46.5%` (Bear Case `CHF 80`).
- **Swiss Franc Safe-Haven Surge:** `USD/CHF < 0.78` or `EUR/CHF < 0.88` eroding CHF-reported sales by `> -2.5%/yr` and compressing translated EPS.
- **L'Oréal (`OR.PA`) Multiple De-Rating:** A `-20%` pullback in `OR.PA` directly trims `-CHF 3.23/sh` (`-3.1%`) from Nestlé's equity value.
- **Execution Fatigue:** Commercial disruption from 16,000 headcount reductions or renewed European retailer delistings stalling RIG below `1.5%`.

---

*DRAFT — FOR INTERNAL ANALYST REVIEW ONLY (NOT INVESTMENT ADVICE). Prepared for review by `[ANALYST NAME — REVIEW REQUIRED]` as of 2026-11-30.*

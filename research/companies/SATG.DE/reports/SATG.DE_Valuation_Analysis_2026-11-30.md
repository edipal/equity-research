# VALUATION ANALYSIS — SARTORIUS AG (`SATG.DE` | XETRA: `SRT.DE` / `SRT3.DE`)

> **DRAFT — FOR INTERNAL ANALYST REVIEW ONLY (NOT INVESTMENT ADVICE)**  
> **Report Date:** 2026-11-30 | **Market Close Reference:** 2026-11-27 (Official XETRA / Euronext Paris Close)  
> **Analyst:** `[ANALYST NAME — REVIEW REQUIRED]`  
> **Companion Workbook:** `research/companies/SATG.DE/models/SATG.DE_Financial_Model_2026-11-30.xlsx` (1,343 live formulas, 0 errors, `recalc_xlsx.py` & `validate_dcf.py` PASS)

---

## 1. Headline Valuation Summary & Investment Recommendation

| Valuation Metric | Value | Notes / Basis |
|---|---|---|
| **Recommendation / Rating** | **HOLD** | Standardized Scale: `BUY >= +15%`, `HOLD -10% to +15%`, `SELL <= -10%` |
| **Current Share Price (`SRT.DE` Ordinary / `SATG.DE`)** | **€225.50** | XETRA Official Close 2026-11-27 (Intraday 2026-11-30: €224.50) |
| **12-Month Target Price (`SRT.DE` / `SATG.DE`)** | **€221.00** | Rounded Headline Target (Raw Blended: **€221.17**) |
| **Implied 12-Month Price Return (`SRT.DE`)** | **-2.0%** | Plus ~0.3% FY26E dividend yield (€0.73/sh Ord) = -1.7% Total Return |
| **Current Share Price (`SRT3.DE` Preference)** | **€288.00** | XETRA Close 2026-11-27; `SRT.DE` trades at **-21.7% discount** to `SRT3.DE` |
| **Implied Return vs. `SRT3.DE` (€288.00)** | **-23.3%** | Actionable relative-value preference-to-ordinary switch ahead of July 2028 |
| **Total Diluted Economic Shares Outstanding** | **69.062M** | 34.243M Ordinary + 34.819M Preference (ex-treasury; 9M26 Pres p.20) |
| **Market Cap (`SRT.DE`-Implied / Combined Dual-Class)** | **€15,573.4M / €17,749.6M** | `69.062M × €225.50` = €15,573.4M; True Dual-Class (`Ord+Pref`) = €17,749.6M |
| **Total Gross Debt (9M 2026A, Sept 30, 2026)** | **€3,910.6M** | €3,713.9M Loans & Borrowings + €196.7M IFRS 16 Lease Liabilities |
| **Cash & Cash Equivalents (9M 2026A)** | **€230.7M** | Consolidated Net Debt = **€3,679.9M** (3.33x LTM Ul. EBITDA) |
| **Market-Value Non-Controlling Interest (NCI)** | **€6,180.3M** | 28.5% × `DIM.PA` MCap (€21,641.7M at €222.40) + €12.4M SSB NCI (Book NCI: €1,211.3M) |
| **Non-Operating Equity Investments (AR 2025 Note 36)** | **€32.1M** | Associates & equity instruments (FVTPL/FVOCI) |
| **Enterprise Value (`SRT.DE`-Implied / Combined Dual-Class)** | **€25,401.5M / €27,577.7M** | MV-NCI basis; Combined Dual-Class EV = **24.4x FY26E Ul. EBITDA** |
| **EUR WACC (Gross-Debt Capitalization)** | **7.96%** | Rf 3.27% (German 10Y Bund), Beta 1.15, ERP 5.00%, Pre-Tax Kd 4.35%, Tax 27.0% |
| **Terminal Perpetuity Growth Rate (`g`) / Exit Multiple** | **3.00% / 20.0x** | Base Case `g` = 3.00% (< WACC); Exit = 20.0x FY30E Stat. EBITDA |
| **Scenario Valuation Range (Bear / Base / Bull)** | **€136.00 / €221.00 / €291.00** | Bear `-39.7%` (SELL) / Base `-2.0%` (HOLD) / Bull `+29.0%` (BUY) |

---

## 2. Structural Rigor: Dual-Class Equity & Market-Value `DIM.PA` NCI Bridge

Evaluating Sartorius AG accurately requires resolving **two structural traps** that routinely distort consensus screens and single-ticker financial feeds:

### 2.1 Dual Share Class Accounting (`SRT.DE` vs. `SRT3.DE`)
Yahoo Finance and naive equity screens calculate Market Cap by multiplying all **69.062 million** shares by a single class's price—yielding **€15,573.4 million** using `SRT.DE` (€225.50) or **€19,889.8 million** using `SRT3.DE` (€288.00). Both diverge from true economic equity value by >€2.1 billion:
- **Ordinary Shares (`SRT.DE`):** `34.243M × €225.50 = €7,721.8M` (matching Sartorius IR's €7.72B disclosure).
- **Preference Shares (`SRT3.DE`):** `34.819M × €288.00 = €10,027.8M` (matching Sartorius IR's €10.02B disclosure).
- **True Combined Economic Market Cap:** **`€17,749.6 million`** (blended price **€257.01/share**).

In our model, we use **€17,749.6 million** in `WACC` to compute true economic gross-debt capitalization weights (**81.9% Equity / 18.1% Debt**), while reporting both **Combined Dual-Class Consolidated EV (€27,577.7M)** and **`SRT.DE`-Implied EV (€25,401.5M)** cleanly in our EV bridges. Because ordinary and preference shares have equal 1:1 economic claims on residual equity (save €0.01/share preference dividend = €0.35M/year), we divide Implied Equity Value Attributable to Sartorius AG Shareholders by **69.062 million** total shares to derive intrinsic value per share (€221.00), comparing it directly against `SRT.DE` (€225.50, **-2.0%, HOLD**) while highlighting the **-23.3% implied downside on `SRT3.DE` (€288.00)**.

### 2.2 Market-Value NCI of `DIM.PA` (€6,180.3M) vs. IFRS Book NCI (€1,211.3M)
Sartorius AG consolidates 100% of **Sartorius Stedim Biotech S.A. (`DIM.PA`)** while owning **71.5%** of its share capital. Deducting IFRS Book NCI (€1,211.3 million as of Sept 30, 2026) from a consolidated DCF or EV severely overstates Sartorius AG shareholders' equity because `DIM.PA` trades at ~5.0x book value!
- **`DIM.PA` Market Cap (Nov 27, 2026 close €222.40 × 97.310M shares):** **€21,641.7 million**.
- **28.5% Public Minority Claim on `DIM.PA`:** `28.5% × €21,641.7M = €6,167.9M`.
- **Plus SSB-Level Minor Subsidiary NCI (9M 2026 SSB BS):** `+€12.4M`.
- **Total Market-Value NCI:** **`€6,180.3 million`**—a **€4,969.0 million (€71.95/share)** mark-to-market gap above IFRS Book NCI!

**Proportionate Intrinsic NCI Cross-Check:** When a consolidated DCF yields an Enterprise Value below current market EV (as occurs in a 5-year Perpetuity Growth DCF), deducting fixed *market-value* NCI (€6,180.3M) forces Sartorius AG's 71.5% shareholders to absorb 100% of `DIM.PA`'s valuation premium. To ensure complete analytical transparency, our `DCF` tab reports **both** the standard **Market-Value NCI Bridge** (Exit Multiple **€229.65**; PGR **€95.48**) and a **Proportionate Intrinsic NCI Cross-Check** (`28.5% × (85% × DCF_EV − €2,138.3M SSB Net Debt) + €12.4M`, yielding Exit Multiple **€237.67** and PGR **€136.01**).

---

## 3. Financial Forecast Summary (FY2022A–FY2030E, Base Case)

All forecast figures below link directly to our LibreOffice-recalculated Base Case (`Case = 2`) workbook (`SATG.DE_Financial_Model_2026-11-30.xlsx`):

| EUR Millions (except EPS) | FY2022A | FY2023A | FY2024A | FY2025A | FY2026E | FY2027E | FY2028E | FY2029E | FY2030E |
|---|---|---|---|---|---|---|---|---|---|
| **BPS Revenue** | 3,326.5 | 2,678.2 | 2,690.2 | 2,865.0 | 3,011.1 | 3,297.2 | 3,610.4 | 3,935.3 | 4,269.8 |
| **LPS Revenue** | 848.2 | 717.5 | 690.5 | 673.0 | 716.1 | 759.0 | 800.8 | 844.8 | 887.1 |
| **Total Sales Revenue** | **4,174.7** | **3,395.7** | **3,380.7** | **3,538.1** | **3,727.2** | **4,056.2** | **4,411.2** | **4,780.2** | **5,156.9** |
| *YoY Revenue Growth %* | *+21.0%* | *-18.7%* | *-0.4%* | *+4.7%* | *+5.3%* | *+8.8%* | *+8.8%* | *+8.4%* | *+7.9%* |
| Gross Profit (Statutory IFRS) | 2,178.1 | 1,567.6 | 1,524.4 | 1,636.7 | 1,736.9 | 1,922.6 | 2,121.8 | 2,332.7 | 2,547.5 |
| *Gross Margin %* | *52.2%* | *46.2%* | *45.1%* | *46.3%* | *46.6%* | *47.4%* | *48.1%* | *48.8%* | *49.4%* |
| **Operating Income (Statutory EBIT)** | **1,064.8** | **504.6** | **392.6** | **542.6** | **666.9** | **787.8** | **919.3** | **1,058.4** | **1,197.0** |
| *Statutory EBIT Margin %* | *25.5%* | *14.9%* | *11.6%* | *15.3%* | *17.9%* | *19.4%* | *20.8%* | *22.1%* | *23.2%* |
| **Statutory IFRS EBITDA** | **1,351.9** | **846.9** | **808.5** | **962.7** | **1,090.7** | **1,225.8** | **1,371.1** | **1,523.5** | **1,678.5** |
| **Underlying EBITDA (Non-IFRS)** | **1,410.4** | **962.7** | **945.3** | **1,051.6** | **1,128.7** | **1,255.8** | **1,396.1** | **1,545.5** | **1,698.5** |
| *Underlying EBITDA Margin %* | *33.8%* | *28.3%* | *28.0%* | *29.7%* | *30.3%* | *31.0%* | *31.6%* | *32.3%* | *32.9%* |
| **Net Income (Sartorius AG)** | **678.1** | **205.6** | **84.0** | **154.9** | **257.6** | **324.8** | **401.0** | **482.2** | **564.7** |
| **Statutory Diluted EPS — Ord (€)** | **€9.91** | **€2.99** | **€1.21** | **€2.24** | **€3.73** | **€4.70** | **€5.80** | **€6.98** | **€8.17** |
| Underlying EPS — Ord (€) | €9.57 | €4.94 | €4.05 | €4.78 | €5.22 | €6.14 | €7.20 | €8.36 | €9.53 |
| Cash Flow from Operations (CFO) | 734.2 | 853.6 | 976.2 | 837.0 | 730.9 | 898.7 | 1,022.8 | 1,149.7 | 1,280.5 |
| Capital Expenditures (PP&E + Cap R&D) | -522.6 | -559.7 | -409.9 | -441.9 | -439.8 | -413.7 | -405.8 | -411.1 | -422.9 |
| **Free Cash Flow (CFO + CapEx)** | **211.6** | **293.9** | **566.3** | **395.1** | **291.1** | **485.0** | **617.0** | **738.7** | **857.6** |
| **Unlevered Free Cash Flow (UFCF)** | — | — | — | — | **409.7** | **596.3** | **716.1** | **824.0** | **926.7** |
| Net Debt (Year-End) | 2,375.3 | 4,932.1 | 3,746.4 | 3,741.1 | 3,613.3 | 3,223.5 | 2,718.2 | 2,109.6 | 1,400.4 |
| **Net Debt / Underlying EBITDA (x)** | **1.68x** | **5.12x** | **3.96x** | **3.56x** | **3.20x** | **2.57x** | **1.95x** | **1.36x** | **0.82x** |

*Sources: Historicals from Sartorius AR2023–AR2025; Projections `[ASSUMPTION]` from `SATG.DE_Financial_Model_2026-11-30.xlsx` (`Case = 2`). Note: Historical Net Debt / Underlying EBITDA uses exact unadjusted year-end EBITDA; company-reported pro forma leverage was 1.67x (FY22), 5.05x (FY23), 3.96x (FY24), 3.55x (FY25), and 3.33x (9M26).*

**Key Forecast Assumptions (`[ASSUMPTION]`):**
- **FY2026E Anchoring:** FY2026E Group revenue of €3,727.2M (+5.3% reported / ~6.4% cc after -1.1pp FX headwind and ~€40M U.S. tariff refunds) aligns directly with Oct 22, 2026 refined guidance ("lower half of 5%–9% cc"). Underlying EBITDA margin of 30.3% matches "slightly >30%", CapEx of 11.8% matches "~12%", and year-end Net Debt / Ul. EBITDA of 3.20x matches "slightly >3x".
- **FY2027E–FY2030E Trajectory:** Modeled conservatively at the lower-middle of March 2026 CMD targets (BPS +9.5% to +8.5% vs. CMD 9–12%; LPS +6.0% to +5.0% vs. CMD 5–7%; Group 5Y CAGR 7.8%), with Underlying EBITDA margin expanding +65 bps/yr to 32.9% by FY2030E and CapEx normalizing to 8.2% of revenue.

---

## 4. Discounted Cash Flow (DCF) Analysis & EUR WACC Build

### 4.1 EUR Gross-Debt WACC Build (`7.96%`)
| WACC Component | Value | Source / Methodology |
|---|---|---|
| Risk-Free Rate (`Rf` — German 10Y Bund) | **3.27%** | Deutsche Bundesbank / Investing.com close Nov 27, 2026 (3.2683%) |
| Blended Equity Beta (`β`) | **1.15** | `[ASSUMPTION]` Blended across `DIM.PA` 5Y beta (1.18), peer re-levered median (1.06), and Blume-adjusted `SRT.DE` (1.34 vs. raw 1.51 COVID distortion) |
| Developed Europe Equity Risk Premium (`ERP`) | **5.00%** | `[ASSUMPTION]` AAA-sovereign Europe mature-market ERP |
| **Cost of Equity (`Ke = Rf + β × ERP`)** | **9.02%** | EUR CAPM Cost of Equity |
| Pre-Tax Cost of Debt (`Kd`) | **4.35%** | Sartorius S&P BBB- EUR bonds (4.25%–4.875% coupons; CMD p.37 avg ~4%) |
| Normalized Group Tax Rate (`T`) | **27.00%** | Sartorius official normalized Group tax rate (9M 2026 Release p.12) |
| **After-Tax Cost of Debt (`Kd × (1 - T)`)** | **3.18%** | Tax-shielded EUR borrowing cost |
| Combined Dual-Class Equity Market Cap (`E`) | **€17,749.6M** | **81.94% Weight** (`E / (E + D)`) |
| Total Gross Debt (`D` — Loans + Leases, 9M26A) | **€3,910.6M** | **18.06% Weight** (`D / (E + D)`; Preferred `P = €0.0M`; NCI excluded from WACC) |
| **Weighted Average Cost of Capital (WACC)** | **7.96%** | `81.94% × 9.02% + 18.06% × 3.18%` |

### 4.2 Consolidated DCF Valuation Bridge (Exit Multiple & Perpetuity Growth)
Explicit annual UFCFs (FY2026E–FY2030E: €409.7M, €596.3M, €716.1M, €824.0M, €926.7M; SBC strictly expensed in EBIT) are discounted using the **mid-year convention** (`t = 0.5, 1.5, 2.5, 3.5, 4.5`), yielding **PV of Explicit UFCFs = €2,800.4 million**.
- **Terminal Value — Exit Multiple (Primary DCF, 40% Total Weight):** Applying **20.0x** to FY2030E Statutory EBITDA (€1,678.5M — a conservative ~3.0x discount to the 23.0x LTM peer median) yields Undiscounted TV = €33,570.0M. Discounted strictly at **end-of-year `t = 5.0`** (`0.6819`), PV of TV = **€22,892.3M** (**89.1% of EV**), producing **Consolidated DCF EV = €25,692.6M**. Deducting Gross Debt (€3,910.6M) and Market-Value NCI (€6,180.3M) and adding Cash (€230.7M) and Equity Investments (€32.1M) yields **Implied Equity Value = €15,864.5M**, or **€229.65/share** (Proportionate Intrinsic NCI cross-check: **€237.67/share**).
- **Terminal Value — Perpetuity Growth (Cash-Yield Floor, 10% Total Weight):** Applying **3.00% terminal growth `g`** (`< 7.96%` WACC) to FY2030E UFCF (€926.7M) yields Undiscounted TV = €19,237.4M (implying only **11.5x** FY30E Statutory EBITDA—half the peer median, demonstrating why a 5-year PGR severely truncates a long-duration biologics compounder!). Discounted at **mid-year `t = 4.5`** (`0.7086`), PV of TV = **€13,631.1M** (**83.0% of EV**), yielding **Consolidated DCF EV = €16,431.4M** and **€95.48/share** (Proportionate Intrinsic NCI cross-check: **€136.01/share**).
- **TV % of EV Diagnostic Disclosure:** Both Exit Multiple TV (89.1% of EV) and PGR TV (83.0% of EV) exceed the mature-company 50%–70% benchmark. We **do not** artificially manipulate WACC or `g` to obscure this diagnostic: high TV concentration is an authentic economic feature of Sartorius's 2026–2027 tail-end CapEx cycle (~12%→8.2%) combined with its multi-decade commercial single-use biologics runway, and is rigorously cross-checked against trading comps and HoldCo SOTP NAV.

### 4.3 Two-Way DCF Sensitivity Matrices (Live `SUMPRODUCT` Formulas)

**Table 4A: Exit Multiple DCF — WACC vs. Terminal Exit Multiple (Implied Share Price €, MV-NCI Bridge)**

| WACC \ Exit Mult | 18.0x | 19.0x | **20.0x (Base)** | 21.0x | 22.0x |
|---|---|---|---|---|---|
| **6.96% (-100 bps)** | €216.80 | €234.04 | €251.28 | €268.52 | €285.75 |
| **7.46% (-50 bps)** | €206.48 | €223.33 | €240.17 | €257.02 | €273.86 |
| **7.96% (Base)** | €196.61 | €213.09 | **€229.65** | €246.20 | €262.76 |
| **8.46% (+50 bps)** | €187.17 | €203.30 | €219.43 | €235.56 | €251.70 |
| **8.96% (+100 bps)** | €178.14 | €193.93 | €209.72 | €225.51 | €241.30 |

**Table 4B: Perpetuity Growth DCF Floor — WACC vs. Terminal Growth `g` (Implied Share Price €, MV-NCI Bridge)**

| WACC \ Terminal `g` | 2.50% | 2.75% | **3.00% (Base)** | 3.25% | 3.50% |
|---|---|---|---|---|---|
| **6.96% (-100 bps)** | €120.53 | €135.33 | €151.99 | €170.88 | €192.49 |
| **7.46% (-50 bps)** | €94.56 | €106.78 | €120.38 | €135.59 | €152.71 |
| **7.96% (Base)** | €72.90 | €83.31 | **€95.48** | €107.75 | €121.97 |
| **8.46% (+50 bps)** | €54.61 | €63.61 | €73.47 | €84.31 | €96.27 |
| **8.96% (+100 bps)** | €39.00 | €46.85 | €55.38 | €64.68 | €74.85 |

*(Note: Exact unrounded sensitivity outputs reside in `DCF!C69:G73` and `DCF!C77:G81`; center cells match `DCF!C60 = €229.65` and `DCF!D60 = €95.48` identically.)*

---

## 5. Comparable Company Analysis & HoldCo SOTP NAV

### 5.1 Global Life Sciences Tools & Bioprocessing Peer Spread (EUR Millions, As of Nov 27, 2026)

| Company | Ticker | Market Cap (€M) | EV (€M) | LTM Rev (€M) | YoY Growth | Gross Margin | EBITDA Margin | EV / Rev | EV / EBITDA | Fwd P/E | 5Y Beta |
|---|---|---|---|---|---|---|---|---|---|---|---|
| Danaher | `DHR` | 147,871 | 168,176 | 23,515 | 8.3% | 59.4% | 32.2% | 7.2x | 22.2x | 24.6x | 0.80 |
| Thermo Fisher Scientific | `TMO` | 232,394 | 264,940 | 43,481 | 9.1% | 41.3% | 25.6% | 6.1x | 23.8x | 24.6x | 0.84 |
| Merck KGaA | `MRK.DE` | 65,130 | 73,066 | 21,444 | 5.8% | 59.0% | 28.2% | 3.4x | 12.1x | 16.4x | 0.81 |
| Lonza Group | `LONN.SW` | 51,120 | 55,115 | 7,488 | 11.2% | 37.1% | 34.8% | 7.4x | 21.2x | 29.6x | 0.80 |
| Agilent Technologies | `A` | 46,600 | 48,255 | 6,934 | 9.6% | 54.6% | 26.2% | 7.0x | 26.6x | 23.8x | 1.24 |
| Mettler-Toledo | `MTD` | 30,694 | 32,504 | 3,855 | 6.3% | 59.2% | 29.8% | 8.4x | 28.3x | 31.6x | 1.17 |
| Repligen | `RGEN` | 9,908 | 9,752 | 740 | 10.9% | 53.8% | 17.8% | 13.2x | 74.0x | 63.5x | 1.12 |
| Avantor | `AVTR` | 9,122 | 12,078 | 6,093 | 4.6% | 31.6% | 14.3% | 2.0x | 13.9x | 16.5x | 0.95 |
| **Peer Median (8 Peers)** | **MEDIAN** | — | — | — | **8.7%** | **54.2%** | **27.2%** | **7.1x** | **23.0x** | **24.6x** | **0.90** |
| **Sartorius AG (Dual-Class FY26E)** | **`SATG.DE`** | **17,750** | **27,578** | **3,727** | **5.3%** | **46.6%** | **30.3%** | **7.4x** | **24.4x** | **43.2x** | **1.15** |
| *Sartorius Stedim Biotech (Sub, LTM)* | *`DIM.PA`* | *21,642* | *23,792* | *3,061* | *6.5%* | *44.6%* | *30.9%* | *7.8x* | *25.1x* | *36.8x* | *1.18* |

*Sources: `yfinance` (Nov 27/30, 2026; FX: EUR/USD 1.0890, CHF/EUR 1.0898); `SATG.DE_Financial_Model_2026-11-30.xlsx`. `WAT` excluded due to Feb 2026 BD Biosciences RMT merger; `BIO` excluded due to 37.9% Sartorius AG equity cross-holding.*

**Implied Trading Comps Valuation (25% Weight):** Applying **21.0x** (~9% discount to the 23.0x LTM peer median, accounting for Sartorius's 3.33x leverage and BBB- credit rating) to FY2027E Underlying EBITDA (€1,255.8M) implies Consolidated EV of €26,371.8M, Equity Value of €16,543.7M (after €3,679.9M Net Debt, €6,180.3M MV-NCI, and +€32.1M Equity Inv.), or **€239.55/share** (Range: €185.00 at 18.0x to €303.20 at 24.5x).

### 5.2 HoldCo Sum-of-the-Parts (SOTP) / Look-Through NAV Cross-Check (25% Weight)
| SOTP Component | Base (€M) | Per Share (€) | Low (14.0x LPS) | High (19.0x LPS) | Basis / Source |
|---|---|---|---|---|---|
| **71.5% Stake in Listed `DIM.PA`** | **15,473.8** | **€224.06** | 15,473.8 | 15,473.8 | `71.5% × 97.310M × €222.40` (Nov 27 close) |
| (+) Standalone LPS Implied EV (16.5x FY26E Ul. EBITDA €156.1M) | **2,575.7** | **€37.30** | 2,185.4 | 2,965.9 | Discount to MTD/A (26–28x) for lower LPS margin |
| (-) Parent + LPS Standalone Net Debt | **-1,541.6** | **-€22.32** | -1,541.6 | -1,541.6 | €3,679.9M Group ND − €2,138.3M SSB ND (9M26) |
| (+) Non-Operating Equity Investments | **32.1** | **€0.46** | 32.1 | 32.1 | AR 2025 Note 36 |
| **Implied SOTP NAV (0% HoldCo Discount)** | **16,540.0** | **€239.50** | **€233.85** | **€245.15** | **`SRT.DE` -5.8% disc / `SRT3.DE` +20.2% prem** |

---

## 6. Multi-Method Reconciliation, Scenario Matrix & Target Price

| Methodology | Weight | Base Value (€) | Weighted (€) | Football Low (€) | Football High (€) | Implied Return vs. €225.50 |
|---|---|---|---|---|---|---|
| **DCF — Exit Multiple (20.0x FY30E Stat. EBITDA, EOY)** | **40%** | **€229.65** | €91.86 | €178.14 | €285.75 | +1.8% |
| **DCF — Perpetuity Growth (g = 3.00%, Mid-Year Floor)** | **10%** | **€95.48** | €9.55 | €39.00 | €192.49 | -57.7% |
| **Comparable Companies (21.0x FY27E Ul. EBITDA)** | **25%** | **€239.55** | €59.89 | €185.00 | €303.20 | +6.2% |
| **HoldCo SOTP NAV (`DIM.PA` MTM + LPS 16.5x − Parent ND)** | **25%** | **€239.50** | €59.88 | €233.85 | €245.15 | +6.2% |
| **Blended 12-Month Target Price (Raw / Rounded)** | **100%** | **€221.17** | **€221.00** | **€178.14** | **€303.20** | **-2.0% (HOLD)** |

### Bear / Base / Bull Scenario Valuation Summary (`Scenarios` Case Switch 1 / 2 / 3)
| Scenario | FY25–30E Rev CAGR | FY30E Rev (€M) | FY30E Ul. EBITDA Margin | FY30E FCF (€M) | FY30E ND/EBITDA | Blended Target (€) | Implied Return | Implied Rating |
|---|---|---|---|---|---|---|---|---|
| **Bear Case (Case 1)** | 4.3% | €4,373.9M | 28.6% | €444.5M | 2.05x | **€136.00** | -39.7% | **SELL** |
| **Base Case (Case 2)** | **7.8%** | **€5,156.9M** | **32.9%** | **€857.6M** | **0.82x** | **€221.00** | **-2.0%** | **HOLD** |
| **Bull Case (Case 3)** | 10.2% | €5,751.0M | 35.8% | €1,146.2M | 0.30x | **€291.00** | +29.0% | **BUY** |

---

*Prepared from recalculated model `SATG.DE_Financial_Model_2026-11-30.xlsx` (`recalc_xlsx.py` exit `0`, 0 errors; `validate_dcf.py` PASS). DRAFT — FOR INTERNAL ANALYST REVIEW ONLY (NOT INVESTMENT ADVICE).*

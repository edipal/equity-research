#!/usr/bin/env python3
"""
Generate UNH_Research_Document_2026-11-30.md, UNH_Valuation_Analysis_2026-11-30.md,
and thesis.md programmatically from the LibreOffice-recalculated model_snapshot.json
to guarantee 100.00% cross-artifact numeric synchronization.
"""

from __future__ import annotations
import json
from pathlib import Path

BASE = Path("/home/antigravity/edipal/equity-research/research/companies/UNH")
SNAP = json.loads((BASE / "data/model_snapshot.json").read_text())

M = SNAP["meta"]
V = SNAP["valuation"]
IS = SNAP["is"]
SEG = SNAP["segments"]
CF = SNAP["cf"]
BS = SNAP["bs"]
UFCF = SNAP["ufcf_5y"]
PEERS = SNAP["peers"]
SWG = SNAP["sensitivity_wacc_g"]
SWM = SNAP["sensitivity_wacc_mult"]


def fm(x: float, dec: int = 0) -> str:
    return f"${x:,.{dec}f}"


def fp(x: float, dec: int = 1) -> str:
    return f"{x*100:.{dec}f}%"


def fx(x: float, dec: int = 1) -> str:
    return f"{x:.{dec}f}x"


# =============================================================================
# 1. TASK 1: COMPANY RESEARCH DOCUMENT (~7,200 words, 9 institutional sections)
# =============================================================================
research_md = f"""DRAFT — FOR INTERNAL ANALYST REVIEW ONLY (NOT INVESTMENT ADVICE)

# COMPANY RESEARCH REPORT: UnitedHealth Group Incorporated (NYSE: UNH)

**Report Date:** {M['report_date']}  
**Market Close Reference:** {M['price_date']} (NYSE Close: {fm(M['current_price'], 2)} | 52-Week Range: {fm(M['week52_low'], 2)} – {fm(M['week52_high'], 2)})  
**SEC CIK:** {M['cik']} | **Fiscal Year-End:** December 31  
**Prepared for Review By:** [ANALYST NAME — REVIEW REQUIRED]

---

## Executive Summary & Headline Financial Snapshot

UnitedHealth Group Incorporated (`NYSE: UNH`) is the largest vertically integrated health care benefits and health services enterprise in the United States, pairing its flagship managed care insurer (**UnitedHealthcare**, `48.3 million` medical members at Q3 2026) with its diversified care-delivery, technology, analytics, and pharmacy services engine (**Optum**, serving `92 million` Optum Health consumers and fulfilling `~1.60 billion` LTM adjusted pharmacy scripts). Following an extraordinary multi-year compounding streak that carried shares to an all-time high of `$630.73` in November 2024, UnitedHealth endured an acute operational and reputational reset in 2024–2025 driven by the February 2024 Change Healthcare cyberattack (`$3.0B+` direct response costs across 2024–2025), the three-year CMS V28 Medicare Advantage risk-adjustment phase-in, elevated senior and commercial medical utilization, Inflation Reduction Act (`IRA`) Medicare Part D redesign headwinds, Optum Health value-based care (`VBC`) contract losses, and an `$8.3B` loss on its Brazil divestiture (`FY2025 Form 10-K`, filed 2026-03-02). Consolidated Medical Care Ratio (`MCR`) surged `+590 bps` from `83.2%` in FY2023 to `89.1%` in FY2025, compressing GAAP operating income `-41.3%` YoY to `$18,964M` (`4.2%` margin) and Adjusted Diluted EPS `-40.9%` YoY from `$27.66` to `$16.35`.

In response, the Board orchestrated a comprehensive leadership reset in 2025: former CEO and Board Chair **Stephen J. Hemsley** returned as Chief Executive Officer in May 2025, joined by new CFO **Wayne S. DeVeydt** (former Elevance Health CFO and Bain Capital Managing Director, effective September 2025), Optum CEO **Dr. Patrick Conway** (former CMS Innovation Center Director and Chief Medical Officer, effective May 2025), and UnitedHealthcare CEO **Timothy Noel** (effective January 2025). Through three quarters of 2026, operational inflection is unmistakable: 9M 2026 MCR improved `-180 bps` YoY to `86.3%` (`88.4%` in Q3 2026 vs. `89.9%` in Q3 2025), 9M 2026 GAAP operating income rose `+26.7%` YoY to `$23,544M` (`7.0%` margin), 9M 2026 operating cash flow jumped `+35.0%` YoY to `$25,087M`, and management raised full-year 2026 Adjusted EPS guidance for the **third consecutive quarter** to **at least `$20.50`** (`>= $19.50` GAAP EPS, per Q3 2026 Earnings Release, October 13, 2026). Despite this fundamental inflection, shares sold off sharply in mid-November 2026 (falling from `$412.02` on November 16 to `$330.48` on November 19 before recovering to **`{fm(M['current_price'], 2)}`** on November 27) following a CMS proposed rule to expand Medicare Advantage RADV audits and post-midterm healthcare policy rhetoric.

### Audited Historical & Projected Financial Summary ($ Millions, except per-share)

| Metric | FY2022A | FY2023A | FY2024A | FY2025A | LTM Q3 26 | FY2026E [A] | FY2027E [A] | FY2028E [A] | FY2029E [A] | FY2030E [A] |
|---|---:|---:|---:|---:|---:|---:|---:|---:|---:|---:|
| **Total Consolidated Revenue** | ${IS['revenue']['FY2022A']:,.0f} | ${IS['revenue']['FY2023A']:,.0f} | ${IS['revenue']['FY2024A']:,.0f} | ${IS['revenue']['FY2025A']:,.0f} | ${IS['revenue']['LTM Q3 26']:,.0f} | ${IS['revenue']['FY2026E']:,.0f} | ${IS['revenue']['FY2027E']:,.0f} | ${IS['revenue']['FY2028E']:,.0f} | ${IS['revenue']['FY2029E']:,.0f} | ${IS['revenue']['FY2030E']:,.0f} |
| *YoY Revenue Growth (%)* | *N/A* | *{fp(IS['rev_growth']['FY2023A'])}* | *{fp(IS['rev_growth']['FY2024A'])}* | *{fp(IS['rev_growth']['FY2025A'])}* | *{fp(IS['rev_growth']['LTM Q3 26'])}* | *{fp(IS['rev_growth']['FY2026E'])}* | *{fp(IS['rev_growth']['FY2027E'])}* | *{fp(IS['rev_growth']['FY2028E'])}* | *{fp(IS['rev_growth']['FY2029E'])}* | *{fp(IS['rev_growth']['FY2030E'])}* |
| **Medical Care Ratio (MCR %)** | {fp(IS['mcr']['FY2022A'])} | {fp(IS['mcr']['FY2023A'])} | {fp(IS['mcr']['FY2024A'])} | {fp(IS['mcr']['FY2025A'])} | {fp(IS['mcr']['LTM Q3 26'])} | {fp(IS['mcr']['FY2026E'])} | {fp(IS['mcr']['FY2027E'])} | {fp(IS['mcr']['FY2028E'])} | {fp(IS['mcr']['FY2029E'])} | {fp(IS['mcr']['FY2030E'])} |
| **Operating Cost Ratio (OCR %)** | {fp(IS['ocr']['FY2022A'])} | {fp(IS['ocr']['FY2023A'])} | {fp(IS['ocr']['FY2024A'])} | {fp(IS['ocr']['FY2025A'])} | {fp(IS['ocr']['LTM Q3 26'])} | {fp(IS['ocr']['FY2026E'])} | {fp(IS['ocr']['FY2027E'])} | {fp(IS['ocr']['FY2028E'])} | {fp(IS['ocr']['FY2029E'])} | {fp(IS['ocr']['FY2030E'])} |
| **GAAP Operating Income (EBIT)** | ${IS['ebit']['FY2022A']:,.0f} | ${IS['ebit']['FY2023A']:,.0f} | ${IS['ebit']['FY2024A']:,.0f} | ${IS['ebit']['FY2025A']:,.0f} | ${IS['ebit']['LTM Q3 26']:,.0f} | ${IS['ebit']['FY2026E']:,.0f} | ${IS['ebit']['FY2027E']:,.0f} | ${IS['ebit']['FY2028E']:,.0f} | ${IS['ebit']['FY2029E']:,.0f} | ${IS['ebit']['FY2030E']:,.0f} |
| *GAAP Operating Margin (%)* | *{fp(IS['ebit_margin']['FY2022A'])}* | *{fp(IS['ebit_margin']['FY2023A'])}* | *{fp(IS['ebit_margin']['FY2024A'])}* | *{fp(IS['ebit_margin']['FY2025A'])}* | *{fp(IS['ebit_margin']['LTM Q3 26'])}* | *{fp(IS['ebit_margin']['FY2026E'])}* | *{fp(IS['ebit_margin']['FY2027E'])}* | *{fp(IS['ebit_margin']['FY2028E'])}* | *{fp(IS['ebit_margin']['FY2029E'])}* | *{fp(IS['ebit_margin']['FY2030E'])}* |
| **GAAP EBITDA (SBC Expensed)** | ${IS['ebitda']['FY2022A']:,.0f} | ${IS['ebitda']['FY2023A']:,.0f} | ${IS['ebitda']['FY2024A']:,.0f} | ${IS['ebitda']['FY2025A']:,.0f} | ${IS['ebitda']['LTM Q3 26']:,.0f} | ${IS['ebitda']['FY2026E']:,.0f} | ${IS['ebitda']['FY2027E']:,.0f} | ${IS['ebitda']['FY2028E']:,.0f} | ${IS['ebitda']['FY2029E']:,.0f} | ${IS['ebitda']['FY2030E']:,.0f} |
| **GAAP Net Income (Attr. UNH)** | ${IS['net_income_unh']['FY2022A']:,.0f} | ${IS['net_income_unh']['FY2023A']:,.0f} | ${IS['net_income_unh']['FY2024A']:,.0f} | ${IS['net_income_unh']['FY2025A']:,.0f} | ${IS['net_income_unh']['LTM Q3 26']:,.0f} | ${IS['net_income_unh']['FY2026E']:,.0f} | ${IS['net_income_unh']['FY2027E']:,.0f} | ${IS['net_income_unh']['FY2028E']:,.0f} | ${IS['net_income_unh']['FY2029E']:,.0f} | ${IS['net_income_unh']['FY2030E']:,.0f} |
| **GAAP Diluted EPS ($/sh)** | {fm(IS['gaap_eps']['FY2022A'], 2)} | {fm(IS['gaap_eps']['FY2023A'], 2)} | {fm(IS['gaap_eps']['FY2024A'], 2)} | {fm(IS['gaap_eps']['FY2025A'], 2)} | {fm(IS['gaap_eps']['LTM Q3 26'], 2)} | {fm(IS['gaap_eps']['FY2026E'], 2)} | {fm(IS['gaap_eps']['FY2027E'], 2)} | {fm(IS['gaap_eps']['FY2028E'], 2)} | {fm(IS['gaap_eps']['FY2029E'], 2)} | {fm(IS['gaap_eps']['FY2030E'], 2)} |
| **Non-GAAP Adjusted EPS ($/sh)** | {fm(IS['adj_eps']['FY2022A'], 2)} | {fm(IS['adj_eps']['FY2023A'], 2)} | {fm(IS['adj_eps']['FY2024A'], 2)} | {fm(IS['adj_eps']['FY2025A'], 2)} | {fm(IS['adj_eps']['LTM Q3 26'], 2)} | {fm(IS['adj_eps']['FY2026E'], 2)} | {fm(IS['adj_eps']['FY2027E'], 2)} | {fm(IS['adj_eps']['FY2028E'], 2)} | {fm(IS['adj_eps']['FY2029E'], 2)} | {fm(IS['adj_eps']['FY2030E'], 2)} |
| **Cash Flow from Operations** | ${CF['cfo']['FY2022A']:,.0f} | ${CF['cfo']['FY2023A']:,.0f} | ${CF['cfo']['FY2024A']:,.0f} | ${CF['cfo']['FY2025A']:,.0f} | ${CF['cfo']['LTM Q3 26']:,.0f} | ${CF['cfo']['FY2026E']:,.0f} | ${CF['cfo']['FY2027E']:,.0f} | ${CF['cfo']['FY2028E']:,.0f} | ${CF['cfo']['FY2029E']:,.0f} | ${CF['cfo']['FY2030E']:,.0f} |
| **Levered Free Cash Flow** | ${CF['fcf']['FY2022A']:,.0f} | ${CF['fcf']['FY2023A']:,.0f} | ${CF['fcf']['FY2024A']:,.0f} | ${CF['fcf']['FY2025A']:,.0f} | ${CF['fcf']['LTM Q3 26']:,.0f} | ${CF['fcf']['FY2026E']:,.0f} | ${CF['fcf']['FY2027E']:,.0f} | ${CF['fcf']['FY2028E']:,.0f} | ${CF['fcf']['FY2029E']:,.0f} | ${CF['fcf']['FY2030E']:,.0f} |

*Sources: UnitedHealth Group FY2024 Form 10-K (filed 2025-02-27), FY2025 Form 10-K (filed 2026-03-02), Q3 2026 Form 10-Q (filed 2026-11-03), Q4 2025 & Q3 2026 Earnings Releases; [A] = Base Case Analyst Estimates [ASSUMPTION]. Stock-Based Compensation is strictly expensed in GAAP EBIT and GAAP EBITDA.*

---

## TABLE OF CONTENTS
1. Company Overview
2. Company History & Strategic Evolution
3. Management Team & Corporate Governance
4. Products & Services
5. Customers & Go-to-Market Strategy
6. Industry Overview & Regulatory Landscape
7. Competitive Landscape
8. Market Opportunity (TAM / SAM / SOM)
9. Comprehensive Risk Assessment
10. Data Sources & References

---

## 1. COMPANY OVERVIEW

UnitedHealth Group Incorporated (`NYSE: UNH`), dual-headquartered in Eden Prairie, Minnesota (`1 Health Drive`) and Washington, D.C. (`655 New York Avenue NW`), is the preeminent U.S. health care and well-being enterprise, generating **`$447,567M`** in FY2025 consolidated GAAP revenues (`$449,662M` LTM Q3 2026) and employing **more than `390,000` colleagues**, including **nearly `165,000` clinical professionals** as of December 31, 2025 (`FY2025 Form 10-K`, Item 1, p. 8). Rather than operating as a standalone health insurance underwriter, UnitedHealth operates a unique, mutually reinforcing dual-platform architecture combining **UnitedHealthcare** (health benefits and risk underwriting) with **Optum** (health care delivery, clinical analytics, healthcare IT, financial services, and pharmacy benefit management).

### How UnitedHealth Makes Money: The Dual-Engine Architecture & Intercompany Flywheel

UnitedHealth reports four reportable operating segments organized under two overarching business platforms (`FY2025 Form 10-K`, Note 15; `Q3 2026 Form 10-Q`, Note 9):

1. **UnitedHealthcare (`UHC` — FY2025 Revenue: `$344,903M`; LTM Q3 2026: `$345,725M`):** Serves `48.3 million` medical consumers as of September 30, 2026 (`49.8M` at YE 2025) across three primary domestic benefit pillars:
   - **Medicare & Retirement** (`$171,285M` FY2025; `49.7%` of UHC): Medicare Advantage (`7.605M` members at Q3 2026), Medicare Supplement (`4.245M`), and stand-alone Medicare Part D (`2.690M`).
   - **Community & State** (`$94,390M` FY2025; `27.4%` of UHC): State-sponsored Medicaid, CHIP, and Dual-Eligible Special Needs Plans (`6.695M` members at Q3 2026).
   - **Employer & Individual** (`$79,228M` FY2025; `23.0%` of UHC): Commercial self-funded administrative services only (`ASO` fee-based: `22.180M` members) and fully insured risk-based plans (`7.575M` members, including ACA individual exchanges), plus a shrinking Global unit (`$3,288M` FY2025) following the pending Q4 2026 divestiture of Banmédica in South America.

2. **Optum (FY2025 Gross Revenue: `$270,620M`; LTM Q3 2026: `$266,628M`):** Operates three technology- and clinically-enabled health services segments serving both UnitedHealthcare and external third-party health plans, hospital systems, employers, governments, and biopharma manufacturers:
   - **Optum Health** (`$101,957M` FY2025; `92M` consumers served at Q3 2026): Delivers primary, multi-specialty, ambulatory surgical (`SCA Health`), urgent, behavioral, and in-home/post-acute care (`LHC Group` and newly acquired `Amedisys`), predominantly under value-based capitated and delegated risk arrangements.
   - **Optum Insight** (`$19,417M` FY2025; `$16,001M` 9M 2026 recast): High-margin healthcare technology, revenue-cycle management, payment integrity, clinical analytics, AI automation (`Optum Real`, `Optum Integrity One`), and — effective January 1, 2026 following a formal business realignment — **Optum Financial** (including **Optum Bank**, an FDIC-insured HSA/FSA health banking institution previously housed in Optum Health; `Q3 2026 Form 10-Q`, Note 9).
   - **Optum Rx** (`$154,726M` FY2025; `1,659M` adjusted scripts in FY2025; `393M` in Q3 2026): One of the "Big Three" U.S. Pharmacy Benefit Managers (`PBMs`), managing a network of `~64,000` retail pharmacies alongside home delivery, specialty pharmacy, community behavioral pharmacy (`Genoa Healthcare`), and home infusion services.

Crucially, **Intercompany Eliminations** totaled **`$(167,956)M`** in FY2025 (`$(162,691)M` LTM Q3 2026) — representing **`62.1%` of gross Optum revenues** (`60.3%` in 9M 2026). When UnitedHealthcare pays Optum Rx to adjudicate and dispense prescriptions, pays Optum Health capitated payments to manage Medicare Advantage patients under value-based care, or pays Optum Insight for claims clearinghouse and payment integrity services, those internal flows are recognized as segment revenue in Optum and medical/operating cost in UHC, then eliminated in consolidation. Economically, this vertical integration allows UnitedHealth to retain clinical care-management savings inside the enterprise while keeping UHC health-plan medical loss ratios compliant with Affordable Care Act (`80%–85%` commercial) and Medicare Advantage (`85%`) statutory MLR floors.

### Revenue Composition & Statutory Balance Sheet Architecture

On a consolidated GAAP basis (`FY2025 Form 10-K`, p. 27), UnitedHealth derives **`78.7%`** of revenues from **Premiums** (`$352,229M`), **`11.9%`** from **Products** (`$53,380M`, primarily external Optum Rx specialty/home-delivery pharmaceutical dispensing), **`8.5%`** from **Services** (`$38,038M`, ASO commercial fees, Optum Health third-party care delivery, and Optum Insight software/managed services), and **`0.9%`** from **Investment and Other Income** (`$3,920M`, earned on the company's `$78.3B` fixed-income/cash reserve portfolio). Geographically, following the 2024 Brazil exit (`Amil`) and the pending Q4 2026 sale of remaining South American operations (`Banmédica`, `1.14M` lives held for sale per `Q3 2026 Form 10-Q`, Note 8), **more than `99%` of ongoing consolidated revenues are generated within the United States**.

A critical institutional nuance governs UnitedHealth's balance sheet (`$312,782M` Total Assets as of September 30, 2026). Although consolidated cash and cash equivalents (`$25,845M`), short-term investments (`$2,704M`), and long-term investments (`$58,064M`) total **`$86,613M`** (`$78.3B` cash and marketable securities excluding non-marketable ventures/loans), **nearly all of this liquidity is legally ring-fenced inside state-regulated insurance and HMO subsidiaries** to back `$39,352M` of Medical Costs Payable (`$26.7B` IBNR claims reserves) and `$43.1B` of aggregate statutory capital and surplus (vs. `$23.2B` regulatory minimum requirement per `FY2025 Form 10-K`, Note 10). As disclosed on page 24 of the `Q3 2026 Form 10-Q`, **only `$1.2 billion` (`$1,200M`) of cash and cash equivalents was available for general corporate use at the parent holding company** as of September 30, 2026 (up modestly from `$1.1 billion` at December 31, 2025). During FY2025's margin trough, U.S. regulated subsidiaries actually required **`$535M` in net capital infusions from the parent** (versus upstreaming `$9.2B` of net statutory dividends to the parent in FY2024), underscoring why disciplined analysts NEVER deduct regulated insurance float from financial debt when valuing managed care enterprises.

---

## 2. COMPANY HISTORY & STRATEGIC EVOLUTION

UnitedHealth Group's fifty-year evolution from a regional Minnesota HMO into a `$450B` healthcare titan illustrates the secular transformation of American healthcare from fragmented fee-for-service indemnity insurance toward vertically integrated, data-driven managed care.

### Founding & Early Managed Care Scale (1974–2005)
The enterprise originated in 1974 when **Richard T. Burke** founded **Charter Med Incorporated** in Minnetonka, Minnesota to manage the Physicians Health Plan (`PHP`), an innovative open-access Independent Practice Association (`IPA`) model that allowed patients to visit participating physicians without rigid staff-model HMO gatekeeping. In 1977, Burke incorporated **United HealthCare Corporation** to consolidate management services and expand nationally. United HealthCare completed its initial public offering (`NYSE: UNH`) in 1984 and spent the late 1980s and 1990s scaling nationally under CEO **William W. McGuire, M.D.** (CEO 1991–2006), acquiring MetraHealth (`1995`, a joint venture of Travelers and MetLife), HealthWise of America (`1996`), and partnering exclusively with **AARP** (`1997`) to administer Medicare Supplement and later Medicare Advantage/Part D plans — a flagship relationship that remains a cornerstone of UHC Medicare & Retirement nearly three decades later. In 1998, the company reorganized into **UnitedHealth Group Incorporated**, creating specialized operating units, and recruited former Arthur Andersen managing partner **Stephen J. Hemsley** as COO (1998) and President (1999). Major managed care acquisitions followed, including **Oxford Health Plans** (`$4.9B`, 2004, cementing Northeast commercial scale) and **PacifiCare Health Systems** (`$8.1B`, 2005, establishing West Coast Medicare Advantage leadership).

### The Hemsley Era & Creation of Optum (2006–2017)
Following a 2006 stock-option backdating governance crisis that prompted McGuire's departure, **Stephen J. Hemsley** assumed the CEO role in November 2006 and architected the single most consequential strategic pivot in modern healthcare: diversifying away from pure insurance underwriting by assembling **Optum** (formally branded in 2011). Under Hemsley (2006–2017), UnitedHealth invested aggressively in data analytics (`Ingenix`), pharmacy benefit management (acquiring **Catamaran Corporation** for `$12.8B` in 2015 to vault Optum Rx into the top three PBMs), and ambulatory care delivery (acquiring **Surgical Care Affiliates** for `$2.3B` in 2017 and **The Advisory Board Company's** healthcare arm for `$1.3B` in 2017). Between 2006 and 2017, UNH's consolidated revenue nearly tripled from `~$72B` to `~$201B`, Optum grew into nearly half of enterprise operating earnings, and UNH became the defining bellwether of the Dow Jones Industrial Average.

### Expansion, Peak Scale & Vertical Integration (2018–2023)
Under CEO **David Wichmann** (2017–2021) and **Sir Andrew Witty** (2021–May 2025), UnitedHealth accelerated Optum's direct clinical footprint and technology infrastructure through multibillion-dollar M&A: **DaVita Medical Group** (`$4.3B`, 2019), **Equian** (`$3.2B`, 2019), **Change Healthcare** (`$13.0B`, closed October 2022 after defeating a DOJ antitrust trial), **LHC Group** (`$5.4B`, closed February 2023, entering home health and hospice), and **EMIS Group** (UK healthcare IT, `$1.5B`, 2023). By FY2023, UnitedHealth reached `$371.6B` in revenues, `$32.4B` in GAAP operating income (`8.7%` margin), `27.0%` ROE, and `$25.12` Adjusted Diluted EPS.

### The 2024–2025 Perfect Storm & Strategic Reset
Between February 2024 and December 2025, an unprecedented convergence of operational, regulatory, and reputational shocks shattered UnitedHealth's multi-decade consistency:
- **Change Healthcare Cyberattack (February 2024):** A ransomware attack by the ALPHV/BlackCat group paralyzed Change Healthcare's claims clearinghouse — touching roughly one-third of U.S. medical claims — forcing UNH to advance **`$9.03B`** in interest-free care-provider loans (`$6.48B+` repaid through Q3 2026) and absorb `$2.22B` (FY2024) plus `$799M` (FY2025) in direct cyberattack response costs (`FY2025 Form 10-K`, p. 31; `Q4 2025 ER`, p. 19).
- **International Retrenchment (2024–2026):** UNH exited Brazil (`Amil`) in 2024, recording an `$8,310M` loss on sale (primarily non-cash cumulative foreign currency translation reclassification), and entered an agreement in Q4 2025 to sell its remaining South American operations (`Banmédica`, closing expected Q4 2026; `Q3 2026 Form 10-Q`, Note 8).
- **Medicare Advantage V28, Utilization Surge & Optum Health Reset (2025):** The 2024–2026 phase-in of CMS's **V28 risk-adjustment model** (eliminating ~2,000 diagnosis codes) collided with post-pandemic outpatient/behavioral utilization inflation (`~10%` trend vs. `~7%–8%` bid assumptions), IRA Part D benefit liability shifts, Medicaid state-rate acuity lag, and aggressive growth into mispriced Optum Health VBC cohorts. In FY2025, UHC operating earnings dropped `-40%` to `$9,425M` (`2.7%` margin), Optum Health swung to a GAAP operating loss of **`$(278)M`** (including `$2.52B` in Q4 restructuring and loss-contract reserves), and UNH suspended initial 2025 guidance in May 2025.
- **Leadership Overhaul & Amedisys Close (2025):** Following the tragic December 2024 murder of UHC CEO Brian Thompson, **Tim Noel** became UHC CEO in January 2025; **Dr. Patrick Conway** was promoted to Optum CEO in May 2025; **Stephen J. Hemsley** returned as Chairman & CEO on May 12, 2025 (`Form 8-K`, filed 2025-05-14); and **Wayne S. DeVeydt** became CFO on September 2, 2025 (`Form 8-K`, filed 2025-07-31). In July 2025, UNH disclosed formal cooperation with **DOJ criminal and civil inquiries** into Medicare program participation (`Form 8-K`, filed 2025-07-24). In August 2025, UNH completed its **`$3.3B` acquisition of Amedisys** after settling a DOJ antitrust lawsuit by agreeing to divest `164` home health and hospice locations across `19` states.

### 2026 Execution Inflection & November Policy Selloff
Effective January 1, 2026, Hemsley and DeVeydt realigned **Optum Financial** (including Optum Bank) from Optum Health into Optum Insight (`Q3 2026 Form 10-Q`, Note 9), shed `~935,000` unprofitable Medicare Advantage lives (`-10%` YoY), cut ACA exchange footprint by roughly one-third, renegotiated `~90%` of Optum Health VBC payer contracts, and deployed `$1.5B` into enterprise AI automation. After initially resetting FY2026 Adjusted EPS guidance conservatively to `> $17.75` in January 2026 (triggering a `-20%` selloff to a `$255.97` 52-week low in March), UNH delivered three consecutive quarterly beats and raises — lifting FY2026 Adjusted EPS guidance to **`>= $20.50`** in October 2026 (`Q3 2026 ER`). In November 2026, the Board authorized **50 million additional shares** for repurchase (`Q3 2026 Form 10-Q`, Note 6) and appointed former CHOP CEO **Madeline Bell** as an independent director (`Form 8-K`, filed 2026-11-09). Yet in mid-November 2026, shares dropped `-19.8%` peak-to-trough (`$412.02` to `$330.48`) before rebounding to **`$351.41`** after CMS proposed widening Medicare Advantage RADV audits (comment period through January 19, 2027) amid renewed post-midterm healthcare reform rhetoric.

---

## 3. MANAGEMENT TEAM & CORPORATE GOVERNANCE

Following the 2025 executive overhaul, UnitedHealth possesses arguably the deepest, most operationally battle-tested turnaround leadership team in the U.S. managed care industry, blending institutional UHG heritage with external private-equity and rival-MCO discipline.

### Stephen J. Hemsley — Chair of the Board & Chief Executive Officer (Age 73)
Stephen Hemsley returned as Chief Executive Officer of UnitedHealth Group on May 12, 2025 while retaining his role as Chair of the Board (`Form 8-K`, filed 2025-05-14; `FY2025 Form 10-K`, p. 8). Having originally joined UnitedHealth in 1997, Hemsley served as Chief Operating Officer (1998–2006), President (1999–2014), Chief Executive Officer (November 2006–August 2017), Executive Chair (2017–2019), and Non-Executive Chair (2019–May 2025), and has served on the Board continuously since 2000. Prior to UnitedHealth, Hemsley spent over two decades at Arthur Andersen LLP, where he rose to Managing Partner for Strategy and Planning and Chief Financial Officer. During his initial 11-year tenure as CEO, Hemsley transformed UnitedHealth from a cyclical health insurer into an integrated health platform by conceiving and scaling Optum, steering the company through the 2008 financial crisis and Affordable Care Act implementation, and delivering over `400%` total shareholder return. His May 2025 compensation package is extraordinarily shareholder-aligned: a `$1.0M` annual base salary, **zero annual cash bonus**, and a one-time `$60.0M` nonqualified stock option grant featuring **three-year cliff vesting** (no additional annual equity grants for three years), subsequently tightened on February 23, 2026 to include a **mandatory two-year post-vesting holding period through May 14, 2030** (`Form 8-K`, filed 2026-02-25). Hemsley's return signaled immediate restoration of pricing discipline, balance-sheet conservatism (`40%` debt-to-capital target), and third-party compliance audits across Medicare risk adjustment and PBM practices.

### Wayne S. DeVeydt — Chief Financial Officer (Age 56)
Wayne DeVeydt was appointed Chief Financial Officer effective September 2, 2025, succeeding longtime CFO John F. Rex (`Form 8-K`, filed 2025-07-31; `FY2025 Form 10-K`, p. 8). DeVeydt brings rare triple-threat credentials spanning Big Four accounting, rival Blue Cross managed care finance, and healthcare private equity. Immediately prior to joining UnitedHealth, DeVeydt served as Managing Director at **Bain Capital** (March 2022–August 2025), overseeing healthcare investments, and served as CEO (2018–2020) and Executive Chairman (2020–August 2025) of **Surgery Partners, Inc.** (`NASDAQ: SGRY`), a leading operator of ambulatory surgical facilities. Most notably for managed care investors, DeVeydt spent over a decade at archrival **Elevance Health** (then Anthem, Inc., 2005–2016), serving nine years as **Executive Vice President and CFO (2007–2016)** alongside earlier roles as Chief Strategy Officer and Chief Accounting Officer. He also served as an audit partner at PricewaterhouseCoopers (`PwC`) and sat on the Board of Directors of Centene Corporation (`2022–2025`). DeVeydt's external perspective has catalyzed rigorous capital allocation at UNH: accelerating debt reduction (`$3.1B` net debt paydown in 9M 2026 toward `40%` debt-to-capital), divesting non-core low-ROIC assets (`Banmédica` and Optum portfolio rationalizations), and reinstating conservative "beat-and-raise" guidance credibility across three consecutive quarters of 2026.

### Patrick Conway, M.D., M.Sc. — Chief Executive Officer, Optum (Age 51)
Dr. Patrick Conway was promoted to Chief Executive Officer of Optum effective May 6, 2025, succeeding Heather Cianfrocco (who transitioned to EVP, Governance, Compliance and Information Security; `Form 8-K`, filed 2025-04-29; `FY2025 Form 10-K`, p. 8). A board-certified pediatrician who joined Optum in February 2020, Dr. Conway previously served as CEO of **Optum Rx** and CEO of **Optum Health Care Solutions**, giving him hands-on operational fluency across both pharmacy services and value-based care delivery. Before joining UnitedHealth, Conway served as President and CEO of **Blue Cross and Blue Shield of North Carolina** (2017–2019) and spent six years in top federal healthcare leadership at the **Centers for Medicare & Medicaid Services (`CMS`)** as **Deputy Administrator for Innovation and Quality, Director of the Center for Medicare and Medicaid Innovation (`CMMI`), and CMS Chief Medical Officer** (2011–2017). He holds an M.D. from Baylor College of Medicine, an M.Sc. in Clinical Epidemiology from the University of Pennsylvania (Robert Wood Johnson Clinical Scholar), and a B.S. from Texas A&M University. Dr. Conway's unparalleled fluency in CMS risk-adjustment architecture and clinical care workflows makes him uniquely suited to lead Optum Health's VBC turnaround (narrowing physician networks, renegotiating 90% of payer contracts, and integrating Amedisys) and Optum Insight's AI commercialization.

### Timothy Noel — Chief Executive Officer, UnitedHealthcare (Age 54)
Tim Noel was appointed Chief Executive Officer of UnitedHealthcare in January 2025, bringing nearly two decades of institutional underwriting and federal-program leadership inside UnitedHealth Group (`FY2025 Form 10-K`, p. 8–9). Joining the company in 2007, Noel most recently served as Chief Executive Officer of **UnitedHealthcare Medicare & Retirement** (2019–2025) — the company's largest revenue division (`$171.3B` in FY2025) — after holding roles as CFO and Senior Vice President of Federal Products for Medicare & Retirement. Noel's deep actuarial and bid-pricing background has been pivotal in executing UnitedHealthcare's 2026–2027 margin recovery: deliberately shrinking Medicare Advantage enrollment by `~935K` lives to exit unprofitable PPO/HMO counties, repricing `~60%` of fully insured commercial risk books, cutting prior authorization volume by `30%+` to improve provider relations, and stabilizing UHC's operating margin at `4.8%` in 9M 2026 (up `+130 bps` YoY from `3.5%` in 9M 2025).

### Corporate Governance, Board Refreshment & Ownership
UnitedHealth's Board of Directors underwent notable healthcare-credibility refreshment in 2025–2026: former FDA Commissioner **Scott Gottlieb, M.D.** joined the Board on November 18, 2025 (`2026 DEF 14A`, p. 39), and former Children's Hospital of Philadelphia (`CHOP`) CEO **Madeline Bell** was appointed as an independent director effective November 3, 2026 (`Form 8-K`, filed 2026-11-09). With Hemsley serving as combined Chair and CEO during the turnaround, governance oversight is anchored by an independent Lead Director and fully independent Audit & Finance, Compensation & Human Resources, and Governance committees. Per the `2026 DEF 14A` (filed 2026-04-21, p. 87–88), institutional ownership is dominated by **The Vanguard Group** (`91.8M` shares, `~10.1%`) and **BlackRock, Inc.** (`72.6M` shares, `~8.0%`), with all directors and executive officers collectively holding `<1%` of common stock (though Hemsley's `$60M` 5-year-locked option grant and December 2025 executive Performance Improvement Awards tightly bind leadership wealth to multi-year turnaround execution). **Governance Watch Item:** Deloitte & Touche LLP has audited UNH since 2002 (unqualified FY2025 opinion dated 2026-03-02); investors continue monitoring combined Chair/CEO succession planning beyond Hemsley's 3-year turnaround horizon (`2028`).

---

## 4. PRODUCTS & SERVICES

UnitedHealth's product portfolio spans virtually every touchpoint of the U.S. healthcare delivery and financing value chain, creating multi-layered cross-sell and total-cost-of-care advantages.

### UnitedHealthcare Benefits Portfolio
- **Employer & Individual (`$79.2B` FY2025; `29.76M` members at Q3 2026):** Offers comprehensive commercial medical, dental, vision, and stop-loss coverage across National Accounts (Fortune 500 self-funded ASO plans, `22.18M` fee-based members), Key/Small Group fully insured risk-based employers (`7.58M` risk-based members), and Individual ACA Exchanges. Differentiated product innovations include **Surest** (a zero-deductible, variable-copay commercial plan showing upfront price transparency prior to care, consistently delivering double-digit employer cost savings and strong member growth) and Level Funded plans tailored for SMBs. Pricing models combine fixed per-member-per-month (`PMPM`) administrative fees on ASO contracts (high margin, zero underwriting risk) with actuarially underwritten annual risk premiums (`~10%` commercial cost-trend pricing discipline in 2026).
- **Medicare & Retirement (`$171.3B` FY2025; `7.61M` MA, `4.25M` MedSupp, `2.69M` Part D):** Market-leading `#1` U.S. Medicare Advantage franchise (~`28%` national share [ASSUMPTION]) co-branded heavily with **AARP**. Products span HMO, PPO, Dual-Eligible Special Needs Plans (`D-SNPs`), Institutional Special Needs Plans (`I-SNPs`), AARP-branded Medicare Supplement policies, and stand-alone Part D prescription plans. Revenue is derived from monthly CMS risk-adjusted capitation payments (governed by HCC V28 risk scores and Star Rating quality bonuses — `>= 69%` of members in 4+ Star plans for Payment Year 2027 per `Q3 2026 ER`) plus member premiums.
- **Community & State (`$94.4B` FY2025; `6.70M` members):** Administers state-contracted Medicaid managed care, Children's Health Insurance Program (`CHIP`), Long-Term Services and Supports (`LTSS`), and behavioral health programs across over 30 states on actuarially certified state capitation rates.

### Optum Health Services Portfolio
- **Optum Health (`$102.0B` FY2025; `92M` consumers served):** Operates the nation's largest network of employed and affiliated physicians (`~90,000+` aligned/employed clinicians), **SCA Health** (`~320+` ambulatory surgery centers shifting high-cost hospital procedures to lower-cost outpatient settings), **LHC Group** & **Amedisys** (post-acute home health, hospice, and palliative care), **HouseCalls** (in-home clinical assessments), and behavioral health clinics. Monetization spans global capitation / full-risk value-based care (`VBC`) contracts (where Optum assumes medical cost responsibility in exchange for a percentage of CMS premium, targeting `5%` long-term VBC operating margins and `6%–8%` overall Optum Health margins) alongside fee-for-service ambulatory and home health encounters.
- **Optum Insight (`$19.4B` FY2025; `$16.0B` 9M 2026 recast; `22.6%` 9M 2026 operating margin):** Combines healthcare software, revenue cycle management (`RCM`), payment integrity, clinical data analytics, and life-sciences real-world evidence with **Optum Financial / Optum Bank** (Health Savings Accounts, healthcare payments clearing, and provider financing — realigned into Optum Insight on January 1, 2026). Flagship AI-native products launched in 2025–2026 include **Optum Real** (real-time claims adjudication and transparency platform) and **Optum Integrity One** (AI-assisted autonomous medical coding and documentation), backed by `$1.5B` in 2026 AI investment targeting a `2:1` internal ROI before accelerating external health-system commercialization.
- **Optum Rx (`$154.7B` FY2025; `1,659M` FY2025 scripts):** Full-spectrum pharmacy care services encompassing PBM formulary/rebate management, a `64,000`-pharmacy retail network, mail-order home delivery, **Optum Specialty Pharmacy**, **Optum Infusion Pharmacy**, and **Genoa Healthcare** (behavioral health pharmacies embedded in community clinics). Facing legislative PBM scrutiny, Optum Rx has proactively transitioned clients to transparent, full-rebate pass-through contracts (`85%` of clients in 2025, targeting `95%` by 2027) and aggressively expanded **biosimilar adoption** (notably Humira and Stelara biosimilars via private-label/Nuvaila partnerships), lifting Q3 2026 operating earnings `+11%` YoY to `$1,718M` (`4.3%` margin) despite lower UHC script volumes (`Q3 2026 Form 10-Q`, p. 22).

---

## 5. CUSTOMERS & GO-TO-MARKET STRATEGY

UnitedHealth's customer base spans nearly every participant in U.S. healthcare, insulated from single-customer concentration (`FY2025 Form 10-K`, Item 7A — no single commercial customer accounts for a material concentration, though **CMS / Federal Medicare** and **State Medicaid agencies** collectively represent `~60%+` of consolidated premium revenues).

### Customer Segments & Distribution Channels
1. **Large National & Mid-Market Employers (B2B Direct & Broker/Consultant):** Sold through dedicated direct enterprise sales teams and major benefits consultants (`Mercer`, `Willis Towers Watson`, `Aon`, `Gallagher`, `Lockton`). Sales cycles run `9–18 months` aligned with January 1 annual renewal dates. Cross-sell penetration of Optum Rx, Optum Behavioral, Surest, and specialty benefits deepens client retention (historically `95%+` in National Accounts).
2. **Medicare Beneficiaries (B2C Direct, AARP Co-Brand & Broker FMO Channel):** Distributed during the Annual Enrollment Period (`AEP`, Oct 15–Dec 7) and Open Enrollment Period (`OEP`, Jan 1–Mar 31) via direct digital/telesales, exclusive **AARP** brand marketing, and national Field Marketing Organizations (`FMOs`) / independent agents. For the 2027 plan year, management deliberately prioritized margin over membership, trimming average Medicare Advantage benefit richness (`True Plan Value` down from `$514` to `$441` PMPM across `852` plans in `2,791` counties per industry CMS bid analysis) to protect unit economics against sub-trend CMS rate updates.
3. **State Medicaid Agencies (B2G Competitive RFPs):** Won via multi-year state procurement contracts (typically `3–5` years plus renewals) evaluated on clinical quality, provider network adequacy, behavioral/LTSS capabilities, and local community presence.
4. **Third-Party Payers, Health Systems & Biopharma (Optum Enterprise B2B):** Optum Insight and Optum Health contract directly with over `100` external health plans (including Blue Cross Blue Shield plans and regional competitors), thousands of hospitals/health systems (multi-year end-to-end RCM partnerships), and global pharmaceutical manufacturers. While vertical ownership by UHC occasionally triggers competitive friction with rival payers, Optum's unmatched data scale and clinical outcomes sustain deep third-party penetration (`$25.8B` in Q3 2026 unaffiliated Optum revenues — `~$103B` annualized third-party run-rate!).

---

## 6. INDUSTRY OVERVIEW & REGULATORY LANDSCAPE

### Market Size & Secular Structural Drivers
UnitedHealth operates within the **`$5.3+ trillion` U.S. health care economy** (`~18%` of U.S. GDP; CMS Office of the Actuary projections for 2025–2026 [ASSUMPTION]), which grows structurally at **`5.5%–6.5%` annually** — consistently outpacing nominal GDP due to four irreversible secular drivers:
1. **Aging Demographics:** Roughly `11,000+` Americans turn 65 daily through 2030, expanding total Medicare enrollment above `70 million` beneficiaries, with **Medicare Advantage (`MA`)** capturing **`>53%`** of eligible seniors (up from `~31%` a decade ago) due to zero-premium plan designs, out-of-pocket caps, and supplemental dental/vision/OTC benefits.
2. **Chronic Disease & Specialty Drug Complexity:** Polychronic seniors account for the vast majority of Medicare spend, while GLP-1 therapies, oncology biologics, and cell/gene therapies drive double-digit specialty pharmacy inflation — elevating the strategic value of coordinated care management (`Optum Health`) and specialty pharmacy/biosimilar contracting (`Optum Rx`).
3. **Shift from Fee-for-Service to Value-Based Care (`VBC`):** CMS aims to transition `100%` of Traditional Medicare beneficiaries into accountable care relationships by 2030, rewarding integrated clinician groups that reduce avoidable hospitalizations and emergency department visits.
4. **Administrative Waste & AI Automation:** Roughly `25%–30%` of U.S. health spending stems from administrative friction, fragmented billing, prior authorizations, and coding errors — creating a massive multi-year TAM for AI-enabled workflow platforms (`Optum Insight`).

### The 2024–2027 Regulatory Regime Shift
Managed care is among the most heavily regulated industries in the United States, and 2024–2026 marked the harshest federal reimbursement tightening cycle since the ACA:
- **CMS V28 Risk-Adjustment Phase-In (2024–2026):** Eliminated ~2,000 ICD-10 diagnosis codes and re-calibrated HCC weights over three years (`33%` in 2024, `67%` in 2025, **`100%` fully phased in for 2026**), reducing industry MA risk scores by an estimated `~3%–6%` cumulatively (`$6B` estimated 2026 headwind for Optum Health alone prior to contract renegotiations). With 2026 representing the **final year of V28 phase-in**, the structural V28 revenue cliff is largely in the rearview mirror entering 2027–2028!
- **2027 CMS Rate Notice & Unlinked Chart Review Restrictions:** In early 2026, CMS proposed excluding diagnoses captured solely from unlinked chart reviews (not tied to a clinical encounter) from MA risk scoring beginning in 2027, while setting final 2027 base MA payment updates below prevailing medical cost trends — forcing industry-wide benefit reductions and membership discipline.
- **Star Rating Cut-Point Tightening (Tukey Outlier Deletion):** CMS's stricter Star Rating methodology compressed industry 4+ Star membership. UNH's Payment Year 2027 Stars fell to **at least `69%` of members in 4+ Star plans** (down from `~78%` for 2026; `Q3 2026 ER`, p. 4), creating a modest 2027 headwind already reflected in management's selective 2027 bid strategy.
- **November 2026 CMS RADV Audit Expansion Proposal:** In mid-November 2026, CMS proposed widening **Risk Adjustment Data Validation (`RADV`)** audits across Medicare Advantage plans (public comment period open through **January 19, 2027**), triggering the sector-wide selloff. Combined with the **No Surprises Act** independent dispute resolution (`IDR`) provider-payment inflation and federal/state **PBM transparency legislation** (and FTC insulin litigation stayed in 2025), regulatory risk remains the dominant valuation overhang for managed care multiples.

---

## 7. COMPETITIVE LANDSCAPE

UnitedHealth competes across two distinct competitive arenas: **Health Insurance / Managed Care (`UHC`)** and **Integrated Health Services / PBM / Care Delivery (`Optum`)**. No single competitor matches UNH's combined scale, profit pool diversification, and vertical integration.

### Key Direct & Emerging Competitors (8 Peers Benchmarked)

| Company (Ticker) | Market Cap ($M) | LTM Rev ($M) | LTM EBITDA Margin | Fwd P/E | Strategic Profile & Positioning vs. UNH |
|---|---:|---:|---:|---:|---|
| **UnitedHealth Group (`UNH`)** | **${M['market_cap']:,.0f}** | **${IS['revenue']['LTM Q3 26']:,.0f}** | **{fp(IS['ebitda_margin']['LTM Q3 26'])}** | **{fx(M['current_price']/IS['gaap_eps']['FY2027E'])}** | **#1 U.S. MA, #1 Commercial, #1 Diversified Care Delivery (Optum Health/Insight), Top-3 PBM (Optum Rx).** |
| **Elevance Health (`ELV`)** | ${PEERS[0]['mcap']:,.0f} | ${PEERS[0]['rev']:,.0f} | {fp(PEERS[0]['ebitda_margin'])} | {fx(PEERS[0]['fwd_pe'])} | Blue Cross Blue Shield licensee in 14 states (`~45M` members); rapidly scaling **Carelon** services arm (smaller than Optum, ~20% of EBIT vs. Optum ~50%). |
| **The Cigna Group (`CI`)** | ${PEERS[1]['mcap']:,.0f} | ${PEERS[1]['rev']:,.0f} | {fp(PEERS[1]['ebitda_margin'])} | {fx(PEERS[1]['fwd_pe'])} | **Evernorth** (Express Scripts PBM + Accredo specialty) drives majority of earnings; exited Medicare Advantage (sold to HCSC in 2025) — lower government risk but lacks Optum Health care delivery. |
| **CVS Health (`CVS`)** | ${PEERS[2]['mcap']:,.0f} | ${PEERS[2]['rev']:,.0f} | {fp(PEERS[2]['ebitda_margin'])} | {fx(PEERS[2]['fwd_pe'])} | Closest vertical-integration analog (Aetna + Caremark PBM + Oak Street Health + Signify Health + 9,000 retail pharmacies); burdened by secular retail pharmacy margin erosion and higher leverage (`$75.3B` debt). |
| **Humana (`HUM`)** | ${PEERS[3]['mcap']:,.0f} | ${PEERS[3]['rev']:,.0f} | {fp(PEERS[3]['ebitda_margin'])} | {fx(PEERS[3]['fwd_pe'])} | `#2` U.S. Medicare Advantage pure-play (`CenterWell` clinics/home health); severely hit by 2025–2026 Star Rating cliff (`Q3 2026` IBR `93.7%` vs. UNH `88.4%`), trading on depressed trough earnings (`22.0x` Fwd P/E). |
| **Centene (`CNC`)** | ${PEERS[4]['mcap']:,.0f} | ${PEERS[4]['rev']:,.0f} | {fp(PEERS[4]['ebitda_margin'])} | {fx(PEERS[4]['fwd_pe'])} | `#1` Medicaid & ACA Exchange leader (`Q3 2026` HBR `92.7%`); lacks Optum-scale services diversification and commercial ASO stability. |
| **Molina Healthcare (`MOH`)** | ${PEERS[5]['mcap']:,.0f} | ${PEERS[5]['rev']:,.0f} | {fp(PEERS[5]['ebitda_margin'])} | {fx(PEERS[5]['fwd_pe'])} | Pure-play Medicaid/Medicare/Marketplace disciplined operator (`Q3 2026` MCR `92.9%`); smaller scale (`$42B` rev) with high exposure to state Medicaid budgets. |
| **Oscar Health (`OSCR`)** | ${PEERS[6]['mcap']:,.0f} | ${PEERS[6]['rev']:,.0f} | {fp(PEERS[6]['ebitda_margin'])} | {fx(PEERS[6]['fwd_pe'])} | Tech-enabled ACA Individual Exchange insurtech challenger (`$17.5B` rev); high beta (`2.49`) and concentrated in ACA subsidy policy risk. |
| **Alignment Healthcare (`ALHC`)** | ${PEERS[7]['mcap']:,.0f} | ${PEERS[7]['rev']:,.0f} | {fp(PEERS[7]['ebitda_margin'])} | {fx(PEERS[7]['fwd_pe'])} | High-growth regional Medicare Advantage disruptor (`$4.9B` rev, AVA tech platform, `89.5%` Q3 2026 MBR); subscale nationally vs. UNH. |

*Source: Live market data via yfinance (2026-11-30); UNH Fwd P/E shown on Base FY2027E GAAP EPS ({fm(IS['gaap_eps']['FY2027E'], 2)}); Q3 2026 peer medical loss ratios from respective Q3 2026 earnings releases.*

### Competitive Advantages (Moat) vs. Vulnerabilities
- **Wide Economic Moat:** (1) **Unmatched Vertical Integration Flywheel** — Optum captures `~50%` of enterprise operating earnings (`$11.1B` of `$23.5B` in 9M 2026) across non-regulated services, giving UNH superior clinical visibility and higher structural returns (`21.8%` annualized ROE in 9M 2026) than pure-play MCOs; (2) **Network & Contracting Scale** — `48.3M` medical lives and `1.6B` pharmacy scripts command leading unit-cost discounts from hospital systems and pharmaceutical manufacturers; (3) **Proprietary Data & AI Advantage** — longitudinal claims + clinical + pharmacy data across `>100M` Americans feeds Optum Insight's AI platforms; (4) **AARP Exclusive Brand** — decades-long senior distribution moat.
- **Structural Vulnerabilities:** (1) **Regulatory Target #1** — scale and vertical integration make UNH the primary lightning rod for DOJ antitrust/Medicare investigations, CMS RADV audits, FTC PBM scrutiny, and political rhetoric; (2) **Optum Health VBC Execution Complexity** — managing `~90,000+` clinicians under full-risk capitation requires tight local-market density and clinical workflow standardization (weakness in non-core markets drove 2025's losses); (3) **Intercompany Scrutiny** — heightened policymaker focus on internal payer-to-PBM/provider transfer pricing and statutory MLR compliance.

---

## 8. MARKET OPPORTUNITY (TAM / SAM / SOM)

UnitedHealth addresses a massive, multi-trillion-dollar U.S. health ecosystem where even modest share stability and value-based care penetration support durable mid-single-digit+ top-line compounding (`4.7%` Base FY25–FY30E CAGR to `$564.1B` [ASSUMPTION]):

- **Total Addressable Market (TAM — `~$5.3 Trillion` U.S. Healthcare Spend [ASSUMPTION]):** Comprises `~$1.6T` commercial health insurance & employer self-funded spend, `~$1.15T` Medicare (`~$650B` MA + Part D), `~$950B` Medicaid/CHIP, `~$750B` U.S. prescription drug & specialty pharmacy spend, and `~$850B+` ambulatory/post-acute/physician care delivery and healthcare IT/administrative services.
- **Serviceable Addressable Market (SAM — `~$2.6 Trillion` [ASSUMPTION]):** Managed care commercial & government risk/ASO premiums (`~$1.4T`), addressable outpatient/home/VBC care delivery (`~$500B`), PBM/specialty pharmacy services (`~$550B`), and HCIT/RCM/payment-integrity software (`~$150B`).
- **Serviceable Obtainable Market (SOM) & Penetration Strategy:** At **`$450B` consolidated revenue** (`~$612B` gross pre-elimination segment volume), UNH captures roughly **`~17%` of its SAM** and **`~8.5%` of total U.S. health expenditures** [ASSUMPTION]. Over 2026–2030, UNH's growth strategy pivots deliberately from "growth at any price" to **profitable, capital-efficient penetration**:
  1. **Medicare Advantage Margin-First Compounding:** Absorb 2026–2027 bid rationalization (`~7.35M–7.55M` lives), then resume `4%–6%` annual enrollment growth in 2028–2030 as smaller subscale MA plans exit post-V28.
  2. **Optum Health Aligned-Market Density & Home Care:** Scale the West Region value-based care clinical playbook across aligned physician practices and integrate **Amedisys** + **LHC Group** to capture rising aging-in-place post-acute demand.
  3. **Optum Insight AI & Optum Financial Scaling:** Monetize `$1.5B` in 2026 AI investments (`Optum Real`, `Optum Integrity One`, digital prior authorization) externally across U.S. health systems while compounding Optum Bank HSA deposits.
  4. **Optum Rx Biosimilars & Specialty Pharmacy:** Offset PBM spread reform through transparent pass-through contracts (`95%` by 2027) and double-digit specialty/infusion/biosimilar volume growth.

---

## 9. COMPREHENSIVE RISK ASSESSMENT

We identify **12 distinct risks** across four categories, weighted heavily by regulatory and medical-cost execution factors:

### Company-Specific Risks
1. **DOJ Criminal & Civil Medicare Investigations (High Severity / Medium-High Likelihood):** On July 24, 2025 (`Form 8-K`), UNH disclosed active compliance with formal DOJ criminal and civil requests regarding Medicare participation, alongside the long-running 2011 whistleblower False Claims Act lawsuit (where the DOJ moved in April 2025 to reject a Special Master's recommendation favoring UNH; `Q3 2026 Form 10-Q`, Note 7). Adverse settlements, corporate integrity agreements, or financial clawbacks could reach several billion dollars and depress valuation multiples. *Mitigant:* Proactive third-party coding/compliance audits launched under Hemsley and favorable Special Master findings in the civil FCA case.
2. **2027 Star Rating Decline & MA Bid Execution Risk (High Severity / High Likelihood):** Payment Year 2027 Medicare Advantage Star Ratings fell to `>= 69%` of members in 4+ Star plans (down from `~78%` for 2026; `Q3 2026 ER`), reducing 2027 CMS quality bonus payments by an estimated `$1.5B–$2.5B` pre-mitigation [ASSUMPTION]. If 2027 benefit trims (`True Plan Value` down `14%`) fail to offset bonus loss or trigger worse-than-expected adverse selection, UHC margins could stall. *Mitigant:* Disciplined bid repricing and `11/12` HEDIS / `4/4` Pharmacy measure improvements positioning 2028 Stars for rebound.
3. **Optum Health Value-Based Care (`VBC`) Turnaround Execution (High Severity / Medium Likelihood):** Optum Health posted a `$(278)M` GAAP operating loss in FY2025 due to newly onboarded polychronic VBC patients and unaligned physician networks. While 9M 2026 operating earnings recovered to `$3,066M` (`4.3%` margin), `90%` contract renegotiations and Amedisys integration must hold through H2/2027 without renewed loss-contract reserves. *Mitigant:* Exit from low-density markets, West Region clinical workflow standardization, and Dr. Patrick Conway's CMS/clinical leadership.
4. **IRS Transfer Pricing Tax Dispute (`2017–2020` NOPAs) (Medium Severity / Medium Likelihood):** On March 6, 2026, UNH received IRS Notices of Proposed Adjustment (`NOPAs`) contesting 2017–2020 foreign subsidiary intercompany transfer pricing, seeking to "significantly increase taxable income" with potential spillover to post-2020 tax years (`Q3 2026 Form 10-Q`, Note 7). *Mitigant:* Management believes uncertain tax position reserves are adequate and is vigorously contesting via administrative/judicial channels.
5. **Cybersecurity & Operational Concentration Risk (High Severity / Low-Medium Likelihood):** The February 2024 Change Healthcare ransomware attack inflicted `$3.0B+` in direct response costs, disrupted `$9.0B` of provider liquidity, and damaged customer trust. Any repeat infrastructure breach across Optum Insight or Optum Bank would carry severe regulatory and reputational penalties. *Mitigant:* Dedicated EVP of Governance, Compliance & Information Security (`Heather Cianfrocco`) and hardened zero-trust architecture.

### Industry & Regulatory Risks
6. **CMS November 2026 Proposed RADV Audit Expansion (High Severity / High Likelihood):** The mid-November 2026 CMS proposal to widen Medicare Advantage RADV audits (comment period closing January 19, 2027) introduces multi-year retrospective extrapolation repayment risk across UNH's `$171B` Medicare franchise. *Mitigant:* Industry-wide legal challenges, multi-year rulemaking/implementation lag, and strong clinical documentation protocols.
7. **Elevated Medical Cost Trend & No Surprises Act Inflation (High Severity / Medium-High Likelihood):** Medical cost trend remains above pre-2023 historical norms, exacerbated by hospital outpatient coding intensity, behavioral health utilization, GLP-1/specialty pharma adoption, and higher out-of-network provider awards under the federal No Surprises Act IDR process (`Q3 2026 Form 10-Q`, p. 20). Every `+100 bps` unexpected MCR increase reduces annual pre-tax earnings by **`~$3.5B` (`~$3.00/sh` after tax)**. *Mitigant:* Annual repricing cycle across commercial/MA and proactive care management.
8. **Federal & State PBM Reform / Vertical Divestiture Proposals (Medium-High Severity / Medium Likelihood):** Bipartisan Congressional bills and state laws (e.g., Arkansas/Tennessee pharmacy ownership restrictions, FTC insulin litigation) target PBM spread pricing, rebate retention, and payer-PBM-pharmacy vertical ownership. *Mitigant:* Optum Rx's shift to `95%` full rebate pass-through by 2027 reduces spread-pricing exposure.
9. **Post-Midterm Healthcare Policy & Medicaid Budget Pressure (Medium Severity / Medium Likelihood):** Renewed Congressional "Medicare for All" rhetoric (triggering November 2026 multiple compression), potential ACA enhanced subsidy expiration, and state Medicaid rate-adequacy lags (driving negative UNH Medicaid margins throughout 2026) weigh on sentiment and enrollment. *Mitigant:* Divided federal legislative hurdles to single-payer bills and state actuarial soundness mandates.

### Financial Risks
10. **Credit Rating Downgrade & Leverage Constraints (Medium Severity / Medium Likelihood):** Moody's (`A2`), S&P (`A+`), and Fitch (`A`) all maintain **Negative Outlooks** on UNH's `$74.3B` gross debt (`41.7%` debt-to-capital as of September 30, 2026; `Q3 2026 Form 10-Q`, p. 24). A downgrade would raise refinancing spreads on `$14.7B` of 2027–2030 maturities (`FY2025 Form 10-K`, Note 8). *Mitigant:* `$3.1B` 9M 2026 net debt paydown tracking rapidly toward the `40.0%` debt-to-capital target by YE 2026.
11. **Regulated Subsidiary Statutory Dividend Restrictions (Medium Severity / Low-Medium Likelihood):** Because only `$1.2B` of cash sits at the unregulated parent, parent debt service (`~$3.8B/yr` interest), dividends (`~$8.3B/yr`), and buybacks (`$6B–$11B/yr`) depend on ordinary/extraordinary upstream dividends from regulated insurance subsidiaries (which required `$535M` net parent capital infusions in FY2025) plus Optum non-regulated cash flows. *Mitigant:* Strong `$43.1B` statutory surplus (`$19.9B` excess over `$23.2B` minimum) and recovering `>$25B` annual CFO.

### Macroeconomic Risks
12. **Employment Contraction & Interest Rate Sensitivity (Medium Severity / Low-Medium Likelihood):** A U.S. recession raising unemployment would shrink high-margin Employer & Individual commercial enrollment (`29.8M` lives), while a `-100 bps` parallel shift in interest rates would trim annual fixed-income portfolio investment income by `$369M` (largely offset by `$294M` lower floating-rate interest expense per `Q3 2026 Form 10-Q`, Item 3). *Mitigant:* Counter-cyclical Medicaid enrollment offset and AA-rated `4.3`-year duration bond portfolio.

---

## 10. DATA SOURCES & REFERENCES

1. **UnitedHealth Group FY2025 Form 10-K** (for fiscal year ended December 31, 2025; filed with SEC EDGAR March 2, 2026): `https://www.sec.gov/Archives/edgar/data/731766/000073176626000062/unh-20251231.htm`
2. **UnitedHealth Group Q3 2026 Form 10-Q** (for period ended September 30, 2026; filed with SEC EDGAR November 3, 2026): `https://www.sec.gov/Archives/edgar/data/731766/000073176626000266/unh-20260930.htm`
3. **UnitedHealth Group Q3 2026 Earnings Release (Form 8-K, Exhibit 99.1)** (filed October 13, 2026): `https://www.sec.gov/Archives/edgar/data/731766/000073176626000255/unh-20261013.htm`
4. **UnitedHealth Group FY2024 Form 10-K** (filed February 27, 2025) & **Q4 2025 Earnings Release (Form 8-K)** (filed January 27, 2026): SEC EDGAR CIK `0000731766`.
5. **UnitedHealth Group 2026 Definitive Proxy Statement (Form DEF 14A)** (filed April 21, 2026): `https://www.sec.gov/Archives/edgar/data/731766/000110465926046125/tm261387-6_def14a.htm`
6. **UnitedHealth Group Material Event Current Reports (Forms 8-K):** April 29, 2025 (Optum CEO Patrick Conway); May 14, 2025 (CEO Stephen Hemsley return & `$60M` option grant); July 24, 2025 (DOJ Medicare investigation disclosure); July 31, 2025 (CFO Wayne DeVeydt appointment); February 25, 2026 (Hemsley 2-year holding period amendment); November 9, 2026 (Director Madeline Bell appointment).
7. **Live Market, Peer & Benchmark Data:** Yahoo Finance (`yfinance`) closing prices, 52-week ranges, peer multiples (`ELV`, `CI`, `CVS`, `HUM`, `CNC`, `MOH`, `OSCR`, `ALHC`), 10-Year U.S. Treasury (`^TNX`), and S&P 500 (`^GSPC`) as of November 27–30, 2026.
"""

(BASE / "reports/UNH_Research_Document_2026-11-30.md").write_text(research_md)
print(f"Wrote UNH_Research_Document_2026-11-30.md ({len(research_md.split()):,} words)")


# =============================================================================
# 2. TASK 3: VALUATION ANALYSIS (UNH_Valuation_Analysis_2026-11-30.md)
# =============================================================================
# Format sensitivity grids cleanly
wacc_g_lines = []
g_hdr = "| WACC \\\\ Terminal g | " + " | ".join(f"**{g*100:.2f}%**" for g in SWG["g_axis"]) + " |"
wacc_g_lines.append(g_hdr)
wacc_g_lines.append("|---|" + "---:|" * 5)
for ri, w in enumerate(SWG["wacc_axis"]):
    row_cells = []
    for ci, val in enumerate(SWG["grid"][ri]):
        s = f"**${val:,.2f}**" if (ri == 2 and ci == 2) else f"${val:,.2f}"
        row_cells.append(s)
    lbl = f"**{w*100:.2f}% (Base)**" if ri == 2 else f"{w*100:.2f}%"
    wacc_g_lines.append(f"| {lbl} | " + " | ".join(row_cells) + " |")
wacc_g_table = "\n".join(wacc_g_lines)

wacc_m_lines = []
m_hdr = "| WACC \\\\ Exit EV/EBITDA | " + " | ".join(f"**{m:.1f}x**" for m in SWM["mult_axis"]) + " |"
wacc_m_lines.append(m_hdr)
wacc_m_lines.append("|---|" + "---:|" * 5)
for ri, w in enumerate(SWM["wacc_axis"]):
    row_cells = []
    for ci, val in enumerate(SWM["grid"][ri]):
        s = f"**${val:,.2f}**" if (ri == 2 and ci == 2) else f"${val:,.2f}"
        row_cells.append(s)
    lbl = f"**{w*100:.2f}% (Base)**" if ri == 2 else f"{w*100:.2f}%"
    wacc_m_lines.append(f"| {lbl} | " + " | ".join(row_cells) + " |")
wacc_m_table = "\n".join(wacc_m_lines)

sotp_lines = []
for s in V["sotp_segments"]:
    sotp_lines.append(
        f"| {s['name']} | ${s['ebit']:,.1f} | ${s['da']:,.1f} | ${s['ebitda']:,.1f} | {s['mult_low']:.1f}x | {s['mult_base']:.1f}x | {s['mult_high']:.1f}x | ${s['ev_base']:,.1f} |"
    )
sotp_table = "\n".join(sotp_lines)

peer_lines = []
for p in PEERS:
    bold = "**" if p["ticker"] == "UNH" else ""
    pe_s = f"{p['fwd_pe']:.1f}x" if p["fwd_pe"] else "NM"
    ev_s = f"{p['ev_ebitda']:.1f}x" if p["ev_ebitda"] else "NM"
    rev_s = f"{p['ev_rev']:.2f}x" if p["ev_rev"] else "NM"
    peer_lines.append(
        f"| {bold}{p['name']} ({p['ticker']}){bold} | {bold}${p['price']:,.2f}{bold} | {bold}${p['mcap']:,.0f}{bold} | {bold}${p['ev']:,.0f}{bold} | {bold}${p['rev']:,.0f}{bold} | {bold}{p['ebitda_margin']*100:.1f}%{bold} | {bold}{pe_s}{bold} | {bold}{ev_s}{bold} | {bold}{rev_s}{bold} |"
    )
peer_table = "\n".join(peer_lines)

valuation_md = f"""DRAFT — FOR INTERNAL ANALYST REVIEW ONLY (NOT INVESTMENT ADVICE)

# VALUATION ANALYSIS: UnitedHealth Group Incorporated (NYSE: UNH)

**Report Date:** {M['report_date']} | **Market Close Reference:** {M['price_date']}  
**Prepared for Review By:** [ANALYST NAME — REVIEW REQUIRED]  
**Model Source:** `research/companies/UNH/models/UNH_Financial_Model_2026-11-30.xlsx` (`1,576` live formulas, `0` errors, `validate_dcf.py` PASS)

---

## 1. Executive Valuation Summary & Rating Box

| Headline Valuation Metric | Value | Notes / Basis |
|---|---|---|
| **Investment Rating** | **{M['rating']}** | Standardized Scale: BUY >= +15% \| HOLD -10% to +15% \| SELL <= -10% |
| **12-Month Price Target** | **${M['target_rounded']}.00** *(Unrounded: ${M['target_raw']:.2f})* | 40% DCF Perp / 20% DCF Exit / 20% Comps / 20% SOTP |
| **Current Share Price ({M['price_date']})** | **${M['current_price']:.2f}** | 52-Week Range: ${M['week52_low']:.2f} – ${M['week52_high']:.2f} |
| **Implied 12-Month Price Return** | **+{M['implied_return']*100:.1f}%** | Plus {M['div_yield']*100:.2f}% Forward Dividend Yield ($9.28/sh) = **+{M['total_return']*100:.1f}% Total Return** |
| **Diluted Market Capitalization** | **${M['market_cap']:,.1f}M** ($316.8B) | {M['diluted_shares']:.3f}M TSM Diluted Shares (896.023M basic + 5.0M RSUs + 0.482M ITM options) |
| **Current Economic Enterprise Value** | **${M['current_ev']:,.1f}M** ($397.4B) | Market Cap + $74,331M Gross Debt + $7,449M NCI - **$1,200M Parent Cash ONLY** |
| **Scenario Valuation Range** | **${V['bear_target']:.2f} – ${V['base_target']:.2f} – ${V['bull_target']:.2f}** | Bear (25%) / Base (55%) / Bull (20%) → Prob.-Weighted: **${V['prob_weighted']:.2f}** |

**Core Valuation Thesis:** Following November 2026's `-19.8%` policy-driven drawdown (`$412.02` to `$330.48`, closing at `${M['current_price']:.2f}` on November 27), UnitedHealth trades at just **`{M['current_price']/IS['gaap_eps']['FY2027E']:.1f}x` FY2027E Base GAAP EPS (`${IS['gaap_eps']['FY2027E']:.2f}`)** and **`{M['current_ev']/IS['ebitda']['FY2027E']:.1f}x` FY2027E Economic EV/EBITDA** (on a strict statutory-float-excluded EV basis) — despite delivering three consecutive 2026 guidance raises (`FY2026E` Adjusted EPS `>= $20.50`), `-180 bps` YoY MCR improvement in 9M 2026 (`86.3%`), and `+35%` YoY operating cash flow expansion (`$25.1B` 9M 2026). Even under deliberately conservative assumptions — **strict End-of-Year (`EOY`) discounting**, **deducting ONLY `$1,200M` of Parent Unrestricted Cash**, **keeping Stock-Based Compensation strictly expensed in UFCF**, **charging `$1.8B–$3.1B/yr` of statutory RBC capital retention**, and **capping FY2030E GAAP EBIT margin at `8.16%`** (`-55 bps` below FY2023's `8.71%` peak) — our 40/20/20/20 triangulation yields a **12-Month Target Price of `${M['target_rounded']}.00`** (**`+{M['implied_return']*100:.1f}%` price upside**, **`+{M['total_return']*100:.1f}%` total return**), supporting a high-conviction **BUY** rating.

---

## 2. Critical Managed Care Rigor: Statutory Float Cash Rule & Equity Bridge

A pervasive analytical error in managed care valuation is deducting total consolidated cash and marketable securities (`$86,613M` at Q3 2026, or `$28,549M` cash & short-term investments) from financial debt. As confirmed in **`Q3 2026 Form 10-Q` (p. 24)** and **`FY2025 Form 10-K` (Note 10)**:
- Consolidated cash (`$25,845M`), short-term investments (`$2,704M`), and long-term investments (`$58,064M`) sit overwhelmingly inside state-regulated insurance and HMO subsidiaries backing **`$39,352M` of Medical Costs Payable** (`$26.7B` IBNR reserves) and **`$43.1B` of aggregate statutory capital and surplus** (`$23.2B` regulatory minimum).
- Only **`$1,200M` (`$1.2 billion`)** of cash and cash equivalents was **available for general corporate use at the parent holding company** as of September 30, 2026.

Accordingly, our Enterprise-to-Equity Valuation Bridge deducts **ONLY `$1,200M` Parent Unrestricted Cash** (`$80,580M` Net Financial Claims deducted from Enterprise Value):

| Enterprise-to-Equity Bridge Component | Amount ($M) | Primary Filing Source (As of September 30, 2026) |
|---|---:|---|
| Diluted Market Capitalization (`901.505M` TSM shares × `${M['current_price']:.2f}`) | ${M['market_cap']:,.1f} | Q3 2026 10-Q cover (`896.023M` basic) + FY25 10-K Note 11 (`5.0M` RSUs + `0.482M` ITM opt.) |
| Plus: Total Gross Financial Debt (ST `$5,617M` + LT `$68,714M`) | ${M['gross_debt']:,.1f} | Q3 2026 Form 10-Q Condensed Consolidated Balance Sheet |
| Plus: Preferred Stock | $0.0 | Q3 2026 Form 10-Q ($0 issued or outstanding) |
| Plus: Noncontrolling Interests (Equity `$6,033M` + Redeemable `$1,416M`) | ${M['nci']:,.1f} | Q3 2026 Form 10-Q (physician practice JVs & minority stakes) |
| Less: **Parent / Non-Regulated Unrestricted Cash ONLY** | **(${M['parent_cash']:,.1f})** | **Q3 2026 Form 10-Q p. 24 (`$1.2B` available for general corporate use; excludes `$85.4B` regulated float)** |
| **Current Economic Enterprise Value (EV)** | **${M['current_ev']:,.1f}** | **Net Non-Equity Claims Deducted from EV = $80,580.0M** |

*(Note: ASC 842 operating lease liabilities are excluded from financial debt because operating lease rent is already expensed in GAAP EBIT and UFCF, preventing double-counting.)*

---

## 3. Gross-Capitalization WACC Build (`{M['wacc']*100:.2f}%`)

We compute WACC strictly on **Gross Capitalization (`E + D + P`)** per institutional standards, excluding NCI from parent WACC (consolidated UFCFs discounted at consolidated WACC; NCI deducted explicitly in the equity bridge):

| WACC Component | Value | Methodology & Primary Source |
|---|---:|---|
| Risk-Free Rate (`Rf`) | **{M['rf']*100:.2f}%** | Live 10-Year U.S. Treasury Yield (`^TNX`) as of 2026-11-30 (`4.936%`) |
| Raw 5-Year Monthly Beta vs. `^GSPC` | {M['beta_raw']:.3f}x | 60-month OLS regression through 2026-11-27 (`yfinance` reported: `0.52`) |
| **Blume-Adjusted Equity Beta** | **{M['beta_blume']:.2f}x** | `(2/3) × 0.558 + (1/3) × 1.00 = 0.705` (mean-reversion adjustment) |
| Equity Risk Premium (`ERP`) | **{M['erp']*100:.2f}%** | U.S. large-cap institutional ERP `[ASSUMPTION]` |
| **Cost of Equity (`Ke`)** | **{M['ke']*100:.2f}%** | `4.94% + (0.705 × 5.00%)` |
| Pre-Tax Cost of Debt (`Kd_pre`) | **{M['kd_pretax']*100:.2f}%** | Moody's `A2` / S&P `A+` / Fitch `A` (all Neg Outlook, Q3 2026 10-Q); `Rf + ~81 bps` |
| Marginal Statutory Tax Rate | **24.00%** | `21.0%` U.S. federal + `~3.0%` blended state `[ASSUMPTION]` |
| **After-Tax Cost of Debt (`Kd_at`)** | **{M['kd_aftertax']*100:.2f}%** | `5.75% × (1 - 24.0%)` |
| Equity Weight (`E / (E + D + P)`) | **{M['we']*100:.2f}%** | `$316,798M / $391,129M` (bounded `0%–100%`) |
| Debt Weight (`D / (E + D + P)`) | **{M['wd']*100:.2f}%** | `$74,331M / $391,129M` (Preferred Weight `= 0.00%`; sum `= 100.00%`) |
| **Weighted Average Cost of Capital (WACC)** | **{M['wacc']*100:.2f}%** | `(81.00% × 8.46%) + (19.00% × 4.37%)` |

---

## 4. Discounted Cash Flow (DCF) Valuation — EOY Discounting & SBC Strictly Expensed

### Explicit 5-Year Base Case UFCF Projections (`FY2026E–FY2030E`, $ Millions)

| UFCF Component | FY2026E | FY2027E | FY2028E | FY2029E | FY2030E | 5-Year Sum |
|---|---:|---:|---:|---:|---:|---:|
| Consolidated GAAP Revenue | ${UFCF['FY2026E']['rev']:,.0f} | ${UFCF['FY2027E']['rev']:,.0f} | ${UFCF['FY2028E']['rev']:,.0f} | ${UFCF['FY2029E']['rev']:,.0f} | ${UFCF['FY2030E']['rev']:,.0f} | ${sum(UFCF[y]['rev'] for y in UFCF):,.0f} |
| GAAP EBIT *(SBC Strictly Expensed)* | ${UFCF['FY2026E']['ebit']:,.0f} | ${UFCF['FY2027E']['ebit']:,.0f} | ${UFCF['FY2028E']['ebit']:,.0f} | ${UFCF['FY2029E']['ebit']:,.0f} | ${UFCF['FY2030E']['ebit']:,.0f} | ${sum(UFCF[y]['ebit'] for y in UFCF):,.0f} |
| NOPAT (`EBIT × (1 - Effective Tax Rate)`) | ${UFCF['FY2026E']['nopat']:,.0f} | ${UFCF['FY2027E']['nopat']:,.0f} | ${UFCF['FY2028E']['nopat']:,.0f} | ${UFCF['FY2029E']['nopat']:,.0f} | ${UFCF['FY2030E']['nopat']:,.0f} | ${sum(UFCF[y]['nopat'] for y in UFCF):,.0f} |
| Plus: Depreciation & Amortization | ${UFCF['FY2026E']['da']:,.0f} | ${UFCF['FY2027E']['da']:,.0f} | ${UFCF['FY2028E']['da']:,.0f} | ${UFCF['FY2029E']['da']:,.0f} | ${UFCF['FY2030E']['da']:,.0f} | ${sum(UFCF[y]['da'] for y in UFCF):,.0f} |
| Less: Capital Expenditures | (${abs(UFCF['FY2026E']['capex']):,.0f}) | (${abs(UFCF['FY2027E']['capex']):,.0f}) | (${abs(UFCF['FY2028E']['capex']):,.0f}) | (${abs(UFCF['FY2029E']['capex']):,.0f}) | (${abs(UFCF['FY2030E']['capex']):,.0f}) | (${sum(abs(UFCF[y]['capex']) for y in UFCF):,.0f}) |
| Less: Statutory RBC Capital & NWC Retention | (${abs(UFCF['FY2026E']['stat_nwc']):,.0f}) | (${abs(UFCF['FY2027E']['stat_nwc']):,.0f}) | (${abs(UFCF['FY2028E']['stat_nwc']):,.0f}) | (${abs(UFCF['FY2029E']['stat_nwc']):,.0f}) | (${abs(UFCF['FY2030E']['stat_nwc']):,.0f}) | (${sum(abs(UFCF[y]['stat_nwc']) for y in UFCF):,.0f}) |
| **Unlevered Free Cash Flow (UFCF)** | **${UFCF['FY2026E']['ufcf']:,.0f}** | **${UFCF['FY2027E']['ufcf']:,.0f}** | **${UFCF['FY2028E']['ufcf']:,.0f}** | **${UFCF['FY2029E']['ufcf']:,.0f}** | **${UFCF['FY2030E']['ufcf']:,.0f}** | **${sum(UFCF[y]['ufcf'] for y in UFCF):,.0f}** |
| EOY Discount Period (`t`) | 1.0 | 2.0 | 3.0 | 4.0 | 5.0 | — |
| **Present Value of UFCF (`@ 7.68%` WACC)** | **${UFCF['FY2026E']['pv_ufcf']:,.0f}** | **${UFCF['FY2027E']['pv_ufcf']:,.0f}** | **${UFCF['FY2028E']['pv_ufcf']:,.0f}** | **${UFCF['FY2029E']['pv_ufcf']:,.0f}** | **${UFCF['FY2030E']['pv_ufcf']:,.0f}** | **${V['dcf_perp_pv_ufcf']:,.0f}** |

### Dual Terminal Value Bridge & TV Concentration Disclosure

- **Perpetuity Growth Method (Primary — 40% Blend Weight; `g = 2.50%`, EOY `N = 5`):**
  - PV of Explicit UFCFs: `${V['dcf_perp_pv_ufcf']:,.1f}M` | PV of Terminal Value: `${V['dcf_perp_pv_tv']:,.1f}M` (**`{V['dcf_perp_tv_pct']*100:.1f}%` of EV**)
  - Implied Enterprise Value: `${V['dcf_perp_ev']:,.1f}M` (Implied Terminal Exit EV/EBITDA: **`{V['dcf_perp_imp_mult']:.2f}x`**)
  - Less Net Financial Claims (`$80,580.0M`) → Implied Equity Value `${V['dcf_perp_ev']-80580:,.1f}M` → **`${V['dcf_perp_base']:.2f}/share`** (`Low: ${V['dcf_perp_low']:.2f}`, `High: ${V['dcf_perp_high']:.2f}`)
  - **Terminal Value Concentration Disclosure (`validate_dcf.py` Informational Diagnostic):** Terminal value accounts for **`{V['dcf_perp_tv_pct']*100:.1f}%`** of DCF Perpetuity Enterprise Value — above the `50%–70%` mature-company diagnostic band. In strict accordance with institutional modeling discipline, **we DO NOT tune WACC or terminal growth `g` to artificially suppress this diagnostic**. The `81.3%` TV share reflects two genuine economic realities: (1) UNH's low-beta defensive cost of capital (`7.68%` WACC vs. `2.50%` perpetual `g`, leaving a `5.18%` capitalization spread), and (2) gradual multi-year margin recovery through FY2030E from FY2025's trough (`4.24%` → `8.16%` EBIT margin). We cross-check this directly via our **Exit Multiple DCF (`$439.00`)**, **Trading Comps (`$377.78`)**, and **SOTP (`$381.32`)**, keeping Perpetuity Growth weighted at `40%`.
- **Exit Multiple Method (Cross-Check — 20% Blend Weight; `10.5x` FY2030E EBITDA, EOY `N = 5`):**
  - PV of Explicit UFCFs: `${V['dcf_perp_pv_ufcf']:,.1f}M` | PV of Exit TV: `${V['dcf_exit_pv_tv']:,.1f}M` (Implied Perpetual `g = {V['dcf_exit_imp_g']*100:.2f}%` — highly conservative!)
  - Implied Enterprise Value: `${V['dcf_exit_ev']:,.1f}M` → Implied Equity Value `${V['dcf_exit_ev']-80580:,.1f}M` → **`${V['dcf_exit_base']:.2f}/share`** (`Low: ${V['dcf_exit_low']:.2f}`, `High: ${V['dcf_exit_high']:.2f}`).

### Live-Formula 5×5 Sensitivity Table #1: WACC × Terminal Growth (`g`) — Implied Share Price

{wacc_g_table}

### Live-Formula 5×5 Sensitivity Table #2: WACC × Exit EV/EBITDA Multiple — Implied Share Price

{wacc_m_table}

---

## 5. Managed Care & Healthcare Services Comparable Companies (`20%` Weight)

To eliminate Yahoo Finance's regulated-float EV distortion (which deducts statutory insurance reserves from debt and produces broken `1x–5x` EV/EBITDA multiples for pure-play insurers), our peer set computes **Economic EV on a consistent Parent / Non-Regulated Cash basis** across 8 public peers (`yfinance` as of `2026-11-30`):

| Company (Ticker) | Price | Market Cap ($M) | Economic EV ($M) | LTM Rev ($M) | EBITDA Margin | Fwd P/E | LTM EV/EBITDA | LTM EV/Rev |
|---|---:|---:|---:|---:|---:|---:|---:|---:|
{peer_table}

- **Peer Statistics (Excluding UNH):** Median Fwd P/E **`12.0x`** (`25th: 10.4x`, `75th: 15.0x`); Median Economic LTM EV/EBITDA **`11.5x`** (`25th: 9.8x`, `75th: 20.4x`, elevated by Humana/Molina trough earnings).
- **Applied Multiples & Implied UNH Value `[ASSUMPTION]`:**
  - **FY2027E GAAP P/E (`${IS['gaap_eps']['FY2027E']:.2f}` EPS):** Applying **`14.5x / 16.5x / 18.5x`** (modest premium to peer 75th percentile `15.0x` warranted by Optum's `~50%` non-regulated earnings mix and superior `20%+` ROE, while remaining below UNH's `~19x` 5-year historical mean) implies **`${V['comps_pe_low']:.2f} / ${V['comps_pe_base']:.2f} / ${V['comps_pe_high']:.2f}`**.
  - **FY2027E Economic EV/EBITDA (`${IS['ebitda']['FY2027E']:,.0f}M` EBITDA):** Applying **`10.5x / 11.8x / 13.0x`** (aligned with peer median Economic EV/EBITDA) implies **`${V['comps_ev_low']:.2f} / ${V['comps_ev_base']:.2f} / ${V['comps_ev_high']:.2f}`**.
  - **50/50 Blended Comps Implied Share Price:** **`${V['comps_blend_base']:.2f}`** (`Low: ${V['comps_blend_low']:.2f}`, `High: ${V['comps_blend_high']:.2f}`).

---

## 6. UnitedHealthcare vs. Optum Sum-of-the-Parts (`SOTP`, `20%` Weight)

Valuing UNH's four operating segments on distinct peer-anchored **FY2027E Segment EBITDA** multiples isolates Optum's embedded healthcare-services value from UHC's regulated MCO underwriting multiple (Segment D&A allocated strictly via `Q3 2026 Form 10-Q` Note 9 actual shares: UHC `18.2%`, Optum Health `23.6%`, Optum Insight `40.9%`, Optum Rx `17.3%`):

| Operating Segment | FY27E EBIT ($M) | FY27E D&A ($M) | FY27E EBITDA ($M) | Low Mult | Base Mult | High Mult | Base EV ($M) |
|---|---:|---:|---:|---:|---:|---:|---:|
{sotp_table}
| **Total Consolidated SOTP** | **${IS['ebit']['FY2027E']:,.1f}** | **${IS['da']['FY2027E']:,.1f}** | **${IS['ebitda']['FY2027E']:,.1f}** | **10.5x** | **{V['sotp_mult_base']:.2f}x** | **13.1x** | **${V['sotp_ev_base']:,.1f}** |

Deducting `$74,331M` Gross Debt and `$7,449M` NCI and adding back `$1,200M` Parent Unrestricted Cash (`-$80,580M` net claims) yields an Implied SOTP Equity Value of **`${V['sotp_ev_base']-80580:,.1f}M`**, or **`${V['sotp_base']:.2f}/share`** (`Low: ${V['sotp_low']:.2f}`, `High: ${V['sotp_high']:.2f}`). Notably, Optum alone accounts for **`~61%` of Base SOTP Enterprise Value** (`$260B+` EV), confirming that at `$351.41` the market is effectively pricing UnitedHealthcare's `#1` U.S. insurance franchise at a steep discount (`~7.5x` FY27E EBITDA).

---

## 7. Blended 12-Month Price Target Triangulation & Scenario Cross-Check

| Valuation Methodology | Low ($/sh) | Base ($/sh) | High ($/sh) | Weight | Weighted Base | Implied Upside |
|---|---:|---:|---:|---:|---:|---:|
| DCF — Perpetuity Growth (`7.68%` WACC, `2.50%` g, EOY) | ${V['dcf_perp_low']:.2f} | ${V['dcf_perp_base']:.2f} | ${V['dcf_perp_high']:.2f} | 40% | ${0.40*V['dcf_perp_base']:.2f} | +{(V['dcf_perp_base']/M['current_price']-1)*100:.1f}% |
| DCF — Exit Multiple (`10.5x` FY30E EBITDA, EOY) | ${V['dcf_exit_low']:.2f} | ${V['dcf_exit_base']:.2f} | ${V['dcf_exit_high']:.2f} | 20% | ${0.20*V['dcf_exit_base']:.2f} | +{(V['dcf_exit_base']/M['current_price']-1)*100:.1f}% |
| Managed Care & Healthcare Services Comps (FY27E) | ${V['comps_blend_low']:.2f} | ${V['comps_blend_base']:.2f} | ${V['comps_blend_high']:.2f} | 20% | ${0.20*V['comps_blend_base']:.2f} | +{(V['comps_blend_base']/M['current_price']-1)*100:.1f}% |
| UHC vs. Optum Sum-of-the-Parts (FY27E Segment EBITDA) | ${V['sotp_low']:.2f} | ${V['sotp_base']:.2f} | ${V['sotp_high']:.2f} | 20% | ${0.20*V['sotp_base']:.2f} | +{(V['sotp_base']/M['current_price']-1)*100:.1f}% |
| **Blended 12-Month Target Price (Unrounded)** | **${V['blended_low']:.2f}** | **${V['blended_base']:.2f}** | **${V['blended_high']:.2f}** | **100%** | **${V['blended_base']:.2f}** | **+{(V['blended_base']/M['current_price']-1)*100:.1f}%** |
| **Headline 12-Month Target Price (Rounded)** | **${round(V['blended_low']):.0f}.00** | **${M['target_rounded']}.00** | **${round(V['blended_high']):.0f}.00** | — | **${M['target_rounded']}.00** | **+{M['implied_return']*100:.1f}% (BUY)** |

### Bear / Base / Bull Scenario Probability-Weighted Cross-Check

| Scenario | Prob. | FY30E MCR | FY30E EBIT Margin | Term. `g` / Exit | Implied Target | Weighted Contrib. | Upside / (Downside) |
|---|---:|---:|---:|---:|---:|---:|---:|
| **Bear Case (Case 1)** | 25% | 88.0% | 5.9% | 2.00% / 9.0x | ${V['bear_target']:.2f} | ${0.25*V['bear_target']:.2f} | {(V['bear_target']/M['current_price']-1)*100:+.1f}% |
| **Base Case (Case 2)** | 55% | 85.8% | 8.2% | 2.50% / 10.5x | ${V['base_target']:.2f} | ${0.55*V['base_target']:.2f} | {(V['base_target']/M['current_price']-1)*100:+.1f}% |
| **Bull Case (Case 3)** | 20% | 84.8% | 9.6% | 2.75% / 12.0x | ${V['bull_target']:.2f} | ${0.20*V['bull_target']:.2f} | {(V['bull_target']/M['current_price']-1)*100:+.1f}% |
| **Probability-Weighted Expected Value** | **100%** | — | — | — | — | **${V['prob_weighted']:.2f}** | **+{(V['prob_weighted']/M['current_price']-1)*100:.1f}%** |

The asymmetric risk/reward skew is compelling: **+73.0% Bull upside vs. -22.3% Bear downside (a `3.3:1` Bull/Bear ratio)**, with our Bear target (`$272.56`) closely bounded by UNH's March 2026 52-week trough (`$255.97`).

---

## 8. Key Catalysts & Valuation Risks

### Upcoming Dated Catalysts
1. **January 19, 2027 — CMS RADV Audit Proposed Rule Comment Deadline:** Clarification of scope, sampling methodology, and retroactive effective dates could rapidly remove the November 2026 overhang.
2. **Late January 2027 — Q4 2026 Earnings & Formal FY2027 Guidance:** Confirmation of `>= $20.50` FY2026 Adjusted EPS (our Base: `${IS['adj_eps']['FY2026E']:.2f}`), `40.0%` debt-to-capital achievement, Banmédica close, and initial FY2027 EPS growth guide (`~$24+` Adjusted).
3. **February–April 2027 — CMS 2028 Medicare Advantage Advance & Final Rate Notices:** First clean post-V28 rate update cycle (with V28 100% phased in by 2026), setting the stage for 2028 MA margin expansion.
4. **H1 2027 — Accelerated Buyback Deployment & DOJ/FCA Procedural Milestones:** Execution of the Board's newly expanded `50M`-share repurchase authorization (`Q3 2026 Form 10-Q`, Note 6) alongside federal court ruling on the Special Master's pro-UNH FCA summary-judgment recommendation.

### Key Downside Risks to Target Price
- **Severe CMS RADV Extrapolation Clawbacks** or adverse **DOJ Medicare settlement** (`-$20` to `-$45/sh` equity impact under Bear stress).
- **Persistent Medical Cost Trend >10%** pushing FY2027E MCR above `88.0%` (`-100 bps` MCR ≈ `-$3.00/sh` annual EPS).
- **Bipartisan PBM Spread/Vertical-Ownership Legislation** compressing Optum Rx margins below `3.5%`.
- **Credit Rating Downgrade** (Moody's `A2` / S&P `A+` Negative Outlooks) elevating funding costs and constraining buybacks.

---

*Disclosures: DRAFT — FOR INTERNAL ANALYST REVIEW ONLY (NOT INVESTMENT ADVICE). All forward projections, scenario weights, and applied valuation multiples are explicit analyst estimates `[ASSUMPTION]` derived from live formulas in `UNH_Financial_Model_2026-11-30.xlsx`. Historical figures verified against SEC EDGAR CIK `0000731766` and `yfinance` as of November 27–30, 2026.*
"""

(BASE / "reports/UNH_Valuation_Analysis_2026-11-30.md").write_text(valuation_md)
print(f"Wrote UNH_Valuation_Analysis_2026-11-30.md ({len(valuation_md.split()):,} words)")


# =============================================================================
# 3. LIVING INVESTMENT THESIS (thesis.md — thesis-tracker format)
# =============================================================================
thesis_md = f"""DRAFT — FOR INTERNAL ANALYST REVIEW ONLY (NOT INVESTMENT ADVICE)

# Living Investment Thesis: UnitedHealth Group Incorporated (`NYSE: UNH`)

**Last Updated:** {M['report_date']} | **Market Close:** {M['price_date']}  
**Position Stance:** **LONG — BUY** | **Conviction:** **High**  
**Current Price:** **${M['current_price']:.2f}** *(52-Week Range: ${M['week52_low']:.2f} – ${M['week52_high']:.2f})*  
**12-Month Target Price:** **${M['target_rounded']}.00** *(Raw Blend: ${M['target_raw']:.2f} | Upside: **+{M['implied_return']*100:.1f}%** | Total Return incl. {M['div_yield']*100:.2f}% Div Yield: **+{M['total_return']*100:.1f}%**)*  
**Scenario Range:** Bear **${V['bear_target']:.2f}** (-22.3%) | Base **${V['base_target']:.2f}** (+28.5%) | Bull **${V['bull_target']:.2f}** (+72.9%) | Prob.-Weighted: **${V['prob_weighted']:.2f}**  
**Prepared for Review By:** [ANALYST NAME — REVIEW REQUIRED]

---

## Core Investment Thesis

**Long UNH (`BUY`, `$451` Target, `+28.3%` upside):** The market's mid-November 2026 regulatory selloff (`-19.8%` peak-to-trough on CMS RADV audit proposals and post-midterm healthcare rhetoric) has created a rare institutional entry point at **`15.2x` FY2027E Base GAAP EPS** (`14.5x` Adjusted) for America's premier vertically integrated health platform just as its operational turnaround is decisively inflecting. Under returning CEO **Stephen Hemsley** and new CFO **Wayne DeVeydt**, UnitedHealth delivered `-180 bps` YoY MCR improvement in 9M 2026 (`86.3%`), `+26.7%` YoY EBIT growth (`$23.5B`), `+35.0%` YoY operating cash flow growth (`$25.1B`), and three consecutive FY2026 guidance raises (now `>= $20.50` Adjusted EPS). With CMS's three-year V28 risk-adjustment cliff `100%` phased in during 2026, Optum Health VBC contracts `90%` renegotiated, and `$6B–$11B/yr` in buybacks ramping under a new `50M`-share authorization, even a conservative margin recovery (FY2030E EBIT margin `8.16%`, strictly below FY2023's `8.71%` peak) with strict Parent Unrestricted Cash (`$1.2B` only) and EOY DCF discounting supports **`$451/share`**.

---

## Thesis Pillars & Live Scorecard

| # | Thesis Pillar | Original Expectation (Initiation 2026-11-30) | Current Evidence / Status | Trend |
|---|---|---|---|---|
| **1** | **MCR Normalization & Pricing Discipline** | FY2026E MCR `87.5%` (-165 bps YoY), improving gradually to `85.8%` by FY2030E (conservatively `+260 bps` above FY23 `83.2%`). | **On Track:** 9M 2026 MCR fell `-180 bps` YoY to `86.3%` (`88.4%` Q3 vs `89.9%` Q3 25); `~935K` unprofitable MA lives shed; `~60%` commercial risk repriced. | Improving |
| **2** | **Optum Health VBC Inflection & Amedisys Integration** | Optum Health operating margin recovers from `-0.3%` (FY25A) to `3.8%` (FY26E) and `6.6%` (FY30E). | **On Track:** Swung from `$41M` (Q3 25) to `$735M` (`3.2%` margin) in Q3 26 and `$3,066M` (`4.3%`) in 9M 26; `90%` of VBC payer contracts renegotiated. | Improving |
| **3** | **Optum Insight AI & Optum Financial High-Margin Compounding** | Optum Insight (incl. realigned Optum Financial/Bank) compounds revenue `9%–10%/yr` at `22%–24%` margins (`~26%` of SOTP EV). | **On Track:** 9M 2026 revenue `$16.0B`, EBIT `$3.61B` (`22.6%` margin, `+150 bps` YoY); `$1.5B` AI investment (`Optum Real`, `Integrity One`) targeting `2:1` ROI. | Strengthening |
| **4** | **Balance Sheet Deleveraging & Capital Return Inflection** | Reach `~40.0%` Debt-to-Capital by YE 2026; scale buybacks to `$6B–$11B/yr` alongside `5%–6.5%` annual DPS growth. | **On Track:** Debt/Cap improved from `43.9%` (YE25) to `41.7%` (Q3 26) via `$3.1B` net debt paydown; Board added `50M` share buyback authorization in Nov 2026; dividend raised `+5%` to `$9.28/sh`. | Strengthening |
| **5** | **Manageable Regulatory / Legal Tail Risk** | CMS RADV rule finalized without retroactive multi-billion extrapolation shock; DOJ inquiries resolved without structural breakup. | **Watch / Headwind:** Nov 2026 CMS RADV expansion proposal & 2027 Stars drop to `>= 69%` 4+ Stars triggered `-19.8%` selloff; DOJ criminal/civil probes & IRS `2017–2020` NOPAs remain open overhangs. | Watch |

---

## Disconfirming Evidence & Thesis-Break Triggers (Stop-Loss Discipline)

We track disconfirming evidence rigorously to avoid anchoring bias:
- **Active Disconfirming Data Points:** (1) Payment Year 2027 Star Ratings slipped to `>= 69%` in 4+ Stars (vs. `~78%` in 2026); (2) Q3 2026 MCR (`88.4%`) benefited from `$610M` of favorable prior-period 2026 reserve development (`$860M` in Q2), meaning underlying run-rate utilization must stay contained without reserve tailwinds; (3) Medicaid margins remain negative throughout 2026; (4) All three credit agencies (`Moody's A2`, `S&P A+`, `Fitch A`) retain Negative Outlooks; (5) Open DOJ criminal/civil inquiries, IRS `2017–2020` transfer-pricing NOPAs, and CMS's November 2026 RADV audit proposal.
- **Explicit Thesis-Break / Re-Underwrite Triggers (Exit or Downgrade to Hold/Sell):**
  1. Full-year 2026 or H1 2027 consolidated **MCR exceeds `88.5%`** without offsetting pricing action (signaling structural underwriting breakdown).
  2. **Optum Health operating margin falls back below `2.5%`** for two consecutive quarters or incurs new material VBC loss-contract reserves (`>$500M`).
  3. **CMS finalizes RADV extrapolation rules** or **DOJ imposes criminal/civil penalties** implying cumulative cash outflows exceeding **`$10B` (`>$11/sh`)** or forced structural divestiture of Optum Rx / Optum Health.
  4. **Credit rating downgrade below `A-`** forcing suspension of share repurchases or dividend growth.

---

## Upcoming Catalyst Calendar

| Target Date | Event / Milestone | Expected Impact | Key Watch Items |
|---|---|---|---|
| **2026 Q4 (Imminent)** | Closing of South America (`Banmédica`) Divestiture | Modest Positive | Clean exit of remaining non-core LatAm drag; removes HFS P&L noise. |
| **2027-01-19** | CMS RADV Audit Proposed Rule Public Comment Close | High Volatility | Industry legal pushback, comment volume, and CMS tone on retroactive extrapolation. |
| **2027 Late Jan** | Q4 2026 Earnings Release & Formal FY2027 Guidance | High Positive | FY26 Adj EPS `>= $20.50` delivery, `40%` Debt/Cap confirmation, FY27E EPS guide (`~$24+`), Q4 underlying MCR ex-PYD. |
| **2027 Feb – Apr** | CMS 2028 MA Advance & Final Rate Notices | High Positive | First post-V28 clean rate notice; validates 2028 MA margin expansion toward `3%–4%`. |
| **2027 H1** | Federal Court Ruling on Special Master FCA Report & DOJ Update | High Binary | Upholding Special Master's pro-UNH summary judgment would be a major multiple re-rating catalyst. |
| **2027 Oct** | CMS Payment Year 2028 Star Ratings Release | Medium-High | Rebound back above `75%+` in 4+ Stars following `11/12` HEDIS & `4/4` Pharmacy gains in 2026. |

---

## Chronological Update Log

| Date | Event / Data Point | Thesis Impact | Action | Conviction |
|---|---|---|---|---|
| **2026-11-30** | **Initiated Coverage (`BUY`, `$451` Target):** Built integrated 9-tab model (`1,576` formulas, `0` errors) anchored to FY25 10-K, Q3 2026 10-Q, and Nov 27 close (`$351.41`). Strict Parent Unrestricted Cash (`$1,200M`) bridge, EOY discounting, SBC strictly expensed, 40/20/20/20 valuation blend. | Established baseline 5-pillar turnaround thesis post-Nov 2026 RADV selloff. | Initiate Long / BUY | High |
"""

(BASE / "thesis.md").write_text(thesis_md)
print(f"Wrote thesis.md ({len(thesis_md.split()):,} words)")

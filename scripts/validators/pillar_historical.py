"""Pillar 1: Historical Financial Ground Truth Validator (SEC XBRL US-GAAP/IFRS + Non-SEC Fallback)."""

from __future__ import annotations

import json
import math
import re
from datetime import date, datetime
from pathlib import Path
from typing import Any

from .discovery import CompanyArtifacts
from .excel_extract import ModelExtraction, PeriodColumn, StatementRow
from .market_client import MarketClient
from .models import CheckResult, Severity
from .registry import IssuerInfo
from .sec_client import SecClient

# Canonical XBRL tag priority matrix from Architectural Plan Section 4.1.2
# (metric_key, statement_key, period_type, us_gaap_tags, ifrs_tags, abs_compare)
XBRL_METRIC_SPECS: list[tuple[str, str, str, tuple[str, ...], tuple[str, ...], bool]] = [
    (
        "revenue",
        "is",
        "duration",
        (
            "RevenueFromContractWithCustomerExcludingAssessedTax",
            "Revenues",
            "SalesRevenueNet",
            "RevenueFromContractWithCustomerIncludingAssessedTax",
            "RegulatedAndUnregulatedOperatingRevenue",
            "InterestAndDividendIncomeOperating",
            "RevenuesNetOfInterestExpense",
            "RealEstateRevenueNet",
            "InsuranceServicesRevenue",
        ),
        ("Revenue", "RevenueFromContractsWithCustomers", "RevenueFromSaleOfGoods"),
        False,
    ),
    (
        "cost_of_revenue",
        "is",
        "duration",
        (
            "CostOfGoodsAndServicesSold",
            "CostOfRevenue",
            "CostOfGoodsAndServiceExcludingDepreciationDepletionAndAmortization",
            "CostOfGoodsSold",
            "CostOfServices",
        ),
        ("CostOfSales",),
        True,
    ),
    (
        "gross_profit",
        "is",
        "duration",
        ("GrossProfit",),
        ("GrossProfit",),
        False,
    ),
    (
        "operating_income",
        "is",
        "duration",
        ("OperatingIncomeLoss",),
        ("ProfitLossFromOperatingActivities",),
        False,
    ),
    (
        "pretax_income",
        "is",
        "duration",
        (
            "IncomeLossFromContinuingOperationsBeforeIncomeTaxesExtraordinaryItemsNoncontrollingInterest",
            "IncomeLossFromContinuingOperationsBeforeIncomeTaxesMinorityInterestAndIncomeLossFromEquityMethodInvestments",
        ),
        ("ProfitLossBeforeTax",),
        False,
    ),
    (
        "income_tax",
        "is",
        "duration",
        ("IncomeTaxExpenseBenefit",),
        ("IncomeTaxExpenseContinuingOperations", "IncomeTaxExpenseBenefit"),
        True,
    ),
    (
        "net_income",
        "is",
        "duration",
        ("NetIncomeLoss", "ProfitLoss", "IncomeLossFromContinuingOperations"),
        ("ProfitLossAttributableToOwnersOfParent", "ProfitLoss", "ProfitLossFromContinuingOperations"),
        False,
    ),
    (
        "diluted_eps",
        "is",
        "duration",
        ("EarningsPerShareDiluted", "IncomeLossFromContinuingOperationsPerDilutedShare"),
        ("DilutedEarningsLossPerShare", "DilutedEarningsLossPerShareFromContinuingOperations"),
        False,
    ),
    (
        "cash",
        "bs",
        "instant",
        (
            "CashAndCashEquivalentsAtCarryingValue",
            "CashCashEquivalentsRestrictedCashAndRestrictedCashEquivalents",
        ),
        ("CashAndCashEquivalents",),
        False,
    ),
    (
        "total_assets",
        "bs",
        "instant",
        ("Assets",),
        ("Assets",),
        False,
    ),
    (
        "total_liabilities",
        "bs",
        "instant",
        ("Liabilities",),
        ("Liabilities",),
        False,
    ),
    (
        "total_equity",
        "bs",
        "instant",
        ("StockholdersEquity", "StockholdersEquityIncludingPortionAttributableToNoncontrollingInterest"),
        ("EquityAttributableToOwnersOfParent", "Equity"),
        False,
    ),
    (
        "cfo",
        "cf",
        "duration",
        (
            "NetCashProvidedByUsedInOperatingActivities",
            "NetCashProvidedByUsedInOperatingActivitiesContinuingOperations",
        ),
        ("CashFlowsFromUsedInOperatingActivities",),
        False,
    ),
    (
        "capex",
        "cf",
        "duration",
        (
            "PaymentsToAcquirePropertyPlantAndEquipment",
            "PaymentsToAcquireProductiveAssets",
            "PaymentsToAcquirePropertyPlantAndEquipmentAndIntangibleAssets",
        ),
        (
            "PurchaseOfPropertyPlantAndEquipmentClassifiedAsInvestingActivities",
            "PurchaseOfPropertyPlantAndEquipmentIntangibleAssetsOtherThanGoodwillInvestmentPropertyAndOtherNoncurrentAssets",
            "AdditionsOtherThanThroughBusinessCombinationsPropertyPlantAndEquipment",
        ),
        True,
    ),
    (
        "sbc",
        "cf",
        "duration",
        ("ShareBasedCompensation", "AllocatedShareBasedCompensationExpense"),
        ("ExpenseFromSharebasedPaymentTransactionsWithEmployees",),
        True,
    ),
    (
        "da",
        "cf",
        "duration",
        ("DepreciationDepletionAndAmortization", "DepreciationAndAmortization"),
        ("DepreciationAndAmortisationExpense", "AdjustmentsForDepreciationAndAmortisationExpense"),
        True,
    ),
]

ANNUAL_FORMS = {"10-K", "10-K/A", "20-F", "20-F/A", "40-F", "40-F/A"}
QUARTERLY_FORMS = {"10-Q", "10-Q/A"}

# yfinance non-SEC line mapping: canonical_key -> (statement_key, candidate_row_names, abs_compare)
YF_METRIC_MAP: list[tuple[str, str, str, tuple[str, ...], bool]] = [
    ("revenue", "is", "income_stmt", ("Total Revenue", "Operating Revenue"), False),
    ("gross_profit", "is", "income_stmt", ("Gross Profit",), False),
    ("operating_income", "is", "income_stmt", ("Operating Income", "EBIT"), False),
    ("net_income", "is", "income_stmt", ("Net Income", "Net Income Common Stockholders"), False),
    ("diluted_eps", "is", "income_stmt", ("Diluted EPS",), False),
    ("total_assets", "bs", "balance_sheet", ("Total Assets",), False),
    ("total_equity", "bs", "balance_sheet", ("Stockholders Equity", "Common Stock Equity", "Total Equity Gross Minority Interest"), False),
    ("cash", "bs", "balance_sheet", ("Cash And Cash Equivalents", "Cash Cash Equivalents And Short Term Investments"), False),
    ("cfo", "cf", "cashflow", ("Operating Cash Flow", "Cash Flow From Continuing Operating Activities"), False),
    ("capex", "cf", "cashflow", ("Capital Expenditure", "Purchase Of PPE"), True),
]


def _parse_iso(s: str | None) -> date | None:
    if not s or not isinstance(s, str):
        return None
    try:
        return datetime.strptime(s[:10], "%Y-%m-%d").date()
    except ValueError:
        return None


def _select_units_entries(
    tag_obj: dict[str, Any],
    currency: str,
    is_per_share: bool,
) -> list[dict[str, Any]]:
    """Select XBRL fact entries matching the model's reporting currency."""
    units = tag_obj.get("units")
    if not isinstance(units, dict):
        return []
    ccy = currency.upper()
    if is_per_share:
        preferred = [f"{ccy}/shares", f"{ccy}/share"]
    else:
        preferred = [ccy]
    for key in preferred:
        if key in units and isinstance(units[key], list):
            return units[key]
    # Case-insensitive fallback matching currency
    for key, val in units.items():
        if not isinstance(val, list):
            continue
        kup = key.upper()
        if is_per_share and kup.startswith(f"{ccy}/"):
            return val
        if not is_per_share and kup == ccy:
            return val
    return []


def _detect_issuer_fy_offset(
    taxonomy_facts: dict[str, Any],
    currency: str,
    fye_mmdd: str | None,
) -> int:
    """Compute the issuer's canonical (fy - end_date.year) offset from original 10-K/20-F filings.

    Only Jan/Feb fiscal year ends (e.g., ROST/TJX vs NVDA/WMT) can have a non-zero offset (-1 vs 0).
    All March–December fiscal year ends always map end_date.year directly to FY (offset = 0).
    """
    if fye_mmdd and len(fye_mmdd) == 4 and fye_mmdd.isdigit():
        if int(fye_mmdd[:2]) not in (1, 2):
            return 0
    offsets: list[int] = []
    probe_tags = (
        "RevenueFromContractWithCustomerExcludingAssessedTax",
        "Revenues",
        "NetIncomeLoss",
        "Assets",
        "Revenue",
        "ProfitLoss",
    )
    for tag in probe_tags:
        tag_obj = taxonomy_facts.get(tag)
        if not isinstance(tag_obj, dict):
            continue
        for e in _select_units_entries(tag_obj, currency, False):
            form = str(e.get("form", "")).upper()
            if form not in ANNUAL_FORMS:
                continue
            end_dt = _parse_iso(e.get("end"))
            filed_dt = _parse_iso(e.get("filed"))
            raw_fy = e.get("fy")
            if end_dt is None or filed_dt is None or not isinstance(raw_fy, int):
                continue
            if end_dt.month not in (1, 2):
                continue
            delta = (filed_dt - end_dt).days
            if 0 <= delta <= 135 and abs(raw_fy - end_dt.year) <= 1:
                offsets.append(raw_fy - end_dt.year)
        if len(offsets) >= 3:
            break
    if offsets:
        return max(set(offsets), key=offsets.count)
    return 0


def _infer_canonical_fy(
    end_dt: date,
    fact: dict[str, Any],
    fye_mmdd: str | None,
    issuer_fy_offset: int = 0,
) -> int:
    """Resolve canonical fiscal year for an annual period end date."""
    # For March–December period ends, calendar year of end_dt is ALWAYS the canonical fiscal year
    # (guards against occasional issuer XBRL `fy` metadata typos like SHOP's 40-F tagging 2023-12-31 as fy=2022).
    if end_dt.month >= 3:
        return end_dt.year

    filed_dt = _parse_iso(fact.get("filed"))
    raw_fy = fact.get("fy")
    if filed_dt is not None and isinstance(raw_fy, int):
        delta = (filed_dt - end_dt).days
        if 0 <= delta <= 135 and abs(raw_fy - end_dt.year) <= 1:
            return raw_fy

    if fye_mmdd and len(fye_mmdd) == 4 and fye_mmdd.isdigit():
        fye_month = int(fye_mmdd[:2])
        if fye_month == 12 and end_dt.month == 1 and end_dt.day <= 7:
            return end_dt.year - 1
    return end_dt.year + issuer_fy_offset


def _extract_annual_facts_for_tag(
    taxonomy_facts: dict[str, Any],
    tag: str,
    currency: str,
    period_type: str,
    is_per_share: bool,
    fye_mmdd: str | None,
    issuer_fy_offset: int = 0,
) -> dict[int, list[dict[str, Any]]]:
    """Return {fy_year: [fact_records sorted latest-filed-first]} for a single XBRL tag."""
    tag_obj = taxonomy_facts.get(tag)
    if not isinstance(tag_obj, dict):
        return {}
    entries = _select_units_entries(tag_obj, currency, is_per_share)
    if not entries:
        return {}

    by_end: dict[str, list[dict[str, Any]]] = {}
    for e in entries:
        form = str(e.get("form", "")).upper()
        if form not in ANNUAL_FORMS:
            continue
        val = e.get("val")
        if not isinstance(val, (int, float)) or isinstance(val, bool) or not math.isfinite(val):
            continue
        end_str = e.get("end")
        end_dt = _parse_iso(end_str)
        if end_dt is None:
            continue

        if period_type == "duration":
            start_dt = _parse_iso(e.get("start"))
            if start_dt is None:
                continue
            dur = (end_dt - start_dt).days
            if not (330 <= dur <= 390):
                continue
        else:
            if fye_mmdd and len(fye_mmdd) == 4 and fye_mmdd.isdigit():
                fye_m = int(fye_mmdd[:2])
                diff_m = min((end_dt.month - fye_m) % 12, (fye_m - end_dt.month) % 12)
                if diff_m > 1:
                    continue

        by_end.setdefault(end_str[:10], []).append(e)

    by_fy: dict[int, list[dict[str, Any]]] = {}
    for end_str, recs in by_end.items():
        end_dt = _parse_iso(end_str)
        assert end_dt is not None
        recs_asc = sorted(recs, key=lambda r: str(r.get("filed", "")))
        fy_year = _infer_canonical_fy(end_dt, recs_asc[0], fye_mmdd, issuer_fy_offset=issuer_fy_offset)
        recs_desc = sorted(
            recs,
            key=lambda r: (str(r.get("filed", "")), 1 if "/A" in str(r.get("form", "")) else 0),
            reverse=True,
        )
        by_fy.setdefault(fy_year, []).extend(recs_desc)
        by_fy[fy_year].sort(
            key=lambda r: (str(r.get("filed", "")), 1 if "/A" in str(r.get("form", "")) else 0),
            reverse=True,
        )
    return by_fy


def _has_discontinued_ops(
    taxonomy_facts: dict[str, Any],
    currency: str,
    fy_year: int,
    fye_mmdd: str | None,
    issuer_fy_offset: int = 0,
) -> bool:
    for tag in (
        "IncomeLossFromDiscontinuedOperationsNetOfTax",
        "DiscontinuedOperationIncomeLossFromDiscontinuedOperationBeforeIncomeTax",
        "IncomeLossFromDiscontinuedOperationsNetOfTaxAttributableToReportingEntity",
        "ProfitLossFromDiscontinuedOperations",
    ):
        facts = _extract_annual_facts_for_tag(
            taxonomy_facts, tag, currency, "duration", False, fye_mmdd, issuer_fy_offset=issuer_fy_offset
        )
        if fy_year in facts:
            val = float(facts[fy_year][0]["val"])
            if abs(val) > 0:
                return True
    return False


def _detect_taxonomy(companyfacts: dict[str, Any]) -> str | None:
    facts = companyfacts.get("facts")
    if not isinstance(facts, dict):
        return None
    has_gaap = isinstance(facts.get("us-gaap"), dict) and len(facts["us-gaap"]) > 0
    has_ifrs = isinstance(facts.get("ifrs-full"), dict) and len(facts["ifrs-full"]) > 0
    if has_gaap and has_ifrs:
        return "us-gaap" if len(facts["us-gaap"]) >= len(facts["ifrs-full"]) else "ifrs-full"
    if has_gaap:
        return "us-gaap"
    if has_ifrs:
        return "ifrs-full"
    return None


def _resolve_metric_gt_for_fy(
    taxonomy_facts: dict[str, Any],
    taxonomy: str,
    metric_key: str,
    period_type: str,
    tags: tuple[str, ...],
    currency: str,
    unit_scale: float,
    fy_year: int,
    fye_mmdd: str | None,
    row_continuing_ops: bool = False,
    issuer_fy_offset: int = 0,
    allow_derived: bool = True,
) -> tuple[float | None, list[float], str]:
    """Resolve ground truth value (in model units), historical prior-filing values, and source string."""
    is_per_share = metric_key == "diluted_eps"
    scale = 1.0 if is_per_share else unit_scale

    ordered_tags = list(tags)
    if row_continuing_ops:
        cont_tags = [t for t in ordered_tags if "ContinuingOperations" in t]
        other_tags = [t for t in ordered_tags if "ContinuingOperations" not in t]
        ordered_tags = cont_tags + other_tags

    for tag in ordered_tags:
        by_fy = _extract_annual_facts_for_tag(
            taxonomy_facts, tag, currency, period_type, is_per_share, fye_mmdd, issuer_fy_offset=issuer_fy_offset
        )
        if fy_year in by_fy and by_fy[fy_year]:
            latest = by_fy[fy_year][0]
            val = float(latest["val"]) / scale
            prior_vals = [float(r["val"]) / scale for r in by_fy[fy_year][1:]]
            src = (
                f"{taxonomy}:{tag} ({latest.get('form', '10-K')} filed {latest.get('filed', '?')}, "
                f"end={latest.get('end', '?')})"
            )
            return val, prior_vals, src

    if not allow_derived:
        return None, [], ""

    # Derived fallbacks per Section 4.1.2 (always pass allow_derived=False to prevent recursion!)
    if metric_key == "gross_profit":
        rev_tags = XBRL_METRIC_SPECS[0][3 if taxonomy == "us-gaap" else 4]
        cogs_tags = XBRL_METRIC_SPECS[1][3 if taxonomy == "us-gaap" else 4]
        rev_v, _, rev_s = _resolve_metric_gt_for_fy(
            taxonomy_facts, taxonomy, "revenue", "duration", rev_tags, currency, unit_scale, fy_year, fye_mmdd,
            issuer_fy_offset=issuer_fy_offset, allow_derived=False,
        )
        cogs_v, _, cogs_s = _resolve_metric_gt_for_fy(
            taxonomy_facts, taxonomy, "cost_of_revenue", "duration", cogs_tags, currency, unit_scale, fy_year, fye_mmdd,
            issuer_fy_offset=issuer_fy_offset, allow_derived=False,
        )
        if rev_v is not None and cogs_v is not None:
            return rev_v - abs(cogs_v), [], f"Derived({rev_s} - {cogs_s})"

    if metric_key == "total_liabilities" and taxonomy == "us-gaap":
        a_v, _, a_s = _resolve_metric_gt_for_fy(
            taxonomy_facts, taxonomy, "total_assets", "instant", ("Assets",), currency, unit_scale, fy_year, fye_mmdd,
            issuer_fy_offset=issuer_fy_offset, allow_derived=False,
        )
        eq_v, _, eq_s = _resolve_metric_gt_for_fy(
            taxonomy_facts, taxonomy, "total_equity", "instant",
            ("StockholdersEquityIncludingPortionAttributableToNoncontrollingInterest", "StockholdersEquity"),
            currency, unit_scale, fy_year, fye_mmdd,
            issuer_fy_offset=issuer_fy_offset, allow_derived=False,
        )
        if a_v is not None and eq_v is not None:
            return a_v - eq_v, [], f"Derived({a_s} - {eq_s})"

    if metric_key == "da" and taxonomy == "us-gaap":
        dep_v, _, dep_s = _resolve_metric_gt_for_fy(
            taxonomy_facts, taxonomy, "da", "duration", ("Depreciation",), currency, unit_scale, fy_year, fye_mmdd,
            issuer_fy_offset=issuer_fy_offset, allow_derived=False,
        )
        amo_v, _, amo_s = _resolve_metric_gt_for_fy(
            taxonomy_facts, taxonomy, "da", "duration", ("AmortizationOfIntangibleAssets",), currency, unit_scale, fy_year, fye_mmdd,
            issuer_fy_offset=issuer_fy_offset, allow_derived=False,
        )
        if dep_v is not None and amo_v is not None:
            return dep_v + amo_v, [], f"Derived({dep_s} + {amo_s})"

    return None, [], ""


def _detect_split_ratio_match(model_val: float, gt_val: float) -> float | None:
    """Return integer split factor (e.g., 2, 3, 4, 5, 10, 15, 20) if gt_val / model_val matches within 1%."""
    if abs(model_val) < 1e-6 or abs(gt_val) < 1e-6 or (model_val * gt_val) < 0:
        return None
    ratio = abs(gt_val / model_val)
    for factor in (2, 3, 4, 5, 6, 7, 8, 10, 15, 20, 25, 50):
        if abs(ratio - factor) / factor <= 0.01:
            return float(factor)
    return None


_STUB_MONTH_MAP = {
    "jan": 1, "feb": 2, "mar": 3, "apr": 4, "may": 5, "jun": 6,
    "jul": 7, "aug": 8, "sep": 9, "oct": 10, "nov": 11, "dec": 12,
}


def _parse_stub_fy_quarter(raw_header: str, fye_mmdd: str | None) -> tuple[int, int] | None:
    """Parse (fiscal_year, quarter_num 1..3) from an LTM/quarterly stub header like 'LTM Q3 FY27' or 'LTM Sep 26A'."""
    s = re.sub(r"\s+", " ", raw_header.strip())
    # Pattern 1: Q1..Q3 followed by optional FY / apostrophe + 2 or 4 digit year (e.g., "LTM Q3 FY27", "LTM Q3'26A", "LTM Q1FY27A")
    m = re.search(r"\bQ([1-3])\s*(?:FY)?\s*['’]?\s*(202\d|\d{2})\s*[AE]?\b", s, re.IGNORECASE)
    if m:
        q = int(m.group(1))
        yr_raw = m.group(2)
        yr = int(yr_raw) if len(yr_raw) == 4 else 2000 + int(yr_raw)
        return yr, q
    # Pattern 2: 1Q26 / 3Q26A / 2Q27A
    m2 = re.search(r"\b([1-3])Q\s*['’]?\s*(202\d|\d{2})\s*[AE]?\b", s, re.IGNORECASE)
    if m2:
        q = int(m2.group(1))
        yr_raw = m2.group(2)
        yr = int(yr_raw) if len(yr_raw) == 4 else 2000 + int(yr_raw)
        return yr, q
    # Pattern 3: 9M / 6M / H1 + year
    m3 = re.search(r"\b(9M|6M|H1|3M)\s*['’]?\s*(202\d|\d{2})\s*[AE]?\b", s, re.IGNORECASE)
    if m3:
        tok = m3.group(1).upper()
        q = 3 if tok == "9M" else (2 if tok in ("6M", "H1") else 1)
        yr_raw = m3.group(2)
        yr = int(yr_raw) if len(yr_raw) == 4 else 2000 + int(yr_raw)
        return yr, q
    # Pattern 4: Month + year (e.g., "LTM Sep 26A")
    m4 = re.search(
        r"\b(Jan|Feb|Mar|Apr|May|Jun|Jul|Aug|Sep|Oct|Nov|Dec)[a-z]*\s*['’]?\s*(202\d|\d{2})\s*[AE]?\b",
        s,
        re.IGNORECASE,
    )
    if m4:
        mon = _STUB_MONTH_MAP[m4.group(1)[:3].lower()]
        yr_raw = m4.group(2)
        yr = int(yr_raw) if len(yr_raw) == 4 else 2000 + int(yr_raw)
        fye_m = int(fye_mmdd[:2]) if (fye_mmdd and len(fye_mmdd) == 4 and fye_mmdd.isdigit()) else 12
        months_since_fye = (mon - fye_m) % 12
        if months_since_fye == 0:
            return None
        q = max(1, min(3, round(months_since_fye / 3.0)))
        # For Jan/Feb FYE where calendar month > fye_m, fiscal year may be yr+1 (if offset==0) or yr
        return yr, q
    return None


def _extract_10q_index(
    taxonomy_facts: dict[str, Any],
    tags: tuple[str, ...],
    currency: str,
) -> dict[tuple[int, int], tuple[date, str]]:
    """Index original 10-Q/10-Q/A filings by (fy, q_num) -> (end_date, form_description)."""
    index: dict[tuple[int, int], tuple[date, str]] = {}
    for tag in tags:
        tag_obj = taxonomy_facts.get(tag)
        if not isinstance(tag_obj, dict):
            continue
        for e in _select_units_entries(tag_obj, currency, False):
            form = str(e.get("form", "")).upper()
            if form not in QUARTERLY_FORMS:
                continue
            ed = _parse_iso(e.get("end"))
            fd = _parse_iso(e.get("filed"))
            raw_fy = e.get("fy")
            raw_fp = str(e.get("fp", "")).upper()
            if ed is None or fd is None or not isinstance(raw_fy, int):
                continue
            if raw_fp not in ("Q1", "Q2", "Q3"):
                continue
            # Only original filing window (not prior-year comparatives embedded inside later 10-Qs)
            if not (0 <= (fd - ed).days <= 95):
                continue
            q_num = int(raw_fp[1])
            key = (raw_fy, q_num)
            desc = f"{form} {raw_fp} FY{raw_fy} (end={e.get('end')}, filed={e.get('filed')})"
            if key not in index or ed > index[key][0]:
                index[key] = (ed, desc)
    return index


def _extract_10q_instant_candidates(
    taxonomy_facts: dict[str, Any],
    tags: tuple[str, ...],
    currency: str,
    unit_scale: float,
    target_end: date,
) -> list[tuple[float, str]]:
    """Extract latest-filed 10-Q instant values matching target_end (±5 days) across all candidate tags."""
    out: list[tuple[float, str]] = []
    for tag in tags:
        tag_obj = taxonomy_facts.get(tag)
        if not isinstance(tag_obj, dict):
            continue
        cands: list[tuple[str, float, str]] = []
        for e in _select_units_entries(tag_obj, currency, False):
            form = str(e.get("form", "")).upper()
            if form not in QUARTERLY_FORMS:
                continue
            ed = _parse_iso(e.get("end"))
            val = e.get("val")
            if ed is None or not isinstance(val, (int, float)) or isinstance(val, bool) or not math.isfinite(val):
                continue
            if abs((ed - target_end).days) <= 5:
                cands.append((str(e.get("filed", "")), float(val) / unit_scale, f"{tag} ({form} end={e.get('end')}, filed={e.get('filed')})"))
        if cands:
            cands.sort(key=lambda x: x[0], reverse=True)
            out.append((cands[0][1], cands[0][2]))
    return out


def _extract_10q_instant_value(
    taxonomy_facts: dict[str, Any],
    tags: tuple[str, ...],
    currency: str,
    unit_scale: float,
    target_end: date,
) -> tuple[float | None, str]:
    cands = _extract_10q_instant_candidates(taxonomy_facts, tags, currency, unit_scale, target_end)
    return cands[0] if cands else (None, "")


def _extract_10q_ytd_pair(
    taxonomy_facts: dict[str, Any],
    tags: tuple[str, ...],
    currency: str,
    unit_scale: float,
    target_end: date,
    q_num: int,
) -> tuple[float | None, float | None, str]:
    """Extract (ytd_curr, ytd_prior, source) for Q1/Q2/Q3 ending at target_end from 10-Q facts."""
    dur_lo = q_num * 90 - 30
    dur_hi = q_num * 90 + 30
    for tag in tags:
        tag_obj = taxonomy_facts.get(tag)
        if not isinstance(tag_obj, dict):
            continue
        curr_cands: list[tuple[str, float, str]] = []
        prior_cands: list[tuple[str, float, str]] = []
        for e in _select_units_entries(tag_obj, currency, False):
            form = str(e.get("form", "")).upper()
            if form not in QUARTERLY_FORMS:
                continue
            sd = _parse_iso(e.get("start"))
            ed = _parse_iso(e.get("end"))
            val = e.get("val")
            if sd is None or ed is None or not isinstance(val, (int, float)) or isinstance(val, bool) or not math.isfinite(val):
                continue
            dur = (ed - sd).days
            if not (dur_lo <= dur <= dur_hi):
                continue
            if abs((ed - target_end).days) <= 5:
                curr_cands.append((str(e.get("filed", "")), float(val) / unit_scale, f"{tag} ({form} end={e.get('end')})"))
            elif 350 <= (target_end - ed).days <= 380:
                prior_cands.append((str(e.get("filed", "")), float(val) / unit_scale, f"{tag} ({form} end={e.get('end')})"))
        if curr_cands and prior_cands:
            curr_cands.sort(key=lambda x: x[0], reverse=True)
            prior_cands.sort(key=lambda x: x[0], reverse=True)
            return curr_cands[0][1], prior_cands[0][1], f"{curr_cands[0][2]} vs {prior_cands[0][2]}"
    return None, None, ""


def _validate_ltm_stub_status(
    taxonomy_facts: dict[str, Any],
    taxonomy: str,
    model: ModelExtraction,
    currency: str,
    fye_mmdd: str | None,
    issuer_fy_offset: int,
    tolerance_pct: float,
    checks: list[CheckResult],
) -> None:
    """Validate LTM/quarterly stub columns against 10-Q XBRL (WARN if 8-K-only; numeric checks if 10-Q exists)."""
    is_stmt = model.statements.get("is")
    bs_stmt = model.statements.get("bs")
    if not is_stmt:
        return
    ltm_cols = [p for p in is_stmt.periods if p.kind == "ltm_stub"]
    if not ltm_cols:
        return

    rev_tags = XBRL_METRIC_SPECS[0][3 if taxonomy == "us-gaap" else 4]
    ni_tags = XBRL_METRIC_SPECS[6][3 if taxonomy == "us-gaap" else 4]
    assets_tags = XBRL_METRIC_SPECS[9][3 if taxonomy == "us-gaap" else 4]
    cash_tags = XBRL_METRIC_SPECS[8][3 if taxonomy == "us-gaap" else 4]
    eq_tags = XBRL_METRIC_SPECS[11][3 if taxonomy == "us-gaap" else 4]

    q_index = _extract_10q_index(taxonomy_facts, rev_tags + assets_tags, currency)
    latest_key: tuple[int, int] | None = max(q_index.keys()) if q_index else None
    latest_q_form = q_index[latest_key][1] if latest_key is not None else ""

    for p in ltm_cols:
        stub_id_tok = re.sub(r"[^A-Za-z0-9]+", "_", p.raw_header).strip("_").upper()
        if latest_key is None:
            checks.append(
                CheckResult(
                    id=f"HIST.LTM.{stub_id_tok}",
                    pillar="historical",
                    severity=Severity.WARN,
                    metric=f"LTM/Stub Period ({p.raw_header})",
                    sources={"model": f"{is_stmt.sheet}!Col{p.col_idx}", "ground_truth": "No 10-Q XBRL facts available"},
                    message=(
                        f"Stub column '{p.raw_header}' cannot be verified against XBRL 10-Q "
                        "(foreign 6-K filer or 8-K-only press release)."
                    ),
                )
            )
            continue

        parsed_stub = _parse_stub_fy_quarter(p.raw_header, fye_mmdd)
        if parsed_stub is None:
            continue
        stub_fy, stub_q = parsed_stub

        if (stub_fy, stub_q) > latest_key:
            checks.append(
                CheckResult(
                    id=f"HIST.LTM.{stub_id_tok}",
                    pillar="historical",
                    severity=Severity.WARN,
                    metric=f"LTM/Stub Period ({p.raw_header})",
                    sources={"model": f"{is_stmt.sheet}!Col{p.col_idx}", "ground_truth": latest_q_form},
                    message=(
                        f"Stub column '{p.raw_header}' (Q{stub_q} FY{stub_fy}) post-dates newest XBRL 10-Q "
                        f"({latest_q_form}); likely sourced from 8-K earnings release."
                    ),
                )
            )
            continue

        # Matching 10-Q exists in XBRL -> run numeric checks on BS instant items & LTM flow items
        q_info = q_index.get((stub_fy, stub_q))
        if q_info is None:
            continue
        q_end, q_desc = q_info
        ltm_tol = max(tolerance_pct, 0.015)

        # 1. BS instant checks (Assets, Cash, Equity) on matching BS stub column
        if bs_stmt:
            bs_stub_col = next(
                (bp for bp in bs_stmt.periods if bp.kind == "ltm_stub" and (bp.norm_label == p.norm_label or _parse_stub_fy_quarter(bp.raw_header, fye_mmdd) == (stub_fy, stub_q))),
                None,
            )
            if bs_stub_col is not None:
                for m_key, m_tags in (("total_assets", assets_tags), ("cash", cash_tags), ("total_equity", eq_tags)):
                    row = bs_stmt.rows.get(m_key)
                    if row is None or bs_stub_col.norm_label not in row.values_by_period:
                        continue
                    m_val, coord = row.values_by_period[bs_stub_col.norm_label]
                    cands_10q = _extract_10q_instant_candidates(taxonomy_facts, m_tags, currency, model.unit_scale, q_end)
                    if not cands_10q:
                        continue
                    gt_v, gt_s = cands_10q[0]
                    ok, d_abs, d_pct = _compare_numeric(m_val, gt_v, tolerance_pct=ltm_tol, abs_floor=2.5)
                    if not ok and len(cands_10q) > 1:
                        for alt_v, alt_s in cands_10q[1:]:
                            alt_ok, alt_da, alt_dp = _compare_numeric(m_val, alt_v, tolerance_pct=ltm_tol, abs_floor=2.5)
                            if alt_ok:
                                ok, d_abs, d_pct, gt_v, gt_s = alt_ok, alt_da, alt_dp, alt_v, alt_s
                                break
                    # Handle Cash + Short-Term Investments if explicitly labeled
                    if not ok and m_key == "cash" and re.search(r"short[\s-]term|marketable", row.label, re.IGNORECASE):
                        st_tags = ("ShortTermInvestments", "MarketableSecuritiesCurrent", "AvailableForSaleSecuritiesDebtSecuritiesCurrent")
                        st_v, st_s = _extract_10q_instant_value(taxonomy_facts, st_tags, currency, model.unit_scale, q_end)
                        if st_v is not None:
                            ok2, d_abs2, d_pct2 = _compare_numeric(m_val, gt_v + st_v, tolerance_pct=ltm_tol, abs_floor=2.5)
                            if ok2:
                                ok, d_abs, d_pct, gt_v, gt_s = ok2, d_abs2, d_pct2, gt_v + st_v, f"{gt_s} + {st_s}"
                    if ok:
                        sev = Severity.PASS
                    elif row.is_adjusted or bs_stmt.sheet_adjusted_basis or row.is_continuing_ops or bs_stmt.sheet_continuing_ops:
                        sev = Severity.WARN
                    else:
                        sev = Severity.WARN if (d_pct is not None and d_pct <= 0.03) else Severity.FAIL
                    checks.append(
                        CheckResult(
                            id=f"HIST.LTM.BS.{m_key.upper()}.{stub_id_tok}",
                            pillar="historical",
                            severity=sev,
                            metric=f"{m_key} ({p.raw_header} 10-Q)",
                            expected=round(gt_v, 4),
                            actual=round(m_val, 4),
                            delta_abs=d_abs,
                            delta_pct=d_pct,
                            tolerance=f"{ltm_tol * 100:.1f}% / 2.5",
                            sources={"model": coord, "ground_truth": f"{taxonomy}:{gt_s}"},
                            message=(
                                f"10-Q BS instant matches within {(d_pct or 0.0) * 100:.2f}%."
                                if sev == Severity.PASS
                                else f"10-Q BS instant '{row.label}' ({m_val:,.2f}) differs from {q_desc} ({gt_v:,.2f}) by {(d_pct or 0.0) * 100:.2f}%."
                            ),
                        )
                    )

        # 2. LTM flow checks (Revenue, Net Income = Prior_FY + YTD_Curr - YTD_Prior)
        if re.search(r"\b(?:LTM|TTM)\b", p.raw_header, re.IGNORECASE):
            for m_key, m_tags in (("revenue", rev_tags), ("net_income", ni_tags)):
                row = is_stmt.rows.get(m_key)
                if row is None or p.norm_label not in row.values_by_period:
                    continue
                m_val, coord = row.values_by_period[p.norm_label]
                prior_fy_val, _, prior_src = _resolve_metric_gt_for_fy(
                    taxonomy_facts, taxonomy, m_key, "duration", m_tags, currency,
                    model.unit_scale, stub_fy - 1, fye_mmdd,
                    row_continuing_ops=row.is_continuing_ops or is_stmt.sheet_continuing_ops,
                    issuer_fy_offset=issuer_fy_offset, allow_derived=False,
                )
                ytd_curr, ytd_prior, ytd_src = _extract_10q_ytd_pair(
                    taxonomy_facts, m_tags, currency, model.unit_scale, q_end, stub_q
                )
                if prior_fy_val is None or ytd_curr is None or ytd_prior is None:
                    continue
                ltm_gt = prior_fy_val + ytd_curr - ytd_prior
                ok, d_abs, d_pct = _compare_numeric(m_val, ltm_gt, tolerance_pct=ltm_tol, abs_floor=2.5)
                if ok:
                    sev = Severity.PASS
                elif row.is_adjusted or is_stmt.sheet_adjusted_basis or row.is_continuing_ops or is_stmt.sheet_continuing_ops:
                    sev = Severity.WARN
                else:
                    sev = Severity.WARN if (d_pct is not None and d_pct <= 0.03) else Severity.FAIL
                checks.append(
                    CheckResult(
                        id=f"HIST.LTM.IS.{m_key.upper()}.{stub_id_tok}",
                        pillar="historical",
                        severity=sev,
                        metric=f"{m_key} ({p.raw_header} LTM)",
                        expected=round(ltm_gt, 4),
                        actual=round(m_val, 4),
                        delta_abs=d_abs,
                        delta_pct=d_pct,
                        tolerance=f"{ltm_tol * 100:.1f}% / 2.5",
                        sources={"model": coord, "ground_truth": f"LTM(FY{stub_fy - 1} + YTD {ytd_src})"},
                        message=(
                            f"LTM flow matches Prior_FY + YTD_Curr - YTD_Prior within {(d_pct or 0.0) * 100:.2f}%."
                            if sev == Severity.PASS
                            else f"LTM flow '{row.label}' ({m_val:,.2f}) differs from XBRL LTM ({ltm_gt:,.2f}) by {(d_pct or 0.0) * 100:.2f}%."
                        ),
                    )
                )


def _compare_numeric(
    model_val: float,
    gt_val: float,
    *,
    tolerance_pct: float,
    abs_floor: float,
    abs_compare: bool = False,
) -> tuple[bool, float, float | None]:
    m_v = abs(model_val) if abs_compare else model_val
    g_v = abs(gt_val) if abs_compare else gt_val
    delta_abs = m_v - g_v
    delta_pct = abs(delta_abs) / abs(g_v) if abs(g_v) > 1e-9 else (0.0 if abs(delta_abs) <= abs_floor else 1.0)
    within = abs(delta_abs) <= max(tolerance_pct * abs(g_v), abs_floor)
    return within, delta_abs, delta_pct


def _validate_non_sec_historicals(
    issuer: IssuerInfo,
    artifacts: CompanyArtifacts,
    model: ModelExtraction,
    market_client: MarketClient,
    tolerance_pct: float,
    checks: list[CheckResult],
) -> None:
    """Validate non-SEC issuers against local data/audited_financials.json or yfinance annual statements."""
    # 1. Local audited_financials.json (strict 1.0% FAIL gate if supplied)
    if artifacts.audited_financials and artifacts.audited_financials.is_file():
        try:
            audited = json.loads(artifacts.audited_financials.read_text(encoding="utf-8"))
        except (OSError, json.JSONDecodeError) as exc:
            checks.append(
                CheckResult(
                    id="HIST.NONSEC.AUDITED_PARSE",
                    pillar="historical",
                    severity=Severity.WARN,
                    metric="Audited Financials JSON",
                    message=f"Could not parse {artifacts.audited_financials.name}: {exc}",
                )
            )
            return
        if isinstance(audited, dict):
            unit_scale = float(audited.get("unit_scale", 1.0))
            metrics_map = audited.get("metrics", audited)
            for stmt_key in ("is", "bs", "cf"):
                stmt = model.statements.get(stmt_key)
                if not stmt:
                    continue
                for p in stmt.periods:
                    if p.kind != "historical_fy" or p.fy_year is None:
                        continue
                    fy_key = f"FY{p.fy_year}"
                    for m_key, row in stmt.rows.items():
                        if p.norm_label not in row.values_by_period:
                            continue
                        gt_series = metrics_map.get(m_key)
                        if not isinstance(gt_series, dict):
                            continue
                        gt_raw = gt_series.get(fy_key) or gt_series.get(str(p.fy_year))
                        if gt_raw is None:
                            continue
                        m_val, coord = row.values_by_period[p.norm_label]
                        gt_val = float(gt_raw) / (1.0 if m_key == "diluted_eps" else unit_scale)
                        abs_floor = 0.02 if m_key == "diluted_eps" else 2.0
                        ok, d_abs, d_pct = _compare_numeric(
                            m_val, gt_val, tolerance_pct=tolerance_pct, abs_floor=abs_floor, abs_compare=(m_key == "capex")
                        )
                        checks.append(
                            CheckResult(
                                id=f"HIST.{stmt_key.upper()}.{m_key.upper()}.{fy_key}",
                                pillar="historical",
                                severity=Severity.PASS if ok else Severity.FAIL,
                                metric=f"{m_key} ({fy_key})",
                                expected=round(gt_val, 4),
                                actual=round(m_val, 4),
                                delta_abs=d_abs,
                                delta_pct=d_pct,
                                tolerance=f"{tolerance_pct * 100:.1f}% / {abs_floor}",
                                sources={"model": coord, "ground_truth": str(artifacts.audited_financials.name)},
                                message=(
                                    f"Matches audited financials within {(d_pct or 0.0) * 100:.2f}%."
                                    if ok
                                    else f"Deviates from audited financials by {(d_pct or 0.0) * 100:.2f}%."
                                ),
                            )
                        )
        return

    # 2. yfinance annual statement cross-check (WARN on > 2.5% variance due to vendor/adjusted-P&L quirks)
    yf_fin = market_client.get_annual_financials(issuer.yf_primary)
    if yf_fin is None:
        checks.append(
            CheckResult(
                id="HIST.NONSEC.GROUND_TRUTH",
                pillar="historical",
                severity=Severity.SKIP,
                metric="Non-SEC Historical Verification",
                sources={"ground_truth": f"yfinance:{issuer.yf_primary}"},
                message=(
                    f"Non-SEC issuer ({issuer.ticker} -> {issuer.yf_primary}): "
                    "yfinance annual financials unavailable (offline/uncached)."
                ),
            )
        )
        return

    yf_tol = max(0.025, tolerance_pct)
    compared = 0
    for m_key, stmt_key, yf_tbl_key, yf_row_names, abs_cmp in YF_METRIC_MAP:
        stmt = model.statements.get(stmt_key)
        yf_tbl = yf_fin.get(yf_tbl_key, {})
        if not stmt or not isinstance(yf_tbl, dict):
            continue
        row = stmt.rows.get(m_key)
        if row is None:
            continue

        # Map yfinance period end dates to FY years
        yf_by_fy: dict[int, tuple[str, dict[str, float]]] = {}
        for end_str, row_map in yf_tbl.items():
            ed = _parse_iso(end_str)
            if ed is None:
                continue
            yf_by_fy[ed.year] = (end_str, row_map)

        for p in stmt.periods:
            if p.kind != "historical_fy" or p.fy_year is None or p.norm_label not in row.values_by_period:
                continue
            # Also check fy_year - 1 for Mar FYEs (e.g., Keyence FY2025 ending 2025-03-20)
            yf_entry = yf_by_fy.get(p.fy_year)
            if yf_entry is None:
                continue
            end_str, row_map = yf_entry
            gt_raw = None
            matched_yf_lbl = ""
            for cand in yf_row_names:
                if cand in row_map:
                    gt_raw = row_map[cand]
                    matched_yf_lbl = cand
                    break
            if gt_raw is None:
                continue

            m_val, coord = row.values_by_period[p.norm_label]
            is_eps = m_key == "diluted_eps"
            gt_val = float(gt_raw) if is_eps else float(gt_raw) / model.unit_scale
            abs_floor = (0.5 if model.currency in ("JPY", "TWD") else 0.05) if is_eps else 2.5
            ok, d_abs, d_pct = _compare_numeric(
                m_val, gt_val, tolerance_pct=yf_tol, abs_floor=abs_floor, abs_compare=abs_cmp
            )
            compared += 1
            basis_hint = " (adjusted/continuing-ops basis noted)" if (
                row.is_adjusted or row.is_continuing_ops or stmt.sheet_adjusted_basis or stmt.sheet_continuing_ops
            ) else ""
            checks.append(
                CheckResult(
                    id=f"HIST.NONSEC.{stmt_key.upper()}.{m_key.upper()}.FY{p.fy_year}",
                    pillar="historical",
                    severity=Severity.PASS if ok else Severity.WARN,
                    metric=f"{m_key} (FY{p.fy_year})",
                    expected=round(gt_val, 4),
                    actual=round(m_val, 4),
                    delta_abs=d_abs,
                    delta_pct=d_pct,
                    tolerance=f"{yf_tol * 100:.1f}% (yfinance non-SEC)",
                    sources={"model": coord, "ground_truth": f"yfinance:{issuer.yf_primary}:{matched_yf_lbl} ({end_str})"},
                    message=(
                        f"Matches yfinance annual data within {(d_pct or 0.0) * 100:.2f}%."
                        if ok
                        else f"Differs from yfinance ({matched_yf_lbl}) by {(d_pct or 0.0) * 100:.2f}%{basis_hint}."
                    ),
                )
            )

    if compared == 0:
        checks.append(
            CheckResult(
                id="HIST.NONSEC.NO_OVERLAP",
                pillar="historical",
                severity=Severity.WARN,
                metric="Non-SEC Historical Overlap",
                sources={"ground_truth": f"yfinance:{issuer.yf_primary}"},
                message=f"No overlapping FY periods/metrics matched between model and yfinance:{issuer.yf_primary}.",
            )
        )


def run_historical_pillar(
    issuer: IssuerInfo,
    artifacts: CompanyArtifacts,
    model: ModelExtraction,
    sec_client: SecClient,
    market_client: MarketClient,
    *,
    tolerance_pct: float = 0.01,
) -> tuple[list[CheckResult], dict[str, Any]]:
    """Execute Pillar 1 historical ground-truth validation."""
    checks: list[CheckResult] = []
    meta: dict[str, Any] = {
        "taxonomy": None,
        "fiscal_year_end": issuer.default_fye_mmdd,
        "cik": None,
    }

    if not issuer.sec_filer:
        meta["taxonomy"] = "non-sec"
        _validate_non_sec_historicals(issuer, artifacts, model, market_client, tolerance_pct, checks)
        return checks, meta

    # Resolve CIK & load submissions/companyfacts
    cik, _ = sec_client.resolve_cik(
        issuer.ticker,
        local_companyfacts=artifacts.companyfacts,
        local_submissions=artifacts.submissions,
        manifest=artifacts.manifest,
    )
    meta["cik"] = cik

    submissions, _, _ = sec_client.load_submissions(
        issuer.ticker,
        local_path=artifacts.submissions,
        cik=cik,
    )
    fye_mmdd = issuer.default_fye_mmdd
    if isinstance(submissions, dict) and submissions.get("fiscalYearEnd"):
        fye_mmdd = str(submissions["fiscalYearEnd"]).zfill(4)
    meta["fiscal_year_end"] = fye_mmdd

    companyfacts, cf_src, cf_err = sec_client.load_companyfacts(
        issuer.ticker,
        local_path=artifacts.companyfacts,
        cik=cik,
    )
    if companyfacts is None:
        checks.append(
            CheckResult(
                id="HIST.SEC.UNAVAILABLE",
                pillar="historical",
                severity=Severity.SKIP if sec_client.offline else Severity.WARN,
                metric="SEC XBRL Companyfacts",
                sources={"ground_truth": cf_src},
                message=cf_err or "SEC XBRL companyfacts unavailable.",
            )
        )
        return checks, meta

    taxonomy = _detect_taxonomy(companyfacts)
    meta["taxonomy"] = taxonomy
    if taxonomy is None:
        checks.append(
            CheckResult(
                id="HIST.SEC.TAXONOMY",
                pillar="historical",
                severity=Severity.WARN,
                metric="SEC XBRL Taxonomy",
                sources={"ground_truth": cf_src},
                message="Neither us-gaap nor ifrs-full taxonomy found in companyfacts JSON.",
            )
        )
        return checks, meta

    taxonomy_facts = companyfacts["facts"][taxonomy]
    currency = model.currency or issuer.reporting_currency
    issuer_fy_offset = _detect_issuer_fy_offset(taxonomy_facts, currency, fye_mmdd)

    for metric_key, stmt_key, period_type, gaap_tags, ifrs_tags, abs_cmp in XBRL_METRIC_SPECS:
        stmt = model.statements.get(stmt_key)
        if not stmt:
            continue
        row: StatementRow | None = stmt.rows.get(metric_key)
        if row is None:
            continue

        tags = gaap_tags if taxonomy == "us-gaap" else ifrs_tags
        is_eps = metric_key == "diluted_eps"
        abs_floor = (0.5 if currency in ("JPY", "TWD") else 0.02) if is_eps else 2.0

        for p in stmt.periods:
            if p.kind != "historical_fy" or p.fy_year is None or p.norm_label not in row.values_by_period:
                continue

            m_val, coord = row.values_by_period[p.norm_label]
            gt_val, prior_vals, gt_src = _resolve_metric_gt_for_fy(
                taxonomy_facts=taxonomy_facts,
                taxonomy=taxonomy,
                metric_key=metric_key,
                period_type=period_type,
                tags=tags,
                currency=currency,
                unit_scale=model.unit_scale,
                fy_year=p.fy_year,
                fye_mmdd=fye_mmdd,
                row_continuing_ops=row.is_continuing_ops or stmt.sheet_continuing_ops,
                issuer_fy_offset=issuer_fy_offset,
            )
            if gt_val is None:
                continue

            ok, d_abs, d_pct = _compare_numeric(
                m_val, gt_val, tolerance_pct=tolerance_pct, abs_floor=abs_floor, abs_compare=abs_cmp
            )

            if ok:
                checks.append(
                    CheckResult(
                        id=f"HIST.{stmt_key.upper()}.{metric_key.upper()}.FY{p.fy_year}A",
                        pillar="historical",
                        severity=Severity.PASS,
                        metric=f"{metric_key} (FY{p.fy_year}A)",
                        expected=round(gt_val, 4),
                        actual=round(m_val, 4),
                        delta_abs=d_abs,
                        delta_pct=d_pct,
                        tolerance=f"{tolerance_pct * 100:.1f}% / {abs_floor}",
                        sources={"model": coord, "ground_truth": gt_src},
                        message=f"Matches SEC XBRL within {(d_pct or 0.0) * 100:.2f}%.",
                    )
                )
                continue

            # (a) Secondary tag in priority list (preserve actual expected/delta values!)
            alt_match: tuple[float, float, float | None, str] | None = None
            for alt_tag in tags:
                alt_val, _, alt_src = _resolve_metric_gt_for_fy(
                    taxonomy_facts, taxonomy, metric_key, period_type, (alt_tag,),
                    currency, model.unit_scale, p.fy_year, fye_mmdd,
                    issuer_fy_offset=issuer_fy_offset, allow_derived=False,
                )
                if alt_val is not None:
                    alt_ok, alt_d_abs, alt_d_pct = _compare_numeric(
                        m_val, alt_val, tolerance_pct=tolerance_pct, abs_floor=abs_floor, abs_compare=abs_cmp
                    )
                    if alt_ok:
                        alt_match = (alt_val, alt_d_abs, alt_d_pct, alt_src)
                        break

            if alt_match is not None:
                alt_val, alt_d_abs, alt_d_pct, alt_matched_src = alt_match
                checks.append(
                    CheckResult(
                        id=f"HIST.{stmt_key.upper()}.{metric_key.upper()}.FY{p.fy_year}A",
                        pillar="historical",
                        severity=Severity.PASS,
                        metric=f"{metric_key} (FY{p.fy_year}A)",
                        expected=round(alt_val, 4),
                        actual=round(m_val, 4),
                        delta_abs=alt_d_abs,
                        delta_pct=alt_d_pct,
                        tolerance=f"{tolerance_pct * 100:.1f}% / {abs_floor}",
                        sources={"model": coord, "ground_truth": alt_matched_src},
                        message=f"Matches alternate SEC XBRL tag ({alt_matched_src}) within {(alt_d_pct or 0.0) * 100:.2f}%.",
                    )
                )
                continue

            # (b) Special check for CapEx combining PP&E + Intangibles/Software when explicitly labeled
            if metric_key == "capex" and re.search(r"intangible|software|total", row.label, re.IGNORECASE):
                intang_tags = (
                    (
                        "PaymentsToAcquireIntangibleAssets",
                        "PaymentsToDevelopSoftware",
                        "CapitalizedComputerSoftwareAdditions",
                        "PaymentsToAcquireSoftware",
                    )
                    if taxonomy == "us-gaap"
                    else ("PurchaseOfIntangibleAssetsClassifiedAsInvestingActivities",)
                )
                int_val, _, int_src = _resolve_metric_gt_for_fy(
                    taxonomy_facts, taxonomy, "intang", "duration", intang_tags,
                    currency, model.unit_scale, p.fy_year, fye_mmdd,
                    issuer_fy_offset=issuer_fy_offset, allow_derived=False,
                )
                if int_val is not None:
                    comb_gt = abs(gt_val) + abs(int_val)
                    comb_ok, c_abs, c_pct = _compare_numeric(
                        m_val, comb_gt, tolerance_pct=tolerance_pct, abs_floor=abs_floor, abs_compare=True
                    )
                    if comb_ok:
                        checks.append(
                            CheckResult(
                                id=f"HIST.{stmt_key.upper()}.CAPEX.FY{p.fy_year}A",
                                pillar="historical",
                                severity=Severity.PASS,
                                metric=f"capex (PP&E + Intangibles, FY{p.fy_year}A)",
                                expected=round(comb_gt, 4),
                                actual=round(abs(m_val), 4),
                                delta_abs=c_abs,
                                delta_pct=c_pct,
                                tolerance=f"{tolerance_pct * 100:.1f}% / {abs_floor}",
                                sources={"model": coord, "ground_truth": f"{gt_src} + {int_src}"},
                                message=f"Matches PP&E + Intangibles CapEx within {(c_pct or 0.0) * 100:.2f}%.",
                            )
                        )
                        continue

            # (c) Special check for Cash + Short-Term Investments when explicitly labeled
            if metric_key == "cash" and re.search(r"short[\s-]term|marketable", row.label, re.IGNORECASE):
                st_tags = (
                    ("ShortTermInvestments", "MarketableSecuritiesCurrent", "AvailableForSaleSecuritiesDebtSecuritiesCurrent")
                    if taxonomy == "us-gaap"
                    else ("OtherCurrentFinancialAssets", "CurrentInvestments")
                )
                st_val, _, st_src = _resolve_metric_gt_for_fy(
                    taxonomy_facts, taxonomy, "st_inv", "instant", st_tags, currency, model.unit_scale, p.fy_year, fye_mmdd,
                    issuer_fy_offset=issuer_fy_offset, allow_derived=False,
                )
                if st_val is not None:
                    comb_ok, c_abs, c_pct = _compare_numeric(
                        m_val, gt_val + st_val, tolerance_pct=tolerance_pct, abs_floor=abs_floor
                    )
                    if comb_ok:
                        checks.append(
                            CheckResult(
                                id=f"HIST.{stmt_key.upper()}.CASH.FY{p.fy_year}A",
                                pillar="historical",
                                severity=Severity.PASS,
                                metric=f"cash + st_inv (FY{p.fy_year}A)",
                                expected=round(gt_val + st_val, 4),
                                actual=round(m_val, 4),
                                delta_abs=c_abs,
                                delta_pct=c_pct,
                                tolerance=f"{tolerance_pct * 100:.1f}% / {abs_floor}",
                                sources={"model": coord, "ground_truth": f"{gt_src} + {st_src}"},
                                message=f"Matches Cash + Short-Term Investments within {(c_pct or 0.0) * 100:.2f}%.",
                            )
                        )
                        continue

            # (d) Pre-split XBRL EPS check (e.g., ORLY 15-for-1 split in 2025 leaves older 10-K years pre-split in XBRL)
            split_factor = _detect_split_ratio_match(m_val, gt_val) if is_eps else None
            if split_factor is not None:
                checks.append(
                    CheckResult(
                        id=f"HIST.{stmt_key.upper()}.{metric_key.upper()}.FY{p.fy_year}A",
                        pillar="historical",
                        severity=Severity.WARN,
                        metric=f"{metric_key} (FY{p.fy_year}A)",
                        expected=round(gt_val / split_factor, 4),
                        actual=round(m_val, 4),
                        delta_abs=m_val - (gt_val / split_factor),
                        delta_pct=abs(m_val - (gt_val / split_factor)) / max(abs(gt_val / split_factor), 1e-9),
                        tolerance=f"{tolerance_pct * 100:.1f}% / {abs_floor}",
                        sources={"model": coord, "ground_truth": gt_src},
                        message=(
                            f"Model EPS ({m_val:.2f}) matches SEC XBRL ({gt_val:.2f}) after {int(split_factor)}:1 "
                            "stock-split adjustment (older 10-K XBRL facts are pre-split)."
                        ),
                    )
                )
                continue

            matched_prior = any(
                _compare_numeric(m_val, pv, tolerance_pct=tolerance_pct, abs_floor=abs_floor, abs_compare=abs_cmp)[0]
                for pv in prior_vals
            )
            has_disc_ops = _has_discontinued_ops(
                taxonomy_facts, currency, p.fy_year, fye_mmdd, issuer_fy_offset=issuer_fy_offset
            )
            # Strictly evaluate adjusted / continuing-ops basis on THIS row or THIS statement ONLY (no cross-statement propagation!)
            is_row_or_stmt_adjusted = row.is_adjusted or stmt.sheet_adjusted_basis
            is_row_or_stmt_cont_ops = row.is_continuing_ops or stmt.sheet_continuing_ops

            if matched_prior or is_row_or_stmt_adjusted or is_row_or_stmt_cont_ops:
                reasons = []
                if matched_prior:
                    reasons.append("matches earlier SEC filing prior to recast/restatement")
                if has_disc_ops and is_row_or_stmt_cont_ops:
                    reasons.append("issuer reported discontinued operations in period")
                if is_row_or_stmt_adjusted:
                    reasons.append(f"row/statement explicitly declares adjusted basis ('{row.label}')")
                elif is_row_or_stmt_cont_ops:
                    reasons.append(f"row/statement explicitly declares continuing-ops basis ('{row.label}')")
                checks.append(
                    CheckResult(
                        id=f"HIST.{stmt_key.upper()}.{metric_key.upper()}.FY{p.fy_year}A",
                        pillar="historical",
                        severity=Severity.WARN,
                        metric=f"{metric_key} (FY{p.fy_year}A)",
                        expected=round(gt_val, 4),
                        actual=round(m_val, 4),
                        delta_abs=d_abs,
                        delta_pct=d_pct,
                        tolerance=f"{tolerance_pct * 100:.1f}% / {abs_floor}",
                        sources={"model": coord, "ground_truth": gt_src},
                        message=(
                            f"Differs from latest statutory SEC XBRL by {(d_pct or 0.0) * 100:.2f}% "
                            f"(downgraded to WARN: {'; '.join(reasons)})."
                        ),
                    )
                )
            else:
                checks.append(
                    CheckResult(
                        id=f"HIST.{stmt_key.upper()}.{metric_key.upper()}.FY{p.fy_year}A",
                        pillar="historical",
                        severity=Severity.FAIL,
                        metric=f"{metric_key} (FY{p.fy_year}A)",
                        expected=round(gt_val, 4),
                        actual=round(m_val, 4),
                        delta_abs=d_abs,
                        delta_pct=d_pct,
                        tolerance=f"{tolerance_pct * 100:.1f}% / {abs_floor}",
                        sources={"model": coord, "ground_truth": gt_src},
                        message=(
                            f"Model '{row.label}' ({m_val:,.2f}) differs from SEC XBRL ({gt_val:,.2f}) "
                            f"by {(d_pct or 0.0) * 100:.2f}% (> {tolerance_pct * 100:.1f}%)."
                        ),
                    )
                )

    _validate_ltm_stub_status(
        taxonomy_facts,
        taxonomy,
        model,
        currency,
        fye_mmdd,
        issuer_fy_offset,
        tolerance_pct,
        checks,
    )
    return checks, meta

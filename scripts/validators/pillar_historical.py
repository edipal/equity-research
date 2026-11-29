"""Pillar 1: Historical Financial Ground Truth Validator (SEC XBRL US-GAAP/IFRS + Non-SEC Fallback)."""

from __future__ import annotations

import json
import math
import re
from datetime import date, datetime, timedelta
from pathlib import Path
from typing import Any

from .discovery import CompanyArtifacts
from .excel_extract import ModelExtraction, PeriodColumn, StatementRow, StatementTable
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
        (
            "NetIncomeLoss",
            "ProfitLoss",
            "IncomeLossFromContinuingOperations",
            "IncomeLossFromContinuingOperationsIncludingPortionAttributableToNoncontrollingInterest",
        ),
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
        (
            "DepreciationDepletionAndAmortization",
            "DepreciationAndAmortization",
            "DepreciationAmortizationAndAccretionNet",
            "OtherDepreciationAndAmortization",
        ),
        ("DepreciationAndAmortisationExpense", "AdjustmentsForDepreciationAndAmortisationExpense"),
        True,
    ),
]

# Strictly disjoint US-GAAP D&A component pairs (never pair overlapping total + component tags!)
DISJOINT_DA_PAIRS: tuple[tuple[str, str], ...] = (
    ("Depreciation", "AmortizationOfIntangibleAssets"),
    ("PropertyPlantAndEquipmentDepreciation", "AmortizationOfIntangibleAssets"),
    ("DepreciationNonproduction", "AmortizationOfIntangibleAssets"),
    ("Depreciation", "AmortizationOfIntangibleAssetsExcludingGoodwill"),
)

# Explicit continuing-operations XBRL tags: when present for a period, model must match them directly
EXPLICIT_CONT_OPS_TAGS: set[str] = {
    "IncomeLossFromContinuingOperations",
    "IncomeLossFromContinuingOperationsIncludingPortionAttributableToNoncontrollingInterest",
    "IncomeLossFromContinuingOperationsPerDilutedShare",
    "DilutedEarningsLossPerShareFromContinuingOperations",
    "ProfitLossFromContinuingOperations",
    "IncomeTaxExpenseContinuingOperations",
    "NetCashProvidedByUsedInOperatingActivitiesContinuingOperations",
}

# Strict bounds on SEC continuing-ops WARN downgrades (when no exact continuing-ops XBRL tag exists)
CONT_OPS_MAX_DELTA_PCT = 0.15
CONT_OPS_REVENUE_MAX_UPWARD_PCT = 0.015

ANNUAL_FORMS = {"10-K", "10-K/A", "20-F", "20-F/A", "40-F", "40-F/A"}
QUARTERLY_FORMS = {"10-Q", "10-Q/A"}

# yfinance non-SEC line mapping: (metric_key, stmt_key, yf_table_key, candidate_row_names, abs_compare)
YF_METRIC_MAP: list[tuple[str, str, str, tuple[str, ...], bool]] = [
    ("revenue", "is", "income_stmt", ("Total Revenue", "Operating Revenue"), False),
    ("gross_profit", "is", "income_stmt", ("Gross Profit",), False),
    ("operating_income", "is", "income_stmt", ("Operating Income", "Total Operating Income As Reported", "EBIT"), False),
    ("net_income", "is", "income_stmt", ("Net Income", "Net Income Common Stockholders", "Net Income Including Noncontrolling Interests"), False),
    ("diluted_eps", "is", "income_stmt", ("Diluted EPS",), False),
    ("total_assets", "bs", "balance_sheet", ("Total Assets",), False),
    ("total_liabilities", "bs", "balance_sheet", ("Total Liabilities Net Minority Interest", "Total Liabilities"), False),
    ("total_equity", "bs", "balance_sheet", ("Stockholders Equity", "Common Stock Equity", "Total Equity Gross Minority Interest"), False),
    ("cash", "bs", "balance_sheet", ("Cash And Cash Equivalents",), False),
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


DISCONTINUED_OPS_TAGS: tuple[str, ...] = (
    "IncomeLossFromDiscontinuedOperationsNetOfTax",
    "DiscontinuedOperationIncomeLossFromDiscontinuedOperationBeforeIncomeTax",
    "IncomeLossFromDiscontinuedOperationsNetOfTaxAttributableToReportingEntity",
    "ProfitLossFromDiscontinuedOperations",
)


def _has_discontinued_ops(
    taxonomy_facts: dict[str, Any],
    currency: str,
    fy_year: int,
    fye_mmdd: str | None,
    issuer_fy_offset: int = 0,
) -> bool:
    for tag in DISCONTINUED_OPS_TAGS:
        facts = _extract_annual_facts_for_tag(
            taxonomy_facts, tag, currency, "duration", False, fye_mmdd, issuer_fy_offset=issuer_fy_offset
        )
        if fy_year in facts:
            val = float(facts[fy_year][0]["val"])
            if abs(val) > 0:
                return True
    return False


def _issuer_has_discontinued_ops_evidence(
    taxonomy_facts: dict[str, Any],
    currency: str,
    min_fy_year: int | None = None,
) -> bool:
    """Return True if SEC XBRL contains non-zero discontinued-operations evidence in a 10-K/10-Q/20-F/40-F
    filing with period end_dt.year >= min_fy_year (when min_fy_year is specified)."""
    valid_forms = ANNUAL_FORMS | QUARTERLY_FORMS
    for tag in DISCONTINUED_OPS_TAGS:
        tag_obj = taxonomy_facts.get(tag)
        if not isinstance(tag_obj, dict):
            continue
        for e in _select_units_entries(tag_obj, currency, False):
            form = str(e.get("form", "")).upper()
            if form not in valid_forms:
                continue
            val = e.get("val")
            if not (
                isinstance(val, (int, float))
                and not isinstance(val, bool)
                and math.isfinite(val)
                and abs(float(val)) > 0
            ):
                continue
            if min_fy_year is not None:
                end_dt = _parse_iso(e.get("end"))
                if end_dt is None or end_dt.year < min_fy_year:
                    continue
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
        for dep_tag, amo_tag in DISJOINT_DA_PAIRS:
            dep_v, _, dep_s = _resolve_metric_gt_for_fy(
                taxonomy_facts, taxonomy, "da", "duration", (dep_tag,), currency, unit_scale, fy_year, fye_mmdd,
                issuer_fy_offset=issuer_fy_offset, allow_derived=False,
            )
            amo_v, _, amo_s = _resolve_metric_gt_for_fy(
                taxonomy_facts, taxonomy, "da", "duration", (amo_tag,), currency, unit_scale, fy_year, fye_mmdd,
                issuer_fy_offset=issuer_fy_offset, allow_derived=False,
            )
            if dep_v is not None and amo_v is not None:
                return abs(dep_v) + abs(amo_v), [], f"Derived({dep_s} + {amo_s})"

    return None, [], ""


_STATUTORY_LABEL_RE = re.compile(r"\b(?:gaap|ifrs|reported|statutory)\b", re.IGNORECASE)
_FACT_FILED_RE = re.compile(r"\bfiled\s+(\d{4}-\d{2}-\d{2})\b")
_FACT_END_RE = re.compile(r"\bend=(\d{4}-\d{2}-\d{2})\b")


def _extract_fact_dates_from_src(gt_src: str) -> tuple[date | None, date | None]:
    """Parse (filed_date, end_date) from a canonical XBRL ground-truth source string."""
    m_filed = _FACT_FILED_RE.search(gt_src)
    m_end = _FACT_END_RE.search(gt_src)
    return (_parse_iso(m_filed.group(1)) if m_filed else None), (_parse_iso(m_end.group(1)) if m_end else None)


def _compute_verified_split_factor(
    verified_splits: list[dict[str, Any]] | None,
    fact_filed_dt: date | None,
    fact_end_dt: date | None,
    cutoff_dt: date,
) -> tuple[float, list[str]]:
    """Compute cumulative stock-split factor from verified split events occurring strictly after the XBRL fact date.

    Per ASC 260, 10-K/20-F comparative EPS figures are retrospectively adjusted for splits effective on or before
    the filing date; only splits effective strictly after `fact_filed_dt` (falling back to `fact_end_dt`) remain
    unadjusted in the XBRL fact.
    """
    if not verified_splits:
        return 1.0, []
    ref_dt = fact_filed_dt or fact_end_dt
    if ref_dt is None:
        return 1.0, []

    cum_factor = 1.0
    matched_events: list[str] = []
    for ev in verified_splits:
        if not isinstance(ev, dict):
            continue
        sp_dt = _parse_iso(str(ev.get("date", "")))
        ratio_raw = ev.get("ratio")
        if sp_dt is None or not isinstance(ratio_raw, (int, float)) or isinstance(ratio_raw, bool):
            continue
        ratio = float(ratio_raw)
        if not math.isfinite(ratio) or ratio <= 0.0 or abs(ratio - 1.0) <= 1e-6:
            continue
        if ref_dt < sp_dt <= cutoff_dt:
            cum_factor *= ratio
            if ratio >= 1.0:
                r_str = f"{ratio:g}:1"
            else:
                r_str = f"1:{(1.0 / ratio):g}"
            matched_events.append(f"{sp_dt.isoformat()} ({r_str})")
    return cum_factor, matched_events


def _has_passing_statutory_sibling(
    stmt: StatementTable,
    metric_key: str,
    primary_row: StatementRow,
    period: PeriodColumn,
    *,
    gt_val: float,
    tags: tuple[str, ...],
    taxonomy_facts: dict[str, Any],
    taxonomy: str,
    period_type: str,
    currency: str,
    unit_scale: float,
    fye_mmdd: str | None,
    issuer_fy_offset: int,
    tolerance_pct: float,
    abs_floor: float,
    abs_cmp: bool,
) -> tuple[bool, str]:
    """Return (True, sibling_label) ONLY if a distinct unadjusted statutory row for the SAME metric passes XBRL."""
    candidates = stmt.all_metric_rows.get(metric_key, [])
    for cand in candidates:
        if cand.row_idx == primary_row.row_idx:
            continue
        if cand.is_adjusted:
            continue
        # If the entire sheet banner declares Adjusted basis, require the sibling row to explicitly declare GAAP/IFRS/Reported
        if stmt.sheet_adjusted_basis and not _STATUTORY_LABEL_RE.search(cand.label):
            continue
        if period.norm_label not in cand.values_by_period:
            continue
        sib_val, _ = cand.values_by_period[period.norm_label]
        if _compare_numeric(sib_val, gt_val, tolerance_pct=tolerance_pct, abs_floor=abs_floor, abs_compare=abs_cmp)[0]:
            return True, cand.label
        for alt_tag in tags:
            alt_val, _, _ = _resolve_metric_gt_for_fy(
                taxonomy_facts, taxonomy, metric_key, period_type, (alt_tag,),
                currency, unit_scale, period.fy_year or 0, fye_mmdd,
                issuer_fy_offset=issuer_fy_offset, allow_derived=False,
            )
            if alt_val is not None and _compare_numeric(
                sib_val, alt_val, tolerance_pct=tolerance_pct, abs_floor=abs_floor, abs_compare=abs_cmp
            )[0]:
                return True, cand.label
    return False, ""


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
        stub_bs_has_disc_ops = _issuer_has_discontinued_ops_evidence(
            taxonomy_facts, currency, min_fy_year=stub_fy
        )
        stub_ltm_has_disc_ops = stub_bs_has_disc_ops or _issuer_has_discontinued_ops_evidence(
            taxonomy_facts, currency, min_fy_year=stub_fy - 1
        )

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
                    elif (
                        (row.is_continuing_ops or bs_stmt.sheet_continuing_ops)
                        and stub_bs_has_disc_ops
                        and d_pct is not None
                        and d_pct <= CONT_OPS_MAX_DELTA_PCT
                    ):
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
                is_ltm_cont = row.is_continuing_ops or is_stmt.sheet_continuing_ops
                ordered_ltm_tags = list(m_tags)
                if is_ltm_cont:
                    ordered_ltm_tags = [t for t in ordered_ltm_tags if "ContinuingOperations" in t] + [
                        t for t in ordered_ltm_tags if "ContinuingOperations" not in t
                    ]
                ltm_cands: list[tuple[float, str, str]] = []
                for tag_cand in ordered_ltm_tags:
                    pfy_v, _, _ = _resolve_metric_gt_for_fy(
                        taxonomy_facts, taxonomy, m_key, "duration", (tag_cand,), currency,
                        model.unit_scale, stub_fy - 1, fye_mmdd,
                        row_continuing_ops=is_ltm_cont,
                        issuer_fy_offset=issuer_fy_offset, allow_derived=False,
                    )
                    yc_v, yp_v, y_src = _extract_10q_ytd_pair(
                        taxonomy_facts, (tag_cand,), currency, model.unit_scale, q_end, stub_q
                    )
                    if pfy_v is not None and yc_v is not None and yp_v is not None:
                        ltm_cands.append((pfy_v + yc_v - yp_v, y_src, tag_cand))
                if not ltm_cands:
                    continue
                ltm_gt, ytd_src, matched_tag = ltm_cands[0]
                ok, d_abs, d_pct = _compare_numeric(m_val, ltm_gt, tolerance_pct=ltm_tol, abs_floor=2.5)
                if not ok and len(ltm_cands) > 1:
                    for alt_gt, alt_src, alt_tag in ltm_cands[1:]:
                        a_ok, a_da, a_dp = _compare_numeric(m_val, alt_gt, tolerance_pct=ltm_tol, abs_floor=2.5)
                        if a_ok:
                            ok, d_abs, d_pct, ltm_gt, ytd_src, matched_tag = (
                                a_ok, a_da, a_dp, alt_gt, alt_src, alt_tag
                            )
                            break
                ltm_used_cont_tag = matched_tag in EXPLICIT_CONT_OPS_TAGS
                ltm_upward_rev = (
                    m_key == "revenue"
                    and ltm_gt > 0
                    and m_val > ltm_gt * (1.0 + CONT_OPS_REVENUE_MAX_UPWARD_PCT)
                )
                ltm_exceeds_cap = (d_pct is None) or (d_pct > CONT_OPS_MAX_DELTA_PCT)
                if ok:
                    sev = Severity.PASS
                elif (
                    is_ltm_cont
                    and stub_ltm_has_disc_ops
                    and not ltm_used_cont_tag
                    and not ltm_upward_rev
                    and not ltm_exceeds_cap
                ):
                    sev = Severity.WARN
                else:
                    sev = Severity.WARN if (d_pct is not None and d_pct <= 0.03) else Severity.FAIL
                ltm_denial = ""
                if sev == Severity.FAIL and is_ltm_cont:
                    notes = []
                    if ltm_used_cont_tag:
                        notes.append("continuing-ops XBRL tag exists for LTM")
                    if ltm_upward_rev:
                        notes.append("continuing-ops revenue cannot exceed statutory revenue by > 1.5%")
                    if ltm_exceeds_cap:
                        notes.append(f"exceeds {CONT_OPS_MAX_DELTA_PCT * 100:.0f}% continuing-ops cap")
                    if notes:
                        ltm_denial = f" [{'; '.join(notes)}]"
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
                            else f"LTM flow '{row.label}' ({m_val:,.2f}) differs from XBRL LTM ({ltm_gt:,.2f}) by {(d_pct or 0.0) * 100:.2f}%{ltm_denial}."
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


_ST_TIME_DEPOSIT_RE = re.compile(r"^(?:short[\s-]term\s+)?time\s+deposits?\b", re.IGNORECASE)
_NONSEC_NET_REV_RE = re.compile(r"\bnet\s+revenue\b", re.IGNORECASE)


def _yf_has_discontinued_ops(yf_fin: dict[str, Any]) -> bool:
    """Return True if yfinance income_stmt contains non-zero Net Income Discontinuous Operations."""
    inc = yf_fin.get("income_stmt")
    if not isinstance(inc, dict):
        return False
    for row_map in inc.values():
        if not isinstance(row_map, dict):
            continue
        disc = row_map.get("Net Income Discontinuous Operations")
        if isinstance(disc, (int, float)) and not isinstance(disc, bool) and math.isfinite(disc) and abs(float(disc)) > 0:
            return True
    return False


def _has_nonsec_ifrs_reconciliation_row(
    stmt: StatementTable,
    m_key: str,
    primary_row: StatementRow,
    period: PeriodColumn,
    gt_cands: list[tuple[str, float]],
    *,
    yf_tol: float,
    abs_floor: float,
    abs_cmp: bool,
) -> tuple[bool, str]:
    """Return (True, label) if a distinct statutory/IFRS reconciliation line on the same statement matches yfinance."""
    # 1. Check sibling rows already matched to the same canonical metric
    for cand in stmt.all_metric_rows.get(m_key, []):
        if cand.row_idx == primary_row.row_idx or cand.is_adjusted:
            continue
        if period.norm_label not in cand.values_by_period:
            continue
        sib_v = cand.values_by_period[period.norm_label][0]
        for _, g_v in gt_cands:
            if _compare_numeric(sib_v, g_v, tolerance_pct=yf_tol, abs_floor=abs_floor, abs_compare=abs_cmp)[0]:
                return True, cand.label

    # 2. For Net Revenue vs IFRS Gross Revenue (e.g., Adyen 'Non-Interest Revenue (IFRS)' vs 'NET REVENUE'),
    # check explicit IFRS/Gross revenue lines on the same statement.
    if m_key == "revenue":
        for r_idx, raw_lbl, vals in stmt.all_rows_by_label:
            if r_idx == primary_row.row_idx or period.norm_label not in vals:
                continue
            if re.search(r"(?:%|\bmargin\b|\bgrowth\b|\bcost\s+of\b)", raw_lbl, re.IGNORECASE):
                continue
            if re.search(r"\brevenue\b", raw_lbl, re.IGNORECASE) and re.search(
                r"\b(?:ifrs|gaap|gross|non[\s-]interest|statutory|reported)\b", raw_lbl, re.IGNORECASE
            ):
                sib_v = vals[period.norm_label][0]
                for _, g_v in gt_cands:
                    if _compare_numeric(sib_v, g_v, tolerance_pct=yf_tol, abs_floor=abs_floor, abs_compare=abs_cmp)[0]:
                        return True, raw_lbl
    return False, ""


def _parse_audited_financials(path: Path) -> tuple[dict[str, Any] | None, float, bool, str | None]:
    """Parse data/audited_financials.json -> (metrics_map, unit_scale, has_sources, error_msg)."""
    try:
        audited = json.loads(path.read_text(encoding="utf-8"))
    except (OSError, json.JSONDecodeError) as exc:
        return None, 1.0, False, str(exc)
    if not isinstance(audited, dict):
        return None, 1.0, False, "Expected JSON object at root."
    unit_scale = float(audited.get("unit_scale", 1.0))
    metrics_map = audited.get("metrics", audited)
    if not isinstance(metrics_map, dict):
        return None, unit_scale, False, "Missing or invalid 'metrics' object."
    raw_sources = audited.get("sources")
    if isinstance(raw_sources, list):
        has_sources = any(isinstance(s, str) and bool(s.strip()) for s in raw_sources)
    elif isinstance(raw_sources, str):
        has_sources = bool(raw_sources.strip())
    else:
        has_sources = False
    return metrics_map, unit_scale, has_sources, None


def _lookup_audited_value(
    metrics_map: dict[str, Any],
    unit_scale: float,
    m_key: str,
    fy_year: int,
) -> float | None:
    gt_series = metrics_map.get(m_key)
    if not isinstance(gt_series, dict):
        return None
    gt_raw = gt_series.get(f"FY{fy_year}")
    if gt_raw is None:
        gt_raw = gt_series.get(str(fy_year))
    if gt_raw is None or isinstance(gt_raw, bool) or not isinstance(gt_raw, (int, float)):
        return None
    fval = float(gt_raw)
    if not math.isfinite(fval):
        return None
    return fval / (1.0 if m_key == "diluted_eps" else unit_scale)


def _detect_potential_split_ratio(gt_val: float, m_val: float) -> int | None:
    """Return integer N in [2, 50] if gt_val/m_val (or inverse) is within 1.5% of N with matching sign."""
    if abs(gt_val) < 1e-6 or abs(m_val) < 1e-6:
        return None
    if (gt_val > 0) != (m_val > 0):
        return None
    ratio = max(abs(gt_val), abs(m_val)) / min(abs(gt_val), abs(m_val))
    nearest = round(ratio)
    if 2 <= nearest <= 50 and abs(ratio - nearest) / nearest <= 0.015:
        return int(nearest)
    return None


def _find_latest_actual_fy(model: ModelExtraction) -> int | None:
    """Identify the most recent audited annual actual fiscal year across IS/BS/CF (excluding LTM/quarterly stubs)."""
    years: list[int] = []
    for stmt_key in ("is", "bs", "cf"):
        stmt = model.statements.get(stmt_key)
        if not stmt:
            continue
        for p in stmt.periods:
            if p.kind == "historical_fy" and p.fy_year is not None:
                if any(p.norm_label in row.values_by_period for row in stmt.rows.values()):
                    years.append(p.fy_year)
    return max(years) if years else None


def _count_decisive_checks_for_fy(checks: list[CheckResult], fy_year: int) -> int:
    """Count decisive historical checks (PASS/WARN/FAIL) emitted for annual period FY<fy_year>."""
    pat = re.compile(rf"\.FY{fy_year}A?$")
    return sum(
        1
        for c in checks
        if c.pillar == "historical"
        and c.severity in (Severity.PASS, Severity.WARN, Severity.FAIL)
        and pat.search(c.id)
    )


def _run_yfinance_annual_checks(
    issuer: IssuerInfo,
    model: ModelExtraction,
    market_client: MarketClient,
    tolerance_pct: float,
    checks: list[CheckResult],
    *,
    target_fy_years: set[int] | None = None,
    id_prefix: str = "HIST.NONSEC",
    source_suffix: str = "",
    audited_metrics: dict[str, Any] | None = None,
    audited_unit_scale: float = 1.0,
    audited_has_sources: bool = False,
    audited_name: str = "",
    checked_cells: set[tuple[str, str, int]] | None = None,
) -> int:
    """Run independent yfinance annual statement checks (<=2.5% PASS / 2.5-10% WARN / >10% FAIL).

    Returns the number of decisive checks emitted, or -1 if yfinance annual financials are unavailable.
    """
    yf_fin = market_client.get_annual_financials(issuer.yf_primary)
    if yf_fin is None:
        return -1

    yf_tol = max(0.025, tolerance_pct)
    yf_fail_cap = 0.10
    yf_has_disc_ops = _yf_has_discontinued_ops(yf_fin)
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

        # Build dynamic candidate list for this row
        row_cands = list(yf_row_names)
        if m_key == "cash" and re.search(r"short[\s-]term|marketable", row.label, re.IGNORECASE):
            row_cands.append("Cash Cash Equivalents And Short Term Investments")
        if m_key == "net_income" and (row.is_continuing_ops or stmt.sheet_continuing_ops) and yf_has_disc_ops:
            row_cands = [
                "Net Income From Continuing Operation Net Minority Interest",
                "Net Income Continuous Operations",
            ] + row_cands

        # Optional J-GAAP / split-deposit row for Cash + Short-Term Time Deposits check (e.g. Keyence)
        st_deposit_row_vals: dict[str, tuple[float, str]] | None = None
        if m_key == "cash":
            for r_idx, raw_lbl, vals in stmt.all_rows_by_label:
                if r_idx != row.row_idx and _ST_TIME_DEPOSIT_RE.search(raw_lbl):
                    st_deposit_row_vals = vals
                    break

        for p in stmt.periods:
            if p.kind != "historical_fy" or p.fy_year is None or p.norm_label not in row.values_by_period:
                continue
            if target_fy_years is not None and p.fy_year not in target_fy_years:
                continue
            yf_entry = yf_by_fy.get(p.fy_year)
            if yf_entry is None:
                continue
            end_str, row_map = yf_entry

            is_eps = m_key == "diluted_eps"
            gt_cands: list[tuple[str, float]] = []
            for cand in row_cands:
                if cand in row_map:
                    raw_v = float(row_map[cand])
                    gt_cands.append((cand, raw_v if is_eps else raw_v / model.unit_scale))
            if not gt_cands:
                continue

            m_val, coord = row.values_by_period[p.norm_label]
            abs_floor = (0.5 if model.currency in ("JPY", "TWD") else 0.05) if is_eps else 2.5

            # Evaluate primary candidate first, then alternate yfinance concepts (keeping best match if passing)
            matched_yf_lbl, gt_val = gt_cands[0]
            ok, d_abs, d_pct = _compare_numeric(
                m_val, gt_val, tolerance_pct=yf_tol, abs_floor=abs_floor, abs_compare=abs_cmp
            )
            if not ok and len(gt_cands) > 1:
                best_alt = None
                best_dp = d_pct if d_pct is not None else 1.0
                for alt_lbl, alt_v in gt_cands[1:]:
                    a_ok, a_da, a_dp = _compare_numeric(
                        m_val, alt_v, tolerance_pct=yf_tol, abs_floor=abs_floor, abs_compare=abs_cmp
                    )
                    if a_ok:
                        matched_yf_lbl, gt_val, ok, d_abs, d_pct = alt_lbl, alt_v, a_ok, a_da, a_dp
                        best_alt = None
                        break
                    cand_dp = a_dp if a_dp is not None else 1.0
                    if cand_dp < best_dp:
                        best_dp = cand_dp
                        best_alt = (alt_lbl, alt_v, a_ok, a_da, a_dp)
                if not ok and best_alt is not None:
                    matched_yf_lbl, gt_val, ok, d_abs, d_pct = best_alt

            # J-GAAP Cash + Short-Term Time Deposits check against yfinance Cash And Cash Equivalents
            cash_dep_note = ""
            if not ok and m_key == "cash" and st_deposit_row_vals and p.norm_label in st_deposit_row_vals:
                dep_v = st_deposit_row_vals[p.norm_label][0]
                c_ok, c_da, c_dp = _compare_numeric(
                    m_val + dep_v, gt_val, tolerance_pct=yf_tol, abs_floor=abs_floor, abs_compare=False
                )
                if c_ok:
                    ok, d_abs, d_pct = c_ok, c_da, c_dp
                    m_val = m_val + dep_v
                    cash_dep_note = " (Cash + Short-Term Time Deposits)"

            compared += 1
            if checked_cells is not None:
                checked_cells.add((stmt_key, m_key, p.fy_year))

            if ok:
                sev = Severity.PASS
                detail_suffix = ""
            elif d_pct is not None and d_pct <= yf_fail_cap:
                sev = Severity.WARN
                detail_suffix = " (within 2.5%–10.0% non-SEC vendor taxonomy buffer)"
            else:
                # > 10.0% variance: HARD FAIL on Balance Sheet & Cash Flow ALWAYS!
                # On Income Statement ONLY, allow downgrade to WARN if explicit adjusted/net-revenue/continuing-ops basis
                # AND backed by either an explicit passing IFRS reconciliation row OR verified yfinance discontinued ops.
                sev = Severity.FAIL
                detail_suffix = " (> 10.0% non-SEC hard failure gate)"
                if stmt_key == "is":
                    is_adj = row.is_adjusted or stmt.sheet_adjusted_basis
                    is_cont = row.is_continuing_ops or stmt.sheet_continuing_ops
                    is_net_rev = (m_key == "revenue") and bool(_NONSEC_NET_REV_RE.search(row.label))
                    upward_nonsec_rev = (
                        m_key == "revenue"
                        and gt_val > 0
                        and m_val > gt_val * (1.0 + CONT_OPS_REVENUE_MAX_UPWARD_PCT)
                    )
                    if is_adj or is_cont or is_net_rev:
                        has_recon, recon_lbl = _has_nonsec_ifrs_reconciliation_row(
                            stmt, m_key, row, p, gt_cands, yf_tol=yf_tol, abs_floor=abs_floor, abs_cmp=abs_cmp
                        )
                        if has_recon:
                            sev = Severity.WARN
                            detail_suffix = (
                                f" (downgraded to WARN: adjusted/net-revenue basis with passing IFRS reconciliation row '{recon_lbl}')"
                            )
                        elif is_cont and yf_has_disc_ops and not upward_nonsec_rev:
                            # Non-SEC continuing-ops EPS (e.g., NSKFF ~47%) is not capped by CONT_OPS_MAX_DELTA_PCT
                            # because yfinance provides `Net Income From Continuing Operation` for Net Income but lacks
                            # a continuing-ops Diluted EPS row (forcing comparison against total consolidated EPS).
                            sev = Severity.WARN
                            detail_suffix = (
                                " (downgraded to WARN: continuing-ops basis confirmed by yfinance discontinued operations)"
                            )

            sources: dict[str, Any] = {
                "model": coord,
                "ground_truth": f"yfinance:{issuer.yf_primary}:{matched_yf_lbl} ({end_str}){source_suffix}",
            }
            msg = (
                f"Matches yfinance annual data ({matched_yf_lbl}){cash_dep_note} within {(d_pct or 0.0) * 100:.2f}%."
                if ok
                else f"Differs from yfinance ({matched_yf_lbl}) by {(d_pct or 0.0) * 100:.2f}%{detail_suffix}."
            )

            # Item A: Cross-check optional data/audited_financials.json WITHOUT bypassing yfinance!
            if audited_metrics is not None:
                aud_val = _lookup_audited_value(audited_metrics, audited_unit_scale, m_key, p.fy_year)
                if aud_val is not None:
                    aud_floor = 0.02 if is_eps else 2.0
                    aud_ok, aud_da, aud_dp = _compare_numeric(
                        m_val, aud_val, tolerance_pct=tolerance_pct, abs_floor=aud_floor, abs_compare=abs_cmp
                    )
                    sources["audited_financials"] = audited_name or "audited_financials.json"
                    if not aud_ok:
                        # Contradicting local audited_financials.json (>1.0%) ALWAYS emits FAIL
                        sev = Severity.FAIL
                        gt_val = aud_val
                        d_abs, d_pct = aud_da, aud_dp
                        msg = (
                            f"Model ({m_val:,.2f}) contradicts local {audited_name or 'audited_financials.json'} "
                            f"({aud_val:,.2f}) by {(aud_dp or 0.0) * 100:.2f}% (> {tolerance_pct * 100:.1f}%)."
                        )
                    elif sev == Severity.FAIL:
                        # >10% yfinance FAIL where model matches audited_financials.json within 1.0%:
                        if stmt_key in ("bs", "cf"):
                            # NEVER allow self-attested audited_financials.json (or unparsed files in data/)
                            # to downgrade Balance Sheet / Cash Flow >10% yfinance FAIL!
                            msg = (
                                f"Differs from yfinance ({matched_yf_lbl}={gt_val:,.2f}) by {(d_pct or 0.0) * 100:.2f}% "
                                "(> 10.0% hard gate; self-attested audited_financials.json cannot override "
                                "Balance Sheet / Cash Flow FAIL)."
                            )
                        elif stmt_key == "is" and m_key in ("diluted_eps", "net_income", "revenue", "operating_income"):
                            if audited_has_sources:
                                # Downgrade to transparent WARN (NEVER PASS!)
                                sev = Severity.WARN
                                msg = (
                                    f"Self-attested audited_financials.json matches model ({m_val:,.2f} vs audited {aud_val:,.2f}), "
                                    f"overriding yfinance vendor value ({matched_yf_lbl}={gt_val:,.2f}, delta {(d_pct or 0.0) * 100:.2f}%); "
                                    "independent primary filing verification required."
                                )
                            else:
                                msg = (
                                    f"Differs from yfinance ({matched_yf_lbl}={gt_val:,.2f}) by {(d_pct or 0.0) * 100:.2f}% "
                                    "(audited_financials.json lacks source citations and cannot override >10% yfinance FAIL)."
                                )

            checks.append(
                CheckResult(
                    id=f"{id_prefix}.{stmt_key.upper()}.{m_key.upper()}.FY{p.fy_year}",
                    pillar="historical",
                    severity=sev,
                    metric=f"{m_key}{cash_dep_note} (FY{p.fy_year})",
                    expected=round(gt_val, 4),
                    actual=round(m_val, 4),
                    delta_abs=d_abs,
                    delta_pct=d_pct,
                    tolerance=f"<={yf_tol * 100:.1f}% PASS / <={yf_fail_cap * 100:.1f}% WARN / >{yf_fail_cap * 100:.1f}% FAIL",
                    sources=sources,
                    message=msg,
                )
            )

    return compared


def _validate_non_sec_historicals(
    issuer: IssuerInfo,
    artifacts: CompanyArtifacts,
    model: ModelExtraction,
    market_client: MarketClient,
    tolerance_pct: float,
    checks: list[CheckResult],
    unverified_reasons: list[str],
) -> None:
    """Validate non-SEC issuers independently against yfinance, cross-checking optional audited_financials.json."""
    audited_metrics: dict[str, Any] | None = None
    audited_unit_scale = 1.0
    audited_has_sources = False
    audited_name = ""

    if artifacts.audited_financials and artifacts.audited_financials.is_file():
        audited_name = artifacts.audited_financials.name
        audited_metrics, audited_unit_scale, audited_has_sources, parse_err = _parse_audited_financials(
            artifacts.audited_financials
        )
        if parse_err is not None:
            checks.append(
                CheckResult(
                    id="HIST.NONSEC.AUDITED_PARSE",
                    pillar="historical",
                    severity=Severity.WARN,
                    metric="Audited Financials JSON",
                    message=f"Could not parse {audited_name}: {parse_err}",
                )
            )

    # 1. ALWAYS run independent yfinance cross-check (NEVER skip when audited_financials.json exists!)
    checked_cells: set[tuple[str, str, int]] = set()
    compared = _run_yfinance_annual_checks(
        issuer=issuer,
        model=model,
        market_client=market_client,
        tolerance_pct=tolerance_pct,
        checks=checks,
        id_prefix="HIST.NONSEC",
        audited_metrics=audited_metrics,
        audited_unit_scale=audited_unit_scale,
        audited_has_sources=audited_has_sources,
        audited_name=audited_name,
        checked_cells=checked_cells,
    )

    # 2. Check any modeled cells in audited_financials.json not already compared against yfinance:
    #    - Always emit FAIL if model contradicts audited_financials.json (>1.0%).
    #    - NEVER mint offline PASS from self-attested JSON or unparsed files in data/.
    if audited_metrics is not None:
        for stmt_key in ("is", "bs", "cf"):
            stmt = model.statements.get(stmt_key)
            if not stmt:
                continue
            for p in stmt.periods:
                if p.kind != "historical_fy" or p.fy_year is None:
                    continue
                fy_key = f"FY{p.fy_year}"
                for m_key, row in stmt.rows.items():
                    if (stmt_key, m_key, p.fy_year) in checked_cells:
                        continue
                    if p.norm_label not in row.values_by_period:
                        continue
                    aud_val = _lookup_audited_value(audited_metrics, audited_unit_scale, m_key, p.fy_year)
                    if aud_val is None:
                        continue
                    m_val, coord = row.values_by_period[p.norm_label]
                    abs_floor = 0.02 if m_key == "diluted_eps" else 2.0
                    aud_ok, aud_da, aud_dp = _compare_numeric(
                        m_val, aud_val, tolerance_pct=tolerance_pct, abs_floor=abs_floor, abs_compare=(m_key == "capex")
                    )
                    if not aud_ok:
                        checks.append(
                            CheckResult(
                                id=f"HIST.NONSEC.AUDITED.{stmt_key.upper()}.{m_key.upper()}.{fy_key}",
                                pillar="historical",
                                severity=Severity.FAIL,
                                metric=f"{m_key} ({fy_key})",
                                expected=round(aud_val, 4),
                                actual=round(m_val, 4),
                                delta_abs=aud_da,
                                delta_pct=aud_dp,
                                tolerance=f"{tolerance_pct * 100:.1f}% / {abs_floor}",
                                sources={"model": coord, "ground_truth": audited_name},
                                message=(
                                    f"Model ({m_val:,.2f}) contradicts local {audited_name} "
                                    f"({aud_val:,.2f}) by {(aud_dp or 0.0) * 100:.2f}% (> {tolerance_pct * 100:.1f}%)."
                                ),
                            )
                        )

    if compared <= 0:
        if audited_metrics is not None:
            reason = (
                f"non-SEC issuer ({issuer.ticker}) relies solely on self-attested {audited_name} "
                "with yfinance unavailable (offline/uncached)"
            )
            if reason not in unverified_reasons:
                unverified_reasons.append(reason)
            msg = (
                f"Non-SEC issuer ({issuer.ticker} -> {issuer.yf_primary}): yfinance unavailable and "
                f"{audited_name} is self-attested; cannot emit offline PASS."
            )
        elif compared < 0:
            msg = (
                f"Non-SEC issuer ({issuer.ticker} -> {issuer.yf_primary}): "
                "yfinance annual financials unavailable (offline/uncached)."
            )
        else:
            msg = f"No overlapping FY periods/metrics matched between model and yfinance:{issuer.yf_primary}."
        checks.append(
            CheckResult(
                id="HIST.NONSEC.GROUND_TRUTH_MISSING",
                pillar="historical",
                severity=Severity.SKIP,
                metric="Non-SEC Historical Verification",
                sources={"ground_truth": f"yfinance:{issuer.yf_primary}"},
                message=msg,
            )
        )
        return

    # Item C: Ensure latest audited actual fiscal year has at least one decisive check
    latest_actual_fy = _find_latest_actual_fy(model)
    if latest_actual_fy is not None and _count_decisive_checks_for_fy(checks, latest_actual_fy) == 0:
        reason = f"latest actual fiscal year (FY{latest_actual_fy}) has 0 decisive historical checks"
        if reason not in unverified_reasons:
            unverified_reasons.append(reason)
        checks.append(
            CheckResult(
                id="HIST.LATEST_FY_UNVERIFIED",
                pillar="historical",
                severity=Severity.SKIP,
                metric=f"Latest Actual FY Verification (FY{latest_actual_fy})",
                sources={"ground_truth": f"yfinance:{issuer.yf_primary}"},
                message=f"Latest audited actual fiscal year (FY{latest_actual_fy}) has 0 decisive historical checks.",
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
    verified_splits: list[dict[str, Any]] | None = None,
    splits_available: bool | None = None,
) -> tuple[list[CheckResult], dict[str, Any]]:
    """Execute Pillar 1 historical ground-truth validation."""
    checks: list[CheckResult] = []
    unverified_reasons: list[str] = []
    meta: dict[str, Any] = {
        "taxonomy": None,
        "fiscal_year_end": issuer.default_fye_mmdd,
        "cik": None,
        "unverified_reasons": unverified_reasons,
    }

    if not issuer.sec_filer:
        meta["taxonomy"] = "non-sec"
        _validate_non_sec_historicals(
            issuer, artifacts, model, market_client, tolerance_pct, checks, unverified_reasons
        )
        return checks, meta

    # Resolve CIK & load submissions/companyfacts (NEVER from manifest!; honor pinned issuer.cik)
    cik, _ = sec_client.resolve_cik(
        issuer.ticker,
        local_companyfacts=artifacts.companyfacts,
        local_submissions=artifacts.submissions,
        preferred_cik=issuer.cik,
    )
    meta["cik"] = cik

    submissions, _, _ = sec_client.load_submissions(
        issuer.ticker,
        local_path=artifacts.submissions,
        local_paths=artifacts.submissions_all or None,
        cik=cik,
    )
    fye_mmdd = issuer.default_fye_mmdd
    if isinstance(submissions, dict) and submissions.get("fiscalYearEnd"):
        fye_mmdd = str(submissions["fiscalYearEnd"]).zfill(4)
    meta["fiscal_year_end"] = fye_mmdd

    companyfacts, cf_src, cf_err = sec_client.load_companyfacts(
        issuer.ticker,
        local_path=artifacts.companyfacts,
        local_paths=artifacts.companyfacts_all or None,
        cik=cik,
    )
    if companyfacts is None:
        checks.append(
            CheckResult(
                id="HIST.SEC.GROUND_TRUTH_MISSING",
                pillar="historical",
                severity=Severity.SKIP,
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
                id="HIST.SEC.GROUND_TRUTH_MISSING",
                pillar="historical",
                severity=Severity.SKIP,
                metric="SEC XBRL Taxonomy",
                sources={"ground_truth": cf_src},
                message="Neither us-gaap nor ifrs-full taxonomy found in companyfacts JSON.",
            )
        )
        return checks, meta

    taxonomy_facts = companyfacts["facts"][taxonomy]
    currency = model.currency or issuer.reporting_currency
    issuer_fy_offset = _detect_issuer_fy_offset(taxonomy_facts, currency, fye_mmdd)
    disc_ops_by_min_fy: dict[int, bool] = {}

    # Lazy-loaded verified split events for EPS split reconciliation (only fetched if an EPS mismatch occurs)
    splits_loaded = verified_splits is not None
    splits_cache: list[dict[str, Any]] | None = verified_splits
    val_dt_parsed = _parse_iso(model.valuation_date)
    split_cutoff_dt = (val_dt_parsed + timedelta(days=30)) if val_dt_parsed else (date.today() + timedelta(days=30))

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
        missing_fy_labels: list[str] = []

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
                missing_fy_labels.append(f"FY{p.fy_year}A")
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

            # (a2) Strictly disjoint D&A component sum fallback (e.g., MSCI Depreciation + AmortizationOfIntangibleAssets)
            if metric_key == "da" and taxonomy == "us-gaap":
                da_comp_match: tuple[float, float, float | None, str] | None = None
                for dep_tag, amo_tag in DISJOINT_DA_PAIRS:
                    dep_v, _, dep_s = _resolve_metric_gt_for_fy(
                        taxonomy_facts, taxonomy, "da", "duration", (dep_tag,),
                        currency, model.unit_scale, p.fy_year, fye_mmdd,
                        issuer_fy_offset=issuer_fy_offset, allow_derived=False,
                    )
                    amo_v, _, amo_s = _resolve_metric_gt_for_fy(
                        taxonomy_facts, taxonomy, "da", "duration", (amo_tag,),
                        currency, model.unit_scale, p.fy_year, fye_mmdd,
                        issuer_fy_offset=issuer_fy_offset, allow_derived=False,
                    )
                    if dep_v is not None and amo_v is not None:
                        comb_da = abs(dep_v) + abs(amo_v)
                        c_ok, c_da, c_dp = _compare_numeric(
                            m_val, comb_da, tolerance_pct=tolerance_pct, abs_floor=abs_floor, abs_compare=True
                        )
                        if c_ok:
                            da_comp_match = (comb_da, c_da, c_dp, f"Derived({dep_s} + {amo_s})")
                            break
                if da_comp_match is not None:
                    comb_da, c_da, c_dp, comb_src = da_comp_match
                    checks.append(
                        CheckResult(
                            id=f"HIST.{stmt_key.upper()}.DA.FY{p.fy_year}A",
                            pillar="historical",
                            severity=Severity.PASS,
                            metric=f"da (FY{p.fy_year}A)",
                            expected=round(comb_da, 4),
                            actual=round(abs(m_val), 4),
                            delta_abs=c_da,
                            delta_pct=c_dp,
                            tolerance=f"{tolerance_pct * 100:.1f}% / {abs_floor}",
                            sources={"model": coord, "ground_truth": comb_src},
                            message=f"Matches composite SEC XBRL D&A ({comb_src}) within {(c_dp or 0.0) * 100:.2f}%.",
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

            # (d) Verified stock-split EPS check (Item D: offline potential split -> SKIP + UNVERIFIED; online unverified -> FAIL)
            if is_eps:
                if not splits_loaded:
                    splits_cache = market_client.get_splits(issuer.yf_primary)
                    splits_loaded = True
                has_split_history = splits_available if splits_available is not None else (splits_cache is not None)
                if has_split_history:
                    fact_filed_dt, fact_end_dt = _extract_fact_dates_from_src(gt_src)
                    cum_split, split_events = _compute_verified_split_factor(
                        splits_cache, fact_filed_dt, fact_end_dt, split_cutoff_dt
                    )
                    if split_events and abs(cum_split - 1.0) > 1e-6:
                        adj_expected = gt_val / cum_split
                        sp_tol = max(tolerance_pct, 0.015)
                        sp_floor = max(abs_floor, 0.03)
                        sp_ok, sp_da, sp_dp = _compare_numeric(
                            m_val, adj_expected, tolerance_pct=sp_tol, abs_floor=sp_floor, abs_compare=False
                        )
                        if sp_ok:
                            events_str = ", ".join(split_events)
                            checks.append(
                                CheckResult(
                                    id=f"HIST.{stmt_key.upper()}.{metric_key.upper()}.FY{p.fy_year}A",
                                    pillar="historical",
                                    severity=Severity.WARN,
                                    metric=f"{metric_key} (FY{p.fy_year}A)",
                                    expected=round(adj_expected, 4),
                                    actual=round(m_val, 4),
                                    delta_abs=sp_da,
                                    delta_pct=sp_dp,
                                    tolerance=f"{sp_tol * 100:.1f}% / {sp_floor}",
                                    sources={
                                        "model": coord,
                                        "ground_truth": f"{gt_src}; verified splits: {events_str}",
                                    },
                                    message=(
                                        f"Model EPS ({m_val:.2f}) matches SEC XBRL ({gt_val:.2f}) after verified "
                                        f"{cum_split:g}x stock-split adjustment ({events_str})."
                                    ),
                                )
                            )
                            continue
                else:
                    pot_ratio = _detect_potential_split_ratio(gt_val, m_val)
                    if pot_ratio is not None:
                        sp_reason = "historical diluted EPS requires stock-split verification unavailable offline"
                        if sp_reason not in unverified_reasons:
                            unverified_reasons.append(sp_reason)
                        checks.append(
                            CheckResult(
                                id=f"HIST.{stmt_key.upper()}.{metric_key.upper()}.FY{p.fy_year}A",
                                pillar="historical",
                                severity=Severity.SKIP,
                                metric=f"{metric_key} (FY{p.fy_year}A)",
                                expected=round(gt_val, 4),
                                actual=round(m_val, 4),
                                delta_abs=d_abs,
                                delta_pct=d_pct,
                                tolerance=f"{tolerance_pct * 100:.1f}% / {abs_floor}",
                                sources={"model": coord, "ground_truth": gt_src},
                                message=(
                                    f"Offline mode: stock-split history unavailable to verify potential "
                                    f"{pot_ratio}:1 split-adjusted EPS ratio (model={m_val:.2f} vs XBRL={gt_val:.2f})."
                                ),
                            )
                        )
                        continue

            matched_prior = any(
                _compare_numeric(m_val, pv, tolerance_pct=tolerance_pct, abs_floor=abs_floor, abs_compare=abs_cmp)[0]
                for pv in prior_vals
            )
            has_period_disc_ops = _has_discontinued_ops(
                taxonomy_facts, currency, p.fy_year, fye_mmdd, issuer_fy_offset=issuer_fy_offset
            )
            # Strictly evaluate adjusted / continuing-ops basis on THIS row or THIS statement ONLY (no cross-statement propagation!)
            is_row_or_stmt_adjusted = row.is_adjusted or stmt.sheet_adjusted_basis
            is_row_or_stmt_cont_ops = row.is_continuing_ops or stmt.sheet_continuing_ops

            # Hardened downgrade rules (Fix 1 + Round 2 + Item B):
            # 1. Continuing-ops downgrade REQUIRES:
            #    (a) verified discontinued-operations evidence in SEC XBRL for FY >= p.fy_year,
            #    (b) no explicit continuing-ops XBRL tag already present for this metric & period,
            #    (c) no upward revenue inflation (> 1.5% above statutory consolidated revenue), and
            #    (d) strict <= 15.0% magnitude cap!
            if p.fy_year not in disc_ops_by_min_fy:
                disc_ops_by_min_fy[p.fy_year] = _issuer_has_discontinued_ops_evidence(
                    taxonomy_facts, currency, min_fy_year=p.fy_year
                )
            has_relevant_disc_ops = has_period_disc_ops or disc_ops_by_min_fy[p.fy_year]
            used_explicit_cont_ops_tag = any(
                f"{taxonomy}:{t} (" in gt_src or gt_src.endswith(f"{taxonomy}:{t}")
                for t in EXPLICIT_CONT_OPS_TAGS
            )
            upward_rev_inflation = (
                metric_key == "revenue"
                and gt_val > 0
                and m_val > gt_val * (1.0 + CONT_OPS_REVENUE_MAX_UPWARD_PCT)
            )
            exceeds_cont_ops_cap = (d_pct is None) or (d_pct > CONT_OPS_MAX_DELTA_PCT)
            allow_cont_ops = (
                is_row_or_stmt_cont_ops
                and has_relevant_disc_ops
                and not used_explicit_cont_ops_tag
                and not upward_rev_inflation
                and not exceeds_cont_ops_cap
            )
            # 2. Adjusted/Non-GAAP downgrade on SEC statements REQUIRES a distinct unadjusted statutory GAAP/IFRS sibling row
            #    for the SAME metric on the SAME statement that actually PASSES XBRL validation!
            has_stat_sibling = False
            stat_sibling_lbl = ""
            if is_row_or_stmt_adjusted:
                has_stat_sibling, stat_sibling_lbl = _has_passing_statutory_sibling(
                    stmt=stmt,
                    metric_key=metric_key,
                    primary_row=row,
                    period=p,
                    gt_val=gt_val,
                    tags=tags,
                    taxonomy_facts=taxonomy_facts,
                    taxonomy=taxonomy,
                    period_type=period_type,
                    currency=currency,
                    unit_scale=model.unit_scale,
                    fye_mmdd=fye_mmdd,
                    issuer_fy_offset=issuer_fy_offset,
                    tolerance_pct=tolerance_pct,
                    abs_floor=abs_floor,
                    abs_cmp=abs_cmp,
                )
            allow_adjusted = is_row_or_stmt_adjusted and has_stat_sibling

            if matched_prior or allow_cont_ops or allow_adjusted:
                reasons = []
                if matched_prior:
                    reasons.append("matches earlier SEC filing prior to recast/restatement")
                if allow_cont_ops:
                    if has_period_disc_ops:
                        reasons.append("issuer reported discontinued operations in period")
                    else:
                        reasons.append(f"issuer reported discontinued operations in SEC XBRL filings (>= FY{p.fy_year})")
                    reasons.append(f"row/statement declares continuing-ops basis ('{row.label}')")
                if allow_adjusted:
                    reasons.append(
                        f"row/statement declares adjusted basis ('{row.label}') with passing statutory sibling ('{stat_sibling_lbl}')"
                    )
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
                denial_notes = []
                if is_row_or_stmt_adjusted and not has_stat_sibling:
                    denial_notes.append("statutory GAAP/IFRS sibling row missing or failed XBRL validation")
                if is_row_or_stmt_cont_ops and not allow_cont_ops:
                    if not has_relevant_disc_ops:
                        denial_notes.append(f"no discontinued-operations evidence found in SEC XBRL for FY{p.fy_year} or later")
                    if used_explicit_cont_ops_tag:
                        denial_notes.append("continuing-operations XBRL tag already exists for this period and model does not match it")
                    if upward_rev_inflation:
                        denial_notes.append("continuing-operations revenue cannot exceed statutory consolidated revenue by > 1.5%")
                    if exceeds_cont_ops_cap:
                        denial_notes.append(
                            f"delta {(d_pct or 0.0) * 100:.2f}% exceeds strict {CONT_OPS_MAX_DELTA_PCT * 100:.0f}% continuing-ops downgrade cap"
                        )
                denial_str = f" [{'; '.join(denial_notes)}]" if denial_notes else ""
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
                            f"by {(d_pct or 0.0) * 100:.2f}% (> {tolerance_pct * 100:.1f}%){denial_str}."
                        ),
                    )
                )

        if missing_fy_labels:
            checks.append(
                CheckResult(
                    id=f"HIST.{stmt_key.upper()}.{metric_key.upper()}.MISSING_XBRL",
                    pillar="historical",
                    severity=Severity.SKIP,
                    metric=f"{metric_key} ({', '.join(missing_fy_labels)})",
                    sources={"model": f"{stmt.sheet}!Row{row.row_idx}", "ground_truth": f"{taxonomy}:{','.join(tags[:2])}"},
                    message=(
                        f"No matching SEC XBRL fact found for modeled metric '{metric_key}' "
                        f"in historical period(s): {', '.join(missing_fy_labels)}."
                    ),
                )
            )

    # Item C: Latest Audited Actual FY Verification Gate (with online yfinance fallback when SEC XBRL omits latest FY)
    latest_actual_fy = _find_latest_actual_fy(model)
    if latest_actual_fy is not None and _count_decisive_checks_for_fy(checks, latest_actual_fy) == 0:
        _run_yfinance_annual_checks(
            issuer=issuer,
            model=model,
            market_client=market_client,
            tolerance_pct=tolerance_pct,
            checks=checks,
            target_fy_years={latest_actual_fy},
            id_prefix="HIST.SEC_FALLBACK_YF",
            source_suffix=f" (SEC XBRL missing FY{latest_actual_fy})",
        )
        if _count_decisive_checks_for_fy(checks, latest_actual_fy) == 0:
            reason = f"latest actual fiscal year (FY{latest_actual_fy}) has 0 decisive historical checks"
            if reason not in unverified_reasons:
                unverified_reasons.append(reason)
            checks.append(
                CheckResult(
                    id="HIST.LATEST_FY_UNVERIFIED",
                    pillar="historical",
                    severity=Severity.SKIP,
                    metric=f"Latest Actual FY Verification (FY{latest_actual_fy})",
                    sources={"ground_truth": f"{cf_src}; yfinance:{issuer.yf_primary}"},
                    message=(
                        f"Latest audited actual fiscal year (FY{latest_actual_fy}) has 0 decisive historical checks "
                        "(missing from SEC XBRL and yfinance unavailable/lacking FY)."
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

"""Extractors for Valuation_Analysis.md, thesis.md, Research_Document.md, and Initiation_Report.docx."""

from __future__ import annotations

import math
import re
from dataclasses import dataclass, field
from datetime import date
from pathlib import Path
from typing import Any

from .excel_extract import (
    DATE_ISO_RE,
    DATE_TEXT_RE,
    IS_METRIC_RULES,
    MONTH_MAP,
    RATIO_OR_GROWTH_EXCLUDE_RE,
    _classify_period_header,
    _normalize_rating,
)

# Currency-tagged number pattern, e.g., "$150.49", "USD 872,790", "¥14,845", "€355.00", "NOK 356.30", "NT$1,035", "C$102.40", "£112.50"
CCY_NUM_RE = re.compile(
    r"(?P<prefix>NT\$|US\$|CA\$|C\$|USD|EUR|GBP|JPY|TWD|NOK|CAD|MNOK|€|£|¥|\$)\s*"
    r"(?P<num>\d{1,3}(?:,\d{3})*(?:\.\d+)?|\d+(?:\.\d+)?)"
    r"\s*(?P<mag>Trillion|Billion|Million|T|Bn|B|Mn|M)?\b",
    re.IGNORECASE,
)

# Suffix currency pattern, e.g., "355.00 EUR", "14,845 JPY", "12,050p"
SUFFIX_CCY_NUM_RE = re.compile(
    r"(?P<num>\d{1,3}(?:,\d{3})*(?:\.\d+)?|\d+(?:\.\d+)?)\s*"
    r"(?P<mag>Trillion|Billion|Million|T|Bn|B|Mn|M)?\s*"
    r"(?P<suffix>USD|EUR|GBP|JPY|TWD|NOK|CAD|GBp|GBX)\b",
    re.IGNORECASE,
)

PLAIN_NUM_RE = re.compile(r"(?<![A-Za-z0-9.])(-?\d{1,3}(?:,\d{3})+(?:\.\d+)?|-?\d+(?:\.\d+)?)")
PCT_RE = re.compile(r"([+\-−]?\d+(?:\.\d+)?)\s*%")

DATE_STRIP_RE = re.compile(
    r"(?:\b202\d-\d{2}-\d{2}\b|"
    r"\b(?:Jan(?:uary)?|Feb(?:ruary)?|Mar(?:ch)?|Apr(?:il)?|May|Jun(?:e)?|Jul(?:y)?|"
    r"Aug(?:ust)?|Sep(?:t(?:ember)?)?|Oct(?:ober)?|Nov(?:ember)?|Dec(?:ember)?)\s+\d{1,2},?\s+202\d\b|"
    r"\b(?:FY|CY|Q[1-4])\s*20\d{2}[AE]?\b|\b20\d{2}[AE]\b)",
    re.IGNORECASE,
)

PREFIX_TO_CCY = {
    "$": "USD",
    "US$": "USD",
    "USD": "USD",
    "€": "EUR",
    "EUR": "EUR",
    "£": "GBP",
    "GBP": "GBP",
    "¥": "JPY",
    "JPY": "JPY",
    "NT$": "TWD",
    "TWD": "TWD",
    "NOK": "NOK",
    "MNOK": "NOK",
    "C$": "CAD",
    "CA$": "CAD",
    "CAD": "CAD",
}


@dataclass
class CurrencyAmount:
    """Numeric value extracted with optional currency and scale (base units or millions)."""

    value: float
    currency: str | None = None
    magnitude: str | None = None  # None | "M" | "B" | "T"

    def in_millions(self) -> float:
        if self.magnitude == "T":
            return self.value * 1_000_000.0
        if self.magnitude == "B":
            return self.value * 1_000.0
        if self.magnitude == "M":
            return self.value
        return self.value


@dataclass
class ArtifactMetrics:
    """Structured metrics extracted from a Markdown or DOCX research deliverable."""

    kind: str  # "valuation_md" | "thesis_md" | "research_md" | "docx"
    path: Path
    rating: str | None = None
    raw_rating: str | None = None
    valuation_date: str | None = None
    current_prices: list[CurrencyAmount] = field(default_factory=list)
    target_prices: list[CurrencyAmount] = field(default_factory=list)
    target_price_raw_candidates: list[CurrencyAmount] = field(default_factory=list)
    implied_return: float | None = None
    implied_total_return: float | None = None
    market_caps: list[CurrencyAmount] = field(default_factory=list)
    enterprise_values: list[CurrencyAmount] = field(default_factory=list)
    wacc: float | None = None
    terminal_growth: float | None = None
    risk_free_rate: float | None = None
    fx_rates: list[float] = field(default_factory=list)
    week52_low: float | None = None
    week52_high: float | None = None
    week52_currency: str | None = None
    # Embedded financial table: metric_key -> {fy_label: value}
    financial_table: dict[str, dict[str, float]] = field(default_factory=dict)
    financial_table_unit_scale: float = 1_000_000.0
    mentions_non_gaap: bool = False
    has_gaap_reconciliation_label: bool = False
    raw_sources: dict[str, str] = field(default_factory=dict)


def _strip_md(text: str) -> str:
    s = re.sub(r"[*_`]+", "", text)
    s = re.sub(r"\s+", " ", s).strip()
    return s


def _parse_date(text: str) -> str | None:
    m = DATE_ISO_RE.search(text)
    if m:
        return m.group(1)
    m2 = DATE_TEXT_RE.search(text)
    if m2:
        mon = MONTH_MAP.get(m2.group(1)[:3].lower())
        if mon:
            try:
                return date(int(m2.group(3)), mon, int(m2.group(2))).isoformat()
            except ValueError:
                return None
    return None


def _norm_mag(raw: str | None, prefix: str = "") -> str | None:
    if prefix.upper() == "MNOK":
        return "M"
    if not raw:
        return None
    r = raw.upper()
    if r.startswith("T"):
        return "T"
    if r.startswith("B"):
        return "B"
    if r.startswith("M"):
        return "M"
    return None


def extract_currency_amounts(text: str, *, allow_plain_fallback: bool = False, default_ccy: str | None = None) -> list[CurrencyAmount]:
    """Extract all currency-tagged numbers (in order of appearance) from a text snippet."""
    cleaned = _strip_md(text)
    results: list[CurrencyAmount] = []
    used_spans: list[tuple[int, int]] = []

    for m in CCY_NUM_RE.finditer(cleaned):
        prefix = m.group("prefix").upper()
        ccy = PREFIX_TO_CCY.get(prefix)
        num_str = m.group("num").replace(",", "")
        try:
            val = float(num_str)
        except ValueError:
            continue
        mag = _norm_mag(m.group("mag"), prefix)
        results.append(CurrencyAmount(value=val, currency=ccy, magnitude=mag))
        used_spans.append((m.start(), m.end()))

    for m in SUFFIX_CCY_NUM_RE.finditer(cleaned):
        if any(not (m.end() <= s or m.start() >= e) for s, e in used_spans):
            continue
        suffix = m.group("suffix").upper()
        num_str = m.group("num").replace(",", "")
        try:
            val = float(num_str)
        except ValueError:
            continue
        if suffix in ("GBP", "GBX") and m.group("suffix") in ("GBp", "GBX"):
            val = val / 100.0
            ccy = "GBP"
        else:
            ccy = "GBP" if suffix == "GBX" else suffix
        mag = _norm_mag(m.group("mag"))
        results.append(CurrencyAmount(value=val, currency=ccy, magnitude=mag))
        used_spans.append((m.start(), m.end()))

    if not results and allow_plain_fallback:
        # Strip dates and percentage/multiple tokens before plain numeric fallback
        no_dates = DATE_STRIP_RE.sub(" ", cleaned)
        no_pcts = re.sub(r"[+\-−]?\d+(?:\.\d+)?\s*(?:%|x\b|bps\b)", " ", no_dates, flags=re.IGNORECASE)
        for m in PLAIN_NUM_RE.finditer(no_pcts):
            try:
                val = float(m.group(1).replace(",", ""))
            except ValueError:
                continue
            if val > 0:
                results.append(CurrencyAmount(value=val, currency=default_ccy, magnitude=None))
    return results


def _extract_pct_values(text: str) -> list[float]:
    cleaned = _strip_md(text).replace("−", "-")
    out: list[float] = []
    for m in PCT_RE.finditer(cleaned):
        try:
            out.append(float(m.group(1)) / 100.0)
        except ValueError:
            continue
    return out


def _extract_fx_from_text(text: str) -> list[float]:
    cleaned = _strip_md(text)
    vals: list[float] = []
    patterns = [
        re.compile(r"(?:EUR/USD|GBP/USD|USD/EUR|USD/TWD|USD/JPY|USD/NOK|USD/CAD|TWD/USD|CAD/USD|NOK/USD|JPY/USD)\s*(?:=|@|:|\bof\b|\bat\b)?\s*(\d+(?:\.\d+)?)", re.IGNORECASE),
        re.compile(r"@\s*(?:¥|NT\$|NOK|C\$|EUR|USD|\$)?\s*(\d+(?:\.\d+)?)\s*/\s*(?:USD|EUR|GBP)", re.IGNORECASE),
        re.compile(r"(?:FX|exchange)\s+rate[^0-9]{0,20}(\d+(?:\.\d+)?)", re.IGNORECASE),
    ]
    for pat in patterns:
        for m in pat.finditer(cleaned):
            try:
                v = float(m.group(1))
                if 0.005 < v < 500.0:
                    vals.append(v)
            except ValueError:
                continue
    return vals


def _process_kv_pair(metrics: ArtifactMetrics, key: str, val_text: str, source_tag: str) -> None:
    """Apply a single key/value line or table row to ArtifactMetrics."""
    k = _strip_md(key).lower().rstrip(":").strip()
    v_clean = _strip_md(val_text)
    if not k or not v_clean:
        return

    # Rating
    if metrics.rating is None and re.search(r"\b(?:rating|recommendation|stance|call)\b", k) and not re.search(
        r"\b(?:scale|credit|moat|score|esg|governance|threshold|upgrade|entry)\b", k
    ):
        # Strip trailing parenthetical scale legends like "(Scale: Buy >= +15% | Hold ... | Sell <= -10%)" FIRST
        v_head = re.split(r"\(\s*(?:standardized|scale|buy\s*(?:>=|≥))", v_clean, flags=re.IGNORECASE)[0].strip()
        v_head = re.split(r"[|;]", v_head)[0].strip()
        if v_head and not re.search(r"(?:>=|≥)\s*\+?15%|(?:<=|≤)\s*-?10%", v_head):
            norm_r = _normalize_rating(v_head)
            if norm_r:
                metrics.rating = norm_r
                metrics.raw_rating = v_head
                metrics.raw_sources["rating"] = f"{source_tag}: {v_head}"

    # Valuation date
    if metrics.valuation_date is None and re.search(
        r"\b(?:price|close|valuation\s+date|as\s+of|date|last\s+updated)\b", k
    ):
        d = _parse_date(k + " " + v_clean)
        if d:
            metrics.valuation_date = d
            metrics.raw_sources["valuation_date"] = f"{source_tag}: {d}"

    # Current price
    if re.search(
        r"\b(?:current\s+(?:share\s+|market\s+)?price|share\s+price|spot\s+price|last\s+close|closing\s+price)\b",
        k,
    ) and not re.search(r"\b(?:target|implied|bear|bull|52[\s-]w|entry|range|average|date)\b", k):
        price_d = _parse_date(k + " " + v_clean)
        if price_d:
            metrics.valuation_date = price_d
            metrics.raw_sources["valuation_date"] = f"{source_tag}: {price_d}"
        if not metrics.current_prices and not re.fullmatch(r"[+\-−]?\d+(?:\.\d+)?%", v_clean):
            allow_plain = len(v_clean) <= 28 and len(v_clean.split()) <= 3
            amts = extract_currency_amounts(v_clean, allow_plain_fallback=allow_plain)
            filtered = [a for a in amts if a.magnitude is None and a.value > 0]
            if filtered:
                metrics.current_prices.extend(filtered)
                metrics.raw_sources["current_price"] = f"{source_tag}: {v_clean[:100]}"
        metrics.fx_rates.extend(_extract_fx_from_text(v_clean))

    # 12M Target Price
    if re.search(
        r"\b(?:12[\s-]m(?:onth)?\s+)?(?:price\s+target|target\s+price|fair\s+value\s+target)\b",
        k,
    ) and not re.search(r"\b(?:bear|bull|scenario|consensus|street|entry|range|dcf\s+only|comps|weight|upside|return|methodology|basis|summary)\b", k):
        if not metrics.target_prices and not re.fullmatch(r"[+\-−]?\d+(?:\.\d+)?%", v_clean):
            allow_plain = len(v_clean) <= 28 and len(v_clean.split()) <= 3
            amts = extract_currency_amounts(v_clean, allow_plain_fallback=allow_plain)
            filtered = [a for a in amts if a.magnitude is None and a.value > 0]
            if filtered:
                metrics.target_prices.extend(filtered)
                metrics.raw_sources["target_price"] = f"{source_tag}: {v_clean[:100]}"
        if metrics.implied_return is None and "%" in v_clean and not re.fullmatch(r"100(?:\.0+)?%", v_clean):
            pcts = _extract_pct_values(v_clean)
            if pcts and -0.95 < pcts[0] < 5.0 and abs(pcts[0] - 1.0) > 1e-6:
                metrics.implied_return = pcts[0]
        metrics.fx_rates.extend(_extract_fx_from_text(v_clean))

    # Implied Return (only from headline summary, not DCF-only or scenario sub-rows)
    if re.search(
        r"\b(?:implied|expected)\s+(?:12[\s-]m(?:onth)?\s+)?(?:price\s+|capital\s+)?(?:return|upside|downside|total\s+return)\b|^price\s*/\s*total\s+return$",
        k,
    ) and not re.search(r"\b(?:bear|bull|scenario|consensus|dcf|comps|perpetuity|exit|multiple|vs\.?\s*[\$€£¥])\b", k):
        pcts = _extract_pct_values(v_clean)
        if pcts:
            if "total return" in k and "price" not in k and "capital" not in k:
                if metrics.implied_total_return is None:
                    metrics.implied_total_return = pcts[0]
            else:
                if metrics.implied_return is None:
                    metrics.implied_return = pcts[0]
                if len(pcts) >= 2 and ("total" in k or "total" in v_clean.lower()) and metrics.implied_total_return is None:
                    metrics.implied_total_return = pcts[1]

    # 52-Week Range
    if re.search(r"\b52[\s-]?w(?:eek|k)?\s*(?:range|high\s*/\s*low|low\s*/\s*high|trading\s+range)\b", k):
        amts = extract_currency_amounts(v_clean, allow_plain_fallback=True)
        filtered_52 = [a for a in amts if a.magnitude is None and a.value > 0]
        if len(filtered_52) >= 2 and metrics.week52_low is None:
            metrics.week52_low = min(filtered_52[0].value, filtered_52[1].value)
            metrics.week52_high = max(filtered_52[0].value, filtered_52[1].value)
            ccy_52 = filtered_52[0].currency or filtered_52[1].currency
            if ccy_52 is None:
                m_ccy = re.search(r"\b(USD|EUR|GBP|JPY|TWD|NOK|CAD)\b", k, re.IGNORECASE)
                if m_ccy:
                    ccy_52 = m_ccy.group(1).upper()
            metrics.week52_currency = ccy_52

    # Market Cap & Enterprise Value
    if re.search(r"\b(?:market|mkt\.?)\s+cap(?:italization)?\b", k) and not re.search(r"\b(?:implied|target|weight)\b", k):
        is_explicit_basis = bool(re.search(r"\b(?:diluted|tsm|basic)\b", k))
        first_mc_src = metrics.raw_sources.get("market_cap_src")
        allow_mc_append = (not metrics.market_caps) or is_explicit_basis or (first_mc_src == source_tag)

        def _append_distinct_mc(cands: list[CurrencyAmount]) -> None:
            if not cands or not allow_mc_append:
                return
            if not metrics.market_caps:
                metrics.raw_sources["market_cap_src"] = source_tag
            seen = {(round(a.in_millions(), 2), a.currency) for a in metrics.market_caps}
            for a in cands:
                sig = (round(a.in_millions(), 2), a.currency)
                if sig not in seen:
                    metrics.market_caps.append(a)
                    seen.add(sig)

        if re.search(r"\b(?:ev|enterprise\s+value)\b", k) and re.search(r"\s/\s|\s\|\s", v_clean):
            parts = re.split(r"\s/\s|\s\|\s", v_clean, maxsplit=1)
            mc_amts = extract_currency_amounts(parts[0])
            ev_amts = extract_currency_amounts(parts[1])
            _append_distinct_mc(mc_amts)
            if ev_amts and not metrics.enterprise_values:
                metrics.enterprise_values.extend(ev_amts)
        else:
            if re.search(r"\b(?:enterprise\s+value|\bev\b)", v_clean, re.IGNORECASE):
                ev_split = re.split(r"\b(?:headline\s+|economic\s+)?(?:enterprise\s+value|ev)\b", v_clean, maxsplit=1, flags=re.IGNORECASE)
                mc_amts = extract_currency_amounts(ev_split[0])
                ev_amts = extract_currency_amounts(ev_split[1]) if len(ev_split) > 1 else []
                _append_distinct_mc(mc_amts)
                if ev_amts and not metrics.enterprise_values:
                    metrics.enterprise_values.extend(ev_amts)
            else:
                mc_amts = extract_currency_amounts(v_clean)
                _append_distinct_mc(mc_amts)
    elif re.search(r"\b(?:enterprise\s+value|current\s+ev|^ev$)\b", k) and not re.search(
        r"\b(?:ev/|multiple|dcf|implied|target|terminal|pv)\b", k
    ):
        ev_amts = extract_currency_amounts(v_clean)
        if ev_amts and not metrics.enterprise_values:
            metrics.enterprise_values.extend(ev_amts)

    # Combined "WACC / Terminal Growth" key (e.g. "WACC / Terminal Growth | 7.96% / 3.00%")
    is_combined_wacc_tg = bool(
        re.search(r"\bwacc\b", k) and re.search(r"\b(?:terminal|perpetuity|long[\s-]term)\s+(?:growth|g)\b|\bterminal\s+g\b|\bg\b", k)
    )
    if is_combined_wacc_tg and len(v_clean) <= 60:
        pcts = _extract_pct_values(v_clean)
        if len(pcts) >= 2:
            if metrics.wacc is None and 0.04 <= pcts[0] <= 0.20:
                metrics.wacc = pcts[0]
                metrics.raw_sources["wacc"] = f"{source_tag}: {pcts[0]:.4f}"
            if metrics.terminal_growth is None and 0.0 <= pcts[1] <= 0.055:
                metrics.terminal_growth = pcts[1]
                metrics.raw_sources["terminal_growth"] = f"{source_tag}: {pcts[1]:.4f}"
        return

    # WACC (strictly exclude components, narratives, treasury pairings, and subsidiary/sensitivity lines)
    if (
        metrics.wacc is None
        and len(v_clean) <= 45
        and re.search(r"\bwacc\b|\bweighted\s+average\s+cost\s+of\s+capital\b", k)
        and not re.search(
            r"\b(?:bear|bull|sensitivity|spread|table|component|input|parameter|risk[\s-]free|cost\s+of\s+equity|"
            r"cost\s+of\s+debt|beta|erp|premium|tax|weight|unlevered|operating\s+sub|subsidiary|parent|range|"
            r"build|assumptions?|methodology|derivation|summary|treasury|ust|10[\s-]?year)\b",
            k,
        )
    ):
        pcts = _extract_pct_values(v_clean)
        for p in pcts:
            if 0.04 <= p <= 0.20:
                metrics.wacc = p
                metrics.raw_sources["wacc"] = f"{source_tag}: {p:.4f}"
                break

    # Terminal Growth (strictly <= 5.5% and exclude Bear/Bull/Sensitivity/GDP)
    if (
        metrics.terminal_growth is None
        and len(v_clean) <= 45
        and re.search(r"\b(?:terminal|perpetuity|perpetual|long[\s-]term)\s+growth(?:\s+rate)?\b|\bterminal\s+g\b", k)
        and not re.search(r"\b(?:bear|bull|sensitivity|gdp|wacc|range|ceiling|cap|max)\b", k)
    ):
        pcts = _extract_pct_values(v_clean)
        for p in pcts:
            if 0.0 <= p <= 0.055:
                metrics.terminal_growth = p
                metrics.raw_sources["terminal_growth"] = f"{source_tag}: {p:.4f}"
                break

    # Risk-Free Rate
    if metrics.risk_free_rate is None and re.search(r"\brisk[\s-]free\s+rate\b", k):
        pcts = _extract_pct_values(v_clean)
        for p in pcts:
            if 0.0 < p < 0.15:
                metrics.risk_free_rate = p
                break


def _scan_prose_for_wacc_and_tg(metrics: ArtifactMetrics, text: str, source_tag: str) -> None:
    """Fallback prose scan for WACC and Terminal Growth when not in a dedicated key-value header."""
    cleaned = _strip_md(text).replace(r"\%", "%")
    if metrics.wacc is None:
        wacc_pats = (
            re.compile(
                r"(?:base(?:\s+case)?\s+|blended\s+|consolidated\s+|gross[\s-]debt\s+)?\bWACC\b\s*(?:of|=|:|at|@)?\s*(\d{1,2}\.\d{1,2})\s*%",
                re.IGNORECASE,
            ),
            re.compile(
                r"(\d{1,2}\.\d{1,2})\s*%[^.\n]{0,40}\bactive\s+discount\s+rate\b",
                re.IGNORECASE,
            ),
        )
        for pat in wacc_pats:
            found_w = False
            for m in pat.finditer(cleaned):
                after = cleaned[m.end() : min(len(cleaned), m.end() + 12)]
                if re.match(r"\s*[\-–—~]\s*\d", after):
                    continue
                before = cleaned[max(0, m.start() - 35) : m.start()].lower()
                near = cleaned[max(0, m.start() - 25) : min(len(cleaned), m.end() + 25)].lower()
                if re.search(
                    r"\b(?:bear|bull|low|high|range|to\s+\d|from\s+\d|operating|subsidiary|cost\s+of\s+equity|"
                    r"stress|sensitivity|cf\.|s&p\s+global|bloomberg|consensus|corner|extreme)\b",
                    before + " " + near,
                ):
                    continue
                v = float(m.group(1)) / 100.0
                if 0.05 <= v <= 0.18:
                    metrics.wacc = v
                    metrics.raw_sources["wacc"] = f"{source_tag} (prose): {v:.4f}"
                    found_w = True
                    break
            if found_w:
                break
    if metrics.terminal_growth is None:
        for pat in (
            re.compile(r"\b(?:base(?:\s+case)?\s+)?(?:terminal|perpetuity)\s+growth(?:\s+rate)?\s*(?:\([^)]*\))?\s*(?:of|=|:|at)?\s*(\d\.\d{1,2})\s*%", re.IGNORECASE),
            re.compile(r"\bg\s*(?:=|:|\bof\b)\s*(\d\.\d{1,2})\s*%", re.IGNORECASE),
            re.compile(r"(\d\.\d{1,2})\s*%\s*(?:base\s+)?(?:terminal|perpetuity)\s+growth", re.IGNORECASE),
        ):
            found = False
            for m in pat.finditer(cleaned):
                after_raw = cleaned[m.end() : min(len(cleaned), m.end() + 25)].lower()
                # Stop at table-cell or line boundary so an adjacent "Exit Multiple" column does not mask the Perpetuity column.
                after_short = re.split(r"[|\n]", after_raw, maxsplit=1)[0]
                if re.match(r"\s*[\-–—~]\s*\d", after_short):
                    continue
                if re.search(r"\b(?:bear|bull|ceiling|cap|max|implied|implies|implying|to\s+\d|exit)\b", after_short) and not re.search(r"<=|<|≤", after_short):
                    continue
                before_raw = cleaned[max(0, m.start() - 50) : m.start()].lower()
                before = re.split(r"[|\n]", before_raw)[-1]
                if re.search(
                    r"\b(?:bear|bull|ceiling|cap|max|maximum|range|stress|sensitivity|gdp|corner|extreme|"
                    r"upper-right|lower-left|implied|implies|implying|exit|even\s+at|punitive|worst|lowest|highest)\b",
                    before,
                ):
                    continue
                v = float(m.group(1)) / 100.0
                if 0.0 <= v <= 0.055:
                    metrics.terminal_growth = v
                    metrics.raw_sources["terminal_growth"] = f"{source_tag} (prose): {v:.4f}"
                    found = True
                    break
            if found:
                break
    if not metrics.fx_rates:
        metrics.fx_rates.extend(_extract_fx_from_text(cleaned[:5000]))

    if re.search(r"\bnon[\s-]?(?:gaap|ifrs)\b|\badjusted\s+(?:ebitda|ebit|eps|net\s+income)\b", cleaned, re.IGNORECASE):
        metrics.mentions_non_gaap = True
        without_non = re.sub(r"\bnon[\s-]?(?:gaap|ifrs)\b", " ", cleaned, flags=re.IGNORECASE)
        if re.search(r"\b(?:gaap|ifrs)\b", without_non, re.IGNORECASE):
            metrics.has_gaap_reconciliation_label = True


def _detect_unit_multiplier(text: str) -> float | None:
    """Detect explicit unit scale multiplier to convert into millions (T->1e6, B->1e3, M->1, K->1e-3)."""
    if not text:
        return None
    # Check explicit parenthetical or unit phrases in order of specificity
    if re.search(r"(?:\(\s*(?:[\$€£¥]|NT\$|US\$|C\$|USD|EUR|GBP|JPY|TWD|NOK|CAD)?\s*M(?:n)?\s*\)|\bin\s+(?:[\$€£¥]|USD|EUR|GBP|JPY|TWD|NOK|CAD)?\s*millions?\b|\bmillions?\b|\bMNOK\b|[\$€£¥]M\b)", text, re.IGNORECASE):
        return 1.0
    if re.search(r"(?:\(\s*(?:[\$€£¥]|NT\$|US\$|C\$|USD|EUR|GBP|JPY|TWD|NOK|CAD)?\s*B(?:n)?\s*\)|\bin\s+(?:[\$€£¥]|USD|EUR|GBP|JPY|TWD|NOK|CAD)?\s*billions?\b|\bbillions?\b|[\$€£¥]B\b)", text, re.IGNORECASE):
        return 1000.0
    if re.search(r"(?:\(\s*(?:[\$€£¥]|NT\$|US\$|C\$|USD|EUR|GBP|JPY|TWD|NOK|CAD)?\s*T\s*\)|\bin\s+(?:[\$€£¥]|USD|EUR|GBP|JPY|TWD|NOK|CAD)?\s*trillions?\b|\btrillions?\b|[\$€£¥]T\b)", text, re.IGNORECASE):
        return 1_000_000.0
    if re.search(r"(?:\(\s*(?:[\$€£¥]|NT\$|US\$|C\$|USD|EUR|GBP|JPY|TWD|NOK|CAD)?\s*K\s*\)|\bin\s+(?:[\$€£¥]|USD|EUR|GBP|JPY|TWD|NOK|CAD)?\s*thousands?\b|\bthousands?\b|[\$€£¥]K\b)", text, re.IGNORECASE):
        return 0.001
    return None


def _parse_table_number(raw: str) -> tuple[float | None, bool]:
    """Parse a table cell number into (value, has_explicit_unit_suffix).

    Explicit suffixes (T/B/Bn/M/Mn/K) are converted directly into millions.
    """
    s = _strip_md(raw).strip()
    if not s or s in ("-", "—", "–", "N/A", "NM", "n/a", "nm"):
        return None, False
    if "%" in s or s.endswith("x"):
        return None, False
    neg = False
    if s.startswith("(") and s.endswith(")"):
        neg = True
        s = s[1:-1].strip()
    elif s.startswith("-") or s.startswith("−"):
        neg = True
        s = s[1:].strip()
    s = re.sub(r"^(?:NT\$|US\$|CA\$|C\$|USD|EUR|GBP|JPY|TWD|NOK|CAD|MNOK|€|£|¥|\$)\s*", "", s, flags=re.IGNORECASE)
    mult = 1.0
    has_suffix = False
    m_suf = re.search(r"\s*(Trillion|Billion|Million|Thousand|Bn|Mn|[TBMK])$", s, re.IGNORECASE)
    if m_suf:
        has_suffix = True
        tok = m_suf.group(1).upper()
        if tok.startswith("T") and not tok.startswith("TH"):
            mult = 1_000_000.0
        elif tok.startswith("B"):
            mult = 1000.0
        elif tok.startswith("M"):
            mult = 1.0
        elif tok.startswith("K") or tok.startswith("TH"):
            mult = 0.001
        s = s[: m_suf.start()].strip()
    s = s.replace(",", "")
    try:
        val = float(s) * mult
        if not math.isfinite(val):
            return None, has_suffix
        return (-val if neg else val), has_suffix
    except ValueError:
        return None, False


def _match_summary_fin_metric(label: str) -> str | None:
    clean = _strip_md(label)
    if not clean or RATIO_OR_GROWTH_EXCLUDE_RE.search(clean):
        return None
    for metric_key, pos_pats, extra_excl in IS_METRIC_RULES:
        if metric_key not in ("revenue", "operating_income", "ebitda", "net_income", "diluted_eps"):
            continue
        if extra_excl and extra_excl.search(clean):
            continue
        for pat in pos_pats:
            if pat.search(clean):
                return metric_key
    if re.search(r"^(?:free\s+cash\s+flow|fcf)\b", clean, re.IGNORECASE) and not re.search(
        r"\b(?:margin|yield|conversion|per\s+share|growth)\b", clean, re.IGNORECASE
    ):
        return "fcf"
    return None


def _ingest_grid_table(
    metrics: ArtifactMetrics,
    rows: list[list[str]],
    table_context: str = "",
) -> None:
    """Extract FY financial rows from a parsed Markdown or DOCX table (list of cell strings per row)."""
    if len(rows) < 2:
        return
    table_mult = _detect_unit_multiplier(table_context) or 1.0
    header_idx: int | None = None
    col_periods: dict[int, str] = {}
    for r_idx in range(min(2, len(rows))):
        found: dict[int, str] = {}
        for c_idx, cell in enumerate(rows[r_idx]):
            classified = _classify_period_header(_strip_md(cell))
            if classified is not None:
                kind, fy_yr, norm_lbl = classified
                if kind in ("historical_fy", "projected") and fy_yr is not None:
                    found[c_idx] = f"FY{fy_yr}"
        if len(found) >= 2:
            header_idx = r_idx
            col_periods = found
            hdr_mult = _detect_unit_multiplier(" ".join(rows[r_idx]))
            if hdr_mult is not None:
                table_mult = hdr_mult
            break

    if header_idx is None:
        return

    for row in rows[header_idx + 1 :]:
        if not row:
            continue
        lbl = _strip_md(row[0])
        metric = _match_summary_fin_metric(lbl)
        if not metric:
            continue
        is_adj = bool(re.search(r"\b(?:adjusted|non[\s-]?gaap|non[\s-]?ifrs|core)\b", lbl, re.IGNORECASE))
        if is_adj and metric in metrics.financial_table:
            continue
        row_mult = _detect_unit_multiplier(lbl)
        eff_mult = row_mult if row_mult is not None else table_mult
        bucket = metrics.financial_table.setdefault(metric, {})
        for c_idx, fy_key in col_periods.items():
            if c_idx >= len(row):
                continue
            val, has_cell_suffix = _parse_table_number(row[c_idx])
            if val is None:
                continue
            if metric != "diluted_eps" and not has_cell_suffix:
                val = val * eff_mult
            if fy_key not in bucket:
                bucket[fy_key] = val


def _is_sensitivity_or_matrix_table(parsed_rows: list[list[str]]) -> bool:
    """Return True if table is a sensitivity grid, Bear/Base/Bull matrix, or multi-column methodology table."""
    if not parsed_rows or len(parsed_rows[0]) < 3:
        return False
    hdr = " ".join(_strip_md(c).lower() for c in parsed_rows[0])
    if len(re.findall(r"\d+(?:\.\d+)?%", hdr)) >= 2:
        return True
    if re.search(r"\b(?:bear|bull|sensitivity|methodology|valuation\s+method|weight|low|high|probability)\b", hdr):
        return True
    if len(parsed_rows[0]) >= 2 and re.search(r"\b(?:weight|bear|low|downside|prob)\b", _strip_md(parsed_rows[0][1]), re.IGNORECASE):
        return True
    return False


def _extract_blended_target_from_method_table(metrics: ArtifactMetrics, parsed_rows: list[list[str]], source_tag: str) -> None:
    """Extract blended 12M target price from a valuation methodology table's Base/Implied column (never Weight col)."""
    if len(parsed_rows) < 2 or metrics.target_prices:
        return
    hdr = [_strip_md(c).lower() for c in parsed_rows[0]]
    price_cols: list[int] = []
    for idx, h in enumerate(hdr):
        if idx == 0:
            continue
        if re.search(r"\b(?:weight|upside|return|multiple|ev/|p/e|notes?|basis|driver|prob)\b", h):
            continue
        if re.search(r"\b(?:base|implied|target|price|value|fair\s+value|2330|adr|twd|usd|eur|jpy|nok|cad|gbp)\b", h):
            price_cols.append(idx)
    if not price_cols:
        return
    for row in parsed_rows[1:]:
        if not row:
            continue
        lbl = _strip_md(row[0]).lower()
        if re.search(r"\bblended\b.*\b(?:target|price|fair\s+value)\b|\bweighted\s+(?:average|blended)\b", lbl):
            collected: list[CurrencyAmount] = []
            for pc in price_cols:
                if pc < len(row):
                    amts = extract_currency_amounts(row[pc], allow_plain_fallback=False)
                    collected.extend(a for a in amts if a.magnitude is None and a.value > 0)
            if collected:
                metrics.target_prices.extend(collected)
                metrics.raw_sources["target_price"] = f"{source_tag}: {row[0][:60]}"
            break


def _extract_base_col_from_scenario_table(metrics: ArtifactMetrics, parsed_rows: list[list[str]], source_tag: str) -> None:
    """For Bear/Base/Bull or WACC Build tables, extract WACC and Terminal Growth cleanly."""
    if len(parsed_rows) < 2:
        return
    hdr = [_strip_md(c).lower() for c in parsed_rows[0]]
    base_col = None
    for idx, h in enumerate(hdr):
        if idx > 0 and re.search(r"\bbase\b", h) and not re.search(r"\b(?:bear|bull)\b", h):
            base_col = idx
            break
    if base_col is not None:
        for row in parsed_rows[1:]:
            if len(row) <= base_col:
                continue
            k = _strip_md(row[0]).lower()
            if re.search(r"\bwacc\b|\b(?:terminal|perpetuity)\s+growth\b", k):
                _process_kv_pair(metrics, row[0], row[base_col], f"{source_tag}:base")
        return

    # WACC Build tables often have a "Weight" column alongside "Value" -> extract the final WACC row cleanly
    val_col = None
    for idx, h in enumerate(hdr):
        if idx > 0 and re.search(r"\b(?:value|rate|estimate|input)\b", h):
            val_col = idx
            break
    if val_col is not None:
        for row in parsed_rows[1:]:
            if len(row) <= val_col:
                continue
            k = _strip_md(row[0]).lower()
            if re.search(r"^(?:blended\s+|gross[\s-]debt\s+|consolidated\s+)?(?:weighted\s+average\s+cost\s+of\s+capital|wacc)\b", k):
                _process_kv_pair(metrics, row[0], row[val_col], f"{source_tag}:wacc_tbl")


def extract_markdown_artifact(path: Path, kind: str) -> ArtifactMetrics:
    """Parse Valuation_Analysis.md, thesis.md, or Research_Document.md."""
    metrics = ArtifactMetrics(kind=kind, path=path)
    text = path.read_text(encoding="utf-8", errors="ignore")
    lines = text.splitlines()

    # 1. Parse top metadata header block (first 35 lines) — avoids matching body-prose WACC build bullets
    for idx, raw_line in enumerate(lines[:35], start=1):
        line = raw_line.strip()
        if not line or line.startswith("---"):
            continue
        if line.startswith("#"):
            m_hdr = re.search(r"\b(?:rating|recommendation)\s*:\s*([A-Za-z\s]+)", line, re.IGNORECASE)
            if m_hdr and metrics.rating is None:
                _process_kv_pair(metrics, "Rating", m_hdr.group(1), f"{path.name}:L{idx}")
            continue
        if line.startswith("|") and line.endswith("|"):
            continue
        segments = [seg.strip() for seg in re.split(r"\s+\|\s+", line)]
        for seg in segments:
            seg_clean = re.sub(r"^[-*>•]+\s*", "", seg).strip()
            m = re.match(r"^(?:\*\*)?([^:*]{2,65}?)(?:\*\*)?:\s*(.+)$", seg_clean)
            if m:
                _process_kv_pair(metrics, m.group(1), m.group(2), f"{path.name}:L{idx}")

    # 2. Parse all markdown tables across the document with header awareness
    i = 0
    while i < len(lines):
        line = lines[i].strip()
        if line.startswith("|") and line.endswith("|"):
            tbl_lines: list[str] = []
            context = lines[i - 1].strip() if i > 0 else ""
            if i > 1 and not context:
                context = lines[i - 2].strip()
            while i < len(lines) and lines[i].strip().startswith("|"):
                tbl_lines.append(lines[i].strip())
                i += 1
            parsed_rows: list[list[str]] = []
            for tl in tbl_lines:
                cells = [c.strip() for c in tl.strip("|").split("|")]
                if all(set(c) <= set("-: ") for c in cells):
                    continue
                parsed_rows.append(cells)

            if len(parsed_rows) >= 2 and len(parsed_rows[0]) >= 2:
                if _is_sensitivity_or_matrix_table(parsed_rows):
                    _extract_blended_target_from_method_table(metrics, parsed_rows, f"{path.name}:tbl")
                    _extract_base_col_from_scenario_table(metrics, parsed_rows, f"{path.name}:tbl")
                else:
                    for row in parsed_rows[1:]:
                        if len(row) >= 2:
                            _process_kv_pair(metrics, row[0], row[1], f"{path.name}:tbl")
            _ingest_grid_table(metrics, parsed_rows, table_context=context)
        else:
            i += 1

    # 3. Prose fallback for WACC, Terminal Growth, FX, Non-GAAP labels
    _scan_prose_for_wacc_and_tg(metrics, text, path.name)
    return metrics


def extract_docx_artifact(path: Path) -> ArtifactMetrics:
    """Parse Initiation_Report.docx Page 1 tearsheet (tables first, then paragraphs) and financial tables."""
    metrics = ArtifactMetrics(kind="docx", path=path)
    try:
        import docx
    except ImportError:
        return metrics

    doc = docx.Document(str(path))
    full_text_parts = [para.text.strip() for para in doc.paragraphs if para.text.strip()]

    # 1. Scan Page 1 tearsheet & summary tables FIRST (structured KPI boxes beat body prose)
    for t_idx, tbl in enumerate(doc.tables):
        rows_text: list[list[str]] = []
        for row in tbl.rows:
            seen_tc = set()
            row_vals: list[str] = []
            for cell in row.cells:
                tc_id = id(cell._tc)
                if tc_id in seen_tc:
                    continue
                seen_tc.add(tc_id)
                row_vals.append(cell.text.strip())
            rows_text.append(row_vals)

        is_matrix = _is_sensitivity_or_matrix_table(rows_text)

        if t_idx < 6:
            is_two_row_banner = (
                len(rows_text) == 2
                and len(rows_text[0]) == len(rows_text[1])
                and len(rows_text[0]) >= 3
                and not is_matrix
                and not any(":" in cell_s for cell_s in rows_text[0])
            )
            if is_two_row_banner:
                for c_i, (hdr, val) in enumerate(zip(rows_text[0], rows_text[1])):
                    _process_kv_pair(metrics, hdr, val, f"{path.name}:T{t_idx + 1}C{c_i + 1}")
            else:
                for r_i, row_vals in enumerate(rows_text):
                    for c_i, cell_txt in enumerate(row_vals):
                        lines_in_cell = [ln.strip() for ln in cell_txt.splitlines() if ln.strip()]
                        if len(lines_in_cell) == 2:
                            _process_kv_pair(
                                metrics,
                                lines_in_cell[0],
                                lines_in_cell[1],
                                f"{path.name}:T{t_idx + 1}R{r_i + 1}C{c_i + 1}",
                            )
                        elif len(lines_in_cell) > 2:
                            for ln in lines_in_cell:
                                m = re.match(r"^([^:]{2,65}?):\s*(.+)$", ln)
                                if m:
                                    _process_kv_pair(
                                        metrics,
                                        m.group(1),
                                        m.group(2),
                                        f"{path.name}:T{t_idx + 1}R{r_i + 1}C{c_i + 1}",
                                    )
                            _process_kv_pair(
                                metrics,
                                lines_in_cell[0],
                                lines_in_cell[1],
                                f"{path.name}:T{t_idx + 1}R{r_i + 1}C{c_i + 1}",
                            )
                        else:
                            m = re.match(r"^([^:]{2,65}?):\s*(.+)$", cell_txt)
                            if m:
                                _process_kv_pair(
                                    metrics,
                                    m.group(1),
                                    m.group(2),
                                    f"{path.name}:T{t_idx + 1}R{r_i + 1}C{c_i + 1}",
                                )
                    if not is_matrix:
                        if len(row_vals) >= 2 and ":" not in row_vals[0]:
                            _process_kv_pair(metrics, row_vals[0], row_vals[1], f"{path.name}:T{t_idx + 1}R{r_i + 1}")
                        if len(row_vals) >= 4 and ":" not in row_vals[2]:
                            _process_kv_pair(metrics, row_vals[2], row_vals[3], f"{path.name}:T{t_idx + 1}R{r_i + 1}")

        if is_matrix:
            _extract_blended_target_from_method_table(metrics, rows_text, f"{path.name}:T{t_idx + 1}")
            _extract_base_col_from_scenario_table(metrics, rows_text, f"{path.name}:T{t_idx + 1}")
        elif t_idx >= 6:
            for r_i, row_vals in enumerate(rows_text):
                if len(row_vals) >= 2:
                    _process_kv_pair(metrics, row_vals[0], row_vals[1], f"{path.name}:T{t_idx + 1}R{r_i + 1}")

        _ingest_grid_table(metrics, rows_text, table_context=" ".join(rows_text[0]) if rows_text else "")

    # 2. Scan first 25 paragraphs as fallback for any Page 1 fields not inside tables
    for p_idx, txt in enumerate(full_text_parts[:25]):
        for seg in re.split(r"\s+\|\s+|\n", txt):
            seg = seg.strip()
            m = re.match(r"^([^:]{2,65}?):\s*(.+)$", seg)
            if m:
                _process_kv_pair(metrics, m.group(1), m.group(2), f"{path.name}:P{p_idx + 1}")

    _scan_prose_for_wacc_and_tg(metrics, "\n".join(full_text_parts), path.name)
    return metrics

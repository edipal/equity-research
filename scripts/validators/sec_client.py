"""Local cache reader and rate-limited SEC EDGAR client (<= 8 req/sec)."""

from __future__ import annotations

import json
import os
import tempfile
import threading
import time
from pathlib import Path
from typing import Any

import requests

SEC_COMPANY_TICKERS_URL = "https://www.sec.gov/files/company_tickers.json"
SEC_COMPANYFACTS_URL = "https://data.sec.gov/api/xbrl/companyfacts/CIK{cik}.json"
SEC_SUBMISSIONS_URL = "https://data.sec.gov/submissions/CIK{cik}.json"


class _RateLimiter:
    """Thread-safe minimum-interval rate limiter for SEC EDGAR (<= 8 req/sec)."""

    def __init__(self, max_per_second: float = 8.0) -> None:
        self._min_interval = 1.0 / max_per_second
        self._lock = threading.Lock()
        self._next_allowed = 0.0

    def wait(self) -> None:
        with self._lock:
            now = time.monotonic()
            if now < self._next_allowed:
                sleep_for = self._next_allowed - now
                time.sleep(sleep_for)
                now = time.monotonic()
            self._next_allowed = now + self._min_interval


_SEC_RATE_LIMITER = _RateLimiter(max_per_second=8.0)


def _atomic_write_json(path: Path, payload: Any) -> None:
    path.parent.mkdir(parents=True, exist_ok=True)
    fd, tmp_name = tempfile.mkstemp(prefix=".sec_", suffix=".json", dir=path.parent)
    os.close(fd)
    tmp_path = Path(tmp_name)
    try:
        tmp_path.write_text(json.dumps(payload), encoding="utf-8")
        os.replace(tmp_path, path)
    except Exception:
        tmp_path.unlink(missing_ok=True)
        raise


def merge_companyfacts(
    primary: dict[str, Any],
    predecessors: list[dict[str, Any]],
) -> dict[str, Any]:
    """Merge predecessor SEC companyfacts JSONs into a successor primary payload without overriding newer filings.

    Preserves primary's cik and entityName. On overlapping (taxonomy, tag, unit, end, form) entries,
    predecessor facts are only appended when their filed date is strictly older than primary's newest
    filed date for that period/form (or when primary lacks that period/form entirely), ensuring the
    successor holding company's filings always win while pre-reorg historical FYs remain verifiable.
    """
    merged_facts: dict[str, dict[str, Any]] = {}
    primary_facts = primary.get("facts")
    if isinstance(primary_facts, dict):
        for tax, tags_map in primary_facts.items():
            if not isinstance(tags_map, dict):
                continue
            merged_facts[tax] = {}
            for tag, tag_obj in tags_map.items():
                if not isinstance(tag_obj, dict):
                    continue
                units_copy: dict[str, list[dict[str, Any]]] = {}
                raw_units = tag_obj.get("units")
                if isinstance(raw_units, dict):
                    for ukey, entries in raw_units.items():
                        if isinstance(entries, list):
                            units_copy[ukey] = list(entries)
                copied_tag = dict(tag_obj)
                copied_tag["units"] = units_copy
                merged_facts[tax][tag] = copied_tag

    for pred in predecessors:
        pred_facts = pred.get("facts") if isinstance(pred, dict) else None
        if not isinstance(pred_facts, dict):
            continue
        for tax, tags_map in pred_facts.items():
            if not isinstance(tags_map, dict):
                continue
            target_tax = merged_facts.setdefault(tax, {})
            for tag, tag_obj in tags_map.items():
                if not isinstance(tag_obj, dict):
                    continue
                pred_units = tag_obj.get("units")
                if not isinstance(pred_units, dict):
                    continue
                if tag not in target_tax:
                    copied_tag = dict(tag_obj)
                    copied_tag["units"] = {
                        ukey: list(entries) for ukey, entries in pred_units.items() if isinstance(entries, list)
                    }
                    target_tax[tag] = copied_tag
                    continue
                target_units = target_tax[tag].setdefault("units", {})
                for ukey, pred_entries in pred_units.items():
                    if not isinstance(pred_entries, list):
                        continue
                    existing = target_units.setdefault(ukey, [])
                    # Index primary newest filed date by (end, form, bool(start)) and exact keys to avoid duplicates
                    newest_primary_filed: dict[tuple[str, str, bool], str] = {}
                    seen_exact: set[tuple[Any, Any, Any, Any, Any]] = set()
                    for e in existing:
                        if not isinstance(e, dict):
                            continue
                        k_per = (str(e.get("end", ""))[:10], str(e.get("form", "")).upper(), bool(e.get("start")))
                        f_str = str(e.get("filed", ""))
                        if k_per not in newest_primary_filed or f_str > newest_primary_filed[k_per]:
                            newest_primary_filed[k_per] = f_str
                        seen_exact.add((e.get("start"), e.get("end"), e.get("form"), e.get("filed"), e.get("val")))
                    for pe in pred_entries:
                        if not isinstance(pe, dict):
                            continue
                        exact_k = (pe.get("start"), pe.get("end"), pe.get("form"), pe.get("filed"), pe.get("val"))
                        if exact_k in seen_exact:
                            continue
                        k_per = (str(pe.get("end", ""))[:10], str(pe.get("form", "")).upper(), bool(pe.get("start")))
                        p_filed = str(pe.get("filed", ""))
                        if k_per in newest_primary_filed and p_filed >= newest_primary_filed[k_per]:
                            # Never allow a predecessor/subsidiary filing to override a successor parent fact
                            continue
                        existing.append(pe)
                        seen_exact.add(exact_k)

    out = dict(primary)
    out["facts"] = merged_facts
    return out


_INTEGRITY_ANNUAL_FORMS: frozenset[str] = frozenset({
    "10-K",
    "10-K/A",
    "20-F",
    "20-F/A",
    "40-F",
    "40-F/A",
})

_INTEGRITY_CORE_TAGS: frozenset[str] = frozenset({
    "Revenues",
    "RevenueFromContractWithCustomerExcludingAssessedTax",
    "Revenue",
    "OperatingIncomeLoss",
    "ProfitLossFromOperatingActivities",
    "NetIncomeLoss",
    "ProfitLoss",
    "Assets",
    "NetCashProvidedByUsedInOperatingActivities",
    "CashFlowsFromUsedInOperatingActivities",
})


def _vals_match_integrity(loc_val: Any, live_val: Any) -> bool:
    if (
        isinstance(loc_val, (int, float))
        and isinstance(live_val, (int, float))
        and not isinstance(loc_val, bool)
        and not isinstance(live_val, bool)
    ):
        return abs(float(loc_val) - float(live_val)) <= max(1e-6, 1e-6 * abs(float(live_val)))
    return loc_val == live_val


def compare_companyfacts_integrity(
    local_cf: dict[str, Any],
    live_cf: dict[str, Any],
    *,
    max_discrepancies: int = 10,
) -> tuple[bool, list[str]]:
    """Verify that every committed fact in *local_cf* matches live SEC EDGAR *live_cf*
    and that historical annual core financial facts were not pruned from *local_cf*.

    Returns (is_valid, discrepancies). Allows live EDGAR to have newer filings appended after
    the local snapshot's maximum filing date, while catching mutated, fabricated, missing-facts,
    pruned-core-annual, or mismatched CIK/value/date/form entries in local committed SEC files.
    """
    discrepancies: list[str] = []
    local_cik = str(local_cf.get("cik", "")).strip().zfill(10) if local_cf.get("cik") is not None and str(local_cf.get("cik")).strip() else ""
    live_cik = str(live_cf.get("cik", "")).strip().zfill(10) if live_cf.get("cik") is not None and str(live_cf.get("cik")).strip() else ""
    if not local_cik and live_cik:
        discrepancies.append(f"CIK missing in local file (expected live={live_cik})")
        return False, discrepancies
    if local_cik and live_cik and local_cik != live_cik:
        discrepancies.append(f"CIK mismatch: local={local_cik} vs live={live_cik}")
        return False, discrepancies

    local_facts = local_cf.get("facts")
    live_facts = live_cf.get("facts")
    if not isinstance(local_facts, dict) or not isinstance(live_facts, dict):
        discrepancies.append("Missing 'facts' dictionary in local or live companyfacts payload")
        return False, discrepancies

    live_has_facts = any(isinstance(v, dict) and len(v) > 0 for v in live_facts.values())
    local_has_facts = any(isinstance(v, dict) and len(v) > 0 for v in local_facts.values())
    if live_has_facts and not local_has_facts:
        discrepancies.append("Local companyfacts 'facts' dictionary is empty while live SEC EDGAR has taxonomy facts")
        return False, discrepancies

    local_entry_count = 0
    local_max_filed = ""
    total_mismatches = 0
    for tax, tags_map in local_facts.items():
        if not isinstance(tags_map, dict):
            continue
        live_tax = live_facts.get(tax)
        if not isinstance(live_tax, dict):
            total_mismatches += 1
            if len(discrepancies) < max_discrepancies:
                discrepancies.append(f"Taxonomy '{tax}' in local file not found in live EDGAR")
            continue
        for tag, tag_obj in tags_map.items():
            if not isinstance(tag_obj, dict):
                continue
            local_units = tag_obj.get("units")
            if not isinstance(local_units, dict):
                continue
            live_tag_obj = live_tax.get(tag)
            live_units = live_tag_obj.get("units") if isinstance(live_tag_obj, dict) else None
            if not isinstance(live_units, dict):
                total_mismatches += 1
                if len(discrepancies) < max_discrepancies:
                    discrepancies.append(f"Tag {tax}:{tag} in local file not found in live EDGAR")
                continue
            for ukey, local_entries in local_units.items():
                if not isinstance(local_entries, list):
                    continue
                live_entries = live_units.get(ukey)
                if not isinstance(live_entries, list):
                    total_mismatches += 1
                    if len(discrepancies) < max_discrepancies:
                        discrepancies.append(f"Unit {tax}:{tag}[{ukey}] in local file not found in live EDGAR")
                    continue
                live_idx: dict[tuple[str, str, str, str], list[Any]] = {}
                for le in live_entries:
                    if not isinstance(le, dict):
                        continue
                    lk = (
                        str(le.get("start") or "")[:10],
                        str(le.get("end") or "")[:10],
                        str(le.get("form") or "").upper(),
                        str(le.get("filed") or "")[:10],
                    )
                    live_idx.setdefault(lk, []).append(le.get("val"))

                for loc_e in local_entries:
                    if not isinstance(loc_e, dict):
                        continue
                    local_entry_count += 1
                    filed_s = str(loc_e.get("filed") or "")[:10]
                    if len(filed_s) == 10 and filed_s[4:5] == "-" and filed_s[7:8] == "-":
                        if filed_s > local_max_filed:
                            local_max_filed = filed_s
                    lk = (
                        str(loc_e.get("start") or "")[:10],
                        str(loc_e.get("end") or "")[:10],
                        str(loc_e.get("form") or "").upper(),
                        filed_s,
                    )
                    loc_val = loc_e.get("val")
                    live_vals = live_idx.get(lk)
                    matched = False
                    if live_vals is not None:
                        for lv in live_vals:
                            if _vals_match_integrity(loc_val, lv):
                                matched = True
                                break
                    if not matched:
                        total_mismatches += 1
                        if len(discrepancies) < max_discrepancies:
                            discrepancies.append(
                                f"{tax}:{tag}[{ukey}] (form={lk[2]}, end={lk[1]}, filed={lk[3]}): "
                                f"local={loc_val!r} vs live={live_vals!r}"
                            )

    if live_has_facts and local_entry_count == 0:
        total_mismatches += 1
        if len(discrepancies) < max_discrepancies:
            discrepancies.append("Local companyfacts contains zero fact entries while live SEC EDGAR has taxonomy facts")
        return False, discrepancies

    # Completeness check: verify core financial annual entries in live EDGAR filed <= local_max_filed
    # were not pruned/omitted from local_cf (genuinely newer filings filed > local_max_filed are allowed).
    for tax, live_tags_map in live_facts.items():
        if not isinstance(live_tags_map, dict):
            continue
        local_tax = local_facts.get(tax)
        for tag in _INTEGRITY_CORE_TAGS:
            live_tag_obj = live_tags_map.get(tag)
            if not isinstance(live_tag_obj, dict):
                continue
            live_units = live_tag_obj.get("units")
            if not isinstance(live_units, dict):
                continue
            local_tag_obj = local_tax.get(tag) if isinstance(local_tax, dict) else None
            local_units = local_tag_obj.get("units") if isinstance(local_tag_obj, dict) else None
            for ukey, live_entries in live_units.items():
                if not isinstance(live_entries, list):
                    continue
                local_entries = local_units.get(ukey) if isinstance(local_units, dict) else None
                local_idx: dict[tuple[str, str, str, str], list[Any]] = {}
                if isinstance(local_entries, list):
                    for loc_e in local_entries:
                        if not isinstance(loc_e, dict):
                            continue
                        lk = (
                            str(loc_e.get("start") or "")[:10],
                            str(loc_e.get("end") or "")[:10],
                            str(loc_e.get("form") or "").upper(),
                            str(loc_e.get("filed") or "")[:10],
                        )
                        local_idx.setdefault(lk, []).append(loc_e.get("val"))
                for le in live_entries:
                    if not isinstance(le, dict):
                        continue
                    form_s = str(le.get("form") or "").upper()
                    filed_s = str(le.get("filed") or "")[:10]
                    if form_s not in _INTEGRITY_ANNUAL_FORMS or not filed_s:
                        continue
                    if local_max_filed and filed_s > local_max_filed:
                        continue
                    lk = (
                        str(le.get("start") or "")[:10],
                        str(le.get("end") or "")[:10],
                        form_s,
                        filed_s,
                    )
                    lv = le.get("val")
                    loc_vals = local_idx.get(lk)
                    found = bool(loc_vals is not None and any(_vals_match_integrity(v, lv) for v in loc_vals))
                    if not found:
                        total_mismatches += 1
                        if len(discrepancies) < max_discrepancies:
                            discrepancies.append(
                                f"Missing historical annual fact in local file: {tax}:{tag}[{ukey}] "
                                f"(form={form_s}, end={lk[1]}, filed={filed_s}, live={lv!r})"
                            )

    if total_mismatches > len(discrepancies):
        discrepancies.append(f"... and {total_mismatches - len(discrepancies)} additional discrepancy(ies)")
    return total_mismatches == 0, discrepancies


class SecClient:
    """Reads local SEC companyfacts/submissions JSON caches with optional rate-limited EDGAR fallback."""

    def __init__(
        self,
        cache_dir: Path,
        *,
        offline: bool = False,
        use_disk_cache: bool = False,
        refresh_cache: bool = False,
        timeout: int = 20,
    ) -> None:
        self.cache_dir = cache_dir / "sec"
        self.offline = offline
        self.use_disk_cache = use_disk_cache
        self.refresh_cache = refresh_cache
        self.timeout = timeout
        self.cache_used = False
        self._ticker_cik_cache: dict[str, str] | None = None
        self._lock = threading.Lock()

    def _can_read_disk_cache(self) -> bool:
        return (not self.offline) or self.use_disk_cache

    def _user_agent(self) -> str | None:
        ua = os.environ.get("SEC_EDGAR_USER_AGENT", "").strip()
        return ua or None

    def _fetch_json(self, url: str) -> tuple[dict[str, Any] | None, str | None]:
        if self.offline:
            return None, "Offline mode enabled; skipping live SEC EDGAR fetch."
        ua = self._user_agent()
        if not ua:
            return (
                None,
                "SEC_EDGAR_USER_AGENT environment variable is required for live SEC EDGAR fetches.",
            )
        headers = {"User-Agent": ua, "Accept-Encoding": "gzip, deflate"}
        backoff = 0.5
        for attempt in range(4):
            _SEC_RATE_LIMITER.wait()
            try:
                resp = requests.get(url, headers=headers, timeout=self.timeout)
            except requests.RequestException as exc:
                if attempt == 3:
                    return None, f"SEC EDGAR request failed ({url}): {exc}"
                time.sleep(backoff)
                backoff *= 2
                continue
            if resp.status_code == 200:
                try:
                    return resp.json(), None
                except ValueError as exc:
                    return None, f"Invalid JSON from SEC EDGAR ({url}): {exc}"
            if resp.status_code in (429, 500, 502, 503, 504):
                if attempt == 3:
                    return None, f"SEC EDGAR returned HTTP {resp.status_code} ({url})"
                time.sleep(backoff)
                backoff *= 2
                continue
            return None, f"SEC EDGAR returned HTTP {resp.status_code} ({url})"
        return None, f"SEC EDGAR fetch exhausted retries ({url})"

    def _load_ticker_cik_map(self) -> tuple[dict[str, str], str | None]:
        with self._lock:
            if self._ticker_cik_cache is not None and not self.refresh_cache:
                return self._ticker_cik_cache, None

            cache_file = self.cache_dir / "company_tickers.json"
            raw: dict[str, Any] | None = None
            err: str | None = None
            if self._can_read_disk_cache() and cache_file.is_file() and not self.refresh_cache:
                try:
                    raw = json.loads(cache_file.read_text(encoding="utf-8"))
                    self.cache_used = True
                except (OSError, json.JSONDecodeError):
                    raw = None
            if raw is None:
                raw, err = self._fetch_json(SEC_COMPANY_TICKERS_URL)
                if raw is not None:
                    try:
                        _atomic_write_json(cache_file, raw)
                    except OSError:
                        pass

            mapping: dict[str, str] = {}
            if isinstance(raw, dict):
                for entry in raw.values():
                    if isinstance(entry, dict) and entry.get("ticker") and entry.get("cik_str") is not None:
                        t = str(entry["ticker"]).upper()
                        cik = str(entry["cik_str"]).zfill(10)
                        mapping[t] = cik
            self._ticker_cik_cache = mapping
            return mapping, err

    def resolve_cik(
        self,
        ticker: str,
        *,
        local_companyfacts: Path | None = None,
        local_submissions: Path | None = None,
        manifest: dict[str, Any] | None = None,
        preferred_cik: str | None = None,
        prefer_live: bool = False,
    ) -> tuple[str | None, str | None]:
        # Security boundary: NEVER trust manifest["cik"] to select or override an issuer's CIK.
        _ = manifest
        if preferred_cik:
            return str(preferred_cik).strip().zfill(10), None
        if not prefer_live:
            for p in (local_submissions, local_companyfacts):
                if p and p.is_file():
                    try:
                        data = json.loads(p.read_text(encoding="utf-8"))
                        cik = data.get("cik") if isinstance(data, dict) else None
                        if cik is not None and str(cik).strip():
                            return str(cik).strip().zfill(10), None
                    except (OSError, json.JSONDecodeError):
                        continue
        mapping, err = self._load_ticker_cik_map()
        t_up = ticker.upper()
        if t_up in mapping:
            return mapping[t_up], None
        alt = t_up.replace(".", "-")
        if alt in mapping:
            return mapping[alt], None
        return None, err or f"Unable to resolve SEC CIK for ticker {ticker}."

    @staticmethod
    def _select_primary_path(
        local_path: Path | None,
        local_paths: list[Path] | None,
        cik: str | None,
    ) -> tuple[Path | None, list[Path]]:
        """Pick primary local SEC file matching *cik* (or local_path) and return (primary, others).

        When *cik* is provided, ONLY a candidate whose JSON 'cik' field explicitly matches *cik*
        is accepted as primary; non-matching or missing-CIK files are returned in *others* and
        never silently adopted as primary.
        """
        candidates: list[Path] = []
        seen: set[Path] = set()
        for p in ([local_path] if local_path else []) + list(local_paths or []):
            if p and p.is_file():
                rp = p.resolve()
                if rp not in seen:
                    seen.add(rp)
                    candidates.append(p)
        if not candidates:
            return None, []
        primary: Path | None = None
        if cik:
            norm_cik = str(cik).strip().zfill(10)
            unpadded = norm_cik.lstrip("0") or "0"
            cik_verified: list[Path] = []
            for p in candidates:
                try:
                    d = json.loads(p.read_text(encoding="utf-8"))
                    raw_cik = d.get("cik") if isinstance(d, dict) else None
                    if raw_cik is not None and str(raw_cik).strip() and str(raw_cik).strip().zfill(10) == norm_cik:
                        cik_verified.append(p)
                except (OSError, json.JSONDecodeError):
                    continue
            for p in cik_verified:
                if norm_cik in p.name or (len(unpadded) >= 5 and unpadded in p.name):
                    primary = p
                    break
            if primary is None and cik_verified:
                primary = cik_verified[0]
            if primary is None:
                return None, candidates
        else:
            primary = candidates[0]
        others = [p for p in candidates if p.resolve() != primary.resolve()]
        return primary, others

    def fetch_live_companyfacts(
        self,
        cik: str,
    ) -> tuple[dict[str, Any] | None, str, str | None]:
        """Fetch SEC EDGAR companyfacts for *cik*, strictly ignoring local committed data/ files.

        Uses the external disk cache under ``<cache_dir>/sec/CIK{cik}_companyfacts.json`` when
        online and ``not self.refresh_cache`` (keeping repeated runs fast and polite to SEC EDGAR),
        while ``--refresh-cache`` always forces a fresh HTTP pull from SEC EDGAR.
        """
        norm_cik = str(cik).strip().zfill(10)
        url = SEC_COMPANYFACTS_URL.format(cik=norm_cik)
        if self.offline:
            return None, url, "Offline mode enabled; skipping live SEC EDGAR fetch."

        cache_file = self.cache_dir / f"CIK{norm_cik}_companyfacts.json"
        if self._can_read_disk_cache() and cache_file.is_file() and not self.refresh_cache:
            try:
                cached = json.loads(cache_file.read_text(encoding="utf-8"))
                if isinstance(cached, dict) and "facts" in cached:
                    raw_c = cached.get("cik")
                    norm_c = str(raw_c).strip().zfill(10) if raw_c is not None and str(raw_c).strip() else ""
                    if norm_c == norm_cik:
                        with self._lock:
                            self.cache_used = True
                        return cached, f"{url} (cached: {cache_file})", None
            except (OSError, json.JSONDecodeError):
                pass

        data, err = self._fetch_json(url)
        if data is not None:
            try:
                _atomic_write_json(cache_file, data)
            except OSError:
                pass
            return data, url, None
        return None, url, err

    def load_companyfacts(
        self,
        ticker: str,
        *,
        local_path: Path | None = None,
        local_paths: list[Path] | None = None,
        cik: str | None = None,
        allowed_predecessor_ciks: tuple[str, ...] | list[str] | set[str] | None = None,
        ignored_extra_files: list[str] | None = None,
    ) -> tuple[dict[str, Any] | None, str, str | None]:
        """Return (companyfacts_dict, source_label, error_message)."""
        primary_path, other_paths = self._select_primary_path(local_path, local_paths, cik)
        norm_expected_cik = str(cik).strip().zfill(10) if cik and str(cik).strip() else None

        def _record_ignored(paths_to_ignore: list[Path]) -> None:
            if ignored_extra_files is None:
                return
            for op in paths_to_ignore:
                try:
                    odata = json.loads(op.read_text(encoding="utf-8"))
                    raw_ocik = odata.get("cik") if isinstance(odata, dict) else None
                    norm_ocik = (
                        str(raw_ocik).strip().zfill(10)
                        if raw_ocik is not None and str(raw_ocik).strip()
                        else "missing"
                    )
                    ignored_extra_files.append(f"{op.name} (cik={norm_ocik})")
                except (OSError, json.JSONDecodeError):
                    ignored_extra_files.append(f"{op.name} (unreadable)")

        if primary_path is None and other_paths:
            _record_ignored(other_paths)

        if primary_path and primary_path.is_file() and not self.refresh_cache:
            try:
                data = json.loads(primary_path.read_text(encoding="utf-8"))
                if isinstance(data, dict) and "facts" in data:
                    raw_data_cik = data.get("cik")
                    norm_data_cik = (
                        str(raw_data_cik).strip().zfill(10)
                        if raw_data_cik is not None and str(raw_data_cik).strip()
                        else None
                    )
                    if norm_expected_cik is not None and norm_data_cik != norm_expected_cik:
                        _record_ignored([primary_path] + other_paths)
                    else:
                        allowed_ciks: set[str] = set()
                        raw_primary_cik = norm_expected_cik if norm_expected_cik is not None else norm_data_cik
                        if raw_primary_cik is not None:
                            allowed_ciks.add(raw_primary_cik)
                        for pc in allowed_predecessor_ciks or ():
                            if pc and str(pc).strip():
                                allowed_ciks.add(str(pc).strip().zfill(10))

                        predecessors: list[dict[str, Any]] = []
                        merged_names: list[str] = []
                        for op in other_paths:
                            try:
                                odata = json.loads(op.read_text(encoding="utf-8"))
                                if isinstance(odata, dict) and "facts" in odata:
                                    raw_ocik = odata.get("cik")
                                    norm_ocik = (
                                        str(raw_ocik).strip().zfill(10)
                                        if raw_ocik is not None and str(raw_ocik).strip()
                                        else None
                                    )
                                    if norm_ocik is not None and norm_ocik in allowed_ciks:
                                        predecessors.append(odata)
                                        merged_names.append(op.name)
                                    elif ignored_extra_files is not None:
                                        ignored_extra_files.append(f"{op.name} (cik={norm_ocik or 'missing'})")
                            except (OSError, json.JSONDecodeError):
                                if ignored_extra_files is not None:
                                    ignored_extra_files.append(f"{op.name} (unreadable)")
                                continue
                        if predecessors:
                            data = merge_companyfacts(data, predecessors)
                            return data, f"{primary_path} (+merged: {', '.join(merged_names)})", None
                        return data, str(primary_path), None
            except (OSError, json.JSONDecodeError) as exc:
                return None, str(primary_path), f"Failed to parse local companyfacts '{primary_path}': {exc}"

        resolved_cik = norm_expected_cik
        if not resolved_cik:
            resolved_cik, err = self.resolve_cik(ticker, local_companyfacts=primary_path)
            if not resolved_cik:
                return None, "sec_edgar", err

        cache_file = self.cache_dir / f"CIK{resolved_cik}_companyfacts.json"
        if self._can_read_disk_cache() and cache_file.is_file() and not self.refresh_cache:
            try:
                data = json.loads(cache_file.read_text(encoding="utf-8"))
                if isinstance(data, dict) and "facts" in data:
                    with self._lock:
                        self.cache_used = True
                    return data, str(cache_file), None
            except (OSError, json.JSONDecodeError):
                pass

        url = SEC_COMPANYFACTS_URL.format(cik=resolved_cik)
        data, err = self._fetch_json(url)
        if data is not None:
            try:
                _atomic_write_json(cache_file, data)
            except OSError:
                pass
            return data, url, None
        return None, url, err

    def load_submissions(
        self,
        ticker: str,
        *,
        local_path: Path | None = None,
        local_paths: list[Path] | None = None,
        cik: str | None = None,
    ) -> tuple[dict[str, Any] | None, str, str | None]:
        """Return (submissions_dict, source_label, error_message)."""
        primary_path, _ = self._select_primary_path(local_path, local_paths, cik)
        if primary_path and primary_path.is_file() and not self.refresh_cache:
            try:
                data = json.loads(primary_path.read_text(encoding="utf-8"))
                if isinstance(data, dict):
                    return data, str(primary_path), None
            except (OSError, json.JSONDecodeError) as exc:
                return None, str(primary_path), f"Failed to parse local submissions '{primary_path}': {exc}"

        resolved_cik = cik
        if not resolved_cik:
            resolved_cik, err = self.resolve_cik(ticker, local_submissions=primary_path)
            if not resolved_cik:
                return None, "sec_edgar", err

        cache_file = self.cache_dir / f"CIK{resolved_cik}_submissions.json"
        if self._can_read_disk_cache() and cache_file.is_file() and not self.refresh_cache:
            try:
                data = json.loads(cache_file.read_text(encoding="utf-8"))
                if isinstance(data, dict):
                    with self._lock:
                        self.cache_used = True
                    return data, str(cache_file), None
            except (OSError, json.JSONDecodeError):
                pass

        url = SEC_SUBMISSIONS_URL.format(cik=resolved_cik)
        data, err = self._fetch_json(url)
        if data is not None:
            try:
                _atomic_write_json(cache_file, data)
            except OSError:
                pass
            return data, url, None
        return None, url, err

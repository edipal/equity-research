#!/usr/bin/env python3
# Independent implementation for Google Antigravity, licensed under the Apache License, Version 2.0.
"""Shared low-memory Excel formula and error scanning helpers.

Used by both ``scripts/recalc_xlsx.py`` and
``.agents/skills/dcf-model/scripts/validate_dcf.py`` so formula detection,
What-If data table detection, uncached-value checks, and error classification
stay strictly consistent across all QA tools.
"""

from __future__ import annotations

import io
import itertools
import os
import posixpath
import re
import zipfile
import zlib
from collections.abc import Iterable
from pathlib import Path
from typing import Any
from xml.etree import ElementTree as ET

EXCEL_ERRORS = ("#REF!", "#DIV/0!", "#VALUE!", "#NAME?", "#N/A", "#NUM!", "#NULL!")
OOXML_ZIP_SUFFIXES = (".xlsx", ".xlsm", ".xltx", ".xltm")
EXCEL_MAX_ROW = 1_048_576
EXCEL_MAX_COL = 16_384  # XFD
STRING_LITERAL_RE = re.compile(r'"(?:""|[^"])*"')
SINGLE_CELL_REF_RE = re.compile(r"^\$?[A-Za-z]{1,3}\$?[1-9][0-9]*$")
UNQUOTED_SHEET_REF_RE = re.compile(r"^[^\s!'\"()+\-*/=<>&^%,:;\[\]?\\#{}~@$`|]+$")


class WorkbookLoadError(RuntimeError):
    """Raised when an Excel workbook cannot be opened or parsed by openpyxl."""


def is_data_table_formula(val) -> bool:
    """Return True if *val* is an openpyxl DataTableFormula (<f t="dataTable">)."""
    return type(val).__name__ == "DataTableFormula" or getattr(val, "t", None) == "dataTable"


def extract_formula_text(val_f: Any, data_type: str | None = None) -> str | None:
    """Extract formula text from standard strings, ArrayFormula, and DataTableFormula objects.

    When *data_type* is supplied (e.g. ``cell.data_type`` from openpyxl), plain string values
    starting with ``"="`` are only treated as formulas when ``data_type == "f"``, preventing
    text cells (``data_type`` in ``("s", "str", "inlineStr", ...)``) from being misclassified
    as formulas.
    """
    if isinstance(val_f, str):
        if data_type is not None and data_type != "f":
            return None
        return val_f if val_f.startswith("=") else None
    if type(val_f).__name__ == "ArrayFormula":
        text = getattr(val_f, "text", None)
        if isinstance(text, str) and text:
            return text if text.startswith("=") else f"={text}"
        return None
    if is_data_table_formula(val_f):
        r1 = getattr(val_f, "r1", None) or ""
        r2 = getattr(val_f, "r2", None) or ""
        return f"=TABLE({r1},{r2})"
    return None


def detect_cell_error(
    cell_v,
    val_f,
    formula_data_type: str | None = None,
) -> str | None:
    """Return Excel error token for a cell without false-positiving on prose, text cells, or quoted literals.

    Checks cached error values first:
    - Any cell with Excel error type (``data_type == "e"``) is always flagged.
    - For formula cells (``formula_text is not None``), a cached string matching an exact
      Excel error token is also flagged.
    - Plain non-formula text cells (``formula_text is None`` and ``data_type != "e"``)
      containing literal strings such as ``"#N/A"`` or ``"== Notes: old link was #REF! =="``
      are NOT flagged as formula errors.

    When the cached result is not an error, only scans stripped formula text for ``#REF!``
    (a broken reference is always a static formula error, whereas ``#N/A`` or other error
    tokens inside live branches such as ``=IF(ISBLANK(B5),#N/A,B5)`` are valid when the
    evaluated cached value is non-error).
    """
    val_v = cell_v.value if cell_v is not None else None
    formula_text = extract_formula_text(val_f, data_type=formula_data_type)

    # 1. Cached error value (Excel error data_type, or exact error token cached on a formula cell)
    if getattr(cell_v, "data_type", None) == "e":
        return str(val_v) if val_v is not None else "#ERROR!"
    if formula_text is not None and isinstance(val_v, str) and val_v in EXCEL_ERRORS:
        return val_v

    # 2. Static broken reference (#REF!) inside formula text (ignoring double-quoted string literals)
    if formula_text is not None:
        stripped_formula = STRING_LITERAL_RE.sub("", formula_text)
        if "#REF!" in stripped_formula:
            return "#REF!"

    return None


def is_uncached_formula(cell_v, formula_text: str | None) -> bool:
    """Return True when a formula cell has no cached result (preserving cached empty strings)."""
    if formula_text is None:
        return False
    if cell_v is None:
        return True
    val_v = cell_v.value
    # Excel/LibreOffice store cached empty-string formula outputs as <c t="str"><v/></c>,
    # which openpyxl loads as value=None with data_type='str'. Error-typed cells (data_type='e')
    # also carry a cached error type rather than a missing cache.
    return val_v is None and getattr(cell_v, "data_type", None) not in ("s", "str", "e")


def _local_tag(tag: str) -> str:
    return tag.rsplit("}", 1)[-1] if "}" in tag else tag


def _sheet_titles_by_xml_path(zf: zipfile.ZipFile) -> dict[str, str]:
    """Map OOXML worksheet zip paths (e.g. 'xl/worksheets/sheet1.xml') to sheet titles."""
    mapping: dict[str, str] = {}
    if "xl/workbook.xml" not in zf.namelist() or "xl/_rels/workbook.xml.rels" not in zf.namelist():
        return mapping
    rels_root = ET.fromstring(zf.read("xl/_rels/workbook.xml.rels"))
    rel_targets: dict[str, str] = {}
    for rel in rels_root:
        if _local_tag(rel.tag) != "Relationship":
            continue
        rid = rel.attrib.get("Id")
        target = rel.attrib.get("Target")
        if rid and target:
            norm = posixpath.normpath(posixpath.join("xl", target.lstrip("/")))
            if target.startswith("/"):
                norm = target.lstrip("/")
            rel_targets[rid] = norm

    wb_root = ET.fromstring(zf.read("xl/workbook.xml"))
    for elem in wb_root.iter():
        if _local_tag(elem.tag) != "sheet":
            continue
        name = elem.attrib.get("name")
        rid = None
        for attr_k, attr_v in elem.attrib.items():
            if _local_tag(attr_k) == "id":
                rid = attr_v
                break
        if name and rid and rid in rel_targets:
            mapping[rel_targets[rid]] = name
    return mapping


_SAFE_EXACT_PARTS = frozenset({
    "[content_types].xml",
    "_rels/.rels",
    "xl/workbook.xml",
    "xl/_rels/workbook.xml.rels",
    "xl/styles.xml",
    "xl/sharedstrings.xml",
    "xl/calcchain.xml",
})

_SAFE_PREFIX_PARTS = (
    "docprops/",
    "xl/theme/",
    "xl/printersettings/",
)

_SAFE_REGEX_PARTS = (
    re.compile(r"^xl/worksheets/sheet[^/]+\.xml$"),
    re.compile(r"^xl/worksheets/_rels/sheet[^/]+\.xml\.rels$"),
    # Standard Excel / LibreOffice legacy cell notes (xl/comments1.xml) and openpyxl (xl/comments/comment1.xml)
    re.compile(r"^xl/comments\d*\.xml$"),
    re.compile(r"^xl/_rels/comments\d*\.xml\.rels$"),
    re.compile(r"^xl/comments/comment\d*\.xml$"),
    re.compile(r"^xl/comments/_rels/comment\d*\.xml\.rels$"),
    # Legacy comment VML emitted by openpyxl / Excel / LibreOffice
    re.compile(r"^xl/drawings/(?:vml|comments)drawing\d*\.vml$"),
    re.compile(r"^xl/drawings/_rels/(?:vml|comments)drawing\d*\.vml\.rels$"),
    # Standard Excel tables (query-backed tables still have xl/queryTables/ & xl/connections.xml)
    re.compile(r"^xl/tables/table\d+\.xml$"),
    re.compile(r"^xl/tables/_rels/table\d+\.xml\.rels$"),
)

_LOSSY_WORKSHEET_EXT_URIS: dict[str, str] = {
    "{05C60535-1F16-4FD2-B633-F4F36F0B64E0}": "sparklines",
    "{78C0D931-6437-407D-A8EE-F0AAD7539E65}": "x14_conditional_formatting",
    "{CCE6A557-97BC-4B89-ADB6-D9C93CAAB3DF}": "x14_data_validation",
    "{A8765BA9-456A-4DAB-B4F3-ACF838C121DE}": "slicers_or_timelines",
    "{7E03D99C-DC04-49D9-9315-930204A7B6E9}": "slicers_or_timelines",
}


_DRAWING_XML_PART_RE = re.compile(r"^xl/drawings/[^/]+\.xml$")
_DRAWING_RELS_PART_RE = re.compile(r"^xl/drawings/_rels/[^/]+\.xml\.rels$")


def _is_safe_ooxml_part(low: str) -> bool:
    """Return True if a normalized lowercase OOXML zip member is known-safe for LibreOffice re-export."""
    if low in _SAFE_EXACT_PARTS:
        return True
    if low.startswith(_SAFE_PREFIX_PARTS):
        return True
    return any(pattern.match(low) for pattern in _SAFE_REGEX_PARTS)


def _is_empty_ooxml_root(stream, expected_root: str) -> bool:
    """Return True iff the XML stream parses cleanly with *expected_root* and zero child elements.

    Streams with ``ET.iterparse`` so large drawing/rels parts never buffer whole trees,
    and lets ``ET.ParseError`` propagate so callers fail closed on malformed XML.
    """
    root_seen = False
    is_empty = True
    for event, elem in ET.iterparse(stream, events=("start", "end")):
        if event == "start":
            if not root_seen:
                root_seen = True
                if _local_tag(elem.tag) != expected_root:
                    is_empty = False
            else:
                is_empty = False
        else:
            if (elem.text or "").strip():
                is_empty = False
            elem.clear()
    return root_seen and is_empty


def _detect_manifest_lossy_features(
    namelist: list[str],
) -> tuple[dict[str, set[str]], list[str], list[str]]:
    """Identify non-allowlisted OOXML archive parts that LibreOffice re-export can drop or alter.

    Uses an allowlist of known-safe core OOXML parts (worksheets, styles, sharedStrings,
    calcChain, themes, docProps, printerSettings, standard Excel tables, and legacy comment
    XML/VML) so unknown or newer Excel parts fail closed as ``unsupported_ooxml_parts`` instead
    of slipping past a denylist. Returns a mapping of ``category -> set[zip_member_path]``
    alongside non-VML ``xl/drawings/*.xml`` and ``xl/drawings/_rels/*.xml.rels`` entries for
    content inspection so empty LibreOffice AutoFilter ``<xdr:wsDr/>`` stubs do not trigger
    false positives while non-empty drawings still fail closed.
    """
    feature_details: dict[str, set[str]] = {}
    drawing_xml_entries: list[str] = []
    drawing_rels_entries: list[str] = []
    for name in namelist:
        if not name or name.endswith("/"):
            continue
        low = name.replace("\\", "/").lstrip("/").lower()
        if not low or _is_safe_ooxml_part(low):
            continue
        if _DRAWING_XML_PART_RE.match(low):
            drawing_xml_entries.append(name)
            continue
        if _DRAWING_RELS_PART_RE.match(low):
            drawing_rels_entries.append(name)
            continue
        if low.startswith(("xl/charts/", "xl/chartsheets/")):
            category = "charts"
        elif low.startswith(("xl/pivottables/", "xl/pivotcache/")):
            category = "pivot_tables"
        elif low.startswith(
            ("xl/slicers/", "xl/slicercaches/", "xl/timelines/", "xl/timelinecaches/")
        ):
            category = "slicers_or_timelines"
        elif low.startswith("xl/drawings/"):
            category = "drawings_or_shapes"
        elif low.startswith(("xl/ctrlprops/", "xl/activex/")):
            category = "form_or_activex_controls"
        elif low.startswith(("xl/threadedcomments/", "xl/persons/")):
            category = "threaded_comments"
        elif (
            low in ("xl/connections.xml", "xl/_rels/connections.xml.rels")
            or low.startswith(("xl/querytables/", "xl/model/", "customxml/"))
        ):
            category = "connections_or_power_query"
        elif low.startswith(("xl/media/", "xl/embeddings/")):
            category = "embedded_media_or_objects"
        elif (
            low in ("xl/metadata.xml", "xl/_rels/metadata.xml.rels")
            or low.startswith("xl/richdata/")
        ):
            category = "excel_metadata_or_rich_data"
        elif low.startswith("xl/externallinks/"):
            category = "external_links"
        elif (
            low in ("xl/vbaproject.bin", "xl/vbadata.xml")
            or low.endswith(("/vbaproject.bin", "/vbadata.xml"))
            or low.startswith(("xl/vbaproject", "xl/vbadata", "xl/macrosheets/", "xl/dialogsheets/"))
        ):
            category = "vba_macros"
        else:
            category = "unsupported_ooxml_parts"
        feature_details.setdefault(category, set()).add(name)
    return feature_details, drawing_xml_entries, drawing_rels_entries


def inspect_workbook_xml(xlsx_path: Path) -> dict[str, Any]:
    """Inspect OOXML worksheets and archive manifest in a single low-memory streaming XML pass.

    Returns a dictionary with:
        - ``"data_tables"``: list of Excel What-If data table locations (``Sheet!ref``).
        - ``"uncached_formulas"``: count of formula ``<c>`` cells lacking a cached
          ``<v>`` value (treating ``<c t="str|s"><f>...</f><v/></c>`` as a cached empty
          string; matches ``is_uncached_formula()`` for standard Excel/LibreOffice/openpyxl
          OOXML output, while conservatively counting malformed ``t="str"``/``t="e"``
          formula cells with no ``<v>`` element as uncached), or ``None`` for non-OOXML
          legacy formats such as ``.xls``.
        - ``"lossy_features"``: sorted list of non-allowlisted OOXML parts and worksheet
          ``<extLst>`` extension categories that LibreOffice re-export can drop or alter
          (e.g., ``charts``, ``connections_or_power_query``, ``drawings_or_shapes``,
          ``embedded_media_or_objects``, ``excel_metadata_or_rich_data``,
          ``external_links``, ``form_or_activex_controls``, ``pivot_tables``,
          ``slicers_or_timelines``, ``sparklines``, ``threaded_comments``,
          ``unsupported_ooxml_parts``, ``vba_macros``, ``worksheet_extensions``,
          ``x14_conditional_formatting``, ``x14_data_validation``).
        - ``"lossy_feature_details"``: dict mapping each flagged category in
          ``lossy_features`` to the sorted list of exact offending zip member paths or
          ``<sheet_xml>:<ext_uri>`` / ``<sheet_xml>:sparklineGroups`` /
          ``<sheet_xml>:<missing-uri>`` identifiers.
        - ``"lossy_features_inspected"``: ``True`` when the workbook is an OOXML archive
          whose manifest and worksheet XML were pre-inspected, or ``False`` for non-OOXML
          formats (e.g., ``.xls``, ``.ods``) that cannot be pre-inspected.

    Fails closed by raising ``WorkbookLoadError`` on corrupt OOXML archives or malformed XML.
    """
    if xlsx_path.suffix.lower() not in OOXML_ZIP_SUFFIXES:
        return {
            "data_tables": [],
            "uncached_formulas": None,
            "lossy_features": [],
            "lossy_feature_details": {},
            "lossy_features_inspected": False,
        }
    try:
        locations: list[str] = []
        uncached_formulas = 0
        with zipfile.ZipFile(xlsx_path, "r") as zf:
            namelist = zf.namelist()
            lossy_details, drawing_xml_entries, drawing_rels_entries = _detect_manifest_lossy_features(
                namelist
            )
            for entry in drawing_xml_entries:
                with zf.open(entry, "r") as stream:
                    if not _is_empty_ooxml_root(stream, "wsDr"):
                        lossy_details.setdefault("drawings_or_shapes", set()).add(entry)
            for entry in drawing_rels_entries:
                with zf.open(entry, "r") as stream:
                    if not _is_empty_ooxml_root(stream, "Relationships"):
                        lossy_details.setdefault("drawings_or_shapes", set()).add(entry)
            titles = _sheet_titles_by_xml_path(zf)
            sheet_entries = sorted(
                name
                for name in namelist
                if name.lower().startswith("xl/worksheets/") and name.lower().endswith(".xml")
            )
            for entry in sheet_entries:
                sheet_label = titles.get(entry, Path(entry).stem)
                with zf.open(entry, "r") as stream:
                    in_cell = False
                    ext_lst_depth = 0
                    current_cell_ref: str | None = None
                    current_cell_type = ""
                    cell_has_formula = False
                    cell_has_v = False
                    cell_v_text: str | None = None
                    for event, elem in ET.iterparse(stream, events=("start", "end")):
                        local = _local_tag(elem.tag)
                        if event == "start":
                            if local == "c":
                                in_cell = True
                                current_cell_ref = elem.attrib.get("r")
                                current_cell_type = elem.attrib.get("t", "")
                                cell_has_formula = False
                                cell_has_v = False
                                cell_v_text = None
                            elif in_cell and local == "f":
                                cell_has_formula = True
                                if elem.attrib.get("t") == "dataTable":
                                    ref = elem.attrib.get("ref") or current_cell_ref or "dataTable"
                                    locations.append(f"{sheet_label}!{ref}")
                            elif local == "extLst":
                                ext_lst_depth += 1
                            elif ext_lst_depth > 0 and local == "ext":
                                uri = (elem.attrib.get("uri") or "").strip().upper()
                                category = _LOSSY_WORKSHEET_EXT_URIS.get(
                                    uri, "worksheet_extensions"
                                )
                                uri_label = uri or "<missing-uri>"
                                lossy_details.setdefault(category, set()).add(
                                    f"{entry}:{uri_label}"
                                )
                            elif local == "sparklineGroups":
                                lossy_details.setdefault("sparklines", set()).add(
                                    f"{entry}:sparklineGroups"
                                )
                        else:
                            if local == "extLst" and ext_lst_depth > 0:
                                ext_lst_depth -= 1
                            elif in_cell and local == "v":
                                if not cell_has_v:
                                    cell_has_v = True
                                    cell_v_text = elem.text
                            elif local == "c":
                                if cell_has_formula:
                                    if cell_has_v and cell_v_text not in (None, ""):
                                        pass  # cached value present
                                    elif current_cell_type in ("str", "s") and cell_has_v:
                                        pass  # cached empty string ""
                                    else:
                                        uncached_formulas += 1
                                in_cell = False
                                current_cell_ref = None
                                current_cell_type = ""
                                cell_has_formula = False
                                cell_has_v = False
                                cell_v_text = None
                            elem.clear()
        return {
            "data_tables": locations,
            "uncached_formulas": uncached_formulas,
            "lossy_features": sorted(lossy_details),
            "lossy_feature_details": {
                category: sorted(details)
                for category, details in sorted(lossy_details.items())
            },
            "lossy_features_inspected": True,
        }
    except (
        zipfile.BadZipFile,
        ET.ParseError,
        KeyError,
        OSError,
        zlib.error,
        EOFError,
        RuntimeError,
    ) as exc:
        raise WorkbookLoadError(
            f"Failed to inspect workbook '{xlsx_path}' XML (What-If data tables / uncached formulas): {exc}"
        ) from exc


_CELL_COORD_RE = re.compile(r"^\$?([A-Za-z]{1,3})\$?([1-9][0-9]*)$")
_MC_IGNORABLE_ATTR = "{http://schemas.openxmlformats.org/markup-compatibility/2006}Ignorable"
_RESERVED_NS_PREFIX_RE = re.compile(r"^ns\d+$")


def _parse_a1_coord(coord: str) -> tuple[int, int] | None:
    """Parse an A1 cell coordinate (e.g. 'E3' or '$E$3') into (col_idx, row_idx)."""
    match = _CELL_COORD_RE.fullmatch(coord.strip())
    if not match:
        return None
    col_str, row_str = match.group(1), match.group(2)
    col_idx = 0
    for ch in col_str.upper():
        col_idx = col_idx * 26 + (ord(ch) - ord("A") + 1)
    row_idx = int(row_str)
    if not (1 <= row_idx <= EXCEL_MAX_ROW and 1 <= col_idx <= EXCEL_MAX_COL):
        return None
    return col_idx, row_idx


def _parse_a1_rect(ref: str) -> tuple[int, int, int, int] | None:
    """Parse an A1 cell or range ref ('E3' or 'E3:E5') into (min_col, min_row, max_col, max_row)."""
    parts = [part.strip() for part in ref.strip().split(":")]
    if len(parts) == 1:
        pt = _parse_a1_coord(parts[0])
        if pt is None:
            return None
        return pt[0], pt[1], pt[0], pt[1]
    if len(parts) == 2:
        p1 = _parse_a1_coord(parts[0])
        p2 = _parse_a1_coord(parts[1])
        if p1 is None or p2 is None:
            return None
        return min(p1[0], p2[0]), min(p1[1], p2[1]), max(p1[0], p2[0]), max(p1[1], p2[1])
    return None


def _collect_xml_namespaces(raw_bytes: bytes) -> list[tuple[str, str]]:
    """Collect ordered (prefix, uri) namespace declarations from an XML byte stream."""
    ns_pairs: list[tuple[str, str]] = []
    seen: set[tuple[str, str]] = set()
    for _, pair in ET.iterparse(io.BytesIO(raw_bytes), events=("start-ns",)):
        prefix, uri = pair
        key = (prefix, uri)
        if key not in seen:
            seen.add(key)
            ns_pairs.append(key)
    return ns_pairs


def _used_xml_namespace_uris(root: ET.Element) -> set[str]:
    """Return all namespace URIs referenced in element tags or attribute names under *root*."""
    uris: set[str] = set()
    for elem in root.iter():
        if elem.tag.startswith("{"):
            uris.add(elem.tag[1:].split("}", 1)[0])
        for attr_name in elem.attrib:
            if attr_name.startswith("{"):
                uris.add(attr_name[1:].split("}", 1)[0])
    return uris


def _serialize_xml_preserving_namespaces(root: ET.Element, raw_bytes: bytes) -> bytes:
    """Serialize *root* to UTF-8 XML preserving original namespace prefixes without global leaks."""
    registered_pairs: list[tuple[str, str]] = []
    seen_prefixes: set[str] = set()
    seen_uris: set[str] = set()
    for prefix, uri in _collect_xml_namespaces(raw_bytes):
        if _RESERVED_NS_PREFIX_RE.match(prefix):
            continue
        if prefix in seen_prefixes or uri in seen_uris:
            continue
        seen_prefixes.add(prefix)
        seen_uris.add(uri)
        registered_pairs.append((prefix, uri))

    if _MC_IGNORABLE_ATTR in root.attrib:
        prefix_to_uri = {prefix: uri for prefix, uri in registered_pairs if prefix}
        used_uris = _used_xml_namespace_uris(root)
        kept = [
            tok
            for tok in root.attrib[_MC_IGNORABLE_ATTR].split()
            if prefix_to_uri.get(tok) in used_uris
        ]
        if kept:
            root.attrib[_MC_IGNORABLE_ATTR] = " ".join(kept)
        else:
            del root.attrib[_MC_IGNORABLE_ATTR]

    ns_map = getattr(ET, "_namespace_map", None)
    saved_ns_map = dict(ns_map) if isinstance(ns_map, dict) else None
    try:
        for prefix, uri in registered_pairs:
            ET.register_namespace(prefix, uri)
        return ET.tostring(root, encoding="utf-8", xml_declaration=True)
    finally:
        if isinstance(ns_map, dict) and saved_ns_map is not None:
            ns_map.clear()
            ns_map.update(saved_ns_map)


def _paths_refer_to_same_file(a: Path, b: Path) -> bool:
    """Return True if *a* and *b* resolve to the same file (symlinks, hardlinks, case-insensitive FS)."""
    try:
        if a.resolve() == b.resolve():
            return True
    except OSError:
        if a == b:
            return True
    try:
        return a.exists() and b.exists() and os.path.samefile(a, b)
    except OSError:
        return False


def strip_workbook_data_tables(src_path: Path, dst_path: Path) -> list[str]:
    """Write an OOXML copy of *src_path* to *dst_path* with What-If data-table cells blanked.

    Removes every ``<c>`` cell's formula/value/type inside every ``<f t="dataTable" ref="...">``
    rectangle (preserving ``r`` and ``s`` style attributes so layout is unchanged), drops
    ``xl/calcChain.xml`` (and any dangling calcChain content-type/relationship references), and
    copies all other worksheets and non-data-table formulas verbatim.

    Returns the ordered list of stripped data-table locations (``Sheet!ref``), matching
    ``inspect_workbook_xml(src_path)["data_tables"]``. Raises ``WorkbookLoadError`` on non-OOXML
    inputs, same-file destinations, corrupt archives, or malformed XML without leaving a partial
    ``dst_path``.
    """
    if _paths_refer_to_same_file(src_path, dst_path):
        raise WorkbookLoadError(
            "Refusing to strip data tables in place: destination resolves to the source workbook."
        )
    if src_path.suffix.lower() not in OOXML_ZIP_SUFFIXES:
        raise WorkbookLoadError(
            f"strip_workbook_data_tables only supports OOXML workbooks "
            f"({', '.join(OOXML_ZIP_SUFFIXES)}), got '{src_path}'."
        )

    stripped_by_entry: dict[str, list[str]] = {}
    dst_write_started = False
    try:
        with zipfile.ZipFile(src_path, "r") as src_zf:
            infos = src_zf.infolist()
            titles = _sheet_titles_by_xml_path(src_zf)
            has_calc_chain = any(
                info.filename.replace("\\", "/").lstrip("/").lower() == "xl/calcchain.xml"
                for info in infos
            )

            with zipfile.ZipFile(dst_path, "w", compression=zipfile.ZIP_DEFLATED) as dst_zf:
                dst_write_started = True
                for info in infos:
                    name = info.filename
                    low = name.replace("\\", "/").lstrip("/").lower()
                    if low == "xl/calcchain.xml":
                        continue

                    raw_bytes = src_zf.read(name)
                    out_bytes = raw_bytes

                    if low.startswith("xl/worksheets/") and low.endswith(".xml"):
                        sheet_label = titles.get(name, Path(name).stem)
                        root = ET.fromstring(raw_bytes)
                        rects: list[tuple[int, int, int, int]] = []
                        direct_cells: set[int] = set()
                        entry_locs: list[str] = []

                        for elem in root.iter():
                            if _local_tag(elem.tag) != "c":
                                continue
                            cell_r = elem.attrib.get("r")
                            for child in elem:
                                if _local_tag(child.tag) == "f" and child.attrib.get("t") == "dataTable":
                                    dt_ref = child.attrib.get("ref") or cell_r or "dataTable"
                                    entry_locs.append(f"{sheet_label}!{dt_ref}")
                                    direct_cells.add(id(elem))
                                    raw_ref = child.attrib.get("ref")
                                    if raw_ref:
                                        parsed_rect = _parse_a1_rect(raw_ref)
                                        if parsed_rect is not None:
                                            rects.append(parsed_rect)
                                    if cell_r:
                                        parsed_pt = _parse_a1_coord(cell_r)
                                        if parsed_pt is not None:
                                            rects.append((parsed_pt[0], parsed_pt[1], parsed_pt[0], parsed_pt[1]))

                        if entry_locs:
                            stripped_by_entry[name] = entry_locs
                            for elem in root.iter():
                                if _local_tag(elem.tag) != "c":
                                    continue
                                in_dt = id(elem) in direct_cells
                                if not in_dt and rects:
                                    cell_r = elem.attrib.get("r")
                                    if cell_r:
                                        parsed_pt = _parse_a1_coord(cell_r)
                                        if parsed_pt is not None:
                                            c_idx, r_idx = parsed_pt
                                            for min_c, min_r, max_c, max_r in rects:
                                                if min_c <= c_idx <= max_c and min_r <= r_idx <= max_r:
                                                    in_dt = True
                                                    break
                                if in_dt:
                                    for child in list(elem):
                                        elem.remove(child)
                                    elem.text = None
                                    elem.attrib.pop("t", None)
                            out_bytes = _serialize_xml_preserving_namespaces(root, raw_bytes)
                    elif has_calc_chain and low == "[content_types].xml":
                        root = ET.fromstring(raw_bytes)
                        changed = False
                        for child in list(root):
                            if _local_tag(child.tag) == "Override":
                                part_name = (child.attrib.get("PartName") or "").strip().lstrip("/").lower()
                                if part_name == "xl/calcchain.xml":
                                    root.remove(child)
                                    changed = True
                        if changed:
                            out_bytes = _serialize_xml_preserving_namespaces(root, raw_bytes)
                    elif has_calc_chain and low == "xl/_rels/workbook.xml.rels":
                        root = ET.fromstring(raw_bytes)
                        changed = False
                        for child in list(root):
                            if _local_tag(child.tag) == "Relationship":
                                target = (child.attrib.get("Target") or "").strip()
                                if target:
                                    norm = (
                                        target.lstrip("/")
                                        if target.startswith("/")
                                        else posixpath.normpath(posixpath.join("xl", target))
                                    )
                                    if norm.lower() == "xl/calcchain.xml":
                                        root.remove(child)
                                        changed = True
                        if changed:
                            out_bytes = _serialize_xml_preserving_namespaces(root, raw_bytes)

                    dst_zf.writestr(name, out_bytes, compress_type=info.compress_type)
    except WorkbookLoadError:
        if dst_write_started:
            dst_path.unlink(missing_ok=True)
        raise
    except (
        zipfile.BadZipFile,
        ET.ParseError,
        KeyError,
        OSError,
        zlib.error,
        EOFError,
        RuntimeError,
    ) as exc:
        if dst_write_started:
            dst_path.unlink(missing_ok=True)
        raise WorkbookLoadError(
            f"Failed to strip What-If data tables from workbook '{src_path}': {exc}"
        ) from exc
    except BaseException:
        if dst_write_started:
            dst_path.unlink(missing_ok=True)
        raise

    stripped_locations: list[str] = []
    for entry in sorted(stripped_by_entry):
        stripped_locations.extend(stripped_by_entry[entry])
    return stripped_locations


def scan_workbook_formulas(
    xlsx_path: Path,
    *,
    capture_sheet_grids: bool = False,
    grid_sheet_names: Iterable[str] | None = None,
    capture_defined_names: bool = False,
) -> dict[str, Any]:
    """Scan all worksheets in lockstep using openpyxl read_only=True streaming mode.

    Returns a dictionary with:
        total_formulas, uncached_formulas, data_table_formulas, total_errors, error_summary.

    When *capture_sheet_grids* is True, also includes ``sheetnames`` (worksheet titles only,
    excluding chartsheets) and ``sheet_grids`` (sparse ``row -> col -> (value, coord)`` maps)
    collected during the same single streaming pass. Full grids are captured for all sheets
    when *grid_sheet_names* is ``None``, or only for sheets matching *grid_sheet_names*
    case-insensitively; non-target sheets referenced by captured single-cell defined names are
    point-captured (storing only the targeted ``(row, col)`` cells, or ``{}`` when blank).

    When *capture_defined_names* is True, also includes ``defined_names`` mapping workbook-
    and worksheet-scoped defined name strings to resolved single-cell ``(sheet_name, row, col)``
    tuples (precedence: workbook-global > DCF/WACC sheets > remaining sheets).
    """
    try:
        import openpyxl
        from openpyxl.utils import get_column_letter
        from openpyxl.utils.cell import coordinate_to_tuple
        from openpyxl.utils.exceptions import InvalidFileException
    except ImportError as exc:
        raise WorkbookLoadError(
            f"openpyxl is required: {exc}. Install with `pip install -r requirements.txt`."
        ) from exc

    wb_formulas = None
    wb_values = None
    try:
        wb_formulas = openpyxl.load_workbook(xlsx_path, data_only=False, read_only=True)
        wb_values = openpyxl.load_workbook(xlsx_path, data_only=True, read_only=True)
    except (
        zipfile.BadZipFile,
        InvalidFileException,
        ET.ParseError,
        KeyError,
        OSError,
        ValueError,
        AttributeError,
        TypeError,
        zlib.error,
        EOFError,
        RuntimeError,
    ) as exc:
        if wb_formulas is not None:
            wb_formulas.close()
        if wb_values is not None:
            wb_values.close()
        raise WorkbookLoadError(f"Failed to open workbook '{xlsx_path}': {exc}") from exc

    total_formulas = 0
    uncached_formulas = 0
    data_table_formulas = 0
    error_summary: dict[str, dict] = {}
    total_errors = 0
    sheetnames: list[str] = []
    sheet_grids: dict[str, dict[int, dict[int, tuple[Any, str]]]] = {}
    defined_names_map: dict[str, tuple[str, int, int]] = {}

    try:
        ws_v_by_title = {ws.title: ws for ws in wb_values.worksheets}
        title_by_lower = {ws.title.lower(): ws.title for ws in wb_values.worksheets}
        if capture_sheet_grids or capture_defined_names:
            sheetnames = [ws.title for ws in wb_values.worksheets]

        full_grid_sheets_lower: set[str] | None = (
            None if grid_sheet_names is None else {name.lower() for name in grid_sheet_names}
        )
        named_coords_by_sheet_lower: dict[str, set[tuple[int, int]]] = {}
        if capture_defined_names:
            resolved_names_lower: set[str] = set()

            def _collect_defined_names(dn_container, owner_sheet_title: str | None = None) -> None:
                if dn_container is None:
                    return
                for dn_name, dn in dn_container.items():
                    dn_lower = dn_name.lower()
                    if dn_lower in resolved_names_lower:
                        continue
                    attr_text = getattr(dn, "attr_text", None)
                    if not isinstance(attr_text, str):
                        continue
                    raw_ref = attr_text.strip()
                    if raw_ref.startswith("="):
                        raw_ref = raw_ref[1:].strip()
                    if not raw_ref or ":" in raw_ref or "[" in raw_ref or "]" in raw_ref:
                        continue
                    if "!" in raw_ref:
                        sheet_part, cell_part = raw_ref.rsplit("!", 1)
                        if not SINGLE_CELL_REF_RE.fullmatch(cell_part):
                            continue
                        if len(sheet_part) >= 2 and sheet_part[0] == "'" and sheet_part[-1] == "'":
                            inner_sheet = sheet_part[1:-1]
                            if not inner_sheet or "'" in inner_sheet.replace("''", ""):
                                continue
                            sheet_title = inner_sheet.replace("''", "'")
                        elif UNQUOTED_SHEET_REF_RE.fullmatch(sheet_part):
                            sheet_title = sheet_part
                        else:
                            continue
                    elif owner_sheet_title and SINGLE_CELL_REF_RE.fullmatch(raw_ref):
                        sheet_title = owner_sheet_title
                        cell_part = raw_ref
                    else:
                        continue

                    ref_clean = cell_part.replace("$", "").upper()
                    try:
                        r_idx, c_idx = coordinate_to_tuple(ref_clean)
                    except Exception:
                        continue
                    if not (1 <= r_idx <= EXCEL_MAX_ROW and 1 <= c_idx <= EXCEL_MAX_COL):
                        continue

                    canon_title = title_by_lower.get(sheet_title.lower())
                    if canon_title is None:
                        continue
                    defined_names_map[dn_name] = (canon_title, r_idx, c_idx)
                    resolved_names_lower.add(dn_lower)
                    canon_lower = canon_title.lower()
                    if full_grid_sheets_lower is not None and canon_lower not in full_grid_sheets_lower:
                        named_coords_by_sheet_lower.setdefault(canon_lower, set()).add((r_idx, c_idx))

            # Precedence: workbook-global > DCF/WACC sheet-scoped > other sheet-scoped
            _collect_defined_names(wb_values.defined_names)
            priority_sheets = [
                ws for ws in wb_values.worksheets if ws.title.lower() in ("dcf", "wacc")
            ]
            other_sheets = [
                ws for ws in wb_values.worksheets if ws.title.lower() not in ("dcf", "wacc")
            ]
            for ws in priority_sheets + other_sheets:
                _collect_defined_names(getattr(ws, "defined_names", None), owner_sheet_title=ws.title)

        for ws_f in wb_formulas.worksheets:
            sheet_name = ws_f.title
            ws_v = ws_v_by_title.get(sheet_name)
            if ws_v is None:
                continue

            # Reset cached <dimension> bounds so stale metadata never hides cells in read_only mode.
            ws_f.reset_dimensions()
            ws_v.reset_dimensions()

            sheet_lower = sheet_name.lower()
            capture_full_grid = capture_sheet_grids and (
                full_grid_sheets_lower is None or sheet_lower in full_grid_sheets_lower
            )
            target_coords = (
                named_coords_by_sheet_lower.get(sheet_lower)
                if (capture_sheet_grids and not capture_full_grid)
                else None
            )
            target_cols_by_row: dict[int, set[int]] | None = None
            if target_coords is not None:
                target_cols_by_row = {}
                for r_i, c_i in target_coords:
                    target_cols_by_row.setdefault(r_i, set()).add(c_i)

            current_grid: dict[int, dict[int, tuple[Any, str]]] | None = (
                {} if (capture_full_grid or target_coords is not None) else None
            )

            for row_idx, (row_f, row_v) in enumerate(
                itertools.zip_longest(ws_f.iter_rows(), ws_v.iter_rows(), fillvalue=()),
                start=1,
            ):
                if capture_full_grid:
                    row_target_cols: set[int] | None = None
                    row_map: dict[int, tuple[Any, str]] | None = {}
                elif target_cols_by_row is not None and row_idx in target_cols_by_row:
                    row_target_cols = target_cols_by_row[row_idx]
                    row_map = {}
                else:
                    row_target_cols = None
                    row_map = None

                for col_idx, (cell_f, cell_v) in enumerate(
                    itertools.zip_longest(row_f, row_v, fillvalue=None),
                    start=1,
                ):
                    val_f = cell_f.value if cell_f is not None else None
                    data_type_f = getattr(cell_f, "data_type", None) if cell_f is not None else None
                    formula_text = extract_formula_text(val_f, data_type=data_type_f)
                    if formula_text is not None:
                        total_formulas += 1
                        if is_data_table_formula(val_f):
                            data_table_formulas += 1
                        if is_uncached_formula(cell_v, formula_text):
                            uncached_formulas += 1

                    err = detect_cell_error(cell_v, val_f, formula_data_type=data_type_f)
                    if err is not None:
                        coord = (
                            getattr(cell_f, "coordinate", None)
                            or getattr(cell_v, "coordinate", None)
                            or f"{get_column_letter(col_idx)}{row_idx}"
                        )
                        total_errors += 1
                        bucket = error_summary.setdefault(err, {"count": 0, "locations": []})
                        bucket["count"] += 1
                        bucket["locations"].append(f"{sheet_name}!{coord}")

                    if (
                        row_map is not None
                        and (row_target_cols is None or col_idx in row_target_cols)
                        and cell_v is not None
                        and cell_v.value is not None
                    ):
                        coord_v = (
                            getattr(cell_v, "coordinate", None)
                            or f"{get_column_letter(col_idx)}{row_idx}"
                        )
                        row_map[col_idx] = (cell_v.value, coord_v)

                if current_grid is not None and row_map:
                    current_grid[row_idx] = row_map

            if current_grid is not None:
                sheet_grids[sheet_name] = current_grid
    except (
        zipfile.BadZipFile,
        ET.ParseError,
        KeyError,
        OSError,
        ValueError,
        AttributeError,
        TypeError,
        zlib.error,
        EOFError,
        RuntimeError,
    ) as exc:
        raise WorkbookLoadError(f"Failed to scan workbook '{xlsx_path}': {exc}") from exc
    finally:
        wb_formulas.close()
        wb_values.close()

    result: dict[str, Any] = {
        "total_formulas": total_formulas,
        "uncached_formulas": uncached_formulas,
        "data_table_formulas": data_table_formulas,
        "total_errors": total_errors,
        "error_summary": error_summary,
    }
    if capture_sheet_grids:
        result["sheetnames"] = sheetnames
        result["sheet_grids"] = sheet_grids
    if capture_defined_names:
        result["defined_names"] = defined_names_map
    return result

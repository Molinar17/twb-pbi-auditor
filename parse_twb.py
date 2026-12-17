#!/usr/bin/env python3
"""Deterministic Tableau (.twb / .twbx) -> Power BI Migration Auditor.

Standard-library-only XML parser that extracts structured metadata, connections,
custom SQL, parameters, calculated fields (with LOD, table-calc, parameter, and
orphan/unused detection), worksheets, dashboards, and a rule-based Power BI
migration complexity score.
"""

from __future__ import annotations

import argparse
import json
import re
import sys
import xml.etree.ElementTree as ET
import zipfile
from pathlib import Path
from typing import Any


# Tableau table calculation function names (matched before '(')
TABLE_CALC_FUNCTIONS = (
    "WINDOW_SUM",
    "WINDOW_AVG",
    "WINDOW_MIN",
    "WINDOW_MAX",
    "WINDOW_COUNT",
    "WINDOW_MEDIAN",
    "WINDOW_STDEV",
    "WINDOW_STDEVP",
    "WINDOW_VAR",
    "WINDOW_VARP",
    "WINDOW_PERCENTILE",
    "WINDOW_CORR",
    "WINDOW_COVAR",
    "WINDOW_COVARP",
    "RUNNING_SUM",
    "RUNNING_AVG",
    "RUNNING_MIN",
    "RUNNING_MAX",
    "RUNNING_COUNT",
    "LOOKUP",
    "PREVIOUS_VALUE",
    "INDEX",
    "FIRST",
    "LAST",
    "SIZE",
    "RANK",
    "RANK_DENSE",
    "RANK_MODIFIED",
    "RANK_PERCENTILE",
    "RANK_UNIQUE",
    "TOTAL",
    "SCRIPT_BOOL",
    "SCRIPT_INT",
    "SCRIPT_REAL",
    "SCRIPT_STR",
)

TABLE_CALC_RE = re.compile(
    r"\b(" + "|".join(TABLE_CALC_FUNCTIONS) + r")\s*\(",
    re.IGNORECASE,
)

LOD_KEYWORD_RE = re.compile(r"\{\s*(FIXED|INCLUDE|EXCLUDE)\b", re.IGNORECASE)

AGG_FUNC_RE = re.compile(
    r"\b(SUM|AVG|MIN|MAX|COUNT|COUNTD|MEDIAN|STDEV|STDEVP|VAR|VARP|ATTR|PERCENTILE)\s*\(",
    re.IGNORECASE,
)

RLS_USER_FUNCTIONS = (
    "USERNAME",
    "FULLNAME",
    "ISMEMBEROF",
    "USERDOMAIN",
    "USERATTRIBUTE",
    "USERATTRIBUTEINCLUDES",
)

RLS_USER_RE = re.compile(
    r"\b(" + "|".join(RLS_USER_FUNCTIONS) + r")\s*\(",
    re.IGNORECASE,
)

EFFORT_DISCLAIMER = (
    "Build + QA estimate from workbook XML; excludes data-warehouse refactors, "
    "gateways, and stakeholder redesign."
)

# Calibrated v2 complexity scoring rules (transparent, 1:1 with Layer 1 JS)
SCORING_RULES = [
    ("data_sources", "3", "Data sources requiring Power Query / semantic model setup"),
    ("custom_sql_queries", "6", "Custom SQL queries needing query folding review or warehouse views"),
    ("blended_worksheets", "6", "On-dashboard worksheets blending multiple data sources (Star Schema / conformed dims)"),
    ("rls_user_calcs", "6", "Active calcs using USERNAME/ISMEMBEROF (requires Power BI RLS roles)"),
    ("standard_active_calcs", "0.5", "Active standard calculated fields to translate to DAX"),
    ("active_lod_calcs", "5 (3 >5)", "Active LOD expressions (CALCULATE/ALLEXCEPT/REMOVEFILTERS); tapered after 5"),
    ("nested_lod_calcs", "3", "Extra penalty for nested LOD expressions (multi-pass filter context)"),
    ("active_table_calcs", "7 (4 >5)", "Active table calculations (visual-axis rewrites); tapered after 5"),
    ("parameters", "1.5 (0.5 >10)", "Parameters needing What-If / Field Parameters; tapered after 10"),
    ("on_dashboard_worksheets", "1 (0.5 >20)", "On-dashboard worksheets to rebuild; tapered after 20 to avoid KPI-tile inflation"),
    ("dashboards", "4", "Dashboards to assemble as Power BI report pages, bookmarks & cross-filters"),
]


def _score_factor(factor: str, count: int) -> int:
    """Compute calibrated v2 integer points for a single complexity factor."""
    if count <= 0:
        return 0
    if factor == "data_sources":
        return count * 3
    if factor in ("custom_sql_queries", "blended_worksheets", "rls_user_calcs"):
        return count * 6
    if factor == "standard_active_calcs":
        return (count + 1) // 2
    if factor == "active_lod_calcs":
        return min(count, 5) * 5 + max(0, count - 5) * 3
    if factor == "nested_lod_calcs":
        return count * 3
    if factor == "active_table_calcs":
        return min(count, 5) * 7 + max(0, count - 5) * 4
    if factor == "parameters":
        base = min(count, 10)
        over = max(0, count - 10)
        return ((base * 3 + 1) // 2) + ((over + 1) // 2 if over > 0 else 0)
    if factor == "on_dashboard_worksheets":
        base = min(count, 20)
        over = max(0, count - 20)
        return base + ((over + 1) // 2 if over > 0 else 0)
    if factor == "dashboards":
        return count * 4
    return 0


def _local_tag(tag: str) -> str:
    """Strip XML namespace URI if present."""
    if "}" in tag:
        return tag.split("}", 1)[1]
    return tag


def _is_relation_tag(tag: str) -> bool:
    """Match standard <relation> and Tableau Object Model <...relation> tags."""
    local = _local_tag(tag)
    return local == "relation" or local.endswith("...relation")


def strip_comments_and_strings(formula: str) -> str:
    """Remove Tableau // comments and single/double-quoted string literals.

    Prevents false-positive LOD or table-calc matches inside comments or strings.
    """
    out: list[str] = []
    i = 0
    n = len(formula)
    while i < n:
        ch = formula[i]
        # Single-line comment // ...
        if ch == "/" and i + 1 < n and formula[i + 1] == "/":
            i += 2
            while i < n and formula[i] not in ("\n", "\r"):
                i += 1
            out.append(" ")
            continue
        # Quoted string literal ('...' or "...")
        if ch in ("'", '"'):
            quote = ch
            i += 1
            while i < n:
                if formula[i] == "\\" and i + 1 < n:
                    i += 2
                    continue
                if formula[i] == quote:
                    # Escaped doubled quote '' or ""
                    if i + 1 < n and formula[i + 1] == quote:
                        i += 2
                        continue
                    i += 1
                    break
                i += 1
            out.append(" ")
            continue
        out.append(ch)
        i += 1
    return "".join(out)


def analyze_lod(clean_formula: str) -> tuple[bool, list[str], int]:
    """Detect LOD expressions, their types, and maximum nesting depth."""
    lod_types: set[str] = set()
    for match in LOD_KEYWORD_RE.finditer(clean_formula):
        lod_types.add(match.group(1).upper())

    # Track brace pairs: [start_idx, is_explicit_lod, max_child_lod_depth]
    stack: list[list[Any]] = []
    max_lod_depth = 0

    for idx, ch in enumerate(clean_formula):
        if ch == "{":
            tail = clean_formula[idx:]
            is_explicit = bool(LOD_KEYWORD_RE.match(tail))
            stack.append([idx, is_explicit, 0])
        elif ch == "}" and stack:
            start_idx, is_explicit, child_depth = stack.pop()
            if is_explicit:
                this_depth = child_depth + 1
            else:
                inner = clean_formula[start_idx + 1 : idx]
                if child_depth > 0 or AGG_FUNC_RE.search(inner):
                    lod_types.add("SHORTHAND")
                    this_depth = child_depth + 1
                else:
                    this_depth = child_depth

            if this_depth > max_lod_depth:
                max_lod_depth = this_depth
            if stack and this_depth > stack[-1][2]:
                stack[-1][2] = this_depth

    is_lod = len(lod_types) > 0
    return is_lod, sorted(lod_types), max_lod_depth


def analyze_formula(
    formula: str,
    parameter_map: dict[str, str],
) -> dict[str, Any]:
    """Classify a Tableau calculated field formula."""
    clean = strip_comments_and_strings(formula)

    is_lod, lod_types, lod_nesting_depth = analyze_lod(clean)

    tc_matches = sorted({m.group(1).upper() for m in TABLE_CALC_RE.finditer(clean)})
    is_table_calc = len(tc_matches) > 0

    rls_matches = sorted({m.group(1).upper() for m in RLS_USER_RE.finditer(clean)})
    uses_rls = len(rls_matches) > 0

    params_used: list[str] = []
    for internal_name, caption in parameter_map.items():
        if (
            f"[Parameters].{internal_name}" in clean
            or internal_name in clean
        ):
            params_used.append(caption)
    uses_parameter = len(params_used) > 0 or "[Parameters]." in clean

    return {
        "is_lod": is_lod,
        "lod_types": lod_types,
        "lod_nesting_depth": lod_nesting_depth,
        "is_table_calc": is_table_calc,
        "table_calc_functions": tc_matches,
        "uses_rls": uses_rls,
        "rls_functions": rls_matches,
        "uses_parameter": uses_parameter,
        "parameters_used": sorted(set(params_used)),
    }


class Redactor:
    """Deterministic, NDA-safe redactor for connection identifiers."""

    def __init__(self, enabled: bool = True) -> None:
        self.enabled = enabled
        self._maps: dict[str, dict[str, str]] = {
            "server": {},
            "db": {},
            "file": {},
            "dir": {},
        }

    def redact(self, kind: str, value: str | None) -> str | None:
        if not value:
            return None
        if not self.enabled:
            return value
        bucket = self._maps.setdefault(kind, {})
        if value not in bucket:
            idx = len(bucket) + 1
            if kind == "file":
                ext = Path(value).suffix.lower()
                bucket[value] = f"<redacted-file-{idx}{ext}>"
            else:
                bucket[value] = f"<redacted-{kind}-{idx}>"
        return bucket[value]


def load_workbook_xml(file_path: Path) -> tuple[ET.Element, str]:
    """Load and parse XML root from a .twb or .twbx file."""
    if not file_path.exists():
        raise FileNotFoundError(f"File not found: {file_path}")

    suffix = file_path.suffix.lower()
    is_zip = suffix == ".twbx" or zipfile.is_zipfile(file_path)

    if is_zip:
        try:
            with zipfile.ZipFile(file_path, "r") as zf:
                twb_entries = [
                    name for name in zf.namelist() if name.lower().endswith(".twb")
                ]
                if not twb_entries:
                    raise ValueError(f"No .twb entry found inside archive: {file_path}")
                # Prefer top-level .twb if multiple exist
                twb_entries.sort(key=lambda p: (p.count("/"), len(p)))
                xml_bytes = zf.read(twb_entries[0])
        except zipfile.BadZipFile as exc:
            raise ValueError(f"Invalid .twbx archive: {file_path}") from exc
        try:
            root = ET.fromstring(xml_bytes)
        except ET.ParseError as exc:
            raise ValueError(f"Malformed XML inside {file_path}: {exc}") from exc
        return root, "twbx"

    try:
        tree = ET.parse(file_path)
        return tree.getroot(), "twb"
    except ET.ParseError as exc:
        raise ValueError(f"Malformed .twb XML in {file_path}: {exc}") from exc


def _extract_connections(ds_elem: ET.Element, redactor: Redactor) -> list[dict[str, Any]]:
    """Extract connections from both federated and direct Tableau datasources."""
    connections: list[dict[str, Any]] = []
    seen: set[tuple[Any, ...]] = set()

    def add_conn(conn_elem: ET.Element) -> None:
        conn_class = conn_elem.attrib.get("class", "").strip()
        if not conn_class or conn_class == "federated":
            return
        entry = {
            "type": conn_class,
            "server": redactor.redact("server", conn_elem.attrib.get("server")),
            "database": redactor.redact("db", conn_elem.attrib.get("dbname")),
            "filename": redactor.redact("file", conn_elem.attrib.get("filename")),
            "directory": redactor.redact("dir", conn_elem.attrib.get("directory")),
            "port": conn_elem.attrib.get("port") or None,
        }
        key = (
            entry["type"],
            entry["server"],
            entry["database"],
            entry["filename"],
            entry["directory"],
            entry["port"],
        )
        if key not in seen:
            seen.add(key)
            connections.append(entry)

    # First check federated <named-connections>/<named-connection>/<connection>
    named_conns = ds_elem.findall(".//named-connection/connection")
    for conn in named_conns:
        add_conn(conn)

    # Also check direct <connection> children (non-federated workbooks)
    for conn in ds_elem.findall("./connection"):
        add_conn(conn)

    return connections


def _extract_custom_sql(ds_elem: ET.Element, ds_label: str) -> list[dict[str, str]]:
    """Extract deduplicated Custom SQL queries from a datasource element."""
    queries: list[dict[str, str]] = []
    seen: set[tuple[str, str]] = set()

    for elem in ds_elem.iter():
        if _is_relation_tag(elem.tag) and elem.attrib.get("type") == "text":
            sql_text = (elem.text or "").strip()
            if not sql_text:
                continue
            name = elem.attrib.get("name", "Custom SQL Query").strip()
            normalized = re.sub(r"\s+", " ", sql_text)
            key = (name, normalized)
            if key not in seen:
                seen.add(key)
                queries.append(
                    {
                        "datasource": ds_label,
                        "name": name,
                        "sql": sql_text,
                    }
                )
    return queries


def _compute_complexity(
    *,
    data_sources_count: int,
    custom_sql_count: int,
    parameters_count: int,
    worksheets: list[dict[str, Any]],
    dashboards_count: int,
    calculated_fields: list[dict[str, Any]],
) -> dict[str, Any]:
    """Compute calibrated v2 Complexity Score and Power BI effort band."""
    active_calcs = [c for c in calculated_fields if not c["is_unused"]]
    unused_calcs = [c for c in calculated_fields if c["is_unused"]]

    active_lod = [c for c in active_calcs if c["is_lod"]]
    nested_lod = [c for c in active_lod if c["lod_nesting_depth"] >= 2]
    active_table = [c for c in active_calcs if c["is_table_calc"]]
    active_rls = [c for c in active_calcs if c.get("uses_rls")]
    standard_active = [
        c
        for c in active_calcs
        if not c["is_lod"] and not c["is_table_calc"] and not c.get("uses_rls")
    ]

    on_db_ws = [ws for ws in worksheets if ws.get("on_dashboard", True)]
    off_db_ws_count = len(worksheets) - len(on_db_ws)
    blended_ws_count = sum(1 for ws in on_db_ws if ws.get("is_blended"))

    counts = {
        "data_sources": data_sources_count,
        "custom_sql_queries": custom_sql_count,
        "blended_worksheets": blended_ws_count,
        "rls_user_calcs": len(active_rls),
        "standard_active_calcs": len(standard_active),
        "active_lod_calcs": len(active_lod),
        "nested_lod_calcs": len(nested_lod),
        "active_table_calcs": len(active_table),
        "parameters": parameters_count,
        "on_dashboard_worksheets": len(on_db_ws),
        "dashboards": dashboards_count,
    }

    breakdown: list[dict[str, Any]] = []
    total_points = 0
    for factor, weight, rationale in SCORING_RULES:
        count = counts[factor]
        points = _score_factor(factor, count)
        total_points += points
        breakdown.append(
            {
                "factor": factor,
                "count": count,
                "weight": weight,
                "points": points,
                "rationale": rationale,
            }
        )

    if total_points < 30:
        level = "Low"
        effort_band = "0.5-2 days (4-16 hrs)"
    elif total_points < 80:
        level = "Medium"
        effort_band = "2-5 days (16-40 hrs)"
    elif total_points < 150:
        level = "High"
        effort_band = "1-2 weeks (40-80 hrs)"
    else:
        level = "Very High"
        effort_band = "2-4 weeks (80-160 hrs)"

    return {
        "scoring_version": "v2",
        "score": total_points,
        "level": level,
        "estimated_pbi_effort": effort_band,
        "effort_disclaimer": EFFORT_DISCLAIMER,
        "dead_weight_unused_calcs": len(unused_calcs),
        "off_dashboard_worksheets": off_db_ws_count,
        "breakdown": breakdown,
    }


def parse_workbook(file_path: str | Path, *, redact: bool = True) -> dict[str, Any]:
    """Parse a .twb or .twbx workbook into a structured migration audit dict."""
    path = Path(file_path)
    root, source_type = load_workbook_xml(path)
    redactor = Redactor(enabled=redact)

    # 1. Extract parameters and data sources
    parameters: list[dict[str, Any]] = []
    parameter_map: dict[str, str] = {}  # internal name -> caption
    data_sources: list[dict[str, Any]] = []
    all_custom_sql: list[dict[str, str]] = []
    raw_calcs: list[dict[str, Any]] = []
    ds_filter_blobs: list[str] = []

    datasources_container = root.find("datasources")
    ds_elements = (
        datasources_container.findall("datasource")
        if datasources_container is not None
        else []
    )

    # First pass: collect Parameters so calc analysis knows all parameter names
    for ds in ds_elements:
        if ds.attrib.get("name") == "Parameters":
            for col in ds.findall("column"):
                internal_name = col.attrib.get("name", "").strip()
                if not internal_name:
                    continue
                caption = col.attrib.get("caption", internal_name.strip("[]")).strip()
                parameter_map[internal_name] = caption
                parameters.append(
                    {
                        "name": internal_name,
                        "caption": caption,
                        "datatype": col.attrib.get("datatype"),
                        "domain_type": col.attrib.get("param-domain-type"),
                        "current_value": col.attrib.get("value"),
                    }
                )

    # Second pass: regular data sources, connections, custom SQL, calculated fields
    seen_calcs: set[tuple[str, str]] = set()
    for ds in ds_elements:
        ds_name = ds.attrib.get("name", "").strip()
        if not ds_name or ds_name == "Parameters":
            continue
        ds_caption = ds.attrib.get("caption", ds_name).strip()

        connections = _extract_connections(ds, redactor)
        custom_sql = _extract_custom_sql(ds, ds_caption)
        all_custom_sql.extend(custom_sql)

        # Capture any datasource-level filter text for usage checking
        for flt in ds.findall("./filter"):
            ds_filter_blobs.append(ET.tostring(flt, encoding="unicode"))

        ds_calc_count = 0
        for col in ds.findall("column"):
            calc_elem = col.find("calculation")
            if calc_elem is None:
                continue
            calc_class = calc_elem.attrib.get("class", "tableau").strip().lower()
            if calc_class and calc_class != "tableau":
                # Skip auto-generated Tableau bins ('bin', 'categorical-bin')
                continue
            formula = calc_elem.attrib.get("formula")
            if formula is None or not formula.strip():
                continue

            col_name = col.attrib.get("name", "").strip()
            if not col_name:
                continue
            calc_key = (ds_name, col_name)
            if calc_key in seen_calcs:
                continue
            seen_calcs.add(calc_key)

            caption = col.attrib.get("caption", col_name.strip("[]")).strip()
            analysis = analyze_formula(formula, parameter_map)
            raw_calcs.append(
                {
                    "datasource": ds_caption,
                    "datasource_id": ds_name,
                    "name": col_name,
                    "caption": caption,
                    "datatype": col.attrib.get("datatype"),
                    "role": col.attrib.get("role"),
                    "formula": formula.strip(),
                    **analysis,
                }
            )
            ds_calc_count += 1

        data_sources.append(
            {
                "id": ds_name,
                "caption": ds_caption,
                "connections": connections,
                "custom_sql_count": len(custom_sql),
                "custom_sql": custom_sql,
                "calculated_field_count": ds_calc_count,
            }
        )

    # 2. Extract worksheets and scan serialized XML for field references
    worksheets: list[dict[str, Any]] = []
    worksheet_blobs: dict[str, str] = {}
    worksheets_container = root.find("worksheets")
    ws_elements = (
        worksheets_container.findall("worksheet")
        if worksheets_container is not None
        else []
    )
    for ws in ws_elements:
        ws_name = ws.attrib.get("name", "").strip()
        if not ws_name:
            continue
        ws_xml = ET.tostring(ws, encoding="unicode")
        worksheet_blobs[ws_name] = ws_xml

        ws_ds_names: list[str] = []
        for ds_ref in ws.findall(".//view/datasources/datasource"):
            ref_name = ds_ref.attrib.get("caption") or ds_ref.attrib.get("name")
            if ref_name and ref_name != "Parameters" and ref_name not in ws_ds_names:
                ws_ds_names.append(ref_name)

        filter_count = len(ws.findall(".//filter"))
        worksheets.append(
            {
                "name": ws_name,
                "datasources": ws_ds_names,
                "filter_count": filter_count,
                "calc_fields_used": [],
            }
        )

    # 3. Extract dashboards
    dashboards: list[dict[str, Any]] = []
    ws_name_set = set(worksheet_blobs.keys())
    dashboards_container = root.find("dashboards")
    db_elements = (
        dashboards_container.findall("dashboard")
        if dashboards_container is not None
        else []
    )
    for db in db_elements:
        db_name = db.attrib.get("name", "").strip()
        if not db_name:
            continue
        db_worksheets: list[str] = []
        for zone in db.findall(".//zone"):
            z_name = zone.attrib.get("name", "").strip()
            if z_name and z_name in ws_name_set and z_name not in db_worksheets:
                db_worksheets.append(z_name)

        size_elem = db.find("size")
        size = None
        if size_elem is not None:
            size = {
                "maxwidth": size_elem.attrib.get("maxwidth"),
                "maxheight": size_elem.attrib.get("maxheight"),
            }

        dashboards.append(
            {
                "name": db_name,
                "worksheets": db_worksheets,
                "size": size,
            }
        )

    db_ws_set = {w for db in dashboards for w in db["worksheets"]}
    for ws in worksheets:
        ws["on_dashboard"] = (ws["name"] in db_ws_set) if dashboards else True
        ws["is_blended"] = len([d for d in ws["datasources"] if d != "Parameters"]) > 1

    # 4. Cross-reference calculated fields against worksheets, actions, other calcs, and DS filters
    ds_filter_text = "\n".join(ds_filter_blobs)
    actions_elem = root.find("actions")
    actions_text = ET.tostring(actions_elem, encoding="unicode") if actions_elem is not None else ""
    extra_ref_text = ds_filter_text + "\n" + actions_text
    ws_calc_map: dict[str, list[str]] = {ws["name"]: [] for ws in worksheets}

    # Build calc-to-calc reference graph (parent -> children that reference parent)
    # Match by internal bracketed name (e.g. [Calculation_1001]) within same datasource
    referenced_by: dict[tuple[str, str], list[tuple[str, str]]] = {
        (c["datasource_id"], c["name"]): [] for c in raw_calcs
    }
    calc_by_key = {(c["datasource_id"], c["name"]): c for c in raw_calcs}
    ds_caption_maps: dict[str, dict[str, str]] = {}
    for c in raw_calcs:
        ds_caption_maps.setdefault(c["datasource_id"], {})[c["name"]] = f"[{c['caption']}]"

    for c in raw_calcs:
        clean_formula = strip_comments_and_strings(c["formula"])
        for other in raw_calcs:
            if other is c or other["datasource_id"] != c["datasource_id"]:
                continue
            if other["name"] in clean_formula:
                referenced_by[(other["datasource_id"], other["name"])].append(
                    (c["datasource_id"], c["name"])
                )

    # Direct worksheet references
    direct_ws_refs: dict[tuple[str, str], list[str]] = {}
    direct_extra_refs: set[tuple[str, str]] = set()
    for c in raw_calcs:
        key = (c["datasource_id"], c["name"])
        col_token = c["name"]
        bare_token = col_token.strip("[]")
        # Match [Calculation_1001] or column-instance derivation like :Calculation_1001:
        pattern = re.compile(
            re.escape(col_token) + r"|:" + re.escape(bare_token) + r":"
        )
        matched_ws: list[str] = []
        for ws_name, ws_xml in worksheet_blobs.items():
            if pattern.search(ws_xml):
                matched_ws.append(ws_name)
                ws_calc_map[ws_name].append(c["caption"])
        direct_ws_refs[key] = sorted(matched_ws)
        if pattern.search(extra_ref_text):
            direct_extra_refs.add(key)

    # Propagate transitive usage: a calc is active if directly used OR referenced by an active calc
    active_keys: set[tuple[str, str]] = {
        key
        for key, ws_list in direct_ws_refs.items()
        if ws_list or key in direct_extra_refs
    }
    changed = True
    while changed:
        changed = False
        for key, parents in referenced_by.items():
            if key not in active_keys and any(p in active_keys for p in parents):
                active_keys.add(key)
                changed = True

    calculated_fields: list[dict[str, Any]] = []
    for c in raw_calcs:
        key = (c["datasource_id"], c["name"])
        ws_list = direct_ws_refs[key]
        ref_by_captions = sorted(
            {calc_by_key[p]["caption"] for p in referenced_by[key]}
        )
        is_unused = key not in active_keys

        # Resolve internal [Calculation_...] and [Parameters].[Parameter N] IDs for readability
        readable = c["formula"]
        for internal_id, friendly in ds_caption_maps.get(c["datasource_id"], {}).items():
            if internal_id != friendly and internal_id in readable:
                readable = readable.replace(internal_id, friendly)
        for p_internal, p_caption in parameter_map.items():
            p_token = f"[Parameters].{p_internal}"
            p_friendly = f"[Parameters].[{p_caption}]"
            if p_token in readable:
                readable = readable.replace(p_token, p_friendly)

        calculated_fields.append(
            {
                "datasource": c["datasource"],
                "name": c["name"],
                "caption": c["caption"],
                "datatype": c["datatype"],
                "role": c["role"],
                "formula": c["formula"],
                "formula_readable": readable,
                "is_lod": c["is_lod"],
                "lod_types": c["lod_types"],
                "lod_nesting_depth": c["lod_nesting_depth"],
                "is_table_calc": c["is_table_calc"],
                "table_calc_functions": c["table_calc_functions"],
                "uses_rls": c["uses_rls"],
                "rls_functions": c["rls_functions"],
                "uses_parameter": c["uses_parameter"],
                "parameters_used": c["parameters_used"],
                "referenced_in_worksheets": len(ws_list) > 0,
                "worksheets": ws_list,
                "referenced_by_calcs": ref_by_captions,
                "is_unused": is_unused,
            }
        )

    for ws in worksheets:
        ws["calc_fields_used"] = sorted(set(ws_calc_map[ws["name"]]))

    # 5. Complexity score (v2 calibrated)
    complexity = _compute_complexity(
        data_sources_count=len(data_sources),
        custom_sql_count=len(all_custom_sql),
        parameters_count=len(parameters),
        worksheets=worksheets,
        dashboards_count=len(dashboards),
        calculated_fields=calculated_fields,
    )

    active_calcs = [c for c in calculated_fields if not c["is_unused"]]
    unused_calcs = [c for c in calculated_fields if c["is_unused"]]
    blended_ws_count = sum(1 for ws in worksheets if ws["on_dashboard"] and ws["is_blended"])
    off_db_ws_count = sum(1 for ws in worksheets if not ws["on_dashboard"])
    rls_active_count = sum(1 for c in active_calcs if c["uses_rls"])

    return {
        "metadata": {
            "file_name": path.name,
            "source_type": source_type,
            "xml_version": root.attrib.get("version"),
            "source_build": root.attrib.get("source-build"),
            "source_platform": root.attrib.get("source-platform"),
            "redacted": redact,
            "counts": {
                "data_sources": len(data_sources),
                "custom_sql_queries": len(all_custom_sql),
                "blended_worksheets": blended_ws_count,
                "rls_user_calcs": rls_active_count,
                "parameters": len(parameters),
                "calculated_fields": len(calculated_fields),
                "active_calculated_fields": len(active_calcs),
                "unused_calculated_fields": len(unused_calcs),
                "lod_expressions": sum(1 for c in calculated_fields if c["is_lod"]),
                "table_calculations": sum(
                    1 for c in calculated_fields if c["is_table_calc"]
                ),
                "worksheets": len(worksheets),
                "off_dashboard_worksheets": off_db_ws_count,
                "dashboards": len(dashboards),
            },
        },
        "complexity": complexity,
        "data_sources": data_sources,
        "parameters": parameters,
        "calculated_fields": calculated_fields,
        "worksheets": worksheets,
        "dashboards": dashboards,
    }


def _truncate(text: str, width: int) -> str:
    text = re.sub(r"\s+", " ", text).strip()
    if len(text) <= width:
        return text
    return text[: max(0, width - 3)] + "..."


def _format_table(headers: list[str], rows: list[list[str]]) -> str:
    widths = [len(h) for h in headers]
    for row in rows:
        for i, cell in enumerate(row):
            if len(cell) > widths[i]:
                widths[i] = len(cell)

    sep = "+-" + "-+-".join("-" * w for w in widths) + "-+"
    header_line = "| " + " | ".join(h.ljust(widths[i]) for i, h in enumerate(headers)) + " |"
    lines = [sep, header_line, sep]
    for row in rows:
        lines.append(
            "| " + " | ".join(row[i].ljust(widths[i]) for i in range(len(headers))) + " |"
        )
    lines.append(sep)
    return "\n".join(lines)


def format_cli_report(report: dict[str, Any]) -> str:
    """Render a concise, readable CLI audit summary."""
    meta = report["metadata"]
    counts = meta["counts"]
    comp = report["complexity"]

    lines: list[str] = []
    lines.append("=" * 78)
    lines.append("TABLEAU -> POWER BI MIGRATION AUDIT")
    lines.append("=" * 78)
    lines.append(f"Workbook       : {meta['file_name']} (.{meta['source_type']})")
    lines.append(
        f"Tableau Build  : {meta['source_build'] or 'unknown'} "
        f"(XML v{meta['xml_version'] or '?'}, platform={meta['source_platform'] or '?'})"
    )
    lines.append(
        f"Complexity     : {comp['level'].upper()} ({comp['score']} pts) | "
        f"Est. Dev & QA Effort: {comp['estimated_pbi_effort']}"
    )
    lines.append(f"Scope Note     : {comp['effort_disclaimer']}")
    if comp["dead_weight_unused_calcs"] > 0 or comp["off_dashboard_worksheets"] > 0:
        cleanup_parts: list[str] = []
        if comp["dead_weight_unused_calcs"] > 0:
            cleanup_parts.append(
                f"{comp['dead_weight_unused_calcs']} unused/orphan calc(s)"
            )
        if comp["off_dashboard_worksheets"] > 0:
            cleanup_parts.append(
                f"{comp['off_dashboard_worksheets']} off-dashboard sheet(s)"
            )
        lines.append(
            "Cleanup Saving : " + ", ".join(cleanup_parts) + " excluded from migration score"
        )
    lines.append("")

    # Summary counts
    lines.append("1. WORKBOOK INVENTORY")
    inv_rows = [
        ["Data Sources", str(counts["data_sources"]), "Custom SQL Queries", str(counts["custom_sql_queries"])],
        ["Parameters", str(counts["parameters"]), "Calculated Fields", f"{counts['calculated_fields']} ({counts['active_calculated_fields']} active / {counts['unused_calculated_fields']} unused)"],
        ["LOD Expressions", str(counts["lod_expressions"]), "Table Calculations", str(counts["table_calculations"])],
        ["Worksheets", str(counts["worksheets"]), "Dashboards", str(counts["dashboards"])],
    ]
    lines.append(_format_table(["Metric", "Count", "Metric", "Count"], inv_rows))
    lines.append("")

    # Complexity breakdown
    lines.append("2. COMPLEXITY SCORE BREAKDOWN")
    cb_rows = [
        [
            item["factor"],
            str(item["count"]),
            f"x{item['weight']}",
            str(item["points"]),
            _truncate(item["rationale"], 46),
        ]
        for item in comp["breakdown"]
        if item["count"] > 0
    ]
    if not cb_rows:
        cb_rows = [["(empty workbook)", "0", "-", "0", "No migration items detected"]]
    cb_rows.append(["TOTAL", "", "", str(comp["score"]), f"Band: {comp['level']} ({comp['estimated_pbi_effort']})"])
    lines.append(_format_table(["Factor", "Qty", "Wt", "Pts", "Why It Matters"], cb_rows))
    lines.append("")

    # Data sources & connections
    lines.append("3. DATA SOURCES & CONNECTIONS" + (" (Redacted)" if meta["redacted"] else " (Raw)"))
    ds_rows: list[list[str]] = []
    for ds in report["data_sources"]:
        if ds["connections"]:
            for conn in ds["connections"]:
                target = conn["server"] or conn["filename"] or conn["directory"] or "-"
                db = conn["database"] or "-"
                ds_rows.append(
                    [
                        _truncate(ds["caption"], 28),
                        conn["type"],
                        _truncate(target, 24),
                        _truncate(db, 18),
                        str(ds["custom_sql_count"]),
                    ]
                )
        else:
            ds_rows.append([_truncate(ds["caption"], 28), "(none)", "-", "-", str(ds["custom_sql_count"])])
    if ds_rows:
        lines.append(_format_table(["Datasource", "Type", "Server / File", "Database", "Custom SQL"], ds_rows))
    else:
        lines.append("  (No data sources found)")
    lines.append("")

    # Calculated fields inventory
    lines.append("4. CALCULATED FIELDS INVENTORY")
    cf_rows: list[list[str]] = []
    for cf in report["calculated_fields"]:
        flags: list[str] = []
        if cf["is_lod"]:
            lod_tag = "LOD(" + "/".join(cf["lod_types"]) + ")"
            if cf["lod_nesting_depth"] >= 2:
                lod_tag += f"x{cf['lod_nesting_depth']}"
            flags.append(lod_tag)
        if cf["is_table_calc"]:
            flags.append("TABLE(" + ",".join(cf["table_calc_functions"]) + ")")
        if cf.get("uses_rls"):
            flags.append("RLS(" + ",".join(cf["rls_functions"]) + ")")
        if cf["uses_parameter"]:
            flags.append("PARAM")
        if cf["is_unused"]:
            flags.append("UNUSED")
        if not flags:
            flags.append("STD")

        ws_summary = str(len(cf["worksheets"])) if cf["worksheets"] else "0"
        cf_rows.append(
            [
                _truncate(cf["caption"], 28),
                ", ".join(flags),
                ws_summary,
                _truncate(cf.get("formula_readable") or cf["formula"], 36),
            ]
        )
    if cf_rows:
        lines.append(_format_table(["Caption", "Flags", "WS", "Formula"], cf_rows))
    else:
        lines.append("  (No calculated fields found)")
    lines.append("")

    # Dashboards & worksheets
    lines.append("5. DASHBOARDS & WORKSHEETS")
    if report["dashboards"]:
        db_rows = [
            [
                _truncate(db["name"], 32),
                str(len(db["worksheets"])),
                _truncate(", ".join(db["worksheets"]) or "(none)", 42),
            ]
            for db in report["dashboards"]
        ]
        lines.append(_format_table(["Dashboard", "WS", "Included Worksheets"], db_rows))
    else:
        lines.append("  (No dashboards found)")

    return "\n".join(lines)


def main(argv: list[str] | None = None) -> int:
    parser = argparse.ArgumentParser(
        description="Deterministic Tableau (.twb / .twbx) -> Power BI Migration Auditor."
    )
    parser.add_argument("workbook", help="Path to a .twb or .twbx Tableau workbook")
    parser.add_argument(
        "--json",
        action="store_true",
        dest="emit_json",
        help="Print structured JSON output to stdout instead of the CLI summary",
    )
    parser.add_argument(
        "--out",
        type=str,
        default=None,
        help="Write structured JSON report to this file path",
    )
    parser.add_argument(
        "--no-redact",
        action="store_true",
        help="Show raw server, database, and file names instead of deterministic redaction",
    )
    args = parser.parse_args(argv)

    try:
        report = parse_workbook(args.workbook, redact=not args.no_redact)
    except (FileNotFoundError, ValueError) as exc:
        print(f"Error: {exc}", file=sys.stderr)
        return 1

    if args.out:
        out_path = Path(args.out)
        out_path.parent.mkdir(parents=True, exist_ok=True)
        out_path.write_text(json.dumps(report, indent=2), encoding="utf-8")

    if args.emit_json:
        print(json.dumps(report, indent=2))
    else:
        print(format_cli_report(report))
        if args.out:
            print(f"\nSaved JSON report to: {args.out}")

    return 0


if __name__ == "__main__":
    raise SystemExit(main())

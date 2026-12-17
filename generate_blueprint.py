#!/usr/bin/env python3
"""Layer 2: Tableau -> Power BI Migration Blueprint Engine.

Consumes either a .twb/.twbx workbook (via parse_twb.py) OR an exported Layer 1
Blueprint JSON and produces:
  1. BLUEPRINT.md  — Client-ready migration plan (executive verdict, star-schema
                     design, Custom SQL strategy, parameters, and Tableau->DAX map)
  2. starter.tmdl  — Valid starter Power BI TMDL semantic-model measures file
                     for all active calculated fields (excludes unused orphans)
  3. llm_prompt.md — Tightly scoped prompt bundle for optional AI refinement
                     (or direct --llm execution with local cache & cost caps)

Uses Python standard library only.
"""

from __future__ import annotations

import argparse
import hashlib
import json
import os
import re
import sys
import urllib.error
import urllib.request
from pathlib import Path
from typing import Any

from parse_twb import parse_workbook


def _slugify_tmdl(name: str) -> str:
    """Create a clean TMDL identifier or quoted table/measure name."""
    cleaned = re.sub(r"[\r\n\t]+", " ", name).strip()
    if re.match(r"^[A-Za-z_][A-Za-z0-9_]*$", cleaned):
        return cleaned
    return "'" + cleaned.replace("'", "''") + "'"


def _translate_simple_tableau_to_dax(formula: str) -> tuple[str, list[str]]:
    """Apply deterministic, conservative Tableau -> DAX syntax translations."""
    notes: list[str] = []
    dax = formula.strip()

    # Strip single-line // comments into DAX // comments (compatible!)
    # Replace common Tableau functions with DAX equivalents
    replacements = [
        (r"\bCOUNTD\s*\(", "DISTINCTCOUNT(", "COUNTD -> DISTINCTCOUNT"),
        (r"\bZN\s*\(", "COALESCE(", "ZN -> COALESCE (verify 0 fallback arg)"),
        (r"\bISNULL\s*\(", "ISBLANK(", "ISNULL -> ISBLANK"),
        (r"\bIIF\s*\(", "IF(", "IIF -> IF"),
        (r"\bATTR\s*\(", "SELECTEDVALUE(", "ATTR -> SELECTEDVALUE"),
        (r"\bSTR\s*\(", "FORMAT(", "STR -> FORMAT / CONVERT"),
        (r"\bINT\s*\(", "INT(", None),
        (r"\bTODAY\s*\(\s*\)", "TODAY()", None),
        (r"\bNOW\s*\(\s*\)", "NOW()", None),
        (r"\bAVG\s*\(", "AVERAGE(", "AVG -> AVERAGE"),
        (r"\bSTDEV\s*\(", "STDEV.S(", "STDEV -> STDEV.S"),
        (r"\bSTDEVP\s*\(", "STDEV.P(", "STDEVP -> STDEV.P"),
        (r"\bDATEPARSE\s*\(", "/* TODO: Parse in Power Query M */ DATEVALUE(", "DATEPARSE -> Power Query M"),
        (r"\bSPLIT\s*\(", "/* TODO: Split in Power Query M */ PATHITEM(", "SPLIT -> Power Query M"),
    ]
    for pattern, repl, note in replacements:
        if re.search(pattern, dax, re.IGNORECASE):
            dax = re.sub(pattern, repl, dax, flags=re.IGNORECASE)
            if note and note not in notes:
                notes.append(note)

    # Convert simple ZN(x) -> COALESCE(x, 0) when single-arg
    dax = re.sub(r"COALESCE\(([^,()]+)\)", r"COALESCE(\1, 0)", dax)

    # Convert simple IF cond THEN a ELSE b END -> IF(cond, a, b)
    simple_if = re.match(
        r"^\s*IF\s+(.+?)\s+THEN\s+(.+?)\s+ELSE\s+(.+?)\s+END\s*$",
        dax,
        re.IGNORECASE | re.DOTALL,
    )
    if simple_if and not re.search(r"\bELSEIF\b", dax, re.IGNORECASE):
        cond, t_val, f_val = simple_if.groups()
        dax = f"IF(\n    {cond.strip()},\n    {t_val.strip()},\n    {f_val.strip()}\n)"
        notes.append("Converted IF/THEN/ELSE/END -> DAX IF()")
    elif re.search(r"\bIF\b.+\bTHEN\b", dax, re.IGNORECASE | re.DOTALL):
        notes.append("Multi-branch IF/ELSEIF -> rewrite as DAX SWITCH(TRUE(), ...)")

    if re.search(r"\bCASE\b.+\bWHEN\b", dax, re.IGNORECASE | re.DOTALL):
        notes.append("CASE/WHEN -> rewrite as DAX SWITCH()")

    # Convert division a / b to DIVIDE hint when '/' is present outside comments
    if "/" in dax and not re.search(r"//", dax):
        notes.append("Consider wrapping '/' in DIVIDE(num, den, 0) for divide-by-zero safety")

    return dax, notes


def translate_calc_to_dax(calc: dict[str, Any]) -> dict[str, Any]:
    """Produce a starter DAX expression, confidence level, and rewrite checklist."""
    formula = calc.get("formula_readable") or calc["formula"]
    is_lod = calc["is_lod"]
    lod_types = calc.get("lod_types", [])
    lod_depth = calc.get("lod_nesting_depth", 0)
    is_tc = calc["is_table_calc"]
    tc_funcs = calc.get("table_calc_functions", [])
    uses_param = calc["uses_parameter"]

    checklist: list[str] = []

    if is_tc:
        confidence = "Manual Review"
        funcs_str = ", ".join(tc_funcs)
        if any(f.startswith("RUNNING_") for f in tc_funcs):
            pattern = (
                "/* TODO: Table Calc (RUNNING_*) — replace Table[Date] with your visual sort axis */\n"
                "CALCULATE(\n"
                "    [Base Measure],\n"
                "    WINDOW(1, ABS, 0, REL, ORDERBY('DimDate'[Date], ASC))\n"
                ")"
            )
        elif any(f.startswith("WINDOW_") for f in tc_funcs):
            pattern = (
                "/* TODO: Table Calc (WINDOW_*) — verify partition/addressing from Tableau worksheet */\n"
                "CALCULATE(\n"
                "    [Base Measure],\n"
                "    WINDOW(-2, REL, 0, REL, ORDERBY('DimDate'[Date], ASC))\n"
                ")"
            )
        elif any(f.startswith("RANK") for f in tc_funcs):
            pattern = (
                "/* TODO: Table Calc (RANK*) — replace Table[Dimension] with visual grain */\n"
                "RANKX(ALLSELECTED('FactTable'[Dimension]), [Base Measure], , DESC, Dense)"
            )
        elif "INDEX" in tc_funcs:
            pattern = (
                "/* TODO: Table Calc (INDEX) — use DAX RANKX or Visual-level Top N filter */\n"
                "RANKX(ALLSELECTED('FactTable'[Dimension]), [Sort Measure], , DESC, Dense)"
            )
        else:
            pattern = (
                f"/* TODO: Table Calc ({funcs_str}) — rewrite using DAX WINDOW/OFFSET/INDEX */\n"
                "BLANK()"
            )
        checklist.append(f"Table calc ({funcs_str}) depends on Tableau visual Compute Using / Partitioning")
        checklist.append("Confirm sort axis and partition columns on referencing worksheet(s)")
        dax_starter = pattern

    elif is_lod:
        confidence = "Manual Review" if lod_depth >= 2 else "Medium"
        # Attempt to extract simple { FIXED [Dim1], [Dim2] : AGG([Field]) }
        fixed_match = re.match(
            r"^\s*\{\s*FIXED\s*([^:]*):\s*(.+?)\s*\}\s*$",
            formula,
            re.IGNORECASE | re.DOTALL,
        )
        include_match = re.match(
            r"^\s*\{\s*INCLUDE\s+([^:]+):\s*(.+?)\s*\}\s*$",
            formula,
            re.IGNORECASE | re.DOTALL,
        )
        exclude_match = re.match(
            r"^\s*\{\s*EXCLUDE\s+([^:]+):\s*(.+?)\s*\}\s*$",
            formula,
            re.IGNORECASE | re.DOTALL,
        )

        if fixed_match and lod_depth == 1:
            dims_raw, agg_raw = fixed_match.groups()
            agg_dax, agg_notes = _translate_simple_tableau_to_dax(agg_raw)
            dims = [d.strip() for d in dims_raw.split(",") if d.strip()]
            if dims:
                dims_str = ", ".join(dims)
                dax_starter = f"CALCULATE(\n    {agg_dax},\n    ALLEXCEPT('FactTable', {dims_str})\n)"
                checklist.append(f"Verify table name for ALLEXCEPT dimensions: {dims_str}")
            else:
                dax_starter = f"CALCULATE(\n    {agg_dax},\n    ALL('FactTable')\n)"
                checklist.append("Table-scoped FIXED LOD -> verify ALL() vs ALLSELECTED() behavior with slicers")
            checklist.extend(agg_notes)
        elif include_match and lod_depth == 1:
            dims_raw, agg_raw = include_match.groups()
            agg_dax, agg_notes = _translate_simple_tableau_to_dax(agg_raw)
            dim = dims_raw.strip()
            dax_starter = (
                f"/* INCLUDE LOD: iterate over finer grain ({dim}) */\n"
                f"AVERAGEX(\n    VALUES({dim}),\n    CALCULATE({agg_dax})\n)"
            )
            checklist.append(f"Confirm outer aggregation (AVERAGE/SUM/MAX) over VALUES({dim})")
            checklist.extend(agg_notes)
        elif exclude_match and lod_depth == 1:
            dims_raw, agg_raw = exclude_match.groups()
            agg_dax, agg_notes = _translate_simple_tableau_to_dax(agg_raw)
            dims_str = ", ".join(d.strip() for d in dims_raw.split(",") if d.strip())
            dax_starter = f"CALCULATE(\n    {agg_dax},\n    REMOVEFILTERS({dims_str})\n)"
            checklist.append(f"Confirm REMOVEFILTERS({dims_str}) matches Tableau EXCLUDE scope")
            checklist.extend(agg_notes)
        else:
            dax_starter = (
                f"/* TODO: Complex/Nested LOD ({'/'.join(lod_types)}, depth={lod_depth}) */\n"
                f"/* Original: {formula.replace(chr(10), ' ')} */\n"
                "CALCULATE(\n    [Base Measure],\n    ALLEXCEPT('FactTable', /* grain columns */)\n)"
            )
            checklist.append(f"Nested/compound LOD ({'/'.join(lod_types)}, depth={lod_depth}) — decompose into intermediate DAX variables (VAR)")

    else:
        dax_starter, trans_notes = _translate_simple_tableau_to_dax(formula)
        checklist.extend(trans_notes)
        has_todo = "/* TODO" in dax_starter or any("rewrite as DAX SWITCH" in n for n in trans_notes)
        confidence = "Medium" if (has_todo or uses_param) else "High"

    if uses_param:
        p_names = ", ".join(calc.get("parameters_used") or ["Parameter"])
        checklist.append(f"Bind parameter(s) ({p_names}) to Power BI What-If / Field Parameter SELECTEDVALUE()")

    return {
        "caption": calc["caption"],
        "datasource": calc["datasource"],
        "role": calc.get("role") or "measure",
        "datatype": calc.get("datatype") or "real",
        "tableau_formula": formula,
        "dax_starter": dax_starter,
        "confidence": confidence,
        "worksheets": calc.get("worksheets", []),
        "checklist": checklist,
    }


def infer_star_schema(report: dict[str, Any]) -> dict[str, Any]:
    """Infer a pragmatic Power BI Star-Schema recommendation from workbook metadata."""
    data_sources = report.get("data_sources", [])
    parameters = report.get("parameters", [])
    calcs = [c for c in report.get("calculated_fields", []) if not c["is_unused"]]

    all_formulas = "\n".join(c.get("formula_readable") or c["formula"] for c in calcs)
    needs_date_dim = bool(
        re.search(
            r"\b(YEAR|MONTH|QUARTER|WEEK|DAY|DATEDIFF|DATEADD|DATETRUNC|DATEPARSE|TODAY)\s*\(|\[Order Date\]|\[Date\]",
            all_formulas,
            re.IGNORECASE,
        )
    )

    fact_tables: list[dict[str, str]] = []
    dim_tables: list[dict[str, str]] = []

    if needs_date_dim:
        dim_tables.append(
            {
                "name": "DimDate",
                "role": "Marked Date Table (Calendar)",
                "rationale": "Date/time intelligence functions detected in active formulas; required for DAX TOTALYTD / SAMEPERIODLASTYEAR / WINDOW sorting.",
            }
        )

    for ds in data_sources:
        conn_types = ", ".join(sorted({c["type"] for c in ds.get("connections", [])})) or "unknown"
        has_sql = ds.get("custom_sql_count", 0) > 0
        fact_tables.append(
            {
                "name": f"Fact_{re.sub(r'[^A-Za-z0-9]+', '_', ds['caption']).strip('_')}",
                "source_datasource": ds["caption"],
                "connection": conn_types,
                "ingestion_note": (
                    "Move Custom SQL into a warehouse SQL View or verify Power Query Native Query Folding."
                    if has_sql
                    else f"Ingest via Power Query M ({conn_types}) and split high-cardinality descriptive attributes into Dimensions."
                ),
            }
        )

    for p in parameters:
        dim_tables.append(
            {
                "name": f"Param_{re.sub(r'[^A-Za-z0-9]+', '_', p['caption']).strip('_')}",
                "role": f"Disconnected Parameter Table ({p.get('domain_type') or 'list/range'})",
                "rationale": f"Replaces Tableau parameter '{p['caption']}' ({p.get('datatype') or 'any'}, default={p.get('current_value')}).",
            }
        )

    return {
        "needs_date_dimension": needs_date_dim,
        "fact_tables": fact_tables,
        "dimension_and_param_tables": dim_tables,
    }


def generate_tmdl(report: dict[str, Any], dax_items: list[dict[str, Any]]) -> str:
    """Emit a starter Power BI TMDL file containing all active measures."""
    wb_name = report["metadata"]["file_name"]
    lines: list[str] = [
        f"/// Starter Power BI TMDL Measures Table generated from: {wb_name}",
        f"/// Complexity: {report['complexity']['level']} ({report['complexity']['score']} pts)",
        f"/// Active measures scaffolded: {len(dax_items)} | Unused/orphan calcs excluded: {report['complexity']['dead_weight_unused_calcs']}",
        "",
        "table '_Measures'",
        "\tlineageTag: 00000000-0000-0000-0000-000000000001",
        "",
    ]

    for item in dax_items:
        m_name = _slugify_tmdl(item["caption"])
        dax_lines = item["dax_starter"].splitlines() or ["BLANK()"]
        conf = item["confidence"]
        ds = item["datasource"]

        lines.append(f"\t/// Source DS: {ds} | Confidence: {conf}")
        if item["checklist"]:
            lines.append(f"\t/// Notes: {'; '.join(item['checklist'])}")
        if len(dax_lines) == 1:
            lines.append(f"\tmeasure {m_name} = {dax_lines[0]}")
        else:
            lines.append(f"\tmeasure {m_name} =")
            lines.append("\t\t```")
            for dl in dax_lines:
                lines.append(f"\t\t{dl}")
            lines.append("\t\t```")
        lines.append(f"\t\tdisplayFolder: {ds}")
        lines.append("")

    return "\n".join(lines).rstrip() + "\n"


def generate_blueprint_markdown(
    report: dict[str, Any],
    dax_items: list[dict[str, Any]],
    star_schema: dict[str, Any],
) -> str:
    """Render a client-ready Markdown Migration Blueprint."""
    meta = report["metadata"]
    counts = meta["counts"]
    comp = report["complexity"]

    high_conf = sum(1 for d in dax_items if d["confidence"] == "High")
    med_conf = sum(1 for d in dax_items if d["confidence"] == "Medium")
    manual_conf = sum(1 for d in dax_items if d["confidence"] == "Manual Review")

    lines: list[str] = [
        f"# Power BI Migration Blueprint — `{meta['file_name']}`",
        "",
        "## 1. Executive Verdict",
        f"- **Tableau Build:** `{meta.get('source_build') or 'unknown'}` (XML `v{meta.get('xml_version') or '?'}`)",
        f"- **Complexity Score:** **{comp['score']} pts ({comp['level']})** — Estimated Manual Effort: **{comp['estimated_pbi_effort']}**",
        f"- **Scope Summary:** {counts['data_sources']} data source(s), {counts['custom_sql_queries']} Custom SQL query(s), {counts['parameters']} parameter(s), {counts['active_calculated_fields']} active calculated field(s), {counts['worksheets']} worksheet(s), {counts['dashboards']} dashboard(s).",
        f"- **Dead-Weight Cleanup:** **{comp['dead_weight_unused_calcs']} unused/orphan calculated field(s)** excluded from migration scope.",
        f"- **Auto-Transpilation Readiness:** {high_conf} High-confidence DAX | {med_conf} Medium (verify context) | {manual_conf} Manual Review (Table Calcs / Nested LODs).",
        "",
        "## 2. Recommended Power BI Star Schema",
        "",
        "### Fact Table Candidates",
        "| Target Table | Source Datasource | Connector | Ingestion Strategy |",
        "| :--- | :--- | :--- | :--- |",
    ]
    for ft in star_schema["fact_tables"]:
        lines.append(
            f"| `{ft['name']}` | {ft['source_datasource']} | `{ft['connection']}` | {ft['ingestion_note']} |"
        )

    lines.extend(
        [
            "",
            "### Dimension & Parameter Tables",
            "| Target Table | Role | Rationale |",
            "| :--- | :--- | :--- |",
        ]
    )
    if star_schema["dimension_and_param_tables"]:
        for dt in star_schema["dimension_and_param_tables"]:
            lines.append(f"| `{dt['name']}` | {dt['role']} | {dt['rationale']} |")
    else:
        lines.append("| *(none auto-inferred)* | — | Split descriptive attributes from fact tables into dimensions during Power Query staging. |")

    # Custom SQL section
    sql_queries = [
        q for ds in report.get("data_sources", []) for q in ds.get("custom_sql", [])
    ]
    if sql_queries:
        lines.extend(["", "## 3. Custom SQL Migration Plan", ""])
        for q in sql_queries:
            lines.append(f"### `{q['name']}` ({q['datasource']})")
            lines.append("> **Recommendation:** Materialize as a database View or dbt model instead of embedding raw Custom SQL in Power Query M to preserve incremental refresh & query folding.")
            lines.append("```sql")
            lines.append(q["sql"])
            lines.append("```")
            lines.append("")

    # DAX Translation Map
    lines.extend(
        [
            "",
            "## 4. Active Calculated Fields -> Starter DAX Map",
            "",
            "| Measure | Confidence | Worksheets | Key Rewrite Notes |",
            "| :--- | :---: | :---: | :--- |",
        ]
    )
    for item in dax_items:
        notes_str = "; ".join(item["checklist"]) if item["checklist"] else "Direct translation"
        ws_cnt = len(item["worksheets"])
        lines.append(
            f"| **{item['caption']}** | `{item['confidence']}` | {ws_cnt} | {notes_str} |"
        )

    # Detailed section for Medium / Manual Review items
    hard_items = [d for d in dax_items if d["confidence"] != "High"]
    if hard_items:
        lines.extend(["", "### Priority DAX Rewrites (LODs, Table Calcs & Parameterized Measures)", ""])
        for item in hard_items:
            lines.append(f"#### {item['caption']} (`{item['confidence']}`)")
            lines.append("**Tableau Formula:**")
            lines.append("```tableau")
            lines.append(item["tableau_formula"])
            lines.append("```")
            lines.append("**Starter DAX:**")
            lines.append("```dax")
            lines.append(item["dax_starter"])
            lines.append("```")
            if item["checklist"]:
                for note in item["checklist"]:
                    lines.append(f"- {note}")
            lines.append("")

    # Unused / Orphan list
    unused = [c for c in report.get("calculated_fields", []) if c["is_unused"]]
    if unused:
        lines.extend(["## 5. Excluded Unused / Orphan Fields (Do Not Migrate)", ""])
        for u in unused:
            lines.append(f"- `{u['caption']}` ({u['datasource']})")
        lines.append("")

    return "\n".join(lines).rstrip() + "\n"


def build_llm_prompt(report: dict[str, Any], dax_items: list[dict[str, Any]], max_calcs: int = 25) -> str:
    """Build a bounded, token-efficient prompt for optional AI refinement of hard calcs."""
    hard = [d for d in dax_items if d["confidence"] != "High"][:max_calcs]
    payload = {
        "workbook": report["metadata"]["file_name"],
        "complexity": {
            "score": report["complexity"]["score"],
            "level": report["complexity"]["level"],
        },
        "data_sources": [
            {"caption": ds["caption"], "custom_sql_count": ds["custom_sql_count"]}
            for ds in report.get("data_sources", [])
        ],
        "parameters": report.get("parameters", []),
        "priority_calcs_to_refine": [
            {
                "caption": item["caption"],
                "datasource": item["datasource"],
                "tableau_formula": item["tableau_formula"],
                "starter_dax": item["dax_starter"],
                "notes": item["checklist"],
            }
            for item in hard
        ],
    }
    return (
        "You are a Principal Power BI Architect migrating a Tableau workbook to Power BI.\n"
        "Review the priority Tableau calculations (LODs, Table Calcs, Parameterized formulas) below.\n"
        "For each item, return:\n"
        "1. Production-ready DAX using modern DAX (VAR/RETURN, DIVIDE, REMOVEFILTERS, WINDOW/OFFSET/RANKX).\n"
        "2. Any semantic-model prerequisite (e.g., DimDate relationship, disconnected parameter table, visual-level sort column).\n"
        "Keep explanations concise and actionable.\n\n"
        "```json\n"
        + json.dumps(payload, indent=2)
        + "\n```\n"
    )


def _load_dotenv(env_path: Path) -> None:
    """Minimal .env loader (does not overwrite existing environment variables)."""
    if not env_path.exists():
        return
    for raw_line in env_path.read_text(encoding="utf-8").splitlines():
        line = raw_line.strip()
        if not line or line.startswith("#") or "=" not in line:
            continue
        k, v = line.split("=", 1)
        os.environ.setdefault(k.strip(), v.strip().strip('"').strip("'"))


def call_llm_with_cache(
    prompt: str,
    *,
    cache_dir: Path,
    model: str,
    max_tokens: int,
    dry_run: bool,
) -> dict[str, Any]:
    """Optional OpenAI-compatible LLM refinement with local cache & strict cost caps."""
    est_input_tokens = max(1, len(prompt) // 4)
    prompt_hash = hashlib.sha256(f"{model}:{max_tokens}:{prompt}".encode("utf-8")).hexdigest()[:16]
    cache_file = cache_dir / f"llm_{prompt_hash}.json"

    if dry_run:
        return {
            "status": "dry_run",
            "model": model,
            "estimated_input_tokens": est_input_tokens,
            "max_output_tokens": max_tokens,
            "cache_hit": cache_file.exists(),
            "message": "Dry-run enabled: no external API call was made.",
        }

    if cache_file.exists():
        cached = json.loads(cache_file.read_text(encoding="utf-8"))
        cached["cache_hit"] = True
        return cached

    api_key = os.environ.get("LLM_API_KEY") or os.environ.get("OPENAI_API_KEY")
    base_url = (os.environ.get("LLM_BASE_URL") or "https://api.openai.com/v1").rstrip("/")
    if not api_key:
        raise RuntimeError(
            "Missing LLM_API_KEY (or OPENAI_API_KEY). Copy .env.example to .env or run without --llm for free deterministic mode."
        )

    body = json.dumps(
        {
            "model": model,
            "messages": [{"role": "user", "content": prompt}],
            "max_tokens": max_tokens,
            "temperature": 0.1,
        }
    ).encode("utf-8")

    req = urllib.request.Request(
        f"{base_url}/chat/completions",
        data=body,
        headers={
            "Content-Type": "application/json",
            "Authorization": f"Bearer {api_key}",
        },
        method="POST",
    )
    try:
        with urllib.request.urlopen(req, timeout=60) as resp:
            raw = json.loads(resp.read().decode("utf-8"))
    except urllib.error.HTTPError as exc:
        err_body = exc.read().decode("utf-8", errors="replace")
        raise RuntimeError(f"LLM API HTTP {exc.code}: {err_body[:300]}") from exc

    content = raw["choices"][0]["message"]["content"]
    result = {
        "status": "ok",
        "model": model,
        "cache_hit": False,
        "usage": raw.get("usage", {}),
        "content": content,
    }
    cache_dir.mkdir(parents=True, exist_ok=True)
    cache_file.write_text(json.dumps(result, indent=2), encoding="utf-8")
    return result


def load_audit_input(input_path: Path, *, redact: bool = True) -> dict[str, Any]:
    """Load either a .twb/.twbx workbook or a pre-exported Layer 1 Blueprint JSON."""
    if input_path.suffix.lower() == ".json":
        data = json.loads(input_path.read_text(encoding="utf-8"))
        if "metadata" not in data or "calculated_fields" not in data:
            raise ValueError(f"JSON file does not look like a twb-pbi-auditor report: {input_path}")
        return data
    return parse_workbook(input_path, redact=redact)


def build_blueprint(
    input_path: str | Path,
    *,
    redact: bool = True,
    max_calcs: int = 25,
) -> dict[str, Any]:
    """Run the full deterministic Layer 2 Blueprint pipeline."""
    path = Path(input_path)
    report = load_audit_input(path, redact=redact)
    active_calcs = [c for c in report.get("calculated_fields", []) if not c["is_unused"]]
    dax_items = [translate_calc_to_dax(c) for c in active_calcs]
    star_schema = infer_star_schema(report)
    tmdl = generate_tmdl(report, dax_items)
    markdown = generate_blueprint_markdown(report, dax_items, star_schema)
    llm_prompt = build_llm_prompt(report, dax_items, max_calcs=max_calcs)

    return {
        "report": report,
        "star_schema": star_schema,
        "dax_translations": dax_items,
        "tmdl": tmdl,
        "markdown": markdown,
        "llm_prompt": llm_prompt,
    }


def main(argv: list[str] | None = None) -> int:
    _load_dotenv(Path(__file__).resolve().parent / ".env")

    parser = argparse.ArgumentParser(
        description="Layer 2: Tableau -> Power BI Migration Blueprint Engine (DAX + Star Schema + TMDL)."
    )
    parser.add_argument("input", help="Path to a .twb, .twbx, or Layer 1 Blueprint .json file")
    parser.add_argument(
        "--out-dir",
        type=str,
        default=None,
        help="Directory to write BLUEPRINT.md, starter.tmdl, and llm_prompt.md",
    )
    parser.add_argument(
        "--no-redact",
        action="store_true",
        help="Disable connection redaction when parsing .twb/.twbx directly",
    )
    parser.add_argument(
        "--llm",
        action="store_true",
        help="Optionally call configured OpenAI-compatible API to refine Medium/Manual DAX items",
    )
    parser.add_argument(
        "--dry-run",
        action="store_true",
        help="Preview token estimates and outputs without making any external API call",
    )
    parser.add_argument(
        "--model",
        type=str,
        default=os.environ.get("LLM_MODEL", "gpt-4o-mini"),
        help="LLM model name when --llm is enabled (default: env LLM_MODEL or gpt-4o-mini)",
    )
    parser.add_argument(
        "--max-tokens",
        type=int,
        default=2000,
        help="Hard output token cap when --llm is enabled (default: 2000)",
    )
    parser.add_argument(
        "--max-calcs",
        type=int,
        default=25,
        help="Maximum priority calculations included in LLM prompt (default: 25)",
    )
    args = parser.parse_args(argv)

    try:
        result = build_blueprint(
            args.input,
            redact=not args.no_redact,
            max_calcs=args.max_calcs,
        )
    except (FileNotFoundError, ValueError, json.JSONDecodeError) as exc:
        print(f"Error: {exc}", file=sys.stderr)
        return 1

    meta = result["report"]["metadata"]
    comp = result["report"]["complexity"]
    dax_items = result["dax_translations"]
    high_c = sum(1 for d in dax_items if d["confidence"] == "High")
    med_c = sum(1 for d in dax_items if d["confidence"] == "Medium")
    man_c = sum(1 for d in dax_items if d["confidence"] == "Manual Review")

    print("=" * 72)
    print(f"BLUEPRINT READY: {meta['file_name']}")
    print("=" * 72)
    print(f"Complexity : {comp['level'].upper()} ({comp['score']} pts) | Est. Effort: {comp['estimated_pbi_effort']}")
    print(f"Star Schema: {len(result['star_schema']['fact_tables'])} Fact(s), {len(result['star_schema']['dimension_and_param_tables'])} Dim/Param table(s)")
    print(f"DAX Map    : {len(dax_items)} active measures ({high_c} High / {med_c} Medium / {man_c} Manual Review)")
    print(f"Orphans Cut: {comp['dead_weight_unused_calcs']} unused calc(s) excluded from TMDL")

    llm_output = None
    if args.llm:
        cache_dir = Path(__file__).resolve().parent / ".cache"
        try:
            llm_res = call_llm_with_cache(
                result["llm_prompt"],
                cache_dir=cache_dir,
                model=args.model,
                max_tokens=args.max_tokens,
                dry_run=args.dry_run,
            )
        except RuntimeError as exc:
            print(f"LLM Error: {exc}", file=sys.stderr)
            return 1
        print(
            f"LLM Status : {llm_res['status']} (model={llm_res['model']}, cache_hit={llm_res.get('cache_hit')})"
        )
        if llm_res["status"] == "dry_run":
            print(
                f"Token Cap  : ~{llm_res['estimated_input_tokens']} input tokens / max {llm_res['max_output_tokens']} output tokens"
            )
        else:
            llm_output = llm_res.get("content")

    if args.out_dir:
        out_dir = Path(args.out_dir)
        out_dir.mkdir(parents=True, exist_ok=True)
        (out_dir / "BLUEPRINT.md").write_text(result["markdown"], encoding="utf-8")
        (out_dir / "starter.tmdl").write_text(result["tmdl"], encoding="utf-8")
        (out_dir / "llm_prompt.md").write_text(result["llm_prompt"], encoding="utf-8")
        if llm_output:
            (out_dir / "LLM_REFINEMENT.md").write_text(llm_output, encoding="utf-8")
        print(f"Written to : {out_dir}")

    return 0


if __name__ == "__main__":
    raise SystemExit(main())

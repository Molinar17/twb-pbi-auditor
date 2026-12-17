/**
 * twb-engine.js — Deterministic Tableau (.twb / .twbx) -> Power BI Migration Auditor Engine
 *
 * 100% zero-dependency JavaScript port of parse_twb.py.
 * Runs natively in browsers (with DecompressionStream + DOMParser) and Node.js (for parity tests).
 */
(function (root, factory) {
  if (typeof module === "object" && module.exports) {
    module.exports = factory();
  } else {
    root.TwbAuditorEngine = factory();
  }
})(typeof globalThis !== "undefined" ? globalThis : this, function () {
  "use strict";

  const TABLE_CALC_FUNCTIONS = [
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
  ];

  const TABLE_CALC_RE = new RegExp(
    "\\b(" + TABLE_CALC_FUNCTIONS.join("|") + ")\\s*\\(",
    "gi"
  );

  const LOD_KEYWORD_RE = /\{\s*(FIXED|INCLUDE|EXCLUDE)\b/gi;
  const LOD_START_RE = /^\{\s*(FIXED|INCLUDE|EXCLUDE)\b/i;

  const AGG_FUNC_RE =
    /\b(SUM|AVG|MIN|MAX|COUNT|COUNTD|MEDIAN|STDEV|STDEVP|VAR|VARP|ATTR|PERCENTILE)\s*\(/i;

  const RLS_USER_FUNCTIONS = [
    "USERNAME",
    "FULLNAME",
    "ISMEMBEROF",
    "USERDOMAIN",
    "USERATTRIBUTE",
    "USERATTRIBUTEINCLUDES",
  ];

  const RLS_USER_RE = new RegExp(
    "\\b(" + RLS_USER_FUNCTIONS.join("|") + ")\\s*\\(",
    "gi"
  );

  const EFFORT_DISCLAIMER =
    "Build + QA estimate from workbook XML; excludes data-warehouse refactors, gateways, and stakeholder redesign.";

  // Calibrated v2 complexity scoring rules (1:1 with parse_twb.py)
  const SCORING_RULES = [
    ["data_sources", "3", "Data sources requiring Power Query / semantic model setup"],
    ["custom_sql_queries", "6", "Custom SQL queries needing query folding review or warehouse views"],
    ["blended_worksheets", "6", "On-dashboard worksheets blending multiple data sources (Star Schema / conformed dims)"],
    ["rls_user_calcs", "6", "Active calcs using USERNAME/ISMEMBEROF (requires Power BI RLS roles)"],
    ["standard_active_calcs", "0.5", "Active standard calculated fields to translate to DAX"],
    ["active_lod_calcs", "5 (3 >5)", "Active LOD expressions (CALCULATE/ALLEXCEPT/REMOVEFILTERS); tapered after 5"],
    ["nested_lod_calcs", "3", "Extra penalty for nested LOD expressions (multi-pass filter context)"],
    ["active_table_calcs", "7 (4 >5)", "Active table calculations (visual-axis rewrites); tapered after 5"],
    ["parameters", "1.5 (0.5 >10)", "Parameters needing What-If / Field Parameters; tapered after 10"],
    ["on_dashboard_worksheets", "1 (0.5 >20)", "On-dashboard worksheets to rebuild; tapered after 20 to avoid KPI-tile inflation"],
    ["dashboards", "4", "Dashboards to assemble as Power BI report pages, bookmarks & cross-filters"],
  ];

  function scoreFactor(factor, count) {
    if (count <= 0) return 0;
    if (factor === "data_sources") return count * 3;
    if (
      factor === "custom_sql_queries" ||
      factor === "blended_worksheets" ||
      factor === "rls_user_calcs"
    ) {
      return count * 6;
    }
    if (factor === "standard_active_calcs") {
      return Math.floor((count + 1) / 2);
    }
    if (factor === "active_lod_calcs") {
      return Math.min(count, 5) * 5 + Math.max(0, count - 5) * 3;
    }
    if (factor === "nested_lod_calcs") {
      return count * 3;
    }
    if (factor === "active_table_calcs") {
      return Math.min(count, 5) * 7 + Math.max(0, count - 5) * 4;
    }
    if (factor === "parameters") {
      const base = Math.min(count, 10);
      const over = Math.max(0, count - 10);
      return Math.floor((base * 3 + 1) / 2) + (over > 0 ? Math.floor((over + 1) / 2) : 0);
    }
    if (factor === "on_dashboard_worksheets") {
      const base = Math.min(count, 20);
      const over = Math.max(0, count - 20);
      return base + (over > 0 ? Math.floor((over + 1) / 2) : 0);
    }
    if (factor === "dashboards") {
      return count * 4;
    }
    return 0;
  }

  function escapeRegExp(str) {
    return str.replace(/[.*+?^${}()|[\]\\]/g, "\\$&");
  }

  function localTag(tagName) {
    if (!tagName) return "";
    const idx = tagName.indexOf(":");
    return idx >= 0 ? tagName.slice(idx + 1) : tagName;
  }

  function isRelationTag(tagName) {
    const local = localTag(tagName);
    return local === "relation" || local.endsWith("...relation");
  }

  function stripCommentsAndStrings(formula) {
    const out = [];
    let i = 0;
    const n = formula.length;
    while (i < n) {
      const ch = formula[i];
      if (ch === "/" && i + 1 < n && formula[i + 1] === "/") {
        i += 2;
        while (i < n && formula[i] !== "\n" && formula[i] !== "\r") {
          i += 1;
        }
        out.push(" ");
        continue;
      }
      if (ch === "'" || ch === '"') {
        const quote = ch;
        i += 1;
        while (i < n) {
          if (formula[i] === "\\" && i + 1 < n) {
            i += 2;
            continue;
          }
          if (formula[i] === quote) {
            if (i + 1 < n && formula[i + 1] === quote) {
              i += 2;
              continue;
            }
            i += 1;
            break;
          }
          i += 1;
        }
        out.push(" ");
        continue;
      }
      out.push(ch);
      i += 1;
    }
    return out.join("");
  }

  function analyzeLod(cleanFormula) {
    const lodTypes = new Set();
    LOD_KEYWORD_RE.lastIndex = 0;
    let m;
    while ((m = LOD_KEYWORD_RE.exec(cleanFormula)) !== null) {
      lodTypes.add(m[1].toUpperCase());
    }

    const stack = [];
    let maxLodDepth = 0;

    for (let idx = 0; idx < cleanFormula.length; idx++) {
      const ch = cleanFormula[idx];
      if (ch === "{") {
        const tail = cleanFormula.slice(idx);
        const isExplicit = LOD_START_RE.test(tail);
        stack.push([idx, isExplicit, 0]);
      } else if (ch === "}" && stack.length > 0) {
        const [startIdx, isExplicit, childDepth] = stack.pop();
        let thisDepth;
        if (isExplicit) {
          thisDepth = childDepth + 1;
        } else {
          const inner = cleanFormula.slice(startIdx + 1, idx);
          if (childDepth > 0 || AGG_FUNC_RE.test(inner)) {
            lodTypes.add("SHORTHAND");
            thisDepth = childDepth + 1;
          } else {
            thisDepth = childDepth;
          }
        }
        if (thisDepth > maxLodDepth) {
          maxLodDepth = thisDepth;
        }
        if (stack.length > 0 && thisDepth > stack[stack.length - 1][2]) {
          stack[stack.length - 1][2] = thisDepth;
        }
      }
    }

    const sortedTypes = Array.from(lodTypes).sort();
    return {
      is_lod: sortedTypes.length > 0,
      lod_types: sortedTypes,
      lod_nesting_depth: maxLodDepth,
    };
  }

  function analyzeFormula(formula, parameterMap) {
    const clean = stripCommentsAndStrings(formula);
    const lod = analyzeLod(clean);

    const tcSet = new Set();
    TABLE_CALC_RE.lastIndex = 0;
    let m;
    while ((m = TABLE_CALC_RE.exec(clean)) !== null) {
      tcSet.add(m[1].toUpperCase());
    }
    const tableCalcFunctions = Array.from(tcSet).sort();

    const rlsSet = new Set();
    RLS_USER_RE.lastIndex = 0;
    while ((m = RLS_USER_RE.exec(clean)) !== null) {
      rlsSet.add(m[1].toUpperCase());
    }
    const rlsFunctions = Array.from(rlsSet).sort();

    const paramsUsedSet = new Set();
    for (const [internalName, caption] of Object.entries(parameterMap || {})) {
      if (
        clean.includes("[Parameters]." + internalName) ||
        clean.includes(internalName)
      ) {
        paramsUsedSet.add(caption);
      }
    }
    const usesParameter =
      paramsUsedSet.size > 0 || clean.includes("[Parameters].");

    return {
      is_lod: lod.is_lod,
      lod_types: lod.lod_types,
      lod_nesting_depth: lod.lod_nesting_depth,
      is_table_calc: tableCalcFunctions.length > 0,
      table_calc_functions: tableCalcFunctions,
      uses_rls: rlsFunctions.length > 0,
      rls_functions: rlsFunctions,
      uses_parameter: usesParameter,
      parameters_used: Array.from(paramsUsedSet).sort(),
    };
  }

  class Redactor {
    constructor(enabled = true) {
      this.enabled = enabled;
      this._maps = { server: new Map(), db: new Map(), file: new Map(), dir: new Map() };
    }

    redact(kind, value) {
      if (!value) return null;
      if (!this.enabled) return value;
      if (!this._maps[kind]) this._maps[kind] = new Map();
      const bucket = this._maps[kind];
      if (!bucket.has(value)) {
        const idx = bucket.size + 1;
        if (kind === "file") {
          const dot = value.lastIndexOf(".");
          const ext = dot >= 0 ? value.slice(dot).toLowerCase() : "";
          bucket.set(value, `<redacted-file-${idx}${ext}>`);
        } else {
          bucket.set(value, `<redacted-${kind}-${idx}>`);
        }
      }
      return bucket.get(value);
    }
  }

  /**
   * Selective ZIP reader: parses End-Of-Central-Directory & Central Directory
   * and ONLY inflates the .twb XML entry (skips huge .hyper extracts!).
   */
  async function extractTwbFromZipBytes(uint8) {
    const view = new DataView(uint8.buffer, uint8.byteOffset, uint8.byteLength);
    const len = uint8.byteLength;

    // Locate EOCD signature 0x06054b50 from the end (max comment 65535 + 22)
    const minPos = Math.max(0, len - 65557);
    let eocdPos = -1;
    for (let i = len - 22; i >= minPos; i--) {
      if (view.getUint32(i, true) === 0x06054b50) {
        eocdPos = i;
        break;
      }
    }
    if (eocdPos < 0) {
      throw new Error("Invalid .twbx archive: ZIP End-of-Central-Directory not found.");
    }

    const totalEntries = view.getUint16(eocdPos + 10, true);
    const cdOffset = view.getUint32(eocdPos + 16, true);
    const decoder = new TextDecoder("utf-8");

    const twbEntries = [];
    let pos = cdOffset;
    for (let i = 0; i < totalEntries && pos + 46 <= len; i++) {
      if (view.getUint32(pos, true) !== 0x02014b50) break;
      const compressionMethod = view.getUint16(pos + 10, true);
      const compSize = view.getUint32(pos + 20, true);
      const nameLen = view.getUint16(pos + 28, true);
      const extraLen = view.getUint16(pos + 30, true);
      const commentLen = view.getUint16(pos + 32, true);
      const localHeaderOffset = view.getUint32(pos + 42, true);
      const name = decoder.decode(uint8.subarray(pos + 46, pos + 46 + nameLen));

      if (name.toLowerCase().endsWith(".twb")) {
        twbEntries.push({
          name,
          compressionMethod,
          compSize,
          localHeaderOffset,
        });
      }
      pos += 46 + nameLen + extraLen + commentLen;
    }

    if (twbEntries.length === 0) {
      throw new Error("No .twb entry found inside .twbx archive.");
    }

    // Prefer top-level .twb if multiple exist
    twbEntries.sort((a, b) => {
      const da = (a.name.match(/\//g) || []).length;
      const db = (b.name.match(/\//g) || []).length;
      return da - db || a.name.length - b.name.length;
    });

    const target = twbEntries[0];
    const lhPos = target.localHeaderOffset;
    if (view.getUint32(lhPos, true) !== 0x04034b50) {
      throw new Error("Corrupt .twbx archive: invalid local file header.");
    }
    const lhNameLen = view.getUint16(lhPos + 26, true);
    const lhExtraLen = view.getUint16(lhPos + 28, true);
    const dataStart = lhPos + 30 + lhNameLen + lhExtraLen;
    const compBytes = uint8.subarray(dataStart, dataStart + target.compSize);

    let xmlBytes;
    if (target.compressionMethod === 0) {
      xmlBytes = compBytes;
    } else if (target.compressionMethod === 8) {
      if (typeof DecompressionStream !== "undefined") {
        const ds = new DecompressionStream("deflate-raw");
        const writer = ds.writable.getWriter();
        writer.write(compBytes);
        writer.close();
        const ab = await new Response(ds.readable).arrayBuffer();
        xmlBytes = new Uint8Array(ab);
      } else if (typeof require === "function") {
        const zlib = require("zlib");
        xmlBytes = zlib.inflateRawSync(compBytes);
      } else {
        throw new Error("This browser does not support DecompressionStream('deflate-raw').");
      }
    } else {
      throw new Error(`Unsupported ZIP compression method: ${target.compressionMethod}`);
    }

    return {
      xmlText: decoder.decode(xmlBytes),
      twbEntryName: target.name,
    };
  }

  function isZipBytes(uint8) {
    return (
      uint8.byteLength >= 4 &&
      uint8[0] === 0x50 &&
      uint8[1] === 0x4b &&
      uint8[2] === 0x03 &&
      uint8[3] === 0x04
    );
  }

  // DOM helpers that work on both browser XMLDocument Element and lightweight XML nodes
  function getAttr(el, name) {
    if (!el) return null;
    if (typeof el.getAttribute === "function") {
      const v = el.getAttribute(name);
      return v === null ? null : v;
    }
    return el.attrs && Object.prototype.hasOwnProperty.call(el.attrs, name)
      ? el.attrs[name]
      : null;
  }

  function childElements(el, tagFilter) {
    if (!el) return [];
    const raw = el.children ? Array.from(el.children) : [];
    if (!tagFilter) return raw;
    return raw.filter((c) => localTag(c.tagName) === tagFilter);
  }

  function firstChild(el, tagFilter) {
    const kids = childElements(el, tagFilter);
    return kids.length > 0 ? kids[0] : null;
  }

  function walkElements(el, visitor) {
    if (!el) return;
    visitor(el);
    const kids = el.children ? Array.from(el.children) : [];
    for (const k of kids) {
      walkElements(k, visitor);
    }
  }

  function serializeElement(el) {
    if (!el) return "";
    if (typeof el.outerHTML === "string") return el.outerHTML;
    if (typeof XMLSerializer !== "undefined" && typeof el.nodeType === "number") {
      return new XMLSerializer().serializeToString(el);
    }
    // Fallback serializer for lightweight XML node (Node.js test harness)
    if (typeof el.toXmlString === "function") return el.toXmlString();
    return "";
  }

  function extractConnections(dsElem, redactor) {
    const connections = [];
    const seen = new Set();

    function addConn(connElem) {
      const connClass = (getAttr(connElem, "class") || "").trim();
      if (!connClass || connClass === "federated") return;
      const entry = {
        type: connClass,
        server: redactor.redact("server", getAttr(connElem, "server")),
        database: redactor.redact("db", getAttr(connElem, "dbname")),
        filename: redactor.redact("file", getAttr(connElem, "filename")),
        directory: redactor.redact("dir", getAttr(connElem, "directory")),
        port: getAttr(connElem, "port") || null,
      };
      const key = JSON.stringify([
        entry.type,
        entry.server,
        entry.database,
        entry.filename,
        entry.directory,
        entry.port,
      ]);
      if (!seen.has(key)) {
        seen.add(key);
        connections.push(entry);
      }
    }

    // Federated <named-connection>/<connection>
    walkElements(dsElem, (el) => {
      if (localTag(el.tagName) === "named-connection") {
        for (const conn of childElements(el, "connection")) {
          addConn(conn);
        }
      }
    });

    // Direct <connection> children
    for (const conn of childElements(dsElem, "connection")) {
      addConn(conn);
    }

    return connections;
  }

  function extractCustomSql(dsElem, dsLabel) {
    const queries = [];
    const seen = new Set();

    walkElements(dsElem, (el) => {
      if (isRelationTag(el.tagName) && getAttr(el, "type") === "text") {
        const sqlText = (el.textContent || "").trim();
        if (!sqlText) return;
        const name = (getAttr(el, "name") || "Custom SQL Query").trim();
        const normalized = sqlText.replace(/\s+/g, " ");
        const key = name + "\0" + normalized;
        if (!seen.has(key)) {
          seen.add(key);
          queries.push({
            datasource: dsLabel,
            name,
            sql: sqlText,
          });
        }
      }
    });

    return queries;
  }

  function computeComplexity({
    dataSourcesCount,
    customSqlCount,
    parametersCount,
    worksheets,
    dashboardsCount,
    calculatedFields,
  }) {
    const activeCalcs = calculatedFields.filter((c) => !c.is_unused);
    const unusedCalcs = calculatedFields.filter((c) => c.is_unused);

    const activeLod = activeCalcs.filter((c) => c.is_lod);
    const nestedLod = activeLod.filter((c) => c.lod_nesting_depth >= 2);
    const activeTable = activeCalcs.filter((c) => c.is_table_calc);
    const activeRls = activeCalcs.filter((c) => c.uses_rls);
    const standardActive = activeCalcs.filter(
      (c) => !c.is_lod && !c.is_table_calc && !c.uses_rls
    );

    const onDbWs = worksheets.filter((ws) => ws.on_dashboard !== false);
    const offDbWsCount = worksheets.length - onDbWs.length;
    const blendedWsCount = onDbWs.filter((ws) => ws.is_blended).length;

    const counts = {
      data_sources: dataSourcesCount,
      custom_sql_queries: customSqlCount,
      blended_worksheets: blendedWsCount,
      rls_user_calcs: activeRls.length,
      standard_active_calcs: standardActive.length,
      active_lod_calcs: activeLod.length,
      nested_lod_calcs: nestedLod.length,
      active_table_calcs: activeTable.length,
      parameters: parametersCount,
      on_dashboard_worksheets: onDbWs.length,
      dashboards: dashboardsCount,
    };

    const breakdown = [];
    let totalPoints = 0;
    for (const [factor, weight, rationale] of SCORING_RULES) {
      const count = counts[factor];
      const points = scoreFactor(factor, count);
      totalPoints += points;
      breakdown.push({ factor, count, weight, points, rationale });
    }

    let level, effortBand;
    if (totalPoints < 30) {
      level = "Low";
      effortBand = "0.5-2 days (4-16 hrs)";
    } else if (totalPoints < 80) {
      level = "Medium";
      effortBand = "2-5 days (16-40 hrs)";
    } else if (totalPoints < 150) {
      level = "High";
      effortBand = "1-2 weeks (40-80 hrs)";
    } else {
      level = "Very High";
      effortBand = "2-4 weeks (80-160 hrs)";
    }

    return {
      scoring_version: "v2",
      score: totalPoints,
      level,
      estimated_pbi_effort: effortBand,
      effort_disclaimer: EFFORT_DISCLAIMER,
      dead_weight_unused_calcs: unusedCalcs.length,
      off_dashboard_worksheets: offDbWsCount,
      breakdown,
    };
  }

  function parseWorkbookRoot(rootElem, { fileName = "workbook.twb", sourceType = "twb", redact = true } = {}) {
    const redactor = new Redactor(redact);

    const parameters = [];
    const parameterMap = {};
    const dataSources = [];
    const allCustomSql = [];
    const rawCalcs = [];
    const dsFilterBlobs = [];

    const datasourcesContainer = firstChild(rootElem, "datasources");
    const dsElements = childElements(datasourcesContainer, "datasource");

    // Pass 1: Parameters
    for (const ds of dsElements) {
      if (getAttr(ds, "name") === "Parameters") {
        for (const col of childElements(ds, "column")) {
          const internalName = (getAttr(col, "name") || "").trim();
          if (!internalName) continue;
          const caption = (
            getAttr(col, "caption") || internalName.replace(/^\[|\]$/g, "")
          ).trim();
          parameterMap[internalName] = caption;
          parameters.push({
            name: internalName,
            caption,
            datatype: getAttr(col, "datatype"),
            domain_type: getAttr(col, "param-domain-type"),
            current_value: getAttr(col, "value"),
          });
        }
      }
    }

    // Pass 2: Data sources, connections, custom SQL, calculated fields
    const seenCalcs = new Set();
    for (const ds of dsElements) {
      const dsName = (getAttr(ds, "name") || "").trim();
      if (!dsName || dsName === "Parameters") continue;
      const dsCaption = (getAttr(ds, "caption") || dsName).trim();

      const connections = extractConnections(ds, redactor);
      const customSql = extractCustomSql(ds, dsCaption);
      allCustomSql.push(...customSql);

      for (const flt of childElements(ds, "filter")) {
        dsFilterBlobs.push(serializeElement(flt));
      }

      let dsCalcCount = 0;
      for (const col of childElements(ds, "column")) {
        const calcElem = firstChild(col, "calculation");
        if (!calcElem) continue;
        const calcClass = (getAttr(calcElem, "class") || "tableau").trim().toLowerCase();
        if (calcClass && calcClass !== "tableau") continue;
        const formula = getAttr(calcElem, "formula");
        if (!formula || !formula.trim()) continue;

        const colName = (getAttr(col, "name") || "").trim();
        if (!colName) continue;
        const calcKey = dsName + "\0" + colName;
        if (seenCalcs.has(calcKey)) continue;
        seenCalcs.add(calcKey);

        const caption = (
          getAttr(col, "caption") || colName.replace(/^\[|\]$/g, "")
        ).trim();
        const analysis = analyzeFormula(formula, parameterMap);
        rawCalcs.push({
          datasource: dsCaption,
          datasource_id: dsName,
          name: colName,
          caption,
          datatype: getAttr(col, "datatype"),
          role: getAttr(col, "role"),
          formula: formula.trim(),
          ...analysis,
        });
        dsCalcCount += 1;
      }

      dataSources.push({
        id: dsName,
        caption: dsCaption,
        connections,
        custom_sql_count: customSql.length,
        custom_sql: customSql,
        calculated_field_count: dsCalcCount,
      });
    }

    // Worksheets
    const worksheets = [];
    const worksheetBlobs = new Map();
    const worksheetsContainer = firstChild(rootElem, "worksheets");
    for (const ws of childElements(worksheetsContainer, "worksheet")) {
      const wsName = (getAttr(ws, "name") || "").trim();
      if (!wsName) continue;
      worksheetBlobs.set(wsName, serializeElement(ws));

      const wsDsNames = [];
      let filterCount = 0;
      walkElements(ws, (el) => {
        const t = localTag(el.tagName);
        if (t === "filter") filterCount += 1;
        if (t === "view") {
          const dss = firstChild(el, "datasources");
          for (const dsRef of childElements(dss, "datasource")) {
            const refName = getAttr(dsRef, "caption") || getAttr(dsRef, "name");
            if (refName && refName !== "Parameters" && !wsDsNames.includes(refName)) {
              wsDsNames.push(refName);
            }
          }
        }
      });

      worksheets.push({
        name: wsName,
        datasources: wsDsNames,
        filter_count: filterCount,
        calc_fields_used: [],
      });
    }

    // Dashboards
    const dashboards = [];
    const wsNameSet = new Set(worksheetBlobs.keys());
    const dashboardsContainer = firstChild(rootElem, "dashboards");
    for (const db of childElements(dashboardsContainer, "dashboard")) {
      const dbName = (getAttr(db, "name") || "").trim();
      if (!dbName) continue;
      const dbWorksheets = [];
      walkElements(db, (el) => {
        if (localTag(el.tagName) === "zone") {
          const zName = (getAttr(el, "name") || "").trim();
          if (zName && wsNameSet.has(zName) && !dbWorksheets.includes(zName)) {
            dbWorksheets.push(zName);
          }
        }
      });

      const sizeElem = firstChild(db, "size");
      const size = sizeElem
        ? {
            maxwidth: getAttr(sizeElem, "maxwidth"),
            maxheight: getAttr(sizeElem, "maxheight"),
          }
        : null;

      dashboards.push({
        name: dbName,
        worksheets: dbWorksheets,
        size,
      });
    }

    const dbWsSet = new Set();
    for (const db of dashboards) {
      for (const wName of db.worksheets) dbWsSet.add(wName);
    }
    for (const ws of worksheets) {
      ws.on_dashboard = dashboards.length > 0 ? dbWsSet.has(ws.name) : true;
      ws.is_blended = ws.datasources.filter((d) => d !== "Parameters").length > 1;
    }

    // Cross-reference calculated fields
    const actionsElem = firstChild(rootElem, "actions");
    const extraRefText =
      dsFilterBlobs.join("\n") + "\n" + (actionsElem ? serializeElement(actionsElem) : "");

    const wsCalcMap = new Map();
    for (const ws of worksheets) wsCalcMap.set(ws.name, []);

    const referencedBy = new Map();
    const calcByKey = new Map();
    const dsCaptionMaps = new Map();
    for (const c of rawCalcs) {
      const key = c.datasource_id + "\0" + c.name;
      referencedBy.set(key, []);
      calcByKey.set(key, c);
      if (!dsCaptionMaps.has(c.datasource_id)) {
        dsCaptionMaps.set(c.datasource_id, new Map());
      }
      dsCaptionMaps.get(c.datasource_id).set(c.name, `[${c.caption}]`);
    }

    for (const c of rawCalcs) {
      const cleanFormula = stripCommentsAndStrings(c.formula);
      const cKey = c.datasource_id + "\0" + c.name;
      for (const other of rawCalcs) {
        if (other === c || other.datasource_id !== c.datasource_id) continue;
        if (cleanFormula.includes(other.name)) {
          const oKey = other.datasource_id + "\0" + other.name;
          referencedBy.get(oKey).push(cKey);
        }
      }
    }

    const directWsRefs = new Map();
    const directExtraRefs = new Set();
    for (const c of rawCalcs) {
      const key = c.datasource_id + "\0" + c.name;
      const colToken = c.name;
      const bareToken = colToken.replace(/^\[|\]$/g, "");
      const pattern = new RegExp(
        escapeRegExp(colToken) + "|:" + escapeRegExp(bareToken) + ":"
      );

      const matchedWs = [];
      for (const [wsName, wsXml] of worksheetBlobs.entries()) {
        if (pattern.test(wsXml)) {
          matchedWs.push(wsName);
          wsCalcMap.get(wsName).push(c.caption);
        }
      }
      matchedWs.sort();
      directWsRefs.set(key, matchedWs);
      if (pattern.test(extraRefText)) {
        directExtraRefs.add(key);
      }
    }

    const activeKeys = new Set();
    for (const [key, wsList] of directWsRefs.entries()) {
      if (wsList.length > 0 || directExtraRefs.has(key)) {
        activeKeys.add(key);
      }
    }
    let changed = true;
    while (changed) {
      changed = false;
      for (const [key, parents] of referencedBy.entries()) {
        if (!activeKeys.has(key) && parents.some((p) => activeKeys.has(p))) {
          activeKeys.add(key);
          changed = true;
        }
      }
    }

    const calculatedFields = rawCalcs.map((c) => {
      const key = c.datasource_id + "\0" + c.name;
      const wsList = directWsRefs.get(key) || [];
      const refByCaptions = Array.from(
        new Set((referencedBy.get(key) || []).map((p) => calcByKey.get(p).caption))
      ).sort();
      const isUnused = !activeKeys.has(key);

      let readable = c.formula;
      const captionMap = dsCaptionMaps.get(c.datasource_id);
      if (captionMap) {
        for (const [internalId, friendly] of captionMap.entries()) {
          if (internalId !== friendly && readable.includes(internalId)) {
            readable = readable.split(internalId).join(friendly);
          }
        }
      }
      for (const [pInternal, pCaption] of Object.entries(parameterMap)) {
        const pToken = `[Parameters].${pInternal}`;
        const pFriendly = `[Parameters].[${pCaption}]`;
        if (readable.includes(pToken)) {
          readable = readable.split(pToken).join(pFriendly);
        }
      }

      return {
        datasource: c.datasource,
        name: c.name,
        caption: c.caption,
        datatype: c.datatype,
        role: c.role,
        formula: c.formula,
        formula_readable: readable,
        is_lod: c.is_lod,
        lod_types: c.lod_types,
        lod_nesting_depth: c.lod_nesting_depth,
        is_table_calc: c.is_table_calc,
        table_calc_functions: c.table_calc_functions,
        uses_rls: c.uses_rls,
        rls_functions: c.rls_functions,
        uses_parameter: c.uses_parameter,
        parameters_used: c.parameters_used,
        referenced_in_worksheets: wsList.length > 0,
        worksheets: wsList,
        referenced_by_calcs: refByCaptions,
        is_unused: isUnused,
      };
    });

    for (const ws of worksheets) {
      ws.calc_fields_used = Array.from(new Set(wsCalcMap.get(ws.name) || [])).sort();
    }

    const complexity = computeComplexity({
      dataSourcesCount: dataSources.length,
      customSqlCount: allCustomSql.length,
      parametersCount: parameters.length,
      worksheets,
      dashboardsCount: dashboards.length,
      calculatedFields,
    });

    const activeCount = calculatedFields.filter((c) => !c.is_unused).length;
    const unusedCount = calculatedFields.length - activeCount;
    const blendedWsCount = worksheets.filter((ws) => ws.on_dashboard && ws.is_blended).length;
    const offDbWsCount = worksheets.filter((ws) => !ws.on_dashboard).length;
    const rlsActiveCount = calculatedFields.filter((c) => !c.is_unused && c.uses_rls).length;

    return {
      metadata: {
        file_name: fileName,
        source_type: sourceType,
        xml_version: getAttr(rootElem, "version"),
        source_build: getAttr(rootElem, "source-build"),
        source_platform: getAttr(rootElem, "source-platform"),
        redacted: redact,
        counts: {
          data_sources: dataSources.length,
          custom_sql_queries: allCustomSql.length,
          blended_worksheets: blendedWsCount,
          rls_user_calcs: rlsActiveCount,
          parameters: parameters.length,
          calculated_fields: calculatedFields.length,
          active_calculated_fields: activeCount,
          unused_calculated_fields: unusedCount,
          lod_expressions: calculatedFields.filter((c) => c.is_lod).length,
          table_calculations: calculatedFields.filter((c) => c.is_table_calc).length,
          worksheets: worksheets.length,
          off_dashboard_worksheets: offDbWsCount,
          dashboards: dashboards.length,
        },
      },
      complexity,
      data_sources: dataSources,
      parameters,
      calculated_fields: calculatedFields,
      worksheets,
      dashboards,
    };
  }

  function parseXmlStringToRoot(xmlText, customXmlParser) {
    if (typeof customXmlParser === "function") {
      return customXmlParser(xmlText);
    }
    if (typeof DOMParser !== "undefined") {
      const parser = new DOMParser();
      const doc = parser.parseFromString(xmlText, "application/xml");
      const parseErr = doc.getElementsByTagName("parsererror");
      if (parseErr && parseErr.length > 0) {
        throw new Error("Malformed Tableau XML: " + parseErr[0].textContent.trim());
      }
      return doc.documentElement;
    }
    throw new Error("No XML parser available (DOMParser missing and no customXmlParser supplied).");
  }

  async function auditFileBytes(arrayBufferOrUint8, { fileName = "workbook.twb", redact = true, customXmlParser = null } = {}) {
    const uint8 =
      arrayBufferOrUint8 instanceof Uint8Array
        ? arrayBufferOrUint8
        : new Uint8Array(arrayBufferOrUint8);

    let xmlText;
    let sourceType;
    if (fileName.toLowerCase().endsWith(".twbx") || isZipBytes(uint8)) {
      const extracted = await extractTwbFromZipBytes(uint8);
      xmlText = extracted.xmlText;
      sourceType = "twbx";
    } else {
      xmlText = new TextDecoder("utf-8").decode(uint8);
      sourceType = "twb";
    }

    const rootElem = parseXmlStringToRoot(xmlText, customXmlParser);
    return parseWorkbookRoot(rootElem, { fileName, sourceType, redact });
  }

  function csvCell(val) {
    const s = val === null || val === undefined ? "" : String(val);
    if (/[",\r\n]/.test(s)) {
      return '"' + s.replace(/"/g, '""') + '"';
    }
    return s;
  }

  function exportCalcsCsv(report) {
    const headers = [
      "Datasource",
      "Caption",
      "Internal Name",
      "Datatype",
      "Role",
      "Status",
      "Is LOD",
      "LOD Types",
      "LOD Nesting Depth",
      "Is Table Calc",
      "Table Calc Functions",
      "Uses RLS",
      "RLS Functions",
      "Uses Parameter",
      "Parameters Used",
      "Worksheet Count",
      "Worksheets",
      "Referenced By Calcs",
      "Formula (Readable)",
      "Formula (Raw)",
    ];
    const rows = [headers.map(csvCell).join(",")];
    for (const c of report.calculated_fields || []) {
      rows.push(
        [
          c.datasource,
          c.caption,
          c.name,
          c.datatype || "",
          c.role || "",
          c.is_unused ? "Unused / Orphan" : "Active",
          c.is_lod ? "Yes" : "No",
          (c.lod_types || []).join("; "),
          c.lod_nesting_depth,
          c.is_table_calc ? "Yes" : "No",
          (c.table_calc_functions || []).join("; "),
          c.uses_rls ? "Yes" : "No",
          (c.rls_functions || []).join("; "),
          c.uses_parameter ? "Yes" : "No",
          (c.parameters_used || []).join("; "),
          (c.worksheets || []).length,
          (c.worksheets || []).join("; "),
          (c.referenced_by_calcs || []).join("; "),
          c.formula_readable || c.formula,
          c.formula,
        ]
          .map(csvCell)
          .join(",")
      );
    }
    return rows.join("\r\n");
  }

  return {
    SCORING_RULES,
    stripCommentsAndStrings,
    analyzeLod,
    analyzeFormula,
    extractTwbFromZipBytes,
    parseWorkbookRoot,
    auditFileBytes,
    exportCalcsCsv,
  };
});

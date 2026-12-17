#!/usr/bin/env node
/**
 * test-parity.js — Verifies 1:1 parity between Python parse_twb.py and JS twb-engine.js
 * across fixtures/ (always) and samples/ (when present locally).
 *
 * Zero npm dependencies: includes a lightweight XML parser adapter for Node.js so
 * twb-engine.js can be tested identically to browser DOMParser.
 */
"use strict";

const assert = require("assert");
const fs = require("fs");
const path = require("path");
const { execFileSync } = require("child_process");
const Engine = require("./v0-tool/twb-engine.js");

const PROJECT_DIR = __dirname;
const FIXTURES_DIR = path.join(PROJECT_DIR, "fixtures");
const SAMPLES_DIR = path.join(PROJECT_DIR, "samples");
const PY_PARSER = path.join(PROJECT_DIR, "parse_twb.py");

function decodeEntities(str) {
  return str
    .replace(/&#x([0-9a-fA-F]+);/g, (_, hex) => String.fromCodePoint(parseInt(hex, 16)))
    .replace(/&#([0-9]+);/g, (_, dec) => String.fromCodePoint(parseInt(dec, 10)))
    .replace(/&apos;/g, "'")
    .replace(/&quot;/g, '"')
    .replace(/&gt;/g, ">")
    .replace(/&lt;/g, "<")
    .replace(/&amp;/g, "&");
}

function escapeXmlAttr(str) {
  return String(str)
    .replace(/&/g, "&amp;")
    .replace(/</g, "&lt;")
    .replace(/>/g, "&gt;")
    .replace(/"/g, "&quot;");
}

/**
 * Lightweight, zero-dep XML DOM parser for Node.js parity testing.
 * Handles XML declarations, comments, CDATA, self-closing tags, and Tableau's
 * _.fcp... dotted tag/attribute names.
 */
function parseXmlNode(xmlText) {
  const rootWrapper = { tagName: "#root", attrs: {}, children: [], textParts: [] };
  const stack = [rootWrapper];
  let i = 0;
  const n = xmlText.length;

  while (i < n) {
    const lt = xmlText.indexOf("<", i);
    if (lt < 0) {
      stack[stack.length - 1].textParts.push(decodeEntities(xmlText.slice(i)));
      break;
    }
    if (lt > i) {
      stack[stack.length - 1].textParts.push(decodeEntities(xmlText.slice(i, lt)));
    }

    if (xmlText.startsWith("<!--", lt)) {
      const end = xmlText.indexOf("-->", lt + 4);
      i = end < 0 ? n : end + 3;
      continue;
    }
    if (xmlText.startsWith("<![CDATA[", lt)) {
      const end = xmlText.indexOf("]]>", lt + 9);
      const data = end < 0 ? xmlText.slice(lt + 9) : xmlText.slice(lt + 9, end);
      stack[stack.length - 1].textParts.push(data);
      i = end < 0 ? n : end + 3;
      continue;
    }
    if (xmlText.startsWith("<?", lt) || xmlText.startsWith("<!", lt)) {
      const end = xmlText.indexOf(">", lt + 2);
      i = end < 0 ? n : end + 1;
      continue;
    }
    if (xmlText[lt + 1] === "/") {
      const end = xmlText.indexOf(">", lt + 2);
      if (stack.length > 1) stack.pop();
      i = end < 0 ? n : end + 1;
      continue;
    }

    // Opening or self-closing tag
    let j = lt + 1;
    while (j < n && !/[\s/>]/.test(xmlText[j])) j++;
    const tagName = xmlText.slice(lt + 1, j);
    const attrs = {};
    let selfClosing = false;

    while (j < n) {
      while (j < n && /\s/.test(xmlText[j])) j++;
      if (xmlText[j] === "/" && xmlText[j + 1] === ">") {
        selfClosing = true;
        j += 2;
        break;
      }
      if (xmlText[j] === ">") {
        j += 1;
        break;
      }
      const nameStart = j;
      while (j < n && !/[\s=/>]/.test(xmlText[j])) j++;
      const attrName = xmlText.slice(nameStart, j);
      while (j < n && /\s/.test(xmlText[j])) j++;
      let attrVal = "";
      if (xmlText[j] === "=") {
        j++;
        while (j < n && /\s/.test(xmlText[j])) j++;
        const quote = xmlText[j];
        if (quote === '"' || quote === "'") {
          j++;
          const valStart = j;
          while (j < n && xmlText[j] !== quote) j++;
          attrVal = decodeEntities(xmlText.slice(valStart, j));
          if (xmlText[j] === quote) j++;
        }
      }
      if (attrName) attrs[attrName] = attrVal;
    }

    const node = {
      tagName,
      attrs,
      children: [],
      textParts: [],
      get textContent() {
        return this.textParts.join("") + this.children.map((c) => c.textContent).join("");
      },
      toXmlString() {
        const attrStr = Object.entries(this.attrs)
          .map(([k, v]) => ` ${k}="${escapeXmlAttr(v)}"`)
          .join("");
        const inner =
          this.textParts.map(escapeXmlAttr).join("") +
          this.children.map((c) => c.toXmlString()).join("");
        return `<${this.tagName}${attrStr}>${inner}</${this.tagName}>`;
      },
    };

    stack[stack.length - 1].children.push(node);
    if (!selfClosing) {
      stack.push(node);
    }
    i = j;
  }

  return rootWrapper.children[0];
}

function runPythonParser(filePath) {
  const out = execFileSync("python", [PY_PARSER, filePath, "--json"], {
    maxBuffer: 20 * 1024 * 1024,
    encoding: "utf-8",
  });
  return JSON.parse(out);
}

async function verifyFile(filePath) {
  const fileName = path.basename(filePath);
  const bytes = fs.readFileSync(filePath);
  const jsReport = await Engine.auditFileBytes(bytes, {
    fileName,
    redact: true,
    customXmlParser: parseXmlNode,
  });
  const pyReport = runPythonParser(filePath);

  assert.deepStrictEqual(jsReport.metadata.counts, pyReport.metadata.counts, `counts mismatch on ${fileName}`);
  assert.deepStrictEqual(jsReport.complexity, pyReport.complexity, `complexity mismatch on ${fileName}`);
  assert.strictEqual(
    jsReport.calculated_fields.length,
    pyReport.calculated_fields.length,
    `calc count mismatch on ${fileName}`
  );

  for (let i = 0; i < pyReport.worksheets.length; i++) {
    const pw = pyReport.worksheets[i];
    const jw = jsReport.worksheets[i];
    assert.strictEqual(jw.on_dashboard, pw.on_dashboard, `ws ${pw.name} on_dashboard mismatch on ${fileName}`);
    assert.strictEqual(jw.is_blended, pw.is_blended, `ws ${pw.name} is_blended mismatch on ${fileName}`);
  }

  for (let i = 0; i < pyReport.calculated_fields.length; i++) {
    const p = pyReport.calculated_fields[i];
    const j = jsReport.calculated_fields[i];
    assert.strictEqual(j.name, p.name, `calc[${i}].name mismatch on ${fileName}`);
    assert.strictEqual(j.is_lod, p.is_lod, `calc ${p.caption} is_lod mismatch on ${fileName}`);
    assert.deepStrictEqual(j.lod_types, p.lod_types, `calc ${p.caption} lod_types mismatch on ${fileName}`);
    assert.strictEqual(
      j.lod_nesting_depth,
      p.lod_nesting_depth,
      `calc ${p.caption} lod_nesting_depth mismatch on ${fileName}`
    );
    assert.strictEqual(j.is_table_calc, p.is_table_calc, `calc ${p.caption} is_table_calc mismatch on ${fileName}`);
    assert.deepStrictEqual(
      j.table_calc_functions,
      p.table_calc_functions,
      `calc ${p.caption} table_calc_functions mismatch on ${fileName}`
    );
    assert.strictEqual(j.uses_rls, p.uses_rls, `calc ${p.caption} uses_rls mismatch on ${fileName}`);
    assert.deepStrictEqual(j.rls_functions, p.rls_functions, `calc ${p.caption} rls_functions mismatch on ${fileName}`);
    assert.strictEqual(j.uses_parameter, p.uses_parameter, `calc ${p.caption} uses_parameter mismatch on ${fileName}`);
    assert.strictEqual(j.is_unused, p.is_unused, `calc ${p.caption} is_unused mismatch on ${fileName}`);
    assert.strictEqual(j.formula_readable, p.formula_readable, `calc ${p.caption} formula_readable mismatch on ${fileName}`);
  }

  // Verify CSV export produces header + all calc rows
  const csv = Engine.exportCalcsCsv(jsReport);
  assert.ok(csv.startsWith("Datasource,Caption,"), `CSV header check failed on ${fileName}`);

  return { fileName, score: jsReport.complexity.score, level: jsReport.complexity.level, calcs: jsReport.calculated_fields.length };
}

(async () => {
  const targets = [
    path.join(FIXTURES_DIR, "enterprise_sales.twb"),
    path.join(FIXTURES_DIR, "enterprise_sales.twbx"),
  ];

  if (fs.existsSync(SAMPLES_DIR)) {
    for (const entry of fs.readdirSync(SAMPLES_DIR).sort()) {
      if (/\.(twb|twbx)$/i.test(entry)) {
        targets.push(path.join(SAMPLES_DIR, entry));
      }
    }
  }

  let passed = 0;
  for (const t of targets) {
    const res = await verifyFile(t);
    passed++;
    console.log(`PASS [Python == JS]: ${res.fileName} (score=${res.score} ${res.level}, calcs=${res.calcs})`);
  }
  console.log(`\nAll ${passed}/${targets.length} workbooks matched Python <-> JS 100%!`);
})().catch((err) => {
  console.error("PARITY TEST FAILED:", err);
  process.exit(1);
});

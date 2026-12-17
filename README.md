# `twb-pbi-auditor` — Tableau → Power BI Migration Auditor & Blueprint Engine

**Live Auditor:** https://twb-pbi-auditor.mf-house-projects.workers.dev  
**Sample 48h Blueprint (Demo Before → After):** https://twb-pbi-auditor.mf-house-projects.workers.dev/sample-blueprint.html

Deterministic, zero-dependency Tableau (`.twb` / `.twbx`) XML parser, complexity auditor, and Power BI migration starter engine built in two 1:1 parity layers:

1. **Layer 1 (`v0-tool/`):** 100% client-side, zero-upload HTML/JS web auditor (`v0-tool/index.html` + `v0-tool/twb-engine.js`) with browser-enforced `connect-src 'none'; form-action 'none'` CSP. Reads only the `.twb` XML entry inside large `.twbx` packages (skipping `.hyper` data extracts), scores migration effort using calibrated v2 weights, flags LODs / table calcs / blended worksheets / RLS user functions / unused orphans, and exports CSV, Blueprint JSON, or Executive PDF.
2. **Layer 2 (`parse_twb.py` + `generate_blueprint.py`):** Stdlib-only Python CLI parser & Blueprint generator that consumes `.twb`, `.twbx`, or Layer 1 redacted Blueprint JSON to emit `BLUEPRINT.md`, a starter Power BI TMDL measures table (`starter.tmdl`), and a bounded `llm_prompt.md` (with optional cached `--llm` mode).

## Calibrated v2 Complexity Scoring

Transparent, deterministic rules synced 1:1 between `parse_twb.py` and `v0-tool/twb-engine.js`:

- **Enterprise landmines:** Multi-datasource blended worksheets (`×6`), Custom SQL queries (`×6`), Row-Level Security functions (`USERNAME`/`ISMEMBEROF`/etc., `×6`), data sources (`×3`), dashboards (`×4`).
- **DAX rewrite risk (tapered for repeated patterns):** Active LODs (`×5` up to 5, `×3` beyond, `+3` nested), Active Table Calcs (`×7` up to 5, `×4` beyond), Parameters (`×1.5` up to 10, `×0.5` beyond), Standard Active Calcs (`×0.5`).
- **Anti-bloat hygiene:** Off-dashboard worksheets and unused/orphan calculated fields are excluded from the score and surfaced separately; on-dashboard worksheets taper after 20 (`×1`, then `×0.5`) so KPI-tile sprawl doesn't inflate effort.
- **Effort bands (Build + QA estimate from workbook XML):**
  - `Low (<30 pts)`: `0.5–2 days (4–16 hrs)`
  - `Medium (30–79 pts)`: `2–5 days (16–40 hrs)`
  - `High (80–149 pts)`: `1–2 weeks (40–80 hrs)`
  - `Very High (150+ pts)`: `2–4 weeks (80–160 hrs)`

## Quick Start (Layer 1 — Browser Web Auditor)

Open `v0-tool/index.html` directly in Chrome, Edge, Firefox, or Safari (no build step or server required):

- Drag & drop any `.twb` or `.twbx` workbook (including 40+ MB packaged workbooks), or click **Load Demo Workbook**.
- Export the calculated-fields inventory as **CSV**, the structured audit as **Blueprint JSON**, or print an executive summary as **PDF**.

## Usage (Layer 2 — Python CLI & Blueprint Engine)

Requires Python 3.9+ (standard library only). Optional: Node.js 18+ for the Python ↔ JS parity harness.

```powershell
# Print readable CLI audit report
python parse_twb.py fixtures/enterprise_sales.twb

# Works identically on packaged .twbx archives
python parse_twb.py fixtures/enterprise_sales.twbx

# Emit structured JSON to stdout or save to a file
python parse_twb.py fixtures/enterprise_sales.twb --json
python parse_twb.py fixtures/enterprise_sales.twb --out report.json

# Generate Power BI Migration Blueprint (BLUEPRINT.md + starter.tmdl + llm_prompt.md)
# Works on .twb, .twbx, OR a redacted Blueprint JSON exported from Layer 1
python generate_blueprint.py fixtures/enterprise_sales.twb --out-dir blueprints/demo

# Preview optional AI refinement token cost without calling any external API
python generate_blueprint.py fixtures/enterprise_sales.twb --out-dir blueprints/demo --llm --dry-run

# Show raw server/database/file names instead of deterministic redaction (local use only)
python parse_twb.py path/to/workbook.twbx --no-redact
```

## Testing Real Tableau Public Workbooks

Drop any `.twb` or `.twbx` files downloaded from Tableau Public into `samples/` (gitignored so downloaded or client workbooks are never accidentally committed):

```powershell
python parse_twb.py samples/<your-workbook>.twbx
```

## Running Tests

```powershell
# Python unit tests (15 tests)
python -m unittest discover -v

# Python <-> JS 1:1 parity tests across fixtures/ and any local samples/
node test_parity.js
```

## Deploying Layer 1 to Cloudflare Workers

```powershell
npx wrangler deploy --config wrangler.jsonc
```

## Repository Structure

- `v0-tool/index.html` — Layer 1 zero-upload client-side web auditor UI.
- `v0-tool/sample-blueprint.html` — Sample 48h deliverable matching the built-in Demo Workbook (Before → After).
- `v0-tool/twb-engine.js` — Zero-dependency JS port of `parse_twb.py` (with selective ZIP Central Directory reader for `.twbx`).
- `v0-tool/_headers` — Strict CSP (`connect-src 'none'; form-action 'none'`) and security headers for Cloudflare.
- `wrangler.jsonc` — Cloudflare Workers static-assets deployment config.
- `parse_twb.py` — Layer 2 Python CLI parser, formula analyzer, v2 complexity scorer, and JSON emitter.
- `generate_blueprint.py` — Layer 2 DAX starter transpiler, Star Schema recommender, TMDL generator, and optional cached LLM refinement CLI.
- `fixtures/enterprise_sales.twb` & `.twbx` — Synthetic realistic Tableau Desktop workbook fixtures.
- `test_parse_twb.py` & `test_blueprint.py` — Standard-library `unittest` suites.
- `test_parity.js` — Node.js parity harness verifying 100% Python ↔ JS match.
- `.env.example` — Template for optional `--llm` mode (copy to gitignored `.env`).

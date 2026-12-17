#!/usr/bin/env python3
"""Unit tests for Layer 2 generate_blueprint.py (stdlib unittest only)."""

from __future__ import annotations

import io
import json
import tempfile
import unittest
from contextlib import redirect_stdout
from pathlib import Path

from generate_blueprint import build_blueprint, main, translate_calc_to_dax
from parse_twb import parse_workbook

PROJECT_DIR = Path(__file__).resolve().parent
TWB_FIXTURE = PROJECT_DIR / "fixtures" / "enterprise_sales.twb"


class TestBlueprintEngine(unittest.TestCase):
    def test_build_blueprint_from_twb_fixture(self) -> None:
        res = build_blueprint(TWB_FIXTURE)
        dax_by_cap = {d["caption"]: d for d in res["dax_translations"]}

        # 9 active calcs scaffolded; 2 unused/orphan calcs excluded
        self.assertEqual(len(res["dax_translations"]), 9)
        self.assertNotIn("Legacy Discount Test (Unused)", dax_by_cap)
        self.assertNotIn("Draft Regional LOD (Unused)", dax_by_cap)

        # FIXED LOD -> CALCULATE + ALLEXCEPT
        self.assertIn("ALLEXCEPT", dax_by_cap["Customer Lifetime Sales"]["dax_starter"])
        self.assertEqual(dax_by_cap["Customer Lifetime Sales"]["confidence"], "Medium")

        # INCLUDE LOD -> AVERAGEX(VALUES(...), CALCULATE(...))
        self.assertIn("AVERAGEX", dax_by_cap["Avg Region Order Value"]["dax_starter"])

        # Table calcs -> Manual Review + WINDOW/RANKX templates
        self.assertEqual(dax_by_cap["Rolling 3M Sales"]["confidence"], "Manual Review")
        self.assertIn("WINDOW(", dax_by_cap["Rolling 3M Sales"]["dax_starter"])
        self.assertEqual(dax_by_cap["Cumulative Revenue"]["confidence"], "Manual Review")
        self.assertIn("WINDOW(1, ABS, 0, REL", dax_by_cap["Cumulative Revenue"]["dax_starter"])

        # Star schema: 2 fact tables + 2 parameter tables
        schema = res["star_schema"]
        self.assertEqual(len(schema["fact_tables"]), 2)
        param_tables = [t for t in schema["dimension_and_param_tables"] if t["name"].startswith("Param_")]
        self.assertEqual(len(param_tables), 2)

        # TMDL sanity
        self.assertIn("table '_Measures'", res["tmdl"])
        self.assertIn("measure 'Profit Ratio'", res["tmdl"])
        self.assertNotIn("Legacy Discount Test", res["tmdl"])

        # Markdown sanity
        self.assertIn("# Power BI Migration Blueprint", res["markdown"])
        self.assertIn("## 3. Custom SQL Migration Plan", res["markdown"])
        self.assertIn("FROM analytics.fact_orders", res["markdown"])

    def test_build_blueprint_from_layer1_json(self) -> None:
        with tempfile.TemporaryDirectory() as tmp:
            json_path = Path(tmp) / "exported_blueprint.json"
            json_path.write_text(json.dumps(parse_workbook(TWB_FIXTURE)), encoding="utf-8")
            res = build_blueprint(json_path)
            self.assertEqual(len(res["dax_translations"]), 9)
            self.assertEqual(res["report"]["complexity"]["score"], 65)

    def test_simple_function_transpilation(self) -> None:
        item = translate_calc_to_dax(
            {
                "caption": "Safe Active Customers",
                "datasource": "Orders",
                "formula": "IF COUNTD([Customer ID]) > 0 THEN ZN([Sales]) ELSE 0 END",
                "formula_readable": "IF COUNTD([Customer ID]) > 0 THEN ZN([Sales]) ELSE 0 END",
                "is_lod": False,
                "lod_types": [],
                "lod_nesting_depth": 0,
                "is_table_calc": False,
                "table_calc_functions": [],
                "uses_parameter": False,
                "parameters_used": [],
                "worksheets": ["Sheet 1"],
            }
        )
        self.assertEqual(item["confidence"], "High")
        self.assertIn("DISTINCTCOUNT([Customer ID])", item["dax_starter"])
        self.assertIn("COALESCE([Sales], 0)", item["dax_starter"])
        self.assertTrue(item["dax_starter"].startswith("IF("))

    def test_cli_out_dir_and_llm_dry_run(self) -> None:
        with tempfile.TemporaryDirectory() as tmp:
            out_dir = Path(tmp) / "bp_out"
            buf = io.StringIO()
            with redirect_stdout(buf):
                rc = main([str(TWB_FIXTURE), "--out-dir", str(out_dir), "--llm", "--dry-run"])
            self.assertEqual(rc, 0)
            self.assertTrue((out_dir / "BLUEPRINT.md").exists())
            self.assertTrue((out_dir / "starter.tmdl").exists())
            self.assertTrue((out_dir / "llm_prompt.md").exists())
            self.assertIn("LLM Status : dry_run", buf.getvalue())


if __name__ == "__main__":
    unittest.main()

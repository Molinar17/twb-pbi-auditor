#!/usr/bin/env python3
"""Unit tests for parse_twb.py (stdlib unittest only)."""

from __future__ import annotations

import io
import json
import tempfile
import unittest
import zipfile
from contextlib import redirect_stdout
from pathlib import Path

from parse_twb import analyze_formula, main, parse_workbook

PROJECT_DIR = Path(__file__).resolve().parent
FIXTURES_DIR = PROJECT_DIR / "fixtures"
TWB_FIXTURE = FIXTURES_DIR / "enterprise_sales.twb"
TWBX_FIXTURE = FIXTURES_DIR / "enterprise_sales.twbx"


class TestEnterpriseFixture(unittest.TestCase):
    def test_parse_twb_fixture_full(self) -> None:
        report = parse_workbook(TWB_FIXTURE)
        meta = report["metadata"]
        counts = meta["counts"]

        self.assertEqual(meta["file_name"], "enterprise_sales.twb")
        self.assertEqual(meta["source_type"], "twb")
        self.assertEqual(meta["xml_version"], "18.1")
        self.assertIn("2024.2.0", meta["source_build"])
        self.assertTrue(meta["redacted"])

        self.assertEqual(counts["data_sources"], 2)
        self.assertEqual(counts["custom_sql_queries"], 1)
        self.assertEqual(counts["parameters"], 2)
        self.assertEqual(counts["calculated_fields"], 11)
        self.assertEqual(counts["active_calculated_fields"], 9)
        self.assertEqual(counts["unused_calculated_fields"], 2)
        self.assertEqual(counts["lod_expressions"], 4)  # 3 active + 1 unused
        self.assertEqual(counts["table_calculations"], 3)
        self.assertEqual(counts["worksheets"], 4)
        self.assertEqual(counts["dashboards"], 2)

        # Redaction check: raw host/db/path/username must not leak in serialized JSON
        serialized = json.dumps(report)
        self.assertNotIn("pg-prod-01.corp.internal", serialized)
        self.assertNotIn("prod_analytics_dw", serialized)
        self.assertNotIn("Q4_Regional_Targets.xlsx", serialized)
        self.assertNotIn("bi_readonly", serialized)

        # Custom SQL extracted
        pg_ds = report["data_sources"][0]
        self.assertEqual(pg_ds["custom_sql_count"], 1)
        self.assertIn("FROM analytics.fact_orders", pg_ds["custom_sql"][0]["sql"])

        # Calculated fields verification
        by_caption = {c["caption"]: c for c in report["calculated_fields"]}

        # LOD types
        self.assertTrue(by_caption["Customer Lifetime Sales"]["is_lod"])
        self.assertEqual(by_caption["Customer Lifetime Sales"]["lod_types"], ["FIXED"])
        self.assertTrue(by_caption["Avg Region Order Value"]["is_lod"])
        self.assertEqual(by_caption["Avg Region Order Value"]["lod_types"], ["INCLUDE"])
        self.assertTrue(by_caption["Pct of Total Excl Segment"]["is_lod"])
        self.assertEqual(by_caption["Pct of Total Excl Segment"]["lod_types"], ["EXCLUDE"])

        # Table calculations
        self.assertTrue(by_caption["Rolling 3M Sales"]["is_table_calc"])
        self.assertEqual(by_caption["Rolling 3M Sales"]["table_calc_functions"], ["WINDOW_SUM"])
        self.assertTrue(by_caption["Cumulative Revenue"]["is_table_calc"])
        self.assertEqual(by_caption["Cumulative Revenue"]["table_calc_functions"], ["RUNNING_SUM"])
        self.assertTrue(by_caption["Top N Customer Flag"]["is_table_calc"])
        self.assertEqual(by_caption["Top N Customer Flag"]["table_calc_functions"], ["INDEX"])
        self.assertTrue(by_caption["Top N Customer Flag"]["uses_parameter"])
        self.assertEqual(by_caption["Top N Customer Flag"]["parameters_used"], ["Top N Customers"])

        # Parameter usage & calc-to-calc reference
        self.assertTrue(by_caption["Meets Target Margin"]["uses_parameter"])
        self.assertEqual(by_caption["Meets Target Margin"]["parameters_used"], ["Target Margin %"])
        self.assertIn("Meets Target Margin", by_caption["Profit Ratio"]["referenced_by_calcs"])

        # Unused / orphan fields
        self.assertTrue(by_caption["Legacy Discount Test (Unused)"]["is_unused"])
        self.assertFalse(by_caption["Legacy Discount Test (Unused)"]["referenced_in_worksheets"])
        self.assertTrue(by_caption["Draft Regional LOD (Unused)"]["is_unused"])
        self.assertTrue(by_caption["Draft Regional LOD (Unused)"]["is_lod"])

        # Calibrated v2 complexity score verification:
        # 2 ds (6) + 1 custom sql (6) + 0 blended (0) + 0 RLS (0) + 3 std active calcs (ceil 1.5 = 2)
        # + 3 active LOD (15) + 0 nested LOD (0) + 3 active table calcs (21)
        # + 2 params (ceil 3 = 3) + 4 on-dashboard worksheets (4) + 2 dashboards (8) = 65 (Medium)
        comp = report["complexity"]
        self.assertEqual(comp["scoring_version"], "v2")
        self.assertEqual(comp["score"], 65)
        self.assertEqual(comp["level"], "Medium")
        self.assertEqual(comp["estimated_pbi_effort"], "2-5 days (16-40 hrs)")
        self.assertEqual(comp["dead_weight_unused_calcs"], 2)
        self.assertEqual(comp["off_dashboard_worksheets"], 0)

    def test_parse_twbx_matches_twb(self) -> None:
        twb_report = parse_workbook(TWB_FIXTURE)
        twbx_report = parse_workbook(TWBX_FIXTURE)

        self.assertEqual(twbx_report["metadata"]["source_type"], "twbx")
        self.assertEqual(twbx_report["metadata"]["file_name"], "enterprise_sales.twbx")

        # Everything except file_name and source_type must match identically
        twb_report["metadata"].pop("file_name")
        twb_report["metadata"].pop("source_type")
        twbx_report["metadata"].pop("file_name")
        twbx_report["metadata"].pop("source_type")
        self.assertEqual(twb_report, twbx_report)

    def test_no_redact_mode(self) -> None:
        report = parse_workbook(TWB_FIXTURE, redact=False)
        pg_conn = report["data_sources"][0]["connections"][0]
        self.assertEqual(pg_conn["server"], "pg-prod-01.corp.internal")
        self.assertEqual(pg_conn["database"], "prod_analytics_dw")
        # Username is still never emitted
        self.assertNotIn("username", pg_conn)


class TestEdgeCases(unittest.TestCase):
    def test_empty_workbook_missing_sections(self) -> None:
        with tempfile.TemporaryDirectory() as tmp:
            p = Path(tmp) / "empty.twb"
            p.write_text("<workbook version='18.1'></workbook>", encoding="utf-8")
            report = parse_workbook(p)
            self.assertEqual(report["metadata"]["counts"]["data_sources"], 0)
            self.assertEqual(report["metadata"]["counts"]["calculated_fields"], 0)
            self.assertEqual(report["metadata"]["counts"]["worksheets"], 0)
            self.assertEqual(report["metadata"]["counts"]["dashboards"], 0)
            self.assertEqual(report["complexity"]["score"], 0)
            self.assertEqual(report["complexity"]["level"], "Low")

    def test_nested_lod_and_shorthand_lod(self) -> None:
        nested = analyze_formula(
            "{ FIXED [Region] : AVG({ INCLUDE [Order ID] : SUM([Sales]) }) }",
            {},
        )
        self.assertTrue(nested["is_lod"])
        self.assertEqual(nested["lod_types"], ["FIXED", "INCLUDE"])
        self.assertEqual(nested["lod_nesting_depth"], 2)

        shorthand = analyze_formula("SUM([Sales]) / { SUM([Sales]) }", {})
        self.assertTrue(shorthand["is_lod"])
        self.assertEqual(shorthand["lod_types"], ["SHORTHAND"])
        self.assertEqual(shorthand["lod_nesting_depth"], 1)

        # Shorthand LOD wrapping an explicit FIXED LOD (real Tableau Public pattern)
        wrapped = analyze_formula(
            "{ AVG( { FIXED DATETRUNC('month', [Order Date]) : SUM([Sales]) } ) }",
            {},
        )
        self.assertTrue(wrapped["is_lod"])
        self.assertEqual(wrapped["lod_types"], ["FIXED", "SHORTHAND"])
        self.assertEqual(wrapped["lod_nesting_depth"], 2)

    def test_bins_excluded_and_readable_formula_resolved(self) -> None:
        xml = """<?xml version='1.0' encoding='utf-8'?>
        <workbook version='18.1'>
          <datasources>
            <datasource name='Parameters'>
              <column name='[Parameter 1]' caption='Target' datatype='real' value='0.2' />
            </datasource>
            <datasource name='ds1' caption='Sales'>
              <column name='[Profit (bin)]' caption='Profit (bin)' datatype='integer' role='dimension'>
                <calculation class='bin' decimals='2' formula='[Profit]' peg='0' size='200' />
              </column>
              <column name='[Calculation_1]' caption='Margin' datatype='real' role='measure'>
                <calculation class='tableau' formula='SUM([Profit]) / SUM([Sales])' />
              </column>
              <column name='[Calculation_2]' caption='Above Target' datatype='boolean' role='measure'>
                <calculation class='tableau' formula='[Calculation_1] &gt; [Parameters].[Parameter 1]' />
              </column>
            </datasource>
          </datasources>
          <worksheets>
            <worksheet name='S1'><table><rows>[ds1].[Calculation_2]</rows></table></worksheet>
          </worksheets>
        </workbook>"""
        with tempfile.TemporaryDirectory() as tmp:
            p = Path(tmp) / "bins.twb"
            p.write_text(xml, encoding="utf-8")
            report = parse_workbook(p)
            captions = [c["caption"] for c in report["calculated_fields"]]
            self.assertNotIn("Profit (bin)", captions)
            by_caption = {c["caption"]: c for c in report["calculated_fields"]}
            self.assertEqual(
                by_caption["Above Target"]["formula_readable"],
                "[Margin] > [Parameters].[Target]",
            )

    def test_comments_and_strings_do_not_trigger_false_positives(self) -> None:
        formula = (
            "// TODO: replace { FIXED [Region] : SUM([Sales]) } and WINDOW_SUM([X])\n"
            'IF [Status] = "FIXED" THEN "INDEX()" ELSE "RUNNING_SUM(1)" END'
        )
        res = analyze_formula(formula, {})
        self.assertFalse(res["is_lod"])
        self.assertFalse(res["is_table_calc"])
        self.assertFalse(res["uses_rls"])

    def test_v2_scoring_blending_rls_off_dashboard_and_tapering(self) -> None:
        # Build synthetic workbook with:
        # - 2 data sources (6p)
        # - 1 active RLS calc using USERNAME() & ISMEMBEROF() (6p)
        # - 7 active table calcs (5*7 + 2*4 = 43p — tests >5 tapering)
        # - 1 blended on-dashboard worksheet (6p) + 1 normal on-dashboard worksheet (2 on-db = 2p)
        # - 1 off-dashboard worksheet (0p, tracked in off_dashboard_worksheets=1)
        # - 1 dashboard (4p)
        # Total = 6 + 6 + 43 + 6 + 2 + 4 = 67 (Medium)
        tc_cols = "\n".join(
            f"<column name='[Calc_TC_{i}]' caption='TC {i}' datatype='real' role='measure'>"
            f"<calculation class='tableau' formula='WINDOW_SUM(SUM([Sales]), -{i}, 0)' /></column>"
            for i in range(1, 8)
        )
        tc_refs = " ".join(f"[ds1].[Calc_TC_{i}]" for i in range(1, 8))
        xml = f"""<?xml version='1.0' encoding='utf-8'?>
        <workbook version='18.1'>
          <datasources>
            <datasource name='Parameters'>
              <column name='[Parameter 1]' caption='P1' datatype='integer' value='5' />
            </datasource>
            <datasource name='ds1' caption='Orders'>
              <column name='[Calc_RLS]' caption='User Filter' datatype='boolean' role='dimension'>
                <calculation class='tableau' formula='USERNAME() = [Rep] OR ISMEMBEROF(&quot;Admins&quot;)' />
              </column>
              {tc_cols}
            </datasource>
            <datasource name='ds2' caption='Billing' />
          </datasources>
          <worksheets>
            <worksheet name='Blended View'>
              <table>
                <view><datasources>
                  <datasource name='ds1' caption='Orders' />
                  <datasource name='ds2' caption='Billing' />
                  <datasource name='Parameters' />
                </datasources></view>
                <rows>[ds1].[Calc_RLS] {tc_refs}</rows>
              </table>
            </worksheet>
            <worksheet name='Single Source View'>
              <table>
                <view><datasources>
                  <datasource name='ds1' caption='Orders' />
                  <datasource name='Parameters' />
                </datasources></view>
                <rows>[ds1].[Calc_TC_1]</rows>
              </table>
            </worksheet>
            <worksheet name='Orphan Scratchpad'>
              <table>
                <view><datasources>
                  <datasource name='ds1' caption='Orders' />
                  <datasource name='ds2' caption='Billing' />
                </datasources></view>
              </table>
            </worksheet>
          </worksheets>
          <dashboards>
            <dashboard name='Main DB'>
              <zones>
                <zone name='Blended View' />
                <zone name='Single Source View' />
              </zones>
            </dashboard>
          </dashboards>
        </workbook>"""
        with tempfile.TemporaryDirectory() as tmp:
            p = Path(tmp) / "v2_signals.twb"
            p.write_text(xml, encoding="utf-8")
            report = parse_workbook(p)

            counts = report["metadata"]["counts"]
            self.assertEqual(counts["blended_worksheets"], 1)  # Off-DB blended sheet excluded
            self.assertEqual(counts["off_dashboard_worksheets"], 1)
            self.assertEqual(counts["rls_user_calcs"], 1)

            by_cap = {c["caption"]: c for c in report["calculated_fields"]}
            self.assertTrue(by_cap["User Filter"]["uses_rls"])
            self.assertEqual(by_cap["User Filter"]["rls_functions"], ["ISMEMBEROF", "USERNAME"])

            ws_by_name = {w["name"]: w for w in report["worksheets"]}
            self.assertTrue(ws_by_name["Blended View"]["is_blended"])
            self.assertTrue(ws_by_name["Blended View"]["on_dashboard"])
            self.assertFalse(ws_by_name["Single Source View"]["is_blended"])  # Parameters ignored
            self.assertFalse(ws_by_name["Orphan Scratchpad"]["on_dashboard"])

            bd = {b["factor"]: b["points"] for b in report["complexity"]["breakdown"]}
            self.assertEqual(bd["active_table_calcs"], 43)  # 5*7 + 2*4
            self.assertEqual(bd["blended_worksheets"], 6)
            self.assertEqual(bd["rls_user_calcs"], 6)
            self.assertEqual(bd["on_dashboard_worksheets"], 2)
            self.assertEqual(bd["parameters"], 2)  # ceil(1 * 1.5)
            # 6 (ds) + 6 (blend) + 6 (rls) + 43 (tc) + 2 (param) + 2 (ws) + 4 (db) = 69
            self.assertEqual(report["complexity"]["score"], 69)
            self.assertEqual(report["complexity"]["level"], "Medium")

    def test_transitive_calc_usage_not_marked_unused(self) -> None:
        xml = """<?xml version='1.0' encoding='utf-8'?>
        <workbook version='18.1'>
          <datasources>
            <datasource name='ds1' caption='Sales'>
              <column name='[Calc_Helper]' caption='Helper Metric' datatype='real' role='measure'>
                <calculation class='tableau' formula='{ FIXED [Region] : AVG({ INCLUDE [City] : SUM([Sales]) }) }' />
              </column>
              <column name='[Calc_Top]' caption='Top Metric' datatype='real' role='measure'>
                <calculation class='tableau' formula='[Calc_Helper] * 1.1' />
              </column>
              <column name='[Calc_Orphan]' caption='True Orphan' datatype='real' role='measure'>
                <calculation class='tableau' formula='SUM([Sales])' />
              </column>
            </datasource>
          </datasources>
          <worksheets>
            <worksheet name='Sheet 1'>
              <table><rows>[ds1].[Calc_Top]</rows></table>
            </worksheet>
          </worksheets>
        </workbook>"""
        with tempfile.TemporaryDirectory() as tmp:
            p = Path(tmp) / "transitive.twb"
            p.write_text(xml, encoding="utf-8")
            report = parse_workbook(p)
            by_name = {c["name"]: c for c in report["calculated_fields"]}

            # Helper is not directly in Sheet 1, but used by Calc_Top -> active!
            self.assertFalse(by_name["[Calc_Helper]"]["referenced_in_worksheets"])
            self.assertFalse(by_name["[Calc_Helper]"]["is_unused"])
            self.assertEqual(by_name["[Calc_Helper]"]["referenced_by_calcs"], ["Top Metric"])
            self.assertEqual(by_name["[Calc_Helper]"]["lod_nesting_depth"], 2)

            # True orphan is unused
            self.assertTrue(by_name["[Calc_Orphan]"]["is_unused"])

            # Verify nested LOD penalty was applied in breakdown
            breakdown = {b["factor"]: b for b in report["complexity"]["breakdown"]}
            self.assertEqual(breakdown["nested_lod_calcs"]["count"], 1)
            self.assertEqual(breakdown["nested_lod_calcs"]["points"], 3)

    def test_invalid_inputs(self) -> None:
        with self.assertRaises(FileNotFoundError):
            parse_workbook(FIXTURES_DIR / "does_not_exist.twb")

        with tempfile.TemporaryDirectory() as tmp:
            bad_twbx = Path(tmp) / "no_twb.twbx"
            with zipfile.ZipFile(bad_twbx, "w") as zf:
                zf.writestr("readme.txt", "no twb here")
            with self.assertRaises(ValueError):
                parse_workbook(bad_twbx)

    def test_cli_json_and_out_flags(self) -> None:
        with tempfile.TemporaryDirectory() as tmp:
            out_file = Path(tmp) / "audit.json"
            buf = io.StringIO()
            with redirect_stdout(buf):
                rc = main([str(TWB_FIXTURE), "--json", "--out", str(out_file)])
            self.assertEqual(rc, 0)
            stdout_data = json.loads(buf.getvalue())
            file_data = json.loads(out_file.read_text(encoding="utf-8"))
            self.assertEqual(stdout_data, file_data)
            self.assertEqual(stdout_data["complexity"]["score"], 65)


if __name__ == "__main__":
    unittest.main()

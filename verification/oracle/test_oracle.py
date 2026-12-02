"""Unit tests for the pure-stdlib Reference Oracle (WP-01)."""
from __future__ import annotations

import datetime as dt
import json
import unittest
from decimal import Decimal
from pathlib import Path

from verification.oracle.analytics import a1_profile, a3_breakdown_company, a4_chain_ladder, a9_frequency_severity
from verification.oracle.canonical import (
    cjson_r2,
    encode_cell_r2,
    escape_excel_text,
    hash_records_r2,
    is_dangerous_formula,
    is_formula_injection,
    parse_date_strict,
    parse_decimal_strict,
    sha256_cjson,
    sha256_utf8,
)
from verification.oracle.controls import evaluate_controls
from verification.oracle.filters import filter_rows

VECTORS_PATH = Path(__file__).resolve().parents[2] / "contracts" / "vectors" / "canonical_hash_vectors.json"


class ReferenceOracleTests(unittest.TestCase):
    def test_canonical_hash_vectors(self):
        doc = json.loads(VECTORS_PATH.read_text(encoding="utf-8"))
        for v in doc["cell_vectors"]:
            enc = encode_cell_r2(v["kind"], v["input"])
            self.assertEqual(enc, v["canonical_encoding"], v["id"])
            self.assertEqual(sha256_utf8(enc), v["sha256"], v["id"])
        for v in doc["cjson_vectors"]:
            ser = cjson_r2(v["input"])
            self.assertEqual(ser, v["canonical_json"], v["id"])
            self.assertEqual(sha256_utf8(ser), v["sha256"], v["id"])

    def test_strict_decimal_and_date_adversarial_cases(self):
        self.assertEqual(parse_decimal_strict("0.005"), (True, Decimal("0.005")))
        self.assertEqual(parse_decimal_strict("0,125"), (True, Decimal("0.125")))
        self.assertEqual(parse_decimal_strict("-0.005"), (True, Decimal("-0.005")))
        self.assertEqual(parse_decimal_strict("1,234.56"), (True, Decimal("1234.56")))
        self.assertEqual(parse_decimal_strict("1.234,56"), (True, Decimal("1234.56")))
        self.assertEqual(parse_decimal_strict("1,234,567"), (True, Decimal("1234567")))
        # Rejections
        for bad in (dt.date(2026, 9, 17), True, False, "#N/A", "1.234", "1,234", "1e5", "(12)", "12,34,567", ""):
            self.assertEqual(parse_decimal_strict(bad)[0], False, repr(bad))

        self.assertEqual(parse_date_strict("17.09.2026"), (True, dt.date(2026, 9, 17)))
        self.assertEqual(parse_date_strict("99.99.9999")[0], False)
        self.assertEqual(parse_date_strict("31.02.2026")[0], False)
        self.assertEqual(parse_date_strict(60)[0], False)

    def test_formula_injection_tab_nbsp_and_external_links(self):
        self.assertTrue(is_formula_injection("\t=cmd|' /C calc'!A0"))
        self.assertTrue(is_formula_injection("\u00a0=HYPERLINK(\"http://example.invalid\",\"x\")"))
        self.assertEqual(escape_excel_text("\t=1+1"), "'\t=1+1")
        self.assertTrue(is_dangerous_formula("='C:\\[other.xlsx]Sheet1'!A1"))
        self.assertTrue(is_dangerous_formula("=WEBSERVICE(\"http://example.invalid\")"))
        self.assertFalse(is_dangerous_formula("=R[-1]C+1"))

    def test_filter_dsl(self):
        rows = [
            {"Sirket": "AXA", "Tutar": "1500.00"},
            {"Sirket": "ALLIANZ, INC", "Tutar": "4000.00"},
            {"Sirket": "MAPFRE", "Tutar": None},
        ]
        self.assertEqual(len(filter_rows(rows, {"Sirket": "ALLIANZ, INC"})), 1)
        self.assertEqual(len(filter_rows(rows, {"Sirket": "AXA, MAPFRE"})), 2)
        self.assertEqual(len(filter_rows(rows, {"Sirket": "<>AXA"})), 2)
        self.assertEqual(len(filter_rows(rows, {"Tutar": ">3000"})), 1)
        self.assertEqual(len(filter_rows(rows, {"Tutar": "BOS"})), 1)

    def test_controls_k01_k30_and_sum_preserving_swap(self):
        policy = {"K7_TOLERANS": "0.005"}
        src_rows = [["00123", "100.00", "A"], ["00124", "200.00", "B"]]
        swapped_target = [["00123", "200.00", "A"], ["00124", "100.00", "B"]]
        plan = {
            "write_mode": "append_sheet_bottom",
            "row_alignment_policy": "strict_lockstep",
            "period_semantics": {"accounting_period": "2026-09", "dataset_kind": "paid_incremental", "load_semantics": "incremental"},
            "column_mappings": [
                {"source_col_index": 1, "target_col_index": 1, "transfer_mode": "value_only", "preserve_text_code": True},
                {"source_col_index": 2, "target_col_index": 2, "transfer_mode": "value_only", "preserve_text_code": False},
                {"source_col_index": 3, "target_col_index": 3, "transfer_mode": "value_only", "preserve_text_code": False},
            ],
            "constant_assignments": [],
            "control_roles": {"key_cols": [1], "amount_cols": [2], "breakdown_cols": [3]},
            "plan_hash": "a" * 64,
        }
        src_proj_hash = hash_records_r2(src_rows)
        pol_hash = sha256_cjson({k: str(v) for k, v in {
            "K7_TOLERANS": "0.005", "K7_SUTUN": 8, "K9_KOPYA_ENGEL": 1, "K10_TARIH_ALT_YIL": 1990,
            "K10_TARIH_UST_AY": 12, "K11_Z": "3", "K11_Z_MIN_AY": 3, "K11_BUYUK_HASAR": "10000000",
            "K11_BENFORD_MAD": "0.015", "K11_BENFORD_MIN_N": 1000, "KILIT_DAKIKA": 120, "YEDEK_PARTI": 20, "DOSYA_MB": "50",
        }.items()})
        bundle = evaluate_controls({
            "phase": "post_commit",
            "edition": "studio",
            "source_headers": ["KEY", "AMT", "BR"],
            "target_headers": ["KEY", "AMT", "BR"],
            "source_rows": src_rows,
            "mapping_plan": plan,
            "policy": policy,
            "lock_acquired": True,
            "target_pre_sums": {2: "0"},
            "target_post_sums": {2: "300.00"},
            "written_row_count": 2,
            "target_written_rows": swapped_target,
            "target_written_group_sums": {"A": {"count": 1, "sums": {"2": "200.00"}}, "B": {"count": 1, "sums": {"2": "100.00"}}},
            "approval_manifest": {"plan_hash": "a" * 64, "source_content_hash": src_proj_hash, "policy_snapshot_hash": pol_hash, "manifest_hash": "b" * 64},
            "target_dirty": False,
            "target_persisted_verified": True,
            "audit_persisted_verified": True,
        })
        by_id = {r["control_id"]: r for r in bundle["results"]}
        # K07 passes aggregate 300==300, while K13 & K24 catch the sum-preserving swap!
        self.assertEqual(by_id["K07"]["status"], "PASS")
        self.assertEqual(by_id["K13"]["status"], "BLOCK")
        self.assertEqual(by_id["K24"]["status"], "BLOCK")
        self.assertEqual(bundle["summary"]["release_eligibility"], "BLOCKED")
        self.assertEqual(bundle["summary"]["counts_by_status"]["NOT_APPLICABLE"], 6)

        # Verify quality vs coverage independence: missing K13 read-back produces ERROR, reducing coverage while other pass
        err_bundle = evaluate_controls({
            "phase": "post_commit",
            "edition": "studio",
            "source_headers": ["KEY", "AMT", "BR"],
            "target_headers": ["KEY", "AMT", "BR"],
            "source_rows": src_rows,
            "mapping_plan": plan,
            "policy": policy,
            "lock_acquired": True,
            "target_pre_sums": {2: "0"},
            "target_post_sums": {2: "300.00"},
            "written_row_count": 2,
            "target_written_rows": src_rows,
            "target_written_group_sums": None,  # triggers K13 ERROR
            "approval_manifest": {"plan_hash": "a" * 64, "source_content_hash": src_proj_hash, "policy_snapshot_hash": pol_hash, "manifest_hash": "b" * 64},
            "target_dirty": False,
            "target_persisted_verified": True,
            "audit_persisted_verified": True,
        })
        self.assertEqual({r["control_id"]: r["status"] for r in err_bundle["results"]}["K13"], "ERROR")
        self.assertLess(err_bundle["summary"]["weighted_coverage_pct"], 100.0)
        self.assertEqual(err_bundle["summary"]["critical_controls_status"], "HAS_ERROR")
        self.assertEqual(err_bundle["summary"]["release_eligibility"], "BLOCKED")

    def test_analytics_a1_a3_a4_a9(self):
        a1 = a1_profile(["POL", "TUTAR"], [["P1", "100.00"], ["P2", "200.00"], ["P3", "50.00"]])
        self.assertEqual(Decimal(a1["rows"][1][8]), Decimal("350.00"))

        # >12 distinct columns in A3 collapses cleanly into Diger
        many_rows = [{"B": "BR1", "C": f"CO{i}", "A": "10"} for i in range(15)]
        a3 = a3_breakdown_company(many_rows, "B", "C", "A", max_cols=12)
        self.assertEqual(len(a3["columns"]), 15)  # B + 12 + Diger + TOTAL
        self.assertIn("Diger", [c["name"] for c in a3["columns"]])

        # Run-off A4: 2024 accident year with 2024, 2025, 2026 payments
        a4_rows = [
            {"ACC": "2024-06-15", "PAY": "2024-07-01", "AMT": "100"},
            {"ACC": "2024-06-15", "PAY": "2025-07-01", "AMT": "50"},
            {"ACC": "2024-06-15", "PAY": "2026-07-01", "AMT": "25"},
        ]
        a4 = a4_chain_ladder(a4_rows, "ACC", "PAY", "AMT", dt.date(2026, 12, 31), dt.date(2026, 12, 31))
        self.assertEqual(a4["rows"][0], [2024, "100", "150", "175"])
        self.assertEqual(a4["summary_metrics"]["ldfs"][0], "1.5000")

        # Zero-denominator / missing cell must yield None (unestimable), NOT 1.000
        a4_zero = a4_chain_ladder(
            [{"ACC": "2024-01-01", "PAY": "2024-02-01", "AMT": "0"}, {"ACC": "2024-01-01", "PAY": "2025-02-01", "AMT": "50"}],
            "ACC", "PAY", "AMT", dt.date(2025, 12, 31), dt.date(2025, 12, 31),
        )
        self.assertIsNone(a4_zero["summary_metrics"]["ldfs"][0])

        # A9: 2 rows for 1 claim with exposure 10
        a9_rows = [
            {"DT": "2026-09-01", "KEY": "C1", "AMT": "100", "EXP": "10"},
            {"DT": "2026-09-10", "KEY": "C1", "AMT": "50", "EXP": "10"},
        ]
        a9 = a9_frequency_severity(a9_rows, "DT", "AMT", key_col="KEY", exposure_col="EXP")
        self.assertEqual(a9["rows"][0], ["2026-09", 2, 1, "10", "150", "150.00", "0.1000"])


if __name__ == "__main__":
    unittest.main()

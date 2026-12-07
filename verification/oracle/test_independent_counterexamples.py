"""Independent first-principles Oracle & Studio counterexample verification (R2-05)."""
from __future__ import annotations

import datetime as dt
import decimal
import unittest
from decimal import Decimal

from verification.oracle import analytics as or_an
from verification.oracle import canonical as or_can
from verification.oracle import controls as or_ctl


class IndependentCounterexampleTests(unittest.TestCase):
    """Expected values are hand-computed independently of Oracle/Studio formulas."""

    def test_hand_computed_chain_ladder_missing_dev_and_valuation_horizon(self) -> None:
        # Accident years 2023 and 2024; valuation_date 2024-06-30 truncates 2024 H2!
        # AY 2023: dev1 (2023)=1000, dev2 (2024-03)=500 incremental -> cumulative [1000, 1500]
        # Post-horizon obs 2024-09-01=999 MUST be excluded!
        # AY 2024: dev1 (2024-02)=400 -> cumulative [400, None (unobserved!)]
        # Therefore LDF(1->2) uses ONLY AY 2023 complete pair: 1500 / 1000 = 1.5000 (NOT 1500 / 1400)!
        rows = [
            {"AY": "2023-03-01", "DEV": "2023-06-01", "AMT": "1000"},
            {"AY": "2023-03-01", "DEV": "2024-03-01", "AMT": "500"},
            {"AY": "2023-03-01", "DEV": "2024-09-01", "AMT": "999"},
            {"AY": "2024-01-15", "DEV": "2024-02-20", "AMT": "400"},
        ]
        res = or_an.a4_chain_ladder(rows, "AY", "DEV", "AMT", dt.date(2024, 6, 30), dt.date(2024, 6, 30))
        self.assertEqual(res["summary_metrics"]["excluded_rows"], 1)
        self.assertEqual(res["rows"][0], [2023, "1000", "1500"])
        self.assertEqual(res["rows"][1], [2024, "400", None])
        self.assertEqual(res["summary_metrics"]["ldfs"], ["1.5000"])

    def test_hand_computed_a9_claim_vs_row_and_exposure_frequency(self) -> None:
        # Claim P1 has TWO transactions in 2025-01 (100 and 200), exposure 2.0
        # Row count = 2, unique claim count = 1, exposure = 2.0
        # Claim severity = (100+200)/1 = 300.00; exposure frequency = 1 / 2.0 = 0.5000
        rows = [
            {"POL": "P1", "DT": "2025-01-05", "AMT": "100", "EXP": "2.0"},
            {"POL": "P1", "DT": "2025-01-10", "AMT": "200", "EXP": "2.0"},
        ]
        res = or_an.a9_frequency_severity(rows, "DT", "AMT", key_col="POL", exposure_col="EXP")
        self.assertEqual(res["rows"][0], ["2025-01", 2, 1, "2.0", "300", "300.00", "0.5000"])

    def test_hand_computed_a2_sample_stddev_zscore(self) -> None:
        # Months M1=100, M2=200, M3=300; mean(100,200)=150, sample var=((50^2+50^2)/(2-1))=5000
        # std = sqrt(5000) = 70.710678... -> z = (300 - 150) / 70.710678... = 2.1213
        rows = [
            {"DT": "2025-01-10", "AMT": "100"},
            {"DT": "2025-02-10", "AMT": "200"},
            {"DT": "2025-03-10", "AMT": "300"},
        ]
        res = or_an.a2_mom_zscore(rows, "DT", "AMT")
        self.assertEqual(res["summary_metrics"]["latest_z_score"], "2.1213")
        self.assertFalse(res["summary_metrics"]["flagged"])

    def test_strict_parser_and_snapshot_overwrite_gate(self) -> None:
        # 1.234 ambiguous 3dp rejected, 0.005 accepted, serial 60 rejected
        self.assertEqual(or_can.parse_decimal_strict("1.234"), (False, None))
        self.assertEqual(or_can.parse_decimal_strict("0.005"), (True, Decimal("0.005")))
        self.assertEqual(or_can.parse_date_strict(60), (False, None))

        # Snapshot increment onto existing active period MUST BLOCK K22
        b = or_ctl.evaluate_controls({
            "phase": "preflight",
            "source_headers": ["POL", "AMT"],
            "target_headers": ["POL", "AMT"],
            "source_rows": [["P1", "100"]],
            "prior_same_period_snapshot_active": True,
            "mapping_plan": {
                "column_mappings": [{"source_col_index": 1, "target_col_index": 1}, {"source_col_index": 2, "target_col_index": 2}],
                "constant_assignments": [],
                "control_roles": {"key_cols": [1], "amount_cols": [2]},
                "row_alignment_policy": "strict_lockstep",
                "period_semantics": {"accounting_period": "2026-09", "dataset_kind": "case_reserve_snapshot", "load_semantics": "incremental"},
            },
        })
        k22 = next(r for r in b["results"] if r["control_id"] == "K22")
        self.assertEqual(k22["status"], "BLOCK")

    def test_f02_high_precision_decimal_no_context_collision(self) -> None:
        a = "12345678901234567890123456789"
        b = "12345678901234567890123456788"
        for prec in (28, 6):
            with decimal.localcontext() as ctx:
                ctx.prec = prec
                enc_a = or_can.encode_cell_r2("NUMBER", a)
                enc_b = or_can.encode_cell_r2("NUMBER", b)
                self.assertEqual(enc_a, f"N:{a}")
                self.assertEqual(enc_b, f"N:{b}")
                self.assertNotEqual(enc_a, enc_b)
                self.assertNotEqual(or_can.sha256_utf8(enc_a), or_can.sha256_utf8(enc_b))

        self.assertEqual(or_can.encode_cell_r2("NUMBER", "100.00"), "N:100")
        self.assertEqual(or_can.encode_cell_r2("NUMBER", Decimal("1E+2")), "N:100")
        self.assertEqual(or_can.encode_cell_r2("NUMBER", "-0.00"), "N:0")
        self.assertEqual(or_can.encode_cell_r2("NUMBER", "448750.5000"), "N:448750.5")
        with self.assertRaises(ValueError):
            or_can.encode_cell_r2("NUMBER", Decimal("1E+5000"))


if __name__ == "__main__":
    unittest.main()

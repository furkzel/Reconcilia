"""Portable stdlib-only contract, catalog, and canonical vector verification."""
from __future__ import annotations

import hashlib
import json
import unittest
from decimal import Decimal
from pathlib import Path

ROOT = Path(__file__).resolve().parents[2]
SCHEMAS_DIR = ROOT / "contracts" / "schemas"
CATALOG_PATH = ROOT / "contracts" / "catalog" / "controls_k01_k30.json"
VECTORS_PATH = ROOT / "contracts" / "vectors" / "canonical_hash_vectors.json"

EXPECTED_SCHEMAS = {
    "workbook_identity.schema.json",
    "dataset_schema.schema.json",
    "mapping_plan.schema.json",
    "company_profile.schema.json",
    "period_semantics.schema.json",
    "financial_precision.schema.json",
    "currency_policy.schema.json",
    "transaction_state.schema.json",
    "approval_manifest.schema.json",
    "control_definition.schema.json",
    "control_result.schema.json",
    "audit_event.schema.json",
    "recovery_metadata.schema.json",
    "analytical_output.schema.json",
    "transfer_set.schema.json",
}


def encode_cell_r2(kind: str, value) -> str:
    if kind == "EMPTY":
        return "E:"
    if kind == "BOOLEAN":
        return "B:1" if bool(value) else "B:0"
    if kind == "ERROR":
        return f"X:{str(value).strip().upper()}"
    if kind == "DATE":
        return f"D:{value}"
    if kind == "NUMBER":
        d = Decimal(str(value))
        if d == 0:
            return "N:0"
        s = format(d.normalize(), "f")
        if "." in s:
            s = s.rstrip("0").rstrip(".")
        if s in ("-0", ""):
            s = "0"
        return f"N:{s}"
    if kind == "TEXT":
        raw = str(value)
        return f"T:{len(raw.encode('utf-8'))}:{raw}"
    if kind == "FORMULA":
        raw = str(value)
        return f"F:{len(raw.encode('utf-8'))}:{raw}"
    raise ValueError(f"Unsupported cell kind: {kind}")


def cjson_r2(obj) -> str:
    return json.dumps(obj, ensure_ascii=False, sort_keys=True, separators=(",", ":"))


class ContractValidationTests(unittest.TestCase):
    def test_all_14_schemas_present_and_valid(self):
        actual = {p.name for p in SCHEMAS_DIR.glob("*.schema.json")}
        self.assertEqual(actual, EXPECTED_SCHEMAS)
        for p in sorted(SCHEMAS_DIR.glob("*.schema.json")):
            data = json.loads(p.read_text(encoding="utf-8"))
            self.assertEqual(data.get("$schema"), "https://json-schema.org/draft/2020-12/schema", p.name)
            self.assertIn("$id", data, p.name)
            self.assertIn("title", data, p.name)
            self.assertEqual(data.get("x-contract-version"), "2.0.0", p.name)
            self.assertEqual(data.get("type"), "object", p.name)
            self.assertIn("required", data, p.name)
            self.assertIn("properties", data, p.name)

    def test_controls_k01_k30_catalog_complete(self):
        controls = json.loads(CATALOG_PATH.read_text(encoding="utf-8"))
        self.assertIsInstance(controls, list)
        self.assertEqual(len(controls), 30)
        ids = [c["control_id"] for c in controls]
        expected_ids = [f"K{i:02d}" for i in range(1, 31)]
        self.assertEqual(ids, expected_ids)

        schema = json.loads((SCHEMAS_DIR / "control_definition.schema.json").read_text(encoding="utf-8"))
        req_fields = set(schema["required"])
        valid_phases = {"inspect", "preflight", "pre_commit", "post_commit", "rollback"}
        valid_severities = {"BLOCK", "WARN"}
        valid_support = {"full", "bounded", "not_applicable"}

        for c in controls:
            self.assertTrue(req_fields.issubset(c.keys()), c.get("control_id"))
            self.assertEqual(c["contract_version"], "2.0.0")
            self.assertIn(c["default_severity"], valid_severities)
            self.assertIsInstance(c["override_eligible"], bool)
            self.assertTrue(set(c["execution_phases"]).issubset(valid_phases))
            self.assertIn(c["edition_support"]["excel"], valid_support)
            self.assertIn(c["edition_support"]["studio"], valid_support)
            self.assertGreaterEqual(len(c["definition"]), 10)
            self.assertGreaterEqual(len(c["evidence_fields"]), 1)

    def test_canonical_hash_vectors_exact_sha256(self):
        doc = json.loads(VECTORS_PATH.read_text(encoding="utf-8"))
        self.assertEqual(doc["spec_version"], "2.0.0")

        by_id = {}
        for vec in doc["cell_vectors"]:
            enc = encode_cell_r2(vec["kind"], vec["input"])
            self.assertEqual(enc, vec["canonical_encoding"], vec["id"])
            digest = hashlib.sha256(enc.encode("utf-8")).hexdigest()
            self.assertEqual(digest, vec["sha256"], vec["id"])
            by_id[vec["id"]] = vec

        # Explicit contract invariants: date != serial number, leading zero != integer, neg zero == 0
        self.assertNotEqual(by_id["date_iso"]["sha256"], by_id["number_serial_same_as_date"]["sha256"])
        self.assertNotEqual(by_id["leading_zero_id"]["sha256"], by_id["integer_123"]["sha256"])
        self.assertEqual(by_id["negative_zero"]["canonical_encoding"], "N:0")

        for vec in doc["cjson_vectors"]:
            ser = cjson_r2(vec["input"])
            self.assertEqual(ser, vec["canonical_json"], vec["id"])
            digest = hashlib.sha256(ser.encode("utf-8")).hexdigest()
            self.assertEqual(digest, vec["sha256"], vec["id"])


if __name__ == "__main__":
    unittest.main()

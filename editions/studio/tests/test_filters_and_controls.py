"""Filter DSL parity and K01-K30 contract-schema validation tests."""
from __future__ import annotations

import datetime as dt
import json
from pathlib import Path

import jsonschema

from reconcilia_studio.core.controls import evaluate_controls
from reconcilia_studio.core.filters import evaluate_filter_expression, filter_rows, parse_filter_expression
from reconcilia_studio.core.profiles import build_mapping_plan

REPO_ROOT = Path(__file__).resolve().parents[3]
CTRL_SCHEMA = json.loads((REPO_ROOT / "contracts" / "schemas" / "control_result.schema.json").read_text(encoding="utf-8"))


def test_m14_filters() -> None:
    rows = [
        {"SIRKET": "AXA", "TUTAR": "1000", "TARIH": "01.09.2026"},
        {"SIRKET": "ALLIANZ, INC", "TUTAR": "2500", "TARIH": "15.09.2026"},
        {"SIRKET": "MAPFRE", "TUTAR": "4000", "TARIH": ""},
    ]
    assert len(filter_rows(rows, {"SIRKET": "ALLIANZ, INC"})) == 1
    assert len(filter_rows(rows, {"SIRKET": "AXA, MAPFRE"})) == 2
    assert len(filter_rows(rows, {"SIRKET": "<>AXA, <>MAPFRE"})) == 1
    assert len(filter_rows(rows, {"TUTAR": "1500..3000"})) == 1
    assert len(filter_rows(rows, {"TARIH": "BOS"})) == 1
    assert len(filter_rows(rows, {"TARIH": "DOLU"})) == 2
    clauses = parse_filter_expression("AL*")
    assert evaluate_filter_expression("ALLIANZ", clauses)


def test_controls_k01_k30_schema_and_gate() -> None:
    plan = build_mapping_plan(
        "11111111-1111-4111-8111-111111111111",
        "22222222-2222-4222-8222-222222222222",
        "append_sheet_bottom",
        [
            {"source_col_index": 1, "source_header_normalized": "POLNO", "target_col_index": 1, "target_header_normalized": "POLNO", "transfer_mode": "value", "preserve_text_code": True, "approval_state": "approved_exact", "confidence_score": 1.0},
            {"source_col_index": 2, "source_header_normalized": "TUTAR", "target_col_index": 2, "target_header_normalized": "TUTAR", "transfer_mode": "value", "preserve_text_code": False, "approval_state": "approved_exact", "confidence_score": 1.0},
            {"source_col_index": 3, "source_header_normalized": "BRANS", "target_col_index": 3, "target_header_normalized": "BRANS", "transfer_mode": "value", "preserve_text_code": False, "approval_state": "approved_exact", "confidence_score": 1.0},
            {"source_col_index": 4, "source_header_normalized": "CCY", "target_col_index": 4, "target_header_normalized": "CCY", "transfer_mode": "value", "preserve_text_code": False, "approval_state": "approved_exact", "confidence_score": 1.0},
        ],
        control_roles={"key_cols": [1], "amount_cols": [2], "breakdown_cols": [3], "currency_col": 4},
        period_semantics={"accounting_period": "2026-09", "valuation_date": "2026-09-30", "observation_horizon_end": "2026-09-30", "dataset_kind": "paid_incremental", "load_semantics": "incremental"},
    )
    bundle = evaluate_controls({
        "phase": "preflight",
        "source_headers": ["POLNO", "TUTAR", "BRANS", "CCY"],
        "target_headers": ["POLNO", "TUTAR", "BRANS", "CCY"],
        "source_rows": [["001", "100.50", "OTO", "TRY"], ["002", "200.25", "HAYAT", "TRY"]],
        "mapping_plan": plan,
        "mandatory_target_cols": {1, 2},
    })
    jsonschema.validate(instance=bundle, schema=CTRL_SCHEMA)
    assert bundle["summary"]["critical_controls_status"] == "ALL_PASS"
    assert len(bundle["results"]) == 30

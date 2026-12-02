"""Parity tests comparing Reconcilia Studio analytics A1-A9 directly against Reference Oracle."""
from __future__ import annotations

import datetime as dt
import json
from pathlib import Path

import jsonschema

from reconcilia_studio.core import analytics as st_an
from verification.oracle import analytics as or_an

REPO_ROOT = Path(__file__).resolve().parents[3]
AN_SCHEMA = json.loads((REPO_ROOT / "contracts" / "schemas" / "analytical_output.schema.json").read_text(encoding="utf-8"))


def test_a1_through_a9_oracle_parity_and_schema() -> None:
    headers = ["POL_NO", "HASAR", "IHBAR", "TUTAR", "SIRKET", "BRANS", "EXPOSURE"]
    rows = [
        ["P1", "2024-01-10", "2024-01-15", "1000.50", "AXA", "OTO", "1.0"],
        ["P2", "2024-06-10", "2024-07-01", "2500.00", "ALLIANZ", "HAYAT", "2.0"],
        ["P3", "2025-02-01", "2025-02-05", "500.25", "AXA", "OTO", "1.0"],
        ["P4", "2025-08-01", "2025-09-10", "1750.00", "MAPFRE", "OTO", "1.0"],
    ]
    dicts = [dict(zip(headers, r)) for r in rows]
    val_d = dt.date(2025, 12, 31)
    hor_d = dt.date(2025, 12, 31)

    pairs = [
        (st_an.a1_profile(headers, rows), or_an.a1_profile(headers, rows)),
        (st_an.a2_mom_zscore(dicts, "HASAR", "TUTAR"), or_an.a2_mom_zscore(dicts, "HASAR", "TUTAR")),
        (st_an.a3_breakdown_company(dicts, "BRANS", "SIRKET", "TUTAR"), or_an.a3_breakdown_company(dicts, "BRANS", "SIRKET", "TUTAR")),
        (st_an.a4_chain_ladder(dicts, "HASAR", "IHBAR", "TUTAR", val_d, hor_d), or_an.a4_chain_ladder(dicts, "HASAR", "IHBAR", "TUTAR", val_d, hor_d)),
        (st_an.a5_reporting_delay(dicts, "HASAR", "IHBAR", key_col="POL_NO"), or_an.a5_reporting_delay(dicts, "HASAR", "IHBAR", key_col="POL_NO")),
        (st_an.a6_large_losses(dicts, "POL_NO", "TUTAR"), or_an.a6_large_losses(dicts, "POL_NO", "TUTAR")),
        (st_an.a7_transfer_impact([{"event_type": "COMMIT_VERIFIED", "undone": False, "rows": 4, "source_sum": "5750.75"}]), or_an.a7_transfer_impact([{"event_type": "COMMIT_VERIFIED", "undone": False, "rows": 4, "source_sum": "5750.75"}])),
        (st_an.a8_control_trend([{"month": "2025-08", "control_id": "K08", "status": "WARN"}]), or_an.a8_control_trend([{"month": "2025-08", "control_id": "K08", "status": "WARN"}])),
        (st_an.a9_frequency_severity(dicts, "HASAR", "TUTAR", key_col="POL_NO", exposure_col="EXPOSURE"), or_an.a9_frequency_severity(dicts, "HASAR", "TUTAR", key_col="POL_NO", exposure_col="EXPOSURE")),
    ]
    for st_res, or_res in pairs:
        jsonschema.validate(instance=st_res, schema=AN_SCHEMA)
        assert st_res["provenance_hash"] == or_res["provenance_hash"], st_res["template_id"]
        assert st_res["rows"] == or_res["rows"], st_res["template_id"]
        assert st_res["summary_metrics"] == or_res["summary_metrics"], st_res["template_id"]

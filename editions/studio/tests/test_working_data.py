"""v2.0.1 transaction-local working-data corrections: in the plan, validated, never touching the source file."""
from __future__ import annotations

from decimal import Decimal
from pathlib import Path

import openpyxl

from reconcilia_studio.core.canonical import sha256_file
from reconcilia_studio.core.profiles import build_mapping_plan, suggest_column_mappings
from reconcilia_studio.tx.engine import ReconciliaTxEngine
from reconcilia_studio.tx.working_data import apply_cell_corrections, value_token

H = ["KEY", "TUTAR"]


def _src(p: Path) -> Path:
    wb = openpyxl.Workbook()
    ws = wb.active
    ws.append(H)
    ws.append(["a", "12,5x"])   # invalid amount text
    ws.append(["b", 7])
    wb.save(p)
    return p


def _plan(corrections=None) -> dict:
    maps = suggest_column_mappings(H, H)
    return build_mapping_plan("11111111-1111-4111-8111-111111111111", "22222222-2222-4222-8222-222222222222",
                              "append_sheet_bottom", maps, control_roles={"amount_cols": [2]},
                              period_semantics={"accounting_period": "2026-09"}, cell_corrections=corrections)


def test_correction_resolves_invalid_amount_without_changing_source(tmp_path: Path) -> None:
    src = _src(tmp_path / "src.xlsx")
    before = sha256_file(src)
    eng = ReconciliaTxEngine(tmp_path / ".ws")
    out = tmp_path / "out.xlsx"
    pre = eng.run_preflight(src, out, _plan(), studio_mode="generate")
    assert pre["manifest"] is None  # K07/K19 block the invalid amount
    cells = eng.affected_cells(pre["transaction"]["transaction_id"], 2, [2])
    assert cells == [{"source_row": 2, "source_col": 2, "value": "12,5x", "type": "str", "original": "str:12,5x"}]
    fix = [{"source_row": 2, "source_col": 2, "original": cells[0]["original"],
            "replacement": {"type": "number", "value": "12.5"}, "reason": "typo confirmed with owner"}]
    plan = _plan(fix)
    assert plan["plan_hash"] != _plan()["plan_hash"]
    pre2 = eng.run_preflight(src, out, plan, studio_mode="generate")
    assert pre2["manifest"], [(r["control_id"], r["findings"]) for r in pre2["evaluation"]["results"] if r["status"] == "BLOCK"]
    assert pre2["transaction"]["corrections_applied"][0]["reason"] == "typo confirmed with owner"
    res = eng.execute_transfer(pre2["transaction"]["transaction_id"])
    assert res["transaction"]["state"] == "COMMITTED_VERIFIED"
    assert openpyxl.load_workbook(out).active["B2"].value == 12.5
    assert sha256_file(src) == before


def test_stale_or_invalid_corrections_are_rejected() -> None:
    rows = [["a", "x"], ["b", 1]]
    _, probs, applied = apply_cell_corrections(rows, 1, [
        {"source_row": 2, "source_col": 2, "original": "str:changed", "replacement": {"type": "text", "value": "y"}, "reason": "abc"},
        {"source_row": 3, "source_col": 2, "original": value_token(1), "replacement": {"type": "number", "value": "1.234"}, "reason": "abc"},
        {"source_row": 9, "source_col": 2, "original": "none:", "replacement": {"type": "blank", "value": None}, "reason": "abc"},
    ])
    assert [p["code"] for p in probs] == ["CORRECTION_SOURCE_CHANGED", "CORRECTION_INVALID", "CORRECTION_OUT_OF_RANGE"]
    assert applied == [] and rows == [["a", "x"], ["b", 1]]
    out, probs, applied = apply_cell_corrections(rows, 1, [
        {"source_row": 3, "source_col": 2, "original": value_token(1), "replacement": {"type": "number", "value": "2.50"}, "reason": "abc"}])
    assert not probs and out[1][1] == Decimal("2.50") and rows[1][1] == 1

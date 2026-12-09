"""v2.0.1 UAT findings D1-D3: no silent type degradation between source, plan and target.

D1: numbers in a column that also holds text keep their real type (were read as strings and written as text).
D2: K05 validates date/datetime and integer targets; parseable text needs an explicit interpretation.
D3: date-formatted numeric IDs keep their exact stored number (were turned into text).
"""
from __future__ import annotations

import datetime as dt
from pathlib import Path

import openpyxl

from reconcilia_studio.core.profiles import build_mapping_plan, suggest_column_mappings
from reconcilia_studio.core.readers import read_dataset_bundle
from reconcilia_studio.tx.engine import ReconciliaTxEngine


def _book(path: Path, headers, rows, sheet="Veri", fmt=None) -> Path:
    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = sheet
    ws.append(headers)
    for r in rows:
        ws.append(r)
    for col, code in (fmt or {}).items():
        for r in range(2, len(rows) + 2):
            ws.cell(row=r, column=col).number_format = code
    wb.save(path)
    return path


def _plan(h, interp=None):
    maps = suggest_column_mappings(h, h)
    for m in maps:
        m["approval_state"] = "approved_manual"
        if interp and m["source_header_normalized"] in interp:
            m["expected_data_type"] = interp[m["source_header_normalized"]]
    return build_mapping_plan("11111111-1111-4111-8111-111111111111", "22222222-2222-4222-8222-222222222222",
                              "append_sheet_bottom", maps, period_semantics={"accounting_period": "2026-09"})


def _k05(pre):
    return next(r for r in pre["evaluation"]["results"] if r["control_id"] == "K05")


def test_d1_numbers_in_mixed_column_keep_their_type(tmp_path: Path) -> None:
    src = _book(tmp_path / "s.xlsx", ["KEY", "ORAN"], [["a", 67.773], ["b", "abc"], ["c", 59.5156], ["d", 12]])
    rows = read_dataset_bundle(src).rows
    assert [r[1] for r in rows] == [67.773, "abc", 59.5156, 12]
    tgt = _book(tmp_path / "t.xlsx", ["KEY", "ORAN"], [["x", 1.5]], sheet="Ana")
    eng = ReconciliaTxEngine(tmp_path / ".ws")
    pre = eng.run_preflight(src, tgt, _plan(["KEY", "ORAN"]), studio_mode="preserve_update", target_sheet="Ana")
    k05 = _k05(pre)
    # Only the genuine text value conflicts (3-decimal numbers are no longer "ambiguous text").
    assert k05["status"] == "BLOCK" and k05["metrics"]["columns"]["2"]["count"] == 1
    assert k05["metrics"]["columns"]["2"]["rows"] == [3]


def test_d2_date_targets_are_validated_and_interpretation_converts(tmp_path: Path) -> None:
    h = ["KEY", "TARIH"]
    tgt = _book(tmp_path / "t.xlsx", h, [["x", dt.datetime(2026, 1, 1, 8, 30)]], sheet="Ana")
    bad = _book(tmp_path / "bad.xlsx", h, [["a", dt.date(2026, 2, 1)], ["b", "tarih yok"]])
    eng = ReconciliaTxEngine(tmp_path / ".ws")
    k05 = _k05(eng.run_preflight(bad, tgt, _plan(h), studio_mode="preserve_update", target_sheet="Ana"))
    assert k05["status"] == "BLOCK" and k05["findings"][0]["code"] == "K05_TYPE_DATE" and k05["findings"][0]["row_ref"] == 3
    txt = _book(tmp_path / "txt.xlsx", h, [["a", dt.date(2026, 2, 1)], ["b", "2026-02-03"]])
    pre = eng.run_preflight(txt, tgt, _plan(h), studio_mode="preserve_update", target_sheet="Ana")
    assert _k05(pre)["status"] == "WARN" and _k05(pre)["findings"][0]["code"] == "K05_TEXT_AS_DATE"
    pre2 = eng.run_preflight(txt, tgt, _plan(h, {"TARIH": "date"}), studio_mode="preserve_update", target_sheet="Ana")
    assert _k05(pre2)["status"] == "PASS"
    assert eng.execute_transfer(pre2["transaction"]["transaction_id"])["transaction"]["state"] == "COMMITTED_VERIFIED"
    ws = openpyxl.load_workbook(tgt)["Ana"]
    assert ws["B4"].value == dt.datetime(2026, 2, 3) and ws["B4"].is_date


def test_d3_date_formatted_ids_stay_numbers_in_numeric_target(tmp_path: Path) -> None:
    h = ["ISLEM_ID", "V"]
    src = _book(tmp_path / "s.xlsx", h, [[3000007, 1], [3000014, 2]], fmt={1: "yyyy-mm-dd"})
    tgt = _book(tmp_path / "t.xlsx", h, [[2999001, 0]], sheet="Ana")
    eng = ReconciliaTxEngine(tmp_path / ".ws")
    pre = eng.run_preflight(src, tgt, _plan(h), studio_mode="preserve_update", target_sheet="Ana")
    assert pre["manifest"], [(r["control_id"], r["findings"]) for r in pre["evaluation"]["results"] if r["status"] == "BLOCK"]
    assert eng.execute_transfer(pre["transaction"]["transaction_id"])["transaction"]["state"] == "COMMITTED_VERIFIED"
    ws = openpyxl.load_workbook(tgt)["Ana"]
    assert [ws["A3"].value, ws["A4"].value] == [3000007, 3000014] and isinstance(ws["A3"].value, int)

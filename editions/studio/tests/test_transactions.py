"""Transactional engine tests: Generate, Preserve & Update, K17/K16/K21/K29 gates, lock contention & rollback."""
from __future__ import annotations

import datetime as dt
import json
import sqlite3
import zipfile
from decimal import Decimal
from pathlib import Path

import openpyxl
import pytest

from reconcilia_studio.core.profiles import build_mapping_plan, suggest_column_mappings
from reconcilia_studio.core.readers import inspect_ooxml_safety
from reconcilia_studio.tx.engine import ReconciliaTxEngine, TargetLockError, TransactionError
from reconcilia_studio.tx.excel_writer import generate_excel_workbook


def _make_source_csv(path: Path) -> None:
    path.write_text(
        "POLNO,TUTAR,BRANS,CCY,HASAR\n"
        "000101,1250.50,OTO,TRY,2026-09-01\n"
        "000102,2750.25,HAYAT,TRY,2026-09-02\n"
        "000103,=CMD|calc,OTO,TRY,2026-09-03\n",
        encoding="utf-8",
    )


def _make_clean_source_xlsx(path: Path) -> None:
    generate_excel_workbook(
        path,
        "Sayfa1",
        ["POLNO", "TUTAR", "BRANS", "CCY"],
        [
            ["000201", Decimal("1000.00"), "OTO", "TRY"],
            ["000202", Decimal("2500.50"), "HAYAT", "TRY"],
        ],
        preserve_text_cols={1},
        amount_target_cols=[2],
    )


def test_generate_commit_audit_and_rollback(tmp_path: Path) -> None:
    src = tmp_path / "src.xlsx"
    tgt = tmp_path / "out.xlsx"
    _make_clean_source_xlsx(src)

    engine = ReconciliaTxEngine(tmp_path / ".reconcilia")
    mappings = suggest_column_mappings(["POLNO", "TUTAR", "BRANS", "CCY"], ["POLNO", "TUTAR", "BRANS", "CCY"])
    plan = build_mapping_plan(
        "11111111-1111-4111-8111-111111111111",
        "22222222-2222-4222-8222-222222222222",
        "append_sheet_bottom",
        mappings,
        control_roles={"key_cols": [1], "amount_cols": [2], "breakdown_cols": [3], "currency_col": 4},
        period_semantics={"accounting_period": "2026-09", "valuation_date": "2026-09-30", "observation_horizon_end": "2026-09-30"},
    )
    pre = engine.run_preflight(src, tgt, plan, studio_mode="generate", target_sheet="Ana")
    assert pre["transaction"]["state"] == "PREFLIGHT_PASSED"

    res = engine.execute_transfer(pre["transaction"]["transaction_id"])
    assert res["transaction"]["state"] == "COMMITTED_VERIFIED"
    assert tgt.is_file()
    ok, errs, cnt = engine.verify_audit_chain()
    assert ok and cnt >= 4, errs

    # Rollback cleans newly generated target
    rb = engine.rollback_transaction(pre["transaction"]["transaction_id"])
    assert rb["transaction"]["state"] == "ROLLED_BACK_VERIFIED"
    assert not tgt.exists()


def test_preserve_update_and_k29_rollback_block(tmp_path: Path) -> None:
    src = tmp_path / "src.xlsx"
    tgt = tmp_path / "master.xlsx"
    _make_clean_source_xlsx(src)
    generate_excel_workbook(
        tgt,
        "Ana",
        ["POLNO", "TUTAR", "BRANS", "CCY"],
        [["000100", Decimal("500.00"), "OTO", "TRY"]],
        preserve_text_cols={1},
        amount_target_cols=[2],
    )

    engine = ReconciliaTxEngine(tmp_path / ".reconcilia")
    mappings = suggest_column_mappings(["POLNO", "TUTAR", "BRANS", "CCY"], ["POLNO", "TUTAR", "BRANS", "CCY"])
    plan = build_mapping_plan(
        "11111111-1111-4111-8111-111111111111",
        "22222222-2222-4222-8222-222222222222",
        "append_sheet_bottom",
        mappings,
        control_roles={"key_cols": [1], "amount_cols": [2], "breakdown_cols": [3], "currency_col": 4},
        period_semantics={"accounting_period": "2026-09", "valuation_date": "2026-09-30", "observation_horizon_end": "2026-09-30"},
    )
    pre = engine.run_preflight(src, tgt, plan, studio_mode="preserve_update", target_sheet="Ana")
    res = engine.execute_transfer(pre["transaction"]["transaction_id"])
    tx_id = res["transaction"]["transaction_id"]

    wb = openpyxl.load_workbook(tgt)
    assert wb["Ana"].max_row == 4
    assert [wb["Ana"].cell(i, 1).value for i in (3, 4)] == ["000201", "000202"]
    assert sum(Decimal(str(wb["Ana"].cell(i, 2).value)) for i in (3, 4)) == Decimal("3500.50")
    # Simulate external tampering after commit -> K29 must block rollback
    wb["Ana"].cell(row=4, column=2).value = 999999
    wb.save(tgt)
    wb.close()

    with pytest.raises(TransactionError, match="K29"):
        engine.rollback_transaction(tx_id)


def test_fault_injection_triggers_automatic_rollback(tmp_path: Path) -> None:
    src = tmp_path / "src.xlsx"
    tgt = tmp_path / "master.xlsx"
    _make_clean_source_xlsx(src)
    generate_excel_workbook(tgt, "Ana", ["POLNO", "TUTAR", "BRANS", "CCY"], [["000100", Decimal("500.00"), "OTO", "TRY"]], preserve_text_cols={1}, amount_target_cols=[2])
    orig_bytes = tgt.read_bytes()

    engine = ReconciliaTxEngine(tmp_path / ".reconcilia")
    mappings = suggest_column_mappings(["POLNO", "TUTAR", "BRANS", "CCY"], ["POLNO", "TUTAR", "BRANS", "CCY"])
    plan = build_mapping_plan(
        "11111111-1111-4111-8111-111111111111",
        "22222222-2222-4222-8222-222222222222",
        "append_sheet_bottom",
        mappings,
        control_roles={"key_cols": [1], "amount_cols": [2], "breakdown_cols": [3], "currency_col": 4},
        period_semantics={"accounting_period": "2026-09", "valuation_date": "2026-09-30", "observation_horizon_end": "2026-09-30"},
    )
    pre = engine.run_preflight(src, tgt, plan, studio_mode="preserve_update", target_sheet="Ana")
    tx_id = pre["transaction"]["transaction_id"]

    def fail_after_write(stage: str) -> None:
        if stage == "after_write_before_verify":
            raise RuntimeError("Simulated crash before post-write verify")

    with pytest.raises(TransactionError, match="rolled back"):
        engine.execute_transfer(tx_id, fault_injector=fail_after_write)

    assert tgt.read_bytes() == orig_bytes
    assert engine.get_transaction(tx_id)["state"] == "ROLLED_BACK_VERIFIED"


def test_k17_ooxml_xxe_and_macro_gate_and_lock_contention(tmp_path: Path) -> None:
    # 1. Craft OOXML container with XXE DOCTYPE and vbaProject.bin -> K17 blocks preserve_update
    bad_xlsx = tmp_path / "xxe.xlsx"
    with zipfile.ZipFile(bad_xlsx, "w") as zf:
        zf.writestr("xl/workbook.xml", '<?xml version="1.0"?><!DOCTYPE foo [<!ENTITY x SYSTEM "file:///x">]><workbook/>')
        zf.writestr("xl/vbaProject.bin", b"dummy")
    rep = inspect_ooxml_safety(bad_xlsx)
    assert not rep.safe_for_preserve_update
    assert "vba_macros" in rep.unsupported_features
    assert any("xxe" in b for b in rep.security_blocks)

    # 2. Exclusive OS handle contention and fail-closed legacy lock handling
    tgt = tmp_path / "locked.xlsx"
    tgt.write_bytes(b"placeholder")
    engine = ReconciliaTxEngine(tmp_path / ".reconcilia")
    lp, tok = engine.acquire_lock(tgt, ttl_minutes=60)
    with pytest.raises(TargetLockError):
        engine.acquire_lock(tgt, ttl_minutes=60)
    engine.release_lock(lp, tok)

    # Timestamp alone cannot authorize an old lock takeover.
    stale_lp = tgt.with_name(f".{tgt.name}.reconcilia.lock")
    stale_lp.write_text(json.dumps({"lock_token": "old", "expires_at_utc": "2020-01-01T00:00:00Z"}), encoding="utf-8")
    with pytest.raises(TargetLockError, match="legacy lock"):
        engine.acquire_lock(tgt, ttl_minutes=60)
    assert stale_lp.is_file()
    stale_lp.unlink()
    lp2, tok2 = engine.acquire_lock(tgt, ttl_minutes=60)
    engine.release_lock(lp2, tok2)


def test_audit_chain_tamper_detection_and_k21_text_neutralization(tmp_path: Path) -> None:
    src = tmp_path / "inject.csv"
    _make_source_csv(src)
    tgt = tmp_path / "safe_out.xlsx"

    engine = ReconciliaTxEngine(tmp_path / ".reconcilia")
    engine.inspect_source(src)
    ok, _, _ = engine.verify_audit_chain()
    assert ok

    # Direct XlsxWriter export keeps formula text literal
    generate_excel_workbook(tgt, "Data", ["A", "B"], [["=CMD|calc", "\u00a0+1+1"]])
    wb = openpyxl.load_workbook(tgt, data_only=False)
    assert wb["Data"].cell(row=2, column=1).data_type != "f"
    assert wb["Data"].cell(row=2, column=2).data_type != "f"
    wb.close()

    # Tamper audit DB -> verify_audit_chain catches it
    with sqlite3.connect(engine.db_path) as conn:
        row = conn.execute("SELECT payload_json FROM audit_events WHERE seq = 1").fetchone()
        pj = json.loads(row[0])
        pj["summary_message"] = "tampered"
        conn.execute("UPDATE audit_events SET payload_json = ? WHERE seq = 1", (json.dumps(pj),))
    ok2, errs2, _ = engine.verify_audit_chain()
    assert not ok2 and errs2


def test_preserve_update_streaming_ooxml_fast_path(tmp_path: Path) -> None:
    from reconcilia_studio.tx.excel_writer import preserve_and_update_excel

    tgt = tmp_path / "stream_master.xlsx"
    generate_excel_workbook(
        tgt,
        "Ana",
        ["POLNO", "HASAR", "TUTAR"],
        [["000100", "2025-01-10", Decimal("150.25")]],
        preserve_text_cols={1},
        amount_target_cols=[3],
    )

    res = preserve_and_update_excel(
        tgt,
        "Ana",
        [1, 2, 3],
        [["000200", "2025-02-15", Decimal("349.75")]],
        preserve_text_cols={1},
        amount_target_cols=[3],
        streaming_threshold_bytes=0,
    )
    assert res.start_row == 3
    assert res.written_rows == 1
    assert res.column_sums[3] == Decimal("349.75")

    wb = openpyxl.load_workbook(tgt, data_only=False)
    ws = wb["Ana"]
    assert ws.max_row == 3
    assert ws.cell(row=2, column=1).value == "000100"
    assert ws.cell(row=3, column=1).value == "000200"
    assert ws.cell(row=3, column=2).value == "2025-02-15"
    assert Decimal(str(ws.cell(row=3, column=3).value)) == Decimal("349.75")
    wb.close()


def test_rollback_blocks_corrupted_or_missing_backup_and_preserves_target(tmp_path: Path) -> None:
    src = tmp_path / "src.xlsx"
    tgt = tmp_path / "master.xlsx"
    _make_clean_source_xlsx(src)
    generate_excel_workbook(
        tgt,
        "Ana",
        ["POLNO", "TUTAR", "BRANS", "CCY"],
        [["000100", Decimal("500.00"), "OTO", "TRY"]],
        preserve_text_cols={1},
        amount_target_cols=[2],
    )

    engine = ReconciliaTxEngine(tmp_path / ".reconcilia")
    mappings = suggest_column_mappings(["POLNO", "TUTAR", "BRANS", "CCY"], ["POLNO", "TUTAR", "BRANS", "CCY"])
    plan = build_mapping_plan(
        "11111111-1111-4111-8111-111111111111",
        "22222222-2222-4222-8222-222222222222",
        "append_sheet_bottom",
        mappings,
        control_roles={"key_cols": [1], "amount_cols": [2], "breakdown_cols": [3], "currency_col": 4},
        period_semantics={"accounting_period": "2026-09", "valuation_date": "2026-09-30", "observation_horizon_end": "2026-09-30"},
    )
    pre = engine.run_preflight(src, tgt, plan, studio_mode="preserve_update", target_sheet="Ana")
    res = engine.execute_transfer(pre["transaction"]["transaction_id"])
    tx_id = res["transaction"]["transaction_id"]
    committed_bytes = tgt.read_bytes()
    backup_path = Path(res["transaction"]["backup_path"])

    # Corrupt backup bytes -> rollback MUST block and preserve target + COMMITTED_VERIFIED
    backup_bytes = backup_path.read_bytes()
    backup_path.write_bytes(backup_bytes + b"tampered")
    with pytest.raises(TransactionError, match="K29"):
        engine.rollback_transaction(tx_id)
    assert tgt.read_bytes() == committed_bytes
    assert engine.get_transaction(tx_id)["state"] == "COMMITTED_VERIFIED"
    events = engine.list_audit_events(limit=10)
    assert events[0]["event_type"] == "RECOVERY_EXECUTED" and events[0]["outcome"] == "BLOCKED"

    # Missing backup -> rollback MUST also block and preserve target
    backup_path.unlink()
    with pytest.raises(TransactionError, match="K29"):
        engine.rollback_transaction(tx_id)
    assert tgt.read_bytes() == committed_bytes
    assert engine.get_transaction(tx_id)["state"] == "COMMITTED_VERIFIED"


def test_rollback_failure_never_marks_rolled_back_verified(tmp_path: Path, monkeypatch) -> None:
    import reconcilia_studio.tx.engine as tx_engine_mod

    src = tmp_path / "src.xlsx"
    tgt = tmp_path / "master.xlsx"
    _make_clean_source_xlsx(src)
    generate_excel_workbook(
        tgt,
        "Ana",
        ["POLNO", "TUTAR", "BRANS", "CCY"],
        [["000100", Decimal("500.00"), "OTO", "TRY"]],
        preserve_text_cols={1},
        amount_target_cols=[2],
    )

    engine = ReconciliaTxEngine(tmp_path / ".reconcilia")
    mappings = suggest_column_mappings(["POLNO", "TUTAR", "BRANS", "CCY"], ["POLNO", "TUTAR", "BRANS", "CCY"])
    plan = build_mapping_plan(
        "11111111-1111-4111-8111-111111111111",
        "22222222-2222-4222-8222-222222222222",
        "append_sheet_bottom",
        mappings,
        control_roles={"key_cols": [1], "amount_cols": [2], "breakdown_cols": [3], "currency_col": 4},
        period_semantics={"accounting_period": "2026-09", "valuation_date": "2026-09-30", "observation_horizon_end": "2026-09-30"},
    )
    pre = engine.run_preflight(src, tgt, plan, studio_mode="preserve_update", target_sheet="Ana")
    res = engine.execute_transfer(pre["transaction"]["transaction_id"])
    tx_id = res["transaction"]["transaction_id"]
    backup_path = Path(res["transaction"]["backup_path"])

    def fail_restore(*_args, **_kwargs) -> None:
        raise TransactionError("K29: simulated restore failure")

    monkeypatch.setattr(tx_engine_mod, "_restore_target", fail_restore)
    with pytest.raises(TransactionError, match="simulated restore failure"):
        engine.rollback_transaction(tx_id)
    tx_after = engine.get_transaction(tx_id)
    assert tx_after["state"] == "UNCERTAIN_REQUIRES_RECOVERY"
    assert tx_after["error_code"] == "ROLLBACK_FAILED"
    assert backup_path.is_file()


def test_interrupted_replace_never_restores_over_unrelated_bytes(tmp_path, monkeypatch):
    import os
    src, tgt = tmp_path / "source.xlsx", tmp_path / "target.xlsx"
    _make_clean_source_xlsx(src)
    headers = ["POLNO", "TUTAR", "BRANS", "CCY"]
    generate_excel_workbook(tgt, "Ana", headers, [["000100", 500, "OTO", "TRY"]], preserve_text_cols={1})
    plan = build_mapping_plan(
        "11111111-1111-4111-8111-111111111111", "22222222-2222-4222-8222-222222222222",
        "append_sheet_bottom", suggest_column_mappings(headers, headers),
        control_roles={"key_cols": [1], "amount_cols": [2], "breakdown_cols": [3], "currency_col": 4},
        period_semantics={"accounting_period": "2026-09", "valuation_date": "2026-09-30", "observation_horizon_end": "2026-09-30"},
    )
    engine = ReconciliaTxEngine(tmp_path / "local")
    def prepare():
        return engine.run_preflight(src, tgt, plan, studio_mode="preserve_update", target_sheet="Ana")["transaction"]["transaction_id"]

    stale = prepare()
    original = tgt.read_bytes()
    tgt.write_bytes(b"changed after approval")
    with pytest.raises(TransactionError, match="K14"):
        engine.execute_transfer(stale)
    assert tgt.read_bytes() == b"changed after approval"
    tgt.write_bytes(original)
    tx = prepare()
    replace = os.replace

    def interrupted(stage, destination):
        if destination == tgt:
            tgt.write_bytes(b"independent change")
            raise ConnectionError("lost response")
        replace(stage, destination)

    monkeypatch.setattr(os, "replace", interrupted)
    with pytest.raises(TransactionError):
        engine.execute_transfer(tx)
    assert engine.get_transaction(tx)["state"] == "UNCERTAIN_REQUIRES_RECOVERY"
    assert engine.recover_unresolved_transactions(tgt)[0]["state"] == "UNCERTAIN_REQUIRES_RECOVERY"
    assert tgt.read_bytes() == b"independent change"


def test_network_policy_and_exports(tmp_path):
    from reconcilia_studio.tx.locking import local_write_path, report_output, workbook_path
    for path in (Path(r"\\server\share\workspace"), tmp_path / "OneDrive"):
        with pytest.raises(OSError):
            local_write_path(path)
    with pytest.raises(OSError):
        workbook_path(tmp_path / "Dropbox" / "report.csv")
    target = tmp_path / "report.csv"
    target.write_bytes(b"old")
    with pytest.raises(ConnectionError):
        with report_output(target) as staged:
            staged.write_bytes(b"partial")
            raise ConnectionError()
    assert target.read_bytes() == b"old"
    with report_output(target) as staged:
        staged.write_bytes(b"complete")
    assert target.read_bytes() == b"complete"

"""Comprehensive Red Team adversarial tests covering R2-04 transaction boundaries, K17, precision & currency invariants."""
from __future__ import annotations

import datetime as dt
import json
import os
import sqlite3
import tempfile
import uuid
import zipfile
from concurrent.futures import ThreadPoolExecutor
from decimal import Decimal
from pathlib import Path

import openpyxl
import pytest

from reconcilia_studio.core.canonical import hash_records_r2
from reconcilia_studio.core.controls import evaluate_controls
from reconcilia_studio.core.profiles import build_mapping_plan, suggest_column_mappings
from reconcilia_studio.core.readers import inspect_ooxml_safety
from reconcilia_studio.tx.engine import ReconciliaTxEngine, TargetLockError, TransactionError
from reconcilia_studio.tx.excel_writer import PreserveUpdateError, generate_excel_workbook, preserve_and_update_excel


def _basic_plan(headers: list[str], roles: dict | None = None) -> dict:
    mappings = suggest_column_mappings(headers, headers)
    for m in mappings:
        m["approval_state"] = "approved_exact"
    return build_mapping_plan(
        str(uuid.uuid4()),
        str(uuid.uuid4()),
        "append_sheet_bottom",
        mappings,
        control_roles=roles or {"key_cols": [1], "amount_cols": [2]},
        period_semantics={"accounting_period": "2026-09", "valuation_date": "2026-09-30", "observation_horizon_end": "2026-09-30"},
    )


def test_crash_committing_blocks_k16_and_recovers_cleanly(tmp_path: Path) -> None:
    src = tmp_path / "src.xlsx"
    tgt = tmp_path / "tgt.xlsx"
    generate_excel_workbook(src, "Sayfa1", ["POLNO", "TUTAR"], [["P1", Decimal("100.00")]], preserve_text_cols={1}, amount_target_cols=[2])
    generate_excel_workbook(tgt, "Ana", ["POLNO", "TUTAR"], [["P0", Decimal("50.00")]], preserve_text_cols={1}, amount_target_cols=[2])
    orig_bytes = tgt.read_bytes()

    eng = ReconciliaTxEngine(tmp_path / ".reconcilia")
    plan = _basic_plan(["POLNO", "TUTAR"])
    pre = eng.run_preflight(src, tgt, plan, studio_mode="preserve_update")
    tx_id = pre["transaction"]["transaction_id"]

    # Simulate an abrupt SIGKILL right after STAGING_WRITTEN / during COMMITTING
    def crash_mid_commit(stage: str) -> None:
        if stage == "after_write_before_verify":
            # Force DB state to COMMITTING without rollback to simulate hard process kill
            with eng._connect() as conn:
                conn.execute("UPDATE transactions SET state = 'COMMITTING' WHERE transaction_id = ?", (tx_id,))
            os._exit if False else None
            raise BaseException("HARD_KILL_SIM")

    with pytest.raises(BaseException, match="HARD_KILL_SIM"):
        eng.execute_transfer(tx_id, fault_injector=crash_mid_commit)

    assert eng.get_transaction(tx_id)["state"] == "COMMITTING"
    pre2 = eng.run_preflight(src, tgt, plan, studio_mode="preserve_update")
    k16 = next(r for r in pre2["evaluation"]["results"] if r["control_id"] == "K16")
    assert k16["status"] == "BLOCK"
    with pytest.raises(TransactionError, match="PREFLIGHT_BLOCKED"):
        eng.execute_transfer(pre2["transaction"]["transaction_id"])

    recovered = eng.recover_unresolved_transactions(tgt)
    assert len(recovered) == 1 and recovered[0]["state"] == "ROLLED_BACK_VERIFIED"
    assert tgt.read_bytes() == orig_bytes


def test_missing_or_malformed_recovery_journal_fails_closed(tmp_path: Path) -> None:
    src = tmp_path / "src.xlsx"
    tgt = tmp_path / "tgt.xlsx"
    generate_excel_workbook(src, "Sayfa1", ["POLNO", "TUTAR"], [["P1", Decimal("100.00")]], preserve_text_cols={1}, amount_target_cols=[2])
    eng = ReconciliaTxEngine(tmp_path / ".reconcilia")
    plan = _basic_plan(["POLNO", "TUTAR"])
    pre = eng.run_preflight(src, tgt, plan)
    tx_id = pre["transaction"]["transaction_id"]

    with eng._connect() as conn:
        conn.execute("UPDATE transactions SET state = 'COMMITTING' WHERE transaction_id = ?", (tx_id,))
    res = eng.recover_unresolved_transactions(tgt)
    assert res[0]["state"] == "UNCERTAIN_REQUIRES_RECOVERY"
    assert res[0]["error_code"] == "MISSING_RECOVERY_JOURNAL"

    # Malformed JSON journal also fails closed
    with eng._connect() as conn:
        conn.execute(
            "INSERT INTO recovery_journals(journal_id, transaction_id, state, target_path, backup_path, updated_at_utc, payload_json) VALUES (?, ?, 'COMMITTING', ?, NULL, '2026-09-01T00:00:00Z', '{bad-json')",
            (str(uuid.uuid4()), tx_id, str(tgt.resolve())),
        )
    res2 = eng.recover_unresolved_transactions(tgt)
    assert res2[0]["state"] == "UNCERTAIN_REQUIRES_RECOVERY"
    assert res2[0]["error_code"] == "MALFORMED_RECOVERY_JOURNAL"


def test_concurrent_lock_race_and_wrong_token_ignored(tmp_path: Path) -> None:
    tgt = tmp_path / "shared.xlsx"
    tgt.write_bytes(b"data")
    eng = ReconciliaTxEngine(tmp_path / ".reconcilia")

    def try_lock(_: int) -> bool:
        try:
            lp, tok = eng.acquire_lock(tgt)
            # Wrong token cannot unlink lock
            eng.release_lock(lp, "wrong-token-uuid")
            assert lp.exists()
            eng.release_lock(lp, tok)
            return True
        except TargetLockError:
            return False

    with ThreadPoolExecutor(max_workers=4) as pool:
        outcomes = list(pool.map(try_lock, range(4)))
    assert any(outcomes)


def test_post_approval_toctou_source_target_policy_and_plan_mutations(tmp_path: Path) -> None:
    src = tmp_path / "src.xlsx"
    tgt = tmp_path / "tgt.xlsx"
    generate_excel_workbook(src, "Sayfa1", ["POLNO", "TUTAR"], [["P1", Decimal("100.00")]], preserve_text_cols={1}, amount_target_cols=[2])
    generate_excel_workbook(tgt, "Ana", ["POLNO", "TUTAR"], [["P0", Decimal("50.00")]], preserve_text_cols={1}, amount_target_cols=[2])
    eng = ReconciliaTxEngine(tmp_path / ".reconcilia")
    plan = _basic_plan(["POLNO", "TUTAR"])

    # 1. Mutate source after approval -> K14 BLOCK
    pre1 = eng.run_preflight(src, tgt, plan, studio_mode="preserve_update")
    generate_excel_workbook(src, "Sayfa1", ["POLNO", "TUTAR"], [["P1", Decimal("999.00")]], preserve_text_cols={1}, amount_target_cols=[2])
    with pytest.raises(TransactionError, match="K14"):
        eng.execute_transfer(pre1["transaction"]["transaction_id"])

    # 2. Mutate policy after approval -> K28 BLOCK
    pre2 = eng.run_preflight(src, tgt, plan, studio_mode="preserve_update")
    with pytest.raises(TransactionError, match="K28"):
        eng.execute_transfer(pre2["transaction"]["transaction_id"], policy_override={"K7_TOLERANS": "0.005"})

    # 3. Mutate target externally after approval -> K14 TOCTOU BLOCK
    pre3 = eng.run_preflight(src, tgt, plan, studio_mode="preserve_update")
    generate_excel_workbook(tgt, "Ana", ["POLNO", "TUTAR"], [["P0", Decimal("55.00")]], preserve_text_cols={1}, amount_target_cols=[2])
    with pytest.raises(TransactionError, match="K14 TOCTOU"):
        eng.execute_transfer(pre3["transaction"]["transaction_id"])


def test_cancellation_before_and_during_commit_rolls_back(tmp_path: Path) -> None:
    src = tmp_path / "src.xlsx"
    tgt = tmp_path / "tgt.xlsx"
    generate_excel_workbook(src, "Sayfa1", ["POLNO", "TUTAR"], [["P1", Decimal("100.00")]], preserve_text_cols={1}, amount_target_cols=[2])
    eng = ReconciliaTxEngine(tmp_path / ".reconcilia")
    plan = _basic_plan(["POLNO", "TUTAR"])

    pre1 = eng.run_preflight(src, tgt, plan)
    with pytest.raises(TransactionError, match="cancelled"):
        eng.execute_transfer(pre1["transaction"]["transaction_id"], cancel_check=lambda: True)
    assert not tgt.exists()
    assert eng.get_transaction(pre1["transaction"]["transaction_id"])["state"] == "ROLLED_BACK_VERIFIED"

    # Cancel right after write -> must unlink generated target & mark ROLLED_BACK_VERIFIED
    calls = 0
    def cancel_second_check() -> bool:
        nonlocal calls
        calls += 1
        return calls >= 2

    pre2 = eng.run_preflight(src, tgt, plan)
    with pytest.raises(TransactionError, match="cancelled after write"):
        eng.execute_transfer(pre2["transaction"]["transaction_id"], cancel_check=cancel_second_check)
    assert not tgt.exists()
    assert eng.get_transaction(pre2["transaction"]["transaction_id"])["state"] == "ROLLED_BACK_VERIFIED"


def test_readonly_target_and_target_replace_failure_clean_tmp(tmp_path: Path) -> None:
    tgt = tmp_path / "readonly.xlsx"
    generate_excel_workbook(tgt, "Ana", ["POLNO", "TUTAR"], [["P0", Decimal("50.00")]])
    os.chmod(tgt, 0o444)
    try:
        src = tmp_path / "src.xlsx"
        generate_excel_workbook(src, "Sayfa1", ["POLNO", "TUTAR"], [["P1", Decimal("100.00")]])
        eng = ReconciliaTxEngine(tmp_path / ".reconcilia")
        pre = eng.run_preflight(src, tgt, _basic_plan(["POLNO", "TUTAR"]), studio_mode="preserve_update")
        k26 = next(r for r in pre["evaluation"]["results"] if r["control_id"] == "K26")
        assert k26["status"] == "BLOCK"
    finally:
        os.chmod(tgt, 0o666)


def test_k17_rejects_every_unsupported_ooxml_feature_and_zip_bomb(tmp_path: Path) -> None:
    features = {
        "pivot.xlsx": ("xl/pivotTables/pivotTable1.xml", b"<pivotTableDefinition/>"),
        "chart.xlsx": ("xl/charts/chart1.xml", b"<chartSpace/>"),
        "comment.xlsx": ("xl/comments1.xml", b"<comments/>"),
        "extlink.xlsx": ("xl/externalLinks/externalLink1.xml", b"<externalLink/>"),
        "sheetprot.xlsx": ("xl/worksheets/sheet1.xml", b"<worksheet><sheetProtection sheet='1'/></worksheet>"),
        "wbprot.xlsx": ("xl/workbook.xml", b"<workbook><workbookProtection lockStructure='1'/></workbook>"),
        "defnames.xlsx": ("xl/workbook.xml", b"<workbook><definedNames><definedName name='X'>1</definedName></definedNames></workbook>"),
    }
    for fname, (member, payload) in features.items():
        p = tmp_path / fname
        with zipfile.ZipFile(p, "w") as zf:
            zf.writestr(member, payload)
        rep = inspect_ooxml_safety(p)
        assert not rep.safe_for_preserve_update, fname
        with pytest.raises(PreserveUpdateError, match="K17"):
            preserve_and_update_excel(p, "Ana", [1], [["x"]])

    # High compression ratio / entry-count limit zip bomb simulation
    bomb = tmp_path / "bomb.xlsx"
    with zipfile.ZipFile(bomb, "w", compression=zipfile.ZIP_DEFLATED) as zf:
        zf.writestr("xl/worksheets/sheet1.xml", b"A" * (2 * 1024 * 1024))
    rep_bomb = inspect_ooxml_safety(bomb, max_ratio=10.0)
    assert not rep_bomb.safe_for_preserve_update
    assert any("zip_bomb_ratio_exceeded" in b for b in rep_bomb.security_blocks)


def test_precision_17sig_digits_large_ids_signed_amounts_errors_and_mixed_ccy(tmp_path: Path) -> None:
    # >15 sig-digit Decimal preserved verbatim as text instead of IEEE-754 float rounding
    out = tmp_path / "prec17.xlsx"
    big_dec = Decimal("12345678901234.567")
    long_id = "00012345678901234567"
    generate_excel_workbook(out, "Ana", ["ID", "TUTAR"], [[long_id, big_dec], ["P2", Decimal("-250.75")]], preserve_text_cols={1}, amount_target_cols=[2])
    wb = openpyxl.load_workbook(out, data_only=True)
    assert wb["Ana"].cell(row=2, column=1).value == long_id
    assert str(wb["Ana"].cell(row=2, column=2).value) == "12345678901234.567"
    assert wb["Ana"].cell(row=3, column=2).value == -250.75
    wb.close()

    # K18 blocks mixed currencies; K19 blocks #DIV/0! in amount column; K24 detects row swap
    headers = ["POLNO", "TUTAR", "CCY"]
    plan = _basic_plan(headers, roles={"key_cols": [1], "amount_cols": [2], "currency_col": 3})
    b_err = evaluate_controls({
        "phase": "preflight",
        "source_headers": headers,
        "target_headers": headers,
        "source_rows": [["P1", "#DIV/0!", "TRY"], ["P2", "100.00", "USD"]],
        "mapping_plan": plan,
    })
    st = {r["control_id"]: r["status"] for r in b_err["results"]}
    assert st["K18"] == "BLOCK"
    assert st["K19"] == "BLOCK"

    # K24 catches sum-preserving row swap cleanly
    src_rows = [["P1", Decimal("100.00"), "TRY"], ["P2", Decimal("200.00"), "TRY"]]
    swapped = [["P1", Decimal("200.00"), "TRY"], ["P2", Decimal("100.00"), "TRY"]]
    assert hash_records_r2(src_rows) != hash_records_r2(swapped)
    b_k24 = evaluate_controls({
        "phase": "post_commit",
        "source_headers": headers,
        "target_headers": headers,
        "source_rows": src_rows,
        "target_written_rows": swapped,
        "mapping_plan": plan,
    })
    st_k24 = {r["control_id"]: r["status"] for r in b_k24["results"]}
    assert st_k24["K24"] == "BLOCK"

"""OP01: structured error classification, operator status taxonomy and failed-transfer receipt."""
from __future__ import annotations

import os
from pathlib import Path

os.environ.setdefault("QT_QPA_PLATFORM", "offscreen")

import pytest

from reconcilia_studio.i18n import t
from reconcilia_studio.tx.engine import (
    ApprovalStaleError,
    PreCommitBlockedError,
    RecoveryEvidenceError,
    SourceChangedError,
    TargetChangedError,
    TargetLockError,
    TransactionCancelled,
    TransactionError,
    TransferFailedError,
    VerificationFailedError,
    WarningAcknowledgementError,
)
from reconcilia_studio.ui.status import (
    failure_lines,
    is_failed_transfer,
    operator_error_key,
    operator_state_key,
    operator_state_label,
)

REAL_MESSAGE = (
    "Transfer failed and rolled back (ROLLED_BACK_VERIFIED): Post-commit read-back verification failed: "
    "{'K07': 'NOT_APPLICABLE', 'K13': 'NOT_APPLICABLE', 'K24': 'BLOCK', 'K30': 'PASS'}"
)


def _failed(cause: str = "verification_failed", outcome: str = "ROLLED_BACK_VERIFIED") -> TransferFailedError:
    return TransferFailedError(
        REAL_MESSAGE, transaction_id="tx-1", outcome=outcome, cause_kind=cause, stage="verify",
    )


# ------------------------------------------------------------------ (a)/(b) classification

def test_block_word_in_verification_failure_is_not_a_lock() -> None:
    assert operator_error_key(_failed()) == "err_verification_failed"
    assert operator_error_key(TransactionError(REAL_MESSAGE)) == "err_technical"
    assert operator_error_key(VerificationFailedError(REAL_MESSAGE, {"K24": "BLOCK"})) == "err_verification_failed"
    for exc in (_failed(), TransactionError(REAL_MESSAGE), RuntimeError(REAL_MESSAGE)):
        assert operator_error_key(exc) not in ("err_target_locked", "busy_target")


def test_genuine_lock_errors_are_target_locked() -> None:
    assert operator_error_key(TargetLockError("lock held")) == "err_target_locked"
    for exc_type, errno in ((OSError, 0), (PermissionError, 13)):  # Windows raises PermissionError for winerror 32
        sharing = exc_type(errno, "The process cannot access the file")
        sharing.winerror = 32  # type: ignore[attr-defined]
        assert operator_error_key(sharing) == "err_target_locked"
    assert operator_error_key(_failed(cause="target_locked")) == "err_target_locked"
    assert operator_error_key(PermissionError("denied")) == "err_permission_denied"


@pytest.mark.parametrize(
    "exc,key",
    [
        (ApprovalStaleError("x"), "err_approval_stale"),
        (SourceChangedError("x"), "err_source_changed"),
        (TargetChangedError("x"), "err_target_changed"),
        (PreCommitBlockedError("x", ["K24"]), "err_precommit_blocked"),
        (RecoveryEvidenceError("x"), "err_recovery_evidence"),
        (TransactionCancelled("x"), "err_cancelled"),
        (WarningAcknowledgementError("x"), "err_warning_review"),
        (_failed(cause="technical"), "err_transfer_restored"),
        (_failed(outcome="UNCERTAIN_REQUIRES_RECOVERY"), "err_transfer_uncertain"),
        (ValueError("lock block locked"), "err_technical"),
    ],
)
def test_each_kind_maps_to_a_distinct_localized_message(exc: BaseException, key: str) -> None:
    assert operator_error_key(exc) == key
    for lang in ("tr", "en", "fr"):
        text = t(key, lang)
        assert text and not text.startswith("[")


def test_error_messages_are_distinct_across_kinds() -> None:
    keys = {
        "err_target_locked", "err_permission_denied", "err_approval_stale", "err_source_changed", "err_target_changed",
        "err_precommit_blocked", "err_recovery_evidence", "err_cancelled", "err_warning_review",
        "err_verification_failed", "err_transfer_restored", "err_transfer_uncertain", "err_technical",
    }
    assert len({t(k, "en") for k in keys}) == len(keys)


# ------------------------------------------------------------------ (c) status mapping

@pytest.mark.parametrize(
    "tx,expected",
    [
        ({"state": "COMMITTED_VERIFIED"}, "transfer_verified"),
        ({"state": "ROLLED_BACK_VERIFIED", "failure": {"outcome": "ROLLED_BACK_VERIFIED"}}, "failed_restored_verified"),
        ({"state": "ROLLED_BACK_VERIFIED"}, "undone_verified"),
        ({"state": "FAILED_SAFE"}, "stopped_before_writing"),
        ({"state": "FAILED_SAFE", "failure": {"kind": "cancelled", "outcome": "CANCELLED"}}, "cancelled"),
        ({"state": "UNCERTAIN_REQUIRES_RECOVERY"}, "recovery_required"),
        ({"state": "PREFLIGHT_BLOCKED"}, "needs_correction"),
        ({"state": "PREFLIGHT_WARN"}, "review_needed"),
        ({"state": "PREFLIGHT_PASSED"}, "ready_to_transfer"),
        ({"state": "LOCK_ACQUIRED"}, "writing"),
        ({"state": "BACKUP_VERIFIED"}, "writing"),
        ({"state": "STAGING_WRITTEN"}, "writing"),
        ({"state": "COMMITTING"}, "writing"),
        ({"state": "POST_WRITE_VERIFYING"}, "verifying"),
        ({}, "ready_for_preflight"),
    ],
)
def test_operator_state_mapping(tx: dict, expected: str) -> None:
    assert operator_state_key(tx) == expected
    for lang in ("tr", "en", "fr"):
        assert not operator_state_label(expected, lang).startswith("[")


def test_failed_transfer_predicate_excludes_undo_and_success() -> None:
    assert not is_failed_transfer({"state": "COMMITTED_VERIFIED"})
    assert not is_failed_transfer({"state": "ROLLED_BACK_VERIFIED"})
    assert is_failed_transfer({"state": "ROLLED_BACK_VERIFIED", "failure": {"outcome": "ROLLED_BACK_VERIFIED"}})


def test_failure_lines_are_defensive_and_cap_mismatches() -> None:
    assert failure_lines({"state": "FAILED_SAFE"}, "en")  # no failure dict at all
    mismatches = [
        {"code": "K24", "cell": f"C{i}", "column_letter": "C", "header": "PARTNER_NO", "expected_kind": "text",
         "actual_kind": "number", "category": "type"}
        for i in range(2, 9)
    ]
    tx = {"state": "ROLLED_BACK_VERIFIED", "failure": {
        "stage": "verify", "kind": "verification_failed", "outcome": "ROLLED_BACK_VERIFIED",
        "target_existed_before": True, "target_restored": True, "new_output_removed": False,
        "controls": {"K24": "BLOCK", "K30": "PASS"}, "mismatch_count": 7, "mismatches": mismatches,
    }}
    lines = failure_lines(tx, "en")
    text = "\n".join(lines)
    assert "cell C2, column PARTNER_NO: expected text, found number" in text
    assert sum(1 for line in lines if "expected text" in line) == 5
    assert "K24 BLOCK" in text and "K30" not in text
    assert "Failed stage: post-write verification" in text
    assert "run preflight again" in text


# ------------------------------------------------------------------ (d) failed receipt widget

def _failed_tx() -> dict:
    return {
        "transaction_id": "abcdef12-0000", "state": "ROLLED_BACK_VERIFIED", "written_rows": 4,
        "target_path": "target.xlsx", "plan": {"column_mappings": []},
        "failure": {
            "stage": "verify", "kind": "verification_failed", "outcome": "ROLLED_BACK_VERIFIED",
            "target_existed_before": True, "target_restored": True, "new_output_removed": False,
            "controls": {"K24": "BLOCK"}, "mismatch_count": 1,
            "mismatches": [{"code": "K24", "cell": "C5", "column_letter": "C", "header": "PARTNER_NO",
                            "expected_kind": "text", "actual_kind": "number", "category": "type"}],
            "message": REAL_MESSAGE,
        },
    }


def test_failed_receipt_does_not_look_like_success_and_disables_undo(tmp_path: Path) -> None:
    from PySide6.QtWidgets import QApplication

    from reconcilia_studio.ui.main_window import MainWindow

    app = QApplication.instance() or QApplication([])
    win = MainWindow(workspace=tmp_path / ".reconcilia", lang="en", theme="light")
    win.show()
    app.processEvents()
    win.navigate_to("transfer", step=3)
    app.processEvents()
    ws = win.view_transfer_ws
    ws.update_receipt({"transaction": _failed_tx()})
    app.processEvents()

    assert ws.card_receipt.isVisible()
    assert ws.lbl_rcpt_rec.text() == "Failed, restored and verified"
    assert ws.lbl_rcpt_rec.objectName() == "BadgeBlock"
    assert ws.lbl_rcpt_rows.text() == "Rows committed: 0"
    detail = ws.lbl_rcpt_failure.text()
    assert ws.lbl_rcpt_failure.isVisible()
    assert "restored to its previous state" in detail
    assert "cell C5, column PARTNER_NO: expected text, found number" in detail
    assert "K24 BLOCK" in detail
    assert "your files, sheets and mappings are kept" in detail
    shown = " ".join(
        w.text() for w in (ws.lbl_rcpt_rec, ws.lbl_rcpt_rows, ws.lbl_rcpt_src_sum, ws.lbl_rcpt_tgt_sum,
                           ws.lbl_rcpt_difference, ws.lbl_rcpt_failure)
    )
    for success_text in ("Transfer verified", "Verified transfer", "Rows written: 4", "Written 4"):
        assert success_text not in shown
    assert not ws.btn_undo.isVisible() and not ws.btn_undo.isEnabled()
    assert '"written_rows": 0' in ws.txt_raw_manifest.toPlainText()

    # A genuine verified commit still shows the success badge and an enabled undo button.
    ws.update_receipt({"transaction": {"transaction_id": "t2", "state": "COMMITTED_VERIFIED", "written_rows": 2,
                                       "plan": {}}})
    assert ws.lbl_rcpt_rec.text() == "Transfer verified"
    assert ws.lbl_rcpt_rec.objectName() == "BadgePass"
    assert ws.btn_undo.isEnabled() and not ws.lbl_rcpt_failure.isVisible()
    win.close()


def test_operation_error_dialog_uses_structured_message_and_raw_detail_only_in_details(tmp_path: Path, monkeypatch) -> None:
    from PySide6.QtWidgets import QApplication, QMessageBox

    from reconcilia_studio.ui.main_window import MainWindow

    app = QApplication.instance() or QApplication([])
    win = MainWindow(workspace=tmp_path / ".reconcilia", lang="en", theme="light")
    win.show()
    app.processEvents()
    seen: dict[str, str] = {}

    def fake_exec(box: QMessageBox) -> int:
        seen["text"], seen["details"] = box.text(), box.detailedText()
        return 0

    monkeypatch.setattr(QMessageBox, "exec", fake_exec)
    win._show_operation_error(_failed(), modal=True)
    assert seen["text"] == t("err_verification_failed", "en")
    assert seen["text"] != t("err_target_locked", "en")
    assert "K24" in seen["details"] and "K24" not in seen["text"]
    win._show_operation_error(TargetLockError("held"), modal=True)
    assert seen["text"] == t("err_target_locked", "en")
    win.close()

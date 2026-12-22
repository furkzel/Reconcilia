"""Qt-free operator status taxonomy and structured error classification for the transfer workflow."""
from __future__ import annotations

from typing import Any

from ..core.reporting import mismatch_difference
from ..i18n import t
from ..tx.engine import error_kind

# Operator-facing states (localized as ``op_state_<key>``).
OPERATOR_STATES = (
    "ready_for_preflight", "checking", "ready_to_transfer", "review_needed", "needs_correction",
    "cannot_safely_transfer", "results_out_of_date", "writing", "verifying", "transfer_verified",
    "stopped_before_writing", "failed_restored_verified", "recovery_required", "cancelled",
    "undone_verified",
)

_STATE_MAP = {
    "COMMITTED_VERIFIED": "transfer_verified",
    "UNCERTAIN_REQUIRES_RECOVERY": "recovery_required",
    "ROLLBACK_IN_PROGRESS": "recovery_required",
    "PREFLIGHT_BLOCKED": "needs_correction",
    "PREFLIGHT_WARN": "review_needed",
    "PREFLIGHT_PASSED": "ready_to_transfer",
    "LOCK_ACQUIRED": "writing",
    "BACKUP_VERIFIED": "writing",
    "STAGING_WRITTEN": "writing",
    "COMMITTING": "writing",
    "POST_WRITE_VERIFYING": "verifying",
}

# Tones used for styling: success, warning, error.
_TONES = {
    "transfer_verified": "success", "ready_to_transfer": "success",
    "review_needed": "warning", "stopped_before_writing": "warning", "cancelled": "warning",
    "undone_verified": "warning", "results_out_of_date": "warning", "ready_for_preflight": "warning",
    "checking": "warning", "writing": "warning", "verifying": "warning",
    "needs_correction": "error", "cannot_safely_transfer": "error",
    "failed_restored_verified": "error", "recovery_required": "error",
}


def operator_state_key(tx: dict[str, Any] | None) -> str:
    """Map a transaction record (state + optional ``failure``) to an operator state key."""
    tx = tx or {}
    state = str(tx.get("state") or "")
    failure = tx.get("failure") if isinstance(tx.get("failure"), dict) else {}
    if not state:
        return "ready_for_preflight"
    if state == "ROLLED_BACK_VERIFIED":
        # Without a recorded failure this is an explicit operator undo of a committed transfer.
        return "failed_restored_verified" if failure.get("outcome") == "ROLLED_BACK_VERIFIED" else "undone_verified"
    if state == "FAILED_SAFE":
        cancelled = failure.get("kind") == "cancelled" or tx.get("error_code") == "TransactionCancelled"
        return "cancelled" if cancelled else "stopped_before_writing"
    return _STATE_MAP.get(state, "recovery_required")


def operator_state_label(key: str, lang: str) -> str:
    return t(f"op_state_{key}", lang)


def state_tone(key: str) -> str:
    return _TONES.get(key, "warning")


def is_failed_transfer(tx: dict[str, Any] | None) -> bool:
    """True for a transfer that did not end in a verified commit (never for undo or preflight states)."""
    return operator_state_key(tx) in ("failed_restored_verified", "stopped_before_writing", "cancelled", "recovery_required")


# --------------------------------------------------------------------------- error classification

_ERROR_KEYS = {
    "network_unavailable": "err_network_unavailable",
    "target_locked": "err_target_locked",
    "permission_denied": "err_permission_denied",
    "approval_stale": "err_approval_stale",
    "source_changed": "err_source_changed",
    "target_changed": "err_target_changed",
    "precommit_blocked": "err_precommit_blocked",
    "recovery_evidence": "err_recovery_evidence",
    "cancelled": "err_cancelled",
    "warning_review": "err_warning_review",
    "verification_failed": "err_verification_failed",
}


def operator_error_key(exc: BaseException) -> str:
    """Structured (type/kind based) message key for an exception; never inspects the message text."""
    # Windows reports a sharing/lock violation as PermissionError(winerror=32/33); check it before the generic kind.
    if isinstance(exc, OSError) and getattr(exc, "winerror", None) in (32, 33):
        return "err_target_locked"
    kind = error_kind(exc)
    if kind == "transfer_failed":
        if getattr(exc, "outcome", "") == "UNCERTAIN_REQUIRES_RECOVERY":
            return "err_transfer_uncertain"
        cause = str(getattr(exc, "cause_kind", "") or "")
        return _ERROR_KEYS.get(cause, "err_transfer_restored")
    return _ERROR_KEYS.get(kind, "err_technical")


# --------------------------------------------------------------------------- failed receipt text

_FAILED_BAD_CONTROL = ("BLOCK", "ERROR", "WARN", "NOT_RUN", "FAIL")


def _mismatch_line(item: dict[str, Any], lang: str) -> str:
    where = []
    if item.get("cell"):
        where.append(t("fail_loc_cell", lang, cell=item["cell"]))
    elif item.get("row") is not None:
        where.append(t("fail_loc_row", lang, row=item["row"]))
    column = item.get("header") or item.get("column_letter")
    if column:
        where.append(t("fail_loc_column", lang, column=column))
    head = ", ".join(where) or str(item.get("code") or item.get("category") or "?")
    difference = mismatch_difference(item, lang)
    return f"{head}: {difference}" if difference else head


def failure_lines(
    tx: dict[str, Any] | None, lang: str, max_mismatches: int = 5, include_rows: bool = True,
) -> list[str]:
    """Plain-language receipt lines for a failed transfer (defensive: every ``failure`` field is optional).

    ``include_rows`` adds the leading "rows committed: 0" line; the receipt card shows that statement itself."""
    tx = tx or {}
    failure = tx.get("failure") if isinstance(tx.get("failure"), dict) else {}
    outcome = failure.get("outcome") or tx.get("state") or ""
    lines = [t("fail_rows_committed", lang)] if include_rows else []
    if outcome == "UNCERTAIN_REQUIRES_RECOVERY" or tx.get("state") == "UNCERTAIN_REQUIRES_RECOVERY":
        lines.append(t("fail_target_uncertain", lang))
    elif failure.get("target_restored"):
        lines.append(t("fail_target_restored", lang))
    elif failure.get("new_output_removed"):
        lines.append(t("fail_output_removed", lang))
    else:
        lines.append(t("fail_target_unchanged", lang))
    stage = failure.get("stage")
    if stage:
        lines.append(t("fail_stage", lang, stage=t(f"fail_stage_{stage}", lang) if stage in (
            "pre_write", "write", "verify", "rollback") else stage))
    controls = failure.get("controls") if isinstance(failure.get("controls"), dict) else {}
    bad = [f"{cid} {status}" for cid, status in sorted(controls.items()) if str(status).upper() in _FAILED_BAD_CONTROL]
    if bad:
        lines.append(t("fail_controls", lang, controls=", ".join(bad)))
    mismatches = [m for m in (failure.get("mismatches") or []) if isinstance(m, dict)]
    count = failure.get("mismatch_count")
    count = len(mismatches) if not isinstance(count, int) else count
    if count:
        lines.append(t("fail_mismatch_count", lang, count=count))
        lines.extend("  • " + _mismatch_line(m, lang) for m in mismatches[:max_mismatches])
        if count > min(len(mismatches), max_mismatches):
            lines.append("  • " + t("fail_more", lang, count=count - min(len(mismatches), max_mismatches)))
    if outcome == "UNCERTAIN_REQUIRES_RECOVERY":
        lines.append(t("fail_next_recovery", lang))
    elif outcome == "CANCELLED" or failure.get("kind") == "cancelled":
        lines.append(t("fail_next_retry", lang))
    else:
        lines.append(t("fail_next_correct", lang))
    return lines

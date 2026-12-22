"""Operator transfer report rendering (TXT / CSV / XLSX) from the persisted, immutable transfer report.

Reports are rendered only from evidence stored with the transaction at commit time; they are never
recomputed from current inputs. Unavailable metrics are shown as "—", never as zero, and amounts are
exact Decimal strings without cross-currency totals. Reports never contain source or target cell values:
failure locations list cell addresses and value kinds only. Preflight results are shown as plain counts
by status; coverage is never presented as a success rate.
"""
from __future__ import annotations

import csv
import io
from pathlib import Path
from typing import Any

from ..i18n import t

_DASH = "—"

# Root-cause kind -> existing operator error message key (same taxonomy as the transfer receipt).
_KIND_KEYS = {
    "network_unavailable": "err_network_unavailable",
    "target_locked": "err_target_locked", "permission_denied": "err_permission_denied",
    "approval_stale": "err_approval_stale", "source_changed": "err_source_changed",
    "target_changed": "err_target_changed", "precommit_blocked": "err_precommit_blocked",
    "recovery_evidence": "err_recovery_evidence", "cancelled": "err_cancelled",
    "warning_review": "err_warning_review", "verification_failed": "err_verification_failed",
    "technical": "err_technical",
}
_STAGE_KEYS = {
    "pre_write": "fail_stage_pre_write", "write": "fail_stage_write", "verify": "fail_stage_verify",
    "rollback": "fail_stage_rollback",
}
_BAD_CONTROL = ("BLOCK", "ERROR", "WARN", "NOT_RUN", "FAIL")
_STATUS_ORDER = ("PASS", "WARN", "BLOCK", "ERROR", "NOT_APPLICABLE", "NOT_RUN")
_STATUS_KEYS = {
    "PASS": "status_pass", "WARN": "status_warn", "BLOCK": "status_blocked", "ERROR": "error",
    "NOT_APPLICABLE": "not_applicable", "NOT_RUN": "rpt_not_run",
}
MAX_REPORT_LOCATIONS = 20


def _v(value: Any) -> str:
    if value is None or value == "":
        return _DASH
    return str(value)


def outcome_state_key(report: dict[str, Any]) -> str:
    """Operator state key (``op_state_<key>``) for a report; mirrors the receipt taxonomy without importing Qt/UI."""
    outcome = str(report.get("outcome") or "")
    failure = report.get("failure") if isinstance(report.get("failure"), dict) else {}
    failed = bool(report.get("failed") or failure)
    if outcome == "COMMITTED_VERIFIED" and not failed:
        return "transfer_verified"
    if outcome in ("UNCERTAIN_REQUIRES_RECOVERY", "ROLLBACK_IN_PROGRESS"):
        return "recovery_required"
    if failed:
        if failure.get("kind") == "cancelled" or outcome == "CANCELLED":
            return "cancelled"
        if outcome == "ROLLED_BACK_VERIFIED":
            return "failed_restored_verified"
        return "stopped_before_writing"
    if outcome == "ROLLED_BACK_VERIFIED":
        return "undone_verified"
    return {"PREFLIGHT_PASSED": "ready_to_transfer", "PREFLIGHT_WARN": "review_needed",
            "PREFLIGHT_BLOCKED": "needs_correction", "FAILED_SAFE": "stopped_before_writing"}.get(outcome, "recovery_required")


def report_from_transaction(tx: dict[str, Any] | None) -> dict[str, Any] | None:
    """The persisted report of a transaction, completed with receipt-time evidence.

    * failed transfers without a stored report get a minimal one built from ``tx['failure']`` (no cell values);
    * ``tx['verification']`` (cell/row verification counts) is added when the report does not carry it;
    * the number of working-data corrections applied is added (count only).
    """
    tx = tx or {}
    report = dict(tx.get("report") or {})
    failure = tx.get("failure") if isinstance(tx.get("failure"), dict) else None
    if not report and failure:
        pre = tx.get("preflight_summary") or {}
        report = {
            "report_version": 2, "transaction_id": tx.get("transaction_id"), "outcome": failure.get("outcome") or tx.get("state"),
            "failed": True, "completed_at_utc": tx.get("updated_at_utc"),
            "source": {"file": Path(str(tx.get("source_path") or "")).name or None, "sheet": tx.get("source_sheet")},
            "target": {"file": Path(str(tx.get("target_path") or "")).name or None, "sheet": tx.get("target_sheet"),
                       "mode": tx.get("studio_mode")},
            "rows": {"read": pre.get("rows_read"), "excluded_by_filters": pre.get("rows_excluded_by_filters"),
                     "eligible": pre.get("rows_eligible"), "planned": pre.get("rows_planned"),
                     "attempted": pre.get("rows_planned"), "written": 0, "verified": 0},
            "failure": {k: failure.get(k) for k in ("stage", "kind", "outcome", "controls", "mismatch_count", "mismatches",
                                                    "target_restored", "new_output_removed")},
        }
    if not report:
        return None
    verification = tx.get("verification")
    if "verification" not in report and isinstance(verification, dict):
        report["verification"] = {k: verification.get(k) for k in (
            "cells_expected", "cells_matched", "rows_expected", "rows_found", "mismatch_count")}
    if "corrections_applied" not in report and tx.get("corrections_applied"):
        report["corrections_applied"] = len(tx["corrections_applied"])
    return report


_VALUE_CHANGED = frozenset({"numeric_value_changed", "date_value_changed", "value_changed"})
_KINDS = ("blank", "text", "number", "date", "boolean", "formula", "error")


def kind_name(kind: Any, lang: str) -> str:
    """Localized name of a cell kind (blank/text/number/date/boolean/formula/error); unknown kinds pass through."""
    return t(f"kind_{kind}", lang) if kind in _KINDS else str(kind or "?")


def mismatch_difference(item: dict[str, Any], lang: str) -> str:
    """What differs for one verification mismatch. Kinds are only named when they actually differ; an equal kind
    (a changed number, date or text) reads "value changed" instead of the uninformative "expected number, found number"."""
    expected, actual = item.get("expected_kind"), item.get("actual_kind")
    if item.get("category") in _VALUE_CHANGED or (expected and expected == actual):
        return t("fail_value_changed", lang)
    if expected or actual:
        return t("fail_loc_kinds", lang, expected=kind_name(expected, lang), actual=kind_name(actual, lang))
    return ""


def _location(item: dict[str, Any], lang: str) -> str:
    where = []
    if item.get("cell"):
        where.append(t("fail_loc_cell", lang, cell=item["cell"]))
    elif item.get("row") is not None:
        where.append(t("fail_loc_row", lang, row=item["row"]))
    column = item.get("header") or item.get("column_letter")
    if column:
        where.append(t("fail_loc_column", lang, column=column))
    head = ", ".join(where) or str(item.get("category") or "?")
    difference = mismatch_difference(item, lang)
    return f"{head}: {difference}" if difference else head


def _failure_rows(report: dict[str, Any], lang: str) -> list[tuple[str, str, str]]:
    sec = t("rpt_sec_failure", lang)
    failure = report.get("failure") if isinstance(report.get("failure"), dict) else {}
    out: list[tuple[str, str, str]] = []
    add = lambda label, value: out.append((sec, label, value))  # noqa: E731
    stage = failure.get("stage")
    add(t("rpt_stage", lang), t(_STAGE_KEYS[stage], lang) if stage in _STAGE_KEYS else _v(stage))
    kind = failure.get("kind")
    add(t("rpt_cause", lang), t(_KIND_KEYS[kind], lang) if kind in _KIND_KEYS else _v(kind))
    outcome = failure.get("outcome") or report.get("outcome")
    if outcome == "UNCERTAIN_REQUIRES_RECOVERY":
        state = t("fail_target_uncertain", lang)
    elif failure.get("target_restored"):
        state = t("fail_target_restored", lang)
    elif failure.get("new_output_removed"):
        state = t("fail_output_removed", lang)
    else:
        state = t("fail_target_unchanged", lang)
    add(t("rpt_restore", lang), state)
    controls = failure.get("controls") if isinstance(failure.get("controls"), dict) else {}
    bad = [f"{cid} {status}" for cid, status in sorted(controls.items()) if str(status).upper() in _BAD_CONTROL]
    add(t("rpt_failed_controls", lang), ", ".join(bad) or _DASH)
    mismatches = [m for m in (failure.get("mismatches") or []) if isinstance(m, dict)]
    count = failure.get("mismatch_count")
    count = len(mismatches) if not isinstance(count, int) else count
    add(t("rpt_mismatch_count", lang), str(count))
    for i, m in enumerate(mismatches[:MAX_REPORT_LOCATIONS], 1):
        add(f"{t('rpt_locations', lang)} #{i}", _location(m, lang))
    if count > min(len(mismatches), MAX_REPORT_LOCATIONS):
        add(t("rpt_locations", lang), t("fail_more", lang, count=count - min(len(mismatches), MAX_REPORT_LOCATIONS)))
    if outcome == "UNCERTAIN_REQUIRES_RECOVERY":
        nxt = t("fail_next_recovery", lang)
    elif outcome == "CANCELLED" or kind == "cancelled":
        nxt = t("fail_next_retry", lang)
    else:
        nxt = t("fail_next_correct", lang)
    add(t("rpt_next_action", lang), nxt)
    return out


def report_rows(report: dict[str, Any], lang: str) -> list[tuple[str, str, str]]:
    """Flatten a report into (section, label, value) rows shared by every output format."""
    rows: list[tuple[str, str, str]] = []
    add = rows.append
    failed = bool(report.get("failed") or isinstance(report.get("failure"), dict) and report.get("failure"))
    sec = t("rpt_sec_transfer", lang)
    add((sec, t("rpt_tx_id", lang), _v(report.get("transaction_id"))))
    add((sec, t("rpt_outcome", lang), t(f"op_state_{outcome_state_key(report)}", lang)))
    add((sec, t("rpt_completed", lang), _v(report.get("completed_at_utc"))))
    src = report.get("source") or {}
    tgt = report.get("target") or {}
    mode = tgt.get("mode")
    mode_text = t(f"mode_{mode}", lang) if mode in ("generate", "preserve_update") else _v(mode)
    add((sec, t("rpt_source", lang), f'{_v(src.get("file"))} / {_v(src.get("sheet"))}'))
    add((sec, t("rpt_target", lang), f'{_v(tgt.get("file"))} / {_v(tgt.get("sheet"))} ({mode_text})'))
    set_ref = report.get("set") or {}
    add((sec, t("rpt_set", lang), f'{set_ref.get("name")} v{set_ref.get("version")}' if set_ref.get("name") else _DASH))
    add((sec, t("rpt_period", lang), _v(report.get("accounting_period"))))
    filters = report.get("filters") or []
    add((sec, t("rpt_filters", lang), "; ".join(
        f'{f.get("column_name_or_index")} {f.get("expression")}' for f in filters if f.get("expression")
    ) or _DASH))

    sec = t("rpt_sec_rows", lang)
    r = report.get("rows") or {}
    keys = ["read", "excluded_by_filters", "eligible", "planned"]
    if failed:
        keys.append("attempted")
    keys += ["written", "verified"]
    undone = not failed and outcome_state_key(report) == "undone_verified"
    for key in keys:
        # After a verified undo the write counts describe the earlier commit, not rows that are still present.
        label_key = f"rpt_rows_{key}_undone" if undone and key in ("written", "verified") else f"rpt_rows_{key}"
        add((sec, t(label_key, lang), _v(r.get(key))))
    ver = report.get("verification") if isinstance(report.get("verification"), dict) else None
    if ver and ver.get("cells_expected") is not None:
        add((sec, t("rpt_verified_cells", lang), t(
            "rpt_verified_cells_value", lang, matched=_v(ver.get("cells_matched")), expected=_v(ver.get("cells_expected")))))

    if failed:
        rows.extend(_failure_rows(report, lang))

    sec = t("rpt_sec_amounts", lang)
    amounts = report.get("amounts") or []
    financial = report.get("financial_reconciliation") or ("configured" if amounts else "not_configured")
    if len(report.get("currencies_observed") or []) > 1:
        add((sec, t("rpt_currency", lang), t("mixed_currency_unavailable", lang)))
    if failed and not amounts:
        # Nothing was committed: only the missing-role statement is meaningful, never an "unavailable" amount line.
        if financial == "not_configured":
            add((sec, t("rpt_amounts", lang), t("amount_role_absent", lang)))
        amounts = []
    for a in amounts:
        cur = a.get("currency") or ""
        label = f'{a.get("column")} {cur}'.strip()
        add((sec, f'{label} · {t("rpt_amt_source", lang)}', _v(a.get("source_total"))))
        add((sec, f'{label} · {t("rpt_amt_before", lang)}', _v(a.get("target_before"))))
        add((sec, f'{label} · {t("rpt_amt_after", lang)}', _v(a.get("target_after"))))
        add((sec, f'{label} · {t("rpt_amt_delta", lang)}', _v(a.get("target_delta"))))
        add((sec, f'{label} · {t("rpt_amt_diff", lang)}', _v(a.get("difference"))))
    if not amounts and not failed:
        add((sec, t("rpt_amounts", lang),
             t("amount_role_absent", lang) if financial == "not_configured" else t("receipt_unavailable", lang)))
    if report.get("tolerance") is not None:
        add((sec, t("rpt_tolerance", lang), _v(report.get("tolerance"))))

    sec = t("rpt_sec_controls", lang)
    pre = report.get("preflight") or {}
    counts = pre.get("counts_by_status") or {}
    if counts or not failed:
        add((sec, t("rpt_status_counts", lang), " · ".join(
            f"{t(_STATUS_KEYS[k], lang)} {counts[k]}" for k in _STATUS_ORDER if counts.get(k)) or _DASH))
    post = report.get("post_write_checks") or {}
    if post or not failed:
        add((sec, t("rpt_post_checks", lang), ", ".join(f"{k} {v}" for k, v in post.items()) or _DASH))
    warns = report.get("approved_warnings") or []
    add((sec, t("rpt_approved_warnings", lang), "; ".join(f'{w["control_id"]}: {w["justification"]}' for w in warns) or _DASH))
    if report.get("corrections_applied"):
        add((sec, t("rpt_corrections", lang), str(report["corrections_applied"])))
    add((sec, t("rpt_auto_corrections", lang), ", ".join(report.get("automatic_corrections") or []) or _DASH))

    times = report.get("stage_times") or {}
    if times:
        sec = t("rpt_sec_timing", lang)
        for phase in ("preflight", "transfer"):
            for stage, secs in (times.get(phase) or {}).items():
                add((sec, f"{phase} · {stage}", f"{secs}"))
    persisted = report.get("persisted") or {}
    if persisted:
        add((t("rpt_sec_state", lang), t("rpt_target_sha", lang), _v(persisted.get("target_sha256"))))
        add((t("rpt_sec_state", lang), t("rpt_backup", lang), t("yes", lang) if persisted.get("backup_available") else t("no", lang)))
    return rows


def format_report_text(report: dict[str, Any], lang: str) -> str:
    lines = [t("rpt_title", lang), "=" * len(t("rpt_title", lang))]
    current = None
    for section, label, value in report_rows(report, lang):
        if section != current:
            lines += ["", section, "-" * len(section)]
            current = section
        lines.append(f"{label}: {value}")
    return "\n".join(lines) + "\n"


def csv_cell(value: Any) -> str:
    text = "" if value is None else str(value)
    if text.startswith(("\t", "\r", "\n")) or (text.lstrip().startswith(("=", "+", "-", "@")) and not _is_number(text)):
        return "'" + text
    return text


def format_report_csv(report: dict[str, Any], lang: str) -> str:
    buf = io.StringIO()
    writer = csv.writer(buf, lineterminator="\n")
    writer.writerow([t("rpt_section", lang), t("rpt_item", lang), t("rpt_value", lang)])
    for row in report_rows(report, lang):
        # Neutralize spreadsheet formula triggers in exported text.
        writer.writerow([csv_cell(c) for c in row])
    return buf.getvalue()


def _is_number(text: str) -> bool:
    try:
        float(text)
        return True
    except ValueError:
        return False


def write_report_xlsx(report: dict[str, Any], path: str | Path, lang: str) -> Path:
    import xlsxwriter

    out = Path(path)
    wb = xlsxwriter.Workbook(str(out), {"strings_to_formulas": False, "strings_to_urls": False})
    try:
        ws = wb.add_worksheet(t("rpt_sheet", lang)[:31])
        bold = wb.add_format({"bold": True, "bg_color": "#1E293B", "font_color": "#FFFFFF"})
        sec_fmt = wb.add_format({"bold": True})
        ws.write_row(0, 0, [t("rpt_section", lang), t("rpt_item", lang), t("rpt_value", lang)], bold)
        for i, (section, label, value) in enumerate(report_rows(report, lang), 1):
            ws.write_string(i, 0, section, sec_fmt)
            ws.write_string(i, 1, label)
            ws.write_string(i, 2, value)  # exact text, no float conversion of Decimal evidence
        ws.set_column(0, 0, 22)
        ws.set_column(1, 1, 38)
        ws.set_column(2, 2, 70)
        ws.autofilter(0, 0, i, 2)
        ws.freeze_panes(1, 0)
    finally:
        wb.close()
    return out

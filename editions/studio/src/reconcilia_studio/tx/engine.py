"""Transactional engine: SQLite WAL ledger, hash-chained audit trail, exclusive locks, K14/K16/K17/K24/K29/K30, and verified rollback."""
from __future__ import annotations

import datetime as dt
import getpass
import json
import os
import shutil
import socket
import sqlite3
import tempfile
import time
import uuid
from contextlib import contextmanager, nullcontext
from decimal import Decimal
from pathlib import Path
from typing import Any, BinaryIO, Callable, Iterator

from .capabilities import assess_update_capability, package_digest, verify_package
from .excel_writer import PreserveUpdateError, append_expected_output, write_generated_workbook
from .output_model import (
    ExpectedOutput,
    Mismatch,
    OutputPlan,
    OutputPlanError,
    VerificationResult,
    build_expected_output,
    build_output_plan,
    cell_python_value,
    expected_header_digest,
    group_key,
    read_sheet_cells,
    resolve_roles,
    verify_written_output,
)
from .working_data import apply_cell_corrections
from .locking import workbook_path, check_target, present, local_write_path, open_exclusive, validate_installation
from .. import CONTRACT_VERSION, __version__
from ..core.canonical import (
    cjson_r2,
    hash_records_r2,
    parse_decimal_strict,
    sha256_cjson,
    sha256_file,
    sha256_utf8,
)
from ..core.controls import (
    DEFAULT_POLICY,
    OVERRIDE_ELIGIBLE,
    _make_result,
    build_evaluation_bundle,
    compute_policy_hash,
    evaluate_controls,
)
from ..core.diagnostics import DiagnosticFinding, DiagnosticLogStore, finding_from_exception, sanitize_diagnostic_text
from ..core.filters import filter_table_rows
from ..core.readers import (
    IngestionError,
    build_dataset_schema,
    build_workbook_identity,
    classify_storage_path,
    df_to_headers_rows,
    discover_worksheets,
    inspect_ooxml_safety,
    read_dataset_bundle,
    read_dataset_df,
)

GENESIS_HASH = "0" * 64
_UNRESOLVED_STATES = (
    "UNCERTAIN_REQUIRES_RECOVERY", "STAGING_WRITTEN", "COMMITTING", "POST_WRITE_VERIFYING", "ROLLBACK_IN_PROGRESS",
)
_UNRESOLVED_SQL = ", ".join(f"'{s}'" for s in _UNRESOLVED_STATES)


def _by_source(amount_src: list[int], amount_tgt: list[int], sums_t: dict[int, Decimal]) -> dict[int, Decimal]:
    """Re-key target-column sums by the source role column they reconcile (explicit role resolution)."""
    return {s: sums_t.get(t, Decimal("0")) for s, t in zip(amount_src, amount_tgt)}


def _written_groups(
    verification: Any, out_plan: Any, start_row: int, n_rows: int, b_tgt: list[int],
    amount_src: list[int], amount_tgt: list[int],
) -> dict[str, dict[str, Any]] | None:
    """Per-group counts and exact sums from the independently read persisted cells (K13)."""
    if not b_tgt:
        return None
    b_col = b_tgt[0]
    groups: dict[str, dict[str, Any]] = {}
    for i in range(n_rows):
        row = verification.actual_cells.get(start_row + i, {})
        cell = row.get(b_col)
        g = group_key(cell_python_value(cell)) if cell is not None else ""
        ent = groups.setdefault(g, {"count": 0, "sums": {}})
        ent["count"] += 1
        for s_col, t_col in zip(amount_src, amount_tgt):
            a_cell = row.get(t_col)
            if a_cell is None:
                continue
            ok, dec = parse_decimal_strict(cell_python_value(a_cell))
            if ok and dec is not None:
                ent["sums"][str(s_col)] = str(Decimal(ent["sums"].get(str(s_col), "0")) + dec)
    return groups


class TransactionError(RuntimeError):
    """Raised on transaction gate failure, state violation, or integrity breach.

    Every subclass carries a stable machine-readable ``kind`` so that user interfaces classify errors
    structurally (never by substring matching on the message text).
    """

    kind = "technical"


class WarningAcknowledgementError(TransactionError):
    """Raised before any write when preflight warnings lack a valid explicit acknowledgement."""

    kind = "warning_review"


class TransactionCancelled(TransactionError):
    """Raised when the operator cancels before any target write; no data was changed."""

    kind = "cancelled"


class TargetLockError(TransactionError):
    """Raised when an exclusive target lock is held or cannot be acquired (K26)."""

    kind = "target_locked"


class ApprovalStaleError(TransactionError):
    """The prepared approval is consumed, expired, from an older version or the preflight is not current (K16)."""

    kind = "approval_stale"


class SourceChangedError(TransactionError):
    """The source content or mapping plan changed after approval (K14). Nothing was written."""

    kind = "source_changed"


class TargetChangedError(TransactionError):
    """The target workbook changed after approval or before rollback (K14/K29)."""

    kind = "target_changed"


class PreCommitBlockedError(TransactionError):
    """A fresh pre-commit gate under the lock blocked the write. Nothing was written."""

    kind = "precommit_blocked"

    def __init__(self, message: str, controls: list[str] | None = None) -> None:
        super().__init__(message)
        self.controls = list(controls or [])


class RecoveryEvidenceError(TransactionError):
    """Backup or recovery journal evidence is missing or does not verify (K29)."""

    kind = "recovery_evidence"


class VerificationFailedError(TransactionError):
    """Mandatory post-write verification (K07/K13/K24/K30) did not pass."""

    kind = "verification_failed"

    def __init__(self, message: str, controls: dict[str, str] | None = None, evidence: dict[str, Any] | None = None) -> None:
        super().__init__(message)
        self.controls = dict(controls or {})
        self.evidence = dict(evidence or {})


class TransferFailedError(TransactionError):
    """A write was attempted and then failed; ``outcome`` is the verified recovery state.

    ``cause_kind`` is the ``kind`` of the underlying failure (e.g. ``verification_failed``) and
    ``outcome`` is ``ROLLED_BACK_VERIFIED`` (target restored / new output removed and verified) or
    ``UNCERTAIN_REQUIRES_RECOVERY``.
    """

    kind = "transfer_failed"

    def __init__(self, message: str, *, transaction_id: str, outcome: str, cause_kind: str, stage: str) -> None:
        super().__init__(message)
        self.transaction_id = transaction_id
        self.outcome = outcome
        self.cause_kind = cause_kind
        self.stage = stage


def error_kind(exc: BaseException) -> str:
    """Stable classification of any exception raised by the engine or readers."""
    kind = getattr(exc, "kind", None)
    if isinstance(kind, str) and kind:
        return kind
    if isinstance(exc, OSError) and getattr(exc, "winerror", None) in (32, 33):
        return "target_locked"  # ERROR_SHARING_VIOLATION / ERROR_LOCK_VIOLATION (often a PermissionError)
    if isinstance(exc, ConnectionError) or getattr(exc, "winerror", None) in (53, 54, 59, 64, 67, 121, 1201, 1231, 2250):
        return "network_unavailable"
    if isinstance(exc, PermissionError):
        return "permission_denied"
    return "technical"


def _utc_now() -> str:
    return dt.datetime.now(dt.timezone.utc).strftime("%Y-%m-%dT%H:%M:%SZ")


def _compute_lock_path(target_path: Path) -> Path:
    return target_path.with_name(f".{target_path.name}.reconcilia-v1.lock")


TARGET_OVERRIDE_PREFIX = "target::"


def split_overrides(overrides: dict[str, str] | None) -> tuple[dict[str, str], dict[str, str]]:
    """Plain keys are source-column type choices; `target::<column>` keys apply to the target only."""
    src: dict[str, str] = {}
    tgt: dict[str, str] = {}
    for key, mode in (overrides or {}).items():
        if str(key).startswith(TARGET_OVERRIDE_PREFIX):
            tgt[str(key)[len(TARGET_OVERRIDE_PREFIX):]] = mode
        else:
            src[str(key)] = mode
    return src, tgt


def _target_fingerprint(path: Path) -> str:
    return sha256_file(path) if present(path) else sha256_utf8("NEW_TARGET")


def _restore_target(path: Path, backup: Path | None, previous: str, written: str) -> None:
    if _target_fingerprint(path) != written:
        raise TargetChangedError("K29: Target changed. Preserve the workbook and contact recovery support.")
    if previous == written:
        return
    check_target(path)
    if previous == sha256_utf8("NEW_TARGET"):
        path.unlink()
    else:
        if backup is None or not backup.is_file() or sha256_file(backup) != previous:
            raise RecoveryEvidenceError("K29: Verified backup is missing or changed. Contact recovery support.")
        with tempfile.NamedTemporaryFile(dir=path.parent, suffix=".reconcilia-undo", delete=False) as stream:
            staged = Path(stream.name)
            try:
                with backup.open("rb") as source:
                    shutil.copyfileobj(source, stream)
                stream.flush()
                os.fsync(stream.fileno())
            except BaseException:
                stream.close()
                staged.unlink(missing_ok=True)
                raise
        try:
            if sha256_file(staged) != previous or _target_fingerprint(path) != written:
                raise RecoveryEvidenceError("K29: Backup or target changed during restoration.")
            check_target(path)
            os.replace(staged, path)
        finally:
            staged.unlink(missing_ok=True)
    if _target_fingerprint(path) != previous:
        raise RecoveryEvidenceError("K29: Restored workbook fingerprint could not be verified.")


class ReconciliaTxEngine:
    """Offline transactional coordinator backed by local SQLite WAL and OS locks."""

    def __init__(self, workspace_dir: str | Path) -> None:
        self.workspace_dir = local_write_path(Path(workspace_dir))
        self.installation_id = validate_installation(self.workspace_dir)
        self.diagnostics = DiagnosticLogStore(self.workspace_dir)
        self._target_handles: dict[str, tuple[Path, BinaryIO]] = {}
        self._snapshot: dict[str, Any] | None = None
        self.workspace_dir.mkdir(parents=True, exist_ok=True)
        self.backups_dir = local_write_path(self.workspace_dir / "backups")
        self.staging_dir = local_write_path(self.workspace_dir / "staging")
        self.backups_dir.mkdir(parents=True, exist_ok=True)
        self.staging_dir.mkdir(parents=True, exist_ok=True)
        self.db_path = local_write_path(self.workspace_dir / "ledger.sqlite3")
        self._init_db()

    @contextmanager
    def _connect(self) -> Iterator[sqlite3.Connection]:
        validate_installation(self.workspace_dir)
        conn = sqlite3.connect(self.db_path, timeout=15.0)
        try:
            conn.execute("PRAGMA journal_mode=WAL;")
            conn.execute("PRAGMA synchronous=FULL;")
            yield conn
            conn.commit()
        except Exception:
            conn.rollback()
            raise
        finally:
            conn.close()

    def _init_db(self) -> None:
        with self._connect() as conn:
            conn.executescript(
                """
                CREATE TABLE IF NOT EXISTS transactions (
                    transaction_id TEXT PRIMARY KEY,
                    target_path TEXT NOT NULL,
                    state TEXT NOT NULL,
                    created_at_utc TEXT NOT NULL,
                    updated_at_utc TEXT NOT NULL,
                    payload_json TEXT NOT NULL
                );
                CREATE TABLE IF NOT EXISTS approval_manifests (
                    manifest_id TEXT PRIMARY KEY,
                    manifest_hash TEXT NOT NULL,
                    plan_hash TEXT NOT NULL,
                    source_content_hash TEXT NOT NULL,
                    created_at_utc TEXT NOT NULL,
                    expires_at_utc TEXT NOT NULL,
                    payload_json TEXT NOT NULL
                );
                CREATE TABLE IF NOT EXISTS recovery_journals (
                    journal_id TEXT PRIMARY KEY,
                    transaction_id TEXT NOT NULL,
                    state TEXT NOT NULL,
                    target_path TEXT NOT NULL,
                    backup_path TEXT,
                    updated_at_utc TEXT NOT NULL,
                    payload_json TEXT NOT NULL
                );
                CREATE TABLE IF NOT EXISTS audit_events (
                    seq INTEGER PRIMARY KEY AUTOINCREMENT,
                    event_id TEXT UNIQUE NOT NULL,
                    transaction_id TEXT,
                    event_type TEXT NOT NULL,
                    outcome TEXT NOT NULL,
                    timestamp_utc TEXT NOT NULL,
                    prev_event_hash TEXT NOT NULL,
                    event_hash TEXT NOT NULL,
                    payload_json TEXT NOT NULL
                );
                CREATE TABLE IF NOT EXISTS active_transfers (
                    transfer_id TEXT PRIMARY KEY,
                    transaction_id TEXT NOT NULL,
                    target_path TEXT NOT NULL,
                    target_sheet TEXT NOT NULL,
                    source_content_hash TEXT NOT NULL,
                    undone INTEGER NOT NULL DEFAULT 0,
                    panel_no INTEGER NOT NULL DEFAULT 1,
                    batch_no INTEGER NOT NULL DEFAULT 1,
                    rows_written INTEGER NOT NULL DEFAULT 0,
                    source_sum TEXT NOT NULL DEFAULT '0',
                    target_pre_sum TEXT NOT NULL DEFAULT '0',
                    target_post_sum TEXT NOT NULL DEFAULT '0',
                    accounting_period TEXT NOT NULL DEFAULT '',
                    dataset_kind TEXT NOT NULL DEFAULT '',
                    created_at_utc TEXT NOT NULL
                );
                """
            )

    def _append_audit_event(
        self,
        event_type: str,
        outcome: str,
        summary_message: str,
        *,
        transaction_id: str | None = None,
        control_statuses: dict[str, str] | None = None,
        metrics: dict[str, Any] | None = None,
        connection: sqlite3.Connection | None = None,
    ) -> dict[str, Any]:
        with (self._connect() if connection is None else nullcontext(connection)) as conn:
            if connection is None:
                conn.execute("BEGIN IMMEDIATE")
            row = conn.execute("SELECT event_hash FROM audit_events ORDER BY seq DESC LIMIT 1").fetchone()
            prev_hash = row[0] if row else GENESIS_HASH
            ts = _utc_now()
            body = {
                "contract_version": CONTRACT_VERSION,
                "event_id": str(uuid.uuid4()),
                "transaction_id": transaction_id,
                "actor": f"{getpass.getuser()}@{socket.gethostname()}",
                "timestamp_utc": ts,
                "edition": "studio",
                "engine_version": __version__,
                "event_type": event_type,
                "outcome": outcome,
                "control_statuses": control_statuses or {},
                "metrics": metrics or {},
                "summary_message": summary_message,
                "prev_event_hash": prev_hash,
            }
            ev_hash = sha256_cjson(body)
            event = {**body, "event_hash": ev_hash}
            conn.execute(
                """
                INSERT INTO audit_events(
                    event_id, transaction_id, event_type, outcome,
                    timestamp_utc, prev_event_hash, event_hash, payload_json
                ) VALUES (?, ?, ?, ?, ?, ?, ?, ?)
                """,
                (
                    event["event_id"],
                    transaction_id,
                    event_type,
                    outcome,
                    ts,
                    prev_hash,
                    ev_hash,
                    json.dumps(event, ensure_ascii=False, sort_keys=True),
                ),
            )
            return event

    def verify_audit_chain(self) -> tuple[bool, list[str], int]:
        """Re-compute every AuditEvent SHA-256 link from GENESIS_HASH to tip (K29)."""
        errors: list[str] = []
        with self._connect() as conn:
            rows = conn.execute(
                "SELECT seq, prev_event_hash, event_hash, payload_json FROM audit_events ORDER BY seq ASC"
            ).fetchall()

        expected_prev = GENESIS_HASH
        for seq, stored_prev, stored_hash, payload_json in rows:
            try:
                ev = json.loads(payload_json)
            except json.JSONDecodeError:
                errors.append(f"seq={seq}: corrupt JSON payload")
                continue
            if stored_prev != expected_prev or ev.get("prev_event_hash") != expected_prev:
                errors.append(f"seq={seq}: prev_event_hash mismatch")
            body = {k: v for k, v in ev.items() if k != "event_hash"}
            recomputed = sha256_cjson(body)
            if stored_hash != recomputed or ev.get("event_hash") != recomputed:
                errors.append(f"seq={seq}: event_hash tamper detected")
            expected_prev = stored_hash
        return (len(errors) == 0), errors, len(rows)

    def list_audit_events(self, limit: int = 200) -> list[dict[str, Any]]:
        with self._connect() as conn:
            rows = conn.execute(
                "SELECT payload_json FROM audit_events ORDER BY seq DESC LIMIT ?",
                (limit,),
            ).fetchall()
        return [json.loads(r[0]) for r in rows]

    def list_transactions(self) -> list[dict[str, Any]]:
        with self._connect() as conn:
            rows = conn.execute(
                "SELECT payload_json FROM transactions ORDER BY created_at_utc DESC"
            ).fetchall()
        return [json.loads(r[0]) for r in rows]

    def get_transaction(self, tx_id: str) -> dict[str, Any] | None:
        with self._connect() as conn:
            row = conn.execute(
                "SELECT payload_json FROM transactions WHERE transaction_id = ?",
                (tx_id,),
            ).fetchone()
        return json.loads(row[0]) if row else None

    def _save_transaction(self, tx: dict[str, Any], connection: sqlite3.Connection | None = None) -> None:
        with (self._connect() if connection is None else nullcontext(connection)) as conn:
            conn.execute(
                """
                INSERT INTO transactions(transaction_id, target_path, state, created_at_utc, updated_at_utc, payload_json)
                VALUES (?, ?, ?, ?, ?, ?)
                ON CONFLICT(transaction_id) DO UPDATE SET
                    state=excluded.state,
                    updated_at_utc=excluded.updated_at_utc,
                    payload_json=excluded.payload_json
                """,
                (
                    tx["transaction_id"],
                    tx.get("target_path", ""),
                    tx["state"],
                    tx["started_at_utc"],
                    tx["updated_at_utc"],
                    json.dumps(tx, ensure_ascii=False, sort_keys=True),
                ),
            )

    def acquire_lock(self, target_path: Path, ttl_minutes: int = 120) -> tuple[Path, str]:
        # K28 still validates the legacy policy field. Time never grants entry.
        _ = ttl_minutes
        try:
            validate_installation(self.workspace_dir)
            target = workbook_path(target_path)
            check_target(target)
            lock_path = workbook_path(_compute_lock_path(target))
            handle = open_exclusive(lock_path)
        except OSError as exc:
            if error_kind(exc) in ("permission_denied", "network_unavailable"):
                raise
            raise TargetLockError(f"K26: Target unavailable for an exclusive write. {exc}") from exc
        token = str(uuid.uuid4())
        self._target_handles[token] = (lock_path, handle)
        return lock_path, token

    def release_lock(self, lock_path: Path, token: str) -> None:
        ownership = self._target_handles.get(token)
        if ownership and ownership[0] == lock_path:
            _, handle = self._target_handles.pop(token)
            handle.close()

    def inspect_source(
        self,
        source_path: str | Path,
        sheet_name: str | None = None,
        *,
        column_overrides: dict[str, str] | None = None,
    ) -> dict[str, Any]:
        p = workbook_path(Path(source_path))
        try:
            before = sha256_file(p) if present(p) else None
            bundle = read_dataset_bundle(p, sheet_name, role="source", column_overrides=split_overrides(column_overrides)[0])
            ws_disc = discover_worksheets(p, role="source")
            if before and sha256_file(p) != before:
                raise SourceChangedError("K14: Source changed during inspection.")
            df = bundle.df
            chosen_sheet = bundle.sheet_name
            schema = build_dataset_schema(p, df, chosen_sheet, rows_override=bundle.rows)
            safety = inspect_ooxml_safety(p) if p.suffix.lower() in (".xlsx", ".xlsm") else None
        except IngestionError as exc:
            self.diagnostics.record_finding(exc.finding)
            raise
        except Exception as exc:
            self.diagnostics.record_exception(
                "workbook_reading",
                exc,
                role="source",
                workbook_name=p.name,
                worksheet_name=sheet_name,
            )
            raise

        for f in bundle.findings:
            self.diagnostics.record_finding(f)

        self._append_audit_event(
            "INSPECT",
            "SUCCESS",
            f"Inspected {p.name} ({chosen_sheet}): {df.height} rows x {df.width} cols",
            metrics={"row_count": df.height, "col_count": df.width},
        )
        return {
            "schema": schema,
            "ooxml_safety": (
                {
                    "safe_for_preserve_update": safety.safe_for_preserve_update,
                    "unsupported_features": safety.unsupported_features,
                    "security_blocks": safety.security_blocks,
                    "has_vba": safety.has_vba,
                    "sheets": safety.sheets,
                }
                if safety
                else None
            ),
            "preview_headers": list(bundle.headers),
            "preview_rows": [list(r) for r in bundle.rows[:50]],
            "diagnostics": [f.to_dict() for f in bundle.findings],
            "worksheets": [w.to_dict() for w in ws_disc.sheets],
            "workbook_meta": bundle.workbook_meta,
        }

    @staticmethod
    def _apply_blocking_diagnostics(eval_bundle: dict[str, Any], blocking: list[DiagnosticFinding]) -> dict[str, Any]:
        """Fold unresolved blocking ingestion diagnostics into K05 and rebuild every derived field atomically."""
        results = []
        for res in eval_bundle["results"]:
            if res["control_id"] != "K05":
                results.append(res)
                continue
            extra = [
                {
                    "code": f.category.upper(),
                    "message": f.technical_detail or f"Blocked by {f.category}",
                    "row_ref": f.row_indices[0] if f.row_indices and f.row_indices[0] >= 1 else None,
                    "col_ref": f.column_name,
                    "sample_value": None,
                }
                for f in blocking
            ]
            results.append(_make_result("K05", "BLOCK", list(res["findings"]) + extra, dict(res["metrics"]), None))
        rebuilt = build_evaluation_bundle(results, eval_bundle["phase"])
        rebuilt["evaluation_id"] = eval_bundle["evaluation_id"]
        rebuilt["evaluated_at_utc"] = eval_bundle["evaluated_at_utc"]
        return rebuilt

    @staticmethod
    def _preflight_summary(
        eval_bundle: dict[str, Any], warn_evidence: dict[str, str], rows_read: int, rows_eligible: int,
        target_rows: int, findings: list[DiagnosticFinding], result_hash: str, stage_times: dict[str, float],
    ) -> dict[str, Any]:
        by_id = {r["control_id"]: r for r in eval_bundle["results"]}
        summary = eval_bundle["summary"]
        return {
            "evaluation_id": eval_bundle["evaluation_id"],
            "preflight_result_hash": result_hash,
            "counts_by_status": dict(summary["counts_by_status"]),
            "weighted_coverage_pct": summary["weighted_coverage_pct"],
            "critical_controls_status": summary["critical_controls_status"],
            "release_eligibility": summary["release_eligibility"],
            "control_statuses": {cid: r["status"] for cid, r in by_id.items()},
            "warn_evidence": dict(warn_evidence),
            "warn_overridable": {cid: cid in OVERRIDE_ELIGIBLE for cid in warn_evidence},
            "currencies": list(by_id.get("K18", {}).get("metrics", {}).get("currencies", [])),
            "source_sums": dict(by_id.get("K07", {}).get("metrics", {}).get("source_sums", {})),
            "rows_read": rows_read,
            "rows_excluded_by_filters": rows_read - rows_eligible,
            "rows_eligible": rows_eligible,
            "target_rows_before": target_rows,
            "automatic_corrections": sorted({f.category for f in findings if f.auto_recovered}),
            "rows_planned": rows_eligible,
            "financial_reconciliation": by_id.get("K07", {}).get("metrics", {}).get("financial", "not_configured"),
            "stage_times": dict(stage_times),
        }

    @staticmethod
    def _actor() -> str:
        return f"{getpass.getuser()}@{socket.gethostname()}"

    def _validate_warning_acknowledgements(
        self, tx: dict[str, Any], manifest: dict[str, Any], provided: list[dict[str, str]] | None,
    ) -> list[dict[str, str]]:
        """Every preflight WARN must be explicitly acknowledged (catalog-eligible only, with a reason)."""
        if "warn_evidence" not in manifest:
            raise TransactionError("K16: This approval was prepared by an earlier version. Run a fresh preflight.")
        if manifest.get("approved_by"):
            raise TransactionError("K16: Approval was consumed. Run a fresh preflight.")
        required: dict[str, str] = dict(manifest.get("warn_evidence") or {})
        not_overridable = sorted(cid for cid in required if cid not in OVERRIDE_ELIGIBLE)
        if not_overridable:
            raise WarningAcknowledgementError(
                f"{', '.join(not_overridable)}: these warnings cannot be overridden. Resolve them and run a fresh preflight."
            )
        actor = self._actor()
        acks: list[dict[str, str]] = []
        seen: set[str] = set()
        for item in provided or []:
            cid = str(item.get("control_id", "")).strip().upper()
            reason = " ".join(str(item.get("justification") or "").split())
            if cid not in required:
                raise WarningAcknowledgementError(f"{cid or '?'}: there is no warning to acknowledge for this control.")
            if len(reason) < 3:
                raise WarningAcknowledgementError(f"{cid}: a reason of at least 3 characters is required.")
            if cid in seen:
                continue
            seen.add(cid)
            acks.append({"control_id": cid, "justification": reason[:500], "approved_by": actor, "evidence_hash": required[cid]})
        missing = sorted(set(required) - seen)
        if missing:
            raise WarningAcknowledgementError(f"Warning review required before transfer: {', '.join(missing)}.")
        return acks

    def _finalize_manifest(
        self, prepared: dict[str, Any], acks: list[dict[str, str]], ack_phrase: str | None,
    ) -> dict[str, Any]:
        now = _utc_now()
        body = {k: v for k, v in prepared.items() if k != "manifest_hash"}
        body.update(
            overridden_warnings=acks, approved_by=self._actor(), approval_timestamp_utc=now,
            operator_ack_phrase=ack_phrase,
        )
        final = {**body, "manifest_hash": sha256_cjson({k: v for k, v in body.items() if k != "manifest_id"})}
        with self._connect() as conn:
            conn.execute("BEGIN IMMEDIATE")
            cur = conn.execute(
                "UPDATE approval_manifests SET manifest_hash = ?, payload_json = ? WHERE manifest_id = ? AND manifest_hash = ?",
                (final["manifest_hash"], json.dumps(final, ensure_ascii=False, sort_keys=True),
                 prepared["manifest_id"], prepared["manifest_hash"]),
            )
            if cur.rowcount != 1:
                raise TransactionError("K16: Approval was consumed or changed. Run a fresh preflight.")
        return final

    @staticmethod
    def _build_transfer_report(
        tx: dict[str, Any], manifest: dict[str, Any], post_eval: dict[str, Any], *, filtered_rows_count: int,
        rows_read: int, verified_rows: int | None, target_pre_sums: dict[int, Decimal],
        target_post_sums: dict[int, Decimal], tolerance: str, stage_times: dict[str, float], source_snapshot_reused: bool,
    ) -> dict[str, Any]:
        """Persisted operator report: plan vs verified actuals, exact Decimal strings, no cross-currency totals."""
        plan = tx.get("plan") or {}
        pre = tx.get("preflight_summary") or {}
        roles = plan.get("control_roles") or {}
        names = {m["target_col_index"]: m.get("target_header_normalized") for m in plan.get("column_mappings", [])}
        src_names = {m["source_col_index"]: m.get("source_header_normalized") for m in plan.get("column_mappings", [])}
        currencies = list(pre.get("currencies") or [])
        currency = currencies[0] if len(currencies) == 1 else (
            None if roles.get("currency_col") else (plan.get("currency_policy") or {}).get("default_currency")
        )
        post_by_id = {r["control_id"]: r for r in post_eval["results"]}
        amounts = []
        for col in roles.get("amount_cols") or []:
            src_total = (pre.get("source_sums") or {}).get(str(col))
            before = target_pre_sums.get(col, Decimal("0"))
            after = target_post_sums.get(col)
            delta = (after - before) if after is not None else None
            amounts.append({
                "column": src_names.get(col) or names.get(col) or str(col),
                "currency": currency,
                "source_total": src_total,
                "target_before": str(before),
                "target_after": str(after) if after is not None else None,
                "target_delta": str(delta) if delta is not None else None,
                "difference": str(abs(delta - Decimal(src_total))) if (delta is not None and src_total is not None) else None,
            })
        return {
            "report_version": 1,
            "transaction_id": tx["transaction_id"],
            "outcome": tx["state"],
            "completed_at_utc": tx.get("updated_at_utc"),
            "source": {"file": Path(tx["source_path"]).name, "sheet": tx.get("source_sheet")},
            "target": {"file": Path(tx["target_path"]).name, "sheet": tx.get("target_sheet"), "mode": tx.get("studio_mode")},
            "set": tx.get("set_ref"),
            "filters": plan.get("filters") or [],
            "accounting_period": (plan.get("period_semantics") or {}).get("accounting_period"),
            "rows": {
                "read": rows_read,
                "excluded_by_filters": rows_read - filtered_rows_count,
                "eligible": filtered_rows_count,
                "planned": manifest.get("source_row_count"),
                "written": tx.get("written_rows"),
                "verified": verified_rows,
            },
            "amounts": amounts,
            "currencies_observed": currencies,
            "tolerance": tolerance,
            "preflight": {
                "counts_by_status": pre.get("counts_by_status"),
                "weighted_coverage_pct": pre.get("weighted_coverage_pct"),
                "release_eligibility": pre.get("release_eligibility"),
            },
            "post_write_checks": {
                cid: post_by_id[cid]["status"] for cid in ("K07", "K13", "K24", "K29", "K30") if cid in post_by_id
            },
            "approved_warnings": [
                {"control_id": a["control_id"], "justification": a["justification"]} for a in tx.get("approved_warnings") or []
            ],
            "automatic_corrections": pre.get("automatic_corrections") or [],
            "stage_times": {"preflight": pre.get("stage_times") or {}, "transfer": dict(stage_times)},
            "source_snapshot_reused": source_snapshot_reused,
            "persisted": {
                "target_sha256": tx.get("post_commit_hash"),
                "backup_available": bool(tx.get("backup_path")) or not tx.get("target_existed_before", True),
            },
        }

    def run_preflight(
        self,
        source_path: str | Path,
        target_path: str | Path,
        plan: dict[str, Any],
        *,
        source_sheet: str | None = None,
        target_sheet: str = "Ana",
        studio_mode: str = "generate",
        policy: dict[str, Any] | None = None,
        mandatory_target_cols: set[int] | None = None,
        overridden_warnings: list[dict[str, str]] | None = None,
        operator_ack_phrase: str | None = None,
        column_overrides: dict[str, str] | None = None,
        set_ref: dict[str, Any] | None = None,
    ) -> dict[str, Any]:
        src_p = workbook_path(Path(source_path))
        tgt_p = workbook_path(Path(target_path))
        if src_p == tgt_p or (present(tgt_p) and present(src_p) and src_p.samefile(tgt_p)):
            raise PreCommitBlockedError("K01: Choose different source and target files.", ["K01"])
        tx_id = str(uuid.uuid4())
        now_s = _utc_now()
        stage_t0 = time.perf_counter()
        stage_times: dict[str, float] = {}
        overrides = dict(column_overrides or {})
        src_ov, tgt_ov = split_overrides(overrides)
        diag_findings: list[DiagnosticFinding] = []

        try:
            # Identity is fingerprinted BEFORE reading: a later byte-identical fingerprint therefore proves
            # the parsed snapshot below still represents the file (never a timestamp-based assumption).
            src_file_sha = sha256_file(src_p) if src_p.is_file() else None
            src_bundle = read_dataset_bundle(src_p, source_sheet, role="source", column_overrides=src_ov)
        except IngestionError as exc:
            self.diagnostics.record_finding(exc.finding)
            raise
        except Exception as exc:
            self.diagnostics.record_exception(
                "preflight",
                exc,
                role="source",
                workbook_name=src_p.name,
                worksheet_name=source_sheet,
            )
            raise
        if src_file_sha and sha256_file(src_p) != src_file_sha:
            raise SourceChangedError("K14: Source changed during read. Repeat preflight.")
        src_df, chosen_src_sheet = src_bundle.df, src_bundle.sheet_name
        src_headers, raw_src_rows = src_bundle.headers, src_bundle.rows
        diag_findings.extend(src_bundle.findings)
        src_header_row = int(src_bundle.workbook_meta.get("header_row") or 1)

        prep = self._prepare_output(plan, studio_mode, src_headers, raw_src_rows, src_header_row)
        filtered_rows = prep["filtered_rows"]
        out_plan: OutputPlan | None = prep["out_plan"]
        roles_out = prep["roles"]
        stage_times["read_source_s"] = round(time.perf_counter() - stage_t0, 3)

        target_headers: list[str] = []
        tgt_rows: list[list[Any]] = []
        target_existing_rows = 0
        existing_keys: list[tuple[str, ...]] = []
        target_pre_sums: dict[int, Decimal] = {}
        storage_error = ""
        target_read_only = False
        unsupported_ooxml: list[str] = []
        target_pre_hash = _target_fingerprint(tgt_p)
        tgt_schema_cols: list[dict[str, Any]] = []

        key_cols = plan.get("control_roles", {}).get("key_cols", [])
        amount_cols = plan.get("control_roles", {}).get("amount_cols", [])
        # Roles are SOURCE column indices; on the target they are read from the column that receives them.
        key_tgt = [t for t in (roles_out.get("key_cols") or [])] if len(roles_out.get("key_cols") or []) == len(key_cols) else []
        amount_tgt = list(roles_out.get("amount_cols") or [])
        capability = None
        generate_target_exists = studio_mode == "generate" and tgt_p.exists()
        target_header_row = 1

        if tgt_p.exists() and not generate_target_exists:
            if tgt_p.suffix.lower() in (".xlsx", ".xlsm"):
                safety = inspect_ooxml_safety(tgt_p)
                unsupported_ooxml = safety.unsupported_features
                if studio_mode == "preserve_update" and out_plan is not None:
                    capability = assess_update_capability(tgt_p, target_sheet, out_plan.target_cols)
            target_read_only = not os.access(tgt_p, os.W_OK)
            try:
                tgt_bundle = read_dataset_bundle(
                    tgt_p,
                    target_sheet,
                    role="target",
                    column_overrides=tgt_ov,
                    strict_sheet=(studio_mode == "preserve_update"),
                )
            except IngestionError as exc:
                self.diagnostics.record_finding(exc.finding)
                raise
            except Exception as exc:
                self.diagnostics.record_exception(
                    "preflight",
                    exc,
                    role="target",
                    workbook_name=tgt_p.name,
                    worksheet_name=target_sheet,
                )
                raise
            if sha256_file(tgt_p) != target_pre_hash:
                raise TargetChangedError("K14: Target changed during read.")
            tgt_df, chosen_tgt_sheet = tgt_bundle.df, tgt_bundle.sheet_name
            target_headers, tgt_rows = tgt_bundle.headers, tgt_bundle.rows
            diag_findings.extend(tgt_bundle.findings)
            target_header_row = int(tgt_bundle.workbook_meta.get("header_row") or 1)
            target_existing_rows = len(tgt_rows)
            tgt_schema_cols = build_dataset_schema(tgt_p, tgt_df, chosen_tgt_sheet, rows_override=tgt_rows)["columns"]
            for row in tgt_rows:
                if key_tgt:
                    kt = tuple("" if (c - 1 >= len(row) or row[c - 1] is None) else str(row[c - 1]).strip() for c in key_tgt)
                    existing_keys.append(kt)
                for s_col, t_col in zip(amount_cols, amount_tgt):
                    v = row[t_col - 1] if (t_col - 1 < len(row)) else None
                    ok, dec = parse_decimal_strict(v)
                    if ok and dec is not None:
                        target_pre_sums[s_col] = target_pre_sums.get(s_col, Decimal("0")) + dec
        elif generate_target_exists:
            target_headers = [c.header for c in out_plan.columns] if out_plan else list(src_headers)
        else:
            # Target does not yet exist (Generate mode): derive expected headers from mappings + constants
            max_t_col = max(
                [m["target_col_index"] for m in plan.get("column_mappings", [])]
                + [c["target_col_index"] for c in plan.get("constant_assignments", [])]
                + [1]
            )
            target_headers = [f"COL_{i}" for i in range(1, max_t_col + 1)]
            for m in plan.get("column_mappings", []):
                s_idx = m["source_col_index"] - 1
                if 0 <= s_idx < len(src_headers):
                    target_headers[m["target_col_index"] - 1] = src_headers[s_idx]
            for c in plan.get("constant_assignments", []):
                target_headers[c["target_col_index"] - 1] = c.get("target_header", f"CONST_{c['target_col_index']}")

        with self._connect() as conn:
            uncertain = [
                r[0]
                for r in conn.execute(
                    """
                    SELECT transaction_id FROM transactions
                    WHERE target_path = ?
                      AND state IN (
                        'UNCERTAIN_REQUIRES_RECOVERY',
                        'STAGING_WRITTEN',
                        'COMMITTING',
                        'POST_WRITE_VERIFYING',
                        'ROLLBACK_IN_PROGRESS'
                      )
                    """,
                    (str(tgt_p),),
                ).fetchall()
            ]
            prior_hashes = [
                r[0]
                for r in conn.execute(
                    "SELECT source_content_hash FROM active_transfers WHERE target_path = ? AND undone = 0",
                    (str(tgt_p),),
                ).fetchall()
            ]
            same_period_snap = conn.execute(
                """
                SELECT 1 FROM active_transfers
                WHERE target_path = ? AND undone = 0 AND accounting_period = ?
                  AND dataset_kind IN ('case_reserve_snapshot', 'paid_cumulative', 'exposure_snapshot')
                LIMIT 1
                """,
                (str(tgt_p), plan.get("period_semantics", {}).get("accounting_period", "")),
            ).fetchone() is not None

        chain_ok, _, _ = self.verify_audit_chain()
        declared_types = {c["col_index"]: c["declared_type"] for c in tgt_schema_cols if c.get("declared_type")}
        eff_policy = {**DEFAULT_POLICY, **(policy or {})}

        try:
            check_target(tgt_p)
        except OSError as exc:
            storage_error = str(exc)
            target_read_only = True

        ctx = {
            "phase": "preflight",
            "edition": "studio",
            "studio_mode": studio_mode,
            "source_rows": filtered_rows,
            "source_headers": src_headers,
            "target_headers": target_headers,
            "mapping_plan": plan,
            "policy": eff_policy,
            "mandatory_target_cols": mandatory_target_cols or set(),
            "target_declared_types": declared_types,
            "prior_active_content_hashes": prior_hashes,
            "existing_target_keys": existing_keys,
            "target_existing_rows": target_existing_rows,
            "target_read_only": target_read_only,
            "storage_error": storage_error,
            "storage_class": classify_storage_path(tgt_p),
            "unsupported_ooxml_features": unsupported_ooxml,
            "unresolved_uncertain_tx_ids": uncertain,
            "prior_same_period_snapshot_active": same_period_snap,
            "audit_chain_corrupted": not chain_ok,
            "unapproved_suggestions": sum(1 for m in plan.get("column_mappings", []) if m.get("approval_state") == "suggested"),
            "source_row_numbers": prep["provenance"],
            "representation_issues": [vars(i) for i in prep["rep_issues"][:50]],
            "representation_issue_total": prep["rep_total"],
            "role_problems": [p for p in prep["role_problems"] if p.split(":")[0] in ("amount_cols", "breakdown_cols")],
            "output_plan_problem": prep["plan_problem"],
            "correction_problems": prep["correction_problems"],
            "generate_target_exists": generate_target_exists,
            "update_capability": capability.summary() if capability else None,
        }

        stage_times["read_target_s"] = round(time.perf_counter() - stage_t0 - stage_times["read_source_s"], 3)
        eval_t0 = time.perf_counter()
        eval_bundle = evaluate_controls(ctx)
        blocking_diags = [f for f in diag_findings if f.severity == "blocking" and not f.auto_recovered]
        if blocking_diags:
            eval_bundle = self._apply_blocking_diagnostics(eval_bundle, blocking_diags)
        stage_times["controls_s"] = round(time.perf_counter() - eval_t0, 3)

        crit = eval_bundle["summary"]["critical_controls_status"]
        warn_cnt = eval_bundle["summary"]["counts_by_status"]["WARN"]
        if crit != "ALL_PASS":
            tx_state = "PREFLIGHT_BLOCKED"
            outcome = "BLOCKED"
        elif warn_cnt > 0:
            tx_state = "PREFLIGHT_WARN"
            outcome = "WARN"
        else:
            tx_state = "PREFLIGHT_PASSED"
            outcome = "SUCCESS"

        for f in diag_findings:
            self.diagnostics.record_finding(f)

        # Compute ApprovalManifest when eligible (or no blocking failures)
        src_schema = build_dataset_schema(src_p, src_df, chosen_src_sheet, rows_override=raw_src_rows)
        k02 = next((r for r in eval_bundle["results"] if r["control_id"] == "K02"), None)
        src_content_hash = (k02 or {}).get("metrics", {}).get("source_content_hash")
        if not src_content_hash:  # K02 always records it; recompute only defensively
            mapped_src_idx = [m["source_col_index"] - 1 for m in plan.get("column_mappings", [])]
            src_content_hash = hash_records_r2([[r[i] if i < len(r) else None for i in mapped_src_idx] for r in filtered_rows])
        k_statuses = {r["control_id"]: r["status"] for r in eval_bundle["results"]}
        warn_evidence = {r["control_id"]: r["evidence_hash"] for r in eval_bundle["results"] if r["status"] == "WARN"}
        preflight_result_hash = sha256_cjson({r["control_id"]: [r["status"], r["evidence_hash"]] for r in eval_bundle["results"]})

        manifest: dict[str, Any] | None = None
        if crit == "ALL_PASS":
            # A *prepared* manifest: it binds the evidence but records no approver. The operator's
            # approval (and any warning acknowledgements) is added only when the transfer is authorized.
            created_dt = dt.datetime.now(dt.timezone.utc)
            expires_dt = created_dt + dt.timedelta(hours=12)
            m_body = {
                "contract_version": CONTRACT_VERSION,
                "manifest_id": str(uuid.uuid4()),
                "plan_hash": plan["plan_hash"],
                "source_content_hash": src_content_hash,
                "source_file_sha256": src_file_sha,
                "source_row_count": len(filtered_rows),
                "target_pre_hash": target_pre_hash,
                "policy_snapshot_hash": compute_policy_hash(eff_policy),
                "control_summary_hash": sha256_cjson(k_statuses),
                "preflight_result_hash": preflight_result_hash,
                "warn_evidence": warn_evidence,
                "expected_output_sha256": prep["expected"].fingerprint if prep["expected"] else None,
                "overridden_warnings": [],
                "prepared_at_utc": created_dt.strftime("%Y-%m-%dT%H:%M:%SZ"),
                "approved_by": None,
                "approval_timestamp_utc": None,
                "expires_at_utc": expires_dt.strftime("%Y-%m-%dT%H:%M:%SZ"),
                "operator_ack_phrase": None,
            }
            m_hash = sha256_cjson({k: v for k, v in m_body.items() if k != "manifest_id"})
            manifest = {**m_body, "manifest_hash": m_hash}
            with self._connect() as conn:
                conn.execute(
                    """
                    INSERT INTO approval_manifests(
                        manifest_id, manifest_hash, plan_hash, source_content_hash,
                        created_at_utc, expires_at_utc, payload_json
                    ) VALUES (?, ?, ?, ?, ?, ?, ?)
                    """,
                    (
                        manifest["manifest_id"],
                        m_hash,
                        manifest["plan_hash"],
                        manifest["source_content_hash"],
                        manifest["prepared_at_utc"],
                        manifest["expires_at_utc"],
                        json.dumps(manifest, ensure_ascii=False, sort_keys=True),
                    ),
                )

        tx_record = {
            "contract_version": CONTRACT_VERSION,
            "transaction_id": tx_id,
            "state": tx_state,
            "edition": "studio",
            "source_path": str(src_p),
            "source_sheet": chosen_src_sheet,
            "target_path": str(tgt_p),
            "target_sheet": target_sheet,
            "studio_mode": studio_mode,
            "plan": plan,
            "policy": eff_policy,
            "column_overrides": overrides,
            "manifest_id": manifest["manifest_id"] if manifest else None,
            "manifest_hash": manifest["manifest_hash"] if manifest else None,
            "source_workbook_id": src_schema["workbook_identity"]["workbook_guid"],
            "target_workbook_id": None,
            "started_at_utc": now_s,
            "updated_at_utc": now_s,
            "error_code": None,
            "error_message": None,
            "written_rows": 0,
            "written_start_row": None,
            "source_file_sha256": src_file_sha,
            "set_ref": set_ref,
            "target_header_row": target_header_row,
            "expected_output_sha256": prep["expected"].fingerprint if prep["expected"] else None,
            "corrections_applied": prep["corrections_applied"],
            "capability": capability.summary() if capability else None,
            "preflight_summary": self._preflight_summary(
                eval_bundle, warn_evidence, len(raw_src_rows), len(filtered_rows), target_existing_rows,
                diag_findings, preflight_result_hash, stage_times,
            ),
        }
        self._save_transaction(tx_record)
        # Single-entry, in-process snapshot: lets the authorized transfer reuse this parse when (and only
        # when) the source/target SHA-256 fingerprints re-verified under the exclusive lock are identical.
        self._snapshot = {
            "transaction_id": tx_id,
            "source_key": (str(src_p), chosen_src_sheet, cjson_r2(src_ov), src_file_sha),
            "source_headers": src_headers,
            "source_rows": raw_src_rows,
            "source_header_row": src_header_row,
            "prep": prep,
            "plan_hash": plan.get("plan_hash"),
            "target_key": (str(tgt_p), target_sheet, cjson_r2(tgt_ov), target_pre_hash) if tgt_p.exists() else None,
            "target_headers": target_headers,
            "target_rows": tgt_rows,
        }
        self._append_audit_event(
            "PREFLIGHT",
            outcome,
            f"Preflight {tx_state} on {src_p.name} -> {tgt_p.name} ({len(filtered_rows)} rows)",
            transaction_id=tx_id,
            control_statuses=k_statuses,
            metrics={"row_count": len(filtered_rows)},
        )

        return {
            "transaction": tx_record,
            "evaluation": eval_bundle,
            "manifest": manifest,
            "filtered_row_count": len(filtered_rows),
            "target_pre_sums": {str(k): str(v) for k, v in target_pre_sums.items()},
            "diagnostics": [f.to_dict() for f in diag_findings],
        }

    def _prepare_output(
        self, plan: dict[str, Any], studio_mode: str, src_headers: list[str], raw_rows: list[list[Any]],
        header_row: int,
    ) -> dict[str, Any]:
        """Apply working-data corrections and filters, then plan every output cell (shared by preflight and transfer)."""
        corrected, corr_problems, corr_applied = apply_cell_corrections(raw_rows, header_row, plan.get("cell_corrections") or [])
        filter_dict = {
            f.get("column_name_or_index", ""): f.get("expression", "")
            for f in plan.get("filters", [])
            if f.get("expression")
        }
        filtered_rows, kept = filter_table_rows(src_headers, corrected, filter_dict)
        provenance = [header_row + k for k in kept]
        out_plan: OutputPlan | None = None
        plan_problem: str | None = None
        try:
            out_plan = build_output_plan(plan, studio_mode, src_headers)
        except OutputPlanError as exc:
            plan_problem = str(exc)
        expected = None
        rep_issues: list[Any] = []
        rep_total = 0
        roles_resolved: dict[str, Any] = {}
        role_problems: list[str] = []
        if out_plan is not None:
            mapped_idx = [c.source_col - 1 for c in out_plan.columns if c.origin == "mapped"]
            consts = [c.constant_value for c in out_plan.columns if c.origin == "constant"]
            write_rows = [[r[i] if 0 <= i < len(r) else None for i in mapped_idx] + consts for r in filtered_rows]
            expected, rep_issues, rep_total = build_expected_output(out_plan, write_rows, provenance)
            roles_resolved, role_problems = resolve_roles(plan, out_plan)
        return {
            "filtered_rows": filtered_rows, "provenance": provenance, "out_plan": out_plan, "plan_problem": plan_problem,
            "expected": expected, "rep_issues": rep_issues, "rep_total": rep_total, "roles": roles_resolved,
            "role_problems": role_problems, "corrections_applied": corr_applied, "correction_problems": corr_problems,
        }

    def execute_transfer(
        self,
        transaction_id: str,
        *,
        overridden_warnings: list[dict[str, str]] | None = None,
        operator_ack_phrase: str | None = None,
        policy_override: dict[str, Any] | None = None,
        fault_injector: Callable[[str], None] | None = None,
        cancel_check: Callable[[], bool] | None = None,
    ) -> dict[str, Any]:
        """Execute a manifest-bound transfer: lock, backup, write the approved expected output, verify every
        written cell independently (K24) plus counts/amounts (K07/K13) and persistence (K30), else roll back."""
        tx = self.get_transaction(transaction_id)
        if not tx:
            raise TransactionError(f"Unknown transaction_id: {transaction_id}")
        if tx["state"] == "PREFLIGHT_BLOCKED":
            raise PreCommitBlockedError("Cannot commit PREFLIGHT_BLOCKED transaction (K16).", ["K16"])
        if tx["state"] not in {"PREFLIGHT_PASSED", "PREFLIGHT_WARN"}:
            raise ApprovalStaleError("K16: Run a fresh preflight before transferring again.")
        manifest_id = tx.get("manifest_id")
        if not manifest_id:
            raise ApprovalStaleError("ApprovalManifest missing for transaction (K16).")

        with self._connect() as conn:
            mrow = conn.execute(
                "SELECT payload_json FROM approval_manifests WHERE manifest_id = ?",
                (manifest_id,),
            ).fetchone()
        if not mrow:
            raise ApprovalStaleError("Stored ApprovalManifest record not found (K16).")
        manifest = json.loads(mrow[0])
        expires = manifest.get("expires_at_utc")
        if expires and expires < _utc_now():
            raise ApprovalStaleError("K16: The prepared approval expired. Run a fresh preflight.")
        acknowledgements = self._validate_warning_acknowledgements(tx, manifest, overridden_warnings)
        stage_t0 = time.perf_counter()
        stage_times: dict[str, float] = {}

        tgt_p = workbook_path(Path(tx["target_path"]))
        src_p = workbook_path(Path(tx["source_path"]))
        plan = tx["plan"]
        studio_mode = tx.get("studio_mode", "generate")
        target_sheet = tx.get("target_sheet", "Ana")
        column_overrides = dict(tx.get("column_overrides") or {})
        src_ov, tgt_ov = split_overrides(column_overrides)
        eff_policy = {**DEFAULT_POLICY, **tx.get("policy", {}), **(policy_override or {})}
        stage = "pre_write"

        def set_state(new_state: str, err_code: str | None = None, err_msg: str | None = None) -> None:
            tx["state"] = new_state
            tx["updated_at_utc"] = _utc_now()
            tx["error_code"] = err_code
            tx["error_message"] = err_msg
            self._save_transaction(tx)

        lock_path, lock_token = self.acquire_lock(tgt_p, ttl_minutes=int(eff_policy["KILIT_DAKIKA"]))
        backup_path: Path | None = None
        written_file_hash: str | None = None
        rec_meta: dict[str, Any] | None = None
        journal_id: str | None = None
        verification: VerificationResult | None = None
        target_existed_before = False
        staged_path: Path | None = None

        try:
            target_pre_hash = _target_fingerprint(tgt_p)
            target_existed_before = target_pre_hash != sha256_utf8("NEW_TARGET")
            current = self.get_transaction(transaction_id)
            if not current or current["state"] != tx["state"]:
                raise ApprovalStaleError("K16: Approval was consumed. Run a fresh preflight.")
            # The actual operator authorization: bind approver, time, phrase and warning acknowledgements
            # into a re-hashed manifest, persisted (single use) before anything touches the target.
            manifest = self._finalize_manifest(manifest, acknowledgements, operator_ack_phrase)
            tx["manifest_hash"] = manifest["manifest_hash"]
            tx["approved_warnings"] = acknowledgements
            self._append_audit_event(
                "APPROVAL", "SUCCESS",
                f"Operator approved manifest {manifest['manifest_hash'][:16]}"
                + (f" with {len(acknowledgements)} acknowledged warning(s)" if acknowledgements else ""),
                transaction_id=transaction_id,
                control_statuses={a["control_id"]: "WARN" for a in acknowledgements},
                metrics={"approved_warnings": acknowledgements, "preflight_result_hash": manifest.get("preflight_result_hash")},
            )
            set_state("LOCK_ACQUIRED")
            self._append_audit_event("LOCK_ACQUIRED", "SUCCESS", f"Acquired exclusive lock {lock_token}", transaction_id=transaction_id)

            if cancel_check and cancel_check():
                raise TransactionCancelled("Transaction cancelled before target backup/write; no data changed.")

            with self._connect() as conn:
                unresolved = [
                    r[0]
                    for r in conn.execute(
                        f"SELECT transaction_id FROM transactions WHERE target_path = ? AND transaction_id != ? AND state IN ({_UNRESOLVED_SQL})",
                        (str(tgt_p), transaction_id),
                    ).fetchall()
                ]
            if unresolved:
                raise PreCommitBlockedError(f"K16 blocked commit: unresolved transactions {unresolved}", ["K16"])

            backup_sha = None
            if target_pre_hash != manifest.get("target_pre_hash"):
                raise TargetChangedError("K14 TOCTOU blocked: target workbook changed after preflight approval.")
            if studio_mode == "generate" and target_existed_before:
                raise PreCommitBlockedError("Generate mode never overwrites an existing file; choose a new output file.", ["K01"])
            if target_existed_before:
                backup_path = self.backups_dir / f"{tx['transaction_id']}_{tgt_p.name}"
                shutil.copy2(tgt_p, backup_path)
                backup_sha = sha256_file(backup_path)
                if backup_sha != target_pre_hash:
                    raise RecoveryEvidenceError("Backup SHA-256 verification failed.")
            set_state("BACKUP_VERIFIED")
            self._append_audit_event(
                "BACKUP_CREATED", "SUCCESS", f"Backup verified ({backup_sha[:16] if backup_sha else 'new_file'})",
                transaction_id=transaction_id,
            )
            stage_times["lock_backup_s"] = round(time.perf_counter() - stage_t0, 3)

            # Fresh source identity under the lock (K14). A byte-identical SHA-256 lets us reuse the parsed
            # preflight snapshot; any difference forces a full re-read and content re-verification.
            src_now_sha = sha256_file(src_p) if src_p.is_file() else None
            snap = self._snapshot if (self._snapshot or {}).get("transaction_id") == transaction_id else None
            if src_now_sha != tx.get("source_file_sha256"):
                raise SourceChangedError("K14: Source changed since approval. Repeat preflight.")
            s_key = (str(src_p), tx.get("source_sheet"), cjson_r2(src_ov), src_now_sha)
            source_snapshot_reused = bool(
                snap is not None and src_now_sha is not None and src_now_sha == tx.get("source_file_sha256")
                and snap.get("source_key") == s_key
            )
            if source_snapshot_reused:
                src_headers, raw_rows = snap["source_headers"], snap["source_rows"]
                src_header_row = int(snap.get("source_header_row") or 1)
            else:
                src_bundle = read_dataset_bundle(src_p, tx.get("source_sheet"), role="source", column_overrides=src_ov)
                src_headers, raw_rows = src_bundle.headers, src_bundle.rows
                src_header_row = int(src_bundle.workbook_meta.get("header_row") or 1)
            self._snapshot = None  # single use: an approval consumes its snapshot
            if source_snapshot_reused and snap.get("prep") is not None and snap.get("plan_hash") == plan.get("plan_hash"):
                # Byte-identical source (SHA-256 under the lock) + identical plan: the planned output is the same
                # immutable object computed at preflight; its fingerprint is still re-checked against the manifest.
                prep = snap["prep"]
                prep["expected"].compute_fingerprint()
            else:
                prep = self._prepare_output(plan, studio_mode, src_headers, raw_rows, src_header_row)
            filtered_rows = prep["filtered_rows"]
            expected: ExpectedOutput | None = prep["expected"]
            if expected is None or prep["plan_problem"]:
                raise PreCommitBlockedError(f"K01: {prep['plan_problem'] or 'output plan unavailable'}", ["K01"])
            if prep["rep_total"] or prep["correction_problems"]:
                raise PreCommitBlockedError("K05: values cannot be written without changing them; run preflight again.", ["K05"])
            if manifest.get("expected_output_sha256") and manifest["expected_output_sha256"] != expected.fingerprint:
                raise SourceChangedError("K14: the expected output changed after approval (source or plan changed).")
            out_plan: OutputPlan = prep["out_plan"]
            roles_out = prep["roles"]
            amount_src = list((plan.get("control_roles") or {}).get("amount_cols") or [])
            amount_tgt = list(roles_out.get("amount_cols") or [])
            mappings = plan.get("column_mappings", [])
            if source_snapshot_reused and prep is snap.get("prep"):
                content_hash = manifest["source_content_hash"]  # computed by K02 over these exact rows at preflight
            else:
                content_hash = hash_records_r2(
                    [[r[m["source_col_index"] - 1] if m["source_col_index"] - 1 < len(r) else None for m in mappings] for r in filtered_rows]
                )

            capability = None
            if studio_mode == "preserve_update" and target_existed_before:
                capability = assess_update_capability(tgt_p, target_sheet, out_plan.target_cols)

            target_headers = list(snap.get("target_headers") or []) if snap else []
            if studio_mode == "generate":
                target_headers = [c.header for c in out_plan.columns]
            chain_ok, _, _ = self.verify_audit_chain()
            with self._connect() as conn:
                prior_hashes = [
                    r[0] for r in conn.execute(
                        "SELECT source_content_hash FROM active_transfers WHERE target_path = ? AND undone = 0",
                        (str(tgt_p),),
                    ).fetchall()
                ]
            pre_ctx = {
                "phase": "pre_commit",
                "scope_to_phase": True,
                "precomputed_source_content_hash": content_hash,
                "edition": "studio",
                "studio_mode": studio_mode,
                "source_rows": filtered_rows,
                "source_headers": src_headers,
                "target_headers": target_headers or src_headers,
                "mapping_plan": plan,
                "policy": eff_policy,
                "approval_manifest": manifest,
                "lock_acquired": True,
                "storage_class": classify_storage_path(tgt_p),
                "target_read_only": bool(target_existed_before and not os.access(tgt_p, os.W_OK)),
                "target_existing_rows": int(tx.get("preflight_summary", {}).get("target_rows_before") or 0),
                "prior_active_content_hashes": prior_hashes,
                "unresolved_uncertain_tx_ids": unresolved,
                "unapproved_suggestions": sum(1 for m in mappings if m.get("approval_state") == "suggested"),
                "audit_chain_corrupted": not chain_ok,
                "update_capability": capability.summary() if capability else None,
            }
            pre_eval = evaluate_controls(pre_ctx)
            stage_times["pre_commit_checks_s"] = round(time.perf_counter() - stage_t0 - stage_times["lock_backup_s"], 3)
            if pre_eval["summary"]["critical_controls_status"] != "ALL_PASS":
                blocking = [r["control_id"] for r in pre_eval["results"] if r["status"] in ("BLOCK", "ERROR")]
                if "K14" in blocking:
                    raise SourceChangedError(f"K14: source content or mapping plan changed after approval ({blocking}).")
                raise PreCommitBlockedError(f"Pre-commit gate blocked by {blocking}", blocking)

            # Untouched-content evidence of the existing target (independent raw read, before any write).
            untouched_before: str | None = None
            pre_max_row = 0
            target_header_row = int(tx.get("target_header_row") or 1)
            target_pre_sums_t: dict[int, Decimal] = {c: Decimal("0") for c in amount_tgt}
            pkg_before: dict[str, tuple[int, int]] | None = None
            if target_existed_before:
                # One independent pass: untouched-region digest, last row and exact pre-write amount totals.
                pre_scan = read_sheet_cells(tgt_p, target_sheet, 10**9, 10**9, sum_cols=amount_tgt,
                                            sum_from_row=target_header_row + 1)
                untouched_before, pre_max_row = pre_scan.rows_digest_before, pre_scan.max_row
                target_pre_sums_t = {c: pre_scan.sums_before.get(c, Decimal("0")) for c in amount_tgt}
                pkg_before = package_digest(tgt_p)
            target_pre_sums = _by_source(amount_src, amount_tgt, target_pre_sums_t)

            # Durable staging record: plan identity only (no cell values are retained on disk for debugging).
            staged_path = self.staging_dir / f"{tx['transaction_id']}.json"
            staged_path.write_text(json.dumps({
                "expected_output_sha256": expected.fingerprint, "rows": len(expected.rows),
                "target_cols": out_plan.target_cols,
            }), encoding="utf-8")
            staged_sha = sha256_file(staged_path)

            journal_id = str(uuid.uuid4())
            rec_meta = {
                "contract_version": CONTRACT_VERSION,
                "journal_id": journal_id,
                "transaction_id": tx["transaction_id"],
                "manifest_hash": manifest["manifest_hash"],
                "state": "STAGING_WRITTEN",
                "storage_class": classify_storage_path(tgt_p),
                "target_identity": build_workbook_identity(tgt_p, target_sheet, 1, target_headers)
                if target_existed_before
                else {
                    "contract_version": CONTRACT_VERSION,
                    "workbook_guid": str(uuid.uuid4()),
                    "canonical_path": str(tgt_p),
                    "display_name": tgt_p.name,
                    "storage_class": classify_storage_path(tgt_p),
                    "file_size_bytes": None,
                    "mtime_utc": None,
                    "file_sha256": None,
                    "is_saved": False,
                    "is_read_only": False,
                    "sheet_name": target_sheet,
                    "sheet_index": 1,
                    "header_row_index": 1,
                    "header_canonical_hash": sha256_cjson(target_headers),
                },
                "target_pre_hash": target_pre_hash,
                "backup_path": str(backup_path) if backup_path else None,
                "backup_sha256": backup_sha,
                "staged_path": str(staged_path),
                "staged_sha256": staged_sha,
                "lock_token": lock_token,
                "written_range": None,
                "written_content_hash": None,
                "created_at_utc": _utc_now(),
                "updated_at_utc": _utc_now(),
                "recovery_actions": [],
            }
            with self._connect() as conn:
                conn.execute(
                    """
                    INSERT INTO recovery_journals(journal_id, transaction_id, state, target_path, backup_path, updated_at_utc, payload_json)
                    VALUES (?, ?, ?, ?, ?, ?, ?)
                    """,
                    (journal_id, tx["transaction_id"], "STAGING_WRITTEN", str(tgt_p), str(backup_path) if backup_path else None, _utc_now(), json.dumps(rec_meta)),
                )
            set_state("STAGING_WRITTEN")

            set_state("COMMITTING")
            stage = "write"
            if fault_injector:
                fault_injector("before_write")
            if _target_fingerprint(tgt_p) != target_pre_hash:
                raise TargetChangedError("K14 TOCTOU blocked: target workbook changed before write.")

            def publish(staged: Path, destination: Path) -> None:
                nonlocal written_file_hash
                import zipfile
                with zipfile.ZipFile(staged) as package:
                    if package.testzip() is not None:
                        raise OSError("Invalid staged workbook.")
                intended = sha256_file(staged)
                rec_meta["written_content_hash"] = intended
                with self._connect() as conn:
                    conn.execute("UPDATE recovery_journals SET payload_json = ? WHERE journal_id = ?",
                                 (json.dumps(rec_meta), journal_id))
                if sha256_file(src_p) != src_now_sha:
                    raise SourceChangedError("K14: Source changed while staging.")
                if _target_fingerprint(destination) != target_pre_hash:
                    raise TargetChangedError("K14: Target changed while staging.")
                check_target(destination)
                os.fstat(self._target_handles[lock_token][1].fileno())
                written_file_hash = intended
                if not target_existed_before and os.name == "nt":
                    os.rename(staged, destination)
                else:
                    os.replace(staged, destination)
                if sha256_file(destination) != intended:
                    raise TargetChangedError("K29: Persisted workbook differs from staged output.")

            if studio_mode == "generate":
                export_res = write_generated_workbook(
                    tgt_p, target_sheet, [c.header for c in out_plan.columns], expected, publish=publish, amount_target_cols=amount_tgt,
                )
                write_sheet = export_res.sheet_name
            elif studio_mode == "preserve_update":
                assert capability is not None
                export_res = append_expected_output(
                    tgt_p, target_sheet, expected, publish=publish, amount_target_cols=amount_tgt,
                    table_patches={**capability.patches_for(len(expected.rows), tgt_p),
                                   **capability.workbook_patch(len(expected.rows), tgt_p)},
                    sheet_replacements=capability.sheet_replacements(len(expected.rows)),
                )
                write_sheet = target_sheet
            else:
                raise PreCommitBlockedError(f"Unsupported studio_mode: {studio_mode!r}", ["K01"])

            if written_file_hash is None:
                raise OSError("No verified staging identity.")
            stage_times["write_s"] = round(time.perf_counter() - stage_t0 - sum(stage_times.values()), 3)
            rec_meta["written_content_hash"] = written_file_hash
            rec_meta["written_range"] = f"rows {export_res.start_row}..{export_res.start_row + export_res.written_rows - 1}"
            with self._connect() as conn:
                conn.execute("UPDATE recovery_journals SET payload_json = ? WHERE journal_id = ?", (json.dumps(rec_meta), journal_id))

            if cancel_check and cancel_check():
                raise TransactionCancelled("Transaction cancelled after write; rolling back cleanly.")
            if fault_injector:
                fault_injector("after_write_before_verify")

            set_state("POST_WRITE_VERIFYING")
            stage = "verify"
            if studio_mode == "generate":
                untouched_before = expected_header_digest([c.header for c in out_plan.columns])
            verification = verify_written_output(
                expected, tgt_p, write_sheet, export_res.start_row, untouched_digest_before=untouched_before,
            )
            if pkg_before is not None:
                changed_members = verify_package(pkg_before, tgt_p, export_res.changed_members)
                if changed_members:
                    verification.untouched_ok = False
                    verification.mismatch_count += len(changed_members)
                    for name in changed_members[:10]:
                        verification.mismatches.append(Mismatch("K24_PACKAGE_MEMBER_CHANGED", None, None, Path(name).name,
                                                                None, None, None, "workbook_part_changed"))
            end_row = export_res.start_row + len(expected.rows) - 1
            # Post totals from the persisted file: the pre-existing region is proven unchanged by its digest,
            # so post = measured pre totals + exact sums of the independently read written cells.
            target_post_sums_t: dict[int, Decimal] = {c: target_pre_sums_t.get(c, Decimal("0")) for c in amount_tgt}
            for r in range(export_res.start_row, end_row + 1):
                row_cells = verification.actual_cells.get(r, {})
                for c in amount_tgt:
                    cell = row_cells.get(c)
                    if cell is not None:
                        ok, dec = parse_decimal_strict(cell_python_value(cell))
                        if ok and dec is not None:
                            target_post_sums_t[c] += dec
            target_post_sums = _by_source(amount_src, amount_tgt, target_post_sums_t)

            b_src = list((plan.get("control_roles") or {}).get("breakdown_cols") or [])
            written_groups: dict[str, dict[str, Any]] | None = None
            if b_src and amount_src:
                written_groups = _written_groups(verification, out_plan, export_res.start_row, len(expected.rows),
                                                 roles_out.get("breakdown_cols") or [], amount_src, amount_tgt)

            post_ctx = {
                "phase": "post_commit",
                "scope_to_phase": True,
                "precomputed_source_content_hash": content_hash,
                "edition": "studio",
                "studio_mode": studio_mode,
                "source_rows": filtered_rows,
                "source_headers": src_headers,
                "target_headers": target_headers or src_headers,
                "mapping_plan": plan,
                "policy": eff_policy,
                "written_row_count": verification.rows_found if verification.extra_rows == 0 else verification.rows_found + verification.extra_rows,
                "target_pre_sums": target_pre_sums,
                "target_post_sums": target_post_sums,
                "k24_verification": {**verification.summary(), "mismatches": [m.to_dict() for m in verification.mismatches]},
                "target_written_group_sums": written_groups,
                "target_dirty": False,
                "target_persisted_verified": bool(tgt_p.is_file() and verification.executed),
                "audit_persisted_verified": True,
                "lock_acquired": True,
                "storage_class": classify_storage_path(tgt_p),
            }
            post_eval = evaluate_controls(post_ctx)
            critical_post = {r["control_id"]: r["status"] for r in post_eval["results"] if r["control_id"] in ("K07", "K13", "K24", "K30")}
            if any(st in ("BLOCK", "ERROR") for st in critical_post.values()):
                raise VerificationFailedError(
                    f"Post-commit read-back verification failed: {critical_post}", critical_post,
                    {"mismatches": verification.mismatches, "mismatch_count": verification.mismatch_count,
                     "post_findings": [f for r in post_eval["results"] if r["status"] in ("BLOCK", "ERROR") for f in r["findings"]][:20]},
                )

            if fault_injector:
                fault_injector("before_final_commit_record")

            os.fstat(self._target_handles[lock_token][1].fileno())
            post_file_hash = sha256_file(tgt_p)
            if post_file_hash != written_file_hash:
                raise TargetChangedError("K30: Target changed during post-write verification.")
            stage_times["post_write_verify_s"] = round(time.perf_counter() - stage_t0 - sum(stage_times.values()), 3)
            rec_meta["state"] = "COMMITTED_VERIFIED"
            rec_meta["written_content_hash"] = post_file_hash
            rec_meta["updated_at_utc"] = _utc_now()
            reconciliation = {
                "pre_totals": {str(col): str(value) for col, value in target_pre_sums.items()},
                "post_totals": {str(col): str(value) for col, value in target_post_sums.items()},
            }
            tx.update(
                state="COMMITTED_VERIFIED", updated_at_utc=_utc_now(), error_code=None, error_message=None,
                written_rows=export_res.written_rows, written_start_row=export_res.start_row,
                post_commit_hash=post_file_hash, target_pre_hash=target_pre_hash,
                backup_path=str(backup_path) if backup_path else None, target_existed_before=target_existed_before,
                reconciliation=reconciliation, verification=verification.summary(),
                capability=capability.summary() if capability else None,
            )
            tx["report"] = self._build_transfer_report(
                tx, manifest, post_eval, filtered_rows_count=len(filtered_rows), rows_read=len(raw_rows),
                verified_rows=verification.rows_found if critical_post.get("K24") == "PASS" else None,
                target_pre_sums=target_pre_sums, target_post_sums=target_post_sums, tolerance=str(eff_policy["K7_TOLERANS"]),
                stage_times=stage_times, source_snapshot_reused=source_snapshot_reused,
            )
            with self._connect() as conn:
                conn.execute("BEGIN IMMEDIATE")
                conn.execute(
                    "UPDATE recovery_journals SET state = ?, updated_at_utc = ?, payload_json = ? WHERE journal_id = ?",
                    ("COMMITTED_VERIFIED", _utc_now(), json.dumps(rec_meta), journal_id),
                )
                first_amt_col = amount_src[0] if amount_src else None
                src_sum_str = str((tx.get("preflight_summary") or {}).get("source_sums", {}).get(str(first_amt_col), "0")) if first_amt_col else "0"
                conn.execute(
                    """
                    INSERT INTO active_transfers(
                        transfer_id, transaction_id, target_path, target_sheet,
                        source_content_hash, undone, rows_written, source_sum,
                        target_pre_sum, target_post_sum, accounting_period, dataset_kind, created_at_utc
                    ) VALUES (?, ?, ?, ?, ?, 0, ?, ?, ?, ?, ?, ?, ?)
                    """,
                    (
                        str(uuid.uuid4()), tx["transaction_id"], str(tgt_p), target_sheet, manifest["source_content_hash"],
                        export_res.written_rows, src_sum_str,
                        str(target_pre_sums.get(first_amt_col, Decimal("0"))) if first_amt_col else "0",
                        str(target_post_sums.get(first_amt_col, Decimal("0"))) if first_amt_col else "0",
                        plan.get("period_semantics", {}).get("accounting_period", ""),
                        plan.get("period_semantics", {}).get("dataset_kind", ""),
                        _utc_now(),
                    ),
                )
                self._save_transaction(tx, conn)
                ev = self._append_audit_event(
                    "COMMIT_VERIFIED", "SUCCESS",
                    f"Committed {export_res.written_rows} rows ({rec_meta['written_range']})",
                    transaction_id=transaction_id, control_statuses=critical_post,
                    metrics={"written_rows": export_res.written_rows,
                             "source_content_sha256": content_hash,
                             "expected_output_sha256": expected.fingerprint, "persisted_sha256": post_file_hash,
                             "verification": verification.summary(), "reconciliation": reconciliation},
                    connection=conn,
                )
            staged_path.unlink(missing_ok=True)
            return {"transaction": tx, "audit_event": ev, "recovery_journal": rec_meta, "post_controls": post_eval}

        except Exception as exc:
            err_msg = str(exc)
            cause = error_kind(exc)
            mismatches = []
            controls: dict[str, str] = {}
            if isinstance(exc, VerificationFailedError):
                controls = dict(exc.controls)
                mismatches = list(exc.evidence.get("mismatches") or [])
            elif isinstance(exc, PreCommitBlockedError):
                controls = {c: "BLOCK" for c in exc.controls}
            failure = {
                "stage": stage, "kind": cause, "controls": controls,
                "target_existed_before": target_existed_before,
                "target_restored": False, "new_output_removed": False,
                "mismatch_count": int(getattr(exc, "evidence", {}).get("mismatch_count", len(mismatches)) if isinstance(exc, VerificationFailedError) else 0),
                "mismatches": [m.to_dict() if isinstance(m, Mismatch) else dict(m) for m in mismatches[:50]],
                "mismatch_values_local": [m.to_dict(include_values=True) for m in mismatches[:20] if isinstance(m, Mismatch)],
                "post_findings": list(getattr(exc, "evidence", {}).get("post_findings") or [])[:20] if isinstance(exc, VerificationFailedError) else [],
                "message": sanitize_diagnostic_text(err_msg)[:500],
                "transaction_id": transaction_id,
                "recorded_at_utc": _utc_now(),
            }
            if rec_meta is None:
                # Nothing was written: the target is exactly as before.
                failure["outcome"] = "CANCELLED" if isinstance(exc, TransactionCancelled) else "STOPPED_BEFORE_WRITE"
                if tx["state"] in {"LOCK_ACQUIRED", "BACKUP_VERIFIED"}:
                    tx["failure"] = failure
                    set_state("FAILED_SAFE", type(exc).__name__, err_msg)
                    self._append_audit_event("COMMIT_FAILED", "BLOCKED", f"Stopped before writing: {cause}",
                                             transaction_id=transaction_id, control_statuses=controls)
                if staged_path is not None:
                    staged_path.unlink(missing_ok=True)
                raise
            # Persist the bounded mismatch evidence BEFORE rollback removes the attempted output.
            tx["failure"] = {**failure, "outcome": "ROLLBACK_IN_PROGRESS"}
            set_state("ROLLBACK_IN_PROGRESS", type(exc).__name__, err_msg)
            self._append_audit_event(
                "COMMIT_FAILED", "FAILED", f"Commit failed ({cause}); initiating verified rollback.",
                transaction_id=transaction_id, control_statuses=controls,
                metrics={"mismatch_count": failure["mismatch_count"], "mismatches": failure["mismatches"][:10]},
            )
            stage = "rollback"
            try:
                os.fstat(self._target_handles[lock_token][1].fileno())
                if _target_fingerprint(tgt_p) != target_pre_hash:
                    if written_file_hash is None:
                        raise RecoveryEvidenceError("Unknown target change. Manual review required.")
                    _restore_target(tgt_p, backup_path, target_pre_hash, written_file_hash)
                failure.update(outcome="ROLLED_BACK_VERIFIED", target_restored=target_existed_before,
                               new_output_removed=not target_existed_before)
                tx["failure"] = failure
                tx["written_rows"] = 0
                tx["report"] = self._build_failed_report(tx, manifest, failure)
                set_state("ROLLED_BACK_VERIFIED", type(exc).__name__, err_msg)
                self._set_journal_state(journal_id, rec_meta, "ROLLED_BACK_VERIFIED")
                self._append_audit_event(
                    "ROLLBACK_VERIFIED", "SUCCESS", f"Automatic verified rollback completed for {tgt_p.name}",
                    transaction_id=transaction_id,
                )
            except Exception as rb_exc:
                failure.update(outcome="UNCERTAIN_REQUIRES_RECOVERY", rollback_error=sanitize_diagnostic_text(str(rb_exc))[:300])
                tx["failure"] = failure
                tx["written_rows"] = 0
                tx["report"] = self._build_failed_report(tx, manifest, failure)
                set_state("UNCERTAIN_REQUIRES_RECOVERY", "ROLLBACK_FAILED", f"{err_msg} | rollback: {rb_exc}")
                self._set_journal_state(journal_id, rec_meta, "UNCERTAIN_REQUIRES_RECOVERY")
                self._append_audit_event(
                    "ROLLBACK_VERIFIED", "UNCERTAIN", f"Automatic rollback failed: {rb_exc}", transaction_id=transaction_id,
                )
            if staged_path is not None and tx["state"] == "ROLLED_BACK_VERIFIED":
                staged_path.unlink(missing_ok=True)
            raise TransferFailedError(
                f"Transfer failed and rolled back ({tx['state']}): {err_msg}",
                transaction_id=transaction_id, outcome=tx["state"], cause_kind=cause, stage=failure["stage"],
            ) from exc
        finally:
            self.release_lock(lock_path, lock_token)

    def _set_journal_state(self, journal_id: str | None, rec_meta: dict[str, Any] | None, state: str) -> None:
        if not journal_id or rec_meta is None:
            return
        rec_meta["state"] = state
        rec_meta["updated_at_utc"] = _utc_now()
        with self._connect() as conn:
            conn.execute(
                "UPDATE recovery_journals SET state = ?, updated_at_utc = ?, payload_json = ? WHERE journal_id = ?",
                (state, rec_meta["updated_at_utc"], json.dumps(rec_meta), journal_id),
            )

    @staticmethod
    def _build_failed_report(tx: dict[str, Any], manifest: dict[str, Any], failure: dict[str, Any]) -> dict[str, Any]:
        """Persisted receipt of a failed attempt: no committed rows, true recovery outcome, root-cause locations."""
        pre = tx.get("preflight_summary") or {}
        plan = tx.get("plan") or {}
        return {
            "report_version": 2,
            "transaction_id": tx["transaction_id"],
            "outcome": failure.get("outcome"),
            "failed": True,
            "completed_at_utc": _utc_now(),
            "source": {"file": Path(tx["source_path"]).name, "sheet": tx.get("source_sheet")},
            "target": {"file": Path(tx["target_path"]).name, "sheet": tx.get("target_sheet"), "mode": tx.get("studio_mode")},
            "set": tx.get("set_ref"),
            "filters": plan.get("filters") or [],
            "rows": {
                "read": pre.get("rows_read"), "excluded_by_filters": pre.get("rows_excluded_by_filters"),
                "eligible": pre.get("rows_eligible"), "planned": manifest.get("source_row_count"),
                "attempted": manifest.get("source_row_count"), "written": 0, "verified": 0,
            },
            "failure": {k: failure.get(k) for k in ("stage", "kind", "outcome", "controls", "mismatch_count", "mismatches",
                                                    "target_restored", "new_output_removed", "target_existed_before")},
            "approved_warnings": [
                {"control_id": a["control_id"], "justification": a["justification"]} for a in tx.get("approved_warnings") or []
            ],
            "financial_reconciliation": "configured" if (plan.get("control_roles") or {}).get("amount_cols") else "not_configured",
        }

    def affected_cells(self, transaction_id: str, source_col: int, excel_rows: list[int], limit: int = 200) -> list[dict[str, Any]]:
        """Local-only preview of source cells for in-app correction (from the preflight snapshot; read-only).

        Returns Excel row, the current value as text, its type label and the ``original`` token a working-data
        correction must quote. Nothing here is persisted or exported.
        """
        from .working_data import value_token

        snap = self._snapshot if (self._snapshot or {}).get("transaction_id") == transaction_id else None
        if snap is None:
            return []
        header_row = int(snap.get("source_header_row") or 1)
        rows = snap["source_rows"]
        out: list[dict[str, Any]] = []
        for xr in excel_rows[:limit]:
            r0 = int(xr) - header_row - 1
            if 0 <= r0 < len(rows):
                v = rows[r0][source_col - 1] if source_col - 1 < len(rows[r0]) else None
                out.append({"source_row": int(xr), "source_col": source_col, "value": "" if v is None else str(v),
                            "type": type(v).__name__ if v is not None else "blank", "original": value_token(v)})
        return out

    def rollback_transaction(self, transaction_id: str) -> dict[str, Any]:
        """Explicit user rollback checking K29 target fingerprint before restoring backup."""
        tx = self.get_transaction(transaction_id)
        if not tx:
            raise TransactionError(f"Unknown transaction_id: {transaction_id}")
        if tx["state"] != "COMMITTED_VERIFIED":
            raise TransactionError(f"Transaction state {tx['state']} cannot be rolled back via normal undo.")

        tgt_p = workbook_path(Path(tx["target_path"]))
        lock_path, lock_token = self.acquire_lock(tgt_p)
        try:
            tx = self.get_transaction(transaction_id)
            if not tx or tx["state"] != "COMMITTED_VERIFIED":
                raise ApprovalStaleError("Transaction is no longer eligible for undo.")
            expected_hash = tx.get("post_commit_hash")
            previous = tx.get("target_pre_hash")
            if not expected_hash or not previous or not tgt_p.is_file() or sha256_file(tgt_p) != expected_hash:
                self._append_audit_event(
                    "RECOVERY_EXECUTED",
                    "BLOCKED",
                    f"K29 blocked rollback: {tgt_p.name} was modified after commit.",
                    transaction_id=transaction_id,
                    control_statuses={"K29": "BLOCK"},
                )
                raise TargetChangedError("K29 blocked rollback: target file modified after commit or evidence missing.")
            backup_path_s = tx.get("backup_path")
            backup = Path(backup_path_s) if backup_path_s else None
            with self._connect() as conn:
                jrow = conn.execute(
                    "SELECT journal_id, payload_json FROM recovery_journals WHERE transaction_id = ? ORDER BY updated_at_utc DESC LIMIT 1",
                    (transaction_id,),
                ).fetchone()
            journal_backup_mismatch = False
            if jrow:
                try:
                    jrec = json.loads(jrow[1])
                except json.JSONDecodeError:
                    jrec = {}
                if previous != sha256_utf8("NEW_TARGET") and jrec.get("backup_sha256") != previous:
                    journal_backup_mismatch = True

            if journal_backup_mismatch or (
                previous != sha256_utf8("NEW_TARGET")
                and (backup is None or not backup.is_file() or sha256_file(backup) != previous)
            ):
                self._append_audit_event(
                    "RECOVERY_EXECUTED",
                    "BLOCKED",
                    f"K29 blocked rollback: verified backup for {tgt_p.name} is missing or changed.",
                    transaction_id=transaction_id,
                    control_statuses={"K29": "BLOCK"},
                )
                raise RecoveryEvidenceError("K29 blocked rollback: verified backup is missing or changed.")

            tx["state"] = "ROLLBACK_IN_PROGRESS"
            tx["updated_at_utc"] = _utc_now()
            self._save_transaction(tx)
            try:
                _restore_target(tgt_p, backup, previous, expected_hash)
            except Exception as rb_exc:
                tx["state"] = "UNCERTAIN_REQUIRES_RECOVERY"
                tx["error_code"] = "ROLLBACK_FAILED"
                tx["error_message"] = str(rb_exc)
                tx["updated_at_utc"] = _utc_now()
                self._save_transaction(tx)
                self._append_audit_event(
                    "ROLLBACK_VERIFIED",
                    "UNCERTAIN",
                    f"Explicit rollback failed for {tgt_p.name}: {rb_exc}",
                    transaction_id=transaction_id,
                    control_statuses={"K29": "BLOCK"},
                )
                raise

            tx["state"] = "ROLLED_BACK_VERIFIED"
            tx["updated_at_utc"] = _utc_now()
            with self._connect() as conn:
                conn.execute("BEGIN IMMEDIATE")
                self._save_transaction(tx, conn)
                conn.execute(
                    "UPDATE recovery_journals SET state = ?, updated_at_utc = ? WHERE transaction_id = ?",
                    ("ROLLED_BACK_VERIFIED", tx["updated_at_utc"], transaction_id),
                )
                conn.execute("UPDATE active_transfers SET undone = 1 WHERE transaction_id = ?", (transaction_id,))
                ev = self._append_audit_event(
                    "ROLLBACK_VERIFIED", "SUCCESS", f"Verified undo of {transaction_id}.",
                    transaction_id=transaction_id, connection=conn,
                )
            return {"transaction": tx, "audit_event": ev}
        finally:
            self.release_lock(lock_path, lock_token)

    def recover_unresolved_transactions(self, target_path: str | Path) -> list[dict[str, Any]]:
        """Recover or quarantine crashed/in-flight transactions on a target workbook using durable journals."""
        tgt_p = workbook_path(Path(target_path))
        with self._connect() as conn:
            tx_rows = conn.execute(
                """
                SELECT transaction_id, payload_json FROM transactions
                WHERE target_path = ?
                  AND state IN (
                    'UNCERTAIN_REQUIRES_RECOVERY',
                    'STAGING_WRITTEN',
                    'COMMITTING',
                    'POST_WRITE_VERIFYING',
                    'ROLLBACK_IN_PROGRESS'
                  )
                ORDER BY created_at_utc DESC
                """,
                (str(tgt_p),),
            ).fetchall()

        outcomes: list[dict[str, Any]] = []
        for tx_id, tx_json in tx_rows:
            tx = json.loads(tx_json)
            with self._connect() as conn:
                jrow = conn.execute(
                    "SELECT journal_id, payload_json FROM recovery_journals WHERE transaction_id = ? ORDER BY updated_at_utc DESC LIMIT 1",
                    (tx_id,),
                ).fetchone()

            if not jrow:
                tx["state"] = "UNCERTAIN_REQUIRES_RECOVERY"
                tx["error_code"] = "MISSING_RECOVERY_JOURNAL"
                tx["error_message"] = "Recovery journal missing; manual remediation required."
                tx["updated_at_utc"] = _utc_now()
                self._save_transaction(tx)
                self._append_audit_event("RECOVERY_EXECUTED", "FAILED", f"Recovery blocked for {tx_id}: missing journal", transaction_id=tx_id)
                outcomes.append(tx)
                continue

            journal_id, j_payload = jrow
            try:
                rec = json.loads(j_payload)
            except json.JSONDecodeError:
                tx["state"] = "UNCERTAIN_REQUIRES_RECOVERY"
                tx["error_code"] = "MALFORMED_RECOVERY_JOURNAL"
                tx["error_message"] = "Malformed recovery journal JSON; manual remediation required."
                tx["updated_at_utc"] = _utc_now()
                self._save_transaction(tx)
                self._append_audit_event("RECOVERY_EXECUTED", "FAILED", f"Recovery blocked for {tx_id}: malformed journal", transaction_id=tx_id)
                outcomes.append(tx)
                continue

            bp_s = rec.get("backup_path")
            lock_path, lock_token = self.acquire_lock(tgt_p)
            try:
                latest = self.get_transaction(tx_id)
                if not latest or latest["state"] != tx["state"]:
                    continue
                previous = rec.get("target_pre_hash")
                written = rec.get("written_content_hash")
                try:
                    if not previous or (bp_s and rec.get("backup_sha256") != previous):
                        raise TransactionError("Recovery journal lacks a matching backup fingerprint.")
                    if _target_fingerprint(tgt_p) != previous:
                        if not written:
                            raise TransactionError("Written fingerprint is missing. Preserve the target for manual recovery.")
                        _restore_target(tgt_p, Path(bp_s) if bp_s else None, previous, written)
                except (OSError, TransactionError) as exc:
                    tx.update(state="UNCERTAIN_REQUIRES_RECOVERY", error_code="RECOVERY_EVIDENCE_FAILED",
                              error_message=str(exc), updated_at_utc=_utc_now())
                    self._save_transaction(tx)
                    self._append_audit_event("RECOVERY_EXECUTED", "FAILED", f"Recovery blocked for {tx_id}", transaction_id=tx_id)
                    outcomes.append(tx)
                    continue

                tx["state"] = "ROLLED_BACK_VERIFIED"
                tx["updated_at_utc"] = _utc_now()
                rec["state"] = "ROLLED_BACK_VERIFIED"
                rec["updated_at_utc"] = _utc_now()
                with self._connect() as conn:
                    conn.execute("BEGIN IMMEDIATE")
                    self._save_transaction(tx, conn)
                    conn.execute("UPDATE recovery_journals SET state = ?, updated_at_utc = ?, payload_json = ? WHERE journal_id = ?", ("ROLLED_BACK_VERIFIED", _utc_now(), json.dumps(rec), journal_id))
                    conn.execute("UPDATE active_transfers SET undone = 1 WHERE transaction_id = ?", (tx_id,))
                    self._append_audit_event(
                        "RECOVERY_EXECUTED", "SUCCESS", f"Recovered interrupted transfer {tx_id}.",
                        transaction_id=tx_id, connection=conn,
                    )
                outcomes.append(tx)
            finally:
                self.release_lock(lock_path, lock_token)
        return outcomes

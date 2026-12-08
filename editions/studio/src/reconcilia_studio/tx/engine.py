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
import uuid
from contextlib import contextmanager, nullcontext
from decimal import Decimal
from pathlib import Path
from typing import Any, BinaryIO, Callable, Iterator

from .excel_writer import PreserveUpdateError, generate_excel_workbook, preserve_and_update_excel
from .locking import local_write_path, open_exclusive, validate_installation
from .. import CONTRACT_VERSION, __version__
from ..core.canonical import (
    cjson_r2,
    hash_records_r2,
    parse_decimal_strict,
    sha256_cjson,
    sha256_file,
    sha256_utf8,
)
from ..core.controls import DEFAULT_POLICY, compute_policy_hash, evaluate_controls
from ..core.diagnostics import DiagnosticFinding, DiagnosticLogStore, finding_from_exception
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


class TransactionError(RuntimeError):
    """Raised on transaction gate failure, state violation, or integrity breach."""


class TargetLockError(TransactionError):
    """Raised when an exclusive target lock is held or cannot be acquired (K26)."""


def _utc_now() -> str:
    return dt.datetime.now(dt.timezone.utc).strftime("%Y-%m-%dT%H:%M:%SZ")


def _compute_lock_path(target_path: Path) -> Path:
    return target_path.with_name(f".{target_path.name}.reconcilia-v1.lock")


def _target_fingerprint(path: Path) -> str:
    return sha256_file(path) if path.is_file() else sha256_utf8("NEW_TARGET")


def _restore_target(path: Path, backup: Path | None, previous: str, written: str) -> None:
    if _target_fingerprint(path) != written:
        raise TransactionError("K29: Target changed. Preserve the workbook and contact recovery support.")
    if previous == written:
        return
    if previous == sha256_utf8("NEW_TARGET"):
        path.unlink()
    else:
        if backup is None or not backup.is_file() or sha256_file(backup) != previous:
            raise TransactionError("K29: Verified backup is missing or changed. Contact recovery support.")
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
                raise TransactionError("K29: Backup or target changed during restoration.")
            os.replace(staged, path)
        finally:
            staged.unlink(missing_ok=True)
    if _target_fingerprint(path) != previous:
        raise TransactionError("K29: Restored workbook fingerprint could not be verified.")


class ReconciliaTxEngine:
    """Offline transactional coordinator backed by local SQLite WAL and OS locks."""

    def __init__(self, workspace_dir: str | Path) -> None:
        self.workspace_dir = local_write_path(Path(workspace_dir))
        self.installation_id = validate_installation(self.workspace_dir)
        self.diagnostics = DiagnosticLogStore(self.workspace_dir)
        self._target_handles: dict[str, tuple[Path, BinaryIO]] = {}
        self.workspace_dir.mkdir(parents=True, exist_ok=True)
        self.backups_dir = self.workspace_dir / "backups"
        self.staging_dir = self.workspace_dir / "staging"
        self.backups_dir.mkdir(parents=True, exist_ok=True)
        self.staging_dir.mkdir(parents=True, exist_ok=True)
        self.db_path = self.workspace_dir / "ledger.sqlite3"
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
            target = local_write_path(target_path)
            for legacy in (target.with_suffix(target.suffix + ".aplock"),
                           target.with_name(f".{target.name}.reconcilia.lock")):
                if os.path.lexists(legacy):
                    raise OSError("A legacy lock requires operator review.")
            if os.path.lexists(target.with_name(f"~${target.name}")):
                raise OSError("Excel reports an active workbook owner. Close the target and retry.")
            lock_path = local_write_path(_compute_lock_path(target))
            handle = open_exclusive(lock_path)
        except OSError as exc:
            raise TargetLockError(f"K26: Target unavailable for an exclusive local write. {exc}") from exc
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
        p = Path(source_path).resolve()
        try:
            bundle = read_dataset_bundle(p, sheet_name, role="source", column_overrides=column_overrides)
            ws_disc = discover_worksheets(p, role="source")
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
    ) -> dict[str, Any]:
        src_p = Path(source_path).resolve()
        tgt_p = Path(target_path).resolve()
        tx_id = str(uuid.uuid4())
        now_s = _utc_now()
        overrides = dict(column_overrides or {})
        diag_findings: list[DiagnosticFinding] = []

        try:
            src_bundle = read_dataset_bundle(src_p, source_sheet, role="source", column_overrides=overrides)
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
        src_df, chosen_src_sheet = src_bundle.df, src_bundle.sheet_name
        src_headers, raw_src_rows = src_bundle.headers, src_bundle.rows
        diag_findings.extend(src_bundle.findings)

        filter_dict = {
            f.get("column_name_or_index", ""): f.get("expression", "")
            for f in plan.get("filters", [])
            if f.get("expression")
        }
        filtered_rows, _ = filter_table_rows(src_headers, raw_src_rows, filter_dict)

        target_headers: list[str] = []
        target_existing_rows = 0
        existing_keys: list[tuple[str, ...]] = []
        target_pre_sums: dict[int, Decimal] = {}
        target_read_only = False
        unsupported_ooxml: list[str] = []
        target_pre_hash = sha256_utf8("NEW_TARGET")
        tgt_schema_cols: list[dict[str, Any]] = []

        key_cols = plan.get("control_roles", {}).get("key_cols", [])
        amount_cols = plan.get("control_roles", {}).get("amount_cols", [])

        if tgt_p.exists():
            if tgt_p.suffix.lower() in (".xlsx", ".xlsm"):
                safety = inspect_ooxml_safety(tgt_p)
                unsupported_ooxml = safety.unsupported_features
            target_read_only = not os.access(tgt_p, os.W_OK)
            target_pre_hash = sha256_file(tgt_p)
            try:
                tgt_bundle = read_dataset_bundle(
                    tgt_p,
                    target_sheet,
                    role="target",
                    column_overrides=overrides,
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
            tgt_df, chosen_tgt_sheet = tgt_bundle.df, tgt_bundle.sheet_name
            target_headers, tgt_rows = tgt_bundle.headers, tgt_bundle.rows
            diag_findings.extend(tgt_bundle.findings)
            target_existing_rows = len(tgt_rows)
            tgt_schema_cols = build_dataset_schema(tgt_p, tgt_df, chosen_tgt_sheet, rows_override=tgt_rows)["columns"]
            for row in tgt_rows:
                if key_cols:
                    kt = tuple("" if (c - 1 >= len(row) or row[c - 1] is None) else str(row[c - 1]).strip() for c in key_cols)
                    existing_keys.append(kt)
                for c in amount_cols:
                    v = row[c - 1] if (c - 1 < len(row)) else None
                    ok, dec = parse_decimal_strict(v)
                    if ok and dec is not None:
                        target_pre_sums[c] = target_pre_sums.get(c, Decimal("0")) + dec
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
            local_write_path(tgt_p)
        except OSError:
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
            "storage_class": classify_storage_path(tgt_p),
            "unsupported_ooxml_features": unsupported_ooxml,
            "unresolved_uncertain_tx_ids": uncertain,
            "prior_same_period_snapshot_active": same_period_snap,
            "audit_chain_corrupted": not chain_ok,
            "unapproved_suggestions": sum(1 for m in plan.get("column_mappings", []) if m.get("approval_state") == "suggested"),
        }

        eval_bundle = evaluate_controls(ctx)
        blocking_diags = [f for f in diag_findings if f.severity == "blocking" and not f.auto_recovered]
        if blocking_diags:
            for res in eval_bundle["results"]:
                if res["control_id"] == "K05":
                    res["status"] = "BLOCK"
                    res["findings"].append({
                        "code": blocking_diags[0].category.upper(),
                        "message": blocking_diags[0].technical_detail or f"Blocked by {blocking_diags[0].category}",
                        "row_ref": blocking_diags[0].row_indices[0] if blocking_diags[0].row_indices else None,
                        "col_ref": blocking_diags[0].column_name,
                        "sample_value": None,
                    })
                    break
            eval_bundle["summary"]["critical_controls_status"] = "BLOCKED"
            eval_bundle["summary"]["counts_by_status"]["BLOCK"] = eval_bundle["summary"]["counts_by_status"].get("BLOCK", 0) + 1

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
        mapped_src_idx = [m["source_col_index"] - 1 for m in plan.get("column_mappings", [])]
        proj_src = [[r[i] if i < len(r) else None for i in mapped_src_idx] for r in filtered_rows]
        src_content_hash = hash_records_r2(proj_src)
        k_statuses = {r["control_id"]: r["status"] for r in eval_bundle["results"]}

        manifest: dict[str, Any] | None = None
        if crit == "ALL_PASS":
            created_dt = dt.datetime.now(dt.timezone.utc)
            expires_dt = created_dt + dt.timedelta(hours=12)
            m_body = {
                "contract_version": CONTRACT_VERSION,
                "manifest_id": str(uuid.uuid4()),
                "plan_hash": plan["plan_hash"],
                "source_content_hash": src_content_hash,
                "target_pre_hash": target_pre_hash,
                "policy_snapshot_hash": compute_policy_hash(eff_policy),
                "control_summary_hash": sha256_cjson(k_statuses),
                "overridden_warnings": overridden_warnings or [],
                "approved_by": f"{getpass.getuser()}@{socket.gethostname()}",
                "approval_timestamp_utc": created_dt.strftime("%Y-%m-%dT%H:%M:%SZ"),
                "expires_at_utc": expires_dt.strftime("%Y-%m-%dT%H:%M:%SZ"),
                "operator_ack_phrase": operator_ack_phrase,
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
                        manifest["approval_timestamp_utc"],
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
        }
        self._save_transaction(tx_record)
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
        """Execute a manifest-bound transfer with lock, backup, K24/K07/K13/K30 verification & auto-rollback."""
        tx = self.get_transaction(transaction_id)
        if not tx:
            raise TransactionError(f"Unknown transaction_id: {transaction_id}")
        if tx["state"] == "PREFLIGHT_BLOCKED":
            raise TransactionError("Cannot commit PREFLIGHT_BLOCKED transaction (K16).")
        if tx["state"] not in {"PREFLIGHT_PASSED", "PREFLIGHT_WARN"}:
            raise TransactionError("K16: Run a fresh preflight before transferring again.")
        manifest_id = tx.get("manifest_id")
        if not manifest_id:
            raise TransactionError("ApprovalManifest missing for transaction (K16).")

        with self._connect() as conn:
            mrow = conn.execute(
                "SELECT payload_json FROM approval_manifests WHERE manifest_id = ?",
                (manifest_id,),
            ).fetchone()
        if not mrow:
            raise TransactionError("Stored ApprovalManifest record not found (K16).")
        manifest = json.loads(mrow[0])
        if overridden_warnings is not None:
            manifest["overridden_warnings"] = overridden_warnings
        if operator_ack_phrase is not None:
            manifest["operator_ack_phrase"] = operator_ack_phrase

        tgt_p = Path(tx["target_path"]).resolve()
        src_p = Path(tx["source_path"]).resolve()
        plan = tx["plan"]
        studio_mode = tx.get("studio_mode", "generate")
        target_sheet = tx.get("target_sheet", "Ana")
        column_overrides = dict(tx.get("column_overrides") or {})
        eff_policy = {**DEFAULT_POLICY, **tx.get("policy", {}), **(policy_override or {})}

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

        try:
            current = self.get_transaction(transaction_id)
            if not current or current["state"] != tx["state"]:
                raise TransactionError("K16: Approval was consumed. Run a fresh preflight.")
            self._append_audit_event(
                "APPROVAL", "SUCCESS", f"Operator approved manifest {manifest['manifest_hash'][:16]}",
                transaction_id=transaction_id,
            )
            target_existed_before = tgt_p.exists()
            set_state("LOCK_ACQUIRED")
            self._append_audit_event(
                "LOCK_ACQUIRED",
                "SUCCESS",
                f"Acquired exclusive lock {lock_token}",
                transaction_id=transaction_id,
            )

            if cancel_check and cancel_check():
                raise TransactionError("Transaction cancelled before target backup/write.")

            with self._connect() as conn:
                unresolved = [
                    r[0]
                    for r in conn.execute(
                        """
                        SELECT transaction_id FROM transactions
                        WHERE target_path = ? AND transaction_id != ?
                          AND state IN (
                            'UNCERTAIN_REQUIRES_RECOVERY',
                            'STAGING_WRITTEN',
                            'COMMITTING',
                            'POST_WRITE_VERIFYING',
                            'ROLLBACK_IN_PROGRESS'
                          )
                        """,
                        (str(tgt_p), transaction_id),
                    ).fetchall()
                ]
            if unresolved:
                raise TransactionError(f"K16 blocked commit: unresolved transactions {unresolved}")

            # Backup existing target if Preserve & Update or overwriting existing file
            backup_sha = None
            target_pre_hash = sha256_utf8("NEW_TARGET")
            target_pre_rows: list[list[Any]] = []
            target_pre_sums: dict[int, Decimal] = {}
            target_headers: list[str] = []
            target_existing_rows = 0

            amount_cols = plan.get("control_roles", {}).get("amount_cols", [])
            target_pre_hash = _target_fingerprint(tgt_p)
            if target_pre_hash != manifest.get("target_pre_hash"):
                raise TransactionError("K14 TOCTOU blocked: target workbook changed after preflight approval.")
            if target_existed_before:
                backup_path = self.backups_dir / f"{tx['transaction_id']}_{tgt_p.name}"
                shutil.copy2(tgt_p, backup_path)
                backup_sha = sha256_file(backup_path)
                if backup_sha != target_pre_hash:
                    raise TransactionError("Backup SHA-256 verification failed.")
                if studio_mode == "preserve_update":
                    t_bundle = read_dataset_bundle(tgt_p, target_sheet, role="target", column_overrides=column_overrides)
                    target_headers, target_pre_rows = t_bundle.headers, t_bundle.rows
                    target_existing_rows = len(target_pre_rows)
                    for row in target_pre_rows:
                        for c in amount_cols:
                            ok, dec = parse_decimal_strict(row[c - 1] if c - 1 < len(row) else None)
                            if ok and dec is not None:
                                target_pre_sums[c] = target_pre_sums.get(c, Decimal("0")) + dec

            set_state("BACKUP_VERIFIED")
            self._append_audit_event(
                "BACKUP_CREATED",
                "SUCCESS",
                f"Backup verified ({backup_sha[:16] if backup_sha else 'new_file'})",
                transaction_id=transaction_id,
            )

            # Re-read source and verify TOCTOU K14/K16/K28 before writing
            src_bundle = read_dataset_bundle(src_p, tx.get("source_sheet"), role="source", column_overrides=column_overrides)
            src_headers, raw_rows = src_bundle.headers, src_bundle.rows
            filter_dict = {
                f.get("column_name_or_index", ""): f.get("expression", "")
                for f in plan.get("filters", [])
                if f.get("expression")
            }
            filtered_rows, _ = filter_table_rows(src_headers, raw_rows, filter_dict)

            mappings = plan.get("column_mappings", [])
            constants = plan.get("constant_assignments", [])
            mapped_src_indices = [m["source_col_index"] - 1 for m in mappings]
            projected_rows = [[row[i] if i < len(row) else None for i in mapped_src_indices] for row in filtered_rows]
            target_col_indices = [m["target_col_index"] for m in mappings]

            # Build full row matrix matching mapped + constants for writing
            all_t_cols = list(target_col_indices) + [c["target_col_index"] for c in constants]
            const_vals = [c.get("canonical_value") for c in constants]
            write_rows = [proj + const_vals for proj in projected_rows]
            preserve_cols = {m["target_col_index"] for m in mappings if m.get("preserve_text_code")}
            formula_cols = {m["target_col_index"] for m in mappings if m.get("transfer_mode") == "formula_restricted"}

            if studio_mode == "generate":
                gen_headers: list[str] = []
                for m in mappings:
                    s_idx = m["source_col_index"] - 1
                    gen_headers.append(src_headers[s_idx] if 0 <= s_idx < len(src_headers) else m["source_header_normalized"])
                for c in constants:
                    gen_headers.append(c.get("target_header", f"CONST_{c['target_col_index']}"))
                if not target_headers:
                    target_headers = gen_headers
                all_t_cols = list(range(1, len(gen_headers) + 1))

            # Pre-commit K14/K16/K28 verification
            chain_ok, _, _ = self.verify_audit_chain()
            pre_ctx = {
                "phase": "pre_commit",
                "edition": "studio",
                "studio_mode": studio_mode,
                "source_rows": filtered_rows,
                "source_headers": src_headers,
                "target_headers": target_headers,
                "mapping_plan": plan,
                "policy": eff_policy,
                "approval_manifest": manifest,
                "lock_acquired": True,
                "storage_class": classify_storage_path(tgt_p),
                "target_existing_rows": target_existing_rows,
                "audit_chain_corrupted": not chain_ok,
                "unsupported_ooxml_features": inspect_ooxml_safety(tgt_p).unsupported_features if (target_existed_before and tgt_p.suffix.lower() in (".xlsx", ".xlsm")) else [],
            }
            pre_eval = evaluate_controls(pre_ctx)
            if pre_eval["summary"]["critical_controls_status"] != "ALL_PASS":
                blocking = [r["control_id"] for r in pre_eval["results"] if r["status"] in ("BLOCK", "ERROR")]
                raise TransactionError(f"Pre-commit gate blocked by {blocking}")

            # Write durable staging Parquet snapshot
            staged_path = self.staging_dir / f"{tx['transaction_id']}.json"
            staged_path.write_text(json.dumps({"rows": write_rows}, ensure_ascii=False, default=str), encoding="utf-8")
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
            if fault_injector:
                fault_injector("before_write")
            if _target_fingerprint(tgt_p) != target_pre_hash:
                raise TransactionError("K14 TOCTOU blocked: target workbook changed before write.")

            if studio_mode == "generate":
                export_res = generate_excel_workbook(
                    tgt_p,
                    target_sheet,
                    gen_headers,
                    write_rows,
                    preserve_text_cols=preserve_cols,
                    amount_target_cols=list(range(1, len(gen_headers) + 1)),
                    formula_cols=formula_cols,
                )
            elif studio_mode == "preserve_update":
                export_res = preserve_and_update_excel(
                    tgt_p,
                    target_sheet,
                    all_t_cols,
                    write_rows,
                    preserve_text_cols=preserve_cols,
                    amount_target_cols=amount_cols,
                    formula_cols=formula_cols,
                )
            else:
                raise TransactionError(f"Unsupported studio_mode: {studio_mode!r}")

            written_file_hash = sha256_file(tgt_p)
            rec_meta["written_content_hash"] = written_file_hash
            with self._connect() as conn:
                conn.execute("UPDATE recovery_journals SET payload_json = ? WHERE journal_id = ?",
                             (json.dumps(rec_meta), journal_id))

            if cancel_check and cancel_check():
                raise TransactionError("Transaction cancelled after write; rolling back cleanly.")

            if fault_injector:
                fault_injector("after_write_before_verify")

            set_state("POST_WRITE_VERIFYING")
            # Re-read actual written workbook from disk!
            post_bundle = read_dataset_bundle(tgt_p, target_sheet, role="target", column_overrides=column_overrides)
            post_rows_all = post_bundle.rows
            start_idx0 = export_res.start_row - 2
            end_idx0 = start_idx0 + len(write_rows)
            actual_written_slice = post_rows_all[start_idx0:end_idx0]
            if studio_mode == "generate":
                actual_proj_rows = [r[: len(mappings)] for r in actual_written_slice]
            else:
                actual_proj_rows = [[r[c - 1] if c - 1 < len(r) else None for c in target_col_indices] for r in actual_written_slice]

            target_post_sums: dict[int, Decimal] = {}
            for row in post_rows_all:
                for c in amount_cols:
                    pos = c - 1
                    ok, dec = parse_decimal_strict(row[pos] if pos < len(row) else None)
                    if ok and dec is not None:
                        target_post_sums[c] = target_post_sums.get(c, Decimal("0")) + dec

            # Breakdown sums for K13
            b_cols = plan.get("control_roles", {}).get("breakdown_cols", [])
            written_groups: dict[str, dict[str, Any]] | None = None
            if b_cols and amount_cols:
                from ..core.canonical import bh
                b_idx = b_cols[0] - 1
                written_groups = {}
                for row in actual_written_slice:
                    g = bh(row[b_idx]) if (studio_mode == "preserve_update" and b_idx < len(row)) else ""
                    if studio_mode == "generate":
                        # Map target col index to generated column offset
                        if b_cols[0] in target_col_indices:
                            g_pos = target_col_indices.index(b_cols[0])
                            g = bh(row[g_pos]) if g_pos < len(row) else ""
                    ent = written_groups.setdefault(g, {"count": 0, "sums": {}})
                    ent["count"] += 1
                    for a_c in amount_cols:
                        pos = (a_c - 1) if studio_mode == "preserve_update" else (target_col_indices.index(a_c) if a_c in target_col_indices else -1)
                        if pos >= 0 and pos < len(row):
                            ok, dec = parse_decimal_strict(row[pos])
                            if ok and dec is not None:
                                prev_d = Decimal(ent["sums"].get(str(a_c), "0"))
                                ent["sums"][str(a_c)] = str(prev_d + dec)

            post_ctx = {
                "phase": "post_commit",
                "edition": "studio",
                "studio_mode": studio_mode,
                "source_rows": filtered_rows,
                "source_headers": src_headers,
                "target_headers": target_headers,
                "mapping_plan": plan,
                "policy": eff_policy,
                "written_row_count": len(actual_written_slice),
                "target_pre_sums": target_pre_sums,
                "target_post_sums": target_post_sums,
                "target_written_rows": actual_proj_rows,
                "target_written_group_sums": written_groups,
                "target_dirty": False,
                "target_persisted_verified": tgt_p.is_file(),
                "audit_persisted_verified": True,
                "lock_acquired": True,
                "storage_class": classify_storage_path(tgt_p),
            }
            post_eval = evaluate_controls(post_ctx)
            # Filter K07/K13/K24/K30 verification checks specifically
            critical_post = {
                r["control_id"]: r["status"]
                for r in post_eval["results"]
                if r["control_id"] in ("K07", "K13", "K24", "K30")
            }
            if any(st in ("BLOCK", "ERROR") for st in critical_post.values()):
                raise TransactionError(f"Post-commit read-back verification failed: {critical_post}")

            if fault_injector:
                fault_injector("before_final_commit_record")

            post_file_hash = sha256_file(tgt_p)
            if post_file_hash != written_file_hash:
                raise TransactionError("K30: Target changed during post-write verification.")
            rec_meta["state"] = "COMMITTED_VERIFIED"
            rec_meta["written_range"] = f"rows {export_res.start_row}..{export_res.start_row + export_res.written_rows - 1}"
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
                reconciliation=reconciliation,
            )
            with self._connect() as conn:
                conn.execute("BEGIN IMMEDIATE")
                conn.execute(
                    "UPDATE recovery_journals SET state = ?, updated_at_utc = ?, payload_json = ? WHERE journal_id = ?",
                    ("COMMITTED_VERIFIED", _utc_now(), json.dumps(rec_meta), journal_id),
                )
                first_amt_col = amount_cols[0] if amount_cols else None
                src_sum_str = str(sum((export_res.column_sums.values()), Decimal("0"))) if first_amt_col else "0"
                conn.execute(
                    """
                    INSERT INTO active_transfers(
                        transfer_id, transaction_id, target_path, target_sheet,
                        source_content_hash, undone, rows_written, source_sum,
                        target_pre_sum, target_post_sum, accounting_period, dataset_kind, created_at_utc
                    ) VALUES (?, ?, ?, ?, ?, 0, ?, ?, ?, ?, ?, ?, ?)
                    """,
                    (
                        str(uuid.uuid4()),
                        tx["transaction_id"],
                        str(tgt_p),
                        target_sheet,
                        manifest["source_content_hash"],
                        export_res.written_rows,
                        src_sum_str,
                        str(target_pre_sums.get(first_amt_col, Decimal("0"))) if first_amt_col else "0",
                        str(target_post_sums.get(first_amt_col, Decimal("0"))) if first_amt_col else "0",
                        plan.get("period_semantics", {}).get("accounting_period", ""),
                        plan.get("period_semantics", {}).get("dataset_kind", ""),
                        _utc_now(),
                    ),
                )

                self._save_transaction(tx, conn)
                ev = self._append_audit_event(
                    "COMMIT_VERIFIED",
                    "SUCCESS",
                    f"Committed {export_res.written_rows} rows ({rec_meta['written_range']})",
                    transaction_id=transaction_id,
                    control_statuses=critical_post,
                    metrics={"written_rows": export_res.written_rows,
                             "written_sha256": export_res.written_content_hash, "persisted_sha256": post_file_hash,
                             "reconciliation": reconciliation},
                    connection=conn,
                )
            return {"transaction": tx, "audit_event": ev, "recovery_journal": rec_meta, "post_controls": post_eval}

        except Exception as exc:
            err_msg = str(exc)
            if rec_meta is None:
                if tx["state"] in {"LOCK_ACQUIRED", "BACKUP_VERIFIED"}:
                    set_state("FAILED_SAFE", type(exc).__name__, err_msg)
                raise
            set_state("ROLLBACK_IN_PROGRESS", type(exc).__name__, err_msg)
            self._append_audit_event(
                "COMMIT_FAILED",
                "FAILED",
                f"Commit failed ({err_msg}); initiating verified rollback.",
                transaction_id=transaction_id,
            )
            try:
                _restore_target(tgt_p, backup_path, target_pre_hash, written_file_hash or target_pre_hash)
                set_state("ROLLED_BACK_VERIFIED", type(exc).__name__, err_msg)
                self._append_audit_event(
                    "ROLLBACK_VERIFIED",
                    "SUCCESS",
                    f"Automatic verified rollback completed for {tgt_p.name}",
                    transaction_id=transaction_id,
                )
            except Exception as rb_exc:
                set_state("UNCERTAIN_REQUIRES_RECOVERY", "ROLLBACK_FAILED", f"{err_msg} | rollback: {rb_exc}")
                self._append_audit_event(
                    "ROLLBACK_VERIFIED",
                    "UNCERTAIN",
                    f"Automatic rollback failed: {rb_exc}",
                    transaction_id=transaction_id,
                )
            raise TransactionError(f"Transfer failed and rolled back ({tx['state']}): {err_msg}") from exc
        finally:
            self.release_lock(lock_path, lock_token)

    def rollback_transaction(self, transaction_id: str) -> dict[str, Any]:
        """Explicit user rollback checking K29 target fingerprint before restoring backup."""
        tx = self.get_transaction(transaction_id)
        if not tx:
            raise TransactionError(f"Unknown transaction_id: {transaction_id}")
        if tx["state"] != "COMMITTED_VERIFIED":
            raise TransactionError(f"Transaction state {tx['state']} cannot be rolled back via normal undo.")

        tgt_p = Path(tx["target_path"]).resolve()
        lock_path, lock_token = self.acquire_lock(tgt_p)
        try:
            tx = self.get_transaction(transaction_id)
            if not tx or tx["state"] != "COMMITTED_VERIFIED":
                raise TransactionError("Transaction is no longer eligible for undo.")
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
                raise TransactionError("K29 blocked rollback: target file modified after commit or evidence missing.")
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
                raise TransactionError("K29 blocked rollback: verified backup is missing or changed.")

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
        tgt_p = Path(target_path).resolve()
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

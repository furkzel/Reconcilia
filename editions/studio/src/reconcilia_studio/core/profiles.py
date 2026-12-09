"""Company profiles, column mapping plans, and control sets stored cleanly in SQLite + JSON."""
from __future__ import annotations

import datetime as dt
import json
import sqlite3
import uuid
from contextlib import contextmanager
from difflib import SequenceMatcher
from pathlib import Path
from typing import Any, Iterator

from .canonical import bh, normalize, sha256_cjson


_ID_TOKENS = frozenset({"NO", "NUMARA", "NUMARASI", "ID", "KOD", "KODU", "TC", "TCKN", "VKN", "POLICE", "POLICY", "POLNO", "REF"})


def header_is_identifier(header: Any) -> bool:
    """Identifier columns by whole header tokens ("PARTNER_NO", "Police No"), never by substring ("PAID")."""
    import re as _re

    text = _re.sub(r"([a-z])([A-Z])", r"\1 \2", str(header or ""))
    tokens = [t for t in _re.split(r"[^A-Z0-9]+", bh(text)) if t]
    return any(t in _ID_TOKENS for t in tokens)


def suggest_column_mappings(
    source_headers: list[str],
    target_headers: list[str],
    min_score: float = 0.65,
) -> list[dict[str, Any]]:
    """Deterministic exact + fuzzy column mapping generator matching M05 semantics."""
    # Repeated headers (e.g. two "partner" columns) are matched by occurrence: the n-th source occurrence
    # maps to the n-th target occurrence, never crosswise and never to the last duplicate only.
    tgt_occ: dict[str, list[tuple[int, str]]] = {}
    for i, h in enumerate(target_headers):
        if normalize(h):
            tgt_occ.setdefault(normalize(h), []).append((i + 1, h))
    src_seen: dict[str, int] = {}
    used_targets: set[int] = set()
    mappings: list[dict[str, Any]] = []

    for s_idx, s_hdr in enumerate(source_headers, 1):
        sn = normalize(s_hdr)
        if not sn:
            continue
        occ = src_seen.get(sn, 0)
        src_seen[sn] = occ + 1
        if sn in tgt_occ and occ < len(tgt_occ[sn]):
            t_idx, t_hdr = tgt_occ[sn][occ]
            if t_idx not in used_targets:
                used_targets.add(t_idx)
                mappings.append({
                    "source_col_index": s_idx,
                    "source_header_normalized": sn,
                    "target_col_index": t_idx,
                    "target_header_normalized": normalize(t_hdr),
                    "transfer_mode": "value",
                    "preserve_text_code": header_is_identifier(s_hdr),
                    "approval_state": "approved_exact",
                    "confidence_score": 1.0,
                })

    for s_idx, s_hdr in enumerate(source_headers, 1):
        sn = normalize(s_hdr)
        if not sn or any(m["source_col_index"] == s_idx for m in mappings):
            continue
        best: tuple[float, int, str] | None = None
        for t_idx, t_hdr in enumerate(target_headers, 1):
            if t_idx in used_targets:
                continue
            tn = normalize(t_hdr)
            if not tn:
                continue
            if sn in tn or tn in sn:
                score = 0.85
            else:
                score = SequenceMatcher(None, bh(s_hdr), bh(t_hdr)).ratio()
            if score >= min_score and (best is None or score > best[0]):
                best = (round(score, 4), t_idx, t_hdr)
        if best is not None:
            score, t_idx, t_hdr = best
            used_targets.add(t_idx)
            mappings.append({
                "source_col_index": s_idx,
                "source_header_normalized": sn,
                "target_col_index": t_idx,
                "target_header_normalized": normalize(t_hdr),
                "transfer_mode": "value",
                "preserve_text_code": header_is_identifier(s_hdr),
                "approval_state": "suggested",
                "confidence_score": score,
            })

    return mappings


def build_mapping_plan(
    source_workbook_id: str,
    target_workbook_id: str,
    write_mode: str,
    column_mappings: list[dict[str, Any]],
    constant_assignments: list[dict[str, Any]] | None = None,
    filters: list[dict[str, Any]] | None = None,
    control_roles: dict[str, Any] | None = None,
    period_semantics: dict[str, Any] | None = None,
    currency_policy: dict[str, Any] | None = None,
    row_alignment_policy: str = "strict_lockstep",
    cell_corrections: list[dict[str, Any]] | None = None,
) -> dict[str, Any]:
    """Assemble a contract-valid MappingPlan with deterministic plan_hash."""
    consts = constant_assignments or []
    flts = filters or []
    roles = {
        "key_cols": [],
        "amount_cols": [],
        "currency_col": None,
        "loss_date_col": None,
        "report_date_col": None,
        "settlement_date_col": None,
        "valuation_date_col": None,
        "policy_start_col": None,
        "policy_end_col": None,
        "breakdown_cols": [],
        "exposure_col": None,
        **(control_roles or {}),
    }
    period = {
        "contract_version": "2.0.0",
        "accounting_period": dt.date.today().strftime("%Y-%m"),
        "valuation_date": dt.date.today().isoformat(),
        "observation_horizon_end": dt.date.today().isoformat(),
        "dataset_kind": "paid_incremental",
        "load_semantics": "incremental",
        **(period_semantics or {}),
    }
    curr = {
        "contract_version": "2.0.0",
        "default_currency": "TRY",
        "minor_unit_scale": {"TRY": 2, "USD": 2, "EUR": 2, "GBP": 2},
        "mixed_currency_policy": "block",
        "allow_implicit_fx": False,
        **(currency_policy or {}),
    }
    plan_body = {
        "contract_version": "2.0.0",
        "plan_id": str(uuid.uuid4()),
        "source_workbook_id": source_workbook_id,
        "target_workbook_id": target_workbook_id,
        "write_mode": write_mode,
        "row_alignment_policy": row_alignment_policy,
        "column_mappings": column_mappings,
        "constant_assignments": consts,
        "filters": flts,
        "period_semantics": period,
        "currency_policy": curr,
        "control_roles": roles,
    }
    if cell_corrections:
        # Working-data corrections are part of the approved plan (and its hash), never silent edits.
        plan_body["cell_corrections"] = list(cell_corrections)
    hashable = {k: v for k, v in plan_body.items() if k != "plan_id"}
    plan_body["plan_hash"] = sha256_cjson(hashable)
    return plan_body


def make_company_profile(
    profile_name: str,
    company_code: str,
    column_mappings: list[dict[str, Any]],
    control_roles: dict[str, Any],
    filters: list[dict[str, Any]] | None = None,
    constants: list[dict[str, Any]] | None = None,
    mandatory_columns: list[int] | None = None,
    profile_id: str | None = None,
) -> dict[str, Any]:
    """Create a schema-compliant CompanyProfile payload."""
    pid = profile_id or str(uuid.uuid4())
    return {
        "contract_version": "2.0.0",
        "profile_id": pid,
        "profile_name": profile_name,
        "company_code": company_code,
        "expected_source_headers": [m.get("source_header_normalized", "") for m in column_mappings],
        "expected_target_headers": [m.get("target_header_normalized", "") for m in column_mappings],
        "mappings": [
            {"source_header": m.get("source_header_normalized", ""), "target_header": m.get("target_header_normalized", "")}
            for m in column_mappings
        ],
        "constants": constants or [],
        "filters": filters or [],
        "mandatory_columns": mandatory_columns or [],
        "control_roles": {
            "key_cols": control_roles.get("key_cols", []),
            "amount_cols": control_roles.get("amount_cols", []),
            "currency_col": control_roles.get("currency_col"),
            "loss_date_col": control_roles.get("loss_date_col"),
            "report_date_col": control_roles.get("report_date_col"),
            "settlement_date_col": control_roles.get("settlement_date_col"),
            "valuation_date_col": control_roles.get("valuation_date_col"),
            "policy_start_col": control_roles.get("policy_start_col"),
            "policy_end_col": control_roles.get("policy_end_col"),
            "breakdown_cols": control_roles.get("breakdown_cols", []),
            "exposure_col": control_roles.get("exposure_col"),
        },
        "updated_at_utc": dt.datetime.now(dt.timezone.utc).strftime("%Y-%m-%dT%H:%M:%SZ"),
    }


class ProfileStore:
    """SQLite-backed company profile & control-set store inside the .reconcilia workspace."""

    def __init__(self, db_path: str | Path) -> None:
        self.db_path = Path(db_path)
        self.db_path.parent.mkdir(parents=True, exist_ok=True)
        with self._connect() as conn:
            conn.execute(
                """
                CREATE TABLE IF NOT EXISTS profiles (
                    profile_name TEXT PRIMARY KEY,
                    company_code TEXT NOT NULL,
                    payload_json TEXT NOT NULL,
                    updated_at_utc TEXT NOT NULL
                )
                """
            )
            conn.execute(
                """
                CREATE TABLE IF NOT EXISTS control_sets (
                    set_name TEXT PRIMARY KEY,
                    payload_json TEXT NOT NULL,
                    updated_at_utc TEXT NOT NULL
                )
                """
            )

    @contextmanager
    def _connect(self) -> Iterator[sqlite3.Connection]:
        conn = sqlite3.connect(self.db_path, timeout=15.0)
        try:
            conn.execute("PRAGMA journal_mode=WAL;")
            yield conn
            conn.commit()
        except Exception:
            conn.rollback()
            raise
        finally:
            conn.close()

    def save_profile(self, profile: dict[str, Any]) -> None:
        with self._connect() as conn:
            conn.execute(
                """
                INSERT INTO profiles(profile_name, company_code, payload_json, updated_at_utc)
                VALUES (?, ?, ?, ?)
                ON CONFLICT(profile_name) DO UPDATE SET
                    company_code=excluded.company_code,
                    payload_json=excluded.payload_json,
                    updated_at_utc=excluded.updated_at_utc
                """,
                (
                    profile["profile_name"],
                    profile["company_code"],
                    json.dumps(profile, ensure_ascii=False, sort_keys=True),
                    profile["updated_at_utc"],
                ),
            )

    def load_profile(self, profile_name: str) -> dict[str, Any] | None:
        with self._connect() as conn:
            row = conn.execute(
                "SELECT payload_json FROM profiles WHERE profile_name = ?",
                (profile_name,),
            ).fetchone()
        return json.loads(row[0]) if row else None

    def list_profiles(self) -> list[str]:
        with self._connect() as conn:
            rows = conn.execute("SELECT profile_name FROM profiles ORDER BY profile_name").fetchall()
        return [r[0] for r in rows]

    def delete_profile(self, profile_name: str) -> bool:
        with self._connect() as conn:
            cur = conn.execute("DELETE FROM profiles WHERE profile_name = ?", (profile_name,))
            return cur.rowcount > 0

    def save_set(self, set_name: str, payload: dict[str, Any]) -> None:
        now = dt.datetime.now(dt.timezone.utc).strftime("%Y-%m-%dT%H:%M:%SZ")
        with self._connect() as conn:
            conn.execute(
                """
                INSERT INTO control_sets(set_name, payload_json, updated_at_utc)
                VALUES (?, ?, ?)
                ON CONFLICT(set_name) DO UPDATE SET
                    payload_json=excluded.payload_json,
                    updated_at_utc=excluded.updated_at_utc
                """,
                (set_name, json.dumps(payload, ensure_ascii=False, sort_keys=True), now),
            )

    def load_set(self, set_name: str) -> dict[str, Any] | None:
        with self._connect() as conn:
            row = conn.execute(
                "SELECT payload_json FROM control_sets WHERE set_name = ?",
                (set_name,),
            ).fetchone()
        return json.loads(row[0]) if row else None

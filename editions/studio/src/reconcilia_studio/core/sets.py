"""Versioned cross-edition Transfer Set Library & interchange manager (UX-04)."""
from __future__ import annotations

import datetime as dt
import json
import re
import uuid
from pathlib import Path
from typing import Any

from .canonical import bh, normalize
from .profiles import ProfileStore
from ..tx.locking import local_write_path

TRANSFER_SET_FORMAT = "reconcilia-transfer-set-v2"
TRANSFER_SET_SCHEMA_VERSION = "2.0.0"

_FORBIDDEN_SECRET_PATTERNS = (
    "password",
    "secret",
    "api_key",
    "token",
    "credential",
    "approval_manifest",
    "manifest_hash",
    "operator_ack",
    "sample_rows",
)


class SetValidationError(ValueError):
    """Raised when a transfer set payload fails structural, security, or version validation."""


class SetConflictError(ValueError):
    """Raised when saving/importing collides with an existing set name under non-overwrite mode."""


def _utc_now() -> str:
    return dt.datetime.now(dt.timezone.utc).strftime("%Y-%m-%dT%H:%M:%SZ")


def _sanitize_paths_metadata(raw: dict[str, Any] | None) -> dict[str, str | None]:
    """Strip directory/username paths; retain basename hints only for OPSEC portability."""
    if not isinstance(raw, dict):
        return {"source_filename_hint": None, "target_filename_hint": None}
    out: dict[str, str | None] = {}
    for key in ("source_filename_hint", "target_filename_hint"):
        val = raw.get(key)
        if val is None or str(val).strip() == "":
            out[key] = None
        else:
            out[key] = Path(str(val).replace("\\", "/")).name
    return out


def validate_set_payload(payload: Any) -> dict[str, Any]:
    """Validate structure, version, allowed values, and OPSEC boundaries of a TransferSet v2 dict."""
    if not isinstance(payload, dict):
        raise SetValidationError("Transfer set payload must be a JSON object.")

    fmt = payload.get("format")
    ver_str = payload.get("schema_version")
    if fmt != TRANSFER_SET_FORMAT:
        raise SetValidationError(f"Unsupported or unknown transfer set format: {fmt!r}")
    if ver_str != TRANSFER_SET_SCHEMA_VERSION:
        raise SetValidationError(f"Unsupported schema_version: {ver_str!r} (expected {TRANSFER_SET_SCHEMA_VERSION!r})")

    set_name = str(payload.get("set_name", "")).strip()
    if not set_name:
        raise SetValidationError("Transfer set requires a non-empty set_name.")

    version = payload.get("version")
    if not isinstance(version, int) or isinstance(version, bool) or version < 1:
        raise SetValidationError(f"Invalid version: {version!r} (must be integer >= 1)")

    # Scan keys for forbidden embedded secrets, credentials, or historical approval manifests
    def _scan_keys(obj: Any, path: str = "") -> None:
        if isinstance(obj, dict):
            for k, v in obj.items():
                kl = str(k).lower()
                for bad in _FORBIDDEN_SECRET_PATTERNS:
                    if bad in kl:
                        raise SetValidationError(f"Forbidden key '{path}{k}' inside portable transfer set (security/OPSEC rule).")
                _scan_keys(v, f"{path}{k}.")
        elif isinstance(obj, list):
            for idx, item in enumerate(obj):
                _scan_keys(item, f"{path}[{idx}].")

    _scan_keys(payload)

    panels = payload.get("panels")
    if not isinstance(panels, list) or not (1 <= len(panels) <= 10):
        raise SetValidationError("Transfer set must contain between 1 and 10 panel configurations.")

    seen_idx: set[int] = set()
    clean_panels: list[dict[str, Any]] = []
    for p in panels:
        if not isinstance(p, dict):
            raise SetValidationError("Each panel entry must be an object.")
        p_idx = p.get("panel_index")
        if not isinstance(p_idx, int) or isinstance(p_idx, bool) or not (1 <= p_idx <= 10):
            raise SetValidationError(f"Invalid panel_index: {p_idx!r}")
        if p_idx in seen_idx:
            raise SetValidationError(f"Duplicate panel_index {p_idx} inside transfer set.")
        seen_idx.add(p_idx)

        write_mode = p.get("write_mode", "append_sheet_bottom")
        if write_mode not in ("append_sheet_bottom", "patch_existing_range", "gap_insert"):
            raise SetValidationError(f"Invalid write_mode {write_mode!r} in panel {p_idx}")

        clean_maps: list[dict[str, Any]] = []
        raw_maps = p.get("column_mappings") or []
        if not isinstance(raw_maps, list):
            raise SetValidationError(f"Panel {p_idx} column_mappings must be a list.")
        for m in raw_maps:
            if not isinstance(m, dict):
                raise SetValidationError(f"Invalid column mapping entry in panel {p_idx}")
            sh = str(m.get("source_header", "")).strip()
            th = str(m.get("target_header", "")).strip()
            if not sh and not th:
                raise SetValidationError(f"Mapping row in panel {p_idx} lacks source_header and target_header.")
            tmode = m.get("transfer_mode", "value")
            if tmode not in ("value", "formula", "select_patch", "select_formula"):
                raise SetValidationError(f"Unsupported transfer_mode {tmode!r} in panel {p_idx}")
            clean_maps.append({
                "source_header": sh,
                "target_header": th,
                "expected_data_type": m.get("expected_data_type"),
                "transfer_mode": tmode,
                "preserve_text_code": bool(m.get("preserve_text_code", False)),
                "filter_expression": m.get("filter_expression"),
            })

        clean_panels.append({
            "panel_index": p_idx,
            "profile_name": str(p.get("profile_name", "")),
            "write_mode": write_mode,
            "target_sheet": p.get("target_sheet"),
            "source_sheet": p.get("source_sheet"),
            "optional_paths_metadata": _sanitize_paths_metadata(p.get("optional_paths_metadata")),
            "column_mappings": clean_maps,
            "constants": list(p.get("constants") or []),
            "filters": list(p.get("filters") or []),
            "control_roles": dict(p.get("control_roles") or {}),
            "period_semantics": dict(p.get("period_semantics") or {}),
            "currency_policy": dict(p.get("currency_policy") or {}),
            "policy_overrides": dict(p.get("policy_overrides") or {}),
        })

    clean_panels.sort(key=lambda item: item["panel_index"])
    unsupported = list(payload.get("unsupported_rules") or [])
    for rule in unsupported:
        if not isinstance(rule, dict) or not rule.get("rule_type") or not rule.get("detail"):
            raise SetValidationError("Each unsupported_rules entry must specify non-empty rule_type and detail.")

    now = _utc_now()
    return {
        "schema_version": TRANSFER_SET_SCHEMA_VERSION,
        "format": TRANSFER_SET_FORMAT,
        "set_id": str(payload.get("set_id") or uuid.uuid4()),
        "set_name": set_name,
        "version": version,
        "description": str(payload.get("description", ""))[:1024],
        "source_edition": payload.get("source_edition") if payload.get("source_edition") in ("excel", "studio") else "studio",
        "is_default": bool(payload.get("is_default", False)),
        "archived": bool(payload.get("archived", False)),
        "created_at_utc": str(payload.get("created_at_utc") or now),
        "updated_at_utc": str(payload.get("updated_at_utc") or now),
        "last_used_at_utc": payload.get("last_used_at_utc"),
        "unsupported_rules": unsupported,
        "panels": clean_panels,
    }


def make_transfer_set(
    set_name: str,
    panels: list[dict[str, Any]],
    *,
    description: str = "",
    version: int = 1,
    is_default: bool = False,
    archived: bool = False,
    source_edition: str = "studio",
    unsupported_rules: list[dict[str, Any]] | None = None,
    set_id: str | None = None,
) -> dict[str, Any]:
    """Construct and validate a v2.0.0 TransferSet payload."""
    now = _utc_now()
    raw = {
        "schema_version": TRANSFER_SET_SCHEMA_VERSION,
        "format": TRANSFER_SET_FORMAT,
        "set_id": set_id or str(uuid.uuid4()),
        "set_name": set_name.strip(),
        "version": version,
        "description": description,
        "source_edition": source_edition,
        "is_default": is_default,
        "archived": archived,
        "created_at_utc": now,
        "updated_at_utc": now,
        "last_used_at_utc": None,
        "unsupported_rules": unsupported_rules or [],
        "panels": panels,
    }
    return validate_set_payload(raw)


def check_set_compatibility(
    set_payload: dict[str, Any],
    source_headers: list[str] | None = None,
    target_headers: list[str] | None = None,
    panel_index: int = 1,
) -> dict[str, Any]:
    """Assess portability warnings (multi-panel, unsupported rules, schema drift) without blocking raw inspection."""
    panels = set_payload.get("panels", [])
    panel = next((p for p in panels if p.get("panel_index") == panel_index), panels[0] if panels else {})
    unsupported = list(set_payload.get("unsupported_rules") or [])
    extra_panels = [p.get("panel_index") for p in panels if p.get("panel_index") != panel.get("panel_index")]

    missing_source: list[str] = []
    missing_target: list[str] = []
    if source_headers:
        src_norm = {normalize(h) for h in source_headers}
        for m in panel.get("column_mappings", []):
            sh = m.get("source_header", "")
            if sh and normalize(sh) not in src_norm:
                missing_source.append(sh)
    if target_headers:
        tgt_norm = {normalize(h) for h in target_headers}
        for m in panel.get("column_mappings", []):
            th = m.get("target_header", "")
            if th and normalize(th) not in tgt_norm:
                missing_target.append(th)

    warnings: list[str] = []
    if extra_panels:
        warnings.append(f"Multi-panel set contains additional panels {extra_panels}; Studio executes panel {panel.get('panel_index')} individually while preserving full multi-panel payload.")
    for r in unsupported:
        warnings.append(f"Unsupported rule preserved explicitly [{r.get('rule_type')}]: {r.get('detail')}")
    if missing_source:
        warnings.append(f"Source schema drift — missing columns in active source: {missing_source}")
    if missing_target:
        warnings.append(f"Target schema drift — missing columns in active target: {missing_target}")

    return {
        "compatible_clean": len(missing_source) == 0 and len(missing_target) == 0 and len(unsupported) == 0,
        "multi_panel_count": len(panels),
        "extra_panel_indices": extra_panels,
        "unsupported_rules": unsupported,
        "missing_source_headers": missing_source,
        "missing_target_headers": missing_target,
        "warnings": warnings,
    }


def _upgrade_legacy_control_set(name: str, raw: dict[str, Any]) -> dict[str, Any]:
    """Convert pre-RC3 simple control_sets JSON entries into validated v2 TransferSet payloads."""
    if raw.get("format") == TRANSFER_SET_FORMAT:
        return validate_set_payload(raw)
    panel = {
        "panel_index": 1,
        "profile_name": str(raw.get("profile_name", "")),
        "write_mode": raw.get("write_mode", "append_sheet_bottom"),
        "target_sheet": raw.get("target_sheet"),
        "source_sheet": raw.get("source_sheet"),
        "optional_paths_metadata": _sanitize_paths_metadata(None),
        "column_mappings": list(raw.get("column_mappings") or []),
        "constants": list(raw.get("constants") or []),
        "filters": list(raw.get("filters") or []),
        "control_roles": dict(raw.get("control_roles") or {}),
        "period_semantics": dict(raw.get("period_semantics") or {}),
        "currency_policy": dict(raw.get("currency_policy") or {}),
        "policy_overrides": dict(raw.get("policy_overrides") or {}),
    }
    return make_transfer_set(
        name,
        [panel],
        description=str(raw.get("description", "Migrated legacy set")),
        source_edition="studio",
    )


class TransferSetManager:
    """Manage Reconcilia Transfer Sets in SQLite (via ProfileStore control_sets table) + JSON interchange."""

    def __init__(self, store: ProfileStore) -> None:
        self.store = store

    def _raw_entries(self) -> list[tuple[str, dict[str, Any]]]:
        with self.store._connect() as conn:
            rows = conn.execute("SELECT set_name, payload_json FROM control_sets ORDER BY set_name").fetchall()
        out: list[tuple[str, dict[str, Any]]] = []
        for sname, blob in rows:
            out.append((sname, _upgrade_legacy_control_set(sname, json.loads(blob))))
        return out

    def list_sets(self, search: str = "", include_archived: bool = False) -> list[dict[str, Any]]:
        q = bh(search) if search.strip() else ""
        items: list[dict[str, Any]] = []
        for _, obj in self._raw_entries():
            if not include_archived and obj.get("archived"):
                continue
            if q and q not in bh(obj["set_name"]) and q not in bh(obj.get("description", "")):
                continue
            items.append(obj)
        items.sort(key=lambda x: (not bool(x.get("is_default")), bh(x["set_name"])))
        return items

    def recent_sets(self, limit: int = 5) -> list[dict[str, Any]]:
        used = [s for s in self.list_sets(include_archived=False) if s.get("last_used_at_utc")]
        used.sort(key=lambda x: str(x.get("last_used_at_utc") or ""), reverse=True)
        return used[:limit]

    def get_set(self, set_name: str) -> dict[str, Any] | None:
        raw = self.store.load_set(set_name)
        if raw is None:
            return None
        return _upgrade_legacy_control_set(set_name, raw)

    def get_default_set(self) -> dict[str, Any] | None:
        for item in self.list_sets(include_archived=False):
            if item.get("is_default"):
                return item
        return None

    def save_set(
        self,
        payload: dict[str, Any],
        *,
        overwrite: bool = False,
        bump_version: bool = False,
    ) -> dict[str, Any]:
        clean = validate_set_payload(payload)
        existing = self.get_set(clean["set_name"])
        if existing is not None:
            if not overwrite:
                raise SetConflictError(f"Set '{clean['set_name']}' already exists (version {existing['version']}).")
            if bump_version:
                clean["version"] = existing["version"] + 1
            clean["created_at_utc"] = existing["created_at_utc"]
        clean["updated_at_utc"] = _utc_now()
        if clean.get("is_default"):
            self._clear_other_defaults(clean["set_name"])
        self.store.save_set(clean["set_name"], clean)
        return clean

    def _clear_other_defaults(self, keep_name: str) -> None:
        for sname, obj in self._raw_entries():
            if sname != keep_name and obj.get("is_default"):
                obj["is_default"] = False
                self.store.save_set(sname, obj)

    def mark_used(self, set_name: str) -> dict[str, Any] | None:
        obj = self.get_set(set_name)
        if not obj:
            return None
        obj["last_used_at_utc"] = _utc_now()
        self.store.save_set(set_name, obj)
        return obj

    def duplicate_set(self, source_name: str, new_name: str) -> dict[str, Any]:
        src = self.get_set(source_name)
        if not src:
            raise SetValidationError(f"Source set '{source_name}' not found.")
        copy_obj = json.loads(json.dumps(src))
        copy_obj["set_id"] = str(uuid.uuid4())
        copy_obj["set_name"] = new_name.strip()
        copy_obj["version"] = 1
        copy_obj["is_default"] = False
        copy_obj["archived"] = False
        copy_obj["created_at_utc"] = _utc_now()
        copy_obj["updated_at_utc"] = _utc_now()
        copy_obj["last_used_at_utc"] = None
        return self.save_set(copy_obj, overwrite=False)

    def rename_set(self, old_name: str, new_name: str) -> dict[str, Any]:
        clean_new = new_name.strip()
        if not clean_new:
            raise SetValidationError("New set name cannot be empty.")
        src = self.get_set(old_name)
        if not src:
            raise SetValidationError(f"Set '{old_name}' not found.")
        if clean_new != old_name and self.get_set(clean_new) is not None:
            raise SetConflictError(f"Target set name '{clean_new}' already exists.")
        src["set_name"] = clean_new
        src["updated_at_utc"] = _utc_now()
        self.store.save_set(clean_new, src)
        if clean_new != old_name:
            self.delete_set(old_name)
        return src

    def set_default(self, set_name: str, is_default: bool = True) -> dict[str, Any]:
        obj = self.get_set(set_name)
        if not obj:
            raise SetValidationError(f"Set '{set_name}' not found.")
        if is_default:
            self._clear_other_defaults(set_name)
        obj["is_default"] = is_default
        obj["archived"] = False if is_default else obj["archived"]
        obj["updated_at_utc"] = _utc_now()
        self.store.save_set(set_name, obj)
        return obj

    def archive_set(self, set_name: str, archived: bool = True) -> dict[str, Any]:
        obj = self.get_set(set_name)
        if not obj:
            raise SetValidationError(f"Set '{set_name}' not found.")
        obj["archived"] = archived
        if archived:
            obj["is_default"] = False
        obj["updated_at_utc"] = _utc_now()
        self.store.save_set(set_name, obj)
        return obj

    def delete_set(self, set_name: str) -> bool:
        with self.store._connect() as conn:
            cur = conn.execute("DELETE FROM control_sets WHERE set_name = ?", (set_name,))
            return cur.rowcount > 0

    def export_set_file(self, set_name: str, dest_path: str | Path) -> Path:
        obj = self.get_set(set_name)
        if not obj:
            raise SetValidationError(f"Set '{set_name}' not found.")
        clean = validate_set_payload(obj)
        p = local_write_path(Path(dest_path))
        p.parent.mkdir(parents=True, exist_ok=True)
        p.write_text(json.dumps(clean, ensure_ascii=False, indent=2), encoding="utf-8")
        return p

    def preview_import_file(self, src_path: str | Path) -> dict[str, Any]:
        p = Path(src_path)
        try:
            raw = json.loads(p.read_text(encoding="utf-8-sig"))
        except Exception as exc:
            raise SetValidationError(f"Malformed set JSON in {p.name}: {exc}") from exc
        clean = validate_set_payload(raw)
        existing = self.get_set(clean["set_name"])
        return {
            "payload": clean,
            "conflict": existing is not None,
            "existing_version": existing["version"] if existing else None,
            "compatibility": check_set_compatibility(clean),
        }

    def import_set_file(
        self,
        src_path: str | Path,
        *,
        conflict_mode: str = "error",
        rename_to: str | None = None,
    ) -> dict[str, Any]:
        prev = self.preview_import_file(src_path)
        payload = prev["payload"]
        if rename_to and rename_to.strip():
            payload["set_name"] = rename_to.strip()
        existing = self.get_set(payload["set_name"])
        if existing is not None:
            if conflict_mode == "overwrite":
                return self.save_set(payload, overwrite=True, bump_version=True)
            if conflict_mode == "rename":
                suffix = 2
                base = payload["set_name"]
                while self.get_set(f"{base} (v{suffix})") is not None:
                    suffix += 1
                payload["set_name"] = f"{base} (v{suffix})"
                payload["is_default"] = False
                return self.save_set(payload, overwrite=False)
            raise SetConflictError(
                f"Set '{payload['set_name']}' already exists (version {existing['version']}). Use overwrite or rename."
            )
        return self.save_set(payload, overwrite=False)

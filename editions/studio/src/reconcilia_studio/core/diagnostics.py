"""Structured diagnostics, sanitized logging, and non-destructive local health checks."""
from __future__ import annotations

import datetime as dt
import json
import platform
import re
import sys
import tempfile
from dataclasses import dataclass, field
from pathlib import Path, PurePosixPath
from typing import Any

from .. import __version__

_WIN_USER_PATH_RE = re.compile(r"(?i)([A-Za-z]:\\" + r"Users\\)[^\\/\r\n]+")
_POSIX_USER_PATH_RE = re.compile(r"(/" + r"Users/|/" + r"home/)[^/\r\n]+")
_CONTROL_CHARS_RE = re.compile(r"[\x00-\x08\x0b\x0c\x0e-\x1f]")

STAGES = frozenset({
    "file_discovery",
    "workbook_reading",
    "worksheet_discovery",
    "schema_inference",
    "mapping",
    "data_validation",
    "preflight",
    "transfer",
    "reconciliation",
    "analytics",
    "recovery_undo",
})

SEVERITIES = frozenset({
    "auto_resolved",
    "warning",
    "resolution_available",
    "blocking",
    "unexpected",
})


def _utc_now() -> str:
    return dt.datetime.now(dt.timezone.utc).strftime("%Y-%m-%dT%H:%M:%SZ")


def _safe_basename(path_or_name: str | Path | None) -> str:
    """Return filename basename across both Windows backslashes and POSIX forward slashes."""
    if not path_or_name:
        return ""
    norm = str(path_or_name).replace("\\", "/")
    return PurePosixPath(norm).name


def sanitize_diagnostic_text(text: str | None) -> str:
    """Strip control characters and local OS username paths from diagnostic strings."""
    if not text:
        return ""
    cleaned = _CONTROL_CHARS_RE.sub(" ", str(text))
    cleaned = _WIN_USER_PATH_RE.sub(r"<USER_HOME>", cleaned)
    cleaned = _POSIX_USER_PATH_RE.sub(r"<USER_HOME>", cleaned)
    return cleaned.strip()[:1200]


@dataclass
class DiagnosticFinding:
    """Structured finding produced during ingestion, discovery, preflight, transfer, or analytics."""

    stage: str
    severity: str
    category: str
    role: str = "source"
    workbook_name: str = ""
    worksheet_name: str | None = None
    column_name: str | None = None
    column_index: int | None = None
    cell_refs: list[str] = field(default_factory=list)
    row_indices: list[int] = field(default_factory=list)
    expected_type: str | None = None
    detected_type: str | None = None
    affected_count: int = 0
    auto_recovered: bool = False
    data_modified: bool = False
    title_key: str = ""
    summary_key: str = ""
    summary_params: dict[str, Any] = field(default_factory=dict)
    recommended_actions: list[str] = field(default_factory=list)
    sample_preview: list[dict[str, str]] = field(default_factory=list)
    technical_detail: str = ""
    timestamp_utc: str = field(default_factory=_utc_now)

    def to_dict(self, *, include_preview: bool = True) -> dict[str, Any]:
        payload: dict[str, Any] = {
            "stage": self.stage,
            "severity": self.severity,
            "category": self.category,
            "role": self.role,
            "workbook_name": _safe_basename(self.workbook_name),
            "worksheet_name": self.worksheet_name,
            "column_name": self.column_name,
            "column_index": self.column_index,
            "cell_refs": list(self.cell_refs[:20]),
            "row_indices": list(self.row_indices[:20]),
            "expected_type": self.expected_type,
            "detected_type": self.detected_type,
            "affected_count": int(self.affected_count),
            "auto_recovered": bool(self.auto_recovered),
            "data_modified": bool(self.data_modified),
            "title_key": self.title_key,
            "summary_key": self.summary_key,
            "summary_params": dict(self.summary_params),
            "recommended_actions": list(self.recommended_actions),
            "technical_detail": sanitize_diagnostic_text(self.technical_detail),
            "timestamp_utc": self.timestamp_utc,
        }
        if include_preview:
            payload["sample_preview"] = list(self.sample_preview[:15])
        return payload

    @classmethod
    def from_dict(cls, data: dict[str, Any]) -> "DiagnosticFinding":
        return cls(
            stage=str(data.get("stage", "preflight")),
            severity=str(data.get("severity", "warning")),
            category=str(data.get("category", "unhandled_exception")),
            role=str(data.get("role", "source")),
            workbook_name=str(data.get("workbook_name", "")),
            worksheet_name=data.get("worksheet_name"),
            column_name=data.get("column_name"),
            column_index=data.get("column_index"),
            cell_refs=list(data.get("cell_refs") or [])[:20],
            row_indices=list(data.get("row_indices") or [])[:20],
            expected_type=data.get("expected_type"),
            detected_type=data.get("detected_type"),
            affected_count=int(data.get("affected_count") or 0),
            auto_recovered=bool(data.get("auto_recovered", False)),
            data_modified=bool(data.get("data_modified", False)),
            title_key=str(data.get("title_key", "")),
            summary_key=str(data.get("summary_key", "")),
            summary_params=dict(data.get("summary_params") or {}),
            recommended_actions=list(data.get("recommended_actions") or []),
            sample_preview=list(data.get("sample_preview") or [])[:15],
            technical_detail=sanitize_diagnostic_text(data.get("technical_detail", "")),
            timestamp_utc=str(data.get("timestamp_utc") or _utc_now()),
        )


def finding_from_exception(
    stage: str,
    exc: BaseException,
    *,
    role: str = "workspace",
    workbook_name: str | None = None,
    worksheet_name: str | None = None,
    column_name: str | None = None,
) -> DiagnosticFinding:
    """Convert an unhandled exception cleanly into a structured DiagnosticFinding."""
    raw = sanitize_diagnostic_text(f"{type(exc).__name__}: {exc}")
    low = raw.casefold()
    category = "unhandled_exception"
    severity = "unexpected"
    actions = ["reload_workbook"]
    title_key = "diag_title_unexpected"
    summary_key = "diag_sum_unexpected"
    if isinstance(exc, PermissionError) or "sharing violation" in low or "locked" in low or "permission" in low:
        category = "file_locked"
        severity = "blocking"
        title_key = "diag_title_file_locked"
        summary_key = "diag_sum_file_locked"
    elif "year must be in 1..9999" in low:
        category = "out_of_range_date_serial"
        severity = "resolution_available"
        title_key = "diag_title_out_of_range_date"
        summary_key = "diag_sum_out_of_range_date"
        actions = ["use_numeric_id", "preserve_as_text", "reload_workbook"]
    elif isinstance(exc, FileNotFoundError) or "not found" in low or "does not exist" in low:
        category = "missing_file"
        severity = "blocking"
        title_key = "diag_title_missing_file"
        summary_key = "diag_sum_missing_file"
    elif "sheet" in low and ("missing" in low or "unknown" in low):
        category = "missing_worksheet"
        severity = "blocking"
        title_key = "diag_title_missing_sheet"
        summary_key = "diag_sum_missing_sheet"

    return DiagnosticFinding(
        stage=stage if stage in STAGES else "preflight",
        severity=severity,
        category=category,
        role=role,
        workbook_name=_safe_basename(workbook_name),
        worksheet_name=worksheet_name,
        column_name=column_name,
        affected_count=1 if category != "unhandled_exception" else 0,
        auto_recovered=False,
        data_modified=False,
        title_key=title_key,
        summary_key=summary_key,
        summary_params={
            "workbook": _safe_basename(workbook_name) or "-",
            "sheet": worksheet_name or "-",
            "column": column_name or "-",
        },
        recommended_actions=actions,
        technical_detail=raw,
    )


class DiagnosticLogStore:
    """Bounded local JSONL store for sanitized Studio diagnostics (zero PII or financial cell values)."""

    MAX_FILE_BYTES = 256 * 1024
    MAX_RECORDS = 200

    def __init__(self, workspace_dir: str | Path) -> None:
        self.workspace_dir = Path(workspace_dir)
        self.diag_dir = self.workspace_dir / "diagnostics"
        self.log_path = self.diag_dir / "studio-diagnostics.jsonl"
        self.backup_path = self.diag_dir / "studio-diagnostics.prev.jsonl"

    def _ensure_dir(self) -> None:
        self.diag_dir.mkdir(parents=True, exist_ok=True)

    def _sanitize_record(self, payload: dict[str, Any]) -> dict[str, Any]:
        clean_params: dict[str, Any] = {}
        for k, v in (payload.get("summary_params") or {}).items():
            if k in ("raw_value", "sample_value", "values", "rows"):
                continue
            clean_params[str(k)] = sanitize_diagnostic_text(str(v)) if isinstance(v, str) else v
        return {
            "timestamp_utc": str(payload.get("timestamp_utc") or _utc_now()),
            "stage": str(payload.get("stage", "")),
            "severity": str(payload.get("severity", "")),
            "category": str(payload.get("category", "")),
            "role": str(payload.get("role", "")),
            "workbook_name": _safe_basename(payload.get("workbook_name")),
            "worksheet_name": sanitize_diagnostic_text(payload.get("worksheet_name")),
            "column_name": sanitize_diagnostic_text(payload.get("column_name")),
            "column_index": payload.get("column_index"),
            "cell_refs": list(payload.get("cell_refs") or [])[:10],
            "affected_count": int(payload.get("affected_count") or 0),
            "auto_recovered": bool(payload.get("auto_recovered", False)),
            "data_modified": bool(payload.get("data_modified", False)),
            "summary_params": clean_params,
            "technical_detail": sanitize_diagnostic_text(payload.get("technical_detail", "")),
        }

    def record_finding(self, finding: DiagnosticFinding | dict[str, Any]) -> None:
        raw = finding.to_dict(include_preview=False) if isinstance(finding, DiagnosticFinding) else dict(finding)
        rec = self._sanitize_record(raw)
        try:
            self._ensure_dir()
            if self.log_path.exists() and self.log_path.stat().st_size >= self.MAX_FILE_BYTES:
                if self.backup_path.exists():
                    self.backup_path.unlink(missing_ok=True)
                self.log_path.replace(self.backup_path)
            with self.log_path.open("a", encoding="utf-8") as fh:
                fh.write(json.dumps(rec, ensure_ascii=False) + "\n")
        except OSError:
            pass

    def record_exception(
        self,
        stage: str,
        exc: BaseException,
        *,
        role: str = "workspace",
        workbook_name: str | None = None,
        worksheet_name: str | None = None,
        column_name: str | None = None,
    ) -> DiagnosticFinding:
        finding = finding_from_exception(
            stage,
            exc,
            role=role,
            workbook_name=workbook_name,
            worksheet_name=worksheet_name,
            column_name=column_name,
        )
        self.record_finding(finding)
        return finding

    def list_recent(self, limit: int = 30) -> list[dict[str, Any]]:
        lines: list[str] = []
        for candidate in (self.backup_path, self.log_path):
            if candidate.is_file():
                try:
                    lines.extend(candidate.read_text(encoding="utf-8", errors="replace").splitlines())
                except OSError:
                    continue
        parsed: list[dict[str, Any]] = []
        for ln in lines[-self.MAX_RECORDS :]:
            ln = ln.strip()
            if not ln:
                continue
            try:
                parsed.append(json.loads(ln))
            except json.JSONDecodeError:
                continue
        if limit > 0:
            parsed = parsed[-limit:]
        parsed.reverse()
        return parsed


def _check_dependency(module_name: str, attr_module: str | None = None) -> dict[str, Any]:
    import importlib

    try:
        mod = importlib.import_module(attr_module or module_name)
        ver = str(getattr(mod, "__version__", "installed"))
        return {"name": module_name, "ok": True, "version": ver}
    except Exception as exc:
        return {"name": module_name, "ok": False, "version": sanitize_diagnostic_text(str(exc))}


def run_health_check(workspace_dir: str | Path, engine: Any = None) -> dict[str, Any]:
    """Run a fast, non-destructive local self-check without modifying any user workbooks."""
    ws = Path(workspace_dir)
    deps = [
        _check_dependency("PySide6", "PySide6"),
        _check_dependency("polars", "polars"),
        _check_dependency("fastexcel", "fastexcel"),
        _check_dependency("openpyxl", "openpyxl"),
        _check_dependency("XlsxWriter", "xlsxwriter"),
    ]

    ws_writable = False
    try:
        probe_dir = ws / "diagnostics"
        probe_dir.mkdir(parents=True, exist_ok=True)
        probe_file = probe_dir / ".write_probe"
        probe_file.write_text("ok", encoding="utf-8")
        probe_file.unlink(missing_ok=True)
        ws_writable = True
    except OSError:
        ws_writable = False

    audit_ok = True
    audit_count = 0
    unresolved_count = 0
    if engine is not None:
        try:
            audit_ok, _, audit_count = engine.verify_audit_chain()
        except Exception:
            audit_ok = False
        try:
            txs = engine.list_transactions()
            unresolved_count = sum(
                1
                for tx in txs
                if tx.get("state")
                in (
                    "UNCERTAIN_REQUIRES_RECOVERY",
                    "STAGING_WRITTEN",
                    "COMMITTING",
                    "POST_WRITE_VERIFYING",
                    "ROLLBACK_IN_PROGRESS",
                )
            )
        except Exception:
            unresolved_count = -1

    reader_ok = False
    reader_detail = "not_tested"
    try:
        import openpyxl
        from .readers import read_dataset_bundle

        with tempfile.TemporaryDirectory(prefix="rec_diag_") as tmp:
            probe_xlsx = Path(tmp) / "probe.xlsx"
            wb = openpyxl.Workbook()
            ws_xl = wb.active
            ws_xl.title = "ProbeSheet"
            ws_xl["A1"] = "POLNO"
            ws_xl["B1"] = "TUTAR"
            ws_xl["A2"] = 3299600
            ws_xl["A2"].number_format = "dd.mm.yyyy"
            ws_xl["B2"] = 125.5
            wb.save(probe_xlsx)
            wb.close()
            bundle = read_dataset_bundle(probe_xlsx, "ProbeSheet", role="source")
            recovered = str(bundle.rows[0][0]) if bundle.rows else ""
            reader_ok = recovered == "3299600" and len(bundle.rows) == 1
            reader_detail = "ok" if reader_ok else f"unexpected_recovery:{recovered}"
    except Exception as exc:
        reader_ok = False
        reader_detail = sanitize_diagnostic_text(f"{type(exc).__name__}: {exc}")

    store = DiagnosticLogStore(ws)
    recent_events = store.list_recent(15)
    overall_ok = (
        all(d["ok"] for d in deps)
        and ws_writable
        and audit_ok
        and unresolved_count == 0
        and reader_ok
    )
    return {
        "checked_at_utc": _utc_now(),
        "overall_ok": overall_ok,
        "app_version": __version__,
        "python_version": platform.python_version(),
        "python_executable_name": Path(sys.executable).name,
        "architecture": platform.machine(),
        "os_platform": f"{platform.system()} {platform.release()}",
        "dependencies": deps,
        "workspace_name": ws.name or ".reconcilia-v3",
        "workspace_writable": ws_writable,
        "audit_chain_ok": audit_ok,
        "audit_events_count": audit_count,
        "unresolved_tx_count": unresolved_count,
        "reader_self_test_ok": reader_ok,
        "reader_self_test_detail": reader_detail,
        "recent_events": recent_events,
    }


def format_sanitized_report(health: dict[str, Any], recent_events: list[dict[str, Any]] | None = None) -> str:
    """Format a plain-text sanitized diagnostic report with zero PII or raw cell contents."""
    events = recent_events if recent_events is not None else list(health.get("recent_events") or [])
    lines = [
        "RECONCILIA STUDIO — SANITIZED LOCAL DIAGNOSTIC REPORT",
        "=====================================================",
        f"Generated UTC     : {health.get('checked_at_utc', _utc_now())}",
        f"App Version       : {health.get('app_version', __version__)}",
        f"Python Runtime    : {health.get('python_version', platform.python_version())} ({health.get('architecture', platform.machine())})",
        f"OS Platform       : {health.get('os_platform', platform.system())}",
        f"Overall Health    : {'PASS' if health.get('overall_ok') else 'ATTENTION_REQUIRED'}",
        f"Workspace Name    : {health.get('workspace_name', '.reconcilia')} (writable={health.get('workspace_writable')})",
        f"Audit Chain       : ok={health.get('audit_chain_ok')} (events={health.get('audit_events_count')})",
        f"Unresolved Tx     : {health.get('unresolved_tx_count')}",
        f"Reader Self-Check : ok={health.get('reader_self_test_ok')} ({sanitize_diagnostic_text(str(health.get('reader_self_test_detail', '')))})",
        "",
        "Dependencies:",
    ]
    for dep in health.get("dependencies") or []:
        lines.append(f"  - {dep.get('name')}: ok={dep.get('ok')} ({dep.get('version')})")
    lines.append("")
    lines.append(f"Recent Sanitized Events ({len(events)}):")
    if not events:
        lines.append("  (none)")
    for ev in events[:20]:
        lines.append(
            f"  - [{ev.get('timestamp_utc')}] stage={ev.get('stage')} severity={ev.get('severity')} "
            f"category={ev.get('category')} role={ev.get('role')} workbook={ev.get('workbook_name') or '-'} "
            f"sheet={ev.get('worksheet_name') or '-'} col={ev.get('column_name') or '-'} "
            f"affected={ev.get('affected_count', 0)} auto_recovered={ev.get('auto_recovered', False)}"
        )
        detail = sanitize_diagnostic_text(str(ev.get("technical_detail") or ""))
        if detail:
            lines.append(f"      detail: {detail}")
    return "\n".join(lines) + "\n"

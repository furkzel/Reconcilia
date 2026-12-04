"""Main window wiring the 5+1 Functional Minimalism workspace, Set Library, themes, workers & engines."""
from __future__ import annotations

import threading
import uuid
from decimal import Decimal, InvalidOperation
from pathlib import Path
from typing import Any

from PySide6.QtWidgets import (
    QApplication,
    QHBoxLayout,
    QInputDialog,
    QLabel,
    QListWidget,
    QMainWindow,
    QMessageBox,
    QProgressBar,
    QPushButton,
    QStackedWidget,
    QStatusBar,
    QVBoxLayout,
    QWidget,
)

from ..core import analytics as an_mod
from ..core.profiles import ProfileStore, build_mapping_plan, make_company_profile, suggest_column_mappings
from ..core.readers import df_to_headers_rows, read_dataset_df
from ..core.sets import SetConflictError, SetValidationError, TransferSetManager, check_set_compatibility, make_transfer_set
from ..i18n import normalize_lang, t
from ..tx.engine import ReconciliaTxEngine
from .theme import get_stylesheet
from .views import (
    AnalyticsView,
    AuditView,
    FiltersView,
    HistoryView,
    MappingView,
    OverviewView,
    PreflightView,
    RecoveryView,
    SetsView,
    SettingsView,
    SourcesView,
    TransferView,
    TransferWorkspaceView,
)
from .workers import FunctionWorker


class MainWindow(QMainWindow):
    def __init__(self, workspace: str | Path = ".reconcilia", lang: str = "tr", theme: str = "light") -> None:
        super().__init__()
        self.lang = normalize_lang(lang)
        self.theme = "dark" if str(theme).lower() == "dark" else "light"
        self.workspace = Path(workspace)
        self.engine = ReconciliaTxEngine(self.workspace)
        self.profiles = ProfileStore(self.workspace / "profiles.sqlite3")
        self.sets = TransferSetManager(self.profiles)
        self._workers: list[FunctionWorker] = []
        self._cancel_event: threading.Event | None = None
        self._busy = False
        self._last_preflight: dict[str, Any] | None = None

        self.state: dict[str, Any] = {
            "workspace": str(self.workspace),
            "lang": self.lang,
            "theme": self.theme,
            "active_set_name": None,
            "active_set_version": None,
            "source_path": "",
            "source_sheet": None,
            "target_path": "",
            "target_sheet": "Ana",
            "studio_mode": "generate",
            "source_headers": [],
            "target_headers": [],
            "mappings": [],
            "last_tx_id": None,
        }

        self.resize(1240, 780)
        central = QWidget()
        self.setCentralWidget(central)
        outer = QVBoxLayout(central)
        outer.setContentsMargins(10, 10, 10, 10)
        outer.setSpacing(10)

        # Persistent TopBar
        hdr = QHBoxLayout()
        hdr.setSpacing(10)
        self.lbl_title = QLabel()
        self.lbl_title.setObjectName("BannerTitle")
        self.lbl_active_set = QLabel()
        self.lbl_active_set.setObjectName("ActiveSetPill")
        self.lbl_badge = QLabel("OFFLINE • DECIMAL • K01–K30")
        self.lbl_badge.setObjectName("OfflineBadge")
        self.prg_busy = QProgressBar()
        self.prg_busy.setRange(0, 0)
        self.prg_busy.setFixedWidth(110)
        self.prg_busy.setVisible(False)
        self.btn_cancel = QPushButton("İptal")
        self.btn_cancel.setEnabled(False)
        self.btn_cancel.clicked.connect(self.cancel_active_operation)
        hdr.addWidget(self.lbl_title, 1)
        hdr.addWidget(self.lbl_active_set)
        hdr.addWidget(self.prg_busy)
        hdr.addWidget(self.btn_cancel)
        hdr.addWidget(self.lbl_badge)
        outer.addLayout(hdr)

        # Body: 5+1 NavRail + Stacked primary pages
        body = QHBoxLayout()
        body.setSpacing(12)
        self.nav_rail = QListWidget()
        self.nav_rail.setObjectName("NavRail")
        self.nav_rail.setFixedWidth(220)
        self.stack = QStackedWidget()
        body.addWidget(self.nav_rail)
        body.addWidget(self.stack, 1)
        outer.addLayout(body, 1)

        # Inner operational views (kept as direct attributes for API continuity)
        self.view_sources = SourcesView(self.state, self.start_inspect)
        self.view_mapping = MappingView(self.state, self.run_automap, self.save_profile, self.load_profile)
        self.view_filters = FiltersView(self.state)
        self.view_preflight = PreflightView(self.state, self.start_preflight)
        self.view_transfer = TransferView(self.state, self.start_transfer)
        self.view_audit = AuditView(self.refresh_audit, self.verify_audit)
        self.view_recovery = RecoveryView(self.refresh_transactions, self.start_rollback)

        # Top-level 5+1 workspaces
        self.view_overview = OverviewView(
            self.state,
            on_start_transfer=lambda: self.navigate_to("transfer", step=0),
            on_open_sets=lambda: self.navigate_to("sets"),
            on_resume_recovery=lambda: self.navigate_to("history"),
        )
        self.view_transfer_ws = TransferWorkspaceView(
            self.view_sources,
            self.view_mapping,
            self.view_filters,
            self.view_preflight,
            self.view_transfer,
        )
        self.view_analytics = AnalyticsView(self.start_analytics)
        self.view_history = HistoryView(self.view_audit, self.view_recovery)
        self.view_sets = SetsView(
            self.state,
            actions={
                "refresh": self.refresh_sets,
                "inspect": self.inspect_set_detail,
                "save_current": self.save_current_set,
                "activate": self.activate_set,
                "import_file": self.import_set_file,
                "export_file": self.export_set_file,
                "set_default": self.set_default_set,
                "duplicate": self.duplicate_set,
                "rename": self.rename_set,
                "bump_version": self.bump_set_version,
                "archive": self.archive_set,
                "delete": self.delete_set,
            },
        )
        self.view_settings = SettingsView(self.state, self.set_language, self.set_theme)

        self._views = [
            self.view_overview,
            self.view_transfer_ws,
            self.view_analytics,
            self.view_history,
            self.view_sets,
            self.view_settings,
        ]
        for v in self._views:
            self.stack.addWidget(v)

        # Invalidate prior preflight approval when inputs change
        self.view_sources.ed_source.textChanged.connect(self._on_inputs_mutated)
        self.view_sources.ed_target.textChanged.connect(self._on_inputs_mutated)
        self.view_sources.ed_tgt_sheet.textChanged.connect(self._on_inputs_mutated)
        self.view_sources.cmb_mode.currentIndexChanged.connect(self._on_inputs_mutated)
        self.view_filters.ed_filter_col.textChanged.connect(self._on_inputs_mutated)
        self.view_filters.ed_filter_expr.textChanged.connect(self._on_inputs_mutated)
        self.view_filters.ed_tol.textChanged.connect(self._on_inputs_mutated)
        self.view_filters.ed_period.textChanged.connect(self._on_inputs_mutated)

        self.nav_rail.currentRowChanged.connect(self.stack.setCurrentIndex)
        self.setStatusBar(QStatusBar())
        self.set_theme(self.theme)
        self.retranslate_ui()
        self.nav_rail.setCurrentRow(0)

        # Auto-load default set if persisted
        default_set = self.sets.get_default_set()
        if default_set:
            self.activate_set(default_set["set_name"])

        self.refresh_audit()
        self.refresh_transactions()
        self.refresh_sets()
        self._refresh_overview()

    def navigate_to(self, section: str, step: int | None = None) -> None:
        order = {"overview": 0, "transfer": 1, "analytics": 2, "history": 3, "sets": 4, "settings": 5}
        idx = order.get(section, 0)
        self.nav_rail.setCurrentRow(idx)
        if section == "transfer" and step is not None:
            self.view_transfer_ws.set_step(step)

    def _on_inputs_mutated(self, *_args: Any) -> None:
        self._invalidate_preflight()

    def _invalidate_preflight(self) -> None:
        self.state["last_tx_id"] = None
        self._last_preflight = None

    def set_theme(self, theme: str) -> None:
        self.theme = "dark" if str(theme).lower() == "dark" else "light"
        self.state["theme"] = self.theme
        qss = get_stylesheet(self.theme)
        self.setStyleSheet(qss)
        app = QApplication.instance()
        if app is not None:
            app.setStyleSheet(qss)
        self.view_analytics.set_theme(self.theme)
        self.view_settings.set_theme_value(self.theme)

    def _set_busy(self, busy: bool, message: str = "") -> None:
        self._busy = busy
        self.prg_busy.setVisible(busy)
        self.btn_cancel.setEnabled(busy)
        for btn in (
            self.view_sources.btn_inspect,
            self.view_preflight.btn_preflight,
            self.view_transfer.btn_transfer,
            self.view_recovery.btn_rollback,
            self.view_analytics.btn_run,
        ):
            btn.setEnabled(not busy)
        if message:
            self.statusBar().showMessage(message)
        elif not busy:
            self.statusBar().showMessage(t("lbl_status_ready", self.lang))

    def cancel_active_operation(self) -> None:
        if self._cancel_event is not None:
            self._cancel_event.set()
        for w in list(self._workers):
            w.requestInterruption()
        self.statusBar().showMessage("İptal isteniyor..." if self.lang == "tr" else "Cancelling...")

    def _run_async(self, fn: Any, on_ok: Any, *args: Any, pass_cancel_event: bool = False, **kwargs: Any) -> None:
        if self._busy:
            return
        cancel_ev = threading.Event()
        self._cancel_event = cancel_ev
        self._set_busy(True, "Çalışıyor..." if self.lang == "tr" else "Working...")
        if pass_cancel_event:
            kwargs["cancel_event"] = cancel_ev
        w = FunctionWorker(fn, *args, **kwargs)
        self._workers.append(w)

        def _cleanup() -> None:
            if w in self._workers:
                self._workers.remove(w)
            if not self._workers:
                self._cancel_event = None
                self._set_busy(False)

        def _on_ok(payload: Any) -> None:
            on_ok(payload)

        def _on_err(err: str) -> None:
            self.statusBar().showMessage(err)
            if self.isVisible():
                QMessageBox.warning(self, "Reconcilia Studio", err)

        w.finished_ok.connect(_on_ok)
        w.failed.connect(_on_err)
        w.finished.connect(_cleanup)
        w.start()

    def set_language(self, lang: str) -> None:
        self.lang = normalize_lang(lang)
        self.state["lang"] = self.lang
        self.retranslate_ui()

    def retranslate_ui(self) -> None:
        self.setWindowTitle(t("app_title", self.lang))
        self.lbl_title.setText(t("app_title", self.lang))
        nav_keys = [
            "nav_overview",
            "nav_transfer_ws",
            "nav_analytics",
            "nav_history",
            "nav_sets",
            "nav_settings_diag",
        ]
        cur_row = max(0, self.nav_rail.currentRow())
        self.nav_rail.blockSignals(True)
        self.nav_rail.clear()
        for k in nav_keys:
            self.nav_rail.addItem(t(k, self.lang))
        self.nav_rail.setCurrentRow(min(cur_row, len(nav_keys) - 1))
        self.nav_rail.blockSignals(False)

        for v in (
            self.view_overview,
            self.view_sources,
            self.view_mapping,
            self.view_filters,
            self.view_preflight,
            self.view_transfer,
            self.view_transfer_ws,
            self.view_analytics,
            self.view_audit,
            self.view_recovery,
            self.view_history,
            self.view_sets,
            self.view_settings,
        ):
            v.retranslate_ui(self.lang)

        self._update_active_set_pill()
        self.btn_cancel.setText("İptal" if self.lang == "tr" else "Cancel")
        self.statusBar().showMessage(t("lbl_status_ready", self.lang))
        self._refresh_overview()

    def _update_active_set_pill(self) -> None:
        name = self.state.get("active_set_name")
        ver = self.state.get("active_set_version")
        if name:
            prefix = "Aktif Set" if self.lang == "tr" else "Active Set"
            self.lbl_active_set.setText(f"{prefix}: {name} (v{ver or 1})")
        else:
            self.lbl_active_set.setText(t("lbl_active_set_none", self.lang))

    def _refresh_overview(self) -> None:
        txs = self.engine.list_transactions()
        unresolved = sum(1 for tx in txs if tx.get("state") in ("COMMIT_PREPARED", "ROLLBACK_STARTED", "RECOVERY_REQUIRED"))
        active_name = self.state.get("active_set_name")
        active_set = self.sets.get_set(active_name) if active_name else None
        self.view_overview.refresh_dashboard(
            active_set=active_set,
            period_cfg=self.view_filters.collect_settings(),
            transactions=txs,
            last_preflight=self._last_preflight,
            unresolved_count=unresolved,
        )
        self.view_history.set_unresolved_count(unresolved)

    # ------------------------------------------------------------------
    # Transfer Set Library Integration
    # ------------------------------------------------------------------
    def _build_panel_payload_from_state(self) -> dict[str, Any]:
        cfg = self.view_filters.collect_settings()
        mappings_in = self.state.get("mappings") or []
        col_maps = [
            {
                "source_header": str(m.get("source_header_normalized") or m.get("source_header") or ""),
                "target_header": str(m.get("target_header_normalized") or m.get("target_header") or ""),
                "transfer_mode": m.get("transfer_mode", "value"),
                "preserve_text_code": bool(m.get("preserve_text_code", False)),
                "filter_expression": m.get("filter_expression"),
            }
            for m in mappings_in
            if (m.get("source_header_normalized") or m.get("source_header")) and (m.get("target_header_normalized") or m.get("target_header"))
        ]
        return {
            "panel_index": 1,
            "profile_name": self.state.get("active_set_name") or "Panel1",
            "write_mode": "patch_existing_range" if self.state.get("studio_mode") == "preserve_update" else "append_sheet_bottom",
            "target_sheet": self.state.get("target_sheet") or "Ana",
            "source_sheet": self.state.get("source_sheet"),
            "optional_paths_metadata": {
                "source_name": Path(str(self.state.get("source_path") or "")).name if self.state.get("source_path") else None,
                "target_name": Path(str(self.state.get("target_path") or "")).name if self.state.get("target_path") else None,
            },
            "column_mappings": col_maps,
            "constants": [{"target_header": "__K7_TOLERANS__", "value": str(cfg.get("tolerance", "0.01"))}],
            "filters": cfg.get("filters") or [],
            "period_semantics": cfg.get("period_semantics") or {},
            "policy_overrides": {"K7_TOLERANS": str(cfg.get("tolerance", "0.01"))},
        }

    def refresh_sets(self) -> None:
        search = self.view_sets.ed_search.text().strip()
        inc_arch = self.view_sets.chk_archived.isChecked()
        items = self.sets.list_sets(search=search, include_archived=inc_arch)
        recent = self.sets.recent_sets(limit=5)
        self.view_sets.set_library_data(items, recent, active_name=str(self.state.get("active_set_name") or ""))

    def inspect_set_detail(self, name: str) -> dict[str, Any] | None:
        payload = self.sets.get_set(name)
        if not payload:
            return None
        compat = check_set_compatibility(
            payload,
            source_headers=self.state.get("source_headers") or None,
            target_headers=self.state.get("target_headers") or None,
        )
        return {"payload": payload, "compatibility": compat}

    def save_current_set(self, name: str, description: str = "") -> dict[str, Any]:
        panel = self._build_panel_payload_from_state()
        existing = self.sets.get_set(name)
        ver = (int(existing.get("version", 1)) + 1) if existing else 1
        payload = make_transfer_set(
            name,
            [panel],
            description=description,
            version=ver,
            is_default=bool(existing.get("is_default", False)) if existing else False,
            source_edition="studio",
            set_id=existing.get("set_id") if existing else None,
        )
        saved = self.sets.save_set(payload, overwrite=True, bump_version=False)
        self.state["active_set_name"] = saved["set_name"]
        self.state["active_set_version"] = saved["version"]
        self._update_active_set_pill()
        self.refresh_sets()
        self._refresh_overview()
        return saved

    def activate_set(self, name: str) -> dict[str, Any] | None:
        payload = self.sets.get_set(name)
        if not payload:
            return None
        self._invalidate_preflight()
        panel = (payload.get("panels") or [{}])[0]

        src_hdrs = self.state.get("source_headers", [])
        tgt_hdrs = self.state.get("target_headers", []) or list(src_hdrs)
        src_lookup = {h.upper(): i + 1 for i, h in enumerate(src_hdrs)}
        tgt_lookup = {h.upper(): i + 1 for i, h in enumerate(tgt_hdrs)}
        restored: list[dict[str, Any]] = []
        for idx, m in enumerate(panel.get("column_mappings") or [], 1):
            sh = str(m.get("source_header", "")).strip()
            th = str(m.get("target_header", "")).strip()
            if not sh or not th:
                continue
            restored.append({
                "source_col_index": src_lookup.get(sh.upper(), idx),
                "source_header_normalized": sh,
                "target_col_index": tgt_lookup.get(th.upper(), idx),
                "target_header_normalized": th,
                "transfer_mode": m.get("transfer_mode", "value"),
                "preserve_text_code": bool(m.get("preserve_text_code", any(k in sh.upper() for k in ("POL", "TC", "VKN", "NO", "KOD", "ID")))),
                "approval_state": "approved_exact",
                "confidence_score": 1.0,
            })
        if restored:
            self.state["mappings"] = restored
        if panel.get("target_sheet"):
            self.state["target_sheet"] = panel["target_sheet"]
            self.view_sources.ed_tgt_sheet.setText(str(panel["target_sheet"]))
        if panel.get("write_mode") == "patch_existing_range":
            self.state["studio_mode"] = "preserve_update"
        else:
            self.state["studio_mode"] = "generate"

        self.view_filters.apply_profile({
            "filters": panel.get("filters") or [],
            "constants": panel.get("constants") or [],
        })
        self.view_mapping.refresh_mappings(self.state.get("mappings", []), self.profiles.list_profiles())
        self.sets.mark_used(name)
        self.state["active_set_name"] = payload["set_name"]
        self.state["active_set_version"] = payload.get("version", 1)
        self._update_active_set_pill()
        self.refresh_sets()
        self._refresh_overview()
        self.statusBar().showMessage(f"Activated set {payload['set_name']} (v{payload.get('version', 1)})")
        return payload

    def import_set_file(self, src_path: Path | str, conflict_mode: str = "error", rename_to: str | None = None) -> dict[str, Any] | None:
        try:
            saved = self.sets.import_set_file(src_path, conflict_mode=conflict_mode, rename_to=rename_to)
        except SetConflictError as exc:
            if self.isVisible() and conflict_mode == "error":
                new_name, ok = QInputDialog.getText(
                    self,
                    "Set Conflict",
                    f"{exc}\nEnter a new name (leave blank to cancel):",
                )
                if ok and new_name.strip():
                    saved = self.sets.import_set_file(src_path, conflict_mode="rename", rename_to=new_name.strip())
                else:
                    return None
            else:
                raise
        except SetValidationError as exc:
            if self.isVisible():
                QMessageBox.warning(self, "Invalid Transfer Set", str(exc))
                return None
            raise
        self.refresh_sets()
        self._refresh_overview()
        return saved

    def export_set_file(self, name: str, dest_path: Path | str) -> Path:
        return self.sets.export_set_file(name, dest_path)

    def set_default_set(self, name: str) -> None:
        self.sets.set_default(name, True)
        self.refresh_sets()
        self._refresh_overview()

    def duplicate_set(self, src_name: str, new_name: str) -> dict[str, Any]:
        res = self.sets.duplicate_set(src_name, new_name)
        self.refresh_sets()
        return res

    def rename_set(self, old_name: str, new_name: str) -> dict[str, Any]:
        res = self.sets.rename_set(old_name, new_name)
        if self.state.get("active_set_name") == old_name:
            self.state["active_set_name"] = new_name
            self._update_active_set_pill()
        self.refresh_sets()
        return res

    def bump_set_version(self, name: str) -> dict[str, Any] | None:
        cur = self.sets.get_set(name)
        if not cur:
            return None
        saved = self.sets.save_set(cur, overwrite=True, bump_version=True)
        if self.state.get("active_set_name") == name:
            self.state["active_set_version"] = saved["version"]
            self._update_active_set_pill()
        self.refresh_sets()
        self._refresh_overview()
        return saved

    def archive_set(self, name: str, archived: bool = True) -> dict[str, Any]:
        res = self.sets.archive_set(name, archived)
        self.refresh_sets()
        return res

    def delete_set(self, name: str) -> bool:
        deleted = self.sets.delete_set(name)
        if deleted and self.state.get("active_set_name") == name:
            self.state["active_set_name"] = None
            self.state["active_set_version"] = None
            self._update_active_set_pill()
        self.refresh_sets()
        self._refresh_overview()
        return deleted

    # ------------------------------------------------------------------
    # Core Inspect -> Map -> Preflight -> Transfer -> Audit -> Analytics
    # ------------------------------------------------------------------
    def _sync_sources_state(self) -> None:
        if self.view_sources.ed_source.text().strip():
            self.state["source_path"] = self.view_sources.ed_source.text().strip()
        if self.view_sources.cmb_src_sheet.currentText().strip():
            self.state["source_sheet"] = self.view_sources.cmb_src_sheet.currentText().strip()
        if self.view_sources.ed_target.text().strip():
            self.state["target_path"] = self.view_sources.ed_target.text().strip()
        if self.view_sources.ed_tgt_sheet.text().strip():
            self.state["target_sheet"] = self.view_sources.ed_tgt_sheet.text().strip()
        mode_val = self.view_sources.cmb_mode.currentData()
        if mode_val:
            self.state["studio_mode"] = mode_val

    def _current_plan(self) -> dict[str, Any]:
        cfg = self.view_filters.collect_settings()
        return build_mapping_plan(
            source_workbook_id=str(uuid.uuid4()),
            target_workbook_id=str(uuid.uuid4()),
            write_mode="patch_existing_range" if self.state["studio_mode"] == "preserve_update" else "append_sheet_bottom",
            column_mappings=self.state.get("mappings", []),
            filters=cfg["filters"],
            period_semantics=cfg["period_semantics"],
        )

    def _apply_inspect_result(self, res: dict[str, Any]) -> None:
        self._invalidate_preflight()
        self.state["source_headers"] = res.get("preview_headers", [])
        self.view_sources.apply_inspection(res)
        self.view_analytics.set_headers(self.state["source_headers"])
        if not self.state.get("active_set_name"):
            self.run_automap()
        self.refresh_audit()
        self._refresh_overview()

    def start_inspect(self) -> None:
        self._sync_sources_state()
        src = self.state.get("source_path")
        if not src:
            return
        self._run_async(
            self.engine.inspect_source,
            self._apply_inspect_result,
            src,
            self.state.get("source_sheet"),
        )

    def run_inspect(self) -> None:
        self._sync_sources_state()
        src = self.state.get("source_path")
        if not src:
            return
        res = self.engine.inspect_source(src, self.state.get("source_sheet"))
        self._apply_inspect_result(res)

    def run_automap(self) -> None:
        self._invalidate_preflight()
        src_hdrs = self.state.get("source_headers", [])
        tgt = self.state.get("target_path")
        if tgt and Path(tgt).is_file():
            t_df, _ = read_dataset_df(tgt, self.state.get("target_sheet"))
            tgt_hdrs = [str(c) for c in t_df.columns]
        else:
            tgt_hdrs = list(src_hdrs)
        self.state["target_headers"] = tgt_hdrs
        mappings = suggest_column_mappings(src_hdrs, tgt_hdrs)
        for m in mappings:
            m["approval_state"] = "approved_exact"
        self.state["mappings"] = mappings
        self.view_mapping.refresh_mappings(mappings, self.profiles.list_profiles())
        self._refresh_overview()

    def save_profile(self, name: str) -> None:
        cfg = self.view_filters.collect_settings()
        prof = make_company_profile(
            name,
            name.upper()[:10],
            self.state.get("mappings", []),
            {},
            filters=cfg["filters"],
            constants=[{"target_header": "__K7_TOLERANS__", "value": cfg["tolerance"]}],
        )
        self.profiles.save_profile(prof)
        self.view_mapping.refresh_mappings(self.state.get("mappings", []), self.profiles.list_profiles())

    def load_profile(self, name: str) -> None:
        prof = self.profiles.load_profile(name)
        if not prof:
            return
        self._invalidate_preflight()
        src_hdrs = self.state.get("source_headers", [])
        tgt_hdrs = self.state.get("target_headers", []) or list(src_hdrs)
        src_lookup = {h.upper(): i + 1 for i, h in enumerate(src_hdrs)}
        tgt_lookup = {h.upper(): i + 1 for i, h in enumerate(tgt_hdrs)}
        restored: list[dict[str, Any]] = []
        for idx, pair in enumerate(prof.get("mappings") or [], 1):
            sh = str(pair.get("source_header", "")).strip()
            th = str(pair.get("target_header", "")).strip()
            if not sh or not th:
                continue
            restored.append({
                "source_col_index": src_lookup.get(sh.upper(), idx),
                "source_header_normalized": sh,
                "target_col_index": tgt_lookup.get(th.upper(), idx),
                "target_header_normalized": th,
                "transfer_mode": "value",
                "preserve_text_code": any(k in sh.upper() for k in ("POL", "TC", "VKN", "NO", "KOD", "ID")),
                "approval_state": "approved_exact",
                "confidence_score": 1.0,
            })
        if restored:
            self.state["mappings"] = restored
        self.view_filters.apply_profile(prof)
        self.view_mapping.refresh_mappings(self.state.get("mappings", []), self.profiles.list_profiles())
        self._refresh_overview()
        self.statusBar().showMessage(f"Loaded profile {prof['profile_name']}")

    def _preflight_policy(self) -> dict[str, Any]:
        cfg = self.view_filters.collect_settings()
        tol_raw = cfg.get("tolerance", "0.01")
        try:
            tol = float(Decimal(tol_raw))
        except (InvalidOperation, ValueError):
            tol = -1.0
        return {"K7_TOLERANS": tol}

    def _apply_preflight_result(self, res: dict[str, Any]) -> None:
        self.state["last_tx_id"] = res["transaction"]["transaction_id"]
        self._last_preflight = res
        self.view_preflight.apply_preflight(res)
        self.view_transfer_ws.update_preflight_badges(res)
        self.refresh_audit()
        self.refresh_transactions()
        self._refresh_overview()

    def start_preflight(self) -> None:
        self._sync_sources_state()
        src = self.state.get("source_path")
        tgt = self.state.get("target_path")
        if not src or not tgt:
            return
        if not self.state.get("mappings"):
            self.run_automap()
        plan = self._current_plan()
        policy = self._preflight_policy()
        self._run_async(
            self.engine.run_preflight,
            self._apply_preflight_result,
            src,
            tgt,
            plan,
            source_sheet=self.state.get("source_sheet"),
            target_sheet=self.state.get("target_sheet", "Ana"),
            studio_mode=self.state.get("studio_mode", "generate"),
            policy=policy,
        )

    def run_preflight(self) -> None:
        self._sync_sources_state()
        src = self.state.get("source_path")
        tgt = self.state.get("target_path")
        if not src or not tgt:
            return
        if not self.state.get("mappings"):
            self.run_automap()
        plan = self._current_plan()
        res = self.engine.run_preflight(
            src,
            tgt,
            plan,
            source_sheet=self.state.get("source_sheet"),
            target_sheet=self.state.get("target_sheet", "Ana"),
            studio_mode=self.state.get("studio_mode", "generate"),
            policy=self._preflight_policy(),
        )
        self._apply_preflight_result(res)

    def _apply_transfer_result(self, res: dict[str, Any]) -> None:
        self.view_transfer.apply_transfer_result(res)
        self.view_transfer_ws.update_receipt(res)
        self.refresh_audit()
        self.refresh_transactions()
        self._refresh_overview()

    def start_transfer(self, ack_phrase: str) -> None:
        tx_id = self.state.get("last_tx_id")
        if not tx_id:
            self.run_preflight()
            tx_id = self.state.get("last_tx_id")
        if not tx_id:
            return

        def _exec_with_cancel(cancel_event: threading.Event) -> dict[str, Any]:
            return self.engine.execute_transfer(
                tx_id,
                operator_ack_phrase=ack_phrase or None,
                cancel_check=cancel_event.is_set,
            )

        self._run_async(_exec_with_cancel, self._apply_transfer_result, pass_cancel_event=True)

    def run_transfer(self, ack_phrase: str) -> None:
        tx_id = self.state.get("last_tx_id")
        if not tx_id:
            self.run_preflight()
            tx_id = self.state.get("last_tx_id")
        if not tx_id:
            return
        res = self.engine.execute_transfer(tx_id, operator_ack_phrase=ack_phrase or None)
        self._apply_transfer_result(res)

    def _apply_rollback_result(self, res: dict[str, Any]) -> None:
        self.view_recovery.lbl_status.setText(res["transaction"]["state"])
        self.refresh_audit()
        self.refresh_transactions()
        self._refresh_overview()

    def start_rollback(self, tx_id: str) -> None:
        self._run_async(self.engine.rollback_transaction, self._apply_rollback_result, tx_id)

    def run_rollback(self, tx_id: str) -> None:
        res = self.engine.rollback_transaction(tx_id)
        self._apply_rollback_result(res)

    def refresh_audit(self) -> None:
        events = self.engine.list_audit_events()
        self.view_history.set_events(events)

    def verify_audit(self) -> None:
        ok, _, cnt = self.engine.verify_audit_chain()
        msg = t("msg_chain_valid", self.lang) if ok else t("msg_chain_broken", self.lang)
        self.view_audit.set_verify_result(ok, msg, cnt)

    def refresh_transactions(self) -> None:
        txs = self.engine.list_transactions()
        self.view_recovery.set_transactions(txs)
        self._refresh_overview()

    def _compute_analytics(
        self, template_id: str, date_col: str, amount_col: str, dev_col: str = "", key_col: str = ""
    ) -> dict[str, Any]:
        src = self.state.get("source_path")
        if not src:
            if template_id == "A7":
                txs = [
                    {"event_type": "COMMIT_VERIFIED", "undone": tx.get("state") == "ROLLED_BACK_VERIFIED", "rows": tx.get("written_rows", 0)}
                    for tx in self.engine.list_transactions()
                    if tx.get("state") in ("COMMITTED_VERIFIED", "ROLLED_BACK_VERIFIED")
                ]
                return an_mod.a7_transfer_impact(txs)
            if template_id == "A8":
                hist = [
                    {"month": str(ev.get("timestamp_utc", ""))[:7], "control_id": cid, "status": st}
                    for ev in self.engine.list_audit_events(500)
                    for cid, st in (ev.get("control_statuses") or {}).items()
                ]
                return an_mod.a8_control_trend(hist)
            return {}
        df, _ = read_dataset_df(src, self.state.get("source_sheet"))
        headers, rows = df_to_headers_rows(df)
        dicts = [dict(zip(headers, r)) for r in rows]
        dev_use = dev_col or headers[min(2, len(headers) - 1)]
        key_use = key_col or headers[0]
        if template_id == "A1":
            col_schemas: dict[str, dict[str, Any]] = {}
            plan = self.state.get("mapping_plan") or {}
            roles = plan.get("control_roles") or {}
            amt_idx = set(roles.get("amount_cols") or [])
            key_idx = set(roles.get("key_cols") or [])
            for m in plan.get("column_mappings") or []:
                s_idx = m.get("source_col_index")
                if isinstance(s_idx, int) and 1 <= s_idx <= len(headers):
                    hdr_name = headers[s_idx - 1]
                    if s_idx in amt_idx:
                        col_schemas[hdr_name] = {"role": "amount", "preserve_text_code": False}
                    elif s_idx in key_idx or m.get("preserve_text_code"):
                        col_schemas[hdr_name] = {"role": "identifier", "preserve_text_code": True}
            if amount_col and amount_col in headers and amount_col not in col_schemas:
                col_schemas[amount_col] = {"role": "amount", "preserve_text_code": False}
            if key_col and key_col in headers and key_col not in col_schemas:
                col_schemas[key_col] = {"role": "identifier", "preserve_text_code": True}
            return an_mod.a1_profile(headers, rows, column_schemas=col_schemas or None)
        if template_id == "A2":
            return an_mod.a2_mom_zscore(dicts, date_col, amount_col)
        if template_id == "A3":
            return an_mod.a3_breakdown_company(dicts, key_use, headers[min(1, len(headers) - 1)], amount_col)
        if template_id == "A4":
            import datetime as dt
            return an_mod.a4_chain_ladder(dicts, date_col, dev_use, amount_col, dt.date.today(), dt.date.today())
        if template_id == "A5":
            return an_mod.a5_reporting_delay(dicts, date_col, dev_use, key_col=key_use)
        if template_id == "A6":
            return an_mod.a6_large_losses(dicts, key_use, amount_col)
        if template_id == "A7":
            txs = [
                {"event_type": "COMMIT_VERIFIED", "undone": tx.get("state") == "ROLLED_BACK_VERIFIED", "rows": tx.get("written_rows", 0)}
                for tx in self.engine.list_transactions()
                if tx.get("state") in ("COMMITTED_VERIFIED", "ROLLED_BACK_VERIFIED")
            ]
            return an_mod.a7_transfer_impact(txs)
        if template_id == "A8":
            hist = [
                {"month": str(ev.get("timestamp_utc", ""))[:7], "control_id": cid, "status": st}
                for ev in self.engine.list_audit_events(500)
                for cid, st in (ev.get("control_statuses") or {}).items()
            ]
            return an_mod.a8_control_trend(hist)
        if template_id == "A9":
            return an_mod.a9_frequency_severity(dicts, date_col, amount_col, key_col=key_use)
        return an_mod.a1_profile(headers, rows)

    def start_analytics(self, template_id: str, date_col: str, amount_col: str, dev_col: str = "", key_col: str = "") -> None:
        if not self.state.get("source_path") and template_id not in ("A7", "A8"):
            return
        self._run_async(
            self._compute_analytics,
            self.view_analytics.set_result,
            template_id,
            date_col,
            amount_col,
            dev_col,
            key_col,
        )

    def run_analytics(self, template_id: str, date_col: str, amount_col: str, dev_col: str = "", key_col: str = "") -> None:
        out = self._compute_analytics(template_id, date_col, amount_col, dev_col, key_col)
        if out:
            self.view_analytics.set_result(out)

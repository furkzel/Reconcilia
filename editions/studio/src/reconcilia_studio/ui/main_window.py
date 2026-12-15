"""Main window wiring the 5+1 Functional Minimalism workspace, Set Library, themes, workers & engines."""
from __future__ import annotations

import threading
import uuid
from decimal import Decimal, InvalidOperation
from pathlib import Path
from ..workspace import default_workspace
from typing import Any

from PySide6.QtCore import QSettings, Qt, QTimer
from PySide6.QtWidgets import (
    QApplication,
    QDialog,
    QDialogButtonBox,
    QFileDialog,
    QHBoxLayout,
    QInputDialog,
    QLabel,
    QListWidget,
    QMainWindow,
    QMessageBox,
    QProgressBar,
    QPushButton,
    QPlainTextEdit,
    QStackedWidget,
    QStatusBar,
    QTabWidget,
    QTextEdit,
    QVBoxLayout,
    QWidget,
)

from ..core import analytics as an_mod
from ..core.canonical import normalize, parse_decimal_strict, sha256_cjson
from ..core.diagnostics import format_sanitized_report, run_health_check
from ..core.profiles import ProfileStore, build_mapping_plan, make_company_profile, suggest_column_mappings
from ..core.readers import (
    IngestionError,
    WorksheetDiscoveryResult,
    discover_worksheets,
    list_sheets,
    read_dataset_bundle,
    read_dataset_headers,
)
from ..core.sets import SetConflictError, SetValidationError, TransferSetManager, check_set_compatibility, make_transfer_set
from ..i18n import normalize_lang, t
from ..tx.engine import ReconciliaTxEngine, WarningAcknowledgementError
from .column_refs import SOURCE, TARGET, column_label, find_mapping_issues, header_at, issue_text, letter_of, role_headers
from .guided_tour import GuideStepSpec, GuidedWorkflowOverlay
from .resolution import TEXT_AS_ACTION_MODES, Issue, unique_output_path
from .status import operator_error_key
from .theme import get_stylesheet
from .views import (
    AffectedCellsDialog,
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
from .views.resolution_dialogs import CorrectCellsDialog, InterpretColumnDialog
from .workers import FunctionWorker


class MainWindow(QMainWindow):
    def __init__(self, workspace: str | Path = str(default_workspace()), lang: str | None = None, theme: str | None = None) -> None:
        super().__init__()
        self.workspace = Path(workspace)
        self.engine = ReconciliaTxEngine(self.workspace)
        self._preferences = QSettings(str(self.workspace.resolve() / "studio-ui.ini"), QSettings.Format.IniFormat)
        pref_theme = self._preferences.value("theme", "light", type=str)
        self.theme = "dark" if str(theme if theme is not None else pref_theme).lower() == "dark" else "light"
        self.lang = normalize_lang(lang or self._preferences.value("language", "tr", type=str))
        self.profiles = ProfileStore(self.workspace / "profiles.sqlite3")
        self.sets = TransferSetManager(self.profiles)
        self._workers: list[FunctionWorker] = []
        self._bg_workers: list[FunctionWorker] = []
        self._src_discovery_gen = 0
        self._tgt_discovery_gen = 0
        self._last_health_report: str = ""
        self._cancel_event: threading.Event | None = None
        self._discard_cancelled_result = True
        self._busy = False
        self._last_preflight: dict[str, Any] | None = None
        self._preflight_revision: str | None = None
        self._tgt_header_gen = 0
        self._set_panel: dict[str, Any] | None = None
        # Instrumentation for tests/benchmarks: how many heavy preflights actually ran.
        self.preflight_run_count = 0
        self._history_dirty = True
        # Working-data corrections staged in a dialog; they join the plan only through one explicit Apply.
        self._pending_corrections: dict[tuple[int, int], dict[str, Any]] = {}

        self.state: dict[str, Any] = {
            "workspace": str(self.workspace),
            "lang": self.lang,
            "shared_sets_folder": self._preferences.value("shared_sets_folder", "", type=str),
            "theme": self.theme,
            "active_set_name": None,
            "active_set_version": None,
            "active_set_panel": None,
            "source_path": "",
            "source_sheet": None,
            "target_path": "",
            "target_sheet": "Ana",
            "studio_mode": "generate",
            "source_headers": [],
            "target_headers": [],
            "mappings": [],
            "column_overrides": {},
            "cell_corrections": [],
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
        self.lbl_active_set.setMaximumWidth(310)
        self.lbl_active_set.setTextFormat(Qt.TextFormat.PlainText)
        self.btn_guide = QPushButton()
        self.btn_guide.clicked.connect(self.start_guided_tour)
        self.btn_help = QPushButton()
        self.btn_help.clicked.connect(self.show_help)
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
        hdr.addWidget(self.btn_guide)
        hdr.addWidget(self.btn_help)
        outer.addLayout(hdr)

        # Body: 5+1 NavRail + Stacked primary pages
        body = QHBoxLayout()
        body.setSpacing(12)
        self.nav_rail = QListWidget()
        self.nav_rail.setObjectName("NavRail")
        self.nav_rail.setFixedWidth(238)
        self.nav_rail.setHorizontalScrollBarPolicy(Qt.ScrollBarPolicy.ScrollBarAlwaysOff)
        self.stack = QStackedWidget()
        body.addWidget(self.nav_rail)
        body.addWidget(self.stack, 1)
        outer.addLayout(body, 1)

        # Inner operational views (kept as direct attributes for API continuity)
        self.view_sources = SourcesView(self.state, self.start_inspect)
        self.view_mapping = MappingView(self.state, self.run_automap, self.save_profile, self.load_profile)
        self.view_filters = FiltersView(self.state)
        self.view_preflight = PreflightView(self.state, self.start_preflight)
        self.view_transfer = TransferView(self.state, self.confirm_transfer)
        self.view_audit = AuditView(self.refresh_audit, self.verify_audit)
        self.view_recovery = RecoveryView(self.refresh_transactions, self.confirm_rollback)

        # Top-level 5+1 workspaces
        self.view_overview = OverviewView(
            self.state,
            on_start_transfer=lambda: self.navigate_to("transfer", step=0),
            on_open_sets=lambda: self.navigate_to("sets"),
            on_resume_recovery=lambda: self.navigate_to("history"),
            on_undo_last=self.confirm_rollback,
        )
        self.view_transfer_ws = TransferWorkspaceView(
            self.view_sources,
            self.view_mapping,
            self.view_filters,
            self.view_preflight,
            self.view_transfer,
            self.confirm_rollback,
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
        self.view_settings = SettingsView(self.state, self.set_language, self.set_theme, self.set_shared_sets_folder)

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
        self.view_sources.ed_source.textChanged.connect(self._clear_source_inspection)
        self.view_sources.cmb_src_sheet.currentIndexChanged.connect(self._on_inputs_mutated)
        self.view_sources.cmb_src_sheet.currentIndexChanged.connect(self._clear_source_inspection)
        self.view_sources.cmb_src_sheet.activated.connect(self._set_source_sheet_preference)
        self.view_sources.ed_target.textChanged.connect(self._on_inputs_mutated)
        self.view_sources.target_workbook_changed.connect(self._on_target_path_changed)
        self.view_sources.target_sheet_selected.connect(self._on_target_sheet_changed)
        self.view_sources.reload_workbooks_requested.connect(self._reload_workbook_discovery)
        self.view_sources.ed_tgt_sheet.textChanged.connect(self._on_inputs_mutated)
        self.view_sources.cmb_mode.currentIndexChanged.connect(self._on_inputs_mutated)
        self.view_sources.diagnostic_banner.action_requested.connect(
            lambda aid, f: self._handle_diagnostic_action(aid, f, origin="sources")
        )
        self.view_preflight.issue_action_requested.connect(self._handle_issue_action)
        self.view_preflight.corrections_apply_requested.connect(self.apply_pending_corrections)
        self.view_preflight.corrections_discard_requested.connect(self.discard_pending_corrections)
        self.view_preflight.corrections_remove_requested.connect(self.remove_applied_corrections)
        self.view_mapping.override_changed.connect(self._set_column_override)
        self.view_mapping.approve_requested.connect(self.approve_mappings)
        self.view_mapping.column_edit_requested.connect(self._edit_mapping_column)
        self.view_mapping.type_edit_requested.connect(self._edit_mapping_type)
        self.view_mapping.add_mapping_requested.connect(self._add_mapping)
        self.view_mapping.mappings_refreshed.connect(self._sync_amount_choices)
        self.view_preflight.acknowledgements_changed.connect(self._update_approval_button)
        self.view_settings.run_health_check_requested.connect(self.start_health_check)
        self.view_settings.copy_report_requested.connect(self.copy_diagnostic_report)
        self.view_settings.export_report_requested.connect(self.export_diagnostic_report)
        self.view_filters.ed_filter_col.textChanged.connect(self._on_inputs_mutated)
        self.view_filters.ed_filter_expr.textChanged.connect(self._on_inputs_mutated)
        self.view_filters.ed_tol.textChanged.connect(self._on_inputs_mutated)
        self.view_filters.ed_period.textChanged.connect(self._on_inputs_mutated)
        self.view_filters.ed_valuation.textChanged.connect(self._on_inputs_mutated)
        self.view_filters.ed_horizon.textChanged.connect(self._on_inputs_mutated)
        self.view_filters.cmb_kind.currentIndexChanged.connect(self._on_inputs_mutated)
        self.view_filters.cmb_sem.currentIndexChanged.connect(self._on_inputs_mutated)
        self.view_filters.cmb_amount.currentIndexChanged.connect(self._on_inputs_mutated)
        self.view_filters.cmb_currency.currentIndexChanged.connect(self._on_inputs_mutated)

        self.nav_rail.currentRowChanged.connect(self._change_workspace)
        self.setStatusBar(QStatusBar())
        self.guided_tour = GuidedWorkflowOverlay(
            self,
            [
                GuideStepSpec("transfer", 0, "guide_1_title", "guide_1_body", lambda: self.view_sources.ed_source),
                GuideStepSpec("transfer", 0, "guide_2_title", "guide_2_body", lambda: self.view_sources.cmb_tgt_sheet if self.view_sources.cmb_tgt_sheet.isVisible() else self.view_sources.ed_tgt_sheet),
                GuideStepSpec("transfer", 1, "guide_3_title", "guide_3_body", lambda: self.view_mapping.tbl_mappings),
                GuideStepSpec("transfer", 2, "guide_4_title", "guide_4_body", lambda: self.view_preflight.btn_preflight),
                GuideStepSpec("transfer", 3, "guide_5_title", "guide_5_body", lambda: self.view_transfer.btn_transfer),
                GuideStepSpec("transfer", 3, "guide_6_title", "guide_6_body", lambda: self.view_transfer_ws.lbl_rcpt_rows),
                GuideStepSpec("history", None, "guide_7_title", "guide_7_body", lambda: self.view_recovery.btn_rollback),
            ],
            self.navigate_to,
        )
        self.guided_tour.dismissed.connect(self._on_guide_dismissed)
        reduced = str(self._preferences.value("reduced_motion", "false", type=str)).lower() in ("true", "1", "yes")
        self.guided_tour.reduced_motion = reduced
        self.view_settings.chk_reduced_motion.setChecked(reduced)
        self.view_settings.reduced_motion_changed.connect(self.set_reduced_motion)
        self.set_theme(self.theme)
        self.retranslate_ui()
        self.nav_rail.setCurrentRow(0)

        # Auto-load default set if persisted
        default_set = self.sets.get_default_set()
        if default_set:
            self.activate_set(default_set["set_name"])

        # One consolidated startup refresh (recovery state stays visible on the Overview);
        # the audit list is loaded lazily when History is opened.
        self.refresh_transactions()

    def navigate_to(self, section: str, step: int | None = None) -> None:
        order = {"overview": 0, "transfer": 1, "analytics": 2, "history": 3, "sets": 4, "settings": 5}
        idx = order.get(section, 0)
        self.nav_rail.setCurrentRow(idx)
        if section == "transfer" and step is not None:
            self.view_transfer_ws.set_step(step)

    def _change_workspace(self, index: int) -> None:
        self.stack.setCurrentIndex(index)
        if index == 0:
            self._refresh_overview()
        elif index == 3 and self._history_dirty:
            self.refresh_audit()

    def closeEvent(self, event: Any) -> None:  # noqa: N802
        if self._busy:
            if self._cancel_event is not None:
                self.cancel_active_operation()
                self.statusBar().showMessage(t("close_running", self.lang))
            event.ignore()
            return
        for bw in list(self._bg_workers):
            bw.wait(1500)
        super().closeEvent(event)

    def resizeEvent(self, event: Any) -> None:  # noqa: N802
        super().resizeEvent(event)
        if hasattr(self, "guided_tour") and self.guided_tour.isVisible():
            self.guided_tour.reposition()

    def start_guided_tour(self) -> None:
        self.guided_tour.retranslate_ui(self.lang)
        self.guided_tour.start(0)

    def set_reduced_motion(self, enabled: bool) -> None:
        self.guided_tour.reduced_motion = bool(enabled)
        self._preferences.setValue("reduced_motion", "true" if enabled else "false")

    def _on_guide_dismissed(self, _completed: bool) -> None:
        self._preferences.setValue("guide_dismissed", "true")

    def is_guide_dismissed(self) -> bool:
        val = str(self._preferences.value("guide_dismissed", "false", type=str)).strip().lower()
        return val in ("true", "1", "yes")

    def _on_inputs_mutated(self, *_args: Any) -> None:
        self._sync_sources_state()
        self._refresh_preflight_validity()

    def _file_identity(self, path_text: str) -> list[Any]:
        try:
            st = Path(path_text).stat()
            return [path_text, st.st_size, st.st_mtime_ns]
        except (OSError, ValueError):
            return [path_text, None, None]

    def _input_revision(self) -> str:
        """Semantic identity of everything a preflight result depends on (UI staleness only).

        The engine independently re-verifies source/target SHA-256 under the exclusive lock, so this
        identity never authorizes a write; it only decides whether the shown result is still current.
        """
        cfg = self.view_filters.collect_settings()
        mappings = [
            [m.get("source_col_index"), m.get("source_header_normalized"), m.get("target_col_index"),
             m.get("target_header_normalized"), m.get("approval_state"), bool(m.get("preserve_text_code")),
             m.get("expected_data_type")]
            for m in self.state.get("mappings") or []
        ]
        return sha256_cjson({
            "source": self._file_identity(str(self.state.get("source_path") or "")),
            "source_sheet": self.state.get("source_sheet"),
            "target": self._file_identity(str(self.state.get("target_path") or "")),
            "target_sheet": self.state.get("target_sheet"),
            "requested_target_sheet": self.view_sources.ed_tgt_sheet.text().strip(),
            "mode": self.state.get("studio_mode"),
            "mappings": mappings,
            "overrides": dict(sorted((self.state.get("column_overrides") or {}).items())),
            "corrections": list(self.state.get("cell_corrections") or []),
            "cfg": cfg,
            "set": [self.state.get("active_set_name"), self.state.get("active_set_version"), self.state.get("active_set_panel")],
        })

    def _refresh_preflight_validity(self) -> None:
        """Mark (not discard) the shown result stale when a meaningful input differs from its snapshot."""
        if self._last_preflight is None:
            return
        stale = self._input_revision() != self._preflight_revision
        if stale != self.view_preflight.is_stale:
            self.view_preflight.set_stale(stale)
            self.view_transfer_ws.update_preflight_badges(self._last_preflight, stale=stale)
            self._update_approval_button()
            self._refresh_overview()

    def _clear_source_inspection(self) -> None:
        # Corrections quote cells of one specific source sheet; they never survive a source change.
        self._reset_corrections()
        self.state["source_headers"] = []
        self.state["target_headers"] = []
        self.view_sources.clear_inspection()
        if self._set_panel is None:
            self.state["mappings"] = []
            self.view_mapping.refresh_mappings([])

    def _set_source_sheet_preference(self, _index: int) -> None:
        self.view_sources.preferred_source_sheet = self.view_sources.selected_source_sheet()

    def _run_bg_task(self, fn: Any, on_ok: Any, *args: Any, **kwargs: Any) -> None:
        w = FunctionWorker(fn, *args, **kwargs)
        self._bg_workers.append(w)

        def _cleanup() -> None:
            if w in self._bg_workers:
                self._bg_workers.remove(w)

        w.finished_ok.connect(on_ok)
        w.finished.connect(_cleanup)
        w.start()

    def _on_target_path_changed(self, path_str: str) -> None:
        self._tgt_discovery_gen += 1
        gen = self._tgt_discovery_gen
        p_txt = path_str.strip()
        if not p_txt or not Path(p_txt).exists():
            self.view_sources.apply_target_discovery(
                WorksheetDiscoveryResult(path=p_txt, exists=False, readable=False, format_ext=Path(p_txt).suffix.lower())
            )
            return

        def _apply_if_latest(res: WorksheetDiscoveryResult) -> None:
            if gen != self._tgt_discovery_gen:
                return
            self.view_sources.apply_target_discovery(res)
            self._sync_sources_state()
            self._refresh_target_mapping_on_change()

        self._run_bg_task(discover_worksheets, _apply_if_latest, p_txt, role="target")

    def _on_target_sheet_changed(self, _sheet: str) -> None:
        self._sync_sources_state()
        self._refresh_preflight_validity()
        self._refresh_target_mapping_on_change()

    def _reload_workbook_discovery(self) -> None:
        src = self.view_sources.ed_source.text().strip()
        tgt = self.view_sources.ed_target.text().strip()
        if src:
            self._src_discovery_gen += 1
            s_gen = self._src_discovery_gen

            def _apply_src(res: WorksheetDiscoveryResult) -> None:
                if s_gen == self._src_discovery_gen:
                    self.view_sources.apply_source_discovery(res)
                    self._sync_sources_state()

            self._run_bg_task(discover_worksheets, _apply_src, src, role="source")
        if tgt:
            self._on_target_path_changed(tgt)

    def _refresh_target_mapping_on_change(self) -> None:
        """Re-suggest mappings only when the target header row actually changed (read off the UI thread)."""
        if not self.state.get("source_headers") or self.state.get("active_set_name"):
            return
        tgt = self.state.get("target_path")
        tgt_sheet = self.state.get("target_sheet")
        if not (tgt and Path(tgt).is_file() and self.state.get("studio_mode") == "preserve_update" and tgt_sheet):
            return
        self._tgt_header_gen += 1
        gen = self._tgt_header_gen

        def _apply(headers: list[str]) -> None:
            if gen != self._tgt_header_gen or self._busy:
                return
            if list(headers) == list(self.state.get("target_headers") or []) and self.state.get("mappings"):
                return  # harmless discovery refresh: keep the operator's mapping decisions
            self._apply_automap(list(headers))

        self._run_bg_task(read_dataset_headers, _apply, tgt, tgt_sheet)

    def _invalidate_preflight(self) -> None:
        """Discard the current result entirely (consumed approval, new set, explicit reset)."""
        had_preflight = self._last_preflight is not None
        self.state["last_tx_id"] = None
        self._last_preflight = None
        self._preflight_revision = None
        self.view_preflight.clear_preflight()
        self.view_transfer_ws.update_preflight_badges(None)
        self._update_approval_button()
        if had_preflight:
            self._refresh_overview()

    def _transfer_block_reason(self) -> str | None:
        preflight = self._last_preflight or {}
        if not preflight:
            return "preflight_required"
        if not preflight.get("manifest"):
            return "next_action_blocked"
        if self.view_preflight.is_stale or self._input_revision() != self._preflight_revision:
            return "transfer_stale_blocked"
        if self.view_preflight.pending_warning_count():
            return "warn_review_needed"
        return None

    def _update_approval_button(self) -> None:
        preflight = self._last_preflight or {}
        reason = self._transfer_block_reason()
        self.view_transfer.btn_transfer.setEnabled(not self._busy and reason is None)
        self.view_transfer.set_block_reason(None if reason is None else t(reason, self.lang))
        self.view_transfer.setVisible(bool(preflight.get("manifest")) or not self.view_transfer_ws.receipt_transaction)

    def set_theme(self, theme: str) -> None:
        self.theme = "dark" if str(theme).lower() == "dark" else "light"
        self.state["theme"] = self.theme
        self._preferences.setValue("theme", self.theme)
        qss = get_stylesheet(self.theme)
        # One application-level sheet only: a second, identical window-level sheet doubled the polish work of
        # every widget (hundreds of mapping combo boxes). Repaints are deferred until the new sheet is in place.
        app = QApplication.instance()
        target = app if app is not None else self
        if target.styleSheet() != qss:
            self.setUpdatesEnabled(False)
            try:
                target.setStyleSheet(qss)
            finally:
                self.setUpdatesEnabled(True)
        if app is not None and self.styleSheet():
            self.setStyleSheet("")  # drop a stale window-level sheet from older sessions
        self.view_analytics.set_theme(self.theme)
        self.view_settings.set_theme_value(self.theme)

    def _set_busy(self, busy: bool, message: str = "") -> None:
        self._busy = busy
        self.prg_busy.setVisible(busy)
        self.btn_cancel.setEnabled(busy and self._cancel_event is not None)
        self.stack.setEnabled(not busy)
        self._update_approval_button()
        if message:
            self.statusBar().showMessage(message)
        elif not busy and self.statusBar().currentMessage() in (
            t("working", self.lang), t("cancelling", self.lang), t("close_running", self.lang),
        ):
            self.statusBar().showMessage(t("lbl_status_ready", self.lang))

    def cancel_active_operation(self) -> None:
        if self._cancel_event is None:
            return
        self._cancel_event.set()
        if self._discard_cancelled_result:
            for worker in list(self._workers):
                worker.requestInterruption()
        self.statusBar().showMessage(t("cancelling", self.lang))

    def _run_async(
        self, fn: Any, on_ok: Any, *args: Any, pass_cancel_event: bool = False,
        cancellable: bool = True, on_error: Any = None, stage: str = "operation", **kwargs: Any,
    ) -> bool:
        """Run one operator-triggered operation off the UI thread. Re-entrant requests are refused."""
        if self._busy:
            self.statusBar().showMessage(t("working", self.lang))
            return False
        cancel_ev = threading.Event()
        self._cancel_event = cancel_ev if cancellable else None
        self._discard_cancelled_result = not pass_cancel_event
        self._set_busy(True, t("working", self.lang))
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

        def _on_err(error: Exception) -> None:
            if on_error is not None:
                on_error(error)
            if cancel_ev.is_set() and stage in ("preflight", "inspect", "analytics"):
                self.statusBar().showMessage(t("cancelled_no_change", self.lang))
                return
            # Errors are attributed to the stage that actually ran; unrelated results are kept.
            if isinstance(error, IngestionError):
                self._present_inline_finding(error.finding.to_dict(), stage=stage)
            elif isinstance(error, SetValidationError):
                self._show_operation_error(str(error), "localized", modal=False)
            elif isinstance(error, WarningAcknowledgementError):
                self.statusBar().showMessage(t("warn_review_needed", self.lang))
                self.navigate_to("transfer", step=2)
            else:
                recorded = self.engine.diagnostics.record_exception(stage, error)
                self._present_inline_finding(recorded.to_dict(), stage=stage)
                # A modal dialog only where data safety needs an explicit read (writes and undo).
                self._show_operation_error(error, modal=stage in ("transfer", "rollback"))
            if stage in ("transfer", "rollback"):
                self._mark_history_dirty()
                self.refresh_transactions()

        w.finished_ok.connect(_on_ok)
        w.failed.connect(_on_err)
        w.finished.connect(_cleanup)
        w.start()
        return True

    def set_language(self, lang: str) -> None:
        self.lang = normalize_lang(lang)
        self.state["lang"] = self.lang
        self._preferences.setValue("language", self.lang)
        self.retranslate_ui()

    def set_shared_sets_folder(self, folder: str) -> None:
        self.state["shared_sets_folder"] = folder
        self._preferences.setValue("shared_sets_folder", folder)

    def _present_inline_finding(self, finding_dict: dict[str, Any], stage: str = "operation") -> None:
        if stage in ("preflight", "transfer"):
            self.view_preflight.set_diagnostics([finding_dict])
        else:
            self.view_sources.set_diagnostics([finding_dict])
        title = t(str(finding_dict.get("title_key") or "diag_title_unexpected"), self.lang)
        self.statusBar().showMessage(title)

    @staticmethod
    def _physical_override_index(key: str) -> int | None:
        """Source column index of a physical override key ('col:<n>'); None for legacy name keys."""
        if key.startswith("col:") and key[4:].isdigit():
            return int(key[4:])
        return None

    def _set_column_override(self, column_key: str, mode: str) -> None:
        """Store a type choice. Physical keys ('col:<n>', 'target::col:<n>') affect that column only;
        legacy name keys remain supported for old overrides and findings without a column index."""
        overrides = dict(self.state.get("column_overrides") or {})
        if column_key == "*":
            overrides.clear()
        elif mode == "auto":
            overrides.pop(column_key, None)
        else:
            overrides[column_key] = mode
        self.state["column_overrides"] = overrides
        if not column_key.startswith("target::"):
            src_idx = self._physical_override_index(column_key)
            for m in self.state.get("mappings") or []:
                if column_key == "*":
                    hit = True
                elif src_idx is not None:
                    hit = m.get("source_col_index") == src_idx
                else:
                    hit = normalize(str(m.get("source_header_normalized") or "")) == normalize(column_key)
                if hit:
                    self._apply_mapping_type(m, mode)
        self.view_mapping.refresh_mappings(self.state.get("mappings", []), self.profiles.list_profiles())
        self._refresh_preflight_validity()
        self.statusBar().showMessage(t("override_saved_rerun", self.lang))

    @staticmethod
    def _apply_mapping_type(mapping: dict[str, Any], mode: str) -> None:
        if mode in ("numeric_id", "text"):
            mapping["preserve_text_code"] = True
        mapping["expected_data_type"] = None if mode == "auto" else mode

    def _edit_mapping_type(self, row: int, side: str, mode: str) -> None:
        """Per-row type selector: the choice belongs to this mapping's own physical column."""
        mappings = self.state.get("mappings") or []
        if not 0 <= row < len(mappings):
            return
        m = mappings[row]
        overrides = dict(self.state.get("column_overrides") or {})
        if side == TARGET:
            key = f"target::col:{m.get('target_col_index')}"
        else:
            key = f"col:{m.get('source_col_index')}"
            self._apply_mapping_type(m, mode)
        if mode == "auto":
            overrides.pop(key, None)
        else:
            overrides[key] = mode
        self.state["column_overrides"] = overrides
        self.view_mapping.refresh_mappings(mappings, self.profiles.list_profiles())
        self._refresh_preflight_validity()
        self.statusBar().showMessage(t("override_saved_rerun", self.lang))

    def _edit_mapping_column(self, row: int, side: str, col_index: int) -> None:
        """Re-point one mapping row at another physical column (0 on the target side removes the row).

        Only this row changes; other rows keep their content and order. Preflight is marked stale, never run.
        """
        mappings = self.state.get("mappings") or []
        if not 0 <= row < len(mappings):
            return
        m = mappings[row]
        if side == TARGET and col_index == 0:
            del mappings[row]
        else:
            headers = role_headers(self.state, side, mappings)
            hdr = header_at(headers, col_index)
            norm = normalize(hdr) if hdr is not None else ""
            overrides = dict(self.state.get("column_overrides") or {})
            if side == SOURCE:
                m["source_col_index"] = col_index
                m["source_header_normalized"] = norm
                # The type belongs to the physical column now chosen, not to the one that was left behind.
                self._apply_mapping_type(m, overrides.get(f"col:{col_index}", "auto"))
            else:
                m["target_col_index"] = col_index
                m["target_header_normalized"] = norm
            m["approval_state"] = "approved_manual"
            m["confidence_score"] = 1.0
        self.view_mapping.refresh_mappings(mappings, self.profiles.list_profiles())
        self._refresh_preflight_validity()
        self._refresh_overview()

    def _add_mapping(self, source_index: int) -> None:
        """Map a so-far unmapped source column; the target defaults to the same position when free."""
        mappings = self.state.get("mappings")
        if mappings is None:
            mappings = self.state["mappings"] = []
        if any(m.get("source_col_index") == source_index for m in mappings):
            return
        src_headers = role_headers(self.state, SOURCE, mappings)
        tgt_headers = role_headers(self.state, TARGET, mappings)
        used = {m.get("target_col_index") for m in mappings}
        free = [i for i in range(1, len(tgt_headers) + 1) if i not in used]
        target = source_index if source_index in free else (free[0] if free else max(used | {0}) + 1)
        s_hdr = header_at(src_headers, source_index) or ""
        t_hdr = header_at(tgt_headers, target) or ""
        overrides = dict(self.state.get("column_overrides") or {})
        new = {
            "source_col_index": source_index,
            "source_header_normalized": normalize(s_hdr),
            "target_col_index": target,
            "target_header_normalized": normalize(t_hdr),
            "transfer_mode": "value",
            "preserve_text_code": False,
            "approval_state": "approved_manual",
            "confidence_score": 1.0,
        }
        self._apply_mapping_type(new, overrides.get(f"col:{source_index}", "auto"))
        mappings.append(new)
        self.view_mapping.refresh_mappings(mappings, self.profiles.list_profiles())
        self._refresh_preflight_validity()
        self._refresh_overview()

    def _sync_amount_choices(self) -> None:
        """Offer exactly the currently mapped source columns as financial-role candidates."""
        mappings = self.state.get("mappings") or []
        headers = role_headers(self.state, SOURCE, mappings)
        entries: dict[int, tuple[int, str, str]] = {}
        for m in mappings:
            idx = m.get("source_col_index")
            if isinstance(idx, int) and not isinstance(idx, bool) and idx >= 1 and idx not in entries:
                entries[idx] = (
                    idx, column_label(self.state, SOURCE, idx, headers, self.lang),
                    header_at(headers, idx) or str(m.get("source_header_normalized") or ""),
                )
        before = self.view_filters.selected_amount_index()
        self.view_filters.set_mapped_columns([entries[i] for i in sorted(entries)])
        if self.view_filters.selected_amount_index() != before:
            self._refresh_preflight_validity()

    def _handle_diagnostic_action(self, action_id: str, finding: dict[str, Any], *, origin: str = "preflight") -> None:
        col_name = str(finding.get("column_name") or "").strip()
        col_index = finding.get("column_index")
        if action_id == "review_cells":
            dlg = AffectedCellsDialog(finding, self.lang, parent=self)
            dlg.exec()
            return
        if action_id == "reload_workbook":
            # Explicit retry of read-only work: refresh sheet metadata; re-read the source preview only when
            # the operator asked from the Sources step. Heavy preflight is never started automatically.
            self._reload_workbook_discovery()
            if origin != "preflight" and self.state.get("source_path"):
                self.start_inspect()
            else:
                self._refresh_preflight_validity()
                self.statusBar().showMessage(t("override_saved_rerun", self.lang))
            return
        mode_map = {
            "use_numeric_id": "numeric_id",
            "preserve_as_text": "text",
            "interpret_as_date": "date",
        }
        if action_id in mode_map:
            # Scope the type choice to the affected workbook role and *physical* column; the result becomes
            # stale and the operator runs preflight once after making all corrections. The header name is only
            # a fallback for findings that carry no column index (never shared between duplicate headers).
            is_target = str(finding.get("role") or "") == "target"
            if isinstance(col_index, int) and not isinstance(col_index, bool) and col_index >= 1:
                key = f"target::col:{col_index}" if is_target else f"col:{col_index}"
            elif col_name:
                key = f"target::{col_name}" if is_target else col_name
            else:
                return
            self._set_column_override(key, mode_map[action_id])

    # ------------------------------------------------------------------
    # Resolution Center actions (draft edits only; preflight is never started from here)
    # ------------------------------------------------------------------
    def _handle_issue_action(self, action_id: str, issue: Issue) -> None:
        if action_id in ("use_numeric_id", "preserve_as_text", "interpret_as_date", "review_cells", "reload_workbook"):
            finding = dict(issue.finding or {})
            if not finding:
                finding = {"role": issue.role or "source", "column_index": issue.column, "column_name": issue.column_label}
            self._handle_diagnostic_action(action_id, finding, origin="preflight")
        elif action_id in TEXT_AS_ACTION_MODES:
            # Text stored where a number/date is expected: "Decimal"/"Date" convert the valid values, "Text" keeps them.
            column = issue.payload.get("source_col")
            if column:
                self.apply_column_interpretation(int(column), TEXT_AS_ACTION_MODES[action_id])
        elif action_id == "interpret":
            self.open_interpret_dialog(issue)
        elif action_id == "correct_cells":
            self.open_correct_cells_dialog(issue)
        elif action_id == "new_output":
            self.propose_new_output_file()
        elif action_id == "write_new_output":
            self.switch_to_new_output_workbook()
        elif action_id == "remove_corrections":
            self.remove_applied_corrections()
        elif action_id == "open_mapping":
            self.navigate_to("transfer", step=1)
        elif action_id == "choose_amount":
            self.focus_amount_selector()
        elif action_id == "excel_edition":
            box = QMessageBox(QMessageBox.Icon.Information, t("app_name", self.lang), t("res_excel_edition_info", self.lang), parent=self)
            box.setTextFormat(Qt.TextFormat.PlainText)
            box.addButton(t("close", self.lang), QMessageBox.ButtonRole.RejectRole)
            box.exec()

    def focus_amount_selector(self) -> None:
        self.navigate_to("transfer", step=1)
        self.view_transfer_ws.btn_toggle_filters.setChecked(True)
        self.view_filters.cmb_amount.setFocus()
        self.view_transfer_ws.filters_scroll.ensureWidgetVisible(self.view_filters.cmb_amount)

    def _preflight_tx_id(self) -> str | None:
        return ((self._last_preflight or {}).get("transaction") or {}).get("transaction_id")

    def affected_cells_for(self, issue: Issue, limit: int = 200) -> tuple[list[dict[str, Any]], int]:
        """Local-only listing of the cells behind an issue (never exported). Returns (cells, total affected)."""
        tx_id, col = self._preflight_tx_id(), issue.payload.get("source_col")
        total = issue.count
        if not tx_id or not col:
            return [], total
        rows = list(issue.payload.get("rows") or issue.rows)
        if rows:
            return self.engine.affected_cells(tx_id, int(col), rows[:limit], limit=limit), total
        if issue.payload.get("scan") != "decimal":
            return [], total
        read = int(((self._last_preflight or {}).get("transaction", {}).get("preflight_summary") or {}).get("rows_read") or 0)
        found: list[dict[str, Any]] = []
        step = 2000
        last = min(read + 60, 250_000)
        for start in range(1, last + 1, step):
            chunk = list(range(start, min(start + step, last + 1)))
            for cell in self.engine.affected_cells(tx_id, int(col), chunk, limit=len(chunk)):
                text = str(cell.get("value") or "")
                if cell.get("type") == "blank" or not text.strip():
                    continue
                if not parse_decimal_strict(text)[0]:
                    found.append(cell)
            if len(found) >= limit:
                break
        return found[:limit], max(total, len(found))

    def open_interpret_dialog(self, issue: Issue) -> None:
        col = issue.payload.get("source_col")
        if not col:
            return
        cells, total = self.affected_cells_for(issue, limit=10)
        samples: list[tuple[Any, str]] = [(c["source_row"], c["value"]) for c in cells[:10]]
        if not samples:
            samples = [(None, str(v)) for v in (issue.payload.get("samples") or [])[:10]]
        dlg = InterpretColumnDialog(
            issue.column_label, list(issue.payload.get("options") or ["text"]), max(total, issue.count), samples,
            self.lang, preselect=issue.payload.get("preselect"), parent=self,
        )
        if self._exec_dialog(dlg) and dlg.selected_mode():
            self.apply_column_interpretation(int(col), dlg.selected_mode())

    def apply_column_interpretation(self, source_col: int, mode: str) -> None:
        """Set the mapping's ``expected_data_type`` for one physical source column (draft edit, marks stale)."""
        if mode not in ("text", "decimal", "date"):
            return
        self._set_column_override(f"col:{int(source_col)}", mode)
        mode_name = t({"text": "interp_text", "decimal": "override_decimal", "date": "override_date"}[mode], self.lang)
        self.statusBar().showMessage(t("res_interp_done", self.lang, column=letter_of(self.state, SOURCE, int(source_col)), mode=mode_name))

    def open_correct_cells_dialog(self, issue: Issue) -> None:
        cells, total = self.affected_cells_for(issue)
        if not cells:
            self.statusBar().showMessage(t("res_corr_unavailable", self.lang))
            return
        dlg = CorrectCellsDialog(cells, self.lang, total=total, parent=self)
        if self._exec_dialog(dlg):
            self.stage_corrections(dlg.corrections())

    def _sync_corrections_view(self) -> None:
        self.view_preflight.set_corrections_state(len(self._pending_corrections), len(self.state.get("cell_corrections") or []))

    def stage_corrections(self, corrections: list[dict[str, Any]]) -> int:
        """Hold validated corrections as pending; they only reach the plan through apply_pending_corrections."""
        for c in corrections:
            self._pending_corrections[(int(c["source_row"]), int(c["source_col"]))] = dict(c)
        self._sync_corrections_view()
        return len(self._pending_corrections)

    def apply_pending_corrections(self) -> int:
        if not self._pending_corrections:
            return 0
        merged = {(int(c["source_row"]), int(c["source_col"])): c for c in self.state.get("cell_corrections") or []}
        merged.update(self._pending_corrections)
        applied = len(self._pending_corrections)
        self._pending_corrections = {}
        self.state["cell_corrections"] = [merged[k] for k in sorted(merged)]
        self._sync_corrections_view()
        self._refresh_preflight_validity()  # one transition to "results out of date"
        self.statusBar().showMessage(t("res_corr_applied_msg", self.lang, count=applied))
        return applied

    def discard_pending_corrections(self) -> None:
        self._pending_corrections = {}
        self._sync_corrections_view()

    def remove_applied_corrections(self) -> None:
        had = bool(self.state.get("cell_corrections"))
        self._pending_corrections = {}
        self.state["cell_corrections"] = []
        self._sync_corrections_view()
        if had:
            self._refresh_preflight_validity()
            self.statusBar().showMessage(t("res_corr_removed_msg", self.lang))

    def _reset_corrections(self) -> None:
        if self._pending_corrections or self.state.get("cell_corrections"):
            self._pending_corrections = {}
            self.state["cell_corrections"] = []
            self._sync_corrections_view()

    def propose_new_output_file(self) -> Path | None:
        """Switch the output path to a unique, non-existing file next to the chosen one (never overwrites)."""
        current = self.view_sources.ed_target.text().strip()
        if not current:
            return None
        new = unique_output_path(current)
        self.view_sources.ed_target.setText(str(new))
        self.statusBar().showMessage(t("res_new_output_done", self.lang, name=new.name))
        return new

    def switch_to_new_output_workbook(self) -> Path | None:
        """K17 safe alternative: write a new workbook instead of updating the master. Only on explicit click."""
        current = self.view_sources.ed_target.text().strip()
        if not current:
            return None
        new = unique_output_path(current) if Path(current).exists() or Path(current).suffix.lower() != ".xlsx" else Path(current)
        self.view_sources.ed_target.setText(str(new))
        combo = self.view_sources.cmb_mode
        combo.setCurrentIndex(combo.findData("generate"))
        self._sync_sources_state()
        if self.state.get("source_headers") and not self.state.get("active_set_name"):
            self._apply_automap(list(self.state["source_headers"]))
        self.statusBar().showMessage(t("res_write_new_done", self.lang, name=new.name))
        return new

    def start_health_check(self) -> None:
        def _done(health: dict[str, Any]) -> None:
            rep = format_sanitized_report(health)
            self._last_health_report = rep
            self.view_settings.apply_health_check(health, rep)

        self._run_bg_task(run_health_check, _done, self.workspace, self.engine)

    def run_health_check_now(self) -> dict[str, Any]:
        health = run_health_check(self.workspace, self.engine)
        rep = format_sanitized_report(health)
        self._last_health_report = rep
        self.view_settings.apply_health_check(health, rep)
        return health

    def copy_diagnostic_report(self) -> str:
        if not self._last_health_report:
            self.run_health_check_now()
        cb = QApplication.clipboard()
        if cb is not None:
            cb.setText(self._last_health_report)
        self.statusBar().showMessage(t("diag_report_copied", self.lang))
        return self._last_health_report

    def export_diagnostic_report(self, dest_path: str | Path | None = None) -> Path | None:
        if not self._last_health_report:
            self.run_health_check_now()
        if dest_path is None:
            chosen, _ = QFileDialog.getSaveFileName(
                self, t("diag_export_report", self.lang), "reconcilia-diagnostic-report.txt", "Text (*.txt)"
            )
            if not chosen:
                return None
            out_path = Path(chosen)
        else:
            out_path = Path(dest_path)
        out_path.write_text(self._last_health_report, encoding="utf-8")
        self.statusBar().showMessage(t("diag_report_saved", self.lang, name=out_path.name))
        return out_path

    def show_help(self) -> None:
        dialog = QDialog(self)
        dialog.setWindowTitle(t("help", self.lang))
        dialog.resize(660, 440)
        root = QVBoxLayout(dialog)
        tabs = QTabWidget()
        for title, body in (("quick_start", "help_daily"), ("operator_help", "help_ops")):
            content = QPlainTextEdit()
            content.setReadOnly(True)
            content.setPlainText(t(body, self.lang))
            tabs.addTab(content, t(title, self.lang).replace("&", "&&"))
        root.addWidget(tabs)
        btn_bar = QHBoxLayout()
        btn_diag = QPushButton(t("diag_open_from_help", self.lang))
        btn_diag.clicked.connect(lambda: (dialog.accept(), self.navigate_to("settings"), self.start_health_check()))
        buttons = QDialogButtonBox(QDialogButtonBox.StandardButton.Close)
        buttons.button(QDialogButtonBox.StandardButton.Close).setText(t("close", self.lang))
        buttons.rejected.connect(dialog.reject)
        btn_bar.addWidget(btn_diag)
        btn_bar.addStretch(1)
        btn_bar.addWidget(buttons)
        root.addLayout(btn_bar)
        dialog.exec()

    def retranslate_ui(self) -> None:
        self.setWindowTitle(t("app_title", self.lang) + " · 3.0.0")
        self.lbl_title.setText(t("app_name", self.lang))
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
        self.btn_cancel.setText(t("cancel", self.lang))
        self.btn_guide.setText(t("guide_btn", self.lang))
        self.btn_help.setText(t("help", self.lang))
        if hasattr(self, "guided_tour"):
            self.guided_tour.retranslate_ui(self.lang)
        self.statusBar().showMessage(t("lbl_status_ready", self.lang))
        self.refresh_sets()
        self._refresh_overview()

    def _update_active_set_pill(self) -> None:
        name = self.state.get("active_set_name")
        ver = self.state.get("active_set_version")
        if name:
            label = f'{t("active_set", self.lang)}: {name} (v{ver or 1})'
            panel_index = self.state.get("active_set_panel")
            if panel_index is not None:
                label += f' · {t("set_panel", self.lang)} {panel_index}'
        else:
            label = t("lbl_active_set_none", self.lang)
        self.lbl_active_set.ensurePolished()
        self.lbl_active_set.setText(self.lbl_active_set.fontMetrics().elidedText(label, Qt.TextElideMode.ElideRight, 275))
        self.lbl_active_set.setToolTip(label)

    def _refresh_overview(self, txs: list[dict[str, Any]] | None = None) -> None:
        txs = self.engine.list_transactions() if txs is None else txs
        unresolved = sum(1 for tx in txs if tx.get("state") in (
            "UNCERTAIN_REQUIRES_RECOVERY", "STAGING_WRITTEN", "COMMITTING", "POST_WRITE_VERIFYING", "ROLLBACK_IN_PROGRESS",
        ))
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
        overrides = dict(self.state.get("column_overrides") or {})
        col_maps = []
        for m in mappings_in:
            sh = str(m.get("source_header_normalized") or m.get("source_header") or "")
            th = str(m.get("target_header_normalized") or m.get("target_header") or "")
            if not sh or not th:
                continue
            ov = (
                m.get("expected_data_type") or overrides.get(f"col:{m.get('source_col_index')}")
                or overrides.get(sh) or overrides.get(normalize(sh))
            )
            col_maps.append({
                "source_header": sh,
                "target_header": th,
                "expected_data_type": ov,
                "transfer_mode": m.get("transfer_mode", "value"),
                "preserve_text_code": bool(m.get("preserve_text_code", False)),
                "filter_expression": m.get("filter_expression"),
            })
        roles = dict((self._set_panel or {}).get("control_roles", {}))
        amount_idx = cfg.get("amount_col_index")
        if amount_idx:
            # A set stores the mapped header when it is unambiguous (survives column reordering) and the
            # source position only when duplicate headers make a name unusable.
            same = [m for m in mappings_in if m.get("source_col_index") == amount_idx]
            name = normalize(str(same[0].get("source_header_normalized") or "")) if same else ""
            clash = sum(1 for m in mappings_in if normalize(str(m.get("source_header_normalized") or "")) == name)
            roles["amount_cols"] = [name if name and clash == 1 else amount_idx]
        elif cfg.get("amount_rebind") is None and not cfg.get("amount_multi"):
            roles["amount_cols"] = []
        currency_policy = {
            **(self._set_panel or {}).get("currency_policy", {}),
            "default_currency": cfg["default_currency"],
        }
        return {
            "panel_index": 1,
            "profile_name": self.state.get("active_set_name") or "Panel1",
            "write_mode": "patch_existing_range" if self.state.get("studio_mode") == "preserve_update" else "append_sheet_bottom",
            "target_sheet": self.state.get("target_sheet") or "Ana",
            "source_sheet": self.state.get("source_sheet"),
            "column_mappings": col_maps,
            "constants": [{"target_header": "__K7_TOLERANS__", "value": str(cfg.get("tolerance", "0.01"))}],
            "filters": cfg.get("filters") or [],
            "period_semantics": cfg.get("period_semantics") or {},
            "policy_overrides": {"K7_TOLERANS": str(cfg.get("tolerance", "0.01"))},
            "control_roles": roles,
            "currency_policy": currency_policy,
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
        return {
            "payload": payload,
            "compatibility": compat,
            "activation_issue": self._set_activation_issue(payload),
            "panel_issues": {
                panel["panel_index"]: self._set_activation_issue(payload, panel["panel_index"]) for panel in payload["panels"]
            },
        }

    def save_current_set(self, name: str, description: str = "") -> dict[str, Any]:
        panel = self._build_panel_payload_from_state()
        existing = self.sets.get_set(name)
        if not panel["column_mappings"]:
            raise SetValidationError(t("set_no_mappings", self.lang))
        if existing and self._set_activation_issue(existing):
            raise SetConflictError(t("set_conflict", self.lang))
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
        self._set_panel = saved["panels"][0]
        self._invalidate_preflight()
        self.state["active_set_name"] = saved["set_name"]
        self.state["active_set_version"] = saved["version"]
        self.state["active_set_panel"] = None
        self._update_active_set_pill()
        self.refresh_sets()
        self._refresh_overview()
        return saved

    @staticmethod
    def _set_activation_issue(payload: dict[str, Any], panel_index: int | None = None) -> str | None:
        if len(payload["panels"]) != 1 and panel_index is None:
            return "set_multi"
        panel = next((panel for panel in payload["panels"] if panel["panel_index"] == panel_index), None)
        if panel_index is None:
            panel = payload["panels"][0]
        if panel is None:
            return "set_unsupported"
        if (
            payload.get("unsupported_rules") or panel.get("write_mode") == "gap_insert"
            or (payload["source_edition"] == "excel" and panel.get("write_mode") == "patch_existing_range")
            or any(
                m["transfer_mode"] != "value" or m.get("filter_expression")
                or not m["source_header"] or not m["target_header"]
                for m in panel["column_mappings"]
            )
            or any(c.get("target_header") != "__K7_TOLERANS__" for c in panel.get("constants", []))
            or set(panel.get("policy_overrides", {})) - {"K7_TOLERANS"}
        ):
            return "set_unsupported"
        if not panel["column_mappings"]:
            return "set_no_mappings"
        return None

    def activate_set(self, name: str, panel_index: int | None = None) -> dict[str, Any] | None:
        payload = self.sets.get_set(name)
        if not payload:
            return None
        issue = self._set_activation_issue(payload, panel_index)
        if issue:
            self.statusBar().showMessage(t(issue, self.lang))
            return None
        self._invalidate_preflight()
        panel = next((p for p in payload["panels"] if p["panel_index"] == panel_index), payload["panels"][0])
        self._set_panel = panel
        self.state["mappings"] = self._bind_set_mappings(panel)
        overrides: dict[str, str] = {}
        for bound in self.state["mappings"]:
            edt = bound.get("expected_data_type")
            if edt:  # physical key: duplicate headers never share a type choice
                overrides[f"col:{bound['source_col_index']}"] = str(edt)
        self.state["column_overrides"] = overrides
        self.view_sources.ed_tgt_sheet.setText(panel.get("target_sheet") or "Ana")
        mode = "preserve_update" if payload["source_edition"] == "excel" or panel["write_mode"] == "patch_existing_range" else "generate"
        self.view_sources.cmb_mode.setCurrentIndex(self.view_sources.cmb_mode.findData(mode))
        self.view_sources.preferred_source_sheet = panel.get("source_sheet")
        self.view_sources._load_source_sheets()
        self.view_sources._load_target_sheets_sync_if_fast()
        self.view_filters.apply_profile(panel)
        self.view_mapping.refresh_mappings(self.state.get("mappings", []), self.profiles.list_profiles())
        self.sets.mark_used(name)
        self.state["active_set_name"] = payload["set_name"]
        self.state["active_set_version"] = payload.get("version", 1)
        self.state["active_set_panel"] = panel_index
        self._update_active_set_pill()
        self.refresh_sets()
        self._refresh_overview()
        self.statusBar().showMessage(t("set_activated", self.lang, name=payload["set_name"], version=payload.get("version", 1)))
        return payload

    @staticmethod
    def _bind_set_mappings(
        panel: dict[str, Any], source: dict[str, int] | None = None, target: dict[str, int] | None = None,
    ) -> list[dict[str, Any]]:
        rows = []
        for index, item in enumerate(panel["column_mappings"], 1):
            src = normalize(item["source_header"])
            tgt = normalize(item["target_header"])
            rows.append({
                "source_col_index": source[src] if source is not None else index,
                "source_header_normalized": src,
                "target_col_index": target[tgt] if target is not None else index,
                "target_header_normalized": tgt,
                "expected_data_type": item.get("expected_data_type"),
                "transfer_mode": "value",
                "preserve_text_code": item["preserve_text_code"],
                "approval_state": "approved_set",
                "confidence_score": 1.0,
            })
        return rows

    def import_set_file(self, src_path: Path | str, conflict_mode: str = "error", rename_to: str | None = None) -> dict[str, Any] | None:
        try:
            saved = self.sets.import_set_file(src_path, conflict_mode=conflict_mode, rename_to=rename_to)
        except SetConflictError as exc:
            if self.isVisible() and conflict_mode == "error":
                new_name, ok = QInputDialog.getText(
                    self,
                    t("nav_sets", self.lang),
                    t("set_conflict", self.lang),
                )
                if ok and new_name.strip():
                    try:
                        saved = self.sets.import_set_file(src_path, conflict_mode="rename", rename_to=new_name.strip())
                    except (SetConflictError, SetValidationError, OSError) as retry_error:
                        self._show_operation_error(str(retry_error), "set_invalid")
                        return None
                else:
                    return None
            else:
                raise
        except (SetValidationError, ValueError, TypeError, OSError) as exc:
            if self.isVisible():
                self._show_operation_error(str(exc), "set_invalid")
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
            self._invalidate_preflight()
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
            self._invalidate_preflight()
            self.state["active_set_version"] = saved["version"]
            self._update_active_set_pill()
        self.refresh_sets()
        self._refresh_overview()
        return saved

    def archive_set(self, name: str, archived: bool = True) -> dict[str, Any]:
        res = self.sets.archive_set(name, archived)
        if archived and name == self.state.get("active_set_name"):
            self._clear_active_set()
            self.state["mappings"] = []
            self.view_mapping.refresh_mappings([], self.profiles.list_profiles())
        self.refresh_sets()
        self._refresh_overview()
        return res

    def delete_set(self, name: str) -> bool:
        deleted = self.sets.delete_set(name)
        if deleted and self.state.get("active_set_name") == name:
            self._clear_active_set()
            self.state["mappings"] = []
            self.view_mapping.refresh_mappings([], self.profiles.list_profiles())
        self.refresh_sets()
        self._refresh_overview()
        return deleted

    # ------------------------------------------------------------------
    # Core Inspect -> Map -> Preflight -> Transfer -> Audit -> Analytics
    # ------------------------------------------------------------------
    def _sync_sources_state(self) -> None:
        self.state["source_path"] = self.view_sources.ed_source.text().strip()
        self.state["source_sheet"] = self.view_sources.selected_source_sheet() or None
        self.state["target_path"] = self.view_sources.ed_target.text().strip()
        tgt_s = self.view_sources.selected_target_sheet()
        if not tgt_s and not self.view_sources.target_sheet_missing:
            tgt_s = self.view_sources.ed_tgt_sheet.text().strip() or "Ana"
        self.state["target_sheet"] = tgt_s
        self.state["studio_mode"] = self.view_sources.cmb_mode.currentData()

    def _clear_active_set(self) -> None:
        self._set_panel = None
        self.state["active_set_name"] = None
        self.state["active_set_version"] = None
        self.state["active_set_panel"] = None
        self._update_active_set_pill()
        self._invalidate_preflight()

    def _apply_inspect_result(self, res: dict[str, Any]) -> None:
        headers = list(res.get("preview_headers", []))
        headers_changed = headers != list(self.state.get("source_headers") or [])
        self.state["source_headers"] = headers
        self.view_sources.apply_inspection(res)
        self.view_analytics.set_headers(self.state["source_headers"])
        if not self.state.get("active_set_name") and (headers_changed or not self.state.get("mappings")):
            self.run_automap()
        self._mark_history_dirty()
        self._refresh_preflight_validity()
        self._refresh_overview()

    def start_inspect(self) -> None:
        self._sync_sources_state()
        src = self.state.get("source_path")
        if not src:
            self.statusBar().showMessage(t("missing_source", self.lang))
            return
        self._run_async(
            self.engine.inspect_source,
            self._apply_inspect_result,
            src,
            self.state.get("source_sheet"),
            column_overrides=dict(self.state.get("column_overrides") or {}),
            stage="inspect",
        )

    def run_inspect(self) -> None:
        self._sync_sources_state()
        src = self.state.get("source_path")
        if not src:
            return
        res = self.engine.inspect_source(
            src,
            self.state.get("source_sheet"),
            column_overrides=dict(self.state.get("column_overrides") or {}),
        )
        self._apply_inspect_result(res)

    def run_automap(self) -> None:
        """Explicit Auto-Map: exact header matches are approved; fuzzy suggestions need operator approval."""
        if self.state.get("active_set_name"):
            self._clear_active_set()
        src_hdrs = self.state.get("source_headers", [])
        tgt = self.state.get("target_path")
        if tgt and Path(tgt).is_file() and self.state["studio_mode"] == "preserve_update":
            tgt_hdrs = read_dataset_headers(tgt, self.state.get("target_sheet"))  # header row only
        else:
            tgt_hdrs = list(src_hdrs)
        self._apply_automap(tgt_hdrs)

    def _apply_automap(self, tgt_hdrs: list[str]) -> None:
        src_hdrs = self.state.get("source_headers", [])
        previous = {
            self._mapping_identity(m): m.get("approval_state") for m in self.state.get("mappings") or []
        }
        self.state["target_headers"] = list(tgt_hdrs)
        mappings = suggest_column_mappings(src_hdrs, tgt_hdrs)
        for m in mappings:
            # Keep an operator's earlier explicit approval of the same pair; never auto-approve fuzzy matches.
            if m["approval_state"] == "suggested" and previous.get(
                self._mapping_identity(m)
            ) in ("approved_manual", "approved_set"):
                m["approval_state"] = "approved_manual"
        self._seed_mapping_types(mappings)
        self.state["mappings"] = mappings
        self.view_mapping.set_profile_notice("")
        self.view_mapping.refresh_mappings(mappings, self.profiles.list_profiles())
        self._refresh_preflight_validity()
        self._refresh_overview()

    @staticmethod
    def _mapping_identity(m: dict[str, Any]) -> tuple[Any, ...]:
        """Physical identity of a pair (positions + headers): duplicate headers stay distinguishable."""
        return (m.get("source_col_index"), m.get("source_header_normalized"),
                m.get("target_col_index"), m.get("target_header_normalized"))

    def _seed_mapping_types(self, mappings: list[dict[str, Any]]) -> None:
        """Carry the operator's per-physical-column type choices over to freshly built mapping rows."""
        overrides = dict(self.state.get("column_overrides") or {})
        for m in mappings:
            mode = overrides.get(f"col:{m.get('source_col_index')}")
            if mode and not m.get("expected_data_type"):
                self._apply_mapping_type(m, mode)

    def approve_mappings(self, rows: list[int] | None = None) -> int:
        """Explicit operator approval of selected (or all) fuzzy mapping suggestions."""
        mappings = self.state.get("mappings") or []
        targets = range(len(mappings)) if rows is None else [r for r in rows if 0 <= r < len(mappings)]
        changed = 0
        for idx in targets:
            if mappings[idx].get("approval_state") == "suggested":
                mappings[idx]["approval_state"] = "approved_manual"
                changed += 1
        if changed:
            self.view_mapping.refresh_mappings(mappings, self.profiles.list_profiles())
            self._refresh_preflight_validity()
            self.statusBar().showMessage(t("mappings_approved", self.lang, count=changed))
        return changed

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
        self._clear_active_set()
        src_hdrs = self.state.get("source_headers", [])
        tgt_hdrs = self.state.get("target_headers", []) or list(src_hdrs)
        src_lookup = self._header_positions(src_hdrs)
        tgt_lookup = self._header_positions(tgt_hdrs)
        src_seen: dict[str, int] = {}
        tgt_seen: dict[str, int] = {}
        restored: list[dict[str, Any]] = []
        unresolved: list[str] = []
        pairs = [
            (str(p.get("source_header", "")).strip(), str(p.get("target_header", "")).strip())
            for p in prof.get("mappings") or []
        ]
        src_need: dict[str, int] = {}
        tgt_need: dict[str, int] = {}
        for sh, th in pairs:
            src_need[normalize(sh)] = src_need.get(normalize(sh), 0) + 1
            tgt_need[normalize(th)] = tgt_need.get(normalize(th), 0) + 1
        for sh, th in pairs:
            if not sh or not th:
                continue
            s_idx = self._resolve_profile_header(sh, src_lookup, src_seen, src_need)
            t_idx = self._resolve_profile_header(th, tgt_lookup, tgt_seen, tgt_need)
            if s_idx is None or t_idx is None:
                # Never fall back to a position: an unmatched header needs an explicit rebind by the operator.
                unresolved.extend(h for h, i in ((sh, s_idx), (th, t_idx)) if i is None and h not in unresolved)
                continue
            restored.append({
                "source_col_index": s_idx,
                "source_header_normalized": sh,
                "target_col_index": t_idx,
                "target_header_normalized": th,
                "transfer_mode": "value",
                "preserve_text_code": any(k in sh.upper() for k in ("POL", "TC", "VKN", "NO", "KOD", "ID")),
                "approval_state": "approved_set",
                "confidence_score": 1.0,
            })
        if restored:
            self._seed_mapping_types(restored)
            self.state["mappings"] = restored
        self.view_mapping.set_profile_notice(
            t("profile_rebind_needed", self.lang, headers=", ".join(unresolved)) if unresolved else ""
        )
        self.view_filters.apply_profile(prof)
        self.view_mapping.refresh_mappings(self.state.get("mappings", []), self.profiles.list_profiles())
        self._refresh_overview()
        self.refresh_sets()
        self.statusBar().showMessage(t("profile_loaded", self.lang, name=prof["profile_name"]))

    @staticmethod
    def _header_positions(headers: list[str]) -> dict[str, list[int]]:
        out: dict[str, list[int]] = {}
        for i, h in enumerate(headers, 1):
            out.setdefault(normalize(h), []).append(i)
        return out

    @staticmethod
    def _resolve_profile_header(
        header: str, lookup: dict[str, list[int]], seen: dict[str, int], needed: dict[str, int],
    ) -> int | None:
        """Physical column for a saved header: unique match, or the n-th occurrence when the profile and the
        file repeat the header equally often. Anything else is unresolved (None)."""
        key = normalize(header)
        found = lookup.get(key) or []
        occurrence = seen.get(key, 0)
        seen[key] = occurrence + 1
        if len(found) == 1:
            return found[0]
        if len(found) > 1 and len(found) == needed.get(key, 0):
            return found[occurrence]
        return None

    def _preflight_policy(self) -> dict[str, Any]:
        cfg = self.view_filters.collect_settings()
        tol_raw = cfg.get("tolerance", "0.01")
        try:
            tol = float(Decimal(tol_raw))
        except (InvalidOperation, ValueError):
            tol = -1.0
        return {"K7_TOLERANS": tol}

    def _apply_preflight_result(self, res: dict[str, Any], launch_files: list[Any] | None = None) -> None:
        self.state["last_tx_id"] = res["transaction"]["transaction_id"]
        self._last_preflight = res
        actual_mappings = res["transaction"]["plan"]["column_mappings"]
        self.state["mappings"] = actual_mappings
        self.view_mapping.refresh_mappings(actual_mappings, self.profiles.list_profiles())
        self.view_preflight.apply_preflight(res)
        # Bind the result to the input revision it was computed from. A file that changed while the
        # preflight was running makes the result stale immediately.
        self._preflight_revision = self._input_revision()
        files_now = [self._file_identity(str(self.state.get(k) or "")) for k in ("source_path", "target_path")]
        stale = launch_files is not None and files_now != launch_files
        self.view_preflight.set_stale(stale)
        self.view_transfer_ws.update_preflight_badges(res, stale=stale)
        self._update_approval_button()
        self._mark_history_dirty()
        self.refresh_transactions()

    def start_preflight(self) -> None:
        """The single explicit heavy validation action (never triggered by navigation or settings)."""
        if self._busy:
            return
        args = self._preflight_inputs()
        if args is None:
            return
        launch_files = [self._file_identity(str(self.state.get(k) or "")) for k in ("source_path", "target_path")]
        self.preflight_run_count += 1
        self._run_async(
            self._evaluate_preflight, lambda res: self._apply_preflight_result(res, launch_files), *args, stage="preflight",
        )

    def run_preflight(self) -> None:
        args = self._preflight_inputs()
        if args is not None:
            self.preflight_run_count += 1
            self._apply_preflight_result(self._evaluate_preflight(*args))

    def _preflight_inputs(self) -> tuple[dict[str, Any], dict[str, Any], dict[str, Any] | None, dict[str, Any]] | None:
        self._sync_sources_state()
        if not self.state["source_path"] or not self.state["target_path"]:
            self.statusBar().showMessage(t("missing_files", self.lang))
            return None
        state_copy = dict(self.state)
        state_copy["target_sheet_missing"] = bool(self.view_sources.target_sheet_missing)
        state_copy["requested_target_sheet"] = self.view_sources.ed_tgt_sheet.text().strip()
        return state_copy, self.view_filters.collect_settings(), self._set_panel, self._preflight_policy()

    def _evaluate_preflight(
        self, state: dict[str, Any], cfg: dict[str, Any], panel: dict[str, Any] | None, policy: dict[str, Any],
    ) -> dict[str, Any]:
        src = state["source_path"]
        tgt = state["target_path"]
        source_sheet = state["source_sheet"]
        target_sheet = state["target_sheet"]
        studio_mode = state["studio_mode"]
        mappings = state["mappings"]
        overrides = dict(state.get("column_overrides") or {})
        roles = {}
        if state.get("target_sheet_missing") or not target_sheet:
            raise SetValidationError(t("tgt_sheet_missing_warn", self.lang, sheet=state.get("requested_target_sheet") or "-"))
        if panel is not None or not mappings:
            source_sheets = list_sheets(src)
            if panel and panel.get("source_sheet") and not source_sheet:
                source_sheet = panel["source_sheet"]
            if source_sheet and source_sheet not in source_sheets:
                raise SetValidationError(t("sheet_missing", self.lang, sheet=source_sheet))
            src_headers = read_dataset_headers(src, source_sheet)
            tgt_headers = src_headers
            if studio_mode == "preserve_update" and Path(tgt).is_file():
                if target_sheet not in list_sheets(tgt):
                    raise SetValidationError(t("sheet_missing", self.lang, sheet=target_sheet))
                tgt_headers = read_dataset_headers(tgt, target_sheet)
            if panel:
                src_index = self._set_header_index(src_headers)
                if studio_mode == "generate":
                    expected = [normalize(item["target_header"]) for item in panel["column_mappings"]]
                    if any(normalize(item["source_header"]) != tgt_name for item, tgt_name in zip(panel["column_mappings"], expected)):
                        raise SetValidationError(t("set_unsupported", self.lang))
                    tgt_index = self._set_header_index(expected)
                else:
                    tgt_index = self._set_header_index(tgt_headers)
                missing = [
                    label for item in panel["column_mappings"]
                    for lookup, label in ((src_index, item["source_header"]), (tgt_index, item["target_header"]))
                    if normalize(label) not in lookup
                ]
                if missing:
                    raise SetValidationError(t("set_missing_headers", self.lang, headers=", ".join(missing)))
                mappings = self._bind_set_mappings(panel, src_index, tgt_index)
            else:
                # Fuzzy suggestions stay "suggested": K01 blocks them until the operator approves.
                mappings = suggest_column_mappings(src_headers, tgt_headers)
            known_src, known_tgt = src_headers, tgt_headers
        else:
            known_src, known_tgt = state.get("source_headers") or [], state.get("target_headers") or []

        # Structural plan problems (duplicate/missing columns) are explained here; K01 blocks them as well.
        issues = find_mapping_issues(mappings, len(known_src), len(known_tgt))
        if issues:
            detail = "; ".join(f"#{i.row + 1}: {issue_text(i, state, self.lang)}" for i in issues)
            raise SetValidationError(t("map_plan_invalid", self.lang, detail=detail))

        set_roles = dict((panel or {}).get("control_roles", {}))
        amount_idx = cfg.get("amount_col_index")
        if amount_idx:
            set_roles["amount_cols"] = [amount_idx]  # SOURCE column index; the engine maps it through the plan
        elif cfg.get("amount_rebind") is not None:
            raise SetValidationError(t("amount_rebind_needed", self.lang, name=cfg["amount_rebind"]))
        elif not cfg.get("amount_multi"):
            set_roles["amount_cols"] = []
        if set_roles:
            roles = self._bind_set_roles(set_roles, mappings)
        plan = build_mapping_plan(
            source_workbook_id=str(uuid.uuid4()),
            target_workbook_id=str(uuid.uuid4()),
            write_mode="patch_existing_range" if studio_mode == "preserve_update" else "append_sheet_bottom",
            column_mappings=mappings,
            filters=cfg["filters"],
            period_semantics=cfg["period_semantics"],
            control_roles=roles,
            currency_policy={**(panel or {}).get("currency_policy", {}), "default_currency": cfg["default_currency"]},
            cell_corrections=list(state.get("cell_corrections") or []) or None,
        )
        set_ref = (
            {"name": state.get("active_set_name"), "version": state.get("active_set_version"),
             "panel": state.get("active_set_panel")}
            if state.get("active_set_name") else None
        )
        return self.engine.run_preflight(
            src,
            tgt,
            plan,
            source_sheet=source_sheet,
            target_sheet=target_sheet,
            studio_mode=studio_mode,
            policy=policy,
            column_overrides=overrides,
            set_ref=set_ref,
        )

    def _set_header_index(self, headers: list[str]) -> dict[str, int]:
        names = [normalize(header) for header in headers]
        if len(set(names)) != len(names):
            raise SetValidationError(t("set_ambiguous_headers", self.lang))
        return {name: index for index, name in enumerate(names, 1)}

    def _bind_set_roles(self, roles: dict[str, Any], mappings: list[dict[str, Any]]) -> dict[str, Any]:
        """Resolve role columns to SOURCE column indices of mapped columns.

        The target position may differ from the source position (the engine resolves each role through the
        mapping). Names are resolved by header among the mapped source columns; a missing or duplicated
        header is a rebind problem, never a guess. A role on an unmapped source column is rejected.
        """
        by_position = {m["source_col_index"]: m for m in mappings}
        by_header: dict[str, set[int]] = {}
        for m in mappings:
            by_header.setdefault(normalize(str(m.get("source_header_normalized") or "")), set()).add(m["source_col_index"])

        def resolve(value: str | int) -> int:
            if isinstance(value, int) and not isinstance(value, bool):
                if value not in by_position:
                    raise SetValidationError(t("set_role_unmapped", self.lang, column=letter_of(self.state, SOURCE, value)))
                return value
            matches = by_header.get(normalize(str(value)), set()) if normalize(str(value)) else set()
            if len(matches) != 1:
                raise SetValidationError(t("set_role_rebind", self.lang, column=value))
            return next(iter(matches))

        resolved = {}
        for role, columns in roles.items():
            if isinstance(columns, list):
                resolved[role] = [resolve(column) for column in columns]
            elif columns is not None:
                resolved[role] = resolve(columns)
        return resolved

    def _apply_transfer_result(self, res: dict[str, Any]) -> None:
        # The approval is single-use: whatever the outcome, this preflight cannot authorize another write.
        self._invalidate_preflight()
        self.state["last_tx_id"] = (res.get("transaction") or {}).get("transaction_id")
        self.view_transfer.apply_transfer_result(res)
        self.view_transfer_ws.update_receipt(res)
        self._update_approval_button()
        self._mark_history_dirty()
        self.refresh_transactions()

        tx = res.get("transaction") or {}
        if tx.get("state") == "COMMITTED_VERIFIED":
            self._refresh_impact(tx)

    def confirm_transfer(self) -> None:
        preflight = self._last_preflight or {}
        if self._busy:
            return
        self._refresh_preflight_validity()
        reason = self._transfer_block_reason()
        if reason is not None:
            self._update_approval_button()
            self.statusBar().showMessage(t(reason, self.lang))
            return
        tx = preflight["transaction"]
        acks = self.view_preflight.acknowledgements()
        confirmed = self._confirm_text("transfer_title", self.transfer_confirmation_text(preflight, len(acks)))
        if confirmed and self._last_preflight is preflight and self._transfer_block_reason() is None:
            self.start_transfer("ONAYLIYORUM", acks)

    def start_transfer(self, ack_phrase: str, acknowledgements: list[dict[str, str]] | None = None) -> None:
        tx_id = self.state.get("last_tx_id")
        if self._busy or not tx_id or not (self._last_preflight or {}).get("manifest"):
            self.statusBar().showMessage(t("preflight_required", self.lang))
            return
        if self._transfer_block_reason() is not None:
            self._update_approval_button()
            return
        acks = list(acknowledgements if acknowledgements is not None else self.view_preflight.acknowledgements())

        def _exec_with_cancel(cancel_event: threading.Event) -> dict[str, Any]:
            return self.engine.execute_transfer(
                tx_id,
                operator_ack_phrase=ack_phrase or None,
                overridden_warnings=acks,
                cancel_check=cancel_event.is_set,
            )

        def _show_transfer_state(_error: Exception | None = None) -> None:
            tx = self.engine.get_transaction(tx_id)
            if tx and tx["state"] not in ("PREFLIGHT_PASSED", "PREFLIGHT_WARN"):
                self._apply_transfer_result({"transaction": tx})

        self.view_transfer.btn_transfer.setEnabled(False)  # no double submission
        self.view_transfer_ws.update_receipt({})
        self._run_async(
            _exec_with_cancel, self._apply_transfer_result, pass_cancel_event=True, on_error=_show_transfer_state,
            stage="transfer",
        )

    def run_transfer(self, ack_phrase: str, acknowledgements: list[dict[str, str]] | None = None) -> None:
        tx_id = self.state.get("last_tx_id")
        if not tx_id or not (self._last_preflight or {}).get("manifest") or self._transfer_block_reason() is not None:
            return
        acks = list(acknowledgements if acknowledgements is not None else self.view_preflight.acknowledgements())
        res = self.engine.execute_transfer(tx_id, operator_ack_phrase=ack_phrase or None, overridden_warnings=acks)
        self._apply_transfer_result(res)

    def _apply_rollback_result(self, res: dict[str, Any]) -> None:
        tx = res["transaction"]
        self._refresh_impact({})
        self.view_recovery.set_result(tx["state"])
        if tx["transaction_id"] == self.view_transfer_ws.receipt_transaction.get("transaction_id"):
            self.view_transfer_ws.update_receipt(res)
        self._invalidate_preflight()
        self._mark_history_dirty()
        self.refresh_transactions()

    def confirm_rollback(self, tx_id: str | None) -> None:
        if not tx_id or self._busy:
            return
        tx = self.engine.get_transaction(tx_id)
        if not tx or tx["state"] != "COMMITTED_VERIFIED":
            return
        if self._confirm("rollback_title", "rollback_confirm", target=Path(tx["target_path"]).name):
            self.start_rollback(tx_id)

    def transfer_confirmation_text(self, preflight: dict[str, Any], warnings: int = 0) -> str:
        """Mode, file, sheet, expected rows and the consequence the operator is about to authorize."""
        tx = preflight["transaction"]
        mode = tx.get("studio_mode") or self.state.get("studio_mode") or "generate"
        rows = (tx.get("preflight_summary") or {}).get("rows_planned", preflight.get("filtered_row_count"))
        text = t(
            "transfer_confirm_full", self.lang, mode=t(f"mode_{mode}", self.lang), file=Path(tx["target_path"]).name,
            sheet=tx.get("target_sheet") or "-", rows=rows,
            consequence=t("transfer_conseq_update" if mode == "preserve_update" else "transfer_conseq_generate", self.lang),
        )
        if warnings:
            text += t("transfer_confirm_warnings", self.lang, warnings=warnings)
        return text

    def _confirm(self, title: str, message: str, **kwargs: object) -> bool:
        return self._confirm_text(title, t(message, self.lang, **kwargs))

    def _exec_dialog(self, dialog: QDialog) -> bool:
        return bool(dialog.exec())

    def _confirm_text(self, title: str, text: str) -> bool:
        box = QMessageBox(QMessageBox.Icon.Question, t(title, self.lang), text, parent=self)
        box.setTextFormat(Qt.TextFormat.PlainText)
        confirm = box.addButton(t("confirm", self.lang), QMessageBox.ButtonRole.AcceptRole)
        cancel = box.addButton(t("cancel", self.lang), QMessageBox.ButtonRole.RejectRole)
        box.setDefaultButton(cancel)
        box.exec()
        return box.clickedButton() is confirm

    def _show_operation_error(
        self, error: str | BaseException, key: str = "operation_failed", modal: bool = True
    ) -> None:
        """Present an error. Exceptions are classified structurally (``error_kind``), never by message text."""
        if isinstance(error, BaseException):
            key = operator_error_key(error)
            detail = f"{type(error).__name__}: {error}"
        else:
            detail = error
            if key == "operation_failed":
                key = "err_technical"
        message = detail if key == "localized" else t(key, self.lang)
        show_dialog = modal and self.isVisible()
        # The full text lives in the dialog; the status bar only gets a short pointer (it clips long sentences).
        self.statusBar().showMessage(t("err_status_short", self.lang) if show_dialog else message)
        if show_dialog:
            box = QMessageBox(QMessageBox.Icon.Warning, t("app_name", self.lang), message, parent=self)
            box.setTextFormat(Qt.TextFormat.PlainText)
            if key != "localized":
                box.setDetailedText(detail)  # raw exception text lives only in the expandable details
                self._localize_details_button(box)
            box.addButton(t("close", self.lang), QMessageBox.ButtonRole.RejectRole)
            box.exec()

    def _localize_details_button(self, box: QMessageBox) -> None:
        """Qt's built-in "Show Details…/Hide Details…" text is English-only; relabel it and keep it relabelled."""
        button = next((b for b in box.buttons() if box.buttonRole(b) == QMessageBox.ButtonRole.ActionRole), None)
        if button is None:
            return

        def relabel() -> None:
            shown = any(w.isVisibleTo(box) for w in box.findChildren(QPlainTextEdit)) or any(
                w.isVisibleTo(box) for w in box.findChildren(QTextEdit)
            )
            button.setText(t("details_hide" if shown else "details_show", self.lang))

        relabel()
        # Qt rewrites the label itself when it toggles the details, so relabel after its handler has run.
        button.clicked.connect(lambda _c=False: QTimer.singleShot(0, relabel))

    def start_rollback(self, tx_id: str) -> None:
        self._run_async(self.engine.rollback_transaction, self._apply_rollback_result, tx_id, cancellable=False, stage="rollback")

    def run_rollback(self, tx_id: str) -> None:
        res = self.engine.rollback_transaction(tx_id)
        self._apply_rollback_result(res)

    def refresh_audit(self) -> None:
        events = self.engine.list_audit_events()
        self.view_history.set_events(events)
        self._history_dirty = False

    def _mark_history_dirty(self) -> None:
        if self.stack.currentIndex() == 3:
            self.refresh_audit()
        else:
            self._history_dirty = True

    def verify_audit(self) -> None:
        self.refresh_audit()
        ok, _, cnt = self.engine.verify_audit_chain()
        msg = t("msg_chain_valid", self.lang) if ok else t("msg_chain_broken", self.lang)
        self.view_audit.set_verify_result(ok, msg, cnt)

    def refresh_transactions(self) -> None:
        txs = self.engine.list_transactions()
        self.view_recovery.set_transactions(txs)
        self._refresh_overview(txs)

    def _receipt_analysis(self, tx: dict[str, Any]) -> dict[str, Any]:
        from ..core.reporting import report_from_transaction, report_rows

        report = report_from_transaction(tx) if tx.get("state") == "COMMITTED_VERIFIED" else None
        return {
            "template_id": "A7", "scope": "verified_receipt", "granularity": "transaction",
            "transaction_id": tx.get("transaction_id"),
            "columns": [{"name": t(k, self.lang), "data_type": "TEXT"}
                        for k in ("rpt_section", "rpt_item", "rpt_value")],
            "rows": report_rows(report, self.lang) if report else [],
            "summary_metrics": (report or {}).get("rows") or {},
        }

    def _refresh_impact(self, tx: dict[str, Any]) -> None:
        try:
            self.view_analytics.set_result(self._receipt_analysis(tx))
        except Exception:
            # Receipt rendering is outside the verified transaction.
            self.statusBar().showMessage(t("nav_analytics", self.lang) + " — " + t("operation_failed", self.lang))

    def _compute_analytics(
        self, template_id: str, date_col: str, amount_col: str, dev_col: str = "", key_col: str = "", valuation: str = ""
    ) -> dict[str, Any]:
        if template_id == "A7":
            active = (tx for tx in self.engine.list_transactions() if tx.get("state") == "COMMITTED_VERIFIED")
            return self._receipt_analysis(max(active, key=lambda tx: tx.get("updated_at_utc") or "", default={}))
        if template_id == "A8":
            hist = [
                {"month": str(ev.get("timestamp_utc", ""))[:7], "control_id": cid, "status": st}
                for ev in self.engine.list_audit_events(500)
                for cid, st in (ev.get("control_statuses") or {}).items()
            ]
            return an_mod.a8_control_trend(hist)
        src = self.state.get("source_path")
        if not src:
            return {}
        bundle = read_dataset_bundle(
            src,
            self.state.get("source_sheet"),
            role="source",
            column_overrides=dict(self.state.get("column_overrides") or {}),
        )
        headers, rows = bundle.headers, bundle.rows
        dicts = [dict(zip(headers, r)) for r in rows]
        dev_use, key_use = dev_col, key_col
        roles = {"A2": [date_col, amount_col], "A3": [key_col, dev_col, amount_col],
                 "A4": [date_col, dev_col, amount_col], "A5": [date_col, dev_col],
                 "A6": [key_col, amount_col], "A9": [date_col, amount_col]}
        selected = roles.get(template_id, [])
        if len(set(selected)) != len(selected) or any(c not in headers for c in selected):
            raise ValueError(t("analysis_roles", self.lang))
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
            return an_mod.a3_breakdown_company(dicts, key_use, dev_use, amount_col)
        if template_id == "A4":
            import datetime as dt
            if not valuation:
                raise ValueError(t("valuation_required", self.lang))
            cutoff = dt.date.fromisoformat(valuation)
            return an_mod.a4_chain_ladder(dicts, date_col, dev_use, amount_col, cutoff, cutoff)
        if template_id == "A5":
            return an_mod.a5_reporting_delay(dicts, date_col, dev_use, key_col=key_use)
        if template_id == "A6":
            return an_mod.a6_large_losses(dicts, key_use, amount_col)
        if template_id == "A9":
            return an_mod.a9_frequency_severity(dicts, date_col, amount_col, key_col=key_use or None)
        return an_mod.a1_profile(headers, rows)

    def start_analytics(self, template_id: str, date_col: str, amount_col: str, dev_col: str = "", key_col: str = "") -> None:
        if not self.state.get("source_path") and template_id not in ("A7", "A8"):
            return
        valuation = ""
        if template_id == "A4":
            valuation, ok = QInputDialog.getText(self, "A4", t("valuation_required", self.lang))
            if not ok:
                return
        self._run_async(
            self._compute_analytics,
            self.view_analytics.set_result,
            template_id,
            date_col,
            amount_col,
            dev_col,
            key_col,
            valuation,
            stage="analytics",
        )

    def run_analytics(self, template_id: str, date_col: str, amount_col: str, dev_col: str = "", key_col: str = "", valuation: str = "") -> None:
        out = self._compute_analytics(template_id, date_col, amount_col, dev_col, key_col, valuation)
        if out:
            self.view_analytics.set_result(out)

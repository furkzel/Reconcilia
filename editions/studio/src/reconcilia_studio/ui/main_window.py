"""Main window wiring navigation rail, all 9 views, background workers, and Studio engines."""
from __future__ import annotations

import uuid
from pathlib import Path
from typing import Any

from PySide6.QtWidgets import (
    QHBoxLayout,
    QLabel,
    QListWidget,
    QMainWindow,
    QMessageBox,
    QStackedWidget,
    QStatusBar,
    QVBoxLayout,
    QWidget,
)

from ..core import analytics as an_mod
from ..core.profiles import ProfileStore, build_mapping_plan, make_company_profile, suggest_column_mappings
from ..core.readers import df_to_headers_rows, read_dataset_df
from ..i18n import normalize_lang, t
from ..tx.engine import ReconciliaTxEngine
from .views import (
    AnalyticsView,
    AuditView,
    FiltersView,
    MappingView,
    PreflightView,
    RecoveryView,
    SettingsView,
    SourcesView,
    TransferView,
)
from .workers import FunctionWorker


class MainWindow(QMainWindow):
    def __init__(self, workspace: str | Path = ".reconcilia", lang: str = "tr") -> None:
        super().__init__()
        self.lang = normalize_lang(lang)
        self.workspace = Path(workspace)
        self.engine = ReconciliaTxEngine(self.workspace)
        self.profiles = ProfileStore(self.workspace / "profiles.sqlite3")
        self._workers: list[FunctionWorker] = []

        self.state: dict[str, Any] = {
            "workspace": str(self.workspace),
            "lang": self.lang,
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

        # Header bar
        hdr = QHBoxLayout()
        self.lbl_title = QLabel()
        self.lbl_title.setObjectName("BannerTitle")
        self.lbl_badge = QLabel("OFFLINE • DECIMAL • K01–K30")
        self.lbl_badge.setObjectName("OfflineBadge")
        hdr.addWidget(self.lbl_title, 1)
        hdr.addWidget(self.lbl_badge)
        outer.addLayout(hdr)

        # Body: nav rail + 9-view stack
        body = QHBoxLayout()
        self.nav_rail = QListWidget()
        self.nav_rail.setObjectName("NavRail")
        self.nav_rail.setFixedWidth(230)
        self.stack = QStackedWidget()
        body.addWidget(self.nav_rail)
        body.addWidget(self.stack, 1)
        outer.addLayout(body, 1)

        self.view_sources = SourcesView(self.state, self.run_inspect)
        self.view_mapping = MappingView(self.state, self.run_automap, self.save_profile, self.load_profile)
        self.view_filters = FiltersView(self.state)
        self.view_preflight = PreflightView(self.state, self.run_preflight)
        self.view_transfer = TransferView(self.state, self.run_transfer)
        self.view_audit = AuditView(self.refresh_audit, self.verify_audit)
        self.view_recovery = RecoveryView(self.refresh_transactions, self.run_rollback)
        self.view_analytics = AnalyticsView(self.run_analytics)
        self.view_settings = SettingsView(self.state, self.set_language)

        self._views = [
            self.view_sources,
            self.view_mapping,
            self.view_filters,
            self.view_preflight,
            self.view_transfer,
            self.view_audit,
            self.view_recovery,
            self.view_analytics,
            self.view_settings,
        ]
        for v in self._views:
            self.stack.addWidget(v)

        self.nav_rail.currentRowChanged.connect(self.stack.setCurrentIndex)
        self.setStatusBar(QStatusBar())
        self.retranslate_ui()
        self.nav_rail.setCurrentRow(0)
        self.refresh_audit()
        self.refresh_transactions()

    def _run_async(self, fn: Any, on_ok: Any, *args: Any, **kwargs: Any) -> None:
        w = FunctionWorker(fn, *args, **kwargs)
        self._workers.append(w)

        def _cleanup() -> None:
            if w in self._workers:
                self._workers.remove(w)

        w.finished_ok.connect(on_ok)
        w.failed.connect(lambda err: QMessageBox.warning(self, "Reconcilia Studio", err))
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
            "nav_sources",
            "nav_mapping",
            "nav_filters",
            "nav_preflight",
            "nav_transfer",
            "nav_audit",
            "nav_recovery",
            "nav_analytics",
            "nav_settings",
        ]
        cur_row = max(0, self.nav_rail.currentRow())
        self.nav_rail.blockSignals(True)
        self.nav_rail.clear()
        for k in nav_keys:
            self.nav_rail.addItem(t(k, self.lang))
        self.nav_rail.setCurrentRow(cur_row)
        self.nav_rail.blockSignals(False)

        for v in self._views:
            v.retranslate_ui(self.lang)
        self.statusBar().showMessage(t("lbl_status_ready", self.lang))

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

    def run_inspect(self) -> None:
        src = self.state.get("source_path")
        if not src:
            return
        res = self.engine.inspect_source(src, self.state.get("source_sheet"))
        self.state["source_headers"] = res.get("preview_headers", [])
        self.view_sources.apply_inspection(res)
        self.run_automap()
        self.refresh_audit()

    def run_automap(self) -> None:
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

    def save_profile(self, name: str) -> None:
        prof = make_company_profile(name, name.upper()[:10], self.state.get("mappings", []), {})
        self.profiles.save_profile(prof)
        self.view_mapping.refresh_mappings(self.state.get("mappings", []), self.profiles.list_profiles())

    def load_profile(self, name: str) -> None:
        prof = self.profiles.load_profile(name)
        if prof:
            self.statusBar().showMessage(f"Loaded profile {prof['profile_name']}")

    def run_preflight(self) -> None:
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
        )
        self.state["last_tx_id"] = res["transaction"]["transaction_id"]
        self.view_preflight.apply_preflight(res)
        self.refresh_audit()
        self.refresh_transactions()

    def run_transfer(self, ack_phrase: str) -> None:
        tx_id = self.state.get("last_tx_id")
        if not tx_id:
            self.run_preflight()
            tx_id = self.state.get("last_tx_id")
        if not tx_id:
            return
        res = self.engine.execute_transfer(tx_id, operator_ack_phrase=ack_phrase or None)
        self.view_transfer.apply_transfer_result(res)
        self.refresh_audit()
        self.refresh_transactions()

    def run_rollback(self, tx_id: str) -> None:
        res = self.engine.rollback_transaction(tx_id)
        self.view_recovery.lbl_status.setText(res["transaction"]["state"])
        self.refresh_audit()
        self.refresh_transactions()

    def refresh_audit(self) -> None:
        self.view_audit.set_events(self.engine.list_audit_events())

    def verify_audit(self) -> None:
        ok, _, cnt = self.engine.verify_audit_chain()
        msg = t("msg_chain_valid", self.lang) if ok else t("msg_chain_broken", self.lang)
        self.view_audit.set_verify_result(ok, msg, cnt)

    def refresh_transactions(self) -> None:
        self.view_recovery.set_transactions(self.engine.list_transactions())

    def run_analytics(self, template_id: str, date_col: str, amount_col: str) -> None:
        src = self.state.get("source_path")
        if not src:
            return
        df, _ = read_dataset_df(src, self.state.get("source_sheet"))
        headers, rows = df_to_headers_rows(df)
        dicts = [dict(zip(headers, r)) for r in rows]
        if template_id == "A1":
            out = an_mod.a1_profile(headers, rows)
        elif template_id == "A2":
            out = an_mod.a2_mom_zscore(dicts, date_col, amount_col)
        elif template_id == "A3":
            out = an_mod.a3_breakdown_company(dicts, headers[0], headers[min(1, len(headers) - 1)], amount_col)
        elif template_id == "A4":
            import datetime as dt
            dev_col = headers[min(2, len(headers) - 1)]
            out = an_mod.a4_chain_ladder(dicts, date_col, dev_col, amount_col, dt.date.today(), dt.date.today())
        elif template_id == "A5":
            dev_col = headers[min(2, len(headers) - 1)]
            out = an_mod.a5_reporting_delay(dicts, date_col, dev_col, key_col=headers[0])
        elif template_id == "A6":
            out = an_mod.a6_large_losses(dicts, headers[0], amount_col)
        elif template_id == "A7":
            txs = [{"event_type": tx.get("state"), "undone": tx.get("state") == "ROLLED_BACK_VERIFIED", "rows": tx.get("written_rows", 0)} for tx in self.engine.list_transactions() if tx.get("state") in ("COMMITTED_VERIFIED", "ROLLED_BACK_VERIFIED")]
            out = an_mod.a7_transfer_impact(txs)
        elif template_id == "A8":
            hist = [{"month": str(ev.get("timestamp_utc", ""))[:7], "control_id": cid, "status": st} for ev in self.engine.list_audit_events(500) for cid, st in (ev.get("control_statuses") or {}).items()]
            out = an_mod.a8_control_trend(hist)
        elif template_id == "A9":
            out = an_mod.a9_frequency_severity(dicts, date_col, amount_col, key_col=headers[0])
        else:
            out = an_mod.a1_profile(headers, rows)
        self.view_analytics.set_result(out)

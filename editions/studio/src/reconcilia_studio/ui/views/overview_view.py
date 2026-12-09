"""Studio Overview Dashboard: real operational state, active set, recovery alerts & direct actions."""
from __future__ import annotations

from pathlib import Path
from typing import Any

from PySide6.QtCore import Qt
from PySide6.QtWidgets import (
    QAbstractItemView,
    QFrame,
    QGridLayout,
    QHBoxLayout,
    QLabel,
    QPushButton,
    QTableView,
    QVBoxLayout,
    QWidget,
)

from ...i18n import t
from ...i18n.messages import tx_state_text
from ..models import MatrixTableModel


def _kpi_card(title: str = "") -> tuple[QFrame, QLabel, QLabel, QLabel]:
    card = QFrame()
    card.setObjectName("CardFrame")
    lay = QVBoxLayout(card)
    lay.setContentsMargins(12, 10, 12, 10)
    lay.setSpacing(4)
    lbl_t = QLabel(title)
    lbl_t.setObjectName("MutedLabel")
    lbl_v = QLabel("—")
    lbl_v.setObjectName("KpiValue")
    lbl_v.setWordWrap(True)
    lbl_v.setTextFormat(Qt.TextFormat.PlainText)
    lbl_s = QLabel("—")
    lbl_s.setObjectName("MutedLabel")
    lbl_s.setWordWrap(True)
    lay.addWidget(lbl_t)
    lay.addWidget(lbl_v)
    lay.addWidget(lbl_s)
    return card, lbl_t, lbl_v, lbl_s


class OverviewView(QWidget):
    """Action-first operational overview driven purely by live workspace telemetry."""

    def __init__(
        self,
        state: dict[str, Any],
        on_start_transfer: Any,
        on_open_sets: Any,
        on_resume_recovery: Any,
        on_undo_last: Any,
        parent: QWidget | None = None,
    ) -> None:
        super().__init__(parent)
        self.state = state
        self.lang = "tr"
        self.tx_model = MatrixTableModel()
        self._last_undo_id: str | None = None

        root = QVBoxLayout(self)
        root.setSpacing(12)

        # Conditional Recovery / Incomplete Transaction Banner
        self.banner_recovery = QFrame()
        self.banner_recovery.setObjectName("AlertBanner")
        b_lay = QHBoxLayout(self.banner_recovery)
        self.lbl_recovery_alert = QLabel()
        self.lbl_recovery_alert.setWordWrap(True)
        self.btn_resume_recovery = QPushButton()
        self.btn_resume_recovery.setObjectName("DangerButton")
        b_lay.addWidget(self.lbl_recovery_alert, 1)
        b_lay.addWidget(self.btn_resume_recovery)
        self.banner_recovery.setVisible(False)
        root.addWidget(self.banner_recovery)

        # Action Bar
        actions = QHBoxLayout()
        self.btn_new_transfer = QPushButton()
        self.btn_new_transfer.setObjectName("PrimaryButton")
        self.btn_open_sets = QPushButton()
        self.btn_undo_last = QPushButton()
        self.btn_undo_last.setObjectName("DangerButton")
        actions.addWidget(self.btn_new_transfer)
        actions.addWidget(self.btn_open_sets)
        actions.addWidget(self.btn_undo_last)
        actions.addStretch(1)
        root.addLayout(actions)

        # 2x3 Real KPI Grid
        grid = QGridLayout()
        grid.setSpacing(10)
        c1, self.lbl_k_set_t, self.lbl_k_set_v, self.lbl_k_set_s = _kpi_card()
        c2, self.lbl_k_per_t, self.lbl_k_per_v, self.lbl_k_per_s = _kpi_card()
        c3, self.lbl_k_ready_t, self.lbl_k_ready_v, self.lbl_k_ready_s = _kpi_card()
        c4, self.lbl_k_last_t, self.lbl_k_last_v, self.lbl_k_last_s = _kpi_card()
        c5, self.lbl_k_rec_t, self.lbl_k_rec_v, self.lbl_k_rec_s = _kpi_card()
        c6, self.lbl_k_cov_t, self.lbl_k_cov_v, self.lbl_k_cov_s = _kpi_card()
        grid.addWidget(c1, 0, 0)
        grid.addWidget(c2, 0, 1)
        grid.addWidget(c3, 0, 2)
        grid.addWidget(c4, 1, 0)
        grid.addWidget(c5, 1, 1)
        grid.addWidget(c6, 1, 2)
        root.addLayout(grid)

        self.lbl_recent_title = QLabel()
        self.lbl_recent_title.setObjectName("SectionHeader")
        root.addWidget(self.lbl_recent_title)

        self.tbl_recent = QTableView()
        self.tbl_recent.setModel(self.tx_model)
        self.tbl_recent.setAlternatingRowColors(True)
        self.tbl_recent.setSelectionBehavior(QAbstractItemView.SelectionBehavior.SelectRows)
        self.tbl_recent.horizontalHeader().setStretchLastSection(True)
        root.addWidget(self.tbl_recent, 1)

        self.btn_new_transfer.clicked.connect(on_start_transfer)
        self.btn_open_sets.clicked.connect(on_open_sets)
        self.btn_resume_recovery.clicked.connect(on_resume_recovery)
        self.btn_undo_last.clicked.connect(lambda: on_undo_last(self._last_undo_id))
        self.retranslate_ui("tr")

    def retranslate_ui(self, lang: str) -> None:
        self.lang = lang
        self.btn_new_transfer.setText(t("btn_new_transfer", lang))
        self.btn_open_sets.setText(t("btn_open_sets", lang))
        self.btn_resume_recovery.setText(t("btn_resume_recovery", lang))
        self.btn_undo_last.setText(t("btn_rollback", lang))
        for label, key in (
            (self.lbl_k_set_t, "active_set"), (self.lbl_k_per_t, "period_and_semantics"),
            (self.lbl_k_ready_t, "readiness"), (self.lbl_k_last_t, "last_operation"),
            (self.lbl_k_rec_t, "reconciliation"), (self.lbl_k_cov_t, "ov_open_issues"),
            (self.lbl_recent_title, "recent_transactions"),
        ):
            label.setText(t(key, lang))

    def refresh_dashboard(
        self,
        *,
        active_set: dict[str, Any] | None,
        period_cfg: dict[str, Any],
        transactions: list[dict[str, Any]],
        last_preflight: dict[str, Any] | None,
        unresolved_count: int,
    ) -> None:
        self.banner_recovery.setVisible(unresolved_count > 0)
        self.lbl_recovery_alert.setText(t("unresolved", self.lang, count=unresolved_count))

        if active_set:
            self.lbl_k_set_v.setText(str(active_set.get("set_name", "—")))
            self.lbl_k_set_s.setText(f"v{active_set.get('version', 1)} · {active_set.get('source_edition', 'studio')}")
        else:
            self.lbl_k_set_v.setText("—")
            self.lbl_k_set_s.setText(t("no_active_set", self.lang))

        sem = period_cfg.get("period_semantics") or {}
        self.lbl_k_per_v.setText(str(sem.get("accounting_period") or "—"))
        kind = t(sem["dataset_kind"], self.lang) if sem.get("dataset_kind") else "—"
        load = t(sem["load_semantics"], self.lang) if sem.get("load_semantics") else "—"
        self.lbl_k_per_s.setText(f"{kind} / {load}")

        mappings = self.state.get("mappings") or []
        src = bool(self.state.get("source_path"))
        tgt = bool(self.state.get("target_path"))
        if last_preflight:
            st = str(last_preflight.get("transaction", {}).get("state", "—"))
            self.lbl_k_ready_v.setText(tx_state_text(st, self.lang))
            self.lbl_k_ready_s.setText(f'{t("rows", self.lang)} · {last_preflight.get("filtered_row_count", 0)}')
        elif src and tgt:
            self.lbl_k_ready_v.setText(t("awaiting_preflight", self.lang))
            self.lbl_k_ready_s.setText(t("mapped_count", self.lang, count=len(mappings)))
        else:
            self.lbl_k_ready_v.setText(t("idle", self.lang))
            self.lbl_k_ready_s.setText(t("missing_files", self.lang))

        if transactions:
            latest = transactions[0]
            self.lbl_k_last_v.setText(tx_state_text(latest.get("state", "—"), self.lang))
            self.lbl_k_last_s.setText(t("written_rows", self.lang, count=latest.get("written_rows", 0)))
        else:
            self.lbl_k_last_v.setText("—")
            self.lbl_k_last_s.setText("")

        latest_transfer = next((tx for tx in transactions if tx.get("state") in (
            "COMMITTED_VERIFIED", "ROLLED_BACK_VERIFIED", "UNCERTAIN_REQUIRES_RECOVERY",
        )), None)
        self.lbl_k_rec_v.setText(tx_state_text(latest_transfer["state"], self.lang) if latest_transfer else "—")
        self.lbl_k_rec_s.setText(latest_transfer.get("updated_at_utc", "") if latest_transfer else "")
        self._last_undo_id = (
            latest_transfer["transaction_id"] if latest_transfer
            and latest_transfer["state"] == "COMMITTED_VERIFIED" and not unresolved_count else None
        )
        self.btn_undo_last.setVisible(self._last_undo_id is not None)

        if last_preflight and "evaluation" in last_preflight:
            summ = last_preflight["evaluation"]["summary"]
            # Plain counts, never a coverage percentage presented as success.
            counts = summ.get("counts_by_status") or {}
            self.lbl_k_cov_v.setText(str(int(counts.get("BLOCK", 0)) + int(counts.get("ERROR", 0))))
            self.lbl_k_cov_s.setText(t("ov_issue_counts", self.lang, warn=int(counts.get("WARN", 0))))
        else:
            self.lbl_k_cov_v.setText("—")
            self.lbl_k_cov_s.setText(t("not_run", self.lang))

        headers = [t(key, self.lang) for key in ("transaction_id", "status", "mode", "rows", "target", "updated_utc")]
        rows = [
            [
                str(tx.get("transaction_id", ""))[:8],
                tx_state_text(tx.get("state", ""), self.lang),
                t(f'mode_{tx["studio_mode"]}', self.lang) if tx.get("studio_mode") in ("generate", "preserve_update") else "—",
                tx.get("written_rows", 0),
                Path(str(tx.get("target_path", ""))).name,  # file name only: no local directory paths on screen
                tx.get("updated_at_utc", ""),
            ]
            for tx in transactions[:12]
        ]
        self.tx_model.set_data(headers, rows)
        self.tbl_recent.resizeColumnsToContents()
        for col in range(len(headers)):
            self.tbl_recent.setColumnWidth(col, min(260, max(85, self.tbl_recent.columnWidth(col) + 12)))

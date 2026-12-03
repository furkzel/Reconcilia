"""Studio Overview Dashboard: real operational state, active set, recovery alerts & direct actions."""
from __future__ import annotations

from typing import Any

from PySide6.QtWidgets import (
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
        parent: QWidget | None = None,
    ) -> None:
        super().__init__(parent)
        self.state = state
        self.lang = "tr"
        self.tx_model = MatrixTableModel()

        root = QVBoxLayout(self)
        root.setSpacing(12)

        # Conditional Recovery / Incomplete Transaction Banner
        self.banner_recovery = QFrame()
        self.banner_recovery.setObjectName("AlertBanner")
        b_lay = QHBoxLayout(self.banner_recovery)
        self.lbl_recovery_alert = QLabel()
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
        self.lbl_workspace_hint = QLabel()
        self.lbl_workspace_hint.setObjectName("MutedLabel")
        actions.addWidget(self.btn_new_transfer)
        actions.addWidget(self.btn_open_sets)
        actions.addWidget(self.lbl_workspace_hint, 1)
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
        self.tbl_recent.horizontalHeader().setStretchLastSection(True)
        root.addWidget(self.tbl_recent, 1)

        self.btn_new_transfer.clicked.connect(on_start_transfer)
        self.btn_open_sets.clicked.connect(on_open_sets)
        self.btn_resume_recovery.clicked.connect(on_resume_recovery)
        self.retranslate_ui("tr")

    def retranslate_ui(self, lang: str) -> None:
        self.lang = "en" if str(lang).lower().startswith("en") else "tr"
        is_tr = self.lang == "tr"
        self.btn_new_transfer.setText(t("btn_new_transfer", lang))
        self.btn_open_sets.setText(t("btn_open_sets", lang))
        self.btn_resume_recovery.setText(t("btn_resume_recovery", lang))
        self.lbl_workspace_hint.setText(
            f"Çalışma Alanı: {self.state.get('workspace', '.reconcilia')}"
            if is_tr
            else f"Workspace: {self.state.get('workspace', '.reconcilia')}"
        )
        self.lbl_k_set_t.setText("Aktif Set" if is_tr else "Active Set")
        self.lbl_k_per_t.setText("Dönem & Semantik" if is_tr else "Period & Semantics")
        self.lbl_k_ready_t.setText("Aktarım Hazırlığı" if is_tr else "Transfer Readiness")
        self.lbl_k_last_t.setText("Son İşlem" if is_tr else "Last Operation")
        self.lbl_k_rec_t.setText("Mutabakat Durumu" if is_tr else "Reconciliation Outcome")
        self.lbl_k_cov_t.setText("Kontrol Kapsamı" if is_tr else "Control Coverage")
        self.lbl_recent_title.setText("Son İşlemler (Canlı Veritabanı)" if is_tr else "Recent Transactions (Live Store)")
        self.lbl_recovery_alert.setText(
            "Tamamlanmamış / kurtarma bekleyen işlem bulundu."
            if is_tr
            else "Unresolved / pending recovery transaction detected."
        )

    def refresh_dashboard(
        self,
        *,
        active_set: dict[str, Any] | None,
        period_cfg: dict[str, Any],
        transactions: list[dict[str, Any]],
        last_preflight: dict[str, Any] | None,
        unresolved_count: int,
    ) -> None:
        is_tr = self.lang == "tr"
        self.banner_recovery.setVisible(unresolved_count > 0)

        if active_set:
            self.lbl_k_set_v.setText(str(active_set.get("set_name", "—")))
            self.lbl_k_set_s.setText(f"v{active_set.get('version', 1)} · {active_set.get('source_edition', 'studio')}")
        else:
            self.lbl_k_set_v.setText("—")
            self.lbl_k_set_s.setText("Henüz set seçilmedi" if is_tr else "No set active")

        sem = period_cfg.get("period_semantics") or {}
        self.lbl_k_per_v.setText(str(sem.get("accounting_period") or "—"))
        self.lbl_k_per_s.setText(f"{sem.get('dataset_kind', '—')} / {sem.get('load_semantics', '—')}")

        mappings = self.state.get("mappings") or []
        src = bool(self.state.get("source_path"))
        tgt = bool(self.state.get("target_path"))
        if last_preflight:
            st = str(last_preflight.get("transaction", {}).get("state", "—"))
            self.lbl_k_ready_v.setText(st)
            self.lbl_k_ready_s.setText(f"Satır/Row={last_preflight.get('filtered_row_count', 0)}")
        elif src and tgt and mappings:
            self.lbl_k_ready_v.setText("HAZIR" if is_tr else "MAPPED")
            self.lbl_k_ready_s.setText(f"{len(mappings)} eşleştirme" if is_tr else f"{len(mappings)} mappings")
        else:
            self.lbl_k_ready_v.setText("BEKLEMEDE" if is_tr else "IDLE")
            self.lbl_k_ready_s.setText("Kaynak/Hedef seçilmedi" if is_tr else "Select source & target")

        if transactions:
            latest = transactions[0]
            self.lbl_k_last_v.setText(str(latest.get("state", "—")))
            self.lbl_k_last_s.setText(f"{latest.get('transaction_id', '')[:12]} · {latest.get('written_rows', 0)} satır")
            committed = [tx for tx in transactions if tx.get("state") == "COMMITTED_VERIFIED"]
            if committed:
                self.lbl_k_rec_v.setText("DOĞRULANDI" if is_tr else "VERIFIED")
                self.lbl_k_rec_s.setText(f"{committed[0].get('written_rows', 0)} satır · {committed[0].get('updated_at_utc', '')[:19]}")
            else:
                self.lbl_k_rec_v.setText("—")
                self.lbl_k_rec_s.setText("Henüz onaylı aktarım yok" if is_tr else "No committed transfer yet")
        else:
            self.lbl_k_last_v.setText("—")
            self.lbl_k_last_s.setText("İşlem geçmişi boş" if is_tr else "No transaction history")
            self.lbl_k_rec_v.setText("—")
            self.lbl_k_rec_s.setText("Henüz aktarım yok" if is_tr else "No transfers yet")

        if last_preflight and "evaluation" in last_preflight:
            summ = last_preflight["evaluation"]["summary"]
            self.lbl_k_cov_v.setText(f"{summ.get('weighted_coverage_pct', 0)}%")
            self.lbl_k_cov_s.setText(f"Kalite/Quality: {summ.get('quality_score_measured', '—')}")
        else:
            self.lbl_k_cov_v.setText("—")
            self.lbl_k_cov_s.setText("Ön kontrol henüz koşmadı" if is_tr else "Preflight not run")

        headers = ["Tx ID", "State", "Mode", "Rows", "Target", "Updated (UTC)"]
        rows = [
            [
                tx.get("transaction_id", ""),
                tx.get("state", ""),
                tx.get("studio_mode", ""),
                tx.get("written_rows", 0),
                tx.get("target_path", ""),
                tx.get("updated_at_utc", ""),
            ]
            for tx in transactions[:12]
        ]
        self.tx_model.set_data(headers, rows)
        self.tbl_recent.resizeColumnsToContents()

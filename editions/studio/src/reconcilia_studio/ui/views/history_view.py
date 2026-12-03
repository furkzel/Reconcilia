"""Unified History & Recovery View combining tamper-evident Audit Log and K29 Recovery."""
from __future__ import annotations

from typing import Any

from PySide6.QtWidgets import (
    QFrame,
    QHBoxLayout,
    QLabel,
    QLineEdit,
    QPushButton,
    QTabWidget,
    QVBoxLayout,
    QWidget,
)

from .audit_view import AuditView
from .recovery_view import RecoveryView


class HistoryView(QWidget):
    """Combines Transaction History, Recovery / Rollback, and Audit Chain Verification."""

    def __init__(self, audit_view: AuditView, recovery_view: RecoveryView, parent: QWidget | None = None) -> None:
        super().__init__(parent)
        self.lang = "tr"
        self.audit_view = audit_view
        self.recovery_view = recovery_view
        self._all_events: list[dict[str, Any]] = []

        root = QVBoxLayout(self)
        root.setSpacing(8)

        self.banner = QFrame()
        self.banner.setObjectName("AlertBanner")
        b_lay = QHBoxLayout(self.banner)
        self.lbl_alert = QLabel()
        self.btn_focus_recovery = QPushButton()
        b_lay.addWidget(self.lbl_alert, 1)
        b_lay.addWidget(self.btn_focus_recovery)
        self.banner.setVisible(False)
        root.addWidget(self.banner)

        filter_row = QHBoxLayout()
        self.lbl_search = QLabel("Filtre:")
        self.ed_search = QLineEdit()
        filter_row.addWidget(self.lbl_search)
        filter_row.addWidget(self.ed_search, 1)
        root.addLayout(filter_row)

        self.tabs = QTabWidget()
        self.tabs.addTab(recovery_view, "İşlemler & Geri Alma")
        self.tabs.addTab(audit_view, "Denetim Zinciri")
        root.addWidget(self.tabs, 1)

        self.ed_search.textChanged.connect(self._apply_event_filter)
        self.btn_focus_recovery.clicked.connect(lambda: self.tabs.setCurrentIndex(0))
        self.retranslate_ui("tr")

    def set_events(self, events: list[dict[str, Any]]) -> None:
        self._all_events = list(events)
        self._apply_event_filter()

    def set_unresolved_count(self, count: int) -> None:
        self.banner.setVisible(count > 0)
        is_tr = self.lang == "tr"
        self.lbl_alert.setText(
            f"{count} tamamlanmamış işlem kurtarma / inceleme bekliyor."
            if is_tr
            else f"{count} incomplete transaction(s) awaiting recovery / review."
        )

    def _apply_event_filter(self) -> None:
        q = self.ed_search.text().strip().lower()
        if not q:
            self.audit_view.set_events(self._all_events)
            return
        filtered = [
            ev
            for ev in self._all_events
            if q in str(ev.get("transaction_id", "")).lower()
            or q in str(ev.get("event_type", "")).lower()
            or q in str(ev.get("summary_message", "")).lower()
        ]
        self.audit_view.set_events(filtered)

    def retranslate_ui(self, lang: str) -> None:
        self.lang = "en" if str(lang).lower().startswith("en") else "tr"
        is_tr = self.lang == "tr"
        self.lbl_search.setText("Denetim Ara:" if is_tr else "Filter Audit:")
        self.ed_search.setPlaceholderText("Tx ID / Olay / Özet..." if is_tr else "Tx ID / Event / Summary...")
        self.tabs.setTabText(0, "İşlemler && Geri Alma" if is_tr else "Transactions && Recovery")
        self.tabs.setTabText(1, "Denetim Zinciri" if is_tr else "Audit Log Chain")
        self.btn_focus_recovery.setText("İşlemlere Git" if is_tr else "Go to Transactions")

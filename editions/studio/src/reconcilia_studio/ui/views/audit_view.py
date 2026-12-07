"""View 6: Cryptographic AuditEvent Ledger & Hash-Chain Verifier."""
from __future__ import annotations

from typing import Any

from PySide6.QtWidgets import QAbstractItemView, QHBoxLayout, QLabel, QPushButton, QTableView, QVBoxLayout, QWidget

from ...i18n import t
from ..models import MatrixTableModel


class AuditView(QWidget):
    def __init__(self, on_refresh_audit: Any, on_verify_chain: Any, parent: QWidget | None = None) -> None:
        super().__init__(parent)
        self.lang = "tr"
        self._events: list[dict[str, Any]] = []
        self.model = MatrixTableModel()
        root = QVBoxLayout(self)

        bar = QHBoxLayout()
        self.btn_refresh = QPushButton()
        self.btn_verify = QPushButton()
        self.lbl_chain = QLabel("-")
        bar.addWidget(self.btn_refresh)
        bar.addWidget(self.btn_verify)
        bar.addWidget(self.lbl_chain, 1)
        root.addLayout(bar)

        self.tbl_audit = QTableView()
        self.tbl_audit.setModel(self.model)
        self.tbl_audit.setAlternatingRowColors(True)
        self.tbl_audit.setSelectionBehavior(QAbstractItemView.SelectionBehavior.SelectRows)
        self.tbl_audit.horizontalHeader().setStretchLastSection(True)
        root.addWidget(self.tbl_audit, 1)

        self.btn_refresh.clicked.connect(on_refresh_audit)
        self.btn_verify.clicked.connect(on_verify_chain)
        self.retranslate_ui("tr")

    def retranslate_ui(self, lang: str) -> None:
        self.lang = lang
        self.btn_refresh.setText(t("btn_refresh", lang))
        self.btn_verify.setText(t("btn_verify_audit", lang))
        self.set_events(self._events)

    def set_events(self, events: list[dict[str, Any]]) -> None:
        self._events = events
        headers = [t(key, self.lang) for key in ("timestamp_utc", "event", "outcome", "transaction_id", "summary", "event_hash")]
        rows = [
            [
                ev.get("timestamp_utc", ""),
                ev.get("event_type", ""),
                ev.get("outcome", ""),
                (ev.get("transaction_id") or "")[:8],
                ev.get("summary_message", ""),
                ev.get("event_hash", "")[:16],
            ]
            for ev in events
        ]
        self.model.set_data(headers, rows)
        self.tbl_audit.resizeColumnsToContents()
        for col in range(len(headers)):
            self.tbl_audit.setColumnWidth(col, min(340, max(85, self.tbl_audit.columnWidth(col))))

    def set_verify_result(self, valid: bool, msg: str, count: int) -> None:
        self.lbl_chain.setText(f"{msg} ({count})")

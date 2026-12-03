"""View 7: Transaction History, Rollback & K29 Recovery Panel."""
from __future__ import annotations

from typing import Any

from PySide6.QtWidgets import QHBoxLayout, QLabel, QPushButton, QTableView, QVBoxLayout, QWidget

from ...i18n import t
from ..models import MatrixTableModel


class RecoveryView(QWidget):
    def __init__(self, on_refresh_tx: Any, on_rollback_tx: Any, parent: QWidget | None = None) -> None:
        super().__init__(parent)
        self.on_rollback_tx = on_rollback_tx
        self.model = MatrixTableModel()
        self._tx_ids: list[str] = []

        root = QVBoxLayout(self)
        bar = QHBoxLayout()
        self.btn_refresh = QPushButton()
        self.btn_rollback = QPushButton()
        self.btn_rollback.setObjectName("DangerButton")
        self.lbl_status = QLabel("-")
        bar.addWidget(self.btn_refresh)
        bar.addWidget(self.btn_rollback)
        bar.addWidget(self.lbl_status, 1)
        root.addLayout(bar)

        self.tbl_tx = QTableView()
        self.tbl_tx.setModel(self.model)
        self.tbl_tx.horizontalHeader().setStretchLastSection(True)
        root.addWidget(self.tbl_tx, 1)

        self.btn_refresh.clicked.connect(on_refresh_tx)
        self.btn_rollback.clicked.connect(self._rollback_selected)
        self.retranslate_ui("tr")

    def retranslate_ui(self, lang: str) -> None:
        self.btn_refresh.setText(t("btn_refresh", lang))
        self.btn_rollback.setText(t("btn_rollback", lang))

    def set_transactions(self, txs: list[dict[str, Any]]) -> None:
        self._tx_ids = [tx["transaction_id"] for tx in txs]
        headers = ["Tx ID", "State", "Mode", "Rows", "Target", "Updated (UTC)"]
        rows = [
            [
                tx["transaction_id"],
                tx["state"],
                tx.get("studio_mode", ""),
                tx.get("written_rows", 0),
                tx.get("target_path", ""),
                tx.get("updated_at_utc", ""),
            ]
            for tx in txs
        ]
        self.model.set_data(headers, rows)
        self.tbl_tx.resizeColumnsToContents()

    def _rollback_selected(self) -> None:
        idx = self.tbl_tx.currentIndex()
        if idx.isValid() and 0 <= idx.row() < len(self._tx_ids):
            self.on_rollback_tx(self._tx_ids[idx.row()])
        elif self._tx_ids:
            self.on_rollback_tx(self._tx_ids[0])

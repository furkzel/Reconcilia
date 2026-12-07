"""View 7: Transaction History, Rollback & K29 Recovery Panel."""
from __future__ import annotations

import csv
from collections import Counter
from datetime import datetime
from typing import Any

from PySide6.QtWidgets import QAbstractItemView, QFileDialog, QHBoxLayout, QLabel, QMessageBox, QPushButton, QTableView, QVBoxLayout, QWidget

from ...i18n import t
from ...i18n.messages import tx_state_text
from ..models import MatrixTableModel


class RecoveryView(QWidget):
    def __init__(self, on_refresh_tx: Any, on_rollback_tx: Any, parent: QWidget | None = None) -> None:
        super().__init__(parent)
        self.on_rollback_tx = on_rollback_tx
        self.model = MatrixTableModel()
        self._transactions: list[dict[str, Any]] = []
        self._result: str | None = None
        self.lang = "tr"

        root = QVBoxLayout(self)
        bar = QHBoxLayout()
        self.btn_refresh = QPushButton()
        self.btn_rollback = QPushButton()
        self.btn_rollback.setObjectName("DangerButton")
        self.btn_export = QPushButton()
        self.lbl_status = QLabel("-")
        bar.addWidget(self.btn_refresh)
        bar.addWidget(self.btn_rollback)
        bar.addWidget(self.btn_export)
        bar.addWidget(self.lbl_status, 1)
        root.addLayout(bar)

        self.tbl_tx = QTableView()
        self.tbl_tx.setModel(self.model)
        self.tbl_tx.setAlternatingRowColors(True)
        self.tbl_tx.setSelectionBehavior(QAbstractItemView.SelectionBehavior.SelectRows)
        self.tbl_tx.horizontalHeader().setStretchLastSection(True)
        root.addWidget(self.tbl_tx, 1)

        self.btn_refresh.clicked.connect(on_refresh_tx)
        self.btn_rollback.clicked.connect(self._rollback_selected)
        self.btn_export.clicked.connect(self._export_summary)
        self.tbl_tx.selectionModel().currentChanged.connect(self._update_undo_button)
        self.retranslate_ui("tr")

    def retranslate_ui(self, lang: str) -> None:
        self.lang = lang
        self.btn_refresh.setText(t("btn_refresh", lang))
        self.btn_rollback.setText(t("btn_rollback", lang))
        self.btn_export.setText(t("manager_export", lang))
        self.set_transactions(self._transactions)
        if self._result:
            self.set_result(self._result)

    def set_transactions(self, txs: list[dict[str, Any]]) -> None:
        self._transactions = txs
        headers = [t(key, self.lang) for key in ("transaction_id", "status", "mode", "rows", "target", "updated_utc")]
        rows = [
            [
                tx["transaction_id"],
                tx_state_text(tx["state"], self.lang),
                t(f'mode_{tx["studio_mode"]}', self.lang) if tx.get("studio_mode") in ("generate", "preserve_update") else "—",
                tx.get("written_rows", 0),
                tx.get("target_path", ""),
                tx.get("updated_at_utc", ""),
            ]
            for tx in txs
        ]
        self.model.set_data(headers, rows)
        self.tbl_tx.resizeColumnsToContents()
        for col in range(len(headers)):
            self.tbl_tx.setColumnWidth(col, min(175, max(75, self.tbl_tx.columnWidth(col))))
        self._update_undo_button()
        self.btn_export.setEnabled(bool(txs))

    def set_result(self, state: str) -> None:
        self._result = state
        self.lbl_status.setText(tx_state_text(state, self.lang))
        self.lbl_status.setToolTip(state)

    def _selected_transaction(self) -> dict[str, Any] | None:
        idx = self.tbl_tx.currentIndex()
        return self._transactions[idx.row()] if idx.isValid() and 0 <= idx.row() < len(self._transactions) else None

    def _update_undo_button(self, *_args: Any) -> None:
        self.btn_rollback.setEnabled((self._selected_transaction() or {}).get("state") == "COMMITTED_VERIFIED")

    def _rollback_selected(self) -> None:
        tx = self._selected_transaction()
        if tx and tx["state"] == "COMMITTED_VERIFIED":
            self.on_rollback_tx(tx["transaction_id"])

    def _export_summary(self) -> None:
        path, _ = QFileDialog.getSaveFileName(self, t("manager_export", self.lang), "reconcilia_operations.csv", "CSV (*.csv)")
        if not path:
            return
        counts: Counter[tuple[str, str]] = Counter()
        rows: Counter[tuple[str, str]] = Counter()
        elapsed_seconds: Counter[tuple[str, str]] = Counter()
        for tx in self._transactions:
            timestamp = tx.get("updated_at_utc") or ""
            start = tx.get("started_at_utc") or ""
            key = (timestamp[:10], tx["state"])
            counts[key] += 1
            rows[key] += int(tx.get("written_rows") or 0)
            if start and timestamp:
                elapsed_seconds[key] += max(0, int(
                    (datetime.fromisoformat(timestamp) - datetime.fromisoformat(start)).total_seconds()
                ))
        try:
            with open(path, "w", encoding="utf-8-sig", newline="") as file:
                writer = csv.writer(file)
                writer.writerow(["date_utc", "outcome", "transactions", "rows", "elapsed_wall_seconds"])
                writer.writerows(
                    [date, state, count, rows[(date, state)], elapsed_seconds[(date, state)]]
                    for (date, state), count in sorted(counts.items())
                )
        except (OSError, ValueError) as exc:
            QMessageBox.warning(self, t("manager_export", self.lang), f'{t("operation_failed", self.lang)}\n{exc}')

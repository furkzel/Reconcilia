"""View 5: Manifest-Bound Transfer Execution, Lock Status & Post-Commit Reconciliation."""
from __future__ import annotations

from typing import Any

from PySide6.QtWidgets import (
    QFormLayout,
    QGroupBox,
    QHBoxLayout,
    QLabel,
    QLineEdit,
    QPlainTextEdit,
    QPushButton,
    QVBoxLayout,
    QWidget,
)

from ...i18n import t


class TransferView(QWidget):
    def __init__(self, state: dict[str, Any], on_execute_transfer: Any, parent: QWidget | None = None) -> None:
        super().__init__(parent)
        self.state = state
        self.on_execute_transfer = on_execute_transfer

        root = QVBoxLayout(self)
        self.grp_exec = QGroupBox()
        form = QFormLayout(self.grp_exec)
        self.ed_ack = QLineEdit("ONAYLIYORUM")
        self.lbl_ack = QLabel("Operator Acknowledgment:")
        form.addRow(self.lbl_ack, self.ed_ack)

        bar = QHBoxLayout()
        self.btn_transfer = QPushButton()
        self.lbl_tx_state = QLabel("-")
        bar.addWidget(self.btn_transfer)
        bar.addWidget(self.lbl_tx_state, 1)
        form.addRow(bar)
        root.addWidget(self.grp_exec)

        self.txt_result = QPlainTextEdit()
        self.txt_result.setReadOnly(True)
        root.addWidget(self.txt_result, 1)

        self.btn_transfer.clicked.connect(lambda: self.on_execute_transfer(self.ed_ack.text().strip()))
        self.retranslate_ui("tr")

    def retranslate_ui(self, lang: str) -> None:
        self.grp_exec.setTitle(t("nav_transfer", lang).replace("&", "&&"))
        self.btn_transfer.setText(t("btn_approve_transfer", lang))

    def apply_transfer_result(self, res: dict[str, Any]) -> None:
        import json
        tx = res.get("transaction", {})
        self.lbl_tx_state.setText(f"{tx.get('state')} | rows={tx.get('written_rows', 0)}")
        self.txt_result.setPlainText(json.dumps(res, ensure_ascii=False, indent=2, default=str))

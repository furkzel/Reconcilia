"""View 5: Manifest-Bound Transfer Execution, Lock Status & Post-Commit Reconciliation."""
from __future__ import annotations

from typing import Any

from PySide6.QtWidgets import (
    QHBoxLayout,
    QLabel,
    QPushButton,
    QVBoxLayout,
    QWidget,
)

from ...i18n import t
from ..status import is_failed_transfer, operator_state_key, operator_state_label


class TransferView(QWidget):
    def __init__(self, state: dict[str, Any], on_execute_transfer: Any, parent: QWidget | None = None) -> None:
        super().__init__(parent)
        self.state = state
        self.on_execute_transfer = on_execute_transfer
        self.lang = "tr"

        root = QVBoxLayout(self)
        self.lbl_review = QLabel()
        self.lbl_review.setWordWrap(True)
        root.addWidget(self.lbl_review)

        bar = QHBoxLayout()
        self.btn_transfer = QPushButton()
        self.btn_transfer.setObjectName("PrimaryButton")
        self.btn_transfer.setEnabled(False)
        self.lbl_tx_state = QLabel()
        self.lbl_tx_state.setWordWrap(True)
        bar.addWidget(self.btn_transfer)
        bar.addWidget(self.lbl_tx_state, 1)
        root.addLayout(bar)
        self.lbl_block = QLabel()
        self.lbl_block.setObjectName("MutedLabel")
        self.lbl_block.setWordWrap(True)
        self.lbl_block.hide()
        root.addWidget(self.lbl_block)

        self.btn_transfer.clicked.connect(self.on_execute_transfer)
        self.retranslate_ui("tr")

    def retranslate_ui(self, lang: str) -> None:
        self.lang = lang
        self.lbl_review.setText(t("transfer_review", lang))
        self.btn_transfer.setText(t("btn_approve_transfer", lang).replace("&", "&&"))

    def set_block_reason(self, text: str | None) -> None:
        """Explain why approval is unavailable (stale result, pending warning review, blockers)."""
        self.lbl_block.setText(text or "")
        self.lbl_block.setVisible(bool(text))

    def apply_transfer_result(self, res: dict[str, Any]) -> None:
        tx = res.get("transaction") or {}
        self.lbl_tx_state.setToolTip(str(tx.get("state", "")))
        self.lbl_tx_state.setText(
            operator_state_label(operator_state_key(tx), self.lang) if is_failed_transfer(tx) else ""
        )

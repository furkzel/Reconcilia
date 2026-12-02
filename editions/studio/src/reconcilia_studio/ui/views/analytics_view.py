"""View 8: Actuarial & Operational Analytical Suite (A1-A9)."""
from __future__ import annotations

import json
from typing import Any

from PySide6.QtWidgets import (
    QComboBox,
    QHBoxLayout,
    QLabel,
    QLineEdit,
    QPushButton,
    QTableView,
    QVBoxLayout,
    QWidget,
)

from ...i18n import t
from ..models import MatrixTableModel


class AnalyticsView(QWidget):
    def __init__(self, on_run_analysis: Any, parent: QWidget | None = None) -> None:
        super().__init__(parent)
        self.on_run_analysis = on_run_analysis
        self.model = MatrixTableModel()

        root = QVBoxLayout(self)
        bar = QHBoxLayout()
        self.cmb_tpl = QComboBox()
        for tid, label in [
            ("A1", "A1 - Data Profile"),
            ("A2", "A2 - MoM & Z-Score"),
            ("A3", "A3 - Breakdown x Company"),
            ("A4", "A4 - Chain-Ladder Triangle"),
            ("A5", "A5 - Reporting Delay"),
            ("A6", "A6 - Top-N Large Losses"),
            ("A7", "A7 - Transfer Impact"),
            ("A8", "A8 - Control Trend"),
            ("A9", "A9 - Frequency / Severity"),
        ]:
            self.cmb_tpl.addItem(label, tid)

        self.ed_col_date = QLineEdit("HASAR")
        self.ed_col_amount = QLineEdit("TUTAR")
        self.btn_run = QPushButton()
        self.lbl_meta = QLabel("-")
        bar.addWidget(self.cmb_tpl)
        bar.addWidget(QLabel("Date Col:"))
        bar.addWidget(self.ed_col_date)
        bar.addWidget(QLabel("Amount Col:"))
        bar.addWidget(self.ed_col_amount)
        bar.addWidget(self.btn_run)
        root.addLayout(bar)
        root.addWidget(self.lbl_meta)

        self.tbl_out = QTableView()
        self.tbl_out.setModel(self.model)
        root.addWidget(self.tbl_out, 1)

        self.btn_run.clicked.connect(
            lambda: self.on_run_analysis(
                self.cmb_tpl.currentData(),
                self.ed_col_date.text().strip(),
                self.ed_col_amount.text().strip(),
            )
        )
        self.retranslate_ui("tr")

    def retranslate_ui(self, lang: str) -> None:
        self.btn_run.setText(t("btn_analyze", lang))

    def set_result(self, payload: dict[str, Any]) -> None:
        cols = [c["name"] for c in payload.get("columns", [])]
        rows = payload.get("rows", [])
        self.model.set_data(cols, rows)
        self.lbl_meta.setText(
            f"{payload.get('template_id')} | Granularity={payload.get('granularity')} | "
            f"Summary={json.dumps(payload.get('summary_metrics', {}), ensure_ascii=False)}"
        )

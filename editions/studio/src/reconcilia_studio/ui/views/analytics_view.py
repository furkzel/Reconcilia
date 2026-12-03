"""View 8: Actuarial & Operational Analytical Suite (A1-A9)."""
from __future__ import annotations

import json
from typing import Any

from PySide6.QtWidgets import (
    QComboBox,
    QHBoxLayout,
    QLabel,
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

        self.cmb_col_date = QComboBox()
        self.cmb_col_date.setEditable(True)
        self.cmb_col_date.setEditText("HASAR")
        self.cmb_col_amount = QComboBox()
        self.cmb_col_amount.setEditable(True)
        self.cmb_col_amount.setEditText("TUTAR")
        self.cmb_col_dev = QComboBox()
        self.cmb_col_dev.setEditable(True)
        self.cmb_col_dev.setEditText("IHBAR")
        self.cmb_col_key = QComboBox()
        self.cmb_col_key.setEditable(True)
        self.cmb_col_key.setEditText("POLNO")
        self.btn_run = QPushButton()
        self.lbl_meta = QLabel("-")
        bar.addWidget(self.cmb_tpl)
        bar.addWidget(QLabel("Date:"))
        bar.addWidget(self.cmb_col_date)
        bar.addWidget(QLabel("Amount:"))
        bar.addWidget(self.cmb_col_amount)
        bar.addWidget(QLabel("Dev:"))
        bar.addWidget(self.cmb_col_dev)
        bar.addWidget(QLabel("Key:"))
        bar.addWidget(self.cmb_col_key)
        bar.addWidget(self.btn_run)
        root.addLayout(bar)
        root.addWidget(self.lbl_meta)

        self.tbl_out = QTableView()
        self.tbl_out.setModel(self.model)
        root.addWidget(self.tbl_out, 1)

        self.btn_run.clicked.connect(
            lambda: self.on_run_analysis(
                self.cmb_tpl.currentData(),
                self.cmb_col_date.currentText().strip(),
                self.cmb_col_amount.currentText().strip(),
                self.cmb_col_dev.currentText().strip(),
                self.cmb_col_key.currentText().strip(),
            )
        )
        self.retranslate_ui("tr")

    def set_headers(self, headers: list[str]) -> None:
        clean = [str(h) for h in headers if str(h).strip()]
        if not clean:
            return
        for cmb in (self.cmb_col_date, self.cmb_col_amount, self.cmb_col_dev, self.cmb_col_key):
            prev = cmb.currentText().strip()
            cmb.clear()
            cmb.addItems(clean)
            if prev in clean:
                cmb.setCurrentText(prev)
        self._pick_default(self.cmb_col_date, clean, ("HASAR", "LOSS", "TARIH", "DATE"))
        self._pick_default(self.cmb_col_amount, clean, ("TUTAR", "AMOUNT", "ODEME", "PAID"))
        self._pick_default(self.cmb_col_dev, clean, ("IHBAR", "REPORT", "GELIS"))
        self._pick_default(self.cmb_col_key, clean, ("POL", "DOSYA", "CLAIM", "KEY", "ID"))

    @staticmethod
    def _pick_default(cmb: QComboBox, headers: list[str], tokens: tuple[str, ...]) -> None:
        for h in headers:
            up = h.upper()
            if any(tok in up for tok in tokens):
                cmb.setCurrentText(h)
                return
        cmb.setCurrentText(headers[0])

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

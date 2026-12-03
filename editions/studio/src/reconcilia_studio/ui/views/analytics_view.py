"""Actuarial & Operational Analytical Suite (A1-A9) with native charts and non-clipping controls."""
from __future__ import annotations

import csv
import json
from pathlib import Path
from typing import Any

from PySide6.QtWidgets import (
    QComboBox,
    QFileDialog,
    QHBoxLayout,
    QLabel,
    QPushButton,
    QTableView,
    QVBoxLayout,
    QWidget,
)

from ...i18n import t
from ..models import MatrixTableModel
from .charts import ReconciliaChartWidget


class AnalyticsView(QWidget):
    """Two-row parameter bar, QPainter visualization, bounded table & CSV/JSON export."""

    def __init__(self, on_run_analysis: Any, parent: QWidget | None = None) -> None:
        super().__init__(parent)
        self.on_run_analysis = on_run_analysis
        self.model = MatrixTableModel()
        self._last_payload: dict[str, Any] = {}

        root = QVBoxLayout(self)
        root.setSpacing(8)

        # Row 1: Template + Actions + Export
        bar1 = QHBoxLayout()
        bar1.setSpacing(8)
        self.cmb_tpl = QComboBox()
        self.cmb_tpl.setMinimumWidth(215)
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

        self.btn_run = QPushButton()
        self.btn_run.setObjectName("PrimaryButton")
        self.btn_export_csv = QPushButton()
        self.btn_export_json = QPushButton()
        bar1.addWidget(self.cmb_tpl)
        bar1.addWidget(self.btn_run)
        bar1.addStretch(1)
        bar1.addWidget(self.btn_export_csv)
        bar1.addWidget(self.btn_export_json)
        root.addLayout(bar1)

        # Row 2: Column parameters with generous widths so text never clips at 1024px+
        bar2 = QHBoxLayout()
        bar2.setSpacing(8)
        self.cmb_col_date = QComboBox()
        self.cmb_col_date.setEditable(True)
        self.cmb_col_date.setMinimumWidth(120)
        self.cmb_col_date.setEditText("HASAR")

        self.cmb_col_amount = QComboBox()
        self.cmb_col_amount.setEditable(True)
        self.cmb_col_amount.setMinimumWidth(120)
        self.cmb_col_amount.setEditText("TUTAR")

        self.cmb_col_dev = QComboBox()
        self.cmb_col_dev.setEditable(True)
        self.cmb_col_dev.setMinimumWidth(120)
        self.cmb_col_dev.setEditText("IHBAR")

        self.cmb_col_key = QComboBox()
        self.cmb_col_key.setEditable(True)
        self.cmb_col_key.setMinimumWidth(120)
        self.cmb_col_key.setEditText("POLNO")

        self.lbl_date = QLabel("Tarih:")
        self.lbl_amount = QLabel("Tutar:")
        self.lbl_dev = QLabel("Gelişim:")
        self.lbl_key = QLabel("Anahtar:")
        bar2.addWidget(self.lbl_date)
        bar2.addWidget(self.cmb_col_date, 1)
        bar2.addWidget(self.lbl_amount)
        bar2.addWidget(self.cmb_col_amount, 1)
        bar2.addWidget(self.lbl_dev)
        bar2.addWidget(self.cmb_col_dev, 1)
        bar2.addWidget(self.lbl_key)
        bar2.addWidget(self.cmb_col_key, 1)
        root.addLayout(bar2)

        self.lbl_meta = QLabel("—")
        self.lbl_meta.setObjectName("MutedLabel")
        self.lbl_meta.setWordWrap(True)
        root.addWidget(self.lbl_meta)

        self.chart_widget = ReconciliaChartWidget()
        root.addWidget(self.chart_widget)

        self.tbl_out = QTableView()
        self.tbl_out.setModel(self.model)
        self.tbl_out.horizontalHeader().setStretchLastSection(True)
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
        self.btn_export_csv.clicked.connect(self._export_csv)
        self.btn_export_json.clicked.connect(self._export_json)
        self.retranslate_ui("tr")

    def set_theme(self, theme: str) -> None:
        self.chart_widget.set_theme(theme)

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
        is_tr = not str(lang).lower().startswith("en")
        self.btn_run.setText(t("btn_analyze", lang))
        self.btn_export_csv.setText(t("btn_export_csv", lang))
        self.btn_export_json.setText(t("btn_export_json", lang))
        self.lbl_date.setText("Tarih:" if is_tr else "Date:")
        self.lbl_amount.setText("Tutar:" if is_tr else "Amount:")
        self.lbl_dev.setText("Gelişim:" if is_tr else "Dev:")
        self.lbl_key.setText("Anahtar:" if is_tr else "Key:")
        self.chart_widget.set_language(lang)

    def set_result(self, payload: dict[str, Any]) -> None:
        self._last_payload = dict(payload)
        tid = str(payload.get("template_id") or "")
        for i in range(self.cmb_tpl.count()):
            if self.cmb_tpl.itemData(i) == tid:
                self.cmb_tpl.blockSignals(True)
                self.cmb_tpl.setCurrentIndex(i)
                self.cmb_tpl.blockSignals(False)
                break
        cols = [c["name"] for c in payload.get("columns", [])]
        rows = payload.get("rows", [])
        self.model.set_data(cols, rows[:200])
        self.tbl_out.resizeColumnsToContents()
        self.lbl_meta.setText(
            f"{payload.get('template_id')} | Granularity={payload.get('granularity')} | "
            f"Summary={json.dumps(payload.get('summary_metrics', {}), ensure_ascii=False)}"
        )
        self.chart_widget.apply_analytics_result(payload)

    def _export_json(self) -> None:
        if not self._last_payload:
            return
        path, _ = QFileDialog.getSaveFileName(self, "Export Analytics JSON", f"{self._last_payload.get('template_id', 'analytics')}.json", "JSON (*.json)")
        if path:
            Path(path).write_text(json.dumps(self._last_payload, ensure_ascii=False, indent=2, default=str), encoding="utf-8")

    def _export_csv(self) -> None:
        if not self._last_payload:
            return
        path, _ = QFileDialog.getSaveFileName(self, "Export Analytics CSV", f"{self._last_payload.get('template_id', 'analytics')}.csv", "CSV (*.csv)")
        if not path:
            return
        cols = [c["name"] for c in self._last_payload.get("columns", [])]
        with open(path, "w", newline="", encoding="utf-8") as fh:
            w = csv.writer(fh)
            w.writerow(cols)
            for r in self._last_payload.get("rows", []):
                w.writerow(["" if x is None else x for x in r])

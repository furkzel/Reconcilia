"""Actuarial & Operational Analytical Suite (A1-A9) with native charts and non-clipping controls."""
from __future__ import annotations

import csv
import json
from pathlib import Path
from typing import Any

from PySide6.QtWidgets import (
    QAbstractItemView,
    QComboBox,
    QFileDialog,
    QHBoxLayout,
    QLabel,
    QPushButton,
    QTableView,
    QVBoxLayout,
    QWidget,
)

from ...core.reporting import csv_cell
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
        self.lang = "tr"

        root = QVBoxLayout(self)
        root.setSpacing(8)

        # Row 1: Template + Actions + Export
        bar1 = QHBoxLayout()
        bar1.setSpacing(8)
        self.cmb_tpl = QComboBox()
        self.cmb_tpl.setMinimumWidth(215)
        for index in range(1, 10):
            tid = f"A{index}"
            self.cmb_tpl.addItem(tid, tid)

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
        self.tbl_out.setAlternatingRowColors(True)
        self.tbl_out.setSelectionBehavior(QAbstractItemView.SelectionBehavior.SelectRows)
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
        self.cmb_tpl.currentIndexChanged.connect(self._show_roles)
        self.retranslate_ui("tr")

    def _show_roles(self) -> None:
        tid = self.cmb_tpl.currentData()
        for role, ids in (("date", ("A2","A4","A5","A9")), ("amount", ("A1","A2","A3","A4","A6","A9")),
                          ("dev", ("A3","A4","A5")), ("key", ("A1","A3","A5","A6","A9"))):
            getattr(self, "lbl_" + role).setVisible(tid in ids)
            getattr(self, "cmb_col_" + role).setVisible(tid in ids)
        self.lbl_dev.setText(t("pivot_column" if tid == "A3" else "analytics_dev", self.lang))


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
        cmb.setCurrentIndex(-1)

    def retranslate_ui(self, lang: str) -> None:
        self.lang = lang
        self.btn_run.setText(t("btn_analyze", lang))
        self.btn_export_csv.setText(t("btn_export_csv", lang))
        self.btn_export_json.setText(t("btn_export_json", lang))
        self.lbl_date.setText(t("analytics_date", lang))
        self.lbl_amount.setText(t("analytics_amount", lang))
        self.lbl_dev.setText(t("analytics_dev", lang))
        self.lbl_key.setText(t("analytics_key", lang))
        for index in range(self.cmb_tpl.count()):
            tid = self.cmb_tpl.itemData(index)
            self.cmb_tpl.setItemText(index, f"{t({'A7': 'scope_receipt', 'A8': 'scope_audit'}.get(tid, 'scope_source'), lang)} · {tid} · {t(tid, lang)}")
        self._show_roles()
        self.chart_widget.set_language(lang)
        if self._last_payload:
            self.set_result(self._last_payload)

    def set_result(self, payload: dict[str, Any]) -> None:
        tid = str(payload.get("template_id") or "")
        for i in range(self.cmb_tpl.count()):
            if self.cmb_tpl.itemData(i) == tid:
                self.cmb_tpl.blockSignals(True)
                self.cmb_tpl.setCurrentIndex(i)
                self.cmb_tpl.blockSignals(False)
                break
        scope = {"A7": "receipt", "A8": "audit"}.get(tid, "source")
        self._last_payload = dict(payload, scope=payload.get("scope", scope))
        cols = [c["name"] for c in payload.get("columns", [])]
        rows = payload.get("rows", [])
        self.model.set_data(cols, rows[:200])
        self.tbl_out.resizeColumnsToContents()
        for col in range(len(cols)):
            self.tbl_out.setColumnWidth(col, min(280, max(95, self.tbl_out.columnWidth(col))))
        self._show_roles()
        metrics = payload.get("summary_metrics") or {}
        metric_parts = []
        for k, v in metrics.items():
            if isinstance(v, list):
                val_s = ", ".join(str(x) for x in v[:6]) + ("…" if len(v) > 6 else "")
            else:
                val_s = "—" if v is None else str(v)
            metric_parts.append(f"{k}: {val_s}")
        metrics_text = " · ".join(metric_parts) if metric_parts else "—"
        self.lbl_meta.setText(
            f"{t('scope_' + scope, self.lang)} · {tid} · {t('granularity', self.lang)}: {payload.get('granularity')} · "
            f"{t('summary', self.lang)}: {metrics_text}"
        )
        self.chart_widget.apply_analytics_result(payload)

    def _export_json(self) -> None:
        if not self._last_payload:
            return
        path, _ = QFileDialog.getSaveFileName(self, t("btn_export_json", self.lang), f"{self._last_payload.get('template_id', 'analytics')}.json", "JSON (*.json)")
        if path:
            Path(path).write_text(json.dumps(self._last_payload, ensure_ascii=False, indent=2, default=str), encoding="utf-8")

    def _export_csv(self) -> None:
        if not self._last_payload:
            return
        path, _ = QFileDialog.getSaveFileName(self, t("btn_export_csv", self.lang), f"{self._last_payload.get('template_id', 'analytics')}.csv", "CSV (*.csv)")
        if not path:
            return
        cols = [c["name"] for c in self._last_payload.get("columns", [])]
        with open(path, "w", newline="", encoding="utf-8") as fh:
            w = csv.writer(fh)
            w.writerow(["scope"] + [csv_cell(c) for c in cols])
            for r in self._last_payload.get("rows", []):
                w.writerow([self._last_payload["scope"]] + [csv_cell(x) for x in r])

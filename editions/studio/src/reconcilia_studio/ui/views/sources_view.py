"""View 1: Source & Target Workbook Selection, Sheet Discovery, OOXML Safety & Preview."""
from __future__ import annotations

from pathlib import Path
from typing import Any

from PySide6.QtWidgets import (
    QAbstractItemView,
    QComboBox,
    QFileDialog,
    QFormLayout,
    QGroupBox,
    QHBoxLayout,
    QLabel,
    QLineEdit,
    QPushButton,
    QTableView,
    QVBoxLayout,
    QWidget,
)

from ...core.readers import list_sheets
from ...i18n import t
from ..models import MatrixTableModel


class SourcesView(QWidget):
    def __init__(self, state: dict[str, Any], on_inspect: Any, parent: QWidget | None = None) -> None:
        super().__init__(parent)
        self.state = state
        self.on_inspect = on_inspect
        self.lang = "tr"
        self._last_inspection: dict[str, Any] | None = None
        self.preferred_source_sheet: str | None = None
        self.preview_model = MatrixTableModel()

        root = QVBoxLayout(self)
        self.grp_io = QGroupBox()
        form = QFormLayout(self.grp_io)

        self.ed_source = QLineEdit()
        self.btn_browse_src = QPushButton()
        src_row = QHBoxLayout()
        src_row.addWidget(self.ed_source)
        src_row.addWidget(self.btn_browse_src)
        self.lbl_source = QLabel()
        form.addRow(self.lbl_source, src_row)

        self.cmb_src_sheet = QComboBox()
        self.lbl_src_sheet = QLabel()
        form.addRow(self.lbl_src_sheet, self.cmb_src_sheet)

        self.ed_target = QLineEdit()
        self.btn_browse_tgt = QPushButton()
        tgt_row = QHBoxLayout()
        tgt_row.addWidget(self.ed_target)
        tgt_row.addWidget(self.btn_browse_tgt)
        self.lbl_target = QLabel()
        form.addRow(self.lbl_target, tgt_row)

        self.ed_tgt_sheet = QLineEdit("Ana")
        self.lbl_tgt_sheet = QLabel()
        form.addRow(self.lbl_tgt_sheet, self.ed_tgt_sheet)

        self.cmb_mode = QComboBox()
        self.cmb_mode.addItem("", "generate")
        self.cmb_mode.addItem("", "preserve_update")
        self.lbl_mode = QLabel()
        form.addRow(self.lbl_mode, self.cmb_mode)

        root.addWidget(self.grp_io)

        actions = QHBoxLayout()
        self.btn_inspect = QPushButton()
        self.btn_inspect.setObjectName("PrimaryButton")
        self.lbl_safety = QLabel("-")
        self.lbl_safety.setWordWrap(True)
        actions.addWidget(self.btn_inspect)
        actions.addWidget(self.lbl_safety, 1)
        root.addLayout(actions)

        self.tbl_preview = QTableView()
        self.tbl_preview.setModel(self.preview_model)
        self.tbl_preview.setAlternatingRowColors(True)
        self.tbl_preview.setSelectionBehavior(QAbstractItemView.SelectionBehavior.SelectRows)
        self.tbl_preview.horizontalHeader().setStretchLastSection(True)
        root.addWidget(self.tbl_preview, 1)

        self.btn_browse_src.clicked.connect(self._browse_source)
        self.btn_browse_tgt.clicked.connect(self._browse_target)
        self.btn_inspect.clicked.connect(self._trigger_inspect)
        self.ed_source.editingFinished.connect(self._load_source_sheets)
        self.retranslate_ui("tr")

    def retranslate_ui(self, lang: str) -> None:
        self.lang = lang
        self.grp_io.setTitle(t("nav_sources", lang))
        self.lbl_source.setText(t("lbl_source_file", lang))
        self.lbl_src_sheet.setText(t("lbl_source_sheet", lang))
        self.lbl_target.setText(t("lbl_target_file", lang))
        self.lbl_tgt_sheet.setText(t("lbl_target_sheet", lang))
        self.lbl_mode.setText(t("lbl_write_mode", lang))
        self.btn_browse_src.setText(t("btn_browse", lang))
        self.btn_browse_tgt.setText(t("btn_browse", lang))
        self.btn_inspect.setText(t("btn_inspect", lang))
        for index in range(self.cmb_mode.count()):
            self.cmb_mode.setItemText(index, t(f"mode_{self.cmb_mode.itemData(index)}", lang))
        if self._last_inspection is not None:
            self._show_inspection_summary(self._last_inspection)

    def set_source_path(self, path: str) -> None:
        self.ed_source.setText(path)
        self._load_source_sheets()

    def _load_source_sheets(self) -> None:
        path = self.ed_source.text().strip()
        if not path or not Path(path).is_file():
            self.cmb_src_sheet.clear()
            return
        try:
            sheets = list_sheets(path)
        except (ValueError, RuntimeError, OSError):
            self.cmb_src_sheet.clear()
            return
        previous = self.preferred_source_sheet or self.cmb_src_sheet.currentText()
        if sheets != [self.cmb_src_sheet.itemText(index) for index in range(self.cmb_src_sheet.count())]:
            self.cmb_src_sheet.clear()
            self.cmb_src_sheet.addItems(sheets)
        if previous in sheets and self.cmb_src_sheet.currentText() != previous:
            self.cmb_src_sheet.setCurrentText(previous)

    def _browse_source(self) -> None:
        p, _ = QFileDialog.getOpenFileName(
            self, t("lbl_source_file", self.lang), self.ed_source.text(),
            f'{t("file_data", self.lang)} (*.xlsx *.xlsm *.xlsb *.csv *.parquet)',
        )
        if p:
            self.set_source_path(p)

    def _browse_target(self) -> None:
        choose = QFileDialog.getOpenFileName if self.cmb_mode.currentData() == "preserve_update" else QFileDialog.getSaveFileName
        p, _ = choose(self, t("lbl_target_file", self.lang), self.ed_target.text(), "Excel (*.xlsx)")
        if p:
            self.ed_target.setText(p)

    def _trigger_inspect(self) -> None:
        self.on_inspect()

    def clear_inspection(self) -> None:
        self._last_inspection = None
        self.lbl_safety.setText("—")
        self.preview_model.set_data([], [])

    def apply_inspection(self, result: dict[str, Any]) -> None:
        self._last_inspection = result
        headers = result.get("preview_headers", [])
        rows = result.get("preview_rows", [])
        self.preview_model.set_data(headers, rows)
        self.tbl_preview.resizeColumnsToContents()
        self._show_inspection_summary(result)

    def _show_inspection_summary(self, result: dict[str, Any]) -> None:
        safety = result.get("ooxml_safety")
        schema = result.get("schema", {})
        status = t("source_safe", self.lang)
        if safety and not safety["safe_for_preserve_update"]:
            status = t("source_features", self.lang, features=", ".join(safety["unsupported_features"]))
        self.lbl_safety.setText(t(
            "source_summary", self.lang, rows=schema.get("row_count_estimate", 0),
            columns=schema.get("column_count", 0), status=status,
        ))

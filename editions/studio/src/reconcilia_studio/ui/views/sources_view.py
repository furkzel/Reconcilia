"""View 1: Source & Target Workbook Selection, Sheet Discovery, OOXML Safety & Preview."""
from __future__ import annotations

from typing import Any

from PySide6.QtWidgets import (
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
        self.cmb_mode.addItem("Generate (XlsxWriter)", "generate")
        self.cmb_mode.addItem("Preserve & Update (openpyxl, K17-gated)", "preserve_update")
        self.lbl_mode = QLabel()
        form.addRow(self.lbl_mode, self.cmb_mode)

        root.addWidget(self.grp_io)

        actions = QHBoxLayout()
        self.btn_inspect = QPushButton()
        self.lbl_safety = QLabel("-")
        actions.addWidget(self.btn_inspect)
        actions.addWidget(self.lbl_safety, 1)
        root.addLayout(actions)

        self.tbl_preview = QTableView()
        self.tbl_preview.setModel(self.preview_model)
        self.tbl_preview.horizontalHeader().setStretchLastSection(True)
        root.addWidget(self.tbl_preview, 1)

        self.btn_browse_src.clicked.connect(self._browse_source)
        self.btn_browse_tgt.clicked.connect(self._browse_target)
        self.btn_inspect.clicked.connect(self._trigger_inspect)
        self.retranslate_ui("tr")

    def retranslate_ui(self, lang: str) -> None:
        self.grp_io.setTitle(t("nav_sources", lang))
        self.lbl_source.setText(t("lbl_source_file", lang))
        self.lbl_src_sheet.setText(t("lbl_source_sheet", lang))
        self.lbl_target.setText(t("lbl_target_file", lang))
        self.lbl_tgt_sheet.setText(t("lbl_target_sheet", lang))
        self.lbl_mode.setText(t("lbl_write_mode", lang))
        self.btn_browse_src.setText(t("btn_browse", lang))
        self.btn_browse_tgt.setText(t("btn_browse", lang))
        self.btn_inspect.setText(t("btn_inspect", lang))

    def set_source_path(self, path: str) -> None:
        self.ed_source.setText(path)
        self.state["source_path"] = path
        try:
            sheets = list_sheets(path)
            self.cmb_src_sheet.clear()
            self.cmb_src_sheet.addItems(sheets)
        except Exception:
            pass

    def _browse_source(self) -> None:
        p, _ = QFileDialog.getOpenFileName(self, "Source", "", "Data (*.xlsx *.xlsm *.xlsb *.csv *.parquet)")
        if p:
            self.set_source_path(p)

    def _browse_target(self) -> None:
        p, _ = QFileDialog.getSaveFileName(self, "Target", "", "Excel (*.xlsx)")
        if p:
            self.ed_target.setText(p)
            self.state["target_path"] = p

    def _trigger_inspect(self) -> None:
        self.state["source_path"] = self.ed_source.text().strip()
        self.state["source_sheet"] = self.cmb_src_sheet.currentText() or None
        self.state["target_path"] = self.ed_target.text().strip()
        self.state["target_sheet"] = self.ed_tgt_sheet.text().strip() or "Ana"
        self.state["studio_mode"] = self.cmb_mode.currentData()
        self.on_inspect()

    def apply_inspection(self, result: dict[str, Any]) -> None:
        headers = result.get("preview_headers", [])
        rows = result.get("preview_rows", [])
        self.preview_model.set_data(headers, rows)
        self.tbl_preview.resizeColumnsToContents()
        safety = result.get("ooxml_safety")
        schema = result.get("schema", {})
        rc = schema.get("row_count_estimate", 0)
        cc = schema.get("column_count", 0)
        if safety:
            s_flag = "K17 Safe" if safety["safe_for_preserve_update"] else f"K17: {safety['unsupported_features']}"
        else:
            s_flag = "CSV/Parquet"
        self.lbl_safety.setText(f"{rc} rows x {cc} cols | {s_flag}")

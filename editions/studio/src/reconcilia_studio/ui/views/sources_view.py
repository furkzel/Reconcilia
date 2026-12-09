"""View 1: Source & Target Workbook Selection, Read-Only Sheet Discovery, OOXML Safety & Preview."""
from __future__ import annotations

from pathlib import Path
from typing import Any

from PySide6.QtCore import Signal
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

from ...core.readers import WorksheetDiscoveryResult, WorksheetInfo, discover_worksheets
from ...i18n import t
from ..models import MatrixTableModel
from ..resolution import unique_output_path
from .diagnostic_banner import DiagnosticBanner


class SourcesView(QWidget):
    target_workbook_changed = Signal(str)
    target_sheet_selected = Signal(str)
    reload_workbooks_requested = Signal()

    def __init__(self, state: dict[str, Any], on_inspect: Any, parent: QWidget | None = None) -> None:
        super().__init__(parent)
        self.state = state
        self.on_inspect = on_inspect
        self.lang = "tr"
        self._last_inspection: dict[str, Any] | None = None
        self._last_target_discovery: WorksheetDiscoveryResult | None = None
        self._last_source_discovery: WorksheetDiscoveryResult | None = None
        self.preferred_source_sheet: str | None = None
        self.target_sheet_missing = False
        self.source_sheet_missing = False
        self._syncing_tgt = False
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
        self.btn_reload_src = QPushButton()
        src_sheet_row = QHBoxLayout()
        src_sheet_row.addWidget(self.cmb_src_sheet, 1)
        src_sheet_row.addWidget(self.btn_reload_src)
        self.lbl_src_sheet = QLabel()
        form.addRow(self.lbl_src_sheet, src_sheet_row)

        self.ed_target = QLineEdit()
        self.btn_browse_tgt = QPushButton()
        tgt_row = QHBoxLayout()
        tgt_row.addWidget(self.ed_target)
        tgt_row.addWidget(self.btn_browse_tgt)
        self.lbl_target = QLabel()
        form.addRow(self.lbl_target, tgt_row)

        # Target sheet selector: dropdown for existing workbooks + synced line edit (also shown for new workbooks)
        self.cmb_tgt_sheet = QComboBox()
        self.cmb_tgt_sheet.setVisible(False)
        self.ed_tgt_sheet = QLineEdit("Ana")
        self.btn_reload_tgt = QPushButton()
        self.lbl_tgt_sheet_hint = QLabel()
        self.lbl_tgt_sheet_hint.setObjectName("MutedLabel")
        self.lbl_tgt_sheet_hint.setWordWrap(True)
        tgt_sheet_col = QVBoxLayout()
        tgt_sheet_col.setSpacing(3)
        tgt_sheet_row = QHBoxLayout()
        tgt_sheet_row.addWidget(self.cmb_tgt_sheet, 1)
        tgt_sheet_row.addWidget(self.ed_tgt_sheet, 1)
        tgt_sheet_row.addWidget(self.btn_reload_tgt)
        tgt_sheet_col.addLayout(tgt_sheet_row)
        tgt_sheet_col.addWidget(self.lbl_tgt_sheet_hint)
        self.lbl_tgt_sheet = QLabel()
        form.addRow(self.lbl_tgt_sheet, tgt_sheet_col)

        self.cmb_mode = QComboBox()
        self.cmb_mode.addItem("", "generate")
        self.cmb_mode.addItem("", "preserve_update")
        self.lbl_mode = QLabel()
        self.lbl_mode_hint = QLabel()
        self.lbl_mode_hint.setObjectName("MutedLabel")
        self.lbl_mode_hint.setWordWrap(True)
        mode_col = QVBoxLayout()
        mode_col.setSpacing(3)
        mode_col.addWidget(self.cmb_mode)
        mode_col.addWidget(self.lbl_mode_hint)
        form.addRow(self.lbl_mode, mode_col)

        root.addWidget(self.grp_io)

        actions = QHBoxLayout()
        self.btn_inspect = QPushButton()
        self.btn_inspect.setObjectName("PrimaryButton")
        self.lbl_safety = QLabel("-")
        self.lbl_safety.setWordWrap(True)
        actions.addWidget(self.btn_inspect)
        actions.addWidget(self.lbl_safety, 1)
        root.addLayout(actions)

        self.diagnostic_banner = DiagnosticBanner(self.lang)
        root.addWidget(self.diagnostic_banner)

        self.tbl_preview = QTableView()
        self.tbl_preview.setModel(self.preview_model)
        self.tbl_preview.setAlternatingRowColors(True)
        self.tbl_preview.setSelectionBehavior(QAbstractItemView.SelectionBehavior.SelectRows)
        self.tbl_preview.horizontalHeader().setStretchLastSection(True)
        root.addWidget(self.tbl_preview, 1)

        self.btn_browse_src.clicked.connect(self._browse_source)
        self.btn_browse_tgt.clicked.connect(self._browse_target)
        self.btn_inspect.clicked.connect(self._trigger_inspect)
        self.btn_reload_src.clicked.connect(self.reload_workbooks_requested.emit)
        self.btn_reload_tgt.clicked.connect(self.reload_workbooks_requested.emit)
        self.ed_source.editingFinished.connect(self._load_source_sheets)
        self.ed_target.editingFinished.connect(lambda: self._load_target_sheets_sync_if_fast())
        self.ed_target.textChanged.connect(self._on_target_path_text_changed)
        self.cmb_tgt_sheet.currentIndexChanged.connect(self._on_tgt_combo_changed)
        self.ed_tgt_sheet.textChanged.connect(self._on_tgt_edit_changed)
        self.cmb_mode.currentIndexChanged.connect(self._on_mode_changed)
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
        self.btn_reload_src.setText(t("btn_reload_sheets", lang))
        self.btn_reload_tgt.setText(t("btn_reload_sheets", lang))
        for index in range(self.cmb_mode.count()):
            self.cmb_mode.setItemText(index, t(f"mode_{self.cmb_mode.itemData(index)}", lang))
        self._update_mode_hint()
        self.diagnostic_banner.retranslate_ui(lang)
        if self._last_target_discovery is not None:
            self.apply_target_discovery(self._last_target_discovery, preserve_selection=True)
        else:
            self.lbl_tgt_sheet_hint.setText(t("tgt_sheet_new_hint", lang))
        if self._last_inspection is not None:
            self._show_inspection_summary(self._last_inspection)

    def _format_sheet_label(self, info: WorksheetInfo) -> str:
        tags: list[str] = []
        if info.state != "visible":
            tags.append(t("sheet_tag_hidden", self.lang))
        if info.protected:
            tags.append(t("sheet_tag_protected", self.lang))
        if info.is_empty_hint:
            tags.append(t("sheet_tag_empty", self.lang))
        return f"{info.name} [{', '.join(tags)}]" if tags else info.name

    def selected_source_sheet(self) -> str:
        data = self.cmb_src_sheet.currentData()
        if isinstance(data, str) and data:
            return data
        return self.cmb_src_sheet.currentText().strip()

    def selected_target_sheet(self) -> str:
        if self.cmb_tgt_sheet.isVisible():
            idx = self.cmb_tgt_sheet.currentIndex()
            if idx >= 0:
                data = self.cmb_tgt_sheet.itemData(idx)
                if isinstance(data, str) and data:
                    return data
            return ""
        return self.ed_tgt_sheet.text().strip()

    def set_source_path(self, path: str) -> None:
        is_new_file = (
            self._last_source_discovery is None
            or self._last_source_discovery.path != str(Path(path))
        )
        if is_new_file:
            self.preferred_source_sheet = None
            self.cmb_src_sheet.blockSignals(True)
            self.cmb_src_sheet.clear()
            self.cmb_src_sheet.blockSignals(False)
        self.ed_source.setText(path)
        self._load_source_sheets()

    def set_target_path(self, path: str) -> None:
        self.ed_target.setText(path)
        self._load_target_sheets_sync_if_fast()

    def _update_mode_hint(self) -> None:
        key = "mode_hint_preserve" if self.cmb_mode.currentData() == "preserve_update" else "mode_hint_generate"
        self.lbl_mode_hint.setText(t(key, self.lang))

    def propose_unique_target(self) -> str | None:
        """In Generate mode an existing output path is never kept: propose the next free ``name_N.xlsx``."""
        text = self.ed_target.text().strip()
        if not text or self.cmb_mode.currentData() != "generate" or not Path(text).exists():
            return None
        new = unique_output_path(text)
        self.ed_target.setText(str(new))
        self.lbl_mode_hint.setText(t("tgt_renamed_note", self.lang, old=Path(text).name, new=new.name))
        return str(new)

    def _on_mode_changed(self, _index: int) -> None:
        self._update_mode_hint()
        self.propose_unique_target()

    def _on_target_path_text_changed(self, text: str) -> None:
        self.target_workbook_changed.emit(text.strip())

    def _on_tgt_combo_changed(self, index: int) -> None:
        if self._syncing_tgt:
            return
        raw_name = self.cmb_tgt_sheet.itemData(index) if index >= 0 else ""
        if not isinstance(raw_name, str):
            raw_name = ""
        self._syncing_tgt = True
        try:
            if raw_name:
                self.ed_tgt_sheet.setText(raw_name)
                self.target_sheet_missing = False
                self.lbl_tgt_sheet_hint.setObjectName("MutedLabel")
                self.lbl_tgt_sheet_hint.style().unpolish(self.lbl_tgt_sheet_hint)
                self.lbl_tgt_sheet_hint.style().polish(self.lbl_tgt_sheet_hint)
                if self._last_target_discovery and self._last_target_discovery.sheets:
                    self.lbl_tgt_sheet_hint.setText(
                        t("tgt_sheet_select_prompt", self.lang, count=len(self._last_target_discovery.sheets))
                    )
        finally:
            self._syncing_tgt = False
        self.target_sheet_selected.emit(raw_name)

    def _on_tgt_edit_changed(self, text: str) -> None:
        if self._syncing_tgt:
            return
        if self.cmb_tgt_sheet.isVisible():
            idx = self.cmb_tgt_sheet.findData(text.strip())
            if idx >= 0 and self.cmb_tgt_sheet.currentIndex() != idx:
                self._syncing_tgt = True
                self.cmb_tgt_sheet.setCurrentIndex(idx)
                self._syncing_tgt = False

    def _load_source_sheets(self) -> None:
        path = self.ed_source.text().strip()
        if not path or not Path(path).is_file():
            self.cmb_src_sheet.clear()
            self.source_sheet_missing = False
            self._last_source_discovery = None
            return
        res = discover_worksheets(path, role="source")
        self.apply_source_discovery(res)

    def _load_target_sheets_sync_if_fast(self) -> None:
        path = self.ed_target.text().strip()
        res = discover_worksheets(path, role="target")
        self.apply_target_discovery(res)

    def apply_source_discovery(self, res: WorksheetDiscoveryResult) -> None:
        self._last_source_discovery = res
        self.source_sheet_missing = False
        if not res.exists or not res.readable:
            self.cmb_src_sheet.clear()
            if res.error_finding is not None:
                self.diagnostic_banner.set_findings([res.error_finding.to_dict()])
            return
        prev = self.preferred_source_sheet or self.selected_source_sheet()
        self.cmb_src_sheet.blockSignals(True)
        self.cmb_src_sheet.clear()
        for info in res.sheets:
            self.cmb_src_sheet.addItem(self._format_sheet_label(info), info.name)
        names = [s.name for s in res.sheets]
        if prev:
            if prev in names:
                self.cmb_src_sheet.setCurrentIndex(self.cmb_src_sheet.findData(prev))
            else:
                self.source_sheet_missing = True
                self.cmb_src_sheet.setCurrentIndex(-1)
        elif res.sheets:
            self.cmb_src_sheet.setCurrentIndex(0)
        self.cmb_src_sheet.blockSignals(False)

    def apply_target_discovery(self, res: WorksheetDiscoveryResult, *, preserve_selection: bool = False) -> None:
        self._last_target_discovery = res
        prev_selected = (
            self.ed_tgt_sheet.text().strip()
            if (preserve_selection or self.ed_tgt_sheet.text().strip())
            else ""
        )

        if not res.exists:
            # Target file does not yet exist -> generate new workbook mode
            self.target_sheet_missing = False
            self.cmb_tgt_sheet.setVisible(False)
            self.ed_tgt_sheet.setVisible(True)
            if not self.ed_tgt_sheet.text().strip():
                self._syncing_tgt = True
                self.ed_tgt_sheet.setText("Ana")
                self._syncing_tgt = False
            self.lbl_tgt_sheet_hint.setObjectName("MutedLabel")
            self.lbl_tgt_sheet_hint.style().unpolish(self.lbl_tgt_sheet_hint)
            self.lbl_tgt_sheet_hint.style().polish(self.lbl_tgt_sheet_hint)
            self.lbl_tgt_sheet_hint.setText(t("tgt_sheet_new_hint", self.lang))
            return

        if not res.readable:
            self.cmb_tgt_sheet.setVisible(False)
            self.ed_tgt_sheet.setVisible(True)
            if res.error_finding is not None:
                self.diagnostic_banner.set_findings([res.error_finding.to_dict()])
            return

        names = [s.name for s in res.sheets]
        self._syncing_tgt = True
        self.cmb_tgt_sheet.blockSignals(True)
        self.cmb_tgt_sheet.clear()
        for info in res.sheets:
            self.cmb_tgt_sheet.addItem(self._format_sheet_label(info), info.name)
        self.cmb_tgt_sheet.setVisible(True)
        self.ed_tgt_sheet.setVisible(False)

        if prev_selected and prev_selected in names:
            idx = self.cmb_tgt_sheet.findData(prev_selected)
            self.cmb_tgt_sheet.setCurrentIndex(idx)
            self.ed_tgt_sheet.setText(prev_selected)
            self.target_sheet_missing = False
            self.lbl_tgt_sheet_hint.setObjectName("MutedLabel")
            self.lbl_tgt_sheet_hint.setText(t("tgt_sheet_select_prompt", self.lang, count=len(names)))
        elif prev_selected and prev_selected not in names and prev_selected != "Ana":
            # Critical: do NOT silently fall back when a specific previously selected sheet disappeared!
            self.cmb_tgt_sheet.setCurrentIndex(-1)
            self.target_sheet_missing = True
            self.lbl_tgt_sheet_hint.setObjectName("SheetWarnLabel")
            self.lbl_tgt_sheet_hint.setText(t("tgt_sheet_missing_warn", self.lang, sheet=prev_selected))
        elif len(names) == 1:
            self.cmb_tgt_sheet.setCurrentIndex(0)
            self.ed_tgt_sheet.setText(names[0])
            self.target_sheet_missing = False
            self.lbl_tgt_sheet_hint.setObjectName("MutedLabel")
            self.lbl_tgt_sheet_hint.setText(t("tgt_sheet_select_prompt", self.lang, count=1))
        else:
            # Auto-select only if no prior sheet was configured (or default 'Ana' exists)
            if "Ana" in names:
                self.cmb_tgt_sheet.setCurrentIndex(self.cmb_tgt_sheet.findData("Ana"))
                self.ed_tgt_sheet.setText("Ana")
                self.target_sheet_missing = False
                self.lbl_tgt_sheet_hint.setObjectName("MutedLabel")
                self.lbl_tgt_sheet_hint.setText(t("tgt_sheet_select_prompt", self.lang, count=len(names)))
            elif names:
                self.cmb_tgt_sheet.setCurrentIndex(0)
                self.ed_tgt_sheet.setText(names[0])
                self.target_sheet_missing = False
                self.lbl_tgt_sheet_hint.setObjectName("MutedLabel")
                self.lbl_tgt_sheet_hint.setText(t("tgt_sheet_select_prompt", self.lang, count=len(names)))
        self.lbl_tgt_sheet_hint.style().unpolish(self.lbl_tgt_sheet_hint)
        self.lbl_tgt_sheet_hint.style().polish(self.lbl_tgt_sheet_hint)
        self.cmb_tgt_sheet.blockSignals(False)
        self._syncing_tgt = False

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
            self.set_target_path(p)
            self.propose_unique_target()

    def _trigger_inspect(self) -> None:
        self.on_inspect()

    def clear_inspection(self) -> None:
        self._last_inspection = None
        self.lbl_safety.setText("—")
        self.preview_model.set_data([], [])
        self.diagnostic_banner.clear()

    def set_diagnostics(self, findings: list[dict[str, Any]] | None) -> None:
        self.diagnostic_banner.set_findings(findings)

    def apply_inspection(self, result: dict[str, Any]) -> None:
        self._last_inspection = result
        headers = result.get("preview_headers", [])
        rows = result.get("preview_rows", [])
        self.preview_model.set_data(headers, rows)
        self.tbl_preview.resizeColumnsToContents()
        self.diagnostic_banner.set_findings(result.get("diagnostics") or [])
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

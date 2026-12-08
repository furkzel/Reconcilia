"""View 2: Column Mapping Table, Auto-Map & Saved Company Profiles."""
from __future__ import annotations

from typing import Any

from PySide6.QtCore import Signal
from PySide6.QtWidgets import (
    QComboBox,
    QHBoxLayout,
    QInputDialog,
    QLabel,
    QListWidget,
    QPushButton,
    QTableView,
    QVBoxLayout,
    QWidget,
)

from ...i18n import t
from ..models import MatrixTableModel


class MappingView(QWidget):
    override_changed = Signal(str, str)

    def __init__(self, state: dict[str, Any], on_automap: Any, on_save_profile: Any, on_load_profile: Any, parent: QWidget | None = None) -> None:
        super().__init__(parent)
        self.state = state
        self.on_automap = on_automap
        self.on_save_profile = on_save_profile
        self.on_load_profile = on_load_profile
        self.model = MatrixTableModel()
        self._mappings: list[dict[str, Any]] = []
        self.lang = "tr"

        root = QVBoxLayout(self)
        bar = QHBoxLayout()
        self.btn_automap = QPushButton()
        self.btn_save_prof = QPushButton()
        self.btn_load_prof = QPushButton()
        self.lbl_info = QLabel("-")
        bar.addWidget(self.btn_automap)
        bar.addWidget(self.btn_save_prof)
        bar.addWidget(self.btn_load_prof)
        bar.addWidget(self.lbl_info, 1)
        root.addLayout(bar)

        ov_bar = QHBoxLayout()
        self.lbl_override = QLabel()
        self.cmb_override_col = QComboBox()
        self.cmb_override_col.setMinimumWidth(140)
        self.cmb_override_mode = QComboBox()
        for mode_id in ("auto", "numeric_id", "text", "date", "decimal"):
            self.cmb_override_mode.addItem("", mode_id)
        self.btn_apply_override = QPushButton()
        self.btn_reset_overrides = QPushButton()
        ov_bar.addWidget(self.lbl_override)
        ov_bar.addWidget(self.cmb_override_col)
        ov_bar.addWidget(self.cmb_override_mode)
        ov_bar.addWidget(self.btn_apply_override)
        ov_bar.addWidget(self.btn_reset_overrides)
        ov_bar.addStretch(1)
        root.addLayout(ov_bar)

        body = QHBoxLayout()
        self.tbl_mappings = QTableView()
        self.tbl_mappings.setModel(self.model)
        self.tbl_mappings.horizontalHeader().setStretchLastSection(True)
        self.lst_profiles = QListWidget()
        self.lst_profiles.setMaximumWidth(240)
        body.addWidget(self.tbl_mappings, 3)
        body.addWidget(self.lst_profiles, 1)
        root.addLayout(body, 1)

        self.btn_automap.clicked.connect(self.on_automap)
        self.btn_save_prof.clicked.connect(self._ask_save_profile)
        self.btn_load_prof.clicked.connect(self._ask_load_profile)
        self.cmb_override_col.currentIndexChanged.connect(self._sync_override_combo)
        self.btn_apply_override.clicked.connect(self._emit_apply_override)
        self.btn_reset_overrides.clicked.connect(lambda: self.override_changed.emit("*", "auto"))
        self.retranslate_ui("tr")

    def retranslate_ui(self, lang: str) -> None:
        self.lang = lang
        self.btn_automap.setText(t("btn_auto_map", lang))
        self.btn_save_prof.setText(t("btn_save_profile", lang))
        self.btn_load_prof.setText(t("btn_load_profile", lang))
        self.lbl_override.setText(t("col_type_override", lang))
        self.btn_apply_override.setText(t("confirm", lang))
        self.btn_reset_overrides.setText(t("override_reset", lang))
        for idx in range(self.cmb_override_mode.count()):
            m_id = self.cmb_override_mode.itemData(idx)
            self.cmb_override_mode.setItemText(idx, t(f"override_{m_id}", lang))
        self.refresh_mappings(self._mappings)

    def _sync_override_combo(self) -> None:
        col = self.cmb_override_col.currentText().strip()
        overrides = dict(self.state.get("column_overrides") or {})
        mode = overrides.get(col, "auto")
        idx = self.cmb_override_mode.findData(mode)
        if idx >= 0:
            self.cmb_override_mode.setCurrentIndex(idx)

    def _emit_apply_override(self) -> None:
        col = self.cmb_override_col.currentText().strip()
        mode = str(self.cmb_override_mode.currentData() or "auto")
        if col:
            self.override_changed.emit(col, mode)

    def refresh_mappings(self, mappings: list[dict[str, Any]], profile_names: list[str] | None = None) -> None:
        self._mappings = mappings
        overrides = dict(self.state.get("column_overrides") or {})
        headers = [
            "#", t("source_col", self.lang), "#", t("target_col", self.lang),
            *(t(key, self.lang) for key in ("mode", "text_code", "col_type_override", "approval", "confidence")),
        ]
        rows = []
        col_names: list[str] = []
        for m in mappings:
            sh = str(m.get("source_header_normalized") or "")
            if sh and sh not in col_names:
                col_names.append(sh)
            ov = overrides.get(sh, "auto")
            ov_label = t(f"override_{ov}", self.lang)
            rows.append([
                m["source_col_index"],
                sh,
                m["target_col_index"],
                m["target_header_normalized"],
                m["transfer_mode"],
                m["preserve_text_code"],
                ov_label,
                m["approval_state"],
                m["confidence_score"],
            ])
        for h in self.state.get("source_headers") or []:
            if h and h not in col_names:
                col_names.append(str(h))
        cur_sel = self.cmb_override_col.currentText()
        self.cmb_override_col.blockSignals(True)
        self.cmb_override_col.clear()
        self.cmb_override_col.addItems(col_names)
        if cur_sel in col_names:
            self.cmb_override_col.setCurrentText(cur_sel)
        self.cmb_override_col.blockSignals(False)
        self._sync_override_combo()
        self.model.set_data(headers, rows)
        self.tbl_mappings.resizeColumnsToContents()
        self.lbl_info.setText(t("mapped_count", self.lang, count=len(mappings)))
        if profile_names is not None:
            self.lst_profiles.clear()
            self.lst_profiles.addItems(profile_names)

    def _ask_save_profile(self) -> None:
        name, ok = QInputDialog.getText(self, t("btn_save_profile", self.lang), t("profile_name", self.lang))
        if ok and name.strip():
            self.on_save_profile(name.strip())

    def _ask_load_profile(self) -> None:
        item = self.lst_profiles.currentItem()
        if item:
            self.on_load_profile(item.text())

"""View 2: Column Mapping Table, Auto-Map & Saved Company Profiles."""
from __future__ import annotations

from typing import Any

from PySide6.QtCore import Signal
from PySide6.QtWidgets import (
    QAbstractItemView,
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


APPROVAL_KEYS = {
    "approved_exact": "approval_exact", "suggested": "approval_suggested",
    "approved_manual": "approval_manual", "approved_set": "approval_set",
}


class MappingView(QWidget):
    override_changed = Signal(str, str)
    approve_requested = Signal(object)  # list[int] of mapping row indexes, or None for all suggestions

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

        appr = QHBoxLayout()
        self.lbl_pending = QLabel()
        self.lbl_pending.setObjectName("WarnLabel")
        self.lbl_pending.setWordWrap(True)
        self.btn_approve_selected = QPushButton()
        self.btn_approve_all = QPushButton()
        appr.addWidget(self.lbl_pending, 1)
        appr.addWidget(self.btn_approve_selected)
        appr.addWidget(self.btn_approve_all)
        root.addLayout(appr)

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
        self.tbl_mappings.setSelectionBehavior(QAbstractItemView.SelectionBehavior.SelectRows)
        self.tbl_mappings.setEditTriggers(QAbstractItemView.EditTrigger.NoEditTriggers)
        self.tbl_mappings.verticalHeader().setVisible(False)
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
        self.btn_approve_selected.clicked.connect(self._emit_approve_selected)
        self.btn_approve_all.clicked.connect(lambda: self.approve_requested.emit(None))
        self.retranslate_ui("tr")

    def retranslate_ui(self, lang: str) -> None:
        self.lang = lang
        self.btn_automap.setText(t("btn_auto_map", lang))
        self.btn_save_prof.setText(t("btn_save_profile", lang))
        self.btn_load_prof.setText(t("btn_load_profile", lang))
        self.lbl_override.setText(t("col_type_override", lang))
        self.btn_apply_override.setText(t("confirm", lang))
        self.btn_reset_overrides.setText(t("override_reset", lang))
        self.btn_approve_selected.setText(t("btn_approve_selected", lang))
        self.btn_approve_all.setText(t("btn_approve_all", lang))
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
                t("yes" if m["preserve_text_code"] else "no", self.lang),
                ov_label,
                t(APPROVAL_KEYS.get(m["approval_state"], "approval_suggested"), self.lang),
                f'{float(m["confidence_score"]):.2f}',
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
        self.tbl_mappings.setColumnWidth(7, max(200, self.tbl_mappings.columnWidth(7)))
        self.lbl_info.setText(t("mapped_count", self.lang, count=len(mappings)))
        pending = sum(1 for m in mappings if m.get("approval_state") == "suggested")
        self.lbl_pending.setText(t("suggestions_pending", self.lang, count=pending) if pending else "")
        self.lbl_pending.setVisible(bool(pending))
        self.btn_approve_selected.setEnabled(bool(pending))
        self.btn_approve_all.setEnabled(bool(pending))
        if profile_names is not None:
            self.lst_profiles.clear()
            self.lst_profiles.addItems(profile_names)
            self.lst_profiles.setVisible(bool(profile_names))  # no empty side panel
            self.btn_load_prof.setEnabled(bool(profile_names))

    def _emit_approve_selected(self) -> None:
        rows = sorted({idx.row() for idx in self.tbl_mappings.selectionModel().selectedRows()})
        if rows:
            self.approve_requested.emit(rows)

    def _ask_save_profile(self) -> None:
        name, ok = QInputDialog.getText(self, t("btn_save_profile", self.lang), t("profile_name", self.lang))
        if ok and name.strip():
            self.on_save_profile(name.strip())

    def _ask_load_profile(self) -> None:
        item = self.lst_profiles.currentItem()
        if item:
            self.on_load_profile(item.text())

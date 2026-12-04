"""View 2: Column Mapping Table, Auto-Map & Saved Company Profiles."""
from __future__ import annotations

from typing import Any

from PySide6.QtWidgets import (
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
        self.retranslate_ui("tr")

    def retranslate_ui(self, lang: str) -> None:
        self.lang = lang
        self.btn_automap.setText(t("btn_auto_map", lang))
        self.btn_save_prof.setText(t("btn_save_profile", lang))
        self.btn_load_prof.setText(t("btn_load_profile", lang))
        self.refresh_mappings(self._mappings)

    def refresh_mappings(self, mappings: list[dict[str, Any]], profile_names: list[str] | None = None) -> None:
        self._mappings = mappings
        headers = [
            "#", t("source_col", self.lang), "#", t("target_col", self.lang),
            *(t(key, self.lang) for key in ("mode", "text_code", "approval", "confidence")),
        ]
        rows = [
            [
                m["source_col_index"],
                m["source_header_normalized"],
                m["target_col_index"],
                m["target_header_normalized"],
                m["transfer_mode"],
                m["preserve_text_code"],
                m["approval_state"],
                m["confidence_score"],
            ]
            for m in mappings
        ]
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

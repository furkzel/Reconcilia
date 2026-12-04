"""Settings & Diagnostics View: Language, Light/Dark Theme, Workspace Info & Offline Help."""
from __future__ import annotations

import platform
import sys
from typing import Any

from PySide6.QtWidgets import (
    QComboBox,
    QFileDialog,
    QFormLayout,
    QFrame,
    QGroupBox,
    QHBoxLayout,
    QLabel,
    QLineEdit,
    QPushButton,
    QVBoxLayout,
    QWidget,
)

from ... import __version__
from ...i18n import t


class SettingsView(QWidget):
    """Clean Settings + Offline Environment Diagnostics panel."""

    def __init__(
        self,
        state: dict[str, Any],
        on_lang_changed: Any,
        on_theme_changed: Any | None = None,
        on_shared_sets_changed: Any | None = None,
        parent: QWidget | None = None,
    ) -> None:
        super().__init__(parent)
        self.state = state
        self.lang = str(state.get("lang", "tr"))

        root = QVBoxLayout(self)
        root.setSpacing(10)

        self.grp_cfg = QGroupBox()
        form = QFormLayout(self.grp_cfg)

        self.cmb_lang = QComboBox()
        self.cmb_lang.addItem("Türkçe (tr-TR)", "tr")
        self.cmb_lang.addItem("English (en-US)", "en")
        self.cmb_lang.addItem("Français (fr-FR)", "fr")
        self.lbl_lang = QLabel()
        form.addRow(self.lbl_lang, self.cmb_lang)

        self.cmb_theme = QComboBox()
        self.cmb_theme.addItem("", "light")
        self.cmb_theme.addItem("", "dark")
        self.lbl_theme = QLabel()
        form.addRow(self.lbl_theme, self.cmb_theme)

        self.ed_workspace = QLineEdit(str(state.get("workspace", ".reconcilia")))
        self.ed_workspace.setReadOnly(True)
        self.lbl_ws = QLabel()
        form.addRow(self.lbl_ws, self.ed_workspace)
        self.lbl_shared_sets = QLabel()
        self.ed_shared_sets = QLineEdit(str(state.get("shared_sets_folder", "")))
        self.ed_shared_sets.setReadOnly(True)
        self.btn_shared_sets = QPushButton()
        self.btn_clear_shared_sets = QPushButton()
        share = QHBoxLayout()
        share.addWidget(self.ed_shared_sets, 1)
        share.addWidget(self.btn_shared_sets)
        share.addWidget(self.btn_clear_shared_sets)
        form.addRow(self.lbl_shared_sets, share)
        root.addWidget(self.grp_cfg)

        self.card_diag = QFrame()
        self.card_diag.setObjectName("CardFrame")
        d_lay = QVBoxLayout(self.card_diag)
        self.lbl_diag_title = QLabel()
        self.lbl_diag_title.setObjectName("SectionHeader")
        self.lbl_diag_info = QLabel(
            f"Reconcilia Studio {__version__} · Python {sys.version.split()[0]} · {platform.machine()}"
        )
        self.lbl_diag_info.setObjectName("MutedLabel")
        self.lbl_diag_info.setWordWrap(True)
        d_lay.addWidget(self.lbl_diag_title)
        d_lay.addWidget(self.lbl_diag_info)
        root.addWidget(self.card_diag)

        self.txt_help = QLabel()
        self.txt_help.setWordWrap(True)
        root.addWidget(self.txt_help)
        root.addStretch(1)

        self.cmb_lang.currentIndexChanged.connect(lambda _: on_lang_changed(self.cmb_lang.currentData()))
        if on_theme_changed is not None:
            self.cmb_theme.currentIndexChanged.connect(lambda _: on_theme_changed(self.cmb_theme.currentData()))
        if on_shared_sets_changed is not None:
            self.ed_shared_sets.textChanged.connect(on_shared_sets_changed)
        self.btn_shared_sets.clicked.connect(self._choose_shared_sets)
        self.btn_clear_shared_sets.clicked.connect(self.ed_shared_sets.clear)
        self.retranslate_ui(state.get("lang", "tr"))

    def set_theme_value(self, theme: str) -> None:
        idx = 1 if str(theme).lower() == "dark" else 0
        if self.cmb_theme.currentIndex() != idx:
            self.cmb_theme.blockSignals(True)
            self.cmb_theme.setCurrentIndex(idx)
            self.cmb_theme.blockSignals(False)

    def retranslate_ui(self, lang: str) -> None:
        self.lang = lang
        idx = self.cmb_lang.findData(lang)
        if self.cmb_lang.currentIndex() != idx:
            self.cmb_lang.blockSignals(True)
            self.cmb_lang.setCurrentIndex(idx)
            self.cmb_lang.blockSignals(False)
        self.grp_cfg.setTitle(t("nav_settings_diag", lang).replace("&", "&&"))
        self.lbl_lang.setText(t("lbl_language", lang))
        self.lbl_theme.setText(t("lbl_theme", lang))
        self.lbl_ws.setText(t("lbl_workspace", lang))
        self.lbl_shared_sets.setText(t("shared_sets_folder", lang))
        self.btn_shared_sets.setText(t("btn_browse", lang))
        self.btn_clear_shared_sets.setText(t("clear", lang))
        self.lbl_diag_title.setText(t("runtime", lang))
        self.cmb_theme.setItemText(0, t("theme_light", lang))
        self.cmb_theme.setItemText(1, t("theme_dark", lang))
        self.txt_help.setText(t("msg_settings_info", lang))

    def _choose_shared_sets(self) -> None:
        path = QFileDialog.getExistingDirectory(self, t("shared_sets_folder", self.lang), self.ed_shared_sets.text())
        if path:
            self.ed_shared_sets.setText(path)

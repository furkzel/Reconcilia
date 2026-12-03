"""Settings & Diagnostics View: Language, Light/Dark Theme, Workspace Info & Offline Help."""
from __future__ import annotations

import platform
import sys
from typing import Any

from PySide6.QtWidgets import (
    QComboBox,
    QFormLayout,
    QFrame,
    QGroupBox,
    QLabel,
    QLineEdit,
    QPlainTextEdit,
    QVBoxLayout,
    QWidget,
)

from ...i18n import t


class SettingsView(QWidget):
    """Clean Settings + Offline Environment Diagnostics panel."""

    def __init__(
        self,
        state: dict[str, Any],
        on_lang_changed: Any,
        on_theme_changed: Any | None = None,
        parent: QWidget | None = None,
    ) -> None:
        super().__init__(parent)
        self.state = state

        root = QVBoxLayout(self)
        root.setSpacing(10)

        self.grp_cfg = QGroupBox()
        form = QFormLayout(self.grp_cfg)

        self.cmb_lang = QComboBox()
        self.cmb_lang.addItem("Türkçe (tr-TR)", "tr")
        self.cmb_lang.addItem("English (en-US)", "en")
        self.lbl_lang = QLabel()
        form.addRow(self.lbl_lang, self.cmb_lang)

        self.cmb_theme = QComboBox()
        self.cmb_theme.addItem("Açık / Light", "light")
        self.cmb_theme.addItem("Koyu / Dark", "dark")
        self.lbl_theme = QLabel()
        form.addRow(self.lbl_theme, self.cmb_theme)

        self.ed_workspace = QLineEdit(str(state.get("workspace", ".reconcilia")))
        self.ed_workspace.setReadOnly(True)
        self.lbl_ws = QLabel()
        form.addRow(self.lbl_ws, self.ed_workspace)
        root.addWidget(self.grp_cfg)

        self.card_diag = QFrame()
        self.card_diag.setObjectName("CardFrame")
        d_lay = QVBoxLayout(self.card_diag)
        self.lbl_diag_title = QLabel()
        self.lbl_diag_title.setObjectName("SectionHeader")
        self.lbl_diag_info = QLabel(
            f"Python {sys.version.split()[0]} · {platform.machine()} · Offline Zero-Network Mode · RC3 (2.0.0rc3)"
        )
        self.lbl_diag_info.setObjectName("MutedLabel")
        self.lbl_diag_info.setWordWrap(True)
        d_lay.addWidget(self.lbl_diag_title)
        d_lay.addWidget(self.lbl_diag_info)
        root.addWidget(self.card_diag)

        self.txt_help = QPlainTextEdit()
        self.txt_help.setReadOnly(True)
        root.addWidget(self.txt_help, 1)

        self.cmb_lang.currentIndexChanged.connect(lambda _: on_lang_changed(self.cmb_lang.currentData()))
        if on_theme_changed is not None:
            self.cmb_theme.currentIndexChanged.connect(lambda _: on_theme_changed(self.cmb_theme.currentData()))
        self.retranslate_ui(state.get("lang", "tr"))

    def set_theme_value(self, theme: str) -> None:
        idx = 1 if str(theme).lower() == "dark" else 0
        if self.cmb_theme.currentIndex() != idx:
            self.cmb_theme.blockSignals(True)
            self.cmb_theme.setCurrentIndex(idx)
            self.cmb_theme.blockSignals(False)

    def retranslate_ui(self, lang: str) -> None:
        is_tr = not str(lang).lower().startswith("en")
        idx = 0 if is_tr else 1
        if self.cmb_lang.currentIndex() != idx:
            self.cmb_lang.blockSignals(True)
            self.cmb_lang.setCurrentIndex(idx)
            self.cmb_lang.blockSignals(False)
        self.grp_cfg.setTitle(t("nav_settings_diag", lang).replace("&", "&&"))
        self.lbl_lang.setText(t("lbl_language", lang))
        self.lbl_theme.setText(t("lbl_theme", lang))
        self.lbl_ws.setText(t("lbl_workspace", lang))
        self.lbl_diag_title.setText("Çalışma Ortamı Tanılaması" if is_tr else "Runtime Environment Diagnostics")
        self.txt_help.setPlainText(
            t("msg_settings_info", lang)
            + "\n\nControls: K01–K30 (K1–K14 Actuarial + K15–K30 Hardening)\n"
            + "Analytics: A1–A9 (Exact Decimal & Explicitly Missing Unobserved Horizon Cells)"
        )

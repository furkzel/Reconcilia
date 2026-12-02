"""View 9: Offline Settings, Workspace Path, Live TR/EN Toggle & Help Reference."""
from __future__ import annotations

from typing import Any

from PySide6.QtWidgets import (
    QComboBox,
    QFormLayout,
    QGroupBox,
    QLabel,
    QLineEdit,
    QPlainTextEdit,
    QVBoxLayout,
    QWidget,
)

from ...i18n import t


class SettingsView(QWidget):
    def __init__(self, state: dict[str, Any], on_lang_changed: Any, parent: QWidget | None = None) -> None:
        super().__init__(parent)
        self.state = state

        root = QVBoxLayout(self)
        self.grp_cfg = QGroupBox()
        form = QFormLayout(self.grp_cfg)

        self.cmb_lang = QComboBox()
        self.cmb_lang.addItem("Türkçe (tr-TR)", "tr")
        self.cmb_lang.addItem("English (en-US)", "en")
        self.lbl_lang = QLabel()
        form.addRow(self.lbl_lang, self.cmb_lang)

        self.ed_workspace = QLineEdit(str(state.get("workspace", ".reconcilia")))
        self.ed_workspace.setReadOnly(True)
        self.lbl_ws = QLabel()
        form.addRow(self.lbl_ws, self.ed_workspace)

        root.addWidget(self.grp_cfg)

        self.txt_help = QPlainTextEdit()
        self.txt_help.setReadOnly(True)
        root.addWidget(self.txt_help, 1)

        self.cmb_lang.currentIndexChanged.connect(lambda _: on_lang_changed(self.cmb_lang.currentData()))
        self.retranslate_ui(state.get("lang", "tr"))

    def retranslate_ui(self, lang: str) -> None:
        idx = 0 if lang == "tr" else 1
        if self.cmb_lang.currentIndex() != idx:
            self.cmb_lang.blockSignals(True)
            self.cmb_lang.setCurrentIndex(idx)
            self.cmb_lang.blockSignals(False)
        self.grp_cfg.setTitle(t("nav_settings", lang))
        self.lbl_lang.setText(t("lbl_language", lang))
        self.lbl_ws.setText(t("lbl_workspace", lang))
        self.txt_help.setPlainText(
            t("msg_settings_info", lang)
            + "\n\nControls: K01–K30 (K1–K14 Actuarial + K15–K30 Hardening)\n"
            + "Analytics: A1–A9 (Exact Decimal & Explicitly Missing Unobserved Horizon Cells)"
        )

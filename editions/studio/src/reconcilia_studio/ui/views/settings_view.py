"""Settings & Diagnostics View: Language, Light/Dark Theme, Local Health Check & Sanitized Export."""
from __future__ import annotations

import platform
import sys
from typing import Any

from PySide6.QtCore import Signal
from PySide6.QtWidgets import (
    QCheckBox,
    QComboBox,
    QFileDialog,
    QFormLayout,
    QFrame,
    QGroupBox,
    QHBoxLayout,
    QLabel,
    QLineEdit,
    QPlainTextEdit,
    QPushButton,
    QVBoxLayout,
    QWidget,
)

from ... import __version__
from ...i18n import t


class SettingsView(QWidget):
    """Clean Settings + Local Diagnostics & Health Check panel."""

    run_health_check_requested = Signal()
    copy_report_requested = Signal()
    export_report_requested = Signal()
    reduced_motion_changed = Signal(bool)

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
        self._last_health: dict[str, Any] | None = None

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
        self.chk_reduced_motion = QCheckBox()
        form.addRow("", self.chk_reduced_motion)
        self.chk_reduced_motion.toggled.connect(self.reduced_motion_changed.emit)

        self.ed_workspace = QLineEdit(str(state.get("workspace", ".reconcilia-v3")))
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
        d_lay.setSpacing(8)
        d_hdr = QHBoxLayout()
        self.lbl_diag_title = QLabel()
        self.lbl_diag_title.setObjectName("SectionHeader")
        self.lbl_health_badge = QLabel()
        self.lbl_health_badge.setObjectName("BadgeNa")
        d_hdr.addWidget(self.lbl_diag_title, 1)
        d_hdr.addWidget(self.lbl_health_badge)
        d_lay.addLayout(d_hdr)

        self.lbl_diag_info = QLabel(
            f"Reconcilia Studio {__version__} · Python {sys.version.split()[0]} · {platform.machine()}"
        )
        self.lbl_diag_info.setObjectName("MutedLabel")
        self.lbl_diag_info.setWordWrap(True)
        d_lay.addWidget(self.lbl_diag_info)

        self.lbl_health_summary = QLabel()
        self.lbl_health_summary.setWordWrap(True)
        d_lay.addWidget(self.lbl_health_summary)

        d_btns = QHBoxLayout()
        self.btn_run_health = QPushButton()
        self.btn_run_health.setObjectName("PrimaryButton")
        self.btn_copy_report = QPushButton()
        self.btn_export_report = QPushButton()
        d_btns.addWidget(self.btn_run_health)
        d_btns.addWidget(self.btn_copy_report)
        d_btns.addWidget(self.btn_export_report)
        d_btns.addStretch(1)
        d_lay.addLayout(d_btns)

        self.txt_diag_log = QPlainTextEdit()
        self.txt_diag_log.setReadOnly(True)
        self.txt_diag_log.setMinimumHeight(130)
        d_lay.addWidget(self.txt_diag_log)
        root.addWidget(self.card_diag, 1)

        self.txt_help = QLabel()
        self.txt_help.setWordWrap(True)
        root.addWidget(self.txt_help)

        self.cmb_lang.currentIndexChanged.connect(lambda _: on_lang_changed(self.cmb_lang.currentData()))
        if on_theme_changed is not None:
            self.cmb_theme.currentIndexChanged.connect(lambda _: on_theme_changed(self.cmb_theme.currentData()))
        if on_shared_sets_changed is not None:
            self.ed_shared_sets.textChanged.connect(on_shared_sets_changed)
        self.btn_shared_sets.clicked.connect(self._choose_shared_sets)
        self.btn_clear_shared_sets.clicked.connect(self.ed_shared_sets.clear)
        self.btn_run_health.clicked.connect(self.run_health_check_requested.emit)
        self.btn_copy_report.clicked.connect(self.copy_report_requested.emit)
        self.btn_export_report.clicked.connect(self.export_report_requested.emit)
        self.retranslate_ui(state.get("lang", "tr"))

    def set_theme_value(self, theme: str) -> None:
        idx = 1 if str(theme).lower() == "dark" else 0
        if self.cmb_theme.currentIndex() != idx:
            self.cmb_theme.blockSignals(True)
            self.cmb_theme.setCurrentIndex(idx)
            self.cmb_theme.blockSignals(False)

    def apply_health_check(self, health: dict[str, Any], report_text: str = "") -> None:
        self._last_health = health
        ok = bool(health.get("overall_ok"))
        self.lbl_health_badge.setObjectName("BadgePass" if ok else "BadgeWarn")
        self.lbl_health_badge.setText(t("status_pass" if ok else "status_warn", self.lang))
        self.lbl_health_badge.style().unpolish(self.lbl_health_badge)
        self.lbl_health_badge.style().polish(self.lbl_health_badge)

        deps = ", ".join(f"{d['name']} {d['version']}" for d in health.get("dependencies") or [] if d.get("ok"))
        self.lbl_diag_info.setText(
            f"Reconcilia Studio {health.get('app_version', __version__)} · "
            f"Python {health.get('python_version', sys.version.split()[0])} ({health.get('architecture', platform.machine())}) · "
            f"{deps}"
        )
        self.lbl_health_summary.setText(t("diag_check_pass" if ok else "diag_check_warn", self.lang))
        if report_text:
            self.txt_diag_log.setPlainText(report_text)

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
        self.lbl_diag_title.setText(t("diag_health_title", lang))
        self.btn_run_health.setText(t("diag_run_check", lang))
        self.btn_copy_report.setText(t("diag_copy_report", lang))
        self.btn_export_report.setText(t("diag_export_report", lang))
        self.chk_reduced_motion.setText(t("reduced_motion", lang))
        self.cmb_theme.setItemText(0, t("theme_light", lang))
        self.cmb_theme.setItemText(1, t("theme_dark", lang))
        self.txt_help.setText(t("msg_settings_info", lang))
        if self._last_health is not None:
            self.apply_health_check(self._last_health)
        else:
            self.lbl_health_badge.setText(t("not_run", lang))
            self.lbl_health_summary.setText(t("runtime", lang))

    def _choose_shared_sets(self) -> None:
        path = QFileDialog.getExistingDirectory(self, t("shared_sets_folder", self.lang), self.ed_shared_sets.text())
        if path:
            self.ed_shared_sets.setText(path)

"""Human-centered non-modal contextual diagnostic banner & affected-cell preview dialog."""
from __future__ import annotations

from typing import Any

from PySide6.QtCore import Qt, Signal
from PySide6.QtWidgets import (
    QAbstractItemView,
    QDialog,
    QDialogButtonBox,
    QFrame,
    QHBoxLayout,
    QLabel,
    QPlainTextEdit,
    QPushButton,
    QTableView,
    QVBoxLayout,
    QWidget,
)

from ...i18n import t
from ..models import MatrixTableModel

_SEVERITY_OBJECT_NAMES = {
    "auto_resolved": "DiagBannerAuto",
    "warning": "DiagBannerWarn",
    "resolution_available": "DiagBannerAction",
    "blocking": "DiagBannerBlock",
    "unexpected": "DiagBannerError",
}

_ACTION_LABEL_KEYS = {
    "use_numeric_id": "diag_act_numeric_id",
    "preserve_as_text": "diag_act_text",
    "interpret_as_date": "diag_act_date",
    "review_cells": "diag_act_review_cells",
    "reload_workbook": "diag_act_reload",
}


class AffectedCellsDialog(QDialog):
    """Read-only modal preview of affected workbook cells without altering source files."""

    def __init__(self, finding: dict[str, Any], lang: str = "tr", parent: QWidget | None = None) -> None:
        super().__init__(parent)
        self.lang = lang
        self.setWindowTitle(t("diag_preview_title", lang))
        self.resize(680, 380)

        root = QVBoxLayout(self)
        meta = (
            f"{t('diag_workbook', lang)}: {finding.get('workbook_name') or '-'} · "
            f"{t('diag_sheet', lang)}: {finding.get('worksheet_name') or '-'} · "
            f"{t('diag_column', lang)}: {finding.get('column_name') or '-'} · "
            f"{t('diag_affected', lang)}: {finding.get('affected_count', 0)}"
        )
        self.lbl_meta = QLabel(meta)
        self.lbl_meta.setWordWrap(True)
        root.addWidget(self.lbl_meta)

        self.model = MatrixTableModel()
        headers = [
            t("diag_col_cell", lang),
            t("diag_col_row", lang),
            t("diag_col_raw", lang),
            t("diag_col_interp", lang),
            t("diag_col_note", lang),
        ]
        previews = list(finding.get("sample_preview") or [])
        rows = [
            [
                item.get("cell_ref", "-"),
                item.get("row", "-"),
                item.get("raw_value", "-"),
                item.get("interpreted_value", "-"),
                item.get("note", ""),
            ]
            for item in previews
        ]
        if not rows and finding.get("cell_refs"):
            rows = [[ref, "-", "-", "-", finding.get("technical_detail", "")] for ref in finding["cell_refs"][:15]]
        self.model.set_data(headers, rows)

        self.tbl = QTableView()
        self.tbl.setModel(self.model)
        self.tbl.setAlternatingRowColors(True)
        self.tbl.setSelectionBehavior(QAbstractItemView.SelectionBehavior.SelectRows)
        self.tbl.horizontalHeader().setStretchLastSection(True)
        self.tbl.resizeColumnsToContents()
        root.addWidget(self.tbl, 1)

        btns = QDialogButtonBox(QDialogButtonBox.StandardButton.Close)
        btns.button(QDialogButtonBox.StandardButton.Close).setText(t("close", lang))
        btns.rejected.connect(self.reject)
        root.addWidget(btns)


class DiagnosticBanner(QFrame):
    """Inline contextual banner answering what happened, where, whether data changed, auto-recovery, and actions."""

    action_requested = Signal(str, dict)

    def __init__(self, lang: str = "tr", parent: QWidget | None = None) -> None:
        super().__init__(parent)
        self.lang = lang
        self._findings: list[dict[str, Any]] = []
        self._current_index = 0
        self._action_buttons: list[tuple[str, QPushButton]] = []
        self.setObjectName("DiagBannerWarn")

        root = QVBoxLayout(self)
        root.setContentsMargins(12, 10, 12, 10)
        root.setSpacing(6)

        hdr = QHBoxLayout()
        hdr.setSpacing(8)
        self.lbl_badge = QLabel()
        self.lbl_title = QLabel()
        self.lbl_title.setObjectName("SectionHeader")
        self.lbl_title.setWordWrap(True)
        self.lbl_pager = QLabel()
        self.lbl_pager.setObjectName("MutedLabel")
        self.btn_prev = QPushButton("<")
        self.btn_prev.setFixedSize(28, 26)
        self.btn_prev.setStyleSheet("padding: 0px;")
        self.btn_next = QPushButton(">")
        self.btn_next.setFixedSize(28, 26)
        self.btn_next.setStyleSheet("padding: 0px;")
        self.btn_dismiss = QPushButton("×")
        self.btn_dismiss.setFixedSize(28, 26)
        self.btn_dismiss.setStyleSheet("padding: 0px; font-weight: 700;")
        hdr.addWidget(self.lbl_badge)
        hdr.addWidget(self.lbl_title, 1)
        hdr.addWidget(self.lbl_pager)
        hdr.addWidget(self.btn_prev)
        hdr.addWidget(self.btn_next)
        hdr.addWidget(self.btn_dismiss)
        root.addLayout(hdr)

        self.lbl_body = QLabel()
        self.lbl_body.setWordWrap(True)
        root.addWidget(self.lbl_body)

        self.lbl_meta = QLabel()
        self.lbl_meta.setObjectName("MutedLabel")
        self.lbl_meta.setWordWrap(True)
        root.addWidget(self.lbl_meta)

        self.actions_bar = QHBoxLayout()
        self.actions_bar.setSpacing(6)
        self.btn_details_toggle = QPushButton()
        self.btn_details_toggle.setCheckable(True)
        root.addLayout(self.actions_bar)

        self.txt_details = QPlainTextEdit()
        self.txt_details.setReadOnly(True)
        self.txt_details.setMaximumHeight(92)
        self.txt_details.setVisible(False)
        root.addWidget(self.txt_details)

        self.btn_prev.clicked.connect(lambda: self._step(-1))
        self.btn_next.clicked.connect(lambda: self._step(1))
        self.btn_dismiss.clicked.connect(self.clear)
        self.btn_details_toggle.toggled.connect(self._toggle_details)
        self.setVisible(False)

    def _toggle_details(self, checked: bool) -> None:
        self.txt_details.setVisible(checked)
        self.btn_details_toggle.setText(
            t("diag_hide_details" if checked else "diag_show_details", self.lang)
        )

    def _step(self, delta: int) -> None:
        if not self._findings:
            return
        self._current_index = (self._current_index + delta) % len(self._findings)
        self._render_current()

    def clear(self) -> None:
        self._findings = []
        self._current_index = 0
        self.txt_details.setVisible(False)
        self.btn_details_toggle.setChecked(False)
        self.setVisible(False)

    def set_findings(self, findings: list[dict[str, Any]] | None) -> None:
        valid = [f for f in (findings or []) if isinstance(f, dict)]
        # Order blocking/unexpected/resolution_available ahead of auto_resolved/warning
        prio = {"blocking": 0, "unexpected": 1, "resolution_available": 2, "warning": 3, "auto_resolved": 4}
        valid.sort(key=lambda f: prio.get(str(f.get("severity", "warning")), 5))
        self._findings = valid
        self._current_index = 0
        if not valid:
            self.setVisible(False)
            return
        self.setVisible(True)
        self._render_current()

    def retranslate_ui(self, lang: str) -> None:
        self.lang = lang
        if self._findings:
            self._render_current()

    def current_finding(self) -> dict[str, Any] | None:
        if 0 <= self._current_index < len(self._findings):
            return self._findings[self._current_index]
        return None

    def _render_current(self) -> None:
        f = self.current_finding()
        if f is None:
            self.setVisible(False)
            return

        sev = str(f.get("severity", "warning"))
        obj_name = _SEVERITY_OBJECT_NAMES.get(sev, "DiagBannerWarn")
        if self.objectName() != obj_name:
            self.setObjectName(obj_name)
            self.style().unpolish(self)
            self.style().polish(self)

        badge_key = f"diag_sev_{sev}"
        self.lbl_badge.setText(t(badge_key, self.lang))

        title_key = str(f.get("title_key") or "diag_title_unexpected")
        self.lbl_title.setText(t(title_key, self.lang))

        params = dict(f.get("summary_params") or {})
        params.setdefault("workbook", f.get("workbook_name") or "-")
        params.setdefault("sheet", f.get("worksheet_name") or "-")
        params.setdefault("column", f.get("column_name") or "-")
        params.setdefault("count", f.get("affected_count", 0))
        sum_key = str(f.get("summary_key") or "diag_sum_unexpected")
        try:
            body_text = t(sum_key, self.lang, **params)
        except Exception:
            body_text = f.get("technical_detail") or t("operation_failed", self.lang)
        self.lbl_body.setText(body_text)

        stage_label = t(f"diag_stage_{f.get('stage', 'preflight')}", self.lang)
        data_state = t("diag_data_unchanged", self.lang) if not f.get("data_modified") else t("diag_data_modified", self.lang)
        rec_state = t("diag_rec_yes" if f.get("auto_recovered") else "diag_rec_no", self.lang)
        cells = ", ".join(list(f.get("cell_refs") or [])[:5])
        cell_part = f" · {t('diag_cells', self.lang)}: {cells}" if cells else ""
        self.lbl_meta.setText(f"{stage_label} · {data_state} · {rec_state}{cell_part}")

        # Pager visibility
        multi = len(self._findings) > 1
        self.lbl_pager.setVisible(multi)
        self.btn_prev.setVisible(multi)
        self.btn_next.setVisible(multi)
        if multi:
            self.lbl_pager.setText(f"{self._current_index + 1} / {len(self._findings)}")

        # Rebuild contextual action buttons
        for _act, btn in self._action_buttons:
            self.actions_bar.removeWidget(btn)
            btn.deleteLater()
        self._action_buttons.clear()
        self.actions_bar.removeWidget(self.btn_details_toggle)

        while self.actions_bar.count():
            item = self.actions_bar.takeAt(0)
            if item.widget() is not None and item.widget() is not self.btn_details_toggle:
                item.widget().deleteLater()

        for act_id in list(f.get("recommended_actions") or []):
            btn = QPushButton(t(_ACTION_LABEL_KEYS.get(act_id, "diag_act_reload"), self.lang))
            if act_id in ("use_numeric_id", "preserve_as_text", "reload_workbook") and len(self._action_buttons) == 0:
                btn.setObjectName("PrimaryButton")
            else:
                btn.setObjectName("SecondaryButton")
            finding_copy = dict(f)
            btn.clicked.connect(lambda _checked=False, aid=act_id, fc=finding_copy: self.action_requested.emit(aid, fc))
            self.actions_bar.addWidget(btn)
            self._action_buttons.append((act_id, btn))

        self.actions_bar.addStretch(1)
        self.btn_details_toggle.setText(
            t("diag_hide_details" if self.btn_details_toggle.isChecked() else "diag_show_details", self.lang)
        )
        self.actions_bar.addWidget(self.btn_details_toggle)

        tech = f.get("technical_detail") or ""
        role = f.get("role") or "-"
        cat = f.get("category") or "-"
        self.txt_details.setPlainText(f"stage={f.get('stage')} role={role} category={cat}\n{tech}".strip())

"""View 2: Column Mapping Table, Auto-Map & Saved Company Profiles.

Every mapping row is bound to two *physical* columns (letter + header) chosen from full column lists, so
duplicate or blank headers stay distinguishable and the operator can freely change the correspondence.
Edits are reported through signals; the main window owns the plan state and marks preflight stale.
"""
from __future__ import annotations

from typing import Any

from PySide6.QtCore import QEvent, QObject, Signal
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
from ..column_refs import (
    SOURCE,
    TARGET,
    column_choices,
    column_label,
    find_mapping_issues,
    issue_text,
    role_headers,
)
from ..models import MatrixTableModel


APPROVAL_KEYS = {
    "approved_exact": "approval_exact", "suggested": "approval_suggested",
    "approved_manual": "approval_manual", "approved_set": "approval_set",
}
TYPE_MODES = ("auto", "text", "numeric_id", "decimal", "date")
_TYPE_LABEL_KEYS = {
    "auto": "override_auto", "text": "interp_text", "numeric_id": "override_numeric_id",
    "decimal": "override_decimal", "date": "override_date",
}
_INVALID_STYLE = "QComboBox { border: 1px solid #c0392b; }"

# Rows get their combo boxes only while they are (nearly) on screen: every combo box owns a popup container, so a
# 50-row mapping with four combos per row used to create and re-style >2000 widgets on each refresh / theme switch.
_ROW_BUFFER = 6
_FIRST_SCREEN_ROWS = 20

# Table columns
COL_SOURCE, COL_TARGET, COL_MODE, COL_TEXTCODE, COL_STYPE, COL_TTYPE, COL_APPROVAL, COL_CONF, COL_CHECK = range(9)


class MappingView(QWidget):
    override_changed = Signal(str, str)
    approve_requested = Signal(object)  # list[int] of mapping row indexes, or None for all suggestions
    column_edit_requested = Signal(int, str, int)  # row, "source"|"target", physical column index (0 = unmap target)
    type_edit_requested = Signal(int, str, str)  # row, "source"|"target", mode
    add_mapping_requested = Signal(int)  # unmapped source column index
    mappings_refreshed = Signal()

    def __init__(self, state: dict[str, Any], on_automap: Any, on_save_profile: Any, on_load_profile: Any, parent: QWidget | None = None) -> None:
        super().__init__(parent)
        self.state = state
        self.on_automap = on_automap
        self.on_save_profile = on_save_profile
        self.on_load_profile = on_load_profile
        self.model = MatrixTableModel()
        self._mappings: list[dict[str, Any]] = []
        self.lang = "tr"
        self._building = False
        self._combos: dict[tuple[int, int], QComboBox] = {}
        self._ctx: dict[str, Any] = {}
        self.row_issues: dict[int, str] = {}
        self.profile_notice = ""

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

        # Inline (non-modal) validation and profile rebind messages.
        self.lbl_issues = QLabel()
        self.lbl_issues.setObjectName("WarnLabel")
        self.lbl_issues.setWordWrap(True)
        self.lbl_issues.setVisible(False)
        root.addWidget(self.lbl_issues)

        add_bar = QHBoxLayout()
        self.lbl_add = QLabel()
        self.cmb_add_source = QComboBox()
        self.cmb_add_source.setMinimumWidth(200)
        self.btn_add_mapping = QPushButton()
        self.btn_reset_overrides = QPushButton()
        add_bar.addWidget(self.lbl_add)
        add_bar.addWidget(self.cmb_add_source)
        add_bar.addWidget(self.btn_add_mapping)
        add_bar.addStretch(1)
        add_bar.addWidget(self.btn_reset_overrides)
        root.addLayout(add_bar)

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

        self.tbl_mappings.verticalScrollBar().valueChanged.connect(lambda _v: self._ensure_visible_rows())
        self.tbl_mappings.viewport().installEventFilter(self)
        self.btn_automap.clicked.connect(self.on_automap)
        self.btn_save_prof.clicked.connect(self._ask_save_profile)
        self.btn_load_prof.clicked.connect(self._ask_load_profile)
        self.btn_add_mapping.clicked.connect(self._emit_add_mapping)
        self.btn_reset_overrides.clicked.connect(lambda: self.override_changed.emit("*", "auto"))
        self.btn_approve_selected.clicked.connect(self._emit_approve_selected)
        self.btn_approve_all.clicked.connect(lambda: self.approve_requested.emit(None))
        self.retranslate_ui("tr")

    def retranslate_ui(self, lang: str) -> None:
        self.lang = lang
        self.btn_automap.setText(t("btn_auto_map", lang))
        self.btn_save_prof.setText(t("btn_save_profile", lang))
        self.btn_load_prof.setText(t("btn_load_profile", lang))
        self.lbl_add.setText(t("map_add_source", lang))
        self.btn_add_mapping.setText(t("map_add", lang))
        self.btn_reset_overrides.setText(t("override_reset", lang))
        self.btn_approve_selected.setText(t("btn_approve_selected", lang))
        self.btn_approve_all.setText(t("btn_approve_all", lang))
        self.refresh_mappings(self._mappings)

    # -- accessors used by tests and the main window ---------------------------------------------
    def source_combo(self, row: int) -> QComboBox:
        self._materialize(row, row)
        return self._combos[(row, COL_SOURCE)]

    def target_combo(self, row: int) -> QComboBox:
        self._materialize(row, row)
        return self._combos[(row, COL_TARGET)]

    def type_combo(self, row: int, side: str = SOURCE) -> QComboBox:
        self._materialize(row, row)
        return self._combos[(row, COL_STYPE if side == SOURCE else COL_TTYPE)]

    def set_profile_notice(self, text: str) -> None:
        """Inline message for a profile that could not be fully bound (rebind needed)."""
        self.profile_notice = text
        self._update_issue_label()

    # -- rendering --------------------------------------------------------------------------------
    def _type_combo(self, current: str, row: int, side: str) -> QComboBox:
        box = QComboBox()
        for mode in TYPE_MODES:
            box.addItem(t(_TYPE_LABEL_KEYS[mode], self.lang), mode)
        idx = box.findData(current)
        box.setCurrentIndex(idx if idx >= 0 else 0)
        box.currentIndexChanged.connect(lambda _i, r=row, s=side, b=box: self._on_type_changed(r, s, b))
        return box

    def _column_combo(self, role: str, current: int, headers: list[str], row: int, *, allow_unmap: bool) -> QComboBox:
        box = QComboBox()
        box.setMinimumWidth(150)
        box.setSizeAdjustPolicy(QComboBox.SizeAdjustPolicy.AdjustToContents)
        if allow_unmap:
            box.addItem(t("map_not_mapped", self.lang), 0)
        for index, label in column_choices(self.state, role, headers, self.lang):
            box.addItem(label, index)
        if box.findData(current) < 0:  # invalid index: keep it visible so the operator sees what is wrong
            box.addItem(column_label(self.state, role, current, headers, self.lang), current)
        box.setCurrentIndex(box.findData(current))
        box.currentIndexChanged.connect(lambda _i, r=row, s=role, b=box: self._on_column_changed(r, s, b))
        return box

    def refresh_mappings(self, mappings: list[dict[str, Any]], profile_names: list[str] | None = None) -> None:
        self._mappings = mappings
        overrides = dict(self.state.get("column_overrides") or {})
        src_headers = role_headers(self.state, SOURCE, mappings)
        tgt_headers = role_headers(self.state, TARGET, mappings)
        issues = find_mapping_issues(mappings, len(src_headers), len(tgt_headers))
        self.row_issues = {}
        for issue in issues:
            text = issue_text(issue, self.state, self.lang)
            self.row_issues[issue.row] = f"{self.row_issues[issue.row]} {text}" if issue.row in self.row_issues else text
        headers = [
            t("source_col", self.lang), t("target_col", self.lang),
            *(t(key, self.lang) for key in ("mode", "text_code", "col_type_override")),
            t("map_target_type", self.lang),
            *(t(key, self.lang) for key in ("approval", "confidence", "map_check")),
        ]
        rows = []
        for r, m in enumerate(mappings):
            s_idx, t_idx = m.get("source_col_index"), m.get("target_col_index")
            ov = self._source_mode(m, overrides)
            tov = overrides.get(f"target::col:{t_idx}", "auto")
            rows.append([
                column_label(self.state, SOURCE, s_idx, src_headers, self.lang),
                column_label(self.state, TARGET, t_idx, tgt_headers, self.lang),
                m["transfer_mode"],
                t("yes" if m["preserve_text_code"] else "no", self.lang),
                t(_TYPE_LABEL_KEYS.get(ov, "override_auto"), self.lang),
                t(_TYPE_LABEL_KEYS.get(tov, "override_auto"), self.lang),
                t(APPROVAL_KEYS.get(m["approval_state"], "approval_suggested"), self.lang),
                f'{float(m.get("confidence_score", 1.0)):.2f}',
                self.row_issues.get(r, ""),
            ])
        scroll = self.tbl_mappings.verticalScrollBar().value()
        self._ctx = {"src": src_headers, "tgt": tgt_headers, "overrides": overrides, "issues": issues}
        self._building = True
        try:
            self.model.set_data(headers, rows)
            self._combos.clear()
        finally:
            self._building = False
        self.tbl_mappings.verticalScrollBar().setValue(scroll)
        self._ensure_visible_rows()
        self.tbl_mappings.resizeColumnsToContents()
        for col in (COL_SOURCE, COL_TARGET, COL_STYPE, COL_TTYPE):
            self.tbl_mappings.setColumnWidth(col, max(150 if col in (COL_SOURCE, COL_TARGET) else 130, self.tbl_mappings.columnWidth(col)))
        self.tbl_mappings.verticalScrollBar().setValue(scroll)
        self._refresh_add_combo(mappings, src_headers)
        self.lbl_info.setText(t("mapped_count", self.lang, count=len(mappings)))
        pending = sum(1 for m in mappings if m.get("approval_state") == "suggested")
        self.lbl_pending.setText(t("suggestions_pending", self.lang, count=pending) if pending else "")
        self.lbl_pending.setVisible(bool(pending))
        # Nothing pending: the approve buttons would only be grey full-width bars, so they are not shown at all.
        for button in (self.btn_approve_selected, self.btn_approve_all):
            button.setEnabled(bool(pending))
            button.setVisible(bool(pending))
        self._update_issue_label()
        if profile_names is not None:
            self.lst_profiles.clear()
            self.lst_profiles.addItems(profile_names)
            self.lst_profiles.setVisible(bool(profile_names))  # no empty side panel
            self.btn_load_prof.setEnabled(bool(profile_names))
        self.mappings_refreshed.emit()

    def eventFilter(self, obj: QObject, event: QEvent) -> bool:  # noqa: N802
        if obj is self.tbl_mappings.viewport() and event.type() in (QEvent.Type.Resize, QEvent.Type.Show):
            self._ensure_visible_rows()
        return False

    def _visible_span(self) -> tuple[int, int]:
        count = self.model.rowCount()
        if not count:
            return 0, -1
        view = self.tbl_mappings
        if not view.isVisible() or view.viewport().height() < 60:
            return 0, min(count - 1, _FIRST_SCREEN_ROWS)  # not laid out yet: the first screenful
        first = max(view.rowAt(0), 0)
        last = view.rowAt(view.viewport().height() - 1)
        last = count - 1 if last < 0 else last
        return max(0, first - _ROW_BUFFER), min(count - 1, last + _ROW_BUFFER)

    def _ensure_visible_rows(self) -> None:
        first, last = self._visible_span()
        self._materialize(first, last)

    def _materialize(self, first: int, last: int) -> None:
        """Create the combo boxes of rows ``first..last`` that do not have them yet."""
        if not self._ctx:
            return
        issues, overrides = self._ctx["issues"], self._ctx["overrides"]
        was = self._building
        self._building = True
        try:
            for r in range(max(first, 0), min(last, len(self._mappings) - 1) + 1):
                if (r, COL_SOURCE) in self._combos:
                    continue
                m = self._mappings[r]
                s_idx, t_idx = m.get("source_col_index"), m.get("target_col_index")
                widgets = {
                    COL_SOURCE: self._column_combo(SOURCE, s_idx, self._ctx["src"], r, allow_unmap=False),
                    COL_TARGET: self._column_combo(TARGET, t_idx, self._ctx["tgt"], r, allow_unmap=True),
                    COL_STYPE: self._type_combo(self._source_mode(m, overrides), r, SOURCE),
                    COL_TTYPE: self._type_combo(overrides.get(f"target::col:{t_idx}", "auto"), r, TARGET),
                }
                bad = {SOURCE: any(i.row == r and i.side == SOURCE for i in issues),
                       TARGET: any(i.row == r and i.side == TARGET for i in issues)}
                for col, box in widgets.items():
                    if (col == COL_SOURCE and bad[SOURCE]) or (col == COL_TARGET and bad[TARGET]):
                        box.setStyleSheet(_INVALID_STYLE)
                        box.setToolTip(self.row_issues.get(r, ""))
                    self._combos[(r, col)] = box
                    self.tbl_mappings.setIndexWidget(self.model.index(r, col), box)
        finally:
            self._building = was

    @staticmethod
    def _source_mode(m: dict[str, Any], overrides: dict[str, str]) -> str:
        s_idx = m.get("source_col_index")
        return m.get("expected_data_type") or overrides.get(f"col:{s_idx}") or overrides.get(
            str(m.get("source_header_normalized") or ""), "auto")

    def _update_issue_label(self) -> None:
        parts = []
        if self.row_issues:
            parts.append(t("map_issues_banner", self.lang, count=len(self.row_issues)))
            parts.extend(f"#{row + 1}: {text}" for row, text in sorted(self.row_issues.items()))
        if self.profile_notice:
            parts.append(self.profile_notice)
        self.lbl_issues.setText("\n".join(parts))
        self.lbl_issues.setVisible(bool(parts))

    def _refresh_add_combo(self, mappings: list[dict[str, Any]], src_headers: list[str]) -> None:
        used = {m.get("source_col_index") for m in mappings}
        self.cmb_add_source.blockSignals(True)
        self.cmb_add_source.clear()
        for index, label in column_choices(self.state, SOURCE, src_headers, self.lang):
            if index not in used:
                self.cmb_add_source.addItem(label, index)
        if not self.cmb_add_source.count():
            self.cmb_add_source.addItem(t("map_add_none", self.lang), 0)
        self.cmb_add_source.blockSignals(False)
        self.btn_add_mapping.setEnabled(bool(self.cmb_add_source.currentData()))

    # -- user edits -------------------------------------------------------------------------------
    def _on_column_changed(self, row: int, role: str, box: QComboBox) -> None:
        if not self._building and box.currentData() is not None:
            self.column_edit_requested.emit(row, role, int(box.currentData()))

    def _on_type_changed(self, row: int, side: str, box: QComboBox) -> None:
        if not self._building:
            self.type_edit_requested.emit(row, side, str(box.currentData() or "auto"))

    def _emit_add_mapping(self) -> None:
        index = self.cmb_add_source.currentData()
        if index:
            self.add_mapping_requested.emit(int(index))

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

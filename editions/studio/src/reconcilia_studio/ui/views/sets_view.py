"""Transfer set library with an operator preview and original interchange payload."""
from __future__ import annotations

import json
from pathlib import Path
from typing import Any

from PySide6.QtCore import Qt
from PySide6.QtWidgets import (
    QCheckBox,
    QComboBox,
    QFileDialog,
    QFrame,
    QGridLayout,
    QHBoxLayout,
    QInputDialog,
    QLabel,
    QLineEdit,
    QListWidget,
    QMessageBox,
    QPlainTextEdit,
    QPushButton,
    QVBoxLayout,
    QWidget,
)

from ...i18n import t


class SetsView(QWidget):
    def __init__(self, state: dict[str, Any], actions: dict[str, Any], parent: QWidget | None = None) -> None:
        super().__init__(parent)
        self.state = state
        self.actions = actions
        self.lang = "tr"
        self._items_meta: list[dict[str, Any]] = []
        self._detail: dict[str, Any] | None = None

        root = QVBoxLayout(self)
        top = QHBoxLayout()
        self.ed_search = QLineEdit()
        self.chk_archived = QCheckBox()
        self.btn_create_set = QPushButton()
        self.btn_create_set.setObjectName("PrimaryButton")
        self.btn_import = QPushButton()
        top.addWidget(self.ed_search, 1)
        top.addWidget(self.chk_archived)
        top.addWidget(self.btn_create_set)
        top.addWidget(self.btn_import)
        root.addLayout(top)

        self.lbl_recent_list = QLabel()
        self.lbl_recent_list.setTextFormat(Qt.TextFormat.PlainText)
        self.lbl_recent_list.setWordWrap(True)
        root.addWidget(self.lbl_recent_list)

        split = QHBoxLayout()
        self.lst_sets = QListWidget()
        self.lst_sets.setMinimumWidth(170)
        split.addWidget(self.lst_sets, 2)

        right = QFrame()
        right.setObjectName("CardFrame")
        detail = QVBoxLayout(right)
        self.lbl_sel_title = QLabel()
        self.lbl_sel_title.setObjectName("SectionHeader")
        self.lbl_sel_meta = QLabel()
        for label in (self.lbl_sel_title, self.lbl_sel_meta):
            label.setTextFormat(Qt.TextFormat.PlainText)
            label.setWordWrap(True)
            detail.addWidget(label)
        self.cmb_panel = QComboBox()
        self.cmb_panel.currentIndexChanged.connect(self._render_preview)
        detail.addWidget(self.cmb_panel)
        self.txt_preview = QPlainTextEdit()
        self.txt_preview.setReadOnly(True)
        detail.addWidget(self.txt_preview, 1)

        self.btn_activate = QPushButton()
        self.btn_activate.setObjectName("PrimaryButton")
        self.btn_export = QPushButton()
        self.btn_toggle_details = QPushButton()
        self.btn_toggle_details.setCheckable(True)
        self.btn_default = QPushButton()
        self.btn_duplicate = QPushButton()
        self.btn_rename = QPushButton()
        self.btn_bump = QPushButton()
        self.btn_archive = QPushButton()
        self.btn_delete = QPushButton()
        self.btn_delete.setObjectName("DangerButton")
        self._selection_actions = (
            (self.btn_activate, "set_activate", self._activate_selected),
            (self.btn_export, "set_export", self._ask_export),
            (self.btn_toggle_details, "receipt_details", self._render_preview),
            (self.btn_duplicate, "set_duplicate", lambda: self._ask_new_name("duplicate", "set_duplicate")),
            (self.btn_default, "set_default", lambda: self._apply("set_default", self.selected_name())),
            (self.btn_rename, "set_rename", lambda: self._ask_new_name("rename", "set_rename")),
            (self.btn_bump, "set_bump", lambda: self._apply("bump_version", self.selected_name())),
            (self.btn_archive, "set_archive", self._toggle_archive),
            (self.btn_delete, "set_delete", self._delete_selected),
        )
        grid = QGridLayout()
        for index, (button, _, callback) in enumerate(self._selection_actions):
            grid.addWidget(button, index // 3, index % 3)
            button.clicked.connect(callback)
        detail.addLayout(grid)
        split.addWidget(right, 3)
        root.addLayout(split, 1)

        self.ed_search.textChanged.connect(lambda _: self.actions["refresh"]())
        self.chk_archived.stateChanged.connect(lambda _: self.actions["refresh"]())
        self.lst_sets.currentRowChanged.connect(self._on_select)
        self.btn_create_set.clicked.connect(self._ask_create)
        self.btn_import.clicked.connect(self._ask_import)
        self.retranslate_ui("tr")
        self._on_select(-1)

    def retranslate_ui(self, lang: str) -> None:
        self.lang = lang
        self.ed_search.setPlaceholderText(t("set_search", lang))
        self.chk_archived.setText(t("set_archived", lang))
        self.btn_create_set.setText(t("set_create", lang))
        self.btn_import.setText(t("set_import", lang))
        for button, key, _callback in self._selection_actions:
            button.setText(t(key, lang))
        self._populate_panel_selector(self.cmb_panel.currentData())
        self._render_preview()

    def selected_name(self) -> str:
        row = self.lst_sets.currentRow()
        return self._items_meta[row]["set_name"] if 0 <= row < len(self._items_meta) else ""

    def set_library_data(self, items: list[dict[str, Any]], recent: list[dict[str, Any]], active_name: str = "") -> None:
        previous = self.selected_name()
        self._items_meta = items
        self.lst_sets.blockSignals(True)
        self.lst_sets.clear()
        selected = 0 if items else -1
        for index, item in enumerate(items):
            name = item["set_name"]
            marks = []
            if name == active_name:
                marks.append(t("set_active_mark", self.lang))
            if item.get("is_default"):
                marks.append(t("set_default_mark", self.lang))
            if item.get("archived"):
                marks.append(t("set_archived_mark", self.lang))
            suffix = f" · {' · '.join(marks)}" if marks else ""
            self.lst_sets.addItem(f"{name} (v{item.get('version', 1)})")
            self.lst_sets.item(index).setToolTip(f"{name}{suffix}")
            if name == previous:
                selected = index
        self.lst_sets.setCurrentRow(selected)
        self.lst_sets.blockSignals(False)
        self._on_select(selected)
        recent_names = " · ".join(item["set_name"] for item in recent[:5])
        self.lbl_recent_list.setText(f'{t("set_recent", self.lang)}: {recent_names}' if recent_names else "")
        self.lbl_recent_list.setVisible(bool(recent_names))

    def _on_select(self, _row: int) -> None:
        name = self.selected_name()
        same_set = self._detail and name == self._detail["payload"]["set_name"]
        selection = self.cmb_panel.currentData() if same_set else None
        self._detail = self.actions["inspect"](name) if name else None
        self._populate_panel_selector(selection)
        self._render_preview()

    def _populate_panel_selector(self, selection: int | None) -> None:
        panels = self._detail["payload"]["panels"] if self._detail else []
        self.cmb_panel.blockSignals(True)
        self.cmb_panel.clear()
        if len(panels) > 1:
            self.cmb_panel.addItem(t("set_choose_panel", self.lang), None)
            for panel in panels:
                idx = panel["panel_index"]
                title = f'{t("set_panel", self.lang)} {idx} · {panel.get("target_sheet") or "—"}'
                self.cmb_panel.addItem(title, idx)
            self.cmb_panel.setCurrentIndex(max(0, self.cmb_panel.findData(selection)))
        self.cmb_panel.setVisible(len(panels) > 1)
        self.cmb_panel.blockSignals(False)

    def _render_preview(self) -> None:
        for button, _, _callback in self._selection_actions:
            button.setEnabled(bool(self._detail))
        if not self._detail:
            self.lbl_sel_title.clear()
            self.lbl_sel_meta.clear()
            self.txt_preview.clear()
            return

        payload = self._detail["payload"]
        panels = payload["panels"]
        selection = self.cmb_panel.currentData()
        issue = self._detail["panel_issues"].get(selection) if selection is not None else self._detail["activation_issue"]
        self.btn_activate.setEnabled(issue is None)
        self.btn_default.setEnabled(issue is None and len(panels) == 1)
        self.lbl_sel_title.setText(f"{payload['set_name']} (v{payload['version']})")
        marks = [
            t(key, self.lang) for key, applies in (
                ("set_active_mark", payload["set_name"] == self.state.get("active_set_name")),
                ("set_default_mark", payload.get("is_default")),
                ("set_archived_mark", payload.get("archived")),
            ) if applies
        ]
        meta = t("set_meta", self.lang, count=len(panels), edition=payload["source_edition"].title())
        self.lbl_sel_meta.setText(" · ".join([meta, *marks]))
        if self.btn_toggle_details.isChecked():
            self.txt_preview.setPlainText(json.dumps(payload, ensure_ascii=False, indent=2))
            return

        messages = []
        if payload.get("description"):
            messages.append(payload["description"])
        compat = self._detail["compatibility"]
        missing = compat.get("missing_source_headers", []) + compat.get("missing_target_headers", [])
        if issue:
            messages.append(t(issue, self.lang))
        elif missing and len(panels) == 1:
            messages.append(t("set_missing_headers", self.lang, headers=", ".join(missing)))
        else:
            messages.append(t("set_schema_pending", self.lang))
        for panel in panels:
            panel_label = t("set_panel", self.lang)
            mapping_text = t(
                "set_mapping_meta", self.lang, count=len(panel["column_mappings"]), sheet=panel.get("target_sheet") or "—",
            )
            messages.append(f"{panel_label} {panel['panel_index']} · {mapping_text}")
            messages.extend(f"  {item['source_header']} → {item['target_header']}" for item in panel["column_mappings"])
        self.txt_preview.setPlainText("\n".join(messages))

    def _apply(self, action: str, *args: Any) -> Any:
        try:
            return self.actions[action](*args)
        except (OSError, ValueError, TypeError) as error:
            box = QMessageBox(QMessageBox.Icon.Warning, t("nav_sets", self.lang), t("operation_failed", self.lang), parent=self)
            box.setDetailedText(str(error))
            box.addButton(t("close", self.lang), QMessageBox.ButtonRole.RejectRole)
            box.exec()
            return None

    def _confirm(self, title: str, key: str, name: str) -> bool:
        box = QMessageBox(
            QMessageBox.Icon.Question, t(title, self.lang), t(key, self.lang, name=name), parent=self,
        )
        box.setTextFormat(Qt.TextFormat.PlainText)
        allow = box.addButton(t("confirm", self.lang), QMessageBox.ButtonRole.AcceptRole)
        cancel = box.addButton(t("cancel", self.lang), QMessageBox.ButtonRole.RejectRole)
        box.setDefaultButton(cancel)
        box.exec()
        return box.clickedButton() is allow

    def _ask_create(self) -> None:
        name, ok = QInputDialog.getText(self, t("set_create", self.lang), t("set_name", self.lang))
        name = name.strip()
        if not ok or not name:
            return
        existing = self.actions["inspect"](name)
        if not existing or self._confirm("set_create", "set_confirm_replace", name):
            self._apply("save_current", name)

    def _activate_selected(self) -> None:
        if self.selected_name():
            self._apply("activate", self.selected_name(), self.cmb_panel.currentData())

    def _ask_import(self) -> None:
        path, _ = QFileDialog.getOpenFileName(
            self, t("set_import", self.lang), str(self.state.get("shared_sets_folder") or ""),
            f'{t("set_format", self.lang)} (*.rset.json *.json)',
        )
        if path:
            self._apply("import_file", Path(path))

    def _ask_export(self) -> None:
        name = self.selected_name()
        if not name:
            return
        path, _ = QFileDialog.getSaveFileName(
            self, t("set_export", self.lang), f"{name}.rset.json", f'{t("set_format", self.lang)} (*.rset.json)',
        )
        if path:
            self._apply("export_file", name, Path(path))

    def _ask_new_name(self, action: str, title: str) -> None:
        name = self.selected_name()
        if name:
            new_name, ok = QInputDialog.getText(self, t(title, self.lang), t("set_name", self.lang), text=name)
            if ok and new_name.strip():
                self._apply(action, name, new_name.strip())

    def _toggle_archive(self) -> None:
        row = self.lst_sets.currentRow()
        if 0 <= row < len(self._items_meta):
            item = self._items_meta[row]
            self._apply("archive", item["set_name"], not bool(item.get("archived")))

    def _delete_selected(self) -> None:
        name = self.selected_name()
        if name and self._confirm("set_delete", "set_confirm_delete", name):
            self._apply("delete", name)

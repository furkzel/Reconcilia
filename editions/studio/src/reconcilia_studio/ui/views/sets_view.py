"""Set Library View: search, preview, create, activate, import/export .rset.json v2, rename, duplicate & archive."""
from __future__ import annotations

import json
from pathlib import Path
from typing import Any

from PySide6.QtWidgets import (
    QFileDialog,
    QFrame,
    QHBoxLayout,
    QInputDialog,
    QLabel,
    QLineEdit,
    QListWidget,
    QMessageBox,
    QPlainTextEdit,
    QPushButton,
    QCheckBox,
    QVBoxLayout,
    QWidget,
)


class SetsView(QWidget):
    """First-class Transfer Set management surface inside Reconcilia Studio."""

    def __init__(self, state: dict[str, Any], actions: dict[str, Any], parent: QWidget | None = None) -> None:
        super().__init__(parent)
        self.state = state
        self.actions = actions
        self.lang = "tr"
        self._items_meta: list[dict[str, Any]] = []

        root = QVBoxLayout(self)
        root.setSpacing(10)

        # Search + Recent Quick Chips + Primary Set Creation/Import
        top = QHBoxLayout()
        self.ed_search = QLineEdit()
        self.ed_search.setPlaceholderText("Set ara..." if self.lang == "tr" else "Search sets...")
        self.chk_archived = QCheckBox("Arşivi Göster")
        self.btn_create_set = QPushButton()
        self.btn_create_set.setObjectName("PrimaryButton")
        self.btn_import = QPushButton()
        self.btn_export = QPushButton()
        top.addWidget(self.ed_search, 1)
        top.addWidget(self.chk_archived)
        top.addWidget(self.btn_create_set)
        top.addWidget(self.btn_import)
        top.addWidget(self.btn_export)
        root.addLayout(top)

        # Recent Sets bar
        rec_row = QHBoxLayout()
        self.lbl_recent = QLabel("Son Kullanılanlar:")
        self.lbl_recent.setObjectName("MutedLabel")
        self.lbl_recent_list = QLabel("—")
        rec_row.addWidget(self.lbl_recent)
        rec_row.addWidget(self.lbl_recent_list, 1)
        root.addLayout(rec_row)

        # Split: Left Set List | Right Preview + Actions
        split = QHBoxLayout()
        self.lst_sets = QListWidget()
        self.lst_sets.setMinimumWidth(260)
        split.addWidget(self.lst_sets, 2)

        right = QFrame()
        right.setObjectName("CardFrame")
        r_lay = QVBoxLayout(right)
        self.lbl_sel_title = QLabel("—")
        self.lbl_sel_title.setObjectName("SectionHeader")
        self.lbl_sel_meta = QLabel("—")
        self.lbl_sel_meta.setObjectName("MutedLabel")
        self.lbl_sel_meta.setWordWrap(True)
        self.txt_preview = QPlainTextEdit()
        self.txt_preview.setReadOnly(True)

        btn_row1 = QHBoxLayout()
        self.btn_activate = QPushButton()
        self.btn_activate.setObjectName("PrimaryButton")
        self.btn_default = QPushButton()
        self.btn_duplicate = QPushButton()
        self.btn_rename = QPushButton()
        btn_row1.addWidget(self.btn_activate)
        btn_row1.addWidget(self.btn_default)
        btn_row1.addWidget(self.btn_duplicate)
        btn_row1.addWidget(self.btn_rename)

        btn_row2 = QHBoxLayout()
        self.btn_bump = QPushButton()
        self.btn_archive = QPushButton()
        self.btn_delete = QPushButton()
        self.btn_delete.setObjectName("DangerButton")
        btn_row2.addWidget(self.btn_bump)
        btn_row2.addWidget(self.btn_archive)
        btn_row2.addWidget(self.btn_delete)
        btn_row2.addStretch(1)

        r_lay.addWidget(self.lbl_sel_title)
        r_lay.addWidget(self.lbl_sel_meta)
        r_lay.addWidget(self.txt_preview, 1)
        r_lay.addLayout(btn_row1)
        r_lay.addLayout(btn_row2)
        split.addWidget(right, 3)
        root.addLayout(split, 1)

        self.ed_search.textChanged.connect(lambda _: self.actions["refresh"]())
        self.chk_archived.stateChanged.connect(lambda _: self.actions["refresh"]())
        self.lst_sets.currentRowChanged.connect(self._on_select)
        self.btn_create_set.clicked.connect(self._ask_create)
        self.btn_activate.clicked.connect(self._activate_selected)
        self.btn_import.clicked.connect(self._ask_import)
        self.btn_export.clicked.connect(self._ask_export)
        self.btn_default.clicked.connect(self._toggle_default)
        self.btn_duplicate.clicked.connect(self._ask_duplicate)
        self.btn_rename.clicked.connect(self._ask_rename)
        self.btn_bump.clicked.connect(self._bump_version)
        self.btn_archive.clicked.connect(self._toggle_archive)
        self.btn_delete.clicked.connect(self._delete_selected)

        self.retranslate_ui("tr")

    def retranslate_ui(self, lang: str) -> None:
        self.lang = "en" if str(lang).lower().startswith("en") else "tr"
        is_tr = self.lang == "tr"
        self.ed_search.setPlaceholderText("Set ara..." if is_tr else "Search sets...")
        self.chk_archived.setText("Arşivi Göster" if is_tr else "Show Archived")
        self.lbl_recent.setText("Son Kullanılanlar:" if is_tr else "Recent Sets:")
        self.btn_create_set.setText("Mevcuttan Set Kaydet" if is_tr else "Save Set from Current")
        self.btn_import.setText("İçe Aktar (.rset.json)" if is_tr else "Import (.rset.json)")
        self.btn_export.setText("Dışa Aktar (.rset.json)" if is_tr else "Export (.rset.json)")
        self.btn_activate.setText("Seti Etkinleştir" if is_tr else "Activate Set")
        self.btn_default.setText("Varsayılan Yap" if is_tr else "Set Default")
        self.btn_duplicate.setText("Kopyala" if is_tr else "Duplicate")
        self.btn_rename.setText("Yeniden Adlandır" if is_tr else "Rename")
        self.btn_bump.setText("Sürüm Yükselt" if is_tr else "Bump Version")
        self.btn_archive.setText("Arşivle / Çıkar" if is_tr else "Archive / Unarchive")
        self.btn_delete.setText("Sil" if is_tr else "Delete")

    def selected_name(self) -> str:
        row = self.lst_sets.currentRow()
        if 0 <= row < len(self._items_meta):
            return str(self._items_meta[row].get("set_name", ""))
        return ""

    def set_library_data(self, items: list[dict[str, Any]], recent: list[dict[str, Any]], active_name: str = "") -> None:
        prev = self.selected_name()
        self._items_meta = list(items)
        self.lst_sets.blockSignals(True)
        self.lst_sets.clear()
        sel_idx = 0 if items else -1
        for i, item in enumerate(items):
            name = str(item.get("set_name", ""))
            badges = []
            if name == active_name:
                badges.append("AKTİF" if self.lang == "tr" else "ACTIVE")
            if item.get("is_default"):
                badges.append("VARSAYILAN" if self.lang == "tr" else "DEFAULT")
            if item.get("archived"):
                badges.append("ARŞİV" if self.lang == "tr" else "ARCHIVED")
            tag = f"  [{' · '.join(badges)}]" if badges else ""
            self.lst_sets.addItem(f"{name}  (v{item.get('version', 1)}){tag}")
            if name == prev:
                sel_idx = i
        self.lst_sets.blockSignals(False)
        if sel_idx >= 0:
            self.lst_sets.setCurrentRow(sel_idx)
            self._on_select(sel_idx)
        else:
            self._on_select(-1)
        rec_names = [f"{r['set_name']} (v{r.get('version', 1)})" for r in recent[:5]]
        self.lbl_recent_list.setText("  ·  ".join(rec_names) if rec_names else "—")

    def _on_select(self, row: int) -> None:
        if row < 0 or row >= len(self._items_meta):
            self.lbl_sel_title.setText("—")
            self.lbl_sel_meta.setText("—")
            self.txt_preview.clear()
            return
        name = str(self._items_meta[row].get("set_name", ""))
        detail = self.actions["inspect"](name)
        if not detail:
            return
        compat = detail.get("compatibility") or {}
        payload = detail.get("payload") or {}
        self.lbl_sel_title.setText(f"{name}  (v{payload.get('version', 1)})")
        compat_label = "OK" if compat.get("compatible_clean", True) else f"WARN ({len(compat.get('warnings', []))})"
        self.lbl_sel_meta.setText(
            f"Panels={len(payload.get('panels', []))} | Compatibility={compat_label} | "
            f"Edition={payload.get('source_edition', 'studio')} | UnsupportedRules={len(payload.get('unsupported_rules', []))}"
        )
        self.txt_preview.setPlainText(json.dumps(payload, ensure_ascii=False, indent=2))

    def _ask_create(self) -> None:
        name, ok = QInputDialog.getText(self, "Set", "Set Name:")
        if ok and name.strip():
            self.actions["save_current"](name.strip())

    def _activate_selected(self) -> None:
        name = self.selected_name()
        if name:
            self.actions["activate"](name)

    def _ask_import(self) -> None:
        path, _ = QFileDialog.getOpenFileName(self, "Import Transfer Set", "", "Reconcilia Set (*.rset.json *.json)")
        if not path:
            return
        self.actions["import_file"](Path(path))

    def _ask_export(self) -> None:
        name = self.selected_name()
        if not name:
            return
        path, _ = QFileDialog.getSaveFileName(self, "Export Transfer Set", f"{name}.rset.json", "Reconcilia Set (*.rset.json *.json)")
        if path:
            self.actions["export_file"](name, Path(path))

    def _toggle_default(self) -> None:
        name = self.selected_name()
        if name:
            self.actions["set_default"](name)

    def _ask_duplicate(self) -> None:
        name = self.selected_name()
        if not name:
            return
        new_name, ok = QInputDialog.getText(self, "Duplicate Set", "New Set Name:", text=f"{name}_copy")
        if ok and new_name.strip():
            self.actions["duplicate"](name, new_name.strip())

    def _ask_rename(self) -> None:
        name = self.selected_name()
        if not name:
            return
        new_name, ok = QInputDialog.getText(self, "Rename Set", "New Set Name:", text=name)
        if ok and new_name.strip():
            self.actions["rename"](name, new_name.strip())

    def _bump_version(self) -> None:
        name = self.selected_name()
        if name:
            self.actions["bump_version"](name)

    def _toggle_archive(self) -> None:
        row = self.lst_sets.currentRow()
        if row < 0 or row >= len(self._items_meta):
            return
        meta = self._items_meta[row]
        self.actions["archive"](meta["set_name"], not bool(meta.get("archived")))

    def _delete_selected(self) -> None:
        name = self.selected_name()
        if not name:
            return
        if self.isVisible():
            ans = QMessageBox.question(self, "Delete Set", f"Delete transfer set '{name}'?")
            if ans != QMessageBox.StandardButton.Yes:
                return
        self.actions["delete"](name)

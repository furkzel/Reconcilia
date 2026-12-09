"""Resolution Center dialogs: column interpretation preview and the cell-correction editor.

Both dialogs only collect an operator decision. They never touch the source file or the engine: the main window
turns the result into draft-plan edits (``expected_data_type`` / ``cell_corrections``) and marks results stale.
"""
from __future__ import annotations

from typing import Any

from PySide6.QtCore import Qt
from PySide6.QtWidgets import (
    QAbstractItemView,
    QComboBox,
    QDialog,
    QDialogButtonBox,
    QHBoxLayout,
    QLabel,
    QLineEdit,
    QPushButton,
    QRadioButton,
    QTableWidget,
    QTableWidgetItem,
    QVBoxLayout,
    QWidget,
)

from ...i18n import t
from ...tx.working_data import parse_replacement

MODE_LABEL_KEYS = {"text": "interp_text", "decimal": "override_decimal", "date": "override_date"}
_TYPE_KEYS = (("", "res_type_nochange"), ("text", "res_type_text"), ("number", "res_type_number"),
              ("date", "res_type_date"), ("blank", "res_type_blank"))
_REASON_KEYS = {"not_a_number": "res_corr_bad_number", "not_a_date": "res_corr_bad_date", "unknown_type": "res_corr_bad_type"}


class InterpretColumnDialog(QDialog):
    """Pick how a column is read. With more than one plausible choice nothing is preselected."""

    def __init__(
        self, column_label: str, options: list[str], count: int, samples: list[tuple[Any, str]],
        lang: str = "tr", preselect: str | None = None, parent: QWidget | None = None,
    ) -> None:
        super().__init__(parent)
        self.lang = lang
        self.setWindowTitle(t("res_interp_title", lang, column=column_label))
        self.resize(520, 420)
        root = QVBoxLayout(self)
        prompt = QLabel(t("res_interp_prompt", lang))
        prompt.setWordWrap(True)
        root.addWidget(prompt)
        self.options = [o for o in options if o in MODE_LABEL_KEYS]
        self._radios: dict[str, QRadioButton] = {}
        for mode in self.options:
            radio = QRadioButton(t(MODE_LABEL_KEYS[mode], lang))
            radio.toggled.connect(lambda _on: self._refresh())
            self._radios[mode] = radio
            root.addWidget(radio)
        if len(self.options) == 1:
            preselect = self.options[0]
        if preselect in self._radios:
            self._radios[preselect].setChecked(True)
        self.lbl_affected = QLabel(t("res_interp_affected", lang, count=count))
        root.addWidget(self.lbl_affected)
        root.addWidget(QLabel(t("res_interp_samples", lang)))
        self.tbl_samples = QTableWidget(0, 2)
        self.tbl_samples.setHorizontalHeaderLabels([t("res_col_row", lang), t("res_col_original", lang)])
        self.tbl_samples.setEditTriggers(QAbstractItemView.EditTrigger.NoEditTriggers)
        self.tbl_samples.horizontalHeader().setStretchLastSection(True)
        self.tbl_samples.verticalHeader().setVisible(False)
        for row, value in samples[:10]:
            i = self.tbl_samples.rowCount()
            self.tbl_samples.insertRow(i)
            self.tbl_samples.setItem(i, 0, QTableWidgetItem("" if row in (None, "") else str(row)))
            self.tbl_samples.setItem(i, 1, QTableWidgetItem(str(value)))
        root.addWidget(self.tbl_samples, 1)
        if not samples:
            note = QLabel(t("res_interp_no_samples", lang))
            note.setObjectName("MutedLabel")
            root.addWidget(note)
        self.lbl_hint = QLabel()
        self.lbl_hint.setObjectName("MutedLabel")
        root.addWidget(self.lbl_hint)
        self.buttons = QDialogButtonBox(QDialogButtonBox.StandardButton.Ok | QDialogButtonBox.StandardButton.Cancel)
        self.buttons.button(QDialogButtonBox.StandardButton.Ok).setText(t("res_interp_apply", lang))
        self.buttons.button(QDialogButtonBox.StandardButton.Cancel).setText(t("cancel", lang))
        self.buttons.accepted.connect(self.accept)
        self.buttons.rejected.connect(self.reject)
        root.addWidget(self.buttons)
        self._refresh()

    def selected_mode(self) -> str | None:
        return next((m for m, r in self._radios.items() if r.isChecked()), None)

    def select(self, mode: str) -> None:
        self._radios[mode].setChecked(True)

    def _refresh(self) -> None:
        chosen = self.selected_mode()
        self.buttons.button(QDialogButtonBox.StandardButton.Ok).setEnabled(chosen is not None)
        self.lbl_hint.setText("" if chosen else t("res_interp_choose", self.lang))


class CorrectCellsDialog(QDialog):
    """Per-cell replacement editor. Produces plan-ready ``cell_corrections`` entries; values stay local."""

    COL_ROW, COL_ORIG, COL_TYPE, COL_TYPE_NEW, COL_VALUE, COL_PROPOSED = range(6)

    def __init__(
        self, cells: list[dict[str, Any]], lang: str = "tr", total: int | None = None, parent: QWidget | None = None,
    ) -> None:
        super().__init__(parent)
        self.lang = lang
        self.cells = [dict(c) for c in cells]
        self._undo: list[list[tuple[str, str]]] = []
        self.setWindowTitle(t("res_corr_title", lang))
        self.resize(900, 520)
        root = QVBoxLayout(self)
        intro = QLabel(t("res_corr_intro", lang))
        intro.setWordWrap(True)
        root.addWidget(intro)
        if total is not None and total > len(self.cells):
            more = QLabel(t("res_corr_shown", lang, shown=len(self.cells), total=total))
            more.setWordWrap(True)
            more.setObjectName("MutedLabel")
            root.addWidget(more)

        self.tbl = QTableWidget(len(self.cells), 6)
        self.tbl.setHorizontalHeaderLabels([
            t("res_col_row", lang), t("res_col_original", lang), t("res_col_type", lang),
            t("res_col_replace", lang), t("res_col_value", lang), t("res_col_proposed", lang),
        ])
        self.tbl.setSelectionBehavior(QAbstractItemView.SelectionBehavior.SelectRows)
        self.tbl.setSelectionMode(QAbstractItemView.SelectionMode.ExtendedSelection)
        self.tbl.setEditTriggers(QAbstractItemView.EditTrigger.NoEditTriggers)
        self.tbl.verticalHeader().setVisible(False)
        self.tbl.horizontalHeader().setStretchLastSection(True)
        self._type_boxes: list[QComboBox] = []
        self._value_edits: list[QLineEdit] = []
        for i, cell in enumerate(self.cells):
            original = str(cell.get("value") or "")
            self.tbl.setItem(i, self.COL_ROW, QTableWidgetItem(str(cell.get("source_row"))))
            self.tbl.setItem(i, self.COL_ORIG, QTableWidgetItem(original if original != "" else t("res_blank_shown", lang)))
            self.tbl.setItem(i, self.COL_TYPE, QTableWidgetItem(str(cell.get("type") or "")))
            box = self._make_type_box()
            edit = QLineEdit()
            box.currentIndexChanged.connect(lambda _i, r=i: self._on_edit(r))
            edit.textChanged.connect(lambda _t, r=i: self._on_edit(r))
            self.tbl.setCellWidget(i, self.COL_TYPE_NEW, box)
            self.tbl.setCellWidget(i, self.COL_VALUE, edit)
            self.tbl.setItem(i, self.COL_PROPOSED, QTableWidgetItem(""))
            self._type_boxes.append(box)
            self._value_edits.append(edit)
        self.tbl.setColumnWidth(self.COL_ROW, 90)
        self.tbl.setColumnWidth(self.COL_ORIG, 200)
        self.tbl.setColumnWidth(self.COL_TYPE, 70)
        self.tbl.setColumnWidth(self.COL_TYPE_NEW, 120)
        self.tbl.setColumnWidth(self.COL_VALUE, 160)
        root.addWidget(self.tbl, 1)

        batch = QHBoxLayout()
        batch.addWidget(QLabel(t("res_corr_batch", lang)))
        self.cmb_batch_type = self._make_type_box(include_nochange=False)
        self.ed_batch_value = QLineEdit()
        self.btn_apply_selected = QPushButton(t("res_corr_apply_sel", lang))
        self.btn_undo = QPushButton(t("res_corr_undo", lang))
        self.btn_reset = QPushButton(t("res_corr_reset", lang))
        batch.addWidget(self.cmb_batch_type)
        batch.addWidget(self.ed_batch_value, 1)
        batch.addWidget(self.btn_apply_selected)
        batch.addWidget(self.btn_undo)
        batch.addWidget(self.btn_reset)
        root.addLayout(batch)

        reason_row = QHBoxLayout()
        reason_row.addWidget(QLabel(t("res_corr_reason", lang)))
        self.ed_reason = QLineEdit()
        reason_row.addWidget(self.ed_reason, 1)
        root.addLayout(reason_row)
        self.lbl_status = QLabel()
        self.lbl_status.setWordWrap(True)
        self.lbl_status.setObjectName("WarnLabel")
        self.lbl_status.hide()
        root.addWidget(self.lbl_status)

        self.buttons = QDialogButtonBox(QDialogButtonBox.StandardButton.Ok | QDialogButtonBox.StandardButton.Cancel)
        self.buttons.button(QDialogButtonBox.StandardButton.Ok).setText(t("res_corr_add", lang))
        self.buttons.button(QDialogButtonBox.StandardButton.Cancel).setText(t("cancel", lang))
        self.buttons.accepted.connect(self._accept_if_valid)
        self.buttons.rejected.connect(self.reject)
        root.addWidget(self.buttons)
        self.btn_apply_selected.clicked.connect(self.apply_to_selected)
        self.btn_undo.clicked.connect(self.undo)
        self.btn_reset.clicked.connect(self.reset)
        self.ed_reason.textChanged.connect(lambda _t: self._refresh_state())
        self._refresh_state()

    def _make_type_box(self, include_nochange: bool = True) -> QComboBox:
        box = QComboBox()
        for code, key in _TYPE_KEYS:
            if code or include_nochange:
                box.addItem(t(key, self.lang), code)
        return box

    # ---- state ------------------------------------------------------------------------------------
    def _snapshot(self) -> list[tuple[str, str]]:
        return [(b.currentData() or "", e.text()) for b, e in zip(self._type_boxes, self._value_edits)]

    def _restore(self, snap: list[tuple[str, str]]) -> None:
        for box, edit, (code, text) in zip(self._type_boxes, self._value_edits, snap):
            box.blockSignals(True)
            edit.blockSignals(True)
            box.setCurrentIndex(max(0, box.findData(code)))
            edit.setText(text)
            box.blockSignals(False)
            edit.blockSignals(False)
        for r in range(len(self.cells)):
            self._on_edit(r, refresh=False)
        self._refresh_state()

    def set_replacement(self, row: int, kind: str, value: str = "") -> None:
        """Programmatic equivalent of editing one row (used by tests and by batch apply)."""
        self._type_boxes[row].setCurrentIndex(max(0, self._type_boxes[row].findData(kind)))
        self._value_edits[row].setText(value)

    def selected_rows(self) -> list[int]:
        return sorted({idx.row() for idx in self.tbl.selectionModel().selectedRows()})

    def apply_to_selected(self, rows: list[int] | None = None) -> None:
        targets = rows if isinstance(rows, list) else self.selected_rows()
        if not targets:
            return
        self._undo.append(self._snapshot())
        kind, value = self.cmb_batch_type.currentData(), self.ed_batch_value.text()
        for r in targets:
            self.set_replacement(r, kind, value)

    def undo(self) -> None:
        if self._undo:
            self._restore(self._undo.pop())

    def reset(self) -> None:
        self._undo.append(self._snapshot())
        self._restore([("", "")] * len(self.cells))

    def _on_edit(self, row: int, refresh: bool = True) -> None:
        kind = self._type_boxes[row].currentData() or ""
        text = self._value_edits[row].text()
        self._value_edits[row].setEnabled(kind not in ("", "blank"))
        item = self.tbl.item(row, self.COL_PROPOSED)
        if not kind:
            item.setText("")
            item.setToolTip("")
        else:
            ok, value, why = parse_replacement({"type": kind, "value": text})
            if ok:
                shown = t("res_blank_shown", self.lang) if value is None else str(value)
                item.setText(f"{self.tbl.item(row, self.COL_ORIG).text()}  →  {shown}")
                item.setToolTip("")
            else:
                reason = t(_REASON_KEYS.get(why, "res_corr_bad_type"), self.lang)
                item.setText(reason)
                item.setToolTip(reason)
        if refresh:
            self._refresh_state()

    def validation_errors(self) -> list[str]:
        errors = []
        for i, cell in enumerate(self.cells):
            kind = self._type_boxes[i].currentData() or ""
            if kind:
                ok, _v, why = parse_replacement({"type": kind, "value": self._value_edits[i].text()})
                if not ok:
                    errors.append(t("res_corr_invalid", self.lang, row=cell.get("source_row"),
                                    reason=t(_REASON_KEYS.get(why, "res_corr_bad_type"), self.lang)))
        return errors

    def _refresh_state(self) -> None:
        errors = self.validation_errors()
        chosen = sum(1 for b in self._type_boxes if b.currentData())
        reason_ok = len(" ".join(self.ed_reason.text().split())) >= 3
        if errors:
            message = errors[0]
        elif not chosen:
            message = t("res_corr_nothing", self.lang)
        elif not reason_ok:
            message = t("res_corr_need_reason", self.lang)
        else:
            message = ""
        self.lbl_status.setText(message)
        self.lbl_status.setVisible(bool(message))  # no empty coloured strip when everything is valid
        self.buttons.button(QDialogButtonBox.StandardButton.Ok).setEnabled(not message)
        self.btn_undo.setEnabled(bool(self._undo))

    def is_valid(self) -> bool:
        return not self.lbl_status.text()

    def corrections(self) -> list[dict[str, Any]]:
        """Plan-ready entries for every row with a validated replacement (never includes unchanged rows)."""
        reason = " ".join(self.ed_reason.text().split())
        out = []
        for i, cell in enumerate(self.cells):
            kind = self._type_boxes[i].currentData() or ""
            if not kind:
                continue
            text = self._value_edits[i].text()
            ok, _value, _why = parse_replacement({"type": kind, "value": text})
            if not ok:
                continue
            out.append({
                "source_row": int(cell["source_row"]), "source_col": int(cell["source_col"]),
                "original": str(cell["original"]),
                "replacement": {"type": kind, "value": None if kind == "blank" else text.strip() if kind in ("number", "date") else text},
                "reason": reason,
            })
        return out

    def _accept_if_valid(self) -> None:
        self._refresh_state()
        if self.is_valid():
            self.accept()

    def keyPressEvent(self, event: Any) -> None:  # noqa: N802
        # Enter inside an editor must not submit the dialog implicitly.
        if event.key() in (Qt.Key.Key_Return, Qt.Key.Key_Enter):
            return
        super().keyPressEvent(event)

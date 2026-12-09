"""View 3: M14 Filter DSL Expressions, Constants & Period/Policy Settings."""
from __future__ import annotations

import datetime as dt
import re
from typing import Any

from PySide6.QtWidgets import (
    QComboBox,
    QFormLayout,
    QGroupBox,
    QHBoxLayout,
    QLabel,
    QLineEdit,
    QPushButton,
    QVBoxLayout,
    QWidget,
)

from ...core.canonical import bh, normalize
from ...i18n import t

_AMOUNT_TOKENS = frozenset({
    "TUTAR", "TUTARI", "TUTARLAR", "AMOUNT", "AMOUNTS", "PRIM", "PRIMI", "PRIMLER", "PREMIUM", "PREMIUMS",
    "MONTANT", "MONTANTS",
})


def suggest_amount_column(entries: list[tuple[int, str, str]]) -> int | None:
    """Source index of the only mapped header that token-matches an amount keyword, else None."""
    hits = [
        idx for idx, _label, header in entries
        if any(tok in _AMOUNT_TOKENS for tok in re.split(r"[^A-Z0-9]+", bh(header)))
    ]
    return hits[0] if len(hits) == 1 else None


class FiltersView(QWidget):
    def __init__(self, state: dict[str, Any], parent: QWidget | None = None) -> None:
        super().__init__(parent)
        self.state = state
        root = QVBoxLayout(self)

        self.grp_filters = QGroupBox()
        form = QFormLayout(self.grp_filters)

        self.ed_filter_col = QLineEdit()
        self.ed_filter_expr = QLineEdit()
        self.ed_period = QLineEdit(dt.date.today().strftime("%Y-%m"))
        self.ed_valuation = QLineEdit(dt.date.today().isoformat())
        self.ed_horizon = QLineEdit(dt.date.today().isoformat())
        self.cmb_kind = QComboBox()
        for code in ("paid_incremental", "paid_cumulative", "case_reserve_snapshot", "incurred_cumulative", "premium_written", "exposure_snapshot"):
            self.cmb_kind.addItem(code, code)
        self.cmb_sem = QComboBox()
        for code in ("incremental", "full_snapshot", "delta_adjustment"):
            self.cmb_sem.addItem(code, code)
        self.ed_tol = QLineEdit("0.01")
        self.cmb_amount = QComboBox()
        self.cmb_amount.setMinimumWidth(220)
        self.lbl_amount_note = QLabel()
        self.lbl_amount_note.setWordWrap(True)
        self._amount_entries: list[tuple[int, str, str]] = []  # (source index, "B · header", header)
        self._saved_amount: Any = None          # saved role value (header name or index) awaiting binding
        self._saved_amount_multi: list[Any] = []  # set defines several amount columns (kept as-is)
        self.amount_rebind: str | None = None
        self.amount_suggested = False   # a suggestion is never applied automatically (kept False for settings compat)
        self.amount_suggestion: int | None = None   # source index offered to the operator, not selected
        self._suggest_blocked = False
        self._building_amount = False
        self.cmb_currency = QComboBox()
        self.cmb_currency.addItems(["TRY", "EUR", "USD", "GBP"])
        self.lbl_extra_filters = QLabel()
        self._additional_filters: list[dict[str, Any]] = []

        self.lbl_fcol = QLabel("Filter Column:")
        self.lbl_fexpr = QLabel("M14 Expression (e.g. AXA, >1000, BOS):")
        self.lbl_period = QLabel()
        self.lbl_val = QLabel()
        self.lbl_hor = QLabel()
        self.lbl_kind = QLabel()
        self.lbl_sem = QLabel()
        self.lbl_tol = QLabel()
        self.lbl_amount = QLabel()
        self.lbl_currency = QLabel()
        self.lbl_amount_suggestion = QLabel()
        self.btn_use_amount = QPushButton()
        self.btn_use_amount.clicked.connect(self.use_suggestion)
        self.suggestion_row = QWidget()
        sg = QHBoxLayout(self.suggestion_row)
        sg.setContentsMargins(0, 0, 0, 0)
        sg.addWidget(self.lbl_amount_suggestion)
        sg.addWidget(self.btn_use_amount)
        sg.addStretch(1)
        self.suggestion_row.setVisible(False)

        form.addRow(self.lbl_fcol, self.ed_filter_col)
        form.addRow(self.lbl_fexpr, self.ed_filter_expr)
        form.addRow(self.lbl_period, self.ed_period)
        form.addRow(self.lbl_val, self.ed_valuation)
        form.addRow(self.lbl_hor, self.ed_horizon)
        form.addRow(self.lbl_kind, self.cmb_kind)
        form.addRow(self.lbl_sem, self.cmb_sem)
        form.addRow(self.lbl_tol, self.ed_tol)
        form.addRow(self.lbl_amount, self.cmb_amount)
        form.addRow(self.lbl_amount_note)
        form.addRow(self.suggestion_row)
        form.addRow(self.lbl_currency, self.cmb_currency)
        form.addRow(self.lbl_extra_filters)

        root.addWidget(self.grp_filters)
        root.addStretch(1)
        self.cmb_amount.currentIndexChanged.connect(self._on_amount_selected)
        self.set_mapped_columns([])
        self.retranslate_ui("tr")

    def retranslate_ui(self, lang: str) -> None:
        self.lang = lang
        self.grp_filters.setTitle(t("nav_filters", lang).replace("&", "&&"))
        self.lbl_fcol.setText(t("filter_col", lang))
        self.lbl_fexpr.setText(t("filter_expr", lang))
        self.lbl_period.setText(t("lbl_accounting_period", lang))
        self.lbl_val.setText(t("lbl_valuation_date", lang))
        self.lbl_hor.setText(t("lbl_horizon_date", lang))
        self.lbl_kind.setText(t("lbl_dataset_kind", lang))
        self.lbl_sem.setText(t("lbl_load_semantics", lang))
        self.lbl_tol.setText(t("lbl_tolerance", lang))
        self.lbl_amount.setText(t("financial_column", lang))
        self.lbl_currency.setText(t("default_currency", lang))
        self._display_additional_filters()
        self.cmb_amount.setItemText(0, t("amount_none", lang))
        self._update_amount_note()
        for box in (self.cmb_kind, self.cmb_sem):
            for index in range(box.count()):
                box.setItemText(index, t(box.itemData(index), lang))

    def collect_settings(self) -> dict[str, Any]:
        filters = list(self._additional_filters)
        if self.ed_filter_col.text().strip() and self.ed_filter_expr.text().strip():
            filters.insert(0, {
                "column_name_or_index": self.ed_filter_col.text().strip(),
                "expression": self.ed_filter_expr.text().strip(),
            })
        return {
            "filters": filters,
            "period_semantics": {
                "contract_version": "2.0.0",
                "accounting_period": self.ed_period.text().strip() or dt.date.today().strftime("%Y-%m"),
                "valuation_date": self.ed_valuation.text().strip() or dt.date.today().isoformat(),
                "observation_horizon_end": self.ed_horizon.text().strip() or dt.date.today().isoformat(),
                "dataset_kind": self.cmb_kind.currentData(),
                "load_semantics": self.cmb_sem.currentData(),
            },
            "tolerance": self.ed_tol.text().strip() or "0.01",
            # Selected SOURCE column index (None = no amount role). Saved-name problems are reported, never guessed.
            "amount_col_index": self.selected_amount_index(),
            "amount_rebind": self.amount_rebind,
            "amount_suggested": self.amount_suggested,
            "amount_multi": list(self._saved_amount_multi),
            "default_currency": self.cmb_currency.currentText(),
        }

    def apply_profile(self, profile: dict[str, Any]) -> None:
        filters = profile.get("filters") or []
        self._additional_filters = list(filters[1:])
        self._display_additional_filters()
        if filters and isinstance(filters[0], dict):
            self.ed_filter_col.setText(str(filters[0].get("column_name_or_index", "")))
            self.ed_filter_expr.setText(str(filters[0].get("expression", "")))
        else:
            self.ed_filter_col.clear()
            self.ed_filter_expr.clear()
        tol = (profile.get("policy_overrides") or {}).get("K7_TOLERANS", "0.01")
        for item in profile.get("constants") or []:
            if isinstance(item, dict) and item.get("target_header") == "__K7_TOLERANS__":
                tol = item.get("value", "0.01")
                break
        self.ed_tol.setText(str(tol))

        period = profile.get("period_semantics") or {}
        for editor, key in (
            (self.ed_period, "accounting_period"),
            (self.ed_valuation, "valuation_date"),
            (self.ed_horizon, "observation_horizon_end"),
        ):
            if key in period:
                editor.setText(str(period[key]))
        for box, key in ((self.cmb_kind, "dataset_kind"), (self.cmb_sem, "load_semantics")):
            index = box.findData(period.get(key))
            if index >= 0:
                box.setCurrentIndex(index)
        amounts = list((profile.get("control_roles") or {}).get("amount_cols") or [])
        self._saved_amount = amounts[0] if len(amounts) == 1 else None
        self._saved_amount_multi = amounts if len(amounts) > 1 else []
        self.amount_rebind = None
        self._suggest_blocked = False
        self.set_mapped_columns(self._amount_entries)
        currency = (profile.get("currency_policy") or {}).get("default_currency") or "TRY"
        if self.cmb_currency.findText(currency) < 0:
            self.cmb_currency.addItem(currency)
        self.cmb_currency.setCurrentText(currency)

    def _display_additional_filters(self) -> None:
        count = len(self._additional_filters)
        self.lbl_extra_filters.setText(t("set_more_filters", self.lang, count=count))
        self.lbl_extra_filters.setVisible(bool(count))

    # -- amount role ------------------------------------------------------------------------------
    def selected_amount_index(self) -> int | None:
        data = self.cmb_amount.currentData()
        return int(data) if data else None

    def set_mapped_columns(self, entries: list[tuple[int, str, str]]) -> None:
        """Offer the currently mapped SOURCE columns and (re)bind the saved/suggested amount role."""
        current = self.selected_amount_index()
        self._amount_entries = list(entries)
        self._building_amount = True
        self.cmb_amount.blockSignals(True)
        try:
            self.cmb_amount.clear()
            self.cmb_amount.addItem(t("amount_none", getattr(self, "lang", "tr")), None)
            for idx, label, _header in entries:
                self.cmb_amount.addItem(label, idx)
            chosen: int | None = None
            if self._saved_amount is not None:
                chosen = self._resolve_saved_amount(self._saved_amount)
                if chosen is not None:
                    self._saved_amount, self.amount_rebind = None, None
            elif current is not None and any(e[0] == current for e in entries):
                chosen = current
            # A heuristic match is only offered ("Suggested: C · TUTAR — Use"); the plan has no amount role until
            # the operator clicks Use or selects a column.
            self.amount_suggestion = None
            if (
                chosen is None and self._saved_amount is None and not self._saved_amount_multi
                and not self._suggest_blocked
            ):
                self.amount_suggestion = suggest_amount_column(entries)
            self.amount_suggested = False
            self.cmb_amount.setCurrentIndex(max(0, self.cmb_amount.findData(chosen)) if chosen else 0)
        finally:
            self.cmb_amount.blockSignals(False)
            self._building_amount = False
        self._update_amount_note()

    def _resolve_saved_amount(self, saved: Any) -> int | None:
        """Resolve a saved role value; ambiguous or missing -> inline rebind message, never a guess."""
        if isinstance(saved, int) and not isinstance(saved, bool):
            matches = [e[0] for e in self._amount_entries if e[0] == saved]
        else:
            wanted = normalize(str(saved))
            matches = [e[0] for e in self._amount_entries if wanted and normalize(e[2]) == wanted]
        if len(matches) == 1:
            return matches[0]
        self.amount_rebind = str(saved)
        return None

    def use_suggestion(self) -> None:
        """Explicitly adopt the suggested amount column (the only way a suggestion becomes part of the plan)."""
        if self.amount_suggestion is None:
            return
        index = self.cmb_amount.findData(self.amount_suggestion)
        if index >= 0:
            self.cmb_amount.setCurrentIndex(index)

    def _on_amount_selected(self, _index: int) -> None:
        if self._building_amount:
            return
        # Any explicit operator choice replaces suggestions, saved-name placeholders and multi-column set roles.
        self.amount_suggested = False
        self.amount_suggestion = None
        self.amount_rebind = None
        self._saved_amount = None
        self._saved_amount_multi = []
        self._suggest_blocked = self.selected_amount_index() is None
        self._update_amount_note()

    def _update_amount_note(self) -> None:
        lang = getattr(self, "lang", "tr")
        if self.amount_rebind is not None:
            text, warn = t("amount_rebind_needed", lang, name=self.amount_rebind), True
        elif self._saved_amount_multi:
            text, warn = t("amount_multi_from_set", lang, count=len(self._saved_amount_multi),
                           names=", ".join(str(v) for v in self._saved_amount_multi)), False
        elif self.selected_amount_index() is None:
            text, warn = t("amount_role_absent", lang), False
        else:
            text, warn = "", False
        self.lbl_amount_note.setText(text)
        self.lbl_amount_note.setObjectName("WarnLabel" if warn else "")
        self.lbl_amount_note.style().unpolish(self.lbl_amount_note)
        self.lbl_amount_note.style().polish(self.lbl_amount_note)
        self.lbl_amount_note.setVisible(bool(text))
        suggestion = self.amount_suggestion if self.selected_amount_index() is None else None
        label = next((entry[1] for entry in self._amount_entries if entry[0] == suggestion), None)
        self.suggestion_row.setVisible(suggestion is not None and label is not None)
        if label is not None and suggestion is not None:
            self.lbl_amount_suggestion.setText(t("amount_suggestion", lang, column=label))
            self.btn_use_amount.setText(t("amount_use", lang))

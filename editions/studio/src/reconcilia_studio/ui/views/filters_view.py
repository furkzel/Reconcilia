"""View 3: M14 Filter DSL Expressions, Constants & Period/Policy Settings."""
from __future__ import annotations

import datetime as dt
from typing import Any

from PySide6.QtWidgets import (
    QComboBox,
    QFormLayout,
    QGroupBox,
    QLabel,
    QLineEdit,
    QVBoxLayout,
    QWidget,
)

from ...i18n import t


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
        self.ed_amount = QLineEdit()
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

        form.addRow(self.lbl_fcol, self.ed_filter_col)
        form.addRow(self.lbl_fexpr, self.ed_filter_expr)
        form.addRow(self.lbl_period, self.ed_period)
        form.addRow(self.lbl_val, self.ed_valuation)
        form.addRow(self.lbl_hor, self.ed_horizon)
        form.addRow(self.lbl_kind, self.cmb_kind)
        form.addRow(self.lbl_sem, self.cmb_sem)
        form.addRow(self.lbl_tol, self.ed_tol)
        form.addRow(self.lbl_amount, self.ed_amount)
        form.addRow(self.lbl_currency, self.cmb_currency)
        form.addRow(self.lbl_extra_filters)

        root.addWidget(self.grp_filters)
        root.addStretch(1)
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
            "amount_column": self.ed_amount.text().strip(),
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
        amounts = (profile.get("control_roles") or {}).get("amount_cols") or []
        amount = amounts[0] if len(amounts) == 1 and isinstance(amounts[0], str) else ""
        self.ed_amount.setText(amount)
        currency = (profile.get("currency_policy") or {}).get("default_currency") or "TRY"
        if self.cmb_currency.findText(currency) < 0:
            self.cmb_currency.addItem(currency)
        self.cmb_currency.setCurrentText(currency)

    def _display_additional_filters(self) -> None:
        count = len(self._additional_filters)
        self.lbl_extra_filters.setText(t("set_more_filters", self.lang, count=count))
        self.lbl_extra_filters.setVisible(bool(count))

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
        self.cmb_kind.addItems(["paid_incremental", "paid_cumulative", "case_reserve_snapshot", "incurred_cumulative", "premium_written", "exposure_snapshot"])
        self.cmb_sem = QComboBox()
        self.cmb_sem.addItems(["incremental", "full_snapshot", "delta_adjustment"])
        self.ed_tol = QLineEdit("0.01")

        self.lbl_fcol = QLabel("Filter Column:")
        self.lbl_fexpr = QLabel("M14 Expression (e.g. AXA, >1000, BOS):")
        self.lbl_period = QLabel()
        self.lbl_val = QLabel()
        self.lbl_hor = QLabel()
        self.lbl_kind = QLabel()
        self.lbl_sem = QLabel()
        self.lbl_tol = QLabel()

        form.addRow(self.lbl_fcol, self.ed_filter_col)
        form.addRow(self.lbl_fexpr, self.ed_filter_expr)
        form.addRow(self.lbl_period, self.ed_period)
        form.addRow(self.lbl_val, self.ed_valuation)
        form.addRow(self.lbl_hor, self.ed_horizon)
        form.addRow(self.lbl_kind, self.cmb_kind)
        form.addRow(self.lbl_sem, self.cmb_sem)
        form.addRow(self.lbl_tol, self.ed_tol)

        root.addWidget(self.grp_filters)
        root.addStretch(1)
        self.retranslate_ui("tr")

    def retranslate_ui(self, lang: str) -> None:
        self.grp_filters.setTitle(t("nav_filters", lang).replace("&", "&&"))
        self.lbl_period.setText(t("lbl_accounting_period", lang))
        self.lbl_val.setText(t("lbl_valuation_date", lang))
        self.lbl_hor.setText(t("lbl_horizon_date", lang))
        self.lbl_kind.setText(t("lbl_dataset_kind", lang))
        self.lbl_sem.setText(t("lbl_load_semantics", lang))
        self.lbl_tol.setText(t("lbl_tolerance", lang))

    def collect_settings(self) -> dict[str, Any]:
        filters = []
        if self.ed_filter_col.text().strip() and self.ed_filter_expr.text().strip():
            filters.append({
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
                "dataset_kind": self.cmb_kind.currentText(),
                "load_semantics": self.cmb_sem.currentText(),
            },
            "tolerance": self.ed_tol.text().strip() or "0.01",
        }

    def apply_profile(self, profile: dict[str, Any]) -> None:
        filters = profile.get("filters") or []
        if filters and isinstance(filters[0], dict):
            self.ed_filter_col.setText(str(filters[0].get("column_name_or_index", "")))
            self.ed_filter_expr.setText(str(filters[0].get("expression", "")))
        else:
            self.ed_filter_col.clear()
            self.ed_filter_expr.clear()
        for item in profile.get("constants") or []:
            if isinstance(item, dict) and item.get("target_header") == "__K7_TOLERANS__":
                self.ed_tol.setText(str(item.get("value", "0.01")))
                break

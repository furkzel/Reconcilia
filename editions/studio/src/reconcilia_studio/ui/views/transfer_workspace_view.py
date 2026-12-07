"""Transfer Workspace: 4-step unified flow wrapping Sources, Mapping+Filters, Preflight, and Financial Receipt."""
from __future__ import annotations

import json
from decimal import Decimal
from pathlib import Path
from typing import Any

from PySide6.QtWidgets import (
    QFileDialog,
    QFrame,
    QGridLayout,
    QHBoxLayout,
    QLabel,
    QMessageBox,
    QPlainTextEdit,
    QPushButton,
    QStackedWidget,
    QVBoxLayout,
    QWidget,
)

from ...i18n import t
from .filters_view import FiltersView
from .mapping_view import MappingView
from .preflight_view import PreflightView
from .sources_view import SourcesView
from .transfer_view import TransferView


class TransferWorkspaceView(QWidget):
    """Unified 4-step Transfer Workspace keeping sub-view widgets accessible."""

    def __init__(
        self,
        sources_view: SourcesView,
        mapping_view: MappingView,
        filters_view: FiltersView,
        preflight_view: PreflightView,
        transfer_view: TransferView,
        on_undo: Any,
        parent: QWidget | None = None,
    ) -> None:
        super().__init__(parent)
        self.lang = "tr"
        self.sources_view = sources_view
        self.mapping_view = mapping_view
        self.filters_view = filters_view
        self.preflight_view = preflight_view
        self.transfer_view = transfer_view
        self._last_receipt: dict[str, Any] = {}
        self._last_preflight: dict[str, Any] | None = None

        root = QVBoxLayout(self)
        root.setSpacing(10)

        # 4-Step Segmented Stepper
        step_bar = QHBoxLayout()
        step_bar.setSpacing(6)
        self.step_buttons: list[QPushButton] = []
        for idx in range(4):
            btn = QPushButton()
            btn.setCheckable(True)
            btn.setObjectName("StepButton")
            btn.clicked.connect(lambda _=False, i=idx: self.set_step(i))
            self.step_buttons.append(btn)
            step_bar.addWidget(btn, 1)
        root.addLayout(step_bar)

        self.step_stack = QStackedWidget()

        # Step 1: Sources & Inspection
        self.step_stack.addWidget(sources_view)

        # Step 2: Mapping (Primary) + Contextual Collapsible Filters/Policy Drawer
        step2 = QWidget()
        s2_lay = QVBoxLayout(step2)
        s2_lay.setContentsMargins(0, 0, 0, 0)
        drawer_hdr = QHBoxLayout()
        self.btn_toggle_filters = QPushButton()
        self.btn_toggle_filters.setCheckable(True)
        self.btn_toggle_filters.setChecked(False)
        self.lbl_filters_hint = QLabel()
        self.lbl_filters_hint.setObjectName("MutedLabel")
        drawer_hdr.addWidget(self.btn_toggle_filters)
        drawer_hdr.addWidget(self.lbl_filters_hint, 1)
        s2_lay.addWidget(mapping_view, 3)
        s2_lay.addLayout(drawer_hdr)
        s2_lay.addWidget(filters_view, 2)
        self.btn_toggle_filters.toggled.connect(filters_view.setVisible)
        filters_view.hide()
        self.step_stack.addWidget(step2)

        # Step 3: Validation & Reconciliation (K01-K30 Scorecard + Status Badges)
        step3 = QWidget()
        s3_lay = QVBoxLayout(step3)
        s3_lay.setContentsMargins(0, 0, 0, 0)
        badges = QHBoxLayout()
        self.lbl_badge_pass = QLabel("PASS: —")
        self.lbl_badge_pass.setObjectName("BadgePass")
        self.lbl_badge_warn = QLabel("WARN: —")
        self.lbl_badge_warn.setObjectName("BadgeWarn")
        self.lbl_badge_block = QLabel("BLOCK: —")
        self.lbl_badge_block.setObjectName("BadgeBlock")
        self.lbl_badge_na = QLabel("NA: —")
        self.lbl_badge_na.setObjectName("BadgeNa")
        badges.addWidget(self.lbl_badge_pass)
        badges.addWidget(self.lbl_badge_warn)
        badges.addWidget(self.lbl_badge_block)
        badges.addWidget(self.lbl_badge_na)
        badges.addStretch(1)
        s3_lay.addLayout(badges)
        s3_lay.addWidget(preflight_view, 1)
        self.step_stack.addWidget(step3)

        # Step 4: Commit & Human-Readable Financial Receipt + Collapsible Raw Manifest JSON
        step4 = QWidget()
        s4_lay = QVBoxLayout(step4)
        s4_lay.setContentsMargins(0, 0, 0, 0)
        s4_lay.addWidget(transfer_view)

        self.card_receipt = QFrame()
        self.card_receipt.setObjectName("CardFrame")
        r_grid = QGridLayout(self.card_receipt)
        self.lbl_rcpt_title = QLabel()
        self.lbl_rcpt_title.setObjectName("SectionHeader")
        self.lbl_rcpt_rows = QLabel("Rows: —")
        self.lbl_rcpt_src_sum = QLabel("Source Totals: —")
        self.lbl_rcpt_tgt_sum = QLabel("Target Delta: —")
        self.lbl_rcpt_rec = QLabel("Reconciliation: —")
        self.lbl_rcpt_difference = QLabel()
        for label in (
            self.lbl_rcpt_rows, self.lbl_rcpt_src_sum, self.lbl_rcpt_tgt_sum, self.lbl_rcpt_rec, self.lbl_rcpt_difference,
        ):
            label.setWordWrap(True)
        self.btn_export_receipt = QPushButton()
        self.btn_undo = QPushButton()
        self.btn_undo.setObjectName("DangerButton")
        self.btn_toggle_raw = QPushButton()
        self.btn_toggle_raw.setCheckable(True)
        r_grid.addWidget(self.lbl_rcpt_title, 0, 0, 1, 2)
        r_grid.addWidget(self.lbl_rcpt_rows, 1, 0)
        r_grid.addWidget(self.lbl_rcpt_rec, 1, 1)
        r_grid.addWidget(self.lbl_rcpt_src_sum, 2, 0)
        r_grid.addWidget(self.lbl_rcpt_tgt_sum, 2, 1)
        r_grid.addWidget(self.lbl_rcpt_difference, 3, 0, 1, 2)
        btn_bar = QHBoxLayout()
        btn_bar.addWidget(self.btn_undo)
        btn_bar.addWidget(self.btn_export_receipt)
        btn_bar.addWidget(self.btn_toggle_raw)
        btn_bar.addStretch(1)
        r_grid.addLayout(btn_bar, 4, 0, 1, 2)
        s4_lay.addWidget(self.card_receipt)

        self.txt_raw_manifest = QPlainTextEdit()
        self.txt_raw_manifest.setReadOnly(True)
        self.txt_raw_manifest.setVisible(False)
        self.txt_raw_manifest.setMaximumHeight(160)
        s4_lay.addWidget(self.txt_raw_manifest)
        self.btn_toggle_raw.toggled.connect(self.txt_raw_manifest.setVisible)
        self.btn_export_receipt.clicked.connect(self._export_receipt_json)
        self.btn_undo.clicked.connect(lambda: on_undo(self.receipt_transaction.get("transaction_id")))
        s4_lay.addStretch(1)
        self.step_stack.addWidget(step4)

        root.addWidget(self.step_stack, 1)
        self.set_step(0)
        self.retranslate_ui("tr")

    def set_step(self, index: int) -> None:
        idx = max(0, min(3, index))
        self.step_stack.setCurrentIndex(idx)
        for i, b in enumerate(self.step_buttons):
            b.setChecked(i == idx)

    def update_preflight_badges(self, pre_result: dict[str, Any] | None) -> None:
        self._last_preflight = pre_result
        counts = (pre_result or {}).get("evaluation", {}).get("summary", {}).get("counts_by_status", {})
        blocked = (counts.get("BLOCK", 0) + counts.get("ERROR", 0)) if counts else "—"
        for label, glyph, key, count in (
            (self.lbl_badge_pass, "✓", "status_pass", counts.get("PASS", "—")),
            (self.lbl_badge_warn, "!", "status_warn", counts.get("WARN", "—")),
            (self.lbl_badge_block, "✕", "status_blocked", blocked),
            (self.lbl_badge_na, "○", "not_applicable", counts.get("NOT_APPLICABLE", "—")),
        ):
            label.setText(f"{glyph} {t(key, self.lang)} · {count}")

    @property
    def receipt_transaction(self) -> dict[str, Any]:
        return self._last_receipt.get("transaction") or {}

    def update_receipt(self, res: dict[str, Any]) -> None:
        self._last_receipt = dict(res)
        self._render_receipt()

    def _receipt_report(self) -> dict[str, Any]:
        tx = self.receipt_transaction
        controls = {
            item["control_id"]: item for item in self._last_receipt.get("post_controls", {}).get("results", [])
        }
        result = controls.get("K07", {})
        metrics = result.get("metrics", {})
        recon = self._last_receipt.get("reconciliation") or {}
        persisted = tx.get("reconciliation") or {}
        before = persisted.get("pre_totals", {})
        after = persisted.get("post_totals", {})
        target_deltas = {
            column: str(Decimal(post) - Decimal(before.get(column, "0")))
            for column, post in after.items()
        }
        currency_policy = tx.get("plan", {}).get("currency_policy", {})
        currency_role = tx.get("plan", {}).get("control_roles", {}).get("currency_col")
        observed_currencies = controls.get("K18", {}).get("metrics", {}).get("currencies", [])
        currency = observed_currencies[0] if len(observed_currencies) == 1 else None
        if not currency_role:
            currency = currency_policy.get("default_currency")
        has_comparable_amounts = tx.get("state") == "COMMITTED_VERIFIED" and len(observed_currencies) <= 1
        return {
            "contract_version": tx.get("contract_version"),
            "transaction_id": tx.get("transaction_id"),
            "outcome": tx.get("state"),
            "written_rows": tx.get("written_rows"),
            "updated_at_utc": tx.get("updated_at_utc"),
            "reconciliation_control": {
                "control_id": "K07", "status": result.get("status"), "evidence_hash": result.get("evidence_hash"),
            },
            "post_commit_controls": {
                cid: {"status": item.get("status"), "evidence_hash": item.get("evidence_hash")}
                for cid, item in controls.items()
            },
            "currency": currency,
            "currencies_observed": observed_currencies,
            "source_totals": (recon.get("source_totals") or metrics.get("source_sums", {})) if has_comparable_amounts else {},
            "target_deltas": (recon.get("target_deltas") or target_deltas) if has_comparable_amounts else {},
            "max_abs_diff": recon.get("max_abs_diff", metrics.get("max_abs_diff")) if has_comparable_amounts else None,
        }

    def _render_receipt(self) -> None:
        report = self._receipt_report()
        state = report["outcome"]
        self.card_receipt.setVisible(bool(state))
        self.btn_undo.setVisible(state == "COMMITTED_VERIFIED")
        status = {
            "COMMITTED_VERIFIED": "verified",
            "ROLLED_BACK_VERIFIED": "rolled_back",
            "UNCERTAIN_REQUIRES_RECOVERY": "recovery_needed",
        }.get(state, "status_blocked")
        self.lbl_rcpt_rows.setText(t("written_rows", self.lang, count=report["written_rows"] or 0))
        self.lbl_rcpt_rec.setText(t(status, self.lang))
        self.lbl_rcpt_rec.setToolTip(f"{state or ''} · {report['transaction_id'] or ''}")
        currency = report["currency"] or ""
        for widget, field, label in (
            (self.lbl_rcpt_src_sum, "source_totals", "source_totals"),
            (self.lbl_rcpt_tgt_sum, "target_deltas", "target_deltas"),
        ):
            mappings = self.receipt_transaction.get("plan", {}).get("column_mappings", [])
            names = {
                str(mapping["source_col_index"] if field == "source_totals" else mapping["target_col_index"]):
                mapping["source_header_normalized"] if field == "source_totals" else mapping["target_header_normalized"]
                for mapping in mappings
            }
            amounts = []
            for column, amount in report[field].items():
                name = names.get(column) or t("amount_column", self.lang, column=column)
                amounts.append(f"{name}: {self._format_amount(amount, currency)} {currency}".strip())
            widget.setText(f'{t(label, self.lang)}: {", ".join(amounts)}' if amounts else "")
            widget.setVisible(bool(amounts))
        diff = report["max_abs_diff"]
        if diff is not None:
            evidence = f'{t("max_difference", self.lang)}: {self._format_amount(diff, currency)} {currency}'.strip()
        elif len(report["currencies_observed"]) > 1:
            evidence = t("mixed_currency_unavailable", self.lang)
        else:
            evidence = t("receipt_unavailable", self.lang)
        self.lbl_rcpt_difference.setText(evidence)
        self.txt_raw_manifest.setPlainText(json.dumps(report, ensure_ascii=False, indent=2, default=str))

    def _format_amount(self, amount: Any, currency: str) -> str:
        decimal = format(Decimal(str(amount)), "f")
        policy = self.receipt_transaction.get("plan", {}).get("currency_policy", {})
        scales = policy.get("minor_unit_scale")
        minor_scale = scales.get(currency, 0) if isinstance(scales, dict) else 0
        whole, _, fraction = decimal.partition(".")
        if isinstance(minor_scale, int) and len(fraction) < minor_scale <= 9:
            decimal = f"{whole}.{fraction.ljust(minor_scale, '0')}"
        return decimal if self.lang == "en" else decimal.replace(".", ",")

    def _export_receipt_json(self) -> None:
        if not self._last_receipt:
            return
        path, _ = QFileDialog.getSaveFileName(self, t("btn_export_json", self.lang), "reconcilia_receipt.json", "JSON (*.json)")
        if path:
            try:
                Path(path).write_text(self.txt_raw_manifest.toPlainText(), encoding="utf-8")
            except OSError as exc:
                QMessageBox.warning(self, t("receipt_title", self.lang), f'{t("operation_failed", self.lang)}\n{exc}')

    def retranslate_ui(self, lang: str) -> None:
        self.lang = lang
        for button, key in zip(self.step_buttons, ("nav_sources", "step_mapping", "step_preflight", "step_receipt")):
            button.setText(t(key, lang).replace("&", "&&"))
        self.btn_toggle_filters.setText(t("btn_filters_drawer", lang).replace("&", "&&"))
        self.lbl_rcpt_title.setText(t("receipt_title", lang))
        self.btn_export_receipt.setText(t("btn_export_json", lang))
        self.btn_toggle_raw.setText(t("receipt_details", lang))
        self.btn_undo.setText(t("btn_rollback", lang))
        self.update_preflight_badges(self._last_preflight)
        self._render_receipt()

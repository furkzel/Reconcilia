"""Transfer Workspace: 4-step unified flow wrapping Sources, Mapping+Filters, Preflight, and Financial Receipt."""
from __future__ import annotations

import json
from pathlib import Path
from typing import Any

from PySide6.QtWidgets import (
    QFileDialog,
    QFrame,
    QGridLayout,
    QHBoxLayout,
    QLabel,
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
        self.btn_toggle_filters.setChecked(True)
        self.lbl_filters_hint = QLabel()
        self.lbl_filters_hint.setObjectName("MutedLabel")
        drawer_hdr.addWidget(self.btn_toggle_filters)
        drawer_hdr.addWidget(self.lbl_filters_hint, 1)
        s2_lay.addWidget(mapping_view, 3)
        s2_lay.addLayout(drawer_hdr)
        s2_lay.addWidget(filters_view, 2)
        self.btn_toggle_filters.toggled.connect(filters_view.setVisible)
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
        s4_lay.addWidget(transfer_view, 2)

        self.card_receipt = QFrame()
        self.card_receipt.setObjectName("CardFrame")
        r_grid = QGridLayout(self.card_receipt)
        self.lbl_rcpt_title = QLabel()
        self.lbl_rcpt_title.setObjectName("SectionHeader")
        self.lbl_rcpt_rows = QLabel("Rows: —")
        self.lbl_rcpt_src_sum = QLabel("Source Totals: —")
        self.lbl_rcpt_tgt_sum = QLabel("Target Delta: —")
        self.lbl_rcpt_rec = QLabel("Reconciliation: —")
        self.btn_export_receipt = QPushButton()
        self.btn_toggle_raw = QPushButton()
        self.btn_toggle_raw.setCheckable(True)
        r_grid.addWidget(self.lbl_rcpt_title, 0, 0, 1, 2)
        r_grid.addWidget(self.lbl_rcpt_rows, 1, 0)
        r_grid.addWidget(self.lbl_rcpt_rec, 1, 1)
        r_grid.addWidget(self.lbl_rcpt_src_sum, 2, 0)
        r_grid.addWidget(self.lbl_rcpt_tgt_sum, 2, 1)
        btn_bar = QHBoxLayout()
        btn_bar.addWidget(self.btn_export_receipt)
        btn_bar.addWidget(self.btn_toggle_raw)
        btn_bar.addStretch(1)
        r_grid.addLayout(btn_bar, 3, 0, 1, 2)
        s4_lay.addWidget(self.card_receipt)

        self.txt_raw_manifest = QPlainTextEdit()
        self.txt_raw_manifest.setReadOnly(True)
        self.txt_raw_manifest.setVisible(False)
        self.txt_raw_manifest.setMaximumHeight(160)
        s4_lay.addWidget(self.txt_raw_manifest)
        self.btn_toggle_raw.toggled.connect(self.txt_raw_manifest.setVisible)
        self.btn_export_receipt.clicked.connect(self._export_receipt_json)
        self.step_stack.addWidget(step4)

        root.addWidget(self.step_stack, 1)
        self.set_step(0)
        self.retranslate_ui("tr")

    def set_step(self, index: int) -> None:
        idx = max(0, min(3, index))
        self.step_stack.setCurrentIndex(idx)
        for i, b in enumerate(self.step_buttons):
            b.setChecked(i == idx)

    def update_preflight_badges(self, pre_result: dict[str, Any]) -> None:
        counts = {"PASS": 0, "WARN": 0, "BLOCK": 0, "NOT_APPLICABLE": 0}
        for r in pre_result.get("evaluation", {}).get("results", []):
            st = str(r.get("status", ""))
            if st in counts:
                counts[st] += 1
        self.lbl_badge_pass.setText(f"PASS: {counts['PASS']}")
        self.lbl_badge_warn.setText(f"WARN: {counts['WARN']}")
        self.lbl_badge_block.setText(f"BLOCK: {counts['BLOCK']}")
        self.lbl_badge_na.setText(f"NA: {counts['NOT_APPLICABLE']}")

    def update_receipt(self, res: dict[str, Any]) -> None:
        self._last_receipt = dict(res)
        tx = res.get("transaction") or {}
        rec = res.get("reconciliation") or {}
        src_totals = res.get("source_amount_totals") or rec.get("source_totals") or {}
        tgt_deltas = res.get("target_amount_deltas") or rec.get("target_deltas") or {}
        self.lbl_rcpt_rows.setText(f"Tx={tx.get('transaction_id', '—')[:12]} · Written={tx.get('written_rows', 0)}")
        self.lbl_rcpt_rec.setText(f"State={tx.get('state', '—')} | Recon={rec.get('status', 'OK')}")
        self.lbl_rcpt_src_sum.setText(f"Source Totals: {json.dumps(src_totals, ensure_ascii=False)}")
        self.lbl_rcpt_tgt_sum.setText(f"Target Delta: {json.dumps(tgt_deltas, ensure_ascii=False)}")
        self.txt_raw_manifest.setPlainText(json.dumps(res, ensure_ascii=False, indent=2, default=str))

    def _export_receipt_json(self) -> None:
        if not self._last_receipt:
            return
        path, _ = QFileDialog.getSaveFileName(self, "Export Financial Receipt", "reconcilia_receipt.json", "JSON (*.json)")
        if path:
            Path(path).write_text(json.dumps(self._last_receipt, ensure_ascii=False, indent=2, default=str), encoding="utf-8")

    def retranslate_ui(self, lang: str) -> None:
        self.lang = "en" if str(lang).lower().startswith("en") else "tr"
        is_tr = self.lang == "tr"
        labels = (
            ("1. Kaynaklar", "2. Eşleştirme && Kurallar", "3. Ön Kontrol (K01–K30)", "4. Aktarım && Makbuz")
            if is_tr
            else ("1. Sources", "2. Mapping && Rules", "3. Preflight (K01–K30)", "4. Transfer && Receipt")
        )
        for b, text in zip(self.step_buttons, labels):
            b.setText(text)
        self.btn_toggle_filters.setText(t("btn_filters_drawer", lang).replace("&", "&&"))
        self.lbl_filters_hint.setText(
            "M14 filtre ifadeleri, dönem semantiği ve K7 mutabakat toleransı"
            if is_tr
            else "M14 filter expressions, period semantics, and K7 reconciliation tolerance"
        )
        self.lbl_rcpt_title.setText("Finansal Aktarım Makbuzu" if is_tr else "Financial Transfer Receipt")
        self.btn_export_receipt.setText(t("btn_export_json", lang))
        self.btn_toggle_raw.setText("Ham Manifest / JSON" if is_tr else "Raw Manifest / JSON")

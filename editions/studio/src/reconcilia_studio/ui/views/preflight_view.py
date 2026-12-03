"""View 4: K01-K30 Preflight Controls Scorecard & Evidence Viewer."""
from __future__ import annotations

from typing import Any

from PySide6.QtWidgets import QHBoxLayout, QLabel, QPushButton, QTableView, QVBoxLayout, QWidget

from ...core.controls import CONTROL_CATALOG_NAMES
from ...i18n import t
from ..models import MatrixTableModel


class PreflightView(QWidget):
    def __init__(self, state: dict[str, Any], on_run_preflight: Any, parent: QWidget | None = None) -> None:
        super().__init__(parent)
        self.state = state
        self.lang = "tr"
        self.model = MatrixTableModel()

        root = QVBoxLayout(self)
        top = QHBoxLayout()
        self.btn_preflight = QPushButton()
        self.lbl_summary = QLabel("-")
        top.addWidget(self.btn_preflight)
        top.addWidget(self.lbl_summary, 1)
        root.addLayout(top)

        self.tbl_controls = QTableView()
        self.tbl_controls.setModel(self.model)
        self.tbl_controls.horizontalHeader().setStretchLastSection(True)
        root.addWidget(self.tbl_controls, 1)

        self.btn_preflight.clicked.connect(on_run_preflight)
        self.retranslate_ui("tr")

    def retranslate_ui(self, lang: str) -> None:
        self.lang = lang
        self.btn_preflight.setText(t("btn_preflight", lang))

    def apply_preflight(self, pre_result: dict[str, Any]) -> None:
        ev = pre_result["evaluation"]
        summary = ev["summary"]
        self.lbl_summary.setText(
            f"State={pre_result['transaction']['state']} | Eligibility={summary['release_eligibility']} | "
            f"Quality={summary['quality_score_measured']} | Coverage={summary['weighted_coverage_pct']}% | "
            f"Rows={pre_result['filtered_row_count']}"
        )
        headers = ["ID", "Control", "Status", "Findings", "Details / NA Reason", "Evidence SHA-256"]
        rows = []
        idx = 0 if self.lang == "tr" else 1
        for r in ev["results"]:
            cid = r["control_id"]
            cname = CONTROL_CATALOG_NAMES.get(cid, (cid, cid))[idx]
            detail = r["na_justification"] or "; ".join(f"{f['code']}: {f['message']}" for f in r["findings"][:2])
            rows.append([cid, cname, r["status"], len(r["findings"]), detail, r["evidence_hash"][:16]])
        self.model.set_data(headers, rows)
        self.tbl_controls.resizeColumnsToContents()

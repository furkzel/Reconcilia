"""View 4: K01-K30 Preflight Controls Scorecard & Evidence Viewer."""
from __future__ import annotations

from decimal import Decimal
from typing import Any

from PySide6.QtWidgets import QAbstractItemView, QHBoxLayout, QLabel, QPushButton, QTableView, QVBoxLayout, QWidget

from ...core.controls import CONTROL_CATALOG_NAMES
from ...i18n import t
from ..models import MatrixTableModel
from .diagnostic_banner import DiagnosticBanner


FRENCH_CONTROL_NAMES = (
    "Classeur et correspondances", "Détection des transferts en double", "Dernière ligne et séparation du pied",
    "Complétude des colonnes obligatoires", "Types et compatibilité des constantes", "Conservation des codes longs",
    "Rapprochement des lignes et montants", "Chronologie de survenance et déclaration", "Unicité de la clé composite",
    "Bornes de période et d’horizon", "Plausibilité actuarielle (Z/Benford)", "Dérive du schéma et des ventilations",
    "Rapprochement stratifié", "Provenance de la source et du plan", "Alignement des enregistrements",
    "Préparation de la transaction et manifeste", "Objets OOXML et sécurité", "Cohérence des devises ISO 4217",
    "Intégrité de la lecture décimale exacte", "Intégrité référentielle", "Sécurité des formules et des liens",
    "Chargement incrémentiel ou photographie", "Chronologie actuarielle étendue", "Vérification SHA-256 par ligne",
    "Couverture de l’horizon d’observation", "Verrou et classe de stockage", "Capacité et limite de lignes",
    "Bornes de la politique", "Intégrité de l’audit et de la récupération", "Persistance de l’écriture",
)

CONTROL_STATUS_KEYS = {
    "PASS": "status_pass", "WARN": "status_warn", "BLOCK": "status_blocked",
    "ERROR": "error", "NOT_APPLICABLE": "not_applicable", "NOT_RUN": "not_run",
}

PREFLIGHT_STATE_KEYS = {
    "PREFLIGHT_PASSED": "preflight_passed",
    "PREFLIGHT_WARN": "preflight_warn",
    "PREFLIGHT_BLOCKED": "preflight_blocked",
}


class PreflightView(QWidget):
    def __init__(self, state: dict[str, Any], on_run_preflight: Any, parent: QWidget | None = None) -> None:
        super().__init__(parent)
        self.state = state
        self.lang = "tr"
        self.model = MatrixTableModel()
        self._result: dict[str, Any] | None = None

        root = QVBoxLayout(self)
        top = QHBoxLayout()
        self.btn_preflight = QPushButton()
        self.btn_preflight.setObjectName("PrimaryButton")
        self.lbl_summary = QLabel("-")
        self.lbl_summary.setWordWrap(True)
        top.addWidget(self.btn_preflight)
        top.addWidget(self.lbl_summary, 1)
        root.addLayout(top)
        self.lbl_reconciliation = QLabel()
        self.lbl_reconciliation.setWordWrap(True)
        root.addWidget(self.lbl_reconciliation)

        self.diagnostic_banner = DiagnosticBanner(self.lang)
        root.addWidget(self.diagnostic_banner)

        self.tbl_controls = QTableView()
        self.tbl_controls.setModel(self.model)
        self.tbl_controls.setAlternatingRowColors(True)
        self.tbl_controls.setSelectionBehavior(QAbstractItemView.SelectionBehavior.SelectRows)
        self.tbl_controls.horizontalHeader().setStretchLastSection(True)
        root.addWidget(self.tbl_controls, 1)

        self.btn_preflight.clicked.connect(on_run_preflight)
        self.retranslate_ui("tr")

    def retranslate_ui(self, lang: str) -> None:
        self.lang = lang
        self.btn_preflight.setText(t("btn_preflight", lang))
        self.diagnostic_banner.retranslate_ui(lang)
        if self._result is None:
            self.clear_preflight()
        else:
            self.apply_preflight(self._result)

    def set_diagnostics(self, findings: list[dict[str, Any]] | None) -> None:
        self.diagnostic_banner.set_findings(findings)

    def clear_preflight(self) -> None:
        self._result = None
        self.lbl_summary.setText(t("preflight_required", self.lang))
        self.lbl_summary.setToolTip("")
        self.lbl_reconciliation.clear()
        self.lbl_reconciliation.hide()
        self.diagnostic_banner.clear()
        self.model.set_data([], [])

    def apply_preflight(self, pre_result: dict[str, Any]) -> None:
        self._result = pre_result
        self.diagnostic_banner.set_findings(pre_result.get("diagnostics") or [])
        ev = pre_result["evaluation"]
        summary = ev["summary"]
        state = pre_result["transaction"]["state"]
        state_key = PREFLIGHT_STATE_KEYS.get(state, "status_blocked")
        self.lbl_summary.setText(t(
            "preflight_summary", self.lang, state=t(state_key, self.lang), rows=pre_result["filtered_row_count"],
            coverage=summary["weighted_coverage_pct"],
        ))
        self.lbl_summary.setToolTip(f"{state} · {summary['release_eligibility']}")
        headers = ["ID", *(t(key, self.lang) for key in ("control", "status", "findings", "control_details", "evidence"))]
        rows = []
        idx = 0 if self.lang == "tr" else 1
        currencies = next((
            result["metrics"].get("currencies", []) for result in ev["results"] if result["control_id"] == "K18"
        ), [])
        default_currency = pre_result["transaction"]["plan"]["currency_policy"].get("default_currency") or ""
        for r in ev["results"]:
            cid = r["control_id"]
            cname = FRENCH_CONTROL_NAMES[int(cid[1:]) - 1] if self.lang == "fr" else CONTROL_CATALOG_NAMES.get(cid, (cid, cid))[idx]
            detail = r["na_justification"] or "; ".join(f"{f['code']}: {f['message']}" for f in r["findings"][:2])
            status = t(CONTROL_STATUS_KEYS[r["status"]], self.lang)
            rows.append([cid, cname, status, len(r["findings"]), detail, r["evidence_hash"]])
            if cid == "K07":
                sums = r["metrics"].get("source_sums", {})
                pre = pre_result.get("target_pre_sums", {})
                if len(currencies) > 1:
                    self.lbl_reconciliation.setText(t("mixed_currency_unavailable", self.lang))
                elif sums:
                    currency = currencies[0] if currencies else default_currency
                    self.lbl_reconciliation.setText(t(
                        "recon_preview", self.lang,
                        totals=self._summarize_amounts(sums, currency), target=self._summarize_amounts(pre, currency),
                    ))
                else:
                    self.lbl_reconciliation.setText(t("receipt_unavailable", self.lang))
                self.lbl_reconciliation.show()
        self.model.set_data(headers, rows)
        self.tbl_controls.resizeColumnsToContents()
        self.tbl_controls.setColumnWidth(2, max(112, self.tbl_controls.columnWidth(2)))
        self.tbl_controls.setColumnWidth(4, min(300, self.tbl_controls.columnWidth(4)))

    def _summarize_amounts(self, values: dict[str, str], currency: str) -> str:
        amounts = []
        for column, value in values.items():
            amount = format(Decimal(value), "f")
            if self.lang != "en":
                amount = amount.replace(".", ",")
            amounts.append(f'{t("amount_column", self.lang, column=column)} {amount} {currency}'.strip())
        return ", ".join(amounts) or "—"

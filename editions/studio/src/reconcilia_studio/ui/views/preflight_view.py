"""Step 3: one explicit preflight, issue-first K01-K30 results, and an explicit warning review."""
from __future__ import annotations

from decimal import Decimal
from typing import Any

from PySide6.QtCore import Signal
from PySide6.QtWidgets import (
    QAbstractItemView,
    QCheckBox,
    QFrame,
    QGridLayout,
    QHBoxLayout,
    QLabel,
    QLineEdit,
    QPushButton,
    QTableView,
    QVBoxLayout,
    QWidget,
)

from ...core.controls import CONTROL_CATALOG_NAMES, OVERRIDE_ELIGIBLE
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
_STATUS_ORDER = {"BLOCK": 0, "ERROR": 1, "WARN": 2, "NOT_RUN": 3, "PASS": 4, "NOT_APPLICABLE": 5}

PREFLIGHT_STATE_KEYS = {
    "PREFLIGHT_PASSED": "op_state_ready_to_transfer",
    "PREFLIGHT_WARN": "op_state_review_needed",
    "PREFLIGHT_BLOCKED": "op_state_needs_correction",
}


def control_name(cid: str, lang: str) -> str:
    if lang == "fr":
        return FRENCH_CONTROL_NAMES[int(cid[1:]) - 1]
    return CONTROL_CATALOG_NAMES.get(cid, (cid, cid))[0 if lang == "tr" else 1]


class PreflightView(QWidget):
    acknowledgements_changed = Signal()

    def __init__(self, state: dict[str, Any], on_run_preflight: Any, parent: QWidget | None = None) -> None:
        super().__init__(parent)
        self.state = state
        self.lang = "tr"
        self.model = MatrixTableModel()
        self._result: dict[str, Any] | None = None
        self._stale = False
        self._ack_rows: dict[str, tuple[QCheckBox, QLineEdit]] = {}

        root = QVBoxLayout(self)
        root.setSpacing(8)
        top = QHBoxLayout()
        self.btn_preflight = QPushButton()
        self.btn_preflight.setObjectName("PrimaryButton")
        self.lbl_summary = QLabel("-")
        self.lbl_summary.setWordWrap(True)
        self.lbl_summary.setObjectName("SectionHeader")
        top.addWidget(self.btn_preflight)
        top.addWidget(self.lbl_summary, 1)
        root.addLayout(top)

        self.lbl_stale = QLabel()
        self.lbl_stale.setObjectName("StaleBanner")
        self.lbl_stale.setWordWrap(True)
        self.lbl_stale.hide()
        root.addWidget(self.lbl_stale)

        self.lbl_reconciliation = QLabel()
        self.lbl_reconciliation.setWordWrap(True)
        root.addWidget(self.lbl_reconciliation)
        self.lbl_next = QLabel()
        self.lbl_next.setWordWrap(True)
        self.lbl_next.setObjectName("MutedLabel")
        root.addWidget(self.lbl_next)

        self.diagnostic_banner = DiagnosticBanner(self.lang)
        root.addWidget(self.diagnostic_banner)

        # Explicit warning review (only shown when the result contains WARN controls).
        self.card_review = QFrame()
        self.card_review.setObjectName("CardFrame")
        rv = QVBoxLayout(self.card_review)
        rv.setContentsMargins(10, 8, 10, 8)
        self.lbl_review_title = QLabel()
        self.lbl_review_title.setObjectName("SectionHeader")
        self.lbl_review_hint = QLabel()
        self.lbl_review_hint.setWordWrap(True)
        self.lbl_review_hint.setObjectName("MutedLabel")
        rv.addWidget(self.lbl_review_title)
        rv.addWidget(self.lbl_review_hint)
        self.review_grid = QGridLayout()
        self.review_grid.setHorizontalSpacing(8)
        rv.addLayout(self.review_grid)
        bulk = QHBoxLayout()
        self.ed_bulk_reason = QLineEdit()
        self.btn_ack_all = QPushButton()
        bulk.addWidget(self.ed_bulk_reason, 1)
        bulk.addWidget(self.btn_ack_all)
        rv.addLayout(bulk)
        self.lbl_review_state = QLabel()
        self.lbl_review_state.setWordWrap(True)
        rv.addWidget(self.lbl_review_state)
        self.card_review.hide()
        root.addWidget(self.card_review)

        filt = QHBoxLayout()
        self.chk_issues_only = QCheckBox()
        self.chk_issues_only.setChecked(True)
        filt.addWidget(self.chk_issues_only)
        filt.addStretch(1)
        root.addLayout(filt)

        self.tbl_controls = QTableView()
        self.tbl_controls.setModel(self.model)
        self.tbl_controls.setAlternatingRowColors(True)
        self.tbl_controls.setSelectionBehavior(QAbstractItemView.SelectionBehavior.SelectRows)
        self.tbl_controls.setEditTriggers(QAbstractItemView.EditTrigger.NoEditTriggers)
        self.tbl_controls.verticalHeader().setVisible(False)
        self.tbl_controls.horizontalHeader().setStretchLastSection(True)
        root.addWidget(self.tbl_controls, 1)

        self.btn_preflight.clicked.connect(on_run_preflight)
        self.chk_issues_only.toggled.connect(lambda _on: self._render_table())
        self.btn_ack_all.clicked.connect(self._ack_all)
        self.retranslate_ui("tr")

    # ------------------------------------------------------------------ text
    def retranslate_ui(self, lang: str) -> None:
        self.lang = lang
        self.btn_preflight.setText(t("btn_preflight", lang))
        self.diagnostic_banner.retranslate_ui(lang)
        self.chk_issues_only.setText(t("issues_only", lang))
        self.lbl_review_title.setText(t("warn_review_title", lang))
        self.lbl_review_hint.setText(t("warn_review_hint", lang))
        self.ed_bulk_reason.setPlaceholderText(t("warn_reason_placeholder", lang))
        self.btn_ack_all.setText(t("warn_ack_all", lang))
        self.lbl_stale.setText(t("preflight_stale", lang))
        if self._result is None:
            self.clear_preflight()
        else:
            saved = self.acknowledgements(include_incomplete=True)
            self.apply_preflight(self._result, keep_acknowledgements=saved)
            self.set_stale(self._stale)

    def set_diagnostics(self, findings: list[dict[str, Any]] | None) -> None:
        self.diagnostic_banner.set_findings(findings)

    # ------------------------------------------------------------------ state
    def clear_preflight(self) -> None:
        self._result = None
        self._stale = False
        self.lbl_stale.hide()
        self.lbl_summary.setText(t("preflight_required", self.lang))
        self.lbl_summary.setToolTip("")
        self.lbl_reconciliation.clear()
        self.lbl_reconciliation.hide()
        self.lbl_next.clear()
        self.diagnostic_banner.clear()
        self._build_review([], {})
        self.model.set_data([], [])

    def set_stale(self, stale: bool) -> None:
        """Keep the last result visible for reference, clearly marked out of date."""
        self._stale = bool(stale and self._result is not None)
        self.lbl_stale.setVisible(self._stale)
        self.card_review.setEnabled(not self._stale)
        self._update_review_state()

    @property
    def is_stale(self) -> bool:
        return self._stale

    def apply_preflight(self, pre_result: dict[str, Any], keep_acknowledgements: list[dict[str, str]] | None = None) -> None:
        self._result = pre_result
        self._stale = False
        self.lbl_stale.hide()
        self.diagnostic_banner.set_findings(pre_result.get("diagnostics") or [])
        ev = pre_result["evaluation"]
        summary = ev["summary"]
        counts = summary["counts_by_status"]
        state = pre_result["transaction"]["state"]
        state_key = PREFLIGHT_STATE_KEYS.get(state, "op_state_cannot_safely_transfer")
        # Status counts are shown once, in the step badges; the summary states outcome, rows and coverage.
        self.lbl_summary.setText(t(
            "preflight_summary", self.lang, state=t(state_key, self.lang), rows=pre_result["filtered_row_count"],
            coverage=summary["weighted_coverage_pct"],
        ))
        self.lbl_summary.setToolTip(t(
            "preflight_counts", self.lang, passed=counts.get("PASS", 0), warn=counts.get("WARN", 0),
            blocked=counts.get("BLOCK", 0) + counts.get("ERROR", 0), na=counts.get("NOT_APPLICABLE", 0),
        ) + f" · {summary['release_eligibility']}")
        self._render_reconciliation(pre_result)
        warns = [r for r in ev["results"] if r["status"] == "WARN"]
        prior = {a["control_id"]: a["justification"] for a in keep_acknowledgements or []}
        self._build_review(warns if state != "PREFLIGHT_BLOCKED" else [], prior)
        self._render_table()

    def _render_reconciliation(self, pre_result: dict[str, Any]) -> None:
        ev = pre_result["evaluation"]
        by_id = {r["control_id"]: r for r in ev["results"]}
        currencies = by_id.get("K18", {}).get("metrics", {}).get("currencies", [])
        default_currency = pre_result["transaction"]["plan"]["currency_policy"].get("default_currency") or ""
        sums = by_id.get("K07", {}).get("metrics", {}).get("source_sums", {})
        pre = pre_result.get("target_pre_sums", {})
        self._col_names = {
            str(m["source_col_index"]): m.get("source_header_normalized") or str(m["source_col_index"])
            for m in pre_result["transaction"]["plan"].get("column_mappings", [])
        }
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

    def _render_table(self) -> None:
        if self._result is None:
            return
        results = list(self._result["evaluation"]["results"])
        if self.chk_issues_only.isChecked():
            issues = [r for r in results if r["status"] in ("BLOCK", "ERROR", "WARN", "NOT_RUN")]
            results = issues or results
        results.sort(key=lambda r: (_STATUS_ORDER.get(r["status"], 9), r["control_id"]))
        headers = ["ID", *(t(key, self.lang) for key in ("control", "status", "findings", "control_details", "evidence"))]
        rows = []
        for r in results:
            cid = r["control_id"]
            detail = r["na_justification"] or "; ".join(f"{f['code']}: {f['message']}" for f in r["findings"][:2])
            rows.append([cid, control_name(cid, self.lang), t(CONTROL_STATUS_KEYS[r["status"]], self.lang),
                         len(r["findings"]), detail, r["evidence_hash"][:16]])
        self.model.set_data(headers, rows)
        header = self.tbl_controls.horizontalHeader()
        for col, width in ((0, 46), (1, 230), (2, 110), (3, 70)):
            header.resizeSection(col, width)
        header.resizeSection(4, 360)

    # ----------------------------------------------------------- warning review
    def _build_review(self, warns: list[dict[str, Any]], prior: dict[str, str]) -> None:
        while self.review_grid.count():
            item = self.review_grid.takeAt(0)
            if item.widget() is not None:
                item.widget().deleteLater()
        self._ack_rows = {}
        for row, res in enumerate(warns):
            cid = res["control_id"]
            finding = res["findings"][0]["message"] if res["findings"] else ""
            chk = QCheckBox(f"{cid} · {control_name(cid, self.lang)}")
            chk.setToolTip(finding)
            reason = QLineEdit()
            reason.setPlaceholderText(t("warn_reason_placeholder", self.lang))
            detail = QLabel(finding)
            detail.setObjectName("MutedLabel")
            detail.setWordWrap(True)
            if cid not in OVERRIDE_ELIGIBLE:
                chk.setEnabled(False)
                reason.setEnabled(False)
                detail.setText(t("warn_not_overridable", self.lang))
            elif cid in prior:
                chk.setChecked(True)
                reason.setText(prior[cid])
            chk.toggled.connect(lambda _on: self._update_review_state())
            reason.textChanged.connect(lambda _txt: self._update_review_state())
            reason.setMinimumWidth(280)
            self.review_grid.addWidget(chk, row, 0)
            self.review_grid.addWidget(reason, row, 1)
            self.review_grid.addWidget(detail, row, 2)
            self._ack_rows[cid] = (chk, reason)
        self.review_grid.setColumnStretch(1, 2)
        self.review_grid.setColumnStretch(2, 1)
        self.card_review.setVisible(bool(warns))
        self.ed_bulk_reason.clear()
        self._update_review_state()

    def _ack_all(self) -> None:
        text = self.ed_bulk_reason.text().strip()
        if len(text) < 3:
            self.lbl_review_state.setText(t("warn_reason_placeholder", self.lang))
            return
        for cid, (chk, reason) in self._ack_rows.items():
            if chk.isEnabled():
                reason.setText(text)
                chk.setChecked(True)
        self._update_review_state()

    def pending_warning_count(self) -> int:
        return sum(1 for chk, reason in self._ack_rows.values()
                   if not (chk.isEnabled() and chk.isChecked() and len(reason.text().strip()) >= 3))

    def acknowledgements(self, include_incomplete: bool = False) -> list[dict[str, str]]:
        out = []
        for cid, (chk, reason) in self._ack_rows.items():
            text = " ".join(reason.text().split())
            if include_incomplete or (chk.isEnabled() and chk.isChecked() and len(text) >= 3):
                if include_incomplete and not (chk.isChecked() and text):
                    continue
                out.append({"control_id": cid, "justification": text})
        return out

    def _update_review_state(self) -> None:
        if self._result is None:
            self.lbl_next.clear()
            return
        state = self._result["transaction"]["state"]
        pending = self.pending_warning_count()
        # The pending count is stated once (next-action line); the review card only confirms completion.
        self.lbl_review_state.setText(t("warn_all_ack", self.lang) if (self._ack_rows and not pending) else "")
        self.lbl_review_state.setVisible(bool(self._ack_rows and not pending))
        if self._stale:
            self.lbl_next.setText(t("preflight_stale", self.lang))
        elif state == "PREFLIGHT_BLOCKED":
            self.lbl_next.setText(t("next_action_blocked", self.lang))
        elif pending:
            self.lbl_next.setText(t("warn_pending", self.lang, count=pending))
        else:
            self.lbl_next.setText(t("next_action_ready", self.lang))
        self.acknowledgements_changed.emit()

    def _summarize_amounts(self, values: dict[str, str], currency: str) -> str:
        amounts = []
        for column, value in values.items():
            amount = format(Decimal(value), "f")
            if self.lang != "en":
                amount = amount.replace(".", ",")
            name = getattr(self, "_col_names", {}).get(str(column)) or t("amount_column", self.lang, column=column)
            amounts.append(f"{name}: {amount} {currency}".strip())
        return ", ".join(amounts) or "—"

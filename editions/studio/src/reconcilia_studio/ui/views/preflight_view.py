"""Step 3: one explicit preflight and the Resolution Center (one grouped issue list) plus warning review."""
from __future__ import annotations

from decimal import Decimal
from typing import Any

from PySide6.QtCore import Qt, Signal
from PySide6.QtWidgets import (
    QAbstractItemView,
    QCheckBox,
    QFrame,
    QGridLayout,
    QHBoxLayout,
    QLabel,
    QLineEdit,
    QMenu,
    QPushButton,
    QScrollArea,
    QTableView,
    QToolButton,
    QVBoxLayout,
    QWidget,
)

from ...core.controls import OVERRIDE_ELIGIBLE
from ...i18n import t
from ..models import MatrixTableModel
from ..resolution import (
    FRENCH_CONTROL_NAMES,  # noqa: F401 - re-exported for callers that imported it from here
    SEVERITY_LABEL_KEYS,
    SEV_CANNOT,
    SEV_CORRECTION,
    Issue,
    Resolution,
    action_label,
    build_resolution,
    control_name,
    localize_findings,
)

CONTROL_STATUS_KEYS = {
    "PASS": "status_pass", "WARN": "status_warn", "BLOCK": "status_blocked",
    "ERROR": "error", "NOT_APPLICABLE": "not_applicable", "NOT_RUN": "not_run",
}

PREFLIGHT_STATE_KEYS = {
    "PREFLIGHT_PASSED": "op_state_ready_to_transfer",
    "PREFLIGHT_WARN": "op_state_review_needed",
    "PREFLIGHT_BLOCKED": "op_state_needs_correction",
}

_ROW_OBJECT = {SEV_CANNOT: "DiagBannerBlock", SEV_CORRECTION: "DiagBannerAction"}
_BADGE_OBJECT = {SEV_CANNOT: "BadgeBlock", SEV_CORRECTION: "BadgeWarn"}
_GROUP_KEYS = {
    "data": "res_group_data", "mapping": "res_group_mapping", "output": "res_group_output",
    "workbook": "res_group_workbook", "checks": "res_group_checks", "system": "res_group_system",
}


class PreflightView(QWidget):
    acknowledgements_changed = Signal()
    issue_action_requested = Signal(str, object)      # (action id, Issue)
    corrections_apply_requested = Signal()
    corrections_discard_requested = Signal()
    corrections_remove_requested = Signal()

    def __init__(self, state: dict[str, Any], on_run_preflight: Any, parent: QWidget | None = None) -> None:
        super().__init__(parent)
        self.state = state
        self.lang = "tr"
        self.model = MatrixTableModel()
        self._result: dict[str, Any] | None = None
        self._extra_diagnostics: list[dict[str, Any]] = []
        self._resolution = Resolution()
        self._stale = False
        self._pending = 0
        self._applied = 0
        self._ack_rows: dict[str, tuple[QCheckBox, QLineEdit]] = {}
        self._issue_buttons: dict[str, QPushButton] = {}
        self._issue_menus: dict[str, QToolButton] = {}

        root = QVBoxLayout(self)
        root.setSpacing(6)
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

        # Pending / applied working-data corrections: one Apply action marks results stale once.
        self.card_corrections = QFrame()
        self.card_corrections.setObjectName("CardFrame")
        pc = QHBoxLayout(self.card_corrections)
        pc.setContentsMargins(10, 6, 10, 6)
        self.lbl_corrections = QLabel()
        self.lbl_corrections.setWordWrap(True)
        self.btn_apply_corrections = QPushButton()
        self.btn_apply_corrections.setObjectName("PrimaryButton")
        self.btn_discard_corrections = QPushButton()
        self.btn_remove_corrections = QPushButton()
        pc.addWidget(self.lbl_corrections, 1)
        pc.addWidget(self.btn_apply_corrections)
        pc.addWidget(self.btn_discard_corrections)
        pc.addWidget(self.btn_remove_corrections)
        self.card_corrections.hide()
        root.addWidget(self.card_corrections)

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
        self.bulk_row = QWidget()
        bulk = QHBoxLayout(self.bulk_row)
        bulk.setContentsMargins(0, 0, 0, 0)
        self.ed_bulk_reason = QLineEdit()
        self.btn_ack_all = QPushButton()
        bulk.addWidget(self.ed_bulk_reason, 1)
        bulk.addWidget(self.btn_ack_all)
        rv.addWidget(self.bulk_row)
        self.lbl_review_state = QLabel()
        self.lbl_review_state.setWordWrap(True)
        rv.addWidget(self.lbl_review_state)
        self.card_review.hide()
        root.addWidget(self.card_review)

        # Resolution Center: one grouped list (control findings + ingestion diagnostics).
        self.lbl_issues_header = QLabel()
        self.lbl_issues_header.setObjectName("SectionHeader")
        root.addWidget(self.lbl_issues_header)
        self.scroll = QScrollArea()
        self.scroll.setWidgetResizable(True)
        self.scroll.setFrameShape(QFrame.Shape.NoFrame)
        self._list_host = QWidget()
        self._list_layout = QVBoxLayout(self._list_host)
        self._list_layout.setContentsMargins(0, 0, 0, 0)
        self._list_layout.setSpacing(6)
        self._list_layout.addStretch(1)
        self.scroll.setWidget(self._list_host)
        self.scroll.setMinimumHeight(160)  # stays usable at 1366x768 even with the warning review open
        root.addWidget(self.scroll, 1)

        self.btn_details = QPushButton()
        self.btn_details.setCheckable(True)
        self.btn_details.setChecked(False)
        self.btn_details.setFlat(True)
        root.addWidget(self.btn_details, 0, Qt.AlignmentFlag.AlignLeft)
        self.tbl_controls = QTableView()
        self.tbl_controls.setModel(self.model)
        self.tbl_controls.setAlternatingRowColors(True)
        self.tbl_controls.setSelectionBehavior(QAbstractItemView.SelectionBehavior.SelectRows)
        self.tbl_controls.setEditTriggers(QAbstractItemView.EditTrigger.NoEditTriggers)
        self.tbl_controls.verticalHeader().setVisible(False)
        self.tbl_controls.horizontalHeader().setStretchLastSection(True)
        self.tbl_controls.setMaximumHeight(180)
        self.tbl_controls.setVisible(False)
        root.addWidget(self.tbl_controls)

        self.btn_preflight.clicked.connect(on_run_preflight)
        self.btn_details.toggled.connect(self.tbl_controls.setVisible)
        self.btn_ack_all.clicked.connect(self._ack_all)
        self.btn_apply_corrections.clicked.connect(self.corrections_apply_requested.emit)
        self.btn_discard_corrections.clicked.connect(self.corrections_discard_requested.emit)
        self.btn_remove_corrections.clicked.connect(self.corrections_remove_requested.emit)
        self.retranslate_ui("tr")

    # ------------------------------------------------------------------ text
    def retranslate_ui(self, lang: str) -> None:
        self.lang = lang
        self.btn_preflight.setText(t("btn_preflight", lang))
        self.lbl_review_title.setText(t("warn_review_title", lang))
        self.lbl_review_hint.setText(t("warn_review_hint", lang))
        self.ed_bulk_reason.setPlaceholderText(t("warn_reason_placeholder", lang))
        self.btn_ack_all.setText(t("warn_ack_all", lang))
        self.lbl_stale.setText(t("preflight_stale", lang))
        self.btn_apply_corrections.setText(t("res_apply_pending", lang))
        self.btn_discard_corrections.setText(t("res_discard_pending", lang))
        self.btn_remove_corrections.setText(t("res_act_remove_corrections", lang))
        self.set_corrections_state(self._pending, self._applied)
        if self._result is None:
            self.clear_preflight(keep_diagnostics=True)
        else:
            saved = self.acknowledgements(include_incomplete=True)
            self.apply_preflight(self._result, keep_acknowledgements=saved, keep_diagnostics=True)
            self.set_stale(self._stale)

    def set_diagnostics(self, findings: list[dict[str, Any]] | None) -> None:
        """Ingestion/runtime diagnostics join the same list as the control findings (no separate banner)."""
        self._extra_diagnostics = [f for f in (findings or []) if isinstance(f, dict)]
        self._render_list()

    # ------------------------------------------------------------------ corrections bar
    def set_corrections_state(self, pending: int, applied: int) -> None:
        self._pending, self._applied = int(pending), int(applied)
        if self._pending:
            self.lbl_corrections.setText(t("res_pending", self.lang, count=self._pending))
        elif self._applied:
            self.lbl_corrections.setText(t("res_applied", self.lang, count=self._applied))
        else:
            self.lbl_corrections.clear()
        self.btn_apply_corrections.setVisible(bool(self._pending))
        self.btn_discard_corrections.setVisible(bool(self._pending))
        self.btn_remove_corrections.setVisible(bool(self._applied) and not self._pending)
        self.card_corrections.setVisible(bool(self._pending or self._applied))

    # ------------------------------------------------------------------ state
    def clear_preflight(self, keep_diagnostics: bool = False) -> None:
        self._result = None
        if not keep_diagnostics:
            self._extra_diagnostics = []
        self._stale = False
        self.lbl_stale.hide()
        self.lbl_summary.setText(t("preflight_required", self.lang))
        self.lbl_summary.setToolTip("")
        self.lbl_reconciliation.clear()
        self.lbl_reconciliation.hide()
        self.lbl_next.clear()
        self._build_review([], {})
        self.model.set_data([], [])
        self._render_list()

    def set_stale(self, stale: bool) -> None:
        """Keep the last result visible for reference, clearly marked out of date."""
        self._stale = bool(stale and self._result is not None)
        self.lbl_stale.setVisible(self._stale)
        self.card_review.setEnabled(not self._stale)
        if self._result is not None:
            self.lbl_summary.setText(self._summary_text())
        self._update_review_state()

    @property
    def is_stale(self) -> bool:
        return self._stale

    def _summary_text(self) -> str:
        assert self._result is not None
        state = self._result["transaction"]["state"]
        text = t("preflight_summary", self.lang,
                 state=t(PREFLIGHT_STATE_KEYS.get(state, "op_state_cannot_safely_transfer"), self.lang),
                 rows=self._result["filtered_row_count"])
        return f"{t('res_stale_note', self.lang)} · {text}" if self._stale else text

    def apply_preflight(
        self, pre_result: dict[str, Any], keep_acknowledgements: list[dict[str, str]] | None = None,
        keep_diagnostics: bool = False,
    ) -> None:
        self._result = pre_result
        self._stale = False
        if not keep_diagnostics:
            self._extra_diagnostics = []
        self.lbl_stale.hide()
        ev = pre_result["evaluation"]
        summary = ev["summary"]
        counts = summary["counts_by_status"]
        state = pre_result["transaction"]["state"]
        # Plain counts only: the status counts live in the step badges; coverage is never shown as a success rate.
        self.lbl_summary.setText(self._summary_text())
        self.lbl_summary.setToolTip(t(
            "preflight_counts", self.lang, passed=counts.get("PASS", 0), warn=counts.get("WARN", 0),
            blocked=counts.get("BLOCK", 0) + counts.get("ERROR", 0), na=counts.get("NOT_APPLICABLE", 0),
        ) + f" · {summary['release_eligibility']}")
        self._render_reconciliation(pre_result)
        warns = [r for r in ev["results"] if r["status"] == "WARN"]
        prior = {a["control_id"]: a["justification"] for a in keep_acknowledgements or []}
        self._build_review(warns if state != "PREFLIGHT_BLOCKED" else [], prior)
        self._render_list()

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
        financial = (pre_result["transaction"].get("preflight_summary") or {}).get("financial_reconciliation")
        if len(currencies) > 1:
            self.lbl_reconciliation.setText(t("mixed_currency_unavailable", self.lang))
        elif sums:
            currency = currencies[0] if currencies else default_currency
            self.lbl_reconciliation.setText(t(
                "recon_preview", self.lang,
                totals=self._summarize_amounts(sums, currency), target=self._summarize_amounts(pre, currency),
            ))
        elif financial == "not_configured" or not (pre_result["transaction"]["plan"].get("control_roles") or {}).get("amount_cols"):
            self.lbl_reconciliation.setText(t("amount_role_absent", self.lang))
        else:
            self.lbl_reconciliation.setText(t("receipt_unavailable", self.lang))
        self.lbl_reconciliation.show()

    # ------------------------------------------------------------------ resolution list
    @property
    def resolution(self) -> Resolution:
        return self._resolution

    @property
    def issues(self) -> list[Issue]:
        return self._resolution.issues

    def find_issue(self, kind: str | None = None, column: int | None = None, code: str | None = None,
                   category: str | None = None) -> Issue | None:
        for issue in self._resolution.issues:
            if kind and issue.kind != kind:
                continue
            if column is not None and issue.column != column:
                continue
            if code and code not in issue.codes:
                continue
            if category and category not in issue.codes:
                continue
            return issue
        return None

    def trigger(self, issue: Issue, action: str | None = None) -> None:
        """Run an issue's primary (or named) action exactly as its button would."""
        self.issue_action_requested.emit(action or issue.action or "", issue)

    def primary_button(self, issue: Issue) -> QPushButton | None:
        return self._issue_buttons.get(issue.key)

    def _render_list(self) -> None:
        self._resolution = build_resolution(self._result, self.state, self.lang, self._extra_diagnostics)
        res = self._resolution
        while self._list_layout.count() > 1:
            item = self._list_layout.takeAt(0)
            if item.widget() is not None:
                item.widget().deleteLater()
        self._issue_buttons, self._issue_menus = {}, {}
        has_input = self._result is not None or bool(self._extra_diagnostics)
        self.lbl_issues_header.setVisible(has_input)
        if res.issues:
            self.lbl_issues_header.setText(t("res_header", self.lang, count=len(res.issues)))
        else:
            self.lbl_issues_header.setText(t("res_none", self.lang))
        current: tuple[str, str] | None = None
        pos = 0
        for issue in res.issues:
            group = (issue.category, issue.role)
            if group != current:
                current = group
                role = {"source": "res_role_source", "target": "res_role_target"}.get(issue.role, "res_role_none")
                head = QLabel(f"{t(_GROUP_KEYS.get(issue.category, 'res_group_checks'), self.lang)} · {t(role, self.lang)}")
                head.setObjectName("MutedLabel")
                self._list_layout.insertWidget(pos, head)
                pos += 1
            self._list_layout.insertWidget(pos, self._build_row(issue))
            pos += 1
        # Details: passing / not-applicable controls (and automatically handled items) only live here.
        details_visible = has_input and bool(res.detail_rows)
        headers = ["ID", t("control", self.lang), t("status", self.lang), t("res_ctl_details", self.lang), t("evidence", self.lang)]
        self.model.set_data(headers, res.detail_rows)
        header = self.tbl_controls.horizontalHeader()
        for col, width in ((0, 46), (1, 230), (2, 110)):
            header.resizeSection(col, width)
        self.btn_details.setVisible(details_visible)
        self.btn_details.setText(("▾ " if self.btn_details.isChecked() else "▸ ") + t(
            "res_details", self.lang, passed=res.passed, na=res.not_applicable, auto=res.auto_handled))
        self.tbl_controls.setVisible(details_visible and self.btn_details.isChecked())

    def _build_row(self, issue: Issue) -> QFrame:
        frame = QFrame()
        frame.setObjectName(_ROW_OBJECT.get(issue.severity, "DiagBannerWarn"))
        frame.setProperty("issueKey", issue.key)
        lay = QHBoxLayout(frame)
        lay.setContentsMargins(10, 6, 10, 6)
        lay.setSpacing(10)
        text = QVBoxLayout()
        text.setSpacing(2)
        head = QHBoxLayout()
        badge = QLabel(t(SEVERITY_LABEL_KEYS[issue.severity], self.lang))
        badge.setObjectName(_BADGE_OBJECT.get(issue.severity, "BadgeWarn"))
        title = QLabel(issue.title)
        title.setObjectName("SectionHeader")
        title.setWordWrap(True)
        head.addWidget(badge)
        head.addWidget(title, 1)
        text.addLayout(head)
        body = QLabel(issue.body)
        body.setWordWrap(True)
        body.setTextFormat(Qt.TextFormat.PlainText)
        text.addWidget(body)
        meta = issue.location + (f" · {t('res_affected', self.lang, count=issue.count)}" if issue.count else "")
        loc = QLabel(meta)
        loc.setObjectName("MutedLabel")
        loc.setWordWrap(True)
        loc.setTextFormat(Qt.TextFormat.PlainText)
        text.addWidget(loc)
        ids = ", ".join(issue.controls + [c for c in issue.codes if c not in issue.controls])
        frame.setToolTip(" · ".join(x for x in (ids, issue.detail) if x))
        actions = QHBoxLayout()
        actions.setSpacing(6)
        if issue.action:
            primary = QPushButton(action_label(issue.action, self.lang))
            primary.setObjectName("PrimaryButton")
            primary.clicked.connect(lambda _c=False, i=issue: self.trigger(i))
            actions.addWidget(primary)
            self._issue_buttons[issue.key] = primary
        extra = list(issue.actions)
        if issue.kind == "capability":
            extra.append("excel_edition")
        if extra:
            more = QToolButton()
            more.setText(t("res_act_more", self.lang))
            more.setPopupMode(QToolButton.ToolButtonPopupMode.InstantPopup)
            menu = QMenu(more)
            for act in extra:
                label = t("res_act_excel_edition", self.lang) if act == "excel_edition" else action_label(act, self.lang)
                menu.addAction(label).triggered.connect(lambda _c=False, a=act, i=issue: self.trigger(i, a))
            more.setMenu(menu)
            actions.addWidget(more)
            self._issue_menus[issue.key] = more
        actions.addStretch(1)
        if issue.action or extra:
            text.addLayout(actions)
        lay.addLayout(text, 1)
        return frame

    # ----------------------------------------------------------- warning review
    def _build_review(self, warns: list[dict[str, Any]], prior: dict[str, str]) -> None:
        while self.review_grid.count():
            item = self.review_grid.takeAt(0)
            if item.widget() is not None:
                item.widget().deleteLater()
        self._ack_rows = {}
        for row, res in enumerate(warns):
            cid = res["control_id"]
            technical = res["findings"][0]["message"] if res["findings"] else ""
            finding = localize_findings(res["findings"], self.lang) if res["findings"] else ""
            chk = QCheckBox(control_name(cid, self.lang))
            chk.setToolTip(f"{cid} · {technical}")  # control id and the engine's text are technical detail only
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
        self.review_grid.setColumnStretch(2, 2)
        self.card_review.setVisible(bool(warns))
        self.bulk_row.setVisible(len(warns) > 1)  # one warning needs no "apply to all" shortcut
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
            self.lbl_next.setVisible(False)
            return
        state = self._result["transaction"]["state"]
        pending = self.pending_warning_count()
        # The pending count is stated once (next-action line); the review card only confirms completion.
        self.lbl_review_state.setText(t("warn_all_ack", self.lang) if (self._ack_rows and not pending) else "")
        self.lbl_review_state.setVisible(bool(self._ack_rows and not pending))
        if self._stale:
            self.lbl_next.clear()  # the banner above already says it; the sentence must not appear twice
        elif state == "PREFLIGHT_BLOCKED":
            self.lbl_next.setText(t("next_action_blocked", self.lang))
        elif pending:
            self.lbl_next.setText(t("warn_pending", self.lang, count=pending))
        else:
            self.lbl_next.setText(t("next_action_ready", self.lang))
        self.lbl_next.setVisible(bool(self.lbl_next.text()))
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

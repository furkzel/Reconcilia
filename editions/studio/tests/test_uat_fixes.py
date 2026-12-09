"""Regression tests for the packaged-build GUI walkthrough defects (receipt wording, layout, localization, guide)."""
from __future__ import annotations

import datetime as dt
import os
from decimal import Decimal
from pathlib import Path

os.environ.setdefault("QT_QPA_PLATFORM", "offscreen")

import openpyxl
import pytest
from PySide6.QtCore import QPoint, Qt
from PySide6.QtTest import QTest
from PySide6.QtWidgets import QApplication, QComboBox, QLabel, QMessageBox

from reconcilia_studio.core.reporting import format_report_text, mismatch_difference, report_rows
from reconcilia_studio.i18n import t
from reconcilia_studio.ui.main_window import MainWindow
from reconcilia_studio.ui.models import MatrixTableModel
from reconcilia_studio.ui.resolution import build_resolution, localize_finding, localize_findings
from reconcilia_studio.ui.status import failure_lines
from reconcilia_studio.ui.views.resolution_dialogs import CorrectCellsDialog


@pytest.fixture()
def app() -> QApplication:
    return QApplication.instance() or QApplication([])


def _window(tmp_path: Path, app: QApplication, lang: str = "tr") -> MainWindow:
    win = MainWindow(workspace=tmp_path / ".reconcilia", lang=lang, theme="light")
    win.resize(1366, 768)
    win.show()
    app.processEvents()
    return win


def _write(path: Path, rows: list[list], sheet: str = "Data") -> Path:
    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = sheet
    for row in rows:
        ws.append(row)
    wb.save(path)
    return path


def _prepare(win: MainWindow, src: Path, tgt: Path, mode: str = "generate") -> None:
    win.view_sources.set_source_path(str(src))
    win.view_sources.set_target_path(str(tgt))
    win.view_sources.cmb_mode.setCurrentIndex(win.view_sources.cmb_mode.findData(mode))
    win.run_inspect()


# ------------------------------------------------------------------ 1. undo receipt


def _undone_tx() -> dict:
    return {
        "transaction_id": "undo-1234", "state": "ROLLED_BACK_VERIFIED", "written_rows": 1490, "target_path": "t.xlsx",
        "plan": {"column_mappings": []},
        "report": {"report_version": 2, "transaction_id": "undo-1234", "outcome": "ROLLED_BACK_VERIFIED",
                   "rows": {"read": 1490, "eligible": 1490, "planned": 1490, "written": 1490, "verified": 1490}},
    }


def test_undone_receipt_labels_write_counts_as_history(tmp_path: Path, app: QApplication) -> None:
    for lang, word in (("tr", "geri alındı"), ("en", "undone"), ("fr", "annulé")):
        win = _window(tmp_path / lang, app, lang)
        ws = win.view_transfer_ws
        ws.update_receipt({"transaction": _undone_tx()})
        text = ws.lbl_rcpt_rows.text()
        assert word in text and "1490" in text
        assert "Yazılan 1490 · Doğrulanan 1490" not in text and "Written 1490 · Verified 1490" not in text
        assert "Okunan" not in text and "Read 1490" not in text           # no current-looking count line
        assert not ws.lbl_rcpt_failure.isVisible() and not ws.btn_undo.isVisible()
        assert not ws.lbl_rcpt_difference.isVisible()                     # no "no measured amount evidence" noise
        win.close()


def test_undone_report_marks_written_and_verified_as_earlier_counts() -> None:
    rows = {label: value for _s, label, value in report_rows(_undone_tx()["report"], "en")}
    assert rows["Written (later undone)"] == "1490" and rows["Verified (before the undo)"] == "1490"
    assert "Written" not in rows
    committed = {"outcome": "COMMITTED_VERIFIED", "rows": {"written": 3, "verified": 3}}
    labels = [label for _s, label, _v in report_rows(committed, "en")]
    assert "Written" in labels and "Written (later undone)" not in labels
    assert "Written (later undone)" in format_report_text(_undone_tx()["report"], "en")


# ------------------------------------------------------------------ 2. failed receipt


def _failed_tx(mismatches: list[dict]) -> dict:
    return {
        "transaction_id": "fail-1", "state": "ROLLED_BACK_VERIFIED", "written_rows": 4, "target_path": "t.xlsx",
        "plan": {"column_mappings": []},
        "failure": {"stage": "verify", "kind": "verification_failed", "outcome": "ROLLED_BACK_VERIFIED",
                    "target_restored": True, "controls": {"K24": "BLOCK"}, "mismatch_count": len(mismatches),
                    "mismatches": mismatches},
    }


def test_failed_receipt_states_rows_committed_once(tmp_path: Path, app: QApplication) -> None:
    win = _window(tmp_path, app, "tr")
    ws = win.view_transfer_ws
    ws.update_receipt({"transaction": _failed_tx([])})
    shown = [ws.lbl_rcpt_rows.text(), ws.lbl_rcpt_failure.text()]
    assert sum(text.count(t("fail_rows_committed", "tr")) for text in shown) == 1
    assert t("fail_rows_committed", "tr") not in ws.lbl_rcpt_failure.text()
    assert failure_lines({"state": "FAILED_SAFE"}, "tr")[0] == t("fail_rows_committed", "tr")   # default is unchanged
    win.close()


def test_mismatch_text_says_value_changed_and_names_kinds_only_when_they_differ() -> None:
    same = {"cell": "D5", "header": "TUTAR", "expected_kind": "number", "actual_kind": "number",
            "category": "numeric_value_changed"}
    assert mismatch_difference(same, "en") == "value changed"
    assert mismatch_difference(same, "tr") == "değer değişmiş" and mismatch_difference(same, "fr") == "valeur modifiée"
    for category in ("value_changed", "date_value_changed"):
        assert mismatch_difference({"category": category, "expected_kind": "date", "actual_kind": "date"}, "en") == "value changed"
    differing = {"expected_kind": "text", "actual_kind": "number", "category": "type_changed"}
    assert mismatch_difference(differing, "en") == "expected text, found number"
    assert mismatch_difference(differing, "tr") == "beklenen metin, bulunan sayı"
    assert mismatch_difference(differing, "fr") == "attendu texte, trouvé nombre"
    for kind in ("blank", "text", "number", "date", "boolean", "formula", "error"):
        assert not t(f"kind_{kind}", "tr").startswith("[") and t(f"kind_{kind}", "fr")
    lines = failure_lines(_failed_tx([same]), "tr", include_rows=False)
    assert any("hücre D5, sütun TUTAR: değer değişmiş" in line for line in lines)
    assert not any("number, bulunan number" in line or "number" in line for line in lines)
    report = {"failed": True, "outcome": "ROLLED_BACK_VERIFIED", "failure": _failed_tx([same])["failure"]}
    assert any("cell D5, column TUTAR: value changed" in v for _s, _l, v in report_rows(report, "en"))


def test_operation_error_keeps_status_bar_short_and_localizes_details_button(tmp_path: Path, app: QApplication, monkeypatch) -> None:
    win = _window(tmp_path, app, "tr")
    seen: dict = {}

    def fake_exec(box: QMessageBox) -> int:
        buttons = [b for b in box.buttons() if box.buttonRole(b) == QMessageBox.ButtonRole.ActionRole]
        seen["details_text"] = buttons[0].text() if buttons else None
        seen["status"] = win.statusBar().currentMessage()
        seen["text"] = box.text()
        box.show()
        app.processEvents()
        buttons[0].click()                                                # Qt relabels itself on toggle; ours must win
        app.processEvents()
        app.processEvents()
        seen["toggled_text"] = buttons[0].text()
        return 0

    monkeypatch.setattr(QMessageBox, "exec", fake_exec)
    win._show_operation_error(RuntimeError("boom"), modal=True)
    assert seen["details_text"] == t("details_show", "tr") == "Ayrıntıları göster…"
    assert seen["toggled_text"] == "Ayrıntıları gizle…"
    assert seen["status"] == t("err_status_short", "tr")
    assert len(seen["status"]) < 80 < len(seen["text"])                   # the long sentence only lives in the dialog
    win.set_language("en")
    win._show_operation_error(RuntimeError("boom"), modal=True)
    assert seen["details_text"] == "Show details…"
    win.close()


# ------------------------------------------------------------------ 3. drawer must not force a resize


def test_filters_drawer_scrolls_and_never_forces_a_taller_window(tmp_path: Path, app: QApplication) -> None:
    src = _write(tmp_path / "s.xlsx", [["A", "B", "C"], [1, 2, 3]])
    win = _window(tmp_path, app)
    _prepare(win, src, tmp_path / "o.xlsx")
    win.navigate_to("transfer", step=1)
    app.processEvents()
    height_before, hint_before = win.height(), win.minimumSizeHint().height()
    table_before = win.view_mapping.tbl_mappings.height()
    win.view_transfer_ws.btn_toggle_filters.setChecked(True)
    app.processEvents()
    assert win.view_filters.isVisible()
    assert win.minimumSizeHint().height() <= 700
    assert win.height() == height_before and win.minimumSizeHint().height() == hint_before
    assert win.view_transfer_ws.filters_scroll.maximumHeight() < win.view_filters.sizeHint().height()
    assert win.view_mapping.tbl_mappings.height() >= min(table_before, 150)
    win.view_transfer_ws.btn_toggle_filters.setChecked(False)
    app.processEvents()
    assert not win.view_filters.isVisible()
    win.close()


# ------------------------------------------------------------------ 4. approve buttons


def test_approve_buttons_only_exist_while_suggestions_are_pending(tmp_path: Path, app: QApplication) -> None:
    win = _window(tmp_path, app)
    mv = win.view_mapping
    win.state["source_headers"] = ["A", "B"]
    win.state["target_headers"] = ["A", "B"]
    base = {"source_col_index": 1, "source_header_normalized": "A", "target_col_index": 1, "target_header_normalized": "A",
            "transfer_mode": "value", "preserve_text_code": False, "confidence_score": 1.0}
    win.navigate_to("transfer", step=1)
    mv.refresh_mappings([{**base, "approval_state": "suggested"}])
    app.processEvents()
    assert mv.btn_approve_all.isVisible() and mv.btn_approve_selected.isVisible() and mv.lbl_pending.isVisible()
    mv.refresh_mappings([{**base, "approval_state": "approved_exact"}])
    app.processEvents()
    assert not mv.btn_approve_all.isVisible() and not mv.btn_approve_selected.isVisible()
    for lang in ("tr", "en", "fr"):
        assert "K0" not in t("suggestions_pending", lang, count=2)
    win.close()


# ------------------------------------------------------------------ 5. correct-cells dialog


def test_correct_cells_dialog_has_no_empty_status_strip(app: QApplication) -> None:
    cells = [{"source_row": 8, "source_col": 2, "value": "12,5x", "original": "12,5x", "type": "str"}]
    dlg = CorrectCellsDialog(cells, "en")
    dlg.show()
    app.processEvents()
    assert dlg.lbl_status.isVisible() and dlg.lbl_status.text()          # a real message is still shown
    dlg.set_replacement(0, "number", "12.5")
    dlg.ed_reason.setText("confirmed with the data owner")
    app.processEvents()
    assert dlg.is_valid() and dlg.lbl_status.text() == "" and not dlg.lbl_status.isVisible()
    dlg.close()


# ------------------------------------------------------------------ 6 + 7. preflight layout


def test_stale_sentence_is_shown_once_and_issue_list_keeps_room(tmp_path: Path, app: QApplication) -> None:
    src = _write(tmp_path / "s.xlsx", [["KEY", "TUTAR"], ["a", 123456789012.34], ["b", 5]])
    win = _window(tmp_path, app, "tr")
    _prepare(win, src, tmp_path / "o.xlsx")
    win.view_filters.cmb_amount.setCurrentIndex(win.view_filters.cmb_amount.findData(2))
    win.navigate_to("transfer", step=2)
    win.run_preflight()
    app.processEvents()
    vp = win.view_preflight
    assert vp.card_review.isVisible()                                      # K11 large claim warning is open
    assert vp.scroll.minimumHeight() >= 160 and vp.scroll.height() >= 160
    assert not vp.bulk_row.isVisible()                                     # one warning: no duplicate reason field
    win.view_filters.ed_tol.setText("0.05")
    app.processEvents()
    assert vp.is_stale
    sentence = t("preflight_stale", "tr")
    visible = [w.text() for w in vp.findChildren(QLabel) if w.isVisible() and w.text() == sentence]
    assert visible == [sentence]
    win.close()


# ------------------------------------------------------------------ 8. localized control findings


_SAMPLES = {
    "K11_LARGE_CLAIM": "Amount 123456789012.34 >= 5000000.",
    "K11_BENFORD_MAD": "Benford 1st-digit MAD 0.0312 > 0.015.",
    "K11_Z_ANOMALY": "Monthly total z-score 4.20 > 3.0.",
    "K06_UNPROTECTED_ID": "Leading-zero or 16+ digit identifier lacks preserve_text_code.",
    "K06_NUMERIC_LONG_ID": "16+ digit integer risks IEEE-754 precision loss.",
    "K09_KEY_COLLISION": "Duplicate key ('a', 1).",
    "K09_BLANK_KEY": "Blank key field.",
    "K09_EXACT_DUP_ROW": "Exact duplicate row within batch.",
    "K18_INVALID_CURRENCY": "Invalid ISO-4217 code 'XYZ'.",
    "K18_MIXED_CURRENCIES": "Mixed currencies ['EUR', 'USD'] blocked by policy.",
    "K19_PARSE_FAILURE": "Invalid numeric amount 'x' in col 2.",
    "K19_FORBIDDEN_AMOUNT_TYPE": "Boolean/Date/Error cell True in amount col 2.",
    "K10_OUT_OF_BOUNDS": "Date 2099-01-01 outside [1990, 2027-03-31].",
    "K08_REPORT_BEFORE_LOSS": "Report date 2026-01-01 < loss date 2026-02-01.",
    "K04_BLANK_MANDATORY": "3 blank cell(s) in mandatory target column 2.",
    "K05_TEXT_AS_NUMBER": "2 number(s) stored as text in source column 2 for number target column 2; choose how to store them.",
    "K05_TEXT_AS_DATE": "4 date(s) stored as text in source column 3 for date target column 3; choose how to store them.",
    "K05_TYPE_DATE": "5 value(s) in source column 3 are not a valid date for target column 3.",
}
_ENGLISH_FRAGMENTS = ("Amount ", "Benford 1st", "z-score", "Leading-zero", "Duplicate key", "Blank key", "Invalid ISO",
                      "Mixed currencies", "Invalid numeric", "outside [", "Report date", "stored as text", "blank cell(s)")


@pytest.mark.parametrize("code", sorted(_SAMPLES))
def test_generic_finding_bodies_are_localized_with_their_numbers(code: str) -> None:
    finding = {"code": code, "message": _SAMPLES[code], "row_ref": 2, "col_ref": "2"}
    texts = {lang: localize_finding(finding, lang, count=3) for lang in ("tr", "en", "fr")}
    assert all(texts.values()), code
    assert len(set(texts.values())) == 3                                   # genuinely translated, not the same string
    for lang in ("tr", "fr"):
        assert not any(fragment in texts[lang] for fragment in _ENGLISH_FRAGMENTS), (code, texts[lang])
    assert "{" not in texts["tr"] and "—" not in texts["tr"], texts["tr"]     # every placeholder was filled
    if code == "K11_LARGE_CLAIM":
        assert "5000000" in texts["tr"] and "123456789012.34" in texts["tr"] and ">=" not in texts["tr"]
    if code == "K18_INVALID_CURRENCY":
        assert "XYZ" in texts["en"] and "'" not in texts["en"]
    if code == "K10_OUT_OF_BOUNDS":
        assert "2099-01-01" in texts["en"] and "2027-03-31" in texts["en"]
    if code == "K04_BLANK_MANDATORY":
        assert texts["en"].startswith("3 blank")
    assert localize_finding({"code": "K99_UNKNOWN", "message": "x"}, "tr") is None


def test_unknown_codes_fall_back_to_the_engine_text_and_k11_issue_hides_it_as_detail() -> None:
    assert localize_findings([{"code": "K99_X", "message": "raw engine text"}], "tr") == "raw engine text"
    result = {"transaction": {"plan": {"column_mappings": []}}, "evaluation": {"results": [
        {"control_id": "K11", "status": "WARN", "na_justification": None, "evidence_hash": "e" * 64, "metrics": {},
         "findings": [{"code": "K11_LARGE_CLAIM", "message": _SAMPLES["K11_LARGE_CLAIM"], "row_ref": 2, "col_ref": None}]}]}}
    issue = build_resolution(result, {}, "tr").issues[0]
    assert "Amount" not in issue.body and "büyük hasar" in issue.body and "5000000" in issue.body
    assert issue.detail == _SAMPLES["K11_LARGE_CLAIM"]                     # engine text kept as technical detail only


def test_warning_review_detail_is_localized_but_tooltip_keeps_engine_text(tmp_path: Path, app: QApplication) -> None:
    src = _write(tmp_path / "s.xlsx", [["KEY", "TUTAR"], ["a", 123456789012.34]])
    win = _window(tmp_path, app, "tr")
    _prepare(win, src, tmp_path / "o.xlsx")
    win.view_filters.cmb_amount.setCurrentIndex(win.view_filters.cmb_amount.findData(2))
    win.run_preflight()
    vp = win.view_preflight
    chk, _reason = vp._ack_rows["K11"]
    details = " ".join(w.text() for w in vp.card_review.findChildren(QLabel))
    assert "büyük hasar" in details and "Amount" not in details
    assert "Amount 123456789012.34" in chk.toolTip()
    win.close()


# ------------------------------------------------------------------ 8/13. K05 text stored as number/date


def _typed_master(path: Path) -> Path:
    return _write(path, [["KEY", "TUTAR", "TARIH"], ["k", Decimal("1.5"), dt.date(2026, 1, 1)]], sheet="Ana")


def test_text_stored_as_number_or_date_is_a_reviewable_warning_with_interpretation_actions(tmp_path: Path, app: QApplication) -> None:
    src = _write(tmp_path / "s.xlsx", [["KEY", "TUTAR", "TARIH"], ["a", "15", "2026-01-31"], ["b", "7.25", "2026-02-28"]])
    win = _window(tmp_path, app, "en")
    _prepare(win, src, _typed_master(tmp_path / "m.xlsx"), mode="preserve_update")
    win.navigate_to("transfer", step=2)
    win.run_preflight()
    vp = win.view_preflight
    num = vp.find_issue(kind="text_as_type", column=2)
    date = vp.find_issue(kind="text_as_type", column=3)
    assert num is not None and date is not None
    assert num.severity == "review" and num.action == "text_as_decimal" and num.actions == ["keep_text"]
    assert date.action == "text_as_date"
    assert "Decimal" in vp.primary_button(num).text() and "Date" in vp.primary_button(date).text()
    assert "stored as text" in num.body and "K05" not in num.title + num.body
    assert win.state["last_tx_id"] and vp.pending_warning_count() == 1     # still a warning the operator must resolve/review

    runs = win.preflight_run_count
    vp.trigger(num)                                                          # primary action: interpret as Decimal
    vp.trigger(date)                                                         # primary action: interpret as Date
    types = {m["source_col_index"]: m.get("expected_data_type") for m in win.state["mappings"]}
    assert types[2] == "decimal" and types[3] == "date"
    assert vp.is_stale and win.preflight_run_count == runs                   # draft edit only, never auto-run
    win.run_preflight()
    assert vp.find_issue(kind="text_as_type") is None
    assert win.engine.get_transaction(win.state["last_tx_id"])["state"] == "PREFLIGHT_PASSED"
    win.run_transfer("ONAYLIYORUM")
    out = openpyxl.load_workbook(tmp_path / "m.xlsx")["Ana"]
    assert out["B3"].value == 15 and not isinstance(out["B3"].value, str)
    assert out["C3"].value == dt.datetime(2026, 1, 31)
    win.close()


def test_keep_as_text_alternative_stores_text_and_clears_the_warning(tmp_path: Path, app: QApplication) -> None:
    src = _write(tmp_path / "s.xlsx", [["KEY", "TUTAR", "TARIH"], ["a", "15", "2026-01-31"]])
    win = _window(tmp_path, app, "en")
    _prepare(win, src, _typed_master(tmp_path / "m.xlsx"), mode="preserve_update")
    win.run_preflight()
    vp = win.view_preflight
    vp.trigger(vp.find_issue(kind="text_as_type", column=2), "keep_text")
    vp.trigger(vp.find_issue(kind="text_as_type", column=3), "keep_text")
    assert {m["source_col_index"]: m.get("expected_data_type") for m in win.state["mappings"]}[2] == "text"
    win.run_preflight()
    assert vp.find_issue(kind="text_as_type") is None
    win.close()


# ------------------------------------------------------------------ 9. preview formatting


def test_preview_shows_integral_floats_without_a_trailing_zero() -> None:
    model = MatrixTableModel(["a"], [[1.0], [2.5], [-3.0], [7], ["1.0"], [None], [1e20], [True]])
    shown = [model.data(model.index(r, 0)) for r in range(model.rowCount())]
    assert shown == ["1", "2.5", "-3", "7", "1.0", "", "1e+20", "True"]    # text and huge values are untouched


# ------------------------------------------------------------------ 11. guide overlay


def test_guide_is_opt_in_closes_with_escape_and_only_masks_its_card(tmp_path: Path, app: QApplication) -> None:
    win = _window(tmp_path, app)
    tour = win.guided_tour
    assert not tour.isVisible()                                            # never starts by itself
    win.start_guided_tour()
    app.processEvents()
    assert tour.isVisible()
    mask = tour.mask()
    assert mask.contains(tour.card.geometry().center())                   # the card takes clicks
    outside = QPoint(tour.width() - 3, tour.height() - 3)
    assert not tour.card.geometry().contains(outside) and not mask.contains(outside)   # everything else is click-through
    QTest.keyClick(win, Qt.Key.Key_Escape)
    app.processEvents()
    assert not tour.isVisible()
    assert win.is_guide_dismissed()
    win.start_guided_tour()
    QTest.keyClick(tour, Qt.Key.Key_Escape)                                # also when the overlay itself has the focus
    assert not tour.isVisible()
    win.close()


# ------------------------------------------------------------------ 12. theme switch


def test_theme_is_applied_once_at_application_level_with_lazy_mapping_widgets(tmp_path: Path, app: QApplication) -> None:
    columns = [f"C{i}" for i in range(60)]
    src = _write(tmp_path / "s.xlsx", [columns, list(range(60))])
    win = _window(tmp_path, app)
    _prepare(win, src, tmp_path / "o.xlsx")
    win.navigate_to("transfer", step=1)
    app.processEvents()
    assert len(win.state["mappings"]) == 60
    created = len(win.view_mapping.findChildren(QComboBox))
    assert created < 60 * 4                                                # combos exist only near the visible rows
    last = win.view_mapping.source_combo(59)                              # ...but any row is reachable on demand
    assert last.currentText().endswith("C59")
    win.set_theme("dark")
    assert win.styleSheet() == "" and app.styleSheet() == win_stylesheet("dark")
    win.set_theme("light")
    assert win.styleSheet() == "" and app.styleSheet() == win_stylesheet("light")
    win.close()


def win_stylesheet(theme: str) -> str:
    from reconcilia_studio.ui.theme import get_stylesheet

    return get_stylesheet(theme)

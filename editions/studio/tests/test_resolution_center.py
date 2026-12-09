"""Resolution Center: unified issue list, draft-only actions, cell corrections, output-file safety and reports."""
from __future__ import annotations

import os
import string
from decimal import Decimal
from pathlib import Path

os.environ.setdefault("QT_QPA_PLATFORM", "offscreen")

import openpyxl
import pytest
from PySide6.QtWidgets import QApplication

from reconcilia_studio.core.canonical import sha256_file
from reconcilia_studio.core.reporting import format_report_csv, format_report_text, report_from_transaction
from reconcilia_studio.i18n import messages
from reconcilia_studio.tx.excel_writer import generate_excel_workbook
from reconcilia_studio.ui.main_window import MainWindow
from reconcilia_studio.ui.resolution import build_resolution, unique_output_path
from reconcilia_studio.ui.views.resolution_dialogs import CorrectCellsDialog, InterpretColumnDialog


@pytest.fixture()
def app() -> QApplication:
    return QApplication.instance() or QApplication([])


def _make_window(tmp_path: Path, app: QApplication) -> MainWindow:
    win = MainWindow(workspace=tmp_path / ".reconcilia", lang="en", theme="light")
    win.navigate_to("transfer", step=2)
    win.show()
    app.processEvents()
    return win


def _source(path: Path, rows: list[list]) -> Path:
    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = "Data"
    ws.append(["KEY", "TUTAR"])
    for row in rows:
        ws.append(row)
    wb.save(path)
    return path


def _prepare(win: MainWindow, src: Path, tgt: Path, amount: bool = True, mode: str = "generate") -> None:
    win.view_sources.set_source_path(str(src))
    win.view_sources.set_target_path(str(tgt))
    win.view_sources.cmb_mode.setCurrentIndex(win.view_sources.cmb_mode.findData(mode))
    win.run_inspect()
    if amount:
        win.view_filters.cmb_amount.setCurrentIndex(win.view_filters.cmb_amount.findData(2))


def _auto_dialog(monkeypatch: pytest.MonkeyPatch, **choices) -> list:
    seen: list = []

    def fake(_self: MainWindow, dlg) -> bool:
        seen.append(dlg)
        if isinstance(dlg, InterpretColumnDialog) and choices.get("interpret"):
            dlg.select(choices["interpret"])
            return True
        if isinstance(dlg, CorrectCellsDialog) and choices.get("corrections"):
            for row, kind, value in choices["corrections"]:
                dlg.set_replacement(row, kind, value)
            dlg.ed_reason.setText("confirmed with data owner")
            return dlg.is_valid()
        return False

    monkeypatch.setattr(MainWindow, "_exec_dialog", fake)
    return seen


# ------------------------------------------------------------------ unified list


def test_unified_list_groups_deduplicates_and_hides_ids(tmp_path: Path, app: QApplication) -> None:
    src = _source(tmp_path / "src.xlsx", [["a", "12,5x"], ["b", 7]])
    win = _make_window(tmp_path, app)
    _prepare(win, src, tmp_path / "out.xlsx")
    win.run_preflight()
    vp = win.view_preflight
    assert not hasattr(vp, "diagnostic_banner")          # banner merged into the single list
    amount = [i for i in vp.issues if i.column == 2]
    assert len(amount) == 1                                # K07 + K19 for the same column collapse into one row
    issue = amount[0]
    assert issue.kind == "invalid_amount" and issue.severity == "correction"
    assert {"K07", "K19"} <= set(issue.controls)
    assert issue.action == "correct_cells"
    assert "C" not in issue.column_label.split(" · ")[0] and "TUTAR" in issue.location and "Sheet Data" in issue.location
    assert "K07" not in issue.title + issue.body and "K19" not in issue.title + issue.body   # ids only in tooltips
    frame = next(f for f in vp.findChildren(type(vp.card_review)) if f.property("issueKey") == issue.key)
    assert "K07" in frame.toolTip()
    # Passing / not-applicable controls live only in the collapsed Details section.
    assert vp.btn_details.isVisible() and not vp.btn_details.isChecked() and not vp.tbl_controls.isVisible()
    res = vp.resolution
    assert vp.model.rowCount() == res.passed + res.not_applicable
    assert all(row[2] in ("Passed", "Not applicable") for row in res.detail_rows)
    assert any(row[3] for row in res.detail_rows if row[2] == "Not applicable")   # NA reason present
    win.close()


def test_control_and_diagnostic_evidence_for_one_column_merge() -> None:
    result = {
        "transaction": {"source_sheet": "S", "plan": {"column_mappings": [
            {"source_col_index": 2, "source_header_normalized": "TUTAR", "target_col_index": 2,
             "target_header_normalized": "TUTAR"}]}},
        "evaluation": {"results": [
            {"control_id": "K05", "status": "BLOCK", "na_justification": None, "evidence_hash": "x" * 64,
             "findings": [{"code": "K05_TYPE_DECIMAL", "message": "m", "row_ref": 4, "col_ref": "2", "sample_value": "x"}],
             "metrics": {"columns": {"2": {"source_col": 2, "expected": "DECIMAL", "count": 3, "rows": [4, 7, 9], "detected": "str"}}}},
        ]},
        "diagnostics": [{
            "stage": "preflight", "severity": "blocking", "category": "invalid_decimal_values", "role": "source",
            "workbook_name": "w.xlsx", "worksheet_name": "S", "column_name": "TUTAR", "column_index": 2,
            "cell_refs": ["B4", "B7"], "affected_count": 2, "title_key": "diag_title_blocking_type",
            "summary_key": "diag_sum_invalid_decimal", "summary_params": {}, "recommended_actions": ["preserve_as_text", "review_cells"],
        }],
    }
    res = build_resolution(result, {"source_sheet": "S"}, "en")
    assert len(res.issues) == 1
    issue = res.issues[0]
    assert issue.kind == "diagnostic" and issue.finding is not None       # richer diagnostic text/actions win
    assert issue.count == 3 and issue.rows == [4, 7, 9]
    assert issue.action == "preserve_as_text" and "interpret" in issue.actions
    assert "B4, B7" in issue.location


# ------------------------------------------------------------------ K05 interpretation


def _typed_target(tmp_path: Path) -> Path:
    tgt = tmp_path / "master.xlsx"
    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = "Ana"
    ws.append(["KEY", "TUTAR"])
    ws.append(["k", Decimal("1.5")])
    wb.save(tgt)
    return tgt


def test_interpretation_sets_expected_type_and_marks_stale_without_running(tmp_path: Path, app: QApplication, monkeypatch) -> None:
    src = _source(tmp_path / "src.xlsx", [["a", "xyz"], ["b", 5]])
    win = _make_window(tmp_path, app)
    _prepare(win, src, _typed_target(tmp_path), amount=False, mode="preserve_update")
    win.run_preflight()
    vp = win.view_preflight
    issue = vp.find_issue(kind="type_conflict", column=2)
    assert issue is not None and issue.action == "interpret" and "correct_cells" in issue.actions
    assert issue.rows == [2] and "Excel row(s) 2" in issue.location

    # More than one plausible interpretation: nothing is preselected and OK stays disabled.
    dlg = InterpretColumnDialog("B · TUTAR", issue.payload["options"], issue.count, [(2, "xyz")], "en")
    assert dlg.selected_mode() is None and not dlg.buttons.button(dlg.buttons.StandardButton.Ok).isEnabled()
    assert dlg.tbl_samples.rowCount() == 1
    only_text = InterpretColumnDialog("B · TUTAR", ["text"], 1, [], "en")
    assert only_text.selected_mode() == "text"

    seen = _auto_dialog(monkeypatch, interpret="text")
    runs = win.preflight_run_count
    vp.trigger(issue)
    assert isinstance(seen[0], InterpretColumnDialog)
    assert seen[0].tbl_samples.item(0, 1).text() == "xyz"                      # sample comes from the local snapshot
    assert [m["expected_data_type"] for m in win.state["mappings"] if m["source_col_index"] == 2] == ["text"]
    assert vp.is_stale and win.preflight_run_count == runs                    # stale once, never auto-run
    assert "Results out of date" in vp.lbl_summary.text() and vp.issues       # old findings stay readable
    win.run_preflight()
    assert vp.find_issue(kind="type_conflict") is None
    assert win.preflight_run_count == runs + 1
    win.close()


# ------------------------------------------------------------------ cell corrections


def test_cell_correction_dialog_pending_apply_and_end_to_end_transfer(tmp_path: Path, app: QApplication, monkeypatch) -> None:
    src = _source(tmp_path / "src.xlsx", [["a", "12,5x"], ["b", 7]])
    before = sha256_file(src)
    tgt = tmp_path / "out.xlsx"
    win = _make_window(tmp_path, app)
    _prepare(win, src, tgt)
    win.run_preflight()
    vp = win.view_preflight
    assert win._last_preflight["manifest"] is None
    issue = vp.find_issue(kind="invalid_amount", column=2)
    cells, total = win.affected_cells_for(issue)
    assert total == 1 and [(c["source_row"], c["value"], c["type"]) for c in cells] == [(2, "12,5x", "str")]

    dlg = CorrectCellsDialog(cells, "en")
    assert not dlg.is_valid() and dlg.corrections() == []
    dlg.set_replacement(0, "number", "12,5x")
    assert "not a valid number" in dlg.tbl.item(0, dlg.COL_PROPOSED).text() and not dlg.is_valid()
    dlg.set_replacement(0, "number", "12.5")
    assert "12,5x" in dlg.tbl.item(0, dlg.COL_PROPOSED).text() and "12.5" in dlg.tbl.item(0, dlg.COL_PROPOSED).text()
    assert not dlg.is_valid()                                                    # reason still missing
    dlg.ed_reason.setText("ab")
    assert not dlg.is_valid()
    dlg.ed_reason.setText("typo confirmed with owner")
    assert dlg.is_valid()
    entry = dlg.corrections()[0]
    assert entry == {"source_row": 2, "source_col": 2, "original": cells[0]["original"],
                     "replacement": {"type": "number", "value": "12.5"}, "reason": "typo confirmed with owner"}
    dlg.reset()
    assert dlg.corrections() == [] and dlg.btn_undo.isEnabled()
    dlg.undo()
    assert len(dlg.corrections()) == 1
    dlg.tbl.selectRow(0)
    dlg.cmb_batch_type.setCurrentIndex(dlg.cmb_batch_type.findData("blank"))
    dlg.apply_to_selected()
    assert dlg.corrections()[0]["replacement"] == {"type": "blank", "value": None}

    # Through the window: staged as pending, applied once, stale once, never auto-preflight.
    _auto_dialog(monkeypatch, corrections=[(0, "number", "12.5")])
    runs = win.preflight_run_count
    vp.trigger(issue)
    assert win.state["cell_corrections"] == [] and not vp.is_stale
    assert vp.card_corrections.isVisible() and vp.btn_apply_corrections.isVisible()
    assert "1 correction(s) pending" in vp.lbl_corrections.text()
    vp.btn_apply_corrections.click()
    assert len(win.state["cell_corrections"]) == 1 and vp.is_stale and win.preflight_run_count == runs
    assert "1 correction(s) are part of the plan" in vp.lbl_corrections.text()
    win.run_preflight()
    assert win._last_preflight["manifest"], [(r["control_id"], r["findings"]) for r in
                                             win._last_preflight["evaluation"]["results"] if r["status"] == "BLOCK"]
    assert vp.find_issue(kind="invalid_amount") is None
    win.run_transfer("ONAYLIYORUM")
    assert win.view_transfer_ws.receipt_transaction["state"] == "COMMITTED_VERIFIED"
    assert openpyxl.load_workbook(tgt).active["B2"].value == 12.5
    assert sha256_file(src) == before                                            # source file never touched

    # Changing the source discards corrections (they quote cells of one specific sheet).
    win.state["cell_corrections"] = [entry]
    win.view_sources.set_source_path(str(_source(tmp_path / "other.xlsx", [["x", 1]])))
    assert win.state["cell_corrections"] == []
    win.close()


def test_pending_corrections_can_be_discarded_and_removed(tmp_path: Path, app: QApplication) -> None:
    win = _make_window(tmp_path, app)
    win.stage_corrections([{"source_row": 2, "source_col": 2, "original": "str:x",
                            "replacement": {"type": "text", "value": "y"}, "reason": "abc"}])
    assert win.view_preflight.card_corrections.isVisible()
    win.view_preflight.btn_discard_corrections.click()
    assert not win.view_preflight.card_corrections.isVisible() and win.state["cell_corrections"] == []
    win.stage_corrections([{"source_row": 2, "source_col": 2, "original": "str:x",
                            "replacement": {"type": "text", "value": "y"}, "reason": "abc"}])
    win.apply_pending_corrections()
    assert win.view_preflight.btn_remove_corrections.isVisible()
    win.view_preflight.btn_remove_corrections.click()
    assert win.state["cell_corrections"] == [] and not win.view_preflight.card_corrections.isVisible()
    win.close()


# ------------------------------------------------------------------ output file safety


def test_unique_output_path_never_returns_an_existing_file(tmp_path: Path) -> None:
    (tmp_path / "out.xlsx").write_bytes(b"x")
    (tmp_path / "out_2.xlsx").write_bytes(b"x")
    assert unique_output_path(tmp_path / "out.xlsx") == tmp_path / "out_3.xlsx"
    assert unique_output_path(tmp_path / "fresh.xlsx") == tmp_path / "fresh.xlsx"
    (tmp_path / "master.xlsm").write_bytes(b"x")
    assert unique_output_path(tmp_path / "master.xlsm") == tmp_path / "master_2.xlsx"
    assert unique_output_path(tmp_path / "a_7.xlsx", exists=lambda p: Path(p).name == "a_7.xlsx") == tmp_path / "a_8.xlsx"


def test_target_exists_action_proposes_new_name_and_never_overwrites(tmp_path: Path, app: QApplication) -> None:
    src = _source(tmp_path / "src.xlsx", [["a", 1], ["b", 2]])
    tgt = tmp_path / "out.xlsx"
    tgt.write_bytes(b"existing workbook bytes")
    win = _make_window(tmp_path, app)
    _prepare(win, src, tgt, amount=False)
    win.run_preflight()
    issue = win.view_preflight.find_issue(kind="target_exists")
    assert issue is not None and issue.action == "new_output" and issue.category == "output"
    assert win.view_sources.ed_target.text() == str(tgt)                          # nothing changes before the click
    win.view_preflight.primary_button(issue).click()
    new = Path(win.view_sources.ed_target.text())
    assert new == tmp_path / "out_2.xlsx" and not new.exists()
    assert tgt.read_bytes() == b"existing workbook bytes"
    assert win.view_preflight.is_stale
    win.run_preflight()
    assert win.view_preflight.find_issue(kind="target_exists") is None and win._last_preflight["manifest"]
    win.close()


def test_generate_mode_proposes_unique_name_for_an_existing_output(tmp_path: Path, app: QApplication) -> None:
    src = _source(tmp_path / "src.xlsx", [["a", 1]])
    tgt = _typed_target(tmp_path)
    win = _make_window(tmp_path, app)
    _prepare(win, src, tgt, amount=False, mode="preserve_update")
    win.view_sources.cmb_mode.setCurrentIndex(win.view_sources.cmb_mode.findData("generate"))
    assert Path(win.view_sources.ed_target.text()) == tmp_path / "master_2.xlsx"
    assert "already exists" in win.view_sources.lbl_mode_hint.text()
    labels = [win.view_sources.cmb_mode.itemText(i) for i in range(win.view_sources.cmb_mode.count())]
    assert labels == ["Create new workbook", "Append to existing sheet"]
    win.close()


def test_transfer_confirmation_states_mode_file_sheet_rows_and_consequence(tmp_path: Path, app: QApplication) -> None:
    src = _source(tmp_path / "src.xlsx", [["a", 1], ["b", 2]])
    win = _make_window(tmp_path, app)
    _prepare(win, src, tmp_path / "fresh.xlsx", amount=False)
    win.run_preflight()
    text = win.transfer_confirmation_text(win._last_preflight, warnings=2)
    assert "Create new workbook" in text and "fresh.xlsx" in text and "Expected rows: 2" in text
    assert "A new file will be created" in text and "Acknowledged warnings: 2" in text
    pre = dict(win._last_preflight)
    pre["transaction"] = {**pre["transaction"], "studio_mode": "preserve_update"}
    update = win.transfer_confirmation_text(pre)
    assert "Append to existing sheet" in update and "a verified backup is kept" in update
    win.close()


# ------------------------------------------------------------------ K17


def test_k17_alternative_switches_to_new_workbook_only_on_click(tmp_path: Path, app: QApplication) -> None:
    src = _source(tmp_path / "src.xlsx", [["a", 1], ["b", 2]])
    master = _typed_target(tmp_path)
    wb = openpyxl.load_workbook(master)
    wb["Ana"].protection.sheet = True
    wb.save(master)
    before = sha256_file(master)
    win = _make_window(tmp_path, app)
    _prepare(win, src, master, amount=False, mode="preserve_update")
    win.run_preflight()
    vp = win.view_preflight
    issue = vp.find_issue(kind="capability")
    assert issue is not None and issue.severity == "cannot" and issue.action == "write_new_output"
    assert "Sheet protection" in issue.body and "protected" in issue.body
    assert "master workbook will NOT be updated" in vp.primary_button(issue).text()
    assert "excel_edition" not in issue.actions and "Excel edition" in issue.body
    assert win.state["studio_mode"] == "preserve_update" and win.view_sources.ed_target.text() == str(master)
    vp.primary_button(issue).click()
    assert win.state["studio_mode"] == "generate"
    assert Path(win.view_sources.ed_target.text()) == tmp_path / "master_2.xlsx"
    assert not (tmp_path / "master_2.xlsx").exists() and sha256_file(master) == before
    assert vp.is_stale
    win.run_preflight()
    assert win._last_preflight["manifest"] and vp.find_issue(kind="capability") is None
    win.close()


def test_k17_feature_names_are_localized() -> None:
    result = {
        "transaction": {"target_sheet": "Ana", "capability": {"items": [
            {"code": "K17_SHEET_PROTECTED", "severity": "block", "feature": "sheet_protection", "detail": "Ana"}]}},
        "evaluation": {"results": [{"control_id": "K17", "status": "BLOCK", "na_justification": None,
                                    "evidence_hash": "e" * 64, "findings": [], "metrics": {}}]},
    }
    texts = {lang: build_resolution(result, {}, lang).issues[0].body for lang in ("tr", "en", "fr")}
    assert "Sayfa koruması" in texts["tr"] and "Sheet protection" in texts["en"] and "Protection de feuille" in texts["fr"]


# ------------------------------------------------------------------ amount suggestion


def test_amount_suggestion_is_not_applied_until_the_operator_clicks_use(tmp_path: Path, app: QApplication) -> None:
    src = _source(tmp_path / "src.xlsx", [["a", 1.5], ["b", 2]])
    win = _make_window(tmp_path, app)
    _prepare(win, src, tmp_path / "fresh.xlsx", amount=False)
    fv = win.view_filters
    assert fv.amount_suggestion == 2 and fv.selected_amount_index() is None
    assert "Suggested: B · TUTAR" in fv.lbl_amount_suggestion.text()
    assert fv.lbl_amount_note.text() == "No amount column selected — record verification still required"
    win.run_preflight()
    pre = win._last_preflight
    assert pre["transaction"]["plan"]["control_roles"]["amount_cols"] == []
    assert pre["transaction"]["preflight_summary"]["financial_reconciliation"] == "not_configured"
    assert "No amount column selected" in win.view_preflight.lbl_reconciliation.text()
    fv.btn_use_amount.click()
    assert fv.selected_amount_index() == 2 and win.view_preflight.is_stale
    win.close()


def test_k07_role_unmapped_issue_navigates_to_the_amount_selector(app: QApplication) -> None:
    result = {
        "transaction": {}, "evaluation": {"results": [
            {"control_id": "K07", "status": "BLOCK", "na_justification": None, "evidence_hash": "a" * 64, "metrics": {},
             "findings": [{"code": "K07_ROLE_UNMAPPED", "message": "m", "row_ref": None, "col_ref": "5", "sample_value": None}]}]},
    }
    issue = build_resolution(result, {}, "en").issues[0]
    assert issue.kind == "role_unmapped" and issue.action == "choose_amount" and "open_mapping" in issue.actions


def test_most_severe_issues_are_listed_first_regardless_of_category() -> None:
    """A K17 'cannot safely transfer' item (category workbook) must not sit below review notes of an earlier category."""
    result = {
        "transaction": {"source_sheet": "S", "target_sheet": "Ana", "capability": {"items": [
            {"code": "K17_SHEET_PROTECTED", "severity": "block", "feature": "sheet_protection", "detail": "Ana"}]},
            "plan": {"column_mappings": [{"source_col_index": 2, "source_header_normalized": "X",
                                          "target_col_index": 2, "target_header_normalized": "X"}]}},
        "evaluation": {"results": [
            {"control_id": "K17", "status": "BLOCK", "na_justification": None, "evidence_hash": "e" * 64, "findings": [],
             "metrics": {}},
            {"control_id": "K05", "status": "BLOCK", "na_justification": None, "evidence_hash": "f" * 64,
             "findings": [{"code": "K05_TYPE_DECIMAL", "message": "m", "row_ref": 4, "col_ref": "2", "sample_value": "x"}],
             "metrics": {"columns": {"2": {"source_col": 2, "expected": "DECIMAL", "count": 1, "rows": [4]}}}},
        ]},
        "diagnostics": [{
            "stage": "preflight", "severity": "warning", "category": "duplicate_header", "role": "source",
            "workbook_name": "w.xlsx", "worksheet_name": "S", "column_name": "partner", "column_index": 3,
            "cell_refs": ["C1"], "affected_count": 1, "title_key": "diag_title_irregular_headers",
            "summary_key": "diag_sum_dup_headers", "summary_params": {}, "recommended_actions": [],
        }],
    }
    issues = build_resolution(result, {"source_sheet": "S"}, "en").issues
    assert [i.severity for i in issues] == ["cannot", "correction", "review"], [(i.kind, i.severity) for i in issues]
    assert issues[0].kind == "capability" and issues[0].action == "write_new_output"


# ------------------------------------------------------------------ reports


def _failed_transaction_report(tmp_path: Path) -> tuple[dict, str, str]:
    from reconcilia_studio.core.profiles import build_mapping_plan, suggest_column_mappings
    from reconcilia_studio.tx.engine import ReconciliaTxEngine
    from reconcilia_studio.tx.engine import TransactionError

    secret_src, secret_bad = "7654.32", "8765.43"
    src = tmp_path / "src.xlsx"
    generate_excel_workbook(src, "Data", ["KEY", "TUTAR"], [["k1", Decimal(secret_src)]], amount_target_cols=[2])
    engine = ReconciliaTxEngine(tmp_path / ".ws")
    tgt = tmp_path / "out.xlsx"
    maps = suggest_column_mappings(["KEY", "TUTAR"], ["KEY", "TUTAR"])
    plan = build_mapping_plan("11111111-1111-4111-8111-111111111111", "22222222-2222-4222-8222-222222222222",
                              "append_sheet_bottom", maps, control_roles={"amount_cols": [2]},
                              period_semantics={"accounting_period": "2026-09"})
    pre = engine.run_preflight(src, tgt, plan, studio_mode="generate")
    tx_id = pre["transaction"]["transaction_id"]

    def tamper(stage: str) -> None:
        if stage == "after_write_before_verify":
            generate_excel_workbook(tgt, "Data", ["KEY", "TUTAR"], [["k1", Decimal(secret_bad)]], amount_target_cols=[2])

    with pytest.raises(TransactionError):
        engine.execute_transfer(tx_id, fault_injector=tamper)
    tx = engine.get_transaction(tx_id)
    return report_from_transaction(tx), secret_src, secret_bad


def test_failed_report_has_failure_section_and_never_prints_values(tmp_path: Path) -> None:
    report, secret_src, secret_bad = _failed_transaction_report(tmp_path)
    assert report["failed"] is True and report["rows"]["written"] == 0
    for lang, heading, nothing in (("en", "Failure details", "Attempted"), ("tr", "Başarısızlık ayrıntısı", "Denenen"),
                                   ("fr", "Détails de l’échec", "Tentées")):
        for text in (format_report_text(report, lang), format_report_csv(report, lang)):
            assert heading in text and nothing in text
            assert secret_src not in text and secret_bad not in text and "7654" not in text and "8765" not in text
    text = format_report_text(report, "en")
    assert "Failed, restored and verified" in text or "Recovery required" in text
    assert "Failed stage" in text or "Root cause" in text
    assert "Next step" in text and "Root cause: " in text and "Root cause: —" not in text
    assert "No amount column selected" not in text            # an amount role was configured in this plan
    assert "No measured amount evidence" not in text


def test_report_never_prints_coverage_and_states_missing_amount_role() -> None:
    report = {
        "transaction_id": "t", "outcome": "COMMITTED_VERIFIED", "source": {"file": "s.xlsx", "sheet": "S"},
        "target": {"file": "o.xlsx", "sheet": "Ana", "mode": "generate"},
        "rows": {"read": 5, "excluded_by_filters": 1, "eligible": 4, "planned": 4, "written": 4, "verified": 4},
        "amounts": [], "currencies_observed": [], "tolerance": "0.01",
        "preflight": {"counts_by_status": {"PASS": 20, "WARN": 1, "NOT_APPLICABLE": 9}, "weighted_coverage_pct": 83.3},
        "verification": {"cells_expected": 8, "cells_matched": 8, "rows_expected": 4, "rows_found": 4, "mismatch_count": 0},
    }
    for lang in ("tr", "en", "fr"):
        for text in (format_report_text(report, lang), format_report_csv(report, lang)):
            assert "83.3" not in text and "%" not in text
            assert "—" in text
    en = format_report_text(report, "en")
    assert "Transfer verified" in en and "Create new workbook" in en
    assert "No amount column selected — record verification still required" in en
    assert "Verified cells: 8 of 8 matched" in en
    assert "Passed 20 · Warning 1 · Not applicable 9" in en
    assert "Unavailable" not in en and "No measured amount evidence" not in en


def test_failed_receipt_can_be_exported_even_without_a_stored_report(tmp_path: Path, app: QApplication) -> None:
    win = _make_window(tmp_path, app)
    ws = win.view_transfer_ws
    tx = {
        "transaction_id": "abcdef12-0000", "state": "ROLLED_BACK_VERIFIED", "written_rows": 4, "target_path": "target.xlsx",
        "plan": {"column_mappings": []},
        "failure": {"stage": "verify", "kind": "verification_failed", "outcome": "ROLLED_BACK_VERIFIED",
                    "target_restored": True, "new_output_removed": False, "controls": {"K24": "BLOCK"}, "mismatch_count": 1,
                    "mismatches": [{"cell": "C5", "column_letter": "C", "header": "PARTNER_NO",
                                    "expected_kind": "text", "actual_kind": "number", "category": "type"}]},
    }
    ws.update_receipt({"transaction": tx})
    for fmt in ("txt", "csv", "xlsx", "json"):
        assert ws._export_actions[fmt].isEnabled() or fmt == "json"
    out = ws.export_report("txt", tmp_path / "failed.txt")
    text = out.read_text(encoding="utf-8")
    assert "Failure details" in text and "cell C5, column PARTNER_NO: expected text, found number" in text
    assert "Failed controls: K24 BLOCK" in text
    win.close()


# ------------------------------------------------------------------ language / staleness


def test_new_message_keys_exist_in_three_languages_with_matching_placeholders() -> None:
    fmt = string.Formatter()
    prefixes = ("res_", "cap_", "rpt_", "amount_s", "amount_u", "mode_", "transfer_conf", "tgt_renamed")
    checked = 0
    for key, values in messages._CATALOG.items():
        if not key.startswith(prefixes):
            continue
        checked += 1
        assert len(values) == 3 and all(v.strip() for v in values), key
        fields = [{f for _, f, _, _ in fmt.parse(v) if f} for v in values]
        assert fields[0] == fields[1] == fields[2], key
    assert checked > 100


def test_stale_results_stay_readable_and_are_labelled(tmp_path: Path, app: QApplication) -> None:
    src = _source(tmp_path / "src.xlsx", [["a", "12,5x"], ["b", 7]])
    win = _make_window(tmp_path, app)
    _prepare(win, src, tmp_path / "out.xlsx")
    win.run_preflight()
    vp = win.view_preflight
    count = len(vp.issues)
    assert count >= 1 and "Results out of date" not in vp.lbl_summary.text()
    win.view_filters.ed_tol.setText("0.05")
    assert vp.is_stale and vp.lbl_stale.isVisible()
    assert "Results out of date" in vp.lbl_summary.text() and len(vp.issues) == count
    win.close()

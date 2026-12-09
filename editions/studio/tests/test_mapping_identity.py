"""Physical-column identity in the mapping UI: duplicate headers, free source/target correspondence,
column-scoped overrides, financial-role binding and profile rebind (synthetic headers only)."""
from __future__ import annotations

import copy
import os
from pathlib import Path
from typing import Any

import pytest

os.environ.setdefault("QT_QPA_PLATFORM", "offscreen")

from PySide6.QtWidgets import QApplication

from reconcilia_studio.core.profiles import make_company_profile, suggest_column_mappings
from reconcilia_studio.core.sets import SetValidationError
from reconcilia_studio.ui.column_refs import find_mapping_issues
from reconcilia_studio.ui.main_window import MainWindow

HEADERS = ["ID", "partner", "TUTAR", "partner", "", "NOTE"]


@pytest.fixture()
def win(tmp_path: Path):
    app = QApplication.instance() or QApplication([])
    window = MainWindow(workspace=tmp_path / ".reconcilia", lang="en", theme="light")
    window.state["source_headers"] = list(HEADERS)
    window.state["source_path"] = "unused-src.xlsx"
    window.state["target_path"] = "unused-tgt.xlsx"
    window.state["source_sheet"] = "S"
    window.state["target_sheet"] = "T"
    window._apply_automap(list(HEADERS))
    app.processEvents()
    yield window
    window.close()
    app.processEvents()


def _combo_index(box, col_index: int) -> int:
    pos = box.findData(col_index)
    assert pos >= 0
    return pos


def test_duplicate_headers_have_distinct_letters_and_override_keys(win: MainWindow) -> None:
    mv = win.view_mapping
    rows = win.state["mappings"]
    assert [(m["source_col_index"], m["target_col_index"]) for m in rows if m["source_header_normalized"] == "PARTNER"] == [(2, 2), (4, 4)]
    p1 = next(i for i, m in enumerate(rows) if m["source_col_index"] == 2)
    p2 = next(i for i, m in enumerate(rows) if m["source_col_index"] == 4)
    assert mv.source_combo(p1).currentText() == "B · partner"
    assert mv.source_combo(p2).currentText() == "D · partner"
    assert mv.target_combo(p2).currentText() == "D · partner"
    # Every physical column is offered, including the blank-header one.
    labels = [mv.source_combo(p1).itemText(i) for i in range(mv.source_combo(p1).count())]
    assert "E · (blank)" in labels and len(labels) == len(HEADERS)
    assert "— not mapped —" in [mv.target_combo(p1).itemText(i) for i in range(mv.target_combo(p1).count())]

    mv.type_combo(p1).setCurrentIndex(mv.type_combo(p1).findData("text"))
    overrides = win.state["column_overrides"]
    assert overrides == {"col:2": "text"}  # not shared with the second `partner` column or by name
    assert rows[p1]["expected_data_type"] == "text"
    assert rows[p2].get("expected_data_type") is None
    mv.type_combo(p2).setCurrentIndex(mv.type_combo(p2).findData("date"))
    assert win.state["column_overrides"] == {"col:2": "text", "col:4": "date"}
    # Target interpretation is separate and uses the target physical form.
    mv.type_combo(p2, "target").setCurrentIndex(mv.type_combo(p2, "target").findData("decimal"))
    assert win.state["column_overrides"]["target::col:4"] == "decimal"
    assert rows[p1].get("expected_data_type") == "text"


def test_changing_one_row_leaves_other_rows_untouched_and_is_manual(win: MainWindow) -> None:
    mv = win.view_mapping
    rows = win.state["mappings"]
    before = copy.deepcopy(rows)
    assert len(rows) == 5  # the blank-header column is not auto-mapped
    mv.target_combo(1).setCurrentIndex(_combo_index(mv.target_combo(1), 6))  # row 1 now writes to column F
    rows = win.state["mappings"]
    assert rows[1]["target_col_index"] == 6 and rows[1]["approval_state"] == "approved_manual"
    assert rows[1]["target_header_normalized"] == "NOTE"
    for i in range(len(before)):
        if i != 1:
            assert rows[i] == before[i]
    # Column 6 is now claimed twice: inline message, marked row, plan not approvable.
    issues = find_mapping_issues(rows, len(HEADERS), len(HEADERS))
    assert {i.code for i in issues} == {"map_issue_dup_target"}
    assert not win.view_mapping.lbl_issues.isHidden()
    assert "F" in win.view_mapping.lbl_issues.text()
    assert set(win.view_mapping.row_issues) == {1, 4}
    with pytest.raises(SetValidationError):
        win._evaluate_preflight(
            dict(win.state), win.view_filters.collect_settings(), None, {"K7_TOLERANS": 0.01},
        )
    # Un-mapping the conflicting row removes it from the plan and clears the message.
    mv.target_combo(1).setCurrentIndex(0)
    assert len(win.state["mappings"]) == len(before) - 1
    assert win.view_mapping.lbl_issues.isHidden() or not win.view_mapping.row_issues
    assert not win.view_mapping.row_issues


def test_source_selector_and_add_mapping(win: MainWindow) -> None:
    mv = win.view_mapping
    # HEADERS has 6 columns; unmap column E (blank header is never auto-mapped) -> it is offered by Add mapping.
    offered = [mv.cmb_add_source.itemData(i) for i in range(mv.cmb_add_source.count())]
    assert offered == [5]
    mv.cmb_add_source.setCurrentIndex(0)
    mv.btn_add_mapping.click()
    added = win.state["mappings"][-1]
    assert added["source_col_index"] == 5 and added["target_col_index"] == 5
    assert added["approval_state"] == "approved_manual"
    # Re-point a source freely (row 0 now reads column C).
    mv.source_combo(0).setCurrentIndex(_combo_index(mv.source_combo(0), 3))
    assert win.state["mappings"][0]["source_col_index"] == 3
    assert win.state["mappings"][0]["source_header_normalized"] == "TUTAR"


def test_mapping_edit_marks_preflight_stale_without_running(win: MainWindow) -> None:
    runs = win.preflight_run_count
    before = win._input_revision()
    win.view_mapping.target_combo(0).setCurrentIndex(_combo_index(win.view_mapping.target_combo(0), 3))
    assert win._input_revision() != before
    assert win.preflight_run_count == runs


def test_diagnostic_action_scopes_to_physical_column(win: MainWindow) -> None:
    win._handle_diagnostic_action("preserve_as_text", {"column_index": 4, "column_name": "partner", "role": "source"})
    assert win.state["column_overrides"] == {"col:4": "text"}
    by_src = {m["source_col_index"]: m for m in win.state["mappings"]}
    assert by_src[4]["expected_data_type"] == "text"
    assert by_src[2].get("expected_data_type") is None  # same-named duplicate untouched
    win._handle_diagnostic_action("interpret_as_date", {"column_index": 4, "column_name": "partner", "role": "target"})
    assert win.state["column_overrides"] == {"col:4": "text", "target::col:4": "date"}
    assert by_src[4]["expected_data_type"] == "text"  # a target choice never changes the source mapping
    # No column index -> legacy name key (fallback only).
    win._handle_diagnostic_action("use_numeric_id", {"column_name": "NOTE", "role": "source"})
    assert win.state["column_overrides"]["NOTE"] == "numeric_id"


def _roles_mappings() -> list[dict[str, Any]]:
    base = {"transfer_mode": "value", "preserve_text_code": False, "approval_state": "approved_manual", "confidence_score": 1.0}
    return [
        {"source_col_index": 3, "source_header_normalized": "AMOUNT", "target_col_index": 1, "target_header_normalized": "AMOUNT", **base},
        {"source_col_index": 1, "source_header_normalized": "KEY", "target_col_index": 2, "target_header_normalized": "KEY", **base},
    ]


def test_role_binding_supports_reordered_mappings_and_rejects_unmapped(win: MainWindow) -> None:
    mappings = _roles_mappings()
    resolved = win._bind_set_roles({"key_cols": ["KEY"], "amount_cols": ["AMOUNT", 3], "currency_col": None}, mappings)
    assert resolved == {"key_cols": [1], "amount_cols": [3, 3]}  # SOURCE indices; source 3 -> target 1 is allowed
    with pytest.raises(SetValidationError):
        win._bind_set_roles({"amount_cols": [2]}, mappings)  # source column 2 is not mapped
    with pytest.raises(SetValidationError):
        win._bind_set_roles({"amount_cols": ["NOPE"]}, mappings)  # unknown header -> rebind, not a guess
    dup = mappings + [{**mappings[0], "source_col_index": 6, "target_col_index": 3}]
    with pytest.raises(SetValidationError):
        win._bind_set_roles({"amount_cols": ["AMOUNT"]}, dup)  # duplicated header -> rebind needed


def test_amount_selector_stores_source_index_and_suggests_single_match(win: MainWindow) -> None:
    fv = win.view_filters
    entries = [fv.cmb_amount.itemText(i) for i in range(fv.cmb_amount.count())]
    assert entries[0] == "No amount column (record verification only)"
    assert "C · TUTAR" in entries
    # Exactly one mapped header token-matches TUTAR: it is only offered ("Suggested ... Use"), never applied.
    assert fv.selected_amount_index() is None and fv.amount_suggestion == 3
    assert fv.collect_settings()["amount_col_index"] is None
    assert not fv.suggestion_row.isHidden() and "Suggested: C · TUTAR" in fv.lbl_amount_suggestion.text()
    assert fv.lbl_amount_note.text() == "No amount column selected — record verification still required"
    fv.btn_use_amount.click()
    assert fv.selected_amount_index() == 3 and fv.collect_settings()["amount_col_index"] == 3
    assert fv.suggestion_row.isHidden()
    fv.cmb_amount.setCurrentIndex(fv.cmb_amount.findData(1))
    assert fv.collect_settings()["amount_col_index"] == 1 and not fv.amount_suggested
    # Explicit "no amount column" shows the standard hint and is not re-suggested.
    fv.cmb_amount.setCurrentIndex(0)
    assert fv.collect_settings()["amount_col_index"] is None
    assert fv.lbl_amount_note.text() == "No amount column selected — record verification still required"
    win._apply_automap(list(HEADERS))
    assert fv.selected_amount_index() is None


def test_saved_amount_header_rebinds_by_header_never_silently(win: MainWindow) -> None:
    fv = win.view_filters
    fv.apply_profile({"control_roles": {"amount_cols": ["tutar"]}})
    assert fv.selected_amount_index() == 3 and fv.amount_rebind is None
    # Ambiguous (duplicate header) and missing headers -> inline rebind message, nothing selected.
    fv.apply_profile({"control_roles": {"amount_cols": ["partner"]}})
    assert fv.selected_amount_index() is None and fv.amount_rebind == "partner"
    assert "rebind needed" in fv.lbl_amount_note.text()
    fv.apply_profile({"control_roles": {"amount_cols": ["GONE"]}})
    assert fv.selected_amount_index() is None and fv.amount_rebind == "GONE"
    cfg = fv.collect_settings()
    assert cfg["amount_rebind"] == "GONE" and cfg["amount_col_index"] is None
    with pytest.raises(SetValidationError):
        win._evaluate_preflight(dict(win.state), cfg, None, {"K7_TOLERANS": 0.01})
    # An explicit operator choice resolves the rebind.
    fv.cmb_amount.setCurrentIndex(fv.cmb_amount.findData(3))
    assert fv.amount_rebind is None and fv.collect_settings()["amount_col_index"] == 3


def test_profile_with_missing_header_reports_rebind_instead_of_positional_guess(win: MainWindow) -> None:
    def pair(name: str) -> dict[str, str]:
        return {"source_header_normalized": name, "target_header_normalized": name}

    prof = make_company_profile("ACME", "ACME", [pair("NOTE"), pair("MISSING")], {})
    win.profiles.save_profile(prof)
    win.load_profile("ACME")
    mappings = win.state["mappings"]
    assert [(m["source_col_index"], m["target_col_index"]) for m in mappings] == [(6, 6)]  # by header, not by position
    notice = win.view_mapping.lbl_issues.text()
    assert not win.view_mapping.lbl_issues.isHidden() and "MISSING" in notice and "Rebind needed" in notice


def test_suggest_pairs_duplicate_headers_by_occurrence() -> None:
    maps = suggest_column_mappings(["partner", "x", "partner"], ["partner", "x", "partner"])
    assert [(m["source_col_index"], m["target_col_index"]) for m in maps] == [(1, 1), (2, 2), (3, 3)]

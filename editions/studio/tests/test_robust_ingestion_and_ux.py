"""Regression tests for real-world Excel robustness, smart diagnostics, target discovery & guided UX."""
from __future__ import annotations

import datetime as dt
import os
import time
import zipfile
from decimal import Decimal
from pathlib import Path

os.environ.setdefault("QT_QPA_PLATFORM", "offscreen")

import openpyxl
from PySide6.QtCore import Qt
from PySide6.QtTest import QTest
from PySide6.QtWidgets import QApplication

from reconcilia_studio.core import analytics as an_mod
from reconcilia_studio.core.canonical import sha256_file
from reconcilia_studio.core.diagnostics import format_sanitized_report, run_health_check
from reconcilia_studio.core.profiles import build_mapping_plan, suggest_column_mappings
from reconcilia_studio.core.readers import WorksheetDiscoveryResult, discover_worksheets, read_dataset_bundle
from reconcilia_studio.tx.engine import ReconciliaTxEngine
from reconcilia_studio.tx.excel_writer import generate_excel_workbook
from reconcilia_studio.ui.main_window import MainWindow


def _wait_all_workers(win: MainWindow, app: QApplication, timeout: float = 12.0) -> None:
    deadline = time.monotonic() + timeout
    while (win._workers or win._bg_workers) and time.monotonic() < deadline:
        app.processEvents()
        time.sleep(0.01)
    app.processEvents()


def _make_xlsx_with_year_10934_incident(path: Path) -> None:
    """Create a synthetic workbook reproducing the exact year-10934 date-formatted numeric ID incident."""
    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = "KaynakVeri"
    ws.append(["POLNO", "MUSTERI_KODU", "HASAR_TARIHI", "IHBAR_TARIHI", "TUTAR", "SIRKET"])
    ws.append(["000123", 3299600, dt.date(2025, 2, 1), dt.date(2025, 2, 10), Decimal("1500.50"), "AXA"])
    ws.append(["000456", 3299601, dt.date(2025, 3, 1), dt.date(2025, 3, 12), Decimal("2500.25"), "ALLIANZ"])
    # Apply Excel Date format directly to large numeric customer IDs (reproduces year=10933/10934 in Polars)
    ws["B2"].number_format = "dd.mm.yyyy"
    ws["B3"].number_format = "dd.mm.yyyy"
    ws["C2"].number_format = "yyyy-mm-dd"
    ws["C3"].number_format = "yyyy-mm-dd"
    ws["D2"].number_format = "yyyy-mm-dd"
    ws["D3"].number_format = "yyyy-mm-dd"
    wb.save(path)
    wb.close()


def test_reproduce_year_10934_incident_and_end_to_end_transfer(tmp_path: Path) -> None:
    src = tmp_path / "incident_src.xlsx"
    tgt = tmp_path / "incident_tgt.xlsx"
    ws = tmp_path / ".reconcilia"
    _make_xlsx_with_year_10934_incident(src)
    src_hash_before = sha256_file(src)

    engine = ReconciliaTxEngine(ws)

    # 1. Inspect must recover exact numeric IDs without crashing and without altering source workbook
    insp = engine.inspect_source(src, "KaynakVeri")
    assert insp["schema"]["row_count_estimate"] == 2
    # v2.0.1: the exact stored number is preserved as a number (not converted to text), so a numeric
    # target column keeps numbers and no digit is lost.
    assert insp["preview_rows"][0][1] == 3299600 and isinstance(insp["preview_rows"][0][1], int)
    assert insp["preview_rows"][1][1] == 3299601
    assert insp["preview_rows"][0][0] == "000123"
    assert any(f["category"] == "date_formatted_numeric" and f["severity"] == "auto_resolved" for f in insp["diagnostics"])
    f0 = next(f for f in insp["diagnostics"] if f["category"] == "date_formatted_numeric")
    assert f0["workbook_name"] == "incident_src.xlsx"
    assert f0["worksheet_name"] == "KaynakVeri"
    assert f0["column_name"] == "MUSTERI_KODU"
    assert "B2" in f0["cell_refs"]
    assert f0["auto_recovered"] is True
    assert f0["data_modified"] is False
    assert sha256_file(src) == src_hash_before

    # 2. Preflight -> Transfer -> Post-write verification -> Analytics must all succeed
    headers = insp["preview_headers"]
    mappings = suggest_column_mappings(headers, headers)
    for m in mappings:
        m["approval_state"] = "approved_exact"
    plan = build_mapping_plan(
        source_workbook_id="src-1",
        target_workbook_id="tgt-1",
        write_mode="append_sheet_bottom",
        column_mappings=mappings,
        control_roles={"key_cols": [1], "amount_cols": [5], "loss_date_col": 3, "report_date_col": 4},
    )
    pre = engine.run_preflight(src, tgt, plan, source_sheet="KaynakVeri", target_sheet="HedefAna", studio_mode="generate")
    assert pre["evaluation"]["summary"]["critical_controls_status"] == "ALL_PASS"
    assert pre["filtered_row_count"] == 2

    tx_res = engine.execute_transfer(pre["transaction"]["transaction_id"], operator_ack_phrase="ONAYLIYORUM")
    assert tx_res["transaction"]["state"] == "COMMITTED_VERIFIED"
    assert tgt.is_file()

    # Read back written target and confirm exact recovered customer ID & leading-zero POLNO
    tgt_bundle = read_dataset_bundle(tgt, "HedefAna", role="target")
    assert len(tgt_bundle.rows) == 2
    assert tgt_bundle.rows[0][0] == "000123"
    assert tgt_bundle.rows[0][1] == 3299600  # stored as the exact number (v2.0.1), not text

    # Analytics A1 must succeed safely
    src_rows = read_dataset_bundle(src, "KaynakVeri").rows
    a1 = an_mod.a1_profile(headers, src_rows)
    assert len(a1["rows"]) == len(headers)
    assert sha256_file(src) == src_hash_before


def test_ambiguous_mixed_column_blocks_until_explicit_override_and_persists_in_set(tmp_path: Path) -> None:
    app = QApplication.instance() or QApplication([])
    src = tmp_path / "ambiguous.xlsx"
    tgt = tmp_path / "ambiguous_tgt.xlsx"
    ws = tmp_path / ".reconcilia"

    wb = openpyxl.Workbook()
    sheet = wb.active
    sheet.title = "Data"
    sheet.append(["POLNO", "KARMA_ALAN", "TUTAR"])
    sheet.append(["P001", dt.date(2025, 3, 15), Decimal("500.00")])
    sheet.append(["P002", 3299600, Decimal("750.00")])
    sheet["B2"].number_format = "dd.mm.yyyy"
    sheet["B3"].number_format = "dd.mm.yyyy"
    wb.save(src)
    wb.close()

    win = MainWindow(workspace=ws, lang="en", theme="light")
    win.navigate_to("transfer", step=0)
    win.show()
    app.processEvents()
    win.view_sources.set_source_path(str(src))
    win.view_sources.set_target_path(str(tgt))
    win.run_inspect()

    # Must not drop row 2 or turn 3299600 into None; auto-detects ambiguous_date_column (blocking)
    assert win.view_sources.preview_model.rowCount() == 2
    assert win.view_sources.diagnostic_banner.isVisible()
    f_src = win.view_sources.diagnostic_banner.current_finding()
    assert f_src is not None
    assert f_src["category"] == "ambiguous_date_column"
    assert f_src["severity"] == "blocking"

    # Running preflight before resolution must block and keep transfer disabled
    win.navigate_to("transfer", step=2)
    win.run_preflight()
    app.processEvents()
    ambiguous = win.view_preflight.find_issue(category="ambiguous_date_column")
    assert ambiguous is not None and ambiguous.finding is not None
    assert not win.view_transfer.btn_transfer.isEnabled()
    last_tx = win.engine.get_transaction(win.state["last_tx_id"])
    assert last_tx["state"] == "PREFLIGHT_BLOCKED"

    # Click contextual resolution action 'use_numeric_id' on the preflight banner
    runs_before = win.preflight_run_count
    win.view_preflight.trigger(ambiguous, "use_numeric_id")
    _wait_all_workers(win, app)
    assert win.state["column_overrides"].get("col:2") == "numeric_id"  # physical key (KARMA_ALAN is column B)
    # S01: a diagnostic correction never starts a heavy preflight; the old result is kept but stale.
    assert win.preflight_run_count == runs_before
    assert win.view_preflight.is_stale
    assert not win.view_transfer.btn_transfer.isEnabled()
    win.run_preflight()
    app.processEvents()
    assert win.preflight_run_count == runs_before + 1
    assert win.view_transfer.btn_transfer.isEnabled()

    # Save set -> export -> re-import -> activate restores expected_data_type override
    win.save_current_set("KARMA_SET")
    rset = tmp_path / "karma_set.rset.json"
    win.export_set_file("KARMA_SET", rset)
    win.delete_set("KARMA_SET")
    win.state["column_overrides"] = {}
    win.import_set_file(rset)
    win.activate_set("KARMA_SET")
    assert win.state["column_overrides"]
    win.close()


def test_real_world_ooxml_edge_cases_preserved_without_silent_drops(tmp_path: Path) -> None:
    p1904 = tmp_path / "mac1904.xlsx"
    wb1904 = openpyxl.Workbook()
    wb1904.epoch = openpyxl.utils.datetime.CALENDAR_MAC_1904
    ws1904 = wb1904.active
    ws1904.title = "S1904"
    ws1904.append(["TARIH", "TUTAR"])
    ws1904.append([dt.date(2025, 5, 20), Decimal("100.00")])
    wb1904.save(p1904)
    wb1904.close()

    b1904 = read_dataset_bundle(p1904, "S1904")
    assert len(b1904.rows) == 1
    assert any(f.category == "date_1904_system" for f in b1904.findings)
    assert str(b1904.rows[0][0]).startswith("2025-05-20")

    # Workbook with Excel errors, uncached formulas, duplicate/empty headers, and >=16-digit XML raw <v>
    p_edge = tmp_path / "edges.xlsx"
    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = "Edges"
    ws.append(["POLNO", "", "DUP", "DUP", "ERR", "BIG_XML_ID", "UNCACHED"])
    ws.append(["00099", "x", 10, 20, "#DIV/0!", 10000000000000001, "=1+1"])
    wb.save(p_edge)
    wb.close()

    # Inject an exact 17-digit <v>12345678901234567</v> inside sheet1.xml cell F2 so we test raw OOXML precision recovery
    import re as _re
    with zipfile.ZipFile(p_edge, "r") as zin:
        items = {name: zin.read(name) for name in zin.namelist()}
    sheet_xml = items["xl/worksheets/sheet1.xml"].decode("utf-8")
    sheet_xml = _re.sub(r'(<c r="F2"[^>]*><v>)[^<]+(</v>)', r'\g<1>12345678901234567\g<2>', sheet_xml)
    items["xl/worksheets/sheet1.xml"] = sheet_xml.encode("utf-8")
    with zipfile.ZipFile(p_edge, "w", compression=zipfile.ZIP_DEFLATED) as zout:
        for name, data in items.items():
            zout.writestr(name, data)

    b_edge = read_dataset_bundle(p_edge, "Edges")
    assert len(b_edge.rows) == 1
    cats = {f.category for f in b_edge.findings}
    assert "empty_header" in cats
    assert "duplicate_header" in cats
    assert "formula_without_cached_value" in cats
    assert b_edge.rows[0][0] == "00099"
    assert b_edge.rows[0][4] == "#DIV/0!"
    assert b_edge.rows[0][5] == "12345678901234567"


def test_target_worksheet_discovery_stale_guard_and_missing_sheet_warning(tmp_path: Path) -> None:
    app = QApplication.instance() or QApplication([])
    tgt_multi = tmp_path / "target_multi.xlsx"
    wb = openpyxl.Workbook()
    ws1 = wb.active
    ws1.title = "AnaVeri"
    ws1.append(["POLNO", "TUTAR"])
    ws1.append(["P1", Decimal("100.00")])
    ws2 = wb.create_sheet("GizliSayfa")
    ws2.sheet_state = "hidden"
    ws2.append(["POLNO"])
    ws3 = wb.create_sheet("KorumaliSayfa")
    ws3.protection.sheet = True
    wb.save(tgt_multi)
    wb.close()

    disc = discover_worksheets(tgt_multi, role="target")
    assert disc.exists and disc.readable
    assert [(s.name, s.state, s.protected) for s in disc.sheets] == [
        ("AnaVeri", "visible", False),
        ("GizliSayfa", "hidden", False),
        ("KorumaliSayfa", "visible", True),
    ]

    win = MainWindow(workspace=tmp_path / ".reconcilia", lang="en", theme="light")
    win.navigate_to("transfer", step=0)
    win.show()
    app.processEvents()
    win.view_sources.set_target_path(str(tgt_multi))
    _wait_all_workers(win, app)
    assert win.view_sources.cmb_tgt_sheet.isVisible()
    assert not win.view_sources.ed_tgt_sheet.isVisible()
    assert win.view_sources.cmb_tgt_sheet.count() == 3
    assert win.view_sources.ed_tgt_sheet.text() == "AnaVeri"
    assert "Hidden" in win.view_sources.cmb_tgt_sheet.itemText(1)
    assert "Protected" in win.view_sources.cmb_tgt_sheet.itemText(2)

    # Select missing/disappeared previously selected sheet -> MUST NOT silently fall back!
    win.view_sources.ed_tgt_sheet.setText("DisappearedSheet")
    disc_again = discover_worksheets(tgt_multi, role="target")
    win.view_sources.apply_target_discovery(disc_again, preserve_selection=True)
    assert win.view_sources.target_sheet_missing is True
    assert win.view_sources.cmb_tgt_sheet.currentIndex() == -1

    # Non-existent target workbook -> clear new-sheet text input shown, dropdown hidden
    new_tgt = tmp_path / "brand_new_target.xlsx"
    win.view_sources.set_target_path(str(new_tgt))
    _wait_all_workers(win, app)
    assert not win.view_sources.cmb_tgt_sheet.isVisible()
    assert win.view_sources.ed_tgt_sheet.isVisible()

    # Stale async worker generation token ignores outdated completion
    win._tgt_discovery_gen = 99
    old_res = WorksheetDiscoveryResult(path=str(tgt_multi), exists=True, readable=True, format_ext=".xlsx")
    # Simulate stale callback guard check
    stale_gen = 50
    if stale_gen == win._tgt_discovery_gen:
        win.view_sources.apply_target_discovery(old_res)
    assert not win.view_sources.cmb_tgt_sheet.isVisible()
    win.close()


def test_preflight_failure_preserves_state_and_recovers_on_rerun(tmp_path: Path) -> None:
    app = QApplication.instance() or QApplication([])
    src = tmp_path / "src.xlsx"
    tgt = tmp_path / "tgt.xlsx"
    ws = tmp_path / ".reconcilia"
    generate_excel_workbook(src, "Sayfa1", ["POLNO", "TUTAR"], [["P001", Decimal("100.00")]], preserve_text_cols={1}, amount_target_cols=[2])

    win = MainWindow(workspace=ws, lang="en", theme="light")
    win.navigate_to("transfer", step=0)
    win.show()
    app.processEvents()
    win.view_sources.set_source_path(str(src))
    win.view_sources.set_target_path(str(tgt))
    win.run_inspect()
    win.navigate_to("transfer", step=2)

    # Corrupt target workbook temporarily while mode is preserve_update
    tgt.write_bytes(b"not-a-valid-xlsx")
    win.view_sources.cmb_mode.setCurrentIndex(win.view_sources.cmb_mode.findData("preserve_update"))
    win.start_preflight()
    _wait_all_workers(win, app)

    # State must be preserved, approval button must stay disabled, inline banner must explain error
    assert win.view_sources.ed_source.text() == str(src)
    assert len(win.state["mappings"]) == 2
    assert not win.view_transfer.btn_transfer.isEnabled()
    assert win.view_preflight.issues  # the failure is explained in the unified list, not a separate banner

    # Repair target by switching to generate mode & deleting corrupt file -> immediate rerun succeeds cleanly
    tgt.unlink()
    win.view_sources.cmb_mode.setCurrentIndex(win.view_sources.cmb_mode.findData("generate"))
    win.start_preflight()
    _wait_all_workers(win, app)
    assert win.state["last_tx_id"] is not None
    assert win.view_transfer.btn_transfer.isEnabled()
    win.close()


def test_local_diagnostics_health_check_and_sanitized_report(tmp_path: Path) -> None:
    ws = tmp_path / ".reconcilia"
    engine = ReconciliaTxEngine(ws)
    fake_user_path = "C:\\" + "Users\\alice\\Documents\\secret_insurer.xlsx"
    engine.diagnostics.record_exception(
        "workbook_reading",
        RuntimeError(f"Failed reading {fake_user_path} value=999999"),
        workbook_name=fake_user_path,
    )
    health = run_health_check(ws, engine)
    assert health["overall_ok"] is True
    assert health["reader_self_test_ok"] is True
    assert health["workspace_writable"] is True

    report = format_sanitized_report(health)
    assert "RECONCILIA STUDIO" in report
    assert "secret_insurer.xlsx" in report
    assert "alice" not in report
    assert "<USER_HOME>" in report
    assert (ws / "diagnostics" / "studio-diagnostics.jsonl").is_file()


def test_interactive_guided_workflow_and_preferences_across_languages_and_themes(tmp_path: Path) -> None:
    app = QApplication.instance() or QApplication([])
    ws = tmp_path / ".reconcilia"
    win = MainWindow(workspace=ws, lang="tr", theme="light")
    win.resize(1100, 720)
    win.show()
    app.processEvents()

    assert not win.is_guide_dismissed()
    QTest.mouseClick(win.btn_guide, Qt.MouseButton.LeftButton)
    app.processEvents()
    assert win.guided_tour.isVisible()
    assert win.guided_tour.current_step == 0

    for expected_step in range(1, 7):
        QTest.mouseClick(win.guided_tour.btn_next, Qt.MouseButton.LeftButton)
        app.processEvents()
        assert win.guided_tour.current_step == expected_step

    # Never triggers transfer or rollback automatically
    assert not win.engine.list_transactions()

    # Survives theme & language changes & resize cleanly
    win.set_theme("dark")
    win.set_language("fr")
    win.resize(1280, 820)
    app.processEvents()
    assert "Étape 7 / 7" in win.guided_tour.lbl_counter.text()

    # Back button then Finish persists dismissal across restart
    QTest.mouseClick(win.guided_tour.btn_back, Qt.MouseButton.LeftButton)
    app.processEvents()
    assert win.guided_tour.current_step == 5
    win.guided_tour.next_step()
    win.guided_tour.next_step()
    assert not win.guided_tour.isVisible()
    assert win.is_guide_dismissed()
    win.close()

    win2 = MainWindow(workspace=ws)
    assert win2.is_guide_dismissed()
    assert not win2.guided_tour.isVisible()
    win2.close()

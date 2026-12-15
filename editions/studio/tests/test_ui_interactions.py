"""Interactive QTest verification for RC3 Set Library, restart persistence, charts, and stale approval."""
from __future__ import annotations

import json
import os
import time
from decimal import Decimal
from pathlib import Path

os.environ.setdefault("QT_QPA_PLATFORM", "offscreen")

from PySide6.QtCore import Qt, QTimer
from PySide6.QtTest import QTest
from PySide6.QtWidgets import QApplication, QFileDialog, QMessageBox

from reconcilia_studio.core.sets import make_transfer_set
from reconcilia_studio.tx.excel_writer import generate_excel_workbook
from reconcilia_studio.ui.main_window import MainWindow


def _wait_workers(win: MainWindow) -> None:
    deadline = time.monotonic() + 15
    while win._workers and time.monotonic() < deadline:
        QTest.qWait(15)
    assert not win._workers


def _choose_confirmation(role: QMessageBox.ButtonRole) -> None:
    def click() -> None:
        box = QApplication.activeModalWidget()
        if isinstance(box, QMessageBox):
            button = next((b for b in box.buttons() if box.buttonRole(b) == role), None)
            if button is not None:
                QTest.mouseClick(button, Qt.MouseButton.LeftButton)
                return
            box.reject()
        else:
            QTimer.singleShot(15, click)
    QTimer.singleShot(0, click)


def test_real_qtest_journey_set_persistence_and_stale_approval(tmp_path: Path, monkeypatch) -> None:
    app = QApplication.instance() or QApplication([])
    src = tmp_path / "src.xlsx"
    tgt = tmp_path / "tgt.xlsx"
    ws = tmp_path / ".reconcilia"
    rset_out = tmp_path / "monthly_op.rset.json"
    errors: list[str] = []
    monkeypatch.setattr(MainWindow, "_show_operation_error", lambda _self, error, _key="": errors.append(error))

    generate_excel_workbook(
        src,
        "Sayfa1",
        ["POLNO", "HASAR", "IHBAR", "TUTAR", "SIRKET"],
        [
            ["000123", "2025-02-01", "2025-02-15", Decimal("1000.50"), "AXA"],
            ["000456", "2026-03-01", "2026-03-10", Decimal("2000.25"), "AXA"],
        ],
        preserve_text_cols={1},
        amount_target_cols=[4],
    )

    win = MainWindow(workspace=ws, lang="tr", theme="light")
    win.resize(1024, 768)
    win.show()
    app.processEvents()

    # Step 1: Overview action button navigates to Transfer Workspace
    QTest.mouseClick(win.view_overview.btn_new_transfer, Qt.MouseButton.LeftButton)
    app.processEvents()
    assert win.stack.currentWidget() is win.view_transfer_ws

    # Exercise file picker controls using disposable selections.
    monkeypatch.setattr(QFileDialog, "getOpenFileName", lambda *_args: (str(src), ""))
    monkeypatch.setattr(QFileDialog, "getSaveFileName", lambda *_args: (str(tgt), ""))
    click = Qt.MouseButton.LeftButton
    QTest.mouseClick(win.view_sources.btn_browse_src, click)
    QTest.mouseClick(win.view_sources.btn_browse_tgt, click)
    QTest.mouseClick(win.view_sources.btn_inspect, click)
    _wait_workers(win)
    assert not errors
    assert len(win.state["mappings"]) == 5
    win.view_filters.cmb_amount.setCurrentIndex(win.view_filters.cmb_amount.findData(4))
    win.view_filters.cmb_currency.setCurrentText("EUR")

    # Navigate stepper via QTest clicks
    QTest.mouseClick(win.view_transfer_ws.step_buttons[2], Qt.MouseButton.LeftButton)
    app.processEvents()
    QTest.mouseClick(win.view_preflight.btn_preflight, click)
    _wait_workers(win)
    assert win.state["last_tx_id"] is not None

    # Mutating tolerance after preflight keeps the old result for reference but marks it stale:
    # transfer stays disabled until a fresh preflight; reverting the change restores validity.
    win.view_filters.ed_tol.setText("0.002")
    app.processEvents()
    assert win.view_preflight.is_stale
    assert win.view_preflight.model.rowCount() > 0
    assert not win.view_transfer.btn_transfer.isEnabled()
    win.run_transfer("ONAYLIYORUM")  # programmatic path must refuse a stale approval too
    assert not tgt.exists()

    # Re-run preflight, dismiss approval once, then approve explicitly through the dialog.
    QTest.mouseClick(win.view_preflight.btn_preflight, click)
    _wait_workers(win)
    assert win.state["last_tx_id"] is not None
    QTest.mouseClick(win.view_transfer_ws.step_buttons[3], Qt.MouseButton.LeftButton)
    app.processEvents()
    _choose_confirmation(QMessageBox.ButtonRole.RejectRole)
    QTest.mouseClick(win.view_transfer.btn_transfer, click)
    assert not tgt.exists()
    _choose_confirmation(QMessageBox.ButtonRole.AcceptRole)
    QTest.mouseClick(win.view_transfer.btn_transfer, click)
    _wait_workers(win)
    assert tgt.is_file()
    assert win.view_transfer_ws.lbl_rcpt_rows.text() == "Okunan 2 · Uygun 2 · Yazılan 2 · Doğrulanan 2"
    receipt = win.view_transfer_ws._receipt_report()
    assert receipt["outcome"] == "COMMITTED_VERIFIED"
    assert Decimal(receipt["source_totals"]["4"]) == Decimal("3000.75")
    assert Decimal(receipt["target_deltas"]["4"]) == Decimal("3000.75")
    assert Decimal(receipt["max_abs_diff"]) == Decimal("0")
    assert "3000,75 EUR" in win.view_transfer_ws.lbl_rcpt_src_sum.text()

    # Step 3: Set Library save, default, export, bump version & restart persistence
    win.save_current_set("AXA_MONTHLY", description="Monthly production set")
    win.set_default_set("AXA_MONTHLY")
    win.export_set_file("AXA_MONTHLY", rset_out)
    assert rset_out.is_file()

    # Analytics A4 renders without errors & respects minimum combobox width at 1024x768
    win.navigate_to("analytics")
    app.processEvents()
    assert win.view_analytics.cmb_col_date.width() >= 115
    assert win.view_analytics.cmb_col_amount.width() >= 115
    win.run_analytics("A4", "HASAR", "TUTAR", "IHBAR", "POLNO", valuation="2026-03-31")
    assert win.view_analytics.chart_widget.mode == "heatmap"

    win.close()
    app.processEvents()

    # Restart MainWindow on same workspace -> default set auto-activated & KPI live
    win2 = MainWindow(workspace=ws, lang="en", theme="dark")
    app.processEvents()
    assert win2.state["active_set_name"] == "AXA_MONTHLY"
    assert "AXA_MONTHLY" in win2.lbl_active_set.toolTip()
    assert win2.view_overview.lbl_k_set_v.text() == "AXA_MONTHLY"
    assert win2.view_overview.lbl_k_rec_v.text() == "Verified transfer"
    win2.set_language("fr")
    assert win2.btn_help.text() == "Aide"
    win2.show()
    win2.navigate_to("transfer", 0)
    win2.view_sources.set_source_path(str(src))
    recurring_target = tmp_path / "recurring.xlsx"
    win2.view_sources.ed_target.setText(str(recurring_target))
    QTest.mouseClick(win2.view_transfer_ws.step_buttons[2], click)
    QTest.mouseClick(win2.view_preflight.btn_preflight, click)
    _wait_workers(win2)
    assert len(win2.state["mappings"]) == 5
    QTest.mouseClick(win2.view_transfer_ws.step_buttons[3], click)
    _choose_confirmation(QMessageBox.ButtonRole.AcceptRole)
    QTest.mouseClick(win2.view_transfer.btn_transfer, click)
    _wait_workers(win2)
    assert recurring_target.is_file()
    assert win2.view_transfer_ws.btn_undo.text() == "Annuler le transfert"
    assert win2.view_transfer_ws.lbl_rcpt_rec.text() == "Transfert vérifié"
    _choose_confirmation(QMessageBox.ButtonRole.AcceptRole)
    QTest.mouseClick(win2.view_transfer_ws.btn_undo, click)
    _wait_workers(win2)
    assert not recurring_target.exists()
    assert not win2.view_transfer_ws.btn_undo.isVisible()
    assert win2.view_transfer_ws.lbl_rcpt_rec.text() == "Annulation vérifiée"
    win2.close()
    app.processEvents()
    win3 = MainWindow(workspace=ws)
    assert win3.lang == "fr"
    assert not errors
    win3.close()


def test_shared_set_import_requires_explicit_panel_and_preserves_interchange(tmp_path: Path, monkeypatch) -> None:
    app = QApplication.instance() or QApplication([])
    shared = tmp_path / "approved_shared_sets"
    shared.mkdir()
    imported = shared / "monthly.rset.json"
    payload = make_transfer_set("Monthly panels", [
        {
            "panel_index": index,
            "target_sheet": f"Panel{index}",
            "column_mappings": [{"source_header": "AMOUNT", "target_header": "AMOUNT"}],
        }
        for index in (1, 2)
    ])
    stored = json.dumps(payload, ensure_ascii=False).encode("utf-8")
    imported.write_bytes(stored)
    win = MainWindow(tmp_path / "workspace", lang="fr")
    win.set_shared_sets_folder(str(shared))
    win.show()
    win.navigate_to("sets")
    app.processEvents()

    def choose_set(_parent, _title, directory, _file_filter):
        assert Path(directory) == shared
        return str(imported), ""

    monkeypatch.setattr(QFileDialog, "getOpenFileName", choose_set)
    click = Qt.MouseButton.LeftButton
    QTest.mouseClick(win.view_sets.btn_import, click)
    assert win.view_sets.cmb_panel.isVisible()
    assert not win.view_sets.btn_activate.isEnabled()
    assert win.activate_set("Monthly panels") is None
    win.view_sets.cmb_panel.setCurrentIndex(win.view_sets.cmb_panel.findData(2))
    assert win.view_sets.btn_activate.isEnabled()
    QTest.mouseClick(win.view_sets.btn_activate, click)
    assert win.state["active_set_panel"] == 2
    assert win.view_sources.ed_tgt_sheet.text() == "Panel2"
    exported = tmp_path / "roundtrip.rset.json"
    win.export_set_file("Monthly panels", exported)
    assert json.loads(exported.read_text(encoding="utf-8"))["panels"] == payload["panels"]
    assert imported.read_bytes() == stored
    win.close()

"""Headless Qt smoke test for navigation, languages, themes and the transaction lifecycle."""
from __future__ import annotations

import os
import time
from decimal import Decimal
from pathlib import Path

os.environ.setdefault("QT_QPA_PLATFORM", "offscreen")

from PySide6.QtWidgets import QApplication

from reconcilia_studio.tx.excel_writer import generate_excel_workbook
from reconcilia_studio.ui.main_window import MainWindow


def _wait_workers(win: MainWindow, app: QApplication, timeout: float = 10.0) -> None:
    deadline = time.monotonic() + timeout
    while win._workers and time.monotonic() < deadline:
        app.processEvents()
        time.sleep(0.01)
    app.processEvents()


def test_ui_navigation_themes_languages_and_end_to_end_flow(tmp_path: Path) -> None:
    app = QApplication.instance() or QApplication([])
    src = tmp_path / "ui_src.xlsx"
    tgt = tmp_path / "ui_tgt.xlsx"
    ws = tmp_path / ".reconcilia"
    generate_excel_workbook(
        src,
        "Sayfa1",
        ["POLNO", "HASAR", "IHBAR", "TUTAR", "SIRKET"],
        [
            ["P001", "2026-01-01", "2026-01-05", Decimal("1500.00"), "AXA"],
            ["P002", "2026-02-01", "2026-02-10", Decimal("2500.00"), "ALLIANZ"],
        ],
        preserve_text_cols={1},
        amount_target_cols=[4],
    )

    win = MainWindow(workspace=ws, lang="tr", theme="light")
    assert win.stack.count() == 6
    assert win.nav_rail.count() == 6
    assert "Genel" in win.nav_rail.item(0).text()
    assert "Set" in win.nav_rail.item(4).text()

    # Live language toggle TR -> EN -> TR
    win.set_language("en")
    assert "Overview" in win.nav_rail.item(0).text()
    assert win.btn_cancel.text() == "Cancel"
    win.set_language("fr-FR")
    assert win.nav_rail.item(0).text() == "Vue d’ensemble"
    assert win.btn_help.text() == "Aide"
    win.set_language("tr")
    assert "Genel" in win.nav_rail.item(0).text()
    assert win.btn_cancel.text() == "İptal"

    # Light -> Dark -> Light theme toggle
    win.set_theme("dark")
    assert win.theme == "dark"
    win.set_theme("light")
    assert win.theme == "light"

    # Navigate every primary view and internal transfer stepper
    for idx in range(6):
        win.nav_rail.setCurrentRow(idx)
        assert win.stack.currentIndex() == idx
    for step in range(4):
        win.navigate_to("transfer", step=step)
        assert win.view_transfer_ws.step_stack.currentIndex() == step

    # Execute async inspect -> dynamic headers -> profile save/restore -> K28 policy -> transfer -> audit -> analytics -> rollback
    win.view_sources.set_source_path(str(src))
    win.view_sources.ed_target.setText(str(tgt))
    win.view_sources._trigger_inspect()
    _wait_workers(win, app)
    assert win.view_sources.preview_model.rowCount() == 2
    assert win.view_mapping.model.rowCount() == 5
    assert win.view_analytics.cmb_col_date.currentText() == "HASAR"
    assert win.view_analytics.cmb_col_amount.currentText() == "TUTAR"

    # Save & restore profile including filters & K7 tolerance
    win.view_filters.ed_filter_col.setText("SIRKET")
    win.view_filters.ed_filter_expr.setText("AXA")
    win.view_filters.ed_tol.setText("0.005")
    win.save_profile("AXA_TEST")
    win.view_filters.ed_filter_col.clear()
    win.view_filters.ed_filter_expr.clear()
    win.view_filters.ed_tol.setText("0.01")
    win.load_profile("AXA_TEST")
    assert win.view_filters.ed_filter_col.text() == "SIRKET"
    assert win.view_filters.ed_filter_expr.text() == "AXA"
    assert win.view_filters.ed_tol.text() == "0.005"

    # Save & activate a Transfer Set
    win.save_current_set("Monthly_AXA")
    assert "Monthly_AXA" in win.lbl_active_set.toolTip()

    # K28 invalid tolerance blocks preflight when tolerance > 0.01
    win.view_filters.ed_filter_col.clear()
    win.view_filters.ed_filter_expr.clear()
    win.view_filters.ed_tol.setText("0.25")
    win.run_preflight()
    assert win.view_preflight.lbl_summary.text()
    last_tx = win.engine.get_transaction(win.state["last_tx_id"])
    assert last_tx["state"] == "PREFLIGHT_BLOCKED"

    # Valid tolerance passes preflight
    win.view_filters.ed_tol.setText("0.005")
    win.run_preflight()
    assert win.view_preflight.model.rowCount() == 30

    win.run_transfer("ONAYLIYORUM")
    assert tgt.is_file()
    assert win.view_transfer_ws.receipt_transaction["state"] == "COMMITTED_VERIFIED"
    assert win.view_transfer_ws.lbl_rcpt_rec.text() == "Doğrulanmış aktarım"
    # v2.0.1: record counts are always reconciled; without an amount role K07 passes on counts only.
    rec = win.view_transfer_ws._receipt_report()["reconciliation_control"]
    assert rec["status"] == "PASS"

    win.verify_audit()
    assert win.view_audit.model.rowCount() >= 4

    win.run_analytics("A1", "HASAR", "TUTAR")
    assert win.view_analytics.model.rowCount() == 5

    # Async worker + Cancel test
    called_cancel: dict[str, bool] = {"saw_cancel": False}
    import threading
    started = threading.Event()

    def _slow_job(cancel_event=None) -> str:
        started.set()
        for _ in range(100):
            if cancel_event is not None and cancel_event.is_set():
                called_cancel["saw_cancel"] = True
                return "CANCELLED"
            time.sleep(0.01)
        return "DONE"

    win._run_async(_slow_job, lambda _: None, pass_cancel_event=True)
    assert win.btn_cancel.isEnabled()
    assert started.wait(2.0)
    win.cancel_active_operation()
    _wait_workers(win, app)
    assert called_cancel["saw_cancel"] is True
    assert not win.btn_cancel.isEnabled()

    win.run_rollback(win.state["last_tx_id"])
    assert win.view_recovery.lbl_status.toolTip() == "ROLLED_BACK_VERIFIED"
    assert win.view_recovery.lbl_status.text() == "Geri alma doğrulandı"
    win.close()
    app.processEvents()


def test_chart_edge_states_and_theme_persistence(tmp_path: Path) -> None:
    app = QApplication.instance() or QApplication([])
    ws = tmp_path / ".reconcilia"
    win = MainWindow(workspace=ws, lang="tr")
    assert win.theme == "light"
    win.set_theme("dark")
    win.close()

    win_reloaded = MainWindow(workspace=ws)
    assert win_reloaded.theme == "dark"
    chart = win_reloaded.view_analytics.chart_widget
    chart.resize(700, 250)

    chart.set_empty("A1", "Veri yok")
    assert chart.mode == "empty"
    assert not chart.grab().isNull()

    chart.set_bar_data("A3", ["OTO", "HAYAT", "IPTAL"], [1250000.0, 450000.5, -125000.0])
    assert chart.mode == "bar"
    assert not chart.grab().isNull()

    chart.set_line_data("A2", ["2025-01", "2025-02", "2025-03"], [100.0, None, 300.0])
    assert chart.mode == "line"
    assert not chart.grab().isNull()

    chart.set_heatmap_data("A4", ["2024", "2025"], [1, 2], {("2024", 1): 1000.0, ("2024", 2): 1500.0, ("2025", 1): 400.0, ("2025", 2): None})
    assert chart.mode == "heatmap"
    assert not chart.grab().isNull()
    win_reloaded.close()

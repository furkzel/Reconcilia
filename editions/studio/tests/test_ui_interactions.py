"""Interactive QTest verification for RC3 Set Library, restart persistence, charts, and stale approval."""
from __future__ import annotations

import os
from decimal import Decimal
from pathlib import Path

os.environ.setdefault("QT_QPA_PLATFORM", "offscreen")

from PySide6.QtCore import Qt
from PySide6.QtTest import QTest
from PySide6.QtWidgets import QApplication

from reconcilia_studio.tx.excel_writer import generate_excel_workbook
from reconcilia_studio.ui.main_window import MainWindow


def test_real_qtest_journey_set_persistence_and_stale_approval(tmp_path: Path) -> None:
    app = QApplication.instance() or QApplication([])
    src = tmp_path / "src.xlsx"
    tgt = tmp_path / "tgt.xlsx"
    ws = tmp_path / ".reconcilia"
    rset_out = tmp_path / "monthly_op.rset.json"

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

    # Step 2: Inspect source -> Map -> Preflight -> verify stale invalidation on mutation
    win.view_sources.set_source_path(str(src))
    win.view_sources.ed_target.setText(str(tgt))
    win.run_inspect()
    assert len(win.state["mappings"]) == 5

    # Navigate stepper via QTest clicks
    QTest.mouseClick(win.view_transfer_ws.step_buttons[2], Qt.MouseButton.LeftButton)
    app.processEvents()
    win.run_preflight()
    assert win.state["last_tx_id"] is not None

    # Mutating tolerance after preflight MUST invalidate prior preflight tx_id
    win.view_filters.ed_tol.setText("0.002")
    app.processEvents()
    assert win.state["last_tx_id"] is None

    # Re-run preflight then commit via Step 4 button click
    win.run_preflight()
    assert win.state["last_tx_id"] is not None
    QTest.mouseClick(win.view_transfer_ws.step_buttons[3], Qt.MouseButton.LeftButton)
    app.processEvents()
    win.run_transfer("ONAYLIYORUM")
    assert tgt.is_file()
    assert "Written=2" in win.view_transfer_ws.lbl_rcpt_rows.text()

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
    win.run_analytics("A4", "HASAR", "TUTAR", "IHBAR", "POLNO")
    assert win.view_analytics.chart_widget.mode == "heatmap"

    win.close()
    app.processEvents()

    # Restart MainWindow on same workspace -> default set auto-activated & KPI live
    win2 = MainWindow(workspace=ws, lang="en", theme="dark")
    app.processEvents()
    assert win2.state["active_set_name"] == "AXA_MONTHLY"
    assert "AXA_MONTHLY" in win2.lbl_active_set.text()
    assert win2.view_overview.lbl_k_set_v.text() == "AXA_MONTHLY"
    assert "VERIFIED" in win2.view_overview.lbl_k_rec_v.text()
    win2.close()
    app.processEvents()

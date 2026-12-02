"""Headless PySide6-Essentials UI smoke tests verifying all 9 views, live TR/EN switching, and end-to-end flow."""
from __future__ import annotations

import os
from decimal import Decimal
from pathlib import Path

os.environ.setdefault("QT_QPA_PLATFORM", "offscreen")

from PySide6.QtWidgets import QApplication

from reconcilia_studio.tx.excel_writer import generate_excel_workbook
from reconcilia_studio.ui.main_window import MainWindow


def test_ui_9_views_tr_en_and_end_to_end_flow(tmp_path: Path) -> None:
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

    win = MainWindow(workspace=ws, lang="tr")
    assert win.stack.count() == 9
    assert win.nav_rail.count() == 9
    assert "Ön Kontrol" in win.nav_rail.item(3).text()

    # Live language toggle TR -> EN -> TR
    win.set_language("en")
    assert "Preflight" in win.nav_rail.item(3).text()
    win.set_language("tr")
    assert "Ön Kontrol" in win.nav_rail.item(3).text()

    # Navigate every view
    for idx in range(9):
        win.nav_rail.setCurrentRow(idx)
        assert win.stack.currentIndex() == idx

    # Execute inspect -> preflight -> transfer -> audit verify -> analytics -> rollback
    win.view_sources.set_source_path(str(src))
    win.view_sources.ed_target.setText(str(tgt))
    win.view_sources._trigger_inspect()
    assert win.view_sources.preview_model.rowCount() == 2
    assert win.view_mapping.model.rowCount() == 5

    win.run_preflight()
    assert win.view_preflight.model.rowCount() == 30

    win.run_transfer("ONAYLIYORUM")
    assert tgt.is_file()
    assert "COMMITTED_VERIFIED" in win.view_transfer.lbl_tx_state.text()

    win.verify_audit()
    assert win.view_audit.model.rowCount() >= 4

    win.run_analytics("A1", "HASAR", "TUTAR")
    assert win.view_analytics.model.rowCount() == 5

    win.run_rollback(win.state["last_tx_id"])
    assert "ROLLED_BACK_VERIFIED" in win.view_recovery.lbl_status.text()
    win.close()
    app.processEvents()

"""Application entry point for Reconcilia Studio Desktop UI."""
from __future__ import annotations

import sys
from pathlib import Path

from PySide6.QtWidgets import QApplication

from .main_window import MainWindow
from .theme import STUDIO_QSS


def launch_gui(workspace: str | Path = ".reconcilia", lang: str = "tr") -> int:
    app = QApplication.instance() or QApplication(sys.argv)
    app.setStyleSheet(STUDIO_QSS)
    win = MainWindow(workspace=workspace, lang=lang)
    win.show()
    return app.exec()

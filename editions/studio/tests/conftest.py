"""Configure Hypothesis to store databases/caches inside .local/.hypothesis (never repo root)."""
from __future__ import annotations

import os
from pathlib import Path

from hypothesis import settings
from hypothesis.database import DirectoryBasedExampleDatabase

_HYP_DIR = Path(__file__).resolve().parents[3] / ".local" / ".hypothesis"
_HYP_DIR.mkdir(parents=True, exist_ok=True)
os.environ.setdefault("HYPOTHESIS_STORAGE_DIRECTORY", str(_HYP_DIR))
settings.register_profile("reconcilia_local", database=DirectoryBasedExampleDatabase(str(_HYP_DIR / "examples")))
settings.load_profile("reconcilia_local")


import pytest  # noqa: E402


@pytest.fixture(autouse=True)
def _dispose_main_windows():
    """Destroy every MainWindow a test created.

    Each MainWindow re-applies the application-wide stylesheet, which re-polishes every widget of every window that
    is still alive; leaked windows therefore make later UI tests progressively slower.
    """
    yield
    try:
        from PySide6.QtCore import QCoreApplication, QEvent
        from PySide6.QtWidgets import QApplication
    except ImportError:  # pragma: no cover - Qt is optional for the non-UI suites
        return
    app = QApplication.instance()
    if app is None:
        return
    from reconcilia_studio.ui.main_window import MainWindow

    for widget in list(app.topLevelWidgets()):
        if isinstance(widget, MainWindow):
            widget.close()
            widget.deleteLater()
    QCoreApplication.sendPostedEvents(None, QEvent.Type.DeferredDelete.value)

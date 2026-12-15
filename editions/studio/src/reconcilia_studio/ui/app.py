"""Application entry point for Reconcilia Studio Desktop UI (UX-08)."""
from __future__ import annotations

import argparse
import os
import sqlite3
import sys
from pathlib import Path
from ..workspace import default_workspace

from ..i18n import SUPPORTED_LANGS, t


def _prepare_desktop_qt_env() -> None:
    """Prevent an accidental test QT_QPA_PLATFORM=offscreen from hiding a real desktop launch."""
    if os.environ.get("RECONCILIA_ALLOW_OFFSCREEN") == "1":
        return
    if os.environ.get("QT_QPA_PLATFORM", "").lower() == "offscreen":
        os.environ.pop("QT_QPA_PLATFORM", None)


def launch_gui(workspace: str | Path = str(default_workspace()), lang: str | None = None, theme: str = "light") -> int:
    _prepare_desktop_qt_env()
    try:
        from PySide6.QtWidgets import QApplication, QMessageBox
        from .main_window import MainWindow
        from .theme import get_stylesheet
    except Exception as exc:
        print(f'{t("operation_failed", lang)}\n{exc}', file=sys.stderr)
        return 2

    ws_path = Path(workspace).expanduser()
    app = QApplication.instance() or QApplication(sys.argv)
    app.setStyleSheet(get_stylesheet(theme))
    try:
        win = MainWindow(workspace=ws_path, lang=lang, theme=theme)
    except (OSError, ValueError, RuntimeError, sqlite3.Error) as exc:
        message = t("workspace_unavailable", lang)
        print(f"{message}\n{exc}", file=sys.stderr)
        if app.platformName() != "offscreen":
            box = QMessageBox(QMessageBox.Icon.Critical, t("app_name", lang), message)
            box.setDetailedText(str(exc))
            box.exec()
        return 2
    win.show()
    return app.exec()


def main(argv: list[str] | None = None) -> int:
    ap = argparse.ArgumentParser(prog="reconcilia-studio-gui", description="Launch Reconcilia Studio Desktop UI")
    ap.add_argument("--workspace", default=str(default_workspace()), help="Transaction and set library directory")
    ap.add_argument("--lang", choices=SUPPORTED_LANGS)
    ap.add_argument("--theme", choices=["light", "dark"], default="light")
    args = ap.parse_args(argv)
    return launch_gui(workspace=args.workspace, lang=args.lang, theme=args.theme)


if __name__ == "__main__":
    raise SystemExit(main())

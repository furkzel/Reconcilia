"""Application entry point for Reconcilia Studio Desktop UI (UX-08)."""
from __future__ import annotations

import argparse
import os
import sys
from pathlib import Path


def _prepare_desktop_qt_env() -> None:
    """Prevent an accidental test QT_QPA_PLATFORM=offscreen from hiding a real desktop launch."""
    if os.environ.get("RECONCILIA_ALLOW_OFFSCREEN") == "1":
        return
    if os.environ.get("QT_QPA_PLATFORM", "").lower() == "offscreen":
        os.environ.pop("QT_QPA_PLATFORM", None)


def launch_gui(workspace: str | Path = ".reconcilia", lang: str = "tr", theme: str = "light") -> int:
    _prepare_desktop_qt_env()
    try:
        from PySide6.QtWidgets import QApplication
        from .main_window import MainWindow
        from .theme import get_stylesheet
    except Exception as exc:
        print(f"Reconcilia Studio failed to initialize Qt runtime: {exc}", file=sys.stderr)
        return 2

    ws_path = Path(workspace).expanduser()
    ws_path.mkdir(parents=True, exist_ok=True)
    app = QApplication.instance() or QApplication(sys.argv)
    app.setStyleSheet(get_stylesheet(theme))
    win = MainWindow(workspace=ws_path, lang=lang, theme=theme)
    win.show()
    return app.exec()


def main(argv: list[str] | None = None) -> int:
    ap = argparse.ArgumentParser(prog="reconcilia-studio-gui", description="Launch Reconcilia Studio Desktop UI")
    ap.add_argument("--workspace", default=".reconcilia", help="Transaction and set library directory")
    ap.add_argument("--lang", choices=["tr", "en"], default="tr")
    ap.add_argument("--theme", choices=["light", "dark"], default="light")
    args = ap.parse_args(argv)
    return launch_gui(workspace=args.workspace, lang=args.lang, theme=args.theme)


if __name__ == "__main__":
    raise SystemExit(main())

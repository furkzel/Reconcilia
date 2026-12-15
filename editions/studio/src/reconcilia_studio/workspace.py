"""Shared default for console and desktop installations."""
import os
from pathlib import Path


def default_workspace() -> Path:
    local = Path(os.environ.get("LOCALAPPDATA") or Path.home() / "AppData/Local")
    return local / "Reconcilia/Workspace-v3"

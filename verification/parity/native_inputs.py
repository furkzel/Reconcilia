"""Resolve the exact workbook and Python requested by native parity runs."""
from __future__ import annotations

import os
from pathlib import Path


REPO_ROOT = Path(__file__).resolve().parents[2]


def _explicit_path(variable: str) -> Path | None:
    value = os.environ.get(variable, "").strip()
    if not value:
        return None
    path = Path(value).resolve()
    if not path.is_file():
        raise FileNotFoundError(f"{variable} does not name an existing file: {path}")
    return path


def excel_python() -> Path:
    return _explicit_path("RECONCILIA_EXCEL_PYTHON") or (
        REPO_ROOT / ".local" / ".venv-excel" / "Scripts" / "python.exe"
    )


def candidate_workbook() -> Path | None:
    return _explicit_path("RECONCILIA_XLSM")

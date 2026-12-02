"""Cancellable background QThread workers keeping Reconcilia Studio UI responsive."""
from __future__ import annotations

from typing import Any, Callable

from PySide6.QtCore import QThread, Signal


class FunctionWorker(QThread):
    """Execute a pure Python callable off the GUI thread and emit result/error."""

    finished_ok = Signal(object)
    failed = Signal(str)

    def __init__(self, fn: Callable[..., Any], *args: Any, **kwargs: Any) -> None:
        super().__init__()
        self._fn = fn
        self._args = args
        self._kwargs = kwargs

    def run(self) -> None:
        try:
            if self.isInterruptionRequested():
                return
            result = self._fn(*self._args, **self._kwargs)
            if not self.isInterruptionRequested():
                self.finished_ok.emit(result)
        except Exception as exc:
            self.failed.emit(str(exc))

"""Virtualized QAbstractTableModel for large datasets without UI thread stalls."""
from __future__ import annotations

from typing import Any

from PySide6.QtCore import QAbstractTableModel, QModelIndex, Qt


class MatrixTableModel(QAbstractTableModel):
    """Lightweight read-only virtualized table model backed by Python lists."""

    def __init__(self, headers: list[str] | None = None, rows: list[list[Any]] | None = None, parent: Any = None) -> None:
        super().__init__(parent)
        self._headers: list[str] = headers or []
        self._rows: list[list[Any]] = rows or []

    def set_data(self, headers: list[str], rows: list[list[Any]]) -> None:
        self.beginResetModel()
        self._headers = list(headers)
        self._rows = list(rows)
        self.endResetModel()

    def rowCount(self, parent: QModelIndex = QModelIndex()) -> int:
        if parent.isValid():
            return 0
        return len(self._rows)

    def columnCount(self, parent: QModelIndex = QModelIndex()) -> int:
        if parent.isValid():
            return 0
        return len(self._headers)

    def headerData(self, section: int, orientation: Qt.Orientation, role: int = Qt.ItemDataRole.DisplayRole) -> Any:
        if role != Qt.ItemDataRole.DisplayRole:
            return None
        if orientation == Qt.Orientation.Horizontal and 0 <= section < len(self._headers):
            return self._headers[section]
        if orientation == Qt.Orientation.Vertical:
            return str(section + 1)
        return None

    def data(self, index: QModelIndex, role: int = Qt.ItemDataRole.DisplayRole) -> Any:
        if not index.isValid():
            return None
        if role in (Qt.ItemDataRole.DisplayRole, Qt.ItemDataRole.ToolTipRole):
            r, c = index.row(), index.column()
            if 0 <= r < len(self._rows):
                row = self._rows[r]
                if 0 <= c < len(row):
                    v = row[c]
                    if v is None:
                        return ""
                    if isinstance(v, float) and v.is_integer() and abs(v) < 1e15:
                        return str(int(v))  # display only: an integral number reads "1", not "1.0"
                    return str(v)
        return None

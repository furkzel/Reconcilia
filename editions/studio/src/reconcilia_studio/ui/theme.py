"""High-contrast offline Qt stylesheet for Reconcilia Studio."""
from __future__ import annotations

STUDIO_QSS = """
QMainWindow, QWidget {
    background-color: #0F172A;
    color: #E2E8F0;
    font-family: "Segoe UI", Arial, sans-serif;
    font-size: 13px;
}
QListWidget#NavRail {
    background-color: #1E293B;
    border-right: 1px solid #334155;
    outline: 0;
    padding: 8px 4px;
}
QListWidget#NavRail::item {
    padding: 10px 14px;
    margin: 2px 6px;
    border-radius: 6px;
    color: #CBD5E1;
}
QListWidget#NavRail::item:selected {
    background-color: #0EA5E9;
    color: #0F172A;
    font-weight: 600;
}
QListWidget#NavRail::item:hover:!selected {
    background-color: #334155;
}
QPushButton {
    background-color: #0284C7;
    color: #FFFFFF;
    border: none;
    padding: 7px 14px;
    border-radius: 6px;
    font-weight: 600;
}
QPushButton:hover {
    background-color: #0EA5E9;
}
QPushButton:disabled {
    background-color: #334155;
    color: #64748B;
}
QPushButton#DangerButton {
    background-color: #DC2626;
}
QPushButton#DangerButton:hover {
    background-color: #EF4444;
}
QLineEdit, QComboBox, QPlainTextEdit, QTableView {
    background-color: #1E293B;
    border: 1px solid #334155;
    border-radius: 5px;
    padding: 5px 8px;
    color: #F8FAFC;
    selection-background-color: #0EA5E9;
}
QHeaderView::section {
    background-color: #1E293B;
    color: #94A3B8;
    border: 1px solid #334155;
    padding: 6px;
    font-weight: 600;
}
QGroupBox {
    border: 1px solid #334155;
    border-radius: 8px;
    margin-top: 12px;
    padding-top: 10px;
    font-weight: 600;
}
QGroupBox::title {
    subcontrol-origin: margin;
    left: 10px;
    padding: 0 6px;
    color: #38BDF8;
}
QLabel#BannerTitle {
    font-size: 16px;
    font-weight: 700;
    color: #F8FAFC;
}
QLabel#OfflineBadge {
    background-color: #065F46;
    color: #D1FAE5;
    padding: 4px 10px;
    border-radius: 12px;
    font-weight: 600;
}
"""

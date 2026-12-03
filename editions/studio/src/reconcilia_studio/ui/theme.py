"""Functional Minimalism Light (default) & Dark Qt stylesheets matching DESIGN_SYSTEM.md."""
from __future__ import annotations

LIGHT_QSS = """
QMainWindow, QWidget {
    background-color: #F5F7FA;
    color: #0F172A;
    font-family: "Segoe UI", Arial, sans-serif;
    font-size: 13px;
}
QFrame#TopBar {
    background-color: #FFFFFF;
    border-bottom: 1px solid #DCE3E9;
}
QListWidget#NavRail {
    background-color: #FFFFFF;
    border-right: 1px solid #DCE3E9;
    outline: 0;
    padding: 10px 6px;
}
QListWidget#NavRail::item {
    padding: 10px 14px;
    margin: 2px 6px;
    border-radius: 6px;
    color: #334155;
    font-weight: 500;
}
QListWidget#NavRail::item:selected {
    background-color: #1D3949;
    color: #FFFFFF;
    font-weight: 600;
}
QListWidget#NavRail::item:hover:!selected {
    background-color: #EDF2F7;
    color: #0F172A;
}
QPushButton {
    background-color: #1D3949;
    color: #FFFFFF;
    border: 1px solid #1D3949;
    padding: 7px 14px;
    border-radius: 6px;
    font-weight: 600;
}
QPushButton:hover {
    background-color: #267F70;
    border-color: #267F70;
}
QPushButton:focus {
    outline: 2px solid #267F70;
}
QPushButton:disabled {
    background-color: #E2E8F0;
    border-color: #DCE3E9;
    color: #64748B;
}
QPushButton#SecondaryButton {
    background-color: #FFFFFF;
    color: #1D3949;
    border: 1px solid #C3CED8;
}
QPushButton#SecondaryButton:hover {
    background-color: #EDF2F7;
}
QPushButton#AccentButton {
    background-color: #267F70;
    border-color: #267F70;
    color: #FFFFFF;
}
QPushButton#DangerButton {
    background-color: #B91C1C;
    border-color: #B91C1C;
    color: #FFFFFF;
}
QPushButton#DangerButton:hover {
    background-color: #DC2626;
}
QLineEdit, QComboBox, QPlainTextEdit, QTableView, QListWidget {
    background-color: #FFFFFF;
    border: 1px solid #DCE3E9;
    border-radius: 6px;
    padding: 5px 8px;
    color: #0F172A;
    selection-background-color: #1D3949;
    selection-color: #FFFFFF;
}
QLineEdit:focus, QComboBox:focus, QTableView:focus {
    border: 1px solid #267F70;
}
QHeaderView::section {
    background-color: #EDF2F7;
    color: #1E293B;
    border: none;
    border-bottom: 1px solid #DCE3E9;
    border-right: 1px solid #DCE3E9;
    padding: 6px 8px;
    font-weight: 600;
}
QGroupBox, QFrame#SurfaceCard {
    background-color: #FFFFFF;
    border: 1px solid #DCE3E9;
    border-radius: 8px;
    margin-top: 10px;
    padding: 10px;
    font-weight: 600;
}
QGroupBox::title {
    subcontrol-origin: margin;
    left: 10px;
    padding: 0 6px;
    color: #1D3949;
}
QTabWidget::pane {
    border: 1px solid #DCE3E9;
    background-color: #FFFFFF;
    border-radius: 6px;
}
QTabBar::tab {
    background-color: #EDF2F7;
    color: #475569;
    padding: 8px 16px;
    border: 1px solid #DCE3E9;
    border-bottom: none;
    border-top-left-radius: 6px;
    border-top-right-radius: 6px;
    margin-right: 2px;
    font-weight: 600;
}
QTabBar::tab:selected {
    background-color: #FFFFFF;
    color: #1D3949;
    border-top: 2px solid #267F70;
}
QLabel#BannerTitle {
    font-size: 16px;
    font-weight: 700;
    color: #1D3949;
}
QLabel#ActiveSetPill {
    background-color: #E6F4F1;
    color: #1D3949;
    border: 1px solid #267F70;
    padding: 4px 10px;
    border-radius: 12px;
    font-weight: 600;
}
QLabel#OfflineBadge {
    background-color: #DCFCE7;
    color: #15803D;
    border: 1px solid #86EFAC;
    padding: 4px 10px;
    border-radius: 12px;
    font-weight: 600;
}
QLabel#KpiValue {
    font-size: 20px;
    font-weight: 700;
    color: #1D3949;
}
QLabel#MutedLabel {
    color: #475569;
    font-size: 12px;
}
QLabel#AlertBanner {
    background-color: #FEE2E2;
    color: #B91C1C;
    border: 1px solid #FCA5A5;
    border-radius: 6px;
    padding: 8px 12px;
    font-weight: 600;
}
"""

DARK_QSS = """
QMainWindow, QWidget {
    background-color: #0F172A;
    color: #E2E8F0;
    font-family: "Segoe UI", Arial, sans-serif;
    font-size: 13px;
}
QFrame#TopBar {
    background-color: #1E293B;
    border-bottom: 1px solid #334155;
}
QListWidget#NavRail {
    background-color: #1E293B;
    border-right: 1px solid #334155;
    outline: 0;
    padding: 10px 6px;
}
QListWidget#NavRail::item {
    padding: 10px 14px;
    margin: 2px 6px;
    border-radius: 6px;
    color: #CBD5E1;
    font-weight: 500;
}
QListWidget#NavRail::item:selected {
    background-color: #267F70;
    color: #FFFFFF;
    font-weight: 600;
}
QListWidget#NavRail::item:hover:!selected {
    background-color: #334155;
}
QPushButton {
    background-color: #267F70;
    color: #FFFFFF;
    border: 1px solid #267F70;
    padding: 7px 14px;
    border-radius: 6px;
    font-weight: 600;
}
QPushButton:hover {
    background-color: #2E9685;
}
QPushButton:disabled {
    background-color: #334155;
    border-color: #334155;
    color: #64748B;
}
QPushButton#SecondaryButton {
    background-color: #1E293B;
    color: #E2E8F0;
    border: 1px solid #475569;
}
QPushButton#DangerButton {
    background-color: #DC2626;
    border-color: #DC2626;
    color: #FFFFFF;
}
QLineEdit, QComboBox, QPlainTextEdit, QTableView, QListWidget {
    background-color: #1E293B;
    border: 1px solid #334155;
    border-radius: 6px;
    padding: 5px 8px;
    color: #F8FAFC;
    selection-background-color: #267F70;
}
QHeaderView::section {
    background-color: #1E293B;
    color: #CBD5E1;
    border: 1px solid #334155;
    padding: 6px 8px;
    font-weight: 600;
}
QGroupBox, QFrame#SurfaceCard {
    background-color: #1E293B;
    border: 1px solid #334155;
    border-radius: 8px;
    margin-top: 10px;
    padding: 10px;
    font-weight: 600;
}
QGroupBox::title {
    subcontrol-origin: margin;
    left: 10px;
    padding: 0 6px;
    color: #5EEAD4;
}
QTabWidget::pane {
    border: 1px solid #334155;
    background-color: #1E293B;
}
QTabBar::tab {
    background-color: #0F172A;
    color: #94A3B8;
    padding: 8px 16px;
    border: 1px solid #334155;
}
QTabBar::tab:selected {
    background-color: #1E293B;
    color: #F8FAFC;
    border-top: 2px solid #267F70;
}
QLabel#BannerTitle {
    font-size: 16px;
    font-weight: 700;
    color: #F8FAFC;
}
QLabel#ActiveSetPill {
    background-color: #134E4A;
    color: #CCFBF1;
    border: 1px solid #267F70;
    padding: 4px 10px;
    border-radius: 12px;
    font-weight: 600;
}
QLabel#OfflineBadge {
    background-color: #065F46;
    color: #D1FAE5;
    padding: 4px 10px;
    border-radius: 12px;
    font-weight: 600;
}
QLabel#KpiValue {
    font-size: 20px;
    font-weight: 700;
    color: #F8FAFC;
}
QLabel#MutedLabel {
    color: #94A3B8;
    font-size: 12px;
}
QLabel#AlertBanner {
    background-color: #7F1D1D;
    color: #FEE2E2;
    border: 1px solid #DC2626;
    border-radius: 6px;
    padding: 8px 12px;
    font-weight: 600;
}
"""

STUDIO_QSS = LIGHT_QSS


def get_stylesheet(theme: str = "light") -> str:
    return DARK_QSS if str(theme).strip().lower() == "dark" else LIGHT_QSS

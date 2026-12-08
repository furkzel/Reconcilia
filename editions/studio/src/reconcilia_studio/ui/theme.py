"""Functional Minimalism Light (default) & Dark Qt stylesheets matching DESIGN_SYSTEM.md."""
from __future__ import annotations

LIGHT_QSS = """
QMainWindow, QWidget {
    background-color: #F5F7FA;
    color: #0F172A;
    font-family: "Segoe UI", Arial, sans-serif;
    font-size: 13px;
}
QLabel {
    background-color: transparent;
}
QFrame#TopBar {
    background-color: #FFFFFF;
    border-bottom: 1px solid #DCE3E9;
}
QListWidget#NavRail {
    background-color: #FFFFFF;
    border: 1px solid #DCE3E9;
    border-radius: 8px;
    outline: 0;
    padding: 8px 6px;
}
QListWidget#NavRail::item {
    padding: 10px 14px;
    margin: 2px 4px;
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
    background-color: #FFFFFF;
    color: #1D3949;
    border: 1px solid #C3CED8;
    padding: 7px 14px;
    border-radius: 6px;
    font-weight: 600;
}
QPushButton:hover {
    background-color: #EDF2F7;
    border-color: #94A3B8;
}
QPushButton:focus {
    border: 2px solid #267F70;
}
QPushButton:disabled {
    background-color: #E2E8F0;
    border-color: #DCE3E9;
    color: #64748B;
}
QPushButton#PrimaryButton {
    background-color: #1D3949;
    color: #FFFFFF;
    border: 1px solid #1D3949;
}
QPushButton#PrimaryButton:hover {
    background-color: #267F70;
    border-color: #267F70;
}
QPushButton#PrimaryButton:disabled {
    background-color: #CBD5E1;
    border-color: #CBD5E1;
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
    border-color: #DC2626;
}
QPushButton#DangerButton:disabled {
    background-color: #E2E8F0;
    border-color: #DCE3E9;
    color: #64748B;
}
QPushButton#StepButton {
    background-color: #EDF2F7;
    color: #334155;
    border: 1px solid #DCE3E9;
    padding: 8px 12px;
    border-radius: 6px;
    font-weight: 600;
}
QPushButton#StepButton:hover:!checked {
    background-color: #E2E8F0;
    color: #0F172A;
}
QPushButton#StepButton:checked {
    background-color: #1D3949;
    color: #FFFFFF;
    border-color: #1D3949;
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
QTableView {
    alternate-background-color: #F8FAFC;
    gridline-color: #EEF2F6;
}
QLineEdit:focus, QComboBox:focus, QTableView:focus, QPlainTextEdit:focus {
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
QGroupBox, QFrame#SurfaceCard, QFrame#CardFrame {
    background-color: #FFFFFF;
    border: 1px solid #DCE3E9;
    border-radius: 8px;
}
QGroupBox {
    margin-top: 10px;
    padding: 12px 10px 10px 10px;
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
QLabel#SectionHeader {
    font-size: 14px;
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
QLabel#BadgePass {
    background-color: #DCFCE7;
    color: #15803D;
    border: 1px solid #86EFAC;
    padding: 4px 10px;
    border-radius: 12px;
    font-weight: 600;
}
QLabel#BadgeWarn {
    background-color: #FEF3C7;
    color: #92400E;
    border: 1px solid #FCD34D;
    padding: 4px 10px;
    border-radius: 12px;
    font-weight: 600;
}
QLabel#BadgeBlock {
    background-color: #FEE2E2;
    color: #B91C1C;
    border: 1px solid #FCA5A5;
    padding: 4px 10px;
    border-radius: 12px;
    font-weight: 600;
}
QLabel#BadgeNa {
    background-color: #EDF2F7;
    color: #475569;
    border: 1px solid #CBD5E1;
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
QLabel#AlertBanner, QFrame#AlertBanner {
    background-color: #FEE2E2;
    color: #B91C1C;
    border: 1px solid #FCA5A5;
    border-radius: 6px;
    padding: 8px 12px;
    font-weight: 600;
}
QFrame#AlertBanner QLabel {
    background-color: transparent;
    color: #B91C1C;
    font-weight: 600;
}
QFrame#DiagBannerAuto {
    background-color: #ECFDF5;
    border: 1px solid #10B981;
    border-radius: 8px;
}
QFrame#DiagBannerWarn {
    background-color: #FFFBEB;
    border: 1px solid #F59E0B;
    border-radius: 8px;
}
QFrame#DiagBannerAction {
    background-color: #EFF6FF;
    border: 1px solid #3B82F6;
    border-radius: 8px;
}
QFrame#DiagBannerBlock, QFrame#DiagBannerError {
    background-color: #FEF2F2;
    border: 1px solid #EF4444;
    border-radius: 8px;
}
QLabel#SheetWarnLabel, QLabel#StaleBanner, QLabel#WarnLabel {
    color: #92400E;
    background-color: #FEF3C7;
    border: 1px solid #FCD34D;
    border-radius: 4px;
    padding: 4px 8px;
    font-size: 12px;
    font-weight: 600;
}
QFrame#GuideCard {
    background-color: #FFFFFF;
    border: 2px solid #267F70;
    border-radius: 10px;
}
QFrame#GuideHighlight {
    background-color: transparent;
    border: 2px solid #267F70;
    border-radius: 8px;
}
"""

DARK_QSS = """
QMainWindow, QWidget {
    background-color: #0F172A;
    color: #E2E8F0;
    font-family: "Segoe UI", Arial, sans-serif;
    font-size: 13px;
}
QLabel {
    background-color: transparent;
}
QFrame#TopBar {
    background-color: #1E293B;
    border-bottom: 1px solid #334155;
}
QListWidget#NavRail {
    background-color: #1E293B;
    border: 1px solid #334155;
    border-radius: 8px;
    outline: 0;
    padding: 8px 6px;
}
QListWidget#NavRail::item {
    padding: 10px 14px;
    margin: 2px 4px;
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
    background-color: #1E293B;
    color: #E2E8F0;
    border: 1px solid #475569;
    padding: 7px 14px;
    border-radius: 6px;
    font-weight: 600;
}
QPushButton:hover {
    background-color: #334155;
    border-color: #64748B;
}
QPushButton:focus {
    border: 2px solid #2DD4BF;
}
QPushButton:disabled {
    background-color: #1E293B;
    border-color: #334155;
    color: #64748B;
}
QPushButton#PrimaryButton {
    background-color: #267F70;
    color: #FFFFFF;
    border: 1px solid #267F70;
}
QPushButton#PrimaryButton:hover {
    background-color: #2E9685;
    border-color: #2E9685;
}
QPushButton#PrimaryButton:disabled {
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
QPushButton#DangerButton:hover {
    background-color: #EF4444;
    border-color: #EF4444;
}
QPushButton#DangerButton:disabled {
    background-color: #334155;
    border-color: #334155;
    color: #64748B;
}
QPushButton#StepButton {
    background-color: #1E293B;
    color: #CBD5E1;
    border: 1px solid #334155;
    padding: 8px 12px;
    border-radius: 6px;
    font-weight: 600;
}
QPushButton#StepButton:hover:!checked {
    background-color: #334155;
    color: #F8FAFC;
}
QPushButton#StepButton:checked {
    background-color: #267F70;
    color: #FFFFFF;
    border-color: #2DD4BF;
}
QLineEdit, QComboBox, QPlainTextEdit, QTableView, QListWidget {
    background-color: #1E293B;
    border: 1px solid #334155;
    border-radius: 6px;
    padding: 5px 8px;
    color: #F8FAFC;
    selection-background-color: #267F70;
    selection-color: #FFFFFF;
}
QTableView {
    alternate-background-color: #162231;
    gridline-color: #243647;
}
QLineEdit:focus, QComboBox:focus, QTableView:focus, QPlainTextEdit:focus {
    border: 1px solid #2DD4BF;
}
QHeaderView::section {
    background-color: #1E293B;
    color: #CBD5E1;
    border: 1px solid #334155;
    padding: 6px 8px;
    font-weight: 600;
}
QGroupBox, QFrame#SurfaceCard, QFrame#CardFrame {
    background-color: #1E293B;
    border: 1px solid #334155;
    border-radius: 8px;
}
QGroupBox {
    margin-top: 10px;
    padding: 12px 10px 10px 10px;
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
    border-radius: 6px;
}
QTabBar::tab {
    background-color: #0F172A;
    color: #94A3B8;
    padding: 8px 16px;
    border: 1px solid #334155;
    border-bottom: none;
    border-top-left-radius: 6px;
    border-top-right-radius: 6px;
    margin-right: 2px;
    font-weight: 600;
}
QTabBar::tab:selected {
    background-color: #1E293B;
    color: #F8FAFC;
    border-top: 2px solid #2DD4BF;
}
QLabel#BannerTitle {
    font-size: 16px;
    font-weight: 700;
    color: #F8FAFC;
}
QLabel#SectionHeader {
    font-size: 14px;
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
QLabel#BadgePass {
    background-color: #064E3B;
    color: #A7F3D0;
    border: 1px solid #10B981;
    padding: 4px 10px;
    border-radius: 12px;
    font-weight: 600;
}
QLabel#BadgeWarn {
    background-color: #78350F;
    color: #FDE68A;
    border: 1px solid #F59E0B;
    padding: 4px 10px;
    border-radius: 12px;
    font-weight: 600;
}
QLabel#BadgeBlock {
    background-color: #7F1D1D;
    color: #FECACA;
    border: 1px solid #EF4444;
    padding: 4px 10px;
    border-radius: 12px;
    font-weight: 600;
}
QLabel#BadgeNa {
    background-color: #1E293B;
    color: #CBD5E1;
    border: 1px solid #475569;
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
QLabel#AlertBanner, QFrame#AlertBanner {
    background-color: #7F1D1D;
    color: #FEE2E2;
    border: 1px solid #DC2626;
    border-radius: 6px;
    padding: 8px 12px;
    font-weight: 600;
}
QFrame#AlertBanner QLabel {
    background-color: transparent;
    color: #FEE2E2;
    font-weight: 600;
}
QFrame#DiagBannerAuto {
    background-color: #064E3B;
    border: 1px solid #10B981;
    border-radius: 8px;
}
QFrame#DiagBannerWarn {
    background-color: #451A03;
    border: 1px solid #F59E0B;
    border-radius: 8px;
}
QFrame#DiagBannerAction {
    background-color: #1E3A8A;
    border: 1px solid #60A5FA;
    border-radius: 8px;
}
QFrame#DiagBannerBlock, QFrame#DiagBannerError {
    background-color: #7F1D1D;
    border: 1px solid #EF4444;
    border-radius: 8px;
}
QLabel#SheetWarnLabel, QLabel#StaleBanner, QLabel#WarnLabel {
    color: #FDE68A;
    background-color: #78350F;
    border: 1px solid #F59E0B;
    border-radius: 4px;
    padding: 4px 8px;
    font-size: 12px;
    font-weight: 600;
}
QFrame#GuideCard {
    background-color: #1E293B;
    border: 2px solid #2DD4BF;
    border-radius: 10px;
}
QFrame#GuideHighlight {
    background-color: transparent;
    border: 2px solid #2DD4BF;
    border-radius: 8px;
}
"""

STUDIO_QSS = LIGHT_QSS


_CHECKBOX_LIGHT = """
QCheckBox { spacing: 8px; }
QCheckBox::indicator { width: 16px; height: 16px; border: 1px solid #64748B; border-radius: 3px; background: #FFFFFF; }
QCheckBox::indicator:checked { background: #1E3A5F; border-color: #1E3A5F; }
QCheckBox::indicator:disabled { background: #E2E8F0; border-color: #CBD5E1; }
QCheckBox:focus { outline: none; }
QCheckBox::indicator:focus { border: 2px solid #2563EB; }
"""
_CHECKBOX_DARK = """
QCheckBox { spacing: 8px; }
QCheckBox::indicator { width: 16px; height: 16px; border: 1px solid #94A3B8; border-radius: 3px; background: #0F172A; }
QCheckBox::indicator:checked { background: #38BDF8; border-color: #38BDF8; }
QCheckBox::indicator:disabled { background: #1E293B; border-color: #334155; }
QCheckBox::indicator:focus { border: 2px solid #7DD3FC; }
"""


def get_stylesheet(theme: str = "light") -> str:
    if str(theme).strip().lower() == "dark":
        return DARK_QSS + _CHECKBOX_DARK
    return LIGHT_QSS + _CHECKBOX_LIGHT

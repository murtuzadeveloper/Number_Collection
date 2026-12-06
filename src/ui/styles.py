"""Modern Dark and Light QSS stylesheets for NextGenAI Excel Contact Extractor."""

from __future__ import annotations

DARK_STYLESHEET = """
QMainWindow, QWidget#CentralRoot, QScrollArea, QWidget#ScrollContent {
    background-color: #0B1120;
    color: #F1F5F9;
    font-family: "Segoe UI", "Calibri", sans-serif;
    font-size: 10pt;
}

QScrollArea {
    border: none;
}

QFrame#HeaderBar {
    background-color: #111827;
    border: 1px solid #1E293B;
    border-radius: 12px;
}

QLabel#BrandTitle {
    font-size: 15pt;
    font-weight: 700;
    color: #F8FAFC;
}

QLabel#BrandSubtitle {
    font-size: 9pt;
    color: #94A3B8;
}

QLabel#PrivacyBadge {
    background-color: #0F2E2B;
    color: #2DD4BF;
    border: 1px solid #115E59;
    border-radius: 12px;
    padding: 4px 12px;
    font-size: 8.5pt;
    font-weight: 600;
}

QFrame#Card {
    background-color: #111827;
    border: 1px solid #1E293B;
    border-radius: 12px;
}

QLabel#CardTitle {
    font-size: 10.5pt;
    font-weight: 700;
    color: #E2E8F0;
}

QLabel#MutedText {
    color: #94A3B8;
    font-size: 9pt;
}

QFrame#DropZone {
    background-color: #0F172A;
    border: 2px dashed #334155;
    border-radius: 10px;
}

QFrame#DropZone[dragActive="true"] {
    background-color: #0F2942;
    border: 2px dashed #14B8A6;
}

QLabel#DropTitle {
    font-size: 11pt;
    font-weight: 600;
    color: #F8FAFC;
}

QLabel#FilePill {
    background-color: #1E293B;
    color: #E2E8F0;
    border: 1px solid #334155;
    border-radius: 8px;
    padding: 6px 12px;
    font-size: 9pt;
}

QFrame#StatCard {
    background-color: #111827;
    border: 1px solid #1E293B;
    border-radius: 10px;
}

QLabel#StatLabel {
    color: #94A3B8;
    font-size: 8.5pt;
    font-weight: 600;
}

QLabel#StatValue {
    color: #F8FAFC;
    font-size: 16pt;
    font-weight: 700;
}

QLabel#StatValueAccent {
    color: #2DD4BF;
    font-size: 16pt;
    font-weight: 700;
}

QLabel#StatValueWarn {
    color: #FBBF24;
    font-size: 16pt;
    font-weight: 700;
}

QFrame#SavedBanner {
    background-color: #0B2922;
    border: 1px solid #115E59;
    border-radius: 10px;
}

QLabel#SavedBannerText {
    color: #5EEAD4;
    font-size: 9.5pt;
    font-weight: 600;
}

QFrame#ErrorBanner {
    background-color: #2D1215;
    border: 1px solid #7F1D1D;
    border-radius: 10px;
}

QLabel#ErrorBannerText {
    color: #FCA5A5;
    font-size: 9.5pt;
    font-weight: 600;
}

QPushButton {
    background-color: #1E293B;
    color: #F1F5F9;
    border: 1px solid #334155;
    border-radius: 8px;
    padding: 6px 14px;
    font-weight: 600;
}

QPushButton:hover {
    background-color: #334155;
    border-color: #475569;
}

QPushButton:pressed {
    background-color: #0F172A;
}

QPushButton:disabled {
    background-color: #111827;
    color: #475569;
    border-color: #1E293B;
}

QPushButton#PrimaryBtn {
    background-color: #0D9488;
    color: #FFFFFF;
    border: 1px solid #14B8A6;
}

QPushButton#PrimaryBtn:hover {
    background-color: #0F766E;
}

QPushButton#PrimaryBtn:disabled {
    background-color: #134E4A;
    color: #64748B;
    border-color: #115E59;
}

QPushButton#ExportBtn {
    background-color: #2563EB;
    color: #FFFFFF;
    border: 1px solid #3B82F6;
}

QPushButton#ExportBtn:hover {
    background-color: #1D4ED8;
}

QPushButton#ExportBtn:disabled {
    background-color: #1E3A8A;
    color: #64748B;
    border-color: #1E40AF;
}

QComboBox, QLineEdit {
    background-color: #0F172A;
    color: #F1F5F9;
    border: 1px solid #334155;
    border-radius: 8px;
    padding: 4px 10px;
}

QComboBox:hover, QLineEdit:hover {
    border-color: #475569;
}

QComboBox:focus, QLineEdit:focus {
    border-color: #14B8A6;
}

QComboBox::drop-down {
    border: none;
    width: 24px;
}

QComboBox QAbstractItemView {
    background-color: #0F172A;
    color: #F1F5F9;
    border: 1px solid #334155;
    selection-background-color: #0D9488;
}

QCheckBox {
    spacing: 8px;
    color: #E2E8F0;
}

QProgressBar {
    background-color: #0F172A;
    border: 1px solid #1E293B;
    border-radius: 6px;
    text-align: center;
    color: #F8FAFC;
    font-size: 8.5pt;
    font-weight: 600;
}

QProgressBar::chunk {
    background-color: #14B8A6;
    border-radius: 5px;
}

QTabWidget::pane {
    border: 1px solid #1E293B;
    border-radius: 10px;
    background-color: #111827;
    top: -1px;
}

QTabBar::tab {
    background-color: #0F172A;
    color: #94A3B8;
    border: 1px solid #1E293B;
    border-bottom: none;
    border-top-left-radius: 8px;
    border-top-right-radius: 8px;
    padding: 8px 16px;
    margin-right: 4px;
    font-weight: 600;
}

QTabBar::tab:selected {
    background-color: #111827;
    color: #2DD4BF;
    border-color: #334155;
}

QTableView {
    background-color: #0F172A;
    alternate-background-color: #131C31;
    color: #E2E8F0;
    gridline-color: #1E293B;
    border: none;
    selection-background-color: #115E59;
    selection-color: #FFFFFF;
}

QHeaderView::section {
    background-color: #1E293B;
    color: #F8FAFC;
    padding: 7px 10px;
    border: none;
    border-right: 1px solid #334155;
    border-bottom: 1px solid #334155;
    font-weight: 700;
}

QPlainTextEdit {
    background-color: #0F172A;
    color: #CBD5E1;
    border: none;
    font-family: "Consolas", "Courier New", monospace;
    font-size: 9pt;
    padding: 8px;
}
"""

LIGHT_STYLESHEET = """
QMainWindow, QWidget#CentralRoot, QScrollArea, QWidget#ScrollContent {
    background-color: #F1F5F9;
    color: #0F172A;
    font-family: "Segoe UI", "Calibri", sans-serif;
    font-size: 10pt;
}

QScrollArea {
    border: none;
}

QFrame#HeaderBar {
    background-color: #FFFFFF;
    border: 1px solid #E2E8F0;
    border-radius: 12px;
}

QLabel#BrandTitle {
    font-size: 15pt;
    font-weight: 700;
    color: #0F172A;
}

QLabel#BrandSubtitle {
    font-size: 9pt;
    color: #64748B;
}

QLabel#PrivacyBadge {
    background-color: #CCFBF1;
    color: #0F766E;
    border: 1px solid #99F6E4;
    border-radius: 12px;
    padding: 4px 12px;
    font-size: 8.5pt;
    font-weight: 600;
}

QFrame#Card {
    background-color: #FFFFFF;
    border: 1px solid #E2E8F0;
    border-radius: 12px;
}

QLabel#CardTitle {
    font-size: 10.5pt;
    font-weight: 700;
    color: #0F172A;
}

QLabel#MutedText {
    color: #64748B;
    font-size: 9pt;
}

QFrame#DropZone {
    background-color: #F8FAFC;
    border: 2px dashed #CBD5E1;
    border-radius: 10px;
}

QFrame#DropZone[dragActive="true"] {
    background-color: #F0FDFA;
    border: 2px dashed #0D9488;
}

QLabel#DropTitle {
    font-size: 11pt;
    font-weight: 600;
    color: #0F172A;
}

QLabel#FilePill {
    background-color: #F1F5F9;
    color: #1E293B;
    border: 1px solid #CBD5E1;
    border-radius: 8px;
    padding: 6px 12px;
    font-size: 9pt;
}

QFrame#StatCard {
    background-color: #FFFFFF;
    border: 1px solid #E2E8F0;
    border-radius: 10px;
}

QLabel#StatLabel {
    color: #64748B;
    font-size: 8.5pt;
    font-weight: 600;
}

QLabel#StatValue {
    color: #0F172A;
    font-size: 16pt;
    font-weight: 700;
}

QLabel#StatValueAccent {
    color: #0F766E;
    font-size: 16pt;
    font-weight: 700;
}

QLabel#StatValueWarn {
    color: #D97706;
    font-size: 16pt;
    font-weight: 700;
}

QFrame#SavedBanner {
    background-color: #ECFDF5;
    border: 1px solid #A7F3D0;
    border-radius: 10px;
}

QLabel#SavedBannerText {
    color: #065F46;
    font-size: 9.5pt;
    font-weight: 600;
}

QFrame#ErrorBanner {
    background-color: #FEF2F2;
    border: 1px solid #FECACA;
    border-radius: 10px;
}

QLabel#ErrorBannerText {
    color: #991B1B;
    font-size: 9.5pt;
    font-weight: 600;
}

QPushButton {
    background-color: #F8FAFC;
    color: #0F172A;
    border: 1px solid #CBD5E1;
    border-radius: 8px;
    padding: 6px 14px;
    font-weight: 600;
}

QPushButton:hover {
    background-color: #E2E8F0;
}

QPushButton:pressed {
    background-color: #CBD5E1;
}

QPushButton:disabled {
    background-color: #F8FAFC;
    color: #94A3B8;
    border-color: #E2E8F0;
}

QPushButton#PrimaryBtn {
    background-color: #0D9488;
    color: #FFFFFF;
    border: 1px solid #0F766E;
}

QPushButton#PrimaryBtn:hover {
    background-color: #0F766E;
}

QPushButton#PrimaryBtn:disabled {
    background-color: #99F6E4;
    color: #FFFFFF;
    border-color: #99F6E4;
}

QPushButton#ExportBtn {
    background-color: #2563EB;
    color: #FFFFFF;
    border: 1px solid #1D4ED8;
}

QPushButton#ExportBtn:hover {
    background-color: #1D4ED8;
}

QPushButton#ExportBtn:disabled {
    background-color: #BFDBFE;
    color: #FFFFFF;
    border-color: #BFDBFE;
}

QComboBox, QLineEdit {
    background-color: #FFFFFF;
    color: #0F172A;
    border: 1px solid #CBD5E1;
    border-radius: 8px;
    padding: 4px 10px;
}

QComboBox:hover, QLineEdit:hover {
    border-color: #94A3B8;
}

QComboBox:focus, QLineEdit:focus {
    border-color: #0D9488;
}

QComboBox::drop-down {
    border: none;
    width: 24px;
}

QComboBox QAbstractItemView {
    background-color: #FFFFFF;
    color: #0F172A;
    border: 1px solid #CBD5E1;
    selection-background-color: #0D9488;
    selection-color: #FFFFFF;
}

QCheckBox {
    spacing: 8px;
    color: #1E293B;
}

QProgressBar {
    background-color: #E2E8F0;
    border: 1px solid #CBD5E1;
    border-radius: 6px;
    text-align: center;
    color: #0F172A;
    font-size: 8.5pt;
    font-weight: 600;
}

QProgressBar::chunk {
    background-color: #0D9488;
    border-radius: 5px;
}

QTabWidget::pane {
    border: 1px solid #E2E8F0;
    border-radius: 10px;
    background-color: #FFFFFF;
    top: -1px;
}

QTabBar::tab {
    background-color: #E2E8F0;
    color: #475569;
    border: 1px solid #CBD5E1;
    border-bottom: none;
    border-top-left-radius: 8px;
    border-top-right-radius: 8px;
    padding: 8px 16px;
    margin-right: 4px;
    font-weight: 600;
}

QTabBar::tab:selected {
    background-color: #FFFFFF;
    color: #0F766E;
    border-color: #E2E8F0;
}

QTableView {
    background-color: #FFFFFF;
    alternate-background-color: #F8FAFC;
    color: #0F172A;
    gridline-color: #E2E8F0;
    border: none;
    selection-background-color: #CCFBF1;
    selection-color: #0F172A;
}

QHeaderView::section {
    background-color: #F1F5F9;
    color: #0F172A;
    padding: 7px 10px;
    border: none;
    border-right: 1px solid #E2E8F0;
    border-bottom: 1px solid #E2E8F0;
    font-weight: 700;
}

QPlainTextEdit {
    background-color: #F8FAFC;
    color: #1E293B;
    border: none;
    font-family: "Consolas", "Courier New", monospace;
    font-size: 9pt;
    padding: 8px;
}
"""

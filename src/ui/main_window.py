"""Main desktop dashboard window for NextGenAI Excel Contact Extractor."""

from __future__ import annotations

import logging
import os
import subprocess
import sys
from pathlib import Path

from PySide6.QtCore import Qt, QUrl
from PySide6.QtGui import QCloseEvent, QDesktopServices
from PySide6.QtWidgets import (
    QApplication,
    QCheckBox,
    QComboBox,
    QFileDialog,
    QFrame,
    QGridLayout,
    QHBoxLayout,
    QHeaderView,
    QLabel,
    QLineEdit,
    QMainWindow,
    QMessageBox,
    QPlainTextEdit,
    QProgressBar,
    QPushButton,
    QScrollArea,
    QSizePolicy,
    QTabWidget,
    QTableView,
    QVBoxLayout,
    QWidget,
)

from src import __app_name__, __version__
from src.core.column_mapper import ColumnMapping, detect_columns
from src.core.excel_exporter import DEFAULT_EXPORT_FILENAME, OUTPUT_HEADERS
from src.core.file_loader import LoadedSpreadsheet
from src.core.processor import ProcessingResult
from src.ui.styles import DARK_STYLESHEET, LIGHT_STYLESHEET
from src.ui.widgets import DropZoneWidget, FastTableModel, StatCard
from src.ui.worker import ExportExcelWorker, FileLoadWorker, ProcessContactsWorker
from src.utils.config import AppConfig, ConfigManager
from src.utils.logger import QtLogEmitter

logger = logging.getLogger(__name__)


class MainWindow(QMainWindow):
    """Main dashboard window for NextGenAI — Excel Contact Extractor."""

    def __init__(self, log_emitter: QtLogEmitter | None = None) -> None:
        super().__init__()
        self.setWindowTitle(__app_name__)
        self.resize(1240, 880)
        self.setMinimumSize(920, 620)

        self.config_manager = ConfigManager()
        self.config: AppConfig = self.config_manager.load()

        self._spreadsheet: LoadedSpreadsheet | None = None
        self._result: ProcessingResult | None = None
        self._last_saved_path: Path | None = None
        self._active_worker: FileLoadWorker | ProcessContactsWorker | ExportExcelWorker | None = None

        self._raw_model = FastTableModel(self)
        self._cleaned_model = FastTableModel(self)

        self._build_ui()
        self._cleaned_model.set_data(list(OUTPUT_HEADERS), [])
        self.cleaned_table.setColumnWidth(0, 360)
        self.cleaned_table.setColumnWidth(1, 240)
        self._apply_theme(self.config.theme)

        if log_emitter is not None:
            log_emitter.log_message.connect(self._append_log_line)

        logger.info("%s v%s started (local mode).", __app_name__, __version__)

    def _build_ui(self) -> None:
        scroll = QScrollArea()
        scroll.setWidgetResizable(True)
        scroll.setFrameShape(QFrame.Shape.NoFrame)
        self.setCentralWidget(scroll)

        root = QWidget()
        root.setObjectName("ScrollContent")
        scroll.setWidget(root)

        main_layout = QVBoxLayout(root)
        main_layout.setContentsMargins(16, 14, 16, 14)
        main_layout.setSpacing(12)

        # --- Top Header ---
        header_bar = QFrame()
        header_bar.setObjectName("HeaderBar")
        header_bar.setSizePolicy(QSizePolicy.Policy.Expanding, QSizePolicy.Policy.Fixed)
        header_layout = QHBoxLayout(header_bar)
        header_layout.setContentsMargins(16, 12, 16, 12)
        header_layout.setSpacing(12)

        brand_col = QVBoxLayout()
        brand_col.setSpacing(2)
        title_lbl = QLabel(__app_name__)
        title_lbl.setObjectName("BrandTitle")
        sub_lbl = QLabel(
            f"Extract Company Name & Combined Phone / WhatsApp • One Number Per Row (03XXXXXXXXX) • v{__version__}"
        )
        sub_lbl.setObjectName("BrandSubtitle")
        brand_col.addWidget(title_lbl)
        brand_col.addWidget(sub_lbl)

        privacy_badge = QLabel("100% Local Processing")
        privacy_badge.setObjectName("PrivacyBadge")

        self.theme_btn = QPushButton("Switch to Light Mode")
        self.theme_btn.setFixedHeight(34)
        self.theme_btn.setCursor(Qt.CursorShape.PointingHandCursor)
        self.theme_btn.clicked.connect(self._toggle_theme)

        header_layout.addLayout(brand_col)
        header_layout.addStretch()
        header_layout.addWidget(privacy_badge)
        header_layout.addWidget(self.theme_btn)
        main_layout.addWidget(header_bar)

        # --- Top Controls Row (Upload + Mapping/Output) ---
        top_controls = QHBoxLayout()
        top_controls.setSpacing(12)

        # Left: File Upload DropZone Card
        upload_card = QFrame()
        upload_card.setObjectName("Card")
        upload_card.setMinimumHeight(296)
        upload_card.setSizePolicy(QSizePolicy.Policy.Expanding, QSizePolicy.Policy.Minimum)
        upload_layout = QVBoxLayout(upload_card)
        upload_layout.setContentsMargins(14, 14, 14, 14)
        upload_layout.setSpacing(10)

        upload_title = QLabel("1. Upload Source File")
        upload_title.setObjectName("CardTitle")
        upload_layout.addWidget(upload_title)

        self.drop_zone = DropZoneWidget()
        self.drop_zone.browse_clicked.connect(self._browse_source_file)
        self.drop_zone.file_dropped.connect(self._load_file)
        self.drop_zone.preview_clicked.connect(self._show_raw_preview)
        upload_layout.addWidget(self.drop_zone, stretch=1)

        top_controls.addWidget(upload_card, stretch=5)

        # Right: Column Mapping & Output Settings Card
        config_card = QFrame()
        config_card.setObjectName("Card")
        config_card.setMinimumHeight(296)
        config_card.setSizePolicy(QSizePolicy.Policy.Expanding, QSizePolicy.Policy.Minimum)
        config_layout = QVBoxLayout(config_card)
        config_layout.setContentsMargins(16, 14, 16, 14)
        config_layout.setSpacing(10)

        mapping_header = QHBoxLayout()
        mapping_title = QLabel("2. Column Mapping & Export Settings")
        mapping_title.setObjectName("CardTitle")
        self.mapping_status_lbl = QLabel("Upload a file to detect columns")
        self.mapping_status_lbl.setObjectName("MutedText")
        mapping_header.addWidget(mapping_title)
        mapping_header.addStretch()
        mapping_header.addWidget(self.mapping_status_lbl)
        config_layout.addLayout(mapping_header)

        grid = QGridLayout()
        grid.setHorizontalSpacing(12)
        grid.setVerticalSpacing(10)

        grid.addWidget(QLabel("Company Name Column:"), 0, 0)
        self.company_combo = QComboBox()
        self.company_combo.setFixedHeight(34)
        self.company_combo.addItem("(Not Mapped)", None)
        grid.addWidget(self.company_combo, 0, 1)

        grid.addWidget(QLabel("Phone Column:"), 1, 0)
        self.phone_combo = QComboBox()
        self.phone_combo.setFixedHeight(34)
        self.phone_combo.addItem("(None)", None)
        grid.addWidget(self.phone_combo, 1, 1)

        grid.addWidget(QLabel("WhatsApp Column:"), 2, 0)
        self.whatsapp_combo = QComboBox()
        self.whatsapp_combo.setFixedHeight(34)
        self.whatsapp_combo.addItem("(None)", None)
        grid.addWidget(self.whatsapp_combo, 2, 1)

        grid.addWidget(QLabel("Output Folder:"), 3, 0)
        folder_row = QHBoxLayout()
        folder_row.setSpacing(8)
        self.output_folder_edit = QLineEdit(self.config.last_output_folder)
        self.output_folder_edit.setFixedHeight(34)
        self.output_folder_edit.setReadOnly(True)
        self.browse_folder_btn = QPushButton("Select Folder")
        self.browse_folder_btn.setFixedHeight(34)
        self.browse_folder_btn.setMinimumWidth(115)
        self.browse_folder_btn.setCursor(Qt.CursorShape.PointingHandCursor)
        self.browse_folder_btn.clicked.connect(self._select_output_folder)
        folder_row.addWidget(self.output_folder_edit, stretch=1)
        folder_row.addWidget(self.browse_folder_btn)
        grid.addLayout(folder_row, 3, 1)

        grid.setColumnStretch(1, 1)
        config_layout.addLayout(grid)

        toggles_col = QVBoxLayout()
        toggles_col.setSpacing(6)

        self.dedup_companies_chk = QCheckBox("Remove duplicate company records")
        self.dedup_companies_chk.setChecked(self.config.remove_duplicate_companies)
        self.dedup_companies_chk.setToolTip(
            "Deduplicate rows sharing the same Company Name (merges unique Phone & WhatsApp numbers)."
        )
        self.dedup_companies_chk.toggled.connect(self._save_preferences)

        self.auto_save_chk = QCheckBox(
            f"Auto-save {DEFAULT_EXPORT_FILENAME} after processing"
        )
        self.auto_save_chk.setChecked(self.config.auto_save_after_processing)
        self.auto_save_chk.toggled.connect(self._save_preferences)

        toggles_col.addWidget(self.dedup_companies_chk)
        toggles_col.addWidget(self.auto_save_chk)
        config_layout.addLayout(toggles_col)

        top_controls.addWidget(config_card, stretch=6)
        main_layout.addLayout(top_controls)

        # --- Action & Progress Card ---
        action_card = QFrame()
        action_card.setObjectName("Card")
        action_card.setSizePolicy(QSizePolicy.Policy.Expanding, QSizePolicy.Policy.Minimum)
        action_layout = QVBoxLayout(action_card)
        action_layout.setContentsMargins(16, 12, 16, 12)
        action_layout.setSpacing(10)

        btn_bar = QHBoxLayout()
        btn_bar.setSpacing(10)

        self.process_btn = QPushButton("Start Processing")
        self.process_btn.setObjectName("PrimaryBtn")
        self.process_btn.setFixedHeight(36)
        self.process_btn.setMinimumWidth(145)
        self.process_btn.setEnabled(False)
        self.process_btn.setCursor(Qt.CursorShape.PointingHandCursor)
        self.process_btn.clicked.connect(self._start_processing)

        self.save_excel_btn = QPushButton("Download / Save Excel")
        self.save_excel_btn.setObjectName("ExportBtn")
        self.save_excel_btn.setFixedHeight(36)
        self.save_excel_btn.setMinimumWidth(165)
        self.save_excel_btn.setEnabled(False)
        self.save_excel_btn.setCursor(Qt.CursorShape.PointingHandCursor)
        self.save_excel_btn.clicked.connect(self._save_excel_to_output_folder)

        self.save_as_btn = QPushButton("Save As...")
        self.save_as_btn.setFixedHeight(36)
        self.save_as_btn.setMinimumWidth(100)
        self.save_as_btn.setEnabled(False)
        self.save_as_btn.setCursor(Qt.CursorShape.PointingHandCursor)
        self.save_as_btn.clicked.connect(self._save_excel_as)

        self.open_folder_btn = QPushButton("Open Output Folder")
        self.open_folder_btn.setFixedHeight(36)
        self.open_folder_btn.setMinimumWidth(150)
        self.open_folder_btn.setCursor(Qt.CursorShape.PointingHandCursor)
        self.open_folder_btn.clicked.connect(self._open_output_folder)

        btn_bar.addWidget(self.process_btn)
        btn_bar.addWidget(self.save_excel_btn)
        btn_bar.addWidget(self.save_as_btn)
        btn_bar.addWidget(self.open_folder_btn)
        btn_bar.addStretch()

        self.status_label = QLabel("Ready. Upload an Excel (.xlsx, .xls) or CSV file to begin.")
        self.status_label.setObjectName("MutedText")
        btn_bar.addWidget(self.status_label)

        action_layout.addLayout(btn_bar)

        self.progress_bar = QProgressBar()
        self.progress_bar.setFixedHeight(22)
        self.progress_bar.setRange(0, 100)
        self.progress_bar.setValue(0)
        action_layout.addWidget(self.progress_bar)

        # Saved File Banner (hidden until saved)
        self.saved_banner = QFrame()
        self.saved_banner.setObjectName("SavedBanner")
        self.saved_banner.setVisible(False)
        saved_row = QHBoxLayout(self.saved_banner)
        saved_row.setContentsMargins(12, 8, 12, 8)
        self.saved_banner_lbl = QLabel("")
        self.saved_banner_lbl.setObjectName("SavedBannerText")
        self.saved_banner_lbl.setWordWrap(True)
        self.copy_path_btn = QPushButton("Copy Path")
        self.copy_path_btn.setFixedHeight(32)
        self.copy_path_btn.setCursor(Qt.CursorShape.PointingHandCursor)
        self.copy_path_btn.clicked.connect(self._copy_saved_path)
        saved_row.addWidget(self.saved_banner_lbl, stretch=1)
        saved_row.addWidget(self.copy_path_btn)
        action_layout.addWidget(self.saved_banner)

        # Error Banner (hidden unless an error occurs)
        self.error_banner = QFrame()
        self.error_banner.setObjectName("ErrorBanner")
        self.error_banner.setVisible(False)
        err_row = QHBoxLayout(self.error_banner)
        err_row.setContentsMargins(12, 8, 12, 8)
        self.error_banner_lbl = QLabel("")
        self.error_banner_lbl.setObjectName("ErrorBannerText")
        self.error_banner_lbl.setWordWrap(True)
        dismiss_err_btn = QPushButton("Dismiss")
        dismiss_err_btn.setFixedHeight(32)
        dismiss_err_btn.clicked.connect(lambda: self.error_banner.setVisible(False))
        err_row.addWidget(self.error_banner_lbl, stretch=1)
        err_row.addWidget(dismiss_err_btn)
        action_layout.addWidget(self.error_banner)

        main_layout.addWidget(action_card)

        # --- KPI Metrics Row ---
        stats_row = QHBoxLayout()
        stats_row.setSpacing(10)

        self.card_total_companies = StatCard("Companies With Numbers")
        self.card_valid_numbers = StatCard("Valid Mobile Numbers", "StatValueAccent")
        self.card_invalid_numbers = StatCard("Invalid / Ignored Numbers", "StatValueWarn")
        self.card_dup_numbers = StatCard("Duplicate Numbers Removed")
        self.card_dup_companies = StatCard("Duplicate Companies Removed")

        for card in (
            self.card_total_companies,
            self.card_valid_numbers,
            self.card_invalid_numbers,
            self.card_dup_numbers,
            self.card_dup_companies,
        ):
            stats_row.addWidget(card)

        main_layout.addLayout(stats_row)

        # --- Bottom Preview & Log Area ---
        preview_card = QFrame()
        preview_card.setObjectName("Card")
        preview_card.setMinimumHeight(260)
        preview_layout = QVBoxLayout(preview_card)
        preview_layout.setContentsMargins(14, 12, 14, 12)
        preview_layout.setSpacing(8)

        search_row = QHBoxLayout()
        search_row.setSpacing(10)
        self.search_input = QLineEdit()
        self.search_input.setFixedHeight(34)
        self.search_input.setPlaceholderText("Search preview by company name or phone number...")
        self.search_input.setClearButtonEnabled(True)
        self.search_input.textChanged.connect(self._apply_search_filter)
        self.preview_count_lbl = QLabel("0 rows")
        self.preview_count_lbl.setObjectName("MutedText")
        search_row.addWidget(self.search_input, stretch=1)
        search_row.addWidget(self.preview_count_lbl)
        preview_layout.addLayout(search_row)

        self.tabs = QTabWidget()
        self.tabs.currentChanged.connect(lambda _: self._update_preview_count_label())

        # Tab 1: Cleaned Output Table
        self.cleaned_table = QTableView()
        self.cleaned_table.setModel(self._cleaned_model)
        self.cleaned_table.setAlternatingRowColors(True)
        self.cleaned_table.setSelectionBehavior(QTableView.SelectionBehavior.SelectRows)
        self.cleaned_table.setSortingEnabled(False)
        self.cleaned_table.horizontalHeader().setSectionResizeMode(QHeaderView.ResizeMode.Interactive)
        self.cleaned_table.horizontalHeader().setStretchLastSection(True)
        self.tabs.addTab(self.cleaned_table, "Cleaned Output Preview")

        # Tab 2: Raw Source Table
        self.raw_table = QTableView()
        self.raw_table.setModel(self._raw_model)
        self.raw_table.setAlternatingRowColors(True)
        self.raw_table.setSelectionBehavior(QTableView.SelectionBehavior.SelectRows)
        self.raw_table.horizontalHeader().setSectionResizeMode(QHeaderView.ResizeMode.Interactive)
        self.tabs.addTab(self.raw_table, "Raw File Preview")

        # Tab 3: Activity Log
        self.log_view = QPlainTextEdit()
        self.log_view.setReadOnly(True)
        self.tabs.addTab(self.log_view, "Processing Log")

        preview_layout.addWidget(self.tabs, stretch=1)
        main_layout.addWidget(preview_card, stretch=1)

    # --- Theme & Preferences ---

    def _apply_theme(self, theme: str) -> None:
        app = QApplication.instance()
        if theme == "light":
            if app is not None:
                app.setStyleSheet(LIGHT_STYLESHEET)
            self.theme_btn.setText("Switch to Dark Mode")
        else:
            if app is not None:
                app.setStyleSheet(DARK_STYLESHEET)
            self.theme_btn.setText("Switch to Light Mode")
        self.config.theme = theme

    def _toggle_theme(self) -> None:
        new_theme = "light" if self.config.theme == "dark" else "dark"
        self._apply_theme(new_theme)
        self.config_manager.save(self.config)

    def _save_preferences(self) -> None:
        self.config.remove_duplicate_companies = self.dedup_companies_chk.isChecked()
        self.config.auto_save_after_processing = self.auto_save_chk.isChecked()
        self.config.last_output_folder = self.output_folder_edit.text().strip()
        self.config_manager.save(self.config)

    # --- File Loading & Preview ---

    def _browse_source_file(self) -> None:
        if self._is_busy():
            return
        start_dir = self.config.last_input_folder or self.config.last_output_folder
        file_path, _ = QFileDialog.getOpenFileName(
            self,
            "Select Excel or CSV File",
            start_dir,
            "Spreadsheets (*.xlsx *.xlsm *.xls *.csv);;Excel Files (*.xlsx *.xlsm *.xls);;CSV Files (*.csv);;All Files (*)",
        )
        if file_path:
            self._load_file(file_path)

    def _load_file(self, file_path: str) -> None:
        if self._is_busy():
            return
        path = Path(file_path)
        self.config.last_input_folder = str(path.parent)
        self.config_manager.save(self.config)

        self._hide_banners()
        self._result = None
        self._last_saved_path = None
        self._cleaned_model.set_data([], [])
        self._reset_stats()
        self.save_excel_btn.setEnabled(False)
        self.save_as_btn.setEnabled(False)
        self.process_btn.setEnabled(False)

        self.drop_zone.set_loading_state(path.name)
        self.status_label.setText(f"Loading {path.name}...")
        self.progress_bar.setValue(0)
        self._set_busy_controls(True)

        worker = FileLoadWorker(file_path)
        worker.progress.connect(self.progress_bar.setValue)
        worker.finished_load.connect(self._on_file_loaded)
        worker.failed.connect(self._on_worker_error)
        worker.finished.connect(self._clear_worker)
        self._active_worker = worker
        worker.start()

    def _on_file_loaded(self, sheet: LoadedSpreadsheet) -> None:
        self._spreadsheet = sheet
        size_bytes = sheet.file_path.stat().st_size if sheet.file_path.exists() else 0
        self.drop_zone.set_file_summary(sheet.file_name, sheet.total_records, size_bytes)

        self._raw_model.set_data(sheet.headers, sheet.rows)
        self._populate_column_combos(sheet.headers)

        # Auto-resize first few columns safely without slowing down large sheets
        for col_idx in range(min(len(sheet.headers), 12)):
            self.raw_table.setColumnWidth(col_idx, 160)

        self.tabs.setCurrentWidget(self.raw_table)
        self._update_preview_count_label()

        self.process_btn.setEnabled(sheet.total_records > 0)
        self.status_label.setText(
            f"Loaded '{sheet.file_name}' ({sheet.total_records:,} records). Ready to process."
        )
        self.progress_bar.setValue(100)
        self._set_busy_controls(False)
        logger.info(
            "Loaded '%s' (%s): %d rows, %d columns.",
            sheet.file_name,
            sheet.sheet_name,
            sheet.total_records,
            len(sheet.headers),
        )

    def _populate_column_combos(self, headers: list[str]) -> None:
        mapping = detect_columns(headers)

        for combo, none_label in (
            (self.company_combo, "(Not Mapped)"),
            (self.phone_combo, "(None)"),
            (self.whatsapp_combo, "(None)"),
        ):
            combo.blockSignals(True)
            combo.clear()
            combo.addItem(none_label, None)
            for idx, header in enumerate(headers):
                combo.addItem(header, idx)
            combo.blockSignals(False)

        self._select_combo_data(self.company_combo, mapping.company_col)
        self._select_combo_data(self.phone_combo, mapping.phone_col)
        self._select_combo_data(self.whatsapp_combo, mapping.whatsapp_col)

        detected_parts = []
        if mapping.company_col is not None:
            detected_parts.append("Company")
        if mapping.phone_col is not None:
            detected_parts.append("Phone")
        if mapping.whatsapp_col is not None:
            detected_parts.append("WhatsApp")

        if len(detected_parts) == 3:
            self.mapping_status_lbl.setText("Auto-detected all 3 columns")
        elif detected_parts:
            self.mapping_status_lbl.setText(
                f"Auto-detected: {', '.join(detected_parts)} (verify mapping)"
            )
        else:
            self.mapping_status_lbl.setText("Could not auto-detect — please map manually")

    @staticmethod
    def _select_combo_data(combo: QComboBox, target_idx: int | None) -> None:
        if target_idx is None:
            combo.setCurrentIndex(0)
            return
        idx = combo.findData(target_idx)
        combo.setCurrentIndex(idx if idx >= 0 else 0)

    def _current_mapping(self) -> ColumnMapping:
        return ColumnMapping(
            company_col=self.company_combo.currentData(),
            phone_col=self.phone_combo.currentData(),
            whatsapp_col=self.whatsapp_combo.currentData(),
        )

    def _show_raw_preview(self) -> None:
        if self._spreadsheet is None:
            return
        self.tabs.setCurrentWidget(self.raw_table)
        self._update_preview_count_label()

    # --- Processing & Export ---

    def _start_processing(self) -> None:
        if self._is_busy() or self._spreadsheet is None:
            return

        mapping = self._current_mapping()
        if mapping.company_col is None:
            self._show_error("Please select the 'Company Name' column before processing.")
            return
        if mapping.phone_col is None and mapping.whatsapp_col is None:
            self._show_error("Please select at least a 'Phone' or 'WhatsApp' column.")
            return

        self._hide_banners()
        self.progress_bar.setValue(0)
        self.status_label.setText("Processing contacts...")
        self._set_busy_controls(True)

        auto_save_path: Path | None = None
        if self.auto_save_chk.isChecked():
            out_dir = Path(self.output_folder_edit.text().strip() or self.config.last_output_folder)
            auto_save_path = out_dir / DEFAULT_EXPORT_FILENAME

        worker = ProcessContactsWorker(
            spreadsheet=self._spreadsheet,
            mapping=mapping,
            remove_duplicate_companies=self.dedup_companies_chk.isChecked(),
            auto_save_path=auto_save_path,
        )
        worker.progress.connect(self._on_process_progress)
        worker.finished_process.connect(self._on_process_finished)
        worker.failed.connect(self._on_worker_error)
        worker.finished.connect(self._clear_worker)
        self._active_worker = worker
        worker.start()

    def _on_process_progress(self, pct: int, message: str) -> None:
        self.progress_bar.setValue(pct)
        self.status_label.setText(message)

    def _on_process_finished(
        self, result: ProcessingResult, saved_path: Path | None
    ) -> None:
        self._result = result
        stats = result.stats

        self.card_total_companies.set_value(stats.companies_with_numbers)
        self.card_valid_numbers.set_value(stats.valid_mobile_numbers)
        self.card_invalid_numbers.set_value(stats.invalid_numbers_ignored)
        self.card_dup_numbers.set_value(stats.duplicate_numbers_removed)
        self.card_dup_companies.set_value(stats.duplicate_companies_removed)

        cleaned_rows = [
            (rec.company_name, rec.contact_number) for rec in result.records
        ]
        self._cleaned_model.set_data(list(OUTPUT_HEADERS), cleaned_rows)
        self._apply_search_filter(self.search_input.text())

        self.cleaned_table.setColumnWidth(0, 360)
        self.cleaned_table.setColumnWidth(1, 240)
        self.tabs.setCurrentWidget(self.cleaned_table)

        self.save_excel_btn.setEnabled(len(result.records) > 0)
        self.save_as_btn.setEnabled(len(result.records) > 0)
        self.progress_bar.setValue(100)
        self._set_busy_controls(False)

        if result.ignored_columns:
            logger.info("Ignored source columns: %s", ", ".join(result.ignored_columns))
        if stats.companies_skipped_no_number:
            logger.info(
                "Skipped %d companies with no valid mobile numbers.",
                stats.companies_skipped_no_number,
            )

        if saved_path is not None:
            self._show_saved_banner(saved_path)
            self.status_label.setText(
                f"Exported {stats.total_processed_records:,} rows ({stats.companies_with_numbers:,} companies) and saved Excel."
            )
        else:
            self.status_label.setText(
                f"Processed {stats.total_processed_records:,} rows ({stats.companies_with_numbers:,} companies). Click 'Download / Save Excel' to export."
            )

    def _select_output_folder(self) -> None:
        current = self.output_folder_edit.text().strip() or self.config.last_output_folder
        folder = QFileDialog.getExistingDirectory(self, "Select Output Folder", current)
        if folder:
            self.output_folder_edit.setText(folder)
            self._save_preferences()
            logger.info("Output folder set to: %s", folder)

    def _save_excel_to_output_folder(self) -> None:
        if self._is_busy() or self._result is None:
            return
        out_dir = Path(self.output_folder_edit.text().strip() or self.config.last_output_folder)
        target = out_dir / DEFAULT_EXPORT_FILENAME
        self._run_export(target)

    def _save_excel_as(self) -> None:
        if self._is_busy() or self._result is None:
            return
        out_dir = Path(self.output_folder_edit.text().strip() or self.config.last_output_folder)
        suggested = str(out_dir / DEFAULT_EXPORT_FILENAME)
        file_path, _ = QFileDialog.getSaveFileName(
            self,
            "Save Cleaned Excel File",
            suggested,
            "Excel Workbook (*.xlsx)",
        )
        if file_path:
            chosen = Path(file_path)
            self.output_folder_edit.setText(str(chosen.parent))
            self._save_preferences()
            self._run_export(chosen)

    def _run_export(self, target_path: Path) -> None:
        if self._result is None:
            return
        self._hide_banners()
        self.progress_bar.setValue(0)
        self.status_label.setText("Exporting cleaned Excel file...")
        self._set_busy_controls(True)

        src_path = self._spreadsheet.file_path if self._spreadsheet else None
        worker = ExportExcelWorker(
            records=self._result.records,
            output_path=target_path,
            source_file_path=src_path,
        )
        worker.progress.connect(self.progress_bar.setValue)
        worker.finished_export.connect(self._on_export_finished)
        worker.failed.connect(self._on_worker_error)
        worker.finished.connect(self._clear_worker)
        self._active_worker = worker
        worker.start()

    def _on_export_finished(self, saved_path: Path) -> None:
        self.progress_bar.setValue(100)
        self._set_busy_controls(False)
        self._show_saved_banner(saved_path)
        self.status_label.setText(f"Excel exported successfully: {saved_path.name}")

    def _show_saved_banner(self, saved_path: Path) -> None:
        self._last_saved_path = saved_path
        self.saved_banner_lbl.setText(f"Saved Excel File: {saved_path}")
        self.saved_banner.setVisible(True)

    def _copy_saved_path(self) -> None:
        if self._last_saved_path is None:
            return
        QApplication.clipboard().setText(str(self._last_saved_path))
        self.status_label.setText("Saved file path copied to clipboard.")

    def _open_output_folder(self) -> None:
        folder = Path(self.output_folder_edit.text().strip() or self.config.last_output_folder)
        if not folder.exists():
            folder.mkdir(parents=True, exist_ok=True)
        try:
            if sys.platform.startswith("win"):
                if self._last_saved_path is not None and self._last_saved_path.exists():
                    subprocess.Popen(["explorer", f"/select,{self._last_saved_path}"])
                else:
                    os.startfile(str(folder))  # type: ignore[attr-defined]
            else:
                QDesktopServices.openUrl(QUrl.fromLocalFile(str(folder)))
        except Exception as exc:
            self._show_error(f"Could not open output folder: {exc}")

    # --- Helpers & Error Handling ---

    def _apply_search_filter(self, query: str) -> None:
        self._cleaned_model.set_filter(query)
        self._raw_model.set_filter(query)
        self._update_preview_count_label()

    def _update_preview_count_label(self) -> None:
        current = self.tabs.currentWidget()
        if current is self.cleaned_table:
            shown = self._cleaned_model.rowCount()
            total = self._cleaned_model.total_row_count
            self.preview_count_lbl.setText(f"Showing {shown:,} of {total:,} cleaned rows")
        elif current is self.raw_table:
            shown = self._raw_model.rowCount()
            total = self._raw_model.total_row_count
            self.preview_count_lbl.setText(f"Showing {shown:,} of {total:,} source rows")
        else:
            self.preview_count_lbl.setText("Activity Log")

    def _reset_stats(self) -> None:
        for card in (
            self.card_total_companies,
            self.card_valid_numbers,
            self.card_invalid_numbers,
            self.card_dup_numbers,
            self.card_dup_companies,
        ):
            card.set_value(0)

    def _hide_banners(self) -> None:
        self.saved_banner.setVisible(False)
        self.error_banner.setVisible(False)

    def _show_error(self, message: str) -> None:
        logger.error(message)
        self.error_banner_lbl.setText(f"Error: {message}")
        self.error_banner.setVisible(True)
        self.status_label.setText("An error occurred. See details above.")

    def _on_worker_error(self, error_message: str) -> None:
        self._set_busy_controls(False)
        self.progress_bar.setValue(0)
        if self._spreadsheet is None:
            self.drop_zone.file_info_label.setText("Failed to load file")
        self._show_error(error_message)
        QMessageBox.warning(self, __app_name__, error_message)

    def _set_busy_controls(self, busy: bool) -> None:
        self.drop_zone.browse_btn.setEnabled(not busy)
        self.drop_zone.preview_btn.setEnabled((not busy) and self._spreadsheet is not None)
        self.process_btn.setEnabled((not busy) and self._spreadsheet is not None)
        has_records = self._result is not None and len(self._result.records) > 0
        self.save_excel_btn.setEnabled((not busy) and has_records)
        self.save_as_btn.setEnabled((not busy) and has_records)
        self.company_combo.setEnabled(not busy)
        self.phone_combo.setEnabled(not busy)
        self.whatsapp_combo.setEnabled(not busy)
        self.dedup_companies_chk.setEnabled(not busy)
        self.auto_save_chk.setEnabled(not busy)
        self.browse_folder_btn.setEnabled(not busy)

    def _is_busy(self) -> bool:
        return self._active_worker is not None and self._active_worker.isRunning()

    def _clear_worker(self) -> None:
        if self._active_worker is not None:
            self._active_worker.deleteLater()
            self._active_worker = None

    def _append_log_line(self, level: str, formatted_message: str) -> None:
        self.log_view.appendPlainText(formatted_message)

    def closeEvent(self, event: QCloseEvent) -> None:
        if self._active_worker is not None and self._active_worker.isRunning():
            self._active_worker.wait(3000)
        self._save_preferences()
        super().closeEvent(event)

"""Background QThread workers for non-blocking file loading, processing, and Excel export."""

from __future__ import annotations

from pathlib import Path

from PySide6.QtCore import QThread, Signal

from src.core.column_mapper import ColumnMapping
from src.core.excel_exporter import export_cleaned_excel
from src.core.file_loader import LoadedSpreadsheet, load_spreadsheet
from src.core.processor import CleanedContactRecord, ProcessingResult, process_contacts


class FileLoadWorker(QThread):
    """Loads an Excel or CSV file off the UI thread."""

    progress = Signal(int)
    finished_load = Signal(object)
    failed = Signal(str)

    def __init__(self, file_path: str) -> None:
        super().__init__()
        self.file_path = file_path

    def run(self) -> None:
        try:
            def _on_progress(done: int, total: int) -> None:
                pct = int(min(max((done / max(total, 1)) * 100, 0), 100))
                self.progress.emit(pct)

            sheet = load_spreadsheet(self.file_path, progress_cb=_on_progress)
            self.progress.emit(100)
            self.finished_load.emit(sheet)
        except Exception as exc:
            self.failed.emit(str(exc))


class ProcessContactsWorker(QThread):
    """Processes contacts and optionally auto-saves the cleaned Excel file."""

    progress = Signal(int, str)
    finished_process = Signal(object, object)
    failed = Signal(str)

    def __init__(
        self,
        spreadsheet: LoadedSpreadsheet,
        mapping: ColumnMapping,
        remove_duplicate_companies: bool,
        auto_save_path: Path | None = None,
    ) -> None:
        super().__init__()
        self.spreadsheet = spreadsheet
        self.mapping = mapping
        self.remove_duplicate_companies = remove_duplicate_companies
        self.auto_save_path = auto_save_path

    def run(self) -> None:
        try:
            process_weight = 75 if self.auto_save_path is not None else 100

            def _on_process_progress(done: int, total: int) -> None:
                pct = int(min(max((done / max(total, 1)) * process_weight, 0), process_weight))
                self.progress.emit(pct, f"Cleaning contacts ({done:,} / {total:,})...")

            result: ProcessingResult = process_contacts(
                self.spreadsheet,
                self.mapping,
                remove_duplicate_companies=self.remove_duplicate_companies,
                progress_cb=_on_process_progress,
            )

            saved_path: Path | None = None
            if self.auto_save_path is not None:
                def _on_export_progress(done: int, total: int) -> None:
                    pct = 75 + int(min(max((done / max(total, 1)) * 25, 0), 25))
                    self.progress.emit(pct, "Saving cleaned Excel file...")

                self.progress.emit(75, "Saving cleaned Excel file...")
                saved_path = export_cleaned_excel(
                    result.records,
                    self.auto_save_path,
                    source_file_path=self.spreadsheet.file_path,
                    progress_cb=_on_export_progress,
                )

            self.progress.emit(100, "Completed")
            self.finished_process.emit(result, saved_path)
        except Exception as exc:
            self.failed.emit(str(exc))


class ExportExcelWorker(QThread):
    """Exports cleaned records to a styled .xlsx file off the UI thread."""

    progress = Signal(int)
    finished_export = Signal(object)
    failed = Signal(str)

    def __init__(
        self,
        records: list[CleanedContactRecord],
        output_path: Path,
        source_file_path: Path | None = None,
    ) -> None:
        super().__init__()
        self.records = records
        self.output_path = output_path
        self.source_file_path = source_file_path

    def run(self) -> None:
        try:
            def _on_progress(done: int, total: int) -> None:
                pct = int(min(max((done / max(total, 1)) * 100, 0), 100))
                self.progress.emit(pct)

            saved_path = export_cleaned_excel(
                self.records,
                self.output_path,
                source_file_path=self.source_file_path,
                progress_cb=_on_progress,
            )
            self.progress.emit(100)
            self.finished_export.emit(saved_path)
        except Exception as exc:
            self.failed.emit(str(exc))

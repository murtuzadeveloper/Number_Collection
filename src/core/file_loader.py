"""Streaming spreadsheet and CSV loader supporting large files."""

from __future__ import annotations

import csv
import logging
from collections.abc import Callable
from dataclasses import dataclass
from pathlib import Path
from typing import Any

import openpyxl
import pandas as pd

logger = logging.getLogger(__name__)

SUPPORTED_EXTENSIONS = frozenset({".xlsx", ".xlsm", ".xls", ".csv"})


@dataclass
class LoadedSpreadsheet:
    """In-memory representation of an imported spreadsheet."""

    file_path: Path
    file_name: str
    sheet_name: str
    headers: list[str]
    rows: list[list[Any]]

    @property
    def total_records(self) -> int:
        return len(self.rows)


ProgressCallback = Callable[[int, int], None]


def _make_unique_headers(raw_headers: list[Any]) -> list[str]:
    """Normalize header names, fill blanks, and disambiguate duplicates."""
    seen: dict[str, int] = {}
    headers: list[str] = []
    for idx, cell in enumerate(raw_headers):
        base = str(cell).strip() if cell is not None else ""
        if not base or base.lower() == "nan":
            base = f"Column {idx + 1}"
        count = seen.get(base, 0) + 1
        seen[base] = count
        headers.append(base if count == 1 else f"{base} ({count})")
    return headers


def _pad_or_trim_row(row: list[Any], width: int) -> list[Any]:
    if len(row) == width:
        return row
    if len(row) < width:
        return row + [""] * (width - len(row))
    return row[:width]


def _is_empty_row(row: list[Any] | tuple[Any, ...]) -> bool:
    for cell in row:
        if cell is not None and str(cell).strip() != "":
            return False
    return True


def _load_xlsx(
    path: Path, progress_cb: ProgressCallback | None = None
) -> LoadedSpreadsheet:
    wb = openpyxl.load_workbook(filename=path, read_only=True, data_only=True)
    try:
        ws = wb.active
        if ws is None and wb.worksheets:
            ws = wb.worksheets[0]
        if ws is None:
            raise ValueError("The Excel workbook contains no worksheets.")

        # If active sheet is empty, search for the first non-empty worksheet
        if (ws.max_row or 0) == 0:
            for candidate in wb.worksheets:
                if (candidate.max_row or 0) > 0:
                    ws = candidate
                    break

        estimated_total = max((ws.max_row or 1) - 1, 1)
        headers: list[str] = []
        rows: list[list[Any]] = []
        row_iter = ws.iter_rows(values_only=True)

        for raw_row in row_iter:
            if not headers:
                if _is_empty_row(raw_row):
                    continue
                # Trim trailing None columns from header row
                header_list = list(raw_row)
                while header_list and (header_list[-1] is None or str(header_list[-1]).strip() == ""):
                    header_list.pop()
                if not header_list:
                    continue
                headers = _make_unique_headers(header_list)
                continue

            if _is_empty_row(raw_row):
                continue

            rows.append(_pad_or_trim_row(list(raw_row), len(headers)))
            if progress_cb and len(rows) % 2000 == 0:
                progress_cb(len(rows), estimated_total)

        if not headers:
            raise ValueError("No header row or data found in the Excel file.")

        if progress_cb:
            progress_cb(len(rows), max(len(rows), 1))

        return LoadedSpreadsheet(
            file_path=path,
            file_name=path.name,
            sheet_name=ws.title,
            headers=headers,
            rows=rows,
        )
    finally:
        wb.close()


def _load_xls(
    path: Path, progress_cb: ProgressCallback | None = None
) -> LoadedSpreadsheet:
    df = pd.read_excel(path, engine="xlrd", dtype=object, keep_default_na=False)
    if df.empty and len(df.columns) == 0:
        raise ValueError("The .xls file contains no columns or rows.")

    headers = _make_unique_headers(list(df.columns))
    rows: list[list[Any]] = []
    total = max(len(df), 1)
    for idx, row in enumerate(df.itertuples(index=False, name=None), start=1):
        row_list = list(row)
        if not _is_empty_row(row_list):
            rows.append(_pad_or_trim_row(row_list, len(headers)))
        if progress_cb and idx % 2000 == 0:
            progress_cb(idx, total)

    if progress_cb:
        progress_cb(len(rows), max(len(rows), 1))

    return LoadedSpreadsheet(
        file_path=path,
        file_name=path.name,
        sheet_name="Sheet1",
        headers=headers,
        rows=rows,
    )


def _detect_csv_encoding_and_dialect(path: Path) -> tuple[str, csv.Dialect | type[csv.Dialect]]:
    encodings = ("utf-8-sig", "utf-8", "cp1252", "latin1")
    last_error: Exception | None = None
    for enc in encodings:
        try:
            with path.open("r", encoding=enc, newline="") as f:
                sample = f.read(65536)
            try:
                dialect = csv.Sniffer().sniff(sample, delimiters=",;\t|")
            except csv.Error:
                dialect = csv.excel
            return enc, dialect
        except UnicodeDecodeError as exc:
            last_error = exc
            continue
    raise ValueError(f"Could not decode CSV file with supported encodings: {last_error}")


def _load_csv(
    path: Path, progress_cb: ProgressCallback | None = None
) -> LoadedSpreadsheet:
    encoding, dialect = _detect_csv_encoding_and_dialect(path)
    file_size = max(path.stat().st_size, 1)

    headers: list[str] = []
    rows: list[list[Any]] = []

    with path.open("r", encoding=encoding, newline="") as f:
        reader = csv.reader(f, dialect=dialect)
        for idx, raw_row in enumerate(reader, start=1):
            if not headers:
                if _is_empty_row(raw_row):
                    continue
                headers = _make_unique_headers(raw_row)
                continue

            if _is_empty_row(raw_row):
                continue

            rows.append(_pad_or_trim_row(list(raw_row), len(headers)))
            if progress_cb and idx % 2000 == 0:
                # Estimate progress from bytes read on large CSVs
                progress_cb(min(f.tell(), file_size), file_size)

    if not headers:
        raise ValueError("No header row or data found in the CSV file.")

    if progress_cb:
        progress_cb(1, 1)

    return LoadedSpreadsheet(
        file_path=path,
        file_name=path.name,
        sheet_name="CSV",
        headers=headers,
        rows=rows,
    )


def load_spreadsheet(
    file_path: str | Path, progress_cb: ProgressCallback | None = None
) -> LoadedSpreadsheet:
    """Load an .xlsx, .xlsm, .xls, or .csv file into a LoadedSpreadsheet."""
    path = Path(file_path)
    if not path.exists() or not path.is_file():
        raise FileNotFoundError(f"File not found: {path}")

    ext = path.suffix.lower()
    if ext not in SUPPORTED_EXTENSIONS:
        raise ValueError(
            f"Unsupported file format '{ext}'. Please upload .xlsx, .xls, or .csv."
        )

    logger.info("Loading file: %s (%d bytes)", path.name, path.stat().st_size)
    if ext in (".xlsx", ".xlsm"):
        return _load_xlsx(path, progress_cb=progress_cb)
    if ext == ".xls":
        return _load_xls(path, progress_cb=progress_cb)
    return _load_csv(path, progress_cb=progress_cb)

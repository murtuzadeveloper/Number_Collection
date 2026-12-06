"""Styled Excel (.xlsx) exporter preserving leading zeros as TEXT."""

from __future__ import annotations

import logging
import os
from collections.abc import Callable
from pathlib import Path

import openpyxl
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.utils import get_column_letter

from src.core.processor import CleanedContactRecord

logger = logging.getLogger(__name__)

DEFAULT_EXPORT_FILENAME = "NextGenAI_Cleaned_Contacts.xlsx"
OUTPUT_HEADERS = ("Company Name", "Phone / WhatsApp")

ProgressCallback = Callable[[int, int], None]


def resolve_safe_output_path(
    target_path: str | Path,
    source_file_path: str | Path | None = None,
) -> Path:
    """Ensure the export path has .xlsx extension and never overwrites the source file."""
    path = Path(target_path)
    if path.suffix.lower() != ".xlsx":
        path = path.with_suffix(".xlsx")

    if source_file_path is not None:
        src_norm = os.path.normcase(str(Path(source_file_path).resolve()))
        dst_norm = os.path.normcase(str(path.resolve()))
        if src_norm == dst_norm:
            stem = path.stem
            counter = 1
            while True:
                candidate = path.with_name(
                    f"{stem}_cleaned{'' if counter == 1 else f'_{counter}'}.xlsx"
                )
                if os.path.normcase(str(candidate.resolve())) != src_norm:
                    path = candidate
                    break
                counter += 1
    return path


def export_cleaned_excel(
    records: list[CleanedContactRecord],
    output_path: str | Path,
    source_file_path: str | Path | None = None,
    progress_cb: ProgressCallback | None = None,
) -> Path:
    """Write cleaned contacts to a formatted .xlsx file with Company Name and Phone / WhatsApp."""
    safe_path = resolve_safe_output_path(output_path, source_file_path=source_file_path)
    safe_path.parent.mkdir(parents=True, exist_ok=True)

    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = "Cleaned Contacts"

    header_fill = PatternFill(start_color="0F2942", end_color="0F2942", fill_type="solid")
    header_font = Font(name="Calibri", size=11, bold=True, color="FFFFFF")
    body_font = Font(name="Calibri", size=11, color="111827")
    zebra_fill = PatternFill(start_color="F8FAFC", end_color="F8FAFC", fill_type="solid")
    thin_side = Side(style="thin", color="D1D5DB")
    cell_border = Border(left=thin_side, right=thin_side, top=thin_side, bottom=thin_side)

    header_alignment = Alignment(horizontal="left", vertical="center")
    body_alignment = Alignment(horizontal="left", vertical="center")

    # Write header row
    ws.row_dimensions[1].height = 26
    for col_idx, header_text in enumerate(OUTPUT_HEADERS, start=1):
        cell = ws.cell(row=1, column=col_idx, value=header_text)
        cell.font = header_font
        cell.fill = header_fill
        cell.alignment = header_alignment
        cell.border = cell_border

    max_lengths = [len(h) for h in OUTPUT_HEADERS]
    total = max(len(records), 1)

    for row_offset, rec in enumerate(records, start=2):
        ws.row_dimensions[row_offset].height = 20
        values = (rec.company_name, rec.contact_number)

        for col_idx, val in enumerate(values, start=1):
            cell = ws.cell(row=row_offset, column=col_idx)
            # Store explicitly as TEXT so leading zeros (03...) never vanish
            cell.value = str(val) if val else ""
            cell.data_type = "s"
            cell.number_format = "@"
            cell.font = body_font
            cell.alignment = body_alignment
            cell.border = cell_border
            if row_offset % 2 == 1:
                cell.fill = zebra_fill

            if len(cell.value) > max_lengths[col_idx - 1]:
                max_lengths[col_idx - 1] = len(cell.value)

        if progress_cb and (row_offset - 1) % 2000 == 0:
            progress_cb(row_offset - 1, total)

    # Set clean readable column widths
    width_bounds = (
        (26, 60),  # Company Name
        (20, 28),  # Phone / WhatsApp
    )
    for col_idx, (min_w, max_w) in enumerate(width_bounds, start=1):
        computed = min(max(max_lengths[col_idx - 1] + 4, min_w), max_w)
        ws.column_dimensions[get_column_letter(col_idx)].width = computed

    ws.freeze_panes = "A2"
    ws.auto_filter.ref = f"A1:B{max(len(records) + 1, 1)}"

    try:
        wb.save(safe_path)
    except PermissionError as exc:
        raise PermissionError(
            f"Cannot write to '{safe_path}'. Please close the file if it is open in Excel."
        ) from exc
    finally:
        wb.close()

    if progress_cb:
        progress_cb(len(records), total)

    logger.info("Saved cleaned Excel file (%d rows) to %s", len(records), safe_path)
    return safe_path

"""Core contact extraction, cleaning, deduplication, and statistics processor."""

from __future__ import annotations

import logging
from collections.abc import Callable
from dataclasses import dataclass
from typing import Any

from src.core.column_mapper import ColumnMapping
from src.core.file_loader import LoadedSpreadsheet
from src.core.phone_cleaner import coerce_cell_to_text, extract_pakistani_mobiles

logger = logging.getLogger(__name__)

ProgressCallback = Callable[[int, int], None]


@dataclass(frozen=True)
class CleanedContactRecord:
    """Single cleaned output row: Company Name and one Phone / WhatsApp number."""

    company_name: str
    contact_number: str


@dataclass(frozen=True)
class ProcessingStats:
    """Summary metrics computed during contact processing."""

    total_source_rows: int
    total_processed_records: int
    companies_with_numbers: int
    companies_skipped_no_number: int
    valid_mobile_numbers: int
    invalid_numbers_ignored: int
    duplicate_numbers_removed: int
    duplicate_companies_removed: int


@dataclass
class ProcessingResult:
    """Complete result of processing an imported spreadsheet."""

    records: list[CleanedContactRecord]
    stats: ProcessingStats
    ignored_columns: list[str]


@dataclass
class _MutableCompanyBucket:
    company_name: str
    numbers: list[str]
    number_set: set[str]


def _normalize_company_key(name: str) -> str:
    return " ".join(name.lower().split())


def _safe_cell(row: list[Any], col_idx: int | None) -> Any:
    if col_idx is None or col_idx < 0 or col_idx >= len(row):
        return ""
    return row[col_idx]


def process_contacts(
    spreadsheet: LoadedSpreadsheet,
    mapping: ColumnMapping,
    remove_duplicate_companies: bool = False,
    progress_cb: ProgressCallback | None = None,
) -> ProcessingResult:
    """Extract Company Name and combined Phone/WhatsApp numbers (one number per row).

    - Companies with zero valid Pakistani mobile numbers are excluded.
    - Companies with multiple valid numbers emit one row per unique number with the same Company Name.
    - Phone and WhatsApp numbers are combined into a single column and deduplicated.
    """
    if mapping.company_col is None:
        raise ValueError("Please map the 'Company Name' column before processing.")
    if mapping.phone_col is None and mapping.whatsapp_col is None:
        raise ValueError("Please map at least one contact column ('Phone' or 'WhatsApp').")

    mapped_indices = {
        idx
        for idx in (mapping.company_col, mapping.phone_col, mapping.whatsapp_col)
        if idx is not None
    }
    ignored_columns = [
        header for idx, header in enumerate(spreadsheet.headers) if idx not in mapped_indices
    ]

    total_rows = len(spreadsheet.rows)
    invalid_numbers_ignored = 0
    duplicate_numbers_removed = 0
    duplicate_companies_removed = 0

    buckets: list[_MutableCompanyBucket] = []
    company_index_map: dict[str, int] = {}

    for row_num, row in enumerate(spreadsheet.rows, start=1):
        raw_company = _safe_cell(row, mapping.company_col)
        company_name = coerce_cell_to_text(raw_company)

        raw_phone = _safe_cell(row, mapping.phone_col)
        raw_whatsapp = _safe_cell(row, mapping.whatsapp_col)

        phone_res = extract_pakistani_mobiles(raw_phone)
        wa_res = extract_pakistani_mobiles(raw_whatsapp)

        invalid_numbers_ignored += phone_res.invalid_count + wa_res.invalid_count
        duplicate_numbers_removed += phone_res.duplicates_removed + wa_res.duplicates_removed

        # Combine Phone and WhatsApp numbers in original order, deduplicating within the row
        combined_numbers: list[str] = []
        row_seen: set[str] = set()
        for num in (*phone_res.numbers, *wa_res.numbers):
            if num in row_seen:
                duplicate_numbers_removed += 1
            else:
                row_seen.add(num)
                combined_numbers.append(num)

        company_key = _normalize_company_key(company_name) if company_name else ""

        if remove_duplicate_companies and company_key and company_key in company_index_map:
            duplicate_companies_removed += 1
            existing = buckets[company_index_map[company_key]]
            for num in combined_numbers:
                if num in existing.number_set:
                    duplicate_numbers_removed += 1
                else:
                    existing.number_set.add(num)
                    existing.numbers.append(num)
        else:
            bucket = _MutableCompanyBucket(
                company_name=company_name,
                numbers=combined_numbers,
                number_set=set(combined_numbers),
            )
            if remove_duplicate_companies and company_key:
                company_index_map[company_key] = len(buckets)
            buckets.append(bucket)

        if progress_cb and row_num % 1000 == 0:
            progress_cb(row_num, total_rows)

    if progress_cb:
        progress_cb(total_rows, max(total_rows, 1))

    records: list[CleanedContactRecord] = []
    companies_with_numbers = 0
    companies_skipped_no_number = 0

    for bucket in buckets:
        if not bucket.numbers:
            if bucket.company_name:
                companies_skipped_no_number += 1
            continue

        companies_with_numbers += 1
        for number in bucket.numbers:
            records.append(
                CleanedContactRecord(
                    company_name=bucket.company_name,
                    contact_number=number,
                )
            )

    stats = ProcessingStats(
        total_source_rows=total_rows,
        total_processed_records=len(records),
        companies_with_numbers=companies_with_numbers,
        companies_skipped_no_number=companies_skipped_no_number,
        valid_mobile_numbers=len(records),
        invalid_numbers_ignored=invalid_numbers_ignored,
        duplicate_numbers_removed=duplicate_numbers_removed,
        duplicate_companies_removed=duplicate_companies_removed,
    )

    logger.info(
        "Processing finished: source=%d, companies_kept=%d, skipped_no_number=%d, output_rows=%d, invalid=%d, dup_nums=%d, dup_companies=%d",
        stats.total_source_rows,
        stats.companies_with_numbers,
        stats.companies_skipped_no_number,
        stats.total_processed_records,
        stats.invalid_numbers_ignored,
        stats.duplicate_numbers_removed,
        stats.duplicate_companies_removed,
    )

    return ProcessingResult(
        records=records,
        stats=stats,
        ignored_columns=ignored_columns,
    )

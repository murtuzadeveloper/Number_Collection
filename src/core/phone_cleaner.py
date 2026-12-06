"""Pakistani mobile number extraction, validation, and normalization."""

from __future__ import annotations

import math
import re
from dataclasses import dataclass
from typing import Any

# Placeholder strings representing missing/empty values in spreadsheets
_EMPTY_MARKERS = frozenset({
    "",
    "-",
    "--",
    "---",
    "n/a",
    "na",
    "none",
    "null",
    "nan",
    "nil",
    "not available",
    "unavailable",
    "no number",
})

# Delimiters that commonly separate multiple phone numbers in a single cell
_CHUNK_SPLIT_RE = re.compile(r"[,;/|\r\n\t&]+|\s+\b(?:and|or)\b\s+", re.IGNORECASE)

# Strip Excel float artifacts such as "3060824762.0" -> "3060824762"
_FLOAT_ZERO_SUFFIX_RE = re.compile(r"(?<!\d)(\+?\d+)\.0+(?!\d)")

# Matches a Pakistani mobile number candidate with optional country prefix (+92 / 0092 / 92),
# optional redundant trunk 0, mandatory mobile prefix 3, and 9 remaining digits,
# allowing common formatting separators inside the number while rejecting hyphen/dot-joined IDs.
_MOBILE_SPAN_RE = re.compile(
    r"(?<!\d)(?<!\d[\-\.])"
    r"(?:"
    r"(?:\+|00)[\s\-\.\(\)]*92[\s\-\.\(\)]*(?:0[\s\-\.\(\)]*)?3"
    r"|92[\s\-\.\(\)]*(?:0[\s\-\.\(\)]*)?3"
    r"|0?3"
    r")"
    r"(?:[\s\-\.\(\)]*\d){9}"
    r"(?!\d)(?![\-\.]\d)"
)

# Used to count leftover ignored/invalid phone-like digit groups (>= 6 digits)
_LEFTOVER_NUMBER_RE = re.compile(r"\+?\d[\d\s\-\.\(\)]{4,}\d|\d{6,}")


@dataclass(frozen=True)
class PhoneExtractionResult:
    """Result of extracting Pakistani mobile numbers from a cell value."""

    numbers: tuple[str, ...]
    valid_count: int
    invalid_count: int
    duplicates_removed: int

    @property
    def formatted(self) -> str:
        """Return comma-separated cleaned mobile numbers in original order."""
        return ", ".join(self.numbers)


def coerce_cell_to_text(value: Any) -> str:
    """Convert a raw spreadsheet cell value to clean text without float '.0' artifacts."""
    if value is None:
        return ""
    if isinstance(value, bool):
        return ""
    if isinstance(value, int):
        return str(value)
    if isinstance(value, float):
        if math.isnan(value) or math.isinf(value):
            return ""
        if value.is_integer():
            return f"{value:.0f}"
        return str(value)
    text = str(value).strip()
    if text.lower() in _EMPTY_MARKERS:
        return ""
    return _FLOAT_ZERO_SUFFIX_RE.sub(r"\1", text)


def normalize_pakistani_mobile(candidate: str) -> str | None:
    """Normalize a single phone candidate into local 11-digit '03XXXXXXXXX' format.

    Returns None if the candidate is a landline, invalid length, or non-Pakistani mobile.
    """
    digits = re.sub(r"\D", "", candidate)
    if not digits:
        return None

    if digits.startswith("0092"):
        rest = digits[4:]
    elif digits.startswith("92"):
        rest = digits[2:]
    else:
        rest = digits

    if rest.startswith("0"):
        rest = rest[1:]

    if len(rest) == 10 and rest.startswith("3") and rest.isdigit():
        return f"0{rest}"
    return None


def extract_pakistani_mobiles(value: Any) -> PhoneExtractionResult:
    """Extract, validate, normalize, and deduplicate Pakistani mobile numbers from a cell.

    - Converts +92, 92, 0092, and leading-zero-dropped 3XXXXXXXXX to 03XXXXXXXXX.
    - Ignores landlines, IDs, timestamps, and invalid numbers.
    - Preserves original order and deduplicates within the cell.
    """
    text = coerce_cell_to_text(value)
    if not text:
        return PhoneExtractionResult(numbers=(), valid_count=0, invalid_count=0, duplicates_removed=0)

    seen: set[str] = set()
    ordered_numbers: list[str] = []
    valid_count = 0
    invalid_count = 0
    duplicates_removed = 0

    chunks = [chunk.strip() for chunk in _CHUNK_SPLIT_RE.split(text) if chunk.strip()]
    for chunk in chunks:
        if chunk.lower() in _EMPTY_MARKERS:
            continue

        matches = list(_MOBILE_SPAN_RE.finditer(chunk))
        chunk_valid_found = 0

        for match in matches:
            normalized = normalize_pakistani_mobile(match.group(0))
            if normalized is None:
                continue
            chunk_valid_found += 1
            if normalized in seen:
                duplicates_removed += 1
            else:
                seen.add(normalized)
                ordered_numbers.append(normalized)
                valid_count += 1

        if chunk_valid_found == 0:
            # Count any chunk containing digits (e.g. landline, short/long invalid number)
            if any(ch.isdigit() for ch in chunk):
                invalid_count += 1
        else:
            # Check for leftover phone-like numbers (e.g. landline alongside mobile in same chunk)
            remainder = _MOBILE_SPAN_RE.sub(" ", chunk)
            leftovers = _LEFTOVER_NUMBER_RE.findall(remainder)
            invalid_count += len(leftovers)

    return PhoneExtractionResult(
        numbers=tuple(ordered_numbers),
        valid_count=valid_count,
        invalid_count=invalid_count,
        duplicates_removed=duplicates_removed,
    )

"""Unit tests for Pakistani mobile number extraction, cleaning, and validation."""

import pytest

from src.core.phone_cleaner import extract_pakistani_mobiles, normalize_pakistani_mobile


@pytest.mark.parametrize(
    "raw,expected",
    [
        ("+923060824762", "03060824762"),
        ("923060824762", "03060824762"),
        ("03060824762", "03060824762"),
        ("+92 306 0824762", "03060824762"),
        ("00923060824762", "03060824762"),
        ("3060824762", "03060824762"),
        ("+92 (306) 082-4762", "03060824762"),
        ("+92 (0)306 0824762", "03060824762"),
        ("0300-1234567", "03001234567"),
        (3060824762, "03060824762"),
        (3060824762.0, "03060824762"),
        ("3060824762.0", "03060824762"),
        ("923060824762.0", "03060824762"),
    ],
)
def test_valid_pakistani_mobile_formats(raw, expected):
    res = extract_pakistani_mobiles(raw)
    assert res.formatted == expected
    assert res.valid_count == 1
    assert res.invalid_count == 0


@pytest.mark.parametrize(
    "raw",
    [
        "00922135388854",  # Karachi landline
        "+92 21 35388854",
        "021-35388854",
        "04235761234",     # Lahore landline
        "051-2223344",     # Islamabad landline
        "1700000000",      # Unix timestamp
        "1700000000000",   # ms timestamp
        "0306082476",      # Too short (10 digits starting with 03)
        "0306082476299",   # Too long
        "12-3060824762",   # Account/ID format
        "0306-0824762-99", # Serial/ID format
        "03-12-2026",      # Date
        "9876543210",      # Non-Pakistani mobile
    ],
)
def test_landlines_and_invalid_numbers_ignored(raw):
    res = extract_pakistani_mobiles(raw)
    assert res.numbers == ()
    assert res.formatted == ""
    assert res.valid_count == 0
    assert res.invalid_count >= 1


@pytest.mark.parametrize("raw", [None, "", "   ", "N/A", "na", "-", "None", float("nan")])
def test_empty_and_missing_values(raw):
    res = extract_pakistani_mobiles(raw)
    assert res.numbers == ()
    assert res.valid_count == 0
    assert res.invalid_count == 0


def test_multi_number_cell_filters_landlines_and_preserves_order():
    raw = "00922135388854, +92 306 0824762, +92 334 2674401"
    res = extract_pakistani_mobiles(raw)
    assert res.formatted == "03060824762, 03342674401"
    assert res.valid_count == 2
    assert res.invalid_count == 1
    assert res.duplicates_removed == 0


def test_multi_number_cell_deduplicates_within_cell():
    raw = "+92 306 0824762 / 0306-0824762 / 3060824762 / +92 334 2674401"
    res = extract_pakistani_mobiles(raw)
    assert res.formatted == "03060824762, 03342674401"
    assert res.valid_count == 2
    assert res.duplicates_removed == 2


def test_normalize_single_candidate():
    assert normalize_pakistani_mobile("+92 300 9876543") == "03009876543"
    assert normalize_pakistani_mobile("02135388854") is None

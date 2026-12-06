"""Unit tests for automatic column header detection."""

from src.core.column_mapper import detect_columns


def test_detect_standard_lead_headers():
    headers = [
        "ID",
        "Company Name",
        "Industry",
        "City",
        "Relevance",
        "Verification Status",
        "Website",
        "Phone",
        "WhatsApp",
        "Emails Found",
        "Open Vacancies",
        "Business Address",
        "Business Summary",
        "Notes",
        "Follow-up Date",
    ]
    mapping = detect_columns(headers)
    assert mapping.company_col == 1
    assert mapping.phone_col == 7
    assert mapping.whatsapp_col == 8
    assert mapping.is_valid


def test_detect_alternate_header_variants():
    headers = ["Business Name", "Mobile", "WhatsApp Number", "City"]
    mapping = detect_columns(headers)
    assert mapping.company_col == 0
    assert mapping.phone_col == 1
    assert mapping.whatsapp_col == 2


def test_whatsapp_phone_not_confused_with_phone():
    headers = ["Company", "WhatsApp Phone", "Phone Number"]
    mapping = detect_columns(headers)
    assert mapping.company_col == 0
    assert mapping.whatsapp_col == 1
    assert mapping.phone_col == 2

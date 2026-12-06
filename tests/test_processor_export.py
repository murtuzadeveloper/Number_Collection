"""End-to-end tests for processing, deduplication, file loading, and Excel export."""

from pathlib import Path

import openpyxl

from src.core.column_mapper import ColumnMapping
from src.core.excel_exporter import export_cleaned_excel, resolve_safe_output_path
from src.core.file_loader import LoadedSpreadsheet, load_spreadsheet
from src.core.processor import process_contacts


def test_process_and_export_combined_column_one_row_per_number(tmp_path: Path):
    sheet = LoadedSpreadsheet(
        file_path=tmp_path / "leads.xlsx",
        file_name="leads.xlsx",
        sheet_name="Sheet1",
        headers=["ID", "Company Name", "City", "Phone", "WhatsApp", "Notes"],
        rows=[
            [1, "IRA Soft", "Karachi", "+923060824762", "03060824762", "Same number in both"],
            [
                2,
                "Reactree Pvt. Ltd.",
                "Lahore",
                "00922135388854, +92 300 1234567",
                "3009876543",
                "Two distinct numbers",
            ],
            [
                3,
                "No Contact Co.",
                "Karachi",
                "021-35388854",
                "N/A",
                "Landline only -> should be excluded",
            ],
            [
                4,
                "Datasoft Solution (PVT) Ltd.",
                "Islamabad",
                "00923394288440",
                "+923342674401",
                "Two numbers",
            ],
            [
                5,
                "ira soft ",
                "Karachi",
                "+92 306 0824762, 0300-7778889",
                "",
                "Duplicate company row",
            ],
        ],
    )
    mapping = ColumnMapping(company_col=1, phone_col=3, whatsapp_col=4)

    result = process_contacts(sheet, mapping, remove_duplicate_companies=True)

    # Companies with numbers: IRA Soft (2 numbers), Reactree (2 numbers), Datasoft (2 numbers)
    assert result.stats.companies_with_numbers == 3
    assert result.stats.companies_skipped_no_number == 1
    assert result.stats.total_processed_records == 6
    assert result.stats.valid_mobile_numbers == 6
    assert result.stats.duplicate_companies_removed == 1
    assert result.stats.invalid_numbers_ignored == 2  # 00922135388854 and 021-35388854
    # Duplicates: 03060824762 repeated in WhatsApp of row 1 + repeated in Phone of row 5
    assert result.stats.duplicate_numbers_removed == 2

    pairs = [(r.company_name, r.contact_number) for r in result.records]
    assert pairs == [
        ("IRA Soft", "03060824762"),
        ("IRA Soft", "03007778889"),
        ("Reactree Pvt. Ltd.", "03001234567"),
        ("Reactree Pvt. Ltd.", "03009876543"),
        ("Datasoft Solution (PVT) Ltd.", "03394288440"),
        ("Datasoft Solution (PVT) Ltd.", "03342674401"),
    ]

    out_file = export_cleaned_excel(
        result.records,
        tmp_path / "NextGenAI_Cleaned_Contacts.xlsx",
        source_file_path=sheet.file_path,
    )
    assert out_file.exists()

    wb = openpyxl.load_workbook(out_file)
    try:
        ws = wb.active
        headers = [ws.cell(row=1, column=c).value for c in range(1, ws.max_column + 1)]
        assert headers == ["Company Name", "Phone / WhatsApp"]
        assert ws.max_column == 2
        assert ws.max_row == 7

        num_cell = ws.cell(row=4, column=2)
        assert num_cell.value == "03001234567"
        assert num_cell.data_type == "s"
        assert num_cell.number_format == "@"
    finally:
        wb.close()


def test_without_company_dedup_still_skips_empty_and_expands_rows(tmp_path: Path):
    sheet = LoadedSpreadsheet(
        file_path=tmp_path / "leads.xlsx",
        file_name="leads.xlsx",
        sheet_name="Sheet1",
        headers=["Company Name", "Phone", "WhatsApp"],
        rows=[
            ["Alpha", "03001112223, 03004445556", "03001112223"],
            ["Empty Co", "", ""],
            ["Alpha", "03007778889", ""],
        ],
    )
    mapping = ColumnMapping(company_col=0, phone_col=1, whatsapp_col=2)
    result = process_contacts(sheet, mapping, remove_duplicate_companies=False)

    assert result.stats.companies_with_numbers == 2
    assert result.stats.companies_skipped_no_number == 1
    assert [(r.company_name, r.contact_number) for r in result.records] == [
        ("Alpha", "03001112223"),
        ("Alpha", "03004445556"),
        ("Alpha", "03007778889"),
    ]


def test_never_overwrites_original_source_file(tmp_path: Path):
    src = tmp_path / "NextGenAI_Cleaned_Contacts.xlsx"
    src.write_bytes(b"placeholder")
    safe = resolve_safe_output_path(src, source_file_path=src)
    assert safe != src
    assert safe.name == "NextGenAI_Cleaned_Contacts_cleaned.xlsx"


def test_load_csv_and_xlsx_roundtrip(tmp_path: Path):
    csv_path = tmp_path / "sample.csv"
    csv_path.write_text(
        "Company Name,Phone,WhatsApp,City\n"
        "\"Alpha Tech\",\"+92 306 0824762\",\"3001234567\",\"Karachi\"\n",
        encoding="utf-8",
    )
    loaded_csv = load_spreadsheet(csv_path)
    assert loaded_csv.headers == ["Company Name", "Phone", "WhatsApp", "City"]
    assert loaded_csv.total_records == 1
    assert loaded_csv.rows[0][0] == "Alpha Tech"

    xlsx_path = tmp_path / "sample.xlsx"
    wb = openpyxl.Workbook()
    ws = wb.active
    ws.append(["Company Name", "Phone", "WhatsApp"])
    ws.append(["Beta Corp", 3060824762, "+923342674401"])
    wb.save(xlsx_path)
    wb.close()

    loaded_xlsx = load_spreadsheet(xlsx_path)
    assert loaded_xlsx.total_records == 1
    assert loaded_xlsx.rows[0][1] == 3060824762

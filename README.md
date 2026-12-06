# NextGenAI — Excel Contact Extractor

A Windows desktop application built with **Python 3.12+** and **PySide6** that imports business lead spreadsheets (`.xlsx`, `.xls`, `.csv`), extracts **Company Name**, **Phone**, and **WhatsApp**, cleans and normalizes Pakistani mobile numbers into local 11-digit `03XXXXXXXXX` format, combines Phone and WhatsApp into a single column with one number per row (skipping companies that have no valid numbers), and exports a cleanly formatted `.xlsx` file with numbers preserved as text.

All processing runs **100% locally** on your computer—no files are ever uploaded to external servers.

---

## Key Features

- **File Upload & Drag-and-Drop**: Supports `.xlsx`, `.xlsm`, `.xls`, and `.csv` files, including large spreadsheets via streaming `.xlsx` loading and virtualized table views.
- **Pre-Processing & Post-Processing Preview**: Preview the raw uploaded spreadsheet before processing, search across cleaned output rows, and inspect live processing logs.
- **Combined Two-Column Output (`Company Name` | `Phone / WhatsApp`)**:
  - Combines valid numbers from both Phone and WhatsApp into one `Phone / WhatsApp` column.
  - Companies with **no valid mobile numbers** are automatically omitted.
  - Companies with **multiple numbers** are expanded into separate rows with the same `Company Name` (one unique mobile number per row).
  - Ignores extra source columns (`ID`, `Industry`, `City`, `Relevance`, `Verification Status`, `Website`, `Emails Found`, `Open Vacancies`, `Business Address`, `Business Summary`, `Notes`, `Follow-up Date`, etc.).
- **Smart Column Detection + Manual Override**: Automatically detects common header variants (`Company`, `Company Name`, `Business Name`, `Mobile`, `Phone Number`, `WhatsApp Number`, `WA`, etc.) and allows manual column mapping if needed.
- **Pakistani Mobile Number Cleaning**:
  - Converts `+92`, `92`, `0092`, `+92 (0)`, and 10-digit `3XXXXXXXXX` numbers to `03XXXXXXXXX` (11 digits).
  - Extracts multiple comma/slash/semicolon/newline-separated mobile numbers from a single cell in original order.
  - Ignores landlines (e.g., `021`, `042`, `051`, `009221...`), timestamps, IDs, and invalid numbers.
  - Deduplicates numbers across Phone and WhatsApp in original order.
- **Optional Company Deduplication**: Toggleable removal of duplicate company records (merges unique Phone & WhatsApp numbers while preserving the original company name).
- **Styled Excel Export**:
  - Saves as `NextGenAI_Cleaned_Contacts.xlsx` by default.
  - Formats Phone and WhatsApp cells explicitly as **TEXT (`@`)** so leading zeros (`03...`) are never stripped by Excel.
  - Remembers your last selected output folder, displays the full saved path, includes an **Open Output Folder** button, and never overwrites your original source file.
- **Modern Dark / Light UI**: Clean responsive dashboard with real-time progress bar and KPI cards (`Companies With Numbers`, `Valid Mobile Numbers`, `Invalid / Ignored Numbers`, `Duplicate Numbers Removed`, `Duplicate Companies Removed`).

---

## Project Structure

```text
Number Collection/
├── main.py                      # Application entry point
├── requirements.txt             # Python dependencies
├── build_exe.spec               # PyInstaller build specification
├── README.md                    # Documentation & build guide
├── src/
│   ├── core/
│   │   ├── phone_cleaner.py     # Pakistani mobile extraction & validation
│   │   ├── column_mapper.py     # Auto-detection & column mapping
│   │   ├── file_loader.py       # Streaming .xlsx, .xls, .csv loader
│   │   ├── processor.py         # Contact cleaning, deduplication & stats
│   │   └── excel_exporter.py    # Styled .xlsx export with TEXT cells
│   ├── ui/
│   │   ├── main_window.py       # Main dashboard window
│   │   ├── widgets.py           # DropZone, StatCard, FastTableModel
│   │   ├── worker.py            # QThread background workers
│   │   └── styles.py            # Dark & Light QSS themes
│   └── utils/
│       ├── config.py            # Persistent settings (%LOCALAPPDATA%)
│       └── logger.py            # Rotating file + UI logging
└── tests/
    ├── test_phone_cleaner.py
    ├── test_column_mapper.py
    └── test_processor_export.py
```

---

## Installation & Running from Source (Windows)

### Prerequisites
- Windows 10 or Windows 11
- Python 3.12 or newer (`python --version`)

### Setup Steps
1. Open PowerShell or Command Prompt in the project folder:
   ```powershell
   cd "c:\Users\murtu\OneDrive\Desktop\Number Collection"
   ```
2. Create and activate a virtual environment:
   ```powershell
   python -m venv .venv
   .\.venv\Scripts\Activate.ps1
   ```
   *(If PowerShell blocks script execution, run `Set-ExecutionPolicy -Scope CurrentUser RemoteSigned` or use `.\.venv\Scripts\activate.bat` in Command Prompt.)*
3. Install dependencies:
   ```powershell
   pip install -r requirements.txt
   ```
4. Launch the desktop application:
   ```powershell
   python main.py
   ```

---

## Running Unit Tests

Run the pytest suite to verify Pakistani mobile number cleaning, header detection, deduplication, and Excel TEXT-cell export:

```powershell
pytest -v
```

---

## Building a Standalone Windows EXE (PyInstaller)

With your virtual environment activated and `requirements.txt` installed:

### Option 1: Using the included `build_exe.spec` (Recommended)
```powershell
pyinstaller --clean --noconfirm build_exe.spec
```

### Option 2: Direct PyInstaller CLI Command
```powershell
pyinstaller --noconfirm --onefile --windowed --name "NextGenAI_Excel_Contact_Extractor" --collect-submodules openpyxl --collect-submodules xlrd main.py
```

After the build completes, the standalone executable will be located at:
```text
dist\NextGenAI_Excel_Contact_Extractor.exe
```

You can copy `NextGenAI_Excel_Contact_Extractor.exe` to any Windows PC and run it without requiring Python to be installed.

---

## Usage Workflow

1. **Upload File**: Drag & drop an `.xlsx`, `.xls`, or `.csv` file onto the upload zone, or click **Upload Excel / CSV**.
2. **Preview & Verify Mapping**: Click **Preview File** to inspect the raw spreadsheet. Verify or adjust the **Company Name**, **Phone**, and **WhatsApp** dropdowns if needed.
3. **Configure Options**: Choose whether to **Remove duplicate company records**, select your **Output Folder**, and optionally keep **Auto-save** enabled.
4. **Start Processing**: Click **Start Processing**. Monitor the progress bar and KPI cards.
5. **Save / Open Folder**: Inspect the **Cleaned Output Preview**, click **Download / Save Excel** (or **Save As...**), and click **Open Output Folder** to locate `NextGenAI_Cleaned_Contacts.xlsx`.

---

## Logs & Configuration Location

- Settings: `%LOCALAPPDATA%\NextGenAI\ExcelContactExtractor\config.json`
- Logs: `%LOCALAPPDATA%\NextGenAI\ExcelContactExtractor\logs\nextgenai_extractor.log`

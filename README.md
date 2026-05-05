# Track Record Remittance Updater

Automates ingestion of servicer remittance reports into the Hillcrest Track Record workbook. Replaces a manual, error-prone copy-paste workflow with a one-click GUI tool.

## What It Does

Each quarter, cash flow data from servicer remittance reports (`.xls`) must be entered into the Track Record workbook's **Gross Cashflows** tab. This tool:

1. Parses remittance files (currently supports Equitrust)
2. Matches deals by name (exact match → alias lookup → fuzzy match)
3. Finds the correct month rows in the workbook
4. Writes values into the appropriate cells
5. Creates backups before every write
6. Logs all operations to `_logs/`

## Project Structure

```
├── gui.py                   # GUI entry point (CustomTkinter)
├── extractor.py             # Core logic: workbook read/write, deal matching
├── servicer_equitrust.py    # Equitrust remittance report parser
├── test_run.py              # End-to-end test framework
├── install_track_record.bat # Windows installer script
├── requirements.txt         # Python dependencies
├── fonts/                   # Bundled Libre Baskerville TTFs
├── _input/                  # Drop remittance files here (gitignored)
└── _logs/                   # Run logs (gitignored)
```

## Installation

### Prerequisites
- Python 3.13+
- Windows (the GUI uses Windows-specific font loading)

### Quick Install
Run the batch installer:
```
install_track_record.bat
```

### Manual Install
```bash
pip install -r requirements.txt
```

## Usage

1. Launch the GUI:
   ```
   python gui.py
   ```
2. Click **"Add Files"** to select remittance `.xls`/`.xlsx` files (copied into `_input/`)
3. Click **Run** — the tool processes all files and updates the Track Record workbook

The workbook path is configured at the top of `gui.py` (`WORKBOOK_PATH` constant).

## Dependencies

- `xlrd` — Read legacy `.xls` files
- `openpyxl` — Read/write `.xlsx` workbooks
- `pandas` — Data manipulation
- `rapidfuzz` — Fuzzy string matching for deal names
- `customtkinter` — Modern themed GUI

## Deal Name Matching

The extractor resolves remittance deal names to workbook columns via:
1. **Alias lookup** — hardcoded mappings for known mismatches (e.g., "Camp Margaritaville" → "Margaritaville")
2. **Exact match** — case-insensitive string comparison
3. **Fuzzy match** — rapidfuzz scoring with a configurable threshold (default: 70)

## Testing

```bash
python test_run.py
```

Runs an end-to-end test: clears target month rows in a test copy of the workbook, repopulates from remittance data, and reports cell-level differences.

## License

Proprietary — Saluda Grade Advisory LLC

"""
extractor.py — Track Record Remittance Updater Core Logic

Reads remittance report files from _input/, parses them via servicer plugins,
and writes monthly cash flow totals into the Gross Cashflows tab of the
existing Track Record workbook.

Key behaviors:
  - Auto-backup before modifying the workbook
  - Match deals by name (exact first, fuzzy fallback via rapidfuzz)
  - Match months to existing rows in col B; create new rows if needed
  - Skip cells that already have data (duplicate prevention)
  - Add new deal columns for deals not found in the workbook
  - Write persistent log file to _logs/
"""

from __future__ import annotations

import re
import shutil
from datetime import datetime
from pathlib import Path

import openpyxl
from openpyxl.utils import get_column_letter
from rapidfuzz import fuzz, process

from servicer_equitrust import RemittanceRecord, can_parse as equitrust_can_parse, parse as equitrust_parse


# ── Configuration ─────────────────────────────────────────────────────────────

TAB_HUB = "Gross Cashflows"

# Row layout in Gross Cashflows (1-indexed)
ROW_RATE_TYPE  = 7
ROW_DEAL_NAME  = 8
ROW_VEHICLE    = 9
ROW_REALIZED   = 10
ROW_STRATEGY   = 11
ROW_DATA_START = 12

COL_DATE = 2   # Column B = date series
COL_DEAL_START = 5  # Column E = first deal

# Fuzzy match threshold (0-100)
FUZZY_MATCH_THRESHOLD = 70

# ── Name Aliases ──────────────────────────────────────────────────────────────
# Maps remittance property names → canonical workbook deal names.
# Add entries here when a servicer uses a different name for the same deal.

NAME_ALIASES = {
    "10201, 10221, 10231 and 10241 wateridge circle": "Elements at Wateridge",
    "marbaya apartments":                             "Marbaya",
    "carlsbad industrial":                            "Carlsbad Innovate",
    "echelon at 1200 cahuenga":                       "1200 N Cahuenga",
    "hyatt regency jacksonville riverfront":          "Hyatt Jacksonville",
    "residence inn by marriott santa fe":             "RI Santa Fe",
    "reunion resort & golf club":                     "Reunion Resort",
    "station 16 apartments":                          "Station 16 (Senior Mezzanine)",
    "camp margaritaville":                            "Margaritaville",
    "2301 rexwood drive":                             "Rexwoods Portfolio",
    "121 e grand ave":                                "50 F",
    "8500 harwood":                                   "WaterPark @ Briarwood",
}


# ── Servicer Registry ─────────────────────────────────────────────────────────

SERVICERS = [
    ("Equitrust", equitrust_can_parse, equitrust_parse),
    # Add more servicers here: ("ServicerName", can_parse_fn, parse_fn)
]


# ── Backup ────────────────────────────────────────────────────────────────────

def create_backup(workbook_path: Path, log_fn=print) -> Path:
    """Create a timestamped backup copy of the workbook before modification."""
    timestamp = datetime.now().strftime("%Y%m%d_%H%M%S")
    backup_name = f"{workbook_path.stem}_backup_{timestamp}{workbook_path.suffix}"
    backup_path = workbook_path.parent / backup_name
    shutil.copy2(workbook_path, backup_path)
    log_fn(f"📋 Backup created: {backup_name}")
    return backup_path


# ── Deal Indexing ─────────────────────────────────────────────────────────────

def index_deals(ws_read, wb=None) -> dict[str, int]:
    """
    Build {deal_name_stripped: col_index} from Gross Cashflows row 8.
    Skips label columns A-D.

    Row 8 cells often contain cross-sheet formulas like ='Property Details'!D8
    whose cached values are unavailable in openpyxl (data_only mode returns None).
    When that happens, we resolve the reference by reading Property Details col D
    from the formula-mode workbook (wb).
    """
    deals = {}
    # Formula-mode worksheet for fallback resolution
    ws_formula = wb[TAB_HUB] if wb is not None else None

    for cell in ws_read[ROW_DEAL_NAME]:
        if cell.column < COL_DEAL_START:
            continue

        val = cell.value
        name = str(val).strip() if val else None

        # Cached value missing — try resolving via formula reference
        if not name and ws_formula is not None:
            raw = ws_formula.cell(ROW_DEAL_NAME, cell.column).value
            if raw and isinstance(raw, str):
                m = re.search(r"'Property Details'!\$?D(\d+)", raw, re.IGNORECASE)
                if m:
                    pd_val = wb["Property Details"].cell(int(m.group(1)), 4).value
                    name = str(pd_val).strip() if pd_val else None

        if name:
            deals[name] = cell.column

    return deals


def match_deal(remittance_name: str, deal_index: dict[str, int], log_fn=print) -> int | None:
    """
    Match a remittance deal name to a column in the workbook.
    Returns column index or None if no match found.
    Order: alias lookup → exact match → fuzzy match.
    """
    # Check alias map first
    alias_key = remittance_name.strip().lower()
    if alias_key in NAME_ALIASES:
        canonical = NAME_ALIASES[alias_key]
        for deal_name, col in deal_index.items():
            if deal_name.lower() == canonical.lower():
                log_fn(f"    ↳ Alias: '{remittance_name}' → '{deal_name}'")
                return col

    # Exact match (case-insensitive)
    for deal_name, col in deal_index.items():
        if deal_name.lower() == remittance_name.lower():
            return col

    # Fuzzy match
    if not deal_index:
        return None

    result = process.extractOne(
        remittance_name,
        deal_index.keys(),
        scorer=fuzz.token_sort_ratio,
        score_cutoff=FUZZY_MATCH_THRESHOLD,
    )

    if result:
        matched_name, score, _ = result
        log_fn(f"    ↳ Fuzzy match: '{remittance_name}' → '{matched_name}' (score: {score})")
        return deal_index[matched_name]

    return None


# ── Month Row Management ──────────────────────────────────────────────────────

def _same_month(dt1: datetime, dt2: datetime) -> bool:
    """Check if two dates are in the same year+month."""
    return dt1.year == dt2.year and dt1.month == dt2.month


def _find_anchor(ws_read) -> tuple[int, datetime] | None:
    """
    Find the first row in col B that has a real datetime value (the EOMONTH anchor).
    Returns (row_index, datetime) or None if not found.
    """
    for row in range(ROW_DATA_START, min(ROW_DATA_START + 20, ws_read.max_row + 1)):
        val = ws_read.cell(row=row, column=COL_DATE).value
        if isinstance(val, datetime):
            return row, val
    return None


def find_month_row(ws_read, target_date: datetime, max_row: int) -> int | None:
    """
    Find the row in Gross Cashflows where col B matches the target month.
    Compares year+month only (workbook uses end-of-month dates).

    Primary:   read datetime values from col B (works when Excel has cached them).
    Fallback:  compute row from EOMONTH anchor — col B is =EOMONTH(B{prev},1)
               so row = anchor_row + months_between(anchor_date, target_date).
    Returns row index or None if not found.
    """
    # ── Primary: scan for cached datetime values ──────────────────────────────
    for row in range(ROW_DATA_START, max_row + 1):
        cell_val = ws_read.cell(row=row, column=COL_DATE).value
        if cell_val is None:
            continue
        if isinstance(cell_val, datetime):
            if _same_month(cell_val, target_date):
                return row
        elif isinstance(cell_val, str):
            for fmt in ("%m/%d/%Y", "%m/%d/%y", "%Y-%m-%d", "%B %Y"):
                try:
                    parsed = datetime.strptime(cell_val.strip(), fmt)
                    if _same_month(parsed, target_date):
                        return row
                    break
                except ValueError:
                    continue

    # ── Fallback: compute from EOMONTH anchor ─────────────────────────────────
    anchor = _find_anchor(ws_read)
    if anchor is None:
        return None

    anchor_row, anchor_date = anchor
    months_diff = (target_date.year - anchor_date.year) * 12 + (target_date.month - anchor_date.month)
    if months_diff < 0:
        return None

    candidate_row = anchor_row + months_diff
    if candidate_row > max_row:
        return None

    return candidate_row


def _end_of_month(dt: datetime) -> datetime:
    """Return the last day of the month for the given date."""
    import calendar
    last_day = calendar.monthrange(dt.year, dt.month)[1]
    return datetime(dt.year, dt.month, last_day)


def create_month_row(ws, target_date: datetime, max_row: int) -> int:
    """
    Create a new row at the correct chronological position for the target month.
    Inserts a row and writes the end-of-month date in col B (matching workbook convention).
    Returns the new row index.
    """
    insert_at = max_row + 1  # Default: append at end

    # Find correct chronological position
    for row in range(ROW_DATA_START, max_row + 1):
        cell_val = ws.cell(row=row, column=COL_DATE).value
        if cell_val is None:
            continue

        if isinstance(cell_val, datetime):
            if (cell_val.year, cell_val.month) > (target_date.year, target_date.month):
                insert_at = row
                break

    # Insert row
    ws.insert_rows(insert_at)
    ws.cell(row=insert_at, column=COL_DATE, value=_end_of_month(target_date))

    return insert_at


# ── New Deal Column ───────────────────────────────────────────────────────────

def add_new_deal_column(ws, deal_name: str, max_col: int, log_fn=print) -> int:
    """
    Add a new deal column at the end of the deal range.
    Sets deal name in row 8. Returns the new column index.
    """
    new_col = max_col + 1
    ws.cell(row=ROW_DEAL_NAME, column=new_col, value=deal_name)
    log_fn(f"  ➕ New deal column added: '{deal_name}' at col {get_column_letter(new_col)}")
    return new_col


# ── Core Update Logic ─────────────────────────────────────────────────────────

def should_skip(ws, row: int, col: int) -> bool:
    """Returns True if the cell already has data (non-None, non-zero)."""
    val = ws.cell(row=row, column=col).value
    if val is None:
        return False
    # Check for formula
    if isinstance(val, str) and val.startswith("="):
        return True
    try:
        return float(val) != 0
    except (ValueError, TypeError):
        return bool(val)


def process_records(
    ws,
    ws_read,
    records: list[RemittanceRecord],
    deal_index: dict[str, int],
    log_fn=print,
) -> dict:
    """
    Write remittance records into the Gross Cashflows worksheet.
    ws      — opened normally (for writing; formulas preserved)
    ws_read — opened with data_only=True (for reading cached formula values)
    Returns summary stats dict.
    """
    stats = {
        "written": 0,
        "skipped_duplicate": 0,
        "skipped_no_match": 0,
        "new_deals": 0,
        "new_rows": 0,
        "deals_updated": set(),
    }

    max_row = ws_read.max_row
    max_col = max(deal_index.values()) if deal_index else COL_DEAL_START - 1
    # Cache for rows we create during this run (not visible in ws_read)
    new_month_rows: dict[tuple, int] = {}

    for record in records:
        # Match deal
        col = match_deal(record.deal_name, deal_index, log_fn)

        if col is None:
            # Add new deal column
            max_col = add_new_deal_column(ws, record.deal_name, max_col, log_fn)
            col = max_col
            deal_index[record.deal_name] = col
            stats["new_deals"] += 1

        # Find or create month row
        month_key = (record.date.year, record.date.month)
        row = new_month_rows.get(month_key) or find_month_row(ws_read, record.date, max_row)
        if row is None:
            row = create_month_row(ws, record.date, max_row)
            max_row = ws.max_row  # Update after insert
            new_month_rows[month_key] = row
            stats["new_rows"] += 1

        # Check for existing data
        if should_skip(ws, row, col):
            stats["skipped_duplicate"] += 1
            continue

        # Write the total cash flow
        ws.cell(row=row, column=col, value=record.total_cf)
        stats["written"] += 1
        stats["deals_updated"].add(record.deal_name)

    return stats


# ── Input Folder Scanning ─────────────────────────────────────────────────────

def scan_input_folder(input_folder: Path, log_fn=print) -> list[RemittanceRecord]:
    """
    Scan _input/ folder, detect servicer format, and parse all files.
    Returns aggregated list of RemittanceRecord objects.
    """
    all_records: list[RemittanceRecord] = []

    files = [
        f for f in input_folder.iterdir()
        if f.is_file() and f.suffix.lower() in (".xls", ".xlsx", ".xlsm")
    ]

    if not files:
        log_fn("⚠️  No remittance files found in _input/ folder")
        return []

    log_fn(f"Found {len(files)} file(s) in _input/\n")

    for file_path in files:
        parsed = False
        for servicer_name, can_parse_fn, parse_fn in SERVICERS:
            if can_parse_fn(file_path):
                log_fn(f"── {file_path.name} [{servicer_name}]")
                records = parse_fn(file_path, log_fn)
                all_records.extend(records)
                parsed = True
                break

        if not parsed:
            log_fn(f"⚠️  Unrecognized format: {file_path.name} — skipped")

    return all_records


# ── Logging ───────────────────────────────────────────────────────────────────

def write_log_file(log_folder: Path, workbook_name: str, stats: dict, files_processed: int):
    """Write a persistent log file with run summary."""
    log_folder.mkdir(parents=True, exist_ok=True)
    timestamp = datetime.now().strftime("%Y%m%d_%H%M%S")
    log_path = log_folder / f"update_{timestamp}.log"

    lines = [
        f"Track Record Update Log",
        f"{'=' * 50}",
        f"Timestamp:        {datetime.now().strftime('%Y-%m-%d %H:%M:%S')}",
        f"Workbook:         {workbook_name}",
        f"Files Processed:  {files_processed}",
        f"",
        f"Results:",
        f"  Rows Written:       {stats['written']}",
        f"  Skipped (existing): {stats['skipped_duplicate']}",
        f"  Skipped (no match): {stats['skipped_no_match']}",
        f"  New Deal Columns:   {stats['new_deals']}",
        f"  New Month Rows:     {stats['new_rows']}",
        f"  Deals Updated:      {len(stats['deals_updated'])}",
        f"",
        f"Deals touched:",
    ]
    for deal in sorted(stats["deals_updated"]):
        lines.append(f"    - {deal}")

    log_path.write_text("\n".join(lines), encoding="utf-8")
    return log_path


# ── Entry Point ───────────────────────────────────────────────────────────────

def run_update(workbook_path: Path, input_folder: Path, log_fn=print):
    """
    Main orchestration:
    1. Scan input folder for remittance files
    2. Parse all files via servicer plugins
    3. Load workbook, create backup
    4. Write cash flows to Gross Cashflows tab
    5. Save workbook, write log file
    """
    # Step 1-2: Parse remittance files
    records = scan_input_folder(input_folder, log_fn)
    if not records:
        log_fn("\nNo records to process. Check _input/ folder.")
        return

    log_fn(f"\n{'=' * 50}")
    log_fn(f"Total records parsed: {len(records)}")
    log_fn(f"{'=' * 50}\n")

    # Step 3: Load workbook and create backup
    log_fn(f"Loading workbook: {workbook_path.name}")

    # Load data_only for reading cached formula values (deal names, dates);
    # load normally for writing so formulas are preserved on save.
    wb_read = openpyxl.load_workbook(str(workbook_path), data_only=True)
    wb = openpyxl.load_workbook(str(workbook_path))

    if TAB_HUB not in wb.sheetnames:
        raise ValueError(f"Tab '{TAB_HUB}' not found in workbook. Available: {wb.sheetnames}")

    create_backup(workbook_path, log_fn)

    # Step 4: Index deals and process records
    ws = wb[TAB_HUB]
    ws_read = wb_read[TAB_HUB]
    deal_index = index_deals(ws_read, wb=wb)  # resolve cross-sheet formula refs via wb
    log_fn(f"Indexed {len(deal_index)} existing deals in Gross Cashflows\n")

    stats = process_records(ws, ws_read, records, deal_index, log_fn)

    # Step 5: Save and log
    log_fn(f"\n{'=' * 50}")
    log_fn(f"Summary:")
    log_fn(f"  Rows written:       {stats['written']}")
    log_fn(f"  Skipped (existing): {stats['skipped_duplicate']}")
    log_fn(f"  Skipped (no match): {stats['skipped_no_match']}")
    log_fn(f"  New deal columns:   {stats['new_deals']}")
    log_fn(f"  New month rows:     {stats['new_rows']}")
    log_fn(f"  Deals updated:      {len(stats['deals_updated'])}")

    if stats["written"] > 0 or stats["new_deals"] > 0:
        wb.save(str(workbook_path))
        log_fn(f"\n💾 Workbook saved: {workbook_path.name}")
    else:
        log_fn(f"\nNo changes made — workbook not modified.")

    # Write persistent log
    log_folder = input_folder.parent / "_logs"
    log_path = write_log_file(log_folder, workbook_path.name, stats, len(records))
    log_fn(f"📄 Log written: {log_path.name}")

    return stats

"""
test_run.py — Test case: clear Oct/Nov/Dec 2025, repopulate, compare to original.

Usage: python test_run.py
"""

import sys
from pathlib import Path
from datetime import datetime

import openpyxl

# ── Paths ─────────────────────────────────────────────────────────────────────

SCRIPT_DIR   = Path(__file__).resolve().parent
ORIGINAL     = Path(r"C:\Users\JonahLevy\Saluda Grade Advisory LLC\Saluda Grade CRE - Track Record\2025\Q4\Archive\Track Record Q4 2025 Draft v1.6 remove tables.xlsx")
TEST_COPY    = SCRIPT_DIR / "Track Record TEST COPY.xlsx"
INPUT_FOLDER = SCRIPT_DIR / "_input"

TEST_MONTHS  = [(2025, 10), (2025, 11), (2025, 12)]  # Oct, Nov, Dec 2025
TAB          = "Gross Cashflows"
COL_DATE     = 2   # col B
COL_START    = 5   # col E — first deal column
ROW_DATA_START = 12

sys.path.insert(0, str(SCRIPT_DIR))
from extractor import run_update


# ── Helpers ───────────────────────────────────────────────────────────────────

def _find_anchor_test(ws) -> tuple[int, datetime] | None:
    """Find the first row with a real datetime in col B (the EOMONTH anchor)."""
    for row in range(ROW_DATA_START, min(ROW_DATA_START + 20, ws.max_row + 1)):
        val = ws.cell(row=row, column=COL_DATE).value
        if isinstance(val, datetime):
            return row, val
    return None


def scan_data_rows(ws, target_months: list[tuple]) -> dict[tuple, int]:
    """
    Return {(year, month): row_number} for each target month found in col B.
    Primary:  reads cached datetime values.
    Fallback: computes row from EOMONTH anchor when formulas have no cached values.
    """
    result = {}
    # Primary scan
    for row in range(ROW_DATA_START, ws.max_row + 1):
        val = ws.cell(row=row, column=COL_DATE).value
        if isinstance(val, datetime):
            key = (val.year, val.month)
            if key in target_months:
                result[key] = row
    if result:
        return result

    # Fallback: derive from anchor
    anchor = _find_anchor_test(ws)
    if anchor is None:
        return result
    anchor_row, anchor_date = anchor
    for ym in target_months:
        months_diff = (ym[0] - anchor_date.year) * 12 + (ym[1] - anchor_date.month)
        if months_diff >= 0:
            result[ym] = anchor_row + months_diff
    return result


def snapshot_rows(ws, month_rows: dict[tuple, int]) -> dict[tuple, dict[int, object]]:
    """Return {(year, month): {col: value}} for all deal columns in the target rows."""
    snap = {}
    max_col = ws.max_column
    for key, row in month_rows.items():
        snap[key] = {
            col: ws.cell(row=row, column=col).value
            for col in range(COL_START, max_col + 1)
        }
    return snap


def clear_rows(ws, month_rows: dict[tuple, int]):
    """Set all deal cells in the target rows to None."""
    max_col = ws.max_column
    for row in month_rows.values():
        for col in range(COL_START, max_col + 1):
            ws.cell(row=row, column=col).value = None


def month_label(key: tuple) -> str:
    return datetime(key[0], key[1], 1).strftime("%B %Y")


# ── Step 1: Snapshot original ─────────────────────────────────────────────────

print("=" * 60)
print("STEP 1 — Reading original workbook")
print("=" * 60)

wb_orig = openpyxl.load_workbook(str(ORIGINAL), data_only=True)
ws_orig = wb_orig[TAB]
orig_rows = scan_data_rows(ws_orig, TEST_MONTHS)

if not orig_rows:
    print("ERROR: Could not find Oct/Nov/Dec 2025 rows in original workbook.")
    print("       Check that the date column uses datetime values.")
    sys.exit(1)

for key, row in sorted(orig_rows.items()):
    print(f"  Found {month_label(key)}: row {row}")

orig_snap = snapshot_rows(ws_orig, orig_rows)

# Count non-empty deal cells in original
orig_counts = {k: sum(1 for v in cells.values() if v not in (None, 0, "")) for k, cells in orig_snap.items()}
for key in sorted(orig_snap):
    print(f"  {month_label(key)}: {orig_counts[key]} non-empty deal cells in original")

wb_orig.close()


# ── Step 2: Clear rows in TEST COPY ──────────────────────────────────────────

print()
print("=" * 60)
print("STEP 2 — Clearing Oct/Nov/Dec 2025 in TEST COPY")
print("=" * 60)

wb_test = openpyxl.load_workbook(str(TEST_COPY), data_only=True)
ws_test_read = wb_test[TAB]
test_rows_before = scan_data_rows(ws_test_read, TEST_MONTHS)
snap_before = snapshot_rows(ws_test_read, test_rows_before)
wb_test.close()

# Open without data_only to clear
wb_test_write = openpyxl.load_workbook(str(TEST_COPY))
ws_test_write = wb_test_write[TAB]
clear_rows(ws_test_write, test_rows_before)
wb_test_write.save(str(TEST_COPY))
wb_test_write.close()
print(f"  Cleared rows {sorted(test_rows_before.values())} in TEST COPY")


# ── Step 3: Run extractor ─────────────────────────────────────────────────────

print()
print("=" * 60)
print("STEP 3 — Running extractor on TEST COPY")
print("=" * 60)

logs = []
run_update(TEST_COPY, INPUT_FOLDER, log_fn=lambda msg: logs.append(msg))
for line in logs:
    try:
        print(line)
    except UnicodeEncodeError:
        print(line.encode("ascii", "replace").decode("ascii"))


# ── Step 4: Read TEST COPY results ────────────────────────────────────────────

print()
print("=" * 60)
print("STEP 4 — Reading TEST COPY after update")
print("=" * 60)

wb_after = openpyxl.load_workbook(str(TEST_COPY), data_only=True)
ws_after = wb_after[TAB]
test_rows_after = scan_data_rows(ws_after, TEST_MONTHS)
snap_after = snapshot_rows(ws_after, test_rows_after)
wb_after.close()

after_counts = {k: sum(1 for v in cells.values() if v not in (None, 0, "")) for k, cells in snap_after.items()}
for key in sorted(snap_after):
    print(f"  {month_label(key)}: {after_counts[key]} non-empty deal cells after update")


# ── Step 5: Compare ───────────────────────────────────────────────────────────

print()
print("=" * 60)
print("STEP 5 — Comparison (ORIGINAL is source of truth)")
print("=" * 60)

# Get deal name mapping from original (data_only) for readable output
wb_orig2 = openpyxl.load_workbook(str(ORIGINAL), data_only=True)
ws_orig2 = wb_orig2[TAB]
deal_names = {}
for col in range(COL_START, ws_orig2.max_column + 1):
    v = ws_orig2.cell(8, col).value
    if v:
        deal_names[col] = str(v).strip()
wb_orig2.close()

total_diffs = 0
total_matches = 0

for key in sorted(TEST_MONTHS):
    if key not in orig_snap:
        print(f"\n  {month_label(key)}: row not found in original — skip")
        continue
    if key not in snap_after:
        print(f"\n  {month_label(key)}: row not found in TEST COPY after update — MISSING")
        continue

    orig_cells  = orig_snap[key]
    after_cells = snap_after[key]

    diffs = []
    for col in sorted(set(orig_cells) | set(after_cells)):
        o = orig_cells.get(col)
        a = after_cells.get(col)

        # Treat None/0/"" as blank
        def blank(v): return v is None or v == 0 or v == ""
        if blank(o) and blank(a):
            continue

        def num(v):
            try: return round(float(v), 2)
            except: return v

        if num(o) != num(a):
            deal = deal_names.get(col, f"col {col}")
            diffs.append((col, deal, o, a))
        else:
            total_matches += 1

    total_diffs += len(diffs)
    status = "MATCH" if not diffs else f"{len(diffs)} DIFF(S)"
    print(f"\n  {month_label(key)}: {status}")
    for col, deal, orig_val, new_val in diffs:
        print(f"    [{col:>3}] {deal:<35}  orig={orig_val}  got={new_val}")


print()
print("=" * 60)
print(f"RESULT: {total_matches} cells matched, {total_diffs} differences")
if total_diffs == 0:
    print("  PASS: extractor reproduced the original data correctly.")
else:
    print("  FAIL: differences found -- see above. Original is source of truth.")

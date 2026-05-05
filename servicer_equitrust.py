"""
servicer_equitrust.py — Equitrust Remittance Report Parser

Handles consolidated .xls remittance reports from Equitrust.
One file covers all deals across all reporting periods.

Expected columns (order may vary):
    Property Name, Date Pmt Recv'd, Beginning Balance, Other Adj Princ,
    Principal Collected, Interest Collected, Late Charges, Prepay Penalty,
    Other Amts, Next Pmt Due, Ending Balance, Ownership %

Output: list of normalized RemittanceRecord dicts.
"""

from __future__ import annotations

from dataclasses import dataclass
from datetime import datetime
from pathlib import Path
from typing import Optional

import xlrd


# ── Data Model ────────────────────────────────────────────────────────────────

@dataclass
class RemittanceRecord:
    deal_name: str
    date: datetime  # Month of the payment (derived from Date Pmt Recv'd)
    principal: float
    interest: float
    late_charges: float
    prepay_penalty: float
    other_amts: float
    total_cf: float  # Sum of all components above


# ── Column Detection ──────────────────────────────────────────────────────────

# Canonical column names (lowercased, whitespace-normalized) → field mapping
COLUMN_ALIASES = {
    "property name":        "deal_name",
    "property nam":         "deal_name",
    "property":             "deal_name",
    "investment name":      "deal_name",
    "date pmt recv'd":      "date",
    "date pmt received":    "date",
    "date payment recv'd":  "date",
    "payment date":         "date",
    "principal collected":  "principal",
    "principal":            "principal",
    "interest collected":   "interest",
    "interest":             "interest",
    "late charges":         "late_charges",
    "late charge":          "late_charges",
    "prepay penalty":       "prepay_penalty",
    "prepayment penalty":   "prepay_penalty",
    "other amts":           "other_amts",
    "other amounts":        "other_amts",
    "other adj princ":      "other_adj_princ",
}

# Required fields for a valid parse
REQUIRED_FIELDS = {"deal_name", "date", "principal", "interest"}


def _normalize_header(val: str) -> str:
    """Lowercase, strip, and collapse multiple spaces."""
    import re
    return re.sub(r'\s+', ' ', val.strip().lower())


def _detect_header_row(sheet) -> tuple[int, dict[str, int]]:
    """
    Scan first 20 rows to find the header row.
    Returns (header_row_index, {field_name: col_index}).
    """
    for row_idx in range(min(20, sheet.nrows)):
        row_values = sheet.row_values(row_idx)
        col_map = {}
        for col_idx, val in enumerate(row_values):
            if not isinstance(val, str):
                continue
            cleaned = _normalize_header(val)
            if cleaned in COLUMN_ALIASES:
                col_map[COLUMN_ALIASES[cleaned]] = col_idx

        # Check if we found enough required columns
        if REQUIRED_FIELDS.issubset(col_map.keys()):
            return row_idx, col_map

    return -1, {}


# ── Public Interface ──────────────────────────────────────────────────────────

def can_parse(file_path: Path) -> bool:
    """
    Returns True if this file looks like an Equitrust remittance report.
    Checks: .xls extension + presence of expected column headers.
    """
    if file_path.suffix.lower() not in (".xls",):
        return False

    try:
        wb = xlrd.open_workbook(str(file_path))
        sheet = wb.sheet_by_index(0)
        header_row, col_map = _detect_header_row(sheet)
        return header_row >= 0
    except Exception:
        return False


def parse(file_path: Path, log_fn=print) -> list[RemittanceRecord]:
    """
    Parse an Equitrust .xls remittance report into normalized records.
    Returns one RemittanceRecord per deal per payment date.
    """
    log_fn(f"  [Equitrust] Opening: {file_path.name}")

    wb = xlrd.open_workbook(str(file_path))
    sheet = wb.sheet_by_index(0)

    header_row, col_map = _detect_header_row(sheet)
    if header_row < 0:
        log_fn(f"  [Equitrust] ERROR: Could not detect header row in {file_path.name}")
        return []

    log_fn(f"  [Equitrust] Header at row {header_row + 1}, columns: {list(col_map.keys())}")

    records: list[RemittanceRecord] = []
    skipped = 0

    for row_idx in range(header_row + 1, sheet.nrows):
        row_values = sheet.row_values(row_idx)

        # Extract deal name
        deal_name_raw = row_values[col_map["deal_name"]]
        if not deal_name_raw or not str(deal_name_raw).strip():
            skipped += 1
            continue
        deal_name = str(deal_name_raw).strip()

        # Extract date
        date_val = _parse_date(row_values[col_map["date"]], wb.datemode)
        if date_val is None:
            skipped += 1
            continue

        # Extract numeric fields
        principal = _safe_float(row_values[col_map.get("principal", -1)] if "principal" in col_map else 0)
        interest = _safe_float(row_values[col_map.get("interest", -1)] if "interest" in col_map else 0)
        late_charges = _safe_float(row_values[col_map.get("late_charges", -1)] if "late_charges" in col_map else 0)
        prepay_penalty = _safe_float(row_values[col_map.get("prepay_penalty", -1)] if "prepay_penalty" in col_map else 0)
        other_amts = _safe_float(row_values[col_map.get("other_amts", -1)] if "other_amts" in col_map else 0)

        total_cf = principal + interest + late_charges + prepay_penalty + other_amts

        # Skip zero-value rows (no actual payment)
        if total_cf == 0:
            skipped += 1
            continue

        records.append(RemittanceRecord(
            deal_name=deal_name,
            date=date_val,
            principal=principal,
            interest=interest,
            late_charges=late_charges,
            prepay_penalty=prepay_penalty,
            other_amts=other_amts,
            total_cf=total_cf,
        ))

    log_fn(f"  [Equitrust] Parsed {len(records)} records, skipped {skipped} rows")
    return records


# ── Helpers ───────────────────────────────────────────────────────────────────

def _parse_date(value, datemode: int) -> Optional[datetime]:
    """Parse a date from an xlrd cell value (could be float/serial or string)."""
    if isinstance(value, float) and value > 0:
        try:
            return datetime(*xlrd.xldate_as_tuple(value, datemode))
        except (ValueError, xlrd.XLDateError):
            return None
    if isinstance(value, str):
        value = value.strip()
        for fmt in ("%m/%d/%Y", "%m/%d/%y", "%Y-%m-%d", "%m-%d-%Y"):
            try:
                return datetime.strptime(value, fmt)
            except ValueError:
                continue
    return None


def _safe_float(value) -> float:
    """Convert a cell value to float, defaulting to 0.0 on failure."""
    if value is None or value == "":
        return 0.0
    try:
        return float(value)
    except (ValueError, TypeError):
        return 0.0

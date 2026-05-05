# Track Record Remittance Updater — Project Status
**Last updated:** April 27, 2026
**Owner:** Saluda Grade Advisory LLC
**Purpose:** Automate ingestion of Equitrust remittance reports into the Hillcrest Track Record workbook

---

## Overview

This tool replaces a manual, error-prone copy-paste workflow. Each quarter, cash flow data from one or more servicer remittance reports must be entered into the Track Record workbook's **Gross Cashflows** tab (and ultimately individual deal sheets). The automation reads remittance `.xls` files, matches deals by name, finds the correct month rows, and writes the values in place — with full backup, logging, and a GUI front-end.

---

## What Has Been Built

### 1. Servicer Parser — `servicer_equitrust.py`
- Parses Equitrust `.xls` remittance reports
- Auto-detects header row (handles whitespace quirks, truncated column names)
- Outputs structured `RemittanceRecord` objects: deal name, date, principal, interest, late charges, prepay penalty, other amounts, total CF
- **Validated:** 844 records parsed from the full Equitrust history file (2017–2026), 71 non-data rows correctly skipped

### 2. Core Extractor — `extractor.py`
- Opens the Track Record workbook in dual mode:
  - `data_only=True` for reading (resolves formula-cell values for deal names and dates)
  - Normal mode for writing (preserves formulas on save)
- Resolves cross-sheet formula references (`='Property Details'!D8`, `=$D52`, etc.) to get actual deal names without Excel needing to be open
- Computes correct month rows from the `EOMONTH` anchor row when date cells have no cached values
- Matches remittance deal names to workbook columns via: alias lookup → exact match → fuzzy match (rapidfuzz)
- Skips cells with existing data (no overwrite)
- Creates backup before every write
- Writes persistent log files to `_logs/`

### 3. Deal Name Aliases — `NAME_ALIASES` dict
12 mappings built from real data to bridge remittance names to workbook names, e.g.:
- `"10201, 10221, 10231 and 10241 Wateridge Circle"` → `"Elements at Wateridge"`
- `"Hyatt Regency Jacksonville Riverfront"` → `"Hyatt Jacksonville"`
- `"Camp Margaritaville"` → `"Margaritaville"`
- *(full list in extractor.py)*

### 4. GUI — `gui.py`
- Built with CustomTkinter (light/cream theme)
- Font: **Libre Baskerville** (bundled TTFs loaded at runtime via ctypes — no system install required)
- Animated gradient progress bar, pulsing status dot, animated cell counter, typewriter console log
- **Workbook path is hardcoded** (`WORKBOOK_PATH` constant at top of file) — no browse needed
- **"Add Files" button** opens dialog to select remittance `.xls`/`.xlsx` files and copies them into `_input/`
- Run button auto-enables once workbook is found and at least one remittance file is present
- Non-blocking threaded execution (UI stays responsive during update)
- 3-card stats panel: workbook status (Found/Not Found), remittance file count, last run rows written

### 5. Installer — `install_track_record.bat`
- Verifies Python 3.13, installs pip packages, downloads Libre Baskerville fonts from jsDelivr CDN
- Checks all project files are present

### 6. Test Framework — `test_run.py`
- End-to-end test: clear target months in TEST COPY → run extractor → compare result to original
- Handles formula-only date columns via EOMONTH anchor computation
- Reports cell-level diffs with deal name, column, original value, and computed value

---

## Current Test Results (April 20, 2026)

**Test case:** Clear Oct/Nov/Dec 2025 rows, repopulate from remittance, compare to original.

| Metric | Result |
|---|---|
| Deals indexed from workbook | 52 / 52 |
| Remittance records parsed | 844 |
| Records written | 189 |
| New spurious columns added | 0 |
| `orig=value, got=None` (not in remittance — correct) | ~10 deals |
| **True differences (bugs)** | ~24–25 per month |

### Known Issues Remaining

#### Issue 1 — Keystone Innovation Campus alias
- Remittance name: `"Keystone Innovation Campus"` *(original loan)*
- Currently mapping to: col 27 `"Keystone Innovation Campus"` *(should be empty — deal was refinanced)*
- Should map to: col 36 `"Keystone Innovation Campus Refi"`
- **Fix:** Update `NAME_ALIASES`

#### Issue 2 — Multi-record deals (same property name, multiple remittance rows per month)
The following deals appear with 2+ records per month in the remittance. The extractor currently sums all records, which is incorrect — each remittance row maps to a *different* workbook column (separate tranches / vehicles).

| Deal | Records/month | Pattern observed |
|---|---|---|
| **The Atlantic** | 2 | Both rows: same interest, one has `other_amts`, one doesn't |
| **Elison Park** | 2 (Oct/Dec) | Both rows: interest-only, slightly different amounts |
| **Northern Lights** | 1–5 | Regular interest row (~$47–50K) + large principal-only paydown rows |

- **For Northern Lights:** The regular interest record is what the workbook tracks. Large principal rows are payoff events — likely go to separate rows or are tracked elsewhere.
- **For The Atlantic / Elison Park:** Need to determine which remittance row corresponds to which workbook column (HC vs JV vs Separate Account tranche). Pending direction from user.

#### Issue 3 — Deals in workbook not sourced from Equitrust (correct behavior, not bugs)
These deals have values in the original workbook but no Equitrust remittance record — they are serviced by other servicers or have been taken back. The extractor correctly leaves them untouched:
- Ivy Ridge, Bound Brook, Terra at the Grove, Boston Logistics, Park 1099, Blue Water, 50 F, Keystone Refi, Carlsbad Refi, Fountains at Forestwood

---

## Architecture — File Structure

```
Z_Automations/Track Record/
├── gui.py                    # GUI entry point (double-click to launch)
├── extractor.py              # Core update logic
├── servicer_equitrust.py     # Equitrust .xls parser
├── install_track_record.bat  # One-time installer
├── requirements.txt          # pip dependencies
├── test_run.py               # End-to-end test script
├── PROJECT_STATUS.md         # This file
├── fonts/
│   ├── LibreBaskerville-Regular.ttf
│   ├── LibreBaskerville-Bold.ttf
│   └── LibreBaskerville-Italic.ttf
├── _input/                   # Drop remittance files here
└── _logs/                    # Auto-generated run logs
```

**Dependencies:** Python 3.13, xlrd, openpyxl, pandas, rapidfuzz, customtkinter

---

## Missing Step — Individual Sheet Rollup *(Pending Requirements)*

> **Note added April 27, 2026**
>
> The current architecture writes directly to the **Gross Cashflows** master tab. However, the intended workflow is:
>
> 1. Data is first written into **individual deal sheets** (one sheet per deal or per vehicle)
> 2. Those individual sheets then **roll up** into the master Gross Cashflows tab via formulas
>
> This is a significant architectural addition. The current extractor skips this intermediate layer entirely.
>
> **Direction pending.** Once the sheet structure and rollup formula conventions are confirmed, this step will be incorporated into `extractor.py` as a pre-write or parallel-write stage.

---

## What Remains Before Production Use

| Priority | Task | Status |
|---|---|---|
| 🔴 **Critical** | Fix Keystone alias — `"Keystone Innovation Campus"` must map to Refi column (col 36), not original (col 27) | Ready to implement in `extractor.py` |
| 🔴 **Critical** | Clarify multi-tranche split for **The Atlantic** — which remittance row → which workbook column | **Awaiting user direction** |
| 🔴 **Critical** | Clarify multi-tranche split for **Elison Park** — same issue | **Awaiting user direction** |
| 🔴 **Critical** | Clarify **Northern Lights** — use regular interest row only, or include principal paydown rows? | **Awaiting user direction** |
| 🟡 **Medium** | Fix stale `"Auria Sans, Avenir Next..."` font family string still present in `gui.py` | Minor — replace with `FONT_FAMILY` constant |
| 🟡 **Medium** | Confirm live workbook path — update `WORKBOOK_PATH` in `gui.py` (currently points to `~/Saluda Grade Advisory LLC/Saluda Grade CRE - Track Record/Track Record.xlsx`) | One-line change |
| 🟡 **Medium** | Implement individual deal sheet write + rollup architecture (see section below) | **Awaiting user direction on sheet structure** |
| 🟢 **Low** | Add support for additional servicers beyond Equitrust | Future phase |
| 🟢 **Low** | Clean up test copy backups generated during testing | Minor housekeeping |
| 🟢 **Low** | Gate `test_run.py` behind a flag or move out of production folder | Minor |

---

## To Complete This Project — Step by Step

### Step 1 — Answer the following questions (user input required)

1. **Keystone Innovation Campus:** Confirm the correct workbook column is `"Keystone Innovation Campus Refi"` (col 36) and the original `"Keystone Innovation Campus"` column should never be written to.

2. **The Atlantic (2 remittance rows/month):** Identify which row goes to which column. The two rows have the same interest amount but one has `other_amts` populated. Which is HC, which is JV / tranche 2?

3. **Elison Park (2 rows/month in Oct, Dec):** Same question — which row maps to which workbook column?

4. **Northern Lights (up to 5 rows/month):** Should only the regular monthly interest row (~$47–50K) be used, and paydown rows ignored? Or do paydowns belong in a different column/row?

5. **Individual sheet rollup:** Does data need to be written to individual deal sheets first (which then formula-link into the Gross Cashflows master tab), or is direct write to Gross Cashflows the final intended behavior?

6. **Live workbook path:** Confirm the full OneDrive path to the live `Track Record.xlsx` for `WORKBOOK_PATH`.

### Step 2 — Code changes (after answers)

- Update `NAME_ALIASES` in `extractor.py`:
  - Add `"keystone innovation campus"` → `"Keystone Innovation Campus Refi"`
- Update multi-tranche logic in `extractor.py`:
  - Detect when a deal has 2+ remittance rows and route each to its correct column (by `other_amts`, amount threshold, or row order)
- Patch `gui.py`: replace residual `"Auria Sans, Avenir Next..."` string with `FONT_FAMILY`
- If individual sheet rollup is required: implement pre-write stage in `extractor.py`

### Step 3 — Final validation

- Re-run `test_run.py` on TEST COPY against Oct/Nov/Dec 2025 — target 0 true diffs
- Verify Run button flow works end-to-end: Add Files → Run → Open Workbook
- Confirm backup is created and log is written

### Step 4 — Production cutover

- Point `WORKBOOK_PATH` at live file
- Drop Q1 2026 remittance file(s) into `_input/`
- Run

---

## What Is NOT in Scope (Confirmed)

- Deals serviced by other servicers (not Equitrust) — extractor ignores them
- Deals where the loan has been paid off / taken back — extractor correctly skips
- Manually overridden values in the workbook — `should_skip()` prevents overwriting existing data

# Google Sheet Structure — Sales vs. Target Dashboard

This document describes the **exact tab names and layout** the dashboard reads from your Google Sheet. Do not rename the tabs listed below.

---

## Setup

1. Share your Google Sheet with the Google account connected to Replit.
2. Copy the **Spreadsheet ID** from the URL:
   `https://docs.google.com/spreadsheets/d/<SPREADSHEET_ID>/edit`
3. Add it as a Replit Secret named `GOOGLE_SHEET_ID`.

---

## Required Tabs (exact names)

### Monthly Summary tab — `<MONTH> <YEAR> Summary`

Name this tab after the reporting month, e.g. **`JUNE 2026 Summary`**. When the month rolls over, rename the tab (or add a new one) — the dashboard auto-discovers any tab ending in `"Summary"` that isn't one of the fixed structural tabs below.

**Row layout:**

| Row | Contents |
|-----|----------|
| Row 1 | Title cell: `"ACHIEVEMENT VS. TARGET - June 18, 2026"` — the dashboard extracts the report date from here. Column G contains the time-gone percentage (e.g. `"63%"`). |
| Row 2 | Column headers (supervisor, ID Name, zone, target, …, MTD) |
| Rows 3+ | One row per sales executive. Col A = supervisor name (filled down), Col B = exec name (`"ID Name"` label in header), Col C = zone code (Z0XXX), Col D = individual target, Col F = MTD sales. |

**Special rows (the parser handles these automatically):**
- **TOTAL rows** (e.g. `"FARES TOTAL"`, `"HADI TOTAL"`) — skipped; supervisor totals are taken from the Supervisor Summary tab instead.
- **Supervisor self-rows** where Col A = Col B (e.g. `"IVICA"` / `"IVICA"`) — treated as exec rows.
- **Section labels** (`"PRESELL & VANSALES SUPERVISORS"`, `"WHOLESALES"`, `"OUT OF HOME"`, etc.) — skipped automatically.
- **Grand total row** starting with `"ESF RETAIL"` — marks the end of exec data.

---

### `Supervisor Summary`

Canonical source for the manager → supervisor hierarchy and supervisor-level brand split.

**Row layout:**

| Row | Contents |
|-----|----------|
| Row 1 | Sub-header (ignored) |
| Row 2 | Column headers |
| Rows 3–16 | One row per supervisor (see column map below). |
| Rows 18+ | KAM (Key Account Manager) sections — one row per KAE (Key Account Executive). |

**Supervisor Summary column map (0-indexed):**

| Col | Letter | Field |
|-----|--------|-------|
| 0 | A | Manager name (filled down for same manager) |
| 1 | B | Supervisor name |
| 2 | C | Indomie committed target |
| 3 | D | Other brands committed target |
| 4 | E | Total committed target (used as fallback if col I is blank) |
| 5 | F | *(gap / unused)* |
| 6 | G | **Indomie ESF target** ← parser reads this |
| 7 | H | **Other brands ESF target** ← parser reads this |
| 8 | I | **Total ESF target** ← parser reads this |
| 9 | J | **Indomie MTD** ← parser reads this |
| 10 | K | **Other brands MTD** ← parser reads this |
| 11 | L | **MTD total** ← parser reads this |
| 12 | M | Target % achieved (computed; not read) |

**Org structure (4 managers, 11 supervisors):**

| Manager | Supervisors |
|---------|-------------|
| Richard | ATEIA/ASHLEY, Hadi |
| Jihad | Naushad, Fares, Tehsin, Reza |
| Dario | Latheef, Ivica, Reza*, Sajith, Affan, Hani |
| Sarah M. | E-COMMERCE (channel only — no supervisor card shown) |

\* Reza appears under both Jihad and Dario in the sheet; the dashboard de-duplicates and keeps the first occurrence.

---

### `Brandwise Performance`

One row per brand/SKU.

**Row layout:**

| Row | Contents |
|-----|----------|
| Rows 1–4 | Title and metadata rows (ignored) |
| Row 5 | Column headers |
| Rows 6+ | Col A = supplier, Col B = brand name, Col C = ESF target, Col F = MTD sales. |

---

## Updating Daily

1. Open your Google Sheet.
2. Update the relevant cells with the latest numbers.
3. Refresh the dashboard in the browser — it fetches live data on every load.

**When a new month starts:** rename the monthly summary tab to the new month (e.g. `JULY 2026 Summary`). No code changes needed — the dashboard auto-discovers it.

# FTA Excise Portal Scraper v11

**v11 changes from v9:**
- **One sheet per declaration type in `ExciseTax_Combined.xlsx`.** Earlier versions wrote every row from every declaration into a single sheet, which forced header-name unioning across declarations and made the combined report easy to mis-read (HS Code column position drifting between EX201 and EX203 was the original bug report). v11 emits one sheet per declaration, each with its own consistent header set. Sheet names match the short declaration key (e.g. `EX201_ML`, `EX203_ML`, `EX202A_Release`). No cross-declaration header drift is possible by construction.
- **TaxPeriod extraction hardened.** `js_extract_row_summary` now:
  - probes a wider list of known binding-context keys (adds `ETP`, `Period`, `ExciseTaxPeriod`, `Prd`, `ExcisePeriod` to the previously-known `ExcisePrd` / `TaxPeriod`),
  - falls back to broad regex matching on remaining binding keys (catches anything named `_prd_`, `_period_`, `_etp_`),
  - re-tries the entire extraction once after a 300ms delay if the first attempt returned empty (SAP binding sometimes hydrates a tick after the table renders),
  - scans `<th>` text *and* `data-sap-ui-column` attributes for period/DOS markers as a final DOM-side fallback,
  - reports diagnostic info (`keys=[...]`) in the per-row log when extraction still fails so the failing pattern can be added to the known-keys list.

**v9 changes from v8:**

Automated tool for downloading declaration reports from the UAE FTA Excise Tax portal. Built for Andersen Consulting internal use.

**v9 changes from v8:**
- **Header-name alignment in the combined Excel.** Previously the combined report locked its columns to whatever order the *first* source XLSX had, then appended every later row positionally — so HS Code from EX203_ML landed under EX201_ML's column at a different index, and vice versa. The combine step now collects the union of all source headers across every downloaded XLSX (in first-seen order), then maps every row to that union by header *name*. Declarations that don't have a given column write a blank cell under it instead of corrupting the layout. Same fix applies to every declaration type, not just the pair where the bug was first noticed.
- **Smart year mode (default ON).** New checkbox under the date range. When on, every calendar year touched by the selected range gets a single `{year}` search per panel, plus exactly **two edge buffers** at the outer ends of the entire range: `December {first_year - 1}` and `January {last_year + 1}`. The buffers catch declarations submitted at year boundaries whose Tax Period falls in the neighbouring year (e.g. submitted Dec 28 2025 with Tax Period January 2026). Internal year boundaries don't get separate buffers — adjacent year searches already cover them. The combined Excel still groups by `TaxPeriod` from `index.json`, so Month assignment is correct regardless of which pass downloaded the row. Year mode runs even on partial-year date ranges: it overscopes (e.g. picking only March-June 2026 downloads the full year + 2 buffers) on the principle that more data is safer than missing rows. The spot-check is widened in buffer passes to accept either of the two boundary years so legitimate spillover rows aren't mistaken for filter failure.

**v8 changes from v7:**
- **Tax Period drives the combined report.** The portal's month search filters by Date of Submission, not by Tax Period. The scraper now reads each row's Tax Period directly from SAP and writes it to a per-folder `index.json` while downloading. `ExciseTax_Combined.xlsx` then carries two new columns — **TaxPeriod** and **DateOfSubmission** — and the **Month** column reflects each row's *Tax Period* (with the search-month folder name as a fallback only when the period is missing from the portal data). Disk layout is unchanged: files still land in subfolders named after the month you searched.
- **Cross-month dedup.** If the same Transaction Number is downloaded under two different search-month folders for the same declaration type and the same Tax Period, it is written to the combined report only once. Different Tax Periods on the same TXN are kept separately. Skipped files appear in the log.
- **Empty-panel short-circuit.** When the SAP row count returns a clean `0` after a brief grace period, the row-wait loop exits immediately instead of polling for the full 20 seconds. Speeds up runs that include months with no declarations.

**v6 changes from v5:**
- **Adjustable filter-bar wait** — the scraper waits a few seconds after a panel opens to let SAP finish rendering the filter controls before applying filters. This was previously hardcoded to 5 seconds. A **"Wait: 5s"** button now sits at the top-right of the window. Click it to set any value between 1 and 120 seconds (e.g. type `10` or `10s`). Default stays 5s. Increase it on slower networks if you see filters being silently skipped.

---

## Requirements

- Windows 10 / 11
- Python 3.10 or newer — download from [python.org](https://www.python.org/downloads/)
  - During install, check **"Add Python to PATH"**
- Microsoft Edge (already installed on most Windows machines)

---

## How to Run

1. Double-click **`run.bat`**
2. It will automatically install the required packages (`playwright`, `openpyxl`) and launch the app.

---

## How to Use

### Step 1 — Open Browser & Login
Click **"1. Open Browser & Login"**. A Microsoft Edge window will open and navigate to the FTA portal.
Log in manually with your FTA credentials. Do not close that Edge window.

### Step 2 — Configure Settings

| Setting | What it does |
|---|---|
| **Date Range** | Select the From and To month/year. The scraper will process every month in that range. |
| **Declaration Types** | Tick the declaration forms you want to export. Use "Select All" / "Clear All" for bulk selection. |
| **Save Folder** | Choose where downloaded files will be saved. Defaults to your Downloads folder. |
| **Wait: 5s** (top-right button) | Seconds to wait for the filter bar to render after a panel opens. Default 5. Bump to 10 or higher if filters are being skipped on slow networks. |

### Step 3 — Start Scraping
Click **"2. Start Scraping"**. The tool will:
- Navigate each selected declaration panel
- Apply the date filter for each month in your range
- Download rows one by one into organised subfolders
- Combine all downloaded files into a single merged Excel file at the end

You can click **Stop** at any time — it will finish the current row cleanly before stopping.

---

## Output Structure

```
Downloads/
└── 2025-01-15_14-30/                  ← timestamped run folder
    ├── EX201_ML/
    │   └── march 2026/                ← named after the SEARCH month (Date of Submission)
    │       ├── 700000908210.xlsx
    │       └── index.json             ← per-folder TXN -> TaxPeriod / DateOfSubmission map
    │       └── ...
    └── ExciseTax_Combined.xlsx        ← all data merged
```

### Note on the combined report's Month column

The FTA portal filters by **Date of Submission**, so files end up in folders named after the search month. That folder name is *not* the same thing as the row's actual **Tax Period** — a declaration submitted on the last day of March can have a Tax Period of February.

`ExciseTax_Combined.xlsx` resolves this by carrying three date-related columns:

| Column            | Source                                    | Use it for                          |
|-------------------|-------------------------------------------|-------------------------------------|
| Month             | Tax Period (falls back to search-month)   | The authoritative period grouping   |
| TaxPeriod         | Raw value from SAP binding (`ExcisePrd`)  | Sanity-check / filter               |
| DateOfSubmission  | Raw value from SAP binding (`DateSub`)    | Cross-reference to FTA's filter     |

Cross-month deduplication is keyed on `(declaration_type, transaction_number, tax_period)`. Same TXN seen twice with the same Tax Period writes once. Same TXN with two different Tax Periods writes both.

---

## Troubleshooting

| Problem | Fix |
|---|---|
| "Python is not installed" | Reinstall Python and check "Add to PATH" |
| Browser opens but scraper can't connect | Make sure no other Edge window is using port 9222 (e.g. close VS Code browser tools) |
| Filters silently skip / "No data after filtering" on a slow connection | Click the **Wait: 5s** button (top-right) and raise it to 10s or 15s |
| "No data after filtering" warning on a fast connection | That month has no records on the portal — this is normal |
| App freezes / Start button stays greyed | Click Stop, close the app, and restart via `run.bat` |

---

*Report issues to Garv.*

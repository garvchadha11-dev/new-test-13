# FTA Panel Table Mapping

Audit performed 2026-05-12 via CDP probe on live portal.
Source: `findings.md` (raw probe output per panel).

## Universal SAP Binding Model

Every panel observed with non-zero rows shares the same SAP model:

- Model name: `DeclarationModel`
- Binding path: `/`
- Items source: `sap.ui.getCore().byId(<table-id-without--listUl>).getItems()[i].getBindingContext().getObject()`

### Key fields (binding context, per-row object)

| Field           | Purpose                                       | Notes                              |
|-----------------|-----------------------------------------------|------------------------------------|
| FormBundleNumber| Transaction Number (TXN)                       | Primary key, used as filename      |
| FormBundleType  | Declaration type code (e.g. `201X`)            |                                    |
| DateSub         | Date of Submission                             | Matches portal search-bar filter   |
| ExcisePrd       | Excise Tax Period                              | TARGET for the fix                 |
| TRN             | Taxpayer Registration Number                   |                                    |
| Taxpayer        | Taxpayer account number                        |                                    |
| ExciseTax       | Excise Tax (AED)                               |                                    |
| Status          | Status code (e.g. `IP017`)                     |                                    |
| StatusDesc      | Human status (e.g. `Draft`, `Approved`)        |                                    |
| RegType1        | Registered / Warehouse Keeper                  |                                    |

**Implication:** read TXN/Period/DOS directly from binding. No DOM scraping, no header regex, no per-panel column ID maps required for the index.

## Per-panel column headers (DOM list view)

Captured from rendered `<th>` cells. Empty panels = headers visible but no data rows.

### Panels with full TXN + DOS + Period column headers

| Panel             | View Prefix         | Table ID Suffix                          | Period Header        |
|-------------------|---------------------|------------------------------------------|----------------------|
| EX201_ML          | `__xmlview19--`     | `_201X_List_table-listUl`                | Excise Tax Period    |
| EX202B            | (empty - inferred)  | (empty - inferred)                       | Excise Tax Period    |
| EX203_ML          | (5 rows)            | List table                               | Excise Tax Period    |
| EX203D            | (empty)             |                                          | Excise Tax Period    |
| EX202A_Enter      | (5 rows)            |                                          | Excise Tax Period    |
| EX202A_Production | (empty)             |                                          | Excise Tax Period    |
| EX202A_Release    | (empty)             |                                          | Excise Tax Period    |
| EX202A_Consumption| (empty)             |                                          | Excise Tax Period    |
| EX202A_Transfer   | (empty)             |                                          | Excise Tax Period    |
| EX202A_Export     | (empty)             |                                          | Excise Tax Period    |
| EX202A_Import     | (empty)             |                                          | Excise Tax Period    |

### Panels with DOS header but no Period column

These omit the Period column in list view. Period is still available via binding context (`ExcisePrd`).

| Panel    | Notes                                       |
|----------|---------------------------------------------|
| EX203A   | 1 row observed - binding has ExcisePrd      |
| EX203F   | empty                                       |
| EX203C   | 5 rows - binding has ExcisePrd              |
| EX203G   | empty                                       |
| EX204    | empty                                       |

### Panels with Period but no DOS header

| Panel    | Notes                                       |
|----------|---------------------------------------------|
| EX203B   | empty - has Period header, no DOS column    |

### EX203H - outlier

Different table structure entirely:
- "Reference Number" column instead of "Transaction Number"
- No "Date of Submission" column
- No "Excise Tax Period" column
- 0 rows observed - binding model unknown

Behavior in fix: `js_extract_row_summary` falls through to empty `taxPeriod` and `dos` strings. Combined Excel will show blank for these two columns on EX203H rows. To fully support EX203H, await a session with at least one row of data.

## Column IDs (data-sap-ui-column) - EX201_ML reference

These live on `<td>` cells (not `<th>`). Captured from EX201_ML; pattern is consistent.

| Column                 | data-sap-ui-column                              |
|------------------------|-------------------------------------------------|
| Transaction Number     | `__xmlview19--201X_TRNNO_myDec_LIST`            |
| Date of Submission     | `__xmlview19--201X_DOS_myDec_LIST`              |
| Excise Tax (AED)       | `__xmlview19--201X_AED_myDec_LIST`              |
| Excise Tax Period      | `__xmlview19--201X_ETP_myDec_LIST`              |
| Status                 | `__xmlview19--201X_STATUS_myDec_LIST`           |
| Action                 | `__xmlview19--201X_ACTION_myDec_LIST`           |

View prefix `__xmlview19--` is session-dependent and must not be hardcoded.

## Decision applied in v6 fix

1. `js_extract_row_summary(idx)` reads `FormBundleNumber`, `ExcisePrd`, `DateSub` from SAP binding context.
2. DOM fallback: regex match on `<th>` text for "Tax Period" / "Date of Submission" using same row index. Handles outliers and any panel where binding shape diverges.
3. Per-panel-per-month `index.json` written alongside the downloaded XLSX files.
4. `_combine_files` reads each `index.json`, injects two new columns into the merged workbook: `TaxPeriod` and `DateOfSubmission`.

## Added in v8

5. Early-exit on confirmed-empty in `_download_rows` row-count poll: when SAP returns numeric `"0"` after a 2-second grace period, break out of the 20-second poll loop immediately. Saves ~18 seconds per empty month-panel pair.
6. Cross-month deduplication in `_combine_files`: same TXN downloaded under multiple month folders for the same declaration is written to the combined Excel only once. `_dup`-suffixed files are also collapsed to their base TXN. Skipped count surfaced in the log.

## Added in v9

7. Smart year mode in `_scrape_main`. Every year touched by the user's date range gets a single `{year}` search per panel, plus exactly two edge buffers at the outer ends of the entire range: `December {first_year - 1}` and `January {last_year + 1}`. Internal year boundaries don't get separate buffers (adjacent year searches already cover them). Year mode is on whenever the checkbox is on, regardless of whether the range is partial; partial ranges intentionally overscope (downloading whole years) on the principle that more data is safer than missing rows. The TaxPeriod index resolves each row's correct month in the combined Excel, so overscope doesn't pollute the report.
8. Buffer-aware spot-check in `_download_rows`. The first-row period check now accepts a list of `acceptable_years` instead of a single search-term substring. For a Dec-prev-year buffer pass aimed at year Y, both `Y-1` and `Y` are acceptable - so a row submitted in December but with a January Tax Period isn't rejected as a filter mismatch.
9. Header-name alignment in `_combine_files`. Source XLSX layouts differ per declaration type (e.g. HS Code lands at different positions in EX201_ML vs EX203_ML). The combine step now accumulates every row as a header-keyed dict, builds the union of all source headers in first-seen order, then writes rows mapped by name to that union. Declarations missing a column write blanks instead of corrupting layout.

## Added in v11

10. `_combine_files` now emits **one sheet per declaration type** in `ExciseTax_Combined.xlsx`. The per-declaration union approach from v9 is preserved, but it's now scoped within a single declaration's sheet rather than across all declarations. Sheet names match the short declaration key (e.g. `EX201_ML`). No cross-declaration header drift is possible.
11. `js_extract_row_summary` widened. Known-key lookup table for Tax Period now covers `ExcisePrd`, `TaxPeriod`, `ETP`, `Period`, `ExciseTaxPeriod`, `TaxPeriodFrom`, `Prd`, `ExcisePeriod`; broad regex catches `_prd_` / `_period_` / `_etp_` patterns; DOM fallback scans `<th>` text and `data-sap-ui-column` attributes; failed extractions retry once after 300ms; final diagnostic (binding keys observed) is logged for any row whose TaxPeriod remains empty after all attempts.

## Known limitations of this audit

- 12 of 18 panels had zero rows at audit time. Binding-model uniformity is inferred for these from the 6 with data, not directly verified.
- EX203H schema entirely unknown - cannot map until a row exists.
- May 2026 specifically: many panels report 0 declarations. The scraper retries empty panels - separate bug noted, lower priority than period mapping.

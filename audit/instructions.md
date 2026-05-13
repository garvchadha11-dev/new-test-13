# FTA panel audit — table format per declaration

Goal: confirm every panel's column layout so the TXN → Tax Period index never misses.

## Rules
- No automation. No batch API calls. No Playwright sweeps. Only manual click-through + paste console snippet per panel. The FTA server should see normal user-style clicks, nothing more.
- One panel at a time. Wait for table to fully load before pasting probe.
- Stop immediately if the portal shows any rate-limit warning or anomaly.

## Setup
1. Chrome with CDP is already running (port 9222, profile `/tmp/fta-chrome-profile`).
2. Log in to FTA portal manually.
3. Open DevTools (Cmd+Opt+I) → Console tab.

## Per-panel routine
For each declaration in the list below:

1. Click the tile to open the panel.
2. Wait until the table is populated (rows visible, busy spinner gone).
3. Paste the contents of `probe.js` into Console → Enter.
4. Copy the JSON output → append to `findings.md` under a `## <DECL>` heading.
5. Click "Excise Tax" breadcrumb to go back. Next panel.

If a panel returns no rows, set the status filter to "All" first, then re-run probe.

## Panel order (18 total)
Do them in this order so shared-panel duplicates are obvious:

1. EX201 - Import Declaration (Mainland)
2. EX202B - Producer Declaration
3. EX203_ML - Deductible Excise (Mainland) — opens shared #/ExciseDeclarationList
4. EX203A - Local Purchase EX203A — same shared panel
5. EX203D - Stockpile — same shared panel
6. EX202A_Enter - Enter Goods into DZ — same shared panel
7. EX202A_Production - Production Within DZ — same shared panel
8. EX203F - TOO DZ Reg to Non-Reg — same shared panel
9. EX203H - Local Purchase (Mainland)
10. EX202A_Release - Release Goods from DZ (search field is misnamed `_Status_searchbar`)
11. EX202A_Consumption - Consumption Within DZ
12. EX202A_Transfer - Transfer to Another DZ
13. EX202A_Export - Transfer for Export From DZ
14. EX202A_Import - Import to DZ
15. EX203B - Lost and Damaged
16. EX203C - Transfer of Ownership within DZ
17. EX203G - TOO DZ Non-Reg to Reg
18. EX204 - Opening Stock

## What we're capturing per panel
The probe records:
- view prefix, table id, search/status control ids
- all column headers + their `data-sap-ui-column` attr
- first row's binding-context object keys + values
- whether a Tax Period column header exists, and its column id
- whether a Date of Submission column exists, and its column id
- first DOM row's cell values per column (sanity check)

## What we're deciding from this audit
- Does every panel expose Tax Period in either the header or the binding context? (If yes → indexing TXN→TaxPeriod is straightforward.)
- Does the binding object hold a structured Tax Period field (e.g. `ExciseTaxPeriod`, `TaxPeriodFrom`) that beats DOM scraping?
- Any panel where TXN isn't in column "Transaction Number"? (If yes → extend `js_extract_txn`'s header check.)

## After all 18 panels
Tell me, I'll write the indexer + combine-stage cross-reference.

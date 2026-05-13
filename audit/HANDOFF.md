# Handoff — FTA Excise Scraper, Tax Period fix

Read this first. Everything you need is in this folder + the repo at `/Users/garvc/new-test-7`.

## Who / What

User: Garv (garvchadha11-dev on GitHub). Mac. Working on internal tool for Andersen Consulting.

Repo: `/Users/garvc/new-test-7` — clone of `github.com/garvchadha11-dev/new-test-7` (just created from new-test-6). 3 files: README.md, excise_portal_scraper_v5.py (2225 lines), run.bat.

Tool: FTA Excise Portal Scraper — Tkinter GUI + Playwright over Edge CDP. Logs into UAE FTA Excise portal (SAP UI5 SPA), iterates 18 declaration panels × user-selected month range, downloads per-row reports, merges to one Excel.

Designed for Windows. The user runs it on Windows clients. Don't break Windows paths.

## The bug

The FTA portal's month search bar filters by **Date of Submission**, not **Tax Period**. So when the user searches "March 2026", they get declarations submitted in March, regardless of which tax period those declarations cover.

User wants the final output to reflect **Tax Period** dates.

## Decided approach (confirmed by user)

1. While scraping each row, capture the **Tax Period** value alongside the Transaction Number.
2. Write a side-index file per (declaration × month): `{run}/{folder}/{month}/index.json` containing `[{txn, taxPeriod, dos}, ...]`.
3. In `_combine_files`, read each index, add a **TaxPeriod** column (and **DateOfSubmission**) to the merged Excel, matching by TXN from filename.
4. Optionally add a GUI toggle: "Filter combined by Tax Period (match selected month)" — when on, only include rows whose taxPeriod ∈ user's date range.

This doesn't fight the portal — it embraces what FTA gives (DOS-filtered downloads) and corrects the report after.

## Before coding — audit needed

Goal: confirm every panel exposes a Tax Period value somewhere (header column, binding context, or both). The existing code already has partial column maps in `JS_SPOT_CHECK_PERIOD` (8 Period column IDs, 10 DOS column IDs, header text fallback). Need to verify nothing is missing.

### Audit method (manual, not automated — server-safety)

- Chrome with CDP is already running on `localhost:9222` (profile `/tmp/fta-chrome-profile`).
- The user logs in manually.
- For each of the 18 panels (order in `instructions.md`), the user clicks the tile, opens DevTools console, pastes `probe.js`, copies output into `findings.md`.
- **No batch automation, no API sweeps, no Playwright row-by-row crawls. Manual only.**

### What the probe reports per panel
- view prefix, table id, search/status control ids
- all `<th>` headers + their `data-sap-ui-column` attribute
- first SAP binding-context object (all keys + values)
- whether a "Tax Period" / "Excise Tax Period" header exists, with its column id
- whether a "Date of Submission" header exists, with its column id
- first DOM row's cell text per column

### Decisions to make after audit
- Is Tax Period in binding context on every panel? (If yes, prefer binding — survives DOM changes.)
- Are there panels where TXN isn't under header literal "Transaction Number"? (Current `js_extract_txn` only matches that exact header.)
- Any panel where neither Period nor DOS appears? (If yes, that panel needs special handling.)

## Code orientation — what to edit

In `excise_portal_scraper_v5.py`:

- `js_extract_txn(idx)` at line ~781 — currently returns just the TXN string. **Replace with or add** `js_extract_row_summary(idx)` that returns JSON `{txn, taxPeriod, dos}`. Reuse `PERIOD_COLS` / `DOS_COLS` / `HEADER_PRIORITY` lookup from `JS_SPOT_CHECK_PERIOD` (line ~673).
- `_download_rows` at line ~1808 — after extracting txn (line ~1895), also capture taxPeriod + dos. Build a list of dicts. After the loop, dump to `{dest_folder}/index.json`.
- `_combine_files` at line ~2086 — for each xlsx, derive TXN from filename (`fn_clean`), look up taxPeriod + dos in the matching index.json, add two new columns ahead of the source data. Update the header row.
- GUI — optional checkbox below "Save Folder" or in a new "Combined Report Options" group. Default off. When on, filter rows in `_combine_files` by matching taxPeriod to the user's date range (use `_get_search_terms()` to get the same month list the user picked).

Keep all changes Windows-safe. Use `os.path.join`, `os.path.sep`. Don't introduce posix-only assumptions.

## Constraints

- **Server safety**: no scripted bulk navigation. The audit is manual. Once we implement the index, the scraper still drives one row at a time as it already does — that's existing behavior.
- **No automated retries-on-failure beyond what v5 already does** (it has a verify+retry pass, that's enough).
- **Don't add features the user didn't ask for** — stick to: capture Period per row, save index, cross-reference in combine, optional filter checkbox.
- **Don't refactor surrounding code** for cleanliness. Targeted edits only.
- **Don't add comments explaining what code does** unless the WHY is non-obvious.
- **Don't add docstrings or new docs files** beyond what's already here.
- **Branch / commit**: when ready, commit on `main` and `git push`. The remote is set: `https://github.com/garvchadha11-dev/new-test-7.git`. GitHub auth is via `~/bin/gh` (`gh auth status` shows logged in as garvchadha11-dev, token scopes: gist, read:org, repo, workflow — no delete_repo).

## Files in this folder

- `HANDOFF.md` — this file
- `instructions.md` — manual audit routine for the user
- `probe.js` — read-only DevTools snippet, paste in console per panel
- `findings.md` — empty per-panel buckets, user appends probe output
- `launch_chrome.sh` — re-launches Chrome with CDP on 9222 if killed

## Useful background docs (in backup folder)

The user keeps a backup at `/Users/garvc/Downloads/previous work git/new-test-5/` of the older dev workspace. Relevant files there:

- `panel_map.md` — per-panel control IDs as observed live (view prefixes change per session; do NOT hardcode them)
- `discovery_method.md` — the predicate used to identify the active panel (visible table + visible search + visible status combo sharing same view prefix)
- `search boxes` — raw HTML samples of every search/status control across panels (good for proving naming conventions are inconsistent)

## Quick reference — what already works in v5

- Discovery method: `JS_FIND_TABLE` finds active panel by predicate (line ~495)
- Filter via SAP API: `_pw_fill_search` (line ~1666), `_pw_type_status` (line ~1623)
- Approved → Warehouse Keeper fallback (the v4→v5 improvement)
- Spot-check first row's Period column matches search term (line ~1853) — proves the data is there per row
- Verify+retry pass for missing downloads (line ~1994)

## Suggested order of work for the next session

1. Read `excise_portal_scraper_v5.py` end-to-end (or at least the JS blocks + `_download_rows` + `_combine_files`).
2. Wait for `findings.md` to be filled in by the user. Do not start coding the index before audit is done.
3. Build `js_extract_row_summary` reusing existing column lookups.
4. Wire index.json write in `_download_rows`.
5. Wire cross-reference in `_combine_files`.
6. Add the optional filter checkbox.
7. Commit + push.

## What NOT to do

- Don't try to "fix" the portal's search-by-DOS behavior at the SAP filter level. User considered this and chose the index/cross-reference approach because it's robust to portal quirks.
- Don't bulk-call FTA endpoints or scrape via API. Stay on the rendered DOM, one row at a time as the existing code does.
- Don't add a CLI / headless mode / config file / refactor to make it "testable." Out of scope.
- Don't change v5's existing filter/Approved/Warehouse fallback — that part works.
- Don't delete files the user didn't ask to delete. The user backed up the previous repos at `/Users/garvc/Downloads/previous work git/` before deleting; that decision is theirs.

Good luck.

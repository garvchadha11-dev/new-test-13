# Maintainer notes — v12

For anyone picking this up. Read once before touching the scraper.

## What v12 is

v11 with four minimal changes (no flow refactor):

| Change | Spot in `excise_portal_scraper_v5.py` |
|---|---|
| Set pager `_perpage` ComboBox to `1000` before counting rows | `JS_SET_PERPAGE_1000` (~line 610); called in `_download_rows` |
| Read true total from `_rowCount` span (`"of N records per page"`) | `JS_GET_TOTAL_FROM_ROWCOUNT` (~line 640); fallback for binding lying when perpage was 5 |
| Fix `JS_CLICK_NEXT` selector to match lowercase `_table_next` (was capital-T only — missed ~13/18 panels) | `JS_CLICK_NEXT` (~line 701) |
| Page-turn sleep 0.5s → 5s + `_wait_not_busy` gate after `_next.firePress()` | `_download_rows` pagination loop + retry loop |
| Spot-check now reads **Date of Submission** column first, Tax Period as fallback (portal filters on DOS, not Tax Period — old order false-alarmed on late submissions + year-mode buffer spillovers) | `JS_SPOT_CHECK_PERIOD` (~line 674) |

Everything else (smart year mode, Approved + warehouse-keeper fallback, per-row download, tax-period index, combine-stage cross-reference) is verbatim from v11.

## Files in `/Users/garvc/Desktop/claude test/` worth keeping

This folder is the audit workspace. Future maintenance work should preserve:

| File | Why keep |
|---|---|
| `findings.md` | Per-panel snapshot of column layouts, view prefixes, binding keys, header text. Ground truth for the binding model — every panel is here even when empty in the user's account. View prefixes drift between sessions, so use this for the **structure**, not the IDs. |
| `pagination_findings.md` | Pager structure (`_next/_previous/_pageno/_Go/_perpage/_rowCount`), per-page combobox options (5/10/20/50/100/500/1000), live 18-panel sweep results + which panels have the pager vs which don't. Reproduces the basis for v12's row-count + pagination changes. |
| `probe.js` | Read-only DevTools snippet. Captures panel format (prefix, table id, headers, binding context, first row) when pasted into Chrome console on a panel. No automation, no API calls — server-safe. |
| `paginate_probe.js` | Same but for pager mechanics (growing config, GO button + neighbours, `_rowCount` text, page input). Used to verify a panel exposes the standard SAP pager controls. |
| `launch_chrome.sh` | Launches Chrome with CDP on `:9222` and persistent profile `/tmp/fta-chrome-profile`. User logs in once; the profile carries the session across runs. Required by `fta_audit.py`. |
| `fta_audit.py` | Automates probe-paste across panels. Clicks one panel via the scraper's own `js_click_panel`, waits, pastes `probe.js`, appends JSON to `findings.md`, breadcrumbs back. Manual one-panel-at-a-time mode, not bulk. |

**Do not delete `findings.md`.** Re-running the audit is expensive (manual click + paste per panel) and the original was captured on a live account with declarations in 6 panels. Treat it as a reference doc.

## Re-confirming the audit

If panel structure ever seems off:

1. `./launch_chrome.sh` — Chrome with CDP, user logs into FTA.
2. Open DevTools console on a panel, paste `probe.js`, copy the JSON.
3. Diff against the corresponding section in `findings.md`.
4. Headers + binding keys should be stable across sessions. **View prefixes (`__xmlview19--`, etc.) drift** — that's expected. v12's prefix-discovery logic in `JS_FIND_TABLE` handles drift; the hardcoded `SEARCH_IDS` / `COMBO_IDS` maps in `js_search` and `JS_SET_STATUS_APPROVED` are fallback-only.

## Smart year mode + pagination interplay

User toggles **"Smart year mode"** checkbox in GUI (default ON). Implementation: `_build_effective_terms` (line ~1494). Logic recap:

- Each year in the user's date range → one search query `"YYYY"` filed into `{year}/` folder.
- One leading **December YYYY-1** buffer → filed into earliest-year folder. `acceptable_years=[YYYY-1, earliest]`.
- One trailing **January YYYY+1** buffer → filed into latest-year folder. `acceptable_years=[latest, YYYY+1]`.

Why buffers: FTA filters on Date of Submission. A row with Tax Period Dec 2024 might have DOS Jan 2025 → wouldn't show up under year `"2024"` search → buffer catches it.

Pagination runs **inside** each year search. EX201 with `"2025"` returned 2628 rows in the audit → 3 pages × 1000 perpage. Outer loop iterates effective_terms, inner loop iterates rows with `_next.firePress()` on page exhaustion.

## Tuning page-turn timing

Page-turn sleep is `self._sleep(5)` (line ~2219, ~2376). The `_wait_not_busy(page)` call right after blocks until SAP's busy indicator clears, so the 5s is mostly margin for the click→busy-flag transition. If pages on a slow network race the binding refresh, bump the sleep — don't remove `_wait_not_busy`.

The `_perpage` set wait stays at 20s because the initial 1000-row paint is heavier than a same-table page-turn.

## v69 — fast-feedback test variant

[github.com/garvchadha11-dev/new-test-69](https://github.com/garvchadha11-dev/new-test-69) is v12 with `_perpage=5` and `5s` waits everywhere, so pagination fires on every panel regardless of true row count. Use this when changing pagination logic — you don't have to wait for a 13,000-row download to know if `_next` works. Flip back to v12 once happy.

## Known v11 silent bugs that v12 fixes

1. **5-row cap on pager panels.** Default perpage=5, `binding.getLength()` returns 5, `loop_limit=5`. v11 stops after row 5 even when portal holds 13,000+. No warning — looks like a complete download.
2. **`_table_next` case mismatch.** CSS attribute selectors are case-sensitive; `[id*='_Table_next']` (capital T) missed lowercase `_table_next` panels (EX201, EX202A_Enter, EX203_ML, EX203C). Combined with bug 1, this was harmless. Combined with the perpage fix alone, it would re-introduce the cap.
3. **Spot-check on Tax Period.** False-flag on late-submitted declarations and year-mode buffer rows.

## Out of scope

- Don't add a CLI/headless mode/config file — user navigates GUI by muscle memory.
- Don't refactor the filter/Approved/Warehouse fallback — works as-is.
- Don't rename `excise_portal_scraper_v5.py` — Windows shortcuts on client machines point to that filename.
- Don't bulk-call OData endpoints. Scraper drives the rendered DOM one row at a time. Mirror that pattern in any future change.

## Where to extend

| Feature | Spot |
|---|---|
| New panel format | Add panel_id + label to `PANEL_MAP` + `DECL_LABELS` (line 63). Append section to `findings.md` after probing. |
| New search filter | Extend `js_search` `SEARCH_IDS` map for hardcoded fast path; the pattern-based fallbacks already cover most cases. |
| New status filter option | Extend `JS_SET_STATUS_APPROVED` to look up your status name; mirror in `_pw_type_status` fallback path. |
| Different perpage target | Edit `JS_SET_PERPAGE_1000` `setSelectedKey` value; per-page combobox exposes 5/10/20/50/100/500/1000. |

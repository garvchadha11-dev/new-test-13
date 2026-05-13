"""
Excise Portal Scraper — Full PAD Flow Conversion
Fully automated: login → navigate panels → filter → download → combine.

Requirements:
    pip install playwright openpyxl
"""

import os
import sys
import time
import glob
import json
import shutil
import subprocess
import threading
import queue

try:
    import tkinter as tk
    from tkinter import ttk, filedialog, messagebox
except ImportError:
    print("ERROR: tkinter is not available. Reinstall Python and check 'tcl/tk' option.")
    input("Press Enter to close...")
    sys.exit(1)

try:
    from playwright.sync_api import sync_playwright, TimeoutError as PlaywrightTimeoutError
except ImportError:
    tk.messagebox.showerror("Missing Package", "playwright is not installed.\n\nRun this in Command Prompt:\n  pip install playwright") if 'tk' in dir() else None
    print("\nERROR: playwright is not installed.")
    print("Fix: open Command Prompt and run:")
    print("  pip install playwright")
    input("\nPress Enter to close...")
    sys.exit(1)

try:
    from openpyxl import Workbook, load_workbook
    # Patch openpyxl's _convert to tolerate unconvertible style IDs in SAP-exported xlsx files
    try:
        import openpyxl.descriptors.base as _oxdb
        _orig_convert = _oxdb._convert
        def _tolerant_convert(expected_type, value):
            try:
                return _orig_convert(expected_type, value)
            except TypeError:
                if expected_type is int:
                    try:
                        return int(float(str(value)))
                    except (ValueError, TypeError):
                        return 0
                raise
        _oxdb._convert = _tolerant_convert
    except Exception:
        pass
except ImportError:
    print("\nERROR: openpyxl is not installed.")
    print("Fix: open Command Prompt and run:")
    print("  pip install openpyxl")
    input("\nPress Enter to close...")
    sys.exit(1)

# ── PANEL MAP (key → panel_id, export_label, folder_name) ────────────────────
PANEL_MAP = {
    "EX201_ML":           ("2-0",  "Import Declaration Report",                             "EX201_ML"),
    "EX202A_Release":     ("3-0",  "Release Goods from DZ Report",                          "EX202A_Release_Goods_From_DZ"),
    "EX202A_Consumption": ("3-1",  "Consumption of Goods Within DZ Report",                 "EX202A_Consumption_Within_DZ"),
    "EX202A_Enter":       ("3-2",  "Enter Goods into DZ Report",                            "EX202A_Enter_Goods_Into_DZ"),
    "EX202A_Transfer":    ("3-3",  "Transfer Goods to Another DZ Report",                   "EX202A_Transfer_To_Another_DZ"),
    "EX202A_Export":      ("3-4",  "Transfer Goods for Export From DZ Report",               "EX202A_Transfer_For_Export_From_DZ"),
    "EX202A_Import":      ("3-5",  "Import to DZ No Customs Check Report",                  "EX202A_Import_To_DZ"),
    "EX202A_Production":  ("3-6",  "Production Within DZ Report",                           "EX202A_Production_Within_DZ"),
    "EX202B":             ("2-1",  "Producer Declaration Report",                           "EX202B"),
    "EX203_ML":           ("2-2",  "Deductible Excise Tax Form Report",                     "EX203_ML"),
    "EX203A":             ("2-3",  "Local Purchase Form EX203A Report",                     "EX203A"),
    "EX203B":             ("3-7",  "Lost and Damaged Declaration Report",                   "EX203B"),
    "EX203C":             ("3-8",  "Transfer of Ownership within DZ Report",                "EX203C"),
    "EX203D":             ("2-4",  "Stockpile Declaration Report",                          "EX203D"),
    "EX203F":             ("3-9",  "TOO DZ Reg Seller to Non-Reg Purchaser Report",         "EX203F"),
    "EX203G":             ("3-11", "TOO DZ Non-Reg Seller to Reg Purchaser Report",         "EX203G"),
    "EX203H":             ("2-5",  "Local Purchase Form EX203H Report",                     "EX203H"),
    "EX204":              ("3-10", "Opening Stock Declaration Report",                      "EX204"),
}

DECL_LABELS = {
    "EX201_ML":           "EX201 - Import Declaration (Mainland)",
    "EX202A_Release":     "EX202A - Release Goods from DZ",
    "EX202A_Consumption": "EX202A - Consumption of Goods Within DZ",
    "EX202A_Enter":       "EX202A - Enter Goods into DZ",
    "EX202A_Transfer":    "EX202A - Transfer Goods to Another DZ",
    "EX202A_Export":      "EX202A - Transfer Goods for Export From DZ",
    "EX202A_Import":      "EX202A - Import to DZ",
    "EX202A_Production":  "EX202A - Production Within DZ",
    "EX202B":             "EX202B - Producer Declaration",
    "EX203_ML":           "EX203 - Deductible Excise Tax (Mainland)",
    "EX203A":             "EX203A - Local Purchase Form",
    "EX203B":             "EX203B - Lost and Damaged",
    "EX203C":             "EX203C - Transfer of Ownership DZ",
    "EX203D":             "EX203D - Stockpile Declaration",
    "EX203F":             "EX203F - TOO DZ Reg to Non-Reg",
    "EX203G":             "EX203G - TOO DZ Non-Reg to Reg",
    "EX203H":             "EX203H - Local Purchase (Mainland)",
    "EX204":              "EX204 - Opening Stock",
}


YEAR_OPTIONS = ["2017", "2018", "2019", "2020", "2021", "2022", "2023", "2024", "2025", "2026", "2027"]

# ── COLORS / THEME (Andersen Consulting dark red + white) ─────────────────────
BG           = "#8B1A2B"
BG_CARD      = "#7A1525"
BG_INPUT     = "#6B1220"
FG           = "#FFFFFF"
FG_DIM       = "#E8C4C9"
ACCENT       = "#FFFFFF"
ACCENT_HOVER = "#F0D0D5"
SUCCESS      = "#7FD17F"
WARNING      = "#FFD580"
ERROR        = "#FF9999"
BORDER       = "#A03040"

# ══════════════════════════════════════════════════════════════════════════════
# JAVASCRIPT — Panel Navigation
# ══════════════════════════════════════════════════════════════════════════════

def js_click_panel(panel_id):
    return f"""
    () => {{
        var bdi = document.querySelector('[id*="panelScrollcontainer-{panel_id}-BDI-content"]');
        if (!bdi) return 'not found';
        var btnId = bdi.closest('[data-sap-ui]').id;
        var sapBtn = sap.ui.getCore().byId(btnId);
        if (sapBtn && sapBtn.firePress) {{
            sapBtn.firePress();
            return 'pressed: ' + btnId;
        }}
        return 'no sap button';
    }}
    """

JS_WAIT_FOR_TABLE = """
() => {
    var b = document.querySelector('.sapUiLocalBusyIndicatorAnimation');
    if (b && b.getBoundingClientRect().width > 0) return 'not found';
    var tables = document.querySelectorAll("table[id*='_Table-listUl'], table[id*='_List_table-listUl'], table[id*='-listUl']");
    for (var t = 0; t < tables.length; t++) {
        var r = tables[t].getBoundingClientRect();
        if (r.width > 0 && r.height > 0 && tables[t].id) return 'found';
    }
    var allTables = document.querySelectorAll('table');
    for (var t = 0; t < allTables.length; t++) {
        var r = allTables[t].getBoundingClientRect();
        if (r.width > 0 && r.height > 0 && allTables[t].querySelector('th.sapMListTblHeaderCell')) return 'found';
    }
    return 'not found';
}
"""

JS_NAVIGATE_BACK = """
() => {
    window.focus();
    var link = Array.from(document.querySelectorAll('a.sapMLnk')).find(function(el) {
        return el.textContent.trim() === 'Excise Tax';
    });
    if (link) {
        link.click();
        return 'CLICKED';
    }
    return 'NOT_FOUND';
}
"""

# ══════════════════════════════════════════════════════════════════════════════
# JAVASCRIPT — ApplyFilters
# ══════════════════════════════════════════════════════════════════════════════

def js_search(search_term):
    return f"""
    () => {{
        var tableId = String(window.__PAD_TABLE_ID || '');
        var viewPrefix = '';
        if (tableId) {{
            var dash = tableId.indexOf('--');
            if (dash > -1) viewPrefix = tableId.substring(0, dash + 2);
        }}
        // Exact search input IDs keyed by viewPrefix, sourced from portal DOM.
        var SEARCH_IDS = {{
            '__xmlview19--': '__xmlview19--_201X_search_searchField-I',
            '__xmlview36--': '__xmlview36--202B_Search-I',
            '__xmlview41--': '__xmlview41--ExciseList_myDeclSearch_searchField-I',
            '__xmlview47--': '__xmlview47--_203H_List_table_searchField-I',
            '__xmlview25--': '__xmlview25--_202R_Status_searchbar-I',
            '__xmlview52--': '__xmlview52--202S_Search-I',
            '__xmlview68--': '__xmlview68--202W_Search-I',
            '__xmlview73--': '__xmlview73--_203B_Declaration_ListSearch_searchField-I',
            '__xmlview30--': '__xmlview30--_203C_myDecSearch_searchField-I',
            '__xmlview84--': '__xmlview84--203G_Search-I'
        }};
        var all = document.querySelectorAll('input[type="search"]');
        var el = null;
        // Pass 1: exact hardcoded lookup
        if (viewPrefix && SEARCH_IDS[viewPrefix]) {{
            var targetId = SEARCH_IDS[viewPrefix];
            for (var i = 0; i < all.length; i++) {{
                if (all[i].id === targetId && all[i].getBoundingClientRect().width > 0) {{
                    el = all[i]; break;
                }}
            }}
        }}
        // Pass 2: same-view _searchField-I
        if (!el) {{
            for (var i = 0; i < all.length; i++) {{
                var id = all[i].id;
                if (viewPrefix && id.indexOf(viewPrefix) === -1) continue;
                if (id.indexOf('_searchField-I') > -1 && all[i].getBoundingClientRect().width > 0) {{
                    el = all[i]; break;
                }}
            }}
        }}
        // Pass 3: same-view Search-I (excludes searchbar)
        if (!el) {{
            for (var i = 0; i < all.length; i++) {{
                var id = all[i].id;
                if (viewPrefix && id.indexOf(viewPrefix) === -1) continue;
                if (id.indexOf('Search-I') > -1 && id.indexOf('searchbar') === -1 && all[i].getBoundingClientRect().width > 0) {{
                    el = all[i]; break;
                }}
            }}
        }}
        // Pass 4: any visible input in same view
        if (!el) {{
            for (var i = 0; i < all.length; i++) {{
                var id = all[i].id;
                if (viewPrefix && id.indexOf(viewPrefix) === -1) continue;
                if (all[i].getBoundingClientRect().width > 0) {{ el = all[i]; break; }}
            }}
        }}
        // Pass 5: last resort — any visible search input
        if (!el) {{
            for (var i = 0; i < all.length; i++) {{
                if (all[i].getBoundingClientRect().width > 0) {{ el = all[i]; break; }}
            }}
        }}
        if (!el) return 'FAIL';
        var sapId = el.id.replace(/-I$/, '');
        var ctrl = sap.ui.getCore().byId(sapId);
        if (!ctrl) return 'FAIL';
        ctrl.setValue('{search_term}');
        ctrl.fireLiveChange({{newValue: '{search_term}'}});
        ctrl.fireSearch({{query: '{search_term}'}});
        return ctrl.getValue();
    }}
    """

def js_verify_search(search_term):
    return f"""
    () => {{
        var tableId = String(window.__PAD_TABLE_ID || '');
        var viewPrefix = '';
        if (tableId) {{
            var dash = tableId.indexOf('--');
            if (dash > -1) viewPrefix = tableId.substring(0, dash + 2);
        }}
        var all = document.querySelectorAll('input[type="search"]');
        for (var i = 0; i < all.length; i++) {{
            var id = all[i].id;
            if (viewPrefix && id.indexOf(viewPrefix) === -1) continue;
            if (all[i].getBoundingClientRect().width > 0) return all[i].value;
        }}
        for (var i = 0; i < all.length; i++) {{
            if (all[i].getBoundingClientRect().width > 0) return all[i].value;
        }}
        return 'EMPTY';
    }}
    """

# v13: select "All" in the Status combobox. Leaving the combo at its default
# value (empty/placeholder) is NOT the same as showing every status — the
# portal applies a hidden Awaiting-Approval-ish bias carried over from the
# dashboard tile that opened the panel, so rows in other statuses are
# silently excluded. Explicit "All" is what truly widens the result set.
JS_SET_STATUS_ALL = """
() => {
    var tableId = String(window.__PAD_TABLE_ID || '');
    var viewPrefix = '';
    if (tableId) { var d = tableId.indexOf('--'); if (d > -1) viewPrefix = tableId.substring(0, d + 2); }
    var arrows = document.querySelectorAll('span[id$="_combobox-arrow"]');
    var arrow = null;
    for (var i = 0; i < arrows.length; i++) {
        var id = arrows[i].id;
        if (viewPrefix && id.indexOf(viewPrefix) === -1) continue;
        if ((id.indexOf('Status_combobox') > -1 || id.indexOf('DecStatus_combobox') > -1 || id.indexOf('myDecStatus_combobox') > -1 || id.indexOf('myDeclStatus_combobox') > -1) && arrows[i].getBoundingClientRect().width > 0) {
            arrow = arrows[i]; break;
        }
    }
    if (!arrow) {
        for (var i = 0; i < arrows.length; i++) {
            var id = arrows[i].id;
            if (viewPrefix && id.indexOf(viewPrefix) === -1) continue;
            if (arrows[i].getBoundingClientRect().width > 0) { arrow = arrows[i]; break; }
        }
    }
    if (!arrow) return 'ARROW_NOT_FOUND';
    var comboId = arrow.id.replace('-arrow', '');
    var combo = sap.ui.getCore().byId(comboId);
    if (!combo) return 'COMBO_NOT_FOUND';
    var items = combo.getItems();
    var allItem = null;
    for (var j = 0; j < items.length; j++) {
        var txt = items[j] && items[j].getText && items[j].getText().trim();
        if (txt && txt.toLowerCase() === 'all') { allItem = items[j]; break; }
    }
    if (!allItem) return 'NO_ALL';
    combo.setSelectedKey(allItem.getKey());
    combo.setSelectedItem(allItem);
    combo.setValue(allItem.getText().trim());
    combo.fireSelectionChange({selectedItem: allItem});
    combo.fireChange({value: allItem.getText().trim()});
    return 'ALL_SET';
}
"""

JS_SET_STATUS_APPROVED = """
() => {
    var tableId = String(window.__PAD_TABLE_ID || '');
    var viewPrefix = '';
    if (tableId) { var d = tableId.indexOf('--'); if (d > -1) viewPrefix = tableId.substring(0, d + 2); }
    // Exact combobox arrow IDs keyed by viewPrefix, sourced from portal DOM.
    var COMBO_IDS = {
        '__xmlview19--': '__xmlview19--_201X_Status_combobox-arrow',
        '__xmlview36--': '__xmlview36--_202B_Status_combobox-arrow',
        '__xmlview41--': '__xmlview41--ExciseList_myDeclStatus_combobox-arrow',
        '__xmlview47--': '__xmlview47--_203H_List_table_combobox-arrow',
        '__xmlview25--': '__xmlview25--_202R_Status_combobox-arrow',
        '__xmlview52--': '__xmlview52--_202S_Status_combobox-arrow',
        '__xmlview68--': '__xmlview68--_202W_Status_combobox-arrow',
        '__xmlview73--': '__xmlview73--_203B_Declaration_ListStatus_combobox-arrow',
        '__xmlview30--': '__xmlview30--_203C_myDecStatus_combobox-arrow',
        '__xmlview84--': '__xmlview84--_203G_Status_combobox-arrow'
    };
    var arrows = document.querySelectorAll('span[id$="_combobox-arrow"]');
    var arrow = null;
    // Pass 1: exact lookup by getElementById — avoids iterating unrelated arrows
    if (viewPrefix && COMBO_IDS[viewPrefix]) {
        var el = document.getElementById(COMBO_IDS[viewPrefix]);
        if (el && el.getBoundingClientRect().width > 0) arrow = el;
    }
    // Pass 2: pattern-based (covers views not in lookup)
    if (!arrow) {
        for (var i = 0; i < arrows.length; i++) {
            var id = arrows[i].id;
            if (viewPrefix && id.indexOf(viewPrefix) === -1) continue;
            if ((id.indexOf('Status_combobox') > -1 || id.indexOf('DecStatus_combobox') > -1 || id.indexOf('myDecStatus_combobox') > -1 || id.indexOf('myDeclStatus_combobox') > -1) && arrows[i].getBoundingClientRect().width > 0) {
                arrow = arrows[i]; break;
            }
        }
    }
    // Pass 3: any visible combobox arrow in same view
    if (!arrow) {
        for (var i = 0; i < arrows.length; i++) {
            var id = arrows[i].id;
            if (viewPrefix && id.indexOf(viewPrefix) === -1) continue;
            if (arrows[i].getBoundingClientRect().width > 0) { arrow = arrows[i]; break; }
        }
    }
    if (!arrow) return 'ARROW_NOT_FOUND';
    var comboId = arrow.id.replace('-arrow', '');
    var combo = sap.ui.getCore().byId(comboId);
    if (!combo) return 'COMBO_NOT_FOUND';
    var items = combo.getItems();
    var approvedItem = null;
    for (var j = 0; j < items.length; j++) {
        if (items[j] && items[j].getText().trim() === 'Approved') {
            approvedItem = items[j];
            break;
        }
    }
    if (!approvedItem) return 'NO_APPROVED';
    combo.setSelectedKey(approvedItem.getKey());
    combo.setSelectedItem(approvedItem);
    combo.setValue(approvedItem.getText().trim());
    combo.fireSelectionChange({selectedItem: approvedItem});
    combo.fireChange({value: approvedItem.getText().trim()});
    return 'APPROVED_SET';
}
"""

JS_SET_STATUS_WAREHOUSE = """
() => {
    var tableId = String(window.__PAD_TABLE_ID || '');
    var viewPrefix = '';
    if (tableId) { var d = tableId.indexOf('--'); if (d > -1) viewPrefix = tableId.substring(0, d + 2); }
    var COMBO_IDS = {
        '__xmlview19--': '__xmlview19--_201X_Status_combobox-arrow',
        '__xmlview36--': '__xmlview36--_202B_Status_combobox-arrow',
        '__xmlview41--': '__xmlview41--ExciseList_myDeclStatus_combobox-arrow',
        '__xmlview47--': '__xmlview47--_203H_List_table_combobox-arrow',
        '__xmlview25--': '__xmlview25--_202R_Status_combobox-arrow',
        '__xmlview52--': '__xmlview52--_202S_Status_combobox-arrow',
        '__xmlview68--': '__xmlview68--_202W_Status_combobox-arrow',
        '__xmlview73--': '__xmlview73--_203B_Declaration_ListStatus_combobox-arrow',
        '__xmlview30--': '__xmlview30--_203C_myDecStatus_combobox-arrow',
        '__xmlview84--': '__xmlview84--_203G_Status_combobox-arrow'
    };
    var arrows = document.querySelectorAll('span[id$="_combobox-arrow"]');
    var arrow = null;
    // Pass 1: exact lookup by getElementById
    if (viewPrefix && COMBO_IDS[viewPrefix]) {
        var el = document.getElementById(COMBO_IDS[viewPrefix]);
        if (el && el.getBoundingClientRect().width > 0) arrow = el;
    }
    // Pass 2: pattern-based
    if (!arrow) {
        for (var i = 0; i < arrows.length; i++) {
            var id = arrows[i].id;
            if (viewPrefix && id.indexOf(viewPrefix) === -1) continue;
            if ((id.indexOf('Status_combobox') > -1 || id.indexOf('DecStatus_combobox') > -1 || id.indexOf('myDecStatus_combobox') > -1 || id.indexOf('myDeclStatus_combobox') > -1) && arrows[i].getBoundingClientRect().width > 0) {
                arrow = arrows[i]; break;
            }
        }
    }
    // Pass 3: any visible combobox arrow in same view
    if (!arrow) {
        for (var i = 0; i < arrows.length; i++) {
            var id = arrows[i].id;
            if (viewPrefix && id.indexOf(viewPrefix) === -1) continue;
            if (arrows[i].getBoundingClientRect().width > 0) { arrow = arrows[i]; break; }
        }
    }
    if (!arrow) return 'FAIL';
    var comboId = arrow.id.replace('-arrow', '');
    var combo = sap.ui.getCore().byId(comboId);
    if (!combo) return 'FAIL';
    var items = combo.getItems();
    var whItem = null;
    for (var j = 0; j < items.length; j++) {
        if (!items[j]) continue;
        var txt = items[j].getText().trim().toLowerCase();
        if (txt === 'approved by destination warehouse keeper' || txt === 'approved by warehouse keeper') {
            whItem = items[j];
            break;
        }
    }
    if (!whItem) return 'FAIL';
    combo.setSelectedKey(whItem.getKey());
    combo.setSelectedItem(whItem);
    combo.setValue(whItem.getText().trim());
    combo.fireSelectionChange({selectedItem: whItem});
    combo.fireChange({value: whItem.getText().trim()});
    return 'WAREHOUSE_SET';
}
"""

JS_SET_PAGE_1000 = """
() => {
    var tableId = String(window.__PAD_TABLE_ID || '');
    var viewPrefix = '';
    if (tableId) { var d = tableId.indexOf('--'); if (d > -1) viewPrefix = tableId.substring(0, d + 2); }
    var arrows = document.querySelectorAll('span[id*="perpage-arrow"][role="button"]');
    var arrow = null;
    for (var i = 0; i < arrows.length; i++) {
        if (viewPrefix && arrows[i].id.indexOf(viewPrefix) === -1) continue;
        if (arrows[i].getBoundingClientRect().width > 0) {
            arrow = arrows[i];
            break;
        }
    }
    if (!arrow) return 'FAIL';
    var comboId = arrow.id.replace('-arrow', '');
    var combo = sap.ui.getCore().byId(comboId);
    if (!combo) return 'FAIL';
    var items = combo.getItems();
    for (var j = 0; j < items.length; j++) {
        if (items[j].getText().trim() === '1000') {
            combo.setSelectedKey(items[j].getKey());
            combo.setSelectedItem(items[j]);
            combo.setValue('1000');
            combo.fireSelectionChange({selectedItem: items[j]});
            combo.fireChange({value: '1000'});
            return combo.getValue();
        }
    }
    return 'FAIL';
}
"""

JS_CLICK_GO = """
() => {
    // Most panels have NO visible Go button — fireSearch + fireChange already
    // refresh the table. For the few that do (EX201, EX203_ML, EX203C), fire
    // their button via SAP's firePress. Discovery already captured the id.
    var goId = window.__PAD_GO_BUTTON_ID;
    if (!goId) return 'NO_GO_BUTTON';
    var sapBtn = sap.ui.getCore().byId(goId);
    if (sapBtn && sapBtn.firePress) { sapBtn.firePress(); return 'SUCCESS'; }
    var domBtn = document.getElementById(goId);
    if (domBtn) { domBtn.click(); return 'CLICKED'; }
    return 'FAIL';
}
"""

JS_CHECK_NO_DATA = """
() => {
    // 1. Still loading — keep waiting
    var busy = document.querySelector('.sapUiLocalBusyIndicatorAnimation');
    if (busy && busy.getBoundingClientRect().width > 0) return 'NO_DATA';

    // 2. Check SAP binding for actual records
    var tableId = String(window.__PAD_TABLE_ID || '');
    if (tableId) {
        var sapTableId = tableId.replace('-listUl', '');
        var sapTable = sap.ui.getCore().byId(sapTableId);
        if (sapTable) {
            var binding = sapTable.getBinding('items');
            if (binding && typeof binding.getLength === 'function') {
                var len = binding.getLength();
                if (len > 0) return 'HAS_DATA';
            }
        }
    }

    // 3. Check for visible data rows in DOM (skip the nodata placeholder row)
    var rows = document.querySelectorAll('tr.sapMLIBActive, tr.sapMListTblRow');
    for (var r = 0; r < rows.length; r++) {
        var row = rows[r];
        // Skip the placeholder row that holds the "No records found" cell
        if (row.id && row.id.indexOf('nodata') > -1) continue;
        if (row.querySelector("td[id*='nodata-text']")) continue;
        var rr = row.getBoundingClientRect();
        if (rr.width > 0 && rr.height > 0) return 'HAS_DATA';
    }

    // No data rows found in the table — nothing to download
    return 'NO_RECORDS';
}
"""

# ══════════════════════════════════════════════════════════════════════════════
# JAVASCRIPT — Downloader
# ══════════════════════════════════════════════════════════════════════════════

JS_FIND_TABLE = """
() => {
    // Active-panel discovery — verified across all 18 declaration panels.
    // Predicate: a visible-on-viewport <table> whose view prefix also contains
    // a visible search input AND a visible status combobox is the active panel.
    // SAP keeps stale panels mounted but pushes them to negative x coordinates.
    var b = document.querySelector('.sapUiLocalBusyIndicatorAnimation');
    if (b && b.getBoundingClientRect().width > 0) return 'TABLE_NOT_FOUND';

    function onScreen(el) {
        if (!el) return false;
        var r = el.getBoundingClientRect();
        if (r.width <= 0 || r.height <= 0) return false;
        if (r.right < 0 || r.left > window.innerWidth) return false;
        return true;
    }

    var allTables = Array.from(document.querySelectorAll('table[id*="-listUl"]')).filter(onScreen);
    for (var i = 0; i < allTables.length; i++) {
        var t = allTables[i];
        var dash = t.id.indexOf('--');
        if (dash < 0) continue;
        var prefix = t.id.substring(0, dash + 2);
        var search = Array.from(document.querySelectorAll('input[type="search"]'))
            .filter(function(el){ return el.id.indexOf(prefix) === 0 && onScreen(el); })[0];
        var statusInner = Array.from(document.querySelectorAll('input[id$="_combobox-inner"]'))
            .filter(function(el){ return el.id.indexOf(prefix) === 0 && onScreen(el); })[0];
        if (!search || !statusInner) continue;

        var goBtn = Array.from(document.querySelectorAll('button')).filter(function(btn) {
            if (btn.id.indexOf(prefix) !== 0) return false;
            var bdi = btn.querySelector('bdi');
            return bdi && bdi.textContent.trim() === 'Go' && onScreen(btn);
        })[0];

        window.__PAD_TABLE_ID = t.id;
        window.__PAD_PREFIX = prefix;
        window.__PAD_SEARCH_CONTROL_ID = search.id.replace(/-I$/, '');
        window.__PAD_STATUS_CONTROL_ID = statusInner.id.replace(/-inner$/, '');
        window.__PAD_GO_BUTTON_ID = goBtn ? goBtn.id : null;
        return t.id;
    }
    return 'TABLE_NOT_FOUND';
}
"""

JS_GET_ROW_COUNT = """
() => {
    var tableId = String(window.__PAD_TABLE_ID || "");
    if (!tableId) return "0";
    var sapTableId = tableId.replace("-listUl", "");
    var sapTable = sap.ui.getCore().byId(sapTableId);
    // Primary: SAP binding length — total count including un-rendered pages
    if (sapTable) {
        var binding = sapTable.getBinding('items');
        if (binding && typeof binding.getLength === 'function') {
            var len = binding.getLength();
            if (len > 0) return String(len);
        }
    }
    // Fallback 1: row-count toolbar span
    var rowCountSpan = document.getElementById(sapTableId + "_rowCount");
    if (rowCountSpan) {
        var text = String(rowCountSpan.innerText || rowCountSpan.textContent || "");
        var m = text.match(/of\\s+([\\d,]+)\\s+records?/i);
        if (!m) m = text.match(/([\\d,]+)/);
        if (m) return String(m[1]).replace(/,/g, "");
    }
    // Fallback 2: any toolbar span showing "X items" or "X records"
    var allSpans = document.querySelectorAll('span[class*="sapMTBShrinkItem"], span[class*="sapMText"]');
    for (var s = 0; s < allSpans.length; s++) {
        var t = (allSpans[s].innerText || allSpans[s].textContent || '').trim();
        var m2 = t.match(/^(\\d[\\d,]*)\\s*(items?|records?)/i);
        if (m2) return String(m2[1]).replace(/,/g, '');
    }
    // Fallback 3: count rendered SAP items
    if (sapTable && sapTable.getItems) {
        var n = sapTable.getItems().length;
        if (n > 0) return String(n);
    }
    // Fallback 4: count data rows directly in the DOM table (no height check — off-screen rows still count)
    var domTable = document.getElementById(tableId);
    if (domTable) {
        var dataRows = Array.from(domTable.querySelectorAll('tr')).filter(function(r) {
            return r.querySelector('td');
        });
        if (dataRows.length > 0) return 'DOM:' + String(dataRows.length);
    }
    // Fallback 5: count SAP row elements by CSS class — same method JS_CHECK_NO_DATA uses for HAS_DATA
    var sapRows = document.querySelectorAll('tr.sapMLIBActive, tr.sapMListTblRow');
    var visibleSapRows = 0;
    for (var i = 0; i < sapRows.length; i++) {
        var rr = sapRows[i].getBoundingClientRect();
        if (rr.width > 0 && rr.height > 0) visibleSapRows++;
    }
    if (visibleSapRows > 0) return 'DOM:' + String(visibleSapRows);
    return "0";
}
"""

JS_GET_PAGE_SIZE = """
() => {
    var table = document.getElementById(window.__PAD_TABLE_ID);
    if (!table) return "100";
    var sapTableId = table.id.replace("-listUl", "");
    var sapTable = sap.ui.getCore().byId(sapTableId);
    if (sapTable && sapTable.getItems) {
        return String(sapTable.getItems().length);
    }
    var rows = Array.from(table.querySelectorAll("tr")).filter(r => r.querySelector("td"));
    return String(rows.length);
}
"""

# v12: bump per-page to 1000 (max FTA ComboBox option). Returns "PERPAGE_1000"
# on success, "NO_PERPAGE" if panel has no pager (small datasets), or
# "NO_1000_OPTION" if the combobox exists but doesn't expose 1000.
JS_SET_PERPAGE_1000 = """
() => {
    var prefix = window.__PAD_PREFIX || '';
    var all = Array.from(document.querySelectorAll('[id$="_perpage"]'));
    var cb = null;
    for (var i = 0; i < all.length; i++) {
        if (prefix && all[i].id.indexOf(prefix) !== 0) continue;
        var rect = all[i].getBoundingClientRect();
        if (rect.width > 0 && rect.height > 0) {
            var c = sap.ui.getCore().byId(all[i].id);
            if (c) { cb = c; break; }
        }
    }
    if (!cb) return 'NO_PERPAGE';
    var items = (cb.getItems && cb.getItems()) || [];
    var has1000 = items.some(function(it){ return it.getKey && it.getKey() === '1000'; });
    if (!has1000) return 'NO_1000_OPTION';
    cb.setSelectedKey('1000');
    cb.setValue('1000');
    cb.fireChange({selectedItem: cb.getSelectedItem(), value: '1000'});
    return 'PERPAGE_1000';
}
"""

# v12: read the true total from the pager's _rowCount span ("of N records per
# page"). Falls back to "NO_ROW_COUNT" if the span isn't present on the panel
# (panels without a pager) so caller can defer to binding.getLength().
JS_GET_TOTAL_FROM_ROWCOUNT = """
() => {
    var prefix = window.__PAD_PREFIX || '';
    var spans = Array.from(document.querySelectorAll('[id$="_rowCount"]'));
    for (var i = 0; i < spans.length; i++) {
        if (prefix && spans[i].id.indexOf(prefix) !== 0) continue;
        var txt = (spans[i].innerText || spans[i].textContent || '');
        // Matches "of 13402 records", "of 13402 records", "of4records" (no spaces seen on EX202A_Import).
        var m = txt.match(/of\\s*([\\d,]+)/);
        if (m) return String(m[1]).replace(/,/g, '');
    }
    return 'NO_ROW_COUNT';
}
"""

JS_CLEAR_POPUPS = """
() => {
    // Close open SAP popups via their own API only — document.body.click() would
    // trigger SAP's filter-bar outside-click handler and reset the status combo.
    var openPopups = document.querySelectorAll("div[class*='sapMPopover'], div[class*='sapMDialog'], div[class*='sapUiPopup'], div[class*='sapMActionSheet']");
    for (var p = 0; p < openPopups.length; p++) {
        var rect = openPopups[p].getBoundingClientRect();
        if (rect.width > 0 && rect.height > 0) {
            var sapId = openPopups[p].id;
            if (sapId) {
                var ctrl = sap.ui.getCore().byId(sapId);
                if (ctrl && ctrl.close) ctrl.close();
            }
        }
    }
    return "CLEARED";
}
"""

JS_CLICK_EXPORT = """
() => {
    const LABEL = "Export to Excel";
    var allBdi = Array.from(document.querySelectorAll("bdi"));
    var textNode = null;
    for (var i = 0; i < allBdi.length; i++) {
        if (allBdi[i].textContent.trim() === LABEL) {
            var rect = allBdi[i].getBoundingClientRect();
            if (rect.width > 0 && rect.height > 0) {
                textNode = allBdi[i];
                break;
            }
        }
    }
    if (!textNode) return "TEXT_NOT_FOUND";
    var domButton = textNode.closest("button");
    if (!domButton || !domButton.id) return "BUTTON_NOT_FOUND";
    var btn = sap.ui.getCore().byId(domButton.id);
    if (btn && btn.firePress) {
        btn.firePress();
        return "EXPORT_TRIGGERED";
    }
    domButton.click();
    return "EXPORT_CLICKED";
}
"""

JS_CLICK_NEXT = """
() => {
    // Match both lowercase `_table_next` (most panels: EX201, EX202A_Enter,
    // EX203_ML, EX203C, ...) and uppercase `_Table_next` variants. Prefer SAP
    // firePress when the control id is in the scope, fall back to DOM click.
    var prefix = window.__PAD_PREFIX || '';
    var ids = [];
    var candidates = document.querySelectorAll("button[id$='_table_next'], button[id$='_Table_next']");
    for (var i = 0; i < candidates.length; i++) {
        if (prefix && candidates[i].id.indexOf(prefix) !== 0) continue;
        ids.push(candidates[i].id);
    }
    if (!ids.length) return "NEXT_NOT_FOUND";
    var sapBtn = sap.ui.getCore().byId(ids[0]);
    if (sapBtn && sapBtn.firePress) {
        if (!sapBtn.getEnabled()) return "NEXT_DISABLED";
        sapBtn.firePress();
        return "NEXT_CLICKED";
    }
    var domBtn = document.getElementById(ids[0]);
    if (domBtn) {
        if (domBtn.disabled || domBtn.classList.contains("sapMBtnDisabled")) return "NEXT_DISABLED";
        domBtn.click();
        return "NEXT_CLICKED";
    }
    return "NEXT_NOT_FOUND";
}
"""


JS_SPOT_CHECK_PERIOD = """
() => {
    var table = document.getElementById(window.__PAD_TABLE_ID);
    if (!table) return 'NO_TABLE';
    // Exact data-sap-ui-column values sourced directly from the portal DOM (hardcoded reference file).
    // v12: DOS (Date of Submission) columns are preferred because FTA filters on
    // DOS, not Tax Period. Checking the Tax Period column here false-alarms on
    // late-submitted declarations and on year-mode buffer-month spillovers.
    // Tax Period stays as a fallback for tables like 203H that have no DOS column.
    var PERIOD_COLS = [
        '__xmlview36--202B_EDOI_myDec_LIST',
        '__xmlview41--ExciseList_myDecl_ETP',
        '__xmlview25--202R_ExciseTaxPeriod_LIST',
        '__xmlview57--202U_ETP_myDec_LIST',
        '__column519',
        '__column609',
        '__column657',
        '__column703'
    ];
    var DOS_COLS = [
        '__xmlview36--202B_DOS_myDec_LIST',
        '__xmlview41--ExciseList_myDecl_DOS',
        '__xmlview25--202R_DateOfSubmission_LIST',
        '__xmlview57--202U_DOS_myDec_LIST',
        '__xmlview30--203C_DateOfSubmission_LIST_D',
        '__column516',
        '__column606',
        '__column654',
        '__column758',
        '__column805'
    ];
    var rows = Array.from(table.querySelectorAll('tr')).filter(function(r) {
        return r.querySelector('td');
    });
    if (!rows.length) return 'NO_ROWS';
    var cells = rows[0].querySelectorAll('td');
    var colSets = [DOS_COLS, PERIOD_COLS];
    for (var s = 0; s < colSets.length; s++) {
        for (var i = 0; i < cells.length; i++) {
            var col = cells[i].getAttribute('data-sap-ui-column') || '';
            for (var k = 0; k < colSets[s].length; k++) {
                if (col === colSets[s][k]) {
                    var span = cells[i].querySelector('span');
                    var val = span
                        ? (span.innerText || span.textContent || '').trim()
                        : (cells[i].innerText || cells[i].textContent || '').trim();
                    if (val) return val;
                }
            }
        }
    }
    // Fallback: scan <th> header text for tables with generic __column IDs
    // Covers 202S, 202V, 202W, 203B (Excise Tax Period) and 204X, 203G (Date of Submission)
    var HEADER_PRIORITY = ['Date of Submission', 'Excise Tax Period'];
    var headerRow = table.querySelector('tr.sapMListTblHeader');
    if (headerRow) {
        var allThs = Array.from(headerRow.querySelectorAll('th'));
        for (var p = 0; p < HEADER_PRIORITY.length; p++) {
            for (var h = 0; h < allThs.length; h++) {
                var hText = (allThs[h].innerText || allThs[h].textContent || '').trim();
                if (hText === HEADER_PRIORITY[p]) {
                    if (h < cells.length) {
                        var span2 = cells[h].querySelector('span');
                        var val2 = span2
                            ? (span2.innerText || span2.textContent || '').trim()
                            : (cells[h].innerText || cells[h].textContent || '').trim();
                        if (val2) return val2;
                    }
                }
            }
        }
    }
    return 'NO_DATE_COL';
}
"""


def js_scroll_to_row(idx):
    return f"""
    () => {{
        var rowIndex = {idx};
        var table = document.getElementById(window.__PAD_TABLE_ID);
        if (!table) return "TABLE_NOT_FOUND";
        var sapTableId = table.id.replace("-listUl", "");
        var sapTable = sap.ui.getCore().byId(sapTableId);
        if (sapTable && sapTable.getItems) {{
            var items = sapTable.getItems();
            if (rowIndex < items.length) {{
                var domRef = items[rowIndex].getDomRef();
                if (domRef) {{
                    domRef.scrollIntoView({{behavior: "instant", block: "center"}});
                    return "SCROLLED_TO_ROW_" + rowIndex;
                }}
                if (sapTable.scrollToIndex) {{
                    sapTable.scrollToIndex(rowIndex);
                    return "SCROLLED_VIA_API_" + rowIndex;
                }}
            }}
            return "ROW_NOT_IN_ITEMS";
        }}
        var rows = Array.from(table.querySelectorAll("tr")).filter(r => r.querySelector("td"));
        if (rowIndex < rows.length) {{
            rows[rowIndex].scrollIntoView({{behavior: "instant", block: "center"}});
            return "SCROLLED_DOM_" + rowIndex;
        }}
        return "ROW_NOT_FOUND";
    }}
    """


def js_extract_txn(idx):
    return f"""
    () => {{
        var rowIndex = {idx};
        var table = document.getElementById(window.__PAD_TABLE_ID);
        if (!table) return "TABLE_NOT_FOUND";
        var tRect = table.getBoundingClientRect();
        if (tRect.width === 0 || tRect.height === 0) return "TABLE_NOT_VISIBLE";
        var headers = table.querySelectorAll("th");
        var columnIndex = -1;
        for (var i = 0; i < headers.length; i++) {{
            if (headers[i].innerText.trim() === "Transaction Number") {{
                columnIndex = i;
                break;
            }}
        }}
        if (columnIndex === -1) return "COLUMN_NOT_FOUND";
        var sapTableId = table.id.replace("-listUl", "");
        var sapTable = sap.ui.getCore().byId(sapTableId);
        if (sapTable && sapTable.getItems) {{
            var items = sapTable.getItems();
            if (rowIndex < items.length) {{
                var ctx = items[rowIndex].getBindingContext();
                if (ctx) {{
                    var obj = ctx.getObject();
                    for (var key in obj) {{
                        if (key.toLowerCase().indexOf("transaction") >= 0 || key.toLowerCase().indexOf("txn") >= 0) {{
                            return String(obj[key]);
                        }}
                    }}
                }}
            }}
        }}
        var rows = Array.from(table.querySelectorAll("tr")).filter(r => r.querySelector("td"));
        if (rowIndex >= rows.length) return "END";
        var cells = rows[rowIndex].querySelectorAll("td");
        if (columnIndex >= cells.length) return "EMPTY";
        return cells[columnIndex].innerText.trim();
    }}
    """


def js_extract_row_summary(idx):
    return f"""
    () => {{
        var rowIndex = {idx};
        var out = {{txn: "", taxPeriod: "", dos: "", status: "", statusCode: "", diag: ""}};

        function isEmpty(v) {{
            if (v === null || v === undefined) return true;
            var s = String(v).trim();
            return s === "" || s === "-";
        }}
        function takeVal(v) {{ return String(v).trim(); }}

        var table = document.getElementById(window.__PAD_TABLE_ID);
        if (!table) {{ out.diag = "NO_TABLE"; return JSON.stringify(out); }}

        var sapTableId = table.id.replace("-listUl", "");
        var sapTable = sap.ui.getCore().byId(sapTableId);

        // ─── PASS 1: SAP binding context ───
        var bindingKeys = [];
        if (sapTable && sapTable.getItems) {{
            var items = sapTable.getItems();
            if (rowIndex < items.length) {{
                var ctx = items[rowIndex].getBindingContext();
                if (ctx) {{
                    var obj = ctx.getObject() || {{}};
                    bindingKeys = Object.keys(obj);

                    // TXN: known keys, then broad match
                    var TXN_KEYS = ["FormBundleNumber"];
                    for (var i = 0; i < TXN_KEYS.length && !out.txn; i++) {{
                        if (!isEmpty(obj[TXN_KEYS[i]])) out.txn = takeVal(obj[TXN_KEYS[i]]);
                    }}
                    if (!out.txn) {{
                        for (var ki = 0; ki < bindingKeys.length; ki++) {{
                            var k = bindingKeys[ki];
                            var lk = k.toLowerCase();
                            if (isEmpty(obj[k])) continue;
                            if (lk.indexOf("formbundle") >= 0 || lk.indexOf("transaction") >= 0 ||
                                lk.indexOf("txn") >= 0 || lk.indexOf("docnumber") >= 0 ||
                                lk.indexOf("refno") >= 0 || lk.indexOf("referencenumber") >= 0 ||
                                lk.indexOf("trxnumber") >= 0) {{
                                out.txn = takeVal(obj[k]); break;
                            }}
                        }}
                    }}

                    // Tax Period: known keys, then broad match
                    var PERIOD_KEYS = ["ExcisePrd", "TaxPeriod", "ETP", "Period", "ExciseTaxPeriod",
                                       "TaxPeriodFrom", "Prd", "ExcisePeriod"];
                    for (var i = 0; i < PERIOD_KEYS.length && !out.taxPeriod; i++) {{
                        if (!isEmpty(obj[PERIOD_KEYS[i]])) out.taxPeriod = takeVal(obj[PERIOD_KEYS[i]]);
                    }}
                    if (!out.taxPeriod) {{
                        for (var ki = 0; ki < bindingKeys.length; ki++) {{
                            var k = bindingKeys[ki];
                            var lk = k.toLowerCase();
                            if (isEmpty(obj[k])) continue;
                            // Skip anything date-of-* to avoid grabbing DOS into Period
                            if (lk.indexOf("dateof") >= 0 || lk === "datesub" || lk === "dos") continue;
                            if (lk === "exciseprd" || lk === "taxperiod" || lk === "etp" ||
                                lk === "prd" || lk === "period" || lk === "excisetaxperiod" ||
                                lk.indexOf("excisetaxperiod") >= 0 || lk.indexOf("taxperiodfrom") >= 0 ||
                                lk.indexOf("exciseprd") >= 0 ||
                                /(^|_)prd($|_)/i.test(lk) || /(^|_)etp($|_)/i.test(lk) ||
                                /(^|_)period($|_)/i.test(lk)) {{
                                out.taxPeriod = takeVal(obj[k]); break;
                            }}
                        }}
                    }}

                    // Status — v13: capture human label + internal code so the
                    // combined Excel can carry the per-row status (replaces the
                    // dropped pre-filter step).
                    if (!isEmpty(obj["StatusDesc"])) out.status = takeVal(obj["StatusDesc"]);
                    if (!isEmpty(obj["Status"])) out.statusCode = takeVal(obj["Status"]);
                    if (!out.status) {{
                        for (var ki = 0; ki < bindingKeys.length; ki++) {{
                            var k = bindingKeys[ki];
                            var lk = k.toLowerCase();
                            if (isEmpty(obj[k])) continue;
                            if (lk === "statusdesc" || lk === "statustext" || lk.indexOf("status_desc") >= 0) {{
                                out.status = takeVal(obj[k]); break;
                            }}
                        }}
                    }}

                    // DOS
                    var DOS_KEYS = ["DateSub", "DOS", "DateOfSubmission", "SubmissionDate", "SubmitDate"];
                    for (var i = 0; i < DOS_KEYS.length && !out.dos; i++) {{
                        if (!isEmpty(obj[DOS_KEYS[i]])) out.dos = takeVal(obj[DOS_KEYS[i]]);
                    }}
                    if (!out.dos) {{
                        for (var ki = 0; ki < bindingKeys.length; ki++) {{
                            var k = bindingKeys[ki];
                            var lk = k.toLowerCase();
                            if (isEmpty(obj[k])) continue;
                            if (lk === "datesub" || lk === "dos" ||
                                lk.indexOf("dateofsubmission") >= 0 ||
                                lk.indexOf("submissiondate") >= 0 ||
                                lk.indexOf("submitdate") >= 0 || lk.indexOf("datesub") >= 0) {{
                                out.dos = takeVal(obj[k]); break;
                            }}
                        }}
                    }}
                }}
            }}
        }}

        // ─── PASS 2: DOM header text + cell value ───
        var rows = Array.from(table.querySelectorAll("tr")).filter(r => r.querySelector("td"));
        if (rowIndex < rows.length && (!out.taxPeriod || !out.dos)) {{
            var headerCells = Array.from(table.querySelectorAll("tr.sapMListTblHeader th, tr th"));
            var headers = headerCells.map(th => (th.innerText || th.textContent || "").trim());
            var periodCol = -1, dosCol = -1, statusCol = -1;
            for (var i = 0; i < headers.length; i++) {{
                var ht = headers[i].toLowerCase();
                if (periodCol < 0 && /excise tax period|tax period|^period$|^etp$/i.test(ht)) periodCol = i;
                if (dosCol < 0 && /date of submission|^dos$|submission date/i.test(ht)) dosCol = i;
                if (statusCol < 0 && /^status$/i.test(ht)) statusCol = i;
            }}
            var cells = rows[rowIndex].querySelectorAll("td");
            function cellText(c) {{
                if (!c) return "";
                var span = c.querySelector("span");
                var t = (span && (span.innerText || span.textContent)) || c.innerText || c.textContent || "";
                return t.trim();
            }}
            if (!out.taxPeriod && periodCol >= 0 && periodCol < cells.length) {{
                var v = cellText(cells[periodCol]);
                if (!isEmpty(v)) out.taxPeriod = v;
            }}
            if (!out.dos && dosCol >= 0 && dosCol < cells.length) {{
                var v = cellText(cells[dosCol]);
                if (!isEmpty(v)) out.dos = v;
            }}
            if (!out.status && statusCol >= 0 && statusCol < cells.length) {{
                var v = cellText(cells[statusCol]);
                if (!isEmpty(v)) out.status = v;
            }}

            // ─── PASS 3: column ID (data-sap-ui-column) pattern scan ───
            if (!out.taxPeriod || !out.dos) {{
                for (var i = 0; i < cells.length; i++) {{
                    var colAttr = (cells[i].getAttribute("data-sap-ui-column") || "").toLowerCase();
                    if (!colAttr) continue;
                    var v = cellText(cells[i]);
                    if (isEmpty(v)) continue;
                    if (!out.taxPeriod && /(_etp_|_exciseprd_|_taxperiod_|_excisetaxperiod_|_prd_|_period_)/i.test(colAttr)) {{
                        out.taxPeriod = v;
                    }}
                    if (!out.dos && /(_dos_|_datesub_|_dateofsubmission_|_submissiondate_)/i.test(colAttr)) {{
                        out.dos = v;
                    }}
                }}
            }}
        }}

        if (out.taxPeriod === "-") out.taxPeriod = "";
        if (out.dos === "-") out.dos = "";
        if (!out.taxPeriod || !out.dos) {{
            out.diag = "keys=[" + bindingKeys.slice(0, 30).join(",") + "]";
        }}
        return JSON.stringify(out);
    }}
    """


def js_click_more(idx):
    return f"""
    () => {{
        var rowIndex = {idx};
        var table = document.getElementById(window.__PAD_TABLE_ID);
        if (!table) return "TABLE_NOT_FOUND";
        var sapTableId = table.id.replace("-listUl", "");
        var sapTable = sap.ui.getCore().byId(sapTableId);
        if (sapTable && sapTable.getItems) {{
            var items = sapTable.getItems();
            if (rowIndex < items.length) {{
                var domRef = items[rowIndex].getDomRef();
                if (domRef) {{
                    var moreBtn = domRef.querySelector("span[title='More'], [title='More'], button[aria-label='More'], span[aria-label='More']");
                    if (moreBtn) {{
                        moreBtn.click();
                        return "clicked item " + rowIndex;
                    }}
                }}
            }}
        }}
        var rows = Array.from(table.querySelectorAll("tr")).filter(r => r.querySelector("td"));
        if (rowIndex >= rows.length) return "END";
        var row = rows[rowIndex];
        var moreBtn = row.querySelector("span[title='More'], [title='More'], button[aria-label='More'], span[aria-label='More']");
        if (!moreBtn) return "MORE_NOT_FOUND";
        moreBtn.click();
        return "clicked row " + rowIndex;
    }}
    """


# ── HELPERS ───────────────────────────────────────────────────────────────────

def _list_downloads(directory):
    """All completed (non-temp) files in the downloads folder."""
    all_files = glob.glob(os.path.join(directory, "*"))
    return [
        f for f in all_files
        if os.path.isfile(f)
        and not f.endswith(".crdownload")
        and not f.endswith(".tmp")
        and not f.endswith(".partial")
        and not os.path.basename(f).startswith("~$")
        and not os.path.basename(f).startswith(".")
    ]

def _wait_for_stable_file(filepath, stable_secs=1.0):
    """Wait until a file's size stops changing — means download is complete."""
    prev_size = -1
    stable_count = 0
    for _ in range(40):  # max 20s
        try:
            size = os.path.getsize(filepath)
        except OSError:
            time.sleep(0.5)
            continue
        if size > 0 and size == prev_size:
            stable_count += 1
            if stable_count >= 2:  # stable for 2 checks = ~1s
                return True
        else:
            stable_count = 0
        prev_size = size
        time.sleep(0.5)
    return False

def count_xlsx(directory):
    return len(_list_downloads(directory))

def get_latest_xlsx(directory):
    files = _list_downloads(directory)
    if not files:
        return None
    return max(files, key=os.path.getmtime)


# ══════════════════════════════════════════════════════════════════════════════
# GUI APP
# ══════════════════════════════════════════════════════════════════════════════

class ExciseScraperApp:
    def __init__(self):
        self.root = tk.Tk()
        self.root.title("FTA Excise Portal Scraper")
        self.root.configure(bg=BG)
        self.root.resizable(True, True)
        self.root.minsize(600, 700)
        self._center(740, 860)

        self.is_running = False
        self.stop_requested = False
        self.filter_wait_secs = 5
        self.year_mode_default = True
        self.pw_page = None
        self.pw_browser = None
        self.pw_instance = None
        self._chrome_proc = None

        # Single persistent thread for ALL Playwright calls
        self._pw_queue = queue.Queue()
        self._pw_thread = threading.Thread(target=self._pw_worker, daemon=True)
        self._pw_thread.start()

        self._build_ui()
        self.root.protocol("WM_DELETE_WINDOW", self._on_close)
        self.root.mainloop()

    def _pw_worker(self):
        """Single thread that executes all Playwright tasks from the queue."""
        while True:
            fn = self._pw_queue.get()
            if fn is None:
                break
            try:
                fn()
            except Exception as e:
                err = str(e)
                self.root.after(0, lambda err=err: self._log(f"Worker error: {err}", "error"))
                # Reset running state so the UI doesn't stay locked after a crash
                self.root.after(0, self._reset_after_crash)
            finally:
                self._pw_queue.task_done()

    def _reset_after_crash(self):
        """Restore UI to idle state after an unhandled worker exception."""
        self.is_running = False
        self.stop_requested = False
        self._stop_snail()
        self.start_btn.configure(state="normal" if self.pw_page else "disabled")
        self.stop_btn.configure(state="disabled", text="Stop")
        self.open_btn.configure(state="normal")
        self.status_var.set("Stopped — an error occurred, check the log")

    def _center(self, w, h):
        sw = self.root.winfo_screenwidth()
        sh = self.root.winfo_screenheight()
        self.root.geometry(f"{w}x{h}+{(sw - w) // 2}+{(sh - h) // 2}")

    def _build_ui(self):
        # ── Header ──
        header = tk.Frame(self.root, bg=BG, height=80)
        header.pack(fill="x")
        header.pack_propagate(False)
        header.grid_columnconfigure(0, weight=1)
        header.grid_columnconfigure(1, weight=0)

        title_col = tk.Frame(header, bg=BG)
        title_col.grid(row=0, column=0, sticky="nsew")
        tk.Label(title_col, text="FTA Excise Portal Scraper",
                 font=("Helvetica Neue", 22, "bold"), fg=ACCENT, bg=BG).pack(pady=(20, 2))
        tk.Label(title_col, text="Automated declaration export tool",
                 font=("Helvetica Neue", 11), fg=FG_DIM, bg=BG).pack()

        self.wait_btn = tk.Button(header, text="Wait: 5s", command=self._set_filter_wait,
                  font=("Helvetica Neue", 9, "bold"), fg="#000000",
                  activeforeground="#000000",
                  relief="raised", borderwidth=1, cursor="hand2",
                  padx=6, pady=2)
        self.wait_btn.grid(row=0, column=1, sticky="ne", padx=12, pady=12)

        tk.Frame(self.root, bg=BORDER, height=1).pack(fill="x", padx=30, pady=(10, 0))

        # ── Settings Card ──
        card = tk.Frame(self.root, bg=BG_CARD, highlightbackground=BORDER, highlightthickness=1)
        card.pack(fill="x", padx=30, pady=10)

        tk.Label(card, text="SETTINGS", font=("Helvetica Neue", 10, "bold"),
                 fg=FG_DIM, bg=BG_CARD).pack(anchor="w", padx=20, pady=(12, 6))

        # ── Date Mode ──
        dm_frame = tk.Frame(card, bg=BG_CARD)
        dm_frame.pack(fill="x", padx=20, pady=4)
        tk.Label(dm_frame, text="Date Range", font=("Helvetica Neue", 11),
                 fg=FG, bg=BG_CARD, width=14, anchor="w").pack(side="left")

        # ── Date Range Inputs ──
        MONTHS = ["January","February","March","April","May","June",
                  "July","August","September","October","November","December"]
        YEARS = ["2017","2018","2019","2020","2021","2022","2023","2024","2025","2026","2027"]
        self.range_frame = tk.Frame(card, bg=BG_CARD)
        self.range_frame.pack(fill="x", padx=20, pady=4)
        tk.Label(self.range_frame, text="From", font=("Helvetica Neue", 11),
                 fg=FG, bg=BG_CARD, width=14, anchor="w").pack(side="left")
        self.range_start_month = tk.StringVar(value="January")
        self.range_start_year  = tk.StringVar(value="2025")
        self.range_end_month   = tk.StringVar(value="December")
        self.range_end_year    = tk.StringVar(value="2025")
        for var, opts in [(self.range_start_month, MONTHS),(self.range_start_year, YEARS)]:
            om = tk.OptionMenu(self.range_frame, var, *opts)
            om.configure(bg=BG_INPUT, fg=FG, activebackground=BG_INPUT,
                         activeforeground=FG, highlightthickness=0, relief="flat",
                         font=("Helvetica Neue", 10))
            om.pack(side="left", padx=2)
        tk.Label(self.range_frame, text="To", font=("Helvetica Neue", 11),
                 fg=FG, bg=BG_CARD).pack(side="left", padx=(10,0))
        for var, opts in [(self.range_end_month, MONTHS),(self.range_end_year, YEARS)]:
            om = tk.OptionMenu(self.range_frame, var, *opts)
            om.configure(bg=BG_INPUT, fg=FG, activebackground=BG_INPUT,
                         activeforeground=FG, highlightthickness=0, relief="flat",
                         font=("Helvetica Neue", 10))
            om.pack(side="left", padx=2)
        tk.Button(self.range_frame, text="Last Month", command=self._set_last_month,
                  bg=BG_INPUT, fg=ACCENT, relief="flat", padx=8,
                  font=("Helvetica Neue", 10), cursor="hand2").pack(side="left", padx=(10, 0))

        # ── Date range validation error label ──
        self.date_error_label = tk.Label(card, text="", fg="#FF6B6B", bg=BG_CARD,
                                          font=("Helvetica Neue", 9, "italic"))
        # Attach validation traces
        for v in [self.range_start_month, self.range_start_year,
                  self.range_end_month, self.range_end_year]:
            v.trace_add("write", lambda *_: self.root.after(0, self._validate_date_range))

        # ── Year mode toggle ──
        ym_frame = tk.Frame(card, bg=BG_CARD)
        ym_frame.pack(fill="x", padx=20, pady=(2, 4))
        self.year_mode_var = tk.BooleanVar(value=self.year_mode_default)
        ym_cb = tk.Checkbutton(
            ym_frame,
            text="Smart year mode (one search per year + Dec/Jan edge buffers)",
            variable=self.year_mode_var,
            bg=BG_CARD, fg=FG, selectcolor=BG_INPUT,
            activebackground=BG_CARD, activeforeground=ACCENT,
            font=("Helvetica Neue", 10), anchor="w", highlightthickness=0, bd=0
        )
        ym_cb.pack(side="left")
        tk.Label(ym_frame,
                 text="(downloads full years; combined report still groups by Tax Period)",
                 font=("Helvetica Neue", 9, "italic"), fg=FG_DIM, bg=BG_CARD).pack(side="left", padx=(8, 0))

        # ── Declaration Types — checkbox list ──
        decl_header = tk.Frame(card, bg=BG_CARD)
        decl_header.pack(fill="x", padx=20, pady=(8, 2))
        tk.Label(decl_header, text="Declaration Types", font=("Helvetica Neue", 11),
                 fg=FG, bg=BG_CARD, anchor="w").pack(side="left")
        sel_frame = tk.Frame(decl_header, bg=BG_CARD)
        sel_frame.pack(side="right")
        tk.Button(sel_frame, text="Select All", command=self._select_all_decl,
                  bg=BG_INPUT, fg=ACCENT, relief="flat", padx=6,
                  font=("Helvetica Neue", 9), cursor="hand2").pack(side="left", padx=2)
        tk.Button(sel_frame, text="Clear All", command=self._clear_all_decl,
                  bg=BG_INPUT, fg=FG_DIM, relief="flat", padx=6,
                  font=("Helvetica Neue", 9), cursor="hand2").pack(side="left", padx=2)

        decl_container = tk.Frame(card, bg=BG_INPUT, highlightbackground=BORDER, highlightthickness=1)
        decl_container.pack(fill="x", padx=20, pady=(0, 6))
        decl_canvas = tk.Canvas(decl_container, bg=BG_INPUT, highlightthickness=0, height=130)
        decl_scrollbar = tk.Scrollbar(decl_container, orient="vertical", command=decl_canvas.yview)
        decl_inner = tk.Frame(decl_canvas, bg=BG_INPUT)
        decl_inner.bind("<Configure>", lambda e: decl_canvas.configure(scrollregion=decl_canvas.bbox("all")))
        decl_canvas.create_window((0, 0), window=decl_inner, anchor="nw")
        decl_canvas.configure(yscrollcommand=decl_scrollbar.set)
        decl_canvas.pack(side="left", fill="both", expand=True)
        decl_scrollbar.pack(side="right", fill="y")

        def _on_mousewheel(event):
            # macOS trackpad sends small deltas; Windows sends multiples of 120
            if abs(event.delta) < 10:
                decl_canvas.yview_scroll(-1 * event.delta, "units")
            else:
                decl_canvas.yview_scroll(-1 * (event.delta // 120), "units")
        decl_canvas.bind("<MouseWheel>", _on_mousewheel)
        decl_inner.bind("<MouseWheel>", _on_mousewheel)

        self.decl_vars = {}
        for key, label in DECL_LABELS.items():
            var = tk.BooleanVar(value=False)
            cb = tk.Checkbutton(decl_inner, text=label, variable=var,
                                bg=BG_INPUT, fg=FG, selectcolor=BG_CARD,
                                activebackground=BG_INPUT, activeforeground=ACCENT,
                                font=("Helvetica Neue", 10), anchor="w", highlightthickness=0, bd=0)
            cb.pack(fill="x", padx=8, pady=1)
            cb.bind("<MouseWheel>", _on_mousewheel)
            self.decl_vars[key] = var

        # ── Save Folder ──
        row_folder = tk.Frame(card, bg=BG_CARD)
        row_folder.pack(fill="x", padx=20, pady=(4, 12))
        tk.Label(row_folder, text="Save Folder", font=("Helvetica Neue", 11),
                 fg=FG, bg=BG_CARD, width=14, anchor="w").pack(side="left")
        default_dl = os.path.join(os.environ.get("USERPROFILE", os.path.expanduser("~")), "Downloads")
        self.folder_var = tk.StringVar(value=default_dl)
        tk.Entry(row_folder, textvariable=self.folder_var, width=30,
                 bg=BG_INPUT, fg=FG, insertbackground=FG, relief="flat",
                 font=("Helvetica Neue", 11)).pack(side="left", padx=(10, 5))
        tk.Button(row_folder, text="Browse", command=self._browse_folder,
                  bg=BG_INPUT, fg=FG, relief="flat", padx=8,
                  font=("Helvetica Neue", 10)).pack(side="left")

        # ── Buttons Row ──
        btn_frame = tk.Frame(self.root, bg=BG)
        btn_frame.pack(fill="x", padx=30, pady=(0, 8))

        self.open_btn = tk.Button(
            btn_frame, text="1. Open Browser & Login",
            font=("Helvetica Neue", 12, "bold"), bg="#FFFFFF", fg="#8B1A2B",
            activebackground="#F0D0D5", activeforeground="#8B1A2B",
            relief="flat", padx=20, pady=10, cursor="hand2",
            command=self._open_browser)
        self.open_btn.pack(side="left", expand=True, fill="x", padx=(0, 5))

        self.start_btn = tk.Button(
            btn_frame, text="2. Start Scraping",
            font=("Helvetica Neue", 12, "bold"), bg="#FFFFFF", fg="#2D6A2D",
            activebackground="#F0D0D5", activeforeground="#2D6A2D",
            relief="flat", padx=20, pady=10, cursor="hand2",
            command=self._start_scrape, state="disabled")
        self.start_btn.pack(side="left", expand=True, fill="x", padx=(5, 5))

        self.stop_btn = tk.Button(
            btn_frame, text="Stop",
            font=("Helvetica Neue", 12, "bold"), bg="#FFFFFF", fg="#C0392B",
            activebackground="#F0D0D5", activeforeground="#C0392B",
            relief="flat", padx=20, pady=10, cursor="hand2",
            command=self._stop_scrape, state="disabled")
        self.stop_btn.pack(side="left", padx=(5, 0))

        # ── Stats Card ──
        stats_card = tk.Frame(self.root, bg=BG_CARD, highlightbackground=BORDER, highlightthickness=1)
        stats_card.pack(fill="x", padx=30, pady=(0, 8))
        stats_inner = tk.Frame(stats_card, bg=BG_CARD)
        stats_inner.pack(fill="x", padx=20, pady=10)

        style = ttk.Style()
        style.theme_use('default')
        style.configure("Custom.Horizontal.TProgressbar",
                        troughcolor="#6B1220", background="#FFFFFF", thickness=8, borderwidth=0)
        self.progress_var = tk.DoubleVar(value=0)
        ttk.Progressbar(stats_inner, variable=self.progress_var, maximum=100,
                        style="Custom.Horizontal.TProgressbar").pack(fill="x", pady=(0, 8))

        stats_row = tk.Frame(stats_inner, bg=BG_CARD)
        stats_row.pack(fill="x")
        for col in range(3):
            stats_row.columnconfigure(col, weight=1)

        self.stat_total = self._stat_box(stats_row, "Total Rows", "0", 0)
        self.stat_downloaded = self._stat_box(stats_row, "Downloaded", "0", 1)
        self.stat_progress = self._stat_box(stats_row, "Progress", "0%", 2)

        # ── Status ──
        self.status_var = tk.StringVar(value="Ready — configure settings and open browser")
        tk.Label(self.root, textvariable=self.status_var,
                 font=("Helvetica Neue", 11), fg=ACCENT, bg=BG).pack(pady=(0, 2))

        # ── Snail animation strip ──
        self.snail_canvas = tk.Canvas(self.root, bg=BG, height=28, highlightthickness=0)
        self.snail_canvas.pack(fill="x", padx=30)
        self.snail_item = self.snail_canvas.create_text(-30, 14, text="🐌",
                                                         font=("Helvetica Neue", 18), fill=ACCENT)
        self.snail_canvas.itemconfigure(self.snail_item, state="hidden")
        self._snail_x = -30
        self._snail_animating = False

        # ── Log Area ──
        tk.Label(self.root, text="ACTIVITY LOG", font=("Helvetica Neue", 10, "bold"),
                 fg=FG_DIM, bg=BG, anchor="w").pack(fill="x", padx=32, pady=(0, 3))
        log_frame = tk.Frame(self.root, bg=BG_CARD, highlightbackground=BORDER, highlightthickness=1)
        log_frame.pack(fill="both", expand=True, padx=30, pady=(0, 16))
        self.log_text = tk.Text(log_frame, bg="#6B1220", fg="#FFFFFF", font=("SF Mono", 10),
                                relief="flat", wrap="word", insertbackground=FG,
                                selectbackground=ACCENT, selectforeground=BG,
                                padx=12, pady=8, height=8)
        scrollbar = tk.Scrollbar(log_frame, command=self.log_text.yview)
        self.log_text.configure(yscrollcommand=scrollbar.set)
        scrollbar.pack(side="right", fill="y")
        self.log_text.pack(fill="both", expand=True)
        self.log_text.configure(state="disabled")
        self.log_text.tag_configure("info", foreground=FG)
        self.log_text.tag_configure("success", foreground=SUCCESS)
        self.log_text.tag_configure("warning", foreground=WARNING)
        self.log_text.tag_configure("error", foreground=ERROR)
        self.log_text.tag_configure("accent", foreground="#FFB3BA")

        # ── Footer ──
        tk.Label(self.root, text="Report any errors to Garv — let's fix them soon",
                 font=("Helvetica Neue", 9), fg=FG_DIM, bg=BG).pack(pady=(4, 8))

    # ── UI Helpers ────────────────────────────────────────────────────────────

    def _stat_box(self, parent, label, value, col):
        frame = tk.Frame(parent, bg=BG_CARD)
        frame.grid(row=0, column=col, sticky="nsew", padx=5)
        tk.Label(frame, text=label, font=("Helvetica Neue", 9), fg=FG_DIM, bg=BG_CARD).pack()
        val_label = tk.Label(frame, text=value, font=("Helvetica Neue", 18, "bold"), fg=FG, bg=BG_CARD)
        val_label.pack()
        return val_label

    def _log(self, message, tag="info"):
        self.log_text.configure(state="normal")
        ts = time.strftime("%H:%M:%S")
        self.log_text.insert("end", f"[{ts}] {message}\n", tag)
        self.log_text.see("end")
        self.log_text.configure(state="disabled")

    def _update_stats(self, total=None, downloaded=None, skipped=None, progress=None):
        if total is not None:
            self.stat_total.configure(text=str(total))
        if downloaded is not None:
            self.stat_downloaded.configure(text=str(downloaded))
        # skipped kept as a kwarg for callsite compatibility but no longer surfaced.
        if progress is not None:
            self.stat_progress.configure(text=f"{progress}%")
            self.progress_var.set(progress)


    def _set_filter_wait(self):
        from tkinter import simpledialog
        val = simpledialog.askstring(
            "Filter Bar Wait",
            "Seconds to wait for filter bar to render after table appears.\n"
            "Increase if filters silently skip on slow networks (e.g. 10s).",
            initialvalue=str(self.filter_wait_secs),
            parent=self.root,
        )
        if val is None:
            return
        s = val.strip().lower().rstrip("s").strip()
        try:
            n = int(s)
            if n < 1 or n > 120:
                raise ValueError
        except ValueError:
            messagebox.showerror("Invalid", "Enter a whole number between 1 and 120 (e.g. 5 or 10s).", parent=self.root)
            return
        self.filter_wait_secs = n
        self.wait_btn.configure(text=f"Wait: {n}s")
        self._log(f"Filter bar wait set to {n}s", "accent")

    def _set_last_month(self):
        import datetime
        MONTHS = ["January","February","March","April","May","June",
                  "July","August","September","October","November","December"]
        today = datetime.date.today()
        first_of_this_month = today.replace(day=1)
        last_month = first_of_this_month - datetime.timedelta(days=1)
        m = MONTHS[last_month.month - 1]
        y = str(last_month.year)
        self.range_start_month.set(m)
        self.range_start_year.set(y)
        self.range_end_month.set(m)
        self.range_end_year.set(y)

    def _browse_folder(self):
        folder = filedialog.askdirectory(initialdir=self.folder_var.get())
        if folder:
            self.folder_var.set(folder)

    def _select_all_decl(self):
        for var in self.decl_vars.values():
            var.set(True)

    def _clear_all_decl(self):
        for var in self.decl_vars.values():
            var.set(False)

    def _validate_date_range(self):
        MONTHS = ["January","February","March","April","May","June",
                  "July","August","September","October","November","December"]
        try:
            si = MONTHS.index(self.range_start_month.get())
            sy = int(self.range_start_year.get())
            ei = MONTHS.index(self.range_end_month.get())
            ey = int(self.range_end_year.get())
        except (ValueError, Exception):
            return
        if (sy > ey) or (sy == ey and si > ei):
            self.date_error_label.configure(text="  From date can't be after To date")
            self.date_error_label.pack(fill="x", padx=20, pady=(0, 4))
            self.start_btn.configure(state="disabled")
        else:
            self.date_error_label.configure(text="")
            self.date_error_label.pack_forget()
            if self.pw_page and not self.is_running:
                self.start_btn.configure(state="normal")

    def _start_snail(self):
        self._snail_x = -30
        self._snail_animating = True
        self.snail_canvas.itemconfigure(self.snail_item, state="normal")
        self._animate_snail()

    def _stop_snail(self):
        self._snail_animating = False
        self.snail_canvas.itemconfigure(self.snail_item, state="hidden")

    def _animate_snail(self):
        if not self._snail_animating:
            return
        w = self.snail_canvas.winfo_width() or 680
        self._snail_x += 2
        if self._snail_x > w + 30:
            self._snail_x = -30
        self.snail_canvas.coords(self.snail_item, self._snail_x, 14)
        self.root.after(40, self._animate_snail)

    def _get_selected_decls(self):
        return [key for key, var in self.decl_vars.items() if var.get()]

    def _get_search_terms(self):
        """Return list of search terms based on date mode."""
        MONTHS = ["January","February","March","April","May","June",
                  "July","August","September","October","November","December"]
        sm = self.range_start_month.get()
        sy = int(self.range_start_year.get())
        em = self.range_end_month.get()
        ey = int(self.range_end_year.get())
        si = MONTHS.index(sm)
        ei = MONTHS.index(em)
        terms = []
        y, m = sy, si
        while (y < ey) or (y == ey and m <= ei):
            terms.append(f"{MONTHS[m]} {y}")
            m += 1
            if m > 11:
                m = 0
                y += 1
        return terms

    def _build_effective_terms(self, search_terms):
        """Translate the month-list from the date picker into the actual portal
        searches to run, honouring smart-year mode.

        Returns a list of (search_query, dest_folder_name, acceptable_years) tuples.
          - search_query  : the string typed into the FTA search field
          - dest_folder_name : subfolder under {run}/{decl}/ where files for this
                               pass should land. The leading-edge Dec buffer
                               lands in the earliest year's folder; the
                               trailing-edge Jan buffer lands in the latest
                               year's folder.
          - acceptable_years : list of year strings allowed in the spot-check
                               cell. Boundary buffers accept two years so a
                               legitimate spillover row isn't mistaken for a
                               silent filter failure.

        When year mode is on, every year touched by the user's range gets a
        single `{year}` search per panel. A single Dec-buffer is added before
        the earliest year and a single Jan-buffer after the latest year — no
        per-year buffers, since adjacent year searches already cover their
        boundary months.
        """
        if not getattr(self, "year_mode_var", None) or not self.year_mode_var.get():
            return [(t, t, [t.rsplit(' ', 1)[-1]]) for t in search_terms]

        years_touched = sorted({
            int(t.rsplit(' ', 1)[-1])
            for t in search_terms
            if ' ' in t and t.rsplit(' ', 1)[-1].isdigit()
        })
        if not years_touched:
            return [(t, t, [t.rsplit(' ', 1)[-1]]) for t in search_terms]

        min_y, max_y = years_touched[0], years_touched[-1]
        out = []
        for year in years_touched:
            ys = str(year)
            out.append((ys, ys, [ys]))

        prev_y = min_y - 1
        out.append((
            f"December {prev_y}",
            str(min_y),
            [str(prev_y), str(min_y)],
        ))
        next_y = max_y + 1
        out.append((
            f"January {next_y}",
            str(max_y),
            [str(max_y), str(next_y)],
        ))
        return out

    # ── Browser ───────────────────────────────────────────────────────────────

    def _open_browser(self):
        self.open_btn.configure(state="disabled", text="Connecting...")
        self._log("Checking for existing browser session...", "accent")
        self.status_var.set("Connecting to browser...")
        self._pw_queue.put(self._launch_browser)

    def _launch_browser(self):
        try:
            self.pw_instance = sync_playwright().start()
            dl = self.folder_var.get()
            os.makedirs(dl, exist_ok=True)

            # ── Step 1: Try to reuse an already-running Edge on port 9222 ──
            try:
                self.pw_browser = self.pw_instance.chromium.connect_over_cdp(
                    "http://localhost:9222", timeout=2000
                )
                contexts = self.pw_browser.contexts
                if contexts:
                    pages = contexts[0].pages
                    self.pw_page = pages[0] if pages else contexts[0].new_page()
                else:
                    context = self.pw_browser.new_context(accept_downloads=True)
                    self.pw_page = context.new_page()
                self.root.after(0, lambda: self._browser_ready(reconnected=True))
                return
            except Exception:
                pass  # no existing browser — launch a fresh one

            # ── Step 2: Launch Edge with a persistent profile so login is remembered ──
            edge_paths = [
                r"C:\Program Files (x86)\Microsoft\Edge\Application\msedge.exe",
                r"C:\Program Files\Microsoft\Edge\Application\msedge.exe",
            ]
            edge_bin = None
            for p in edge_paths:
                if os.path.exists(p):
                    edge_bin = p
                    break

            # Persistent profile dir — Edge saves cookies/session here across runs
            user_data = os.path.join(
                os.environ.get("LOCALAPPDATA", os.path.expanduser("~")),
                "ExciseScraper", "EdgeProfile"
            )

            if edge_bin:
                self._chrome_proc = subprocess.Popen([
                    edge_bin,
                    "--remote-debugging-port=9222",
                    f"--user-data-dir={user_data}",
                    "https://eservices.tax.gov.ae/#/Logon"
                ], stdout=subprocess.DEVNULL, stderr=subprocess.DEVNULL)
                time.sleep(3)

                self.pw_browser = self.pw_instance.chromium.connect_over_cdp("http://localhost:9222")
                contexts = self.pw_browser.contexts
                if contexts:
                    pages = contexts[0].pages
                    self.pw_page = pages[0] if pages else contexts[0].new_page()
                else:
                    context = self.pw_browser.new_context(accept_downloads=True)
                    self.pw_page = context.new_page()
                    self.pw_page.goto("https://eservices.tax.gov.ae/#/Logon",
                                      timeout=300000, wait_until="domcontentloaded")
            else:
                # Fallback: Playwright bundled Edge
                self.pw_browser = self.pw_instance.chromium.launch(
                    channel="msedge", headless=False, downloads_path=dl
                )
                context = self.pw_browser.new_context(accept_downloads=True)
                self.pw_page = context.new_page()
                self.pw_page.goto("https://eservices.tax.gov.ae/#/Logon",
                                  timeout=300000, wait_until="domcontentloaded")

            self.root.after(0, lambda: self._browser_ready(reconnected=False))
        except Exception as e:
            self.root.after(0, lambda: self._browser_error(str(e)))

    def _browser_ready(self, reconnected=False):
        self.open_btn.configure(text="Browser Open", bg="#D4EDDA", fg="#2D6A2D")
        if reconnected:
            self._log("Reconnected to existing browser session — ready to scrape", "success")
            self.status_var.set("Reconnected to existing session — click 'Start Scraping'")
        else:
            self._log("Browser opened — log in, then click Start Scraping", "success")
            self.status_var.set("Log in to the portal, then click 'Start Scraping'")
        self._validate_date_range()  # only enable Start if date range is currently valid

    def _browser_error(self, msg):
        self.open_btn.configure(state="normal", text="1. Open Browser & Login")
        self._log(f"Browser error: {msg}", "error")
        self.status_var.set("Browser failed — check log")

    # ── Start / Stop ──────────────────────────────────────────────────────────

    def _start_scrape(self):
        if not self.pw_page:
            self._log("No browser open!", "error")
            return
        selected = self._get_selected_decls()
        if not selected:
            self._log("No declarations selected!", "error")
            return
        terms = self._get_search_terms()
        if not terms or (len(terms) == 1 and not terms[0]):
            self._log("No date/search term specified!", "error")
            return
        self.is_running = True
        self.stop_requested = False
        self.start_btn.configure(state="disabled")
        self.stop_btn.configure(state="normal")
        self.open_btn.configure(state="disabled")
        self.status_var.set("Scraping in progress...")
        self._start_snail()
        self._pw_queue.put(self._scrape_main)

    def _stop_scrape(self):
        self.stop_requested = True
        self._stop_snail()
        self.stop_btn.configure(state="disabled", text="Stopping...")
        self._log("Stop requested — finishing current row...", "warning")

    def _scrape_done(self, downloaded, skipped, total):
        self.is_running = False
        self.stop_requested = False
        self._stop_snail()
        self.start_btn.configure(state="normal")
        self.stop_btn.configure(state="disabled", text="Stop")
        self.status_var.set(f"Done! {downloaded} downloaded out of {total}")

    # ══════════════════════════════════════════════════════════════════════════
    # MAIN SCRAPE LOOP — mirrors the PAD Main flow
    # ══════════════════════════════════════════════════════════════════════════

    def _scrape_main(self):
        page = self.pw_page
        base_dir = self.folder_var.get()

        # Run folder created on-demand when first file is downloaded
        run_stamp = time.strftime("%Y-%m-%d_%H-%M")
        download_dir = os.path.join(base_dir, run_stamp)
        self.root.after(0, lambda d=download_dir: self._log(f"Run folder: {d}", "accent"))

        selected_decls = self._get_selected_decls()
        search_terms = self._get_search_terms()
        effective_terms = self._build_effective_terms(search_terms)
        year_mode_on = bool(getattr(self, "year_mode_var", None) and self.year_mode_var.get())
        if year_mode_on and len(effective_terms) != len(search_terms):
            self.root.after(0, lambda n=len(effective_terms), m=len(search_terms): self._log(
                f"Year mode: {m} months -> {n} year+edge-buffer searches per panel", "accent"))

        grand_downloaded = 0
        grand_skipped = 0
        grand_total = 0

        for decl_idx, decl_key in enumerate(selected_decls):
            if self.stop_requested:
                break

            panel_id, export_label, folder_name = PANEL_MAP[decl_key]
            label = DECL_LABELS[decl_key]

            # Loop each effective term (months and/or year+buffer searches)
            panel_open = False  # track whether we've already clicked into this panel
            for term_idx, (search_term, dest_folder_name, acceptable_years) in enumerate(effective_terms):
                if self.stop_requested:
                    break

                dest_folder = os.path.join(download_dir, folder_name, dest_folder_name)
                # folder created on-demand in _download_rows, not here

                pass_label = search_term if search_term == dest_folder_name else f"{search_term} -> {dest_folder_name}"
                self.root.after(0, lambda l=label, st=pass_label: self._log(
                    f"=== {l} | {st} ===", "accent"))
                self.root.after(0, lambda l=label, st=pass_label: self.status_var.set(
                    f"Processing {l} — {st}"))

                if not panel_open:
                    # ── 1. Click panel — retry until it registers ──
                    self.root.after(0, lambda: self._log("Clicking panel...", "info"))
                    for attempt in range(5):
                        result = page.evaluate(js_click_panel(panel_id))
                        if result not in ("not found", "no sap button"):
                            break
                        self._sleep(0.5)
                    self.root.after(0, lambda r=result: self._log(f"Panel: {r}", "info"))

                    # ── 2. Wait for table — poll every 1s, up to 30s ──
                    for _ in range(60):
                        self._sleep(0.3)
                        found = page.evaluate(JS_WAIT_FOR_TABLE)
                        if found == "found":
                            break
                    else:
                        self.root.after(0, lambda: self._log("Table never appeared — skipping", "warning"))
                        self._navigate_back(page)
                        panel_open = False
                        continue

                    panel_open = True

                    # ── Give SAP time to mount filter bar / status combo / search field ──
                    # Table appears before these controls finish rendering; without this
                    # wait, filter attempts hit a half-built DOM and silently skip.
                    wait_s = self.filter_wait_secs
                    self.root.after(0, lambda w=wait_s: self._log(f"Waiting {w}s for filter bar to render...", "info"))
                    self._sleep(wait_s)

                # ── Wait for SAP busy indicator to fully disappear ──
                self._wait_not_busy(page)

                # ── 3 & 4. Filter then download: Approved → Warehouse → All ──
                try:
                    # v13: status filter removed — _apply_filters now returns True/False.
                    filter_ok = self._apply_filters(page, search_term)

                    if not filter_ok:
                        self.root.after(0, lambda: self._log("No data for this search — skipping", "warning"))
                        continue

                    dl, sk, tot = self._download_rows(
                        page, download_dir, dest_folder, search_term,
                        acceptable_years=acceptable_years,
                    )
                except PlaywrightTimeoutError as te:
                    self.root.after(0, lambda e=str(te).splitlines()[0]: self._log(
                        f"Timeout — skipping ({e})", "warning"))
                    continue

                grand_downloaded += dl
                grand_skipped += sk
                grand_total += tot

                # ── 4b. Wait for page to settle before next pass ──
                is_last_term = (term_idx == len(effective_terms) - 1)
                if not is_last_term:
                    self.root.after(0, lambda: self._log("Waiting for page to settle before next pass...", "info"))
                    self._sleep(3)

                # ── 5. Navigate back only when switching declarations ──
                is_last_decl = (decl_idx == len(selected_decls) - 1)
                if is_last_term and not is_last_decl:
                    # switching to a different declaration — go back to main page
                    self._navigate_back(page)
                    panel_open = False
                elif is_last_term and is_last_decl:
                    pass  # all done — leave page as-is

        # ── 6. Combine all files ──
        if grand_downloaded > 0:
            self.root.after(0, lambda: self._log("Combining all files...", "accent"))
            self._combine_files(download_dir)

        _d, _s, _t = grand_downloaded, grand_skipped, grand_total
        self.root.after(0, lambda: self._log(
            f"ALL DONE! {_d} downloaded of {_t} total", "success"))
        self.root.after(0, lambda: self._update_stats(progress=100))
        self.root.after(0, lambda: self._scrape_done(_d, _s, _t))

    # ── Sleep helper (checks stop_requested frequently) ───────────────────────

    def _sleep(self, seconds):
        """Sleep in 0.2s chunks so stop_requested is checked frequently."""
        steps = int(seconds / 0.2)
        for _ in range(steps):
            if self.stop_requested:
                return
            time.sleep(0.2)
        remainder = seconds - (steps * 0.2)
        if remainder > 0 and not self.stop_requested:
            time.sleep(remainder)

    def _wait_not_busy(self, page, timeout_s=30):
        """Block until SAP's busy indicator is gone (up to timeout_s seconds)."""
        for _ in range(timeout_s * 2):
            busy = page.evaluate("""
            () => {
                var b = document.querySelector('.sapUiLocalBusyIndicatorAnimation');
                if (!b) return 'idle';
                var r = b.getBoundingClientRect();
                var s = window.getComputedStyle(b);
                var onScreen = r.width > 0 && r.height > 0
                            && s.display !== 'none'
                            && s.visibility !== 'hidden'
                            && parseFloat(s.opacity) > 0;
                return onScreen ? 'busy' : 'idle';
            }
            """)
            if busy == "idle":
                return
            self._sleep(0.5)
        self.root.after(0, lambda: self._log("Busy indicator still present after timeout — continuing anyway", "warning"))

    # ── Filter helpers ────────────────────────────────────────────────────────

    def _pw_type_status(self, page, text, max_attempts=15):
        """Apply the Status filter via SAP's ComboBox API: setSelectedItem + fireChange.

        Returns True if the requested status was found and applied.
        Returns 'NO_MATCH' if items loaded but the requested text isn't in the list.
        Returns False if the combobox or items never resolved.
        """
        for attempt in range(max_attempts):
            result = page.evaluate(f"""
                (() => {{
                    var cbId = window.__PAD_STATUS_CONTROL_ID;
                    if (!cbId) return 'NO_CONTROL_ID';
                    var cb = sap.ui.getCore().byId(cbId);
                    if (!cb) return 'CONTROL_NOT_FOUND';
                    // Open the dropdown so lazy-loaded items mount, then operate on getItems().
                    try {{ cb.open(); }} catch (e) {{}}
                    var items = (cb.getItems && cb.getItems()) || [];
                    if (items.length <= 1) return 'ITEMS_NOT_LOADED';
                    var target = {text!r};
                    var match = items.find(function(it) {{ return it.getText() === target; }});
                    if (!match) {{
                        // Close the dropdown if we won't use it
                        try {{ cb.close(); }} catch (e) {{}}
                        return 'NO_MATCH:' + items.map(function(it){{ return it.getText(); }}).join('|');
                    }}
                    cb.setSelectedItem(match);
                    cb.setValue(match.getText());
                    cb.fireChange({{ value: match.getText(), itemPressed: true }});
                    cb.fireSelectionChange({{ selectedItem: match }});
                    try {{ cb.close(); }} catch (e) {{}}
                    return 'OK';
                }})()
            """)
            self.root.after(0, lambda r=result, a=attempt, t=text: self._log(
                f"Status {a}: {t} → {r}", "info"))
            if result == 'OK':
                self._sleep(0.5)
                return True
            if isinstance(result, str) and result.startswith('NO_MATCH'):
                return 'NO_MATCH'
            self._sleep(1)
        return False

    def _pw_fill_search(self, page, search_term, max_attempts=8):
        """Apply the month filter via SAP's SearchField API: setValue + fireSearch.

        No DOM events, no focus, no visibility races — SAP applies the filter
        from its own model. Verified across all 18 declaration panels.
        """
        for attempt in range(max_attempts):
            result = page.evaluate(f"""
                (() => {{
                    var sfId = window.__PAD_SEARCH_CONTROL_ID;
                    if (!sfId) return 'NO_CONTROL_ID';
                    var sf = sap.ui.getCore().byId(sfId);
                    if (!sf) return 'CONTROL_NOT_FOUND';
                    var q = {search_term!r};
                    sf.setValue(q);
                    sf.fireSearch({{ query: q }});
                    return sf.getValue() === q ? 'OK' : 'VALUE_MISMATCH:' + sf.getValue();
                }})()
            """)
            self.root.after(0, lambda r=result, a=attempt, t=search_term: self._log(
                f"Search {a}: {t} → {r}", "info"))
            if result == 'OK':
                self._sleep(0.3)
                return True
            self._sleep(1)
        return False

    # ── ApplyFilters ──────────────────────────────────────────────────────────

    def _apply_filters(self, page, search_term):
        # v13: status combobox is set to "All" (NOT cleared / NOT left at
        # default). Leaving it default looks neutral but the portal applies a
        # hidden Awaiting-Approval bias carried from the dashboard tile, so
        # other statuses are silently excluded. The v11/v12 "Approved" +
        # warehouse-keeper dance is gone — "All" already covers every label
        # ("Approved", "Approved by Destination Warehouse Keeper", etc.).
        # Status flows into the index + combined Excel for downstream filtering.
        search_term = search_term.lower()
        self._sleep(3)

        page.evaluate(JS_FIND_TABLE)

        search_ok = self._pw_fill_search(page, search_term)
        if not search_ok:
            self.root.after(0, lambda: self._log(
                "Month search did not verify — skipping (would download wrong months)", "warning"))
            return False

        # Status -> "All". Required: empty/default is silently biased.
        status_result = page.evaluate(JS_SET_STATUS_ALL)
        self.root.after(0, lambda r=status_result: self._log(f"Status -> All: {r}", "info"))
        if status_result not in ("ALL_SET",):
            self.root.after(0, lambda r=status_result: self._log(
                f"Could not select 'All' in status combo ({r}) — proceeding, but rows may be filtered", "warning"))
        self._sleep(1)

        # Page size -> 1000
        for attempt in range(4):
            pv = page.evaluate(JS_SET_PAGE_1000)
            self.root.after(0, lambda v=pv, a=attempt: self._log(f"Page size attempt {a}: {v}", "info"))
            if pv == "1000":
                break
            self._sleep(1)
        self._sleep(1)

        go_result = page.evaluate(JS_CLICK_GO)
        self.root.after(0, lambda r=go_result: self._log(f"Go button: {r}", "info"))
        self._sleep(3)

        check = "NO_DATA"
        no_records_streak = 0
        for _ in range(60):
            self._sleep(0.5)
            check = page.evaluate(JS_CHECK_NO_DATA)
            if check == "HAS_DATA":
                break
            if check == "NO_RECORDS":
                no_records_streak += 1
                if no_records_streak >= 3:
                    break
            else:
                no_records_streak = 0

        self.root.after(0, lambda c=check: self._log(f"Data check: {c}", "info"))

        if check == "HAS_DATA":
            self.root.after(0, lambda: self._log("Search filter — data found", "success"))
            return True

        self.root.after(0, lambda: self._log("No data for this search", "warning"))
        return False

    # ── Navigate back to Excise Tax main page ─────────────────────────────────

    def _navigate_back(self, page):
        page.evaluate(JS_NAVIGATE_BACK)
        self._sleep(1.5)

    # ── Download all rows (mirrors PAD Downloader) ────────────────────────────

    def _download_rows(self, page, download_dir, dest_folder, search_term="", acceptable_years=None):
        # Give the portal 3s to start rendering after the filter is applied
        self._sleep(3)

        # Wait for SAP to finish loading before counting rows
        self._wait_not_busy(page)

        # Poll until the SAP table is visible and has rows — up to 20s
        table_id = "TABLE_NOT_FOUND"
        total_rows = 0
        dom_count_only = False
        for attempt in range(40):
            table_id = page.evaluate(JS_FIND_TABLE)
            if table_id != "TABLE_NOT_FOUND":
                rc_text = page.evaluate(JS_GET_ROW_COUNT)
                if rc_text.startswith("DOM:"):
                    dom_count_only = True
                    total_rows = int(rc_text[4:])
                else:
                    total_rows = int(rc_text) if rc_text.isdigit() else 0
                if total_rows > 0:
                    break
                # Short-circuit: SAP returned a clean numeric 0 after a brief grace
                # period. _wait_not_busy already ran above, so the table is settled.
                # Keeps from burning the full 20s on legitimately-empty months.
                if rc_text == "0" and attempt >= 4:
                    self.root.after(0, lambda: self._log(
                        "Row count confirmed 0 — no data for this month, skipping early", "info"))
                    break
            self.root.after(0, lambda a=attempt: self._log(f"Waiting for table... (attempt {a+1})", "info") if a % 4 == 0 else None)
            self._sleep(0.5)

        if table_id == "TABLE_NOT_FOUND":
            self.root.after(0, lambda: self._log("Table not found after 20s — skipping", "error"))
            return 0, 0, 0

        # v12: bump per-page to 1000 before reading the real total. On panels
        # with a pager, binding.getLength() reflects only the current page
        # (defaults to 5), so we'd cap the download at 5 unless we crank
        # _perpage. The _rowCount span is the only honest total source.
        pp_result = page.evaluate(JS_SET_PERPAGE_1000)
        if pp_result == "PERPAGE_1000":
            self.root.after(0, lambda: self._log("Per-page set to 1000", "info"))
            self._sleep(20)  # portal needs ~20s to re-render 1000 rows
            page.evaluate(JS_FIND_TABLE)
            rc_text2 = page.evaluate(JS_GET_ROW_COUNT)
            if rc_text2.isdigit() and int(rc_text2) > 0:
                total_rows = int(rc_text2)
                dom_count_only = False
        # Always check _rowCount span — survives when binding length lies
        true_total = page.evaluate(JS_GET_TOTAL_FROM_ROWCOUNT)
        if true_total.isdigit():
            true_total_int = int(true_total)
            if true_total_int > total_rows:
                self.root.after(0, lambda b=total_rows, t=true_total_int: self._log(
                    f"Total from pager ({t}) exceeds binding ({b}) — using pager total", "info"))
                total_rows = true_total_int
                dom_count_only = False

        if total_rows == 0:
            self.root.after(0, lambda: self._log("Row count is 0 — skipping", "warning"))
            return 0, 0, 0

        # If we couldn't get a real row count from SAP and only have a DOM count,
        # the panel is unreliable — skip rather than risk a runaway loop
        if dom_count_only:
            self.root.after(0, lambda: self._log(
                "Could not read total row count from SAP (DOM-only fallback) — skipping", "warning"))
            return 0, 0, 0

        self.root.after(0, lambda tr=total_rows: self._log(f"Rows to download: {tr}", "success"))

        display_total = total_rows
        loop_limit = total_rows

        # Spot-check: verify first row's date column matches the expected period(s).
        # Guards against silent filter failures that leave all months visible.
        # When `acceptable_years` is provided (smart year mode + Dec/Jan buffer),
        # the check passes if any of those year strings appears in the cell —
        # so a Dec-prev-year DOS with a Jan-current-year Tax Period isn't
        # mistaken for filter failure.
        if search_term:
            period_val = page.evaluate(JS_SPOT_CHECK_PERIOD)
            self.root.after(0, lambda v=period_val: self._log(f"Period spot-check: '{v}'", "info"))
            if period_val not in ("NO_TABLE", "NO_DATE_COL", "NO_ROWS", "NO_CELL", ""):
                pv_lc = period_val.lower()
                if acceptable_years:
                    matched = any(y.lower() in pv_lc for y in acceptable_years)
                    expected_label = " / ".join(acceptable_years)
                else:
                    matched = search_term.lower() in pv_lc
                    expected_label = search_term
                if not matched:
                    self.root.after(0, lambda v=period_val, s=expected_label: self._log(
                        f"Filter mismatch — first row shows '{v}', expected '{s}' — skipping", "warning"))
                    return 0, 0, 0

        # Page size
        ps_text = page.evaluate(JS_GET_PAGE_SIZE)
        page_size = int(ps_text) if ps_text.isdigit() else 100

        self.root.after(0, lambda tr=display_total: self._update_stats(total=tr))

        row_index = 0
        page_row_index = 0
        downloaded = 0
        skipped = 0
        expected_files = set()
        safe_to_txn = {}
        row_index_data = []

        while row_index < loop_limit:
            if self.stop_requested:
                break

            # Pagination
            if page_row_index >= page_size:
                self.root.after(0, lambda: self._log("Next page...", "accent"))
                nr = page.evaluate(JS_CLICK_NEXT)
                if nr in ("NEXT_NOT_FOUND", "NEXT_DISABLED"):
                    break
                # v12: 5s + _wait_not_busy gate covers the page render;
                # v11's 0.5s alone raced the binding refresh.
                self._sleep(5)
                self._wait_not_busy(page)
                page_row_index = 0
                page.evaluate(JS_FIND_TABLE)

            # Scroll
            page.evaluate(js_scroll_to_row(page_row_index))

            # Extract TXN
            txn = page.evaluate(js_extract_txn(page_row_index))
            if txn == "END":
                break
            if txn in ("TABLE_NOT_FOUND", "TABLE_NOT_VISIBLE", "COLUMN_NOT_FOUND", "EMPTY"):
                skipped += 1
                row_index += 1
                page_row_index += 1
                continue

            # Capture TaxPeriod + DateOfSubmission for the index (read from SAP binding).
            # SAP binding sometimes hydrates a tick after the table renders, so if the
            # first pull returns empty we retry once after a brief wait.
            def _pull_summary():
                try:
                    raw = page.evaluate(js_extract_row_summary(page_row_index))
                    return json.loads(raw) if isinstance(raw, str) else {}
                except Exception:
                    return {}
            summary = _pull_summary()
            if not summary.get("taxPeriod"):
                self._sleep(0.3)
                retry = _pull_summary()
                # Merge: prefer non-empty values from either attempt
                for key in ("taxPeriod", "dos", "txn", "status", "statusCode"):
                    if not summary.get(key) and retry.get(key):
                        summary[key] = retry[key]
                if retry.get("diag") and not summary.get("diag"):
                    summary["diag"] = retry["diag"]
            safe_for_index = txn.replace("/", "-").replace("\\", "-").replace(":", "-").strip()
            if safe_for_index:
                # Always append; merge into index.json at the end dedupes by safe
                # TXN and prefers non-empty fields across multiple appearances.
                row_index_data.append({
                    "txn": txn,
                    "safe": safe_for_index,
                    "taxPeriod": summary.get("taxPeriod", ""),
                    "dos": summary.get("dos", ""),
                    "status": summary.get("status", ""),
                    "statusCode": summary.get("statusCode", ""),
                })
                if not summary.get("taxPeriod"):
                    _diag = summary.get("diag") or "no-diag"
                    self.root.after(0, lambda t=txn, d=_diag: self._log(
                        f"TaxPeriod empty for TXN {t} | {d}", "warning"))

            # Clear popups
            page.evaluate(JS_CLEAR_POPUPS)

            # Click More
            more = page.evaluate(js_click_more(page_row_index))
            if more == "MORE_NOT_FOUND":
                skipped += 1
                _s, _ri, _tn = skipped, row_index, txn
                self.root.after(0, lambda ri=_ri, tn=_tn: self._log(f"Row {ri}: {tn} — no More btn", "warning"))
                row_index += 1
                page_row_index += 1
                continue
            # Export to Excel — intercept download directly via Playwright
            safe = txn.replace("/", "-").replace("\\", "-").replace(":", "-").strip()
            os.makedirs(dest_folder, exist_ok=True)
            dest = os.path.join(dest_folder, f"{safe}.xlsx")
            expected_files.add(f"{safe}.xlsx")
            safe_to_txn[f"{safe}.xlsx"] = txn

            new_file = None
            export_ok = False
            try:
                with page.expect_download(timeout=30000) as dl_info:
                    # Try real Playwright click first
                    clicked = False
                    try:
                        btn = page.locator("bdi:text('Export to Excel')").first
                        if btn.is_visible(timeout=500):
                            btn.click(timeout=1000)
                            clicked = True
                    except Exception:
                        pass
                    if not clicked:
                        page.evaluate(JS_CLICK_EXPORT)
                download = dl_info.value
                # Save directly to destination with correct name
                if not os.path.exists(dest):
                    download.save_as(dest)
                else:
                    alt = dest.replace(".xlsx", "_dup.xlsx")
                    download.save_as(alt)
                    self.root.after(0, lambda t=txn: self._log(f"Duplicate TXN {t} — saved as _dup", "warning"))
                new_file = dest
                export_ok = True
            except Exception as e:
                # Fallback: watch Downloads folder
                self.root.after(0, lambda err=str(e): self._log(f"Download intercept failed: {err} — watching folder", "warning"))
                before_files = set(_list_downloads(download_dir))
                for attempt in range(6):
                    jr = page.evaluate(JS_CLICK_EXPORT)
                    if jr not in ("TEXT_NOT_FOUND", "BUTTON_NOT_FOUND"):
                        export_ok = True
                        break
                    self._sleep(0.3)
                if export_ok:
                    for _ in range(40):
                        self._sleep(0.5)
                        after_files = set(_list_downloads(download_dir))
                        new_files = {f for f in (after_files - before_files)
                                     if not f.endswith(".crdownload") and not f.endswith(".tmp")}
                        if new_files:
                            new_file = max(new_files, key=os.path.getmtime)
                            _wait_for_stable_file(new_file)
                            if not os.path.exists(dest):
                                shutil.move(new_file, dest)
                            else:
                                alt = dest.replace(".xlsx", "_dup.xlsx")
                                shutil.move(new_file, alt)
                                self.root.after(0, lambda t=txn: self._log(f"Duplicate TXN {t} — saved as _dup", "warning"))
                            new_file = dest
                            break

            if new_file is not None:
                downloaded += 1
                _ri, _tn = row_index, txn
                self.root.after(0, lambda ri=_ri, tn=_tn: self._log(f"✓ {tn}", "success"))
            else:
                skipped += 1
                _tn = txn
                self.root.after(0, lambda tn=_tn: self._log(f"Download failed: {tn}", "error"))

            row_index += 1
            page_row_index += 1

            # Update stats — include progress so the bar reflects current pass.
            _d = downloaded
            _p = int(row_index / loop_limit * 100) if loop_limit else 0
            self.root.after(0, lambda d=_d, p=_p: self._update_stats(downloaded=d, progress=p))

        self.root.after(0, lambda d=downloaded: self._log(f"Section done: {d} downloaded", "success"))

        # ── Verify + auto-retry any missing files ──
        if expected_files:
            actual_files = {f for f in os.listdir(dest_folder) if f.endswith(".xlsx")} if os.path.isdir(dest_folder) else set()
            missing = expected_files - actual_files

            if missing:
                self.root.after(0, lambda m=len(missing): self._log(
                    f"{m} file(s) missing — retrying...", "warning"))

                ri = 0
                pri = 0
                while ri < loop_limit and missing and not self.stop_requested:
                    if pri >= page_size and loop_limit > 1000:
                        nr = page.evaluate(JS_CLICK_NEXT)
                        if nr in ("NEXT_NOT_FOUND", "NEXT_DISABLED"):
                            break
                        self._sleep(5)
                        self._wait_not_busy(page)
                        pri = 0
                        page.evaluate(JS_FIND_TABLE)

                    page.evaluate(js_scroll_to_row(pri))
                    txn_r = page.evaluate(js_extract_txn(pri))
                    if txn_r in ("END", "TABLE_NOT_FOUND", "TABLE_NOT_VISIBLE", "COLUMN_NOT_FOUND", "EMPTY"):
                        ri += 1
                        pri += 1
                        continue

                    safe_r = txn_r.replace("/", "-").replace("\\", "-").replace(":", "-").strip()
                    fname_r = f"{safe_r}.xlsx"

                    # Capture summary on retry too — always append; merge dedupes later.
                    if safe_r:
                        def _pull_summary_r():
                            try:
                                raw = page.evaluate(js_extract_row_summary(pri))
                                return json.loads(raw) if isinstance(raw, str) else {}
                            except Exception:
                                return {}
                        summary = _pull_summary_r()
                        if not summary.get("taxPeriod"):
                            self._sleep(0.3)
                            retry_s = _pull_summary_r()
                            for key in ("taxPeriod", "dos", "txn", "status", "statusCode"):
                                if not summary.get(key) and retry_s.get(key):
                                    summary[key] = retry_s[key]
                            if retry_s.get("diag") and not summary.get("diag"):
                                summary["diag"] = retry_s["diag"]
                        row_index_data.append({
                            "txn": txn_r,
                            "safe": safe_r,
                            "taxPeriod": summary.get("taxPeriod", ""),
                            "dos": summary.get("dos", ""),
                            "status": summary.get("status", ""),
                            "statusCode": summary.get("statusCode", ""),
                        })
                        if not summary.get("taxPeriod"):
                            _diag = summary.get("diag") or "no-diag"
                            self.root.after(0, lambda t=txn_r, d=_diag: self._log(
                                f"TaxPeriod empty for TXN {t} (retry pass) | {d}", "warning"))

                    if fname_r not in missing:
                        ri += 1
                        pri += 1
                        continue

                    self.root.after(0, lambda tn=txn_r: self._log(f"Retrying: {tn}", "accent"))
                    page.evaluate(JS_CLEAR_POPUPS)
                    more_r = page.evaluate(js_click_more(pri))
                    if more_r == "MORE_NOT_FOUND":
                        ri += 1
                        pri += 1
                        continue
                    self._sleep(0.3)

                    dest_r = os.path.join(dest_folder, fname_r)
                    retry_ok = False
                    try:
                        with page.expect_download(timeout=30000) as dl_info:
                            clicked = False
                            try:
                                btn = page.locator("bdi:text('Export to Excel')").first
                                if btn.is_visible(timeout=500):
                                    btn.click(timeout=1000)
                                    clicked = True
                            except Exception:
                                pass
                            if not clicked:
                                page.evaluate(JS_CLICK_EXPORT)
                        dl_r = dl_info.value
                        if not os.path.exists(dest_r):
                            dl_r.save_as(dest_r)
                        else:
                            dl_r.save_as(dest_r + ".tmp")
                            os.remove(dest_r + ".tmp")
                        retry_ok = True
                    except Exception as e:
                        self.root.after(0, lambda err=str(e): self._log(f"Retry failed: {err}", "error"))

                    if retry_ok:
                        missing.discard(fname_r)
                        downloaded += 1
                        self.root.after(0, lambda tn=txn_r: self._log(f"✓ Retry OK: {tn}", "success"))

                    ri += 1
                    pri += 1

            actual_files = {f for f in os.listdir(dest_folder) if f.endswith(".xlsx")} if os.path.isdir(dest_folder) else set()
            still_missing = expected_files - actual_files
            if still_missing:
                self.root.after(0, lambda m=len(still_missing), t=len(expected_files): self._log(
                    f"STILL MISSING {m}/{t} after retry — manual check needed", "error"))
                for mf in sorted(still_missing):
                    self.root.after(0, lambda f=mf, st=safe_to_txn: self._log(
                        f"  FAILED: {st.get(f, f)}", "error"))
            else:
                self.root.after(0, lambda t=len(expected_files): self._log(
                    f"Verified: all {t} files present", "success"))

        if row_index_data:
            try:
                os.makedirs(dest_folder, exist_ok=True)
                index_path = os.path.join(dest_folder, "index.json")
                # Year mode writes three passes (year + Dec/Jan buffers) into
                # the same dest_folder; opening "w" each time would overwrite
                # previous passes and lose every TXN they captured. Merge with
                # any existing index.json instead, keyed by safe TXN. When the
                # same TXN appears in multiple passes, prefer non-empty fields.
                existing = []
                if os.path.isfile(index_path):
                    try:
                        with open(index_path, "r", encoding="utf-8") as f:
                            existing = json.load(f) or []
                    except Exception:
                        existing = []
                merged = {}
                for entry in existing:
                    key = entry.get("safe") or entry.get("txn")
                    if key:
                        merged[key] = dict(entry)
                for entry in row_index_data:
                    key = entry.get("safe") or entry.get("txn")
                    if not key:
                        continue
                    if key not in merged:
                        merged[key] = dict(entry)
                    else:
                        cur = merged[key]
                        for field in ("taxPeriod", "dos", "txn", "status", "statusCode"):
                            if not cur.get(field) and entry.get(field):
                                cur[field] = entry[field]
                merged_list = list(merged.values())
                with open(index_path, "w", encoding="utf-8") as f:
                    json.dump(merged_list, f, indent=2, ensure_ascii=False)
                added = max(0, len(merged_list) - len(existing))
                self.root.after(0, lambda n=len(merged_list), a=added, p=index_path: self._log(
                    f"Wrote index ({n} rows total, {a} new this pass): {p}", "info"))
            except Exception as e:
                self.root.after(0, lambda err=str(e): self._log(
                    f"Index write failed: {err}", "warning"))

        return downloaded, skipped, display_total

    # ── Combine Files (pure Python + openpyxl — no Excel/VBScript needed) ───────

    def _combine_files(self, root_dir):
        from openpyxl import Workbook, load_workbook
        from openpyxl.styles import Font, PatternFill, Alignment
        from openpyxl.utils import get_column_letter

        combined_path = os.path.join(root_dir, "ExciseTax_Combined.xlsx")
        self.root.after(0, lambda: self._log("Combining files...", "accent"))

        def _clean_value(val):
            """Convert numeric strings to numbers, preserve leading-zero strings."""
            if not isinstance(val, str):
                return val
            if any(c.isalpha() for c in val):
                return val
            cleaned = "".join(c for c in val if c.isdigit() or c in ".,-")
            cleaned = cleaned.replace(",", "")
            if not cleaned:
                return val
            try:
                if val.lstrip().startswith("0") and len(val.strip()) > 1 and "." not in val:
                    return cleaned  # preserve as string but strip non-numeric chars (matches VBA)
                return float(cleaned) if "." in cleaned else int(cleaned)
            except ValueError:
                return val

        wb_out = Workbook()
        wb_out.remove(wb_out.active)   # we add per-declaration sheets explicitly

        total_rows_written = 0

        # One sheet per declaration type. Each sheet's column union is local to
        # that declaration, so EX201_ML and EX203_ML never share a header row
        # and cross-declaration column-position drift is impossible by design.
        FIXED_COLS = ["Month", "FileName", "SheetName", "TaxPeriod", "DateOfSubmission", "Status"]
        # Bucket: decl_key -> {
        #   "sheet_name": str,
        #   "rows":       [ {"fixed": [...], "src": {hdr: val}} ],
        #   "headers":    [ ordered list of source headers seen ],
        #   "seen":       { set of headers seen },
        # }
        decl_buckets = {}

        index_cache = {}

        def _load_index(folder_path):
            if folder_path in index_cache:
                return index_cache[folder_path]
            mapping = {}
            idx_path = os.path.join(folder_path, "index.json")
            if os.path.isfile(idx_path):
                try:
                    with open(idx_path, "r", encoding="utf-8") as f:
                        for entry in json.load(f):
                            key = entry.get("safe") or entry.get("txn")
                            if key:
                                mapping[key] = (
                                    entry.get("taxPeriod", ""),
                                    entry.get("dos", ""),
                                    entry.get("status", ""),
                                )
                except Exception as e:
                    self.root.after(0, lambda p=idx_path, err=str(e): self._log(
                        f"Index read failed for {p}: {err}", "warning"))
            index_cache[folder_path] = mapping
            return mapping

        seen_file_keys = set()
        skipped_dups = 0
        for decl_key, (_, _, folder_name) in PANEL_MAP.items():
            decl_dir = os.path.join(root_dir, folder_name)
            if not os.path.isdir(decl_dir):
                continue
            # Walk all subfolders (month subfolders like "january 2025")
            xlsx_files = []
            for dirpath, _, filenames in os.walk(decl_dir):
                for f in sorted(filenames):
                    if f.endswith(".xlsx") and not f.startswith("~$"):
                        xlsx_files.append(os.path.join(dirpath, f))
            xlsx_files.sort()
            for fpath in xlsx_files:
                fname = os.path.basename(fpath)
                fn_clean = os.path.splitext(fname)[0]
                # Strip "_dup" suffix for both the dedup key AND the index
                # lookup — _dup.xlsx files inherit the base TXN's TaxPeriod /
                # DateOfSubmission from index.json. Without this, _dup rows
                # land in the combined report with empty period columns and
                # an empty tax_period would make their dedup key differ from
                # the original, surviving as a ghost duplicate row.
                dedup_id = fn_clean[:-4] if fn_clean.endswith("_dup") else fn_clean
                idx_map = _load_index(os.path.dirname(fpath))
                tax_period, dos_val, status_val = idx_map.get(dedup_id, ("", "", ""))
                # Dedup keyed on Tax Period so the same TXN can legitimately
                # appear under two periods (rare, but cheaper to allow than block).
                file_key = (folder_name, dedup_id, tax_period or "")
                if file_key in seen_file_keys:
                    skipped_dups += 1
                    self.root.after(0, lambda fn=fname, fld=folder_name, tp=tax_period: self._log(
                        f"Dedup: {fn} (TaxPeriod={tp!r}) already combined for {fld} — skipping", "warning"))
                    continue
                seen_file_keys.add(file_key)
                # Month column reflects Tax Period when known. The DOS-search folder
                # name is the fallback only — preserved on disk, but not the truth
                # downstream consumers should index on.
                search_month_label = os.path.basename(os.path.dirname(fpath)).title()
                month_label = tax_period if tax_period else search_month_label
                try:
                    wb_src = load_workbook(fpath, data_only=True)
                except Exception as e:
                    self.root.after(0, lambda p=fname, err=str(e): self._log(f"Skipping {p}: {err}", "warning"))
                    continue

                bucket = decl_buckets.setdefault(decl_key, {
                    "sheet_name": decl_key[:31],
                    "rows": [],
                    "headers": [],
                    "seen": set(),
                })
                for sheet in wb_src.sheetnames:
                    ws_src = wb_src[sheet]
                    rows = list(ws_src.iter_rows(values_only=True))
                    if not rows:
                        continue
                    src_headers = list(rows[0])
                    data_rows = rows[1:]

                    for h in src_headers:
                        if h is None:
                            continue
                        h_str = str(h).strip()
                        if not h_str or h_str in bucket["seen"]:
                            continue
                        bucket["seen"].add(h_str)
                        bucket["headers"].append(h_str)

                    fixed_row = [month_label, fn_clean, sheet, tax_period, dos_val, status_val]
                    for row in data_rows:
                        cleaned = [_clean_value(v) for v in row]
                        row_dict = {}
                        for h, v in zip(src_headers, cleaned):
                            if h is None:
                                continue
                            row_dict[str(h).strip()] = v
                        bucket["rows"].append({"fixed": fixed_row, "src": row_dict})
                        total_rows_written += 1

                wb_src.close()

        if not decl_buckets:
            self.root.after(0, lambda: self._log("No files to combine", "warning"))
            return

        # ── Per-sheet styling shared template ──
        header_font = Font(bold=True, color="FFFFFF")
        header_fill = PatternFill("solid", fgColor="8B1A2B")          # source-XLSX header (unchanged dark red)
        added_header_fill = PatternFill("solid", fgColor="B83D52")    # added columns header — slightly lighter red
        added_data_fill = PatternFill("solid", fgColor="FCE4E7")      # added columns data cells — very light pink
        header_align = Alignment(horizontal="center", vertical="center", wrap_text=True)

        n_fixed = len(FIXED_COLS)

        # Emit one sheet per declaration in PANEL_MAP order; format each as we go.
        for decl_key, (_, _, _) in PANEL_MAP.items():
            if decl_key not in decl_buckets:
                continue
            bucket = decl_buckets[decl_key]
            ws = wb_out.create_sheet(bucket["sheet_name"])
            ws.append(FIXED_COLS + bucket["headers"])
            for r in bucket["rows"]:
                ws.append(r["fixed"] + [r["src"].get(h, "") for h in bucket["headers"]])

            # Header row: lighter red for our added columns, original red for source columns
            for cell in ws[1]:
                cell.font = header_font
                cell.alignment = header_align
                cell.fill = added_header_fill if cell.column <= n_fixed else header_fill

            # Data cells: light pink tint on the added columns; source columns left plain
            for row in ws.iter_rows(min_row=2):
                for cell in row:
                    if cell.column <= n_fixed:
                        cell.fill = added_data_fill

            ws.freeze_panes = "A2"

            col_widths = {}
            for row in ws.iter_rows():
                for cell in row:
                    if cell.value is not None:
                        col = cell.column
                        col_widths[col] = max(col_widths.get(col, 0), min(len(str(cell.value)), 40))
            for col, width in col_widths.items():
                ws.column_dimensions[get_column_letter(col)].width = width + 2

        if skipped_dups:
            self.root.after(0, lambda n=skipped_dups: self._log(
                f"Dedup: {n} duplicate file(s) skipped during combine", "info"))
        self.root.after(0, lambda n=len(decl_buckets): self._log(
            f"Combined into {n} declaration sheet(s)", "info"))

        try:
            wb_out.save(combined_path)
            self.root.after(0, lambda p=combined_path, n=total_rows_written: self._log(
                f"Combined {n} rows → {p}", "success"))
            self.root.after(0, lambda p=combined_path: messagebox.showinfo(
                "Complete", f"All files combined into:\n{p}"))
        except Exception as e:
            self.root.after(0, lambda err=str(e): self._log(f"Save failed: {err}", "error"))

    # ── Cleanup ───────────────────────────────────────────────────────────────

    def _on_close(self):
        self.stop_requested = True
        self._pw_queue.put(None)  # shut down worker thread
        try:
            if self.pw_browser:
                self.pw_browser.close()
            if self.pw_instance:
                self.pw_instance.stop()
            if self._chrome_proc:
                self._chrome_proc.terminate()
        except Exception:
            pass
        self.root.destroy()


if __name__ == "__main__":
    try:
        ExciseScraperApp()
    except Exception as e:
        import traceback
        print("\n" + "="*60)
        print("ERROR — the app crashed before it could open:")
        print("="*60)
        traceback.print_exc()
        print("="*60)
        print("\nMost likely fix: run these commands in Command Prompt:")
        print("  pip install playwright openpyxl")
        input("\nPress Enter to close...")

// Paste this into Chrome DevTools console while on a declaration panel.
// Reports: panel ids, column headers, first-row binding context, Period/DOS columns.
(() => {
  function onScreen(el) {
    if (!el) return false;
    const r = el.getBoundingClientRect();
    return r.width > 0 && r.height > 0 && r.right >= 0 && r.left <= innerWidth;
  }

  // Find active panel
  const tables = Array.from(document.querySelectorAll('table[id*="-listUl"]')).filter(onScreen);
  let panel = null;
  for (const t of tables) {
    const dash = t.id.indexOf('--');
    if (dash < 0) continue;
    const prefix = t.id.substring(0, dash + 2);
    const search = Array.from(document.querySelectorAll('input[type="search"]'))
      .filter(el => el.id.startsWith(prefix) && onScreen(el))[0];
    const status = Array.from(document.querySelectorAll('input[id$="_combobox-inner"]'))
      .filter(el => el.id.startsWith(prefix) && onScreen(el))[0];
    if (search && status) {
      panel = {
        prefix,
        tableId: t.id,
        searchId: search.id.replace(/-I$/, ''),
        statusId: status.id.replace(/-inner$/, ''),
        url: location.hash
      };
      break;
    }
  }
  if (!panel) { console.log('NO_ACTIVE_PANEL'); return; }

  // Headers
  const table = document.getElementById(panel.tableId);
  const headerCells = Array.from(table.querySelectorAll('tr.sapMListTblHeader th'));
  const headers = headerCells.map(th => ({
    text: (th.innerText || '').trim(),
    column: th.getAttribute('data-sap-ui-column') || ''
  }));

  // SAP table + binding
  const sapTableId = panel.tableId.replace('-listUl', '');
  const sapTable = sap.ui.getCore().byId(sapTableId);
  const binding = sapTable && sapTable.getBinding && sapTable.getBinding('items');
  const bindingInfo = binding ? {
    length: binding.getLength && binding.getLength(),
    path: binding.getPath && binding.getPath(),
    modelName: sapTable.getBindingInfo('items').model || '<default>',
    hasFilter: typeof binding.filter === 'function'
  } : null;

  // First row binding context
  let firstRow = null;
  if (sapTable && sapTable.getItems) {
    const items = sapTable.getItems();
    if (items.length) {
      const ctx = items[0].getBindingContext(bindingInfo && bindingInfo.modelName !== '<default>' ? bindingInfo.modelName : undefined);
      if (ctx) firstRow = ctx.getObject();
    }
  }

  // First DOM row cell values per column
  const domRow = Array.from(table.querySelectorAll('tr')).find(r => r.querySelector('td'));
  const domCells = domRow ? Array.from(domRow.querySelectorAll('td')).map((td, i) => ({
    columnAttr: td.getAttribute('data-sap-ui-column') || '',
    header: headers[i] ? headers[i].text : '',
    text: (td.querySelector('span')?.innerText || td.innerText || '').trim()
  })) : [];

  const out = {
    panel,
    headers,
    bindingInfo,
    firstRowKeys: firstRow ? Object.keys(firstRow) : null,
    firstRow,
    firstDomRowCells: domCells,
    periodHeaderFound: headers.find(h => /excise tax period|tax period/i.test(h.text)) || null,
    dosHeaderFound: headers.find(h => /date of submission/i.test(h.text)) || null
  };
  console.log('=== PROBE ===');
  console.log(JSON.stringify(out, null, 2));
  window.__PROBE_OUT = out;
  return out;
})();

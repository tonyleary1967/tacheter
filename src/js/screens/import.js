/* Tacheter add-in: Import data screen - orders from a QuickBooks Online export, any delimited text file,
 * pasted cells or a selection in Excel. Source -> layout -> column mapping -> check -> import; past imports
 * can be undone. The engine is in import.js. */
window.T = window.T || {};
T.screens = T.screens || {};

(function (T) {
  'use strict';
  const { h } = T;
  const MAX_ROWS = 300;

  T.screens.import = {
    async mount(root, store) {
      let d = await T.loadOrderImportData(store);
      let log = await T.loadImportLog(store);
      let src = null;                 // { name, rows }
      let headerRow = 1, groups = false, parsed = null, checked = null;
      let mapId = '';
      let def = freshDef();
      let showAll = false, busy = false;
      const canOrders = T.can('orders', 'Edit'), canCustomers = T.can('entities', 'Edit');

      function freshDef() {
        const actual = d.RevStatus.rows.find(r => r.RepType === 'Actual');
        return { target: 'Orders', map: {}, refCols: [], dateFormat: 'auto', fixed: { Status: actual ? actual.Status : '', Version: '' },
          createCustomers: false, newCustomerType: '', aliases: { customer: {}, product: {} }, headerRow: null, groups: null };
      }

      const body = h('div.import');
      root.replaceChildren(
        h('p.lead', 'Bring orders in from a QuickBooks Online report, a CSV or text file, or cells in Excel. Nothing is written until you click Import, and an import can be undone.'),
        body);

      // ---------- reading the source ----------
      function useRows(name, rows, keepLayout) {
        src = { name, rows: rows.map(r => r.map(v => (v === undefined ? null : v))) };
        if (!keepLayout || !def.headerRow) headerRow = T.guessHeaderRow(src.rows); else headerRow = def.headerRow;
        groups = keepLayout && def.groups !== null ? def.groups : T.looksGrouped(src.rows, headerRow);
        reparse(!keepLayout);
      }
      function reparse(guess) {
        parsed = T.importRecords(src.rows, headerRow, groups);
        if (guess) {
          const g = T.guessOrderMapping(parsed.headers, groups && parsed.groupCount > 0);
          def.map = g.map; def.refCols = g.refCols;
        }
        recheck();
      }
      function recheck() {
        checked = src ? T.checkOrderImport(parsed.records, def, d) : null;
        render();
      }

      async function readFile(file) {
        if (!file) return;
        try {
          const text = await file.text();
          const p = T.parseDelimited(text);
          useRows(file.name, p.rows, !!mapId);
          T.toast(`Read ${p.rows.length} lines from ${file.name}`);
        } catch (e) { T.toast('Couldn’t read the file: ' + (e.message || e), 'bad'); }
      }
      async function readSelection() {
        try {
          const s = await store.readSelection();
          if (!s.values.length || s.values.length < 2) { T.toast('Select the report’s cells in Excel first (including the column headings)', 'bad'); return; }
          useRows(`Excel ${s.address}`, s.values, !!mapId);
          T.toast(`Read ${s.values.length} rows from ${s.address}`);
        } catch (e) { T.toast(e.message || String(e), 'bad'); }
      }
      function readPaste(text) {
        if (!text.trim()) { T.toast('Paste the cells first', 'bad'); return; }
        const p = T.parseDelimited(text);
        useRows('Pasted cells', p.rows, !!mapId);
      }

      // ---------- saved mappings ----------
      function applyMap(id) {
        mapId = id;
        const m = log.maps.find(x => x.id === id);
        def = m ? Object.assign(freshDef(), JSON.parse(JSON.stringify(m.def))) : freshDef();
        if (!def.aliases) def.aliases = { customer: {}, product: {} };
        if (src) { if (m && def.headerRow) headerRow = def.headerRow; if (m && def.groups !== null && def.groups !== undefined) groups = def.groups; reparse(!m); }
        else render();
      }
      async function saveMap(asNew) {
        const current = log.maps.find(m => m.id === mapId);
        const name = await T.askText('Name for this mapping', { title: 'Save mapping', ok: 'Save', value: current && !asNew ? current.name : (src ? src.name.replace(/\.[^.]+$/, '') : ''),
          validate: v => (log.maps.some(m => (asNew || m.id !== mapId) && m.name.toLowerCase() === v.toLowerCase()) ? 'A mapping already has that name' : null) });
        if (!name) return;
        try {
          const saved = Object.assign({}, def, { headerRow, groups });
          mapId = await T.saveImportMap(store, log.maps, asNew ? null : mapId || null, name, saved);
          log = await T.loadImportLog(store);
          T.toast(`Saved mapping ${name}`); render();
        } catch (e) { T.toast('Couldn’t save it: ' + (e.message || e), 'bad'); }
      }
      async function deleteMap() {
        const m = log.maps.find(x => x.id === mapId); if (!m) return;
        if (!(await T.confirmDelete(`the mapping "${m.name}"`))) return;
        try { await T.deleteImportMap(store, m.id); log = await T.loadImportLog(store); mapId = ''; T.toast('Mapping deleted'); render(); }
        catch (e) { T.toast('Couldn’t delete it: ' + (e.message || e), 'bad'); }
      }

      // ---------- import and undo ----------
      async function runImport() {
        const n = checked.counts.add + checked.counts.update;
        const extra = checked.newCustomers.length && def.createCustomers ? ` and create ${checked.newCustomers.length} customer${checked.newCustomers.length > 1 ? 's' : ''}` : '';
        const skipped = checked.counts.error ? ` ${checked.counts.error} row${checked.counts.error > 1 ? 's' : ''} with problems will be left out.` : '';
        if (!(await T.confirm(`Add ${checked.counts.add} and update ${checked.counts.update} order${n === 1 ? '' : 's'}${extra}?${skipped} You can undo the whole import afterwards.`, { title: 'Import', ok: 'Import' }))) return;
        busy = true; render();
        try {
          const r = await T.runOrderImport(store, checked, def, d, src.name);
          T.toast(`Import ${r.importId}: ${r.added} added, ${r.updated} updated${r.created ? `, ${r.created} customers created` : ''}`);
          d = await T.loadOrderImportData(store);
          log = await T.loadImportLog(store);
          busy = false; recheck();
        } catch (e) { busy = false; render(); T.toast('Import failed: ' + (e.message || e), 'bad'); }
      }
      async function undo(imp) {
        if (!(await T.confirm(`Undo import ${imp.ImportID} (${imp.Source})? Orders it added are removed, orders it changed are put back, and customers it created are removed if nothing else uses them. Edits made to those orders since will be lost.`, { title: 'Undo import', ok: 'Undo import', danger: true }))) return;
        try {
          const r = await T.undoImport(store, imp.ImportID);
          T.toast(`Undone: ${r.removed} removed, ${r.restored} put back${r.customers ? `, ${r.customers} customers removed` : ''}${r.keptCustomers ? ` (${r.keptCustomers} kept: now used elsewhere)` : ''}`);
          d = await T.loadOrderImportData(store);
          log = await T.loadImportLog(store);
          if (src) recheck(); else render();
        } catch (e) { T.toast('Couldn’t undo: ' + (e.message || e), 'bad'); }
      }

      // ---------- drawing ----------
      function render() {
        T.clear(body);
        body.append(...[sourceCard(), src ? layoutCard() : null, src ? mapCard() : null, src ? unknownCard() : null, src ? checkCard() : null, src ? actionBar() : null, historyCard()].filter(Boolean));
      }

      function sourceCard() {
        const file = h('input', { type: 'file', accept: '.csv,.txt,.tsv,text/csv,text/plain', hidden: true, onchange: ev => readFile(ev.target.files[0]) });
        const paste = h('textarea.paste', { rows: 4, placeholder: 'Copy the cells (with their headings) in Excel or another program, then paste here' });
        const pasteBox = h('div.paste-box', { hidden: true }, paste, h('button.small', { onclick: () => readPaste(paste.value) }, 'Use pasted cells'));
        return h('section.card',
          h('h3', '1. What to import'),
          h('div.toolbar',
            h('select', { 'aria-label': 'Import into', disabled: true }, h('option', 'Orders')),
            h('select', { 'aria-label': 'Saved mapping', onchange: ev => applyMap(ev.target.value) },
              h('option', { value: '' }, log.maps.length ? 'New mapping' : 'No saved mappings yet'),
              log.maps.map(m => h('option', { value: m.id, selected: m.id === mapId }, m.name)))),
          h('div.toolbar',
            h('button.primary.small', { onclick: () => file.click() }, 'Choose a file…'), file,
            store.isLive ? h('button.small', { onclick: readSelection, title: 'Open the report in Excel, select its cells including the headings, then click here' }, 'Use selected cells in Excel') : null,
            h('button.small', { onclick: () => { pasteBox.hidden = !pasteBox.hidden; if (!pasteBox.hidden) paste.focus(); } }, 'Paste cells')),
          pasteBox,
          h('p.hint', 'QuickBooks Online: Reports › Sales by Customer Detail (or Sales by Product/Service Detail), set the dates, then Export › Export to CSV or Excel. A CSV can be chosen here; an Excel export can be opened and its cells selected.'),
          src ? h('p.small', h('strong', src.name), ` · ${src.rows.length} lines read`) : null);
      }

      function layoutCard() {
        const shown = parsed.records.slice(0, 6);
        const cols = (groups && parsed.groupCount ? [T.GROUP_COLUMN] : []).concat(parsed.headers.filter(hd => parsed.records.some(r => r[hd] !== null && String(r[hd]).trim() !== '')));
        const cell = (r, c) => { const v = c === T.GROUP_COLUMN ? r._group : r[c]; return typeof v === 'number' && c.toLowerCase().includes('date') ? T.formatDate(v) : (v ?? ''); };
        return h('section.card',
          h('h3', '2. Layout'),
          h('div.grid2',
            h('div.field', h('label', { for: 'im_head' }, 'Column headings are on line'),
              h('input#im_head', { type: 'number', min: 1, max: src.rows.length, value: headerRow, onchange: ev => { headerRow = Math.max(1, Math.min(src.rows.length, +ev.target.value || 1)); reparse(!mapId); } }),
              h('span.hint', `Lines above it (report title, dates) are ignored. ${parsed.skipped ? parsed.skipped + ' total lines left out.' : ''}`)),
            h('div.field', h('label', { for: 'im_datefmt' }, 'Dates in the file'),
              h('select#im_datefmt', { onchange: ev => { def.dateFormat = ev.target.value; recheck(); } },
                T.DATE_FORMATS.map(([v, l]) => h('option', { value: v, selected: def.dateFormat === v }, v === 'auto' && checked ? `${l} (${checked.dateFormat === 'mdy' ? 'mm/dd' : 'dd/mm'})` : l)))),
            h('div.field.span2', h('label.check', h('input', { type: 'checkbox', checked: groups, onchange: ev => { groups = ev.target.checked; reparse(!mapId); } }),
              ' Lines with only a name are headings (e.g. the customer in a QuickBooks detail report)'),
              h('span.hint', groups ? `${parsed.groupCount} heading lines found; their text is the “${T.GROUP_COLUMN}” column.` : 'Off: every line below the headings is a record.'))),
          h('p.small.muted', `${parsed.records.length} records. The first few:`),
          h('div.scroll-x', h('table.data.preview', h('thead', h('tr', h('th', 'Line'), cols.map(c => h('th', c)))),
            h('tbody', shown.map(r => h('tr', h('td', String(r._line)), cols.map(c => h('td', String(cell(r, c))))))))));
      }

      function mapCard() {
        // only columns with something in them (QuickBooks has an empty first column beside the headings)
        const options = (groups && parsed.groupCount ? [T.GROUP_COLUMN] : []).concat(parsed.headers.filter(hd => parsed.records.some(r => r[hd] !== null && String(r[hd]).trim() !== '')));
        const fields = T.ORDER_IMPORT_FIELDS.map(f => h('div.field',
          h('label', { for: 'im_f_' + f.k }, f.label + (f.required ? ' *' : '')),
          h('select', { id: 'im_f_' + f.k, class: f.required && !def.map[f.k] ? 'invalid' : null, onchange: ev => { if (ev.target.value) def.map[f.k] = ev.target.value; else delete def.map[f.k]; recheck(); } },
            h('option', { value: '' }, f.required ? 'Choose a column…' : '— not in the file —'),
            options.map(o => h('option', { value: o, selected: def.map[f.k] === o }, o))),
          f.hint ? h('span.hint', f.hint) : null));
        const custTypes = d.EntityTypes.rows.filter(t => t.Relationship === 'Customer');
        return h('section.card',
          h('h3', '3. Match the columns'),
          h('div.grid2', fields),
          h('div.field.span2', h('span.label', 'Reference (to update these orders next time)'),
            h('div.chips', options.map(o => h('label.chip-check', h('input', { type: 'checkbox', checked: def.refCols.includes(o), onchange: ev => {
              def.refCols = ev.target.checked ? def.refCols.concat(o) : def.refCols.filter(x => x !== o); recheck(); } }), ' ' + o))),
            h('span.hint', def.refCols.length ? 'With the product added, this identifies each line. Importing the same lines again updates those orders instead of adding them twice.'
              : 'None chosen: every import adds new orders, so importing the same report twice would double them. In QuickBooks, choose Num (the invoice number).')),
          h('h3', 'For every imported order'),
          h('div.grid2',
            h('div.field', h('label', { for: 'im_status' }, 'Status *'),
              h('select#im_status', { class: def.fixed.Status ? null : 'invalid', onchange: ev => { def.fixed.Status = ev.target.value; recheck(); } },
                h('option', { value: '' }, 'Choose…'), d.RevStatus.rows.map(r => h('option', { value: r.Status, selected: def.fixed.Status === r.Status }, r.RepType ? `${r.Status} (${r.RepType})` : r.Status))),
              h('span.hint', 'Sets the scenario: QuickBooks sales are normally Actual')),
            h('div.field', h('label', { for: 'im_ver' }, 'Version'),
              h('input#im_ver', { value: def.fixed.Version || '', maxlength: 40, placeholder: 'Optional', onchange: ev => { def.fixed.Version = ev.target.value.trim(); recheck(); } }),
              h('span.hint', def.map.version ? 'Used where the Version column is blank' : 'Optional, e.g. FC Q3-26')),
            h('div.field.span2', h('label.check', h('input', { type: 'checkbox', checked: !!def.createCustomers, disabled: !canCustomers || null, onchange: ev => { def.createCustomers = ev.target.checked; recheck(); } }),
              ' Create customers that aren’t in Tacheter yet'),
              !canCustomers ? h('span.hint', 'Your role can’t add customers: match each new name to an existing customer instead.') : null),
            def.createCustomers ? h('div.field', h('label', { for: 'im_ctype' }, 'Type for new customers *'),
              h('select#im_ctype', { class: def.newCustomerType ? null : 'invalid', onchange: ev => { def.newCustomerType = ev.target.value; recheck(); } },
                h('option', { value: '' }, 'Choose…'), custTypes.map(t => h('option', { value: t.TypeID, selected: def.newCustomerType === t.TypeID }, t.Type))),
              h('span.hint', 'They also get the standard 30-day payment and GBP terms')) : null));
      }

      function unknownCard() {
        const u = checked.unknown;
        if (!u.customer.length && !u.product.length) return null;
        const pick = (kind, name, list, idKey) => {
          const key = name.trim().toLowerCase().replace(/\s+/g, ' ');
          return h('tr', h('td', name), h('td', h('select', { 'aria-label': 'Match for ' + name, onchange: ev => {
            if (ev.target.value) def.aliases[kind][key] = ev.target.value; else delete def.aliases[kind][key]; recheck(); } },
            h('option', { value: '' }, kind === 'customer' ? (def.createCustomers ? 'Create as a new customer' : 'Not matched (rows left out)') : 'Not matched (rows left out)'),
            list.map(x => h('option', { value: x[idKey] }, x.Name)))));
        };
        const customers = d.customers.slice().sort((a, b) => String(a.Name).localeCompare(String(b.Name)));
        const products = d.Products.rows.filter(p => p.Status !== 'Deleted').sort((a, b) => String(a.Name).localeCompare(String(b.Name)));
        return h('section.card',
          h('h3', '4. Names not found in Tacheter'),
          h('p.hint', 'Match each one to a Tacheter record. Matches are kept in the mapping when you save it, so next month they’re found by themselves.'),
          h('div.scroll-x', h('table.data.names',
            u.customer.length ? h('tbody', h('tr.group-row', h('th', { colspan: 2 }, `Customers (${u.customer.length})`)), u.customer.map(n => pick('customer', n, customers, 'EntityID'))) : null,
            u.product.length ? h('tbody', h('tr.group-row', h('th', { colspan: 2 }, `Products (${u.product.length})`)), u.product.map(n => pick('product', n, products, 'ProductID'))) : null)));
      }

      function checkCard() {
        const c = checked.counts;
        const rows = checked.rows.filter(r => showAll ? r.action !== 'skip' : r.action === 'error');
        const label = { add: 'New', update: 'Update', same: 'No change', error: 'Problem', skip: 'Skipped' };
        const cls = { add: 'customer', update: 'type', same: 'type', error: 'warn', skip: 'type' };
        return h('section.card',
          h('h3', `${unknownCard() ? 5 : 4}. Check`),
          h('div.stats',
            stat('New orders', c.add), stat('Updates', c.update), stat('Already up to date', c.same), stat('Problems', c.error, c.error > 0),
            checked.newCustomers.length && def.createCustomers ? stat('New customers', checked.newCustomers.length) : null,
            stat('Value', T.formatMoney(checked.rows.filter(r => r.action === 'add' || r.action === 'update').reduce((s, r) => s + (r.amount || 0), 0), 0))),
          h('div.segmented', h('button', { class: !showAll ? 'on' : null, onclick: () => { showAll = false; render(); } }, `Problems (${c.error})`),
            h('button', { class: showAll ? 'on' : null, onclick: () => { showAll = true; render(); } }, 'All rows')),
          rows.length ? h('div.scroll-x', h('table.data.check-rows',
            h('thead', h('tr', ['Line', '', 'Date', 'Customer', 'Product', 'Qty', 'Price', 'Reference', 'Notes'].map(t => h('th', t)))),
            h('tbody', rows.slice(0, MAX_ROWS).map(r => h('tr',
              h('td', String(r.line)), h('td', h('span.badge.' + cls[r.action], (r.values && r.values.Type === 'Return' && r.action !== 'error' ? 'Return · ' : '') + label[r.action])),
              h('td', r.values ? T.formatDate(r.values['Order Date']) : ''), h('td', r.customerName || ''), h('td', r.productName || ''),
              h('td', r.values ? String(r.values.Quantity ?? '') : ''), h('td', r.values && r.values['OR Sell Price'] !== null ? T.formatMoney(r.values['OR Sell Price']) : 'List price'),
              h('td', r.ref || ''),
              h('td.notes', r.messages.join('; ') || (r.action === 'update' ? 'Changes: ' + Object.keys(r.changes).join(', ') : (r.newCustomer ? 'New customer' : ''))))))))
            : h('p.empty.small', showAll ? 'No rows.' : 'No problems.'),
          rows.length > MAX_ROWS ? h('p.hint', `Showing the first ${MAX_ROWS} of ${rows.length}.`) : null);
      }
      const stat = (label, value, bad) => h('div.stat', h('span.stat-label', label), h('span.stat-value' + (bad ? '.neg' : ''), String(value)));

      function actionBar() {
        const n = checked.counts.add + checked.counts.update;
        const blocked = !canOrders ? 'Your role can’t change orders' : (def.createCustomers && checked.newCustomers.length && !def.newCustomerType ? 'Choose a type for new customers' : null);
        return h('div.action-bar',
          h('span.status' + (blocked ? '.bad' : ''), blocked || (n ? '' : 'Nothing to import yet')), h('span.spacer'),
          mapId ? h('button', { onclick: deleteMap, 'data-write': '' }, 'Delete mapping') : null,
          mapId ? h('button', { onclick: () => saveMap(true), 'data-write': '' }, 'Save as new mapping…') : null,
          h('button', { onclick: () => saveMap(false), 'data-write': '' }, mapId ? 'Save mapping' : 'Save mapping…'),
          h('button.primary', { onclick: runImport, disabled: busy || !n || !!blocked }, busy ? 'Importing…' : `Import ${n} order${n === 1 ? '' : 's'}`));
      }

      function historyCard() {
        if (!log.imports.length) return null;
        return h('section.card',
          h('h3', 'Previous imports'),
          h('div.scroll-x', h('table.data.imports',
            h('thead', h('tr', ['Import', 'When', 'By', 'From', 'Added', 'Updated', 'Customers', ''].map(t => h('th', t)))),
            h('tbody', log.imports.slice(0, 20).map(i => h('tr',
              h('td', i.ImportID), h('td', i.When || ''), h('td', i.User || ''), h('td', i.Source || ''),
              h('td', String(i.Added ?? '')), h('td', String(i.Updated ?? '')), h('td', String(i.Created ?? '')),
              h('td', String(i.Status || '').startsWith('Undone') ? h('span.muted.small', i.Status)
                : h('button.small', { onclick: () => undo(i), 'data-write': '', disabled: !canOrders || null }, 'Undo'))))))));
      }

      render();
      return { isDirty: () => false };
    }
  };
})(window.T);

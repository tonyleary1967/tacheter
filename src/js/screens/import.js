/* Antic add-in: Import data screen - every kind of business data (T.IMPORT_TARGETS), from a QuickBooks Online
 * export, an .xlsx or delimited text file, the Import sheets, pasted cells or a selection in Excel. Source -> layout -> column mapping ->
 * check -> import; past imports can be undone. The engine and the targets are in import.js. */
window.T = window.T || {};
T.screens = T.screens || {};

(function (T) {
  'use strict';
  const { h } = T;
  const MAX_ROWS = 300;
  const LAST_TARGET = 'tacheter.importTarget';

  T.screens.import = {
    async mount(root, store) {
      // only what this role can see (payroll stays hidden from anyone without it)
      const targets = T.importTargetList().filter(([, t]) => T.can(t.area, 'View'));
      let targetKey = (() => { try { return localStorage.getItem(LAST_TARGET) || 'Orders'; } catch (e) { return 'Orders'; } })();
      if (!targets.some(([k]) => k === targetKey)) targetKey = targets.some(([k]) => k === 'Orders') ? 'Orders' : (targets[0] || ['Orders'])[0];
      let target = T.IMPORT_TARGETS[targetKey];
      let d = await target.load(store);
      let log = await T.loadImportLog(store);
      let src = null;                 // { name, rows }
      let headerRow = 1, groups = false, parsed = null, checked = null;
      let mapId = '';
      let def = freshDef();
      let showAll = false, busy = false;
      const canCustomers = T.can('entities', 'Edit'), canTerms = T.can('terms', 'Edit');
      const canTarget = () => T.can(target.area, 'Edit');

      function freshDef() {
        return Object.assign({ target: targetKey, map: {}, refCols: [], dateFormat: 'auto', headerRow: null, groups: null }, target.fresh(d));
      }
      async function setTarget(key) {
        const wasCustom = !!target.custom;
        targetKey = key; target = T.IMPORT_TARGETS[key];
        if (!!target.custom !== wasCustom || (src && src.ownSheet)) src = null;   // an Import sheet belongs to one target
        try { localStorage.setItem(LAST_TARGET, key); } catch (e) { /* storage blocked */ }
        d = await target.load(store);
        mapId = ''; def = freshDef();
        if (src && !target.custom) reparse(true); else if (src) recheck(); else render();
      }

      const body = h('div.import');
      root.replaceChildren(
        h('p.lead', 'Bring in orders, customers and suppliers, products and whole product structures, accounts, commercial terms, overheads, payroll, funding and stock purchases from QuickBooks Online, an Excel, CSV or text file, or cells in Excel. Nothing is written until you click Import, and an import can be undone.'),
        body);

      // ---------- reading the source ----------
      function useTabs(name, tabs) { src = { name, tabs }; recheck(); }
      function useRows(name, rows, keepLayout, sheets, sheet) {
        if (target.custom) { useTabs(name, [{ name, rows }]); return; }
        src = { name, rows: rows.map(r => r.map(v => (v === undefined ? null : v))), sheets: sheets || null, sheet: sheet || null };
        if (!keepLayout || !def.headerRow) headerRow = T.guessHeaderRow(src.rows); else headerRow = def.headerRow;
        groups = keepLayout && def.groups !== null && def.groups !== undefined ? def.groups : (targetKey === 'Orders' && T.looksGrouped(src.rows, headerRow));
        reparse(!keepLayout);
      }
      function reparse(guess) {
        parsed = T.importRecords(src.rows, headerRow, groups);
        if (guess) {
          const g = target.guess(parsed.headers, groups && parsed.groupCount > 0);
          def.map = g.map; def.refCols = g.refCols;
        }
        recheck();
      }
      function recheck() {
        checked = !src ? null : target.custom ? T.checkStructureSource(src, def, d) : target.check(parsed.records, def, d);
        render();
      }

      async function readFiles(files) {
        files = [...(files || [])];
        if (!files.length) return;
        if (!target.custom) return readFile(files[0]);
        try {
          const tabs = [];
          for (const file of files) {
            if (/\.xlsx$/i.test(file.name)) tabs.push(...await T.readXlsx(await file.arrayBuffer()));
            else tabs.push({ name: file.name, rows: T.parseDelimited(await file.text()).rows });
          }
          useTabs(files.length === 1 ? files[0].name : `${files.length} files`, tabs);
          T.toast(`Read ${tabs.length} tab${tabs.length === 1 ? '' : 's'} from ${files.length === 1 ? files[0].name : files.length + ' files'}`);
        } catch (e) { T.toast('Couldn’t read the file: ' + (e.message || e), 'bad'); }
      }
      async function readImportSheets() {
        if (!target.custom) {
          try {
            const rows = await T.readImportSheet(store, targetKey);
            if (!rows) { T.toast('No filled-in Import sheet for this yet: add a blank one or export first', 'bad'); return; }
            useRows(`Import ${target.label} sheet`, rows, !!mapId);
            src.ownSheet = true;
            T.toast(`Read ${rows.length - 1} rows from the Import sheet`);
          } catch (e) { T.toast(e.message || String(e), 'bad'); }
          return;
        }
        try {
          const tabs = await T.readStructureSheets(store);
          if (!tabs) { T.toast('No filled-in Import sheets in this workbook yet: add the template or export first', 'bad'); return; }
          useTabs('Import sheets in this workbook', tabs);
          T.toast(`Read ${tabs.length} Import sheet${tabs.length === 1 ? '' : 's'}`);
        } catch (e) { T.toast(e.message || String(e), 'bad'); }
      }
      async function writeImportSheet(filled) {
        if (!(await T.confirm(`${filled ? `Put the ${target.many} in Antic now on a sheet called Import ${target.label}, ready to change and import back?` : `Add a sheet called Import ${target.label} with the column headings, ready to fill in?`} Anything already on that sheet is replaced.`, { title: 'Import sheet', ok: filled ? 'Export' : 'Add sheet' }))) return;
        try {
          const n = await T.writeImportSheet(store, targetKey, d, filled);
          T.toast(filled ? `Exported ${n} rows: change them, then Use the Import sheet` : 'Added the sheet: fill it in, then Use the Import sheet');
        } catch (e) { T.toast('Couldn’t write the Import sheet: ' + (e.message || e), 'bad'); }
      }
      async function writeImportSheets(filled) {
        if (filled && !(await T.confirm('Put every product, element, source, price break and bill of materials in Antic now on the Import sheets, ready to change and import back? What’s on the Import sheets now is replaced.', { title: 'Export to the Import sheets', ok: 'Export' }))) return;
        try {
          await T.writeStructureSheets(store, d, filled);
          T.toast(filled ? 'Exported to the Import sheets: change them, then Use the Import sheets' : 'Added the Import sheets (one per table): fill them in, then Use the Import sheets');
        } catch (e) { T.toast('Couldn’t write the Import sheets: ' + (e.message || e), 'bad'); }
      }
      async function readFile(file) {
        if (!file) return;
        try {
          if (/\.xlsx$/i.test(file.name)) {
            const sheets = (await T.readXlsx(await file.arrayBuffer())).filter(x => x.rows.filter(r => r.some(v => v !== null && v !== '')).length > 1);
            if (!sheets.length) throw new Error('it has no sheet with headings and data');
            const like = x => String(x).toLowerCase().replace(/^import /, '');
            const first = sheets.find(x => like(x.name) === like(target.label)) || sheets[0];
            useRows(file.name, first.rows, !!mapId, sheets, first.name);
            T.toast(`Read ${file.name}${sheets.length > 1 ? `, sheet ${first.name}` : ''}`);
            return;
          }
          if (/\.xls[mb]?$/i.test(file.name)) throw new Error('save it as .xlsx or CSV first');
          const t = await file.text();
          const p = T.parseDelimited(t);
          useRows(file.name, p.rows, !!mapId);
          T.toast(`Read ${p.rows.length} lines from ${file.name}`);
        } catch (e) { T.toast('Couldn’t read the file: ' + (e.message || e), 'bad'); }
      }
      async function readSelection() {
        try {
          const s = await store.readSelection();
          if (!s.values.length || s.values.length < 2) { T.toast('Select the cells in Excel first (including the column headings)', 'bad'); return; }
          useRows(`Excel ${s.address}`, s.values, !!mapId);
          T.toast(`Read ${s.values.length} rows from ${s.address}`);
        } catch (e) { T.toast(e.message || String(e), 'bad'); }
      }
      function readPaste(t) {
        if (!t.trim()) { T.toast('Paste the cells first', 'bad'); return; }
        const p = T.parseDelimited(t);
        useRows('Pasted cells', p.rows, !!mapId);
      }

      // ---------- saved mappings ----------
      const myMaps = () => log.maps.filter(m => m.target === targetKey);
      function applyMap(id) {
        mapId = id;
        const m = log.maps.find(x => x.id === id);
        def = m ? Object.assign(freshDef(), JSON.parse(JSON.stringify(m.def))) : freshDef();
        const fresh = target.fresh(d);
        def.aliases = Object.assign({}, fresh.aliases, def.aliases || {});
        def.fixed = Object.assign({}, fresh.fixed, def.fixed || {});
        if (target.custom) { if (src) recheck(); else render(); return; }
        if (src) { if (m && def.headerRow) headerRow = def.headerRow; if (m && def.groups !== null && def.groups !== undefined) groups = def.groups; reparse(!m); }
        else render();
      }
      async function saveMap(asNew) {
        const current = log.maps.find(m => m.id === mapId);
        const name = await T.askText('Name for this mapping', { title: 'Save mapping', ok: 'Save', value: current && !asNew ? current.name : (src ? src.name.replace(/\.[^.]+$/, '') : ''),
          validate: v => (log.maps.some(m => (asNew || m.id !== mapId) && m.name.toLowerCase() === v.toLowerCase()) ? 'A mapping already has that name' : null) });
        if (!name) return;
        try {
          const saved = Object.assign({}, def, { target: targetKey, headerRow, groups });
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
        if (T.licenceStops()) return;
        const c = checked.counts;
        const skipped = c.error ? ` ${c.error} row${c.error > 1 ? 's' : ''} with problems will be left out.` : '';
        if (!(await T.confirm(`Add ${c.add} and update ${c.update} ${c.add + c.update === 1 ? target.one : target.many}${target.created(checked, def)}?${c.remove ? ` ${c.remove} not in the file will be removed.` : ''}${skipped} You can undo the whole import afterwards.`, { title: 'Import', ok: 'Import' }))) return;
        busy = true; render();
        try {
          const r = await target.run(store, checked, def, d, src.name);
          T.toast(`Import ${r.importId}: ${r.added} added, ${r.updated} updated${r.created ? `, ${r.created} created` : ''}`);
          d = await target.load(store);
          log = await T.loadImportLog(store);
          busy = false; recheck();
        } catch (e) { busy = false; render(); T.toast('Import failed: ' + (e.message || e), 'bad'); }
      }
      async function undo(imp) {
        if (!(await T.confirm(`Undo import ${imp.ImportID} (${imp.Source})? What it added is removed and what it changed is put back. Customers, suppliers and terms it created are kept if something else now uses them. Edits made to those records since will be lost.`, { title: 'Undo import', ok: 'Undo import', danger: true }))) return;
        try {
          const r = await T.undoImport(store, imp.ImportID);
          T.toast(`Undone: ${r.removed} removed, ${r.restored} put back${r.kept ? ` (${r.kept} kept: now used elsewhere)` : ''}`);
          d = await target.load(store);
          log = await T.loadImportLog(store);
          if (src) recheck(); else render();
        } catch (e) { T.toast('Couldn’t undo: ' + (e.message || e), 'bad'); }
      }

      // ---------- drawing ----------
      function render() {
        T.clear(body);
        if (target.custom) {
          const cards = src && checked ? T.structureImportCards({ d, def, src, checked, recheck, render, store }) : { before: [], after: [] };
          body.append(...[sourceCard(), ...cards.before, src ? unknownCard() : null, ...cards.after, src ? actionBar() : null, historyCard()].filter(Boolean));
          return;
        }
        body.append(...[sourceCard(), src ? layoutCard() : null, src ? mapCard() : null, src ? unknownCard() : null, src ? checkCard() : null, src ? actionBar() : null, historyCard()].filter(Boolean));
      }

      function sourceCard() {
        const file = h('input', { type: 'file', accept: target.accept || '.xlsx,.csv,.txt,.tsv,text/csv,text/plain', multiple: target.multiFile || null, hidden: true, onchange: ev => readFiles(ev.target.files) });
        const paste = h('textarea.paste', { rows: 4, placeholder: 'Copy the cells (with their headings) in Excel or another program, then paste here' });
        const pasteBox = h('div.paste-box', { hidden: true }, paste, h('button.small', { onclick: () => readPaste(paste.value) }, 'Use pasted cells'));
        const maps = myMaps();
        return h('section.card',
          h('h3', '1. What to import'),
          h('div.toolbar',
            T.choiceList(targets.map(([k, t]) => [k, t.label]), targetKey, v => { if (v !== targetKey) setTarget(v); }, { label: 'Import into' }),
            h('select', { 'aria-label': 'Saved mapping', onchange: ev => applyMap(ev.target.value) },
              h('option', { value: '' }, maps.length ? 'New mapping' : 'No saved mappings yet'),
              maps.map(m => h('option', { value: m.id, selected: m.id === mapId }, m.name)))),
          h('div.toolbar',
            h('button.primary.small', { onclick: () => file.click() }, 'Choose a file…'), file,
            store.isLive ? h('button.small', { onclick: readSelection, title: 'Open the export in Excel, select its cells including the headings, then click here' }, 'Use selected cells in Excel') : null,
            h('button.small', { onclick: () => { pasteBox.hidden = !pasteBox.hidden; if (!pasteBox.hidden) paste.focus(); } }, 'Paste cells')),
          target.sheet && !store.online ? h('div.toolbar',
            h('button.small', { onclick: readImportSheets }, 'Use the Import sheet'),
            h('button.small', { onclick: () => writeImportSheet(false), 'data-write': '' }, 'Add a blank Import sheet'),
            h('button.small', { onclick: () => writeImportSheet(true), 'data-write': '' }, 'Export to an Import sheet')) : null,
          target.custom && !store.online ? h('div.toolbar',
            h('button.small', { onclick: readImportSheets, title: 'The Import sheets in this workbook, one per table' }, 'Use the Import sheets'),
            h('button.small', { onclick: () => writeImportSheets(false), 'data-write': '', title: 'Adds an empty Import sheet for each table, with the right column headings' }, 'Add blank Import sheets'),
            h('button.small', { onclick: () => writeImportSheets(true), 'data-write': '', title: 'Fills the Import sheets with what’s in Antic now, to change and import back' }, 'Export products to the Import sheets')) : null,
          pasteBox,
          h('p.hint', target.hint),
          src && src.sheets && src.sheets.length > 1 ? h('div.field', h('span.label', 'Sheet in the file'), T.choiceList(src.sheets.map(x => [x.name, x.name]), src.sheet, v => useRows(src.name, src.sheets.find(x => x.name === v).rows, !!mapId, src.sheets, v), { label: 'Sheet in the file' })) : null,
          !canTarget() ? h('p.status.bad', `Your role can’t change ${target.many}, so it can check a file but not import it.`) : null,
          src ? h('p.small', h('strong', src.name), src.tabs ? ` · ${src.tabs.length} tab${src.tabs.length === 1 ? '' : 's'} read` : ` · ${src.rows.length} lines read`) : null);
      }

      function layoutCard() {
        const shown = parsed.records.slice(0, 6);
        const cols = columnsWithData();
        const cell = (r, c) => { const v = c === T.GROUP_COLUMN ? r._group : r[c]; return typeof v === 'number' && c.toLowerCase().includes('date') ? T.formatDate(v) : (v ?? ''); };
        return h('section.card',
          h('h3', '2. Layout'),
          h('div.grid2',
            h('div.field', h('label', { for: 'im_head' }, 'Column headings are on line'),
              h('input#im_head', { type: 'number', min: 1, max: src.rows.length, value: headerRow, onchange: ev => { headerRow = Math.max(1, Math.min(src.rows.length, +ev.target.value || 1)); reparse(!mapId); } }),
              h('span.hint', `Lines above it (report title, dates) are ignored. ${parsed.skipped ? parsed.skipped + ' total lines left out.' : ''}`)),
            target.fields.some(f => f.k === 'date' || f.date) ? h('div.field', h('label', { for: 'im_datefmt' }, 'Dates in the file'),
              h('select#im_datefmt', { onchange: ev => { def.dateFormat = ev.target.value; recheck(); } },
                T.DATE_FORMATS.map(([v, l]) => h('option', { value: v, selected: def.dateFormat === v }, v === 'auto' && checked && checked.dateFormat ? `${l} (${checked.dateFormat === 'mdy' ? 'mm/dd' : 'dd/mm'})` : l)))) : null,
            h('div.field.span2', h('label.check', h('input', { type: 'checkbox', checked: groups, onchange: ev => { groups = ev.target.checked; reparse(!mapId); } }),
              ' Lines with only a name are headings (e.g. the customer in a QuickBooks detail report)'),
              h('span.hint', groups ? `${parsed.groupCount} heading lines found; their text is the “${T.GROUP_COLUMN}” column.` : 'Off: every line below the headings is a record.'))),
          h('p.small.muted', `${parsed.records.length} records. The first few:`),
          h('div.scroll-x', h('table.data.preview', h('thead', h('tr', h('th', 'Line'), cols.map(c => h('th', c)))),
            h('tbody', shown.map(r => h('tr', h('td', String(r._line)), cols.map(c => h('td', String(cell(r, c))))))))));
      }
      // only columns with something in them (QuickBooks has an empty first column beside the headings)
      const columnsWithData = () => (groups && parsed.groupCount ? [T.GROUP_COLUMN] : []).concat(parsed.headers.filter(hd => parsed.records.some(r => r[hd] !== null && String(r[hd]).trim() !== '')));

      function mapCard() {
        const options = columnsWithData();
        const fields = target.fields.map(f => h('div.field',
          h('label', { for: 'im_f_' + f.k }, f.label + (f.required ? ' *' : '')),
          h('select', { id: 'im_f_' + f.k, class: f.required && !def.map[f.k] ? 'invalid' : null, onchange: ev => { if (ev.target.value) def.map[f.k] = ev.target.value; else delete def.map[f.k]; recheck(); } },
            h('option', { value: '' }, f.required ? 'Choose a column…' : '— not in the file —'),
            options.map(o => h('option', { value: o, selected: def.map[f.k] === o }, o))),
          f.hint ? h('span.hint', f.hint) : null));
        return h('section.card',
          h('h3', '3. Match the columns'),
          h('div.grid2', fields),
          target.refs ? h('div.field.span2', h('span.label', 'Reference (to update these orders next time)'),
            h('div.chips', options.map(o => h('label.chip-check', h('input', { type: 'checkbox', checked: def.refCols.includes(o), onchange: ev => {
              def.refCols = ev.target.checked ? def.refCols.concat(o) : def.refCols.filter(x => x !== o); recheck(); } }), ' ' + o))),
            h('span.hint', def.refCols.length ? 'With the product added, this identifies each line. Importing the same lines again updates those orders instead of adding them twice.'
              : 'None chosen: every import adds new orders, so importing the same report twice would double them. In QuickBooks, choose Num (the invoice number).')) : null,
          ...fixedFields());
      }

      // the choices that apply to every imported record, per target
      function fixedFields() {
        const sel = (id, label, value, opts, onchange, hint, required) => h('div.field', h('label', { for: id }, label + (required ? ' *' : '')),
          h('select', { id, class: required && !value ? 'invalid' : null, onchange: ev => { onchange(ev.target.value); recheck(); } },
            required ? h('option', { value: '' }, 'Choose…') : null, opts.map(([v, l]) => h('option', { value: v, selected: value === v }, l))),
          hint ? h('span.hint', hint) : null);
        const check = (label, on, set, disabled, why) => h('div.field.span2', h('label.check', h('input', { type: 'checkbox', checked: !!on, disabled: disabled || null, onchange: ev => { set(ev.target.checked); recheck(); } }), ' ' + label),
          disabled && why ? h('span.hint', why) : null);
        const types = rel => d.EntityTypes.rows.filter(t => t.Relationship === rel).map(t => [t.TypeID, t.Type]);
        const f = def.fixed;
        if (target.choices) {   // the targets in import-data.js describe their own choices
          const items = target.choices(def, d, checked).filter(Boolean);
          if (!items.length) return [];
          return [h('h3', `For every imported ${target.one}`), h('div.grid2', items.map((c, i) => {
            const id = 'im_c' + i;
            if (c.check) return h('div.field.span2', h('label.check', h('input', { type: 'checkbox', checked: !!def[c.check], disabled: (c.needs && !T.can(c.needs, 'Edit')) || null, onchange: ev => { def[c.check] = ev.target.checked; recheck(); } }), ' ' + c.label),
              c.needs && !T.can(c.needs, 'Edit') ? h('span.hint', c.why) : c.hint ? h('span.hint', c.hint) : null);
            const box = c.top ? def : f, k = c.top || c.k, value = box[k] ?? '', put = v => { box[k] = v; recheck(); };
            const opts = c.required ? [['', 'Choose…']].concat(c.opts) : c.opts;
            return h('div.field', { class: c.required && !value ? 'needs' : null }, h('label', { for: id }, c.label + (c.required ? ' *' : '')),
              c.input ? h('input', { id, value, maxlength: 40, placeholder: c.placeholder || null, onchange: ev => put(ev.target.value.trim()) }) : T.choiceList(opts, value, put, { label: c.label }),
              c.hint ? h('span.hint', c.hint) : null);
          }))];
        }
        if (targetKey === 'Orders') {
          return [h('h3', 'For every imported order'), h('div.grid2',
            sel('im_status', 'Status', f.Status, d.RevStatus.rows.map(r => [r.Status, r.RepType ? `${r.Status} (${r.RepType})` : r.Status]), v => { f.Status = v; }, 'Sets the scenario: QuickBooks sales are normally Actual', true),
            h('div.field', h('label', { for: 'im_ver' }, 'Version'),
              h('input#im_ver', { value: f.Version || '', maxlength: 40, placeholder: 'Optional', onchange: ev => { f.Version = ev.target.value.trim(); recheck(); } }),
              h('span.hint', def.map.version ? 'Used where the Version column is blank' : 'Optional, e.g. FC Q3-26')),
            check('Create customers that aren’t in Antic yet', def.createCustomers, v => { def.createCustomers = v; }, !canCustomers, 'Your role can’t add customers: match each new name to an existing customer instead.'),
            def.createCustomers ? sel('im_ctype', 'Type for new customers', def.newCustomerType, types('Customer'), v => { def.newCustomerType = v; }, 'They also get the standard 30-day payment and GBP terms', true) : null)];
        }
        if (targetKey === 'Entities') {
          return [h('h3', 'For every imported record'), h('div.grid2',
            sel('im_rel', 'Import as', f.Relationship, [['Customer', 'Customers'], ['Supplier', 'Suppliers'], ['', 'The file says which (column above)']], v => { f.Relationship = v; }),
            sel('im_estatus', 'Status for new ones', f.Status, [['', '—']].concat(d.EntityStatus.rows.map(s => [s.Status, s.Status])), v => { f.Status = v; }),
            f.Relationship !== 'Supplier' ? sel('im_ctype', 'Type for new customers', f.CustomerType, types('Customer'), v => { f.CustomerType = v; }, def.map.type ? 'Where the Type column doesn’t match an Antic type' : null, true) : null,
            f.Relationship !== 'Customer' ? sel('im_stype', 'Type for new suppliers', f.SupplierType, types('Supplier'), v => { f.SupplierType = v; }, def.map.type ? 'Where the Type column doesn’t match an Antic type' : null, true) : null,
            check('Create payment and currency terms that aren’t in Antic yet (e.g. Net 45)', def.createTerms, v => { def.createTerms = v; }, !canTerms, 'Your role can’t add commercial terms: unmatched terms are left as they are.')),
          h('p.hint', 'New customers and suppliers get the file’s terms, and the standard 30-day payment and GBP terms where the file gives none. A name already in Antic is updated: its type, status and the terms the file gives.')];
        }
        // Products
        return [h('h3', 'For every imported product'), h('div.grid2',
          h('div.field', h('label', { for: 'im_margin' }, 'Default margin %'),
            h('input#im_margin', { value: f.Margin ?? '', inputmode: 'decimal', onchange: ev => { f.Margin = ev.target.value.trim(); recheck(); } }),
            h('span.hint', 'For new products with no margin, or no price and cost, in the file')),
          sel('im_etype', 'Element type for costs', f.ElementType, d.ElementTypes.rows.map(t => [t.Type, t.Type]), v => { f.ElementType = v; }, 'A product with a cost gets one element of this type', !!def.map.cost),
          sel('im_cur', 'Cost currency', f.Currency, d.Fx.rows.map(x => [x.Currency, x.Currency]), v => { f.Currency = v; }, def.map.currency ? 'Where the Currency column is blank' : null),
          check('Create suppliers that aren’t in Antic yet', def.createSuppliers, v => { def.createSuppliers = v; }, !canCustomers, 'Your role can’t add suppliers: match each name to an existing supplier, or leave it blank.'),
          def.createSuppliers ? sel('im_stype', 'Type for new suppliers', def.newSupplierType, types('Supplier'), v => { def.newSupplierType = v; }, 'They also get the standard 30-day payment and GBP terms', true) : null)];
      }

      function unknownCard() {
        const u = checked.unknown || {};
        const kinds = target.unknownKinds.filter(k => (u[k.kind] || []).length);
        if (!kinds.length) return null;
        const pick = (k, name) => {
          const key = name.trim().toLowerCase().replace(/\s+/g, ' ');
          const list = k.list(d).slice().sort((a, b) => String(a.Name).localeCompare(String(b.Name)));
          def.aliases[k.kind] = def.aliases[k.kind] || {};
          return h('tr', h('td', name), h('td', T.choiceList([['', (k.create && k.create(def)) || k.none || 'Not matched (rows left out)']].concat(list.map(x => [x[k.idKey], k.kind === 'product' ? T.productLabel(x) : x.Name])),
            def.aliases[k.kind][key] || '', v => { if (v) def.aliases[k.kind][key] = v; else delete def.aliases[k.kind][key]; recheck(); }, { label: 'Match for ' + name })));
        };
        return h('section.card',
          h('h3', '4. Names not found in Antic'),
          h('p.hint', 'Match each one to an Antic record. Matches are kept in the mapping when you save it, so next time they’re found by themselves.'),
          h('div.scroll-x', h('table.data.names',
            kinds.map(k => h('tbody', h('tr.group-row', h('th', { colspan: 2 }, `${k.title} (${u[k.kind].length})`)), u[k.kind].map(n => pick(k, n)))))));
      }

      function checkCard() {
        const rows = checked.rows.filter(r => showAll ? r.action !== 'skip' || (r.notes || []).length : r.action === 'error');
        const label = { add: 'New', update: 'Update', same: 'No change', error: 'Problem', skip: 'Left out', remove: 'Remove' };
        const cls = { add: 'customer', update: 'type', same: 'type', error: 'warn', skip: 'type', remove: 'warn' };
        const notes = r => r.messages.join('; ') || [r.action === 'update' && r.changes && Object.keys(r.changes).length ? 'Changes: ' + Object.keys(r.changes).join(', ') : '', ...(r.notes || [])].filter(Boolean).join('; ');
        return h('section.card',
          h('h3', `${unknownCard() ? 5 : 4}. Check`),
          h('div.stats', target.stats(checked, def).filter(Boolean).map(([l, v, bad]) => stat(l, v, bad && v > 0))),
          h('div.segmented', h('button', { class: !showAll ? 'on' : null, onclick: () => { showAll = false; render(); } }, `Problems (${checked.counts.error})`),
            h('button', { class: showAll ? 'on' : null, onclick: () => { showAll = true; render(); } }, 'All rows')),
          rows.length ? h('div.scroll-x', h('table.data.check-rows',
            h('thead', h('tr', ['Line', ''].concat(target.columns.map(c => c[0]), ['Notes']).map(t => h('th', t)))),
            h('tbody', rows.slice(0, MAX_ROWS).map(r => h('tr',
              h('td', String(r.line)), h('td', h('span.badge.' + cls[r.action], (target.badge ? target.badge(r) : '') + label[r.action])),
              target.columns.map(c => h('td', r.action === 'skip' && !r.name ? '' : String(c[1](r)))),
              h('td.notes', notes(r)))))))
            : h('p.empty.small', showAll ? 'No rows.' : 'No problems.'),
          rows.length > MAX_ROWS ? h('p.hint', `Showing the first ${MAX_ROWS} of ${rows.length}.`) : null);
      }
      const stat = (label, value, bad) => h('div.stat', h('span.stat-label', label), h('span.stat-value' + (bad ? '.neg' : ''), String(value)));

      function blockedReason() {
        if (!canTarget()) return `Your role can’t change ${target.many}`;
        const missing = target.choices && target.choices(def, d, checked).find(c => c && c.required && !(c.top ? def[c.top] : def.fixed[c.k]));
        if (missing) return `Choose: ${missing.label.toLowerCase()}`;
        if (targetKey === 'Orders' && def.createCustomers && checked.newCustomers.length && !def.newCustomerType) return 'Choose a type for new customers';
        if ((targetKey === 'Products' || targetKey === 'Structure') && def.createSuppliers && checked.newSuppliers.length && !def.newSupplierType) return 'Choose a type for new suppliers';
        return null;
      }
      function actionBar() {
        const n = checked.counts.add + checked.counts.update + (checked.counts.remove || 0);
        const blocked = blockedReason();
        return h('div.action-bar',
          h('span.status' + (blocked ? '.bad' : ''), blocked || (n ? '' : 'Nothing to import yet')), h('span.spacer'),
          mapId ? h('button', { onclick: deleteMap, 'data-write': '' }, 'Delete mapping') : null,
          mapId ? h('button', { onclick: () => saveMap(true), 'data-write': '' }, 'Save as new mapping…') : null,
          h('button', { onclick: () => saveMap(false), 'data-write': '' }, mapId ? 'Save mapping' : 'Save mapping…'),
          h('button.primary', { onclick: runImport, disabled: busy || !n || !!blocked }, busy ? 'Importing…' : `Import ${n} ${n === 1 ? target.one : target.many}`));
      }

      function historyCard() {
        if (!log.imports.length) return null;
        const what = k => (T.IMPORT_TARGETS[k] ? T.IMPORT_TARGETS[k].label : k || '');
        const canUndo = i => T.can((T.IMPORT_TARGETS[i.Target] || T.IMPORT_TARGETS.Orders).area, 'Edit');
        return h('section.card',
          h('h3', 'Previous imports'),
          h('div.scroll-x', h('table.data.imports',
            h('thead', h('tr', ['Import', 'When', 'By', 'Into', 'From', 'Added', 'Updated', 'Created', ''].map(t => h('th', t)))),
            h('tbody', log.imports.slice(0, 20).map(i => h('tr',
              h('td', i.ImportID), h('td', i.When || ''), h('td', i.User || ''), h('td', what(i.Target)), h('td', i.Source || ''),
              h('td', String(i.Added ?? '')), h('td', String(i.Updated ?? '')), h('td', String(i.Created ?? '')),
              h('td', String(i.Status || '').startsWith('Undone') ? h('span.muted.small', i.Status)
                : h('button.small', { onclick: () => undo(i), 'data-write': '', disabled: !canUndo(i) || null }, 'Undo'))))))));
      }

      render();
      return { isDirty: () => false };
    }
  };
})(window.T);

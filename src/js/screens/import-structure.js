/* Antic add-in: the Import screen's cards for a product structure (import-structure.js is the engine).
 * The Import screen (screens/import.js) calls T.structureImportCards(ctx) with ctx = { d, def, src, checked, recheck,
 * render, store }: tabs (what each tab is read as, and its columns), options, then (after the names not found) the
 * check, the cost preview and the variants. */
window.T = window.T || {};

(function (T) {
  'use strict';
  const { h } = T;
  const MAX_ROWS = 300;
  let view = { rows: 'problems', preview: 'flagged' };

  /** Reads, splits and checks a source { name, tabs } */
  T.checkStructureSource = function (src, def, d) {
    const read = T.readStructureTabs(src.tabs, def);
    const c = T.checkStructureImport(T.structurePack(read), def, d);
    c.read = read;
    return c;
  };

  T.structureImportCards = function (ctx) {
    const { d, def, checked } = ctx;
    const f = def.fixed;
    const set = fn => ev => { fn(ev.target.type === 'checkbox' ? ev.target.checked : ev.target.value); ctx.recheck(); };

    // ---------- 2. the tabs ----------
    const partOptions = [['', 'Leave out']].concat(T.STRUCT_PARTS.map(p => [p.key, p.label]), [['flat', 'One flat sheet (product × element × supplier)']]);
    const tabsCard = h('section.card',
      h('h3', '2. What’s in the file'),
      h('p.hint', checked.read.mode === 'flat' ? 'Read as one flat sheet: each row is a product, one of its elements and (optionally) a supplier and price break. Antic splits it into the tables below.'
        : 'Read as an import pack: each tab is one table. Change what a tab is read as, or its columns, if Antic guessed wrong.'),
      h('div.scroll-x', h('table.data',
        h('thead', h('tr', ['Tab', 'Read as', 'Rows', 'Columns used', 'Not used'].map(t => h('th', t)))),
        h('tbody', checked.read.tabs.map(t => h('tr',
          h('td', t.name),
          h('td', h('select', { 'aria-label': 'Read ' + t.name + ' as', onchange: ev => { def.tabParts = def.tabParts || {}; def.tabParts[t.key] = ev.target.value || '-'; if (def.tabMaps) delete def.tabMaps[t.key]; ctx.recheck(); } },
            partOptions.map(([v, l]) => h('option', { value: v, selected: (t.part || '') === v }, l)))),
          h('td', String(t.records.length)),
          h('td.small', Object.entries(t.map).map(([k, col]) => `${fieldLabel(t.part, k)} ← ${col}`).join('; ') || '—'),
          h('td.small.muted', t.unused.join(', ') || '')))))),
      ...checked.read.tabs.filter(t => t.part && t.part !== '-').map(t => columnsEditor(t, def, ctx)));

    // ---------- 3. options ----------
    const sel = (id, label, value, opts, onchange, hint) => h('div.field', h('label', { for: id }, label),
      h('select', { id, onchange: set(onchange) }, opts.map(([v, l]) => h('option', { value: v, selected: String(value ?? '') === String(v) }, l))), hint ? h('span.hint', hint) : null);
    const inp = (id, label, value, onchange, hint, attrs) => h('div.field', h('label', { for: id }, label),
      h('input', Object.assign({ id, value: value ?? '', inputmode: 'decimal', onchange: set(onchange) }, attrs || {})), hint ? h('span.hint', hint) : null);
    const supTypes = d.EntityTypes.rows.filter(t => t.Relationship === 'Supplier').map(t => [t.TypeID, t.Type]);
    const optionsCard = h('section.card',
      h('h3', '3. Choices'),
      h('div.grid2',
        sel('st_etype', 'Element type for new elements', f.ElementType, [['', '— none: the file must say —']].concat(d.ElementTypes.rows.filter(t => t.Type).map(t => [t.Type, t.Type])), v => { f.ElementType = v; }, 'Where the file gives no element type'),
        inp('st_margin', 'Default margin %', f.Margin, v => { f.Margin = v.trim(); }, 'For new products with no margin or sell price'),
        sel('st_cur', 'Currency for new products', f.Currency, d.Fx.rows.map(x => [x.Currency, x.Currency]), v => { f.Currency = v; }, 'Where the file gives none (variants always use their parent’s)'),
        sel('st_var', 'Variant lines in the file are', def.variantLines || 'full', [['full', 'Full lists: Antic keeps only the differences'], ['diff', 'Differences only: stored as given']], v => { def.variantLines = v; },
          'A variant is costed from its parent’s elements (times its pack size) plus its own lines'),
        inp('st_tol', 'Flag cost differences over (%)', def.tolerance ?? 2, v => { def.tolerance = v.trim(); }, 'Compared with the “Cost in source system” column, when the file has it'),
        h('div.field.span2', h('label.check', h('input', { type: 'checkbox', checked: !!def.createSuppliers, disabled: !T.can('entities', 'Edit') || null, onchange: set(v => { def.createSuppliers = v; }) }),
          ' Create suppliers that aren’t in Antic yet'), !T.can('entities', 'Edit') ? h('span.hint', 'Your role can’t add suppliers: match each name to an existing supplier instead.') : null),
        def.createSuppliers ? sel('st_stype', 'Type for new suppliers', def.newSupplierType, supTypes, v => { def.newSupplierType = v; }, 'They also get the standard 30-day payment and GBP terms') : null));

    // ---------- 5. check ----------
    const badge = { add: ['customer', 'New'], update: ['type', 'Update'], same: ['type', 'No change'], error: ['warn', 'Problem'], skip: ['type', 'Skipped'] };
    const shown = checked.rows.filter(r => view.rows === 'all' ? r.action !== 'skip' : view.rows === 'warnings' ? r.warn : r.action === 'error');
    const warnings = checked.rows.filter(r => r.warn).length;
    const stat = (label, value, bad) => h('div.stat', h('span.stat-label', label), h('span.stat-value' + (bad ? '.neg' : ''), String(value)));
    const checkCard = h('section.card',
      h('h3', `${checked.unknown.supplier.length || checked.unknown.element.length ? 5 : 4}. Check`),
      h('div.scroll-x', h('table.data.compact',
        h('thead', h('tr', ['', 'New', 'Updated', 'No change', 'Problems'].map(t => h('th', t)))),
        h('tbody', T.STRUCT_PARTS.filter(p => Object.values(checked.byPart[p.key]).some(Boolean)).map(p => {
          const c = checked.byPart[p.key];
          return h('tr', h('th', p.label), h('td', String(c.add)), h('td', String(c.update)), h('td', String(c.same)), h('td', { class: c.error ? 'neg' : null }, String(c.error)));
        })))),
      h('div.segmented',
        h('button', { class: view.rows === 'problems' ? 'on' : null, onclick: () => { view.rows = 'problems'; ctx.render(); } }, `Problems (${checked.counts.error})`),
        h('button', { class: view.rows === 'warnings' ? 'on' : null, onclick: () => { view.rows = 'warnings'; ctx.render(); } }, `Warnings (${warnings})`),
        h('button', { class: view.rows === 'all' ? 'on' : null, onclick: () => { view.rows = 'all'; ctx.render(); } }, 'All rows')),
      shown.length ? h('div.scroll-x', h('table.data.check-rows',
        h('thead', h('tr', ['Line', '', 'Table', 'Record', 'Notes'].map(t => h('th', t)))),
        h('tbody', shown.slice(0, MAX_ROWS).map(r => h('tr',
          h('td', r.line), h('td', h('span.badge.' + badge[r.action][0], badge[r.action][1])), h('td', r.table), h('td', r.label || ''),
          h('td.notes', r.messages.concat(r.notes).join('; ')))))))
        : h('p.empty.small', view.rows === 'problems' ? 'No problems.' : view.rows === 'warnings' ? 'No warnings.' : 'No rows.'),
      shown.length > MAX_ROWS ? h('p.hint', `Showing the first ${MAX_ROWS} of ${shown.length}.`) : null,
      h('p.hint', 'A product or source in the file gets exactly the file’s bill of materials or price breaks: lines that aren’t in the file are removed. Products and sources that aren’t in the file are left alone.'));

    // ---------- 6. cost preview ----------
    const pv = checked.preview;
    const flagged = pv.filter(p => p.flag || !p.complete);
    const list = view.preview === 'all' ? pv : flagged;
    const money = (v, cur) => (v === null || v === undefined ? '' : T.formatMoney(v, 4, cur));
    const pct = v => (v === null || v === undefined ? '' : `${(v * 100).toFixed(1)}%`);
    const columns = [['SKU', p => p.sku], ['Product', p => (p.variant ? '↳ ' : '') + p.name], ['Elements', p => String(p.lines)],
      ['Cost', p => (p.complete ? money(p.cost, p.currency) : 'Incomplete')], ['Lead (days)', p => (p.complete ? String(p.lead) : '')], ['Margin', p => pct(p.margin)],
      ['Sells at', p => money(p.ssp, p.currency)], ['Source system cost', p => money(p.fileCost, p.currency)], ['Difference', p => (p.diff === null || p.diff === undefined ? '' : pct(p.diff))],
      ['Notes', p => [!p.complete && p.missing.length ? 'No active source for ' + p.missing.join(', ') : '', !p.lines ? 'No elements' : '', p.priceSet ? 'Margin from the sell price' : ''].filter(Boolean).join('; ')]];
    const previewCard = pv.length ? h('section.card',
      h('div.card-head', h('h3', 'Cost preview'), T.outputButton ? T.outputButton(() => ({ title: 'Product structure import: cost preview', subtitle: ctx.src.name,
        blocks: [T.listBlock(list, columns)] }), { icon: true, title: 'Print or save this preview' }) : null),
      h('p.hint', `What Antic will work out for each product the import touches, from the file and what’s already in Antic: the landed cost (with any import duty) at each source’s first price break, using the dearest active source of each element. ${checked.flagged ? `${checked.flagged} differ from the source system by more than ${checked.tolerance}%.` : ''}`),
      h('div.stats', stat('Products', pv.length), stat('Cost incomplete', pv.filter(p => !p.complete).length, true), stat('Over the tolerance', checked.flagged, true)),
      h('div.segmented',
        h('button', { class: view.preview !== 'all' ? 'on' : null, onclick: () => { view.preview = 'flagged'; ctx.render(); } }, `To look at (${flagged.length})`),
        h('button', { class: view.preview === 'all' ? 'on' : null, onclick: () => { view.preview = 'all'; ctx.render(); } }, `All (${pv.length})`)),
      list.length ? h('div.scroll-x', h('table.data.check-rows',
        h('thead', h('tr', columns.map(c => h('th', c[0])))),
        h('tbody', list.slice(0, MAX_ROWS).map(p => h('tr', { class: p.flag || !p.complete ? 'warn-row' : null }, columns.map(c => h('td', c[1](p))))))))
        : h('p.empty.small', 'Nothing to look at: every cost is complete and within the tolerance.')) : null;

    // ---------- 7. variants ----------
    const variantsCard = checked.variants.length ? h('section.card',
      h('h3', 'Variants'),
      h('p.hint', 'Each variant keeps only the lines that differ from its parent (times its pack size). Its cost is the same either way.'),
      h('div.scroll-x', h('table.data.compact',
        h('thead', h('tr', ['SKU', 'Variant', 'Lines in the file', 'Kept', 'Parent elements not used (Qty 0)'].map(t => h('th', t)))),
        h('tbody', checked.variants.map(v => h('tr', h('td', v.sku || ''), h('td', v.name || ''), h('td', String(v.given)), h('td', String(v.kept)), h('td', v.unused ? String(v.unused) : ''))))))) : null;

    return { before: [tabsCard, optionsCard], after: [checkCard, previewCard, variantsCard].filter(Boolean) };
  };

  function fieldLabel(part, k) {
    const fields = part === 'flat' ? T.STRUCT_FLAT_FIELDS : (T.STRUCT_PART[part] || { fields: [] }).fields;
    return (fields.find(f => f.k === k) || { label: k }).label;
  }
  /** A tab's column choices, folded away until wanted */
  function columnsEditor(t, def, ctx) {
    const fields = t.part === 'flat' ? T.STRUCT_FLAT_FIELDS : T.STRUCT_PART[t.part].fields;
    const options = t.headers.filter(hd => t.records.some(r => r[hd] !== null && String(r[hd]).trim() !== ''));
    const missing = fields.filter(f => f.required && !t.map[f.k]);
    return h('details', { open: missing.length ? true : null },
      h('summary', `${t.name}: columns${missing.length ? ` (needed: ${missing.map(f => f.label).join(', ')})` : ''}`),
      h('div.grid2', fields.map(f => h('div.field',
        h('label', f.label + (f.required ? ' *' : '')),
        h('select', { class: f.required && !t.map[f.k] ? 'invalid' : null, onchange: ev => {
          def.tabMaps = def.tabMaps || {}; def.tabMaps[t.key] = Object.assign({}, t.map);
          if (ev.target.value) def.tabMaps[t.key][f.k] = ev.target.value; else delete def.tabMaps[t.key][f.k];
          ctx.recheck(); } },
          h('option', { value: '' }, f.required ? 'Choose a column…' : '— not in the file —'),
          options.map(o => h('option', { value: o, selected: t.map[f.k] === o }, o))),
        f.hint ? h('span.hint', f.hint) : null))));
  }
})(window.T);

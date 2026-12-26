/* Antic add-in: setting up a workbook from the template (template.js, made by tools/export-template.ps1).
 * In an empty workbook the panel offers this before sign-in, so a new business or entity gets its own
 * Antic file without blanking an existing one. Administration > Workbook set-up adds whatever is missing
 * from an existing file. Nothing that's already in the workbook is changed.
 * The panel's own tables (Users, Imports, Cases, Saved reports, Ledger and the report sheets) are made when first needed. */
window.T = window.T || {};
T.screens = T.screens || {};

(function (T) {
  'use strict';
  const { h } = T;
  const DASH = 'Model Parameters Dashboard';
  T.CORE_TABLES = ['Entities', 'Products', 'Orders'];
  // the template's optional starting lists
  T.SETUP_OPTIONS = [
    { k: 'accounts', label: 'Standard chart of accounts', text: () => { const a = tableSpec('Accounts'), g = tableSpec('AccountGroups'); return `${a.rows.length} accounts in ${g.rows.length} groups (salaries, rent, professional fees, travel…) - change them under Accounts & groups`; } },
    { k: 'terms', label: 'Standard commercial terms', text: () => tableSpec('CommercialTerms').rows.map(r => r[3]).join(' · ') },
    { k: 'types', label: 'Customer and supplier types', text: () => tableSpec('EntityTypes').rows.map(r => `${r[1]} (${String(r[2]).toLowerCase()})`).join(' · ') }
  ];
  const tableSpec = name => T.TEMPLATE.tables.find(t => t.name === name);

  /** Parts of V10/V11 workbooks that nothing uses any more (docs/cleanup-proposal.md, removed from V12 on 02/12/2026).
   *  Cells are only cleared while they still hold what's expected (when), so a reused cell is never touched. */
  T.OLD_PARTS = {
    sheets: ['Commentary'],
    names: ['Jan', 'Feb', 'Mar', 'Apr', 'May', 'Jun', 'Jul', 'Aug', 'Sep', 'Oct', 'Nov', 'Dec', 'Budget', 'LAUNCH', 'OpeningEqStock',
      '_PM_DAY', '_PM_MONTH', '_PM_ANNUAL', '_REPUNITS_BUDGET', '_Return', '_Sale', '_SPAOld', '_CPAOld', '_StartYear', '_RepMonth',
      '_Customers', '_Suppliers', '_CustType', '_SuppTypes', '_CTerms', '_CTType', '_Products', '_Elements', '_MatchedElements'],
    sheetNames: [['FX', '_CostTypes'], [DASH, 'Print_Area']],
    cells: [
      { s: DASH, a: 'B5:H5', when: ['B5', /^Start Year$/] },
      { s: DASH, a: 'B8:H9', when: ['B8', /^Report Month$/] },
      { s: 'FX', a: 'G4:G5', when: ['G5', /^=UNIQUE\(/] },
      { s: 'FX', a: 'B5', when: ['B5', /^=UNIQUE\(#REF!\)$/] },
      { s: 'FX', a: 'F5', when: ['F5', /^=UNIQUE\(Fx\[Currency\]\)$/] },
      { s: 'FX', a: 'J5', when: ['J5', /^=UNIQUE\(#REF!\)$/] },
      ...[['B', '_Customers'], ['C', '_Suppliers'], ['H', '_CustType'], ['I', '_SuppTypes'], ['L', '_CTerms'], ['N', '_CTType'],
        ['R', '_Products'], ['T', '_Elements'], ['W', '_MatchedElements']].map(([c, n]) => ({ s: 'Lists', a: `${c}4:${c}5`, when: [`${c}4`, new RegExp('^' + n + '$')] }))
    ]
  };
  /** The old parts this workbook still has: { sheets, names } (cells are checked when removing) */
  function oldPartsIn(inv) {
    const sheets = new Set(inv.sheets || []), names = new Set(inv.names || []);
    return { sheets: T.OLD_PARTS.sheets.filter(s => sheets.has(s)), names: T.OLD_PARTS.names.filter(n => names.has(n)) };
  }

  /** Which template tables and names the workbook lacks. blank: none of the main tables are there. */
  T.workbookStatus = async function (store) {
    if (!store.inventory || !T.TEMPLATE) return { missingTables: [], missingNames: [], blank: false, complete: true };
    const inv = await store.inventory();
    const have = new Set(inv.tables), names = new Set(inv.names);
    const missingTables = T.TEMPLATE.tables.filter(t => !have.has(t.name)).map(t => t.name);
    const missingNames = Object.keys(T.TEMPLATE.names).filter(n => !names.has(n));
    // tables that are there but have lost formulas or have unreadable headings
    let repairs = [];
    if (store.inspectTables) { try { repairs = await store.inspectTables(T.TEMPLATE.tables.filter(t => have.has(t.name))); } catch (e) { console.warn('Table check skipped', e); } }
    const old = oldPartsIn(inv);
    return { missingTables, missingNames, repairs, sheets: inv.sheets, blank: T.CORE_TABLES.every(n => !have.has(n)),
      oldParts: old.sheets.length || old.names.length ? old : null,
      complete: !missingTables.length && !missingNames.length && !repairs.length };
  };
  const noteText = note => String(note).replace(/Bold blue headers/g, 'Bold headers');

  /** Adds what's missing. opts: { leaveOut: ['accounts', ...], planStart, planEnd } (Excel serials). progress(text) */
  T.setupWorkbook = async function (store, opts, progress) {
    const tpl = T.TEMPLATE, say = progress || (() => {});
    const st = await T.workbookStatus(store);
    const leaveOut = new Set(opts.leaveOut || []);
    const todo = tpl.tables.filter(t => st.missingTables.includes(t.name));
    const haveSheets = new Set(st.sheets || []);
    const newSheets = tpl.sheets.filter(s => !haveSheets.has(s.name) && (todo.some(t => t.sheet === s.name) || tpl.cells.some(c => c.s === s.name)));
    const newSheetNames = new Set(newSheets.map(s => s.name));
    const isFormula = c => typeof c.v === 'string' && c.v.startsWith('=');
    const dates = { D4: opts.planStart, D6: opts.planEnd, D7: opts.planStart };
    const cells = tpl.cells.filter(c => newSheetNames.has(c.s)).map(c => (c.s === DASH && dates[c.a] ? Object.assign({}, c, { v: dates[c.a] }) : c));

    // 1. the new sheets, in the template's order, with their titles and labels
    for (const s of newSheets) {
      say(`Adding the ${s.name} sheet…`);
      const own = [];
      if (s.title) own.push({ s: s.name, a: 'B2', v: s.title, b: true, sz: 16 });
      if (s.note) own.push({ s: s.name, a: 'B3', v: noteText(s.note), i: true, fc: '#595959' });
      own.push(...cells.filter(c => c.s === s.name && !isFormula(c)));
      await store.writeCells(own.length ? own : [{ s: s.name, a: 'A1', v: '' }]);
    }
    // 2. the tables, with the starting rows of the reference lists
    let n = 0;
    for (const t of todo) {
      say(`Creating table ${++n} of ${todo.length}: ${t.name}…`);
      try { await store.buildTable(t, t.rows && !(t.optional && leaveOut.has(t.optional)) ? t.rows : []); }
      catch (e) { throw new Error(`table ${t.name} on ${t.sheet} (${t.at}): ${e.message || e}`); }
    }
    // 3a. the VAT settings: a workbook from before them gets the cells with their labels, then the names below
    if (!newSheetNames.has(DASH)) await T.ensureVat(store);
    // 3. the workbook names (parameters, drop-down lists, TERMVALUE)
    if (st.missingNames.length) {
      say('Adding the parameter and list names…');
      await store.ensureNames(Object.fromEntries(st.missingNames.map(k => [k, tpl.names[k]])));
    }
    // 3b. DefaultTerms and the newer term types: ElementSources' import duty columns read them
    if (T.ensureTermTables && (todo.length || (st.repairs || []).length)) { say('Adding the default terms table…'); await T.ensureTermTables(store); }
    // 3c. the Stock sheet: stock purchases, opening stock and price breaks (each source's old Q1–Q3 copied in once)
    if (T.ensureStockTables) { say('Adding the stock tables…'); try { await T.ensureStockTables(store); } catch (e) { console.warn('Stock tables not added', e); } }
    // 4. calculated columns and drop-downs, now everything they use exists
    n = 0;
    const failed = [];
    for (const t of todo) {
      say(`Adding calculations ${++n} of ${todo.length}: ${t.name}…`);
      failed.push(...((await store.finishTable(t)) || []));
    }
    // 4b. tables already here: lost formulas back, headings white
    const repairs = st.repairs || [];
    n = 0;
    // new columns first, in every table: an updated formula may use a column another table gains (Products[Currency])
    for (const r of repairs) {
      if (!(r.missingCols || []).length) continue;
      say(`Adding columns to ${r.name}…`);
      try { await store.ensureColumns(r.name, r.missingCols, r.calcCols); } catch (e) { failed.push(`${r.name}: couldn’t add ${r.missingCols.join(', ')} (${e.message || e})`); }
    }
    for (const r of repairs) {
      say(`Repairing ${++n} of ${repairs.length}: ${r.name}…`);
      failed.push(...((await store.repairTable(r.name, { formulas: r.gaps, headers: r.darkHeader })) || []));
    }
    if (repairs.some(r => r.darkHeader)) {
      // the sheet notes used to say "Bold blue headers"
      const sheets = [...new Set(repairs.filter(r => r.darkHeader).map(r => tableSpec(r.name).sheet))];
      try {
        const refs = sheets.map(s => `'${s}'!B3`);
        const notes = await store.readValues(refs);
        const fix = Object.fromEntries(refs.filter(k => /Bold blue headers/.test(String(notes[k] || ''))).map(k => [k, noteText(notes[k])]));
        if (Object.keys(fix).length) await store.writeValues(fix);
      } catch (e) { /* the note is cosmetic */ }
    }
    // 5. the list formulas and the Dashboard's calculated cells
    const formulas = cells.filter(isFormula);
    if (formulas.length) { say('Adding the lists…'); failed.push(...((await store.writeCells(formulas)) || [])); }
    for (const s of newSheets) if (s.widths) { try { await store.setWidths(s.name, s.widths); } catch (e) { /* widths are cosmetic */ } }
    if (newSheetNames.has(DASH) && store.activateSheet) { try { await store.activateSheet(DASH); } catch (e) { /* not important */ } }
    if (failed.length) console.warn('Set-up: not added', failed);
    say('Done');
    return { tables: todo.length, names: st.missingNames.length, sheets: newSheets.length, repaired: repairs.length, failed };
  };

  /** The set-up form, used on first run (resolves when done) and by the Workbook set-up screen */
  function setupForm(store, st, onDone) {
    const year = new Date().getFullYear();
    const start = T.dateToSerial(new Date(Date.UTC(year, 0, 1))), end = T.dateToSerial(new Date(Date.UTC(year + 1, 11, 31)));
    const startIn = h('input#su_start', { type: 'date', value: T.serialToIso(start) });
    const endIn = h('input#su_end', { type: 'date', value: T.serialToIso(end) });
    const optional = T.SETUP_OPTIONS.filter(o => T.TEMPLATE.tables.some(t => t.optional === o.k && st.missingTables.includes(t.name)));
    const boxes = optional.map(o => ({ o, box: h('input', { type: 'checkbox', checked: true }) }));
    const status = h('p.status');
    const onlyRepairs = !st.blank && !st.missingTables.length && !st.missingNames.length;
    const go = h('button.primary', { onclick: run }, st.blank ? 'Set up this workbook' : onlyRepairs ? 'Repair'
      : (st.repairs || []).length ? 'Add what’s missing and repair' : 'Add what’s missing');
    const needsDates = !st.sheets || !st.sheets.includes(DASH);
    async function run() {
      const s = T.isoToSerial(startIn.value), e = T.isoToSerial(endIn.value);
      if (needsDates && (s === null || e === null || e <= s)) { status.textContent = 'Choose a plan start and a later plan end'; status.className = 'status bad'; return; }
      go.disabled = true; status.className = 'status';
      try {
        const r = await T.setupWorkbook(store, { planStart: s, planEnd: e, leaveOut: boxes.filter(b => !b.box.checked).map(b => b.o.k) }, t => { status.textContent = t; });
        if (r.failed.length) {
          // the workbook works without these, but say so rather than hide it
          await T.confirm(`The workbook is set up, but ${r.failed.length} calculation${r.failed.length === 1 ? '' : 's'} or drop-down list${r.failed.length === 1 ? '' : 's'} couldn’t be added: ${r.failed.slice(0, 6).join('; ')}${r.failed.length > 6 ? '…' : ''}. Please tell your Antic support person.`, { title: 'Set-up finished with problems', ok: 'Carry on', cancel: 'Close' });
        } else if (r.tables) T.toast(`Workbook set up: ${r.tables} tables${r.sheets ? ` on ${r.sheets} sheets` : ''}${r.repaired ? `, ${r.repaired} repaired` : ''}`);
        else T.toast(`Workbook repaired: ${r.repaired} table${r.repaired === 1 ? '' : 's'}`);
        onDone(r);
      } catch (err) {
        console.error(err);
        go.disabled = false; status.className = 'status bad';
        status.textContent = 'Set-up stopped: ' + (err.message || err) + '. What was made is kept; click again to add the rest.';
      }
    }
    return h('div.setup',
      needsDates ? h('div.grid2',
        h('div.field', h('label', { for: 'su_start' }, 'Plan start'), startIn, h('span.hint', 'The first month the model covers')),
        h('div.field', h('label', { for: 'su_end' }, 'Plan end'), endIn, h('span.hint', 'Both can be changed later under Business parameters'))) : null,
      optional.length ? h('div.field.span2', h('span.label', 'Start with'),
        boxes.map(({ o, box }) => h('div.option', h('label.check', box, ' ' + o.label), h('span.hint', o.text())))) : null,
      h('div.toolbar', go), status);
  }

  /** First run in an empty workbook: offers set-up, resolves once it's done */
  T.firstRunSetup = function (main, store, st) {
    return new Promise(resolve => {
      main.append(h('section.card.setup-card',
        h('h2', 'Set up a new Antic workbook'),
        h('p', 'This workbook doesn’t have the Antic tables yet. Antic can add them now, empty, so you can start a new business or entity in its own file. Nothing else in the workbook is changed.'),
        h('p.small.muted', 'It adds the Model Parameters Dashboard and sheets for accounts, currencies, customers and suppliers, commercial terms, products, orders, overheads, payroll and funding, with their drop-down lists and calculations. You’ll then set up the first administrator.'),
        setupForm(store, st, () => resolve(true))));
    });
  }

  /** Card offering to remove the old V10/V11 parts; also says when the file is still a macro workbook (.xlsm) */
  function oldPartsCard(store, st, onDone) {
    const url = String((window.Office && Office.context && Office.context.document && Office.context.document.url) || '');
    const xlsm = /\.xlsm(\?|$)/i.test(url);
    const old = st.oldParts;
    if (!old && !xlsm) return null;
    const status = h('p.status');
    const list = old ? [old.sheets.length ? `the ${old.sheets.join(', ')} sheet` : null,
      old.names.length ? `${old.names.length} unused name${old.names.length === 1 ? '' : 's'}` : null,
      'unused rows on the Dashboard and unused lists on the Lists sheet'].filter(Boolean) : [];
    const go = old ? h('button.danger', { onclick: run }, 'Remove old parts') : null;
    async function run() {
      const ok = await T.confirm(`Remove ${list.join(', ')}? They're left over from the first versions of the workbook and nothing in Antic uses them. Your entries are not changed. To keep a copy first, save the workbook under another name.`,
        { title: 'Remove old parts', ok: 'Remove', cancel: 'Keep them' });
      if (!ok) return;
      go.disabled = true; status.className = 'status'; status.textContent = 'Removing…';
      try {
        const r = await store.removeOldParts(Object.assign({}, T.OLD_PARTS, { sheets: old.sheets, names: old.names }));
        T.toast(`Removed ${r.removed} old part${r.removed === 1 ? '' : 's'}`);
        onDone();
      } catch (err) {
        console.error(err); go.disabled = false; status.className = 'status bad';
        status.textContent = 'Couldn’t remove them: ' + (err.message || err);
      }
    }
    return h('section.card',
      h('h3', 'Left over from earlier versions'),
      old ? h('p', 'This workbook still has ' + list.join(', ') + '. Nothing uses them, so they can be removed.') : null,
      xlsm ? h('p.small', 'This file is a macro workbook (.xlsm). Antic doesn’t use macros, so you can drop the old ones: in Excel choose File → Save As (or Save a Copy) → Excel Workbook (.xlsx). The file then opens without a macro warning, on Windows, Mac and the web alike.') : null,
      old ? h('div.toolbar', { 'data-write': '' }, go) : null, status);
  }

  // ======================================================================= Administration > Workbook set-up
  T.screens.setup = {
    async mount(root, store) {
      async function draw() {
        const st = await T.workbookStatus(store);
        T.workbookState = st;
        const groups = {};
        for (const t of T.TEMPLATE.tables) (groups[t.sheet] = groups[t.sheet] || []).push(t.name);
        const repairs = st.repairs || [];
        const repairOf = nm => repairs.find(r => r.name === nm);
        const badge = nm => st.missingTables.includes(nm) ? h('span.badge.warn', 'Missing: ' + nm)
          : repairOf(nm) ? h('span.badge.warn', 'Repair: ' + nm) : h('span.badge.type', nm);
        const parts = [];
        if (st.missingTables.length || st.missingNames.length) parts.push(`missing ${st.missingTables.length} table${st.missingTables.length === 1 ? '' : 's'}, ${st.missingNames.length} name${st.missingNames.length === 1 ? '' : 's'}`);
        if (repairs.length) parts.push(`${repairs.length} table${repairs.length === 1 ? '' : 's'} to repair`);
        const what = parts.join('; ');
        root.replaceChildren(
          h('p.lead', 'Every Antic workbook has the same tables. This checks this one, adds anything missing (empty), puts back calculations that have gone from a table and makes column headings readable. Your entries are not changed.'),
          h('section.card',
            h('h3', st.complete ? 'This workbook is complete' : what.charAt(0).toUpperCase() + what.slice(1)),
            h('div.scroll-x', h('table.data.setup-check',
              h('thead', h('tr', h('th', 'Sheet'), h('th', 'Tables'))),
              h('tbody', Object.entries(groups).map(([sheet, names]) => h('tr', h('td', sheet), h('td', names.map(badge))))))),
            st.missingNames.length ? h('p.small.muted', 'Names missing: ' + st.missingNames.join(', ')) : null,
            repairs.length ? h('ul.small.muted', repairs.map(r => h('li', `${r.name}: ` + [
              (r.missingCols || []).length ? `new column${r.missingCols.length === 1 ? '' : 's'} to add: ${r.missingCols.join(', ')}` : null,
              r.gaps.some(g => !g.upd) ? `calculations missing in ${r.gaps.filter(g => !g.upd).map(g => g.n).join(', ')}` : null,
              r.gaps.some(g => g.upd) ? `calculations to update or add (currencies, variants, import duty) in ${r.gaps.filter(g => g.upd).map(g => g.n).join(', ')}` : null,
              r.darkHeader ? 'column headings hard to read' : null].filter(Boolean).join('; ')))) : null),
          st.complete ? h('p.hint', 'To start another business or entity, create a new blank workbook in Excel, open Antic in it and it will offer to set it up.')
            : h('section.card', h('h3', repairs.length && !st.missingTables.length && !st.missingNames.length ? 'Repair' : 'Add what’s missing'), h('div', { 'data-write': '' }, setupForm(store, st, () => draw()))),
          oldPartsCard(store, st, () => draw()));
      }
      await draw();
      return { isDirty: () => false };
    }
  };
})(window.T);

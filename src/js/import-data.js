/* Antic add-in: import targets for the rest of the business data - the accounts structure, commercial terms, the terms
 * of each customer and supplier, default terms, overheads, payroll, funding and stock purchases.
 * (Orders, customers and suppliers and products are in import.js; product structures in import-structure.js.)
 *
 * Each target's check() gives rows (as the other targets do) whose `ops` say what to write:
 *   { t: table, add: record } | { t: table, upd: { id, values, before } } | { t: table, del: row }
 * and `uses`: records several rows share (a new supplier or account group), written once if any good row needs them.
 * runPlan() writes the ops of every row without a problem, in table order, as one import that can be undone.
 * Rules shared by all: a blank cell leaves an existing value alone; the same file again changes nothing. */
window.T = window.T || {};

(function (T) {
  'use strict';
  const { startLog, finishLog, lookup, norm, same, importPct, fxCurrency, getter, filled, standardTerms } = T._imp;
  // text for a cell: never a formula
  const text = v => (filled(v) ? String(v).trim().replace(/^=+/, '').trim() : '');
  const SCENARIOS = ['Budget', 'Forecast', 'Actual'];
  const FREQS = ['Lump sum', 'Monthly', 'Quarterly', 'Annual'];
  const F = (k, label, guess, extra) => Object.assign({ k, label, guess: [label.toLowerCase()].concat(guess || []) }, extra || {});
  const codeKey = v => String(v ?? '').trim().toUpperCase();

  // ======================================================================= shared engine
  /** Tables in the order they're written, with their keys */
  const KEYS = { AccountGroups: 'GroupID', Accounts: 'AccountID', Entities: 'EntityID', CommercialTerms: 'TermID', TermParameters: 'TermParamID',
    EntityContracts: 'ContractTermID', DefaultTerms: 'DefaultTermID', Overheads: 'OverheadID', Employees: 'EmployeeID', Funding: 'FundingID', StockPurchases: 'PurchaseID' };

  async function loadData(store, tables, values) {
    const d = {};
    for (const n of new Set(tables.concat(['Fx']))) {
      try { Object.assign(d, await store.loadTables([n])); } catch (e) { d[n] = { columns: [], rows: [], missing: true }; }
    }
    d.values = await store.readValues(['ReportingCurrency'].concat(values || []));
    return prepare(d);
  }
  /** Lookups the checks share (the worked examples call it on plain tables) */
  function prepare(d) {
    d.values = d.values || {};
    d.base = d.values.ReportingCurrency || 'GBP';
    const rows = n => (d[n] ? d[n].rows : []);
    d.suppliers = rows('Entities').filter(e => e.Relationship === 'Supplier');
    d.supplierByName = new Map(d.suppliers.map(s => [norm(s.Name), s]));
    d.entityById = T.byKey(rows('Entities'), 'EntityID');
    d.accountById = T.byKey(rows('Accounts'), 'AccountID');
    const typeName = new Map(rows('TermTypes').map(t => [t.TermTypeID, t.TermType]));
    d.terms = rows('CommercialTerms').map(t => Object.assign({}, t, { kind: typeName.get(t.TermTypeID) || t.TermType || '' }));
    d.termById = T.byKey(d.terms, 'TermID');
    d.termByName = new Map(d.terms.map(t => [norm(t.Name), t]));
    return d;
  }
  T.prepareImportData = prepare;

  /** Hands out the next IDs of each table during one check */
  function idMaker(d) {
    const lists = {};
    return (table, fmt) => {
      const list = lists[table] || (lists[table] = d[table].rows.map(r => r[KEYS[table]]).filter(Boolean));
      const id = T.nextId(list, fmt.prefix, fmt.width); list.push(id); return id;
    };
  }
  const pick = (obj, values) => Object.fromEntries(Object.keys(values).map(k => [k, obj[k] ?? null]));
  const changed = (old, values) => Object.fromEntries(Object.entries(values).filter(([k, v]) => v !== null && v !== undefined && v !== '' && !same(old[k], v)));
  const newRow = rec => ({ line: rec._line, messages: [], notes: [], ops: [], uses: [], action: 'add' });
  const addOp = (t, rec) => ({ t, add: rec });
  const updOp = (t, old, values) => ({ t, upd: { id: old[KEYS[t]], values, before: pick(old, values) } });
  /** Updates a row's record: only what the file gives and that differs */
  function updateRow(row, table, old, values) {
    const ch = changed(old, values);
    row.id = old[KEYS[table]];
    if (Object.keys(ch).length) { row.ops.push(updOp(table, old, ch)); row.changes = Object.assign({}, row.changes, ch); row.action = 'update'; }
    else if (!row.ops.length) row.action = 'same';
  }
  function result(rows, extra) {
    const counts = { add: 0, update: 0, same: 0, skip: 0, error: 0, remove: 0 };
    for (const r of rows) { if (r.messages.length && r.action !== 'skip') r.action = 'error'; counts[r.action]++; }
    const uses = new Set(rows.filter(r => r.action === 'add' || r.action === 'update').flatMap(r => r.uses));
    return Object.assign({ rows, counts, shared: [...uses], newSuppliers: [...uses].filter(u => u.supplier).map(u => u.name), unknown: {} }, extra);
  }

  /** Reads the values of one record, noting what can't be read */
  function reader(rec, row, def, d, dateFormat) {
    const raw = getter(def.map || {});
    const get = k => raw(rec, k);
    return {
      get, has: k => filled(get(k)), text: (k, max) => text(get(k)).slice(0, max || 250),
      num(k, label, opts = {}) {
        if (!filled(get(k))) return null;
        const n = T.importNumber(get(k));
        if (n === null) { row.messages.push(`${label} “${text(get(k))}” isn’t a number`); return null; }
        if (opts.min !== undefined && n < opts.min) { row.messages.push(`${label} must be ${opts.min} or more`); return null; }
        if (opts.int && !Number.isInteger(n)) { row.messages.push(`${label} must be a whole number`); return null; }
        return n;
      },
      pct(k, label) {
        if (!filled(get(k))) return null;
        const n = importPct(get(k));
        if (n === null || n < 0 || n > 1) { row.messages.push(`${label} “${text(get(k))}” should be from 0% to 100%`); return null; }
        return +n.toFixed(8);
      },
      date(k, label) {
        if (!filled(get(k))) return null;
        const n = T.importDate(get(k), dateFormat);
        if (n === null) row.messages.push(`${label} “${text(get(k))}” isn’t a date`);
        return n;
      },
      currency(k) {
        if (!filled(get(k))) return null;
        const c = fxCurrency(d, get(k)) || (codeKey(get(k)) === codeKey(d.base) ? d.base : null);
        if (!c) row.messages.push(`Currency ${text(get(k))} is not in the Fx table`);
        return c;
      },
      choice(k, label, list, synonyms) {
        const v = text(get(k)); if (!v) return null;
        const hit = list.find(x => norm(x) === norm(v)) || (synonyms || []).filter(([re]) => re.test(v)).map(([, x]) => x).find(x => list.includes(x));
        if (!hit) row.messages.push(`${label} “${v}” should be ${list.slice(0, -1).join(', ')} or ${list[list.length - 1]}`);
        return hit || null;
      }
    };
  }
  const dateOrder = (records, def, keys) => {
    if (def.dateFormat && def.dateFormat !== 'auto') return def.dateFormat;
    const get = getter(def.map || {});
    return T.detectDateOrder(records.flatMap(r => keys.map(k => get(r, k))));
  };
  const scenarioWords = [[/^(act|actuals|paid|billed)/i, 'Actual'], [/^(fc|forecast|fcst)/i, 'Forecast'], [/^bud/i, 'Budget'], [/^(all|every|both)/i, 'All']];
  const freqWords = [[/^(once|one[- ]?off|single|lump)/i, 'Lump sum'], [/month/i, 'Monthly'], [/quarter/i, 'Quarterly'], [/(annual|year)/i, 'Annual']];
  const dateText = (a, b) => `${a ? T.formatDate(a) : ''}${b ? ' to ' + T.formatDate(b) : ''}`;

  /** The supplier a row names: an Antic one, a saved match, or a new one to create (added to row.uses) */
  function supplierFinder(def, d, nextId, unknown) {
    const made = new Map();
    return (name, row) => {
      if (!name) return null;
      const hit = lookup(d.supplierByName, (def.aliases || {}).supplier, name, id => d.entityById.get(id));
      if (hit) return hit;
      unknown.set(norm(name), name);
      if (!def.createSuppliers) { row.messages.push(`Supplier “${name}” isn’t in Antic`); return null; }
      if (!made.has(norm(name))) {
        const id = nextId('Entities', T.IDS.supplier);
        const ops = [addOp('Entities', { EntityID: id, Relationship: 'Supplier', Name: name.slice(0, 120), TypeID: def.newSupplierType || null, Status: null })];
        for (const t of standardTerms(d)) ops.push(addOp('EntityContracts', { ContractTermID: nextId('EntityContracts', T.IDS.contractTerm), EntityID: id, TermID: t }));
        made.set(norm(name), { supplier: true, name, ops, entity: { EntityID: id, Name: name } });
      }
      row.uses.push(made.get(norm(name))); row.notes.push('New supplier');
      return made.get(norm(name)).entity;
    };
  }
  /** An account by its code, "code name", name, or the last part of QuickBooks' Parent:Child */
  function accountFinder(accounts, aliases) {
    const byId = T.byKey(accounts, 'AccountID');
    const byCode = new Map(accounts.filter(a => filled(a.Code)).map(a => [codeKey(a.Code), a]));
    const byName = new Map(accounts.map(a => [norm(a.Name), a]));
    for (const a of accounts) if (filled(a.Code)) byName.set(norm(T.accountLabel(a)), a);
    return v => {
      const s = text(v); if (!s) return null;
      if (byCode.has(codeKey(s))) return byCode.get(codeKey(s));
      const hit = lookup(byName, aliases, s, id => byId.get(id)); if (hit) return hit;
      const m = s.split(':').pop().trim().match(/^([A-Za-z0-9.-]*\d[A-Za-z0-9.-]*)[\s·:-]+(.+)$/);   // "5000 Rent", "5000 - Rent"
      return m ? byCode.get(codeKey(m[1])) || byName.get(norm(m[2])) || null : null;
    };
  }
  /** Existing records by natural key; a key that repeats is matched in order (first with first, second with second) */
  function nthMatcher(rows, keyOf) {
    const m = new Map(), used = new Map();
    for (const r of rows) { const k = keyOf(r); if (!m.has(k)) m.set(k, []); m.get(k).push(r); }
    return k => { const n = used.get(k) || 0; used.set(k, n + 1); return (m.get(k) || [])[n] || null; };
  }
  /** Rows that remove what's in Antic for the same scenarios and versions but isn't in the file (when asked to).
   *  With a problem anywhere in the file nothing is removed: the missing record may be on the bad line. */
  function removals(rows, table, existing, groupOf, labelOf, strip) {
    if (rows.some(r => r.messages.length)) return { rows: [], held: true };
    const groups = new Set(rows.filter(r => r.group !== undefined && r.action !== 'skip').map(r => r.group));
    const kept = new Set(rows.map(r => r.id).filter(Boolean));
    return { rows: existing.filter(x => groups.has(groupOf(x)) && !kept.has(x[KEYS[table]])).map(x => ({ line: '—', messages: [], notes: ['Not in the file'], uses: [], action: 'remove', name: labelOf(x), detail: '', ops: [{ t: table, del: strip(x) }] })) };
  }
  /** A record without its calculated columns, to put back on undo */
  const stripper = t => { const f = new Set(t.formulaColumns || []); return r => Object.fromEntries(Object.entries(r).filter(([k]) => !f.has(k))); };

  async function runPlan(store, checked, def, d, source) {
    const L = await startLog(store);
    const good = checked.rows.filter(r => ['add', 'update', 'remove'].includes(r.action));
    const ops = checked.shared.flatMap(u => u.ops).concat(good.flatMap(r => r.ops));
    const c = checked.counts;
    const finish = () => finishLog(store, L, def.target, source, c.add, c.update + c.remove, checked.shared.length);
    try {
      for (const [t, key] of Object.entries(KEYS)) {
        const mine = ops.filter(o => o.t === t);
        const dels = [...new Map(mine.filter(o => o.del).map(o => [o.del[key], o.del])).values()];
        if (dels.length) { await store.deleteRows(t, key, dels.map(r => r[key])); for (const r of dels) L.log(t, r[key], 'Removed', r); }
        const ups = new Map();   // one update per record
        for (const { upd } of mine.filter(o => o.upd)) {
          const u = ups.get(upd.id);
          if (u) { Object.assign(u.values, upd.values); u.before = Object.assign({}, upd.before, u.before); } else ups.set(upd.id, { values: Object.assign({}, upd.values), before: upd.before });
        }
        if (ups.size) { await store.updateRows(t, key, [...ups].map(([id, u]) => ({ key: id, values: u.values }))); for (const [id, u] of ups) L.log(t, id, 'Updated', u.before); }
        const adds = mine.filter(o => o.add).map(o => o.add);
        if (adds.length) { await store.addRows(t, adds); for (const r of adds) L.log(t, r[key], 'Added'); }
      }
    } catch (e) {
      if (!L.changes.length) throw e;
      await finish();   // log what was written, so it can be undone
      throw new Error(`${e.message || e}. Part of the file was written: undo ${L.importId} below, then try again.`);
    }
    return finish();
  }

  const SUPPLIERS_KIND = { kind: 'supplier', title: 'Suppliers', idKey: 'EntityID', list: d => d.suppliers, create: def => (def.createSuppliers ? 'Create as a new supplier' : null), none: 'Not matched (rows left out)' };
  const accountsKind = { kind: 'account', title: 'Accounts', idKey: 'AccountID', list: d => d.Accounts.rows.map(a => ({ AccountID: a.AccountID, Name: T.accountLabel(a) })), none: 'Not matched (rows left out)' };
  const firstSupplierType = d => (d.EntityTypes.rows.find(t => t.Relationship === 'Supplier' && /overhead/i.test(t.Type)) || d.EntityTypes.rows.find(t => t.Relationship === 'Supplier') || {}).TypeID || '';
  const stdStats = c => [['New', c.counts.add], ['Updates', c.counts.update], ['Already up to date', c.counts.same], c.counts.remove ? ['To remove', c.counts.remove, true] : null, ['Problems', c.counts.error, true],
    c.counts.skip ? ['Left out', c.counts.skip] : null, c.newSuppliers.length ? ['New suppliers', c.newSuppliers.length] : null];
  const plural = (n, one, many) => `${n} ${n === 1 ? one : many || one + 's'}`;
  const stdCreated = c => (c.newSuppliers.length ? ` and create ${plural(c.newSuppliers.length, 'supplier')}` : '');
  const stdColumns = (name, detail) => [[name, r => r.name || ''], [detail || 'Details', r => r.detail || '']];

  /** Adds a target. cfg: tables, values, ensure(store), fields, check, fresh, choices(def, d, checked), exportRows(d), … */
  function target(key, cfg) {
    T.IMPORT_TARGETS[key] = Object.assign({
      guess: headers => T.guessMapping(cfg.fields, headers),
      load: async store => {
        if (cfg.ensure) { try { await cfg.ensure(store); } catch (e) { console.warn('Import: columns not added', e); } }
        return loadData(store, cfg.tables, cfg.values);
      },
      run: runPlan, choices: () => [], unknownKinds: [], stats: stdStats, created: stdCreated, sheet: true
    }, cfg);
  }

  // ======================================================================= accounts structure
  // QuickBooks account types (and plain words) -> Antic P&L sections; null = not a cost account, so left out
  const SECTION_WORDS = [[/cost of (goods|sales)|^cogs|direct cost/i, 'Cost of sales'], [/other income/i, 'Other income'], [/payroll|wages|salar|staff/i, 'Payroll'], [/interest|financ|bank charge/i, 'Finance'],
    [/receivable|payable|^bank$|asset|liabilit|equity|credit card|^income$|^revenue$|^sales$|^turnover$|^cash/i, null], [/expense|overhead|operating|admin/i, 'Overheads']];
  const ACCOUNT_FIELDS = [
    F('name', 'Account', ['account name', 'name', 'full name', 'account full name', 'nominal account'], { required: true, hint: 'QuickBooks’ Parent:Child names use the last part' }),
    F('code', 'Nominal code', ['code', 'account code', 'account #', 'account no.', 'account number', 'number', 'nominal', 'nc'], { hint: 'Matched first; otherwise by name' }),
    F('group', 'Group', ['account group', 'detail type', 'category', 'parent account', 'sub type'], { hint: 'A new group is created with its P&L section' }),
    F('section', 'P&L section', ['section', 'type', 'account type', 'class'], { hint: 'Or a QuickBooks account type: Expenses, Cost of Goods Sold…' })
  ];
  function checkAccounts(records, def, d) {
    const fixed = def.fixed || {}, nextId = idMaker(d), sections = d.Sections.rows.map(s => s.Section);
    const byCode = new Map(d.Accounts.rows.filter(a => filled(a.Code)).map(a => [codeKey(a.Code), a])), byName = new Map(d.Accounts.rows.map(a => [norm(a.Name), a]));
    const groupByName = new Map(d.AccountGroups.rows.map(g => [norm(g.Name), g])), groupById = T.byKey(d.AccountGroups.rows, 'GroupID');
    const made = new Map(), resection = new Map(), seen = new Map(), rows = [], hasCode = d.Accounts.columns.includes('Code');
    const sectionOf = v => { const s = sections.find(x => norm(x) === norm(v)); if (s) return s; const w = SECTION_WORDS.find(([re]) => re.test(v)); return w ? (w[1] === null ? null : sections.includes(w[1]) ? w[1] : undefined) : undefined; };
    for (const rec of records) {
      const row = newRow(rec), r = reader(rec, row, def, d); rows.push(row);
      const full = r.text('name', 200), name = full.split(':').pop().trim().slice(0, 120), code = r.text('code', 30);
      let group = r.text('group', 80);
      if (!group && full.includes(':')) group = full.split(':').slice(-2)[0].trim();
      row.name = [code, name || (group && `Group: ${group}`)].filter(Boolean).join(' · ');
      if (!name && !group) { row.action = 'skip'; continue; }
      const st = r.text('section');
      let section = st ? sectionOf(st) : undefined;
      if (section === null) { row.action = 'skip'; row.notes.push(`${st}: not a cost account`); continue; }
      if (st && section === undefined) row.messages.push(`P&L section “${st}” should be ${sections.join(', ')}`);
      section = section || null;
      // the group: Antic's, or one to create
      let gid = null;
      if (group) {
        const g = groupByName.get(norm(group));
        if (g) {
          gid = g.GroupID;
          if (section && section !== g.Section) {
            const prev = resection.get(gid);
            if (!def.moveGroups) row.notes.push(`${g.Name} stays in ${g.Section} (the file says ${section})`);
            else if (prev && prev.section !== section) row.messages.push(`${g.Name} is ${prev.section} on line ${prev.line} but ${section} here`);
            else { resection.set(gid, { section, line: rec._line }); row.ops.push(updOp('AccountGroups', g, { Section: section })); row.notes.push(`Moves ${g.Name} to ${section}`); row.action = 'update'; }
          }
        } else {
          const k = norm(group), have = made.get(k), sec = section || fixed.Section || null;
          if (!have && !sec) row.messages.push(`New group “${group}” needs a P&L section`);
          else if (have && section && have.section !== section) row.messages.push(`Group “${group}” is ${have.section} on line ${have.line} but ${section} here`);
          else {
            if (!have) { const id = nextId('AccountGroups', T.IDS.group); made.set(k, { section: sec, line: rec._line, name: group, group: true, ops: [addOp('AccountGroups', { GroupID: id, Name: group, Section: sec })], id }); }
            row.uses.push(made.get(k)); row.notes.push('New group'); gid = made.get(k).id;
          }
        }
      }
      const gname = group || (groupById.get(fixed.GroupID) || {}).Name || '';
      row.detail = [gname, gid && groupById.get(gid) ? (def.moveGroups && section) || groupById.get(gid).Section : (made.get(norm(group)) || {}).section].filter(Boolean).join(' · ');
      if (!name) {   // a line with only a group
        if (gid && groupById.has(gid) && !row.ops.length) row.action = 'same';
        continue;
      }
      // the account: by code, then by name
      const bc = code ? byCode.get(codeKey(code)) : null, bn = byName.get(norm(name)), old = bc || bn;
      for (const k of [code ? 'c:' + codeKey(code) : null, 'n:' + norm(name)].filter(Boolean)) { if (seen.has(k)) { row.messages.push(`Also on line ${seen.get(k)}`); break; } seen.set(k, rec._line); }
      if (bc && bn && bc !== bn) row.messages.push(`Code ${code} belongs to ${bc.Name}, and the name to another account`);
      if (code && !hasCode) row.notes.push('Codes need the Code column: open Accounts & groups once');
      if (old) {
        const before = row.ops.length;
        const ch = { Name: name, GroupID: gid }; if (code && hasCode) ch.Code = code;
        updateRow(row, 'Accounts', old, ch);
        if (before) row.action = 'update';
      } else {
        if (!gid) gid = fixed.GroupID || null;
        if (!gid && !row.messages.length) row.messages.push('No group: add a Group column, or choose a group for accounts without one');
        const a = { AccountID: nextId('Accounts', T.IDS.account), Name: name, GroupID: gid }; if (code && hasCode) a.Code = code;
        row.ops.push(addOp('Accounts', a));
      }
    }
    return result(rows);
  }
  target('Accounts', {
    label: 'Accounts structure', area: 'accounts', one: 'account', many: 'accounts', fields: ACCOUNT_FIELDS, check: checkAccounts,
    tables: ['Accounts', 'AccountGroups', 'Sections'], ensure: store => T.ensureCogsColumns(store),
    hint: 'Your chart of accounts: each cost account, its nominal code, its group and the P&L section the group belongs to. QuickBooks Online: Settings › Chart of accounts › Run report, then Export to Excel. Bank, asset, liability, equity and income accounts are left out: Antic works those out itself. Import this before overheads.',
    fresh: () => ({ fixed: { GroupID: '', Section: '' }, moveGroups: false, aliases: {} }),
    choices: (def, d) => [
      { k: 'GroupID', label: 'Group for new accounts without one', opts: [['', 'None: report it as a problem']].concat(d.AccountGroups.rows.slice().sort((a, b) => String(a.Name).localeCompare(String(b.Name))).map(g => [g.GroupID, `${g.Name} (${g.Section})`])) },
      { k: 'Section', label: 'P&L section for new groups', opts: [['', 'The file says']].concat(d.Sections.rows.map(s => [s.Section, s.Section])), hint: 'Used where the file gives no section' },
      { check: 'moveGroups', label: 'Move existing groups to the section in the file', hint: 'Changes where every account in the group appears in the P&L' }],
    columns: stdColumns('Account', 'Group and section'),
    created: c => { const n = c.shared.filter(u => u.group).length; return n ? ` and create ${plural(n, 'group')}` : ''; },
    stats: c => stdStats(c).concat([c.shared.length ? ['New groups', c.shared.length] : null]),
    exportRows: d => {
      const g = T.byKey(d.AccountGroups.rows, 'GroupID'), used = new Set(d.Accounts.rows.map(a => a.GroupID));
      return d.Accounts.rows.map(a => [a.Name, a.Code || '', (g.get(a.GroupID) || {}).Name || '', (g.get(a.GroupID) || {}).Section || ''])
        .concat(d.AccountGroups.rows.filter(x => !used.has(x.GroupID)).map(x => ['', '', x.Name, x.Section]));
    }
  });

  // ======================================================================= commercial terms
  const TERM_FIELDS = [
    F('name', 'Term', ['term name', 'name', 'terms', 'payment terms'], { required: true, hint: 'Matched by name' }),
    F('type', 'Type', ['term type', 'kind'], { hint: 'Payment, Discount, Rebate, Fee…' }),
    F('applies', 'Applies to', ['for', 'customer or supplier'], { hint: 'Customer, Supplier or All' }),
    F('description', 'Description', ['notes', 'details']),
    F('param', 'Parameter', ['parameter name', 'setting'], { hint: 'One line per parameter; or give each parameter a column of its own, headed with its name' }),
    F('value', 'Value', ['parameter value', 'amount', 'rate', 'percent', 'days'], { hint: 'Without a Parameter column, the term’s main figure' })
  ];
  const TYPE_WORDS = [[/^late|^interest/i, 'Interest'], [/settlement|prompt|early payment/i, 'Settlement discount'], [/discount/i, 'Discount'], [/rebate|retro/i, 'Rebate'], [/deposit|up ?front/i, 'Deposit'], [/factor/i, 'Factoring'],
    [/royalt|licen[cs]e/i, 'Royalty'], [/marketing|co-?op/i, 'Marketing contribution'], [/dut(y|ies)|customs/i, 'Import duty'], [/return/i, 'Returns'], [/currency/i, 'Currency'], [/fee|commission/i, 'Fee'], [/pay|credit|net \d/i, 'Payment']];
  const headKey = s => norm(s).replace(/\s*\((%|days|£|gbp|text)\)$/, '').replace(/\s*[%£]$/, '').trim();
  /** The columns headed with a parameter's name (a term's parameters side by side on one line) */
  function paramColumns(records, def) {
    const names = new Map(Object.values(T.TERM_KINDS).flatMap(k => k.params.map(p => [norm(p.name), p.name])));
    const taken = new Set(Object.values(def.map || {}));
    return Object.keys(records[0] || {}).filter(k => k[0] !== '_' && !taken.has(k) && names.has(headKey(k))).map(k => [k, names.get(headKey(k))]);
  }
  /** A parameter's stored value from a cell, or an error message: { v } | { bad } */
  function termValue(raw, kp, d) {
    const s = text(raw);
    if (kp.name === 'Currency') { const c = fxCurrency(d, raw); return c ? { v: c } : { bad: `Currency ${s} is not in the Fx table` }; }
    if (kp.choices) {
      const hit = kp.choices.find(c => norm(c) === norm(s)) || (/^(eom|end)/i.test(s) && kp.choices.find(c => /^end/i.test(c))) || (/^(inv|net)/i.test(s) && kp.choices.find(c => /^inv/i.test(c))) ||
        (/annual|year/i.test(s) && kp.choices.find(c => c === 'Yearly')) || kp.choices.find(c => norm(c).startsWith(norm(s).slice(0, 5)));
      return hit ? { v: hit } : { bad: `${kp.name} “${s}” should be ${kp.choices.join(' or ')}` };
    }
    if (kp.unit === '%') { const n = importPct(raw); return n === null || n < 0 || n > 1 ? { bad: `${kp.name} “${s}” should be from 0% to 100%` } : { v: +n.toFixed(8) }; }
    if (kp.unit === 'days') { const n = T.importNumber(s.replace(/\s*days?$/i, '')); return n === null || !Number.isInteger(n) || (n < 0 && !kp.signed) ? { bad: `${kp.name} “${s}” should be whole days` } : { v: n }; }
    if (kp.unit === '£') { const n = T.importNumber(raw); return n === null || n < 0 ? { bad: `${kp.name} “${s}” should be an amount, 0 or more` } : { v: n }; }
    return { v: s };
  }
  function checkTerms(records, def, d) {
    const fixed = def.fixed || {}, aliases = (def.aliases || {}).type || {}, nextId = idMaker(d), get = getter(def.map || {});
    const typeById = T.byKey(d.TermTypes.rows, 'TermTypeID'), typeByName = new Map(d.TermTypes.rows.map(t => [norm(t.TermType), t]));
    const unknown = new Map(), wide = paramColumns(records, def), strip = stripper(d.TermParameters);
    const users = new Map(); for (const l of d.EntityContracts.rows) { if (!users.has(l.TermID)) users.set(l.TermID, new Set()); users.get(l.TermID).add(l.EntityID); }
    // one term can take several lines, one per parameter
    const groups = new Map(), rows = [];
    let last = null;
    for (const rec of records) {
      let name = text(get(rec, 'name')).slice(0, 120);
      if (!name && last && filled(get(rec, 'param'))) name = last;     // the name only on a term's first line
      if (!name) { const row = newRow(rec); row.action = 'skip'; rows.push(row); continue; }
      last = name;
      if (!groups.has(norm(name))) groups.set(norm(name), { name, recs: [] });
      groups.get(norm(name)).recs.push(rec);
    }
    for (const { name, recs } of groups.values()) {
      const row = newRow(recs[0]); rows.push(row); row.name = name;
      const first = k => { for (const r of recs) if (filled(get(r, k))) return text(get(r, k)); return ''; };
      const old = d.termByName.get(norm(name)) || null;
      // type
      const tt = first('type');
      let type = null;
      if (tt) {
        type = typeById.get(aliases[norm(tt)]) || typeByName.get(norm(tt)) || null;
        if (!type) { const w = TYPE_WORDS.find(([re]) => re.test(tt)); type = w ? typeByName.get(norm(w[1])) : null; }
        if (!type) { unknown.set(norm(tt), tt); row.messages.push(`Type “${tt}” isn’t an Antic term type`); continue; }
      } else type = old ? typeById.get(old.TermTypeID) : typeById.get(fixed.TermTypeID);
      if (!type) { row.messages.push('No type: add a Type column, or choose a type for terms without one'); continue; }
      if (old && old.TermTypeID !== type.TermTypeID) { row.messages.push(`Already a ${old.kind} term in Antic: a term’s type can’t change`); continue; }
      const kind = T.TERM_KINDS[type.TermType] && T.TERM_KINDS[type.TermType].params.length ? T.TERM_KINDS[type.TermType] : null;
      const given = new Map();   // parameter name -> { v, unit }
      const put = (kp, raw) => {
        const r = termValue(raw, kp, d);
        if (r.bad) { row.messages.push(r.bad); return; }
        if (given.has(kp.name) && !same(given.get(kp.name).v, r.v)) row.messages.push(`${kp.name} is given twice`);
        given.set(kp.name, { v: r.v, unit: kp.unit });
      };
      for (const rec of recs) {
        for (const [col, pname] of wide) {
          if (!filled(rec[col])) continue;
          const kp = kind && kind.params.find(p => p.name === pname);
          if (kp) put(kp, rec[col]); else row.notes.push(`${pname} isn’t part of a ${type.TermType} term: ignored`);
        }
        const pn = text(get(rec, 'param')), val = get(rec, 'value');
        if (!filled(val)) { if (pn) row.notes.push(`${pn} has no value: left as it is`); continue; }
        if (!kind) {
          if (!pn) { row.messages.push('Give the parameter’s name'); continue; }
          const isPct = /%/.test(String(val)), n = isPct ? importPct(val) : T.importNumber(val);
          given.set(pn.slice(0, 60), { v: n === null ? text(val) : n, unit: isPct ? '%' : n === null ? 'text' : 'number' });
          continue;
        }
        const kp = pn ? kind.params.find(p => norm(p.name) === headKey(pn)) : kind.oneOf ? kind.params.find(p => p.unit === (/%/.test(String(val)) ? '%' : '£')) : kind.params[0];
        if (kp) put(kp, val);
        // a setting from an older version, kept with the term but not read by the model
        else if (old && d.TermParameters.rows.some(p => p.TermID === old.TermID && norm(p.ParameterName) === norm(pn))) row.notes.push(`${pn} isn’t used by the model: left as it is`);
        else row.messages.push(`“${pn}” isn’t used by ${type.TermType} terms (${kind.params.map(p => p.name).join(', ')})`);
      }
      // QuickBooks' terms list: the days are in the name ("Net 30", "Due on receipt")
      if (type.TermType === 'Payment' && !given.has('Days to pay') && !old) { const days = T.termsDays(name); if (days !== null) given.set('Days to pay', { v: days, unit: 'days' }); }
      const stored = old ? d.TermParameters.rows.filter(p => p.TermID === old.TermID) : [];
      const paramOf = n => stored.find(p => norm(p.ParameterName) === norm(n)) ||
        (kind && kind.oneOf ? stored.find(p => p.Unit === (kind.params.find(k => k.name === n) || {}).unit && kind.oneOf.includes(p.Unit) && !kind.params.some(k => norm(k.name) === norm(p.ParameterName))) : null) || null;
      const value = n => (given.has(n) ? given.get(n).v : (paramOf(n) || {}).ParameterValue);
      const drop = [];
      if (kind) {
        if (kind.oneOf) {
          const alts = kind.params.filter(p => kind.oneOf.includes(p.unit)), now = alts.filter(p => given.has(p.name));
          if (now.length > 1) row.messages.push(`Give ${alts.map(p => p.name).join(' or ')}, not both`);
          else if (!now.length && !alts.some(p => paramOf(p.name))) row.messages.push(`Needs ${alts.map(p => p.name).join(' or ')}`);
          else if (now.length) for (const a of alts) if (a !== now[0] && paramOf(a.name)) drop.push(paramOf(a.name));
        }
        if (!old) for (const p of kind.params) if (!given.has(p.name) && !(kind.oneOf || []).includes(p.unit) && (p.default !== undefined || p.choices)) given.set(p.name, { v: termValue(p.default ?? p.choices[0], p.unit === '%' ? Object.assign({}, p) : p, d).v, unit: p.unit });
        for (const p of kind.params) if (p.required && !filled(value(p.name))) (old ? row.notes : row.messages).push(`Needs ${p.name}${old ? ' before the model can use it' : ''}`);
        if (type.TermType === 'Factoring' && (T.num(value('Advance')) || 0) + (T.num(value('Fee')) || 0) > 1 + 1e-9) row.messages.push('Advance and Fee together can’t be over 100%');
      }
      // who it's for
      const at = first('applies');
      let applies = !at ? null : /supp|vend/i.test(at) && /cust|client/i.test(at) ? 'All' : /^(all|both|every)/i.test(at) ? 'All' : /supp|vend/i.test(at) ? 'Supplier' : /cust|client/i.test(at) ? 'Customer' : undefined;
      if (applies === undefined) row.messages.push(`Applies to “${at}” should be Customer, Supplier or All`);
      if (kind && kind.for !== 'All') { if (applies && applies !== kind.for) row.notes.push(`${type.TermType} terms are always for ${kind.for.toLowerCase()}s`); applies = kind.for; }
      if (old && applies && applies !== 'All' && applies !== old.AppliesTo && [...(users.get(old.TermID) || [])].some(id => (d.entityById.get(id) || {}).Relationship !== applies)) row.messages.push(`Linked to a ${applies === 'Customer' ? 'supplier' : 'customer'}, so it can’t be for ${applies.toLowerCase()}s only`);
      row.detail = `${type.TermType}: ${[...given].map(([n, g]) => `${n} ${T.formatByUnit(g.v, g.unit)}`).join(', ') || 'no change'}`;
      if (row.messages.length) continue;
      const desc = first('description').slice(0, 250) || null;
      const addParam = (termId, n, g) => row.ops.push(addOp('TermParameters', { TermParamID: nextId('TermParameters', T.IDS.termParam), TermID: termId, ParameterName: n, ParameterValue: g.v, Unit: g.unit }));
      if (!old) {
        const id = nextId('CommercialTerms', T.IDS.term);
        row.ops.push(addOp('CommercialTerms', { TermID: id, TermTypeID: type.TermTypeID, AppliesTo: applies || 'All', Name: name, Description: desc }));
        for (const [n, g] of given) addParam(id, n, g);
        continue;
      }
      updateRow(row, 'CommercialTerms', old, { Name: name, Description: desc, AppliesTo: applies });
      for (const [n, g] of given) {
        const p = paramOf(n);
        if (!p) { addParam(old.TermID, n, g); (row.changes = row.changes || {})[n] = g.v; }
        else if (!same(p.ParameterValue, g.v)) { row.ops.push(updOp('TermParameters', p, Object.assign({ ParameterValue: g.v }, p.Unit !== g.unit ? { Unit: g.unit } : {}))); (row.changes = row.changes || {})[n] = g.v; }
      }
      for (const p of drop) row.ops.push({ t: 'TermParameters', del: strip(p) });
      row.action = row.ops.length ? 'update' : 'same';
      const n = (users.get(old.TermID) || new Set()).size;
      if (row.ops.length && n) row.notes.push(`Changes it for the ${plural(n, 'customer or supplier', 'customers and suppliers')} using it`);
    }
    return result(rows, { unknown: { type: [...unknown.values()] }, wide: wide.map(w => w[1]) });
  }
  target('Terms', {
    label: 'Commercial terms', area: 'terms', one: 'term', many: 'terms', fields: TERM_FIELDS, check: checkTerms,
    tables: ['CommercialTerms', 'TermParameters', 'TermTypes', 'EntityContracts', 'Entities'], ensure: store => T.ensureTermTables(store),
    hint: 'The library of terms. Either one line per parameter (Term, Type, Parameter, Value), or one line per term with a column for each parameter, headed with its name: Days to pay, Discount, Rebate, Threshold… A QuickBooks terms list works as it is (“Net 30” becomes 30 days). Then link them to customers and suppliers with “Customer and supplier terms”.',
    fresh: d => ({ fixed: { TermTypeID: (d.TermTypes.rows.find(t => t.TermType === 'Payment') || {}).TermTypeID || '' }, aliases: { type: {} } }),
    choices: (def, d, c) => [{ k: 'TermTypeID', label: 'Type for terms without one', opts: [['', 'None: report it as a problem']].concat(d.TermTypes.rows.map(t => [t.TermTypeID, t.TermType])),
      hint: c.wide && c.wide.length ? `Columns read as parameters: ${c.wide.join(', ')}` : null }],
    unknownKinds: [{ kind: 'type', title: 'Term types', idKey: 'TermTypeID', list: d => d.TermTypes.rows.map(t => ({ TermTypeID: t.TermTypeID, Name: t.TermType })) }],
    columns: stdColumns('Term'),
    exportRows: d => d.terms.flatMap(t => {
      const ps = d.TermParameters.rows.filter(p => p.TermID === t.TermID), show = p => (p.Unit === '%' && T.num(p.ParameterValue) !== null ? `${+(T.num(p.ParameterValue) * 100).toFixed(6)}%` : p.ParameterValue ?? '');
      return (ps.length ? ps : [{}]).map(p => [t.Name, t.kind, t.AppliesTo || '', t.Description || '', p.ParameterName || '', show(p)]);
    })
  });

  // ======================================================================= which terms apply: contracts and defaults
  const day = v => { const n = T.num(v); return n && n > 0 ? n : null; };
  const overlap = (a, b) => (a.start ?? -Infinity) <= (b.end ?? Infinity) && (b.start ?? -Infinity) <= (a.end ?? Infinity);
  /** Links owners (a customer, or every customer of a type) to terms with dates. For a kind that applies one at a time, a
   *  new term ends the old one the day before it starts, or replaces it when it has no From date. */
  function checkLinks(records, def, d, opt) {
    const nextId = idMaker(d), table = opt.table, t = d[table], strip = stripper(t), key = KEYS[table], fmt = dateOrder(records, def, ['start', 'end']);
    const unknown = { term: new Map(), owner: new Map() }, rows = [], byOwner = new Map();
    const existing = new Map(); for (const l of t.rows) { const o = opt.ownerOf(l); if (!existing.has(o)) existing.set(o, []); existing.get(o).push({ row: l, term: d.termById.get(l.TermID), start: day(l.Start), end: day(l.End) }); }
    const seen = new Map();
    for (const rec of records) {
      const row = newRow(rec), r = reader(rec, row, def, d, fmt); rows.push(row);
      const tn = r.text('term', 120), who = opt.owner(r, row, unknown.owner);
      row.name = who ? who.name : r.text('owner') || '';
      if (!tn && !r.has('owner')) { row.action = 'skip'; continue; }
      const term = tn ? lookup(d.termByName, (def.aliases || {}).term, tn, id => d.termById.get(id)) : null;
      if (!tn) row.messages.push('No term');
      else if (!term) { unknown.term.set(norm(tn), tn); row.messages.push(`Term “${tn}” isn’t in Antic: import or add it under Commercial terms first`); }
      const start = r.date('start', 'From'), end = r.date('end', 'To');
      if (start !== null && end !== null && end < start) row.messages.push('To is before From');
      row.detail = [term ? `${term.kind}: ${term.Name}` : tn, dateText(start, end)].filter(Boolean).join(' · ');
      if (who && term) {
        if (term.AppliesTo && term.AppliesTo !== 'All' && term.AppliesTo !== who.rel) row.messages.push(`${term.Name} is for ${term.AppliesTo.toLowerCase()}s`);
        if (opt.kinds && !opt.kinds.includes(term.kind)) row.messages.push(`${term.kind} terms can’t be defaults`);
        const k = `${who.key}|${term.TermID}|${start ?? ''}`;
        if (seen.has(k)) row.messages.push(`Also on line ${seen.get(k)}`); seen.set(k, rec._line);
      }
      if (row.messages.length) continue;
      if (!byOwner.has(who.key)) byOwner.set(who.key, []);
      byOwner.get(who.key).push({ row, who, term, start, end });
    }
    for (const [owner, links] of byOwner) {
      const mine = existing.get(owner) || [], used = new Set();
      // the same term already there: first one with the same From date, then (if it's the only one) whatever its dates
      for (const l of links) { l.old = mine.find(x => !used.has(x) && x.row.TermID === l.term.TermID && x.start === l.start) || null; if (l.old) used.add(l.old); }
      for (const l of links) if (!l.old && links.filter(x => x.term === l.term).length === 1) {
        const same_ = mine.filter(x => !used.has(x) && x.row.TermID === l.term.TermID);
        if (same_.length === 1) { l.old = same_[0]; used.add(l.old); }
      }
      for (const l of links) { l.start = l.start ?? (l.old ? l.old.start : null); l.end = l.end ?? (l.old ? l.old.end : null); l.moves = !l.old || l.start !== l.old.start || l.end !== l.old.end; }
      const single = l => T.SINGLE_TERM_TYPES.includes(l.term.kind);
      links.forEach((l, i) => { const j = links.findIndex((x, n) => n < i && single(l) && x.term.kind === l.term.kind && overlap(x, l)); if (j >= 0 && (l.moves || links[j].moves)) l.row.messages.push(`Covers the same dates as line ${links[j].row.line}, also ${l.term.kind.toLowerCase()}`); });
      for (const l of links) {
        const row = l.row;
        if (row.messages.length) continue;
        if (l.old) updateRow(row, table, l.old.row, { Start: l.start, End: l.end });
        else row.ops.push(addOp(table, Object.assign({ [key]: nextId(table, opt.idFmt) }, l.who.values, { TermID: l.term.TermID, Start: l.start, End: l.end })));
        if (!l.moves || !single(l)) continue;
        for (const x of mine) {
          if (used.has(x) || x.gone || !x.term || x.term.kind !== l.term.kind || !overlap(x, l)) continue;
          if (l.start !== null && (x.start === null || x.start < l.start)) { row.ops.push(updOp(table, x.row, { End: l.start - 1 })); row.notes.push(`${x.term.Name} ends ${T.formatDate(l.start - 1)}`); x.end = l.start - 1; }
          else { row.ops.push({ t: table, del: strip(x.row) }); row.notes.push(`Replaces ${x.term.Name}`); x.gone = true; }
          if (row.action === 'same') row.action = 'update';
        }
      }
    }
    return result(rows, { dateFormat: fmt, unknown: { term: [...unknown.term.values()], owner: [...unknown.owner.values()] } });
  }
  const termKind = { kind: 'term', title: 'Terms', idKey: 'TermID', list: d => d.terms.map(t => ({ TermID: t.TermID, Name: `${t.Name} (${t.kind})` })), none: 'Not matched (rows left out)' };
  const LINK_TABLES = ['CommercialTerms', 'TermParameters', 'TermTypes', 'EntityContracts', 'Entities', 'EntityTypes', 'DefaultTerms'];
  const relOf = v => (/supp|vend/i.test(v) ? 'Supplier' : /cust|client/i.test(v) ? 'Customer' : null);

  target('Contracts', {
    label: 'Customer and supplier terms', area: 'entities', one: 'contract term', many: 'contract terms', tables: LINK_TABLES, ensure: store => T.ensureTermTables(store),
    fields: [F('owner', 'Customer or supplier', ['customer', 'supplier', 'vendor', 'name', 'customer name', 'supplier name', 'company'], { required: true }),
      F('term', 'Term', ['term name', 'terms', 'payment terms', 'commercial term'], { required: true, hint: 'The name of a term in Commercial terms' }),
      F('start', 'From', ['start', 'start date', 'from date', 'valid from'], { date: true, hint: 'Blank: always' }), F('end', 'To', ['end', 'end date', 'to date', 'until', 'valid to'], { date: true }),
      F('rel', 'Is a', ['relationship', 'customer/supplier'], { hint: 'Customer or Supplier: needed only for a name that is both' })],
    hint: 'Which terms apply to which customer or supplier, one line per term. For kinds that apply one at a time (payment, currency, discount…), a new term replaces the current one; with a From date, the current one ends the day before. Terms not in the file stay as they are.',
    check: (records, def, d) => {
      const byName = new Map(); for (const e of d.Entities.rows) { const k = norm(e.Name); if (!byName.has(k)) byName.set(k, []); byName.get(k).push(e); }
      return checkLinks(records, def, d, { table: 'EntityContracts', idFmt: T.IDS.contractTerm, ownerOf: l => l.EntityID,
        owner: (r, row, unknown) => {
          const n = r.text('owner', 120); if (!n) { row.messages.push('No customer or supplier'); return null; }
          const want = relOf(r.text('rel')) || (def.fixed || {}).Relationship || null;
          const al = d.entityById.get(((def.aliases || {}).owner || {})[norm(n)]);
          const hits = al ? [al] : (byName.get(norm(n)) || byName.get(norm(n.split(':').pop())) || []).filter(e => !want || e.Relationship === want);
          if (!hits.length) { unknown.set(norm(n), n); row.messages.push(`“${n}” isn’t in Antic`); return null; }
          if (hits.length > 1) { row.messages.push(`“${n}” is both a customer and a supplier: say which`); return null; }
          return { key: hits[0].EntityID, name: hits[0].Name, rel: hits[0].Relationship, values: { EntityID: hits[0].EntityID } };
        } });
    },
    fresh: () => ({ fixed: { Relationship: '' }, aliases: { owner: {}, term: {} } }),
    choices: () => [{ k: 'Relationship', label: 'The names are', opts: [['', 'Customers or suppliers'], ['Customer', 'Customers'], ['Supplier', 'Suppliers']] }],
    unknownKinds: [{ kind: 'owner', title: 'Customers and suppliers', idKey: 'EntityID', list: d => d.Entities.rows.map(e => ({ EntityID: e.EntityID, Name: `${e.Name} (${String(e.Relationship).toLowerCase()})` })), none: 'Not matched (rows left out)' }, termKind],
    columns: stdColumns('Customer or supplier', 'Term'),
    exportRows: d => d.EntityContracts.rows.filter(l => d.entityById.has(l.EntityID) && d.termById.has(l.TermID)).map(l => [d.entityById.get(l.EntityID).Name, d.termById.get(l.TermID).Name, day(l.Start) ?? '', day(l.End) ?? '', d.entityById.get(l.EntityID).Relationship])
  });

  target('Defaults', {
    label: 'Default terms', area: 'terms', one: 'default term', many: 'default terms', tables: LINK_TABLES, ensure: store => T.ensureTermTables(store),
    fields: [F('owner', 'For', ['relationship', 'applies to', 'customer or supplier'], { required: true, hint: 'Customer or Supplier' }), F('type', 'Type', ['customer type', 'supplier type', 'entity type'], { hint: 'Blank: every one of them' }),
      F('term', 'Term', ['term name', 'default term'], { required: true }), F('start', 'From', ['start', 'start date', 'from date'], { date: true }), F('end', 'To', ['end', 'end date', 'to date'], { date: true })],
    hint: 'Terms for every customer or supplier, or every one of a type, used when their own contract has none of that kind.',
    check: (records, def, d) => checkLinks(records, def, d, { table: 'DefaultTerms', idFmt: T.IDS.defaultTerm, kinds: T.DEFAULTABLE_KINDS, ownerOf: l => `${l.Relationship}|${l.TypeID || ''}`,
      owner: (r, row, unknown) => {
        const rel = relOf(r.text('owner')); if (!rel) { if (r.has('owner') || r.has('term')) row.messages.push('For should be Customer or Supplier'); return null; }
        const tn = r.text('type');
        const ty = !tn || /^(all|any|every)/i.test(tn) ? null : d.EntityTypes.rows.find(t => t.Relationship === rel && (norm(t.Type) === norm(tn) || t.TypeID === ((def.aliases || {}).owner || {})[norm(tn)]));
        if (ty === undefined) { unknown.set(norm(tn), tn); row.messages.push(`“${tn}” isn’t a ${rel.toLowerCase()} type`); return null; }
        return { key: `${rel}|${ty ? ty.TypeID : ''}`, name: ty ? `${ty.Type} ${rel.toLowerCase()}s` : `All ${rel.toLowerCase()}s`, rel, values: { Relationship: rel, TypeID: ty ? ty.TypeID : null } };
      } }),
    fresh: () => ({ fixed: {}, aliases: { owner: {}, term: {} } }),
    unknownKinds: [{ kind: 'owner', title: 'Types', idKey: 'TypeID', list: d => d.EntityTypes.rows.map(t => ({ TypeID: t.TypeID, Name: `${t.Type} (${String(t.Relationship).toLowerCase()})` })), none: 'Not matched (rows left out)' }, termKind],
    columns: stdColumns('For', 'Term'),
    exportRows: d => { const ty = T.byKey(d.EntityTypes.rows, 'TypeID'); return d.DefaultTerms.rows.filter(l => d.termById.has(l.TermID)).map(l => [l.Relationship, (ty.get(l.TypeID) || {}).Type || '', d.termById.get(l.TermID).Name, day(l.Start) ?? '', day(l.End) ?? '']); }
  });

  // ======================================================================= overheads
  const OVERHEAD_FIELDS = [
    F('account', 'Account', ['account name', 'nominal code', 'code', 'category', 'nominal', 'distribution account', 'split'], { required: true, hint: 'Its code or name' }),
    F('description', 'Description', ['memo/description', 'memo', 'details', 'cost', 'item'], { hint: 'Blank: the account’s name' }),
    F('supplier', 'Supplier', ['vendor', 'payee', 'name', 'supplier name']),
    F('amount', 'Amount', ['net amount', 'net', 'value', 'cost per month', 'budget'], { hint: 'Net of VAT. Not needed when the file has a column for each month' }),
    F('start', 'Start date', ['date', 'start', 'from', 'transaction date', 'invoice date'], { date: true }),
    F('end', 'End date', ['end', 'until', 'to'], { date: true }),
    F('frequency', 'Frequency', ['how often', 'recurs', 'period'], { hint: 'Once, Monthly, Quarterly or Annual' }),
    F('scenario', 'Scenario'), F('version', 'Version', ['budget version']),
    F('vat', 'VAT rate', ['vat', 'vat %', 'tax rate']), F('currency', 'Currency', ['currency code']),
    F('payDays', 'Paid after (days)', ['payment days', 'pay days', 'credit days'])
  ];
  const MONTHS = ['jan', 'feb', 'mar', 'apr', 'may', 'jun', 'jul', 'aug', 'sep', 'oct', 'nov', 'dec'];
  /** The first day of the month a heading names ("Jan 2027", "Jan-27", "01/2027", a date), or null. Without a year: the
   *  first such month from the plan start. */
  T.monthHeading = function (hd, planStart) {
    const s = String(hd).trim(), at = (y, m) => T.dateToSerial(new Date(Date.UTC(y < 100 ? 2000 + y : y, m, 1)));
    if (/^\d{5}$/.test(s) && +s > 36526 && +s < 73050) { const x = T.serialToDate(+s); return at(x.getUTCFullYear(), x.getUTCMonth()); }
    let m = s.match(/^([A-Za-z]{3,9})\.?(?:[\s'’/-]*(\d{4}|\d{2}))?$/);
    if (m) {
      const i = MONTHS.indexOf(m[1].slice(0, 3).toLowerCase());
      if (i < 0 || !['january', 'february', 'march', 'april', 'may', 'june', 'july', 'august', 'september', 'october', 'november', 'december'][i].startsWith(m[1].toLowerCase().replace(/^sept$/, 'sep'))) return null;
      if (m[2]) return at(+m[2], i);
      if (!planStart) return null;
      const p = T.serialToDate(planStart); return at(p.getUTCFullYear() + (i < p.getUTCMonth() ? 1 : 0), i);
    }
    m = s.match(/^(\d{1,2})[/-](\d{4})$/); if (m && +m[1] >= 1 && +m[1] <= 12) return at(+m[2], +m[1] - 1);
    m = s.match(/^(\d{4})[/-](\d{1,2})$/); if (m && +m[2] >= 1 && +m[2] <= 12) return at(+m[1], +m[2] - 1);
    return null;
  };
  function checkOverheads(records, def, d) {
    const fixed = def.fixed || {}, nextId = idMaker(d), unknown = { account: new Map(), supplier: new Map() }, rows = [];
    const account = accountFinder(d.Accounts.rows, (def.aliases || {}).account), supplier = supplierFinder(def, d, nextId, unknown.supplier);
    const fmt = dateOrder(records, def, ['start', 'end']), taken = new Set(Object.values(def.map || {}));
    const months = (def.map || {}).amount ? [] : Object.keys(records[0] || {}).filter(k => k[0] !== '_' && !taken.has(k)).map(k => [k, T.monthHeading(k, T.num(d.values._PlanStart))]).filter(m => m[1]);
    const group = (s, v) => `${s}|${norm(v)}`;
    const key = (s, v, a, sup, desc, f, start) => [s, norm(v), a, sup || '', norm(desc), f, start].join('|');
    const match = nthMatcher(d.Overheads.rows, o => key(o.Scenario, o.Version, o.AccountID, o.SupplierID, o.Description, o.Frequency, T.num(o.StartDate)));
    const vatDefault = filled(fixed.Vat) ? importPct(String(fixed.Vat) + '%') : T.num(d.values.VatRate);
    for (const rec of records) {
      const base = newRow(rec), r = reader(rec, base, def, d, fmt);
      const an = r.text('account', 120);
      if (!an && !r.has('amount') && !months.some(([k]) => filled(rec[k]))) { base.action = 'skip'; rows.push(base); continue; }
      const acc = account(an);
      if (!an) base.messages.push('No account'); else if (!acc) { unknown.account.set(norm(an), an); base.messages.push(`Account “${an}” isn’t in Antic`); }
      const sup = supplier(r.text('supplier', 120), base);
      const desc = r.text('description') || (acc ? acc.Name : an);
      const scenario = r.choice('scenario', 'Scenario', SCENARIOS, scenarioWords) || (r.has('scenario') ? null : fixed.Scenario || null);
      if (!scenario && !r.has('scenario')) base.messages.push('Choose a scenario');
      const version = r.text('version', 40) || fixed.Version || null;
      const vat = r.pct('vat', 'VAT rate'), cur = r.currency('currency'), payDays = r.num('payDays', 'Paid after', { min: 0, int: true });
      const one = (row, amount, freq, start, end) => {
        row.name = desc; row.group = group(scenario, version);
        row.detail = [amount === null ? '' : T.formatMoney(amount, 2, cur || d.base), freq, dateText(start, end), scenario, version].filter(Boolean).join(' · ');
        rows.push(row);
        if (row.messages.length) return;
        const old = match(key(scenario, version, acc.AccountID, sup && sup.EntityID, desc, freq, start));
        if (old) { updateRow(row, 'Overheads', old, { Amount: amount, EndDate: end, VatRate: vat, Currency: cur, PayDays: payDays }); return; }
        row.ops.push(addOp('Overheads', { OverheadID: nextId('Overheads', T.IDS.overhead), Scenario: scenario, Version: version, AccountID: acc.AccountID, SupplierID: sup ? sup.EntityID : null, Description: desc, Frequency: freq,
          StartDate: start, EndDate: end, Amount: amount, VatRate: vat ?? vatDefault ?? 0, Currency: cur || d.base, PayDays: payDays }));
      };
      if (months.length) {
        for (const [col, start] of months) {
          if (!filled(rec[col])) continue;
          const row = Object.assign(newRow(rec), { line: `${rec._line} ${T.formatDate(start).slice(3)}`, messages: base.messages.slice(), notes: base.notes.slice(), uses: base.uses.slice() });
          const amount = T.importNumber(rec[col]);
          if (amount === null) { if (/^-+$/.test(String(rec[col]).trim())) continue; row.messages.push(`“${text(rec[col])}” isn’t a number`); }
          if (amount === 0 && !row.messages.length && !d.Overheads.rows.some(o => key(o.Scenario, o.Version, o.AccountID, o.SupplierID, o.Description, o.Frequency, T.num(o.StartDate)) === key(scenario, version, acc.AccountID, sup && sup.EntityID, desc, 'Lump sum', start))) continue;
          one(row, amount, 'Lump sum', start, null);
        }
        continue;
      }
      const amount = r.num('amount', 'Amount');
      if (amount === null && !r.has('amount')) base.messages.push('No amount');
      const freq = r.choice('frequency', 'Frequency', FREQS, freqWords) || (r.has('frequency') ? null : fixed.Frequency || 'Lump sum');
      const start = r.date('start', 'Start date') ?? (r.has('start') ? null : T.num(fixed.StartDate) || null), end = r.date('end', 'End date');
      if (start === null && !r.has('start')) base.messages.push('No start date');
      if (start !== null && end !== null && end < start) base.messages.push('The end date is before the start');
      one(base, amount, freq, start, freq === 'Lump sum' ? null : end);
    }
    const extra = { unknown: { account: [...unknown.account.values()], supplier: [...unknown.supplier.values()] }, dateFormat: fmt, months: months.length };
    if (def.replace) {
      const x = removals(rows, 'Overheads', d.Overheads.rows, o => group(o.Scenario, o.Version), o => `${o.Description} · ${T.formatMoney(o.Amount, 2, o.Currency || d.base)} · ${dateText(T.num(o.StartDate))}`, stripper(d.Overheads));
      extra.held = x.held; rows.push(...x.rows);
    }
    return result(rows, extra);
  }
  const scenarioChoice = (def, all) => ({ k: 'Scenario', label: 'Scenario', opts: (all ? [['All', 'All scenarios']] : []).concat(SCENARIOS.map(s => [s, s])), required: !(def.map || {}).scenario, hint: (def.map || {}).scenario ? 'Used where the Scenario column is blank' : null });
  const versionChoice = { k: 'Version', label: 'Version', input: true, placeholder: 'Optional, e.g. FC Q3-26' };
  const replaceChoice = (what, c) => ({ check: 'replace', label: `Remove ${what} in the same scenario and version that aren’t in the file`, hint: c.held ? 'Nothing is removed while the file has problems' : 'For a complete budget or forecast: what you’ve taken out of the file goes from Antic too' });
  const supplierChoices = (def, d) => [{ check: 'createSuppliers', label: 'Create suppliers that aren’t in Antic yet', needs: 'entities', why: 'Your role can’t add suppliers: match each name to an existing supplier instead.' },
    def.createSuppliers ? { top: 'newSupplierType', label: 'Type for new suppliers', opts: d.EntityTypes.rows.filter(t => t.Relationship === 'Supplier').map(t => [t.TypeID, t.Type]), required: true, hint: 'They also get the standard 30-day payment and GBP terms' } : null];
  target('Overheads', {
    label: 'Overheads', area: 'overheads', one: 'overhead', many: 'overheads', fields: OVERHEAD_FIELDS, check: checkOverheads,
    tables: ['Overheads', 'Accounts', 'Entities', 'EntityTypes', 'EntityContracts', 'CommercialTerms', 'TermTypes'], values: ['VatRate', '_PlanStart'],
    hint: 'Operating costs, one line per cost; or a budget with a line per account and a column per month (Jan 2027, Feb 2027…). QuickBooks Online: Reports › Transaction Detail by Account (or Budget Overview), then Export to Excel. Costs are positive; credits and refunds are negative. A line is matched to the one in Antic with the same scenario, version, account, supplier, description, frequency and start date.',
    fresh: d => ({ fixed: { Scenario: '', Version: '', Frequency: 'Lump sum', Vat: T.num(d.values.VatRate) !== null ? String(+(T.num(d.values.VatRate) * 100).toFixed(4)) : '' }, createSuppliers: false, newSupplierType: firstSupplierType(d), replace: false, aliases: { account: {}, supplier: {} } }),
    choices: (def, d, c) => [scenarioChoice(def), versionChoice,
      c.months ? null : { k: 'Frequency', label: 'Frequency', opts: FREQS.map(f => [f, f === 'Lump sum' ? 'Once' : f]), hint: 'Where the file gives none' },
      { k: 'Vat', label: 'VAT rate %', input: true, hint: 'For new overheads where the file gives none' }].concat(supplierChoices(def, d), [replaceChoice('overheads', c)]),
    unknownKinds: [accountsKind, SUPPLIERS_KIND], columns: stdColumns('Overhead'),
    exportRows: d => d.Overheads.rows.map(o => [T.accountLabel(d.accountById.get(o.AccountID)) || o.AccountID, o.Description || '', (d.entityById.get(o.SupplierID) || {}).Name || '', T.num(o.Amount) ?? '', T.num(o.StartDate) ?? '', T.num(o.EndDate) ?? '', o.Frequency || '', o.Scenario || '', o.Version || '',
      T.num(o.VatRate) !== null ? `${+(T.num(o.VatRate) * 100).toFixed(4)}%` : '', o.Currency || '', T.num(o.PayDays) ?? ''])
  });

  // ======================================================================= payroll
  const EMPLOYEE_FIELDS = [
    F('name', 'Name', ['employee', 'employee name', 'full name', 'display name'], { required: true }), F('role', 'Role', ['job title', 'title', 'position']),
    F('scenario', 'Scenario', [], { hint: 'All, Budget, Forecast or Actual' }),
    F('start', 'Start date', ['hire date', 'start', 'date started', 'joined'], { date: true }), F('end', 'End date', ['leaving date', 'release date', 'end', 'date left', 'termination date'], { date: true }),
    F('salary', 'Salary', ['annual salary', 'basic salary', 'gross salary', 'pay', 'base pay', 'salary per year'], { hint: 'Before the pay review' }),
    F('bonus', 'Bonus', ['annual bonus', 'commission']), F('pension', 'Employer pension %', ['pension', 'pension %', 'employer pension']),
    F('health', 'Healthcare', ['health', 'medical', 'private medical']), F('other', 'Other benefits', ['benefits', 'other', 'other benefit']), F('currency', 'Currency', ['currency code'])
  ];
  function checkEmployees(records, def, d) {
    const fixed = def.fixed || {}, nextId = idMaker(d), fmt = dateOrder(records, def, ['start', 'end']), rows = [], hasCur = d.Employees.columns.includes('Currency');
    const get = getter(def.map || {}), k2 = (n, s) => `${norm(n)}|${s}`;
    const scen = rec => { const v = text(get(rec, 'scenario')); if (!v) return fixed.Scenario || 'All'; const w = ['All'].concat(SCENARIOS).find(s => norm(s) === norm(v)); return w || (scenarioWords.find(([re]) => re.test(v)) || [])[1] || null; };
    const inFile = new Map(); for (const r of records) { const k = k2(text(get(r, 'name')), scen(r)); inFile.set(k, (inFile.get(k) || 0) + 1); }
    const used = new Set();
    for (const rec of records) {
      const row = newRow(rec), r = reader(rec, row, def, d, fmt); rows.push(row);
      const name = r.text('name', 120); if (!name) { row.action = 'skip'; continue; }
      const scenario = scen(rec); if (!scenario) row.messages.push(`Scenario “${r.text('scenario')}” should be All, Budget, Forecast or Actual`);
      const money = (k, label) => { const n = r.num(k, label, { min: 0 }); return n === null ? null : +(n * (fixed.Per === 'month' ? 12 : 1)).toFixed(2); };
      const start = r.date('start', 'Start date'), end = r.date('end', 'End date');
      const values = { Name: name, Role: r.text('role', 80) || null, StartDate: start, EndDate: end, Salary: money('salary', 'Salary'), Bonus: r.num('bonus', 'Bonus', { min: 0 }), PensionPct: r.pct('pension', 'Employer pension'),
        Healthcare: r.num('health', 'Healthcare', { min: 0 }), OtherBenefit: r.num('other', 'Other benefits', { min: 0 }) };
      const cur = r.currency('currency'); if (cur && hasCur) values.Currency = cur;
      row.name = name;
      row.detail = [values.Salary !== null ? `${T.formatMoney(values.Salary, 0, cur || d.base)} a year` : '', values.Role, dateText(start, end), scenario === 'All' ? '' : scenario].filter(Boolean).join(' · ');
      // the same person: the same start date, or the only record with that name on both sides
      const k = k2(name, scenario), mine = d.Employees.rows.filter(e => k2(e.Name, e.Scenario) === k);
      const old = mine.find(e => !used.has(e) && start !== null && T.num(e.StartDate) === start) || (mine.length === 1 && inFile.get(k) === 1 ? mine[0] : null);
      if (!old && mine.length && start === null) row.messages.push(`${mine.length > 1 ? 'Several records have' : 'There’s already a record with'} this name: give the start date`);
      if (old) used.add(old);
      const s = start ?? (old ? T.num(old.StartDate) : T.num(fixed.StartDate) || T.num(d.values._PlanStart)), e = end ?? (old ? T.num(old.EndDate) : null);
      if (s && e && e < s) row.messages.push('The end date is before the start');
      if (!old && values.Salary === null && !r.has('salary')) row.messages.push('No salary');
      if (!old && !s) row.messages.push('No start date');
      if (row.messages.length) continue;
      if (old) { updateRow(row, 'Employees', old, values); continue; }
      if (start === null) row.notes.push(`Starts ${T.formatDate(s)} (the plan start)`);
      const add = Object.assign({ EmployeeID: nextId('Employees', T.IDS.employee) }, values, { Scenario: scenario, StartDate: s, PensionPct: values.PensionPct ?? (filled(fixed.Pension) ? importPct(String(fixed.Pension) + '%') : null) });
      if (hasCur) add.Currency = cur || d.base;
      row.ops.push(addOp('Employees', add));
    }
    return result(rows, { dateFormat: fmt });
  }
  target('Payroll', {
    label: 'Payroll', area: 'payroll', one: 'employee', many: 'employees', fields: EMPLOYEE_FIELDS, check: checkEmployees, tables: ['Employees'], values: ['_PlanStart'], ensure: store => store.ensureColumns('Employees', ['Currency']),
    hint: 'Employees and their yearly pay, one line each. A person is matched by name and scenario, and by start date if they have more than one record. Employer NI is worked out by Antic, so leave it out. Keep the file private: it holds personal pay details.',
    fresh: () => ({ fixed: { Scenario: 'All', Per: 'year', Pension: '3' }, aliases: {} }),
    choices: def => [Object.assign(scenarioChoice(def, true), { required: false }), { k: 'Per', label: 'Salaries in the file are', opts: [['year', 'A year'], ['month', 'A month (× 12)']] }, { k: 'Pension', label: 'Employer pension %', input: true, hint: 'For new employees where the file gives none' }],
    columns: stdColumns('Employee'),
    exportRows: d => d.Employees.rows.map(e => [e.Name, e.Role || '', e.Scenario || '', T.num(e.StartDate) ?? '', T.num(e.EndDate) ?? '', T.num(e.Salary) ?? '', T.num(e.Bonus) ?? '', T.num(e.PensionPct) !== null ? `${+(T.num(e.PensionPct) * 100).toFixed(4)}%` : '', T.num(e.Healthcare) ?? '', T.num(e.OtherBenefit) ?? '', e.Currency || ''])
  });

  // ======================================================================= funding
  const FUNDING_FIELDS = [
    F('source', 'Investor or lender', ['source', 'lender', 'investor', 'name', 'bank'], { required: true }), F('type', 'Type', ['funding type'], { hint: 'Equity, Loan or Grant' }), F('amount', 'Amount', ['amount received', 'principal', 'value'], { required: true }),
    F('start', 'Date', ['start date', 'received', 'date received', 'drawdown date', 'start'], { required: true, date: true }), F('end', 'Until', ['end date', 'end'], { date: true }), F('frequency', 'Received', ['frequency'], { hint: 'Once, Monthly, Quarterly or Annual' }),
    F('interest', 'Interest %', ['interest', 'interest rate', 'rate', 'apr']), F('months', 'Repaid over (months)', ['months', 'term', 'term (months)', 'repay months', 'repayment months'], { hint: 'Needed for a loan' }),
    F('scenario', 'Scenario'), F('version', 'Version'), F('currency', 'Currency', ['currency code']), F('notes', 'Notes', ['description', 'purpose'])
  ];
  function checkFunding(records, def, d) {
    const fixed = def.fixed || {}, nextId = idMaker(d), fmt = dateOrder(records, def, ['start', 'end']), types = d.FundingTypes.rows.map(t => t.Type), rows = [], hasCur = d.Funding.columns.includes('Currency');
    const key = (s, v, src, ty, st) => [s, norm(v), norm(src), ty, st].join('|');
    const match = nthMatcher(d.Funding.rows, f => key(f.Scenario, f.Version, f.Source, f.Type, T.num(f.StartDate)));
    for (const rec of records) {
      const row = newRow(rec), r = reader(rec, row, def, d, fmt); rows.push(row);
      const source = r.text('source', 120);
      if (!source && !r.has('amount')) { row.action = 'skip'; continue; }
      if (!source) row.messages.push('No investor or lender');
      const type = r.choice('type', 'Type', types, [[/loan|debt|overdraft|mortgage/i, 'Loan'], [/equity|share|capital|invest/i, 'Equity'], [/grant/i, 'Grant']]) || (r.has('type') ? null : fixed.Type || null);
      if (!type && !r.has('type')) row.messages.push('Choose a type');
      const amount = r.num('amount', 'Amount', { min: 0 }); if (amount === null && !r.has('amount')) row.messages.push('No amount');
      const start = r.date('start', 'Date'), end = r.date('end', 'Until'); if (start === null && !r.has('start')) row.messages.push('No date');
      if (start !== null && end !== null && end < start) row.messages.push('Until is before the date');
      const scenario = r.choice('scenario', 'Scenario', SCENARIOS, scenarioWords) || (r.has('scenario') ? null : fixed.Scenario || null); if (!scenario && !r.has('scenario')) row.messages.push('Choose a scenario');
      const version = r.text('version', 40) || fixed.Version || null, freq = r.choice('frequency', 'Received', FREQS, freqWords);
      const interest = r.pct('interest', 'Interest'), months = r.num('months', 'Repaid over', { min: 1, int: true }), cur = r.currency('currency');
      row.name = source; row.detail = [type, amount === null ? '' : T.formatMoney(amount, 0, cur || d.base), dateText(start, end), scenario, version].filter(Boolean).join(' · ');
      if (row.messages.length) continue;
      const old = match(key(scenario, version, source, type, start));
      if (type === 'Loan' && months === null && !(old && T.num(old.RepayMonths))) { row.messages.push('A loan needs the months it’s repaid over'); continue; }
      if (type !== 'Loan' && (interest || months)) row.notes.push('Interest and repayments are only for loans: left out');
      const values = { Amount: amount, EndDate: end, Frequency: freq, InterestPct: type === 'Loan' ? interest : null, RepayMonths: type === 'Loan' ? months : null, Description: r.text('notes') || null };
      if (cur && hasCur) values.Currency = cur;
      if (old) { updateRow(row, 'Funding', old, values); continue; }
      const add = Object.assign({ FundingID: nextId('Funding', T.IDS.funding), Scenario: scenario, Version: version, Source: source, Type: type, StartDate: start }, values, { Frequency: freq || 'Lump sum' });
      if (hasCur) add.Currency = cur || d.base;
      row.ops.push(addOp('Funding', add));
    }
    return result(rows, { dateFormat: fmt });
  }
  target('Funding', {
    label: 'Funding', area: 'funding', one: 'funding item', many: 'funding items', fields: FUNDING_FIELDS, check: checkFunding, tables: ['Funding', 'FundingTypes'], ensure: store => store.ensureColumns('Funding', ['Currency']),
    hint: 'Equity, loans and grants, one line each. A line is matched to the one in Antic with the same scenario, version, lender, type and date.',
    fresh: () => ({ fixed: { Scenario: '', Version: '', Type: '' }, aliases: {} }),
    choices: (def, d) => [scenarioChoice(def), versionChoice, { k: 'Type', label: 'Type', opts: [['', 'The file says']].concat(d.FundingTypes.rows.map(t => [t.Type, t.Type])), hint: 'Where the file gives none' }],
    columns: stdColumns('Investor or lender'),
    exportRows: d => d.Funding.rows.map(f => [f.Source, f.Type || '', T.num(f.Amount) ?? '', T.num(f.StartDate) ?? '', T.num(f.EndDate) ?? '', f.Frequency || '', T.num(f.InterestPct) !== null ? `${+(T.num(f.InterestPct) * 100).toFixed(4)}%` : '', T.num(f.RepayMonths) ?? '', f.Scenario || '', f.Version || '', f.Currency || '', f.Description || ''])
  });

  // ======================================================================= stock purchases
  const PURCHASE_FIELDS = [
    F('element', 'Element', ['element code', 'code', 'item', 'component', 'material', 'product/service'], { required: true, hint: 'Its code or name' }), F('supplier', 'Supplier', ['vendor', 'supplier name'], { hint: 'Needed when the element has more than one' }),
    F('qty', 'Qty', ['quantity', 'units', 'qty ordered'], { required: true }), F('cost', 'Unit cost', ['rate', 'unit price', 'cost', 'price'], { hint: 'In the supplier’s currency for this element. Blank: the price break for the quantity' }),
    F('date', 'Order date', ['date', 'purchase date', 'po date', 'transaction date'], { required: true, date: true }), F('due', 'Delivery date', ['due date', 'expected date', 'delivery', 'received date'], { date: true, hint: 'Blank: the order date plus the lead time' }),
    F('status', 'Status', [], { hint: 'Ordered or Received' }), F('ref', 'Reference', ['po number', 'purchase order', 'num', 'ref', 'order no', 'po no.']), F('scenario', 'Scenario'), F('version', 'Version'), F('note', 'Note', ['memo', 'description'])
  ];
  function checkPurchases(records, def, d) {
    const fixed = def.fixed || {}, aliases = def.aliases || {}, nextId = idMaker(d), fmt = dateOrder(records, def, ['date', 'due']), unknown = { element: new Map(), supplier: new Map() }, rows = [];
    const els = d.Elements.rows.filter(e => e.Status !== 'Deleted'), byId = T.byKey(els, 'ElementID'), byCode = new Map(els.filter(e => filled(e.Code)).map(e => [codeKey(e.Code), e]));
    const byName = new Map(); for (const e of els) byName.set(norm(e.Name), byName.has(norm(e.Name)) ? 'many' : e);
    const stocked = T.stockedTest(d.Elements.rows, d.ElementTypes.rows);
    const key = p => [p.Scenario, norm(p.Version), p.ElementID, p.SourceID, filled(p.Ref) ? 'r:' + norm(p.Ref) : 'd:' + T.num(p.OrderDate)].join('|');
    const match = nthMatcher(d.StockPurchases.rows, key);
    for (const rec of records) {
      const row = newRow(rec), r = reader(rec, row, def, d, fmt); rows.push(row);
      const en = r.text('element', 120); if (!en && !r.has('qty')) { row.action = 'skip'; continue; }
      let el = byCode.get(codeKey(en)) || byId.get((aliases.element || {})[norm(en)]) || byName.get(norm(en)) || byName.get(norm(en.split(':').pop())) || null;
      if (el === 'many') { row.messages.push(`More than one element is called “${en}”: use its code`); el = null; }
      else if (!el) { unknown.element.set(norm(en), en); row.messages.push(en ? `Element “${en}” isn’t in Antic` : 'No element'); }
      else if (!stocked(el.ElementID)) row.messages.push(`${el.Name} isn’t stocked (it’s a charge), so it can’t be bought for stock`);
      const sn = r.text('supplier', 120), sup = sn ? lookup(d.supplierByName, aliases.supplier, sn, id => d.entityById.get(id)) : null;
      if (sn && !sup) { unknown.supplier.set(norm(sn), sn); row.messages.push(`Supplier “${sn}” isn’t in Antic`); }
      let src = null;
      if (el && (!sn || sup)) {
        const all = d.ElementSources.rows.filter(s => s.ElementID === el.ElementID && (s.Status || 'Active') === 'Active' && (!sup || s.SupplierID === sup.EntityID));
        if (all.length === 1 || (all.length && sup)) src = all[0];
        else row.messages.push(all.length ? `${el.Name} has ${all.length} suppliers: say which` : `${sup ? `${sup.Name} isn’t a source of ${el.Name}` : `${el.Name} has no active source`}: add it under Products › Elements`);
      }
      const qty = r.num('qty', 'Qty'); if (qty === null ? !r.has('qty') : qty <= 0) row.messages.push('Qty must be more than 0');
      const cost = r.num('cost', 'Unit cost', { min: 0 }), date = r.date('date', 'Order date'), due = r.date('due', 'Delivery date');
      if (date === null && !r.has('date')) row.messages.push('No order date');
      if (date !== null && due !== null && due < date) row.messages.push('Delivery is before the order date');
      const status = r.choice('status', 'Status', T.PURCHASE_STATUSES, [[/receiv|deliver|closed|billed|complete/i, 'Received'], [/order|open|pending|draft|approved/i, 'Ordered']]) || (r.has('status') ? null : fixed.Status || 'Ordered');
      const scenario = r.choice('scenario', 'Scenario', T.STOCK_SCENARIOS, scenarioWords) || (r.has('scenario') ? null : fixed.Scenario || null); if (!scenario && !r.has('scenario')) row.messages.push('Choose a scenario');
      const version = r.text('version', 40) || fixed.Version || null, ref = r.text('ref', 60) || null;
      row.name = el ? el.Name : en; row.detail = [qty !== null ? `${T.formatQty(qty)} units` : '', src ? (d.entityById.get(src.SupplierID) || {}).Name : sn, dateText(date), status, scenario, ref].filter(Boolean).join(' · ');
      if (row.messages.length) continue;
      const rec_ = { Scenario: scenario, Version: version, ElementID: el.ElementID, SourceID: src.SourceID, Ref: ref, OrderDate: date };
      const old = match(key(rec_)), values = { Qty: qty, UnitCost: cost, OrderDate: date, DeliveryDate: due, Note: r.text('note') || null, Status: old && !r.has('status') ? null : status };
      if (old) { updateRow(row, 'StockPurchases', old, values); continue; }
      row.ops.push(addOp('StockPurchases', Object.assign({ PurchaseID: nextId('StockPurchases', T.IDS.stockPurchase), ProductID: null, Currency: src.Currency || d.base }, rec_, values)));
    }
    return result(rows, { dateFormat: fmt, unknown: { element: [...unknown.element.values()], supplier: [...unknown.supplier.values()] } });
  }
  target('Purchases', {
    label: 'Stock purchases', area: 'stock', one: 'stock purchase', many: 'stock purchases', fields: PURCHASE_FIELDS, check: checkPurchases,
    tables: ['StockPurchases', 'Elements', 'ElementTypes', 'ElementSources', 'Entities'], ensure: async store => { await T.ensureStockTables(store); await store.ensureColumns('Elements', ['Code']); },
    hint: 'Purchases of elements for stock, such as open purchase orders, one line per element. The element and its supplier must already be in Antic (import the product structure first). A line is matched by its reference and element, or by order date where there’s no reference.',
    fresh: () => ({ fixed: { Scenario: '', Version: '', Status: 'Ordered' }, aliases: { element: {}, supplier: {} } }),
    choices: def => [Object.assign(scenarioChoice(def, true), { hint: 'All: the purchase is in every scenario' }), versionChoice, { k: 'Status', label: 'Status', opts: T.PURCHASE_STATUSES.map(s => [s, s]), hint: 'Where the file gives none' }],
    unknownKinds: [{ kind: 'element', title: 'Elements', idKey: 'ElementID', list: d => d.Elements.rows.filter(e => e.Status !== 'Deleted').map(e => ({ ElementID: e.ElementID, Name: filled(e.Code) ? `${e.Code} · ${e.Name}` : e.Name })), none: 'Not matched (rows left out)' },
      Object.assign({}, SUPPLIERS_KIND, { create: null })],
    columns: stdColumns('Element'),
    exportRows: d => { const el = T.byKey(d.Elements.rows, 'ElementID'), src = T.byKey(d.ElementSources.rows, 'SourceID'); return d.StockPurchases.rows.filter(p => el.has(p.ElementID)).map(p => [el.get(p.ElementID).Code || el.get(p.ElementID).Name, (d.entityById.get((src.get(p.SourceID) || {}).SupplierID) || {}).Name || '',
      T.num(p.Qty) ?? '', T.num(p.UnitCost) ?? '', T.num(p.OrderDate) ?? '', T.num(p.DeliveryDate) ?? '', p.Status || '', p.Ref || '', p.Scenario || '', p.Version || '', p.Note || '']); }
  });

  // ======================================================================= Import sheets (a template, or an export to change and bring back)
  const sheetTable = key => 'ImpData' + key;
  /** Puts this target's Import sheet in the workbook, with its headings: blank, or filled with what's in Antic now */
  T.writeImportSheet = async function (store, key, d, filled_) {
    const t = T.IMPORT_TARGETS[key], cols = t.fields.map(f => f.label);
    await store.ensureTable(`Import ${t.label}`.slice(0, 31), sheetTable(key), cols, `Import: ${t.label}`, 'Fill in this table, then in Antic: Import data › ' + t.label + ' › Use the Import sheet. Use names and codes, never Antic’s IDs.');
    const rows = filled_ ? t.exportRows(d).map(r => Object.fromEntries(cols.map((c, i) => [c, r[i] === '' ? null : r[i]]))) : [];
    await store.replaceRows(sheetTable(key), rows, Object.fromEntries(t.fields.filter(f => f.date).map(f => [f.label, 'dd/mm/yyyy'])));
    return rows.length;
  };
  /** Its rows of cells (headings first), or null when there's no filled-in sheet */
  T.readImportSheet = async function (store, key) {
    let t; try { t = (await store.loadTables([sheetTable(key)]))[sheetTable(key)]; } catch (e) { return null; }
    return t && t.rows.length ? [t.columns].concat(t.rows.map(r => t.columns.map(c => r[c]))) : null;
  };

  // the order the choices are listed in: the order to load a new business in
  const ORDER = ['Accounts', 'Terms', 'Defaults', 'Entities', 'Contracts', 'Structure', 'Products', 'Purchases', 'Orders', 'Overheads', 'Payroll', 'Funding'];
  T.importTargetList = () => ORDER.filter(k => T.IMPORT_TARGETS[k]).concat(Object.keys(T.IMPORT_TARGETS).filter(k => !ORDER.includes(k))).map(k => [k, T.IMPORT_TARGETS[k]]);
})(window.T);

/* Antic add-in: Overheads screen - operating costs (Overheads table) - and the Accounts & groups
 * screen (Administration): the chart of accounts (Accounts) and account groups (AccountGroups). */
window.T = window.T || {};
T.screens = T.screens || {};

(function (T) {
  'use strict';
  const { h } = T;
  const SCENARIOS = ['Budget', 'Forecast', 'Actual'];
  const FREQS = ['Lump sum', 'Monthly', 'Quarterly', 'Annual'];

  function accountOptions(data) {
    // grouped by section, then group: [AccountID, name, "Section - Group"]
    return data.Accounts.rows.slice()
      .sort((a, b) => String(a.Section).localeCompare(b.Section) || String(a.Group).localeCompare(b.Group) || String(a.Name).localeCompare(b.Name))
      .map(a => [a.AccountID, a.Name, `${a.Section || 'No section'} · ${a.Group || 'No group'}`]);
  }

  // ======================================================================= Overheads
  const overheads = T.recordView({
    table: 'Overheads', key: 'OverheadID', idFmt: T.IDS.overhead, noun: 'overhead', listLabel: 'Overheads',
    tables: ['Overheads', 'Accounts', 'Entities', 'Fx'],
    values: ['VatRate', '_PlanStart', 'Plan_End', '_CreditorDelay'],
    searchPlaceholder: 'Search description, account or supplier',
    async loadMore(store, data) { data.vat = T.vatRules(await T.readVat(store), data.Entities.rows); },
    prepare(data) {
      data.accountById = T.byKey(data.Accounts.rows, 'AccountID');
      data.suppliers = data.Entities.rows.filter(e => e.Relationship === 'Supplier').sort((a, b) => String(a.Name).localeCompare(b.Name));
      data.supplierById = T.byKey(data.suppliers, 'EntityID');
      data.versions = [...new Set(data.Overheads.rows.map(r => r.Version).filter(Boolean))].sort();
    },
    filters: [
      { id: 'scenario', kind: 'segmented', all: 'All', options: () => SCENARIOS.map(s => [s, s]), test: (r, v) => r.Scenario === v },
      { id: 'section', kind: 'select', all: 'All sections', options: data => [...new Set(data.Accounts.rows.map(a => a.Section).filter(Boolean))].sort().map(s => [s, s]),
        test: (r, v, data) => (data.accountById.get(r.AccountID) || {}).Section === v }
    ],
    searchText: (r, data) => [r.OverheadID, r.Description, (data.accountById.get(r.AccountID) || {}).Name, (data.supplierById.get(r.SupplierID) || {}).Name, r.Version].join(' '),
    sort: (a, b) => (Number(b.StartDate) || 0) - (Number(a.StartDate) || 0) || String(a.OverheadID).localeCompare(b.OverheadID),
    item: (r, data) => ({
      title: r.Description,
      sub: `${r.OverheadID} · ${(data.accountById.get(r.AccountID) || {}).Name || r.AccountID} · ${r.Frequency} from ${T.formatDate(r.StartDate)}`,
      badge: `${r.Scenario} ${T.formatMoney(r.Amount, 0, r.Currency || data.base)}`, badgeClass: r.Scenario === 'Actual' ? 'customer' : 'type'
    }),
    countNote: (rows, data) => { const curs = [...new Set(rows.map(r => r.Currency || data.base))]; return curs.length > 1 ? 'in ' + curs.join(', ') : 'total ' + T.formatMoney(rows.reduce((s, r) => s + (Number(r.Amount) || 0), 0), 0, curs[0]) + ' per occurrence'; },
    defaults: (data, f) => ({ Scenario: f.scenario || 'Budget', Frequency: 'Monthly', Currency: data.base, StartDate: data.values._PlanStart || null }),
    sections: [
      { title: 'Cost', keys: ['Description', 'AccountID', 'SupplierID', 'Amount', 'VatRate', 'Currency'] },
      { title: 'When', keys: ['Scenario', 'Version', 'Frequency', 'StartDate', 'EndDate', 'PayDays'] }
    ],
    fields: [
      { k: 'Description', label: 'Description', kind: 'text', required: true, span: true },
      { k: 'AccountID', label: 'Account', kind: 'select', required: true, span: true, rerender: true, options: accountOptions,
        hint: (d, data) => { const a = data.accountById.get(d.AccountID); return a ? `P&L: ${a.Section} · ${a.Group}` : 'The account sets where the cost appears in the P&L (new accounts: Administration > Accounts & groups)'; } },
      { k: 'SupplierID', label: 'Supplier', kind: 'select', blank: 'None', rerender: true, options: data => data.suppliers.map(s => [s.EntityID, s.Name]), hint: 'Optional. Choosing one fills in its currency.',
        onChange: (d, data) => { const s = data.supplierById.get(d.SupplierID); if (s && s.Currency) d.Currency = String(s.Currency); } },
      { k: 'Amount', label: 'Amount (net of VAT)', kind: 'money', currencyKey: 'Currency', required: true, hint: 'Per occurrence. A negative amount is a refund or credit.' },
      { k: 'VatRate', label: 'VAT rate', kind: 'pct', min: 0, max: 100,
        hint: (d, data) => { const st = data.vat.status(d.SupplierID), s = data.supplierById.get(d.SupplierID);
          return s && st !== 'Yes' ? `${s.Name} ${st === 'No' ? 'isn’t VAT registered' : 'is overseas'}, so no VAT is charged whatever the rate here`
            : `Blank uses ${s ? 'the supplier’s' : 'the business’s'} rate, ${T.formatPct(data.vat.rateOf(d.SupplierID), 1)}. Enter 0 for costs without VAT, such as insurance or bank charges.`; } },
      { k: 'Currency', label: 'Currency', kind: 'select', required: true, rerender: true, options: data => data.currencies.map(c => [c, c]), hint: 'Kept as entered; reports convert it' },
      { k: 'Scenario', label: 'Scenario', kind: 'select', required: true, options: () => SCENARIOS.map(s => [s, s]) },
      { k: 'Version', label: 'Version', kind: 'datalist', options: data => data.versions.map(v => [v]), hint: 'Optional, e.g. FC Q3-26' },
      { k: 'Frequency', label: 'Frequency', kind: 'select', required: true, rerender: true, options: () => FREQS.map(s => [s, s]) },
      { k: 'StartDate', label: 'Date', kind: 'date', required: true },
      { k: 'EndDate', label: 'Until', kind: 'date', show: d => d.Frequency && d.Frequency !== 'Lump sum', hint: 'Blank means until the plan end' },
      { k: 'PayDays', label: 'Paid after', kind: 'number', int: true, min: 0, affix: 'days',
        hint: (d, data) => { const s = data.supplierById.get(d.SupplierID); return `Blank uses ${s && s.PaymentDays ? `the supplier's ${s.PaymentDays} days` : `the creditor delay (${data.values._CreditorDelay} days)`}`; } }
    ],
    heading: (d, data, isNew) => isNew ? 'New overhead' : (d.Description || d.OverheadID),
    validate(d, data, errors, val) {
      const s = val('StartDate'), e = val('EndDate');
      if (s !== null && e !== null && e < s) errors.EndDate = 'Must be on or after the start';
    },
    summary(d, data, val) {
      const amount = val('Amount'), start = val('StartDate');
      if (amount === null || start === null || !d.Frequency) return null;
      const end = val('EndDate') ?? data.values.Plan_End;
      const times = T.occurrences(start, end, T.FREQ_STEP[d.Frequency]);
      const income = (data.accountById.get(d.AccountID) || {}).Section === 'Other income';
      let tax = 0, lost = 0;   // VAT over all the occurrences, and how much of it can't be reclaimed
      for (const t of times) { const x = income ? data.vat.income(d.SupplierID, t, val('VatRate')) : data.vat.bought(d.SupplierID, t, val('VatRate')); tax += amount * x.charged; lost += amount * x.cost; }
      const stat = (label, value, note) => h('div.stat', h('span.stat-label', label), h('span.stat-value', value), note ? h('span.hint', note) : null);
      return h('section.card',
        h('h3', 'Total'),
        h('div.stats',
          stat('Occurrences', String(times.length), times.length ? `${T.formatDate(times[0])} – ${T.formatDate(times[times.length - 1])}` : 'None before the end date'),
          stat('Net cost', T.formatMoney(amount * times.length, 2, d.Currency || data.base)),
          stat('VAT', T.formatMoney(tax, 2, d.Currency || data.base), !tax ? 'None charged' : lost ? (Math.abs(lost - tax) < 0.005 ? 'Can’t be reclaimed, so part of the cost' : `${T.formatMoney(lost, 2, d.Currency || data.base)} of it can’t be reclaimed`) : income ? 'Owed to HMRC' : 'Reclaimed'),
          stat('Monthly average', T.formatMoney(d.Frequency === 'Lump sum' ? amount : amount / T.FREQ_STEP[d.Frequency], 2, d.Currency || data.base))));
    },
    onDuplicate: copy => { copy.Description = copy.Description ? copy.Description + ' (copy)' : ''; }
  });

  // ======================================================================= Accounts
  const accounts = T.recordView({
    table: 'Accounts', key: 'AccountID', idFmt: T.IDS.account, noun: 'account', listLabel: 'Accounts', duplicate: false,
    tables: ['Accounts', 'AccountGroups', 'Overheads', 'Elements', 'ElementTypes'],
    ensureColumns: ['Code'],   // the accounting system's nominal code (11/12/2026)
    searchPlaceholder: 'Search accounts or codes',
    prepare(data) { data.groupById = T.byKey(data.AccountGroups.rows, 'GroupID'); },
    filters: [{ id: 'section', kind: 'select', all: 'All sections', options: data => [...new Set(data.AccountGroups.rows.map(g => g.Section).filter(Boolean))].sort().map(s => [s, s]),
      test: (r, v, data) => (data.groupById.get(r.GroupID) || {}).Section === v }],
    searchText: (r, data) => [r.AccountID, r.Code, r.Name, (data.groupById.get(r.GroupID) || {}).Name].join(' '),
    sort: (a, b) => String(a.Name).localeCompare(b.Name),
    item: (r, data) => { const g = data.groupById.get(r.GroupID) || {}; return { title: T.accountLabel(r), sub: `${r.AccountID} · ${g.Name || 'No group'}`, badge: g.Section || 'No section', badgeClass: g.Section ? 'type' : 'warn' }; },
    fields: [
      { k: 'Name', label: 'Account name', kind: 'text', required: true, unique: true, span: true },
      { k: 'Code', label: 'Nominal code', kind: 'text', unique: true, hint: 'Optional: the code in your accounting system, for example 5000. Shown before the name.' },
      { k: 'GroupID', label: 'Group', kind: 'select', required: true, span: true, rerender: true,
        options: data => data.AccountGroups.rows.slice().sort((a, b) => String(a.Section).localeCompare(b.Section) || String(a.Name).localeCompare(b.Name)).map(g => [g.GroupID, g.Name, g.Section]),
        hint: (d, data) => { const g = data.groupById.get(d.GroupID); return g ? `Appears under ${g.Section} in the P&L` : 'The group sets where the account appears in the P&L'; } }
    ],
    heading: (d, data, isNew) => isNew ? 'New account' : (d.Name || d.AccountID),
    blockDelete: (r, data) => data.Overheads.rows.some(o => o.AccountID === r.AccountID) ? 'Used by overheads - move them to another account first'
      : data.Elements.rows.some(e => e.AccountID === r.AccountID) || data.ElementTypes.rows.some(e => e.AccountID === r.AccountID) ? 'Used as the nominal code of elements or element types - change them first' : null,
    usageNote: (r, data) => {
      const n = data.Overheads.rows.filter(o => o.AccountID === r.AccountID).length;
      const e = data.Elements.rows.filter(x => x.AccountID === r.AccountID).length, ty = data.ElementTypes.rows.filter(x => x.AccountID === r.AccountID).map(x => x.Type);
      const parts = [n ? ` overhead${n > 1 ? 's' : ''}` : null, e ? ` element${e > 1 ? 's' : ''}` : null, ty.length ? `the default for ${ty.join(', ')}` : null].filter(Boolean);
      return parts.length ? `Used by ${parts.join(', ')}.` : 'Not used yet.';
    }
  });

  // ======================================================================= Groups
  const groups = T.recordView({
    table: 'AccountGroups', key: 'GroupID', idFmt: T.IDS.group, noun: 'group', listLabel: 'Account groups', duplicate: false,
    tables: ['AccountGroups', 'Accounts', 'Sections'],
    searchPlaceholder: 'Search groups',
    filters: [{ id: 'section', kind: 'segmented', all: 'All', options: data => data.Sections.rows.map(s => [s.Section, s.Section]), test: (r, v) => r.Section === v }],
    searchText: r => [r.GroupID, r.Name].join(' '),
    sort: (a, b) => String(a.Section).localeCompare(b.Section) || String(a.Name).localeCompare(b.Name),
    item: (r, data) => ({ title: r.Name, sub: `${r.GroupID} · ${data.Accounts.rows.filter(a => a.GroupID === r.GroupID).length} accounts`, badge: r.Section, badgeClass: 'type' }),
    defaults: (data, f) => ({ Section: f.section || 'Overheads' }),
    fields: [
      { k: 'Name', label: 'Group name', kind: 'text', required: true, unique: true, span: true },
      { k: 'Section', label: 'P&L section', kind: 'select', required: true, span: true, options: data => data.Sections.rows.map(s => [s.Section, s.Section]),
        hint: 'Cost of sales is taken off revenue for gross profit; the rest are below gross profit' }
    ],
    heading: (d, data, isNew) => isNew ? 'New group' : (d.Name || d.GroupID),
    blockDelete: (r, data) => data.Accounts.rows.some(a => a.GroupID === r.GroupID) ? 'Has accounts - move them to another group first' : null,
    usageNote: (r, data) => { const n = data.Accounts.rows.filter(a => a.GroupID === r.GroupID); return n.length ? `Accounts: ${n.map(a => a.Name).join(', ')}.` : 'No accounts in this group yet.'; }
  });

  // ======================================================================= Cost of sales (docs/cogs-nominal-codes-proposal.md)
  // The cost of sales model: its types (groups in the Cost of sales section) and codes (their accounts), the set-up that
  // adds the standard types, and each element type's default code and Stocked setting. Elements override on Products.
  const cogs = {
    async mount(root, store) {
      try { await T.ensureCogsColumns(store); } catch (e) { /* view only */ }
      try { await T.ensureStockedColumns(store); } catch (e) { /* view only */ }
      let data;
      async function load() { data = await store.loadTables(['AccountGroups', 'Accounts', 'ElementTypes', 'Elements']); }
      const body = h('div');
      root.replaceChildren(body);
      async function setup(plan) {
        if (!(await T.confirm(`Make the ${plan.lines.length} change${plan.lines.length === 1 ? '' : 's'} listed on this tab? Groups that are renamed keep their accounts.`, { title: 'Cost of sales model', ok: 'Set it up' }))) return;
        try { await T.runCogsSetup(store, plan); T.toast('Cost of sales model set up. Build model to see the Trading account.'); await load(); render(); }
        catch (e) { T.toast('Couldn’t set it up: ' + (e.message || e), 'bad'); }
      }
      async function setType(type, values) {
        try { await store.updateRows('ElementTypes', 'Type', [{ key: type, values }]); await load(); render(); T.toast(`Saved the default for ${type}`); }
        catch (e) { T.toast('Couldn’t save it: ' + (e.message || e), 'bad'); }
      }
      function render() {
        const groups = data.AccountGroups.rows, accounts = data.Accounts.rows, types = data.ElementTypes.rows.filter(t => t.Type);
        const list = T.cogsAccounts(accounts, groups);
        const plan = T.cogsSetupPlan({ AccountGroups: groups, Accounts: accounts, ElementTypes: types });
        const resolve = T.cogsResolver({ AccountGroups: groups, Accounts: accounts, ElementTypes: types, Elements: [] });
        const dflt = resolve(null);
        const order = T.cogsLineOrder(groups);
        const cogsGroups = order.map(n => groups.find(g => g.Section === 'Cost of sales' && g.Name === n)).filter(Boolean);
        const hasTypeCol = (data.ElementTypes.columns || []).includes('AccountID'), hasStock = (data.ElementTypes.columns || []).includes('Stocked');
        const elCount = type => data.Elements.rows.filter(e => String(e.Type || '').trim().toLowerCase() === String(type).trim().toLowerCase()).length;
        const own = data.Elements.rows.filter(e => e.AccountID).length;
        const defGroup = groups.find(g => g.Section === 'Cost of sales' && g.Name === dflt.line) || null;
        const groupOfType = t => { const x = t.AccountID && list.find(y => y.account.AccountID === t.AccountID); return x ? x.group : defGroup; };
        body.replaceChildren(...[
          h('p.lead', 'The Trading account splits cost of sales by type and nominal code. Each element of a product takes its element type’s default code, unless the element has its own (Products › Elements › Nominal code).'),
          plan.lines.length ? h('section.card', h('h3', 'Set up the cost of sales model'),
            h('p.hint', 'This adds the standard types (Direct product costs, Packaging and freight, Direct sales costs, Fees and licensing, Direct production costs), a starter code under each, and default codes for your element types. It never changes a type or code that’s already set up:'),
            h('ul.small', plan.lines.map(l => h('li', l))),
            h('button.primary', { 'data-write': '', onclick: () => setup(plan) }, 'Set it up')) : null,
          h('section.card', h('h3', 'Cost of sales types and codes'),
            cogsGroups.length ? h('div.table-wrap', h('table.data.left-text.wrap', h('thead', h('tr', ['Type', 'Nominal codes', 'Element types'].map(x => h('th', x)))),
              h('tbody', cogsGroups.map(g => h('tr', h('td', h('strong', g.Name), h('div.muted.small', g.GroupID)),
                h('td', list.filter(x => x.group === g).map(x => T.accountLabel(x.account)).join(', ') || h('span.warn-text', 'No code yet: add an account in this group')),
                h('td', types.filter(t => groupOfType(t) === g).map(t => t.Type).join(', ') || '—'))))))
              : h('p.empty.small', 'No account groups in the Cost of sales section yet.'),
            h('p.hint', `Anything without a code goes to ${dflt.account ? `${dflt.line} (${dflt.account})` : dflt.line}. Add types under Groups (section Cost of sales) and codes under Accounts.`)),
          h('section.card', h('h3', 'Element types'),
            !hasTypeCol ? h('p.notice.small', 'Your role can’t add the columns this needs. Ask someone with Edit on Accounts & groups to open this tab once.') : null,
            types.length ? h('div.table-wrap', h('table.data.left-text', h('thead', h('tr', ['Element type', 'Default nominal code', 'Stock', 'Elements'].map(x => h('th', x)))),
              h('tbody', types.map(t => h('tr', h('td', t.Type),
                h('td', hasTypeCol ? T.choiceList([['', `Business default (${dflt.account || dflt.line})`], ...list.map(x => [x.account.AccountID, `${T.accountLabel(x.account)} · ${x.group.Name}`])], t.AccountID || '', v => setType(t.Type, { AccountID: v || null }), { label: `Nominal code for ${t.Type}` }) : '—'),
                h('td', hasStock ? T.choiceList([['Yes', 'Held in stock'], ['No', 'Not stocked']], T.typeStocked(types, t.Type) ? 'Yes' : 'No', v => setType(t.Type, { Stocked: v }), { label: `Stock for ${t.Type}` }) : '—'),
                h('td.num', String(elCount(t.Type))))))))
              : h('p.empty.small', 'No element types yet (Products › Elements).'),
            h('p.hint', `${own ? `${own} element${own === 1 ? ' has' : 's have'} a code of their own. ` : ''}Changing a type’s default changes every element of that type without a code of its own, from the next Build model.`))
        ].filter(Boolean));
      }
      await load(); render();
      return { isDirty: () => false };
    }
  };

  // Overheads under Costs & funding; the chart of accounts under Administration
  T.screens.overheads = overheads;
  T.screens.accounts = T.tabbedScreen([
    { id: 'accounts', label: 'Accounts', view: accounts },
    { id: 'groups', label: 'Groups', view: groups },
    { id: 'cogs', label: 'Cost of sales', view: cogs }
  ]);
})(window.T);

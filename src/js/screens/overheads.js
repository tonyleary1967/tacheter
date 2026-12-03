/* Tacheter add-in: Overheads screen - operating costs (Overheads table) - and the Accounts & groups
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
    defaults: (data, f) => ({ Scenario: f.scenario || 'Budget', Frequency: 'Monthly', Currency: data.base, VatRate: data.values.VatRate, StartDate: data.values._PlanStart || null }),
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
      { k: 'VatRate', label: 'VAT rate', kind: 'pct', min: 0, max: 100 },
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
      const vat = val('VatRate') || 0;
      const stat = (label, value, note) => h('div.stat', h('span.stat-label', label), h('span.stat-value', value), note ? h('span.hint', note) : null);
      return h('section.card',
        h('h3', 'Total'),
        h('div.stats',
          stat('Occurrences', String(times.length), times.length ? `${T.formatDate(times[0])} – ${T.formatDate(times[times.length - 1])}` : 'None before the end date'),
          stat('Net cost', T.formatMoney(amount * times.length, 2, d.Currency || data.base)),
          stat('VAT', T.formatMoney(amount * times.length * vat, 2, d.Currency || data.base)),
          stat('Monthly average', T.formatMoney(d.Frequency === 'Lump sum' ? amount : amount / T.FREQ_STEP[d.Frequency], 2, d.Currency || data.base))));
    },
    onDuplicate: copy => { copy.Description = copy.Description ? copy.Description + ' (copy)' : ''; }
  });

  // ======================================================================= Accounts
  const accounts = T.recordView({
    table: 'Accounts', key: 'AccountID', idFmt: T.IDS.account, noun: 'account', listLabel: 'Accounts', duplicate: false,
    tables: ['Accounts', 'AccountGroups', 'Overheads'],
    searchPlaceholder: 'Search accounts',
    prepare(data) { data.groupById = T.byKey(data.AccountGroups.rows, 'GroupID'); },
    filters: [{ id: 'section', kind: 'select', all: 'All sections', options: data => [...new Set(data.AccountGroups.rows.map(g => g.Section).filter(Boolean))].sort().map(s => [s, s]),
      test: (r, v, data) => (data.groupById.get(r.GroupID) || {}).Section === v }],
    searchText: (r, data) => [r.AccountID, r.Name, (data.groupById.get(r.GroupID) || {}).Name].join(' '),
    sort: (a, b) => String(a.Name).localeCompare(b.Name),
    item: (r, data) => { const g = data.groupById.get(r.GroupID) || {}; return { title: r.Name, sub: `${r.AccountID} · ${g.Name || 'No group'}`, badge: g.Section || 'No section', badgeClass: g.Section ? 'type' : 'warn' }; },
    fields: [
      { k: 'Name', label: 'Account name', kind: 'text', required: true, unique: true, span: true },
      { k: 'GroupID', label: 'Group', kind: 'select', required: true, span: true, rerender: true,
        options: data => data.AccountGroups.rows.slice().sort((a, b) => String(a.Section).localeCompare(b.Section) || String(a.Name).localeCompare(b.Name)).map(g => [g.GroupID, g.Name, g.Section]),
        hint: (d, data) => { const g = data.groupById.get(d.GroupID); return g ? `Appears under ${g.Section} in the P&L` : 'The group sets where the account appears in the P&L'; } }
    ],
    heading: (d, data, isNew) => isNew ? 'New account' : (d.Name || d.AccountID),
    blockDelete: (r, data) => data.Overheads.rows.some(o => o.AccountID === r.AccountID) ? 'Used by overheads - move them to another account first' : null,
    usageNote: (r, data) => { const n = data.Overheads.rows.filter(o => o.AccountID === r.AccountID).length; return n ? `Used by ${n} overhead${n > 1 ? 's' : ''}.` : 'Not used by any overheads yet.'; }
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

  // Overheads under Costs & funding; the chart of accounts under Administration
  T.screens.overheads = overheads;
  T.screens.accounts = T.tabbedScreen([
    { id: 'accounts', label: 'Accounts', view: accounts },
    { id: 'groups', label: 'Groups', view: groups }
  ]);
})(window.T);

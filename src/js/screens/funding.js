/* Tacheter add-in: Funding screen - equity, loans and grants (Funding table). */
window.T = window.T || {};
T.screens = T.screens || {};

(function (T) {
  'use strict';
  const { h } = T;
  const FREQS = ['Lump sum', 'Monthly', 'Quarterly', 'Annual'];

  T.screens.funding = T.recordView({
    table: 'Funding', key: 'FundingID', idFmt: T.IDS.funding, noun: 'funding item', listLabel: 'Funding',
    tables: ['Funding', 'Scenarios', 'FundingTypes', 'Fx'],
    ensureColumns: ['Currency'],
    values: ['_PlanStart', 'Plan_End'],
    searchPlaceholder: 'Search source or description',
    emptyText: 'Choose a funding item, or add new equity, a loan or a grant.',
    prepare(data) { data.versions = [...new Set(data.Funding.rows.map(r => r.Version).filter(Boolean))].sort(); },
    filters: [{ id: 'scenario', kind: 'segmented', all: 'All', options: data => data.Scenarios.rows.map(s => [s.Scenario, s.Scenario]), test: (r, v) => r.Scenario === v }],
    searchText: r => [r.FundingID, r.Source, r.Type, r.Description, r.Version].join(' '),
    sort: (a, b) => (Number(a.StartDate) || 0) - (Number(b.StartDate) || 0),
    item: (r, data) => ({ title: r.Source, sub: `${r.FundingID} · ${r.Type} · ${r.Frequency} from ${T.formatDate(r.StartDate)}`, badge: `${r.Scenario} ${T.formatMoney(r.Amount, 0, r.Currency || data.base)}`, badgeClass: 'type' }),
    defaults: (data, f) => ({ Scenario: f.scenario || 'Budget', Type: 'Equity', Frequency: 'Lump sum', StartDate: data.values._PlanStart, Currency: data.base }),
    sections: [
      { title: 'Funding', keys: ['Source', 'Type', 'Amount', 'Currency', 'Description'] },
      { title: 'When', keys: ['Scenario', 'Version', 'Frequency', 'StartDate', 'EndDate'] },
      { title: 'Loan terms', keys: ['InterestPct', 'RepayMonths'] }
    ],
    fields: [
      { k: 'Source', label: 'Investor or lender', kind: 'text', required: true, span: true },
      { k: 'Type', label: 'Type', kind: 'select', required: true, rerender: true, options: data => data.FundingTypes.rows.map(t => [t.Type, `${t.Type} - ${t.Meaning}`]) },
      { k: 'Amount', label: 'Amount received', kind: 'money', currencyKey: 'Currency', required: true, min: 0, hint: 'Per occurrence' },
      { k: 'Currency', label: 'Currency', kind: 'select', rerender: true, options: data => data.currencies.map(c => [c, c]), hint: 'Kept as entered; reports convert it' },
      { k: 'Description', label: 'Notes', kind: 'text', span: true },
      { k: 'Scenario', label: 'Scenario', kind: 'select', required: true, options: data => data.Scenarios.rows.map(s => [s.Scenario, s.Scenario]) },
      { k: 'Version', label: 'Version', kind: 'datalist', options: data => data.versions.map(v => [v]) },
      { k: 'Frequency', label: 'Received', kind: 'select', required: true, rerender: true, options: () => FREQS.map(s => [s, s === 'Lump sum' ? 'Once' : s]) },
      { k: 'StartDate', label: 'Date', kind: 'date', required: true },
      { k: 'EndDate', label: 'Until', kind: 'date', show: d => d.Frequency && d.Frequency !== 'Lump sum', hint: 'Blank means until the plan end' },
      { k: 'InterestPct', label: 'Interest (per year)', kind: 'pct', min: 0, max: 100, show: d => d.Type === 'Loan' },
      { k: 'RepayMonths', label: 'Repaid over', kind: 'number', int: true, min: 1, affix: 'months', show: d => d.Type === 'Loan', hint: 'Equal monthly repayments, starting the month after the money is received' }
    ],
    heading: (d, data, isNew) => isNew ? 'New funding' : (d.Source || d.FundingID),
    validate(d, data, errors, val) {
      const s = val('StartDate'), e = val('EndDate');
      if (s !== null && e !== null && e < s) errors.EndDate = 'Must be on or after the start';
      if (d.Type === 'Loan' && !String(d.RepayMonths).trim()) errors.RepayMonths = 'Required for a loan';
    },
    summary(d, data, val) {
      const amount = val('Amount'), start = val('StartDate');
      if (amount === null || start === null || !d.Frequency) return null;
      const times = T.occurrences(start, val('EndDate') ?? data.values.Plan_End, T.FREQ_STEP[d.Frequency]);
      const total = amount * times.length;
      const stat = (label, value, note) => h('div.stat', h('span.stat-label', label), h('span.stat-value', value), note ? h('span.hint', note) : null);
      const parts = [stat('Received', T.formatMoney(total, 2, d.Currency || data.base), `${times.length} payment${times.length === 1 ? '' : 's'}`)];
      if (d.Type === 'Loan') {
        const rate = val('InterestPct') || 0, months = val('RepayMonths');
        if (months) parts.push(stat('Repayment per month', T.formatMoney(total / months, 2, d.Currency || data.base), `plus interest at ${T.formatPct(rate)} a year on the balance`));
      }
      return h('section.card', h('h3', 'Total'), h('div.stats', parts));
    },
    onDuplicate: copy => { copy.Description = ''; }
  });
})(window.T);

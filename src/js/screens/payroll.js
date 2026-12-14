/* Antic add-in: Payroll screen - the Employees table, and the Payroll settings (NI thresholds and rates). The monthly cost shown mirrors the
 * Employees calculated columns: salary after Pay_Adjust, employer NI above the weekly threshold,
 * employer pension, and bonus and benefits spread over the year. */
window.T = window.T || {};
T.screens = T.screens || {};

(function (T) {
  'use strict';
  const { h } = T;

  function monthly(v, values) {
    const adj = (Number(v.Salary) || 0) * (1 + (Number(values.Pay_Adjust) || 0));
    const salary = adj / 12;
    const ni = Math.max(0, adj / 52 - (Number(values._NIEmployer) || 0)) * (Number(values._NIEmployerRate) || 0) * 52 / 12;
    const pension = adj * (Number(v.PensionPct) || 0) / 12;
    const benefits = ((Number(v.Bonus) || 0) + (Number(v.Healthcare) || 0) + (Number(v.OtherBenefit) || 0)) / 12;
    return { salary, ni, pension, benefits, total: salary + ni + pension + benefits };
  }

  const employees = T.recordView({
    table: 'Employees', key: 'EmployeeID', idFmt: T.IDS.employee, noun: 'employee', listLabel: 'Employees',
    tables: ['Employees', 'Scenarios', 'Fx'],
    ensureColumns: ['Currency'],
    values: ['Pay_Adjust', '_NIEmployer', '_NIEmployerRate', '_PlanStart'],
    searchPlaceholder: 'Search name or role',
    filters: [{ id: 'scenario', kind: 'segmented', all: 'Everyone', options: data => [['All', 'All scenarios'], ...data.Scenarios.rows.map(s => [s.Scenario, s.Scenario])],
      test: (r, v) => r.Scenario === v }],
    searchText: r => [r.EmployeeID, r.Name, r.Role].join(' '),
    sort: (a, b) => String(a.Name).localeCompare(b.Name),
    item: (r, data) => ({
      title: r.Name,
      sub: `${r.EmployeeID} · ${r.Role || 'No role'} · from ${T.formatDate(r.StartDate)}${r.EndDate ? ' to ' + T.formatDate(r.EndDate) : ''}`,
      badge: `${r.Scenario === 'All' ? '' : r.Scenario + ' '}${T.formatMoney(monthly(r, data.values).total, 0, r.Currency || data.base)}/m`, badgeClass: r.Scenario === 'All' ? 'type' : 'supplier'
    }),
    countNote: (rows, data) => 'monthly cost ' + T.formatMoney(rows.reduce((s, r) => s + monthly(r, data.values).total, 0), 0),
    defaults: data => ({ Scenario: 'All', StartDate: data.values._PlanStart, PensionPct: 0.03, Currency: data.base }),
    sections: [
      { title: 'Employee', keys: ['Name', 'Role', 'Scenario', 'StartDate', 'EndDate'] },
      { title: 'Pay (per year)', keys: ['Currency', 'Salary', 'Bonus', 'PensionPct', 'Healthcare', 'OtherBenefit'] }
    ],
    fields: [
      { k: 'Name', label: 'Name', kind: 'text', required: true, span: true },
      { k: 'Role', label: 'Role', kind: 'text' },
      { k: 'Scenario', label: 'Scenario', kind: 'select', required: true, options: data => [['All', 'All scenarios'], ...data.Scenarios.rows.map(s => [s.Scenario, s.Scenario + ' only'])],
        hint: 'Use one scenario for a planned hire or leaver' },
      { k: 'StartDate', label: 'Start date', kind: 'date', required: true },
      { k: 'EndDate', label: 'End date', kind: 'date', hint: 'Blank while employed' },
      { k: 'Currency', label: 'Currency', kind: 'select', rerender: true, options: data => data.currencies.map(c => [c, c]), hint: 'Kept as entered; reports convert it' },
      { k: 'Salary', label: 'Salary', kind: 'money', currencyKey: 'Currency', required: true, min: 0, hint: 'Before the pay review (Modelling › Adjusters)' },
      { k: 'Bonus', label: 'Bonus', kind: 'money', currencyKey: 'Currency', min: 0 },
      { k: 'PensionPct', label: 'Employer pension', kind: 'pct', min: 0, max: 100 },
      { k: 'Healthcare', label: 'Healthcare', kind: 'money', currencyKey: 'Currency', min: 0 },
      { k: 'OtherBenefit', label: 'Other benefits', kind: 'money', currencyKey: 'Currency', min: 0 }
    ],
    heading: (d, data, isNew) => isNew ? 'New employee' : (d.Name || d.EmployeeID),
    validate(d, data, errors, val) {
      const s = val('StartDate'), e = val('EndDate');
      if (s !== null && e !== null && e < s) errors.EndDate = 'Must be on or after the start';
    },
    summary(d, data, val) {
      const m = monthly({ Salary: val('Salary'), PensionPct: val('PensionPct'), Bonus: val('Bonus'), Healthcare: val('Healthcare'), OtherBenefit: val('OtherBenefit') }, data.values);
      const stat = (label, value) => h('div.stat', h('span.stat-label', label), h('span.stat-value', T.formatMoney(value, 2, d.Currency || data.base)));
      const adj = Number(data.values.Pay_Adjust) || 0;
      return h('section.card',
        h('h3', 'Monthly cost', h('span.muted.small', adj ? ` (after the ${T.formatPct(adj)} pay review)` : '')),
        h('div.stats', stat('Salary', m.salary), stat('Employer NI', m.ni), stat('Pension', m.pension), stat('Bonus and benefits', m.benefits), stat('Total per month', m.total), stat('Total per year', m.total * 12)));
    },
    onDuplicate: copy => { copy.Name = ''; }
  });

  T.screens.payroll = T.tabbedScreen([
    { id: 'employees', label: 'Employees', view: employees },
    { id: 'settings', label: 'Payroll settings', view: T.parameterForm({
      groups: T.PAYROLL_PARAMETER_GROUPS,
      lead: 'Statutory settings the model uses for every employee. The annual pay review is an adjuster: Modelling › Adjusters.' }) }
  ]);
})(window.T);

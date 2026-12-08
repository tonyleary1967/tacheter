/* Antic add-in: Analysis - the universal report builder. Choose measures, data (case, scenario,
 * version, filters), a breakdown, a date window, a comparison and how to present it (key figures,
 * summary, charts, table). Figures come from the Ledger table through T.runReport (analysis.js) and are
 * drawn by T.renderReport (report-view.js). */
window.T = window.T || {};
T.screens = T.screens || {};

(function (T) {
  'use strict';
  const { h } = T;
  const GRAINS = [['total', 'Total'], ['month', 'Month'], ['quarter', 'Quarter'], ['year', 'Year']];
  const BASE_FILTER_DIMS = ['CustomerType', 'Customer', 'Product', 'Family', 'Supplier', 'Status', 'Section', 'Line', 'Account', 'Source', 'Term'];
  /** the fields a report can filter on: the fixed ones, then any variant options (Size, Finish…) */
  const filterDims = () => BASE_FILTER_DIMS.concat(Object.keys(T.DIMENSIONS).filter(k => k.startsWith(T.OPTION_DIM)));

  const isoMonth = s => (s ? T.serialToIso(s).slice(0, 7) : '');
  const fromIsoMonth = v => (v ? T.isoToSerial(v + '-01') : null);

  /** Loads what reports need: the Ledger rows, plan dates, opening bank per case, and the values in each field */
  T.loadReportData = async function (store) {
    let ledger = null;
    try { ledger = (await store.loadTables(['Ledger'])).Ledger.rows; } catch (e) { ledger = null; }
    // without Payroll access, pay is shown by line (Salaries, Pension…) and not by employee
    if (ledger && T.can && !T.can('payroll')) ledger = ledger.map(r => (r.Source === 'Payroll' ? Object.assign({}, r, { Account: r.Line, SourceID: null }) : r));
    if (ledger) T.expandOptions(ledger);   // variant options (Size, Finish…) become fields to break down by
    const values = await store.readValues(['_PlanStart', 'Plan_End', 'OPENING_BANK', 'ReportingCurrency']);
    values.ReportingCurrency = values.ReportingCurrency || 'GBP';
    // FX rates, for showing a report in any currency (the Ledger keeps each amount in its own)
    let fxRows = [];
    try { fxRows = (await store.loadTables(['AppliedFx'])).AppliedFx.rows; } catch (e) { /* GBP only */ }
    values.fx = T.fxRates(fxRows);
    const currencies = [...new Set([values.ReportingCurrency, ...fxRows.map(r => r.Curr).filter(Boolean), ...(ledger || []).map(r => r.Currency).filter(Boolean)])];
    let cases = null;
    try { cases = await store.loadTables(['Cases', 'CaseValues']); } catch (e) { /* no cases yet */ }
    values.openingBank = { [T.BASE_CASE]: Number(values.OPENING_BANK) || 0 };
    if (cases) for (const c of T.caseValueSets(cases.Cases, cases.CaseValues, { OPENING_BANK: values.OPENING_BANK })) values.openingBank[c.name] = Number(c.values.OPENING_BANK) || 0;
    const dimValues = {};
    for (const k of Object.keys(T.DIMENSIONS)) dimValues[k] = [...new Set((ledger || []).map(r => r[k]).filter(v => v !== null && v !== '' && v !== undefined))].sort((a, b) => String(a).localeCompare(String(b)));
    dimValues.mainVersion = T.mainVersions(ledger || []);   // not a dimension: each scenario's usual version, for default reports
    return { ledger, values, dimValues, currencies };
  };
  /** Each scenario's main version: the one most of its sales rows have ('' when most have none) */
  T.mainVersions = function (ledger) {
    const count = new Map();
    for (const r of ledger) {
      if (r.Line !== 'Sales' || (r.Case && r.Case !== T.BASE_CASE)) continue;
      const k = r.Scenario + '\u0001' + (r.Version || '');
      count.set(k, (count.get(k) || 0) + 1);
    }
    const best = {};
    for (const [k, n] of count) { const [sc, ver] = k.split('\u0001'); if (!best[sc] || n > best[sc].n) best[sc] = { ver, n }; }
    return Object.fromEntries(Object.entries(best).map(([sc, b]) => [sc, b.ver]));
  };

  /** A sensible first report */
  T.defaultReportDef = function (values, dimValues) {
    const scen = dimValues.Scenario.includes('Forecast') ? 'Forecast' : (dimValues.Scenario[0] || '');
    return {
      measures: ['revenue', 'grossProfit', 'netProfit', 'closingBank'],
      filters: { Case: T.BASE_CASE, Scenario: scen, Version: (dimValues.mainVersion || {})[scen] || '' },
      by: null,
      window: { preset: 'plan', from: T.monthStart(values._PlanStart), to: T.monthStart(values.Plan_End), grain: 'total' },
      compare: null,
      currency: values.ReportingCurrency || 'GBP',
      view: { show: { tiles: true, text: true, chart: true, table: true }, chart: 'auto' }
    };
  };

  /** The builder form: edits def in place and calls onChange() after each change */
  T.reportBuilder = function (def, data, onChange) {
    const { dimValues } = data;
    const form = h('div');
    const changed = rerender => { if (rerender) render(); onChange(); };
    function render() {
      // long lists (Break down by, filters) are drawn in the panel: see T.pickList
      const sel = (label, value, options, set, rerender) => h('div.field', h('label', label),
        T.choiceList(options, value, v => { set(v); changed(rerender); }, { label }));
      const f = def.filters;
      const scen = [['', 'All scenarios'], ...dimValues.Scenario.map(s => [s, s])];
      const vers = [['', 'No version'], ...dimValues.Version.map(v => [v, v])];
      const cases = [...new Set([T.BASE_CASE, ...dimValues.Case])].map(c => [c, c === T.BASE_CASE ? 'Base case' : c]);

      const measureCard = h('section.card',
        h('h3', 'Show'),
        T.MEASURE_GROUPS.map(([g, ms]) => h('div.chips', h('span.chip-group', g), ms.map(m => h('label.chip' + (def.measures.includes(m) ? '.on' : ''),
          h('input', { type: 'checkbox', checked: def.measures.includes(m), onchange: ev => {
            def.measures = ev.target.checked ? [...def.measures, m] : def.measures.filter(x => x !== m);
            changed(true); } }), T.MEASURES[m].label)))));

      const filterChips = Object.entries(f).filter(([k, v]) => Array.isArray(v) && v.length)
        .flatMap(([k, vs]) => vs.map(v => h('span.chip.on', `${T.DIMENSIONS[k]}: ${v} `,
          h('button.icon', { title: 'Remove', 'aria-label': 'Remove filter', onclick: () => { f[k] = f[k].filter(x => x !== v); changed(true); } }, '×'))));
      let fDim = filterDims().find(k => (dimValues[k] || []).length) || 'Section';
      const valOptions = () => [['', 'Choose…'], ...dimValues[fDim].map(v => [String(v), String(v)])];
      const fVal = T.pickList(valOptions(), '', v => { if (!v) return; f[fDim] = [...new Set([...(f[fDim] || []), v])]; changed(true); }, { label: 'Filter value' });
      const fDimSel = T.choiceList(filterDims().filter(k => dimValues[k] && dimValues[k].length).map(k => [k, T.DIMENSIONS[k]]), fDim,
        v => { fDim = v; fVal.setOptions(valOptions(), ''); }, { label: 'Filter field' });

      const dataCard = h('section.card',
        h('h3', 'Data'),
        h('div.grid2',
          sel('Case', f.Case, cases, v => { f.Case = v; }),
          sel('Scenario', f.Scenario, scen, v => { f.Scenario = v; }),
          dimValues.Version.length ? sel('Version', f.Version, vers, v => { f.Version = v; }) : null,
          sel('Break down by', def.by || '', [['', 'Nothing (totals)'], ...Object.keys(T.DIMENSIONS).filter(k => dimValues[k].length > 0).map(k => [k, T.DIMENSIONS[k]])], v => { def.by = v || null; }),
          (data.currencies || []).length > 1 ? sel('Show in', def.currency || data.values.ReportingCurrency, data.currencies.map(c => [c, c]), v => { def.currency = v; }) : null),
        h('div.filters-row', h('span.small.muted', 'Only include: '), filterChips.length ? filterChips : h('span.small.muted', 'everything')),
        h('div.filter-add', fDimSel, fVal));

      const cmpField = def.compare ? def.compare.field : '';
      const cmpOptions = cmpField === 'Case' ? cases : cmpField === 'Scenario' ? dimValues.Scenario.map(s => [s, s]) : cmpField === 'Version' ? vers : [];
      const periodCard = h('section.card',
        h('h3', 'Period and comparison'),
        h('div.grid2',
          sel('Period', def.window.preset || 'fixed', T.periodPresets(data.values), v => { def.window.preset = v; if (v === 'fixed') Object.assign(def.window, (({ from, to }) => ({ from, to }))(T.resolveDef(Object.assign({}, def, { window: Object.assign({}, def.window, { preset: 'plan' }) }), data.values).window)); }, true),
          h('div.field'),
          (def.window.preset || 'fixed') === 'fixed' ? h('div.field', h('label', 'From'), h('input', { type: 'month', value: isoMonth(def.window.from), onchange: ev => { def.window.from = fromIsoMonth(ev.target.value) || def.window.from; changed(); } })) : null,
          (def.window.preset || 'fixed') === 'fixed' ? h('div.field', h('label', 'To'), h('input', { type: 'month', value: isoMonth(def.window.to), onchange: ev => { def.window.to = fromIsoMonth(ev.target.value) || def.window.to; changed(); } })) : null,
          h('div.field.span2', h('label', 'Figures'), h('div.segmented', GRAINS.map(([g, l]) => h('button', { class: def.window.grain === g ? 'on' : null, onclick: () => { def.window.grain = g; changed(true); } }, l)))),
          sel('Compare with', cmpField, [['', 'Nothing'], ['Case', 'Another case'], ['Scenario', 'Another scenario'], ['Version', 'Another version']],
            v => { def.compare = v ? { field: v, value: v === 'Case' ? T.BASE_CASE : v === 'Scenario' ? (dimValues.Scenario.find(s => s !== f.Scenario) || '') : '' } : null; }, true),
          def.compare ? sel(def.compare.field, def.compare.value, cmpOptions, v => { def.compare.value = v; delete def.compare.also; }) : null));

      def.view = def.view || { show: { tiles: true, text: true, chart: true, table: true }, chart: 'auto' };
      const viewCard = h('section.card',
        h('h3', 'Present as'),
        h('div.chips', [['tiles', 'Key figures'], ['text', 'Summary'], ['chart', 'Charts'], ['table', 'Table']].map(([k, l]) => h('label.chip' + (def.view.show[k] ? '.on' : ''),
          h('input', { type: 'checkbox', checked: !!def.view.show[k], onchange: ev => { def.view.show[k] = ev.target.checked; changed(true); } }), l))),
        def.view.show.chart ? sel('Chart type', def.view.chart, T.CHART_TYPES, v => { def.view.chart = v; }) : null);

      T.clear(form).append(...[measureCard, dataCard, periodCard, viewCard].filter(Boolean));
    }
    render();
    return form;
  };

  /** Runs a definition and draws it into `output` */
  T.showReport = function (output, saved, data) {
    T.clear(output);
    const def = T.resolveDef(saved, data.values);   // presets (whole plan, a year) become dates
    if (!def.measures.length) { output.append(h('p.empty', 'Choose at least one figure to show.')); return null; }
    if (def.window.to < def.window.from) { output.append(h('p.empty', '"To" is before "From".')); return null; }
    const res = T.runReport(data.ledger, def, T.reportCtx(data.values));
    output.append(T.renderReport(res, def.view));
    return res;
  };

  T.screens.analysis = {
    async mount(root, store) {
      const data = await T.loadReportData(store);
      if (!data.ledger || !data.ledger.length) {
        root.replaceChildren(h('div.notice', 'There is no Ledger yet. Open Reports and click Build model first: Analysis works on the modelled figures.'),
          h('button.primary', { onclick: () => T.go('reports') }, 'Go to Reports'));
        return { isDirty: () => false };
      }
      let saved = await T.loadSaved(store);
      let current = null;            // { id, name } of the saved report being edited, or null for a new one
      let def = T.defaultReportDef(data.values, data.dimValues);
      let savedText = null;          // the definition as last saved/opened, to tell unsaved changes
      const isDirty = () => !!current && JSON.stringify(def) !== savedText;

      const bar = h('div.report-bar');
      const formHost = h('div');
      const output = h('div.analysis-out');
      root.replaceChildren(bar, h('div.analysis', formHost, output));
      let lastRes = null;            // the report as drawn, for printing
      const run = () => { lastRes = T.showReport(output, def, data); renderBar(); };
      const renderForm = () => formHost.replaceChildren(T.reportBuilder(def, data, run));

      function renderBar() {
        const picker = h('select', { 'aria-label': 'Saved reports', onchange: ev => open(ev.target.value) },
          h('option', { value: '' }, current ? '— New report —' : 'New report (not saved)'),
          saved.reports.slice().sort((a, b) => a.name.localeCompare(b.name)).map(r => h('option', { value: r.id, selected: current && current.id === r.id }, r.name)));
        bar.replaceChildren(...[
          picker,
          h('button.primary.small', { onclick: save, disabled: !!current && !isDirty() }, current ? 'Save' : 'Save as report…'),
          current ? h('button.small', { onclick: saveAs, 'data-write': '' }, 'Save as…') : null,
          current ? h('button.small.danger', { onclick: remove }, 'Delete') : null,
          h('button.small', { onclick: send, 'data-write': '', title: 'Write this report, with Excel charts, to its own worksheet' }, 'Send to sheet'),
          lastRes ? T.outputButton(() => T.reportDoc(lastRes, lastRes.def.view, current ? current.name : 'Analysis')) : null,
          h('span.status', current ? (isDirty() ? `${current.name}: unsaved changes` : current.name) : '')].filter(Boolean));
      }
      async function open(id) {
        if (isDirty() && !(await T.confirmDiscard(`Discard your changes to "${current.name}"?`))) { renderBar(); return; }
        if (!id) { current = null; def = T.defaultReportDef(data.values, data.dimValues); savedText = null; }
        else {
          const r = saved.reports.find(x => x.id === id);
          current = { id: r.id, name: r.name };
          def = Object.assign(T.defaultReportDef(data.values, data.dimValues), JSON.parse(JSON.stringify(r.def)));
          savedText = JSON.stringify(def);
        }
        renderForm(); run();
      }
      const nameOk = (name, exceptId) => (saved.reports.some(r => r.id !== exceptId && r.name.toLowerCase() === name.toLowerCase()) ? 'A report already has that name' : null);
      async function save() {
        if (!current) return saveAs();
        try {
          await T.saveReport(store, saved, current.id, current.name, def);
          savedText = JSON.stringify(def);
          saved = await T.loadSaved(store);
          T.toast(`Saved ${current.name}`); renderBar();
        } catch (e) { T.toast('Couldn’t save: ' + (e.message || e), 'bad'); }
      }
      async function saveAs() {
        const name = await T.askText('Report name', { title: 'Save report', ok: 'Save', value: current ? current.name + ' copy' : '', validate: n => nameOk(n, null) });
        if (!name) return;
        try {
          const id = await T.saveReport(store, saved, null, name, def);
          saved = await T.loadSaved(store);
          current = { id, name }; savedText = JSON.stringify(def);
          T.toast(`Saved ${name}`); renderBar();
        } catch (e) { T.toast('Couldn’t save: ' + (e.message || e), 'bad'); }
      }
      async function send() {
        const title = current ? current.name : 'Analysis';
        const sheet = (current && def.sheet) || T.reportSheetName(title);
        try {
          if (current && def.sheet !== sheet) { def.sheet = sheet; }   // remembered, so Build model refreshes it
          if (current && isDirty()) await save();
          const name = await T.sendReportToSheet(store, def, data, title, sheet, T.nowStamp());
          await store.activateSheet(name).catch(() => {});
          T.toast(`Sent to sheet "${name}"` + (current ? ' - Build model will keep it up to date' : ''));
          renderBar();
        } catch (e) { T.toast('Couldn’t send: ' + (e.message || e), 'bad'); }
      }
      async function remove() {
        if (!(await T.confirmDelete(`the report "${current.name}"`))) return;
        const inDash = saved.dashboards.filter(d => d.items.some(i => i.report === current.id)).map(d => d.name);
        try {
          await T.deleteReport(store, current.id);
          saved = await T.loadSaved(store);
          T.toast(`Deleted ${current.name}` + (inDash.length ? ` (it's no longer shown on ${inDash.join(', ')})` : ''));
          current = null; savedText = null; renderBar();
        } catch (e) { T.toast('Couldn’t delete: ' + (e.message || e), 'bad'); }
      }

      // opened from a dashboard: show that report
      const pending = T.pendingReport; T.pendingReport = null;
      if (pending && saved.reports.some(r => r.id === pending)) { await open(pending); return { isDirty }; }
      renderForm(); run();
      return { isDirty };
    }
  };})(window.T);

/* Tacheter add-in: Analysis - the universal report builder. Choose measures, data (case, scenario,
 * version, filters), a breakdown, a date window, a comparison and how to present it (key figures,
 * summary, charts, table). Figures come from the Ledger table through T.runReport (analysis.js) and are
 * drawn by T.renderReport (report-view.js). */
window.T = window.T || {};
T.screens = T.screens || {};

(function (T) {
  'use strict';
  const { h } = T;
  const GRAINS = [['total', 'Total'], ['month', 'Month'], ['quarter', 'Quarter'], ['year', 'Year']];
  const FILTER_DIMS = ['CustomerType', 'Customer', 'Product', 'Supplier', 'Status', 'Section', 'Line', 'Account', 'Source'];

  const isoMonth = s => (s ? T.serialToIso(s).slice(0, 7) : '');
  const fromIsoMonth = v => (v ? T.isoToSerial(v + '-01') : null);

  /** Loads what reports need: the Ledger rows, plan dates, opening bank per case, and the values in each field */
  T.loadReportData = async function (store) {
    let ledger = null;
    try { ledger = (await store.loadTables(['Ledger'])).Ledger.rows; } catch (e) { ledger = null; }
    const values = await store.readValues(['_PlanStart', 'Plan_End', 'OPENING_BANK']);
    let cases = null;
    try { cases = await store.loadTables(['Cases', 'CaseValues']); } catch (e) { /* no cases yet */ }
    values.openingBank = { [T.BASE_CASE]: Number(values.OPENING_BANK) || 0 };
    if (cases) for (const c of T.caseValueSets(cases.Cases, cases.CaseValues, { OPENING_BANK: values.OPENING_BANK })) values.openingBank[c.name] = Number(c.values.OPENING_BANK) || 0;
    const dimValues = {};
    for (const k of Object.keys(T.DIMENSIONS)) dimValues[k] = [...new Set((ledger || []).map(r => r[k]).filter(v => v !== null && v !== '' && v !== undefined))].sort((a, b) => String(a).localeCompare(String(b)));
    return { ledger, values, dimValues };
  };

  /** A sensible first report */
  T.defaultReportDef = function (values, dimValues) {
    return {
      measures: ['revenue', 'grossProfit', 'netProfit', 'closingBank'],
      filters: { Case: T.BASE_CASE, Scenario: dimValues.Scenario.includes('Forecast') ? 'Forecast' : (dimValues.Scenario[0] || ''), Version: '' },
      by: null,
      window: { from: T.monthStart(values._PlanStart), to: T.monthStart(values.Plan_End), grain: 'total' },
      compare: null,
      view: { show: { tiles: true, text: true, chart: true, table: true }, chart: 'auto' }
    };
  };

  /** The builder form: edits def in place and calls onChange() after each change */
  T.reportBuilder = function (def, data, onChange) {
    const { dimValues } = data;
    const form = h('div');
    const changed = rerender => { if (rerender) render(); onChange(); };
    function render() {
      const sel = (label, value, options, set, rerender) => h('div.field', h('label', label),
        h('select', { onchange: ev => { set(ev.target.value); changed(rerender); } }, options.map(o => h('option', { value: o[0], selected: String(value ?? '') === String(o[0]) }, o[1]))));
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
      let fDim = FILTER_DIMS.find(k => dimValues[k].length) || 'Section';
      const fVal = h('select', { 'aria-label': 'Filter value' });
      const fillVals = () => T.clear(fVal).append(h('option', { value: '' }, 'Choose…'), ...dimValues[fDim].map(v => h('option', { value: v }, v)));
      fillVals();
      const fDimSel = h('select', { 'aria-label': 'Filter field', onchange: ev => { fDim = ev.target.value; fillVals(); } },
        FILTER_DIMS.filter(k => dimValues[k].length).map(k => h('option', { value: k, selected: k === fDim }, T.DIMENSIONS[k])));
      fVal.addEventListener('change', () => { if (!fVal.value) return; f[fDim] = [...new Set([...(f[fDim] || []), fVal.value])]; changed(true); });

      const dataCard = h('section.card',
        h('h3', 'Data'),
        h('div.grid2',
          sel('Case', f.Case, cases, v => { f.Case = v; }),
          sel('Scenario', f.Scenario, scen, v => { f.Scenario = v; }),
          dimValues.Version.length ? sel('Version', f.Version, vers, v => { f.Version = v; }) : null,
          sel('Break down by', def.by || '', [['', 'Nothing (totals)'], ...Object.keys(T.DIMENSIONS).filter(k => dimValues[k].length > 0).map(k => [k, T.DIMENSIONS[k]])], v => { def.by = v || null; })),
        h('div.filters-row', h('span.small.muted', 'Only include: '), filterChips.length ? filterChips : h('span.small.muted', 'everything')),
        h('div.filter-add', fDimSel, fVal));

      const cmpField = def.compare ? def.compare.field : '';
      const cmpOptions = cmpField === 'Case' ? cases : cmpField === 'Scenario' ? dimValues.Scenario.map(s => [s, s]) : cmpField === 'Version' ? vers : [];
      const periodCard = h('section.card',
        h('h3', 'Period and comparison'),
        h('div.grid2',
          h('div.field', h('label', 'From'), h('input', { type: 'month', value: isoMonth(def.window.from), onchange: ev => { def.window.from = fromIsoMonth(ev.target.value) || def.window.from; changed(); } })),
          h('div.field', h('label', 'To'), h('input', { type: 'month', value: isoMonth(def.window.to), onchange: ev => { def.window.to = fromIsoMonth(ev.target.value) || def.window.to; changed(); } })),
          h('div.field.span2', h('label', 'Figures'), h('div.segmented', GRAINS.map(([g, l]) => h('button', { class: def.window.grain === g ? 'on' : null, onclick: () => { def.window.grain = g; changed(true); } }, l)))),
          sel('Compare with', cmpField, [['', 'Nothing'], ['Case', 'Another case'], ['Scenario', 'Another scenario'], ['Version', 'Another version']],
            v => { def.compare = v ? { field: v, value: v === 'Case' ? T.BASE_CASE : v === 'Scenario' ? (dimValues.Scenario.find(s => s !== f.Scenario) || '') : '' } : null; }, true),
          def.compare ? sel(def.compare.field, def.compare.value, cmpOptions, v => { def.compare.value = v; }) : null));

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
  T.showReport = function (output, def, data) {
    T.clear(output);
    if (!def.measures.length) { output.append(h('p.empty', 'Choose at least one figure to show.')); return null; }
    if (def.window.to < def.window.from) { output.append(h('p.empty', '"To" is before "From".')); return null; }
    const res = T.runReport(data.ledger, def, { openingBank: data.values.openingBank });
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
      const def = T.defaultReportDef(data.values, data.dimValues);
      const output = h('div.analysis-out');
      const run = () => T.showReport(output, def, data);
      root.replaceChildren(h('div.analysis', T.reportBuilder(def, data, run), output));
      run();
      return { isDirty: () => false };
    }
  };
})(window.T);

/* Tacheter add-in: Analysis - the universal report builder. Choose measures, data (case, scenario,
 * version, filters), a breakdown, a date window and a comparison; see a text summary and a table.
 * Figures come from the Ledger table through T.runReport (analysis.js). */
window.T = window.T || {};
T.screens = T.screens || {};

(function (T) {
  'use strict';
  const { h } = T;
  const GRAINS = [['total', 'Total'], ['month', 'Month'], ['quarter', 'Quarter'], ['year', 'Year']];
  const FILTER_DIMS = ['CustomerType', 'Customer', 'Product', 'Supplier', 'Status', 'Section', 'Line', 'Account', 'Source'];

  const isoMonth = s => (s ? T.serialToIso(s).slice(0, 7) : '');
  const fromIsoMonth = v => (v ? T.isoToSerial(v + '-01') : null);

  T.screens.analysis = {
    async mount(root, store) {
      let ledger, values, def, dimValues;

      async function load() {
        try { ledger = (await store.loadTables(['Ledger'])).Ledger.rows; } catch (e) { ledger = null; }
        values = await store.readValues(['_PlanStart', 'Plan_End', 'OPENING_BANK']);
        let cases = null;
        try { cases = await store.loadTables(['Cases', 'CaseValues']); } catch (e) { /* no cases yet */ }
        values.openingBank = { [T.BASE_CASE]: Number(values.OPENING_BANK) || 0 };
        if (cases) for (const c of T.caseValueSets(cases.Cases, cases.CaseValues, { OPENING_BANK: values.OPENING_BANK })) values.openingBank[c.name] = Number(c.values.OPENING_BANK) || 0;
        dimValues = {};
        for (const k of Object.keys(T.DIMENSIONS)) dimValues[k] = [...new Set((ledger || []).map(r => r[k]).filter(v => v !== null && v !== '' && v !== undefined))].sort((a, b) => String(a).localeCompare(String(b)));
      }

      await load();
      if (!ledger || !ledger.length) {
        root.replaceChildren(h('div.notice', 'There is no Ledger yet. Open Reports and click Build model first: Analysis works on the modelled figures.'),
          h('button.primary', { onclick: () => T.go('reports') }, 'Go to Reports'));
        return { isDirty: () => false };
      }
      def = {
        measures: ['revenue', 'grossProfit', 'netProfit', 'closingBank'],
        filters: { Case: T.BASE_CASE, Scenario: dimValues.Scenario.includes('Forecast') ? 'Forecast' : dimValues.Scenario[0], Version: '' },
        by: null,
        window: { from: T.monthStart(values._PlanStart), to: T.monthStart(values.Plan_End), grain: 'total' },
        compare: null
      };

      const form = h('div');
      const output = h('div.analysis-out');
      root.replaceChildren(h('div.analysis', form, output));

      // ---------- the builder ----------
      function renderForm() {
        const sel = (label, value, options, onchange, attrs = {}) => h('div.field', h('label', label),
          h('select', Object.assign({ onchange: ev => { onchange(ev.target.value); run(); } }, attrs), options.map(o => h('option', { value: o[0], selected: String(value ?? '') === String(o[0]) }, o[1]))));
        const f = def.filters;
        const scen = [['', 'All scenarios'], ...dimValues.Scenario.map(s => [s, s])];
        const vers = [['', 'No version'], ...dimValues.Version.map(v => [v, v])];
        const cases = [...new Set([T.BASE_CASE, ...dimValues.Case])].map(c => [c, c === T.BASE_CASE ? 'Base case' : c]);

        const measureCard = h('section.card',
          h('h3', 'Show'),
          T.MEASURE_GROUPS.map(([g, ms]) => h('div.chips', h('span.chip-group', g), ms.map(m => h('label.chip' + (def.measures.includes(m) ? '.on' : ''),
            h('input', { type: 'checkbox', checked: def.measures.includes(m), onchange: ev => {
              def.measures = ev.target.checked ? [...def.measures, m] : def.measures.filter(x => x !== m);
              renderForm(); run(); } }), T.MEASURES[m].label)))));

        const filterChips = Object.entries(f).filter(([k, v]) => Array.isArray(v) && v.length)
          .flatMap(([k, vs]) => vs.map(v => h('span.chip.on', `${T.DIMENSIONS[k]}: ${v} `, h('button.icon', { title: 'Remove', 'aria-label': 'Remove filter', onclick: () => { f[k] = f[k].filter(x => x !== v); renderForm(); run(); } }, '×'))));
        let fDim = FILTER_DIMS.find(k => dimValues[k].length) || 'Section';
        const fVal = h('select', { 'aria-label': 'Filter value' });
        const fillVals = () => T.clear(fVal).append(h('option', { value: '' }, 'Choose…'), ...dimValues[fDim].map(v => h('option', { value: v }, v)));
        fillVals();
        const fDimSel = h('select', { 'aria-label': 'Filter field', onchange: ev => { fDim = ev.target.value; fillVals(); } },
          FILTER_DIMS.filter(k => dimValues[k].length).map(k => h('option', { value: k, selected: k === fDim }, T.DIMENSIONS[k])));
        fVal.addEventListener('change', () => { if (!fVal.value) return; f[fDim] = [...new Set([...(f[fDim] || []), fVal.value])]; renderForm(); run(); });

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
            h('div.field', h('label', 'From'), h('input', { type: 'month', value: isoMonth(def.window.from), onchange: ev => { def.window.from = fromIsoMonth(ev.target.value) || def.window.from; run(); } })),
            h('div.field', h('label', 'To'), h('input', { type: 'month', value: isoMonth(def.window.to), onchange: ev => { def.window.to = fromIsoMonth(ev.target.value) || def.window.to; run(); } })),
            h('div.field.span2', h('label', 'Figures'), h('div.segmented', GRAINS.map(([g, l]) => h('button', { class: def.window.grain === g ? 'on' : null, onclick: () => { def.window.grain = g; renderForm(); run(); } }, l)))),
            sel('Compare with', cmpField, [['', 'Nothing'], ['Case', 'Another case'], ['Scenario', 'Another scenario'], ['Version', 'Another version']],
              v => { def.compare = v ? { field: v, value: v === 'Case' ? T.BASE_CASE : v === 'Scenario' ? (dimValues.Scenario.find(s => s !== f.Scenario) || '') : '' } : null; renderForm(); }),
            def.compare ? sel(def.compare.field, def.compare.value, cmpOptions, v => { def.compare.value = v; }) : null));
        T.clear(form).append(measureCard, dataCard, periodCard);
      }

      // ---------- the output ----------
      function run() {
        T.clear(output);
        if (!def.measures.length) { output.append(h('p.empty', 'Choose at least one figure to show.')); return; }
        if (def.window.to < def.window.from) { output.append(h('p.empty', '"To" is before "From".')); return; }
        const res = T.runReport(ledger, def, { openingBank: values.openingBank });
        output.append(h('section.card.summary-text', h('h3', 'Summary'), T.reportText(res).map(s => h('p', s))));
        output.append(renderTable(res));
      }

      function renderTable(res) {
        const fmt = (ms, v) => T.formatMeasure(ms, v, false);
        const cell = (ms, v) => h('td' + ((v || 0) < 0 && T.MEASURES[ms].kind !== 'pct' ? '.neg' : ''), fmt(ms, v));
        const diffCell = (ms, a, b) => {
          if (a === null || b === null || a === undefined || b === undefined) return h('td', '—');
          const pct = T.MEASURES[ms].kind === 'pct';
          const d = a - b;
          return h('td' + (d < 0 ? '.neg' : ''), pct ? `${(d * 100).toFixed(1)} pts` : fmt(ms, d) + (b ? ` (${(d / Math.abs(b) * 100).toFixed(1)}%)` : ''));
        };
        const rowsOf = res.def.by ? res.rows : [];
        const card = h('section.card.table-card', h('h3', 'Figures'));
        const totalLabel = res.def.by ? 'Total' : 'All';
        if (res.periods.length === 1) {
          // rows x measures (+ comparison)
          const head = [h('th', res.def.by ? T.DIMENSIONS[res.def.by] : ''), ...res.def.measures.flatMap(ms => res.compare
            ? [h('th', T.MEASURES[ms].label), h('th', res.compare.label), h('th', 'Difference')] : [h('th', T.MEASURES[ms].label)])];
          const line = (label, vals, cvals, strong) => h('tr' + (strong ? '.total' : ''), h('th', label), ...res.def.measures.flatMap(ms => res.compare
            ? [cell(ms, vals[ms].whole), cell(ms, cvals && cvals[ms] ? cvals[ms].whole : null), diffCell(ms, vals[ms].whole, cvals && cvals[ms] ? cvals[ms].whole : null)]
            : [cell(ms, vals[ms].whole)]));
          card.append(h('div.table-wrap', h('table.data', h('thead', h('tr', head)), h('tbody',
            rowsOf.map(r => line(r.label, r.values, res.compare ? res.compare.rows.get(r.key) : null)),
            line(totalLabel, res.total, res.compare ? res.compare.total : null, true)))));
        } else {
          // one table per measure: rows x periods + total
          for (const ms of res.def.measures) {
            const head = [h('th', T.MEASURES[ms].label), ...res.periods.map(p => h('th', p.label)), h('th', T.MEASURES[ms].type === 'balance' ? 'End' : 'Whole period'), res.compare ? h('th', res.compare.label) : null].filter(Boolean);
            const line = (label, v, cv, strong) => h('tr' + (strong ? '.total' : ''), h('th', label), ...v.per.map(x => cell(ms, x)), cell(ms, v.whole), res.compare ? cell(ms, cv ? cv.whole : null) : null);
            card.append(h('div.table-wrap', h('table.data', h('thead', h('tr', head)), h('tbody',
              rowsOf.map(r => line(r.label, r.values[ms], res.compare && res.compare.rows.get(r.key) ? res.compare.rows.get(r.key)[ms] : null)),
              line(totalLabel, res.total[ms], res.compare ? res.compare.total[ms] : null, true)))));
          }
        }
        if (res.def.by && res.def.measures.some(ms => T.MEASURES[ms].type === 'balance')) card.append(h('p.hint', 'Bank figures are for the whole business, so they appear on the total line only.'));
        return card;
      }

      renderForm(); run();
      return { isDirty: () => false };
    }
  };
})(window.T);

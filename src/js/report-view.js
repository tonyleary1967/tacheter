/* Tacheter add-in: draws a report result (T.runReport) as summary text, KPI tiles, charts and tables.
 * T.renderReport(res, view) -> element.  view = { show: { text, tiles, chart, table }, chart: 'auto'|'bar'|'stacked'|'line'|'area'|'pie' }
 * Used by the Analysis screen and by dashboards. */
window.T = window.T || {};

(function (T) {
  'use strict';
  const { h } = T;
  const MAX_SERIES = 6, MAX_CATS = 14;

  T.CHART_TYPES = [['auto', 'Automatic'], ['bar', 'Bars'], ['stacked', 'Stacked bars'], ['line', 'Lines'], ['area', 'Areas'], ['pie', 'Pie']];

  const fmtFor = ms => (v, compact) => T.formatMeasure(ms, v, compact !== false);
  const kindOf = ms => T.MEASURES[ms].kind;

  /** Groups measures that can share an axis (same kind) */
  function byKind(measures) {
    const g = new Map();
    // balances (bank) get their own chart: they're levels, not amounts for the period
    for (const ms of measures) { const k = kindOf(ms) + (T.MEASURES[ms].type === 'balance' ? ':bal' : ''); if (!g.has(k)) g.set(k, []); g.get(k).push(ms); }
    return [...g.values()];
  }

  /** Top rows plus "Other" for one measure (per period values) */
  function topRows(res, ms, n) {
    const rows = res.rows.filter(r => r.values[ms].per.some(v => v) || r.values[ms].whole);
    if (rows.length <= n) return rows.map(r => ({ name: r.label, values: r.values[ms].per, whole: r.values[ms].whole }));
    const keep = rows.slice(0, n - 1), rest = rows.slice(n - 1);
    const add = (a, b) => a.map((x, i) => (x || 0) + (b[i] || 0));
    const other = rest.reduce((acc, r) => add(acc, r.values[ms].per), res.periods.map(() => 0));
    const otherWhole = rest.reduce((s, r) => s + (r.values[ms].whole || 0), 0);
    return [...keep.map(r => ({ name: r.label, values: r.values[ms].per, whole: r.values[ms].whole })), { name: `Other (${rest.length})`, values: other, whole: otherWhole }];
  }

  /** Chart specs for a result: [{ title, spec }] */
  T.chartsFor = function (res, type) {
    const out = [];
    const multi = res.periods.length > 1;
    const cats = res.periods.map(p => p.label);
    const pick = (fallback) => (type && type !== 'auto' ? type : fallback);
    const flowish = ms => T.MEASURES[ms].type !== 'balance';
    if (multi) {
      if (res.def.by) {
        // one chart per measure, the breakdown as series over time
        for (const ms of res.def.measures.slice(0, 4)) {
          if (!flowish(ms)) { out.push({ title: T.MEASURES[ms].label, spec: { type: pick('line') === 'pie' ? 'line' : pick('line'), categories: cats, series: [{ name: 'Total', values: res.total[ms].per }], format: fmtFor(ms) } }); continue; }
          const series = topRows(res, ms, MAX_SERIES).map(s => ({ name: s.name, values: s.values }));
          const t = pick(kindOf(ms) === 'pct' ? 'line' : 'stacked');
          out.push({ title: `${T.MEASURES[ms].label} by ${T.DIMENSIONS[res.def.by].toLowerCase()}`, spec: { type: t === 'pie' ? 'stacked' : (kindOf(ms) === 'pct' && t === 'stacked' ? 'line' : t), categories: cats, series, format: fmtFor(ms) } });
        }
      } else {
        for (const group of byKind(res.def.measures)) {
          const series = [];
          for (const ms of group) {
            series.push({ name: T.MEASURES[ms].label, values: res.total[ms].per });
            if (res.compare && group.length <= 2) series.push({ name: `${T.MEASURES[ms].label} (${res.compare.label})`, values: res.compare.total[ms].per, dashed: true });
          }
          const allBal = group.every(ms => !flowish(ms));
          let t = pick(allBal || kindOf(group[0]) === 'pct' ? 'line' : 'bar');
          if (t === 'pie') t = 'bar';
          out.push({ title: group.map(ms => T.MEASURES[ms].label).join(', '), spec: { type: t, categories: cats, series, format: fmtFor(group[0]) } });
        }
      }
    } else {
      if (res.def.by && res.rows.length) {
        for (const group of byKind(res.def.measures.filter(flowish))) {
          const rows = topRows(res, group[0], MAX_CATS);
          const labels = rows.map(r => r.name);
          const lookup = name => res.rows.find(r => r.label === name);
          const shown = new Set(labels);
          // the "Other (n)" bar adds up the rest for each measure, not just the one the rows were ranked by
          const otherOf = ms => res.rows.filter(r => !shown.has(r.label)).reduce((s, r) => s + (Number(r.values[ms].whole) || 0), 0);
          const series = [];
          for (const ms of group) {
            series.push({ name: T.MEASURES[ms].label, values: labels.map(l => (lookup(l) ? lookup(l).values[ms].whole : otherOf(ms))) });
            if (res.compare && group.length <= 2) series.push({ name: `${T.MEASURES[ms].label} (${res.compare.label})`, values: labels.map(l => { const r = lookup(l); const c = r && res.compare.rows.get(r.key); return c ? c[ms].whole : null; }), dashed: true });
          }
          let t = pick(group.length === 1 && kindOf(group[0]) === 'money' && !res.compare ? 'pie' : 'bar');
          if (t === 'pie' && (series.length > 1 || kindOf(group[0]) === 'pct')) t = 'bar';
          if (t === 'line' || t === 'area' || t === 'stacked') t = 'bar';
          out.push({ title: `${group.map(ms => T.MEASURES[ms].label).join(', ')} by ${T.DIMENSIONS[res.def.by].toLowerCase()}`, spec: { type: t, categories: labels, series: t === 'pie' ? series.slice(0, 1) : series, format: fmtFor(group[0]) } });
        }
      } else {
        for (const group of byKind(res.def.measures)) {
          if (group.length < 2 && !res.compare) continue;   // a single figure is better as a tile
          const series = [{ name: res.def.filters.Scenario || 'Value', values: group.map(ms => res.total[ms].whole) }];
          if (res.compare) series.push({ name: res.compare.label, values: group.map(ms => res.compare.total[ms].whole), dashed: true });
          out.push({ title: group.map(ms => T.MEASURES[ms].label).join(', '), spec: { type: 'bar', categories: group.map(ms => T.MEASURES[ms].label), series, format: fmtFor(group[0]) } });
        }
      }
    }
    return out;
  };

  T.renderTiles = function (res) {
    return h('div.tiles-kpi', res.def.measures.map((ms, i) => {
      const v = res.total[ms].whole, M = T.MEASURES[ms];
      let delta = null;
      if (res.compare) {
        const c = res.compare.total[ms].whole;
        if (v !== null && c !== null && v !== undefined && c !== undefined) {
          const d = v - c, good = d >= 0;
          const text = M.kind === 'pct' ? `${d >= 0 ? '+' : ''}${(d * 100).toFixed(1)} pts` : `${d >= 0 ? '+' : ''}${T.formatMeasure(ms, d, true)}${c ? ` (${d >= 0 ? '+' : ''}${(d / Math.abs(c) * 100).toFixed(1)}%)` : ''}`;
          delta = h('span.kpi-delta' + (good ? '.up' : '.down'), `${good ? '▲' : '▼'} ${text} vs ${res.compare.label}`);
        }
      }
      let note = null;
      if (ms === 'lowestBank' && res.bank.length) { const low = res.bank.reduce((a, b) => (b.bank < a.bank ? b : a)); note = h('span.kpi-note', `end of ${T.monthLabel(low.month)}`); }
      return h('div.kpi-tile',
        h('span.kpi-label', M.label),
        h('span.kpi-value' + ((v || 0) < 0 && M.kind !== 'pct' ? '.neg' : ''), T.formatMeasure(ms, v, true)),
        note, delta,
        res.periods.length > 1 ? T.sparkline(res.total[ms].per, T.CHART_COLOURS[i % T.CHART_COLOURS.length]) : null);
    }));
  };

  T.renderTable = function (res) {
    const fmt = (ms, v) => T.formatMeasure(ms, v, false);
    const cell = (ms, v) => h('td' + ((v || 0) < 0 && T.MEASURES[ms].kind !== 'pct' ? '.neg' : ''), fmt(ms, v));
    const diffCell = (ms, a, b) => {
      if (a === null || b === null || a === undefined || b === undefined) return h('td', '—');
      const d = a - b;
      return h('td' + (d < 0 ? '.neg' : ''), T.MEASURES[ms].kind === 'pct' ? `${(d * 100).toFixed(1)} pts` : fmt(ms, d) + (b ? ` (${(d / Math.abs(b) * 100).toFixed(1)}%)` : ''));
    };
    const rowsOf = res.def.by ? res.rows : [];
    const wrap = h('div');
    const totalLabel = res.def.by ? 'Total' : 'All';
    if (res.periods.length === 1) {
      const head = [h('th', res.def.by ? T.DIMENSIONS[res.def.by] : ''), ...res.def.measures.flatMap(ms => res.compare
        ? [h('th', T.MEASURES[ms].label), h('th', res.compare.label), h('th', 'Difference')] : [h('th', T.MEASURES[ms].label)])];
      const line = (label, vals, cvals, strong) => h('tr' + (strong ? '.total' : ''), h('th', label), ...res.def.measures.flatMap(ms => res.compare
        ? [cell(ms, vals[ms].whole), cell(ms, cvals && cvals[ms] ? cvals[ms].whole : null), diffCell(ms, vals[ms].whole, cvals && cvals[ms] ? cvals[ms].whole : null)]
        : [cell(ms, vals[ms].whole)]));
      wrap.append(h('div.table-wrap', h('table.data', h('thead', h('tr', head)), h('tbody',
        rowsOf.map(r => line(r.label, r.values, res.compare ? res.compare.rows.get(r.key) : null)),
        line(totalLabel, res.total, res.compare ? res.compare.total : null, true)))));
    } else {
      for (const ms of res.def.measures) {
        const head = [h('th', T.MEASURES[ms].label), ...res.periods.map(p => h('th', p.label)), h('th', T.MEASURES[ms].type === 'balance' ? 'End' : 'Whole period'), res.compare ? h('th', res.compare.label) : null].filter(Boolean);
        const line = (label, v, cv, strong) => h('tr' + (strong ? '.total' : ''), h('th', label), ...v.per.map(x => cell(ms, x)), cell(ms, v.whole), res.compare ? cell(ms, cv ? cv.whole : null) : null);
        wrap.append(h('div.table-wrap', h('table.data', h('thead', h('tr', head)), h('tbody',
          rowsOf.map(r => line(r.label, r.values[ms], res.compare && res.compare.rows.get(r.key) ? res.compare.rows.get(r.key)[ms] : null)),
          line(totalLabel, res.total[ms], res.compare ? res.compare.total[ms] : null, true)))));
      }
    }
    if (res.def.by && res.def.measures.some(ms => T.MEASURES[ms].type === 'balance')) wrap.append(h('p.hint', 'Bank figures are for the whole business, so they appear on the total line only.'));
    return wrap;
  };

  T.renderReport = function (res, view) {
    const show = Object.assign({ text: true, tiles: true, chart: true, table: true }, view && view.show);
    const parts = [];
    if (show.tiles) parts.push(T.renderTiles(res));
    if (show.text) parts.push(h('section.card.summary-text', h('h3', 'Summary'), T.reportText(res).map(s => h('p', s))));
    if (show.chart) {
      const charts = T.chartsFor(res, view && view.chart);
      for (const c of charts) parts.push(h('section.card.chart-card', h('h3', c.title), T.chart(c.spec)));
      if (!charts.length && !show.tiles) parts.push(h('p.hint', 'Single figures show best as tiles: add a breakdown or monthly figures for a chart.'));
    }
    if (show.table) parts.push(h('section.card.table-card', h('h3', 'Figures'), T.renderTable(res)));
    return h('div.report', parts);
  };
  // money is shown in the report's own currency while it's drawn
  const drawReport = T.renderReport;
  T.renderReport = (res, view) => T.withCurrency(res.currency, () => drawReport(res, view));
})(window.T);

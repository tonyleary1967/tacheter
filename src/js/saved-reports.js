/* Antic add-in: saved report definitions and dashboards, kept in the workbook (Saved reports sheet:
 * ReportDefs and Dashboards tables, created here if missing) so they travel with the file. */
window.T = window.T || {};

(function (T) {
  'use strict';

  T.REPORT_TABLES = {
    ReportDefs: ['ReportID', 'Name', 'Description', 'Definition'],
    Dashboards: ['DashboardID', 'Name', 'Description', 'Items']
  };
  T.IDS.report = { prefix: 'R', width: 3 };
  T.IDS.dashboard = { prefix: 'D', width: 2 };

  T.ensureReportTables = async function (store) {
    await store.ensureTable('Saved reports', 'ReportDefs', T.REPORT_TABLES.ReportDefs, 'Saved reports and dashboards',
      'Kept by Antic (Analysis and Dashboards). Each definition is stored as text - change reports in the panel, not here.');
    await store.ensureTable('Saved reports', 'Dashboards', T.REPORT_TABLES.Dashboards, null, null, 'G');
  };

  const parse = (s, fallback) => { try { return s ? JSON.parse(s) : fallback; } catch (e) { return fallback; } };

  /** { reports: [{ id, name, description, def }], dashboards: [{ id, name, description, items: [{ report, size }] }] } */
  T.loadSaved = async function (store) {
    await T.ensureReportTables(store);
    const t = await store.loadTables(['ReportDefs', 'Dashboards']);
    return {
      reports: t.ReportDefs.rows.filter(r => r.ReportID).map(r => ({ id: r.ReportID, name: r.Name || r.ReportID, description: r.Description || '', def: parse(r.Definition, null) })).filter(r => r.def),
      dashboards: t.Dashboards.rows.filter(r => r.DashboardID).map(r => ({ id: r.DashboardID, name: r.Name || r.DashboardID, description: r.Description || '', items: parse(r.Items, []) }))
    };
  };

  /** Saves a report; returns its ID. id null = new. */
  T.saveReport = async function (store, saved, id, name, def) {
    const text = JSON.stringify(def);
    if (id) { await store.updateRows('ReportDefs', 'ReportID', [{ key: id, values: { Name: name, Definition: text } }]); return id; }
    const nid = T.nextId(saved.reports.map(r => r.id), T.IDS.report.prefix, T.IDS.report.width);
    await store.addRows('ReportDefs', [{ ReportID: nid, Name: name, Description: null, Definition: text }]);
    return nid;
  };
  T.deleteReport = async function (store, id) { await store.deleteRows('ReportDefs', 'ReportID', [id]); };

  T.saveDashboard = async function (store, saved, d) {
    const values = { Name: d.name, Description: d.description || null, Items: JSON.stringify(d.items) };
    if (d.id) { await store.updateRows('Dashboards', 'DashboardID', [{ key: d.id, values }]); return d.id; }
    const nid = T.nextId(saved.dashboards.map(x => x.id), T.IDS.dashboard.prefix, T.IDS.dashboard.width);
    await store.addRows('Dashboards', [Object.assign({ DashboardID: nid }, values)]);
    return nid;
  };
  T.deleteDashboard = async function (store, id) { await store.deleteRows('Dashboards', 'DashboardID', [id]); };

  /** Ready-made reports (docs/universal-reports-proposal.md) and the Overview dashboard that shows them */
  // mainVersion: each scenario's usual version (T.mainVersions), so the reports show its orders rather than "No version"
  T.standardReports = function (scenarios, mainVersion = {}) {
    const has = s => scenarios.includes(s);
    const main = has('Forecast') ? 'Forecast' : (scenarios[0] || '');
    const base = has('Budget') && main !== 'Budget' ? 'Budget' : null;
    const def = (o) => Object.assign({
      measures: [], filters: { Case: T.BASE_CASE, Scenario: main, Version: mainVersion[main] || '' }, by: null,
      window: { preset: 'plan', grain: 'total' }, compare: null,
      view: { show: { tiles: false, text: true, chart: true, table: true }, chart: 'auto' }
    }, o);
    const view = (tiles, text, chart, table, type = 'auto') => ({ show: { tiles, text, chart, table }, chart: type });
    return [
      { key: 'headline', name: `Headline figures${base ? `: ${main} vs ${base}` : ''}`, def: def({
        measures: ['revenue', 'grossProfit', 'grossMargin', 'netProfit', 'closingBank', 'lowestBank'],
        compare: base ? { field: 'Scenario', value: base, also: { Version: mainVersion[base] || '' } } : null, view: view(true, true, false, false) }) },
      { key: 'cash', name: 'Cash and funding need', def: def({
        measures: ['netCash', 'closingBank', 'lowestBank', 'fundingNeed'], window: { preset: 'plan', grain: 'month' }, view: view(true, true, true, false) }) },
      { key: 'trend', name: 'Monthly profit trend', def: def({
        measures: ['revenue', 'grossProfit', 'netProfit'], window: { preset: 'plan', grain: 'month' }, view: view(false, true, true, false, 'line') }) },
      { key: 'custtype', name: 'Revenue and margin by customer type', def: def({
        measures: ['revenue', 'grossProfit', 'grossMargin'], by: 'CustomerType', view: view(false, true, true, true) }) },
      { key: 'product', name: 'Product profitability', def: def({
        measures: ['revenue', 'grossProfit', 'grossMargin', 'units', 'avgPrice'], by: 'Product', view: view(false, true, true, true, 'bar') }) },
      { key: 'overheads', name: 'Overheads by group', def: def({
        measures: ['overheads'], by: 'Line', filters: { Case: T.BASE_CASE, Scenario: main, Version: '', Section: ['Overheads'] }, view: view(false, true, true, true, 'pie') }) },
      { key: 'cases', name: 'Key figures by case', def: def({
        measures: ['revenue', 'grossProfit', 'netProfit', 'closingBank', 'lowestBank'], by: 'Case', view: view(false, true, true, true, 'bar') }) },
      // stock (08/12/2026): the Stock dashboard
      { key: 'stockhead', name: 'Stock: key figures', stock: true, def: def({
        measures: ['stockValue', 'capitalTied', 'volumeSaving', 'stockDays', 'shareFromStock', 'slowStock'], view: view(true, true, false, false) }) },
      { key: 'stocktrend', name: 'Stock and capital tied up by month', stock: true, def: def({
        measures: ['stockValue', 'capitalTied'], window: { preset: 'plan', grain: 'month' }, view: view(false, false, true, false, 'line') }) },
      { key: 'stockelement', name: 'Stock by element', stock: true, def: def({
        measures: ['stockValue', 'costFromStock', 'unitsFromStock', 'slowStock'], by: 'Element', view: view(false, true, true, true, 'bar') }) },
      { key: 'stocksupplier', name: 'Stock bought and volume saving by supplier', stock: true, def: def({
        measures: ['stockBought', 'volumeSaving', 'costBought'], by: 'Supplier', view: view(false, true, true, true, 'bar') }) },
      { key: 'stockcase', name: 'Holding stock or buying for orders, by case', stock: true, def: def({
        measures: ['grossProfit', 'volumeSaving', 'capitalTied', 'lowestBank'], by: 'Case', view: view(false, true, true, true, 'bar') }) },
      // stock-takes and adjustments (09/12/2026): Actual and the main plan side by side is a case for the user; this is the main scenario
      { key: 'stockadjust', name: 'Stock adjustments by reason', stock: true, def: def({
        measures: ['stockAdjust', 'unitsAdjusted', 'shrinkage'], by: 'Adjustment', view: view(false, true, true, true, 'bar') }) },
      // the Trading account (11/12/2026): cost of sales by type (Line) and nominal code (Account), each as % of revenue
      { key: 'tradehead', name: 'Trading account: key figures', def: def({
        measures: ['revenue', 'costOfSales', 'grossProfit', 'grossMargin'], view: view(true, true, false, false) }) },
      { key: 'tradetype', name: 'Cost of sales by type', def: def({
        measures: ['costOfSales', 'cosPctSales'], by: 'Line', filters: { Case: T.BASE_CASE, Scenario: main, Version: mainVersion[main] || '', Section: ['Cost of sales'] },
        view: view(false, true, true, true, 'bar') }) },
      { key: 'tradecode', name: 'Cost of sales by nominal code', def: def({
        measures: ['costOfSales', 'cosPctSales'], by: 'Account', filters: { Case: T.BASE_CASE, Scenario: main, Version: mainVersion[main] || '', Section: ['Cost of sales'] },
        view: view(false, false, false, true) }) },
      { key: 'trademonth', name: 'Cost of sales by type, by month', def: def({
        measures: ['costOfSales'], by: 'Line', filters: { Case: T.BASE_CASE, Scenario: main, Version: mainVersion[main] || '', Section: ['Cost of sales'] },
        window: { preset: 'plan', grain: 'month' }, view: view(false, false, false, true) }) }
    ];
  };

  /** Adds the ready-made reports that aren't there yet (by name) and an Overview dashboard. Returns counts. */
  T.addStandardReports = async function (store, scenarios, mainVersion) {
    let saved = await T.loadSaved(store);
    const ids = {}, fresh = new Set();
    let added = 0;
    for (const s of T.standardReports(scenarios, mainVersion || {})) {
      const existing = saved.reports.find(r => r.name.toLowerCase() === s.name.toLowerCase());
      if (existing) { ids[s.key] = existing.id; continue; }
      ids[s.key] = await T.saveReport(store, saved, null, s.name, s.def);
      saved = await T.loadSaved(store);
      added++; fresh.add(s.key);
    }
    let dashboard = false;
    if (!saved.dashboards.some(d => d.name.toLowerCase() === 'overview')) {
      await T.saveDashboard(store, saved, { id: null, name: 'Overview', description: 'Ready-made: headline figures, cash, profit trend, customers, overheads and cases. Edit to change.',
        items: [{ report: ids.headline, size: 'wide' }, { report: ids.cash, size: 'wide' }, { report: ids.trend, size: 'normal' }, { report: ids.custtype, size: 'normal' },
          { report: ids.overheads, size: 'normal' }, { report: ids.cases, size: 'normal' }] });
      dashboard = true;
    }
    if (!saved.dashboards.some(d => d.name.toLowerCase() === 'trading account') && ids.tradehead) {
      saved = await T.loadSaved(store);
      await T.saveDashboard(store, saved, { id: null, name: 'Trading account', description: 'Ready-made: sales, cost of sales by type and nominal code (each as a % of revenue), and gross profit. Edit to change.',
        items: [{ report: ids.tradehead, size: 'wide' }, { report: ids.tradetype, size: 'wide' }, { report: ids.tradecode, size: 'wide' }, { report: ids.trademonth, size: 'wide' }] });
      dashboard = true;
      saved = await T.loadSaved(store);
    }
    if (!saved.dashboards.some(d => d.name.toLowerCase() === 'stock')) {
      saved = await T.loadSaved(store);
      await T.saveDashboard(store, saved, { id: null, name: 'Stock', description: 'Ready-made: stock value, capital tied up, volume saving, days of cover, slow-moving stock, by element, supplier and case. Edit to change.',
        items: [{ report: ids.stockhead, size: 'wide' }, { report: ids.stocktrend, size: 'wide' }, { report: ids.stockelement, size: 'normal' },
          { report: ids.stocksupplier, size: 'normal' }, { report: ids.stockcase, size: 'wide' }, { report: ids.stockadjust, size: 'wide' }] });
      dashboard = true;
    } else {
      // a Stock dashboard made before 09/12/2026: add the adjustments chart when its report is new
      const sd = saved.dashboards.find(d => d.name.toLowerCase() === 'stock');
      if (fresh.has('stockadjust') && !sd.items.some(it => it.report === ids.stockadjust)) {
        await T.saveDashboard(store, saved, Object.assign({}, sd, { items: sd.items.concat([{ report: ids.stockadjust, size: 'wide' }]) }));
        dashboard = true;
      }
    }
    return { added, dashboard };
  };

  /** Period presets: whole plan, one calendar year of the plan, or chosen months */
  T.periodPresets = function (values) {
    const months = T.monthsBetween(values._PlanStart, values.Plan_End);
    const years = [...new Set(months.map(m => T.serialToDate(m).getUTCFullYear()))];
    return [['plan', 'Whole plan'], ...years.map(y => [`year:${y}`, `Year ${y}`]), ['fixed', 'Chosen months']];
  };
  /** A copy of def with window.from/to worked out from its preset */
  T.resolveDef = function (def, values) {
    const d = JSON.parse(JSON.stringify(def));
    const p = (d.window && d.window.preset) || 'fixed';
    const start = T.monthStart(values._PlanStart), end = T.monthStart(values.Plan_End);
    if (p === 'plan') { d.window.from = start; d.window.to = end; }
    else if (p.startsWith('year:')) {
      const y = +p.slice(5);
      d.window.from = Math.max(start, T.dateToSerial(new Date(Date.UTC(y, 0, 1))));
      d.window.to = Math.min(end, T.dateToSerial(new Date(Date.UTC(y, 11, 1))));
    }
    return d;
  };
})(window.T);

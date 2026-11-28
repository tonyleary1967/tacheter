/* Tacheter add-in: saved report definitions and dashboards, kept in the workbook (Saved reports sheet:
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
      'Kept by Tacheter (Analysis and Dashboards). Each definition is stored as text - change reports in the panel, not here.');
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

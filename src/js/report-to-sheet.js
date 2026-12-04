/* Antic add-in: Send to sheet - writes a report result as a worksheet: title, what it covers, key figures,
 * summary, figure tables and native Excel charts (from the same chart choices as the panel).
 * Values, not formulas: they're refreshed by Build model for saved reports that have been sent (def.sheet). */
window.T = window.T || {};

(function (T) {
  'use strict';
  T.REPORT_SHEET_MARK = 'Antic report';
  /** markers of report sheets made before the rename (still safe to replace) */
  T.OLD_REPORT_SHEET_MARKS = ['Tacheter report'];
  const XL_TYPE = { bar: 'ColumnClustered', stacked: 'ColumnStacked', line: 'Line', area: 'Area', pie: 'Pie' };
  const FMT = { money: '#,##0;[Red]-#,##0', pct: '0.0%;[Red]-0.0%', number: '#,##0;[Red]-#,##0' };
  const fmtOf = ms => FMT[T.MEASURES[ms].kind] || FMT.number;

  /** A safe, unique-ish sheet name for a report */
  T.reportSheetName = function (name) {
    const clean = String(name || 'Analysis').replace(/[\[\]:*?/\\']/g, ' ').replace(/\s+/g, ' ').trim();
    return ('R - ' + clean).slice(0, 31).trim();
  };

  /** Spec for store.writeSheet from a report result */
  T.reportSheetSpec = function (res, sheet, title, stamp) {
    const grid = [], styles = [], charts = [];
    let row = 2;
    const put = (r, c, v) => { const i = r - 2, j = c - 2; while (grid.length <= i) grid.push([]); while (grid[i].length <= j) grid[i].push(''); grid[i][j] = v === null || v === undefined || (typeof v === 'number' && isNaN(v)) ? '' : v; };
    const col = n => T.colLetter(n);
    const heading = text => { put(row, 2, text); styles.push({ address: `B${row}`, bold: true, color: '#1F4E79', size: 12 }); row++; };
    const headerRow = (cells) => { cells.forEach((v, i) => put(row, 2 + i, v)); styles.push({ address: `B${row}:${col(1 + cells.length)}${row}`, bold: true, fill: '#1F4E79', color: '#FFFFFF' }); row++; };
    let maxCol = 2;

    put(row, 2, title); styles.push({ address: `B${row}`, bold: true, size: 16 }); row++;
    const intro = T.reportText(res)[0];
    put(row, 2, `${intro} Sent from Antic ${stamp}${res.def.sheetRefresh ? '; refreshed by Build model' : ''}.`); styles.push({ address: `B${row}`, italic: true, color: '#595959' }); row += 2;
    const show = Object.assign({ text: true, tiles: true, chart: true, table: true }, res.def.view && res.def.view.show);

    // key figures
    if (show.tiles) {
      heading('Key figures');
      headerRow(['Figure', 'Value', ...(res.compare ? [res.compare.label, 'Difference'] : [])]);
      for (const ms of res.def.measures) {
        const v = res.total[ms].whole;
        put(row, 2, T.MEASURES[ms].label); put(row, 3, v);
        if (res.compare) { const c = res.compare.total[ms].whole; put(row, 4, c); put(row, 5, v !== null && c !== null ? v - c : ''); }
        styles.push({ address: `C${row}:${res.compare ? 'E' : 'C'}${row}`, numberFormat: fmtOf(ms) });
        row++;
      }
      maxCol = Math.max(maxCol, res.compare ? 5 : 3);
      row++;
    }
    // summary
    if (show.text) {
      heading('Summary');
      for (const s of T.reportText(res).slice(1)) { put(row, 2, s); row++; }
      row++;
    }
    // figures
    const rowsOf = res.def.by ? res.rows : [];
    const byLabel = res.def.by ? T.DIMENSIONS[res.def.by] : '';
    if (show.table || show.chart) {
      heading('Figures');
      if (res.periods.length === 1) {
        const cols = res.def.measures.flatMap(ms => (res.compare ? [[ms, 'v'], [ms, 'c'], [ms, 'd']] : [[ms, 'v']]));
        headerRow([byLabel, ...cols.map(([ms, k]) => (k === 'v' ? T.MEASURES[ms].label : k === 'c' ? `${T.MEASURES[ms].label} (${res.compare.label})` : 'Difference'))]);
        const line = (label, vals, cvals, strong) => {
          put(row, 2, label);
          cols.forEach(([ms, k], i) => {
            const v = vals[ms].whole, c = cvals && cvals[ms] ? cvals[ms].whole : null;
            put(row, 3 + i, k === 'v' ? v : k === 'c' ? c : (v !== null && c !== null ? v - c : ''));
            styles.push({ address: `${col(3 + i)}${row}`, numberFormat: fmtOf(ms) });
          });
          if (strong) styles.push({ address: `B${row}:${col(2 + cols.length)}${row}`, bold: true, borderTop: true });
          row++;
        };
        rowsOf.forEach(r => line(r.label, r.values, res.compare ? res.compare.rows.get(r.key) : null));
        line(res.def.by ? 'Total' : 'All', res.total, res.compare ? res.compare.total : null, true);
        maxCol = Math.max(maxCol, 2 + cols.length);
      } else {
        for (const ms of res.def.measures) {
          headerRow([T.MEASURES[ms].label, ...res.periods.map(p => p.label), T.MEASURES[ms].type === 'balance' ? 'End' : 'Whole period', ...(res.compare ? [res.compare.label] : [])]);
          const n = res.periods.length + 1 + (res.compare ? 1 : 0);
          const line = (label, v, cv, strong) => {
            put(row, 2, label);
            v.per.forEach((x, i) => put(row, 3 + i, x));
            put(row, 3 + res.periods.length, v.whole);
            if (res.compare) put(row, 4 + res.periods.length, cv ? cv.whole : null);
            styles.push({ address: `C${row}:${col(2 + n)}${row}`, numberFormat: fmtOf(ms) });
            if (strong) styles.push({ address: `B${row}:${col(2 + n)}${row}`, bold: true, borderTop: true });
            row++;
          };
          rowsOf.forEach(r => line(r.label, r.values[ms], res.compare && res.compare.rows.get(r.key) ? res.compare.rows.get(r.key)[ms] : null));
          line(res.def.by ? 'Total' : 'All', res.total[ms], res.compare ? res.compare.total[ms] : null, true);
          maxCol = Math.max(maxCol, 2 + n);
          row++;
        }
      }
      row++;
    }
    // charts: their data goes in a block, the chart sits beside it
    if (show.chart) {
      const specs = T.chartsFor(res, res.def.view && res.def.view.chart);
      if (specs.length) heading('Charts');
      for (const c of specs) {
        put(row, 2, c.title); styles.push({ address: `B${row}`, bold: true }); row++;
        const top = row;
        const names = c.spec.type === 'pie' ? c.spec.series.slice(0, 1) : c.spec.series;
        put(row, 2, ''); names.forEach((s, i) => put(row, 3 + i, s.name)); row++;
        c.spec.categories.forEach((cat, i) => { put(row, 2, String(cat)); names.forEach((s, j) => put(row, 3 + j, s.values[i])); row++; });
        const last = col(2 + names.length);
        const measureFmt = /%/.test(c.spec.format(0.5, true)) ? FMT.pct : FMT.money;
        styles.push({ address: `C${top + 1}:${last}${row - 1}`, numberFormat: measureFmt }, { address: `B${top}:${last}${top}`, bold: true });
        const chartTop = top, chartRows = Math.max(16, row - top + 2);
        charts.push({ type: XL_TYPE[c.spec.type] || 'ColumnClustered', source: `B${top}:${last}${row - 1}`, title: c.title,
          from: `${col(Math.max(4, 3 + names.length + 1))}${chartTop}`, to: `${col(Math.max(4, 3 + names.length + 1) + 7)}${chartTop + chartRows}` });
        row = Math.max(row, chartTop + chartRows) + 2;
        maxCol = Math.max(maxCol, 3 + names.length + 8);
      }
    }
    put(2, 1 + 1, title);   // keep the title
    const widths = { A: 14, B: 230 };
    for (let c = 3; c <= maxCol; c++) widths[col(c)] = 80;
    // marker so a report sheet can be recognised and safely replaced
    return { sheet, grid, styles, widths, charts, marker: T.REPORT_SHEET_MARK, autofit: `C4:${col(maxCol)}${row}`, after: { B: 230 } };
  };

  /** Writes a (resolved) report to its sheet. Refuses to replace a sheet Antic didn't create. */
  T.sendReportToSheet = async function (store, def, data, title, sheetName, stamp) {
    const sheet = sheetName || T.reportSheetName(title);
    const existing = await store.sheetMarker(sheet);
    if (existing !== null && existing !== T.REPORT_SHEET_MARK && !T.OLD_REPORT_SHEET_MARKS.includes(existing)) throw new Error(`There's already a sheet called "${sheet}" that Antic didn't create, so it hasn't been replaced. Rename the report or that sheet.`);
    const res = T.runReport(data.ledger, T.resolveDef(def, data.values), T.reportCtx(data.values));
    res.def = Object.assign({}, res.def, { sheetRefresh: !!def.sheet });
    await store.writeSheet(T.withCurrency(res.currency, () => T.reportSheetSpec(res, sheet, title, stamp)));
    return sheet;
  };

  T.nowStamp = function () {
    const w = new Date();
    return `${T.formatDate(T.dateToSerial(new Date(Date.UTC(w.getFullYear(), w.getMonth(), w.getDate()))))} ${String(w.getHours()).padStart(2, '0')}:${String(w.getMinutes()).padStart(2, '0')}`;
  };
})(window.T);

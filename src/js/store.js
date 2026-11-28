/* Tacheter add-in: data layer.
 * ExcelStore talks to the workbook through Office.js; MockStore uses dev/mock-data.js so the
 * screens can be tried in a browser. Both expose the same async API:
 *
 *   loadTables(names)                     -> { TableName: { columns, formulaColumns, rows: [ {col: value} ] } }
 *   readValues(refs)                      -> { ref: value }   ref = defined name or "'Sheet'!A1"
 *   writeValues({ ref: value })
 *   addRows(table, [ {col: value} ])      writes input columns; formula columns keep their formulas
 *   updateRows(table, keyCol, [ {key, values} ])
 *   deleteRows(table, keyCol, [ key ])
 */
window.T = window.T || {};

(function (T) {
  'use strict';

  function splitRef(ref) {
    const m = ref.match(/^'?(.+?)'?!(\$?[A-Z]+\$?\d+)$/);
    return m ? { sheet: m[1], address: m[2] } : null;
  }

  // After a write: when the workbook is in Manual calculation, recalculate so the new or changed
  // rows show their calculated columns straight away (Automatic mode does this by itself).
  async function recalcIfManual(ctx) {
    const app = ctx.workbook.application.load('calculationMode');
    await ctx.sync();
    if (app.calculationMode === 'Manual') {
      app.calculate('Recalculate');
      await ctx.sync();
    }
  }

  // ======================================================================= Excel
  class ExcelStore {
    get isLive() { return true; }

    async loadTables(names) {
      return Excel.run(async ctx => {
        const parts = names.map(n => {
          const t = ctx.workbook.tables.getItem(n);
          return {
            name: n,
            header: t.getHeaderRowRange().load('values'),
            body: t.getDataBodyRange().load('values,formulas,rowCount')
          };
        });
        await ctx.sync();
        const out = {};
        for (const p of parts) {
          const columns = p.header.values[0];
          const firstFormulas = p.body.formulas[0] || [];
          const formulaColumns = columns.filter((c, i) => String(firstFormulas[i]).startsWith('='));
          const rows = p.body.values
            .filter(r => r.some(v => v !== ''))
            .map(r => Object.fromEntries(columns.map((c, i) => [c, r[i] === '' ? null : r[i]])));
          out[p.name] = { columns, formulaColumns, rows, formulas: firstFormulas };
        }
        return out;
      });
    }

    async readValues(refs) {
      return Excel.run(async ctx => {
        const ranges = refs.map(ref => {
          const s = splitRef(ref);
          const range = s ? ctx.workbook.worksheets.getItem(s.sheet).getRange(s.address) : ctx.workbook.names.getItem(ref).getRange();
          return range.load('values');
        });
        await ctx.sync();
        return Object.fromEntries(refs.map((ref, i) => [ref, ranges[i].values[0][0]]));
      });
    }

    async writeValues(map) {
      return Excel.run(async ctx => {
        for (const [ref, value] of Object.entries(map)) {
          const s = splitRef(ref);
          const range = s ? ctx.workbook.worksheets.getItem(s.sheet).getRange(s.address) : ctx.workbook.names.getItem(ref).getRange();
          range.values = [[value]];
        }
        await ctx.sync();
        await recalcIfManual(ctx);
      });
    }

    async addRows(tableName, records) {
      if (!records.length) return;
      return Excel.run(async ctx => {
        const t = ctx.workbook.tables.getItem(tableName);
        const header = t.getHeaderRowRange().load('values');
        const body = t.getDataBodyRange().load('formulas');
        await ctx.sync();
        const columns = header.values[0];
        const first = body.formulas[0] || [];
        // Formula columns get the column's own formula, so they stay calculated columns
        const rows = records.map(rec => columns.map((c, i) => {
          if (String(first[i]).startsWith('=')) return first[i];
          const v = rec[c];
          return v === undefined || v === null ? '' : v;
        }));
        // An empty table has one blank row: fill that instead of adding below it
        const isBlank = body.formulas.length === 1 && first.every(f => f === '');
        if (isBlank) {
          t.getDataBodyRange().getRow(0).values = [rows.shift()];
        }
        if (rows.length) t.rows.add(null, rows);
        await ctx.sync();
        await recalcIfManual(ctx);
      });
    }

    async updateRows(tableName, keyCol, changes) {
      if (!changes.length) return;
      return Excel.run(async ctx => {
        const t = ctx.workbook.tables.getItem(tableName);
        const header = t.getHeaderRowRange().load('values');
        const keys = t.columns.getItem(keyCol).getDataBodyRange().load('values');
        await ctx.sync();
        const columns = header.values[0];
        const index = new Map(keys.values.map((r, i) => [r[0], i]));
        const body = t.getDataBodyRange();
        for (const ch of changes) {
          const row = index.get(ch.key);
          if (row === undefined) throw new Error(`${tableName}: ${ch.key} not found`);
          for (const [col, value] of Object.entries(ch.values)) {
            const c = columns.indexOf(col);
            if (c < 0) throw new Error(`${tableName}: no column ${col}`);
            body.getCell(row, c).values = [[value === null || value === undefined ? '' : value]];
          }
        }
        await ctx.sync();
        await recalcIfManual(ctx);
      });
    }

    async deleteRows(tableName, keyCol, keysToDelete) {
      if (!keysToDelete.length) return;
      return Excel.run(async ctx => {
        const t = ctx.workbook.tables.getItem(tableName);
        const keys = t.columns.getItem(keyCol).getDataBodyRange().load('values');
        await ctx.sync();
        const wanted = new Set(keysToDelete);
        // Delete from the bottom up so row positions stay valid
        const rows = keys.values.map((r, i) => (wanted.has(r[0]) ? i : -1)).filter(i => i >= 0).sort((a, b) => b - a);
        for (const i of rows) t.rows.getItemAt(i).delete();
        await ctx.sync();
        await recalcIfManual(ctx);
      });
    }
  }

  // ======================================================================= Mock (browser)
  class MockStore {
    constructor(mock) {
      this.tables = {};
      for (const [name, t] of Object.entries(mock.tables)) {
        this.tables[name] = {
          columns: t.columns.slice(),
          formulaColumns: t.formulaColumns.slice(),
          rows: t.rows.map(r => Object.fromEntries(t.columns.map((c, i) => [c, r[i]])))
        };
      }
      this.values = Object.assign({}, mock.names);
    }
    get isLive() { return false; }

    async loadTables(names) {
      const out = {};
      for (const n of names) {
        const t = this.tables[n];
        if (!t) throw new Error(`Table ${n} not in sample data`);
        out[n] = { columns: t.columns, formulaColumns: t.formulaColumns, rows: t.rows.map(r => Object.assign({}, r)) };
      }
      return out;
    }
    async readValues(refs) { return Object.fromEntries(refs.map(r => [r, this.values[r] ?? null])); }
    async writeValues(map) { Object.assign(this.values, map); }
    async addRows(name, records) {
      const t = this.tables[name];
      for (const rec of records) t.rows.push(Object.fromEntries(t.columns.map(c => [c, rec[c] ?? null])));
    }
    async updateRows(name, keyCol, changes) {
      const t = this.tables[name];
      for (const ch of changes) {
        const row = t.rows.find(r => r[keyCol] === ch.key);
        if (!row) throw new Error(`${name}: ${ch.key} not found`);
        Object.assign(row, ch.values);
      }
    }
    async deleteRows(name, keyCol, keys) {
      const t = this.tables[name];
      const wanted = new Set(keys);
      t.rows = t.rows.filter(r => !wanted.has(r[keyCol]));
    }
  }

  T.createStore = function (inExcel) {
    if (inExcel) return new ExcelStore();
    if (!window.TACHETER_MOCK) throw new Error('Tacheter works inside Excel: open the Tacheter workbook and click Tacheter on the Home tab.');
    return new MockStore(window.TACHETER_MOCK);
  };
})(window.T);

/* Antic add-in: data layer.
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

  /** The template's formula for a table column (template.js), or null */
  function templateFormula(table, col) {
    const t = T.TEMPLATE && T.TEMPLATE.tables.find(x => x.name === table);
    const c = t && t.columns.find(x => x.n === col);
    return (c && c.f) || null;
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
          // a record has something in an input column (an empty table's one row of formulas isn't a record);
          // a table of formulas only (AppliedFx) keeps every row with a value
          const inputIdx = columns.map((c, i) => i).filter(i => !String(firstFormulas[i]).startsWith('='));
          const rows = p.body.values
            .filter(r => (inputIdx.length ? inputIdx.some(i => r[i] !== '') : r.some(v => v !== '')))
            .map(r => Object.fromEntries(columns.map((c, i) => [c, r[i] === '' ? null : r[i]])));
          out[p.name] = { columns, formulaColumns, rows, formulas: firstFormulas };
        }
        return out;
      });
    }

    /** The cells selected in Excel: { address, values } (dates come as serial numbers) */
    async readSelection() {
      return Excel.run(async ctx => {
        const r = ctx.workbook.getSelectedRange().load('address,values,rowCount');
        await ctx.sync();
        return { address: r.address, values: r.values };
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
        t.clearFilters();   // Excel won't add rows to a filtered table ("would move cells in a table")
        const header = t.getHeaderRowRange().load('values');
        const body = t.getDataBodyRange().load('formulas');
        await ctx.sync();
        const columns = header.values[0];
        const first = body.formulas[0] || [];
        // Formula columns get the column's own formula, so they stay calculated columns. If the table has lost
        // a formula (Excel drops them when every row is deleted), the template's formula puts it back.
        const formulaOf = i => (String(first[i]).startsWith('=') ? first[i] : templateFormula(tableName, columns[i]));
        const rows = records.map(rec => columns.map((c, i) => {
          const f = formulaOf(i);
          if (f) return f;
          const v = rec[c];
          return v === undefined || v === null ? '' : v;
        }));
        // An empty table has one blank row (perhaps with its formulas): fill that instead of adding below it
        const isBlank = body.formulas.length === 1 && first.every(f => f === '' || String(f).startsWith('=')) && first.some(f => f === '');
        if (isBlank) {
          t.getDataBodyRange().getRow(0).formulas = [rows.shift()];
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

    /** Creates the sheet and an empty table (header at B5) if the table doesn't exist yet */
    async ensureTable(sheetName, tableName, columns, title, note, startCol = 'B') {
      return Excel.run(async ctx => {
        const existing = ctx.workbook.tables.getItemOrNullObject(tableName);
        await ctx.sync();
        if (!existing.isNullObject) return false;
        let ws = ctx.workbook.worksheets.getItemOrNullObject(sheetName);
        await ctx.sync();
        if (ws.isNullObject) ws = ctx.workbook.worksheets.add(sheetName);
        if (title) { ws.getRange('B2').values = [[title]]; ws.getRange('B2').format.font.size = 16; ws.getRange('B2').format.font.bold = true; }
        if (note) { ws.getRange('B3').values = [[note]]; ws.getRange('B3').format.font.italic = true; }
        // Where: the column asked for, unless a table on the sheet is in the way or right beside it (a table that grew
        // a column since): then after the last table, with a blank column between
        const tables = ws.tables.load('items/name');
        await ctx.sync();
        const ranges = tables.items.map(t => t.getRange().load('address'));
        await ctx.sync();
        const boxes = ranges.map(r => {
          const m = String(r.address).split('!').pop().replace(/\$/g, '').match(/^([A-Z]+)(\d+)(?::([A-Z]+)(\d+))?$/);
          return m ? { c1: T.colNumber(m[1]), r1: +m[2], c2: T.colNumber(m[3] || m[1]), r2: +(m[4] || m[2]) } : null;
        }).filter(Boolean);
        let start = T.colNumber(startCol);
        const end = s => s + columns.length - 1;
        const inTheWay = s => boxes.some(b => b.r2 >= 5 && b.r1 <= 6 && s <= b.c2 + 1 && end(s) >= b.c1 - 1);
        if (inTheWay(start)) start = Math.max(start, ...boxes.map(b => b.c2 + 2));
        const first = T.colLetter(start), last = T.colLetter(end(start));
        // create the table first, then name its headings: headings written beside another table first make Excel
        // stretch that table over them ("A table can't overlap another table")
        const t = ws.tables.add(`'${sheetName}'!${first}5:${last}5`, true);
        t.name = tableName;
        await ctx.sync();
        t.getHeaderRowRange().values = [columns];
        await ctx.sync();
        return true;
      });
    }

    /** Removes table columns by heading, only those with nothing in them; returns the headings removed */
    async dropEmptyColumns(tableName, names) {
      return Excel.run(async ctx => {
        const t = ctx.workbook.tables.getItemOrNullObject(tableName);
        await ctx.sync();
        if (t.isNullObject || !names.length) return [];
        const cols = names.map(n => [n, t.columns.getItemOrNullObject(n)]);
        await ctx.sync();
        const bodies = cols.filter(([, c]) => !c.isNullObject).map(([n, c]) => [n, c, c.getDataBodyRange().load('values')]);
        await ctx.sync();
        const empty = bodies.filter(([, , b]) => b.values.every(r => r[0] === '' || r[0] === null));
        for (const [, c] of empty) c.delete();
        await ctx.sync();
        return empty.map(([n]) => n);
      });
    }

    /** Adds any of `columns` the table doesn't have yet: at its right-hand end, or, when another table
     *  beside it is in the way, as a whole sheet column inserted after the table's first (ID) column */
    /** Adds missing columns (headings bold, as inputs; `calc` lists the calculated ones, which stay plain) */
    async ensureColumns(tableName, columns, calc) {
      const plain = new Set(calc || []);
      const missing = await Excel.run(async ctx => {
        const header = ctx.workbook.tables.getItem(tableName).getHeaderRowRange().load('values');
        await ctx.sync();
        return columns.filter(c => !header.values[0].includes(c));
      });
      if (!missing.length) return missing;
      for (const c of missing) {
        try {
          await Excel.run(async ctx => { ctx.workbook.tables.getItem(tableName).columns.add(null, null, c); await ctx.sync(); });
        } catch (e) {
          // Excel won't shift part of a neighbouring table ("would move cells in a table"). Inserting a whole
          // sheet column inside the table moves everything on the sheet together, and the table takes it in.
          await Excel.run(async ctx => {
            const head = ctx.workbook.tables.getItem(tableName).getHeaderRowRange().load('address,columnIndex,rowIndex,worksheet/name');
            await ctx.sync();
            const ws = ctx.workbook.worksheets.getItem(head.worksheet.name);
            const letter = T.colLetter(head.columnIndex + 2);   // the column after the first one (columnIndex is 0-based)
            ws.getRange(`${letter}:${letter}`).insert(Excel.InsertShiftDirection.right);
            await ctx.sync();
            ws.getRange(`${letter}${head.rowIndex + 1}`).values = [[c]];
            await ctx.sync();
          });
        }
      }
      return Excel.run(async ctx => {
        const t = ctx.workbook.tables.getItem(tableName);
        const font = t.getHeaderRowRange().getCell(0, 0).format.font.load('color');
        await ctx.sync();
        // new headings look like the others (white on the dark style), bold as inputs
        for (const c of missing) { const f = t.columns.getItem(c).getHeaderRowRange().format.font; f.color = font.color; f.bold = !plain.has(c); }
        await ctx.sync();
        return missing;
      });
    }

    /** Replaces every row of a table (the table itself stays, so formulas that use it keep working) */
    async replaceRows(tableName, records, formats) {
      return Excel.run(async ctx => {
        const t = ctx.workbook.tables.getItem(tableName);
        t.clearFilters();   // a filter someone left on (e.g. the Ledger) would stop the rows being replaced
        const header = t.getHeaderRowRange().load('values');
        const body = t.getDataBodyRange().load('rowCount');
        await ctx.sync();
        const columns = header.values[0];
        if (body.rowCount > 1) t.getDataBodyRange().getOffsetRange(1, 0).getResizedRange(-1, 0).delete(Excel.DeleteShiftDirection.up);
        const first = t.getDataBodyRange().getRow(0);
        first.clear(Excel.ClearApplyTo.contents);
        await ctx.sync();
        const rows = records.map(rec => columns.map(c => (rec[c] === undefined || rec[c] === null ? '' : rec[c])));
        if (rows.length) first.values = [rows[0]];
        const CHUNK = 1000;
        for (let i = 1; i < rows.length; i += CHUNK) {
          t.rows.add(null, rows.slice(i, i + CHUNK));
          await ctx.sync();
        }
        if (formats && rows.length) {
          for (const [col, fmt] of Object.entries(formats)) {
            const ci = columns.indexOf(col); if (ci < 0) continue;
            t.columns.getItemAt(ci).getDataBodyRange().numberFormat = rows.map(() => [fmt]);
          }
        }
        await ctx.sync();
        await recalcIfManual(ctx);
      });
    }

    /** Sets number formats on whole table columns: { column: 'dd/mm/yyyy hh:mm' } */
    async formatColumns(tableName, formats) {
      return Excel.run(async ctx => {
        const t = ctx.workbook.tables.getItem(tableName);
        for (const [col, fmt] of Object.entries(formats)) t.columns.getItem(col).getDataBodyRange().numberFormat = fmt;   // one value fills the range; new rows follow the column
        await ctx.sync();
      });
    }

    /** Adds workbook names (e.g. LAMBDA helpers) that don't exist yet: { name: '=formula' } */
    async ensureNames(map) {
      return Excel.run(async ctx => {
        const items = Object.keys(map).map(n => [n, ctx.workbook.names.getItemOrNullObject(n)]);
        await ctx.sync();
        for (const [n, item] of items) if (item.isNullObject) ctx.workbook.names.add(n, map[n]);
        await ctx.sync();
      });
    }

    /** The column letter a table starts in (null if there's no such table) */
    async tableColumn(tableName) {
      return Excel.run(async ctx => {
        const t = ctx.workbook.tables.getItemOrNullObject(tableName);
        await ctx.sync();
        if (t.isNullObject) return null;
        const r = t.getRange().load('address');
        await ctx.sync();
        const m = String(r.address).split('!').pop().match(/^\$?([A-Z]+)/);
        return m ? m[1] : null;
      });
    }

    /** Defines workbook names, replacing any existing definition: { name: '=formula' } */
    async setNames(map) {
      return Excel.run(async ctx => {
        const items = Object.keys(map).map(n => [n, ctx.workbook.names.getItemOrNullObject(n)]);
        await ctx.sync();
        for (const [, item] of items) if (!item.isNullObject) item.delete();
        await ctx.sync();
        for (const [n] of items) ctx.workbook.names.add(n, map[n]);
        await ctx.sync();
      });
    }

    /** Writes a report sheet: clears it (keeping the cells in spec.keep), writes spec.grid from B2, applies styles.
     *  spec: { sheet, grid: [[value|formula]], keep: 'C4:C7', styles: [{ address, bold, italic, color, fill, numberFormat, align }],
     *          widths: { B: 34, ... }, validations: [{ address, source }], freeze: { rows, columns } } */
    async writeSheet(spec) {
      return Excel.run(async ctx => {
        let ws = ctx.workbook.worksheets.getItemOrNullObject(spec.sheet);
        await ctx.sync();
        let kept = null;
        if (ws.isNullObject) ws = ctx.workbook.worksheets.add(spec.sheet);
        else if (spec.keep) { kept = ws.getRange(spec.keep).load('values'); await ctx.sync(); kept = kept.values; }
        ws.getRange().clear(Excel.ClearApplyTo.all);
        if (spec.charts) {   // a report sheet: its old charts go too
          const old = ws.charts.load('items/name');
          await ctx.sync();
          for (const c of old.items) c.delete();
        }
        const rows = spec.grid.length, cols = Math.max(...spec.grid.map(r => r.length));
        const grid = spec.grid.map(r => { const a = r.slice(); while (a.length < cols) a.push(''); return a.map(v => (v === null || v === undefined ? '' : v)); });
        // report sheets hold text and numbers only (a label like '-£5' must not become a formula)
        if (spec.charts) ws.getRange('B2').getResizedRange(rows - 1, cols - 1).values = grid;
        else ws.getRange('B2').getResizedRange(rows - 1, cols - 1).formulas = grid;
        if (spec.marker) { const a1 = ws.getRange('A1'); a1.values = [[spec.marker]]; a1.format.font.color = '#BFBFBF'; a1.format.font.size = 8; }
        if (kept) {
          // keep what the user chose; an empty kept cell takes the new default from the grid (e.g. a picker added later)
          const m = spec.keep.match(/^([A-Z]+)(\d+)/);
          const c0 = T.colNumber(m[1]) - 2, r0 = +m[2] - 2;
          ws.getRange(spec.keep).values = kept.map((r, i) => r.map((v, j) => (v === null || v === '' ? ((grid[r0 + i] || [])[c0 + j] ?? '') : v)));
        }
        for (const s of spec.styles || []) {
          const r = ws.getRange(s.address);
          if (s.numberFormat) { const dims = T.rangeDims(s.address); r.numberFormat = Array.from({ length: dims.rows }, () => Array(dims.cols).fill(s.numberFormat)); }
          if (s.bold !== undefined) r.format.font.bold = s.bold;
          if (s.italic !== undefined) r.format.font.italic = s.italic;
          if (s.color) r.format.font.color = s.color;
          if (s.size) r.format.font.size = s.size;
          if (s.fill) r.format.fill.color = s.fill;
          if (s.align) r.format.horizontalAlignment = s.align;
          if (s.borderTop) r.format.borders.getItem('EdgeTop').style = 'Continuous';
        }
        for (const [col, w] of Object.entries(spec.widths || {})) ws.getRange(`${col}:${col}`).format.columnWidth = w;
        for (const c of spec.charts || []) {
          const ch = ws.charts.add(c.type, ws.getRange(c.source), Excel.ChartSeriesBy.columns);
          ch.title.text = c.title;
          ch.setPosition(c.from, c.to);
        }
        const api = v => window.Office && Office.context && Office.context.requirements && Office.context.requirements.isSetSupported('ExcelApi', v);
        if (spec.validations && api('1.8')) {
          for (const v of spec.validations) {
            const r = ws.getRange(v.address);
            r.dataValidation.clear();
            r.dataValidation.rule = { list: { inCellDropDown: true, source: v.source } };
          }
        }
        if (spec.freeze && api('1.7')) { ws.freezePanes.unfreeze(); ws.freezePanes.freezeAt(ws.getRange('A1').getResizedRange(spec.freeze.rows - 1, spec.freeze.columns - 1)); }
        await ctx.sync();
        await recalcIfManual(ctx);
      });
      // Fit the figure columns to what they show - in its own step, and never allowed to stop the build
      if (spec.autofit) {
        try {
          await Excel.run(async ctx => {
            const ws = ctx.workbook.worksheets.getItem(spec.sheet);
            ws.getRange(spec.autofit).format.autofitColumns();
            await ctx.sync();
            // keep at least the planned widths (all-zero months would otherwise be very narrow), and fixed ones as set
            const fitted = Object.entries(spec.widths || {}).map(([col, w]) => [col, w, ws.getRange(`${col}1`).format.load('columnWidth')]);
            await ctx.sync();
            for (const [col, w, f] of fitted) if (f.columnWidth < w) ws.getRange(`${col}:${col}`).format.columnWidth = w;
            for (const [col, w] of Object.entries(spec.after || {})) ws.getRange(`${col}:${col}`).format.columnWidth = w;
            await ctx.sync();
          });
        } catch (e) { console.warn('Column fitting skipped on ' + spec.sheet, e); }
      }
    }

    /** null if the sheet doesn't exist, otherwise the text in its A1 (report sheets have a marker there) */
    async sheetMarker(name) {
      return Excel.run(async ctx => {
        const ws = ctx.workbook.worksheets.getItemOrNullObject(name);
        await ctx.sync();
        if (ws.isNullObject) return null;
        const a1 = ws.getRange('A1').load('values');
        await ctx.sync();
        return String(a1.values[0][0] ?? '');
      });
    }

    async activateSheet(name) {
      return Excel.run(async ctx => { ctx.workbook.worksheets.getItem(name).activate(); await ctx.sync(); });
    }

    /** What the workbook holds: { tables: [name], names: [name], sheets: [name] } */
    async inventory() {
      return Excel.run(async ctx => {
        const t = ctx.workbook.tables.load('items/name'), n = ctx.workbook.names.load('items/name'), s = ctx.workbook.worksheets.load('items/name');
        await ctx.sync();
        return { tables: t.items.map(x => x.name), names: n.items.map(x => x.name), sheets: s.items.map(x => x.name) };
      });
    }

    /** Removes unused parts of older workbooks (T.OLD_PARTS in setup.js): names, sheet-level names [sheet, name],
     *  cells (cleared only while cell `when[0]` still matches `when[1]`), then sheets. Returns { removed } */
    async removeOldParts(parts) {
      return Excel.run(async ctx => {
        let removed = 0;
        const names = (parts.names || []).map(n => ctx.workbook.names.getItemOrNullObject(n));
        const sheetOf = {};
        const sheet = s => sheetOf[s] || (sheetOf[s] = ctx.workbook.worksheets.getItemOrNullObject(s));
        for (const c of parts.cells || []) sheet(c.s);
        for (const [s] of parts.sheetNames || []) sheet(s);
        for (const s of parts.sheets || []) sheet(s);
        await ctx.sync();
        names.forEach(n => { if (!n.isNullObject) { n.delete(); removed++; } });
        const scoped = (parts.sheetNames || []).filter(([s]) => !sheetOf[s].isNullObject).map(([s, n]) => sheetOf[s].names.getItemOrNullObject(n));
        const checks = (parts.cells || []).filter(c => !sheetOf[c.s].isNullObject).map(c => ({ c, r: sheetOf[c.s].getRange(c.when[0]).load('formulas') }));
        await ctx.sync();
        scoped.forEach(n => { if (!n.isNullObject) { n.delete(); removed++; } });
        for (const { c, r } of checks) if (c.when[1].test(String(r.formulas[0][0]))) { sheetOf[c.s].getRange(c.a).clear(Excel.ClearApplyTo.all); removed++; }
        await ctx.sync();
        for (const s of parts.sheets || []) if (!sheetOf[s].isNullObject) { sheetOf[s].delete(); removed++; }
        await ctx.sync();
        await recalcIfManual(ctx);
        return { removed };
      });
    }

    /** Set-up, step 1: a template table (template.js) with its header, number formats and seed rows - no formulas yet,
     *  as they may use tables and names made later. Returns false if the table is there already. */
    async buildTable(spec, rows) {
      return Excel.run(async ctx => {
        const existing = ctx.workbook.tables.getItemOrNullObject(spec.name);
        let ws = ctx.workbook.worksheets.getItemOrNullObject(spec.sheet);
        await ctx.sync();
        if (!existing.isNullObject) return false;
        if (ws.isNullObject) ws = ctx.workbook.worksheets.add(spec.sheet);
        const m = spec.at.match(/^([A-Z]+)(\d+)$/);
        const c0 = T.colNumber(m[1]), r0 = +m[2], n = spec.columns.length;
        const last = T.colLetter(c0 + n - 1);
        const body = Math.max(1, rows.length);
        // the table first, then its headings and rows: cells written beside an existing table would stretch it
        const area = ws.getRange(`${spec.at}:${last}${r0 + body}`);
        area.clear(Excel.ClearApplyTo.contents);
        const t = ws.tables.add(`'${spec.sheet}'!${spec.at}:${last}${r0 + body}`, true);
        t.name = spec.name;
        t.style = 'TableStyleMedium2';
        t.getHeaderRowRange().values = [spec.columns.map(c => c.n)];
        if (rows.length) t.getDataBodyRange().values = rows.map(r => r.map(v => (v === null || v === undefined ? '' : v)));
        // white headings on the style's dark blue; inputs are the bold ones
        t.getHeaderRowRange().format.font.color = '#FFFFFF';
        spec.columns.forEach((c, i) => {
          const col = t.columns.getItemAt(i);
          if (c.nf) col.getDataBodyRange().numberFormat = Array.from({ length: body }, () => [c.nf]);
          if (c.input) col.getHeaderRowRange().format.font.bold = true;
        });
        await ctx.sync();
        return true;
      });
    }

    /** Set-up, step 2: the table's calculated columns and drop-down lists. Returns what couldn't be added
     *  (["Table[Column]: reason"]) - one bad formula doesn't stop the rest. */
    async finishTable(spec) {
      const lists = window.Office && Office.context && Office.context.requirements && Office.context.requirements.isSetSupported('ExcelApi', '1.8');
      const jobs = spec.columns.map((c, i) => [c, i]).filter(([c]) => c.f || (c.list && lists));
      const apply = (ctx, t, rows, [c]) => {
        const r = t.columns.getItem(c.n).getDataBodyRange();
        if (c.f) r.formulas = Array.from({ length: rows }, () => [c.f]);
        if (c.list && lists) { r.dataValidation.clear(); r.dataValidation.rule = { list: { inCellDropDown: true, source: c.list } }; }
      };
      return Excel.run(async ctx => {
        const t = ctx.workbook.tables.getItem(spec.name);
        const body = t.getDataBodyRange().load('rowCount');
        await ctx.sync();
        try { jobs.forEach(j => apply(ctx, t, body.rowCount, j)); await ctx.sync(); return []; }
        catch (e) { /* find the one(s) that fail */ }
        const failed = [];
        for (const j of jobs) {
          try { apply(ctx, t, body.rowCount, j); await ctx.sync(); } catch (e) { failed.push(`${spec.name}[${j[0].n}]: ${e.message || e}`); }
        }
        return failed;
      });
    }

    /** Writes loose cells (the Dashboard, the Lists sheet): [{ s: sheet, a: address, v: value or formula, nf, b, sz, fc, fill, list }] */
    async writeCells(cells) {
      return Excel.run(async ctx => {
        const sheets = {};
        for (const name of [...new Set(cells.map(c => c.s))]) sheets[name] = ctx.workbook.worksheets.getItemOrNullObject(name);
        await ctx.sync();
        for (const [name, ws] of Object.entries(sheets)) if (ws.isNullObject) sheets[name] = ctx.workbook.worksheets.add(name);
        const lists = window.Office && Office.context && Office.context.requirements && Office.context.requirements.isSetSupported('ExcelApi', '1.8');
        const apply = c => {
          const r = sheets[c.s].getRange(c.a);
          if (c.nf) r.numberFormat = [[c.nf]];
          r.formulas = [[c.v === null || c.v === undefined ? '' : c.v]];
          if (c.b) r.format.font.bold = true;
          if (c.i) r.format.font.italic = true;
          if (c.sz) r.format.font.size = c.sz;
          if (c.fc) r.format.font.color = c.fc;
          if (c.fill) r.format.fill.color = c.fill;
          if (c.list && lists) { r.dataValidation.clear(); r.dataValidation.rule = { list: { inCellDropDown: true, source: c.list } }; }
        };
        const failed = [];
        try { cells.forEach(apply); await ctx.sync(); }
        catch (e) {   // one at a time, to keep the good ones and name the bad
          for (const c of cells) { try { apply(c); await ctx.sync(); } catch (e2) { failed.push(`${c.s}!${c.a}: ${e2.message || e2}`); } }
        }
        await recalcIfManual(ctx);
        return failed;
      });
    }

    /** Column widths in points, from column A: [w | null] (null leaves the width alone) */
    async setWidths(sheet, widths) {
      return Excel.run(async ctx => {
        const ws = ctx.workbook.worksheets.getItem(sheet);
        widths.forEach((w, i) => { if (w) { const l = T.colLetter(i + 1); ws.getRange(`${l}:${l}`).format.columnWidth = w; } });
        await ctx.sync();
      });
    }

    /** Checks existing template tables: calculated columns with rows that have lost their formula, and
     *  headings that aren't white on the panel's dark-blue table style.
     *  Returns [{ name, gaps: [{ n, f }], darkHeader }] for the tables with a problem. */
    async inspectTables(specs) {
      return Excel.run(async ctx => {
        const items = specs.map(s => ({ s, t: ctx.workbook.tables.getItemOrNullObject(s.name) }));
        await ctx.sync();
        const live = items.filter(x => !x.t.isNullObject);
        for (const x of live) {
          x.t.load('style');
          x.head = x.t.getHeaderRowRange().load('values');
          x.font = x.t.getHeaderRowRange().format.font.load('color');
          x.body = x.t.getDataBodyRange().load('formulas');
        }
        await ctx.sync();
        return live.map(x => {
          const cols = x.head.values[0];
          // a formula the template changed since (upd) counts as a gap when the workbook still has the old one
          const norm = f => String(f).replace(/_xlfn\.|_xlws\.|@|\s/g, '').toUpperCase();
          const gaps = x.s.columns.filter(c => c.f).filter(c => {
            const i = cols.indexOf(c.n);
            if (i < 0) return !!c.add;   // a calculated column added since: written once ensureColumns has made it
            if (x.body.formulas.some(r => !String(r[i]).startsWith('='))) return true;
            return !!c.upd && x.body.formulas.length > 0 && norm(x.body.formulas[0][i]) !== norm(c.f);
          }).map(c => ({ n: c.n, f: c.f, upd: !!c.upd || !!c.add, nf: c.nf }));
          const darkHeader = x.t.style === 'TableStyleMedium2' && String(x.font.color || '').toUpperCase() !== '#FFFFFF';
          const missingCols = x.s.columns.filter(c => (c.input || c.add) && !cols.includes(c.n)).map(c => c.n);   // columns added since
          const calcCols = x.s.columns.filter(c => c.add && !cols.includes(c.n)).map(c => c.n);
          return { name: x.s.name, gaps, darkHeader, missingCols, calcCols };
        }).filter(r => r.gaps.length || r.darkHeader || r.missingCols.length);
      });
    }

    /** Puts back lost formulas (whole column) and makes the headings white. Returns what couldn't be fixed. */
    async repairTable(name, fix) {
      return Excel.run(async ctx => {
        const t = ctx.workbook.tables.getItem(name);
        const body = t.getDataBodyRange().load('rowCount');
        await ctx.sync();
        const failed = [];
        if (fix.headers) { t.getHeaderRowRange().format.font.color = '#FFFFFF'; await ctx.sync(); }
        for (const c of fix.formulas || []) {
          try {
            const col = t.columns.getItem(c.n).getDataBodyRange();
            col.formulas = Array.from({ length: body.rowCount }, () => [c.f]);
            if (c.nf) col.numberFormat = Array.from({ length: body.rowCount }, () => [c.nf]);
            await ctx.sync();
          } catch (e) { failed.push(`${name}[${c.n}]: ${e.message || e}`); }
        }
        await recalcIfManual(ctx);
        return failed;
      });
    }

    async deleteRows(tableName, keyCol, keysToDelete) {
      if (!keysToDelete.length) return;
      return Excel.run(async ctx => {
        const t = ctx.workbook.tables.getItem(tableName);
        t.clearFilters();   // Excel won't delete rows from a filtered table
        const keys = t.columns.getItem(keyCol).getDataBodyRange().load('values');
        const body = t.getDataBodyRange().load('formulas');
        await ctx.sync();
        const wanted = new Set(keysToDelete);
        // Delete from the bottom up so row positions stay valid
        let rows = keys.values.map((r, i) => (wanted.has(r[0]) ? i : -1)).filter(i => i >= 0).sort((a, b) => b - a);
        if (rows.length && rows.length === keys.values.length) {
          // emptying the table: keep the top row, cleared of inputs, so the table keeps its formulas
          // (Excel forgets a table's calculated columns when its last row goes)
          rows = rows.filter(i => i !== 0);
          (body.formulas[0] || []).forEach((f, c) => { if (!String(f).startsWith('=')) body.getCell(0, c).clear(Excel.ClearApplyTo.contents); });
        }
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
      this.sample = Object.keys(mock.tables).length > 0;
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
    async readValues(refs) {
      // a name set up by writeCells/ensureNames (a new workbook) reads its cell
      const viaName = r => { const f = (this.names || {})[r]; const m = f && String(f).match(/^='?(.+?)'?!\$?([A-Z]+)\$?(\d+)$/); return m ? this.values[`'${m[1]}'!${m[2]}${m[3]}`] : undefined; };
      return Object.fromEntries(refs.map(r => [r, this.values[r] ?? viaName(r) ?? null]));
    }
    async inventory() {
      // the sample data stands for a set-up workbook, whose names aren't in mock-data.js
      if (this.sample) return { tables: Object.keys(this.tables), names: Object.keys((T.TEMPLATE || {}).names || {}), sheets: [] };
      return { tables: Object.keys(this.tables), names: [...new Set(Object.keys(this.names || {}).concat(Object.keys(this.values).filter(k => !k.includes('!'))))], sheets: [] }; }
    async buildTable(spec, rows) {
      if (this.tables[spec.name]) return false;
      const columns = spec.columns.map(c => c.n);
      this.tables[spec.name] = { columns, formulaColumns: spec.columns.filter(c => c.f).map(c => c.n),
        rows: rows.filter(r => r.some((v, i) => v !== null && !spec.columns[i].f) || spec.columns.every(c => c.f)).map(r => Object.fromEntries(columns.map((c, i) => [c, r[i] ?? null]))) };
      return true;
    }
    async finishTable() {}
    async removeOldParts(parts) {
      let removed = 0;
      for (const n of parts.names || []) if (this.names && n in this.names) { delete this.names[n]; removed++; }
      return { removed };
    }
    async inspectTables(specs) {
      return specs.filter(s => this.tables[s.name]).map(s => ({ name: s.name, gaps: [], darkHeader: false,
        missingCols: s.columns.filter(c => (c.input || c.add) && !this.tables[s.name].columns.includes(c.n)).map(c => c.n),
        calcCols: s.columns.filter(c => c.add && !this.tables[s.name].columns.includes(c.n)).map(c => c.n) })).filter(r => r.missingCols.length);
    }
    async repairTable() { return []; }
    async writeCells(cells) { for (const c of cells) if (!String(c.v).startsWith('=')) this.values[`'${c.s}'!${c.a}`] = c.v; }
    async setWidths() {}
    async formatColumns() {}
    async readSelection() { throw new Error('Reading the Excel selection only works inside Excel - in the preview, choose a file or paste instead'); }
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
    async ensureTable(sheetName, name, columns) {
      if (this.tables[name]) return false;
      this.tables[name] = { columns: columns.slice(), formulaColumns: [], rows: [] };
      return true;
    }
    async replaceRows(name, records) {
      const t = this.tables[name];
      t.rows = records.map(rec => Object.fromEntries(t.columns.map(c => [c, rec[c] ?? null])));
    }
    async ensureNames(map) { this.names = Object.assign({}, map, this.names || {}); }
    async setNames(map) { this.names = Object.assign({}, this.names || {}, map); }
    async dropEmptyColumns(name, names) { const t = this.tables[name]; if (!t) return []; const gone = names.filter(c => t.columns.includes(c) && t.rows.every(r => r[c] === null || r[c] === undefined || r[c] === '')); t.columns = t.columns.filter(c => !gone.includes(c)); for (const r of t.rows) for (const c of gone) delete r[c]; return gone; }
    async ensureColumns(name, columns) { const t = this.tables[name]; const missing = columns.filter(c => !t.columns.includes(c)); t.columns.push(...missing); return missing; }
    async writeSheet(spec) { this.sheets = this.sheets || {}; this.sheets[spec.sheet] = spec; }
    async activateSheet() {}
    async sheetMarker(name) { const s = (this.sheets || {})[name]; return s ? (s.marker || '') : null; }
  }

  T.createStore = function (inExcel) {
    if (inExcel) return new ExcelStore();
    // Antic online (development): the API's own page, taskpane.html?online
    const online = T.onlineStore && T.onlineStore();
    if (online) return online;
    // preview of a new, empty workbook: taskpane.html?blank
    if (/[?&]blank\b/.test(location.search)) return new MockStore({ tables: {}, names: {} });
    // the demonstration business (tools/demo): taskpane.html?demo
    if (/[?&]demo\b/.test(location.search) && window.TACHETER_DEMO) return new MockStore(window.TACHETER_DEMO);
    if (!window.TACHETER_MOCK) throw new Error('Antic works inside Excel: open the Antic workbook and click Antic on the Home tab.');
    return new MockStore(window.TACHETER_MOCK);
  };
})(window.T);

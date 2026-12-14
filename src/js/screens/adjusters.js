/* Antic add-in: Adjusters - what-if changes to values that come from elsewhere (prices, costs, overheads,
 * pay, contract payment days), side by side for the Base plan and every case.
 * Base plan = the named cell (as before on Business parameters); a case = its CaseValues row (blank = as Base plan). */
window.T = window.T || {};
T.screens = T.screens || {};

(function (T) {
  'use strict';
  const { h } = T;
  const UNIT = { pct: '%', days: 'days' };

  const toText = (a, v) => (v === null || v === undefined || v === '' ? '' : a.kind === 'pct' ? String(+(Number(v) * 100).toFixed(6)) : String(v));
  const fromText = (a, s) => { const x = T.num(s); return x === null ? null : a.kind === 'pct' ? +(x / 100).toFixed(8) : x; };
  /** An error message for a typed value, or '' */
  T.adjusterProblem = function (a, text, blankOk) {
    if (String(text).trim() === '') return blankOk ? '' : 'Enter a value (0 for none)';
    const x = T.num(text);
    if (x === null) return 'Enter a number';
    if (a.kind === 'days' && (!Number.isInteger(x) || x < 0)) return 'Whole days, 0 or more';
    if (a.kind === 'pct' && x <= -100) return 'More than -100%';
    return '';
  };

  /** The changes to save: { values: {ref: v}, add: [], update: [], remove: [] } from the grid's original and edited text */
  T.adjusterChanges = function (adjusters, cases, caseRows, orig, edit, nextId) {
    const out = { values: {}, add: [], update: [], remove: [] };
    for (const a of adjusters) {
      if (edit.base[a.ref] !== orig.base[a.ref]) out.values[a.ref] = fromText(a, edit.base[a.ref]);
      for (const c of cases) {
        const k = c.CaseID + '|' + a.ref;
        if (edit.cases[k] === orig.cases[k]) continue;
        const rows = caseRows.filter(r => r.CaseID === c.CaseID && r.Parameter === a.ref);
        const v = fromText(a, edit.cases[k]);
        if (v === null) out.remove.push(...rows.map(r => r.CaseValueID));
        else if (rows.length) {
          out.update.push({ key: rows[0].CaseValueID, values: { Value: v } });
          out.remove.push(...rows.slice(1).map(r => r.CaseValueID));
        } else out.add.push({ CaseValueID: nextId(), CaseID: c.CaseID, Parameter: a.ref, Value: v });
      }
    }
    return out;
  };

  T.screens.adjusters = {
    async mount(root, store) {
      const adj = T.ADJUSTERS;
      let cases, caseRows, orig, edit;

      async function load() {
        await T.ensureCaseTables(store);
        const d = await store.loadTables(['Cases', 'CaseValues']);
        cases = d.Cases.rows.filter(c => c.CaseID && c.Name).sort((a, b) => String(a.Name).localeCompare(String(b.Name)));
        caseRows = d.CaseValues.rows.filter(r => r.CaseValueID);
        const base = await store.readValues(adj.map(a => a.ref));
        orig = { base: {}, cases: {} };
        for (const a of adj) {
          orig.base[a.ref] = toText(a, base[a.ref] === null || base[a.ref] === '' ? 0 : base[a.ref]);
          for (const c of cases) {
            const r = caseRows.find(x => x.CaseID === c.CaseID && x.Parameter === a.ref);
            orig.cases[c.CaseID + '|' + a.ref] = r && r.Value !== null && r.Value !== '' ? toText(a, r.Value) : '';
          }
        }
        edit = JSON.parse(JSON.stringify(orig));
      }

      const grid = h('div.table-wrap.adjusters-wrap');
      const status = h('span.status');
      const saveBtn = h('button.primary', { onclick: save }, 'Save changes');
      const undoBtn = h('button', { onclick: () => { edit = JSON.parse(JSON.stringify(orig)); render(); } }, 'Undo changes');
      root.replaceChildren(
        h('p.lead', 'Adjusters change values that come from elsewhere: every product price and cost, overheads, pay, and the payment days in contract terms. ',
          'Base plan is what Budget and Forecast use. Each case can set its own value; blank means the same as the Base plan.'),
        grid,
        h('p.hint', 'Price, cost, overhead and pay adjusters change Budget and Forecast only; actuals are never adjusted. The delays move cash timing in every scenario. ',
          'Run Build model (Reports) to see the effect. ',
          h('button.link', { onclick: () => T.go('cases') }, 'Add, rename or switch off cases'), ' on Parameter cases, which also holds the other things a case can change (contract terms, stock, VAT and so on).'),
        h('div.action-bar', status, h('span.spacer'), undoBtn, saveBtn));

      const changed = () => JSON.stringify(edit) !== JSON.stringify(orig);
      function problems() {
        const out = {};
        for (const a of adj) {
          const p = T.adjusterProblem(a, edit.base[a.ref], false); if (p) out['base|' + a.ref] = p;
          for (const c of cases) { const k = c.CaseID + '|' + a.ref; const q = T.adjusterProblem(a, edit.cases[k], true); if (q) out[k] = q; }
        }
        return out;
      }
      function refresh() {
        const bad = problems();
        grid.querySelectorAll('input[data-k]').forEach(el => { el.classList.toggle('invalid', !!bad[el.dataset.k]); el.title = bad[el.dataset.k] || ''; });
        const n = Object.keys(bad).length;
        saveBtn.disabled = !changed() || n > 0;
        undoBtn.disabled = !changed();
        status.className = 'status' + (n ? ' bad' : '');
        status.textContent = n ? Object.values(bad)[0] + (n > 1 ? ` (and ${n - 1} more)` : '') : changed() ? 'Unsaved changes' : '';
      }

      function cell(a, key, value, placeholder, onInput) {
        return h('td.adj-cell', h('div.input-wrap',
          h('input', { value, placeholder, inputmode: 'decimal', 'data-k': key, 'aria-label': a.label, oninput: ev => { onInput(ev.target.value); refresh(); } }),
          h('span.affix', UNIT[a.kind])));
      }
      function render() {
        const groups = [];
        for (const a of adj) { let g = groups.find(x => x.name === a.group); if (!g) groups.push(g = { name: a.group, items: [] }); g.items.push(a); }
        const cols = 2 + cases.length;
        grid.replaceChildren(h('table.data.adjusters',
          h('thead', h('tr',
            h('th.adj-label', 'Adjuster'),
            h('th', 'Base plan'),
            cases.map(c => h('th', { title: c.Description || '' }, c.Name, c.Active === 'No' ? h('span.muted.small', ' (off)') : null)))),
          h('tbody', groups.map(g => [
            h('tr.adj-group', h('th', { colspan: cols }, g.name)),
            g.items.map(a => h('tr',
              h('td.adj-label', h('span', a.label), h('span.help', a.help)),
              cell(a, 'base|' + a.ref, edit.base[a.ref], '0', v => { edit.base[a.ref] = v; }),
              cases.map(c => { const k = c.CaseID + '|' + a.ref; return cell(a, k, edit.cases[k], edit.base[a.ref] || '0', v => { edit.cases[k] = v; }); })))
          ]))),
        cases.length ? '' : h('p.small.muted', 'No cases yet. ', h('button.link', { onclick: () => T.go('cases') }, 'Add a case'), ' to compare other values with the Base plan.'));
        refresh();
      }

      async function save() {
        if (Object.keys(problems()).length) return;
        saveBtn.disabled = true; status.className = 'status'; status.textContent = 'Saving…';
        try {
          const ids = caseRows.map(r => r.CaseValueID);
          const nextId = () => { const id = T.nextId(ids, T.IDS.caseValue.prefix, T.IDS.caseValue.width); ids.push(id); return id; };
          const ch = T.adjusterChanges(adj, cases, caseRows, orig, edit, nextId);
          if (Object.keys(ch.values).length) await store.writeValues(ch.values);
          if (ch.update.length) await store.updateRows('CaseValues', 'CaseValueID', ch.update);
          if (ch.remove.length) await store.deleteRows('CaseValues', 'CaseValueID', ch.remove);
          if (ch.add.length) await store.addRows('CaseValues', ch.add);
          await load(); render();
          T.toast('Saved the adjusters. Run Build model to see the effect.');
        } catch (e) { status.textContent = 'Couldn’t save: ' + (e.message || e); status.className = 'status bad'; saveBtn.disabled = false; }
      }

      await load();
      render();
      return { isDirty: changed };
    }
  };
})(window.T);

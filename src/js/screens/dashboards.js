/* Antic add-in: Dashboards - pages of saved reports (Analysis), each drawn as its own key figures,
 * summary, charts and table. Stored in the Dashboards table (saved-reports.js). */
window.T = window.T || {};
T.screens = T.screens || {};

(function (T) {
  'use strict';
  const { h } = T;

  T.screens.dashboards = {
    async mount(root, store) {
      const data = await T.loadReportData(store);
      let saved = await T.loadSaved(store);
      let currentId = saved.dashboards.length ? saved.dashboards[0].id : null;
      let editing = null;            // draft while editing: { id, name, description, items }
      let original = null;
      const isDirty = () => !!editing && JSON.stringify(editing) !== original;

      const top = h('div.report-bar');
      const body = h('div');
      root.replaceChildren(top, body);

      const reportById = id => saved.reports.find(r => r.id === id);
      let shown = [];                // [{ name, res }] of the dashboard on screen, for printing

      /** The dashboard as one print document: each report a section */
      function dashDoc() {
        const d = saved.dashboards.find(x => x.id === currentId);
        if (!d || !shown.length) return null;
        const blocks = [];
        for (const s of shown) blocks.push({ type: 'section', text: s.name, note: T.reportText(s.res)[0] }, ...T.reportBlocks(s.res, s.res.def.view));
        return { title: d.name, subtitle: d.description || '', meta: [`Dashboard of ${shown.length} report${shown.length === 1 ? '' : 's'}`], blocks };
      }

      function render() {
        // ---------- top bar ----------
        const picker = h('select', { 'aria-label': 'Dashboard', disabled: !!editing, onchange: ev => { currentId = ev.target.value; render(); } },
          saved.dashboards.length ? saved.dashboards.map(d => h('option', { value: d.id, selected: d.id === currentId }, d.name)) : h('option', { value: '' }, 'No dashboards yet'));
        top.replaceChildren(...[
          picker,
          editing ? null : h('button.primary.small', { onclick: () => edit(null) }, '+ New dashboard'),
          editing || !currentId ? null : h('button.small', { onclick: () => edit(currentId), 'data-write': '' }, 'Edit'),
          editing || !T.can('analysis') ? null : h('button.small', { onclick: () => T.go('analysis') }, 'Reports in Analysis'),
          editing ? null : h('button.small', { onclick: addStandard, 'data-write': '', title: 'Adds ready-made reports and the Overview and Stock dashboards (existing ones are kept)' }, 'Add ready-made reports'),
          editing || !currentId ? null : T.outputButton(dashDoc)
        ].filter(Boolean));

        T.clear(body);
        if (!data.ledger || !data.ledger.length) { body.append(h('div.notice', 'There is no Ledger yet: open Reports and click Build model first.')); return; }
        if (editing) return renderEditor();
        const d = saved.dashboards.find(x => x.id === currentId);
        if (!d) {
          body.append(h('div.notice', saved.reports.length
            ? 'A dashboard shows several saved reports together. Click "+ New dashboard" and choose which reports to show, or "Add ready-made reports" for a starter Overview.'
            : 'A dashboard is made from saved reports. Click "Add ready-made reports" for a starter set and an Overview dashboard, or build your own in Analysis and click "Save as report…".'));
          return;
        }
        if (d.description) body.append(h('p.lead', d.description));
        shown = [];
        const grid = h('div.dash-grid');
        for (const item of d.items) {
          const r = reportById(item.report);
          const cell = h('section.dash-item' + (item.size === 'wide' ? '.wide' : ''));
          if (!r) { cell.append(h('p.empty', 'This report has been deleted.')); grid.append(cell); continue; }
          const out = h('div');
          cell.append(h('div.dash-head', h('h3', r.name), !T.can('analysis') ? null : h('button.link.small', { onclick: () => { T.pendingReport = r.id; T.go('analysis'); } }, 'Open in Analysis')), out);
          try { const res = T.showReport(out, Object.assign(T.defaultReportDef(data.values, data.dimValues), r.def), data); if (res) shown.push({ name: r.name, res }); }
          catch (e) { out.append(h('p.status.bad', 'Couldn’t draw this report: ' + (e.message || e))); }
          grid.append(cell);
        }
        if (!d.items.length) grid.append(h('p.empty', 'This dashboard has no reports yet - click Edit to add some.'));
        body.append(grid);
      }

      async function addStandard() {
        try {
          const r = await T.addStandardReports(store, data.dimValues.Scenario, data.dimValues.mainVersion);
          saved = await T.loadSaved(store);
          const ov = saved.dashboards.find(d => d.name.toLowerCase() === 'overview');
          if (ov) currentId = ov.id;
          T.toast(r.added || r.dashboard ? `Added ${r.added} report${r.added === 1 ? '' : 's'}${r.dashboard ? ' and the ready-made dashboards' : ''}` : 'The ready-made reports are already there');
          render();
        } catch (e) { T.toast('Couldn’t add them: ' + (e.message || e), 'bad'); }
      }

      // ---------- editor ----------
      function edit(id) {
        const d = id ? saved.dashboards.find(x => x.id === id) : null;
        editing = d ? JSON.parse(JSON.stringify(d)) : { id: null, name: '', description: '', items: [] };
        original = JSON.stringify(editing);
        render();
      }
      function renderEditor() {
        const e = editing;
        const move = (i, by) => { const j = i + by; if (j < 0 || j >= e.items.length) return; [e.items[i], e.items[j]] = [e.items[j], e.items[i]]; render(); };
        const available = saved.reports.slice().sort((a, b) => a.name.localeCompare(b.name));
        const addSel = h('select', { 'aria-label': 'Add a report', onchange: ev => { if (ev.target.value) { e.items.push({ report: ev.target.value, size: 'normal' }); render(); } } },
          h('option', { value: '' }, available.length ? 'Add a saved report…' : 'No saved reports - save one in Analysis first'),
          available.map(r => h('option', { value: r.id }, r.name)));
        body.append(
          h('section.card',
            h('h3', e.id ? 'Edit dashboard' : 'New dashboard'),
            h('div.grid2',
              h('div.field.span2', h('label', { for: 'd_name' }, 'Name *'), h('input#d_name', { value: e.name, maxlength: 60, oninput: ev => { e.name = ev.target.value; } })),
              h('div.field.span2', h('label', { for: 'd_desc' }, 'Description'), h('input#d_desc', { value: e.description, oninput: ev => { e.description = ev.target.value; } })))),
          h('section.card',
            h('h3', 'Reports on this dashboard'),
            e.items.length ? h('ul.dash-items', e.items.map((it, i) => {
              const r = reportById(it.report);
              return h('li',
                h('span.li-main', h('strong', r ? r.name : '(deleted report)')),
                h('select', { 'aria-label': 'Width', onchange: ev => { it.size = ev.target.value; } },
                  [['normal', 'Normal width'], ['wide', 'Full width']].map(([v, l]) => h('option', { value: v, selected: it.size === v }, l))),
                h('button.icon', { title: 'Move up', 'aria-label': 'Move up', onclick: () => move(i, -1), disabled: i === 0 }, '↑'),
                h('button.icon', { title: 'Move down', 'aria-label': 'Move down', onclick: () => move(i, 1), disabled: i === e.items.length - 1 }, '↓'),
                h('button.icon', { title: 'Remove', 'aria-label': 'Remove', onclick: () => { e.items.splice(i, 1); render(); } }, '×'));
            })) : h('p.empty.small', 'No reports yet.'),
            addSel,
            h('p.hint', 'Each report shows as it was saved in Analysis (its figures, period, comparison and chart choices).')),
          h('div.action-bar',
            h('span.status#d_msg'), h('span.spacer'),
            e.id ? h('button.danger', { onclick: removeDash }, 'Delete') : null,
            h('button', { onclick: cancel }, 'Cancel'),
            h('button.primary', { onclick: saveDash }, e.id ? 'Save' : 'Add')));
      }
      async function cancel() {
        if (isDirty() && !(await T.confirmDiscard())) return;
        editing = null; render();
      }
      async function saveDash() {
        const e = editing, msg = body.querySelector('#d_msg');
        const name = e.name.trim();
        if (!name) { msg.textContent = 'Enter a name'; msg.className = 'status bad'; return; }
        if (saved.dashboards.some(d => d.id !== e.id && d.name.toLowerCase() === name.toLowerCase())) { msg.textContent = 'A dashboard already has that name'; msg.className = 'status bad'; return; }
        try {
          e.name = name;
          currentId = await T.saveDashboard(store, saved, e);
          saved = await T.loadSaved(store);
          editing = null; T.toast(`Saved ${name}`); render();
        } catch (err) { msg.textContent = 'Couldn’t save: ' + (err.message || err); msg.className = 'status bad'; }
      }
      async function removeDash() {
        if (!(await T.confirmDelete(`the dashboard "${editing.name}" (its reports are kept)`))) return;
        try {
          await T.deleteDashboard(store, editing.id);
          saved = await T.loadSaved(store);
          editing = null; currentId = saved.dashboards.length ? saved.dashboards[0].id : null;
          T.toast('Dashboard deleted'); render();
        } catch (err) { T.toast('Couldn’t delete: ' + (err.message || err), 'bad'); }
      }

      render();
      return { isDirty };
    }
  };
})(window.T);

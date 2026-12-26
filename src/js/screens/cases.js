/* Antic add-in: Parameter cases - named sets of parameter values (Cases + CaseValues tables on the
 * Cases sheet, created here if missing). Build model runs Base plus every active case. */
window.T = window.T || {};
T.screens = T.screens || {};

(function (T) {
  'use strict';
  const { h } = T;
  const SUFFIX = { pct: '%', days: 'days', money: '£', number: '' };

  /** Creates the Cases sheet and tables if they aren't in the workbook yet */
  T.ensureCaseTables = async function (store) {
    await store.ensureTable('Cases', 'Cases', T.CASE_TABLES.Cases, 'Parameter cases',
      'Each case changes some parameters; Build model (Antic > Reports) models Base and every active case. Edit them in Antic > Cases.');
    await store.ensureTable('Cases', 'CaseValues', T.CASE_TABLES.CaseValues, null, null, 'G');
  };

  // the parameters a case can change: the Dashboard ones, plus the numbers in the contract terms the model uses
  let caseParams = T.CASE_PARAMS;
  const paramByRef = new Map();
  const param = ref => { if (!paramByRef.size) for (const p of caseParams) paramByRef.set(p.ref, p); return paramByRef.get(ref); };
  const UNIT_KIND = { '%': 'pct', days: 'days', '£': 'money', number: 'number' };
  /** [{ ref, label, kind, group }] and base values for the term parameters a case can change */
  T.termCaseParams = function (tables) {
    const out = [], base = {};
    const typeName = new Map(((tables.TermTypes || {}).rows || []).map(t => [t.TermTypeID, t.TermType]));
    const byTerm = new Map();
    for (const p of ((tables.TermParameters || {}).rows || [])) { if (!byTerm.has(p.TermID)) byTerm.set(p.TermID, []); byTerm.get(p.TermID).push(p); }
    const terms = ((tables.CommercialTerms || {}).rows || []).slice().sort((a, b) => String(a.Name).localeCompare(String(b.Name)));
    for (const t of terms) {
      const kind = T.TERM_KINDS[t.TermType || typeName.get(t.TermTypeID)];
      if (!kind || !kind.used) continue;
      for (const p of byTerm.get(t.TermID) || []) {
        if (!UNIT_KIND[p.Unit] || !p.ParameterName) continue;
        const ref = T.termCaseRef(t.TermID, String(p.ParameterName).trim());
        out.push({ ref, label: `${t.Name}: ${p.ParameterName}`, kind: UNIT_KIND[p.Unit], group: 'Contract terms' });
        base[ref] = p.ParameterValue;
      }
    }
    return { params: out, base };
  };
  const show = (p, v) => (v === null || v === undefined || v === '' ? '—' : p.kind === 'pct' ? T.formatPct(v, 2) : p.kind === 'money' ? T.formatMoney(v) : p.kind === 'days' ? `${v} days` : p.kind === 'yesno' ? (T.vatYes(v) ? 'Yes' : 'No') : p.kind === 'date' ? T.formatDate(v) : String(v));
  // a case's value is always a number: a yes/no is 1 or 0, a date its serial
  const toInput = (p, v) => (v === null || v === undefined || v === '' ? '' : p.kind === 'yesno' ? (T.vatYes(v) ? '1' : '0') : p.kind === 'date' ? T.serialToIso(v) : p.kind === 'pct' ? String(+(Number(v) * 100).toFixed(6)) : String(v));
  const fromInput = (p, s) => { if (p.kind === 'date') return T.isoToSerial(s); const x = T.num(s); return x === null ? null : p.kind === 'pct' ? +(x / 100).toFixed(8) : x; };

  T.screens.cases = {
    async mount(root, store) {
      let data, base, draft = null, original = null, errors = {};

      async function load() {
        await T.ensureCaseTables(store);
        data = await store.loadTables(['Cases', 'CaseValues']);
        await T.ensureVat(store);
        base = Object.assign(await store.readValues(T.CASE_PARAMS.map(p => p.ref).filter(r => !T.VAT_NAMES.includes(r))), await T.readVat(store));
        let tt = {};
        for (const n of ['CommercialTerms', 'TermParameters', 'TermTypes']) { try { Object.assign(tt, await store.loadTables([n])); } catch (e) { /* older workbook */ } }
        const tp = T.termCaseParams(tt);
        const sp = T.STOCK_CASE_PARAMS || [];   // switch stock buying off (stock.js)
        caseParams = T.CASE_PARAMS.concat(tp.params, sp);
        paramByRef.clear();
        Object.assign(base, tp.base, Object.fromEntries(sp.map(p => [p.ref, p.base])));
        if (T.readStockLoss) { try { await T.ensureStockTables(store); } catch (e) { /* older workbook */ } const loss = await T.readStockLoss(store); if (loss !== null) base[T.STOCK_LOSS_NAME] = loss; }
      }
      const valuesOf = id => data.CaseValues.rows.filter(r => r.CaseID === id);

      const list = h('ul.list', { role: 'listbox', 'aria-label': 'Cases' });
      const count = h('p.count');
      const detail = h('div.detail');
      const layout = h('div.master-detail',
        h('div.master',
          h('p.small.muted', 'A case changes some parameters. Build model works out Base (the Dashboard values) and every active case, so reports can compare them. ', h('button.link', { onclick: () => T.go('adjusters') }, 'Adjusters'), ' shows the adjusters for every case side by side.'),
          h('div.toolbar', h('button.primary.small', { onclick: () => select(null) }, '+ New case')),
          count, list),
        detail);
      root.replaceChildren(layout);

      function renderList() {
        T.clear(list);
        count.textContent = `${data.Cases.rows.length} case${data.Cases.rows.length === 1 ? '' : 's'} besides Base`;
        for (const c of data.Cases.rows.slice().sort((a, b) => String(a.Name).localeCompare(b.Name))) {
          const vals = valuesOf(c.CaseID);
          const active = draft && draft.CaseID === c.CaseID;
          list.append(h('li', { class: active ? 'active' : null, 'aria-selected': active ? 'true' : 'false', onclick: () => select(c.CaseID) },
            h('span.li-main', h('strong', c.Name), h('span.muted', vals.map(v => { const p = param(v.Parameter); return p ? `${p.label} ${show(p, v.Value)}` : v.Parameter; }).join(' · ') || 'No changes yet')),
            h('span.badge.' + (c.Active === 'No' ? 'warn' : 'customer'), c.Active === 'No' ? 'Off' : 'Active')));
        }
      }

      async function select(id, copyFrom) {
        if (isDirty() && !(await T.confirmDiscard('Discard your unsaved changes to this case?'))) return;
        errors = {};
        if (copyFrom) draft = copyFrom;
        else if (id === null) draft = { CaseID: null, Name: '', Description: '', Active: 'Yes', values: [] };
        else {
          const c = data.Cases.rows.find(r => r.CaseID === id);
          draft = { CaseID: c.CaseID, Name: c.Name || '', Description: c.Description || '', Active: c.Active || 'Yes',
            values: valuesOf(id).filter(v => param(v.Parameter)).map(v => ({ ref: v.Parameter, text: toInput(param(v.Parameter), v.Value) })) };
        }
        original = copyFrom ? null : JSON.parse(JSON.stringify(draft));
        layout.classList.add('show-detail');
        renderList(); renderDetail();
      }
      function isDirty() { return !!draft && (original === null || JSON.stringify(draft) !== JSON.stringify(original)); }

      function renderDetail() {
        T.clear(detail);
        if (!draft) { detail.append(h('p.empty', 'Choose a case, or add a new one - for example "Price +5%" or "Slow payers".')); return; }
        const isNew = !draft.CaseID;
        const used = new Set(draft.values.map(v => v.ref));
        const groups = new Map();
        for (const p of caseParams) if (!used.has(p.ref)) { if (!groups.has(p.group)) groups.set(p.group, []); groups.get(p.group).push(p); }
        const picker = h('select', { 'aria-label': 'Parameter to change', onchange: ev => { if (ev.target.value) { draft.values.push({ ref: ev.target.value, text: param(ev.target.value).kind === 'yesno' ? (T.vatYes(base[ev.target.value]) ? '0' : '1') : toInput(param(ev.target.value), base[ev.target.value]) }); validate(); renderDetail(); } } },
          h('option', { value: '' }, groups.size ? 'Change a parameter…' : 'All parameters are in this case'),
          [...groups].map(([g, ps]) => h('optgroup', { label: g }, ps.map(p => h('option', { value: p.ref }, p.label)))));

        detail.append(...[
          h('div.detail-head',
            h('button.link.only-narrow', { onclick: async () => { if (!isDirty() || await T.confirmDiscard()) { draft = null; layout.classList.remove('show-detail'); renderList(); renderDetail(); } } }, '‹ List'),
            h('h2', isNew ? 'New case' : draft.Name || draft.CaseID), isNew ? null : h('span.muted', draft.CaseID)),
          h('section.card', h('div.grid2',
            h('div.field.span2', h('label', { for: 'c_name' }, 'Name *'),
              h('input#c_name', { value: draft.Name, maxlength: 40, 'data-k': 'Name', oninput: ev => { draft.Name = ev.target.value; changed(); } }),
              h('span.hint', 'Shown in reports and in the Case cell of the report sheets'), h('span.field-error', { 'data-e': 'Name' })),
            h('div.field.span2', h('label', { for: 'c_desc' }, 'Description'),
              h('input#c_desc', { value: draft.Description, oninput: ev => { draft.Description = ev.target.value; changed(); } })),
            h('div.field', h('label', { for: 'c_active' }, 'Modelled'),
              h('select#c_active', { onchange: ev => { draft.Active = ev.target.value; changed(); } },
                ['Yes', 'No'].map(v => h('option', { value: v, selected: draft.Active === v }, v === 'Yes' ? 'Yes - include in Build model' : 'No - keep but skip'))))
          )),
          h('section.card',
            h('h3', 'Parameter changes'),
            draft.values.length ? h('div.case-values',
              h('div.cv-head', h('span', 'Parameter'), h('span', 'In this case'), h('span', 'Base'), h('span')),
              draft.values.map((v, i) => {
                const p = param(v.ref);
                return h('div.cv-row',
                  h('span', p.label),
                  h('div.input-wrap' + (p.kind === 'money' ? '.prefix' : ''),
                    p.kind === 'money' ? h('span.affix', '£') : null,
                    p.kind === 'yesno' ? h('select', { 'data-k': 'v' + i, 'aria-label': p.label, onchange: ev => { v.text = ev.target.value; changed(); } },
                      [['1', 'Yes'], ['0', 'No']].map(([x, l]) => h('option', { value: x, selected: v.text === x }, l)))
                    : h('input', { value: v.text, type: p.kind === 'date' ? 'date' : 'text', inputmode: p.kind === 'date' ? null : 'decimal', 'data-k': 'v' + i, 'aria-label': p.label, oninput: ev => { v.text = ev.target.value; changed(); } }),
                    p.kind !== 'money' && SUFFIX[p.kind] !== undefined ? h('span.affix', SUFFIX[p.kind]) : null),
                  h('span.muted', show(p, base[v.ref])),
                  h('button.icon', { 'aria-label': 'Remove ' + p.label, title: 'Remove', onclick: () => { draft.values.splice(i, 1); validate(); renderDetail(); } }, '×'),
                  h('span.field-error.cv-err', { 'data-e': 'v' + i }));
              })) : h('p.empty.small', 'No changes yet: this case would be the same as Base.'),
            picker,
            h('p.hint', 'Changes apply to Budget and Forecast. Actuals are never adjusted, except by cash timing (delays, factoring, payment terms) and payroll. Under Contract terms you can change a number in a term, such as a rebate %: every customer or supplier on that term gets the change in this case.')),
          h('div.action-bar',
            h('span.status#c_status_msg'), h('span.spacer'),
            isNew ? null : h('button.danger', { onclick: remove }, 'Delete'),
            isNew ? null : h('button', { onclick: duplicate }, 'Duplicate'),
            h('button#c_undo', { onclick: () => { const id = draft.CaseID; draft = null; original = null; select(id); } }, isNew ? 'Clear' : 'Undo changes'),
            h('button.primary#c_save', { onclick: save }, isNew ? 'Add' : 'Save'))
        ].filter(Boolean));
        refresh();
      }

      function validate() {
        errors = {};
        const name = draft.Name.trim();
        if (!name) errors.Name = 'Enter a name';
        else if (name.toLowerCase() === T.BASE_CASE.toLowerCase()) errors.Name = '"Base" is the Dashboard values - choose another name';
        else if (/[,"]/.test(name)) errors.Name = "Don't use commas or quotes";
        else if (data.Cases.rows.some(c => c.CaseID !== draft.CaseID && String(c.Name).trim().toLowerCase() === name.toLowerCase())) errors.Name = 'Already used';
        draft.values.forEach((v, i) => {
          const p = param(v.ref), x = T.num(v.text);
          if (p.kind === 'date') { if (!v.text || T.isoToSerial(v.text) === null) errors['v' + i] = 'Enter a date'; return; }
          if (String(v.text).trim() === '' || x === null) errors['v' + i] = 'Enter a number';
          else if (p.kind === 'days' && (!Number.isInteger(x) || x < 0)) errors['v' + i] = 'Whole days, 0 or more';
        });
        return !Object.keys(errors).length;
      }
      function changed() { validate(); refresh(); }
      function refresh() {
        detail.querySelectorAll('[data-k]').forEach(el => el.classList.toggle('invalid', !!errors[el.dataset.k]));
        detail.querySelectorAll('[data-e]').forEach(el => { el.textContent = errors[el.dataset.e] || ''; });
        const save = detail.querySelector('#c_save'), undo = detail.querySelector('#c_undo'), msg = detail.querySelector('#c_status_msg');
        if (save) save.disabled = !isDirty() && !!draft.CaseID;
        if (undo && draft.CaseID) undo.disabled = !isDirty();
        if (msg && !msg.classList.contains('bad')) msg.textContent = isDirty() ? 'Unsaved changes' : '';
      }

      async function save() {
        if (!validate()) { refresh(); T.toast('Check the highlighted fields', 'bad'); return; }
        const btn = detail.querySelector('#c_save'); btn.disabled = true;
        const msg = detail.querySelector('#c_status_msg'); msg.className = 'status'; msg.textContent = 'Saving…';
        try {
          const isNew = !draft.CaseID;
          const fields = { Name: draft.Name.trim(), Description: draft.Description.trim() || null, Active: draft.Active };
          let id = draft.CaseID;
          if (isNew) {
            id = T.nextId(data.Cases.rows.map(c => c.CaseID), T.IDS.caseSet.prefix, T.IDS.caseSet.width);
            await store.addRows('Cases', [Object.assign({ CaseID: id }, fields)]);
          } else {
            await store.updateRows('Cases', 'CaseID', [{ key: id, values: fields }]);
            await store.deleteRows('CaseValues', 'CaseValueID', valuesOf(id).map(v => v.CaseValueID));
          }
          const existing = data.CaseValues.rows.map(v => v.CaseValueID);
          const recs = draft.values.map(v => {
            const vid = T.nextId(existing, T.IDS.caseValue.prefix, T.IDS.caseValue.width); existing.push(vid);
            return { CaseValueID: vid, CaseID: id, Parameter: v.ref, Value: fromInput(param(v.ref), v.text) };
          });
          if (recs.length) await store.addRows('CaseValues', recs);
          T.toast(isNew ? `Added ${fields.Name}` : `Saved ${fields.Name}`);
          await load();
          draft = null; original = null;
          select(id);
        } catch (e) { msg.textContent = 'Couldn’t save: ' + (e.message || e); msg.className = 'status bad'; btn.disabled = false; }
      }
      function duplicate() {
        const copy = JSON.parse(JSON.stringify(draft));
        copy.CaseID = null; copy.Name = (copy.Name + ' copy').slice(0, 40);
        draft = null; original = null;
        select(null, copy);
      }
      async function remove() {
        if (!(await T.confirmDelete(`the case "${draft.Name}"`))) return;
        try {
          await store.deleteRows('CaseValues', 'CaseValueID', valuesOf(draft.CaseID).map(v => v.CaseValueID));
          await store.deleteRows('Cases', 'CaseID', [draft.CaseID]);
          T.toast(`Deleted ${draft.Name}`);
          await load();
          draft = null; original = null; layout.classList.remove('show-detail');
          renderList(); renderDetail();
        } catch (e) { T.toast('Couldn’t delete: ' + (e.message || e), 'bad'); }
      }

      await load();
      renderList(); renderDetail();
      return { isDirty };
    }
  };

  /** Values for each active case: [{ name, values }] (Dashboard values with the case's overrides) */
  T.caseValueSets = function (casesTable, caseValuesTable, baseValues) {
    return (casesTable ? casesTable.rows : []).filter(c => c.CaseID && c.Name && c.Active !== 'No').map(c => {
      const values = Object.assign({}, baseValues);
      for (const v of caseValuesTable.rows) if (v.CaseID === c.CaseID && v.Parameter && v.Value !== null && v.Value !== '') values[v.Parameter] = Number(v.Value);
      return { name: String(c.Name).trim(), values };
    });
  };
})(window.T);

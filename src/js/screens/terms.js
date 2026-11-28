/* Tacheter add-in: Commercial terms screen.
 * Edits the CommercialTerms library and each term's parameters (TermParameters).
 * Parameter values belong to the term, so a customer who needs different values gets a new
 * term variant (Duplicate), not an edited copy of a shared one. */
window.T = window.T || {};
T.screens = T.screens || {};

(function (T) {
  'use strict';
  const { h } = T;
  const TABLES = ['CommercialTerms', 'TermParameters', 'TermTypes', 'AppliesTo', 'ParamUnits', 'EntityContracts', 'Entities'];
  const NUMERIC_UNITS = ['%', 'days', '£', 'number'];

  T.screens.terms = {
    async mount(root, store) {
      let data;
      let query = '', typeFilter = '';
      let draft = null, original = null;
      let errors = {};

      // ---------- data ----------
      async function load() {
        data = await store.loadTables(TABLES);
        data.typeById = T.byKey(data.TermTypes.rows, 'TermTypeID');
        data.paramsByTerm = new Map();
        for (const p of data.TermParameters.rows) {
          if (!data.paramsByTerm.has(p.TermID)) data.paramsByTerm.set(p.TermID, []);
          data.paramsByTerm.get(p.TermID).push(p);
        }
        const entityById = T.byKey(data.Entities.rows, 'EntityID');
        data.usersByTerm = new Map();
        for (const l of data.EntityContracts.rows) {
          if (!data.usersByTerm.has(l.TermID)) data.usersByTerm.set(l.TermID, []);
          const e = entityById.get(l.EntityID);
          data.usersByTerm.get(l.TermID).push({ id: l.EntityID, name: e ? e.Name : l.EntityID, rel: e ? e.Relationship : '' });
        }
        data.units = data.ParamUnits.rows.map(r => r.Unit).filter(Boolean);
        data.applies = data.AppliesTo.rows.map(r => r['Applies To']).filter(Boolean);
      }
      const typeName = typeId => (data.typeById.get(typeId) || {}).TermType || '';
      const users = termId => data.usersByTerm.get(termId) || [];

      // ---------- value display <-> storage ----------
      const toDisplay = (v, unit) => {
        if (v === null || v === undefined || v === '') return '';
        if (unit === '%') { const n = T.num(v); return n === null ? String(v) : String(+(n * 100).toFixed(6)); }
        return String(v);
      };
      const toStored = (s, unit) => {
        const t = String(s).trim();
        if (!NUMERIC_UNITS.includes(unit)) return t;
        const n = T.num(t);
        return unit === '%' ? +(n / 100).toFixed(8) : n;
      };

      // ---------- layout ----------
      const search = h('input.search', { type: 'search', placeholder: 'Search terms', 'aria-label': 'Search terms' });
      const typeSel = h('select', { 'aria-label': 'Term type' });
      const count = h('p.count');
      const list = h('ul.list', { role: 'listbox', 'aria-label': 'Commercial terms' });
      const detail = h('div.detail');
      const layout = h('div.master-detail',
        h('div.master',
          h('div.toolbar', search, h('button.primary.small', { onclick: () => select(null) }, '+ New')),
          typeSel, count, list),
        detail);
      root.replaceChildren(layout);
      search.addEventListener('input', () => { query = search.value.trim().toLowerCase(); renderList(); });
      typeSel.addEventListener('change', () => { typeFilter = typeSel.value; renderList(); });

      function renderTypeFilter() {
        T.clear(typeSel).append(h('option', { value: '' }, 'All types'),
          ...data.TermTypes.rows.map(t => h('option', { value: t.TermTypeID, selected: t.TermTypeID === typeFilter }, t.TermType)));
      }

      function renderList() {
        const rows = data.CommercialTerms.rows
          .filter(t => (!typeFilter || t.TermTypeID === typeFilter) &&
            (!query || String(t.Name).toLowerCase().includes(query) || String(t.TermID).toLowerCase().includes(query)))
          .sort((a, b) => typeName(a.TermTypeID).localeCompare(typeName(b.TermTypeID)) || String(a.Name).localeCompare(String(b.Name)));
        count.textContent = `${rows.length} term${rows.length === 1 ? '' : 's'}`;
        T.clear(list);
        for (const t of rows) {
          const n = users(t.TermID).length;
          const active = draft && draft.TermID === t.TermID;
          list.append(h('li', { role: 'option', 'aria-selected': active ? 'true' : 'false', class: active ? 'active' : null, onclick: () => select(t.TermID) },
            h('span.li-main', h('strong', t.Name),
              h('span.muted', `${t.TermID} · ${t.AppliesTo === 'All' ? 'Customers and suppliers' : t.AppliesTo + 's'} · ${n ? 'used by ' + n : 'not used'}`)),
            h('span.badge.type', typeName(t.TermTypeID))));
        }
        if (!rows.length) list.append(h('li.empty-row', 'No terms match.'));
      }

      // ---------- selection ----------
      function blankParam(name = '', unit = '') { return { TermParamID: null, ParameterName: name, value: '', Unit: unit }; }

      async function select(id, seed) {
        if (isDirty() && !(await T.confirmDiscard('Discard your unsaved changes to this term?'))) return;
        errors = {};
        if (seed) {
          draft = seed;
        } else if (id === null) {
          draft = { TermID: null, Name: '', TermTypeID: typeFilter || '', AppliesTo: 'Customer', Description: '', params: [] };
          if (draft.TermTypeID) applyTypeTemplate();
        } else {
          const t = data.CommercialTerms.rows.find(r => r.TermID === id);
          draft = {
            TermID: t.TermID, Name: t.Name || '', TermTypeID: t.TermTypeID || '', AppliesTo: t.AppliesTo || 'All', Description: t.Description || '',
            params: (data.paramsByTerm.get(id) || []).map(p => ({ TermParamID: p.TermParamID, ParameterName: p.ParameterName || '', value: toDisplay(p.ParameterValue, p.Unit), Unit: p.Unit || '' }))
          };
        }
        original = seed ? { TermID: null } : JSON.parse(JSON.stringify(draft));
        layout.classList.add('show-detail');
        renderList(); renderDetail();
      }

      /** A new term starts with the parameters its type needs, or those of another term of the same type */
      function applyTypeTemplate() {
        if (draft.params.some(p => p.ParameterName || p.value)) return;
        const type = typeName(draft.TermTypeID);
        const required = T.REQUIRED_TERM_PARAMS[type] || [];
        const sibling = data.CommercialTerms.rows.find(t => t.TermTypeID === draft.TermTypeID && (data.paramsByTerm.get(t.TermID) || []).length);
        const fromSibling = sibling ? data.paramsByTerm.get(sibling.TermID).map(p => [p.ParameterName, p.Unit]) : [];
        const seen = new Set();
        draft.params = [...required, ...fromSibling].filter(([n]) => !seen.has(n) && seen.add(n)).map(([n, u]) => blankParam(n, u));
        if (!draft.params.length) draft.params.push(blankParam());
        if (sibling) draft.AppliesTo = sibling.AppliesTo || draft.AppliesTo;
      }

      async function duplicate() {
        if (isDirty() && !(await T.confirmDiscard('Discard your unsaved changes and duplicate the saved term?'))) return;
        const t = data.CommercialTerms.rows.find(r => r.TermID === draft.TermID);
        const copy = {
          TermID: null, Name: uniqueName(t.Name + ' (copy)'), TermTypeID: t.TermTypeID, AppliesTo: t.AppliesTo, Description: t.Description || '',
          params: (data.paramsByTerm.get(t.TermID) || []).map(p => ({ TermParamID: null, ParameterName: p.ParameterName, value: toDisplay(p.ParameterValue, p.Unit), Unit: p.Unit }))
        };
        original = null; draft = null;
        select(null, copy);
        T.toast('Copy ready - change the values and name, then Add', 'info');
        const nameEl = detail.querySelector('#t_name'); if (nameEl) nameEl.focus();
      }

      function uniqueName(base) {
        const taken = new Set(data.CommercialTerms.rows.map(t => String(t.Name).toLowerCase()));
        let name = base, i = 2;
        while (taken.has(name.toLowerCase())) name = `${base} ${i++}`;
        return name;
      }

      /** "Payment Terms - 30 days": the part before " - " plus the parameter values */
      function suggestName() {
        const base = (draft.Name.split(' - ')[0] || '').trim() || typeName(draft.TermTypeID) || 'Term';
        const vals = draft.params.filter(p => String(p.value).trim() !== '').map(p => {
          const stored = toStored(p.value, p.Unit);
          if (p.Unit === '%') return T.formatPct(stored, 2);
          if (p.Unit === 'days') return `${stored} days`;
          if (p.Unit === '£') return T.formatMoney(stored);
          return String(stored);
        });
        return vals.length ? `${base} - ${vals.join(', ')}` : base;
      }

      function isDirty() { return !!draft && JSON.stringify(draft) !== JSON.stringify(original); }

      // ---------- detail ----------
      function renderDetail() {
        T.clear(detail);
        if (!draft) { detail.append(h('p.empty', 'Choose a term, or add a new one.')); return; }
        const isNew = !draft.TermID;
        const used = isNew ? [] : users(draft.TermID);
        const type = typeName(draft.TermTypeID);
        const required = (T.REQUIRED_TERM_PARAMS[type] || []).map(r => r[0]);

        const nameIn = h('input', { id: 't_name', value: draft.Name, maxlength: 120, oninput: ev => { draft.Name = ev.target.value; validate(); refresh(); } });
        const typeIn = h('select', { id: 't_type', disabled: used.length > 0,
          onchange: ev => { draft.TermTypeID = ev.target.value; if (isNew) applyTypeTemplate(); validate(); renderDetail(); } },
          h('option', { value: '' }, 'Choose…'), data.TermTypes.rows.map(t => h('option', { value: t.TermTypeID, selected: draft.TermTypeID === t.TermTypeID }, t.TermType)));
        const appliesIn = h('select', { id: 't_applies', onchange: ev => { draft.AppliesTo = ev.target.value; validate(); refresh(); } },
          data.applies.map(a => h('option', { value: a, selected: draft.AppliesTo === a }, a === 'All' ? 'Customers and suppliers' : a + 's only')));
        const descIn = h('input', { id: 't_desc', value: draft.Description, maxlength: 250, placeholder: 'Optional', oninput: ev => { draft.Description = ev.target.value; refresh(); } });

        detail.append(...[
          h('div.detail-head',
            h('button.link.only-narrow', { onclick: async () => { if (!isDirty() || await T.confirmDiscard()) { draft = null; original = null; layout.classList.remove('show-detail'); renderList(); renderDetail(); } } }, '‹ List'),
            h('h2', isNew ? 'New term' : draft.Name || draft.TermID),
            isNew ? null : h('span.muted', draft.TermID)),
          used.length ? h('div.notice',
            h('strong', `Shared by ${used.length} ${used.length === 1 ? 'customer or supplier' : 'customers and suppliers'}. `),
            'Changing its values changes them for all of them. To give one of them different values, use ',
            h('button.link', { onclick: duplicate }, 'Duplicate'), ' and link them to the copy.') : null,
          h('section.card',
            h('div.grid2',
              h('div.field.span2', h('label', { for: 't_name' }, 'Name *'),
                h('div.input-wrap', nameIn, h('button.affix-btn', { type: 'button', title: 'Build the name from the parameter values', onclick: () => { draft.Name = suggestName(); validate(); renderDetail(); } }, 'Suggest')),
                h('span.field-error', errors.Name || '')),
              h('div.field', h('label', { for: 't_type' }, 'Type *'), typeIn,
                used.length ? h('span.hint', 'Fixed while the term is in use') : null,
                h('span.field-error', errors.TermTypeID || '')),
              h('div.field', h('label', { for: 't_applies' }, 'Applies to'), appliesIn, h('span.field-error', errors.AppliesTo || '')),
              h('div.field.span2', h('label', { for: 't_desc' }, 'Description'), descIn)
            )
          ),
          renderParams(required),
          isNew ? null : renderUsers(used),
          h('div.action-bar',
            h('span.status#t_status_msg'),
            h('span.spacer'),
            isNew ? null : h('button.danger', { onclick: remove, disabled: used.length > 0, title: used.length ? 'In use - remove it from its customers and suppliers first' : null }, 'Delete'),
            isNew ? null : h('button', { onclick: duplicate, title: 'Start a new term from this one' }, 'Duplicate'),
            h('button', { onclick: () => { const id = draft.TermID; draft = null; original = null; select(id); }, id: 't_undo' }, isNew ? 'Clear' : 'Undo changes'),
            h('button.primary', { onclick: save, id: 't_save' }, isNew ? 'Add' : 'Save'))
        ].filter(Boolean));
        refresh();
      }

      function renderParams(required) {
        const rows = draft.params.map((p, i) => {
          const locked = required.includes(p.ParameterName) && !!draft.TermID;
          const err = errors['p' + i] || {};
          const nameIn = h('input', { value: p.ParameterName, 'aria-label': 'Parameter name', placeholder: 'Name', disabled: locked,
            title: locked ? 'The workbook reads this parameter by name' : null, class: err.name ? 'invalid' : null,
            oninput: ev => { p.ParameterName = ev.target.value; validate(); refresh(); } });
          const valIn = h('input', { value: p.value, 'aria-label': (p.ParameterName || 'Parameter') + ' value', placeholder: 'Value',
            inputmode: NUMERIC_UNITS.includes(p.Unit) ? 'decimal' : null, class: err.value ? 'invalid' : null,
            oninput: ev => { p.value = ev.target.value; validate(); refresh(); } });
          const affix = { '%': '%', days: 'days', '£': '£' }[p.Unit];
          const valWrap = affix === '£' ? h('div.input-wrap.prefix', h('span.affix', '£'), valIn)
            : affix ? h('div.input-wrap', valIn, h('span.affix', affix)) : valIn;
          const unitIn = h('select', { 'aria-label': 'Unit', class: err.unit ? 'invalid' : null, onchange: ev => { p.Unit = ev.target.value; validate(); renderDetail(); } },
            h('option', { value: '' }, 'Unit…'), data.units.map(u => h('option', { value: u, selected: p.Unit === u }, u)));
          return h('div.param-edit',
            h('div.pe-name', nameIn),
            h('div.pe-value', valWrap),
            h('div.pe-unit', unitIn),
            h('button.icon', { 'aria-label': 'Remove ' + (p.ParameterName || 'parameter'), title: locked ? 'Required for this type' : 'Remove', disabled: locked,
              onclick: () => { draft.params.splice(i, 1); validate(); renderDetail(); } }, '×'),
            (err.name || err.value || err.unit) ? h('span.field-error.pe-error', [err.name, err.value, err.unit].filter(Boolean).join(' · ')) : null);
        });
        return h('section.card',
          h('h3', 'Parameters'),
          rows.length ? h('div.param-head', h('span', 'Name'), h('span', 'Value'), h('span', 'Unit')) : null,
          ...rows,
          rows.length ? null : h('p.empty.small', 'No parameters yet.'),
          h('button.small', { onclick: () => { draft.params.push(blankParam()); renderDetail(); const ins = detail.querySelectorAll('.pe-name input'); if (ins.length) ins[ins.length - 1].focus(); } }, '+ Add parameter'),
          errors.params ? h('p.field-error', errors.params) : null,
          required.length ? h('p.hint', `${typeName(draft.TermTypeID)} terms need ${required.map(r => '“' + r + '”').join(' and ')}: the workbook reads ${required.length > 1 ? 'them' : 'it'} by name.`) : null
        );
      }

      function renderUsers(used) {
        if (!used.length) return h('p.muted.small', 'Not linked to any customer or supplier yet. Link it from Customers and suppliers.');
        const shown = used.slice(0, 12);
        return h('section.card',
          h('h3', `Used by (${used.length})`),
          h('p.small.users', shown.map(u => u.name).join(', ') + (used.length > shown.length ? ` and ${used.length - shown.length} more` : '')));
      }

      // ---------- validation, save, delete ----------
      function validate() {
        errors = {};
        const name = draft.Name.trim();
        if (!name) errors.Name = 'Enter a name';
        else if (data.CommercialTerms.rows.some(t => t.TermID !== draft.TermID && String(t.Name).trim().toLowerCase() === name.toLowerCase())) errors.Name = 'Another term has this name';
        if (!draft.TermTypeID) errors.TermTypeID = 'Choose a type';
        if (draft.TermID && draft.AppliesTo !== 'All') {
          const other = users(draft.TermID).filter(u => u.rel && u.rel !== draft.AppliesTo);
          if (other.length) errors.AppliesTo = `Linked to ${other.length} ${other[0].rel.toLowerCase()}${other.length > 1 ? 's' : ''} - remove those links first`;
        }
        const seen = new Set();
        draft.params.forEach((p, i) => {
          const e = {};
          const n = p.ParameterName.trim();
          if (!n) e.name = 'Name needed';
          else if (seen.has(n.toLowerCase())) e.name = 'Name used twice';
          seen.add(n.toLowerCase());
          if (!p.Unit) e.unit = 'Choose a unit';
          const v = String(p.value).trim();
          if (v === '') e.value = 'Value needed';
          else if (NUMERIC_UNITS.includes(p.Unit)) {
            const num = T.num(v);
            if (num === null) e.value = 'Enter a number';
            else if (p.Unit === 'days' && (num < 0 || !Number.isInteger(num))) e.value = 'Whole days, 0 or more';
          }
          if (Object.keys(e).length) errors['p' + i] = e;
        });
        const required = (T.REQUIRED_TERM_PARAMS[typeName(draft.TermTypeID)] || []).map(r => r[0]);
        const missing = required.filter(r => !draft.params.some(p => p.ParameterName.trim() === r));
        if (missing.length) errors.params = `Needs ${missing.map(m => '“' + m + '”').join(' and ')}`;
        return Object.keys(errors).length === 0;
      }

      function refresh() {
        const msg = detail.querySelector('#t_status_msg');
        const saveBtn = detail.querySelector('#t_save'); const undo = detail.querySelector('#t_undo');
        for (const [k, sel] of [['Name', '#t_name'], ['TermTypeID', '#t_type'], ['AppliesTo', '#t_applies']]) {
          const el = detail.querySelector(sel); if (!el) continue;
          el.classList.toggle('invalid', !!errors[k]);
          const fe = el.closest('.field').querySelector('.field-error');
          if (fe) fe.textContent = errors[k] || '';
        }
        detail.querySelectorAll('.param-edit').forEach((row, i) => {
          const e = errors['p' + i] || {};
          row.querySelector('.pe-name input').classList.toggle('invalid', !!e.name);
          row.querySelector('.pe-value input').classList.toggle('invalid', !!e.value);
          row.querySelector('.pe-unit select').classList.toggle('invalid', !!e.unit);
          let fe = row.querySelector('.pe-error');
          const text = [e.name, e.value, e.unit].filter(Boolean).join(' · ');
          if (text && !fe) { fe = h('span.field-error.pe-error'); row.append(fe); }
          if (fe) fe.textContent = text;
        });
        if (saveBtn) saveBtn.disabled = !isDirty() && !!draft.TermID;
        if (undo && draft.TermID) undo.disabled = !isDirty();
        if (msg && !msg.classList.contains('bad')) msg.textContent = isDirty() ? 'Unsaved changes' : '';
      }

      async function save() {
        if (!validate()) { renderDetail(); T.toast('Check the highlighted fields', 'bad'); return; }
        const btn = detail.querySelector('#t_save'); btn.disabled = true;
        const msg = detail.querySelector('#t_status_msg'); msg.textContent = 'Saving…';
        try {
          const isNew = !draft.TermID;
          const fields = { TermTypeID: draft.TermTypeID, AppliesTo: draft.AppliesTo, Name: draft.Name.trim(), Description: draft.Description.trim() || null };
          if (isNew) {
            draft.TermID = T.nextId(data.CommercialTerms.rows.map(t => t.TermID), T.IDS.term.prefix, T.IDS.term.width);
            await store.addRows('CommercialTerms', [Object.assign({ TermID: draft.TermID }, fields)]);
          } else {
            const changed = Object.fromEntries(Object.entries(fields).filter(([k, v]) => String(v ?? '') !== String(original[k] ?? '')));
            if (Object.keys(changed).length) await store.updateRows('CommercialTerms', 'TermID', [{ key: draft.TermID, values: changed }]);
          }
          // Parameters: delete dropped ones, update changed ones, add new ones
          const before = isNew ? [] : original.params;
          const keptIds = new Set(draft.params.map(p => p.TermParamID).filter(Boolean));
          const dropped = before.filter(p => p.TermParamID && !keptIds.has(p.TermParamID)).map(p => p.TermParamID);
          if (dropped.length) await store.deleteRows('TermParameters', 'TermParamID', dropped);
          const updates = [];
          for (const p of draft.params.filter(x => x.TermParamID)) {
            const o = before.find(x => x.TermParamID === p.TermParamID) || {};
            const values = {};
            if (p.ParameterName.trim() !== o.ParameterName) values.ParameterName = p.ParameterName.trim();
            if (p.Unit !== o.Unit) values.Unit = p.Unit;
            if (String(p.value).trim() !== String(o.value).trim() || p.Unit !== o.Unit) values.ParameterValue = toStored(p.value, p.Unit);
            if (Object.keys(values).length) updates.push({ key: p.TermParamID, values });
          }
          if (updates.length) await store.updateRows('TermParameters', 'TermParamID', updates);
          const existing = data.TermParameters.rows.map(r => r.TermParamID);
          const adds = draft.params.filter(p => !p.TermParamID).map(p => {
            const id = T.nextId(existing, T.IDS.termParam.prefix, T.IDS.termParam.width);
            existing.push(id);
            return { TermParamID: id, TermID: draft.TermID, ParameterName: p.ParameterName.trim(), ParameterValue: toStored(p.value, p.Unit), Unit: p.Unit };
          });
          if (adds.length) await store.addRows('TermParameters', adds);

          const savedId = draft.TermID;
          T.toast(isNew ? `Added ${fields.Name} (${savedId})` : `Saved ${fields.Name}`);
          await load();
          draft = null; original = null;
          select(savedId);
        } catch (e) {
          msg.textContent = 'Couldn’t save: ' + (e.message || e); msg.className = 'status bad';
          btn.disabled = false;
        }
      }

      async function remove() {
        if (!(await T.confirm(`Delete the term “${draft.Name}” and its parameters? This can't be undone here (use Excel's Undo straight away if needed).`, { title: 'Delete', ok: 'Delete', danger: true }))) return;
        try {
          const ids = (data.paramsByTerm.get(draft.TermID) || []).map(p => p.TermParamID);
          await store.deleteRows('TermParameters', 'TermParamID', ids);
          await store.deleteRows('CommercialTerms', 'TermID', [draft.TermID]);
          T.toast(`Deleted ${draft.Name}`);
          await load();
          draft = null; original = null; layout.classList.remove('show-detail');
          renderList(); renderDetail();
        } catch (e) {
          T.toast('Couldn’t delete: ' + (e.message || e), 'bad');
        }
      }

      await load();
      renderTypeFilter(); renderList(); renderDetail();
      return { isDirty };
    }
  };
})(window.T);

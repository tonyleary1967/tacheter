/* Antic add-in: Commercial terms screen.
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
        await T.ensureTermTables(store);
        data = await store.loadTables(TABLES);
        try { data.DefaultTerms = (await store.loadTables(['DefaultTerms'])).DefaultTerms; } catch (e) { data.DefaultTerms = null; }
        try { data.EntityTypes = (await store.loadTables(['EntityTypes'])).EntityTypes; } catch (e) { data.EntityTypes = { rows: [] }; }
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
      const kindOf = typeId => T.TERM_KINDS[typeName(typeId)] || null;
      const kindParam = name => { const k = draft && kindOf(draft.TermTypeID); return k ? k.params.find(p => p.name.toLowerCase() === String(name).trim().toLowerCase()) : null; };

      // ---------- the fixed form: a kind the model knows shows exactly its own parameters ----------
      // Each entry of draft.params then has key = the kind parameter's name (null for a parameter the
      // kind doesn't use, kept from an older term). Stored names and units are never changed.
      const norm = s => String(s || '').trim().toLowerCase();
      const fixedKind = typeId => { const k = kindOf(typeId); return k && k.params.length ? k : null; };
      const isAlt = (kind, kp) => !!(kind.oneOf && kp && kind.oneOf.includes(kp.unit));
      const kpOf = (kind, p) => (p.key ? kind.params.find(k => k.name === p.key) : null);
      const requiredNames = typeId => (T.REQUIRED_TERM_PARAMS[typeName(typeId)] || []).map(r => r[0]);
      const needed = (kind, kp) => !!kp.required || requiredNames(draft.TermTypeID).includes(kp.name) || isAlt(kind, kp);
      /** Shown and saved: not the other half of an either/or pair */
      const inPlay = (kind, p) => { const kp = kpOf(kind, p); return !!kp && !(isAlt(kind, kp) && kp.unit !== draft.choice); };

      function fixParams(kind, params, isNew) {
        const used = new Set(), out = [];
        for (const kp of kind.params) {
          let i = params.findIndex((p, j) => !used.has(j) && norm(p.ParameterName) === norm(kp.name));
          // an older term may name its per-unit / % parameter differently: match it by unit
          if (i < 0 && isAlt(kind, kp)) i = params.findIndex((p, j) => !used.has(j) && p.Unit === kp.unit && !kind.params.some(k => norm(k.name) === norm(p.ParameterName)));
          if (i >= 0) { used.add(i); out.push(Object.assign({}, params[i], { key: kp.name })); continue; }
          const v = kp.choices ? kp.choices[0] : (isNew && !isAlt(kind, kp) ? (kp.default ?? '') : '');
          out.push(Object.assign(blankParam(kp.name, kp.unit, v), { key: kp.name }));
        }
        params.forEach((p, j) => { if (!used.has(j) && (p.TermParamID || String(p.value).trim() !== '')) out.push(Object.assign({}, p, { key: null })); });
        return out;
      }
      /** Puts draft.params into the fixed form for a known kind, or back to plain rows for any other type */
      function shape(d, isNew) {
        const kind = fixedKind(d.TermTypeID);
        if (!kind) {
          delete d.choice;
          d.params = d.params.filter(p => p.TermParamID || String(p.value).trim() !== '' || !('key' in p)).map(p => { const c = Object.assign({}, p); delete c.key; return c; });
          return d;
        }
        d.params = fixParams(kind, d.params, isNew);
        if (isNew) d.params = d.params.filter(p => p.key);      // nothing stored yet: drop what belonged to another type
        if (kind.oneOf) {
          const hit = d.params.find(p => isAlt(kind, kpOf(kind, p)) && String(p.value).trim() !== '');
          d.choice = hit ? kpOf(kind, hit).unit : kind.oneOf[0];
        } else delete d.choice;
        return d;
      }
      /** A fixed-form value's problem, or '' */
      function checkValue(p, kp, req) {
        const v = String(p.value).trim();
        if (v === '') return req ? 'Needed' : '';
        if (kp.name === 'Currency' && !/^[A-Za-z]{3}$/.test(v)) return 'A 3-letter code, such as GBP';
        const unit = p.Unit || kp.unit;
        if (!NUMERIC_UNITS.includes(unit)) return '';
        const n = T.num(v);
        if (n === null) return 'Enter a number';
        if (unit === 'days' && !Number.isInteger(n)) return 'Whole days';
        if (unit === 'days' && n < 0 && !kp.signed) return 'Whole days, 0 or more';
        if (unit === '%' && (n < 0 || n > 100)) return 'Between 0% and 100%';
        if (unit === '£' && n < 0) return '0 or more';
        return '';
      }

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
      const typeSel = h('div.type-filter');
      const count = h('p.count');
      const list = h('ul.list', { role: 'listbox', 'aria-label': 'Commercial terms' });
      const detail = h('div.detail');
      const layout = h('div.master-detail',
        h('div.master',
          h('div.toolbar', search, h('button.primary.small', { onclick: () => select(null) }, '+ New')),
          h('button.small', { onclick: () => openDefaults(), title: 'Terms for every customer or supplier of a type, or for all of them, when their own contract has none' }, 'Default terms…'),
          typeSel, count, list),
        detail);
      root.replaceChildren(layout);
      search.addEventListener('input', () => { query = search.value.trim().toLowerCase(); renderList(); });

      function renderTypeFilter() {
        typeSel.replaceChildren(T.choiceList([['', 'All types'], ...data.TermTypes.rows.map(t => [t.TermTypeID, t.TermType])], typeFilter,
          v => { typeFilter = v; renderList(); }, { label: 'Term type' }));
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
      function blankParam(name = '', unit = '', value = '') { return { TermParamID: null, ParameterName: name, value, Unit: unit }; }

      async function select(id, seed) {
        if (isDirty() && !(await T.confirmDiscard('Discard your unsaved changes to this term?'))) return;
        closeDefaults();
        errors = {};
        if (seed) {
          draft = shape(seed, true);
        } else if (id === null) {
          draft = { TermID: null, Name: '', TermTypeID: typeFilter || '', AppliesTo: 'Customer', Description: '', params: [] };
          if (draft.TermTypeID) applyTypeTemplate();
        } else {
          const t = data.CommercialTerms.rows.find(r => r.TermID === id);
          draft = {
            TermID: t.TermID, Name: t.Name || '', TermTypeID: t.TermTypeID || '', AppliesTo: t.AppliesTo || 'All', Description: t.Description || '',
            params: (data.paramsByTerm.get(id) || []).map(p => ({ TermParamID: p.TermParamID, ParameterName: p.ParameterName || '', value: toDisplay(p.ParameterValue, p.Unit), Unit: p.Unit || '' }))
          };
          shape(draft, false);
        }
        original = seed ? { TermID: null } : JSON.parse(JSON.stringify(draft));
        layout.classList.add('show-detail');
        renderList(); renderDetail();
      }

      /** A new term starts with the parameters its type needs, or those of another term of the same type */
      function applyTypeTemplate() {
        const fk = fixedKind(draft.TermTypeID);
        if (fk) { shape(draft, !draft.TermID); if (fk.for !== 'All') draft.AppliesTo = fk.for; return; }
        // from a known kind to a type of the user's own: a new term starts afresh, a saved one keeps what it stores
        if (draft.params.some(p => 'key' in p)) { if (draft.TermID) shape(draft, false); else draft.params = []; }
        if (draft.params.some(p => p.ParameterName || p.value)) return;
        const type = typeName(draft.TermTypeID);
        const required = T.REQUIRED_TERM_PARAMS[type] || [];
        const kind = T.TERM_KINDS[type];
        // a known kind: its own parameters (the first of a pair such as per unit / % of sales); otherwise copy another term of the type
        const fromKind = kind ? kind.params.filter((p, i) => p.required || p.choices || (kind.oneOf && p.unit === kind.oneOf[0]) || (kind.oneOf && p.unit === 'text' && !p.optional)).map(p => [p.name, p.unit, p.choices ? p.choices[0] : (p.default ?? '')]) : [];
        const sibling = data.CommercialTerms.rows.find(t => t.TermTypeID === draft.TermTypeID && (data.paramsByTerm.get(t.TermID) || []).length);
        const fromSibling = sibling && !kind ? data.paramsByTerm.get(sibling.TermID).map(p => [p.ParameterName, p.Unit]) : [];
        const seen = new Set();
        draft.params = [...required, ...fromKind, ...fromSibling].filter(([n]) => !seen.has(n) && seen.add(n)).map(([n, u, v]) => blankParam(n, u, v || ''));
        if (!draft.params.length) draft.params.push(blankParam());
        if (kind && kind.for !== 'All') draft.AppliesTo = kind.for;
        else if (sibling) draft.AppliesTo = sibling.AppliesTo || draft.AppliesTo;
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

      function isDirty() { return (!!draft && JSON.stringify(draft) !== JSON.stringify(original)) || (!!defaults && JSON.stringify(defaults) !== JSON.stringify(origDefaults)); }

      // ---------- default terms (DefaultTerms): by customer or supplier type, or for all of them ----------
      let defaults = null, origDefaults = null, defErrors = [];
      async function openDefaults() {
        if (isDirty() && !(await T.confirmDiscard())) return;
        if (!data.DefaultTerms) { T.toast('Default terms need the DefaultTerms table: open Workbook set-up, or ask someone with Edit access to open this screen', 'bad'); return; }
        draft = null; original = null;
        defaults = data.DefaultTerms.rows.filter(r => r.DefaultTermID).map(r => ({ id: r.DefaultTermID, Relationship: r.Relationship || 'Customer', TypeID: r.TypeID || '', TermID: r.TermID || '',
          start: T.serialToIso(r.Start) || '', end: T.serialToIso(r.End) || '' }));
        origDefaults = JSON.parse(JSON.stringify(defaults));
        layout.classList.add('show-detail');
        renderList(); renderDefaults();
      }
      function closeDefaults() { defaults = null; origDefaults = null; }
      function validateDefaults() {
        defErrors = defaults.map(() => '');
        const lo = r => r.start || '0000', hi = r => r.end || '9999';
        const kindOfTerm = id => typeName((data.CommercialTerms.rows.find(t => t.TermID === id) || {}).TermTypeID);
        defaults.forEach((r, i) => {
          if (!r.TermID) { defErrors[i] = 'Choose a term'; return; }
          if (r.start && r.end && r.end < r.start) { defErrors[i] = 'Ends before it starts'; return; }
          const k = kindOfTerm(r.TermID);
          const j = defaults.findIndex((o, x) => x !== i && o.TermID && o.Relationship === r.Relationship && o.TypeID === r.TypeID && kindOfTerm(o.TermID) === k && lo(o) <= hi(r) && lo(r) <= hi(o));
          if (j >= 0 && T.SINGLE_TERM_TYPES.includes(k)) defErrors[i] = `Overlaps row ${j + 1}: give them dates that don't overlap`;
        });
        return defErrors.every(e => !e);
      }
      function renderDefaults() {
        T.clear(detail);
        validateDefaults();
        const types = rel => data.EntityTypes.rows.filter(t => t.Relationship === rel);
        const termsFor = rel => data.CommercialTerms.rows.filter(t => (t.AppliesTo === 'All' || t.AppliesTo === rel) && T.DEFAULTABLE_KINDS.includes(typeName(t.TermTypeID)))
          .sort((a, b) => typeName(a.TermTypeID).localeCompare(typeName(b.TermTypeID)) || String(a.Name).localeCompare(String(b.Name)));
        const rowsEl = defaults.map((r, i) => h('tr',
          h('td', h('select', { 'aria-label': 'For', onchange: ev => { r.Relationship = ev.target.value; r.TypeID = ''; renderDefaults(); } },
            ['Customer', 'Supplier'].map(v => h('option', { value: v, selected: r.Relationship === v }, v + 's')))),
          h('td', T.choiceList([['', 'All types'], ...types(r.Relationship).map(t => [t.TypeID, t.Type])], r.TypeID, v => { r.TypeID = v; renderDefaults(); }, { label: 'Type' })),
          h('td', (() => {
            const el = T.choiceList([['', 'Choose…'], ...termsFor(r.Relationship).map(t => [t.TermID, `${typeName(t.TermTypeID)}: ${t.Name}`])], r.TermID, v => { r.TermID = v; renderDefaults(); }, { label: 'Term' });
            if (defErrors[i] === 'Choose a term') el.classList.add('invalid');
            return el;
          })()),
          h('td', h('input', { type: 'date', value: r.start, 'aria-label': 'From', onchange: ev => { r.start = ev.target.value; renderDefaults(); } })),
          h('td', h('input', { type: 'date', value: r.end, 'aria-label': 'To', onchange: ev => { r.end = ev.target.value; renderDefaults(); } })),
          h('td', h('button.icon', { 'aria-label': 'Remove row ' + (i + 1), title: 'Remove', onclick: () => { defaults.splice(i, 1); renderDefaults(); } }, '×'))));
        const errs = defErrors.map((e, i) => (e ? `Row ${i + 1}: ${e}` : null)).filter(Boolean);
        detail.append(
          h('div.detail-head',
            h('button.link.only-narrow', { onclick: async () => { if (!isDirty() || await T.confirmDiscard()) { closeDefaults(); layout.classList.remove('show-detail'); renderDetail(); } } }, '‹ List'),
            h('h2', 'Default terms')),
          h('p.small', 'A customer’s or supplier’s own contract comes first. For each kind of term it doesn’t have, the default for its type applies, then the default for all customers or all suppliers. ',
            'Budget and Forecast orders use the terms in force on their order date, so changing a term here or in a contract updates the plan. Leave the dates blank for a default that always applies.'),
          h('section.card',
            defaults.length ? h('table.defaults-table',
              h('thead', h('tr', ['For', 'Type', 'Term', 'From', 'To', ''].map(x => h('th', x)))),
              h('tbody', rowsEl)) : h('p.empty.small', 'No default terms yet: customers and suppliers use only their own contracts.'),
            h('button.small', { onclick: () => { defaults.push({ id: null, Relationship: 'Customer', TypeID: '', TermID: '', start: '', end: '' }); renderDefaults(); } }, '+ Add a default'),
            errs.length ? h('p.field-error', errs.join(' · ')) : null),
          h('div.action-bar',
            h('span.status#d_status_msg', isDirty() ? 'Unsaved changes' : ''),
            h('span.spacer'),
            h('button', { onclick: () => { defaults = JSON.parse(JSON.stringify(origDefaults)); renderDefaults(); }, disabled: !isDirty() }, 'Undo changes'),
            h('button.primary#d_save', { onclick: saveDefaults, disabled: !isDirty() }, 'Save')));
      }
      async function saveDefaults() {
        if (!validateDefaults()) { renderDefaults(); T.toast('Check the highlighted rows', 'bad'); return; }
        const msg = detail.querySelector('#d_status_msg'); msg.textContent = 'Saving…';
        try {
          const serial = iso => (iso ? T.isoToSerial(iso) : null);
          const rec = r => ({ Relationship: r.Relationship, TypeID: r.TypeID || null, TermID: r.TermID, Start: serial(r.start), End: serial(r.end) });
          const keep = new Set(defaults.map(r => r.id).filter(Boolean));
          const removed = origDefaults.filter(r => r.id && !keep.has(r.id)).map(r => r.id);
          if (removed.length) await store.deleteRows('DefaultTerms', 'DefaultTermID', removed);
          const updates = defaults.filter(r => r.id).filter(r => JSON.stringify(r) !== JSON.stringify(origDefaults.find(o => o.id === r.id))).map(r => ({ key: r.id, values: rec(r) }));
          if (updates.length) await store.updateRows('DefaultTerms', 'DefaultTermID', updates);
          const ids = data.DefaultTerms.rows.map(r => r.DefaultTermID);
          const adds = defaults.filter(r => !r.id).map(r => { const id = T.nextId(ids, T.IDS.defaultTerm.prefix, T.IDS.defaultTerm.width); ids.push(id); return Object.assign({ DefaultTermID: id }, rec(r)); });
          if (adds.length) await store.addRows('DefaultTerms', adds);
          T.toast('Saved the default terms');
          closeDefaults(); await load(); await openDefaults();
        } catch (e) {
          msg.textContent = 'Couldn’t save: ' + (e.message || e); msg.className = 'status bad';
        }
      }

      // ---------- detail ----------
      function renderDetail() {
        T.clear(detail);
        if (!draft) { detail.append(h('p.empty', 'Choose a term, or add a new one.')); return; }
        const isNew = !draft.TermID;
        const used = isNew ? [] : users(draft.TermID);
        const type = typeName(draft.TermTypeID);
        const required = (T.REQUIRED_TERM_PARAMS[type] || []).map(r => r[0]);

        const nameIn = h('input', { id: 't_name', value: draft.Name, maxlength: 120, oninput: ev => { draft.Name = ev.target.value; validate(); refresh(); } });
        // the panel's own list (16 or more types): Excel's native drop-down can open and shut at once in the narrow panel
        const typeOpts = [['', 'Choose…'], ...data.TermTypes.rows.map(t => [t.TermTypeID, t.TermType])];
        const typeIn = used.length
          ? h('select', { disabled: true }, h('option', { value: draft.TermTypeID }, type || draft.TermTypeID))
          : T.choiceList(typeOpts, draft.TermTypeID, v => { draft.TermTypeID = v; if (isNew) applyTypeTemplate(); else shape(draft, false); validate(); renderDetail(); }, { label: 'Type' });
        typeIn.id = 't_type';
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
            ),
            kindOf(draft.TermTypeID) ? h('p.kind-note', h('strong', kindOf(draft.TermTypeID).used ? 'In the model: ' : 'Not in the model yet: '), kindOf(draft.TermTypeID).effect) : null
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

      /** A known kind: one row per parameter, with fixed names and units, and no extra rows */
      function renderFixedParams(kind) {
        const rows = [];
        const alts = kind.params.filter(kp => isAlt(kind, kp));
        if (alts.length) rows.push(h('div.param-fixed',
          h('label', { for: 't_charge' }, 'Charged as *'),
          h('div.pe-value', h('select', { id: 't_charge', onchange: ev => {
            draft.choice = ev.target.value;
            draft.params.forEach(p => { const kp = kpOf(kind, p); if (isAlt(kind, kp) && kp.unit !== draft.choice) p.value = ''; });
            validate(); renderDetail();
            const el = detail.querySelector('.param-fixed[data-pi] input'); if (el) el.focus();
          } }, alts.map(kp => h('option', { value: kp.unit, selected: draft.choice === kp.unit }, `${kp.name} (${kp.unit})`))))));
        draft.params.forEach((p, i) => {
          if (!inPlay(kind, p)) return;
          const kp = kpOf(kind, p), id = 'tp_' + i, req = needed(kind, kp);
          const err = (errors['p' + i] || {}).value;
          const unit = p.Unit || kp.unit;
          const onIn = ev => { p.value = ev.target.value; validate(); refresh(); };
          const valIn = kp.choices
            ? h('select', { id, class: err ? 'invalid' : null, onchange: onIn }, [...new Set([...kp.choices, p.value].filter(Boolean))].map(c => h('option', { value: c, selected: p.value === c }, c)))
            : h('input', { id, value: p.value, class: err ? 'invalid' : null, inputmode: NUMERIC_UNITS.includes(unit) ? 'decimal' : null,
              placeholder: req ? '' : 'Optional', maxlength: kp.name === 'Currency' ? 3 : null, oninput: onIn });
          const affix = { '%': '%', days: 'days', '£': '£' }[unit];
          const valWrap = affix === '£' ? h('div.input-wrap.prefix', h('span.affix', '£'), valIn)
            : affix ? h('div.input-wrap', valIn, h('span.affix', affix)) : valIn;
          rows.push(h('div.param-fixed', { 'data-pi': String(i) },
            h('label', { for: id }, kp.name + (req ? ' *' : '')),
            h('div.pe-value', valWrap),
            kp.help ? h('span.hint', kp.help) : null,
            err ? h('span.field-error.pe-error', err) : null));
        });
        const extras = draft.params.map((p, i) => [p, i]).filter(([p]) => !p.key);
        return h('section.card',
          h('h3', 'Parameters'),
          ...rows,
          extras.length ? h('div.param-extras',
            h('h4', 'Other parameters (not used by the model)'),
            h('p.hint', `The model doesn’t read these for ${typeName(draft.TermTypeID)} terms. They were saved with the term earlier: remove them, or keep them as notes.`),
            ...extras.map(([p, i]) => h('div.param-extra',
              h('span', h('strong', p.ParameterName || '(no name)'), ': ', String(p.value), p.Unit && p.Unit !== 'text' ? ' ' + p.Unit : ''),
              h('button.icon', { 'aria-label': 'Remove ' + (p.ParameterName || 'parameter'), title: 'Remove', onclick: () => { draft.params.splice(i, 1); validate(); renderDetail(); } }, '×')))) : null,
          errors.params ? h('p.field-error', errors.params) : null);
      }

      function renderParams(required) {
        const fk = fixedKind(draft.TermTypeID);
        if (fk) return renderFixedParams(fk);
        const rows = draft.params.map((p, i) => {
          const locked = required.includes(p.ParameterName) && !!draft.TermID;
          const err = errors['p' + i] || {};
          const nameIn = h('input', { value: p.ParameterName, 'aria-label': 'Parameter name', placeholder: 'Name', disabled: locked,
            title: locked ? 'The workbook reads this parameter by name' : null, class: err.name ? 'invalid' : null,
            oninput: ev => { p.ParameterName = ev.target.value; validate(); refresh(); } });
          const kp = kindParam(p.ParameterName);
          const valIn = kp && kp.choices
            ? h('select', { 'aria-label': (p.ParameterName || 'Parameter') + ' value', class: err.value ? 'invalid' : null, onchange: ev => { p.value = ev.target.value; validate(); refresh(); } },
              [...new Set([...kp.choices, p.value].filter(Boolean))].map(c => h('option', { value: c, selected: p.value === c }, c)))
            : h('input', { value: p.value, 'aria-label': (p.ParameterName || 'Parameter') + ' value', placeholder: 'Value',
              inputmode: NUMERIC_UNITS.includes(p.Unit) ? 'decimal' : null, class: err.value ? 'invalid' : null,
              oninput: ev => { p.value = ev.target.value; validate(); refresh(); } });
          const affix = { '%': '%', days: 'days', '£': '£' }[p.Unit];
          const valWrap = affix === '£' ? h('div.input-wrap.prefix', h('span.affix', '£'), valIn)
            : affix ? h('div.input-wrap', valIn, h('span.affix', affix)) : valIn;
          const unitIn = h('select', { 'aria-label': 'Unit', class: err.unit ? 'invalid' : null, onchange: ev => { p.Unit = ev.target.value; validate(); renderDetail(); } },
            h('option', { value: '' }, 'Unit…'), data.units.map(u => h('option', { value: u, selected: p.Unit === u }, u)));
          return h('div.param-edit', { 'data-pi': String(i) },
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
          h('div.toolbar',
            h('button.small', { onclick: () => { draft.params.push(blankParam()); renderDetail(); const ins = detail.querySelectorAll('.pe-name input'); if (ins.length) ins[ins.length - 1].focus(); } }, '+ Add parameter'),
            // the kind's other parameters, one click each (only one of a pair such as per unit / % of sales)
            ...(kindOf(draft.TermTypeID) ? kindOf(draft.TermTypeID).params.filter(kp => !draft.params.some(p => p.ParameterName.trim().toLowerCase() === kp.name.toLowerCase()))
              .filter(kp => !(kindOf(draft.TermTypeID).oneOf || []).includes(kp.unit) || !draft.params.some(p => (kindOf(draft.TermTypeID).oneOf || []).includes(p.Unit)))
              .map(kp => h('button.small', { title: kp.help || null, onclick: () => { draft.params.push(blankParam(kp.name, kp.unit, kp.choices ? kp.choices[0] : '')); validate(); renderDetail(); } }, '+ ' + kp.name)) : [])),
          errors.params ? h('p.field-error', errors.params) : null,
          draft.TermTypeID && !kindOf(draft.TermTypeID) ? h('p.hint', 'A type of your own: the model doesn’t read it, so you choose its parameters.') : null,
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
        const fk = fixedKind(draft.TermTypeID);
        if (fk) {
          draft.params.forEach((p, i) => {
            if (!inPlay(fk, p)) return;
            const msg = checkValue(p, kpOf(fk, p), needed(fk, kpOf(fk, p)));
            if (msg) errors['p' + i] = { value: msg };
          });
          if (fk === T.TERM_KINDS.Factoring) {
            const at = name => draft.params.findIndex(p => p.key === name);
            const a = at('Advance'), f = at('Fee');
            if (a >= 0 && f >= 0 && !errors['p' + a] && !errors['p' + f] && (T.num(draft.params[a].value) || 0) + (T.num(draft.params[f].value) || 0) > 100)
              errors['p' + f] = { value: 'Advance and fee can’t be more than 100% together' };
          }
          return Object.keys(errors).length === 0;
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
            else if (p.Unit === 'days' && !Number.isInteger(num)) e.value = 'Whole days';
            else if (p.Unit === 'days' && num < 0 && !(kindParam(n) || {}).signed) e.value = 'Whole days, 0 or more';
          }
          if (!e.value && kindOf(draft.TermTypeID) === T.TERM_KINDS.Factoring && p.Unit === '%') {
            const adv = draft.params.find(q => /advance/i.test(q.ParameterName)), fee = draft.params.find(q => /fee/i.test(q.ParameterName));
            if (adv && fee && (T.num(adv.value) || 0) + (T.num(fee.value) || 0) > 100) e.value = 'Advance and fee can’t be more than 100% together';
          }
          if (Object.keys(e).length) errors['p' + i] = e;
        });
        const required = (T.REQUIRED_TERM_PARAMS[typeName(draft.TermTypeID)] || []).map(r => r[0]);
        const missing = required.filter(r => !draft.params.some(p => p.ParameterName.trim() === r));
        if (missing.length) errors.params = `Needs ${missing.map(m => '“' + m + '”').join(' and ')}`;
        const kind = kindOf(draft.TermTypeID);
        if (kind && kind.oneOf && kind.oneOf.every(u => draft.params.some(p => p.Unit === u))) errors.params = 'Use either an amount per unit or a share of sales, not both';
        if (kind && kind.oneOf && !kind.oneOf.some(u => draft.params.some(p => p.Unit === u))) errors.params = 'Needs an amount per unit (£) or a share of sales (%)';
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
        detail.querySelectorAll('[data-pi]').forEach(row => {
          const e = errors['p' + row.dataset.pi] || {};
          const mark = (sel, on) => { const el = row.querySelector(sel); if (el) el.classList.toggle('invalid', on); };
          mark('.pe-name input', !!e.name);
          mark('.pe-value input, .pe-value select', !!e.value);
          mark('.pe-unit select', !!e.unit);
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
          // Parameters: delete dropped ones, update changed ones, add new ones.
          // In the fixed form a blank optional value (or the other half of an either/or pair) isn't stored.
          const fk = fixedKind(draft.TermTypeID);
          const plist = !fk ? draft.params : draft.params
            .filter(p => !p.key || (inPlay(fk, p) && String(p.value).trim() !== ''))
            .map(p => (p.key === 'Currency' ? Object.assign({}, p, { value: String(p.value).trim().toUpperCase() }) : p));
          const before = isNew ? [] : original.params.filter(p => p.TermParamID);
          const keptIds = new Set(plist.map(p => p.TermParamID).filter(Boolean));
          const dropped = before.filter(p => p.TermParamID && !keptIds.has(p.TermParamID)).map(p => p.TermParamID);
          if (dropped.length) await store.deleteRows('TermParameters', 'TermParamID', dropped);
          const updates = [];
          for (const p of plist.filter(x => x.TermParamID)) {
            const o = before.find(x => x.TermParamID === p.TermParamID) || {};
            const values = {};
            if (p.ParameterName.trim() !== o.ParameterName) values.ParameterName = p.ParameterName.trim();
            if (p.Unit !== o.Unit) values.Unit = p.Unit;
            if (String(p.value).trim() !== String(o.value).trim() || p.Unit !== o.Unit) values.ParameterValue = toStored(p.value, p.Unit);
            if (Object.keys(values).length) updates.push({ key: p.TermParamID, values });
          }
          if (updates.length) await store.updateRows('TermParameters', 'TermParamID', updates);
          const existing = data.TermParameters.rows.map(r => r.TermParamID);
          const adds = plist.filter(p => !p.TermParamID).map(p => {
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
        if (data.DefaultTerms && data.DefaultTerms.rows.some(r => r.TermID === draft.TermID)) { T.toast('This term is a default term: remove it from Default terms first', 'bad'); return; }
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

/* Tacheter add-in: Customers and suppliers screen.
 * Edits the Entities table and the entity's contract (EntityContracts links to CommercialTerms). */
window.T = window.T || {};
T.screens = T.screens || {};

(function (T) {
  'use strict';
  const { h } = T;
  const MAX_LIST = 200;
  const TABLES = ['Entities', 'EntityTypes', 'EntityStatus', 'CommercialTerms', 'TermParameters', 'EntityContracts', 'Orders', 'ElementSources', 'TermTypes', 'Fx'];

  T.screens.entities = {
    async mount(root, store) {
      let data;                       // loaded tables
      let query = '', show = 'All';   // list filters
      let draft = null, original = null;
      let errors = {};

      // ---------- data ----------
      async function load() {
        data = await store.loadTables(TABLES);
        data.base = (await store.readValues(['ReportingCurrency'])).ReportingCurrency || 'GBP';
        data.currencies = [...new Set([data.base, ...data.Fx.rows.map(r => r.Currency).filter(Boolean)])];
        data.typeById = T.byKey(data.EntityTypes.rows, 'TypeID');
        data.termById = T.byKey(data.CommercialTerms.rows, 'TermID');
        data.paramsByTerm = new Map();
        for (const p of data.TermParameters.rows) {
          if (!data.paramsByTerm.has(p.TermID)) data.paramsByTerm.set(p.TermID, []);
          data.paramsByTerm.get(p.TermID).push(p);
        }
        data.linksByEntity = new Map();
        for (const l of data.EntityContracts.rows) {
          if (!data.linksByEntity.has(l.EntityID)) data.linksByEntity.set(l.EntityID, []);
          data.linksByEntity.get(l.EntityID).push(l);
        }
      }
      const entityTerms = id => (data.linksByEntity.get(id) || []).map(l => l.TermID);
      const isCurrencyTerm = id => T.currencyOfTerm(data, id) !== null;
      /** the entity's default currency: its Currency term, else the reporting currency */
      const currencyOf = terms => { const id = terms.find(isCurrencyTerm); return id ? T.currencyOfTerm(data, id) : data.base; };
      const termSummary = termId => (data.paramsByTerm.get(termId) || [])
        .map(p => `${p.ParameterName}: ${T.formatByUnit(p.ParameterValue, p.Unit)}`).join(' · ');
      const usage = id => ({
        orders: data.Orders.rows.filter(o => o['Customer ID'] === id).length,
        sources: data.ElementSources.rows.filter(s => s.SupplierID === id).length
      });

      // ---------- layout ----------
      const search = h('input.search', { type: 'search', placeholder: 'Search by name or ID', 'aria-label': 'Search' });
      const filters = h('div.segmented', ['All', 'Customer', 'Supplier'].map(v =>
        h('button', { 'data-v': v, class: v === show ? 'on' : null, onclick: () => { show = v; renderList(); } }, v === 'All' ? 'All' : v + 's')));
      const count = h('p.count');
      const list = h('ul.list', { role: 'listbox', 'aria-label': 'Customers and suppliers' });
      const detail = h('div.detail');
      const layout = h('div.master-detail',
        h('div.master',
          h('div.toolbar', search, h('button.primary.small', { onclick: () => select(null) }, '+ New')),
          filters, count, list),
        detail);
      root.replaceChildren(layout);
      search.addEventListener('input', () => { query = search.value.trim().toLowerCase(); renderList(); });

      function renderList() {
        for (const b of filters.children) b.classList.toggle('on', b.dataset.v === show);
        const rows = data.Entities.rows.filter(e =>
          (show === 'All' || e.Relationship === show) &&
          (!query || String(e.Name).toLowerCase().includes(query) || String(e.EntityID).toLowerCase().includes(query)));
        count.textContent = rows.length > MAX_LIST ? `Showing ${MAX_LIST} of ${rows.length} - refine the search` : `${rows.length} found`;
        T.clear(list);
        for (const e of rows.slice(0, MAX_LIST)) {
          const active = draft && draft.EntityID === e.EntityID;
          list.append(h('li', { role: 'option', 'aria-selected': active ? 'true' : 'false', class: active ? 'active' : null, onclick: () => select(e.EntityID) },
            h('span.li-main', h('strong', e.Name), h('span.muted', `${e.EntityID} · ${e.Type || 'No type'}`)),
            h('span.badge.' + (e.Relationship === 'Supplier' ? 'supplier' : 'customer'), e.Relationship)));
        }
      }

      // ---------- selection ----------
      async function select(id) {
        if (isDirty() && !(await T.confirmDiscard('Discard your unsaved changes to this record?'))) return;
        errors = {};
        if (id === null) {
          draft = { EntityID: null, Name: '', Relationship: show === 'Supplier' ? 'Supplier' : 'Customer', TypeID: '', Status: '', terms: [], currency: data.base };
          // New customers start with the standard payment term, if it exists, and the reporting currency
          for (const t of data.CommercialTerms.rows) {
            if (/^Payment Terms - 30 days$/.test(t.Name)) draft.terms.push(t.TermID);
          }
          const ct = T.currencyTermId(data, draft.currency); if (ct) draft.terms.push(ct);
        } else {
          const e = data.Entities.rows.find(r => r.EntityID === id);
          draft = { EntityID: e.EntityID, Name: e.Name || '', Relationship: e.Relationship, TypeID: e.TypeID || '', Status: e.Status || '', terms: entityTerms(id) };
          draft.currency = currencyOf(draft.terms);
        }
        original = JSON.parse(JSON.stringify(draft));
        layout.classList.add('show-detail');
        renderList(); renderDetail();
      }

      function isDirty() { return !!draft && JSON.stringify(draft) !== JSON.stringify(original); }

      // ---------- detail ----------
      function renderDetail() {
        T.clear(detail);
        if (!draft) { detail.append(h('p.empty', 'Choose a customer or supplier, or add a new one.')); return; }
        const isNew = !draft.EntityID;
        const types = data.EntityTypes.rows.filter(t => t.Relationship === draft.Relationship);

        const nameIn = h('input', { id: 'e_name', value: draft.Name, maxlength: 120, oninput: ev => { draft.Name = ev.target.value; validate(); refresh(); } });
        const relIn = h('select', { id: 'e_rel', disabled: !isNew, onchange: ev => { draft.Relationship = ev.target.value; draft.TypeID = ''; draft.terms = draft.terms.filter(applies); renderDetail(); } },
          ['Customer', 'Supplier'].map(v => h('option', { value: v, selected: draft.Relationship === v }, v)));
        const typeIn = h('select', { id: 'e_type', onchange: ev => { draft.TypeID = ev.target.value; validate(); refresh(); } },
          h('option', { value: '' }, 'Choose…'), types.map(t => h('option', { value: t.TypeID, selected: draft.TypeID === t.TypeID }, t.Type)));
        const statusIn = h('select', { id: 'e_status', onchange: ev => { draft.Status = ev.target.value; refresh(); } },
          h('option', { value: '' }, '—'), data.EntityStatus.rows.map(s => h('option', { value: s.Status, selected: draft.Status === s.Status }, s.Status)));

        const curIn = h('select', { id: 'e_cur', onchange: ev => setCurrency(ev.target.value) },
          [...new Set([draft.currency, ...data.currencies])].map(c => h('option', { value: c, selected: draft.currency === c }, c)));
        const u = isNew ? { orders: 0, sources: 0 } : usage(draft.EntityID);
        // (DOM append would print null as text, so empty slots are filtered out)
        detail.append(...[
          h('div.detail-head',
            h('button.link.only-narrow', { onclick: async () => { if (!isDirty() || await T.confirmDiscard()) { draft = null; layout.classList.remove('show-detail'); renderList(); renderDetail(); } } }, '‹ List'),
            h('h2', isNew ? `New ${draft.Relationship.toLowerCase()}` : draft.Name || draft.EntityID),
            isNew ? null : h('span.muted', draft.EntityID)),
          h('section.card',
            h('div.grid2',
              h('div.field.span2', h('label', { for: 'e_name' }, 'Name *'), nameIn, h('span.field-error', errors.Name || '')),
              h('div.field', h('label', { for: 'e_rel' }, 'Relationship'), relIn,
                isNew ? null : h('span.hint', 'Fixed once created (it sets the ID)')),
              h('div.field', h('label', { for: 'e_type' }, 'Type *'), typeIn, h('span.field-error', errors.TypeID || '')),
              h('div.field', h('label', { for: 'e_status' }, 'Status'), statusIn),
              h('div.field', h('label', { for: 'e_cur' }, 'Currency'), curIn,
                h('span.hint', `The default for this ${draft.Relationship.toLowerCase()}'s ${draft.Relationship === 'Supplier' ? 'element sources and overheads' : 'orders'}: each entry can still choose another`))
            )
          ),
          renderTerms(),
          isNew ? null : h('p.muted.small', usageText(u)),
          h('div.action-bar',
            h('span.status#e_status_msg'),
            h('span.spacer'),
            isNew ? null : h('button.danger', { onclick: remove, disabled: u.orders + u.sources > 0, title: u.orders + u.sources > 0 ? 'In use - remove its orders or element sources first' : null }, 'Delete'),
            h('button', { onclick: () => select(draft.EntityID), disabled: !isDirty() && !isNew, id: 'e_undo' }, isNew ? 'Clear' : 'Undo changes'),
            h('button.primary', { onclick: save, id: 'e_save' }, isNew ? 'Add' : 'Save'))
        ].filter(Boolean));
        refresh();
      }

      const applies = termId => {
        const t = data.termById.get(termId);
        return t && (t.AppliesTo === 'All' || t.AppliesTo === draft.Relationship);
      };

      function renderTerms() {
        const available = data.CommercialTerms.rows.filter(t => applies(t.TermID) && !draft.terms.includes(t.TermID));
        const byType = new Map();
        for (const t of available) { const k = t.TermType || 'Other'; if (!byType.has(k)) byType.set(k, []); byType.get(k).push(t); }
        const picker = h('select', { 'aria-label': 'Term to add' },
          h('option', { value: '' }, available.length ? 'Add a term…' : 'No more terms available'),
          [...byType.entries()].map(([type, ts]) => h('optgroup', { label: type }, ts.map(t => h('option', { value: t.TermID }, t.Name)))));
        picker.addEventListener('change', () => { if (picker.value) addTerm(picker.value); });

        return h('section.card',
          h('h3', 'Contract terms'),
          draft.terms.length ? h('ul.terms', draft.terms.map(id => {
            const t = data.termById.get(id);
            return h('li',
              h('span.term-type', t ? t.TermType : '?'),
              h('span.li-main', h('strong', t ? t.Name : id), h('span.muted', termSummary(id))),
              h('button.icon', { 'aria-label': 'Remove term ' + (t ? t.Name : id), title: 'Remove', onclick: () => { draft.terms = draft.terms.filter(x => x !== id); renderDetail(); } }, '×'));
          })) : h('p.empty.small', 'No terms yet. Payment days then fall back to the debtor/creditor delay only.'),
          h('div.add-term', picker),
          h('p.hint', 'To create a new term or change its values, use Commercial terms.')
        );
      }

      /** a new default currency: its term replaces the old one (made on save if there isn't one yet) */
      function setCurrency(cur) {
        draft.currency = cur;
        draft.terms = draft.terms.filter(x => !isCurrencyTerm(x));
        const ct = T.currencyTermId(data, cur); if (ct) draft.terms.push(ct);
        renderDetail();
      }

      function addTerm(id) {
        const t = data.termById.get(id);
        let note = '';
        if (T.SINGLE_TERM_TYPES.includes(t.TermType)) {
          const clash = draft.terms.find(x => (data.termById.get(x) || {}).TermType === t.TermType);
          if (clash) { draft.terms = draft.terms.filter(x => x !== clash); note = `Replaced ${data.termById.get(clash).Name} - only one ${t.TermType.toLowerCase()} term applies.`; }
        }
        draft.terms.push(id);
        if (isCurrencyTerm(id)) draft.currency = T.currencyOfTerm(data, id);
        renderDetail();
        if (note) T.toast(note, 'info');
      }

      function usageText(u) {
        const parts = [];
        if (u.orders) parts.push(`${u.orders} order${u.orders > 1 ? 's' : ''}`);
        if (u.sources) parts.push(`${u.sources} element source${u.sources > 1 ? 's' : ''}`);
        return parts.length ? `Used by ${parts.join(' and ')}.` : 'Not used by any orders or element sources yet.';
      }

      // ---------- validation, save, delete ----------
      function validate() {
        errors = {};
        const name = draft.Name.trim();
        if (!name) errors.Name = 'Enter a name';
        else if (data.Entities.rows.some(e => e.EntityID !== draft.EntityID && String(e.Name).trim().toLowerCase() === name.toLowerCase())) errors.Name = 'That name is already used';
        if (!draft.TypeID) errors.TypeID = 'Choose a type';
        return Object.keys(errors).length === 0;
      }
      function refresh() {
        const msg = detail.querySelector('#e_status_msg');
        const saveBtn = detail.querySelector('#e_save'); const undo = detail.querySelector('#e_undo');
        for (const [k, sel] of [['Name', '#e_name'], ['TypeID', '#e_type']]) {
          const el = detail.querySelector(sel); if (!el) continue;
          el.classList.toggle('invalid', !!errors[k]);
          el.parentElement.querySelector('.field-error').textContent = errors[k] || '';
        }
        if (saveBtn) saveBtn.disabled = !isDirty() && !!draft.EntityID;
        if (undo && draft.EntityID) undo.disabled = !isDirty();
        if (msg) msg.textContent = isDirty() ? 'Unsaved changes' : '';
      }

      async function save() {
        if (!validate()) { refresh(); return; }
        const btn = detail.querySelector('#e_save'); btn.disabled = true;
        const msg = detail.querySelector('#e_status_msg'); msg.textContent = 'Saving…';
        try {
          const isNew = !draft.EntityID;
          const fields = { Name: draft.Name.trim(), TypeID: draft.TypeID, Status: draft.Status || null };
          if (isNew) {
            const fmt = draft.Relationship === 'Supplier' ? T.IDS.supplier : T.IDS.customer;
            draft.EntityID = T.nextId(data.Entities.rows.map(e => e.EntityID), fmt.prefix, fmt.width);
            await store.addRows('Entities', [Object.assign({ EntityID: draft.EntityID, Relationship: draft.Relationship }, fields)]);
          } else {
            const changed = Object.fromEntries(Object.entries(fields).filter(([k, v]) => String(v ?? '') !== String(original[k] ?? '')));
            if (Object.keys(changed).length) await store.updateRows('Entities', 'EntityID', [{ key: draft.EntityID, values: changed }]);
          }
          // the default currency is always held as the contract's Currency term (made if it's a new currency)
          const curTerm = await T.ensureCurrencyTerm(store, data, draft.currency);
          draft.terms = draft.terms.filter(x => !isCurrencyTerm(x)).concat(curTerm);
          // Contract: add new links, remove dropped ones
          const before = isNew ? [] : original.terms;
          const added = draft.terms.filter(t => !before.includes(t));
          const removed = before.filter(t => !draft.terms.includes(t));
          if (removed.length) {
            const ids = (data.linksByEntity.get(draft.EntityID) || []).filter(l => removed.includes(l.TermID)).map(l => l.ContractTermID);
            await store.deleteRows('EntityContracts', 'ContractTermID', ids);
          }
          if (added.length) {
            const existing = data.EntityContracts.rows.map(r => r.ContractTermID);
            const recs = added.map(termId => {
              const id = T.nextId(existing, T.IDS.contractTerm.prefix, T.IDS.contractTerm.width);
              existing.push(id);
              return { ContractTermID: id, EntityID: draft.EntityID, TermID: termId };
            });
            await store.addRows('EntityContracts', recs);
          }
          const savedId = draft.EntityID;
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
        if (!(await T.confirm(`Delete ${draft.Name} and its contract terms? This can't be undone here (use Excel's Undo straight away if needed).`, { title: 'Delete', ok: 'Delete', danger: true }))) return;
        try {
          const ids = (data.linksByEntity.get(draft.EntityID) || []).map(l => l.ContractTermID);
          await store.deleteRows('EntityContracts', 'ContractTermID', ids);
          await store.deleteRows('Entities', 'EntityID', [draft.EntityID]);
          T.toast(`Deleted ${draft.Name}`);
          await load();
          draft = null; original = null; layout.classList.remove('show-detail');
          renderList(); renderDetail();
        } catch (e) {
          T.toast('Couldn’t delete: ' + (e.message || e), 'bad');
        }
      }

      await load();
      renderList(); renderDetail();
      return { isDirty };
    }
  };
})(window.T);

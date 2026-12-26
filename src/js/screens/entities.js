/* Antic add-in: Customers and suppliers screen.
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
        await T.ensureTermTables(store);   // contract Start/End columns
        await T.ensureVat(store);          // VAT status and rate
        data = await store.loadTables(TABLES);
        try { data.DefaultTerms = (await store.loadTables(['DefaultTerms'])).DefaultTerms; } catch (e) { data.DefaultTerms = null; }
        data.base = (await store.readValues(['ReportingCurrency'])).ReportingCurrency || 'GBP';
        data.vatValues = await T.readVat(store);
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
      /** the entity's contract: [{ cid, termId, start, end }] (dates as yyyy-mm-dd, '' = open) */
      const entityTerms = id => (data.linksByEntity.get(id) || []).map(l => ({ cid: l.ContractTermID, termId: l.TermID, start: T.serialToIso(l.Start) || '', end: T.serialToIso(l.End) || '' }));
      const link = termId => ({ cid: null, termId, start: '', end: '' });
      const isCurrencyTerm = id => T.currencyOfTerm(data, id) !== null;
      /** the entity's default currency: its Currency term, else the reporting currency */
      const currencyOf = terms => { const l = terms.find(x => isCurrencyTerm(x.termId)); return l ? T.currencyOfTerm(data, l.termId) : data.base; };
      const kindOf = termId => (data.termById.get(termId) || {}).TermType || '';
      /** single-kind terms whose dates overlap: [[a, b]] */
      function overlaps(terms) {
        const out = [];
        const lo = x => x.start || '0000', hi = x => x.end || '9999';
        terms.forEach((a, i) => terms.slice(i + 1).forEach(b => {
          if (kindOf(a.termId) === kindOf(b.termId) && T.SINGLE_TERM_TYPES.includes(kindOf(a.termId)) && lo(a) <= hi(b) && lo(b) <= hi(a)) out.push([a, b]);
        }));
        return out;
      }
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
          h('div.toolbar', search, h('button.primary.small', { onclick: () => select(null) }, '+ New'), T.outputButton(() => printDoc(), { icon: true, title: 'Print, save as PDF or make a PowerPoint of this list' })),
          filters, count, list),
        detail);
      root.replaceChildren(layout);
      search.addEventListener('input', () => { query = search.value.trim().toLowerCase(); renderList(); });

      const listRows = () => data.Entities.rows.filter(e =>
        (show === 'All' || e.Relationship === show) &&
        (!query || String(e.Name).toLowerCase().includes(query) || String(e.EntityID).toLowerCase().includes(query)));
      /** print: the listed customers and suppliers with their contract terms */
      function printDoc() {
        const rows = listRows().slice().sort((a, b) => String(a.Relationship).localeCompare(String(b.Relationship)) || String(a.Name).localeCompare(String(b.Name)));
        const terms = e => entityTerms(e.EntityID).filter(l => !isCurrencyTerm(l.termId)).map(l => (data.termById.get(l.termId) || {}).Name || l.termId).join('; ');
        return {
          title: show === 'All' ? 'Customers and suppliers' : show + 's',
          subtitle: query ? `Matching "${query}"` : '',
          meta: [`${rows.length} record${rows.length === 1 ? '' : 's'}`],
          blocks: [T.listBlock(rows, [['ID', e => e.EntityID], ['Name', e => e.Name], ['Relationship', e => e.Relationship], ['Type', e => e.Type || ''],
            ['Status', e => e.Status || ''], ['Currency', e => currencyOf(entityTerms(e.EntityID))],
            ['VAT', e => { const r = T.num(e.VATRate); return T.vatStatus(e.VATRegistered) + (r === null ? '' : ' ' + T.formatPct(r, 1)); }], ['Contract terms', terms]])]
        };
      }

      function renderList() {
        for (const b of filters.children) b.classList.toggle('on', b.dataset.v === show);
        const rows = listRows();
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
          draft = { EntityID: null, Name: '', Relationship: show === 'Supplier' ? 'Supplier' : 'Customer', TypeID: '', Status: '', VATRegistered: 'Yes', VATRate: '', terms: [], currency: data.base };
          // New customers start with the standard payment term, if it exists, and the reporting currency
          for (const t of data.CommercialTerms.rows) {
            if (/^Payment Terms - 30 days$/.test(t.Name)) draft.terms.push(link(t.TermID));
          }
          const ct = T.currencyTermId(data, draft.currency); if (ct) draft.terms.push(link(ct));
        } else {
          const e = data.Entities.rows.find(r => r.EntityID === id);
          draft = { EntityID: e.EntityID, Name: e.Name || '', Relationship: e.Relationship, TypeID: e.TypeID || '', Status: e.Status || '',
            VATRegistered: T.vatStatus(e.VATRegistered), VATRate: T.num(e.VATRate) === null ? '' : String(+(T.num(e.VATRate) * 100).toFixed(4)), terms: entityTerms(id) };
          draft.currency = currencyOf(draft.terms);
        }
        original = JSON.parse(JSON.stringify(draft));
        layout.classList.add('show-detail');
        renderList(); renderDetail();
      }

      /** the typed VAT rate as stored: blank = the business's default (null) */
      const vatRateOf = d => { const x = T.num(d.VATRate); return x === null ? null : +(x / 100).toFixed(6); };
      /** what the VAT choices mean, in a sentence (as of today) */
      function vatNote() {
        const v = T.vatRules(data.vatValues, [{ EntityID: 'x', VATRegistered: draft.VATRegistered, VATRate: vatRateOf(draft) }]);
        const today = T.dateToSerial(new Date()), us = v.us(today), st = draft.VATRegistered, pct = r => T.formatPct(r, 1);
        if (draft.Relationship === 'Supplier') {
          if (st === 'No') return 'Charges you no VAT.';
          if (st === 'Overseas') return us ? 'Charges no UK VAT. Import VAT is declared and reclaimed on the same return, so it isn’t shown.'
            : `Charges no UK VAT, but on goods you pay ${pct(v.importVat('x', today))} import VAT, which you can’t reclaim, so it’s part of the cost.`;
          const r = v.bought('x', today).charged;
          return r ? `Charges you ${pct(r)} VAT, which ${us ? 'you reclaim' : 'you can’t reclaim, so it’s part of the cost'}.` : 'Charges you no VAT (0%).';
        }
        const r = v.sale('x', today);
        const sale = !us ? 'Your business isn’t VAT registered, so there’s no VAT on their invoices.'
          : r ? `You charge them ${pct(r)} VAT${st === 'No' ? ' even though they aren’t registered: your registration decides' : ''}.` : st === 'Overseas' ? 'Treated as an export: no VAT on their invoices.' : 'No VAT on their invoices (0%).';
        const f = v.bought('x', today).charged;
        return `${sale} Any fees or marketing contributions they charge you ${f ? `carry ${pct(f)} VAT` : 'carry no VAT'}.`;
      }

      function isDirty() { return !!draft && JSON.stringify(draft) !== JSON.stringify(original); }

      // ---------- detail ----------
      function renderDetail() {
        T.clear(detail);
        if (!draft) { detail.append(h('p.empty', 'Choose a customer or supplier, or add a new one.')); return; }
        const isNew = !draft.EntityID;
        const types = data.EntityTypes.rows.filter(t => t.Relationship === draft.Relationship);

        const nameIn = h('input', { id: 'e_name', value: draft.Name, maxlength: 120, oninput: ev => { draft.Name = ev.target.value; validate(); refresh(); } });
        const relIn = h('select', { id: 'e_rel', disabled: !isNew, onchange: ev => { draft.Relationship = ev.target.value; draft.TypeID = ''; draft.terms = draft.terms.filter(l => applies(l.termId)); renderDetail(); } },
          ['Customer', 'Supplier'].map(v => h('option', { value: v, selected: draft.Relationship === v }, v)));
        const typeIn = h('select', { id: 'e_type', onchange: ev => { draft.TypeID = ev.target.value; validate(); refresh(); } },
          h('option', { value: '' }, 'Choose…'), types.map(t => h('option', { value: t.TypeID, selected: draft.TypeID === t.TypeID }, t.Type)));
        const statusIn = h('select', { id: 'e_status', onchange: ev => { draft.Status = ev.target.value; refresh(); } },
          h('option', { value: '' }, '—'), data.EntityStatus.rows.map(s => h('option', { value: s.Status, selected: draft.Status === s.Status }, s.Status)));

        const curIn = h('select', { id: 'e_cur', onchange: ev => setCurrency(ev.target.value) },
          [...new Set([draft.currency, ...data.currencies])].map(c => h('option', { value: c, selected: draft.currency === c }, c)));
        const vatIn = h('select', { id: 'e_vat', onchange: ev => { draft.VATRegistered = ev.target.value; vatHint.textContent = vatNote(); refresh(); } },
          T.VAT_STATUSES.map(([v, l]) => h('option', { value: v, selected: draft.VATRegistered === v }, l)));
        const vatRateIn = h('input', { id: 'e_vatrate', inputmode: 'decimal', value: draft.VATRate, placeholder: String(+((T.num(data.vatValues.VatRate) || 0) * 100).toFixed(2)),
          oninput: ev => { draft.VATRate = ev.target.value; validate(); if (!errors.VATRate) vatHint.textContent = vatNote(); refresh(); } });
        const vatHint = h('p.hint.span2', vatNote());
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
                h('span.hint', `The default for this ${draft.Relationship.toLowerCase()}'s ${draft.Relationship === 'Supplier' ? 'element sources and overheads' : 'orders'}: each entry can still choose another`)),
              h('div.field', h('label', { for: 'e_vat' }, 'VAT registered'), vatIn),
              h('div.field', h('label', { for: 'e_vatrate' }, 'VAT rate'), h('div.input-wrap', vatRateIn, h('span.affix', '%')), h('span.field-error', errors.VATRate || ''),
                h('span.hint', 'Blank uses the business’s default')),
              vatHint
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
        const available = data.CommercialTerms.rows.filter(t => applies(t.TermID) && !isCurrencyTerm(t.TermID));
        const byType = new Map();
        for (const t of available) { const k = t.TermType || 'Other'; if (!byType.has(k)) byType.set(k, []); byType.get(k).push(t); }
        const picker = h('select', { 'aria-label': 'Term to add' },
          h('option', { value: '' }, available.length ? 'Add a term…' : 'No terms available'),
          [...byType.entries()].map(([type, ts]) => h('optgroup', { label: type }, ts.map(t => h('option', { value: t.TermID }, t.Name)))));
        picker.addEventListener('change', () => { if (picker.value) addTerm(picker.value); });
        const clash = overlaps(draft.terms);
        const shown = draft.terms.filter(l => !isCurrencyTerm(l.termId))
          .sort((a, b) => kindOf(a.termId).localeCompare(kindOf(b.termId)) || (a.start || '').localeCompare(b.start || ''));

        return h('section.card',
          h('h3', 'Contract terms'),
          shown.length ? h('ul.terms', shown.map(l => {
            const t = data.termById.get(l.termId);
            const bad = clash.some(p => p.includes(l));
            const dateIn = (key, label) => h('input', { type: 'date', value: l[key], 'aria-label': `${label} for ${t ? t.Name : l.termId}`, class: bad ? 'invalid' : null,
              onchange: ev => { l[key] = ev.target.value; renderDetail(); } });
            return h('li',
              h('span.term-type', t ? t.TermType || ((data.TermTypes ? data.TermTypes.rows : []).find(x => x.TermTypeID === t.TermTypeID) || {}).TermType || '?' : '?'),
              h('span.li-main', h('strong', t ? t.Name : l.termId), h('span.muted', termSummary(l.termId)),
                h('span.term-dates', h('label', 'From ', dateIn('start', 'From')), h('label', 'to ', dateIn('end', 'To')))),
              h('button.icon', { 'aria-label': 'Remove term ' + (t ? t.Name : l.termId), title: 'Remove', onclick: () => { draft.terms = draft.terms.filter(x => x !== l); renderDetail(); } }, '×'));
          })) : h('p.empty.small', 'No terms of their own: the defaults below apply.'),
          clash.length ? h('p.field-error', `Two ${kindOf(clash[0][0].termId).toLowerCase()} terms cover the same dates. Give one an end date and the other a start date, or remove one.`) : null,
          h('div.add-term', picker),
          defaultsNote(),
          h('p.hint', 'Leave the dates blank for a term that always applies. For a new contract from a date, add the new term with a From date and give the old one a To date: orders before the change keep the old term. To create a term or change its values, use Commercial terms.')
        );
      }

      /** the kinds the contract leaves out, and the default that fills each in */
      function defaultsNote() {
        if (!data.DefaultTerms) return null;
        const own = new Set(draft.terms.map(l => kindOf(l.termId)));
        const r = T.termResolver({ CommercialTerms: data.CommercialTerms, TermParameters: data.TermParameters, TermTypes: data.TermTypes, DefaultTerms: data.DefaultTerms,
          EntityContracts: { rows: [] }, Entities: { rows: [{ EntityID: '_', TypeID: draft.TypeID, Relationship: draft.Relationship }] } });
        const today = T.dateToSerial(new Date());
        const parts = T.DEFAULTABLE_KINDS.filter(k => !own.has(k)).map(k => {
          // fees: every default fee applies (several can run at once)
          if (k === 'Fee') { const fs = r.fees('_', today); return fs.length ? `Fee: ${fs.map(f => f.term.Name).join(', ')} (${T.termSourceText(fs[0].source)})` : null; }
          const f = r.find('_', k, today); return f ? `${k}: ${f.term.Name} (${T.termSourceText(f.source)})` : null; }).filter(Boolean);
        return parts.length ? h('p.small.muted', 'From the defaults: ' + parts.join(' · ')) : null;
      }

      /** a new default currency: its term replaces the old one (made on save if there isn't one yet) */
      function setCurrency(cur) {
        draft.currency = cur;
        const keep = draft.terms.find(l => isCurrencyTerm(l.termId) && T.currencyOfTerm(data, l.termId) === cur);
        draft.terms = draft.terms.filter(l => !isCurrencyTerm(l.termId));
        if (keep) draft.terms.push(keep);
        else { const ct = T.currencyTermId(data, cur); if (ct) draft.terms.push(link(ct)); }
        renderDetail();
      }

      /** adds a term. A second term of a one-at-a-time kind either replaces the first, or follows on from a date. */
      async function addTerm(id) {
        const t = data.termById.get(id);
        const same = draft.terms.filter(l => kindOf(l.termId) === t.TermType);
        const open = same.filter(l => !l.end);
        if (T.SINGLE_TERM_TYPES.includes(t.TermType) && open.length === 1) {
          const old = open[0];
          const replace = await T.confirm(`${data.termById.get(old.termId).Name} already applies. Replace it for every order, or keep it for orders before a date?`,
            { title: `New ${t.TermType.toLowerCase()} term`, ok: 'Replace it', cancel: 'Keep both' });
          if (replace) draft.terms = draft.terms.filter(l => l !== old);
          else {
            // the new one starts on the 1st of next month; the old one ends the day before
            const d = new Date(); const from = new Date(Date.UTC(d.getFullYear(), d.getMonth() + 1, 1));
            const nl = link(id); nl.start = from.toISOString().slice(0, 10);
            old.end = new Date(from.getTime() - 86400000).toISOString().slice(0, 10);
            draft.terms.push(nl); renderDetail();
            T.toast('Set the dates when the change happens: the new term starts on its From date', 'info');
            return;
          }
        }
        draft.terms.push(link(id));
        renderDetail();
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
        if (String(draft.VATRate).trim() !== '') { const x = T.num(draft.VATRate); if (x === null) errors.VATRate = 'Enter a number'; else if (x < 0 || x > 100) errors.VATRate = 'Between 0 and 100'; }
        if (overlaps(draft.terms).length) errors.terms = 'Two terms of the same kind cover the same dates';
        if (draft.terms.some(l => l.start && l.end && l.end < l.start)) errors.terms = 'A term ends before it starts';
        return Object.keys(errors).length === 0;
      }
      function refresh() {
        const msg = detail.querySelector('#e_status_msg');
        const saveBtn = detail.querySelector('#e_save'); const undo = detail.querySelector('#e_undo');
        for (const [k, sel] of [['Name', '#e_name'], ['TypeID', '#e_type'], ['VATRate', '#e_vatrate']]) {
          const el = detail.querySelector(sel); if (!el) continue;
          el.classList.toggle('invalid', !!errors[k]);
          el.closest('.field').querySelector('.field-error').textContent = errors[k] || '';
        }
        if (saveBtn) saveBtn.disabled = !isDirty() && !!draft.EntityID;
        if (undo && draft.EntityID) undo.disabled = !isDirty();
        if (msg) msg.textContent = isDirty() ? 'Unsaved changes' : '';
      }

      async function save() {
        if (!validate()) { refresh(); if (errors.terms) T.toast(errors.terms, 'bad'); return; }
        const btn = detail.querySelector('#e_save'); btn.disabled = true;
        const msg = detail.querySelector('#e_status_msg'); msg.textContent = 'Saving…';
        try {
          const isNew = !draft.EntityID;
          const stored = d => ({ Name: String(d.Name).trim(), TypeID: d.TypeID, Status: d.Status || null, VATRegistered: d.VATRegistered, VATRate: vatRateOf(d) });
          const fields = stored(draft), was = stored(original);
          if (isNew) {
            const fmt = draft.Relationship === 'Supplier' ? T.IDS.supplier : T.IDS.customer;
            draft.EntityID = T.nextId(data.Entities.rows.map(e => e.EntityID), fmt.prefix, fmt.width);
            await store.addRows('Entities', [Object.assign({ EntityID: draft.EntityID, Relationship: draft.Relationship }, fields)]);
          } else {
            const changed = Object.fromEntries(Object.entries(fields).filter(([k, v]) => String(v ?? '') !== String(was[k] ?? '') || (k === 'Name' && v !== original.Name)));
            if (Object.keys(changed).length) await store.updateRows('Entities', 'EntityID', [{ key: draft.EntityID, values: changed }]);
          }
          // the default currency is always held as the contract's Currency term (made if it's a new currency)
          const curTerm = await T.ensureCurrencyTerm(store, data, draft.currency);
          const curLink = draft.terms.find(l => l.termId === curTerm) || link(curTerm);
          draft.terms = draft.terms.filter(l => !isCurrencyTerm(l.termId)).concat(curLink);
          // Contract: remove dropped links, update changed dates, add new links
          const before = isNew ? [] : original.terms;
          const keep = new Set(draft.terms.map(l => l.cid).filter(Boolean));
          const removed = before.filter(l => l.cid && !keep.has(l.cid)).map(l => l.cid);
          if (removed.length) await store.deleteRows('EntityContracts', 'ContractTermID', removed);
          const serial = iso => (iso ? T.isoToSerial(iso) : null);
          const updates = draft.terms.filter(l => l.cid).map(l => {
            const o = before.find(x => x.cid === l.cid) || {};
            return (o.start !== l.start || o.end !== l.end) ? { key: l.cid, values: { Start: serial(l.start), End: serial(l.end) } } : null;
          }).filter(Boolean);
          if (updates.length) await store.updateRows('EntityContracts', 'ContractTermID', updates);
          const added = draft.terms.filter(l => !l.cid);
          if (added.length) {
            const existing = data.EntityContracts.rows.map(r => r.ContractTermID);
            const recs = added.map(l => {
              const id = T.nextId(existing, T.IDS.contractTerm.prefix, T.IDS.contractTerm.width);
              existing.push(id);
              const rec = { ContractTermID: id, EntityID: draft.EntityID, TermID: l.termId };
              if (l.start || l.end) Object.assign(rec, { Start: serial(l.start), End: serial(l.end) });
              return rec;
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

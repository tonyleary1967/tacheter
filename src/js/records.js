/* Antic add-in: a list-and-form screen for one table, driven by a description of its fields.
 * Used by the overheads, accounts, payroll and funding screens.
 *
 *   T.recordView(cfg) -> { mount(root, store) -> { isDirty } }
 *   T.tabbedScreen([{ id, label, view }]) -> screen with a segmented switch between views
 *
 * cfg:
 *   table, key, idFmt {prefix,width}, noun ('overhead'), tables [names to load], values [names/refs to read]
 *   prepare(data)                         derived lookups after loading
 *   filters [{ id, kind:'segmented'|'select', all:'All…', options(data)->[[v,label]], test(rec,v,data) }]
 *   searchText(rec,data), sort(a,b,data)
 *   item(rec,data) -> { title, sub, badge, badgeClass }
 *   countNote(rows,data) -> extra text for the count line
 *   fields [{ k, label, kind, required, options(data,draft)->[[v,label]], hint, span, show(draft), rerender, min, int, affix, readonly(draft,data) }]
 *      kind: text | textarea | select | date | money | pct | number | datalist
 *   defaults(data, filterValues) -> new record values (stored form)
 *   validate(draft, data, errors)         extra checks; draft holds input text, use cfg helpers num()/date()
 *   summary(draft, data) -> node          live card under the form
 *   blockDelete(rec, data) -> text|null   why it can't be deleted
 *   usageNote(rec, data) -> text|null
 *   actions(rec, data, { store, reload }) -> extra buttons for a saved record
 *   afterSave(id, store)                  runs after a save, before the list reloads
 *   heading(draft) -> text
 *   ensure(store)                         runs once before the first load (e.g. create the tables)
 *   finalize(values, draft, data)         changes the stored values just before saving
 *   addRecord(values, draft, data, store) -> id   saves a new record its own way (e.g. several rows)
 * A field with virtual: true is only on the form: it isn't stored.
 * A select with more than 8 options (and no groups) is drawn in the panel (T.pickList): Excel's own long drop-downs
 * can open and shut at once in the narrow panel.
 */
window.T = window.T || {};

(function (T) {
  'use strict';
  const { h } = T;
  const MAX_LIST = 300;

  // ---------- stored value <-> input text ----------
  function toInput(f, v) {
    if (v === null || v === undefined) return '';
    switch (f.kind) {
      case 'date': return T.serialToIso(v);
      case 'pct': return String(+(Number(v) * 100).toFixed(6));
      case 'money': case 'number': return String(v);
      default: return String(v);
    }
  }
  function fromInput(f, s) {
    const t = String(s ?? '').trim();
    if (t === '') return null;
    switch (f.kind) {
      case 'date': return T.isoToSerial(t);
      case 'pct': { const n = T.num(t); return n === null ? null : +(n / 100).toFixed(8); }
      case 'money': case 'number': return T.num(t);
      default: return t;
    }
  }
  T.recordValue = fromInput;

  T.recordView = function (cfg) {
    return {
      async mount(root, store) {
        let data, draft = null, original = null, errors = {};
        let query = '';
        const filterValues = {};
        const fieldByKey = Object.fromEntries(cfg.fields.map(f => [f.k, f]));
        const visible = f => !f.show || f.show(draft, data);
        const val = k => fromInput(fieldByKey[k], draft[k]);   // stored form of a draft field

        let columnsChecked = false;
        let ensured = false;
        async function load() {
          if (cfg.ensure && !ensured) { ensured = true; await cfg.ensure(store); }
          // input columns added since the workbook was made (e.g. Currency)
          if (cfg.ensureColumns && !columnsChecked) { columnsChecked = true; try { await store.ensureColumns(cfg.table, cfg.ensureColumns); } catch (e) { console.warn(`${cfg.table}: columns not added`, e); } }
          data = await store.loadTables(cfg.tables);
          data.rows = data[cfg.table].rows;
          data.values = cfg.values && cfg.values.length ? await store.readValues(cfg.values) : {};
          data.base = (await store.readValues(['ReportingCurrency'])).ReportingCurrency || 'GBP';   // money without a currency of its own
          data.currencies = [...new Set([data.base, ...((data.Fx && data.Fx.rows) || []).map(r => r.Currency).filter(Boolean)])];
          if (cfg.loadMore) await cfg.loadMore(store, data);
          if (cfg.prepare) cfg.prepare(data);
        }

        // ---------- master ----------
        const search = h('input.search', { type: 'search', placeholder: cfg.searchPlaceholder || 'Search', 'aria-label': 'Search' });
        const count = h('p.count');
        const list = h('ul.list', { role: 'listbox', 'aria-label': cfg.listLabel || cfg.table });
        const filterBar = h('div.filters');
        const detail = h('div.detail');
        const layout = h('div.master-detail',
          h('div.master', h('div.toolbar', search, h('button.primary.small', { onclick: () => select(null) }, '+ New')), filterBar, count, list),
          detail);
        root.replaceChildren(layout);
        search.addEventListener('input', () => { query = search.value.trim().toLowerCase(); renderList(); });

        function renderFilters() {
          T.clear(filterBar);
          for (const fl of cfg.filters || []) {
            const opts = fl.options(data);
            if (!(fl.id in filterValues)) filterValues[fl.id] = '';
            if (fl.kind === 'segmented') {
              filterBar.append(h('div.segmented', [['', fl.all || 'All'], ...opts].map(([v, label]) =>
                h('button', { class: filterValues[fl.id] === v ? 'on' : null, onclick: () => { filterValues[fl.id] = v; renderFilters(); renderList(); } }, label))));
            } else {
              filterBar.append(h('select', { 'aria-label': fl.all || fl.id, onchange: ev => { filterValues[fl.id] = ev.target.value; renderList(); } },
                h('option', { value: '' }, fl.all || 'All'), opts.map(([v, label]) => h('option', { value: v, selected: filterValues[fl.id] === v }, label))));
            }
          }
        }

        function filtered() {
          let rows = data.rows.filter(r => (cfg.filters || []).every(fl => !filterValues[fl.id] || fl.test(r, filterValues[fl.id], data)));
          if (query) rows = rows.filter(r => (cfg.searchText ? cfg.searchText(r, data) : String(r[cfg.key])).toLowerCase().includes(query));
          if (cfg.sort) rows = rows.slice().sort((a, b) => cfg.sort(a, b, data));
          return rows;
        }

        function renderList() {
          const rows = filtered();
          const note = cfg.countNote ? cfg.countNote(rows, data) : '';
          count.textContent = (rows.length > MAX_LIST ? `Showing ${MAX_LIST} of ${rows.length} - refine the search` : `${rows.length} found`) + (note ? ' · ' + note : '');
          T.clear(list);
          for (const r of rows.slice(0, MAX_LIST)) {
            const it = cfg.item(r, data);
            const active = draft && draft[cfg.key] === r[cfg.key];
            list.append(h('li', { role: 'option', 'aria-selected': active ? 'true' : 'false', class: active ? 'active' : null, onclick: () => select(r[cfg.key]) },
              h('span.li-main', h('strong', it.title || '(no description)'), h('span.muted', it.sub || '')),
              it.badge ? h('span.badge.' + (it.badgeClass || 'type'), it.badge) : null));
          }
        }

        // ---------- selection ----------
        function blankDraft(stored) {
          const d = { [cfg.key]: stored[cfg.key] || null };
          for (const f of cfg.fields) d[f.k] = toInput(f, stored[f.k]);
          return d;
        }
        async function select(id, copyFrom) {
          if (isDirty() && !(await T.confirmDiscard(`Discard your unsaved changes to this ${cfg.noun}?`))) return;
          errors = {};
          if (copyFrom) {
            draft = Object.assign({}, copyFrom, { [cfg.key]: null });
          } else if (id === null) {
            draft = blankDraft(cfg.defaults ? cfg.defaults(data, filterValues) : {});
          } else {
            draft = blankDraft(data.rows.find(r => r[cfg.key] === id));
          }
          original = copyFrom ? null : JSON.parse(JSON.stringify(draft));
          layout.classList.add('show-detail');
          renderList(); renderDetail();
        }
        function isDirty() { return !!draft && (original === null || JSON.stringify(draft) !== JSON.stringify(original)); }

        // ---------- form ----------
        function control(f) {
          const id = 'r_' + f.k;
          const ro = f.readonly && f.readonly(draft, data);
          const common = { id, 'data-k': f.k, disabled: ro || null };
          if (f.kind === 'select') {
            const opts = f.options(data, draft);
            const hasBlank = !f.required || draft[f.k] === '';
            if (!ro && opts.length > 8 && !opts.some(o => o[2])) {
              const all = [...(hasBlank ? [['', f.required ? 'Choose…' : (f.blank || '—')]] : []), ...opts.map(o => [String(o[0]), o[1]])];
              const box = T.pickList(all, draft[f.k], v => { draft[f.k] = v; if (f.onChange) f.onChange(draft, data); f.rerender ? (validate(), renderDetail()) : changed(); }, { label: f.label });
              box.id = id; box.dataset.k = f.k;
              return box;
            }
            return h('select', Object.assign(common, { onchange: ev => { draft[f.k] = ev.target.value; if (f.onChange) f.onChange(draft, data); f.rerender ? (validate(), renderDetail()) : changed(); } }),
              hasBlank ? h('option', { value: '' }, f.required ? 'Choose…' : (f.blank || '—')) : null,
              groupOptions(opts, draft[f.k]));
          }
          if (f.kind === 'textarea') {
            return h('textarea', Object.assign(common, { rows: 2, oninput: ev => { draft[f.k] = ev.target.value; changed(); } }), draft[f.k]);
          }
          const attrs = Object.assign(common, { value: draft[f.k], oninput: ev => { draft[f.k] = ev.target.value; changed(); } });
          if (f.kind === 'date') { attrs.type = 'date'; attrs.onchange = attrs.oninput; }
          else if (['money', 'pct', 'number'].includes(f.kind)) attrs.inputmode = 'decimal';
          if (f.kind === 'datalist') { attrs.list = id + '_list'; return [h('input', attrs), h('datalist', { id: id + '_list' }, f.options(data, draft).map(([v]) => h('option', { value: v })))]; }
          return h('input', attrs);
        }
        function groupOptions(opts, current) {
          // options can be [v,label] or [v,label,group]
          const out = []; const groups = new Map();
          for (const o of opts) {
            const opt = h('option', { value: o[0], selected: String(current) === String(o[0]) }, o[1]);
            if (o[2]) { if (!groups.has(o[2])) { const g = h('optgroup', { label: o[2] }); groups.set(o[2], g); out.push(g); } groups.get(o[2]).append(opt); }
            else out.push(opt);
          }
          return out;
        }
        function fieldEl(f) {
          // money shows its record's currency (f.currencyKey, e.g. 'Currency'), else the reporting currency
          const isMoney = f.kind === 'money' && !f.affix;
          const affix = f.affix || (isMoney ? T.curSymbol(f.currencyKey ? draft[f.currencyKey] || data.base : data.base).trim() : { pct: '%' }[f.kind]);
          const ctl = control(f);
          return h('div.field' + (f.span ? '.span2' : ''),
            h('label', { for: 'r_' + f.k }, f.label + (f.required ? ' *' : '')),
            affix ? h('div.input-wrap' + (isMoney ? '.prefix' : ''), isMoney ? h('span.affix', affix) : null, ctl, isMoney ? null : h('span.affix', affix)) : ctl,
            f.hint ? h('span.hint', typeof f.hint === 'function' ? f.hint(draft, data) : f.hint) : null,
            h('span.field-error', { 'data-e': f.k }));
        }

        function renderDetail() {
          T.clear(detail);
          if (!draft) { detail.append(h('p.empty', cfg.emptyText || `Choose a ${cfg.noun}, or add a new one.`)); return; }
          const isNew = !draft[cfg.key];
          const rec = isNew ? null : data.rows.find(r => r[cfg.key] === draft[cfg.key]);
          const block = rec && cfg.blockDelete ? cfg.blockDelete(rec, data) : null;
          const sections = cfg.sections || [{ title: null, keys: cfg.fields.map(f => f.k) }];
          detail.append(...[
            h('div.detail-head',
              h('button.link.only-narrow', { onclick: async () => { if (!isDirty() || await T.confirmDiscard()) { draft = null; layout.classList.remove('show-detail'); renderList(); renderDetail(); } } }, '‹ List'),
              h('h2', cfg.heading ? cfg.heading(draft, data, isNew) : (isNew ? `New ${cfg.noun}` : draft[cfg.key])),
              isNew ? null : h('span.muted', draft[cfg.key])),
            ...sections.map(s => {
              const fs = s.keys.map(k => fieldByKey[k]).filter(visible);
              return fs.length ? h('section.card', s.title ? h('h3', s.title) : null, h('div.grid2', fs.map(fieldEl))) : null;
            }),
            cfg.summary ? h('div#r_summary') : null,
            rec && cfg.usageNote ? h('p.muted.small', cfg.usageNote(rec, data)) : null,
            h('div.action-bar',
              h('span.status#r_status_msg'),
              h('span.spacer'),
              ...(!isNew && cfg.actions ? cfg.actions(rec, data, { store, reload: async () => { await load(); draft = null; original = null; renderFilters(); select(rec[cfg.key]); } }) : []),
              isNew ? null : h('button.danger', { onclick: remove, disabled: !!block, title: block || null }, 'Delete'),
              isNew || cfg.duplicate === false ? null : h('button', { onclick: duplicate, title: `Copy this ${cfg.noun} into a new one` }, 'Duplicate'),
              h('button#r_undo', { onclick: () => { const id = draft[cfg.key]; draft = null; original = null; select(id); } }, isNew ? 'Clear' : 'Undo changes'),
              h('button.primary#r_save', { onclick: save }, isNew ? 'Add' : 'Save'))
          ].filter(Boolean));
          updateSummary(); refresh();
        }
        function updateSummary() {
          const host = detail.querySelector('#r_summary');
          if (host) host.replaceChildren(cfg.summary(draft, data, val) || '');
        }

        // ---------- validation ----------
        function validate() {
          errors = {};
          for (const f of cfg.fields) {
            if (!visible(f)) continue;
            const s = String(draft[f.k] ?? '').trim();
            if (!s) { if (f.required) errors[f.k] = f.kind === 'select' ? 'Choose one' : 'Required'; continue; }
            if (['money', 'pct', 'number'].includes(f.kind)) {
              const n = T.num(s);
              if (n === null) { errors[f.k] = 'Enter a number'; continue; }
              if (f.int && !Number.isInteger(n)) errors[f.k] = 'Enter a whole number';
              else if (f.min !== undefined && n < f.min) errors[f.k] = `Must be at least ${f.min}`;
              else if (f.max !== undefined && n > f.max) errors[f.k] = `Must be at most ${f.max}`;
            }
            if (f.kind === 'date' && fromInput(f, s) === null) errors[f.k] = 'Enter a date';
            if (f.unique) {
              const clash = data.rows.some(r => r[cfg.key] !== draft[cfg.key] && String(r[f.k] ?? '').trim().toLowerCase() === s.toLowerCase());
              if (clash) errors[f.k] = 'Already used';
            }
          }
          if (cfg.validate) cfg.validate(draft, data, errors, val);
          return Object.keys(errors).length === 0;
        }
        function changed() { validate(); refresh(); updateSummary(); }
        function refresh() {
          detail.querySelectorAll('[data-k]').forEach(el => el.classList.toggle('invalid', !!errors[el.dataset.k]));
          detail.querySelectorAll('[data-e]').forEach(el => { el.textContent = errors[el.dataset.e] || ''; });
          const saveBtn = detail.querySelector('#r_save'), undo = detail.querySelector('#r_undo'), msg = detail.querySelector('#r_status_msg');
          const isNew = !draft[cfg.key];
          if (saveBtn) saveBtn.disabled = !isDirty() && !isNew;
          if (undo && !isNew) undo.disabled = !isDirty();
          if (msg && !msg.classList.contains('bad')) msg.textContent = isDirty() ? 'Unsaved changes' : '';
        }

        // ---------- save, duplicate, delete ----------
        function stored() {
          const out = {};
          for (const f of cfg.fields) { if (f.virtual || (f.readonly && f.readonly(draft, data) && draft[cfg.key])) continue; out[f.k] = visible(f) ? fromInput(f, draft[f.k]) : null; }
          if (cfg.finalize) cfg.finalize(out, draft, data);
          return out;
        }
        async function save() {
          if (!validate()) { refresh(); T.toast('Check the highlighted fields', 'bad'); return; }
          const btn = detail.querySelector('#r_save'); btn.disabled = true;
          const msg = detail.querySelector('#r_status_msg'); msg.className = 'status'; msg.textContent = 'Saving…';
          try {
            const isNew = !draft[cfg.key];
            const values = stored();
            let id = draft[cfg.key];
            if (isNew && cfg.addRecord) {
              id = await cfg.addRecord(values, draft, data, store);
            } else if (isNew) {
              id = T.nextId(data.rows.map(r => r[cfg.key]), cfg.idFmt.prefix, cfg.idFmt.width);
              await store.addRows(cfg.table, [Object.assign({ [cfg.key]: id }, values)]);
            } else {
              const before = data.rows.find(r => r[cfg.key] === id);
              const changedVals = Object.fromEntries(Object.entries(values).filter(([k, v]) => String(v ?? '') !== String(before[k] ?? '')));
              if (Object.keys(changedVals).length) await store.updateRows(cfg.table, cfg.key, [{ key: id, values: changedVals }]);
            }
            T.toast(isNew ? `Added ${id}` : `Saved ${id}`);
            if (cfg.afterSave) await cfg.afterSave(id, store);
            await load();
            draft = null; original = null;
            renderFilters(); select(id);
          } catch (e) {
            msg.textContent = 'Couldn’t save: ' + (e.message || e); msg.className = 'status bad';
            btn.disabled = false;
          }
        }
        async function duplicate() {
          const copy = JSON.parse(JSON.stringify(draft));
          if (cfg.onDuplicate) cfg.onDuplicate(copy, data);
          original = null; draft = null;
          select(null, copy);
          T.toast(`Copied - change what you need, then Add`, 'info');
        }
        async function remove() {
          if (!(await T.confirm(`Delete ${cfg.noun} ${draft[cfg.key]}? This can't be undone here (use Excel's Undo straight away if needed).`, { title: 'Delete', ok: 'Delete', danger: true }))) return;
          try {
            await store.deleteRows(cfg.table, cfg.key, [draft[cfg.key]]);
            T.toast(`Deleted ${draft[cfg.key]}`);
            await load();
            draft = null; original = null; layout.classList.remove('show-detail');
            renderFilters(); renderList(); renderDetail();
          } catch (e) { T.toast('Couldn’t delete: ' + (e.message || e), 'bad'); }
        }

        await load();
        renderFilters(); renderList(); renderDetail();
        return { isDirty };
      }
    };
  };

  /** A screen with a segmented switch between several record views (e.g. Overheads | Accounts | Groups) */
  T.tabbedScreen = function (tabs) {
    return {
      async mount(root, store) {
        let current = null, active = tabs[0].id;
        const bar = h('div.segmented.view-tabs');
        const host = h('div');
        root.replaceChildren(bar, host);
        async function show(id) {
          if (current && current.isDirty() && !(await T.confirmDiscard('Discard your unsaved changes?'))) return;
          active = id;
          for (const b of bar.children) b.classList.toggle('on', b.dataset.v === id);
          host.replaceChildren(h('div.loading', 'Loading…'));
          current = await tabs.find(t => t.id === id).view.mount(host, store);
        }
        bar.append(...tabs.map(t => h('button', { 'data-v': t.id, onclick: () => { if (t.id !== active) show(t.id); } }, t.label)));
        await show(active);
        return { isDirty: () => !!current && current.isDirty() };
      }
    };
  };

  // ---------- helpers shared by the cost screens ----------
  /** Months (as Date at day 1, UTC) from a start serial to an end serial, every `step` months */
  T.occurrences = function (startSerial, endSerial, step) {
    const out = [];
    const s = T.serialToDate(startSerial); if (!s) return out;
    if (!step) return [startSerial];
    const e = T.serialToDate(endSerial); if (!e) return out;
    for (let i = 0; i < 1200; i += step) {
      const d = new Date(Date.UTC(s.getUTCFullYear(), s.getUTCMonth() + i, Math.min(s.getUTCDate(), 28)));
      if (d > e) break;
      out.push(T.dateToSerial(d));
    }
    return out;
  };
  T.FREQ_STEP = { 'Lump sum': 0, Monthly: 1, Quarterly: 3, Annual: 12 };
})(window.T);

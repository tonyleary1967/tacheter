/* Tacheter add-in: Products screen.
 * Two views:
 *   Products - Products and their bill of materials (ProductElements)
 *   Elements - the element library and each element's supplier sources (ElementSources)
 * Costs are shown as the workbook calculates them: each element is costed at its most expensive
 * active source (break 1 cost in GBP), base cost = sum of lines, selling price = base / (1 - margin). */
window.T = window.T || {};
T.screens = T.screens || {};

(function (T) {
  'use strict';
  const { h } = T;
  const TABLES = ['Products', 'ProductElements', 'Elements', 'ElementSources', 'ElementTypes', 'TxStatus', 'Fx', 'AppliedFx', 'Entities', 'Orders'];
  const MAX_LIST = 200;
  const SRC_NUMS = ['LeadTime', 'Q1', 'CostQ1', 'Q2', 'CostQ2', 'Q3', 'CostQ3'];

  T.screens.products = {
    async mount(root, store) {
      let data;
      let mode = 'products';
      let query = '', typeFilter = '';
      let draft = null, original = null;
      let errors = {};

      // ---------- data ----------
      async function load() {
        data = await store.loadTables(TABLES);
        data.base = (await store.readValues(['ReportingCurrency'])).ReportingCurrency || 'GBP';
        data.skuTaken = new Map(data.Products.rows.filter(p => p.SKU).map(p => [T.normSku(p.SKU), p]));
        data.noSku = data.Products.rows.filter(p => !p.SKU && p.Status !== 'Deleted');
        const group = (rows, key) => {
          const m = new Map();
          for (const r of rows) { if (!m.has(r[key])) m.set(r[key], []); m.get(r[key]).push(r); }
          return m;
        };
        data.elementById = T.byKey(data.Elements.rows, 'ElementID');
        data.entityById = T.byKey(data.Entities.rows, 'EntityID');
        data.sourcesByElement = group(data.ElementSources.rows, 'ElementID');
        data.linesByProduct = group(data.ProductElements.rows, 'ProductID');
        data.linesByElement = group(data.ProductElements.rows, 'ElementID');
        data.ordersByProduct = group(data.Orders.rows, 'Product ID');
        data.suppliers = data.Entities.rows.filter(e => e.Relationship === 'Supplier').sort((a, b) => String(a.Name).localeCompare(String(b.Name)));
        data.statuses = data.TxStatus.rows.map(r => r.Status).filter(Boolean);
        data.currencies = [...new Set([data.base, ...data.Fx.rows.map(r => r.Currency).filter(Boolean)])];
        data.elementTypes = data.ElementTypes.rows.map(r => r.Type).filter(Boolean);
      }

      // ---------- costing (mirrors the workbook formulas) ----------
      /** AppliedFx[RatetoGBP]; the workbook uses 1 when a currency has no rate */
      function rate(cur) {
        const r = data.AppliedFx.rows.find(x => x.Curr === cur);
        const n = r ? T.num(r.RatetoGBP) : null;
        return n === null ? 1 : n;
      }
      const costGBP = s => (T.num(s.CostQ1) || 0) * rate(s.Currency);
      /** a source's break 1 cost in the product's currency (blank = reporting currency), at the current rates */
      const costIn = (s, cur) => costGBP(s) / rate(cur || data.base);
      /** Most expensive active source; ties go to the lowest SourceID */
      function pickSource(sources) {
        const active = (sources || []).filter(s => s.Status === 'Active');
        active.sort((a, b) => costGBP(b) - costGBP(a) || String(a.SourceID || '~').localeCompare(String(b.SourceID || '~')));
        return active[0] || null;
      }
      function lineCost(elementId, qty, cur) {
        const src = pickSource(data.sourcesByElement.get(elementId));
        if (!src) return { src: null, unit: null, line: null };
        const unit = costIn(src, cur);
        const q = T.num(qty);
        return { src, unit, line: q === null ? null : unit * q };
      }
      function productCosts(lines, margin, cur) {
        let base = 0, complete = lines.length > 0, lead = 0, pay = null;
        for (const l of lines) {
          const c = lineCost(l.ElementID, l.qty, cur);
          if (c.line === null) { complete = false; continue; }
          base += c.line;
          lead = Math.max(lead, T.num(c.src.LeadTime) || 0);
          const days = T.num((data.entityById.get(c.src.SupplierID) || {}).PaymentDays) || 0;
          pay = pay === null ? days : Math.min(pay, days);
        }
        const m = T.num(margin);
        const ssp = complete && m !== null && m < 1 ? base / (1 - m) : null;
        return { base, complete, ssp, lead, pay: pay || 0 };
      }
      const supplierName = id => (data.entityById.get(id) || {}).Name || id || '';

      // ---------- layout ----------
      const viewSwitch = h('div.segmented', [['products', 'Products'], ['elements', 'Elements']].map(([v, label]) =>
        h('button', { 'data-v': v, onclick: () => switchMode(v) }, label)));
      const search = h('input.search', { type: 'search', 'aria-label': 'Search' });
      const typeSel = h('select', { 'aria-label': 'Element type' });
      const count = h('p.count');
      const skuNote = h('div');
      const list = h('ul.list', { role: 'listbox' });
      const detail = h('div.detail');
      const layout = h('div.master-detail',
        h('div.master', viewSwitch,
          h('div.toolbar', search, h('button.primary.small', { onclick: () => select(null) }, '+ New')),
          typeSel, skuNote, count, list),
        detail);
      root.replaceChildren(layout);
      search.addEventListener('input', () => { query = search.value.trim().toLowerCase(); renderList(); });
      typeSel.addEventListener('change', () => { typeFilter = typeSel.value; renderList(); });

      async function switchMode(v) {
        if (v === mode) return;
        if (isDirty() && !(await T.confirmDiscard('Discard your unsaved changes?'))) return;
        mode = v; draft = null; original = null; query = ''; typeFilter = ''; search.value = '';
        layout.classList.remove('show-detail');
        renderMaster(); renderDetail();
      }

      function renderMaster() {
        for (const b of viewSwitch.children) b.classList.toggle('on', b.dataset.v === mode);
        search.placeholder = mode === 'products' ? 'Search products' : 'Search elements';
        list.setAttribute('aria-label', mode === 'products' ? 'Products' : 'Elements');
        typeSel.hidden = mode !== 'elements';
        T.clear(typeSel).append(h('option', { value: '' }, 'All element types'),
          ...data.elementTypes.map(t => h('option', { value: t, selected: t === typeFilter }, t)));
        const n = data.noSku.length;
        skuNote.replaceChildren(...(mode === 'products' && n ? [h('div.notice.small', { 'data-write': '' },
          `${n} product${n === 1 ? ' has' : 's have'} no SKU. `, h('button.link', { onclick: assignSkus }, 'Assign SKUs'))] : []));
        renderList();
      }

      /** Gives every product without an SKU the next code after a prefix the user chooses */
      async function assignSkus() {
        if (isDirty() && !(await T.confirmDiscard('Discard your unsaved changes?'))) return;
        const typed = await T.askText(`Give the ${data.noSku.length} product${data.noSku.length === 1 ? '' : 's'} without an SKU the next free codes, in name order. Which prefix? (for example FLW or TCH; each can be changed afterwards)`,
          { title: 'Assign SKUs', ok: 'Assign', value: 'SKU', maxlength: 12, validate: v => T.skuProblem(T.skuPrefix(v) + '0001') || null });
        if (typed === null || typed === undefined) return;
        const prefix = T.skuPrefix(typed);
        const taken = new Set(data.skuTaken.keys()), existing = [...taken];
        const changes = data.noSku.slice().sort((a, b) => String(a.Name).localeCompare(String(b.Name))).map(p => {
          const sku = T.nextSku(existing, prefix, taken); existing.push(sku); taken.add(sku);
          return { key: p.ProductID, values: { SKU: sku } };
        });
        try {
          await store.updateRows('Products', 'ProductID', changes);
          T.toast(`${changes.length} SKU${changes.length === 1 ? '' : 's'} assigned, from ${changes[0].values.SKU}`);
          await load(); draft = null; original = null; renderMaster(); renderDetail();
        } catch (e) { T.toast('Couldn’t assign them: ' + (e.message || e), 'bad'); }
      }

      function renderList() {
        T.clear(list);
        if (mode === 'products') {
          const rows = data.Products.rows.filter(p => !query || [p.Name, p.SKU, p.ProductID].some(v => v && String(v).toLowerCase().includes(query)))
            .sort((a, b) => String(a.Name).localeCompare(String(b.Name)));
          count.textContent = rows.length > MAX_LIST ? `Showing ${MAX_LIST} of ${rows.length} - refine the search` : `${rows.length} product${rows.length === 1 ? '' : 's'}`;
          for (const p of rows.slice(0, MAX_LIST)) {
            const lines = (data.linesByProduct.get(p.ProductID) || []).map(l => ({ ElementID: l.ElementID, qty: l.QtyPerProduct }));
            const pc = p.Currency || data.base;
            const c = productCosts(lines, p.Margin, pc);
            const active = draft && draft.ProductID === p.ProductID;
            list.append(h('li', { role: 'option', 'aria-selected': active ? 'true' : 'false', class: active ? 'active' : null, onclick: () => select(p.ProductID) },
              h('span.li-main', h('strong', p.Name),
                h('span.muted', `${p.SKU || 'No SKU'} · ${lines.length} element${lines.length === 1 ? '' : 's'} · ${c.ssp === null ? 'price incomplete' : 'sells at ' + T.formatMoney(c.ssp, 2, pc)}`)),
              p.Status && p.Status !== 'Active' ? h('span.badge.type', p.Status) : (c.complete ? null : h('span.badge.warn', 'Check'))));
          }
        } else {
          const rows = data.Elements.rows.filter(e => (!typeFilter || e.Type === typeFilter) &&
            (!query || String(e.Name).toLowerCase().includes(query) || String(e.ElementID).toLowerCase().includes(query)))
            .sort((a, b) => String(a.Type).localeCompare(String(b.Type)) || String(a.Name).localeCompare(String(b.Name)));
          count.textContent = `${rows.length} element${rows.length === 1 ? '' : 's'}`;
          for (const e of rows.slice(0, MAX_LIST)) {
            const srcs = (data.sourcesByElement.get(e.ElementID) || []).filter(s => s.Status === 'Active').length;
            const used = (data.linesByElement.get(e.ElementID) || []).length;
            const active = draft && draft.ElementID === e.ElementID;
            list.append(h('li', { role: 'option', 'aria-selected': active ? 'true' : 'false', class: active ? 'active' : null, onclick: () => select(e.ElementID) },
              h('span.li-main', h('strong', e.Name),
                h('span.muted', `${e.ElementID} · ${srcs} active source${srcs === 1 ? '' : 's'} · ${used ? 'in ' + used + ' product' + (used === 1 ? '' : 's') : 'not used'}`)),
              srcs ? h('span.badge.type', e.Type || '—') : h('span.badge.warn', 'No source')));
          }
        }
        if (!list.children.length) list.append(h('li.empty-row', 'Nothing matches.'));
      }

      // ---------- selection ----------
      const str = v => (v === null || v === undefined ? '' : String(v));

      async function select(id) {
        if (isDirty() && !(await T.confirmDiscard('Discard your unsaved changes?'))) return;
        errors = {};
        if (mode === 'products') {
          if (id === null) {
            draft = { ProductID: null, SKU: '', Name: '', Description: '', margin: '50', OpeningStock: '0', Status: 'Active', currency: data.base, lines: [] };
          } else {
            const p = data.Products.rows.find(r => r.ProductID === id);
            const m = T.num(p.Margin);
            draft = {
              ProductID: p.ProductID, SKU: str(p.SKU), Name: str(p.Name), Description: str(p.Description),
              margin: m === null ? '' : String(+(m * 100).toFixed(6)), OpeningStock: str(p.OpeningStock), Status: str(p.Status), currency: str(p.Currency) || data.base,
              lines: (data.linesByProduct.get(id) || []).map(l => ({ ProductElementID: l.ProductElementID, ElementID: l.ElementID, qty: str(l.QtyPerProduct) }))
            };
          }
        } else if (id === null) {
          draft = { ElementID: null, Type: typeFilter || '', Name: '', Description: '', Status: 'Active', sources: [] };
        } else {
          const e = data.Elements.rows.find(r => r.ElementID === id);
          draft = {
            ElementID: e.ElementID, Type: str(e.Type), Name: str(e.Name), Description: str(e.Description), Status: str(e.Status),
            sources: (data.sourcesByElement.get(id) || []).map(s => Object.assign({ SourceID: s.SourceID, SupplierID: str(s.SupplierID), Currency: str(s.Currency), Status: str(s.Status) },
              Object.fromEntries(SRC_NUMS.map(k => [k, str(s[k])]))))
          };
        }
        original = JSON.parse(JSON.stringify(draft));
        layout.classList.add('show-detail');
        renderList(); renderDetail();
      }

      function isDirty() { return !!draft && JSON.stringify(draft) !== JSON.stringify(original); }
      const draftId = () => (mode === 'products' ? draft.ProductID : draft.ElementID);

      // ---------- small builders ----------
      /** An input bound to obj[key]; errors are looked up by errKey */
      function input(obj, key, errKey, attrs = {}) {
        return h('input', Object.assign({ value: obj[key], 'data-k': errKey, oninput: ev => { obj[key] = ev.target.value; changed(); } }, attrs));
      }
      function choose(obj, key, errKey, options, attrs = {}, rerender = false) {
        return h('select', Object.assign({ 'data-k': errKey, onchange: ev => { obj[key] = ev.target.value; rerender ? (validate(), renderDetail()) : changed(); } }, attrs),
          options.map(o => (Array.isArray(o) ? h('option', { value: o[0], selected: str(obj[key]) === o[0] }, o[1]) : h('option', { value: o, selected: str(obj[key]) === o }, o))));
      }
      function field(label, control, opts = {}) {
        if (opts.id) control.id = opts.id;
        return h('div.field' + (opts.span ? '.span2' : '') + (opts.wide ? '.wide' : ''),
          h('label', { for: opts.id || null }, label),
          opts.affix ? h('div.input-wrap' + (opts.prefix ? '.prefix' : ''), opts.prefix ? h('span.affix', opts.affix) : null, control, opts.prefix ? null : h('span.affix', opts.affix)) : control,
          opts.hint ? h('span.hint', opts.hint) : null,
          h('span.field-error', { 'data-e': control.dataset.k }));
      }

      // ---------- detail ----------
      function renderDetail() {
        T.clear(detail);
        if (!draft) { detail.append(h('p.empty', mode === 'products' ? 'Choose a product, or add a new one.' : 'Choose an element, or add a new one.')); return; }
        if (mode === 'products') renderProduct(); else renderElement();
        refresh();
      }

      function head(title, id) {
        return h('div.detail-head',
          h('button.link.only-narrow', { onclick: async () => { if (!isDirty() || await T.confirmDiscard()) { draft = null; original = null; layout.classList.remove('show-detail'); renderList(); renderDetail(); } } }, '‹ List'),
          h('h2', title), id ? h('span.muted', id) : null);
      }

      function actionBar(isNew, deleteBlock) {
        return h('div.action-bar',
          h('span.status#p_status_msg'),
          h('span.spacer'),
          isNew ? null : h('button.danger', { onclick: remove, disabled: !!deleteBlock, title: deleteBlock || null }, 'Delete'),
          h('button#p_undo', { onclick: () => { const id = draftId(); draft = null; original = null; select(id); } }, isNew ? 'Clear' : 'Undo changes'),
          h('button.primary#p_save', { onclick: save }, isNew ? 'Add' : 'Save'));
      }

      // ----- product -----
      function renderProduct() {
        const isNew = !draft.ProductID;
        const orders = isNew ? 0 : (data.ordersByProduct.get(draft.ProductID) || []).length;
        detail.append(...[
          head(isNew ? 'New product' : draft.Name || draft.ProductID, isNew ? null : (original.SKU || 'No SKU')),
          h('section.card', h('div.grid2',
            field('Name *', input(draft, 'Name', 'Name', { maxlength: 120 }), { id: 'p_name', span: true }),
            skuField(),
            field('Margin *', input(draft, 'margin', 'margin', { inputmode: 'decimal' }), { id: 'p_margin', affix: '%', hint: 'Gross margin on the selling price' }),
            field('Status', choose(draft, 'Status', 'Status', data.statuses), { id: 'p_status' }),
            field('Currency', choose(draft, 'currency', 'currency', [...new Set([draft.currency, ...data.currencies])], {}, true), { id: 'p_cur', hint: 'The currency of its cost and price; orders in another currency convert the price' }),
            field('Opening stock', input(draft, 'OpeningStock', 'OpeningStock', { inputmode: 'numeric' }), { id: 'p_stock', affix: 'units' }),
            field('Description', input(draft, 'Description', 'Description', { maxlength: 250, placeholder: 'Optional' }), { id: 'p_desc', span: true })
          )),
          renderBom(),
          h('div#p_costs', costCard()),
          isNew ? null : h('p.muted.small', orders ? `Used by ${orders} order${orders === 1 ? '' : 's'}.` : 'Not used by any orders yet.'),
          actionBar(isNew, orders ? 'Used by orders - it can’t be deleted' : null)
        ].filter(Boolean));
      }

      /** SKU input with a "Next code" button: the next free number after the typed prefix (or one from the name) */
      function skuField() {
        const box = input(draft, 'SKU', 'SKU', { maxlength: 30, placeholder: 'e.g. FLW-0001', autocapitalize: 'characters', spellcheck: 'false' });
        box.addEventListener('blur', () => { const v = T.normSku(draft.SKU); if (v !== draft.SKU) { draft.SKU = v; box.value = v; changed(); } });
        const next = h('button.small', { type: 'button', title: 'The next free code after the letters typed, or from the product name',
          onclick: () => {
            const prefix = T.skuPrefix(draft.SKU) || T.skuPrefixFromName(draft.Name);
            const others = data.Products.rows.filter(p => p.ProductID !== draft.ProductID).map(p => p.SKU).filter(Boolean);
            draft.SKU = T.nextSku(others, prefix); box.value = draft.SKU; changed();
          } }, 'Next code');
        const f = field('SKU *', box, { id: 'p_sku', hint: 'Your product code: shown on orders, imports and reports. Can be changed at any time.' });
        f.insertBefore(h('div.input-row', box, next), f.querySelector('.hint'));
        return f;
      }

      function renderBom() {
        const inUse = new Set(draft.lines.map(l => l.ElementID));
        const byType = new Map();
        for (const e of data.Elements.rows.filter(e => !inUse.has(e.ElementID) && e.Status !== 'Deleted')
          .sort((a, b) => String(a.Name).localeCompare(String(b.Name)))) {
          const k = e.Type || 'Other'; if (!byType.has(k)) byType.set(k, []); byType.get(k).push(e);
        }
        const picker = h('select', { 'aria-label': 'Element to add' },
          h('option', { value: '' }, 'Add an element…'),
          [...byType.entries()].map(([type, es]) => h('optgroup', { label: type }, es.map(e => {
            const hasSrc = !!pickSource(data.sourcesByElement.get(e.ElementID));
            return h('option', { value: e.ElementID }, e.Name + (hasSrc ? '' : ' (no source)'));
          }))));
        picker.addEventListener('change', () => {
          if (!picker.value) return;
          draft.lines.push({ ProductElementID: null, ElementID: picker.value, qty: '1' });
          validate(); renderDetail();
        });

        const rows = draft.lines.map((l, i) => {
          const e = data.elementById.get(l.ElementID) || {};
          const c = lineCost(l.ElementID, l.qty, draft.currency);
          return h('div.bom-row',
            h('span.li-main', h('strong', e.Name || l.ElementID),
              h('span.muted', c.src ? `${e.Type || ''} · ${supplierName(c.src.SupplierID)} · ${T.formatMoney(c.unit, 4, draft.currency)} each` : `${e.Type || ''} · no active source, so no cost`)),
            h('div.input-wrap.bom-qty', h('input', { value: l.qty, 'aria-label': 'Quantity per product of ' + (e.Name || ''), inputmode: 'decimal', 'data-k': 'qty' + i,
              oninput: ev => { l.qty = ev.target.value; changed(); } }), h('span.affix', '×')),
            h('span.bom-cost', { 'data-line': i }, c.line === null ? '—' : T.formatMoney(c.line, 4, draft.currency)),
            h('button.icon', { 'aria-label': 'Remove ' + (e.Name || 'element'), title: 'Remove', onclick: () => { draft.lines.splice(i, 1); validate(); renderDetail(); } }, '×'),
            h('span.field-error.row-error', { 'data-e': 'qty' + i }));
        });
        return h('section.card',
          h('h3', 'Elements (bill of materials)'),
          rows.length ? h('div.bom', rows) : h('p.empty.small', 'No elements yet. A product’s cost is the sum of its elements.'),
          h('div.add-term', picker),
          h('span.field-error', { 'data-e': 'lines' }),
          h('p.hint', `Each element is costed at its most expensive active source (break 1 cost), converted into the product's currency (${draft.currency}) at the current rates. Change sources under Elements.`));
      }

      function costCard() {
        const c = productCosts(draft.lines, T.num(draft.margin) === null ? null : T.num(draft.margin) / 100, draft.currency);
        const money = (v, dp) => T.formatMoney(v, dp, draft.currency);
        const gp = c.ssp === null ? null : c.ssp - c.base;
        const stat = (label, value, note) => h('div.stat', h('span.stat-label', label), h('strong.stat-value', value), note ? h('span.hint', note) : null);
        return h('section.card.costs',
          h('h3', 'Cost and price', h('span.muted.small', ' (as the workbook will calculate them)')),
          h('div.stats',
            stat('Base cost', c.complete ? money(c.base, 4) : '—', c.complete ? null : 'Needs elements with sources'),
            stat('Selling price', c.ssp === null ? '—' : money(c.ssp, 2), 'Before the sell price adjustment'),
            stat('Gross profit', gp === null ? '—' : money(gp, 2), 'Per unit'),
            stat('Lead time', c.complete ? `${c.lead} days` : '—', 'Longest element'),
            stat('Supplier pay terms', c.complete ? `${c.pay} days` : '—', 'Shortest; each supplier is paid on its own terms')));
      }

      function updateCosts() {
        const box = detail.querySelector('#p_costs'); if (box) box.replaceChildren(costCard());
        draft.lines.forEach((l, i) => {
          const el = detail.querySelector(`[data-line="${i}"]`); if (!el) return;
          const c = lineCost(l.ElementID, l.qty, draft.currency);
          el.textContent = c.line === null ? '—' : T.formatMoney(c.line, 4, draft.currency);
        });
      }

      // ----- element -----
      function renderElement() {
        const isNew = !draft.ElementID;
        const used = isNew ? [] : (data.linesByElement.get(draft.ElementID) || []);
        const chosen = pickSource(draft.sources);
        const productNames = used.map(l => T.productLabel(data.Products.rows.find(p => p.ProductID === l.ProductID)) || l.ProductID);
        detail.append(...[
          head(isNew ? 'New element' : draft.Name || draft.ElementID, isNew ? null : draft.ElementID),
          used.length ? h('div.notice', h('strong', `Used in ${used.length} product${used.length === 1 ? '' : 's'}`), ': ' + productNames.slice(0, 8).join(', ') +
            (productNames.length > 8 ? ` and ${productNames.length - 8} more` : '') + '. Changing its sources changes their costs.') : null,
          h('section.card', h('div.grid2',
            field('Name *', input(draft, 'Name', 'Name', { maxlength: 120 }), { id: 'el_name', span: true }),
            field('Type *', choose(draft, 'Type', 'Type', [['', 'Choose…'], ...data.elementTypes.map(t => [t, t])]), { id: 'el_type' }),
            field('Status', choose(draft, 'Status', 'Status', data.statuses), { id: 'el_status' }),
            field('Description', input(draft, 'Description', 'Description', { maxlength: 250, placeholder: 'Optional' }), { id: 'el_desc', span: true })
          )),
          h('section.card',
            h('h3', 'Supplier sources'),
            ...draft.sources.map((s, i) => renderSource(s, i, s === chosen)),
            draft.sources.length ? null : h('p.empty.small', 'No sources yet. Without an active source the element has no cost.'),
            h('button.small', { onclick: () => { draft.sources.push({ SourceID: null, SupplierID: '', Currency: data.base, Status: 'Active', LeadTime: '', Q1: '', CostQ1: '', Q2: '', CostQ2: '', Q3: '', CostQ3: '' }); validate(); renderDetail(); } }, '+ Add source'),
            h('p.hint', 'Costs are kept in the source’s own currency. The supplier’s currency is filled in when you choose the supplier, and can be changed. The most expensive active source (at the current rates) is the one used for cost.')),
          actionBar(isNew, used.length ? 'Used by products - remove it from them first' : null)
        ].filter(Boolean));
      }

      function renderSource(s, i, isChosen) {
        const k = key => `s${i}.${key}`;
        const num = (key, label, affix) => field(label, input(s, key, k(key), { inputmode: 'decimal' }), { affix, id: `s${i}_${key}` });
        return h('div.source' + (isChosen ? '.chosen' : ''), { 'data-src': i },
          h('div.source-head',
            h('strong', s.SourceID || 'New source'),
            h('span.badge.customer.chosen-badge', 'Used for cost'),
            h('span.spacer'),
            h('button.icon', { 'aria-label': 'Remove source ' + (s.SourceID || i + 1), title: 'Remove', onclick: () => { draft.sources.splice(i, 1); validate(); renderDetail(); } }, '×')),
          h('div.grid4',
            field('Supplier *', supplierChoice(s, k('SupplierID')), { id: `s${i}_sup`, wide: true }),
            field('Status', choose(s, 'Status', k('Status'), data.statuses, {}, true), { id: `s${i}_status` }),
            field('Currency', choose(s, 'Currency', k('Currency'), data.currencies, {}, true), { id: `s${i}_cur` }),
            num('LeadTime', 'Lead time *', 'days'),
            num('Q1', 'Break 1 qty *'), num('CostQ1', 'Break 1 unit cost *', s.Currency || ''),
            h('span.hint.gbp', gbpText(s)),
            num('Q2', 'Break 2 qty'), num('CostQ2', 'Break 2 unit cost', s.Currency || ''),
            num('Q3', 'Break 3 qty'), num('CostQ3', 'Break 3 unit cost', s.Currency || '')));
      }

      /** choosing a supplier fills in its default currency (its contract's Currency term); it can then be changed */
      function supplierChoice(s, errKey) {
        return h('select', { 'data-k': errKey, onchange: ev => {
          s.SupplierID = ev.target.value;
          const sup = data.entityById.get(s.SupplierID);
          if (sup && sup.Currency) s.Currency = String(sup.Currency);
          validate(); renderDetail();
        } }, [['', 'Choose…'], ...data.suppliers.map(e => [e.EntityID, e.Name])].map(o => h('option', { value: o[0], selected: str(s.SupplierID) === o[0] }, o[1])));
      }

      const gbpText = s => (s.Currency && s.Currency !== 'GBP' && T.num(s.CostQ1) !== null
        ? `= ${T.formatMoney(costGBP(s), 4)} in GBP at ${rate(s.Currency).toFixed(4)}` : '');

      /** While typing: keep the GBP hints and the "used for cost" marker current without re-rendering */
      function updateSources() {
        const chosen = pickSource(draft.sources);
        detail.querySelectorAll('[data-src]').forEach(el => {
          const s = draft.sources[+el.dataset.src]; if (!s) return;
          el.classList.toggle('chosen', s === chosen);
          const g = el.querySelector('.gbp'); if (g) g.textContent = gbpText(s);
        });
      }

      // ---------- validation ----------
      function validate() {
        errors = {};
        const name = draft.Name.trim();
        const rows = mode === 'products' ? data.Products.rows : data.Elements.rows;
        const idKey = mode === 'products' ? 'ProductID' : 'ElementID';
        if (!name) errors.Name = 'Enter a name';
        else if (rows.some(r => r[idKey] !== draftId() && String(r.Name).trim().toLowerCase() === name.toLowerCase())) errors.Name = 'That name is already used';

        if (mode === 'products') {
          const sku = T.normSku(draft.SKU);
          const clash = sku && data.skuTaken.get(sku);
          errors.SKU = T.skuProblem(sku) || (clash && clash.ProductID !== draft.ProductID ? `Already used by ${clash.Name}` : '');
          if (!errors.SKU) delete errors.SKU;
          const m = T.num(draft.margin);
          if (draft.margin.trim() === '' || m === null) errors.margin = 'Enter a margin';
          else if (m < 0 || m >= 100) errors.margin = 'From 0 to less than 100%';
          const st = T.num(draft.OpeningStock);
          if (draft.OpeningStock.trim() !== '' && (st === null || st < 0 || !Number.isInteger(st))) errors.OpeningStock = 'Whole units, 0 or more';
          draft.lines.forEach((l, i) => {
            const q = T.num(l.qty);
            if (q === null || q <= 0) errors['qty' + i] = 'Quantity must be more than 0';
          });
        } else {
          if (!draft.Type) errors.Type = 'Choose a type';
          draft.sources.forEach((s, i) => {
            const k = key => `s${i}.${key}`;
            if (!s.SupplierID) errors[k('SupplierID')] = 'Choose a supplier';
            for (const key of SRC_NUMS) {
              const v = String(s[key]).trim();
              const n = T.num(v);
              if (v === '') { if (['LeadTime', 'Q1', 'CostQ1'].includes(key)) errors[k(key)] = 'Needed'; continue; }
              if (n === null || n < 0) errors[k(key)] = 'Enter a number, 0 or more';
              else if ((key === 'LeadTime' || key.startsWith('Q')) && !Number.isInteger(n)) errors[k(key)] = 'Whole number';
            }
            for (const b of ['2', '3']) {
              const hasQ = String(s['Q' + b]).trim() !== '', hasC = String(s['CostQ' + b]).trim() !== '';
              if (hasQ !== hasC) errors[k(hasQ ? 'CostQ' + b : 'Q' + b)] = 'Give both the quantity and the cost';
            }
          });
        }
        return Object.keys(errors).length === 0;
      }

      function changed() { validate(); refresh(); if (mode === 'products') updateCosts(); else updateSources(); }

      function refresh() {
        detail.querySelectorAll('[data-k]').forEach(el => el.classList.toggle('invalid', !!errors[el.dataset.k]));
        detail.querySelectorAll('[data-e]').forEach(el => { el.textContent = errors[el.dataset.e] || ''; });
        const saveBtn = detail.querySelector('#p_save'), undo = detail.querySelector('#p_undo'), msg = detail.querySelector('#p_status_msg');
        const isNew = !draftId();
        if (saveBtn) saveBtn.disabled = !isDirty() && !isNew;
        if (undo && !isNew) undo.disabled = !isDirty();
        if (msg && !msg.classList.contains('bad')) msg.textContent = isDirty() ? 'Unsaved changes' : '';
      }

      // ---------- save ----------
      const numOrNull = v => (String(v).trim() === '' ? null : T.num(v));
      const changedFields = (fields, orig) => Object.fromEntries(Object.entries(fields).filter(([k, v]) => String(v ?? '') !== String(orig[k] ?? '')));

      async function save() {
        if (!validate()) { refresh(); T.toast('Check the highlighted fields', 'bad'); return; }
        const btn = detail.querySelector('#p_save'); btn.disabled = true;
        const msg = detail.querySelector('#p_status_msg'); msg.textContent = 'Saving…';
        try {
          const savedId = mode === 'products' ? await saveProduct() : await saveElement();
          T.toast(`Saved ${draft.Name.trim()} (${savedId})`);
          await load();
          draft = null; original = null;
          renderMaster();
          select(savedId);
        } catch (e) {
          msg.textContent = 'Couldn’t save: ' + (e.message || e); msg.className = 'status bad';
          btn.disabled = false;
        }
      }

      async function saveProduct() {
        const isNew = !draft.ProductID;
        const fields = {
          SKU: T.normSku(draft.SKU), Name: draft.Name.trim(), Description: draft.Description.trim() || null,
          Margin: +(T.num(draft.margin) / 100).toFixed(8), OpeningStock: numOrNull(draft.OpeningStock) ?? 0, Status: draft.Status || null,
          Currency: draft.currency || null
        };
        const origFields = isNew ? {} : { SKU: T.normSku(original.SKU), Name: original.Name.trim(), Description: original.Description.trim() || null,
          Margin: T.num(original.margin) === null ? null : +(T.num(original.margin) / 100).toFixed(8), OpeningStock: numOrNull(original.OpeningStock) ?? 0, Status: original.Status || null, Currency: original.currency || null };
        if (isNew) {
          draft.ProductID = T.nextId(data.Products.rows.map(p => p.ProductID), T.IDS.product.prefix, T.IDS.product.width);
          await store.addRows('Products', [Object.assign({ ProductID: draft.ProductID }, fields)]);
        } else {
          const ch = changedFields(fields, origFields);
          if (Object.keys(ch).length) await store.updateRows('Products', 'ProductID', [{ key: draft.ProductID, values: ch }]);
        }
        const before = isNew ? [] : original.lines;
        const kept = new Set(draft.lines.map(l => l.ProductElementID).filter(Boolean));
        const dropped = before.filter(l => !kept.has(l.ProductElementID)).map(l => l.ProductElementID);
        if (dropped.length) await store.deleteRows('ProductElements', 'ProductElementID', dropped);
        const updates = draft.lines.filter(l => l.ProductElementID).map(l => {
          const o = before.find(x => x.ProductElementID === l.ProductElementID);
          return T.num(l.qty) !== T.num(o.qty) ? { key: l.ProductElementID, values: { QtyPerProduct: T.num(l.qty) } } : null;
        }).filter(Boolean);
        if (updates.length) await store.updateRows('ProductElements', 'ProductElementID', updates);
        const existing = data.ProductElements.rows.map(r => r.ProductElementID);
        const adds = draft.lines.filter(l => !l.ProductElementID).map(l => {
          const id = T.nextId(existing, T.IDS.productElement.prefix, T.IDS.productElement.width); existing.push(id);
          return { ProductElementID: id, ProductID: draft.ProductID, ElementID: l.ElementID, QtyPerProduct: T.num(l.qty) };
        });
        if (adds.length) await store.addRows('ProductElements', adds);
        return draft.ProductID;
      }

      async function saveElement() {
        const isNew = !draft.ElementID;
        const fields = { Type: draft.Type, Name: draft.Name.trim(), Description: draft.Description.trim() || null, Status: draft.Status || null };
        if (isNew) {
          draft.ElementID = T.nextId(data.Elements.rows.map(e => e.ElementID), T.IDS.element.prefix, T.IDS.element.width);
          await store.addRows('Elements', [Object.assign({ ElementID: draft.ElementID }, fields)]);
        } else {
          const ch = changedFields(fields, { Type: original.Type, Name: original.Name.trim(), Description: original.Description.trim() || null, Status: original.Status || null });
          if (Object.keys(ch).length) await store.updateRows('Elements', 'ElementID', [{ key: draft.ElementID, values: ch }]);
        }
        const srcValues = s => Object.assign({ SupplierID: s.SupplierID, Currency: s.Currency || null, Status: s.Status || null },
          Object.fromEntries(SRC_NUMS.map(k => [k, numOrNull(s[k])])));
        const before = isNew ? [] : original.sources;
        const kept = new Set(draft.sources.map(s => s.SourceID).filter(Boolean));
        const dropped = before.filter(s => !kept.has(s.SourceID)).map(s => s.SourceID);
        if (dropped.length) await store.deleteRows('ElementSources', 'SourceID', dropped);
        const updates = draft.sources.filter(s => s.SourceID).map(s => {
          const ch = changedFields(srcValues(s), srcValues(before.find(x => x.SourceID === s.SourceID)));
          return Object.keys(ch).length ? { key: s.SourceID, values: ch } : null;
        }).filter(Boolean);
        if (updates.length) await store.updateRows('ElementSources', 'SourceID', updates);
        const existing = data.ElementSources.rows.map(r => r.SourceID);
        const adds = draft.sources.filter(s => !s.SourceID).map(s => {
          const id = T.nextId(existing, T.IDS.source.prefix, T.IDS.source.width); existing.push(id);
          return Object.assign({ SourceID: id, ElementID: draft.ElementID }, srcValues(s));
        });
        if (adds.length) await store.addRows('ElementSources', adds);
        return draft.ElementID;
      }

      // ---------- delete ----------
      async function remove() {
        const what = mode === 'products' ? 'product and its element list' : 'element and its supplier sources';
        if (!(await T.confirm(`Delete “${draft.Name}” (this ${what})? This can't be undone here (use Excel's Undo straight away if needed).`, { title: 'Delete', ok: 'Delete', danger: true }))) return;
        try {
          if (mode === 'products') {
            await store.deleteRows('ProductElements', 'ProductElementID', (data.linesByProduct.get(draft.ProductID) || []).map(l => l.ProductElementID));
            await store.deleteRows('Products', 'ProductID', [draft.ProductID]);
          } else {
            await store.deleteRows('ElementSources', 'SourceID', (data.sourcesByElement.get(draft.ElementID) || []).map(s => s.SourceID));
            await store.deleteRows('Elements', 'ElementID', [draft.ElementID]);
          }
          T.toast(`Deleted ${draft.Name}`);
          await load();
          draft = null; original = null; layout.classList.remove('show-detail');
          renderMaster(); renderDetail();
        } catch (e) {
          T.toast('Couldn’t delete: ' + (e.message || e), 'bad');
        }
      }

      try { await store.ensureColumns('Products', ['SKU', 'Currency']); } catch (e) { console.warn('SKU or Currency column not added', e); }   // workbooks from before SKUs and currencies
      await load();
      renderMaster(); renderDetail();
      return { isDirty };
    }
  };
})(window.T);

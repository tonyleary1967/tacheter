/* Antic add-in: Products screen.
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
  const TABLES = ['Products', 'ProductElements', 'Elements', 'ElementSources', 'ElementTypes', 'TxStatus', 'Fx', 'AppliedFx', 'Entities', 'Orders', 'Accounts', 'AccountGroups'];
  const MAX_LIST = 200;
  const SRC_NUMS = ['LeadTime'];
  // price breaks: any number per source, in SourcePrices (stock.js); Q1–Q3 in ElementSources keep a copy of the first three

  T.screens.products = {
    async mount(root, store) {
      let data;
      let mode = 'products';
      let query = '', typeFilter = '';
      let draft = null, original = null;
      let errors = {};

      // ---------- data ----------
      let stockChecked = false;
      async function load() {
        if (!stockChecked) { stockChecked = true; try { await T.ensureStockTables(store); } catch (e) { console.warn('Stock tables not added', e); } try { await T.ensureCogsColumns(store); } catch (e) { /* view only */ } try { await store.ensureColumns('Elements', ['Code']); } catch (e) { /* view only */ } }
        data = await store.loadTables(TABLES);
        try { data.SourcePrices = (await store.loadTables(['SourcePrices'])).SourcePrices; } catch (e) { data.SourcePrices = null; }
        data.breaks = T.priceBreaks(data.ElementSources.rows, data.SourcePrices ? data.SourcePrices.rows : []);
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
        data.productById = T.byKey(data.Products.rows, 'ProductID');
        data.variantsOf = group(data.Products.rows.filter(p => p.ParentID), 'ParentID');
        data.linesByElement = group(data.ProductElements.rows, 'ElementID');
        data.ordersByProduct = group(data.Orders.rows, 'Product ID');
        data.suppliers = data.Entities.rows.filter(e => e.Relationship === 'Supplier').sort((a, b) => String(a.Name).localeCompare(String(b.Name)));
        data.statuses = data.TxStatus.rows.map(r => r.Status).filter(Boolean);
        data.currencies = [...new Set([data.base, ...data.Fx.rows.map(r => r.Currency).filter(Boolean)])];
        data.elementTypes = data.ElementTypes.rows.map(r => r.Type).filter(Boolean);
        data.vat = T.vatRules(await T.readVat(store), data.Entities.rows);   // VAT that can't be reclaimed is part of the cost
        // contract terms: a supplier's Import duty adds to its sources' cost (as ElementSources[LandedQ1GBP] does)
        data.today = T.dateToSerial(new Date());
        data.terms = null;
        try {
          const tt = await store.loadTables(['CommercialTerms', 'TermParameters', 'TermTypes', 'EntityContracts']);
          try { Object.assign(tt, await store.loadTables(['DefaultTerms'])); } catch (e) { /* older workbook: no defaults yet */ }
          tt.Entities = data.Entities;
          data.terms = T.termResolver(tt);
        } catch (e) { /* no terms tables */ }
      }

      // ---------- costing (mirrors the workbook formulas) ----------
      /** AppliedFx[RatetoGBP]; the workbook uses 1 when a currency has no rate */
      function rate(cur) {
        const r = data.AppliedFx.rows.find(x => x.Curr === cur);
        const n = r ? T.num(r.RatetoGBP) : null;
        return n === null ? 1 : n;
      }
      /** a source's first (smallest quantity) break cost: a draft's own list, else the saved breaks */
      const draftBreaks = s => (s.breaks || []).map(b => ({ qty: T.num(b.qty), cost: T.num(b.cost) })).filter(b => b.cost !== null).sort((a, b) => (a.qty || 0) - (b.qty || 0));
      function unitOf(s) {
        if (s.breaks) { const b = draftBreaks(s)[0]; return b ? b.cost : null; }
        const b = (data.breaks.get(s.SourceID) || [])[0];
        return b ? b.Cost : T.num(s.CostQ1);
      }
      /** a source's net, duty and landed cost per unit in GBP at its first break (the supplier's Import duty term valid today) */
      const landed = s => T.landedCost(s, rate, data.terms, data.today, unitOf(s) ?? 0, data.vat);
      const costGBP = s => landed(s).landed;
      /** a source's break 1 landed cost in the product's currency (blank = reporting currency), at the current rates */
      const costIn = (s, cur) => costGBP(s) / rate(cur || data.base);
      /** Most expensive active source on landed cost (net + import duty); ties go to the first in the list, as the workbook's MAXIFS/XLOOKUP */
      function pickSource(sources) {
        let best = null, bestCost = -Infinity;
        for (const s of sources || []) {
          if (s.Status !== 'Active') continue;
          const c = costGBP(s);
          if (c > bestCost + 1e-12) { best = s; bestCost = c; }
        }
        return best;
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
      /** the workbook has the Elements Code column (added when the screen opens, if the role allows) */
      const hasElementCode = () => (data.Elements.columns || []).includes('Code');
      // ---------- variants ----------
      const packOf = v => { const n = T.num(v); return n && n > 0 ? n : 1; };
      /** the lines a saved product is costed from: its own, plus (a variant) its parent's not replaced, times the pack size */
      function savedLines(p) {
        return T.effectiveLines(p, data.productById.get(p.ParentID), id => data.linesByProduct.get(id))
          .map(l => ({ ElementID: l.row.ElementID, qty: (T.num(l.row.QtyPerProduct) || 0) * l.weight }));
      }
      /** the parent's lines a variant draft inherits (not replaced by one of its own), with their quantity per variant */
      function inheritedLines(d) {
        if (!d.ParentID) return [];
        const mine = new Set(d.lines.map(l => l.ElementID)), k = packOf(d.packQty);
        return (data.linesByProduct.get(d.ParentID) || []).filter(r => !mine.has(r.ElementID)).map(r => ({ ElementID: r.ElementID, parentQty: T.num(r.QtyPerProduct) || 0, qty: (T.num(r.QtyPerProduct) || 0) * k }));
      }
      const draftLines = d => d.lines.map(l => ({ ElementID: l.ElementID, qty: l.qty })).concat(inheritedLines(d));
      const parentOf = d => (d && d.ParentID ? data.productById.get(d.ParentID) : null);
      const optionNames = p => T.splitOptions(p && p.OptionNames).filter(Boolean);
      const optionsLabel = p => T.variantOptions(data.productById.get(p.ParentID), p).map(([, v]) => v).join(', ');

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
          h('div.toolbar', search, h('button.primary.small', { onclick: () => select(null) }, '+ New'), T.outputButton(() => printDoc(), { icon: true, title: 'Print, save as PDF or make a PowerPoint of this list' })),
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

      // variants are listed under their parent (a search shows any that match)
      const familyName = p => String((p.ParentID && data.productById.get(p.ParentID) || p).Name || '');
      const productRows = () => data.Products.rows.filter(p => !query || [p.Name, p.SKU, p.ProductID, p.OptionValues].some(v => v && String(v).toLowerCase().includes(query)))
        .sort((a, b) => familyName(a).localeCompare(familyName(b)) || (a.ParentID ? 1 : 0) - (b.ParentID ? 1 : 0) || String(a.Name).localeCompare(String(b.Name)));
      const elementRows = () => data.Elements.rows.filter(e => (!typeFilter || e.Type === typeFilter) &&
        (!query || String(e.Name).toLowerCase().includes(query) || String(e.ElementID).toLowerCase().includes(query) || String(e.Code || '').toLowerCase().includes(query)))
        .sort((a, b) => String(a.Type).localeCompare(String(b.Type)) || String(a.Name).localeCompare(String(b.Name)));
      /** print: every product (with cost, price and margin) or element the list shows */
      function printDoc() {
        if (mode === 'products') {
          const rows = productRows();
          const cost = p => productCosts(savedLines(p), p.Margin, p.Currency || data.base);
          return {
            title: 'Products', subtitle: query ? `Matching "${query}"` : '', meta: [`${rows.length} product${rows.length === 1 ? '' : 's'}`],
            blocks: [T.listBlock(rows, [['SKU', p => p.SKU || ''], ['Name', p => (p.ParentID ? '  ↳ ' : '') + (p.Name || '')],
              ['Options', p => (p.ParentID ? optionsLabel(p) + (packOf(p.PackQty) > 1 ? ` · pack of ${packOf(p.PackQty)}` : '') : '')],
              ['Status', p => p.Status || ''], ['Currency', p => p.Currency || data.base],
              ['Cost', p => { const c = cost(p); return c.complete ? T.formatMoney(c.base, 2, p.Currency || data.base) : 'incomplete'; }],
              ['Margin', p => (T.num(p.Margin) === null ? '' : T.formatPct(p.Margin))],
              ['Price', p => { const c = cost(p); return c.ssp === null ? '' : T.formatMoney(c.ssp, 2, p.Currency || data.base); }]])]
          };
        }
        const rows = elementRows();
        return {
          title: 'Elements', subtitle: [typeFilter, query ? `matching "${query}"` : ''].filter(Boolean).join(' · '), meta: [`${rows.length} element${rows.length === 1 ? '' : 's'}`],
          blocks: [T.listBlock(rows, [['ID', e => e.ElementID], ['Name', e => e.Name], ['Type', e => e.Type || ''],
            ['Active sources', e => (data.sourcesByElement.get(e.ElementID) || []).filter(s => s.Status === 'Active').map(s => supplierName(s.SupplierID)).join(', ')],
            ['Used in', e => (data.linesByElement.get(e.ElementID) || []).length]])]
        };
      }

      function renderList() {
        T.clear(list);
        if (mode === 'products') {
          const rows = productRows();
          count.textContent = rows.length > MAX_LIST ? `Showing ${MAX_LIST} of ${rows.length} - refine the search` : `${rows.length} product${rows.length === 1 ? '' : 's'}`;
          for (const p of rows.slice(0, MAX_LIST)) {
            const lines = savedLines(p);
            const pc = p.Currency || data.base;
            const c = productCosts(lines, p.Margin, pc);
            const active = draft && draft.ProductID === p.ProductID;
            const nVar = (data.variantsOf.get(p.ProductID) || []).length;
            const what = p.ParentID ? `variant: ${optionsLabel(p) || 'no options set'}${packOf(p.PackQty) > 1 ? ` · pack of ${packOf(p.PackQty)}` : ''}`
              : `${lines.length} element${lines.length === 1 ? '' : 's'}${nVar ? ` · ${nVar} variant${nVar === 1 ? '' : 's'}` : ''}`;
            list.append(h('li', { role: 'option', 'aria-selected': active ? 'true' : 'false', class: [active ? 'active' : '', p.ParentID ? 'variant' : ''].join(' ').trim() || null, onclick: () => select(p.ProductID) },
              h('span.li-main', h('strong', p.Name),
                h('span.muted', `${p.SKU || 'No SKU'} · ${what} · ${c.ssp === null ? 'price incomplete' : 'sells at ' + T.formatMoney(c.ssp, 2, pc)}`)),
              p.Status && p.Status !== 'Active' ? h('span.badge.type', p.Status) : (c.complete ? null : h('span.badge.warn', 'Check'))));
          }
        } else {
          const rows = elementRows();
          count.textContent = `${rows.length} element${rows.length === 1 ? '' : 's'}`;
          for (const e of rows.slice(0, MAX_LIST)) {
            const srcs = (data.sourcesByElement.get(e.ElementID) || []).filter(s => s.Status === 'Active').length;
            const used = (data.linesByElement.get(e.ElementID) || []).length;
            const active = draft && draft.ElementID === e.ElementID;
            list.append(h('li', { role: 'option', 'aria-selected': active ? 'true' : 'false', class: active ? 'active' : null, onclick: () => select(e.ElementID) },
              h('span.li-main', h('strong', e.Name),
                h('span.muted', `${e.Code ? e.Code + ' · ' : ''}${e.ElementID} · ${srcs} active source${srcs === 1 ? '' : 's'} · ${used ? 'in ' + used + ' product' + (used === 1 ? '' : 's') : 'not used'}`)),
              srcs ? h('span.badge.type', e.Type || '—') : h('span.badge.warn', 'No source')));
          }
        }
        if (!list.children.length) list.append(h('li.empty-row', 'Nothing matches.'));
      }

      // ---------- selection ----------
      const str = v => (v === null || v === undefined ? '' : String(v));

      async function select(id, seed) {
        if (isDirty() && !(await T.confirmDiscard('Discard your unsaved changes?'))) return;
        errors = {};
        if (mode === 'products') {
          const pad = a => [0, 1, 2].map(i => a[i] || '');
          if (seed) {
            draft = seed;
          } else if (id === null) {
            draft = { ProductID: null, SKU: '', Name: '', Description: '', margin: '50', OpeningStock: '0', Status: 'Active', currency: data.base, lines: [],
              ParentID: '', optionNames: pad([]), optionValues: pad([]), packQty: '', nameAuto: false };
          } else {
            const p = data.Products.rows.find(r => r.ProductID === id);
            const m = T.num(p.Margin);
            draft = {
              ProductID: p.ProductID, SKU: str(p.SKU), Name: str(p.Name), Description: str(p.Description),
              margin: m === null ? '' : String(+(m * 100).toFixed(6)), OpeningStock: str(p.OpeningStock), Status: str(p.Status), currency: str(p.Currency) || data.base,
              lines: (data.linesByProduct.get(id) || []).map(l => ({ ProductElementID: l.ProductElementID, ElementID: l.ElementID, qty: str(l.QtyPerProduct) })),
              ParentID: str(p.ParentID), optionNames: pad(T.splitOptions(p.OptionNames)), optionValues: pad(T.splitOptions(p.OptionValues)), packQty: str(p.PackQty), nameAuto: false
            };
          }
        } else if (id === null) {
          draft = { ElementID: null, Code: '', Type: typeFilter || '', Name: '', Description: '', Status: 'Active', Stocked: '', AccountID: '', sources: [] };
        } else {
          const e = data.Elements.rows.find(r => r.ElementID === id);
          draft = {
            ElementID: e.ElementID, Code: str(e.Code), Type: str(e.Type), Name: str(e.Name), Description: str(e.Description), Status: str(e.Status), Stocked: str(e.Stocked), AccountID: str(e.AccountID),
            sources: (data.sourcesByElement.get(id) || []).map(s => Object.assign({ SourceID: s.SourceID, SupplierID: str(s.SupplierID), Currency: str(s.Currency), Status: str(s.Status) },
              Object.fromEntries(SRC_NUMS.map(k => [k, str(s[k])])),
              { breaks: (data.breaks.get(s.SourceID) || []).map(b => ({ PriceID: b.PriceID, qty: str(b.MinQty), cost: str(b.Cost) })) }))
          };
        }
        original = seed ? { ProductID: null } : JSON.parse(JSON.stringify(draft));
        layout.classList.add('show-detail');
        renderList(); renderDetail();
      }

      /** a new variant of a saved product: its currency, margin and status; a name and SKU made from the option values */
      function addVariant(parent) {
        const m = T.num(parent.Margin);
        select(null, { ProductID: null, SKU: '', Name: String(parent.Name || ''), Description: '', margin: m === null ? '50' : String(+(m * 100).toFixed(6)),
          OpeningStock: '0', Status: 'Active', currency: str(parent.Currency) || data.base, lines: [],
          ParentID: parent.ProductID, optionNames: ['', '', ''], optionValues: ['', '', ''], packQty: '', nameAuto: true, skuAuto: true });
      }
      /** keeps an untouched name and SKU in step with the option values */
      function autoNames() {
        const parent = parentOf(draft); if (!parent) return;
        const vals = draft.optionValues.filter(Boolean).concat(packOf(draft.packQty) > 1 && !optionNames(parent).length ? [`pack of ${packOf(draft.packQty)}`] : []);
        if (draft.nameAuto) draft.Name = T.variantName(parent.Name, vals);
        if (draft.skuAuto) draft.SKU = T.variantSku(parent.SKU, vals.map(v => v.replace(/^pack of /, 'P')), new Set([...data.skuTaken.keys()].filter(k => (data.skuTaken.get(k) || {}).ProductID !== draft.ProductID)));
        const n = detail.querySelector('#p_name'); if (n && draft.nameAuto) n.value = draft.Name;
        const s = detail.querySelector('#p_sku'); if (s && draft.skuAuto) s.value = draft.SKU;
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
        const parent = parentOf(draft);
        const kids = isNew ? [] : (data.variantsOf.get(draft.ProductID) || []);
        const nameIn = input(draft, 'Name', 'Name', { maxlength: 120 });
        nameIn.addEventListener('input', () => { draft.nameAuto = false; });
        const curSel = parent ? h('select', { disabled: true, 'data-k': 'currency' }, h('option', draft.currency))
          : choose(draft, 'currency', 'currency', [...new Set([draft.currency, ...data.currencies])], {}, true);
        detail.append(...[
          head(isNew ? (parent ? 'New variant' : 'New product') : draft.Name || draft.ProductID, isNew ? null : (original.SKU || 'No SKU')),
          parent ? h('div.notice.variant-of', 'Variant of ', h('button.link', { onclick: () => select(parent.ProductID) }, T.productLabel(parent)),
            '. It is costed from the parent’s elements (times the pack size) plus any changes of its own below.') : null,
          parent ? variantCard(parent) : null,
          h('section.card', h('div.grid2',
            field('Name *', nameIn, { id: 'p_name', span: true, hint: parent && draft.nameAuto ? 'Made from the parent’s name and the options; type to change it' : null }),
            skuField(),
            field('Margin *', input(draft, 'margin', 'margin', { inputmode: 'decimal' }), { id: 'p_margin', affix: '%', hint: parent ? 'Gross margin on the selling price (starts as the parent’s)' : 'Gross margin on the selling price' }),
            field('Status', choose(draft, 'Status', 'Status', data.statuses), { id: 'p_status' }),
            field('Currency', curSel, { id: 'p_cur', hint: parent ? 'A variant is in its parent’s currency' : 'The currency of its cost and price; orders in another currency convert the price' }),
            field('Opening stock', input(draft, 'OpeningStock', 'OpeningStock', { inputmode: 'numeric' }), { id: 'p_stock', affix: 'units', hint: 'Not used by the model: stock is held by element. Enter it under Stock › Opening stock (the Stock screen can copy this figure to the elements).' }),
            field('Description', input(draft, 'Description', 'Description', { maxlength: 250, placeholder: 'Optional' }), { id: 'p_desc', span: true })
          )),
          renderBom(),
          h('div#p_costs', costCard()),
          parent ? null : variantsCard(kids, isNew),
          isNew ? null : h('p.muted.small', orders ? `Used by ${orders} order${orders === 1 ? '' : 's'}.` : 'Not used by any orders yet.'),
          actionBar(isNew, orders ? 'Used by orders - it can’t be deleted' : kids.length ? 'It has variants - delete them first' : null)
        ].filter(Boolean));
      }

      /** a variant's options (one value for each of the parent's option names) and pack size */
      function variantCard(parent) {
        const names = optionNames(parent);
        const inputs = names.map((n, i) => {
          const box = h('input', { value: draft.optionValues[i] || '', maxlength: 40, 'data-k': 'ov' + i, placeholder: `e.g. ${['Large', 'Gold foil', 'Kraft'][i] || ''}`,
            oninput: ev => { draft.optionValues[i] = ev.target.value; autoNames(); changed(); } });
          return field(n + ' *', box, { id: 'p_ov' + i });
        });
        const pack = h('input', { value: draft.packQty, inputmode: 'numeric', 'data-k': 'packQty', placeholder: '1', oninput: ev => { draft.packQty = ev.target.value; autoNames(); changed(); } });
        return h('section.card',
          h('h3', 'Options'),
          names.length ? null : h('p.hint', 'The parent has no option names yet (such as Size or Finish): add them on the parent to describe its variants. A pack size alone is fine.'),
          h('div.grid2', ...inputs, field('Pack size', pack, { id: 'p_pack', affix: 'units', hint: 'Units of the parent in this variant, e.g. 6 for a pack of 6. Blank = 1' })),
          h('span.field-error', { 'data-e': 'options' }));
      }

      /** on a product that isn't a variant: the names of its options and its variants */
      function variantsCard(kids, isNew) {
        const names = draft.optionNames.map((v, i) => field(`Option ${i + 1}`, h('input', { value: v, maxlength: 30, 'data-k': 'on' + i, placeholder: ['e.g. Size', 'e.g. Finish', 'e.g. Pack'][i],
          oninput: ev => { draft.optionNames[i] = ev.target.value; changed(); } }), { id: 'p_on' + i }));
        const p = isNew ? null : data.productById.get(draft.ProductID);
        const rows = kids.slice().sort((a, b) => String(a.Name).localeCompare(String(b.Name))).map(k => {
          const c = productCosts(savedLines(k), k.Margin, k.Currency || data.base);
          return h('li', { onclick: () => select(k.ProductID) },
            h('span.li-main', h('strong', k.Name), h('span.muted', `${k.SKU || 'No SKU'} · ${optionsLabel(k) || 'no options set'}${packOf(k.PackQty) > 1 ? ` · pack of ${packOf(k.PackQty)}` : ''} · ${c.ssp === null ? 'price incomplete' : 'sells at ' + T.formatMoney(c.ssp, 2, k.Currency || data.base)}`)));
        });
        return h('section.card',
          h('h3', 'Variants'),
          h('p.hint', 'Variants are versions of this product with their own SKU, such as sizes, finishes or packs. Each is costed from this product’s elements, with its own changes, so a change here flows to them all.'),
          h('div.grid3', ...names),
          h('span.field-error', { 'data-e': 'optionNames' }),
          rows.length ? h('ul.list.variant-list', rows) : h('p.empty.small', 'No variants yet.'),
          h('button.small', { 'data-write': '', disabled: isNew, title: isNew ? 'Save the product first' : null,
            onclick: () => addVariant(p) }, '+ Add variant'));
      }

      /** SKU input with a "Next code" button: the next free number after the typed prefix (or one from the name) */
      function skuField() {
        const box = input(draft, 'SKU', 'SKU', { maxlength: 30, placeholder: 'e.g. FLW-0001', autocapitalize: 'characters', spellcheck: 'false' });
        box.addEventListener('input', () => { draft.skuAuto = false; });
        box.addEventListener('blur', () => { const v = T.normSku(draft.SKU); if (v !== draft.SKU) { draft.SKU = v; box.value = v; changed(); } });
        const next = h('button.small', { type: 'button', title: 'The next free code after the letters typed, or from the product name',
          onclick: () => {
            const prefix = T.skuPrefix(draft.SKU) || T.skuPrefixFromName(draft.Name);
            const others = data.Products.rows.filter(p => p.ProductID !== draft.ProductID).map(p => p.SKU).filter(Boolean);
            draft.SKU = T.nextSku(others, prefix); draft.skuAuto = false; box.value = draft.SKU; changed();
          } }, 'Next code');
        const f = field('SKU *', box, { id: 'p_sku', hint: draft.ParentID ? 'Made from the parent’s SKU and the options until you change it.' : 'Your product code: shown on orders, imports and reports. Can be changed at any time.' });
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

        const parentEls = new Set(draft.ParentID ? (data.linesByProduct.get(draft.ParentID) || []).map(r => r.ElementID) : []);
        const rows = draft.lines.map((l, i) => {
          const e = data.elementById.get(l.ElementID) || {};
          const c = lineCost(l.ElementID, l.qty, draft.currency);
          const role = draft.ParentID ? (parentEls.has(l.ElementID) ? (T.num(l.qty) === 0 ? 'Left out of this variant' : 'Replaces the parent’s') : 'Added for this variant') : null;
          return h('div.bom-row',
            h('span.li-main', h('strong', e.Name || l.ElementID),
              h('span.muted', [role, c.src ? `${e.Type || ''} · ${supplierName(c.src.SupplierID)} · ${T.formatMoney(c.unit, 4, draft.currency)} each` : `${e.Type || ''} · no active source, so no cost`].filter(Boolean).join(' · '))),
            h('div.input-wrap.bom-qty', h('input', { value: l.qty, 'aria-label': 'Quantity per product of ' + (e.Name || ''), inputmode: 'decimal', 'data-k': 'qty' + i,
              oninput: ev => { l.qty = ev.target.value; changed(); } }), h('span.affix', '×')),
            h('span.bom-cost', { 'data-line': i }, c.line === null ? '—' : T.formatMoney(c.line, 4, draft.currency)),
            h('button.icon', { 'aria-label': 'Remove ' + (e.Name || 'element'), title: draft.ParentID && parentEls.has(l.ElementID) ? 'Remove: use the parent’s again' : 'Remove',
              onclick: () => { draft.lines.splice(i, 1); validate(); renderDetail(); } }, '×'),
            h('span.field-error.row-error', { 'data-e': 'qty' + i }));
        });
        // a variant: the parent's elements it inherits, read-only, each with "Change" (its own row for that element)
        const inh = inheritedLines(draft).map((l, j) => {
          const e = data.elementById.get(l.ElementID) || {};
          const c = lineCost(l.ElementID, l.qty, draft.currency);
          return h('div.bom-row.inherited',
            h('span.li-main', h('strong', e.Name || l.ElementID),
              h('span.muted', `From the parent: ${l.parentQty} per unit, times the pack size${c.src ? ` · ${supplierName(c.src.SupplierID)}` : ' · no active source, so no cost'}`)),
            h('span.bom-qty.ro', { 'data-inh-qty': j }, `${+l.qty.toFixed(6)} ×`),
            h('span.bom-cost', { 'data-inh': j }, c.line === null ? '—' : T.formatMoney(c.line, 4, draft.currency)),
            h('button.small', { 'data-write': '', title: 'Give this variant its own quantity of this element (0 leaves it out)',
              onclick: () => { draft.lines.push({ ProductElementID: null, ElementID: l.ElementID, qty: String(+l.qty.toFixed(6)) }); validate(); renderDetail(); } }, 'Change'));
        });
        return h('section.card',
          h('h3', draft.ParentID ? 'Elements' : 'Elements (bill of materials)'),
          draft.ParentID ? h('h4.small', 'This variant’s own') : null,
          rows.length ? h('div.bom', rows) : h('p.empty.small', draft.ParentID ? 'None: it uses the parent’s elements as they are.' : 'No elements yet. A product’s cost is the sum of its elements.'),
          h('div.add-term', picker),
          h('span.field-error', { 'data-e': 'lines' }),
          draft.ParentID ? h('h4.small', 'From the parent') : null,
          draft.ParentID ? (inh.length ? h('div.bom', inh) : h('p.empty.small', 'Nothing inherited.')) : null,
          h('p.hint', `Each element is costed at its most expensive active source (at its first price break), converted into the product's currency (${draft.currency}) at the current rates. Change sources under Elements.` +
            (draft.ParentID ? ' The parent’s quantities are multiplied by the pack size; this variant’s own quantities are per variant.' : '')));
      }

      function costCard() {
        const c = productCosts(draftLines(draft), T.num(draft.margin) === null ? null : T.num(draft.margin) / 100, draft.currency);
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
        inheritedLines(draft).forEach((l, j) => {
          const c = lineCost(l.ElementID, l.qty, draft.currency);
          const a = detail.querySelector(`[data-inh="${j}"]`); if (a) a.textContent = c.line === null ? '—' : T.formatMoney(c.line, 4, draft.currency);
          const q = detail.querySelector(`[data-inh-qty="${j}"]`); if (q) q.textContent = `${+l.qty.toFixed(6)} ×`;
        });
      }

      // ----- element -----
      /** Held in stock or not (a licence charge, a fee): the element's own choice, else its type's, which can be changed here */
      function stockField() {
        const types = data.ElementTypes ? data.ElementTypes.rows : [];
        const typeOn = T.typeStocked(types, draft.Type);
        const hasCol = !!(data.ElementTypes && (data.ElementTypes.columns || []).includes('Stocked'));
        const own = draft.Stocked === 'Yes' ? true : draft.Stocked === 'No' ? false : typeOn;
        const toggle = draft.Type && hasCol ? h('button.link', { 'data-write': '', onclick: async () => {
          const to = typeOn ? 'No' : 'Yes';
          if (!(await T.confirm(`Make every “${draft.Type}” element ${to === 'No' ? 'not stocked (bought for each order)' : 'held in stock'}, unless the element says otherwise?`, { title: 'Element type', ok: 'Change' }))) return;
          try {
            await store.updateRows('ElementTypes', 'Type', [{ key: types.find(x => String(x.Type).trim().toLowerCase() === draft.Type.trim().toLowerCase()).Type, values: { Stocked: to } }]);
            const keep = draft; await load(); draft = keep; renderDetail();
            T.toast(`${draft.Type} elements are now ${to === 'No' ? 'not stocked' : 'stocked'} by default`);
          } catch (e) { T.toast('Couldn’t change it: ' + (e.message || e), 'bad'); }
        } }, `Change it for every ${draft.Type} element`) : null;
        return field('Stock', choose(draft, 'Stocked', 'Stocked', [['', `As its type (${draft.Type ? (typeOn ? 'held in stock' : 'not stocked') : 'choose a type'})`], ['Yes', 'Held in stock'], ['No', 'Not stocked: bought for each order']], {}, true), {
          id: 'el_stock', span: true,
          hint: h('span', own ? 'A physical item: it can be bought for stock, counted and replenished, and orders take it from stock. '
            : 'A charge such as a licence or a fee: it’s never held in stock. Its cost is bought for each order when the product ships, from its supplier. ', toggle) });
      }
      /** The element's nominal code (cost of sales type and code in the Trading account): its own, else its type's default */
      function codeField() {
        const types = data.ElementTypes ? data.ElementTypes.rows : [];
        const list = T.cogsAccounts(data.Accounts ? data.Accounts.rows : [], data.AccountGroups ? data.AccountGroups.rows : []);
        const resolve = T.cogsResolver({ Accounts: data.Accounts, AccountGroups: data.AccountGroups, ElementTypes: types, Elements: [{ ElementID: '~', Type: draft.Type }] });
        const typeAc = resolve('~');
        const hasCol = !!(data.Elements && (data.Elements.columns || []).includes('AccountID'));
        if (!hasCol && !list.length) return null;
        const asType = `As its type (${typeAc.account ? `${typeAc.account} · ${typeAc.line}` : typeAc.line})`;
        const sel = choose(draft, 'AccountID', 'AccountID', [['', asType], ...list.map(x => [x.account.AccountID, `${T.accountLabel(x.account)} · ${x.group.Name}`])], {}, true);
        const cur = draft.AccountID ? list.find(x => x.account.AccountID === draft.AccountID) : null;
        return field('Nominal code', sel, { id: 'el_code', span: true,
          hint: h('span', `In the Trading account under ${cur ? cur.group.Name : typeAc.line}. `,
            list.length ? 'Each element type’s default is set under Accounts & groups › Cost of sales.' : 'Set up the cost of sales model under Accounts & groups › Cost of sales to give elements codes.') });
      }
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
            hasElementCode() ? field('Element code', input(draft, 'Code', 'Code', { maxlength: 40, placeholder: 'Optional, e.g. CB-350' }), { id: 'el_code', hint: 'Your own code for it (from your stock or accounts system). Imports match on it first.' }) : null,
            field('Type *', choose(draft, 'Type', 'Type', [['', 'Choose…'], ...data.elementTypes.map(t => [t, t])]), { id: 'el_type' }),
            field('Status', choose(draft, 'Status', 'Status', data.statuses), { id: 'el_status' }),
            field('Description', input(draft, 'Description', 'Description', { maxlength: 250, placeholder: 'Optional' }), { id: 'el_desc', span: true }),
            stockField(),
            codeField()
          )),
          h('section.card',
            h('h3', 'Supplier sources'),
            ...draft.sources.map((s, i) => renderSource(s, i, s === chosen)),
            draft.sources.length ? null : h('p.empty.small', 'No sources yet. Without an active source the element has no cost.'),
            h('button.small', { onclick: () => { draft.sources.push({ SourceID: null, SupplierID: '', Currency: data.base, Status: 'Active', LeadTime: '', breaks: [{ PriceID: null, qty: '1', cost: '' }] }); validate(); renderDetail(); } }, '+ Add source'),
            h('p.hint', 'Costs are kept in the source’s own currency. The supplier’s currency is filled in when you choose the supplier, and can be changed. The most expensive active source (at the current rates, including any import duty from the supplier’s terms) is the one used for cost.')),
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
            h('span.hint.gbp', gbpText(s))),
          renderBreaks(s, i));
      }

      /** A source's price breaks: any number of "from quantity + unit cost" rows, at least one */
      function renderBreaks(s, i) {
        const k = key => `s${i}.${key}`;
        const cur = s.Currency || data.base;
        return h('div.breaks',
          h('div.break-row.break-head', h('span', 'From quantity'), h('span', `Unit cost (${cur})`), h('span')),
          ...s.breaks.map((b, j) => h('div.break-row',
            h('div.input-wrap', input(b, 'qty', k(`b${j}q`), { inputmode: 'numeric', 'aria-label': `Break ${j + 1} quantity` }), h('span.affix', '+')),
            h('div.input-wrap', input(b, 'cost', k(`b${j}c`), { inputmode: 'decimal', 'aria-label': `Break ${j + 1} unit cost` }), h('span.affix', cur)),
            h('button.icon', { 'aria-label': `Remove break ${j + 1}`, title: s.breaks.length > 1 ? 'Remove' : 'A source needs at least one break', disabled: s.breaks.length < 2,
              onclick: () => { s.breaks.splice(j, 1); validate(); renderDetail(); } }, '×'),
            h('span.field-error.row-error', { 'data-e': k(`b${j}`) }))),
          h('button.small', { onclick: () => {
            const qs = draftBreaks(s).map(b => b.qty || 0);
            s.breaks.push({ PriceID: null, qty: qs.length ? String(Math.max(...qs) * 10 || 100) : '1', cost: '' });
            validate(); renderDetail();
            const ins = detail.querySelectorAll(`[data-src="${i}"] .break-row input`); if (ins.length) ins[ins.length - 1].focus();
          } }, '+ Add break'),
          h('span.field-error', { 'data-e': k('breaks') }),
          h('p.hint', 'The smallest quantity is the supplier’s minimum order, and its cost is the worst case used for the product’s cost and price. A purchase uses the break its quantity reaches.'));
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

      /** the GBP hint under a source's cost: the conversion and, for a supplier with import duty, the landed cost */
      const gbpText = s => {
        if (unitOf(s) === null) return '';
        const c = landed(s), gbp = v => T.formatMoney(v, 4, 'GBP');
        const fx = s.Currency && s.Currency !== 'GBP' ? ` at ${rate(s.Currency).toFixed(4)}` : '';
        const tax = c.vat ? ` + ${data.vat.status(s.SupplierID) === 'Overseas' ? 'import VAT' : 'VAT'} ${gbp(c.vat)}` : '';
        if (!c.term || !c.duty) return tax ? `Landed ${gbp(c.landed)}: net ${gbp(c.net)}${fx}${tax}` : fx ? `= ${gbp(c.net)} in GBP${fx}` : '';
        const what = [c.term.pct ? `${+(c.term.pct * 100).toFixed(2)}%` : null, c.term.perUnit ? `${gbp(c.term.perUnit)}/unit` : null].filter(Boolean).join(' + ');
        return `Landed ${gbp(c.landed)}: net ${gbp(c.net)}${fx} + duty ${what}${tax}`;
      };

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
          const parentEls = new Set(draft.ParentID ? (data.linesByProduct.get(draft.ParentID) || []).map(r => r.ElementID) : []);
          draft.lines.forEach((l, i) => {
            const q = T.num(l.qty);
            if (parentEls.has(l.ElementID)) { if (q === null || q < 0) errors['qty' + i] = '0 or more (0 leaves the parent’s out)'; }
            else if (q === null || q <= 0) errors['qty' + i] = 'Quantity must be more than 0';
          });
          const parent = parentOf(draft);
          if (parent) {
            const names = optionNames(parent);
            names.forEach((n, i) => {
              const v = String(draft.optionValues[i] || '').trim();
              if (!v) errors['ov' + i] = `Enter the ${n.toLowerCase()}`;
              else if (/,/.test(v)) errors['ov' + i] = 'No commas';
            });
            const pk = String(draft.packQty).trim();
            if (pk !== '' && (!Number.isInteger(T.num(pk)) || T.num(pk) < 1)) errors.packQty = 'A whole number, 1 or more';
            const key = p => JSON.stringify([...T.splitOptions(p.OptionValues).map(x => x.toLowerCase()), packOf(p.PackQty)]);
            const mine = JSON.stringify([...draft.optionValues.slice(0, names.length).map(x => String(x).trim().toLowerCase()), packOf(draft.packQty)]);
            const twin = (data.variantsOf.get(parent.ProductID) || []).find(p => p.ProductID !== draft.ProductID && key(p) === mine);
            if (twin) errors.options = `${twin.Name} already has these options`;
            if (!names.length && packOf(draft.packQty) === 1) errors.options = 'Give the parent option names (such as Size), or give this variant a pack size';
          } else {
            const ns = draft.optionNames.map(s => String(s).trim()).filter(Boolean);
            if (draft.optionNames.some(s => /,/.test(s))) errors.optionNames = 'No commas in option names';
            else if (new Set(ns.map(s => s.toLowerCase())).size !== ns.length) errors.optionNames = 'Each option needs a different name';
          }
        } else {
          if (!draft.Type) errors.Type = 'Choose a type';
          const code = String(draft.Code || '').trim().toUpperCase();
          const twin = code && data.Elements.rows.find(r => r.ElementID !== draft.ElementID && String(r.Code || '').trim().toUpperCase() === code);
          if (twin) errors.Code = `Already used by ${twin.Name}`;
          draft.sources.forEach((s, i) => {
            const k = key => `s${i}.${key}`;
            if (!s.SupplierID) errors[k('SupplierID')] = 'Choose a supplier';
            for (const key of SRC_NUMS) {
              const v = String(s[key]).trim();
              const n = T.num(v);
              if (v === '') { errors[k(key)] = 'Needed'; continue; }
              if (n === null || n < 0) errors[k(key)] = 'Enter a number, 0 or more';
              else if (!Number.isInteger(n)) errors[k(key)] = 'Whole number';
            }
            // price breaks: at least one; each a whole quantity and a cost; no quantity twice
            const seenQ = new Map();
            s.breaks.forEach((b, j) => {
              const qs = String(b.qty).trim(), cs = String(b.cost).trim();
              if (qs === '' && cs === '') return;                       // an empty row is left out when saving
              const q = T.num(qs), c = T.num(cs), msg = [];
              if (qs === '' || q === null || q < 0 || !Number.isInteger(q)) { errors[k(`b${j}q`)] = true; msg.push('quantity: a whole number, 0 or more'); }
              if (cs === '' || c === null || c < 0) { errors[k(`b${j}c`)] = true; msg.push('cost: a number, 0 or more'); }
              if (q !== null && seenQ.has(q)) { errors[k(`b${j}q`)] = true; msg.push(`same quantity as break ${seenQ.get(q) + 1}`); }
              if (q !== null && !seenQ.has(q)) seenQ.set(q, j);
              if (msg.length) errors[k(`b${j}`)] = msg.join(' · ').replace(/^./, x => x.toUpperCase());
            });
            if (!draftBreaks(s).length) errors[k('breaks')] = 'Give at least one price break';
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
        // variant columns: a parent keeps its option names; a variant its parent, option values and pack size
        const variantFields = d => {
          const par = d.ParentID || null, names = optionNames(parentOf(d));
          const joined = a => { const t = a.map(s => String(s).trim()); while (t.length && !t[t.length - 1]) t.pop(); return t.length ? t.join(', ') : null; };
          return { ParentID: par, OptionNames: par ? null : joined(d.optionNames), OptionValues: par ? joined(d.optionValues.slice(0, names.length)) : null,
            PackQty: par && String(d.packQty).trim() !== '' ? T.num(d.packQty) : null };
        };
        const fields = Object.assign({
          SKU: T.normSku(draft.SKU), Name: draft.Name.trim(), Description: draft.Description.trim() || null,
          Margin: +(T.num(draft.margin) / 100).toFixed(8), OpeningStock: numOrNull(draft.OpeningStock) ?? 0, Status: draft.Status || null,
          Currency: draft.currency || null
        }, variantFields(draft));
        const origFields = isNew ? {} : Object.assign({ SKU: T.normSku(original.SKU), Name: original.Name.trim(), Description: original.Description.trim() || null,
          Margin: T.num(original.margin) === null ? null : +(T.num(original.margin) / 100).toFixed(8), OpeningStock: numOrNull(original.OpeningStock) ?? 0, Status: original.Status || null, Currency: original.currency || null },
          variantFields(original));
        if (isNew) {
          draft.ProductID = T.nextId(data.Products.rows.map(p => p.ProductID), T.IDS.product.prefix, T.IDS.product.width);
          await store.addRows('Products', [Object.assign({ ProductID: draft.ProductID }, fields)]);
        } else {
          const ch = changedFields(fields, origFields);
          if (Object.keys(ch).length) await store.updateRows('Products', 'ProductID', [{ key: draft.ProductID, values: ch }]);
          // a variant is in its parent's currency
          const kids = data.variantsOf.get(draft.ProductID) || [];
          if ('Currency' in ch && kids.length) await store.updateRows('Products', 'ProductID', kids.map(k => ({ key: k.ProductID, values: { Currency: fields.Currency } })));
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
        const fields = Object.assign(hasElementCode() ? { Code: String(draft.Code || '').trim().toUpperCase() || null } : {}, { Type: draft.Type, Name: draft.Name.trim(), Description: draft.Description.trim() || null, Status: draft.Status || null, Stocked: draft.Stocked || null, AccountID: draft.AccountID || null });
        if (isNew) {
          draft.ElementID = T.nextId(data.Elements.rows.map(e => e.ElementID), T.IDS.element.prefix, T.IDS.element.width);
          await store.addRows('Elements', [Object.assign({ ElementID: draft.ElementID }, fields)]);
        } else {
          const ch = changedFields(fields, { Code: String(original.Code || '').trim().toUpperCase() || null, Type: original.Type, Name: original.Name.trim(), Description: original.Description.trim() || null, Status: original.Status || null, Stocked: original.Stocked || null, AccountID: original.AccountID || null });
          if (Object.keys(ch).length) await store.updateRows('Elements', 'ElementID', [{ key: draft.ElementID, values: ch }]);
        }
        // the breaks, smallest quantity first, without empty rows; Q1–Q3 keep a copy of the first three
        const cleanBreaks = s => s.breaks.filter(b => String(b.qty).trim() !== '' || String(b.cost).trim() !== '')
          .map(b => ({ PriceID: b.PriceID || null, MinQty: T.num(b.qty), Cost: T.num(b.cost) })).sort((a, b) => a.MinQty - b.MinQty);
        const srcValues = s => Object.assign({ SupplierID: s.SupplierID, Currency: s.Currency || null, Status: s.Status || null },
          Object.fromEntries(SRC_NUMS.map(k => [k, numOrNull(s[k])])), T.mirrorBreaks(cleanBreaks(s)));
        const savedValues = s => { const r = data.ElementSources.rows.find(x => x.SourceID === s.SourceID) || {};
          return Object.assign({ SupplierID: r.SupplierID ?? null, Currency: r.Currency ?? null, Status: r.Status ?? null, LeadTime: r.LeadTime ?? null },
            Object.fromEntries(['Q1', 'CostQ1', 'Q2', 'CostQ2', 'Q3', 'CostQ3'].map(q => [q, r[q] ?? null]))); };
        const before = isNew ? [] : original.sources;
        const kept = new Set(draft.sources.map(s => s.SourceID).filter(Boolean));
        const dropped = before.filter(s => !kept.has(s.SourceID)).map(s => s.SourceID);
        if (dropped.length) await store.deleteRows('ElementSources', 'SourceID', dropped);
        const prices = data.SourcePrices;
        if (prices && dropped.length) {
          const gone = prices.rows.filter(p => dropped.includes(p.SourceID)).map(p => p.PriceID);
          if (gone.length) await store.deleteRows('SourcePrices', 'PriceID', gone);
        }
        // compared with what's stored, so Q1–Q3 are brought back into line with the breaks if they'd been changed in Excel
        const updates = draft.sources.filter(s => s.SourceID).map(s => {
          const ch = changedFields(srcValues(s), savedValues(s));
          return Object.keys(ch).length ? { key: s.SourceID, values: ch } : null;
        }).filter(Boolean);
        if (updates.length) await store.updateRows('ElementSources', 'SourceID', updates);
        const existing = data.ElementSources.rows.map(r => r.SourceID);
        const adds = draft.sources.filter(s => !s.SourceID).map(s => {
          const id = T.nextId(existing, T.IDS.source.prefix, T.IDS.source.width); existing.push(id);
          s.SourceID = id;
          return Object.assign({ SourceID: id, ElementID: draft.ElementID }, srcValues(s));
        });
        if (adds.length) await store.addRows('ElementSources', adds);
        // SourcePrices: remove dropped breaks, update changed ones, add new ones
        if (prices) {
          const ids = prices.rows.map(p => p.PriceID);
          const del = [], upd = [], add = [];
          for (const s of draft.sources) {
            const now = cleanBreaks(s);
            const keep = new Set(now.map(b => b.PriceID).filter(Boolean));
            for (const p of prices.rows.filter(p => p.SourceID === s.SourceID)) {
              if (!keep.has(p.PriceID)) del.push(p.PriceID);
            }
            for (const b of now) {
              if (b.PriceID) {
                const p = prices.rows.find(x => x.PriceID === b.PriceID);
                if (p && (T.num(p.MinQty) !== b.MinQty || T.num(p.Cost) !== b.Cost)) upd.push({ key: b.PriceID, values: { MinQty: b.MinQty, Cost: b.Cost } });
              } else {
                const id = T.nextId(ids, T.IDS.sourcePrice.prefix, T.IDS.sourcePrice.width); ids.push(id);
                add.push({ PriceID: id, SourceID: s.SourceID, MinQty: b.MinQty, Cost: b.Cost });
              }
            }
          }
          if (del.length) await store.deleteRows('SourcePrices', 'PriceID', del);
          if (upd.length) await store.updateRows('SourcePrices', 'PriceID', upd);
          if (add.length) await store.addRows('SourcePrices', add);
        }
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
            const sids = (data.sourcesByElement.get(draft.ElementID) || []).map(s => s.SourceID);
            const pids = data.SourcePrices ? data.SourcePrices.rows.filter(p => sids.includes(p.SourceID)).map(p => p.PriceID) : [];
            if (pids.length) await store.deleteRows('SourcePrices', 'PriceID', pids);
            await store.deleteRows('ElementSources', 'SourceID', sids);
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

      try { await store.ensureColumns('Products', ['SKU', 'Currency', ...T.VARIANT_COLUMNS]); } catch (e) { console.warn('SKU, Currency or variant columns not added', e); }   // workbooks from before SKUs, currencies and variants
      await load();
      renderMaster(); renderDetail();
      // workbooks from before variants or import duty still have the old cost formulas: offer to update them (as Workbook set-up would)
      try {
        const found = await T.costFormulaGaps(store);
        // only the VAT part is missing: it makes no difference while the business is registered
        const vatOnly = found.length === 1 && found[0].name === 'ElementSources' && !(found[0].missingCols || []).length && found[0].gaps.every(g => g.n === 'LandedQ1GBP');
        if (found.length && !(vatOnly && data.vat.us(data.today))) {
          const why = vatOnly ? 'from before the VAT settings, so VAT the business can’t reclaim isn’t part of product cost yet' : found.some(r => r.name !== 'Products') ? 'from before import duty, so a supplier’s import duty isn’t part of product cost yet' : 'from before variants, so variants would cost only their own elements';
          const box = h('div.notice.small', { 'data-write': '' }, `This workbook’s product cost calculation is ${why}. `,
            h('button.link', { onclick: async () => {
              try {
                await T.updateCostFormulas(store, found);
                T.toast('Product cost calculation updated'); box.remove(); await load(); renderList();
              } catch (e) { T.toast('Couldn’t update it: ' + (e.message || e), 'bad'); }
            } }, 'Update it now'));
          skuNote.before(box);
        }
      } catch (e) { console.warn('Products formula check skipped', e); }
      return { isDirty };
    }
  };
})(window.T);

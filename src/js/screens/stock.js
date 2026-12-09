/* Antic add-in: Stock screen (Trading data). Three views:
 *   Position       what's in stock per element on a date (opening + delivered purchases), what's on order, and the
 *                  products the stock can make
 *   Purchases      stock purchases (StockPurchases), of one element or of a product (one row per element)
 *   Opening stock  each element's stock at the plan start (OpeningStock)
 *   Rules          replenishment rules (StockRules)
 *   Planned        the purchases Build model would plan, and what happened to each order whose Supply is "Stock"
 * Orders draw on stock in the Ledger (ledger.js), not here. */
window.T = window.T || {};
T.screens = T.screens || {};

(function (T) {
  'use strict';
  const { h } = T;
  const SCENARIOS = ['Budget', 'Forecast', 'Actual'];
  const BASE_TABLES = ['StockPurchases', 'OpeningStock', 'SourcePrices', 'StockRules', 'ElementSources', 'Elements', 'Products', 'ProductElements',
    'Entities', 'AppliedFx', 'Fx', 'Orders', 'CommercialTerms', 'TermParameters', 'TermTypes', 'EntityContracts', 'DefaultTerms'];
  const ensure = async store => { await T.ensureTermTables(store); await T.ensureStockTables(store); };
  const today = () => T.dateToSerial(new Date());
  const num = v => (v === null || v === undefined || String(v).trim() === '' ? null : T.num(v));

  /** Lookups and the costing context every view uses */
  function prepareStock(data) {
    const group = (rows, key) => { const m = new Map(); for (const r of rows) { if (!m.has(r[key])) m.set(r[key], []); m.get(r[key]).push(r); } return m; };
    data.base = data.base || 'GBP';
    data.elementById = T.byKey(data.Elements.rows, 'ElementID');
    data.entityById = T.byKey(data.Entities.rows, 'EntityID');
    data.productById = T.byKey(data.Products.rows, 'ProductID');
    data.sourceById = T.byKey(data.ElementSources.rows, 'SourceID');
    data.sourcesByElement = group(data.ElementSources.rows, 'ElementID');
    data.linesByProduct = group(data.ProductElements.rows, 'ProductID');
    data.breaks = T.priceBreaks(data.ElementSources.rows, data.SourcePrices.rows);
    const rate = cur => { const r = data.AppliedFx.rows.find(x => x.Curr === cur); const n = r ? T.num(r.RatetoGBP) : null; return n === null ? 1 : n; };
    data.rateOf = rate;
    data.terms = T.termResolver(data);
    data.landedAt = (s, qty, date) => { const b = T.breakFor(data.breaks.get(s.SourceID), qty); return b ? T.landedCost(s, rate, data.terms, date ?? today(), b.Cost).landed : 0; };
    data.ctx = { sourceById: data.sourceById, breaks: data.breaks, rateOf: rate, terms: data.terms, base: data.base,
      // opening stock without a cost of its own: the element's worst-case cost now
      openingCost: el => { const s = T.chooseSource(data.sourcesByElement.get(el), '@worst', 0, data.landedAt); return s ? data.landedAt(s, 0) : 0; } };
    data.elements = data.Elements.rows.filter(e => e.Status !== 'Deleted').sort((a, b) => String(a.Name).localeCompare(String(b.Name)));
    data.products = data.Products.rows.filter(p => p.Status !== 'Deleted').sort((a, b) => String(a.Name).localeCompare(String(b.Name)));
    data.versions = [...new Set([...data.StockPurchases.rows.map(r => r.Version), ...data.Orders.rows.map(r => r.Version)].filter(Boolean))].sort();
    data.supplierOf = s => (s ? (data.entityById.get(s.SupplierID) || {}).Name || s.SupplierID || '' : '');
  }
  const elName = (data, id) => (data.elementById.get(id) || {}).Name || id || '';
  const sourceText = (data, s) => {
    const b = (data.breaks.get(s.SourceID) || [])[0];
    return `${data.supplierOf(s)} · ${T.num(s.LeadTime) || 0} days${b ? ` · from ${T.breakText(b, s.Currency || data.base)}` : ''}${s.Status !== 'Active' ? ' · inactive' : ''}`;
  };
  /** the element lines a product purchase becomes: whole units, rounded up */
  const productLines = (data, productId, n) => {
    const p = data.productById.get(productId);
    if (!p || !(n > 0)) return [];
    const by = new Map();
    for (const l of T.productElementQtys(p, data.productById, data.linesByProduct)) if (l.qty > 0) by.set(l.ElementID, (by.get(l.ElementID) || 0) + l.qty * n);
    return [...by].map(([ElementID, q]) => ({ ElementID, Qty: Math.ceil(q - 1e-9) }));
  };

  // ======================================================================= Purchases
  const purchases = T.recordView({
    table: 'StockPurchases', key: 'PurchaseID', idFmt: T.IDS.stockPurchase, noun: 'stock purchase', listLabel: 'Stock purchases',
    tables: BASE_TABLES, ensure,
    searchPlaceholder: 'Search element, supplier or reference',
    emptyText: 'Choose a purchase, or add a new one with + New. A purchase can be one element, or a product (it becomes a purchase of each of its elements).',
    prepare: prepareStock,
    filters: [
      { id: 'scenario', kind: 'segmented', all: 'All', options: () => SCENARIOS.map(s => [s, s]), test: (r, v) => !r.Scenario || r.Scenario === 'All' || r.Scenario === v },
      { id: 'status', kind: 'select', all: 'Ordered and received', options: () => T.PURCHASE_STATUSES.map(s => [s, s]), test: (r, v) => (r.Status || 'Ordered') === v }
    ],
    searchText: (r, data) => [r.PurchaseID, elName(data, r.ElementID), data.supplierOf(data.sourceById.get(r.SourceID)), r.Ref, r.Version, r.Note].join(' '),
    sort: (a, b) => (Number(b.OrderDate) || 0) - (Number(a.OrderDate) || 0) || String(b.PurchaseID).localeCompare(String(a.PurchaseID)),
    item: (r, data) => {
      const c = T.purchaseCost(r, data.ctx);
      return { title: `${elName(data, r.ElementID)} × ${T.formatQty(r.Qty)}`,
        sub: `${r.PurchaseID} · ${data.supplierOf(c.src) || 'no source'} · ordered ${T.formatDate(r.OrderDate)} · due ${T.formatDate(c.delivery)}${r.Ref ? ' · ' + r.Ref : ''}`,
        badge: `${r.Scenario || 'All'}${r.Status === 'Received' ? ' ✓' : ''}`, badgeClass: r.Scenario === 'Actual' ? 'customer' : 'type' };
    },
    countNote: (rows, data) => { const t = rows.reduce((s, r) => s + (T.purchaseCost(r, data.ctx).total || 0), 0); return `${T.formatMoney(t, 0, 'GBP')} landed`; },
    defaults: (data, f) => ({ Kind: 'Element', Scenario: f.scenario || 'Budget', Status: 'Ordered', OrderDate: today(), SourceID: '@worst' }),
    sections: [
      { title: 'What', keys: ['Kind', 'ElementID', 'ProductID', 'ProductQty', 'Qty', 'SourceID', 'UnitCost'] },
      { title: 'When', keys: ['Scenario', 'Version', 'Status', 'OrderDate', 'DeliveryDate', 'Ref', 'Note'] }
    ],
    fields: [
      { k: 'Kind', label: 'Buy', kind: 'select', virtual: true, required: true, rerender: true, show: d => !d.PurchaseID,
        options: () => [['Element', 'An element'], ['Product', 'A product (each of its elements)']] },
      { k: 'ElementID', label: 'Element', kind: 'select', required: true, rerender: true, span: true, show: d => !!d.PurchaseID || d.Kind !== 'Product',
        options: data => data.elements.map(e => [e.ElementID, `${e.Name} (${e.Type || 'no type'})`]),
        onChange: d => { if (d.SourceID && d.SourceID[0] !== '@') d.SourceID = '@worst'; } },
      { k: 'ProductID', label: 'Product', kind: 'select', rerender: true, span: true, readonly: d => !!d.PurchaseID,
        show: d => (!d.PurchaseID && d.Kind === 'Product') || (!!d.PurchaseID && !!d.ProductID),
        options: data => data.products.map(p => [p.ProductID, T.productLabel(p)]),
        hint: d => (d.PurchaseID ? 'Bought as part of this product' : 'Its elements are bought in the quantities one product needs, rounded up to whole units') },
      { k: 'ProductQty', label: 'How many products', kind: 'number', virtual: true, int: true, min: 1, show: d => !d.PurchaseID && d.Kind === 'Product' },
      { k: 'Qty', label: 'Quantity', kind: 'number', show: d => !!d.PurchaseID || d.Kind !== 'Product', affix: 'units',
        hint: (d, data) => { const s = currentSource(d, data); const b = s && (data.breaks.get(s.SourceID) || [])[0]; return b && b.MinQty > 1 ? `The supplier’s minimum order is ${T.formatQty(b.MinQty)}` : 'Element units'; } },
      { k: 'SourceID', label: 'Supplier', kind: 'select', required: true, rerender: true, span: true,
        options: (data, d) => [...T.SOURCE_RULES, ...((d.PurchaseID || d.Kind !== 'Product') ? (data.sourcesByElement.get(d.ElementID) || []).map(s => [s.SourceID, sourceText(data, s)]) : [])],
        hint: d => (d.Kind === 'Product' && !d.PurchaseID ? 'The rule picks a source for each element' : 'A rule picks the source when you save; or choose one') },
      { k: 'UnitCost', label: 'Unit cost', kind: 'number', show: d => !!d.PurchaseID || d.Kind !== 'Product',
        hint: (d, data) => { const s = currentSource(d, data); if (!s) return 'Blank = the price break for the quantity'; const b = T.breakFor(data.breaks.get(s.SourceID), num(d.Qty) || 0); return `In ${s.Currency || data.base}. Blank = the price break for the quantity${b ? ` (${T.breakText(b, s.Currency || data.base)})` : ''}`; } },
      { k: 'Scenario', label: 'Scenario', kind: 'select', required: true, options: () => T.STOCK_SCENARIOS.map(s => [s, s === 'All' ? 'All scenarios' : s]), hint: 'All: the purchase is in every scenario' },
      { k: 'Version', label: 'Version', kind: 'datalist', options: data => data.versions.map(v => [v]), hint: 'Optional: blank is in every version' },
      { k: 'Status', label: 'Status', kind: 'select', required: true, options: () => T.PURCHASE_STATUSES.map(s => [s, s]) },
      { k: 'OrderDate', label: 'Order date', kind: 'date', required: true },
      { k: 'DeliveryDate', label: 'Delivery date', kind: 'date',
        hint: (d, data) => { const s = currentSource(d, data); const od = T.isoToSerial(d.OrderDate); return s && od ? `Blank = order date + ${T.num(s.LeadTime) || 0} days lead time (${T.formatDate(od + (T.num(s.LeadTime) || 0))})` : 'Blank = order date + the supplier’s lead time'; } },
      { k: 'Ref', label: 'Reference', kind: 'text', hint: 'Optional: a purchase order number' },
      { k: 'Note', label: 'Note', kind: 'text' }
    ],
    heading: (d, data, isNew) => (isNew ? 'New stock purchase' : `${elName(data, d.ElementID)} × ${d.Qty}`),
    validate(d, data, errors, val) {
      const isProduct = !d.PurchaseID && d.Kind === 'Product';
      if (isProduct) {
        if (!d.ProductID) errors.ProductID = 'Choose a product';
        else if (!productLines(data, d.ProductID, 1).length) errors.ProductID = 'This product has no elements';
        else {
          const none = productLines(data, d.ProductID, 1).filter(l => !T.chooseSource(data.sourcesByElement.get(l.ElementID), d.SourceID, 1, data.landedAt));
          if (none.length) errors.SourceID = `No active source for ${none.map(l => elName(data, l.ElementID)).join(', ')}`;
        }
        if (!String(d.ProductQty || '').trim()) errors.ProductQty = 'Required';
      } else {
        const q = val('Qty');
        if (q === null) errors.Qty = errors.Qty || 'Required';
        else if (q <= 0) errors.Qty = 'More than 0';
        if (d.ElementID && !currentSource(d, data)) errors.SourceID = 'This element has no active source: add one under Products › Elements';
        const u = val('UnitCost'); if (u !== null && u < 0) errors.UnitCost = '0 or more';
      }
      const od = val('OrderDate'), dd = val('DeliveryDate');
      if (od !== null && dd !== null && dd < od) errors.DeliveryDate = 'On or after the order date';
    },
    /** a rule (@worst…) becomes the source it picks; the currency is the source's */
    finalize(values, d, data) {
      if (values.ElementID) {
        const s = currentSource(d, data);
        if (s) { values.SourceID = s.SourceID; values.Currency = s.Currency || data.base; }
      }
    },
    async addRecord(values, d, data, store) {
      const ids = data.rows.map(r => r.PurchaseID);
      const nextId = () => { const id = T.nextId(ids, T.IDS.stockPurchase.prefix, T.IDS.stockPurchase.width); ids.push(id); return id; };
      if (d.Kind !== 'Product') { const id = nextId(); await store.addRows('StockPurchases', [Object.assign({ PurchaseID: id, ProductID: null }, values)]); return id; }
      const n = T.num(d.ProductQty), p = data.productById.get(d.ProductID);
      const rows = productLines(data, d.ProductID, n).map(l => {
        const s = T.chooseSource(data.sourcesByElement.get(l.ElementID), d.SourceID, l.Qty, data.landedAt);
        return Object.assign({}, values, { PurchaseID: nextId(), ElementID: l.ElementID, ProductID: d.ProductID, Qty: l.Qty, SourceID: s.SourceID,
          Currency: s.Currency || data.base, UnitCost: null, Ref: values.Ref || `${p.SKU || p.Name} × ${T.formatQty(n)}` });
      });
      await store.addRows('StockPurchases', rows);
      T.toast(`Added ${rows.length} element purchase${rows.length === 1 ? '' : 's'} for ${T.formatQty(n)} × ${p.Name}`);
      return rows[0].PurchaseID;
    },
    summary(d, data, val) {
      const od = val('OrderDate');
      const stat = (label, value, note) => h('div.stat', h('span.stat-label', label), h('span.stat-value', value), note ? h('span.hint', note) : null);
      if (!d.PurchaseID && d.Kind === 'Product') {
        const n = T.num(d.ProductQty);
        const lines = d.ProductID && n > 0 ? productLines(data, d.ProductID, n) : [];
        if (!lines.length) return null;
        let total = 0;
        const rows = lines.map(l => {
          const s = T.chooseSource(data.sourcesByElement.get(l.ElementID), d.SourceID, l.Qty, data.landedAt);
          const c = s ? T.purchaseCost({ SourceID: s.SourceID, Qty: l.Qty, OrderDate: od }, data.ctx) : null;
          if (c && c.total) total += c.total;
          const below = c && c.brk && (data.breaks.get(s.SourceID) || [])[0].MinQty > l.Qty;
          return h('tr', h('td', elName(data, l.ElementID)), h('td.num', T.formatQty(l.Qty)), h('td', s ? data.supplierOf(s) : '—'),
            h('td', c && c.brk ? T.breakText(c.brk, s.Currency || data.base) : '—', below ? h('span.badge.warn', ' below minimum') : null),
            h('td.num', c ? T.formatMoney(c.total, 2, 'GBP') : '—'), h('td', c ? T.formatDate(c.delivery) : ''));
        });
        return h('section.card', h('h3', 'What will be bought'),
          h('div.table-wrap', h('table.data.left-text', h('thead', h('tr', ['Element', 'Qty', 'Supplier', 'Price break', 'Landed £', 'Due'].map(x => h('th', x)))), h('tbody', rows))),
          h('div.stats', stat('Total landed cost', T.formatMoney(total, 2, 'GBP'), 'In GBP at today’s rates, with any import duty')));
      }
      const s = currentSource(d, data), q = val('Qty');
      if (!s || q === null) return null;
      const c = T.purchaseCost({ SourceID: s.SourceID, Qty: q, UnitCost: val('UnitCost'), OrderDate: od, DeliveryDate: val('DeliveryDate') }, data.ctx);
      const first = (data.breaks.get(s.SourceID) || [])[0];
      const atFirst = first ? data.landedAt(s, 0, od) * q : null;
      return h('section.card', h('h3', 'Cost'),
        first && q < first.MinQty ? h('p.notice.small', `Below ${data.supplierOf(s)}’s minimum order of ${T.formatQty(first.MinQty)}.`) : null,
        h('div.stats',
          stat('Supplier', data.supplierOf(s), `${T.num(s.LeadTime) || 0} days lead time`),
          stat('Unit cost', c.unit === null ? '—' : T.formatMoney(c.unit, 4, s.Currency || data.base), val('UnitCost') !== null ? 'Entered' : (c.brk ? 'Price break ' + T.breakText(c.brk, s.Currency || data.base) : '')),
          stat('Landed per unit', c.landed === null ? '—' : T.formatMoney(c.landed, 4, 'GBP'), 'GBP, with any import duty'),
          stat('Total', c.total === null ? '—' : T.formatMoney(c.total, 2, 'GBP'), atFirst !== null && c.total !== null && atFirst - c.total > 0.005 ? `Saves ${T.formatMoney(atFirst - c.total, 2, 'GBP')} against the first break` : null),
          stat('Due', T.formatDate(c.delivery))));
    },
    onDuplicate: copy => { copy.PurchaseID = null; }
  });
  /** the source a purchase draft uses: its own, or the one its rule picks */
  function currentSource(d, data) {
    if (!d.ElementID) return null;
    const q = num(d.Qty) || 0;
    return T.chooseSource(data.sourcesByElement.get(d.ElementID), d.SourceID || '@worst', q, (s, qty) => data.landedAt(s, qty, T.isoToSerial(d.OrderDate)));
  }

  // ======================================================================= Opening stock
  const opening = T.recordView({
    table: 'OpeningStock', key: 'OpeningID', idFmt: T.IDS.openingStock, noun: 'opening stock line', listLabel: 'Opening stock',
    tables: BASE_TABLES, ensure, duplicate: false,
    searchPlaceholder: 'Search elements',
    emptyText: 'Each element’s stock at the plan start. Choose a line, or add one with + New.',
    prepare(data) { prepareStock(data); data.currencies = [...new Set([data.base, ...data.Fx.rows.map(r => r.Currency).filter(Boolean)])]; },
    searchText: (r, data) => [r.OpeningID, elName(data, r.ElementID), r.Note].join(' '),
    sort: (a, b, data) => elName(data, a.ElementID).localeCompare(elName(data, b.ElementID)),
    item: (r, data) => ({ title: elName(data, r.ElementID), sub: `${r.OpeningID} · ${T.formatQty(r.Qty)} units${num(r.UnitCost) !== null ? ' at ' + T.formatMoney(r.UnitCost, 4, r.Currency || data.base) : ' at today’s cost'}`,
      badge: T.formatMoney((T.num(r.Qty) || 0) * (num(r.UnitCost) !== null ? T.num(r.UnitCost) * data.rateOf(r.Currency || data.base) : data.ctx.openingCost(r.ElementID)), 0, 'GBP') }),
    countNote: (rows, data) => T.formatMoney(rows.reduce((s, r) => s + (T.num(r.Qty) || 0) * (num(r.UnitCost) !== null ? T.num(r.UnitCost) * data.rateOf(r.Currency || data.base) : data.ctx.openingCost(r.ElementID)), 0), 0, 'GBP') + ' at cost',
    defaults: data => ({ Currency: data.base }),
    fields: [
      { k: 'ElementID', label: 'Element', kind: 'select', required: true, span: true, rerender: true, options: data => data.elements.map(e => [e.ElementID, `${e.Name} (${e.Type || 'no type'})`]) },
      { k: 'Qty', label: 'Quantity', kind: 'number', required: true, affix: 'units' },
      { k: 'UnitCost', label: 'Unit cost', kind: 'money', currencyKey: 'Currency',
        hint: (d, data) => (d.ElementID ? `Blank = today’s worst-case cost, ${T.formatMoney(data.ctx.openingCost(d.ElementID), 4, 'GBP')} (landed)` : 'Blank = today’s worst-case cost') },
      { k: 'Currency', label: 'Currency', kind: 'select', required: true, rerender: true, options: data => data.currencies.map(c => [c, c]) },
      { k: 'Note', label: 'Note', kind: 'text', span: true }
    ],
    heading: (d, data, isNew) => (isNew ? 'New opening stock' : elName(data, d.ElementID)),
    validate(d, data, errors, val) {
      const q = val('Qty'); if (q !== null && q <= 0) errors.Qty = 'More than 0';
      if (d.ElementID && data.rows.some(r => r.ElementID === d.ElementID && r.OpeningID !== d.OpeningID)) errors.ElementID = 'This element already has an opening stock line';
    }
  });

  // ======================================================================= Rules (replenishment)
  const ruleTarget = (r, data) => (r.ElementID ? elName(data, r.ElementID) : r.ProductID ? T.productLabel(data.productById.get(r.ProductID)) || r.ProductID : '');
  const ruleText = (r, data) => {
    const per = r.ProductID && !r.ElementID ? ' products' : '';
    const how = r.Method === 'Minimum level' ? `Keep at least ${T.formatQty(r.MinLevel)}${per}`
      : r.Method === 'Cover' ? `Cover ${T.formatQty(r.CoverMonths)} month${Number(r.CoverMonths) === 1 ? '' : 's'} of sales${T.num(r.BufferPct) ? ' + ' + T.formatPct(r.BufferPct, 0) : ''}`
        : r.Method === 'Monthly repeat' ? `Buy ${T.formatQty(r.RepeatQty)}${per} a month` : 'No regular buying';
    return `${how} · when short: ${r.Fallback === 'Replenish' ? 'replenish' : 'buy for the order'}`;
  };
  const rules = T.recordView({
    table: 'StockRules', key: 'RuleID', idFmt: T.IDS.stockRule, noun: 'stock rule', listLabel: 'Stock rules',
    tables: BASE_TABLES, ensure, duplicate: false,
    searchPlaceholder: 'Search elements or products',
    emptyText: 'A stock rule keeps an element (or each element of a product) in stock in the Budget and Forecast: Build model plans the purchases. Choose a rule, or add one with + New.',
    prepare: prepareStock,
    searchText: (r, data) => [r.RuleID, ruleTarget(r, data), r.Method, r.Note].join(' '),
    sort: (a, b, data) => ruleTarget(a, data).localeCompare(ruleTarget(b, data)),
    item: (r, data) => ({ title: ruleTarget(r, data), sub: `${r.RuleID} · ${ruleText(r, data)}`, badge: !r.Scenario || r.Scenario === 'All' ? 'Plans' : r.Scenario }),
    defaults: () => ({ Kind: 'Element', Method: 'Minimum level', Supplier: '@worst', Fallback: 'Order', Scenario: 'All' }),
    sections: [
      { title: 'For', keys: ['Kind', 'ElementID', 'ProductID', 'Scenario'] },
      { title: 'Keep in stock', keys: ['Method', 'MinLevel', 'CoverMonths', 'BufferPct', 'RepeatQty', 'Supplier'] },
      { title: 'When an order is short', keys: ['Fallback', 'Note'] }
    ],
    fields: [
      { k: 'Kind', label: 'Rule for', kind: 'select', virtual: true, required: true, rerender: true, show: d => !d.RuleID,
        options: () => [['Element', 'An element'], ['Product', 'A product (each of its elements)']] },
      { k: 'ElementID', label: 'Element', kind: 'select', rerender: true, span: true, show: d => (d.RuleID ? !!d.ElementID : d.Kind !== 'Product'),
        options: data => data.elements.map(e => [e.ElementID, `${e.Name} (${e.Type || 'no type'})`]) },
      { k: 'ProductID', label: 'Product', kind: 'select', rerender: true, span: true, show: d => (d.RuleID ? !d.ElementID && !!d.ProductID : d.Kind === 'Product'),
        options: data => data.products.map(p => [p.ProductID, T.productLabel(p)]), hint: 'The rule applies to each of its elements, in the quantities one product needs. Stock is held by element, so an element shared with other products is kept for their sales too. An element’s own rule comes first.' },
      { k: 'Scenario', label: 'Plans', kind: 'select', required: true, options: () => [['All', 'Budget and Forecast'], ['Budget', 'Budget only'], ['Forecast', 'Forecast only']],
        hint: 'Actuals never plan purchases' },
      { k: 'Method', label: 'Method', kind: 'select', required: true, rerender: true, span: true, options: () => T.STOCK_METHODS },
      { k: 'MinLevel', label: 'Minimum level', kind: 'number', min: 0, affix: 'units', show: d => d.Method === 'Minimum level',
        hint: d => `Reviewed on the 1st of each month: when the stock expected by the time a purchase could arrive is below this, buy back up to it${d.Kind === 'Product' || (d.RuleID && !d.ElementID) ? ' (in products)' : ''}` },
      { k: 'CoverMonths', label: 'Months of cover', kind: 'number', int: true, min: 1, affix: 'months', show: d => d.Method === 'Cover',
        hint: 'Reviewed monthly: keep enough stock for this many months of Budget or Forecast sales after the purchase arrives' },
      { k: 'BufferPct', label: 'Buffer', kind: 'pct', min: 0, show: d => d.Method === 'Cover', hint: 'Extra on top of the sales covered' },
      { k: 'RepeatQty', label: 'Quantity each month', kind: 'number', min: 0, affix: 'units', show: d => d.Method === 'Monthly repeat',
        hint: d => `Ordered on the 1st of every month of the plan${d.Kind === 'Product' || (d.RuleID && !d.ElementID) ? ' (in products)' : ''}` },
      { k: 'Supplier', label: 'Supplier', kind: 'select', required: true, span: true,
        options: (data, d) => [...T.SOURCE_RULES, ...(d.ElementID && (d.RuleID || d.Kind !== 'Product') ? (data.sourcesByElement.get(d.ElementID) || []).map(s => [s.SourceID, sourceText(data, s)]) : [])],
        hint: 'Each purchase is at least the supplier’s minimum order (its first price break), and costs the price break its quantity reaches' },
      { k: 'Fallback', label: 'If an order needs more than is in stock', kind: 'select', required: true, span: true, options: () => T.STOCK_FALLBACKS,
        hint: 'For orders whose Supply is “From stock first”. Replenish: a purchase is planned to arrive by the shipment date (Budget and Forecast).' },
      { k: 'Note', label: 'Note', kind: 'text', span: true }
    ],
    heading: (d, data, isNew) => (isNew ? 'New stock rule' : ruleTarget(d, data) || d.RuleID),
    validate(d, data, errors, val) {
      const isProduct = d.RuleID ? !d.ElementID : d.Kind === 'Product';
      if (isProduct && !d.ProductID) errors.ProductID = 'Choose a product';
      if (!isProduct && !d.ElementID) errors.ElementID = 'Choose an element';
      const need = { 'Minimum level': 'MinLevel', Cover: 'CoverMonths', 'Monthly repeat': 'RepeatQty' }[d.Method];
      if (need && val(need) === null) errors[need] = errors[need] || 'Required';
      const overlap = s => !s || s === 'All';
      const clash = data.rows.find(r => r.RuleID !== d.RuleID && (isProduct ? r.ProductID === d.ProductID && !r.ElementID : r.ElementID === d.ElementID) && (overlap(r.Scenario) || overlap(d.Scenario) || r.Scenario === d.Scenario));
      if (clash) errors[isProduct ? 'ProductID' : 'ElementID'] = `${clash.RuleID} already covers it for these plans`;
    },
    finalize(values, d) { if (d.Kind === 'Product' && !d.RuleID) values.ElementID = null; else if (!d.RuleID) values.ProductID = null; }
  });

  // ======================================================================= Planned (worked out as Build model would)
  const plannedView = {
    async mount(root, store) {
      await ensure(store);
      let data, plan = null, supply = [], scenario = 'Budget';
      async function load() {
        data = await store.loadTables(BASE_TABLES);
        data.base = (await store.readValues(['ReportingCurrency'])).ReportingCurrency || 'GBP';
        prepareStock(data);
      }
      const bar = h('div.toolbar.stock-bar'), body = h('div');
      root.replaceChildren(bar, body);
      async function work() {
        body.replaceChildren(h('p.loading', 'Working out the plan… (the same as Build model, without writing anything)'));
        await new Promise(r => setTimeout(r, 30));
        try {
          const inputs = await T.readModelInputs(store);
          const res = T.buildLedger(inputs);
          plan = res.planned || [];
          supply = res.supply || [];
          await load(); render();
        } catch (e) { body.replaceChildren(h('p.status.bad', 'Couldn’t work it out: ' + (e.message || e))); }
      }
      async function firm(p) {
        const s = data.sourceById.get(p.SourceID);
        try {
          const id = T.nextId(data.StockPurchases.rows.map(r => r.PurchaseID), T.IDS.stockPurchase.prefix, T.IDS.stockPurchase.width);
          await store.addRows('StockPurchases', [{ PurchaseID: id, Scenario: p.Scenario, Version: p.Version, Status: 'Ordered', OrderDate: p.OrderDate, ElementID: p.ElementID,
            SourceID: p.SourceID, Qty: p.Qty, UnitCost: null, Currency: s ? s.Currency || data.base : data.base, DeliveryDate: p.DeliveryDate, ProductID: null,
            Ref: p.Ref ? `From ${p.Ref}` : 'Planned', Note: p.Note || null }]);
          T.toast(`Firmed up as ${id}: it’s now a stock purchase you can edit`);
          await work();
        } catch (e) { T.toast('Couldn’t firm it up: ' + (e.message || e), 'bad'); }
      }
      function render() {
        bar.replaceChildren(
          h('div.segmented', ['Budget', 'Forecast'].map(s => h('button', { class: scenario === s ? 'on' : null, onclick: () => { scenario = s; render(); } }, s))),
          h('button.small', { onclick: work }, plan ? 'Work it out again' : 'Work out planned purchases'),
          h('span.spacer'));
        if (!plan) { body.replaceChildren(h('p.hint', 'The stock rules, and orders whose Supply is “From stock, replenishing if short”, plan purchases each time the model is built. Click Work out planned purchases to see them here, with what happened to each of those orders, and Firm up any you want to place (it becomes an ordinary stock purchase).')); return; }
        // orders whose Supply is "Stock": this scenario's, plus any that can't be planned (Actual, no scenario)
        const qty = v => T.formatQty(Math.round(v * 100) / 100);
        const sup = supply.filter(x => x.scenario === scenario || !['Budget', 'Forecast'].includes(x.scenario))
          .sort((a, b) => (a.shipment || 0) - (b.shipment || 0) || String(a.id).localeCompare(String(b.id)));
        const outcome = x => {
          if (x.reasons.length) return x.reasons.join('. ');
          if (!x.units) return 'Not in the stock calculation';
          const parts = [];
          if (x.fromStock > 1e-9) parts.push(`${qty(x.fromStock)} from stock`);
          if (x.planned > 1e-9) parts.push(`${qty(x.planned)} from planned purchases`);
          if (x.short > 1e-9) parts.push(`${qty(x.short)} bought for the order`);
          return parts.join(', ') || '—';
        };
        const supplyCard = sup.length ? h('section.card',
          h('h3', `Orders supplied from stock`, h('span.muted.small', ` · ${sup.length} with Supply “From stock, replenishing if short”`)),
          h('div.table-wrap', h('table.data.left-text.wrap', h('thead', h('tr', ['Order', 'Ships', 'What happened (element units)'].map(x => h('th', x)))),
            h('tbody', sup.map(x => h('tr',
              h('td', h('strong', x.id), h('div.muted.small', [x.product, x.version || x.scenario].filter(Boolean).join(' · '))),
              h('td', x.shipment ? T.formatDate(x.shipment) : ''),
              h('td', { class: x.reasons.length ? 'warn-text' : null }, outcome(x))))))),
          h('p.hint', 'Element units: the order’s quantity × the elements one product needs, over all its repeats. Planned purchases are rounded up to the supplier’s minimum order, so they can be more than the order needs.')) : null;
        const list = plan.filter(p => p.Scenario === scenario).sort((a, b) => a.OrderDate - b.OrderDate);
        let total = 0;
        const rows = list.map(p => {
          const s = data.sourceById.get(p.SourceID);
          const c = T.purchaseCost(p, data.ctx); total += c.total || 0;
          return h('tr', h('td', T.formatDate(p.OrderDate)), h('td', elName(data, p.ElementID)), h('td.num', T.formatQty(p.Qty)), h('td', data.supplierOf(s)),
            h('td.num', T.formatMoney(c.total, 0, 'GBP')), h('td', T.formatDate(p.DeliveryDate)), h('td', p.Version || 'every version'), h('td', p.Note || ''),
            h('td', h('button.small', { 'data-write': '', onclick: () => firm(p) }, 'Firm up')));
        });
        body.replaceChildren(...[supplyCard, h('section.card',
          h('h3', `${list.length} planned purchase${list.length === 1 ? '' : 's'} in the ${scenario}`, h('span.muted.small', ` · ${T.formatMoney(total, 0, 'GBP')} landed`)),
          list.length ? h('div.table-wrap', h('table.data.left-text', h('thead', h('tr', ['Order by', 'Element', 'Qty', 'Supplier', 'Cost £', 'Due', 'Version', 'Why', ''].map(x => h('th', x)))), h('tbody', rows)))
            : h('p.empty.small', data.StockRules.rows.length || supply.length ? 'Nothing to buy: the stock and purchases you have cover the rules and orders.' : 'Nothing planned: there are no stock rules (add them under Rules) and no orders whose Supply is “From stock, replenishing if short”.'),
          h('p.hint', 'Planned purchases are in the model (cash flow and balance sheet) as soon as Build model runs. Firm one up to keep it whatever the rules or sales do later.'))].filter(Boolean));
      }
      await load(); render();
      return { isDirty: () => false };
    }
  };

  // ======================================================================= Position
  const position = {
    async mount(root, store) {
      await ensure(store);
      let data;
      let scenario = 'Budget', version = '', asOf = today();
      async function load() {
        data = await store.loadTables(BASE_TABLES);
        data.base = (await store.readValues(['ReportingCurrency'])).ReportingCurrency || 'GBP';
        prepareStock(data);
      }
      const bar = h('div.toolbar.stock-bar'), body = h('div');
      root.replaceChildren(bar, body);

      function render() {
        const verOpts = [['', 'Every version'], ...data.versions.map(v => [v, v])];
        bar.replaceChildren(
          h('div.segmented', SCENARIOS.map(s => h('button', { class: scenario === s ? 'on' : null, onclick: () => { scenario = s; render(); } }, s))),
          T.choiceList(verOpts, version, v => { version = v; render(); }, { label: 'Version' }),
          h('label.inline', 'As at ', h('input', { type: 'date', value: T.serialToIso(asOf), onchange: ev => { asOf = T.isoToSerial(ev.target.value) || today(); render(); } })),
          h('span.spacer'));
        const lots = T.stockLots({ StockPurchases: data.StockPurchases.rows, OpeningStock: data.OpeningStock.rows }, scenario, version, data.ctx);
        const pos = T.stockPosition(lots, asOf);
        const els = [...pos.keys()].sort((a, b) => elName(data, a).localeCompare(elName(data, b)));
        let value = 0, onOrderValue = 0;
        for (const [el, r] of pos) { value += r.value; for (const l of lots.get(el)) if (l.kind === 'Purchase' && (l.date === null || l.date > asOf)) onOrderValue += l.qty * l.unitGBP; }
        const stat = (label, v, note) => h('div.stat', h('span.stat-label', label), h('strong.stat-value', v), note ? h('span.hint', note) : null);
        const qtyOf = el => (pos.get(el) || {}).qty || 0;
        const makes = data.products.map(p => ({ p, n: T.canMake(T.productElementQtys(p, data.productById, data.linesByProduct), qtyOf) }))
          .filter(x => x.n > 0).sort((a, b) => b.n - a.n);
        // the products' old OpeningStock column: offer to turn it into element opening stock
        const legacy = data.OpeningStock.rows.length ? [] : data.Products.rows.filter(p => (T.num(p.OpeningStock) || 0) > 0);
        body.replaceChildren(...[
          legacy.length ? h('div.notice', { 'data-write': '' }, `${legacy.length} product${legacy.length === 1 ? ' has' : 's have'} an opening stock on the Products screen. Stock is now held by element. `,
            h('button.link', { onclick: () => convertLegacy(legacy) }, 'Copy it to their elements'), '.') : null,
          h('section.card',
            h('div.stats',
              stat('In stock', T.formatMoney(value, 0, 'GBP'), `At cost on ${T.formatDate(asOf)}`),
              stat('On order', T.formatMoney(onOrderValue, 0, 'GBP'), 'Due after that date'),
              stat('Elements held', String(els.filter(e => pos.get(e).qty > 0).length)),
              stat('Products it can make', String(makes.length))),
            h('p.hint', 'This is the stock you hold and have bought (opening stock and stock purchases), before sales take from it, and without planned purchases. To see what orders take and what is planned, use the Planned tab, or Build model and the Stock dashboard.')),
          h('section.card', h('h3', 'By element'),
            els.length ? h('div.table-wrap', h('table.data.left-text',
              h('thead', h('tr', ['Element', 'Opening', 'Received', 'In stock', 'Value (£)', 'On order', 'Next due'].map(x => h('th', x)))),
              h('tbody', els.map(el => { const r = pos.get(el); return h('tr', h('td', elName(data, el)), h('td.num', T.formatQty(r.opening)), h('td.num', T.formatQty(r.received)),
                h('td.num', h('strong', T.formatQty(r.qty))), h('td.num', T.formatMoney(r.value, 2, 'GBP')), h('td.num', r.onOrder ? T.formatQty(r.onOrder) : ''), h('td', r.next ? T.formatDate(r.next) : '')); }))))
              : h('p.empty.small', `No stock in ${scenario}${version ? ' ' + version : ''}: add opening stock or a purchase.`)),
          makes.length ? h('section.card', h('h3', 'Products the stock can make'),
            h('div.table-wrap', h('table.data.left-text', h('thead', h('tr', h('th', 'Product'), h('th', 'Can make'))),
              h('tbody', makes.slice(0, 50).map(x => h('tr', h('td', T.productLabel(x.p)), h('td.num', T.formatQty(x.n))))))),
            makes.length > 50 ? h('p.hint', `And ${makes.length - 50} more.`) : null) : null].filter(Boolean));
      }

      async function convertLegacy(products) {
        const by = new Map();
        for (const p of products) for (const l of T.productElementQtys(p, data.productById, data.linesByProduct)) if (l.qty > 0) by.set(l.ElementID, (by.get(l.ElementID) || 0) + l.qty * T.num(p.OpeningStock));
        if (!by.size) { T.toast('Those products have no elements to hold the stock', 'bad'); return; }
        if (!(await T.confirm(`Add opening stock for ${by.size} element${by.size === 1 ? '' : 's'}, from the opening stock of ${products.length} product${products.length === 1 ? '' : 's'}? Each is valued at today’s worst-case cost until you enter a cost.`, { title: 'Opening stock', ok: 'Add' }))) return;
        try {
          const ids = [];
          const rows = [...by].map(([el, q]) => { const id = T.nextId(ids, T.IDS.openingStock.prefix, T.IDS.openingStock.width); ids.push(id);
            return { OpeningID: id, ElementID: el, Qty: Math.ceil(q - 1e-9), UnitCost: null, Currency: data.base, Note: 'From the products’ opening stock' }; });
          await store.addRows('OpeningStock', rows);
          T.toast(`Added opening stock for ${rows.length} element${rows.length === 1 ? '' : 's'}`);
          await load(); render();
        } catch (e) { T.toast('Couldn’t add it: ' + (e.message || e), 'bad'); }
      }

      await load(); render();
      return { isDirty: () => false };
    }
  };

  T.screens.stock = T.tabbedScreen([
    { id: 'position', label: 'Position', view: position },
    { id: 'purchases', label: 'Purchases', view: purchases },
    { id: 'rules', label: 'Rules', view: rules },
    { id: 'planned', label: 'Planned', view: plannedView },
    { id: 'opening', label: 'Opening stock', view: opening }
  ]);
})(window.T);

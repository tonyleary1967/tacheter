/* Antic add-in: Stock screen (Trading data). Three views:
 *   Position       what's in stock per element on a date (opening + delivered purchases), what's on order, and the
 *                  products the stock can make
 *   Purchases      stock purchases (StockPurchases), of one element or of a product (one row per element)
 *   Opening stock  each element's stock at the plan start (OpeningStock)
 *   Rules          replenishment rules (StockRules)
 *   Planned        the purchases Build model would plan, and what happened to each order whose Supply is "Stock"
 *   Stock-take     the model's book stock on a date, the quantities counted, and the variance (StockAdjustments, Kind Count)
 *   Adjustments    ± adjustments with a reason (damaged, lost, samples…), and the saved count lines
 * Orders draw on stock in the Ledger (ledger.js), not here. */
window.T = window.T || {};
T.screens = T.screens || {};

(function (T) {
  'use strict';
  const { h } = T;
  const SCENARIOS = ['Budget', 'Forecast', 'Actual'];
  const BASE_TABLES = ['StockPurchases', 'OpeningStock', 'SourcePrices', 'StockRules', 'StockAdjustments', 'ElementTypes', 'ElementSources', 'Elements', 'Products', 'ProductElements',
    'Entities', 'AppliedFx', 'Fx', 'Orders', 'CommercialTerms', 'TermParameters', 'TermTypes', 'EntityContracts', 'DefaultTerms'];
  let vatValues = {};   // the business's VAT settings, read as each view opens
  const ensure = async store => { await T.ensureTermTables(store); await T.ensureStockTables(store); vatValues = await T.readVat(store); };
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
    data.vat = T.vatRules(vatValues, data.Entities.rows);   // VAT that can't be reclaimed is part of the cost
    data.landedAt = (s, qty, date) => { const b = T.breakFor(data.breaks.get(s.SourceID), qty); return b ? T.landedCost(s, rate, data.terms, date ?? today(), b.Cost, data.vat).landed : 0; };
    data.ctx = { sourceById: data.sourceById, breaks: data.breaks, rateOf: rate, terms: data.terms, vat: data.vat, base: data.base,
      // opening stock without a cost of its own: the element's worst-case cost now
      openingCost: el => { const s = T.chooseSource(data.sourcesByElement.get(el), '@worst', 0, data.landedAt); return s ? data.landedAt(s, 0) : 0; } };
    data.elements = data.Elements.rows.filter(e => e.Status !== 'Deleted').sort((a, b) => String(a.Name).localeCompare(String(b.Name)));
    // elements that aren't stock (licence charges, fees) are bought for each order: left out of every stock list
    data.isStocked = T.stockedTest(data.Elements.rows, data.ElementTypes ? data.ElementTypes.rows : []);
    data.stockElements = data.elements.filter(e => data.isStocked(e.ElementID));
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
    for (const l of T.productElementQtys(p, data.productById, data.linesByProduct)) if (l.qty > 0 && data.isStocked(l.ElementID)) by.set(l.ElementID, (by.get(l.ElementID) || 0) + l.qty * n);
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
        options: data => data.stockElements.map(e => [e.ElementID, `${e.Name} (${e.Type || 'no type'})`]),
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
          h('div.stats', stat('Total landed cost', T.formatMoney(total, 2, 'GBP'), 'In GBP at today’s rates, with any import duty and VAT you can’t reclaim')));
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
          stat('Landed per unit', c.landed === null ? '—' : T.formatMoney(c.landed, 4, 'GBP'), 'GBP, with any import duty and VAT you can’t reclaim'),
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
      { k: 'ElementID', label: 'Element', kind: 'select', required: true, span: true, rerender: true, options: data => data.stockElements.map(e => [e.ElementID, `${e.Name} (${e.Type || 'no type'})`]) },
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
    return `${how} · when short: ${r.Fallback === 'Replenish' ? 'replenish' : 'buy for the order'}${T.num(r.LossPct) !== null ? ` · loss ${T.formatPct(r.LossPct, 1)} a year` : ''}`;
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
      { title: 'Keep in stock', keys: ['Method', 'MinLevel', 'CoverMonths', 'BufferPct', 'RepeatQty', 'Supplier', 'LossPct'] },
      { title: 'When an order is short', keys: ['Fallback', 'Note'] }
    ],
    fields: [
      { k: 'Kind', label: 'Rule for', kind: 'select', virtual: true, required: true, rerender: true, show: d => !d.RuleID,
        options: () => [['Element', 'An element'], ['Product', 'A product (each of its elements)']] },
      { k: 'ElementID', label: 'Element', kind: 'select', rerender: true, span: true, show: d => (d.RuleID ? !!d.ElementID : d.Kind !== 'Product'),
        options: data => data.stockElements.map(e => [e.ElementID, `${e.Name} (${e.Type || 'no type'})`]) },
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
      { k: 'LossPct', label: 'Planned loss a year', kind: 'pct', min: 0,
        hint: 'Optional: the share of this stock lost in a year (damage, theft, waste), written off at each month end in the plans. Blank = the business parameter Stock loss (planned).' },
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

  // ======================================================================= Adjustments (StockAdjustments)
  const isCount = a => /^count/i.test(String(a.Kind || ''));
  const scopeText = s => (T.ADJUST_SCENARIOS.find(x => x[0] === (s || 'Actual and Forecast')) || [s, s])[0];
  const adjustments = T.recordView({
    table: 'StockAdjustments', key: 'AdjustmentID', idFmt: T.IDS.stockAdjustment, noun: 'stock adjustment', listLabel: 'Stock adjustments',
    tables: BASE_TABLES, ensure,
    searchPlaceholder: 'Search element, reason or note',
    emptyText: 'An adjustment adds or removes stock with a reason: damaged, lost or stolen, written off, samples, or found. It’s booked at cost as “Stock adjustments” under Cost of sales when the model is built. Stock-take lines (saved from the Stock-take tab) are listed here too. Choose one, or add one with + New.',
    prepare(data) { prepareStock(data); data.currencies = [...new Set([data.base, ...data.Fx.rows.map(r => r.Currency).filter(Boolean)])]; },
    filters: [
      { id: 'kind', kind: 'segmented', all: 'All', options: () => [['Adjust', 'Adjustments'], ['Count', 'Stock-take lines']], test: (r, v) => (v === 'Count') === isCount(r) }
    ],
    searchText: (r, data) => [r.AdjustmentID, elName(data, r.ElementID), r.Reason, r.CountRef, r.Note].join(' '),
    sort: (a, b) => (Number(b.Date) || 0) - (Number(a.Date) || 0) || String(b.AdjustmentID).localeCompare(String(a.AdjustmentID)),
    item: (r, data) => (isCount(r)
      ? { title: `${elName(data, r.ElementID)}: counted ${T.formatQty(r.CountedQty)}`, sub: `${r.AdjustmentID} · ${T.formatDate(r.Date)} · ${r.CountRef || 'stock-take'}${T.num(r.BookQty) !== null ? ` · book was ${T.formatQty(r.BookQty)}` : ''}`, badge: 'Count', badgeClass: 'type' }
      : { title: `${elName(data, r.ElementID)} ${T.num(r.Qty) > 0 ? '+' : ''}${T.formatQty(r.Qty)}`, sub: `${r.AdjustmentID} · ${T.formatDate(r.Date)} · ${r.Reason || 'Other'}${r.Note ? ' · ' + r.Note : ''}`,
        badge: T.num(r.Qty) > 0 ? 'Gain' : 'Loss', badgeClass: T.num(r.Qty) > 0 ? 'customer' : 'warn' }),
    defaults: data => ({ Kind: 'Adjust', Date: today(), Reason: 'Damaged', Scenario: 'Actual and Forecast', Currency: data.base }),
    sections: [
      { title: 'What', keys: ['Kind', 'ElementID', 'Qty', 'CountedQty', 'Reason', 'UnitCost', 'Currency'] },
      { title: 'When and where', keys: ['Date', 'Scenario', 'Version', 'CountRef', 'Note'] }
    ],
    fields: [
      { k: 'Kind', label: 'Kind', kind: 'select', required: true, rerender: true, readonly: d => !!d.AdjustmentID,
        options: () => [['Adjust', 'Adjustment (add or remove units)'], ['Count', 'Stock-take line (the quantity counted)']],
        hint: d => (isCount(d) ? 'Usually entered on the Stock-take tab, which shows the book stock beside it' : null) },
      { k: 'ElementID', label: 'Element', kind: 'select', required: true, span: true, rerender: true, options: data => data.stockElements.map(e => [e.ElementID, `${e.Name} (${e.Type || 'no type'})`]) },
      { k: 'Qty', label: 'Units', kind: 'number', affix: 'units', show: d => !isCount(d), hint: 'Negative removes stock (a loss); positive adds it (found)' },
      { k: 'CountedQty', label: 'Counted', kind: 'number', min: 0, affix: 'units', show: d => isCount(d), hint: 'What was on the shelf at the close of the date. The model works out the difference from its book stock at each build.' },
      { k: 'Reason', label: 'Reason', kind: 'select', required: true, options: () => T.ADJUST_REASONS.map(x => [x, x]) },
      { k: 'UnitCost', label: 'Unit cost (gains)', kind: 'money', currencyKey: 'Currency',
        hint: 'Only for stock added. Blank = the cost of the latest stock of this element, else its worst-case landed cost. Losses come out of the oldest stock first, at what it cost.' },
      { k: 'Currency', label: 'Currency', kind: 'select', rerender: true, options: data => data.currencies.map(c => [c, c]) },
      { k: 'Date', label: 'Date', kind: 'date', required: true },
      { k: 'Scenario', label: 'Corrects', kind: 'select', required: true, options: () => T.ADJUST_SCENARIOS, hint: 'Which scenarios’ stock it changes. Budget usually stays as it was set.' },
      { k: 'Version', label: 'Version', kind: 'datalist', options: data => data.versions.map(v => [v]), hint: 'Optional: blank is every version' },
      { k: 'CountRef', label: 'Stock-take', kind: 'text', show: d => isCount(d), hint: 'Groups the lines of one stock-take' },
      { k: 'Note', label: 'Note', kind: 'text', span: true }
    ],
    heading: (d, data, isNew) => (isNew ? 'New stock adjustment' : `${elName(data, d.ElementID)} · ${isCount(d) ? 'counted' : d.Reason || 'adjustment'}`),
    validate(d, data, errors, val) {
      if (isCount(d)) { const c = val('CountedQty'); if (c === null) errors.CountedQty = errors.CountedQty || 'Required'; else if (c < 0) errors.CountedQty = '0 or more'; }
      else { const q = val('Qty'); if (q === null) errors.Qty = errors.Qty || 'Required'; else if (q === 0) errors.Qty = 'Not 0'; }
      const u = val('UnitCost'); if (u !== null && u < 0) errors.UnitCost = '0 or more';
    },
    finalize(values, d) {
      if (isCount(values)) { values.Qty = null; if (!values.Reason) values.Reason = 'Stock-take'; }
      else { values.CountedQty = null; values.BookQty = null; }
    }
  });

  // ======================================================================= Stock-take
  // The model's book stock on a date (the same as Build model, leaving out that date's own count), beside the counted
  // quantities. Saving writes one Count line per counted element; the model resets each pool to the count at each build.
  const stockTake = {
    async mount(root, store) {
      await ensure(store);
      let data, date = today(), pool = 'Actual', version = '', scope = 'Actual and Forecast';
      let book = null, results = [], show = 'stock', search = '', by = 'Element', dirty = false, printBook = false;
      let counts = new Map(), prodCounts = new Map();   // element / product -> typed text
      async function load() {
        data = await store.loadTables(BASE_TABLES);
        data.base = (await store.readValues(['ReportingCurrency'])).ReportingCurrency || 'GBP';
        prepareStock(data);
        data.findProduct = T.productFinder(data.Products.rows);
      }
      const refOf = d => 'ST-' + T.serialToIso(d);
      const savedOn = d => data.StockAdjustments.rows.filter(a => isCount(a) && T.num(a.Date) === d);
      function loadSaved() {
        counts = new Map(); prodCounts = new Map();
        const saved = savedOn(date);
        for (const a of saved) counts.set(a.ElementID, String(a.CountedQty ?? ''));
        if (saved.length) { scope = saved[0].Scenario || 'Actual and Forecast'; version = saved[0].Version || ''; }
        dirty = false;
      }
      const bar = h('div.toolbar.stock-bar'), body = h('div');
      root.replaceChildren(bar, body);

      async function work() {
        body.replaceChildren(h('p.loading', 'Working out the book stock… (the same as Build model, without writing anything)'));
        await new Promise(r => setTimeout(r, 30));
        try {
          const inputs = await T.readModelInputs(store);
          // the book stock before this date's own count: its count lines are left out
          const t = Object.assign({}, inputs.tables);
          if (t.StockAdjustments) t.StockAdjustments = { rows: t.StockAdjustments.rows.filter(a => !(isCount(a) && T.num(a.Date) === date)) };
          const res = T.buildLedger({ tables: t, values: inputs.values }, { bookAt: { date, scenario: pool, version } });
          book = res.book ? res.book.items : new Map();
          results = res.adjustments || [];
          render();
        } catch (e) { body.replaceChildren(h('p.status.bad', 'Couldn’t work it out: ' + (e.message || e))); }
      }
      const parse = s => { const t = String(s ?? '').trim(); return t === '' ? null : T.num(t); };
      /** element -> units from the finished products counted */
      function fromProducts() {
        const m = new Map();
        for (const [pid, s] of prodCounts) {
          const n = parse(s); const p = data.productById.get(pid);
          if (!p || !(n > 0)) continue;
          for (const l of T.productElementQtys(p, data.productById, data.linesByProduct)) if (l.qty > 0 && data.isStocked(l.ElementID)) m.set(l.ElementID, (m.get(l.ElementID) || 0) + l.qty * n);
        }
        return m;
      }
      /** the counted quantity of an element (its own count + finished products), or null when it wasn't counted */
      const countedOf = (el, fp) => { const own = parse(counts.get(el)), p = fp.get(el); return own === null && !p ? null : (own || 0) + (p || 0); };
      const bookOf = el => (book && book.get(el)) || { qty: 0, value: 0 };
      const unitOf = el => { const b = bookOf(el); return b.qty > 1e-9 ? b.value / b.qty : data.ctx.openingCost(el); };
      const r2 = v => Math.round(v * 1000) / 1000;

      function totals(fp) {
        let lines = 0, gain = 0, loss = 0, value = 0;
        for (const e of data.stockElements) {
          const c = countedOf(e.ElementID, fp); if (c === null) continue;
          lines++;
          const v = (c - bookOf(e.ElementID).qty) * unitOf(e.ElementID);
          if (v > 0) gain += v; else loss += v;
          value += c * unitOf(e.ElementID);
        }
        return { lines, gain, loss, value };
      }

      async function save() {
        const fp = fromProducts();
        const lines = data.stockElements.map(e => ({ e, c: countedOf(e.ElementID, fp) })).filter(x => x.c !== null);
        if (!lines.length) { T.toast('Type at least one counted quantity first', 'bad'); return; }
        if (lines.some(x => !(x.c >= 0))) { T.toast('Counted quantities must be 0 or more', 'bad'); return; }
        const t = totals(fp), old = savedOn(date);
        const ok = await T.confirm(`Save the stock-take for ${T.formatDate(date)}: ${lines.length} element${lines.length === 1 ? '' : 's'} counted, variance about ${T.formatMoney(t.gain + t.loss, 0, 'GBP')} at cost. It corrects ${scopeText(scope)}${version ? ' (' + version + ')' : ''}.${old.length ? ` It replaces the ${old.length} line${old.length === 1 ? '' : 's'} saved for this date.` : ''}`,
          { title: 'Stock-take', ok: 'Save' });
        if (!ok) return;
        try {
          if (old.length) await store.deleteRows('StockAdjustments', 'AdjustmentID', old.map(a => a.AdjustmentID));
          const ids = data.StockAdjustments.rows.map(a => a.AdjustmentID);
          const rows = lines.map(x => { const id = T.nextId(ids, T.IDS.stockAdjustment.prefix, T.IDS.stockAdjustment.width); ids.push(id);
            return { AdjustmentID: id, Date: date, Kind: 'Count', ElementID: x.e.ElementID, CountedQty: r2(x.c), Qty: null, Reason: 'Stock-take', Scenario: scope, Version: version || null,
              UnitCost: null, Currency: null, BookQty: r2(bookOf(x.e.ElementID).qty), CountRef: refOf(date), Note: fp.get(x.e.ElementID) ? `Includes ${T.formatQty(r2(fp.get(x.e.ElementID)))} in finished products` : null }; });
          await store.addRows('StockAdjustments', rows);
          T.toast(`Saved stock-take ${refOf(date)}: ${rows.length} line${rows.length === 1 ? '' : 's'}. Build model to put it in the reports.`);
          await load(); loadSaved(); render();
        } catch (e) { T.toast('Couldn’t save it: ' + (e.message || e), 'bad'); }
      }

      async function remove(ref, rows) {
        if (!(await T.confirm(`Delete stock-take ${ref} (${rows.length} line${rows.length === 1 ? '' : 's'})? The model goes back to its book stock for that date.`, { title: 'Delete stock-take', ok: 'Delete' }))) return;
        try {
          await store.deleteRows('StockAdjustments', 'AdjustmentID', rows.map(a => a.AdjustmentID));
          T.toast(`Deleted ${ref}`);
          await load(); loadSaved(); if (book) await work(); else render();
        } catch (e) { T.toast('Couldn’t delete it: ' + (e.message || e), 'bad'); }
      }

      function pasteCounts(text) {
        const byName = new Map();
        for (const e of data.stockElements) { byName.set(String(e.Name).trim().toLowerCase(), e.ElementID); byName.set(String(e.ElementID).toLowerCase(), e.ElementID); }
        let n = 0; const missed = [];
        for (const line of String(text).split(/\r?\n/)) {
          const parts = line.split(/\t|;|,(?=\s*[-\d.]+\s*$)/).map(s => s.trim()).filter(Boolean);
          if (parts.length < 2) continue;
          const q = T.num(parts[parts.length - 1]), key = parts.slice(0, -1).join(' ').toLowerCase();
          if (q === null) continue;
          const el = byName.get(key);
          if (el) { counts.set(el, String(q)); n++; continue; }
          const p = data.findProduct.get(key);
          if (p) { prodCounts.set(p.ProductID, String(q)); n++; continue; }
          missed.push(parts.slice(0, -1).join(' '));
        }
        if (n) dirty = true;
        T.toast(`${n} count${n === 1 ? '' : 's'} filled in${missed.length ? `; not found: ${missed.slice(0, 5).join(', ')}${missed.length > 5 ? '…' : ''}` : ''}`, missed.length ? 'bad' : undefined);
        render();
      }

      function countSheet() {
        const els = visibleElements(fromProducts());
        const cols = [['Element', e => e.Name], ['Type', e => e.Type || '']];
        if (printBook) cols.push(['Book', e => T.formatQty(r2(bookOf(e.ElementID).qty))]);
        cols.push(['Counted', () => ''], ['Note', () => '']);
        return { title: 'Stock-take count sheet', subtitle: `${T.formatDate(date)} · ${pool}${version ? ' ' + version : ''}`,
          meta: [`${els.length} element${els.length === 1 ? '' : 's'}`, 'Count what is on the shelf at the close of the day'], blocks: [T.listBlock(els, cols)] };
      }

      function visibleElements(fp) {
        const q = search.trim().toLowerCase();
        return data.stockElements.filter(e => (show === 'all' || bookOf(e.ElementID).qty > 1e-9 || countedOf(e.ElementID, fp) !== null) &&
          (!q || `${e.Name} ${e.Type || ''} ${e.ElementID}`.toLowerCase().includes(q)));
      }

      function render() {
        const verOpts = [['', 'Every version'], ...data.versions.map(v => [v, v])];
        bar.replaceChildren(
          h('label.inline', 'Count date ', h('input', { type: 'date', value: T.serialToIso(date), onchange: ev => { date = T.isoToSerial(ev.target.value) || today(); loadSaved(); book = null; render(); } })),
          h('div.segmented', SCENARIOS.map(s => h('button', { class: pool === s ? 'on' : null, title: 'The book stock shown is this scenario’s', onclick: () => { pool = s; book = null; render(); } }, s))),
          T.choiceList(verOpts, version, v => { version = v; book = null; render(); }, { label: 'Version' }),
          h('button.small', { onclick: work }, book ? 'Work it out again' : 'Work out book stock'),
          h('span.spacer'));
        // saved stock-takes, newest first, with the variance the model now gives them (in the pool shown)
        const groups = new Map();
        for (const a of data.StockAdjustments.rows.filter(isCount)) { const k = a.CountRef || refOf(T.num(a.Date)); if (!groups.has(k)) groups.set(k, []); groups.get(k).push(a); }
        const history = [...groups].sort((a, b) => (T.num(b[1][0].Date) || 0) - (T.num(a[1][0].Date) || 0));
        const bookWas = new Map(data.StockAdjustments.rows.map(a => [a.AdjustmentID, T.num(a.BookQty)]));
        const historyCard = history.length ? h('section.card', h('h3', 'Saved stock-takes'),
          h('div.table-wrap', h('table.data.left-text.wrap', h('thead', h('tr', ['Stock-take', 'Lines', 'Corrects', book ? `Variance now (${pool})` : 'Variance', ''].map(x => h('th', x)))),
            h('tbody', history.map(([ref, rows]) => {
              const res = results.filter(x => rows.some(a => a.AdjustmentID === x.id) && x.scenario === pool && (!version || x.version === version));
              const moved = res.some(x => bookWas.get(x.id) !== null && bookWas.get(x.id) !== undefined && Math.abs(x.book - bookWas.get(x.id)) > 0.0005);
              const d = T.num(rows[0].Date);
              const variance = !book ? 'Work out book stock to see it'
                : d === date ? 'Shown below'
                  : res.length ? T.formatMoney(res.reduce((s, x) => s + x.gbp, 0), 0, 'GBP') + (moved ? ' · the book stock has changed since it was counted' : '') : `Doesn’t correct ${pool}`;
              return h('tr', h('td', h('strong', ref), h('div.muted.small', T.formatDate(d))), h('td.num', String(rows.length)), h('td', scopeText(rows[0].Scenario) + (rows[0].Version ? ' · ' + rows[0].Version : '')),
                h('td', { class: moved ? 'warn-text' : null }, variance),
                h('td', h('button.small', { onclick: async () => { date = d; loadSaved(); await work(); } }, 'Open'), ' ', h('button.small.danger', { onclick: () => remove(ref, rows) }, 'Delete')));
            })))),
          h('p.hint', 'A count holds the stock to what was counted, so if purchases or orders before it change later, the variance changes and the stock after it doesn’t.')) : null;

        if (!book) {
          body.replaceChildren(...[h('section.card', h('h3', `Stock-take on ${T.formatDate(date)}`),
            h('p.hint', 'Choose the count date and the scenario whose book stock you want to compare with (usually Actual), then click Work out book stock. You can print a count sheet, type or paste the counted quantities, and save. The model then resets the stock to what was counted, and books the difference at cost as “Stock adjustments” under Cost of sales.'),
            savedOn(date).length ? h('p.notice.small', `A stock-take is saved for this date (${savedOn(date).length} lines): its counts are filled in when you work out the book stock.`) : null),
          historyCard].filter(Boolean));
          return;
        }
        const fp = fromProducts();
        const els = visibleElements(fp);
        const t = totals(fp);
        const stat = (label, v, note) => h('div.stat', h('span.stat-label', label), h('strong.stat-value', v), note ? h('span.hint', note) : null);
        const totalsBox = h('div.stats');
        const fillTotals = () => { const x = totals(fromProducts()); totalsBox.replaceChildren(
          stat('Counted', `${x.lines} element${x.lines === 1 ? '' : 's'}`),
          stat('Stock lost', T.formatMoney(x.loss, 0, 'GBP'), 'At cost (estimate)'),
          stat('Stock found', T.formatMoney(x.gain, 0, 'GBP'), 'At cost (estimate)'),
          stat('Net variance', T.formatMoney(x.gain + x.loss, 0, 'GBP'))); };
        fillTotals();
        const rowFor = e => {
          const b = bookOf(e.ElementID), u = unitOf(e.ElementID);
          const varQ = h('td.num'), varV = h('td.num');
          const upd = () => {
            const c = countedOf(e.ElementID, fromProducts());
            const dq = c === null ? null : c - b.qty;
            varQ.textContent = dq === null || Math.abs(dq) < 0.0005 ? (c === null ? '' : '0') : (dq > 0 ? '+' : '') + T.formatQty(r2(dq));
            varV.textContent = dq === null || Math.abs(dq) < 0.0005 ? '' : T.formatMoney(dq * u, 2, 'GBP');
            varQ.className = varV.className = 'num' + (dq < -0.0005 ? ' warn-text' : '');
          };
          const fromP = fp.get(e.ElementID);
          const inp = h('input.count-input', { type: 'text', inputmode: 'decimal', value: counts.get(e.ElementID) || '', placeholder: fromP ? '0' : '', 'data-write': '',
            oninput: ev => { counts.set(e.ElementID, ev.target.value); dirty = true; upd(); fillTotals(); } });
          upd();
          return h('tr', h('td', e.Name, h('div.muted.small', [e.Type, `${T.formatMoney(u, 4, 'GBP')} each`].filter(Boolean).join(' · '))), h('td.num', T.formatQty(r2(b.qty))),
            h('td', inp, fromP ? h('div.muted.small', `+ ${T.formatQty(r2(fromP))} in products`) : null), varQ, varV);
        };
        const productRows = () => {
          const q = search.trim().toLowerCase();
          const list = data.products.filter(p => T.productElementQtys(p, data.productById, data.linesByProduct).some(l => l.qty > 0 && data.isStocked(l.ElementID)) && (!q || T.productLabel(p).toLowerCase().includes(q)));
          return list.slice(0, 200).map(p => h('tr', h('td', T.productLabel(p)),
            h('td', h('input.count-input', { type: 'text', inputmode: 'decimal', value: prodCounts.get(p.ProductID) || '', 'data-write': '',
              oninput: ev => { prodCounts.set(p.ProductID, ev.target.value); dirty = true; fillTotals(); } })),
            h('td.muted.small', T.productElementQtys(p, data.productById, data.linesByProduct).filter(l => l.qty > 0 && data.isStocked(l.ElementID)).map(l => `${T.formatQty(l.qty)} × ${elName(data, l.ElementID)}`).join(', '))));
        };
        const searchBox = h('input', { type: 'search', placeholder: by === 'Element' ? 'Search elements' : 'Search products', value: search,
          onchange: ev => { search = ev.target.value; render(); } });
        const pasteBox = h('textarea', { rows: 4, placeholder: 'Card stock A4\t1200\nFLT-001\t45' });
        body.replaceChildren(...[
          h('section.card',
            h('div.detail-head', h('h3', `Stock-take on ${T.formatDate(date)}`, h('span.muted.small', ` · book stock in ${pool}${version ? ' ' + version : ''}`)), h('span.spacer'),
              T.outputButton(countSheet, { label: '🖨 Count sheet', title: 'Print a count sheet for the elements listed' })),
            totalsBox,
            h('div.toolbar.wrap-bar',
              h('label.inline.scope-pick', 'Corrects ', T.choiceList(T.ADJUST_SCENARIOS, scope, v => { scope = v; dirty = true; }, { label: 'Corrects' })),
              h('label.inline', h('input', { type: 'checkbox', checked: printBook, onchange: ev => { printBook = ev.target.checked; } }), ' Book quantities on the count sheet'),
              h('span.spacer'),
              h('button.primary', { 'data-write': '', onclick: save }, savedOn(date).length ? 'Save changes' : 'Save stock-take')),
            h('p.hint', 'Book stock is what the model says was there at the close of the date: opening stock and purchases delivered, less what orders shipped, with earlier stock-takes and adjustments. Blank lines aren’t counted and keep their book figure. The variance is valued at the book cost here; the model takes losses from the oldest stock first.')),
          h('section.card',
            h('div.segmented', ['Element', 'Product'].map(x => h('button', { class: by === x ? 'on' : null, onclick: () => { by = x; search = ''; render(); } }, x === 'Element' ? 'Count elements' : 'Count finished products'))),
            h('div.toolbar.wrap-bar',
              searchBox,
              by === 'Element' ? h('div.segmented', [['stock', 'With stock'], ['all', 'All elements']].map(([k, l]) => h('button', { class: show === k ? 'on' : null, onclick: () => { show = k; render(); } }, l))) : null,
              h('span.spacer')),
            by === 'Element'
              ? (els.length ? h('div.table-wrap', h('table.data.left-text.count-table', h('thead', h('tr', ['Element', 'Book', 'Counted', 'Variance', '£'].map(x => h('th', x)))), h('tbody', els.map(rowFor))))
                : h('p.empty.small', search ? 'No elements match.' : 'No stock in the book on this date. Choose All elements to count stock the model doesn’t know about.'))
              : h('div', h('p.hint', 'Each finished product counted adds its elements to their counts (the quantity × what one product needs). Count any loose elements as well under Count elements: an element with products counted and no loose count is taken as having none loose.'),
                h('div.table-wrap', h('table.data.left-text.count-table', h('thead', h('tr', ['Product', 'Counted', 'Made of'].map(x => h('th', x)))), h('tbody', productRows())))),
            h('details', { 'data-write': '' }, h('summary', 'Paste counts from a spreadsheet or scanner list'),
              h('p.hint', 'One line each: an element name (or a product SKU or name), then the quantity, separated by a tab, a semicolon or a comma.'),
              pasteBox, h('div', h('button.small', { onclick: () => pasteCounts(pasteBox.value) }, 'Fill in the counts')))),
          historyCard].filter(Boolean));
      }

      await load(); loadSaved(); render();
      return { isDirty: () => dirty };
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
        const st = rows => rows.filter(r => data.isStocked(r.ElementID));
        const lots = T.stockLots({ StockPurchases: st(data.StockPurchases.rows), OpeningStock: st(data.OpeningStock.rows), StockAdjustments: st(data.StockAdjustments.rows) }, scenario, version, data.ctx);
        const counts = data.StockAdjustments.rows.filter(a => /^count/i.test(String(a.Kind || '')) && T.num(a.Date) && T.num(a.Date) <= asOf && T.adjustIn(a, scenario));
        const pos = T.stockPosition(lots, asOf);
        const els = [...pos.keys()].sort((a, b) => elName(data, a).localeCompare(elName(data, b)));
        let value = 0, onOrderValue = 0;
        for (const [el, r] of pos) { value += r.value; for (const l of lots.get(el)) if (l.kind === 'Purchase' && (l.date === null || l.date > asOf)) onOrderValue += l.qty * l.unitGBP; }
        const stat = (label, v, note) => h('div.stat', h('span.stat-label', label), h('strong.stat-value', v), note ? h('span.hint', note) : null);
        const qtyOf = el => (pos.get(el) || {}).qty || 0;
        const makes = data.products.map(p => ({ p, n: T.canMake(T.productElementQtys(p, data.productById, data.linesByProduct).filter(l => data.isStocked(l.ElementID)), qtyOf) }))
          .filter(x => x.n > 0).sort((a, b) => b.n - a.n);
        // the products' old OpeningStock column: offer to turn it into element opening stock
        const legacy = data.OpeningStock.rows.length ? [] : data.Products.rows.filter(p => (T.num(p.OpeningStock) || 0) > 0);
        // stock rows entered for elements that aren't stocked (a licence, a fee): the model ignores them
        const orphan = [['StockPurchases', 'PurchaseID', 'purchase'], ['OpeningStock', 'OpeningID', 'opening stock line'], ['StockRules', 'RuleID', 'rule'], ['StockAdjustments', 'AdjustmentID', 'adjustment']]
          .map(([tn, key, noun]) => ({ tn, key, noun, rows: data[tn].rows.filter(r => r.ElementID && !data.isStocked(r.ElementID)) })).filter(x => x.rows.length);
        const orphanCount = orphan.reduce((s, x) => s + x.rows.length, 0);
        body.replaceChildren(...[
          orphanCount ? h('div.notice',
            `${orphanCount} stock row${orphanCount === 1 ? ' is' : 's are'} for elements that aren’t stocked (${[...new Set(orphan.flatMap(x => x.rows.map(r => elName(data, r.ElementID))))].slice(0, 5).join(', ')}): `,
            orphan.map(x => `${x.rows.length} ${x.noun}${x.rows.length === 1 ? '' : 's'}`).join(', '),
            '. The model ignores them: these elements are bought for each order when it ships. ',
            h('button.link.danger', { onclick: () => removeOrphans(orphan) }, 'Remove them')) : null,
          legacy.length ? h('div.notice', { 'data-write': '' }, `${legacy.length} product${legacy.length === 1 ? ' has' : 's have'} an opening stock on the Products screen. Stock is now held by element. `,
            h('button.link', { onclick: () => convertLegacy(legacy) }, 'Copy it to their elements'), '.') : null,
          h('section.card',
            h('div.stats',
              stat('In stock', T.formatMoney(value, 0, 'GBP'), `At cost on ${T.formatDate(asOf)}`),
              stat('On order', T.formatMoney(onOrderValue, 0, 'GBP'), 'Due after that date'),
              stat('Elements held', String(els.filter(e => pos.get(e).qty > 0).length)),
              stat('Products it can make', String(makes.length))),
            h('p.hint', 'This is the stock you hold and have bought (opening stock, stock purchases and ± adjustments), before sales take from it, and without planned purchases. To see what orders take and what is planned, use the Planned tab, or Build model and the Stock dashboard.'),
            counts.length ? h('p.hint', `A stock-take on or before this date (${[...new Set(counts.map(a => T.formatDate(a.Date)))].slice(-3).join(', ')}) resets the model’s stock to what was counted. Its effect depends on sales, so it shows in the model and on the Stock-take tab, not here.`) : null),
          h('section.card', h('h3', 'By element'),
            els.length ? h('div.table-wrap', h('table.data.left-text',
              h('thead', h('tr', ['Element', 'Opening', 'Received', 'Adjusted', 'In stock', 'Value (£)', 'On order', 'Next due'].map(x => h('th', x)))),
              h('tbody', els.map(el => { const r = pos.get(el); return h('tr', h('td', elName(data, el)), h('td.num', T.formatQty(r.opening)), h('td.num', T.formatQty(r.received)), h('td.num', r.adjusted ? T.formatQty(r.adjusted) : ''),
                h('td.num', h('strong', T.formatQty(r.qty))), h('td.num', T.formatMoney(r.value, 2, 'GBP')), h('td.num', r.onOrder ? T.formatQty(r.onOrder) : ''), h('td', r.next ? T.formatDate(r.next) : '')); }))))
              : h('p.empty.small', `No stock in ${scenario}${version ? ' ' + version : ''}: add opening stock or a purchase.`)),
          makes.length ? h('section.card', h('h3', 'Products the stock can make'),
            h('div.table-wrap', h('table.data.left-text', h('thead', h('tr', h('th', 'Product'), h('th', 'Can make'))),
              h('tbody', makes.slice(0, 50).map(x => h('tr', h('td', T.productLabel(x.p)), h('td.num', T.formatQty(x.n))))))),
            makes.length > 50 ? h('p.hint', `And ${makes.length - 50} more.`) : null) : null].filter(Boolean));
      }

      async function removeOrphans(groups) {
        const n = groups.reduce((s, x) => s + x.rows.length, 0);
        if (!(await T.confirm(`Delete ${n} stock row${n === 1 ? '' : 's'} for elements that aren’t stocked? ${groups.map(x => `${x.rows.length} ${x.noun}${x.rows.length === 1 ? '' : 's'}`).join(', ')}. This can’t be undone.`, { title: 'Remove stock rows', ok: 'Delete' }))) return;
        try {
          for (const x of groups) await store.deleteRows(x.tn, x.key, x.rows.map(r => r[x.key]));
          T.toast(`Removed ${n} row${n === 1 ? '' : 's'}`);
          await load(); render();
        } catch (e) { T.toast('Couldn’t remove them: ' + (e.message || e), 'bad'); }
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
    { id: 'stocktake', label: 'Stock-take', view: stockTake },
    { id: 'adjustments', label: 'Adjustments', view: adjustments },
    { id: 'opening', label: 'Opening stock', view: opening }
  ]);
})(window.T);

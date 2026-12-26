/* Antic add-in: stock (docs/stock-proposal.md).
 * Stock is held per element. The Stock sheet holds, created by the panel:
 *   StockPurchases  one row per element bought for stock (a product bought for stock becomes one row per element)
 *   OpeningStock    each element's stock at the plan start
 *   SourcePrices    any number of Qty + Cost price breaks per element source
 *   StockRules      replenishment rules;  StockAdjustments  stock-takes (counts) and ± adjustments
 * ElementSources' Q1/CostQ1 (and Q2/Q3) are kept as a copy of a source's first three breaks, so the workbook's
 * cost formulas (CostQ1GBP, LandedQ1GBP, the worst-case source, BaseCost) keep using the first break. */
window.T = window.T || {};

(function (T) {
  'use strict';
  const num = v => (v === null || v === undefined || v === '' || isNaN(v) ? null : Number(v));

  T.STOCK_TABLES = {
    StockPurchases: ['PurchaseID', 'Scenario', 'Version', 'Status', 'OrderDate', 'ElementID', 'SourceID', 'Qty', 'UnitCost', 'Currency', 'DeliveryDate', 'ProductID', 'Ref', 'Note'],
    OpeningStock: ['OpeningID', 'ElementID', 'Qty', 'UnitCost', 'Currency', 'Note'],
    SourcePrices: ['PriceID', 'SourceID', 'MinQty', 'Cost'],
    // replenishment (step 3): an element's rule, or a product's (for each of its elements)
    // LossPct (09/12/2026): the rule's own planned stock loss % a year (blank = the business parameter StockLossPct)
    StockRules: ['RuleID', 'ElementID', 'ProductID', 'Method', 'MinLevel', 'CoverMonths', 'BufferPct', 'RepeatQty', 'Supplier', 'Fallback', 'Scenario', 'Note', 'LossPct'],
    // stock-takes and adjustments (docs/stock-adjustment-proposal.md): Kind Count stores the quantity counted (the
    // variance against the model's book stock is worked out at each build); Kind Adjust is a ± event with a reason
    StockAdjustments: ['AdjustmentID', 'Date', 'Kind', 'ElementID', 'CountedQty', 'Qty', 'Reason', 'Scenario', 'Version', 'UnitCost', 'Currency', 'BookQty', 'CountRef', 'Note']
  };
  T.IDS.stockAdjustment = { prefix: 'SA', width: 4 };
  T.ADJUST_REASONS = ['Stock-take', 'Damaged', 'Lost or stolen', 'Obsolete (write-off)', 'Samples and promotion', 'Found', 'Other'];
  /** Which scenarios a stock-take or adjustment corrects. Blank means Actual and Forecast (Budget stays as set). */
  T.ADJUST_SCENARIOS = [['Actual and Forecast', 'Actual and Forecast (recommended)'], ['Actual', 'Actual only'], ['Forecast', 'Forecast only'], ['Budget', 'Budget only'], ['All', 'Every scenario']];
  T.adjustIn = (a, scenario) => {
    const s = String(a.Scenario || '').trim();
    if (!s || /^actual and forecast$/i.test(s)) return scenario === 'Actual' || scenario === 'Forecast';
    return s === 'All' || s === scenario;
  };
  T.IDS.stockRule = { prefix: 'SR', width: 3 };
  /** Case parameters (Parameter cases screen): switch stock buying off in Budget and Forecast, to compare holding stock with
   *  buying for each order. 1 = as entered (the base), 0 = off. Read by T.buildLedger. */
  T.STOCK_CASE_PARAMS = [
    { ref: 'Stock|Rules', label: 'Stock rules (1 = on, 0 = off)', kind: 'number', group: 'Stock', base: 1 },
    { ref: 'Stock|Purchases', label: 'Stored stock purchases in plans (1 = on, 0 = off)', kind: 'number', group: 'Stock', base: 1 },
    // the business parameter StockLossPct; a case's value replaces it and every rule's own rate (base read by the Cases screen)
    { ref: 'StockLossPct', label: 'Stock loss % a year (replaces every rate)', kind: 'pct', group: 'Stock', base: 0 }
  ];
  T.STOCK_METHODS = [['Minimum level', 'Keep at least a minimum level'], ['Cover', 'Cover months of sales ahead'], ['Monthly repeat', 'Buy a fixed quantity each month'], ['None', 'No regular buying (only what to do when short)']];
  T.STOCK_FALLBACKS = [['Order', 'Buy the shortfall for the order'], ['Replenish', 'Replenish stock in time for the order']];
  T.IDS.stockPurchase = { prefix: 'SP', width: 4 };
  T.IDS.openingStock = { prefix: 'OS', width: 3 };
  T.IDS.sourcePrice = { prefix: 'PB', width: 4 };
  T.STOCK_SCENARIOS = ['Budget', 'Forecast', 'Actual', 'All'];
  T.PURCHASE_STATUSES = ['Ordered', 'Received'];

  /** Creates the Stock sheet and its tables if missing, and copies each source's old Q1–Q3 into SourcePrices once */
  T.ensureStockTables = async function (store) {
    const made = await store.ensureTable('Stock', 'StockPurchases', T.STOCK_TABLES.StockPurchases, 'Stock',
      'Stock purchases (by element), opening stock and supplier price breaks. Edit them in Antic > Stock and Antic > Products.');
    await store.ensureTable('Stock', 'OpeningStock', T.STOCK_TABLES.OpeningStock, null, null, 'Q');
    await store.ensureTable('Stock', 'SourcePrices', T.STOCK_TABLES.SourcePrices, null, null, 'X');
    await store.ensureTable('Stock', 'StockRules', T.STOCK_TABLES.StockRules, null, null, 'AC');
    try { await store.ensureColumns('StockRules', ['LossPct']); } catch (e) { /* view only: the model treats it as blank */ }
    await T.ensureStockedColumns(store);
    await T.repairStretchedStockTables(store);
    const madeAdj = await store.ensureTable('Stock', 'StockAdjustments', T.STOCK_TABLES.StockAdjustments, null, null, 'AP');
    if (madeAdj) { try { await store.formatColumns('StockAdjustments', { Date: 'dd/mm/yyyy' }); } catch (e) { /* cosmetic */ } }
    await T.ensureStockLossName(store);
    if (made) { try { await store.formatColumns('StockPurchases', { OrderDate: 'dd/mm/yyyy', DeliveryDate: 'dd/mm/yyyy' }); } catch (e) { /* cosmetic */ } }
    try {
      const d = await store.loadTables(['ElementSources', 'SourcePrices']);
      const adds = T.breaksToMigrate(d.ElementSources.rows, d.SourcePrices.rows);
      if (adds.length) await store.addRows('SourcePrices', adds);
    } catch (e) { /* not allowed here (view only): T.priceBreaks reads the old columns meanwhile */ }
  };

  /**
   * Before 12/12/2026, creating a Stock table beside one that had grown a column (StockRules gained LossPct) made Excel
   * stretch the neighbour over the new table's headings, and the new table then failed ("A table can't overlap another
   * table"). This takes such headings back out of the stretched table: ones that belong to another Stock table (Excel
   * adds a number to a repeated heading, e.g. Scenario2), only while they're empty.
   */
  T.repairStretchedStockTables = async function (store) {
    if (!store.dropEmptyColumns) return [];
    const removed = [];
    for (const [name, own] of Object.entries(T.STOCK_TABLES)) {
      let cols;
      try { cols = (await store.loadTables([name]))[name].columns || []; } catch (e) { continue; }   // not there yet
      const others = new Set(Object.entries(T.STOCK_TABLES).filter(([n]) => n !== name).flatMap(([, c]) => c));
      const stray = cols.filter(c => !own.includes(c) && others.has(String(c).replace(/\d+$/, '')));
      if (!stray.length) continue;
      try { const gone = await (T.unguarded || (fn => fn()))(() => store.dropEmptyColumns(name, stray)); removed.push(...gone.map(c => `${name}.${c}`)); } catch (e) { console.warn('Couldn’t tidy ' + name, e); }
    }
    if (removed.length) console.info('Stock tables tidied:', removed.join(', '));
    return removed;
  };

  // ---------- elements that aren't stock (docs/non-stock-elements-proposal.md) ----------
  // ElementTypes[Stocked] (Yes/No, blank = Yes) and Elements[Stocked] (blank = its type's). A non-stocked element (a
  // licence charge, a fee) is always bought for the order when the product ships, and never held, planned or counted.
  T.NON_STOCK_TYPES = ['Fees', 'Licence Fee'];   // start as not stocked, when the column is first added
  T.ensureStockedColumns = async function (store) {
    try {
      const added = await store.ensureColumns('ElementTypes', ['Stocked']);
      if (added && added.includes('Stocked')) {
        const t = await store.loadTables(['ElementTypes']);
        const ch = t.ElementTypes.rows.filter(r => T.NON_STOCK_TYPES.some(x => x.toLowerCase() === String(r.Type || '').trim().toLowerCase()) && !r.Stocked)
          .map(r => ({ key: r.Type, values: { Stocked: 'No' } }));
        const run = T.unguarded || (fn => fn());
        if (ch.length) await run(() => store.updateRows('ElementTypes', 'Type', ch));
      }
    } catch (e) { /* older or view-only workbook: every element counts as stocked */ }
    try { await store.ensureColumns('Elements', ['Stocked']); } catch (e) { /* as above */ }
  };
  const yesNo = v => { const s = String(v ?? '').trim().toLowerCase(); return s === '' ? null : !['no', 'n', 'false', '0'].includes(s); };
  /** isStocked(elementId): from the element's own Stocked, else its type's, else Yes. tb: { Elements, ElementTypes } rows */
  T.stockedTest = function (elements, types) {
    const typeOf = new Map((types || []).filter(t => t.Type).map(t => [String(t.Type).trim().toLowerCase(), yesNo(t.Stocked)]));
    const byEl = new Map();
    for (const e of elements || []) {
      if (!e.ElementID) continue;
      const own = yesNo(e.Stocked), ty = typeOf.get(String(e.Type || '').trim().toLowerCase());
      byEl.set(e.ElementID, own !== null ? own : ty !== null && ty !== undefined ? ty : true);
    }
    return el => (byEl.has(el) ? byEl.get(el) : true);
  };
  /** The type's own setting (true/false), for the Products screen */
  T.typeStocked = (types, type) => { const t = (types || []).find(x => String(x.Type || '').trim().toLowerCase() === String(type || '').trim().toLowerCase()); const v = t ? yesNo(t.Stocked) : null; return v === null ? true : v; };

  /** The business parameter StockLossPct: a named cell above StockAdjustments (the name follows the cell if columns
   *  are inserted). Created once, with a label, when the name is missing; blank reads as 0. */
  T.STOCK_LOSS_NAME = 'StockLossPct';
  T.ensureStockLossName = async function (store) {
    try {
      const mock = !!(store.values && typeof store.values === 'object');   // the browser preview's sample data
      let exists;
      if (mock) exists = T.STOCK_LOSS_NAME in (store.names || {}) || T.STOCK_LOSS_NAME in store.values;
      else { try { await store.readValues([T.STOCK_LOSS_NAME]); exists = true; } catch (e) { exists = false; } }
      if (exists) return true;
      const col = (store.tableColumn ? await store.tableColumn('StockAdjustments') : null) || 'AP';
      // set-up, like ensureTable: allowed whatever the user's role
      const run = T.unguarded || (fn => fn());
      await run(async () => {
        await store.writeCells([{ s: 'Stock', a: `${col}2`, v: 'Stock loss % a year (Budget and Forecast; edit in Antic › Business parameters)', i: true },
          { s: 'Stock', a: `${col}3`, v: 0, nf: '0.0%', b: true }]);
        await store.ensureNames({ [T.STOCK_LOSS_NAME]: `='Stock'!$${col}$3` });
      });
      return true;
    } catch (e) { return false; }   // view only: the model reads it as 0
  };
  /** The parameter's value, or null when the workbook doesn't have it */
  T.readStockLoss = async function (store) {
    try { const v = (await store.readValues([T.STOCK_LOSS_NAME]))[T.STOCK_LOSS_NAME]; return v === '' || v === null || v === undefined ? 0 : Number(v) || 0; }
    catch (e) { return null; }
  };

  // ---------- price breaks ----------
  /** A source's breaks from its old Q1–Q3 columns: [{ PriceID: null, MinQty, Cost }]. Q2 and Q3 count only with a
   *  quantity: old rows often hold 0 and £0 there, which would otherwise become a "0 units at £0" first break. */
  T.oldBreaks = s => [1, 2, 3].map(i => ({ i, PriceID: null, MinQty: num(s['Q' + i]) || 0, Cost: num(s['CostQ' + i]) }))
    .filter(b => b.Cost !== null && (b.i === 1 || b.MinQty > 0)).map(({ i, ...b }) => b);
  /** SourcePrices rows for the sources that have none yet, from their Q1–Q3 */
  T.breaksToMigrate = function (sources, prices) {
    const have = new Set((prices || []).map(p => p.SourceID));
    const ids = (prices || []).map(p => p.PriceID);
    const out = [];
    for (const s of sources || []) {
      if (!s.SourceID || have.has(s.SourceID)) continue;
      for (const b of T.oldBreaks(s)) {
        const id = T.nextId(ids, T.IDS.sourcePrice.prefix, T.IDS.sourcePrice.width); ids.push(id);
        out.push({ PriceID: id, SourceID: s.SourceID, MinQty: b.MinQty, Cost: b.Cost });
      }
    }
    return out;
  };
  /** SourceID -> [{ PriceID, MinQty, Cost }] by MinQty, smallest first. A source without SourcePrices rows uses its Q1–Q3. */
  T.priceBreaks = function (sources, prices) {
    const m = new Map();
    for (const p of prices || []) {
      if (!p.SourceID || num(p.Cost) === null) continue;
      if (!m.has(p.SourceID)) m.set(p.SourceID, []);
      m.get(p.SourceID).push({ PriceID: p.PriceID, MinQty: num(p.MinQty) || 0, Cost: num(p.Cost) });
    }
    for (const s of sources || []) if (s.SourceID && !m.has(s.SourceID)) { const b = T.oldBreaks(s); if (b.length) m.set(s.SourceID, b); }
    for (const l of m.values()) l.sort((a, b) => a.MinQty - b.MinQty);
    return m;
  };
  /** The break a quantity reaches: the one with the highest MinQty not above qty (below every break: the first) */
  T.breakFor = function (breaks, qty) {
    if (!breaks || !breaks.length) return null;
    let hit = breaks[0];
    for (const b of breaks) if (b.MinQty <= (Number(qty) || 0) + 1e-9) hit = b;
    return hit;
  };
  /** ElementSources' Q1/CostQ1…Q3/CostQ3: a copy of the first three breaks */
  T.mirrorBreaks = function (breaks) {
    const out = {};
    for (let i = 1; i <= 3; i++) { const b = (breaks || [])[i - 1]; out['Q' + i] = b ? b.MinQty : null; out['CostQ' + i] = b ? b.Cost : null; }
    return out;
  };
  T.breakText = (b, cur) => (b ? `${T.formatQty(b.MinQty)}+ at ${T.formatMoney(b.Cost, 4, cur)}` : '');

  // ---------- choosing a source ----------
  T.SOURCE_RULES = [['@worst', 'Worst case: highest landed cost'], ['@cheap', 'Cheapest landed cost for this quantity'], ['@fast', 'Shortest lead time']];
  /**
   * The source a purchase uses. rule: '@worst' | '@cheap' | '@fast' | a SourceID.
   * landedAt(source, qty) = landed cost per unit in GBP at the break qty reaches (qty 0 = the first break).
   * Worst case uses the first break, as the workbook's ProductElements[SourceID] does; ties go to the first source.
   */
  T.chooseSource = function (sources, rule, qty, landedAt) {
    const active = (sources || []).filter(s => s.Status === 'Active');
    if (rule && rule[0] !== '@') return (sources || []).find(s => s.SourceID === rule) || null;
    let best = null, key = null;
    for (const s of active) {
      const k = rule === '@cheap' ? [landedAt(s, qty)]
        : rule === '@fast' ? [num(s.LeadTime) || 0, landedAt(s, qty)]
          : [-landedAt(s, 0)];
      if (!best || k[0] < key[0] - 1e-12 || (k.length > 1 && Math.abs(k[0] - key[0]) < 1e-12 && k[1] < key[1] - 1e-12)) { best = s; key = k; }
    }
    return best;
  };

  /**
   * What a purchase costs: { src, brk, unit (source currency), landed (GBP per unit, with import duty), total (GBP), delivery }.
   * p: a StockPurchases row (UnitCost blank = the break Qty reaches; DeliveryDate blank = OrderDate + the source's lead time).
   * ctx: { sourceById, breaks (T.priceBreaks), rateOf, terms }
   */
  T.purchaseCost = function (p, ctx) {
    const src = ctx.sourceById.get(p.SourceID) || null;
    const qty = num(p.Qty) || 0;
    const brk = src ? T.breakFor(ctx.breaks.get(src.SourceID), qty) : null;
    const unit = num(p.UnitCost) ?? (brk ? brk.Cost : null);
    const landed = src && unit !== null ? T.landedCost(src, ctx.rateOf, ctx.terms, num(p.OrderDate), unit, ctx.vat).landed : null;
    const delivery = num(p.DeliveryDate) ?? (num(p.OrderDate) !== null ? num(p.OrderDate) + (src ? num(src.LeadTime) || 0 : 0) : null);
    return { src, brk, unit, landed, total: landed === null ? null : landed * qty, delivery };
  };

  // ---------- stock position ----------
  /** Does a purchase belong to a scenario and version? ("All" or blank scenario: every scenario; blank version: every version) */
  T.purchaseIn = (p, scenario, version) => (!p.Scenario || p.Scenario === 'All' || p.Scenario === scenario) && (!version || !p.Version || p.Version === version);

  /**
   * Lots of stock per element, oldest first: opening stock, then purchases by delivery date.
   * Each lot: { id, elementId, date (null = opening), qty, unitGBP, status, kind: 'Opening'|'Purchase' }
   * tb: { StockPurchases, OpeningStock } rows; ctx as for T.purchaseCost, plus openingCost(elementId) = GBP per unit
   * for opening stock without a cost of its own.
   */
  T.stockLots = function (tb, scenario, version, ctx) {
    const lots = new Map();
    const add = l => { if (!lots.has(l.elementId)) lots.set(l.elementId, []); lots.get(l.elementId).push(l); };
    for (const o of tb.OpeningStock || []) {
      const q = num(o.Qty); if (!o.ElementID || !q) continue;
      const u = num(o.UnitCost);
      add({ id: o.OpeningID, elementId: o.ElementID, date: null, qty: q, kind: 'Opening', status: 'Received',
        unitGBP: u !== null ? u * ctx.rateOf(o.Currency || ctx.base || 'GBP') : (ctx.openingCost ? ctx.openingCost(o.ElementID) : 0) });
    }
    for (const p of tb.StockPurchases || []) {
      if (!p.ElementID || !num(p.Qty) || !T.purchaseIn(p, scenario, version)) continue;
      const c = T.purchaseCost(p, ctx);
      add({ id: p.PurchaseID, elementId: p.ElementID, date: c.delivery, qty: num(p.Qty), kind: 'Purchase', status: p.Status || 'Ordered', unitGBP: c.landed || 0, sourceId: p.SourceID });
    }
    // ± adjustments (not counts: a count's effect depends on sales, which only the model works out); a loss is a
    // negative entry, valued here at its own cost or the element's opening cost (the model takes it FIFO)
    for (const a of tb.StockAdjustments || []) {
      if (!a.ElementID || /^count/i.test(String(a.Kind || '')) || !num(a.Qty) || !num(a.Date) || !T.adjustIn(a, scenario) || (version && a.Version && a.Version !== version)) continue;
      const u = num(a.UnitCost);
      add({ id: a.AdjustmentID, elementId: a.ElementID, date: num(a.Date), qty: num(a.Qty), kind: 'Adjust', status: 'Received',
        unitGBP: u !== null ? u * ctx.rateOf(a.Currency || ctx.base || 'GBP') : (ctx.openingCost ? ctx.openingCost(a.ElementID) : 0) });
    }
    for (const l of lots.values()) l.sort((a, b) => (a.date ?? -Infinity) - (b.date ?? -Infinity));
    return lots;
  };

  /** Element -> { opening, received, onOrder, qty (in stock at asOf), value (GBP, at cost), next (next delivery date) } */
  T.stockPosition = function (lots, asOf) {
    const out = new Map();
    for (const [el, list] of lots) {
      const r = { opening: 0, received: 0, adjusted: 0, onOrder: 0, qty: 0, value: 0, next: null };
      for (const l of list) {
        if (l.kind === 'Adjust') { if (l.date <= asOf) { r.adjusted += l.qty; r.qty += l.qty; r.value += l.qty * l.unitGBP; } continue; }
        if (l.kind === 'Opening') r.opening += l.qty;
        else if (l.date !== null && l.date <= asOf) r.received += l.qty;
        else { r.onOrder += l.qty; if (l.date !== null && (r.next === null || l.date < r.next)) r.next = l.date; continue; }
        r.qty += l.qty; r.value += l.qty * l.unitGBP;
      }
      out.set(el, r);
    }
    return out;
  };

  /** How many of a product the stock can make: the smallest whole number across its elements (lines: [{ ElementID, qty }]) */
  T.canMake = function (lines, qtyOf) {
    let n = null;
    for (const l of lines) {
      if (!(l.qty > 0)) continue;
      const k = Math.floor((qtyOf(l.ElementID) + 1e-9) / l.qty);
      n = n === null ? k : Math.min(n, k);
    }
    return n === null ? 0 : Math.max(0, n);
  };

  /** A product's element quantities per unit (its own lines, plus a variant's inherited ones × pack size) */
  T.productElementQtys = function (product, productById, linesByProduct) {
    return T.effectiveLines(product, productById.get(product.ParentID), id => linesByProduct.get(id))
      .map(l => ({ ElementID: l.row.ElementID, qty: (num(l.row.QtyPerProduct) || 0) * l.weight }));
  };

  if (typeof module !== 'undefined') module.exports = T;
})(window.T);

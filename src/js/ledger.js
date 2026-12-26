/* Antic add-in: the Ledger - every amount the business model produces, month by month.
 * T.buildLedger(inputs) turns orders, overheads, payroll and funding into ledger rows. The report
 * sheets (P&L, cash flow, balance sheet) are SUMIFS over the Ledger table. Rules: docs/ledger-rules.md.
 *
 * Each row: Scenario, Version, Source, SourceID, Section, Line, Account,
 *   Period (1st of the month the P&L/VAT effect falls in), Amount (P&L: income +, cost -), VAT (output +, input -),
 *   CashPeriod (1st of the month the cash moves), Cash (in +, out -),
 *   Balance: which balance sheet line holds the timing difference -
 *     Debtors / Creditors (Amount+VAT accrued at Period, settled by Cash at CashPeriod),
 *     Bank (paid at once: Cash = Amount+VAT), VAT (payments to HMRC), Loans, Equity,
 *     Stock (Amount into stock +, out of stock -: Section Stock rows put it in, cost of sales from stock takes it out).
 * Section Stock isn't in the P&L: a purchase into stock books -cost (owed to the supplier) and +cost (into stock), so
 * its Amounts net to 0; Opening stock (+) is an opening balance, shown with equity, not retained profit.
 * By construction: Bank + Debtors + Stock - Creditors - VAT owed - Loans
 *   = Opening bank + Opening stock + Share capital + Retained profit. */
window.T = window.T || {};

(function (T) {
  'use strict';

  // The detail columns come last: Ledger tables built before 28/11/2026 have only the first 13, and get the rest added.
  T.LEDGER_COLUMNS = ['Scenario', 'Version', 'Source', 'SourceID', 'Section', 'Line', 'Account', 'Period', 'Amount', 'VAT', 'CashPeriod', 'Cash', 'Balance',
    'Case', 'Customer', 'CustomerType', 'Product', 'Quantity', 'Supplier', 'Status', 'SKU', 'Currency', 'Term', 'Family', 'Options',
    // stock (08/12/2026): the element a stock or cost row is for, and a purchase's saving against its first price break
    'Element', 'Saving',
    // stock-takes and adjustments (09/12/2026): the reason a Stock adjustments row was booked
    'Adjustment',
    // cost of sales by type and code (11/12/2026): 'From stock' or 'Bought for order' on product cost rows
    'Supply'];
  T.BASE_CASE = 'Base';
  T.SECTIONS_PL = ['Revenue', 'Cost of sales', 'Payroll', 'Overheads', 'Finance', 'Other income'];

  // ---------- dates ----------
  const ymd = s => { const d = T.serialToDate(s); return d ? [d.getUTCFullYear(), d.getUTCMonth(), d.getUTCDate()] : null; };
  T.monthStart = s => { const p = ymd(s); return p ? T.dateToSerial(new Date(Date.UTC(p[0], p[1], 1))) : null; };
  T.addMonths = (s, n) => {
    const p = ymd(s); if (!p) return null;
    const last = new Date(Date.UTC(p[0], p[1] + n + 1, 0)).getUTCDate();
    return T.dateToSerial(new Date(Date.UTC(p[0], p[1] + n, Math.min(p[2], last))));
  };
  /** Month starts from a to b inclusive */
  T.monthsBetween = (a, b) => { const out = []; let m = T.monthStart(a); const end = T.monthStart(b); while (m !== null && m <= end && out.length < 600) { out.push(m); m = T.addMonths(m, 1); } return out; };
  const STEP = { 'lump-sum': 0, 'lump sum': 0, '': 0, monthly: 1, quarterly: 3, annual: 12 };
  const stepOf = f => STEP[String(f || '').trim().toLowerCase()] ?? 0;

  const n = v => (v === null || v === undefined || v === '' || isNaN(v) ? 0 : Number(v));
  const round2 = v => Math.round(v * 100) / 100;

  /**
   * inputs: { tables: { Orders, Overheads, Accounts, AccountGroups, Employees, Funding, Scenarios, Entities, AppliedFx }, values: { parameter: value } }
   * opts: { caseName, baseValues } - every row is tagged with the case (default Base); baseValues are the Dashboard
   *       values, when inputs.values are a case's (the order dates in the workbook were calculated with them)
   * returns { rows, warnings, counts }
   */
  T.buildLedger = function (inputs, opts = {}) {
    const caseName = opts.caseName || T.BASE_CASE;
    const baseV = opts.baseValues || inputs.values;   // the workbook's own values, which its calculated order dates use
    const debtorShift = n(inputs.values._DebtorDelay) - n(baseV._DebtorDelay), creditorShift = n(inputs.values._CreditorDelay) - n(baseV._CreditorDelay);
    const v = inputs.values;
    let tb = inputs.tables;
    // a case can change a term's parameters (CaseValues "Term|<TermID>|<parameter>")
    if (tb.TermParameters && Object.keys(v).some(k => T.parseTermCaseRef(k))) {
      tb = Object.assign({}, tb, { TermParameters: { rows: T.termParamsForCase(tb.TermParameters.rows, v) } });
    }
    const rows = [], warnings = [], counts = {};
    const planStart = n(v._PlanStart), planEnd = n(v.Plan_End);
    // VAT (docs/vat-proposal.md): the seller's registration decides. sale() = the rate on our own invoices; bought() = the rate
    // a supplier (or a customer charging us) adds, split into what we reclaim (vat) and what becomes part of the cost (cost)
    const vat = T.vatRules(v, tb.Entities.rows);
    const SP = n(v.SP_Adjust), CP = n(v.CP_Adjust), OOC = n(v.OOC_Adjust), MKT = n(v.Mktg_Adjust);
    const fd = n(v.Factor_OnDelivery), fs = n(v.Factor_OnSettlement);
    const factoring = fd + fs > 0;
    const scenarios = (tb.Scenarios ? tb.Scenarios.rows.map(s => s.Scenario) : ['Budget', 'Forecast', 'Actual']).filter(Boolean);
    const adjusted = sc => sc !== 'Actual';    // the adjustment parameters simulate plans, never actuals
    // Amounts stay in the currency they were entered in (each row has its Currency); reports convert. Blank = reporting currency.
    const base = v.ReportingCurrency || 'GBP';
    const curOf = c => c || base;
    const skuOf = new Map((tb.Products ? tb.Products.rows : []).filter(p => p.SKU).map(p => [p.ProductID, String(p.SKU)]));
    // product cost per element source: each source's own cost, currency and supplier (paid on that supplier's terms)
    const srcById = new Map((tb.ElementSources ? tb.ElementSources.rows : []).map(s => [s.SourceID, s]));
    const fx = T.fxRates(tb.AppliedFx ? tb.AppliedFx.rows : []);   // rates to GBP, for import duty (worked out on the cost in GBP)
    const linesOf = new Map();
    for (const pe of (tb.ProductElements ? tb.ProductElements.rows : [])) {
      if (!pe.ProductID) continue;
      if (!linesOf.has(pe.ProductID)) linesOf.set(pe.ProductID, []);
      linesOf.get(pe.ProductID).push(pe);
    }
    const entById = new Map(tb.Entities.rows.map(e => [e.EntityID, e]));
    // contract terms, live: which term applies to a customer or supplier on a date (contract, type default, business default)
    const hasTerms = !!(tb.CommercialTerms && tb.TermParameters && tb.EntityContracts);
    const terms = hasTerms ? T.termResolver(tb) : null;
    /** [{ unit cost, currency, supplier id and name }] for one unit of a product; null when it has no costed elements */
    // one part per supplier and currency (a product's elements from the same supplier make one Ledger row per order)
    const partsCache = new Map();
    const prodById = new Map((tb.Products ? tb.Products.rows : []).map(p => [p.ProductID, p]));
    // variants: the family (the parent's name, or the product's own) and the options, for reports
    const familyOf = pid => { const p = prodById.get(pid); if (!p) return null; const par = p.ParentID ? prodById.get(p.ParentID) : null; return { Family: (par || p).Name || null, Options: par ? T.optionsText(T.variantOptions(par, p)) || null : null }; };
    // price breaks (SourcePrices, or a source's Q1–Q3): a purchase is costed at the break its quantity reaches
    const breaks = T.priceBreaks ? T.priceBreaks(tb.ElementSources ? tb.ElementSources.rows : [], tb.SourcePrices ? tb.SourcePrices.rows : []) : new Map();   // stock.js
    const rateOf = c => fx[c || base] || 1;
    const unitAt = (s, q) => { const b = T.breakFor ? T.breakFor(breaks.get(s.SourceID), q) : null; return b ? b.Cost : n(s.CostQ1); };
    /** What one unit of a product needs: [{ elementId, qty, src }], one entry per element. A variant uses its own element
     *  rows plus its parent's (times the pack size), as Products[BaseCost] does; src is the element's worst-case source. */
    const needsOf = productId => {
      if (partsCache.has(productId)) return partsCache.get(productId);
      const byEl = new Map();
      const prod = prodById.get(productId) || { ProductID: productId };
      for (const { row: pe, weight } of T.effectiveLines(prod, prodById.get(prod.ParentID), id => linesOf.get(id))) {
        const s = srcById.get(pe.SourceID);
        if (!s) continue;
        const q = n(pe.QtyPerProduct) * weight;
        if (byEl.has(pe.ElementID)) byEl.get(pe.ElementID).qty += q; else byEl.set(pe.ElementID, { elementId: pe.ElementID, qty: q, src: s });
      }
      const list = byEl.size ? [...byEl.values()] : null;
      partsCache.set(productId, list);
      return list;
    };
    /** The elements bought for one order: one part per supplier and currency, each element at the price break its
     *  quantity reaches. buy(elementId, need) = the units to buy (all of them, or what stock didn't cover). */
    // each element's cost of sales type (Line) and nominal code (Account): docs/cogs-nominal-codes-proposal.md
    const accountFor = T.cogsResolver ? T.cogsResolver(tb) : () => ({ line: 'Product cost', account: null });
    const orderParts = (needs, absUnits, buy) => {
      const bySup = new Map();
      for (const nd of needs) {
        const q = buy ? buy(nd.elementId, nd.qty * absUnits) : nd.qty * absUnits;
        if (!(q > 0)) continue;
        const s = nd.src, sup = entById.get(s.SupplierID) || {};
        const amount = unitAt(s, q) * q;
        const p = { amount, cur: curOf(s.Currency), supplierId: s.SupplierID || null, supplier: sup.Name || s.Supplier || null, days: n(sup.PaymentDays),
          gbp: amount * rateOf(s.Currency), qty: q,   // for import duty: the cost in GBP and the element units bought
          saving: (unitAt(s, 0) - unitAt(s, q)) * q, elements: new Set([nd.elementId]) };   // against the first price break
        const ac = accountFor(nd.elementId); p.line = ac.line; p.account = ac.account;
        const k = `${p.supplierId || p.supplier}|${p.cur}|${ac.line}|${ac.account || ''}`;
        if (bySup.has(k)) { const x = bySup.get(k); x.amount += p.amount; x.gbp += p.gbp; x.qty += p.qty; x.saving += p.saving; x.elements.add(nd.elementId); } else bySup.set(k, p);
      }
      return [...bySup.values()];
    };

    function add(r) {
      const row = {
        Scenario: r.Scenario, Version: r.Version || null, Source: r.Source, SourceID: r.SourceID, Section: r.Section, Line: r.Line, Account: r.Account || null,
        Period: T.monthStart(r.Period), Amount: round2(r.Amount || 0), VAT: round2(r.VAT || 0),
        CashPeriod: r.CashPeriod === null || r.CashPeriod === undefined ? null : T.monthStart(r.CashPeriod), Cash: round2(r.Cash || 0), Balance: r.Balance,
        Case: caseName, Customer: r.Customer || null, CustomerType: r.CustomerType || null, Product: r.Product || null,
        Quantity: r.Quantity ? Math.round(r.Quantity * 1000) / 1000 : null, Supplier: r.Supplier || null, Status: r.Status || null, SKU: r.SKU || null,
        Currency: curOf(r.Currency), Term: r.Term || null, Family: r.Family || null, Options: r.Options || null,
        Element: r.Element || null, Saving: r.Saving ? round2(r.Saving) : null, Adjustment: r.Adjustment || null, Supply: r.Supply || null
      };
      if (row.Period === null) row.Period = row.CashPeriod;
      if (row.CashPeriod === null) row.CashPeriod = row.Period;
      if (row.Amount === 0 && row.VAT === 0 && row.Cash === 0 && !row.Quantity) return;
      rows.push(row);
      counts[r.Source] = (counts[r.Source] || 0) + 1;
    }

    // Periodic terms (rebates, royalties, marketing contributions): the base (sales, purchases or the amount due) is
    // collected per party, term, scenario, version and currency, then booked per period (counted from the plan start).
    // A rebate's period below its threshold earns nothing.
    //   kind: 'Customer' or 'Supplier' (rebates: the base is sales or purchases, × pct),
    //         'Royalty' (the base is already the royalty), 'Marketing' (the base is net sales, × pct)
    const periodic = new Map();
    //   vr: the VAT rates on it, { vat (on the return), cost (can't be reclaimed) }
    function rebateBase(rb, kind, b, month, amount, partyId, extra, vr) {
      if (!amount) return;
      const key = [kind, b.Scenario, b.Version || '', partyId, b.Currency, rb.term.TermID].join('|');
      const cust = kind === 'Customer' || kind === 'Marketing';
      if (!periodic.has(key)) periodic.set(key, { rb, kind, months: new Map(),
        base: Object.assign({ Scenario: b.Scenario, Version: b.Version, Source: kind === 'Royalty' ? 'Royalty' : kind === 'Marketing' ? 'Marketing' : 'Rebate', SourceID: partyId,
          Customer: cust ? b.Customer : null, CustomerType: cust ? b.CustomerType : null, Supplier: cust ? null : b.Supplier, Currency: b.Currency, Term: rb.term.Name }, extra || {}) });
      const g = periodic.get(key), m = T.monthStart(month);
      const x = g.months.get(m) || { a: 0, vat: 0, cost: 0 };
      x.a += amount; x.vat += amount * (vr ? vr.vat : 0); x.cost += amount * (vr ? vr.cost : 0);
      g.months.set(m, x);
    }

    /**
     * A purchase from a supplier: the cost (amt, in the supplier's currency, before VAT; VAT that can't be reclaimed is
     * added to the cost) owed from `period` and
     * paid on their terms - deposit (from the order date od), payment term from the invoice date inv (end of month,
     * creditor delay, days late), settlement discount and late payment interest (plans) - and counted towards their rebate.
     * section/line: 'Cost of sales'/'Product cost' for an order's own purchase, 'Stock'/'Stock purchases' into stock.
     */
    function bookSupplier(b, p, amt, od, inv, period, section, line, live, extra) {   // extra: fields for the main row only
      const sp_ = terms && p.supplierId ? terms.payment(p.supplierId, od) : null;
      const sl = terms && p.supplierId ? terms.late(p.supplierId, od) : null, sLate = sl ? Math.max(0, n(sl.days)) : 0;
      const paid = (sp_ ? T.payDate(inv, sp_) : inv + p.days) + n(v._CreditorDelay) + sLate;
      const sup = { Supplier: p.supplier, Currency: p.cur };
      const row = x => add(Object.assign({}, b, sup, { Section: section, Line: line }, x));
      const vb = vat.bought(p.supplierId, period), net = 1 + vb.cost, all = 1 + vb.vat + vb.cost;   // our cost, and what's paid, per £1 before VAT
      // supplier deposit (every scenario): part paid around the order date, the rest on their terms
      const dps = terms && p.supplierId && amt > 0 ? terms.deposit(p.supplierId, od) : null;
      const dS = dps && n(dps.pct) > 0 ? Math.min(1, n(dps.pct)) : 0, rS = 1 - dS;
      if (dS) row({ Period: period, CashPeriod: od + n(dps.days), Cash: -amt * all * dS, Balance: 'Creditors', Term: dps.term.Name });
      // supplier settlement discount (plans): the share paid early, less the discount (finance income)
      const ss = live && p.supplierId && amt > 0 && rS > 0 ? terms.settlement(p.supplierId, od) : null;
      const early = ss && ss.pct && ss.takeUp ? Math.min(paid, inv + n(ss.days)) : null;
      row(Object.assign({ Period: period, Amount: -amt * net, VAT: -amt * vb.vat, CashPeriod: early === null ? paid : early,
        Cash: -amt * all * rS * (early === null ? 1 : ss.takeUp), Balance: 'Creditors' }, extra || {}));
      if (early !== null) {
        const X = amt * rS * ss.takeUp * n(ss.pct);
        if (ss.takeUp < 1) row({ Period: period, CashPeriod: paid, Cash: -amt * all * rS * (1 - ss.takeUp), Balance: 'Creditors' });
        add(Object.assign({}, b, sup, { Section: 'Finance', Line: 'Settlement discounts received', Period: early, Amount: X * net, VAT: X * vb.vat, CashPeriod: early, Cash: X * all, Balance: 'Creditors', Term: ss.term.Name }));
      }
      // late payment interest to the supplier (plans): on what's paid late, for the days late
      const lateBase = amt * all * rS * (early === null ? 1 : 1 - ss.takeUp);
      if (live && sl && n(sl.rate) && sLate && lateBase > 0) {
        const I = lateBase * n(sl.rate) * sLate / 365;
        add(Object.assign({}, b, sup, { Section: 'Finance', Line: 'Late payment interest', Period: paid, Amount: -I, CashPeriod: paid, Cash: -I, Balance: 'Bank', Term: sl.term.Name }));
      }
      // supplier rebate on purchases
      if (live && p.supplierId) {
        const rb = terms.rebate(p.supplierId, od);
        if (rb && rb.pct) rebateBase(rb, 'Supplier', Object.assign({}, b, sup, { Customer: null, CustomerType: null, Product: null, SKU: null, Status: null, SourceID: p.supplierId }), period, amt, p.supplierId, null, vb);
      }
    }

    // ================================================================== stock (docs/stock-proposal.md)
    // Stock is held per element, in lots: opening stock, then purchases by delivery date. Orders take it oldest first
    // (FIFO), each lot at its landed cost in GBP (net × the cost adjustment, plus import duty), per scenario and version.
    const blankV = x => x === null || x === undefined || x === '';
    // elements that aren't stock (a licence charge, a fee) are always bought for the order: their stock rows are ignored
    const stocked = T.stockedTest ? T.stockedTest(tb.Elements ? tb.Elements.rows : [], tb.ElementTypes ? tb.ElementTypes.rows : []) : () => true;
    const ignoredStock = [];
    const keepStocked = (r, what) => { if (stocked(r.ElementID)) return true; ignoredStock.push({ what, id: r[{ purchase: 'PurchaseID', opening: 'OpeningID', adjustment: 'AdjustmentID', rule: 'RuleID' }[what]], elementId: r.ElementID }); return false; };
    const purchases = (tb.StockPurchases ? tb.StockPurchases.rows : []).filter(p => p.PurchaseID && p.ElementID && n(p.Qty) > 0 && n(p.OrderDate) && srcById.get(p.SourceID) && keepStocked(p, 'purchase'));
    const openings = (tb.OpeningStock ? tb.OpeningStock.rows : []).filter(o => o.ElementID && n(o.Qty) > 0 && keepStocked(o, 'opening'));
    const elName = new Map((tb.Elements ? tb.Elements.rows : []).map(e => [e.ElementID, e.Name]));
    const elementSources = new Map();
    for (const s of srcById.values()) { if (!elementSources.has(s.ElementID)) elementSources.set(s.ElementID, []); elementSources.get(s.ElementID).push(s); }
    /** a purchase's cost: unit (its own, or the break its quantity reaches), delivery date, supplier and import duty */
    const purchaseInfo = p => {
      const s = srcById.get(p.SourceID), q = n(p.Qty);
      const unit = blankV(p.UnitCost) ? unitAt(s, q) : n(p.UnitCost);
      const sup = entById.get(s.SupplierID) || {};
      const du = terms && s.SupplierID ? terms.duty(s.SupplierID, n(p.OrderDate)) : null;
      const delivery = n(p.DeliveryDate) || n(p.OrderDate) + n(s.LeadTime);
      return { s, q, unit, od: n(p.OrderDate), delivery, du, vatCost: vat.bought(s.SupplierID, delivery).cost, importVat: vat.importVat(s.SupplierID, delivery),
        part: { supplierId: s.SupplierID || null, supplier: sup.Name || s.Supplier || null, cur: curOf(s.Currency), days: n(sup.PaymentDays) } };
    };
    // a case can switch stock buying off in the plans (CaseValues "Stock|Rules" / "Stock|Purchases" = 0), to compare
    // holding stock with buying for each order; Actual purchases always count
    const switchedOff = k => v[k] !== undefined && v[k] !== null && v[k] !== '' && Number(v[k]) === 0;
    const purchasesOff = switchedOff('Stock|Purchases');
    const purchaseScenarios = p => (!p.Scenario || p.Scenario === 'All' ? scenarios : [p.Scenario]).filter(sc => !(purchasesOff && adjusted(sc) && p.Status !== 'Planned'));
    /** an element's worst-case landed cost per unit in GBP on a date (its active sources' first break) */
    const worstLanded = (el, date) => {
      let worst = 0;
      for (const s of elementSources.get(el) || []) {
        if (s.Status !== 'Active') continue;
        const c = T.landedCost(s, rateOf, terms, date, unitAt(s, 0), vat).landed;
        if (c > worst) worst = c;
      }
      return worst;
    };
    /** opening stock's value per unit in GBP: its own cost, else the element's worst-case landed cost at the plan start */
    const openingUnit = o => (!blankV(o.UnitCost) ? n(o.UnitCost) * rateOf(o.Currency || base) : worstLanded(o.ElementID, planStart));
    // Stock-takes and adjustments (docs/stock-adjustment-proposal.md): Count rows hold the quantity counted at the close
    // of their date, so the variance against book stock is worked out here at each build; Adjust rows are ± units.
    const adjustRows = (tb.StockAdjustments ? tb.StockAdjustments.rows : []).filter(a => a.AdjustmentID && a.ElementID && n(a.Date) &&
      (/^count/i.test(String(a.Kind || '')) ? !blankV(a.CountedQty) && n(a.CountedQty) >= 0 : n(a.Qty) !== 0) && keepStocked(a, 'adjustment'));
    const adjustResults = [];   // what each count or adjustment did, per pool: { id, scenario, version, elementId, date, kind, reason, book, counted, qty, gbp, capped }
    // opts.bookAt = { date, scenario, version }: also return each element's book stock in that pool at the close of the date
    const bookAt = opts.bookAt && n(opts.bookAt.date) ? { date: n(opts.bookAt.date), pool: (opts.bookAt.scenario || 'Actual') + '|' + (opts.bookAt.version || ''), items: new Map() } : null;
    const pools = new Map();   // scenario|version -> element -> lots [{ date, left, unit (GBP), supplier }]
    const poolOf = (sc, ver) => {
      const key = sc + '|' + ver;
      if (pools.has(key)) return pools.get(key);
      const m = new Map();
      const put = (el, lot) => { if (!m.has(el)) m.set(el, []); m.get(el).push(lot); };
      for (const o of openings) put(o.ElementID, { date: -Infinity, left: n(o.Qty), unit: openingUnit(o), supplier: null });
      for (const p of purchases) {
        if (!purchaseScenarios(p).includes(sc) || !(ver === '' || blankV(p.Version) || p.Version === ver)) continue;
        const pi = purchaseInfo(p);
        put(p.ElementID, { date: pi.delivery, left: pi.q, unit: lotUnit(pi, sc), supplier: pi.part.supplier });
      }
      for (const l of m.values()) l.sort((a, b) => a.date - b.date);
      pools.set(key, m);
      return m;
    };
    /** a purchased lot's cost per unit in GBP: net × rate × the cost adjustment (plans), plus import duty and any VAT that can't be reclaimed */
    function lotUnit(pi, sc) {
      const net = pi.unit * rateOf(pi.s.Currency) * (adjusted(sc) ? 1 + CP : 1);
      const landed = net * (1 + (pi.du ? n(pi.du.pct) : 0)) + (pi.du ? n(pi.du.perUnit) : 0);
      return landed * (1 + pi.importVat) + net * pi.vatCost;
    }

    // ---------- stock rules (step 3): replenishment, planned at each build for Budget and Forecast ----------
    // StockRules: an element's rule, or a product's (for each of its elements, its quantities × the quantity per product).
    //   Method: Minimum level (MinLevel) | Cover (CoverMonths of sales ahead, + BufferPct) | Monthly repeat (RepeatQty) | None
    //   Supplier: @worst | @cheap | @fast | a SourceID.  Fallback: Order (buy a shortfall for the order) | Replenish
    const ruleRows = switchedOff('Stock|Rules') ? [] : (tb.StockRules ? tb.StockRules.rows : []).filter(r => r.RuleID && (r.ElementID || r.ProductID) && (!r.ElementID || keepStocked(r, 'rule')));
    const ruleScen = (r, sc) => sc !== 'Actual' && (!r.Scenario || r.Scenario === 'All' || r.Scenario === sc);
    const ruleCache = new Map();
    /** the rule for an element in a scenario, in element units; an element's own rule comes before a product's */
    const ruleFor = (el, sc) => {
      const k = el + '|' + sc;
      if (ruleCache.has(k)) return ruleCache.get(k);
      let hit = null;
      const mk = (r, per) => ({ id: r.RuleID, method: String(r.Method || 'None'), min: n(r.MinLevel) * per, months: n(r.CoverMonths), buffer: n(r.BufferPct),
        repeat: n(r.RepeatQty) * per, supplier: r.Supplier || '@worst', fallback: String(r.Fallback || 'Order'), loss: blankV(r.LossPct) ? null : n(r.LossPct) });
      const own = ruleRows.find(r => r.ElementID === el && ruleScen(r, sc));
      if (own) hit = mk(own, 1);
      else for (const r of ruleRows) {
        if (!r.ProductID || !ruleScen(r, sc)) continue;
        const nd = (needsOf(r.ProductID) || []).find(x => x.elementId === el);
        if (nd) { hit = mk(r, nd.qty); break; }
      }
      ruleCache.set(k, hit);
      return hit;
    };
    // Planned stock loss (Budget and Forecast): a year's rate of the stock held, written off at each month end, FIFO.
    // The business parameter StockLossPct, or a rule's own LossPct; a case that changes StockLossPct replaces both.
    const lossCase = n(v.StockLossPct) !== n(baseV.StockLossPct);
    const lossRate = (el, sc) => {
      if (sc === 'Actual') return 0;
      if (lossCase) return Math.max(0, n(v.StockLossPct));
      const r = ruleFor(el, sc);
      return Math.max(0, r && r.loss !== null ? r.loss : n(v.StockLossPct));
    };
    const lossOn = n(v.StockLossPct) > 0 || ruleRows.some(r => n(r.LossPct) > 0);
    const monthEnds = T.monthsBetween(planStart, planEnd).map(m => T.addMonths(m, 1) - 1);
    const landedAt = (s, q, d) => T.landedCost(s, rateOf, terms, d, unitAt(s, q), vat).landed;
    const moqOf = s => { const b = (breaks.get(s.SourceID) || [])[0]; return b ? n(b.MinQty) : 0; };
    const planned = [];   // replenishment purchases the rules plan: StockPurchases-like rows, Status Planned
    const planSeq = { n: 0 };

    // What each order takes from stock, element by element through time: orders in shipment-date order take the oldest
    // lots delivered by then (FIFO); with a rule, a monthly review plans purchases, and a shortfall can be replenished.
    const alloc = new Map();   // orderID|repeat -> { bySupplier: Map(element+supplier -> { el, supplier, gbp, qty }), short: Map(element -> units still to buy) }
    // (an order whose Supply is "Stock" needs this too, even with no stock, purchases or rules yet: its shortfall is replenished)
    const stockOrders = tb.Orders.rows.some(o => String(o.Fulfil || '').trim().toLowerCase() === 'stock');
    // what happened to each order whose Supply is "Stock" (shown on Stock → Planned): orderID -> { id, scenario, version,
    //   product, units, fromStock, planned, short, reason }
    const supply = new Map();
    const supplyNote = (o, reason) => {
      if (!supply.has(o.ID)) supply.set(o.ID, { id: o.ID, scenario: o.RepCat || o.Status || '', version: o.Version || '', product: o['Product Ordered'] || o['Product ID'] || '',
        customer: o.Customer || '', shipment: n(o['Shipment Date']) || null, units: 0, fromStock: 0, planned: 0, short: 0, reasons: [] });
      const x = supply.get(o.ID);
      if (reason && !x.reasons.includes(reason)) x.reasons.push(reason);
      return x;
    };
    for (const o of tb.Orders.rows) {
      if (!o.ID || String(o.Fulfil || '').trim().toLowerCase() !== 'stock') continue;
      if (o['Entry Status'] && o['Entry Status'] !== 'Active') { supplyNote(o, `Not active (${o['Entry Status']})`); continue; }
      if (!o.RepCat) supplyNote(o, `Status “${o.Status || ''}” has no scenario`);
      else if (o.RepCat === 'Actual') supplyNote(o, 'An Actual order: it takes what’s in stock, but nothing is planned for it (replenishment is for Budget and Forecast)');
      if (!n(o['Shipment Date'])) supplyNote(o, 'No shipment date yet (recalculate the workbook)');
      if (o.Type === 'Return') supplyNote(o, 'A return');
      if (!(n(o.Quantity) > 0)) supplyNote(o, 'No quantity');
      if (!needsOf(o['Product ID'])) supplyNote(o, 'The product has no elements with a source, so there’s nothing to take from stock');
      else if (!needsOf(o['Product ID']).some(nd => stocked(nd.elementId))) supplyNote(o, 'All its elements are charges that aren’t stocked, so they’re bought for the order');
      supplyNote(o);
    }
    if (purchases.length || openings.length || ruleRows.length || stockOrders || adjustRows.length || bookAt) {
      const byPool = new Map();   // scenario|version -> element -> demands [{ key, sh, qty, fulfil }]
      for (const o of tb.Orders.rows) {
        if (!o.ID || (o['Entry Status'] && o['Entry Status'] !== 'Active') || !o.RepCat || !n(o['Shipment Date'])) continue;
        const fulfil = String(o.Fulfil || '').trim().toLowerCase();
        if (o.Type === 'Return' || fulfil === 'order') continue;   // returns, and orders bought for themselves
        const needs = needsOf(o['Product ID']);
        if (!needs || !(n(o.Quantity) > 0)) continue;
        const step = stepOf(o['Order Freq']);
        const times = step ? Math.max(1, Math.round(n(o.Repeats)) || 1) : 1;
        const pk = o.RepCat + '|' + (o.Version || '');
        if (!byPool.has(pk)) byPool.set(pk, new Map());
        const els = byPool.get(pk);
        for (let k = 0; k < times; k++) {
          const sh = T.addMonths(o['Shipment Date'], k * step);
          for (const nd of needs) {
            if (!stocked(nd.elementId)) continue;   // a charge: bought for the order
            if (!els.has(nd.elementId)) els.set(nd.elementId, []);
            els.get(nd.elementId).push({ key: `${o.ID}|${k}`, sh, qty: nd.qty * n(o.Quantity), fulfil });
          }
        }
      }
      // pools with rules but no orders still get their reviews (Budget and Forecast, every version used)
      const planPools = new Set(byPool.keys());
      if (ruleRows.length || lossOn) for (const sc of scenarios) if (sc !== 'Actual' && ![...planPools].some(k => k.startsWith(sc + '|'))) planPools.add(sc + '|');
      // stock-takes and adjustments: a named version's pool, else every pool of the scenario (or its no-version pool)
      for (const a of adjustRows) for (const sc of scenarios) {
        if (!T.adjustIn(a, sc)) continue;
        if (!blankV(a.Version)) planPools.add(sc + '|' + a.Version);
        else if (![...planPools].some(k => k.startsWith(sc + '|'))) planPools.add(sc + '|');
      }
      if (bookAt) planPools.add(bookAt.pool);
      const adjustsFor = (sc, ver) => adjustRows.filter(a => T.adjustIn(a, sc) && (blankV(a.Version) || a.Version === ver));
      const reviews = T.monthsBetween(planStart, planEnd);
      for (const pk of planPools) {
        const [sc, ver] = [pk.slice(0, pk.indexOf('|')), pk.slice(pk.indexOf('|') + 1)];
        const pool = poolOf(sc, ver);
        const els = byPool.get(pk) || new Map();
        const elements = new Set(els.keys());
        if (sc !== 'Actual') for (const r of ruleRows) {
          if (!ruleScen(r, sc)) continue;
          if (r.ElementID) elements.add(r.ElementID);
          else for (const nd of needsOf(r.ProductID) || []) if (stocked(nd.elementId)) elements.add(nd.elementId);
        }
        const poolAdjusts = new Map();   // element -> its counts and adjustments in this pool, by date (counts after adjustments on a day)
        for (const a of adjustsFor(sc, ver)) {
          elements.add(a.ElementID);
          if (!poolAdjusts.has(a.ElementID)) poolAdjusts.set(a.ElementID, []);
          poolAdjusts.get(a.ElementID).push(a);
        }
        for (const l of poolAdjusts.values()) l.sort((x, y) => n(x.Date) - n(y.Date) || (/^count/i.test(x.Kind) ? 1 : 0) - (/^count/i.test(y.Kind) ? 1 : 0) || (x.AdjustmentID < y.AdjustmentID ? -1 : 1));
        const snap = bookAt && bookAt.pool === pk;
        if (snap || (lossOn && sc !== 'Actual')) for (const el of pool.keys()) elements.add(el);
        for (const el of elements) {
          const dem = (els.get(el) || []).sort((a, b) => a.sh - b.sh || (a.key < b.key ? -1 : a.key > b.key ? 1 : 0));
          if (!pool.has(el)) pool.set(el, []);
          const lots = pool.get(el);
          const rule = ruleFor(el, sc);
          const srcs = elementSources.get(el) || [];
          /** plans a purchase of q units (at least the source's minimum order): ordered `od` (null = in time to arrive
           *  by `arrive`, but not before the plan start) and arriving `arrive` (null = the order date + lead time) */
          const plan = (q, od, arrive, why) => {
            const s = T.chooseSource(srcs, rule ? rule.supplier : '@worst', q, (x, qq) => landedAt(x, qq, od ?? arrive));
            if (!s) return null;
            q = Math.ceil(Math.max(q, moqOf(s)) - 1e-9);
            if (!(q > 0)) return null;
            if (od === null) {
              // in time for the shipment if the plan allows; otherwise ordered at the plan start, arriving after it
              od = Math.max(planStart || -Infinity, arrive - n(s.LeadTime));
              if (od + n(s.LeadTime) > arrive) { arrive = od + n(s.LeadTime); why += ' (arrives after the shipment date: the plan starts too late to order in time)'; }
            }
            if (arrive === null) arrive = od + n(s.LeadTime);
            const row = { PurchaseID: 'PLAN-' + (++planSeq.n), Scenario: sc, Version: ver || null, Status: 'Planned', OrderDate: od, ElementID: el, SourceID: s.SourceID,
              Qty: q, UnitCost: null, DeliveryDate: arrive, ProductID: null, Ref: rule ? 'Rule ' + rule.id : 'Replenish', Note: why };
            planned.push(row);
            const pi = purchaseInfo(row);
            const lot = { date: arrive, left: q, unit: lotUnit(pi, sc), supplier: pi.part.supplier };
            const at = lots.findIndex(l => l.date > arrive);
            lots.splice(at < 0 ? lots.length : at, 0, lot);
            return lot;
          };
          const leadOf = () => { const s = T.chooseSource(srcs, rule ? rule.supplier : '@worst', 0, (x, qq) => landedAt(x, qq, planStart)); return s ? n(s.LeadTime) : 0; };
          const inStock = until => lots.reduce((t, l) => t + (l.date <= until ? l.left : 0), 0);
          let i = 0;
          const demandBetween = (a, b) => { let t = 0; for (let j = i; j < dem.length; j++) { if (dem[j].sh > b) break; if (dem[j].sh >= a) t += dem[j].qty; } return t; };
          const reviewAt = t => {
            if (!rule || !/^(minimum|cover|monthly)/i.test(rule.method)) return;
            const L = leadOf(), arrive = t + L;
            const proj = inStock(arrive) - demandBetween(t, arrive);
            let q = 0, why = '';
            if (/^minimum/i.test(rule.method)) { if (proj < rule.min) { q = rule.min - proj; why = `Below the minimum level of ${T.formatQty(rule.min)}`; } }
            else if (/^cover/i.test(rule.method)) {
              const target = demandBetween(arrive + 1, T.addMonths(arrive, Math.max(1, rule.months || 1))) * (1 + rule.buffer);
              if (proj < target) { q = target - proj; why = `To cover ${rule.months || 1} month${(rule.months || 1) === 1 ? '' : 's'} of sales${rule.buffer ? ` + ${Math.round(rule.buffer * 100)}%` : ''}`; }
            } else if (rule.repeat > 0) { q = rule.repeat; why = 'Monthly repeat'; }
            if (q > 1e-9) plan(q, t, null, why);
          };
          const takeFor = d => {
            let need = d.qty;
            const a = alloc.get(d.key) || { bySupplier: new Map(), short: new Map() };
            const take = lot => {
              const q = Math.min(lot.left, need); lot.left -= q; need -= q;
              const k = el + '\u0001' + (lot.supplier || ''), x = a.bySupplier.get(k) || { el, supplier: lot.supplier, gbp: 0, qty: 0 };
              x.gbp += q * lot.unit; x.qty += q; a.bySupplier.set(k, x);
            };
            for (const lot of lots) { if (need <= 1e-9) break; if (lot.date > d.sh || lot.left <= 1e-9) continue; take(lot); }
            // short: replenish (the order's Supply is "Stock", or blank with a rule that says so; plans only), else buy for the order
            const replenish = sc !== 'Actual' && (d.fulfil === 'stock' || (d.fulfil === '' && rule && /^replenish/i.test(rule.fallback)));
            const sn = d.fulfil === 'stock' ? supply.get(d.key.split('|')[0]) : null;
            const fromLots = d.qty - need;
            let got = 0;
            if (need > 1e-9 && replenish) {
              const before = need;
              const lot = plan(need, null, d.sh, `Short for order ${d.key.split('|')[0]}`);
              if (lot) { take(lot); got = before - need; }
              else if (sn && !sn.reasons.some(x => x.startsWith('No active source'))) sn.reasons.push(`No active source for ${elName.get(el) || el}, so its shortfall is bought for the order`);
            }
            if (sn) { sn.units += d.qty; sn.fromStock += fromLots; sn.planned += got; sn.short += Math.max(0, need); }
            a.short.set(el, (a.short.get(el) || 0) + Math.max(0, need));
            alloc.set(d.key, a);
          };
          // a stock-take or adjustment: a loss comes out of the lots oldest first (FIFO) at their cost, capped at the stock
          // held; a gain is a new lot on the date, at its own cost, else the element's latest lot cost, else its worst case
          const adjust = a => {
            const date = n(a.Date), held = inStock(date), count = /^count/i.test(String(a.Kind || ''));
            let delta = count ? n(a.CountedQty) - held : n(a.Qty);
            const res = { id: a.AdjustmentID, scenario: sc, version: ver, elementId: el, date, kind: count ? 'Count' : 'Adjust',
              reason: a.Reason || (count ? 'Stock-take' : 'Other'), countRef: a.CountRef || null, book: held, counted: count ? n(a.CountedQty) : null, qty: 0, gbp: 0, capped: false };
            if (delta < -1e-9) {
              if (-delta > held + 1e-9) { res.capped = true; delta = -held; }
              let need = -delta, gbp = 0;
              for (const lot of lots) {
                if (need <= 1e-9) break;
                if (lot.date > date || lot.left <= 1e-9) continue;
                const q = Math.min(lot.left, need); lot.left -= q; need -= q; gbp += q * lot.unit;
              }
              res.qty = -(-delta - need); res.gbp = -gbp;
            } else if (delta > 1e-9) {
              let unit = null;
              if (!blankV(a.UnitCost)) unit = n(a.UnitCost) * rateOf(a.Currency || base);
              else for (const l of lots) if (l.date <= date && l.unit > 0) unit = l.unit;   // lots are in date order: the latest wins
              if (unit === null) unit = worstLanded(el, date);
              const lot = { date, left: delta, unit, supplier: null };
              const at = lots.findIndex(l => l.date > date);
              lots.splice(at < 0 ? lots.length : at, 0, lot);
              res.qty = delta; res.gbp = delta * unit;
            }
            if (res.capped) warnings.push(`Stock adjustment ${a.AdjustmentID} (${sc}${ver ? ' ' + ver : ''}): removes more ${elName.get(el) || el} than was in stock, so only the ${T.formatQty ? T.formatQty(held) : held} held are written off`);
            adjustResults.push(res);
          };
          const adj = poolAdjusts.get(el) || [];
          let snapped = !(snap && bookAt.date);
          const takeSnap = () => {
            if (snapped) return; snapped = true;
            let qty = 0, value = 0;
            for (const l of lots) if (l.date <= bookAt.date && l.left > 1e-9) { qty += l.left; value += l.left * l.unit; }
            bookAt.items.set(el, { qty, value });
          };
          // planned loss at each month end: the stock held × the year's rate ÷ 12, out of the oldest lots
          const rate = lossRate(el, sc);
          const losses = rate > 0 ? monthEnds : [];
          const loseAt = d => {
            const held = inStock(d);
            let need = held * rate / 12, gbp = 0;
            if (need <= 1e-9) return;
            const want = need;
            for (const lot of lots) {
              if (need <= 1e-9) break;
              if (lot.date > d || lot.left <= 1e-9) continue;
              const q = Math.min(lot.left, need); lot.left -= q; need -= q; gbp += q * lot.unit;
            }
            adjustResults.push({ id: 'Planned loss', scenario: sc, version: ver, elementId: el, date: d, kind: 'Loss', reason: 'Planned loss', countRef: null,
              book: held, counted: null, qty: -(want - need), gbp: -gbp, capped: false });
          };
          // events in date order; on one day: the rule review, then shipments, the month-end loss, then counts and
          // adjustments (the close of the day)
          let r = 0, j = 0, lz = 0;
          while (i < dem.length || (rule && r < reviews.length) || j < adj.length || lz < losses.length) {
            const tr = rule && r < reviews.length ? reviews[r] : Infinity;
            const td = i < dem.length ? dem[i].sh : Infinity;
            const tl = lz < losses.length ? losses[lz] : Infinity;
            const ta = j < adj.length ? n(adj[j].Date) : Infinity;
            if (!snapped && Math.min(tr, td, tl, ta) > bookAt.date) takeSnap();
            if (tr <= td && tr <= tl && tr <= ta) { reviewAt(tr); r++; }
            else if (td <= tl && td <= ta) { takeFor(dem[i]); i++; }
            else if (tl <= ta) { loseAt(tl); lz++; }
            else { adjust(adj[j]); j++; }
          }
          takeSnap();
        }
      }
    }

    // ================================================================== orders
    for (const o of tb.Orders.rows) {
      if (!o.ID) continue;
      if (o['Entry Status'] && o['Entry Status'] !== 'Active') continue;
      const sc = o.RepCat;
      if (!sc) { warnings.push(`Order ${o.ID}: status "${o.Status}" has no scenario, so it's left out`); continue; }
      if (!n(o['Shipment Date'])) { warnings.push(`Order ${o.ID}: no shipment date yet (recalculate the workbook), so it's left out`); continue; }
      const adj = adjusted(sc);
      const sp = adj && !o['SP Override'] ? 1 + SP : 1, cp = adj ? 1 + CP : 1;
      const V = n(o['Order Value']) * sp;
      const C = n(o['Order Cost']) * cp;
      const sign = o.Type === 'Return' ? -1 : 1, qty = n(o.Quantity);
      // Returns and unit fees: the order's own values when it has them (blank = use the contract terms, live).
      // Actuals take only what's on the order.
      const blank = x => x === null || x === undefined || x === '';
      const ownReturns = !blank(o['Returns Enabled']), ownFee = !blank(o['Unit Fee']) || !blank(o['Unit Fee Basis']);
      const ownDiscount = !blank(o.Discount) || !!o['SP Override'];
      const liveTerms = terms && adj;
      const cust = o['Customer ID'];
      const step = stepOf(o['Order Freq']);
      const times = step ? Math.max(1, Math.round(n(o.Repeats)) || 1) : 1;
      for (let k = 0; k < times; k++) {
        const sh = T.addMonths(o['Shipment Date'], k * step);
        const od = n(o['Order Date']) ? T.addMonths(o['Order Date'], k * step) : sh;   // terms valid on the order date apply
        // Customer pays: their payment term (days, or days after the end of the month) plus the debtor delay.
        // Without any payment term: the workbook's date, moved by a case's change in the debtor delay.
        const pay = terms ? terms.payment(cust, od) : null;
        // late payment (Interest term, every scenario): paid this many days after it's due
        const lp = terms ? terms.late(cust, od) : null, lateDays = lp ? Math.max(0, n(lp.days)) : 0;
        const settle = (pay ? T.payDate(sh, pay) + n(v._DebtorDelay)
          : ((o['Customer Settlement Date'] ? T.addMonths(o['Customer Settlement Date'], k * step) + debtorShift : null) ?? sh)) + lateDays;
        const paySupp = (o['Purchase Settlement Date'] ? T.addMonths(o['Purchase Settlement Date'], k * step) + creditorShift : null) ?? sh;
        // Trade discount: the order's own (in its Order Value), or the customer's Discount term (plans only)
        const dt = !ownDiscount && liveTerms ? terms.discount(cust, od) : null;
        const D = dt ? V * n(dt.pct) : 0;
        const Vn = V - D;   // the invoiced value, after any trade discount
        let R = 0, retBy = sh, F = 0, rt = null, fts = [];
        if (ownReturns) {
          R = n(o['Returns Value']) * sp;
          retBy = o['Latest Returns Date'] ? T.addMonths(o['Latest Returns Date'], k * step) : sh;
        } else if (liveTerms && o.Type !== 'Return') {
          rt = terms.returns(cust, od);
          if (rt) { R = Vn * n(rt.pct); retBy = sh + n(rt.days); }
        }
        if (ownFee) F = n(o['Unit Fees']) * (o['Unit Fee Basis'] === '%' ? sp : 1);
        else if (liveTerms) {
          // every fee term that applies (several can run at once), each its own line
          fts = terms.fees(cust, od, [o['Product ID'], skuOf.get(o['Product ID']), o['Product Ordered']])
            .map(ft => ({ ft, amt: ft.pct ? Vn * ft.pct : qty * n(ft.perUnit) * sign })).filter(x => x.amt);
        }
        // licence: per unit as the workbook works it out; a % is of the order value less returns
        const L = o['Licence Basis'] === '£/unit' ? n(o['Licence Amount']) : (Vn - R) * n(o['Licence Fee']);
        const base = { Scenario: sc, Version: o.Version, Source: 'Order', SourceID: times > 1 ? `${o.ID}/${k + 1}` : o.ID,
          Customer: o.Customer, CustomerType: o['Cust Type'], Product: o['Product Ordered'], SKU: skuOf.get(o['Product ID']) || null, Status: o.Status,
          Currency: curOf(o.Currency) };
        Object.assign(base, familyOf(o['Product ID']) || { Family: o['Product Ordered'] || null });
        // Sales, invoiced on shipment (at the list value; a trade discount from the terms is its own line)
        const vs = vat.sale(cust, sh);   // the VAT rate on this invoice (0 when we aren't registered)
        const vc = vat.bought(cust, sh);   // the VAT the customer adds when they charge us (fees, marketing contributions)
        const gross = Vn * (1 + vs);
        add(Object.assign({}, base, { Section: 'Revenue', Line: 'Sales', Period: sh, Amount: V, VAT: V * vs, Balance: 'Debtors', Cash: 0, Quantity: n(o.Quantity) * (o.Type === 'Return' ? -1 : 1) }));
        if (D) add(Object.assign({}, base, { Section: 'Revenue', Line: 'Trade discounts', Period: sh, Amount: -D, VAT: -D * vs, Balance: 'Debtors', Cash: 0, Term: dt.term.Name }));
        // Deposit (every scenario, like the payment term): part of the order, with its VAT, paid around the order date
        const dp = terms && Vn > 0 ? terms.deposit(cust, od) : null;
        const depShare = dp && n(dp.pct) > 0 ? Math.min(1, n(dp.pct)) : 0;
        if (depShare) add(Object.assign({}, base, { Section: 'Revenue', Line: 'Sales', Period: sh, CashPeriod: od + n(dp.days), Cash: gross * depShare, Balance: 'Debtors', Term: dp.term.Name }));
        const restShare = 1 - depShare, rest = gross * restShare;   // invoiced and paid on the payment term
        // Factoring: the customer's Factoring term (advance 0 and fee 0 = not factored), otherwise the Dashboard values
        const fct = terms ? terms.factoring(cust, od) : null;
        const fA = fct ? n(fct.advance) : fd, fB = fct ? Math.max(0, 1 - n(fct.advance) - n(fct.fee)) : fs;
        const factored = fct ? n(fct.advance) + n(fct.fee) > 0 : factoring;
        // Settlement discount (plans, not factored): the share that takes it pays early, less the discount
        const sd = liveTerms && !factored && Vn > 0 && restShare > 0 ? terms.settlement(cust, od) : null;
        const early = sd && sd.pct && sd.takeUp ? Math.min(settle, sh + n(sd.days)) : null;
        let atSettle = 0;   // what the customer pays on the (late) settlement date
        if (!rest) { /* all paid as a deposit */ }
        else if (factored) {
          if (fA) add(Object.assign({}, base, { Section: 'Revenue', Line: 'Sales', Period: sh, CashPeriod: sh, Cash: rest * fA, Balance: 'Debtors' }));
          if (fB) add(Object.assign({}, base, { Section: 'Revenue', Line: 'Sales', Period: settle, CashPeriod: settle, Cash: rest * fB, Balance: 'Debtors' }));
          const fee = rest * (1 - fA - fB);
          if (fee) add(Object.assign({}, base, { Section: 'Finance', Line: 'Factoring fees', Period: settle, Amount: -fee, Balance: 'Debtors', Term: fct ? fct.term.Name : null }));
        } else if (early !== null) {
          const share = sd.takeUp, X = Vn * restShare * share * n(sd.pct);
          add(Object.assign({}, base, { Section: 'Revenue', Line: 'Sales', Period: early, CashPeriod: early, Cash: rest * share, Balance: 'Debtors' }));
          if (share < 1) add(Object.assign({}, base, { Section: 'Revenue', Line: 'Sales', Period: settle, CashPeriod: settle, Cash: rest * (1 - share), Balance: 'Debtors' }));
          add(Object.assign({}, base, { Section: 'Finance', Line: 'Settlement discounts', Period: early, Amount: -X, VAT: -X * vs, CashPeriod: early, Cash: -X * (1 + vs), Balance: 'Debtors', Term: sd.term.Name }));
          atSettle = rest * (1 - share);
        } else {
          add(Object.assign({}, base, { Section: 'Revenue', Line: 'Sales', Period: settle, CashPeriod: settle, Cash: rest, Balance: 'Debtors' }));
          atSettle = rest;
        }
        // Late payment interest (plans, not factored): income on what's paid late, for the days late, received with it
        if (liveTerms && lp && n(lp.rate) && lateDays && atSettle > 0) {
          const I = atSettle * n(lp.rate) * lateDays / 365;
          add(Object.assign({}, base, { Section: 'Finance', Line: 'Late payment interest', Period: settle, Amount: I, CashPeriod: settle, Cash: I, Balance: 'Bank', Term: lp.term.Name }));
        }
        // Returns: credited when the return window closes, deducted from what the customer pays
        if (R) add(Object.assign({}, base, { Section: 'Revenue', Line: 'Returns', Period: retBy, Amount: -R, VAT: -R * vs, CashPeriod: Math.max(settle, retBy), Cash: -R * (1 + vs), Balance: 'Debtors', Term: rt ? rt.term.Name : null }));
        // Customer unit fees: the customer's charge to us (with their VAT), deducted from what the customer pays
        const feeRow = (amt, term) => add(Object.assign({}, base, { Section: 'Cost of sales', Line: 'Customer fees', Period: sh, Amount: -amt * (1 + vc.cost), VAT: -amt * vc.vat,
          CashPeriod: settle, Cash: -amt * (1 + vc.vat + vc.cost), Balance: 'Debtors', Term: term }));
        if (F) feeRow(F, null);
        for (const { ft, amt } of fts) feeRow(amt, ft.term.Name);
        // Customer rebate: collected here, worked out per period below (net sales = invoiced less returns)
        if (liveTerms) {
          const rb = terms.rebate(cust, od);
          if (rb && rb.pct) rebateBase(rb, 'Customer', base, sh, Vn - R, cust, null, { vat: vs, cost: 0 });
          // marketing contribution: a share of net sales, paid to the customer after each period
          const mc = terms.marketing(cust, od);
          if (mc && mc.pct) rebateBase(mc, 'Marketing', base, sh, Vn - R, cust, null, vc);
          // royalties to licensors on this product (unless the order has its own licence fee)
          if (!L) for (const ry of terms.royalties([o['Product ID'], skuOf.get(o['Product ID']), o['Product Ordered']], od)) {
            const amt = ry.pct ? (Vn - R) * ry.pct : qty * n(ry.perUnit) * sign;
            if (amt) rebateBase(ry, 'Royalty', Object.assign({}, base, { Supplier: (entById.get(ry.entityId) || {}).Name || ry.entityId }), sh, amt, ry.entityId, null, vat.bought(ry.entityId, sh));
          }
        }
        // Product cost, when the order ships. What stock covers (allocated above, oldest lots first) is cost of sales at
        // the landed cost paid for it, out of stock. The rest is bought for the order: each element at the price break its
        // quantity reaches, in its source's currency, against its supplier and paid on their terms from the purchase invoice.
        const needs = needsOf(o['Product ID']);
        if (needs) {
          const units = qty * sign, absU = Math.abs(units);
          const inv = n(o['Purchase Inv date']) ? T.addMonths(o['Purchase Inv date'], k * step) : sh;
          const al = alloc.get(`${o.ID}|${k}`);
          // from stock: one row per element and lot supplier, with the element units taken (Quantity)
          if (al) for (const x of al.bySupplier.values()) {
            const ac = accountFor(x.el);
            if (x.gbp) add(Object.assign({}, base, { Section: 'Cost of sales', Line: ac.line, Account: ac.account, Supply: 'From stock', Period: sh, Amount: -x.gbp, Cash: 0, Balance: 'Stock', Currency: 'GBP',
              Supplier: x.supplier || null, Element: elName.get(x.el) || x.el, Quantity: x.qty }));
          }
          // bought for the order: Quantity = the element units bought, Saving = against buying them at the first price break
          for (const p of orderParts(needs, absU, al ? (el, need) => (al.short.has(el) ? al.short.get(el) : need) : null)) {
            const amt = p.amount * sign * cp;
            if (!amt) continue;
            const one = p.elements.size === 1 ? [...p.elements][0] : null;
            bookSupplier(Object.assign({}, base, { Supply: 'Bought for order' }), p, amt, od, inv, sh, 'Cost of sales', p.line, liveTerms,
              { Account: p.account, Quantity: p.qty * sign, Saving: p.saving * sign * cp, Element: one ? elName.get(one) || one : null });
            // import duty (every scenario): the supplier's Import duty term, a % of the cost in GBP (scaled like the cost)
            // plus a charge per element unit, paid to customs in GBP; the supplier is paid the net cost above
            const du = terms && p.supplierId ? terms.duty(p.supplierId, od) : null;
            let duty = 0;
            if (du && (du.pct || du.perUnit)) {
              duty = (p.gbp * cp * n(du.pct) + p.qty * n(du.perUnit)) * sign;
              if (duty) add(Object.assign({}, base, { Supplier: p.supplier }, { Section: 'Cost of sales', Line: 'Import duty', Account: 'Customs', Period: sh, Amount: -duty,
                CashPeriod: inv + n(du.days), Cash: -duty, Balance: 'Creditors', Currency: 'GBP', Term: du.term.Name }));
            }
            // import VAT that can't be reclaimed (an overseas supplier while we aren't registered): on the goods plus duty, paid to customs
            const iv = vat.importVat(p.supplierId, sh) * (p.gbp * cp * sign + duty);
            if (iv) add(Object.assign({}, base, { Supplier: p.supplier }, { Section: 'Cost of sales', Line: 'Import duty', Account: 'Customs (import VAT)', Period: sh, Amount: -iv,
              CashPeriod: inv + (du ? n(du.days) : 0), Cash: -iv, Balance: 'Creditors', Currency: 'GBP' }));
          }
        } else if (C) add(Object.assign({}, base, { Section: 'Cost of sales', Line: accountFor(null).line, Account: accountFor(null).account, Supply: 'Bought for order', Period: sh, Amount: -C * (1 + vat.bought(null, sh).cost), VAT: -C * vat.bought(null, sh).vat, CashPeriod: paySupp, Cash: -C * (1 + vat.bought(null, sh).charged), Balance: 'Creditors' }));
        // Licence fees: paid to the licensor after the creditor delay (an order doesn't name its licensor, so the default VAT applies)
        const vl = vat.bought(null, sh);
        if (L) add(Object.assign({}, base, { Section: 'Cost of sales', Line: 'Licence fees', Period: sh, Amount: -L * (1 + vl.cost), VAT: -L * vl.vat, CashPeriod: sh + n(v._CreditorDelay), Cash: -L * (1 + vl.charged), Balance: 'Creditors' }));
      }
    }

    // Stock purchases: the supplier is owed the cost from delivery and paid on their terms (Section Stock, line Stock
    // purchases, Balance Creditors); the same cost goes into stock (Balance Stock), so there's no profit or loss until
    // it's sold. Import duty is paid to customs and is part of the stock's cost. Each scenario the purchase is in.
    for (const p of purchases.concat(planned)) {   // stored purchases, and those the stock rules planned (Status Planned)
      const pi = purchaseInfo(p);
      const name = elName.get(p.ElementID) || p.ElementID;
      for (const sc of purchaseScenarios(p)) {
        const cpS = adjusted(sc) ? 1 + CP : 1, X = pi.unit * pi.q * cpS;
        const b = { Scenario: sc, Version: p.Version, Source: 'Stock', SourceID: p.PurchaseID, Account: name, Element: name, Status: p.Status || 'Ordered',
          Product: p.ProductID ? (prodById.get(p.ProductID) || {}).Name || null : null, SKU: p.ProductID ? skuOf.get(p.ProductID) || null : null };
        // Saving: against buying the same units at the first price break
        bookSupplier(b, pi.part, X, pi.od, pi.delivery, pi.delivery, 'Stock', 'Stock purchases', adjusted(sc) && !!terms, { Saving: (unitAt(pi.s, 0) - pi.unit) * pi.q * cpS });
        // into stock: Quantity = the units bought
        add(Object.assign({}, b, { Supplier: pi.part.supplier, Currency: pi.part.cur, Section: 'Stock', Line: 'Stock purchases', Period: pi.delivery, Amount: X * (1 + pi.vatCost), Cash: 0, Balance: 'Stock', Quantity: pi.q }));
        let dutyIn = 0;
        if (pi.du && (pi.du.pct || pi.du.perUnit)) {
          const D = X * rateOf(pi.s.Currency) * n(pi.du.pct) + pi.q * n(pi.du.perUnit);
          dutyIn = D;
          if (D) {
            const d = Object.assign({}, b, { Supplier: pi.part.supplier, Currency: 'GBP', Section: 'Stock', Line: 'Import duty', Period: pi.delivery, Term: pi.du.term.Name, Quantity: null });
            add(Object.assign({}, d, { Account: 'Customs', Amount: -D, CashPeriod: pi.delivery + n(pi.du.days), Cash: -D, Balance: 'Creditors' }));
            add(Object.assign({}, d, { Amount: D, Cash: 0, Balance: 'Stock' }));
          }
        }
        // import VAT that can't be reclaimed is part of the stock's cost too
        const IV = pi.importVat * (X * rateOf(pi.s.Currency) + dutyIn);
        if (IV) {
          const d = Object.assign({}, b, { Supplier: pi.part.supplier, Currency: 'GBP', Section: 'Stock', Line: 'Import duty', Period: pi.delivery, Quantity: null });
          add(Object.assign({}, d, { Account: 'Customs (import VAT)', Amount: -IV, CashPeriod: pi.delivery + (pi.du ? n(pi.du.days) : 0), Cash: -IV, Balance: 'Creditors' }));
          add(Object.assign({}, d, { Amount: IV, Cash: 0, Balance: 'Stock' }));
        }
      }
    }
    // Opening stock: in stock at the plan start in every scenario, matched by an opening balance (equity), not profit
    for (const o of openings) for (const sc of scenarios) {
      add({ Scenario: sc, Source: 'Stock', SourceID: o.OpeningID || o.ElementID, Section: 'Stock', Line: 'Opening stock', Account: elName.get(o.ElementID) || o.ElementID,
        Element: elName.get(o.ElementID) || o.ElementID, Quantity: n(o.Qty), Period: planStart, Amount: n(o.Qty) * openingUnit(o), Cash: 0, Balance: 'Stock', Currency: 'GBP' });
    }
    // Stock-takes and adjustments: the variance at cost in and out of stock, against Cost of sales (no cash, no VAT)
    for (const x of adjustResults) {
      if (Math.abs(x.qty) < 1e-9) continue;
      add({ Scenario: x.scenario, Version: x.version || null, Source: 'Stock', SourceID: x.id, Section: 'Cost of sales', Line: 'Stock adjustments', Account: 'Stock adjustments',
        Element: elName.get(x.elementId) || x.elementId, Quantity: x.qty, Period: x.date, Amount: x.gbp, Cash: 0, Balance: 'Stock', Currency: 'GBP',
        Status: x.kind, Adjustment: x.reason });
    }

    // Periodic terms by period, counted from the plan start: accrued in each month, paid the given days after the period ends
    if (periodic.size) {
      let first = Infinity;
      for (const g of periodic.values()) for (const m of g.months.keys()) if (m < first) first = m;
      const anchor = T.monthStart(planStart || first);
      const ym = s => { const p = ymd(s); return p[0] * 12 + p[1]; };
      for (const g of periodic.values()) {
        const per = new Map();   // period index -> [[month, amount]]
        for (const [m, amt] of g.months) {
          const i = Math.floor((ym(m) - ym(anchor)) / g.rb.months);
          if (!per.has(i)) per.set(i, []);
          per.get(i).push([m, amt]);
        }
        for (const [i, list] of per) {
          const total = list.reduce((s, x) => s + x[1].a, 0);
          if (total <= 0 || (g.rb.threshold && total < g.rb.threshold)) continue;
          const payOn = T.addMonths(anchor, (i + 1) * g.rb.months) - 1 + n(g.rb.days);   // last day of the period + days
          for (const [m, x] of list) {
            const k = g.kind === 'Royalty' ? 1 : n(g.rb.pct);
            const cost = (x.a + x.cost) * k, tax = x.vat * k;   // what we bear (with VAT that can't be reclaimed), and the VAT on the return
            const sums = sg => ({ Period: m, Amount: sg * cost, VAT: sg * tax, CashPeriod: payOn, Cash: sg * (cost + tax) });
            if (g.kind === 'Royalty') add(Object.assign({}, g.base, { Section: 'Cost of sales', Line: 'Royalties', Balance: 'Creditors' }, sums(-1)));
            else if (g.kind === 'Marketing') add(Object.assign({}, g.base, { Section: 'Overheads', Line: 'Marketing contributions', Account: 'Marketing contributions', Balance: 'Creditors' }, sums(-1)));
            else if (g.kind === 'Customer') add(Object.assign({}, g.base, { Section: 'Revenue', Line: 'Rebates', Balance: 'Debtors' }, sums(-1)));
            else add(Object.assign({}, g.base, { Section: 'Cost of sales', Line: 'Supplier rebates', Balance: 'Creditors' }, sums(1)));
          }
        }
      }
    }

    // Marketing as a share of revenue (paid in the month)
    const mktPct = n(v.MarketingSpendPct);
    if (mktPct) {
      const rev = new Map();
      for (const r of rows) if (r.Section === 'Revenue' && r.Amount) { const k = `${r.Scenario}|${r.Version || ''}|${r.Period}|${r.Currency}`; rev.set(k, (rev.get(k) || 0) + r.Amount); }
      for (const [k, total] of rev) {
        const [sc, ver, p, cur] = k.split('|');
        const amt = total * mktPct * (adjusted(sc) ? 1 + MKT : 1), vm = vat.bought(null, +p);
        add({ Scenario: sc, Version: ver, Source: 'Marketing', SourceID: 'MarketingSpend', Section: 'Overheads', Line: 'ADVERTISING_PROMOTION', Account: 'Marketing (share of revenue)', Period: +p, Amount: -amt * (1 + vm.cost), VAT: -amt * vm.vat, CashPeriod: +p, Cash: -amt * (1 + vm.charged), Balance: 'Bank', Currency: cur });
      }
    }

    // ================================================================== overheads
    const accById = new Map(tb.Accounts.rows.map(a => [a.AccountID, a]));
    const grpById = new Map((tb.AccountGroups ? tb.AccountGroups.rows : []).map(g => [g.GroupID, g]));
    const suppDays = new Map(tb.Entities.rows.map(e => [e.EntityID, e.PaymentDays]));
    const entName = new Map(tb.Entities.rows.map(e => [e.EntityID, e.Name]));
    const isMarketing = (grp, name) => grp.GroupID === 'G09' || name === 'ADVERTISING_PROMOTION';   // by ID, so renaming the group keeps it
    for (const o of tb.Overheads.rows) {
      if (!o.OverheadID || !o.Scenario || !n(o.StartDate)) continue;
      const acc = accById.get(o.AccountID);
      if (!acc) { warnings.push(`Overhead ${o.OverheadID}: account ${o.AccountID} not found, so it's left out`); continue; }
      const grp = grpById.get(acc.GroupID) || {};
      const section = grp.Section || acc.Section || 'Overheads';
      const group = grp.Name || acc.Group || '';
      let amount = n(o.Amount);   // in the overhead's own currency
      if (adjusted(o.Scenario)) amount *= (1 + OOC) * (isMarketing(grp, group) ? 1 + MKT : 1);
      // VAT: the line's own rate, else the supplier's, else the business's; none from a supplier who isn't registered.
      // Other income is our own charge, so there our registration decides.
      const income = section === 'Other income';
      const vatOn = d => (income ? vat.income(o.SupplierID, d, o.VatRate) : vat.bought(o.SupplierID, d, o.VatRate));
      // paid after the overhead's own pay days, or its supplier's payment term on the date, or the creditor delay
      const ownDays = o.PayDays !== null && o.PayDays !== '' && o.PayDays !== undefined;
      const paidOn = d => {
        if (ownDays) return d + n(o.PayDays);
        const pt = terms && o.SupplierID ? terms.payment(o.SupplierID, d) : null;
        const lt = terms && o.SupplierID ? terms.late(o.SupplierID, d) : null, late = lt ? Math.max(0, n(lt.days)) : 0;   // paid late (Interest term)
        if (pt && (pt.days || pt.eom)) return T.payDate(d, pt) + late;
        return d + late + (o.SupplierID && n(suppDays.get(o.SupplierID)) ? n(suppDays.get(o.SupplierID)) : n(v._CreditorDelay));
      };
      const step = stepOf(o.Frequency);
      const dates = step ? T.occurrences(o.StartDate, n(o.EndDate) || planEnd, step) : [n(o.StartDate)];
      dates.forEach((d, i) => { const vo = vatOn(d); add({
        Scenario: o.Scenario, Version: o.Version, Source: 'Overhead', SourceID: dates.length > 1 ? `${o.OverheadID}/${i + 1}` : o.OverheadID,
        Section: section === 'Other income' ? 'Other income' : section, Line: group, Account: acc.Name,
        Period: d, Amount: -amount * (1 + vo.cost), VAT: -amount * vo.vat, CashPeriod: paidOn(d), Cash: -amount * (1 + vo.charged), Balance: 'Creditors',
        Supplier: o.SupplierID ? entName.get(o.SupplierID) : null, Currency: o.Currency
      }); });
    }

    // ================================================================== payroll (paid in the month)
    for (const e of tb.Employees.rows) {
      if (!e.EmployeeID || !n(e.StartDate)) continue;
      const scs = !e.Scenario || e.Scenario === 'All' ? scenarios : [e.Scenario];
      const from = Math.max(n(e.StartDate), planStart), to = Math.min(n(e.EndDate) || planEnd, planEnd);
      if (from > to) continue;
      // worked out here (not read from the Employees columns) so a case can change the pay review or NI;
      // the same formulas as the Employees sheet: salary after Pay_Adjust, employer NI above the weekly threshold
      const adjSal = n(e.Salary) * (1 + n(v.Pay_Adjust));
      const parts = [['Salaries', adjSal / 12], ['Employer NI', Math.max(0, adjSal / 52 - n(v._NIEmployer)) * n(v._NIEmployerRate) * 52 / 12],
        ['Employer pension', adjSal * n(e.PensionPct) / 12], ['Bonus and benefits', (n(e.Bonus) + n(e.Healthcare) + n(e.OtherBenefit)) / 12]];
      for (const sc of scs) for (const m of T.monthsBetween(from, to)) for (const [line, amt] of parts) {
        if (amt) add({ Scenario: sc, Source: 'Payroll', SourceID: e.EmployeeID, Section: 'Payroll', Line: line, Account: e.Name, Period: m, Amount: -amt, CashPeriod: m, Cash: -amt, Balance: 'Bank', Currency: e.Currency });
      }
    }

    // ================================================================== funding
    for (const f of (tb.Funding ? tb.Funding.rows : [])) {
      if (!f.FundingID || !f.Scenario || !n(f.StartDate) || !n(f.Amount)) continue;
      const step = stepOf(f.Frequency);
      const dates = step ? T.occurrences(f.StartDate, n(f.EndDate) || planEnd, step) : [n(f.StartDate)];
      const base = { Scenario: f.Scenario, Version: f.Version, Source: 'Funding', SourceID: f.FundingID, Account: f.Source, Currency: f.Currency };
      for (const d of dates) {
        const a = n(f.Amount);
        if (f.Type === 'Equity') add(Object.assign({}, base, { Section: 'Funding', Line: 'Share capital', Period: d, CashPeriod: d, Cash: a, Balance: 'Equity' }));
        else if (f.Type === 'Grant') add(Object.assign({}, base, { Section: 'Other income', Line: 'Grants', Period: d, Amount: a, CashPeriod: d, Cash: a, Balance: 'Bank' }));
        else if (f.Type === 'Loan') {
          add(Object.assign({}, base, { Section: 'Funding', Line: 'Loans received', Period: d, CashPeriod: d, Cash: a, Balance: 'Loans' }));
          const months = Math.max(1, Math.round(n(f.RepayMonths)) || 1), rate = n(f.InterestPct) / 12;
          let bal = a;
          for (let i = 1; i <= months; i++) {
            const m = T.addMonths(d, i);
            const interest = bal * rate, principal = a / months;
            if (interest) add(Object.assign({}, base, { Section: 'Finance', Line: 'Loan interest', Period: m, Amount: -interest, CashPeriod: m, Cash: -interest, Balance: 'Bank' }));
            add(Object.assign({}, base, { Section: 'Funding', Line: 'Loan repayments', Period: m, CashPeriod: m, Cash: -principal, Balance: 'Loans' }));
            bal -= principal;
          }
        }
      }
    }

    // ================================================================== VAT returns (calendar quarters, paid 1 month 7 days after the quarter)
    if (rows.some(r => r.VAT)) {
      const due = new Map();   // scenario|version|quarterEnd -> VAT owed
      for (const r of rows) {
        if (!r.VAT) continue;
        const p = ymd(r.Period); const qEnd = T.dateToSerial(new Date(Date.UTC(p[0], Math.floor(p[1] / 3) * 3 + 3, 0)));
        // per currency too, so every row stays in one currency (the report converts the total)
        const k = `${r.Scenario}|${r.Version || ''}|${qEnd}|${r.Currency}`;
        due.set(k, (due.get(k) || 0) + r.VAT);
      }
      for (const [k, owed] of due) {
        const [sc, ver, qEnd, cur] = k.split('|');
        const pay = T.addMonths(+qEnd + 1, 1) + 6;
        add({ Scenario: sc, Version: ver, Source: 'VAT', SourceID: 'Q' + T.formatDate(+qEnd).slice(3), Section: 'VAT', Line: owed >= 0 ? 'VAT paid' : 'VAT refunded', Period: pay, CashPeriod: pay, Cash: -owed, Balance: 'VAT', Currency: cur });
      }
    }

    rows.sort((a, b) => String(a.Scenario).localeCompare(b.Scenario) || String(a.Version || '').localeCompare(b.Version || '') || a.Period - b.Period || String(a.Source).localeCompare(b.Source));
    return { rows, warnings, counts, planned, supply: [...supply.values()], adjustments: adjustResults, ignoredStock,
      book: bookAt ? { date: bookAt.date, pool: bookAt.pool, items: bookAt.items } : null };
  };

  /** Ledger rows converted into one currency for a report (fx from T.fxRates; blank Currency = base).
   *  The same rates for every row, so the converted ledger still balances. Cached per ledger and currency. */
  const convCache = new WeakMap();
  T.convertLedger = function (rows, fx, to, base) {
    if (!rows) return rows;
    const target = to || base || 'GBP';
    if (rows.every(r => (r.Currency || base || 'GBP') === target)) return rows;
    let byCur = convCache.get(rows);
    if (!byCur) { byCur = new Map(); convCache.set(rows, byCur); }
    const key = target + '|' + JSON.stringify(fx || {});
    if (!byCur.has(key)) {
      byCur.set(key, rows.map(r => {
        const f = T.fxFactor(fx, r.Currency, target, base);
        return f === 1 ? r : Object.assign({}, r, { Amount: (Number(r.Amount) || 0) * f, VAT: (Number(r.VAT) || 0) * f, Cash: (Number(r.Cash) || 0) * f,
          Saving: r.Saving ? Number(r.Saving) * f : r.Saving });
      }));
    }
    return byCur.get(key);
  };

  /** Opening stock comes in as an opening balance (equity), not as profit */
  T.isOpeningStock = r => r.Section === 'Stock' && r.Line === 'Opening stock';

  /** Month-end balances for one scenario/version from ledger rows (also used to check the ledger balances) */
  T.ledgerBalances = function (rows, scenario, version, monthEnds, openingBank, caseName) {
    const cs = caseName || T.BASE_CASE;
    const pick = rows.filter(r => (r.Case || T.BASE_CASE) === cs && r.Scenario === scenario && (!r.Version || r.Version === (version || null) || (version && r.Version === version)));
    return monthEnds.map(m => {
      const b = { month: m, Bank: openingBank, Debtors: 0, Stock: 0, Creditors: 0, VAT: 0, Loans: 0, Equity: 0, OpeningStock: 0, Retained: 0 };
      for (const r of pick) {
        const acc = r.Period <= m, cash = r.CashPeriod <= m;
        if (cash) b.Bank += r.Cash;
        if (acc) { if (T.isOpeningStock(r)) b.OpeningStock += r.Amount; else b.Retained += r.Amount; b.VAT += r.VAT; }
        if (r.Balance === 'Debtors') b.Debtors += (acc ? r.Amount + r.VAT : 0) - (cash ? r.Cash : 0);
        if (r.Balance === 'Stock') b.Stock += (acc ? r.Amount + r.VAT : 0) - (cash ? r.Cash : 0);
        if (r.Balance === 'Creditors') b.Creditors -= (acc ? r.Amount + r.VAT : 0) - (cash ? r.Cash : 0);
        if (r.Balance === 'VAT' && cash) b.VAT += r.Cash;
        if (r.Balance === 'Loans' && cash) b.Loans += r.Cash;
        if (r.Balance === 'Equity' && cash) b.Equity += r.Cash;
      }
      b.check = round2(b.Bank + b.Debtors + b.Stock - b.Creditors - b.VAT - b.Loans - (openingBank + b.OpeningStock + b.Equity + b.Retained));
      return b;
    });
  };

  /** A short fingerprint of everything the ledger is built from, to tell when it's out of date */
  T.ledgerFingerprint = function (inputs) {
    const s = JSON.stringify([inputs.values, ...Object.keys(inputs.tables).sort().map(k => inputs.tables[k].rows)]);
    let h = 2166136261;
    for (let i = 0; i < s.length; i++) { h ^= s.charCodeAt(i); h = Math.imul(h, 16777619); }
    return (h >>> 0).toString(16);
  };
})(window.T);

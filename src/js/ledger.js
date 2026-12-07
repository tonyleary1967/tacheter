/* Antic add-in: the Ledger - every amount the business model produces, month by month.
 * T.buildLedger(inputs) turns orders, overheads, payroll and funding into ledger rows. The report
 * sheets (P&L, cash flow, balance sheet) are SUMIFS over the Ledger table. Rules: docs/ledger-rules.md.
 *
 * Each row: Scenario, Version, Source, SourceID, Section, Line, Account,
 *   Period (1st of the month the P&L/VAT effect falls in), Amount (P&L: income +, cost -), VAT (output +, input -),
 *   CashPeriod (1st of the month the cash moves), Cash (in +, out -),
 *   Balance: which balance sheet line holds the timing difference -
 *     Debtors / Creditors (Amount+VAT accrued at Period, settled by Cash at CashPeriod),
 *     Bank (paid at once: Cash = Amount+VAT), VAT (payments to HMRC), Loans, Equity.
 * By construction: Bank + Debtors - Creditors - VAT owed - Loans = Opening bank + Share capital + Retained profit. */
window.T = window.T || {};

(function (T) {
  'use strict';

  // The detail columns come last: Ledger tables built before 28/11/2026 have only the first 13, and get the rest added.
  T.LEDGER_COLUMNS = ['Scenario', 'Version', 'Source', 'SourceID', 'Section', 'Line', 'Account', 'Period', 'Amount', 'VAT', 'CashPeriod', 'Cash', 'Balance',
    'Case', 'Customer', 'CustomerType', 'Product', 'Quantity', 'Supplier', 'Status', 'SKU', 'Currency', 'Term', 'Family', 'Options'];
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
    const vatRate = n(v.VatRate);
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
    const costParts = productId => {
      if (partsCache.has(productId)) return partsCache.get(productId);
      const bySup = new Map();
      // a variant is costed from its own element rows plus its parent's (times the pack size), as Products[BaseCost] is
      const prod = prodById.get(productId) || { ProductID: productId };
      for (const { row: pe, weight } of T.effectiveLines(prod, prodById.get(prod.ParentID), id => linesOf.get(id))) {
        const s = srcById.get(pe.SourceID);
        if (!s) continue;
        const sup = entById.get(s.SupplierID) || {};
        const qty = n(pe.QtyPerProduct) * weight;
        const p = { unit: n(s.CostQ1) * qty, cur: curOf(s.Currency), supplierId: s.SupplierID || null, supplier: sup.Name || s.Supplier || null, days: n(sup.PaymentDays),
          gbp: n(s.CostQ1) * qty * (fx[s.Currency || base] || 1), qty };   // for import duty: the cost in GBP and the element units bought
        const k = `${p.supplierId || p.supplier}|${p.cur}`;
        if (bySup.has(k)) { const q = bySup.get(k); q.unit += p.unit; q.gbp += p.gbp; q.qty += p.qty; } else bySup.set(k, p);
      }
      const parts = bySup.size ? [...bySup.values()] : null;
      partsCache.set(productId, parts);
      return parts;
    };

    function add(r) {
      const row = {
        Scenario: r.Scenario, Version: r.Version || null, Source: r.Source, SourceID: r.SourceID, Section: r.Section, Line: r.Line, Account: r.Account || null,
        Period: T.monthStart(r.Period), Amount: round2(r.Amount || 0), VAT: round2(r.VAT || 0),
        CashPeriod: r.CashPeriod === null || r.CashPeriod === undefined ? null : T.monthStart(r.CashPeriod), Cash: round2(r.Cash || 0), Balance: r.Balance,
        Case: caseName, Customer: r.Customer || null, CustomerType: r.CustomerType || null, Product: r.Product || null,
        Quantity: r.Quantity ? Math.round(r.Quantity * 1000) / 1000 : null, Supplier: r.Supplier || null, Status: r.Status || null, SKU: r.SKU || null,
        Currency: curOf(r.Currency), Term: r.Term || null, Family: r.Family || null, Options: r.Options || null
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
    function rebateBase(rb, kind, b, month, amount, partyId, extra) {
      if (!amount) return;
      const key = [kind, b.Scenario, b.Version || '', partyId, b.Currency, rb.term.TermID].join('|');
      const cust = kind === 'Customer' || kind === 'Marketing';
      if (!periodic.has(key)) periodic.set(key, { rb, kind, months: new Map(),
        base: Object.assign({ Scenario: b.Scenario, Version: b.Version, Source: kind === 'Royalty' ? 'Royalty' : kind === 'Marketing' ? 'Marketing' : 'Rebate', SourceID: partyId,
          Customer: cust ? b.Customer : null, CustomerType: cust ? b.CustomerType : null, Supplier: cust ? null : b.Supplier, Currency: b.Currency, Term: rb.term.Name }, extra || {}) });
      const g = periodic.get(key), m = T.monthStart(month);
      g.months.set(m, (g.months.get(m) || 0) + amount);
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
        let R = 0, retBy = sh, F = 0, rt = null, ft = null;
        if (ownReturns) {
          R = n(o['Returns Value']) * sp;
          retBy = o['Latest Returns Date'] ? T.addMonths(o['Latest Returns Date'], k * step) : sh;
        } else if (liveTerms && o.Type !== 'Return') {
          rt = terms.returns(cust, od);
          if (rt) { R = Vn * n(rt.pct); retBy = sh + n(rt.days); }
        }
        if (ownFee) F = n(o['Unit Fees']) * (o['Unit Fee Basis'] === '%' ? sp : 1);
        else if (liveTerms) {
          ft = terms.fee(cust, od);
          if (ft) F = ft.pct ? Vn * ft.pct : qty * n(ft.perUnit) * sign;
        }
        // licence: per unit as the workbook works it out; a % is of the order value less returns
        const L = o['Licence Basis'] === '£/unit' ? n(o['Licence Amount']) : (Vn - R) * n(o['Licence Fee']);
        const base = { Scenario: sc, Version: o.Version, Source: 'Order', SourceID: times > 1 ? `${o.ID}/${k + 1}` : o.ID,
          Customer: o.Customer, CustomerType: o['Cust Type'], Product: o['Product Ordered'], SKU: skuOf.get(o['Product ID']) || null, Status: o.Status,
          Currency: curOf(o.Currency) };
        Object.assign(base, familyOf(o['Product ID']) || { Family: o['Product Ordered'] || null });
        // Sales, invoiced on shipment (at the list value; a trade discount from the terms is its own line)
        const gross = Vn * (1 + vatRate);
        add(Object.assign({}, base, { Section: 'Revenue', Line: 'Sales', Period: sh, Amount: V, VAT: V * vatRate, Balance: 'Debtors', Cash: 0, Quantity: n(o.Quantity) * (o.Type === 'Return' ? -1 : 1) }));
        if (D) add(Object.assign({}, base, { Section: 'Revenue', Line: 'Trade discounts', Period: sh, Amount: -D, VAT: -D * vatRate, Balance: 'Debtors', Cash: 0, Term: dt.term.Name }));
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
          add(Object.assign({}, base, { Section: 'Finance', Line: 'Settlement discounts', Period: early, Amount: -X, VAT: -X * vatRate, CashPeriod: early, Cash: -X * (1 + vatRate), Balance: 'Debtors', Term: sd.term.Name }));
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
        if (R) add(Object.assign({}, base, { Section: 'Revenue', Line: 'Returns', Period: retBy, Amount: -R, VAT: -R * vatRate, CashPeriod: Math.max(settle, retBy), Cash: -R * (1 + vatRate), Balance: 'Debtors', Term: rt ? rt.term.Name : null }));
        // Customer unit fees: deducted from what the customer pays
        if (F) add(Object.assign({}, base, { Section: 'Cost of sales', Line: 'Customer fees', Period: sh, Amount: -F, CashPeriod: settle, Cash: -F, Balance: 'Debtors', Term: ft ? ft.term.Name : null }));
        // Customer rebate: collected here, worked out per period below (net sales = invoiced less returns)
        if (liveTerms) {
          const rb = terms.rebate(cust, od);
          if (rb && rb.pct) rebateBase(rb, 'Customer', base, sh, Vn - R, cust);
          // marketing contribution: a share of net sales, paid to the customer after each period
          const mc = terms.marketing(cust, od);
          if (mc && mc.pct) rebateBase(mc, 'Marketing', base, sh, Vn - R, cust);
          // royalties to licensors on this product (unless the order has its own licence fee)
          if (!L) for (const ry of terms.royalties([o['Product ID'], skuOf.get(o['Product ID']), o['Product Ordered']], od)) {
            const amt = ry.pct ? (Vn - R) * ry.pct : qty * n(ry.perUnit) * sign;
            if (amt) rebateBase(ry, 'Royalty', Object.assign({}, base, { Supplier: (entById.get(ry.entityId) || {}).Name || ry.entityId }), sh, amt, ry.entityId);
          }
        }
        // Product cost: taken when the order ships (no stock held). Each element source is booked in its own currency,
        // against its supplier, and paid on that supplier's payment term (plus the creditor delay) from the purchase invoice.
        const parts = costParts(o['Product ID']);
        if (parts) {
          const units = qty * sign;
          const inv = n(o['Purchase Inv date']) ? T.addMonths(o['Purchase Inv date'], k * step) : sh;
          for (const p of parts) {
            const amt = p.unit * units * cp;
            if (!amt) continue;
            const sp_ = terms && p.supplierId ? terms.payment(p.supplierId, od) : null;
            const sl = terms && p.supplierId ? terms.late(p.supplierId, od) : null, sLate = sl ? Math.max(0, n(sl.days)) : 0;
            const paid = (sp_ ? T.payDate(inv, sp_) : inv + p.days) + n(v._CreditorDelay) + sLate;
            const sup = { Supplier: p.supplier, Currency: p.cur };
            // supplier deposit (every scenario): part paid around the order date, the rest on their terms
            const dps = terms && p.supplierId && amt > 0 ? terms.deposit(p.supplierId, od) : null;
            const dS = dps && n(dps.pct) > 0 ? Math.min(1, n(dps.pct)) : 0, rS = 1 - dS;
            if (dS) add(Object.assign({}, base, sup, { Section: 'Cost of sales', Line: 'Product cost', Period: sh, CashPeriod: od + n(dps.days), Cash: -amt * (1 + vatRate) * dS, Balance: 'Creditors', Term: dps.term.Name }));
            // supplier settlement discount (plans): the share paid early, less the discount (finance income)
            const ss = liveTerms && p.supplierId && amt > 0 && rS > 0 ? terms.settlement(p.supplierId, od) : null;
            const early = ss && ss.pct && ss.takeUp ? Math.min(paid, inv + n(ss.days)) : null;
            add(Object.assign({}, base, sup, { Section: 'Cost of sales', Line: 'Product cost', Period: sh, Amount: -amt, VAT: -amt * vatRate, CashPeriod: early === null ? paid : early,
              Cash: -amt * (1 + vatRate) * rS * (early === null ? 1 : ss.takeUp), Balance: 'Creditors' }));
            if (early !== null) {
              const X = amt * rS * ss.takeUp * n(ss.pct);
              if (ss.takeUp < 1) add(Object.assign({}, base, sup, { Section: 'Cost of sales', Line: 'Product cost', Period: sh, CashPeriod: paid, Cash: -amt * (1 + vatRate) * rS * (1 - ss.takeUp), Balance: 'Creditors' }));
              add(Object.assign({}, base, sup, { Section: 'Finance', Line: 'Settlement discounts received', Period: early, Amount: X, VAT: X * vatRate, CashPeriod: early, Cash: X * (1 + vatRate), Balance: 'Creditors', Term: ss.term.Name }));
            }
            // late payment interest to the supplier (plans): on what's paid late, for the days late
            const lateBase = amt * (1 + vatRate) * rS * (early === null ? 1 : 1 - ss.takeUp);
            if (liveTerms && sl && n(sl.rate) && sLate && lateBase > 0) {
              const I = lateBase * n(sl.rate) * sLate / 365;
              add(Object.assign({}, base, sup, { Section: 'Finance', Line: 'Late payment interest', Period: paid, Amount: -I, CashPeriod: paid, Cash: -I, Balance: 'Bank', Term: sl.term.Name }));
            }
            // import duty (every scenario): the supplier's Import duty term, a % of the cost in GBP (scaled like the cost)
            // plus a charge per element unit, paid to customs in GBP; the supplier is paid the net cost above
            const du = terms && p.supplierId ? terms.duty(p.supplierId, od) : null;
            if (du && (du.pct || du.perUnit)) {
              const duty = (p.gbp * cp * n(du.pct) + p.qty * n(du.perUnit)) * units;
              if (duty) add(Object.assign({}, base, sup, { Section: 'Cost of sales', Line: 'Import duty', Account: 'Customs', Period: sh, Amount: -duty,
                CashPeriod: inv + n(du.days), Cash: -duty, Balance: 'Creditors', Currency: 'GBP', Term: du.term.Name }));
            }
            // supplier rebate on purchases
            if (liveTerms && p.supplierId) {
              const rb = terms.rebate(p.supplierId, od);
              if (rb && rb.pct) rebateBase(rb, 'Supplier', Object.assign({}, base, sup, { Customer: null, CustomerType: null, Product: null, SKU: null, Status: null, SourceID: p.supplierId }), sh, amt, p.supplierId);
            }
          }
        } else if (C) add(Object.assign({}, base, { Section: 'Cost of sales', Line: 'Product cost', Period: sh, Amount: -C, VAT: -C * vatRate, CashPeriod: paySupp, Cash: -C * (1 + vatRate), Balance: 'Creditors' }));
        // Licence fees: paid to the licensor after the creditor delay
        if (L) add(Object.assign({}, base, { Section: 'Cost of sales', Line: 'Licence fees', Period: sh, Amount: -L, CashPeriod: sh + n(v._CreditorDelay), Cash: -L, Balance: 'Creditors' }));
      }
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
          const total = list.reduce((s, x) => s + x[1], 0);
          if (total <= 0 || (g.rb.threshold && total < g.rb.threshold)) continue;
          const payOn = T.addMonths(anchor, (i + 1) * g.rb.months) - 1 + n(g.rb.days);   // last day of the period + days
          for (const [m, amt] of list) {
            if (g.kind === 'Royalty') { add(Object.assign({}, g.base, { Section: 'Cost of sales', Line: 'Royalties', Period: m, Amount: -amt, CashPeriod: payOn, Cash: -amt, Balance: 'Creditors' })); continue; }
            const r = amt * n(g.rb.pct);
            if (g.kind === 'Marketing') add(Object.assign({}, g.base, { Section: 'Overheads', Line: 'Marketing contributions', Account: 'Marketing contributions', Period: m, Amount: -r, CashPeriod: payOn, Cash: -r, Balance: 'Creditors' }));
            else if (g.kind === 'Customer') add(Object.assign({}, g.base, { Section: 'Revenue', Line: 'Rebates', Period: m, Amount: -r, VAT: -r * vatRate, CashPeriod: payOn, Cash: -r * (1 + vatRate), Balance: 'Debtors' }));
            else add(Object.assign({}, g.base, { Section: 'Cost of sales', Line: 'Supplier rebates', Period: m, Amount: r, VAT: r * vatRate, CashPeriod: payOn, Cash: r * (1 + vatRate), Balance: 'Creditors' }));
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
        const amt = total * mktPct * (adjusted(sc) ? 1 + MKT : 1);
        add({ Scenario: sc, Version: ver, Source: 'Marketing', SourceID: 'MarketingSpend', Section: 'Overheads', Line: 'ADVERTISING_PROMOTION', Account: 'Marketing (share of revenue)', Period: +p, Amount: -amt, VAT: -amt * vatRate, CashPeriod: +p, Cash: -amt * (1 + vatRate), Balance: 'Bank', Currency: cur });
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
      const vat = amount * n(o.VatRate);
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
      dates.forEach((d, i) => add({
        Scenario: o.Scenario, Version: o.Version, Source: 'Overhead', SourceID: dates.length > 1 ? `${o.OverheadID}/${i + 1}` : o.OverheadID,
        Section: section === 'Other income' ? 'Other income' : section, Line: group, Account: acc.Name,
        Period: d, Amount: -amount, VAT: -vat, CashPeriod: paidOn(d), Cash: -(amount + vat), Balance: 'Creditors',
        Supplier: o.SupplierID ? entName.get(o.SupplierID) : null, Currency: o.Currency
      }));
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
    if (vatRate || rows.some(r => r.VAT)) {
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
    return { rows, warnings, counts };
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
        return f === 1 ? r : Object.assign({}, r, { Amount: (Number(r.Amount) || 0) * f, VAT: (Number(r.VAT) || 0) * f, Cash: (Number(r.Cash) || 0) * f });
      }));
    }
    return byCur.get(key);
  };

  /** Month-end balances for one scenario/version from ledger rows (also used to check the ledger balances) */
  T.ledgerBalances = function (rows, scenario, version, monthEnds, openingBank, caseName) {
    const cs = caseName || T.BASE_CASE;
    const pick = rows.filter(r => (r.Case || T.BASE_CASE) === cs && r.Scenario === scenario && (!r.Version || r.Version === (version || null) || (version && r.Version === version)));
    return monthEnds.map(m => {
      const b = { month: m, Bank: openingBank, Debtors: 0, Creditors: 0, VAT: 0, Loans: 0, Equity: 0, Retained: 0 };
      for (const r of pick) {
        const acc = r.Period <= m, cash = r.CashPeriod <= m;
        if (cash) b.Bank += r.Cash;
        if (acc) { b.Retained += r.Amount; b.VAT += r.VAT; }
        if (r.Balance === 'Debtors') b.Debtors += (acc ? r.Amount + r.VAT : 0) - (cash ? r.Cash : 0);
        if (r.Balance === 'Creditors') b.Creditors -= (acc ? r.Amount + r.VAT : 0) - (cash ? r.Cash : 0);
        if (r.Balance === 'VAT' && cash) b.VAT += r.Cash;
        if (r.Balance === 'Loans' && cash) b.Loans += r.Cash;
        if (r.Balance === 'Equity' && cash) b.Equity += r.Cash;
      }
      b.check = round2(b.Bank + b.Debtors - b.Creditors - b.VAT - b.Loans - (openingBank + b.Equity + b.Retained));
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

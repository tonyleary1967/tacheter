/* Antic add-in: what the screens know about the workbook (see docs/data-model-proposal.md). */
window.T = window.T || {};

(function (T) {
  'use strict';

  const DASH = "'Model Parameters Dashboard'!";

  /** Business parameters, grouped as on the Model Parameters Dashboard.
   *  ref: defined name or sheet address. kind: pct | days | money | number | date | yesno | currency */
  T.PARAMETER_GROUPS = [
    {
      title: 'Plan', items: [
        { ref: '_PlanStart', label: 'Plan start', kind: 'date' },
        { ref: DASH + 'D6', label: 'Plan end', kind: 'date' },
        { ref: '_RepDate', label: 'Current report date', kind: 'date', help: 'Not used by the model yet' },
        { ref: DASH + 'D10', label: 'Opening bank', kind: 'money', help: 'In the reporting currency' }
      ]
    },
    {
      title: 'Trading', items: [
        { ref: 'StockLossPct', label: 'Stock loss (planned)', kind: 'pct', optional: true,
          help: 'A year’s loss of stock held (damage, theft, waste) in the Budget and Forecast. At the end of each month, stock held × this ÷ 12 is written off at cost as “Stock adjustments” (oldest stock first), and stock rules buy it back. A stock rule can have its own rate.' },
        { ref: 'MarketingSpendPct', label: 'Marketing spend', kind: 'pct', help: 'Share of revenue spent on marketing' }
      ]
    },
    {
      title: 'Cash flow: invoice factoring', items: [
        { ref: 'Factor_OnDelivery', label: 'Factored on delivery', kind: 'pct', help: 'The factor’s advance: the share of each invoice (with VAT) it pays when you invoice. 0 and 0 = no factoring.' },
        { ref: 'Factor_OnSettlement', label: 'Factored on settlement', kind: 'pct', help: 'The further share the factor pays when the customer pays.',
          note: v => { const f = 1 - (Number(v.Factor_OnDelivery) || 0) - (Number(v.Factor_OnSettlement) || 0); return (Number(v.Factor_OnDelivery) || 0) + (Number(v.Factor_OnSettlement) || 0) <= 0 ? 'Not factored' : f < -1e-9 ? 'These add up to more than 100%' : 'The factor’s fee is the rest: ' + T.formatPct(f, 2); } }
      ],
      help: 'Applies to every customer and every scenario. A customer with its own Factoring contract term (Customers and suppliers) uses that instead, for example Advance 0 and Fee 0 to leave them out of the facility.'
    },
    {
      title: 'General', items: [
        { ref: 'ReportingCurrency', label: 'Reporting currency', kind: 'currency', help: 'The default for new customers, suppliers, products and reports. Amounts stay in the currency they were entered in; reports convert them.' }
      ]
    },
    {
      title: 'VAT', items: [
        { ref: 'VatRegistered', label: 'Business is VAT registered', kind: 'yesno', optional: true, dflt: 'YES',
          help: 'Registered: VAT is charged on sales, reclaimed on costs and paid over each quarter. Not registered: no VAT on sales, and VAT that suppliers charge becomes part of the cost.' },
        { ref: 'VatRegisteredFrom', label: 'Registered from', kind: 'date', optional: true, blankOk: true,
          help: 'Only for a business that registers during the plan (choose Yes above): before this date it counts as not registered. Leave blank if it’s registered throughout.' },
        { ref: 'VatRate', label: 'Default VAT rate', kind: 'pct', help: 'Used wherever a customer, supplier or overhead has no rate of its own' },
        { ref: 'VatThreshold', label: 'Registration threshold', kind: 'money', optional: true, dflt: 90000,
          help: 'Reports warns when an unregistered business’s sales in 12 months pass this (£90,000 in the UK since April 2024)' }
      ],
      help: 'Each customer and supplier can have its own VAT status and rate on Customers and suppliers. The seller’s registration decides: a customer who isn’t registered is still charged VAT.'
    }
  ];

  /** Payroll settings (Payroll screen, Payroll settings tab) */
  T.PAYROLL_PARAMETER_GROUPS = [
    {
      title: 'National Insurance (weekly thresholds)', items: [
        { ref: '_NILower', label: 'NI primary threshold', kind: 'money', pair: '_NILowerRate' },
        { ref: '_NIUpper', label: 'NI upper threshold', kind: 'money', pair: '_NIUpperRate' },
        { ref: '_NIEmployer', label: 'Employer NI threshold', kind: 'money', pair: '_NIEmployerRate', help: 'The model works out employer NI on pay above this threshold, at its rate' }
      ]
    }
  ];

  /** Adjusters: what-if changes to values that come from elsewhere (prices, costs, overheads, pay, contract payment days).
   *  Edited on the Adjusters screen: a Base plan value (the named cell) and a value per case (CaseValues).
   *  The price, cost, overhead and pay adjusters change Budget and Forecast only; the delays move cash timing in every scenario. */
  T.ADJUSTERS = [
    { ref: 'SP_Adjust', label: 'Sell price adjust', kind: 'pct', group: 'Prices and costs', help: 'Changes every product sell price: revenue and gross margin' },
    { ref: 'CP_Adjust', label: 'Cost price adjust', kind: 'pct', group: 'Prices and costs', help: 'Changes every product cost: direct costs and gross margin' },
    { ref: 'OOC_Adjust', label: 'Overheads adjust', kind: 'pct', group: 'Overheads and pay', help: 'Changes every overhead' },
    { ref: 'Mktg_Adjust', label: 'Marketing adjust', kind: 'pct', group: 'Overheads and pay', help: 'Changes marketing costs (overheads in a marketing group, and the marketing spend)' },
    { ref: 'Pay_Adjust', label: 'Pay review', kind: 'pct', group: 'Overheads and pay', help: 'Changes every salary; employer NI and pension follow' },
    { ref: '_DebtorDelay', label: 'Debtor delay', kind: 'days', group: 'Payment timing', help: 'Days added to every customer’s contract payment days' },
    { ref: '_CreditorDelay', label: 'Creditor delay', kind: 'days', group: 'Payment timing', help: 'Days added to every supplier’s contract payment days' }
  ];

  /** Parameters a case can override - the ones the model (ledger.js) reads. ref = defined name. */
  T.CASE_PARAMS = [
    ...T.ADJUSTERS.map(x => ({ ref: x.ref, label: x.label, kind: x.kind, group: 'Adjusters' })),
    { ref: 'MarketingSpendPct', label: 'Marketing spend (% of revenue)', kind: 'pct', group: 'Business parameters' },
    { ref: 'OPENING_BANK', label: 'Opening bank', kind: 'money', group: 'Business parameters' },
    { ref: 'VatRegistered', label: 'Business is VAT registered', kind: 'yesno', group: 'Business parameters', dflt: 'YES' },
    { ref: 'VatRegisteredFrom', label: 'VAT registered from', kind: 'date', group: 'Business parameters' },
    { ref: 'VatRate', label: 'Default VAT rate', kind: 'pct', group: 'Business parameters' },
    { ref: 'Factor_OnDelivery', label: 'Factored on delivery', kind: 'pct', group: 'Business parameters' },
    { ref: 'Factor_OnSettlement', label: 'Factored on settlement', kind: 'pct', group: 'Business parameters' },
    { ref: '_NIEmployer', label: 'Employer NI threshold (weekly)', kind: 'money', group: 'Payroll settings' },
    { ref: '_NIEmployerRate', label: 'Employer NI rate', kind: 'pct', group: 'Payroll settings' }
  ];
  T.CASE_TABLES = {
    Cases: ['CaseID', 'Name', 'Description', 'Active'],
    CaseValues: ['CaseValueID', 'CaseID', 'Parameter', 'Value']
  };

  /** Rate partners of the NI thresholds, read and written with them */
  T.PARAMETER_PAIRS = { _NILowerRate: 'pct', _NIUpperRate: 'pct', _NIEmployerRate: 'pct' };

  /** ID formats */
  T.IDS = {
    customer: { prefix: 'C', width: 3 },
    supplier: { prefix: 'V', width: 3 },
    contractTerm: { prefix: 'ET', width: 4 },
    term: { prefix: 'CT', width: 3 },
    termParam: { prefix: 'TP', width: 4 },
    product: { prefix: 'P', width: 3 },
    productElement: { prefix: 'PE', width: 3 },
    element: { prefix: 'E', width: 3 },
    source: { prefix: 'ES', width: 3 },
    order: { prefix: 'O', width: 3 },
    overhead: { prefix: 'OH', width: 4 },
    account: { prefix: 'A', width: 3 },
    group: { prefix: 'G', width: 2 },
    employee: { prefix: 'EM', width: 3 },
    funding: { prefix: 'F', width: 3 },
    caseSet: { prefix: 'CS', width: 2 },
    caseValue: { prefix: 'CV', width: 3 }
  };

  // ---------- cost of sales by type and nominal code (docs/cogs-nominal-codes-proposal.md) ----------
  // Types are AccountGroups in the Cost of sales section; nominal codes are their Accounts (Accounts[Code] is the
  // accounting system's code). ElementTypes[AccountID] is each type's default; Elements[AccountID] overrides it.
  T.COGS_DEFAULT_TYPE = 'Direct product costs';
  /** The standard types: an old template group to rename (from), a starter account and code, and which element types default to it */
  T.COGS_TYPES = [
    { name: 'Direct product costs', from: 'COGS-MAT', account: 'Materials and bought-in product', code: '5000', match: null },
    { name: 'Packaging and freight', from: 'COGS-DEL', account: 'Packaging, freight and postage', code: '5100', match: /envelope|packag|cello|bag|box|carton|freight|post|ship|deliver/i },
    { name: 'Direct sales costs', from: null, account: 'Commission', code: '5200', match: /commission|sales cost/i },
    { name: 'Fees and licensing', from: null, account: 'Licence fees', code: '5300', match: /licen[cs]e|fee|royalt/i },
    { name: 'Direct production costs', from: 'COGS-LAB', account: 'Fulfilment', code: '5400', match: /fulfil|labour|labor|assembl|production|print/i }
  ];
  T.accountLabel = a => (a ? (String(a.Code ?? '').trim() ? `${String(a.Code).trim()} · ${a.Name}` : String(a.Name ?? a.AccountID ?? '')) : '');
  const lc = s => String(s ?? '').trim().toLowerCase();
  /** The Cost of sales accounts, with their group: [{ account, group }] in the groups' table order */
  T.cogsAccounts = function (accounts, groups) {
    const out = [];
    for (const g of groups || []) if (g.GroupID && g.Section === 'Cost of sales') for (const a of accounts || []) if (a.AccountID && a.GroupID === g.GroupID) out.push({ account: a, group: g });
    return out.sort((x, y) => T.accountLabel(x.account).localeCompare(T.accountLabel(y.account), undefined, { numeric: true }));
  };
  /**
   * accountFor(elementId) → { line: the type (group name), account: the code's label or null, accountId } for an element's cost.
   * The element's own AccountID, else its type's, else the business default (the first account in "Direct product costs").
   * Accounts outside Cost of sales are ignored. accountFor(null) is the default (orders with no elements).
   */
  T.cogsResolver = function (tb) {
    const rows = k => (tb[k] ? tb[k].rows || tb[k] : []);
    const list = T.cogsAccounts(rows('Accounts'), rows('AccountGroups'));
    const byId = new Map(list.map(x => [x.account.AccountID, x]));
    const pick = x => ({ line: x.group.Name || T.COGS_DEFAULT_TYPE, account: T.accountLabel(x.account), accountId: x.account.AccountID });
    const defGroup = rows('AccountGroups').find(g => g.Section === 'Cost of sales' && lc(g.Name) === lc(T.COGS_DEFAULT_TYPE));
    const defAcc = defGroup ? list.find(x => x.group === defGroup) : null;
    const dflt = defAcc ? pick(defAcc) : { line: T.COGS_DEFAULT_TYPE, account: null, accountId: null };
    const typeAcc = new Map(rows('ElementTypes').filter(t => t.Type).map(t => [lc(t.Type), t.AccountID]));
    const elById = new Map(rows('Elements').filter(e => e.ElementID).map(e => [e.ElementID, e]));
    const cache = new Map();
    return function accountFor(el) {
      if (!el) return dflt;
      if (cache.has(el)) return cache.get(el);
      const e = elById.get(el) || {};
      const id = [e.AccountID, typeAcc.get(lc(e.Type))].find(x => x && byId.has(x));
      const res = id ? pick(byId.get(id)) : dflt;
      cache.set(el, res);
      return res;
    };
  };
  /** Cost of sales types for the P&L line order: the standard types in their order, then any others in the groups' order */
  T.cogsLineOrder = groups => {
    const names = (groups || []).filter(g => g.Section === 'Cost of sales' && g.Name).map(g => String(g.Name));
    const std = T.COGS_TYPES.map(t => names.find(n => lc(n) === lc(t.name))).filter(Boolean);
    return std.concat(names.filter(n => !std.includes(n)));
  };

  /**
   * What "Set up the cost of sales model" will do, without doing it: { renames, groups, accounts, typeDefaults, lines (text) }.
   * tb: { AccountGroups, Accounts, ElementTypes } rows. Never changes a group or account that's already set up.
   */
  T.cogsSetupPlan = function (tb) {
    const groups = (tb.AccountGroups || []).slice(), accounts = (tb.Accounts || []).slice();
    const gids = groups.map(g => g.GroupID), aids = accounts.map(a => a.AccountID);
    const codes = new Set(accounts.map(a => String(a.Code ?? '').trim()).filter(Boolean));
    const plan = { renames: [], groups: [], accounts: [], typeDefaults: [], lines: [] };
    const byType = new Map();
    for (const t of T.COGS_TYPES) {
      let g = groups.find(x => x.Section === 'Cost of sales' && lc(x.Name) === lc(t.name));
      if (!g && t.from) {
        g = groups.find(x => x.Section === 'Cost of sales' && lc(x.Name) === lc(t.from) && !plan.renames.some(r => r.key === x.GroupID));
        if (g) { plan.renames.push({ key: g.GroupID, values: { Name: t.name }, from: g.Name }); plan.lines.push(`Rename the group ${g.Name} to “${t.name}”`); }
      }
      if (!g) {
        const id = T.nextId(gids, T.IDS.group.prefix, T.IDS.group.width); gids.push(id);
        g = { GroupID: id, Name: t.name, Section: 'Cost of sales' };
        plan.groups.push(g); plan.lines.push(`Add the cost of sales type “${t.name}”`);
      }
      let a = accounts.find(x => x.GroupID === g.GroupID);
      if (!a) {
        const id = T.nextId(aids, T.IDS.account.prefix, T.IDS.account.width); aids.push(id);
        a = { AccountID: id, Name: t.account, GroupID: g.GroupID, Code: codes.has(t.code) ? null : t.code };
        if (a.Code) codes.add(a.Code);
        plan.accounts.push(a); plan.lines.push(`Add the account ${T.accountLabel(a)} under “${t.name}”`);
      }
      byType.set(t, a);
    }
    for (const et of tb.ElementTypes || []) {
      if (!et.Type || et.AccountID) continue;
      const t = T.COGS_TYPES.find(x => x.match && x.match.test(et.Type)) || T.COGS_TYPES[0];
      const a = byType.get(t);
      plan.typeDefaults.push({ key: et.Type, values: { AccountID: a.AccountID } });
      plan.lines.push(`Element type ${et.Type}: default code ${T.accountLabel(a)} (${t.name})`);
    }
    return plan;
  };
  /** Adds the columns the model needs (Accounts Code, ElementTypes and Elements AccountID). Set-up: allowed whatever the role. */
  T.ensureCogsColumns = async function (store) {
    for (const [t, c] of [['Accounts', 'Code'], ['ElementTypes', 'AccountID'], ['Elements', 'AccountID']]) {
      try { await store.ensureColumns(t, [c]); } catch (e) { /* older workbook without the table */ }
    }
  };
  /** Carries out a plan from T.cogsSetupPlan */
  T.runCogsSetup = async function (store, plan) {
    await T.ensureCogsColumns(store);
    if (plan.renames.length) await store.updateRows('AccountGroups', 'GroupID', plan.renames.map(r => ({ key: r.key, values: r.values })));
    if (plan.groups.length) await store.addRows('AccountGroups', plan.groups);
    if (plan.accounts.length) await store.addRows('Accounts', plan.accounts);
    if (plan.typeDefaults.length) await store.updateRows('ElementTypes', 'Type', plan.typeDefaults);
  };

  // ---------- SKUs: the product code people see and type. ProductID stays the hidden link. ----------
  T.SKU_DIGITS = 4;
  /** Upper case, no spaces */
  T.normSku = v => String(v ?? '').trim().toUpperCase().replace(/\s+/g, '');
  /** Why an SKU isn't acceptable ('' when it is) */
  T.skuProblem = function (sku) {
    if (!sku) return 'Enter an SKU';
    if (sku.length > 30) return 'At most 30 characters';
    if (!/^[A-Z0-9][A-Z0-9._\/-]*$/.test(sku)) return 'Letters, digits and - . _ / only, starting with a letter or digit';
    return '';
  };
  /** The prefix part of an SKU or of what's typed: "FLW-0012" → "FLW-", "flw" → "FLW-" */
  T.skuPrefix = function (text) {
    const s = T.normSku(text).replace(/\d+$/, '');
    if (!s) return '';
    return /[-._\/]$/.test(s) ? s : s + '-';
  };
  /** A prefix from a product name: "Rose bouquet" → "ROS-" */
  T.skuPrefixFromName = name => {
    const w = String(name || '').toUpperCase().replace(/[^A-Z0-9 ]/g, '').trim().split(/\s+/)[0] || '';
    return w ? w.slice(0, 3) + '-' : 'SKU-';
  };
  /** The next free SKU for a prefix: highest number already used after it, plus one */
  T.nextSku = function (existing, prefix, taken) {
    let max = 0;
    for (const s of existing) {
      const v = T.normSku(s);
      if (!v.startsWith(prefix)) continue;
      const m = /^(\d+)$/.exec(v.slice(prefix.length));
      if (m) max = Math.max(max, parseInt(m[1], 10));
    }
    let n = max + 1, out;
    do { out = prefix + String(n++).padStart(T.SKU_DIGITS, '0'); } while (taken && taken.has(out));
    return out;
  };
  /** "FLW-0012 · Rose bouquet", or just the name when there's no SKU */
  T.productLabel = p => (p ? (p.SKU ? `${p.SKU} · ${p.Name}` : String(p.Name ?? p.ProductID ?? '')) : '');
  /** Finds products by SKU, name or label (lower case keys) */
  T.productFinder = function (rows) {
    const m = new Map();
    for (const p of rows) {
      if (p.Status === 'Deleted') continue;
      if (p.Name) m.set(String(p.Name).trim().toLowerCase(), p);
      if (p.SKU) { m.set(String(p.SKU).trim().toLowerCase(), p); m.set(T.productLabel(p).toLowerCase(), p); }
    }
    for (const p of rows) if (p.SKU && p.Status !== 'Deleted') m.set(String(p.SKU).trim().toLowerCase(), p);   // an SKU wins over a name
    return m;
  };

  // ---------- variants: a product with a ParentID is a variant of that product (one level only) ----------
  T.VARIANT_COLUMNS = ['ParentID', 'OptionNames', 'OptionValues', 'PackQty'];
  T.MAX_OPTIONS = 3;
  /** "Size, Finish" → ['Size', 'Finish'] (also for values) */
  T.splitOptions = s => (String(s ?? '').trim() === '' ? [] : String(s).split(',').map(x => x.trim()).slice(0, T.MAX_OPTIONS));
  /** [[name, value]] of a variant, from its parent's option names and its own values */
  T.variantOptions = (parent, variant) => {
    const names = T.splitOptions(parent && parent.OptionNames), vals = T.splitOptions(variant && variant.OptionValues);
    return names.map((n, i) => [n, vals[i] || '']).filter(([n, v]) => n && v);
  };
  /** "Size=Large; Finish=Gold" (the Ledger's Options column) */
  T.optionsText = pairs => pairs.map(([n, v]) => `${n}=${v}`).join('; ');
  /** "Flat card (Large, Gold)" */
  T.variantName = (parentName, values) => { const v = values.filter(Boolean); return v.length ? `${parentName} (${v.join(', ')})` : String(parentName || ''); };
  /** A suggested variant SKU: the parent's SKU plus a short code for each value, e.g. FLT-0012-LAR-GOL */
  T.variantSku = (parentSku, values, taken) => {
    const part = v => { const s = String(v).toUpperCase().replace(/[^A-Z0-9]/g, ''); return /^\d+$/.test(s) ? s : s.slice(0, 3); };
    const base = [T.normSku(parentSku) || 'SKU', ...values.filter(Boolean).map(part).filter(Boolean)].join('-').slice(0, 30);
    let sku = base, i = 2;
    while (taken && taken.has(sku)) sku = `${base.slice(0, 27)}-${i++}`;
    return sku;
  };
  /**
   * The element rows a product is costed from, as the workbook works it out (Products[BaseCost]):
   * its own rows, plus - for a variant - its parent's rows times the pack size, except those for an element the
   * variant lists itself (its own row replaces the parent's).
   * linesOf(productId) → that product's ProductElements rows. Returns [{ row, weight, inherited }].
   */
  T.effectiveLines = function (product, parent, linesOf) {
    const own = (linesOf(product.ProductID) || []).map(row => ({ row, weight: 1, inherited: false }));
    if (!product.ParentID || !parent) return own;
    const mine = new Set(own.map(l => l.row.ElementID));
    const k = Number(product.PackQty) || 1;
    return own.concat((linesOf(parent.ProductID) || []).filter(r => !mine.has(r.ElementID)).map(row => ({ row, weight: k, inherited: true })));
  };

  /** An element source's cost per unit in GBP: net (CostQ1 × rate), duty (from the supplier's Import duty term on
   *  `date`) and landed = net + duty, as ElementSources[LandedQ1GBP] works it out. The most expensive landed cost
   *  sets the element's cost. rateOf(currency) = AppliedFx rate to GBP; terms = T.termResolver(...) or null.
   *  unit: a cost per unit in the source's currency to use instead of break 1 (a price break, or a purchase's own cost).
   *  vat: T.vatRules(...): adds the VAT that can't be reclaimed (the supplier's, or import VAT on goods plus duty). */
  T.landedCost = function (s, rateOf, terms, date, unit, vat) {
    const net = (T.num(unit ?? s.CostQ1) || 0) * rateOf(s.Currency);
    const du = terms && s.SupplierID ? terms.duty(s.SupplierID, date) : null;
    const duty = du ? net * (du.pct || 0) + (du.perUnit || 0) : 0;
    const tax = vat ? net * vat.bought(s.SupplierID, date).cost + (net + duty) * vat.importVat(s.SupplierID, date) : 0;
    return { net, duty, vat: tax, landed: net + duty + tax, term: du };
  };

  // ---------- VAT (docs/vat-proposal.md) ----------
  T.VAT_COLUMNS = ['VATRegistered', 'VATRate'];   // on Entities; blank = Yes, and the business's default rate
  T.VAT_STATUSES = [['Yes', 'Yes'], ['No', 'No'], ['Overseas', 'Overseas (no UK VAT)']];
  T.VAT_NAMES = ['VatRegistered', 'VatRegisteredFrom', 'VatThreshold'];
  /** A cell or case value as registered or not: blank counts as Yes (workbooks from before the setting) */
  T.vatYes = v => !['no', 'n', 'false', '0'].includes(String(v ?? '').trim().toLowerCase());
  T.vatStatus = v => { const s = String(v ?? '').trim().toLowerCase(); return /^(over|non.?uk|foreign)/.test(s) ? 'Overseas' : T.vatYes(s) ? 'Yes' : 'No'; };
  /**
   * The VAT rules: the seller's registration decides whether there's any VAT.
   * values: { VatRegistered, VatRegisteredFrom, VatRate }; entities: Entities rows (VATRegistered, VATRate).
   *   us(date)                  is the business registered on the date?
   *   sale(customerId, date)    the rate on our invoice: 0 if we aren't registered; else the customer's rate, else the
   *                             default (an overseas customer: 0, unless they have a rate). Their own status changes nothing else.
   *   bought(partyId, date, own) what whoever charges us adds: { charged, vat (reclaimed), cost (part of our cost) }.
   *                             0 if they aren't registered; else own (an overhead's rate) → their rate → the default.
   *   income(partyId, date, own) our own charge entered as Other income, in the same shape
   *   importVat(supplierId, date) the rate of import VAT that's a real cost: goods from overseas while we aren't registered
   */
  T.vatRules = function (values, entities) {
    const v = values || {}, num = x => (x === null || x === undefined || x === '' ? null : T.num(x));
    const rate = num(v.VatRate) || 0, registered = T.vatYes(v.VatRegistered), from = num(v.VatRegisteredFrom) || 0;
    const byId = new Map((entities || []).map(e => [e.EntityID, { status: T.vatStatus(e.VATRegistered), rate: num(e.VATRate) }]));
    const UNKNOWN = { status: 'Yes', rate: null };
    const of = id => byId.get(id) || UNKNOWN;
    const us = date => registered && (!from || (date !== null && date !== undefined && date >= from));
    const split = (charged, date) => (us(date) ? { charged, vat: charged, cost: 0 } : { charged, vat: 0, cost: charged });
    return {
      us, rate, status: id => of(id).status, rateOf: id => of(id).rate ?? rate,
      sale(id, date) { if (!us(date)) return 0; const e = of(id); return e.rate ?? (e.status === 'Overseas' ? 0 : rate); },
      bought(id, date, own) { const e = of(id); return split(e.status === 'Yes' ? num(own) ?? e.rate ?? rate : 0, date); },
      income(id, date, own) { const r = us(date) ? num(own) ?? this.sale(id, date) : 0; return { charged: r, vat: r, cost: 0 }; },
      importVat(id, date) { const e = of(id); return e.status === 'Overseas' && !us(date) ? e.rate ?? rate : 0; }
    };
  };
  /** Adds the VAT settings (named cells on the Dashboard) and the Entities columns to a workbook that lacks them.
   *  Blank or YES = registered, so nothing changes until someone changes it. Safe to call often. */
  T.ensureVat = async function (store) {
    const run = T.unguarded || (fn => fn());   // set-up, like ensureTable: allowed whatever the user's role
    try { await store.ensureColumns('Entities', T.VAT_COLUMNS); } catch (e) { /* no Entities table, or view only */ }
    try { await store.readValues(T.VAT_NAMES); return; } catch (e) { /* Excel: a name is missing */ }
    try {
      await run(async () => {
        const at = (c, r) => `'Model Parameters Dashboard'!${c}${r}`;
        // the three rows under the VAT rate and marketing spend, or further down if something's there
        let top = null;
        for (const r of [43, 64, 84]) {
          const refs = [0, 1, 2].flatMap(i => [at('B', r + i), at('D', r + i)]);
          const got = await store.readValues(refs);
          if (refs.every(k => got[k] === '' || got[k] === null || got[k] === undefined)) { top = r; break; }
        }
        if (top === null) return;
        const s = 'Model Parameters Dashboard', look = { sz: 9, fc: '#393939', fill: '#F4F7FB' };
        const line = (i, label, value, nf, note) => [Object.assign({ s, a: 'B' + (top + i), v: label }, look),
          Object.assign({ s, a: 'D' + (top + i), v: value }, look, nf ? { nf } : {}), Object.assign({ s, a: 'F' + (top + i), v: note }, look)];
        await store.writeCells([...line(0, 'VAT Registered', 'YES', null, 'YES or NO: whether the business is registered for VAT'),
          ...line(1, 'VAT Registered From', '', 'dd/mm/yyyy', 'Only if the business registers during the plan'),
          ...line(2, 'VAT Registration Threshold', 90000, '#,##0', 'Sales in 12 months at which an unregistered business must register')]);
        await store.ensureNames(Object.fromEntries(T.VAT_NAMES.map((nm, i) => [nm, `='${s}'!$D$${top + i}`])));
      });
    } catch (e) { console.warn('VAT settings not added', e); }   // the model then treats the business as registered
  };
  /** Product cost formulas this workbook has an older version of (Products, ProductElements, ElementSources): [] when up to date */
  T.costFormulaGaps = async function (store) {
    const specs = T.TEMPLATE ? T.TEMPLATE.tables.filter(t => ['Products', 'ProductElements', 'ElementSources'].includes(t.name)) : [];
    return specs.length && store.inspectTables ? (await store.inspectTables(specs)).filter(r => r.gaps.length || (r.missingCols || []).length) : [];
  };
  T.updateCostFormulas = async function (store, found) {
    await T.ensureTermTables(store);   // the import duty columns read DefaultTerms
    await T.ensureVat(store);          // the landed cost reads the VAT settings
    for (const r of found) if ((r.missingCols || []).length) await store.ensureColumns(r.name, r.missingCols, r.calcCols);
    const failed = [];
    for (const r of found) failed.push(...((await store.repairTable(r.name, { formulas: r.gaps })) || []));
    if (failed.length) throw new Error(failed.join('; '));
  };
  /** The VAT settings as { VatRate, VatRegistered, VatRegisteredFrom, VatThreshold }; any the workbook lacks take their default */
  T.readVat = async function (store) {
    const out = { VatRate: 0, VatRegistered: 'YES', VatRegisteredFrom: null, VatThreshold: 90000 };
    const names = Object.keys(out);
    const take = r => { for (const k of Object.keys(r)) if (r[k] !== null && r[k] !== undefined && r[k] !== '') out[k] = r[k]; };
    try { take(await store.readValues(names)); }
    catch (e) { for (const nm of names) { try { take(await store.readValues([nm])); } catch (e2) { /* keep the default */ } } }
    return out;
  };
  /**
   * Must an unregistered business register? Sales (the Ledger's Revenue rows, in GBP) in any 12 months over the threshold.
   * rows: one scenario, version and case. Returns null, or { month (month start), sales, from (when registration takes effect) }.
   * Registration takes effect on the first of the second month after the month the threshold is passed.
   */
  T.vatThresholdCheck = function (rows, values) {
    const limit = T.num(values.VatThreshold) ?? 90000, vat = T.vatRules(values, []);
    if (!(limit > 0)) return null;
    const by = new Map();
    for (const r of rows) if (r.Section === 'Revenue' && r.Period && r.Amount) by.set(r.Period, (by.get(r.Period) || 0) + Number(r.Amount));
    for (const m of [...by.keys()].sort((a, b) => a - b)) {
      const start = T.addMonths(m, -11);
      let sales = 0; for (const [p, a] of by) if (p >= start && p <= m) sales += a;
      const from = T.addMonths(m, 2);
      if (sales > limit) return vat.us(from) ? null : { month: m, sales, from };
    }
    return null;
  };

  /** Parameters the workbook reads by name (Entities[Currency] and Entities[PaymentDays] use TERMVALUE),
   *  so terms of these types must have them: [name, unit] */
  T.REQUIRED_TERM_PARAMS = {
    Payment: [['Days to pay', 'days']],
    Currency: [['Currency', 'text']]
  };

  /** Term types where only one term applies at a time (several are fine if their dates don't overlap).
   *  Fee isn't: a customer can have several fees running at once, and they all apply. */
  T.SINGLE_TERM_TYPES = ['Payment', 'Currency', 'Returns', 'Discount', 'Settlement discount', 'Rebate', 'Deposit', 'Factoring', 'Marketing contribution', 'Interest', 'Import duty'];
  /** Kinds that can be set as defaults for a type or for everyone (Commercial terms → Default terms).
   *  Royalty isn't: it belongs to one licensor's contract, and a licensor can have several.
   *  Factoring isn't: the business's facility is on Business parameters, and a customer's own term is the exception. */
  T.DEFAULTABLE_KINDS = ['Payment', 'Returns', 'Fee', 'Discount', 'Settlement discount', 'Rebate', 'Deposit', 'Marketing contribution', 'Interest', 'Import duty'];
  /** Term types added to TermTypes when a workbook lacks them (steps 3 to 5, import duty) */
  T.NEW_TERM_TYPES = ['Discount', 'Settlement discount', 'Rebate', 'Deposit', 'Factoring', 'Royalty', 'Marketing contribution', 'Import duty'];
  /** Import duty parameters by name: the workbook's ElementSources[DutyPct] and [DutyUnit] read them */
  T.DUTY_PARAMS = { pct: 'Duty', perUnit: 'Charge per unit', days: 'Days to pay' };

  // ---------- term kinds: what each type of term means to the model (docs/contract-terms-proposal.md) ----------
  /** kind (= TermType name) -> { for, used, effect, params: [{ name, unit, required, choices, help }] }.
   *  used: the model applies it now. The Commercial terms screen offers these parameters. */
  T.TERM_KINDS = {
    Payment: { for: 'All', used: true, effect: 'Sets when each invoice is paid: the days to pay, counted from the invoice date or from the end of its month.',
      params: [{ name: 'Days to pay', unit: 'days', required: true },
        { name: 'Counted from', unit: 'text', choices: ['Invoice date', 'End of month'], help: 'End of month: for example 30 days EOM is paid 30 days after the end of the invoice month' }] },
    Returns: { for: 'Customer', used: true, effect: 'Budget and Forecast orders expect this share back, credited when the return window closes and taken off what the customer pays.',
      params: [{ name: 'Max returns', unit: '%', required: true }, { name: 'Return window', unit: 'days', required: true, help: 'Days after shipment' }] },
    Fee: { for: 'Customer', used: true, effect: 'Budget and Forecast orders pay this fee (per unit, in the order’s currency, or a % of the order value), taken off what the customer pays. A customer can have several fees at once and they all apply; their own fees replace any default fees.',
      params: [{ name: 'Amount per unit', unit: '£' }, { name: 'Share of sales', unit: '%' }, { name: 'Unit name', unit: 'text' },
        { name: 'Products', unit: 'text', optional: true, help: 'SKUs or product names, separated by commas. Leave blank for every product' }], oneOf: ['£', '%'] },
    Discount: { for: 'Customer', used: true, effect: 'Budget and Forecast orders with no discount of their own get this much off the list price. Shown as Trade discounts under Revenue.',
      params: [{ name: 'Discount', unit: '%', required: true, help: 'Off the list price' }] },
    'Settlement discount': { for: 'All', used: true, effect: 'Budget and Forecast invoices that are paid early get this discount. The share that takes it is paid on the early date, less the discount: a finance cost on sales, finance income on purchases.',
      params: [{ name: 'Discount', unit: '%', required: true }, { name: 'Paid within', unit: 'days', required: true, help: 'Days after the invoice' },
        { name: 'Take-up', unit: '%', required: true, default: '100', help: 'The share of invoices paid early to take the discount (100% = all of them)' }] },
    Rebate: { for: 'All', used: true, effect: 'A share of Budget and Forecast sales (or of product purchases from a supplier), accrued each month and paid at the end of each period. With a threshold, nothing is due for a period whose sales stay below it.',
      params: [{ name: 'Rebate', unit: '%', required: true, help: 'Of net sales (sales less returns), or of purchases' },
        { name: 'Paid', unit: 'text', choices: ['Yearly', 'Quarterly', 'Monthly'], help: 'Periods are counted from the plan start' },
        { name: 'Threshold', unit: '£', help: 'Sales (or purchases) in a period, in the order’s currency, before any rebate is due. Once reached, the rebate applies to all of that period' },
        { name: 'Days after period end', unit: 'days', help: 'When it’s paid (blank = 30)' }] },
    Deposit: { for: 'All', used: true, effect: 'Part of each order (with its VAT) is paid around the order date; the rest is paid on the payment term. Applies to every scenario, like the payment term. A customer’s deposit shows as negative debtors until the order is invoiced; a deposit to a supplier is on product purchases.',
      params: [{ name: 'Deposit', unit: '%', required: true, help: 'Share of the order paid up front' },
        { name: 'Days from order', unit: 'days', required: true, default: '0', signed: true, help: 'When it’s paid, in days after the order date (negative = before it)' }] },
    Factoring: { for: 'Customer', used: true, effect: 'The customer’s invoices are factored: the factor pays the advance when you invoice, and the balance less its fee when the customer pays. Replaces the business’s factoring (Business parameters) for this customer, as an exception to the facility; an advance and fee of 0 means not factored. Applies to every scenario.',
      params: [{ name: 'Advance', unit: '%', required: true, help: 'Share of each invoice (with VAT) paid by the factor when you invoice' },
        { name: 'Fee', unit: '%', required: true, help: 'Share of each invoice the factor keeps' }] },
    Currency: { for: 'All', used: true, effect: 'The default currency for orders, element sources and overheads. Each entry can still choose another.',
      params: [{ name: 'Currency', unit: 'text', required: true }] },
    Royalty: { for: 'Supplier', used: true, effect: 'A royalty or licence owed to this licensor on Budget and Forecast sales of the products listed (without a Products parameter, every product): a % of net sales or an amount per unit, in the order’s currency. Built up month by month under Cost of sales and paid after each period. An order with its own licence fee uses that instead.',
      params: [{ name: 'Royalty', unit: '%', help: 'Of net sales (sales less returns)' }, { name: 'Amount per unit', unit: '£' },
        { name: 'Products', unit: 'text', optional: true, help: 'SKUs or product names, separated by commas. Leave blank for every product' },
        { name: 'Paid', unit: 'text', choices: ['Quarterly', 'Yearly', 'Monthly'], help: 'Periods are counted from the plan start' },
        { name: 'Days after period end', unit: 'days', help: 'When it’s paid (blank = 30)' }], oneOf: ['%', '£'] },
    'Marketing contribution': { for: 'Customer', used: true, effect: 'A share of the customer’s Budget and Forecast net sales that you pay towards their marketing. Built up month by month under Overheads and paid after each period.',
      params: [{ name: 'Contribution', unit: '%', required: true, help: 'Of net sales (sales less returns)' },
        { name: 'Paid', unit: 'text', choices: ['Quarterly', 'Yearly', 'Monthly'], help: 'Periods are counted from the plan start' },
        { name: 'Days after period end', unit: 'days', help: 'When it’s paid (blank = 30)' }] },
    Interest: { for: 'All', used: true, effect: 'Late payment: invoices are paid this many days after they’re due, in every scenario. With an interest rate, Budget and Forecast invoices that aren’t factored also carry interest for those days: income from a customer, a cost to a supplier (product purchases).',
      params: [{ name: 'Days late', unit: 'days', required: true, help: 'Days after the due date that payment usually arrives' },
        { name: 'Interest rate', unit: '%', help: 'A year, charged on late payments (optional)' }] },
    'Import duty': { for: 'Supplier', used: true, effect: 'Goods from this supplier carry import duty: a % of their cost (in GBP) plus an optional charge per unit. It’s added to the supplier’s cost when choosing an element’s most expensive source, so it raises the product’s base cost and price. In the model it’s its own Import duty line under Cost of sales, paid to customs in GBP; the supplier is still paid the net cost. Applies to every scenario.',
      params: [{ name: 'Duty', unit: '%', required: true, help: 'Of the element’s cost, converted to GBP' },
        { name: 'Charge per unit', unit: '£', help: 'In GBP, per unit of the element bought (clearance, freight). Optional' },
        { name: 'Days to pay', unit: 'days', default: '0', help: 'Days after the purchase that customs is paid (0 = on import; about 45 with a duty deferment account)' }] },
    Penalty: { for: 'All', used: false, effect: 'Not used by the model.' , params: [] },
    Period: { for: 'All', used: false, effect: 'Not used by the model.', params: [] }
  };

  /** Default terms: a term that applies to every customer (or supplier) of a type, or to all of them (blank TypeID),
   *  when their own contract has none of that kind. Created by the panel. */
  T.TERM_TABLES = { DefaultTerms: ['DefaultTermID', 'Relationship', 'TypeID', 'TermID', 'Start', 'End'] };
  T.IDS.defaultTerm = { prefix: 'DT', width: 3 };
  T.CONTRACT_DATE_COLUMNS = ['Start', 'End'];

  /** Adds contract dates and the DefaultTerms table to a workbook that lacks them (safe to call often) */
  T.ensureTermTables = async function (store) {
    try { await store.ensureColumns('EntityContracts', T.CONTRACT_DATE_COLUMNS); } catch (e) { /* no EntityContracts table (an empty workbook) */ }
    try { await store.ensureTable('Commercial Terms', 'DefaultTerms', T.TERM_TABLES.DefaultTerms, null, null, 'AH'); } catch (e) { /* not allowed or no sheet */ }
    // the term types the model knows, added to older workbooks
    try {
      const tt = (await store.loadTables(['TermTypes'])).TermTypes.rows;
      const have = new Set(tt.map(t => String(t.TermType || '').trim().toLowerCase()));
      const ids = tt.map(t => t.TermTypeID);
      const add = [];
      for (const name of T.NEW_TERM_TYPES) {
        if (have.has(name.toLowerCase())) continue;
        const id = T.nextId(ids, 'TT', 2); ids.push(id);
        add.push({ TermTypeID: id, TermType: name });
      }
      if (add.length) await store.addRows('TermTypes', add);
    } catch (e) { /* no TermTypes table, or not allowed */ }
  };

  /** Case values that change a term: Parameter "Term|<TermID>|<parameter name>" */
  T.TERM_CASE_PREFIX = 'Term|';
  T.termCaseRef = (termId, paramName) => `${T.TERM_CASE_PREFIX}${termId}|${paramName}`;
  T.parseTermCaseRef = ref => { const m = /^Term\|([^|]+)\|(.+)$/.exec(String(ref || '')); return m ? { termId: m[1], param: m[2] } : null; };
  /** TermParameters rows with a case's term changes applied (values: the case's parameter values) */
  T.termParamsForCase = function (rows, values) {
    const over = new Map();
    for (const [k, v] of Object.entries(values || {})) { const r = T.parseTermCaseRef(k); if (r) over.set(`${r.termId}|${r.param.toLowerCase()}`, v); }
    if (!over.size) return rows;
    return rows.map(p => { const k = `${p.TermID}|${String(p.ParameterName || '').trim().toLowerCase()}`; return over.has(k) ? Object.assign({}, p, { ParameterValue: over.get(k) }) : p; });
  };

  /** Payment date: from + days, or the end of from's month + days */
  T.payDate = function (from, pay) {
    if (!from) return from;
    if (!pay) return from;
    if (pay.eom) { const d = T.serialToDate(from); return T.dateToSerial(new Date(Date.UTC(d.getUTCFullYear(), d.getUTCMonth() + 1, 0))) + pay.days; }
    return from + pay.days;
  };

  /**
   * Which term of each kind applies to a customer or supplier on a date. For each kind the first match wins:
   *   1. the entity's own contract (EntityContracts), valid on the date (blank Start/End = always)
   *   2. the default for the entity's type (DefaultTerms with its TypeID)
   *   3. the default for all customers or all suppliers (DefaultTerms with a blank TypeID)
   * (An order's own values come before all of these: the caller checks them.)
   * tb: { CommercialTerms, TermParameters, EntityContracts, Entities, TermTypes?, DefaultTerms? } (each { rows })
   */
  T.termResolver = function (tb) {
    const rows = k => (tb[k] && tb[k].rows) || [];
    const typeName = new Map(rows('TermTypes').map(t => [t.TermTypeID, t.TermType]));
    const termById = new Map(rows('CommercialTerms').map(t => [t.TermID, Object.assign({}, t, { kind: t.TermType || typeName.get(t.TermTypeID) || '' })]));
    const params = new Map();
    for (const p of rows('TermParameters')) { if (!params.has(p.TermID)) params.set(p.TermID, []); params.get(p.TermID).push(p); }
    const ent = new Map(rows('Entities').map(e => [e.EntityID, e]));
    const num = v => (v === null || v === undefined || v === '' || isNaN(v) ? null : Number(v));
    const dt = v => { const x = num(v); return x && x > 0 ? x : null; };
    const links = new Map();   // key -> [{ term, start, end, source }]
    const push = (key, term, start, end, source) => { if (!term) return; if (!links.has(key)) links.set(key, []); links.get(key).push({ term, start: dt(start), end: dt(end), source }); };
    for (const l of rows('EntityContracts')) push('E|' + l.EntityID, termById.get(l.TermID), l.Start, l.End, 'contract');
    for (const d of rows('DefaultTerms')) push(d.TypeID ? 'T|' + d.TypeID : 'R|' + (d.Relationship || 'Customer'), termById.get(d.TermID), d.Start, d.End, d.TypeID ? 'type' : 'default');
    const valid = (l, date) => !date || ((!l.start || l.start <= date) && (!l.end || date <= l.end));
    const cache = new Map();

    /** { term, source, params: [{ ParameterName, ParameterValue, Unit }] } or null */
    function find(entityId, kind, date) {
      const ck = `${entityId}|${kind}|${date || ''}`;
      if (cache.has(ck)) return cache.get(ck);
      const e = ent.get(entityId) || {};
      let hit = null;
      for (const key of ['E|' + entityId, e.TypeID ? 'T|' + e.TypeID : null, 'R|' + (e.Relationship || 'Customer')]) {
        if (!key) continue;
        const ok = (links.get(key) || []).filter(l => l.term.kind === kind && valid(l, date));
        if (ok.length) {
          // overlapping dated terms: the one that started last wins
          ok.sort((a, b) => (b.start || 0) - (a.start || 0));
          hit = { term: ok[0].term, source: ok[0].source, params: params.get(ok[0].term.TermID) || [] };
          break;
        }
      }
      cache.set(ck, hit);
      return hit;
    }
    const byUnit = (ps, unit) => ps.find(p => p.Unit === unit && num(p.ParameterValue) !== null);
    const byName = (ps, name) => ps.find(p => String(p.ParameterName || '').trim().toLowerCase() === name.toLowerCase());
    /** "Paid" (Monthly / Quarterly / Yearly) and "Days after period end" of a periodic term */
    const periodOf = (ps, dflt = 12) => {
      const pd = byName(ps, 'Paid'), dd = byName(ps, 'Days after period end');
      const how = String(pd ? pd.ParameterValue || '' : '').toLowerCase();
      return { months: /month/.test(how) ? 1 : /quarter/.test(how) ? 3 : /year|annual/.test(how) ? 12 : dflt, days: dd && num(dd.ParameterValue) !== null ? num(dd.ParameterValue) : 30 };
    };

    return {
      find,
      /** { days, eom, term, source } or null */
      payment(entityId, date) {
        const f = find(entityId, 'Payment', date); if (!f) return null;
        const d = byName(f.params, 'Days to pay') || byUnit(f.params, 'days');
        const from = byName(f.params, 'Counted from');
        return { days: d ? num(d.ParameterValue) || 0 : 0, eom: !!from && /month/i.test(String(from.ParameterValue)), term: f.term, source: f.source };
      },
      /** { pct, days, term, source } or null */
      returns(entityId, date) {
        const f = find(entityId, 'Returns', date); if (!f) return null;
        const p = byUnit(f.params, '%'), d = byUnit(f.params, 'days');
        return { pct: p ? num(p.ParameterValue) : 0, days: d ? num(d.ParameterValue) : 0, term: f.term, source: f.source };
      },
      /** Every fee that applies: [{ perUnit, pct, unitName, products, term, source }] (one of perUnit / pct each).
       *  The first level with any Fee term valid on the date supplies them all (the customer's own fees replace the
       *  defaults). keys (ProductID, SKU, name): fees with a Products list keep only those that list one of them;
       *  without keys, every fee of that level is returned. */
      fees(entityId, date, keys) {
        const ck = `fees|${entityId}|${date || ''}`;
        let all = cache.get(ck);
        if (!all) {
          all = [];
          const e = ent.get(entityId) || {};
          for (const key of ['E|' + entityId, e.TypeID ? 'T|' + e.TypeID : null, 'R|' + (e.Relationship || 'Customer')]) {
            if (!key) continue;
            const ok = (links.get(key) || []).filter(l => l.term.kind === 'Fee' && valid(l, date));
            if (!ok.length) continue;
            const seen = new Set();
            for (const l of ok) {
              if (seen.has(l.term.TermID)) continue; seen.add(l.term.TermID);
              const ps = params.get(l.term.TermID) || [];
              const pu = byName(ps, 'Amount per unit') || byUnit(ps, '£'), pc = byName(ps, 'Share of sales') || byUnit(ps, '%');
              const un = byName(ps, 'Unit name'), pr = byName(ps, 'Products');
              const perUnit = pu && num(pu.ParameterValue) !== null ? num(pu.ParameterValue) : 0;
              all.push({ perUnit, pct: perUnit ? 0 : (pc ? num(pc.ParameterValue) || 0 : 0), unitName: un ? String(un.ParameterValue || '') : '',
                products: String(pr ? pr.ParameterValue || '' : '').split(',').map(s => s.trim().toLowerCase()).filter(Boolean),
                term: l.term, source: l.source });
            }
            break;
          }
          cache.set(ck, all);
        }
        if (!keys) return all;
        const want = new Set(keys.filter(Boolean).map(k => String(k).trim().toLowerCase()));
        return all.filter(f => !f.products.length || f.products.some(x => want.has(x)));
      },
      /** The first fee that applies, or null (older callers; use fees for all of them) */
      fee(entityId, date) { return this.fees(entityId, date)[0] || null; },
      /** trade discount { pct, term, source } or null */
      discount(entityId, date) {
        const f = find(entityId, 'Discount', date); if (!f) return null;
        const p = byName(f.params, 'Discount') || byUnit(f.params, '%');
        return { pct: p ? num(p.ParameterValue) || 0 : 0, term: f.term, source: f.source };
      },
      /** settlement discount { pct, days, takeUp, term, source } or null */
      settlement(entityId, date) {
        const f = find(entityId, 'Settlement discount', date); if (!f) return null;
        const p = byName(f.params, 'Discount') || byUnit(f.params, '%'), d = byName(f.params, 'Paid within') || byUnit(f.params, 'days');
        const t = byName(f.params, 'Take-up');
        const take = t && num(t.ParameterValue) !== null ? num(t.ParameterValue) : 1;
        return { pct: p ? num(p.ParameterValue) || 0 : 0, days: d ? num(d.ParameterValue) || 0 : 0, takeUp: Math.max(0, Math.min(1, take)), term: f.term, source: f.source };
      },
      /** rebate { pct, months (1, 3 or 12), threshold, days, term, source } or null */
      rebate(entityId, date) {
        const f = find(entityId, 'Rebate', date); if (!f) return null;
        const p = byName(f.params, 'Rebate') || byUnit(f.params, '%'), pd = byName(f.params, 'Paid');
        const th = byName(f.params, 'Threshold'), dd = byName(f.params, 'Days after period end');
        const how = String(pd ? pd.ParameterValue || '' : '').toLowerCase();
        return { pct: p ? num(p.ParameterValue) || 0 : 0, months: /month/.test(how) ? 1 : /quarter/.test(how) ? 3 : 12,
          threshold: th ? num(th.ParameterValue) || 0 : 0, days: dd && num(dd.ParameterValue) !== null ? num(dd.ParameterValue) : 30, term: f.term, source: f.source };
      },
      /** deposit { pct, days, term, source } or null */
      deposit(entityId, date) {
        const f = find(entityId, 'Deposit', date); if (!f) return null;
        const p = byName(f.params, 'Deposit') || byUnit(f.params, '%'), d = byName(f.params, 'Days from order') || byUnit(f.params, 'days');
        return { pct: p ? num(p.ParameterValue) || 0 : 0, days: d ? num(d.ParameterValue) || 0 : 0, term: f.term, source: f.source };
      },
      /** marketing contribution { pct, months, days, term, source } or null */
      marketing(entityId, date) {
        const f = find(entityId, 'Marketing contribution', date); if (!f) return null;
        const p = byName(f.params, 'Contribution') || byUnit(f.params, '%');
        return Object.assign({ pct: p ? num(p.ParameterValue) || 0 : 0, term: f.term, source: f.source }, periodOf(f.params));
      },
      /** late payment { days, rate, term, source } or null */
      late(entityId, date) {
        const f = find(entityId, 'Interest', date); if (!f) return null;
        const d = byName(f.params, 'Days late'), r = byName(f.params, 'Interest rate');
        return { days: d ? num(d.ParameterValue) || 0 : 0, rate: r ? num(r.ParameterValue) || 0 : 0, term: f.term, source: f.source };
      },
      /** royalties due on a product sold on a date: every licensor contract (EntityContracts only) whose Products list
       *  matches one of keys (ProductID, SKU, name; blank list = every product).
       *  [{ entityId, pct, perUnit, months, days, term }] */
      royalties(keys, date) {
        const want = new Set((keys || []).filter(Boolean).map(k => String(k).trim().toLowerCase()));
        const out = [];
        for (const [key, ls] of links) {
          if (!key.startsWith('E|')) continue;
          for (const l of ls) {
            if (l.term.kind !== 'Royalty' || !valid(l, date)) continue;
            const ps = params.get(l.term.TermID) || [];
            const pr = byName(ps, 'Products');
            const list = String(pr ? pr.ParameterValue || '' : '').split(',').map(s => s.trim().toLowerCase()).filter(Boolean);
            if (list.length && !list.some(x => want.has(x))) continue;
            const pc = byName(ps, 'Royalty') || byUnit(ps, '%'), pu = byName(ps, 'Amount per unit') || byUnit(ps, '£');
            out.push(Object.assign({ entityId: key.slice(2), pct: pu && num(pu.ParameterValue) ? 0 : (pc ? num(pc.ParameterValue) || 0 : 0), perUnit: pu ? num(pu.ParameterValue) || 0 : 0, term: l.term }, periodOf(ps, 3)));
          }
        }
        return out;
      },
      /** import duty on goods from a supplier { pct, perUnit (GBP), days, term, source } or null */
      duty(entityId, date) {
        const f = find(entityId, 'Import duty', date); if (!f) return null;
        const p = byName(f.params, T.DUTY_PARAMS.pct) || byUnit(f.params, '%'), u = byName(f.params, T.DUTY_PARAMS.perUnit), d = byName(f.params, T.DUTY_PARAMS.days);
        return { pct: p ? num(p.ParameterValue) || 0 : 0, perUnit: u ? num(u.ParameterValue) || 0 : 0, days: d ? num(d.ParameterValue) || 0 : 0, term: f.term, source: f.source };
      },
      /** factoring { advance, fee, term, source } or null (no term: the Dashboard values apply) */
      factoring(entityId, date) {
        const f = find(entityId, 'Factoring', date); if (!f) return null;
        const a = byName(f.params, 'Advance'), fe = byName(f.params, 'Fee');
        return { advance: a ? num(a.ParameterValue) || 0 : 0, fee: fe ? num(fe.ParameterValue) || 0 : 0, term: f.term, source: f.source };
      },
      currency(entityId, date) {
        const f = find(entityId, 'Currency', date); if (!f) return null;
        const c = byName(f.params, 'Currency'); return c && c.ParameterValue ? String(c.ParameterValue) : null;
      }
    };
  };

  /** Short description of a resolved term's source, for screens */
  T.termSourceText = s => ({ contract: 'their contract', type: 'the default for their type', default: 'the business default' }[s] || '');

  // ---------- currency terms: a customer's or supplier's default currency is the Currency term in their contract ----------
  const termTypeName = (d, t) => t.TermType || ((d.TermTypes ? d.TermTypes.rows : []).find(x => x.TermTypeID === t.TermTypeID) || {}).TermType;
  /** The currency a term sets, or null if it isn't a currency term. d: { CommercialTerms, TermParameters, TermTypes } */
  T.currencyOfTerm = function (d, termId) {
    const t = d.CommercialTerms.rows.find(x => x.TermID === termId);
    if (!t || termTypeName(d, t) !== 'Currency') return null;
    const p = d.TermParameters.rows.find(x => x.TermID === termId && x.ParameterName === 'Currency');
    return p && p.ParameterValue ? String(p.ParameterValue) : null;
  };
  /** The existing "Trading currency" term for a currency, or null */
  T.currencyTermId = function (d, cur) {
    const t = d.CommercialTerms.rows.find(x => T.currencyOfTerm(d, x.TermID) === cur);
    return t ? t.TermID : null;
  };
  /** The term for a currency, created ("Trading currency - USD") if there isn't one. Returns its TermID. */
  T.ensureCurrencyTerm = async function (store, d, cur) {
    const have = T.currencyTermId(d, cur);
    if (have) return have;
    const id = T.nextId(d.CommercialTerms.rows.map(t => t.TermID), T.IDS.term.prefix, T.IDS.term.width);
    const pid = T.nextId(d.TermParameters.rows.map(p => p.TermParamID), T.IDS.termParam.prefix, T.IDS.termParam.width);
    const typeId = ((d.TermTypes ? d.TermTypes.rows : []).find(t => t.TermType === 'Currency') || {}).TermTypeID || null;
    const term = { TermID: id, TermTypeID: typeId, AppliesTo: 'All', Name: `Trading currency - ${cur}`, Description: null };
    const param = { TermParamID: pid, TermID: id, ParameterName: 'Currency', ParameterValue: cur, Unit: 'text' };
    await store.addRows('CommercialTerms', [term]);
    await store.addRows('TermParameters', [param]);
    d.CommercialTerms.rows.push(Object.assign({ TermType: 'Currency' }, term)); d.TermParameters.rows.push(param);
    return id;
  };
})(window.T);

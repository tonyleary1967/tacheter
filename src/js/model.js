/* Tacheter add-in: what the screens know about the workbook (see docs/data-model-proposal.md). */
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
      title: 'Trading (revenue and cost of sales)', items: [
        { ref: 'SP_Adjust', label: 'Sell price adjust', kind: 'pct', signed: true, help: 'Adjusts all product sell prices: changes revenue and gross margin' },
        { ref: 'CP_Adjust', label: 'Cost price adjust', kind: 'pct', signed: true, help: 'Adjusts all product costs: changes direct costs and gross margin' }
      ]
    },
    {
      title: 'Overheads', items: [
        { ref: 'OOC_Adjust', label: 'Overheads adjust', kind: 'pct', signed: true, help: 'General adjustment to other operating costs' },
        { ref: 'Mktg_Adjust', label: 'Marketing adjust', kind: 'pct', signed: true, help: 'Adjustment to marketing costs' },
        { ref: 'MarketingSpendPct', label: 'Marketing spend', kind: 'pct', help: 'Share of revenue spent on marketing' }
      ]
    },
    {
      title: 'Payroll', items: [
        { ref: 'Pay_Adjust', label: 'Pay review', kind: 'pct', signed: true, help: 'Annual salary review' },
        { ref: '_NILower', label: 'NI primary threshold (weekly)', kind: 'money', pair: '_NILowerRate' },
        { ref: '_NIUpper', label: 'NI upper threshold (weekly)', kind: 'money', pair: '_NIUpperRate' },
        { ref: '_NIEmployer', label: 'Employer NI threshold (weekly)', kind: 'money', pair: '_NIEmployerRate' }
      ]
    },
    {
      title: 'Cash flow', items: [
        { ref: '_DebtorDelay', label: 'Debtor delay', kind: 'days', help: "Added to each customer's contract payment days" },
        { ref: '_CreditorDelay', label: 'Creditor delay', kind: 'days', help: "Added to each supplier's contract payment days" },
        { ref: 'Factor_OnDelivery', label: 'Factored on delivery', kind: 'pct', help: 'Share of revenue received when the customer is invoiced' },
        { ref: 'Factor_OnSettlement', label: 'Factored on settlement', kind: 'pct', help: 'Further share received when the customer pays' }
      ]
    },
    {
      title: 'General', items: [
        { ref: 'ReportingCurrency', label: 'Reporting currency', kind: 'currency', help: 'The default for new customers, suppliers, products and reports. Amounts stay in the currency they were entered in; reports convert them.' },
        { ref: 'VatRate', label: 'VAT rate', kind: 'pct' }
      ]
    }
  ];

  /** Parameters a case can override - the ones the model (ledger.js) reads. ref = defined name. */
  T.CASE_PARAMS = [
    { ref: 'SP_Adjust', label: 'Sell price adjust', kind: 'pct', group: 'Trading' },
    { ref: 'CP_Adjust', label: 'Cost price adjust', kind: 'pct', group: 'Trading' },
    { ref: 'OOC_Adjust', label: 'Overheads adjust', kind: 'pct', group: 'Overheads' },
    { ref: 'Mktg_Adjust', label: 'Marketing adjust', kind: 'pct', group: 'Overheads' },
    { ref: 'MarketingSpendPct', label: 'Marketing spend (% of revenue)', kind: 'pct', group: 'Overheads' },
    { ref: 'Pay_Adjust', label: 'Pay review', kind: 'pct', group: 'Payroll' },
    { ref: '_NIEmployer', label: 'Employer NI threshold (weekly)', kind: 'money', group: 'Payroll' },
    { ref: '_NIEmployerRate', label: 'Employer NI rate', kind: 'pct', group: 'Payroll' },
    { ref: '_DebtorDelay', label: 'Debtor delay', kind: 'days', group: 'Cash flow' },
    { ref: '_CreditorDelay', label: 'Creditor delay', kind: 'days', group: 'Cash flow' },
    { ref: 'Factor_OnDelivery', label: 'Factored on delivery', kind: 'pct', group: 'Cash flow' },
    { ref: 'Factor_OnSettlement', label: 'Factored on settlement', kind: 'pct', group: 'Cash flow' },
    { ref: 'OPENING_BANK', label: 'Opening bank', kind: 'money', group: 'Cash flow' },
    { ref: 'VatRate', label: 'VAT rate (sales and product cost)', kind: 'pct', group: 'General' }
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

  /** Parameters the workbook reads by name (Entities[Currency] and Entities[PaymentDays] use TERMVALUE),
   *  so terms of these types must have them: [name, unit] */
  T.REQUIRED_TERM_PARAMS = {
    Payment: [['Days to pay', 'days']],
    Currency: [['Currency', 'text']]
  };

  /** Term types where an entity can only have one term at a time */
  T.SINGLE_TERM_TYPES = ['Payment', 'Currency', 'Returns'];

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

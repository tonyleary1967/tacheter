/* Antic add-in: the report engine for universal reports (docs/universal-reports-proposal.md).
 * T.runReport(ledger, def, ctx) -> figures; T.reportText(result) -> summary sentences.
 *
 * def = {
 *   measures: ['revenue', 'grossProfit', ...],                       keys of T.MEASURES
 *   filters:  { Case, Scenario, Version, CustomerType: [..], Product: [..], ... }   empty = all
 *   by:       null | dimension key of T.DIMENSIONS                   one row per value
 *   window:   { from, to, grain: 'total' | 'month' | 'quarter' | 'year' }   from/to are month-start serials
 *   compare:  null | { field: 'Case' | 'Scenario' | 'Version', value }
 * }
 * ctx = { openingBank: { caseName: amount } }
 * Rows with no version count in every version (as in the report sheets). */
window.T = window.T || {};

(function (T) {
  'use strict';

  const PL = ['Revenue', 'Cost of sales', 'Payroll', 'Overheads', 'Finance', 'Other income'];
  const sumIf = (rows, f, test) => { let s = 0; for (const r of rows) if (test(r)) s += Number(r[f]) || 0; return s; };

  /** kind: money | pct | number. type: flow (by Period), cash (by CashPeriod), balance (at the window end, whole business)
   *  calc(rows) for flow/cash measures; ratio measures name their parts */
  T.MEASURES = {
    revenue:     { label: 'Revenue', kind: 'money', type: 'flow', calc: rs => sumIf(rs, 'Amount', r => r.Section === 'Revenue') },
    sales:       { label: 'Sales (before returns)', kind: 'money', type: 'flow', calc: rs => sumIf(rs, 'Amount', r => r.Section === 'Revenue' && r.Line === 'Sales') },
    returns:     { label: 'Returns', kind: 'money', type: 'flow', calc: rs => sumIf(rs, 'Amount', r => r.Section === 'Revenue' && r.Line === 'Returns') },
    discounts:   { label: 'Discounts and rebates', kind: 'money', type: 'flow', calc: rs => sumIf(rs, 'Amount', r => r.Section === 'Revenue' && (r.Line === 'Trade discounts' || r.Line === 'Rebates')) },
    costOfSales: { label: 'Cost of sales', kind: 'money', type: 'flow', calc: rs => sumIf(rs, 'Amount', r => r.Section === 'Cost of sales') },
    grossProfit: { label: 'Gross profit', kind: 'money', type: 'flow', calc: rs => sumIf(rs, 'Amount', r => r.Section === 'Revenue' || r.Section === 'Cost of sales') },
    grossMargin: { label: 'Gross margin', kind: 'pct', type: 'ratio', of: ['grossProfit', 'revenue'] },
    payroll:     { label: 'Payroll', kind: 'money', type: 'flow', calc: rs => sumIf(rs, 'Amount', r => r.Section === 'Payroll') },
    overheads:   { label: 'Overheads', kind: 'money', type: 'flow', calc: rs => sumIf(rs, 'Amount', r => r.Section === 'Overheads') },
    finance:     { label: 'Finance costs', kind: 'money', type: 'flow', calc: rs => sumIf(rs, 'Amount', r => r.Section === 'Finance') },
    otherIncome: { label: 'Other income', kind: 'money', type: 'flow', calc: rs => sumIf(rs, 'Amount', r => r.Section === 'Other income') },
    netProfit:   { label: 'Net profit', kind: 'money', type: 'flow', calc: rs => sumIf(rs, 'Amount', r => PL.includes(r.Section)) },
    netMargin:   { label: 'Net margin', kind: 'pct', type: 'ratio', of: ['netProfit', 'revenue'] },
    units:       { label: 'Units sold', kind: 'number', type: 'flow', calc: rs => sumIf(rs, 'Quantity', r => r.Line === 'Sales') },
    avgPrice:    { label: 'Average selling price', kind: 'money', type: 'ratio', of: ['sales', 'units'] },
    orders:      { label: 'Orders', kind: 'number', type: 'flow', calc: rs => new Set(rs.filter(r => r.Source === 'Order' && r.Line === 'Sales' && r.Amount).map(r => r.SourceID)).size },
    cashIn:      { label: 'Cash in', kind: 'money', type: 'cash', calc: rs => sumIf(rs, 'Cash', r => r.Cash > 0) },
    cashOut:     { label: 'Cash out', kind: 'money', type: 'cash', calc: rs => sumIf(rs, 'Cash', r => r.Cash < 0) },
    netCash:     { label: 'Net cash flow', kind: 'money', type: 'cash', calc: rs => sumIf(rs, 'Cash', () => true) },
    closingBank: { label: 'Closing bank', kind: 'money', type: 'balance' },
    lowestBank:  { label: 'Lowest bank', kind: 'money', type: 'balance' },
    fundingNeed: { label: 'Funding needed', kind: 'money', type: 'balance' },
    // ---------- stock (08/12/2026). type 'level': a value at the end of the period, worked out from every row up to then,
    // so it can be broken down (by element, supplier…). type 'derived': from other measures, f(values, period).
    stockValue:     { label: 'Stock value (at cost)', kind: 'money', type: 'level', calc: (rs, p) => stockAt(rs, p.to) },
    stockBought:    { label: 'Stock bought', kind: 'money', type: 'flow', calc: rs => sumIf(rs, 'Amount', r => r.Section === 'Stock' && r.Balance === 'Stock' && r.Line !== 'Opening stock') },
    costFromStock:  { label: 'Cost of sales from stock', kind: 'money', type: 'flow', calc: rs => sumIf(rs, 'Amount', r => r.Section === 'Cost of sales' && fromStock(r)) },
    costBought:     { label: 'Cost of sales bought for orders', kind: 'money', type: 'flow', calc: rs => sumIf(rs, 'Amount', r => r.Section === 'Cost of sales' && boughtForOrder(r)) },
    unitsFromStock: { label: 'Element units from stock', kind: 'number', type: 'flow', calc: rs => sumIf(rs, 'Quantity', r => r.Section === 'Cost of sales' && fromStock(r)) },
    unitsBought:    { label: 'Element units bought for orders', kind: 'number', type: 'flow', calc: rs => sumIf(rs, 'Quantity', r => r.Section === 'Cost of sales' && boughtForOrder(r)) },
    shareFromStock: { label: 'Share of units from stock', kind: 'pct', type: 'derived', needs: ['unitsFromStock', 'unitsBought'], f: v => (v[0] + v[1] ? v[0] / (v[0] + v[1]) : null) },
    volumeSaving:   { label: 'Volume saving (against the first price break)', kind: 'money', type: 'flow', calc: rs => sumIf(rs, 'Saving', r => r.Saving) },
    stockDays:      { label: 'Days of stock cover', kind: 'number', type: 'derived', needs: ['stockValue', 'costOfSales'],
      f: (v, p) => { const days = T.addMonths(p.to, 1) - p.from; return v[1] < 0 ? v[0] / (-v[1] / days) : null; } },
    stockTurn:      { label: 'Stock turn (times in the period)', kind: 'number', type: 'derived', needs: ['costOfSales', 'stockValue'], f: v => (v[1] > 0 ? -v[0] / v[1] : null) },
    capitalTied:    { label: 'Capital tied up in stock', kind: 'money', type: 'level',
      calc: (rs, p) => stockAt(rs, p.to) + rs.reduce((s, r) => s + (r.Section === 'Stock' && r.Balance === 'Creditors' ? (r.Period <= p.to ? (Number(r.Amount) || 0) + (Number(r.VAT) || 0) : 0) - (r.CashPeriod <= p.to ? Number(r.Cash) || 0 : 0) : 0), 0) },
    slowStock:      { label: 'Slow-moving stock (unused 3 months)', kind: 'money', type: 'level', calc: (rs, p) => slowAt(rs, p.to, 3) },
    // stock-takes and adjustments (09/12/2026): losses negative, gains positive, at cost
    stockAdjust:    { label: 'Stock adjustments', kind: 'money', type: 'flow', calc: rs => sumIf(rs, 'Amount', r => r.Line === 'Stock adjustments') },
    unitsAdjusted:  { label: 'Element units adjusted', kind: 'number', type: 'flow', calc: rs => sumIf(rs, 'Quantity', r => r.Line === 'Stock adjustments') },
    // the Trading account (11/12/2026): a cost of sales line, type or code as a share of revenue (type 'share': ÷ the whole business's revenue)
    cosPctSales:    { label: 'Cost of sales as % of revenue', kind: 'pct', type: 'share', of: ['costOfSales', 'revenue'], sign: -1 },
    shrinkage:      { label: 'Shrinkage (net loss ÷ cost of sales from stock)', kind: 'pct', type: 'derived', needs: ['stockAdjust', 'costFromStock'], f: v => (v[1] < 0 ? v[0] / v[1] : null) }
  };
  T.MEASURE_GROUPS = [
    ['Profit', ['revenue', 'sales', 'returns', 'discounts', 'costOfSales', 'cosPctSales', 'grossProfit', 'grossMargin', 'payroll', 'overheads', 'finance', 'otherIncome', 'netProfit', 'netMargin']],
    ['Volume', ['units', 'avgPrice', 'orders']],
    ['Cash', ['cashIn', 'cashOut', 'netCash', 'closingBank', 'lowestBank', 'fundingNeed']],
    ['Stock', ['stockValue', 'stockBought', 'costFromStock', 'costBought', 'unitsFromStock', 'unitsBought', 'shareFromStock', 'volumeSaving', 'stockDays', 'stockTurn', 'capitalTied', 'slowStock', 'stockAdjust', 'unitsAdjusted', 'shrinkage']]
  ];
  // product cost rows: the Supply column (since 11/12/2026), or the old Account 'From stock' / Line 'Product cost'
  function fromStock(r) { return r.Supply === 'From stock' || (!r.Supply && r.Account === 'From stock'); }
  function boughtForOrder(r) { return r.Supply === 'Bought for order' || (!r.Supply && r.Line === 'Product cost' && r.Account !== 'From stock'); }
  /** Measures that are a value at the end of a period, not an amount over it */
  T.isLevelMeasure = ms => ['balance', 'level'].includes((T.MEASURES[ms] || {}).type);
  /** stock at cost at the end of `to`: rows with Balance Stock up to then */
  function stockAt(rs, to) {
    let s = 0;
    for (const r of rs) if (r.Balance === 'Stock' && r.Period <= to) s += (Number(r.Amount) || 0) + (Number(r.VAT) || 0) - (r.CashPeriod <= to ? Number(r.Cash) || 0 : 0);
    return s;
  }
  /** stock of elements none of which has been used (taken from stock for a sale) in the `months` up to `to` */
  function slowAt(rs, to, months) {
    const since = T.addMonths(T.monthStart(to), -(months - 1));
    const val = new Map(), used = new Set();   // used: taken for a sale, or delivered, in the window
    for (const r of rs) {
      if (r.Balance !== 'Stock' || !r.Element || r.Period > to) continue;
      val.set(r.Element, (val.get(r.Element) || 0) + (Number(r.Amount) || 0));
      if (r.Period >= since && (fromStock(r) || (Number(r.Amount) > 0 && r.Line !== 'Opening stock'))) used.add(r.Element);
    }
    let s = 0;
    for (const [el, v] of val) if (v > 0.005 && !used.has(el)) s += v;
    return s;
  }

  /** Fields a report can filter and break down by (Ledger columns) */
  T.DIMENSIONS = {
    CustomerType: 'Customer type', Customer: 'Customer', Product: 'Product', SKU: 'Product SKU', Supplier: 'Supplier', Status: 'Order status',
    Section: 'P&L section', Line: 'Line / account group', Account: 'Account', Source: 'Source', Scenario: 'Scenario', Version: 'Version', Case: 'Case',
    Term: 'Contract term', Family: 'Product family', Element: 'Element', Adjustment: 'Stock adjustment reason', Supply: 'Supplied from (stock or bought for order)'
  };

  /** Variant options: a Ledger row's Options ("Size=Large; Finish=Gold") become fields "Opt:Size" and "Opt:Finish",
   *  added to T.DIMENSIONS so reports can break down and filter by them across every product */
  T.OPTION_DIM = 'Opt:';
  T.expandOptions = function (rows) {
    for (const r of rows) {
      if (!r.Options) continue;
      for (const part of String(r.Options).split(';')) {
        const i = part.indexOf('='); if (i < 1) continue;
        const name = part.slice(0, i).trim(), value = part.slice(i + 1).trim();
        if (!name) continue;
        const k = T.OPTION_DIM + name;
        if (!T.DIMENSIONS[k]) T.DIMENSIONS[k] = name;
        r[k] = value;
      }
    }
    return rows;
  };

  // ---------- periods ----------
  function periods(win) {
    const months = T.monthsBetween(win.from, win.to);
    if (!months.length) return [];
    if (win.grain === 'total') return [{ key: 'all', label: `${T.monthLabel(months[0])} – ${T.monthLabel(months[months.length - 1])}`, from: months[0], to: months[months.length - 1] }];
    const groups = new Map();
    for (const m of months) {
      const d = T.serialToDate(m), y = d.getUTCFullYear(), mo = d.getUTCMonth();
      const key = win.grain === 'year' ? `${y}` : win.grain === 'quarter' ? `${y} Q${Math.floor(mo / 3) + 1}` : T.monthLabel(m);
      if (!groups.has(key)) groups.set(key, { key, label: key, from: m, to: m });
      groups.get(key).to = m;
    }
    return [...groups.values()];
  }
  T.monthLabel = m => { const d = T.serialToDate(m); return d ? d.toLocaleString('en-GB', { month: 'short', year: 'numeric', timeZone: 'UTC' }) : ''; };

  // ---------- filtering ----------
  function matcher(filters, by) {
    const f = filters || {};
    const cs = f.Case || T.BASE_CASE, sc = f.Scenario, ver = f.Version || '';
    const lists = Object.entries(f).filter(([k, v]) => !['Case', 'Scenario', 'Version'].includes(k) && Array.isArray(v) && v.length).map(([k, v]) => [k, new Set(v)]);
    return {
      // breaking down by case or scenario shows them all, so that filter is set aside
      core: r => (by === 'Case' || (r.Case || T.BASE_CASE) === cs) && (by === 'Scenario' || !sc || r.Scenario === sc) && (!r.Version || r.Version === ver),
      dims: r => lists.every(([k, set]) => set.has(r[k] ?? '(none)')),
      hasDims: lists.length > 0
    };
  }

  /** Bank balance at the end of each month in [from, to], whole business (case/scenario/version only) */
  function bankSeries(ledger, m, from, to, opening) {
    const rows = ledger.filter(m.core);
    const months = T.monthsBetween(from, to);
    const byMonth = new Map();
    let before = 0;
    for (const r of rows) {
      if (r.CashPeriod < months[0]) before += Number(r.Cash) || 0;
      else byMonth.set(r.CashPeriod, (byMonth.get(r.CashPeriod) || 0) + (Number(r.Cash) || 0));
    }
    let bal = opening + before;
    return months.map(mo => { bal += byMonth.get(mo) || 0; return { month: mo, bank: bal }; });
  }

  function evaluate(ledger, def, ctx) {
    const m = matcher(def.filters, def.by);
    const pers = periods(def.window);
    const all = ledger.filter(r => m.core(r) && m.dims(r));
    let core = null;
    const coreRows = () => core || (core = ledger.filter(r => m.core(r)));
    const keys = def.by ? [...new Set(all.map(r => r[def.by] ?? '(none)'))] : [];
    const caseName = (def.filters && def.filters.Case) || T.BASE_CASE;
    const opening = ctx.openingBank && ctx.openingBank[caseName] !== undefined ? ctx.openingBank[caseName] : (ctx.openingBank ? ctx.openingBank[T.BASE_CASE] || 0 : 0);
    // a bank balance across several cases or scenarios added together means nothing, so none then
    const series = pers.length && !['Case', 'Scenario'].includes(def.by) ? bankSeries(ledger, m, pers[0].from, pers[pers.length - 1].to, opening) : [];

    // value of one measure for some rows over one period; balance measures are whole-business only (null on breakdown rows)
    // rowSeries: a breakdown row's own bank series (rows by case or by scenario are each a whole business)
    function calc(rows, measure, p, isRow, rowSeries) {
      const M = T.MEASURES[measure];
      if (M.type === 'ratio') { const a = calc(rows, M.of[0], p, isRow, rowSeries), b = calc(rows, M.of[1], p, isRow, rowSeries); return a === null || !b ? null : a / b; }
      if (M.type === 'derived') { const vs = M.needs.map(x => calc(rows, x, p, isRow, rowSeries)); return vs.some(x => x === null) ? null : M.f(vs, p); }
      // share: the rows' value ÷ the base measure over the whole business (scenario, version, case), e.g. a cost line as % of revenue
      if (M.type === 'share') { const a = calc(rows, M.of[0], p, isRow, rowSeries), b = calc(coreRows(), M.of[1], p, false, null); return a === null || !b ? null : (M.sign || 1) * a / b; }
      if (M.type === 'level') return M.calc(rows, p);
      if (M.type === 'balance') {
        if (isRow && !rowSeries) return null;
        const s = (rowSeries || series).filter(x => x.month >= p.from && x.month <= p.to);
        if (!s.length) return null;
        if (measure === 'closingBank') return s[s.length - 1].bank;
        const low = Math.min(...s.map(x => x.bank));
        return measure === 'lowestBank' ? low : Math.max(0, -low);
      }
      const field = M.type === 'cash' ? 'CashPeriod' : 'Period';
      return M.calc(rows.filter(r => r[field] >= p.from && r[field] <= p.to));
    }
    const whole = pers.length ? { from: pers[0].from, to: pers[pers.length - 1].to } : null;
    // { measure: { per: [value per period], whole: value over the whole window } }
    const block = (rows, isRow, rowSeries) => Object.fromEntries(def.measures.map(ms => [ms, {
      per: pers.map(p => calc(rows, ms, p, isRow, rowSeries)), whole: whole ? calc(rows, ms, whole, isRow, rowSeries) : null }]));
    const wholeBusiness = ['Case', 'Scenario'].includes(def.by);
    const openingFor = k => (def.by === 'Case' && ctx.openingBank && ctx.openingBank[k] !== undefined ? ctx.openingBank[k] : opening);
    const out = { periods: pers, total: block(all, false), rows: [] };
    if (def.by) {
      for (const k of keys) {
        const rs = wholeBusiness && whole && def.measures.some(ms => T.MEASURES[ms].type === 'balance')
          ? bankSeries(ledger, matcher(Object.assign({}, def.filters, { [def.by]: k })), whole.from, whole.to, openingFor(k)) : null;
        const values = block(all.filter(r => (r[def.by] ?? '(none)') === k), true, rs);
        // leave out breakdown rows with nothing to show (e.g. payroll rows have no product)
        if (def.measures.some(ms => values[ms].per.some(x => x) || values[ms].whole)) out.rows.push({ key: k, label: k === '(none)' ? `(no ${T.DIMENSIONS[def.by].toLowerCase()})` : String(k), values });
      }
      const first = def.measures.find(ms => T.MEASURES[ms].type === 'flow' || T.MEASURES[ms].type === 'cash') || def.measures[0];
      out.rows.sort((a, b) => Math.abs(b.values[first].whole || 0) - Math.abs(a.values[first].whole || 0));
    }
    out.bank = series;
    return out;
  }

  /** What runReport needs besides the ledger, from T.loadReportData's values: opening bank per case, FX rates, base currency */
  T.reportCtx = values => ({ openingBank: values.openingBank, fx: values.fx, baseCurrency: values.ReportingCurrency || 'GBP' });
  /** Runs fn with money shown in `cur` (T.formatMoney / T.formatMeasure without a currency), then puts it back */
  T.withCurrency = function (cur, fn) {
    const prev = T.displayCurrency;
    T.displayCurrency = cur || prev;
    try { return fn(); } finally { T.displayCurrency = prev; }
  };

  /** Runs a report definition. Returns { def, periods, rows, total, bank, compare?, currency } */
  T.runReport = function (ledger, def, ctx = {}) {
    // every amount is converted into the report's currency here, and only here (opening bank is in the base currency)
    const cur = def.currency || ctx.baseCurrency || 'GBP';
    if (ctx.fx) {
      const f = T.fxFactor(ctx.fx, ctx.baseCurrency, cur, ctx.baseCurrency);
      ledger = T.convertLedger(ledger, ctx.fx, cur, ctx.baseCurrency);
      ctx = Object.assign({}, ctx, { openingBank: Object.fromEntries(Object.entries(ctx.openingBank || {}).map(([k, x]) => [k, x * f])) });
    }
    const res = evaluate(ledger, def, ctx);
    res.def = def;
    res.currency = cur;
    if (def.compare && def.compare.field && def.compare.value !== undefined && def.compare.value !== null) {
      const cdef = JSON.parse(JSON.stringify(def));
      // also: other filters the comparison changes (e.g. Budget's own version when comparing with Budget)
      cdef.filters = Object.assign({}, cdef.filters, { [def.compare.field]: def.compare.value }, def.compare.also || {});
      const c = evaluate(ledger, cdef, ctx);
      res.compare = { field: def.compare.field, label: def.compare.value || '(no version)', total: c.total, rows: new Map(c.rows.map(r => [r.key, r.values])) };
    }
    return res;
  };

  // ---------- formatting and text ----------
  T.formatMeasure = function (measure, v, compact) {
    if (v === null || v === undefined || isNaN(v)) return '—';
    const M = T.MEASURES[measure];
    const sym = T.curSymbol();   // the report's currency while it's drawn (T.displayCurrency)
    if (Math.abs(v) < 0.005) return compact ? (M.kind === 'money' ? sym + '0' : '0') : '–';
    if (M.kind === 'pct') return T.formatPct(v, 1);
    if (M.kind === 'number') return Math.abs(v) < 100 && !Number.isInteger(v) ? v.toLocaleString('en-GB', { maximumFractionDigits: 1 }) : Math.round(v).toLocaleString('en-GB');
    if (compact && Math.abs(v) >= 1e6) return (v < 0 ? '-' : '') + sym + (Math.abs(v) / 1e6).toLocaleString('en-GB', { maximumFractionDigits: 2 }) + 'm';
    if (compact && Math.abs(v) >= 1e4) return (v < 0 ? '-' : '') + sym + (Math.abs(v) / 1e3).toLocaleString('en-GB', { maximumFractionDigits: 0 }) + 'k';
    return T.formatMoney(v, Math.abs(v) < 100 ? 2 : 0);
  };
  /** "8.2% above Budget (£1.1m)" */
  T.versusText = function (measure, a, b, label) {
    if (a === null || b === null || a === undefined || b === undefined) return '';
    const M = T.MEASURES[measure];
    if (M.kind === 'pct') { const d = (a - b) * 100; return Math.abs(d) < 0.05 ? `the same as ${label}` : `${Math.abs(d).toFixed(1)} points ${d > 0 ? 'above' : 'below'} ${label} (${T.formatPct(b)})`; }
    if (!b) return a ? `against nil in ${label}` : '';
    const pct = (a - b) / Math.abs(b) * 100;
    if (Math.abs(pct) < 0.5) return `in line with ${label}`;
    return `${Math.abs(pct).toFixed(Math.abs(pct) < 10 ? 1 : 0)}% ${pct > 0 ? 'above' : 'below'} ${label} (${T.formatMeasure(measure, b, true)})`;
  };

  /** Plain-English summary sentences for a report result */
  T.reportText = function (res) {
    const def = res.def, out = [];
    if (!res.periods.length) return ['There are no months in the chosen window.'];
    const span = `${T.monthLabel(res.periods[0].from)} to ${T.monthLabel(res.periods[res.periods.length - 1].to)}`;
    const f = def.filters || {};
    const who = [f.Scenario || 'All scenarios', f.Version ? `version ${f.Version}` : null, (f.Case && f.Case !== T.BASE_CASE) ? `case "${f.Case}"` : null].filter(Boolean).join(', ');
    const dims = Object.entries(f).filter(([k, v]) => Array.isArray(v) && v.length).map(([k, v]) => `${T.DIMENSIONS[k].toLowerCase()} ${v.join(', ')}`);
    out.push(`${who}, ${span}${dims.length ? ', for ' + dims.join('; ') : ''}${res.compare ? `, compared with ${res.compare.label}` : ''}${res.currency ? `, in ${res.currency}` : ''}.`);
    for (const ms of def.measures) {
      const M = T.MEASURES[ms], v = res.total[ms].whole;
      let note = '';
      if (ms === 'lowestBank' && res.bank.length) { const low = res.bank.reduce((a, b) => (b.bank < a.bank ? b : a)); note = ` (end of ${T.monthLabel(low.month)})`; }
      const cmp = res.compare ? T.versusText(ms, v, res.compare.total[ms].whole, res.compare.label) : '';
      out.push(`${M.label}: ${T.formatMeasure(ms, v, true)}${note}${cmp ? ', ' + cmp : ''}.`);
    }
    const flowMs = def.measures.find(x => ['flow', 'cash'].includes(T.MEASURES[x].type));
    if (def.by && res.rows.length && flowMs) {
      const tot = res.total[flowMs].whole;
      const top = res.rows.filter(r => r.key !== '(none)' && Math.abs(r.values[flowMs].whole || 0) >= 0.005).slice(0, 3).map(r => `${r.label} ${T.formatMeasure(flowMs, r.values[flowMs].whole, true)}${tot ? ` (${Math.round(r.values[flowMs].whole / tot * 100)}%)` : ''}`);
      out.push(`By ${T.DIMENSIONS[def.by].toLowerCase()}, the largest ${T.MEASURES[flowMs].label.toLowerCase()}: ${top.join(', ')}${res.rows.length > 3 ? ` (of ${res.rows.length})` : ''}.`);
    }
    if (res.periods.length > 1 && flowMs) {
      const vals = res.total[flowMs].per;
      let hi = 0, lo = 0; vals.forEach((x, i) => { if ((x || 0) > (vals[hi] || 0)) hi = i; if ((x || 0) < (vals[lo] || 0)) lo = i; });
      if (hi !== lo) out.push(`${T.MEASURES[flowMs].label} is highest in ${res.periods[hi].label} (${T.formatMeasure(flowMs, vals[hi], true)}) and lowest in ${res.periods[lo].label} (${T.formatMeasure(flowMs, vals[lo], true)}).`);
    }
    return out;
  };
})(window.T);
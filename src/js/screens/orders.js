/* Antic add-in: Orders screen (follows docs/order-entry-redesign.md).
 * Writes the input columns of the Orders table; the workbook calculates the rest. The summary and
 * dates shown while editing mirror those formulas, so what you see is what the model will use.
 * Scenario comes from Status (RevStatus[RepType]): e.g. Ordered = Forecast, Firm = Actual. */
window.T = window.T || {};
T.screens = T.screens || {};

(function (T) {
  'use strict';
  const { h } = T;
  const TABLES = ['Orders', 'OrderTypes', 'RevStatus', 'TxTypes', 'FeeBasis', 'Fx', 'Entities', 'Products',
    'CommercialTerms', 'TermParameters', 'EntityContracts'];
  const MAX_LIST = 200;
  const SCENARIOS = ['All', 'Budget', 'Forecast', 'Actual'];
  const OWN_COLS = ['Returns Enabled', 'Returns Pct', 'Returns Days', 'Unit Fee', 'Unit Fee Basis'];

  T.screens.orders = {
    async mount(root, store) {
      let data, settings = {};
      let scenario = 'All', version = '', query = '';
      let draft = null, original = null;
      let errors = {};

      // ---------- data ----------
      async function load() {
        data = await store.loadTables(TABLES);
        settings = await store.readValues(['_DebtorDelay', '_CreditorDelay', 'ReportingCurrency']);
        data.base = settings.ReportingCurrency || 'GBP';
        try { data.fx = T.fxRates((await store.loadTables(['AppliedFx'])).AppliedFx.rows); } catch (e) { data.fx = { GBP: 1 }; }
        data.entityById = T.byKey(data.Entities.rows, 'EntityID');
        data.productById = T.byKey(data.Products.rows, 'ProductID');
        data.customers = data.Entities.rows.filter(e => e.Relationship === 'Customer').sort((a, b) => String(a.Name).localeCompare(String(b.Name)));
        data.customerByName = new Map(data.customers.map(e => [String(e.Name).trim().toLowerCase(), e]));
        data.products = data.Products.rows.filter(p => p.Status !== 'Deleted').sort((a, b) => String(a.Name).localeCompare(String(b.Name)));
        data.productByName = T.productFinder(data.Products.rows);   // SKU, name or "SKU · name"
        data.repType = new Map(data.RevStatus.rows.map(r => [r.Status, r.RepType || '']));
        data.versions = [...new Set(data.Orders.rows.map(o => o.Version).filter(v => v !== null && v !== ''))].map(String).sort();
        data.termById = T.byKey(data.CommercialTerms.rows, 'TermID');
        data.paramsByTerm = new Map();
        for (const p of data.TermParameters.rows) {
          if (!data.paramsByTerm.has(p.TermID)) data.paramsByTerm.set(p.TermID, []);
          data.paramsByTerm.get(p.TermID).push(p);
        }
        data.termsByEntity = new Map();
        for (const l of data.EntityContracts.rows) {
          if (!data.termsByEntity.has(l.EntityID)) data.termsByEntity.set(l.EntityID, []);
          const t = data.termById.get(l.TermID);
          if (t) data.termsByEntity.get(l.EntityID).push(t);
        }
        // live contract terms: the order uses the terms in force on its order date
        let extra = {};
        for (const n of ['DefaultTerms', 'TermTypes']) { try { Object.assign(extra, await store.loadTables([n])); } catch (e) { /* older workbook */ } }
        data.terms = T.termResolver(Object.assign({}, data, extra));
      }
      const termTypeName = t => t.TermType || '';
      /** a 0% discount on an order whose customer has a Discount term (0 was the old default, so the term should apply) */
      const zeroDiscount = o => o.Discount !== null && o.Discount !== undefined && o.Discount !== '' && Number(o.Discount) === 0 && !bool(o['SP Override']) &&
        !!data.terms.discount(o['Customer ID'], T.num(o['Order Date']) || T.dateToSerial(new Date()));
      const isPlan = d => ['Budget', 'Forecast'].includes(data.repType.get(d.Status));
      /** the terms that apply to the draft (null when there's no customer) */
      function liveTerms(d) {
        if (!d.CustomerID) return null;
        const od = T.isoToSerial(d.orderDate) || T.dateToSerial(new Date());
        const t = data.terms;
        const p = data.productById.get(d.ProductID);
        return { pay: t.payment(d.CustomerID, od), returns: t.returns(d.CustomerID, od), fees: t.fees(d.CustomerID, od, p ? [p.ProductID, p.SKU, p.Name] : null),
          discount: t.discount(d.CustomerID, od), settlement: t.settlement(d.CustomerID, od), rebate: t.rebate(d.CustomerID, od),
          deposit: t.deposit(d.CustomerID, od), factoring: t.factoring(d.CustomerID, od),
          marketing: t.marketing(d.CustomerID, od), late: t.late(d.CustomerID, od) };
      }
      const discountText = r => (r ? `${T.formatPct(r.pct, 2)} off (${fromText(r)})` : 'none');
      const settlementText = s => `${T.formatPct(s.pct, 2)} off if paid within ${s.days} days${s.takeUp < 1 ? `, taken on ${T.formatPct(s.takeUp, 0)} of invoices` : ''}`;
      const rebateText = r => `${T.formatPct(r.pct, 2)} rebate, paid ${r.months === 1 ? 'monthly' : r.months === 3 ? 'quarterly' : 'yearly'}${r.threshold ? ` once sales pass ${T.formatMoney(r.threshold, 0)} in the period` : ''}`;
      const fromText = t => `${t.term.Name}${t.source !== 'contract' ? ', ' + T.termSourceText(t.source) : ''}`;
      const returnsText = r => (r ? `${T.formatPct(r.pct, 1)} within ${r.days} days (${fromText(r)})` : 'none');
      const oneFee = (f, cur) => (f.pct ? `${T.formatPct(f.pct, 2)} of the order value` : `${T.formatMoney(f.perUnit, 2, cur)} per ${f.unitName ? f.unitName.toLowerCase() : 'unit'}`) + ` (${fromText(f)})`;
      const feeText = (fs, cur) => (!fs || !fs.length ? 'none' : fs.length === 1 ? oneFee(fs[0], cur) : `${fs.length} fees: ${fs.map(f => oneFee(f, cur)).join('; ')}`);

      // ---------- currencies: the order is kept in its own currency; a product priced in another is converted ----------
      const prodCur = d => ((data.productById.get(d.ProductID) || {}).Currency) || data.base;
      const orderCur = d => d.Currency || prodCur(d);
      const crossCurrency = d => !!d.ProductID && prodCur(d) !== orderCur(d);
      /** an order in another currency than its product's stores the converted list price (changeable); otherwise none */
      function fillListPrice() {
        const p = data.productById.get(draft.ProductID);
        draft.listPrice = crossCurrency(draft) && p && T.num(p.SSP) !== null ? (T.num(p.SSP) * T.fxFactor(data.fx, prodCur(draft), orderCur(draft), data.base)).toFixed(2) : '';
      }

      // ---------- calculations (mirror the Orders formula columns) ----------
      function calc(d) {
        const p = data.productById.get(d.ProductID) || {};
        const c = data.entityById.get(d.CustomerID) || {};
        const sign = d.Type === 'Return' ? -1 : 1;
        const qty = T.num(d.Quantity) || 0;
        const f = T.fxFactor(data.fx, prodCur(d), orderCur(d), data.base);
        const own = T.num(d.listPrice);
        const rate = T.num(p.BaseCost) === null ? null : T.num(p.BaseCost) * f;
        const ssp = own ? own : (T.num(p.SSP) === null ? null : T.num(p.SSP) * f);
        // returns, unit fee and discount: the order's own, or the customer's terms (Budget and Forecast only)
        const lt = liveTerms(d), plan = isPlan(d);
        const disc = d.discountMode === 'own' ? (T.num(d.discount) || 0) / 100 : (plan && lt && lt.discount ? lt.discount.pct : 0);
        const spDisc = d.SPOverride ? T.num(d.ORSellPrice) : (ssp === null ? null : ssp * (1 - disc));
        const value = spDisc === null ? null : qty * spDisc * sign;
        const rt = d.returnsMode === 'own' ? { pct: (T.num(d.returnsPct) || 0) / 100, days: T.num(d.returnsDays) || 0 }
          : d.returnsMode === 'terms' && plan && lt && lt.returns ? lt.returns : null;
        const returns = value !== null && rt && d.Type === 'Sale' ? value * rt.pct : 0;
        const cost = rate === null ? null : qty * rate * sign;
        let unitFees = 0;
        if (d.feeMode === 'own') {
          const fee = d.unitFeeBasis === '%' ? (T.num(d.unitFee) || 0) / 100 : T.num(d.unitFee) || 0;
          unitFees = d.unitFeeBasis === '%' ? (value === null ? null : value * fee) : qty * fee * sign;
        } else if (plan && lt && lt.fees.length) {
          // every fee that applies, added together (a % is of the order value after any discount)
          unitFees = lt.fees.some(f => f.pct) && value === null ? null : lt.fees.reduce((s, f) => s + (f.pct ? value * f.pct : qty * f.perUnit * sign), 0);
        }
        const lic = d.licenceBasis === '£/unit' ? T.num(d.licence) || 0 : (T.num(d.licence) || 0) / 100;
        let licence = d.licenceBasis === '£/unit' ? qty * lic * sign : (value === null ? null : (value - returns) * lic);
        // no licence of its own: the licensors' royalty terms on this product (plans only)
        const roys = !lic && plan && d.ProductID ? data.terms.royalties([p.ProductID, p.SKU, p.Name], T.isoToSerial(d.orderDate) || T.dateToSerial(new Date())) : [];
        if (roys.length && value !== null) licence = roys.reduce((s, r) => s + (r.pct ? (value - returns) * r.pct : qty * r.perUnit * sign), 0);
        // rebate (if earned in the period) comes off net revenue; a settlement discount is a finance cost, below gross profit
        const rebate = plan && lt && lt.rebate && value !== null ? (value - returns) * lt.rebate.pct : 0;
        const settleDisc = plan && lt && lt.settlement && value !== null && value > 0 ? value * lt.settlement.takeUp * lt.settlement.pct : 0;
        const parts = [value, cost, unitFees, licence];
        const net = value === null ? null : value - returns - rebate;
        const gp = parts.some(x => x === null) ? null : net - cost - unitFees - licence;

        const orderDate = T.isoToSerial(d.orderDate);
        const delivery = d.DelOverride ? T.isoToSerial(d.orDelDate) : (orderDate === null ? null : orderDate + (T.num(p.LeadTime) || 0));
        const shipment = delivery === null ? null : delivery + (T.num(d.ShipmentOffset) || 0);
        const returnsBy = rt && shipment !== null ? shipment + (rt.days || 0) : null;
        const custPays = shipment === null ? null : (lt && lt.pay ? T.payDate(shipment, lt.pay) : shipment + (T.num(c.PaymentDays) || 0)) + (T.num(settings._DebtorDelay) || 0);
        const suppPays = delivery === null ? null : delivery + (T.num(p.PayTerms) || 0) + (T.num(settings._CreditorDelay) || 0);
        return { rate, ssp, spDisc, value, returns, rebate, settleDisc, net, cost, unitFees, licence, gp, margin: gp !== null && net ? gp / net : null,
          delivery, shipment, returnsBy, custPays, suppPays, sign };
      }

      // ---------- layout ----------
      const scenarioSeg = h('div.segmented', SCENARIOS.map(s => h('button', { 'data-v': s, onclick: () => { scenario = s; renderList(); } }, s)));
      const versionSel = h('select', { 'aria-label': 'Version' });
      const search = h('input.search', { type: 'search', placeholder: 'Search customer, product or ID', 'aria-label': 'Search orders' });
      const count = h('p.count');
      const resetBox = h('div');
      const list = h('ul.list', { role: 'listbox', 'aria-label': 'Orders' });
      const detail = h('div.detail');
      const layout = h('div.master-detail',
        h('div.master',
          h('div.toolbar', search, h('button.primary.small', { onclick: () => select(null) }, '+ New'), T.outputButton(() => printDoc(), { icon: true, title: 'Print, save as PDF or make a PowerPoint of this list' })),
          scenarioSeg, versionSel, count, resetBox, list),
        detail);
      root.replaceChildren(layout);
      search.addEventListener('input', () => { query = search.value.trim().toLowerCase(); renderList(); });
      versionSel.addEventListener('change', () => { version = versionSel.value; renderList(); });

      function renderVersions() {
        T.clear(versionSel).append(h('option', { value: '' }, 'All versions'),
          ...data.versions.map(v => h('option', { value: v, selected: v === version }, v)));
      }

      /** the orders the list shows (scenario, version and search), newest first */
      const listRows = () => data.Orders.rows.filter(o =>
          (scenario === 'All' || data.repType.get(o.Status) === scenario) &&
          (!version || String(o.Version ?? '') === version) &&
          (!query || [o.ID, o.Customer, o['Product Ordered'], o.Description, (data.entityById.get(o['Customer ID']) || {}).Name, (data.productById.get(o['Product ID']) || {}).SKU]
            .some(v => v && String(v).toLowerCase().includes(query))))
          .sort((a, b) => (T.num(b['Order Date']) || 0) - (T.num(a['Order Date']) || 0) || String(b.ID).localeCompare(String(a.ID)));
      /** print: every order the list shows, not just the first MAX_LIST */
      function printDoc() {
        const rows = listRows();
        const prodOf = o => data.productById.get(o['Product ID']) || {};
        const curOf = o => o.Currency || prodOf(o).Currency || data.base;
        const totals = new Map();
        for (const o of rows) { const v = T.num(o['Order Value']); if (v !== null) totals.set(curOf(o), (totals.get(curOf(o)) || 0) + v); }
        return {
          title: 'Orders',
          subtitle: [scenario === 'All' ? 'All scenarios' : scenario, version || 'all versions', query ? `matching "${query}"` : ''].filter(Boolean).join(' · '),
          meta: [`${rows.length} order${rows.length === 1 ? '' : 's'}` + (totals.size ? `, value ${[...totals].map(([c, v]) => T.formatMoney(v, 0, c)).join(' + ')}` : '')],
          blocks: [T.listBlock(rows, [
            ['ID', o => o.ID], ['Date', o => T.formatDate(o['Order Date'])],
            ['Customer', o => (data.entityById.get(o['Customer ID']) || {}).Name || o.Customer || o['Customer ID']],
            ['Product', o => T.productLabel(data.productById.get(o['Product ID'])) || o['Product ID']],
            ['Qty', o => T.num(o.Quantity) ?? ''], ['Status', o => (o.Type === 'Return' ? 'Return · ' : '') + (o.Status || '')], ['Version', o => o.Version || ''],
            ['Value', o => { const v = T.num(o['Order Value']); return v === null ? '' : T.formatMoney(v, 2, curOf(o)); }]])]
        };
      }

      function renderList() {
        for (const b of scenarioSeg.children) b.classList.toggle('on', b.dataset.v === scenario);
        const rows = listRows();
        count.textContent = rows.length > MAX_LIST ? `Showing ${MAX_LIST} of ${rows.length} - refine the search` : `${rows.length} order${rows.length === 1 ? '' : 's'}`;
        // Budget and Forecast orders with their own returns or fee values (copied from the terms before 03/12/2026)
        const own = rows.filter(o => ['Budget', 'Forecast'].includes(data.repType.get(o.Status)) && (OWN_COLS.some(c => !blankCell(o[c])) || zeroDiscount(o)));
        T.clear(resetBox);
        if (own.length) resetBox.append(h('button.small', { onclick: () => resetToTerms(own), title: 'Clears the returns and unit fee typed on these orders, so the customers’ contract terms apply (and follow any change to them)' },
          `Use contract terms for ${own.length} order${own.length === 1 ? '' : 's'}…`));
        T.clear(list);
        for (const o of rows.slice(0, MAX_LIST)) {
          const cust = (data.entityById.get(o['Customer ID']) || {}).Name || o.Customer || o['Customer ID'];
          const prod = T.productLabel(data.productById.get(o['Product ID'])) || o['Product ID'];
          const value = T.num(o['Order Value']);
          const active = draft && draft.ID === o.ID;
          list.append(h('li', { role: 'option', 'aria-selected': active ? 'true' : 'false', class: active ? 'active' : null, onclick: () => select(o.ID) },
            h('span.li-main', h('strong', `${cust}`),
              h('span.muted', `${o.ID} · ${T.formatDate(o['Order Date'])} · ${T.num(o.Quantity) ?? ''} × ${prod}`),
              h('span.muted', [data.repType.get(o.Status) || '', o.Version || '', value === null ? '' : T.formatMoney(value, 2, o.Currency || (data.productById.get(o['Product ID']) || {}).Currency || data.base)].filter(Boolean).join(' · '))),
            h('span.badge.' + (o.Type === 'Return' ? 'warn' : 'type'), o.Type === 'Return' ? 'Return' : o.Status || '')));
        }
        if (!rows.length) list.append(h('li.empty-row', 'No orders match.'));
      }

      // ---------- selection ----------
      const str = v => (v === null || v === undefined ? '' : String(v));
      const pct = v => { const n = T.num(v); return n === null ? '' : String(+(n * 100).toFixed(6)); };
      const bool = v => v === true || v === 'TRUE' || v === 1;
      const blankCell = v => v === null || v === undefined || v === '';

      function fromRow(o) {
        const c = data.entityById.get(o['Customer ID']), p = data.productById.get(o['Product ID']);
        return {
          ID: o.ID, orderDate: T.serialToIso(o['Order Date']), Type: str(o.Type) || 'Sale', Status: str(o.Status), Version: str(o.Version),
          OrderFreq: str(o['Order Freq']), Repeats: str(o.Repeats), Description: str(o.Description),
          CustomerID: str(o['Customer ID']), customerName: c ? c.Name : str(o['Customer ID']),
          ProductID: str(o['Product ID']), productName: p ? T.productLabel(p) : str(o['Product ID']),
          Quantity: str(o.Quantity), Currency: str(o.Currency), listPrice: str(o['List Price']), discount: pct(o.Discount),
          discountMode: blankCell(o.Discount) ? 'terms' : 'own',
          SPOverride: bool(o['SP Override']), ORSellPrice: str(o['OR Sell Price']),
          DelOverride: bool(o['Del Override']), orDelDate: T.serialToIso(o['OR Del Date']), ShipmentOffset: str(o['Shipment Offset']),
          // blank on the order = the customer's terms, live
          returnsMode: blankCell(o['Returns Enabled']) ? 'terms' : bool(o['Returns Enabled']) ? 'own' : 'none',
          returnsPct: pct(o['Returns Pct']), returnsDays: str(o['Returns Days']),
          feeMode: blankCell(o['Unit Fee']) && blankCell(o['Unit Fee Basis']) ? 'terms' : 'own',
          unitFee: o['Unit Fee Basis'] === '%' ? pct(o['Unit Fee']) : str(o['Unit Fee']), unitFeeBasis: str(o['Unit Fee Basis']) || '£/unit',
          licence: o['Licence Basis'] === '£/unit' ? str(o['Licence Fee']) : pct(o['Licence Fee']), licenceBasis: str(o['Licence Basis']) || '%',
          EntryStatus: str(o['Entry Status']) || 'Active', fulfil: str(o.Fulfil)
        };
      }

      function blank() {
        const today = new Date();
        return {
          ID: null, orderDate: today.toISOString().slice(0, 10), Type: 'Sale',
          Status: scenario === 'Budget' ? 'Budget' : scenario === 'Actual' ? 'Firm' : 'Ordered', Version: version,
          OrderFreq: 'Lump-Sum', Repeats: '1', Description: '', CustomerID: '', customerName: '', ProductID: '', productName: '',
          Quantity: '', Currency: data.base, listPrice: '', discount: '', discountMode: 'terms', SPOverride: false, ORSellPrice: '', DelOverride: false, orDelDate: '', ShipmentOffset: '0',
          returnsMode: 'terms', returnsPct: '', returnsDays: '', feeMode: 'terms', unitFee: '', unitFeeBasis: '£/unit', licence: '0', licenceBasis: '%', EntryStatus: 'Active', fulfil: ''
        };
      }

      async function select(id, seed) {
        if (isDirty() && !(await T.confirmDiscard('Discard your unsaved changes to this order?'))) return;
        errors = {};
        draft = seed || (id === null ? blank() : fromRow(data.Orders.rows.find(r => r.ID === id)));
        original = seed ? { ID: null } : JSON.parse(JSON.stringify(draft));
        layout.classList.add('show-detail');
        renderList(); renderDetail();
      }

      async function duplicate() {
        if (isDirty() && !(await T.confirmDiscard('Discard your unsaved changes and copy the saved order?'))) return;
        const copy = fromRow(data.Orders.rows.find(r => r.ID === draft.ID));
        copy.ID = null;
        draft = null; original = null;
        select(null, copy);
        T.toast('Copy ready - change the status, version or values, then Add', 'info');
      }

      function isDirty() { return !!draft && JSON.stringify(draft) !== JSON.stringify(original); }

      /** Customer chosen: the currency defaults from their terms. Returns, fees and payment stay live (shown, not copied). */
      function applyCustomer(cust) {
        draft.CustomerID = cust ? cust.EntityID : '';
        if (!cust) return;
        const od = T.isoToSerial(draft.orderDate) || T.dateToSerial(new Date());
        draft.Currency = data.terms.currency(cust.EntityID, od) || cust.Currency || draft.Currency || data.base;
        fillListPrice();
      }

      /** what the customer's terms mean for this order */
      function termsNote(d) {
        const lt = liveTerms(d);
        if (!lt) return '';
        const parts = [];
        if (lt.pay) parts.push(`Pays ${lt.pay.days} days after ${lt.pay.eom ? 'the end of the invoice month' : 'invoice'} (${fromText(lt.pay)})`);
        else parts.push('No payment term');
        if (lt.deposit && lt.deposit.pct) {
          const dd = lt.deposit.days;
          parts.push(`Deposit ${T.formatPct(lt.deposit.pct, 0)} ${dd === 0 ? 'on the order date' : dd > 0 ? `${dd} days after the order` : `${-dd} days before the order`}`);
        }
        if (lt.factoring) parts.push(lt.factoring.advance || lt.factoring.fee ? `Factored: ${T.formatPct(lt.factoring.advance, 0)} advanced, ${T.formatPct(lt.factoring.fee, 1)} fee` : 'Not factored');
        if (lt.settlement) parts.push(`Settlement discount: ${settlementText(lt.settlement)}`);
        if (lt.marketing && lt.marketing.pct) parts.push(`Marketing contribution ${T.formatPct(lt.marketing.pct, 1)} of net sales`);
        if (lt.late && lt.late.days) parts.push(`Usually pays ${lt.late.days} days late${lt.late.rate ? `, interest ${T.formatPct(lt.late.rate, 1)} a year` : ''}`);
        if (lt.rebate) parts.push(rebateText(lt.rebate));
        for (const t of data.termsByEntity.get(d.CustomerID) || []) {
          if (T.TERM_KINDS[termTypeName(t)] && T.TERM_KINDS[termTypeName(t)].used) continue;
          parts.push(t.Name);
        }
        return parts.join(' · ');
      }

      // ---------- builders ----------
      function input(key, errKey, attrs = {}) {
        return h('input', Object.assign({ value: draft[key], 'data-k': errKey || key, oninput: ev => { draft[key] = ev.target.value; changed(); } }, attrs));
      }
      function choose(key, options, attrs = {}) {
        return h('select', Object.assign({ 'data-k': key, onchange: ev => { draft[key] = ev.target.value; changed(); } }, attrs),
          options.map(o => (Array.isArray(o) ? h('option', { value: o[0], selected: draft[key] === o[0] }, o[1]) : h('option', { value: o, selected: draft[key] === o }, o))));
      }
      function check(key, label, after) {
        return h('label.check', h('input', { type: 'checkbox', checked: !!draft[key], onchange: ev => { draft[key] = ev.target.checked; if (after) after(); validate(); renderDetail(); } }), ' ' + label);
      }
      function field(label, control, opts = {}) {
        const id = opts.id || ('o_' + (control.dataset ? control.dataset.k : ''));
        if (control.tagName) control.id = id;
        return h('div.field' + (opts.span ? '.span2' : ''),
          h('label', { for: id }, label),
          opts.affix ? h('div.input-wrap' + (opts.prefix ? '.prefix' : ''), opts.prefix ? h('span.affix', opts.affix) : null, control, opts.prefix ? null : h('span.affix', opts.affix)) : control,
          opts.hint ? h('span.hint', opts.hint) : null,
          h('span.field-error', { 'data-e': opts.err || (control.dataset ? control.dataset.k : '') }));
      }
      const ro = (label, id) => h('div.field.ro', h('span.ro-label', label), h('strong', { id }, '—'));

      // ---------- detail ----------
      function renderDetail() {
        T.clear(detail);
        if (!draft) { detail.append(h('p.empty', 'Choose an order, or add a new one.')); return; }
        const isNew = !draft.ID;
        const rep = data.repType.get(draft.Status) || '';

        const custIn = h('input', { value: draft.customerName, list: 'o_customers', 'data-k': 'CustomerID', placeholder: 'Type to search', autocomplete: 'off',
          oninput: ev => { draft.customerName = ev.target.value; const c = data.customerByName.get(ev.target.value.trim().toLowerCase()); if (c && c.EntityID !== draft.CustomerID) { applyCustomer(c); validate(); renderDetail(); } else { if (!c) draft.CustomerID = ''; changed(); } } });
        const prodIn = h('input', { value: draft.productName, list: 'o_products', 'data-k': 'ProductID', placeholder: 'Type an SKU or name', autocomplete: 'off',
          oninput: ev => { draft.productName = ev.target.value; const p = data.productByName.get(ev.target.value.trim().toLowerCase()); const was = draft.ProductID; draft.ProductID = p ? p.ProductID : ''; if (draft.ProductID && draft.ProductID !== was) { fillListPrice(); validate(); renderDetail(); } else changed(); } });

        const typeSeg = h('div.segmented.type-seg', data.TxTypes.rows.map(r => r['Tx Type']).map(t =>
          h('button', { type: 'button', class: draft.Type === t ? 'on' : null, onclick: () => { draft.Type = t; validate(); renderDetail(); } }, t)));

        const inputs = h('div.order-inputs',
          // 1. Order
          h('section.card',
            h('h3', 'Order'),
            h('div.grid2',
              h('div.field', h('span.label', 'Type'), typeSeg),
              field('Status *', choose('Status', [['', 'Choose…'], ...data.RevStatus.rows.map(r => [r.Status, r.RepType ? `${r.Status} (${r.RepType})` : r.Status])]), { hint: rep ? `Scenario: ${rep}` : null }),
              field('Version', input('Version', null, { list: 'o_versions', placeholder: 'e.g. FC Q3-26', maxlength: 40 })),
              field('Order date *', input('orderDate', null, { type: 'date' })),
              field('Frequency', choose('OrderFreq', data.OrderTypes.rows.map(r => r.OrderType))),
              field('Repeats', input('Repeats', null, { inputmode: 'numeric' }), { hint: draft.OrderFreq === 'Lump-Sum' ? 'Times the order is placed' : `Number of ${draft.OrderFreq.toLowerCase()} orders` }),
              field('Description', input('Description', null, { maxlength: 200, placeholder: 'Optional' }), { span: true }))),
          // 2. Customer and product
          h('section.card',
            h('h3', 'Customer and product'),
            h('div.grid2',
              field('Customer *', custIn, { span: true, hint: termsNote(draft) || null }),
              field('Product *', prodIn, { span: true }),
              field('Quantity *', input('Quantity', null, { inputmode: 'decimal' }), { affix: 'units' }),
              field('Currency', h('select', { 'data-k': 'Currency', onchange: ev => { draft.Currency = ev.target.value; fillListPrice(); validate(); renderDetail(); } },
                [...new Set([orderCur(draft), data.base, ...data.Fx.rows.map(r => r.Currency).filter(Boolean)])].map(c => h('option', { value: c, selected: orderCur(draft) === c }, c))),
                { hint: 'From the customer’s terms; the order is kept in this currency' }),
              field('Supply', choose('fulfil', [['', 'From stock first, then as the stock rule says'], ['Stock', 'From stock, replenishing if short'], ['Order', 'Bought for this order']], { onchange: ev => { draft.fulfil = ev.target.value; validate(); renderDetail(); } }),
                { span: true, hint: draft.Type === 'Return' ? 'A return doesn’t go back into stock' : draft.fulfil === 'Order'
                  ? 'The elements are bought for this order, at the price break its quantity reaches, and paid on the suppliers’ terms'
                  : draft.fulfil === 'Stock' ? 'Build model takes each element from stock delivered by the shipment date (oldest first, at the cost paid). If that’s not enough, a stock purchase is planned to arrive in time (Budget and Forecast only; an Actual order isn’t replenished). Nothing is added to Stock purchases when you save: the planned purchase shows on Stock → Planned and in the model after Build model, and you can Firm it up there. Charges that aren’t stocked (a licence, a fee) are always bought for the order.'
                    : 'Build model takes each element from stock delivered by the shipment date (oldest first, at the cost paid). What stock can’t cover is bought for this order, or replenished if the element’s stock rule says so. Charges that aren’t stocked (a licence, a fee) are always bought for the order.' }))),
          // 3. Pricing
          h('section.card',
            h('h3', 'Pricing'),
            h('div.grid2',
              ro('Cost per unit', 'o_rate'),
              crossCurrency(draft)
                ? field('List price', input('listPrice', null, { inputmode: 'decimal' }), { affix: orderCur(draft), hint: `The product is priced in ${prodCur(draft)}: converted at today’s rate and kept with the order. You can change it.` })
                : ro('List price', 'o_ssp'),
              discountChoice(),
              h('div.field',
                check('SPOverride', 'Override sell price', () => { if (draft.SPOverride && !draft.ORSellPrice) { const c = calc(Object.assign({}, draft, { SPOverride: false })); draft.ORSellPrice = c.spDisc === null ? '' : c.spDisc.toFixed(2); } }),
                draft.SPOverride ? h('div.input-wrap.prefix', h('span.affix', T.curSymbol(orderCur(draft)).trim()), input('ORSellPrice', null, { inputmode: 'decimal', 'aria-label': 'Sell price', id: 'o_ORSellPrice' }))
                  : h('strong.ro-value', { id: 'o_spdisc' }, '—'),
                h('span.field-error', { 'data-e': 'ORSellPrice' })),
              feeChoice(),
              feeField('Licence fee', 'licence', 'licenceBasis', 'Per unit, or % of net revenue. Leave at 0 to use the licensors’ royalty terms (Budget and Forecast)'),
              returnsChoice(),
              draft.returnsMode === 'own' ? field('Returns', input('returnsPct', null, { inputmode: 'decimal' }), { affix: '%', hint: 'Share of the order expected back' }) : null,
              draft.returnsMode === 'own' ? field('Return window', input('returnsDays', null, { inputmode: 'numeric' }), { affix: 'days', hint: 'After shipment' }) : null)),
          // 4. Dates
          h('section.card',
            h('h3', 'Dates'),
            h('div.grid2',
              h('div.field',
                check('DelOverride', 'Set the delivery date', () => { if (draft.DelOverride && !draft.orDelDate) { const c = calc(Object.assign({}, draft, { DelOverride: false })); draft.orDelDate = c.delivery === null ? '' : T.serialToIso(c.delivery); } }),
                draft.DelOverride ? input('orDelDate', null, { type: 'date', 'aria-label': 'Delivery date', id: 'o_orDelDate' }) : h('span.hint', 'Otherwise order date + product lead time'),
                h('span.field-error', { 'data-e': 'orDelDate' })),
              field('Ship after delivery', input('ShipmentOffset', null, { inputmode: 'numeric' }), { affix: 'days' })),
            h('div.date-strip',
              ro('Delivery', 'o_d_delivery'), ro('Shipment', 'o_d_ship'), ro('Supplier paid', 'o_d_supp'),
              ro('Customer pays', 'o_d_cust'), ro('Returns by', 'o_d_returns')))
        );

        const summary = h('aside.order-summary',
          h('section.card.summary',
            h('h3', 'Order summary'),
            h('dl.pl',
              h('dt', 'Revenue'), h('dd#o_s_value'),
              h('dt', 'Returns'), h('dd#o_s_returns'),
              h('dt', 'Rebate'), h('dd#o_s_rebate'),
              h('dt.sub', 'Net revenue'), h('dd.sub#o_s_net'),
              h('dt', 'Product cost'), h('dd#o_s_cost'),
              h('dt', 'Unit fees'), h('dd#o_s_fees'),
              h('dt', 'Licence and royalties'), h('dd#o_s_lic'),
              h('dt.sub', 'Total cost'), h('dd.sub#o_s_total'),
              h('dt.kpi.top', 'Gross profit'), h('dd.kpi.top#o_s_gp'),
              h('dt.kpi', 'Margin'), h('dd.kpi#o_s_margin')),
            h('p.hint#o_s_note')));

        detail.append(...[
          h('div.detail-head',
            h('button.link.only-narrow', { onclick: async () => { if (!isDirty() || await T.confirmDiscard()) { draft = null; original = null; layout.classList.remove('show-detail'); renderList(); renderDetail(); } } }, '‹ List'),
            h('h2', isNew ? 'New order' : draft.ID),
            h('span.badge.' + (draft.Type === 'Return' ? 'warn' : 'type'), draft.Type),
            draft.Status ? h('span.badge.customer', rep ? `${draft.Status} · ${rep}` : draft.Status) : null,
            draft.Version ? h('span.badge.type', draft.Version) : null),
          h('div.order-layout', inputs, summary),
          h('datalist#o_customers', data.customers.map(c => h('option', { value: c.Name }))),
          h('datalist#o_products', data.products.map(p => h('option', { value: T.productLabel(p) }))),
          h('datalist#o_versions', data.versions.map(v => h('option', { value: v }))),
          h('div.action-bar',
            h('span.status#o_status_msg'),
            h('span.spacer'),
            isNew ? null : h('button.danger', { onclick: remove }, 'Delete'),
            isNew ? null : h('button', { onclick: duplicate, title: 'Start a new order from this one, e.g. for another version' }, 'Duplicate'),
            h('button#o_undo', { onclick: () => { const id = draft.ID; draft = null; original = null; select(id); } }, isNew ? 'Clear' : 'Undo changes'),
            h('button.primary#o_save', { onclick: save }, isNew ? 'Save order' : 'Save'))
        ].filter(Boolean));
        refresh(); updateSummary();
      }

      function feeField(label, key, basisKey, hint) {
        const basis = h('select', { 'aria-label': label + ' basis', onchange: ev => { draft[basisKey] = ev.target.value; validate(); renderDetail(); } },
          data.FeeBasis.rows.map(r => h('option', { value: r.Basis, selected: draft[basisKey] === r.Basis }, r.Basis === '%' ? '%' : `per unit (${orderCur(draft)})`)));
        const val = input(key, null, { inputmode: 'decimal' });
        val.id = 'o_' + key;
        return h('div.field', h('label', { for: val.id }, label), h('div.fee-wrap', val, basis), h('span.hint', hint), h('span.field-error', { 'data-e': key }));
      }

      /** Returns: the customer's terms (live), this order's own, or none */
      function returnsChoice() {
        const sel = h('select', { id: 'o_returnsMode', onchange: ev => { draft.returnsMode = ev.target.value;
          if (draft.returnsMode === 'own' && !draft.returnsPct) { const lt = liveTerms(draft); if (lt && lt.returns) { draft.returnsPct = pct(lt.returns.pct); draft.returnsDays = str(lt.returns.days); } }
          validate(); renderDetail(); } },
          [['terms', 'From the customer’s terms'], ['own', 'Set for this order'], ['none', 'No returns']].map(([v, l]) => h('option', { value: v, selected: draft.returnsMode === v }, l)));
        return h('div.field.span2', h('label', { for: 'o_returnsMode' }, 'Returns of unsold stock'), sel, h('span.hint#o_returns_hint'));
      }
      /** Discount: the customer's terms (live) or this order's own */
      function discountChoice() {
        const sel = h('select', { id: 'o_discountMode', 'aria-label': 'Discount from', disabled: draft.SPOverride, onchange: ev => { draft.discountMode = ev.target.value;
          if (draft.discountMode === 'own' && draft.discount === '') { const lt = liveTerms(draft); draft.discount = lt && lt.discount ? pct(lt.discount.pct) : '0'; }
          validate(); renderDetail(); } },
          [['terms', 'From the customer’s terms'], ['own', 'Set for this order']].map(([v, l]) => h('option', { value: v, selected: draft.discountMode === v }, l)));
        if (draft.discountMode !== 'own') return h('div.field', h('label', { for: 'o_discountMode' }, 'Discount'), sel, h('span.hint#o_discount_hint'));
        const val = input('discount', null, { inputmode: 'decimal', disabled: draft.SPOverride, 'aria-label': 'Discount %' });
        val.id = 'o_discount';
        return h('div.field', h('label', { for: 'o_discountMode' }, 'Discount'), sel, h('div.input-wrap', val, h('span.affix', '%')), h('span.field-error', { 'data-e': 'discount' }));
      }
      /** Unit fee: the customer's terms (live) or this order's own */
      function feeChoice() {
        const sel = h('select', { id: 'o_feeMode', 'aria-label': 'Unit fee from', onchange: ev => { draft.feeMode = ev.target.value;
          if (draft.feeMode === 'own' && draft.unitFee === '') {
            // start from what the terms charge: the fees added up (all %, or all per unit), else their total per unit
            const lt = liveTerms(draft), fs = (lt && lt.fees) || [];
            if (!fs.length) { draft.unitFeeBasis = '£/unit'; draft.unitFee = '0'; }
            else if (fs.every(f => f.pct)) { draft.unitFeeBasis = '%'; draft.unitFee = pct(fs.reduce((s, f) => s + f.pct, 0)); }
            else if (fs.every(f => !f.pct)) { draft.unitFeeBasis = '£/unit'; draft.unitFee = str(+fs.reduce((s, f) => s + f.perUnit, 0).toFixed(4)); }
            else { const c = calc(Object.assign({}, draft, { feeMode: 'terms' })), q = T.num(draft.Quantity) || 0;
              draft.unitFeeBasis = '£/unit'; draft.unitFee = q && c.unitFees !== null ? str(+(Math.abs(c.unitFees) / q).toFixed(4)) : '0'; }
          }
          validate(); renderDetail(); } },
          [['terms', 'From the customer’s terms'], ['own', 'Set for this order']].map(([v, l]) => h('option', { value: v, selected: draft.feeMode === v }, l)));
        if (draft.feeMode !== 'own') return h('div.field', h('label', { for: 'o_feeMode' }, 'Unit fee'), sel, h('span.hint#o_fee_hint'));
        const f = feeField('Unit fee', 'unitFee', 'unitFeeBasis', 'Per unit, or % of order value');
        f.insertBefore(sel, f.children[1]);
        return f;
      }

      function updateSummary() {
        if (!draft) return;
        const c = calc(draft);
        const set = (id, text) => { const el = detail.querySelector('#' + id); if (el) el.textContent = text; };
        const lt = liveTerms(draft), plan = isPlan(draft);
        const live = what => (!draft.CustomerID ? 'Choose a customer to see their terms' : !plan ? `Actual orders use only what’s on the order: their ${what} terms aren’t applied` : null);
        set('o_returns_hint', draft.returnsMode !== 'terms' ? (draft.returnsMode === 'none' ? 'No returns on this order, whatever the terms say' : 'This order’s own returns, whatever the terms say')
          : live('returns') || `Currently ${returnsText(lt.returns)}. Changes to the terms update this order.`);
        set('o_fee_hint', live('fee') || `Currently ${feeText(lt.fees, orderCur(draft))}. Changes to the terms update this order.`);
        set('o_discount_hint', draft.SPOverride ? 'The sell price is overridden, so no discount applies' : live('discount') || `Currently ${discountText(lt.discount)}. Changes to the terms update this order.`);
        const cur = orderCur(draft);
        const money = v => (v === null || v === undefined ? '—' : T.formatMoney(v, 2, cur));
        set('o_rate', c.rate === null ? '—' : T.formatMoney(c.rate, 4, cur));
        set('o_ssp', money(c.ssp));
        set('o_spdisc', c.spDisc === null ? '—' : T.formatMoney(c.spDisc, 2, cur) + ' after discount');
        set('o_s_value', money(c.value));
        set('o_s_returns', c.returns ? money(-c.returns) : '—');
        set('o_s_rebate', c.rebate ? money(-c.rebate) : '—');
        set('o_s_net', money(c.net));
        set('o_s_cost', money(c.cost === null ? null : -c.cost));
        set('o_s_fees', c.unitFees ? money(-c.unitFees) : '—');
        set('o_s_lic', c.licence ? money(-c.licence) : '—');
        const total = [c.cost, c.unitFees, c.licence].some(x => x === null) ? null : c.cost + c.unitFees + c.licence;
        set('o_s_total', money(total === null ? null : -total));
        set('o_s_gp', money(c.gp));
        set('o_s_margin', c.margin === null ? '—' : T.formatPct(c.margin, 1));
        const gpEl = detail.querySelector('#o_s_gp'); if (gpEl) gpEl.classList.toggle('neg', c.gp !== null && c.gp < 0);
        const reps = Math.max(1, T.num(draft.Repeats) || 1);
        set('o_s_note', !draft.ProductID ? 'Choose a product to see the figures.'
          : (reps > 1 ? `Per order. ${draft.OrderFreq === 'Lump-Sum' ? 'Placed' : 'Repeated ' + draft.OrderFreq.toLowerCase()} ${reps} times: revenue ${money(c.value === null ? null : c.value * reps)} in all. ` : '') +
            'Before the scenario price and cost adjustments.' +
            (c.rebate && lt.rebate.threshold ? ' The rebate is due only if the period’s sales reach the threshold.' : '') +
            (c.settleDisc ? ` Settlement discounts expected: ${money(c.settleDisc)} (a finance cost, below gross profit).` : ''));
        set('o_d_delivery', T.formatDate(c.delivery) || '—');
        set('o_d_ship', T.formatDate(c.shipment) || '—');
        set('o_d_supp', T.formatDate(c.suppPays) || '—');
        set('o_d_cust', T.formatDate(c.custPays) || '—');
        set('o_d_returns', T.formatDate(c.returnsBy) || '—');
      }

      // ---------- validation ----------
      function validate() {
        errors = {};
        const need = (k, msg) => { if (String(draft[k]).trim() === '') errors[k] = msg; };
        const numIn = (k, { min = 0, max = null, int = false, required = false, label = 'a number' } = {}) => {
          const v = String(draft[k]).trim();
          if (v === '') { if (required) errors[k] = `Enter ${label}`; return; }
          const n = T.num(v);
          if (n === null) errors[k] = 'Enter a number';
          else if (n < min || (max !== null && n > max)) errors[k] = max !== null ? `From ${min} to ${max}` : `${min} or more`;
          else if (int && !Number.isInteger(n)) errors[k] = 'Whole number';
        };
        if (!draft.CustomerID) errors.CustomerID = draft.customerName.trim() ? 'Choose a customer from the list' : 'Choose a customer';
        if (!draft.ProductID) errors.ProductID = draft.productName.trim() ? 'Choose a product from the list' : 'Choose a product';
        need('Status', 'Choose a status');
        need('orderDate', 'Enter the order date');
        numIn('Quantity', { required: true, label: 'the quantity' });
        if (!errors.Quantity && T.num(draft.Quantity) <= 0) errors.Quantity = 'More than 0';
        numIn('Repeats', { min: 1, int: true, required: true, label: 'how many times' });
        if (draft.discountMode === 'own' && !draft.SPOverride) numIn('discount', { max: 100 });
        if (draft.SPOverride) numIn('ORSellPrice', { required: true, label: 'the sell price' });
        if (crossCurrency(draft)) numIn('listPrice', { required: true, label: 'the list price' });
        if (draft.feeMode === 'own') numIn('unitFee', draft.unitFeeBasis === '%' ? { max: 100 } : {});
        numIn('licence', draft.licenceBasis === '%' ? { max: 100 } : {});
        if (draft.returnsMode === 'own') { numIn('returnsPct', { max: 100, required: true, label: 'the returns %' }); numIn('returnsDays', { int: true, required: true, label: 'the window' }); }
        if (draft.DelOverride) need('orDelDate', 'Enter the delivery date');
        numIn('ShipmentOffset', { int: true });
        return Object.keys(errors).length === 0;
      }

      function changed() { validate(); refresh(); updateSummary(); }

      function refresh() {
        detail.querySelectorAll('[data-k]').forEach(el => el.classList.toggle('invalid', !!errors[el.dataset.k]));
        detail.querySelectorAll('[data-e]').forEach(el => { el.textContent = errors[el.dataset.e] || ''; });
        const saveBtn = detail.querySelector('#o_save'), undo = detail.querySelector('#o_undo'), msg = detail.querySelector('#o_status_msg');
        if (saveBtn) saveBtn.disabled = !isDirty() && !!draft.ID;
        if (undo && draft.ID) undo.disabled = !isDirty();
        if (msg && !msg.classList.contains('bad')) msg.textContent = isDirty() ? 'Unsaved changes' : '';
      }

      // ---------- save / delete ----------
      const numOrNull = v => (String(v).trim() === '' ? null : T.num(v));
      const frac = v => { const n = numOrNull(v); return n === null ? null : +(n / 100).toFixed(8); };

      function toRow(d) {
        return {
          'Order Date': T.isoToSerial(d.orderDate), Type: d.Type, Status: d.Status, Version: d.Version.trim() || null,
          'Order Freq': d.OrderFreq || null, Repeats: numOrNull(d.Repeats), Description: d.Description.trim() || null,
          'Customer ID': d.CustomerID, 'Product ID': d.ProductID, Quantity: numOrNull(d.Quantity), Currency: d.Currency || null, 'List Price': crossCurrency(d) ? numOrNull(d.listPrice) : null,
          // blank = the customer's Discount term, live
          Discount: d.discountMode === 'own' ? frac(d.discount) ?? 0 : null,
          'SP Override': !!d.SPOverride, 'OR Sell Price': d.SPOverride ? numOrNull(d.ORSellPrice) : null,
          'Del Override': !!d.DelOverride, 'OR Del Date': d.DelOverride ? T.isoToSerial(d.orDelDate) : null,
          'Shipment Offset': numOrNull(d.ShipmentOffset) ?? 0,
          // blank = the customer's terms, live (the Ledger works them out); FALSE = no returns on this order
          'Returns Enabled': d.returnsMode === 'terms' ? null : d.returnsMode === 'own',
          'Returns Pct': d.returnsMode === 'own' ? frac(d.returnsPct) : null, 'Returns Days': d.returnsMode === 'own' ? numOrNull(d.returnsDays) : null,
          'Unit Fee': d.feeMode === 'own' ? (d.unitFeeBasis === '%' ? frac(d.unitFee) ?? 0 : numOrNull(d.unitFee) ?? 0) : null,
          'Unit Fee Basis': d.feeMode === 'own' ? d.unitFeeBasis || null : null,
          'Licence Fee': d.licenceBasis === '%' ? frac(d.licence) ?? 0 : numOrNull(d.licence) ?? 0, 'Licence Basis': d.licenceBasis || null,
          'Entry Status': d.EntryStatus || 'Active',
          // blank = from stock while there is some, the rest bought for the order; "Order" = always bought for the order
          Fulfil: d.fulfil || null
        };
      }

      async function save() {
        if (!validate()) { refresh(); T.toast('Check the highlighted fields', 'bad'); return; }
        const btn = detail.querySelector('#o_save'); btn.disabled = true;
        const msg = detail.querySelector('#o_status_msg'); msg.textContent = 'Saving…';
        try {
          const isNew = !draft.ID;
          const row = toRow(draft);
          if (isNew) {
            draft.ID = T.nextId(data.Orders.rows.map(o => o.ID), T.IDS.order.prefix, T.IDS.order.width);
            await store.addRows('Orders', [Object.assign({ ID: draft.ID }, row)]);
          } else {
            const before = toRow(original);
            const ch = Object.fromEntries(Object.entries(row).filter(([k, v]) => String(v ?? '') !== String(before[k] ?? '')));
            if (Object.keys(ch).length) await store.updateRows('Orders', 'ID', [{ key: draft.ID, values: ch }]);
          }
          const savedId = draft.ID;
          T.toast(isNew ? `Saved order ${savedId}` : `Saved ${savedId}`);
          await load();
          draft = null; original = null;
          renderVersions();
          select(savedId);
        } catch (e) {
          msg.textContent = 'Couldn’t save: ' + (e.message || e); msg.className = 'status bad';
          btn.disabled = false;
        }
      }

      /** clears the orders' own returns and fee values, so the live contract terms apply */
      async function resetToTerms(orders) {
        if (isDirty() && !(await T.confirmDiscard())) return;
        if (!(await T.confirm(`Clear the returns and unit fee on ${orders.length} Budget and Forecast order${orders.length === 1 ? '' : 's'} (those shown in the list), so each uses its customer’s contract terms instead? Orders with “No returns” set also change. A 0% discount is cleared too where the customer has a discount term; other discounts typed on an order are kept.`,
          { title: 'Use contract terms', ok: 'Use contract terms' }))) return;
        try {
          const empty = Object.fromEntries(OWN_COLS.map(c => [c, null]));
          await store.updateRows('Orders', 'ID', orders.map(o => ({ key: o.ID, values: zeroDiscount(o) ? Object.assign({ Discount: null }, empty) : empty })));
          T.toast(`${orders.length} order${orders.length === 1 ? '' : 's'} now use the contract terms`);
          await load(); draft = null; original = null; renderList(); renderDetail();
        } catch (e) { T.toast('Couldn’t change the orders: ' + (e.message || e), 'bad'); }
      }

      async function remove() {
        if (!(await T.confirm(`Delete order ${draft.ID}? This can't be undone here (use Excel's Undo straight away if needed).`, { title: 'Delete', ok: 'Delete', danger: true }))) return;
        try {
          await store.deleteRows('Orders', 'ID', [draft.ID]);
          T.toast(`Deleted ${draft.ID}`);
          await load();
          draft = null; original = null; layout.classList.remove('show-detail');
          renderVersions(); renderList(); renderDetail();
        } catch (e) {
          T.toast('Couldn’t delete: ' + (e.message || e), 'bad');
        }
      }

      try { await store.ensureColumns('Orders', ['List Price', 'Fulfil']); } catch (e) { console.warn('List Price or Fulfil column not added', e); }   // workbooks from before currencies, stock
      await load();
      renderVersions(); renderList(); renderDetail();
      return { isDirty };
    }
  };
})(window.T);

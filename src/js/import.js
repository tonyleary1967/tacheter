/* Tacheter add-in: bulk import engine - reading delimited text or Excel cells, finding the header row and
 * report group headings (QuickBooks "Sales by Customer Detail" style), mapping columns to Tacheter
 * fields, checking every row, writing it in one go, and undoing a whole import later.
 *
 * Tables on the Imports sheet (created when first needed):
 *   ImportMaps(MapID, Name, Target, Definition)        saved mappings, Definition = JSON
 *   Imports(ImportID, When, User, Target, Source, Added, Updated, Created, Status)
 *   ImportChanges(ChangeID, ImportID, TableName, RecordID, Action, Before)   Action = Added | Updated; Before = JSON
 * Orders gets a "Source Ref" input column: the reference an imported row is matched on, to update it next time.
 */
window.T = window.T || {};

(function (T) {
  'use strict';

  T.IMPORT_TABLES = {
    ImportMaps: ['MapID', 'Name', 'Target', 'Definition'],
    Imports: ['ImportID', 'When', 'User', 'Target', 'Source', 'Added', 'Updated', 'Created', 'Status'],
    ImportChanges: ['ChangeID', 'ImportID', 'TableName', 'RecordID', 'Action', 'Before']
  };
  T.IDS.importMap = { prefix: 'IM', width: 2 };
  T.IDS.importRun = { prefix: 'IMP', width: 3 };
  T.IDS.importChange = { prefix: 'IC', width: 5 };
  T.GROUP_COLUMN = '(Group heading)';
  const REF_COL = 'Source Ref';

  T.ensureImportTables = async function (store) {
    await store.ensureTable('Imports', 'ImportMaps', T.IMPORT_TABLES.ImportMaps, 'Imports',
      'Kept by Tacheter (Import data): saved mappings, and a log of each import so it can be undone. Change them in the panel.');
    await store.ensureTable('Imports', 'Imports', T.IMPORT_TABLES.Imports, null, null, 'G');
    await store.ensureTable('Imports', 'ImportChanges', T.IMPORT_TABLES.ImportChanges, null, null, 'Q');
  };

  // ======================================================================= reading
  /** Splits delimited text into rows of strings. The delimiter (comma, semicolon, tab or |) is detected. */
  T.parseDelimited = function (text) {
    text = String(text || '').replace(/^﻿/, '');
    const sample = text.split(/\r?\n/).slice(0, 30);
    const score = d => {
      const counts = sample.map(l => splitLine(l, d).length).filter(n => n > 1);
      if (!counts.length) return 0;
      const top = mode(counts);
      return counts.filter(n => n === top).length * top;
    };
    const delimiter = [',', '\t', ';', '|'].map(d => [d, score(d)]).sort((a, b) => b[1] - a[1])[0][0];
    const rows = [];
    let row = [], cell = '', quoted = false;
    for (let i = 0; i < text.length; i++) {
      const c = text[i];
      if (quoted) {
        if (c === '"') { if (text[i + 1] === '"') { cell += '"'; i++; } else quoted = false; }
        else cell += c;
      } else if (c === '"' && cell === '') quoted = true;
      else if (c === delimiter) { row.push(cell); cell = ''; }
      else if (c === '\n' || c === '\r') {
        if (c === '\r' && text[i + 1] === '\n') i++;
        row.push(cell); rows.push(row); row = []; cell = '';
      } else cell += c;
    }
    if (cell !== '' || row.length) { row.push(cell); rows.push(row); }
    return { rows, delimiter };
  };
  function splitLine(line, d) { return line.split(d); }
  function mode(arr) { const m = new Map(); for (const x of arr) m.set(x, (m.get(x) || 0) + 1); return [...m.entries()].sort((a, b) => b[1] - a[1])[0][0]; }

  const filled = v => v !== null && v !== undefined && String(v).trim() !== '';
  const isNumberLike = v => typeof v === 'number' || /^[\s£$€(+-]*[\d,]+(\.\d+)?\)?\s*$/.test(String(v));

  /** Best guess at the header row (1-based): the first row, among the first 25, filled well enough and all text */
  T.guessHeaderRow = function (rows) {
    const width = Math.max(0, ...rows.slice(0, 60).map(r => r.filter(filled).length));
    for (let i = 0; i < Math.min(rows.length, 25); i++) {
      const cells = rows[i].filter(filled);
      if (cells.length >= Math.max(2, Math.ceil(width * 0.6)) && cells.every(c => !isNumberLike(c))) return i + 1;
    }
    return 1;
  };

  /** Rows below the header as records { _line, _group, <header>: value }. Rows with one filled cell are
   *  group headings (when groups is on) and their text is carried down; "Total…" rows and blank rows are dropped. */
  T.importRecords = function (rows, headerRow, groups) {
    const head = (rows[headerRow - 1] || []).map((h, i) => (filled(h) ? String(h).trim() : `Column ${i + 1}`));
    const seen = {};
    const headers = head.map(h => { seen[h] = (seen[h] || 0) + 1; return seen[h] > 1 ? `${h} (${seen[h]})` : h; });
    const records = [];
    let group = null, groupCount = 0, skipped = 0;
    for (let i = headerRow; i < rows.length; i++) {
      const r = rows[i] || [];
      const cells = r.map((v, j) => [j, v]).filter(([, v]) => filled(v));
      if (!cells.length) continue;
      const first = String(cells[0][1]).trim();
      if (/^total\b/i.test(first)) { skipped++; continue; }
      if (groups && cells.length === 1 && !isNumberLike(first)) { group = first; groupCount++; continue; }
      const rec = { _line: i + 1, _group: group };
      headers.forEach((h, j) => { rec[h] = r[j] === undefined ? null : r[j]; });
      records.push(rec);
    }
    return { headers, records, groupCount, skipped };
  };
  /** True if the layout looks like a grouped report (several rows with only one filled cell) */
  T.looksGrouped = function (rows, headerRow) {
    let n = 0;
    for (let i = headerRow; i < Math.min(rows.length, headerRow + 200); i++) {
      const cells = (rows[i] || []).filter(filled);
      if (cells.length === 1 && !isNumberLike(cells[0]) && !/^total\b/i.test(String(cells[0]).trim())) n++;
    }
    return n >= 1;
  };

  // ======================================================================= values
  /** A number from text like "£1,234.50", "(12.00)", "-5", "12-" */
  T.importNumber = function (v) {
    if (typeof v === 'number') return v;
    if (!filled(v)) return null;
    let s = String(v).trim();
    let neg = false;
    if (/^\(.*\)$/.test(s)) { neg = true; s = s.slice(1, -1); }
    if (/-$/.test(s)) { neg = true; s = s.slice(0, -1); }
    s = s.replace(/[£$€\s,]/g, '').replace(/^(GBP|USD|EUR)/i, '');
    if (!/^[+-]?\d*\.?\d+$/.test(s)) return null;
    const n = Number(s);
    return neg ? -Math.abs(n) : n;
  };

  const MONTHS = { jan: 1, feb: 2, mar: 3, apr: 4, may: 5, jun: 6, jul: 7, aug: 8, sep: 9, sept: 9, oct: 10, nov: 11, dec: 12 };
  T.DATE_FORMATS = [['auto', 'Work it out'], ['dmy', 'dd/mm/yyyy (UK)'], ['mdy', 'mm/dd/yyyy (US)'], ['ymd', 'yyyy-mm-dd']];
  /** Which of dmy / mdy fits the text dates in a column (the UK order when both fit) */
  T.detectDateOrder = function (values) {
    let dmy = true, mdy = true;
    for (const v of values) {
      const m = String(v || '').trim().match(/^(\d{1,2})[/.-](\d{1,2})[/.-](\d{2,4})/);
      if (!m) continue;
      if (+m[1] > 12) mdy = false;
      if (+m[2] > 12) dmy = false;
    }
    return dmy ? 'dmy' : (mdy ? 'mdy' : 'dmy');
  };
  /** Excel serial date from a cell value, or null */
  T.importDate = function (v, fmt) {
    if (!filled(v)) return null;
    if (typeof v === 'number') return v > 20000 && v < 80000 ? Math.floor(v) : null;   // already an Excel date
    const s = String(v).trim();
    const serial = (y, m, d) => {
      if (y < 100) y += 2000;
      const dt = new Date(Date.UTC(y, m - 1, d));
      return dt.getUTCMonth() === m - 1 && dt.getUTCDate() === d ? T.dateToSerial(dt) : null;
    };
    let m = s.match(/^(\d{4})[/.-](\d{1,2})[/.-](\d{1,2})/);
    if (m) return serial(+m[1], +m[2], +m[3]);
    m = s.match(/^(\d{1,2})[/.-](\d{1,2})[/.-](\d{2,4})$/) || s.match(/^(\d{1,2})[/.-](\d{1,2})[/.-](\d{2,4})\s/);
    if (m) return fmt === 'mdy' ? serial(+m[3], +m[1], +m[2]) : serial(+m[3], +m[2], +m[1]);
    m = s.match(/^(\d{1,2})[\s-]([A-Za-z]{3,9})[\s,-]+(\d{2,4})$/);
    if (m && MONTHS[m[2].slice(0, 3).toLowerCase()]) return serial(+m[3], MONTHS[m[2].slice(0, 3).toLowerCase()], +m[1]);
    m = s.match(/^([A-Za-z]{3,9})\s+(\d{1,2}),?\s+(\d{4})$/);
    if (m && MONTHS[m[1].slice(0, 3).toLowerCase()]) return serial(+m[3], MONTHS[m[1].slice(0, 3).toLowerCase()], +m[2]);
    if (/^\d{5}$/.test(s)) return T.importDate(Number(s), fmt);
    return null;
  };

  const norm = s => String(s || '').trim().toLowerCase().replace(/\s+/g, ' ');

  // ======================================================================= targets
  /** Order fields that can come from a column. guess: header names seen in exports (QuickBooks Online first). */
  T.ORDER_IMPORT_FIELDS = [
    { k: 'date', label: 'Order date', required: true, guess: ['date', 'transaction date', 'invoice date', 'order date', 'txn date'] },
    { k: 'customer', label: 'Customer', required: true, guess: ['customer', 'customer name', 'customer full name', 'name', 'client', 'customer/project'] },
    { k: 'product', label: 'Product', required: true, guess: ['product/service', 'product/service full name', 'product', 'item', 'product name', 'sku', 'item name'] },
    { k: 'qty', label: 'Quantity', guess: ['qty', 'quantity', 'units'], hint: 'Blank means 1' },
    { k: 'price', label: 'Unit sell price', guess: ['sales price', 'rate', 'unit price', 'price'], hint: 'Sets the order’s sell price' },
    { k: 'amount', label: 'Line amount', guess: ['amount', 'line amount', 'net amount', 'total', 'amount line'], hint: 'Used for the price when there’s no unit price' },
    { k: 'type', label: 'Transaction type', guess: ['transaction type', 'txn type', 'type'], hint: 'Credit notes and refunds become returns' },
    { k: 'description', label: 'Description', guess: ['memo/description', 'description', 'memo', 'line description'] },
    { k: 'version', label: 'Version', guess: ['version'] },
    { k: 'currency', label: 'Currency', guess: ['currency'] }
  ];
  T.REF_GUESS = ['num', 'no.', 'no', 'invoice no', 'invoice number', 'doc number', 'ref', 'reference', 'transaction no'];

  /** A first mapping from the column names */
  T.guessOrderMapping = function (headers, hasGroups) {
    const byName = new Map(headers.map(h => [norm(h), h]));
    const map = {};
    for (const f of T.ORDER_IMPORT_FIELDS) {
      const hit = f.guess.map(g => byName.get(g)).find(Boolean);
      if (hit) map[f.k] = hit;
    }
    if (!map.customer && hasGroups) map.customer = T.GROUP_COLUMN;
    const ref = T.REF_GUESS.map(g => byName.get(g)).find(Boolean);
    return { map, refCols: ref ? [ref] : [] };
  };

  /** Reference data for checking orders */
  T.loadOrderImportData = async function (store) {
    const d = await store.loadTables(['Orders', 'Entities', 'EntityTypes', 'Products', 'RevStatus', 'Fx', 'CommercialTerms', 'TermParameters', 'EntityContracts']);
    d.customers = d.Entities.rows.filter(e => e.Relationship === 'Customer');
    d.customerByName = new Map();
    for (const c of d.customers) d.customerByName.set(norm(c.Name), c);
    d.productByName = new Map();
    for (const p of d.Products.rows) if (p.Status !== 'Deleted') { d.productByName.set(norm(p.Name), p); if (p.ProductID) d.productByName.set(norm(p.ProductID), p); }
    d.orderByRef = new Map();
    for (const o of d.Orders.rows) if (filled(o[REF_COL])) d.orderByRef.set(String(o[REF_COL]), o);
    d.repType = new Map(d.RevStatus.rows.map(r => [r.Status, r.RepType || '']));
    d.termById = T.byKey(d.CommercialTerms.rows, 'TermID');
    return d;
  };

  /** Currency, returns and unit fee for a new order from the customer's contract terms (as the Orders screen does) */
  function termDefaults(d, entityId) {
    const out = { Currency: null, 'Returns Enabled': false, 'Returns Pct': null, 'Returns Days': null, 'Unit Fee': 0, 'Unit Fee Basis': '£/unit' };
    if (!entityId) return out;
    const terms = d.EntityContracts.rows.filter(l => l.EntityID === entityId).map(l => d.termById.get(l.TermID)).filter(Boolean);
    const params = t => d.TermParameters.rows.filter(p => p.TermID === t.TermID);
    const ofType = type => terms.find(t => (t.TermType || '') === type);
    const cur = ofType('Currency');
    if (cur) { const p = params(cur).find(x => x.ParameterName === 'Currency'); if (p) out.Currency = p.ParameterValue; }
    const ret = ofType('Returns');
    if (ret) {
      out['Returns Enabled'] = true;
      const pp = params(ret);
      const pc = pp.find(x => x.Unit === '%'), dy = pp.find(x => x.Unit === 'days');
      out['Returns Pct'] = pc ? T.num(pc.ParameterValue) : null; out['Returns Days'] = dy ? T.num(dy.ParameterValue) : null;
    }
    const fee = ofType('Fee');
    if (fee) { const f = params(fee).find(x => x.Unit === '£' || x.Unit === '%'); if (f) { out['Unit Fee Basis'] = f.Unit === '%' ? '%' : '£/unit'; out['Unit Fee'] = T.num(f.ParameterValue) || 0; } }
    return out;
  }

  /** Finds a customer or product by name: exact, then the last part of "Parent:Child", then a saved alias */
  function lookup(byName, aliases, name, byId) {
    const n = norm(name);
    if (!n) return null;
    if (aliases && aliases[n]) return byId(aliases[n]) || null;
    if (byName.has(n)) return byName.get(n);
    if (n.includes(':')) { const last = n.split(':').pop().trim(); if (byName.has(last)) return byName.get(last); }
    return null;
  }

  /**
   * Checks every record against the mapping. def: { map, refCols, dateFormat, fixed: { Status, Version, Currency },
   * createCustomers, newCustomerType, aliases: { customer: {name: id}, product: {name: id} } }
   * Returns { rows: [{ line, action: add|update|same|skip|error, messages, ref, customerName, productName, values }], unknown: { customer:[], product:[] }, counts, dateFormat }
   */
  T.checkOrderImport = function (records, def, d) {
    const map = def.map || {};
    const get = (rec, k) => { const col = map[k]; if (!col) return null; return col === T.GROUP_COLUMN ? rec._group : rec[col]; };
    const aliases = def.aliases || { customer: {}, product: {} };
    const entityById = T.byKey(d.Entities.rows, 'EntityID'), productById = T.byKey(d.Products.rows, 'ProductID');
    const fmt = def.dateFormat && def.dateFormat !== 'auto' ? def.dateFormat : T.detectDateOrder(records.map(r => get(r, 'date')));
    const fixed = def.fixed || {};
    const unknown = { customer: new Map(), product: new Map() };
    const refSeen = new Map();
    const out = [];
    for (const rec of records) {
      const msgs = [];
      const row = { line: rec._line, messages: msgs, action: 'add' };
      const dateRaw = get(rec, 'date'), qtyRaw = get(rec, 'qty'), amountRaw = get(rec, 'amount'), priceRaw = get(rec, 'price');
      // rows with no date and no figures are report padding (sub-totals, notes)
      if (!filled(dateRaw) && !filled(qtyRaw) && !filled(amountRaw)) { row.action = 'skip'; msgs.push('No date or figures'); out.push(row); continue; }
      const date = T.importDate(dateRaw, fmt);
      if (date === null) msgs.push(`Date “${dateRaw ?? ''}” not understood`);
      row.customerName = String(get(rec, 'customer') ?? '').trim();
      row.productName = String(get(rec, 'product') ?? '').trim();
      const cust = lookup(d.customerByName, aliases.customer, row.customerName, id => entityById.get(id));
      const prod = lookup(d.productByName, aliases.product, row.productName, id => productById.get(id));
      if (!row.customerName) msgs.push('No customer');
      else if (!cust) {
        unknown.customer.set(norm(row.customerName), row.customerName);
        if (!def.createCustomers) msgs.push(`Customer “${row.customerName}” not found`);
        else row.newCustomer = row.customerName;
      }
      if (!row.productName) msgs.push('No product');
      else if (!prod) { unknown.product.set(norm(row.productName), row.productName); msgs.push(`Product “${row.productName}” not found`); }

      let qty = T.importNumber(qtyRaw), amount = T.importNumber(amountRaw), price = T.importNumber(priceRaw);
      if (filled(qtyRaw) && qty === null) msgs.push(`Quantity “${qtyRaw}” is not a number`);
      if (filled(amountRaw) && amount === null) msgs.push(`Amount “${amountRaw}” is not a number`);
      if (filled(priceRaw) && price === null) msgs.push(`Price “${priceRaw}” is not a number`);
      const typeText = String(get(rec, 'type') ?? '');
      const isReturn = /credit|refund|return/i.test(typeText) || (qty !== null && qty < 0) || (qty === null && amount !== null && amount < 0);
      if (qty === null || qty === 0) { if (qty === 0) msgs.push('Quantity is 0'); else qty = 1; }
      qty = Math.abs(qty || 0);
      if (price === null && amount !== null && qty) price = Math.abs(amount) / qty;
      if (price !== null) price = Math.abs(+price.toFixed(6));

      // reference: the chosen columns joined; repeats within the file get #2, #3…
      let ref = (def.refCols || []).map(c => (c === T.GROUP_COLUMN ? rec._group : rec[c])).filter(filled).map(v => String(v).trim()).join(' / ');
      if (ref) {
        ref = `${ref} / ${row.productName}`;
        const n = (refSeen.get(ref) || 0) + 1; refSeen.set(ref, n);
        if (n > 1) ref += ` #${n}`;
      }
      row.ref = ref || null;

      const status = fixed.Status;
      if (!status) msgs.push('Choose a status for the imported orders');
      row.values = {
        'Order Date': date, Type: isReturn ? 'Return' : 'Sale', Status: status || null,
        'Customer ID': cust ? cust.EntityID : null, 'Product ID': prod ? prod.ProductID : null, Quantity: qty,
        'SP Override': price !== null, 'OR Sell Price': price
      };
      const ver = filled(get(rec, 'version')) ? String(get(rec, 'version')).trim() : (fixed.Version || null);
      if (map.version || fixed.Version) row.values.Version = ver;
      if (map.description) row.values.Description = filled(get(rec, 'description')) ? String(get(rec, 'description')).trim().slice(0, 250) : null;
      const cur = filled(get(rec, 'currency')) ? String(get(rec, 'currency')).trim().toUpperCase() : null;
      if (cur) { if (!d.Fx.rows.some(f => f.Currency === cur)) msgs.push(`Currency ${cur} is not in the Fx table`); else row.values.Currency = cur; }
      if (ref) row.values[REF_COL] = ref;
      row.customer = cust; row.product = prod;
      row.amount = price !== null ? price * qty * (isReturn ? -1 : 1) : null;

      const existing = ref ? d.orderByRef.get(ref) : null;
      if (msgs.length) row.action = 'error';
      else if (existing) {
        row.id = existing.ID;
        const changes = {};
        for (const [k, v] of Object.entries(row.values)) if (k !== REF_COL && !same(existing[k], v)) changes[k] = v;
        row.changes = changes;
        row.action = Object.keys(changes).length ? 'update' : 'same';
      }
      out.push(row);
    }
    const counts = { add: 0, update: 0, same: 0, skip: 0, error: 0 };
    for (const r of out) counts[r.action]++;
    return { rows: out, unknown: { customer: [...unknown.customer.values()], product: [...unknown.product.values()] }, counts, dateFormat: fmt,
      newCustomers: [...new Set(out.filter(r => r.newCustomer && r.action !== 'error').map(r => r.newCustomer))] };
  };
  function same(a, b) {
    if ((a === null || a === undefined || a === '') && (b === null || b === undefined || b === '')) return true;
    if (typeof b === 'boolean') return (a === true || a === 'TRUE' || a === 1) === b;
    const na = Number(a), nb = Number(b);
    if (a !== '' && b !== '' && !isNaN(na) && !isNaN(nb)) return Math.abs(na - nb) < 1e-6;
    return String(a) === String(b);
  }

  // ======================================================================= writing and undo
  const nowText = () => { const n = new Date(); return `${T.formatDate(T.dateToSerial(new Date(Date.UTC(n.getFullYear(), n.getMonth(), n.getDate()))))} ${String(n.getHours()).padStart(2, '0')}:${String(n.getMinutes()).padStart(2, '0')}`; };

  /** Writes the checked rows (adds and updates; errors are left out). Returns { importId, added, updated, created }. */
  T.runOrderImport = async function (store, checked, def, d, source) {
    await T.ensureImportTables(store);
    await store.ensureColumns('Orders', [REF_COL]);
    const log = await store.loadTables(['Imports', 'ImportChanges']);
    const importId = T.nextId(log.Imports.rows.map(r => r.ImportID), T.IDS.importRun.prefix, T.IDS.importRun.width);
    const changeIds = log.ImportChanges.rows.map(r => r.ChangeID);
    const changes = [];
    const logChange = (table, id, action, before) => {
      const cid = T.nextId(changeIds, T.IDS.importChange.prefix, T.IDS.importChange.width); changeIds.push(cid);
      changes.push({ ChangeID: cid, ImportID: importId, TableName: table, RecordID: id, Action: action, Before: before ? JSON.stringify(before) : null });
    };
    const rows = checked.rows.filter(r => r.action === 'add' || r.action === 'update');

    // 1. new customers, with the standard payment and currency terms (as the Customers screen does)
    const created = new Map();
    const entityIds = d.Entities.rows.map(e => e.EntityID);
    const contractIds = d.EntityContracts.rows.map(r => r.ContractTermID);
    const newEntities = [], newContracts = [];
    const stdTerms = d.CommercialTerms.rows.filter(t => /^Payment Terms - 30 days$|^Trading currency - GBP$/.test(t.Name)).map(t => t.TermID);
    for (const name of checked.newCustomers) {
      if (!rows.some(r => r.newCustomer === name)) continue;
      const id = T.nextId(entityIds, T.IDS.customer.prefix, T.IDS.customer.width); entityIds.push(id);
      newEntities.push({ EntityID: id, Relationship: 'Customer', Name: name, TypeID: def.newCustomerType || null, Status: null });
      for (const t of stdTerms) { const cid = T.nextId(contractIds, T.IDS.contractTerm.prefix, T.IDS.contractTerm.width); contractIds.push(cid); newContracts.push({ ContractTermID: cid, EntityID: id, TermID: t }); logChange('EntityContracts', cid, 'Added'); }
      created.set(name, id);
      logChange('Entities', id, 'Added');
    }
    if (newEntities.length) await store.addRows('Entities', newEntities);
    if (newContracts.length) await store.addRows('EntityContracts', newContracts);

    // 2. orders
    const orderIds = d.Orders.rows.map(o => o.ID);
    const adds = [], updates = [];
    for (const r of rows) {
      const v = Object.assign({}, r.values);
      if (!v['Customer ID'] && r.newCustomer) v['Customer ID'] = created.get(r.newCustomer);
      if (r.action === 'add') {
        const id = T.nextId(orderIds, T.IDS.order.prefix, T.IDS.order.width); orderIds.push(id);
        const terms = termDefaults(d, v['Customer ID']);
        adds.push(Object.assign({
          ID: id, 'Order Freq': 'Lump-Sum', Repeats: 1, Description: null, Version: null, Currency: terms.Currency || 'GBP', Discount: 0,
          'Del Override': false, 'OR Del Date': null, 'Shipment Offset': 0, 'Returns Enabled': terms['Returns Enabled'], 'Returns Pct': terms['Returns Pct'],
          'Returns Days': terms['Returns Days'], 'Unit Fee': terms['Unit Fee'], 'Unit Fee Basis': terms['Unit Fee Basis'], 'Licence Fee': 0, 'Licence Basis': '%', 'Entry Status': 'Active'
        }, v));
        logChange('Orders', id, 'Added');
      } else {
        const before = d.Orders.rows.find(o => o.ID === r.id);
        updates.push({ key: r.id, values: r.changes });
        logChange('Orders', r.id, 'Updated', Object.fromEntries(Object.keys(r.changes).map(k => [k, before[k] ?? null])));
      }
    }
    if (adds.length) await store.addRows('Orders', adds);
    if (updates.length) await store.updateRows('Orders', 'ID', updates);

    // 3. the log
    if (changes.length) await store.addRows('ImportChanges', changes);
    await store.addRows('Imports', [{ ImportID: importId, When: nowText(), User: T.session ? T.session.user.Name : null, Target: 'Orders',
      Source: String(source || '').slice(0, 200), Added: adds.length, Updated: updates.length, Created: newEntities.length, Status: 'Imported' }]);
    return { importId, added: adds.length, updated: updates.length, created: newEntities.length };
  };

  /** The import log, newest first */
  T.loadImportLog = async function (store) {
    await T.ensureImportTables(store);
    const t = await store.loadTables(['Imports', 'ImportMaps']);
    return {
      imports: t.Imports.rows.filter(r => r.ImportID).sort((a, b) => String(b.ImportID).localeCompare(String(a.ImportID))),
      maps: t.ImportMaps.rows.filter(r => r.MapID).map(r => { let def = null; try { def = JSON.parse(r.Definition); } catch (e) { /* broken */ } return { id: r.MapID, name: r.Name, target: r.Target, def }; }).filter(m => m.def)
    };
  };

  /** Reverses an import: removes the rows it added (customers only if no other order uses them) and puts back what it changed */
  T.undoImport = async function (store, importId) {
    const t = await store.loadTables(['ImportChanges', 'Orders', 'Entities', 'EntityContracts']);
    const mine = t.ImportChanges.rows.filter(c => c.ImportID === importId);
    const exists = (table, key, id) => t[table].rows.some(r => r[key] === id);
    const addedOrders = mine.filter(c => c.TableName === 'Orders' && c.Action === 'Added').map(c => c.RecordID).filter(id => exists('Orders', 'ID', id));
    const restores = mine.filter(c => c.TableName === 'Orders' && c.Action === 'Updated' && exists('Orders', 'ID', c.RecordID))
      .map(c => ({ key: c.RecordID, values: JSON.parse(c.Before || '{}') }));
    const removed = new Set(addedOrders);
    const stillUsed = id => t.Orders.rows.some(o => o['Customer ID'] === id && !removed.has(o.ID));
    const kept = [];
    const addedCustomers = mine.filter(c => c.TableName === 'Entities' && c.Action === 'Added').map(c => c.RecordID)
      .filter(id => exists('Entities', 'EntityID', id)).filter(id => (stillUsed(id) ? (kept.push(id), false) : true));
    const contracts = mine.filter(c => c.TableName === 'EntityContracts' && c.Action === 'Added').map(c => c.RecordID)
      .filter(id => { const r = t.EntityContracts.rows.find(x => x.ContractTermID === id); return r && addedCustomers.includes(r.EntityID); });
    if (addedOrders.length) await store.deleteRows('Orders', 'ID', addedOrders);
    if (restores.length) await store.updateRows('Orders', 'ID', restores);
    if (contracts.length) await store.deleteRows('EntityContracts', 'ContractTermID', contracts);
    if (addedCustomers.length) await store.deleteRows('Entities', 'EntityID', addedCustomers);
    await store.updateRows('Imports', 'ImportID', [{ key: importId, values: { Status: 'Undone ' + nowText() } }]);
    return { removed: addedOrders.length, restored: restores.length, customers: addedCustomers.length, keptCustomers: kept.length };
  };

  T.saveImportMap = async function (store, maps, id, name, def) {
    const text = JSON.stringify(def);
    if (id) { await store.updateRows('ImportMaps', 'MapID', [{ key: id, values: { Name: name, Definition: text } }]); return id; }
    const nid = T.nextId(maps.map(m => m.id), T.IDS.importMap.prefix, T.IDS.importMap.width);
    await store.addRows('ImportMaps', [{ MapID: nid, Name: name, Target: def.target || 'Orders', Definition: text }]);
    return nid;
  };
  T.deleteImportMap = async function (store, id) { await store.deleteRows('ImportMaps', 'MapID', [id]); };
})(window.T);

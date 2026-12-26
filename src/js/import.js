/* Antic add-in: bulk import engine - reading delimited text or Excel cells, finding the header row and
 * report group headings (QuickBooks "Sales by Customer Detail" style), mapping columns to Antic
 * fields, checking every row, writing it in one go, and undoing a whole import later.
 * Targets (T.IMPORT_TARGETS): Orders, Entities (customers and suppliers), Products; import-structure.js adds product
 * structures and import-data.js accounts, terms, overheads, payroll, funding and stock purchases.
 *
 * Tables on the Imports sheet (created when first needed):
 *   ImportMaps(MapID, Name, Target, Definition)        saved mappings, Definition = JSON
 *   Imports(ImportID, When, User, Target, Source, Added, Updated, Created, Status)
 *   ImportChanges(ChangeID, ImportID, TableName, RecordID, Action, Before)   Action = Added | Updated | Removed; Before = JSON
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
      'Kept by Antic (Import data): saved mappings, and a log of each import so it can be undone. Change them in the panel.');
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
      if (cells.length < Math.max(2, Math.ceil(width * 0.6))) continue;
      if (cells.every(c => !isNumberLike(c))) return i + 1;
      // a budget with a column per month can have real dates as its headings
      const dates = cells.filter(c => typeof c === 'number' && c > 36526 && c < 73050);
      if (!isNumberLike(cells[0]) && dates.length > 1 && dates.every((v, j) => !j || (v - dates[j - 1] >= 28 && v - dates[j - 1] <= 31)) && cells.every(c => dates.includes(c) || !isNumberLike(c))) return i + 1;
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

  /** Finds a record by name: a saved alias, exact, then the last part of "Parent:Child" */
  function lookup(byName, aliases, name, byId) {
    const n = norm(name);
    if (!n) return null;
    if (aliases && aliases[n]) return byId(aliases[n]) || null;
    if (byName.has(n)) return byName.get(n);
    if (n.includes(':')) { const last = n.split(':').pop().trim(); if (byName.has(last)) return byName.get(last); }
    return null;
  }
  function same(a, b) {
    if ((a === null || a === undefined || a === '') && (b === null || b === undefined || b === '')) return true;
    if (typeof b === 'boolean') return (a === true || a === 'TRUE' || a === 1) === b;
    const na = Number(a), nb = Number(b);
    if (a !== '' && b !== '' && a !== null && b !== null && !isNaN(na) && !isNaN(nb)) return Math.abs(na - nb) < 1e-6;
    return String(a ?? '') === String(b ?? '');
  }
  /** A percentage from "40%", "40" or 0.4 (as a fraction) */
  function importPct(v) {
    if (!filled(v)) return null;
    const pct = /%/.test(String(v));
    const n = T.importNumber(String(v).replace('%', ''));
    if (n === null) return null;
    return pct || Math.abs(n) > 1 ? n / 100 : n;
  }
  /** A currency code as the Fx table spells it (QuickBooks writes EUR where the sample workbook has "Euro") */
  function fxCurrency(d, raw) {
    if (!filled(raw)) return null;
    const c = String(raw).trim();
    const have = d.Fx.rows.map(f => String(f.Currency));
    const hit = have.find(x => x.toUpperCase() === c.toUpperCase());
    if (hit) return hit;
    if (/^eur(o)?$/i.test(c)) return have.find(x => /^eur/i.test(x)) || null;
    return null;
  }
  const getter = map => (rec, k) => { const col = map[k]; if (!col) return null; return col === T.GROUP_COLUMN ? rec._group : rec[col]; };
  const text = v => (filled(v) ? String(v).trim() : '');
  const countActions = rows => { const c = { add: 0, update: 0, same: 0, skip: 0, error: 0 }; for (const r of rows) c[r.action]++; return c; };
  /** Standard terms for a new customer or supplier (as the Customers and suppliers screen gives them) */
  const standardTerms = d => d.CommercialTerms.rows.filter(t => /^Payment Terms - 30 days$|^Trading currency - GBP$/.test(t.Name)).map(t => t.TermID);

  /** A first mapping from the column names */
  T.guessMapping = function (fields, headers, refGuess) {
    const key = s => norm(s).replace(/\s*\/\s*/g, '/');   // "Sales Price / Rate" = "sales price/rate"
    const byName = new Map(headers.map(h => [key(h), h]));
    const map = {};
    for (const f of fields) {
      const hit = f.guess.map(g => byName.get(key(g))).find(Boolean);
      if (hit && !Object.values(map).includes(hit)) map[f.k] = hit;
    }
    const ref = (refGuess || []).map(g => byName.get(key(g))).find(Boolean);
    return { map, refCols: ref ? [ref] : [] };
  };

  // ======================================================================= the import log
  async function startLog(store) {
    await T.ensureImportTables(store);
    const log = await store.loadTables(['Imports', 'ImportChanges']);
    const importId = T.nextId(log.Imports.rows.map(r => r.ImportID), T.IDS.importRun.prefix, T.IDS.importRun.width);
    const changeIds = log.ImportChanges.rows.map(r => r.ChangeID);
    const L = { importId, changes: [] };
    L.log = (table, id, action, before) => {
      const cid = T.nextId(changeIds, T.IDS.importChange.prefix, T.IDS.importChange.width); changeIds.push(cid);
      L.changes.push({ ChangeID: cid, ImportID: importId, TableName: table, RecordID: id, Action: action, Before: before ? JSON.stringify(before) : null });
    };
    return L;
  }
  const nowText = () => { const n = new Date(); return `${T.formatDate(T.dateToSerial(new Date(Date.UTC(n.getFullYear(), n.getMonth(), n.getDate()))))} ${String(n.getHours()).padStart(2, '0')}:${String(n.getMinutes()).padStart(2, '0')}`; };
  async function finishLog(store, L, target, source, added, updated, created) {
    if (L.changes.length) await store.addRows('ImportChanges', L.changes);
    await store.addRows('Imports', [{ ImportID: L.importId, When: nowText(), User: T.session ? T.session.user.Name : null, Target: target,
      Source: String(source || '').slice(0, 200), Added: added, Updated: updated, Created: created, Status: 'Imported' }]);
    return { importId: L.importId, added, updated, created };
  }
  /** Adds customers or suppliers named in an import, each with the standard terms. Returns name -> EntityID. */
  async function createEntities(store, d, L, names, relationship, typeId) {
    const created = new Map();
    if (!names.length) return created;
    const ids = d.Entities.rows.map(e => e.EntityID), cids = d.EntityContracts.rows.map(r => r.ContractTermID);
    const fmt = relationship === 'Supplier' ? T.IDS.supplier : T.IDS.customer;
    const ents = [], contracts = [];
    for (const name of names) {
      const id = T.nextId(ids, fmt.prefix, fmt.width); ids.push(id);
      ents.push({ EntityID: id, Relationship: relationship, Name: name, TypeID: typeId || null, Status: null });
      L.log('Entities', id, 'Added');
      for (const t of standardTerms(d)) { const cid = T.nextId(cids, T.IDS.contractTerm.prefix, T.IDS.contractTerm.width); cids.push(cid); contracts.push({ ContractTermID: cid, EntityID: id, TermID: t }); L.log('EntityContracts', cid, 'Added'); }
      created.set(name, id);
    }
    await store.addRows('Entities', ents);
    if (contracts.length) await store.addRows('EntityContracts', contracts);
    return created;
  }

  // ======================================================================= targets
  /** What can be imported. Each target: label, area (its screen, which needs Edit), noun, fields, refGuess,
   *  load(store), check(records, def, d), run(store, checked, def, d, source), unknownKinds. */
  T.IMPORT_TARGETS = {};

  // ----------------------------------------------------------------------- orders
  /** Order fields that can come from a column. guess: header names seen in exports (QuickBooks Online first). */
  T.ORDER_IMPORT_FIELDS = [
    { k: 'date', label: 'Order date', required: true, guess: ['date', 'transaction date', 'invoice date', 'order date', 'txn date'] },
    { k: 'customer', label: 'Customer', required: true, guess: ['customer', 'customer name', 'customer full name', 'name', 'client', 'customer/project'] },
    { k: 'product', label: 'Product', required: true, guess: ['product/service', 'product/service full name', 'product', 'item', 'product name', 'item name', 'sku'], hint: 'Name or SKU' },
    { k: 'sku', label: 'Product SKU', guess: ['sku', 'product sku', 'item sku', 'product code', 'item code'], hint: 'Matched first, when given' },
    { k: 'qty', label: 'Quantity', guess: ['qty', 'quantity', 'units'], hint: 'Blank means 1' },
    { k: 'price', label: 'Unit sell price', guess: ['sales price', 'rate', 'unit price', 'price'], hint: 'Sets the order’s sell price' },
    { k: 'amount', label: 'Line amount', guess: ['amount', 'line amount', 'net amount', 'total', 'amount line'], hint: 'Used for the price when there’s no unit price' },
    { k: 'type', label: 'Transaction type', guess: ['transaction type', 'txn type', 'type'], hint: 'Credit notes and refunds become returns' },
    { k: 'description', label: 'Description', guess: ['memo/description', 'description', 'memo', 'line description'] },
    { k: 'version', label: 'Version', guess: ['version'] },
    { k: 'currency', label: 'Currency', guess: ['currency'] }
  ];
  T.REF_GUESS = ['num', 'no.', 'no', 'invoice no', 'invoice number', 'doc number', 'ref', 'reference', 'transaction no'];

  /** A first order mapping from the column names (the customer can come from the report's group headings) */
  T.guessOrderMapping = function (headers, hasGroups) {
    const g = T.guessMapping(T.ORDER_IMPORT_FIELDS, headers, T.REF_GUESS);
    if (!g.map.customer && hasGroups) g.map.customer = T.GROUP_COLUMN;
    return g;
  };

  /** Reference data for checking orders */
  T.loadOrderImportData = async function (store) {
    const d = await store.loadTables(['Orders', 'Entities', 'EntityTypes', 'Products', 'RevStatus', 'Fx', 'AppliedFx', 'CommercialTerms', 'TermParameters', 'EntityContracts']);
    d.base = (await store.readValues(['ReportingCurrency'])).ReportingCurrency || 'GBP';
    d.fx = T.fxRates(d.AppliedFx.rows);
    d.customers = d.Entities.rows.filter(e => e.Relationship === 'Customer');
    d.customerByName = new Map();
    for (const c of d.customers) d.customerByName.set(norm(c.Name), c);
    d.productByName = new Map();
    for (const p of d.Products.rows) if (p.Status !== 'Deleted' && p.ProductID) d.productByName.set(norm(p.ProductID), p);
    for (const [k, p] of T.productFinder(d.Products.rows)) d.productByName.set(norm(k), p);   // names and SKUs
    d.productBySku = new Map(d.Products.rows.filter(p => p.SKU && p.Status !== 'Deleted').map(p => [T.normSku(p.SKU), p]));
    d.orderByRef = new Map();
    for (const o of d.Orders.rows) if (filled(o[REF_COL])) d.orderByRef.set(String(o[REF_COL]), o);
    d.repType = new Map(d.RevStatus.rows.map(r => [r.Status, r.RepType || '']));
    d.termById = T.byKey(d.CommercialTerms.rows, 'TermID');
    return d;
  };

  /** A new order's currency from the customer's contract terms. Returns and unit fee are left blank: the order then
   *  uses the customer's terms live (Budget and Forecast), and an actual takes only what's on it. */
  function termDefaults(d, entityId) {
    const out = { Currency: null, 'Returns Enabled': null, 'Returns Pct': null, 'Returns Days': null, 'Unit Fee': null, 'Unit Fee Basis': null };
    if (!entityId) return out;
    const terms = d.EntityContracts.rows.filter(l => l.EntityID === entityId).map(l => d.termById.get(l.TermID)).filter(Boolean);
    const params = t => d.TermParameters.rows.filter(p => p.TermID === t.TermID);
    const cur = terms.find(t => (t.TermType || '') === 'Currency');
    if (cur) { const p = params(cur).find(x => x.ParameterName === 'Currency'); if (p) out.Currency = p.ParameterValue; }
    return out;
  }

  /**
   * Checks every record against the mapping. def: { map, refCols, dateFormat, fixed: { Status, Version },
   * createCustomers, newCustomerType, aliases: { customer: {name: id}, product: {name: id} } }
   * Returns { rows: [{ line, action: add|update|same|skip|error, messages, ref, customerName, productName, values }], unknown, counts, dateFormat, newCustomers }
   */
  T.checkOrderImport = function (records, def, d) {
    const map = def.map || {};
    const get = getter(map);
    const aliases = def.aliases || {};
    const entityById = T.byKey(d.Entities.rows, 'EntityID'), productById = T.byKey(d.Products.rows, 'ProductID');
    const fmt = def.dateFormat && def.dateFormat !== 'auto' ? def.dateFormat : T.detectDateOrder(records.map(r => get(r, 'date')));
    const fixed = def.fixed || {};
    const unknown = { customer: new Map(), product: new Map() };
    const refSeen = new Map();
    const out = [];
    for (const rec of records) {
      const msgs = [];
      const row = { line: rec._line, messages: msgs, notes: [], action: 'add' };
      const dateRaw = get(rec, 'date'), qtyRaw = get(rec, 'qty'), amountRaw = get(rec, 'amount'), priceRaw = get(rec, 'price');
      // rows with no date and no figures are report padding (sub-totals, notes)
      if (!filled(dateRaw) && !filled(qtyRaw) && !filled(amountRaw)) { row.action = 'skip'; msgs.push('No date or figures'); out.push(row); continue; }
      const date = T.importDate(dateRaw, fmt);
      if (date === null) msgs.push(`Date “${dateRaw ?? ''}” not understood`);
      row.customerName = text(get(rec, 'customer'));
      row.productName = text(get(rec, 'product'));
      const cust = lookup(d.customerByName, aliases.customer, row.customerName, id => entityById.get(id));
      const skuRaw = T.normSku(get(rec, 'sku'));
      if (!row.productName && skuRaw) row.productName = skuRaw;
      const prod = (skuRaw && d.productBySku.get(skuRaw)) || lookup(d.productByName, aliases.product, row.productName, id => productById.get(id));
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
      const curRaw = get(rec, 'currency');
      if (filled(curRaw)) { const cur = fxCurrency(d, curRaw); if (!cur) msgs.push(`Currency ${curRaw} is not in the Fx table`); else row.values.Currency = cur; }
      if (ref) row.values[REF_COL] = ref;
      row.customer = cust; row.product = prod;
      row.amount = price !== null ? price * qty * (isReturn ? -1 : 1) : null;
      if (row.newCustomer) row.notes.push('New customer');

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
    return { rows: out, unknown: { customer: [...unknown.customer.values()], product: [...unknown.product.values()] }, counts: countActions(out), dateFormat: fmt,
      newCustomers: [...new Set(out.filter(r => r.newCustomer && r.action !== 'error').map(r => r.newCustomer))] };
  };

  /** Writes the checked rows (adds and updates; errors are left out). Returns { importId, added, updated, created }. */
  T.runOrderImport = async function (store, checked, def, d, source) {
    await store.ensureColumns('Orders', [REF_COL, 'List Price']);
    const L = await startLog(store);
    const rows = checked.rows.filter(r => r.action === 'add' || r.action === 'update');
    // 1. new customers, with the standard payment and currency terms
    const created = await createEntities(store, d, L, checked.newCustomers.filter(n => rows.some(r => r.newCustomer === n)), 'Customer', def.newCustomerType);
    // 2. orders
    const orderIds = d.Orders.rows.map(o => o.ID);
    const adds = [], updates = [];
    for (const r of rows) {
      const v = Object.assign({}, r.values);
      if (!v['Customer ID'] && r.newCustomer) v['Customer ID'] = created.get(r.newCustomer);
      if (r.action === 'add') {
        const id = T.nextId(orderIds, T.IDS.order.prefix, T.IDS.order.width); orderIds.push(id);
        const terms = termDefaults(d, v['Customer ID']);
        // kept in the customer's currency; a product priced in another gets its list price converted at today's rate
        const prod = d.Products.rows.find(p => p.ProductID === v['Product ID']) || {};
        const pc = prod.Currency || d.base, oc = terms.Currency || pc;
        const listPrice = oc !== pc && T.num(prod.SSP) !== null ? +(T.num(prod.SSP) * T.fxFactor(d.fx, pc, oc, d.base)).toFixed(2) : null;
        adds.push(Object.assign({
          ID: id, 'Order Freq': 'Lump-Sum', Repeats: 1, Description: null, Version: null, Currency: oc, 'List Price': listPrice, Discount: null,
          'Del Override': false, 'OR Del Date': null, 'Shipment Offset': 0, 'Returns Enabled': terms['Returns Enabled'], 'Returns Pct': terms['Returns Pct'],
          'Returns Days': terms['Returns Days'], 'Unit Fee': terms['Unit Fee'], 'Unit Fee Basis': terms['Unit Fee Basis'], 'Licence Fee': 0, 'Licence Basis': '%', 'Entry Status': 'Active'
        }, v));
        L.log('Orders', id, 'Added');
      } else {
        const before = d.Orders.rows.find(o => o.ID === r.id);
        updates.push({ key: r.id, values: r.changes });
        L.log('Orders', r.id, 'Updated', Object.fromEntries(Object.keys(r.changes).map(k => [k, before[k] ?? null])));
      }
    }
    if (adds.length) await store.addRows('Orders', adds);
    if (updates.length) await store.updateRows('Orders', 'ID', updates);
    return finishLog(store, L, 'Orders', source, adds.length, updates.length, created.size);
  };

  T.IMPORT_TARGETS.Orders = {
    label: 'Orders', area: 'orders', one: 'order', many: 'orders', fields: T.ORDER_IMPORT_FIELDS, refs: true,
    hint: 'QuickBooks Online: Reports › Sales by Customer Detail (or Sales by Product/Service Detail), set the dates, then Export › Export to CSV or Excel. A CSV can be chosen here; an Excel export can be opened and its cells selected.',
    guess: (headers, groups) => T.guessOrderMapping(headers, groups),
    load: T.loadOrderImportData, check: T.checkOrderImport, run: T.runOrderImport,
    fresh: d => { const actual = d.RevStatus.rows.find(r => r.RepType === 'Actual'); return { fixed: { Status: actual ? actual.Status : '', Version: '' }, createCustomers: false, newCustomerType: '', aliases: { customer: {}, product: {} } }; },
    unknownKinds: [{ kind: 'customer', title: 'Customers', idKey: 'EntityID', list: d => d.customers, create: def => def.createCustomers && 'Create as a new customer' },
      { kind: 'product', title: 'Products', idKey: 'ProductID', list: d => d.Products.rows.filter(p => p.Status !== 'Deleted') }],
    columns: [['Date', r => (r.values ? T.formatDate(r.values['Order Date']) : '')], ['Customer', r => r.customerName || ''], ['Product', r => r.productName || ''],
      ['Qty', r => (r.values ? String(r.values.Quantity ?? '') : '')], ['Price', r => (r.values && r.values['OR Sell Price'] !== null ? T.formatMoney(r.values['OR Sell Price']) : 'List price')], ['Reference', r => r.ref || '']],
    stats: (c, def) => [['New orders', c.counts.add], ['Updates', c.counts.update], ['Already up to date', c.counts.same], ['Problems', c.counts.error, true],
      c.newCustomers.length && def.createCustomers ? ['New customers', c.newCustomers.length] : null,
      ['Value', T.formatMoney(c.rows.filter(r => r.action === 'add' || r.action === 'update').reduce((s, r) => s + (r.amount || 0), 0), 0)]],
    badge: r => (r.values && r.values.Type === 'Return' && r.action !== 'error' ? 'Return · ' : ''),
    created: c => (c.newCustomers.length ? ` and create ${c.newCustomers.length} customer${c.newCustomers.length > 1 ? 's' : ''}` : '')
  };

  // ----------------------------------------------------------------------- customers and suppliers
  T.ENTITY_IMPORT_FIELDS = [
    { k: 'name', label: 'Name', required: true, guess: ['customer', 'vendor', 'supplier', 'name', 'display name', 'display name as', 'customer full name', 'vendor name', 'customer name', 'supplier name', 'company name', 'company', 'full name'] },
    { k: 'relationship', label: 'Customer or supplier', guess: ['relationship', 'customer or supplier', 'customer/supplier'], hint: 'Only when the file has both; otherwise choose below' },
    { k: 'type', label: 'Type', guess: ['customer type', 'vendor type', 'supplier type', 'type', 'category'], hint: 'Matched to Antic’s customer and supplier types' },
    { k: 'status', label: 'Status', guess: ['status'] },
    { k: 'terms', label: 'Payment terms', guess: ['terms', 'payment terms', 'payment term'], hint: 'e.g. Net 30, Due on receipt' },
    { k: 'currency', label: 'Currency', guess: ['currency', 'currency code'] },
    { k: 'vat', label: 'VAT registered', guess: ['vat registered', 'vat status', 'vat number', 'vat no', 'vat no.', 'vat registration no', 'vat registration no.', 'vat registration number', 'tax reg no.', 'tax registration number'], hint: 'Yes, No or Overseas; a VAT number counts as Yes' },
    { k: 'vatRate', label: 'VAT rate', guess: ['vat rate', 'vat %', 'tax rate'], hint: 'Only if it differs from the business’s default' }
  ];
  /** A VAT status from a file: Yes, No, Overseas, or a VAT number (Yes); null = blank; undefined = not understood */
  T.importVatStatus = function (v) {
    const s = text(v).toLowerCase();
    if (!s) return null;
    if (/^(overseas|non[- ]?uk|foreign|export|outside)/.test(s)) return 'Overseas';
    if (/^(no|n|false|not registered|unregistered|none|exempt)$/.test(s)) return 'No';
    if (/^(yes|y|true|registered)$/.test(s) || /^(gb|xi)?[\s-]*\d[\d\s-]{8,}$/.test(s)) return 'Yes';
    return undefined;
  };
  T.loadEntityImportData = async function (store) {
    await T.ensureVat(store);
    const d = await store.loadTables(['Entities', 'EntityTypes', 'EntityStatus', 'CommercialTerms', 'TermParameters', 'TermTypes', 'EntityContracts', 'Fx']);
    // the term type from its ID (the TermType column is a formula, not yet worked out for a row just added)
    const typeName = new Map(d.TermTypes.rows.map(t => [t.TermTypeID, t.TermType]));
    for (const t of d.CommercialTerms.rows) if (!t.TermType) t.TermType = typeName.get(t.TermTypeID) || null;
    d.entityByKey = new Map(d.Entities.rows.map(e => [`${e.Relationship}|${norm(e.Name)}`, e]));
    d.termById = T.byKey(d.CommercialTerms.rows, 'TermID');
    d.typeByKey = new Map(d.EntityTypes.rows.map(t => [`${t.Relationship}|${norm(t.Type)}`, t]));
    d.typeById = T.byKey(d.EntityTypes.rows, 'TypeID');
    const paramsOf = id => d.TermParameters.rows.filter(p => p.TermID === id);
    d.paymentTermByDays = new Map(); d.currencyTermByCode = new Map();
    for (const t of d.CommercialTerms.rows) {
      if (t.TermType === 'Payment') { const p = paramsOf(t.TermID).find(x => x.ParameterName === 'Days to pay'); if (p && T.num(p.ParameterValue) !== null && !d.paymentTermByDays.has(T.num(p.ParameterValue))) d.paymentTermByDays.set(T.num(p.ParameterValue), t); }
      if (t.TermType === 'Currency') { const p = paramsOf(t.TermID).find(x => x.ParameterName === 'Currency'); if (p && !d.currencyTermByCode.has(String(p.ParameterValue))) d.currencyTermByCode.set(String(p.ParameterValue), t); }
    }
    d.linksByEntity = new Map();
    for (const l of d.EntityContracts.rows) { if (!d.linksByEntity.has(l.EntityID)) d.linksByEntity.set(l.EntityID, []); d.linksByEntity.get(l.EntityID).push(l); }
    return d;
  };
  /** Days from payment terms text: "Net 30" -> 30, "Due on receipt" -> 0, "30 days" -> 30 */
  T.termsDays = function (v) {
    if (typeof v === 'number') return v;
    const s = text(v).toLowerCase();
    if (!s) return null;
    if (/receipt|immediate|cash|on delivery|cod\b|prepaid|in advance/.test(s)) return 0;
    const m = s.match(/(\d{1,3})/);
    return m ? +m[1] : null;
  };

  T.checkEntityImport = function (records, def, d) {
    const get = getter(def.map || {});
    const fixed = def.fixed || {}, aliases = def.aliases || {};
    const unknown = { type: new Map() };
    const seen = new Map(), out = [], newTerms = new Map();
    const typeById = id => d.typeById.get(id);
    const typesOf = {};
    for (const rel of ['Customer', 'Supplier']) typesOf[rel] = new Map(d.EntityTypes.rows.filter(t => t.Relationship === rel).map(t => [norm(t.Type), t]));
    for (const rec of records) {
      const msgs = [], notes = [];
      const row = { line: rec._line, messages: msgs, notes, action: 'add' };
      const name = text(get(rec, 'name')).slice(0, 120);
      if (!name) { row.action = 'skip'; msgs.push('No name'); out.push(row); continue; }
      row.name = name;
      // customer or supplier
      let rel = fixed.Relationship || '';
      if (!rel) {
        const r = text(get(rec, 'relationship'));
        rel = /supp|vend/i.test(r) ? 'Supplier' : (/cust|client/i.test(r) ? 'Customer' : '');
        if (!rel) msgs.push(r ? `“${r}” isn’t customer or supplier` : 'Customer or supplier not given');
      }
      row.relationship = rel;
      const key = `${rel}|${norm(name)}`;
      if (seen.has(key)) { msgs.push(`Also on line ${seen.get(key)}`); }
      seen.set(key, rec._line);
      const existing = rel ? d.entityByKey.get(key) : null;
      // type: the column's text matched to a type (or a saved match), else the default for new ones
      let typeId = null;
      const typeText = text(get(rec, 'type'));
      if (typeText && rel) {
        const t = lookup(typesOf[rel], aliases.type, typeText, typeById);
        if (t && t.Relationship === rel) typeId = t.TypeID;
        else { unknown.type.set(norm(typeText), typeText); notes.push(`Type “${typeText}” not matched`); }
      }
      if (!typeId && !existing) typeId = rel === 'Supplier' ? fixed.SupplierType : fixed.CustomerType;
      if (!existing && rel && !typeId) msgs.push(`Choose a type for new ${rel.toLowerCase()}s`);
      row.typeName = typeId ? (typeById(typeId) || {}).Type : (existing ? existing.Type || '' : '');
      // status
      let status = null;
      const st = text(get(rec, 'status'));
      if (st) { const hit = d.EntityStatus.rows.find(s => norm(s.Status) === norm(st)); if (hit) status = hit.Status; else notes.push(`Status “${st}” isn’t an Antic status - left out`); }
      if (!status && !existing && fixed.Status) status = fixed.Status;
      // terms: payment days and currency, each matched to a term (or one to create)
      const terms = {};
      const termsRaw = get(rec, 'terms');
      if (filled(termsRaw)) {
        const days = T.termsDays(termsRaw);
        if (days === null) notes.push(`Terms “${text(termsRaw)}” not understood - left as they are`);
        else if (d.paymentTermByDays.has(days)) terms.Payment = d.paymentTermByDays.get(days).TermID;
        else if (def.createTerms) { terms.Payment = `new:pay:${days}`; newTerms.set(terms.Payment, { type: 'Payment', days }); }
        else notes.push(`No ${days}-day payment term in Antic - left as they are`);
      }
      const curRaw = get(rec, 'currency');
      if (filled(curRaw)) {
        const cur = fxCurrency(d, curRaw);
        if (!cur) msgs.push(`Currency ${text(curRaw)} is not in the Fx table`);
        else if (d.currencyTermByCode.has(cur)) terms.Currency = d.currencyTermByCode.get(cur).TermID;
        else if (def.createTerms) { terms.Currency = `new:cur:${cur}`; newTerms.set(terms.Currency, { type: 'Currency', cur }); }
        else notes.push(`No ${cur} trading currency term - left as it is`);
      }
      row.terms = terms;
      row.termText = [terms.Payment ? (newTerms.get(terms.Payment) ? `${newTerms.get(terms.Payment).days} days (new term)` : d.termById.get(terms.Payment).Name) : '',
        terms.Currency ? (newTerms.get(terms.Currency) ? `${newTerms.get(terms.Currency).cur} (new term)` : d.termById.get(terms.Currency).Name) : ''].filter(Boolean).join(' · ');
      row.values = { Name: name, Relationship: rel, TypeID: typeId, Status: status };
      // VAT status and rate (blank cells leave them alone)
      const vat = T.importVatStatus(get(rec, 'vat')), rateRaw = get(rec, 'vatRate');
      if (vat === undefined) msgs.push(`VAT registered “${text(get(rec, 'vat'))}”: use Yes, No, Overseas or a VAT number`);
      else if (vat) row.values.VATRegistered = vat;
      if (filled(rateRaw)) { const r = importPct(rateRaw); if (r === null || r < 0 || r > 1) msgs.push(`VAT rate “${text(rateRaw)}” is not a percentage`); else row.values.VATRate = r; }
      if (msgs.length) { row.action = 'error'; out.push(row); continue; }
      if (existing) {
        row.id = existing.EntityID;
        const changes = {};
        if (typeId && !same(existing.TypeID, typeId)) changes.TypeID = typeId;
        if (status && !same(existing.Status, status)) changes.Status = status;
        if (row.values.VATRegistered && T.vatStatus(existing.VATRegistered) !== row.values.VATRegistered) changes.VATRegistered = row.values.VATRegistered;
        if (row.values.VATRate !== undefined && !same(existing.VATRate, row.values.VATRate)) changes.VATRate = row.values.VATRate;
        if (existing.Name !== name) changes.Name = name;   // same name, different spacing or capitals
        // a term replaces the entity's term of the same type
        const links = d.linksByEntity.get(existing.EntityID) || [];
        const swaps = [];
        for (const [type, termId] of Object.entries(terms)) {
          const old = links.filter(l => (d.termById.get(l.TermID) || {}).TermType === type);
          if (old.length === 1 && old[0].TermID === termId) continue;
          swaps.push({ type, termId, remove: old });
        }
        row.changes = changes; row.swaps = swaps;
        row.action = Object.keys(changes).length || swaps.length ? 'update' : 'same';
        if (swaps.length) notes.push('Terms: ' + swaps.map(s => s.type.toLowerCase()).join(', '));
      } else notes.push(`New ${rel.toLowerCase()}`);
      out.push(row);
    }
    const used = new Set(out.filter(r => r.action === 'add' || r.action === 'update').flatMap(r => Object.values(r.terms || {})));
    return { rows: out, counts: countActions(out), unknown: { type: [...unknown.type.values()] },
      newTerms: [...newTerms.entries()].filter(([k]) => used.has(k)).map(([k, v]) => Object.assign({ key: k }, v)) };
  };

  T.runEntityImport = async function (store, checked, def, d, source) {
    const L = await startLog(store);
    const rows = checked.rows.filter(r => r.action === 'add' || r.action === 'update');
    // 1. new payment and currency terms
    const termIds = d.CommercialTerms.rows.map(t => t.TermID), paramIds = d.TermParameters.rows.map(p => p.TermParamID);
    const typeId = name => (d.TermTypes.rows.find(t => t.TermType === name) || {}).TermTypeID || null;
    const made = new Map(), terms = [], params = [];
    for (const t of checked.newTerms) {
      const id = T.nextId(termIds, T.IDS.term.prefix, T.IDS.term.width); termIds.push(id);
      const pid = T.nextId(paramIds, T.IDS.termParam.prefix, T.IDS.termParam.width); paramIds.push(pid);
      if (t.type === 'Payment') {
        terms.push({ TermID: id, TermTypeID: typeId('Payment'), AppliesTo: 'All', Name: `Payment Terms - ${t.days} days`, Description: 'Period after delivery date that invoice is settled' });
        params.push({ TermParamID: pid, TermID: id, ParameterName: 'Days to pay', ParameterValue: t.days, Unit: 'days' });
      } else {
        terms.push({ TermID: id, TermTypeID: typeId('Currency'), AppliesTo: 'All', Name: `Trading currency - ${t.cur}`, Description: null });
        params.push({ TermParamID: pid, TermID: id, ParameterName: 'Currency', ParameterValue: t.cur, Unit: 'text' });
      }
      made.set(t.key, id);
      L.log('CommercialTerms', id, 'Added'); L.log('TermParameters', pid, 'Added');
    }
    if (terms.length) { await store.addRows('CommercialTerms', terms); await store.addRows('TermParameters', params); }
    const termOf = k => made.get(k) || k;
    // 2. customers and suppliers
    const ids = d.Entities.rows.map(e => e.EntityID), cids = d.EntityContracts.rows.map(r => r.ContractTermID);
    const nextContract = () => { const c = T.nextId(cids, T.IDS.contractTerm.prefix, T.IDS.contractTerm.width); cids.push(c); return c; };
    const adds = [], updates = [], contracts = [], dropped = [];
    for (const r of rows) {
      if (r.action === 'add') {
        const fmt = r.relationship === 'Supplier' ? T.IDS.supplier : T.IDS.customer;
        const id = T.nextId(ids, fmt.prefix, fmt.width); ids.push(id);
        adds.push(Object.assign({ EntityID: id }, r.values));
        L.log('Entities', id, 'Added');
        // the file's terms, and the standard ones for any type it doesn't give
        const given = Object.entries(r.terms).map(([type, k]) => [type, termOf(k)]);
        const std = standardTerms(d).filter(t => !given.some(([type]) => type === (d.termById.get(t) || {}).TermType));
        for (const t of given.map(g => g[1]).concat(std)) { const c = nextContract(); contracts.push({ ContractTermID: c, EntityID: id, TermID: t }); L.log('EntityContracts', c, 'Added'); }
      } else {
        const before = d.Entities.rows.find(e => e.EntityID === r.id);
        if (Object.keys(r.changes).length) {
          updates.push({ key: r.id, values: r.changes });
          L.log('Entities', r.id, 'Updated', Object.fromEntries(Object.keys(r.changes).map(k => [k, before[k] ?? null])));
        }
        for (const s of r.swaps) {
          for (const old of s.remove) { dropped.push(old.ContractTermID); L.log('EntityContracts', old.ContractTermID, 'Removed', { ContractTermID: old.ContractTermID, EntityID: old.EntityID, TermID: old.TermID }); }
          const c = nextContract(); contracts.push({ ContractTermID: c, EntityID: r.id, TermID: termOf(s.termId) }); L.log('EntityContracts', c, 'Added');
        }
      }
    }
    if (adds.length) await store.addRows('Entities', adds);
    if (updates.length) await store.updateRows('Entities', 'EntityID', updates);
    if (dropped.length) await store.deleteRows('EntityContracts', 'ContractTermID', dropped);
    if (contracts.length) await store.addRows('EntityContracts', contracts);
    return finishLog(store, L, 'Entities', source, adds.length, rows.filter(r => r.action === 'update').length, terms.length);
  };

  T.IMPORT_TARGETS.Entities = {
    label: 'Customers and suppliers', area: 'entities', one: 'customer or supplier', many: 'customers and suppliers', fields: T.ENTITY_IMPORT_FIELDS,
    hint: 'QuickBooks Online: Reports › Customer Contact List (or Vendor Contact List); add the Terms and Currency columns with Customise if you want them, then Export › Export to CSV or Excel. Existing names are updated rather than added twice.',
    guess: headers => T.guessMapping(T.ENTITY_IMPORT_FIELDS, headers),
    load: T.loadEntityImportData, check: T.checkEntityImport, run: T.runEntityImport,
    fresh: d => {
      const first = rel => (d.EntityTypes.rows.find(t => t.Relationship === rel) || {}).TypeID || '';
      return { fixed: { Relationship: 'Customer', CustomerType: first('Customer'), SupplierType: first('Supplier'), Status: '' }, createTerms: T.can ? T.can('terms', 'Edit') : true, aliases: { type: {} } };
    },
    unknownKinds: [{ kind: 'type', title: 'Types', idKey: 'TypeID', list: d => d.EntityTypes.rows.map(t => Object.assign({}, t, { Name: `${t.Type} (${String(t.Relationship).toLowerCase()})` })), none: 'Use the default type' }],
    columns: [['Name', r => r.name || ''], ['Is', r => r.relationship || ''], ['Type', r => r.typeName || ''], ['Terms', r => r.termText || '']],
    stats: c => [['New', c.counts.add], ['Updates', c.counts.update], ['Already up to date', c.counts.same], ['Problems', c.counts.error, true], c.newTerms.length ? ['New terms', c.newTerms.length] : null],
    created: c => (c.newTerms.length ? ` and create ${c.newTerms.length} commercial term${c.newTerms.length > 1 ? 's' : ''}` : '')
  };

  // ----------------------------------------------------------------------- products
  T.PRODUCT_IMPORT_FIELDS = [
    { k: 'name', label: 'Product name', required: true, guess: ['product/service', 'product/service name', 'product/service full name', 'name', 'product', 'product name', 'item', 'item name'] },
    { k: 'sku', label: 'SKU', guess: ['sku', 'product sku', 'item sku', 'product code', 'item code', 'code'], hint: 'Matched first; otherwise by name' },
    { k: 'description', label: 'Description', guess: ['sales description', 'description', 'memo/description', 'product description'] },
    { k: 'price', label: 'Sell price', guess: ['sales price/rate', 'sales price', 'price', 'rate', 'unit price', 'sell price'], hint: 'With the cost, sets the margin' },
    { k: 'cost', label: 'Unit cost', guess: ['purchase cost', 'cost', 'unit cost', 'cost price', 'buy price'], hint: 'Becomes the product’s supplier cost' },
    { k: 'margin', label: 'Margin %', guess: ['margin', 'margin %', 'gross margin'] },
    { k: 'stock', label: 'Opening stock', guess: ['quantity on hand', 'qty on hand', 'stock', 'opening stock', 'on hand'] },
    { k: 'supplier', label: 'Supplier', guess: ['preferred vendor', 'vendor', 'supplier', 'preferred supplier'] },
    { k: 'currency', label: 'Cost currency', guess: ['currency', 'purchase currency'] },
    { k: 'leadTime', label: 'Lead time (days)', guess: ['lead time', 'lead time days', 'lead days'] }
  ];
  T.loadProductImportData = async function (store) {
    try { await store.ensureColumns('Products', ['SKU', 'Currency']); } catch (e) { console.warn('SKU or Currency column not added', e); }
    try { await T.ensureStockTables(store); } catch (e) { console.warn('Stock tables not added', e); }   // price breaks (SourcePrices)
    const d = await store.loadTables(['Products', 'ProductElements', 'Elements', 'ElementSources', 'ElementTypes', 'Entities', 'EntityContracts', 'CommercialTerms', 'TxStatus', 'Fx', 'AppliedFx', 'EntityTypes']);
    try { d.SourcePrices = (await store.loadTables(['SourcePrices'])).SourcePrices; } catch (e) { d.SourcePrices = null; }
    d.productByName = new Map();
    for (const p of d.Products.rows) if (p.Status !== 'Deleted') { d.productByName.set(norm(p.Name), p); }
    d.productBySku = new Map(d.Products.rows.filter(p => p.SKU).map(p => [T.normSku(p.SKU), p]));
    d.suppliers = d.Entities.rows.filter(e => e.Relationship === 'Supplier');
    d.supplierByName = new Map(d.suppliers.map(s => [norm(s.Name), s]));
    d.base = (await store.readValues(['ReportingCurrency'])).ReportingCurrency || 'GBP';
    d.rate = cur => { const r = d.AppliedFx.rows.find(x => x.Curr === cur); const n = r ? T.num(r.RatetoGBP) : null; return n === null ? 1 : n; };
    return d;
  };

  T.checkProductImport = function (records, def, d) {
    const get = getter(def.map || {});
    const fixed = def.fixed || {}, aliases = def.aliases || {};
    const entityById = T.byKey(d.Entities.rows, 'EntityID');
    const unknown = { supplier: new Map() };
    const seen = new Map(), seenSku = new Map(), out = [];
    for (const rec of records) {
      const msgs = [], notes = [];
      const row = { line: rec._line, messages: msgs, notes, action: 'add' };
      const name = text(get(rec, 'name')).slice(0, 120);
      if (!name) { row.action = 'skip'; msgs.push('No name'); out.push(row); continue; }
      row.name = name;
      if (seen.has(norm(name))) msgs.push(`Also on line ${seen.get(norm(name))}`);
      seen.set(norm(name), rec._line);
      const sku = T.normSku(get(rec, 'sku'));
      row.sku = sku;
      if (sku) {
        const bad = T.skuProblem(sku);
        if (bad) msgs.push(`SKU “${sku}”: ${bad.toLowerCase()}`);
        if (seenSku.has(sku)) msgs.push(`SKU ${sku} is also on line ${seenSku.get(sku)}`);
        seenSku.set(sku, rec._line);
      }
      // an SKU already in the workbook says which product this is; otherwise the name does
      const bySku = sku ? d.productBySku.get(sku) : null;
      const existing = (bySku && bySku.Status !== 'Deleted' ? bySku : null) || d.productByName.get(norm(name));
      if (bySku && existing && bySku !== existing) msgs.push(`SKU ${sku} already belongs to ${bySku.Name}`);
      else if (bySku && !existing) msgs.push(`SKU ${sku} belongs to a deleted product`);
      else if (existing && existing === bySku) {
        const sameName = d.productByName.get(norm(name));
        if (sameName && sameName !== existing) msgs.push(`The name is already used by ${sameName.SKU || sameName.ProductID}`);
      }
      const num = (k, label) => { const raw = get(rec, k); if (!filled(raw)) return null; const n = T.importNumber(raw); if (n === null) msgs.push(`${label} “${raw}” is not a number`); return n; };
      const price = num('price', 'Price'), cost = num('cost', 'Cost'), stock = num('stock', 'Opening stock'), lead = num('leadTime', 'Lead time');
      let margin = null;
      if (filled(get(rec, 'margin'))) { margin = importPct(get(rec, 'margin')); if (margin === null) msgs.push(`Margin “${get(rec, 'margin')}” is not a percentage`); }
      const curRaw = get(rec, 'currency');
      const cur = filled(curRaw) ? fxCurrency(d, curRaw) : (fixed.Currency || d.base);
      if (filled(curRaw) && !cur) msgs.push(`Currency ${text(curRaw)} is not in the Fx table`);
      // supplier
      const supName = text(get(rec, 'supplier'));
      let supplier = null;
      if (supName) {
        supplier = lookup(d.supplierByName, aliases.supplier, supName, id => entityById.get(id));
        if (!supplier) { unknown.supplier.set(norm(supName), supName); if (def.createSuppliers) { row.newSupplier = supName; notes.push('New supplier'); } else notes.push(`Supplier “${supName}” not found - left blank`); }
      }
      row.supplierName = supName;
      // cost: a product made of one element with one source gets that source's cost; a new product gets both
      const lines = existing ? d.ProductElements.rows.filter(l => l.ProductID === existing.ProductID) : [];
      const sources = lines.length === 1 ? d.ElementSources.rows.filter(s => s.ElementID === lines[0].ElementID) : [];
      // a new product takes the file's currency; an existing one keeps its own (the cost is converted to compare with the price)
      const prodCur = existing ? (existing.Currency || d.base) : (cur || d.base);
      const costGBP = cost !== null ? cost * d.rate(cur || d.base) / d.rate(prodCur) : (existing ? T.num(existing.BaseCost) : null);
      if (margin === null && price !== null) {
        if (costGBP !== null && price > 0) { margin = 1 - costGBP / price; if (margin < 0) notes.push('Sells below cost'); }
        else if (price !== null && cost === null && !existing) notes.push('No cost, so the price can’t set the margin');
      }
      if (margin !== null) { margin = +margin.toFixed(8); if (margin >= 1) msgs.push('Margin must be under 100%'); }
      if (margin === null && !existing) margin = T.num(fixed.Margin) !== null ? T.num(fixed.Margin) / 100 : null;
      if (!existing && margin === null) msgs.push('No margin: give a margin, a price and cost, or a default margin');
      if (cost !== null && !fixed.ElementType && (!existing || !lines.length)) msgs.push('Choose an element type for the cost');
      row.values = { Name: name, Margin: margin, OpeningStock: stock, Status: fixed.Status || 'Active' };
      if (!existing) row.values.Currency = prodCur;
      if (sku) row.values.SKU = sku;
      else if (!existing) notes.push('No SKU yet (assign one on the Products screen)');
      if (def.map.description) row.values.Description = text(get(rec, 'description')).slice(0, 250) || null;
      row.price = price; row.cost = cost; row.currency = cur || d.base; row.lead = lead; row.margin = margin; row.supplier = supplier;
      if (msgs.length) { row.action = 'error'; out.push(row); continue; }
      if (existing) {
        row.id = existing.ProductID;
        const changes = {};
        for (const k of ['SKU', 'Name', 'Margin', 'OpeningStock', 'Description']) if (k in row.values && row.values[k] !== null && !same(existing[k], row.values[k])) changes[k] = row.values[k];
        row.changes = changes;
        // the cost
        if (cost !== null) {
          if (!lines.length) row.build = true;
          else if (sources.length === 1) {
            const s = sources[0], sc = {};
            if (!same(s.CostQ1, cost)) sc.CostQ1 = cost;
            if (!same(s.Currency, row.currency)) sc.Currency = row.currency;
            if (supplier && !same(s.SupplierID, supplier.EntityID)) sc.SupplierID = supplier.EntityID;
            if (lead !== null && !same(s.LeadTime, lead)) sc.LeadTime = lead;
            if (Object.keys(sc).length) row.sourceChanges = { id: s.SourceID, values: sc };
          } else notes.push('Cost not changed: this product is built from several elements or sources');
        }
        row.action = Object.keys(changes).length || row.build || row.sourceChanges ? 'update' : 'same';
      } else { row.build = cost !== null; notes.push(cost !== null ? 'New product with its cost' : 'New product, no cost yet (add its elements)'); }
      out.push(row);
    }
    return { rows: out, counts: countActions(out), unknown: { supplier: [...unknown.supplier.values()] },
      newSuppliers: [...new Set(out.filter(r => r.newSupplier && (r.action === 'add' || r.action === 'update')).map(r => r.newSupplier))] };
  };

  T.runProductImport = async function (store, checked, def, d, source) {
    const L = await startLog(store);
    const rows = checked.rows.filter(r => r.action === 'add' || r.action === 'update');
    const created = await createEntities(store, d, L, checked.newSuppliers, 'Supplier', def.newSupplierType);
    const pids = d.Products.rows.map(p => p.ProductID), eids = d.Elements.rows.map(e => e.ElementID), sids = d.ElementSources.rows.map(s => s.SourceID), lids = d.ProductElements.rows.map(l => l.ProductElementID);
    const next = (list, fmt) => { const id = T.nextId(list, fmt.prefix, fmt.width); list.push(id); return id; };
    const adds = [], updates = [], elements = [], sources = [], links = [], srcUpdates = [], priceAdds = [], priceUpdates = [];
    const priceIds = d.SourcePrices ? d.SourcePrices.rows.map(p => p.PriceID) : [];
    for (const r of rows) {
      let pid = r.id;
      if (r.action === 'add') {
        pid = next(pids, T.IDS.product);
        adds.push(Object.assign({ ProductID: pid, Description: null }, r.values, { OpeningStock: r.values.OpeningStock ?? 0 }));
        L.log('Products', pid, 'Added');
      } else if (Object.keys(r.changes).length) {
        const before = d.Products.rows.find(p => p.ProductID === pid);
        updates.push({ key: pid, values: r.changes });
        L.log('Products', pid, 'Updated', Object.fromEntries(Object.keys(r.changes).map(k => [k, before[k] ?? null])));
      }
      if (r.build) {   // one element named after the product, one supplier source at the cost, used once per product
        const eid = next(eids, T.IDS.element), sid = next(sids, T.IDS.source), lid = next(lids, T.IDS.productElement);
        const supplierId = r.supplier ? r.supplier.EntityID : (r.newSupplier ? created.get(r.newSupplier) : null);
        elements.push({ ElementID: eid, Type: def.fixed.ElementType, Name: r.name, Description: null, Status: 'Active' });
        sources.push({ SourceID: sid, ElementID: eid, SupplierID: supplierId, LeadTime: r.lead ?? 0, Currency: r.currency, Q1: 1, CostQ1: r.cost, Q2: null, CostQ2: null, Q3: null, CostQ3: null, Status: 'Active' });
        links.push({ ProductElementID: lid, ProductID: pid, ElementID: eid, QtyPerProduct: 1 });
        L.log('Elements', eid, 'Added'); L.log('ElementSources', sid, 'Added'); L.log('ProductElements', lid, 'Added');
        if (d.SourcePrices) {   // its one price break
          const pbid = next(priceIds, T.IDS.sourcePrice);
          priceAdds.push({ PriceID: pbid, SourceID: sid, MinQty: 1, Cost: r.cost });
          L.log('SourcePrices', pbid, 'Added');
        }
      }
      if (r.sourceChanges) {
        const before = d.ElementSources.rows.find(s => s.SourceID === r.sourceChanges.id);
        const v = Object.assign({}, r.sourceChanges.values);
        if (r.newSupplier && !v.SupplierID) v.SupplierID = created.get(r.newSupplier);
        srcUpdates.push({ key: r.sourceChanges.id, values: v });
        L.log('ElementSources', r.sourceChanges.id, 'Updated', Object.fromEntries(Object.keys(v).map(k => [k, before[k] ?? null])));
        // the new cost is the source's first (smallest quantity) price break
        if ('CostQ1' in v && d.SourcePrices) {
          const first = d.SourcePrices.rows.filter(p => p.SourceID === r.sourceChanges.id).sort((a, b) => (T.num(a.MinQty) || 0) - (T.num(b.MinQty) || 0))[0];
          if (first) { priceUpdates.push({ key: first.PriceID, values: { Cost: v.CostQ1 } }); L.log('SourcePrices', first.PriceID, 'Updated', { Cost: first.Cost ?? null }); }
          else { const pbid = next(priceIds, T.IDS.sourcePrice); priceAdds.push({ PriceID: pbid, SourceID: r.sourceChanges.id, MinQty: T.num(before.Q1) || 1, Cost: v.CostQ1 }); L.log('SourcePrices', pbid, 'Added'); }
        }
      }
    }
    if (adds.length) await store.addRows('Products', adds);
    if (updates.length) await store.updateRows('Products', 'ProductID', updates);
    if (elements.length) { await store.addRows('Elements', elements); await store.addRows('ElementSources', sources); await store.addRows('ProductElements', links); }
    if (srcUpdates.length) await store.updateRows('ElementSources', 'SourceID', srcUpdates);
    if (priceAdds.length) await store.addRows('SourcePrices', priceAdds);
    if (priceUpdates.length) await store.updateRows('SourcePrices', 'PriceID', priceUpdates);
    return finishLog(store, L, 'Products', source, adds.length, rows.filter(r => r.action === 'update').length, created.size);
  };

  T.IMPORT_TARGETS.Products = {
    label: 'Products', area: 'products', one: 'product', many: 'products', fields: T.PRODUCT_IMPORT_FIELDS,
    hint: 'QuickBooks Online: Sales › Products and services, then Export to Excel (the icon above the list). A product with a cost gets one element and supplier source at that cost; its sell price comes from the margin. Existing names are updated.',
    guess: headers => T.guessMapping(T.PRODUCT_IMPORT_FIELDS, headers),
    load: T.loadProductImportData, check: T.checkProductImport, run: T.runProductImport,
    fresh: d => ({ fixed: { Margin: '50', ElementType: (d.ElementTypes.rows[0] || {}).Type || '', Currency: d.base || 'GBP', Status: 'Active' }, createSuppliers: false,
      newSupplierType: (d.EntityTypes.rows.find(t => t.Relationship === 'Supplier') || {}).TypeID || '', aliases: { supplier: {} } }),
    unknownKinds: [{ kind: 'supplier', title: 'Suppliers', idKey: 'EntityID', list: d => d.suppliers, create: def => (def.createSuppliers ? 'Create as a new supplier' : 'Leave blank'), none: 'Leave blank' }],
    columns: [['SKU', r => r.sku || ''], ['Product', r => r.name || ''], ['Margin', r => (r.margin !== null && r.margin !== undefined ? (r.margin * 100).toFixed(1) + '%' : '')],
      ['Cost', r => (r.cost !== null && r.cost !== undefined ? `${T.formatMoney(r.cost, 2).replace('£', '')} ${r.currency}` : '')], ['Supplier', r => r.supplierName || '']],
    stats: c => [['New products', c.counts.add], ['Updates', c.counts.update], ['Already up to date', c.counts.same], ['Problems', c.counts.error, true], c.newSuppliers.length ? ['New suppliers', c.newSuppliers.length] : null],
    created: c => (c.newSuppliers.length ? ` and create ${c.newSuppliers.length} supplier${c.newSuppliers.length > 1 ? 's' : ''}` : '')
  };

  // ======================================================================= log, undo and saved mappings
  /** The import log, newest first */
  T.loadImportLog = async function (store) {
    await T.ensureImportTables(store);
    const t = await store.loadTables(['Imports', 'ImportMaps']);
    return {
      imports: t.Imports.rows.filter(r => r.ImportID).sort((a, b) => String(b.ImportID).localeCompare(String(a.ImportID))),
      maps: t.ImportMaps.rows.filter(r => r.MapID).map(r => { let def = null; try { def = JSON.parse(r.Definition); } catch (e) { /* broken */ } return { id: r.MapID, name: r.Name, target: r.Target || 'Orders', def }; }).filter(m => m.def)
    };
  };

  // key column of each table an import can change, in the order rows are removed (dependants first)
  const UNDO_KEYS = [['Orders', 'ID'], ['Overheads', 'OverheadID'], ['Employees', 'EmployeeID'], ['Funding', 'FundingID'], ['StockPurchases', 'PurchaseID'],
    ['ProductElements', 'ProductElementID'], ['SourcePrices', 'PriceID'], ['ElementSources', 'SourceID'], ['OpeningStock', 'OpeningID'],
    ['Elements', 'ElementID'], ['ElementTypes', 'Type'], ['Products', 'ProductID'], ['Accounts', 'AccountID'], ['AccountGroups', 'GroupID'],
    ['EntityContracts', 'ContractTermID'], ['DefaultTerms', 'DefaultTermID'], ['TermParameters', 'TermParamID'], ['CommercialTerms', 'TermID'], ['Entities', 'EntityID']];

  /** Reverses an import: removes the rows it added, puts back what it changed or removed. Customers, suppliers and
   *  terms it created are kept if something else now uses them. */
  T.undoImport = async function (store, importId) {
    const t0 = await store.loadTables(['ImportChanges']);
    const mine = t0.ImportChanges.rows.filter(c => c.ImportID === importId);
    const tables = [...new Set(mine.map(c => c.TableName))];
    // what the checks below need, besides the tables changed
    const need = new Set(tables);
    if (need.has('Entities')) ['Orders', 'ElementSources', 'Overheads', 'EntityContracts'].forEach(n => need.add(n));
    if (need.has('CommercialTerms')) ['EntityContracts', 'DefaultTerms'].forEach(n => need.add(n));
    if (need.has('Accounts')) ['Overheads', 'Elements', 'ElementTypes'].forEach(n => need.add(n));
    if (need.has('AccountGroups')) need.add('Accounts');
    if (need.has('ElementSources')) need.add('StockPurchases');
    if (need.has('Elements')) ['ProductElements', 'ElementSources'].forEach(n => need.add(n));
    if (need.has('ElementTypes')) need.add('Elements');
    if (need.has('Products')) ['Orders', 'ProductElements'].forEach(n => need.add(n));
    const t = {};
    for (const n of need) { try { Object.assign(t, await store.loadTables([n])); } catch (e) { /* a table this workbook doesn't have */ } }
    const keyOf = Object.fromEntries(UNDO_KEYS);
    const exists = (table, id) => t[table] && t[table].rows.some(r => r[keyOf[table]] === id);
    const added = table => new Set(mine.filter(c => c.TableName === table && c.Action === 'Added' && exists(table, c.RecordID)).map(c => c.RecordID));
    const del = {};
    for (const [table] of UNDO_KEYS) del[table] = added(table);
    let kept = 0;
    // customers and suppliers: keep any still used by something this undo doesn't remove
    if (del.Entities.size) {
      for (const id of [...del.Entities]) {
        const used = (t.Orders && t.Orders.rows.some(o => o['Customer ID'] === id && !del.Orders.has(o.ID))) ||
          (t.ElementSources && t.ElementSources.rows.some(s => s.SupplierID === id && !del.ElementSources.has(s.SourceID))) ||
          (t.Overheads && t.Overheads.rows.some(o => o.SupplierID === id && !del.Overheads.has(o.OverheadID))) ||
          t.EntityContracts.rows.some(c => c.EntityID === id && !del.EntityContracts.has(c.ContractTermID));
        if (used) { del.Entities.delete(id); kept++; for (const c of t.EntityContracts.rows) if (c.EntityID === id) del.EntityContracts.delete(c.ContractTermID); }
      }
    }
    // terms: keep any a remaining contract uses (their parameters stay with them)
    if (del.CommercialTerms.size) {
      for (const id of [...del.CommercialTerms]) {
        if (t.EntityContracts.rows.some(c => c.TermID === id && !del.EntityContracts.has(c.ContractTermID)) ||
          (t.DefaultTerms && t.DefaultTerms.rows.some(c => c.TermID === id && !del.DefaultTerms.has(c.DefaultTermID)))) {
          del.CommercialTerms.delete(id); kept++;
          if (t.TermParameters) for (const p of t.TermParameters.rows) if (p.TermID === id) del.TermParameters.delete(p.TermParamID);
        }
      }
    }
    // products, elements and element types it added: keep any that something left behind still uses
    // (an order, a variant or a product line entered since; an element of a remaining type)
    const keepIf = (table, test) => { for (const id of [...del[table]]) if (test(id)) { del[table].delete(id); kept++; } };
    if (del.ElementSources.size) keepIf('ElementSources', id => t.StockPurchases && t.StockPurchases.rows.some(p => p.SourceID === id && !del.StockPurchases.has(p.PurchaseID)));
    if (del.Products.size) keepIf('Products', id => (t.Orders && t.Orders.rows.some(o => o['Product ID'] === id && !del.Orders.has(o.ID))) ||
      t.Products.rows.some(p => p.ParentID === id && !del.Products.has(p.ProductID)));
    for (const id of del.Products) for (const l of (t.ProductElements ? t.ProductElements.rows : [])) if (l.ProductID === id) del.ProductElements.add(l.ProductElementID);
    if (del.Elements.size) keepIf('Elements', id => (t.ProductElements && t.ProductElements.rows.some(l => l.ElementID === id && !del.ProductElements.has(l.ProductElementID))) ||
      (t.ElementSources && t.ElementSources.rows.some(s => s.ElementID === id && !del.ElementSources.has(s.SourceID))));
    if (del.ElementTypes.size) keepIf('ElementTypes', id => t.Elements && t.Elements.rows.some(e => e.Type === id && !del.Elements.has(e.ElementID)));
    const uses = (table, col, id, key) => t[table] && t[table].rows.some(r => r[col] === id && !del[table].has(r[key]));
    if (del.Accounts.size) keepIf('Accounts', id => uses('Overheads', 'AccountID', id, 'OverheadID') || uses('Elements', 'AccountID', id, 'ElementID') || uses('ElementTypes', 'AccountID', id, 'Type'));
    if (del.AccountGroups.size) keepIf('AccountGroups', id => uses('Accounts', 'GroupID', id, 'AccountID'));
    let removed = 0, restored = 0;
    for (const [table, key] of UNDO_KEYS) if (del[table].size) { await store.deleteRows(table, key, [...del[table]]); removed += del[table].size; }
    for (const [table, key] of UNDO_KEYS) {
      const ups = mine.filter(c => c.TableName === table && c.Action === 'Updated' && exists(table, c.RecordID)).map(c => ({ key: c.RecordID, values: JSON.parse(c.Before || '{}') }));
      if (ups.length) { await store.updateRows(table, key, ups); restored += ups.length; }
      const back = mine.filter(c => c.TableName === table && c.Action === 'Removed' && !exists(table, c.RecordID)).map(c => JSON.parse(c.Before || '{}'));
      if (back.length) { await store.addRows(table, back); restored += back.length; }
    }
    await store.updateRows('Imports', 'ImportID', [{ key: importId, values: { Status: 'Undone ' + nowText() } }]);
    return { removed, restored, kept };
  };

  T.saveImportMap = async function (store, maps, id, name, def) {
    const json = JSON.stringify(def);
    if (id) { await store.updateRows('ImportMaps', 'MapID', [{ key: id, values: { Name: name, Definition: json } }]); return id; }
    const nid = T.nextId(maps.map(m => m.id), T.IDS.importMap.prefix, T.IDS.importMap.width);
    await store.addRows('ImportMaps', [{ MapID: nid, Name: name, Target: def.target || 'Orders', Definition: json }]);
    return nid;
  };
  T.deleteImportMap = async function (store, id) { await store.deleteRows('ImportMaps', 'MapID', [id]); };

  /** The engine's helpers, for targets defined in other files (import-structure.js) */
  T._imp = { startLog, finishLog, createEntities, lookup, norm, same, importPct, fxCurrency, getter, text, filled, countActions, nowText, standardTerms };
})(window.T);

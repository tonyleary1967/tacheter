/* Antic add-in: importing whole product structures (docs/product-structure-import-proposal.md).
 * Suppliers, element types, elements, sources, price breaks, products (with variants), the bill of materials and
 * opening stock, from an import pack (one tab per table: an .xlsx file, several CSV files, or the Import sheets in
 * this workbook) or from one flat sheet (one row per product × element × supplier × price break).
 * The file uses people's own codes and names, never Antic's IDs. Records are matched (SKU, element code, names),
 * planned in load order, checked, costed and written as one import that can be undone. For a product or source in
 * the file, its bill of materials or price breaks are replaced by the file's, so a round trip (export, edit, import)
 * also removes lines. Variants: full element lists are reduced to the differences from the parent.
 * Uses the engine's helpers in import.js (T._imp). */
window.T = window.T || {};

(function (T) {
  'use strict';
  const filled = v => v !== null && v !== undefined && String(v).trim() !== '';
  const norm = s => String(s ?? '').trim().toLowerCase().replace(/\s+/g, ' ');
  const text = v => (filled(v) ? String(v).trim() : '');
  const codeKey = v => String(v ?? '').trim().toUpperCase().replace(/\s+/g, ' ');
  const looseKey = s => norm(s).replace(/[^a-z0-9]/g, '');
  const num = v => (T.importNumber ? T.importNumber(v) : (v === null || v === undefined || v === '' ? null : Number(v)));
  const yesNo = v => { const s = norm(v); if (!s) return null; if (['yes', 'y', 'true', '1', 'stocked', 'held'].includes(s)) return 'Yes'; if (['no', 'n', 'false', '0', 'not stocked'].includes(s)) return 'No'; return undefined; };
  const same = (a, b) => {
    if (!filled(a) && !filled(b)) return true;
    const na = Number(a), nb = Number(b);
    if (filled(a) && filled(b) && !isNaN(na) && !isNaN(nb)) return Math.abs(na - nb) < 1e-9;
    return String(a ?? '') === String(b ?? '');
  };
  const pctValue = v => {
    if (!filled(v)) return null;
    const pct = /%/.test(String(v));
    const n = num(String(v).replace('%', ''));
    if (n === null) return undefined;
    return pct || Math.abs(n) > 1 ? n / 100 : n;
  };

  // ======================================================================= the tables of a pack
  const F = (k, label, guess, extra) => Object.assign({ k, label, guess: [label.toLowerCase()].concat(guess || []) }, extra || {});
  /** The parts of a product structure, in load order. tabs: names a tab can have; fields: its columns (the template
   *  headings are the labels). */
  T.STRUCT_PARTS = [
    { key: 'suppliers', label: 'Suppliers', sheet: 'Import Suppliers', tabs: ['suppliers', 'supplier', 'vendors'], fields: [
      F('name', 'Supplier', ['supplier name', 'name', 'vendor', 'vendor name'], { required: true }),
      F('type', 'Supplier type', ['type']),
      F('status', 'Status')] },
    { key: 'types', label: 'Element types', sheet: 'Import Element types', tabs: ['element types', 'types', 'element type'], fields: [
      F('type', 'Element type', ['type', 'name'], { required: true }),
      F('stocked', 'Stocked', ['held in stock', 'stock']),
      F('account', 'Nominal code', ['nominal', 'account', 'code', 'nc'])] },
    { key: 'elements', label: 'Elements', sheet: 'Import Elements', tabs: ['elements', 'components', 'materials', 'element'], fields: [
      F('code', 'Element code', ['code', 'component code', 'material code', 'part code', 'part number']),
      F('name', 'Element', ['element name', 'name', 'component', 'material', 'part'], { required: true }),
      F('type', 'Element type', ['type']),
      F('description', 'Description'),
      F('status', 'Status'),
      F('stocked', 'Stocked', ['held in stock']),
      F('account', 'Nominal code', ['nominal', 'account', 'nc'])] },
    { key: 'sources', label: 'Sources', sheet: 'Import Sources', tabs: ['sources', 'element sources', 'supply', 'suppliers of elements'], fields: [
      F('element', 'Element', ['element code', 'code', 'element name', 'component', 'material'], { required: true, hint: 'Element code or name' }),
      F('supplier', 'Supplier', ['vendor', 'supplier name'], { required: true }),
      F('leadTime', 'Lead time (days)', ['lead time', 'lead days', 'lead time days']),
      F('currency', 'Currency', ['cost currency', 'purchase currency']),
      F('status', 'Status')] },
    { key: 'prices', label: 'Price breaks', sheet: 'Import Price breaks', tabs: ['price breaks', 'prices', 'costs', 'price break', 'supplier prices'], fields: [
      F('element', 'Element', ['element code', 'code', 'element name', 'component', 'material'], { required: true, hint: 'Element code or name' }),
      F('supplier', 'Supplier', ['vendor', 'supplier name'], { required: true }),
      F('minQty', 'Min qty', ['minimum quantity', 'min quantity', 'quantity', 'qty', 'break', 'moq']),
      F('cost', 'Cost', ['unit cost', 'cost price', 'buy price', 'price'], { required: true })] },
    { key: 'products', label: 'Products', sheet: 'Import Products', tabs: ['products', 'product', 'items'], fields: [
      F('sku', 'SKU', ['product sku', 'product code', 'item code', 'code']),
      F('name', 'Product', ['product name', 'name', 'item', 'item name'], { required: true }),
      F('description', 'Description', ['product description']),
      F('status', 'Status'),
      F('currency', 'Currency', ['product currency']),
      F('margin', 'Margin %', ['margin', 'gross margin']),
      F('price', 'Sell price', ['price', 'sales price', 'selling price', 'rate']),
      F('parentSku', 'Parent SKU', ['parent', 'parent code', 'family sku']),
      F('optionNames', 'Option names', ['options']),
      F('optionValues', 'Option values', ['variant options', 'option']),
      F('packQty', 'Pack qty', ['pack quantity', 'pack size', 'pack']),
      F('fileCost', 'Cost in source system', ['unit cost', 'cost', 'purchase cost', 'standard cost'])] },
    { key: 'bom', label: 'Bill of materials', sheet: 'Import Bill of materials', tabs: ['bill of materials', 'bom', 'boms', 'product elements', 'recipe', 'recipes'], fields: [
      F('product', 'SKU', ['product sku', 'product', 'product code', 'item', 'product name'], { required: true, hint: 'SKU or product name' }),
      F('element', 'Element', ['element code', 'code', 'element name', 'component', 'material'], { required: true, hint: 'Element code or name' }),
      F('qty', 'Qty per product', ['quantity per product', 'qty', 'quantity', 'usage'], { required: true })] },
    { key: 'opening', label: 'Opening stock', sheet: 'Import Opening stock', tabs: ['opening stock', 'stock', 'stock on hand'], fields: [
      F('element', 'Element', ['element code', 'code', 'element name'], { required: true }),
      F('qty', 'Qty', ['quantity', 'on hand', 'qty on hand'], { required: true }),
      F('unitCost', 'Unit cost', ['cost']),
      F('currency', 'Currency')] }
  ];
  T.STRUCT_PART = Object.fromEntries(T.STRUCT_PARTS.map(p => [p.key, p]));
  /** The columns of one flat sheet (one row per product × element × supplier × price break) */
  T.STRUCT_FLAT_FIELDS = [
    F('sku', 'SKU', ['product sku', 'product code', 'item code']),
    F('name', 'Product', ['product name', 'item', 'item name'], { required: true }),
    F('description', 'Product description', ['description']),
    F('parentSku', 'Parent SKU', ['parent', 'family sku']),
    F('optionNames', 'Option names', ['options']),
    F('optionValues', 'Option values', ['variant options']),
    F('packQty', 'Pack qty', ['pack quantity', 'pack size']),
    F('margin', 'Margin %', ['margin', 'gross margin']),
    F('price', 'Sell price', ['price', 'sales price', 'selling price']),
    F('currency', 'Product currency', []),
    F('fileCost', 'Product cost in source system', ['product cost', 'standard cost', 'total cost']),
    F('elementCode', 'Element code', ['component code', 'material code', 'part code']),
    F('element', 'Element', ['element name', 'component', 'material', 'part'], { required: true }),
    F('elementType', 'Element type', ['type']),
    F('qty', 'Qty per product', ['quantity per product', 'qty', 'quantity', 'usage'], { required: true }),
    F('supplier', 'Supplier', ['vendor', 'supplier name']),
    F('leadTime', 'Lead time (days)', ['lead time', 'lead days']),
    F('sourceCurrency', 'Cost currency', ['currency', 'purchase currency']),
    F('minQty', 'Min qty', ['minimum quantity', 'break', 'moq']),
    F('cost', 'Unit cost', ['element cost', 'cost', 'cost price', 'buy price'])
  ];

  // ======================================================================= reading tabs
  /** Which part a tab is, from its name: the part's key, or null */
  T.structPartOfTab = function (name) {
    const n = norm(String(name || '').replace(/\.(csv|txt|tsv)$/i, '').replace(/^import[\s_-]*/i, '').replace(/[_-]+/g, ' '));
    const hit = T.STRUCT_PARTS.find(p => p.tabs.includes(n));
    return hit ? hit.key : null;
  };
  /** The best-fitting part for a tab's headings (all required fields found, most fields), or 'flat', or null */
  function partOfHeadings(headers) {
    let best = null, bestN = 0;
    for (const p of T.STRUCT_PARTS) {
      const m = T.guessMapping(p.fields, headers).map;
      if (!p.fields.filter(f => f.required).every(f => m[f.k])) continue;
      const n = Object.keys(m).length;
      if (n > bestN) { best = p.key; bestN = n; }
    }
    const fm = T.guessMapping(T.STRUCT_FLAT_FIELDS, headers).map;
    if (fm.name && fm.element && fm.qty && (fm.supplier || fm.cost) && Object.keys(fm).length > bestN) return 'flat';
    return best;
  }
  /**
   * Reads the tabs of a source into records. tabs: [{ name, rows }] (rows of cells). def.tabParts and def.tabMaps can
   * override the part and the column mapping of a tab (by its name). Returns { mode: 'pack'|'flat', tabs: [{ name,
   * part, headers, records, map, unused }] }. A single tab that isn't a pack table is a flat sheet.
   */
  T.readStructureTabs = function (tabs, def) {
    def = def || {};
    const out = [];
    for (const t of tabs) {
      const rows = (t.rows || []).filter(r => r && r.some(filled));
      if (!rows.length) continue;
      const headerRow = T.guessHeaderRow(rows);
      const parsed = T.importRecords(rows, headerRow, false);
      const key = norm(t.name);
      const forced = def.tabParts && def.tabParts[key];   // '-' = leave the tab out
      const part = forced === '-' ? null : forced || T.structPartOfTab(t.name) || partOfHeadings(parsed.headers);
      const fields = part === 'flat' ? T.STRUCT_FLAT_FIELDS : part ? T.STRUCT_PART[part].fields : [];
      const guessed = fields.length ? T.guessMapping(fields, parsed.headers).map : {};
      const map = Object.assign({}, guessed, (def.tabMaps && def.tabMaps[key]) || {});
      const used = new Set(Object.values(map));
      out.push({ name: t.name, key, part, headers: parsed.headers, records: parsed.records, map,
        unused: parsed.headers.filter(hd => !used.has(hd) && parsed.records.some(r => filled(r[hd]))) });
    }
    const flat = out.filter(t => t.part === 'flat');
    return { mode: flat.length && flat.length === out.filter(t => t.part).length ? 'flat' : 'pack', tabs: out };
  }

  /** Records of every tab, by part: { part: [ { _tab, _line, <field>: value } ] }. A flat sheet is split into the parts. */
  T.structurePack = function (read) {
    const pack = Object.fromEntries(T.STRUCT_PARTS.map(p => [p.key, []]));
    const conflicts = [];
    for (const t of read.tabs) {
      if (!t.part) continue;
      const fields = t.part === 'flat' ? T.STRUCT_FLAT_FIELDS : T.STRUCT_PART[t.part].fields;
      const items = t.records.map(rec => {
        const it = { _tab: t.name, _line: rec._line };
        for (const f of fields) { const col = t.map[f.k]; it[f.k] = col ? rec[col] : null; }
        return it;
      });
      if (t.part === 'flat') flatInto(pack, items, conflicts);
      else pack[t.part].push(...items);
    }
    pack._conflicts = conflicts;
    return pack;
  };
  /** Splits flat-sheet rows into the parts, once per product, element, source and price break. A value that differs
   *  between two rows for the same record is a conflict (the first is kept). */
  function flatInto(pack, items, conflicts) {
    const seen = new Map();
    const once = (part, key, it, values) => {
      const k = part + '|' + key;
      const prev = seen.get(k);
      if (!prev) { const rec = Object.assign({ _tab: it._tab, _line: it._line }, values); seen.set(k, rec); pack[part].push(rec); return; }
      for (const [f, v] of Object.entries(values)) {
        if (!filled(v)) continue;
        if (!filled(prev[f])) prev[f] = v;
        else if (!same(prev[f], v) && norm(prev[f]) !== norm(v)) conflicts.push({ tab: it._tab, line: it._line, text: `${T.STRUCT_PART[part].label}: ${f} “${v}” differs from line ${prev._line} (“${prev[f]}”), which is used` });
      }
    };
    for (const it of items) {
      const pkey = T.normSku(it.sku) || 'n:' + norm(it.name);
      const eref = text(it.elementCode) || text(it.element);
      if (!filled(it.name) && !filled(it.sku)) continue;
      once('products', pkey, it, { sku: it.sku, name: it.name, description: it.description, parentSku: it.parentSku, optionNames: it.optionNames, optionValues: it.optionValues,
        packQty: it.packQty, margin: it.margin, price: it.price, currency: it.currency, fileCost: it.fileCost });
      if (!eref) continue;
      const ekey = filled(it.elementCode) ? 'c:' + codeKey(it.elementCode) : 'n:' + norm(it.element);
      once('elements', ekey, it, { code: it.elementCode, name: it.element || it.elementCode, type: it.elementType });
      if (filled(it.elementType)) once('types', norm(it.elementType), it, { type: it.elementType });
      once('bom', pkey + '|' + ekey, it, { product: text(it.sku) || text(it.name), element: eref, qty: it.qty });
      if (!filled(it.supplier)) continue;
      once('suppliers', norm(it.supplier), it, { name: it.supplier });
      const skey = ekey + '|' + norm(it.supplier);
      once('sources', skey, it, { element: eref, supplier: it.supplier, leadTime: it.leadTime, currency: it.sourceCurrency });
      if (filled(it.cost)) once('prices', skey + '|' + (num(it.minQty) ?? 1), it, { element: eref, supplier: it.supplier, minQty: it.minQty, cost: it.cost });
    }
  }

  // ======================================================================= the workbook's data
  T.STRUCT_TABLES = ['Products', 'ProductElements', 'Elements', 'ElementSources', 'ElementTypes', 'Entities', 'EntityContracts', 'EntityTypes',
    'CommercialTerms', 'TxStatus', 'Fx', 'AppliedFx', 'Accounts', 'AccountGroups'];
  /** Loads what the plan needs, adding the columns it writes (Elements Code, Stocked and nominal codes) first */
  T.loadStructureImportData = async function (store) {
    try { await store.ensureColumns('Products', ['SKU', 'Currency']); } catch (e) { /* view only */ }
    try { await store.ensureColumns('Products', T.VARIANT_COLUMNS || ['ParentID', 'OptionNames', 'OptionValues', 'PackQty']); } catch (e) { /* view only */ }
    try { await store.ensureColumns('Elements', ['Code']); } catch (e) { /* view only */ }
    try { await T.ensureStockTables(store); } catch (e) { /* view only */ }
    try { await T.ensureCogsColumns(store); } catch (e) { /* view only */ }
    const d = {};
    for (const n of T.STRUCT_TABLES) { try { Object.assign(d, await store.loadTables([n])); } catch (e) { d[n] = { columns: [], rows: [] }; } }
    for (const n of ['SourcePrices', 'OpeningStock']) { try { Object.assign(d, await store.loadTables([n])); } catch (e) { d[n] = null; } }
    try {
      const tt = await store.loadTables(['CommercialTerms', 'TermParameters', 'TermTypes', 'EntityContracts']);
      try { Object.assign(tt, await store.loadTables(['DefaultTerms'])); } catch (e) { /* older workbook */ }
      tt.Entities = d.Entities;
      d.terms = T.termResolver(tt);
    } catch (e) { d.terms = null; }
    d.base = (await store.readValues(['ReportingCurrency'])).ReportingCurrency || 'GBP';
    d.vat = T.vatRules(await T.readVat(store), d.Entities.rows);
    return T.prepareStructureData(d);
  };
  /** Indexes for the plan (also used by the worked examples, which pass the tables directly) */
  T.prepareStructureData = function (d) {
    d.today = d.today || T.dateToSerial(new Date());
    d.base = d.base || 'GBP';
    d.rate = cur => { const r = (d.AppliedFx ? d.AppliedFx.rows : []).find(x => x.Curr === cur); const n = r ? T.num(r.RatetoGBP) : null; return n === null ? 1 : n; };
    d.suppliers = d.Entities.rows.filter(e => e.Relationship === 'Supplier');
    d.elementCols = new Set(d.Elements.columns || Object.keys(d.Elements.rows[0] || {}));
    d.typeCols = new Set(d.ElementTypes.columns || Object.keys(d.ElementTypes.rows[0] || {}));
    d.sourceCols = new Set(d.ElementSources.columns || Object.keys(d.ElementSources.rows[0] || {}));
    return d;
  };

  // ======================================================================= the plan
  /**
   * Works out every change, in load order, and checks it. def: { fixed: { ElementType, Margin, Currency, Status },
   * createSuppliers, newSupplierType, variantLines: 'full'|'diff', tolerance (%), aliases: { supplier, element } }.
   * Returns { rows (one per record, for the check list), counts, unknown, plan (what run() writes), preview, tables,
   * variants, newSuppliers }.
   */
  T.checkStructureImport = function (pack, def, d) {
    def = def || {};
    const fixed = def.fixed || {}, aliases = def.aliases || {};
    const rows = [];
    const row = (part, it, label) => {
      const r = { part, table: T.STRUCT_PART[part].label, line: `${it._tab} ${it._line}`, label, messages: [], notes: [], action: 'add' };
      rows.push(r); return r;
    };
    const unknown = { supplier: new Map(), element: new Map() };
    const ids = list => list.slice();
    const idList = {
      supplier: ids(d.Entities.rows.map(e => e.EntityID)), element: ids(d.Elements.rows.map(e => e.ElementID)), source: ids(d.ElementSources.rows.map(s => s.SourceID)),
      price: ids(d.SourcePrices ? d.SourcePrices.rows.map(p => p.PriceID) : []), product: ids(d.Products.rows.map(p => p.ProductID)),
      line: ids(d.ProductElements.rows.map(l => l.ProductElementID)), opening: ids(d.OpeningStock ? d.OpeningStock.rows.map(o => o.OpeningID) : [])
    };
    const nextId = (kind, fmt) => { const id = T.nextId(idList[kind], fmt.prefix, fmt.width); idList[kind].push(id); return id; };
    const live = r => r.Status !== 'Deleted';
    const plan = { suppliers: [], supplierUpdates: [], types: [], typeUpdates: [], elements: [], elementUpdates: [], sources: [], sourceUpdates: [],
      priceDeletes: [], prices: [], products: [], productUpdates: [], lineDeletes: [], lines: [], openingDeletes: [], opening: [] };
    for (const c of pack._conflicts || []) rows.push({ part: 'products', table: 'Flat sheet', line: `${c.tab} ${c.line}`, label: '', messages: [], notes: [c.text], action: 'same', warn: true });

    // ---------- suppliers ----------
    const supById = T.byKey(d.Entities.rows, 'EntityID');
    const supByName = new Map(d.suppliers.filter(live).map(s => [norm(s.Name), s]));
    const supTypes = d.EntityTypes.rows.filter(t => t.Relationship === 'Supplier');
    const supTypeId = v => { const n = norm(v); const t = supTypes.find(x => norm(x.Type) === n || norm(x.TypeID) === n); return t ? t.TypeID : null; };
    const sup = new Map();   // norm name -> { id, name, isNew, error }
    const findSupplier = name => {
      const n = norm(name);
      if (sup.has(n)) return sup.get(n);
      const al = aliases.supplier && aliases.supplier[n];
      const hit = (al && supById.get(al)) || supByName.get(n);
      return hit ? { id: hit.EntityID, name: hit.Name, isNew: false, existing: hit } : null;
    };
    for (const it of pack.suppliers) {
      const name = text(it.name).slice(0, 120);
      const r = row('suppliers', it, name);
      if (!name) { r.action = 'skip'; continue; }
      if (sup.has(norm(name)) && sup.get(norm(name)).fromTab) { r.messages.push(`Also on line ${sup.get(norm(name)).line}`); r.action = 'error'; continue; }
      const found = findSupplier(name);
      const typeId = filled(it.type) ? supTypeId(it.type) : null;
      if (filled(it.type) && !typeId) r.notes.push(`Type “${text(it.type)}” isn’t a supplier type: ${found ? 'left as it is' : 'the default type is used'}`);
      if (found && !found.isNew) {
        const ch = {};
        if (typeId && !same(found.existing.TypeID, typeId)) ch.TypeID = typeId;
        if (filled(it.status) && !same(found.existing.Status, text(it.status))) ch.Status = text(it.status);
        r.id = found.id;
        if (Object.keys(ch).length) { r.action = 'update'; plan.supplierUpdates.push({ key: found.id, values: ch, before: pick(found.existing, ch) }); r.notes.push('Changes: ' + Object.keys(ch).join(', ')); }
        else r.action = 'same';
        sup.set(norm(name), Object.assign({}, found, { fromTab: true, line: it._line }));
      } else if (def.createSuppliers) {
        const id = nextId('supplier', T.IDS.supplier);
        const s = { id, name, isNew: true, typeId: typeId || def.newSupplierType || null, status: text(it.status) || null, fromTab: true, line: it._line };
        sup.set(norm(name), s); plan.suppliers.push(s); r.id = id; r.notes.push('New supplier, with the standard 30-day and GBP terms');
      } else { r.action = 'error'; r.messages.push('Not in Antic: tick “Create suppliers” or match it below'); unknown.supplier.set(norm(name), name); sup.set(norm(name), { error: true, fromTab: true, line: it._line }); }
    }
    /** A supplier named by a source or price break: one in the file or Antic, else created (if allowed) */
    const supplierFor = (name, r) => {
      const n = norm(name);
      if (!n) { r.messages.push('No supplier'); return null; }
      let s = findSupplier(name);
      if (s && s.error) { r.messages.push(`Supplier “${name}” has a problem`); return null; }
      if (s) return s;
      if (def.createSuppliers) {
        const id = nextId('supplier', T.IDS.supplier);
        s = { id, name: text(name).slice(0, 120), isNew: true, typeId: def.newSupplierType || null };
        sup.set(n, s); plan.suppliers.push(s);
        rows.push({ part: 'suppliers', table: 'Suppliers', line: r.line, label: s.name, messages: [], notes: ['New supplier (named on this line)'], action: 'add', id });
        return s;
      }
      unknown.supplier.set(n, text(name)); r.messages.push(`Supplier “${text(name)}” isn’t in Antic`); return null;
    };

    // ---------- element types ----------
    const typeByName = new Map(d.ElementTypes.rows.filter(t => t.Type).map(t => [norm(t.Type), t]));
    const accounts = d.Accounts ? d.Accounts.rows : [];
    const accountFor = v => {
      const s = text(v); if (!s) return null;
      const n = norm(s), code = n.split(' · ')[0];
      const a = accounts.find(x => norm(x.Code) === code || norm(x.AccountID) === n || norm(x.Name) === n || norm(T.accountLabel(x)) === n);
      return a ? a.AccountID : undefined;
    };
    const types = new Map();   // norm -> { type, isNew }
    const canStock = d.typeCols.has('Stocked'), canTypeAccount = d.typeCols.has('AccountID');
    for (const it of pack.types) {
      const type = text(it.type).slice(0, 60);
      const r = row('types', it, type);
      if (!type) { r.action = 'skip'; continue; }
      if (types.has(norm(type)) && types.get(norm(type)).fromTab) { r.action = 'error'; r.messages.push('Listed twice'); continue; }
      const st = yesNo(it.stocked), acc = accountFor(it.account);
      if (st === undefined) r.messages.push(`Stocked “${text(it.stocked)}” should be Yes or No`);
      if (acc === undefined) r.messages.push(`Nominal code “${text(it.account)}” isn’t in Accounts`);
      if (r.messages.length) { r.action = 'error'; continue; }
      const ex = typeByName.get(norm(type));
      const values = {};
      if (st !== null && canStock) values.Stocked = st;
      if (acc && canTypeAccount) values.AccountID = acc;
      if (ex) {
        const ch = Object.fromEntries(Object.entries(values).filter(([k, v]) => !same(ex[k], v)));
        r.id = ex.Type;
        if (Object.keys(ch).length) { r.action = 'update'; plan.typeUpdates.push({ key: ex.Type, values: ch, before: pick(ex, ch) }); r.notes.push('Changes: ' + Object.keys(ch).join(', ')); }
        else r.action = 'same';
        types.set(norm(type), { type: ex.Type, isNew: false, fromTab: true });
      } else {
        const t = { type, isNew: true, values, fromTab: true };
        types.set(norm(type), t); plan.types.push(Object.assign({ Type: type }, values)); r.id = type; r.notes.push('New element type');
      }
    }
    const typeFor = (v, r) => {
      const n = norm(v);
      if (!n) return null;
      if (types.has(n)) return types.get(n).type;
      const ex = typeByName.get(n);
      if (ex) return ex.Type;
      const type = text(v).slice(0, 60);
      types.set(n, { type, isNew: true }); plan.types.push({ Type: type });
      rows.push({ part: 'types', table: 'Element types', line: r.line, label: type, messages: [], notes: ['New element type (named on this line)'], action: 'add', id: type });
      return type;
    };

    // ---------- elements ----------
    const elById = T.byKey(d.Elements.rows, 'ElementID');
    const elByCode = new Map(d.Elements.rows.filter(e => live(e) && filled(e.Code)).map(e => [codeKey(e.Code), e]));
    const elByName = new Map();
    for (const e of d.Elements.rows.filter(live)) { const n = norm(e.Name); if (!elByName.has(n)) elByName.set(n, []); elByName.get(n).push(e); }
    const fileByCode = new Map(), fileByName = new Map();   // planned elements from the file
    const elPlan = new Map();   // ElementID -> { id, isNew, name, type, stocked }
    const canCode = d.elementCols.has('Code'), canElStock = d.elementCols.has('Stocked'), canElAccount = d.elementCols.has('AccountID');
    const looseNames = new Map(d.Elements.rows.filter(live).map(e => [looseKey(e.Name), e]));
    for (const it of pack.elements) {
      const name = text(it.name).slice(0, 120), code = codeKey(it.code).slice(0, 40);
      const r = row('elements', it, code ? `${code} · ${name}` : name);
      if (!name && !code) { r.action = 'skip'; continue; }
      if (!name) { r.action = 'error'; r.messages.push('No element name'); continue; }
      if (code && fileByCode.has(code)) { r.action = 'error'; r.messages.push(`Code ${code} is also on line ${fileByCode.get(code).line}`); continue; }
      if (!code && fileByName.has(norm(name))) { r.action = 'error'; r.messages.push(`Also on line ${fileByName.get(norm(name)).line} (give each an element code)`); continue; }
      const st = yesNo(it.stocked), acc = accountFor(it.account);
      if (st === undefined) r.messages.push(`Stocked “${text(it.stocked)}” should be Yes or No`);
      if (acc === undefined) r.messages.push(`Nominal code “${text(it.account)}” isn’t in Accounts`);
      // which element: the code first; an element with that name and no code yet takes the code
      let ex = code ? elByCode.get(code) : null;
      if (!ex) {
        const al = aliases.element && aliases.element[norm(name)];
        const byName = (al && elById.get(al) ? [elById.get(al)] : elByName.get(norm(name)) || []).filter(e => !code || !filled(e.Code));
        if (byName.length > 1) r.messages.push(`${byName.length} elements in Antic are called “${name}”: give the code of the one you mean`);
        else ex = byName[0] || null;
      }
      const type = filled(it.type) ? typeFor(it.type, r) : (ex ? ex.Type : (fixed.ElementType || null));
      if (!ex && !type) r.messages.push('No element type: give one, or choose a default type');
      if (r.messages.length) { r.action = 'error'; (code ? fileByCode : fileByName).set(code || norm(name), { error: true, line: it._line }); continue; }
      const values = { Name: name, Type: type };
      if (code && canCode) values.Code = code;
      if (filled(it.description)) values.Description = text(it.description).slice(0, 250);
      if (filled(it.status)) values.Status = text(it.status);
      if (st !== null && canElStock) values.Stocked = st;
      if (acc && canElAccount) values.AccountID = acc;
      let entry;
      if (ex) {
        const ch = Object.fromEntries(Object.entries(values).filter(([k, v]) => !same(ex[k], v)));
        r.id = ex.ElementID;
        if (Object.keys(ch).length) { r.action = 'update'; plan.elementUpdates.push({ key: ex.ElementID, values: ch, before: pick(ex, ch) }); r.notes.push('Changes: ' + Object.keys(ch).join(', ')); }
        else r.action = 'same';
        entry = { id: ex.ElementID, isNew: false, line: it._line };
      } else {
        const id = nextId('element', T.IDS.element);
        plan.elements.push(Object.assign({ ElementID: id, Description: null, Status: 'Active' }, values));
        r.id = id; r.notes.push('New element');
        const look = looseNames.get(looseKey(name));
        if (look) { r.notes.push(`Looks like ${look.ElementID} “${look.Name}” already in Antic: match it below if it’s the same`); r.warn = true; unknown.element.set(norm(name), name); }
        entry = { id, isNew: true, line: it._line };
      }
      elPlan.set(entry.id, Object.assign({ name, type: values.Type || (ex && ex.Type), stocked: values.Stocked ?? (ex ? ex.Stocked : null) }, entry));
      if (code) fileByCode.set(code, entry);
      fileByName.set(norm(name), fileByName.has(norm(name)) ? { ambiguous: true } : entry);
    }
    /** An element named by a source, price break, BOM line or opening stock: its code or name, in the file or Antic */
    const elementFor = (ref, r) => {
      const s = text(ref);
      if (!s) { r.messages.push('No element'); return null; }
      const c = codeKey(s), n = norm(s);
      let hit = fileByCode.get(c);
      if (!hit) { const f = fileByName.get(n); if (f && f.ambiguous) { r.messages.push(`More than one element in the file is called “${s}”: use its code`); return null; } hit = f; }
      if (hit && hit.error) { r.messages.push(`Element “${s}” has a problem`); return null; }
      if (hit) return hit.id;
      const al = aliases.element && aliases.element[n];
      if (al && elById.get(al)) return al;
      const ex = elByCode.get(c) || null;
      if (ex) return ex.ElementID;
      const named = elByName.get(n) || [];
      if (named.length === 1) return named[0].ElementID;
      if (named.length > 1) { r.messages.push(`${named.length} elements in Antic are called “${s}”: use its code`); return null; }
      unknown.element.set(n, s); r.messages.push(`Element “${s}” isn’t in the file or Antic`); return null;
    };

    // ---------- sources and price breaks ----------
    const srcOf = new Map(d.ElementSources.rows.filter(live).map(s => [`${s.ElementID}|${s.SupplierID}`, s]));
    const srcPlan = new Map();   // key -> { id, isNew, row, elementId, supplierId, currency }
    const supCurrency = s => {
      if (!s || s.isNew || !d.terms || !d.terms.currency) return d.base;
      try { const c = d.terms.currency(s.id, d.today); return (c && (c.code || c.currency || c)) || d.base; } catch (e) { return d.base; }
    };
    const fxOk = c => d.Fx.rows.some(x => String(x.Currency) === String(c)) || String(c).toUpperCase() === String(d.base).toUpperCase();
    // the Fx table's spelling (QuickBooks and most files write EUR where a workbook may have Euro)
    const curFix = c => (T._imp && T._imp.fxCurrency(d, c)) || (d.Fx.rows.find(x => String(x.Currency).toUpperCase() === String(c).toUpperCase()) || {}).Currency || String(c).toUpperCase();
    const sourceFor = (it, r, fromPrices) => {
      const eid = elementFor(it.element, r), s = supplierFor(it.supplier, r);
      if (!eid || !s) return null;
      const key = `${eid}|${s.id}`;
      if (srcPlan.has(key)) return srcPlan.get(key);
      const ex = srcOf.get(key);
      const entry = ex ? { id: ex.SourceID, isNew: false, existing: ex, elementId: eid, supplierId: s.id, currency: ex.Currency || d.base, lead: T.num(ex.LeadTime) || 0, status: ex.Status || 'Active' }
        : { id: nextId('source', T.IDS.source), isNew: true, elementId: eid, supplierId: s.id, currency: supCurrency(s), lead: 0, status: 'Active' };
      srcPlan.set(key, entry);
      if (fromPrices && entry.isNew) {
        rows.push({ part: 'sources', table: 'Sources', line: r.line, label: `${r.label}`, messages: [], notes: ['New source (from its price breaks)'], action: 'add', id: entry.id });
        plan.sources.push(entry);
      }
      return entry;
    };
    const seenSrc = new Map();
    for (const it of pack.sources) {
      const r = row('sources', it, `${text(it.element)} from ${text(it.supplier)}`);
      if (!filled(it.element) && !filled(it.supplier)) { r.action = 'skip'; continue; }
      const lead = filled(it.leadTime) ? num(it.leadTime) : null;
      if (filled(it.leadTime) && (lead === null || lead < 0)) r.messages.push(`Lead time “${text(it.leadTime)}” should be a number of days`);
      const cur = filled(it.currency) ? curFix(text(it.currency)) : null;
      if (cur && !fxOk(cur)) r.messages.push(`Currency ${cur} isn’t in the Fx table`);
      const s = r.messages.length ? null : sourceFor(it, r, false);
      if (!s) { r.action = 'error'; continue; }
      if (seenSrc.has(s.id)) { r.action = 'error'; r.messages.push(`The same element and supplier are on line ${seenSrc.get(s.id)}`); continue; }
      seenSrc.set(s.id, it._line);
      r.id = s.id;
      if (lead !== null) s.lead = lead;
      if (cur) s.currency = cur;
      if (filled(it.status)) s.status = text(it.status);
      if (s.isNew) { plan.sources.push(s); r.notes.push(`New source, costs in ${s.currency}`); }
      else {
        const ch = {};
        if (lead !== null && !same(s.existing.LeadTime, lead)) ch.LeadTime = lead;
        if (cur && !same(s.existing.Currency, cur)) ch.Currency = cur;
        if (filled(it.status) && !same(s.existing.Status, s.status)) ch.Status = s.status;
        if (Object.keys(ch).length) { r.action = 'update'; s.changes = ch; r.notes.push('Changes: ' + Object.keys(ch).join(', ')); } else r.action = 'same';
      }
    }
    // price breaks, grouped by source; a source in the file gets exactly the file's breaks
    const breaksOld = T.priceBreaks(d.ElementSources.rows, d.SourcePrices ? d.SourcePrices.rows : []);
    const bySource = new Map();
    for (const it of pack.prices) {
      const r = row('prices', it, `${text(it.element)} from ${text(it.supplier)}`);
      if (!filled(it.element) && !filled(it.supplier) && !filled(it.cost)) { r.action = 'skip'; continue; }
      const q = filled(it.minQty) ? num(it.minQty) : 1, c = num(it.cost);
      if (q === null || q < 0) r.messages.push(`Min qty “${text(it.minQty)}” should be a number`);
      if (c === null || c < 0) r.messages.push(`Cost “${text(it.cost)}” should be a number`);
      r.label += ` · ${T.formatQty ? T.formatQty(q || 0) : q}+`;
      const s = r.messages.length ? null : sourceFor(it, r, true);
      if (!s) { r.action = 'error'; continue; }
      if (!bySource.has(s.id)) bySource.set(s.id, { s, items: [] });
      const g = bySource.get(s.id);
      if (g.items.some(x => same(x.MinQty, q))) { r.action = 'error'; r.messages.push(`A break for ${q}+ is already given for this source`); continue; }
      g.items.push({ MinQty: q, Cost: c, r });
    }
    for (const { s, items } of bySource.values()) {
      items.sort((a, b) => a.MinQty - b.MinQty);
      for (let i = 1; i < items.length; i++) if (items[i].Cost > items[i - 1].Cost + 1e-12) { items[i].r.notes.push('Costs more than the smaller break'); items[i].r.warn = true; }
      const old = breaksOld.get(s.id) || [];
      const changed = s.isNew || old.length !== items.length || old.some((b, i) => !same(b.MinQty, items[i].MinQty) || !same(b.Cost, items[i].Cost));
      s.breaks = items.map(x => ({ MinQty: x.MinQty, Cost: x.Cost }));
      for (const x of items) { x.r.id = s.id; x.r.action = changed ? (s.isNew ? 'add' : 'update') : 'same'; }
      if (!changed) continue;
      if (!s.isNew && d.SourcePrices) for (const p of d.SourcePrices.rows.filter(p => p.SourceID === s.id)) plan.priceDeletes.push(p);
      if (!s.isNew && old.length && !(d.SourcePrices && d.SourcePrices.rows.some(p => p.SourceID === s.id))) items[0].r.notes.push('Replaces the old Q1–Q3 costs');
      if (!s.isNew && old.length) { items[0].r.notes.push(`Replaces ${old.length} break${old.length === 1 ? '' : 's'}${old.length > items.length ? ` (${old.length - items.length} fewer than before)` : ''}`); if (old.length > items.length) items[0].r.warn = true; }
      if (d.SourcePrices) for (const b of s.breaks) plan.prices.push({ PriceID: nextId('price', T.IDS.sourcePrice), SourceID: s.id, MinQty: b.MinQty, Cost: b.Cost });
      s.mirror = true;
    }
    // every source written: new ones with their values; changed ones as updates (Q1–Q3 kept in step with the breaks)
    const hasMirror = d.sourceCols.has('Q1');
    for (const s of srcPlan.values()) {
      if (s.isNew) {
        if (!s.breaks || !s.breaks.length) {
          const r = rows.find(x => x.part === 'sources' && x.id === s.id);
          if (r) { r.action = 'error'; r.messages.push('A new source needs a cost: add its price breaks'); }
          plan.sources = plan.sources.filter(x => x !== s); s.failed = true; continue;
        }
      } else {
        const ch = Object.assign({}, s.changes || {});
        if (s.mirror && hasMirror) Object.assign(ch, T.mirrorBreaks(s.breaks));
        if (Object.keys(ch).length) plan.sourceUpdates.push({ key: s.id, values: ch, before: pick(s.existing, ch) });
      }
    }

    // ---------- products ----------
    const prodById = T.byKey(d.Products.rows, 'ProductID');
    const prodBySku = new Map(d.Products.rows.filter(p => live(p) && p.SKU).map(p => [T.normSku(p.SKU), p]));
    const prodByName = new Map(d.Products.rows.filter(live).map(p => [norm(p.Name), p]));
    const prodPlan = new Map();   // ProductID -> planned values (merged with the existing row)
    const fileProd = new Map();   // sku or n:name -> { id, error }
    const canVariants = (d.Products.columns || []).includes('ParentID') || d.Products.rows.some(p => 'ParentID' in p);
    const findProduct = ref => {
      const s = text(ref); if (!s) return null;
      const k = T.normSku(s);
      const f = fileProd.get(k) || fileProd.get('n:' + norm(s));
      if (f) return f;
      const ex = prodBySku.get(k) || prodByName.get(norm(s));
      return ex ? { id: ex.ProductID, isNew: false } : null;
    };
    const parentRefs = [];
    for (const it of pack.products) {
      const name = text(it.name).slice(0, 120), sku = T.normSku(it.sku);
      const r = row('products', it, sku ? `${sku} · ${name}` : name);
      if (!name && !sku) { r.action = 'skip'; continue; }
      if (!name) r.messages.push('No product name');
      if (sku) { const bad = T.skuProblem(sku); if (bad) r.messages.push(`SKU “${sku}”: ${bad.toLowerCase()}`); }
      const fkey = sku || 'n:' + norm(name);
      if (fileProd.has(fkey)) r.messages.push(`Also on line ${fileProd.get(fkey).line}`);
      // which product: its SKU; else the name (a product with that name and no SKU yet takes the file's SKU)
      const named = prodByName.get(norm(name));
      let ex = sku ? prodBySku.get(sku) || null : null;
      if (!ex && named && (!sku || !named.SKU)) ex = named;
      if (sku && !ex && named && named.SKU) r.messages.push(`The name is already used by ${named.SKU}`);
      if (ex && sku && named && named !== ex) r.messages.push(`The name is already used by ${named.SKU || named.ProductID}`);
      const margin = pctValue(it.margin), price = filled(it.price) ? num(it.price) : null, fileCost = filled(it.fileCost) ? num(it.fileCost) : null;
      if (margin === undefined) r.messages.push(`Margin “${text(it.margin)}” isn’t a percentage`);
      else if (margin !== null && margin >= 1) r.messages.push('Margin must be under 100%');
      if (filled(it.price) && price === null) r.messages.push(`Sell price “${text(it.price)}” isn’t a number`);
      if (filled(it.fileCost) && fileCost === null) r.messages.push(`Cost “${text(it.fileCost)}” isn’t a number`);
      const cur = filled(it.currency) ? curFix(text(it.currency)) : null;
      if (cur && !fxOk(cur)) r.messages.push(`Currency ${cur} isn’t in the Fx table`);
      const pack_ = filled(it.packQty) ? num(it.packQty) : null;
      if (filled(it.packQty) && (pack_ === null || pack_ <= 0)) r.messages.push(`Pack qty “${text(it.packQty)}” should be a number above 0`);
      if (r.messages.length) { r.action = 'error'; fileProd.set(fkey, { error: true, line: it._line }); continue; }
      const id = ex ? ex.ProductID : nextId('product', T.IDS.product);
      const values = { Name: name };
      if (sku) values.SKU = sku;
      if (filled(it.description)) values.Description = text(it.description).slice(0, 250);
      if (filled(it.status)) values.Status = text(it.status);
      if (cur) values.Currency = cur;
      if (margin !== null) values.Margin = +margin.toFixed(8);
      if (canVariants) {
        if (filled(it.optionNames)) values.OptionNames = T.splitOptions(it.optionNames).filter(Boolean).slice(0, 3).join(', ');
        if (filled(it.optionValues)) values.OptionValues = T.splitOptions(it.optionValues).join(', ');
        if (pack_ !== null) values.PackQty = pack_;
      }
      const entry = { id, isNew: !ex, existing: ex || null, values, line: it._line, r, price, fileCost, parentRef: canVariants ? text(it.parentSku) : '' };
      fileProd.set(fkey, entry);
      if (sku && !fileProd.has('n:' + norm(name))) fileProd.set('n:' + norm(name), entry);
      prodPlan.set(id, entry);
      r.id = id;
      if (entry.parentRef) parentRefs.push(entry);
    }
    // parents: in the file or Antic, not a variant themselves; a variant takes its parent's currency
    for (const e of parentRefs) {
      const p = findProduct(e.parentRef);
      if (!p || p.error) { e.r.messages.push(p ? `Parent ${e.parentRef} has a problem` : `Parent ${e.parentRef} isn’t in the file or Antic`); continue; }
      if (p.id === e.id) { e.r.messages.push('A product can’t be its own parent'); continue; }
      e.values.ParentID = p.id;
    }
    for (const e of parentRefs) {
      if (!e.values.ParentID) continue;
      const pv = plannedProduct(e.values.ParentID);
      if (pv && filled(pv.ParentID)) { e.r.messages.push(`${e.parentRef} is itself a variant: a variant’s parent must be a main product`); continue; }
      if (pv && !T.splitOptions(pv.OptionNames).filter(Boolean).length && !(T.num(e.values.PackQty) > 1)) { e.r.notes.push(`${e.parentRef} has no option names (such as Size): give them in its Option names column`); e.r.warn = true; }
      const pcur = (pv && pv.Currency) || d.base;
      if (e.values.Currency && !same(e.values.Currency, pcur)) e.r.notes.push(`Currency ${e.values.Currency} ignored: a variant uses its parent’s (${pcur})`);
      e.values.Currency = pcur;
    }
    for (const e of prodPlan.values()) {
      if (e.r.messages.length) { e.r.action = 'error'; e.failed = true; continue; }
      if (!e.isNew && filled(e.existing.ParentID) && !e.parentRef && canVariants && e.values.OptionValues) e.r.notes.push('Stays a variant of its parent');
      if (e.isNew) {
        if (!e.values.Status) e.values.Status = fixed.Status || 'Active';
        if (!e.values.Currency) e.values.Currency = e.values.ParentID ? ((plannedProduct(e.values.ParentID) || {}).Currency || d.base) : (fixed.Currency || d.base);
        if (!e.values.SKU) e.r.notes.push('No SKU yet (assign one on the Products screen)');
      }
    }
    function plannedProduct(id) {
      const e = prodPlan.get(id), ex = prodById.get(id);
      if (!e) return ex || null;
      return Object.assign({}, ex || {}, e.values, { ProductID: id });
    }

    // ---------- bill of materials ----------
    const linesOld = new Map();
    for (const l of d.ProductElements.rows) { if (!linesOld.has(l.ProductID)) linesOld.set(l.ProductID, []); linesOld.get(l.ProductID).push(l); }
    const bomByProduct = new Map();   // ProductID -> { items: [{ eid, qty, r }], failed }
    for (const it of pack.bom) {
      const r = row('bom', it, `${text(it.product)}: ${text(it.element)}`);
      if (!filled(it.product) && !filled(it.element)) { r.action = 'skip'; continue; }
      const q = num(it.qty);
      if (q === null || q < 0) r.messages.push(`Qty “${text(it.qty)}” should be a number`);
      const p = findProduct(it.product);
      if (!p) r.messages.push(`Product ${text(it.product)} isn’t in the file or Antic`);
      else if (p.error || p.failed) r.messages.push(`Product ${text(it.product)} has a problem`);
      const eid = elementFor(it.element, r);
      if (!p || p.error) { r.action = 'error'; continue; }
      if (!bomByProduct.has(p.id)) bomByProduct.set(p.id, { items: [], failed: false });
      const g = bomByProduct.get(p.id);
      if (r.messages.length) { r.action = 'error'; g.failed = true; continue; }
      const dup = g.items.find(x => x.eid === eid);
      if (dup) { if (same(dup.qty, q)) { r.action = 'same'; r.notes.push(`Repeats line ${dup.r.line}`); } else { r.action = 'error'; r.messages.push(`The same element is on ${dup.r.line} with Qty ${dup.qty}`); g.failed = true; } continue; }
      g.items.push({ eid, qty: q, r });
    }
    // a product's BOM is written whole or not at all; variants keep only their differences from the parent
    const ownLines = new Map();   // ProductID -> planned own lines [{ ElementID, QtyPerProduct }]
    const variantReport = [];
    const ordered = [...bomByProduct.keys()].sort((a, b) => (filled((plannedProduct(a) || {}).ParentID) ? 1 : 0) - (filled((plannedProduct(b) || {}).ParentID) ? 1 : 0));
    for (const pid of ordered) {
      const g = bomByProduct.get(pid);
      if (g.failed) { for (const x of g.items) if (x.r.action !== 'error') { x.r.action = 'error'; x.r.messages.push('Another line for this product has a problem, so its bill of materials is left as it is'); } continue; }
      const prod = plannedProduct(pid);
      let lines = g.items.map(x => ({ ElementID: x.eid, QtyPerProduct: x.qty, r: x.r }));
      if (prod && filled(prod.ParentID) && (def.variantLines || 'full') === 'full') {
        const parentLines = linesOf(prod.ParentID);
        const k = T.num(prod.PackQty) > 0 ? T.num(prod.PackQty) : 1;
        const pq = new Map(parentLines.map(l => [l.ElementID, T.num(l.QtyPerProduct) || 0]));
        const kept = lines.filter(l => !pq.has(l.ElementID) || Math.abs(pq.get(l.ElementID) * k - l.QtyPerProduct) > 1e-9);
        for (const l of lines) if (!kept.includes(l)) { l.r.notes.push(`Same as the parent × ${k}: inherited, not stored`); }
        const mine = new Set(lines.map(l => l.ElementID));
        const unused = parentLines.filter(l => !mine.has(l.ElementID)).map(l => l.ElementID);
        // a full list that leaves out one of the parent's elements: a 0 line, so it isn't inherited (as on the Products screen)
        if (unused.length) {
          const names = unused.map(id => (elPlan.get(id) || {}).name || (elById.get(id) || {}).Name || id);
          g.items[0].r.notes.push(`Not used by this variant, so stored with Qty 0 (not inherited from the parent): ${names.join(', ')}`);
          g.items[0].r.warn = true;
        }
        variantReport.push({ id: pid, sku: prod.SKU, name: prod.Name, given: lines.length, kept: kept.length, unused: unused.length });
        lines = kept.concat(unused.map(id => ({ ElementID: id, QtyPerProduct: 0, r: g.items[0].r })));
      }
      ownLines.set(pid, lines.map(l => ({ ElementID: l.ElementID, QtyPerProduct: l.QtyPerProduct })));
      const old = linesOld.get(pid) || [];
      const sig = ls => ls.map(l => `${l.ElementID}=${+(T.num(l.QtyPerProduct) || 0)}`).sort().join(',');
      const changed = sig(old) !== sig(lines);
      for (const x of g.items) if (x.r.action !== 'error' && x.r.action !== 'same') x.r.action = changed ? (old.length ? 'update' : 'add') : 'same';
      if (!changed) continue;
      const gone = old.filter(o => !lines.some(l => l.ElementID === o.ElementID));
      if (old.length && g.items[0]) g.items[0].r.notes.push(`Replaces ${old.length} line${old.length === 1 ? '' : 's'}${gone.length ? `; removes ${gone.map(o => (elById.get(o.ElementID) || {}).Name || o.ElementID).join(', ')}` : ''}`);
      if (gone.length && g.items[0]) g.items[0].r.warn = true;
      plan.lineDeletes.push(...old);
      for (const l of lines) plan.lines.push({ ProductElementID: nextId('line', T.IDS.productElement), ProductID: pid, ElementID: l.ElementID, QtyPerProduct: l.QtyPerProduct });
    }
    function linesOf(pid) { return ownLines.has(pid) ? ownLines.get(pid) : (linesOld.get(pid) || []); }

    // ---------- opening stock ----------
    const stocked = T.stockedTest(d.Elements.rows.map(e => Object.assign({}, e, elPlan.has(e.ElementID) && elPlan.get(e.ElementID).stocked ? { Stocked: elPlan.get(e.ElementID).stocked } : {}))
      .concat(plan.elements), d.ElementTypes.rows.concat(plan.types));
    const openBy = new Map();
    for (const it of pack.opening) {
      const r = row('opening', it, `${text(it.element)}`);
      if (!filled(it.element) && !filled(it.qty)) { r.action = 'skip'; continue; }
      if (!d.OpeningStock) { r.action = 'error'; r.messages.push('This workbook has no Opening stock table yet: open the Stock screen once'); continue; }
      const q = num(it.qty), uc = filled(it.unitCost) ? num(it.unitCost) : null;
      if (q === null) r.messages.push(`Qty “${text(it.qty)}” should be a number`);
      if (filled(it.unitCost) && uc === null) r.messages.push(`Unit cost “${text(it.unitCost)}” should be a number`);
      const cur = filled(it.currency) ? curFix(text(it.currency)) : d.base;
      if (!fxOk(cur)) r.messages.push(`Currency ${cur} isn’t in the Fx table`);
      const eid = elementFor(it.element, r);
      if (r.messages.length || !eid) { r.action = 'error'; continue; }
      if (!stocked(eid)) { r.notes.push('This element isn’t stocked, so the model ignores its opening stock'); r.warn = true; }
      if (!openBy.has(eid)) openBy.set(eid, []);
      openBy.get(eid).push({ Qty: q, UnitCost: uc, Currency: cur, r });
    }
    for (const [eid, items] of openBy) {
      const old = d.OpeningStock.rows.filter(o => o.ElementID === eid);
      const sig = ls => ls.map(o => `${+(T.num(o.Qty) || 0)}@${T.num(o.UnitCost)}${o.Currency || ''}`).sort().join(',');
      const changed = sig(old) !== sig(items);
      for (const x of items) x.r.action = changed ? (old.length ? 'update' : 'add') : 'same';
      if (!changed) continue;
      plan.openingDeletes.push(...old);
      for (const x of items) plan.opening.push({ OpeningID: nextId('opening', T.IDS.openingStock), ElementID: eid, Qty: x.Qty, UnitCost: x.UnitCost, Currency: x.Currency, Note: 'Imported' });
    }

    // ---------- the cost preview, which also turns a sell price into a margin ----------
    const preview = costPreview();
    for (const p of preview) {
      const e = prodPlan.get(p.id);
      if (!e || e.failed) continue;
      if (e.values.Margin === undefined && e.price !== null) {
        if (p.complete && e.price > 0) { e.values.Margin = +(1 - p.cost / e.price).toFixed(8); p.margin = e.values.Margin; if (e.values.Margin < 0) e.r.notes.push('Sells below cost'); p.priceSet = true; }
        else e.r.notes.push('The sell price can’t set the margin until the cost is complete');
      }
      if (e.isNew && e.values.Margin === undefined) {
        const m = T.num(fixed.Margin);
        if (m !== null) { e.values.Margin = m / 100; p.margin = e.values.Margin; e.r.notes.push(`Default margin ${m}%`); }
        else { e.r.action = 'error'; e.r.messages.push('No margin: give a margin, a sell price, or a default margin'); e.failed = true; }
      }
      if (p.margin !== null && p.margin !== undefined && p.complete) p.ssp = p.cost / (1 - p.margin);
    }
    // products: write what's left
    for (const e of prodPlan.values()) {
      if (e.failed || e.r.action === 'error') continue;
      if (e.isNew) { plan.products.push(Object.assign({ ProductID: e.id, Description: null }, e.values)); e.r.notes.unshift('New product'); continue; }
      const ch = Object.fromEntries(Object.entries(e.values).filter(([k, v]) => !same(e.existing[k], v)));
      if (Object.keys(ch).length) { e.r.action = 'update'; plan.productUpdates.push({ key: e.id, values: ch, before: pick(e.existing, ch) }); e.r.notes.push('Changes: ' + Object.keys(ch).join(', ')); }
      else e.r.action = 'same';
    }
    const failedIds = new Set([...prodPlan.values()].filter(e => e.failed || e.r.action === 'error').map(e => e.id));
    if (failedIds.size) {   // a product with a problem isn't written, and its bill of materials stays as it is
      plan.lines = plan.lines.filter(l => !failedIds.has(l.ProductID));
      plan.lineDeletes = plan.lineDeletes.filter(l => !failedIds.has(l.ProductID));
      for (const r of rows) if (r.part === 'bom' && r.action !== 'error' && failedIds.has(bomOwner(r))) { r.action = 'error'; r.messages.push('Its product has a problem'); }
    }
    function bomOwner(r) { for (const [pid, g] of bomByProduct) if (g.items.some(x => x.r === r)) return pid; return null; }
    // a new product with no lines at all, and an element nobody uses
    for (const e of prodPlan.values()) if (!e.failed && e.isNew && !linesOf(e.id).length && !(filled(e.values.ParentID) && linesOf(e.values.ParentID).length)) { e.r.notes.push('No elements yet, so no cost'); e.r.warn = true; }
    const usedEls = new Set([...d.ProductElements.rows.filter(l => !plan.lineDeletes.includes(l)), ...plan.lines].map(l => l.ElementID));
    for (const el of plan.elements) if (!usedEls.has(el.ElementID)) { const r = rows.find(x => x.part === 'elements' && x.id === el.ElementID); if (r) { r.notes.push('Not used by any product yet'); } }
    for (const s of plan.sources) if (!s.failed && !(elPlan.has(s.elementId) || elById.has(s.elementId))) s.failed = true;

    const counts = { add: 0, update: 0, same: 0, skip: 0, error: 0 };
    for (const r of rows) counts[r.action]++;
    const byPart = Object.fromEntries(T.STRUCT_PARTS.map(p => [p.key, { add: 0, update: 0, same: 0, error: 0 }]));
    for (const r of rows) if (byPart[r.part] && r.action in byPart[r.part]) byPart[r.part][r.action]++;
    const tol = (T.num(def.tolerance) ?? 2) / 100;
    for (const p of preview) if (p.fileCost !== null && p.fileCost !== undefined && p.complete) { p.diff = p.fileCost ? (p.cost - p.fileCost) / p.fileCost : null; p.flag = p.diff !== null && Math.abs(p.diff) > tol + 1e-12; }
    return { rows, counts, byPart, plan, preview, variants: variantReport, tolerance: tol * 100,
      unknown: { supplier: [...unknown.supplier.values()], element: [...unknown.element.values()] },
      newSuppliers: plan.suppliers.map(s => s.name), flagged: preview.filter(p => p.flag).length };

    /** Cost, lead time and payment days of every product the import touches (and their variants), in the planned state */
    function costPreview() {
      const touched = new Set([...prodPlan.keys(), ...bomByProduct.keys()]);
      // products whose cost can change: those using an element whose sources or price breaks the file gives
      const changedEls = new Set([...srcPlan.values()].map(s => s.elementId));
      if (changedEls.size) for (const l of d.ProductElements.rows) if (changedEls.has(l.ElementID)) touched.add(l.ProductID);
      for (const p of d.Products.rows) if (p.ParentID && touched.has(p.ParentID)) touched.add(p.ProductID);
      // planned sources by element, with their first-break cost
      const plannedSources = new Map();
      const all = d.ElementSources.rows.filter(live).map(s => {
        const pl = srcPlan.get(`${s.ElementID}|${s.SupplierID}`);
        return pl ? Object.assign({}, s, { Currency: pl.currency, LeadTime: pl.lead, Status: pl.status, _breaks: pl.breaks || breaksOld.get(s.SourceID) }) : Object.assign({}, s, { _breaks: breaksOld.get(s.SourceID) });
      }).concat([...srcPlan.values()].filter(x => x.isNew && !x.failed).map(x => ({ SourceID: x.id, ElementID: x.elementId, SupplierID: x.supplierId, Currency: x.currency, LeadTime: x.lead, Status: x.status, _breaks: x.breaks })));
      for (const s of all) { if (!plannedSources.has(s.ElementID)) plannedSources.set(s.ElementID, []); plannedSources.get(s.ElementID).push(s); }
      const landedGBP = s => { const b = (s._breaks || [])[0]; return T.landedCost(s, d.rate, d.terms, d.today, b ? b.Cost : 0, d.vat).landed; };
      const payDays = id => T.num((supById.get(id) || {}).PaymentDays) || 0;
      const out = [];
      for (const pid of touched) {
        const prod = plannedProduct(pid);
        if (!prod || prod.Status === 'Deleted' || (prodPlan.get(pid) && prodPlan.get(pid).failed)) continue;
        const parent = prod.ParentID ? plannedProduct(prod.ParentID) : null;
        const lines = T.effectiveLines(prod, parent, id => linesOf(id));
        const cur = prod.Currency || d.base;
        let cost = 0, complete = lines.length > 0, lead = 0, pay = null;
        const missing = [];
        for (const l of lines) {
          const srcs = (plannedSources.get(l.row.ElementID) || []).filter(s => (s.Status || 'Active') === 'Active');
          let best = null, bc = -Infinity;
          for (const s of srcs) { const c = landedGBP(s); if (c > bc + 1e-12) { best = s; bc = c; } }
          if (!best) { complete = false; missing.push((elPlan.get(l.row.ElementID) || {}).name || (elById.get(l.row.ElementID) || {}).Name || l.row.ElementID); continue; }
          cost += bc / d.rate(cur) * (T.num(l.row.QtyPerProduct) || 0) * l.weight;
          lead = Math.max(lead, T.num(best.LeadTime) || 0);
          const pd = payDays(best.SupplierID); pay = pay === null ? pd : Math.min(pay, pd);
        }
        const e = prodPlan.get(pid);
        const margin = T.num(prod.Margin);
        out.push({ id: pid, sku: prod.SKU || '', name: prod.Name || '', variant: !!prod.ParentID, currency: cur, lines: lines.length, cost, complete, missing, lead, pay: pay || 0,
          margin: margin, ssp: null, fileCost: e ? e.fileCost : null, price: e ? e.price : null, isNew: e ? e.isNew : false });
      }
      return out.sort((a, b) => String(a.sku || a.name).localeCompare(String(b.sku || b.name)));
    }
  };
  function pick(obj, keys) { return Object.fromEntries(Object.keys(keys).map(k => [k, obj[k] ?? null])); }

  // ======================================================================= writing
  /** Writes a checked plan in load order, as one import that can be undone */
  T.runStructureImport = async function (store, checked, def, d, source) {
    const I = T._imp, P = checked.plan;
    const L = await I.startLog(store);
    // suppliers: new ones get the standard terms (as the Customers and suppliers import gives them)
    let created = 0;
    if (P.suppliers.length) {
      const made = await I.createEntities(store, d, L, P.suppliers.map(s => s.name), 'Supplier', def.newSupplierType || null);
      // createEntities gives the IDs; put each planned ID's rows onto the one it made
      const remap = new Map(P.suppliers.map(s => [s.id, made.get(s.name)]));
      for (const s of P.suppliers) if (s.typeId && s.typeId !== def.newSupplierType) await store.updateRows('Entities', 'EntityID', [{ key: remap.get(s.id), values: { TypeID: s.typeId } }]);
      for (const s of P.suppliers) if (s.status) await store.updateRows('Entities', 'EntityID', [{ key: remap.get(s.id), values: { Status: s.status } }]);
      for (const s of P.sources) if (remap.has(s.supplierId)) s.supplierId = remap.get(s.supplierId);
      created = made.size;
    }
    const upd = async (table, key, list) => {
      if (!list.length) return;
      await store.updateRows(table, key, list.map(u => ({ key: u.key, values: u.values })));
      for (const u of list) L.log(table, u.key, 'Updated', u.before);
    };
    const add = async (table, key, list) => { if (!list.length) return; await store.addRows(table, list); for (const r of list) L.log(table, r[key], 'Added'); };
    const remove = async (table, key, list) => { if (!list.length) return; await store.deleteRows(table, key, list.map(r => r[key])); for (const r of list) L.log(table, r[key], 'Removed', r); };
    await upd('Entities', 'EntityID', P.supplierUpdates);
    await add('ElementTypes', 'Type', P.types.map(t => Object.assign({ Stocked: null, AccountID: null }, t)).map(t => filterCols(t, d.typeCols)));
    await upd('ElementTypes', 'Type', P.typeUpdates);
    await add('Elements', 'ElementID', P.elements.map(e => filterCols(e, d.elementCols)));
    await upd('Elements', 'ElementID', P.elementUpdates);
    const hasMirror = d.sourceCols.has('Q1');
    await add('ElementSources', 'SourceID', P.sources.filter(s => !s.failed).map(s => filterCols(Object.assign({ SourceID: s.id, ElementID: s.elementId, SupplierID: s.supplierId, LeadTime: s.lead ?? 0, Currency: s.currency, Status: s.status || 'Active' },
      hasMirror ? T.mirrorBreaks(s.breaks) : {}), d.sourceCols)));
    await upd('ElementSources', 'SourceID', P.sourceUpdates);
    if (d.SourcePrices) { await remove('SourcePrices', 'PriceID', P.priceDeletes); await add('SourcePrices', 'PriceID', P.prices); }
    // products: main products before their variants
    const isVariant = p => p.ParentID ? 1 : 0;
    await add('Products', 'ProductID', P.products.slice().sort((a, b) => isVariant(a) - isVariant(b)));
    await upd('Products', 'ProductID', P.productUpdates);
    await remove('ProductElements', 'ProductElementID', P.lineDeletes);
    await add('ProductElements', 'ProductElementID', P.lines);
    if (d.OpeningStock) { await remove('OpeningStock', 'OpeningID', P.openingDeletes); await add('OpeningStock', 'OpeningID', P.opening); }
    const addedN = P.types.length + P.elements.length + P.sources.length + P.products.length;
    const updatedN = P.typeUpdates.length + P.elementUpdates.length + P.sourceUpdates.length + P.productUpdates.length + P.supplierUpdates.length +
      new Set(P.lines.map(l => l.ProductID)).size + new Set(P.prices.map(p => p.SourceID)).size;
    return I.finishLog(store, L, 'Structure', source, addedN, updatedN, created);
  };
  function filterCols(rec, cols) { if (!cols || !cols.size) return rec; return Object.fromEntries(Object.entries(rec).filter(([k]) => cols.has(k))); }

  // ======================================================================= template and export (Import sheets)
  /** The pack as rows per part, from what's in the workbook now (for a round trip) */
  T.structureExport = function (d) {
    const live = r => r.Status !== 'Deleted';
    const el = T.byKey(d.Elements.rows, 'ElementID'), ent = T.byKey(d.Entities.rows, 'EntityID'), prod = T.byKey(d.Products.rows, 'ProductID');
    const acc = T.byKey(d.Accounts ? d.Accounts.rows : [], 'AccountID');
    const eref = id => { const e = el.get(id); return e ? (filled(e.Code) ? e.Code : e.Name) : id; };
    const accText = id => (id && acc.get(id) ? T.accountLabel(acc.get(id)) : '');
    const breaks = T.priceBreaks(d.ElementSources.rows, d.SourcePrices ? d.SourcePrices.rows : []);
    const usedSup = new Set(d.ElementSources.rows.map(s => s.SupplierID));
    const types = T.byKey(d.EntityTypes.rows, 'TypeID');
    const srcs = d.ElementSources.rows.filter(live).filter(s => el.has(s.ElementID));
    return {
      suppliers: d.suppliers.filter(s => live(s) && usedSup.has(s.EntityID)).map(s => [s.Name, (types.get(s.TypeID) || {}).Type || '', s.Status || '']),
      types: d.ElementTypes.rows.filter(t => t.Type).map(t => [t.Type, t.Stocked || '', accText(t.AccountID)]),
      elements: d.Elements.rows.filter(live).map(e => [e.Code || '', e.Name, e.Type || '', e.Description || '', e.Status || '', e.Stocked || '', accText(e.AccountID)]),
      sources: srcs.map(s => [eref(s.ElementID), (ent.get(s.SupplierID) || {}).Name || '', T.num(s.LeadTime) ?? '', s.Currency || '', s.Status || '']),
      prices: srcs.flatMap(s => (breaks.get(s.SourceID) || []).map(b => [eref(s.ElementID), (ent.get(s.SupplierID) || {}).Name || '', b.MinQty, b.Cost])),
      products: d.Products.rows.filter(live).sort((a, b) => (a.ParentID ? 1 : 0) - (b.ParentID ? 1 : 0)).map(p => [p.SKU || '', p.Name, p.Description || '', p.Status || '', p.Currency || '',
        T.num(p.Margin) !== null ? +(T.num(p.Margin) * 100).toFixed(4) : '', '', p.ParentID ? ((prod.get(p.ParentID) || {}).SKU || (prod.get(p.ParentID) || {}).Name || '') : '',
        p.OptionNames || '', p.OptionValues || '', p.ParentID ? (T.num(p.PackQty) ?? '') : '', '']),
      bom: d.ProductElements.rows.filter(l => prod.has(l.ProductID) && live(prod.get(l.ProductID))).map(l => [(prod.get(l.ProductID) || {}).SKU || (prod.get(l.ProductID) || {}).Name, eref(l.ElementID), T.num(l.QtyPerProduct) ?? '']),
      opening: d.OpeningStock ? d.OpeningStock.rows.map(o => [eref(o.ElementID), T.num(o.Qty) ?? '', T.num(o.UnitCost) ?? '', o.Currency || '']) : []
    };
  };
  const impTable = p => 'Imp' + p.label.replace(/[^A-Za-z]/g, '');
  /** Puts the Import sheets (one table per part) in this workbook: empty (the template) or filled (export). */
  T.writeStructureSheets = async function (store, d, filled_) {
    const data = filled_ ? T.structureExport(d) : null;
    for (const p of T.STRUCT_PARTS) {
      const cols = p.fields.map(f => f.label);
      await store.ensureTable(p.sheet, impTable(p), cols, `Import: ${p.label}`, 'Antic import pack: fill in this table, then Import data › Product structure › Use the Import sheets. Use your own codes and names, never Antic’s IDs.');
      const rows = data ? data[p.key].map(r => Object.fromEntries(cols.map((c, i) => [c, r[i] === '' ? null : r[i]]))) : [];
      await store.replaceRows(impTable(p), rows);
    }
  };
  /** The Import sheets as tabs, or null when this workbook has none */
  T.readStructureSheets = async function (store) {
    const tabs = [];
    for (const p of T.STRUCT_PARTS) {
      let t;
      try { t = (await store.loadTables([impTable(p)]))[impTable(p)]; } catch (e) { continue; }
      if (!t || !t.rows.length) continue;
      tabs.push({ name: p.label, rows: [t.columns].concat(t.rows.map(r => t.columns.map(c => r[c]))) });
    }
    return tabs.length ? tabs : null;
  };

  // ======================================================================= reading .xlsx files (no library)
  /** The sheets of an .xlsx file: [{ name, rows }] (dates come as serial numbers). Needs DecompressionStream. */
  T.readXlsx = async function (buffer) {
    const u8 = new Uint8Array(buffer), dv = new DataView(buffer);
    let eocd = -1;
    for (let i = u8.length - 22; i >= Math.max(0, u8.length - 66000); i--) if (dv.getUint32(i, true) === 0x06054b50) { eocd = i; break; }
    if (eocd < 0) throw new Error('This isn’t an .xlsx file (or it’s damaged)');
    const count = dv.getUint16(eocd + 10, true);
    let p = dv.getUint32(eocd + 16, true);
    const files = new Map();
    for (let i = 0; i < count; i++) {
      const method = dv.getUint16(p + 10, true), csize = dv.getUint32(p + 20, true);
      const nlen = dv.getUint16(p + 28, true), xlen = dv.getUint16(p + 30, true), clen = dv.getUint16(p + 32, true), off = dv.getUint32(p + 42, true);
      const name = new TextDecoder().decode(u8.subarray(p + 46, p + 46 + nlen));
      files.set(name, { method, csize, off });
      p += 46 + nlen + xlen + clen;
    }
    const read = async name => {
      const f = files.get(name); if (!f) return null;
      const start = f.off + 30 + dv.getUint16(f.off + 26, true) + dv.getUint16(f.off + 28, true);
      const data = u8.subarray(start, start + f.csize);
      if (f.method === 0) return new TextDecoder().decode(data);
      const stream = new Blob([data]).stream().pipeThrough(new DecompressionStream('deflate-raw'));
      return new TextDecoder().decode(await new Response(stream).arrayBuffer());
    };
    const xml = s => new DOMParser().parseFromString(s, 'application/xml');
    const wb = xml(await read('xl/workbook.xml'));
    const rels = xml(await read('xl/_rels/workbook.xml.rels'));
    const target = {};
    for (const r of rels.getElementsByTagName('Relationship')) target[r.getAttribute('Id')] = r.getAttribute('Target');
    const ssText = await read('xl/sharedStrings.xml');
    const shared = ssText ? [...xml(ssText).getElementsByTagName('si')].map(si => [...si.getElementsByTagName('t')].map(t => t.textContent).join('')) : [];
    const col = ref => { const m = /^([A-Z]+)/.exec(ref); let n = 0; for (const ch of m[1]) n = n * 26 + ch.charCodeAt(0) - 64; return n - 1; };
    const out = [];
    for (const s of wb.getElementsByTagName('sheet')) {
      const rid = s.getAttribute('r:id') || s.getAttributeNS('http://schemas.openxmlformats.org/officeDocument/2006/relationships', 'id');
      let path = target[rid] || ''; path = path.startsWith('/') ? path.slice(1) : 'xl/' + path.replace(/^\.\//, '');
      const sx = await read(path); if (!sx) continue;
      const rows = [];
      for (const r of xml(sx).getElementsByTagName('row')) {
        const ri = (+r.getAttribute('r') || rows.length + 1) - 1, cells = [];
        for (const c of r.getElementsByTagName('c')) {
          const t = c.getAttribute('t'), v = c.getElementsByTagName('v')[0];
          let val = null;
          if (t === 's') val = v ? shared[+v.textContent] : null;
          else if (t === 'inlineStr') val = [...c.getElementsByTagName('t')].map(x => x.textContent).join('');
          else if (t === 'str') val = v ? v.textContent : null;
          else if (t === 'b') val = v ? v.textContent === '1' : null;
          else val = v ? Number(v.textContent) : null;
          cells[col(c.getAttribute('r'))] = val;
        }
        rows[ri] = Array.from(cells, x => (x === undefined ? null : x));
      }
      out.push({ name: s.getAttribute('name'), rows: Array.from(rows, r => r || []) });
    }
    return out;
  };

  // ======================================================================= the target
  T.IMPORT_TARGETS.Structure = {
    label: 'Product structure', area: 'products', one: 'record', many: 'records', custom: true, multiFile: true,
    accept: '.xlsx,.csv,.txt,.tsv,text/csv,text/plain',
    hint: 'Products with everything their cost depends on (elements, sources, price breaks, bill of materials, variants). Use an import pack (one tab per table: Suppliers, Element types, Elements, Sources, Price breaks, Products, Bill of materials, Opening stock) as an .xlsx file, several CSV files or the Import sheets in this workbook; or one flat sheet with a row per product × element × supplier. Use your own codes and names. For a product or source in the file, its bill of materials or price breaks are replaced by the file’s.',
    fields: T.STRUCT_FLAT_FIELDS,
    load: T.loadStructureImportData, run: (store, checked, def, d, source) => T.runStructureImport(store, checked, def, d, source),
    fresh: d => ({ fixed: { Margin: '50', ElementType: (d.ElementTypes.rows[0] || {}).Type || '', Currency: d.base || 'GBP', Status: 'Active' }, createSuppliers: false,
      newSupplierType: (d.EntityTypes.rows.find(t => t.Relationship === 'Supplier') || {}).TypeID || '', variantLines: 'full', tolerance: 2, tabParts: {}, tabMaps: {}, aliases: { supplier: {}, element: {} } }),
    unknownKinds: [
      { kind: 'supplier', title: 'Suppliers', idKey: 'EntityID', list: d => d.suppliers, create: def => (def.createSuppliers ? 'Create as a new supplier' : null), none: 'Not matched (its rows are left out)' },
      { kind: 'element', title: 'Elements', idKey: 'ElementID', list: d => d.Elements.rows.filter(e => e.Status !== 'Deleted').map(e => Object.assign({}, e, { Name: filled(e.Code) ? `${e.Code} · ${e.Name}` : e.Name })), none: 'A new element / not matched' }],
    columns: [['Table', r => r.table], ['Record', r => r.label || '']],
    created: c => (c.newSuppliers.length ? ` and create ${c.newSuppliers.length} supplier${c.newSuppliers.length > 1 ? 's' : ''}` : '')
  };
})(window.T);

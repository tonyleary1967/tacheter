/* Antic add-in: Business parameters screen. Reads and writes the named cells on the Model Parameters Dashboard.
 * T.parameterForm(opts) is the same form for other groups of named cells (Payroll settings). */
window.T = window.T || {};
T.screens = T.screens || {};

(function (T) {
  'use strict';
  const { h } = T;

  /** A form over named cells. opts: { groups, lead, prepare(store), extra(store, reload) -> element or null } */
  T.parameterForm = opts => {
   const view = {
    async mount(root, store) {
      if (opts.prepare) await opts.prepare(store);
      // optional parameters live outside the Dashboard (StockLossPct is on the Stock sheet): left out if the workbook lacks them
      const missing = new Set();
      for (const it of opts.groups.flatMap(g => g.items)) if (it.optional) { try { await store.readValues([it.ref]); } catch (e) { missing.add(it.ref); } }
      const groups = opts.groups.map(g => Object.assign({}, g, { items: g.items.filter(it => !missing.has(it.ref)) }));
      const items = groups.flatMap(g => g.items);
      const refs = items.map(i => i.ref).concat(items.map(i => i.pair).filter(Boolean));
      const [values, fx] = await Promise.all([store.readValues(refs), store.loadTables(['Fx'])]);
      const currencies = fx.Fx.rows.map(r => r.Currency).filter(Boolean);
      const kinds = Object.assign({}, ...items.map(i => ({ [i.ref]: i.kind })), T.PARAMETER_PAIRS);

      const original = Object.assign({}, values);
      const edited = Object.assign({}, values);
      const errors = {};

      // ---------- conversions between stored value and what the user types ----------
      const toInput = (ref, v) => {
        switch (kinds[ref]) {
          case 'pct': return v === null || v === '' ? '' : +(Number(v) * 100).toFixed(4);
          case 'date': return T.serialToIso(v);
          default: return v ?? '';
        }
      };
      const fromInput = (ref, raw) => {
        const kind = kinds[ref];
        if (kind === 'date') { const s = T.isoToSerial(raw); if (s === null) throw new Error('Enter a date'); return s; }
        if (kind === 'yesno' || kind === 'currency') return raw;
        const n = T.num(raw);
        if (n === null) throw new Error('Enter a number');
        if (kind === 'days' && (n < 0 || n !== Math.round(n))) throw new Error('Enter whole days, 0 or more');
        if (kind === 'pct') return n / 100;
        return n;
      };

      // ---------- layout ----------
      const saveBtn = h('button.primary', { onclick: save, disabled: true }, 'Save changes');
      const resetBtn = h('button', { onclick: reset, disabled: true }, 'Undo changes');
      const status = h('span.status');
      const form = h('div.param-groups');
      const extra = opts.extra ? await opts.extra(store, () => view.mount(root, store)) : null;
      root.replaceChildren(
        h('p.lead', opts.lead),
        form,
        extra || '',
        h('div.action-bar', status, h('span.spacer'), resetBtn, saveBtn)
      );

      function field(ref, kind, labelText, opts = {}) {
        const id = 'p_' + ref.replace(/\W/g, '_');
        let input;
        if (kind === 'yesno') {
          input = h('select', { id }, ['NO', 'YES'].map(o => h('option', { value: o, selected: edited[ref] === o }, o === 'YES' ? 'Yes' : 'No')));
        } else if (kind === 'currency') {
          input = h('select', { id }, currencies.map(c => h('option', { value: c, selected: edited[ref] === c }, c)));
        } else {
          input = h('input', { id, type: kind === 'date' ? 'date' : 'text', inputmode: kind === 'date' ? null : 'decimal', value: toInput(ref, edited[ref]) });
        }
        const suffix = { pct: '%', days: 'days', money: '£' }[kind];
        const err = h('span.field-error');
        input.addEventListener(kind === 'yesno' || kind === 'currency' || kind === 'date' ? 'change' : 'input', () => {
          try {
            edited[ref] = fromInput(ref, input.value);
            delete errors[ref]; err.textContent = ''; input.classList.remove('invalid');
          } catch (e) {
            errors[ref] = e.message; err.textContent = e.message; input.classList.add('invalid');
          }
          refresh();
        });
        const wrap = h('div.input-wrap' + (kind === 'money' ? '.prefix' : ''),
          kind === 'money' ? h('span.affix', '£') : null, input, suffix && kind !== 'money' ? h('span.affix', suffix) : null);
        return h('div.field' + (opts.compact ? '.compact' : ''),
          labelText ? h('label', { for: id }, labelText) : null, wrap, err);
      }

      function render() {
        T.clear(form);
        for (const g of groups) {
          form.append(h('section.card',
            h('h2', g.title),
            g.items.map(it => h('div.param-row',
              h('div.param-main',
                field(it.ref, it.kind, it.label),
                it.pair ? field(it.pair, 'pct', 'Rate', { compact: true }) : null
              ),
              it.help ? h('p.help', it.help) : null
            ))
          ));
        }
      }

      function changedRefs() {
        return Object.keys(edited).filter(r => String(edited[r]) !== String(original[r]));
      }
      function refresh() {
        const changed = changedRefs();
        const hasErrors = Object.keys(errors).length > 0;
        saveBtn.disabled = !changed.length || hasErrors;
        resetBtn.disabled = !changed.length;
        status.textContent = hasErrors ? 'Fix the highlighted values' : changed.length ? `${changed.length} unsaved change${changed.length > 1 ? 's' : ''}` : '';
        status.className = 'status' + (hasErrors ? ' bad' : '');
      }
      function reset() {
        Object.assign(edited, original);
        for (const k of Object.keys(errors)) delete errors[k];
        render(); refresh();
      }
      async function save() {
        const changed = changedRefs();
        saveBtn.disabled = true; status.textContent = 'Saving…';
        try {
          await store.writeValues(Object.fromEntries(changed.map(r => [r, edited[r]])));
          Object.assign(original, edited);
          refresh();
          T.toast(`Saved ${changed.length} parameter${changed.length > 1 ? 's' : ''}`);
        } catch (e) {
          status.textContent = 'Couldn’t save: ' + (e.message || e); status.className = 'status bad';
          saveBtn.disabled = false;
        }
      }

      render(); refresh();
      return { isDirty: () => changedRefs().length > 0 };
    }
   };
   return view;
  };

  T.screens.parameters = T.parameterForm({
    groups: T.PARAMETER_GROUPS,
    lead: 'The settings of the business that the whole forecast uses. What-if changes to prices, costs, pay and payment timing are on Modelling › Adjusters, and the NI thresholds are on Payroll › Payroll settings.',
    async prepare(store) { if (T.ensureStockTables) { try { await T.ensureStockTables(store); } catch (e) { /* view only or older workbook */ } } },
    extra: (store, reload) => T.factoringMoveCard(store, reload)
  });

  // ---------- the old Dashboard factoring → a Factoring default term ----------
  const pct = v => +(Number(v) * 100).toFixed(4);
  /** What moving the Dashboard factoring would do: null when there's nothing to move */
  T.factoringMovePlan = function (values, d) {
    const fd = Number(values.Factor_OnDelivery) || 0, fs = Number(values.Factor_OnSettlement) || 0;
    if (fd + fs <= 0) return null;
    const typeName = new Map(((d.TermTypes || {}).rows || []).map(t => [t.TermTypeID, t.TermType]));
    const termById = new Map(d.CommercialTerms.rows.map(t => [t.TermID, t]));
    const isFactoring = id => { const t = termById.get(id); return !!t && (t.TermType || typeName.get(t.TermTypeID)) === 'Factoring'; };
    const existing = d.DefaultTerms.rows.find(r => r.Relationship === 'Customer' && !r.TypeID && isFactoring(r.TermID));
    const caseRows = ((d.CaseValues || {}).rows || []).filter(v => T.FACTORING_PARAMS.includes(v.Parameter));
    return { fd, fs, fee: +Math.max(0, 1 - fd - fs).toFixed(8), over: fd + fs > 1, existing: existing || null, caseRows };
  };
  /** Creates the term and the default (all customers), carries case values over, and sets the Dashboard values to 0 */
  T.moveFactoringToTerm = async function (store, values, d) {
    const plan = T.factoringMovePlan(values, d);
    if (!plan) return null;
    let termId = null;
    if (!plan.existing) {
      termId = T.nextId(d.CommercialTerms.rows.map(t => t.TermID), T.IDS.term.prefix, T.IDS.term.width);
      const pids = d.TermParameters.rows.map(p => p.TermParamID);
      const pid = () => { const id = T.nextId(pids, T.IDS.termParam.prefix, T.IDS.termParam.width); pids.push(id); return id; };
      const typeId = (d.TermTypes.rows.find(t => t.TermType === 'Factoring') || {}).TermTypeID || null;
      await store.addRows('CommercialTerms', [{ TermID: termId, TermTypeID: typeId, AppliesTo: 'Customer',
        Name: `Factoring - ${pct(plan.fd)}% advance, ${pct(plan.fee)}% fee`, Description: 'Moved from the business parameters (factored on delivery and on settlement)' }]);
      await store.addRows('TermParameters', [
        { TermParamID: pid(), TermID: termId, ParameterName: 'Advance', ParameterValue: plan.fd, Unit: '%' },
        { TermParamID: pid(), TermID: termId, ParameterName: 'Fee', ParameterValue: plan.fee, Unit: '%' }]);
      const did = T.nextId(d.DefaultTerms.rows.map(r => r.DefaultTermID), T.IDS.defaultTerm.prefix, T.IDS.defaultTerm.width);
      await store.addRows('DefaultTerms', [{ DefaultTermID: did, Relationship: 'Customer', TypeID: null, TermID: termId, Start: null, End: null }]);
      // a case that changed the Dashboard factoring changes the term's Advance and Fee instead
      const byCase = new Map();
      for (const v of plan.caseRows) { if (!byCase.has(v.CaseID)) byCase.set(v.CaseID, {}); byCase.get(v.CaseID)[v.Parameter] = Number(v.Value) || 0; }
      const vids = d.CaseValues.rows.map(v => v.CaseValueID);
      const vid = () => { const id = T.nextId(vids, T.IDS.caseValue.prefix, T.IDS.caseValue.width); vids.push(id); return id; };
      const adds = [];
      for (const [caseId, c] of byCase) {
        const a = 'Factor_OnDelivery' in c ? c.Factor_OnDelivery : plan.fd, b = 'Factor_OnSettlement' in c ? c.Factor_OnSettlement : plan.fs;
        adds.push({ CaseValueID: vid(), CaseID: caseId, Parameter: T.termCaseRef(termId, 'Advance'), Value: a },
          { CaseValueID: vid(), CaseID: caseId, Parameter: T.termCaseRef(termId, 'Fee'), Value: +Math.max(0, 1 - a - b).toFixed(8) });
      }
      if (adds.length) await store.addRows('CaseValues', adds);
    }
    if (plan.caseRows.length) await store.deleteRows('CaseValues', 'CaseValueID', plan.caseRows.map(v => v.CaseValueID));
    await store.writeValues({ Factor_OnDelivery: 0, Factor_OnSettlement: 0 });
    return { termId, plan };
  };
  /** The card on Business parameters, shown only while the Dashboard still holds factoring values */
  T.factoringMoveCard = async function (store, reload) {
    let values;
    try { values = await store.readValues(T.FACTORING_PARAMS); } catch (e) { return null; }
    if ((Number(values.Factor_OnDelivery) || 0) + (Number(values.Factor_OnSettlement) || 0) <= 0) return null;
    await T.ensureTermTables(store);
    const load = async () => {
      const d = await store.loadTables(['CommercialTerms', 'TermParameters', 'TermTypes', 'DefaultTerms']);
      try { Object.assign(d, await store.loadTables(['CaseValues'])); } catch (e) { d.CaseValues = { rows: [] }; }
      return d;
    };
    const d = await load();
    const plan = T.factoringMovePlan(values, d);
    const btn = h('button.primary', { 'data-write': '', onclick: run }, plan.existing ? 'Clear the old values' : 'Move to a default term');
    const msg = h('span.status');
    async function run() {
      btn.disabled = true; msg.textContent = 'Moving…';
      try {
        const r = await T.moveFactoringToTerm(store, values, await load());
        T.toast(r && r.termId ? `Factoring is now the default term ${r.termId} for all customers` : 'Cleared the old factoring values');
        await reload();
      } catch (e) { msg.textContent = 'Couldn’t move it: ' + (e.message || e); msg.className = 'status bad'; btn.disabled = false; }
    }
    return h('section.card.notice',
      h('h2', 'Factoring has moved to the contract terms'),
      h('p', `This workbook still has factoring in its business parameters: ${pct(plan.fd)}% paid on delivery and ${pct(plan.fs)}% on settlement, so the factor’s fee is ${pct(plan.fee)}%. `,
        'Factoring is now a contract term, so it can differ by customer or customer type.'),
      plan.over ? h('p.bad', 'These add up to more than 100%: the fee will be set to 0%. Check the term afterwards.') : null,
      plan.existing
        ? h('p', `There is already a Factoring default term for all customers (${plan.existing.TermID}), so these old values have no effect. Clearing them changes no figures.`)
        : h('p', 'Moving creates a Factoring term with these values and makes it the default for all customers (Commercial terms › Default terms). ',
          'Customers and customer types with their own Factoring term keep it. The figures don’t change.',
          plan.caseRows.length ? ` Cases that changed factoring will change the new term instead (${plan.caseRows.length} value${plan.caseRows.length === 1 ? '' : 's'}).` : ''),
      h('div.action-bar', msg, h('span.spacer'), btn));
  };
})(window.T);

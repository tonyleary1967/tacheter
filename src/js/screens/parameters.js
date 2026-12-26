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

      // a yes/no is held as YES or NO; a blank setting shows its default
      for (const it of items) {
        if ((values[it.ref] === null || values[it.ref] === undefined || values[it.ref] === '') && it.dflt !== undefined) values[it.ref] = it.dflt;
        if (it.kind === 'yesno') values[it.ref] = T.vatYes(values[it.ref]) ? 'YES' : 'NO';
        if (it.blankOk && (values[it.ref] === undefined || values[it.ref] === null)) values[it.ref] = '';
      }
      const blankOk = new Set(items.filter(it => it.blankOk).map(it => it.ref));

      const original = Object.assign({}, values);
      const edited = Object.assign({}, values);
      const errors = {};

      // ---------- conversions between stored value and what the user types ----------
      const toInput = (ref, v) => {
        switch (kinds[ref]) {
          case 'pct': return v === null || v === '' ? '' : +(Number(v) * 100).toFixed(4);
          case 'date': return v === '' ? '' : T.serialToIso(v);
          default: return v ?? '';
        }
      };
      const fromInput = (ref, raw) => {
        const kind = kinds[ref];
        if (blankOk.has(ref) && String(raw).trim() === '') return '';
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
              it.help ? h('p.help', it.help) : null,
              it.note ? h('p.help.param-note', { 'data-note': it.ref }) : null
            )),
            g.help ? h('p.help.group-help', g.help) : null
          ));
        }
      }

      function changedRefs() {
        return Object.keys(edited).filter(r => String(edited[r]) !== String(original[r]));
      }
      function refresh() {
        // live notes worked out from the values being edited (e.g. the factor's fee)
        for (const it of items) if (it.note) { const el = form.querySelector('[data-note="' + it.ref + '"]'); if (el) { try { el.textContent = it.note(edited); } catch (e) { el.textContent = ''; } } }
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
          if (opts.saved) await opts.saved(store, changed, edited);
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
    /** a change of VAT registration changes product costs: bring an older workbook's cost formulas up to date */
    async saved(store, changed, values) {
      if (!changed.some(r => r === 'VatRegistered' || r === 'VatRegisteredFrom')) return;
      try { const found = await T.costFormulaGaps(store); if (found.length) await T.updateCostFormulas(store, found); }
      catch (e) { console.warn('Cost formulas not updated', e); T.toast('Saved, but the product cost formulas couldn’t be updated: open Products and click “Update it now”', 'bad'); }
    },
    async prepare(store) { await T.ensureVat(store); if (T.ensureStockTables) { try { await T.ensureStockTables(store); } catch (e) { /* view only or older workbook */ } } }
  });

})(window.T);

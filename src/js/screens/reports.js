/* Antic add-in: Reports screen - builds the Ledger (Build model) and shows the headline figures
 * for a scenario. The report sheets themselves are Excel formulas over the Ledger table. */
window.T = window.T || {};
T.screens = T.screens || {};

(function (T) {
  'use strict';
  const { h } = T;
  const INPUT_TABLES = ['Orders', 'Overheads', 'Accounts', 'AccountGroups', 'Employees', 'Funding', 'Scenarios', 'Entities', 'AppliedFx', 'Cases', 'CaseValues', 'Products', 'ProductElements', 'ElementSources', 'Elements'];
  const TERM_TABLES = ['CommercialTerms', 'TermParameters', 'TermTypes', 'EntityContracts', 'DefaultTerms', 'StockPurchases', 'OpeningStock', 'SourcePrices', 'StockRules', 'StockAdjustments', 'ElementTypes'];   // optional: older workbooks may lack them
  const PARAMS = ['_PlanStart', 'Plan_End', 'OPENING_BANK', 'VatRate', 'SP_Adjust', 'CP_Adjust', 'OOC_Adjust', 'Mktg_Adjust',
    '_DebtorDelay', '_CreditorDelay', 'Factor_OnDelivery', 'Factor_OnSettlement', 'MarketingSpendPct', 'Pay_Adjust', '_NIEmployer', '_NIEmployerRate', 'ReportingCurrency'];
  const BUILT = "'Ledger'!F2", PRINT = "'Ledger'!F3";
  const FORMATS = { Period: 'mmm yyyy', CashPeriod: 'mmm yyyy', Amount: '#,##0.00;[Red]-#,##0.00', VAT: '#,##0.00;[Red]-#,##0.00', Cash: '#,##0.00;[Red]-#,##0.00', Saving: '#,##0.00;[Red]-#,##0.00' };

  /** Everything Build model reads: { tables, values }. step(text) shows where it has got to, so a slow step can be told apart.
   *  Also used by the Stock screen to work out the planned purchases. */
  T.readModelInputs = async function (store, step) {
    step = step || (async () => {});
    await step('Checking tables…');
    await T.ensureCaseTables(store);
    await T.ensureTermTables(store);
    try { await T.ensureStockTables(store); } catch (e) { console.warn('Stock tables not added', e); }
    await T.ensureVat(store);
    await step('Reading orders and products…');
    const tables = await store.loadTables(INPUT_TABLES);
    // contract terms (live) and stock: older workbooks may lack some of these tables
    await step('Reading contract terms…');
    for (const n of TERM_TABLES) { try { Object.assign(tables, await store.loadTables([n])); } catch (e) { /* not there */ } }
    await step('Reading parameters…');
    const values = await store.readValues(PARAMS);
    Object.assign(values, await T.readVat(store));   // the VAT settings (older workbooks: registered)
    // the planned stock loss (a name on the Stock sheet, so older workbooks may lack it)
    if (T.readStockLoss) { const loss = await T.readStockLoss(store); values[T.STOCK_LOSS_NAME] = loss || 0; }
    return { tables, values };
  };

  T.screens.reports = {
    async mount(root, store) {
      let inputs, ledger = null, built = null, scenario = 'Budget', version = '', caseName = T.BASE_CASE;
      const readInputs = step => T.readModelInputs(store, step);
      async function readBuildInfo() {
        try {
          const r = await store.readValues([BUILT, PRINT]);
          // Excel turns the "dd/mm/yyyy hh:mm" stamp into a date number: show it as a date and time again
          let when = r[BUILT];
          if (typeof when === 'number' && when > 1) { const mins = Math.round((when % 1) * 1440); when = `${T.formatDate(Math.floor(when))} ${String(Math.floor(mins / 60)).padStart(2, '0')}:${String(mins % 60).padStart(2, '0')}`; }
          return { when, print: r[PRINT] };
        } catch (e) { return { when: null, print: null }; }
      }
      async function loadLedger() {
        try { const t = await store.loadTables(['Ledger']); return t.Ledger.rows; } catch (e) { return null; }
      }

      const status = h('div.card');
      const pickers = h('div.toolbar');
      const summary = h('div');
      root.replaceChildren(
        h('p.lead', 'Build model turns the orders, overheads, payroll and funding into the monthly Ledger. The report sheets in Excel read from it.'),
        status, pickers, summary);

      function renderStatus(message, kind) {
        const current = T.ledgerFingerprint(inputs);
        const fresh = built && built.print === current;
        T.clear(status).append(...[
          h('div.detail-head', h('h3', 'Ledger'), h('span.spacer'),
            h('button.primary#build', { onclick: build }, built && built.when ? 'Rebuild model' : 'Build model')),
          h('p', built && built.when
            ? [`Last built ${built.when}. `, fresh ? h('span.badge.customer', 'Up to date') : h('span.badge.warn', 'Out of date - data or parameters have changed')]
            : 'Not built yet.'),
          message ? h('p.small' + (kind === 'bad' ? '.status.bad' : '.muted'), message) : null,
          built && built.when && !store.online ? h('div.report-links', h('span.muted.small', 'Open: '),
            ['P&L', 'Income & expenditure', 'Cash flow', 'Balance sheet', 'Ledger'].map(s => h('button.link', { onclick: () => store.activateSheet(s).catch(e => T.toast(e.message || String(e), 'bad')) }, s))) : null].filter(Boolean));
      }

      async function build() {
        if (T.licenceStops()) return;
        const btn = status.querySelector('#build'); btn.disabled = true;
        // each step is shown, with a pause so the panel redraws before a long step starts
        const step = text => { btn.textContent = text; return new Promise(r => setTimeout(r, 30)); };
        try {
          if (store.serverBuild) {
            // Antic online: the model is built on the server, then the Ledger is read back for the summary
            const job = await store.serverBuild(step);
            await step('Reading the Ledger…');
            inputs = await readInputs(step);
            ledger = await loadLedger();
            built = await readBuildInfo();
            renderStatus(`${job.rows.toLocaleString('en-GB')} rows written on the server for ${job.cases.length === 1 ? 'Base only' : job.cases.join(', ')} in ${job.seconds.toFixed(1)} s.`);
            T.toast('Model built');
            renderPickers(); renderSummary();
            return;
          }
          inputs = await readInputs(step);
          // Base (the Dashboard values) and every active case
          await step('Modelling Base…');
          const result = T.buildLedger(inputs);
          const sets = T.caseValueSets(inputs.tables.Cases, inputs.tables.CaseValues, inputs.values);
          for (const cs of sets) {
            await step(`Modelling ${cs.name}…`);
            const r = T.buildLedger({ tables: inputs.tables, values: cs.values }, { caseName: cs.name, baseValues: inputs.values });
            result.rows.push(...r.rows);
          }
          result.cases = [T.BASE_CASE, ...sets.map(s => s.name)];
          await step(`Writing ${result.rows.length.toLocaleString('en-GB')} Ledger rows…`);
          await store.ensureTable('Ledger', 'Ledger', T.LEDGER_COLUMNS, 'Ledger - every amount in the model by month',
            'Built by Antic (Reports > Build model). Do not type here: it is replaced on each build. Amount = P&L (income +, cost -); Cash = money in (+) or out (-).');
          await store.ensureColumns('Ledger', T.LEDGER_COLUMNS);   // tables built before the detail columns existed
          await store.replaceRows('Ledger', result.rows, FORMATS);
          const when = new Date();
          const stamp = `${T.formatDate(T.dateToSerial(new Date(Date.UTC(when.getFullYear(), when.getMonth(), when.getDate()))))} ${String(when.getHours()).padStart(2, '0')}:${String(when.getMinutes()).padStart(2, '0')}`;
          await store.writeValues({ "'Ledger'!E2": 'Last built', [BUILT]: stamp, "'Ledger'!E3": 'Fingerprint', [PRINT]: T.ledgerFingerprint(inputs) });
          built = { when: stamp, print: T.ledgerFingerprint(inputs) };
          ledger = result.rows;
          btn.textContent = 'Writing reports…';
          await store.setNames(T.REPORT_NAMES);   // replaced each build, so formula changes reach older workbooks
          for (const spec of T.reportSheets(ledger, inputs.values, stamp, { cogsOrder: T.cogsLineOrder ? T.cogsLineOrder(inputs.tables.AccountGroups ? inputs.tables.AccountGroups.rows : []) : [] })) {
            btn.textContent = `Writing ${spec.sheet}…`;
            try { await store.writeSheet(spec); }
            catch (e) { throw new Error(`${spec.sheet} sheet: ${e.message || e}`); }
          }
          // saved reports that were sent to a sheet are refreshed too
          let refreshed = 0;
          try {
            const saved = await T.loadSaved(store);
            const sent = saved.reports.filter(r => r.def && r.def.sheet);
            if (sent.length) {
              const openingBank = { [T.BASE_CASE]: Number(inputs.values.OPENING_BANK) || 0 };
              for (const cs of sets) openingBank[cs.name] = Number(cs.values.OPENING_BANK) || 0;
              const data = { ledger, values: Object.assign({}, inputs.values, { openingBank, fx: T.fxRates(inputs.tables.AppliedFx.rows), ReportingCurrency: inputs.values.ReportingCurrency || 'GBP' }) };
              for (const r of sent) {
                btn.textContent = `Refreshing ${r.name}…`;
                const d = Object.assign(T.defaultReportDef(inputs.values, { Scenario: [] }), r.def);
                try { await T.sendReportToSheet(store, d, data, r.name, r.def.sheet, stamp); refreshed++; }
                catch (e) { result.warnings.push(`Report "${r.name}" not refreshed: ${e.message || e}`); }
              }
            }
          } catch (e) { result.warnings.push('Saved report sheets not refreshed: ' + (e.message || e)); }
          const parts = Object.entries(result.counts).map(([k, c]) => `${c} ${k.toLowerCase()}`).join(', ');
          renderStatus(`${result.rows.length} rows written for ${result.cases.length === 1 ? 'Base only' : result.cases.join(', ')} (${parts}).${refreshed ? ` ${refreshed} report sheet${refreshed > 1 ? 's' : ''} refreshed.` : ''}` + (result.warnings.length ? ' ' + result.warnings.join('. ') + '.' : ''));
          T.toast('Model built');
          renderPickers(); renderSummary();
        } catch (e) {
          console.error(e);
          renderStatus(`Couldn’t build (at “${btn.textContent.replace(/…$/, '')}”): ` + (e.message || e), 'bad');
        }
      }

      function renderPickers() {
        T.clear(pickers);
        if (!ledger || !ledger.length) return;
        const scs = [...new Set(ledger.map(r => r.Scenario))].sort();
        if (!scs.includes(scenario)) scenario = scs[0];
        const vers = [...new Set(ledger.filter(r => r.Scenario === scenario && r.Version).map(r => r.Version))].sort();
        if (version && !vers.includes(version)) version = '';
        const cases = [...new Set(ledger.map(r => r.Case || T.BASE_CASE))];
        if (!cases.includes(caseName)) caseName = T.BASE_CASE;
        pickers.append(...[
          cases.length > 1 ? h('select', { 'aria-label': 'Case', onchange: ev => { caseName = ev.target.value; renderSummary(); } },
            cases.map(c => h('option', { value: c, selected: c === caseName }, c === T.BASE_CASE ? 'Base case' : c))) : null,
          h('div.segmented', scs.map(s => h('button', { class: s === scenario ? 'on' : null, onclick: () => { scenario = s; renderPickers(); renderSummary(); } }, s))),
          vers.length ? h('select', { 'aria-label': 'Version', onchange: ev => { version = ev.target.value; renderSummary(); } },
            h('option', { value: '' }, 'No version'), vers.map(v => h('option', { value: v, selected: v === version }, v))) : null].filter(Boolean));
      }

      function renderSummary() {
        T.clear(summary);
        if (!ledger || !ledger.length) { summary.append(h('p.empty', 'Build the model to see the figures.')); return; }
        const v = inputs.values;
        const months = T.monthsBetween(v._PlanStart, v.Plan_End);
        const inPlan = r => r.Period >= months[0] && r.Period <= months[months.length - 1];
        // in the reporting currency: each amount converted at the FX rates (the Ledger keeps its own currencies)
        const cur = v.ReportingCurrency || 'GBP';
        const conv = T.convertLedger(ledger, T.fxRates(inputs.tables.AppliedFx.rows), cur, cur);
        const pick = conv.filter(r => (r.Case || T.BASE_CASE) === caseName && r.Scenario === scenario && (!r.Version || r.Version === version));
        const sum = (rows, f) => rows.reduce((s, r) => s + (Number(r[f]) || 0), 0);
        const pl = sec => sum(pick.filter(r => inPlan(r) && r.Section === sec), 'Amount');
        const revenue = pl('Revenue'), cos = pl('Cost of sales'), gp = revenue + cos;
        const net = gp + pl('Payroll') + pl('Overheads') + pl('Finance') + pl('Other income');
        const monthEnds = months.map(m => T.addMonths(m, 1) - 1);
        const cv = T.caseValueSets(inputs.tables.Cases, inputs.tables.CaseValues, v).find(c => c.name === caseName);
        const bal = T.ledgerBalances(conv, scenario, version, months, Number((cv ? cv.values : v).OPENING_BANK) || 0, caseName);
        const low = bal.reduce((a, b) => (b.Bank < a.Bank ? b : a), bal[0]);
        const last = bal[bal.length - 1];
        const unbalanced = bal.filter(b => Math.abs(b.check) > 0.05);
        // an unregistered business whose sales pass the VAT threshold (in GBP)
        const cvals = cv ? cv.values : v, toGBP = T.fxFactor(T.fxRates(inputs.tables.AppliedFx.rows), cur, 'GBP', cur);
        const over = T.vatThresholdCheck(pick.map(r => ({ Section: r.Section, Period: r.Period, Amount: (Number(r.Amount) || 0) * toGBP })), cvals);
        const stat = (label, value, note, bad) => h('div.stat', h('span.stat-label', label), h('span.stat-value' + (bad ? '.neg' : ''), value), note ? h('span.hint', note) : null);
        const pct = (a, b) => (b ? T.formatPct(a / b) : '—');
        const heading = `${caseName !== T.BASE_CASE ? caseName + ' · ' : ''}${scenario}${version ? ' · ' + version : ''}: ${T.formatDate(months[0]).slice(3)} to ${T.formatDate(monthEnds[monthEnds.length - 1]).slice(3)}, in ${cur}`;
        // print: the figures below as key-figure tiles
        const printDoc = () => ({
          title: 'Headline figures', subtitle: heading, meta: [built && built.when ? `Model built ${built.when}` : ''].filter(Boolean),
          blocks: [{ type: 'tiles', heading: '', items: [...summary.querySelectorAll('.stat')].map(s => ({
            label: s.querySelector('.stat-label').textContent, value: s.querySelector('.stat-value').textContent,
            neg: s.querySelector('.stat-value').classList.contains('neg'), note: (s.querySelector('.hint') || {}).textContent || '' })) },
          { type: 'note', text: summary.querySelector('p.small').textContent }]
        });
        T.withCurrency(cur, () => summary.append(
          h('section.card',
            h('div.detail-head', h('h3', heading), h('span.spacer'), T.outputButton(printDoc, { icon: true })),
            h('div.stats',
              stat('Revenue', T.formatMoney(revenue, 0)),
              stat('Gross profit', T.formatMoney(gp, 0), `${pct(gp, revenue)} margin`, gp < 0),
              stat('Payroll', T.formatMoney(-pl('Payroll'), 0)),
              stat('Overheads', T.formatMoney(-pl('Overheads'), 0)),
              stat('Net profit', T.formatMoney(net, 0), pct(net, revenue) + ' of revenue', net < 0),
              stat('Closing bank', T.formatMoney(last.Bank, 0), null, last.Bank < 0),
              stat('Lowest bank', T.formatMoney(low.Bank, 0), 'end of ' + T.formatDate(low.month).slice(3), low.Bank < 0),
              stat('Funding needed', T.formatMoney(Math.max(0, -low.Bank), 0), low.Bank < 0 ? 'to keep the bank above zero' : 'none'),
              bal.some(b => Math.abs(b.Stock) > 0.5) ? stat('Closing stock', T.formatMoney(Math.abs(last.Stock) < 0.5 ? 0 : last.Stock, 0), `at cost; highest ${T.formatMoney(Math.max(...bal.map(b => b.Stock)), 0)}`) : null)),
          over ? h('div.notice.small', `VAT: sales in the 12 months to ${T.formatDate(over.month).slice(3)} are ${T.formatMoney(over.sales, 0, 'GBP')}, over the ${T.formatMoney(T.num(cvals.VatThreshold) ?? 90000, 0, 'GBP')} registration threshold, but the business isn’t VAT registered then. It would have to be registered from ${T.formatDate(over.from)}. `,
            h('button.link', { onclick: () => T.go('parameters') }, 'Set the VAT registration')) : '',
          h('p.small' + (unbalanced.length ? '.status.bad' : '.muted'),
            unbalanced.length ? `Balance sheet check failed in ${unbalanced.length} months (first: ${T.formatDate(unbalanced[0].month)}, difference ${T.formatMoney(unbalanced[0].check)}).`
              : 'Balance sheet check: assets less liabilities equal opening bank' + (bal.some(b => b.OpeningStock) ? ' and stock' : '') + ', capital and retained profit in every month.')));
      }

      inputs = await readInputs();
      built = await readBuildInfo();
      ledger = built.when ? await loadLedger() : null;
      renderStatus(); renderPickers(); renderSummary();
      return { isDirty: () => false };
    }
  };
})(window.T);

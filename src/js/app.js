/* Tacheter add-in: start-up, navigation and the home screen. */
window.T = window.T || {};

(function (T) {
  'use strict';
  const { h } = T;

  T.screens = T.screens || {};

  const MENU = [
    { id: 'parameters', title: 'Business parameters', text: 'Plan dates, price and cost adjustments, payment delays, VAT', icon: '⚙' },
    { id: 'entities', title: 'Customers and suppliers', text: 'Who you trade with, and the contract terms that apply', icon: '👥' },
    { id: 'terms', title: 'Commercial terms', text: 'The library of payment, returns, fee and other terms', icon: '📄' },
    { id: 'products', title: 'Products', text: 'Products, their elements and supplier costs', icon: '📦' },
    { id: 'orders', title: 'Orders', text: 'Sales and returns: budget, forecast and actual', icon: '🧾' },
    { id: 'overheads', title: 'Overheads', text: 'Operating costs by account, and the chart of accounts', icon: '🏢' },
    { id: 'payroll', title: 'Payroll', text: 'Employees, salaries, pension and benefits', icon: '🧑‍💼' },
    { id: 'funding', title: 'Funding', text: 'Equity, loans and grants', icon: '💷' },
    { id: 'cases', title: 'Parameter cases', text: 'Named sets of parameter changes to model and compare', icon: '🧪' },
    { id: 'analysis', title: 'Analysis', text: 'Any figure, any breakdown, any period - with summary and comparison', icon: '🔎' },
    { id: 'dashboards', title: 'Dashboards', text: 'Saved reports together on one page', icon: '📈' },
    { id: 'reports', title: 'Reports', text: 'Build the model and see profit, cash and funding needed', icon: '📊' }
  ];

  let current = null;

  /** Ask before leaving a screen with unsaved changes */
  T.confirmLeave = async function () {
    if (current && current.isDirty && current.isDirty()) {
      return T.confirm('You have unsaved changes on this screen. Leave without saving?', { ok: 'Leave without saving', cancel: 'Stay' });
    }
    return true;
  };

  T.go = async function (id) {
    if (!(await T.confirmLeave())) return;
    const main = T.clear(document.getElementById('main'));
    document.getElementById('back').hidden = id === 'home';
    const item = MENU.find(m => m.id === id);
    document.getElementById('title').textContent = item ? item.title : 'Tacheter';
    if (id === 'home') { current = null; renderHome(main); return; }
    const screen = T.screens[id];
    if (!screen) { current = null; main.append(h('p.empty', 'This screen is coming next.')); return; }
    main.append(h('div.loading', 'Loading…'));
    try {
      current = await screen.mount(main, T.store);
    } catch (err) {
      console.error(err);
      T.clear(main).append(h('div.error-box', h('strong', 'Couldn’t load this screen. '), String(err.message || err)));
    }
  };

  function renderHome(main) {
    main.append(
      h('p.lead', 'Choose what to enter or change. Everything you save goes straight into the Tacheter workbook.'),
      document.body.dataset.version ? h('p.hint.version', 'Version ' + document.body.dataset.version) : null,
      h('div.tiles', MENU.map(m => h('button.tile' + (m.soon ? '.soon' : ''), { onclick: () => T.go(m.id), disabled: m.soon },
        h('span.tile-icon', { 'aria-hidden': 'true' }, m.icon),
        h('span.tile-text', h('strong', m.title), h('span', m.text)),
        m.soon ? h('span.tag', 'Next') : null
      )))
    );
  }

  function start(inExcel) {
    try {
      T.store = T.createStore(inExcel);
    } catch (err) {
      document.getElementById('main').append(h('div.error-box', String(err.message || err)));
      return;
    }
    const mode = document.getElementById('mode');
    mode.textContent = inExcel ? 'Live' : 'Sample data';
    mode.title = inExcel ? 'Connected to this workbook' : 'Browser preview using sample data - nothing is saved to Excel';
    mode.className = 'mode ' + (inExcel ? 'live' : 'sample');
    document.getElementById('back').addEventListener('click', () => T.go('home'));
    T.go('home');
  }

  // Inside Excel, Office.onReady reports host "Excel". In a plain browser it reports no host
  // (or office.js isn't reachable at all), so the screens run on the sample data.
  let started = false;
  const begin = inExcel => { if (!started) { started = true; start(inExcel); } };
  if (window.Office && Office.onReady) {
    Office.onReady(info => begin(!!info && info.host === Office.HostType.Excel));
  }
  setTimeout(() => begin(false), 2500);
})(window.T);

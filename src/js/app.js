/* Antic add-in: start-up, sign-in, navigation and the home screen (menu groups in access.js). */
window.T = window.T || {};

(function (T) {
  'use strict';
  const { h } = T;

  T.screens = T.screens || {};
  let current = null;
  let lockObserver = null;

  /** Ask before leaving a screen with unsaved changes */
  T.confirmLeave = async function () {
    if (current && current.isDirty && current.isDirty() && T.can(T.currentArea, 'Edit')) {
      return T.confirm('You have unsaved changes on this screen. Leave without saving?', { ok: 'Leave without saving', cancel: 'Stay' });
    }
    return true;
  };

  // View-only users: lock the inputs of a data-entry screen (search boxes, filters and tabs stay usable)
  const LOCK = '.detail input, .detail select, .detail textarea, .param-groups input, .param-groups select';
  const FREE = '.toolbar, .filters, .view-tabs, .report-bar, .modal';
  function lockInputs(main) {
    main.querySelectorAll(LOCK).forEach(el => { if (!el.closest(FREE) && !el.disabled) el.disabled = true; });
  }

  T.go = async function (id) {
    if (!(await T.confirmLeave())) return;
    const main = T.clear(document.getElementById('main'));
    if (lockObserver) { lockObserver.disconnect(); lockObserver = null; }
    main.classList.remove('ro', 'no-del');
    document.getElementById('back').hidden = id === 'home';
    const item = T.MENU.find(m => m.id === id);
    const title = document.getElementById('title');
    title.textContent = item ? item.title : 'Antic';
    T.currentArea = item ? id : null;
    if (id === 'home' || !item) { current = null; renderHome(main); return; }
    const level = T.level(id);
    if (level < 1) { current = null; main.append(h('p.empty', 'Your role doesn’t include this screen.')); return; }
    if (level < 2) { main.classList.add('ro'); title.append(h('span.badge.type.ro-badge', T.licence && T.licence.readOnly && id !== 'licence' ? 'Read-only (licence)' : 'View only')); }
    if (level < 3) main.classList.add('no-del');
    const screen = T.screens[id];
    if (!screen) { current = null; main.append(h('p.empty', 'This screen is coming next.')); return; }
    main.append(h('div.loading', 'Loading…'));
    if (level < 2 && item.form) {
      lockObserver = new MutationObserver(() => lockInputs(main));
      lockObserver.observe(main, { childList: true, subtree: true });
    }
    try {
      current = await screen.mount(main, T.store);
      if (level < 2 && item.form) lockInputs(main);
    } catch (err) {
      console.error(err);
      T.clear(main).append(h('div.error-box', h('strong', 'Couldn’t load this screen. '), String(err.message || err)));
    }
  };

  // which groups are folded away on the home screen (this computer only)
  const FOLD_KEY = 'tacheter.folded';
  const folded = () => { try { return JSON.parse(localStorage.getItem(FOLD_KEY) || '[]'); } catch (e) { return []; } };
  const setFolded = list => { try { localStorage.setItem(FOLD_KEY, JSON.stringify(list)); } catch (e) { /* storage blocked */ } };

  function renderHome(main) {
    const shut = folded();
    const groups = T.GROUPS.map(g => {
      const items = T.MENU.filter(m => m.group === g.id && T.can(m.id));
      if (!items.length) return null;
      const box = h('details.menu-group', { open: !shut.includes(g.id) },
        h('summary', h('strong', g.title), h('span.muted.small', g.text)),
        h('div.tiles', items.map(m => h('button.tile', { onclick: () => T.go(m.id) },
          h('span.tile-icon', { 'aria-hidden': 'true' }, m.icon),
          h('span.tile-text', h('strong', m.title), h('span', m.text)),
          T.level(m.id) < 2 ? h('span.tag', 'View') : null))));
      box.addEventListener('toggle', () => { const s = folded().filter(x => x !== g.id); if (!box.open) s.push(g.id); setFolded(s); });
      return box;
    }).filter(Boolean);
    const st = T.workbookState;
    main.append(...[
      h('p.lead', `Hello ${T.session ? T.session.user.Name : ''}. Choose what to enter, change or report on. Everything you save goes straight into the Antic workbook.`),
      T.licence && T.licence.message && !(T.licence.status === 'grace' || T.licence.readOnly) ? h('div.notice', T.licence.message + ' ', h('button.link', { onclick: () => T.go('licence') }, 'Licence')) : null,
      st && !st.complete && T.can('setup', 'Edit') ? h('div.notice', st.missingTables.length ? `This workbook is missing ${st.missingTables.length} Antic table${st.missingTables.length === 1 ? '' : 's'}. `
          : st.missingNames.length ? 'This workbook is missing some Antic names. '
          : `${st.repairs.length} table${st.repairs.length === 1 ? ' needs' : 's need'} updating (new columns, missing calculations or hard-to-read headings). `,
        h('button.link', { onclick: () => T.go('setup') }, 'Open Workbook set-up')) : null,
      ...(groups.length ? groups : [h('p.empty', 'Your role doesn’t include any screens yet - ask your Antic administrator.')]),
      h('p.hint.version', h('a', { href: 'manual/index.html', target: '_blank', rel: 'noopener' }, 'User manual'),
        document.body.dataset.version ? ' · Version ' + document.body.dataset.version + (document.body.dataset.channel === 'test' ? ' (test site)' : '') : null)
    ].filter(Boolean));
  }

  // ---------- the signed-in user in the top bar ----------
  function renderUser() {
    const host = document.getElementById('user');
    T.clear(host);
    const fb = document.getElementById('fb');
    if (fb) fb.hidden = !T.session;
    if (!T.session) return;
    const menu = h('div.user-menu', { hidden: true },
      h('p.small.muted', T.session.role ? T.session.role.Name : 'No role'),
      h('button.link', { onclick: async () => { menu.hidden = true; try { await T.changeOwnPin(T.store); } catch (e) { T.toast('Couldn’t change it: ' + (e.message || e), 'bad'); } } }, 'Change PIN'),
      h('button.link', { onclick: signOut }, 'Sign out'));
    const btn = h('button.user-chip', { 'aria-haspopup': 'true', title: 'Signed in', onclick: ev => { ev.stopPropagation(); menu.hidden = !menu.hidden; } }, T.session.user.Name);
    host.append(btn, menu);
  }

  async function signOut() {
    if (!(await T.confirmLeave())) return;
    current = null;
    T.forgetSignIn();
    T.session = null; T.currentArea = null;
    renderUser();
    await enter();
  }

  async function enter() {
    const main = T.clear(document.getElementById('main'));
    main.classList.remove('ro', 'no-del');
    document.getElementById('back').hidden = true;
    document.getElementById('title').textContent = 'Antic';
    // a workbook without the Antic tables: offer to set it up first
    try {
      T.workbookState = await T.workbookStatus(T.store);
      if (T.workbookState.blank) {
        await T.firstRunSetup(main, T.store, T.workbookState);
        T.workbookState = await T.workbookStatus(T.store);
        T.clear(main);
      }
    } catch (e) { console.error(e); T.workbookState = null; }
    try { await T.loadLicence(T.store); } catch (e) { console.warn('Licence check skipped', e); T.licence = null; }
    if (T.store.online) await T.signInOnline(T.store); else await T.signIn(main, T.store);
    renderUser();
    T.go('home');
    // feedback dealt with in this version (src/fixes.json): marked done, in the background
    if (T.applyFeedbackFixes) T.applyFeedbackFixes(T.store).catch(e => console.warn('Feedback fixes skipped', e));
  }
  T.reenter = enter;

  function start(inExcel) {
    T.inExcel = inExcel;   // output.js: print in an Office dialog
    try {
      T.store = T.guardStore(T.createStore(inExcel));
    } catch (err) {
      document.getElementById('main').append(h('div.error-box', String(err.message || err)));
      return;
    }
    const mode = document.getElementById('mode');
    const online = !!T.store.online;
    mode.textContent = inExcel ? 'Live' : online ? 'Online (local)' : /[?&]demo\b/.test(location.search) ? 'Demo data' : 'Sample data';
    mode.title = inExcel ? 'Connected to this workbook' : online ? `Antic online on this PC: business "${T.store.tenant}", saved in the local database` : 'Browser preview using sample data - nothing is saved to Excel';
    mode.className = 'mode ' + (inExcel || online ? 'live' : 'sample');
    document.getElementById('back').addEventListener('click', () => T.go('home'));
    document.getElementById('fb').addEventListener('click', () => T.openFeedback());
    document.addEventListener('click', ev => {
      const host = document.getElementById('user'), menu = host.querySelector('.user-menu');
      if (menu && !host.contains(ev.target)) menu.hidden = true;
    });
    enter();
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

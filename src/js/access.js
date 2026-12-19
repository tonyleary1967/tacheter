/* Antic add-in: the menu (grouped), user roles, sign-in and the write guard.
 *
 * Roles are guard-rails, not security: they decide what the panel offers, but anyone who can open the
 * workbook can still change its sheets. Who can open the file is controlled by OneDrive sharing.
 *
 * Tables on the Users sheet (created here if missing):
 *   Roles(RoleID, Name, Description, Locked)  RolePermissions(RolePermID, RoleID, Area, Level)
 *   Users(UserID, Name, Email, RoleID, PinHash, Active)
 * An area is one menu screen; its level is None, View, Edit or Manage (Manage also allows deleting).
 */
window.T = window.T || {};

(function (T) {
  'use strict';
  const { h } = T;

  T.GROUPS = [
    { id: 'trading', title: 'Trading data', text: 'Orders, customers, suppliers and products' },
    { id: 'costs', title: 'Costs & funding', text: 'Overheads, payroll, loans and equity' },
    { id: 'modelling', title: 'Modelling', text: 'The parameters and cases the model runs on' },
    { id: 'output', title: 'Reports & dashboards', text: 'Build the model, analyse it and share the results' },
    { id: 'admin', title: 'Administration', text: 'Users, roles and the chart of accounts' }
  ];
  // form: a data-entry screen, whose inputs are locked for View-only users
  T.MENU = [
    { id: 'orders', group: 'trading', form: true, title: 'Orders', text: 'Sales and returns: budget, forecast and actual', icon: '🧾' },
    { id: 'entities', group: 'trading', form: true, title: 'Customers and suppliers', text: 'Who you trade with, and the contract terms that apply', icon: '👥' },
    { id: 'products', group: 'trading', form: true, title: 'Products', text: 'Products, their elements and supplier costs', icon: '📦' },
    { id: 'stock', group: 'trading', form: true, title: 'Stock', text: 'Stock purchases, opening stock and what’s in stock', icon: '🏷' },
    { id: 'terms', group: 'trading', form: true, title: 'Commercial terms', text: 'The library of payment, returns, fee and other terms', icon: '📄' },
    { id: 'import', group: 'trading', title: 'Import data', text: 'Bring in orders, products, customers, terms, accounts, overheads, payroll and more from QuickBooks, Excel or CSV files', icon: '📥' },
    { id: 'overheads', group: 'costs', form: true, title: 'Overheads', text: 'Operating costs by account', icon: '🏢' },
    { id: 'payroll', group: 'costs', form: true, title: 'Payroll', text: 'Employees, salaries, pension and benefits', icon: '🧑‍💼' },
    { id: 'funding', group: 'costs', form: true, title: 'Funding', text: 'Equity, loans and grants', icon: '💷' },
    { id: 'parameters', group: 'modelling', form: true, title: 'Business parameters', text: 'Plan dates, opening bank, stock loss, marketing spend, currency and VAT', icon: '⚙' },
    { id: 'adjusters', group: 'modelling', form: true, inherit: 'cases', title: 'Adjusters', text: 'What-if changes to prices, costs, overheads, pay and payment timing, for the base plan and each case', icon: '🎚' },
    { id: 'cases', group: 'modelling', form: true, title: 'Parameter cases', text: 'Named sets of parameter changes to model and compare', icon: '🧪' },
    { id: 'reports', group: 'output', title: 'Build model & financial reports', text: 'P&L, cash flow, balance sheet and funding needed', icon: '📊' },
    { id: 'analysis', group: 'output', title: 'Analysis', text: 'Any figure, any breakdown, any period - with summary and comparison', icon: '🔎' },
    { id: 'dashboards', group: 'output', title: 'Dashboards', text: 'Saved reports together on one page', icon: '📈' },
    { id: 'users', group: 'admin', form: true, title: 'Users & roles', text: 'Who can use Antic and what each role may do', icon: '🔐' },
    { id: 'accounts', group: 'admin', form: true, title: 'Accounts & groups', text: 'The chart of accounts and its P&L sections', icon: '🗂' },
    { id: 'licence', group: 'admin', form: true, title: 'Licence', text: 'Who this copy of Antic is licensed to, the days left, and entering a new code', icon: '🔑' },
    { id: 'feedback', group: 'admin', title: 'Feedback', text: 'Bugs, ideas and observations noted with the 💬 button', icon: '💬' },
    { id: 'setup', group: 'admin', title: 'Workbook set-up', text: 'Check this workbook has every Antic table, and add any that are missing', icon: '🧱' }
  ];
  T.LEVELS = ['None', 'View', 'Edit', 'Manage'];
  T.LEVEL_HELP = {
    None: 'Not shown', View: 'Can look, can’t change', Edit: 'Can add and change', Manage: 'Can also delete'
  };
  // what each level allows on the screens that aren't plain data entry
  T.AREA_NOTES = {
    reports: 'Edit or Manage: can build the model', analysis: 'Edit or Manage: can save reports and send them to sheets',
    dashboards: 'Edit or Manage: can create and change dashboards', users: 'Only for administrators',
    import: 'Edit or Manage: can import (also needs Edit on the screen of what is imported, and on Customers and suppliers to create them)',
    setup: 'Edit or Manage: can add missing tables to the workbook',
    licence: 'Edit or Manage: can enter a new licence code (needed when a trial or licence ends)',
    payroll: 'None also hides individual employees in Analysis. Edit also changes the NI thresholds (Payroll settings)',
    adjusters: 'The base plan values and each case’s values of the adjusters',
    feedback: 'Anyone signed in can add feedback with the 💬 button. Edit: can change its status; Manage: can also delete it'
  };

  T.ACCESS_TABLES = {
    Roles: ['RoleID', 'Name', 'Description', 'Locked'],
    RolePermissions: ['RolePermID', 'RoleID', 'Area', 'Level'],
    Users: ['UserID', 'Name', 'Email', 'RoleID', 'PinHash', 'Active']
  };
  T.IDS.role = { prefix: 'RL', width: 2 };
  T.IDS.rolePerm = { prefix: 'RP', width: 3 };
  T.IDS.user = { prefix: 'U', width: 3 };
  T.ADMIN_ROLE = 'RL01';

  /** The ready-made roles, each including what the one before it can do */
  T.PRESET_ROLES = (function () {
    const all = lvl => Object.fromEntries(T.MENU.map(m => [m.id, lvl]));
    const general = Object.assign(all('View'), { payroll: 'None', users: 'None', accounts: 'None', import: 'None', setup: 'None' });
    const enterer = Object.assign({}, general, { orders: 'Edit', entities: 'Edit', products: 'Edit', stock: 'Edit', terms: 'Edit', overheads: 'Edit', funding: 'Edit', accounts: 'View', import: 'Edit' });
    const power = Object.assign(all('Manage'), { users: 'None', setup: 'View' });
    return [
      { RoleID: 'RL01', Name: 'System admin', Description: 'Can change anything, including users and roles', Locked: 'Yes', levels: all('Manage') },
      { RoleID: 'RL02', Name: 'Power user', Description: 'Can change everything except users and roles', Locked: 'No', levels: power },
      { RoleID: 'RL03', Name: 'Data enterer', Description: 'Enters trading data and costs; views the model and reports', Locked: 'No', levels: enterer },
      { RoleID: 'RL04', Name: 'General user', Description: 'Views data and reports (not payroll)', Locked: 'No', levels: general }
    ];
  })();

  /** Creates the Users sheet tables, and the ready-made roles if there are no roles yet */
  T.ensureAccessTables = async function (store) {
    await store.ensureTable('Users', 'Roles', T.ACCESS_TABLES.Roles, 'Users and roles',
      'Kept by Antic (Administration > Users & roles). Change them in the panel, not here. PINs are stored scrambled.');
    await store.ensureTable('Users', 'RolePermissions', T.ACCESS_TABLES.RolePermissions, null, null, 'G');
    await store.ensureTable('Users', 'Users', T.ACCESS_TABLES.Users, null, null, 'L');
    const t = await store.loadTables(['Roles']);
    if (!t.Roles.rows.some(r => r.RoleID)) {
      await store.addRows('Roles', T.PRESET_ROLES.map(r => ({ RoleID: r.RoleID, Name: r.Name, Description: r.Description, Locked: r.Locked })));
      const perms = []; let n = 0;
      for (const r of T.PRESET_ROLES) for (const [area, lvl] of Object.entries(r.levels)) {
        perms.push({ RolePermID: T.IDS.rolePerm.prefix + String(++n).padStart(T.IDS.rolePerm.width, '0'), RoleID: r.RoleID, Area: area, Level: lvl });
      }
      await store.addRows('RolePermissions', perms);
    }
  };

  T.loadAccess = async function (store) {
    await T.ensureAccessTables(store);
    if (store.online) {
      // online, people sign in with their Microsoft account (stage 2); until then the stand-in person is a System admin
      const t = await store.loadTables(['Roles', 'RolePermissions']);
      return { roles: t.Roles.rows.filter(r => r.RoleID), perms: t.RolePermissions.rows.filter(r => r.RoleID), users: [T.onlineUser(store)] };
    }
    const t = await store.loadTables(['Roles', 'RolePermissions', 'Users']);
    return { roles: t.Roles.rows.filter(r => r.RoleID), perms: t.RolePermissions.rows.filter(r => r.RoleID), users: t.Users.rows.filter(r => r.UserID) };
  };

  /** { area: 0..3 } for a role. A locked role (System admin) always has Manage everywhere. */
  T.roleLevels = function (access, roleId) {
    const role = access.roles.find(r => r.RoleID === roleId);
    const out = {};
    for (const m of T.MENU) out[m.id] = 0;
    if (!role) return out;
    if (isYes(role.Locked)) { for (const m of T.MENU) out[m.id] = 3; return out; }
    // screens added after the role was saved: a ready-made role takes its preset level, others get None
    const preset = T.PRESET_ROLES.find(r => r.RoleID === roleId);
    if (preset) for (const m of T.MENU) out[m.id] = Math.max(0, T.LEVELS.indexOf(preset.levels[m.id]));
    for (const p of access.perms) if (p.RoleID === roleId && p.Area in out) out[p.Area] = Math.max(0, T.LEVELS.indexOf(p.Level));
    // a screen split from another (inherit) takes that screen's level until the role is saved with its own
    for (const m of T.MENU) if (m.inherit && !preset && !access.perms.some(p => p.RoleID === roleId && p.Area === m.id)) out[m.id] = out[m.inherit];
    return out;
  };
  const isYes = v => String(v || '').toLowerCase() === 'yes';
  T.isYes = isYes;
  T.isAdminRole = (access, roleId) => { const r = access.roles.find(x => x.RoleID === roleId); return !!r && isYes(r.Locked); };

  // ---------- the session ----------
  T.session = null;            // { user, role, levels }
  T.currentArea = null;        // the screen on show (set by app.js)
  // a licence that has ended makes every screen view-only, except the Licence screen itself
  T.level = area => { const lv = T.session ? (T.session.levels[area] || 0) : 3; return T.licence && T.licence.readOnly && area !== 'licence' ? Math.min(lv, 1) : lv; };
  T.can = (area, need = 'View') => T.level(area) >= T.LEVELS.indexOf(need);
  T.isAdmin = () => !!T.session && T.session.admin;

  function startSession(access, user) {
    T.session = { user, role: access.roles.find(r => r.RoleID === user.RoleID) || null, levels: T.roleLevels(access, user.RoleID), admin: T.isAdminRole(access, user.RoleID) };
  }
  /** Re-reads the signed-in user's role (after an administrator changes it) */
  T.refreshSession = async function (store) {
    if (!T.session) return;
    const access = await T.loadAccess(store);
    const user = access.users.find(u => u.UserID === T.session.user.UserID);
    if (user && isYes(user.Active)) startSession(access, user); else T.session = null;
  };

  /** Online (development): the person named by the stand-in sign-in, as a Users row */
  T.onlineUser = store => ({ UserID: 'online', Name: store.user, Email: store.user, RoleID: T.ADMIN_ROLE, PinHash: null, Active: 'Yes' });
  /** Online (development): signs the stand-in person straight in, with no PIN */
  T.signInOnline = async function (store) {
    const access = await T.loadAccess(store);
    startSession(access, access.users[0]);
  };

  // ---------- PINs ----------
  T.hashPin = async function (userId, pin) {
    const text = `tacheter|${userId}|${pin}`;
    if (window.crypto && crypto.subtle && window.TextEncoder) {
      const buf = await crypto.subtle.digest('SHA-256', new TextEncoder().encode(text));
      return [...new Uint8Array(buf)].map(b => b.toString(16).padStart(2, '0')).join('');
    }
    let x = 2166136261;   // fallback: FNV-1a (only where the browser has no crypto.subtle)
    for (let i = 0; i < text.length; i++) { x ^= text.charCodeAt(i); x = Math.imul(x, 16777619) >>> 0; }
    return 'f' + x.toString(16);
  };
  const pinOk = pin => /^\d{4,12}$/.test(pin);
  T.PIN_RULE = 'A PIN is 4 to 12 digits.';

  // remembered sign-in, per workbook and per computer
  function docKey() {
    try { if (window.Office && Office.context && Office.context.document && Office.context.document.url) return 'tacheter.user:' + Office.context.document.url; } catch (e) { /* not in Excel */ }
    return 'tacheter.user:sample';
  }
  const remembered = () => { try { return localStorage.getItem(docKey()); } catch (e) { return null; } };
  const remember = id => { try { if (id) localStorage.setItem(docKey(), id); else localStorage.removeItem(docKey()); } catch (e) { /* storage blocked */ } };
  T.forgetSignIn = () => remember(null);

  /** Shows the sign-in (or first administrator) screen in main; resolves once someone is signed in */
  T.signIn = function (main, store) {
    return new Promise(resolve => {
      let access;
      const done = (user, keep) => { startSession(access, user); remember(keep ? user.UserID : null); resolve(); };

      async function begin() {
        T.clear(main).append(h('div.loading', 'Loading…'));
        try { access = await T.loadAccess(store); }
        catch (e) { T.clear(main).append(h('div.error-box', h('strong', 'Couldn’t read the Users sheet. '), String(e.message || e))); return; }
        const active = access.users.filter(u => isYes(u.Active));
        const back = remembered();
        const known = back && active.find(u => u.UserID === back);
        if (known && known.PinHash) return done(known, true);
        if (!active.length) return firstAdmin();
        return signInForm(active);
      }

      function card(title, lead, fields, button, onsubmit) {
        const msg = h('p.status');
        const form = h('form.signin.card', { onsubmit: async ev => { ev.preventDefault(); msg.textContent = ''; msg.className = 'status';
          try { await onsubmit(msg); } catch (e) { msg.textContent = e.message || String(e); msg.className = 'status bad'; } } },
        h('h2', title), lead ? h('p.muted', lead) : null, ...fields, msg,
        h('div.modal-actions', h('button.primary', { type: 'submit' }, button)));
        T.clear(main).append(form);
        const first = form.querySelector('input, select'); if (first) first.focus();
        return form;
      }
      const field = (label, input, hint) => h('div.field', h('label', { for: input.id }, label), input, hint ? h('span.hint', hint) : null);
      const pinInput = id => h('input', { id, type: 'password', inputmode: 'numeric', autocomplete: 'off', maxlength: 12 });

      function firstAdmin() {
        const name = h('input#si_name', { maxlength: 60, autocomplete: 'name' });
        const email = h('input#si_email', { type: 'email', maxlength: 100 });
        const p1 = pinInput('si_pin'), p2 = pinInput('si_pin2');
        card('Set up the first administrator', 'Nobody uses Antic in this workbook yet. You will be its System admin and can then add the other users.',
          [field('Your name', name), field('Email (optional)', email), field('Choose a PIN', p1, T.PIN_RULE), field('PIN again', p2)], 'Create and sign in',
          async () => {
            const n = name.value.trim();
            if (!n) throw new Error('Enter your name');
            if (!pinOk(p1.value)) throw new Error(T.PIN_RULE);
            if (p1.value !== p2.value) throw new Error('The two PINs don’t match');
            const id = T.nextId(access.users.map(u => u.UserID), T.IDS.user.prefix, T.IDS.user.width);
            const user = { UserID: id, Name: n, Email: email.value.trim() || null, RoleID: T.ADMIN_ROLE, PinHash: await T.hashPin(id, p1.value), Active: 'Yes' };
            await store.addRows('Users', [user]);
            T.toast(`Welcome, ${n}`);
            done(user, true);
          });
      }

      function signInForm(active) {
        const sorted = active.slice().sort((a, b) => String(a.Name).localeCompare(String(b.Name)));
        const who = h('select#si_user', {}, h('option', { value: '' }, 'Choose your name…'), sorted.map(u => h('option', { value: u.UserID }, u.Name)));
        const pin = pinInput('si_pin');
        const newPin = pinInput('si_new'), newPin2 = pinInput('si_new2');
        const keep = h('input#si_keep', { type: 'checkbox' });
        const pinBox = h('div'), newBox = h('div');
        pinBox.append(field('PIN', pin));
        newBox.append(h('p.hint', 'First time signing in (or your PIN was reset): choose a PIN.'), field('New PIN', newPin, T.PIN_RULE), field('New PIN again', newPin2));
        const show = () => { const u = sorted.find(x => x.UserID === who.value); pinBox.hidden = !u || !u.PinHash; newBox.hidden = !u || !!u.PinHash; };
        who.addEventListener('change', show);
        card('Sign in to Antic', null,
          [field('Name', who), pinBox, newBox, h('label.check', keep, ' Keep me signed in on this computer')], 'Sign in',
          async () => {
            const u = sorted.find(x => x.UserID === who.value);
            if (!u) throw new Error('Choose your name');
            if (u.PinHash) {
              if ((await T.hashPin(u.UserID, pin.value)) !== u.PinHash) { pin.value = ''; throw new Error('That PIN isn’t right'); }
            } else {
              if (!pinOk(newPin.value)) throw new Error(T.PIN_RULE);
              if (newPin.value !== newPin2.value) throw new Error('The two PINs don’t match');
              u.PinHash = await T.hashPin(u.UserID, newPin.value);
              await store.updateRows('Users', 'UserID', [{ key: u.UserID, values: { PinHash: u.PinHash } }]);
            }
            done(u, keep.checked);
          });
        show();
      }

      begin();
    });
  };

  /** Lets the signed-in user change their own PIN */
  T.changeOwnPin = async function (store) {
    const u = T.session && T.session.user; if (!u) return;
    const oldPin = await T.askText('Your current PIN', { title: 'Change PIN', ok: 'Next', password: true });
    if (oldPin === null) return;
    if ((await T.hashPin(u.UserID, oldPin)) !== u.PinHash) { T.toast('That PIN isn’t right', 'bad'); return; }
    const p = await T.askText('New PIN (4 to 12 digits)', { title: 'Change PIN', ok: 'Save', password: true, validate: v => (pinOk(v) ? null : T.PIN_RULE) });
    if (p === null) return;
    const hash = await T.hashPin(u.UserID, p);
    unguarded = true;   // anyone may change their own PIN, whatever screen is on show
    try { await store.updateRows('Users', 'UserID', [{ key: u.UserID, values: { PinHash: hash } }]); } finally { unguarded = false; }
    u.PinHash = hash;
    T.toast('PIN changed');
  };

  // ---------- write guard ----------
  let unguarded = false;
  /** Refuses writes the signed-in user's role doesn't allow on the screen on show. Table set-up
   *  (ensureTable, ensureColumns) is always allowed: it only creates what's missing. */
  /** Runs fn with the write guard off: only for writes anyone signed in may make whatever screen is on show
   *  (adding feedback, marking feedback done from the published list) */
  T.unguarded = async function (fn) {
    unguarded = true;
    try { return await fn(); } finally { unguarded = false; }
  };
  T.guardStore = function (store) {
    const writes = ['addRows', 'updateRows', 'deleteRows', 'writeValues', 'replaceRows', 'writeSheet', 'setNames', 'ensureNames', 'buildTable', 'finishTable', 'writeCells', 'setWidths', 'repairTable', 'removeOldParts', 'formatColumns'];
    for (const m of writes) {
      if (!store[m]) continue;
      const orig = store[m].bind(store);
      store[m] = function (...args) {
        if (!unguarded && T.session && T.currentArea && !T.can(T.currentArea, 'Edit')) {
          return Promise.reject(new Error(T.licence && T.licence.readOnly ? T.licence.message : 'Your role can view this screen but not change it'));
        }
        return orig(...args);
      };
    }
    return store;
  };
})(window.T);

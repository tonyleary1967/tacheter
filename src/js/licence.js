/* Antic add-in: licence codes and the trial period (docs/trial-licence-proposal.md).
 * A code is ANTIC1.<payload>.<signature>: the payload says who it's for, its kind and its dates, and is signed with a
 * private key only we hold (tools/licence/make-licence.js); the panel checks it with T.LICENCE_PUBLIC_KEY.
 * Codes are kept in the workbook (Licence sheet, Licences table). After the end date there are 7 days of grace,
 * then the panel is read-only (viewing, Analysis, dashboards and printing still work; nothing is saved).
 * A workbook that has never had a code runs on the starting trial. The site's licences.json lists withdrawn codes. */
window.T = window.T || {};
T.screens = T.screens || {};

(function (T) {
  'use strict';
  const { h } = T;

  T.LICENCE = {
    graceDays: 7,
    warnDays: 14,
    startingTrialEnd: '2027-01-31',   // for workbooks with no code yet (the first upload with licences)
    sheet: 'Licence', table: 'Licences',
    columns: ['LicenceID', 'Holder', 'Kind', 'Starts', 'Ends', 'Code', 'Entered', 'EnteredBy']
  };

  // ---------- dates as yyyy-mm-dd ----------
  const isoOf = d => `${d.getFullYear()}-${String(d.getMonth() + 1).padStart(2, '0')}-${String(d.getDate()).padStart(2, '0')}`;
  const dayNo = s => { const [y, m, d] = String(s).split('-').map(Number); return Date.UTC(y, m - 1, d) / 86400000; };
  T.licenceDays = (fromIso, toIso) => Math.round(dayNo(toIso) - dayNo(fromIso));
  const addDays = (s, n) => new Date((dayNo(s) + n) * 86400000).toISOString().slice(0, 10);
  T.ukDate = s => (s ? String(s).split('-').reverse().join('/') : '');

  // ---------- reading and checking a code ----------
  const fromB64url = s => {
    const b = atob(s.replace(/-/g, '+').replace(/_/g, '/') + '==='.slice((s.length + 3) % 4));
    const out = new Uint8Array(b.length); for (let i = 0; i < b.length; i++) out[i] = b.charCodeAt(i); return out;
  };
  /** { body, payload, sig } from a pasted code (spaces and line breaks ignored); throws if it isn't one */
  T.parseLicence = function (code) {
    const m = /^ANTIC1\.([A-Za-z0-9_-]+)\.([A-Za-z0-9_-]+)$/.exec(String(code || '').replace(/\s+/g, ''));
    if (!m) throw new Error('That isn’t an Antic licence code. Copy the whole code, starting ANTIC1.');
    let payload;
    try { payload = JSON.parse(new TextDecoder().decode(fromB64url(m[1]))); } catch (e) { throw new Error('That licence code is damaged. Copy it again.'); }
    if (!payload || payload.v !== 1 || !payload.id || !payload.name || !/^\d{4}-\d{2}-\d{2}$/.test(payload.end || '')) throw new Error('That licence code is damaged. Copy it again.');
    return { body: m[1], payload, sig: fromB64url(m[2]), code: 'ANTIC1.' + m[1] + '.' + m[2] };
  };
  let keyPromise = null;
  /** The payload of a genuine code; throws for anything else */
  T.verifyLicence = async function (code, jwk = T.LICENCE_PUBLIC_KEY) {
    const p = T.parseLicence(code);
    const subtle = (typeof crypto !== 'undefined' && crypto.subtle) || null;
    if (!subtle || !jwk) return Object.assign({ unchecked: true }, p.payload);   // a very old browser: taken on trust
    if (!keyPromise || keyPromise.jwk !== jwk) {
      keyPromise = subtle.importKey('jwk', jwk, { name: 'ECDSA', namedCurve: 'P-256' }, false, ['verify']);
      keyPromise.jwk = jwk;
    }
    const ok = await subtle.verify({ name: 'ECDSA', hash: 'SHA-256' }, await keyPromise, p.sig, new TextEncoder().encode('ANTIC1.' + p.body));
    if (!ok) throw new Error('That licence code isn’t genuine (it may have been changed). Ask for a new one.');
    return p.payload;
  };

  /** Where the licence stands on a date.
   *  payloads: the genuine codes in the workbook. opts: { withdrawn: [ids], channel, startingTrialEnd }.
   *  → { status: ok | ending | grace | ended | withdrawn, readOnly, holder, kind, id, end, daysLeft, starting, message } */
  T.licenceState = function (payloads, today, opts = {}) {
    const withdrawn = new Set(opts.withdrawn || []);
    const usable = payloads.filter(p => p && !(p.kind === 'Developer' && opts.channel === 'live'));
    const live = usable.filter(p => !withdrawn.has(p.id));
    let lic, starting = false;
    if (live.length) lic = live.slice().sort((a, b) => (a.end < b.end ? 1 : a.end > b.end ? -1 : 0))[0];
    else if (usable.length) {
      const w = usable[0];
      return { status: 'withdrawn', readOnly: true, holder: w.name, kind: w.kind, id: w.id, end: w.end, daysLeft: null, starting: false,
        message: `The licence for ${w.name} (${w.id}) has been withdrawn. Antic is read-only: enter a new licence code (Administration › Licence).` };
    } else { starting = true; lic = { name: null, kind: 'Starting trial', id: null, end: opts.startingTrialEnd || T.LICENCE.startingTrialEnd }; }
    const daysLeft = T.licenceDays(today, lic.end);   // 0 = its last day
    const graceEnd = addDays(lic.end, T.LICENCE.graceDays);
    const base = { holder: lic.name, kind: lic.kind, id: lic.id, end: lic.end, daysLeft, starting, graceEnd };
    const what = starting ? 'The trial' : `The ${String(lic.kind).toLowerCase()} licence${lic.name ? ' for ' + lic.name : ''}`;
    if (daysLeft >= 0) {
      const ending = daysLeft < T.LICENCE.warnDays;
      return Object.assign(base, { status: ending ? 'ending' : 'ok', readOnly: false,
        message: (starting ? 'No licence code entered yet: Antic is on its trial until ' + T.ukDate(lic.end) + '. '
          : ending ? `${what} ends on ${T.ukDate(lic.end)} (${daysLeft === 0 ? 'today' : daysLeft === 1 ? 'tomorrow' : 'in ' + daysLeft + ' days'}). ` : '')
          + (starting || ending ? 'Enter a licence code under Administration › Licence.' : '') });
    }
    if (T.licenceDays(today, graceEnd) >= 0) {
      return Object.assign(base, { status: 'grace', readOnly: false,
        message: `${what} ended on ${T.ukDate(lic.end)}. Antic becomes read-only after ${T.ukDate(graceEnd)}: enter a new licence code (Administration › Licence).` });
    }
    return Object.assign(base, { status: 'ended', readOnly: true,
      message: `${what} ended on ${T.ukDate(lic.end)}, so Antic is read-only: you can view and print, but not save, import or build the model. Enter a new licence code (Administration › Licence).` });
  };

  // ---------- today, from the site when it can be reached ----------
  /** The day as the site's clock has it (its Date header), else this computer's */
  T.licenceToday = async function () {
    try {
      const r = await fetch('version.json?licence=' + Date.now(), { cache: 'no-store' });
      const d = r.headers.get('date');
      if (d && !isNaN(Date.parse(d))) return isoOf(new Date(Date.parse(d)));
    } catch (e) { /* offline or blocked: use this computer's date */ }
    return isoOf(new Date());
  };
  /** Licence IDs withdrawn on the site (src/licences.json); none if it can't be read */
  T.withdrawnLicences = async function () {
    try {
      const r = await fetch('licences.json?t=' + Date.now(), { cache: 'no-store' });
      if (!r.ok) return [];
      const j = await r.json();
      return Array.isArray(j.withdrawn) ? j.withdrawn.map(String) : [];
    } catch (e) { return []; }
  };

  // ---------- the workbook's codes ----------
  T.licenceApplies = store => !store.online && (!!T.inExcel || /[?&]licence\b/.test(location.search));
  T.ensureLicenceTable = store => store.ensureTable(T.LICENCE.sheet, T.LICENCE.table, T.LICENCE.columns, 'Antic licence',
    'Licence codes entered in Antic (Administration › Licence). A code only works as issued: changing it stops it working.');
  async function storedCodes(store) {
    try { return (await store.loadTables([T.LICENCE.table]))[T.LICENCE.table].rows.filter(r => r.Code); } catch (e) { return []; }
  }

  /** Works out T.licence for this workbook and shows the bar; call after the store is ready (and again after a new code) */
  T.loadLicence = async function (store) {
    if (!T.licenceApplies(store)) { T.licence = null; T.renderLicenceBar(); return null; }
    const [rows, today, withdrawn] = await Promise.all([storedCodes(store), T.licenceToday(), T.withdrawnLicences()]);
    const payloads = [];
    for (const r of rows) { try { payloads.push(await T.verifyLicence(r.Code)); } catch (e) { /* not genuine: ignored */ } }
    T.licence = Object.assign(T.licenceState(payloads, today, { withdrawn, channel: document.body.dataset.channel || null }), { today, codes: rows });
    T.renderLicenceBar();
    return T.licence;
  };
  /** The red bar on every screen in grace, ended or withdrawn */
  T.renderLicenceBar = function () {
    let bar = document.getElementById('licence-bar');
    const L = T.licence;
    const show = L && (L.status === 'grace' || L.readOnly);
    if (!show) { if (bar) bar.remove(); return; }
    if (!bar) { bar = h('div#licence-bar.licence-bar', { role: 'status' }); document.getElementById('main').before(bar); }
    bar.replaceChildren(L.message + ' ', h('button.link', { onclick: () => T.go('licence') }, 'Licence'));
  };
  /** true (and a message) when the licence stops saving; use before Build model and Import */
  T.licenceStops = function () {
    if (!T.licence || !T.licence.readOnly) return false;
    T.toast(T.licence.message, 'bad');
    return true;
  };

  // ---------- Administration › Licence ----------
  T.screens.licence = {
    async mount(root, store) {
      if (!T.licenceApplies(store)) {
        root.replaceChildren(h('p.lead', store.online
          ? 'Antic online keeps each business’s licence with its account, so there’s nothing to enter here.'
          : 'Licence codes apply inside Excel. This browser preview needs none.'));
        return { isDirty: () => false };
      }
      await T.unguarded(() => T.ensureLicenceTable(store));
      await T.loadLicence(store);
      const canEdit = T.level('licence') >= 2;
      const L = T.licence;
      const input = h('textarea.licence-code', { rows: 4, placeholder: 'Paste the licence code here (it starts ANTIC1.)', 'aria-label': 'Licence code' });
      const msg = h('span.status');
      const stateText = { ok: 'Active', ending: 'Ending soon', grace: 'Ended: in its grace period', ended: 'Ended: read-only', withdrawn: 'Withdrawn: read-only' }[L.status];
      const left = L.daysLeft === null ? '' : L.daysLeft >= 0 ? `${L.daysLeft + 1} day${L.daysLeft === 0 ? '' : 's'} left, including today` : `ended ${-L.daysLeft} day${L.daysLeft === -1 ? '' : 's'} ago`;
      const rows = [];
      for (const r of L.codes) {
        let p = null, bad = '';
        try { p = await T.verifyLicence(r.Code); } catch (e) { bad = e.message; }
        rows.push(h('tr', h('td', p ? p.id : r.LicenceID || '—'), h('td', p ? p.name : r.Holder || '—'), h('td', p ? p.kind : r.Kind || '—'),
          h('td', p ? T.ukDate(p.start) : ''), h('td', p ? T.ukDate(p.end) : ''), h('td', T.formatDate(r.Entered)), h('td', bad ? h('span.bad', 'Not genuine') : r.EnteredBy || '')));
      }
      async function enter() {
        msg.className = 'status'; msg.textContent = 'Checking…';
        try {
          const p = await T.verifyLicence(input.value);
          if (p.kind === 'Developer' && document.body.dataset.channel === 'live') throw new Error('A Developer code works only on the test site.');
          const withdrawn = await T.withdrawnLicences();
          if (withdrawn.includes(p.id)) throw new Error(`That code (${p.id}) has been withdrawn. Ask for a new one.`);
          if (L.codes.some(r => String(r.Code).replace(/\s+/g, '') === T.parseLicence(input.value).code)) throw new Error('That code is already entered.');
          await T.unguarded(() => store.addRows(T.LICENCE.table, [{ LicenceID: p.id, Holder: p.name, Kind: p.kind,
            Starts: T.isoToSerial(p.start), Ends: T.isoToSerial(p.end), Code: T.parseLicence(input.value).code,
            Entered: T.isoToSerial(isoOf(new Date())), EnteredBy: T.session ? T.session.user.Name : null }]));
          try { await T.unguarded(() => store.formatColumns(T.LICENCE.table, { Starts: 'dd/mm/yyyy', Ends: 'dd/mm/yyyy', Entered: 'dd/mm/yyyy' })); } catch (e) { /* cosmetic */ }
          T.toast(`Licence ${p.id} entered: ${p.kind} for ${p.name} until ${T.ukDate(p.end)}`);
          input.value = '';
          await T.go('licence');
        } catch (e) { msg.textContent = e.message || String(e); msg.className = 'status bad'; }
      }
      root.replaceChildren(
        h('section.card.licence-card.' + L.status,
          h('h2', L.starting ? 'Trial (no licence code yet)' : `${L.kind} licence for ${L.holder}`),
          h('div.stats',
            h('div.stat', h('span.stat-label', 'Status'), h('span.stat-value', stateText)),
            h('div.stat', h('span.stat-label', 'Ends'), h('span.stat-value', T.ukDate(L.end))),
            h('div.stat', h('span.stat-label', 'Time left'), h('span.stat-value', left || '—')),
            L.id ? h('div.stat', h('span.stat-label', 'Licence ID'), h('span.stat-value', L.id)) : ''),
          L.message ? h('p', L.message.replace(/ ?Enter (a|a new) licence code (under )?\(?Administration › Licence\)?\.?/i, ' Enter a code below.').trim()) : '',
          h('p.hint', `After the end date there are ${T.LICENCE.graceDays} days of grace; then Antic is read-only until a new code is entered. Your data is never locked: the workbook stays yours.`)),
        h('section.card',
          h('h3', 'Enter a licence code'),
          canEdit ? [input, h('div.action-bar', msg, h('span.spacer'), h('button.primary', { onclick: enter }, 'Enter code'))]
            : h('p.muted', 'Ask an administrator to enter a new code.')),
        rows.length ? h('section.card', h('h3', 'Codes in this workbook'),
          h('div.table-wrap', h('table.data.left-text', h('thead', h('tr', ['ID', 'Holder', 'Kind', 'From', 'To', 'Entered', 'By'].map(x => h('th', x)))), h('tbody', rows)))) : '');
      return { isDirty: () => !!input.value.trim() };
    }
  };
})(window.T);

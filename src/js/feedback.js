/* Antic add-in: feedback - bugs, ideas and observations noted from any screen.
 * The 💬 button in the title bar (or Ctrl+Shift+F) opens a small form: a category and a note. Antic adds
 * where the user was (screen, record, panel version) and, for a bug, the last error the panel showed.
 * Notes go in the Feedback table on the Feedback sheet of the workbook. Administration > Feedback lists them.
 * When a new version is published, src/fixes.json lists the references dealt with; on opening, the panel
 * marks those items Done (or Won't do) in this workbook, with the version. */
window.T = window.T || {};
T.screens = T.screens || {};

(function (T) {
  'use strict';
  const { h } = T;
  T.FEEDBACK_COLUMNS = ['FeedbackID', 'Logged', 'User', 'Category', 'Text', 'Screen', 'Record', 'Version', 'LastError', 'Status', 'DoneIn'];
  T.FEEDBACK_CATEGORIES = ['Bug', 'Improvement', 'New feature', 'Question', 'Observation'];
  T.FEEDBACK_STATUSES = ['Open', 'Planned', 'Done', 'Won’t do'];
  const OPEN = s => !s || s === 'Open' || s === 'Planned';

  // ---------- the last error the panel showed (attached to a bug report) ----------
  const noteError = text => { if (text) T.lastError = { text: String(text).slice(0, 300), at: Date.now() }; };
  const toast = T.toast;
  T.toast = function (message, kind) { if (kind === 'bad') noteError(message); return toast.apply(this, arguments); };
  window.addEventListener('error', ev => noteError(ev.message));
  window.addEventListener('unhandledrejection', ev => noteError(ev.reason && (ev.reason.message || ev.reason)));
  const recentError = () => (T.lastError && Date.now() - T.lastError.at < 15 * 60000 ? T.lastError.text : '');

  // ---------- helpers ----------
  /** A reference unique across workbooks: FB- and six letters or digits (no look-alikes such as O and 0) */
  T.feedbackRef = () => { const a = '23456789ABCDEFGHJKMNPQRSTUVWXYZ'; let s = 'FB-'; for (let i = 0; i < 6; i++) s += a[Math.floor(Math.random() * a.length)]; return s; };
  /** now as an Excel date-time serial (local time) */
  const nowSerial = () => (Date.now() - new Date().getTimezoneOffset() * 60000) / 86400000 + 25569;
  T.formatDateTime = serial => {
    const n = Number(serial); if (!n) return '';
    const mins = Math.round((n - Math.floor(n)) * 1440), p = x => String(x).padStart(2, '0');
    return `${T.formatDate(Math.floor(n))} ${p(Math.floor(mins / 60) % 24)}:${p(mins % 60)}`;
  };
  const version = () => document.body.dataset.version || 'preview';
  /** where the user is: the screen, and the record open in it (the detail heading), if any */
  function context() {
    const item = T.currentArea ? T.MENU.find(m => m.id === T.currentArea) : null;
    const head = document.querySelector('#main .detail-head');
    let record = '';
    if (head && head.offsetParent !== null) {
      const t = head.querySelector('h2'), id = head.querySelector('span.muted');
      record = [t && t.textContent.trim(), id && id.textContent.trim()].filter(Boolean).join(' · ');
    }
    return { screen: item ? item.title : 'Home', record };
  }

  async function ensureFeedbackTable(store) {
    const made = await store.ensureTable('Feedback', 'Feedback', T.FEEDBACK_COLUMNS, 'Feedback',
      'Bugs, ideas and observations noted in the Antic panel (the 💬 button). Change their status in Administration > Feedback.');
    return made;
  }

  // ---------- the quick form ----------
  let open = false;
  T.openFeedback = function () {
    if (open || !T.session || !T.store) return;
    open = true;
    const ctx = context(), err = recentError();
    const cat = h('select', { 'aria-label': 'Category' }, T.FEEDBACK_CATEGORIES.map(c => h('option', { value: c }, c)));
    const text = h('textarea', { rows: 5, maxlength: 2000, placeholder: 'What did you notice? For a bug: what you did, and what happened.', 'aria-label': 'Your note' });
    const attach = h('input', { type: 'checkbox', checked: true });
    const errLine = h('li', { hidden: true }, 'Last error: ', h('i', err));
    const showErr = () => { errLine.hidden = !(err && cat.value === 'Bug'); };
    cat.addEventListener('change', showErr);
    const msg = h('span.field-error');
    const close = () => { open = false; document.removeEventListener('keydown', onKey, true); overlay.remove(); };
    async function save() {
      const note = text.value.trim();
      if (!note) { msg.textContent = 'Write a note first'; text.classList.add('invalid'); text.focus(); return; }
      saveBtn.disabled = true; msg.textContent = '';
      const ref = T.feedbackRef();
      const row = { FeedbackID: ref, Logged: +nowSerial().toFixed(6), User: T.session.user.Name, Category: cat.value, Text: note,
        Screen: attach.checked ? ctx.screen : null, Record: attach.checked && ctx.record ? ctx.record : null, Version: version(),
        LastError: attach.checked && cat.value === 'Bug' && err ? err : null, Status: 'Open', DoneIn: null };
      try {
        await T.unguarded(async () => {
          const made = await ensureFeedbackTable(T.store);
          await T.store.addRows('Feedback', [row]);
          if (made) { try { await T.store.formatColumns('Feedback', { Logged: 'dd/mm/yyyy hh:mm' }); } catch (e) { /* cosmetic */ } }
        });
        close();
        T.toast(`Thanks: noted as ${ref}`);
        document.dispatchEvent(new Event('antic:feedback'));
      } catch (e) { msg.textContent = 'Couldn’t save it: ' + (e.message || e); saveBtn.disabled = false; }
    }
    const onKey = ev => {
      if (ev.key === 'Escape') { ev.preventDefault(); close(); }
      else if (ev.key === 'Enter' && (ev.ctrlKey || ev.metaKey)) { ev.preventDefault(); save(); }
    };
    const saveBtn = h('button.primary', { onclick: save }, 'Save');
    const overlay = h('div.modal-overlay', { onclick: ev => { if (ev.target === overlay) close(); } },
      h('div.modal.feedback-form', { role: 'dialog', 'aria-modal': 'true', 'aria-label': 'Note a bug, idea or observation' },
        h('h3', 'Note a bug, idea or observation'),
        h('div.field', h('label', 'Kind'), cat),
        h('div.field', h('label', 'Note'), text, msg),
        h('label.check.small', attach, ' Attach where I am'),
        h('ul.feedback-context.small.muted', h('li', `Screen: ${ctx.screen}`), ctx.record ? h('li', `Record: ${ctx.record}`) : null,
          h('li', `Version: ${version()} · ${T.session.user.Name}`), errLine),
        h('div.modal-actions', h('span.hint', 'Ctrl+Enter saves'), h('span.spacer'), h('button', { onclick: close }, 'Cancel'), saveBtn)));
    attach.addEventListener('change', () => overlay.querySelector('.feedback-context').classList.toggle('off', !attach.checked));
    document.body.append(overlay);
    document.addEventListener('keydown', onKey, true);
    showErr();
    text.focus();
  };
  // Ctrl+Shift+F anywhere in the panel
  document.addEventListener('keydown', ev => {
    if ((ev.ctrlKey || ev.metaKey) && ev.shiftKey && (ev.key === 'F' || ev.key === 'f')) { ev.preventDefault(); T.openFeedback(); }
  });

  // ---------- marking items dealt with in a published version ----------
  /** src/fixes.json: { "fixes": [ { "ref": "FB-7K3Q2M", "status": "Done", "version": "2026-12-06", "note": "…" } ] } */
  T.applyFeedbackFixes = async function (store) {
    let list;
    try {
      const r = await fetch('fixes.json?t=' + Date.now(), { cache: 'no-store' });
      if (!r.ok) return 0;
      list = ((await r.json()) || {}).fixes || [];
    } catch (e) { return 0; }
    if (!list.length) return 0;
    let rows;
    try { rows = (await store.loadTables(['Feedback'])).Feedback.rows; } catch (e) { return 0; }   // no feedback in this workbook
    const byRef = new Map(list.filter(f => f && f.ref).map(f => [String(f.ref).trim().toUpperCase(), f]));
    const changes = [];
    for (const r of rows) {
      const f = byRef.get(String(r.FeedbackID || '').toUpperCase());
      if (!f) continue;
      const status = T.FEEDBACK_STATUSES.includes(f.status) ? f.status : f.status === "Won't do" ? 'Won’t do' : 'Done';
      const doneIn = f.version || version();
      if (r.Status !== status || (status === 'Done' && !r.DoneIn)) changes.push({ key: r.FeedbackID, values: { Status: status, DoneIn: status === 'Done' ? doneIn : (r.DoneIn || null) } });
    }
    if (!changes.length) return 0;
    try { await T.unguarded(() => store.updateRows('Feedback', 'FeedbackID', changes)); } catch (e) { console.warn('Feedback fixes not applied', e); return 0; }
    const done = changes.filter(c => c.values.Status === 'Done').length;
    if (done) T.toast(`${done} feedback item${done === 1 ? '' : 's'} dealt with in this version`);
    return changes.length;
  };

  // ---------- Administration > Feedback ----------
  T.screens.feedback = {
    async mount(root, store) {
      let rows = [], status = 'open', category = '', selected = null, draft = null;
      async function load() {
        try { rows = (await store.loadTables(['Feedback'])).Feedback.rows.filter(r => r.FeedbackID); } catch (e) { rows = []; }
        rows.sort((a, b) => (Number(b.Logged) || 0) - (Number(a.Logged) || 0));
      }
      const statusSel = h('select', { 'aria-label': 'Status', onchange: ev => { status = ev.target.value; renderList(); } },
        [['open', 'Open and planned'], ['all', 'All'], ...T.FEEDBACK_STATUSES.map(s => [s, s])].map(([v, l]) => h('option', { value: v }, l)));
      const catSel = h('select', { 'aria-label': 'Category', onchange: ev => { category = ev.target.value; renderList(); } },
        [['', 'All kinds'], ...T.FEEDBACK_CATEGORIES.map(c => [c, c])].map(([v, l]) => h('option', { value: v }, l)));
      const count = h('p.count');
      const list = h('ul.list', { role: 'listbox', 'aria-label': 'Feedback' });
      const detail = h('div.detail');
      const layout = h('div.master-detail',
        h('div.master',
          h('div.toolbar', h('button.primary.small', { onclick: () => T.openFeedback() }, '+ New'), h('button.small', { onclick: copyAll, title: 'Copy the items listed, for an email' }, 'Copy as text')),
          h('div.filters', statusSel, catSel), count, list),
        detail);
      root.replaceChildren(layout);
      // a note added with the 💬 button while this screen is open shows up straight away
      const added = () => {
        if (!layout.isConnected) { document.removeEventListener('antic:feedback', added); return; }   // the screen has been left
        setTimeout(async () => { await load(); renderList(); }, 300);
      };
      document.addEventListener('antic:feedback', added);

      const shown = () => rows.filter(r => (status === 'all' ? true : status === 'open' ? OPEN(r.Status) : r.Status === status) && (!category || r.Category === category));
      function renderList() {
        const rs = shown();
        count.textContent = `${rs.length} item${rs.length === 1 ? '' : 's'}`;
        T.clear(list);
        for (const r of rs) {
          const active = selected === r.FeedbackID;
          list.append(h('li', { role: 'option', 'aria-selected': active ? 'true' : 'false', class: active ? 'active' : null, onclick: () => select(r.FeedbackID) },
            h('span.li-main', h('strong', String(r.Text || '').split('\n')[0].slice(0, 90)),
              h('span.muted', [r.FeedbackID, T.formatDateTime(r.Logged), r.User, r.Screen].filter(Boolean).join(' · '))),
            h('span.badge.' + (r.Category === 'Bug' ? 'warn' : 'type'), r.Category || '—'),
            OPEN(r.Status) ? null : h('span.badge.customer', r.Status)));
        }
        if (!rs.length) list.append(h('li.empty-row', rows.length ? 'Nothing matches.' : 'No feedback yet. Use the 💬 button at the top of any screen.'));
      }
      function select(id) {
        selected = id;
        const r = rows.find(x => x.FeedbackID === id);
        draft = r ? { Status: r.Status || 'Open', DoneIn: r.DoneIn || '' } : null;
        layout.classList.add('show-detail');
        renderList(); renderDetail();
      }
      function renderDetail() {
        T.clear(detail);
        const r = rows.find(x => x.FeedbackID === selected);
        if (!r) { detail.append(h('p.empty', 'Choose an item to see it in full and change its status.')); return; }
        const dirty = () => draft.Status !== (r.Status || 'Open') || String(draft.DoneIn || '') !== String(r.DoneIn || '');
        const saveBtn = h('button.primary', { disabled: true, onclick: save }, 'Save');
        const changed = () => { saveBtn.disabled = !dirty(); };
        detail.append(
          h('div.detail-head', h('button.link.only-narrow', { onclick: () => { selected = null; layout.classList.remove('show-detail'); renderList(); renderDetail(); } }, '‹ List'),
            h('h2', r.Category || 'Feedback'), h('span.muted', r.FeedbackID)),
          h('section.card',
            h('p.feedback-text', r.Text || ''),
            h('dl.feedback-meta',
              h('dt', 'Noted'), h('dd', `${T.formatDateTime(r.Logged)} by ${r.User || '—'}`),
              r.Screen ? [h('dt', 'Screen'), h('dd', r.Screen)] : null,
              r.Record ? [h('dt', 'Record'), h('dd', r.Record)] : null,
              h('dt', 'Version'), h('dd', r.Version || '—'),
              r.LastError ? [h('dt', 'Last error'), h('dd', r.LastError)] : null)),
          h('section.card', h('div.grid2',
            h('div.field', h('label', { for: 'fb_status' }, 'Status'),
              h('select#fb_status', { 'data-write': '', onchange: ev => { draft.Status = ev.target.value; changed(); } },
                T.FEEDBACK_STATUSES.map(s => h('option', { value: s, selected: draft.Status === s }, s)))),
            h('div.field', h('label', { for: 'fb_done' }, 'Done in version'),
              h('input#fb_done', { value: draft.DoneIn, maxlength: 40, placeholder: 'e.g. 2026-12-06', 'data-write': '', oninput: ev => { draft.DoneIn = ev.target.value; changed(); } })))),
          h('div.action-bar', h('span.spacer'),
            h('button.danger', { onclick: remove }, 'Delete'),
            saveBtn));
        async function save() {
          try {
            await store.updateRows('Feedback', 'FeedbackID', [{ key: r.FeedbackID, values: { Status: draft.Status, DoneIn: draft.DoneIn.trim() || null } }]);
            T.toast(`Saved ${r.FeedbackID}`);
            await load(); renderList(); select(r.FeedbackID);
          } catch (e) { T.toast('Couldn’t save: ' + (e.message || e), 'bad'); }
        }
        async function remove() {
          if (!(await T.confirmDelete(`feedback ${r.FeedbackID}`))) return;
          try {
            await store.deleteRows('Feedback', 'FeedbackID', [r.FeedbackID]);
            T.toast(`Deleted ${r.FeedbackID}`);
            selected = null; layout.classList.remove('show-detail');
            await load(); renderList(); renderDetail();
          } catch (e) { T.toast('Couldn’t delete: ' + (e.message || e), 'bad'); }
        }
      }
      async function copyAll() {
        const rs = shown();
        if (!rs.length) { T.toast('Nothing to copy', 'info'); return; }
        const text = rs.map(r => [`${r.FeedbackID}  ${r.Category || ''}  (${r.Status || 'Open'})`, `${T.formatDateTime(r.Logged)} · ${r.User || ''} · ${[r.Screen, r.Record].filter(Boolean).join(' · ')} · version ${r.Version || ''}`,
          String(r.Text || ''), r.LastError ? `Last error: ${r.LastError}` : null].filter(Boolean).join('\n')).join('\n\n');
        try { await navigator.clipboard.writeText(text); }
        catch (e) {   // the clipboard API can be blocked in Office panels: fall back to a selected text box
          const box = h('textarea', { style: 'position:fixed;left:-9999px' }, text);
          document.body.append(box); box.select(); document.execCommand('copy'); box.remove();
        }
        T.toast(`${rs.length} item${rs.length === 1 ? '' : 's'} copied: paste them into an email`);
      }

      await load();
      renderList(); renderDetail();
      return { isDirty: () => false, unmount: () => document.removeEventListener('antic:feedback', added) };
    }
  };
})(window.T);

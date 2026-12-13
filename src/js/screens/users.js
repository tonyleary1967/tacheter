/* Antic add-in: Users & roles screen (Administration). Users get a role; a role is a level
 * (None, View, Edit, Manage) for each screen. Tables and rules are in access.js. */
window.T = window.T || {};
T.screens = T.screens || {};

(function (T) {
  'use strict';
  const { h } = T;

  const activeAdmins = (data, exceptId) => data.Users.rows.filter(u => u.UserID !== exceptId && T.isYes(u.Active) && data.adminRoles.has(u.RoleID));

  // ======================================================================= Users
  const users = T.recordView({
    table: 'Users', key: 'UserID', idFmt: T.IDS.user, noun: 'user', listLabel: 'Users', duplicate: false,
    tables: ['Users', 'Roles'],
    searchPlaceholder: 'Search users',
    prepare(data) {
      data.Users.rows = data.Users.rows.filter(u => u.UserID);
      data.rows = data.Users.rows;
      data.Roles.rows = data.Roles.rows.filter(r => r.RoleID);
      data.roleById = T.byKey(data.Roles.rows, 'RoleID');
      data.adminRoles = new Set(data.Roles.rows.filter(r => T.isYes(r.Locked)).map(r => r.RoleID));
    },
    filters: [
      { id: 'active', kind: 'segmented', all: 'All', options: () => [['Yes', 'Active'], ['No', 'Inactive']], test: (r, v) => (T.isYes(r.Active) ? 'Yes' : 'No') === v },
      { id: 'role', kind: 'select', all: 'All roles', options: data => data.Roles.rows.map(r => [r.RoleID, r.Name]), test: (r, v) => r.RoleID === v }
    ],
    searchText: (r, data) => [r.UserID, r.Name, r.Email, (data.roleById.get(r.RoleID) || {}).Name].join(' '),
    sort: (a, b) => String(a.Name).localeCompare(String(b.Name)),
    item: (r, data) => ({
      title: r.Name,
      sub: `${r.UserID} · ${(data.roleById.get(r.RoleID) || {}).Name || 'No role'}${r.Email ? ' · ' + r.Email : ''}`,
      badge: !T.isYes(r.Active) ? 'Inactive' : (r.PinHash ? null : 'No PIN yet'), badgeClass: 'warn'
    }),
    defaults: data => ({ Active: 'Yes', RoleID: (data.Roles.rows.find(r => r.Name === 'General user') || {}).RoleID || '' }),
    fields: [
      { k: 'Name', label: 'Name', kind: 'text', required: true, unique: true, span: true, hint: 'As it appears on the sign-in list' },
      { k: 'Email', label: 'Email', kind: 'text', span: true, hint: 'Optional, for your records' },
      { k: 'RoleID', label: 'Role', kind: 'select', required: true, rerender: true, options: data => data.Roles.rows.map(r => [r.RoleID, r.Name]),
        hint: (d, data) => (data.roleById.get(d.RoleID) || {}).Description || '' },
      { k: 'Active', label: 'Can sign in', kind: 'select', required: true, options: () => [['Yes', 'Yes'], ['No', 'No (keeps the record)']] }
    ],
    heading: (d, data, isNew) => isNew ? 'New user' : (d.Name || d.UserID),
    validate(d, data, errors) {
      const before = data.Users.rows.find(u => u.UserID === d.UserID);
      const wasAdmin = before && T.isYes(before.Active) && data.adminRoles.has(before.RoleID);
      const staysAdmin = d.Active === 'Yes' && data.adminRoles.has(d.RoleID);
      if (wasAdmin && !staysAdmin && !activeAdmins(data, d.UserID).length) errors.RoleID = 'Antic needs at least one active System admin';
    },
    blockDelete: (r, data) => {
      if (T.session && r.UserID === T.session.user.UserID) return 'You can’t delete yourself';
      if (data.adminRoles.has(r.RoleID) && T.isYes(r.Active) && !activeAdmins(data, r.UserID).length) return 'The last active System admin can’t be deleted';
      return null;
    },
    usageNote: r => r.PinHash ? 'Has a PIN. Reset it if the user has forgotten it: they choose a new one when they next sign in.' : 'Chooses a PIN the first time they sign in.',
    actions: (r, data, ctx) => [r.PinHash ? h('button', { title: 'The user chooses a new PIN at their next sign-in', onclick: async () => {
      if (!(await T.confirm(`Reset ${r.Name}’s PIN? They will choose a new one when they next sign in.`, { title: 'Reset PIN', ok: 'Reset PIN' }))) return;
      try { await ctx.store.updateRows('Users', 'UserID', [{ key: r.UserID, values: { PinHash: null } }]); T.toast('PIN reset'); await ctx.reload(); }
      catch (e) { T.toast('Couldn’t reset it: ' + (e.message || e), 'bad'); }
    } }, 'Reset PIN') : null].filter(Boolean),
    afterSave: async (id, store) => { if (T.session && id === T.session.user.UserID) await T.refreshSession(store); }
  });

  // ======================================================================= Roles
  const roles = {
    async mount(root, store) {
      let access, draft = null, original = null;
      const isDirty = () => !!draft && JSON.stringify(draft) !== original;
      const list = h('ul.list', { role: 'listbox', 'aria-label': 'Roles' });
      const detail = h('div.detail');
      const layout = h('div.master-detail',
        h('div.master', h('div.toolbar', h('button.primary.small', { onclick: () => select(null) }, '+ New role'), h('button.small', { onclick: () => select(undefined) }, 'Compare roles')),
          h('p.hint', 'Each level includes the ones before it: View, then Edit (add and change), then Manage (also delete).'), list),
        detail);
      root.replaceChildren(layout);

      async function load() { access = await T.loadAccess(store); }
      const usersOf = id => access.users.filter(u => u.RoleID === id);
      const isLocked = r => r && T.isYes(r.Locked);

      function renderList() {
        T.clear(list);
        for (const r of access.roles) {
          const n = usersOf(r.RoleID).length;
          const active = draft && draft.RoleID === r.RoleID;
          list.append(h('li', { role: 'option', class: active ? 'active' : null, 'aria-selected': active ? 'true' : 'false', onclick: () => select(r.RoleID) },
            h('span.li-main', h('strong', r.Name), h('span.muted', `${r.RoleID} · ${n} user${n === 1 ? '' : 's'}`)),
            isLocked(r) ? h('span.badge.type', 'Fixed') : null));
        }
      }

      async function select(id) {
        if (isDirty() && !(await T.confirmDiscard('Discard your unsaved changes to this role?'))) return;
        if (id === undefined) { draft = null; original = null; layout.classList.add('show-detail'); renderList(); renderCompare(); return; }
        const r = id ? access.roles.find(x => x.RoleID === id) : null;
        const lv = r ? T.roleLevels(access, id) : Object.fromEntries(T.MENU.map(m => [m.id, 0]));
        draft = { RoleID: r ? r.RoleID : null, Name: r ? r.Name : '', Description: r ? (r.Description || '') : '', Locked: r ? r.Locked : 'No',
          levels: Object.fromEntries(T.MENU.map(m => [m.id, T.LEVELS[lv[m.id]]])) };
        original = JSON.stringify(draft);
        layout.classList.add('show-detail');
        renderList(); renderDetail();
      }

      function grid(levelsOf, editable, columns) {
        // columns: [{ title, levels }] - one column per role when comparing, or one editable column
        return h('table.data.perm-grid',
          h('thead', h('tr', h('th', 'Screen'), columns.map(c => h('th', c.title)))),
          T.GROUPS.map(g => h('tbody',
            h('tr.group-row', h('th', { colspan: columns.length + 1 }, g.title)),
            T.MENU.filter(m => m.group === g.id).map(m => h('tr',
              h('td', m.title, T.AREA_NOTES[m.id] ? h('span.hint', T.AREA_NOTES[m.id]) : null),
              columns.map(c => h('td', editable
                ? h('select', { 'aria-label': m.title, disabled: !!c.locked, onchange: ev => { c.levels[m.id] = ev.target.value; refresh(); } },
                  T.LEVELS.map(l => h('option', { value: l, selected: c.levels[m.id] === l, title: T.LEVEL_HELP[l] }, l)))
                : h('span.level.l' + T.LEVELS.indexOf(c.levels[m.id]), c.levels[m.id]))))))));
      }

      function renderCompare() {
        T.clear(detail).append(
          h('div.detail-head', h('button.link.only-narrow', { onclick: () => { layout.classList.remove('show-detail'); T.clear(detail); } }, '‹ List'), h('h2', 'Compare roles')),
          h('section.card.scroll-x', grid(null, false, access.roles.map(r => { const lv = T.roleLevels(access, r.RoleID); return { title: r.Name, levels: Object.fromEntries(T.MENU.map(m => [m.id, T.LEVELS[lv[m.id]]])) }; }))));
      }

      function renderDetail() {
        T.clear(detail);
        if (!draft) { detail.append(h('p.empty', 'Choose a role to see or change what it can do, or add a new one.')); return; }
        const isNew = !draft.RoleID;
        const locked = isLocked(draft);
        const n = isNew ? 0 : usersOf(draft.RoleID).length;
        const field = (k, label, attrs) => h('div.field.span2', h('label', { for: 'ro_' + k }, label),
          h('input', Object.assign({ id: 'ro_' + k, value: draft[k], disabled: locked || null, oninput: ev => { draft[k] = ev.target.value; refresh(); } }, attrs)));
        detail.append(...[
          h('div.detail-head',
            h('button.link.only-narrow', { onclick: async () => { if (!isDirty() || await T.confirmDiscard()) { draft = null; layout.classList.remove('show-detail'); renderList(); renderDetail(); } } }, '‹ List'),
            h('h2', isNew ? 'New role' : draft.Name), isNew ? null : h('span.muted', draft.RoleID)),
          h('section.card', h('div.grid2', field('Name', 'Role name *', { maxlength: 40 }), field('Description', 'Description', { maxlength: 120 }))),
          locked ? h('div.notice', 'System admin can always do everything, so Antic can never be locked out. It can’t be changed or deleted.') : null,
          h('section.card.scroll-x', h('h3', 'What this role can do'), grid(null, true, [{ title: 'Level', levels: draft.levels, locked }])),
          isNew ? null : h('p.muted.small', n ? `Users with this role: ${usersOf(draft.RoleID).map(u => u.Name).join(', ')}. Changes apply when they next open Tacheter.` : 'No users have this role yet.'),
          locked ? null : h('div.action-bar',
            h('span.status#ro_msg'), h('span.spacer'),
            isNew ? null : h('button.danger', { onclick: remove, disabled: n > 0, title: n ? 'Give its users another role first' : null }, 'Delete'),
            isNew ? null : h('button', { onclick: duplicate, title: 'Copy this role into a new one' }, 'Duplicate'),
            h('button#ro_undo', { onclick: () => { const id = draft.RoleID; draft = null; select(id); } }, isNew ? 'Clear' : 'Undo changes'),
            h('button.primary#ro_save', { onclick: save }, isNew ? 'Add' : 'Save'))
        ].filter(Boolean));
        refresh();
      }
      function refresh() {
        const btn = detail.querySelector('#ro_save'), undo = detail.querySelector('#ro_undo'), msg = detail.querySelector('#ro_msg');
        if (btn) btn.disabled = !isDirty() && !!draft.RoleID;
        if (undo && draft.RoleID) undo.disabled = !isDirty();
        if (msg && !msg.classList.contains('bad')) msg.textContent = isDirty() ? 'Unsaved changes' : '';
      }
      function duplicate() {
        const copy = JSON.parse(JSON.stringify(draft));
        draft = Object.assign(copy, { RoleID: null, Name: copy.Name + ' (copy)', Locked: 'No' });
        original = null;
        renderList(); renderDetail();
        T.toast('Copied - change what you need, then Add', 'info');
      }
      async function save() {
        const msg = detail.querySelector('#ro_msg');
        const name = draft.Name.trim();
        const bad = t => { msg.textContent = t; msg.className = 'status bad'; };
        if (!name) return bad('Enter a name');
        if (access.roles.some(r => r.RoleID !== draft.RoleID && String(r.Name).toLowerCase() === name.toLowerCase())) return bad('A role already has that name');
        try {
          msg.className = 'status'; msg.textContent = 'Saving…';
          let id = draft.RoleID;
          const fields = { Name: name, Description: draft.Description.trim() || null };
          if (!id) {
            id = T.nextId(access.roles.map(r => r.RoleID), T.IDS.role.prefix, T.IDS.role.width);
            await store.addRows('Roles', [Object.assign({ RoleID: id, Locked: 'No' }, fields)]);
          } else {
            await store.updateRows('Roles', 'RoleID', [{ key: id, values: fields }]);
            const old = access.perms.filter(p => p.RoleID === id).map(p => p.RolePermID);
            if (old.length) await store.deleteRows('RolePermissions', 'RolePermID', old);
          }
          const ids = access.perms.map(p => p.RolePermID);
          const recs = T.MENU.map(m => {
            const pid = T.nextId(ids, T.IDS.rolePerm.prefix, T.IDS.rolePerm.width); ids.push(pid);
            return { RolePermID: pid, RoleID: id, Area: m.id, Level: draft.levels[m.id] };
          });
          await store.addRows('RolePermissions', recs);
          if (T.session && T.session.user.RoleID === id) await T.refreshSession(store);
          T.toast(`Saved ${name}`);
          await load(); draft = null; original = null; select(id);
        } catch (e) { bad('Couldn’t save: ' + (e.message || e)); }
      }
      async function remove() {
        if (!(await T.confirmDelete(`the role "${draft.Name}"`))) return;
        try {
          const id = draft.RoleID;
          const old = access.perms.filter(p => p.RoleID === id).map(p => p.RolePermID);
          if (old.length) await store.deleteRows('RolePermissions', 'RolePermID', old);
          await store.deleteRows('Roles', 'RoleID', [id]);
          T.toast('Role deleted');
          await load(); draft = null; original = null; layout.classList.remove('show-detail');
          renderList(); renderDetail();
        } catch (e) { T.toast('Couldn’t delete: ' + (e.message || e), 'bad'); }
      }

      await load();
      renderList(); renderDetail();
      return { isDirty };
    }
  };

  // Antic online: people sign in with their Microsoft account, so there's no PIN list to keep here
  const usersOnline = {
    async mount(root, store) {
      root.replaceChildren(h('div.card',
        h('p', 'Online, people sign in with their own Microsoft account, and each person’s role is kept with their membership of this business.'),
        h('p.small.muted', `This development copy signs you in as ${store.user}, a System admin. Inviting people and choosing their roles arrives with Microsoft sign-in. Roles and what each can do are on the Roles tab.`)));
      return { isDirty: () => false };
    }
  };

  T.screens.users = T.tabbedScreen([
    { id: 'users', label: 'Users', view: { mount: (root, store) => (store.online ? usersOnline : users).mount(root, store) } },
    { id: 'roles', label: 'Roles', view: roles }
  ]);
})(window.T);

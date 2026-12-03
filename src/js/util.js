/* Tacheter add-in: small shared helpers. Plain script (no build step); everything hangs off window.T. */
window.T = window.T || {};

(function (T) {
  'use strict';

  // ---------- dates: Excel stores days since 30/12/1899 ----------
  const EXCEL_EPOCH_MS = Date.UTC(1899, 11, 30);
  const DAY_MS = 86400000;

  T.serialToDate = function (serial) {
    if (serial === null || serial === '' || isNaN(serial)) return null;
    return new Date(EXCEL_EPOCH_MS + Math.round(Number(serial) * DAY_MS));
  };
  T.dateToSerial = function (d) {
    return d ? Math.round((d.getTime() - EXCEL_EPOCH_MS) / DAY_MS) : null;
  };
  /** dd/mm/yyyy, always UK, whatever the computer's region */
  T.formatDate = function (serial) {
    const d = T.serialToDate(serial);
    if (!d) return '';
    const p = n => String(n).padStart(2, '0');
    return `${p(d.getUTCDate())}/${p(d.getUTCMonth() + 1)}/${d.getUTCFullYear()}`;
  };
  /** for <input type="date"> (yyyy-mm-dd) */
  T.serialToIso = function (serial) {
    const d = T.serialToDate(serial);
    return d ? d.toISOString().slice(0, 10) : '';
  };
  T.isoToSerial = function (iso) {
    if (!iso) return null;
    const [y, m, d] = iso.split('-').map(Number);
    return T.dateToSerial(new Date(Date.UTC(y, m - 1, d)));
  };

  // ---------- numbers ----------
  T.num = function (v) {
    if (v === null || v === undefined || v === '') return null;
    const n = Number(String(v).replace(/[£,%\s]/g, ''));
    return isNaN(n) ? null : n;
  };
  // ---------- currencies ----------
  // Every amount is stored in the currency it was entered in; it's converted only in reports (docs/contract-terms-proposal.md).
  T.CURRENCY_SYMBOLS = { GBP: '£', USD: '$', EUR: '€', Euro: '€', JPY: '¥', CNY: '¥', INR: '₹', AUD: 'A$', CAD: 'C$', NZD: 'NZ$', CHF: 'CHF ', SEK: 'kr ', NOK: 'kr ', DKK: 'kr ' };
  /** '£' for GBP, '$' for USD…, otherwise the code and a space. No currency: the display currency (default £) */
  T.curSymbol = function (cur) {
    const c = cur || T.displayCurrency || 'GBP';
    return T.CURRENCY_SYMBOLS[c] || (String(c) + ' ');
  };
  /** money with its currency's symbol: formatMoney(12.5) '£12.50'; formatMoney(12.5, 2, 'USD') '$12.50' */
  T.formatMoney = function (v, dp = 2, cur) {
    const n = T.num(v);
    if (n === null) return '';
    const s = T.curSymbol(cur);
    return (n < 0 ? '-' : '') + s + Math.abs(n).toLocaleString('en-GB', { minimumFractionDigits: dp, maximumFractionDigits: dp });
  };
  /** { currency: rate to GBP } from the AppliedFx table rows (GBP and unknown currencies are 1) */
  T.fxRates = function (appliedFxRows) {
    const out = { GBP: 1 };
    for (const r of appliedFxRows || []) if (r.Curr) out[r.Curr] = Number(r.RatetoGBP) || 1;
    return out;
  };
  /** Multiplier from one currency to another, through GBP. Blank means `base` (the reporting currency). */
  T.fxFactor = function (fx, from, to, base) {
    const f = from || base || 'GBP', t = to || base || 'GBP';
    if (f === t) return 1;
    const rf = (fx && fx[f]) || 1, rt = (fx && fx[t]) || 1;
    return rf / rt;
  };
  T.convertAmount = (amount, fx, from, to, base) => (amount === null || amount === undefined ? amount : amount * T.fxFactor(fx, from, to, base));
  T.formatPct = function (fraction, dp = 1) {
    const n = T.num(fraction);
    if (n === null) return '';
    return (n * 100).toLocaleString('en-GB', { maximumFractionDigits: dp }) + '%';
  };
  /** Formats a term parameter by its unit (%, days, £, number, text) */
  T.formatByUnit = function (value, unit) {
    if (value === null || value === undefined || value === '') return '';
    switch (unit) {
      case '%': return T.formatPct(value, 2);
      case 'days': return `${value} days`;
      case '£': return T.formatMoney(value);
      default: return String(value);
    }
  };

  // ---------- DOM ----------
  /** h('div.card#x', {onclick}, child, ...) - tiny element builder */
  T.h = function (tag, attrs, ...children) {
    const m = tag.match(/^([a-z0-9]+)((?:[.#][\w-]+)*)$/i);
    const el = document.createElement(m ? m[1] : tag);
    if (m && m[2]) {
      m[2].replace(/([.#])([\w-]+)/g, (_, kind, name) => {
        if (kind === '.') el.classList.add(name); else el.id = name;
      });
    }
    if (attrs && (typeof attrs !== 'object' || attrs instanceof Node || Array.isArray(attrs))) {
      children.unshift(attrs); attrs = null;
    }
    for (const [k, v] of Object.entries(attrs || {})) {
      if (v === null || v === undefined || v === false) continue;
      if (k.startsWith('on') && typeof v === 'function') el.addEventListener(k.slice(2), v);
      else if (k === 'class') el.className = v;
      else if (k === 'value') el.value = v;
      else if (k === 'checked' || k === 'disabled' || k === 'selected') el[k] = !!v;
      else el.setAttribute(k, v === true ? '' : v);
    }
    for (const c of children.flat(Infinity)) {
      if (c === null || c === undefined || c === false) continue;
      el.append(c instanceof Node ? c : document.createTextNode(String(c)));
    }
    return el;
  };

  T.clear = function (el) { while (el.firstChild) el.removeChild(el.firstChild); return el; };

  T.toast = function (message, kind = 'ok') {
    const host = document.getElementById('toast');
    const t = T.h('div.toast-item.' + kind, message);
    host.append(t);
    setTimeout(() => t.classList.add('leaving'), 2800);
    setTimeout(() => t.remove(), 3200);
  };

  /** Asks a yes/no question in the panel. Office add-in panels block window.confirm (it silently
   *  answers Cancel inside Excel), so every confirmation goes through this. Resolves true or false. */
  T.confirm = function (message, opts = {}) {
    return new Promise(resolve => {
      const prev = document.activeElement;
      let done = false;
      const close = answer => {
        if (done) return; done = true;
        document.removeEventListener('keydown', onKey, true);
        overlay.remove();
        if (prev && prev.focus) prev.focus();
        resolve(answer);
      };
      const onKey = ev => {
        if (ev.key === 'Escape') { ev.preventDefault(); close(false); }
        else if (ev.key === 'Enter' && !opts.danger) { ev.preventDefault(); close(true); }
      };
      const ok = T.h('button.' + (opts.danger ? 'danger' : 'primary'), { onclick: () => close(true) }, opts.ok || 'OK');
      const cancel = T.h('button', { onclick: () => close(false) }, opts.cancel || 'Cancel');
      const overlay = T.h('div.modal-overlay', { onclick: ev => { if (ev.target === overlay) close(false); } },
        T.h('div.modal', { role: 'alertdialog', 'aria-modal': 'true', 'aria-label': opts.title || 'Confirm' },
          opts.title ? T.h('h3', opts.title) : null,
          T.h('p', message),
          T.h('div.modal-actions', cancel, ok)));
      document.body.append(overlay);
      document.addEventListener('keydown', onKey, true);
      (opts.danger ? cancel : ok).focus();
    });
  };
  /** Asks for a line of text in the panel (window.prompt is blocked in Office panels too).
   *  Resolves the trimmed text, or null if cancelled. opts: { title, ok, value, validate(text) -> error|null } */
  T.askText = function (message, opts = {}) {
    return new Promise(resolve => {
      let done = false;
      const input = T.h('input', opts.password
        ? { type: 'password', inputmode: 'numeric', autocomplete: 'off', maxlength: 12 }
        : { value: opts.value || '', maxlength: opts.maxlength || 60 });
      const err = T.h('span.field-error');
      const close = answer => { if (done) return; done = true; document.removeEventListener('keydown', onKey, true); overlay.remove(); resolve(answer); };
      const submit = () => {
        const v = input.value.trim();
        const e = !v ? (opts.password ? 'Enter your PIN' : 'Enter a name') :(opts.validate ? opts.validate(v) : null);
        if (e) { err.textContent = e; input.classList.add('invalid'); return; }
        close(v);
      };
      const onKey = ev => { if (ev.key === 'Escape') { ev.preventDefault(); close(null); } else if (ev.key === 'Enter') { ev.preventDefault(); submit(); } };
      const overlay = T.h('div.modal-overlay', { onclick: ev => { if (ev.target === overlay) close(null); } },
        T.h('div.modal', { role: 'dialog', 'aria-modal': 'true', 'aria-label': opts.title || message },
          opts.title ? T.h('h3', opts.title) : null,
          T.h('div.field', T.h('label', message), input, err),
          T.h('div.modal-actions', T.h('button', { onclick: () => close(null) }, 'Cancel'), T.h('button.primary', { onclick: submit }, opts.ok || 'OK'))));
      document.body.append(overlay);
      document.addEventListener('keydown', onKey, true);
      input.focus(); input.select();
    });
  };

  /** The standard "discard unsaved changes?" question */
  T.confirmDiscard = message => T.confirm(message || 'Discard your unsaved changes?', { ok: 'Discard changes', cancel: 'Keep editing' });
  /** The standard delete question */
  T.confirmDelete = what => T.confirm(`Delete ${what}? This can't be undone here (use Excel's Undo straight away if needed).`, { title: 'Delete', ok: 'Delete', danger: true });

  /** Returns the next ID like C894 / ET1822 / CT010 given existing IDs with the same prefix */
  T.nextId = function (existingIds, prefix, width) {
    let max = 0;
    for (const id of existingIds) {
      if (typeof id !== 'string' || !id.startsWith(prefix)) continue;
      const n = parseInt(id.slice(prefix.length), 10);
      if (!isNaN(n) && n > max) max = n;
    }
    return prefix + String(max + 1).padStart(width, '0');
  };

  // ---------- A1 addresses ----------
  T.colLetter = function (n) { let s = ''; while (n > 0) { const m = (n - 1) % 26; s = String.fromCharCode(65 + m) + s; n = Math.floor((n - 1) / 26); } return s; };
  T.colNumber = function (letters) { let n = 0; for (const ch of letters.toUpperCase()) n = n * 26 + ch.charCodeAt(0) - 64; return n; };
  /** rows and columns in an address like "C10:AB24" or "D5" */
  T.rangeDims = function (address) {
    const parts = address.replace(/\$/g, '').split('!').pop().split(':');
    const p = s => { const m = s.match(/^([A-Z]+)(\d+)$/i); return { c: T.colNumber(m[1]), r: +m[2] }; };
    const a = p(parts[0]), b = p(parts[1] || parts[0]);
    return { rows: b.r - a.r + 1, cols: b.c - a.c + 1 };
  };

  T.byKey = function (rows, key) {
    const m = new Map();
    for (const r of rows) m.set(r[key], r);
    return m;
  };
})(window.T);

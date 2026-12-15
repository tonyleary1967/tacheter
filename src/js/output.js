/* Antic add-in: Print, PDF and PowerPoint.
 * A screen describes what to print as a document:
 *   { title, subtitle, meta: [lines], blocks: [...] }   blocks:
 *     { type: 'section', text }                         a report's name on a dashboard
 *     { type: 'tiles', heading, items: [{ label, value, note, neg, good }] }
 *     { type: 'text', heading, paras: [] }
 *     { type: 'chart', heading, svg: '<svg…>' }          markup with its own styles
 *     { type: 'table', heading, head: [], rows: [[]], bold: [row indexes] }
 *     { type: 'note', text }
 * T.openOutput(doc) shows it on output.html (output-view.js), which prints it (the print dialog also saves a PDF)
 * or makes a PowerPoint file (pptx.js, written here, no library).
 * Excel's panel can't be relied on to print or download, so inside Excel the page opens in an Office dialog
 * and gets the document by messageChild. From there "Open in my browser" hands it to the computer's own browser
 * in the address's # part, which browsers never send to the site. In a plain browser it opens in a new tab. */
window.T = window.T || {};

(function (T) {
  'use strict';
  const { h } = T;

  // the panel's chart styles, fixed to the light colours: the SVG is shown and printed on its own
  const CHART_CSS = '.grid line{stroke:#dedbd3;stroke-width:1}.grid line.zero{stroke:#c9c5bb}' +
    'text{fill:#6b6963;font-size:11px;font-family:"Segoe UI",Calibri,Arial,sans-serif}.axis-y{text-anchor:end}.axis-x{text-anchor:middle}.legend-text{fill:#24231f}';

  /** A chart <svg> as standalone markup (size, styles, no tooltips) */
  T.svgMarkup = function (svg) {
    const c = svg.cloneNode(true);
    c.querySelectorAll('title').forEach(t => t.remove());
    const vb = (c.getAttribute('viewBox') || '0 0 540 290').split(/[\s,]+/).map(Number);
    c.setAttribute('width', vb[2]); c.setAttribute('height', vb[3]);
    c.removeAttribute('class'); c.removeAttribute('preserveAspectRatio');
    c.querySelectorAll('[stroke^="var("]').forEach(e => e.setAttribute('stroke', '#ffffff'));   // pie slice edges
    const st = document.createElementNS('http://www.w3.org/2000/svg', 'style');
    st.textContent = CHART_CSS;
    c.insertBefore(st, c.firstChild);
    return new XMLSerializer().serializeToString(c);
  };

  const text = el => (el ? el.textContent.replace(/\s+/g, ' ').trim() : '');

  /** A drawn <table> as a table block */
  T.tableBlock = function (table, heading) {
    const head = [...(table.querySelector('thead tr') || { children: [] }).children].map(text);
    const trs = [...table.querySelectorAll('tbody tr')];
    return { type: 'table', heading: heading || '', head, labels: true, rows: trs.map(tr => [...tr.children].map(text)),
      bold: trs.map((tr, i) => (tr.classList.contains('total') ? i : -1)).filter(i => i >= 0) };
  };

  /** A report result as blocks, from the same drawing the panel shows (T.renderReport) */
  T.reportBlocks = function (res, view) {
    const el = T.renderReport(res, view);
    const blocks = [];
    for (const part of el.children) {
      const cl = part.classList;
      if (cl.contains('tiles-kpi')) {
        blocks.push({ type: 'tiles', heading: 'Key figures', items: [...part.querySelectorAll('.kpi-tile')].map(t => {
          const delta = t.querySelector('.kpi-delta');
          return { label: text(t.querySelector('.kpi-label')), value: text(t.querySelector('.kpi-value')), neg: !!t.querySelector('.kpi-value.neg'),
            note: text(t.querySelector('.kpi-note')), delta: text(delta), good: delta ? delta.classList.contains('up') : null };
        }) });
      } else if (cl.contains('summary-text')) {
        // the first sentence says what the report covers: it's printed under the title instead
        const paras = [...part.querySelectorAll('p')].map(text).filter((p, i) => !(i === 0 && p === T.reportText(res)[0]));
        if (paras.length) blocks.push({ type: 'text', heading: 'Summary', paras });
      } else if (cl.contains('chart-card')) {
        const svg = part.querySelector('svg');
        if (svg) blocks.push({ type: 'chart', heading: text(part.querySelector('h3')), svg: T.svgMarkup(svg) });
      } else if (cl.contains('table-card')) {
        part.querySelectorAll('table').forEach((t, i) => blocks.push(T.tableBlock(t, i ? '' : 'Figures')));
        part.querySelectorAll('p.hint').forEach(p => blocks.push({ type: 'note', text: text(p) }));
      } else if (part.matches('p')) blocks.push({ type: 'note', text: text(part) });
    }
    return blocks;
  };

  /** The document for one report */
  T.reportDoc = function (res, view, title) {
    return { title: title || 'Analysis', meta: [T.reportText(res)[0]], blocks: T.reportBlocks(res, view) };
  };

  /** A table block from rows: columns = [[heading, row => text], ...] */
  T.listBlock = function (rows, columns, heading) {
    return { type: 'table', heading: heading || '', head: columns.map(c => c[0]),
      rows: rows.map(r => columns.map(c => { const v = c[1](r); return v === null || v === undefined ? '' : String(v); })), bold: [] };
  };

  // ---------- handing the document to output.html ----------
  /** JSON -> deflate (where the browser can) -> base64url, prefixed z (deflated) or b (plain) */
  async function encode(doc) {
    let bytes = new TextEncoder().encode(JSON.stringify(doc)), tag = 'b';
    if (window.CompressionStream) {
      try {
        bytes = new Uint8Array(await new Response(new Blob([bytes]).stream().pipeThrough(new CompressionStream('deflate'))).arrayBuffer());
        tag = 'z';
      } catch (e) { /* send it as it is */ }
    }
    let s = '';
    for (let i = 0; i < bytes.length; i += 0x8000) s += String.fromCharCode.apply(null, bytes.subarray(i, i + 0x8000));
    return tag + btoa(s).replace(/\+/g, '-').replace(/\//g, '_').replace(/=+$/, '');
  }
  T.encodeOutput = encode;

  const pageUrl = () => new URL('output.html', location.href.split('#')[0].split('?')[0]).href;

  function printedStamp() {
    const d = new Date(), p = n => String(n).padStart(2, '0');
    return `${p(d.getDate())}/${p(d.getMonth() + 1)}/${d.getFullYear()} ${p(d.getHours())}:${p(d.getMinutes())}`;
  }

  function openInBrowser(packed) {
    const url = pageUrl() + '#' + packed;
    const ui = window.Office && Office.context && Office.context.ui;
    if (T.inExcel && ui && ui.openBrowserWindow) { ui.openBrowserWindow(url); return true; }
    return !!window.open(url, '_blank');
  }

  /** Inside Excel: an Office dialog, sent the document in parts (messageChild) once it says it's ready */
  function openDialog(packed) {
    const ui = Office.context.ui;
    const canSend = Office.context.requirements && Office.context.requirements.isSetSupported('DialogApi', '1.2');
    if (!canSend) {   // older Office: straight to the computer's browser
      if (!openInBrowser(packed)) T.toast('Couldn’t open the print page', 'bad');
      return;
    }
    ui.displayDialogAsync(pageUrl() + '?dialog&t=' + Date.now(), { height: 85, width: 70, displayInIframe: false }, r => {
      if (r.status !== Office.AsyncResultStatus.Succeeded) {
        const busy = r.error && r.error.code === 12007;
        T.toast(busy ? 'The print window is already open: close it first' : 'Couldn’t open the print window: ' + ((r.error && r.error.message) || 'unknown error'), 'bad');
        return;
      }
      const dlg = r.value;
      dlg.addEventHandler(Office.EventType.DialogMessageReceived, ev => {
        let msg; try { msg = JSON.parse(ev.message); } catch (e) { return; }
        if (msg.type === 'ready') {
          const size = 24000, n = Math.ceil(packed.length / size);
          for (let i = 0; i < n; i++) dlg.messageChild(JSON.stringify({ type: 'part', i, n, data: packed.slice(i * size, (i + 1) * size) }));
        } else if (msg.type === 'browser') {
          if (!openInBrowser(packed)) T.toast('Couldn’t open your browser', 'bad');
        } else if (msg.type === 'close') {
          dlg.close();
        }
      });
    });
  }

  /** Shows the document on the print page */
  T.openOutput = async function (doc) {
    if (!doc || !doc.blocks || !doc.blocks.length) { T.toast('There is nothing to print here yet', 'bad'); return; }
    doc = Object.assign({ printed: printedStamp(), version: (document.body.dataset.version || 'preview'), licensedTo: T.licence && T.licence.holder ? T.licence.holder : null }, doc);
    const packed = await encode(doc);
    if (T.inExcel && window.Office && Office.context && Office.context.ui && Office.context.ui.displayDialogAsync) openDialog(packed);
    else if (!openInBrowser(packed)) T.toast('Your browser blocked the new window: allow pop-ups for this site', 'bad');
  };

  /** The button screens show: getDoc() builds the document when it's clicked */
  T.outputButton = function (getDoc, opts = {}) {
    const run = async () => {
      try { await T.openOutput(await getDoc()); }
      catch (e) { console.error(e); T.toast('Couldn’t prepare it: ' + (e.message || e), 'bad'); }
    };
    return opts.icon
      ? h('button.small.out-btn', { type: 'button', onclick: run, title: opts.title || 'Print, save as PDF or make a PowerPoint', 'aria-label': opts.title || 'Print, save as PDF or make a PowerPoint' }, '🖨')
      : h('button.small.out-btn', { type: 'button', onclick: run, title: opts.title || 'Print, save as PDF or make a PowerPoint' }, opts.label || '🖨 Print / PowerPoint');
  };
})(window.T);

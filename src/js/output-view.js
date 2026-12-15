/* Antic: the print page (output.html). Gets a print document (see output.js) and shows it as A4 pages, then
 *   Print or save as PDF  -> window.print() (the print dialog's "Save as PDF" makes the PDF)
 *   PowerPoint (.pptx)    -> pptx.js, charts drawn to PNG through a canvas, downloaded as a file
 * The document arrives in one of two ways:
 *   - in the address after # (packed by T.encodeOutput): a browser tab, or the computer's own browser.
 *     The part after # is never sent to the web site.
 *   - as an Office dialog (?dialog): the panel sends it in parts by messageChild once this page says it's ready.
 * In the dialog, "Open in my browser" asks the panel to open this page in the computer's browser, for when the
 * dialog can't print or download (expected on some Macs). */
(function () {
  'use strict';
  const $ = id => document.getElementById(id);
  const isDialog = /[?&]dialog\b/.test(location.search);
  let doc = null;

  function h(tag, attrs, ...children) {
    const el = document.createElement(tag);
    if (attrs && (typeof attrs !== 'object' || attrs instanceof Node || Array.isArray(attrs))) { children.unshift(attrs); attrs = null; }
    for (const [k, v] of Object.entries(attrs || {})) if (v !== null && v !== undefined && v !== false) (k === 'class' ? (el.className = v) : el.setAttribute(k, v));
    for (const c of children.flat(Infinity)) if (c !== null && c !== undefined && c !== false && c !== '') el.append(c instanceof Node ? c : document.createTextNode(String(c)));
    return el;
  }
  function say(text, bad) { $('msg').textContent = text || ''; $('msg').className = 'msg' + (bad ? ' bad' : ''); }

  // ---------- unpacking ----------
  async function unpack(packed) {
    const tag = packed[0];
    const bin = atob(packed.slice(1).replace(/-/g, '+').replace(/_/g, '/'));
    let bytes = new Uint8Array(bin.length);
    for (let i = 0; i < bin.length; i++) bytes[i] = bin.charCodeAt(i);
    if (tag === 'z') bytes = new Uint8Array(await new Response(new Blob([bytes]).stream().pipeThrough(new DecompressionStream('deflate'))).arrayBuffer());
    return JSON.parse(new TextDecoder().decode(bytes));
  }

  // ---------- drawing ----------
  const isNumeric = s => /^[-–—+]?\s*[£$€¥₹]?[A-Z]{0,3}\$?\s*[\d.,]+\s*(%|k|m|pts)?(\s*\(.*\))?$/.test(s) || s === '—' || s === '–';
  const isNeg = s => /^[-–]\s*[£$€¥₹A-Z]?\$?\s*\d/.test(s);

  /** Splits a wide table into pieces that keep the label column */
  function pieces(b, max) {
    return window.AnticPptx.splitColumns(b.head, b.rows, max);
  }

  function drawTable(b, landscape) {
    const max = landscape ? 15 : 10;
    const out = [];
    const parts = pieces(b, max);
    parts.forEach((p, pi) => {
      const numeric = p.head.map((_, j) => j > 0 && p.rows.some(r => r[j]) && p.rows.every(r => !r[j] || isNumeric(r[j])));
      const firstIsLabel = !!b.labels;   // report tables: the first column names the row
      out.push(h('table', { class: p.head.length > (landscape ? 11 : 8) ? 'small' : null },
        h('thead', h('tr', p.head.map((c, j) => h('th', { class: numeric[j] ? 'num' : null }, c)))),
        h('tbody', p.rows.map((r, i) => h('tr', { class: b.bold && b.bold.includes(i) ? 'total' : null },
          r.map((c, j) => (j === 0 && firstIsLabel ? h('th', {}, c) : h('td', { class: [numeric[j] ? 'num' : '', numeric[j] && isNeg(c) ? 'neg' : ''].join(' ').trim() || null }, c))))))));
      if (parts.length > 1 && pi < parts.length - 1) out.push(h('p', { class: 'note' }, 'Continued…'));
    });
    return out;
  }

  function render() {
    const landscape = $('landscape').checked;
    document.body.classList.toggle('landscape', landscape);
    let page = $('pagesize');
    if (!page) { page = h('style', { id: 'pagesize' }); document.head.append(page); }
    page.textContent = `@page { size: A4 ${landscape ? 'landscape' : 'portrait'}; margin: 12mm 12mm 14mm; }`;
    document.title = (doc.title || 'Antic') + ' - Antic';
    const main = $('page');
    main.replaceChildren(
      h('header', { class: 'doc-head' },
        h('div', { class: 'brand' }, h('span', {}, 'Antic'), h('span', {}, 'Printed ' + (doc.printed || ''))),
        h('h1', {}, doc.title || 'Antic'),
        doc.subtitle ? h('p', { class: 'sub' }, doc.subtitle) : null,
        (doc.meta || []).map(m => h('p', { class: 'meta' }, m))));
    for (const b of doc.blocks || []) {
      if (b.type === 'section') main.append(h('h2', { class: 'section' }, b.text), b.note ? h('p', { class: 'meta' }, b.note) : null);
      else if (b.type === 'tiles') main.append(h('div', { class: 'block' }, b.heading ? h('h3', {}, b.heading) : null,
        h('div', { class: 'tiles' }, b.items.map(t => h('div', { class: 'tile' },
          h('span', { class: 'l' }, t.label), h('span', { class: 'v' + (t.neg ? ' neg' : '') }, t.value),
          t.note ? h('span', { class: 'n' }, t.note) : null, t.delta ? h('span', { class: 'd' + (t.good === false ? ' down' : '') }, t.delta) : null)))));
      else if (b.type === 'text') main.append(h('div', { class: 'block text' }, b.heading ? h('h3', {}, b.heading) : null, b.paras.map(p => h('p', {}, p))));
      else if (b.type === 'chart') main.append(h('div', { class: 'block chart' }, b.heading ? h('h3', {}, b.heading) : null,
        h('img', { src: 'data:image/svg+xml;charset=utf-8,' + encodeURIComponent(b.svg), alt: b.heading || 'Chart' })));
      else if (b.type === 'table') main.append(h('div', {}, b.heading ? h('h3', {}, b.heading) : null, drawTable(b, landscape)));
      else if (b.type === 'note') main.append(h('p', { class: 'note' }, b.text));
    }
    main.append(h('div', { class: 'foot' }, h('span', {}, 'Antic' + (doc.version ? ' · version ' + doc.version : '') + (doc.licensedTo ? ' · licensed to ' + doc.licensedTo : '')), h('span', {}, doc.printed || '')));
  }

  function show(d) {
    doc = d;
    // wide tables (months across) read better on landscape paper
    $('landscape').checked = (doc.blocks || []).some(b => b.type === 'table' && b.head.length > 9);
    render();
    $('print').disabled = false; $('pptx').disabled = false;
    say('');
  }

  // ---------- PowerPoint ----------
  /** A chart's SVG as a PNG (twice its size, on white) */
  function svgToPng(markup) {
    return new Promise((resolve, reject) => {
      const img = new Image();
      img.onload = () => {
        const m = markup.match(/viewBox="[\d.\s-]+?\s([\d.]+)\s([\d.]+)"/);
        const w = m ? +m[1] : img.naturalWidth || 540, ht = m ? +m[2] : img.naturalHeight || 290, k = 2.5;
        const canvas = document.createElement('canvas');
        canvas.width = Math.round(w * k); canvas.height = Math.round(ht * k);
        const ctx = canvas.getContext('2d');
        ctx.fillStyle = '#ffffff'; ctx.fillRect(0, 0, canvas.width, canvas.height);
        ctx.drawImage(img, 0, 0, canvas.width, canvas.height);
        canvas.toBlob(blob => {
          if (!blob) { reject(new Error('the chart couldn’t be drawn')); return; }
          blob.arrayBuffer().then(buf => resolve({ png: new Uint8Array(buf), w, h: ht }), reject);
        }, 'image/png');
      };
      img.onerror = () => reject(new Error('the chart couldn’t be read'));
      img.src = 'data:image/svg+xml;charset=utf-8,' + encodeURIComponent(markup);
    });
  }
  const fileName = ext => `${String(doc.title || 'Antic').replace(/[\\/:*?"<>|]+/g, ' ').replace(/\s+/g, ' ').trim().slice(0, 80)} ${new Date().toISOString().slice(0, 10)}.${ext}`;
  function download(blob, name) {
    const a = h('a', { href: URL.createObjectURL(blob), download: name });
    document.body.append(a); a.click();
    setTimeout(() => { URL.revokeObjectURL(a.href); a.remove(); }, 10000);
  }
  async function makePptx() {
    const btn = $('pptx'); btn.disabled = true; say('Making the PowerPoint…');
    try {
      const charts = new Map();
      for (const b of doc.blocks || []) if (b.type === 'chart') { try { charts.set(b, await svgToPng(b.svg)); } catch (e) { console.warn(e); } }
      const bytes = window.AnticPptx.build(doc, charts);
      download(new Blob([bytes], { type: 'application/vnd.openxmlformats-officedocument.presentationml.presentation' }), fileName('pptx'));
      say(`PowerPoint file made: ${fileName('pptx')}. ` + (isDialog ? 'If no download appears, click "Open in my browser" and try there.' : 'Look in your Downloads.'));
    } catch (e) { console.error(e); say('Couldn’t make the PowerPoint: ' + (e.message || e), true); }
    btn.disabled = false;
  }

  // ---------- start ----------
  $('print').addEventListener('click', () => { window.focus(); window.print(); });
  $('pptx').addEventListener('click', makePptx);
  $('landscape').addEventListener('change', () => { if (doc) render(); });

  async function fromHash() {
    try { show(await unpack(location.hash.slice(1))); }
    catch (e) { console.error(e); $('page').replaceChildren(h('p', { class: 'loading' }, 'This page couldn’t read the report (' + (e.message || e) + '). Open it again from Antic.')); }
  }

  if (location.hash.length > 1) fromHash();
  else if (isDialog && window.Office) {
    $('browser').hidden = false; $('close').hidden = false;
    $('hint').textContent = 'If Print or PowerPoint does nothing here, click "Open in my browser": the same page opens in your web browser, where both work.';
    const send = m => Office.context.ui.messageParent(JSON.stringify(m));
    $('browser').addEventListener('click', () => { send({ type: 'browser' }); say('Opening your browser…'); });
    $('close').addEventListener('click', () => send({ type: 'close' }));
    const parts = [];
    Office.onReady(() => {
      Office.context.ui.addHandlerAsync(Office.EventType.DialogParentMessageReceived, ev => {
        let m; try { m = JSON.parse(ev.message); } catch (e) { return; }
        if (m.type !== 'part') return;
        parts[m.i] = m.data;
        if (parts.filter(x => x !== undefined).length === m.n) {
          unpack(parts.join('')).then(show).catch(e => say('Couldn’t read the report: ' + (e.message || e), true));
        }
      }, r => {
        if (r.status === Office.AsyncResultStatus.Succeeded) send({ type: 'ready' });
        else $('page').replaceChildren(h('p', { class: 'loading' }, 'This version of Office can’t send the report to this window. Click "Open in my browser".'));
      });
    });
  } else {
    $('page').replaceChildren(h('p', { class: 'loading' }, 'Nothing to show: open this page from Antic (the 🖨 button on a report or list).'));
  }
})();

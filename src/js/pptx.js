/* Antic: writes a PowerPoint file (.pptx) from a print document (see output.js), with no library.
 * A .pptx is a zip of XML parts; this writes the zip (stored, not compressed) and the parts PowerPoint needs:
 * one master, one blank layout, a theme, and a 16:9 slide per piece of the document:
 *   title slide · key figures (8 a slide) · summary text · each chart (a picture) · tables (12 rows a slide).
 * AnticPptx.build(doc, charts) -> Uint8Array.   charts: Map(block -> { png: Uint8Array, w, h }) */
(function (root) {
  'use strict';
  const EMU = 914400;                       // per inch
  const SW = 13.333, SH = 7.5;              // slide, inches (16:9)
  const FONT = 'Calibri';
  const C = { text: '24231F', muted: '6B6963', accent: '1F5F8B', border: 'DEDBD3', soft: 'F6F5F2', bad: 'B3261E', good: '2E7D32', headFill: '1F5F8B' };
  const NS = 'xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships" xmlns:p="http://schemas.openxmlformats.org/presentationml/2006/main"';
  const XML = '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n';
  const REL = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships/';
  const CT = 'application/vnd.openxmlformats-officedocument.';

  const esc = s => String(s === null || s === undefined ? '' : s)
    .replace(/[\u0000-\u0008\u000B\u000C\u000E-\u001F￾￿]/g, '')
    .replace(/&/g, '&amp;').replace(/</g, '&lt;').replace(/>/g, '&gt;').replace(/"/g, '&quot;');
  const emu = inches => Math.round(inches * EMU);

  // ---------- zip ----------
  const CRC = (() => { const t = new Uint32Array(256); for (let n = 0; n < 256; n++) { let c = n; for (let k = 0; k < 8; k++) c = c & 1 ? 0xEDB88320 ^ (c >>> 1) : c >>> 1; t[n] = c >>> 0; } return t; })();
  function crc32(b) { let c = 0xFFFFFFFF; for (let i = 0; i < b.length; i++) c = CRC[(c ^ b[i]) & 0xFF] ^ (c >>> 8); return (c ^ 0xFFFFFFFF) >>> 0; }

  /** files: [{ name, data: string | Uint8Array }] -> Uint8Array (a zip with every file stored) */
  function zip(files) {
    const enc = new TextEncoder(), parts = [], central = [];
    const d = new Date();
    const time = (d.getHours() << 11) | (d.getMinutes() << 5) | (d.getSeconds() >> 1);
    const date = ((d.getFullYear() - 1980) << 9) | ((d.getMonth() + 1) << 5) | d.getDate();
    let offset = 0;
    for (const f of files) {
      const name = enc.encode(f.name), data = typeof f.data === 'string' ? enc.encode(f.data) : f.data, crc = crc32(data);
      const lh = new DataView(new ArrayBuffer(30));
      lh.setUint32(0, 0x04034b50, true); lh.setUint16(4, 20, true); lh.setUint16(6, 0x0800, true); lh.setUint16(8, 0, true);
      lh.setUint16(10, time, true); lh.setUint16(12, date, true); lh.setUint32(14, crc, true);
      lh.setUint32(18, data.length, true); lh.setUint32(22, data.length, true); lh.setUint16(26, name.length, true); lh.setUint16(28, 0, true);
      parts.push(new Uint8Array(lh.buffer), name, data);
      const ch = new DataView(new ArrayBuffer(46));
      ch.setUint32(0, 0x02014b50, true); ch.setUint16(4, 20, true); ch.setUint16(6, 20, true); ch.setUint16(8, 0x0800, true); ch.setUint16(10, 0, true);
      ch.setUint16(12, time, true); ch.setUint16(14, date, true); ch.setUint32(16, crc, true);
      ch.setUint32(20, data.length, true); ch.setUint32(24, data.length, true); ch.setUint16(28, name.length, true);
      ch.setUint32(42, offset, true);
      central.push(new Uint8Array(ch.buffer), name);
      offset += 30 + name.length + data.length;
    }
    const cdSize = central.reduce((s, p) => s + p.length, 0);
    const end = new DataView(new ArrayBuffer(22));
    end.setUint32(0, 0x06054b50, true); end.setUint16(8, files.length, true); end.setUint16(10, files.length, true);
    end.setUint32(12, cdSize, true); end.setUint32(16, offset, true);
    const all = [...parts, ...central, new Uint8Array(end.buffer)];
    const out = new Uint8Array(all.reduce((s, p) => s + p.length, 0));
    let at = 0; for (const p of all) { out.set(p, at); at += p.length; }
    return out;
  }

  // ---------- shapes ----------
  function run(t, o = {}) {
    return `<a:r><a:rPr lang="en-GB" sz="${Math.round((o.size || 14) * 100)}"${o.bold ? ' b="1"' : ''}${o.italic ? ' i="1"' : ''} dirty="0">` +
      `<a:solidFill><a:srgbClr val="${o.color || C.text}"/></a:solidFill><a:latin typeface="${FONT}"/><a:cs typeface="${FONT}"/></a:rPr><a:t>${esc(t)}</a:t></a:r>`;
  }
  function para(t, o = {}) {
    const ppr = `<a:pPr algn="${o.align || 'l'}">${o.space ? `<a:spcBef><a:spcPts val="${o.space * 100}"/></a:spcBef>` : ''}<a:buNone/></a:pPr>`;
    return `<a:p>${ppr}${t === '' ? '' : run(t, o)}<a:endParaRPr lang="en-GB" sz="${Math.round((o.size || 14) * 100)}" dirty="0"/></a:p>`;
  }
  /** a text box (or a filled rectangle with text): paras = [{ text, size, bold, color, align, space }] */
  function textBox(id, x, y, w, hgt, paras, o = {}) {
    const fill = o.fill ? `<a:solidFill><a:srgbClr val="${o.fill}"/></a:solidFill>` : '<a:noFill/>';
    const line = o.line ? `<a:ln w="9525"><a:solidFill><a:srgbClr val="${o.line}"/></a:solidFill></a:ln>` : '<a:ln><a:noFill/></a:ln>';
    return `<p:sp><p:nvSpPr><p:cNvPr id="${id}" name="${o.name || 'Text ' + id}"/><p:cNvSpPr${o.fill ? '' : ' txBox="1"'}/><p:nvPr/></p:nvSpPr>` +
      `<p:spPr><a:xfrm><a:off x="${emu(x)}" y="${emu(y)}"/><a:ext cx="${emu(w)}" cy="${emu(hgt)}"/></a:xfrm><a:prstGeom prst="${o.round ? 'roundRect' : 'rect'}"><a:avLst/></a:prstGeom>${fill}${line}</p:spPr>` +
      `<p:txBody><a:bodyPr wrap="square" lIns="${emu(o.pad || 0.08)}" tIns="${emu(o.pad || 0.05)}" rIns="${emu(o.pad || 0.08)}" bIns="${emu(o.pad || 0.05)}" anchor="${o.anchor || 't'}"><a:noAutofit/></a:bodyPr><a:lstStyle/>` +
      paras.map(p => para(p.text, p)).join('') + '</p:txBody></p:sp>';
  }
  function picture(id, rid, x, y, w, hgt, descr) {
    return `<p:pic><p:nvPicPr><p:cNvPr id="${id}" name="Chart ${id}" descr="${esc(descr)}"/><p:cNvPicPr><a:picLocks noChangeAspect="1"/></p:cNvPicPr><p:nvPr/></p:nvPicPr>` +
      `<p:blipFill><a:blip r:embed="${rid}"/><a:stretch><a:fillRect/></a:stretch></p:blipFill>` +
      `<p:spPr><a:xfrm><a:off x="${emu(x)}" y="${emu(y)}"/><a:ext cx="${emu(w)}" cy="${emu(hgt)}"/></a:xfrm><a:prstGeom prst="rect"><a:avLst/></a:prstGeom></p:spPr></p:pic>`;
  }
  const isNumeric = s => /^[-–—+]?\s*[£$€¥₹]?[A-Z]{0,3}\$?\s*[\d.,]+\s*(%|k|m|pts)?(\s*\(.*\))?$/.test(s) || s === '—' || s === '–';
  function table(id, x, y, w, head, rows, bold, colW, rowH) {
    const cell = (t, o) => {
      const p = `<a:p><a:pPr algn="${o.align}"/>${t === '' ? '' : run(t, { size: o.size, bold: o.bold, color: o.color })}<a:endParaRPr lang="en-GB" sz="${o.size * 100}" dirty="0"/></a:p>`;
      const none = n => `<a:${n} w="0"><a:noFill/></a:${n}>`;
      const ln = none('lnL') + none('lnR') + none('lnT') + `<a:lnB w="6350" cap="flat" cmpd="sng" algn="ctr"><a:solidFill><a:srgbClr val="${C.border}"/></a:solidFill><a:prstDash val="solid"/></a:lnB>`;
      const fill = o.fill ? `<a:solidFill><a:srgbClr val="${o.fill}"/></a:solidFill>` : '<a:noFill/>';
      return `<a:tc><a:txBody><a:bodyPr/><a:lstStyle/>${p}</a:txBody><a:tcPr marL="${emu(0.06)}" marR="${emu(0.06)}" marT="${emu(0.03)}" marB="${emu(0.03)}" anchor="ctr">${ln}${fill}</a:tcPr></a:tc>`;
    };
    const size = head.length > 7 ? 10 : 12;
    const numericCol = head.map((_, j) => j > 0 && rows.some(r => r[j]) && rows.every(r => !r[j] || isNumeric(r[j])));
    const tr = (cells, o) => `<a:tr h="${emu(rowH)}">` + cells.map((t, j) => cell(t, {
      size, align: numericCol[j] ? 'r' : 'l', bold: o.bold,
      color: o.head ? 'FFFFFF' : (/^[-–]\s*[£$€¥₹A-Z\d]/.test(t) && numericCol[j] ? C.bad : C.text),
      fill: o.head ? C.headFill : (o.bold ? C.soft : null)
    })).join('') + '</a:tr>';
    const grid = colW.map(cw => `<a:gridCol w="${emu(cw)}"/>`).join('');
    return `<p:graphicFrame><p:nvGraphicFramePr><p:cNvPr id="${id}" name="Table ${id}"/><p:cNvGraphicFramePr><a:graphicFrameLocks noGrp="1"/></p:cNvGraphicFramePr><p:nvPr/></p:nvGraphicFramePr>` +
      `<p:xfrm><a:off x="${emu(x)}" y="${emu(y)}"/><a:ext cx="${emu(w)}" cy="${emu(rowH * (rows.length + 1))}"/></p:xfrm>` +
      `<a:graphic><a:graphicData uri="http://schemas.openxmlformats.org/drawingml/2006/table"><a:tbl><a:tblPr firstRow="1"/><a:tblGrid>${grid}</a:tblGrid>` +
      tr(head, { head: true, bold: true }) + rows.map((r, i) => tr(r, { bold: bold.includes(i) })).join('') +
      '</a:tbl></a:graphicData></a:graphic></p:graphicFrame>';
  }

  // ---------- slides ----------
  /** Splits a wide table into pieces that keep the first (label) column: [{ head, rows }] */
  function splitColumns(head, rows, max) {
    if (head.length <= max) return [{ head, rows }];
    // as even as possible: 25 columns in fours of up to 8 -> 7, 6, 6, 6
    const out = [], count = Math.ceil((head.length - 1) / (max - 1)), per = Math.ceil((head.length - 1) / count);
    for (let s = 1; s < head.length; s += per) {
      const cols = [0, ...Array.from({ length: Math.min(per, head.length - s) }, (_, k) => s + k)];
      out.push({ head: cols.map(j => head[j]), rows: rows.map(r => cols.map(j => r[j] === undefined ? '' : r[j])) });
    }
    return out;
  }

  function build(doc, charts) {
    charts = charts || new Map();
    const slides = [];       // { shapes: [xml], images: [png] }
    const footer = `Antic${doc.licensedTo ? ' (licensed to ' + doc.licensedTo + ')' : ''} · ${doc.title || ''} · ${doc.printed || ''}`;
    function slide(title, section) {
      const s = { shapes: [], images: [], id: 2 };
      s.add = xml => { s.shapes.push(xml); };
      s.next = () => s.id++;
      const full = section ? `${section}: ${title}` : title;
      s.add(textBox(s.next(), 0.5, 0.3, SW - 1, 0.8, [{ text: full, size: 26, bold: true, color: C.accent }], { anchor: 'b', name: 'Title' }));
      s.add(textBox(s.next(), 0.5, SH - 0.45, SW - 1, 0.3, [{ text: footer, size: 9, color: C.muted }], { name: 'Footer' }));
      slides.push(s);
      return s;
    }
    // title slide
    {
      const s = { shapes: [], images: [], id: 2 };
      s.add = xml => { s.shapes.push(xml); }; s.next = () => s.id++;
      s.add(textBox(s.next(), 0, 0, SW, 0.18, [{ text: '' }], { fill: C.accent, name: 'Band' }));
      s.add(textBox(s.next(), 0.8, 2.2, SW - 1.6, 1.3, [{ text: doc.title || 'Antic', size: 40, bold: true, color: C.accent }], { anchor: 'b', name: 'Title' }));
      const lines = [doc.subtitle, ...(doc.meta || [])].filter(Boolean).map((t, i) => ({ text: t, size: i === 0 && doc.subtitle ? 20 : 16, color: i === 0 && doc.subtitle ? C.text : C.muted, space: 6 }));
      if (lines.length) s.add(textBox(s.next(), 0.8, 3.6, SW - 1.6, 2.2, lines, { name: 'Subtitle' }));
      s.add(textBox(s.next(), 0.8, SH - 0.9, SW - 1.6, 0.4, [{ text: `Antic · ${doc.printed || ''}`, size: 12, color: C.muted }], { name: 'Date' }));
      slides.push(s);
    }
    let section = '';
    const top = 1.3, bottom = SH - 0.6, left = 0.5, width = SW - 1;
    for (const b of doc.blocks || []) {
      if (b.type === 'section') {
        section = b.text;
        // a divider slide: the report's name and what it covers
        const s = { shapes: [], images: [], id: 2 };
        s.add = xml => { s.shapes.push(xml); }; s.next = () => s.id++;
        s.add(textBox(s.next(), 0.8, 2.4, SW - 1.6, 1.1, [{ text: b.text, size: 34, bold: true, color: C.accent }], { anchor: 'b', name: 'Title' }));
        if (b.note) s.add(textBox(s.next(), 0.8, 3.6, SW - 1.6, 1.5, [{ text: b.note, size: 16, color: C.muted }], { name: 'Subtitle' }));
        s.add(textBox(s.next(), 0.5, SH - 0.45, SW - 1, 0.3, [{ text: footer, size: 9, color: C.muted }], { name: 'Footer' }));
        slides.push(s);
        continue;
      }
      if (b.type === 'tiles') {
        const per = 8, cols = 4, gap = 0.25, tw = (width - gap * (cols - 1)) / cols, th = 1.75;
        for (let s0 = 0; s0 < b.items.length; s0 += per) {
          const s = slide(b.heading || 'Key figures', section);
          b.items.slice(s0, s0 + per).forEach((t, k) => {
            const x = left + (k % cols) * (tw + gap), y = top + 0.2 + Math.floor(k / cols) * (th + gap);
            const paras = [{ text: t.label.toUpperCase(), size: 11, color: C.muted },
              { text: t.value, size: 28, bold: true, color: t.neg ? C.bad : C.text, space: 4 }];
            if (t.note) paras.push({ text: t.note, size: 11, color: C.muted, space: 4 });
            if (t.delta) paras.push({ text: t.delta, size: 11, color: t.good === false ? C.bad : C.good, space: 2 });
            s.add(textBox(s.next(), x, y, tw, th, paras, { fill: 'FFFFFF', line: C.border, round: true, pad: 0.15, name: 'Figure' }));
          });
        }
      } else if (b.type === 'text') {
        const s = slide(b.heading || 'Summary', section);
        const size = b.paras.join(' ').length > 900 ? 14 : 18;
        s.add(textBox(s.next(), left, top + 0.1, width, bottom - top - 0.1, b.paras.map((t, i) => ({ text: t, size, space: i ? 10 : 0 })), { name: 'Text' }));
      } else if (b.type === 'note') {
        const last = slides[slides.length - 1];
        if (last && last.noteY === undefined && slides.length > 1) {
          last.add(textBox(last.next(), left, bottom - 0.45, width, 0.4, [{ text: b.text, size: 11, italic: true, color: C.muted }], { name: 'Note' }));
          last.noteY = true;
        }
      } else if (b.type === 'chart') {
        const s = slide(b.heading || 'Chart', section);
        const img = charts.get(b);
        if (!img) { s.add(textBox(s.next(), left, top, width, 1, [{ text: '(chart not available)', size: 14, color: C.muted }])); continue; }
        const boxW = width, boxH = bottom - top - 0.1, ratio = img.w / img.h;
        let w = boxW, hgt = w / ratio; if (hgt > boxH) { hgt = boxH; w = hgt * ratio; }
        s.images.push(img.png);
        s.add(picture(s.next(), 'rId' + (1 + s.images.length), left + (boxW - w) / 2, top + 0.1, w, hgt, b.heading || 'Chart'));
      } else if (b.type === 'table') {
        const pieces = splitColumns(b.head, b.rows, 9);
        const perSlide = 12;
        pieces.forEach((pc, pi) => {
          for (let r0 = 0; r0 < Math.max(1, pc.rows.length); r0 += perSlide) {
            const rows = pc.rows.slice(r0, r0 + perSlide);
            const bold = (b.bold || []).filter(i => i >= r0 && i < r0 + perSlide).map(i => i - r0);
            const more = [pieces.length > 1 ? `columns ${pi + 1} of ${pieces.length}` : '', pc.rows.length > perSlide ? `rows ${r0 + 1}–${r0 + rows.length} of ${pc.rows.length}` : ''].filter(Boolean).join(', ');
            const title = (b.heading || pc.head[0] || 'Figures') + (more ? ` (${more})` : '');
            const s = slide(title, section);
            // column widths from the longest text in each column
            const lens = pc.head.map((hd, j) => Math.max(String(hd).length, ...rows.map(r => String(r[j] || '').length), 4));
            const total = lens.reduce((a, x) => a + Math.min(x, 40), 0);
            const colW = lens.map(x => Math.min(x, 40) / total * width);
            s.add(table(s.next(), left, top + 0.15, width, pc.head, rows, bold, colW, 0.38));
          }
        });
      }
    }

    // ---------- package ----------
    const files = [];
    const add = (name, data) => files.push({ name, data });
    const slideCt = slides.map((s, i) => `<Override PartName="/ppt/slides/slide${i + 1}.xml" ContentType="${CT}presentationml.slide+xml"/>`).join('');
    add('[Content_Types].xml', XML + '<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">' +
      '<Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/><Default Extension="xml" ContentType="application/xml"/><Default Extension="png" ContentType="image/png"/>' +
      `<Override PartName="/ppt/presentation.xml" ContentType="${CT}presentationml.presentation.main+xml"/>` +
      `<Override PartName="/ppt/slideMasters/slideMaster1.xml" ContentType="${CT}presentationml.slideMaster+xml"/>` +
      `<Override PartName="/ppt/slideLayouts/slideLayout1.xml" ContentType="${CT}presentationml.slideLayout+xml"/>` +
      `<Override PartName="/ppt/theme/theme1.xml" ContentType="${CT}theme+xml"/>` +
      `<Override PartName="/ppt/presProps.xml" ContentType="${CT}presentationml.presProps+xml"/>` +
      `<Override PartName="/ppt/viewProps.xml" ContentType="${CT}presentationml.viewProps+xml"/>` +
      `<Override PartName="/ppt/tableStyles.xml" ContentType="${CT}presentationml.tableStyles+xml"/>` +
      '<Override PartName="/docProps/core.xml" ContentType="application/vnd.openxmlformats-package.core-properties+xml"/>' +
      `<Override PartName="/docProps/app.xml" ContentType="${CT}extended-properties+xml"/>` + slideCt + '</Types>');
    add('_rels/.rels', XML + '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">' +
      `<Relationship Id="rId1" Type="${REL}officeDocument" Target="ppt/presentation.xml"/>` +
      '<Relationship Id="rId2" Type="http://schemas.openxmlformats.org/package/2006/relationships/metadata/core-properties" Target="docProps/core.xml"/>' +
      `<Relationship Id="rId3" Type="${REL}extended-properties" Target="docProps/app.xml"/></Relationships>`);
    const now = new Date().toISOString().replace(/\.\d+Z$/, 'Z');
    add('docProps/core.xml', XML + '<cp:coreProperties xmlns:cp="http://schemas.openxmlformats.org/package/2006/metadata/core-properties" xmlns:dc="http://purl.org/dc/elements/1.1/" xmlns:dcterms="http://purl.org/dc/terms/" xmlns:dcmitype="http://purl.org/dc/dcmitype/" xmlns:xsi="http://www.w3.org/2001/XMLSchema-instance">' +
      `<dc:title>${esc(doc.title || 'Antic')}</dc:title><dc:creator>Antic</dc:creator><cp:lastModifiedBy>Antic</cp:lastModifiedBy>` +
      `<dcterms:created xsi:type="dcterms:W3CDTF">${now}</dcterms:created><dcterms:modified xsi:type="dcterms:W3CDTF">${now}</dcterms:modified></cp:coreProperties>`);
    add('docProps/app.xml', XML + '<Properties xmlns="http://schemas.openxmlformats.org/officeDocument/2006/extended-properties" xmlns:vt="http://schemas.openxmlformats.org/officeDocument/2006/docPropsVTypes">' +
      `<Application>Antic</Application><PresentationFormat>Widescreen</PresentationFormat><Slides>${slides.length}</Slides></Properties>`);
    add('ppt/presentation.xml', XML + `<p:presentation ${NS} saveSubsetFonts="1">` +
      '<p:sldMasterIdLst><p:sldMasterId id="2147483648" r:id="rId1"/></p:sldMasterIdLst>' +
      '<p:sldIdLst>' + slides.map((s, i) => `<p:sldId id="${256 + i}" r:id="rId${10 + i}"/>`).join('') + '</p:sldIdLst>' +
      `<p:sldSz cx="${emu(SW)}" cy="${emu(SH)}"/><p:notesSz cx="6858000" cy="9144000"/>` +
      '<p:defaultTextStyle><a:defPPr><a:defRPr lang="en-GB"/></a:defPPr></p:defaultTextStyle></p:presentation>');
    add('ppt/_rels/presentation.xml.rels', XML + '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">' +
      `<Relationship Id="rId1" Type="${REL}slideMaster" Target="slideMasters/slideMaster1.xml"/>` +
      `<Relationship Id="rId2" Type="${REL}theme" Target="theme/theme1.xml"/>` +
      `<Relationship Id="rId3" Type="${REL}presProps" Target="presProps.xml"/>` +
      `<Relationship Id="rId4" Type="${REL}viewProps" Target="viewProps.xml"/>` +
      `<Relationship Id="rId5" Type="${REL}tableStyles" Target="tableStyles.xml"/>` +
      slides.map((s, i) => `<Relationship Id="rId${10 + i}" Type="${REL}slide" Target="slides/slide${i + 1}.xml"/>`).join('') + '</Relationships>');
    add('ppt/presProps.xml', XML + `<p:presentationPr ${NS}/>`);
    add('ppt/viewProps.xml', XML + `<p:viewPr ${NS}><p:normalViewPr><p:restoredLeft sz="15620"/><p:restoredTop sz="94660"/></p:normalViewPr><p:gridSpacing cx="72008" cy="72008"/></p:viewPr>`);
    add('ppt/tableStyles.xml', XML + '<a:tblStyleLst xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" def="{5C22544A-7EE6-4342-B048-85BDC9FD1C3A}"/>');
    const emptyTree = '<p:nvGrpSpPr><p:cNvPr id="1" name=""/><p:cNvGrpSpPr/><p:nvPr/></p:nvGrpSpPr><p:grpSpPr><a:xfrm><a:off x="0" y="0"/><a:ext cx="0" cy="0"/><a:chOff x="0" y="0"/><a:chExt cx="0" cy="0"/></a:xfrm></p:grpSpPr>';
    const lvl = sz => `<a:lvl1pPr><a:defRPr sz="${sz}"><a:solidFill><a:schemeClr val="tx1"/></a:solidFill><a:latin typeface="+mn-lt"/></a:defRPr></a:lvl1pPr>`;
    add('ppt/slideMasters/slideMaster1.xml', XML + `<p:sldMaster ${NS}><p:cSld><p:bg><p:bgPr><a:solidFill><a:srgbClr val="FFFFFF"/></a:solidFill><a:effectLst/></p:bgPr></p:bg><p:spTree>${emptyTree}</p:spTree></p:cSld>` +
      '<p:clrMap bg1="lt1" tx1="dk1" bg2="lt2" tx2="dk2" accent1="accent1" accent2="accent2" accent3="accent3" accent4="accent4" accent5="accent5" accent6="accent6" hlink="hlink" folHlink="folHlink"/>' +
      '<p:sldLayoutIdLst><p:sldLayoutId id="2147483649" r:id="rId1"/></p:sldLayoutIdLst>' +
      `<p:txStyles><p:titleStyle>${lvl(3200)}</p:titleStyle><p:bodyStyle>${lvl(1800)}</p:bodyStyle><p:otherStyle>${lvl(1800)}</p:otherStyle></p:txStyles></p:sldMaster>`);
    add('ppt/slideMasters/_rels/slideMaster1.xml.rels', XML + '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">' +
      `<Relationship Id="rId1" Type="${REL}slideLayout" Target="../slideLayouts/slideLayout1.xml"/><Relationship Id="rId2" Type="${REL}theme" Target="../theme/theme1.xml"/></Relationships>`);
    add('ppt/slideLayouts/slideLayout1.xml', XML + `<p:sldLayout ${NS} type="blank" preserve="1"><p:cSld name="Blank"><p:spTree>${emptyTree}</p:spTree></p:cSld><p:clrMapOvr><a:masterClrMapping/></p:clrMapOvr></p:sldLayout>`);
    add('ppt/slideLayouts/_rels/slideLayout1.xml.rels', XML + `<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="${REL}slideMaster" Target="../slideMasters/slideMaster1.xml"/></Relationships>`);
    const clr = (n, v) => `<a:${n}><a:srgbClr val="${v}"/></a:${n}>`;
    const fill = '<a:solidFill><a:schemeClr val="phClr"/></a:solidFill>';
    const fonts = `<a:latin typeface="${FONT}"/><a:ea typeface=""/><a:cs typeface=""/>`;
    add('ppt/theme/theme1.xml', XML + '<a:theme xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" name="Antic"><a:themeElements>' +
      '<a:clrScheme name="Antic">' + clr('dk1', C.text) + clr('lt1', 'FFFFFF') + clr('dk2', C.accent) + clr('lt2', C.soft) +
      clr('accent1', '2E75B6') + clr('accent2', 'ED7D31') + clr('accent3', '70AD47') + clr('accent4', 'FFC000') + clr('accent5', '7F6084') + clr('accent6', '4BACC6') +
      clr('hlink', C.accent) + clr('folHlink', '7F6084') + '</a:clrScheme>' +
      `<a:fontScheme name="Antic"><a:majorFont>${fonts}</a:majorFont><a:minorFont>${fonts}</a:minorFont></a:fontScheme>` +
      `<a:fmtScheme name="Antic"><a:fillStyleLst>${fill}${fill}${fill}</a:fillStyleLst>` +
      `<a:lnStyleLst>${[6350, 12700, 19050].map(w => `<a:ln w="${w}">${fill}</a:ln>`).join('')}</a:lnStyleLst>` +
      '<a:effectStyleLst><a:effectStyle><a:effectLst/></a:effectStyle><a:effectStyle><a:effectLst/></a:effectStyle><a:effectStyle><a:effectLst/></a:effectStyle></a:effectStyleLst>' +
      `<a:bgFillStyleLst>${fill}${fill}${fill}</a:bgFillStyleLst></a:fmtScheme></a:themeElements><a:objectDefaults/><a:extraClrSchemeLst/></a:theme>`);
    let imageNo = 0;
    slides.forEach((s, i) => {
      const rels = [`<Relationship Id="rId1" Type="${REL}slideLayout" Target="../slideLayouts/slideLayout1.xml"/>`];
      s.images.forEach((png, k) => {
        imageNo++;
        add(`ppt/media/image${imageNo}.png`, png);
        rels.push(`<Relationship Id="rId${2 + k}" Type="${REL}image" Target="../media/image${imageNo}.png"/>`);
      });
      add(`ppt/slides/slide${i + 1}.xml`, XML + `<p:sld ${NS}><p:cSld><p:spTree>${emptyTree}${s.shapes.join('')}</p:spTree></p:cSld><p:clrMapOvr><a:masterClrMapping/></p:clrMapOvr></p:sld>`);
      add(`ppt/slides/_rels/slide${i + 1}.xml.rels`, XML + `<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">${rels.join('')}</Relationships>`);
    });
    return zip(files);
  }

  const api = { build, zip, crc32, splitColumns };
  root.AnticPptx = api;
  if (typeof module !== 'undefined' && module.exports) module.exports = api;
})(typeof window !== 'undefined' ? window : globalThis);

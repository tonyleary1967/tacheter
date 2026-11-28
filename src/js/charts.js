/* Tacheter add-in: small SVG charts drawn in the panel (no external library, so they work offline and the
 * same on Windows and Mac). T.chart({ type, categories, series, format, height }) -> <svg>
 *   type: bar | stacked | line | area | pie
 *   categories: ['Jan 2026', ...]   series: [{ name, values: [n|null], dashed }]
 *   format(v, compact) -> text for axis and tooltips */
window.T = window.T || {};

(function (T) {
  'use strict';
  const NS = 'http://www.w3.org/2000/svg';
  T.CHART_COLOURS = ['#2E75B6', '#ED7D31', '#70AD47', '#FFC000', '#7F6084', '#4BACC6', '#C55A5A', '#8C8C8C'];

  function el(tag, attrs, ...children) {
    const e = document.createElementNS(NS, tag);
    for (const [k, v] of Object.entries(attrs || {})) if (v !== null && v !== undefined) e.setAttribute(k, v);
    for (const c of children) if (c !== null && c !== undefined) e.append(c instanceof Node ? c : document.createTextNode(String(c)));
    return e;
  }
  const tip = text => el('title', {}, text);

  /** Round numbers for an axis from lo to hi */
  function ticks(lo, hi, n = 5) {
    if (lo === hi) { if (hi === 0) return [0, 1]; lo = Math.min(0, lo); hi = Math.max(0, hi); }
    const raw = (hi - lo) / n, mag = Math.pow(10, Math.floor(Math.log10(raw)));
    const step = [1, 2, 2.5, 5, 10].map(m => m * mag).find(s => s >= raw) || raw;
    const out = [];
    for (let v = Math.floor(lo / step) * step; v <= hi + step * 0.001; v += step) out.push(Math.round(v / step) * step);
    if (out[out.length - 1] < hi) out.push(out[out.length - 1] + step);
    return out;
  }

  T.chart = function (spec) {
    const W = 540, H = spec.height || 290;
    const fmt = spec.format || (v => String(Math.round(v)));
    const series = spec.series.map((s, i) => Object.assign({ colour: s.colour || T.CHART_COLOURS[i % T.CHART_COLOURS.length] }, s));
    const svg = el('svg', { viewBox: `0 0 ${W} ${H}`, class: 'chart', role: 'img', 'aria-label': spec.title || 'Chart', preserveAspectRatio: 'xMidYMid meet' });
    if (spec.type === 'pie') return pie(svg, W, H, spec, series, fmt);

    // legend
    const legendH = series.length > 1 ? 22 : 0;
    if (legendH) {
      let x = 8;
      const g = el('g', { class: 'legend' });
      for (const s of series) {
        const label = s.name.length > 26 ? s.name.slice(0, 25) + '…' : s.name;
        g.append(el('rect', { x, y: 6, width: 10, height: 10, rx: 2, fill: s.colour, 'fill-opacity': s.dashed ? 0.45 : 1 }), el('text', { x: x + 14, y: 15, class: 'legend-text' }, label));
        x += 24 + label.length * 6.2;
        if (x > W - 80) break;
      }
      svg.append(g);
    }
    const cats = spec.categories;
    const stacked = spec.type === 'stacked';
    // value range
    let lo = 0, hi = 0;
    cats.forEach((c, i) => {
      if (stacked) {
        let pos = 0, neg = 0;
        for (const s of series) { const v = s.values[i] || 0; if (v > 0) pos += v; else neg += v; }
        hi = Math.max(hi, pos); lo = Math.min(lo, neg);
      } else for (const s of series) { const v = s.values[i]; if (v !== null && v !== undefined) { hi = Math.max(hi, v); lo = Math.min(lo, v); } }
    });
    const tk = ticks(lo, hi);
    const ymin = tk[0], ymax = tk[tk.length - 1];
    const left = 62, right = 10, top = 10 + legendH, bottom = 38;
    const pw = W - left - right, ph = H - top - bottom;
    const y = v => top + ph - (v - ymin) / (ymax - ymin || 1) * ph;
    const grid = el('g', { class: 'grid' });
    for (const t of tk) grid.append(el('line', { x1: left, x2: W - right, y1: y(t), y2: y(t), class: t === 0 ? 'zero' : null }), el('text', { x: left - 6, y: y(t) + 4, class: 'axis-y' }, fmt(t, true)));
    svg.append(grid);
    // x labels (thinned when crowded)
    const band = pw / Math.max(1, cats.length);
    const every = Math.max(1, Math.ceil(cats.length / Math.floor(pw / 58)));
    const xl = el('g');
    cats.forEach((c, i) => { if (i % every === 0) { const t = String(c); xl.append(el('text', { x: left + band * (i + 0.5), y: H - bottom + 16, class: 'axis-x' }, t.length > 14 ? t.slice(0, 13) + '…' : t)); } });
    svg.append(xl);

    const plot = el('g');
    if (spec.type === 'bar' || stacked) {
      const n = stacked ? 1 : series.length;
      const gap = band * 0.2, bw = Math.max(2, (band - gap) / n);
      cats.forEach((c, i) => {
        let pos = 0, neg = 0;
        series.forEach((s, j) => {
          const v = s.values[i]; if (v === null || v === undefined || v === 0) return;
          let y0, y1;
          if (stacked) { if (v > 0) { y0 = pos; pos += v; y1 = pos; } else { y0 = neg; neg += v; y1 = neg; } } else { y0 = 0; y1 = v; }
          const x = left + band * i + gap / 2 + (stacked ? 0 : j * bw);
          plot.append(el('rect', { x, y: Math.min(y(y0), y(y1)), width: bw - (stacked ? 0 : 1), height: Math.max(1, Math.abs(y(y1) - y(y0))), fill: s.colour, 'fill-opacity': s.dashed ? 0.45 : 1, rx: 1 },
            tip(`${s.name} · ${c}: ${fmt(v)}`)));
        });
      });
    } else {
      // line / area
      series.forEach(s => {
        const pts = cats.map((c, i) => (s.values[i] === null || s.values[i] === undefined ? null : [left + band * (i + 0.5), y(s.values[i])]));
        const d = pts.reduce((acc, p, i) => (p ? acc + (acc && pts[i - 1] ? ' L' : ' M') + p[0].toFixed(1) + ',' + p[1].toFixed(1) : acc), '');
        if (spec.type === 'area' && pts.some(Boolean)) {
          const valid = pts.filter(Boolean);
          plot.append(el('path', { d: `${d} L${valid[valid.length - 1][0]},${y(Math.max(0, ymin))} L${valid[0][0]},${y(Math.max(0, ymin))} Z`, fill: s.colour, 'fill-opacity': 0.15, stroke: 'none' }));
        }
        plot.append(el('path', { d, fill: 'none', stroke: s.colour, 'stroke-width': 2, 'stroke-dasharray': s.dashed ? '5 4' : null }));
        pts.forEach((p, i) => { if (p && cats.length <= 40) plot.append(el('circle', { cx: p[0], cy: p[1], r: 3, fill: s.colour }, tip(`${s.name} · ${cats[i]}: ${fmt(s.values[i])}`))); });
      });
    }
    svg.append(plot);
    return svg;
  };

  function pie(svg, W, H, spec, series, fmt) {
    // one series; categories are the slices (negative and zero values left out)
    const s = series[0];
    const items = spec.categories.map((c, i) => ({ c, v: s.values[i] || 0, colour: T.CHART_COLOURS[i % T.CHART_COLOURS.length] })).filter(x => x.v > 0);
    const total = items.reduce((a, x) => a + x.v, 0);
    const cx = 150, cy = H / 2, r = Math.min(120, H / 2 - 16);
    if (!total) { svg.append(el('text', { x: W / 2, y: H / 2, class: 'axis-x' }, 'Nothing positive to show')); return svg; }
    let a0 = -Math.PI / 2;
    items.forEach((x, i) => {
      const a1 = a0 + x.v / total * Math.PI * 2;
      const large = a1 - a0 > Math.PI ? 1 : 0;
      const p = (a) => `${(cx + r * Math.cos(a)).toFixed(1)},${(cy + r * Math.sin(a)).toFixed(1)}`;
      const d = items.length === 1 ? `M${cx - r},${cy} a${r},${r} 0 1,0 ${r * 2},0 a${r},${r} 0 1,0 ${-r * 2},0` : `M${cx},${cy} L${p(a0)} A${r},${r} 0 ${large} 1 ${p(a1)} Z`;
      svg.append(el('path', { d, fill: x.colour, stroke: 'var(--surface, #fff)', 'stroke-width': 1.5 }, tip(`${x.c}: ${fmt(x.v)} (${Math.round(x.v / total * 100)}%)`)));
      a0 = a1;
    });
    const lg = el('g');
    items.slice(0, 12).forEach((x, i) => {
      const ly = 20 + i * 20;
      const label = String(x.c).length > 24 ? String(x.c).slice(0, 23) + '…' : String(x.c);
      lg.append(el('rect', { x: 290, y: ly - 10, width: 11, height: 11, rx: 2, fill: x.colour }), el('text', { x: 306, y: ly, class: 'legend-text' }, `${label}  ${Math.round(x.v / total * 100)}%`));
    });
    if (items.length > 12) lg.append(el('text', { x: 306, y: 20 + 12 * 20, class: 'legend-text' }, `and ${items.length - 12} more`));
    svg.append(lg);
    return svg;
  }

  /** Tiny trend line for a KPI tile */
  T.sparkline = function (values, colour) {
    const W = 120, H = 30;
    const vs = values.map(v => v || 0);
    if (vs.length < 2) return null;
    const lo = Math.min(...vs, 0), hi = Math.max(...vs, 0);
    const x = i => i / (vs.length - 1) * W, y = v => H - 2 - (v - lo) / (hi - lo || 1) * (H - 4);
    const svg = el('svg', { viewBox: `0 0 ${W} ${H}`, class: 'spark', preserveAspectRatio: 'none' });
    if (lo < 0 && hi > 0) svg.append(el('line', { x1: 0, x2: W, y1: y(0), y2: y(0), class: 'spark-zero' }));
    svg.append(el('path', { d: vs.map((v, i) => `${i ? 'L' : 'M'}${x(i).toFixed(1)},${y(v).toFixed(1)}`).join(' '), fill: 'none', stroke: colour || T.CHART_COLOURS[0], 'stroke-width': 1.5 }));
    return svg;
  };
})(window.T);

/* BTS Sheets — extra chart types: Treemap, Sunburst, Funnel and Box & Whisker.
 * Funnel uses Chart.js floating bars; the others are drawn on the chart canvas by a plugin (title, legend and
 * background still come from Chart.js, so styles, colours and printing work the same as for the other charts).
 * Data layout (like Excel): Treemap / Sunburst — one or more label columns (outer → inner level) and a value column;
 * Funnel — labels + one value column; Box & Whisker — one column of numbers per series (header = series name).
 * In .xlsx these charts are saved as a picture (Excel's chartex parts aren't written) plus the chart definition in the
 * BTS metadata, so BTS reopens them as live charts. */
(function () {
  const X = window.ChartsX = {};
  const CUSTOM = new Set(['treemap', 'sunburst', 'boxWhisker']);
  X.TYPES = [['treemap', 'Treemap', 'layout-grid'], ['sunburst', 'Sunburst', 'sun'], ['funnel', 'Funnel', 'filter'], ['boxWhisker', 'Box & Whisker', 'chart-candlestick']];
  X.init = () => {
    Charts.TYPES.push(...X.TYPES);
    const base = Charts.config;
    Charts.config = (ch, forPrint) => {
      if (ch.type === 'funnel') return funnel(ch, base, forPrint);
      if (!CUSTOM.has(ch.type)) return base(ch, forPrint);
      return custom(ch, base, forPrint);
    };
  };
  const src = (ch) => ch.sheet ? WB.sheetByName(ch.sheet) : (ch._sheet || (Charts.find(ch.id) || {}).s || WB.active);
  function shape(ch) {
    const s = src(ch); if (!s) return null; const g = ch.range; const W = g.c1 - g.c0 + 1;
    let hr = 0; { let t = 0, n = 0; for (let c = g.c0; c <= g.c1; c++) { const v = s.value(g.r0, c); if (typeof v === 'string' && v !== '') t++; if (typeof v === 'number') n++; } if (t && !n && g.r1 > g.r0) hr = 1; }
    const rows = []; for (let r = g.r0 + hr; r <= g.r1; r++) if (!s.isRowHidden(r)) rows.push(r);
    const isNum = (c) => { let n = 0, t = 0; for (const r of rows) { const v = s.value(r, c); if (typeof v === 'number') n++; else if (v !== null && v !== '') t++; } return n > 0 && n >= t; };
    const nums = []; for (let c = g.c0; c <= g.c1; c++) if (s.colWidth(c) && isNum(c)) nums.push(c);
    return { s, g, hr, rows, nums, W, head: (c) => hr ? s.displayText(g.r0, c) : 'Series ' + (c - g.c0 + 1) };
  }
  /** tree: [{name, value, kids}] from label columns + the last numeric column */
  X.tree = (ch) => {
    const d = shape(ch); if (!d || !d.nums.length) return { root: [], depth: 0, title: '' };
    const vc = d.nums[d.nums.length - 1]; const labs = []; for (let c = d.g.c0; c < vc; c++) if (!d.nums.includes(c) && d.s.colWidth(c)) labs.push(c);
    const root = []; let last = labs.map(() => '');
    for (const r of d.rows) {
      const v = d.s.value(r, vc); if (typeof v !== 'number' || v <= 0) continue;
      let path = labs.map((c, i) => { const t = d.s.displayText(r, c); if (t) { last[i] = t; for (let j = i + 1; j < last.length; j++) last[j] = ''; } return t || last[i]; });
      while (path.length > 1 && !path[path.length - 1]) path.pop(); if (!path.length || !path[0]) path = [labs.length ? '(blank)' : 'Row ' + (r + 1)];
      let lvl = root; for (let i = 0; i < path.length; i++) { let n = lvl.find(x => x.name === path[i]); if (!n) { n = { name: path[i], value: 0, kids: [] }; lvl.push(n); } n.value += v; lvl = n.kids; }
    }
    const depth = (l) => l.length ? 1 + Math.max(...l.map(n => depth(n.kids))) : 0;
    return { root, depth: depth(root), title: d.head(vc) };
  };
  X.boxes = (ch) => {
    const d = shape(ch); if (!d) return [];
    return d.nums.map(c => { const v = []; for (const r of d.rows) { const x = d.s.value(r, c); if (typeof x === 'number') v.push(x); } v.sort((a, b) => a - b); return { name: d.head(c), ...stats(v) }; }).filter(b => b.n);
  };
  function q(v, p) { const i = (v.length - 1) * p, lo = Math.floor(i), hi = Math.ceil(i); return v[lo] + (v[hi] - v[lo]) * (i - lo); }
  function stats(v) {
    if (!v.length) return { n: 0 }; const q1 = q(v, .25), med = q(v, .5), q3 = q(v, .75), iqr = q3 - q1; const lo = q1 - 1.5 * iqr, hi = q3 + 1.5 * iqr;
    const inside = v.filter(x => x >= lo && x <= hi); return { n: v.length, q1, med, q3, min: inside[0] ?? q1, max: inside[inside.length - 1] ?? q3, mean: v.reduce((a, b) => a + b, 0) / v.length, out: v.filter(x => x < lo || x > hi), lo: v[0], hi: v[v.length - 1] };
  }
  const fmt = (v) => SU.generalNum(+(+v).toPrecision(8));
  function palette(ch) { const th = STheme.cur(); let pal = ch.palette && ch.palette !== 'Theme' ? (Charts.PALETTES[ch.palette] || STheme.chartPalette()) : STheme.chartPalette(); if ((ch.style || 1) === 6) pal = [0, .25, .45, .6, -.25, .7, -.4, .8].map(t => STheme.tint(th.accents[0], t)); return pal; }
  function lum(hex) { const n = String(hex).replace('#', ''); return (parseInt(n.slice(0, 2), 16) * 299 + parseInt(n.slice(2, 4), 16) * 587 + parseInt(n.slice(4, 6), 16) * 114) / 1000; }

  /* ---------- funnel (Chart.js floating bars) ---------- */
  function funnel(ch, base, forPrint) {
    const cfg = base({ ...ch, type: 'bar' }, forPrint); const d = shape(ch); const pal = palette(ch);
    const vc = d && d.nums[0]; const lc = d && d.nums[0] > d.g.c0 ? d.g.c0 : null;
    const labels = [], vals = []; if (d && vc !== undefined) for (const r of d.rows) { const v = d.s.value(r, vc); if (typeof v !== 'number') continue; labels.push(lc !== null ? d.s.displayText(r, lc) : 'Stage ' + (labels.length + 1)); vals.push(v); }
    const outlined = (ch.style || 1) === 3;
    cfg.data = { labels, datasets: [{ label: d && vc !== undefined ? d.head(vc) : '', data: vals.map(v => [-Math.abs(v) / 2, Math.abs(v) / 2]), _vals: vals, backgroundColor: outlined ? pal[0] + '40' : pal[0], borderColor: pal[0], borderWidth: outlined ? 2 : 0, borderSkipped: false, barPercentage: .9, categoryPercentage: .92 }] };
    const max = Math.max(1, ...vals.map(Math.abs));
    cfg.options.indexAxis = 'y';
    cfg.options.scales = { x: { display: false, min: -max / 2 * 1.02, max: max / 2 * 1.02 }, y: { grid: { display: false }, border: { display: false }, ticks: cfg.options.scales.x ? cfg.options.scales.x.ticks : {} } };
    cfg.options.plugins.legend.display = false;
    cfg.options.plugins.tooltip = { callbacks: { label: (c) => ' ' + fmt(c.dataset._vals[c.dataIndex]) + (vals[0] ? '  (' + Math.round(c.dataset._vals[c.dataIndex] / vals[0] * 100) + '% of first stage)' : '') } };
    if (!ch.title && ch.title !== '' && d && vc !== undefined && d.hr) cfg.options.plugins.title.text = d.head(vc);
    cfg.plugins = [cfg.plugins[0], { id: 'btsFunnelLabels', afterDatasetsDraw(chart) { const { ctx } = chart; const meta = chart.getDatasetMeta(0); ctx.save(); ctx.font = '600 12px ' + SU.cssFont(STheme.cur().body); ctx.textAlign = 'center'; ctx.textBaseline = 'middle'; meta.data.forEach((el, i) => { const t = fmt(vals[i]); const w = Math.abs(el.x - el.base); ctx.fillStyle = w > ctx.measureText(t).width + 8 ? (lum(pal[0]) > 150 ? '#1f2329' : '#fff') : '#303540'; ctx.fillText(t, w > ctx.measureText(t).width + 8 ? (el.x + el.base) / 2 : el.x + ctx.measureText(t).width / 2 + 6, el.y); }); ctx.restore(); } }];
    return cfg;
  }

  /* ---------- custom-drawn types ---------- */
  function custom(ch, base, forPrint) {
    const cfg = base({ ...ch, type: 'column' }, forPrint); const pal = palette(ch); const dark = (ch.style || 1) === 4; const ink = dark ? '#E8ECF2' : '#303540';
    const font = SU.cssFont(STheme.cur().body);
    const legend = cfg.options.plugins.legend; legend.onClick = () => { };
    let draw;
    if (ch.type === 'boxWhisker') {
      const B = X.boxes(ch); const all = B.flatMap(b => [b.lo, b.hi]); const mn = all.length ? Math.min(...all) : 0, mx = all.length ? Math.max(...all) : 1; const pad = (mx - mn || 1) * .08;
      cfg.data = { labels: B.map(b => b.name), datasets: [{ label: '', data: B.map(() => null) }] };
      cfg.options.scales.y = { ...cfg.options.scales.y, beginAtZero: false, min: undefined, suggestedMin: mn - pad, suggestedMax: mx + pad };
      cfg.options.scales.x = { ...cfg.options.scales.x, offset: true };
      legend.display = ch.legend !== false && B.length > 1; legend.labels.generateLabels = () => B.map((b, i) => ({ text: b.name, fillStyle: pal[i % pal.length], strokeStyle: pal[i % pal.length], lineWidth: 0, hidden: false, datasetIndex: 0 }));
      cfg.options.plugins.tooltip = { enabled: false };
      if (!ch.title && ch.title !== '') cfg.options.plugins.title.text = B.length === 1 ? B[0].name : 'Box & Whisker';
      draw = (chart, hits) => {
        const { ctx } = chart; const xs = chart.scales.x, ys = chart.scales.y; const bw = Math.min(70, xs.width / Math.max(1, B.length) * .5);
        B.forEach((b, i) => {
          const x = xs.getPixelForValue(i), c = pal[i % pal.length]; const Y = (v) => ys.getPixelForValue(v);
          ctx.strokeStyle = dark ? '#cfd6e2' : '#5a6170'; ctx.lineWidth = 1.2; ctx.beginPath(); ctx.moveTo(x, Y(b.max)); ctx.lineTo(x, Y(b.q3)); ctx.moveTo(x, Y(b.q1)); ctx.lineTo(x, Y(b.min)); ctx.moveTo(x - bw / 4, Y(b.max)); ctx.lineTo(x + bw / 4, Y(b.max)); ctx.moveTo(x - bw / 4, Y(b.min)); ctx.lineTo(x + bw / 4, Y(b.min)); ctx.stroke();
          ctx.fillStyle = c; ctx.globalAlpha = (ch.style || 1) === 3 ? .3 : .85; ctx.fillRect(x - bw / 2, Y(b.q3), bw, Y(b.q1) - Y(b.q3)); ctx.globalAlpha = 1; ctx.strokeStyle = (ch.style || 1) === 3 ? c : (dark ? '#fff' : '#ffffff'); ctx.lineWidth = 1; ctx.strokeRect(x - bw / 2, Y(b.q3), bw, Y(b.q1) - Y(b.q3));
          ctx.strokeStyle = lum(c) > 150 ? '#1f2329' : '#fff'; ctx.lineWidth = 2; ctx.beginPath(); ctx.moveTo(x - bw / 2, Y(b.med)); ctx.lineTo(x + bw / 2, Y(b.med)); ctx.stroke();
          const my = Y(b.mean), k = 4; ctx.strokeStyle = lum(c) > 150 ? '#1f2329' : '#fff'; ctx.lineWidth = 1.6; ctx.beginPath(); ctx.moveTo(x - k, my - k); ctx.lineTo(x + k, my + k); ctx.moveTo(x + k, my - k); ctx.lineTo(x - k, my + k); ctx.stroke();
          ctx.fillStyle = dark ? '#fff' : '#fff'; ctx.strokeStyle = c; for (const o of b.out) { ctx.beginPath(); ctx.arc(x, Y(o), 3, 0, Math.PI * 2); ctx.fill(); ctx.stroke(); }
          if (ch.labels) { ctx.fillStyle = ink; ctx.font = '600 11px ' + font; ctx.textAlign = 'left'; ctx.textBaseline = 'middle'; [b.q1, b.med, b.q3].forEach(v => ctx.fillText(fmt(v), x + bw / 2 + 4, Y(v))); }
          hits.push({ rect: [x - bw / 2, Y(b.max), bw, Y(b.min) - Y(b.max)], text: [b.name, 'Maximum: ' + fmt(b.max), 'Upper quartile: ' + fmt(b.q3), 'Median: ' + fmt(b.med), 'Mean: ' + fmt(b.mean), 'Lower quartile: ' + fmt(b.q1), 'Minimum: ' + fmt(b.min), ...(b.out.length ? ['Outliers: ' + b.out.map(fmt).join(', ')] : [])] });
        });
      };
    } else {
      const T = X.tree(ch); const tops = T.root;
      cfg.data = { labels: [], datasets: [] }; cfg.options.scales = { x: { display: false }, y: { display: false } };
      legend.display = ch.legend !== false && tops.length > 1 && (ch.type === 'sunburst' || T.depth > 1 || ch.legend === true); legend.position = 'bottom';
      legend.labels.generateLabels = () => tops.map((n, i) => ({ text: n.name, fillStyle: pal[i % pal.length], strokeStyle: pal[i % pal.length], lineWidth: 0, hidden: false, datasetIndex: 0 }));
      cfg.options.plugins.tooltip = { enabled: false };
      if (!ch.title && ch.title !== '' && T.title) cfg.options.plugins.title.text = T.title;
      draw = ch.type === 'treemap' ? (chart, hits) => drawTreemap(chart, T, pal, font, hits) : (chart, hits) => drawSunburst(chart, T, pal, font, hits, dark);
    }
    cfg.plugins = [cfg.plugins[0], hoverPlugin(draw, font)];
    return cfg;
  }
  /* hover tooltips for the custom-drawn charts */
  function hoverPlugin(draw, font) {
    return {
      id: 'btsCustom',
      afterDatasetsDraw(chart) { const hits = []; chart.$btsHits = hits; chart.ctx.save(); try { draw(chart, hits); } finally { chart.ctx.restore(); } },
      afterEvent(chart, args) { const e = args.event; if (e.type !== 'mousemove' && e.type !== 'mouseout') return; const h = e.type === 'mouseout' ? null : (chart.$btsHits || []).slice().reverse().find(x => x.rect ? e.x >= x.rect[0] && e.x <= x.rect[0] + x.rect[2] && e.y >= x.rect[1] && e.y <= x.rect[1] + x.rect[3] : x.arc && inArc(x.arc, e.x, e.y)); const k = h ? h.text.join('|') : ''; if (k !== chart.$btsHoverKey) { chart.$btsHoverKey = k; chart.$btsHover = h ? { h, x: e.x, y: e.y } : null; args.changed = true; } else if (h) chart.$btsHover = { h, x: e.x, y: e.y }; },
      afterDraw(chart) {
        const hv = chart.$btsHover; if (!hv) return; const { ctx } = chart; ctx.save(); ctx.font = '12px ' + font; const lines = hv.h.text; const w = Math.max(...lines.map((t, i) => { ctx.font = (i ? '' : '600 ') + '12px ' + font; return ctx.measureText(t).width; })) + 16, hgt = lines.length * 16 + 10;
        let x = hv.x + 12, y = hv.y + 12; if (x + w > chart.width) x = hv.x - w - 8; if (y + hgt > chart.height) y = Math.max(2, chart.height - hgt - 2);
        ctx.fillStyle = 'rgba(30,34,42,.92)'; ctx.beginPath(); ctx.roundRect ? ctx.roundRect(x, y, w, hgt, 5) : ctx.rect(x, y, w, hgt); ctx.fill(); ctx.fillStyle = '#fff'; ctx.textBaseline = 'top';
        lines.forEach((t, i) => { ctx.font = (i ? '' : '600 ') + '12px ' + font; ctx.fillText(t, x + 8, y + 6 + i * 16); }); ctx.restore();
      },
    };
  }
  function inArc(a, x, y) { const dx = x - a.cx, dy = y - a.cy; const r = Math.hypot(dx, dy); if (r < a.r0 || r > a.r1) return false; let t = Math.atan2(dy, dx); while (t < a.a0) t += Math.PI * 2; return t <= a.a1; }
  /** squarified treemap layout of values into rect [x,y,w,h] */
  function squarify(items, x, y, w, h) {
    const tot = items.reduce((a, b) => a + b.value, 0); if (!tot || w <= 0 || h <= 0) return []; const scale = w * h / tot;
    const list = items.map(it => ({ it, a: it.value * scale })).sort((p, q2) => q2.a - p.a); const out = [];
    const worst = (row, side) => { const s = row.reduce((a, b) => a + b.a, 0); const mx = Math.max(...row.map(r => r.a)), mn = Math.min(...row.map(r => r.a)); return Math.max(side * side * mx / (s * s), s * s / (side * side * mn)); };
    let row = []; let rx = x, ry = y, rw = w, rh = h;
    const flush = () => { const s = row.reduce((a, b) => a + b.a, 0); if (rw >= rh) { const cw = s / rh; let yy = ry; for (const r of row) { const hh = r.a / cw; out.push({ it: r.it, x: rx, y: yy, w: cw, h: hh }); yy += hh; } rx += cw; rw -= cw; } else { const chh = s / rw; let xx = rx; for (const r of row) { const ww = r.a / chh; out.push({ it: r.it, x: xx, y: ry, w: ww, h: chh }); xx += ww; } ry += chh; rh -= chh; } row = []; };
    for (const item of list) { const side = Math.min(rw, rh); if (!row.length || worst([...row, item], side) <= worst(row, side)) row.push(item); else { flush(); row.push(item); } }
    if (row.length) flush(); return out;
  }
  X.squarify = squarify;
  function label(ctx, lines, x, y, w, h, bg, font) {
    ctx.save(); ctx.beginPath(); ctx.rect(x, y, w, h); ctx.clip(); ctx.fillStyle = lum(bg) > 150 ? '#1f2329' : '#fff'; ctx.textBaseline = 'top';
    let yy = y + 4; lines.forEach((t, i) => { ctx.font = (i ? '' : '600 ') + '12px ' + font; if (yy + 14 > y + h) return; if (ctx.measureText(t).width > w - 8 && i) return; ctx.fillText(t, x + 5, yy); yy += 15; }); ctx.restore();
  }
  function drawTreemap(chart, T, pal, font, hits) {
    const { ctx } = chart; const a = chart.chartArea; const multi = T.depth > 1;
    squarify(T.root, a.left, a.top, a.right - a.left, a.bottom - a.top).forEach((p, i) => {
      const col = pal[T.root.indexOf(p.it) % pal.length];
      if (multi && p.it.kids.length) {
        const head = Math.min(18, p.h * .25); ctx.fillStyle = col; ctx.fillRect(p.x, p.y, p.w, p.h); label(ctx, [p.it.name], p.x, p.y, p.w, head + 2, col, font);
        squarify(p.it.kids, p.x + 1, p.y + head, p.w - 2, p.h - head - 1).forEach((k, j) => { const c2 = STheme.tint(col, .12 + (j % 4) * .1); ctx.fillStyle = c2; ctx.fillRect(k.x, k.y, k.w, k.h); ctx.strokeStyle = '#fff'; ctx.lineWidth = 1; ctx.strokeRect(k.x + .5, k.y + .5, k.w - 1, k.h - 1); label(ctx, [k.it.name, fmt(k.it.value)], k.x, k.y, k.w, k.h, c2, font); hits.push({ rect: [k.x, k.y, k.w, k.h], text: [p.it.name + ' ▸ ' + k.it.name, 'Value: ' + fmt(k.it.value), Math.round(k.it.value / p.it.value * 100) + '% of ' + p.it.name] }); });
        ctx.strokeStyle = '#fff'; ctx.lineWidth = 2; ctx.strokeRect(p.x + 1, p.y + 1, p.w - 2, p.h - 2);
      } else {
        ctx.fillStyle = col; ctx.fillRect(p.x, p.y, p.w, p.h); ctx.strokeStyle = '#fff'; ctx.lineWidth = 2; ctx.strokeRect(p.x + 1, p.y + 1, p.w - 2, p.h - 2); label(ctx, [p.it.name, fmt(p.it.value)], p.x, p.y, p.w, p.h, col, font);
        hits.push({ rect: [p.x, p.y, p.w, p.h], text: [p.it.name, 'Value: ' + fmt(p.it.value)] });
      }
      void i;
    });
  }
  function drawSunburst(chart, T, pal, font, hits, dark) {
    const { ctx } = chart; const a = chart.chartArea; const cx = (a.left + a.right) / 2, cy = (a.top + a.bottom) / 2; const R = Math.max(10, Math.min(a.right - a.left, a.bottom - a.top) / 2 - 2);
    const depth = Math.max(1, T.depth); const hole = R * .22; const ring = (R - hole) / depth; const total = T.root.reduce((s, n) => s + n.value, 0) || 1;
    const walk = (nodes, lvl, a0, span, col, path) => {
      const sum = nodes.reduce((s, n) => s + n.value, 0) || 1; let t = a0;
      nodes.forEach((n, i) => {
        const da = span * n.value / sum; const c = lvl === 0 ? pal[i % pal.length] : STheme.tint(col, Math.min(.6, .18 * lvl + (i % 3) * .06)); const r0 = hole + lvl * ring, r1 = r0 + ring;
        ctx.beginPath(); ctx.arc(cx, cy, r1, t, t + da); ctx.arc(cx, cy, r0, t + da, t, true); ctx.closePath(); ctx.fillStyle = c; ctx.fill(); ctx.strokeStyle = dark ? '#2b3240' : '#fff'; ctx.lineWidth = 1.5; ctx.stroke();
        const mid = t + da / 2, rm = (r0 + r1) / 2; ctx.font = '600 11px ' + font; const tw = ctx.measureText(n.name).width;
        if (da * rm > tw + 6 && ring > 14) { ctx.save(); ctx.translate(cx + Math.cos(mid) * rm, cy + Math.sin(mid) * rm); let rot = mid; if (Math.cos(mid) < 0) rot += Math.PI; ctx.rotate(rot + (da * rm < ring ? Math.PI / 2 : 0)); ctx.fillStyle = lum(c) > 150 ? '#1f2329' : '#fff'; ctx.textAlign = 'center'; ctx.textBaseline = 'middle'; ctx.fillText(n.name, 0, 0); ctx.restore(); }
        const p = [...path, n.name]; hits.push({ arc: { cx, cy, r0, r1, a0: t, a1: t + da }, text: [p.join(' ▸ '), 'Value: ' + fmt(n.value), Math.round(n.value / total * 100) + '% of total'] });
        if (n.kids.length) walk(n.kids, lvl + 1, t, da, c, p);
        t += da;
      });
    };
    walk(T.root, 0, -Math.PI / 2, Math.PI * 2, null, []);
  }
})();

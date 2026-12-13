/* BTS Slides 1.4 — Draw tab: pens, highlighter, eraser, lasso select, ruler, Ink to Shape; ink drawn in the slide show
 * can be kept on the slides when the show ends.
 * el = { type:'ink', x, y, w, h, iw, ih, strokes:[{ p:[[x,y]…] (box px, for a box of iw×ih), c:'#rrggbb', w (px), hl }] }
 * Strokes drawn while one tool stays selected collect in one ink object, so a word or a sketch moves as one piece.
 * .pptx: every stroke is written as a freeform line (custom geometry; the highlighter as a 55 % transparent line),
 * because PowerPoint's ink parts (InkML) can't be written reliably here; BTS Slides restores the ink object exactly
 * from its own metadata, PowerPoint shows the freeforms (which look the same and can be edited as shapes).
 */
(function () {
  const $ = (s, r = document) => r.querySelector(s);
  const X = window.SLX = window.SLX || { cmd: {}, ribbon: [] };
  const I = window.SLInk = {};
  const P = () => SL.pres, S = () => SL.slide();
  const f2 = (n) => Math.round(n * 100) / 100;
  const store = { get: (k, d) => { try { const v = localStorage.getItem(k); return v ? JSON.parse(v) : d; } catch { return d; } }, set: (k, v) => { try { localStorage.setItem(k, JSON.stringify(v)); } catch { } } };

  I.state = { tool: null, pens: store.get('bts-ink-pens', [{ c: '#1F2430', w: 3 }, { c: '#E5243B', w: 3 }, { c: '#2B6CE4', w: 3 }, { c: '#FFE600', w: 18, hl: true }]), pen: 0, ruler: null, cur: null };
  const pen = () => I.state.pens[I.state.pen];

  /* ---------- rendering ---------- */
  const pathOf = (pts) => {
    if (!pts.length) return '';
    if (pts.length < 3) return `M${f2(pts[0][0])} ${f2(pts[0][1])} L${f2((pts[1] || pts[0])[0] + .01)} ${f2((pts[1] || pts[0])[1])}`;
    let d = `M${f2(pts[0][0])} ${f2(pts[0][1])}`;
    for (let i = 1; i < pts.length - 1; i++) { const m = [(pts[i][0] + pts[i + 1][0]) / 2, (pts[i][1] + pts[i + 1][1]) / 2]; d += ` Q${f2(pts[i][0])} ${f2(pts[i][1])} ${f2(m[0])} ${f2(m[1])}`; }
    const l = pts[pts.length - 1]; return d + ` L${f2(l[0])} ${f2(l[1])}`;
  };
  I.svg = (strokes, w, h) => `<svg class="ink-svg" viewBox="0 0 ${f2(Math.max(1, w))} ${f2(Math.max(1, h))}" preserveAspectRatio="none" width="100%" height="100%" overflow="visible">${strokes.map(s => `<path d="${pathOf(s.p)}" fill="none" stroke="${s.c}" stroke-width="${s.w}" stroke-linecap="${s.hl ? 'square' : 'round'}" stroke-linejoin="round" ${s.hl ? 'stroke-opacity=".5" style="mix-blend-mode:multiply"' : ''}/>`).join('')}</svg>`;
  SL.renderers.ink = (d, el) => { d.innerHTML = I.svg(el.strokes || [], el.iw || el.w, el.ih || el.h); };

  /* absolute (slide px) strokes ⇄ element */
  I.toAbs = (el) => { const kx = el.w / (el.iw || el.w), ky = el.h / (el.ih || el.h), k = Math.sqrt(kx * ky); return (el.strokes || []).map(s => Object.assign({}, s, { w: s.w * k, p: s.p.map(q => [el.x + q[0] * kx, el.y + q[1] * ky]) })); };
  I.fromAbs = (el, strokes) => {
    if (!strokes.length) return false;
    let x0 = Infinity, y0 = Infinity, x1 = -Infinity, y1 = -Infinity;
    strokes.forEach(s => s.p.forEach(q => { const r = s.w / 2; x0 = Math.min(x0, q[0] - r); y0 = Math.min(y0, q[1] - r); x1 = Math.max(x1, q[0] + r); y1 = Math.max(y1, q[1] + r); }));
    Object.assign(el, { x: f2(x0), y: f2(y0), w: f2(Math.max(2, x1 - x0)), h: f2(Math.max(2, y1 - y0)) }); el.iw = el.w; el.ih = el.h; el.rot = 0;
    el.strokes = strokes.map(s => Object.assign({}, s, { w: f2(s.w), p: s.p.map(q => [f2(q[0] - x0), f2(q[1] - y0)]) }));
    return true;
  };
  I.newInk = (strokes, name = 'Ink') => { const el = SL.newElement('ink', { name, strokes: [] }); I.fromAbs(el, strokes); return el; };

  /* ---------- tools ---------- */
  I.setTool = (t) => {
    I.state.tool = t; I.state.cur = null; E.inkTool = t;
    const st = $('#stage'); st.classList.toggle('inking', !!t); st.dataset.ink = t || '';
    if (t) { if (E.editing) E.endEdit(); E.select([]); }
    E.updateRibbon();
  };
  const near = (q, p, r) => Math.hypot(q[0] - p.x, q[1] - p.y) < r;
  // ruler: { x, y (centre, slide px), a (deg) } — strokes that start near its top edge are drawn straight along it
  const RL = 900, RH = 76;
  function rulerSnap(pts) {
    const r = I.state.ruler; if (!r || pts.length < 2) return pts;
    const a = r.a * Math.PI / 180, ux = Math.cos(a), uy = Math.sin(a), nx = -uy, ny = ux;
    const ex = r.x + nx * -RH / 2, ey = r.y + ny * -RH / 2; // top edge passes through (ex, ey)
    const dist = (p) => (p[0] - ex) * nx + (p[1] - ey) * ny;
    if (Math.abs(dist(pts[0])) > 26) return pts;
    const t = (p) => (p[0] - ex) * ux + (p[1] - ey) * uy, off = -3; // just outside the edge
    const ts = pts.map(t), t0 = ts[0], t1 = ts[ts.length - 1];
    return [[ex + ux * t0 + nx * off, ey + uy * t0 + ny * off], [ex + ux * t1 + nx * off, ey + uy * t1 + ny * off]];
  }
  I.renderRuler = () => {
    const host = $('#slide-host'); if (!host) return; host.querySelector('.ink-ruler')?.remove();
    const r = I.state.ruler; if (!r || E.view !== 'normal') return;
    const d = document.createElement('div'); d.className = 'ink-ruler'; d.title = 'Ruler: drag to move · scroll to rotate (Shift: 1°) · pens draw straight lines along the top edge';
    const z = E.zoom; d.style.cssText = `left:${(r.x - RL / 2) * z}px;top:${(r.y - RH / 2) * z}px;width:${RL * z}px;height:${RH * z}px;transform:rotate(${r.a}deg)`;
    let ticks = ''; for (let i = 0; i <= RL; i += 12) ticks += `<i style="left:${i * z}px;height:${(i % 96 === 0 ? 22 : i % 48 === 0 ? 14 : 8) * z}px"></i>`;
    d.innerHTML = ticks + `<b>${Math.round(((r.a % 360) + 360) % 360)}°</b>`;
    d.addEventListener('pointerdown', (e) => {
      e.preventDefault(); e.stopPropagation(); const p0 = E.toSlide(e), o = { x: r.x, y: r.y };
      const mv = (e2) => { const p = E.toSlide(e2); r.x = o.x + p.x - p0.x; r.y = o.y + p.y - p0.y; I.renderRuler(); };
      const up = () => { removeEventListener('pointermove', mv); removeEventListener('pointerup', up); };
      addEventListener('pointermove', mv); addEventListener('pointerup', up);
    });
    d.addEventListener('wheel', (e) => { e.preventDefault(); e.stopPropagation(); r.a += (e.deltaY > 0 ? 1 : -1) * (e.shiftKey ? 1 : 5); I.renderRuler(); }, { passive: false });
    host.appendChild(d);
  };
  const prevLayout = E.layout; E.layout = () => { prevLayout(); I.renderRuler(); };

  E.onInkDown = (ev) => {
    const t = I.state.tool; const host = $('#slide-host'); const p0 = E.toSlide(ev);
    if (t === 'eraser') {
      const hit = (p) => {
        let ch = false; const r = 8 / E.zoom;
        S().elements.filter(e => e.type === 'ink').forEach(el => { const abs = I.toAbs(el); const keep = abs.filter(s => !s.p.some(q => near(q, p, r + s.w / 2))); if (keep.length !== abs.length) { ch = true; if (keep.length) I.fromAbs(el, keep); else S().elements = S().elements.filter(x => x !== el); } });
        if (ch) E.renderCanvas(); return ch;
      };
      let any = hit(p0);
      const mv = (e2) => { if (hit(E.toSlide(e2))) any = true; };
      const up = () => { removeEventListener('pointermove', mv); removeEventListener('pointerup', up); if (any) { I.state.cur = null; SL.commit(); E.refreshThumb(true); } };
      addEventListener('pointermove', mv); addEventListener('pointerup', up); return;
    }
    // live stroke / lasso drawn in an SVG over the slide
    const svg = document.createElementNS('http://www.w3.org/2000/svg', 'svg'); svg.setAttribute('class', 'ink-live'); svg.setAttribute('viewBox', `0 0 ${SL.W(P())} ${SL.H(P())}`);
    const path = document.createElementNS('http://www.w3.org/2000/svg', 'path'); svg.appendChild(path); host.appendChild(svg);
    const pts = [[p0.x, p0.y]]; const pn = pen();
    if (t === 'lasso') { path.setAttribute('fill', 'rgba(43,108,228,.08)'); path.setAttribute('stroke', '#2B6CE4'); path.setAttribute('stroke-width', 1.5 / E.zoom); path.setAttribute('stroke-dasharray', `${6 / E.zoom} ${4 / E.zoom}`); }
    else { path.setAttribute('fill', 'none'); path.setAttribute('stroke', pn.c); path.setAttribute('stroke-width', pn.w); path.setAttribute('stroke-linecap', pn.hl ? 'square' : 'round'); path.setAttribute('stroke-linejoin', 'round'); if (pn.hl) path.setAttribute('stroke-opacity', '.5'); }
    const draw = () => path.setAttribute('d', t === 'lasso' ? pathOf(pts) + ' Z' : pathOf(I.state.ruler ? rulerSnap(pts) : pts));
    draw();
    const mv = (e2) => { const co = e2.getCoalescedEvents ? e2.getCoalescedEvents() : []; for (const ce of (co.length ? co : [e2])) { const p = E.toSlide(ce); const l = pts[pts.length - 1]; if (Math.hypot(p.x - l[0], p.y - l[1]) * E.zoom >= 1.5) pts.push([p.x, p.y]); } draw(); };
    const up = () => {
      removeEventListener('pointermove', mv); removeEventListener('pointerup', up); svg.remove();
      if (t === 'lasso') return lassoSelect(pts);
      let p = I.state.ruler ? rulerSnap(pts) : simplify(pts, .35);
      const stroke = { p, c: pn.c, w: pn.w }; if (pn.hl) stroke.hl = true;
      let el = I.state.cur && S().elements.find(e => e.id === I.state.cur && e.type === 'ink');
      if (el) I.fromAbs(el, [...I.toAbs(el), stroke]);
      else { el = I.newInk([stroke], pn.hl ? 'Highlighter' : 'Ink'); S().elements.push(el); I.state.cur = el.id; }
      E.renderCanvas(); SL.commit(); E.refreshThumb(true);
    };
    addEventListener('pointermove', mv); addEventListener('pointerup', up);
  };
  function inPoly(pt, poly) { let c = false; for (let i = 0, j = poly.length - 1; i < poly.length; j = i++) { const [xi, yi] = poly[i], [xj, yj] = poly[j]; if (((yi > pt[1]) !== (yj > pt[1])) && (pt[0] < (xj - xi) * (pt[1] - yi) / (yj - yi) + xi)) c = !c; } return c; }
  function lassoSelect(pts) {
    if (pts.length < 3) return;
    const ids = S().elements.filter(e => !e.hidden).filter(e => { const c = [[e.x, e.y], [e.x + e.w, e.y], [e.x, e.y + e.h], [e.x + e.w, e.y + e.h], [e.x + e.w / 2, e.y + e.h / 2]]; return inPoly(c[4], pts) && c.filter(q => inPoly(q, pts)).length >= 3; }).flatMap(e => E.groupIds(e));
    I.setTool(null);
    E.select(ids);
    BTS.toast(ids.length ? `${new Set(ids).size} object${new Set(ids).size === 1 ? '' : 's'} selected` : 'Nothing inside the lasso', { ms: 1600 });
  }
  // Ramer–Douglas–Peucker
  function simplify(pts, eps) {
    if (pts.length < 3) return pts.map(q => [f2(q[0]), f2(q[1])]);
    const d2 = (p, a, b) => { const dx = b[0] - a[0], dy = b[1] - a[1]; const l = dx * dx + dy * dy; if (!l) return Math.hypot(p[0] - a[0], p[1] - a[1]); const t = Math.max(0, Math.min(1, ((p[0] - a[0]) * dx + (p[1] - a[1]) * dy) / l)); return Math.hypot(p[0] - a[0] - t * dx, p[1] - a[1] - t * dy); };
    const rec = (a, b, out) => { let m = -1, mi = -1; for (let i = a + 1; i < b; i++) { const d = d2(pts[i], pts[a], pts[b]); if (d > m) { m = d; mi = i; } } if (m > eps) { rec(a, mi, out); out.push(pts[mi]); rec(mi, b, out); } };
    const out = [pts[0]]; rec(0, pts.length - 1, out); out.push(pts[pts.length - 1]);
    return out.map(q => [f2(q[0]), f2(q[1])]);
  }
  I.simplify = simplify;

  /* ---------- Ink to Shape ---------- */
  // one stroke (absolute px) → a shape element, or null when it doesn't look like one
  I.recognize = (s) => {
    const p = s.p; if (p.length < 2) return null;
    let x0 = Infinity, y0 = Infinity, x1 = -Infinity, y1 = -Infinity, L = 0;
    p.forEach((q, i) => { x0 = Math.min(x0, q[0]); y0 = Math.min(y0, q[1]); x1 = Math.max(x1, q[0]); y1 = Math.max(y1, q[1]); if (i) L += Math.hypot(q[0] - p[i - 1][0], q[1] - p[i - 1][1]); });
    const w = x1 - x0, h = y1 - y0, diag = Math.hypot(w, h); if (diag < 12) return null;
    const ends = Math.hypot(p[0][0] - p[p.length - 1][0], p[0][1] - p[p.length - 1][1]);
    const line = { stroke: s.c, strokeWidth: f2(Math.max(1, s.w * .75)), fill: 'none', name: 'Ink shape' };
    if (ends / L > .85) { // straight line
      const a = p[0], b = p[p.length - 1];
      return SL.newElement('shape', Object.assign(line, { kind: 'line', x: f2(Math.min(a[0], b[0])), y: f2(Math.min(a[1], b[1])), w: f2(Math.abs(b[0] - a[0])), h: f2(Math.abs(b[1] - a[1])), flipH: (b[0] < a[0]) !== (b[1] < a[1]) }));
    }
    if (ends > Math.max(w, h) * .3) return null; // open scribble: leave it as ink
    const closed = p.concat([p[0]]);
    let v = simplify(closed, diag * .07); v.pop(); // vertices without the closing point
    // merge vertices that are close together
    v = v.filter((q, i) => i === 0 || Math.hypot(q[0] - v[i - 1][0], q[1] - v[i - 1][1]) > diag * .12);
    if (v.length > 2 && Math.hypot(v[0][0] - v[v.length - 1][0], v[0][1] - v[v.length - 1][1]) < diag * .12) v.pop();
    const base = Object.assign(line, { x: f2(x0), y: f2(y0), w: f2(w), h: f2(h), fill: 'none' });
    // how round is it: distance of points from the fitted ellipse
    const cx = x0 + w / 2, cy = y0 + h / 2; const err = p.reduce((a, q) => a + Math.abs(Math.hypot((q[0] - cx) / (w / 2 || 1), (q[1] - cy) / (h / 2 || 1)) - 1), 0) / p.length;
    if (v.length >= 6 || (err < .12 && v.length !== 3 && v.length !== 4)) return SL.newElement('shape', Object.assign(base, { kind: 'ellipse' }));
    const corner = (q, c) => Math.hypot(q[0] - c[0], q[1] - c[1]) < diag * .18;
    if (v.length === 4) {
      const cs = [[x0, y0], [x1, y0], [x1, y1], [x0, y1]], ms = [[cx, y0], [x1, cy], [cx, y1], [x0, cy]];
      if (cs.every(c => v.some(q => corner(q, c)))) return SL.newElement('shape', Object.assign(base, { kind: 'rect' }));
      if (ms.every(c => v.some(q => corner(q, c)))) return SL.newElement('shape', Object.assign(base, { kind: 'diamond' }));
    }
    if (v.length === 3) {
      const top = v.slice().sort((a, b) => a[1] - b[1])[0];
      if (Math.abs(top[0] - cx) < w * .15 && v.filter(q => Math.abs(q[1] - y1) < h * .15).length === 2) return SL.newElement('shape', Object.assign(base, { kind: 'triangle' }));
    }
    if (v.length >= 3 && v.length <= 5) return SL.newElement('shape', Object.assign(base, { kind: 'custom', path: { d: v.map((q, i) => (i ? 'L' : 'M') + f2(q[0] - x0) + ',' + f2(q[1] - y0)).join(' ') + ' Z', w: f2(w), h: f2(h) } }));
    if (err < .2) return SL.newElement('shape', Object.assign(base, { kind: 'ellipse' }));
    return null;
  };
  X.cmd['ink-to-shape'] = () => {
    const sel = E.selected().filter(e => e.type === 'ink'); const els = sel.length ? sel : S().elements.filter(e => e.type === 'ink');
    if (!els.length) return BTS.toast('Draw a shape with a pen first (Draw tab), then click Ink to Shape');
    let made = 0; const newIds = [];
    els.forEach(el => {
      const abs = I.toAbs(el); const rest = [];
      abs.forEach(s => { if (s.hl) { rest.push(s); return; } const sh = I.recognize(s); if (sh) { const at = S().elements.indexOf(el); S().elements.splice(at + 1, 0, sh); newIds.push(sh.id); made++; } else rest.push(s); });
      if (rest.length) I.fromAbs(el, rest); else S().elements = S().elements.filter(x => x !== el);
    });
    if (!made) return BTS.toast('No shapes recognised. Draw lines, rectangles, circles, triangles or diamonds with one stroke each.', { ms: 3500 });
    I.setTool(null); E.sel = newIds; SL.commit(); E.renderCanvas(); E.refreshThumb(true); E.updateRibbon();
    BTS.toast(`${made} shape${made === 1 ? '' : 's'} made from ink`);
  };

  /* ---------- ribbon ---------- */
  X.cmd['ink-select'] = () => I.setTool(null);
  X.cmd['ink-pen'] = (b) => { const i = +b.dataset.pen; if (I.state.tool === 'pen' && I.state.pen === i) return penMenu(b, i); I.state.pen = i; I.setTool('pen'); };
  X.cmd['ink-eraser'] = () => I.setTool(I.state.tool === 'eraser' ? null : 'eraser');
  X.cmd['ink-lasso'] = () => I.setTool(I.state.tool === 'lasso' ? null : 'lasso');
  X.cmd['ink-ruler'] = () => { I.state.ruler = I.state.ruler ? null : { x: SL.W(P()) / 2, y: SL.H(P()) / 2, a: 0 }; I.renderRuler(); E.updateRibbon(); };
  X.cmd['ink-pen-options'] = (b) => penMenu(b, I.state.pen);
  X.cmd['ink-replay'] = async () => {
    const els = S().elements.filter(e => e.type === 'ink'); if (!els.length) return BTS.toast('This slide has no ink');
    const paths = [...document.querySelectorAll('#slide-host .el-ink path')]; paths.forEach(p => { const l = p.getTotalLength(); p.style.strokeDasharray = l; p.style.strokeDashoffset = l; });
    for (const p of paths) { const l = p.getTotalLength(); await p.animate([{ strokeDashoffset: l }, { strokeDashoffset: 0 }], { duration: Math.min(1400, 200 + l * 2), fill: 'forwards' }).finished.catch(() => { }); }
    setTimeout(() => E.renderCanvas(), 600);
  };
  function penMenu(anchor, i) {
    const p = I.state.pens[i]; const save = () => { store.set('bts-ink-pens', I.state.pens); C.buildPens(); I.state.pen = i; I.setTool('pen'); };
    const COLS = p.hl ? ['#FFE600', '#7CFC00', '#00E5FF', '#FF69B4', '#FFA500'] : ['#1F2430', '#FFFFFF', '#E5243B', '#D9661A', '#F5B400', '#16A34A', '#2B6CE4', '#9333EA', '#8B5A2B', '#7A7F8C'];
    const W = p.hl ? [[10, 'Thin'], [18, 'Medium'], [28, 'Thick']] : [[1.5, 'Extra fine'], [3, 'Fine'], [5, 'Medium'], [8, 'Thick'], [12, 'Extra thick']];
    const el = document.createElement('div'); el.className = 'ink-pop';
    el.innerHTML = `<div class="menu-head">${p.hl ? 'Highlighter' : 'Pen'} colour</div><div class="ink-cols">${COLS.map(c => `<button data-c="${c}" class="${c.toLowerCase() === p.c.toLowerCase() ? 'on' : ''}" style="background:${c}" title="${c}"></button>`).join('')}<button data-more title="More colours">${icon('plus', 14)}</button></div>
      <div class="menu-head">Thickness</div><div class="ink-ws">${W.map(([w, n]) => `<button data-w="${w}" class="${p.w === w ? 'on' : ''}" title="${n}"><i style="height:${Math.min(16, w * (p.hl ? .55 : 1))}px;background:${p.c}"></i></button>`).join('')}</div>`;
    el.addEventListener('click', async (e) => {
      const c = e.target.closest('[data-c]'), w = e.target.closest('[data-w]'), more = e.target.closest('[data-more]');
      if (c) { p.c = c.dataset.c; save(); BTS.closePopover(); }
      if (w) { p.w = +w.dataset.w; save(); BTS.closePopover(); }
      if (more) { BTS.closePopover(); const v = await BTS.colorPicker(anchor, {}); if (v && v[0] === '#') { p.c = v; save(); } }
    });
    BTS.popover(anchor, el);
  }
  const C = { buildPens: () => {
    const host = $('#ink-pens'); if (!host) return;
    host.innerHTML = I.state.pens.map((p, i) => `<button class="rb lg ink-pen ${I.state.tool === 'pen' && I.state.pen === i ? 'on' : ''}" data-cmd="ink-pen" data-pen="${i}" title="${p.hl ? 'Highlighter' : 'Pen'} — click again for colour and thickness">${icon(p.hl ? 'highlighter' : 'pen-tool', 22)}<i class="ink-tip" style="background:${p.c}"></i><span>${p.hl ? 'Highlighter' : 'Pen ' + (i + 1)}</span></button>`).join('');
  } };
  X.ribbon.push(() => {
    if (!$('#ink-pens')) return;
    if (!$('#ink-pens').children.length) C.buildPens();
    $('#ink-pens').querySelectorAll('.ink-pen').forEach(b => b.classList.toggle('on', I.state.tool === 'pen' && I.state.pen === +b.dataset.pen));
    const t = I.state.tool;
    $('#b-ink-select')?.classList.toggle('on', !t); $('#b-ink-eraser')?.classList.toggle('on', t === 'eraser'); $('#b-ink-lasso')?.classList.toggle('on', t === 'lasso'); $('#b-ink-ruler')?.classList.toggle('on', !!I.state.ruler);
  });
  // leave drawing mode when the slide changes or another tab is used
  const prevGoto = E.goto; E.goto = (i, o) => { I.state.cur = null; prevGoto(i, o); };
  document.addEventListener('keydown', (e) => { if (e.key === 'Escape' && I.state.tool && !FX.show.on) { I.setTool(null); } }, true);
  document.addEventListener('click', (e) => { const t = e.target.closest('#ribbon-tabs [data-tab]'); if (t && t.dataset.tab !== 'draw' && I.state.tool) I.setTool(null); });

  /* ---------- export (.pptx): freeform lines ---------- */
  PPTXExport.extraEl = PPTXExport.extraEl || {};
  PPTXExport.extraEl.ink = async (slide, el, pres, post, g, name) => {
    const abs = I.toAbs(el);
    abs.forEach((s, k) => {
      let x0 = Infinity, y0 = Infinity, x1 = -Infinity, y1 = -Infinity; s.p.forEach(q => { x0 = Math.min(x0, q[0]); y0 = Math.min(y0, q[1]); x1 = Math.max(x1, q[0]); y1 = Math.max(y1, q[1]); });
      const w = Math.max(1, x1 - x0), h = Math.max(1, y1 - y0); const pts = s.p.length === 1 ? [s.p[0], [s.p[0][0] + 1, s.p[0][1]]] : s.p;
      const tmp = { kind: 'custom', w, h, path: { d: pts.map((q, i) => (i ? 'L' : 'M') + f2(q[0] - x0) + ',' + f2(q[1] - y0)).join(' '), w, h } };
      const line = { color: s.c.replace('#', '').toUpperCase(), width: f2(s.w * .75) }; if (s.hl) line.transparency = 50;
      slide.addShape('custGeom', { x: x0 / 96, y: y0 / 96, w: w / 96, h: h / 96, points: PPTXExport.pathPoints(tmp), line, objectName: k ? name + ' s' + k : name });
    });
  };

  /* ---------- slide show: keep or discard ink ---------- */
  const prevEnd = FX.onShowEnd;
  FX.onShowEnd = async (ink, show) => {
    if (prevEnd) prevEnd(ink, show);
    const list = Object.entries(ink || {}).filter(([, v]) => v && v.length);
    if (!list.length || show.kiosk) return;
    const n = list.reduce((a, [, v]) => a + v.length, 0);
    const keep = await BTS.dialog({ title: 'Keep your ink annotations?', width: 430, body: `<p style="margin:0;line-height:1.5">You drew ${n} mark${n === 1 ? '' : 's'} on ${list.length} slide${list.length === 1 ? '' : 's'} during the show. Keep them on the slides as ink you can move, recolour or erase later?</p>`, buttons: [{ label: 'Discard', value: false }, { label: 'Keep', primary: true, value: true }] });
    if (!keep) return;
    list.forEach(([idx, strokes]) => {
      const s = P().slides[+idx]; if (!s) return;
      const st = strokes.filter(x => x.pts.length).map(x => Object.assign({ p: x.pts.map(q => [q.x, q.y]), c: x.color || (x.kind === 'hl' ? '#FFE600' : '#E5243B'), w: x.w || (x.kind === 'hl' ? 22 : 4) }, x.kind === 'hl' ? { hl: true } : {}));
      st.forEach(z => { z.p = simplify(z.p, .3); });
      if (st.length) s.elements.push(I.newInk(st, 'Ink annotations'));
    });
    SL.commit(); E.renderAll(); BTS.toast('Ink annotations kept');
  };
})();
(function () {
  window.SLX.cmd['ink-recolor'] = async (b) => {
    const els = E.selected().filter(e => e.type === 'ink'); if (!els.length) return;
    const c = await BTS.colorPicker(b, {}); if (!c || c[0] !== '#') return;
    els.forEach(el => el.strokes.forEach(s => { if (!s.hl) s.c = c; })); SL.commit(); E.renderCanvas(); E.refreshThumb(true);
  };
})();

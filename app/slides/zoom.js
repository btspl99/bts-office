/* BTS Slides 1.4 — Zoom (Insert ▸ Zoom): Summary Zoom, Slide Zoom and Section Zoom.
 * el = { type:'zoom', zkind:'slide'|'section', target: slide id (the section's first slide), ret: true (return to this
 *        slide afterwards), border: true }
 * The object shows a live picture of its target. In the slide show a click zooms into the target with an animation;
 * a slide zoom comes back after that slide, a section zoom after the last slide of the section (zooming out again).
 * Summary Zoom makes a new agenda slide with one section zoom per chosen slide and starts a section at each of them.
 * .pptx: written as a picture of the target with a "go to slide" link (PowerPoint shows it as a linked picture, without
 * the zoom animation); BTS Slides turns it back into a zoom.
 */
(function () {
  const $ = (s, r = document) => r.querySelector(s);
  const esc = (s) => BTS.esc(s);
  const X = window.SLX = window.SLX || { cmd: {}, ribbon: [] };
  const Z = window.SLZoom = {};
  const P = () => SL.pres, S = () => SL.slide();
  const f2 = (n) => Math.round(n * 100) / 100;
  const idxOf = (id) => P().slides.findIndex(s => s.id === id);
  const title = (i) => X.slideTitle ? X.slideTitle(P().slides[i], i) : 'Slide ' + (i + 1);

  /* ---------- rendering ---------- */
  let depth = 0;
  SL.renderers.zoom = (d, el, pres) => {
    const s = pres.slides.find(x => x.id === el.target);
    d.classList.toggle('zoom-border', el.border !== false);
    if (!s || depth > 1) { d.innerHTML = `<div class="zoom-missing">${s ? '' : 'Slide not found'}</div>`; return; }
    depth++;
    try { const W = SL.W(pres), k = el.w / W; const t = SL.thumb(s, pres, el.w, pres.slides.indexOf(s)); t.style.height = f2(SL.H(pres) * k) + 'px'; t.classList.add('zoom-thumb'); d.appendChild(t); }
    finally { depth--; }
    if (el.zkind === 'section') { const sec = (pres.sections || []).find(x => x.start === el.target); if (sec && el.label !== false) d.insertAdjacentHTML('beforeend', `<div class="zoom-label">${esc(sec.name)}</div>`); }
  };

  /* ---------- picker ---------- */
  function pick(title, items, preset, note) {
    return BTS.dialog({
      title, width: 720,
      body: `<div class="zm-dlg">${note ? `<p class="pf-note" style="margin:0 0 10px">${note}</p>` : ''}<div class="zm-grid">${items.map((it, k) => `<label class="zm-it"><input type="checkbox" value="${k}" ${preset.includes(k) ? 'checked' : ''}><div class="zm-th">${SL.thumbHTML(P().slides[it.i], P(), 150, it.i)}</div><span><b>${it.i + 1}</b> ${esc(it.label)}</span></label>`).join('')}</div></div>`,
      buttons: [{ label: 'Cancel', value: null }, { label: 'Insert', primary: true, value: (r) => [...r.querySelectorAll('.zm-it input:checked')].map(c => items[+c.value]) }],
    });
  }
  function grid(n, area) { // boxes for n thumbnails inside area {x,y,w,h}
    const ar = SL.H(P()) / SL.W(P()); let best = null;
    for (let cols = 1; cols <= n; cols++) { const rows = Math.ceil(n / cols); const gap = 24; const w = Math.min((area.w - gap * (cols - 1)) / cols, (area.h - gap * (rows - 1) - rows * 24) / rows / ar); if (!best || w > best.w) best = { cols, rows, w, gap }; }
    const { cols, rows, w, gap } = best; const h = w * ar; const tw = cols * w + (cols - 1) * gap, th = rows * (h + 24) + (rows - 1) * gap;
    const out = []; for (let k = 0; k < n; k++) { const c = k % cols, r = Math.floor(k / cols); const inRow = Math.min(cols, n - r * cols); const rowW = inRow * w + (inRow - 1) * gap; out.push({ x: f2(area.x + (area.w - rowW) / 2 + c * (w + gap)), y: f2(area.y + (area.h - th) / 2 + r * (h + 24 + gap)), w: f2(w), h: f2(h) }); void tw; }
    return out;
  }
  const sectionEnd = (i) => { const secs = P().sections || []; let k = i + 1; while (k < P().slides.length && !secs.some(s => s.start === P().slides[k].id)) k++; return k - 1; };

  X.cmd['zoom-menu'] = (anchor) => BTS.menu(anchor, [
    { label: 'Summary Zoom…', icon: 'layout-grid', action: () => X.cmd['zoom-summary']() },
    { label: 'Section Zoom…', icon: 'rows-3', action: () => X.cmd['zoom-section']() },
    { label: 'Slide Zoom…', icon: 'zoom-in', action: () => X.cmd['zoom-slide']() },
  ]);
  X.cmd['zoom-slide'] = async () => {
    const items = P().slides.map((s, i) => ({ i, label: title(i) })).filter(x => x.i !== SL.cur);
    if (!items.length) return BTS.toast('Add more slides first');
    const r = await pick('Insert Slide Zoom', items, [], 'Choose the slides to zoom into. In the slide show, click a zoom to go to its slide; the show comes back here afterwards.'); if (!r || !r.length) return;
    insert(r.map(x => ({ zkind: 'slide', target: P().slides[x.i].id })));
  };
  X.cmd['zoom-section'] = async () => {
    const secs = (P().sections || []).map(s => ({ i: idxOf(s.start), label: s.name })).filter(x => x.i >= 0);
    if (!secs.length) return BTS.toast('This presentation has no sections. Use Home ▸ Section ▸ Add section, or Summary Zoom.', { ms: 3500 });
    const r = await pick('Insert Section Zoom', secs, [], 'Choose sections. In the slide show, a click plays the section and then returns to this slide.'); if (!r || !r.length) return;
    insert(r.map(x => ({ zkind: 'section', target: P().slides[x.i].id })));
  };
  function insert(list) {
    const W = SL.W(P()), H = SL.H(P());
    const boxes = list.length === 1 ? [{ x: W / 2 - 160, y: H / 2 - 90, w: 320, h: 180 * (H / W) * (16 / 9) }] : grid(list.length, { x: 80, y: 170, w: W - 160, h: H - 220 });
    const els = list.map((o, k) => SL.newElement('zoom', Object.assign({ ret: true, border: true, name: (o.zkind === 'section' ? 'Section Zoom ' : 'Slide Zoom ') + (idxOf(o.target) + 1) }, o, boxes[k])));
    S().elements.push(...els); E.sel = els.map(e => e.id); SL.commit(); E.renderAll();
    BTS.toast(`${els.length} zoom${els.length === 1 ? '' : 's'} added · click ${els.length === 1 ? 'it' : 'them'} in the slide show`, { ms: 2400 });
  }
  X.cmd['zoom-summary'] = async () => {
    const secs = P().sections || [];
    const items = P().slides.map((s, i) => ({ i, label: title(i) }));
    const preset = secs.length ? secs.map(s => idxOf(s.start)).filter(i => i >= 0) : items.map(x => x.i).filter(i => i > 0).slice(0, 6);
    const r = await pick('Summary Zoom', items, preset.map(i => items.findIndex(x => x.i === i)).filter(k => k >= 0), 'Choose the slides that start each part of your talk. A new summary slide is added before the first one, with a zoom for every part; each chosen slide starts a section.'); if (!r || !r.length) return;
    const chosen = r.map(x => P().slides[x.i]);
    P().sections = P().sections || [];
    chosen.forEach(s => { if (!P().sections.some(x => x.start === s.id)) P().sections.push({ start: s.id, name: SL.plainText((s.elements.find(e => e.ph === 'title') || {}).html || '').trim().slice(0, 40) || 'Section ' + (P().slides.indexOf(s) + 1) }); });
    P().sections.sort((a, b) => idxOf(a.start) - idxOf(b.start));
    const at = Math.min(...r.map(x => x.i));
    const sum = SL.newSlide(P(), 'titleOnly'); const t = sum.elements.find(e => e.ph === 'title'); if (t) t.html = '<p>Summary</p>';
    const boxes = grid(chosen.length, { x: 80, y: 170, w: SL.W(P()) - 160, h: SL.H(P()) - 200 });
    chosen.forEach((s, k) => sum.elements.push(SL.newElement('zoom', Object.assign({ zkind: 'section', target: s.id, ret: true, border: true, name: 'Summary Zoom ' + (k + 1) }, boxes[k]))));
    sum.transition = { type: 'none', dur: 700 };
    P().slides.splice(at, 0, sum);
    // the summary slide sits before the first section (in the section of whatever came before)
    SL.cur = at; E.railSel = new Set([at]); E.sel = []; SL.commit(); E.renderAll();
    BTS.toast('Summary slide added with ' + chosen.length + ' section zooms');
  };
  Z.changeTarget = async (z) => { const items = P().slides.map((s, i) => ({ i, label: title(i) })); const r = await pick('Change zoom target', items, [idxOf(z.target)], 'Tick one slide.'); if (r && r.length) { z.target = P().slides[r[r.length - 1].i].id; SL.commit(); E.renderAll(); } };
  X.cmd['zoom-options'] = () => {
    const els = E.selected().filter(e => e.type === 'zoom'); if (!els.length) return BTS.toast('Select a zoom first');
    const z = els[0];
    BTS.menu($('#ribbon [data-cmd="zoom-options"]') || { x: 300, y: 200 }, [
      { label: 'Return to zoom', checked: z.ret !== false, action: () => { els.forEach(e => e.ret = z.ret === false); SL.commit(); } },
      { label: 'Zoom border', checked: z.border !== false, action: () => { els.forEach(e => e.border = z.border === false); SL.commit(); E.renderCanvas(); } },
      { label: 'Change target slide…', icon: 'replace', action: () => Z.changeTarget(z) },
    ]);
  };

  /* ---------- slide show: zoom in, come back ---------- */
  const W = () => SL.W(P()), H = () => SL.H(P());
  const box = (r) => `translate(${r.x}px, ${r.y}px) scale(${r.w / W()}, ${r.h / H()})`;
  const ease = 'cubic-bezier(.4,0,.2,1)';
  FX.customTrans.zoomin = (container, from, to, tr) => {
    const r = tr.rect; container.appendChild(to); to.style.transformOrigin = '0 0'; from.style.transformOrigin = '0 0';
    const k = W() / r.w; const out = `translate(${-r.x * k}px, ${-r.y * k}px) scale(${k})`;
    return Promise.all([FX.anim(to, [{ transform: box(r) }, { transform: 'none' }], tr.dur || 900, ease), FX.anim(from, [{ transform: 'none', opacity: 1 }, { transform: out, opacity: 0 }], tr.dur || 900, ease)])
      .then(() => { from.remove(); to.style.transform = ''; to.style.transformOrigin = ''; });
  };
  FX.customTrans.zoomout = (container, from, to, tr) => {
    const r = tr.rect; container.insertBefore(to, from); to.style.transformOrigin = '0 0'; from.style.transformOrigin = '0 0';
    const k = W() / r.w; const big = `translate(${-r.x * k}px, ${-r.y * k}px) scale(${k})`;
    return Promise.all([FX.anim(from, [{ transform: 'none' }, { transform: box(r), opacity: .9 }], tr.dur || 900, ease), FX.anim(to, [{ transform: big, opacity: 0 }, { transform: 'none', opacity: 1 }], tr.dur || 900, ease)])
      .then(() => { from.remove(); to.style.transform = ''; to.style.transformOrigin = ''; });
  };
  const prevClick = FX.onShowClick;
  FX.onShowClick = (e, show) => {
    if (prevClick && prevClick(e, show)) return true;
    const n = e.target.closest('.show-slide > .el-zoom'); if (!n) return false;
    const el = P().slides[show.idx]?.elements.find(x => x.id === n.dataset.id); if (!el) return false;
    const ti = idxOf(el.target); if (ti < 0) return true;
    const until = el.zkind === 'section' ? sectionEnd(ti) : ti;
    if (el.ret !== false) show.retStack.push({ kind: 'zoom', idx: show.idx, until, rect: { x: el.x, y: el.y, w: el.w, h: el.h }, order: show.order });
    if (!show.order.includes(ti)) show.order = show.order.concat([]); // keep order; hidden targets still play
    FX.jump(ti, { tr: { type: 'zoomin', rect: { x: el.x, y: el.y, w: el.w, h: el.h }, dur: 900 } });
    return true;
  };
  const prevNext = FX.beforeNext;
  FX.beforeNext = (show) => {
    if (prevNext && prevNext(show)) return true;
    const top = show.retStack[show.retStack.length - 1];
    if (top && top.kind === 'zoom' && show.idx === top.until) { show.retStack.pop(); show.order = top.order; FX.jump(top.idx, { tr: { type: 'zoomout', rect: top.rect, dur: 800 }, built: true }); return true; }
    return false;
  };

  /* ---------- .pptx export: picture of the target + slide link (added by SLLinks) ---------- */
  PPTXExport.extraEl.zoom = async (slide, el, pres, post, g, name) => {
    const i = pres.slides.findIndex(s => s.id === el.target); if (i < 0) return;
    post.zoomPics = post.zoomPics || {};
    if (!post.zoomPics[i] && X.renderPNGs) { const pngs = await X.renderPNGs([i], 960).catch(() => null); if (pngs && pngs[0]) post.zoomPics[i] = await BTS.bytesToDataURL(pngs[0], 'image/png'); }
    const data = post.zoomPics[i]; if (!data) return;
    const o = Object.assign({}, g, { data, objectName: name, altText: (el.zkind === 'section' ? 'Section zoom: ' : 'Slide zoom: ') + title(i) });
    if (el.border !== false) o.line = { color: 'BFBFBF', width: .75 };
    slide.addImage(o);
  };
  // import: a picture BTS wrote for a zoom (name "Slide Zoom …"/"Section Zoom …"/"Summary Zoom …" + slide link) → zoom again
  const prevResolve = SLLinks.resolveImported;
  SLLinks.resolveImported = (out, slidePaths, showIds) => {
    prevResolve(out, slidePaths, showIds);
    out.slides.forEach(s => s.elements.forEach((el, k) => {
      if (el.type !== 'image' || !el.link || el.link.type !== 'slide') return;
      const nm = el.name || el._oname || '';
      const m = /^(Slide|Section|Summary) Zoom/.exec(nm) || (/^(Slide|Section) zoom: /.exec(el.alt || '') ? [0, /^Section/.test(el.alt) ? 'Section' : 'Slide'] : null);
      if (!m) return;
      s.elements[k] = SL.newElement('zoom', { x: el.x, y: el.y, w: el.w, h: el.h, zkind: m[1] === 'Slide' ? 'slide' : 'section', target: el.link.slide, ret: true, border: true, name: nm.replace(/ ?O\d+$/, '') || 'Zoom', _oname: el._oname });
    }));
  };
})();
/* contextual Zoom tab */
(function () {
  const X = window.SLX; const $ = (s) => document.querySelector(s);
  const sel = () => E.selected().filter(e => e.type === 'zoom');
  X.cmd['zoom-ret'] = (el) => { sel().forEach(z => z.ret = el.checked); SL.commit(); };
  X.cmd['zoom-border'] = (el) => { sel().forEach(z => z.border = el.checked); SL.commit(); E.renderCanvas(); E.refreshThumb(true); };
  X.cmd['zoom-change'] = () => { const z = sel()[0]; if (z) SLZoom.changeTarget(z); };
  X.ribbon.push(() => { const z = sel()[0]; if (!z) return; const r = $('#zoom-ret'), b = $('#zoom-border'); if (r) r.checked = z.ret !== false; if (b) b.checked = z.border !== false; });
})();

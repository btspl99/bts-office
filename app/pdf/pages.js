/* BTS PDF — Crop pages (drag a box, or remove white margins; apply to this/all/odd/even pages) and
 * Resize pages (A4, Letter… scaling the content to fit or centring it). Crop sets the PDF CropBox, so nothing is
 * thrown away and it can be undone; resize rewrites the page boxes and scales content + links + form boxes. */
import { S, $, $$, esc, clamp } from './state.js';
import { editableDoc, commit, frame, mapAnn, pagesField, wirePagesField, readPages, readSettings, writeSettings, renderToCanvas } from './doctools.js';

const MM = 72 / 25.4;

/* ======================= crop ======================= */
let C = null;   // crop session

export async function cropTool() {
  if (!S.doc || C) return;
  const p = S.pages[S.cur];
  const vp1 = p.proxy.getViewport({ scale: 1, rotation: p.proxy.rotate });
  const root = document.createElement('div'); root.id = 'cropper'; root.tabIndex = 0;
  root.innerHTML = `
    <header class="org-bar">
      <div class="org-title"><b>Crop pages</b><span class="org-count">Drag the box or its handles · page ${S.cur + 1} of ${S.pages.length}</span></div>
      <div class="org-tools">
        <button class="rb md" data-c="auto" data-icon="scan" title="Shrink the box to the content, removing white margins">Remove white margins</button>
        <button class="rb md" data-c="reset" data-icon="maximize" title="Select the whole page">Whole page</button>
        <span class="org-sep"></span>
        <label class="crop-m">Top <input class="rinput" data-m="t" type="number" min="0" step="1"></label>
        <label class="crop-m">Bottom <input class="rinput" data-m="b" type="number" min="0" step="1"></label>
        <label class="crop-m">Left <input class="rinput" data-m="l" type="number" min="0" step="1"></label>
        <label class="crop-m">Right <input class="rinput" data-m="r" type="number" min="0" step="1"></label>
        <span class="crop-unit">mm</span>
        <span class="org-sep"></span>
        ${pagesField('crop-pages', { kinds: ['current', 'all', 'odd', 'even', 'range'], value: 'current', label: 'Apply to' })}
      </div>
      <div class="org-end"><button class="btn" data-c="cancel">Cancel</button><button class="btn primary" data-c="apply">Crop</button></div>
    </header>
    <div class="crop-stage"><div class="crop-page"><div class="crop-shade"></div><div class="crop-box" tabindex="0" aria-label="Crop area">${['nw', 'n', 'ne', 'e', 'se', 's', 'sw', 'w'].map(h => `<i data-h="${h}"></i>`).join('')}</div></div></div>`;
  $('#viewer-wrap').appendChild(root);
  root.querySelectorAll('[data-icon]').forEach(el => { el.insertAdjacentHTML('afterbegin', icon(el.dataset.icon, 16)); el.removeAttribute('data-icon'); });
  wirePagesField(root, 'crop-pages');
  const stage = $('.crop-stage', root), pageEl = $('.crop-page', root), boxEl = $('.crop-box', root);
  const avail = stage.getBoundingClientRect();
  const k = Math.min((avail.width - 60) / vp1.width, (avail.height - 50) / vp1.height);
  pageEl.style.width = vp1.width * k + 'px'; pageEl.style.height = vp1.height * k + 'px';
  const { canvas } = await renderToCanvas(p.proxy, 72 * k * Math.min(2, devicePixelRatio || 1) * 1.0, { intent: 'display' });
  canvas.className = 'crop-canvas'; pageEl.prepend(canvas);
  C = { root, k, W: vp1.width, H: vp1.height, box: [0, 0, vp1.width, vp1.height], canvas };   // box in display points [l,t,r,b]
  const draw = () => {
    const [l, t, r, b] = C.box;
    Object.assign(boxEl.style, { left: l * k + 'px', top: t * k + 'px', width: (r - l) * k + 'px', height: (b - t) * k + 'px' });
    const set = (m, v) => { const i = $(`[data-m="${m}"]`, root); if (document.activeElement !== i) i.value = (v / MM).toFixed(1).replace(/\.0$/, ''); };
    set('t', t); set('l', l); set('r', C.W - r); set('b', C.H - b);
  };
  C.draw = draw;
  autoBox(); draw();
  root.addEventListener('input', e => {
    const m = e.target.dataset?.m; if (!m) return;
    const v = Math.max(0, (+e.target.value || 0) * MM); const b = C.box;
    if (m === 't') b[1] = Math.min(v, b[3] - 10); if (m === 'l') b[0] = Math.min(v, b[2] - 10);
    if (m === 'r') b[2] = Math.max(C.W - v, b[0] + 10); if (m === 'b') b[3] = Math.max(C.H - v, b[1] + 10);
    draw();
  });
  // dragging
  pageEl.addEventListener('pointerdown', e => {
    e.preventDefault();
    const h = e.target.dataset?.h || (e.target === boxEl ? 'move' : 'new');
    const r0 = pageEl.getBoundingClientRect();
    const pt = (ev) => [clamp((ev.clientX - r0.left) / k, 0, C.W), clamp((ev.clientY - r0.top) / k, 0, C.H)];
    const start = pt(e), b0 = C.box.slice();
    pageEl.setPointerCapture(e.pointerId);
    const mv = (ev) => {
      const [x, y] = pt(ev); const dx = x - start[0], dy = y - start[1]; const b = C.box;
      if (h === 'new') { C.box = [Math.min(start[0], x), Math.min(start[1], y), Math.max(start[0], x), Math.max(start[1], y)]; }
      else if (h === 'move') { const w = b0[2] - b0[0], hh = b0[3] - b0[1]; const l = clamp(b0[0] + dx, 0, C.W - w), t = clamp(b0[1] + dy, 0, C.H - hh); C.box = [l, t, l + w, t + hh]; }
      else {
        if (h.includes('w')) b[0] = clamp(b0[0] + dx, 0, b[2] - 10);
        if (h.includes('e')) b[2] = clamp(b0[2] + dx, b[0] + 10, C.W);
        if (h.includes('n')) b[1] = clamp(b0[1] + dy, 0, b[3] - 10);
        if (h.includes('s')) b[3] = clamp(b0[3] + dy, b[1] + 10, C.H);
      }
      draw();
    };
    const up = () => { pageEl.removeEventListener('pointermove', mv); pageEl.removeEventListener('pointerup', up); if (C.box[2] - C.box[0] < 10 || C.box[3] - C.box[1] < 10) { C.box = b0; draw(); } };
    pageEl.addEventListener('pointermove', mv); pageEl.addEventListener('pointerup', up);
  });
  root.addEventListener('click', async e => {
    const c = e.target.closest('[data-c]')?.dataset.c; if (!c) return;
    if (c === 'cancel') return closeCrop();
    if (c === 'reset') { C.box = [0, 0, C.W, C.H]; draw(); }
    if (c === 'auto') { autoBox(true); draw(); }
    if (c === 'apply') {
      let pages; try { pages = readPages(root, 'crop-pages'); } catch (er) { return BTS.toast(er.message, { error: true }); }
      const [l, t, r, b] = C.box; const margins = { l, t, r: C.W - r, b: C.H - b };
      closeCrop();
      await applyCrop(pages, margins).catch(er => BTS.toast(er.message || String(er), { error: true }));
    }
  });
  root.addEventListener('keydown', e => { if (e.key === 'Escape') { e.preventDefault(); e.stopPropagation(); closeCrop(); } if (e.key === 'Enter' && !e.target.matches('input,select')) $('[data-c="apply"]', root).click(); });
  root.focus();
}
function autoBox(toast) {
  const c = C.canvas, ctx = c.getContext('2d'); const { width: w, height: h } = c;
  const d = ctx.getImageData(0, 0, w, h).data;
  let x0 = w, y0 = h, x1 = -1, y1 = -1;
  for (let y = 0; y < h; y += 1) for (let x = 0; x < w; x += 1) {
    const i = (y * w + x) * 4; if (d[i] < 247 || d[i + 1] < 247 || d[i + 2] < 247) { if (x < x0) x0 = x; if (x > x1) x1 = x; if (y < y0) y0 = y; if (y > y1) y1 = y; }
  }
  if (x1 < 0) { C.box = [0, 0, C.W, C.H]; if (toast) BTS.toast('This page looks empty'); return; }
  const sx = C.W / w, sy = C.H / h, pad = 6;
  C.box = [Math.max(0, x0 * sx - pad), Math.max(0, y0 * sy - pad), Math.min(C.W, (x1 + 1) * sx + pad), Math.min(C.H, (y1 + 1) * sy + pad)];
}
function closeCrop() { if (!C) return; C.canvas.width = C.canvas.height = 0; C.root.remove(); C = null; $('#viewer').focus({ preventScroll: true }); }

/** Crop pages by margins measured (in points) from the edges of each page as shown. */
export async function applyCrop(pages, m) {
  const { doc, L } = await editableDoc();
  const all = doc.getPages(); let n = 0;
  for (const i of pages) {
    const page = all[i]; const F = frame(page);
    if (m.l + m.r >= F.W - 4 || m.t + m.b >= F.H - 4) continue;
    const a = F.toUser(m.l, m.t), b = F.toUser(F.W - m.r, F.H - m.b);
    const x = Math.min(a[0], b[0]), y = Math.min(a[1], b[1]);
    page.setCropBox(x, y, Math.abs(a[0] - b[0]), Math.abs(a[1] - b[1]));
    n++;
  }
  if (!n) throw new Error('The crop box is larger than the chosen pages');
  await commit(await doc.save({ useObjectStreams: false }), `Cropped ${n} page${n === 1 ? '' : 's'} · Ctrl+Z to undo`);
}

/* ======================= resize ======================= */
const SIZES = { a4: [210, 297, 'A4'], a3: [297, 420, 'A3'], a5: [148, 210, 'A5'], letter: [215.9, 279.4, 'Letter'], legal: [215.9, 355.6, 'Legal'] };

export async function resizeDialog() {
  if (!S.doc) return;
  const s = readSettings('resize', { size: 'a4', orient: 'match', mode: 'fit', cw: 210, ch: 297 });
  const v = await BTS.dialog({
    title: 'Resize pages', width: 500,
    body: `<p class="dlg-p">Change the paper size, for example to print a Letter PDF on A4.</p>
      <div class="stp-row">
        <div class="field grow"><label for="rs-size">Paper size</label><select id="rs-size" class="rsel">${Object.entries(SIZES).map(([k, [w, h, n]]) => `<option value="${k}">${n} (${w} × ${h} mm)</option>`).join('')}<option value="custom">Custom…</option></select></div>
        <div class="field grow"><label for="rs-or">Orientation</label><select id="rs-or" class="rsel"><option value="match">Same as each page</option><option value="portrait">Portrait</option><option value="landscape">Landscape</option></select></div>
      </div>
      <div class="stp-row rs-custom"><div class="field sm"><label>Width (mm)</label><input id="rs-cw" class="rinput" type="number" min="20" max="5000" value="${s.cw}"></div><div class="field sm"><label>Height (mm)</label><input id="rs-ch" class="rinput" type="number" min="20" max="5000" value="${s.ch}"></div></div>
      <div class="opt-list">
        <label class="opt"><input type="radio" name="rs-m" value="fit"><span><b>Scale content to fit</b><small>Makes the page content bigger or smaller to fill the new paper.</small></span></label>
        <label class="opt"><input type="radio" name="rs-m" value="center"><span><b>Keep content size</b><small>Puts the content in the middle of the new paper without scaling it.</small></span></label>
      </div>
      ${pagesField('rs-pages')}`,
    onOpen: (r) => {
      $('#rs-size', r).value = s.size; $('#rs-or', r).value = s.orient; r.querySelector(`input[value="${s.mode}"]`).checked = true;
      const sync = () => { $('.rs-custom', r).hidden = $('#rs-size', r).value !== 'custom'; };
      $('#rs-size', r).addEventListener('change', sync); sync(); wirePagesField(r, 'rs-pages');
    },
    buttons: [{ label: 'Cancel', value: null }, { label: 'Resize', primary: true, value: (r) => { try { return { size: $('#rs-size', r).value, orient: $('#rs-or', r).value, mode: r.querySelector('input[name="rs-m"]:checked').value, cw: +$('#rs-cw', r).value, ch: +$('#rs-ch', r).value, pages: readPages(r, 'rs-pages') }; } catch (e) { BTS.toast(e.message, { error: true }); return null; } } }],
  });
  if (!v) return;
  const { pages, ...keep } = v; writeSettings('resize', keep);
  const [wmm, hmm] = v.size === 'custom' ? [v.cw, v.ch] : SIZES[v.size];
  await resizePages(pages, { w: wmm * MM, h: hmm * MM, orient: v.orient, fit: v.mode === 'fit' });
}

export async function resizePages(pages, { w, h, orient = 'match', fit = true }) {
  const { doc, L } = await editableDoc();
  const all = doc.getPages(); const maps = new Map();
  for (const i of pages) {
    const page = all[i]; const F = frame(page);
    const land = orient === 'landscape' || (orient === 'match' && F.W > F.H);
    const Tw = land ? Math.max(w, h) : Math.min(w, h), Th = land ? Math.min(w, h) : Math.max(w, h);   // as shown
    const k = fit ? Math.min(Tw / F.W, Th / F.H) : 1;
    const sideways = F.rot === 90 || F.rot === 270;
    const [x0, y0, x1, y1] = F.box; const uw = x1 - x0, uh = y1 - y0;
    const tw = sideways ? Th : Tw, th = sideways ? Tw : Th;                                              // in user space
    const ox = (tw - uw * k) / 2, oy = (th - uh * k) / 2;
    const map = ([x, y]) => [(x - x0) * k + ox, (y - y0) * k + oy];
    page.translateContent(-x0, -y0); page.scaleContent(k, k); page.translateContent(ox, oy);
    // links and form boxes move with the content
    const annots = page.node.Annots();
    if (annots) for (let j = 0; j < annots.size(); j++) {
      const a = annots.lookupMaybe(j, L.PDFDict); const r = a?.lookupMaybe(L.PDFName.of('Rect'), L.PDFArray); if (!r) continue;
      const [ax, ay, bx, by] = r.asArray().map(n => n.asNumber());
      const p = map([ax, ay]), q = map([bx, by]);
      a.set(L.PDFName.of('Rect'), doc.context.obj([p[0], p[1], q[0], q[1]]));
      a.delete(L.PDFName.of('QuadPoints'));
    }
    page.setMediaBox(0, 0, tw, th); page.setCropBox(0, 0, tw, th);
    for (const b of ['TrimBox', 'BleedBox', 'ArtBox']) page.node.delete(L.PDFName.of(b));
    maps.set(i, map);
  }
  await commit(await doc.save({ useObjectStreams: false }), `Resized ${pages.length} page${pages.length === 1 ? '' : 's'}`, { annMap: (a) => maps.has(a.p) ? mapAnn(a, maps.get(a.p)) : a });
}

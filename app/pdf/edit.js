/* BTS PDF — Edit PDF: change existing text, move / resize / delete existing pictures, add new text.
 * Text: pdf.js text items are grouped into lines ("runs"); clicking one opens an editor in a close-matching font.
 *   On Done the old run is covered with a box of the background colour sampled under it, and the new text is written
 *   with an embedded font (standard 14 when it fits, bundled TrueType otherwise — Devanagari included). This is an
 *   overlay: the original text is hidden, not deleted (use Redact to really remove text). The UI says so.
 * Pictures: when a picture can be identified in the page resources it is truly moved / resized / removed (its XObject
 *   is wrapped in a form with a new matrix, or replaced by an empty form); otherwise it is covered and redrawn. */
import { S, $, $$, esc, clamp, clientToPdf, pdfjsLib, APP } from './state.js';
import * as V from './viewer.js';
import { editableDoc, commit, garbageCollect, rgbHex, hex01, renderToCanvas, canvasBytes } from './doctools.js';
import { textWriter, matchFamily, FAMILY_NAMES, cssFamily } from './fonts.js';
import { itemBox } from './textgeo.js';

const E = { on: false, pages: new Map(), changes: new Map(), undo: [], sel: null, adding: false };
export const active = () => E.on;
export const hasChanges = () => E.changes.size > 0;
const mul = (m, n) => pdfjsLib.Util.transform(m, n);
const inv = ([a, b, c, d, e, f]) => { const det = a * d - b * c; return [d / det, -b / det, -c / det, a / det, (c * f - d * e) / det, (b * e - a * f) / det]; };
const apply = (m, [x, y]) => [m[0] * x + m[2] * y + m[4], m[1] * x + m[3] * y + m[5]];

/* ======================= analysing a page ======================= */
async function analyse(p) {
  if (E.pages.has(p.i)) return E.pages.get(p.i);
  const job = (async () => {
    const page = p.proxy;
    const ops = await page.getOperatorList();   // also loads fonts so their names are known
    const tc = await V.getText(p.i);
    // ---- text runs (lines of same font & size on one baseline) ----
    const runs = []; let cur = null;
    const fontOf = (fn) => { try { return page.commonObjs.get(fn)?.name || ''; } catch { return ''; } };
    for (const it of tc.items) {
      if (!it.str) { if (it.hasEOL) cur = null; continue; }
      const [a, b, c, d, x, y] = it.transform;
      const size = Math.hypot(c, d);
      const horizontal = Math.abs(b) < 0.01 * Math.abs(a) && Math.abs(c) < 0.01 * Math.abs(d) && a > 0 && d > 0;
      const box = itemBox(it, 0, it.str.length, it.str.length);
      const fits = cur && horizontal && cur.horizontal && cur.fontName === it.fontName && Math.abs(cur.size - size) < 0.5 && Math.abs(cur.y - y) < size * 0.3
        && x >= cur.box[2] - size * 0.3 && x <= cur.box[2] + size * 1.2;
      if (fits) {
        const gap = x - cur.box[2];
        if (gap > size * 0.15 && !/\s$/.test(cur.str) && !/^[\s\u0900-\u0903\u093A-\u094F\u0951-\u0957\u0962\u0963]/.test(it.str)) cur.str += ' ';
        cur.str += it.str; cur.box = [Math.min(cur.box[0], box[0]), Math.min(cur.box[1], box[1]), Math.max(cur.box[2], box[2]), Math.max(cur.box[3], box[3])];
      } else {
        if (!it.str.trim()) { cur = null; continue; }
        const st = tc.styles[it.fontName];
        cur = { id: `t${p.i}_${runs.length}`, p: p.i, kind: 'text', str: it.str, x, y, size, horizontal, fontName: it.fontName, pdfFont: fontOf(it.fontName), generic: st?.fontFamily, box };
        runs.push(cur);
      }
      if (it.hasEOL) cur = null;
    }
    for (const r of runs) {
      r.str = r.str.replace(/\s+$/, ''); Object.assign(r, matchFamily(r.pdfFont, r.str, r.generic));
      if (/[\u0900-\u097F]/.test(r.str)) { r.box[1] = Math.min(r.box[1], r.y - r.size * 0.42); r.box[3] = Math.max(r.box[3], r.y + r.size * 1.18); }   // matras reach further
    }
    // ---- pictures ----
    const O = pdfjsLib.OPS; const imgs = []; const count = new Map();
    let ctm = [1, 0, 0, 1, 0, 0]; const stack = []; let depth = 0;
    for (let k = 0; k < ops.fnArray.length; k++) {
      const fn = ops.fnArray[k], args = ops.argsArray[k];
      if (fn === O.save) stack.push(ctm);
      else if (fn === O.restore) ctm = stack.pop() || [1, 0, 0, 1, 0, 0];
      else if (fn === O.transform) ctm = mul(ctm, args);
      else if (fn === O.paintFormXObjectBegin) { stack.push(ctm); depth++; if (args?.[0]) ctm = mul(ctm, args[0]); }
      else if (fn === O.paintFormXObjectEnd) { ctm = stack.pop() || ctm; depth--; }
      else if (fn === O.paintImageXObject || fn === O.paintInlineImageXObject) {
        const corners = [[0, 0], [1, 0], [0, 1], [1, 1]].map(q => apply(ctm, q));
        const xs = corners.map(q => q[0]), ys = corners.map(q => q[1]);
        const box = [Math.min(...xs), Math.min(...ys), Math.max(...xs), Math.max(...ys)];
        const inline = fn === O.paintInlineImageXObject;
        const objId = inline ? null : args[0];
        if (objId) count.set(objId, (count.get(objId) || 0) + 1);
        if ((box[2] - box[0]) > 6 && (box[3] - box[1]) > 6) imgs.push({ id: `i${p.i}_${imgs.length}`, p: p.i, kind: 'image', box, ctm: ctm.slice(), objId, inline, depth, pw: inline ? 0 : args[1], ph: inline ? 0 : args[2] });
      }
    }
    imgs.forEach(im => { im.once = im.objId && count.get(im.objId) === 1 && im.depth === 0; });
    return { runs, imgs };
  })();
  E.pages.set(p.i, job);
  return job;
}

/* ======================= colours from the rendered page ======================= */
function sample(p, box) {
  const c = p.canvas; if (!c) return { bg: [255, 255, 255], fg: [0, 0, 0] };
  const kx = c.width / p.vp1.width, ky = c.height / p.vp1.height;
  const a = p.vp1.convertToViewportPoint(box[0], box[1]), b = p.vp1.convertToViewportPoint(box[2], box[3]);
  const x0 = Math.max(0, Math.floor(Math.min(a[0], b[0]) * kx) - 3), y0 = Math.max(0, Math.floor(Math.min(a[1], b[1]) * ky) - 3);
  const x1 = Math.min(c.width - 1, Math.ceil(Math.max(a[0], b[0]) * kx) + 3), y1 = Math.min(c.height - 1, Math.ceil(Math.max(a[1], b[1]) * ky) + 3);
  const w = x1 - x0 + 1, h = y1 - y0 + 1; if (w < 3 || h < 3) return { bg: [255, 255, 255], fg: [0, 0, 0] };
  const d = c.getContext('2d', { willReadFrequently: true }).getImageData(x0, y0, w, h).data;
  const px = (x, y) => { const i = (y * w + x) * 4; return [d[i], d[i + 1], d[i + 2]]; };
  const ring = [];
  for (let x = 0; x < w; x++) { ring.push(px(x, 0), px(x, h - 1)); }
  for (let y = 0; y < h; y++) { ring.push(px(0, y), px(w - 1, y)); }
  const med = (k) => ring.map(q => q[k]).sort((m, n) => m - n)[ring.length >> 1];
  const bg = [med(0), med(1), med(2)];
  let best = [], maxd = 0;
  for (let y = 3; y < h - 3; y++) for (let x = 3; x < w - 3; x++) { const q = px(x, y); const dd = Math.abs(q[0] - bg[0]) + Math.abs(q[1] - bg[1]) + Math.abs(q[2] - bg[2]); if (dd > maxd) maxd = dd; best.push([dd, q]); }
  let fg = [0, 0, 0];
  if (maxd > 60) { const sel = best.filter(([dd]) => dd > maxd * 0.75).map(([, q]) => q); fg = [0, 1, 2].map(k => sel.reduce((s, q) => s + q[k], 0) / sel.length); }
  return { bg, fg };
}

/** Widen a text box to the ink actually drawn on the rendered page (pdf.js widths can be short for shaped scripts). */
function inkBox(p, box, bg, size) {
  const c = p.canvas; if (!c) return box;
  const kx = c.width / p.vp1.width, ky = c.height / p.vp1.height;
  const a = p.vp1.convertToViewportPoint(box[0], box[1]), b = p.vp1.convertToViewportPoint(box[2], box[3]);
  if (Math.abs(a[1] - b[1]) < 1 || p.vp1.rotation % 180) return box;
  const reach = size * 2.5 * kx, gapMax = size * 0.45 * kx;
  const y0 = Math.max(0, Math.floor(Math.min(a[1], b[1]) * ky)), y1 = Math.min(c.height, Math.ceil(Math.max(a[1], b[1]) * ky));
  const xl = Math.min(a[0], b[0]) * kx, xr = Math.max(a[0], b[0]) * kx;
  const X0 = Math.max(0, Math.floor(xl - reach)), X1 = Math.min(c.width, Math.ceil(xr + reach));
  if (X1 - X0 < 2 || y1 - y0 < 2) return box;
  const d = c.getContext('2d').getImageData(X0, y0, X1 - X0, y1 - y0).data, w = X1 - X0;
  const ink = (x) => { for (let y = 0; y < y1 - y0; y++) { const i = (y * w + x - X0) * 4; if (Math.abs(d[i] - bg[0]) + Math.abs(d[i + 1] - bg[1]) + Math.abs(d[i + 2] - bg[2]) > 90) return true; } return false; };
  let right = xr, gap = 0; for (let x = Math.ceil(xr); x < X1; x++) { if (ink(x)) { right = x + 1; gap = 0; } else if (++gap > gapMax) break; }
  let left = xl; gap = 0; for (let x = Math.floor(xl) - 1; x >= X0; x--) { if (ink(x)) { left = x; gap = 0; } else if (++gap > gapMax) break; }
  const L = p.vp1.convertToPdfPoint(left / kx, 0)[0], R = p.vp1.convertToPdfPoint(right / kx, 0)[0];
  return [Math.min(box[0], L, R), box[1], Math.max(box[2], L, R), box[3]];
}

/* ======================= overlay ======================= */
const pct = (p, box) => {
  const a = p.vp1.convertToViewportPoint(box[0], box[1]), b = p.vp1.convertToViewportPoint(box[2], box[3]);
  return { l: Math.min(a[0], b[0]) / p.vp1.width * 100, t: Math.min(a[1], b[1]) / p.vp1.height * 100, w: Math.abs(a[0] - b[0]) / p.vp1.width * 100, h: Math.abs(a[1] - b[1]) / p.vp1.height * 100 };
};
const posStyle = (q) => `left:${q.l}%;top:${q.t}%;width:${q.w}%;height:${q.h}%`;
const cssColor = (c) => `rgb(${c.map(Math.round).join(',')})`;

async function buildLayer(p) {
  if (!E.on) return;
  const { runs, imgs } = await analyse(p);
  if (!E.on) return;
  let l = $('.edLayer', p.el);
  if (!l) { l = document.createElement('div'); l.className = 'edLayer'; p.el.appendChild(l); }
  let html = '';
  for (const im of imgs) {
    const ch = E.changes.get(im.id);
    if (ch) {
      html += `<div class="ed-cover" style="${posStyle(pct(p, im.box))};background:${cssColor(ch.bg)}"></div>`;
      if (!ch.deleted) html += `<div class="ed-img moved ${E.sel === im.id ? 'sel' : ''}" data-id="${im.id}" style="${posStyle(pct(p, ch.box))}"><img src="${ch.url}" alt="">${E.sel === im.id ? handles() : ''}</div>`;
    } else html += `<div class="ed-img ${E.sel === im.id ? 'sel' : ''}" data-id="${im.id}" style="${posStyle(pct(p, im.box))}" title="Picture — drag to move, drag a corner to resize, Delete to remove">${E.sel === im.id ? handles() : ''}</div>`;
  }
  for (const r of runs) {
    if (!r.horizontal) continue;
    const ch = E.changes.get(r.id);
    if (ch) html += runPreview(p, r, ch);
    else html += `<div class="ed-run" data-id="${r.id}" style="${posStyle(pct(p, r.box))}" title="Click to edit this text"></div>`;
  }
  for (const ch of E.changes.values()) if (ch.kind === 'new' && ch.p === p.i) html += runPreview(p, ch, ch);
  l.innerHTML = html;
  if (ed && ed.p.i === p.i) {   // an editor opened while this layer was being rebuilt: keep it
    $$(`[data-id="${ed.run.id}"]`, l).forEach(n => n.style.visibility = 'hidden');
    if (ed.cover) l.insertAdjacentHTML('beforeend', ed.cover);
    l.appendChild(ed.el);
  }
}
const handles = () => ['nw', 'ne', 'se', 'sw'].map(h => `<i class="ed-h" data-h="${h}"></i>`).join('');
function runPreview(p, r, ch) {
  const cover = r.kind === 'new' ? '' : `<div class="ed-cover" style="${posStyle(pct(p, pad(r.box, 0.6)))};background:${cssColor(ch.bg)}"></div>`;
  if (ch.deleted) return cover;
  const [vx, vy] = p.vp1.convertToViewportPoint(ch.x, ch.y);
  const st = `left:${vx / p.vp1.width * 100}%;top:${vy / p.vp1.height * 100}%;font-family:${esc(cssFamily(ch.family))};font-weight:${ch.bold ? 700 : 400};font-style:${ch.italic ? 'italic' : 'normal'};color:${ch.color};font-size:calc(var(--scale-factor) * ${ch.size}px)`;
  return `${cover}<div class="ed-text" data-id="${r.id}" style="${st}" title="Click to edit">${esc(ch.text)}</div>`;
}
const pad = (b, k) => [b[0] - k, b[1] - k, b[2] + k, b[3] + k];
export function renderAll() { if (!E.on) return; for (const p of S.pages) if (p.canvas) buildLayer(p).catch(e => console.warn(e)); }
V.hooks.pageRendered.push(p => { if (E.on) buildLayer(p).catch(e => console.warn(e)); });
V.hooks.layout.push(() => { if (E.on) { closeEditor(); renderAll(); } });

/* ======================= banner ======================= */
function banner() {
  let bar = $('#ed-bar');
  if (!E.on) { bar?.remove(); return; }
  if (!bar) {
    bar = document.createElement('div'); bar.id = 'ed-bar'; bar.className = 'tool-banner';
    bar.innerHTML = `<span class="tb-ic">${icon('pencil-line', 18)}</span><span class="tb-msg"><b>Edit PDF</b> · click text or a picture to change it <span class="tb-note" title="The old text stays in the file underneath and is covered by a box of the background colour. To really remove text, use Redact.">· edits are drawn over the original ⓘ</span></span>
      <button class="btn sm" data-ed="add">${icon('type', 15)} Add text</button>
      <button class="btn sm" data-ed="undo" title="Undo the last edit (Ctrl+Z)">${icon('undo-2', 15)}</button>
      <button class="btn sm" data-ed="cancel">Cancel</button>
      <button class="btn sm primary" data-ed="done">${icon('check', 15)} Done</button>`;
    bar.addEventListener('click', e => {
      const k = e.target.closest('[data-ed]')?.dataset.ed; if (!k) return;
      if (k === 'add') { E.adding = !E.adding; e.target.closest('button').classList.toggle('on', E.adding); document.body.classList.toggle('ed-adding', E.adding); if (E.adding) BTS.toast('Click on the page where the new text should go'); }
      if (k === 'undo') undo();
      if (k === 'cancel') stop(false);
      if (k === 'done') stop(true);
    });
    $('#viewer-wrap').appendChild(bar);
  }
  $('[data-ed="undo"]', bar).disabled = !E.undo.length;
}

/* ======================= entering / leaving ======================= */
export function start() {
  if (!S.doc || E.on) return;
  E.on = true; E.changes.clear(); E.undo = []; E.sel = null; E.pages.clear();
  document.body.classList.add('editing');
  banner(); renderAll();
}
/** Leave edit mode. save=true writes the changes into the PDF. */
export async function stop(save = true) {
  if (!E.on) return;
  closeEditor();
  const changes = [...E.changes.values()];
  E.on = false; E.adding = false; E.sel = null;
  document.body.classList.remove('editing', 'ed-adding');
  $$('.edLayer').forEach(l => l.remove()); banner(); hideToolbar();
  if (S.tool === 'edit') APP.setTool('text');
  E.changes.clear(); E.pages.clear();
  if (save && changes.length) await applyChanges(changes).catch(e => { console.warn(e); BTS.toast('Couldn’t save the edits: ' + (e.message || e), { error: true, ms: 5000 }); });
}
/** Write pending edits (used before saving). */
export async function commitPending() { if (E.on && E.changes.size) await stop(true); else if (E.on) await stop(false); }

function record() { E.undo.push(JSON.stringify([...E.changes.entries()].map(([k, v]) => [k, { ...v }]))); if (E.undo.length > 100) E.undo.shift(); banner(); }
export function undo() {
  if (!E.undo.length) return BTS.toast('Nothing to undo');
  closeEditor();
  E.changes = new Map(JSON.parse(E.undo.pop())); E.sel = null; banner(); renderAll(); hideToolbar();
}

/* ======================= text editing ======================= */
let ed = null;   // { el, run, ch, p }
function findRun(p, id) { return E.pages.get(p.i)?.then(d => d.runs.find(r => r.id === id) || E.changes.get(id)); }
async function openEditor(p, run) {
  closeEditor();
  const prev = E.changes.get(run.id);
  let ch;
  if (prev) ch = { ...prev };
  else if (run.kind === 'new') ch = { kind: 'new', id: run.id, p: p.i, text: run.str || '', x: run.x, y: run.y, size: run.size, family: run.family, bold: run.bold, italic: run.italic, color: run.color, bg: [255, 255, 255] };
  else {
    const smp = sample(p, run.box);
    run.box = inkBox(p, run.box, smp.bg, run.size);
    ch = { kind: 'text', id: run.id, p: p.i, text: run.str, x: run.x, y: run.y, box: run.box, size: +run.size.toFixed(2), family: run.family, bold: run.bold, italic: run.italic, color: rgbHex(smp.fg), bg: smp.bg, orig: { text: run.str, family: run.family, bold: run.bold, italic: run.italic, size: +run.size.toFixed(2), color: rgbHex(smp.fg) } };
  }
  const l = $('.edLayer', p.el);
  const el = document.createElement('div'); el.className = 'ed-editor'; el.contentEditable = 'plaintext-only'; el.spellcheck = false;
  el.textContent = ch.text;
  const style = () => {
    const [vx, vy] = p.vp1.convertToViewportPoint(ch.x, ch.y);
    Object.assign(el.style, { left: vx / p.vp1.width * 100 + '%', top: vy / p.vp1.height * 100 + '%', fontFamily: cssFamily(ch.family), fontWeight: ch.bold ? 700 : 400, fontStyle: ch.italic ? 'italic' : 'normal', color: ch.color, background: ch.kind === 'new' ? 'transparent' : cssColor(ch.bg), fontSize: `calc(var(--scale-factor) * ${ch.size}px)`,
      minWidth: run.kind === 'new' ? '2em' : (run.box[2] - run.box[0]) / p.vp1.width * 100 + '%' });
  };
  style();
  // hide what is underneath while editing
  $$(`[data-id="${run.id}"]`, l).forEach(n => n.style.visibility = 'hidden');
  const cover = run.kind !== 'new' && !prev ? `<div class="ed-cover tmp" style="${posStyle(pct(p, pad(run.box, 0.6)))};background:${cssColor(ch.bg)}"></div>` : '';
  if (cover) l.insertAdjacentHTML('beforeend', cover);
  l.appendChild(el);
  ed = { el, run, ch, p, style, cover };
  el.addEventListener('keydown', e => {
    e.stopPropagation();
    if (e.key === 'Escape') { e.preventDefault(); closeEditor(); }
    if (e.key === 'Enter') { e.preventDefault(); closeEditor(); }
    if ((e.ctrlKey || e.metaKey) && e.key.toLowerCase() === 'b') { e.preventDefault(); ch.bold = !ch.bold; style(); showToolbar(); }
    if ((e.ctrlKey || e.metaKey) && e.key.toLowerCase() === 'i') { e.preventDefault(); ch.italic = !ch.italic; style(); showToolbar(); }
  });
  el.addEventListener('input', () => { ch.text = el.textContent.replace(/\n/g, ' '); });   // Hindi letters fall back to a matching Devanagari font automatically
  el.addEventListener('pointerdown', e => e.stopPropagation());
  el.focus();
  const r = document.createRange(); r.selectNodeContents(el); const s = getSelection(); s.removeAllRanges(); s.addRange(r);
  showToolbar();
}
function closeEditor() {
  if (!ed) return;
  const { el, run, ch, p } = ed; ed = null;
  ch.text = el.textContent.replace(/\n/g, ' ');
  const o = ch.orig;
  const same = o && ch.text === o.text && ch.family === o.family && ch.bold === o.bold && ch.italic === o.italic && Math.abs(ch.size - o.size) < 0.01 && ch.color === o.color && !ch.deleted;
  const had = E.changes.has(run.id);
  if (run.kind === 'new' && !ch.text.trim()) { if (had) { record(); E.changes.delete(run.id); } }
  else if (same && !had) { /* nothing changed */ }
  else { const old = E.changes.get(run.id); if (JSON.stringify(old) !== JSON.stringify(ch)) { record(); E.changes.set(run.id, ch); } }
  hideToolbar();
  buildLayer(p);
}

/* floating format bar for the text being edited */
function showToolbar() {
  if (!ed) return hideToolbar();
  let tb = $('#ed-tb');
  if (!tb) {
    tb = document.createElement('div'); tb.id = 'ed-tb'; tb.className = 'ed-tb';
    tb.innerHTML = `<select class="rsel" data-f="family" title="Font">${FAMILY_NAMES.map(f => `<option>${esc(f)}</option>`).join('')}</select>
      <input class="rinput" data-f="size" type="number" min="4" max="200" step="0.5" title="Font size (pt)">
      <button class="rb" data-f="bold" title="Bold (Ctrl+B)">${icon('bold', 16)}</button><button class="rb" data-f="italic" title="Italic (Ctrl+I)">${icon('italic', 16)}</button>
      <input type="color" data-f="color" title="Text colour">
      <span class="org-sep"></span><button class="rb" data-f="delete" title="Delete this text">${icon('trash-2', 16)}</button>`;
    tb.addEventListener('pointerdown', e => { if (!e.target.matches('select,input')) e.preventDefault(); e.stopPropagation(); });
    tb.addEventListener('mousedown', e => e.stopPropagation());
    tb.addEventListener('input', e => { if (!ed) return; const f = e.target.dataset.f; if (f === 'size') ed.ch.size = clamp(+e.target.value || ed.ch.size, 4, 200); else if (f === 'color') ed.ch.color = e.target.value; else if (f === 'family') ed.ch.family = e.target.value; ed.style(); });
    tb.addEventListener('change', () => ed?.el.focus());
    tb.addEventListener('click', e => {
      const f = e.target.closest('button')?.dataset.f; if (!f || !ed) return;
      if (f === 'bold' || f === 'italic') { ed.ch[f] = !ed.ch[f]; ed.style(); showToolbar(); ed.el.focus(); }
      if (f === 'delete') { ed.ch.deleted = true; ed.el.textContent = ed.run.kind === 'new' ? '' : ed.el.textContent; closeEditor(); }
    });
    document.body.appendChild(tb);
  }
  const { ch, el } = ed;
  $('[data-f="family"]', tb).value = ch.family; const sz = $('[data-f="size"]', tb); if (document.activeElement !== sz) sz.value = ch.size;
  $('[data-f="bold"]', tb).classList.toggle('on', !!ch.bold); $('[data-f="italic"]', tb).classList.toggle('on', !!ch.italic);
  $('[data-f="color"]', tb).value = ch.color;
  const r = el.getBoundingClientRect(); const w = tb.offsetWidth;
  tb.style.left = clamp(r.left, 8, innerWidth - w - 8) + 'px'; tb.style.top = Math.max(8, r.top - 48) + 'px';
}
function hideToolbar() { $('#ed-tb')?.remove(); }

/* ======================= pictures ======================= */
async function grabImage(p, im) {
  const { canvas, vp } = await renderToCanvas(p.proxy, 150, { intent: 'display' });
  const a = vp.convertToViewportPoint(im.box[0], im.box[1]), b = vp.convertToViewportPoint(im.box[2], im.box[3]);
  const x = Math.max(0, Math.min(a[0], b[0])), y = Math.max(0, Math.min(a[1], b[1])), w = Math.max(1, Math.abs(a[0] - b[0])), h = Math.max(1, Math.abs(a[1] - b[1]));
  const o = document.createElement('canvas'); o.width = Math.round(w); o.height = Math.round(h);
  o.getContext('2d').drawImage(canvas, x, y, w, h, 0, 0, o.width, o.height);
  canvas.width = canvas.height = 0;
  return o.toDataURL('image/png');
}
async function imageChange(p, im) {
  const prev = E.changes.get(im.id); if (prev) return prev;
  const ringBox = pad(im.box, 1.5);
  const { bg } = sample(p, ringBox);
  const { imgs } = await analyse(p);
  const sameDims = imgs.filter(x => x.pw === im.pw && x.ph === im.ph).length;
  return { kind: 'image', id: im.id, p: p.i, box: im.box.slice(), orig: im, sameDims, bg, url: await grabImage(p, im), deleted: false };
}
async function dragImage(e, p, im, handle) {
  e.preventDefault();
  E.sel = im.id;
  // listen straight away (the picture copy is made in the background) so no movement or release is missed
  let base = E.changes.get(im.id) || null, last = null, released = false, moved = false;
  const start = clientToPdf(p, e.clientX, e.clientY);
  let b0 = (base || im).box.slice(); const ratio = (b0[2] - b0[0]) / (b0[3] - b0[1]);
  const applyMove = (ev) => {
    const P = clientToPdf(p, ev.clientX, ev.clientY); const dx = P[0] - start[0], dy = P[1] - start[1];
    if (!moved && Math.hypot(ev.clientX - e.clientX, ev.clientY - e.clientY) < 3) return;
    if (!moved) { moved = true; record(); E.changes.set(im.id, base); }
    let b;
    if (!handle) b = [b0[0] + dx, b0[1] + dy, b0[2] + dx, b0[3] + dy];
    else {
      // corners in the display frame; keep the aspect ratio unless Shift is held
      b = b0.slice();
      const corner = { nw: [0, 3], ne: [2, 3], se: [2, 1], sw: [0, 1] }[displayCorner(p, handle)];
      b[corner[0]] = P[0]; b[corner[1]] = P[1];
      if (!ev.shiftKey) { const w = Math.abs(b[2] - b[0]); const h = w / ratio; if (corner[1] === 3) b[3] = b[1] + h; else b[1] = b[3] - h; }
      b = [Math.min(b[0], b[2]), Math.min(b[1], b[3]), Math.max(b[0], b[2]), Math.max(b[1], b[3])];
      if (b[2] - b[0] < 4 || b[3] - b[1] < 4) return;
    }
    base.box = b.map(n => +n.toFixed(2)); buildLayer(p);
  };
  const mv = (ev) => { last = { clientX: ev.clientX, clientY: ev.clientY, shiftKey: ev.shiftKey }; if (base) applyMove(last); };
  const up = (ev) => { released = true; window.removeEventListener('pointermove', mv); window.removeEventListener('pointerup', up); if (base) { if (ev) applyMove(ev); buildLayer(p); banner(); } };
  window.addEventListener('pointermove', mv); window.addEventListener('pointerup', up);
  buildLayer(p);
  if (!base) {
    base = await imageChange(p, im); b0 = base.box.slice();
    if (last) applyMove(last);
    if (released) { buildLayer(p); banner(); }
  }
}
/** Which user-space corner a display-frame handle is on (pages with /Rotate). */
function displayCorner(p, h) {
  const rot = ((p.vp1.rotation % 360) + 360) % 360;
  const order = ['nw', 'ne', 'se', 'sw'];   // clockwise
  const i = order.indexOf(h); const shift = rot / 90;
  // In user space (y up) with no rotation: nw = (x1,y2) …; rotating the view clockwise moves corners anticlockwise in user space
  return order[(i - shift + 4) % 4];
}
async function deleteSelected() {
  if (!E.sel) return false;
  const id = E.sel; const p = S.pages[+id.slice(1).split('_')[0]];
  const { imgs } = await analyse(p); const im = imgs.find(x => x.id === id); if (!im) return false;
  record(); const ch = await imageChange(p, im); ch.deleted = true; E.changes.set(id, ch); E.sel = null; buildLayer(p); banner();
  return true;
}

/* ======================= pointer & keys ======================= */
export function init() {
  const host = $('#pages');
  host.addEventListener('pointerdown', async e => {
    if (!E.on || e.button !== 0) return;
    if (e.target.closest('.ed-editor')) return;
    const pe = e.target.closest('.page'); if (!pe) return;
    const p = S.pages[+pe.dataset.i];
    e.preventDefault(); e.stopPropagation();
    const t = e.target.closest('[data-id]'); const id = t?.dataset.id;
    if (ed) closeEditor();
    if (E.adding) {
      E.adding = false; document.body.classList.remove('ed-adding'); $('#ed-bar [data-ed="add"]')?.classList.remove('on');
      const P = clientToPdf(p, e.clientX, e.clientY);
      const ch = { kind: 'new', id: 'n' + Date.now().toString(36), p: p.i, text: '', x: P[0], y: P[1] - 12, size: 12, family: 'Helvetica', bold: false, italic: false, color: '#172033', bg: [255, 255, 255], box: [P[0], P[1] - 15, P[0] + 30, P[1]] };
      return openEditor(p, { ...ch, str: '' });
    }
    if (!id) { if (E.sel) { E.sel = null; buildLayer(p); } return; }
    if (id[0] === 'i') {
      const { imgs } = await analyse(p); const im = imgs.find(x => x.id === id);
      const h = e.target.dataset.h;
      if (im) return dragImage(e, p, im, h);
    }
    if (E.sel) { E.sel = null; buildLayer(p); }
    const run = (await findRun(p, id)) || E.changes.get(id);
    if (run) openEditor(p, run.kind === 'new' ? { ...run, str: run.text } : run);
  }, true);
  document.addEventListener('keydown', async e => {
    if (!E.on || ed || e.target.matches?.('input,textarea,select,[contenteditable]')) return;
    if ((e.key === 'Delete' || e.key === 'Backspace') && E.sel) { e.preventDefault(); e.stopImmediatePropagation(); await deleteSelected(); }
    else if (e.key === 'Escape') { e.preventDefault(); e.stopImmediatePropagation(); if (E.sel) { E.sel = null; renderAll(); } else stop(true); }
    else if ((e.ctrlKey || e.metaKey) && e.key.toLowerCase() === 'z') { e.preventDefault(); e.stopImmediatePropagation(); undo(); }
  }, true);
  $('#viewer').addEventListener('scroll', () => { if (ed) showToolbar(); }, { passive: true });
}

/* ======================= writing the edits ======================= */
export async function applyChanges(changes) {
  const { doc, L } = await editableDoc();
  const W = await textWriter(doc);
  const pages = doc.getPages(); const N = (n) => L.PDFName.of(n); const ctx = doc.context;
  let overlayImgs = 0, trueImgs = 0, texts = 0;
  const byPage = new Map(); changes.forEach(c => { if (!byPage.has(c.p)) byPage.set(c.p, []); byPage.get(c.p).push(c); });
  for (const [pi, list] of byPage) {
    const page = pages[pi]; if (!page) continue;
    const covers = []; const draws = [];
    // ---- pictures: try a true edit first ----
    let xo = null;
    const imgChanges = list.filter(c => c.kind === 'image');
    if (imgChanges.length) {
      page.node.normalize?.();
      const res = page.node.Resources();
      const xod = res?.lookupMaybe(N('XObject'), L.PDFDict);
      if (xod) {
        // candidate image XObjects by pixel size
        const entries = [];
        for (const [name, ref] of xod.entries()) { const o = ctx.lookup(ref); if (o instanceof L.PDFRawStream && o.dict.get(N('Subtype'))?.toString() === '/Image') entries.push({ name, ref, w: o.dict.lookup(N('Width'))?.asNumber?.(), h: o.dict.lookup(N('Height'))?.asNumber?.() }); }
        const res2 = res.clone(ctx); xo = xod.clone(ctx); res2.set(N('XObject'), xo); page.node.set(N('Resources'), res2);
        for (const c of imgChanges) {
          const im = c.orig;
          const same = entries.filter(en => en.w === im.pw && en.h === im.ph);
          if (!im.once || same.length !== 1 || c.sameDims !== 1) { c.fallback = true; continue; }
          const en = same[0];
          let form;
          if (c.deleted) form = ctx.stream('', { Type: 'XObject', Subtype: 'Form', BBox: [0, 0, 0, 0] });
          else {
            const ob = im.box, nb = c.box;
            const sx = (nb[2] - nb[0]) / (ob[2] - ob[0]), sy = (nb[3] - nb[1]) / (ob[3] - ob[1]);
            const A = [sx, 0, 0, sy, nb[0] - ob[0] * sx, nb[1] - ob[1] * sy];
            const X = mul(mul(inv(im.ctm), A), im.ctm);
            const cs = [[0, 0], [1, 0], [0, 1], [1, 1]].map(q => apply(X, q)); const xs = cs.map(q => q[0]), ys = cs.map(q => q[1]);
            const bbox = [Math.min(...xs) - 1, Math.min(...ys) - 1, Math.max(...xs) + 1, Math.max(...ys) + 1];
            form = ctx.stream(`q ${X.map(n => +n.toFixed(6)).join(' ')} cm /Im0 Do Q`, { Type: 'XObject', Subtype: 'Form', BBox: bbox, Resources: { XObject: { Im0: en.ref } } });
          }
          xo.set(en.name, ctx.register(form));
          trueImgs++;
        }
      } else imgChanges.forEach(c => { c.fallback = true; });
    }
    for (const c of list) {
      if (c.kind === 'image' && c.fallback) {
        covers.push({ box: pad(c.orig.box, 0.5), bg: c.bg });
        if (!c.deleted) draws.push(async () => { const png = BTS.dataURLToBytes(c.url); const img = await doc.embedPng(png); page.drawImage(img, { x: c.box[0], y: c.box[1], width: c.box[2] - c.box[0], height: c.box[3] - c.box[1] }); });
        overlayImgs++;
      } else if (c.kind === 'text') {
        covers.push({ box: pad(c.orig ? runBox(c) : [c.x, c.y, c.x, c.y], 0.6), bg: c.bg });
        if (!c.deleted && c.text.trim()) draws.push(() => W.draw(page, c.text, { x: c.x, y: c.y, size: c.size, color: hex01(c.color), family: c.family, bold: c.bold, italic: c.italic }));
        texts++;
      } else if (c.kind === 'new' && c.text.trim()) {
        draws.push(() => W.draw(page, c.text, { x: c.x, y: c.y, size: c.size, color: hex01(c.color), family: c.family, bold: c.bold, italic: c.italic }));
        texts++;
      }
    }
    for (const cv of covers) page.drawRectangle({ x: cv.box[0], y: cv.box[1], width: cv.box[2] - cv.box[0], height: cv.box[3] - cv.box[1], color: L.rgb(...cv.bg.map(v => v / 255)), borderWidth: 0 });
    for (const d of draws) await d();
  }
  garbageCollect(doc, L);
  const parts = [];
  if (texts) parts.push(`${texts} text edit${texts === 1 ? '' : 's'}`);
  if (trueImgs + overlayImgs) parts.push(`${trueImgs + overlayImgs} picture change${trueImgs + overlayImgs === 1 ? '' : 's'}`);
  await commit(await doc.save({ useObjectStreams: false }), `Saved ${parts.join(' and ')} · Ctrl+Z to undo`);
  return { texts, trueImgs, overlayImgs };
}
const runBox = (c) => c.box || [c.x, c.y - c.size * 0.25, c.x + 10, c.y + c.size];

/* BTS PDF — shared helpers for the 1.4 document tools (edit, redact, stamps, crop, bookmarks…):
 * load the current document into pdf-lib, commit changed bytes (with a document-level undo history),
 * page choices, page geometry (display frame <-> user space), and moving BTS annotations with page changes. */
import { S, $, esc, loadPdfLib, APP, clamp } from './state.js';
import * as IO from './io.js';
import { parseRanges } from './organize.js';

/* ---------------- loading & committing ---------------- */
/** pdf-lib document of the current PDF (form answers filled, BTS annotations NOT burned in; decrypted if needed). */
export async function editableDoc() {
  const L = await loadPdfLib();
  const bytes = await IO.buildBaseBytes();
  try { return { L, doc: await L.PDFDocument.load(bytes, { updateMetadata: false }) }; }
  catch (e) {
    if (/encrypt/i.test(e.message)) throw new Error('This PDF is password-protected, so it can’t be changed. Use Tools ▸ Protect ▸ Remove password first.');
    throw e;
  }
}

/* document-level undo: snapshots of { bytes, anns } taken before each tool changes the PDF */
const hist = { undo: [], redo: [] };
const snapNow = () => ({ bytes: S.bytes, anns: JSON.stringify(S.anns), modified: S.modified, cur: S.cur });
export const canUndoDoc = () => hist.undo.length > 0;
export const canRedoDoc = () => hist.redo.length > 0;
export function resetDocHistory() { hist.undo = []; hist.redo = []; }
async function restoreSnap(s) {
  S.anns = JSON.parse(s.anns); S.sel = null; S.modified = s.modified;
  await APP.openBytes(s.bytes, { keepAnns: true, keepView: true });
  APP.goTo?.(Math.min(s.cur, S.pages.length - 1));
  BTS.markDirty();
}
export async function undoDoc() { if (!hist.undo.length) return false; hist.redo.push(snapNow()); await restoreSnap(hist.undo.pop()); BTS.toast('Undone'); return true; }
export async function redoDoc() { if (!hist.redo.length) return false; hist.undo.push(snapNow()); await restoreSnap(hist.redo.pop()); BTS.toast('Redone'); return true; }

/** Replace the document with new bytes (reloads the viewer, keeps annotations and view). */
export async function commit(bytes, message, { annMap = null } = {}) {
  hist.undo.push(snapNow()); if (hist.undo.length > 12) hist.undo.shift(); hist.redo = [];
  if (annMap) S.anns = S.anns.map(a => annMap(a)).filter(Boolean);
  S.undo = []; S.redo = []; S.sel = null;   // from here Ctrl+Z steps back through document changes
  S.modified = true;
  const keep = S.cur;
  await APP.openBytes(bytes instanceof Uint8Array ? bytes : new Uint8Array(bytes), { keepAnns: true, keepView: true });
  APP.goTo?.(Math.min(keep, S.pages.length - 1));
  BTS.markDirty();
  if (message) BTS.toast(message, { ms: 3200 });
}

/** Run a tool with friendly errors. */
export const guard = (fn) => Promise.resolve().then(fn).catch(e => { console.warn(e); BTS.toast(e.message || String(e), { error: true, ms: 5000 }); });

/* ---------------- page choice ---------------- */
/** HTML for a "which pages" chooser. kinds: all, current, odd, even, range */
export function pagesField(id, { kinds = ['all', 'current', 'odd', 'even', 'range'], value = 'all', label = 'Pages' } = {}) {
  const names = { all: 'All pages', current: `Current page (${S.cur + 1})`, odd: 'Odd pages', even: 'Even pages', range: 'Pages…' };
  return `<div class="field pg-choice"><label for="${id}">${esc(label)}</label><div class="pgc-row">
    <select id="${id}" class="rsel">${kinds.map(k => `<option value="${k}" ${k === value ? 'selected' : ''}>${names[k]}</option>`).join('')}</select>
    <input id="${id}-r" class="rinput" placeholder="e.g. 1-3, 5" style="display:none" spellcheck="false"></div></div>`;
}
export function wirePagesField(root, id) {
  const s = $('#' + id, root), r = $('#' + id + '-r', root);
  const upd = () => { r.style.display = s.value === 'range' ? '' : 'none'; if (s.value === 'range') r.focus(); };
  s.addEventListener('change', upd); upd();
}
export function readPages(root, id, n = S.pages.length) {
  const k = $('#' + id, root).value;
  if (k === 'current') return [S.cur];
  if (k === 'odd') return [...Array(n).keys()].filter(i => i % 2 === 0);
  if (k === 'even') return [...Array(n).keys()].filter(i => i % 2 === 1);
  if (k === 'range') return [...new Set(parseRanges($('#' + id + '-r', root).value, n).flat())].sort((a, b) => a - b);
  return [...Array(n).keys()];
}

/* ---------------- geometry ---------------- */
/** The page as it is shown (its /Rotate applied): width/height and converters between display (top-left origin, y down)
 *  and PDF user space. Mirrors pdf.js PageViewport at scale 1 so it matches what the viewer shows. */
export function frame(page) {
  const mb = page.getMediaBox(), cb = page.getCropBox();
  const x0 = Math.max(mb.x, cb.x), y0 = Math.max(mb.y, cb.y);
  const x1 = Math.min(mb.x + mb.width, cb.x + cb.width), y1 = Math.min(mb.y + mb.height, cb.y + cb.height);
  const rot = ((page.getRotation().angle % 360) + 360) % 360;
  const [A, B, C, D] = { 0: [1, 0, 0, -1], 90: [0, 1, 1, 0], 180: [-1, 0, 0, 1], 270: [0, -1, -1, 0] }[rot];
  const cx = (x0 + x1) / 2, cy = (y0 + y1) / 2, w = x1 - x0, h = y1 - y0;
  let ox, oy, W, H;
  if (A === 0) { ox = Math.abs(cy - y0); oy = Math.abs(cx - x0); W = h; H = w; } else { ox = Math.abs(cx - x0); oy = Math.abs(cy - y0); W = w; H = h; }
  const E = ox - A * cx - C * cy, F = oy - B * cx - D * cy;
  const det = A * D - B * C;
  const toDisplay = (ux, uy) => [A * ux + C * uy + E, B * ux + D * uy + F];
  const toUser = (dx, dy) => { const x = dx - E, y = dy - F; return [(D * x - C * y) / det, (-B * x + A * y) / det]; };
  return { W, H, rot, toUser, toDisplay, box: [x0, y0, x1, y1] };
}

/** Map every coordinate of a BTS annotation through fn([x,y]) -> [x,y]; rects are re-normalised. */
export function mapAnn(a, fn) {
  const b = structuredClone(a);
  const rect = (r) => { const p = fn([r[0], r[1]]), q = fn([r[2], r[3]]); return [Math.min(p[0], q[0]), Math.min(p[1], q[1]), Math.max(p[0], q[0]), Math.max(p[1], q[1])]; };
  if (b.rects) b.rects = b.rects.map(rect);
  if (b.r) b.r = rect(b.r);
  if (b.pts) b.pts = b.pts.map(fn);
  if (b.a) b.a = fn(b.a);
  if (b.b) b.b = fn(b.b);
  if ('x' in b && 'y' in b) [b.x, b.y] = fn([b.x, b.y]);
  return b;
}

/* ---------------- small UI bits ---------------- */
export const hex01 = (hex) => { const n = parseInt(String(hex).replace('#', ''), 16); return [(n >> 16 & 255) / 255, (n >> 8 & 255) / 255, (n & 255) / 255]; };
export const rgbHex = ([r, g, b]) => '#' + [r, g, b].map(v => clamp(Math.round(v), 0, 255).toString(16).padStart(2, '0')).join('');
export function readSettings(key, def) { try { return { ...def, ...JSON.parse(localStorage.getItem('bts-pdf-' + key) || '{}') }; } catch { return { ...def }; } }
export function writeSettings(key, v) { try { localStorage.setItem('bts-pdf-' + key, JSON.stringify(v)); } catch {} }

/** Remove objects nothing refers to any more (so removed page content really leaves the file). */
export function garbageCollect(doc, L) {
  const ctx = doc.context;
  const seen = new Set(); const stack = [ctx.trailerInfo.Root, ctx.trailerInfo.Info, ctx.trailerInfo.Encrypt].filter(Boolean);
  const visit = (o) => {
    if (!o) return;
    if (o instanceof L.PDFRef) { if (!seen.has(o.tag)) { seen.add(o.tag); stack.push(o); } return; }
    if (o instanceof L.PDFDict) { for (const [, v] of o.entries()) visit(v); return; }
    if (o instanceof L.PDFArray) { for (let i = 0; i < o.size(); i++) visit(o.get(i)); return; }
    if (o instanceof L.PDFStream) visit(o.dict);
  };
  stack.forEach(r => r instanceof L.PDFRef && seen.add(r.tag));
  while (stack.length) { const r = stack.pop(); visit(r instanceof L.PDFRef ? ctx.lookup(r) : r); }
  let n = 0;
  for (const [ref] of ctx.enumerateIndirectObjects()) if (!seen.has(ref.tag)) { ctx.delete(ref); n++; }
  return n;
}

/** Render a page of a pdf.js document to a canvas at `dpi`. */
export async function renderToCanvas(proxy, dpi, { maxPx = 7000, intent = 'print' } = {}) {
  let k = dpi / 72;
  const vp1 = proxy.getViewport({ scale: 1, rotation: proxy.rotate });
  if (Math.max(vp1.width, vp1.height) * k > maxPx) k = maxPx / Math.max(vp1.width, vp1.height);
  const vp = proxy.getViewport({ scale: k, rotation: proxy.rotate });
  const c = document.createElement('canvas'); c.width = Math.max(1, Math.round(vp.width)); c.height = Math.max(1, Math.round(vp.height));
  const ctx = c.getContext('2d', { alpha: false }); ctx.fillStyle = '#fff'; ctx.fillRect(0, 0, c.width, c.height);
  await proxy.render({ canvasContext: ctx, viewport: vp, intent, annotationMode: 2 }).promise;
  return { canvas: c, vp, k };
}
export const canvasBytes = async (c, type = 'image/png', q = 0.9) => new Uint8Array(await (await new Promise(r => c.toBlob(r, type, q))).arrayBuffer());

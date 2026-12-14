/* BTS PDF — Redact: mark areas (drag), selected text, or every match of a search (phone numbers, Aadhaar, PAN,
 * e-mail, any words), then "Apply redactions" which REALLY removes the content: each affected page is rendered at
 * 300 dpi with black boxes burnt in and replaces the original page (other pages stay as they are), and the document
 * information, XMP metadata, structure tree and anything only the old pages used are deleted from the file. */
import { S, $, $$, esc, newId, clientToPdf, pdfjsLib, APP } from './state.js';
import * as V from './viewer.js';
import { selectionRects, selActions } from './annotations.js';
import { editableDoc, commit, frame, mapAnn, garbageCollect, renderToCanvas, canvasBytes } from './doctools.js';
import { findAll, escapeRe } from './textgeo.js';
import { progress, Cancelled, nextFrame } from './ui.js';

S.redact = [];   // [{ id, p, r:[x1,y1,x2,y2] (user space), text }]

/* ---------------- overlay ---------------- */
function layer(p) {
  let l = $('.rdLayer', p.el);
  if (!l) { l = document.createElement('div'); l.className = 'rdLayer'; p.el.appendChild(l); }
  return l;
}
export function renderPage(p) {
  const marks = S.redact.filter(m => m.p === p.i);
  if (!marks.length) { $('.rdLayer', p.el)?.remove(); return; }
  const l = layer(p);
  l.innerHTML = marks.map(m => {
    const a = p.vp1.convertToViewportPoint(m.r[0], m.r[1]), b = p.vp1.convertToViewportPoint(m.r[2], m.r[3]);
    const x = Math.min(a[0], b[0]) / p.vp1.width * 100, y = Math.min(a[1], b[1]) / p.vp1.height * 100;
    const w = Math.abs(a[0] - b[0]) / p.vp1.width * 100, h = Math.abs(a[1] - b[1]) / p.vp1.height * 100;
    return `<div class="rd-mark" data-id="${m.id}" style="left:${x}%;top:${y}%;width:${w}%;height:${h}%" title="${esc(m.text ? 'Marked: ' + m.text : 'Marked area')} — click × to unmark"><button class="rd-x" data-unmark="${m.id}" aria-label="Unmark">×</button></div>`;
  }).join('');
}
export const renderAll = () => S.pages.forEach(renderPage);
V.hooks.pageRendered.push(renderPage);
V.hooks.layout.push(renderAll);

function changed() { renderAll(); updateBar(); }
export function addMarks(list) { for (const m of list) S.redact.push({ id: newId(), ...m }); changed(); }
export function clearMarks() { S.redact = []; changed(); }

/* ---------------- tool bar ---------------- */
function updateBar() {
  let bar = $('#rd-bar');
  const show = S.doc && (S.tool === 'redact' || S.redact.length);
  if (!show) { bar?.remove(); return; }
  if (!bar) {
    bar = document.createElement('div'); bar.id = 'rd-bar'; bar.className = 'tool-banner';
    bar.innerHTML = `<span class="tb-ic">${icon('square-x', 18)}</span><span class="tb-msg"></span>
      <button class="btn sm" data-rd="search">${icon('search', 15)} Find text to redact…</button>
      <button class="btn sm" data-rd="clear">Clear marks</button>
      <button class="btn sm danger-solid" data-rd="apply">${icon('check', 15)} Apply redactions</button>
      <button class="rb" data-rd="close" title="Stop marking (Esc)">${icon('x', 16)}</button>`;
    bar.addEventListener('click', e => {
      const k = e.target.closest('[data-rd]')?.dataset.rd; if (!k) return;
      if (k === 'search') searchDialog(); if (k === 'clear') clearMarks(); if (k === 'apply') applyDialog();
      if (k === 'close') { if (S.tool === 'redact') APP.setTool('text'); else updateBar(); }
    });
    $('#viewer-wrap').appendChild(bar);
  }
  const n = S.redact.length, pages = new Set(S.redact.map(m => m.p)).size;
  $('.tb-msg', bar).innerHTML = n ? `<b>${n} area${n === 1 ? '' : 's'} marked</b> on ${pages} page${pages === 1 ? '' : 's'} · nothing is removed until you apply` : '<b>Redact</b> · drag over anything you want to remove, or select text, or search';
  $('[data-rd="apply"]', bar).disabled = !n; $('[data-rd="clear"]', bar).disabled = !n;
}
export const onToolChange = updateBar;

/* ---------------- marking with the mouse ---------------- */
export function init() {
  const host = $('#pages');
  host.addEventListener('pointerdown', e => {
    if (e.button !== 0) return;
    const un = e.target.closest('[data-unmark]');
    if (un) { e.preventDefault(); e.stopPropagation(); S.redact = S.redact.filter(m => m.id !== un.dataset.unmark); changed(); return; }
    if (S.tool !== 'redact') return;
    const pe = e.target.closest('.page'); if (!pe) return;
    const p = S.pages[+pe.dataset.i]; e.preventDefault();
    const P0 = clientToPdf(p, e.clientX, e.clientY);
    const draft = { id: 'draft', p: p.i, r: [...P0, ...P0] };
    S.redact.push(draft);
    try { pe.setPointerCapture(e.pointerId); } catch {}
    const mv = (ev) => { const P = clientToPdf(p, ev.clientX, ev.clientY); draft.r = [Math.min(P0[0], P[0]), Math.min(P0[1], P[1]), Math.max(P0[0], P[0]), Math.max(P0[1], P[1])]; renderPage(p); };
    const up = () => {
      pe.removeEventListener('pointermove', mv); pe.removeEventListener('pointerup', up);
      S.redact = S.redact.filter(m => m !== draft);
      if ((draft.r[2] - draft.r[0]) * S.scale > 4 && (draft.r[3] - draft.r[1]) * S.scale > 4) addMarks([{ p: p.i, r: draft.r.map(n => +n.toFixed(2)) }]);
      else renderPage(p);
    };
    pe.addEventListener('pointermove', mv); pe.addEventListener('pointerup', up);
  }, true);
  selActions.redact = { icon: 'square-x', title: 'Mark for redaction', run: markSelection };
}
export function markSelection() {
  const got = selectionRects(); if (!got) return BTS.toast('Select some text first');
  const list = []; for (const [i, rects] of got.byPage) for (const r of rects) list.push({ p: i, r, text: got.text.slice(0, 80) });
  getSelection().removeAllRanges(); addMarks(list);
  BTS.toast('Marked for redaction · click “Apply redactions” to remove it');
}

/* ---------------- search & mark ---------------- */
export const PATTERNS = {
  phone: ['Phone numbers', /(?:\+?91[\s-]?)?(?<!\d)[6-9]\d{4}[\s-]?\d{5}(?!\d)|(?<!\d)\(?\d{3}\)?[\s.-]\d{3}[\s.-]\d{4}(?!\d)/g],
  aadhaar: ['Aadhaar-like numbers (12 digits)', /(?<!\d)\d{4}[\s-]?\d{4}[\s-]?\d{4}(?!\d)/g],
  pan: ['PAN numbers', /\b[A-Z]{5}\d{4}[A-Z]\b/g],
  email: ['E-mail addresses', /[\w.+-]+@[\w-]+(?:\.[\w-]+)+/g],
  card: ['Card numbers (16 digits)', /(?<!\d)\d{4}[\s-]?\d{4}[\s-]?\d{4}[\s-]?\d{4}(?!\d)/g],
};
export async function findMatches({ text = '', words = false, matchCase = false, patterns = [] }) {
  const res = [];
  const regs = patterns.map(k => new RegExp(PATTERNS[k][1].source, PATTERNS[k][1].flags));
  for (const t of String(text).split(/\n|;/).map(s => s.trim()).filter(Boolean)) regs.push(new RegExp((words ? '(?<![\\p{L}\\p{N}])' : '') + escapeRe(t) + (words ? '(?![\\p{L}\\p{N}])' : ''), 'gu' + (matchCase ? '' : 'i')));
  for (const p of S.pages) {
    const tc = await V.getText(p.i);
    for (const re of regs) for (const m of findAll(tc, re)) for (const r of m.boxes) { const pd = Math.min(2.5, (r[3] - r[1]) * 0.12); res.push({ p: p.i, r: [r[0] - pd, r[1], r[2] + pd, r[3]].map(n => +n.toFixed(2)), text: m.text }); }
  }
  return res;
}
export async function searchDialog() {
  if (!S.doc) return;
  if (S.tool !== 'redact') APP.setTool('redact');
  const v = await BTS.dialog({
    title: 'Find text to redact', width: 480,
    body: `<div class="field"><label for="rd-q">Words or phrases <small>(one per line)</small></label><textarea id="rd-q" class="rinput" rows="3" placeholder="e.g. Ravi Kumar"></textarea></div>
      <div class="stp-row"><label class="check"><input type="checkbox" id="rd-w"> Whole words only</label><label class="check"><input type="checkbox" id="rd-c"> Match case</label></div>
      <p class="dlg-p small" style="margin:10px 0 4px"><b>Also find</b></p>
      <div class="rd-pats">${Object.entries(PATTERNS).map(([k, [l]]) => `<label class="check"><input type="checkbox" data-pat="${k}"> ${esc(l)}</label>`).join('')}</div>
      <p class="dlg-p small" id="rd-found" style="margin-top:10px"></p>`,
    buttons: [{ label: 'Cancel', value: null }, { label: 'Mark all', primary: true, value: (r) => ({ text: $('#rd-q', r).value, words: $('#rd-w', r).checked, matchCase: $('#rd-c', r).checked, patterns: $$('[data-pat]', r).filter(c => c.checked).map(c => c.dataset.pat) }) }],
  });
  if (!v) return;
  if (!v.text.trim() && !v.patterns.length) return BTS.toast('Type something to find, or tick a kind of number');
  const found = await findMatches(v);
  if (!found.length) return BTS.toast('Nothing found' + (S.pages.some(p => p.text) ? '' : ' — scanned pages need “Recognize text” first'), { ms: 3500 });
  addMarks(found);
  const pages = new Set(found.map(f => f.p)).size;
  BTS.toast(`Marked ${found.length} match${found.length === 1 ? '' : 'es'} on ${pages} page${pages === 1 ? '' : 's'}`, { ms: 3500 });
}

/* ---------------- apply ---------------- */
async function applyDialog() {
  if (!S.redact.length) return;
  const pages = [...new Set(S.redact.map(m => m.p))].sort((a, b) => a - b);
  const ok = await BTS.dialog({
    title: 'Apply redactions', width: 470,
    body: `<div class="warn-box">${icon('triangle-alert', 20)}<div><b>This can’t be undone after you save.</b><br>The marked content is removed for good. To make sure nothing hidden is left behind, ${pages.length === 1 ? 'page ' + (pages[0] + 1) + ' becomes a picture' : `pages ${pages.map(p => p + 1).join(', ')} become pictures`} — text on ${pages.length === 1 ? 'it' : 'them'} can’t be selected or searched any more. Other pages stay as they are. Hidden document information (title, author, metadata) is also removed.</div></div>`,
    buttons: [{ label: 'Cancel', value: false }, { label: 'Redact', primary: true, danger: true, value: true }],
  });
  if (!ok) return;
  await applyRedactions().catch(e => { if (!(e instanceof Cancelled)) { console.warn(e); BTS.toast(e.message || String(e), { error: true, ms: 5000 }); } });
}

/** Burn marks into the affected pages (rendered at dpi) and rebuild the file. */
export async function applyRedactions({ dpi = 300 } = {}) {
  const pages = [...new Set(S.redact.map(m => m.p))].sort((a, b) => a - b);
  const h = progress('Redacting', 'Preparing…');
  try {
    const { doc, L } = await editableDoc();
    const src = await pdfjsLib.getDocument({ data: await doc.save({ useObjectStreams: false }), isEvalSupported: false, standardFontDataUrl: new URL('../vendor/pdfjs/standard_fonts/', import.meta.url).href }).promise;
    const ctx = doc.context; const N = (n) => L.PDFName.of(n);
    const maps = new Map();
    for (const [j, i] of pages.entries()) {
      if (h.cancelled) throw new Cancelled();
      h.set(j / pages.length, `Redacting page ${i + 1}…`);
      const proxy = await src.getPage(i + 1);
      const { canvas, vp } = await renderToCanvas(proxy, dpi);
      const g = canvas.getContext('2d'); g.fillStyle = '#000';
      for (const m of S.redact.filter(m => m.p === i)) {
        const a = vp.convertToViewportPoint(m.r[0], m.r[1]), b = vp.convertToViewportPoint(m.r[2], m.r[3]);
        g.fillRect(Math.floor(Math.min(a[0], b[0])) - 1, Math.floor(Math.min(a[1], b[1])) - 1, Math.ceil(Math.abs(a[0] - b[0])) + 2, Math.ceil(Math.abs(a[1] - b[1])) + 2);
      }
      const jpg = await canvasBytes(canvas, 'image/jpeg', 0.9); canvas.width = canvas.height = 0;
      const old = doc.getPage(i); const F = frame(old);
      // fields whose boxes sit on the old page leave the form too (their values are text)
      const annots = old.node.Annots(); const gone = new Set();
      if (annots) for (let k = 0; k < annots.size(); k++) { const r = annots.get(k); if (r instanceof L.PDFRef) gone.add(r.tag); }
      const af = doc.catalog.lookupMaybe(N('AcroForm'), L.PDFDict);
      const fields = af?.lookupMaybe(N('Fields'), L.PDFArray);
      if (fields) for (let k = fields.size() - 1; k >= 0; k--) {
        const r = fields.get(k); const f = fields.lookupMaybe(k, L.PDFDict);
        const kids = f?.lookupMaybe(N('Kids'), L.PDFArray);
        const kidRefs = kids ? kids.asArray().filter(x => x instanceof L.PDFRef).map(x => x.tag) : [];
        if ((r instanceof L.PDFRef && gone.has(r.tag)) || (kidRefs.length && kidRefs.every(t => gone.has(t)))) fields.remove(k);
      }
      const oldRef = old.ref;
      doc.removePage(i);
      const np = doc.insertPage(i, [F.W, F.H]);
      np.drawImage(await doc.embedJpg(jpg), { x: 0, y: 0, width: F.W, height: F.H });
      replaceRef(doc, L, oldRef, np.ref);
      maps.set(i, (u) => { const d = F.toDisplay(u[0], u[1]); return [d[0], F.H - d[1]]; });
      proxy.cleanup(); await nextFrame();
    }
    src.destroy();
    h.set(0.97, 'Removing hidden information…');
    // metadata & other places text can hide
    const info = ctx.trailerInfo.Info; if (info) { ctx.trailerInfo.Info = undefined; }
    for (const k of ['Metadata', 'StructTreeRoot', 'MarkInfo', 'PieceInfo', 'Names']) {
      if (k === 'Names') { const nm = doc.catalog.lookupMaybe(N('Names'), L.PDFDict); nm?.delete(N('JavaScript')); nm?.delete(N('EmbeddedFiles')); continue; }
      doc.catalog.delete(N(k));
    }
    for (const pg of doc.getPages()) { pg.node.delete(N('StructParents')); pg.node.delete(N('PieceInfo')); }
    doc.setProducer('BTS PDF'); doc.setModificationDate(new Date());
    garbageCollect(doc, L);
    const bytes = await doc.save({ useObjectStreams: false, updateFieldAppearances: false });
    const marked = S.redact; S.redact = [];
    h.close();
    // drop BTS annotations that overlap a redacted area; move the rest onto the new pages
    const hit = (a) => marked.some(m => m.p === a.p && overlaps(m.r, annBox(a)));
    await commit(bytes, `Redacted ${marked.length} area${marked.length === 1 ? '' : 's'} on ${pages.length} page${pages.length === 1 ? '' : 's'} · save to keep it`, { annMap: (a) => maps.has(a.p) ? (hit(a) ? null : mapAnn(a, maps.get(a.p))) : a });
    updateBar();
    if (S.tool === 'redact') APP.setTool('text');
  } catch (e) { h.close(); throw e; }
}
function annBox(a) {
  const pts = [...(a.rects || []).flatMap(r => [[r[0], r[1]], [r[2], r[3]]]), ...(a.r ? [[a.r[0], a.r[1]], [a.r[2], a.r[3]]] : []), ...(a.pts || []), ...(a.a ? [a.a, a.b] : []), ...('x' in a ? [[a.x, a.y], [a.x + 60, a.y - 20]] : [])];
  if (!pts.length) return [0, 0, 0, 0];
  const xs = pts.map(p => p[0]), ys = pts.map(p => p[1]);
  return [Math.min(...xs), Math.min(...ys), Math.max(...xs), Math.max(...ys)];
}
const overlaps = (a, b) => a[0] < b[2] && b[0] < a[2] && a[1] < b[3] && b[1] < a[3];

/** Point every reference to `from` at `to` (outline destinations, links, form fields…). */
export function replaceRef(doc, L, from, to) {
  const fix = (o) => {
    if (o instanceof L.PDFDict) { for (const [k, v] of o.entries()) { if (v instanceof L.PDFRef && v.tag === from.tag) o.set(k, to); else fix(v); } }
    else if (o instanceof L.PDFArray) { for (let i = 0; i < o.size(); i++) { const v = o.get(i); if (v instanceof L.PDFRef && v.tag === from.tag) o.set(i, to); else fix(v); } }
    else if (o instanceof L.PDFStream) fix(o.dict);
  };
  for (const [ref, obj] of doc.context.enumerateIndirectObjects()) { if (ref.tag === from.tag) continue; fix(obj); }
}

export function reset() { S.redact = []; $('#rd-bar')?.remove(); }

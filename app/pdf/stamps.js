/* BTS PDF — Watermark, Header & footer, Page numbers and Bates numbering.
 * Everything is written into the page content with pdf-lib (real text in embedded fonts, so it prints and stays put),
 * placed in the page as it is shown (its rotation and crop box respected). Each dialog has a live preview of the
 * current page, rendered from a one-page PDF built with the same code that does the real work. */
import { S, $, $$, esc, pdfjsLib } from './state.js';
import { editableDoc, commit, frame, pagesField, wirePagesField, readPages, readSettings, writeSettings, hex01 } from './doctools.js';
import { textWriter, FAMILY_NAMES, DEVA } from './fonts.js';

/* ======================= drawing ======================= */
const SLOTS = ['tl', 'tc', 'tr', 'bl', 'bc', 'br'];
const SLOT_NAMES = { tl: 'Top left', tc: 'Top centre', tr: 'Top right', bl: 'Bottom left', bc: 'Bottom centre', br: 'Bottom right' };

function fillTokens(t, ctx) {
  return String(t || '')
    .replace(/\{page\}/gi, String(ctx.num)).replace(/\{pages\}/gi, String(ctx.total))
    .replace(/\{date\}/gi, ctx.date).replace(/\{file\}/gi, ctx.file).replace(/\{title\}/gi, ctx.title);
}

/** Write text into slots: spec { slots:{tl:'..'}, family, bold, size, color, margin } */
async function drawSlots(W, page, spec, ctx) {
  const F = frame(page);
  const m = +spec.margin || 28, size = +spec.size || 10;
  for (const k of SLOTS) {
    const raw = spec.slots?.[k]; if (!raw || !String(raw).trim()) continue;
    const text = fillTokens(raw, ctx);
    const family = DEVA.test(text) && !/Devanagari|Hind/.test(spec.family) ? 'Noto Sans Devanagari' : spec.family;
    const w = await W.measure(text, size, { family, bold: spec.bold });
    const dx = k[1] === 'l' ? m : k[1] === 'c' ? (F.W - w) / 2 : F.W - m - w;
    const dy = k[0] === 't' ? m + size * 0.78 : F.H - m;
    const [x, y] = F.toUser(dx, dy);
    await W.draw(page, text, { x, y, size, color: hex01(spec.color || '#000000'), family, bold: spec.bold, rotate: F.rot });
  }
}

/** Watermark: spec { type:'text'|'image', text, family, bold, size, color, opacity, angle, pos, scale, image:{bytes,png}, behind } */
async function drawWatermark(W, doc, L, page, spec, cache) {
  const F = frame(page);
  const th = (+spec.angle || 0) * Math.PI / 180;
  const cx = F.W / 2, cy = spec.pos === 'top' ? F.H * 0.2 : spec.pos === 'bottom' ? F.H * 0.8 : F.H / 2;
  const dir = [Math.cos(th), -Math.sin(th)], up = [-Math.sin(th), -Math.cos(th)];
  const op = Math.max(0.03, Math.min(1, (+spec.opacity || 30) / 100));
  if (spec.type === 'image') {
    if (!spec.image) return;
    cache.img ||= spec.image.png ? await doc.embedPng(spec.image.bytes) : await doc.embedJpg(spec.image.bytes);
    const img = cache.img;
    const w = F.W * (+spec.scale || 50) / 100, h = w * img.height / img.width;
    // bottom-left corner of the picture (in its own rotated frame) in display coords
    const blx = cx - dir[0] * w / 2 - up[0] * h / 2, bly = cy - dir[1] * w / 2 - up[1] * h / 2;
    const [x, y] = F.toUser(blx, bly);
    page.drawImage(img, { x, y, width: w, height: h, rotate: L.degrees(+spec.angle + F.rot), opacity: op });
  } else {
    const text = spec.text || 'CONFIDENTIAL';
    const family = DEVA.test(text) && !/Devanagari|Hind/.test(spec.family) ? 'Noto Sans Devanagari' : spec.family;
    let size = +spec.size || 60;
    if (spec.fit) { const w1 = await W.measure(text, 100, { family, bold: spec.bold }); const c = Math.abs(Math.cos(th)), sn = Math.abs(Math.sin(th)); const avail = Math.min(c > 0.01 ? F.W / c : Infinity, sn > 0.01 ? F.H / sn : Infinity) * 0.8; size = Math.max(8, Math.min(220, 100 * avail / w1)); }
    const w = await W.measure(text, size, { family, bold: spec.bold });
    const sx = cx - dir[0] * w / 2 - up[0] * size * 0.35, sy = cy - dir[1] * w / 2 - up[1] * size * 0.35;
    const [x, y] = F.toUser(sx, sy);
    await W.draw(page, text, { x, y, size, color: hex01(spec.color || '#C7354A'), family, bold: spec.bold, rotate: (+spec.angle || 0) + F.rot, opacity: op });
  }
  if (spec.behind) sendLastStreamBack(page, L);
}
/** Move the content stream pdf-lib just wrote to the start, so it is drawn under the page. */
function sendLastStreamBack(page, L) {
  const ref = page.contentStreamRef; if (!ref) return;
  const arr = page.node.Contents(); if (!(arr instanceof L.PDFArray)) return;
  const idx = arr.indexOf(ref); if (idx <= 0) return;
  arr.remove(idx); arr.insert(0, ref);
}

/** Apply a stamp to pages of doc. pages: indices in doc; numbering: index -> logical number. */
export async function applyStamp(doc, L, spec, pages, { numFor = (i) => i + 1, total = doc.getPageCount() } = {}) {
  const W = await textWriter(doc);
  const cache = {};
  const all = doc.getPages();
  const date = new Date().toLocaleDateString(undefined, { day: 'numeric', month: 'short', year: 'numeric' });
  const ctx0 = { total, date, file: (S.fileName || BTS.title || '').replace(/\.pdf$/i, ''), title: S.meta?.info?.Title || BTS.title };
  for (const [j, i] of pages.entries()) {
    const page = all[i]; if (!page) continue;
    const ctx = { ...ctx0, num: numFor(i, j) };
    if (spec.kind === 'watermark') await drawWatermark(W, doc, L, page, spec, cache);
    else await drawSlots(W, page, slotSpec(spec, ctx, j), ctx);
  }
}
/** Page numbers and Bates are slot stamps with generated text. */
function slotSpec(spec, ctx) {
  if (spec.kind === 'pagenum') return { ...spec, slots: { [spec.slot]: PN_FORMATS[spec.format]?.(ctx) ?? String(ctx.num) } };
  if (spec.kind === 'bates') return { ...spec, slots: { [spec.slot]: `${spec.prefix || ''}${String(ctx.num).padStart(+spec.digits || 6, '0')}${spec.suffix || ''}` } };
  return spec;
}
const PN_FORMATS = {
  n: (c) => `${c.num}`, page: (c) => `Page ${c.num}`, pageof: (c) => `Page ${c.num} of ${c.total}`, slash: (c) => `${c.num} / ${c.total}`,
  dash: (c) => `- ${c.num} -`, hindi: (c) => `पृष्ठ ${c.num}`, hindiof: (c) => `पृष्ठ ${c.num} / ${c.total}`,
};

/* ======================= dialog with live preview ======================= */
let previewBase = null;   // { bytes } of the current document for previews
async function baseBytes() { if (!previewBase) { const { doc } = await editableDoc(); previewBase = await doc.save({ useObjectStreams: false }); } return previewBase; }

function previewer(root, getSpec) {
  const box = $('.stp-prev', root); let timer = 0, token = 0;
  const run = async () => {
    const t = ++token;
    try {
      const L = window.PDFLib;
      const src = await L.PDFDocument.load(await baseBytes(), { updateMetadata: false });
      const out = await L.PDFDocument.create();
      const [pg] = await out.copyPages(src, [S.cur]); out.addPage(pg);
      const spec = getSpec();
      if (spec && (!spec.filter || spec.filter(S.cur))) await applyStamp(out, L, spec, [0], { numFor: () => spec.numFor ? spec.numFor(S.cur) : S.cur + 1, total: spec.total || S.pages.length });
      const bytes = await out.save();
      if (t !== token) return;
      const d = await pdfjsLib.getDocument({ data: bytes, isEvalSupported: false }).promise;
      const p = await d.getPage(1);
      const vp0 = p.getViewport({ scale: 1, rotation: p.rotate });
      const k = Math.min(250 / vp0.width, 330 / vp0.height) * 2;
      const vp = p.getViewport({ scale: k, rotation: p.rotate });
      const c = document.createElement('canvas'); c.width = vp.width; c.height = vp.height; c.style.width = vp.width / 2 + 'px';
      await p.render({ canvasContext: c.getContext('2d'), viewport: vp }).promise;
      d.destroy();
      if (t === token) box.replaceChildren(c);
    } catch (e) { console.warn(e); }
  };
  const go = () => { clearTimeout(timer); timer = setTimeout(run, 250); };
  root.addEventListener('input', go); root.addEventListener('change', go);
  run();
  return go;
}

const fontOptions = (cur) => FAMILY_NAMES.map(f => `<option ${f === cur ? 'selected' : ''}>${esc(f)}</option>`).join('');
const styleRow = (s, { sizeLabel = 'Size' } = {}) => `
  <div class="stp-row">
    <div class="field"><label>Font</label><select class="rsel" data-k="family">${fontOptions(s.family)}</select></div>
    <div class="field sm"><label>${sizeLabel}</label><input class="rinput" type="number" min="5" max="300" data-k="size" value="${s.size}"></div>
    <div class="field sm"><label>Colour</label><input type="color" data-k="color" value="${s.color}"></div>
    <label class="check" style="align-self:end;margin-bottom:6px"><input type="checkbox" data-k="bold" ${s.bold ? 'checked' : ''}> Bold</label>
  </div>`;
function readKeys(root, base) {
  const o = { ...base };
  $$('[data-k]', root).forEach(el => { const k = el.dataset.k; o[k] = el.type === 'checkbox' ? el.checked : el.type === 'radio' ? (el.checked ? el.value : o[k]) : el.value; });
  return o;
}

async function stampDialog({ title, key, defaults, body, toSpec, okLabel = 'Apply', pagesKinds, onOpen, message }) {
  if (!S.doc) return;
  previewBase = null;
  const s = readSettings(key, defaults);
  try { await baseBytes(); } catch (e) { return BTS.toast(e.message, { error: true, ms: 5000 }); }
  const res = await BTS.dialog({
    title, width: 760,
    body: `<div class="stp"><div class="stp-form">${body(s)}${pagesField('stp-pages', { kinds: pagesKinds })}</div>
      <div class="stp-side"><div class="stp-prev" aria-label="Preview of page ${S.cur + 1}"></div><small>Preview · page ${S.cur + 1}</small></div></div>`,
    onOpen: (r) => { wirePagesField(r, 'stp-pages'); onOpen?.(r, s); previewer(r, () => toSpec(readKeys(r, s), r)); },
    buttons: [{ label: 'Cancel', value: null }, { label: okLabel, primary: true, value: (r) => { try { const spec = toSpec({ ...readKeys(r, s), _final: true }, r); const pages = readPages(r, 'stp-pages'); return { v: readKeys(r, s), spec, pages: spec.filter ? pages.filter(spec.filter) : pages }; } catch (e) { BTS.toast(e.message, { error: true }); return null; } } }],
  });
  previewBase = null;
  if (!res) return;
  const { v, spec, pages } = res;
  const save = { ...v }; delete save.image; delete save._final; writeSettings(key, save);
  const { doc, L } = await editableDoc();
  await applyStamp(doc, L, spec, pages, { numFor: spec.numFor, total: spec.total || doc.getPageCount() });
  await commit(await doc.save({ useObjectStreams: false }), typeof message === 'function' ? message(pages) : message);
}

/* ---------------- watermark ---------------- */
let wmImage = null;
export function watermarkDialog() {
  return stampDialog({
    title: 'Watermark', key: 'wm',
    defaults: { type: 'text', text: 'CONFIDENTIAL', family: 'Helvetica', bold: true, size: 72, fit: true, color: '#C7354A', opacity: 25, angle: 45, pos: 'center', scale: 50, behind: false },
    body: (s) => `
      <div class="seg" role="radiogroup"><label><input type="radio" name="wm-t" data-k="type" value="text" ${s.type !== 'image' ? 'checked' : ''}> Text</label><label><input type="radio" name="wm-t" data-k="type" value="image" ${s.type === 'image' ? 'checked' : ''}> Picture</label></div>
      <div class="wm-text">
        <div class="field"><label>Text</label><input class="rinput wide" data-k="text" value="${esc(s.text)}" list="wm-presets"><datalist id="wm-presets"><option>CONFIDENTIAL</option><option>DRAFT</option><option>COPY</option><option>SAMPLE</option><option>गोपनीय</option><option>प्रतिलिपि</option></datalist></div>
        ${styleRow(s)}
        <label class="check"><input type="checkbox" data-k="fit" ${s.fit ? 'checked' : ''}> Fit text across the page</label>
      </div>
      <div class="wm-img"><button class="btn" type="button" data-pick>${icon('image', 16)} Choose picture…</button> <span class="wm-name">${wmImage ? esc(wmImage.name) : 'No picture chosen'}</span>
        <div class="field"><label>Size: <b data-show="scale">${s.scale}</b>% of page width</label><input type="range" min="5" max="100" data-k="scale" value="${s.scale}"></div></div>
      <div class="stp-row">
        <div class="field grow"><label>Opacity: <b data-show="opacity">${s.opacity}</b>%</label><input type="range" min="5" max="100" data-k="opacity" value="${s.opacity}"></div>
        <div class="field grow"><label>Rotation: <b data-show="angle">${s.angle}</b>°</label><input type="range" min="-90" max="90" step="5" data-k="angle" value="${s.angle}"></div>
      </div>
      <div class="stp-row">
        <div class="field"><label>Position</label><select class="rsel" data-k="pos"><option value="center">Centre</option><option value="top">Top</option><option value="bottom">Bottom</option></select></div>
        <label class="check" style="align-self:end;margin-bottom:6px"><input type="checkbox" data-k="behind" ${s.behind ? 'checked' : ''}> Behind the page content</label>
      </div>`,
    onOpen: (r, s) => {
      $('[data-k="pos"]', r).value = s.pos;
      const sync = () => { const img = $('[data-k="type"][value="image"]', r).checked; $('.wm-text', r).hidden = img; $('.wm-img', r).hidden = !img; $$('[data-show]', r).forEach(b => b.textContent = $(`[data-k="${b.dataset.show}"]`, r).value); };
      r.addEventListener('input', sync); r.addEventListener('change', sync); sync();
      $('[data-pick]', r).addEventListener('click', async () => {
        const f = await BTS.pickFile('image/png,image/jpeg'); if (!f) return;
        const png = f.data[0] === 0x89;
        if (!png && !(f.data[0] === 0xFF && f.data[1] === 0xD8)) return BTS.toast('Choose a PNG or JPEG picture', { error: true });
        wmImage = { name: f.name, bytes: f.data, png }; $('.wm-name', r).textContent = f.name;
        r.dispatchEvent(new Event('change'));
      });
    },
    toSpec: (v) => {
      if (v.type === 'image' && !wmImage) { if (v._final) throw new Error('Choose a picture first'); return null; }
      return { kind: 'watermark', ...v, image: wmImage };
    },
    message: (pages) => `Watermark added to ${pages.length} page${pages.length === 1 ? '' : 's'}`,
  });
}

/* ---------------- header & footer ---------------- */
export function headerFooterDialog() {
  return stampDialog({
    title: 'Header & footer', key: 'hf',
    defaults: { tl: '', tc: '', tr: '{date}', bl: '{file}', bc: '', br: 'Page {page} of {pages}', family: 'Helvetica', bold: false, size: 9, color: '#333333', margin: 28, start: 1 },
    body: (s) => `
      <p class="dlg-p small">Codes: <code>{page}</code> page number, <code>{pages}</code> total, <code>{date}</code>, <code>{file}</code>, <code>{title}</code>. Hindi and Marathi text work too.</p>
      <div class="hf-grid">
        ${SLOTS.map(k => `<div class="field"><label>${SLOT_NAMES[k]}</label><input class="rinput" data-k="${k}" value="${esc(s[k])}" spellcheck="false"></div>`).join('')}
      </div>
      ${styleRow(s)}
      <div class="stp-row"><div class="field sm"><label>Margin (pt)</label><input class="rinput" type="number" min="0" max="200" data-k="margin" value="${s.margin}"></div>
      <div class="field sm"><label>First number</label><input class="rinput" type="number" min="0" data-k="start" value="${s.start}"></div></div>`,
    toSpec: (v) => ({ kind: 'headfoot', ...v, slots: Object.fromEntries(SLOTS.map(k => [k, v[k]])), numFor: (i) => i + (+v.start || 1) - 0 }),
    message: 'Header and footer added',
  });
}

/* ---------------- page numbers ---------------- */
export function pageNumbersDialog() {
  return stampDialog({
    title: 'Page numbers', key: 'pn',
    defaults: { format: 'pageof', slot: 'bc', start: 1, skipFirst: false, family: 'Helvetica', bold: false, size: 10, color: '#333333', margin: 26 },
    body: (s) => `
      <div class="stp-row">
        <div class="field grow"><label>Style</label><select class="rsel" data-k="format">
          <option value="n">1</option><option value="page">Page 1</option><option value="pageof">Page 1 of 10</option><option value="slash">1 / 10</option><option value="dash">- 1 -</option><option value="hindi">पृष्ठ 1</option><option value="hindiof">पृष्ठ 1 / 10</option></select></div>
        <div class="field grow"><label>Position</label><select class="rsel" data-k="slot">${SLOTS.map(k => `<option value="${k}">${SLOT_NAMES[k]}</option>`).join('')}</select></div>
      </div>
      <div class="stp-row">
        <div class="field sm"><label>Start at</label><input class="rinput" type="number" min="0" data-k="start" value="${s.start}"></div>
        <div class="field sm"><label>Margin (pt)</label><input class="rinput" type="number" min="0" max="200" data-k="margin" value="${s.margin}"></div>
        <label class="check" style="align-self:end;margin-bottom:6px"><input type="checkbox" data-k="skipFirst" ${s.skipFirst ? 'checked' : ''}> No number on the first page (cover)</label>
      </div>
      ${styleRow(s)}`,
    onOpen: (r, s) => { $('[data-k="format"]', r).value = s.format; $('[data-k="slot"]', r).value = s.slot; },
    toSpec: (v, r) => {
      const pages = (() => { try { return readPages(r, 'stp-pages'); } catch { return [...Array(S.pages.length).keys()]; } })();
      const list = v.skipFirst ? pages.filter(i => i !== 0) : pages;
      const start = +v.start || 1;
      const order = new Map(list.map((p, j) => [p, j]));
      const spec = { kind: 'pagenum', ...v, total: list.length - 1 + start, numFor: (i) => (order.has(i) ? order.get(i) : 0) + start };
      spec.filter = (pg) => list.includes(pg);
      return spec;
    },
    message: (pages) => `Page numbers added`,
  }).then(() => {});
}

/* ---------------- Bates numbering ---------------- */
export function batesDialog() {
  return stampDialog({
    title: 'Bates numbering', key: 'bates',
    defaults: { prefix: 'BTS', start: 1, digits: 6, suffix: '', slot: 'br', family: 'Helvetica', bold: true, size: 9, color: '#000000', margin: 20 },
    body: (s) => `
      <p class="dlg-p small">Gives every page a unique number for legal and audit files, like <b>BTS000001</b>.</p>
      <div class="stp-row">
        <div class="field"><label>Prefix</label><input class="rinput" data-k="prefix" value="${esc(s.prefix)}"></div>
        <div class="field sm"><label>Start at</label><input class="rinput" type="number" min="0" data-k="start" value="${s.start}"></div>
        <div class="field sm"><label>Digits</label><input class="rinput" type="number" min="1" max="12" data-k="digits" value="${s.digits}"></div>
        <div class="field"><label>Suffix</label><input class="rinput" data-k="suffix" value="${esc(s.suffix)}"></div>
      </div>
      <div class="stp-row"><div class="field grow"><label>Position</label><select class="rsel" data-k="slot">${SLOTS.map(k => `<option value="${k}">${SLOT_NAMES[k]}</option>`).join('')}</select></div>
        <div class="field sm"><label>Margin (pt)</label><input class="rinput" type="number" min="0" max="200" data-k="margin" value="${s.margin}"></div></div>
      ${styleRow(s)}`,
    onOpen: (r, s) => { $('[data-k="slot"]', r).value = s.slot; },
    toSpec: (v, r) => {
      const pages = (() => { try { return readPages(r, 'stp-pages'); } catch { return [...Array(S.pages.length).keys()]; } })();
      const order = new Map(pages.map((p, j) => [p, j]));
      return { kind: 'bates', ...v, numFor: (i) => (order.get(i) ?? 0) + (+v.start || 0) };
    },
    message: (pages) => `Bates numbers added to ${pages.length} page${pages.length === 1 ? '' : 's'}`,
  });
}

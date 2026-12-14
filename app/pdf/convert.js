/* BTS PDF — PDF → Excel (tables rebuilt from text positions: rows by baseline, columns by x clustering),
 * PDF → pictures (PNG / JPEG per page at a chosen resolution, zipped when there are several) and
 * PDF → PowerPoint (one slide per page with the page as a picture, page text in the speaker notes). */
import { S, $, esc, loadScript, pdfjsLib, fmtSize } from './state.js';
import * as IO from './io.js';
import { progress, Cancelled, nextFrame } from './ui.js';
import { pagesField, wirePagesField, readPages, readSettings, writeSettings, renderToCanvas, canvasBytes } from './doctools.js';

/** A pdf.js copy of the document as it would be saved (form answers + annotations burned in). */
async function savedCopy() {
  const bytes = await IO.buildAnnotatedPdf();
  return pdfjsLib.getDocument({ data: bytes.slice(), isEvalSupported: false, standardFontDataUrl: new URL('../vendor/pdfjs/standard_fonts/', import.meta.url).href, cMapUrl: new URL('../vendor/pdfjs/cmaps/', import.meta.url).href, cMapPacked: true }).promise;
}
const baseName = () => (BTS.title || 'Document').replace(/[/\\:*?"<>|]+/g, '-');

/* ======================= PDF → Excel ======================= */
/** Turn one page's text into a grid of cells. Returns { rows: [[{v, bold}]], cols } */
export function pageTable(tc, page) {
  const vp = page.getViewport({ scale: 1, rotation: page.rotate });
  const items = [];
  for (const it of tc.items) {
    if (!it.str || !it.str.trim()) continue;
    const t = pdfjsLib.Util.transform(vp.transform, it.transform);
    const size = Math.hypot(t[2], t[3]); if (size < 1) continue;
    if (Math.abs(t[1]) > Math.abs(t[0]) * 0.2) continue;              // skip sideways text
    let name = ''; try { name = page.commonObjs.get(it.fontName)?.name || ''; } catch {}
    // split items that contain big runs of spaces (some PDFs write a whole row as one item)
    const parts = it.str.split(/(\s{3,})/); let off = 0; const per = (it.width * vp.scale) / Math.max(1, it.str.length);
    for (const s of parts) { if (s.trim()) items.push({ s: s.trim(), x: t[4] + off * per, x2: t[4] + (off + s.length) * per, y: t[5], size, bold: /bold|black|heavy|semibold/i.test(name) }); off += s.length; }
  }
  if (!items.length) return { rows: [], cols: 0 };
  // rows: cluster by baseline
  items.sort((a, b) => a.y - b.y || a.x - b.x);
  const rows = [];
  for (const it of items) {
    const r = rows[rows.length - 1];
    if (r && Math.abs(r.y - it.y) < Math.max(r.size, it.size) * 0.45) { r.items.push(it); r.size = Math.max(r.size, it.size); }
    else rows.push({ y: it.y, size: it.size, items: [it] });
  }
  // merge words in a row that are close together into phrases
  for (const r of rows) {
    r.items.sort((a, b) => a.x - b.x);
    const out = [];
    for (const it of r.items) {
      const last = out[out.length - 1];
      if (last && it.x - last.x2 < Math.max(it.size, last.size) * 0.9) { last.s += (it.x - last.x2 > it.size * 0.12 ? ' ' : '') + it.s; last.x2 = it.x2; last.bold = last.bold && it.bold; }
      else out.push({ ...it });
    }
    r.items = out;
  }
  // tables = runs of consecutive rows with several phrases; each table gets its own columns from the x positions
  // of its phrases (projection profile), so paragraphs above or below don't glue the columns together
  const W = Math.ceil(vp.width) + 2;
  const avgSize = rows.reduce((t, r) => t + r.size, 0) / rows.length;
  const blocks = []; let blk = null;
  for (const r of rows) {
    if (r.items.length > 1) { if (!blk) blocks.push(blk = []); blk.push(r); }
    else blk = null;
  }
  const colsOf = new Map();   // row -> function(item) -> column index
  let maxCols = 1;
  for (const rs of blocks) {
    const cover = new Uint16Array(W);
    for (const r of rs) for (const it of r.items) for (let x = Math.max(0, Math.floor(it.x)); x < Math.min(W, Math.ceil(it.x2)); x++) cover[x]++;
    const bounds = []; let s0 = -1;
    for (let x = 0; x < W; x++) { if (cover[x] && s0 < 0) s0 = x; if ((!cover[x] || x === W - 1) && s0 >= 0) { bounds.push([s0, x]); s0 = -1; } }
    const cols = [];
    for (const bd of bounds) { const c = cols[cols.length - 1]; if (c && bd[0] - c[1] < Math.max(4, avgSize * 0.5)) c[1] = bd[1]; else cols.push([...bd]); }
    const colOf = (it) => { const cx = (it.x + it.x2) / 2; let best = 0, bd = Infinity; cols.forEach((c, k) => { const d = cx < c[0] ? c[0] - cx : cx > c[1] ? cx - c[1] : 0; if (d < bd) { bd = d; best = k; } }); return best; };
    rs.forEach(r => colsOf.set(r, colOf));
    maxCols = Math.max(maxCols, cols.length);
  }
  const grid = rows.map(r => {
    const colOf = colsOf.get(r) || (() => 0);
    const line = [];
    for (const it of r.items) { const k = colOf(it); line[k] = line[k] ? { v: line[k].v + ' ' + it.s, bold: line[k].bold && it.bold } : { v: it.s, bold: it.bold }; }
    return line;
  });
  return { rows: grid, cols: maxCols };
}
const NUM = /^[-+(]?(?:₹|rs\.?|\$|€|£)?\s?\d{1,3}(?:[,\s]\d{2,3})*(?:\.\d+)?\)?%?$|^[-+]?\d+(?:\.\d+)?%?$/i;
function cellValue(s) {
  const t = s.trim();
  if (NUM.test(t)) {
    const neg = /^\(.*\)$/.test(t) || t.startsWith('-');
    const pctv = t.endsWith('%');
    const n = parseFloat(t.replace(/[^\d.]/g, ''));
    if (Number.isFinite(n)) return { v: (neg ? -n : n) / (pctv ? 100 : 1), fmt: pctv ? '0.0%' : /\.\d{2}\b/.test(t) ? '#,##0.00' : /,/.test(t) ? '#,##0' : undefined };
  }
  return { v: t };
}

export async function toExcel() {
  if (!S.doc) return;
  const s = readSettings('xlsx', { layout: 'sheets' });
  const v = await BTS.dialog({
    title: 'PDF to Excel', width: 480,
    body: `<p class="dlg-p">Rebuilds tables from where the text sits on each page. Works best for PDFs made on a computer (for scans, use Recognize text first).</p>
      <div class="opt-list">
        <label class="opt"><input type="radio" name="xl" value="sheets" ${s.layout !== 'one' ? 'checked' : ''}><span><b>One sheet per page</b></span></label>
        <label class="opt"><input type="radio" name="xl" value="one" ${s.layout === 'one' ? 'checked' : ''}><span><b>Everything on one sheet</b><small>Pages follow each other.</small></span></label>
      </div>${pagesField('xl-pages')}`,
    onOpen: (r) => wirePagesField(r, 'xl-pages'),
    buttons: [{ label: 'Cancel', value: null }, { label: 'Convert', primary: true, value: (r) => { try { return { layout: r.querySelector('input[name="xl"]:checked').value, pages: readPages(r, 'xl-pages') }; } catch (e) { BTS.toast(e.message, { error: true }); return null; } } }],
  });
  if (!v) return;
  writeSettings('xlsx', { layout: v.layout });
  const h = progress('Converting to Excel', 'Reading the pages…');
  try {
    const bytes = await buildXlsx(v.pages, v.layout, h);
    h.close();
    await IO.saveBytes(`${baseName()}.xlsx`, bytes, 'Excel workbook', 'xlsx');
  } catch (e) { h.close(); if (!(e instanceof Cancelled)) BTS.toast('Couldn’t convert: ' + (e.message || e), { error: true }); }
}
export async function buildXlsx(pages, layout = 'sheets', h = { set() {}, cancelled: false }) {
  const ExcelJS = await loadScript('exceljs.min.js', 'ExcelJS');
  const wb = new ExcelJS.Workbook(); wb.creator = BTS.userName || 'BTS PDF'; wb.title = S.meta?.info?.Title || BTS.title;
  let ws = null, rowAt = 1, cells = 0;
  const widths = new Map();
  for (const [j, i] of pages.entries()) {
    if (h.cancelled) throw new Cancelled();
    h.set(j / pages.length, `Reading page ${i + 1}…`);
    const page = S.pages[i].proxy; await page.getOperatorList();
    const { rows } = pageTable(await page.getTextContent(), page);
    if (layout !== 'one' || !ws) { ws = wb.addWorksheet(layout === 'one' ? 'PDF' : `Page ${i + 1}`); rowAt = 1; widths.clear(); }
    else if (rows.length) rowAt++;
    for (const line of rows) {
      const row = ws.getRow(rowAt++);
      line.forEach((c, k) => {
        if (!c) return; const cv = cellValue(c.v); const cell = row.getCell(k + 1);
        cell.value = cv.v; if (cv.fmt) cell.numFmt = cv.fmt; if (c.bold) cell.font = { bold: true };
        widths.set(k, Math.max(widths.get(k) || 8, Math.min(60, String(c.v).length + 2))); cells++;
      });
      row.commit?.();
    }
    widths.forEach((w, k) => { ws.getColumn(k + 1).width = w; });
    await nextFrame();
  }
  if (!cells) throw new Error('No text was found. If the PDF is scanned, use Recognize text first.');
  return new Uint8Array(await wb.xlsx.writeBuffer());
}

/* ======================= PDF → pictures ======================= */
export async function toImages() {
  if (!S.doc) return;
  const s = readSettings('img', { fmt: 'png', dpi: 150, q: 90 });
  const v = await BTS.dialog({
    title: 'Save pages as pictures', width: 460,
    body: `<div class="stp-row"><div class="field grow"><label for="im-f">Format</label><select id="im-f" class="rsel"><option value="png">PNG (sharp, larger)</option><option value="jpeg">JPEG (photos, smaller)</option></select></div>
      <div class="field grow"><label for="im-d">Resolution</label><select id="im-d" class="rsel"><option value="72">72 dpi (screen)</option><option value="150">150 dpi (good)</option><option value="200">200 dpi</option><option value="300">300 dpi (print)</option></select></div></div>
      <div class="field im-q"><label>JPEG quality: <b id="im-qv">${s.q}</b>%</label><input type="range" id="im-q" min="40" max="100" value="${s.q}"></div>
      ${pagesField('im-pages')}<p class="dlg-p small">Several pages are saved together in one .zip file.</p>`,
    onOpen: (r) => {
      $('#im-f', r).value = s.fmt; $('#im-d', r).value = String(s.dpi); wirePagesField(r, 'im-pages');
      const sync = () => { $('.im-q', r).hidden = $('#im-f', r).value !== 'jpeg'; $('#im-qv', r).textContent = $('#im-q', r).value; };
      r.addEventListener('input', sync); r.addEventListener('change', sync); sync();
    },
    buttons: [{ label: 'Cancel', value: null }, { label: 'Save', primary: true, value: (r) => { try { return { fmt: $('#im-f', r).value, dpi: +$('#im-d', r).value, q: +$('#im-q', r).value, pages: readPages(r, 'im-pages') }; } catch (e) { BTS.toast(e.message, { error: true }); return null; } } }],
  });
  if (!v) return;
  writeSettings('img', { fmt: v.fmt, dpi: v.dpi, q: v.q });
  const h = progress('Saving pictures', 'Drawing the pages…');
  try {
    const out = await buildImages(v, h);
    h.close();
    const ext = v.fmt === 'png' ? 'png' : 'jpg';
    if (out.length === 1) await IO.saveBytes(`${baseName()} - page ${v.pages[0] + 1}.${ext}`, out[0].data, v.fmt === 'png' ? 'PNG image' : 'JPEG image', ext);
    else await IO.saveBytes(`${baseName()} - pages.zip`, await zipFiles(out), 'ZIP archive', 'zip');
  } catch (e) { h.close(); if (!(e instanceof Cancelled)) BTS.toast('Couldn’t save the pictures: ' + (e.message || e), { error: true }); }
}
export async function buildImages({ fmt = 'png', dpi = 150, q = 90, pages }, h = { set() {}, cancelled: false }) {
  const src = await savedCopy(); const out = [];
  const ext = fmt === 'png' ? 'png' : 'jpg'; const digits = String(src.numPages).length;
  try {
    for (const [j, i] of pages.entries()) {
      if (h.cancelled) throw new Cancelled();
      h.set(j / pages.length, `Page ${i + 1}…`);
      const proxy = await src.getPage(i + 1);
      const { canvas } = await renderToCanvas(proxy, dpi, { maxPx: 9000 });
      const data = await canvasBytes(canvas, fmt === 'png' ? 'image/png' : 'image/jpeg', q / 100);
      canvas.width = canvas.height = 0; proxy.cleanup();
      out.push({ name: `${baseName()} - page ${String(i + 1).padStart(digits, '0')}.${ext}`, data });
      await nextFrame();
    }
  } finally { src.destroy(); }
  return out;
}
async function zipFiles(files) {
  const JSZip = await loadScript('jszip.min.js', 'JSZip');
  const z = new JSZip(); files.forEach(f => z.file(f.name, f.data));
  return z.generateAsync({ type: 'uint8array', compression: 'STORE' });
}

/* ======================= PDF → PowerPoint ======================= */
export async function toPowerPoint() {
  if (!S.doc) return;
  const v = await BTS.dialog({
    title: 'PDF to PowerPoint', width: 460,
    body: `<p class="dlg-p">Each page becomes a slide showing the page as a picture. The page’s text is put in the slide notes so you can copy it.</p>
      <div class="field"><label for="pp-d">Picture quality</label><select id="pp-d" class="rsel"><option value="110">Standard (smaller file)</option><option value="160" selected>High</option><option value="220">Very high</option></select></div>
      ${pagesField('pp-pages')}`,
    onOpen: (r) => wirePagesField(r, 'pp-pages'),
    buttons: [{ label: 'Cancel', value: null }, { label: 'Convert', primary: true, value: (r) => { try { return { dpi: +$('#pp-d', r).value, pages: readPages(r, 'pp-pages') }; } catch (e) { BTS.toast(e.message, { error: true }); return null; } } }],
  });
  if (!v) return;
  const h = progress('Converting to PowerPoint', 'Drawing the pages…');
  try {
    const bytes = await buildPptx(v, h); h.close();
    const path = await IO.saveBytes(`${baseName()}.pptx`, bytes, 'PowerPoint presentation', 'pptx', { quiet: true });
    if (typeof path === 'string') {
      const go = await BTS.dialog({ title: 'Presentation ready', body: `<p class="dlg-p">Saved <b>${esc(path.split(/[/\\]/).pop())}</b> (${fmtSize(bytes.length)}).</p>`, buttons: [{ label: 'Close', value: false }, { label: 'Open in BTS Slides', primary: true, value: true }] });
      if (go) bts.openApp('slides', path);
    }
  } catch (e) { h.close(); if (!(e instanceof Cancelled)) BTS.toast('Couldn’t convert: ' + (e.message || e), { error: true }); }
}
export async function buildPptx({ dpi = 160, pages }, h = { set() {}, cancelled: false }) {
  const PptxGenJS = await loadScript('pptxgen.bundle.js', 'PptxGenJS');
  const src = await savedCopy();
  try {
    const first = (await src.getPage(pages[0] + 1)).getViewport({ scale: 1 });
    const pptx = new PptxGenJS();
    const IN = (pt) => pt / 72;
    pptx.defineLayout({ name: 'PDF', width: IN(first.width), height: IN(first.height) }); pptx.layout = 'PDF';
    pptx.title = S.meta?.info?.Title || BTS.title; pptx.author = BTS.userName || 'BTS PDF';
    for (const [j, i] of pages.entries()) {
      if (h.cancelled) throw new Cancelled();
      h.set(j / pages.length, `Slide ${j + 1} of ${pages.length}…`);
      const proxy = await src.getPage(i + 1);
      const vp = proxy.getViewport({ scale: 1, rotation: proxy.rotate });
      const { canvas } = await renderToCanvas(proxy, dpi);
      const url = canvas.toDataURL('image/jpeg', 0.88); canvas.width = canvas.height = 0;
      const slide = pptx.addSlide();
      // fit the page inside the slide (pages of another size are centred)
      const k = Math.min(first.width / vp.width, first.height / vp.height);
      const w = vp.width * k, hh = vp.height * k;
      slide.addImage({ data: url, x: IN((first.width - w) / 2), y: IN((first.height - hh) / 2), w: IN(w), h: IN(hh) });
      const tc = await proxy.getTextContent();
      const text = tc.items.map(it => (it.str || '') + (it.hasEOL ? '\n' : '')).join('').replace(/[ \t]+\n/g, '\n').trim();
      if (text) slide.addNotes(text.slice(0, 20000));
      proxy.cleanup(); await nextFrame();
    }
    h.set(0.98, 'Saving…');
    return new Uint8Array(await pptx.write({ outputType: 'uint8array' }));
  } finally { src.destroy(); }
}

/* BTS PDF — Flatten: turn form fields, comments/annotations made in other apps, and annotations added in BTS PDF into
 * ordinary page content, so they look the same everywhere and can't be changed or removed with a click. */
import { S, $, loadPdfLib } from './state.js';
import * as IO from './io.js';
import { commit, readSettings, writeSettings } from './doctools.js';

export async function flattenDialog() {
  if (!S.doc) return;
  let nf = 0, na = 0;
  for (const p of S.pages) { try { const a = p.annotsCache || await p.proxy.getAnnotations({ intent: 'display' }); nf += a.filter(x => x.subtype === 'Widget').length; na += a.filter(x => !['Widget', 'Link', 'Popup'].includes(x.subtype)).length; } catch {} }
  const s = readSettings('flatten', { forms: true, annots: true, bts: true });
  const v = await BTS.dialog({
    title: 'Flatten', width: 470,
    body: `<p class="dlg-p">Makes these part of the page: they will print and show the same in every PDF reader, but can’t be edited any more.</p>
      <div class="opt-list tight">
        <label class="check"><input type="checkbox" id="fl-f" ${s.forms ? 'checked' : ''} ${nf ? '' : 'disabled'}> Form fields and their answers <small>(${nf || 'none'})</small></label>
        <label class="check"><input type="checkbox" id="fl-a" ${s.annots ? 'checked' : ''} ${na ? '' : 'disabled'}> Comments and markups already in the PDF <small>(${na || 'none'})</small></label>
        <label class="check"><input type="checkbox" id="fl-b" ${s.bts ? 'checked' : ''} ${S.anns.length ? '' : 'disabled'}> What you added here (highlights, drawings, signatures) <small>(${S.anns.length || 'none'})</small></label>
      </div><p class="dlg-p small">Links stay clickable.</p>`,
    buttons: [{ label: 'Cancel', value: null }, { label: 'Flatten', primary: true, value: (r) => ({ forms: $('#fl-f', r).checked && nf > 0, annots: $('#fl-a', r).checked && na > 0, bts: $('#fl-b', r).checked && S.anns.length > 0 }) }],
  });
  if (!v) return;
  writeSettings('flatten', v);
  if (!v.forms && !v.annots && !v.bts) return BTS.toast('There is nothing to flatten');
  await flatten(v);
}

export async function flatten({ forms = true, annots = true, bts = true } = {}) {
  const L = await loadPdfLib();
  let bytes;
  if (bts) bytes = await IO.buildAnnotatedPdf();
  else bytes = await IO.buildBaseBytes();
  const doc = await L.PDFDocument.load(bytes, { updateMetadata: false });
  const N = (n) => L.PDFName.of(n); const ctx = doc.context;
  let count = 0;
  if (forms) {
    const form = doc.getForm(); const n = form.getFields().length;
    if (n) {
      try { form.flatten({ updateFieldAppearances: true }); }
      catch { try { form.flatten({ updateFieldAppearances: false }); } catch (e) { console.warn(e); } }
      count += n;
    }
  }
  if (annots) for (const page of doc.getPages()) {
    const arr = page.node.Annots(); if (!arr) continue;
    for (let i = arr.size() - 1; i >= 0; i--) {
      const a = arr.lookupMaybe(i, L.PDFDict); if (!a) continue;
      const sub = a.get(N('Subtype'))?.toString();
      if (sub === '/Link' || sub === '/Widget') continue;
      const flags = a.lookup(N('F'))?.asNumber?.() || 0;
      if (sub !== '/Popup' && !(flags & 2)) {
        let ap = a.lookupMaybe(N('AP'), L.PDFDict)?.lookup(N('N'));
        if (ap instanceof L.PDFDict && !(ap instanceof L.PDFStream)) { const as = a.lookup(N('AS')); ap = as ? ap.lookup(as) : null; }
        const apRef = a.lookupMaybe(N('AP'), L.PDFDict)?.get(N('N'));
        if (ap instanceof L.PDFStream) {
          const rect = a.lookupMaybe(N('Rect'), L.PDFArray)?.asArray().map(x => x.asNumber());
          const bb = ap.dict.lookupMaybe(N('BBox'), L.PDFArray)?.asArray().map(x => x.asNumber());
          const m = ap.dict.lookupMaybe(N('Matrix'), L.PDFArray)?.asArray().map(x => x.asNumber()) || [1, 0, 0, 1, 0, 0];
          if (rect && bb) {
            const pts = [[bb[0], bb[1]], [bb[2], bb[1]], [bb[0], bb[3]], [bb[2], bb[3]]].map(([x, y]) => [m[0] * x + m[2] * y + m[4], m[1] * x + m[3] * y + m[5]]);
            const xs = pts.map(p => p[0]), ys = pts.map(p => p[1]);
            const tx0 = Math.min(...xs), ty0 = Math.min(...ys), tw = Math.max(...xs) - tx0 || 1, th = Math.max(...ys) - ty0 || 1;
            const rx = Math.min(rect[0], rect[2]), ry = Math.min(rect[1], rect[3]), rw = Math.abs(rect[2] - rect[0]), rh = Math.abs(rect[3] - rect[1]);
            const sx = rw / tw, sy = rh / th;
            const ref = apRef instanceof L.PDFRef ? apRef : ctx.register(ap);
            if (!ap.dict.has(N('Subtype'))) { ap.dict.set(N('Type'), N('XObject')); ap.dict.set(N('Subtype'), N('Form')); }
            const name = page.node.newXObject('Flat', ref);
            page.pushOperators(L.pushGraphicsState(), L.concatTransformationMatrix(sx, 0, 0, sy, rx - tx0 * sx, ry - ty0 * sy), L.drawObject(name), L.popGraphicsState());
            count++;
          }
        }
      }
      arr.remove(i);
    }
  }
  // drop references to annotations that no longer exist (pdf-lib's form flattening leaves some behind)
  for (const page of doc.getPages()) {
    const arr = page.node.Annots(); if (!arr) continue;
    for (let i = arr.size() - 1; i >= 0; i--) { const r = arr.get(i); if (r instanceof L.PDFRef && !ctx.lookup(r)) arr.remove(i); }
    if (!arr.size()) page.node.delete(N('Annots'));
  }
  const af = doc.catalog.lookupMaybe(N('AcroForm'), L.PDFDict); if (forms && af && !(af.lookupMaybe(N('Fields'), L.PDFArray)?.size())) doc.catalog.delete(N('AcroForm'));
  await commit(await doc.save({ useObjectStreams: false }), `Flattened ${count || 'all'} item${count === 1 ? '' : 's'} · Ctrl+Z to undo`, { annMap: (a) => bts ? null : a });
}

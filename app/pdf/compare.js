/* BTS PDF — Compare two PDFs: side by side, word-level differences highlighted (red = removed in the other version,
 * green = added), with a list of changes you can click to jump to. Text is compared; pictures and layout are not. */
import { S, $, $$, esc, pdfjsLib } from './state.js';
import { pageWords } from './textgeo.js';
import { progress, Cancelled, nextFrame } from './ui.js';

const norm = (w) => w.normalize('NFC').replace(/[“”]/g, '"').replace(/[‘’]/g, "'").replace(/[‐-―]/g, '-');

/** Myers diff on two arrays of strings. Returns ops: [{ t: '=', '-', '+', a, b }] (a/b = index). */
export function diff(A, B) {
  let s = 0; while (s < A.length && s < B.length && A[s] === B[s]) s++;
  let ea = A.length, eb = B.length; while (ea > s && eb > s && A[ea - 1] === B[eb - 1]) { ea--; eb--; }
  const a = A.slice(s, ea), b = B.slice(s, eb); const n = a.length, m = b.length;
  const ops = [];
  for (let i = 0; i < s; i++) ops.push({ t: '=', a: i, b: i });
  if (n || m) {
    const max = n + m, off = max; const v = new Int32Array(2 * max + 2); const trace = [];
    let done = false;
    for (let d = 0; d <= max && !done; d++) {
      trace.push(v.slice());
      if (d > 4000) { trace.length = 0; break; }    // too different: fall back below
      for (let k = -d; k <= d; k += 2) {
        let x = (k === -d || (k !== d && v[off + k - 1] < v[off + k + 1])) ? v[off + k + 1] : v[off + k - 1] + 1;
        let y = x - k;
        while (x < n && y < m && a[x] === b[y]) { x++; y++; }
        v[off + k] = x;
        if (x >= n && y >= m) { done = true; break; }
      }
    }
    const mid = [];
    if (!trace.length) { for (let i = 0; i < n; i++) mid.push({ t: '-', a: s + i }); for (let j = 0; j < m; j++) mid.push({ t: '+', b: s + j }); }
    else {
      let x = n, y = m;
      for (let d = trace.length - 1; d >= 0; d--) {
        const vv = trace[d]; const k = x - y;
        const pk = (k === -d || (k !== d && vv[off + k - 1] < vv[off + k + 1])) ? k + 1 : k - 1;
        const px = vv[off + pk], py = px - pk;
        while (x > px && y > py) { mid.push({ t: '=', a: s + x - 1, b: s + y - 1 }); x--; y--; }
        if (d > 0) { if (x === px) mid.push({ t: '+', b: s + py }); else mid.push({ t: '-', a: s + px }); }
        x = px; y = py;
      }
      mid.reverse();
    }
    ops.push(...mid);
  }
  for (let i = 0; i < A.length - ea; i++) ops.push({ t: '=', a: ea + i, b: eb + i });
  return ops;
}
/** Group ops into change hunks. */
export function hunks(ops) {
  const out = []; let cur = null;
  for (const o of ops) {
    if (o.t === '=') { cur = null; continue; }
    if (!cur) out.push(cur = { del: [], ins: [] });
    if (o.t === '-') cur.del.push(o.a); else cur.ins.push(o.b);
  }
  return out;
}

async function docWords(doc, h, label, base, span) {
  const words = [];
  for (let i = 1; i <= doc.numPages; i++) {
    if (h.cancelled) throw new Cancelled();
    h.set(base + span * (i - 1) / doc.numPages, `Reading ${label}, page ${i}…`);
    const pg = await doc.getPage(i);
    for (const w of pageWords(await pg.getTextContent())) words.push({ ...w, p: i - 1, n: norm(w.w) });
    await nextFrame();
  }
  return words;
}

/** Compare the open PDF with bytes of another. Returns { A, B, changes } (also used by tests). */
export async function compareWith(otherBytes, h = { set() {}, cancelled: false }) {
  const opt = { isEvalSupported: false, standardFontDataUrl: new URL('../vendor/pdfjs/standard_fonts/', import.meta.url).href, cMapUrl: new URL('../vendor/pdfjs/cmaps/', import.meta.url).href, cMapPacked: true };
  const other = await pdfjsLib.getDocument({ data: otherBytes.slice(), ...opt }).promise;
  const A = await docWords(S.doc, h, 'this PDF', 0, 0.45);
  const B = await docWords(other, h, 'the other PDF', 0.45, 0.45);
  h.set(0.92, 'Finding differences…'); await nextFrame();
  const ops = diff(A.map(w => w.n), B.map(w => w.n));
  const changes = hunks(ops).map(hk => ({
    del: hk.del.map(i => A[i]), ins: hk.ins.map(i => B[i]),
    kind: hk.del.length && hk.ins.length ? 'changed' : hk.del.length ? 'removed' : 'added',
    pa: hk.del.length ? A[hk.del[0]].p : null, pb: hk.ins.length ? B[hk.ins[0]].p : null,
  }));
  return { other, A, B, changes };
}

/* ======================= viewer ======================= */
let CMP = null;
export async function compareDialog() {
  if (!S.doc) return;
  const f = window.bts?.isDesktop ? await bts.openDialog('pdf') : await BTS.pickFile('.pdf,application/pdf');
  if (!f || f.handledElsewhere) return; if (f.error) return BTS.toast(f.error, { error: true });
  const h = progress('Comparing PDFs', 'Reading…');
  let res;
  try { res = await compareWith(f.data instanceof Uint8Array ? f.data : new Uint8Array(f.data), h); }
  catch (e) { h.close(); if (!(e instanceof Cancelled)) BTS.toast(/password/i.test(e?.name + e?.message) ? 'The other PDF is password-protected — open and unlock it first.' : 'Couldn’t compare: ' + (e.message || e), { error: true, ms: 5000 }); return; }
  h.close();
  await show(res, f.name);
}

export async function show(res, otherName) {
  close();
  const { other, changes } = res;
  const root = document.createElement('div'); root.id = 'compare'; root.tabIndex = 0;
  const counts = { changed: 0, removed: 0, added: 0 }; changes.forEach(c => counts[c.kind]++);
  root.innerHTML = `
    <header class="org-bar">
      <div class="org-title"><b>Compare</b><span class="org-count">${changes.length ? `${changes.length} difference${changes.length === 1 ? '' : 's'} · ${counts.changed} changed · ${counts.removed} removed · ${counts.added} added` : 'No text differences found'}</span></div>
      <div class="org-tools"><span class="cmp-key"><i class="del"></i> Only in this PDF</span><span class="cmp-key"><i class="ins"></i> Only in the other PDF</span></div>
      <div class="org-end"><button class="btn" data-cm="prev" title="Previous difference">${icon('chevron-up', 16)}</button><button class="btn" data-cm="next" title="Next difference">${icon('chevron-down', 16)}</button><button class="btn primary" data-cm="close">Close</button></div>
    </header>
    <div class="cmp-body">
      <div class="cmp-col" data-side="a"><div class="cmp-name">${icon('file-text', 14)} ${esc(BTS.title)} <small>(open now)</small></div><div class="cmp-pages"></div></div>
      <div class="cmp-col" data-side="b"><div class="cmp-name">${icon('file-text', 14)} ${esc(otherName || 'Other PDF')}</div><div class="cmp-pages"></div></div>
      <aside class="cmp-list"><h3>Changes</h3>${changes.length ? '' : '<p class="sb-empty">The text of the two PDFs is the same.</p>'}<ol>${changes.map((c, k) => `<li><button data-ch="${k}"><span class="cmp-tag ${c.kind}">${c.kind}</span><small>Page ${(c.pa ?? c.pb) + 1}</small>
        ${c.del.length ? `<del>${esc(snip(c.del))}</del>` : ''}${c.ins.length ? `<ins>${esc(snip(c.ins))}</ins>` : ''}</button></li>`).join('')}</ol></aside>
    </div>`;
  $('#viewer-wrap').appendChild(root);
  CMP = { root, other, res, at: -1, io: null };
  const width = Math.min(560, ($('.cmp-col', root).clientWidth || 500) - 40);
  const io = CMP.io = new IntersectionObserver(es => es.forEach(e => { if (e.isIntersecting && !e.target.dataset.done) { e.target.dataset.done = 1; drawPage(e.target).catch(() => {}); } }), { root: $('.cmp-body', root), rootMargin: '600px 0px' });
  const addPages = async (side, doc) => {
    const host = $(`[data-side="${side}"] .cmp-pages`, root);
    for (let i = 1; i <= doc.numPages; i++) {
      const pg = await doc.getPage(i); const vp = pg.getViewport({ scale: 1, rotation: pg.rotate }); const k = width / vp.width;
      const d = document.createElement('div'); d.className = 'cmp-page'; d.dataset.side = side; d.dataset.i = i - 1;
      d.style.width = vp.width * k + 'px'; d.style.height = vp.height * k + 'px'; d._pg = pg; d._k = k;
      host.appendChild(d); io.observe(d);
    }
  };
  await addPages('a', S.doc); await addPages('b', other);
  root.addEventListener('click', e => {
    const c = e.target.closest('[data-cm]')?.dataset.cm;
    if (c === 'close') return close();
    if (c === 'next' || c === 'prev') return jump(CMP.at + (c === 'next' ? 1 : -1));
    const ch = e.target.closest('[data-ch]'); if (ch) jump(+ch.dataset.ch);
  });
  root.addEventListener('keydown', e => { if (e.key === 'Escape') { e.preventDefault(); e.stopPropagation(); close(); } if (e.key === 'F3' || e.key === 'n') jump(CMP.at + 1); });
  // keep the two sides scrolling together
  const cols = $$('.cmp-col', root); let lock = false;
  cols.forEach((c, k) => c.addEventListener('scroll', () => { if (lock) return; lock = true; const o = cols[1 - k]; o.scrollTop = c.scrollTop / Math.max(1, c.scrollHeight - c.clientHeight) * (o.scrollHeight - o.clientHeight); requestAnimationFrame(() => lock = false); }, { passive: true }));
  root.focus();
}
const snip = (ws) => { const s = ws.map(w => w.w).join(' '); return s.length > 90 ? s.slice(0, 87) + '…' : s; };

async function drawPage(d) {
  const pg = d._pg, k = d._k; const dpr = Math.min(2, devicePixelRatio || 1);
  const vp = pg.getViewport({ scale: k * dpr, rotation: pg.rotate });
  const c = document.createElement('canvas'); c.width = vp.width; c.height = vp.height;
  await pg.render({ canvasContext: c.getContext('2d'), viewport: vp }).promise;
  d.prepend(c);
  const side = d.dataset.side, i = +d.dataset.i;
  const vp1 = pg.getViewport({ scale: 1, rotation: pg.rotate });
  let html = '';
  CMP.res.changes.forEach((ch, n) => {
    for (const w of side === 'a' ? ch.del : ch.ins) {
      if (w.p !== i) continue;
      for (const b of w.boxes) {
        const p1 = vp1.convertToViewportPoint(b[0], b[1]), p2 = vp1.convertToViewportPoint(b[2], b[3]);
        html += `<i class="cmp-hl ${side === 'a' ? 'del' : 'ins'}" data-n="${n}" style="left:${Math.min(p1[0], p2[0]) / vp1.width * 100}%;top:${Math.min(p1[1], p2[1]) / vp1.height * 100}%;width:${Math.abs(p1[0] - p2[0]) / vp1.width * 100}%;height:${Math.abs(p1[1] - p2[1]) / vp1.height * 100}%"></i>`;
      }
    }
  });
  d.insertAdjacentHTML('beforeend', html);
}

function jump(k) {
  const n = CMP.res.changes.length; if (!n) return;
  CMP.at = (k + n) % n; const ch = CMP.res.changes[CMP.at];
  $$('[data-ch].cur', CMP.root).forEach(b => b.classList.remove('cur'));
  const btn = $(`[data-ch="${CMP.at}"]`, CMP.root); btn.classList.add('cur'); btn.scrollIntoView({ block: 'nearest' });
  const go = (side, w) => {
    if (!w) return; const col = $(`.cmp-col[data-side="${side}"]`, CMP.root);
    const d = $(`.cmp-page[data-side="${side}"][data-i="${w.p}"]`, CMP.root); if (!d) return;
    const vp1 = d._pg.getViewport({ scale: 1, rotation: d._pg.rotate }); const [, y] = vp1.convertToViewportPoint(w.box[0], w.box[3]);
    col.scrollTop = d.offsetTop + y * d._k - col.clientHeight / 3;
  };
  go('a', ch.del[0]); go('b', ch.ins[0]);
  if (!ch.del[0]) go('a', nearest(CMP.res.A, ch.ins[0])); if (!ch.ins[0]) go('b', nearest(CMP.res.B, ch.del[0]));
  requestAnimationFrame(() => { $$('.cmp-hl.flash', CMP.root).forEach(x => x.classList.remove('flash')); $$(`.cmp-hl[data-n="${CMP.at}"]`, CMP.root).forEach(x => x.classList.add('flash')); });
}
const nearest = (list, w) => w ? list.find(x => x.p === w.p) || null : null;
export function close() { if (!CMP) return; CMP.io?.disconnect(); CMP.other?.destroy(); CMP.root.remove(); CMP = null; $('#viewer')?.focus({ preventScroll: true }); }

/* BTS PDF — Bookmarks (outline) editing and hyperlinks.
 * Bookmarks: the sidebar's Bookmarks pane is an editable tree — add (current page / selected text as title), rename,
 *   delete, move up/down, indent/outdent. Links: the Link tool draws a box and links it to a web address or a page;
 *   existing links can be removed. Both are written into the PDF when it is saved (and before any page tool runs),
 *   through IO.saveHooks. */
import { S, $, $$, esc, newId, clientToPdf } from './state.js';
import * as V from './viewer.js';
import * as IO from './io.js';

/* ======================= outline model ======================= */
const OL = { items: null, dirty: false, sel: null, loading: null };   // items: [{ id, title, page, top, url, bold, italic, open, items }]
export const outlineDirty = () => OL.dirty;

async function resolve(it) {
  const node = { id: newId(), title: it.title || 'Untitled', page: null, top: null, url: it.url || null, bold: !!it.bold, italic: !!it.italic, open: !!(it.count > 0 || it.count === undefined), items: [] };
  try {
    let d = it.dest; if (typeof d === 'string') d = await S.doc.getDestination(d);
    if (Array.isArray(d)) {
      node.page = typeof d[0] === 'object' && d[0] ? await S.doc.getPageIndex(d[0]) : (Number.isInteger(d[0]) ? d[0] : 0);
      const k = d[1]?.name; if (k === 'XYZ') node.top = d[3] ?? null; else if (k === 'FitH' || k === 'FitBH') node.top = d[2] ?? null; else if (k === 'FitR') node.top = d[5] ?? null;
    }
  } catch {}
  for (const c of it.items || []) node.items.push(await resolve(c));
  return node;
}
export async function load() {
  if (OL.items) return OL.items;
  OL.loading ||= (async () => {
    let ol = null; try { ol = await S.doc.getOutline(); } catch {}
    const items = []; for (const it of ol || []) items.push(await resolve(it));
    OL.items = items; OL.loading = null; return items;
  })();
  return OL.loading;
}
export function reset() { OL.items = null; OL.dirty = false; OL.sel = null; OL.loading = null; LK.add = []; LK.del = new Set(); }

function find(id, list = OL.items, parent = null) {
  for (let i = 0; i < list.length; i++) { const it = list[i]; if (it.id === id) return { it, list, i, parent }; const r = find(id, it.items, it); if (r) return r; }
  return null;
}
function changed(sel) { OL.dirty = true; if (sel !== undefined) OL.sel = sel; S.modified = true; BTS.markDirty(); render(); }

/* ======================= sidebar UI ======================= */
export async function render() {
  const host = $('#outline'); if (!host || !S.doc) return;
  await load();
  const tools = `<div class="ol-tools" role="toolbar" aria-label="Bookmark tools">
    <button class="rb" data-ol="add" title="Add a bookmark for the current page (uses selected text as the name)">${icon('bookmark-plus', 16)}</button>
    <button class="rb" data-ol="rename" title="Rename (F2)">${icon('pencil', 16)}</button>
    <button class="rb" data-ol="delete" title="Delete (Delete)">${icon('trash-2', 16)}</button>
    <span class="org-sep"></span>
    <button class="rb" data-ol="up" title="Move up (Alt+↑)">${icon('arrow-up', 16)}</button>
    <button class="rb" data-ol="down" title="Move down (Alt+↓)">${icon('arrow-down', 16)}</button>
    <button class="rb" data-ol="out" title="Move out a level (Alt+←)">${icon('outdent', 16)}</button>
    <button class="rb" data-ol="in" title="Move in a level, under the bookmark above (Alt+→)">${icon('indent', 16)}</button>
  </div>`;
  const tree = (list, depth) => `<ul class="ol-list" role="${depth ? 'group' : 'tree'}">${list.map(it => `<li role="treeitem" class="${it.open ? 'open' : ''}" data-id="${it.id}" aria-expanded="${it.items.length ? it.open : ''}">
      <div class="ol-row ${OL.sel === it.id ? 'cur' : ''}" style="padding-left:${6 + depth * 14}px">${it.items.length ? `<button class="ol-tw" data-tw aria-label="Expand">${icon('chevron-right', 14)}</button>` : '<span class="ol-tw sp"></span>'}
      <button class="ol-t" data-go title="${esc(it.title)}${it.page != null ? ' · page ' + (it.page + 1) : ''}" style="${it.bold ? 'font-weight:700;' : ''}${it.italic ? 'font-style:italic;' : ''}">${esc(it.title)}</button>${it.page != null ? `<span class="ol-pg">${it.page + 1}</span>` : ''}</div>
      ${it.items.length ? tree(it.items, depth + 1) : ''}</li>`).join('')}</ul>`;
  host.innerHTML = tools + (OL.items.length ? tree(OL.items, 0) : `<div class="sb-empty">${icon('list-tree', 28)}<b>No bookmarks</b><span>Go to a page and press <b>Add</b> ${icon('bookmark-plus', 14)} to make a table of contents.</span></div>`);
  const none = !OL.sel || !find(OL.sel);
  $$('[data-ol="rename"],[data-ol="delete"],[data-ol="up"],[data-ol="down"],[data-ol="in"],[data-ol="out"]', host).forEach(b => b.disabled = none);
}
export function init() {
  const host = $('#outline');
  host.addEventListener('click', e => {
    const b = e.target.closest('[data-ol]'); if (b) return command(b.dataset.ol);
    const li = e.target.closest('li[data-id]'); if (!li) return;
    const r = find(li.dataset.id); if (!r) return;
    if (e.target.closest('[data-tw]')) { r.it.open = !r.it.open; render(); return; }
    OL.sel = r.it.id; render();
    if (r.it.page != null) V.goTo(Math.min(r.it.page, S.pages.length - 1), { top: r.it.top });
    else if (r.it.url) window.bts?.openExternal ? bts.openExternal(r.it.url) : window.open(r.it.url);
  });
  host.addEventListener('dblclick', e => { const li = e.target.closest('li[data-id]'); if (li && e.target.closest('[data-go]')) { OL.sel = li.dataset.id; rename(); } });
  host.addEventListener('keydown', e => {
    if (e.target.matches('input')) return;
    const k = e.key;
    if (k === 'F2') { e.preventDefault(); command('rename'); }
    else if (k === 'Delete') { e.preventDefault(); command('delete'); }
    else if (e.altKey && k === 'ArrowUp') { e.preventDefault(); command('up'); }
    else if (e.altKey && k === 'ArrowDown') { e.preventDefault(); command('down'); }
    else if (e.altKey && k === 'ArrowLeft') { e.preventDefault(); command('out'); }
    else if (e.altKey && k === 'ArrowRight') { e.preventDefault(); command('in'); }
  });
}
function focusSel() { requestAnimationFrame(() => $(`#outline li[data-id="${OL.sel}"] > .ol-row [data-go]`)?.focus()); }

export async function command(c) {
  if (!S.doc) return;
  await load();
  if (c === 'add') return addBookmark();
  const r = OL.sel && find(OL.sel); if (!r) return;
  const { it, list, i, parent } = r;
  if (c === 'rename') return rename();
  if (c === 'delete') {
    if (it.items.length && !(await BTS.confirm('Delete bookmark', `Delete “${it.title}” and the ${it.items.length} bookmark${it.items.length === 1 ? '' : 's'} inside it?`, 'Delete'))) return;
    list.splice(i, 1); changed(list[i]?.id || list[i - 1]?.id || parent?.id || null); return focusSel();
  }
  if (c === 'up' && i > 0) { [list[i - 1], list[i]] = [list[i], list[i - 1]]; changed(); }
  if (c === 'down' && i < list.length - 1) { [list[i + 1], list[i]] = [list[i], list[i + 1]]; changed(); }
  if (c === 'in' && i > 0) { list.splice(i, 1); const prev = list[i - 1]; prev.items.push(it); prev.open = true; changed(); }
  if (c === 'out' && parent) { list.splice(i, 1); const pr = find(parent.id); pr.list.splice(pr.i + 1, 0, it); changed(); }
  focusSel();
}
export async function addBookmark(title, page = S.cur, top = null) {
  await load();
  const selText = getSelection()?.toString().trim().replace(/\s+/g, ' ').slice(0, 120);
  if (title == null) {
    title = await BTS.prompt('Add bookmark', `Name for the bookmark to page ${page + 1}`, selText || `Page ${page + 1}`);
    if (title == null || !title.trim()) return;
  }
  if (top == null) { const p = S.pages[page]; const vr = $('#viewer').getBoundingClientRect(); const pr = p.el.getBoundingClientRect(); if (pr.top < vr.top) top = Math.round(clientToPdf(p, pr.left + 2, vr.top + 4)[1]); }
  const node = { id: newId(), title: title.trim(), page, top, url: null, bold: false, italic: false, open: true, items: [] };
  // insert after the selected bookmark (same level), else in page order at the top level
  const r = OL.sel && find(OL.sel);
  if (r) r.list.splice(r.i + 1, 0, node);
  else { const k = OL.items.findIndex(x => x.page != null && x.page > page); OL.items.splice(k < 0 ? OL.items.length : k, 0, node); }
  const SBmod = window.BTSPDF?.SB; SBmod?.showSidebar('outline');
  changed(node.id); focusSel();
  BTS.toast('Bookmark added · it is saved in the PDF when you save');
  return node;
}
async function rename() {
  const r = OL.sel && find(OL.sel); if (!r) return;
  const row = $(`#outline li[data-id="${r.it.id}"] > .ol-row [data-go]`); if (!row) return;
  const inp = document.createElement('input'); inp.className = 'rinput ol-edit'; inp.value = r.it.title;
  row.replaceWith(inp); inp.focus(); inp.select();
  let done = false;
  const finish = (ok) => { if (done) return; done = true; if (ok && inp.value.trim() && inp.value.trim() !== r.it.title) { r.it.title = inp.value.trim(); changed(); } else render(); focusSel(); };
  inp.addEventListener('keydown', e => { e.stopPropagation(); if (e.key === 'Enter') finish(true); if (e.key === 'Escape') finish(false); });
  inp.addEventListener('blur', () => finish(true));
}

/* ======================= writing the outline ======================= */
function writeOutline(doc, L) {
  const ctx = doc.context; const pages = doc.getPages(); const N = (n) => L.PDFName.of(n);
  const old = doc.catalog.get(N('Outlines'));
  if (!OL.items.length) { doc.catalog.delete(N('Outlines')); return; }
  const rootRef = ctx.nextRef();
  const count = (list) => list.reduce((s, it) => s + 1 + (it.open ? count(it.items) : 0), 0);
  const build = (list, parentRef) => {
    const refs = list.map(() => ctx.nextRef());
    list.forEach((it, i) => {
      const d = { Title: L.PDFHexString.fromText(it.title), Parent: parentRef };
      if (i > 0) d.Prev = refs[i - 1]; if (i < list.length - 1) d.Next = refs[i + 1];
      if (it.page != null && pages[it.page]) d.Dest = [pages[Math.min(it.page, pages.length - 1)].ref, N('XYZ'), null, it.top == null ? null : it.top, null];
      else if (it.url) d.A = { S: 'URI', URI: L.PDFString.of(it.url) };
      if (it.items.length) { const kids = build(it.items, refs[i]); d.First = kids[0]; d.Last = kids[kids.length - 1]; d.Count = it.open ? count(it.items) : -it.items.length; }
      if (it.bold || it.italic) d.F = (it.italic ? 1 : 0) | (it.bold ? 2 : 0);
      ctx.assign(refs[i], ctx.obj(d));
    });
    return refs;
  };
  const top = build(OL.items, rootRef);
  ctx.assign(rootRef, ctx.obj({ Type: 'Outlines', First: top[0], Last: top[top.length - 1], Count: count(OL.items) }));
  doc.catalog.set(N('Outlines'), rootRef);
  if (old instanceof L.PDFRef) ctx.delete(old);
  if (!doc.catalog.get(N('PageMode'))) doc.catalog.set(N('PageMode'), N('UseOutlines'));
}

/* ======================= links ======================= */
const LK = { add: [], del: new Set() };   // add: [{ id, p, r, url | page }]; del: pdf.js annotation ids ("12R")
export const linksPending = () => LK.add.length > 0 || LK.del.size > 0;

function linkLayer(p) {
  const show = S.tool === 'link';
  $('.lkLayer', p.el)?.remove();
  if (!show) return;
  const l = document.createElement('div'); l.className = 'lkLayer'; p.el.appendChild(l);
  const box = (r) => { const a = p.vp1.convertToViewportPoint(r[0], r[1]), b = p.vp1.convertToViewportPoint(r[2], r[3]); return `left:${Math.min(a[0], b[0]) / p.vp1.width * 100}%;top:${Math.min(a[1], b[1]) / p.vp1.height * 100}%;width:${Math.abs(a[0] - b[0]) / p.vp1.width * 100}%;height:${Math.abs(a[1] - b[1]) / p.vp1.height * 100}%`; };
  let html = '';
  for (const a of (p.annotsCache || []).filter(a => a.subtype === 'Link' && a.rect && !LK.del.has(a.id))) html += `<div class="lk-box old" style="${box(a.rect)}" title="${esc(a.url || a.unsafeUrl || 'Link to a page')}"><button class="rd-x" data-unlink="${a.id}" title="Remove this link">×</button></div>`;
  for (const k of LK.add.filter(k => k.p === p.i)) html += `<div class="lk-box new" style="${box(k.r)}" title="${esc(k.url || 'Page ' + (k.page + 1))}"><span>${esc(k.url ? k.url.replace(/^https?:\/\//, '') : 'Page ' + (k.page + 1))}</span><button class="rd-x" data-unlink="${k.id}" title="Remove this link">×</button></div>`;
  l.innerHTML = html;
}
export const renderLinks = () => S.pages.forEach(p => { if (p.canvas || $('.lkLayer', p.el)) linkLayer(p); });
V.hooks.pageRendered.push(p => { if (S.tool === 'link') { if (!p.annotsCache) p.proxy.getAnnotations({ intent: 'display' }).then(a => { p.annotsCache = a; linkLayer(p); }).catch(() => {}); else linkLayer(p); } });
V.hooks.layout.push(() => { if (S.tool === 'link' || $('.lkLayer')) renderLinks(); });

export function initLinks() {
  const host = $('#pages');
  host.addEventListener('pointerdown', e => {
    const un = e.target.closest('[data-unlink]');
    if (un) { e.preventDefault(); e.stopPropagation(); const id = un.dataset.unlink; const n = LK.add.length; LK.add = LK.add.filter(k => k.id !== id); if (LK.add.length === n) LK.del.add(id); S.modified = true; BTS.markDirty(); renderLinks(); return; }
    if (S.tool !== 'link' || e.button !== 0) return;
    const pe = e.target.closest('.page'); if (!pe) return;
    const p = S.pages[+pe.dataset.i]; e.preventDefault(); e.stopPropagation();
    const P0 = clientToPdf(p, e.clientX, e.clientY); let r = [...P0, ...P0];
    const ghost = document.createElement('div'); ghost.className = 'lk-box new draft'; let l = $('.lkLayer', pe); if (!l) { l = document.createElement('div'); l.className = 'lkLayer'; pe.appendChild(l); } l.appendChild(ghost);
    try { pe.setPointerCapture(e.pointerId); } catch {}
    const mv = (ev) => {
      const P = clientToPdf(p, ev.clientX, ev.clientY); r = [Math.min(P0[0], P[0]), Math.min(P0[1], P[1]), Math.max(P0[0], P[0]), Math.max(P0[1], P[1])];
      const a = p.vp1.convertToViewportPoint(r[0], r[1]), b = p.vp1.convertToViewportPoint(r[2], r[3]);
      ghost.style.cssText = `left:${Math.min(a[0], b[0]) / p.vp1.width * 100}%;top:${Math.min(a[1], b[1]) / p.vp1.height * 100}%;width:${Math.abs(a[0] - b[0]) / p.vp1.width * 100}%;height:${Math.abs(a[1] - b[1]) / p.vp1.height * 100}%`;
    };
    const up = async () => {
      pe.removeEventListener('pointermove', mv); pe.removeEventListener('pointerup', up);
      if ((r[2] - r[0]) * S.scale < 6 || (r[3] - r[1]) * S.scale < 6) { ghost.remove(); return BTS.toast('Drag a box over the text or picture that should be the link'); }
      const t = await linkTargetDialog(); ghost.remove();
      if (!t) return;
      addLink(p.i, r.map(n => +n.toFixed(2)), t);
    };
    pe.addEventListener('pointermove', mv); pe.addEventListener('pointerup', up);
  }, true);
}
export function addLink(p, r, t) { LK.add.push({ id: newId(), p, r, ...t }); S.modified = true; BTS.markDirty(); renderLinks(); BTS.toast(t.url ? 'Link added' : `Link to page ${t.page + 1} added`); }
async function linkTargetDialog() {
  return BTS.dialog({
    title: 'Add link', width: 440,
    body: `<div class="opt-list">
      <label class="opt"><input type="radio" name="lk" value="url" checked><span><b>Web address or e-mail</b><input id="lk-url" class="rinput wide" placeholder="https://example.com" spellcheck="false"></span></label>
      <label class="opt"><input type="radio" name="lk" value="page"><span><b>A page in this PDF</b><input id="lk-page" class="rinput" type="number" min="1" max="${S.pages.length}" value="1" style="width:90px"></span></label></div>
      <p class="dlg-err" id="lk-err" role="alert"></p>`,
    onOpen: (r) => { $('#lk-page', r).addEventListener('focus', () => r.querySelector('input[value="page"]').checked = true); $('#lk-url', r).addEventListener('focus', () => r.querySelector('input[value="url"]').checked = true); },
    buttons: [{ label: 'Cancel', value: null }, {
      label: 'Add link', primary: true,
      validate: (r) => { const k = r.querySelector('input[name="lk"]:checked').value; if (k === 'url' && !$('#lk-url', r).value.trim()) { $('#lk-err', r).textContent = 'Type a web address.'; return false; } const n = +$('#lk-page', r).value; if (k === 'page' && !(n >= 1 && n <= S.pages.length)) { $('#lk-err', r).textContent = `Choose a page from 1 to ${S.pages.length}.`; return false; } return true; },
      value: (r) => { const k = r.querySelector('input[name="lk"]:checked').value; if (k === 'page') return { page: +$('#lk-page', r).value - 1 }; let u = $('#lk-url', r).value.trim(); if (/^[^@\s]+@[^@\s]+\.\w+$/.test(u)) u = 'mailto:' + u; else if (!/^[a-z][a-z0-9+.-]*:/i.test(u)) u = 'https://' + u; return { url: u }; },
    }],
  });
}
function writeLinks(doc, L) {
  const ctx = doc.context; const pages = doc.getPages(); const N = (n) => L.PDFName.of(n);
  if (LK.del.size) for (const page of pages) {
    const annots = page.node.Annots(); if (!annots) continue;
    for (let i = annots.size() - 1; i >= 0; i--) { const r = annots.get(i); if (r instanceof L.PDFRef && LK.del.has(`${r.objectNumber}R`) || (r instanceof L.PDFRef && LK.del.has(`${r.objectNumber}R${r.generationNumber ? r.generationNumber : ''}`))) annots.remove(i); }
  }
  for (const k of LK.add) {
    const page = pages[k.p]; if (!page) continue;
    const d = { Type: 'Annot', Subtype: 'Link', Rect: k.r, Border: [0, 0, 0], F: 4 };
    if (k.url) d.A = { S: 'URI', URI: L.PDFString.of(k.url) };
    else d.Dest = [pages[Math.min(k.page, pages.length - 1)].ref, N('Fit')];
    const ref = ctx.register(ctx.obj(d));
    let annots = page.node.Annots(); if (!annots) { annots = ctx.obj([]); page.node.set(N('Annots'), annots); }
    annots.push(ref);
  }
}

/* save hook: written into every rebuilt copy of the PDF */
IO.saveHooks.push({
  pending: () => OL.dirty || linksPending(),
  apply: (doc, L) => { if (OL.dirty && OL.items) writeOutline(doc, L); if (linksPending()) writeLinks(doc, L); },
  // after the document is reloaded from bytes that already contain the changes
  reset: () => { reset(); },
});
export function onToolChange() { renderLinks(); if (S.tool !== 'link') $$('.lkLayer').forEach(l => l.remove()); }

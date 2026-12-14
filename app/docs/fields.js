/* BTS Docs 1.4 — Bookmarks, cross-references, index (XE / INDEX), endnotes and line numbers.
 *  Bookmark:        <span class="bm" id="Name" data-bm="Name">text</span>  (or .bm.bm-pt, empty, for a point)
 *  Cross-reference: <span class="xref" contenteditable="false" data-ref="targetId" data-rt="heading|bookmark|Figure|Table|Equation|footnote|endnote" data-rk="text|caption|label|captext|number|page|above" data-h="1">cached</span>
 *  Index entry:     <span class="xe" contenteditable="false" data-xe="Main" data-xs="Sub" data-xsee="" data-xb data-xi></span>
 *  Index:           <div class="idx" contenteditable="false" data-cols="2" data-rn="1" data-hd="1">…</div>
 *  Endnote:         <sup class="en-ref" contenteditable="false" data-en="id" data-text="…">i</sup>
 *  Line numbers:    D.design.lineNumbers = { restart: 'continuous'|'page', countBy, start, distance(cm) }; p.ln-sup suppresses. */
(function () {
  const D = window.Docs; const { $, $$ } = D; const esc = BTS.esc;
  D.cmds = D.cmds || {}; D.lateInits = D.lateInits || [];
  const C = D.cmds;

  /* ---------- helpers ---------- */
  const scale = () => { const dr = D.doc.getBoundingClientRect(); return { dr, s: dr.height / (D.doc.offsetHeight || 1) || 1 }; };
  const pageOfY = (y) => { let p = 1; D.pages.forEach((b, i) => { if (y >= b) p = i + 1; }); return p; };
  /** Page number at a node (works for hidden or empty inline elements too). */
  D.pageAtNode = (n) => {
    let rect = null;
    try { if (n.nodeType === 1 && n.getBoundingClientRect().height) rect = n.getBoundingClientRect(); } catch { }
    if (!rect) { try { const r = document.createRange(); r.setStartBefore(n); r.collapse(true); rect = r.getClientRects()[0] || null; } catch { } }
    if (!rect || !rect.height) { const b = D.blockOf(n) || n.parentElement; rect = b ? b.getBoundingClientRect() : null; }
    if (!rect) return 1;
    const { dr, s } = scale(); return pageOfY((rect.top - dr.top) / s + 1);
  };
  /** Insert an inline element at the caret (collapses a selection to its end) and put the caret after it. */
  D.insertInline = (el, keepSel) => {
    const r = D.ensureSel(); if (!D.rootOf(r.startContainer)) return;
    if (!keepSel) r.collapse(false);
    r.insertNode(el);
    const after = document.createTextNode(''); el.after(after);
    D.setCaret(el.parentNode, [...el.parentNode.childNodes].indexOf(el) + 1);
  };
  const ROMAN = (n) => { const v = [[1000, 'm'], [900, 'cm'], [500, 'd'], [400, 'cd'], [100, 'c'], [90, 'xc'], [50, 'l'], [40, 'xl'], [10, 'x'], [9, 'ix'], [5, 'v'], [4, 'iv'], [1, 'i']]; let s = ''; for (const [k, r] of v) while (n >= k) { s += r; n -= k; } return s; };
  D.roman = ROMAN;

  /* ================= bookmarks ================= */
  const BM_NAME = /^[A-Za-z][A-Za-z0-9_]{0,39}$/;
  D.bookmarks = () => $$('.bm', D.doc).filter(b => !b.closest('del.tc-del'));
  D.addBookmark = (name) => {
    D.change(() => {
      $$('.bm', D.doc).filter(b => b.dataset.bm === name).forEach(b => b.classList.contains('bm-pt') ? b.remove() : D.unwrap(b));
      const r = D.ensureSel(); const sb = D.blockOf(r.startContainer), eb = D.blockOf(r.endContainer);
      const sp = document.createElement('span'); sp.id = name; sp.dataset.bm = name;
      if (!r.collapsed && sb && sb === eb && D.doc.contains(r.commonAncestorContainer)) {
        sp.className = 'bm'; sp.appendChild(r.extractContents()); r.insertNode(sp);
        const nr = document.createRange(); nr.selectNodeContents(sp); const s = getSelection(); s.removeAllRanges(); s.addRange(nr);
      } else { sp.className = 'bm bm-pt'; sp.contentEditable = 'false'; r.collapse(true); r.insertNode(sp); D.setCaret(sp.parentNode, [...sp.parentNode.childNodes].indexOf(sp) + 1); }
    });
  };
  D.bookmarkDialog = async () => {
    const sv = D.saveSel(); const r0 = D.range() || D.lastRange();
    const guess = (r0 && !r0.collapsed ? r0.toString() : '').replace(/[^A-Za-z0-9_]+/g, '_').replace(/^[^A-Za-z]+/, '').slice(0, 40);
    const body = document.createElement('div'); body.className = 'bm-dlg';
    let sortBy = 'name';
    const render = () => {
      const list = D.bookmarks().map(b => ({ name: b.dataset.bm, el: b }));
      if (sortBy === 'name') list.sort((a, b) => a.name.localeCompare(b.name));
      $('.bm-list', body).innerHTML = list.length ? list.map(x => `<button class="bm-item" data-n="${esc(x.name)}">${icon('bookmark', 14)}<span>${esc(x.name)}</span><small>${esc((x.el.textContent || '').trim().slice(0, 40) || 'point in text')} · page ${D.pageAtNode(x.el)}</small></button>`).join('') : '<div class="empty-note" style="padding:12px">No bookmarks yet. Type a name and click Add.</div>';
    };
    body.innerHTML = `<div class="field"><label>Bookmark name</label><input id="bm-name" value="${esc(guess)}" spellcheck="false" placeholder="e.g. Results_table"></div>
      <div class="bm-list"></div>
      <div class="bm-row"><span class="rlbl">Sort by</span><label class="check"><input type="radio" name="bm-sort" value="name" checked> Name</label><label class="check"><input type="radio" name="bm-sort" value="loc"> Location</label><span style="flex:1"></span><button class="btn" data-a="goto">${icon('arrow-right', 14)} Go to</button><button class="btn danger" data-a="del">${icon('trash-2', 14)} Delete</button></div>
      <div class="hint">Names start with a letter and use letters, numbers and _ only (no spaces). Select text first to bookmark it; otherwise the bookmark marks the cursor position.</div>`;
    render();
    body.addEventListener('click', e => {
      const it = e.target.closest('.bm-item'); if (it) { $$('.bm-item', body).forEach(x => x.classList.toggle('on', x === it)); $('#bm-name', body).value = it.dataset.n; return; }
      const a = e.target.closest('[data-a]'); if (!a) return; const n = $('#bm-name', body).value.trim();
      const el = D.bookmarks().find(b => b.dataset.bm === n); if (!el) { BTS.toast('Choose a bookmark in the list first.'); return; }
      if (a.dataset.a === 'goto') { BTS.closeDialog ? BTS.closeDialog() : $('.modal-back [data-x]')?.click(); setTimeout(() => D.gotoBookmark(n), 30); }
      if (a.dataset.a === 'del') { D.change(() => el.classList.contains('bm-pt') ? el.remove() : D.unwrap(el)); render(); }
    });
    body.addEventListener('change', e => { if (e.target.name === 'bm-sort') { sortBy = e.target.value; render(); } });
    const v = await BTS.dialog({ title: 'Bookmark', body, width: 460, buttons: [{ label: 'Close', value: null }, { label: 'Add', primary: true, validate: (rt) => { const n = $('#bm-name', rt).value.trim(); if (!BM_NAME.test(n)) { BTS.toast('Bookmark names start with a letter and use only letters, numbers and _ (up to 40).', { error: true }); return false; } return true; }, value: (rt) => $('#bm-name', rt).value.trim() }] });
    D.restoreSel(sv);
    if (v) { D.addBookmark(v); BTS.toast(`Bookmark “${v}” added`); }
  };
  D.gotoBookmark = (n) => { const el = D.bookmarks().find(b => b.dataset.bm === n); if (!el) return; D.scrollToEl(el); const r = document.createRange(); if (el.classList.contains('bm-pt')) { r.setStartAfter(el); r.collapse(true); } else r.selectNodeContents(el); D.doc.focus({ preventScroll: true }); const s = getSelection(); s.removeAllRanges(); s.addRange(r); };
  D.toggleShowBookmarks = (on) => { const now = on ?? !document.body.classList.contains('show-bm'); document.body.classList.toggle('show-bm', now); const c = $('#chk-bm'); if (c) c.checked = now; };

  /* ================= cross-references ================= */
  const XR_TYPES = [['heading', 'Heading'], ['bookmark', 'Bookmark'], ['Figure', 'Figure'], ['Table', 'Table'], ['Equation', 'Equation'], ['footnote', 'Footnote'], ['endnote', 'Endnote']];
  const XR_KINDS = {
    heading: [['text', 'Heading text'], ['page', 'Page number'], ['above', 'Above/below']],
    bookmark: [['text', 'Bookmark text'], ['page', 'Page number'], ['above', 'Above/below']],
    caption: [['caption', 'Entire caption'], ['label', 'Only label and number'], ['captext', 'Only caption text'], ['page', 'Page number'], ['above', 'Above/below']],
    note: [['number', 'Note number'], ['page', 'Page number'], ['above', 'Above/below']],
  };
  const kindGroup = (t) => t === 'heading' ? 'heading' : t === 'bookmark' ? 'bookmark' : (t === 'footnote' || t === 'endnote') ? 'note' : 'caption';
  function xrTargets(type) {
    if (type === 'heading') return $$('h1,h2,h3,h4,h5,h6', D.doc).filter(h => h.textContent.trim() && !h.closest('.toc,.biblio,.idx,del.tc-del')).map(h => ({ el: h, label: h.textContent.trim(), lvl: +h.tagName[1] }));
    if (type === 'bookmark') return D.bookmarks().map(b => ({ el: b, label: b.dataset.bm }));
    if (type === 'footnote') return $$('sup.fn-ref', D.doc).map(s => ({ el: s, label: s.textContent + '  ' + (s.dataset.text || '').slice(0, 60) }));
    if (type === 'endnote') return $$('sup.en-ref', D.doc).map(s => ({ el: s, label: s.textContent + '  ' + (s.dataset.text || '').slice(0, 60) }));
    return $$('p.caption', D.doc).filter(p => (p.dataset.cap || (p.querySelector('.seq') || {}).dataset?.seq) === type && !p.closest('.toc')).map(p => ({ el: p, label: p.textContent.trim() }));
  }
  /** Text a cross-reference shows now. */
  D.xrefText = (x) => {
    const t = document.getElementById(x.dataset.ref || '');
    if (!t || !D.doc.contains(t)) return 'Error! Reference source not found.';
    const k = x.dataset.rk || 'text';
    if (k === 'page') return String(D.pageAtNode(t));
    if (k === 'above') return (t.compareDocumentPosition(x) & Node.DOCUMENT_POSITION_FOLLOWING) ? 'above' : 'below';
    if (k === 'number') return t.textContent.trim();
    if (t.classList.contains('caption')) {
      const seq = t.querySelector('.seq'); const label = (t.dataset.cap || (seq && seq.dataset.seq) || 'Figure') + ' ' + (seq ? seq.textContent : '');
      if (k === 'label') return label.trim();
      if (k === 'captext') { const full = t.textContent; const i = seq ? full.indexOf(seq.textContent, full.indexOf(t.dataset.cap || '')) : -1; return (i >= 0 ? full.slice(i + seq.textContent.length) : full).replace(/^\s*[:.\-–—]\s*/, '').trim(); }
      return t.textContent.trim();
    }
    return (t.textContent || '').replace(/​/g, '').trim();
  };
  D.updateXrefs = () => { $$('.xref', D.doc).forEach(x => { const v = D.xrefText(x); if (x.textContent !== v) x.textContent = v; x.classList.toggle('xref-err', /^Error!/.test(v)); }); };
  D.xrefDialog = async () => {
    const sv = D.saveSel(); const st = (() => { try { return JSON.parse(localStorage.getItem('bts-docs-xref') || '{}'); } catch { return {}; } })();
    const body = document.createElement('div'); body.className = 'xr-dlg';
    body.innerHTML = `<div class="dlg-grid"><div class="field"><label>Reference type</label><select id="xr-t">${XR_TYPES.map(([k, l]) => `<option value="${k}" ${st.t === k ? 'selected' : ''}>${l}</option>`).join('')}</select></div><div class="field"><label>Insert reference to</label><select id="xr-k"></select></div></div>
      <label class="check"><input type="checkbox" id="xr-h" ${st.h === false ? '' : 'checked'}> Insert as hyperlink (Ctrl+Click jumps to it)</label>
      <div class="field" style="margin-top:8px"><label id="xr-for">For which item</label><div class="xr-list" id="xr-list" tabindex="0"></div></div>`;
    let sel = 0, items = [];
    const fill = () => {
      const t = $('#xr-t', body).value; const g = kindGroup(t);
      const ks = $('#xr-k', body); const prev = ks.value || st.k; ks.innerHTML = XR_KINDS[g].map(([k, l]) => `<option value="${k}">${l}</option>`).join(''); if ([...ks.options].some(o => o.value === prev)) ks.value = prev;
      items = xrTargets(t); sel = Math.min(sel, Math.max(0, items.length - 1));
      $('#xr-for', body).textContent = 'For which ' + (XR_TYPES.find(x => x[0] === t)[1].toLowerCase());
      $('#xr-list', body).innerHTML = items.length ? items.map((it, i) => `<button class="xr-item${i === sel ? ' on' : ''}" data-i="${i}" style="padding-left:${8 + ((it.lvl || 1) - 1) * 14}px">${esc(it.label)}</button>`).join('') : `<div class="empty-note" style="padding:12px">There are no ${t === 'heading' ? 'headings (use the Heading styles)' : t === 'bookmark' ? 'bookmarks (Insert ▸ Bookmark)' : t === 'footnote' ? 'footnotes' : t === 'endnote' ? 'endnotes' : t.toLowerCase() + ' captions (References ▸ Insert caption)'} in this document.</div>`;
    };
    body.addEventListener('change', e => { if (e.target.id === 'xr-t') { sel = 0; fill(); } });
    body.addEventListener('click', e => { const b = e.target.closest('.xr-item'); if (b) { sel = +b.dataset.i; $$('.xr-item', body).forEach(x => x.classList.toggle('on', x === b)); } });
    body.addEventListener('dblclick', e => { if (e.target.closest('.xr-item')) $('.modal-back footer .primary')?.click(); });
    fill();
    const v = await BTS.dialog({ title: 'Cross-reference', body, width: 520, buttons: [{ label: 'Cancel', value: null }, { label: 'Insert', primary: true, value: (rt) => ({ t: $('#xr-t', rt).value, k: $('#xr-k', rt).value, h: $('#xr-h', rt).checked }) }] });
    D.restoreSel(sv);
    if (!v) return; try { localStorage.setItem('bts-docs-xref', JSON.stringify(v)); } catch { }
    const it = items[sel]; if (!it) { BTS.toast('Choose an item to refer to.'); return; }
    D.change(() => {
      const x = document.createElement('span'); x.className = 'xref'; x.contentEditable = 'false';
      x.dataset.ref = D.ensureId(it.el); x.dataset.rt = v.t; x.dataset.rk = v.k; if (v.h) x.dataset.h = '1';
      D.insertInline(x); D.layout(); x.textContent = D.xrefText(x);
    });
  };
  D.gotoXref = (x) => { const t = document.getElementById(x.dataset.ref || ''); if (t && D.doc.contains(t)) { D.scrollToEl(t); t.classList.add('a11y-flash'); setTimeout(() => t.classList.remove('a11y-flash'), 1200); } else BTS.toast('The item this cross-reference points to was deleted.', { error: true }); };

  /* ================= index ================= */
  D.markEntryDialog = async (existing) => {
    const sv = D.saveSel(); const r0 = D.range() || D.lastRange();
    const selText = existing ? '' : (r0 && !r0.collapsed ? r0.toString().replace(/\s+/g, ' ').trim() : '');
    const ex = existing ? existing.dataset : {};
    const body = `<div class="field"><label>Main entry</label><input id="xe-m" value="${esc(ex.xe || selText)}"></div>
      <div class="field"><label>Subentry (optional)</label><input id="xe-s" value="${esc(ex.xs || '')}"></div>
      <div class="field"><label>Options</label><label class="check"><input type="radio" name="xe-o" value="page" ${ex.xsee ? '' : 'checked'}> Current page</label><label class="check" style="margin-top:4px"><input type="radio" name="xe-o" value="see" ${ex.xsee ? 'checked' : ''}> Cross-reference: See <input id="xe-see" value="${esc(ex.xsee || '')}" style="width:180px;margin-left:6px"></label></div>
      <div class="field"><label>Page number format</label><label class="check"><input type="checkbox" id="xe-b" ${ex.xb ? 'checked' : ''}> Bold</label> <label class="check"><input type="checkbox" id="xe-i" ${ex.xi ? 'checked' : ''}> Italic</label></div>
      <div class="hint">Index entries are hidden; turn on Formatting marks (Home ▸ ¶) to see them. “Mark all” marks the first match of this text in every paragraph.</div>`;
    const val = (rt) => ({ m: $('#xe-m', rt).value.trim(), s: $('#xe-s', rt).value.trim(), see: $('[name=xe-o]:checked', rt).value === 'see' ? $('#xe-see', rt).value.trim() : '', b: $('#xe-b', rt).checked, i: $('#xe-i', rt).checked });
    const need = (rt) => { if (!$('#xe-m', rt).value.trim()) { BTS.toast('Type the main entry.', { error: true }); return false; } return true; };
    const v = await BTS.dialog({ title: existing ? 'Edit index entry' : 'Mark index entry', width: 460, body, buttons: [...(existing ? [{ label: 'Delete entry', value: 'del', danger: true }] : [{ label: 'Mark all', value: (rt) => Object.assign(val(rt), { all: true }), validate: need }]), { label: 'Cancel', value: null }, { label: existing ? 'Save' : 'Mark', primary: true, validate: need, value: val }] });
    D.restoreSel(sv); if (!v) return;
    if (v === 'del') { D.change(() => existing.remove()); return; }
    const make = () => { const x = document.createElement('span'); x.className = 'xe'; x.contentEditable = 'false'; x.dataset.xe = v.m; if (v.s) x.dataset.xs = v.s; if (v.see) x.dataset.xsee = v.see; if (v.b) x.dataset.xb = '1'; if (v.i) x.dataset.xi = '1'; return x; };
    if (existing) { D.change(() => existing.replaceWith(make())); return; }
    let n = 0;
    D.change(() => {
      if (!v.all) { const r = D.ensureSel(); r.collapse(false); const x = make(); r.insertNode(x); D.setCaret(x.parentNode, [...x.parentNode.childNodes].indexOf(x) + 1); n = 1; return; }
      const needle = selText || v.m; const re = new RegExp('(^|[^\\p{L}\\p{N}])(' + needle.replace(/[.*+?^${}()|[\]\\]/g, '\\$&') + ')(?=$|[^\\p{L}\\p{N}])', 'u');
      const done = new Set();
      const tw = document.createTreeWalker(D.doc, NodeFilter.SHOW_TEXT); const hits = []; let t;
      while ((t = tw.nextNode())) { const b = D.blockOf(t); if (!b || done.has(b) || t.parentElement.closest('.toc,.idx,.biblio,del,[contenteditable="false"]')) continue; const m = re.exec(t.data); if (m) { done.add(b); hits.push([t, m.index + m[1].length + m[2].length]); } }
      hits.forEach(([t, end]) => { const after = t.splitText(end); after.before(make()); n++; });
    });
    BTS.toast(v.all ? `Marked ${n} entr${n === 1 ? 'y' : 'ies'} for “${v.m}”` : `Index entry marked: ${v.m}${v.s ? ' : ' + v.s : ''}`);
  };
  function indexData() {
    const map = new Map();
    $$('.xe', D.doc).forEach(x => {
      if (x.closest('del.tc-del')) return;
      const m = x.dataset.xe || ''; if (!m.trim()) return;
      const key = m.trim(); let e = map.get(key.toLowerCase()); if (!e) { e = { name: key, pages: new Map(), see: '', subs: new Map() }; map.set(key.toLowerCase(), e); }
      let tgt = e;
      if (x.dataset.xs) { const sk = x.dataset.xs.trim(); tgt = e.subs.get(sk.toLowerCase()); if (!tgt) { tgt = { name: sk, pages: new Map(), see: '' }; e.subs.set(sk.toLowerCase(), tgt); } }
      if (x.dataset.xsee) { tgt.see = x.dataset.xsee; return; }
      const p = D.pageAtNode(x); const prev = tgt.pages.get(p) || {}; tgt.pages.set(p, { b: prev.b || !!x.dataset.xb, i: prev.i || !!x.dataset.xi });
    });
    const sorted = [...map.values()].sort((a, b) => a.name.localeCompare(b.name, 'en', { sensitivity: 'base' }));
    sorted.forEach(e => { e.subs = [...e.subs.values()].sort((a, b) => a.name.localeCompare(b.name, 'en', { sensitivity: 'base' })); });
    return sorted;
  }
  const pagesHTML = (e) => { const ps = [...e.pages.entries()].sort((a, b) => a[0] - b[0]).map(([p, f]) => { let s = String(p); if (f.b) s = `<b>${s}</b>`; if (f.i) s = `<i>${s}</i>`; return s; }); return ps.join(', ') + (e.see ? (ps.length ? '. ' : '') + `<i>See</i> ${esc(e.see)}` : ''); };
  D.indexHTML = (el) => {
    const data = indexData(); const rn = el.dataset.rn === '1'; const hd = el.dataset.hd === '1';
    if (!data.length) return '<p class="idx-empty">No index entries found. Select a word and use References ▸ Mark entry (Alt+Shift+X), then update the index.</p>';
    let out = ''; let letter = '';
    const line = (e, lvl) => rn && e.pages.size ? `<p class="idx-${lvl} idx-rn"><span class="idx-t">${esc(e.name)}</span><span class="idx-dots"></span><span class="idx-n">${pagesHTML(e)}</span></p>` : `<p class="idx-${lvl}">${esc(e.name)}${e.pages.size || e.see ? ', ' + pagesHTML(e) : ''}</p>`;
    data.forEach(e => {
      const L = (e.name[0] || '').toUpperCase(); const key = /\p{L}/u.test(L) ? L : '#';
      if (hd && key !== letter) { letter = key; out += `<p class="idx-h">${esc(key === '#' ? 'Symbols & numbers' : key)}</p>`; }
      out += line(e, 1); e.subs.forEach(s => { out += line(s, 2); });
    });
    return out;
  };
  const renderIndex = (el) => { el.style.setProperty('--idx-cols', String(Math.max(1, Math.min(4, +el.dataset.cols || 1)))); el.innerHTML = D.indexHTML(el); };
  D.updateIndex = (silent) => {
    const idx = $$('.idx', D.doc); if (!idx.length) { if (!silent) BTS.toast('There is no index yet — use References ▸ Insert index.'); return; }
    D.change(() => { idx.forEach(renderIndex); D.layout(); idx.forEach(renderIndex); });
    if (!silent) BTS.toast('Index updated');
  };
  D.insertIndexDialog = async () => {
    const sv = D.saveSel(); const cur = $('.idx', D.doc);
    const v = await BTS.dialog({ title: cur ? 'Index options' : 'Insert index', width: 440, body: `<div class="dlg-grid"><div class="field"><label>Columns</label><select id="ix-c">${[1, 2, 3, 4].map(n => `<option ${(cur ? +cur.dataset.cols : 2) === n ? 'selected' : ''}>${n}</option>`).join('')}</select></div><div class="field"><label>Entries</label><select id="ix-st"><option value="0">Page numbers after the entry</option><option value="1" ${cur && cur.dataset.rn === '1' ? 'selected' : ''}>Right-aligned page numbers (dot leader)</option></select></div></div>
      <label class="check"><input type="checkbox" id="ix-h" ${cur && cur.dataset.hd === '1' ? 'checked' : ''}> Letter headings (A, B, C…)</label>
      <div class="hint">The index lists every marked entry (References ▸ Mark entry) with its page numbers. Use Update index after editing.</div>`, buttons: [{ label: 'Cancel', value: null }, { label: cur ? 'Update' : 'Insert', primary: true, value: (rt) => ({ c: +$('#ix-c', rt).value, rn: $('#ix-st', rt).value, h: $('#ix-h', rt).checked }) }] });
    D.restoreSel(sv); if (!v) return;
    if (!$$('.xe', D.doc).length) BTS.toast('No entries are marked yet — the index will fill in when you mark entries and update it.');
    D.change(() => {
      let el = cur; if (!el) { el = document.createElement('div'); el.className = 'idx'; el.contentEditable = 'false'; D.insertBlocks([el]); }
      el.dataset.cols = String(v.c); el.dataset.rn = v.rn; if (v.h) el.dataset.hd = '1'; else delete el.dataset.hd;
      renderIndex(el); D.layout(); renderIndex(el);
    });
  };

  /* ================= endnotes ================= */
  D.insertEndnote = async () => {
    const sv = D.saveSel();
    const v = await BTS.dialog({ title: 'Insert endnote', width: 440, body: '<div class="field"><label>Endnote text (shown at the end of the document)</label><textarea id="en-t" style="height:90px"></textarea></div>', buttons: [{ label: 'Cancel', value: null }, { label: 'Insert', primary: true, value: (r) => $('#en-t', r).value }] });
    D.restoreSel(sv); if (v == null || !v.trim()) return;
    D.change(() => { const s = document.createElement('sup'); s.className = 'en-ref'; s.contentEditable = 'false'; s.dataset.en = D.uid('en'); s.dataset.text = v.trim(); s.textContent = 'i'; D.insertInline(s); D.renderFootnotes(); });
  };
  D.editEndnote = async (sup) => {
    const v = await BTS.dialog({ title: 'Endnote ' + sup.textContent, width: 440, body: `<div class="field"><label>Endnote text</label><textarea id="en-t" style="height:90px">${esc(sup.dataset.text || '')}</textarea></div>`, buttons: [{ label: 'Delete endnote', value: 'del', danger: true }, { label: 'Convert to footnote', value: 'conv' }, { label: 'Cancel', value: null }, { label: 'Save', primary: true, value: (r) => $('#en-t', r).value }] });
    if (v === 'del') D.change(() => { sup.remove(); D.renderFootnotes(); });
    else if (v === 'conv') convertNote(sup, 'fn');
    else if (v != null) D.change(() => { sup.dataset.text = v; D.renderFootnotes(); });
  };
  function convertNote(sup, to, batch) {
    const run = () => {
      const s = document.createElement('sup'); s.contentEditable = 'false'; s.dataset.text = sup.dataset.text || ''; if (sup.id) s.id = sup.id;
      if (to === 'fn') { s.className = 'fn-ref'; s.dataset.fn = D.uid('fn'); } else { s.className = 'en-ref'; s.dataset.en = D.uid('en'); }
      $$('.xref', D.doc).filter(x => x.dataset.ref === sup.id).forEach(x => { x.dataset.rt = to === 'fn' ? 'footnote' : 'endnote'; });
      sup.replaceWith(s);
    };
    if (batch) run(); else { D.change(run); D.renderFootnotes(); }
  }
  D.convertNotesDialog = async () => {
    const nf = $$('sup.fn-ref', D.doc).length, ne = $$('sup.en-ref', D.doc).length;
    if (!nf && !ne) { BTS.toast('There are no footnotes or endnotes yet.'); return; }
    const v = await BTS.dialog({ title: 'Convert notes', width: 420, body: `<label class="check"><input type="radio" name="cn" value="f2e" ${nf ? 'checked' : 'disabled'}> Convert all footnotes to endnotes (${nf})</label><label class="check" style="margin-top:6px"><input type="radio" name="cn" value="e2f" ${!nf && ne ? 'checked' : ''} ${ne ? '' : 'disabled'}> Convert all endnotes to footnotes (${ne})</label><label class="check" style="margin-top:6px"><input type="radio" name="cn" value="swap" ${nf && ne ? '' : 'disabled'}> Swap footnotes and endnotes</label>`, buttons: [{ label: 'Cancel', value: null }, { label: 'Convert', primary: true, value: (rt) => ($('[name=cn]:checked', rt) || {}).value }] });
    if (!v) return;
    const fns = $$('sup.fn-ref', D.doc), ens = $$('sup.en-ref', D.doc);
    D.change(() => { if (v !== 'e2f') fns.forEach(s => convertNote(s, 'en', true)); if (v !== 'f2e') ens.forEach(s => convertNote(s, 'fn', true)); D.renderFootnotes(); D.updateXrefs(); });
    BTS.toast(v === 'f2e' ? `${fns.length} footnote${fns.length === 1 ? '' : 's'} converted to endnotes` : v === 'e2f' ? `${ens.length} endnote${ens.length === 1 ? '' : 's'} converted to footnotes` : 'Footnotes and endnotes swapped');
  };
  D.nextEndnote = () => { const refs = $$('sup.en-ref', D.doc); if (!refs.length) { BTS.toast('No endnotes yet'); return; } const r = D.range(); let i = 0; if (r) { i = refs.findIndex(s => { const x = document.createRange(); x.selectNode(s); return r.compareBoundaryPoints(Range.START_TO_START, x) < 0; }); if (i < 0) i = 0; } D.scrollToEl(refs[i]); D.setCaret(refs[i].parentNode, [...refs[i].parentNode.childNodes].indexOf(refs[i]) + 1); };

  /* ================= line numbers ================= */
  const LN = () => D.design.lineNumbers;
  D.setLineNumbers = (v) => D.setDesign({ lineNumbers: v });
  D.lineNumbersMenu = (anchor) => {
    const l = LN(); const r = D.range() || D.lastRange(); const b = r && D.blockOf(r.startContainer); const sup = !!(b && b.closest('.ln-sup'));
    const base = () => Object.assign({ countBy: 1, start: 1, distance: 0.64 }, l || {});
    BTS.menu(anchor, [{ label: 'None', checked: !l, action: () => D.setLineNumbers(null) }, { label: 'Continuous', checked: !!l && l.restart !== 'page', action: () => D.setLineNumbers(Object.assign(base(), { restart: 'continuous' })) }, { label: 'Restart each page', checked: !!l && l.restart === 'page', action: () => D.setLineNumbers(Object.assign(base(), { restart: 'page' })) }, { sep: true },
      { label: 'Suppress for current paragraph', checked: sup, action: () => D.change(() => { D.ensureSel(); D.blocks().forEach(x => x.classList.toggle('ln-sup', !sup)); }) }, { sep: true }, { label: 'Line numbering options…', icon: 'settings-2', action: lineNumberOptions }]);
  };
  async function lineNumberOptions() {
    const l = Object.assign({ restart: 'continuous', countBy: 1, start: 1, distance: 0.64 }, LN() || {});
    const v = await BTS.dialog({ title: 'Line numbers', width: 420, body: `<label class="check"><input type="checkbox" id="ln-on" ${LN() ? 'checked' : ''}> Add line numbering</label><div class="dlg-grid" style="margin-top:8px"><div class="field"><label>Start at</label><input id="ln-s" type="number" min="1" value="${l.start}"></div><div class="field"><label>Count by</label><input id="ln-c" type="number" min="1" max="100" value="${l.countBy}"></div><div class="field"><label>From text (cm)</label><input id="ln-d" type="number" step="0.1" min="0.1" value="${l.distance}"></div><div class="field"><label>Numbering</label><select id="ln-r"><option value="page" ${l.restart === 'page' ? 'selected' : ''}>Restart each page</option><option value="continuous" ${l.restart !== 'page' ? 'selected' : ''}>Continuous</option></select></div></div><div class="hint">Tables, headers, footers and notes are not numbered. Use “Suppress for current paragraph” to skip a paragraph.</div>`, buttons: [{ label: 'Cancel', value: null }, { label: 'OK', primary: true, value: (rt) => ({ on: $('#ln-on', rt).checked, start: Math.max(1, Math.round(+$('#ln-s', rt).value || 1)), countBy: Math.max(1, Math.round(+$('#ln-c', rt).value || 1)), distance: Math.max(0.1, +$('#ln-d', rt).value || 0.64), restart: $('#ln-r', rt).value }) }] });
    if (!v) return; const on = v.on; delete v.on; D.setLineNumbers(on ? v : null);
  }
  /** Lines of the body text with their numbers: [{block, top (rel. to block), y (doc), n, show}] */
  function lineInfo() {
    const l = LN(); if (!l) return [];
    const { dr, s } = scale(); const out = []; let n = l.start - 1; let lastPage = 1;
    const blocks = []; const w = document.createTreeWalker(D.doc, NodeFilter.SHOW_ELEMENT); let e;
    while ((e = w.nextNode())) { if (D.blockOf(e) === e && !e.closest('td,th,.textbox,.idx,.cols') && e.tagName !== 'TD' && e.tagName !== 'TH') blocks.push(e); }
    blocks.forEach(b => {
      if (b.offsetParent === null) return;
      const br = b.getBoundingClientRect(); const sub = [...b.children].find(c => c.tagName === 'UL' || c.tagName === 'OL'); const lim = sub ? sub.getBoundingClientRect().top : Infinity;
      const rg = document.createRange(); rg.selectNodeContents(b);
      let rects = [...rg.getClientRects()].filter(r => r.height > 2 && r.width > 0 && r.top < lim - 1);
      if (!rects.length) rects = [br];
      const lines = []; rects.sort((a, c) => a.top - c.top).forEach(r => { const L = lines.find(x => Math.abs(x.top - r.top) < 3 || (r.top >= x.top && r.bottom <= x.bottom + 1)); if (L) { L.top = Math.min(L.top, r.top); L.bottom = Math.max(L.bottom, r.bottom); } else lines.push({ top: r.top, bottom: r.bottom }); });
      const sup = !!b.closest('.ln-sup');
      lines.forEach(L => {
        const y = (L.top - dr.top) / s; const pg = pageOfY(y + 1);
        if (l.restart === 'page' && pg !== lastPage) { n = l.start - 1; } lastPage = pg;
        if (sup) return;
        n++; out.push({ block: b, top: (L.top - br.top) / s, h: (L.bottom - L.top) / s, left: (br.left - dr.left) / s, y, n, show: n % (l.countBy || 1) === 0 });
      });
    });
    return out;
  }
  D.lineInfo = lineInfo;
  function drawLineNumbers() {
    const layer = $('#ln-layer'); if (!layer) return;
    const l = LN(); if (!l || document.body.classList.contains('outline-view')) { if (layer.innerHTML) layer.innerHTML = ''; return; }
    const info = lineInfo(); const s = D.sheet.getBoundingClientRect(); const sc = scale().s; const dtop = (D.doc.getBoundingClientRect().top - s.top) / sc;
    const x = D.eff.l - (l.distance || 0.64) / 2.54 * 96;
    layer.innerHTML = info.filter(i => i.show).map(i => `<span style="top:${(dtop + i.y).toFixed(1)}px;height:${i.h.toFixed(1)}px;line-height:${i.h.toFixed(1)}px;left:${(x - 60).toFixed(1)}px">${i.n}</span>`).join('');
  }
  D.drawLineNumbers = drawLineNumbers;

  /* ================= hooks into the editor ================= */
  D.lateInits.push(() => {
    // layout → line numbers
    const lay = D.layout; D.layout = (...a) => { const r = lay(...a); try { drawLineNumbers(); } catch (e) { console.warn('line numbers', e); } return r; };
    // footnotes → also endnotes
    const rf = D.renderFootnotes;
    D.renderFootnotes = () => {
      rf(); const ens = $$('sup.en-ref', D.doc); const area = $('#fn-area');
      ens.forEach((s, i) => s.textContent = ROMAN(i + 1));
      if (ens.length) area.insertAdjacentHTML('beforeend', `<div class="footnotes endnotes"><div class="fn-title">Endnotes</div><ol type="i">${ens.map(s => `<li data-en="${esc(s.dataset.en)}">${esc(s.dataset.text || '')}</li>`).join('')}</ol></div>`);
    };
    // update fields → cross-references and index too
    const uf = D.updateFields;
    D.updateFields = (silent) => { uf(true); D.change(() => { $$('.idx', D.doc).forEach(renderIndex); D.layout(); $$('.idx', D.doc).forEach(renderIndex); D.updateXrefs(); }); if (!silent) BTS.toast('Fields updated — captions, contents, cross-references, index, citations and bibliography'); };
    // print: line numbers on printed pages
    const bp = D.buildPrint;
    D.buildPrint = () => {
      const info = LN() ? lineInfo() : []; const leafs = []; if (info.length) { const w = document.createTreeWalker(D.doc, NodeFilter.SHOW_ELEMENT); let e; while ((e = w.nextNode())) if (D.blockOf(e) === e) leafs.push(e); }
      const res = bp();
      if (info.length) {
        const pr = []; $$('#print-root .print-cell > .doc-content').forEach(c => { const w = document.createTreeWalker(c, NodeFilter.SHOW_ELEMENT); let e; while ((e = w.nextNode())) if (D.TEXT_BLOCKS.has(e.tagName) || (/^(BLOCKQUOTE|DIV|TD|TH)$/.test(e.tagName) && !D.hasBlockChild(e))) pr.push(e); });
        const blockIdx = new Map(leafs.map((b, i) => [b, i])); const dist = (LN().distance || 0.64) / 2.54 * 96;
        info.filter(i => i.show).forEach(i => { const k = blockIdx.get(i.block); const tgt = pr[k]; if (!tgt) return; if (getComputedStyle(tgt).position === 'static') tgt.style.position = 'relative'; tgt.insertAdjacentHTML('beforeend', `<span class="ln-print" style="top:${i.top.toFixed(1)}px;height:${i.h.toFixed(1)}px;line-height:${i.h.toFixed(1)}px;left:${(-i.left - dist - 60).toFixed(1)}px">${i.n}</span>`); });
      }
      return res;
    };
    // clicks
    D.doc.addEventListener('click', e => {
      const x = e.target.closest('.xref'); if (x && (e.ctrlKey || e.metaKey)) { e.preventDefault(); D.gotoXref(x); return; }
      const en = e.target.closest('.en-ref'); if (en) { D.editEndnote(en); return; }
    });
    D.doc.addEventListener('dblclick', e => { const x = e.target.closest('.xe'); if (x) D.markEntryDialog(x); });
    D.doc.addEventListener('mouseover', e => { const x = e.target.closest('.xref'); if (x && !x.title) x.title = 'Cross-reference' + (x.dataset.h === '1' ? ' — Ctrl+Click to go to it' : '') + ' · F9 updates it'; });
    $('#fn-area').addEventListener('click', e => { const li = e.target.closest('li[data-en]'); if (li) { const s = $(`sup.en-ref[data-en="${CSS.escape(li.dataset.en)}"]`, D.doc); if (s) { D.scrollToEl(s); D.editEndnote(s); } } });
  });

  /* ================= commands ================= */
  Object.assign(C, {
    'bookmark': () => D.bookmarkDialog(),
    'xref': () => D.xrefDialog(),
    'show-bm': (el) => D.toggleShowBookmarks(el && el.type === 'checkbox' ? el.checked : undefined),
    'mark-entry': () => D.markEntryDialog(),
    'insert-index': () => D.insertIndexDialog(),
    'update-index': () => D.updateIndex(),
    'endnote': () => D.insertEndnote(),
    'endnote-next': () => D.nextEndnote(),
    'convert-notes': () => D.convertNotesDialog(),
    'line-numbers-menu': (el) => D.lineNumbersMenu(el),
  });
  D.SAFE_CMDS.add('show-bm'); D.SAFE_CMDS.add('endnote-next');
})();

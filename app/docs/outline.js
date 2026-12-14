/* BTS Docs 1.4 — Outline view (collapse/expand, promote/demote, move sections by dragging or Alt+Shift+↑/↓)
 * and Read mode / Immersive reader (column width, page colour, text spacing, line focus, text size).
 * Outline state lives in view-only attributes (data-oll level, data-olc collapsed, data-olh hidden) that are
 * removed when you leave the view and never saved. */
(function () {
  const D = window.Docs; const { $, $$ } = D; const esc = BTS.esc;
  const C = D.cmds = D.cmds || {}; D.lateInits = D.lateInits || [];
  const OV = D.outline = { on: false, show: 9, firstLine: false, plain: false };

  /* ---------- structure helpers (top-level blocks of the body) ---------- */
  const lvlOf = (el) => { if (!el || el.nodeType !== 1) return 0; const m = el.tagName.match(/^H([1-6])$/); return m ? +m[1] : 0; };
  D.outlineLevel = lvlOf;
  const tops = () => [...D.doc.children];
  /** The heading's section: the heading plus everything up to the next heading of the same or a higher level. */
  function sectionOf(h) { const L = lvlOf(h); const out = [h]; if (!L) return out; let n = h.nextElementSibling; while (n && !(lvlOf(n) && lvlOf(n) <= L)) { out.push(n); n = n.nextElementSibling; } return out; }
  D.sectionOf = sectionOf;
  const visible = (el) => !el.hasAttribute('data-olh');
  function curTop() { const r = D.range() || D.lastRange(); if (!r || !D.doc.contains(r.startContainer)) return null; const t = D.topBlock(r.startContainer); return t && t.parentNode === D.doc ? t : null; }
  /** Blocks to move: the section when the caret is in a heading, otherwise the selected top-level blocks. */
  function unitAtCaret() {
    const r = D.range() || D.lastRange(); if (!r) return [];
    const a = D.topBlock(r.startContainer), b = D.topBlock(r.endContainer); if (!a || a.parentNode !== D.doc) return [];
    if (a === b && lvlOf(a)) return sectionOf(a);
    const out = []; let n = a; while (n) { out.push(n); if (n === b) break; n = n.nextElementSibling; }
    const last = out[out.length - 1]; if (lvlOf(last) && (last.dataset.olc === '1' || out.length === 1)) out.push(...sectionOf(last).slice(1));
    return out;
  }
  D.moveBlocks = (dir) => {
    const unit = unitAtCaret(); if (!unit.length) return;
    const off = D.textOffsets();
    D.change(() => {
      if (dir < 0) {
        let p = unit[0].previousElementSibling; while (p && !visible(p)) p = p.previousElementSibling; if (!p) return;
        // jump over a whole collapsed section
        if (OV.on) { let h = p; while (h && !lvlOf(h)) h = h.previousElementSibling; if (h && h !== p && h.dataset.olc === '1' && sectionOf(h).includes(p)) p = h; }
        unit.forEach(n => p.before(n));
      } else {
        let nx = unit[unit.length - 1].nextElementSibling; while (nx && !visible(nx)) nx = nx.nextElementSibling; if (!nx) return;
        let anchor = nx; if (lvlOf(nx) && (nx.dataset.olc === '1' || !OV.on && false)) { const s = sectionOf(nx); anchor = s[s.length - 1]; }
        let ref = anchor.nextSibling; unit.forEach(n => D.doc.insertBefore(n, ref));
      }
    });
    D.restoreOffsets(off); refresh(); D.scrollCaret();
  };
  function retag(el, lvl) {
    const tag = lvl ? 'h' + lvl : 'p';
    if (el.tagName.toLowerCase() === tag) return el;
    if (lvl <= 3 || !lvl) return D._setBlockStyle(el, lvl ? 'h' + lvl : 'normal');
    const n = document.createElement(tag); [...el.attributes].forEach(a => { if (a.name !== 'class') n.setAttribute(a.name, a.value); }); while (el.firstChild) n.appendChild(el.firstChild); el.replaceWith(n); return n;
  }
  /** Promote (-1), demote (+1), to heading 1 ('top') or to body text ('body') the selected paragraphs. */
  D.outlineLevelChange = (how) => {
    D.ensureSel(); const off = D.textOffsets();
    D.change(() => {
      const r = D.range(); const a = D.topBlock(r.startContainer), b = D.topBlock(r.endContainer); const list = []; let n = a; while (n) { list.push(n); if (n === b) break; n = n.nextElementSibling; }
      // with a collapsed heading, its section moves along
      const ext = []; list.forEach(x => { if (lvlOf(x) && x.dataset.olc === '1') ext.push(...sectionOf(x).slice(1).filter(y => lvlOf(y))); });
      [...list, ...ext].forEach(x => {
        if (!/^(P|H[1-6])$/.test(x.tagName)) return; const L = lvlOf(x);
        let to = L;
        if (how === 'top') to = 1; else if (how === 'body') to = 0;
        else if (typeof how === 'number' && how > 0) { if (x.dataset.olc === '1' && ext.includes(x)) to = Math.min(6, L + 1); else to = L ? Math.min(6, L + 1) : 0; }
        else if (typeof how === 'number' && how < 0) to = L ? Math.max(1, L - 1) : prevHeadingLevel(x) || 1;
        else if (typeof how === 'string' && /^h\d$/.test(how)) to = +how[1];
        if (to !== L) retag(x, to);
      });
    });
    D.restoreOffsets(off); refresh();
  };
  function prevHeadingLevel(x) { let p = x.previousElementSibling; while (p) { if (lvlOf(p)) return lvlOf(p); p = p.previousElementSibling; } return 0; }

  /* ---------- outline view ---------- */
  function refresh() {
    if (!OV.on) return;
    let cur = 0; let hideUnder = 99;
    tops().forEach(el => {
      const L = lvlOf(el);
      el.setAttribute('data-oll', L ? String(L) : 'b' + Math.min(cur, 6));
      let hidden = false;
      if (L) { if (L > hideUnder) hidden = true; else hideUnder = 99; if (L > OV.show) hidden = true; if (!hidden && el.dataset.olc === '1') hideUnder = L; cur = L; }
      else { hidden = cur >= hideUnder || OV.show < 9; }
      if (hidden) el.setAttribute('data-olh', ''); else el.removeAttribute('data-olh');
      if (L) { const sec = sectionOf(el); el.toggleAttribute('data-olkids', sec.length > 1); }
    });
    const s = $('#ol-level'); if (s && document.activeElement !== s) s.value = String(OV.show);
    syncLevelSelect();
    D.scheduleLayout(20);
  }
  D.outlineRefresh = refresh;
  function syncLevelSelect() { const s = $('#ol-para-level'); if (!s) return; const t = curTop(); s.value = t ? String(lvlOf(t)) : '0'; s.disabled = !t || !/^(P|H[1-6])$/.test(t.tagName); }
  const strip = () => tops().forEach(el => { el.removeAttribute('data-oll'); el.removeAttribute('data-olh'); el.removeAttribute('data-olc'); el.removeAttribute('data-olkids'); });
  D.stripOutline = (root) => { $$('[data-oll],[data-olh],[data-olc],[data-olkids]', root).forEach(el => { ['data-oll', 'data-olh', 'data-olc', 'data-olkids'].forEach(a => el.removeAttribute(a)); }); };
  D.setOutlineView = (on) => {
    OV.on = on ?? !OV.on;
    if (OV.on && D.readMode) D.setReadMode(false);
    document.body.classList.toggle('outline-view', OV.on);
    document.body.classList.toggle('ol-firstline', OV.on && OV.firstLine);
    document.body.classList.toggle('ol-plain', OV.on && OV.plain);
    $('#tab-outlining').classList.toggle('hidden', !OV.on);
    $('#btn-outline')?.classList.toggle('on', OV.on); $('#btn-print-layout')?.classList.toggle('on', !OV.on);
    if (OV.on) { refresh(); BTS.showTab('outlining'); }
    else { strip(); if (BTS.activeTab === 'outlining') BTS.showTab('view'); }
    D.scheduleLayout(10);
  };
  D.outlineToggleCollapse = (h, on) => { if (!lvlOf(h)) return; if (on ?? h.dataset.olc !== '1') h.dataset.olc = '1'; else delete h.dataset.olc; refresh(); };
  const caretHeading = () => { const t = curTop(); if (!t) return null; if (lvlOf(t)) return t; let p = t.previousElementSibling; while (p && !lvlOf(p)) p = p.previousElementSibling; return p; };
  D.outlineExpand = (dir) => { const h = caretHeading(); if (!h) { BTS.toast('Put the cursor in a heading first.'); return; } if (dir > 0) { if (h.dataset.olc === '1') { delete h.dataset.olc; } else sectionOf(h).forEach(x => delete x.dataset.olc); } else { const subs = sectionOf(h).slice(1).filter(x => lvlOf(x) && x.dataset.olc !== '1' && sectionOf(x).length > 1); if (subs.length && h.dataset.olc !== '1') subs.forEach(x => x.dataset.olc = '1'); else h.dataset.olc = '1'; } refresh(); };
  D.outlineShowLevel = (n) => { OV.show = +n || 9; tops().forEach(el => delete el.dataset.olc); refresh(); };

  /* drag a heading (or paragraph) by its outline symbol */
  function wireOutlineMouse() {
    let drag = null;
    const SYM_W = 30;
    const symHit = (e) => { if (!OV.on) return null; const t = e.target.closest('#doc > *'); if (!t || t.parentNode !== D.doc) return null; const r = t.getBoundingClientRect(); const s = D.zoom / 100; return (e.clientX < r.left + 2 && e.clientX > r.left - SYM_W * s) ? t : null; };
    D.doc.addEventListener('mousedown', e => {
      const t = symHit(e); if (!t) return; e.preventDefault();
      drag = { t, x: e.clientX, y: e.clientY, moved: false, line: null, target: null };
    });
    addEventListener('mousemove', e => {
      if (!drag) return;
      if (!drag.moved && Math.abs(e.clientY - drag.y) < 5) return;
      if (!drag.moved) { drag.moved = true; drag.line = document.createElement('div'); drag.line.className = 'ol-drop'; document.body.appendChild(drag.line); document.body.classList.add('ol-dragging'); }
      const vis = tops().filter(visible); let best = null;
      for (const b of vis) { const r = b.getBoundingClientRect(); if (e.clientY < r.top + r.height / 2) { best = b; break; } }
      drag.target = best; const ref = best ? best.getBoundingClientRect() : vis[vis.length - 1].getBoundingClientRect(); const dr = D.doc.getBoundingClientRect();
      Object.assign(drag.line.style, { left: dr.left - 20 + 'px', width: dr.width + 20 + 'px', top: (best ? ref.top : ref.bottom) - 1 + 'px' });
    });
    addEventListener('mouseup', () => {
      if (!drag) return; const d = drag; drag = null; if (d.line) d.line.remove(); document.body.classList.remove('ol-dragging');
      if (!d.moved) { if (lvlOf(d.t)) { const r = document.createRange(); r.selectNodeContents(d.t); D.doc.focus({ preventScroll: true }); const s = getSelection(); s.removeAllRanges(); s.addRange(r); } return; }
      const unit = lvlOf(d.t) ? sectionOf(d.t) : [d.t]; if (d.target && unit.includes(d.target)) return;
      D.change(() => { unit.forEach(n => D.doc.insertBefore(n, d.target || null)); if (!d.target) { const p = document.createElement('p'); p.innerHTML = '<br>'; if (lvlOf(D.doc.lastElementChild)) D.doc.appendChild(p); } });
      refresh();
    });
    D.doc.addEventListener('dblclick', e => { const t = symHit(e); if (t && lvlOf(t)) { e.preventDefault(); D.outlineToggleCollapse(t); } });
  }

  /* ---------- read mode / immersive reader ---------- */
  const RS = Object.assign({ width: 'medium', color: 'none', spacing: false, focus: 0, size: 100 }, (() => { try { return JSON.parse(localStorage.getItem('bts-docs-read') || '{}'); } catch { return {}; } })());
  const saveRS = () => { try { localStorage.setItem('bts-docs-read', JSON.stringify(RS)); } catch { } };
  let RV = null, lines = [], focusAt = 0;
  D.readMode = false;
  function buildRead() {
    const tb = $('#titlebar'); const top = tb ? tb.offsetHeight : 0;
    RV = document.createElement('div'); RV.id = 'read-view'; RV.style.top = top + 'px';
    const seg = (name, opts, cur) => `<div class="rv-seg" data-k="${name}">${opts.map(([v, l, t]) => `<button class="${String(cur) === String(v) ? 'on' : ''}" data-v="${v}" title="${esc(t || l)}">${l}</button>`).join('')}</div>`;
    RV.innerHTML = `<div class="rv-bar" role="toolbar" aria-label="Read mode">
        <button class="rv-btn" data-a="exit" title="Back to editing (Esc)">${icon('arrow-left', 16)}<span>Edit</span></button>
        <span class="rv-title">${esc(BTS.title || 'Document')}</span><span class="rv-sp"></span>
        <span class="rv-lbl">Column</span>${seg('width', [['narrow', 'Narrow'], ['medium', 'Medium'], ['wide', 'Wide']], RS.width)}
        <span class="rv-lbl">Page colour</span>${seg('color', [['none', 'None'], ['sepia', 'Sepia'], ['inverse', 'Inverse']], RS.color)}
        <span class="rv-lbl">Line focus</span>${seg('focus', [[0, 'Off'], [1, '1'], [3, '3'], [5, '5']], RS.focus)}
        <button class="rv-btn rv-tog ${RS.spacing ? 'on' : ''}" data-a="spacing" title="Wider spacing between letters, words and lines">${icon('text', 16)}<span>Text spacing</span></button>
        <button class="rv-btn" data-a="smaller" title="Smaller text">${icon('a-arrow-down', 16)}</button><button class="rv-btn" data-a="bigger" title="Bigger text">${icon('a-arrow-up', 16)}</button>
        <button class="rv-btn" data-a="aloud" title="Read aloud">${icon('volume-2', 16)}</button>
      </div>
      <div class="rv-scroll" tabindex="0"><div class="rv-page doc-content"></div><div class="rv-shade rv-top"></div><div class="rv-shade rv-bot"></div></div>`;
    document.body.appendChild(RV);
    const page = $('.rv-page', RV); page.setAttribute('style', D.doc.getAttribute('style') || '');
    const clone = D.doc.cloneNode(true); clone.removeAttribute('id'); clone.removeAttribute('contenteditable'); $$('[contenteditable]', clone).forEach(e => e.removeAttribute('contenteditable')); D.stripOutline(clone); $$('hr.page-break', clone).forEach(h => h.removeAttribute('style')); $$('.cell-sel,.ctl-focus', clone).forEach(e => e.classList.remove('cell-sel', 'ctl-focus'));
    page.innerHTML = clone.innerHTML + ($('#fn-area').innerHTML || '');
    RV.addEventListener('click', e => {
      const b = e.target.closest('.rv-seg button'); if (b) { const k = b.parentElement.dataset.k; RS[k] = k === 'focus' ? +b.dataset.v : b.dataset.v; $$('button', b.parentElement).forEach(x => x.classList.toggle('on', x === b)); saveRS(); applyRS(); return; }
      const a = e.target.closest('[data-a]'); if (!a) return;
      if (a.dataset.a === 'exit') D.setReadMode(false);
      if (a.dataset.a === 'spacing') { RS.spacing = !RS.spacing; a.classList.toggle('on', RS.spacing); saveRS(); applyRS(); }
      if (a.dataset.a === 'smaller') { RS.size = Math.max(70, RS.size - 10); saveRS(); applyRS(); }
      if (a.dataset.a === 'bigger') { RS.size = Math.min(220, RS.size + 10); saveRS(); applyRS(); }
      if (a.dataset.a === 'aloud') D.readAloud();
      const lnk = e.target.closest('.rv-page a[href^="#"]'); if (lnk) { e.preventDefault(); const t = $(`.rv-page [id="${CSS.escape(lnk.getAttribute('href').slice(1))}"]`, RV); if (t) t.scrollIntoView({ block: 'start', behavior: 'smooth' }); }
    });
    const sc = $('.rv-scroll', RV);
    sc.addEventListener('click', e => { if (!RS.focus || e.target.closest('a')) return; const y = e.clientY; const i = lines.findIndex(l => l.bottom > y - sc.getBoundingClientRect().top + sc.scrollTop); if (i >= 0) { focusAt = i; placeFocus(true); } });
    sc.addEventListener('scroll', () => { if (RS.focus && !placing) { const y = sc.scrollTop + sc.clientHeight * 0.35; const i = lines.findIndex(l => l.bottom > y); if (i >= 0) { focusAt = i; placeFocus(false); } } });
    setTimeout(() => sc.focus(), 0);
  }
  function applyRS() {
    if (!RV) return;
    RV.dataset.width = RS.width; RV.dataset.color = RS.color; RV.classList.toggle('rv-spacing', !!RS.spacing); RV.classList.toggle('rv-focus', RS.focus > 0);
    $('.rv-page', RV).style.zoom = RS.size / 100;
    requestAnimationFrame(() => { measureLines(); placeFocus(true); });
  }
  function measureLines() {
    lines = []; if (!RV) return; const sc = $('.rv-scroll', RV); const sr = sc.getBoundingClientRect();
    const w = document.createTreeWalker($('.rv-page', RV), NodeFilter.SHOW_TEXT); let t; const raw = [];
    while ((t = w.nextNode())) { if (!t.data.trim()) continue; const r = document.createRange(); r.selectNodeContents(t); for (const q of r.getClientRects()) if (q.height > 3) raw.push({ top: q.top - sr.top + sc.scrollTop, bottom: q.bottom - sr.top + sc.scrollTop }); }
    $$('.rv-page img', RV).forEach(im => { const q = im.getBoundingClientRect(); raw.push({ top: q.top - sr.top + sc.scrollTop, bottom: q.bottom - sr.top + sc.scrollTop }); });
    raw.sort((a, b) => a.top - b.top).forEach(q => { const L = lines[lines.length - 1]; if (L && q.top < L.bottom - Math.min(4, (L.bottom - L.top) / 2)) { L.bottom = Math.max(L.bottom, q.bottom); } else lines.push({ ...q }); });
  }
  let placing = false;
  function placeFocus(scroll) {
    if (!RV) return; const sc = $('.rv-scroll', RV); const top = $('.rv-top', RV), bot = $('.rv-bot', RV);
    if (!RS.focus || !lines.length) { top.style.height = bot.style.height = '0'; return; }
    focusAt = Math.max(0, Math.min(lines.length - 1, focusAt));
    const a = lines[focusAt], b = lines[Math.min(lines.length - 1, focusAt + RS.focus - 1)];
    const y1 = a.top - 6, y2 = b.bottom + 6; const H = Math.max(sc.scrollHeight, sc.clientHeight);
    Object.assign(top.style, { top: '0px', height: Math.max(0, y1) + 'px' }); Object.assign(bot.style, { top: y2 + 'px', height: Math.max(0, H - y2) + 'px' });
    if (scroll) { placing = true; const want = y1 - sc.clientHeight * 0.3; sc.scrollTo({ top: Math.max(0, want) }); setTimeout(() => { placing = false; }, 80); }
  }
  function readKeys(e) {
    if (!D.readMode || document.querySelector('.modal-back')) return;
    if (e.key === 'Escape') { e.preventDefault(); D.setReadMode(false); return; }
    if (RS.focus && (e.key === 'ArrowDown' || e.key === 'ArrowUp' || e.key === 'PageDown' || e.key === 'PageUp')) { e.preventDefault(); const step = e.key.startsWith('Page') ? RS.focus * 3 : RS.focus; focusAt += e.key.endsWith('Up') ? -step : step; placeFocus(true); }
  }
  D.setReadMode = (on, immersive) => {
    const now = on ?? !D.readMode; if (now === D.readMode) { if (now && immersive && !RS.focus) { RS.focus = 1; saveRS(); applyRS(); } return; }
    D.readMode = now;
    if (now) { if (OV.on) D.setOutlineView(false); D.layout(); if (immersive && !RS.focus) RS.focus = 3; buildRead(); applyRS(); document.body.classList.add('read-mode'); addEventListener('keydown', readKeys, true); addEventListener('resize', onResize); }
    else { if (RV) RV.remove(); RV = null; document.body.classList.remove('read-mode'); removeEventListener('keydown', readKeys, true); removeEventListener('resize', onResize); D.restoreFocus(); }
    $('#btn-read-mode')?.classList.toggle('on', now);
  };
  const onResize = () => { clearTimeout(onResize.t); onResize.t = setTimeout(() => { measureLines(); placeFocus(false); }, 120); };

  /* ---------- wiring ---------- */
  D.lateInits.push(() => {
    wireOutlineMouse();
    document.addEventListener('selectionchange', () => { if (OV.on) syncLevelSelect(); });
    const ac = D.afterChange; D.afterChange = (o) => { ac(o); if (OV.on && !D.loading) { clearTimeout(D._olT); D._olT = setTimeout(refresh, 60); } };
    // never measure for export / print while blocks are hidden
    const ex = D.exportDocx; D.exportDocx = async (...a) => { const was = OV.on; if (was) D.setOutlineView(false); try { return await ex(...a); } finally { if (was) D.setOutlineView(true); } };
    const bp = D.buildPrint; D.buildPrint = (...a) => { if (OV.on) { D._olWas = true; D.setOutlineView(false); } return bp(...a); };
    const ap = D.afterPrint; D.afterPrint = (...a) => { const r = ap(...a); if (D._olWas) { D._olWas = false; D.setOutlineView(true); } return r; };
    const cl = D.cleanHTML; D.cleanHTML = (root) => { const c = root.cloneNode(true); D.stripOutline(c); return cl(c); };
    document.addEventListener('keydown', e => {
      if (!e.altKey || !e.shiftKey || e.ctrlKey || e.metaKey || document.querySelector('.modal-back') || D.readMode) return;
      if (!D.rootOf(document.activeElement) && !D.range()) return;
      if (D.isProtected()) return;
      if (e.key === 'ArrowUp') { e.preventDefault(); D.moveBlocks(-1); }
      else if (e.key === 'ArrowDown') { e.preventDefault(); D.moveBlocks(1); }
      else if (e.key === 'ArrowLeft') { e.preventDefault(); D.outlineLevelChange(-1); }
      else if (e.key === 'ArrowRight') { e.preventDefault(); D.outlineLevelChange(1); }
      else if ((e.key === '+' || e.key === '=') && OV.on) { e.preventDefault(); D.outlineExpand(1); }
      else if ((e.key === '-' || e.key === '_') && OV.on) { e.preventDefault(); D.outlineExpand(-1); }
    });
  });
  Object.assign(C, {
    'outline-view': () => D.setOutlineView(true),
    'outline-close': () => D.setOutlineView(false),
    'read-mode': () => D.setReadMode(true),
    'immersive-reader': () => D.setReadMode(true, true),
    'ol-promote-top': () => D.outlineLevelChange('top'),
    'ol-promote': () => D.outlineLevelChange(-1),
    'ol-demote': () => D.outlineLevelChange(1),
    'ol-demote-body': () => D.outlineLevelChange('body'),
    'ol-para-level': (el) => D.outlineLevelChange(+el.value ? 'h' + el.value : 'body'),
    'ol-up': () => D.moveBlocks(-1),
    'ol-down': () => D.moveBlocks(1),
    'ol-expand': () => D.outlineExpand(1),
    'ol-collapse': () => D.outlineExpand(-1),
    'ol-level': (el) => D.outlineShowLevel(el.value),
    'ol-firstline': (el) => { OV.firstLine = el.checked; document.body.classList.toggle('ol-firstline', OV.on && OV.firstLine); D.scheduleLayout(10); },
    'ol-plain': (el) => { OV.plain = !el.checked; document.body.classList.toggle('ol-plain', OV.on && OV.plain); D.scheduleLayout(10); },
  });
  ['outline-view', 'outline-close', 'read-mode', 'immersive-reader', 'ol-expand', 'ol-collapse', 'ol-level', 'ol-firstline', 'ol-plain'].forEach(c => D.SAFE_CMDS.add(c));
})();

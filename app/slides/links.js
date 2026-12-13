/* BTS Slides 1.4 — Links and action buttons (Insert ▸ Link / Action / Action Buttons).
 * Any object can carry el.link = { type, slide, url, show, ret, tip }:
 *   type: 'next' | 'prev' | 'first' | 'last' | 'end' | 'slide' (slide = slide id) | 'url' (url) | 'show' (custom show id, ret = return after)
 * Text links are ordinary <a href> in the text: web addresses, or "bts:next", "bts:prev", "bts:first", "bts:last", "bts:end",
 * "bts:slide:<id>", "bts:show:<id>". During the slide show clicking a linked object or text runs the action; web links
 * open in the browser. The .pptx export writes them as a:hlinkClick (ppaction://hlinkshowjump, hlinksldjump, customshow)
 * and the importer reads PowerPoint's links back (SLLinks.exportXML / SLLinks.importNode).
 * Action buttons are the PowerPoint preset shapes (actionButtonForwardNext …) with a link already set.
 */
(function () {
  const $ = (s, r = document) => r.querySelector(s);
  const esc = (s) => BTS.esc(s);
  const X = window.SLX = window.SLX || { cmd: {}, ribbon: [] };
  const L = window.SLLinks = {};
  const P = () => SL.pres, S = () => SL.slide();
  const f2 = (n) => Math.round(n * 100) / 100;

  /* ---------- action button shapes ---------- */
  const glyph = {
    ForwardNext: (c, s) => `M${c.x - s * .35} ${c.y - s * .45} L${c.x + s * .45} ${c.y} L${c.x - s * .35} ${c.y + s * .45} Z`,
    BackPrevious: (c, s) => `M${c.x + s * .35} ${c.y - s * .45} L${c.x - s * .45} ${c.y} L${c.x + s * .35} ${c.y + s * .45} Z`,
    Beginning: (c, s) => `M${c.x + s * .4} ${c.y - s * .45} L${c.x - s * .25} ${c.y} L${c.x + s * .4} ${c.y + s * .45} Z M${c.x - s * .45} ${c.y - s * .45} H${c.x - s * .3} V${c.y + s * .45} H${c.x - s * .45} Z`,
    End: (c, s) => `M${c.x - s * .4} ${c.y - s * .45} L${c.x + s * .25} ${c.y} L${c.x - s * .4} ${c.y + s * .45} Z M${c.x + s * .3} ${c.y - s * .45} H${c.x + s * .45} V${c.y + s * .45} H${c.x + s * .3} Z`,
    Home: (c, s) => `M${c.x} ${c.y - s * .5} L${c.x + s * .5} ${c.y} H${c.x + s * .32} V${c.y + s * .45} H${c.x - s * .32} V${c.y} H${c.x - s * .5} Z`,
    Return: (c, s) => `M${c.x + s * .45} ${c.y - s * .35} V${c.y + s * .15} Q${c.x + s * .45} ${c.y + s * .45} ${c.x + s * .15} ${c.y + s * .45} H${c.x - s * .2} V${c.y + s * .25} H${c.x + s * .12} Q${c.x + s * .25} ${c.y + s * .25} ${c.x + s * .25} ${c.y + s * .1} V${c.y - s * .35} Z M${c.x - s * .5} ${c.y + s * .35} L${c.x - s * .2} ${c.y + s * .1} V${c.y + s * .6} Z`,
    Blank: () => '',
    Information: (c, s) => `M${c.x - s * .08} ${c.y - s * .15} H${c.x + s * .08} V${c.y + s * .45} H${c.x - s * .08} Z M${c.x} ${c.y - s * .45} m-${s * .1} 0 a${s * .1} ${s * .1} 0 1 0 ${s * .2} 0 a${s * .1} ${s * .1} 0 1 0 -${s * .2} 0`,
  };
  L.BUTTONS = [['ForwardNext', 'Next', 'next'], ['BackPrevious', 'Back', 'prev'], ['Beginning', 'Beginning', 'first'], ['End', 'End', 'last'], ['Home', 'Home', 'first'], ['Return', 'Return', 'prev'], ['Information', 'Information', null], ['Blank', 'Custom', null]];
  L.BUTTONS.forEach(([k, name]) => {
    SL.extraGeom['actionButton' + k] = (w, h) => {
      const s = Math.min(w, h) * .62, c = { x: w / 2, y: h / 2 };
      const ds = (p) => p.replace(/-?\d+\.?\d*(e-?\d+)?/g, (n) => f2(+n));
      return { d: `M0 0 H${f2(w)} V${f2(h)} H0 Z`, inset: [0, 0, 0, 0], glyph: ds(glyph[k](c, s)), glyphFill: 'rgba(0,0,0,.28)' };
    };
    SL.SHAPES.push(['actionButton' + k, 'Action button: ' + name]);
  });
  L.isButton = (el) => el && el.type === 'shape' && /^actionButton/.test(el.kind || '');

  /* ---------- describing a link ---------- */
  const slideTitle = (id) => { const i = P().slides.findIndex(s => s.id === id); if (i < 0) return 'a deleted slide'; return `slide ${i + 1}${X.slideTitle ? ' (' + X.slideTitle(P().slides[i], i) + ')' : ''}`; };
  L.describe = (k) => !k ? '' : ({ next: 'Next slide', prev: 'Previous slide', first: 'First slide', last: 'Last slide', end: 'End show', slide: 'Go to ' + slideTitle(k.slide), url: k.url, show: 'Custom show: ' + (((P().customShows || []).find(c => c.id === k.show) || {}).name || '?') })[k.type] || '';
  L.toHref = (k) => k.type === 'url' ? k.url : k.type === 'slide' ? 'bts:slide:' + k.slide : k.type === 'show' ? 'bts:show:' + k.show + (k.ret ? ':ret' : '') : 'bts:' + k.type;
  L.fromHref = (h) => {
    if (!h) return null; let m;
    if ((m = /^bts:slide:(.+)$/.exec(h))) return { type: 'slide', slide: m[1] };
    if ((m = /^bts:show:([^:]+)(:ret)?$/.exec(h))) return { type: 'show', show: m[1], ret: !!m[2] };
    if ((m = /^bts:(next|prev|first|last|end)$/.exec(h))) return { type: m[1] };
    return { type: 'url', url: h };
  };
  const normUrl = (u) => { u = String(u || '').trim(); if (!u) return ''; if (/^[\w.+-]+@[\w-]+\.[\w.-]+$/.test(u)) return 'mailto:' + u; if (!/^[a-z][\w+.-]*:/i.test(u)) return 'https://' + u; return u; };

  /* ---------- the Link / Action dialog ---------- */
  L.dialog = async (cur, opts = {}) => {
    const shows = P().customShows || [];
    const k = cur || { type: opts.text ? 'url' : 'next' };
    const kinds = [['url', 'Web page or e-mail', 'globe'], ['place', 'Place in this presentation', 'presentation'], ['show', 'Custom show', 'list-ordered']];
    const place = ['next', 'prev', 'first', 'last', 'end', 'slide'].includes(k.type);
    const sel = place ? 'place' : k.type;
    const r = await BTS.dialog({
      title: opts.title || 'Link', width: 560,
      body: `<div class="lk-dlg"><div class="lk-kinds">${kinds.map(([v, n, ic]) => `<label class="lk-kind"><input type="radio" name="lk" value="${v}" ${sel === v ? 'checked' : ''} ${v === 'show' && !shows.length ? 'disabled' : ''}>${icon(ic, 18)}<span>${n}</span></label>`).join('')}</div>
        ${opts.text != null ? `<div class="field"><label>Text to display</label><input id="lk-text" value="${esc(opts.text)}"></div>` : ''}
        <div class="lk-pane" data-p="url"><div class="field"><label>Address</label><input id="lk-url" placeholder="https://example.com  or  name@example.com" value="${esc(k.type === 'url' ? k.url : '')}"></div></div>
        <div class="lk-pane" data-p="place"><div class="lk-list" id="lk-place" tabindex="0">
          ${[['next', 'Next slide', 'chevron-right'], ['prev', 'Previous slide', 'chevron-left'], ['first', 'First slide', 'chevrons-left'], ['last', 'Last slide', 'chevrons-right'], ['end', 'End show', 'circle-x']].map(([v, n, ic]) => `<button class="lk-it ${k.type === v ? 'on' : ''}" data-v="${v}">${icon(ic, 16)}<span>${n}</span></button>`).join('')}
          <div class="lk-sep">Slides</div>
          ${P().slides.map((s, i) => `<button class="lk-it ${k.type === 'slide' && k.slide === s.id ? 'on' : ''}" data-v="slide" data-id="${s.id}"><b>${i + 1}</b><span>${esc(X.slideTitle ? X.slideTitle(s, i) : 'Slide ' + (i + 1))}</span></button>`).join('')}
        </div></div>
        <div class="lk-pane" data-p="show"><div class="field"><label>Custom show</label><select id="lk-show">${shows.map(c => `<option value="${c.id}" ${k.show === c.id ? 'selected' : ''}>${esc(c.name)}</option>`).join('')}</select></div><label class="check"><input type="checkbox" id="lk-ret" ${k.ret !== false ? 'checked' : ''}> Show and return</label></div>
        <div class="field"><label>ScreenTip (shown when you point at it)</label><input id="lk-tip" value="${esc(k.tip || '')}"></div></div>`,
      buttons: [...(cur ? [{ label: 'Remove link', value: 'remove' }] : []), { label: 'Cancel', value: null }, { label: 'OK', primary: true, value: (root) => {
        const v = root.querySelector('input[name=lk]:checked').value; const tip = $('#lk-tip', root).value.trim();
        let o = null;
        if (v === 'url') { const u = normUrl($('#lk-url', root).value); if (!u) return null; o = { type: 'url', url: u }; }
        if (v === 'place') { const b = $('#lk-place .lk-it.on', root) || $('#lk-place .lk-it', root); o = { type: b.dataset.v }; if (b.dataset.id) o.slide = b.dataset.id; }
        if (v === 'show') o = { type: 'show', show: $('#lk-show', root).value, ret: $('#lk-ret', root).checked };
        if (o && tip) o.tip = tip;
        if (o && opts.text != null) o.text = $('#lk-text', root).value;
        return o;
      } }],
      onOpen: (root) => {
        const sync = () => { const v = root.querySelector('input[name=lk]:checked').value; root.querySelectorAll('.lk-pane').forEach(p => p.hidden = p.dataset.p !== v); };
        root.addEventListener('change', e => { if (e.target.name === 'lk') sync(); });
        root.addEventListener('click', e => { const b = e.target.closest('.lk-it'); if (!b) return; root.querySelectorAll('.lk-it').forEach(x => x.classList.toggle('on', x === b)); });
        root.addEventListener('dblclick', e => { if (e.target.closest('.lk-it')) root.querySelector('footer .primary, .btn.primary')?.click(); });
        sync(); const on = root.querySelector('.lk-it.on'); if (on) on.scrollIntoView({ block: 'nearest' });
        setTimeout(() => (root.querySelector('input[name=lk]:checked').value === 'url' ? $('#lk-url', root) : $('#lk-place', root))?.focus(), 30);
      },
    });
    return r;
  };

  /* text link inside the box being edited */
  function editingRange() {
    const node = E.editNode && E.editNode(); if (!node) return null;
    const sel = getSelection(); if (!sel.rangeCount) return null; const r = sel.getRangeAt(0); if (!node.contains(r.commonAncestorContainer)) return null;
    return { node, r: r.cloneRange() };
  }
  X.cmd['insert-link'] = async () => {
    const ed = editingRange();
    if (ed) {
      const a0 = (ed.r.startContainer.nodeType === 1 ? ed.r.startContainer : ed.r.startContainer.parentElement).closest('a');
      const text = a0 ? a0.textContent : ed.r.toString();
      const res = await L.dialog(a0 ? Object.assign(L.fromHref(a0.getAttribute('href')), {}) : null, { text, title: 'Insert link' });
      const node = E.editNode() || ed.node; node.focus(); const sel = getSelection(); sel.removeAllRanges(); sel.addRange(ed.r);
      if (!res) return;
      if (res === 'remove') { if (a0) { const t = document.createTextNode(a0.textContent); a0.replaceWith(t); } E.syncEditing(); SL.commit(); return; }
      const href = L.toHref(res); const label = res.text || text || L.describe(res);
      if (a0) { a0.setAttribute('href', href); if (res.text && res.text !== a0.textContent) a0.textContent = res.text; }
      else { document.execCommand('insertHTML', false, `<a href="${esc(href)}">${esc(label)}</a>`); }
      E.syncEditing(); SL.commit(); E.refreshThumb();
      return;
    }
    const els = E.selected();
    if (!els.length) return BTS.toast('Select an object, or some text in a text box, to add a link');
    const res = await L.dialog(els[0].link || null, { title: els.length > 1 ? `Link (${els.length} objects)` : 'Link' });
    if (!res) return;
    els.forEach(el => { if (res === 'remove') delete el.link; else el.link = SL.clone(res); });
    SL.commit(); E.renderCanvas(); E.refreshThumb(true); E.updateRibbon();
    BTS.toast(res === 'remove' ? 'Link removed' : 'Link: ' + L.describe(res) + ' · works in the slide show', { ms: 2600 });
  };
  X.cmd['insert-action'] = X.cmd['insert-link'];
  X.cmd['remove-link'] = () => { const els = E.selected().filter(e => e.link); if (!els.length) return BTS.toast('The selected object has no link'); els.forEach(e => delete e.link); SL.commit(); E.renderCanvas(); E.updateRibbon(); };
  X.cmd['action-buttons'] = (anchor) => {
    const html = `<div class="menu-head">Action buttons</div><div class="shape-grid ab-grid">${L.BUTTONS.map(([k, n]) => `<button data-k="actionButton${k}" title="${esc(n)}">${CMD.shapeIcon ? `<span class="shp-ic" style="width:20px;height:20px">${SL.shapeSVG({ id: 'ab' + k, type: 'shape', kind: 'actionButton' + k, fill: '#d0d5de', stroke: '#47526a', strokeWidth: 1 }, P(), 20, 20)}</span>` : esc(n)}</button>`).join('')}</div><div class="pf-note" style="padding:4px 10px 6px;max-width:260px">Draw the button on the slide, then choose what it does. Buttons work in the slide show.</div>`;
    const pop = document.createElement('div'); pop.innerHTML = html;
    pop.addEventListener('click', (e) => { const b = e.target.closest('[data-k]'); if (!b) return; BTS.closePopover(); E.setDrawMode({ type: 'shape', kind: b.dataset.k }); });
    BTS.popover(anchor, pop);
  };
  // a new action button gets its link straight away
  E.onShapeDrawn = async (el) => {
    if (!L.isButton(el)) return;
    const def = (L.BUTTONS.find(b => 'actionButton' + b[0] === el.kind) || [])[2];
    el.fill = el.fill || 'accent1'; el.html = '';
    el.link = def ? { type: def } : null;
    const res = await L.dialog(el.link, { title: 'Action settings' });
    if (res && res !== 'remove') el.link = res; else if (res === 'remove' || !el.link) delete el.link;
    SL.commit(); E.renderCanvas(); E.refreshThumb(true);
  };

  /* ---------- slide show ---------- */
  L.run = (k, show, rect) => {
    if (!k) return false;
    const P0 = P(); const idxOf = (id) => P0.slides.findIndex(s => s.id === id);
    switch (k.type) {
      case 'url': if (/^https?:|^mailto:/i.test(k.url)) { if (window.bts) bts.openExternal(k.url); else window.open(k.url, '_blank'); } return true;
      case 'next': FX.next(); return true;
      case 'prev': FX.prev(); return true;
      case 'first': FX.jump(show.order[0] ?? 0); return true;
      case 'last': FX.jump(show.order[show.order.length - 1] ?? P0.slides.length - 1); return true;
      case 'end': FX.end(); return true;
      case 'slide': { const i = idxOf(k.slide); if (i < 0) { BTS.toast('That slide no longer exists'); return true; } FX.jump(i); return true; }
      case 'show': {
        const cs = (P0.customShows || []).find(c => c.id === k.show); if (!cs) return true;
        const order = cs.slides.map(idxOf).filter(i => i >= 0); if (!order.length) return true;
        if (k.ret !== false) show.retStack.push({ order: show.order, idx: show.idx, kind: 'show' });
        show.order = order; FX.jump(order[0]); return true;
      }
    }
    return false;
  };
  const prevClick = FX.onShowClick;
  FX.onShowClick = (e, show) => {
    const a = e.target.closest('.show-slide a[href]');
    if (a) { e.preventDefault(); return L.run(L.fromHref(a.getAttribute('href')), show); }
    const n = e.target.closest('.show-slide > .el.has-link');
    if (n) { const el = P().slides[show.idx]?.elements.find(x => x.id === n.dataset.id); if (el && el.link) return L.run(el.link, show, n); }
    return prevClick ? prevClick(e, show) : false;
  };
  // end of a custom show started from a link: go back to where it was started
  const prevNext = FX.beforeNext;
  FX.beforeNext = (show) => {
    if (prevNext && prevNext(show)) return true;
    const top = show.retStack[show.retStack.length - 1];
    if (top && top.kind === 'show' && show.order.indexOf(show.idx) === show.order.length - 1) { show.retStack.pop(); show.order = top.order; FX.jump(top.idx, { transition: false, built: true }); return true; }
    return false;
  };
  document.addEventListener('click', (e) => { if (e.target.closest('#show a[href]')) e.preventDefault(); }, true);

  /* ---------- .pptx export: a:hlinkClick for objects and text runs ---------- */
  const xa = (t) => String(t ?? '').replace(/[&<>"]/g, c => ({ '&': '&amp;', '<': '&lt;', '>': '&gt;', '"': '&quot;' }[c]));
  const JUMP = { next: 'nextslide', prev: 'previousslide', first: 'firstslide', last: 'lastslide', end: 'endshow' };
  /* returns the hlinkClick XML for k; adds relationships through addRel(type, target, external) → rId */
  L.hlinkXML = async (k, ctx) => {
    const tip = k.tip ? ` tooltip="${xa(k.tip)}"` : '';
    if (JUMP[k.type]) return `<a:hlinkClick r:id="" action="ppaction://hlinkshowjump?jump=${JUMP[k.type]}"${tip}/>`;
    if (k.type === 'slide') { const i = ctx.pres.slides.findIndex(s => s.id === k.slide); if (i < 0) return ''; const id = await ctx.addRel('slide', `slide${i + 1}.xml`); return `<a:hlinkClick r:id="${id}" action="ppaction://hlinksldjump"${tip}/>`; }
    if (k.type === 'show') { const ci = (ctx.pres.customShows || []).findIndex(c => c.id === k.show); if (ci < 0) return ''; return `<a:hlinkClick r:id="" action="ppaction://customshow?id=${ci}${k.ret !== false ? '&amp;return=true' : ''}"${tip}/>`; }
    if (k.type === 'url' && k.url) { const id = await ctx.addRel('hyperlink', k.url, true); return `<a:hlinkClick r:id="${id}"${tip}/>`; }
    return '';
  };
  /* object links (by object name) + internal text links ("bts:…" hyperlinks PptxGenJS wrote as external) for one slide */
  L.exportSlide = async (zip, i, pres, names) => {
    const path = `ppt/slides/slide${i + 1}.xml`, rp = `ppt/slides/_rels/slide${i + 1}.xml.rels`;
    let xml = await zip.file(path).async('string'); let rels = zip.file(rp) ? await zip.file(rp).async('string') : '<?xml version="1.0" encoding="UTF-8" standalone="yes"?><Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"></Relationships>';
    const ctx = { pres, addRel: async (type, target, ext) => { const ids = [...rels.matchAll(/Id="rId(\d+)"/g)].map(m => +m[1]); const id = 'rId' + ((ids.length ? Math.max(...ids) : 0) + 1); rels = rels.replace('</Relationships>', `<Relationship Id="${id}" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/${type}" Target="${xa(target)}"${ext ? ' TargetMode="External"' : ''}/></Relationships>`); return id; } };
    let changed = false;
    // text runs: PptxGenJS made an external relationship for every <a href>; internal ones become actions
    for (const m of [...rels.matchAll(/<Relationship Id="(rId\d+)"[^>]*Target="(bts:[^"]*)"[^>]*\/>/g)]) {
      const k = L.fromHref(m[2].replace(/&amp;/g, '&')); const x = k ? await L.hlinkXML(k, ctx) : '';
      rels = rels.replace(m[0], '');
      xml = xml.replace(new RegExp(`<a:hlinkClick r:id="${m[1]}"[^>]*?(/>|>[\\s\\S]*?</a:hlinkClick>)`, 'g'), x); changed = true;
    }
    // objects
    const slide = pres.slides[i];
    for (const el of slide.elements) {
      const k = el.type === 'zoom' && !el.link ? { type: 'slide', slide: el.target } : el.link; if (!k) continue;
      const nm = names[el.id]; if (!nm) continue;
      const x = await L.hlinkXML(k, ctx); if (!x) continue;
      const re = new RegExp(`<p:cNvPr\\b([^>]*?\\bname="${nm.replace(/[.*+?^${}()|[\]\\]/g, '\\$&').replace(/&/g, '&amp;').replace(/"/g, '&quot;')}"[^>]*?)(/>|>)`);
      const mm = re.exec(xml); if (!mm) continue;
      let body = mm[2] === '/>' ? `<p:cNvPr${mm[1]}>${x}</p:cNvPr>` : `<p:cNvPr${mm[1]}>${x}`;
      // drop a hlinkClick PptxGenJS may already have written for the same object
      xml = xml.slice(0, mm.index) + body + xml.slice(mm.index + mm[0].length).replace(/^<a:hlinkClick\b[^>]*?(\/>|>[\s\S]*?<\/a:hlinkClick>)/, '');
      changed = true;
    }
    if (changed) { zip.file(path, xml); zip.file(rp, rels); }
  };

  /* ---------- .pptx import ---------- */
  // node = a:hlinkClick; rels = slide relationships → link (slide jumps as { type:'slide', _path })
  L.importNode = (node, rels) => {
    if (!node) return null;
    const action = node.getAttribute('action') || ''; const id = node.getAttribute('r:id') || '';
    const rel = id && rels[id]; const tip = node.getAttribute('tooltip') || '';
    let k = null; let m;
    if ((m = /hlinkshowjump\?jump=(\w+)/.exec(action))) k = { type: { nextslide: 'next', previousslide: 'prev', firstslide: 'first', lastslide: 'last', endshow: 'end', lastslideviewed: 'prev' }[m[1]] || 'next' };
    else if (/hlinksldjump/.test(action) && rel) k = { type: 'slide', _path: rel.target };
    else if ((m = /customshow\?id=(\d+)(&return=true)?/.exec(action))) k = { type: 'show', _pid: m[1], ret: !!m[2] };
    else if (!action && rel && rel.external) k = { type: 'url', url: rel.target };
    else if (/ppaction:\/\/media/.test(action)) return null;
    if (k && tip) k.tip = tip;
    return k;
  };
  L.hrefFor = (k) => k.type === 'slide' ? 'bts:slidepath:' + k._path : k.type === 'show' ? 'bts:showpid:' + k._pid + (k.ret ? ':ret' : '') : L.toHref(k);
  /* after all slides are read: slide paths / PowerPoint custom show ids → BTS ids */
  L.resolveImported = (out, slidePaths, showIds) => {
    const byPath = {}; slidePaths.forEach((p, i) => { if (out.slides[i]) byPath[p] = out.slides[i].id; });
    const fix = (k) => { if (k.type === 'slide') { k.slide = byPath[k._path]; delete k._path; if (!k.slide) return null; } if (k.type === 'show') { k.show = showIds[k._pid]; delete k._pid; if (!k.show) return null; } return k; };
    out.slides.forEach(s => s.elements.forEach(el => {
      if (el.link) { el.link = fix(el.link); if (!el.link) delete el.link; }
      if (el.html && /bts:(slidepath|showpid):/.test(el.html)) el.html = el.html.replace(/href="bts:slidepath:([^"]+)"/g, (m0, p) => byPath[p] ? `href="bts:slide:${byPath[p]}"` : 'href="bts:next"').replace(/href="bts:showpid:(\d+)(:ret)?"/g, (m0, p, r) => showIds[p] ? `href="bts:show:${showIds[p]}${r || ''}"` : 'href="bts:next"');
    }));
  };

  /* ---------- ribbon state ---------- */
  X.ribbon.push(() => { const b = $('#b-link'); if (b) b.classList.toggle('on', E.selected().some(e => e.link)); });
})();

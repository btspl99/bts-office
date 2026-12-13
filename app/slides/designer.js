/* BTS Slides 1.4 — Designer (Design ▸ Designer): a pane with professional layouts for the current slide, made from
 * what is on it (title, bullet points, pictures, numbers, a quote) in the presentation's theme colours and fonts.
 * Ideas: title + bullets with an accent bar, bullet cards, numbered steps, timeline, big number, quote, comparison,
 * picture right / left / full-bleed with the title on top, picture grid, title slide variants. One click applies an
 * idea (undo with Ctrl+Z). Notes, comments, transitions and animations of kept objects stay.
 */
(function () {
  const $ = (s, r = document) => r.querySelector(s);
  const esc = (s) => BTS.esc(s);
  const X = window.SLX = window.SLX || { cmd: {}, ribbon: [] };
  const D = window.SLDesigner = {};
  const P = () => SL.pres, S = () => SL.slide();
  const f2 = (n) => Math.round(n * 100) / 100;

  /* ---------- what is on the slide ---------- */
  D.analyse = (slide) => {
    const els = slide.elements.filter(e => !e.hidden);
    const titleEl = els.find(e => e.ph === 'title' && !SL.isEmptyText(e)) || els.find(e => e.ph === 'title');
    const title = titleEl ? SL.plainText(titleEl.html).trim() : '';
    const texts = els.filter(e => (e.type === 'text' || (e.type === 'shape' && e.html)) && e !== titleEl && !SL.isEmptyText(e));
    const blocks = texts.map(e => { const d = document.createElement('div'); d.innerHTML = e.html; const items = [...d.querySelectorAll('li, p')].map(n => n.textContent.trim()).filter(Boolean); return { el: e, items }; });
    const lines = blocks.flatMap(b => b.items);
    const images = els.filter(e => e.type === 'image' && e.src);
    const others = els.filter(e => !['text', 'image'].includes(e.type) && !(e.type === 'shape' && e.html) && e !== titleEl);
    const num = (title + ' ' + lines.join(' ')).match(/(?:₹|\$|€|£)?\s?\d[\d,.]*\s?(?:%|x|k|K|M|million|crore|lakh|\+)?/);
    const quote = lines.length >= 1 && lines.length <= 2 && (/^["“'‘]/.test(lines[0]) || (lines.join(' ').length > 40 && lines.length === 1 && !/^\d/.test(lines[0])));
    return { titleEl, title, blocks, lines, images, others, num: num && /\d/.test(num[0]) ? num[0].trim() : null, quote, isTitle: slide.layout === 'title' || slide.layout === 'section' };
  };

  /* ---------- building blocks ---------- */
  const T = (o) => SL.newElement('text', Object.assign({ role: 'body', size: 20, valign: 'top', html: '' }, o));
  const Sh = (o) => SL.newElement('shape', Object.assign({ kind: 'rect', html: '', stroke: 'none' }, o));
  const para = (t) => '<p>' + esc(t) + '</p>';
  const bullets = (items) => '<ul>' + items.map(t => '<li>' + esc(t) + '</li>').join('') + '</ul>';
  function titleOf(a, g, extra) {
    const base = a.titleEl ? SL.clone(a.titleEl) : SL.newElement('text', { ph: 'title', role: 'title', size: 40, placeholder: 'Click to add title', html: '' });
    if (!a.titleEl) base.html = '';
    return Object.assign(base, g, { rot: 0, anim: base.anim }, extra || {});
  }
  const img = (a, k, g, extra) => { const src = a.images[k]; if (!src) return Sh(Object.assign({ fill: 'accent1/l60' }, g)); const im = SL.clone(src); Object.assign(im, g, { rot: 0, crop: cover(src, g) }, extra || {}); return im; };
  // crop so the picture fills the box (keeps the picture's own crop direction centred)
  function cover(src, g) {
    const nat = D.natural[src.src]; if (!nat) return { l: 0, t: 0, r: 0, b: 0 };
    const ar = nat.w / nat.h, br = g.w / g.h;
    if (ar > br) { const k = (1 - br / ar) / 2; return { l: f2(k), r: f2(k), t: 0, b: 0 }; }
    const k = (1 - ar / br) / 2; return { l: 0, r: 0, t: f2(k), b: f2(k) };
  }
  D.natural = {};
  const loadNatural = (a) => Promise.all(a.images.map(im => D.natural[im.src] ? null : new Promise(res => { const i = new Image(); i.onload = () => { D.natural[im.src] = { w: i.naturalWidth, h: i.naturalHeight }; res(); }; i.onerror = res; i.src = SL.assetURL(im.src); })));

  /* ---------- ideas: (a, W, H) → { name, els, layout? } | null ---------- */
  const IDEAS = [
    { id: 'accent', name: 'Accent bar', fit: (a) => a.lines.length >= 1 && !a.isTitle, make: (a, W, H) => [Sh({ x: 0, y: 0, w: 28, h: H, fill: 'accent1' }), titleOf(a, { x: 90, y: 50, w: W - 180, h: 110, valign: 'bottom', align: 'left' }), Sh({ kind: 'line', x: 92, y: 176, w: 120, h: 0, stroke: 'accent2', strokeWidth: 3, fill: 'none' }), T({ x: 90, y: 210, w: W - 180, h: H - 270, size: a.lines.length > 6 ? 20 : 24, pspace: 10, html: bullets(a.lines) })] },
    { id: 'cards', name: 'Cards', fit: (a) => a.lines.length >= 2 && a.lines.length <= 6 && a.lines.every(l => l.length < 120), make: (a, W, H) => {
      const n = a.lines.length, cols = n <= 3 ? n : n === 4 ? 2 : 3, rows = Math.ceil(n / cols), gap = 28, x0 = 80, y0 = 190, cw = (W - 2 * x0 - gap * (cols - 1)) / cols, ch = (H - y0 - 60 - gap * (rows - 1)) / rows;
      const out = [titleOf(a, { x: 80, y: 50, w: W - 160, h: 110, align: 'left', valign: 'middle' })];
      a.lines.forEach((l, k) => { const c = k % cols, r = Math.floor(k / cols); const x = x0 + c * (cw + gap), y = y0 + r * (ch + gap);
        out.push(Sh({ kind: 'roundRect', adj: .08, x, y, w: cw, h: ch, fill: 'accent' + ((k % 6) + 1) + '/l85', shadow: false }), Sh({ x, y, w: 8, h: ch, fill: 'accent' + ((k % 6) + 1) }), T({ x: x + 28, y: y + 20, w: cw - 48, h: ch - 40, valign: 'middle', size: l.length > 60 ? 18 : 22, html: para(l), color: 'text' })); });
      return out; } },
    { id: 'steps', name: 'Numbered steps', fit: (a) => a.lines.length >= 3 && a.lines.length <= 5, make: (a, W, H) => {
      const n = a.lines.length, gap = 24, x0 = 80, w = (W - 2 * x0 - gap * (n - 1)) / n, y = 250;
      const out = [titleOf(a, { x: 80, y: 50, w: W - 160, h: 110, align: 'left' })];
      a.lines.forEach((l, k) => { const x = x0 + k * (w + gap); out.push(Sh({ kind: 'ellipse', x: x + w / 2 - 40, y, w: 80, h: 80, fill: 'accent' + ((k % 6) + 1), html: para(String(k + 1)), size: 28, bold: true, color: '#ffffff' }), T({ x, y: y + 105, w, h: H - y - 160, align: 'center', size: 18, html: para(l) })); });
      return out; } },
    { id: 'timeline', name: 'Timeline', fit: (a) => a.lines.length >= 3 && a.lines.length <= 6, make: (a, W, H) => {
      const n = a.lines.length, x0 = 110, x1 = W - 110, y = H / 2 + 20, step = (x1 - x0) / (n - 1);
      const out = [titleOf(a, { x: 80, y: 50, w: W - 160, h: 110, align: 'left' }), Sh({ kind: 'line', x: x0 - 30, y, w: x1 - x0 + 60, h: 0, stroke: 'accent1', strokeWidth: 4, fill: 'none' })];
      a.lines.forEach((l, k) => { const x = x0 + k * step, up = k % 2 === 0; const m = /^(\d{4}|[A-Z][a-z]{2,8}\s?\d{0,4})[:\s–-]+(.*)$/.exec(l); const head = m ? m[1] : 'Step ' + (k + 1), body = m ? m[2] : l;
        out.push(Sh({ kind: 'ellipse', x: x - 14, y: y - 14, w: 28, h: 28, fill: 'accent' + ((k % 6) + 1), stroke: 'bg', strokeWidth: 3 }),
          T({ x: x - step / 2 + 6, y: up ? y - 170 : y + 34, w: step - 12, h: 136, align: 'center', valign: up ? 'bottom' : 'top', size: 16, html: `<p><b>${esc(head)}</b></p>` + para(body) })); });
      return out; } },
    { id: 'bignum', name: 'Big number', fit: (a) => !!a.num, make: (a, W, H) => {
      const rest = a.lines.filter(l => !l.includes(a.num)); const cap = a.lines.find(l => l.includes(a.num)) || a.title;
      return [Sh({ x: 0, y: 0, w: W * .46, h: H, fill: 'accent1' }), T({ x: 40, y: H / 2 - 150, w: W * .46 - 80, h: 220, align: 'center', valign: 'middle', size: a.num.length > 6 ? 80 : 120, bold: true, color: '#ffffff', role: 'title', html: para(a.num) }),
        T({ x: 40, y: H / 2 + 80, w: W * .46 - 80, h: 120, align: 'center', size: 20, color: '#ffffff', html: para(cap.replace(a.num, '').replace(/^[\s:–-]+/, '') || '') }),
        titleOf(a, { x: W * .46 + 60, y: 80, w: W * .54 - 120, h: 150, align: 'left', valign: 'bottom', size: 36 }), T({ x: W * .46 + 60, y: 260, w: W * .54 - 120, h: H - 320, size: 20, html: rest.length ? bullets(rest) : '' })];
    } },
    { id: 'quote', name: 'Quote', fit: (a) => a.quote || (a.lines.length === 1 && a.lines[0].length > 30), make: (a, W, H) => {
      const q = (a.lines[0] || a.title).replace(/^["“'‘]|["”'’]$/g, ''); const who = a.lines[1] || (a.lines.length ? a.title : '');
      return [Sh({ x: 0, y: 0, w: W, h: H, fill: 'accent1/l88' }), T({ x: 90, y: 40, w: 200, h: 200, size: 200, color: 'accent1', role: 'title', html: para('“'), valign: 'top' }),
        T({ x: 180, y: 170, w: W - 360, h: 300, size: q.length > 140 ? 28 : 36, role: 'title', italic: true, valign: 'middle', align: 'center', html: para(q), color: 'text' }),
        T({ x: 180, y: 500, w: W - 360, h: 60, size: 20, align: 'center', color: 'accent1', html: who && who !== q ? para('— ' + who.replace(/^[-–—\s]+/, '')) : '' }),
        Object.assign(titleOf(a, { x: 80, y: 40, w: W - 160, h: 100 }), { hidden: true }) /* kept (hidden) for the outline and accessibility */];
    } },
    { id: 'compare', name: 'Comparison', fit: (a) => a.blocks.length === 2 || (a.lines.length >= 4 && a.lines.length % 2 === 0), make: (a, W, H) => {
      const L = a.blocks.length === 2 ? a.blocks[0].items : a.lines.slice(0, a.lines.length / 2), R2 = a.blocks.length === 2 ? a.blocks[1].items : a.lines.slice(a.lines.length / 2);
      const cw = (W - 200) / 2; const col = (x, items, k) => [Sh({ kind: 'roundRect', adj: .05, x, y: 180, w: cw, h: 70, fill: 'accent' + k, html: para(items[0] || ''), size: 24, bold: true, color: '#ffffff' }), Sh({ kind: 'roundRect', adj: .03, x, y: 262, w: cw, h: H - 320, fill: 'accent' + k + '/l90' }), T({ x: x + 24, y: 280, w: cw - 48, h: H - 356, size: 20, html: bullets(items.slice(1)) })];
      return [titleOf(a, { x: 80, y: 40, w: W - 160, h: 110, align: 'center' }), ...col(80, L, 1), ...col(120 + cw, R2, 2), Sh({ kind: 'ellipse', x: W / 2 - 28, y: 187, w: 56, h: 56, fill: 'bg', stroke: 'accent1', strokeWidth: 2, html: para('vs'), size: 16, bold: true, color: 'accent1' })];
    } },
    { id: 'picRight', name: 'Picture right', fit: (a) => a.images.length >= 1, make: (a, W, H) => [img(a, 0, { x: W * .5, y: 0, w: W * .5, h: H }), titleOf(a, { x: 70, y: 60, w: W * .5 - 120, h: 160, align: 'left', valign: 'bottom' }), Sh({ x: 72, y: 236, w: 90, h: 6, fill: 'accent1' }), T({ x: 70, y: 270, w: W * .5 - 120, h: H - 330, size: 20, html: a.lines.length ? bullets(a.lines) : '' })] },
    { id: 'picLeft', name: 'Picture left', fit: (a) => a.images.length >= 1, make: (a, W, H) => [img(a, 0, { x: 50, y: 50, w: W * .45, h: H - 100, radius: 4 }), titleOf(a, { x: W * .45 + 100, y: 70, w: W * .55 - 160, h: 150, align: 'left', valign: 'bottom' }), T({ x: W * .45 + 100, y: 250, w: W * .55 - 160, h: H - 310, size: 20, html: a.lines.length ? bullets(a.lines) : '' })] },
    { id: 'picFull', name: 'Full picture', fit: (a) => a.images.length >= 1 && a.lines.length <= 3, make: (a, W, H) => [img(a, 0, { x: 0, y: 0, w: W, h: H }), Sh({ x: 0, y: H * .58, w: W, h: H * .42, fill: '#000000', opacity: .55 }), titleOf(a, { x: 80, y: H * .6, w: W - 160, h: 120, align: 'left', valign: 'bottom', color: '#ffffff' }), T({ x: 80, y: H * .6 + 128, w: W - 160, h: H * .4 - 150, size: 20, color: '#ffffff', html: a.lines.map(para).join('') })] },
    { id: 'picGrid', name: 'Picture grid', fit: (a) => a.images.length >= 2, make: (a, W, H) => {
      const n = Math.min(6, a.images.length), cols = n <= 3 ? n : n === 4 ? 2 : 3, rows = Math.ceil(n / cols), gap = 14, x0 = 80, y0 = 170, cw = (W - 2 * x0 - gap * (cols - 1)) / cols, ch = (H - y0 - 50 - gap * (rows - 1)) / rows;
      const out = [titleOf(a, { x: 80, y: 40, w: W - 160, h: 110, align: 'left' })];
      for (let k = 0; k < n; k++) out.push(img(a, k, { x: x0 + (k % cols) * (cw + gap), y: y0 + Math.floor(k / cols) * (ch + gap), w: cw, h: ch, radius: 3 }));
      return out; } },
    { id: 'titleBand', name: 'Title band', fit: (a) => a.isTitle || (a.lines.length <= 1 && !a.images.length), make: (a, W, H) => [Sh({ x: 0, y: H * .3, w: W, h: H * .4, fill: 'accent1' }), titleOf(a, { x: 100, y: H * .3 + 20, w: W - 200, h: H * .4 - 80, align: 'center', valign: 'middle', color: '#ffffff', size: 54 }), T({ x: 100, y: H * .7 - 70, w: W - 200, h: 50, align: 'center', size: 22, color: '#ffffff', html: a.lines.length ? para(a.lines[0]) : '' }), Sh({ kind: 'line', x: W / 2 - 60, y: H * .78, w: 120, h: 0, stroke: 'accent2', strokeWidth: 3, fill: 'none' })] },
    { id: 'titleSplit', name: 'Split title', fit: (a) => a.isTitle || (a.lines.length <= 2 && !a.images.length), make: (a, W, H) => [Sh({ x: 0, y: 0, w: W * .38, h: H, fill: 'accent1' }), Sh({ kind: 'ellipse', x: W * .38 - 90, y: H / 2 - 90, w: 180, h: 180, fill: 'accent2', opacity: .9 }), titleOf(a, { x: W * .38 + 130, y: 150, w: W * .62 - 210, h: 260, align: 'left', valign: 'bottom', size: 48 }), T({ x: W * .38 + 130, y: 430, w: W * .62 - 210, h: 120, size: 22, color: 'text', html: a.lines.map(para).join('') })] },
  ];
  D.IDEAS = IDEAS;
  D.ideas = (slide = S()) => { const a = D.analyse(slide); const W = SL.W(P()), H = SL.H(P()); return IDEAS.filter(i => i.fit(a)).slice(0, 8).map(i => ({ id: i.id, name: i.name, els: i.make(a, W, H).filter(Boolean), a })); };
  D.apply = (id, slide = S()) => {
    const idea = D.ideas(slide).find(x => x.id === id); if (!idea) return false;
    const a = idea.a; const keep = a.others; // charts, tables, icons… stay where they are, on top
    const titleId = a.titleEl && a.titleEl.id;
    const els = idea.els.map(e => { if (e.id !== titleId) delete e.ph; delete e.placeholder; return e; });
    slide.elements = [...els, ...keep];
    slide.layout = slide.layout === 'title' ? 'title' : 'titleOnly'; slide.design = id;
    return true;
  };

  /* ---------- the pane ---------- */
  CMD.PANES.designer = {
    title: 'Designer',
    html: () => {
      const ideas = D.ideas(); const a = ideas[0] && ideas[0].a;
      if (!ideas.length) return `<div class="ds-empty">${icon('lightbulb', 28)}<p>Add a title, some bullet points or a picture to this slide and Designer will suggest layouts.</p></div>`;
      return `<p class="pf-note ds-note">Ideas for slide ${SL.cur + 1}${a && a.images.length ? ` · ${a.images.length} picture${a.images.length > 1 ? 's' : ''}` : ''}${a && a.lines.length ? ` · ${a.lines.length} point${a.lines.length > 1 ? 's' : ''}` : ''}. Click one to use it; Ctrl+Z undoes it.</p><div class="ds-list">${ideas.map(i => `<button class="ds-idea ${S().design === i.id ? 'on' : ''}" data-ds="${i.id}" title="${esc(i.name)}"><div class="ds-th" data-th="${i.id}"></div><span>${esc(i.name)}</span></button>`).join('')}</div>`;
    },
    wire: (b) => {
      const ideas = D.ideas(); if (!ideas.length) return;
      const draw = () => { const w = Math.max(200, b.clientWidth - 36); ideas.forEach(i => { const host = b.querySelector(`[data-th="${i.id}"]`); if (!host) return; const s = Object.assign(SL.clone(S()), { elements: i.els, layout: S().layout === 'title' ? 'title' : 'titleOnly' }); host.innerHTML = ''; host.appendChild(SL.thumb(s, P(), w, SL.cur)); }); };
      draw(); loadNatural(ideas[0].a).then(() => { if (E.pane === 'designer') { const again = D.ideas(); again.forEach((i, k) => { ideas[k] = i; }); draw(); } });
      b.addEventListener('click', (e) => { const btn = e.target.closest('[data-ds]'); if (!btn) return; if (E.editing) E.endEdit(); if (D.apply(btn.dataset.ds)) { E.sel = []; SL.commit(); E.renderAll(); BTS.toast('Design applied · Ctrl+Z to undo', { ms: 1800 }); } });
    },
  };
  X.cmd['designer'] = () => { if (E.editing) E.endEdit(); E.openPane('designer'); };
  // keep ideas in step with the slide while the pane is open
  let last = '';
  X.ribbon.push(() => { const b = $('#b-designer'); if (b) b.classList.toggle('on', E.pane === 'designer'); if (E.pane !== 'designer' || E.editing) return; const k = SL.cur + ':' + JSON.stringify(S().elements.map(e => [e.type, e.html, e.src])).length; if (k !== last) { last = k; clearTimeout(D._t); D._t = setTimeout(() => E.pane === 'designer' && E.refreshPane('force'), 250); } });
})();

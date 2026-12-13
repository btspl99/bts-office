/* BTS Slides 1.4 — Morph transition.
 * Objects that appear on both slides move, resize, rotate, change colour and fade smoothly into their new state; the
 * rest fade in or out. Pairs are found (in this order) by:
 *   1. the same object (a slide made with Duplicate Slide, or a pasted copy: el.mk / el.id),
 *   2. the same name when the name starts with "!!" (PowerPoint's rule) or was set by the user,
 *   3. the same kind of object with the same text (or the same picture / icon / chart),
 *   4. the same kind of shape, nearest first (only when each slide has one of that kind left).
 * Used by the slide show and Transitions ▸ Preview (FX.customTrans.morph), and by the .pptx export, which gives the
 * pairs matching "!!" names so PowerPoint morphs them the same way (SLMorph.pairs).
 */
(function () {
  const M = window.SLMorph = {};
  const key = (el) => el.mk || el.id;
  const txt = (el) => (el.type === 'table' ? el.rows.map(r => r.map(c => SL.plainText(c.html)).join('\t')).join('\n') : SL.plainText(el.html || '')).trim().replace(/\s+/g, ' ');
  const sig = (el) => el.type === 'image' ? 'img:' + el.src : el.type === 'icon' ? 'icon:' + el.name : el.type === 'chart' ? 'chart:' + JSON.stringify(el.chart && el.chart.categories) : el.type === 'equation' ? 'eq:' + el.eq : el.type === 'zoom' ? 'zoom:' + el.target : el.type === 'video' || el.type === 'audio' ? el.type + ':' + el.src : '';
  const userName = (el) => el.name && !/^(SmartArt|Icon|Equation|Picture|Ink)\b/.test(el.name) ? el.name : '';
  const sameKind = (a, b) => a.type === b.type && (a.type !== 'shape' || a.kind === b.kind);

  /** pairs between two element lists → [[a, b], …] */
  M.pairs = (A, B) => {
    const out = []; const usedA = new Set(), usedB = new Set();
    const take = (a, b) => { out.push([a, b]); usedA.add(a); usedB.add(b); };
    const pass = (test) => A.forEach(a => { if (usedA.has(a)) return; const b = B.find(x => !usedB.has(x) && test(a, x)); if (b) take(a, b); });
    pass((a, b) => key(a) === key(b) || a.id === b.mk || b.id === a.mk || (a.mk && a.mk === b.mk));
    pass((a, b) => { const n = userName(a); return n && n === userName(b); });
    pass((a, b) => { if (!sameKind(a, b) && !(a.type === 'text' && b.type === 'shape') && !(a.type === 'shape' && b.type === 'text')) return false; const s = sig(a); if (s) return s === sig(b); const t = txt(a); return t && t === txt(b); });
    pass((a, b) => a.ph && a.ph === b.ph && a.type === b.type);
    // same kind, nearest, only when the choice is unambiguous on both sides
    const groups = {};
    A.filter(a => !usedA.has(a) && a.type !== 'text').forEach(a => { const k = a.type + ':' + (a.kind || ''); (groups[k] = groups[k] || { a: [], b: [] }).a.push(a); });
    B.filter(b => !usedB.has(b) && b.type !== 'text').forEach(b => { const k = b.type + ':' + (b.kind || ''); if (groups[k]) groups[k].b.push(b); });
    Object.values(groups).forEach(g => { if (g.a.length === 1 && g.b.length === 1 && !sig(g.a[0])) take(g.a[0], g.b[0]); });
    return out;
  };

  /* ---------- the transition ---------- */
  const box = (el) => ({ x: el.x, y: el.y, w: Math.max(1, el.w), h: Math.max(1, el.h), r: el.rot || 0, o: el.opacity ?? 1 });
  const T = (from, to) => { // transform that puts a node drawn at `to` onto `from` (both boxes), centre-origin
    const dx = (from.x + from.w / 2) - (to.x + to.w / 2), dy = (from.y + from.h / 2) - (to.y + to.h / 2);
    return `translate(${dx}px, ${dy}px) rotate(${from.r}deg) scale(${from.w / to.w}, ${from.h / to.h})`;
  };
  const elsOf = (slide) => slide ? [...slide.elements.filter(e => !e.hidden), ...SL.footerEls(slide, SL.pres, SL.pres.slides.indexOf(slide))] : [];
  FX.customTrans.morph = (container, fromNode, toNode, tr) => {
    const P = SL.pres; const dur = tr.dur || 1000;
    const sa = P.slides.find(s => s.id === fromNode.dataset.sid), sb = P.slides.find(s => s.id === toNode.dataset.sid);
    if (!sa || !sb || matchMedia('(prefers-reduced-motion: reduce)').matches) { container.appendChild(toNode); return FX.anim(toNode, [{ opacity: 0 }, { opacity: 1 }], Math.min(dur, 600)).then(() => { if (fromNode.parentNode) fromNode.remove(); }); }
    const ease = 'cubic-bezier(.45,.05,.25,1)';
    container.appendChild(toNode);
    const pairs = M.pairs(elsOf(sa), elsOf(sb));
    const mapB = new Map(pairs.map(([a, b]) => [b.id, a])), mapA = new Map(pairs.map(([a, b]) => [a.id, b]));
    const nodeOf = (root, id) => root.querySelector(`:scope > .el[data-id="${CSS.escape(id)}"]`);
    // background + theme graphics of the new slide fade in over the old slide
    const bgCSS = toNode.style.background; toNode.style.background = 'transparent';
    const bg = document.createElement('div'); bg.className = 'morph-bg'; bg.style.cssText = `position:absolute;inset:0;background:${bgCSS}`; toNode.insertBefore(bg, toNode.firstChild);
    const ps = [FX.anim(bg, [{ opacity: 0 }, { opacity: 1 }], dur * .7, 'ease')];
    [...toNode.children].filter(n => n !== bg && !n.classList.contains('el')).forEach(n => ps.push(FX.anim(n, [{ opacity: 0 }, { opacity: 1 }], dur * .7)));
    // old slide's objects are drawn as clones inside the new slide (above it) so they can move and fade
    const clones = [];
    [...fromNode.querySelectorAll(':scope > .el')].forEach(n => {
      n.style.visibility = 'hidden';
      const a = elsOf(sa).find(e => e.id === n.dataset.id); if (!a) return;
      const c = n.cloneNode(true); c.style.visibility = ''; c.classList.add('morph-ghost'); c.style.transformOrigin = '50% 50%';
      toNode.appendChild(c); clones.push(c);
      const b = mapA.get(a.id); const A = box(a);
      if (b) { const B = box(b); ps.push(FX.anim(c, [{ transform: `translate(0px, 0px) rotate(${A.r}deg) scale(1, 1)`, opacity: A.o }, { opacity: A.o, offset: .45 }, { transform: T(B, A), opacity: 0 }], dur, ease)); }
      else ps.push(FX.anim(c, [{ opacity: A.o }, { opacity: 0 }], dur * .55, 'ease-out'));
    });
    [...toNode.querySelectorAll(':scope > .el:not(.morph-ghost)')].forEach(n => {
      const b = elsOf(sb).find(e => e.id === n.dataset.id); if (!b) return;
      const a = mapB.get(b.id); const B = box(b); n.style.transformOrigin = '50% 50%';
      if (a) { const A = box(a); ps.push(FX.anim(n, [{ transform: T(A, B), opacity: 0 }, { opacity: B.o, offset: .45 }, { transform: `translate(0px, 0px) rotate(${B.r}deg) scale(1, 1)`, opacity: B.o }], dur, ease)); }
      else ps.push(FX.anim(n, [{ opacity: 0 }, { opacity: 0, offset: .35 }, { opacity: B.o }], dur, 'ease-in'));
    });
    return Promise.all(ps).then(() => {
      clones.forEach(c => c.remove()); bg.remove(); toNode.style.background = bgCSS;
      [...toNode.querySelectorAll(':scope > .el')].forEach(n => { n.style.transformOrigin = ''; n.style.opacity = ''; const b = elsOf(sb).find(e => e.id === n.dataset.id); n.style.transform = b && b.rot ? `rotate(${b.rot}deg)` : ''; if (b && b.opacity != null && b.opacity < 1) n.style.opacity = b.opacity; });
      if (fromNode.parentNode) fromNode.remove();
    });
  };

  /** "!!" names for the .pptx export: { slideIndex: { elId: name } } for every slide whose transition is Morph */
  M.exportNames = (pres) => {
    const out = {}; let n = 0;
    for (let i = 1; i < pres.slides.length; i++) {
      const s = pres.slides[i]; if (!s.transition || s.transition.type !== 'morph') continue;
      const prev = pres.slides[i - 1];
      M.pairs(prev.elements.filter(e => !e.hidden && !e.ph || (e.ph && !SL.isEmptyText(e))), s.elements.filter(e => !e.hidden)).forEach(([a, b]) => {
        out[i - 1] = out[i - 1] || {}; out[i] = out[i] || {};
        const nm = out[i - 1][a.id] || ('!!Morph ' + (++n));
        out[i - 1][a.id] = nm; out[i][b.id] = nm;
      });
    }
    return out;
  };
})();

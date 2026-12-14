/* BTS Docs 1.4 — Thesaurus (Review ▸ Thesaurus, Shift+F7, right-click ▸ Synonyms). Works offline.
 * Data: app/dict/th_en.gz — the LibreOffice English thesaurus th_en_US_v2 (built from Princeton WordNet 2.1,
 * see app/dict/WordNet-LICENSE.txt), compacted to one line per meaning: "pos|term|term^g|…" where ^g = broader term,
 * ^s = similar, ^r = related, ^x = antonym. It is loaded the first time the thesaurus is used. */
(function () {
  const D = window.Docs; const { $, $$ } = D; const esc = BTS.esc;
  const C = D.cmds = D.cmds || {}; D.lateInits = D.lateInits || [];
  const T = D.thes = { syn: null, idx: null, loading: null, target: null };
  const POS = { n: 'noun', v: 'verb', a: 'adjective', r: 'adverb', '?': '' };

  D.loadThesaurus = () => {
    if (T.idx) return Promise.resolve(true);
    if (T.loading) return T.loading;
    T.loading = (async () => {
      const res = await fetch('dict/th_en.gz'); if (!res.ok) throw new Error('The thesaurus file is missing.');
      const txt = await new Response(res.body.pipeThrough(new DecompressionStream('gzip'))).text();
      const syn = txt.split('\n'); const idx = new Map();
      for (let i = 0; i < syn.length; i++) {
        const parts = syn[i].split('|');
        for (let k = 1; k < parts.length; k++) { const t = parts[k]; if (t.includes('^')) continue; const key = t.toLowerCase(); const a = idx.get(key); if (a) { if (a[a.length - 1] !== i) a.push(i); } else idx.set(key, [i]); }
      }
      T.syn = syn; T.idx = idx; return true;
    })();
    T.loading.catch(() => { T.loading = null; });
    return T.loading;
  };
  /** Base forms to try for an inflected word. */
  function candidates(w) {
    const l = w.toLowerCase().trim().replace(/[’']s$/, ''); const out = [l];
    const add = (x) => { if (x && x.length > 1 && !out.includes(x)) out.push(x); };
    if (/ies$/.test(l)) add(l.replace(/ies$/, 'y')); if (/(s|x|z|ch|sh)es$/.test(l)) add(l.replace(/es$/, '')); if (/s$/.test(l) && !/ss$/.test(l)) add(l.slice(0, -1));
    if (/ied$/.test(l)) add(l.replace(/ied$/, 'y')); if (/ed$/.test(l)) { add(l.slice(0, -2)); add(l.slice(0, -1)); if (/(.)\1ed$/.test(l)) add(l.slice(0, -3)); }
    if (/ing$/.test(l)) { add(l.slice(0, -3)); add(l.slice(0, -3) + 'e'); if (/(.)\1ing$/.test(l)) add(l.slice(0, -4)); }
    if (/ier$/.test(l)) add(l.replace(/ier$/, 'y')); if (/iest$/.test(l)) add(l.replace(/iest$/, 'y')); if (/er$/.test(l)) { add(l.slice(0, -2)); add(l.slice(0, -1)); } if (/est$/.test(l)) { add(l.slice(0, -3)); add(l.slice(0, -2)); }
    if (/ly$/.test(l)) add(l.slice(0, -2));
    return out;
  }
  /** Meanings of a word: [{pos, label, syns:[], related:[], antonyms:[]}] and the form that matched. */
  D.lookupWord = (w) => {
    if (!T.idx) return null;
    for (const c of candidates(w)) {
      const ids = T.idx.get(c); if (!ids) continue;
      const seen = new Set();
      const meanings = ids.map(i => {
        const p = T.syn[i].split('|'); const pos = p[0]; const terms = p.slice(1);
        const plain = terms.filter(t => !t.includes('^') && t.toLowerCase() !== c);
        const rel = terms.filter(t => /\^[gsr]$/.test(t)).map(t => t.slice(0, -2)).filter(t => t.toLowerCase() !== c);
        const ant = terms.filter(t => /\^x$/.test(t)).map(t => t.slice(0, -2));
        return { pos, label: plain[0] || rel[0] || c, syns: plain, related: rel, antonyms: ant };
      }).filter(m => { const k = m.pos + m.syns.join('|') + m.related.join('|'); if (seen.has(k)) return false; seen.add(k); return m.syns.length || m.related.length || m.antonyms.length; });
      const order = { n: 0, v: 1, a: 2, r: 3 }; meanings.sort((a, b) => (order[a.pos] ?? 4) - (order[b.pos] ?? 4));
      return { word: c, meanings };
    }
    return { word: w.toLowerCase(), meanings: [] };
  };
  D.keepCase = (src, w) => { if (src.length > 1 && src === src.toUpperCase() && /\p{L}/u.test(src)) return w.toUpperCase(); if (/^\p{Lu}/u.test(src) && /^\p{Ll}/u.test(w)) return w[0].toUpperCase() + w.slice(1); return w; };

  /* ---------- target word ---------- */
  function wordRangeAt(node, off) {
    if (!node || node.nodeType !== 3) return null; const t = node.data; let a = off, b = off;
    const re = /[\p{L}\p{N}'’-]/u; while (a > 0 && re.test(t[a - 1])) a--; while (b < t.length && re.test(t[b])) b++;
    while (a < b && /['’-]/.test(t[a])) a++; while (b > a && /['’-]/.test(t[b - 1])) b--;
    if (a === b) return null; const r = document.createRange(); r.setStart(node, a); r.setEnd(node, b); return r;
  }
  D.wordRangeAt = wordRangeAt;
  function currentWordRange() { const r = D.range() || D.lastRange(); if (!r) return null; if (!r.collapsed) return r.toString().trim() && r.toString().length < 60 ? r : null; return wordRangeAt(r.startContainer, r.startOffset); }
  function replaceTarget(word) {
    const r = T.target; if (!r || !r.startContainer.isConnected) { BTS.toast('Click a word in the document first.'); return; }
    if (D.isProtected()) { BTS.toast('This document is read-only.'); return; }
    const src = r.toString(); const out = D.keepCase(src, word);
    const s = getSelection(); (D.rootOf(r.startContainer) || D.doc).focus({ preventScroll: true }); s.removeAllRanges(); s.addRange(r);
    D.insertText(out);
    const after = D.range(); if (after && after.startContainer.nodeType === 3) { const o = after.startOffset; if (o >= out.length && after.startContainer.data.slice(o - out.length, o) === out) { const nr = document.createRange(); nr.setStart(after.startContainer, o - out.length); nr.setEnd(after.startContainer, o); T.target = nr; s.removeAllRanges(); s.addRange(nr); } }
    T._skip = Date.now(); BTS.toast(`Replaced “${src}” with “${out}”`);
  }
  D.thesReplace = replaceTarget;

  /* ---------- pane ---------- */
  D.toggleThesaurus = async (on, word) => {
    const p = $('#thes-pane'); const show = on ?? p.classList.contains('hidden');
    p.classList.toggle('hidden', !show); $('#btn-thes')?.classList.toggle('on', show); D.scheduleLayout(30);
    if (!show) { D.restoreFocus(); return; }
    let w = word;
    if (!w) { const r = currentWordRange(); if (r) { T.target = r.cloneRange(); w = r.toString().trim(); } }
    $('#thes-q').value = w || ''; await D.thesShow(w || '');
    if (!w) setTimeout(() => $('#thes-q').focus(), 30);
  };
  D.thesShow = async (w) => {
    const out = $('#thes-res'); w = (w || '').trim();
    if (!T.idx) { out.innerHTML = `<div class="empty-note">${icon('loader-circle', 18)} Loading the thesaurus…</div>`; try { await D.loadThesaurus(); } catch (e) { out.innerHTML = `<div class="empty-note">The thesaurus couldn’t be loaded (${esc(e.message)}).</div>`; return; } }
    if (!w) { out.innerHTML = '<div class="empty-note">Select a word in the document, or type one above, to see words with a similar meaning.</div>'; return; }
    const res = D.lookupWord(w);
    if (!res || !res.meanings.length) { out.innerHTML = `<div class="empty-note">No results for “${esc(w)}”. Check the spelling, or try a simpler form of the word.</div>`; return; }
    const chip = (t, cls = '') => `<span class="th-chip ${cls}" data-w="${esc(t)}" title="Click to use “${esc(t)}”"><span>${esc(t)}</span><button class="th-look" data-look="${esc(t)}" title="Look up “${esc(t)}”">${icon('search', 12)}</button></span>`;
    const ants = [...new Set(res.meanings.flatMap(m => m.antonyms))];
    out.innerHTML = `<div class="th-word">${esc(res.word)}${res.word !== w.toLowerCase() ? ` <small>(from “${esc(w)}”)</small>` : ''}</div>` +
      res.meanings.slice(0, 24).map(m => `<div class="th-m"><div class="th-mh"><span class="th-pos">${POS[m.pos] || ''}</span> ${esc(m.label)}</div><div class="th-chips">${m.syns.map(t => chip(t)).join('')}${m.related.slice(0, 8).map(t => chip(t, 'rel')).join('')}</div></div>`).join('') +
      (ants.length ? `<div class="th-m"><div class="th-mh"><span class="th-pos">antonyms</span></div><div class="th-chips">${ants.map(t => chip(t, 'ant')).join('')}</div></div>` : '') +
      `<div class="th-foot">${T.target && T.target.startContainer.isConnected ? `Click a word to replace “${esc(T.target.toString())}”.` : 'Click a word in your document first to replace it.'} Grey words are broader or related terms.</div>`;
  };
  function wirePane() {
    const q = $('#thes-q');
    q.addEventListener('keydown', e => { if (e.key === 'Enter') { e.preventDefault(); D.thesShow(q.value); } if (e.key === 'Escape') D.toggleThesaurus(false); });
    const res = $('#thes-res');
    res.addEventListener('mousedown', e => { if (e.target.closest('.th-chip')) e.preventDefault(); });
    res.addEventListener('click', e => {
      const lk = e.target.closest('[data-look]'); if (lk) { q.value = lk.dataset.look; D.thesShow(lk.dataset.look); return; }
      const c = e.target.closest('.th-chip'); if (c) replaceTarget(c.dataset.w);
    });
    res.addEventListener('dblclick', e => { const c = e.target.closest('.th-chip'); if (c) { e.preventDefault(); } });
    // follow the caret while the pane is open
    document.addEventListener('selectionchange', () => {
      if ($('#thes-pane').classList.contains('hidden')) return; const r = D.range(); if (!r || Date.now() - (T._skip || 0) < 800) return;
      clearTimeout(T._t); T._t = setTimeout(() => { const wr = currentWordRange(); if (!wr) return; const w = wr.toString().trim(); if (w && w !== q.value) { T.target = wr.cloneRange(); q.value = w; D.thesShow(w); } }, 350);
    });
  }
  /* right-click ▸ Synonyms */
  D.synonymItems = (e) => {
    let r = null; const sel = D.range();
    if (sel && !sel.collapsed && sel.toString().trim() && !/\s/.test(sel.toString().trim())) r = sel.cloneRange();
    else { const p = document.caretRangeFromPoint && document.caretRangeFromPoint(e.clientX, e.clientY); if (p) r = wordRangeAt(p.startContainer, p.startOffset); }
    if (!r || !/\p{L}/u.test(r.toString())) return [];
    const w = r.toString();
    if (!T.idx) { D.loadThesaurus().catch(() => { }); return [{ label: 'Synonyms…', icon: 'book-a', kbd: 'Shift+F7', action: () => { T.target = r; D.toggleThesaurus(true, w); } }]; }
    const res = D.lookupWord(w); const list = []; (res && res.meanings || []).forEach(m => m.syns.forEach(s => { if (!list.includes(s) && list.length < 7) list.push(s); }));
    const items = [{ head: list.length ? 'Synonyms' : 'No synonyms for “' + w + '”' }, ...list.map(s => ({ label: D.keepCase(w, s), action: () => { T.target = r; replaceTarget(s); } }))];
    items.push({ label: 'Thesaurus…', icon: 'book-a', kbd: 'Shift+F7', action: () => { T.target = r; D.toggleThesaurus(true, w); } });
    return items;
  };

  D.lateInits.push(() => {
    wirePane();
    document.addEventListener('keydown', e => { if (e.key === 'F7' && e.shiftKey && !e.ctrlKey && !e.altKey && !document.querySelector('.modal-back')) { e.preventDefault(); D.toggleThesaurus(); } });
  });
  C['thesaurus'] = () => D.toggleThesaurus();
  C['thes-close'] = () => D.toggleThesaurus(false);
  D.SAFE_CMDS.add('thesaurus'); D.SAFE_CMDS.add('thes-close');
})();

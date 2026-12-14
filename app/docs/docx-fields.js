/* BTS Docs 1.4 — reading Word bookmarks, REF / PAGEREF / NOTEREF / XE / INDEX fields and content controls (w:sdt)
 * from .docx. Before mammoth converts the document, D.docxPreprocess() swaps each of them for a marker run
 * ( + code + index + ) and remembers its details; after conversion D.applyDocxMarkers() turns the
 * markers into BTS Docs elements (bookmarks, cross-references, index entries, index, form controls). */
(function () {
  const D = window.Docs; const { $$ } = D;
  const W = 'http://schemas.openxmlformats.org/wordprocessingml/2006/main';
  const XMLNS = 'http://www.w3.org/XML/1998/namespace';
  const FIELD = /^\s*(XE|INDEX|PAGEREF|NOTEREF|REF)\s/i;

  D.docxPreprocess = (xml) => {
    const doc = new DOMParser().parseFromString(xml, 'application/xml');
    if (doc.getElementsByTagName('parsererror').length) return { xml, info: null };
    const info = [];
    const run = (code) => { const r = doc.createElementNS(W, 'w:r'); const t = doc.createElementNS(W, 'w:t'); t.setAttributeNS(XMLNS, 'xml:space', 'preserve'); t.textContent = '' + code + ''; r.appendChild(t); return r; };
    const mk = (code, data) => run(code + (info.push(data) - 1));
    const closestP = (n) => { let p = n.parentNode; while (p && p.nodeName !== 'w:p') { if (p.nodeName === 'w:body' || p.nodeName === '#document') return null; p = p.parentNode; } return p; };
    const kid = (el, n) => el ? [...el.children].find(c => c.nodeName === n) || null : null;
    const textOf = (el) => [...el.getElementsByTagName('w:t')].map(t => t.textContent).join('');
    let changed = false;
    // 1. inline content controls
    [...doc.getElementsByTagName('w:sdt')].reverse().forEach(sdt => {
      if (!sdt.parentNode || !closestP(sdt)) return; const pr = kid(sdt, 'w:sdtPr'); if (!pr) return;
      const o = {}; const cb = kid(pr, 'w14:checkbox'), dl = kid(pr, 'w:dropDownList') || kid(pr, 'w:comboBox'), dt = kid(pr, 'w:date'), tx = kid(pr, 'w:text');
      if (cb) { o.type = 'check'; const ch = cb.getElementsByTagName('w14:checked')[0]; o.val = ch && /^(1|true|on)$/.test(ch.getAttribute('w14:val') || '') ? '1' : '0'; }
      else if (dl) { o.type = 'drop'; o.opts = [...dl.getElementsByTagName('w:listItem')].map(li => li.getAttribute('w:displayText') || li.getAttribute('w:value') || '').filter(Boolean); }
      else if (dt) { o.type = 'date'; o.val = (dt.getAttribute('w:fullDate') || '').slice(0, 10); const df = dt.getElementsByTagName('w:dateFormat')[0]; o.fmt = df ? df.getAttribute('w:val') : 'dd-MM-yyyy'; }
      else if (tx) o.type = 'text';
      else return;
      const al = kid(pr, 'w:alias'), tg = kid(pr, 'w:tag'); if (al) o.title = al.getAttribute('w:val') || ''; if (tg) o.tag = tg.getAttribute('w:val') || '';
      o.empty = !!kid(pr, 'w:showingPlcHdr'); const sc = kid(sdt, 'w:sdtContent'); o.text = sc ? textOf(sc) : '';
      sdt.replaceWith(mk('C', o)); changed = true;
    });
    // 2. simple fields
    [...doc.getElementsByTagName('w:fldSimple')].forEach(f => { const instr = f.getAttribute('w:instr') || ''; const m = instr.match(FIELD); if (!m || !f.parentNode) return; f.replaceWith(mk(m[1].toUpperCase() === 'INDEX' ? 'X' : 'F', { instr, result: textOf(f) })); changed = true; });
    // 3. complex fields (fldChar begin … separate … end)
    const stack = [];
    const handle = (f) => {
      const m = f.instr.match(FIELD); if (!m) return; const ty = m[1].toUpperCase();
      const a = f.runs[0], z = f.runs[f.runs.length - 1]; const p1 = closestP(a), p2 = closestP(z); if (!p1 || !p2) return;
      if (p1 === p2) { a.parentNode.insertBefore(mk(ty === 'INDEX' ? 'X' : 'F', { instr: f.instr, result: f.result }), a); f.runs.forEach(r => r.parentNode && r.remove()); changed = true; return; }
      if (ty !== 'INDEX' || p1.parentNode !== p2.parentNode) return;
      const np = doc.createElementNS(W, 'w:p'); np.appendChild(mk('X', { instr: f.instr, result: '' })); p1.parentNode.insertBefore(np, p1);
      let n = p1; while (n) { const nx = n.nextSibling; const stop = n === p2; n.remove(); if (stop) break; n = nx; }
      changed = true;
    };
    for (const r of [...doc.getElementsByTagName('w:r')]) {
      if (!r.parentNode) continue;
      const fc = kid(r, 'w:fldChar'); const ty = fc ? fc.getAttribute('w:fldCharType') : null;
      if (ty === 'begin') { stack.push({ runs: [r], instr: '', sep: false, result: '' }); continue; }
      if (!stack.length) continue;
      const top = stack[stack.length - 1]; top.runs.push(r);
      [...r.children].filter(c => c.nodeName === 'w:instrText').forEach(x => { top.instr += x.textContent; });
      if (ty === 'separate') { top.sep = true; continue; }
      if (ty === 'end') { const f = stack.pop(); if (stack.length) { const par = stack[stack.length - 1]; par.runs.push(...f.runs.filter(x => !par.runs.includes(x))); if (par.sep) par.result += f.result; } else handle(f); continue; }
      if (top.sep) top.result += [...r.children].filter(c => c.nodeName === 'w:t').map(t => t.textContent).join('');
    }
    // 4. bookmarks
    const ends = new Map(); [...doc.getElementsByTagName('w:bookmarkEnd')].forEach(e => ends.set(e.getAttribute('w:id'), e));
    [...doc.getElementsByTagName('w:bookmarkStart')].forEach(b => {
      const name = b.getAttribute('w:name') || ''; if (!name || name === '_GoBack' || !closestP(b)) return;
      const i = info.push({ name }) - 1; b.replaceWith(run('B' + i)); changed = true;
      const e = ends.get(b.getAttribute('w:id')); if (e && e.parentNode && closestP(e)) e.replaceWith(run('E' + i));
    });
    return { xml: changed ? new XMLSerializer().serializeToString(doc) : xml, info: changed ? info : null };
  };

  const BLOCK = 'p,h1,h2,h3,h4,h5,h6,li,td,th,pre,blockquote';
  D.applyDocxMarkers = (holder, info) => {
    const re = /([CFXBE])(\d+)/g;
    const tw = document.createTreeWalker(holder, NodeFilter.SHOW_TEXT); const hits = []; let t;
    while ((t = tw.nextNode())) if (t.data.includes('')) hits.push(t);
    hits.forEach(t => {
      const frag = document.createDocumentFragment(); let last = 0, m; re.lastIndex = 0;
      while ((m = re.exec(t.data))) { if (m.index > last) frag.appendChild(document.createTextNode(t.data.slice(last, m.index))); const s = document.createElement('span'); s.dataset.mk = m[1]; s.dataset.mi = m[2]; frag.appendChild(s); last = m.index + m[0].length; }
      if (last < t.data.length) frag.appendChild(document.createTextNode(t.data.slice(last)));
      t.replaceWith(frag);
    });
    const mks = (code) => $$(`span[data-mk="${code}"]`, holder);
    // content controls
    mks('C').forEach(s => {
      const o = info[+s.dataset.mi] || {}; let c;
      if (o.type === 'check') c = D.makeCtl('check', { val: o.val === '1', title: o.title, tag: o.tag });
      else if (o.type === 'drop') { const v = o.empty ? '' : o.text; const opts = o.opts.slice(); if (v && !opts.includes(v)) opts.push(v); c = D.makeCtl('drop', { opts, val: v, title: o.title, tag: o.tag }); if (o.empty && o.text) { c.dataset.ph = o.text; D.renderCtl(c); } }
      else if (o.type === 'date') { c = D.makeCtl('date', { val: o.empty ? '' : o.val, fmt: o.fmt || 'dd-MM-yyyy', title: o.title, tag: o.tag }); if (o.empty && o.text) { c.dataset.ph = o.text; D.renderCtl(c); } if (!o.empty && !o.val && o.text) c.textContent = o.text; }
      else { c = D.makeCtl('text', { val: o.empty ? '' : o.text, ph: o.empty && o.text ? o.text : undefined, title: o.title, tag: o.tag }); }
      s.replaceWith(c);
    });
    // fields
    mks('F').forEach(s => {
      const o = info[+s.dataset.mi] || {}; const instr = o.instr || '';
      if (/^\s*XE\s/i.test(instr)) {
        const x = document.createElement('span'); x.className = 'xe'; x.contentEditable = 'false';
        const m = instr.match(/XE\s+"([^"]*)"/i) || instr.match(/XE\s+(\S+)/i); const text = m ? m[1] : '';
        const k = text.search(/(?<!\\):/); const main = (k >= 0 ? text.slice(0, k) : text).replace(/\\:/g, ':').trim(); const sub = k >= 0 ? text.slice(k + 1).split(/(?<!\\):/)[0].replace(/\\:/g, ':').trim() : '';
        x.dataset.xe = main; if (sub) x.dataset.xs = sub;
        const see = instr.match(/\\t\s+"([^"]*)"/i); if (see) x.dataset.xsee = see[1].replace(/^\s*see\s+/i, '');
        if (/\\b\b/.test(instr)) x.dataset.xb = '1'; if (/\\i\b/.test(instr)) x.dataset.xi = '1';
        if (main) s.replaceWith(x); else s.remove(); return;
      }
      const x = document.createElement('span'); x.className = 'xref'; x.contentEditable = 'false'; x.dataset.instr = instr; x.textContent = o.result || ''; s.replaceWith(x);
    });
    // index
    mks('X').forEach(s => {
      const o = info[+s.dataset.mi] || {}; const instr = o.instr || '';
      const el = document.createElement('div'); el.className = 'idx'; el.contentEditable = 'false';
      const c = instr.match(/\\c\s+"?(\d)/i); el.dataset.cols = c ? String(Math.min(4, +c[1])) : '1';
      el.dataset.rn = /\\e\s+"\t"/.test(instr) || /\\e\s+"\s*"/.test(instr) ? '1' : '0'; if (/\\h\s/i.test(instr)) el.dataset.hd = '1';
      const blk = s.closest(BLOCK); if (blk && blk.parentNode && !blk.textContent.trim() && blk.tagName === 'P') blk.replaceWith(el); else s.replaceWith(el);
    });
    // bookmarks
    const alias = new Map();
    mks('B').forEach(s => {
      const i = s.dataset.mi; const o = info[+i] || {}; const name = o.name; const e = holder.querySelector(`span[data-mk="E"][data-mi="${i}"]`);
      if (!name) { s.remove(); if (e) e.remove(); return; }
      if (name[0] === '_') { // hidden (Word's _Toc / _Ref …): give the target an id
        let nx = s.nextSibling; while (nx && ((nx.nodeType === 3 && !nx.data.trim()) || (nx.nodeType === 1 && nx.dataset && nx.dataset.mk))) nx = nx.nextSibling;
        let tgt = nx && nx.nodeType === 1 && nx.matches('sup.fn-ref,sup.en-ref') ? nx : s.closest(BLOCK);
        if (tgt) { if (!tgt.id) tgt.id = name; alias.set(name, tgt); }
        s.remove(); if (e) e.remove(); return;
      }
      const bm = document.createElement('span'); bm.id = name; bm.dataset.bm = name;
      const blk = s.closest(BLOCK);
      if (e && e.closest(BLOCK) === blk && (s.compareDocumentPosition(e) & Node.DOCUMENT_POSITION_FOLLOWING)) {
        const r = document.createRange(); r.setStartAfter(s); r.setEndBefore(e); bm.className = 'bm'; bm.appendChild(r.extractContents()); s.replaceWith(bm); e.remove();
        if (!bm.textContent && !bm.querySelector('img')) { bm.className = 'bm bm-pt'; bm.contentEditable = 'false'; }
      } else { bm.className = 'bm bm-pt'; bm.contentEditable = 'false'; s.replaceWith(bm); if (e) e.remove(); }
      alias.set(name, bm);
    });
    mks('E').forEach(s => s.remove());
    const find = (name) => alias.get(name) || holder.querySelector('#' + CSS.escape(name)) || null;
    // internal links to renamed targets
    $$('a[href^="#"]', holder).forEach(a => { const t = alias.get(a.getAttribute('href').slice(1)); if (t && t.id) a.setAttribute('href', '#' + t.id); });
    // cross-references
    $$('span.xref[data-instr]', holder).forEach(x => {
      const instr = x.dataset.instr; delete x.dataset.instr;
      const m = instr.match(/^\s*(REF|PAGEREF|NOTEREF)\s+(\S+)(.*)$/i); if (!m) { x.replaceWith(document.createTextNode(x.textContent)); return; }
      const kind = m[1].toUpperCase(); let name = m[2]; const flags = m[3] || ''; let sub = '';
      let tgt = find(name); if (!tgt && /_[nt]$/.test(name)) { sub = name.slice(-1); tgt = find(name.slice(0, -2)); }
      if (!tgt) { x.replaceWith(document.createTextNode(x.textContent)); return; }
      if (!tgt.id) tgt.id = '_h' + Math.random().toString(36).slice(2, 8);
      x.dataset.ref = tgt.id; if (/\\h\b/i.test(flags)) x.dataset.h = '1';
      const isCap = tgt.matches && tgt.matches('p.caption') || /^(Figure|Table|Equation)\s+\d+/i.test(tgt.textContent.trim()) && tgt.tagName === 'P' && tgt.classList.contains('caption');
      x.dataset.rt = tgt.classList.contains('bm') ? 'bookmark' : tgt.classList.contains('fn-ref') ? 'footnote' : tgt.classList.contains('en-ref') ? 'endnote' : /^H\d$/.test(tgt.tagName) ? 'heading' : isCap ? ((tgt.textContent.trim().match(/^(Figure|Table|Equation)/i) || ['', 'Figure'])[1].replace(/^./, c => c.toUpperCase())) : 'bookmark';
      if (kind === 'PAGEREF') x.dataset.rk = 'page';
      else if (/\\p\b/i.test(flags)) x.dataset.rk = 'above';
      else if (kind === 'NOTEREF' || /^(footnote|endnote)$/.test(x.dataset.rt)) x.dataset.rk = 'number';
      else if (isCap) x.dataset.rk = sub === 'n' || (!sub && /^(Figure|Table|Equation)\s+\d+$/i.test(x.textContent.trim())) ? 'label' : sub === 't' ? 'captext' : 'caption';
      else x.dataset.rk = 'text';
    });
  };
})();

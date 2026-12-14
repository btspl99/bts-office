/* BTS Docs 1.4 — Review ▸ Compare: compare an original and a revised document (.docx, .odt, .bts/.html, .md, .txt)
 * and show the differences in a new document as tracked changes (word-level insertions and deletions; paragraphs
 * that moved show as a deletion plus an insertion). Accept / reject them with the normal track-changes tools. */
(function () {
  const D = window.Docs; const { $, $$ } = D; const esc = BTS.esc;
  const C = D.cmds = D.cmds || {};

  /* ---------- Myers diff on arrays (returns ops: ['=', a, b] | ['-', a] | ['+', b]) ---------- */
  function diff(A, B) {
    const N = A.length, M = B.length;
    // trim common prefix/suffix
    let s = 0; while (s < N && s < M && A[s] === B[s]) s++;
    let e = 0; while (e < N - s && e < M - s && A[N - 1 - e] === B[M - 1 - e]) e++;
    const a = A.slice(s, N - e), b = B.slice(s, M - e); const n = a.length, m = b.length;
    const ops = []; for (let i = 0; i < s; i++) ops.push(['=', i, i]);
    if (!n || !m) { for (let i = 0; i < n; i++) ops.push(['-', s + i]); for (let j = 0; j < m; j++) ops.push(['+', s + j]); }
    else if (n * m > 4e6) { for (let i = 0; i < n; i++) ops.push(['-', s + i]); for (let j = 0; j < m; j++) ops.push(['+', s + j]); }
    else {
      const max = n + m, off = max; const V = new Int32Array(2 * max + 2); const trace = [];
      let done = false;
      for (let d = 0; d <= max && !done; d++) {
        trace.push(V.slice());
        for (let k = -d; k <= d; k += 2) {
          let x = (k === -d || (k !== d && V[off + k - 1] < V[off + k + 1])) ? V[off + k + 1] : V[off + k - 1] + 1;
          let y = x - k; while (x < n && y < m && a[x] === b[y]) { x++; y++; }
          V[off + k] = x; if (x >= n && y >= m) { done = true; break; }
        }
      }
      // backtrack
      let x = n, y = m; const rev = [];
      for (let d = trace.length - 1; d >= 0; d--) {
        const Vd = trace[d]; const k = x - y;
        const prevK = (k === -d || (k !== d && Vd[off + k - 1] < Vd[off + k + 1])) ? k + 1 : k - 1;
        const px = Vd[off + prevK], py = px - prevK;
        while (x > px && y > py) { rev.push(['=', x - 1, y - 1]); x--; y--; }
        if (d > 0) { if (x === px) rev.push(['+', y - 1]); else rev.push(['-', x - 1]); }
        x = px; y = py;
      }
      rev.reverse().forEach(o => ops.push(o[0] === '=' ? ['=', s + o[1], s + o[2]] : [o[0], s + o[1]]));
    }
    for (let i = 0; i < e; i++) ops.push(['=', N - e + i, M - e + i]);
    return ops;
  }
  D.diffSeq = diff;

  /* ---------- units ---------- */
  const norm = (t) => t.replace(/[​ ]/g, ' ').replace(/\s+/g, ' ').trim();
  function unitsOf(container) {
    const out = [];
    const add = (el, kind) => out.push({ el, kind, key: kind + '|' + norm(el.textContent) + '|' + $$('img', el).map(i => (i.getAttribute('src') || '').length).join(',') });
    const walk = (c) => {
      for (const el of c.children) {
        const t = el.tagName;
        if (t === 'UL' || t === 'OL') { for (const li of el.children) if (li.tagName === 'LI') { add(li, 'li'); [...li.children].filter(x => x.tagName === 'UL' || x.tagName === 'OL').forEach(sub => walk({ children: [sub] })); } continue; }
        if (t === 'TABLE') { add(el, 'table'); continue; }
        if ((t === 'DIV' || t === 'BLOCKQUOTE') && D.hasBlockChild(el) && !el.matches('.toc,.biblio,.idx')) { walk(el); continue; }
        add(el, t === 'HR' ? 'hr' : 'p');
      }
    };
    walk(container); return out;
  }
  const words = (t) => t.match(/\s+|[\p{L}\p{N}\p{M}_'’-]+|[^\s\p{L}\p{N}\p{M}]/gu) || [];
  function similarity(a, b) {
    const A = words(norm(a)).filter(w => w.trim()), B = words(norm(b)).filter(w => w.trim()); if (!A.length && !B.length) return 1; if (!A.length || !B.length) return 0;
    const ops = diff(A, B); const same = ops.filter(o => o[0] === '=').length; return 2 * same / (A.length + B.length);
  }
  /* text nodes of a block, without nested lists */
  function textNodes(el) { const out = []; const w = document.createTreeWalker(el, NodeFilter.SHOW_TEXT, { acceptNode: n => { let p = n.parentElement; while (p && p !== el) { if (p.tagName === 'UL' || p.tagName === 'OL' || p.getAttribute('contenteditable') === 'false') return NodeFilter.FILTER_REJECT; p = p.parentElement; } return NodeFilter.FILTER_ACCEPT; } }); let n; while ((n = w.nextNode())) out.push(n); return out; }

  let ctx = null;
  const tc = (kind) => { ctx.n[kind]++; return D.makeTC(kind, D.uid('t'), ctx.author, ctx.time); };
  /** Mark every text node / atomic item of el as inserted or deleted. */
  function markAll(el, kind) {
    textNodes(el).forEach(t => { if (!t.data) return; const w = D.makeTC(kind, ctx.gid, ctx.author, ctx.time); t.before(w); w.appendChild(t); });
    $$('img,[contenteditable="false"]', el).forEach(x => { if (x.closest('ins,del') || (x.parentElement && x.parentElement.closest('[contenteditable="false"]'))) return; const w = D.makeTC(kind, ctx.gid, ctx.author, ctx.time); x.before(w); w.appendChild(x); });
  }
  /** Word-level diff inside one paragraph: rev element is edited in place, deletions come from the original text. */
  function diffBlock(orig, rev) {
    const tA = textNodes(orig).map(n => n.data).join(''), nodes = textNodes(rev); const tB = nodes.map(n => n.data).join('');
    const A = words(tA), B = words(tB); const ops0 = diff(A, B); const ops = [];
    // a single space between two changes joins them ("one rupee" → "two rupees" instead of two separate pairs)
    ops0.forEach((o, i) => { if (o[0] === '=' && !A[o[1]].trim() && i > 0 && i < ops0.length - 1 && ops0[i - 1][0] !== '=' && ops0[i + 1][0] !== '=') { ops.push(['-', o[1]], ['+', o[2]]); } else ops.push(o); });
    // order each run of changes as deletions first, then insertions
    for (let i = 0; i < ops.length;) { if (ops[i][0] === '=') { i++; continue; } let j = i; while (j < ops.length && ops[j][0] !== '=') j++; const run = ops.slice(i, j); const sorted = [...run.filter(o => o[0] === '-'), ...run.filter(o => o[0] === '+')]; ops.splice(i, j - i, ...sorted); i = j; }
    // offsets in B where to insert deleted text, and ranges of B to mark inserted
    const posB = []; let p = 0; B.forEach(w => { posB.push(p); p += w.length; }); posB.push(p);
    const ins = [], dels = []; let bi = 0; let pendDel = '', pendAt = -1;
    const flushDel = () => { if (pendDel) { dels.push({ at: pendAt, text: pendDel }); pendDel = ''; } };
    let insRun = null;
    const flushIns = () => { if (insRun) { ins.push(insRun); insRun = null; } };
    ops.forEach(o => {
      if (o[0] === '=') { flushDel(); flushIns(); bi = o[2] + 1; return; }
      if (o[0] === '-') { if (!pendDel) pendAt = posB[bi]; pendDel += A[o[1]]; return; }
      // insertion
      const j = o[1]; if (insRun && insRun.end === posB[j]) insRun.end = posB[j + 1]; else { flushIns(); insRun = { start: posB[j], end: posB[j + 1] }; } bi = j + 1;
    });
    flushDel(); flushIns();
    // merge whitespace-only changes into neighbours: drop pure-space deletions adjacent to nothing meaningful
    const changes = ins.length + dels.length; if (!changes) return false;
    // apply insertions (wrap) from the end, then deletions (insert) from the end
    const live = () => textNodes(rev).filter(n => !n.parentElement.closest('del.tc-del'));
    const wrapRange = (start, end) => {
      let pos = 0; const segs = [];
      live().forEach(n => { const a = pos, b = pos + n.length; pos = b; const s = Math.max(start, a), e = Math.min(end, b); if (e > s) segs.push({ n, s: s - a, e: e - a }); });
      const gid = D.uid('t'); ctx.n.ins++;
      segs.forEach(({ n, s, e }) => { let t = n; if (s > 0) t = t.splitText(s); if (e - s < t.length) t.splitText(e - s); const w = D.makeTC('ins', gid, ctx.author, ctx.time); t.before(w); w.appendChild(t); });
    };
    // positions must be computed on the original node list, so collect all edits first, then apply right-to-left
    const edits = [...ins.map(r => ({ type: 'ins', at: r.start, r })), ...dels.map(d => ({ type: 'del', at: d.at, d }))].sort((x, y) => y.at - x.at || (x.type === 'del' ? -1 : 1));
    edits.forEach(ed => {
      if (ed.type === 'ins') { if (ed.r.end > ed.r.start) wrapRange(ed.r.start, ed.r.end); return; }
      const d = D.makeTC('del', D.uid('t'), ctx.author, ctx.time); d.textContent = ed.d.text; ctx.n.del++;
      // locate offset in the (possibly split) current text of rev
      const cur = live(); let pos = 0, placed = false;
      for (const n of cur) { if (ed.at <= pos + n.length) { const off = ed.at - pos; if (off === 0) n.before(d); else if (off === n.length) n.after(d); else n.splitText(off).before(d); placed = true; break; } pos += n.length; }
      if (!placed) { const br = [...rev.childNodes].reverse().find(c => c.nodeName === 'BR'); if (br && !br.nextSibling) br.before(d); else rev.appendChild(d); }
    });
    return true;
  }
  /** Compare two containers' children recursively, editing `rev` (a clone of the revised body) in place. */
  function compareContainers(orig, rev) {
    const U = unitsOf(orig), V = unitsOf(rev);
    const ops = diff(U.map(u => u.key), V.map(v => v.key));
    // group into gaps of deletions/insertions between equal anchors
    let gap = { del: [], ins: [], prevV: null };
    const gaps = []; let lastV = null;
    ops.forEach(o => {
      if (o[0] === '=') { if (gap.del.length || gap.ins.length) gaps.push(gap); lastV = V[o[2]]; gap = { del: [], ins: [], prevV: lastV }; ctx.same++; return; }
      if (o[0] === '-') gap.del.push(U[o[1]]); else gap.ins.push(V[o[1]]);
    });
    if (gap.del.length || gap.ins.length) gaps.push(gap);
    gaps.forEach(g => {
      // pair similar paragraphs in order → word-level changes
      const pairs = []; const usedI = new Set(); let start = 0;
      g.del.forEach(u => {
        for (let k = start; k < g.ins.length; k++) {
          const v = g.ins[k]; if (usedI.has(k) || v.kind !== u.kind) continue;
          const sim = u.kind === 'table' ? (u.el.rows.length === v.el.rows.length && Math.max(...[...u.el.rows].map(r => r.cells.length)) === Math.max(...[...v.el.rows].map(r => r.cells.length)) ? 1 : 0) : similarity(u.el.textContent, v.el.textContent);
          if (sim >= 0.45) { pairs.push([u, v]); usedI.add(k); start = k + 1; u.paired = true; break; }
        }
      });
      pairs.forEach(([u, v]) => {
        ctx.paras++;
        if (u.kind === 'table') { [...u.el.rows].forEach((r, ri) => [...r.cells].forEach((c, ci) => { const vc = v.el.rows[ri] && v.el.rows[ri].cells[ci]; if (vc) compareContainers(c, vc); })); return; }
        diffBlock(u.el, v.el);
      });
      // inserted blocks
      g.ins.forEach((v, k) => { if (usedI.has(k)) return; ctx.gid = D.uid('t'); ctx.n.ins++; ctx.paras++; ctx.insKeys.push(norm(v.el.textContent)); markAll(v.el, 'ins'); });
      // deleted blocks: put a copy back where they were (after the previous revised unit in this gap's sequence)
      let after = g.prevV ? g.prevV.el : null;
      // keep order relative to paired/inserted revised units: anchor deletions before the first revised unit that came after them
      const firstIns = g.ins[0] ? g.ins[0].el : null;
      g.del.forEach(u => {
        if (u.paired) { const pv = pairs.find(p => p[0] === u)[1]; after = pv.el; return; }
        ctx.gid = D.uid('t'); ctx.n.del++; ctx.paras++; ctx.delKeys.push(norm(u.el.textContent));
        const copy = u.el.cloneNode(true); copy.removeAttribute('id'); $$('[id]', copy).forEach(x => x.removeAttribute('id'));
        if (u.kind === 'li') $$('ul,ol', copy).forEach(x => x.remove());
        markAll(copy, 'del');
        placeDeleted(copy, u, after, after ? null : firstIns, rev);
        after = copy;
      });
    });
  }
  function placeDeleted(copy, u, after, before, root) {
    const isLI = u.kind === 'li';
    const wrapList = () => { const l = document.createElement(u.el.parentElement.tagName); const lt = u.el.parentElement.getAttribute('style'); if (lt) l.setAttribute('style', lt); l.appendChild(copy); return l; };
    const topIn = (n) => { while (n && n.parentNode !== root) n = n.parentNode; return n; };
    if (after) {
      if (isLI && after.tagName === 'LI') { after.after(copy); return; }
      if (isLI) { topIn(after).after(wrapList()); return; }
      if (after.tagName === 'LI') { topIn(after).after(copy); return; }
      if (after.parentNode === root || after.parentNode) { after.after(copy); return; }
    }
    if (before) {
      if (isLI && before.tagName === 'LI') { before.before(copy); return; }
      const t = topIn(before) || before; t.before(isLI ? wrapList() : copy); return;
    }
    root.insertBefore(isLI ? wrapList() : copy, root.firstChild);
  }
  /** Accept tracked changes already present in a body. */
  function acceptAll(root) { $$('del.tc-del', root).forEach(d => d.remove()); $$('ins.tc-ins', root).forEach(i => { while (i.firstChild) i.before(i.firstChild); i.remove(); }); root.normalize(); }

  /* ---------- load a file into a detached snapshot ---------- */
  async function snapshotOf(file) {
    const ext = BTS.extOf(file.name);
    if (ext === 'bts' || ext === 'html' || ext === 'htm') D.loadNative(new TextDecoder('utf-8').decode(file.data));
    else await D.loadFile(file);
    await new Promise(r => setTimeout(r, 220)); // let field updates from the importer finish
    return { html: D.doc.innerHTML, hdr: D.hdr.innerHTML, ftr: D.ftr.innerHTML, page: JSON.parse(JSON.stringify(D.page)), design: JSON.parse(JSON.stringify(D.design)), comments: JSON.parse(JSON.stringify(D.comments)), props: Object.assign({}, BTS.props), name: file.name };
  }
  D.compareDocs = async (origFile, revFile, opts = {}) => {
    const keep = { native: D.serializeNative(), title: BTS.title, path: BTS.filePath, dirty: BTS.dirty, props: Object.assign({}, BTS.props) };
    let A, B;
    try {
      A = origFile.current ? { html: D.doc.innerHTML, hdr: D.hdr.innerHTML, ftr: D.ftr.innerHTML, page: JSON.parse(JSON.stringify(D.page)), design: JSON.parse(JSON.stringify(D.design)), comments: {}, props: Object.assign({}, BTS.props), name: BTS.title } : await snapshotOf(origFile);
      B = await snapshotOf(revFile);
    } catch (e) { D.loadNative(keep.native); BTS.setProps(keep.props); BTS.title = keep.title; BTS.filePath = keep.path; if (keep.dirty) BTS.markDirty(); else BTS.markClean(); throw e; }
    const o = document.createElement('div'); o.innerHTML = A.html; const r = document.createElement('div'); r.innerHTML = B.html;
    [o, r].forEach(x => { acceptAll(x); $$('.cmt', x).forEach(D.unwrap); D.stripOutline && D.stripOutline(x); });
    ctx = { author: opts.author || (B.props.author || '').trim() || 'Author', time: new Date().toISOString(), n: { ins: 0, del: 0 }, paras: 0, same: 0, insKeys: [], delKeys: [], gid: null };
    compareContainers(o, r);
    const moved = ctx.delKeys.filter(k => k && ctx.insKeys.includes(k)).length;
    // the result: revised layout and settings, original/revised markup in the body
    D.page = B.page; D.design = Object.assign(B.design, { track: false, protect: null, markup: 'all' }); D.comments = {};
    D.setContent(r.innerHTML, { hdr: B.hdr, ftr: B.ftr });
    BTS.resetProps(); BTS.setProps({ title: 'Compare result' });
    BTS.setTitle('Compare result'); BTS.filePath = null; BTS.markDirty();
    D.renderComments(); D.renderFootnotes(); D.syncTrackUI(); D.refreshTrackStatus && D.refreshTrackStatus(); D.canvas.scrollTop = 0;
    setTimeout(() => D.layout(), 30);
    return { insertions: ctx.n.ins, deletions: ctx.n.del, paragraphs: ctx.paras, moved, unchanged: ctx.same, original: A.name, revised: B.name, author: ctx.author };
  };

  D.compareDialog = async () => {
    const files = { orig: null, rev: null }; const hasCur = D.hasContent();
    const body = document.createElement('div'); body.className = 'cmp-dlg';
    body.innerHTML = `<div class="cmp-col"><div class="cmp-h">${icon('file-text', 16)} Original document</div>
        <label class="check"><input type="radio" name="cmp-o" value="cur" ${hasCur ? 'checked' : 'disabled'}> The document on screen${hasCur ? ` (“${esc(BTS.title)}”)` : ''}</label>
        <label class="check"><input type="radio" name="cmp-o" value="file" ${hasCur ? '' : 'checked'}> A file: <button class="btn" data-pick="orig">${icon('folder-open', 14)} Browse…</button></label><div class="cmp-f" id="cmp-fo">No file chosen</div></div>
      <div class="cmp-arrow">${icon('arrow-right', 20)}</div>
      <div class="cmp-col"><div class="cmp-h">${icon('file-pen-line', 16)} Revised document</div><button class="btn" data-pick="rev">${icon('folder-open', 14)} Browse…</button><div class="cmp-f" id="cmp-fr">No file chosen</div></div>
      <div class="field cmp-wide"><label>Label changes with</label><input id="cmp-a" placeholder="Author of the revised document" value=""></div>
      <div class="hint cmp-wide">Opens .docx, .odt, .bts / .html, .md and .txt. The result shows what changed as tracked changes — accept or reject them on the Review tab. Formatting-only changes are not marked.</div>`;
    body.addEventListener('click', async e => {
      const b = e.target.closest('[data-pick]'); if (!b) return; e.preventDefault();
      const f = await BTS.pickFile('.docx,.odt,.bts,.html,.htm,.md,.txt'); if (!f) return;
      files[b.dataset.pick] = f; $(b.dataset.pick === 'orig' ? '#cmp-fo' : '#cmp-fr', body).textContent = f.name;
      if (b.dataset.pick === 'orig') $('[name=cmp-o][value=file]', body).checked = true;
    });
    const v = await BTS.dialog({ title: 'Compare documents', body, width: 620, buttons: [{ label: 'Cancel', value: null }, { label: 'Compare', primary: true, validate: (rt) => { const cur = $('[name=cmp-o]:checked', rt).value === 'cur'; if (!cur && !files.orig) { BTS.toast('Choose the original document.', { error: true }); return false; } if (!files.rev) { BTS.toast('Choose the revised document.', { error: true }); return false; } return true; }, value: (rt) => ({ cur: $('[name=cmp-o]:checked', rt).value === 'cur', author: $('#cmp-a', rt).value.trim() }) }] });
    if (!v) return;
    if (BTS.dirty && !v.cur && !(await BTS.confirm('Replace the document on screen?', 'The comparison opens in this window. Your unsaved changes here will be lost — save first if you need them.', 'Compare'))) return;
    if (BTS.dirty && v.cur && !(await BTS.confirm('Replace the document on screen?', 'The comparison replaces the document on screen. Save it first if you want to keep this version.', 'Compare'))) return;
    let res; try { BTS.toast('Comparing…'); res = await D.compareDocs(v.cur ? { current: true } : files.orig, files.rev, { author: v.author }); }
    catch (err) { console.error(err); BTS.toast('Couldn’t compare: ' + (err.message || err), { error: true }); return; }
    D.showCompareSummary(res);
  };
  D.showCompareSummary = (res) => {
    const total = res.insertions + res.deletions;
    BTS.dialog({ title: 'Comparison complete', width: 440, body: `<p style="margin:0 0 10px;line-height:1.5"><b>${esc(res.original)}</b> compared with <b>${esc(res.revised)}</b>.</p>
      <table class="wc-table"><tr><td>Insertions</td><td><b>${res.insertions}</b></td></tr><tr><td>Deletions</td><td><b>${res.deletions}</b></td></tr><tr><td>Paragraphs with changes</td><td>${res.paragraphs}</td></tr><tr><td>Moved paragraphs <small>(shown as deleted + inserted)</small></td><td>${res.moved}</td></tr><tr><td>Unchanged paragraphs</td><td>${res.unchanged}</td></tr></table>
      <div class="hint" style="margin-top:10px">${total ? `Changes are labelled “${esc(res.author)}”. Use Review ▸ Next, Accept and Reject to go through them.` : 'The two documents have the same text.'}</div>`, buttons: [{ label: 'OK', primary: true, value: true }] }).then(() => { if (total) D.tcStep(1); });
  };
  C['compare'] = () => D.compareDialog();
})();

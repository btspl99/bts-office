/* BTS Sheets — Show Changes / cell edit history.
 * Every committed edit (and every undo / redo) that changes cell contents is logged in wb.changes:
 *   { t: time ms, who, sheet: name, r, c, b: before, a: after, op: label }   (big edits: { …, range, n } summary)
 * The log is saved in the workbook's BTS metadata (.xlsx) and in crash-recovery snapshots, newest last, capped.
 * Right-click a cell ▸ Show edit history; Review ▸ Show Changes opens a pane with filters.
 * Note: addresses are where the cell was at the time of the edit (inserting rows later doesn't move old entries). */
(function () {
  const H = window.Hist = {};
  let wb; const MAX = 5000, BIG = 500;
  const esc = SU.esc;
  const clip = (v) => typeof v === 'string' && v.length > 300 ? v.slice(0, 300) + '…' : v;
  const who = () => BTS.userName || 'You';
  H.init = (w) => {
    wb = w; wb.changes = wb.changes || [];
    const commit = wb.commit.bind(wb), undo = wb.undo.bind(wb), redo = wb.redo.bind(wb);
    wb.commit = function () { const top = this.txDepth === 1 ? this.tx : null; const r = commit(); if (top && top.ops.length) log(top, false, top.label); return r; };
    wb.undo = function () { const tx = this.undoStack[this.undoStack.length - 1]; const r = undo(); if (r && tx) log(tx, true, 'Undo ' + tx.label); return r; };
    wb.redo = function () { const tx = this.redoStack[this.redoStack.length - 1]; const r = redo(); if (r && tx) log(tx, false, 'Redo ' + tx.label); return r; };
  };
  H.paused = false;
  function log(tx, reverse, label) {
    if (H.paused || window.QA && QA.isPreviewing && QA.isPreviewing() && false) return;
    const cells = tx.ops.filter(o => o.t === 'cell' && wb.sheets.includes(o.s)); if (!cells.length) return;
    const t = Date.now(), u = who(); const seen = new Map();
    for (const o of cells) { const k = o.s.name + '!' + SU.key(o.r, o.c); const e = seen.get(k); if (e) { if (reverse) e.a = o.b; else e.a = o.a; } else seen.set(k, { s: o.s, r: o.r, c: o.c, b: reverse ? o.a : o.b, a: reverse ? o.b : o.a }); }
    const list = [...seen.values()].filter(x => !same(x.b, x.a)); if (!list.length) return;
    if (list.length > BIG) {
      const bySheet = new Map(); list.forEach(x => { const g = bySheet.get(x.s) || { r0: x.r, c0: x.c, r1: x.r, c1: x.c, n: 0 }; g.r0 = Math.min(g.r0, x.r); g.c0 = Math.min(g.c0, x.c); g.r1 = Math.max(g.r1, x.r); g.c1 = Math.max(g.c1, x.c); g.n++; bySheet.set(x.s, g); });
      for (const [s, g] of bySheet) wb.changes.push({ t, who: u, sheet: s.name, r: g.r0, c: g.c0, range: { r0: g.r0, c0: g.c0, r1: g.r1, c1: g.c1 }, n: g.n, op: label });
    } else for (const x of list) wb.changes.push({ t, who: u, sheet: x.s.name, r: x.r, c: x.c, b: clip(x.b), a: clip(x.a), op: label });
    if (wb.changes.length > MAX) wb.changes.splice(0, wb.changes.length - MAX);
    if (isOpen()) renderSoon();
  }
  const same = (a, b) => (a === null || a === undefined || a === '' ? null : a) === (b === null || b === undefined || b === '' ? null : b);
  H.renamed = (from, to) => wb.changes.forEach(e => { if (e.sheet === from) e.sheet = to; });
  H.forCell = (s, r, c) => wb.changes.filter(e => e.sheet === s.name && (e.range ? SU.inRange(e.range, r, c) : e.r === r && e.c === c));
  const show = (v) => v === null || v === undefined || v === '' ? '(blank)' : typeof v === 'boolean' ? (v ? 'TRUE' : 'FALSE') : String(v);
  const when = (t) => { const d = new Date(t), now = new Date(); const sameDay = d.toDateString() === now.toDateString(); return sameDay ? d.toLocaleTimeString('en-IN', { hour: 'numeric', minute: '2-digit', second: '2-digit' }) : d.toLocaleString('en-IN', { day: 'numeric', month: 'short', hour: 'numeric', minute: '2-digit' }); };
  const desc = (e) => e.range ? `${e.n} cells in ${SU.rangeStr(e.range)}` : `${SU.esc(show(e.b))} <span class="ch-arrow">→</span> <b>${SU.esc(show(e.a))}</b>`;

  /* ---------- cell history popover ---------- */
  H.cellPopover = (s = wb.active, r = s.active.r, c = s.active.c) => {
    const list = H.forCell(s, r, c).slice().reverse();
    const el = document.createElement('div'); el.className = 'hist-pop';
    el.innerHTML = `<div class="hp-head">${icon('history', 15)}<b>Edit history · ${SU.addr(r, c)}</b></div>` + (list.length ? `<div class="hp-list">${list.slice(0, 50).map(e => `<div class="hp-item"><div class="hp-val">${desc(e)}</div><small>${esc(e.who)} · ${esc(when(e.t))}${e.op && e.op !== 'Typing' ? ' · ' + esc(e.op) : ''}</small></div>`).join('')}</div>` : `<p class="hp-empty">No edits to this cell have been recorded yet. Changes made in BTS Sheets are kept with the workbook.</p>`) + `<div class="hp-foot"><button class="btn" data-a="pane">${icon('list', 14)} Show all changes</button></div>`;
    el.addEventListener('mousedown', (e) => { if (!e.target.closest('button')) e.preventDefault(); });
    el.addEventListener('click', (e) => { if (e.target.closest('[data-a="pane"]')) { BTS.closePopover(); H.open({ range: { r0: r, c0: c, r1: r, c1: c } }); } });
    const rc = Grid.cellRect(r, c); const hr = document.getElementById('grid-host').getBoundingClientRect();
    BTS.popover({ x: hr.left + rc.x + rc.w + 4, y: hr.top + rc.y }, el);
  };

  /* ---------- Changes pane ---------- */
  let filt = { scope: 'sheet', who: '', q: '', range: null };
  const isOpen = () => { const el = document.getElementById('ch-pane'); return !!el && !el.classList.contains('hidden'); };
  H.isOpen = isOpen;
  const renderSoon = SU.debounce(() => H.render(), 120);
  function paneEl() {
    let el = document.getElementById('ch-pane'); if (el) return el;
    el = document.createElement('aside'); el.className = 'pane side-pane hidden'; el.id = 'ch-pane';
    el.innerHTML = `<header><span>Changes</span><button class="rb" data-cmd="changes-close" title="Close the Changes pane" style="margin-left:auto">${icon('x', 16)}</button></header>
      <div class="pane-body ch-body"><div class="ch-filters">
        <select id="ch-scope" class="rsel" title="Which changes to list"><option value="sheet">This sheet</option><option value="book">Whole workbook</option><option value="sel">Selected range</option></select>
        <select id="ch-who" class="rsel" title="Changes by"><option value="">Everyone</option></select>
        <input id="ch-q" class="rinput" placeholder="Search values" title="Show only changes containing this text"></div>
        <div class="ch-list" role="list"></div></div>`;
    document.getElementById('workspace').appendChild(el);
    el.addEventListener('change', (e) => { if (e.target.id === 'ch-scope') { filt.scope = e.target.value; filt.range = filt.scope === 'sel' ? A.eff(wb.active.sel) : null; } if (e.target.id === 'ch-who') filt.who = e.target.value; H.render(); });
    el.addEventListener('input', (e) => { if (e.target.id === 'ch-q') { filt.q = e.target.value.toLowerCase(); renderSoon(); } });
    el.addEventListener('click', (e) => { const it = e.target.closest('.ch-item'); if (!it) return; const x = wb.changes[+it.dataset.i]; const i = wb.sheets.findIndex(s => s.name === x.sheet); if (i < 0) { BTS.toast('That sheet no longer exists.', { error: true }); return; } App.switchSheet(i); if (x.range) Grid.selectRange(x.range); else Grid.select(x.r, x.c); });
    return el;
  }
  H.open = (opts = {}) => {
    const el = paneEl(); const was = el.classList.contains('hidden');
    document.querySelectorAll('#workspace > .side-pane').forEach(p => { if (p !== el) p.classList.add('hidden'); }); if (window.Pivot) Pivot.paneClosed = true;
    if (opts.range) { filt.scope = 'sel'; filt.range = opts.range; } el.classList.remove('hidden'); if (was) App.layoutPanes(); H.render(); document.getElementById('btn-changes')?.classList.add('on');
  };
  H.close = () => { const el = document.getElementById('ch-pane'); if (!el || el.classList.contains('hidden')) return; el.classList.add('hidden'); App.layoutPanes(); document.getElementById('btn-changes')?.classList.remove('on'); };
  H.toggle = () => isOpen() ? H.close() : H.open();
  H.filtered = () => {
    const s = wb.active; const q = filt.q;
    return wb.changes.map((e, i) => ({ e, i })).filter(({ e }) => (filt.scope === 'book' || e.sheet === s.name) && (filt.scope !== 'sel' || !filt.range || SU.intersects(filt.range, e.range || { r0: e.r, c0: e.c, r1: e.r, c1: e.c })) && (!filt.who || e.who === filt.who) && (!q || (show(e.a) + ' ' + show(e.b) + ' ' + (e.op || '')).toLowerCase().includes(q))).reverse();
  };
  H.render = () => {
    const el = document.getElementById('ch-pane'); if (!el || el.classList.contains('hidden')) return;
    el.querySelector('#ch-scope').value = filt.scope; const people = [...new Set(wb.changes.map(e => e.who))];
    const ws = el.querySelector('#ch-who'); ws.innerHTML = '<option value="">Everyone</option>' + people.map(p => `<option ${p === filt.who ? 'selected' : ''}>${esc(p)}</option>`).join('');
    const list = H.filtered().slice(0, 400); let day = '';
    el.querySelector('.ch-list').innerHTML = list.length ? list.map(({ e, i }) => { const d = new Date(e.t).toDateString(); const hd = d !== day ? `<div class="ch-day">${d === new Date().toDateString() ? 'Today' : esc(new Date(e.t).toLocaleDateString('en-IN', { weekday: 'short', day: 'numeric', month: 'short', year: 'numeric' }))}</div>` : ''; day = d; return hd + `<div class="ch-item" role="listitem" data-i="${i}" title="Go to the cell"><div class="ch-top"><span class="ch-addr">${filt.scope === 'book' ? esc(e.sheet) + '!' : ''}${e.range ? SU.rangeStr(e.range) : SU.addr(e.r, e.c)}</span><small>${esc(e.who)} · ${esc(when(e.t))}</small></div><div class="ch-val">${desc(e)}</div>${e.op && e.op !== 'Typing' ? `<div class="ch-op">${esc(e.op)}</div>` : ''}</div>`; }).join('')
      : `<div class="empty-note">${icon('history', 28)}<p>No changes to show.</p><p>Edits you make are listed here, newest first, and are saved with the workbook.</p></div>`;
  };
})();

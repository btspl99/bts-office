/* BTS Sheets — View ▸ New Window: a second window on the same workbook, kept in sync (like Excel's Book:1 / Book:2).
 * Windows talk over a BroadcastChannel. The new window asks for a snapshot of the workbook (the crash-recovery
 * serialiser), then each window sends the cell, format and sheet-setting changes of every edit / undo / redo to the
 * other windows. Changes that can't be described cell by cell (inserting rows, adding sheets…) send a full snapshot;
 * the receiving window keeps its own sheet, selection and scroll position, and its undo history starts again. */
(function () {
  const Sync = window.Sync = {};
  let wb, ch = null, id = null, applying = false;
  const me = Math.random().toString(36).slice(2, 10);
  const JOIN = 'bts-sheets-sync-join';
  const replacer = function (k, v) { if (k && k[0] === '_') return undefined; if (typeof v === 'function') return undefined; const raw = this[k]; if (raw instanceof Map) return { $m: [...raw] }; if (raw instanceof Set) return { $s: [...raw] }; return v; };
  const reviver = (k, v) => { if (v && typeof v === 'object' && !Array.isArray(v)) { if (v.$m) return new Map(v.$m); if (v.$s) return new Set(v.$s); } return v; };
  const pack = (x) => JSON.stringify(x, replacer), unpack = (t) => JSON.parse(t, reviver);
  Sync.isLinked = () => !!ch;
  Sync.windowNo = 1;
  Sync.init = (w) => {
    wb = w;
    const commit = wb.commit.bind(wb), undo = wb.undo.bind(wb), redo = wb.redo.bind(wb);
    wb.commit = function () { const top = this.txDepth === 1 ? this.tx : null; const r = commit(); if (top && top.ops.length) send(top, false); return r; };
    wb.undo = function () { const tx = this.undoStack[this.undoStack.length - 1]; const r = undo(); if (r && tx) send(tx, true); return r; };
    wb.redo = function () { const tx = this.redoStack[this.redoStack.length - 1]; const r = redo(); if (r && tx) send(tx, false); return r; };
    // a window opened by "New Window" a moment ago joins its workbook
    let j = null; try { j = JSON.parse(localStorage.getItem(JOIN) || 'null'); } catch { }
    if (j && Date.now() - j.t < 20000 && j.from !== me) { try { localStorage.removeItem(JOIN); } catch { } setTimeout(() => join(j.id, true), 300); }
  };
  function join(cid, ask) {
    if (ch) ch.close(); id = cid; ch = new BroadcastChannel('bts-sheets-sync-' + cid); ch.onmessage = (e) => onMsg(e.data);
    if (ask) ch.postMessage({ type: 'hello', from: me });
  }
  /** View ▸ New Window */
  Sync.newWindow = () => {
    if (!ch) join(Math.random().toString(36).slice(2, 12), false);
    try { localStorage.setItem(JOIN, JSON.stringify({ id, t: Date.now(), from: me })); } catch { }
    BTS.newWindow('sheets'); setTitles();
  };
  function setTitles() { if (!ch) return; document.title = BTS.title + ':' + Sync.windowNo + ' — BTS Sheets'; }
  function send(tx, reverse) {
    if (!ch || applying) return;
    if (tx.ops.some(o => o.t === 'fn') || tx.ops.length > 20000) { snapshot(); return; }
    const ops = [];
    const list = reverse ? tx.ops.slice().reverse() : tx.ops;
    for (const o of list) {
      const v = reverse ? o.b : o.a;
      if (o.t === 'cell') { if (!wb.sheets.includes(o.s)) { snapshot(); return; } ops.push({ t: 'cell', sheet: o.s.name, r: o.r, c: o.c, v: v === undefined ? null : v }); }
      else if (o.t === 'style') ops.push({ t: 'style', sheet: o.s.name, k: o.k, v: v || null });
      else if (o.t === 'prop') { if (o.o === wb) ops.push({ t: 'bprop', p: o.p, v }); else if (o.o instanceof SheetModel.Sheet) ops.push({ t: 'prop', sheet: o.o.name, p: o.p, v }); else { snapshot(); return; } }
    }
    try { ch.postMessage({ type: 'ops', from: me, ops: pack(ops) }); } catch (e) { console.warn('sync', e); snapshot(); }
  }
  const snapshot = SU.debounce(() => { if (!ch) return; try { ch.postMessage({ type: 'snap', from: me, json: SAuto.serialize(wb), title: BTS.title, path: BTS.filePath || null, dirty: BTS.dirty }); } catch (e) { console.warn('sync snapshot', e); } }, 50);
  Sync.snapshot = snapshot;
  function onMsg(m) {
    if (!m || m.from === me) return;
    if (m.type === 'hello') { Sync.windowNo = Sync.windowNo || 1; snapshot(); setTitles(); return; }
    if (m.type === 'probe') { const s = wb.sheetByName(m.sheet) || wb.sheets[0]; const p = SU.parseAddr(m.addr); ch.postMessage({ type: 'probe-reply', from: me, value: s ? s.value(p.r, p.c) : null, sheets: wb.sheets.map(x => x.name), title: document.title }); return; }
    if (m.type === 'snap') { applySnap(m); return; }
    if (m.type === 'ops') { applyOps(unpack(m.ops)); }
  }
  function view() { const s = wb.active; return { sheet: s && s.name, per: new Map(wb.sheets.map(x => [x.name, { sel: x.sel, active: x.active, scroll: x.scroll }])) }; }
  function applySnap(m) {
    if (Ed.isEditing()) Ed.cancel();
    const v = view(); const first = !wb._synced; applying = true;
    try { SAuto.restore(wb, m.json); } finally { applying = false; }
    for (const s of wb.sheets) { const p = v.per.get(s.name); if (p && !first) Object.assign(s, { sel: p.sel, active: p.active, scroll: p.scroll }); }
    if (!first) { const i = wb.sheets.findIndex(s => s.name === v.sheet); if (i >= 0) wb.activeIndex = i; }
    if (first) { wb._synced = true; Sync.windowNo = 2; BTS.setTitle(m.title || 'Book'); BTS.filePath = m.path || null; if (m.dirty) BTS.markDirty(); else BTS.markClean(); }
    App.afterLoad(); Grid.render(); setTitles();
  }
  function applyOps(ops) {
    applying = true; const touched = new Set();
    try {
      const cells = [];
      const flush = () => { if (cells.length) { wb._applyCells(cells, 'a'); cells.length = 0; } };
      for (const o of ops) {
        if (o.t === 'bprop') { flush(); wb[o.p] = o.v; continue; }
        const s = wb.sheetByName(o.sheet); if (!s) continue; touched.add(s);
        if (o.t === 'cell') { cells.push({ s, r: o.r, c: o.c, a: o.v }); s.ensureSize(o.r, o.c); }
        else if (o.t === 'style') { flush(); if (o.v) s.styles.set(o.k, o.v); else s.styles.delete(o.k); }
        else if (o.t === 'prop') { flush(); s[o.p] = o.v; s.invalidateGeom(); }
      }
      flush();
    } finally { applying = false; }
    BTS.markDirty(); wb.emit('remote'); Grid.updateSpacer(); Grid.render(); Charts.renderSheet();
  }
  /* test helper: ask the other window for a value */
  Sync.probe = (sheet, addr) => new Promise((res) => { if (!ch) return res(null); const t = setTimeout(() => res(null), 3000); const h = (e) => { if (e.data && e.data.type === 'probe-reply') { clearTimeout(t); ch.removeEventListener('message', h); res(e.data); } }; ch.addEventListener('message', h); ch.postMessage({ type: 'probe', from: me, sheet, addr }); });
  window.addEventListener('beforeunload', () => { if (ch) ch.close(); });
})();

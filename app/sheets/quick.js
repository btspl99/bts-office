/* BTS Sheets — Quick Analysis: a small button at the bottom-right of a selected range (Ctrl+Q) with Formatting, Charts,
 * Totals, Tables and Sparklines. Hovering a choice previews it on the sheet (inside an open transaction that is rolled
 * back when the pointer leaves); clicking keeps it as one undoable step. */
(function () {
  const QA = window.QA = {};
  let wb, btn = null, previewing = false, saved = null, lastKey = '', lastOK = false;
  const S = () => wb.active;
  const esc = SU.esc;
  QA.init = (w) => { wb = w; };

  /* ---------- the range ---------- */
  function range() {
    const s = S(); if (A.sels().length !== 1) return null; const g0 = s.sel;
    if (Grid.isWholeCols(g0) || Grid.isWholeRows(g0)) { const u = s.usedRange(); if (u.r1 < 0) return null; return A.effData(g0); }
    if (g0.r0 === g0.r1 && g0.c0 === g0.c1) return null; if (s.mergeAt(g0.r0, g0.c0) && s.expandMerges({ r0: g0.r0, c0: g0.c0, r1: g0.r0, c1: g0.c0 }).r1 === g0.r1) return null;
    return { ...g0 };
  }
  function hasData(s, g) {
    const k = [s.id, g.r0, g.c0, g.r1, g.c1, wb.version].join(); if (k === lastKey) return lastOK; lastKey = k; let n = 0;
    for (let r = g.r0; r <= g.r1; r++) for (let c = g.c0; c <= g.c1; c++) { if (!s.isEmpty(r, c)) { lastOK = true; return true; } if (++n > 4000) { lastOK = false; return false; } }
    lastOK = false; return false;
  }
  /** position the button (called after every render) */
  QA.position = () => {
    if (!btn) { btn = document.createElement('button'); btn.id = 'qa-btn'; btn.title = 'Quick Analysis (Ctrl+Q) — formatting, charts, totals, tables and sparklines'; btn.innerHTML = icon('sparkles', 15); btn.addEventListener('mousedown', (e) => { e.preventDefault(); e.stopPropagation(); QA.open(); }); document.getElementById('grid-host').appendChild(btn); }
    const s = S(); const g = range();
    if (!g || Ed.isEditing() || Charts.selected || Grid.dragging || previewing && false || !hasData(s, g)) { btn.style.display = 'none'; return; }
    const rr = Grid.rangeRect({ r0: g.r0, c0: g.c0, r1: Math.min(g.r1, s.rowCount - 1), c1: Math.min(g.c1, s.colCount - 1) });
    const x = rr.x + rr.w + 3, y = rr.y + rr.h + 3; const host = Grid.scroller;
    if (x < Grid.hw() || y < Grid.hh() || x > host.clientWidth - 20 || y > host.clientHeight - 20) { btn.style.display = 'none'; return; }
    btn.style.display = ''; btn.style.left = x + 'px'; btn.style.top = y + 'px';
  };

  /* ---------- preview transaction ---------- */
  function refresh() { Grid.updateSpacer(); Grid.render(); Charts.renderSheet(); App.refreshContext && App.refreshContext(); }
  function startPreview(fn) {
    endPreview(); const s = S(); saved = { s, sel: { ...s.sel }, active: { ...s.active }, extra: s.extraSel, tab: BTS.activeTab };
    wb.begin('Quick Analysis'); previewing = true;
    try { fn(); } catch (e) { console.warn('quick analysis', e); }
    restoreSel(); if (Charts.selected) { Charts.selected = null; Grid.hideSelection = false; document.getElementById('tab-chart').classList.add('hidden'); [...Grid.objLayer.children].forEach(el => el.classList.remove('sel')); }
    if (saved.tab && BTS.activeTab !== saved.tab) BTS.showTab(saved.tab);
    refresh();
  }
  function restoreSel() { if (!saved) return; const s = saved.s; s.sel = saved.sel; s.active = saved.active; s.extraSel = saved.extra; }
  function endPreview() { if (!previewing) return; previewing = false; wb.abort(); restoreSel(); if (Charts.selected) Charts.select(null); if (saved && saved.tab && BTS.activeTab !== saved.tab && !document.querySelector(`#ribbon-tabs [data-tab="${saved.tab}"]`).classList.contains('hidden')) BTS.showTab(saved.tab); refresh(); }
  function commitPreview(label) { if (!previewing) return false; previewing = false; wb.tx.label = label; wb.commit(); restoreSel(); refresh(); Grid.notify(); return true; }
  QA.isPreviewing = () => previewing;

  /* ---------- actions ---------- */
  function info() {
    const s = S(); const g = range(); if (!g) return null; const header = A.hasHeader(s, g) || (g.r1 > g.r0 && [...Array(g.c1 - g.c0 + 1).keys()].some(i => typeof s.value(g.r0, g.c0 + i) === 'string') && [...Array(g.c1 - g.c0 + 1).keys()].every(i => typeof s.value(g.r0, g.c0 + i) !== 'number'));
    const b0 = g.r0 + (header ? 1 : 0); const numCols = [];
    for (let c = g.c0; c <= g.c1; c++) { let n = 0, t = 0; for (let r = b0; r <= g.r1; r++) { const v = s.value(r, c); if (typeof v === 'number') n++; else if (v !== null && v !== '') t++; } if (n && n >= t) numCols.push(c); }
    return { s, g, header, b0, numCols, labelCol: numCols.includes(g.c0) ? null : g.c0 };
  }
  const withSel = (g, fn) => { const s = S(); const o = { sel: s.sel, active: s.active }; s.sel = { ...g }; s.active = { r: g.r0, c: g.c0 }; try { fn(); } finally { s.sel = o.sel; s.active = o.active; } };
  function numBlock(I) { if (!I.numCols.length) return null; return { r0: I.b0, r1: I.g.r1, c0: Math.min(...I.numCols), c1: Math.max(...I.numCols) }; }
  const FORMATTING = [
    ['bar', 'Data Bars', 'chart-bar-big', (I) => withSel(numBlock(I) || I.g, () => A.addCF({ type: 'bar', color: STheme.cur().accents[0] || '#5B9BD5' }))],
    ['scale', 'Colour Scale', 'palette', (I) => withSel(numBlock(I) || I.g, () => A.addCF({ type: 'scale', colors: ['#F8696B', '#FFEB84', '#63BE7B'] }))],
    ['icons', 'Icon Set', 'arrow-up-down', (I) => withSel(numBlock(I) || I.g, () => A.addCF({ type: 'icons', set: '3arrows' }))],
    ['gt', 'Greater Than', 'chevron-right', (I) => { const g = numBlock(I) || I.g; let sum = 0, n = 0; for (let r = g.r0; r <= g.r1; r++) for (let c = g.c0; c <= g.c1; c++) { const v = I.s.value(r, c); if (typeof v === 'number') { sum += v; n++; } } withSel(g, () => A.addCF({ type: 'gt', v1: String(n ? +(sum / n).toPrecision(6) : 0), fmt: { fill: '#FFC7CE', color: '#9C0006' } })); }],
    ['top', 'Top 10%', 'arrow-up-narrow-wide', (I) => withSel(numBlock(I) || I.g, () => A.addCF({ type: 'top', n: 10, pct: true, fmt: { fill: '#C6EFCE', color: '#006100' } }))],
    ['clear', 'Clear Format', 'eraser', (I) => withSel(I.g, () => A.clearCF('sel'))],
  ];
  function chartList(I) {
    const nser = I.numCols.length, rows = I.g.r1 - I.b0 + 1; const out = [['column', 'Clustered Column', 'chart-column'], ['bar', 'Clustered Bar', 'chart-bar']];
    if (rows >= 3) out.push(['line', 'Line', 'chart-line']);
    if (nser === 1 && rows <= 12) out.push(['pie', 'Pie', 'chart-pie']);
    if (nser >= 2) out.push(['stackedColumn', 'Stacked Column', 'chart-column-stacked']);
    if (nser >= 2 && I.labelCol === null) out.push(['scatter', 'Scatter', 'chart-scatter']);
    if (nser === 1 && I.labelCol !== null && rows >= 3) out.push(['treemap', 'Treemap', 'layout-grid'], ['funnel', 'Funnel', 'filter']);
    if (nser >= 1 && rows >= 5) out.push(['boxWhisker', 'Box & Whisker', 'chart-candlestick']);
    return out.slice(0, 7);
  }
  QA.recommended = () => { const I = info(); return I ? chartList(I).map(x => x[0]) : []; };
  function totals(I, kind, where) {
    const s = I.s, g = I.g; const blk = numBlock(I); if (!blk) return;
    const R = (x) => SU.rangeStr(x), AB = (x) => SU.absRangeStr(x); const cells = []; const bold = [];
    const lab = { sum: 'Total', avg: 'Average', count: 'Count', pct: '% Total', run: 'Running Total' }[kind];
    const fn = { sum: 'SUM', avg: 'AVERAGE', count: 'COUNT', pct: 'SUM', run: 'SUM' }[kind];
    if (where === 'bottom') {
      const r = g.r1 + 1; if (I.labelCol !== null) cells.push({ r, c: I.labelCol, v: lab });
      for (const c of I.numCols) {
        const col = { r0: I.b0, r1: g.r1, c0: c, c1: c }; let f;
        if (kind === 'pct') f = `=SUM(${R(col)})/SUM(${AB(blk)})`; else if (kind === 'run') f = `=SUM(${SU.addr(I.b0, blk.c0, true, true)}:${SU.addr(g.r1, c)})`; else f = `=${fn}(${R(col)})`;
        cells.push({ r, c, v: f }); bold.push({ r, c });
      }
      if (I.labelCol !== null) bold.push({ r, c: I.labelCol });
    } else {
      const c = g.c1 + 1; if (I.header) { cells.push({ r: g.r0, c, v: lab }); bold.push({ r: g.r0, c }); }
      for (let r = I.b0; r <= g.r1; r++) {
        const row = { r0: r, r1: r, c0: blk.c0, c1: blk.c1 }; let f;
        if (kind === 'pct') f = `=SUM(${R(row)})/SUM(${AB(blk)})`; else if (kind === 'run') f = `=SUM(${SU.addr(I.b0, blk.c0, true, true)}:${SU.addr(r, blk.c1, false, true)})`; else f = `=${fn}(${R(row)})`;
        cells.push({ r, c, v: f }); bold.push({ r, c });
      }
    }
    wb.run('Totals', () => {
      wb.setContents(s, cells);
      for (const p of bold) { const nf = kind === 'pct' ? '0.0%' : kind === 'count' ? undefined : s.style(where === 'bottom' ? I.b0 : p.r, where === 'bottom' ? p.c : blk.c0).nf; wb.setStyle(s, p.r, p.c, SU.mergeStyle(s.style(p.r, p.c), { b: true, nf, fill: '#E8F3EF', bT: where === 'bottom' ? { style: 'thin', color: '#7F8C9A' } : undefined })); }
    });
  }
  function blocked(I, where) { const s = I.s, g = I.g; if (where === 'bottom') { for (let c = g.c0; c <= g.c1; c++) if (!s.isEmpty(g.r1 + 1, c)) return true; return false; } for (let r = g.r0; r <= g.r1; r++) if (!s.isEmpty(r, g.c1 + 1)) return true; return false; }
  function sparkItems(I, type) {
    const g = I.g; const c = g.c1 + 1; const blk = numBlock(I); if (!blk) return;
    const items = []; for (let r = I.b0; r <= g.r1; r++) items.push({ r, c, sheet: null, src: { r0: r, r1: r, c0: blk.c0, c1: blk.c1 } });
    Spark.add(I.s, type, items);
  }

  /* ---------- popover ---------- */
  const TABS = [['format', 'Formatting'], ['charts', 'Charts'], ['totals', 'Totals'], ['tables', 'Tables'], ['spark', 'Sparklines']];
  let curTab = 'format';
  function tiles(I) {
    if (curTab === 'format') return FORMATTING.map(([k, l, ic, fn]) => ({ k, l, ic, run: () => fn(I), label: l }));
    if (curTab === 'charts') return chartList(I).map(([k, l, ic]) => ({ k, l, ic, run: () => withSel(I.g, () => Charts.create(k)), label: 'Insert chart' })).concat([{ k: 'more', l: 'More Charts', ic: 'ellipsis', click: () => App.cmd('chart-column-menu', document.querySelector('[data-cmd="chart-column-menu"]')) }]);
    if (curTab === 'totals') { const out = []; for (const [where, wl] of [['bottom', 'row'], ['right', 'column']]) { const bl = blocked(I, where); for (const [k, l, ic] of [['sum', 'Sum', 'sigma'], ['avg', 'Average', 'divide'], ['count', 'Count', 'hash'], ['pct', '% Total', 'percent'], ['run', 'Running Total', 'trending-up']]) out.push({ k: where + k, l, sub: where === 'bottom' ? 'Row below' : 'Column right', ic, cls: where, disabled: bl || !I.numCols.length, why: bl ? `The ${wl} next to your data isn’t empty` : 'There are no numbers to total', run: () => totals(I, k, where), label: 'Totals' }); } return out; }
    if (curTab === 'tables') return [{ k: 'table', l: 'Table', ic: 'table', run: () => A.formatAsTable('Medium 2', { range: I.g, head: I.header, noFit: true }), label: 'Format as table', disabled: I.s.tables.some(t => SU.intersects(t.range, I.g)), why: 'This range is already a table' }, { k: 'pivot', l: 'PivotTable', ic: 'table-properties', click: () => { withSel(I.g, () => {}); I.s.sel = { ...I.g }; Pivot.createDialog(); } }];
    return [['line', 'Line', 'chart-spline'], ['column', 'Column', 'chart-column'], ['winloss', 'Win/Loss', 'chart-column-stacked']].map(([k, l, ic]) => ({ k, l, ic, run: () => sparkItems(I, k), label: 'Insert sparklines', disabled: !I.numCols.length || blocked(I, 'right'), why: !I.numCols.length ? 'There are no numbers in the selection' : 'The column to the right of your data isn’t empty' }));
  }
  const HINT = { format: 'Conditional formatting uses rules to highlight interesting data.', charts: 'Recommended charts help you visualise data.', totals: 'Formulas automatically calculate totals for you.', tables: 'Tables help you sort, filter and summarise data.', spark: 'Sparklines are mini charts placed in single cells.' };
  QA.open = (anchor) => {
    const I = info(); if (!I) { BTS.toast('Select a range with data first.', { error: true }); return; }
    if (!hasData(I.s, I.g)) { BTS.toast('Select a range with data first.', { error: true }); return; }
    const el = document.createElement('div'); el.className = 'qa-pop';
    const render = () => {
      const list = tiles(I);
      el.innerHTML = `<div class="qa-tabs" role="tablist">${TABS.map(([k, l]) => `<button role="tab" data-tab="${k}" class="${k === curTab ? 'on' : ''}" aria-selected="${k === curTab}">${l}</button>`).join('')}</div>
        <div class="qa-tiles">${list.map((t, i) => `<button class="qa-tile ${t.cls || ''}" data-i="${i}" ${t.disabled ? `disabled title="${esc(t.why)}"` : `title="${esc(t.l)}${t.sub ? ' — ' + t.sub : ''}"`}><span class="qa-ic">${icon(t.ic, 22)}</span><span>${esc(t.l)}</span></button>`).join('')}</div>
        <div class="qa-hint">${HINT[curTab]}${curTab === 'totals' ? ' Blue tiles add a row below; green tiles add a column on the right.' : ''}</div>`;
      el._list = list;
    };
    render();
    el.addEventListener('mousedown', (e) => e.preventDefault());
    el.addEventListener('click', (e) => {
      const tb = e.target.closest('[data-tab]'); if (tb) { endPreview(); curTab = tb.dataset.tab; render(); return; }
      const t = e.target.closest('.qa-tile'); if (!t || t.disabled) return; const it = el._list[+t.dataset.i];
      if (it.click) { endPreview(); BTS.closePopover(); it.click(); return; }
      if (!previewing) startPreview(it.run);
      commitPreview(it.label || it.l); BTS.closePopover(); Grid.focus();
    });
    el.addEventListener('mouseover', (e) => { const t = e.target.closest('.qa-tile'); if (!t || t.disabled || t === el._hover) return; el._hover = t; const it = el._list[+t.dataset.i]; if (it.run) startPreview(it.run); else endPreview(); });
    el.addEventListener('mouseleave', () => { el._hover = null; endPreview(); });
    el.addEventListener('keydown', (e) => { if (e.key === 'ArrowRight' || e.key === 'ArrowLeft') { const i = TABS.findIndex(x => x[0] === curTab); curTab = TABS[(i + (e.key === 'ArrowRight' ? 1 : TABS.length - 1)) % TABS.length][0]; endPreview(); render(); el.querySelector('.qa-tile:not([disabled])')?.focus(); } });
    const rr = btn && btn.style.display !== 'none' ? btn.getBoundingClientRect() : null;
    const pos = anchor || (rr ? { x: rr.left, y: rr.bottom + 4 } : (() => { const rc = Grid.rangeRect(I.g), hr = document.getElementById('grid-host').getBoundingClientRect(); return { x: hr.left + rc.x + rc.w, y: hr.top + rc.y + rc.h }; })());
    BTS.popover(pos, el).then(() => endPreview());
    setTimeout(() => el.querySelector('.qa-tile:not([disabled])')?.focus(), 30);
  };
  /* programmatic use (tests, recommended charts) */
  QA.apply = (tab, k) => { curTab = tab; const I = info(); if (!I) return false; const t = tiles(I).find(x => x.k === k); if (!t || t.disabled) return false; if (t.click) { t.click(); return true; } startPreview(t.run); return commitPreview(t.label || t.l); };
  QA.preview = (tab, k) => { curTab = tab; const I = info(); if (!I) return false; const t = tiles(I).find(x => x.k === k); if (!t || !t.run) return false; startPreview(t.run); return true; };
  QA.cancel = endPreview;
})();

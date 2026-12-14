/* BTS Sheets — Slicers (Insert ▸ Slicer): floating panels of buttons that filter a table or a PivotTable.
 *   s.slicers = [{ id, x, y, w, h, z, src:{table:name} | {pivot:id}, field, sel:[labels]|null, multi, cols, style, caption }]
 * Table slicers hide rows (together with the sheet's AutoFilter, see A.applyFilter); PivotTable slicers set the
 * PivotTable's item filter (def.sel). Slicers are saved in the workbook's BTS metadata; in .xlsx the filtered rows
 * stay hidden and PivotTable output keeps the filtered values, but Excel doesn't show the slicer panels themselves
 * (BTS-only, ExcelJS can't write slicer parts). */
(function () {
  const Sl = window.Slicers = { selected: null };
  let wb, layer;
  const esc = SU.esc;
  const S = () => wb.active;
  Sl.STYLES = ['accent1', 'accent2', 'accent3', 'accent4', 'accent5', 'accent6', 'dark', 'light'];
  Sl.init = (w) => { wb = w; wb.on(SU.debounce(() => Sl.render(), 30)); const rs = Charts.renderSheet; Charts.renderSheet = () => { rs(); Sl.render(); }; };

  /* ---------- items ---------- */
  function tableOf(src) { for (const s of wb.sheets) { const t = s.tables.find(x => x.name === src.table); if (t) return { s, t }; } return null; }
  function tableCol(s, t, field) { for (let c = t.range.c0; c <= t.range.c1; c++) if (String(s.displayText(t.range.r0, c)).toLowerCase() === String(field).toLowerCase()) return c; return -1; }
  /** {items:[{label, has}], ok} for a slicer */
  Sl.items = (sl) => {
    const BL = '(blank)'; const set = new Map();
    if (sl.src.table) {
      const f = tableOf(sl.src); if (!f) return { ok: false, items: [] }; const { s, t } = f; const c = tableCol(s, t, sl.field); if (c < 0) return { ok: false, items: [] };
      const r1 = t.total ? t.range.r1 - 1 : t.range.r1; const others = new Set(); otherHidden(s, sl, others);
      for (let r = t.range.r0 + 1; r <= r1; r++) { const v = s.value(r, c); const lab = v === null || v === '' ? BL : s.displayText(r, c); const e = set.get(lab) || { label: lab, v, has: false }; if (!others.has(r) && !s.hiddenR.has(r)) e.has = true; set.set(lab, e); }
    } else {
      const p = Pivot.find(sl.src.pivot); if (!p) return { ok: false, items: [] }; const src = Pivot.source(p.def); if (!src) return { ok: false, items: [] }; const i = src.fields.indexOf(sl.field); if (i < 0) return { ok: false, items: [] };
      const sel = p.def.sel || {}; const oi = Object.keys(sel).filter(n => n !== sl.field && sel[n]).map(n => [src.fields.indexOf(n), sel[n]]).filter(x => x[0] >= 0);
      for (const rec of src.recs) { const lab = rec[i].t === '' ? BL : rec[i].t; const e = set.get(lab) || { label: lab, v: rec[i].v, has: false }; if (oi.every(([j, list]) => list.includes(rec[j].t === '' ? BL : rec[j].t))) e.has = true; set.set(lab, e); }
    }
    const items = [...set.values()].sort((a, b) => a.label === BL ? 1 : b.label === BL ? -1 : SU.cmp(a.v, b.v) || a.label.localeCompare(b.label));
    return { ok: true, items };
  };
  /* rows hidden by filters other than this slicer */
  function otherHidden(s, except, out) { const f = s.filter; if (f) for (let r = f.range.r0 + 1; r <= f.range.r1; r++) for (const ck of Object.keys(f.cols)) { const cond = f.cols[ck]; const c = +ck; const v = s.value(r, c); const t = SU.valueText(v) === '' ? '' : s.displayText(r, c); if ((cond.values && !cond.values.includes(t)) || (cond.cond && !A.matchCond(cond.cond, v, t, s, f, c)) || (cond.fill !== undefined && !A.colorMatch(s, r, c, cond))) { out.add(r); break; } } slicerHidden(s, out, except); }
  function slicerHidden(s, out, except) {
    for (const sh of wb.sheets) for (const sl of sh.slicers || []) {
      if (sl === except || !sl.src.table || !sl.sel) continue; const f = tableOf(sl.src); if (!f || f.s !== s) continue; const { t } = f; const c = tableCol(s, t, sl.field); if (c < 0) continue;
      const r1 = t.total ? t.range.r1 - 1 : t.range.r1; const keep = new Set(sl.sel);
      for (let r = t.range.r0 + 1; r <= r1; r++) { const v = s.value(r, c); const lab = v === null || v === '' ? '(blank)' : s.displayText(r, c); if (!keep.has(lab)) out.add(r); }
    }
  }
  /** called by A.applyFilter: add rows hidden by table slicers on sheet s */
  Sl.hiddenRows = (s, out) => slicerHidden(s, out, null);

  /* ---------- changing the selection ---------- */
  function setSlicer(sheet, id, patch, label) {
    const old = sheet.slicers.find(x => x.id === id); if (!old) return; const nw = { ...old, ...patch };
    if (nw.src.pivot) { const p = Pivot.find(nw.src.pivot); wb.run(label, () => { wb.setProp(sheet, 'slicers', sheet.slicers.map(x => x.id === id ? nw : x)); if (p) { const sel = { ...(p.def.sel || {}) }; if (nw.sel) sel[nw.field] = nw.sel; else delete sel[nw.field]; const def = Pivot.render(p.s, { ...p.def, sel }); wb.setProp(p.s, 'pivots', p.s.pivots.map(x => x.id === def.id ? def : x)); Pivot.syncCharts(def); } }); }
    else { const f = tableOf(nw.src); wb.run(label, () => { wb.setProp(sheet, 'slicers', sheet.slicers.map(x => x.id === id ? nw : x)); if (f) A.applyFilter(f.s); }); }
    Grid.updateSpacer(); Grid.render(); Sl.render();
  }
  Sl.select = (sheet, id, labels) => { const sl = sheet.slicers.find(x => x.id === id); if (!sl) return; const all = Sl.items(sl).items.map(i => i.label); const sel = !labels || labels.length === 0 || labels.length === all.length && all.every(l => labels.includes(l)) ? null : labels; setSlicer(sheet, id, { sel }, 'Slicer'); };
  Sl.clear = (sheet, id) => setSlicer(sheet, id, { sel: null }, 'Clear slicer filter');
  Sl.update = (sheet, id, patch, label = 'Slicer settings') => setSlicer(sheet, id, patch, label);

  /* ---------- create ---------- */
  Sl.insertDialog = async () => {
    const s = S(); const a = s.active; const t = s.tableAt(a.r, a.c); const pv = !t && Pivot.at(s, a.r, a.c);
    if (!t && !pv) { BTS.toast('Select a cell in a table or PivotTable, then insert a slicer.', { error: true }); return; }
    let fields; if (t) { fields = []; for (let c = t.range.c0; c <= t.range.c1; c++) fields.push(String(s.displayText(t.range.r0, c))); } else { const src = Pivot.source(pv); if (!src) return; fields = src.fields; }
    const pre = t ? fields[Math.max(0, a.c - t.range.c0)] : (pv.rows[0] || fields[0]);
    const res = await BTS.dialog({ title: 'Insert Slicers', width: 340, body: `<p class="dlg-note" style="margin-top:0">Pick the fields to filter ${t ? 'table ' + esc(t.name) : 'PivotTable ' + esc(pv.name)} by. Each field gets its own slicer.</p><div class="sl-fields">${fields.map((f, i) => `<label class="check"><input type="checkbox" data-i="${i}" ${f === pre ? 'checked' : ''}> ${esc(f)}</label>`).join('')}</div>`, buttons: [{ label: 'Cancel', value: null }, { label: 'OK', primary: true, value: (r) => [...r.querySelectorAll('[data-i]:checked')].map(x => fields[+x.dataset.i]) }] });
    if (!res || !res.length) return;
    return Sl.create(s, t ? { table: t.name } : { pivot: pv.id }, res, t ? t.range : pv.out);
  };
  Sl.create = (s, src, fields, near) => {
    const th = Sl.STYLES; let x = near ? s.colLeft(near.c1 + 1) + 24 : 40, y = near ? s.rowTop(near.r0) : 40;
    const used = (s.slicers || []).length; const made = fields.map((f, i) => ({ id: 'sl' + Date.now().toString(36) + i + Math.random().toString(36).slice(2, 5), x: x + (used + i) * 24, y: y + (used + i) * 24, w: 180, h: 220, z: 5 + used + i, src: { ...src }, field: f, sel: null, cols: 1, style: th[(used + i) % 6], caption: f, multi: false }));
    wb.run('Insert slicer', () => wb.setProp(s, 'slicers', [...(s.slicers || []), ...made])); Sl.render(); Sl.focus(made[made.length - 1].id); return made;
  };
  Sl.remove = (s, id) => { const sl = s.slicers.find(x => x.id === id); if (!sl) return; wb.run('Delete slicer', () => { if (sl.sel) { if (sl.src.pivot) { const p = Pivot.find(sl.src.pivot); if (p) { const sel = { ...(p.def.sel || {}) }; delete sel[sl.field]; const def = Pivot.render(p.s, { ...p.def, sel }); wb.setProp(p.s, 'pivots', p.s.pivots.map(x => x.id === def.id ? def : x)); } } } wb.setProp(s, 'slicers', s.slicers.filter(x => x.id !== id)); if (sl.src.table) { const f = tableOf(sl.src); if (f) A.applyFilter(f.s); } }); Sl.selected = null; Grid.updateSpacer(); Sl.render(); Grid.render(); };

  /* ---------- rendering ---------- */
  function colors(style) {
    const th = STheme.cur(); const acc = th.accents || ['#0F8A6A'];
    if (style === 'dark') return { on: '#3B4252', onInk: '#fff', off: '#E4E7EC', offInk: '#2b313c', head: '#2b313c', frame: '#3B4252' };
    if (style === 'light') return { on: '#DDE3EA', onInk: '#1f2329', off: '#fff', offInk: '#2b313c', head: '#2b313c', frame: '#C9D0DA' };
    const a = acc[(+String(style).replace('accent', '') - 1) % acc.length] || acc[0];
    return { on: a, onInk: lum(a) > 150 ? '#1f2329' : '#fff', off: STheme.tint(a, .82), offInk: '#2b313c', head: STheme.tint(a, -.35), frame: STheme.tint(a, .45) };
  }
  function lum(hex) { const n = String(hex).replace('#', ''); return (parseInt(n.slice(0, 2), 16) * 299 + parseInt(n.slice(2, 4), 16) * 587 + parseInt(n.slice(4, 6), 16) * 114) / 1000; }
  function ensureLayer() { if (layer && layer.isConnected) return layer; layer = document.createElement('div'); layer.id = 'gslicers'; document.getElementById('grid-host').appendChild(layer); return layer; }
  Sl.render = () => {
    if (!wb || !Grid.objLayer) return; const s = S(); const L = ensureLayer(); const want = new Set((s.slicers || []).map(x => x.id));
    [...L.children].forEach(el => { if (!want.has(el.dataset.id)) el.remove(); });
    for (const sl of s.slicers || []) {
      let el = L.querySelector(`[data-id="${sl.id}"]`); if (!el) { el = document.createElement('div'); el.className = 'slicer'; el.dataset.id = sl.id; el.tabIndex = 0; el.setAttribute('role', 'group'); L.appendChild(el); wire(el); }
      const { ok, items } = Sl.items(sl); const c = colors(sl.style); const sel = sl.sel ? new Set(sl.sel) : null;
      const key = JSON.stringify([sl, items, c, wb.version]); if (el._k !== key) {
        el._k = key; el.setAttribute('aria-label', 'Slicer ' + (sl.caption || sl.field));
        el.style.setProperty('--sl-on', c.on); el.style.setProperty('--sl-on-ink', c.onInk); el.style.setProperty('--sl-off', c.off); el.style.setProperty('--sl-off-ink', c.offInk); el.style.setProperty('--sl-frame', c.frame); el.style.setProperty('--sl-head', c.head);
        el.innerHTML = `<div class="sl-head" title="Drag to move · double-click for settings"><span class="sl-cap">${esc(sl.caption ?? sl.field)}</span><button class="sl-b ${sl.multi ? 'on' : ''}" data-a="multi" title="Multi-select (Alt+S) — click items to add or remove them" aria-pressed="${!!sl.multi}">${icon('list-checks', 14)}</button><button class="sl-b" data-a="clear" title="Clear filter (Alt+C)" ${sl.sel ? '' : 'disabled'}>${icon('funnel-x', 14)}</button></div>
          <div class="sl-items" style="grid-template-columns:repeat(${Math.max(1, sl.cols || 1)},1fr)">${ok ? items.map(it => `<button class="sl-item ${!sel || sel.has(it.label) ? 'on' : ''} ${it.has ? '' : 'nodata'}" data-l="${esc(it.label)}" aria-pressed="${!sel || sel.has(it.label)}" title="${esc(it.label)}">${esc(it.label)}</button>`).join('') : `<div class="sl-gone">The ${sl.src.table ? 'table' : 'PivotTable'} for this slicer was removed.</div>`}</div><div class="sl-grip" title="Resize"></div>`;
      }
      el.classList.toggle('sel', Sl.selected === sl.id); el.style.zIndex = sl.z || 5;
    }
    Sl.position();
  };
  Sl.position = () => {
    if (!layer || !wb) return; const s = S(); const z = Grid.z; const hw = Grid.hw(), hh = Grid.hh(); const sl0 = Grid.scroller.scrollLeft, st = Grid.scroller.scrollTop; const f = Grid.frozen();
    layer.style.clipPath = `inset(${hh}px 0 0 ${hw}px)`;
    for (const sl of s.slicers || []) { const el = layer.querySelector(`[data-id="${sl.id}"]`); if (!el) continue; el.style.left = hw + sl.x * z - (sl.x * z >= f.fw ? sl0 : 0) + 'px'; el.style.top = hh + sl.y * z - (sl.y * z >= f.fh ? st : 0) + 'px'; el.style.width = sl.w + 'px'; el.style.height = sl.h + 'px'; el.style.transform = z !== 1 ? `scale(${z})` : ''; }
  };
  Sl.focus = (id) => { Sl.selected = id; Sl.render(); const el = layer && layer.querySelector(`[data-id="${id}"]`); el && el.focus({ preventScroll: true }); };
  const find = (id) => { for (const s of wb.sheets) { const x = (s.slicers || []).find(y => y.id === id); if (x) return { s, sl: x }; } return null; };
  function wire(el) {
    el.addEventListener('mousedown', (e) => {
      const f = find(el.dataset.id); if (!f) return; e.stopPropagation(); if (Ed.isEditing()) Ed.commit();
      Sl.selected = f.sl.id; layer.querySelectorAll('.slicer').forEach(x => x.classList.toggle('sel', x === el));
      if (e.button !== 0) return;
      const grip = e.target.closest('.sl-grip'), head = e.target.closest('.sl-head') && !e.target.closest('button');
      if (!grip && !head) return; e.preventDefault(); el.focus({ preventScroll: true });
      const z = Grid.z, sx = e.clientX, sy = e.clientY, o = { x: f.sl.x, y: f.sl.y, w: f.sl.w, h: f.sl.h }; let moved = false;
      const mv = (ev) => { const dx = (ev.clientX - sx) / z, dy = (ev.clientY - sy) / z; if (Math.abs(dx) + Math.abs(dy) > 2) moved = true; if (!moved) return; if (grip) { f.sl.w = Math.max(90, o.w + dx); f.sl.h = Math.max(70, o.h + dy); } else { f.sl.x = Math.max(0, o.x + dx); f.sl.y = Math.max(0, o.y + dy); } Sl.position(); };
      const up = () => { document.removeEventListener('mousemove', mv); document.removeEventListener('mouseup', up); if (moved) { const after = { x: f.sl.x, y: f.sl.y, w: f.sl.w, h: f.sl.h }; Object.assign(f.sl, o); setSlicer(f.s, f.sl.id, after, grip ? 'Resize slicer' : 'Move slicer'); } };
      document.addEventListener('mousemove', mv); document.addEventListener('mouseup', up);
    });
    el.addEventListener('click', (e) => {
      const f = find(el.dataset.id); if (!f) return; const { s, sl } = f;
      const b = e.target.closest('[data-a]'); if (b) { if (b.dataset.a === 'multi') setSlicer(s, sl.id, { multi: !sl.multi }, 'Multi-select'); if (b.dataset.a === 'clear') Sl.clear(s, sl.id); return; }
      const it = e.target.closest('.sl-item'); if (!it) return; const lab = it.dataset.l; const all = Sl.items(sl).items.map(i => i.label);
      let cur = sl.sel ? [...sl.sel] : null;
      if (sl.multi || e.ctrlKey || e.metaKey) { if (!cur) cur = all.filter(x => x !== lab); else if (cur.includes(lab)) cur = cur.filter(x => x !== lab); else cur.push(lab); if (!cur.length) cur = null; }
      else if (e.shiftKey && cur && cur.length) { const i0 = all.indexOf(cur[cur.length - 1]), i1 = all.indexOf(lab); cur = all.slice(Math.min(i0, i1), Math.max(i0, i1) + 1); }
      else cur = cur && cur.length === 1 && cur[0] === lab ? null : [lab];
      Sl.select(s, sl.id, cur);
    });
    el.addEventListener('dblclick', (e) => { if (e.target.closest('.sl-head')) { const f = find(el.dataset.id); if (f) Sl.settings(f.s, f.sl); } });
    el.addEventListener('contextmenu', (e) => { e.preventDefault(); e.stopPropagation(); const f = find(el.dataset.id); if (!f) return; BTS.menu({ x: e.clientX, y: e.clientY }, [{ label: 'Clear filter', icon: 'funnel-x', disabled: !f.sl.sel, action: () => Sl.clear(f.s, f.sl.id) }, { label: f.sl.multi ? 'Single select' : 'Multi-select', icon: 'list-checks', action: () => setSlicer(f.s, f.sl.id, { multi: !f.sl.multi }, 'Multi-select') }, { label: 'Slicer settings…', icon: 'settings-2', action: () => Sl.settings(f.s, f.sl) }, { label: 'Style', icon: 'palette', action: () => BTS.menu({ x: e.clientX, y: e.clientY }, Sl.STYLES.map(st => ({ label: st === 'dark' ? 'Dark' : st === 'light' ? 'Light' : 'Accent ' + st.slice(6), checked: f.sl.style === st, html: `<span style="width:28px;height:12px;border-radius:3px;background:${colors(st).on};border:1px solid ${colors(st).frame}"></span><span>${st === 'dark' ? 'Dark' : st === 'light' ? 'Light' : 'Theme accent ' + st.slice(6)}</span>`, action: () => setSlicer(f.s, f.sl.id, { style: st }, 'Slicer style') }))) }, { label: 'Bring to front', icon: 'bring-to-front', action: () => setSlicer(f.s, f.sl.id, { z: Math.max(5, ...f.s.slicers.map(x => x.z || 5)) + 1 }, 'Bring to front') }, { sep: true }, { label: 'Delete slicer', icon: 'trash-2', kbd: 'Del', action: () => Sl.remove(f.s, f.sl.id) }]); });
    el.addEventListener('keydown', (e) => {
      const f = find(el.dataset.id); if (!f) return;
      if ((e.key === 'Delete' || e.key === 'Backspace') && document.activeElement === el) { e.preventDefault(); Sl.remove(f.s, f.sl.id); Grid.focus(); }
      else if (e.altKey && e.key.toLowerCase() === 'c') { e.preventDefault(); Sl.clear(f.s, f.sl.id); }
      else if (e.altKey && e.key.toLowerCase() === 's') { e.preventDefault(); setSlicer(f.s, f.sl.id, { multi: !f.sl.multi }, 'Multi-select'); }
      else if (e.key === 'Escape') { Sl.selected = null; Sl.render(); Grid.focus(); }
      else if (e.key.startsWith('Arrow') && e.target.classList.contains('sl-item')) { e.preventDefault(); const list = [...el.querySelectorAll('.sl-item')]; const i = list.indexOf(e.target); const n = list[SU.clamp(i + (e.key === 'ArrowDown' || e.key === 'ArrowRight' ? 1 : -1), 0, list.length - 1)]; n && n.focus(); }
    });
  }
  Sl.settings = async (s, sl) => {
    const r = await BTS.dialog({ title: 'Slicer Settings', width: 380, body: `<div class="dlg-grid"><label>Source</label><div>${esc(sl.src.table ? 'Table ' + sl.src.table : 'PivotTable ' + ((Pivot.find(sl.src.pivot) || {}).def || {}).name)} · field “${esc(sl.field)}”</div><label for="ss-cap">Caption</label><input id="ss-cap" value="${esc(sl.caption ?? sl.field)}"><label for="ss-cols">Columns</label><input id="ss-cols" type="number" min="1" max="20" value="${sl.cols || 1}"><label for="ss-w">Width × height</label><div style="display:flex;gap:6px"><input id="ss-w" type="number" min="90" value="${Math.round(sl.w)}" style="width:80px"><input id="ss-h" type="number" min="70" value="${Math.round(sl.h)}" style="width:80px"></div></div>`, buttons: [{ label: 'Cancel', value: null }, { label: 'OK', primary: true, value: (x) => ({ caption: x.querySelector('#ss-cap').value, cols: SU.clamp(+x.querySelector('#ss-cols').value || 1, 1, 20), w: Math.max(90, +x.querySelector('#ss-w').value || sl.w), h: Math.max(70, +x.querySelector('#ss-h').value || sl.h) }) }] });
    if (r) Sl.update(s, sl.id, r);
  };
  /* table renamed: keep slicer links */
  Sl.tableRenamed = (from, to) => wb.sheets.forEach(s => (s.slicers || []).forEach(sl => { if (sl.src.table === from) sl.src.table = to; }));
  document.addEventListener('mousedown', (e) => { if (Sl.selected && !e.target.closest('.slicer') && !e.target.closest('.pop')) { Sl.selected = null; layer && layer.querySelectorAll('.slicer.sel').forEach(x => x.classList.remove('sel')); } }, true);
})();

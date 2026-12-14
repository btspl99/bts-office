/* BTS Sheets — in-cell controls: checkboxes (Insert ▸ Checkbox) and drop-down chips (data validation lists shown as
 * coloured chips, Google Sheets style).
 *  - Checkbox: style flag st.chk on a cell. TRUE / FALSE (or an empty cell) is drawn as a clickable box; Space toggles.
 *    In .xlsx the value stays TRUE / FALSE and the cell gets the number format CHK_NF, which marks it as a checkbox when
 *    the file is opened in BTS again (other apps just show TRUE / FALSE). Excel 365 checkboxes are read as well.
 *  - Chips: a list validation with dv.chips = true and dv.colors = {item: '#hex'}. */
(function () {
  const W = window.Widgets = {};
  let wb;
  const S = () => wb.active;
  W.CHK_NF = '[=1]"☑";[=0]"☐";General';
  W.CHIP_COLORS = ['#E8EAED', '#C6DBE1', '#FFCFC9', '#FFE5A0', '#D4EDBC', '#BFE1F6', '#E6CFF2', '#FFC8AA', '#C6E9EE', '#F4D6E6', '#E0D9C9', '#3D3D3D'];
  W.init = (w) => {
    wb = w;
    Grid.widgetAt = (s, r, c) => { const st = s.styles.get(SU.key(r, c)); if (st && st.chk) return true; if (!s.validations.length) return false; const dv = s.validationAt(r, c); return !!(dv && dv.type === 'list' && dv.chips); };
    Grid.cellWidget = draw;
  };
  const isChkVal = (v) => v === null || v === undefined || v === '' || typeof v === 'boolean';
  W.isCheckbox = (s, r, c) => !!s.style(r, c).chk && isChkVal(s.value(r, c));
  W.chipDV = (s, r, c) => { if (!s.validations.length) return null; const dv = s.validationAt(r, c); return dv && dv.type === 'list' && dv.chips ? dv : null; };

  /* ---------- geometry ---------- */
  function boxRect(s, r, c, rc) {
    const z = Grid.z; const st = s.style(r, c); const sz = Math.max(8, Math.min(rc.h - 4, 14 * Math.max(.8, Math.min(z, 2))));
    const h = st.h || 'center'; const x = h === 'left' ? rc.x + 4 * z : h === 'right' ? rc.x + rc.w - 4 * z - sz : rc.x + (rc.w - sz) / 2;
    const v = st.v || 'middle'; const y = v === 'top' ? rc.y + 2 : v === 'bottom' ? rc.y + rc.h - sz - 3 : rc.y + (rc.h - sz) / 2;
    return { x, y, w: sz, h: sz };
  }
  function light(hex) { const n = String(hex || '#e8eaed').replace('#', ''); const r = parseInt(n.slice(0, 2), 16), g = parseInt(n.slice(2, 4), 16), b = parseInt(n.slice(4, 6), 16); return (r * 299 + g * 587 + b * 114) / 1000 > 150; }
  W.chipColor = (dv, text) => (dv.colors && dv.colors[text]) || '#E8EAED';
  function chipRect(ctx, s, r, c, rc, text) {
    const z = Grid.z; const ph = Math.min(rc.h - 4, 18 * Math.max(.8, Math.min(z, 2))); const font = Grid.fontStr({ ...s.style(r, c), b: false }, z);
    ctx.font = font; const tw = text ? ctx.measureText(text).width : 0; const pad = 7 * z, arrow = 12 * z;
    const w = Math.min(rc.w - 6 * z, tw + pad * 2 + arrow); return { x: rc.x + 3 * z, y: rc.y + (rc.h - ph) / 2, w, h: ph, font, pad, arrow, tw };
  }
  function chevron(ctx, cx, cy, sz, color) { ctx.strokeStyle = color; ctx.lineWidth = Math.max(1.2, sz / 5); ctx.beginPath(); ctx.moveTo(cx - sz / 2, cy - sz / 4); ctx.lineTo(cx, cy + sz / 4); ctx.lineTo(cx + sz / 2, cy - sz / 4); ctx.stroke(); }

  /* ---------- drawing (called by the grid for cells where Grid.widgetAt is true) ---------- */
  function draw(ctx, s, r, c, x, y, w, h, v, st, inView) {
    if (!inView) return st.chk ? isChkVal(v) : !!W.chipDV(s, r, c);
    const z = Grid.z; const rc = { x, y, w, h };
    if (st.chk && isChkVal(v)) {
      const b = boxRect(s, r, c, rc); const on = v === true; const acc = getComputedStyle(document.body).getPropertyValue('--accent').trim() || '#0F8A6A';
      const col = st.color && st.color !== '#000000' ? st.color : acc;
      ctx.save(); ctx.beginPath(); if (ctx.roundRect) ctx.roundRect(b.x + .5, b.y + .5, b.w - 1, b.h - 1, 2.5 * z); else ctx.rect(b.x + .5, b.y + .5, b.w - 1, b.h - 1);
      if (on) { ctx.fillStyle = col; ctx.fill(); ctx.strokeStyle = col; ctx.lineWidth = 1; ctx.stroke(); ctx.strokeStyle = '#fff'; ctx.lineWidth = Math.max(1.5, b.w / 7); ctx.lineCap = 'round'; ctx.lineJoin = 'round'; ctx.beginPath(); ctx.moveTo(b.x + b.w * .24, b.y + b.h * .52); ctx.lineTo(b.x + b.w * .43, b.y + b.h * .7); ctx.lineTo(b.x + b.w * .77, b.y + b.h * .32); ctx.stroke(); }
      else { ctx.fillStyle = '#fff'; ctx.fill(); ctx.strokeStyle = '#6b7383'; ctx.lineWidth = 1.2; ctx.stroke(); }
      ctx.restore(); return true;
    }
    const dv = W.chipDV(s, r, c); if (!dv) return false;
    const text = v === null || v === undefined ? '' : s.displayText(r, c);
    ctx.save(); ctx.beginPath(); ctx.rect(x, y, w - 1, h - 1); ctx.clip();
    if (!text) { chevron(ctx, x + w - 10 * z, y + h / 2, 7 * z, '#7a8291'); ctx.restore(); return true; }
    const ch = chipRect(ctx, s, r, c, rc, text); const bg = W.chipColor(dv, text); const fg = light(bg) ? '#1F2329' : '#FFFFFF';
    ctx.fillStyle = bg; ctx.beginPath(); if (ctx.roundRect) ctx.roundRect(ch.x, ch.y, ch.w, ch.h, ch.h / 2); else ctx.rect(ch.x, ch.y, ch.w, ch.h); ctx.fill();
    ctx.save(); ctx.beginPath(); ctx.rect(ch.x, ch.y, ch.w - ch.arrow - 2 * z, ch.h); ctx.clip();
    ctx.font = ch.font; ctx.fillStyle = fg; ctx.textBaseline = 'middle'; ctx.fillText(text, ch.x + ch.pad, ch.y + ch.h / 2 + .5); ctx.restore();
    chevron(ctx, ch.x + ch.w - ch.arrow / 2 - 4 * z, ch.y + ch.h / 2, 6 * z, fg);
    ctx.textBaseline = 'alphabetic'; ctx.restore(); return true;
  }

  /* ---------- mouse: called from Grid.onMouseDownHook ---------- */
  W.mouseDown = (e, h) => {
    if (h.zone !== 'cell' || Grid.editing || e.shiftKey || e.ctrlKey || e.metaKey || e.detail > 1) return false;
    const s = S(); const m = s.mergeAt(h.r, h.c); const r = m ? m.r0 : h.r, c = m ? m.c0 : h.c; const p = Grid.local(e); const rc = Grid.cellRect(r, c);
    if (W.isCheckbox(s, r, c)) {
      const b = boxRect(s, r, c, rc); if (p.x < b.x - 3 || p.x > b.x + b.w + 3 || p.y < b.y - 3 || p.y > b.y + b.h + 3) return false;
      Grid.select(r, c); W.toggle(); return true;
    }
    const dv = W.chipDV(s, r, c); if (!dv) return false;
    const text = s.isEmpty(r, c) ? '' : s.displayText(r, c);
    const hit = text ? (() => { const ch = chipRect(Grid.canvas.getContext('2d'), s, r, c, rc, text); return p.x >= ch.x && p.x <= ch.x + ch.w && p.y >= ch.y && p.y <= ch.y + ch.h; })() : p.x > rc.x + rc.w - 20 * Grid.z;
    if (!hit) return false;
    Grid.select(r, c); setTimeout(() => App.openValidationList(), 0); return true;
  };

  /* ---------- commands ---------- */
  /** toggle the checkboxes in the selection: all become the opposite of the active cell (Excel behaviour) */
  W.toggle = () => {
    const s = S(); const cells = []; A.forEachCell((r, c) => { if (W.isCheckbox(s, r, c)) cells.push({ r, c }); }, A.sels().map(g => A.eff(g)));
    if (!cells.length) return false;
    if (A.protectedCheck()) return true;
    const formulas = cells.filter(x => s.isFormula(x.r, x.c)); const list = cells.filter(x => !s.isFormula(x.r, x.c));
    if (!list.length) { BTS.toast('This checkbox is set by a formula.', { error: true }); return true; }
    const a = s.active; const base = W.isCheckbox(s, a.r, a.c) ? s.value(a.r, a.c) === true : s.value(list[0].r, list[0].c) === true;
    wb.run(base ? 'Uncheck' : 'Check', () => wb.setContents(s, list.map(x => ({ r: x.r, c: x.c, v: !base }))));
    if (formulas.length) BTS.toast('Checkboxes set by formulas weren’t changed.');
    return true;
  };
  /** Delete on checkbox cells: checked ones become unchecked; if all are already unchecked the checkboxes are removed */
  W.onDelete = () => {
    const s = S(); const cells = []; A.forEachCell((r, c) => { if (s.style(r, c).chk) cells.push({ r, c }); }, A.sels().map(g => A.eff(g)));
    if (!cells.length) return false; if (A.protectedCheck()) return true;
    const anyOn = cells.some(x => s.value(x.r, x.c) === true && !s.isFormula(x.r, x.c));
    if (anyOn) { wb.run('Clear checkboxes', () => wb.setContents(s, cells.filter(x => !s.isFormula(x.r, x.c)).map(x => ({ r: x.r, c: x.c, v: false })))); return true; }
    wb.run('Remove checkboxes', () => { cells.forEach(x => wb.setStyle(s, x.r, x.c, SU.mergeStyle(s.style(x.r, x.c), { chk: undefined }))); wb.setContents(s, cells.filter(x => !s.isFormula(x.r, x.c)).map(x => ({ r: x.r, c: x.c, v: null }))); });
    return true;
  };
  W.insertCheckbox = () => {
    if (A.protectedCheck()) return; const s = S(); const ranges = A.sels().map(g => A.eff(g));
    let n = 0; ranges.forEach(g => { n += (g.r1 - g.r0 + 1) * (g.c1 - g.c0 + 1); });
    if (n > 20000) { BTS.toast('Select fewer cells (up to 20,000) to insert checkboxes.', { error: true }); return; }
    wb.run('Insert checkbox', () => {
      const cells = [];
      for (const g of ranges) for (let r = g.r0; r <= g.r1; r++) for (let c = g.c0; c <= g.c1; c++) {
        wb.setStyle(s, r, c, SU.mergeStyle(s.style(r, c), { chk: true }));
        const v = s.value(r, c); if (s.isEmpty(r, c)) cells.push({ r, c, v: false }); else if (typeof v === 'number' && (v === 0 || v === 1) && !s.isFormula(r, c)) cells.push({ r, c, v: v === 1 });
      }
      wb.setContents(s, cells);
    });
    Grid.render();
  };
  W.removeCheckbox = () => { const s = S(); wb.run('Remove checkboxes', () => A.forEachCell((r, c) => { if (s.style(r, c).chk) wb.setStyle(s, r, c, SU.mergeStyle(s.style(r, c), { chk: undefined })); })); };

  /* ---------- xlsx helpers ---------- */
  /** Excel 365 checkboxes: cells whose cell format carries the XFControls/CellControl feature property bag.
   *  Returns Map(sheetName -> Set(key)) by reading styles.xml and the worksheet XML (ExcelJS doesn't model them). */
  W.readExcelCheckboxes = async (zip, paths) => {
    const out = new Map(); if (!zip) return out;
    const sf = zip.file('xl/styles.xml'); if (!sf) return out; const x = await sf.async('string');
    if (!/xfComplement/.test(x)) return out;
    const xfs = (/<cellXfs\b[^>]*>([\s\S]*?)<\/cellXfs>/.exec(x) || [])[1] || ''; const idx = new Set(); let i = 0;
    for (const m of xfs.matchAll(/<xf\b[^>]*?(?:\/>|>([\s\S]*?)<\/xf>)/g)) { if (m[1] && /xfComplement/.test(m[1])) idx.add(String(i)); i++; }
    if (!idx.size) return out;
    for (const [name, path] of paths) {
      const f = zip.file(path); if (!f) continue; const sx = await f.async('string'); const set = new Set();
      for (const m of sx.matchAll(/<c\b[^>]*\br="([A-Z]+\d+)"[^>]*\bs="(\d+)"/g)) if (idx.has(m[2])) { const p = SU.parseAddr(m[1]); if (p) set.add(SU.key(p.r, p.c)); }
      if (set.size) out.set(name, set);
    }
    return out;
  };
})();

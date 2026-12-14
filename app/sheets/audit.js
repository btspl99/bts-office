/* BTS Sheets — formula auditing extras: Watch Window (Formulas ▸ Watch Window) and Evaluate Formula (step by step).
 * Watches live on the workbook (wb.watches = [{sheet, r, c}]) and are saved in the BTS metadata of the .xlsx. */
(function () {
  const Aud = window.Audit = {};
  let wb;
  const esc = SU.esc;
  Aud.init = (w) => { wb = w; wb.watches = wb.watches || []; wb.on(() => { if (isOpen()) renderWatch(); }); };

  /* ================= Watch Window ================= */
  const isOpen = () => { const el = document.getElementById('watch-win'); return !!el && !el.classList.contains('hidden'); };
  Aud.isWatchOpen = isOpen;
  function winEl() {
    let el = document.getElementById('watch-win'); if (el) return el;
    el = document.createElement('div'); el.id = 'watch-win'; el.className = 'float-win hidden'; el.setAttribute('role', 'dialog'); el.setAttribute('aria-label', 'Watch Window');
    el.innerHTML = `<header class="fw-head"><span>${icon('eye', 15)} Watch Window</span><button class="rb" data-a="close" title="Close the Watch Window">${icon('x', 15)}</button></header>
      <div class="fw-tools"><button class="btn" data-a="add">${icon('plus', 14)} Add Watch…</button><button class="btn" data-a="del">${icon('trash-2', 14)} Delete Watch</button></div>
      <div class="fw-body"><table class="ww-table"><thead><tr><th>Sheet</th><th>Name</th><th>Cell</th><th>Value</th><th>Formula</th></tr></thead><tbody></tbody></table></div>`;
    document.body.appendChild(el);
    const head = el.querySelector('.fw-head');
    head.addEventListener('mousedown', (e) => { if (e.target.closest('button')) return; e.preventDefault(); const r = el.getBoundingClientRect(); const dx = e.clientX - r.left, dy = e.clientY - r.top; const mv = (ev) => { el.style.left = SU.clamp(ev.clientX - dx, 0, innerWidth - 80) + 'px'; el.style.top = SU.clamp(ev.clientY - dy, 0, innerHeight - 40) + 'px'; el.style.right = 'auto'; }; const up = () => { document.removeEventListener('mousemove', mv); document.removeEventListener('mouseup', up); }; document.addEventListener('mousemove', mv); document.addEventListener('mouseup', up); });
    el.addEventListener('click', (e) => {
      const b = e.target.closest('[data-a]'); if (b) { const a = b.dataset.a; if (a === 'close') Aud.closeWatch(); if (a === 'add') Aud.addWatchDialog(); if (a === 'del') { const sel = [...el.querySelectorAll('tr.on')].map(tr => +tr.dataset.i); if (!sel.length) { BTS.toast('Select a watch in the list first.', { error: true }); return; } Aud.setWatches(wb.watches.filter((_, i) => !sel.includes(i))); } return; }
      const tr = e.target.closest('tr[data-i]'); if (tr) { if (!e.ctrlKey) el.querySelectorAll('tr.on').forEach(x => x.classList.remove('on')); tr.classList.toggle('on'); }
    });
    el.addEventListener('dblclick', (e) => { const tr = e.target.closest('tr[data-i]'); if (!tr) return; const w = wb.watches[+tr.dataset.i]; const i = wb.sheets.findIndex(s => s.name === w.sheet); if (i < 0) return; App.switchSheet(i); Grid.select(w.r, w.c); Grid.focus(); });
    el.addEventListener('keydown', (e) => { if (e.key === 'Delete') { el.querySelector('[data-a="del"]').click(); } if (e.key === 'Escape') Aud.closeWatch(); });
    return el;
  }
  function renderWatch() {
    const el = winEl(); const names = wb.listNames();
    const rows = wb.watches.map((w, i) => {
      const s = wb.sheetByName(w.sheet); if (!s) return `<tr data-i="${i}" class="gone"><td>${esc(w.sheet)}</td><td></td><td>${SU.addr(w.r, w.c)}</td><td>#REF!</td><td></td></tr>`;
      const nm = names.find(n => { const r = SU.parseRef(SU.fromHF(n.expr)); return r && r.sheet === s.name && r.range.r0 === w.r && r.range.c0 === w.c && r.range.r1 === w.r && r.range.c1 === w.c; });
      const f = s.isFormula(w.r, w.c) ? s.raw(w.r, w.c) : '';
      return `<tr data-i="${i}" tabindex="0" title="Double-click to go to the cell"><td>${esc(s.name)}</td><td>${esc(nm ? nm.name : '')}</td><td>${SU.addr(w.r, w.c)}</td><td class="num">${esc(s.displayText(w.r, w.c))}</td><td class="mono">${esc(f)}</td></tr>`;
    }).join('');
    el.querySelector('tbody').innerHTML = rows || `<tr class="empty"><td colspan="5">Select cells and choose <b>Add Watch</b> to keep an eye on their values while you work anywhere in the workbook.</td></tr>`;
  }
  Aud.renderWatch = renderWatch;
  Aud.setWatches = (list) => { const old = wb.watches; wb.run('Watch Window', () => wb.custom(() => { wb.watches = list; }, () => { wb.watches = old; })); renderWatch(); };
  Aud.openWatch = () => { const el = winEl(); el.classList.remove('hidden'); renderWatch(); document.getElementById('btn-watch')?.classList.add('on'); };
  Aud.closeWatch = () => { const el = document.getElementById('watch-win'); if (el) el.classList.add('hidden'); document.getElementById('btn-watch')?.classList.remove('on'); Grid.focus(); };
  Aud.toggleWatch = () => isOpen() ? Aud.closeWatch() : Aud.openWatch();
  Aud.addWatch = (s, g) => {
    const list = [...wb.watches]; let n = 0;
    for (let r = g.r0; r <= g.r1; r++) for (let c = g.c0; c <= g.c1; c++) { if (n >= 200 || (g.r1 > g.r0 || g.c1 > g.c0) && s.isEmpty(r, c)) continue; if (!list.some(w => w.sheet === s.name && w.r === r && w.c === c)) { list.push({ sheet: s.name, r, c }); n++; } }
    Aud.setWatches(list); return n;
  };
  Aud.addWatchDialog = async () => {
    const s = wb.active; const g = A.eff(s.sel);
    const v = await BTS.prompt('Add Watch', 'Watch the value of these cells', SU.quoteSheet(s.name) + '!' + SU.absRangeStr(g)); if (!v) return;
    const ref = SU.parseRef(v.trim()); if (!ref) { BTS.toast('That reference isn’t valid.', { error: true }); return; }
    const sh = ref.sheet ? wb.sheetByName(ref.sheet) : s; if (!sh) { BTS.toast('That sheet doesn’t exist.', { error: true }); return; }
    const rg = A.effData(ref.range, sh); Aud.addWatch(sh, rg); Aud.openWatch();
  };
  /* sheet renames keep watches */
  Aud.renamed = (from, to) => { wb.watches.forEach(w => { if (w.sheet === from) w.sheet = to; }); };

  /* ================= Evaluate Formula ================= */
  const mask = (f) => { let out = '', inS = false; for (let i = 0; i < f.length; i++) { const ch = f[i]; if (ch === '"') { if (inS && f[i + 1] === '"') { out += '\u0001\u0001'; i++; continue; } inS = !inS; out += ch; continue; } out += inS ? '\u0001' : ch; } return out; };
  function calc(sheet, expr) { try { return wb.hf.calculateFormula(SU.toHF('=' + expr), sheet.id); } catch (e) { return { type: 'ERROR', value: '#VALUE!' }; } }
  function lit(v) {
    if (Array.isArray(v)) return '{' + v.map(row => row.map(lit).join(',')).join(';') + '}';
    if (SU.isErr(v) || (v && typeof v === 'object' && v.value)) return String(v.value || '#VALUE!');
    if (v === null || v === undefined) return '0';
    if (typeof v === 'number') return String(+v.toPrecision(15));
    if (typeof v === 'boolean') return v ? 'TRUE' : 'FALSE';
    return '"' + String(v).replace(/"/g, '""') + '"';
  }
  const isErrLit = (t) => /^#/.test(t);
  const REF = /(?<![\w.$:'!])(?:(?:'[^']*(?:''[^']*)*'|[A-Za-z_][\w.]*)!)?\$?[A-Za-z]{1,3}\$?\d+(?::(?:(?:'[^']*'|[A-Za-z_][\w.]*)!)?\$?[A-Za-z]{1,3}\$?\d+)?(?![\w(!:])/g;
  /** next reduction of expr: {start, end, text, value} or null when expr is already a value */
  Aud.nextStep = (sheet, expr) => {
    const m = mask(expr); const full = lit(calc(sheet, expr));
    if (expr.trim() === full) return null;
    const ok = (s0, e0, rep) => { const ne = expr.slice(0, s0) + rep + expr.slice(e0); return lit(calc(sheet, ne)) === full; };
    // candidates: single-cell references, and innermost function calls / bracket groups that hold no such reference;
    // the leftmost one is evaluated next (like Excel)
    const cands = [];
    for (const r of m.matchAll(REF)) { if (r[0].includes(':')) continue; const t = expr.substr(r.index, r[0].length); const v = lit(calc(sheet, t)); if (isErrLit(v) && !isErrLit(full)) continue; if (ok(r.index, r.index + t.length, v)) cands.push({ start: r.index, end: r.index + t.length, text: t, value: v }); }
    const opens = []; const pairs = [];
    for (let i = 0; i < m.length; i++) { if (m[i] === '(') opens.push(i); else if (m[i] === ')' && opens.length) { const o = opens.pop(); pairs.push([o, i]); } }
    for (const [o, c] of pairs.filter(([o, c]) => !m.slice(o + 1, c).includes('('))) {
      if (cands.some(x => x.start > o && x.end <= c)) continue;
      let s0 = o; while (s0 > 0 && /[\w.]/.test(m[s0 - 1])) s0--;
      const isCall = s0 < o; const t = expr.slice(s0, c + 1); const v = lit(calc(sheet, isCall ? t : expr.slice(o + 1, c)));
      if (isErrLit(v) && !isErrLit(full)) continue;
      if (!isCall && expr.slice(o + 1, c).trim() === v) continue;
      if (ok(s0, c + 1, v) || /^(RAND|RANDBETWEEN|NOW|TODAY|RANDARRAY)$/i.test(expr.slice(s0, o))) cands.push({ start: s0, end: c + 1, text: t, value: v });
    }
    if (cands.length) return cands.sort((a, b) => a.start - b.start)[0];
    return { start: 0, end: expr.length, text: expr, value: full };
  };
  Aud.evaluateDialog = async () => {
    const s = wb.active; const a = s.active; const ref = SU.quoteSheet(s.name) + '!' + SU.addr(a.r, a.c, true, true);
    if (!s.isFormula(a.r, a.c)) { BTS.toast('Select a cell that contains a formula.', { error: true }); return; }
    const orig = String(s.raw(a.r, a.c)).replace(/^=/, ''); let cur = orig; const steps = []; let step = Aud.nextStep(s, cur);
    const body = document.createElement('div'); body.className = 'ev-body';
    const render = () => {
      const shown = step ? esc(cur.slice(0, step.start)) + `<u class="ev-next">${esc(cur.slice(step.start, step.end))}</u>` + esc(cur.slice(step.end)) : `<b>${esc(cur)}</b>`;
      body.innerHTML = `<div class="dlg-grid" style="grid-template-columns:90px 1fr"><label>Reference</label><div class="mono">${esc(ref)}</div><label>Evaluation</label><div class="ev-expr mono" aria-live="polite">=${shown}</div></div>
        <p class="dlg-note">${step ? 'To show the result of the underlined expression, choose <b>Evaluate</b>. The most recent result appears in italics.' : 'Evaluation is complete. Choose <b>Restart</b> to see it again.'}</p>
        ${steps.length ? `<div class="ev-steps">${steps.map((x, i) => `<div><span class="ev-n">${i + 1}</span><span class="mono">${esc(x.text)}</span> → <i class="mono">${esc(x.value)}</i></div>`).join('')}</div>` : ''}
        <div class="ev-btns"><button class="btn primary" data-a="eval" ${step ? '' : 'disabled'}>${icon('play', 14)} Evaluate</button><button class="btn" data-a="restart">${icon('rotate-ccw', 14)} Restart</button><button class="btn" data-a="all" ${step ? '' : 'disabled'}>${icon('fast-forward', 14)} Evaluate all</button></div>`;
    };
    const go = () => { if (!step) return; steps.push({ text: step.text, value: step.value }); cur = cur.slice(0, step.start) + step.value + cur.slice(step.end); step = Aud.nextStep(s, cur); };
    body.addEventListener('click', (e) => { const b = e.target.closest('[data-a]'); if (!b) return; if (b.dataset.a === 'eval') go(); if (b.dataset.a === 'all') { let n = 0; while (step && n++ < 200) go(); } if (b.dataset.a === 'restart') { cur = orig; steps.length = 0; step = Aud.nextStep(s, cur); } render(); body.querySelector('[data-a="eval"]:not([disabled])')?.focus(); });
    render();
    await BTS.dialog({ title: 'Evaluate Formula', width: 600, body, buttons: [{ label: 'Close', primary: true, value: true }], onOpen: () => setTimeout(() => body.querySelector('[data-a="eval"]')?.focus(), 30) });
  };
  /** run every step (tests): returns the list of intermediate expressions */
  Aud.evaluateAll = (s, f) => { let cur = String(f).replace(/^=/, ''); const out = [cur]; let st, n = 0; while ((st = Aud.nextStep(s, cur)) && n++ < 200) { cur = cur.slice(0, st.start) + st.value + cur.slice(st.end); out.push(cur); } return out; };
})();

/* BTS Sheets — Solver (Data ▸ Solver): find values for variable cells that maximise, minimise or hit a target value
 * for an objective cell, subject to constraints.
 *  - Simplex LP: the model is checked for linearity (coefficients are measured from the sheet), then solved with a
 *    two-phase simplex; integer / binary variables use branch and bound.
 *  - GRG Nonlinear: Nelder–Mead on a penalty function with several restarts (integer variables are rounded and
 *    polished with a neighbourhood search).
 * The model is kept per sheet (s.solver) and saved in the workbook's BTS metadata. An Answer Report can be added as
 * a new sheet. */
(function () {
  const Sol = window.Solver = {};
  let wb;
  const esc = SU.esc;
  Sol.init = (w) => { wb = w; };
  const OPS = [['<=', '<='], ['=', '='], ['>=', '>='], ['int', 'int'], ['bin', 'bin']];

  /* ---------- model ---------- */
  function cellsOf(sheet, text) {
    const out = []; for (const part of String(text || '').split(/[,;]/).map(x => x.trim()).filter(Boolean)) {
      const ref = SU.parseRef(part.replace(/^=/, '')); if (!ref) throw new Error('“' + part + '” isn’t a valid reference.');
      const sh = ref.sheet ? wb.sheetByName(ref.sheet) : sheet; if (!sh) throw new Error('The sheet in “' + part + '” doesn’t exist.');
      const g = ref.range; if ((g.r1 - g.r0 + 1) * (g.c1 - g.c0 + 1) > 400) throw new Error('Use at most 400 cells in “' + part + '”.');
      for (let r = g.r0; r <= g.r1; r++) for (let c = g.c0; c <= g.c1; c++) out.push({ s: sh, r, c });
    }
    return out;
  }
  function build(sheet, m) {
    const obj = cellsOf(sheet, m.obj); if (obj.length !== 1) throw new Error('The objective must be a single cell.');
    const vars = cellsOf(sheet, m.vars); if (!vars.length) throw new Error('Enter the variable cells to change.');
    for (const v of vars) if (v.s.isFormula(v.r, v.c)) throw new Error('Variable cell ' + SU.addr(v.r, v.c) + ' contains a formula. Variable cells must hold constants.');
    const vk = (x) => x.s.name + '!' + x.r + ',' + x.c; const vIdx = new Map(vars.map((v, i) => [vk(v), i]));
    const rows = [], ints = new Set(), bins = new Set();
    for (const ct of m.cons || []) {
      const L = cellsOf(sheet, ct.lhs);
      if (ct.op === 'int' || ct.op === 'bin') { for (const x of L) { const i = vIdx.get(vk(x)); if (i === undefined) throw new Error(SU.addr(x.r, x.c) + ' must be a variable cell for an ' + ct.op + ' constraint.'); ints.add(i); if (ct.op === 'bin') bins.add(i); } continue; }
      let R = null, num = null; const t = String(ct.rhs).trim(); if (t !== '' && !isNaN(+t)) num = +t; else { try { R = cellsOf(sheet, t); } catch { R = null; } if (!R) R = { f: t.replace(/^=/, '') }; }
      L.forEach((x, i) => rows.push({ L: x, R: Array.isArray(R) ? (R.length === 1 ? R[0] : R[i]) : null, num, f: R && R.f ? R.f : null, op: ct.op, label: ct }));
    }
    return { sheet, obj: obj[0], vars, rows, ints, bins, type: m.type || 'max', target: +m.target || 0, nonneg: m.nonneg !== false, method: m.method || 'simplex' };
  }
  /** evaluate the model at x: {obj, g:[lhs - rhs]} (cell contents are left changed; callers restore) */
  function evaler(M) {
    const hf = wb.hf;
    return (x) => {
      hf.batch(() => M.vars.forEach((v, i) => hf.setCellContents(v.s.a(v.r, v.c), [[x[i]]])));
      const num = (s, r, c) => { const v = s.value(r, c); return typeof v === 'number' ? v : typeof v === 'boolean' ? +v : v === null ? 0 : NaN; };
      const obj = num(M.obj.s, M.obj.r, M.obj.c);
      const g = M.rows.map(row => { const l = num(row.L.s, row.L.r, row.L.c); let rv = row.num; if (row.R) rv = num(row.R.s, row.R.r, row.R.c); else if (row.f) { try { const v = hf.calculateFormula(SU.toHF('=' + row.f), M.sheet.id); rv = typeof v === 'number' ? v : NaN; } catch { rv = NaN; } } return l - rv; });
      return { obj, g };
    };
  }

  /* ---------- simplex (maximise c·x, rows a·x (<=,=,>=) b, x >= 0) ---------- */
  function simplex(c, A, ops, b) {
    const m = A.length, n = c.length; const EPS = 1e-9;
    // normalise b >= 0
    A = A.map(r => r.slice()); b = b.slice(); ops = ops.slice();
    for (let i = 0; i < m; i++) if (b[i] < 0) { A[i] = A[i].map(x => -x); b[i] = -b[i]; ops[i] = ops[i] === '<=' ? '>=' : ops[i] === '>=' ? '<=' : '='; }
    let nS = 0, nA = 0; ops.forEach(o => { if (o !== '=') nS++; if (o !== '<=') nA++; });
    const W = n + nS + nA; const T = []; const basis = []; let si = n, ai = n + nS; const art = [];
    for (let i = 0; i < m; i++) { const row = new Array(W + 1).fill(0); for (let j = 0; j < n; j++) row[j] = A[i][j]; if (ops[i] === '<=') { row[si] = 1; basis.push(si++); } else { if (ops[i] === '>=') row[si++] = -1; row[ai] = 1; art.push(ai); basis.push(ai++); } row[W] = b[i]; T.push(row); }
    const pivot = (pr, pc) => { const p = T[pr][pc]; for (let j = 0; j <= W; j++) T[pr][j] /= p; for (let i = 0; i < T.length; i++) if (i !== pr) { const f = T[i][pc]; if (Math.abs(f) > EPS) for (let j = 0; j <= W; j++) T[i][j] -= f * T[pr][j]; } basis[pr] = pc; };
    const run = (cost, allowed) => { // maximise cost·x
      for (let it = 0; it < 5000; it++) {
        const z = new Array(W).fill(0); for (let j = 0; j < W; j++) { let s = -cost[j]; for (let i = 0; i < m; i++) s += (cost[basis[i]] || 0) * T[i][j]; z[j] = s; }
        let pc = -1; for (let j = 0; j < W; j++) if (allowed(j) && z[j] < -EPS) { pc = j; break; } // Bland
        if (pc < 0) return 'optimal';
        let pr = -1, best = Infinity; for (let i = 0; i < m; i++) if (T[i][pc] > EPS) { const r = T[i][W] / T[i][pc]; if (r < best - EPS || (Math.abs(r - best) <= EPS && basis[i] < basis[pr])) { best = r; pr = i; } }
        if (pr < 0) return 'unbounded'; pivot(pr, pc);
      }
      return 'limit';
    };
    if (nA) {
      const cost1 = new Array(W).fill(0); art.forEach(j => cost1[j] = -1);
      run(cost1, () => true);
      const infeas = T.reduce((s, row, i) => s + (art.includes(basis[i]) ? row[W] : 0), 0);
      if (infeas > 1e-7) return { status: 'infeasible' };
      for (let i = 0; i < m; i++) if (art.includes(basis[i])) { const j = [...Array(n + nS).keys()].find(k => Math.abs(T[i][k]) > EPS); if (j !== undefined) pivot(i, j); }
    }
    const cost = new Array(W).fill(0); for (let j = 0; j < n; j++) cost[j] = c[j];
    const st = run(cost, (j) => !art.includes(j));
    if (st === 'unbounded') return { status: 'unbounded' };
    const x = new Array(n).fill(0); for (let i = 0; i < m; i++) if (basis[i] < n) x[basis[i]] = T[i][W];
    return { status: st === 'optimal' ? 'optimal' : 'limit', x, z: x.reduce((s, v, j) => s + v * c[j], 0) };
  }
  Sol.simplex = simplex;
  function solveLP(M, f, x0) {
    const n = M.vars.length; const z0 = new Array(n).fill(0); const e0 = f(z0); const base = e0.obj; const gb = e0.g;
    const co = [], ga = M.rows.map(() => []);
    for (let j = 0; j < n; j++) { const x = z0.slice(); x[j] = 1; const e = f(x); co.push(e.obj - base); e.g.forEach((v, i) => ga[i].push(v - gb[i])); }
    // linearity check at two points
    for (const pt of [x0.map(v => (+v || 0) + 1.37), z0.map((_, j) => 2.5 + j * .31)]) { const e = f(pt); const pred = base + co.reduce((s, cj, j) => s + cj * pt[j], 0); const sc = Math.max(1, Math.abs(e.obj), Math.abs(pred)); if (!isFinite(e.obj) || Math.abs(e.obj - pred) > 1e-6 * sc) return { status: 'nonlinear' }; for (let i = 0; i < gb.length; i++) { const p = gb[i] + ga[i].reduce((s, a, j) => s + a * pt[j], 0); if (!isFinite(e.g[i]) || Math.abs(e.g[i] - p) > 1e-6 * Math.max(1, Math.abs(p))) return { status: 'nonlinear' }; } }
    if ([base, ...co, ...gb].some(v => !isFinite(v))) return { status: 'error' };
    // variables: x >= 0 directly, or split into x+ - x- when they may be negative
    const split = !M.nonneg; const N = split ? 2 * n : n; const expand = (row) => split ? [...row, ...row.map(v => -v)] : row.slice();
    const sign = M.type === 'min' ? -1 : 1; const cvec = M.type === 'value' ? new Array(N).fill(0) : expand(co.map(v => v * sign));
    const A0 = [], ops0 = [], b0 = [];
    M.rows.forEach((r, i) => { A0.push(expand(ga[i])); ops0.push(r.op); b0.push(-gb[i]); });
    if (M.type === 'value') { A0.push(expand(co)); ops0.push('='); b0.push(M.target - base); }
    for (const j of M.bins) { const row = new Array(N).fill(0); row[j] = 1; if (split) row[n + j] = -1; A0.push(row); ops0.push('<='); b0.push(1); if (split) { const r2 = new Array(N).fill(0); r2[j] = 1; r2[n + j] = -1; A0.push(r2); ops0.push('>='); b0.push(0); } }
    const val = (x) => split ? x.slice(0, n).map((v, j) => v - x[n + j]) : x;
    let best = null, nodes = 0; const ints = [...M.ints];
    const bb = (A, ops, b) => {
      if (++nodes > 3000) return; const r = simplex(cvec, A, ops, b); if (r.status === 'infeasible') return; if (r.status === 'unbounded') { if (!best) best = { status: 'unbounded' }; return; }
      if (best && best.x && r.z <= best.z + 1e-9) return;
      const x = val(r.x); const fj = ints.find(j => Math.abs(x[j] - Math.round(x[j])) > 1e-6);
      if (fj === undefined) { best = { status: 'optimal', x: x.map((v, j) => M.ints.has(j) ? Math.round(v) : +v.toPrecision(12)), z: r.z }; return; }
      const row = new Array(N).fill(0); row[fj] = 1; if (split) row[n + fj] = -1;
      bb([...A, row], [...ops, '<='], [...b, Math.floor(x[fj])]); bb([...A, row], [...ops, '>='], [...b, Math.ceil(x[fj])]);
    };
    bb(A0, ops0, b0);
    if (!best) return { status: 'infeasible' };
    return best;
  }
  /* ---------- GRG-like nonlinear: Nelder–Mead with penalties ---------- */
  function solveNL(M, f, x0) {
    const n = M.vars.length; const sign = M.type === 'min' ? 1 : -1;
    const viol = (e) => { let v = 0; M.rows.forEach((r, i) => { const g = e.g[i]; if (!isFinite(g)) v += 1e6; else if (r.op === '<=') v += Math.max(0, g) ** 2; else if (r.op === '>=') v += Math.max(0, -g) ** 2; else v += g * g; }); return v; };
    const bound = (x) => { let v = 0; x.forEach((xi, j) => { if (M.nonneg && xi < 0) v += xi * xi; if (M.bins.has(j)) v += Math.max(0, xi - 1) ** 2 + Math.max(0, -xi) ** 2; }); return v; };
    const objOf = (e) => M.type === 'value' ? (e.obj - M.target) ** 2 : sign * e.obj;
    let mu = 10; const F = (x) => { const e = f(x); if (!isFinite(e.obj)) return 1e30; return objOf(e) + mu * (viol(e) + bound(x)); };
    const nm = (start, iters) => {
      const step = start.map(v => Math.max(.5, Math.abs(v) * .25)); let S = [start.slice()]; for (let j = 0; j < n; j++) { const p = start.slice(); p[j] += step[j]; S.push(p); }
      let Fv = S.map(F);
      for (let it = 0; it < iters; it++) {
        const ord = Fv.map((v, i) => i).sort((a, b) => Fv[a] - Fv[b]); S = ord.map(i => S[i]); Fv = ord.map(i => Fv[i]);
        if (Math.abs(Fv[n] - Fv[0]) <= 1e-12 * (1 + Math.abs(Fv[0])) && it > 20) break;
        const cen = new Array(n).fill(0); for (let i = 0; i < n; i++) for (let j = 0; j < n; j++) cen[j] += S[i][j] / n;
        const at = (t) => cen.map((v, j) => v + t * (S[n][j] - v));
        const xr = at(-1), fr = F(xr);
        if (fr < Fv[0]) { const xe = at(-2), fe = F(xe); if (fe < fr) { S[n] = xe; Fv[n] = fe; } else { S[n] = xr; Fv[n] = fr; } }
        else if (fr < Fv[n - 1]) { S[n] = xr; Fv[n] = fr; }
        else { const xc = at(fr < Fv[n] ? -.5 : .5), fc = F(xc); if (fc < Math.min(fr, Fv[n])) { S[n] = xc; Fv[n] = fc; } else { for (let i = 1; i <= n; i++) { S[i] = S[i].map((v, j) => S[0][j] + .5 * (v - S[0][j])); Fv[i] = F(S[i]); } } }
      }
      const i = Fv.indexOf(Math.min(...Fv)); return S[i];
    };
    let x = x0.map(v => +v || 0); if (M.nonneg) x = x.map(v => Math.max(0, v));
    for (let k = 0; k < 7; k++) { x = nm(x, 400 + 60 * n); mu *= 10; }
    if (M.ints.size) { x = x.map((v, j) => M.ints.has(j) ? Math.round(v) : v); let best = F(x); let improved = true, passes = 0; while (improved && passes++ < 30) { improved = false; for (const j of M.ints) for (const d of [-1, 1]) { const y = x.slice(); y[j] += d; const fy = F(y); if (fy < best - 1e-12) { best = fy; x = y; improved = true; } } } }
    const e = f(x); const v = viol(e) + bound(x); const ok = v < 1e-8 * (1 + Math.abs(e.obj));
    return { status: ok ? 'optimal' : 'infeasible', x: x.map(xi => +xi.toPrecision(12)), approx: true };
  }

  /* ---------- run ---------- */
  Sol.solve = (sheet, model) => {
    const M = build(sheet, model); const hf = wb.hf; const orig = M.vars.map(v => v.s.raw(v.r, v.c));
    const x0 = M.vars.map(v => { const val = v.s.value(v.r, v.c); return typeof val === 'number' ? val : 0; });
    const objBefore = M.obj.s.value(M.obj.r, M.obj.c);
    const f = evaler(M); let res;
    try {
      if (M.method === 'simplex') { res = solveLP(M, f, x0); if (res.status === 'nonlinear') res.msg = 'The linearity conditions required by Simplex LP aren’t satisfied by this model. Try the GRG Nonlinear method.'; }
      else res = solveNL(M, f, x0);
    } finally { hf.batch(() => M.vars.forEach((v, i) => hf.setCellContents(v.s.a(v.r, v.c), [[wb._toHFContent(orig[i])]]))); }
    res.M = M; res.orig = orig; res.objBefore = objBefore;
    if (!res.msg) res.msg = res.status === 'optimal' ? (res.approx ? 'Solver converged to the current solution. All constraints are satisfied.' : 'Solver found a solution. All constraints and optimality conditions are satisfied.') : res.status === 'infeasible' ? 'Solver could not find a feasible solution.' : res.status === 'unbounded' ? 'The objective cell values do not converge (the problem is unbounded).' : 'Solver couldn’t evaluate the model — check that the objective and constraints are numbers.';
    return res;
  };
  /** write the solution into the variable cells (one undoable step) and optionally add an answer report */
  Sol.keep = (res, report) => {
    const M = res.M; wb.run('Solver', () => { const by = new Map(); M.vars.forEach((v, i) => { if (!by.has(v.s)) by.set(v.s, []); by.get(v.s).push({ r: v.r, c: v.c, v: res.x[i] }); }); for (const [s, cells] of by) wb.setContents(s, cells); });
    if (report) Sol.answerReport(res);
  };
  const label = (s, r, c) => { let lab = ''; for (let cc = c - 1; cc >= Math.max(0, c - 4); cc--) { const v = s.value(r, cc); if (typeof v === 'string' && v) { lab = v; break; } } let top = ''; for (let rr = r - 1; rr >= Math.max(0, r - 30); rr--) { const v = s.value(rr, c); if (typeof v === 'string' && v) { top = v; break; } } return [lab, top].filter(Boolean).join(' ') || ''; };
  Sol.answerReport = (res) => {
    const M = res.M; let n = 1; while (wb.sheetByName('Answer Report ' + n)) n++; const name = 'Answer Report ' + n; let ns;
    const rows = []; const B = []; const push = (arr, bold) => { if (bold) B.push(rows.length); rows.push(arr); };
    push(['Solver Answer Report'], true); push(['Worksheet: ' + M.sheet.name + ' · Report created ' + new Date().toLocaleString('en-IN')]); push(['Result: ' + res.msg]); push(['Engine: ' + (M.method === 'simplex' ? 'Simplex LP' : 'GRG Nonlinear (Nelder–Mead)')]); push([]);
    push(['Objective Cell (' + ({ max: 'Max', min: 'Min', value: 'Value of ' + M.target }[M.type]) + ')'], true); push(['Cell', 'Name', 'Original Value', 'Final Value'], true);
    const ref = (x) => SU.quoteSheet(x.s.name) + '!' + SU.addr(x.r, x.c, true, true);
    push([ref(M.obj), label(M.obj.s, M.obj.r, M.obj.c), typeof res.objBefore === 'number' ? res.objBefore : null, M.obj.s.value(M.obj.r, M.obj.c)]); push([]);
    push(['Variable Cells'], true); push(['Cell', 'Name', 'Original Value', 'Final Value', 'Integer'], true);
    M.vars.forEach((v, i) => push([ref(v), label(v.s, v.r, v.c), typeof res.orig[i] === 'number' ? res.orig[i] : null, res.x[i], M.bins.has(i) ? 'Binary' : M.ints.has(i) ? 'Integer' : 'Contin']));
    push([]); push(['Constraints'], true); push(['Cell', 'Name', 'Cell Value', 'Formula', 'Status', 'Slack'], true);
    const f = evaler(M); const e = f(res.x); M.rows.forEach((r, i) => { const g = e.g[i]; const slack = Math.abs(g) < 1e-7 ? 0 : Math.abs(g); const rhsTxt = r.R ? SU.addr(r.R.r, r.R.c, true, true) : r.f !== null ? r.f : String(r.num); push([ref(r.L), label(r.L.s, r.L.r, r.L.c), r.L.s.value(r.L.r, r.L.c), SU.addr(r.L.r, r.L.c, true, true) + r.op + rhsTxt, slack === 0 ? 'Binding' : 'Not Binding', +slack.toPrecision(10)]); });
    for (const j of M.ints) push([ref(M.vars[j]), label(M.vars[j].s, M.vars[j].r, M.vars[j].c), res.x[j], SU.addr(M.vars[j].r, M.vars[j].c, true, true) + (M.bins.has(j) ? '=binary' : '=integer'), 'Binding', 0]);
    wb.run('Answer report', () => {
      ns = wb.addSheet(name, wb.sheets.indexOf(M.sheet) + 1); const cells = []; rows.forEach((row, r) => row.forEach((v, c) => { if (v !== null && v !== undefined && v !== '') cells.push({ r, c, v }); }));
      wb.setContents(ns, cells); B.forEach(r => { for (let c = 0; c < 6; c++) if (!ns.isEmpty(r, c)) wb.setStyle(ns, r, c, { b: true, ...(r === 0 ? { sz: 14 } : {}) }); });
      wb.setProp(ns, 'colW', new Map([[0, 150], [1, 170], [2, 110], [3, 150], [4, 100], [5, 80]]));
    });
    App.renderTabs(); return ns;
  };

  /* ---------- dialogs ---------- */
  Sol.dialog = async () => {
    const s = wb.active; const m = { ...(s.solver || { obj: SU.addr(s.active.r, s.active.c, true, true), type: 'max', target: 0, vars: '', cons: [], nonneg: true, method: 'simplex' }) }; m.cons = (m.cons || []).map(c => ({ ...c }));
    const body = document.createElement('div'); body.className = 'solver-body'; let cur = -1;
    const render = () => {
      body.innerHTML = `<div class="dlg-grid" style="grid-template-columns:160px 1fr"><label for="sv-obj">Set objective</label><input id="sv-obj" value="${esc(m.obj)}" placeholder="$B$10">
        <label>To</label><div class="sv-to"><label class="check"><input type="radio" name="sv-t" value="max" ${m.type === 'max' ? 'checked' : ''}> Max</label><label class="check"><input type="radio" name="sv-t" value="min" ${m.type === 'min' ? 'checked' : ''}> Min</label><label class="check"><input type="radio" name="sv-t" value="value" ${m.type === 'value' ? 'checked' : ''}> Value of</label><input id="sv-target" value="${esc(m.target)}" style="width:90px"></div>
        <label for="sv-vars">By changing variable cells</label><input id="sv-vars" value="${esc(m.vars)}" placeholder="$B$2:$B$5"></div>
        <div class="sv-cons-head"><b>Subject to the constraints</b><span><button class="btn" data-a="add">${icon('plus', 14)} Add</button><button class="btn" data-a="edit">${icon('pencil', 14)} Change</button><button class="btn" data-a="del">${icon('trash-2', 14)} Delete</button><button class="btn" data-a="reset">${icon('rotate-ccw', 14)} Reset all</button></span></div>
        <div class="sv-cons" role="listbox">${m.cons.length ? m.cons.map((c, i) => `<div role="option" class="sv-con ${i === cur ? 'on' : ''}" data-i="${i}">${esc(c.lhs)} ${esc(c.op === 'int' ? '= integer' : c.op === 'bin' ? '= binary' : c.op + ' ' + c.rhs)}</div>`).join('') : '<div class="sv-empty">No constraints yet.</div>'}</div>
        <label class="check"><input type="checkbox" id="sv-nonneg" ${m.nonneg !== false ? 'checked' : ''}> Make unconstrained variables non-negative</label>
        <div class="dlg-grid" style="grid-template-columns:160px 1fr;margin-top:8px"><label for="sv-method">Solving method</label><select id="sv-method"><option value="simplex" ${m.method === 'simplex' ? 'selected' : ''}>Simplex LP</option><option value="grg" ${m.method === 'grg' ? 'selected' : ''}>GRG Nonlinear</option></select></div>
        <p class="dlg-note">Use Simplex LP for linear models (fast and exact, supports integer and binary variables). Use GRG Nonlinear for smooth nonlinear models.</p>`;
    };
    const read = () => { const q = (x) => body.querySelector(x); m.obj = q('#sv-obj').value.trim(); m.type = (body.querySelector('[name="sv-t"]:checked') || {}).value || 'max'; m.target = q('#sv-target').value; m.vars = q('#sv-vars').value.trim(); m.nonneg = q('#sv-nonneg').checked; m.method = q('#sv-method').value; };
    body.addEventListener('click', async (e) => {
      const it = e.target.closest('.sv-con'); if (it) { read(); cur = +it.dataset.i; render(); return; }
      const b = e.target.closest('[data-a]'); if (!b) return; read(); const a = b.dataset.a;
      if (a === 'add' || a === 'edit') { if (a === 'edit' && cur < 0) { BTS.toast('Select a constraint first.', { error: true }); return; } const c = await Sol.constraintDialog(a === 'edit' ? m.cons[cur] : { lhs: SU.absRangeStr(A.eff(s.sel)), op: '<=', rhs: '' }); if (c) { if (a === 'edit') m.cons[cur] = c; else m.cons.push(c); } }
      if (a === 'del' && cur >= 0) { m.cons.splice(cur, 1); cur = -1; }
      if (a === 'reset') { m.cons = []; m.vars = ''; cur = -1; }
      render();
    });
    render();
    const ok = await BTS.dialog({ title: 'Solver Parameters', width: 620, body, buttons: [{ label: 'Close', value: 'close' }, { label: 'Solve', primary: true, value: 'solve' }] });
    read(); s.solver = { ...m }; BTS.markDirty();
    if (ok !== 'solve') return;
    let res; try { res = Sol.solve(s, m); } catch (er) { BTS.toast(er.message || String(er), { error: true, ms: 5000 }); return; }
    if (res.status !== 'optimal') { await BTS.dialog({ title: 'Solver Results', width: 460, body: `<p style="line-height:1.5;margin:4px 0;max-width:420px">${esc(res.msg)}</p>`, buttons: [{ label: 'OK', primary: true, value: true }] }); return; }
    const preview = res.M.vars.slice(0, 8).map((v, i) => `<tr><td>${SU.addr(v.r, v.c)}</td><td class="num">${esc(SU.generalNum(res.x[i]))}</td></tr>`).join('');
    const r2 = await BTS.dialog({ title: 'Solver Results', width: 480, body: `<p style="line-height:1.5;margin:4px 0">${esc(res.msg)}</p><table class="sv-res">${preview}${res.M.vars.length > 8 ? `<tr><td colspan="2">…and ${res.M.vars.length - 8} more</td></tr>` : ''}</table>
      <label class="check"><input type="radio" name="sv-k" value="keep" checked> Keep Solver solution</label><label class="check"><input type="radio" name="sv-k" value="restore"> Restore original values</label><label class="check" style="margin-top:8px"><input type="checkbox" id="sv-rep" checked> Create an Answer Report sheet</label>`,
      buttons: [{ label: 'Cancel', value: null }, { label: 'OK', primary: true, value: (r) => ({ keep: r.querySelector('[name="sv-k"]:checked').value === 'keep', report: r.querySelector('#sv-rep').checked }) }] });
    if (!r2) return;
    if (r2.keep) Sol.keep(res, r2.report); else if (r2.report) Sol.answerReport(res);
    Grid.render();
  };
  Sol.constraintDialog = (c) => BTS.dialog({ title: 'Constraint', width: 520, body: `<div class="sv-cdlg"><div class="field"><label for="sc-l">Cell reference</label><input id="sc-l" value="${esc(c.lhs)}"></div><div class="field"><label for="sc-op">&nbsp;</label><select id="sc-op">${OPS.map(([k, l]) => `<option value="${k}" ${c.op === k ? 'selected' : ''}>${l}</option>`).join('')}</select></div><div class="field"><label for="sc-r">Constraint</label><input id="sc-r" value="${esc(c.rhs ?? '')}" placeholder="10 or $C$2"></div></div>`,
    buttons: [{ label: 'Cancel', value: null }, { label: 'OK', primary: true, value: (r) => { const op = r.querySelector('#sc-op').value; const lhs = r.querySelector('#sc-l').value.trim(); const rhs = r.querySelector('#sc-r').value.trim(); if (!lhs || (!rhs && op !== 'int' && op !== 'bin')) { BTS.toast('Enter both the cell reference and the constraint.', { error: true }); return null; } return { lhs, op, rhs: op === 'int' ? 'integer' : op === 'bin' ? 'binary' : rhs }; } }] });
})();

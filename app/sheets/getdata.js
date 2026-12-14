/* BTS Sheets — Get Data (Data ▸ Get Data): import CSV / TXT / JSON / XML / another workbook with a preview,
 * column type detection and a few Power Query-style steps (remove columns, filter rows, split a column, change type,
 * rename). The result is loaded as a table and the query is kept with the workbook (wb.queries, BTS metadata) so
 * Data ▸ Refresh All can load the source again. On the desktop the file is re-read from its path; small text sources
 * are also embedded so refresh works on other computers. */
(function () {
  const GD = window.GetData = {};
  let wb;
  const esc = SU.esc;
  GD.init = (w) => { wb = w; wb.queries = wb.queries || []; };
  const KINDS = { csv: 'Text/CSV', json: 'JSON', xml: 'XML', book: 'Workbook' };
  const ACCEPT = { csv: '.csv,.tsv,.txt,.prn', json: '.json', xml: '.xml', book: '.xlsx,.xlsm,.xls,.ods,.csv' };

  /* ---------- reading sources ---------- */
  function pick(accept) {
    return new Promise(resolve => {
      const inp = document.createElement('input'); inp.type = 'file'; inp.accept = accept;
      inp.onchange = async () => { const f = inp.files[0]; if (!f) return resolve(null); let path = ''; try { path = window.bts && bts.pathFor ? bts.pathFor(f) : ''; } catch { } resolve({ name: f.name, path, data: new Uint8Array(await f.arrayBuffer()) }); };
      inp.click();
    });
  }
  const b64 = (u8) => { let s = ''; for (let i = 0; i < u8.length; i += 0x8000) s += String.fromCharCode.apply(null, u8.subarray(i, i + 0x8000)); return btoa(s); };
  const unb64 = (t) => { const b = atob(t); const a = new Uint8Array(b.length); for (let i = 0; i < b.length; i++) a[i] = b.charCodeAt(i); return a; };
  function detectDelim(text) { const line = text.split(/\r?\n/).slice(0, 5).join('\n'); let best = ',', n = -1; for (const d of [',', '\t', ';', '|']) { const k = line.split(d).length; if (k > n) { n = k; best = d; } } return best; }
  /** parse the source into a grid of raw cells (rows[0] may be the header row) */
  GD.parse = (q, data) => {
    const opts = q.opts || {};
    if (q.kind === 'csv') { const text = IO.decodeText(data); const d = opts.delim || detectDelim(text); opts.delim = d; return { rows: SU.parseDelimited(text, d), headerless: false }; }
    if (q.kind === 'json') {
      const j = JSON.parse(IO.decodeText(data)); let arr = Array.isArray(j) ? j : null;
      if (!arr && j && typeof j === 'object') { const k = Object.keys(j).find(x => Array.isArray(j[x])); arr = k ? j[k] : [j]; }
      arr = arr || [];
      if (arr.every(Array.isArray)) return { rows: arr.map(r => r.map(cell)), headerless: false };
      const flat = arr.map(o => flatten(o)); const cols = []; flat.forEach(o => Object.keys(o).forEach(k => { if (!cols.includes(k)) cols.push(k); }));
      return { rows: [cols, ...flat.map(o => cols.map(k => o[k] === undefined ? null : o[k]))], keyed: true };
    }
    if (q.kind === 'xml') {
      const doc = new DOMParser().parseFromString(IO.decodeText(data), 'application/xml'); if (doc.querySelector('parsererror')) throw new Error('This XML file can’t be read.');
      // the repeating record element: the tag that appears most often among siblings
      const count = new Map(); doc.querySelectorAll('*').forEach(el => { if (!el.parentElement) return; const k = el.parentElement.tagName + '>' + el.tagName; count.set(k, (count.get(k) || 0) + 1); });
      let rec = null, n = 0; for (const [k, v] of count) { if (v > n) { n = v; rec = k; } }
      if (!rec) return { rows: [], keyed: true }; const [pt, tag] = rec.split('>');
      const items = [...doc.getElementsByTagName(tag)].filter(el => el.parentElement && el.parentElement.tagName === pt);
      const objs = items.map(el => { const o = {}; for (const a of el.attributes) o['@' + a.name] = a.value; const kids = [...el.children]; if (!kids.length) o[tag] = el.textContent.trim(); kids.forEach(k => { if (!k.children.length) o[k.tagName] = k.textContent.trim(); else for (const g of k.children) o[k.tagName + '.' + g.tagName] = g.textContent.trim(); }); return o; });
      const cols = []; objs.forEach(o => Object.keys(o).forEach(k => { if (!cols.includes(k)) cols.push(k); }));
      return { rows: [cols, ...objs.map(o => cols.map(k => o[k] === undefined ? null : o[k]))], keyed: true };
    }
    // workbook
    const X = XLSX.read(data, { type: 'array', cellDates: false, cellNF: true }); const sheets = X.SheetNames.filter(n => n !== '_btsmeta');
    const name = opts.sheet && sheets.includes(opts.sheet) ? opts.sheet : sheets[0]; opts.sheet = name; q.sheetNames = sheets;
    const rows = XLSX.utils.sheet_to_json(X.Sheets[name], { header: 1, raw: true, defval: null, blankrows: false });
    return { rows: rows.map(r => r.map(v => v === undefined ? null : v)), headerless: false };
  };
  const cell = (v) => v === null || v === undefined ? null : typeof v === 'object' ? JSON.stringify(v) : v;
  function flatten(o, pre = '', out = {}) { if (o === null || typeof o !== 'object' || Array.isArray(o)) { out[pre || 'Value'] = cell(o); return out; } for (const k of Object.keys(o)) { const v = o[k]; if (v && typeof v === 'object' && !Array.isArray(v) && pre.split('.').length < 3) flatten(v, pre ? pre + '.' + k : k, out); else out[pre ? pre + '.' + k : k] = cell(v); } return out; }

  /* ---------- types ---------- */
  const TYPES = { auto: 'Auto-detect', text: 'Text', number: 'Number', date: 'Date', bool: 'True/False' };
  function detect(vals) {
    let n = 0, num = 0, date = 0, bool = 0;
    for (const v of vals) { if (v === null || v === '') continue; n++; if (typeof v === 'number') { num++; continue; } if (typeof v === 'boolean') { bool++; continue; } const t = String(v).trim(); if (/^(true|false)$/i.test(t)) bool++; else { const p = SU.parseInput(t); if (typeof p.value === 'number') { if (p.nf && SU.isDateFormat(p.nf)) date++; else num++; } } if (n > 300) break; }
    if (!n) return 'text'; if (num === n) return 'number'; if (date === n || date + num === n && date > 0) return 'date'; if (bool === n) return 'bool'; return 'text';
  }
  function convert(v, type) {
    if (v === null || v === undefined || v === '') return { v: null };
    if (type === 'text') return { v: String(v) };
    if (type === 'bool') { const t = String(v).trim().toLowerCase(); return t === 'true' || v === true || t === '1' || t === 'yes' ? { v: true } : t === 'false' || v === false || t === '0' || t === 'no' ? { v: false } : { v: String(v) }; }
    if (typeof v === 'number') return type === 'date' ? { v, nf: 'dd/mm/yyyy' } : { v };
    const p = SU.parseInput(String(v).trim());
    if (typeof p.value === 'number') { if (type === 'date' && !(p.nf && SU.isDateFormat(p.nf))) return { v: p.value, nf: 'dd/mm/yyyy' }; return { v: p.value, nf: p.nf }; }
    return { v: String(v) };
  }
  /* ---------- steps ---------- */
  GD.STEP_LABEL = (st) => ({ remove: `Removed column “${st.col}”`, rename: `Renamed “${st.col}” to “${st.to}”`, type: `Changed type of “${st.col}” to ${TYPES[st.type]}`, filter: `Filtered “${st.col}” ${st.op} ${st.v ?? ''}`.trim(), split: `Split “${st.col}” by “${st.delim === '\t' ? 'Tab' : st.delim}”`, blank: 'Removed blank rows', dedupe: 'Removed duplicate rows' }[st.op === undefined ? st.kind : st.kind] || st.kind);
  function uniqueHeaders(h) { const seen = new Set(); return h.map((x, i) => { let t = String(x ?? '').trim() || 'Column' + (i + 1); const b = t; let k = 2; while (seen.has(t.toLowerCase())) t = b + '_' + k++; seen.add(t.toLowerCase()); return t; }); }
  /** apply header option + steps: returns {headers, rows, types} */
  GD.transform = (parsed, q) => {
    let rows = parsed.rows.map(r => r.slice()); const W = Math.max(0, ...rows.map(r => r.length)); rows.forEach(r => { while (r.length < W) r.push(null); });
    let headers; const head = parsed.keyed || (q.opts || {}).header !== false;
    if (head && rows.length) headers = uniqueHeaders(rows.shift()); else headers = uniqueHeaders(Array.from({ length: W }, (_, i) => 'Column' + (i + 1)));
    let types = headers.map(() => 'auto');
    const ci = (n) => headers.findIndex(h => h.toLowerCase() === String(n).toLowerCase());
    for (const st of q.steps || []) {
      const i = st.col !== undefined ? ci(st.col) : -1; if (st.col !== undefined && i < 0) continue;
      if (st.kind === 'remove') { headers.splice(i, 1); types.splice(i, 1); rows.forEach(r => r.splice(i, 1)); }
      else if (st.kind === 'rename') { headers[i] = st.to; headers = uniqueHeaders(headers); }
      else if (st.kind === 'type') types[i] = st.type;
      else if (st.kind === 'split') {
        const parts = rows.map(r => r[i] === null ? [null] : String(r[i]).split(st.delim)); const k = Math.min(20, Math.max(1, ...parts.map(p => p.length)));
        const nh = Array.from({ length: k }, (_, j) => headers[i] + '.' + (j + 1)); headers.splice(i, 1, ...nh); types.splice(i, 1, ...nh.map(() => 'auto'));
        rows = rows.map((r, ri) => { const p = parts[ri]; const add = Array.from({ length: k }, (_, j) => p[j] === undefined ? null : p[j]); return [...r.slice(0, i), ...add, ...r.slice(i + 1)]; }); headers = uniqueHeaders(headers);
      }
      else if (st.kind === 'filter') { const t0 = types[i] === 'auto' ? detect(rows.map(r => r[i])) : types[i]; rows = rows.filter(r => match(convert(r[i], t0).v, st)); }
      else if (st.kind === 'blank') rows = rows.filter(r => r.some(v => v !== null && v !== ''));
      else if (st.kind === 'dedupe') { const seen = new Set(); rows = rows.filter(r => { const k = JSON.stringify(r); if (seen.has(k)) return false; seen.add(k); return true; }); }
    }
    types = types.map((t, i) => t === 'auto' ? detect(rows.map(r => r[i])) : t);
    return { headers, rows, types };
  };
  function match(v, st) {
    const s = v === null ? '' : String(v).toLowerCase(), q = String(st.v ?? '').toLowerCase(); const n = typeof v === 'number' ? v : null; const qn = +st.v;
    switch (st.op) { case 'equals': return n !== null && !isNaN(qn) && st.v !== '' ? n === qn : s === q; case 'not equal': return n !== null && !isNaN(qn) ? n !== qn : s !== q; case 'contains': return s.includes(q); case 'does not contain': return !s.includes(q); case 'begins with': return s.startsWith(q); case 'greater than': return n !== null && n > qn; case 'less than': return n !== null && n < qn; case 'is not blank': return s !== ''; case 'is blank': return s === ''; }
    return true;
  }
  GD.cells = (t) => t.rows.map(r => r.map((v, i) => convert(v, t.types[i])));

  /* ---------- source bytes ---------- */
  async function sourceBytes(q) {
    if (q.path && window.bts && bts.readFile) { try { const f = await bts.readFile(q.path); if (f && f.data) return f.data; } catch { } }
    if (q.embed) return unb64(q.embed);
    throw new Error('The source file “' + q.file + '” can’t be found.' + (q.path ? ' It was at ' + q.path + '.' : ''));
  }

  /* ---------- editor ---------- */
  GD.start = async (kind) => {
    const f = await pick(ACCEPT[kind] || '*'); if (!f) return;
    const ext = BTS.extOf(f.name); if (kind === 'book' && ext === 'csv') kind = 'csv';
    const q = { id: 'q' + Date.now().toString(36), name: f.name.replace(/\.[^.]+$/, '').replace(/[^A-Za-z0-9_]/g, '_').replace(/^(\d)/, '_$1').slice(0, 28) || 'Query', kind, file: f.name, path: f.path || '', steps: [], opts: { header: true } };
    if (f.data.length <= 2e6) q.embed = b64(f.data);
    return GD.editor(q, f.data);
  };
  GD.editor = async (q, data, existing) => {
    let parsed; try { parsed = GD.parse(q, data); } catch (e) { BTS.toast('Couldn’t read the file: ' + (e.message || e), { error: true, ms: 5000 }); return; }
    const body = document.createElement('div'); body.className = 'gd-body'; let t;
    const render = () => {
      try { if (q.kind === 'book' || q.kind === 'csv') parsed = GD.parse(q, data); t = GD.transform(parsed, q); } catch (e) { body.innerHTML = `<p class="dlg-note">${esc(e.message || e)}</p>`; return; }
      const show = t.rows.slice(0, 60);
      body.innerHTML = `<div class="gd-top"><span class="gd-src">${icon('file-input', 16)} <b>${esc(q.file)}</b> · ${KINDS[q.kind]}</span>
        ${q.kind === 'book' ? `<label>Sheet <select id="gd-sheet" class="rsel">${(q.sheetNames || []).map(n => `<option ${n === q.opts.sheet ? 'selected' : ''}>${esc(n)}</option>`).join('')}</select></label>` : ''}
        ${q.kind === 'csv' ? `<label>Delimiter <select id="gd-delim" class="rsel">${[[',', 'Comma'], ['\t', 'Tab'], [';', 'Semicolon'], ['|', 'Pipe']].map(([d, l]) => `<option value="${d === '\t' ? 'tab' : esc(d)}" ${q.opts.delim === d ? 'selected' : ''}>${l}</option>`).join('')}</select></label>` : ''}
        ${parsed.keyed ? '' : `<label class="check"><input type="checkbox" id="gd-head" ${q.opts.header !== false ? 'checked' : ''}> First row has headers</label>`}
        <label>Name <input id="gd-name" class="rinput" value="${esc(q.name)}" style="width:130px"></label></div>
        <div class="gd-main"><div class="gd-grid"><table><thead><tr>${t.headers.map((h, i) => `<th data-c="${i}" tabindex="0" title="Click for column options"><span class="gd-type">${{ text: 'ABC', number: '1.2', date: '📅', bool: '✓✗' }[t.types[i]] || 'ABC'}</span>${esc(h)} ▾</th>`).join('')}</tr></thead>
          <tbody>${show.map(r => `<tr>${r.map((v, i) => `<td class="${t.types[i] === 'number' ? 'num' : ''}">${esc(v === null ? '' : convertShow(v, t.types[i]))}</td>`).join('')}</tr>`).join('')}</tbody></table></div>
          <div class="gd-steps"><b>Applied steps</b>${(q.steps || []).length ? q.steps.map((st, i) => `<div class="gd-step">${esc(GD.STEP_LABEL(st))}<button class="rb" data-del="${i}" title="Remove this step">${icon('x', 13)}</button></div>`).join('') : '<p>Click a column heading to remove, filter, split, rename or change its type.</p>'}
          <div class="gd-tools"><button class="btn" data-a="blank">Remove blank rows</button><button class="btn" data-a="dedupe">Remove duplicates</button></div></div></div>
        <p class="dlg-note">${t.rows.length} row${t.rows.length === 1 ? '' : 's'} × ${t.headers.length} column${t.headers.length === 1 ? '' : 's'}${t.rows.length > 60 ? ' · showing the first 60' : ''}. Data is loaded as a table; Data ▸ Refresh All loads the file again with these steps.</p>
        ${existing ? '' : `<div class="gd-load"><b>Load to</b> <label class="check"><input type="radio" name="gd-to" value="new" checked> New sheet</label><label class="check"><input type="radio" name="gd-to" value="here"> This sheet at <input id="gd-at" class="rinput" value="${SU.addr(wb.active.active.r, wb.active.active.c)}" style="width:70px"></label></div>`}`;
    };
    const convertShow = (v, type) => { const c = convert(v, type); return c.v === null ? '' : SU.format(c.v, c.nf).text; };
    body.addEventListener('change', (e) => { if (e.target.id === 'gd-sheet') { q.opts.sheet = e.target.value; render(); } if (e.target.id === 'gd-delim') { q.opts.delim = e.target.value === 'tab' ? '\t' : e.target.value; render(); } if (e.target.id === 'gd-head') { q.opts.header = e.target.checked; render(); } if (e.target.id === 'gd-name') q.name = e.target.value.trim() || q.name; });
    body.addEventListener('click', async (e) => {
      const d = e.target.closest('[data-del]'); if (d) { q.steps.splice(+d.dataset.del, 1); render(); return; }
      const a = e.target.closest('[data-a]'); if (a) { q.steps.push({ kind: a.dataset.a }); render(); return; }
      const th = e.target.closest('th[data-c]'); if (!th) return; const col = t.headers[+th.dataset.c];
      BTS.menu(th, [{ head: col }, ...Object.entries(TYPES).map(([k, l]) => ({ label: 'Type: ' + l, checked: t.types[+th.dataset.c] === k && k !== 'auto', action: () => { q.steps.push({ kind: 'type', col, type: k }); render(); } })), { sep: true },
        { label: 'Rename…', icon: 'pencil', action: async () => { const v = await BTS.prompt('Rename column', 'New name', col); if (v && v.trim()) { q.steps.push({ kind: 'rename', col, to: v.trim() }); render(); } } },
        { label: 'Filter rows…', icon: 'funnel', action: async () => { const r = await BTS.dialog({ title: 'Filter rows', width: 420, body: `<div class="dlg-grid"><label>Keep rows where “${esc(col)}”</label><select id="gf-op">${['equals', 'not equal', 'contains', 'does not contain', 'begins with', 'greater than', 'less than', 'is not blank', 'is blank'].map(o => `<option>${o}</option>`).join('')}</select><label>Value</label><input id="gf-v"></div>`, buttons: [{ label: 'Cancel', value: null }, { label: 'OK', primary: true, value: (rr) => ({ op: rr.querySelector('#gf-op').value, v: rr.querySelector('#gf-v').value }) }] }); if (r) { q.steps.push({ kind: 'filter', col, ...r }); render(); } } },
        { label: 'Split column…', icon: 'columns-3', action: async () => { const v = await BTS.prompt('Split column by delimiter', 'Delimiter (e.g. , or - or space)', ','); if (v !== null && v !== '') { q.steps.push({ kind: 'split', col, delim: v === 'space' ? ' ' : v }); render(); } } },
        { label: 'Remove column', icon: 'trash-2', action: () => { q.steps.push({ kind: 'remove', col }); render(); } }]);
    });
    render();
    const res = await BTS.dialog({ title: existing ? 'Edit query' : 'Get Data — ' + KINDS[q.kind], width: 940, body, buttons: [{ label: 'Cancel', value: null }, { label: existing ? 'Save & refresh' : 'Load', primary: true, value: (r) => ({ to: (r.querySelector('[name="gd-to"]:checked') || {}).value, at: (r.querySelector('#gd-at') || {}).value }) }] });
    if (!res) return;
    if (existing) { Object.assign(existing, q); return GD.refresh(existing); }
    return GD.load(q, data, res);
  };
  /** write the query result as a table; returns the query */
  GD.load = (q, data, where = { to: 'new' }) => {
    const t = GD.transform(GD.parse(q, data), q); let s = wb.active, r0 = 0, c0 = 0;
    if (where.to === 'here') { const p = SU.parseAddr(String(where.at || 'A1')); if (p) { r0 = p.r; c0 = p.c; } }
    wb.run('Get data', () => {
      if (where.to !== 'here') { s = wb.addSheet(wb.uniqueName(q.name.slice(0, 28) || 'Query'), wb.sheets.length); }
      writeTable(s, t, r0, c0, q);
    });
    App.renderTabs(); App.switchSheet(wb.sheets.indexOf(s)); Grid.select(r0, c0);
    BTS.toast(`Loaded ${t.rows.length} rows from ${q.file}`); return q;
  };
  function writeTable(s, t, r0, c0, q) {
    const cells = t.headers.map((h, i) => ({ r: r0, c: c0 + i, v: h })); const conv = GD.cells(t);
    conv.forEach((row, ri) => row.forEach((x, i) => { if (x.v !== null) cells.push({ r: r0 + 1 + ri, c: c0 + i, v: x.v }); }));
    wb.setContents(s, cells);
    conv.forEach((row, ri) => row.forEach((x, i) => { const st = s.style(r0 + 1 + ri, c0 + i); if (x.nf || st.nf) wb.setStyle(s, r0 + 1 + ri, c0 + i, SU.mergeStyle(st, { nf: x.nf })); }));
    const range = { r0, c0, r1: r0 + Math.max(1, t.rows.length), c1: c0 + Math.max(0, t.headers.length - 1) };
    const old = s.tables.find(x => x.name === q.tableName);
    if (old) wb.setProp(s, 'tables', s.tables.map(x => x === old ? { ...x, range } : x));
    else { let n = q.name.replace(/[^A-Za-z0-9_]/g, '_'); if (!/^[A-Za-z_]/.test(n)) n = 'T_' + n; let k = 1, nm = n; while (wb.sheets.some(sh => sh.tables.some(x => x.name.toLowerCase() === nm.toLowerCase()))) nm = n + '_' + ++k; const tb = { id: 't' + Date.now().toString(36) + Math.random().toString(36).slice(2, 4), name: nm, range, styleId: 'Medium 2', header: true, banded: true, bandedCols: false, firstCol: false, lastCol: false, total: false, filterBtn: true, totals: {} }; wb.setProp(s, 'tables', [...s.tables, tb]); q.tableName = nm; }
    const cw = new Map(s.colW); t.headers.forEach((h, i) => { let w = Grid.measure(Grid.fontStr({ b: true }, 1), h) + 30; for (const row of conv.slice(0, 200)) { const x = row[i]; if (x.v !== null) w = Math.max(w, Grid.measure(Grid.fontStr({}, 1), SU.format(x.v, x.nf).text) + 12); } cw.set(c0 + i, Math.min(360, Math.max(SU.DEF_W, Math.ceil(w)))); }); wb.setProp(s, 'colW', cw);
    q.dest = { sheet: s.name, r: r0, c: c0 }; q.rows = t.rows.length; q.time = Date.now();
    const list = wb.queries.filter(x => x.id !== q.id); wb.setProp(wb, 'queries', [...list, { ...q }]);
  }
  GD.refresh = async (q) => {
    let data; try { data = await sourceBytes(q); } catch (e) { BTS.toast(e.message, { error: true, ms: 5000 }); return false; }
    const s = wb.sheetByName(q.dest.sheet); if (!s) { BTS.toast('The sheet for query “' + q.name + '” was deleted.', { error: true }); return false; }
    let t; try { t = GD.transform(GD.parse(q, data), q); } catch (e) { BTS.toast('Couldn’t refresh “' + q.name + '”: ' + (e.message || e), { error: true }); return false; }
    wb.run('Refresh query', () => {
      const tb = s.tables.find(x => x.name === q.tableName); const g = tb ? tb.range : { r0: q.dest.r, c0: q.dest.c, r1: q.dest.r + (q.rows || 0), c1: q.dest.c + 50 };
      const clear = []; for (let r = g.r0; r <= g.r1; r++) for (let c = g.c0; c <= g.c1; c++) if (!s.isEmpty(r, c)) clear.push({ r, c, v: null }); wb.setContents(s, clear);
      if (data.length <= 2e6 && q.kind !== 'book') q.embed = b64(data);
      writeTable(s, t, q.dest.r, q.dest.c, q);
      if (s.filter && tb && s.filter.tableId === tb.id) wb.setProp(s, 'filter', { ...s.filter, range: s.tables.find(x => x.name === q.tableName).range });
    });
    Grid.updateSpacer(); Grid.render(); return true;
  };
  GD.refreshAll = async (silent) => { let n = 0; for (const q of [...wb.queries]) if (await GD.refresh(q)) n++; if (!silent && n) BTS.toast(`Refreshed ${n} quer${n === 1 ? 'y' : 'ies'}`); return n; };
  GD.manager = async () => {
    const body = document.createElement('div');
    const render = () => { body.innerHTML = wb.queries.length ? `<div class="gd-qlist">${wb.queries.map((q, i) => `<div class="gd-q"><div><b>${esc(q.name)}</b><small>${esc(q.file)} · ${KINDS[q.kind]} · ${q.rows ?? '?'} rows → ${esc(q.dest ? q.dest.sheet + '!' + SU.addr(q.dest.r, q.dest.c) : '')}${q.time ? ' · refreshed ' + esc(new Date(q.time).toLocaleString('en-IN', { day: 'numeric', month: 'short', hour: 'numeric', minute: '2-digit' })) : ''}</small></div><span><button class="btn" data-a="ref" data-i="${i}">${icon('refresh-cw', 14)} Refresh</button><button class="btn" data-a="edit" data-i="${i}">${icon('pencil', 14)} Edit</button><button class="btn" data-a="del" data-i="${i}" title="Delete the query (the data stays)">${icon('trash-2', 14)}</button></span></div>`).join('')}</div>` : '<p class="dlg-note">This workbook has no queries. Use Data ▸ Get Data to import a file.</p>'; };
    body.addEventListener('click', async (e) => { const b = e.target.closest('[data-a]'); if (!b) return; const q = wb.queries[+b.dataset.i]; if (b.dataset.a === 'ref') { if (await GD.refresh(q)) BTS.toast('Refreshed ' + q.name); } if (b.dataset.a === 'del') wb.run('Delete query', () => wb.setProp(wb, 'queries', wb.queries.filter(x => x !== q))); if (b.dataset.a === 'edit') { BTS.closeDialog && BTS.closeDialog(); let data; try { data = await sourceBytes(q); } catch (er) { BTS.toast(er.message, { error: true }); return; } const copy = JSON.parse(JSON.stringify(q)); return GD.editor(copy, data, q); } render(); });
    render(); await BTS.dialog({ title: 'Queries & Connections', width: 640, body, buttons: [{ label: 'Close', primary: true, value: true }] });
  };
})();

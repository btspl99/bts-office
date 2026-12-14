/* BTS Docs 1.4 — Mailings ▸ Envelopes and Labels.
 * Envelopes: DL, C5, C6, #10 with a delivery and a return address (one per recipient with mail merge).
 * Labels: common A4 sheets (2…65 per sheet) or a custom sheet; a full page of the same label, one label per
 * recipient from the mail-merge list, or a single label at a chosen position. Output: print, PDF, a new .docx
 * (opens in a new window) or this window. Label sheets are tables with exact row heights, so Word keeps them aligned. */
(function () {
  const D = window.Docs; const { $, $$ } = D; const esc = BTS.esc;
  const C = D.cmds = D.cmds || {};
  const MM = 1 / 25.4;
  // envelope paper sizes (portrait numbers; envelopes are used landscape)
  Object.assign(D.PAPER, {
    DL: { w: 110 * MM, h: 220 * MM, label: 'Envelope DL', note: '11 cm × 22 cm', env: true },
    C5: { w: 162 * MM, h: 229 * MM, label: 'Envelope C5', note: '16.2 cm × 22.9 cm', env: true },
    C6: { w: 114 * MM, h: 162 * MM, label: 'Envelope C6', note: '11.4 cm × 16.2 cm', env: true },
    Env10: { w: 4.125, h: 9.5, label: 'Envelope #10', note: '4⅛ in × 9½ in (US)', env: true },
  });
  const ENVS = ['DL', 'C5', 'C6', 'Env10'];
  // label sheets in mm: cols, rows, label w/h, top margin, left margin, horizontal / vertical pitch
  const SHEETS = [
    { id: 'a4-2', name: '2 per sheet — 199.6 × 143.5 mm', ex: 'L7168', cols: 1, rows: 2, w: 199.6, h: 143.5, top: 5, left: 5.2, hp: 199.6, vp: 143.5 },
    { id: 'a4-4', name: '4 per sheet — 99.1 × 139 mm', ex: 'L7169', cols: 2, rows: 2, w: 99.1, h: 139, top: 9.5, left: 4.6, hp: 101.6, vp: 139 },
    { id: 'a4-8', name: '8 per sheet — 99.1 × 67.7 mm', ex: 'L7165', cols: 2, rows: 4, w: 99.1, h: 67.7, top: 13.1, left: 4.6, hp: 101.6, vp: 67.7 },
    { id: 'a4-12', name: '12 per sheet — 63.5 × 72 mm', ex: 'L7164', cols: 3, rows: 4, w: 63.5, h: 72, top: 4.5, left: 7.2, hp: 66, vp: 72 },
    { id: 'a4-14', name: '14 per sheet — 99.1 × 38.1 mm', ex: 'L7163', cols: 2, rows: 7, w: 99.1, h: 38.1, top: 15.1, left: 4.6, hp: 101.6, vp: 38.1 },
    { id: 'a4-16', name: '16 per sheet — 99.1 × 33.9 mm', ex: 'L7162', cols: 2, rows: 8, w: 99.1, h: 33.9, top: 12.9, left: 4.6, hp: 101.6, vp: 33.9 },
    { id: 'a4-21', name: '21 per sheet — 63.5 × 38.1 mm', ex: 'L7160', cols: 3, rows: 7, w: 63.5, h: 38.1, top: 15.1, left: 7.2, hp: 66, vp: 38.1 },
    { id: 'a4-24', name: '24 per sheet — 63.5 × 33.9 mm', ex: 'L7159', cols: 3, rows: 8, w: 63.5, h: 33.9, top: 12.9, left: 7.2, hp: 66, vp: 33.9 },
    { id: 'a4-65', name: '65 per sheet — 38.1 × 21.2 mm', ex: 'L7651', cols: 5, rows: 13, w: 38.1, h: 21.2, top: 10.7, left: 4.7, hp: 40.6, vp: 21.2 },
  ];
  D.LABEL_SHEETS = SHEETS;
  const ls = { get: (k, d) => { try { return JSON.parse(localStorage.getItem(k)) ?? d; } catch { return d; } }, set: (k, v) => { try { localStorage.setItem(k, JSON.stringify(v)); } catch { } } };

  /* ---------- merge helpers ---------- */
  const recipients = () => (D.mmIncluded ? D.mmIncluded() : []).map(([, i]) => D.mmRecord(i));
  const fill = (tpl, rec) => !rec ? tpl : tpl.replace(/«([^«»\n]{1,60})»|\{\{\s*([^{}]+?)\s*\}\}/g, (m, a, b) => D.mmValueFor(rec, a || b));
  const linesHTML = (text, size, align) => { const L = String(text).replace(/\r/g, '').split('\n'); while (L.length > 1 && !L[L.length - 1].trim()) L.pop(); return L.map(l => `<p class="nospace" style="${size ? 'font-size:' + size + 'pt;' : ''}${align && align !== 'left' ? 'text-align:' + align + ';' : ''}">${l.trim() ? esc(l) : '<br>'}</p>`).join(''); };
  const fieldPicker = (target) => D.mm && D.mm.cols.length ? `<select class="rsel env-field" data-target="${target}" title="Insert a column from the recipient list"><option value="">Insert field…</option>${D.mm.cols.map(c => `<option>${esc(c)}</option>`).join('')}</select>` : '';
  function wireFieldPickers(root) { root.addEventListener('change', e => { const s = e.target.closest('.env-field'); if (!s || !s.value) return; const ta = $('#' + s.dataset.target, root); const p = ta.selectionStart ?? ta.value.length; ta.value = ta.value.slice(0, p) + '«' + s.value + '»' + ta.value.slice(ta.selectionEnd ?? p); s.value = ''; ta.focus(); ta.dispatchEvent(new Event('input', { bubbles: true })); }); }

  /* ---------- build content ---------- */
  D.envelopeHTML = (o, rec) => {
    const P = D.PAPER[o.size] || D.PAPER.DL; const W = P.h, H = P.w; // landscape
    const ret = o.omitReturn ? '' : fill(o.ret || '', rec); const del = fill(o.del || '', rec);
    const retLines = ret ? ret.split('\n').length : 0; const lineIn = (o.font || 12) * 1.2 / 72;
    const top = Math.max(0.15, H * 0.42 - 0.4 - retLines * lineIn * 0.85); const left = Math.max(0.2, W * 0.4 - 0.5);
    const dl = String(del || ' ').replace(/\r/g, '').split('\n'); while (dl.length > 1 && !dl[dl.length - 1].trim()) dl.pop();
    const delP = dl.map((l, i) => `<p style="margin:${i ? 0 : top.toFixed(2) + 'in'} 0 0 ${left.toFixed(2)}in;line-height:1.15;font-size:${o.font || 12}pt">${l.trim() ? esc(l) : '<br>'}</p>`).join('');
    return (ret ? linesHTML(ret, Math.max(8, (o.font || 12) - 2)) : '<p class="nospace"><br></p>') + delP;
  };
  D.envelopePage = (o) => ({ size: o.size || 'DL', orient: 'landscape', m: { t: 0.4, b: 0.35, l: 0.45, r: 0.35 }, hdrDist: 0.3, ftrDist: 0.3 });
  D.labelPage = (s, paper = 'A4') => {
    const ph = (D.PAPER[paper] || D.PAPER.A4).h * 25.4, pw = (D.PAPER[paper] || D.PAPER.A4).w * 25.4;
    const total = (s.rows - 1) * s.vp + s.h, width = (s.cols - 1) * s.hp + s.w;
    const b = Math.max(1, ph - s.top - total - 5.5), r = Math.max(1, pw - s.left - width - 0.6);
    return { size: paper, orient: 'portrait', m: { t: s.top * MM, b: b * MM, l: s.left * MM, r: r * MM }, hdrDist: 0.2, ftrDist: 0.2 };
  };
  D.labelsHTML = (s, texts, font, align) => {
    const per = s.cols * s.rows; const gx = Math.max(0, s.hp - s.w), gy = Math.max(0, s.vp - s.h); const sheets = [];
    for (let i = 0; i < texts.length || (i === 0 && !texts.length); i += per) sheets.push(texts.slice(i, i + per));
    const colg = '<colgroup>' + Array.from({ length: s.cols }, (_, c) => `<col style="width:${s.w}mm">` + (c < s.cols - 1 && gx > 0.05 ? `<col style="width:${gx.toFixed(2)}mm">` : '')).join('') + '</colgroup>';
    const tw = (s.cols - 1) * s.hp + s.w;
    return sheets.map(list => {
      let rows = '';
      for (let r = 0; r < s.rows; r++) {
        rows += `<tr style="height:${s.h}mm">` + Array.from({ length: s.cols }, (_, c) => { const t = list[r * s.cols + c]; return `<td class="lbl" style="vertical-align:middle;padding:0 2.5mm">${t == null ? '<p class="nospace"><br></p>' : linesHTML(t, font, align)}</td>` + (c < s.cols - 1 && gx > 0.05 ? '<td class="lbl-gap" style="padding:0"><p class="nospace"><br></p></td>' : ''); }).join('') + '</tr>';
        if (r < s.rows - 1 && gy > 0.05) rows += `<tr class="lbl-gap" style="height:${gy.toFixed(2)}mm">` + Array.from({ length: s.cols * 2 - (gx > 0.05 ? 1 : s.cols) }, () => '<td style="padding:0"><p class="nospace" style="font-size:1pt"><br></p></td>').join('') + '</tr>';
      }
      return `<table class="tbl no-borders lbl-sheet" style="width:${tw.toFixed(2)}mm;table-layout:fixed;margin:0">${colg}<tbody>${rows}</tbody></table>`;
    }).join('<hr class="page-break">') + '<p class="nospace" style="font-size:1pt"><br></p>';
  };

  /* ---------- output ---------- */
  async function withTempDoc(html, page, title, fn) {
    const keep = { html: D.doc.innerHTML, hdr: D.hdr.innerHTML, ftr: D.ftr.innerHTML, page: D.page, design: D.design, comments: D.comments, dirty: BTS.dirty, title: BTS.title, sel: D.saveSel(), scroll: D.canvas.scrollTop };
    D.loading = true;
    try { D.page = page; D.design = D.defaultDesign(); D.comments = {}; D.doc.innerHTML = html; D.hdr.innerHTML = ''; D.ftr.innerHTML = ''; BTS.title = title; D.renderFootnotes(); D.applySettings(); D.layout(); return await fn(); }
    finally { D.page = keep.page; D.design = keep.design; D.comments = keep.comments; D.doc.innerHTML = keep.html; D.hdr.innerHTML = keep.hdr; D.ftr.innerHTML = keep.ftr; BTS.title = keep.title; D.loading = false; D.renderFootnotes(); D.applySettings(); D.renderComments(); D.restoreSel(keep.sel); D.canvas.scrollTop = keep.scroll; if (keep.dirty) BTS.markDirty(); else BTS.markClean(); }
  }
  D.withTempDoc = withTempDoc;
  async function produce(action, html, page, title) {
    if (action === 'replace') {
      if ((BTS.dirty || D.hasContent()) && !(await BTS.confirm('Replace this document?', `The ${title.toLowerCase()} replace what is in this window. Save first if you need the current document.`, 'Replace'))) return;
      D.checkpoint(); D.page = page; D.design = D.defaultDesign(); D.comments = {}; D.setContent(html); BTS.setTitle(title); BTS.filePath = null; BTS.markDirty(); D.renderComments(); D.canvas.scrollTop = 0; return;
    }
    await withTempDoc(html, page, title, async () => {
      if (action === 'print') return BTS.print();
      if (action === 'pdf') return BTS.exportPDF();
      const bytes = await D.exportDocx();
      if (!BTS.desktop) { BTS.download(title + '.docx', bytes); return; }
      const p = await bts.saveDialog(title + '.docx', [{ name: 'Word document', extensions: ['docx'] }]); if (!p) return;
      const r = await bts.writeFile(p, bytes); if (r && r.error) { BTS.toast(r.error, { error: true }); return; }
      bts.openApp('docs', p); BTS.toast(title + ' saved — opening in a new window');
    });
  }
  D.produceMailing = produce;
  const OUT_BTNS = (dlgVal) => [{ label: 'Cancel', value: null }, { label: 'Print…', value: (rt) => Object.assign(dlgVal(rt), { action: 'print' }) }, { label: 'Save as PDF…', value: (rt) => Object.assign(dlgVal(rt), { action: 'pdf' }) }, { label: 'Put in this window', value: (rt) => Object.assign(dlgVal(rt), { action: 'replace' }) }, { label: 'New document…', primary: true, value: (rt) => Object.assign(dlgVal(rt), { action: 'docx' }) }];

  /* ---------- envelope dialog ---------- */
  D.envelopeDialog = async () => {
    const st = ls.get('bts-docs-env', {}); const r0 = D.range() || D.lastRange(); const sel = r0 && !r0.collapsed ? r0.toString().trim() : '';
    const hasRec = !!(D.mm && D.mm.rows.length);
    const o = { size: st.size || 'DL', del: sel || st.del || '', ret: st.ret ?? (BTS.userName || ''), omitReturn: !!st.omitReturn, font: st.font || 12, merge: hasRec && !!st.merge };
    const body = document.createElement('div'); body.className = 'env-dlg';
    body.innerHTML = `<div class="env-form">
        <div class="field"><label>Delivery address</label><textarea id="env-del" placeholder="Name&#10;Street&#10;City, PIN">${esc(o.del)}</textarea>${fieldPicker('env-del')}</div>
        <div class="field"><label>Return address <label class="check" style="display:inline-flex;margin-left:10px;font-weight:400"><input type="checkbox" id="env-omit" ${o.omitReturn ? 'checked' : ''}> Omit</label></label><textarea id="env-ret" placeholder="Your name and address">${esc(o.ret)}</textarea></div>
        <div class="dlg-grid"><div class="field"><label>Envelope size</label><select id="env-size">${ENVS.map(k => `<option value="${k}" ${k === o.size ? 'selected' : ''}>${esc(D.PAPER[k].label)} (${esc(D.PAPER[k].note)})</option>`).join('')}</select></div><div class="field"><label>Address font size</label><select id="env-font">${[10, 11, 12, 14, 16].map(n => `<option ${n === o.font ? 'selected' : ''}>${n}</option>`).join('')}</select></div></div>
        <label class="check ${hasRec ? '' : 'disabled'}"><input type="checkbox" id="env-merge" ${o.merge ? 'checked' : ''} ${hasRec ? '' : 'disabled'}> One envelope for each recipient${hasRec ? ` (${recipients().length}) — use «Field» names in the address` : ' (choose recipients on the Mailings tab first)'}</label>
      </div><div class="env-prev-wrap"><div class="env-prev" id="env-prev"><div class="env-ret"></div><div class="env-del"></div><div class="env-stamp"></div></div><div class="hint" id="env-note"></div></div>`;
    const val = (rt) => ({ del: $('#env-del', rt).value, ret: $('#env-ret', rt).value, omitReturn: $('#env-omit', rt).checked, size: $('#env-size', rt).value, font: +$('#env-font', rt).value, merge: $('#env-merge', rt).checked });
    const upd = () => {
      const v = val(body); const P = D.PAPER[v.size]; const k = 300 / (P.h * 96); const pv = $('#env-prev', body);
      pv.style.width = P.h * 96 * k + 'px'; pv.style.height = P.w * 96 * k + 'px';
      const rec = v.merge ? recipients()[0] : null;
      $('.env-ret', pv).textContent = v.omitReturn ? '' : v.ret; $('.env-del', pv).textContent = fill(v.del, rec) || 'Delivery address';
      $('#env-note', body).textContent = `${P.label}: ${P.note}, printed landscape.` + (v.merge ? ` Preview shows the first of ${recipients().length} recipients.` : '');
      $('#env-ret', body).disabled = v.omitReturn;
    };
    body.addEventListener('input', upd); body.addEventListener('change', upd); wireFieldPickers(body); setTimeout(upd);
    const v = await BTS.dialog({ title: 'Envelopes', body, width: 760, buttons: OUT_BTNS(val) });
    if (!v) return;
    ls.set('bts-docs-env', { size: v.size, del: v.merge ? v.del : '', ret: v.ret, omitReturn: v.omitReturn, font: v.font, merge: v.merge });
    if (!v.del.trim()) { BTS.toast('Type the delivery address.', { error: true }); return; }
    const recs = v.merge ? recipients() : [null];
    const html = recs.map(r => D.envelopeHTML(v, r)).join('<hr class="page-break">');
    await produce(v.action, html, D.envelopePage(v), recs.length > 1 ? 'Envelopes' : 'Envelope');
  };

  /* ---------- labels dialog ---------- */
  D.labelsDialog = async () => {
    const st = ls.get('bts-docs-labels', {}); const r0 = D.range() || D.lastRange(); const sel = r0 && !r0.collapsed ? r0.toString().trim() : '';
    const hasRec = !!(D.mm && D.mm.rows.length);
    const cs = Object.assign({ cols: 3, rows: 7, w: 63.5, h: 38.1, top: 15.1, left: 7.2, hp: 66, vp: 38.1, paper: 'A4' }, st.custom || {});
    const body = document.createElement('div'); body.className = 'env-dlg lbl-dlg';
    const num = (id, label, v, step = 0.1) => `<div class="field"><label>${label}</label><input id="${id}" type="number" step="${step}" min="0" value="${v}"></div>`;
    body.innerHTML = `<div class="env-form">
        <div class="field"><label>Label text</label><textarea id="lb-text" placeholder="Name&#10;Address">${esc(sel || st.text || '')}</textarea>${fieldPicker('lb-text')}</div>
        <div class="field"><label>Label sheet</label><select id="lb-sheet">${SHEETS.map(s => `<option value="${s.id}" ${s.id === (st.sheet || 'a4-21') ? 'selected' : ''}>A4 · ${esc(s.name)} (like ${s.ex})</option>`).join('')}<option value="custom" ${st.sheet === 'custom' ? 'selected' : ''}>Custom sheet…</option></select></div>
        <div class="lbl-custom" id="lb-custom"><div class="dlg-grid lbl-grid">${num('lc-cols', 'Across', cs.cols, 1)}${num('lc-rows', 'Down', cs.rows, 1)}${num('lc-w', 'Label width (mm)', cs.w)}${num('lc-h', 'Label height (mm)', cs.h)}${num('lc-top', 'Top margin (mm)', cs.top)}${num('lc-left', 'Side margin (mm)', cs.left)}${num('lc-hp', 'Horizontal pitch (mm)', cs.hp)}${num('lc-vp', 'Vertical pitch (mm)', cs.vp)}<div class="field"><label>Paper</label><select id="lc-paper"><option ${cs.paper === 'A4' ? 'selected' : ''}>A4</option><option ${cs.paper === 'Letter' ? 'selected' : ''}>Letter</option></select></div></div><div class="hint">Pitch = distance from the start of one label to the start of the next.</div></div>
        <div class="field"><label>Print</label>
          <label class="check"><input type="radio" name="lb-mode" value="full" ${(st.mode || 'full') === 'full' || (st.mode === 'merge' && !hasRec) ? 'checked' : ''}> Full page of the same label</label>
          <label class="check ${hasRec ? '' : 'disabled'}" style="margin-top:4px"><input type="radio" name="lb-mode" value="merge" ${hasRec && st.mode === 'merge' ? 'checked' : ''} ${hasRec ? '' : 'disabled'}> One label for each recipient${hasRec ? ` (${recipients().length})` : ' (choose recipients on the Mailings tab first)'}</label>
          <label class="check" style="margin-top:4px"><input type="radio" name="lb-mode" value="single" ${st.mode === 'single' ? 'checked' : ''}> Single label — row <input id="lb-r" type="number" min="1" value="${st.r || 1}" style="width:54px"> column <input id="lb-c" type="number" min="1" value="${st.c || 1}" style="width:54px"></label></div>
        <div class="dlg-grid"><div class="field"><label>Font size</label><select id="lb-font">${[8, 9, 10, 11, 12, 14, 16].map(n => `<option ${n === (st.font || 11) ? 'selected' : ''}>${n}</option>`).join('')}</select></div><div class="field"><label>Alignment</label><select id="lb-al"><option value="left">Left</option><option value="center" ${st.align === 'center' ? 'selected' : ''}>Centre</option></select></div></div>
      </div><div class="env-prev-wrap"><div class="lbl-prev" id="lb-prev"></div><div class="hint" id="lb-note"></div></div>`;
    const spec = (rt) => { const id = $('#lb-sheet', rt).value; if (id !== 'custom') return Object.assign({ paper: 'A4' }, SHEETS.find(s => s.id === id)); const g = (k) => Math.max(0, +$('#lc-' + k, rt).value || 0); return { id: 'custom', name: 'Custom', cols: Math.max(1, Math.round(g('cols'))), rows: Math.max(1, Math.round(g('rows'))), w: g('w') || 50, h: g('h') || 25, top: g('top'), left: g('left'), hp: Math.max(g('hp'), g('w')), vp: Math.max(g('vp'), g('h')), paper: $('#lc-paper', rt).value }; };
    const val = (rt) => ({ text: $('#lb-text', rt).value, spec: spec(rt), mode: $('[name=lb-mode]:checked', rt).value, r: Math.max(1, +$('#lb-r', rt).value || 1), c: Math.max(1, +$('#lb-c', rt).value || 1), font: +$('#lb-font', rt).value, align: $('#lb-al', rt).value });
    const upd = () => {
      const v = val(body); const s = v.spec; $('#lb-custom', body).style.display = $('#lb-sheet', body).value === 'custom' ? '' : 'none';
      const P = D.PAPER[s.paper] || D.PAPER.A4; const k = 230 / (P.h * 25.4); const pv = $('#lb-prev', body);
      pv.style.width = P.w * 25.4 * k + 'px'; pv.style.height = P.h * 25.4 * k + 'px';
      const recs = v.mode === 'merge' ? recipients() : null; let html = '';
      for (let r = 0; r < s.rows; r++) for (let c = 0; c < s.cols; c++) {
        const i = r * s.cols + c; const filled = v.mode === 'full' || (v.mode === 'single' && r === v.r - 1 && c === v.c - 1) || (v.mode === 'merge' && i < recs.length);
        const t = v.mode === 'merge' && recs[i] ? fill(v.text, recs[i]) : v.text;
        html += `<div class="lbl-cell${filled ? ' on' : ''}" style="left:${(s.left + c * s.hp) * k}px;top:${(s.top + r * s.vp) * k}px;width:${s.w * k}px;height:${s.h * k}px">${filled ? esc(t.split('\n')[0] || '') : ''}</div>`;
      }
      pv.innerHTML = html;
      const width = (s.cols - 1) * s.hp + s.w, height = (s.rows - 1) * s.vp + s.h; const bad = s.left + width > P.w * 25.4 + 0.5 || s.top + height > P.h * 25.4 + 0.5;
      $('#lb-note', body).textContent = bad ? 'These labels don’t fit on the paper — check the sizes.' : `${s.cols * s.rows} labels per sheet` + (v.mode === 'merge' ? ` · ${recs.length} recipients → ${Math.ceil(recs.length / (s.cols * s.rows))} sheet(s)` : '');
      $('#lb-note', body).classList.toggle('err', bad);
    };
    body.addEventListener('input', upd); body.addEventListener('change', upd); wireFieldPickers(body); setTimeout(upd);
    const v = await BTS.dialog({ title: 'Labels', body, width: 780, buttons: OUT_BTNS(val) });
    if (!v) return;
    const s = v.spec; ls.set('bts-docs-labels', { text: v.mode === 'merge' ? v.text : v.text, sheet: s.id, custom: s.id === 'custom' ? s : st.custom, mode: v.mode, r: v.r, c: v.c, font: v.font, align: v.align });
    if (!v.text.trim()) { BTS.toast('Type the label text.', { error: true }); return; }
    const per = s.cols * s.rows; let texts;
    if (v.mode === 'merge') texts = recipients().map(r => fill(v.text, r));
    else if (v.mode === 'single') { if (v.r > s.rows || v.c > s.cols) { BTS.toast(`This sheet has ${s.rows} rows and ${s.cols} columns.`, { error: true }); return; } texts = new Array(per).fill(null); texts[(v.r - 1) * s.cols + (v.c - 1)] = v.text; }
    else texts = new Array(per).fill(v.text);
    await produce(v.action, D.labelsHTML(s, texts, v.font, v.align), D.labelPage(s, s.paper || 'A4'), 'Labels');
  };
  Object.assign(C, { 'envelopes': () => D.envelopeDialog(), 'labels': () => D.labelsDialog() });
  ['envelopes', 'labels'].forEach(c => D.SAFE_CMDS.add(c));
})();

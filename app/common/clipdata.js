/* BTS Office — reads tables from the clipboard (Excel, Google Sheets, LibreOffice Calc, web pages, Word).
 *
 * Excel puts an HTML table on the clipboard whose formatting lives in a <style> block (.xl65 { … }) rather than on the
 * cells, plus Excel-only hints: x:num (the real number behind a formatted value), mso-number-format, <col width>.
 * This module turns that into a plain grid every BTS app can use:
 *
 *   BTSClip.inlineHTML(html)  → HTML with the <style> rules copied onto the elements (for Docs/Slides rich paste)
 *   BTSClip.table(html, text) → { rows: [[cell|null]], merges: [{r0,c0,r1,c1}], colW: [px], rowH: [px], source } or null
 *       cell = { text, num (number|undefined), style: { b,i,u,s,color,fill,font,sz,h,v,wrap,nf,bT,bB,bL,bR } }
 *   BTSClip.isMultiCell(html, text) → true when the clipboard holds more than one cell
 */
(function () {
  'use strict';

  const cssUnescape = (s) => s.replace(/\\([0-9a-fA-F]{1,6})\s?/g, (m, h) => String.fromCodePoint(parseInt(h, 16))).replace(/\\(.)/g, '$1');
  function parseDecls(text) {
    const out = []; // [prop, value] in order
    // split on ; that are not inside quotes
    let cur = '', q = null;
    for (const ch of String(text || '')) {
      if (q) { if (ch === q) q = null; cur += ch; continue; }
      if (ch === '"' || ch === "'") { q = ch; cur += ch; continue; }
      if (ch === ';') { push(cur); cur = ''; continue; }
      cur += ch;
    }
    push(cur);
    function push(d) { const i = d.indexOf(':'); if (i < 1) return; const p = d.slice(0, i).trim().toLowerCase(); const v = d.slice(i + 1).trim(); if (p && v) out.push([p, v]); }
    return out;
  }
  const declsToString = (list) => list.map(([p, v]) => p + ':' + v).join(';');

  // Copy <style> rules onto matching elements (element rules first, then class rules, then the element's own style).
  function inlineDoc(doc) {
    const css = [...doc.querySelectorAll('style')].map(s => s.textContent).join('\n').replace(/<!--|-->/g, '').replace(/\/\*[\s\S]*?\*\//g, '');
    doc.querySelectorAll('style').forEach(s => s.remove());
    if (!css.trim()) return doc;
    const rules = []; const re = /([^{}@]+)\{([^}]*)\}/g; let m;
    // drop @page / @font-face blocks first
    const clean = css.replace(/@[a-z-]+[^{]*\{[^}]*\}/gi, '');
    while ((m = re.exec(clean))) {
      const decls = parseDecls(m[2]); if (!decls.length) continue;
      for (let sel of m[1].split(',')) {
        sel = sel.trim(); if (!/^[a-z0-9]*(\.[\w-]+)?$/i.test(sel) || !sel) continue;
        rules.push({ sel, decls, spec: sel.includes('.') ? 2 : 1 });
      }
    }
    if (!rules.length) return doc;
    const applied = new Map(); // el → decl list
    for (const spec of [1, 2]) for (const r of rules) {
      if (r.spec !== spec) continue;
      let els; try { els = doc.body.querySelectorAll(r.sel); } catch { continue; }
      els.forEach(el => { const l = applied.get(el) || []; l.push(...r.decls); applied.set(el, l); });
    }
    applied.forEach((list, el) => {
      const own = parseDecls(el.getAttribute('style'));
      const merged = new Map(); [...list, ...own].forEach(([p, v]) => merged.set(p, v));
      el.setAttribute('style', declsToString([...merged]));
    });
    return doc;
  }
  function parseHTML(html) { return new DOMParser().parseFromString(String(html || ''), 'text/html'); }

  // Clean CSS for rich-text targets: no mso-* properties, background → background-color, windowtext → black.
  function tidyStyleForWeb(el) {
    const list = parseDecls(el.getAttribute('style')).filter(([p]) => !p.startsWith('mso-') && !/^(layout-flow|text-underline-style|white-space|padding.*)$/.test(p))
      .map(([p, v]) => [p === 'background' && /^(#|rgb|[a-z]+$)/i.test(v) ? 'background-color' : p, v.replace(/windowtext/gi, '#000000')])
      .filter(([p, v]) => !(/^border/.test(p) && /^none$/i.test(v)) && !(p === 'background-color' && /^(auto|transparent|white|#fff(fff)?)$/i.test(v)));
    if (list.length) el.setAttribute('style', declsToString(list)); else el.removeAttribute('style');
  }
  function inlineHTML(html) {
    if (!/<style|<table/i.test(html)) return html;
    const doc = inlineDoc(parseHTML(html));
    // cell alignment given as HTML attributes (Excel: align=right on numbers)
    doc.body.querySelectorAll('td[align],th[align],td[valign],th[valign]').forEach(c => {
      const al = c.getAttribute('align'), va = c.getAttribute('valign');
      if (al && /^(left|right|center|justify)$/i.test(al) && !/text-align/i.test(c.getAttribute('style') || '') || (al && /text-align\s*:\s*general/i.test(c.getAttribute('style') || ''))) c.setAttribute('style', (c.getAttribute('style') || '').replace(/text-align\s*:\s*general;?/i, '') + ';text-align:' + al.toLowerCase());
      if (va && /^(top|middle|bottom)$/i.test(va) && !/vertical-align/i.test(c.getAttribute('style') || '')) c.setAttribute('style', (c.getAttribute('style') || '') + ';vertical-align:' + va.toLowerCase());
      c.removeAttribute('align'); c.removeAttribute('valign');
    });
    // spreadsheet HTML wraps long cells across source lines — that whitespace is not part of the text
    doc.body.querySelectorAll('td,th').forEach(c => { const w = doc.createTreeWalker(c, NodeFilter.SHOW_TEXT); let n; while ((n = w.nextNode())) n.data = n.data.replace(/[ \t]*[\r\n]+[ \t\r\n]*/g, ' '); });
    // spreadsheet column widths are tiny pixel sizes; keep their proportions, and size the table to fit its contents
    doc.body.querySelectorAll('table').forEach(t => {
      const cols = [...t.querySelectorAll('col')]; if (!cols.length) return;
      const ws = []; cols.forEach(col => { const span = +col.getAttribute('span') || 1; const w = +col.getAttribute('width') || (pt(new Map(parseDecls(col.getAttribute('style'))).get('width')) || 48) / 0.75; for (let k = 0; k < span; k++) ws.push(w); });
      const tot = ws.reduce((a, b) => a + b, 0) || 1;
      const cg = doc.createElement('colgroup'); ws.forEach(w => { const c = doc.createElement('col'); c.setAttribute('style', 'width:' + (100 * w / tot).toFixed(2) + '%'); cg.appendChild(c); });
      cols.forEach(c => c.remove()); t.querySelectorAll('colgroup').forEach(g => { if (!g.children.length) g.remove(); });
      t.insertBefore(cg, t.firstChild);
      t.setAttribute('style', 'width:' + Math.max(40, Math.min(100, Math.round(tot * 1.35 / 6.24))) + '%');
      t.removeAttribute('width');
      t.querySelectorAll('td,th').forEach(c => { c.removeAttribute('width'); c.removeAttribute('height'); const l = parseDecls(c.getAttribute('style')).filter(([p]) => p !== 'width' && p !== 'height'); c.setAttribute('style', declsToString(l)); });
      t.querySelectorAll('tr').forEach(r => { r.removeAttribute('height'); r.removeAttribute('style'); });
    });
    doc.body.querySelectorAll('[style]').forEach(tidyStyleForWeb);
    // Excel gives each cell the full font list on the td; keep it, but drop the doc-wide "td" defaults that only say "black Calibri 11"
    return doc.body.innerHTML;
  }

  /* ----------------------------- cell style ----------------------------- */
  const pt = (v) => { const m = /(-?[\d.]+)\s*(pt|px|em|rem)?/i.exec(v || ''); if (!m) return null; const n = +m[1]; return m[2] && m[2].toLowerCase() === 'px' ? n * 0.75 : m[2] && /r?em/i.test(m[2]) ? n * 12 : n; };
  function colorHex(c) {
    if (!c) return null; c = c.trim().replace(/!important/, '').trim();
    if (/^(auto|transparent|inherit|initial|none|windowtext|currentcolor)$/i.test(c)) return /windowtext/i.test(c) ? '#000000' : null;
    if (c[0] === '#') return c.length === 4 ? '#' + [...c.slice(1)].map(x => x + x).join('').toLowerCase() : c.slice(0, 7).toLowerCase();
    const m = /rgba?\((\d+)\D+(\d+)\D+(\d+)(?:\D+([\d.]+))?/i.exec(c);
    if (m) { if (m[4] !== undefined && +m[4] === 0) return null; return '#' + [m[1], m[2], m[3]].map(x => (+x).toString(16).padStart(2, '0')).join(''); }
    const named = { black: '#000000', white: '#ffffff', red: '#ff0000', green: '#008000', blue: '#0000ff', yellow: '#ffff00', gray: '#808080', grey: '#808080', silver: '#c0c0c0', maroon: '#800000', navy: '#000080', teal: '#008080', olive: '#808000', purple: '#800080', orange: '#ffa500', lime: '#00ff00', aqua: '#00ffff', fuchsia: '#ff00ff' };
    return named[c.toLowerCase()] || null;
  }
  function borderOf(v) {
    if (!v || /^(none|0|hidden)/i.test(v.trim())) return null;
    const w = pt(v) ?? 0.75; const style = /double/i.test(v) ? 'double' : /dash/i.test(v) ? 'dashed' : /dot/i.test(v) ? 'dotted' : w > 1.6 ? 'thick' : w > 0.9 ? 'medium' : 'thin';
    const cm = /(#[0-9a-f]{3,6}|rgba?\([^)]*\)|windowtext|black|white|red|green|blue|gray|grey|silver|maroon|navy|teal|olive|purple|orange|yellow)\s*$/i.exec(v.trim());
    const color = cm ? colorHex(cm[1]) : '#000000';
    return { style, color: color || '#000000' };
  }
  function numberFormat(raw) {
    if (!raw) return null; let f = raw.trim();
    if (/^["']/.test(f)) f = f.slice(1, -1);
    f = cssUnescape(f);
    const named = { 'General': null, 'General Number': null, 'Standard': '#,##0.00', 'Fixed': '0.00', 'Percent': '0.00%', 'Scientific': '0.00E+00', 'Short Date': 'dd-mm-yyyy', 'Medium Date': 'dd-mmm-yy', 'Long Date': 'dddd, d mmmm yyyy', 'Short Time': 'h:mm', 'Medium Time': 'h:mm AM/PM', 'Long Time': 'h:mm:ss', '@': '@', 'Currency': '#,##0.00' };
    if (f in named) return named[f];
    return f;
  }
  function cellStyle(el) {
    const d = new Map(parseDecls(el.getAttribute('style')));
    const st = {};
    const fw = d.get('font-weight'); if ((fw && (/bold/i.test(fw) || +fw >= 600)) || el.querySelector('b,strong')) st.b = true;
    if (/italic/i.test(d.get('font-style') || '') || el.querySelector('i,em')) st.i = true;
    const td = (d.get('text-decoration') || '') + ' ' + (d.get('text-decoration-line') || '');
    if (/underline/i.test(td) || el.querySelector('u')) st.u = true;
    if (/line-through/i.test(td) || el.querySelector('s,strike,del')) st.s = true;
    const col = colorHex(d.get('color')); if (col && col !== '#000000') st.color = col;
    const bg = colorHex(d.get('background-color') || (d.get('background') || '').split(/\s+/).find(x => colorHex(x)) || ''); if (bg && bg !== '#ffffff') st.fill = bg;
    const ff = d.get('font-family'); if (ff) { const f = ff.split(',')[0].replace(/["']/g, '').trim(); if (f && !/^(sans-serif|serif|monospace|inherit|initial|-webkit)/i.test(f)) st.font = f; }
    const fs = pt(d.get('font-size')); if (fs && Math.abs(fs - 11) > 0.01 && fs > 3 && fs < 200) st.sz = Math.round(fs * 2) / 2;
    let al = (d.get('text-align') || '').toLowerCase(); if (!al || al === 'general') al = (el.getAttribute('align') || '').toLowerCase(); if (/^(center|right|left|justify)$/.test(al)) st.h = al === 'justify' ? 'left' : al; else if (/centre-across|center-across/.test(al)) st.h = 'center';
    const va = (d.get('vertical-align') || el.getAttribute('valign') || '').toLowerCase(); if (/middle|center/.test(va)) st.v = 'middle'; else if (/top/.test(va)) st.v = 'top';
    const all = borderOf(d.get('border'));
    for (const [k, p] of [['bT', 'border-top'], ['bB', 'border-bottom'], ['bL', 'border-left'], ['bR', 'border-right']]) { const b = d.has(p) ? borderOf(d.get(p)) : all; if (b) st[k] = b; }
    const nf = numberFormat(d.get('mso-number-format')); if (nf) st.nf = nf;
    return st;
  }
  function cellText(el) {
    const c = el.cloneNode(true);
    c.querySelectorAll('br').forEach(b => b.replaceWith('\u2029'));
    c.querySelectorAll('p,div,li').forEach((p, i) => { if (i || p.previousSibling) p.before('\u2029'); });
    c.querySelectorAll('style,script').forEach(x => x.remove());
    return (c.textContent || '').replace(/[ \t\r\n]+/g, ' ').replace(/ ?\u2029 ?/g, '\n').replace(/ /g, ' ').replace(/^\n+|\n+$/g, '').replace(/^ | $/g, '');
  }

  function table(html, text) {
    if (html && /<table/i.test(html)) {
      const doc = inlineDoc(parseHTML(html));
      const isExcel = /urn:schemas-microsoft-com:office:excel|ProgId content=Excel|x:num|mso-|class=\W?xl\d/i.test(html);
      const isGoogle = /google-sheets-html-origin/i.test(html);
      // choose the biggest table (some pages wrap the real one)
      const tbls = [...doc.querySelectorAll('table')];
      const tbl = tbls.sort((a, b) => b.rows.length * (b.rows[0]?.cells.length || 0) - a.rows.length * (a.rows[0]?.cells.length || 0))[0];
      if (tbl && tbl.rows.length) {
        const rows = [], merges = [], occ = new Set(), rowH = [], colW = [];
        // column widths from <col>
        let ci0 = 0; tbl.querySelectorAll('col').forEach(col => { const span = +col.getAttribute('span') || 1; const w = +col.getAttribute('width') || (pt(new Map(parseDecls(col.getAttribute('style'))).get('width')) || 0) / 0.75; for (let k = 0; k < span; k++) colW[ci0++] = w > 0 ? Math.round(w) : undefined; });
        [...tbl.rows].forEach((tr, ri) => {
          rows[ri] = rows[ri] || [];
          const h = +tr.getAttribute('height') || (pt(new Map(parseDecls(tr.getAttribute('style'))).get('height')) || 0) / 0.75; if (h > 0) rowH[ri] = Math.round(h);
          let ci = 0;
          for (const td of tr.cells) {
            while (occ.has(ri + ',' + ci)) ci++;
            const rs = Math.max(1, +td.rowSpan || 1), cs = Math.max(1, +td.colSpan || 1);
            const st = cellStyle(td);
            if (!isExcel && !isGoogle) delete st.wrap;
            if (/^(normal)$/i.test(new Map(parseDecls(td.getAttribute('style'))).get('white-space') || '') && (isExcel || isGoogle)) st.wrap = true;
            const cell = { text: cellText(td), style: Object.keys(st).length ? st : null };
            const xn = td.getAttribute('x:num'); if (xn !== null && xn !== '' && isFinite(+xn)) cell.num = +xn;
            else if (xn === '' && cell.text !== '') { const n = +cell.text.replace(/[,₹$€£\s]/g, ''); if (isFinite(n) && /\d/.test(cell.text)) cell.num = n; }
            if (typeof cell.num === 'number' && !(cell.style && cell.style.h) && isExcel) { /* Excel shows General-aligned numbers on the right; keep that look outside Sheets */ cell.alignNum = 'right'; }
            if (td.getAttribute('data-sheets-value')) { try { const v = JSON.parse(td.getAttribute('data-sheets-value')); if (typeof v[3] === 'number') cell.num = v[3]; } catch { } }
            if (!colW[ci] && cs === 1) { const w = +td.getAttribute('width') || 0; if (w > 0) colW[ci] = Math.round(w); }
            rows[ri][ci] = cell;
            for (let a = 0; a < rs; a++) for (let b = 0; b < cs; b++) { occ.add((ri + a) + ',' + (ci + b)); if (a || b) { rows[ri + a] = rows[ri + a] || []; rows[ri + a][ci + b] = null; } }
            if (rs > 1 || cs > 1) merges.push({ r0: ri, c0: ci, r1: ri + rs - 1, c1: ci + cs - 1 });
            ci += cs;
          }
        });
        const width = Math.max(...rows.map(r => (r || []).length), 0);
        rows.forEach((r, i) => { rows[i] = r || []; for (let c = 0; c < width; c++) if (rows[i][c] === undefined) rows[i][c] = { text: '', style: null }; });
        return { rows, merges, colW, rowH, source: isExcel ? 'excel' : isGoogle ? 'google' : 'html', width, height: rows.length };
      }
    }
    if (text != null && text !== '') {
      const t = String(text).replace(/\r\n/g, '\n').replace(/\n$/, '');
      const rows = parseTSV(t).map(r => r.map(v => ({ text: v, style: null })));
      const width = Math.max(...rows.map(r => r.length), 0);
      return { rows, merges: [], colW: [], rowH: [], source: 'text', width, height: rows.length };
    }
    return null;
  }
  // tab-separated with Excel-style quoting ("a ""b""" and quoted newlines)
  function parseTSV(t) {
    const rows = [[]]; let cur = '', q = false, i = 0;
    while (i < t.length) {
      const ch = t[i];
      if (q) { if (ch === '"') { if (t[i + 1] === '"') { cur += '"'; i += 2; continue; } q = false; i++; continue; } cur += ch; i++; continue; }
      if (ch === '"' && cur === '') { q = true; i++; continue; }
      if (ch === '\t') { rows[rows.length - 1].push(cur); cur = ''; i++; continue; }
      if (ch === '\n') { rows[rows.length - 1].push(cur); cur = ''; rows.push([]); i++; continue; }
      cur += ch; i++;
    }
    rows[rows.length - 1].push(cur);
    return rows;
  }
  function isMultiCell(html, text) {
    if (html && /<table/i.test(html)) { const n = (html.match(/<t[dh][\s>]/gi) || []).length; if (n > 1) return true; }
    const t = String(text || '').replace(/\r\n/g, '\n').replace(/\n$/, '');
    return /\t/.test(t) || (/\n/.test(t) && !!html && /<table/i.test(html));
  }

  window.BTSClip = { inlineHTML, table, isMultiCell, parseTSV, _cellStyle: cellStyle };

  /* Spreadsheets (Excel, LibreOffice Calc) also put a PICTURE of the copied cells on the clipboard. Paste the table,
   * not the picture, unless the clipboard holds nothing but an image (a screenshot, or a picture copied from a page). */
  BTSClip.preferImage = (html, text) => {
    if (!html && !String(text || '').trim()) return true;
    if (!html) return false;
    if (/<table/i.test(html)) return false;
    const d = new DOMParser().parseFromString(html, 'text/html');
    return !!d.querySelector('img') && !(d.body.textContent || '').trim();
  };
  /* Read the system clipboard with full formatting (desktop app), falling back to the browser API.
   * → { html, text, image: Blob|null } */
  BTSClip.read = async () => {
    if (window.bts && bts.ext) {
      try {
        const r = await bts.ext('clip-read');
        if (r && (r.html || r.text || r.image)) {
          let image = null;
          if (r.image) image = await (await fetch(r.image)).blob();
          return { html: r.html || '', text: r.text || '', image };
        }
      } catch { }
    }
    let html = '', text = '', image = null;
    try {
      for (const it of await navigator.clipboard.read()) {
        const t = it.types.find(x => x.startsWith('image/')); if (t && !image) image = await it.getType(t);
        if (it.types.includes('text/html')) html = await (await it.getType('text/html')).text();
        if (it.types.includes('text/plain')) text = await (await it.getType('text/plain')).text();
      }
    } catch { try { text = await navigator.clipboard.readText(); } catch { } }
    return { html, text, image };
  };
})();

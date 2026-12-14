/* BTS PDF — text with positions from pdf.js: page strings with per-character boxes (approximate, proportional
 * inside each text item), regular-expression search with boxes, and words with boxes (for compare). */
const DEVA_DIGITS = /[०-९]/g;
const asciiDigits = (s) => s.replace(DEVA_DIGITS, d => String(d.charCodeAt(0) - 0x0966));

/** Page text as one string plus the item and fraction for every character. tc: pdf.js textContent. */
export function pageString(tc) {
  for (const it of tc.items) if (it.fontName && it._fam === undefined) it._fam = tc.styles?.[it.fontName]?.fontFamily || '';
  let str = ''; const map = [];   // map[k] = { it, a, b } character k comes from item it, chars a..b of its string
  let prev = null;
  for (const it of tc.items) {
    if (it.str === undefined) continue;
    if (prev && str && !/\s$/.test(str)) {
      // join items: newline when the baseline changes, space when there is a gap
      const sz = Math.hypot(it.transform[2], it.transform[3]) || 10;
      const sameLine = Math.abs(it.transform[5] - prev.transform[5]) < sz * 0.5;
      const gap = it.transform[4] - (prev.transform[4] + prev.width);
      if (!sameLine) { str += '\n'; map.push(null); }
      else if (gap > sz * 0.15 && !/^[\s\u0900-\u0903\u093A-\u094F\u0951-\u0957\u0962\u0963]/.test(it.str)) { str += ' '; map.push(null); }
    }
    const n = it.str.length;
    for (let j = 0; j < n; j++) { str += it.str[j]; map.push({ it, a: j, n }); }
    if (it.hasEOL) { str += '\n'; map.push(null); }
    if (n) prev = it;
  }
  return { str, map };
}

/* Character advance fractions inside an item, measured with a similar font (much closer than equal widths:
   spaces and "i" are narrow, digits and "m" are wide). */
let mctx = null; const fracCache = new WeakMap();
function fractions(it) {
  let f = fracCache.get(it); if (f) return f;
  mctx ||= document.createElement('canvas').getContext('2d');
  const fam = it._fam === 'serif' ? '"Times New Roman", Tinos, serif' : it._fam === 'monospace' ? '"Courier New", Cousine, monospace' : 'Arial, Arimo, Helvetica, sans-serif';
  mctx.font = `100px ${fam}`;
  const chars = [...it.str]; const out = [0]; let x = 0;
  // measure prefixes so kerning / shaping (Devanagari) is respected
  let pre = '';
  for (const ch of chars) { pre += ch; x = mctx.measureText(pre).width; for (let k = 0; k < ch.length; k++) out.push(x); }
  const tot = x || 1; f = out.map(v => v / tot);
  fracCache.set(it, f); return f;
}

/** Bounding box (PDF user space) of chars [a, b) of a text item. */
export function itemBox(it, a, b, n) {
  const [A, B, C, D, E, F] = it.transform;
  const size = Math.hypot(C, D) || Math.hypot(A, B) || 10;
  const dl = Math.hypot(A, B) || 1, ul = Math.hypot(C, D) || 1;
  const dir = [A / dl, B / dl], up = [C / ul, D / ul];
  const w = it.width || 0;
  let s0 = w * a / n, s1 = w * b / n;
  if (n > 1 && it.str.length === n && typeof document !== 'undefined') { const f = fractions(it); s0 = w * f[a]; s1 = w * f[b]; }
  const pts = [];
  for (const s of [s0, s1]) for (const h of [-0.24 * size, 0.92 * size]) pts.push([E + dir[0] * s + up[0] * h, F + dir[1] * s + up[1] * h]);
  const xs = pts.map(p => p[0]), ys = pts.map(p => p[1]);
  return [Math.min(...xs), Math.min(...ys), Math.max(...xs), Math.max(...ys)];
}

/** Boxes covering characters [s, e) of a pageString. */
export function rangeBoxes(ps, s, e) {
  const groups = new Map();
  for (let k = s; k < e; k++) {
    const m = ps.map[k]; if (!m) continue;
    const g = groups.get(m.it); if (g) { g.a = Math.min(g.a, m.a); g.b = Math.max(g.b, m.a + 1); } else groups.set(m.it, { a: m.a, b: m.a + 1, n: m.n });
  }
  return [...groups.entries()].map(([it, g]) => itemBox(it, g.a, g.b, g.n));
}

/** Find a RegExp (global) in a page. Returns [{ text, boxes }]. Devanagari digits match \d. */
export function findAll(tc, re) {
  const ps = pageString(tc); const hay = asciiDigits(ps.str); const out = [];
  re.lastIndex = 0; let m;
  while ((m = re.exec(hay))) {
    if (!m[0].length) { re.lastIndex++; continue; }
    out.push({ text: ps.str.slice(m.index, m.index + m[0].length), boxes: rangeBoxes(ps, m.index, m.index + m[0].length) });
  }
  return out;
}

/** Words with boxes: [{ w, box }] */
export function pageWords(tc) {
  const ps = pageString(tc); const out = []; const re = /\S+/g; let m;
  while ((m = re.exec(ps.str))) {
    const boxes = rangeBoxes(ps, m.index, m.index + m[0].length);
    if (!boxes.length) continue;
    const box = boxes.reduce((a, b) => [Math.min(a[0], b[0]), Math.min(a[1], b[1]), Math.max(a[2], b[2]), Math.max(a[3], b[3])]);
    out.push({ w: m[0], box, boxes });
  }
  return out;
}

export const escapeRe = (s) => s.replace(/[.*+?^${}()|[\]\\]/g, '\\$&');

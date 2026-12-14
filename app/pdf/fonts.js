/* BTS PDF — writing real text into PDFs.
 * Uses the standard 14 PDF fonts (Helvetica, Times, Courier) when every character fits their WinAnsi encoding, and the
 * bundled TrueType fonts in app/vendor/pdf-fonts (converted from app/fonts/lib, OFL/Apache) through fontkit otherwise —
 * so Hindi/Marathi (Devanagari, shaped by fontkit) and accented Latin text come out right. Text is split into runs by
 * which font file covers each character (the bundled fonts are split into latin / latin-ext / devanagari files). */
import { loadPdfLib, loadScript } from './state.js';

/** Families offered in the UI. std = standard-14 names [regular, bold, italic, bold italic]; file = bundled TTF prefix. */
export const FAMILIES = {
  'Helvetica': { std: ['Helvetica', 'HelveticaBold', 'HelveticaOblique', 'HelveticaBoldOblique'], fb: 'Noto Sans', css: 'Arimo, Arial, Helvetica, sans-serif' },
  'Times New Roman': { std: ['TimesRoman', 'TimesRomanBold', 'TimesRomanItalic', 'TimesRomanBoldItalic'], fb: 'Noto Serif', css: 'Tinos, "Times New Roman", Times, serif', serif: true },
  'Courier': { std: ['Courier', 'CourierBold', 'CourierOblique', 'CourierBoldOblique'], fb: 'Noto Sans', css: 'Cousine, "Courier New", monospace' },
  'Calibri': { file: 'carlito', subsets: ['latin', 'latin-ext'], italic: true, fb: 'Noto Sans', css: 'Carlito, Calibri, sans-serif' },
  'Cambria': { file: 'caladea', subsets: ['latin', 'latin-ext'], italic: true, fb: 'Noto Serif', css: 'Caladea, Cambria, serif', serif: true },
  'Roboto': { file: 'roboto', subsets: ['latin', 'latin-ext'], italic: true, fb: 'Noto Sans', css: 'Roboto, sans-serif' },
  'Open Sans': { file: 'open-sans', subsets: ['latin', 'latin-ext'], italic: true, fb: 'Noto Sans', css: '"Open Sans", sans-serif' },
  'Lato': { file: 'lato', subsets: ['latin', 'latin-ext'], italic: true, fb: 'Noto Sans', css: 'Lato, sans-serif' },
  'Noto Sans': { file: 'noto-sans', subsets: ['latin', 'latin-ext'], italic: true, css: '"Noto Sans", sans-serif' },
  'Noto Serif': { file: 'noto-serif', subsets: ['latin', 'latin-ext'], italic: true, css: '"Noto Serif", serif', serif: true },
  'Noto Sans Devanagari': { file: 'noto-sans-devanagari', subsets: ['devanagari', 'latin', 'latin-ext'], fb: 'Noto Sans', css: '"Noto Sans Devanagari", "Nirmala UI", Mangal, sans-serif', deva: true },
  'Noto Serif Devanagari': { file: 'noto-serif-devanagari', subsets: ['devanagari', 'latin', 'latin-ext'], fb: 'Noto Serif', css: '"Noto Serif Devanagari", serif', serif: true, deva: true },
  'Hind': { file: 'hind', subsets: ['devanagari', 'latin', 'latin-ext'], fb: 'Noto Sans', css: 'Hind, sans-serif', deva: true },
};
export const FAMILY_NAMES = Object.keys(FAMILIES);
export const DEVA = /[ऀ-ॿ꣠-ꣿ᳐-᳿]/;
export const cssFamily = (name) => (FAMILIES[name] || FAMILIES.Helvetica).css;

/** Map a font name found in a PDF (e.g. "ABCDEF+Calibri-Bold", "TimesNewRomanPSMT") to one of FAMILIES. */
export function matchFamily(pdfName = '', text = '', fallbackGeneric = '') {
  const n = String(pdfName).replace(/^[A-Z]{6}\+/, '').toLowerCase();
  const bold = /bold|black|heavy|semibold|demi/.test(n), italic = /italic|oblique/.test(n);
  let fam = null;
  const rules = [
    [/noto ?serif ?deva|tiro|kokila|aparajita|utsaah|sanskrit/, 'Noto Serif Devanagari'],
    [/hind\b|hind-/, 'Hind'],
    [/deva|mangal|nirmala|mukta|kruti|lohit|gargi|kalimati|sakal|shivaji/, 'Noto Sans Devanagari'],
    [/calibri|carlito/, 'Calibri'], [/cambria|caladea/, 'Cambria'],
    [/roboto/, 'Roboto'], [/open ?sans|opensans/, 'Open Sans'], [/lato/, 'Lato'],
    [/noto ?serif|notoserif/, 'Noto Serif'], [/noto/, 'Noto Sans'],
    [/courier|mono|consol|cousine/, 'Courier'],
    [/times|roman|georgia|garamond|book ?antiqua|palatino|tinos|serif|minion|cambria|liberation ?serif/, 'Times New Roman'],
    [/arial|helvetica|arimo|liberation ?sans|verdana|tahoma|segoe|sans/, 'Helvetica'],
  ];
  for (const [re, f] of rules) if (re.test(n)) { fam = f; break; }
  if (!fam) fam = fallbackGeneric === 'serif' ? 'Times New Roman' : fallbackGeneric === 'monospace' ? 'Courier' : 'Helvetica';
  if (DEVA.test(text) && !FAMILIES[fam].deva) fam = FAMILIES[fam].serif ? 'Noto Serif Devanagari' : 'Noto Sans Devanagari';
  return { family: fam, bold, italic };
}

/* ---------------- loading ---------------- */
let fkPromise = null;
export function loadFontkit() {
  if (window.fontkit) return Promise.resolve(window.fontkit);
  fkPromise ||= loadScript('regenerator-runtime.js').then(() => loadScript('fontkit.umd.min.js', 'fontkit'));
  return fkPromise;
}
const fileCache = new Map();   // file name -> Promise<{ bytes, fk }>
function fontFile(name) {
  if (!fileCache.has(name)) fileCache.set(name, (async () => {
    const fontkit = await loadFontkit();
    const r = await fetch(new URL(`../vendor/pdf-fonts/${name}.ttf`, import.meta.url).href);
    if (!r.ok) throw new Error('Missing font ' + name);
    const bytes = new Uint8Array(await r.arrayBuffer());
    return { bytes, fk: fontkit.create(bytes) };
  })());
  return fileCache.get(name);
}
const fileName = (fam, sub, bold, italic) => `${fam.file}-${sub}-${bold ? 700 : 400}-${italic && fam.italic ? 'italic' : 'normal'}`;

/* ---------------- writer ---------------- */
const isNeutral = (ch) => /[\s\d.,:;!?'"()\[\]{}\-–—/\\|@#%&*+=<>_~`^$₹…•·]/.test(ch) && !DEVA.test(ch);
const isMark = (cp) => (cp >= 0x0900 && cp <= 0x0903) || (cp >= 0x093A && cp <= 0x094F && cp !== 0x093D) || (cp >= 0x0951 && cp <= 0x0957) || cp === 0x0962 || cp === 0x0963 || cp === 0x200C || cp === 0x200D || (cp >= 0x0300 && cp <= 0x036F);

/** A text writer bound to one pdf-lib document. Embeds fonts on first use and caches them. */
export async function textWriter(doc) {
  const L = await loadPdfLib();
  const std = new Map(), custom = new Map();
  let fkRegistered = false;
  const stdFont = (name) => { if (!std.has(name)) { const f = doc.embedStandardFont(L.StandardFonts[name]); std.set(name, { font: f, set: new Set(f.getCharacterSet()) }); } return std.get(name); };
  async function customFont(file) {
    if (!custom.has(file)) custom.set(file, (async () => {
      const { bytes, fk } = await fontFile(file);
      if (!fkRegistered) { doc.registerFontkit(await loadFontkit()); fkRegistered = true; }
      return { font: await doc.embedFont(bytes, { subset: true }), fk };
    })());
    return custom.get(file);
  }
  /** Candidate faces for a family/style, in preference order: [{ key, covers(cp), get() -> PDFFont }] */
  async function faces(family, bold, italic) {
    const out = []; const seen = new Set();
    const add = async (name, preferDeva) => {
      const fam = FAMILIES[name]; if (!fam || seen.has(name)) return; seen.add(name);
      if (fam.std) {
        const k = fam.std[(bold ? 1 : 0) + (italic ? 2 : 0)]; const s = stdFont(k);
        out.push({ key: k, covers: (cp) => s.set.has(cp), font: s.font });
      } else {
        for (const sub of fam.subsets) {
          const f = fileName(fam, sub, bold, italic);
          const { fk } = await fontFile(f);
          out.push({ key: f, covers: (cp) => fk.hasGlyphForCodePoint(cp), file: f });
        }
      }
      if (fam.fb) await add(fam.fb);
    };
    await add(family in FAMILIES ? family : 'Helvetica');
    await add(FAMILIES[family]?.serif ? 'Noto Serif Devanagari' : 'Noto Sans Devanagari');
    await add('Noto Sans');
    return out;
  }
  /** Split text into runs: [{ text, font }] */
  async function runs(text, { family = 'Helvetica', bold = false, italic = false } = {}) {
    const fl = await faces(family, bold, italic);
    const out = []; let cur = null;
    for (const ch of String(text).normalize('NFC')) {
      const cp = ch.codePointAt(0);
      if (cp === 10 || cp === 13) continue;
      let face = null;
      if (cur && (isMark(cp) || isNeutral(ch)) && cur.face.covers(cp)) face = cur.face;
      else face = fl.find(f => f.covers(cp));
      if (!face) { const q = fl.find(f => f.covers(63)); if (!q) continue; face = q; if (cur?.face === q) { cur.text += '?'; continue; } out.push(cur = { face, text: '?' }); continue; }
      if (cur && cur.face === face) cur.text += ch; else out.push(cur = { face, text: ch });
    }
    for (const r of out) r.font = r.face.font || (await customFont(r.face.file)).font;
    return out.map(r => ({ text: r.text, font: r.font }));
  }
  const widthOf = (rs, size) => rs.reduce((s, r) => s + r.font.widthOfTextAtSize(r.text, size), 0);
  /** Draw text with its left baseline at (x, y) in user space. rotate in degrees (counter-clockwise). */
  async function draw(page, text, { x, y, size = 12, color = [0, 0, 0], family, bold, italic, rotate = 0, opacity = 1 }) {
    const rs = await runs(text, { family, bold, italic });
    const rad = rotate * Math.PI / 180, cos = Math.cos(rad), sin = Math.sin(rad);
    let dx = 0;
    for (const r of rs) {
      page.drawText(r.text, { x: x + dx * cos, y: y + dx * sin, size, font: r.font, color: L.rgb(...color), rotate: L.degrees(rotate), opacity });
      dx += r.font.widthOfTextAtSize(r.text, size);
    }
    return dx;
  }
  async function measure(text, size, opts) { return widthOf(await runs(text, opts), size); }
  return { runs, draw, measure, widthOf };
}

/** Prepare a page's CSS font-face for an on-screen editor (fonts.css is loaded by pdf.html). */
export function cssFor(family, bold, italic) {
  return { fontFamily: cssFamily(family), fontWeight: bold ? 700 : 400, fontStyle: italic ? 'italic' : 'normal' };
}

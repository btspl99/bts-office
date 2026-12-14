/* BTS PDF — "All tools": a searchable grid of every PDF tool, grouped like Acrobat's tools centre. */
import { S, $, $$, esc } from './state.js';

export const TOOLS = [
  ['Edit', [
    ['edit-pdf', 'pencil-line', 'Edit text & images', 'Change text, move or delete pictures'],
    ['edit-add-text', 'type', 'Add text', 'Type new text anywhere, any font'],
    ['add-image', 'image-plus', 'Add picture', 'Photo, stamp or logo'],
    ['link-tool', 'link', 'Links', 'Link to a website or a page'],
    ['add-bookmark', 'bookmark-plus', 'Bookmarks', 'Build a table of contents'],
  ]],
  ['Protect', [
    ['redact-tool', 'square-x', 'Redact', 'Remove private information for good'],
    ['protect', 'lock', 'Protect with password', 'AES-256 password and permissions'],
    ['unprotect', 'lock-open', 'Remove password', 'When you know the password'],
    ['flatten', 'layers-2', 'Flatten', 'Lock forms and comments into the page'],
  ]],
  ['Page design', [
    ['watermark', 'stamp', 'Watermark', 'Text or picture across pages'],
    ['header-footer', 'panel-top', 'Header & footer', 'Date, file name, page numbers'],
    ['page-numbers', 'list-ordered', 'Page numbers', '“Page 1 of 10” and more'],
    ['bates', 'hash', 'Bates numbering', 'Unique numbers for legal files'],
    ['crop', 'crop', 'Crop pages', 'Cut away margins'],
    ['resize-pages', 'scaling', 'Resize pages', 'A4, Letter, Legal…'],
  ]],
  ['Organize', [
    ['organize', 'layout-grid', 'Organize pages', 'Reorder, rotate, delete'],
    ['combine', 'combine', 'Combine PDFs', 'Join files into one'],
    ['split', 'scissors', 'Split', 'Into several files'],
    ['extract', 'file-output', 'Extract pages', 'Save some pages'],
  ]],
  ['Convert', [
    ['to-word', 'file-type', 'PDF to Word', 'Editable .docx'],
    ['to-excel', 'sheet', 'PDF to Excel', 'Tables to .xlsx'],
    ['to-pptx', 'presentation', 'PDF to PowerPoint', 'A slide per page'],
    ['to-images', 'images', 'PDF to pictures', 'PNG or JPEG, any resolution'],
    ['img2pdf', 'file-image', 'Pictures to PDF', 'Photos and scans into a PDF'],
  ]],
  ['Review & more', [
    ['compare', 'git-compare', 'Compare PDFs', 'See what changed between versions'],
    ['read-aloud', 'audio-lines', 'Read aloud', 'Listen to the page'],
    ['form-fill', 'text-cursor-input', 'Fill form', 'Type into form boxes'],
    ['sign', 'signature', 'Sign', 'Draw, type or upload'],
    ['compress', 'shrink', 'Compress', 'Make the file smaller'],
    ['ocr', 'scan-text', 'Recognize text', 'Make scans searchable'],
  ]],
];
const NODOC_OK = new Set(['img2pdf']);

let root = null;
export function open() {
  if (root) return close();
  root = document.createElement('div'); root.id = 'tools-hub'; root.setAttribute('role', 'dialog'); root.setAttribute('aria-label', 'All tools');
  root.innerHTML = `<div class="th-inner">
    <header><h2>All tools</h2><div class="th-search">${icon('search', 16)}<input placeholder="Find a tool, e.g. “watermark”" spellcheck="false" aria-label="Find a tool"></div><button class="rb" data-th-close title="Close (Esc)">${icon('x', 18)}</button></header>
    <div class="th-body">${TOOLS.map(([g, list]) => `<section><h3>${esc(g)}</h3><div class="th-grid">${list.map(([cmd, ic, t, d]) => `<button class="th-card" data-cmd="${cmd}" ${!S.doc && !NODOC_OK.has(cmd) ? 'data-needs-doc' : ''} data-q="${esc((t + ' ' + d + ' ' + g).toLowerCase())}"><span class="th-ic">${icon(ic, 22)}</span><b>${esc(t)}</b><small>${esc(d)}</small></button>`).join('')}</div></section>`).join('')}
    <p class="th-none" hidden>No tool matches. Try another word.</p></div></div>`;
  $('#viewer-wrap').appendChild(root);
  const inp = $('input', root);
  inp.addEventListener('input', () => {
    const q = inp.value.trim().toLowerCase(); let any = false;
    $$('.th-card', root).forEach(c => { const ok = !q || q.split(/\s+/).every(w => c.dataset.q.includes(w)); c.hidden = !ok; any ||= ok; });
    $$('section', root).forEach(sec => sec.hidden = !$$('.th-card', sec).some(c => !c.hidden));
    $('.th-none', root).hidden = any;
  });
  inp.addEventListener('keydown', e => { if (e.key === 'Enter') { const c = $$('.th-card', root).find(x => !x.hidden); if (c) c.click(); } if (e.key === 'ArrowDown') { e.preventDefault(); $$('.th-card', root).find(x => !x.hidden)?.focus(); } });
  root.addEventListener('click', e => {
    if (e.target.closest('[data-th-close]') || e.target === root) return close();
    const c = e.target.closest('.th-card'); if (!c) return;
    if (c.hasAttribute('data-needs-doc')) { e.stopPropagation(); close(); BTS.toast('Open a PDF first'); return; }
    setTimeout(close, 0);   // the shell runs the command (data-cmd) on this same click
  });
  root.addEventListener('keydown', e => {
    if (e.key === 'Escape') { e.preventDefault(); e.stopPropagation(); close(); }
    const cards = $$('.th-card', root).filter(x => !x.hidden); const i = cards.indexOf(document.activeElement);
    if (i >= 0 && ['ArrowRight', 'ArrowLeft', 'ArrowDown', 'ArrowUp'].includes(e.key)) {
      e.preventDefault(); const cols = Math.max(1, Math.round(root.querySelector('.th-grid').clientWidth / 190));
      const d = { ArrowRight: 1, ArrowLeft: -1, ArrowDown: cols, ArrowUp: -cols }[e.key];
      (cards[Math.max(0, Math.min(cards.length - 1, i + d))] || cards[0]).focus();
    }
  });
  inp.focus();
}
export function close() { root?.remove(); root = null; }
export const isOpen = () => !!root;

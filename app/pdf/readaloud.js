/* BTS PDF — Read aloud with the system's speech voices (Web Speech speechSynthesis; Windows has offline voices,
 * including Hindi "Kalpana"/"Hemant" when the Hindi language pack is installed). Reads the selected text, or the
 * current page and then the following pages, highlighting the sentence being read. Picks a Hindi/Marathi voice
 * for Devanagari text. */
import { S, $, esc } from './state.js';
import * as V from './viewer.js';
import { pageString, rangeBoxes } from './textgeo.js';
import { DEVA } from './fonts.js';

const R = { on: false, paused: false, chunks: [], at: 0, page: -1, follow: true, rate: 1, voiceName: '', token: 0 };
try { const s = JSON.parse(localStorage.getItem('bts-pdf-read') || '{}'); R.rate = s.rate || 1; R.voiceName = s.voice || ''; } catch {}
const synth = () => window.speechSynthesis;
export const supported = () => !!window.speechSynthesis;
export const active = () => R.on;

function voices() { return synth()?.getVoices() || []; }
export function pickVoice(text) {
  const vs = voices(); if (!vs.length) return null;
  if (DEVA.test(text)) {
    const marathi = /\b(आहे|आणि|नाही|मध्ये|आम्ही)\b/.test(text);
    return vs.find(v => marathi && /^mr/i.test(v.lang)) || vs.find(v => /^hi/i.test(v.lang) && v.localService) || vs.find(v => /^hi/i.test(v.lang)) || vs.find(v => /^mr/i.test(v.lang)) || null;
  }
  return vs.find(v => v.name === R.voiceName) || vs.find(v => v.default) || vs.find(v => /^en/i.test(v.lang)) || vs[0];
}

/** Split text into sentence chunks with their character ranges. */
export function sentences(str, base = 0) {
  const out = []; const re = /[^.!?।॥\n]+(?:[.!?।॥]+|\n|$)/g; let m;
  while ((m = re.exec(str))) {
    const t = m[0].replace(/\s+/g, ' ').trim(); if (!t || !/[\p{L}\p{N}]/u.test(t)) continue;
    if (t.length > 220) { // long runs without punctuation: split at commas/spaces
      let s = m.index; for (const part of m[0].match(/.{1,200}(\s|,|$)/gs) || []) { out.push({ t: part.replace(/\s+/g, ' ').trim(), s: base + s, e: base + s + part.length }); s += part.length; }
    } else out.push({ t, s: base + m.index, e: base + m.index + m[0].length });
  }
  return out;
}

async function loadPage(i) {
  const tc = await V.getText(i);
  const ps = pageString(tc);
  return sentences(ps.str).map(c => ({ ...c, p: i, ps }));
}

export async function start({ selection = true } = {}) {
  if (!S.doc) return;
  if (!supported()) return BTS.toast('Read aloud isn’t available on this computer', { error: true });
  stop(true);
  R.on = true; R.paused = false; R.token++;
  const sel = selection ? getSelection()?.toString().trim() : '';
  if (sel) { R.chunks = sentences(sel).map(c => ({ ...c, p: -1 })); R.follow = false; R.page = S.cur; }
  else { R.page = S.cur; R.chunks = await loadPage(R.page); R.follow = true; }
  R.at = 0;
  bar();
  if (!R.chunks.length) {
    if (R.follow) return nextPage();
    stop(); return BTS.toast('There is no text to read on this page' + ' — if it is a scan, use Recognize text first', { ms: 3500 });
  }
  speak();
}
async function nextPage() {
  const tok = R.token;
  while (R.page < S.pages.length - 1) {
    R.page++; const ch = await loadPage(R.page); if (tok !== R.token) return;
    if (ch.length) { R.chunks = ch; R.at = 0; V.goTo(R.page); bar(); return speak(); }
  }
  stop(); BTS.toast('Finished reading');
}
function speak() {
  const tok = R.token;
  const c = R.chunks[R.at]; if (!c) return R.follow ? nextPage() : (stop(), undefined);
  const u = new SpeechSynthesisUtterance(c.t);
  const v = pickVoice(c.t); if (v) { u.voice = v; u.lang = v.lang; } else if (DEVA.test(c.t)) u.lang = 'hi-IN';
  u.rate = R.rate;
  u.onend = () => { if (tok !== R.token || R.paused) return; R.at++; speak(); };
  u.onerror = (e) => {
    if (tok !== R.token || e.error === 'interrupted' || e.error === 'canceled') return;
    if (['synthesis-failed', 'synthesis-unavailable', 'audio-hardware', 'audio-busy', 'not-allowed', 'voice-unavailable'].includes(e.error)) {
      stop(); BTS.toast('Read aloud couldn’t start: no speech voice is working on this computer. On Windows, add voices in Settings ▸ Time & language ▸ Speech.', { error: true, ms: 6000 }); return;
    }
    console.warn('speech', e.error); R.at++; speak();
  };
  highlight(c);
  synth().speak(u);
  bar();
}
function highlight(c) {
  document.querySelectorAll('.raLayer').forEach(l => l.remove());
  if (!c || c.p < 0) return;
  const p = S.pages[c.p]; if (!p) return;
  const boxes = rangeBoxes(c.ps, c.s, c.e); if (!boxes.length) return;
  const l = document.createElement('div'); l.className = 'raLayer';
  l.innerHTML = boxes.map(b => { const a = p.vp1.convertToViewportPoint(b[0], b[1]), d = p.vp1.convertToViewportPoint(b[2], b[3]); return `<i style="left:${Math.min(a[0], d[0]) / p.vp1.width * 100}%;top:${Math.min(a[1], d[1]) / p.vp1.height * 100}%;width:${Math.abs(a[0] - d[0]) / p.vp1.width * 100}%;height:${Math.abs(a[1] - d[1]) / p.vp1.height * 100}%"></i>`; }).join('');
  p.el.appendChild(l);
  // keep the sentence in view
  const r = l.firstElementChild.getBoundingClientRect(), vr = $('#viewer').getBoundingClientRect();
  if (r.top < vr.top + 40 || r.bottom > vr.bottom - 80) $('#viewer').scrollTop += r.top - vr.top - vr.height / 3;
}
export function pause() {
  if (!R.on) return;
  if (R.paused) { R.paused = false; speak(); }      // restart the sentence (resume() is unreliable on some voices)
  else { R.paused = true; R.token++; synth().cancel(); }
  bar();
}
export function stop(quiet) {
  R.token++; R.on = false; R.paused = false;
  try { synth()?.cancel(); } catch {}
  document.querySelectorAll('.raLayer').forEach(l => l.remove());
  if (!quiet) bar(); else $('#ra-bar')?.remove();
}
function skip(d) { if (!R.on) return; R.token++; synth().cancel(); R.paused = false; R.at = Math.max(0, Math.min(R.chunks.length - 1, R.at + d)); speak(); }

function bar() {
  let b = $('#ra-bar');
  if (!R.on) { b?.remove(); return; }
  if (!b) {
    b = document.createElement('div'); b.id = 'ra-bar'; b.setAttribute('role', 'toolbar'); b.setAttribute('aria-label', 'Read aloud');
    b.innerHTML = `<span class="ra-ic">${icon('audio-lines', 18)}</span><span class="ra-msg"></span>
      <button class="rb" data-ra="back" title="Previous sentence">${icon('skip-back', 16)}</button>
      <button class="rb" data-ra="pause" title="Pause / continue"></button>
      <button class="rb" data-ra="fwd" title="Next sentence">${icon('skip-forward', 16)}</button>
      <select class="rsel" data-ra="rate" title="Speed">${[0.75, 0.9, 1, 1.15, 1.3, 1.6].map(r => `<option value="${r}">${r}×</option>`).join('')}</select>
      <select class="rsel" data-ra="voice" title="Voice"></select>
      <button class="rb" data-ra="stop" title="Stop (Esc)">${icon('square', 15)}</button>`;
    b.addEventListener('click', e => { const k = e.target.closest('button[data-ra]')?.dataset.ra; if (k === 'pause') pause(); if (k === 'stop') stop(); if (k === 'back') skip(-1); if (k === 'fwd') skip(1); });
    b.addEventListener('change', e => {
      const k = e.target.dataset.ra;
      if (k === 'rate') R.rate = +e.target.value; if (k === 'voice') R.voiceName = e.target.value;
      try { localStorage.setItem('bts-pdf-read', JSON.stringify({ rate: R.rate, voice: R.voiceName })); } catch {}
      if (!R.paused) skip(0);
    });
    $('#viewer-wrap').appendChild(b);
    const fill = () => { const sel = $('[data-ra="voice"]', b); const vs = voices(); sel.innerHTML = vs.length ? vs.map(v => `<option value="${esc(v.name)}">${esc(v.name.replace(/^Microsoft /, ''))} (${esc(v.lang)})</option>`).join('') : '<option value="">System voice</option>'; const cur = pickVoice(R.chunks[R.at]?.t || ''); if (cur) sel.value = cur.name; };
    fill(); if (synth()) synth().onvoiceschanged = fill;
  }
  $('[data-ra="rate"]', b).value = String(R.rate);
  $('[data-ra="pause"]', b).innerHTML = icon(R.paused ? 'play' : 'pause', 16);
  const c = R.chunks[R.at];
  $('.ra-msg', b).textContent = c?.p >= 0 ? `Reading page ${c.p + 1}${R.paused ? ' · paused' : ''}` : `Reading the selection${R.paused ? ' · paused' : ''}`;
  if (c && DEVA.test(c.t) && !voices().some(v => /^(hi|mr)/i.test(v.lang))) $('.ra-msg', b).textContent += ' · no Hindi voice installed';
}
document.addEventListener('keydown', e => { if (R.on && e.key === 'Escape' && !e.target.closest?.('.modal')) stop(); });

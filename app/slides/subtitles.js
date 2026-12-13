/* BTS Slides 1.4 — Live subtitles in the slide show (Slide Show ▸ Subtitles, the CC button in the show, or J).
 * Uses the offline voice engine (window.BTSVoice, common/voice.js): BTSVoice types what it hears into the last focused
 * text box, so the show gets a hidden text box inside it; whatever arrives there is shown as captions at the bottom or
 * top of the screen, together with the words still being recognised. English (India) and Hindi; three text sizes.
 * Settings: localStorage 'bts-subs' = { lang, pos:'bottom'|'top', size:'s'|'m'|'l', auto }.
 */
(function () {
  const $ = (s, r = document) => r.querySelector(s);
  const X = window.SLX = window.SLX || { cmd: {}, ribbon: [] };
  const U = window.SLSubs = {};
  const get = () => { try { return Object.assign({ lang: 'en-in', pos: 'bottom', size: 'm', auto: false }, JSON.parse(localStorage.getItem('bts-subs') || '{}')); } catch { return { lang: 'en-in', pos: 'bottom', size: 'm', auto: false }; } };
  const set = (p) => { const o = Object.assign(get(), p); try { localStorage.setItem('bts-subs', JSON.stringify(o)); } catch { } return o; };
  U.settings = get;

  let cur = null; // { show, box, sink, lines, obs, pobs, t }
  function render() {
    if (!cur) return;
    const fin = cur.sink.textContent.replace(/\s+/g, ' ').trim();
    const part = (document.querySelector('.bts-voice .partial') || {}).textContent || '';
    const st = window.BTSVoice && BTSVoice.isOn();
    const partial = st && part && !/^Click in your document/.test(part) ? part : '';
    // keep the last ~2 lines: about 110 characters of final text
    let text = fin.length > 110 ? '…' + fin.slice(-110).replace(/^\S*\s/, '') : fin;
    cur.box.querySelector('.subs-text').innerHTML = (text ? BTS.esc(text) : '') + (partial ? ` <span class="subs-partial">${BTS.esc(partial)}</span>` : '');
    const busy = !st && !text && !partial;
    cur.box.classList.toggle('waiting', busy);
    if (busy) { const panel = document.querySelector('.bts-voice .st b'); cur.box.querySelector('.subs-text').textContent = panel ? panel.textContent : 'Starting subtitles…'; }
    cur.box.classList.toggle('empty', !busy && !text && !partial);
    // forget old text so the box never grows without end (the caret stays at the end)
    if (fin.length > 600) { cur.sink.textContent = fin.slice(-120); const r = document.createRange(); r.selectNodeContents(cur.sink); r.collapse(false); const s = getSelection(); if (document.activeElement === cur.sink) { s.removeAllRanges(); s.addRange(r); } }
  }
  U.start = (show) => {
    if (cur) return;
    if (!window.BTSVoice) { BTS.toast('Subtitles need the voice engine', { error: true }); return; }
    const o = get();
    const box = document.createElement('div'); box.className = `subs-box pos-${o.pos} size-${o.size} waiting`; box.setAttribute('aria-live', 'polite');
    box.innerHTML = '<div class="subs-text">Starting subtitles…</div>';
    const sink = document.createElement('div'); sink.className = 'subs-sink'; sink.contentEditable = 'true'; sink.setAttribute('aria-hidden', 'true'); sink.spellcheck = false;
    // keys pressed while the hidden box has focus still drive the show (they bubble to #show), but never type into it
    sink.addEventListener('keydown', (e) => { if (!e.ctrlKey && !e.metaKey && (e.key.length === 1 || e.key === 'Enter' || e.key === 'Backspace' || e.key === 'Delete')) e.preventDefault(); });
    sink.addEventListener('paste', (e) => e.preventDefault());
    (show.root.querySelector('.show-viewport') || show.root).appendChild(box); show.root.appendChild(sink);
    document.body.classList.add('subs-on');
    cur = { show, box, sink };
    cur.obs = new MutationObserver(render); cur.obs.observe(sink, { childList: true, characterData: true, subtree: true });
    cur.pobs = new MutationObserver(render); cur.t = setInterval(() => { const p = document.querySelector('.bts-voice'); if (p && !cur.pobsOn) { cur.pobs.observe(p, { childList: true, characterData: true, subtree: true, attributes: true }); cur.pobsOn = true; } render(); }, 400);
    sink.focus({ preventScroll: true });
    BTSVoice.start(o.lang);
    show.subs = true; mark(show);
  };
  U.stop = () => {
    if (!cur) return;
    const show = cur.show; cur.obs.disconnect(); cur.pobs.disconnect(); clearInterval(cur.t);
    try { BTSVoice.close(); } catch { }
    cur.box.remove(); cur.sink.remove(); document.body.classList.remove('subs-on');
    cur = null; show.subs = false; mark(show);
    if (show.on && show.root) show.root.focus();
  };
  U.isOn = () => !!cur;
  function mark(show) { if (show.root) show.root.querySelectorAll('[data-a="subs"]').forEach(b => b.classList.toggle('on', !!show.subs)); }
  U.apply = () => { if (!cur) return; const o = get(); cur.box.className = cur.box.className.replace(/pos-\w+/, 'pos-' + o.pos).replace(/size-\w+/, 'size-' + o.size); };

  const prevBar = FX.onBarAction;
  FX.onBarAction = (a, b, show) => {
    if (a === 'subs') { if (cur) U.stop(); else U.start(show); return true; }
    return prevBar ? prevBar(a, b, show) : false;
  };
  const prevEnd = FX.onShowEnd;
  FX.onShowEnd = (ink, show) => { U.stop(); if (prevEnd) return prevEnd(ink, show); };
  // the voice engine refocuses its text box after every phrase; give focus back to the show after a click elsewhere
  const prevSlide = FX.onShowSlide;
  FX.onShowSlide = (i, show) => {
    if (prevSlide) prevSlide(i, show);
    if (show.visits.length === 1 && get().auto && !cur && !show.rehearse) setTimeout(() => show.on && U.start(show), 300);
  };

  /* ---------- ribbon: Slide Show ▸ Captions & Subtitles ---------- */
  X.cmd['subs-lang'] = (el) => { set({ lang: el.value }); if (cur) { try { BTSVoice.stop(); } catch { } BTSVoice.start(el.value); } };
  X.cmd['subs-pos'] = (el) => { set({ pos: el.value }); U.apply(); };
  X.cmd['subs-size'] = (el) => { set({ size: el.value }); U.apply(); };
  X.cmd['subs-auto'] = (el) => set({ auto: el.checked });
  X.cmd['subs-start'] = () => { FX.start(SL.cur, { allowHidden: true }); setTimeout(() => FX.show.on && U.start(FX.show), 500); };
  X.ribbon.push(() => {
    const o = get(); const l = $('#subs-lang'), p = $('#subs-pos'), s = $('#subs-size'), a = $('#subs-auto');
    if (l && document.activeElement !== l) l.value = o.lang; if (p && document.activeElement !== p) p.value = o.pos; if (s && document.activeElement !== s) s.value = o.size; if (a) a.checked = !!o.auto;
  });
})();

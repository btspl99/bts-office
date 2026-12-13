/* BTS Slides 1.4 — Video and audio on slides: Insert ▸ Video / Audio (from a file, or recorded with the camera and
 * microphone) and Insert ▸ Screen Recording (a screen or window, optionally with the microphone).
 * el = { type:'video'|'audio', src: asset id (data URL), poster: asset id (video: first frame), loop, autoplay }
 * In the editor a video shows its first frame; in the slide show it plays with the usual controls (autoplay = starts
 * when the slide appears). Audio shows a speaker button that plays / pauses.
 * Recording prefers MP4 (H.264/AAC) so PowerPoint can play the clip; when this computer can only record WebM the file
 * still round-trips with BTS Slides, but PowerPoint may not play it.
 * Screen sources come from Electron's desktopCapturer through the main process: bts.ext('capture-sources') (needs the
 * small main/capture.js module described in the 1.4 notes); without it Chromium's getDisplayMedia is tried.
 */
(function () {
  const $ = (s, r = document) => r.querySelector(s);
  const esc = (s) => BTS.esc(s);
  const X = window.SLX = window.SLX || { cmd: {}, ribbon: [] };
  const R = window.SLMedia = {};
  const P = () => SL.pres, S = () => SL.slide();
  const f2 = (n) => Math.round(n * 100) / 100;
  const fmt = (ms) => { const t = Math.max(0, Math.floor(ms / 1000)); return Math.floor(t / 60) + ':' + String(t % 60).padStart(2, '0'); };

  /* ---------- object URLs for playback (data URLs of long videos are slow to seek) ---------- */
  const urls = {};
  R.url = (id) => {
    if (!id) return ''; if (urls[id]) return urls[id];
    const d = SL.assetURL(id); if (!d) return '';
    try { const m = /^data:([^;,]+)(;base64)?,/.exec(d); const bin = atob(d.slice(m[0].length)); const a = new Uint8Array(bin.length); for (let i = 0; i < bin.length; i++) a[i] = bin.charCodeAt(i); return (urls[id] = URL.createObjectURL(new Blob([a], { type: m[1] }))); } catch { return d; }
  };

  /* ---------- rendering ---------- */
  SL.renderers.video = (d, el, pres, opts) => {
    const poster = el.poster ? SL.assetURL(el.poster) : '';
    if (opts.editor || !opts.animHidden || !FX.show.on) { // pictures everywhere except the live slide show
      d.innerHTML = `<div class="media-poster" style="${poster ? `background-image:url('${poster}')` : ''}">${!poster ? icon('film', 40) : ''}<span class="media-badge">${icon('play', 18)}</span></div>`;
      return;
    }
    d.innerHTML = `<video src="${R.url(el.src)}" ${poster ? `poster="${poster}"` : ''} controls playsinline preload="metadata" ${el.loop ? 'loop' : ''} ${el.autoplay ? 'data-autoplay="1"' : ''}></video>`;
  };
  SL.renderers.audio = (d, el, pres, opts) => {
    const show = !opts.editor && !!opts.animHidden && FX.show.on;
    d.innerHTML = `<button class="media-audio" tabindex="-1" title="${show ? 'Play or pause' : 'Audio'}">${icon('volume-2', Math.max(16, Math.min(el.w, el.h) * .5))}</button>${show ? `<audio src="${R.url(el.src)}" preload="auto" ${el.loop ? 'loop' : ''} ${el.autoplay ? 'data-autoplay="1"' : ''}></audio>` : ''}`;
  };
  // slide show: media keeps its own clicks; autoplay when the slide is shown; stop when it leaves
  const prevClick = FX.onShowClick;
  FX.onShowClick = (e, show) => {
    if (e.target.closest('.show-slide video')) return true;
    const a = e.target.closest('.show-slide > .el-audio'); if (a) { const au = a.querySelector('audio'); if (au) { if (au.paused) au.play().catch(() => { }); else au.pause(); a.classList.toggle('playing', !au.paused); } return true; }
    return prevClick ? prevClick(e, show) : false;
  };
  const prevSlide = FX.onShowSlide;
  FX.onShowSlide = (i, show) => {
    if (prevSlide) prevSlide(i, show);
    if (!show.root) return;
    show.root.querySelectorAll('video, audio').forEach(m => { try { m.pause(); } catch { } });
    setTimeout(() => { if (!show.on) return; const n = show.root.querySelector('.show-stage .show-slide:last-child'); n && n.querySelectorAll('[data-autoplay]').forEach(m => m.play().catch(() => { })); }, 450);
  };

  /* ---------- inserting ---------- */
  const firstFrame = (url) => new Promise((res) => {
    const v = document.createElement('video'); v.muted = true; v.preload = 'auto'; v.src = url;
    const done = (r) => { v.removeAttribute('src'); try { v.load(); } catch { } res(r); };
    v.onloadeddata = () => { v.currentTime = Math.min(.5, (v.duration || 1) / 10); };
    v.onseeked = () => { try { const c = document.createElement('canvas'); c.width = v.videoWidth || 640; c.height = v.videoHeight || 360; c.getContext('2d').drawImage(v, 0, 0, c.width, c.height); done({ poster: c.toDataURL('image/jpeg', .85), w: c.width, h: c.height }); } catch { done({ w: v.videoWidth, h: v.videoHeight }); } };
    v.onerror = () => done({}); setTimeout(() => done({}), 8000);
  });
  const blobToDataURL = (b) => new Promise((res, rej) => { const r = new FileReader(); r.onload = () => res(r.result); r.onerror = rej; r.readAsDataURL(b); });
  R.insert = async (blob, kind, name) => {
    const url = await blobToDataURL(blob); const W = SL.W(P()), H = SL.H(P());
    let el;
    if (kind === 'video') {
      const ff = await firstFrame(URL.createObjectURL(blob));
      const ar = ff.w && ff.h ? ff.h / ff.w : 9 / 16; let w = Math.min(W * .62, (H * .7) / ar); const h = w * ar;
      el = SL.newElement('video', { x: f2((W - w) / 2), y: f2((H - h) / 2), w: f2(w), h: f2(h), src: SL.addAsset(url), poster: ff.poster ? SL.addAsset(ff.poster) : null, name: name || 'Video' });
    } else el = SL.newElement('audio', { x: W - 140, y: H - 140, w: 72, h: 72, src: SL.addAsset(url), name: name || 'Audio' });
    S().elements.push(el); E.sel = [el.id]; SL.commit(); E.renderAll();
    if (!/mp4|mpeg|m4a|wav/.test(blob.type)) BTS.toast(`Inserted. Note: this ${kind} is ${blob.type.split(';')[0] || 'WebM'}; PowerPoint may not play it, BTS Slides will.`, { ms: 4500 });
    else BTS.toast(kind === 'video' ? 'Video inserted · it plays in the slide show' : 'Audio inserted · click the speaker in the slide show to play');
    return el;
  };
  X.cmd['insert-video-file'] = async () => { const f = await BTS.pickFile('video/mp4,video/webm,video/quicktime,.mp4,.webm,.m4v,.mov'); if (!f) return; await R.insert(new Blob([f.data], { type: mimeOf(f.name, 'video') }), 'video', f.name.replace(/\.\w+$/, '')); };
  X.cmd['insert-audio-file'] = async () => { const f = await BTS.pickFile('audio/*,.mp3,.m4a,.wav,.ogg,.webm'); if (!f) return; await R.insert(new Blob([f.data], { type: mimeOf(f.name, 'audio') }), 'audio', f.name.replace(/\.\w+$/, '')); };
  const mimeOf = (n, k) => ({ mp4: 'video/mp4', m4v: 'video/mp4', mov: 'video/quicktime', webm: k + '/webm', mp3: 'audio/mpeg', m4a: 'audio/mp4', wav: 'audio/wav', ogg: 'audio/ogg' })[(n.split('.').pop() || '').toLowerCase()] || k + '/mp4';
  X.cmd['video-menu'] = (a) => BTS.menu(a, [{ label: 'Video from this PC…', icon: 'file-video', action: () => X.cmd['insert-video-file']() }, { label: 'Record with camera…', icon: 'webcam', action: () => X.cmd['record-video']() }, { label: 'Screen recording…', icon: 'screen-share', action: () => X.cmd['record-screen']() }]);
  X.cmd['audio-menu'] = (a) => BTS.menu(a, [{ label: 'Audio from this PC…', icon: 'music', action: () => X.cmd['insert-audio-file']() }, { label: 'Record audio…', icon: 'mic', action: () => X.cmd['record-audio']() }]);

  /* ---------- recorder ---------- */
  const vMime = (audio) => (X.videoMime ? X.videoMime(1080, audio) : '') || 'video/webm';
  const aMime = () => ['audio/mp4;codecs=mp4a.40.2', 'audio/mp4', 'audio/webm;codecs=opus', 'audio/webm'].find(m => window.MediaRecorder && MediaRecorder.isTypeSupported(m)) || '';
  const errText = (e) => /NotAllowed|Permission/i.test(e.name) ? 'BTS Office is not allowed to use it. Turn on camera, microphone or screen recording access for desktop apps in your computer’s privacy settings.' : /NotFound|Overconstrained/i.test(e.name) ? 'No device was found. Plug one in and try again.' : /NotReadable|TrackStart/i.test(e.name) ? 'The device is busy. Close other apps that use it and try again.' : (e.message || e.name || String(e));
  async function mic(id) { return navigator.mediaDevices.getUserMedia({ audio: Object.assign({ echoCancellation: true, noiseSuppression: true }, id ? { deviceId: { exact: id } } : {}) }); }
  /* opts: { kind:'video'|'audio'|'screen', getStream: async (o) => MediaStream, mime } → Blob | null */
  async function recorder(opts) {
    const devs = await navigator.mediaDevices.enumerateDevices().catch(() => []);
    const mics = devs.filter(d => d.kind === 'audioinput'), cams = devs.filter(d => d.kind === 'videoinput');
    let stream = null, rec = null, chunks = [], t0 = 0, timer = 0, blob = null, root = null, meterRaf = 0, actx = null;
    const stopStream = () => { if (stream) stream.getTracks().forEach(t => t.stop()); stream = null; cancelAnimationFrame(meterRaf); if (actx) { actx.close().catch(() => { }); actx = null; } };
    const body = document.createElement('div'); body.className = 'rec-dlg';
    body.innerHTML = `${opts.kind !== 'audio' ? '<div class="rec-view"><video muted playsinline autoplay></video><div class="rec-dot"><i></i><b>0:00</b></div></div>' : '<div class="rec-audio"><div class="rec-meter"><i></i></div><div class="rec-dot"><i></i><b>0:00</b></div></div>'}
      <div class="rec-opts">${opts.kind === 'video' ? `<div class="field"><label>Camera</label><select data-k="cam">${cams.map(c => `<option value="${c.deviceId}">${esc(c.label || 'Camera')}</option>`).join('') || '<option value="">Default camera</option>'}</select></div>` : ''}
        ${opts.kind === 'screen' ? `<div class="field"><label>Recording</label><div class="rec-src">${esc(opts.sourceName || 'Screen')}</div></div><label class="check"><input type="checkbox" data-k="useMic" checked> Record my microphone too</label>` : ''}
        <div class="field"><label>Microphone</label><select data-k="mic">${opts.kind === 'video' || opts.kind === 'screen' ? '<option value="none">No sound</option>' : ''}${mics.map(m => `<option value="${m.deviceId}" ${m.deviceId === 'default' ? 'selected' : ''}>${esc(m.label || 'Microphone')}</option>`).join('') || '<option value="">Default microphone</option>'}</select></div></div>
      <div class="rec-acts"><button class="btn primary" data-a="rec">${icon('circle', 14)} Start recording</button><button class="btn" data-a="stop" disabled>${icon('square', 14)} Stop</button><span class="rec-st">Ready</span></div>
      <video class="rec-play" controls hidden></video><audio class="rec-play-a" controls hidden></audio>`;
    if (opts.kind === 'screen') { const ms = body.querySelector('[data-k=mic]'); if (ms.options.length > 1) ms.selectedIndex = 1; }
    const live = () => body.querySelector('.rec-view video'), st = (t) => body.querySelector('.rec-st').textContent = t;
    const meter = () => { const tr = stream && stream.getAudioTracks()[0]; const bar = body.querySelector('.rec-meter i'); if (!tr || !bar) return; actx = new AudioContext(); const an = actx.createAnalyser(); actx.createMediaStreamSource(new MediaStream([tr])).connect(an); const d = new Uint8Array(an.fftSize); const loop = () => { an.getByteTimeDomainData(d); let m = 0; for (const v of d) m = Math.max(m, Math.abs(v - 128)); bar.style.width = Math.min(100, m / 128 * 260) + '%'; meterRaf = requestAnimationFrame(loop); }; loop(); };
    const open = async () => {
      stopStream();
      const o = {}; body.querySelectorAll('[data-k]').forEach(i => o[i.dataset.k] = i.type === 'checkbox' ? i.checked : i.value);
      try { stream = await opts.getStream(o); } catch (e) { st('Couldn’t start: ' + (opts.kind === 'screen' && /NotSupported/i.test(e.name) ? 'screen capture is not available in this version of the desktop app.' : errText(e))); body.querySelector('[data-a=rec]').disabled = true; return; }
      body.querySelector('[data-a=rec]').disabled = false;
      if (live()) live().srcObject = stream; meter(); st('Ready');
    };
    body.addEventListener('change', (e) => { if (e.target.dataset.k && !rec) open(); });
    body.addEventListener('click', (e) => {
      const b = e.target.closest('[data-a]'); if (!b) return;
      if (b.dataset.a === 'rec' && stream) {
        blob = null; chunks = []; const mime = opts.mime(stream.getAudioTracks().length > 0);
        try { rec = new MediaRecorder(stream, mime ? { mimeType: mime, videoBitsPerSecond: 5e6 } : {}); } catch { rec = new MediaRecorder(stream); }
        rec.ondataavailable = (ev) => { if (ev.data && ev.data.size) chunks.push(ev.data); };
        rec.onstop = () => { blob = new Blob(chunks, { type: rec.mimeType || mime || 'video/webm' }); rec = null; clearInterval(timer); body.classList.remove('recording'); const pv = body.querySelector(opts.kind === 'audio' ? '.rec-play-a' : '.rec-play'); pv.src = URL.createObjectURL(blob); pv.hidden = false; if (live()) live().closest('.rec-view').hidden = true; st('Recorded ' + fmt(performance.now() - t0) + ' · play it back, then Insert'); body.querySelector('[data-a=rec]').innerHTML = icon('rotate-ccw', 14) + ' Record again'; body.querySelector('[data-a=rec]').disabled = false; stopStream(); };
        rec.start(500); t0 = performance.now(); body.classList.add('recording'); b.disabled = true; body.querySelector('[data-a=stop]').disabled = false;
        timer = setInterval(() => { body.querySelectorAll('.rec-dot b').forEach(x => x.textContent = fmt(performance.now() - t0)); }, 250); st('Recording…');
        // when the shared screen/window is closed the recording stops by itself
        stream.getVideoTracks().forEach(t => t.addEventListener('ended', () => rec && rec.stop()));
      } else if (b.dataset.a === 'rec' && !stream) { body.querySelector('.rec-play').hidden = true; body.querySelector('.rec-play-a').hidden = true; if (live()) live().closest('.rec-view').hidden = false; open(); }
      if (b.dataset.a === 'stop' && rec) { rec.stop(); b.disabled = true; }
    });
    const res = BTS.dialog({ title: opts.title, width: opts.kind === 'audio' ? 460 : 640, body, buttons: [{ label: 'Cancel', value: null }, { label: 'Insert', primary: true, validate: () => { if (!blob) BTS.toast(rec ? 'Stop the recording first' : 'Record something first'); return !!blob; }, value: () => blob }], onOpen: (r) => { root = r; open(); } });
    const out = await res; if (rec) { try { rec.stop(); } catch { } } stopStream(); clearInterval(timer);
    return out;
  }
  R.recorder = recorder;
  X.cmd['record-audio'] = async () => {
    if (!window.MediaRecorder) return BTS.toast('Recording is not available here', { error: true });
    const b = await recorder({ kind: 'audio', title: 'Record audio', mime: aMime, getStream: (o) => mic(o.mic) });
    if (b) R.insert(b, 'audio', 'Recorded audio');
  };
  X.cmd['record-video'] = async () => {
    if (!window.MediaRecorder) return BTS.toast('Recording is not available here', { error: true });
    const b = await recorder({ kind: 'video', title: 'Record video', mime: vMime, getStream: async (o) => {
      const v = await navigator.mediaDevices.getUserMedia({ video: Object.assign({ width: { ideal: 1280 }, height: { ideal: 720 } }, o.cam ? { deviceId: { exact: o.cam } } : {}) });
      if (o.mic !== 'none') { try { const a = await mic(o.mic); a.getAudioTracks().forEach(t => v.addTrack(t)); } catch { } }
      return v;
    } });
    if (b) R.insert(b, 'video', 'Camera recording');
  };

  /* ---------- screen recording ---------- */
  async function chooseSource() {
    let list = null;
    if (window.bts) { try { list = await bts.ext('capture-sources'); } catch (e) { list = null; } }
    if (!list) return { display: true }; // main process has no desktopCapturer bridge: use getDisplayMedia
    if (!list.length) throw new Error('No screens or windows to record were found.');
    return BTS.dialog({
      title: 'Choose what to record', width: 720,
      body: `<div class="src-grid">${list.map((s, k) => `<button class="src-it ${k === 0 ? 'on' : ''}" data-k="${k}"><img src="${s.thumb}" alt=""><span>${s.icon ? `<img class="src-ic" src="${s.icon}" alt="">` : icon(/^screen/.test(s.id) ? 'monitor' : 'app-window', 14)}${esc(s.name)}</span></button>`).join('')}</div>`,
      buttons: [{ label: 'Cancel', value: null }, { label: 'Next', primary: true, value: (r) => list[+(r.querySelector('.src-it.on') || r.querySelector('.src-it')).dataset.k] }],
      onOpen: (r) => { r.addEventListener('click', e => { const b = e.target.closest('.src-it'); if (!b) return; r.querySelectorAll('.src-it').forEach(x => x.classList.toggle('on', x === b)); }); r.addEventListener('dblclick', e => { if (e.target.closest('.src-it')) [...r.querySelectorAll('button')].find(x => x.textContent === 'Next')?.click(); }); },
    });
  }
  R.screenStream = async (src) => {
    if (src.display) return navigator.mediaDevices.getDisplayMedia({ video: { frameRate: 30 }, audio: false });
    return navigator.mediaDevices.getUserMedia({ audio: false, video: { mandatory: { chromeMediaSource: 'desktop', chromeMediaSourceId: src.id, maxWidth: 1920, maxHeight: 1080, maxFrameRate: 30 } } });
  };
  X.cmd['record-screen'] = async () => {
    if (!window.MediaRecorder) return BTS.toast('Recording is not available here', { error: true });
    let src; try { src = await chooseSource(); } catch (e) { return BTS.toast(errText(e), { error: true, ms: 5000 }); }
    if (!src) return;
    const b = await recorder({ kind: 'screen', title: 'Screen recording', sourceName: src.name || 'The screen or window you choose next', mime: vMime, getStream: async (o) => {
      const v = await R.screenStream(src);
      if (o.useMic !== false && o.mic !== 'none') { try { const a = await mic(o.mic); a.getAudioTracks().forEach(t => v.addTrack(t)); } catch { } }
      return v;
    } });
    if (b) R.insert(b, 'video', 'Screen recording');
  };

  /* ---------- .pptx export ---------- */
  PPTXExport.extraEl.video = PPTXExport.extraEl.audio = async (slide, el, pres, post, g, name) => {
    const d = SL.assetURL(el.src); if (!d) return;
    const m = /^data:([^;,]+)/.exec(d); const mime = m ? m[1] : 'video/mp4';
    const extn = ({ 'video/mp4': 'mp4', 'video/webm': 'webm', 'video/quicktime': 'mov', 'audio/mp4': 'm4a', 'audio/mpeg': 'mp3', 'audio/wav': 'wav', 'audio/ogg': 'ogg', 'audio/webm': 'webm' })[mime] || (el.type === 'video' ? 'mp4' : 'm4a');
    const o = Object.assign({}, g, { type: el.type, data: d.replace(/^data:/, ''), extn, objectName: name });
    if (el.type === 'video' && el.poster) o.cover = SL.assetURL(el.poster).replace(/^data:/, '');
    slide.addMedia(o);
  };
})();
/* contextual Playback group */
(function () {
  const X = window.SLX; const $ = (s) => document.querySelector(s);
  const sel = () => E.selected().filter(e => e.type === 'video' || e.type === 'audio');
  X.cmd['media-auto'] = (el) => { sel().forEach(m => m.autoplay = el.checked); SL.commit(); };
  X.cmd['media-loop'] = (el) => { sel().forEach(m => m.loop = el.checked); SL.commit(); };
  X.cmd['media-play'] = () => {
    const m = sel()[0]; if (!m) return BTS.toast('Select a video or audio first');
    const node = document.querySelector(`#slide-host .el[data-id="${m.id}"]`); if (!node) return;
    const v = document.createElement(m.type); v.src = SLMedia.url(m.src); v.controls = true; v.autoplay = true; v.className = 'media-inline';
    node.innerHTML = ''; node.appendChild(v); v.addEventListener('pointerdown', e => e.stopPropagation());
    v.addEventListener('ended', () => E.renderCanvas());
  };
  X.ribbon.push(() => { const m = sel()[0]; if (!m) return; const a = $('#media-auto'), l = $('#media-loop'); if (a) a.checked = !!m.autoplay; if (l) l.checked = !!m.loop; });
})();

/* BTS Slides 1.4 — Export ▸ Animated GIF, and Export ▸ Selected Slides as pictures.
 * GIF: every slide is drawn with the same renderer as the PDF / PNG export, held for the chosen time, with the slide
 * transitions (or a crossfade) drawn in between; frames are colour-reduced and written by gifenc (vendor/gifenc.js, MIT).
 */
(function () {
  const $ = (s, r = document) => r.querySelector(s);
  const X = window.SLX = window.SLX || { cmd: {}, ribbon: [] };
  const P = () => SL.pres;
  const loadGifenc = () => window.gifenc ? Promise.resolve(window.gifenc) : new Promise((res, rej) => { const s = document.createElement('script'); s.src = 'vendor/gifenc.js'; s.onload = () => res(window.gifenc); s.onerror = () => rej(new Error('The GIF encoder could not be loaded')); document.head.appendChild(s); });

  /* o = { width, secs, transitions:'slides'|'fade'|'none', hidden, loop, slides:[indices], onProgress, signal } → Uint8Array | null */
  X.exportGIF = async (o) => {
    const pres = P(); const gif = await loadGifenc(); const prog = o.onProgress || (() => { }); const sig = o.signal || {};
    const idx = o.slides || pres.slides.map((s, i) => i).filter(i => o.hidden || !pres.slides[i].hidden);
    if (!idx.length) throw new Error('There are no slides to export');
    const W = Math.round(o.width / 2) * 2, H = Math.round(W * SL.H(pres) / SL.W(pres) / 2) * 2;
    prog(0, 'Drawing the slides…');
    const pngs = await X.renderPNGs(idx, W); if (!pngs || sig.cancel) return null;
    const frames = [];
    for (const d of pngs) { const bmp = await createImageBitmap(new Blob([d], { type: 'image/png' })); const c = document.createElement('canvas'); c.width = W; c.height = H; c.getContext('2d').drawImage(bmp, 0, 0, W, H); frames.push(c); }
    const enc = gif.GIFEncoder(); const cv = document.createElement('canvas'); cv.width = W; cv.height = H; const g = cv.getContext('2d', { willReadFrequently: true });
    const write = (canvas, delay) => { const data = new Uint8Array(canvas.getContext("2d", { willReadFrequently: true }).getImageData(0, 0, W, H).data.buffer); const pal = gif.quantize(data, 256); const index = gif.applyPalette(data, pal); enc.writeFrame(index, W, H, { palette: pal, delay: Math.max(20, Math.round(delay / 10) * 10), repeat: o.loop === false ? -1 : 0 }); };
    const TN = 8; let done = 0; const total = frames.length + (frames.length - 1) * TN;
    for (let k = 0; k < frames.length; k++) {
      if (sig.cancel) return null;
      const tr = pres.slides[idx[k]].transition || {};
      if (k > 0 && o.transitions !== 'none' && (o.transitions === 'fade' || (tr.type && tr.type !== 'none'))) {
        const t = o.transitions === 'fade' || !X.drawTransition ? { type: 'fade' } : { type: tr.type, dir: tr.dir };
        const dur = Math.min(800, (tr.dur || 700)); for (let f = 1; f <= TN; f++) { X.drawTransition(g, frames[k - 1], frames[k], f / (TN + 1), t, W, H); write(cv, dur / TN); done++; }
        prog(done / total, `Slide ${k + 1} of ${frames.length}`); await new Promise(r => setTimeout(r, 0));
      }
      const secs = o.useTimings && tr.auto != null && tr.auto !== false ? +tr.auto : o.secs;
      write(frames[k], Math.max(.2, secs) * 1000); done++;
      prog(done / total, `Slide ${k + 1} of ${frames.length}`); await new Promise(r => setTimeout(r, 0));
    }
    enc.finish(); return enc.bytes();
  };
  X.cmd['export-gif'] = async () => {
    const pres = P(); let o0 = {}; try { o0 = JSON.parse(localStorage.getItem('bts-slides-gif') || '{}'); } catch { }
    const sel = [...E.railSel].sort((a, b) => a - b); const timed = pres.slides.some(s => s.transition && s.transition.auto != null && s.transition.auto !== false);
    const o = await BTS.dialog({
      title: 'Export animated GIF', width: 470,
      body: `<div class="vid-dlg"><div class="field-row"><div class="field"><label>Size</label><select id="gf-w"><option value="480">Small (480 px wide)</option><option value="800" ${(o0.width || 800) === 800 ? 'selected' : ''}>Medium (800 px)</option><option value="1280" ${o0.width === 1280 ? 'selected' : ''}>Large (1280 px)</option></select></div>
        <div class="field"><label>Seconds on each slide</label><input type="number" id="gf-s" min="0.2" max="60" step="0.5" value="${o0.secs || 2}"></div></div>
        <div class="field"><label>Transitions</label><select id="gf-tr"><option value="slides">As set on the slides</option><option value="fade" ${o0.transitions === 'fade' ? 'selected' : ''}>Crossfade between all slides</option><option value="none" ${o0.transitions === 'none' ? 'selected' : ''}>None</option></select></div>
        <label class="check"><input type="checkbox" id="gf-sel" ${sel.length > 1 ? 'checked' : ''}> Only the selected slides (${sel.length})</label>
        <label class="check"><input type="checkbox" id="gf-tim" ${timed ? '' : 'disabled'}> Use recorded timings where a slide has one</label>
        <label class="check"><input type="checkbox" id="gf-loop" ${o0.loop === false ? '' : 'checked'}> Play again and again (loop)</label>
        <p class="pf-note">Animations are shown in their final state. GIFs have at most 256 colours per frame, so photos look a little grainy.</p></div>`,
      buttons: [{ label: 'Cancel', value: null }, { label: 'Export…', primary: true, value: (r) => ({ width: +$('#gf-w', r).value, secs: Math.max(.2, +$('#gf-s', r).value || 2), transitions: $('#gf-tr', r).value, only: $('#gf-sel', r).checked, useTimings: $('#gf-tim', r).checked, loop: $('#gf-loop', r).checked }) }],
    });
    if (!o) return;
    try { localStorage.setItem('bts-slides-gif', JSON.stringify({ width: o.width, secs: o.secs, transitions: o.transitions, loop: o.loop })); } catch { }
    if (o.only) o.slides = sel;
    const sig = { cancel: false }; let finished = false, root = null;
    const body = document.createElement('div'); body.className = 'vid-prog'; body.innerHTML = '<div class="bar"><i></i></div><div class="st">Getting ready…</div>';
    BTS.dialog({ title: 'Exporting GIF', width: 440, body, buttons: [{ label: 'Cancel', value: 'cancel' }], onOpen: (r) => { root = r; } }).then(() => { if (!finished) sig.cancel = true; });
    let data = null, err = null;
    try { data = await X.exportGIF(Object.assign({}, o, { signal: sig, onProgress: (f, t) => { $('.bar > i', body).style.width = (f * 100).toFixed(1) + '%'; $('.st', body).textContent = t; } })); } catch (e) { err = e; }
    finished = true; if (root && root.isConnected) root.querySelector('[data-x]')?.click();
    if (err) { console.error(err); return BTS.toast('GIF export failed: ' + (err.message || err), { error: true, ms: 6000 }); }
    if (!data) return BTS.toast('GIF export cancelled');
    await X.saveBytes(`${BTS.title}.gif`, data, 'Animated GIF', 'gif');
  };
  X.cmd['export-png-selected'] = async () => {
    const idx = [...E.railSel].sort((a, b) => a - b); if (!idx.length) return;
    BTS.toast(`Rendering ${idx.length} slide${idx.length === 1 ? '' : 's'}…`, { ms: 1400 });
    const pngs = await X.renderPNGs(idx); if (!pngs) return;
    if (pngs.length === 1) return X.saveBytes(`${BTS.title} - Slide ${idx[0] + 1}.png`, pngs[0], 'PNG picture', 'png');
    const zip = new JSZip(); const pad = Math.max(2, String(P().slides.length).length);
    pngs.forEach((d, k) => zip.file(`Slide ${String(idx[k] + 1).padStart(pad, '0')}.png`, d));
    return X.saveBytes(`${BTS.title} - Selected slides.zip`, await zip.generateAsync({ type: 'uint8array' }), 'ZIP archive of PNG pictures', 'zip');
  };
})();

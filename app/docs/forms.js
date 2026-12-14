/* BTS Docs 1.4 — Form controls (Word content controls) and "Restrict editing to filling in forms".
 *  <span class="ctl ctl-check" data-ctl="check" data-val="1|0" contenteditable="false">☑</span>
 *  <span class="ctl ctl-drop"  data-ctl="drop"  data-opts="A|B|C" data-val="B" contenteditable="false">B</span>
 *  <span class="ctl ctl-date"  data-ctl="date"  data-val="2026-12-13" data-fmt="dd-MM-yyyy" contenteditable="false">13-12-2026</span>
 *  <span class="ctl ctl-text"  data-ctl="text"  data-ph="Click or tap here to enter text.">typed text</span>
 *  Empty drop/date/text controls carry .ctl-empty and show their placeholder text. Optional data-title / data-tag.
 *  Saved to .docx as w:sdt (w14:checkbox, w:dropDownList, w:date, w:text) and read back on open. */
(function () {
  const D = window.Docs; const { $, $$ } = D; const esc = BTS.esc;
  const C = D.cmds = D.cmds || {}; D.lateInits = D.lateInits || [];
  const CHECK = { on: '☑', off: '☐' };
  const PH = { drop: 'Choose an item.', date: 'Click or tap to enter a date.', text: 'Click or tap here to enter text.' };
  D.CTL_PH = PH;
  const DATE_FMTS = ['dd-MM-yyyy', 'dd/MM/yyyy', 'd MMMM yyyy', 'MM/dd/yyyy', 'yyyy-MM-dd', 'dddd, d MMMM yyyy'];
  const MONTHS = ['January', 'February', 'March', 'April', 'May', 'June', 'July', 'August', 'September', 'October', 'November', 'December'];
  const DAYS = ['Sunday', 'Monday', 'Tuesday', 'Wednesday', 'Thursday', 'Friday', 'Saturday'];
  D.formatDate = (iso, fmt = 'dd-MM-yyyy') => {
    const m = String(iso || '').match(/^(\d{4})-(\d{2})-(\d{2})/); if (!m) return '';
    const y = +m[1], mo = +m[2], d = +m[3]; const dt = new Date(y, mo - 1, d);
    return fmt.replace(/dddd|MMMM|yyyy|MM|dd|d|M/g, t => ({ dddd: DAYS[dt.getDay()], MMMM: MONTHS[mo - 1], yyyy: String(y), MM: String(mo).padStart(2, '0'), dd: String(d).padStart(2, '0'), d: String(d), M: String(mo) }[t]));
  };
  D.ctlOptions = (c) => (c.dataset.opts || '').split('|').map(s => s.replace(/‖/g, '|')).filter(s => s.length);
  /** Refresh the visible text of a control from its data. */
  D.renderCtl = (c) => {
    const t = c.dataset.ctl;
    if (t === 'check') { c.textContent = c.dataset.val === '1' ? CHECK.on : CHECK.off; c.setAttribute('aria-checked', c.dataset.val === '1' ? 'true' : 'false'); c.setAttribute('role', 'checkbox'); return; }
    if (t === 'drop') { const v = c.dataset.val || ''; c.classList.toggle('ctl-empty', !v); c.textContent = v || c.dataset.ph || PH.drop; return; }
    if (t === 'date') { const v = c.dataset.val || ''; c.classList.toggle('ctl-empty', !v); c.textContent = v ? D.formatDate(v, c.dataset.fmt || 'dd-MM-yyyy') : (c.dataset.ph || PH.date); return; }
    if (t === 'text') { if (!c.textContent.replace(/​/g, '')) { c.classList.add('ctl-empty'); c.textContent = c.dataset.ph || PH.text; } }
  };
  D.ctlValue = (c) => { const t = c.dataset.ctl; if (t === 'check') return c.dataset.val === '1'; if (t === 'text') return c.classList.contains('ctl-empty') ? '' : c.textContent.replace(/​/g, ''); return c.dataset.val || ''; };
  function makeCtl(type, o = {}) {
    const c = document.createElement('span'); c.className = 'ctl ctl-' + type; c.dataset.ctl = type;
    if (type !== 'text') c.contentEditable = 'false';
    if (o.title) c.dataset.title = o.title; if (o.tag) c.dataset.tag = o.tag;
    if (type === 'check') c.dataset.val = o.val ? '1' : '0';
    if (type === 'drop') { c.dataset.opts = (o.opts || []).map(s => s.replace(/\|/g, '‖')).join('|'); c.dataset.val = o.val || ''; }
    if (type === 'date') { c.dataset.fmt = o.fmt || 'dd-MM-yyyy'; c.dataset.val = o.val || ''; }
    if (type === 'text') { c.dataset.ph = o.ph || PH.text; if (o.val) c.textContent = o.val; }
    D.renderCtl(c); return c;
  }
  D.makeCtl = makeCtl;
  D.insertControl = async (type) => {
    let o = {};
    if (type === 'drop') {
      const sv = D.saveSel();
      const v = await BTS.dialog({ title: 'Drop-down list', width: 420, body: '<div class="field"><label>Choices — one per line</label><textarea id="dd-o" style="height:130px">Yes\nNo\nNot sure</textarea></div><div class="field"><label>Title (optional, shown in Word)</label><input id="dd-t" placeholder="e.g. Attending"></div>', buttons: [{ label: 'Cancel', value: null }, { label: 'Insert', primary: true, value: (rt) => ({ opts: $('#dd-o', rt).value.split('\n').map(s => s.trim()).filter(Boolean), title: $('#dd-t', rt).value.trim() }) }] });
      D.restoreSel(sv); if (!v) return; if (!v.opts.length) { BTS.toast('Add at least one choice.', { error: true }); return; } o = v;
    }
    D.change(() => {
      const c = makeCtl(type, o); D.insertInline(c);
      if (type === 'text') { const r = document.createRange(); r.selectNodeContents(c); const s = getSelection(); s.removeAllRanges(); s.addRange(r); }
    });
  };
  const ctlAt = () => { const r = D.range() || D.lastRange(); if (!r) return null; const c = D.closest(r.startContainer, '.ctl'); if (c) return c; const n = r.startContainer.nodeType === 1 ? r.startContainer.childNodes[r.startOffset - 1] || r.startContainer.childNodes[r.startOffset] : null; return n && n.nodeType === 1 && n.classList.contains('ctl') ? n : null; };
  D.ctlAt = ctlAt;
  D.ctlProperties = async (c) => {
    c = c || ctlAt(); if (!c) { BTS.toast('Click a form control first.'); return; }
    const t = c.dataset.ctl; const sv = D.saveSel();
    const body = `<div class="dlg-grid"><div class="field"><label>Title</label><input id="cp-t" value="${esc(c.dataset.title || '')}"></div><div class="field"><label>Tag</label><input id="cp-g" value="${esc(c.dataset.tag || '')}"></div></div>
      ${t === 'drop' ? `<div class="field"><label>Choices — one per line</label><textarea id="cp-o" style="height:120px">${esc(D.ctlOptions(c).join('\n'))}</textarea></div>` : ''}
      ${t === 'date' ? `<div class="field"><label>Display the date like this</label><select id="cp-f">${DATE_FMTS.map(f => `<option value="${f}" ${f === (c.dataset.fmt || 'dd-MM-yyyy') ? 'selected' : ''}>${esc(D.formatDate(new Date().toISOString().slice(0, 10), f))}  (${f})</option>`).join('')}</select></div>` : ''}
      ${t !== 'check' ? `<div class="field"><label>Placeholder text</label><input id="cp-p" value="${esc(c.dataset.ph || PH[t])}"></div>` : ''}`;
    const v = await BTS.dialog({ title: { check: 'Check box', drop: 'Drop-down list', date: 'Date picker', text: 'Plain text' }[t] + ' properties', width: 460, body, buttons: [{ label: 'Remove control', value: 'del', danger: true }, { label: 'Cancel', value: null }, { label: 'OK', primary: true, value: (rt) => ({ title: $('#cp-t', rt).value.trim(), tag: $('#cp-g', rt).value.trim(), opts: $('#cp-o', rt) ? $('#cp-o', rt).value.split('\n').map(s => s.trim()).filter(Boolean) : null, fmt: $('#cp-f', rt) ? $('#cp-f', rt).value : null, ph: $('#cp-p', rt) ? $('#cp-p', rt).value.trim() : null }) }] });
    D.restoreSel(sv); if (!v) return;
    if (v === 'del') { D.change(() => { if (t === 'text' && !c.classList.contains('ctl-empty')) D.unwrap(c); else c.remove(); }); return; }
    D.change(() => {
      ['title', 'tag'].forEach(k => { if (v[k]) c.dataset[k] = v[k]; else delete c.dataset[k]; });
      if (v.opts) { c.dataset.opts = v.opts.map(s => s.replace(/\|/g, '‖')).join('|'); if (c.dataset.val && !v.opts.includes(c.dataset.val)) c.dataset.val = ''; }
      if (v.fmt) c.dataset.fmt = v.fmt;
      if (v.ph != null) { const was = c.classList.contains('ctl-empty'); c.dataset.ph = v.ph || PH[t]; if (was) c.textContent = ''; }
      D.renderCtl(c);
    });
  };
  const formsMode = () => !!(D.design.protect && D.design.protect.mode === 'forms');
  D.formsMode = formsMode;
  const canFill = () => !D.isProtected() || formsMode();
  async function activate(c, ev) {
    if (!canFill()) return;
    const t = c.dataset.ctl;
    if (t === 'check') { D.change(() => { c.dataset.val = c.dataset.val === '1' ? '0' : '1'; D.renderCtl(c); }); return; }
    if (t === 'drop') {
      const opts = D.ctlOptions(c);
      BTS.menu(c, [...opts.map(o => ({ label: o, checked: o === c.dataset.val, action: () => D.change(() => { c.dataset.val = o; D.renderCtl(c); }) })), ...(c.dataset.val ? [{ sep: true }, { label: 'Clear', icon: 'eraser', action: () => D.change(() => { c.dataset.val = ''; D.renderCtl(c); }) }] : []), ...(formsMode() ? [] : [{ sep: true }, { label: 'Properties…', icon: 'settings-2', action: () => D.ctlProperties(c) }])]);
      return;
    }
    if (t === 'date') {
      const el = document.createElement('div'); el.className = 'ctl-date-pop';
      el.innerHTML = `<input type="date" value="${esc(c.dataset.val || new Date().toISOString().slice(0, 10))}"><div class="ctl-date-btns"><button class="btn" data-a="today">Today</button><button class="btn" data-a="clear">Clear</button><button class="btn primary" data-a="ok">OK</button></div>`;
      const inp = $('input', el);
      el.addEventListener('click', e => { const a = e.target.closest('[data-a]'); if (!a) return; BTS.resolvePopover(a.dataset.a === 'clear' ? '' : a.dataset.a === 'today' ? new Date().toISOString().slice(0, 10) : inp.value); });
      el.addEventListener('keydown', e => { if (e.key === 'Enter') { e.preventDefault(); BTS.resolvePopover(inp.value); } });
      setTimeout(() => inp.focus(), 30);
      const v = await BTS.popover(c, el); if (v == null) return;
      D.change(() => { c.dataset.val = v; D.renderCtl(c); });
    }
  }
  D.activateCtl = activate;
  /** Text control the caret is in (for typing while the form is protected). */
  D.inFormText = () => { const r = D.range(); if (!r) return null; const c = D.closest(r.startContainer, '.ctl-text'); return c && (r.collapsed || c.contains(r.endContainer)) ? c : null; };
  D.nextFormField = (dir = 1) => {
    const all = $$('.ctl', D.doc).filter(c => !c.closest('del.tc-del')); if (!all.length) return;
    const cur = D.inFormText() || ctlAt(); let i = cur ? all.indexOf(cur) : -1; i = (i + dir + all.length) % all.length; if (i < 0) i = 0;
    const c = all[i]; D.scrollToEl(c);
    if (c.dataset.ctl === 'text') { c.focus && c.focus(); const r = document.createRange(); r.selectNodeContents(c); const s = getSelection(); s.removeAllRanges(); s.addRange(r); }
    else { $$('.ctl-focus', D.doc).forEach(x => x.classList.remove('ctl-focus')); c.classList.add('ctl-focus'); const r = document.createRange(); r.setStartAfter(c); r.collapse(true); const s = getSelection(); s.removeAllRanges(); s.addRange(r); }
  };
  D.restrictFormsDialog = () => D.restrictDialog({ forms: true });
  D.formControlMenu = (anchor) => {
    const c = ctlAt();
    BTS.menu(anchor, [{ head: 'Insert a control' }, { label: 'Check box', icon: 'square-check', action: () => D.insertControl('check') }, { label: 'Drop-down list…', icon: 'list-chevrons-up-down', action: () => D.insertControl('drop') }, { label: 'Date picker', icon: 'calendar-days', action: () => D.insertControl('date') }, { label: 'Plain text', icon: 'text-cursor-input', action: () => D.insertControl('text') }, { sep: true },
      { label: 'Properties…', icon: 'settings-2', disabled: !c, action: () => D.ctlProperties(c) }, { label: 'Restrict editing to filling in forms…', icon: 'lock', action: D.restrictFormsDialog }]);
  };

  D.lateInits.push(() => {
    D.doc.addEventListener('mousedown', e => { const c = e.target.closest('.ctl'); if (c && c.dataset.ctl !== 'text' && D.doc.contains(c)) { e.preventDefault(); } });
    D.doc.addEventListener('click', e => { const c = e.target.closest('.ctl'); if (!c || !D.doc.contains(c)) return; if (c.dataset.ctl === 'text') { if (c.classList.contains('ctl-empty')) { const r = document.createRange(); r.selectNodeContents(c); const s = getSelection(); s.removeAllRanges(); s.addRange(r); } return; } e.preventDefault(); e.stopPropagation(); activate(c, e); }, true);
    // typing into an empty text control replaces its placeholder
    D.doc.addEventListener('beforeinput', e => {
      const c = D.inFormText(); if (!c) return;
      if (/^insertParagraph|^insertLineBreak/.test(e.inputType)) { e.preventDefault(); return; }
      if (c.classList.contains('ctl-empty')) { if (e.inputType.startsWith('delete')) { e.preventDefault(); return; } c.classList.remove('ctl-empty'); c.textContent = ''; const t = document.createTextNode('​'); c.appendChild(t); D.setCaret(t, 1); }
    }, true);
    D.doc.addEventListener('input', () => { $$('.ctl-text', D.doc).forEach(c => { if (!c.textContent.replace(/​/g, '') && !c.classList.contains('ctl-empty')) D.renderCtl(c); }); });
    document.addEventListener('keydown', e => { if (e.key === ' ' && !D.inFormText() && !document.querySelector('.modal-back')) { const f = $('.ctl-focus', D.doc); if (f && f.dataset.ctl === 'check') { e.preventDefault(); activate(f); } } });
    D.doc.addEventListener('mousedown', () => { $$('.ctl-focus', D.doc).forEach(x => x.classList.remove('ctl-focus')); });
  });
  Object.assign(C, {
    'form-control-menu': (el) => D.formControlMenu(el),
    'ctl-check': () => D.insertControl('check'), 'ctl-drop': () => D.insertControl('drop'), 'ctl-date': () => D.insertControl('date'), 'ctl-text': () => D.insertControl('text'),
    'ctl-props': () => D.ctlProperties(),
    'restrict-forms': () => D.restrictFormsDialog(),
  });
})();

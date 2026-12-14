/* BTS PDF — passwords with qpdf (WebAssembly build, app/vendor/qpdf): add an open password and/or permissions
 * (AES-256), remove a password the person knows, and decrypt protected PDFs so the other tools can change them.
 * State: S.password (the password typed when opening), S.security = { user, owner, print, modify, copy } | null is what
 * the next save writes; S.secInfo = what the opened file had. */
import { S, $, esc, loadScript } from './state.js';

/* ---------------- qpdf runtime ---------------- */
let qp = null;
async function qpdf() {
  if (qp) return qp;
  qp = (async () => {
    await loadScript('qpdf/qpdf.js', 'Module');
    const create = window.Module; window.Module = undefined;   // emscripten factory; don't leave a generic global behind
    const out = [];
    const mod = await create({ locateFile: () => new URL('../vendor/qpdf/qpdf.wasm', import.meta.url).href, print: s => out.push(s), printErr: s => out.push(s), noInitialRun: true });
    return { mod, out };
  })();
  try { return await qp; } catch (e) { qp = null; throw e; }
}
let seq = 0;
/** Run qpdf with argv where '%in' and '%out' are replaced by temporary files. Returns { code, out: string, bytes }. */
export async function runQpdf(args, input) {
  const { mod, out } = await qpdf();
  const id = ++seq, inP = `/in${id}.pdf`, outP = `/out${id}.pdf`;
  mod.FS.writeFile(inP, input);
  out.length = 0;
  let code;
  try { code = mod.callMain(args.map(a => a === '%in' ? inP : a === '%out' ? outP : a)); }
  catch (e) { code = typeof e?.status === 'number' ? e.status : 2; if (typeof e?.status !== 'number') out.push(String(e?.message || e)); }
  let bytes = null;
  try { bytes = mod.FS.readFile(outP); mod.FS.unlink(outP); } catch {}
  try { mod.FS.unlink(inP); } catch {}
  return { code, out: out.join('\n'), bytes };
}

/** What protection a PDF has. pw: password to try. (qpdf --json written to a file: stdout isn't reliable in WASM.) */
export async function inspect(bytes, pw = '') {
  const r = await runQpdf(['--json=2', '--json-key=encrypt', `--password=${pw}`, '%in', '%out'], bytes);
  let j = null; try { j = JSON.parse(new TextDecoder().decode(r.bytes)).encrypt; } catch {}
  if (!j) return { encrypted: true, badPassword: true };
  if (!j.encrypted) return { encrypted: false };
  const c = j.capabilities || {};
  return {
    encrypted: true, owner: !!j.ownerpasswordmatched, user: !!j.userpasswordmatched,
    userPw: j.userpasswordmatched ? pw : (j.recovereduserpassword ?? null),
    aes256: j.parameters?.bits === 256, method: j.parameters?.method || '',
    print: c.printhigh ? 'full' : c.printlow ? 'low' : 'none', modify: !!c.modifyother, copy: !!c.extract,
  };
}
export async function decrypt(bytes, pw = '') {
  const r = await runQpdf([`--password=${pw}`, '--decrypt', '%in', '%out'], bytes);
  if (!r.bytes || r.code === 2) throw new Error('Couldn’t unlock the PDF — the password may be wrong.');
  return r.bytes;
}
export async function encrypt(bytes, sec) {
  const restricted = sec.modify === false || sec.copy === false || (sec.print && sec.print !== 'full');
  const owner = sec.owner || (restricted || !sec.user ? randomPw() : sec.user);
  const args = ['--encrypt', sec.user || '', owner, '256', `--print=${sec.print || 'full'}`, `--modify=${sec.modify === false ? 'none' : 'all'}`, `--extract=${sec.copy === false ? 'n' : 'y'}`, '--', '%in', '%out'];
  const r = await runQpdf(args, bytes);
  if (!r.bytes || r.code === 2) throw new Error('Couldn’t add the password.');
  return r.bytes;
}
const randomPw = () => [...crypto.getRandomValues(new Uint8Array(18))].map(b => b.toString(36).padStart(2, '0')).join('');

/* ---------------- integration with open / save ---------------- */
/** After a PDF opened: learn what protection it has (async, quiet). */
export async function afterOpen() {
  S.secInfo = null; S.security = null; S.ownerPassword = null;
  if (!S.encrypted || !S.bytes) return;
  try {
    const info = await inspect(S.bytes, S.password || '');
    if (!info.encrypted) { S.encrypted = false; return; }
    S.secInfo = info;
    if (info.owner) S.ownerPassword = S.password || '';
    // keep the same protection when this file is saved again after changes
    S.security = { user: info.userPw ?? (S.password || ''), owner: info.owner ? S.password : null, print: info.print, modify: info.modify, copy: info.copy, kept: true };
  } catch (e) { console.warn('qpdf inspect failed', e); }
  updateBadge();
}
/** Plain (decrypted) bytes of an encrypted PDF, or null when that isn't allowed without the permissions password. */
export async function plainBytes(bytes) {
  const info = S.secInfo;
  if (info && !info.modify && S.ownerPassword == null) {
    const ok = await askOwner('This PDF doesn’t allow changes. Enter its permissions password to edit it.');
    if (!ok) throw new Error('This PDF is protected against changes.');
  }
  return decrypt(bytes, S.ownerPassword ?? S.password ?? '');
}
/** Final step of saving: write the chosen protection. */
export async function finishSave(bytes) {
  if (!S.security || bytes === S.bytes) return bytes;
  return encrypt(bytes, S.security);
}
async function askOwner(msg) {
  const pw = await BTS.dialog({
    title: 'Permissions password', width: 440,
    body: `<p class="dlg-p">${esc(msg)}</p><div class="field"><label for="own-pw">Permissions password</label><input id="own-pw" type="password" autocomplete="off"></div>`,
    buttons: [{ label: 'Cancel', value: null }, { label: 'Unlock', primary: true, value: (r) => $('#own-pw', r).value }],
  });
  if (pw == null) return false;
  const info = await inspect(S.bytes, pw);
  if (!info.owner) { BTS.toast('That isn’t the permissions password', { error: true }); return false; }
  S.ownerPassword = pw; if (S.security) S.security.owner = pw;
  return true;
}

export function updateBadge() {
  const s = S.security;
  BTS.setStatus('lock', s ? `${icon('lock', 14)}<span>${s.user ? 'Password to open' : 'Restricted'}${s.kept ? '' : ' (on save)'}</span>` : '');
}

/* ---------------- dialogs ---------------- */
const permRows = (s) => `
  <div class="field"><label for="pr-print">Printing</label><select id="pr-print" class="rsel"><option value="full">Allowed</option><option value="low">Low quality only</option><option value="none">Not allowed</option></select></div>
  <label class="check"><input type="checkbox" id="pr-modify" ${s.modify === false ? '' : 'checked'}> Allow changes (editing, forms, comments, pages)</label>
  <label class="check"><input type="checkbox" id="pr-copy" ${s.copy === false ? '' : 'checked'}> Allow copying text and pictures</label>`;

export async function protectDialog() {
  if (!S.doc) return;
  const cur = S.security || {};
  const v = await BTS.dialog({
    title: 'Protect with a password', width: 500,
    body: `<p class="dlg-p">Uses strong AES-256 encryption. Keep the password safe — <b>a forgotten open password can’t be recovered</b>.</p>
      <div class="opt-list">
        <label class="check"><input type="checkbox" id="pr-open" ${cur.user ? 'checked' : 'checked'}> <b>Require a password to open</b></label>
        <div class="field sub pw-pair"><input id="pr-pw" type="password" placeholder="Password" autocomplete="new-password"><input id="pr-pw2" type="password" placeholder="Type it again" autocomplete="new-password"></div>
        <label class="check"><input type="checkbox" id="pr-limit" ${cur.modify === false || cur.copy === false || (cur.print && cur.print !== 'full') ? 'checked' : ''}> <b>Restrict printing, editing and copying</b></label>
        <div class="sub pr-perms">
          <div class="field"><input id="pr-own" type="password" placeholder="Permissions password (needed to lift the limits)" autocomplete="new-password"></div>
          ${permRows(cur)}
        </div>
        <label class="check"><input type="checkbox" id="pr-show"> Show passwords</label>
      </div>
      <p class="dlg-err" id="pr-err" role="alert"></p>`,
    onOpen: (r) => {
      if (cur.print) $('#pr-print', r).value = cur.print;
      const sync = () => { $('.pw-pair', r).classList.toggle('dim', !$('#pr-open', r).checked); $('.pr-perms', r).classList.toggle('dim', !$('#pr-limit', r).checked); };
      r.addEventListener('change', sync); sync();
      $('#pr-show', r).addEventListener('change', e => r.querySelectorAll('input[type=password],input[data-pw]').forEach(i => { i.dataset.pw = 1; i.type = e.target.checked ? 'text' : 'password'; }));
    },
    buttons: [{ label: 'Cancel', value: null }, {
      label: 'Protect', primary: true,
      validate: (r) => {
        const err = (m) => { $('#pr-err', r).textContent = m; return false; };
        const open = $('#pr-open', r).checked, limit = $('#pr-limit', r).checked;
        if (!open && !limit) return err('Choose an open password, restrictions, or both.');
        if (open && !$('#pr-pw', r).value) return err('Type the password to open the PDF.');
        if (open && $('#pr-pw', r).value !== $('#pr-pw2', r).value) return err('The two passwords are different.');
        if (limit && !$('#pr-own', r).value) return err('Type a permissions password.');
        if (open && limit && $('#pr-own', r).value === $('#pr-pw', r).value) return err('The permissions password must be different from the open password.');
        return true;
      },
      value: (r) => {
        const open = $('#pr-open', r).checked, limit = $('#pr-limit', r).checked;
        return { user: open ? $('#pr-pw', r).value : '', owner: limit ? $('#pr-own', r).value : null,
          print: limit ? $('#pr-print', r).value : 'full', modify: limit ? $('#pr-modify', r).checked : true, copy: limit ? $('#pr-copy', r).checked : true };
      },
    }],
  });
  if (!v) return;
  if (S.secInfo && !S.secInfo.modify && S.ownerPassword == null && !(await askOwner('Changing the protection of this PDF needs its permissions password.'))) return;
  S.security = v; S.modified = true; BTS.markDirty(); updateBadge();
  const go = await BTS.dialog({ title: 'Protection set', body: `<p class="dlg-p">The password will be added when you save. Save now?</p>`, buttons: [{ label: 'Later', value: false }, { label: 'Save', primary: true, value: true }] });
  if (go) BTS.save?.();
}

export async function removeDialog() {
  if (!S.doc) return;
  if (!S.secInfo && !S.security) return BTS.dialog({ title: 'No password', body: '<p class="dlg-p">This PDF isn’t password-protected.</p>' });
  if (S.secInfo && !S.secInfo.owner && (!S.secInfo.modify || !S.secInfo.copy || S.secInfo.print !== 'full') && S.ownerPassword == null) {
    if (!(await askOwner('This PDF has restrictions. Enter its permissions password to remove the protection.'))) return;
  } else if (!(await BTS.confirm('Remove password', 'Remove the password and restrictions? Anyone will be able to open the saved PDF.', 'Remove'))) return;
  S.security = null; S.modified = true; BTS.markDirty(); updateBadge();
  BTS.toast('The password will be removed when you save (Ctrl+S)', { ms: 3500 });
}

/** Friendlier password prompt used when opening protected PDFs. */
export function askOpenPassword(name, wrong, tries) {
  return BTS.dialog({
    title: wrong ? 'Wrong password' : 'This PDF is protected', width: 430,
    body: `<div class="pw-head"><span class="pw-ic">${icon('lock-keyhole', 26)}</span><p>${wrong ? `That password didn’t work${tries > 1 ? ` (${tries} tries)` : ''}. Passwords are case-sensitive — check Caps Lock.` : `<b>${esc(name || 'This file')}</b> needs a password to open.`}</p></div>
      <div class="field"><label for="pdf-pw">Password</label><div class="pw-in"><input id="pdf-pw" type="password" autocomplete="off"><button class="rb" type="button" data-eye title="Show password">${icon('eye', 16)}</button></div></div>`,
    onOpen: (r) => { $('[data-eye]', r).addEventListener('click', () => { const i = $('#pdf-pw', r); i.type = i.type === 'password' ? 'text' : 'password'; i.focus(); }); },
    buttons: [{ label: 'Cancel', value: null }, { label: 'Open', primary: true, value: (r) => $('#pdf-pw', r).value }],
  });
}

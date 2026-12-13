// BTS Office — password-protected Word, Excel and PowerPoint files (Office "Encrypt with password").
// Uses officecrypto-tool (MIT, pure JavaScript): ECMA-376 agile encryption (AES-256 / SHA-512), the same scheme
// Microsoft Office uses, so protected files open in Word/Excel/PowerPoint and vice versa. Also opens older
// standard-encrypted files. Runs in the main process (Node crypto), never in the page.
const oc = require('officecrypto-tool');

const toBuf = (d) => Buffer.from(d instanceof Uint8Array ? d : new Uint8Array(d || []));
const isCFB = (b) => b.length > 8 && b[0] === 0xd0 && b[1] === 0xcf && b[2] === 0x11 && b[3] === 0xe0;

function init({ ipcMain }) {
  ipcMain.handle('bts:ext:office-is-encrypted', (e, data) => {
    try { const b = toBuf(data); return isCFB(b) && oc.isEncrypted(b); } catch { return false; }
  });
  ipcMain.handle('bts:ext:office-decrypt', async (e, { data, password } = {}) => {
    try { return { ok: true, data: new Uint8Array(await oc.decrypt(toBuf(data), { password: String(password || '') })) }; }
    catch (err) { return { ok: false, wrongPassword: /password/i.test(err.message || ''), error: String(err.message || err) }; }
  });
  ipcMain.handle('bts:ext:office-encrypt', async (e, { data, password } = {}) => {
    try { return { ok: true, data: new Uint8Array(await oc.encrypt(toBuf(data), { password: String(password) })) }; }
    catch (err) { return { ok: false, error: String(err.message || err) }; }
  });
}
module.exports = { init };

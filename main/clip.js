// BTS Office — full-fidelity clipboard reads for the Paste buttons.
// navigator.clipboard.read() hands pages a "sanitised" copy of HTML that drops Excel's <style> block (fills, borders,
// number formats), so the ribbon / right-click Paste reads the system clipboard here instead — the same data Ctrl+V gets.
const { clipboard } = require('electron');

function init({ ipcMain }) {
  ipcMain.handle('bts:ext:clip-read', () => {
    const formats = clipboard.availableFormats();
    let html = '', text = '', image = null;
    try { html = clipboard.readHTML() || ''; } catch {}
    try { text = clipboard.readText() || ''; } catch {}
    try {
      const img = clipboard.readImage();
      if (img && !img.isEmpty()) { const s = img.getSize(); if (s.width * s.height <= 40e6) image = img.toDataURL(); }
    } catch {}
    return { html, text, image, formats };
  });
}
module.exports = { init };

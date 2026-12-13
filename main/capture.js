// BTS Office — screen and window sources for Slides ▸ Insert ▸ Screen Recording (desktopCapturer is main-process only).
const { desktopCapturer } = require('electron');
function init({ ipcMain }) {
  ipcMain.handle('bts:ext:capture-sources', async () => {
    const list = await desktopCapturer.getSources({ types: ['screen', 'window'], thumbnailSize: { width: 320, height: 180 }, fetchWindowIcons: true });
    return list.map(s => ({ id: s.id, name: s.name, thumb: s.thumbnail.toDataURL(), icon: s.appIcon && !s.appIcon.isEmpty() ? s.appIcon.toDataURL() : null }));
  });
}
module.exports = { init };

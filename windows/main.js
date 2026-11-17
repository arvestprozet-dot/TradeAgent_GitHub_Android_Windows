const {app, BrowserWindow, dialog, session} = require('electron');
const path = require('path');
app.setName('TradeAgentPro');
app.whenReady().then(() => {
  const win = new BrowserWindow({width: 1250, height: 850, minWidth: 380, minHeight: 500,
    title: 'Торговый агент Pro', autoHideMenuBar: true,
    webPreferences: {nodeIntegration: false, contextIsolation: true, sandbox: true}});
  session.defaultSession.on('will-download', (event, item) => {
    const target = dialog.showSaveDialogSync(win, {title: 'Сохранить файл', defaultPath: item.getFilename()});
    if (target) item.setSavePath(target); else item.cancel();
  });
  win.webContents.setWindowOpenHandler(() => ({action: 'deny'}));
  win.webContents.on('will-navigate', (event, url) => { if (!url.startsWith('file://')) event.preventDefault(); });
  win.loadFile(path.join(__dirname, 'web', 'index.html'));
});
app.on('window-all-closed', () => app.quit());

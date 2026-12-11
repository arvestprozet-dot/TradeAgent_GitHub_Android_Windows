const {app, BrowserWindow, dialog, session} = require('electron');
const path = require('path');
app.setName('TradeAgentPro');
app.whenReady().then(() => {
  const win = new BrowserWindow({width: 1250, height: 850, minWidth: 380, minHeight: 500,
    title: 'Торговый агент Pro', autoHideMenuBar: true,
    webPreferences: {preload:path.join(__dirname,'preload.js'),nodeIntegration: false, contextIsolation: true, sandbox: true}});
  session.defaultSession.on('will-download', (event, item) => {
    const target = dialog.showSaveDialogSync(win, {title: 'Сохранить файл', defaultPath: item.getFilename()});
    if (target) item.setSavePath(target); else item.cancel();
  });
  win.webContents.setWindowOpenHandler(() => ({action: 'deny'}));
  win.webContents.on('will-navigate', (event, url) => { if (!url.startsWith('file://')) event.preventDefault(); });
  const {Menu}=require('electron');let helper=null;
  Menu.setApplicationMenu(Menu.buildFromTemplate([{label:'Инструменты',submenu:[{label:'Перенос сумм и кассовый отчёт',click:()=>{if(helper)return dialog.showMessageBox(win,{message:'Перенос сумм уже запущен. Проверьте окно браузера.'});helper=require('child_process').spawn(path.join(process.resourcesPath,'PerenosSumm.exe'),[],{stdio:'ignore'});helper.on('error',err=>{helper=null;dialog.showErrorBox('Перенос сумм',err.message)});helper.on('exit',()=>helper=null)}}]}]));win.setMenuBarVisibility(true);
  const {ipcMain,shell}=require('electron'),fs=require('fs/promises'),crypto=require('crypto');let working=null,stamp='';
  const hash=b=>crypto.createHash('sha256').update(b).digest('hex');
  ipcMain.handle('open-work-copy',async(_,v)=>{if(!/\.xlsx?$/i.test(v.name)||v.data.length>90e6)throw Error('Допустимы только Excel до 64 МБ');let dir=await fs.mkdtemp(path.join(app.getPath('temp'),'AgentWork-'));let target=path.join(dir,'Рабочая копия'+path.extname(v.name).toLowerCase());let b=Buffer.from(v.data,'base64');await fs.writeFile(target,b);let err=await shell.openPath(target);if(err)throw Error(err);working=target;stamp=hash(b);return true});
  ipcMain.handle('work-changed',async()=>{if(!working)return null;let b=await fs.readFile(working);return hash(b)===stamp?null:b.toString('base64')});ipcMain.handle('work-ack',(_,data)=>{stamp=hash(Buffer.from(data,'base64'))});
  win.loadFile(path.join(__dirname, 'web', 'index.html'));
});
app.on('window-all-closed', () => app.quit());

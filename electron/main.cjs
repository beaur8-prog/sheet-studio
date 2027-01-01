'use strict';
const { app, BrowserWindow, ipcMain, dialog, Menu, clipboard, shell, screen, Notification, systemPreferences } = require('electron');
const fs = require('node:fs/promises');
const path = require('node:path');
const { randomUUID } = require('node:crypto');
const { pathToFileURL } = require('node:url');
const vba = require('./vba.cjs');
const { applicationMenu } = require('./menu.cjs');
const { updateMenu } = require('./update-menu.cjs');
const { createFileLocations } = require('./file-locations.cjs');
const { digest, writeWorkbook } = require('./workbook-save.cjs');
const { prepareFileDialogLocation } = require('./file-dialog-location.cjs');
const { createStudioUpdater } = require('./studio-updater.cjs');
const { FileOpenRequests } = require('./file-open-requests.cjs');

const MAX_FILE_BYTES = 100 * 1024 * 1024;
const filters = [
  { name: '스프레드시트', extensions: ['xlsx', 'xlsm', 'csv', 'tsv', 'json'] },
  { name: 'Excel 통합 문서', extensions: ['xlsx', 'xlsm'] },
  { name: 'CSV', extensions: ['csv'] },
  { name: 'Sheet Studio', extensions: ['sheet.json', 'json'] },
];
const editors = new Map();
const fileOpenRequests = new FileOpenRequests();
let quitting = false, lastActive;
function activeWindow() {
  const focused = BrowserWindow.getFocusedWindow();
  return editors.has(focused) ? focused : editors.has(lastActive) ? lastActive : editors.keys().next().value;
}
function fileKey(file) {
  const full = path.resolve(file).normalize('NFC');
  return process.platform === 'win32' || process.platform === 'darwin' ? full.toLowerCase() : full;
}
function ownerOf(file) {
  const key = fileKey(file);
  for (const [win,state] of editors) if (state.source === key || state.writing === key) return win;
}
function show(win) {
  if (win.isMinimized()) win.restore();
  win.show(); win.focus();
}
const rendererPath = path.join(__dirname, '../dist/index.html');
const rendererURL = pathToFileURL(rendererPath).href;
app.setName('Sheet Studio');
// GNOME matches this ID to sheet-studio.desktop for its icon and Dash pinning.
// It sets the Wayland app_id and the X11 WM_CLASS before any windows are made.
if (process.platform === 'linux') {
  app.setDesktopName('sheet-studio.desktop');
  // Older portal file choosers ignore defaultPath; use GTK/KDE there instead.
  app.commandLine.appendSwitch('xdg-portal-required-version', '4');
}
// Match the installer shortcut identity so Windows can group and pin this app.
if (process.platform === 'win32') app.setAppUserModelId('local.lattice.sheetstudio');
if (process.env.SHEET_STUDIO_DATA) app.setPath('userData', path.resolve(process.env.SHEET_STUDIO_DATA));
const fileLocations = createFileLocations({ stateFile: path.join(app.getPath('userData'), 'file-locations.json'), documents: app.getPath('documents') });
const updates = createStudioUpdater({ app, dialog, shell, Notification, id: 'sheet', getWindow: activeWindow });
function installMenu() {
  const template = applicationMenu(process.platform, action => activeWindow()?.webContents.send('sheet:menu-action', action)) || [];
  template.push({ label: '도움말', submenu: updateMenu(updates.getState(), mode => activeWindow()?.webContents.send('sheet:menu-action', 'updates-'+mode), updates.setAutomatic) });
  Menu.setApplicationMenu(Menu.buildFromTemplate(template));
}
let menuAutomatic;
updates.onChange(() => {
  const state = updates.getState();
  for (const win of editors.keys()) if (!win.isDestroyed()) win.webContents.send('sheet:update-state', state);
  if (state.automatic !== menuAutomatic) { menuAutomatic = state.automatic; installMenu(); }
});

function trusted(event) {
  const win = BrowserWindow.fromWebContents(event.sender);
  if (!editors.has(win) || event.sender !== win.webContents || event.senderFrame !== win.webContents.mainFrame ||
      event.senderFrame.url.split('#')[0] !== rendererURL) throw new Error('허용되지 않는 앱 요청입니다.');
  return editors.get(win);
}

ipcMain.handle('sheet:window-slot', event => trusted(event).slot);
ipcMain.handle('sheet:new-window', event => {
  trusted(event);
  if (!quitting) launchEditor();
});
ipcMain.handle('sheet:app-version', event => { trusted(event); return app.getVersion(); });
ipcMain.handle('sheet:update-state', event => { trusted(event); return updates.getState(); });
ipcMain.handle('sheet:update-action', async (event, command, value) => {
  trusted(event);
  if (command === 'automatic') {
    if (typeof value !== 'boolean') throw TypeError('업데이트 설정에는 참/거짓 값이 필요합니다.');
    await updates.setAutomatic(value);
  } else {
    const actions = { check: updates.checkOnly, download: updates.downloadUpdate, install: updates.installNow, manual: updates.openManual };
    if (!Object.hasOwn(actions, command) || value !== undefined) throw TypeError('허용되지 않는 업데이트 요청입니다.');
    await actions[command]();
  }
  return updates.getState();
});

function launchEditor(file) {
  const existing = file && ownerOf(file);
  if (existing) { show(existing); return; }
  void createWindow(file).catch(error => {
    if (!editors.size) return startupError(error);
    dialog.showErrorBox('새 창을 열 수 없습니다', error.message);
  });
}
function dispatchFiles() {
  if (!app.isReady() || quitting) return;
  while (fileOpenRequests.size) launchEditor(fileOpenRequests.take());
}
async function withNativeOperation(event, operation) {
  const state = trusted(event);
  if (state.pending) throw Error('다른 파일 작업이 끝난 후 다시 시도하세요.');
  state.pending = true;
  try { return await operation(state); }
  finally { state.pending = false; }
}

async function readWorkbookFile(file) {
  const stat = await fs.stat(file);
  if (!stat.isFile()) throw Error('통합 문서 파일을 선택하세요.');
  if (stat.size > MAX_FILE_BYTES) throw new Error('100 MB 이하의 통합 문서를 선택하세요.');
  const data = await fs.readFile(file);
  const originToken = /\.xlsm$/i.test(file) ? await vba.rememberFile(file, data) : undefined;
  return { name: path.basename(file), data: new Uint8Array(data), locationToken: fileLocations.stage(file), ...(originToken ? { originToken } : {}) };
}

async function readForEditor(state, file) {
  state.source = fileKey(file);state.sourceId=undefined;state.sourceDigest=undefined;
  try {
    const data = await readWorkbookFile(file);
    state.token = data.locationToken;
    state.sourceDigest = digest(data.data);
    return data;
  } catch (error) { state.source = undefined; throw error; }
}
ipcMain.handle('sheet:take-requested-file', (event, ...args) => {
  const state = trusted(event);
  if (args.length) throw TypeError('파일 열기 요청에는 경로나 인수가 필요하지 않습니다.');
  if (!state.request || state.closing) return null;
  return withNativeOperation(event, state => {
    const file = state.request;
    state.request = null;
    return readForEditor(state, file);
  });
});

ipcMain.handle('sheet:open-file', (event, documentId, occupied, kind) => withNativeOperation(event, async state => {
  const directory = await fileLocations.directory(documentId);
  prepareFileDialogLocation(systemPreferences, directory);
  const result = await dialog.showOpenDialog(state.win, {
    title: kind==='text'?'텍스트/CSV 열기':'통합 문서 열기', defaultPath: directory, properties: ['openFile','multiSelections'],
    filters: kind==='text'?[{name:'텍스트/CSV',extensions:['csv','tsv']}]:filters
  });
  if (result.canceled || state.win.isDestroyed()) return null;
  let first;
  for (const file of result.filePaths) {
    const existing = ownerOf(file);
    if (existing) { show(existing); continue; }
    if (!occupied && !state.source && !first) {
      first = file;
      state.source = fileKey(file);
    } else launchEditor(file);
  }
  return first ? readForEditor(state, first) : null;
}));

ipcMain.handle('sheet:confirm-file', async (event, payload) => {
  const state = trusted(event);
  if (!state.token || payload?.token !== state.token) throw Error('이 창의 파일 요청이 아닙니다.');
  state.token = undefined;
  if (payload.failed) { state.source = undefined; state.sourceDigest = undefined; return; }
  state.sourceId=payload.documentId;
  await fileLocations.confirm({...payload,digest:state.sourceDigest});
});

ipcMain.handle('sheet:save-file', (event, payload) => withNativeOperation(event, async state => {
  if (!payload || typeof payload.name !== 'string' || !(payload.data instanceof Uint8Array || Array.isArray(payload.data)) ||
      payload.data.length > MAX_FILE_BYTES || Array.isArray(payload.data) && payload.data.some(value => !Number.isInteger(value) || value < 0 || value > 255)) {
    throw new Error('저장할 파일 데이터가 올바르지 않습니다.');
  }
  if(payload.copyOnly!==undefined&&typeof payload.copyOnly!=='boolean'||payload.protectedName!==undefined&&(typeof payload.protectedName!=='string'||payload.protectedName.length>255))throw Error('사본 저장 정보가 올바르지 않습니다.');
  const basename = path.basename(payload.name).replace(/[<>:"/\\|?*\u0000-\u001f]/g, '_') || '통합 문서.xlsx';
  const extension = basename.toLowerCase().endsWith('.sheet.json') ? 'json' : path.extname(basename).slice(1).toLowerCase();
  const directory = await fileLocations.directory(payload.documentId);
  prepareFileDialogLocation(systemPreferences, directory);
  const result = await dialog.showSaveDialog(state.win, {
    title: payload.copyOnly?'기능을 제외한 XLSX 사본 저장':'통합 문서 저장', defaultPath: path.join(directory, basename),
    filters: [{ name: extension === 'xlsx' ? 'Excel 통합 문서 (*.xlsx)' : extension === 'xlsm' ? 'Excel 매크로 사용 통합 문서 (*.xlsm)' : extension.toUpperCase(), extensions: [extension || 'xlsx'] }],
  });
  if (result.canceled || !result.filePath) return null;
  const owner = ownerOf(result.filePath);
  if (owner && owner !== state.win) throw Error('다른 창에 열려 있는 파일입니다. 다른 이름으로 저장하세요.');
  state.writing = fileKey(result.filePath);
  try {
    if(payload.copyOnly)await fileLocations.assertCopyTarget(payload.documentId,result.filePath,payload.protectedName);
    const expected=state.sourceId===payload.documentId && state.source===state.writing && state.sourceDigest
      ? state.sourceDigest
      : await fileLocations.fingerprint(payload.documentId,result.filePath);
    const bytes=Buffer.from(payload.data);
    const written = await writeWorkbook({
      file:result.filePath, data:bytes, extension, expected, maxBytes:MAX_FILE_BYTES,
      beforeReplace:extension==='xlsm' ? file=>vba.markExport(file,bytes,payload.originToken) : undefined,
    });
    const ownDocument=!payload.copyOnly && (extension!=='csv' || state.source===state.writing);
    if (ownDocument) {state.source=state.writing;state.sourceId=payload.documentId;state.sourceDigest=written;}
    await fileLocations.remember(payload.documentId,result.filePath,ownDocument?written:undefined);
    return result.filePath;
  } finally { state.writing = undefined; }
}));

for(const [name,handler] of Object.entries({vbaProbe:()=>vba.probe(),vbaStart:payload=>vba.start(payload),vbaStatus:id=>vba.status(id),vbaCommand:payload=>vba.command(payload.id,payload.command),vbaResult:id=>vba.result(id),vbaCancel:id=>vba.cancel(id)})){
  ipcMain.handle('sheet:'+name,async(event,payload)=>{trusted(event);return handler(payload);});
}

ipcMain.on('sheet:set-title', (event, title) => {
  const {win} = trusted(event);
  if (typeof title === 'string') win.setTitle(title.slice(0, 250).replace(/[\r\n]/g, ' '));
});

ipcMain.on('sheet:close-ready', (event, result) => {
  const state = trusted(event), {closing, win} = state;
  if (!closing || result?.id !== closing.id) return;
  clearTimeout(closing.timer); const mode = closing.mode; state.closing = null;
  if (result.blocked || state.pending) {
    quitting = false;
    void updates.cancelInstall();
    return;
  }
  if (result.error) {
    quitting = false;
    void updates.cancelInstall();
    dialog.showErrorBox('자동 복구 저장 실패', '문서를 파일로 저장한 뒤 다시 종료하세요.\n' + String(result.error).slice(0, 500));
    return;
  }
  if (mode === 'reload') { win.webContents.reload(); return; }
  win.destroy();
  if (quitting && !editors.size) app.quit();
});
ipcMain.on('sheet:recovery-ready', event => { trusted(event).ready = true; });

ipcMain.handle('sheet:write-clipboard', (event, payload) => {
  trusted(event);
  if (!payload || typeof payload.text !== 'string' || typeof payload.html !== 'string' || Buffer.byteLength(payload.text) > 10*1024*1024 || Buffer.byteLength(payload.html) > 10*1024*1024) throw new Error('복사할 표 데이터가 너무 큽니다.');
  clipboard.write({ text: payload.text, html: payload.html });
});
ipcMain.handle('sheet:paste-clipboard', event => { trusted(event).win.webContents.paste(); });

ipcMain.handle('sheet:edit-text', (event, action) => {
  const {win} = trusted(event);
  const methods = { undo: 'undo', redo: 'redo', cut: 'cut', copy: 'copy', paste: 'paste', 'select-all': 'selectAll' };
  if (!Object.hasOwn(methods, action)) throw new Error('허용되지 않는 편집 요청입니다.');
  win.webContents[methods[action]]();
});

async function createWindow(file) {
  const used = new Set(Array.from(editors.values(), state => state.slot));
  let slot = 0;
  while (used.has(slot)) slot++;
  // Work areas are measured in device-independent pixels. A scaled laptop
  // can have fewer than 650 of them above the Windows taskbar.
  const bounds=screen.getDisplayNearestPoint(screen.getCursorScreenPoint()).workAreaSize;
  const win = new BrowserWindow({
    width: Math.min(1540,bounds.width), height: Math.min(970,bounds.height),
    minWidth: Math.min(800,bounds.width), minHeight: Math.min(480,bounds.height),
    title: 'Sheet Studio', backgroundColor: '#f3f3f3', show: false, autoHideMenuBar: true,
    ...(process.platform==='win32'?{titleBarStyle:'hidden',titleBarOverlay:{color:'#217346',symbolColor:'#ffffff',height:32}}:{}),
    icon: path.join(__dirname, 'app.png'),
    webPreferences: {
      preload: path.join(__dirname, 'preload.cjs'), contextIsolation: true,
      nodeIntegration: false, sandbox: true, webviewTag: false,
    },
  });
  const state = {win, slot, request:file, source:file && fileKey(file)};
  editors.set(win, state);
  win.on('focus', () => { lastActive = win; });
  win.on('closed', () => {
    clearTimeout(state.closing?.timer);
    editors.delete(win);
    if (lastActive === win) lastActive = undefined;
  });
  installMenu();
  win.webContents.setWindowOpenHandler(() => ({ action: 'deny' }));
  win.webContents.on('will-navigate', event => event.preventDefault());
  win.webContents.session.setPermissionRequestHandler((_contents, _permission, callback) => callback(false));
  win.webContents.session.setPermissionCheckHandler(() => false);
  const flushBefore = mode => {
    if (state.closing) return;
    const id = randomUUID();
    const timer = setTimeout(() => {
      state.closing = null; quitting = false;
      void updates.cancelInstall();
      dialog.showErrorBox('자동 복구 저장 대기', '저장을 마치지 못해 창을 유지했습니다. 문서를 파일로 저장한 뒤 다시 종료하세요.');
    }, 60000);
    state.closing = {id, timer, mode}; win.webContents.send('sheet:before-close', id);
  };
  win.webContents.on('will-prevent-unload', () => { flushBefore('reload'); });
  win.on('close', event => {
    if (win.webContents.isCrashed() || !win.webContents.getURL() || !state.ready) return;
    event.preventDefault(); flushBefore('close');
  });
  win.on('blur', () => { if (!win.webContents.isDestroyed()) win.webContents.send('sheet:window-blur'); });
  win.once('ready-to-show', () => win.show());
  try { await win.loadFile(rendererPath); }
  catch (error) {
    if (!win.isDestroyed()) win.destroy();
    throw error;
  }
}

function startupError(error) {
  console.error(error);
  dialog.showErrorBox('Sheet Studio를 시작할 수 없습니다', error.message);
  app.exit(1);
}

if (!app.requestSingleInstanceLock()) {
  app.quit();
} else {
  // Finder may send open-file before ready or before the renderer subscribes.
  app.on('open-file', (event, filename) => {
    event.preventDefault();
    if (fileOpenRequests.add(filename)) dispatchFiles();
  });
  fileOpenRequests.addArguments(process.argv, process.cwd());
  app.on('second-instance', (_event, argv, workingDirectory) => {
    fileOpenRequests.addArguments(argv, workingDirectory);
    if (fileOpenRequests.size) dispatchFiles();
    else if (activeWindow()) show(activeWindow());
    else launchEditor();
  });
  app.whenReady().then(async () => { if (fileOpenRequests.size) dispatchFiles(); else if (!editors.size) await createWindow(); await updates.start(); }).catch(startupError);
  app.on('activate', () => { if (!BrowserWindow.getAllWindows().length) void createWindow().catch(startupError); });
  app.on('before-quit', () => { quitting = true; });
  app.on('window-all-closed', () => { if(process.platform!=='darwin')vba.closeAll().finally(()=>app.quit()); });
}

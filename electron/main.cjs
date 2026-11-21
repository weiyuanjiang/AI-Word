const { app, BrowserWindow, clipboard, desktopCapturer, dialog, ipcMain, Menu, net, protocol, screen, shell } = require('electron');
const { constants: fileConstants } = require('node:fs');
const fs = require('node:fs/promises');
const path = require('node:path');
const { pathToFileURL } = require('node:url');
const { randomUUID } = require('node:crypto');
const { spawn } = require('node:child_process');
const { makeNativeSmartArt } = require('./smart-art-native.cjs');
const { openInstalledWord, readWordZone, strongestWordZone, wordZoneId, wordZoneFromId, writeWordZone } = require('./word-vba.cjs');
const { readWordLayout } = require('./word-layout.cjs');
const { createOleSessions, oleDocumentZone } = require('./ole-sessions.cjs');

const origin = 'wordapp://desktop';
const assetRoot = path.join(__dirname, '..', 'dist');
const fileFilters = [{ name: 'Word 文档', extensions: ['docx'] }, { name: 'Word 启用宏的文档', extensions: ['docm'] }, { name: '纯文本', extensions: ['txt'] }];
const maxFileBytes = 50 * 1024 * 1024;
const printPages = new Map();
const allowedFiles = new Set();
const oleSessions = createOleSessions({dialog,tempRoot:()=>app.getPath('temp'),canUsePath:filename=>validDocument(filename)&&allowedFiles.has(filename)});
const windows = new Map();
const recoveryWrites = new Map();
const documentWrites = new Map();
const nativeSmartArt = makeNativeSmartArt();
let settings = { recent: [], preferences: {}, macros: [] };
let settingsWrite = Promise.resolve();
let documentNumber = 0;
let focusedWindow;
let pairedWindows;

app.setName('Word Electron');
app.setAppUserModelId('local.word.electron');
app.once('will-quit',()=>nativeSmartArt.stop());
protocol.registerSchemesAsPrivileged([{ scheme: 'wordapp', privileges: { standard: true, secure: true, supportFetchAPI: true, corsEnabled: true } }]);

function dataFile(filename) {
  return path.join(app.getPath('userData'), filename);
}

async function atomicWrite(destination, data, wordZone = null) {
  const temporary = path.join(path.dirname(destination), `.${randomUUID()}.tmp`);
  try {
    await fs.writeFile(temporary, data, { flag: 'wx' });
    await writeWordZone(temporary, wordZone);
    await fs.rename(temporary, destination);
  } finally {
    await fs.rm(temporary, { force: true }).catch(() => {});
  }
}

async function readJson(filename, fallback) {
  try {
    return JSON.parse(await fs.readFile(dataFile(filename), 'utf8'));
  } catch {
    return fallback;
  }
}

function persistSettings() {
  const data = JSON.stringify(settings);
  settingsWrite = settingsWrite.catch(() => {}).then(() => atomicWrite(dataFile('settings.json'), data));
  return settingsWrite;
}

function handle(channel, handler) {
  ipcMain.handle(channel, (event, ...args) => {
    const context = windows.get(event.sender.id);
    if (!context || event.senderFrame !== event.sender.mainFrame || event.senderFrame.url !== `${origin}/index.html`) {
      throw new Error('无效的窗口请求');
    }
    return handler(context, ...args);
  });
}

function send(context, channel, data) {
  if (!context.window.isDestroyed()) context.window.webContents.send(channel,data);
}

function broadcast(channel, data) {
  for (const context of windows.values()) send(context,channel,data);
}

function windowDetails(context) {
  const group = context.group;
  const members = [...(group?.views || [])];
  const position = members.indexOf(context) + 1;
  const title = group?.document.title || 'Word';
  return { id: context.id, title: members.length > 1 ? `${title}:${position}` : title, document: Boolean(group), viewCount: members.length };
}

function windowList() {
  return [...windows.values()].map(windowDetails).filter(item => item.document);
}

function publishWindowList() {
  broadcast('app:window-list',windowList());
}

function focusWindow(context) {
  if (context.window.isMinimized()) context.window.restore();
  context.window.show();
  context.window.focus();
}

function activeWindow() {
  const active = BrowserWindow.getFocusedWindow();
  if (active) return windows.get(active.webContents.id) || focusedWindow;
  return focusedWindow || windows.values().next().value;
}

function detachDocument(context) {
  void oleSessions.clear(context);
  context.group?.views.delete(context);
  context.group = null;
  publishWindowList();
}

function attachDocument(context, document) {
  if (!document || typeof document.title !== 'string' || document.content?.type !== 'doc') throw new Error('无法关联文档');
  void oleSessions.clear(context);
  context.group?.views.delete(context);
  context.group = { id: randomUUID(), document, version: 1, views: new Set([context]) };
  publishWindowList();
  return groupState(context.group);
}

function groupState(group) {
  return group ? { id: group.id, version: group.version, document: group.document } : null;
}

function publishDocument(context, update) {
  const group = context.group;
  if (!group || update.id !== group.id) return { accepted: false, current: groupState(group) };
  if (update.version !== group.version) return { accepted: false, current: groupState(group) };
  if (!update.document || update.document.content?.type !== 'doc' || typeof update.document.title !== 'string') throw new Error('文档状态无效');
  const changeTitle = update.document.title !== group.document.title;
  group.document = update.document;
  group.version++;
  const current = groupState(group);
  for (const view of group.views) if (view !== context) send(view,'document:changed',current);
  if (changeTitle) publishWindowList();
  return { accepted: true, version: group.version };
}

function fileKey(filename) {
  return process.platform === 'win32' ? path.normalize(filename).toLowerCase() : path.normalize(filename);
}

function findFileWindow(filename) {
  const key = fileKey(filename);
  return [...windows.values()].find(context => {
    const current = context.group?.document;
    const openPath = current?.path || current?.source || context.startup?.file;
    return openPath && fileKey(openPath) === key;
  });
}

function enqueue(writes,key,work) {
  const operation = (writes.get(key) || Promise.resolve()).catch(() => {}).then(work);
  writes.set(key,operation);
  const clear = () => { if (writes.get(key) === operation) writes.delete(key); };
  operation.then(clear,clear);
  return operation;
}

function recoveryFile(id) {
  return dataFile(path.join('recovery',`${id}.json`));
}

function writeRecovery(id,draft) {
  const data = draft ? JSON.stringify(draft) : '';
  if (Buffer.byteLength(data) > maxFileBytes) throw new Error('文档超过自动恢复的大小上限');
  return enqueue(recoveryWrites,id,async () => {
    if (!data) return fs.rm(recoveryFile(id),{force:true});
    await fs.mkdir(dataFile('recovery'),{recursive:true});
    return atomicWrite(recoveryFile(id),data);
  });
}

async function latestRecovery(exclude) {
  const live = new Set([...windows.values()].map(context => context.group?.id));
  const files = await fs.readdir(dataFile('recovery')).catch(error => {
    if (error.code === 'ENOENT') return [];
    throw error;
  });
  const keys = files.filter(name => /^[a-f0-9-]{36}\.json$/.test(name));
  const candidates = await Promise.all(keys.map(async key => {
    const id = key.slice(0,-5);
    if (live.has(id) || id === exclude) return null;
    try { return { id, modified: (await fs.stat(recoveryFile(id))).mtimeMs }; } catch { return null; }
  }));
  for (const { id } of candidates.filter(Boolean).sort((a,b) => b.modified-a.modified)) {
    const document = await readJson(path.join('recovery',`${id}.json`),null);
    if (document) return { id, document };
  }
  const legacy = await readJson('recovery.json',null);
  return legacy ? { id:'legacy',document:legacy } : null;
}

function placeWindow(context, bounds) {
  if (context.window.isMinimized()) context.window.restore();
  if (context.window.isMaximized()) context.window.unmaximize();
  context.window.setBounds(bounds);
}

function comparisonState(context) {
  return pairedWindows?.views.includes(context) ? { paired: true, sync: pairedWindows.sync } : { paired: false, sync: false };
}

function endComparison(restore = true) {
  if (!pairedWindows) return;
  const { views, original } = pairedWindows;
  pairedWindows = null;
  views.forEach((context,index) => {
    if (context.window.isDestroyed()) return;
    if (restore) {
      placeWindow(context,original[index].bounds);
      if (original[index].maximized) context.window.maximize();
    }
    send(context,'app:comparison',comparisonState(context));
  });
}

function placeComparison() {
  const [left,right] = pairedWindows.views;
  const { x,y,width,height } = screen.getDisplayMatching(left.window.getBounds()).workArea;
  const split = Math.floor(width / 2);
  placeWindow(left,{ x,y,width:split,height });
  placeWindow(right,{ x:x+split,y,width:width-split,height });
}

function arrangeWindows(context) {
  const documents = [...windows.values()].filter(view => view.group);
  if (documents.length < 2) return false;
  endComparison(false);
  const { x,y,width,height } = screen.getDisplayMatching(context.window.getBounds()).workArea;
  const columns = height / documents.length >= 375 ? 1 : Math.ceil(Math.sqrt(documents.length));
  const rows = Math.ceil(documents.length / columns);
  documents.forEach((view,index) => {
    const col = index % columns;
    const row = Math.floor(index / columns);
    const left = Math.round(width * col / columns);
    const top = Math.round(height * row / rows);
    placeWindow(view,{x:x+left,y:y+top,width:Math.round(width*(col+1)/columns)-left,height:Math.round(height*(row+1)/rows)-top});
  });
  focusWindow(context);
  return true;
}

function validDocument(filename) {
  return typeof filename === 'string' && path.isAbsolute(filename) && /\.(?:doc[xm]|txt)$/i.test(filename);
}

function documentArg(args) {
  return args.findLast(arg => !arg.startsWith('-') && /\.(doc[xm]|txt)$/i.test(arg));
}

async function readBytes(filename, limit = maxFileBytes) {
  const stat = await fs.stat(filename);
  if (!stat.isFile() || stat.size > limit) throw new Error('文件超过可打开的大小或类型范围');
  return fs.readFile(filename);
}

async function readDocument(filename) {
  if (!validDocument(filename)) throw new Error('请选择 DOCX、DOCM 或 TXT 文件');
  const bytes = await readBytes(filename);
  const zone = /\.doc[xm]$/i.test(filename) ? await readWordZone(filename) : null;
  allowedFiles.add(filename);
  return { path: filename, name: path.basename(filename), bytes, sourceZone:wordZoneId(zone) };
}

async function remember(filename) {
  if (!validDocument(filename) || !allowedFiles.has(filename)) return;
  const key = fileKey(filename);
  const previous = settings.recent.find(item => fileKey(item.path) === key);
  settings.recent = [{ path: filename, name: path.basename(filename), date: new Date().toISOString(), pinned: Boolean(previous?.pinned) },
    ...settings.recent.filter(item => fileKey(item.path) !== key)].slice(0,30);
  await persistSettings();
  broadcast('app:recent-list',settings.recent);
}

function validFilename(title) {
  const value = String(title).replace(/[<>:"/\\|?*\x00-\x1f]/g,'_').replace(/[. ]+$/g,'').slice(0,180);
  return !value || /^(con|prn|aux|nul|com[1-9]|lpt[1-9])(?:\.|$)/i.test(value) ? '文档' : value;
}

function renderPrintPage(html, css) {
  const safeCss = css.replace(/<\//g, '<\\/');
  return `<!doctype html><html lang="zh-CN"><head><meta charset="utf-8"><meta http-equiv="Content-Security-Policy" content="default-src 'none'; style-src 'unsafe-inline'; img-src data:"><style>${safeCss}</style></head><body><main class="document">${html}</main></body></html>`;
}

async function withPrintWindow(html, css, operation) {
  if (typeof html !== 'string' || html.length > maxFileBytes || typeof css !== 'string' || css.length > 1_000_000) {
    throw new Error('打印内容超过可处理的范围');
  }
  const id = randomUUID();
  printPages.set(id, renderPrintPage(html, css));
  const printWindow = new BrowserWindow({ show: false, webPreferences: { sandbox: true, contextIsolation: true, nodeIntegration: false } });
  printWindow.webContents.setWindowOpenHandler(() => ({ action: 'deny' }));
  printWindow.webContents.on('will-navigate', event => event.preventDefault());
  try {
    await printWindow.loadURL(`${origin}/print/${id}`);
    await printWindow.webContents.executeJavaScript('Promise.all([...document.images].map(image => image.decode().catch(() => {}))).then(() => document.fonts.ready).then(() => true)');
    return await operation(printWindow.webContents);
  } finally {
    printPages.delete(id);
    if (!printWindow.isDestroyed()) printWindow.destroy();
  }
}

function registerHandlers() {
  handle('document:smart-art-render',(_context,model)=>nativeSmartArt.render(model));
  handle('app:initial', async context => {
    const startup = context.startup;
    context.startup = null;
    return { settings, recovery: await latestRecovery(), startup, file: context.pendingFile, attached: groupState(context.group),
      windowId: context.id, windows: windowList(), comparison: comparisonState(context) };
  });
  handle('app:preferences', async (_context, preferences) => {
    settings.preferences = { ...settings.preferences,...preferences };
    await persistSettings();
  });
  handle('app:store-macro',async (_context,macro) => {
    if (!macro || typeof macro.id!=='string' || !/^[\p{L}_][\p{L}\p{N}_]{0,79}$/u.test(macro.name||'') || !Array.isArray(macro.operations)) throw new Error('宏的名称或录制内容无效');
    if (Buffer.byteLength(JSON.stringify(macro)) > 17*1024*1024) throw new Error('宏的录制内容过大');
    const records=settings.macros || [];
    if (records.some(item=>item.id!==macro.id&&item.name.toLocaleLowerCase()===macro.name.toLocaleLowerCase())) throw new Error('已有同名宏');
    if (macro.shortcut&&records.some(item=>item.id!==macro.id&&item.shortcut===macro.shortcut)) throw new Error('快捷键已被其他宏使用');
    const index=records.findIndex(item=>item.id===macro.id);
    settings.macros=index<0?[...records,macro]:records.map((item,position)=>position===index?macro:item);
    await persistSettings();
    broadcast('app:macro-list',settings.macros);
    return settings.macros;
  });
  handle('app:remove-macro',async (_context,id) => {
    settings.macros=(settings.macros||[]).filter(item=>item.id!==id);
    await persistSettings();
    broadcast('app:macro-list',settings.macros);
    return settings.macros;
  });
  handle('app:document-number', () => ++documentNumber);
  handle('app:title-theme', (context,dark) => {
    context.window.setTitleBarOverlay({ color:dark?'#262626':'#e5e5e5',symbolColor:dark?'#eee':'#202020',height:47 });
  });
  handle('app:dirty', (context,value) => {
    if (context.group) context.group.document.dirty = Boolean(value);
  });
  handle('app:close-reply', (context,value) => {
    context.closing = false;
    if (value) {
      context.allowClose = true;
      context.window.close();
    }
  });
  handle('app:close-document-window', context => {
    if (windows.size < 2) return false;
    context.window.close();
    return true;
  });
  handle('app:window-activate', (_context,id) => {
    const target = windows.get(Number(id));
    if (target) focusWindow(target);
  });
  handle('app:window-arrange', context => arrangeWindows(context));
  handle('app:window-compare', (context,id) => {
    if (pairedWindows?.views.includes(context)) { endComparison(); return true; }
    const target = windows.get(Number(id));
    if (!target?.group || target === context) return false;
    endComparison();
    const views = [context,target];
    pairedWindows = { views, original: views.map(view => ({ bounds:view.window.getBounds(), maximized:view.window.isMaximized() })), sync:true };
    placeComparison();
    focusWindow(context);
    views.forEach(view => send(view,'app:comparison',comparisonState(view)));
    return true;
  });
  handle('app:window-compare-reset', context => {
    if (pairedWindows?.views.includes(context)) placeComparison();
  });
  handle('app:window-sync-scroll', context => {
    if (!pairedWindows?.views.includes(context)) return;
    pairedWindows.sync = !pairedWindows.sync;
    pairedWindows.views.forEach(view => send(view,'app:comparison',comparisonState(view)));
  });
  handle('app:window-scroll', (context,position) => {
    const paired = pairedWindows;
    if (!paired?.sync || !paired.views.includes(context) || !Number.isFinite(position)) return;
    send(paired.views.find(view => view !== context),'app:scroll-to',Math.max(0,Math.min(1,position)));
  });
  handle('document:attach', attachDocument);
  handle('document:detach', detachDocument);
  handle('document:publish', publishDocument);
  handle('document:new-window', (_context,document,options) => {
    const opened = createWindow({ kind:'document',pane:typeof options?.pane==='string'?options.pane:undefined });
    attachDocument(opened,document);
    return opened.id;
  });
  handle('document:duplicate-view', context => {
    if (!context.group) return false;
    const newView = createWindow({ kind:'view' });
    newView.group = context.group;
    context.group.views.add(newView);
    publishWindowList();
    return true;
  });
  handle('document:focus-open', (_context,filename) => {
    if (!validDocument(filename) || !allowedFiles.has(filename)) return false;
    const target = findFileWindow(filename);
    if (target) focusWindow(target);
    return Boolean(target);
  });
  handle('document:recover', (context,draft) => context.group ? writeRecovery(context.group.id,draft) : undefined);
  handle('document:keep-draft', (_context,draft) => writeRecovery(randomUUID(),draft));
  handle('document:latest-draft', context => latestRecovery(context.group?.id));
  handle('document:resolved-draft', (_context,id) => {
    if (id === 'legacy') return fs.rm(dataFile('recovery.json'),{force:true});
    if (typeof id === 'string' && /^[a-f0-9-]{36}$/.test(id)) return writeRecovery(id,null);
  });
  handle('document:open', async (context,directory) => {
    const defaultPath = typeof directory==='string'&&path.isAbsolute(directory)?directory:undefined;
    const selection = await dialog.showOpenDialog(context.window, { title: '打开',defaultPath,properties: ['openFile'], filters: [
      { name: '所有文档', extensions: ['docx', 'docm', 'txt'] }, ...fileFilters
    ] });
    return selection.canceled ? null : readDocument(selection.filePaths[0]);
  });
  handle('document:recent', async (_context,filename) => {
    if (!settings.recent.some(item => item.path === filename)) throw new Error('文件不在最近列表中');
    return readDocument(filename);
  });
  handle('document:startup', context => {
    const filename = context.pendingFile;
    context.pendingFile = undefined;
    return filename ? readDocument(filename) : null;
  });
  handle('document:drop', (_context,filename) => readDocument(filename));
  handle('document:remember', async (_context,filename) => { await remember(filename); return settings.recent; });
  handle('document:pin', async (_context,filename) => {
    const item = settings.recent.find(entry => entry.path === filename);
    if (item) {
      item.pinned = !item.pinned;
      await persistSettings();
      broadcast('app:recent-list',settings.recent);
    }
    return settings.recent;
  });
  handle('document:save-path', async (context,title,format,directory) => {
    const preferred = fileFilters.find(filter => filter.extensions.includes(format)) || fileFilters[0];
    const [extension] = preferred.extensions;
    const safeName = `${validFilename(title)}.${extension}`;
    const defaultPath = typeof directory==='string'&&path.isAbsolute(directory)?path.join(directory,safeName):safeName;
    const result = await dialog.showSaveDialog(context.window, { title: '另存为',defaultPath,
      filters: [preferred, ...fileFilters.filter(filter => filter !== preferred)] });
    if (result.canceled) return null;
    const filename = validDocument(result.filePath) ? result.filePath : `${result.filePath}.${extension}`;
    allowedFiles.add(filename);
    return { path: filename, name: path.basename(filename) };
  });
  handle('document:write', async (context,filename,bytes) => {
    if (!validDocument(filename) || !allowedFiles.has(filename) || !(bytes instanceof Uint8Array) || bytes.byteLength > maxFileBytes) {
      throw new Error('无法写入所选文档');
    }
    const owner = findFileWindow(filename);
    if (owner?.group && owner.group !== context.group && owner.group.document.path) throw new Error('此文件已在另一个 Word 窗口中打开');
    await enqueue(documentWrites,fileKey(filename),async () => {
      const document = context.group?.document;
      const source = document?.path || document?.source;
      const zone = /\.doc[xm]$/i.test(filename) ? strongestWordZone(await readWordZone(filename),
        validDocument(source) && await readWordZone(source), wordZoneFromId(oleDocumentZone(document))) : null;
      await atomicWrite(filename,bytes,zone);
    });
    await remember(filename).catch(() => {});
    return settings.recent;
  });
  handle('document:open-in-word', async context => {
    const document = context.group?.document;
    const filename = document?.path || document?.source;
    if (!validDocument(filename) || !/\.doc[xm]$/i.test(filename) || !allowedFiles.has(filename) || document.dirty) {
      throw new Error('请先保存当前 Word 文档');
    }
    await openInstalledWord(filename);
    return true;
  });
  handle('ole:pick-worksheet',oleSessions.pickWorksheet);
  handle('ole:begin',oleSessions.begin);
  handle('ole:finish',oleSessions.finish);
  handle('ole:cancel',(context,token)=>typeof token==='string'&&oleSessions.clear(context,token));
  handle('document:rename', async (context,title) => {
    const filename = context.group?.document.path;
    if (!filename || !allowedFiles.has(filename)) return null;
    const extension = path.extname(filename);
    const newName = `${validFilename(title)}${extension}`;
    const destination = path.join(path.dirname(filename),newName);
    if (destination === filename) return { path: filename, name: newName };
    await enqueue(documentWrites,fileKey(filename),async () => {
      if (fileKey(filename) === fileKey(destination)) {
        await fs.rename(filename,destination);
        return;
      }
      try { await fs.copyFile(filename,destination,fileConstants.COPYFILE_EXCL); }
      catch (error) { if (error.code === 'EEXIST') throw new Error('文件夹中已存在同名文件'); throw error; }
      try { await fs.unlink(filename); }
      catch (error) { await fs.rm(destination,{force:true}).catch(() => {}); throw error; }
    });
    allowedFiles.delete(filename);
    allowedFiles.add(destination);
    const relative = settings.recent.find(item => fileKey(item.path) === fileKey(filename));
    if (relative) Object.assign(relative,{path:destination,name:newName});
    await remember(destination).catch(() => {});
    return { path:destination,name:newName };
  });
  handle('document:confirm', async (context,name) => {
    const { response } = await dialog.showMessageBox(context.window, { type: 'warning', title: 'Microsoft Word',
      message: `是否保存对“${name}”的更改？`, buttons: ['保存', '不保存', '取消'], defaultId: 0, cancelId: 2, noLink: true });
    return ['save', 'discard', 'cancel'][response];
  });
  handle('document:image', async (context) => {
    const result = await dialog.showOpenDialog(context.window, { title: '插入图片', properties: ['openFile'],
      filters: [{ name: '图片', extensions: ['png', 'jpg', 'jpeg', 'gif', 'bmp', 'webp'] }] });
    if (result.canceled) return null;
    const filename = result.filePaths[0];
    return { name: path.basename(filename), bytes: await readBytes(filename, 15 * 1024 * 1024) };
  });
  handle('document:screenshot-sources',async context => {
    const sources = await desktopCapturer.getSources({ types:['screen','window'],thumbnailSize:{width:300,height:185},fetchWindowIcons:false });
    const available=sources.filter(source=>!source.thumbnail.isEmpty() && !/^window:\d+:1$/.test(source.id));
    context.screenshotSources=new Set(available.map(source=>source.id));
    return available.map(source=>({ id:source.id,name:source.name,screen:source.id.startsWith('screen:'),thumbnail:source.thumbnail.toDataURL() }));
  });
  handle('document:screenshot',async (context,id) => {
    if (!context.screenshotSources?.has(id)) throw new Error('请从可用的视窗中选择截图');
    const type = id.startsWith('screen:')?'screen':'window';
    const sources = await desktopCapturer.getSources({ types:[type],thumbnailSize:{width:2560,height:1600},fetchWindowIcons:false });
    const source=sources.find(item=>item.id===id);
    if (!source||source.thumbnail.isEmpty()) throw new Error('所选窗口或屏幕已关闭，无法截图');
    return { name:`${source.name} 截图`,bytes:source.thumbnail.toPNG() };
  });
  handle('document:csv', async (context) => {
    const result = await dialog.showOpenDialog(context.window, { title: '选择收件人数据', properties: ['openFile'],
      filters: [{ name: 'CSV 数据', extensions: ['csv'] }] });
    return result.canceled ? null : readBytes(result.filePaths[0], 5 * 1024 * 1024);
  });
  handle('document:printers', async context => (await context.window.webContents.getPrintersAsync()).map(({name,displayName,isDefault,status}) => ({name,displayName,isDefault,status})));
  handle('document:printer-properties',async (context,name) => {
    if (process.platform!=='win32') return;
    const printers = await context.window.webContents.getPrintersAsync();
    if (!printers.some(printer=>printer.name===name) || /["\x00-\x1f]/.test(name)) throw new Error('请选择可用的打印机');
    const system = path.join(process.env.SystemRoot || 'C:\\Windows','System32');
    const display = spawn(path.join(system,'rundll32.exe'),[`${path.join(system,'printui.dll')},PrintUIEntry`,'/e','/n',name],{ stdio:'ignore',cwd:system });
    await new Promise((resolve,reject)=>{ display.once('spawn',resolve);display.once('error',reject); });
    display.unref();
  });
  handle('document:preview', (_context,html,css,background) => withPrintWindow(html,css,contents => contents.printToPDF({ preferCSSPageSize:true,printBackground:background!==false })));
  handle('document:native-layout', async context => {
    const document = context.group?.document;
    const filename = document?.path || document?.source;
    if (!validDocument(filename) || !/\.doc[xm]$/i.test(filename) || !allowedFiles.has(filename) || document.dirty) {
      throw new Error('请先保存当前 Word 文档。');
    }
    if (wordZoneId(await readWordZone(filename)) >= 3) throw new Error('须在 Microsoft Word 中打开受保护的文件。');
    const stat = await fs.stat(filename);
    const before = `${stat.mtimeMs}:${stat.size}`;
    const cache = context.nativeLayout;
    if (cache?.file === filename && cache.stamp === before) return cache.bytes;
    const bytes = await readWordLayout(filename);
    context.nativeLayout = { file:filename, stamp:before, bytes };
    return bytes;
  });
  handle('document:pdf', async (context,title,html,css,background,native) => {
    const result = await dialog.showSaveDialog(context.window, { title: '发布为 PDF', defaultPath: `${validFilename(title)}.pdf`,
      filters: [{ name: 'PDF', extensions: ['pdf'] }] });
    if (result.canceled) return null;
    const filename = /\.pdf$/i.test(result.filePath) ? result.filePath : `${result.filePath}.pdf`;
    const document = context.group?.document;
    const original = context.nativeLayout;
    const sameDocument = native === true && original && !document?.dirty && (document?.path || document?.source) === original.file;
    const bytes = sameDocument ? original.bytes :
      await withPrintWindow(html,css,contents => contents.printToPDF({ preferCSSPageSize:true,printBackground:background!==false }));
    await atomicWrite(filename, bytes);
    return filename;
  });
  handle('document:print', (_context,html,css,options) => withPrintWindow(html, css, contents => new Promise((resolve, reject) => {
    const { deviceName,copies,collate,duplexMode,pagesPerSheet,pageRanges,pageSize,printBackground } = options || {};
    const printOptions = Object.fromEntries(Object.entries({deviceName,copies,collate,duplexMode,pagesPerSheet,pageRanges,pageSize}).filter(([,value])=>value!=null));
    contents.print({ ...printOptions,printBackground:printBackground!==false,silent:Boolean(deviceName) }, (success,error) => {
      if (success || error === 'Print job canceled') resolve(success);
      else reject(new Error(error || '打印失败'));
    });
  })));
  handle('app:link', (_context,url) => {
    const parsed = new URL(url);
    if (['https:', 'http:', 'mailto:'].includes(parsed.protocol)) return shell.openExternal(parsed.href);
  });
  handle('app:clipboard', (context,action) => {
    if (['cut', 'copy', 'paste', 'selectAll'].includes(action)) context.window.webContents[action]();
  });
  handle('app:read-clipboard-text', () => clipboard.readText());
  handle('app:copy-text', (_context,text) => clipboard.writeText(String(text)));
}

function createWindow(startup = null, pendingFile) {
  const window = new BrowserWindow({ width:1086,height:625,minWidth:510,minHeight:365,show:false,
    title: 'Word', icon:path.join(__dirname,'../dist/word.ico'), backgroundColor: '#e5e5e5', titleBarStyle: 'hidden',
    titleBarOverlay: { color: '#e5e5e5', symbolColor: '#202020', height: 47 },
    webPreferences: { preload: path.join(__dirname, 'preload.cjs'), sandbox: true, contextIsolation: true, nodeIntegration: false } });
  window.webContents.setWindowOpenHandler(() => ({ action: 'deny' }));
  window.webContents.on('will-navigate', event => event.preventDefault());
  window.webContents.session.setPermissionRequestHandler((_contents, _permission, respond) => respond(false));
  const context = { window,id:window.webContents.id,startup,pendingFile,group:null,closing:false,allowClose:false };
  windows.set(context.id,context);
  window.on('focus',() => { focusedWindow = context; });
  window.on('close', event => {
    const shared = (context.group?.views.size || 0) > 1;
    if (context.allowClose || (!context.group?.document.dirty && !shared)) return;
    event.preventDefault();
    if (context.closing) return;
    context.closing = true;
    send(context,'app:request-close',{ shared });
  });
  window.on('closed',() => {
    windows.delete(context.id);
    if (focusedWindow === context) focusedWindow = windows.values().next().value;
    if (pairedWindows?.views.includes(context)) endComparison();
    detachDocument(context);
  });
  window.once('ready-to-show',() => focusWindow(context));
  window.loadURL(`${origin}/index.html`);
  return context;
}

if (!app.requestSingleInstanceLock()) {
  app.quit();
} else {
  const arg = documentArg(process.argv);
  app.on('second-instance', (_event, args, cwd) => {
    const raw = documentArg(args);
    const context = activeWindow();
    if (!raw) { if (context) focusWindow(context); return; }
    const filename = path.resolve(cwd,raw);
    const opened = findFileWindow(filename);
    if (opened) { focusWindow(opened); return; }
    if (!context || context.group) createWindow({ kind:'file',file:filename },filename);
    else {
      context.pendingFile = filename;
      focusWindow(context);
      send(context,'document:launch');
    }
  });
  app.whenReady().then(async () => {
    Menu.setApplicationMenu(null);
    await fs.mkdir(dataFile('recovery'),{recursive:true});
    settings = await readJson('settings.json', settings);
    protocol.handle('wordapp', request => {
      const url = new URL(request.url);
      if (url.hostname !== 'desktop') return new Response('Not found', { status: 404 });
      if (url.pathname.startsWith('/print/')) {
        const html = printPages.get(url.pathname.slice(7));
        return new Response(html || '', { status: html ? 200 : 404, headers: { 'Content-Type': 'text/html; charset=utf-8' } });
      }
      const filename = path.resolve(assetRoot, `.${decodeURIComponent(url.pathname)}`);
      if (!filename.startsWith(`${assetRoot}${path.sep}`)) return new Response('Not found', { status: 404 });
      return net.fetch(pathToFileURL(filename).href);
    });
    registerHandlers();
    createWindow(null,arg ? path.resolve(arg) : undefined);
  });
  app.on('window-all-closed', () => app.quit());
}

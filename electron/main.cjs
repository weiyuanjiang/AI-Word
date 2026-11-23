const { app, BrowserWindow, clipboard, desktopCapturer, dialog, ipcMain, Menu, net, protocol, screen, shell } = require('electron');
const { constants: fileConstants, mkdirSync } = require('node:fs');
const fs = require('node:fs/promises');
const path = require('node:path');
const { pathToFileURL } = require('node:url');
const { randomUUID } = require('node:crypto');
const { execFile, spawn } = require('node:child_process');
/** @brief 应用窗口使用发布包中的产品名称。 */
const { productName } = require('../package.json');
const { makeNativeSmartArt } = require('./smart-art-native.cjs');
const { openInstalledWord, readWordZone, strongestWordZone, wordZoneId, wordZoneFromId, writeWordZone } = require('./word-vba.cjs');
const { readWordLayout } = require('./word-layout.cjs');
const { readWordSynonyms } = require('./word-thesaurus.cjs');
const { convertWordFile, wordImportExtensions } = require('./word-conversion.cjs');
const { createOleSessions, oleDocumentZone } = require('./ole-sessions.cjs');
const {normalizeWordTrust,trustPath,networkPath,wordTrustFingerprint,wordOpenProtection,assertWordTrustSave}=require('./word-trust.cjs');

const origin = 'wordapp://desktop';
const assetRoot = path.join(__dirname, '..', 'dist');
/** @brief 常规文件格式及固定版式输出各用独立的文件选择器。 */
const fileFilters = [
  {name:'Word 文档',extensions:['docx']},{name:'Word 启用宏的文档',extensions:['docm']},
  {name:'Word 97–2003 文档',extensions:['doc']},{name:'RTF 格式',extensions:['rtf']},
  {name:'OpenDocument 文本',extensions:['odt']},{name:'纯文本',extensions:['txt']},
];
const xpsFilter={name:'XPS 文档',extensions:['xps']};
/** @brief 本机设计资源的保存对话框只接收主题或样式集。 */
const designFileFilters={theme:{name:'Office 主题',extensions:['thmx']},styleSet:{name:'Word 模板',extensions:['dotx']}};
const saveExtensions=new Set(fileFilters.flatMap(filter=>filter.extensions));
const openExtensions=[...new Set([...saveExtensions,...wordImportExtensions])];
const openFileFilters=[{name:'所有文档',extensions:openExtensions},...fileFilters,{name:'PDF 文档',extensions:['pdf']}];
const maxFileBytes = 50 * 1024 * 1024;
const printPages = new Map();
const allowedFiles = new Set();
const oleSessions = createOleSessions({dialog,tempRoot:()=>app.getPath('temp'),canUsePath:filename=>validDocument(filename)&&allowedFiles.has(filename)});
const windows = new Map();
const recoveryWrites = new Map();
const documentWrites = new Map();
/** @brief 串行提交策略与文档信任事务，避免多窗口相互覆盖。 */
const trustWrites = new Map();
const nativeSmartArt = makeNativeSmartArt();
let settings = { recent: [], preferences: {}, macros: [], trust:normalizeWordTrust(), trustedDocuments:[], trustEvents:[] };
/** @brief 当前实例的策略修订号，供同时打开的设置窗口检测冲突。 */
let trustRevision = 0;
let settingsWrite = Promise.resolve();
let documentNumber = 0;
let focusedWindow;
let pairedWindows;
let installedFontList;

/** @brief 更新产品名称，原有的任务栏标识与本地数据目录继续承载用户数据。 */
app.setName(productName);
app.setAppUserModelId('local.word.electron');
if (!app.commandLine.hasSwitch('user-data-dir')) {
  /// 保留已有设置、最近文档、恢复文件和 Chromium 存储，显式指定的数据目录由 Electron 使用。
  const userData = path.join(app.getPath('appData'), 'Word Electron');
  mkdirSync(userData, { recursive: true });
  app.setPath('userData', userData);
  app.setPath('sessionData', userData);
}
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
  /// 未关联文档的窗口使用产品名称作为系统标题。
  const title = group?.document.title || productName;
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

/** @brief 返回本地文档的扩展名，用于选择已有的格式转换器。 */
const documentExtension=filename=>path.extname(filename).slice(1).toLowerCase();

/** @brief 检查系统选择器、启动参数及拖放提供的输入文件。 */
function validDocument(filename) {
  return typeof filename==='string'&&path.isAbsolute(filename)&&openExtensions.includes(documentExtension(filename));
}

function documentArg(args) {
  /// 启动参数过滤与普通打开共享同一扩展名列表。
  return args.findLast(arg=>!arg.startsWith('-')&&openExtensions.includes(documentExtension(arg)));
}

async function readBytes(filename, limit = maxFileBytes) {
  const stat = await fs.stat(filename);
  if (!stat.isFile() || stat.size > limit) throw new Error('文件超过可打开的大小或类型范围');
  return fs.readFile(filename);
}

/**
 * @brief 读取文档本体、最终路径、Windows 来源和 SHA-256 指纹。
 * @param {string} filename 用户选中的文档。
 * @returns {Promise<object>} 可供策略计算和打开文档的凭据。
 */
async function readDocumentIdentity(filename) {
  /// 同时读取正文、最终路径及实际文件的来源标记。
  const real=await fs.realpath(filename);
  const [bytes,zone]=await Promise.all([readBytes(real),readWordZone(real)]);
  return {bytes,real,sourceZone:wordZoneId(zone),fingerprint:wordTrustFingerprint(real,bytes)};
}

/**
 * @brief 汇总可供设置窗口显示的策略、版本和信任记录数量。
 * @returns {object} 供渲染进程使用的信任中心摘要。
 */
function trustSnapshot() {
  /// 指纹和完整路径保留在便携版的主进程配置中。
  return {policy:settings.trust,revision:trustRevision,trustedCount:settings.trustedDocuments.length,events:settings.trustEvents};
}

/**
 * @brief 在用户启用日志期间，记录应用内的策略事件。
 * @param {string} action 策略事件类型。
 * @param {string} [filename] 涉及的文件路径，仅记录文件名。
 * @param {string} [reason] 策略使用的来源或类型分组。
 */
function recordTrustEvent(action,filename='',reason='') {
  /// 保存最近一百条记录，范围限于当前应用的配置目录。
  if (!settings.trust.logging) return;
  settings.trustEvents=[{at:new Date().toISOString(),action,name:path.basename(filename),reason},...settings.trustEvents].slice(0,100);
  void persistSettings().catch(()=>{});
}

/**
 * @brief 检查文件阻止与来源规则后生成打开记录。
 * @param {string} filename 受支持的文档路径。
 * @returns {Promise<object>} 文档字节、文件名和保护状态。
 */
async function readDocument(filename) {
  /// 文件通过策略后才交给渲染进程解析。
  if (!validDocument(filename)) throw new Error('请选择 Word、RTF、ODT、PDF 或 TXT 文档。');
  const {bytes,real,sourceZone,fingerprint}=await readDocumentIdentity(filename);
  let protection;
  try {
    protection=wordOpenProtection(settings.trust,filename,real,sourceZone,fingerprint,settings.trustedDocuments);
  } catch (error) {
    recordTrustEvent('已阻止打开',filename,'文件类型');
    throw error;
  }
  if (protection) recordTrustEvent('已在受保护的视图中打开',filename,protection.reason);
  /// 受保护状态和来源仍依附于原文件；本机转换只接收已经检查过的字节。
  const extension=documentExtension(filename);
  /// PDF 文字层由应用自带的离线解析器处理。
  const converted=wordImportExtensions.has(extension)&&extension!=='pdf';
  const payload=converted?await convertWordFile(bytes,extension,'docx',maxFileBytes):bytes;
  allowedFiles.add(filename);
  return {path:filename,name:path.basename(filename),bytes:payload,sourceZone,protection,converted};
}

/**
 * @brief 规范并保存便携版信任中心策略，必要时清除已信任文档。
 * @param {object} _context 调用设置的窗口。
 * @param {object} change 设置快照、修订号和清除标记。
 * @returns {Promise<object>} 提交后的设置快照。
 */
function updateTrustSettings(_context,change) {
  /// 串行验证设置并解析新增位置，保留已经保存的离线目录。
  return enqueue(trustWrites,'settings',async()=>{
    if (change?.revision!==trustRevision) throw new Error('信任中心设置已在其他窗口更新，请重新打开此对话框。');
    const policy=normalizeWordTrust(change.policy);
    const existing=new Set(settings.trust.locations.map(item=>item.path.toLowerCase()));
    for (const item of policy.locations) {
      if (existing.has(item.path.toLowerCase())) continue;
      if (networkPath(item.path)&&!policy.networkLocations) throw new Error('添加网络位置前，请允许网络上的受信任位置。');
      const real=await fs.realpath(item.path).catch(()=>null);
      const canonical=trustPath(real);
      if (!canonical||!(await fs.stat(canonical).catch(()=>null))?.isDirectory()) throw new Error(`找不到文件夹“${item.path}”。`);
      if (networkPath(canonical)&&!policy.networkLocations) throw new Error('此文件夹指向网络位置。');
      item.path=canonical;
    }
    const previous={trust:settings.trust,trustedDocuments:settings.trustedDocuments};
    settings.trust=normalizeWordTrust(policy);
    if (change.clearDocuments===true) settings.trustedDocuments=[];
    try { await persistSettings(); }
    catch (error) { Object.assign(settings,previous); throw error; }
    trustRevision++;
    const snapshot=trustSnapshot();
    broadcast('app:trust',snapshot);
    return snapshot;
  });
}

/**
 * @brief 在用户确认后允许当前保护视图文档进入编辑，并按策略保存信任指纹。
 * @param {object} context 当前文档所在窗口。
 * @returns {Promise<boolean>} 当前文档已允许编辑时返回真。
 */
function enableTrustEditing(context) {
  /// 串行复查最新策略、当前窗口内容及文件指纹，避免接受已替换的文件。
  return enqueue(trustWrites,'settings',async()=>{
    const group=context.group,document=group?.document,protection=document?.protection;
    const filename=document?.path||document?.source;
    if (!protection||protection.locked||!validDocument(filename)||!allowedFiles.has(filename)) return false;
    const {real,sourceZone,fingerprint}=await readDocumentIdentity(filename);
    if (context.group!==group||group.document!==document) return false;
    if (fingerprint.key!==protection.fingerprint?.key||fingerprint.digest!==protection.fingerprint?.digest) {
      throw new Error('文档已发生变化。请重新打开后启用编辑。');
    }
    const current=wordOpenProtection(settings.trust,filename,real,sourceZone,fingerprint,settings.trustedDocuments);
    if (current?.locked) return false;
    if (current?.reason!=='fileBlock'&&!settings.trust.disableDocuments&&
        (settings.trust.networkDocuments||!networkPath(filename)&&!networkPath(real))) {
      const previous=settings.trustedDocuments;
      settings.trustedDocuments=[fingerprint,...previous.filter(item=>item.key!==fingerprint.key)].slice(0,512);
      try { await persistSettings(); }
      catch (error) { settings.trustedDocuments=previous; throw error; }
    }
    recordTrustEvent('已启用编辑',filename,protection.reason);
    return true;
  });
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

/**
 * @brief 获取 Windows 已安装的字体家族名称。
 * @returns {Promise<string[]>} 当前进程共享的字体家族列表。
 */
function installedFonts() {
  /// 通过只读系统字体接口枚举家族，避免在每次展开字体框时启动进程。
  if (process.platform !== 'win32') return Promise.resolve([]);
  if (installedFontList) return installedFontList;
  installedFontList = new Promise(resolve => {
    const command = '[Console]::OutputEncoding = [System.Text.UTF8Encoding]::new($false); ' +
      'Add-Type -AssemblyName System.Drawing; [System.Drawing.FontFamily]::Families | Select-Object -ExpandProperty Name';
    execFile('powershell.exe', ['-NoLogo','-NoProfile','-NonInteractive','-Command',command],
      { windowsHide: true, timeout: 10000 }, (error, stdout) => {
        /// 枚举失败时保留界面的基础字体和输入能力。
        const names = error ? [] : stdout.split(/\r?\n/).map(line => line.trim()).filter(Boolean);
        if (error) installedFontList = null;
        resolve(Array.from(new Set(names)));
      });
  });
  return installedFontList;
}

function registerHandlers() {
  handle('document:smart-art-render',(_context,model)=>nativeSmartArt.render(model));
  handle('app:initial', async context => {
    const startup = context.startup;
    context.startup = null;
    const publicSettings={recent:settings.recent,preferences:settings.preferences,macros:settings.macros,trust:settings.trust};
    return { settings:publicSettings, recovery: await latestRecovery(), startup, file: context.pendingFile, attached: groupState(context.group),
      windowId: context.id, windows: windowList(), comparison: comparisonState(context) };
  });
  handle('app:preferences', async (_context, preferences) => {
    settings.preferences = { ...settings.preferences,...preferences };
    await persistSettings();
  });
  /** @brief 将用户当前的功能区备份写入明确选择的本地文件。 */
  handle('app:export-ui-preferences',async(context,value)=>{
    if (typeof value!=='string'||Buffer.byteLength(value)>65536) throw new Error('功能区配置超出导出范围。');
    /// 使用系统保存对话框和既有的原子写入流程。
    const result=await dialog.showSaveDialog(context.window,{title:'导出功能区配置',defaultPath:`${productName} 功能区.json`,
      filters:[{name:`${productName} 界面设置`,extensions:['json']}]});
    if(result.canceled) return false;
    const filename=/\.json$/i.test(result.filePath)?result.filePath:result.filePath+'.json';
    await atomicWrite(filename,Buffer.from(value,'utf8'));
    return true;
  });
  /// 信任中心使用独立的策略版本和当前文档校验。
  handle('app:trust-settings',trustSnapshot);
  handle('app:trust-update',updateTrustSettings);
  handle('document:trust-editing',enableTrustEditing);
  /// 各文档窗口通过同一份系统字体缓存填充列表。
  handle('app:fonts', () => installedFonts());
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
    /// 合并打印通过新文档的真实打印页面处理，打印机由用户在该窗口选择。
    const opened = createWindow({ kind:'document',pane:typeof options?.pane==='string'?options.pane:undefined,
      showPrint:options?.showPrint===true });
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
  /// 只返回用户在系统对话框明确选中的目录。
  handle('app:choose-folder',async (context,directory)=>{
    const defaultPath=typeof directory==='string'&&path.isAbsolute(directory)?directory:undefined;
    const selection=await dialog.showOpenDialog(context.window,{title:'选择文件夹',defaultPath,properties:['openDirectory']});
    return selection.canceled?null:selection.filePaths[0];
  });
  handle('document:keep-draft', (_context,draft) => writeRecovery(randomUUID(),draft));
  handle('document:latest-draft', context => latestRecovery(context.group?.id));
  handle('document:resolved-draft', (_context,id) => {
    if (id === 'legacy') return fs.rm(dataFile('recovery.json'),{force:true});
    if (typeof id === 'string' && /^[a-f0-9-]{36}$/.test(id)) return writeRecovery(id,null);
  });
  handle('document:open', async (context,directory) => {
    const defaultPath = typeof directory==='string'&&path.isAbsolute(directory)?directory:undefined;
    const selection = await dialog.showOpenDialog(context.window, { title: '打开',defaultPath,properties: ['openFile'],filters:openFileFilters });
    return selection.canceled ? null : readDocument(selection.filePaths[0]);
  });
  handle('document:recent', async (_context,filename) => {
    if (!settings.recent.some(item => item.path === filename)) throw new Error('文件不在最近列表中');
    return readDocument(filename);
  });
  /** @brief 从系统文件选择器获取比较所需的文档内容。 */
  handle('document:comparison-file',async (context,role)=>{
    /// 比较与普通打开共用同一套文件读取、来源和只读规则。
    const title=role==='original'?'打开原文档':'打开修订的文档';
    const selection=await dialog.showOpenDialog(context.window,{title,properties:['openFile'],filters:openFileFilters});
    return selection.canceled?null:readDocument(selection.filePaths[0]);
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
    /// XPS 由发布入口独立选择，普通保存只使用可编辑格式。
    const filters=format==='xps'?[xpsFilter]:fileFilters;
    const preferred = filters.find(filter => filter.extensions.includes(format)) || filters[0];
    const [extension] = preferred.extensions;
    const safeName = `${validFilename(title)}.${extension}`;
    const defaultPath = typeof directory==='string'&&path.isAbsolute(directory)?path.join(directory,safeName):safeName;
    const result = await dialog.showSaveDialog(context.window, { title: format==='xps'?'发布为 XPS':'另存为',defaultPath,
      filters: [preferred, ...filters.filter(filter => filter !== preferred)] });
    if (result.canceled) return null;
    const chosen=documentExtension(result.filePath);
    const supported=format==='xps'?chosen==='xps':saveExtensions.has(chosen);
    const filename=supported?result.filePath:result.filePath+'.'+extension;
    /// 在系统对话框返回实际扩展名后检查对应的保存规则。
    assertWordTrustSave(settings.trust,filename);
    allowedFiles.add(filename);
    return { path: filename, name: path.basename(filename) };
  });
  handle('document:write', async (context,filename,bytes) => {
    const extension=typeof filename==='string'?documentExtension(filename):'';
    if (typeof filename!=='string'||!path.isAbsolute(filename)||(!saveExtensions.has(extension)&&extension!=='xps')||
        !allowedFiles.has(filename)||!(bytes instanceof Uint8Array)||bytes.byteLength>maxFileBytes) {
      throw new Error('无法写入所选文档');
    }
    const owner = findFileWindow(filename);
    if (owner?.group && owner.group !== context.group && owner.group.document.path) throw new Error('此文件已在另一个 Word 窗口中打开');
    await enqueue(documentWrites,fileKey(filename),async () => {
      const document = context.group?.document;
      const source = document?.path || document?.source;
      /// 规则在排队写入时再次读取，覆盖原位保存及多个窗口的并行操作。
      assertWordTrustSave(settings.trust,filename);
      if (document?.protection) throw new Error('此文档处于受保护的视图。');
      const zone = extension!=='txt'&&extension!=='xps' ? strongestWordZone(await readWordZone(filename),
        validDocument(source) && await readWordZone(source), wordZoneFromId(oleDocumentZone(document))) : null;
      /// 旧格式和 XPS 以原生 Word 转换后的字节原子保存。
      const converted=['doc','rtf','odt','xps'].includes(extension);
      const output=converted?await convertWordFile(bytes,'docx',extension,maxFileBytes):bytes;
      await atomicWrite(filename,output,zone);
    });
    if (extension!=='xps') await remember(filename).catch(() => {});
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
  /** @brief 在系统文件管理器中选中当前窗口所保存的本地文档。 */
  handle('document:show-location',async context=>{
    /// 按当前文档记录复核文件来源，渲染器无需提供文件路径。
    const filename=context.group?.document.path;
    if (!filename||!allowedFiles.has(filename)) return false;
    await fs.access(filename);
    shell.showItemInFolder(filename);
    return true;
  });
  /** @brief 读取用户从本机文件选择器指定的主题。 */
  handle('document:pick-theme',async context=>{
    /// 文件大小在读取前检查，主题由渲染器解析标准部件。
    const picked=await dialog.showOpenDialog(context.window,{title:'浏览主题',properties:['openFile'],filters:[designFileFilters.theme]});
    if (picked.canceled||!picked.filePaths[0]) return null;
    const filename=picked.filePaths[0];
    if ((await fs.stat(filename)).size>24*1024*1024) throw new Error('主题文件超出可读取的大小。');
    return fs.readFile(filename);
  });
  /** @brief 按用户选择的文件名保存独立的本地设计资源。 */
  handle('document:save-design',async(context,kind,title,bytes)=>{
    /// 仅接受登记的格式和有限大小的数据，写入保持原子性。
    const filter=Object.hasOwn(designFileFilters,kind)&&designFileFilters[kind];
    if (!filter||!ArrayBuffer.isView(bytes)||!bytes.byteLength||bytes.byteLength>24*1024*1024) return false;
    const [extension]=filter.extensions;
    const picked=await dialog.showSaveDialog(context.window,{title:kind==='theme'?'保存当前主题':'另存为新样式集',
      defaultPath:`${validFilename(title)}.${extension}`,filters:[filter]});
    if (picked.canceled||!picked.filePath) return false;
    const pathWithExtension=picked.filePath.toLowerCase().endsWith('.'+extension)?picked.filePath:picked.filePath+'.'+extension;
    await atomicWrite(pathWithExtension,Buffer.from(bytes));
    return true;
  });
  handle('document:confirm', async (context,name) => {
    /// 本应用负责文档关闭确认，系统对话框显示本应用名称。
    const { response } = await dialog.showMessageBox(context.window, { type: 'warning', title: productName,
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
  /// 设备模型选择器与本机 Word 的文件扩展名一致，读取用户明确选中的文件。
  handle('document:model-3d',async context=>{
    const extensions=['obj','3mf','ply','stl','glb'];
    const result=await dialog.showOpenDialog(context.window,{title:'插入 3D 模型',properties:['openFile'],filters:[
      {name:'所有的 3D 模型',extensions},
      ...extensions.map(extension=>({name:extension.toUpperCase()+' 3D 模型',extensions:[extension]})),
    ]});
    if (result.canceled) return null;
    const filename=result.filePaths[0],format=path.extname(filename).slice(1).toLowerCase();
    if (!extensions.includes(format)) throw new Error('请选择 OBJ、3MF、PLY、STL 或 GLB 模型。');
    return {name:path.basename(filename),format,bytes:await readBytes(filename,24*1024*1024)};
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
  /** @brief 仅从系统文件对话框选取可用于邮件合并的本地工作簿或文本数据。 */
  handle('document:csv', async (context) => {
    const result = await dialog.showOpenDialog(context.window, { title: '选取数据源', properties: ['openFile'],
      filters: [{ name: '所有数据源', extensions: ['xlsx','csv','tsv'] },{name:'Excel 工作簿',extensions:['xlsx']},
        {name:'文本数据',extensions:['csv','tsv']}] });
    if (result.canceled) return null;
    /// 渲染进程只收到支持的类型和文件字节。
    const file=result.filePaths[0];
    const kind=path.extname(file).slice(1).toLowerCase();
    if (!['xlsx','csv','tsv'].includes(kind)) throw new Error('请选择 Excel 工作簿或文本数据文件。');
    return {kind,bytes:await readBytes(file,5*1024*1024)};
  });
  /** @brief 同义词查询由已安装的本机校对组件执行。 */
  handle('document:thesaurus',(_context,text,language)=>readWordSynonyms(text,language));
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
    const { deviceName,copies,collate,duplexMode,pagesPerSheet,pageRanges,pageSize,printBackground,quick } = options || {};
    const printOptions = Object.fromEntries(Object.entries({deviceName,copies,collate,duplexMode,pagesPerSheet,pageRanges,pageSize}).filter(([,value])=>value!=null));
    /// 快速打印使用本机默认设备，其余路径保留已选择的设备和打印对话框。
    contents.print({ ...printOptions,printBackground:printBackground!==false,silent:quick===true||Boolean(deviceName) }, (success,error) => {
      if (success || error === 'Print job canceled') resolve(success);
      else reject(new Error(error || '打印失败'));
    });
  })));
  handle('app:link', (_context,url) => {
    const parsed = new URL(url);
    /// 仅使用信任中心当前允许的协议交给系统处理。
    if (settings.trust.linkProtocol[parsed.protocol]===true) return shell.openExternal(parsed.href);
    throw new Error('信任中心的协议设置已阻止此链接。');
  });
  handle('app:clipboard', (context,action) => {
    if (['cut', 'copy', 'paste', 'selectAll'].includes(action)) context.window.webContents[action]();
  });
  handle('app:read-clipboard-text', () => clipboard.readText());
  handle('app:copy-text', (_context,text) => clipboard.writeText(String(text)));
}

function createWindow(startup = null, pendingFile) {
  /// 标题栏与任务栏使用发布包内的多分辨率图标。
  const window = new BrowserWindow({ width:1086,height:625,minWidth:510,minHeight:365,show:false,
    title: productName, icon:path.join(assetRoot,'ai-word.ico'), backgroundColor: '#e5e5e5', titleBarStyle: 'hidden',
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
    /// 迁移以前保存在常规选项中的 Internet 保护设置。
    settings.trust=normalizeWordTrust(settings.trust,settings.preferences?.protectedView!==false);
    settings.trustedDocuments=Array.isArray(settings.trustedDocuments)?settings.trustedDocuments.slice(0,512):[];
    settings.trustEvents=Array.isArray(settings.trustEvents)?settings.trustEvents.slice(0,100):[];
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

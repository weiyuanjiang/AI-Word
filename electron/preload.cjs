const { contextBridge, ipcRenderer, webUtils } = require('electron');

const invoke = (channel, ...args) => ipcRenderer.invoke(channel, ...args);
const listen = (channel, handler) => ipcRenderer.on(channel, (_event,value) => handler(value));

contextBridge.exposeInMainWorld('desktop', {
  initial: () => invoke('app:initial'),
  documentNumber: () => invoke('app:document-number'),
  titleTheme: dark => invoke('app:title-theme',dark),
  preferences: value => invoke('app:preferences', value),
  /** @brief 使用系统目录选择器设置默认文件位置。 */
  chooseFolder: directory => invoke('app:choose-folder',directory),
  /** @brief 读取信任中心策略、版本和当前记录摘要。 */
  trustSettings: () => invoke('app:trust-settings'),
  /** @brief 保存设置窗口已确认的策略更改。 */
  updateTrustSettings: change => invoke('app:trust-update',change),
  /** @brief 在主进程重新核实文件后启用编辑。 */
  enableTrustEditing: () => invoke('document:trust-editing'),
  /** @brief 同步其他文档窗口已经应用的信任中心策略。 */
  onTrustSettings: handler => listen('app:trust',handler),
  /** @brief 异步读取供字体下拉列表使用的本机字体名称。 */
  installedFonts: () => invoke('app:fonts'),
  storeMacro: macro => invoke('app:store-macro',macro),
  removeMacro: id => invoke('app:remove-macro',id),
  onMacroList: handler => listen('app:macro-list',handler),
  dirty: value => invoke('app:dirty', value),
  closeReply: value => invoke('app:close-reply', value),
  closeDocumentWindow: () => invoke('app:close-document-window'),
  activateWindow: id => invoke('app:window-activate',id),
  arrangeWindows: () => invoke('app:window-arrange'),
  compareWindows: id => invoke('app:window-compare',id),
  resetComparison: () => invoke('app:window-compare-reset'),
  syncScroll: () => invoke('app:window-sync-scroll'),
  relayScroll: position => invoke('app:window-scroll',position),
  onCloseRequest: handler => listen('app:request-close', handler),
  onFileLaunch: handler => listen('document:launch', handler),
  onWindowList: handler => listen('app:window-list',handler),
  onRecentList: handler => listen('app:recent-list',handler),
  onComparison: handler => listen('app:comparison',handler),
  onScroll: handler => listen('app:scroll-to',handler),
  attachDocument: document => invoke('document:attach',document),
  detachDocument: () => invoke('document:detach'),
  publishDocument: update => invoke('document:publish',update),
  newDocumentWindow: (document,options) => invoke('document:new-window',document,options),
  duplicateView: () => invoke('document:duplicate-view'),
  focusOpen: filename => invoke('document:focus-open',filename),
  onDocumentChange: handler => listen('document:changed',handler),
  open: directory => invoke('document:open',directory),
  /** @brief 保存用户选择导出的本地界面配置。 */
  exportUiPreferences:value=>invoke('app:export-ui-preferences',value),
  /** @brief 从比较对话框选择原文档或修订文档。 */
  comparisonFile: role => invoke('document:comparison-file',role),
  openRecent: path => invoke('document:recent', path),
  openStartup: () => invoke('document:startup'),
  openDrop: file => invoke('document:drop', webUtils.getPathForFile(file)),
  remember: path => invoke('document:remember', path),
  pin: path => invoke('document:pin', path),
  savePath: (title,format,directory) => invoke('document:save-path',title,format,directory),
  openInWord: () => invoke('document:open-in-word'),
  pickOleWorksheet: () => invoke('ole:pick-worksheet'),
  beginOleEdit: id => invoke('ole:begin',id),
  finishOleEdit: token => invoke('ole:finish',token),
  cancelOleEdit: token => invoke('ole:cancel',token),
  write: (path, bytes) => invoke('document:write', path, bytes),
  recover: document => invoke('document:recover', document),
  keepDraft: document => invoke('document:keep-draft',document),
  latestDraft: () => invoke('document:latest-draft'),
  resolvedDraft: id => invoke('document:resolved-draft',id),
  rename: title => invoke('document:rename',title),
  /** @brief 请求系统显示当前本地文件的位置。 */
  showFileLocation:()=>invoke('document:show-location'),
  /** @brief 通过本地文件选择器读取主题。 */
  pickDesignTheme:()=>invoke('document:pick-theme'),
  /** @brief 保存从当前文档导出的本地主题或样式资源。 */
  saveDesignFile:(kind,title,bytes)=>invoke('document:save-design',kind,title,bytes),
  confirm: title => invoke('document:confirm', title),
  image: () => invoke('document:image'),
  /** @brief 打开系统模型选择器并读取所选的本地模型。 */
  model3D: () => invoke('document:model-3d'),
  screenshotSources: () => invoke('document:screenshot-sources'),
  screenshot: id => invoke('document:screenshot',id),
  csv: () => invoke('document:csv'),
  /** @brief 将本地查词参数发送到桌面词库服务。 */
  thesaurus:(text,language)=>invoke('document:thesaurus',text,language),
  printers: () => invoke('document:printers'),
  printerProperties: name => invoke('document:printer-properties',name),
  preview: (html, css, background) => invoke('document:preview', html, css, background),
  nativeLayout: () => invoke('document:native-layout'),
  pdf: (title, html, css, background, native) => invoke('document:pdf', title, html, css, background, native),
  print: (html, css, options) => invoke('document:print', html, css, options),
  openLink: url => invoke('app:link', url),
  clipboard: action => invoke('app:clipboard', action),
  readText: () => invoke('app:read-clipboard-text'),
  renderSmartArt: model => invoke('document:smart-art-render',model),
  copyText: text => invoke('app:copy-text', text),
});

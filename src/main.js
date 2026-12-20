import './style.css';
import './workspace.css';
import './office-controls.css';
import './word-document-ribbon.css';
import './word-import-layout.css';
import './word-equations.css';
import './word-ink-tools.css';
import './word-menu-states.css';
import './ai-ui.css';
/** @brief 渲染进程标题与应用发布名称一致。 */
import { productName } from '../package.json';
import * as fileScreens from './backstage.js';
import * as wordDialogs from './dialogs.js';
import { createEditor, getHeadings, highlightSearch, paginateEditor, replaceMatches } from './editor.js';
import { paginateColumns } from './column-layout.js';
import { dialog, dismissDialog, field, prompt, showOptions } from './dialogs.js';
import { NodeSelection, Selection, TextSelection } from '@tiptap/pm/state';
import { closeHistory, undoDepth } from '@tiptap/pm/history';
import { menuContent } from './menus.js';
import { clamp, defaultPreferences, dimensions, drawingGridSettings, effectiveMargins, escapeHtml as h, facingPages, getStats, languageLabels, makeDocument,
  normalizeLayout, normalizeWordThemeScheme, paragraph, templates } from './model.js';
import { printContent, renderPdf, sheetPrintPayload } from './printing.js';
import { showNativeLayout } from './native-layout-view.js';
import { characterGrid, lineGrid, renderPageAppearance, wordSectionFlow } from './page-appearance.js';
import { getRibbonCommands, miniFormatRibbon, renderRibbon, tabs } from './ribbon.js';
import { $, $$, button, close, icon, menuItems, paintIcons } from './ui.js';
import { wordMenuChoices, wordMenuNext } from './word-menu-navigation.js';
import { readDocx, writeDocx } from './word-format.js';
import { fieldName } from './word-fields.js';
import { formatWordOrdinal } from './word-numbering.js';
import { decodeText } from './merge.js';
import { createActions, renderSidePane } from './actions.js';
import { decodeImage } from './graphics.js';
import { renderSvgToPngDataUrl } from './ai-diagram.js';
import { buildRichHeaderFooterPatch, extractStoryRichConfig } from './header-footer-story.js';
import { createDocumentFromSystemTemplate } from './ai-template-trainer.js';
import { applyWordReferenceVersions,wordReferenceChanges,wordReviewStoryLayout } from './word-reference-comparison.js';
import { wordComparisonSources } from './word-comparison-dialog.js';
import { flushSmartArt, smartArtMenu, smartArtRibbonState, syncSmartArtPane } from './smart-art-design.js';
import { createDocumentSync } from './window-sync.js';
import * as findOptions from './find-options.js';
import { chooseLocation, collectLocations, goToLocation, replaceFormattedMatches } from './find-editing.js';
import { createKeyTips } from './keytips.js';
import './i18n-word-styles.css';
import { getUiLanguageMeta, getUiLanguagePreference, initUiI18n, localizeDomSubtree, setUiLanguage, translateUiText } from './i18n.js';
import { createMacroTools } from './macros.js';
import { createOleTools, markOleSource, oleOnCanvas } from './ole-tools.js';
import { chooseDocumentIcon, chooseScreenshot, prepareInsertedDocument } from './insert-tools.js';
import { objectGroupAvailability, selectObjectOnCanvas } from './object-tools.js';
import { objectTypes, wrappingMode } from './object-layout.js';
import { syncFormattingMarks } from './formatting-marks.js';
import { wordDesignRules, wordDesignSpacing } from './word-design.js';
import { readThemeFile, writeStyleSetFile, writeThemeFile } from './word-design-files.js';
import { fontPickerMenu, fontSizePoints } from './font-picker.js';
import { wordSelectionFont } from './word-typography.js';
import { loadQuickTables, quickTableMenu } from './quick-table-gallery.js';
import { loadWordMapBoundaries } from './chart-map-boundaries.js';
import { rustWasmReady } from './rust-wasm.js';
import { dismissMapDataWindow } from './chart-tools.js';
import { showTrustCenter } from './word-trust-ui.js';
import { tableDesignSelection } from './table-design.js';
import { bindRibbonTips, previewRibbonCommand } from './ribbon-preview.js';
import { wordQuickAccessCommands, wordQuickAccessOrder, wordQuickAccessVisible, wordShortcutCommands, wordShortcutKey } from './word-ui-preferences.js';
import { importWordPdf } from './word-pdf-import.js';
import { activeQuickStyle, quickCustomStyleRules, quickStyleChoices } from './word-quick-styles.js';
import { wordManagedStyleRules, wordStyleChoices, wordUsedStyles } from './word-style-management.js';
import { bibliographyStyle, normalizeBibliographySource } from './word-bibliography.js';
import { wordReviewAppearance, wordReviewRules } from './word-review-options.js';
import { createAiWorkspace } from './ai-ui.js';
import { bindWordCanvasInteractions, createWordKeyboardController } from './word-interaction.js';

const desktop = window.desktop;
const { renderBackstage, renderRecent } = fileScreens;
const state = {
  prefs: { ...defaultPreferences }, document: makeDocument(), open: false, backstage: 'home', recovery: null,
  tab: 'home', recent: [], recentFilter: 'all', navTab: 'headings', mode: 'print', focus: false, collapsed: false,
  tracking: false, review: 'all', side: '', comment: '', restricted: false, pages: 1, printPages: null,
  reviewFlags:{comments:true,content:true,format:true}, reviewPane:'vertical',reviewBalloons:'format',reviewAuthor:'',reviewAuthors:[],trackingMode:'everyone',
  protectedView:false,
  /** @brief 当前便携版配置中的策略，由所有文档窗口共享。 */
  trust:null,
  find: { query: '', replacement: '', matchCase: false, matches: [], index: -1, replace: false },
  merge:{headers:[],records:[],index:0,preview:false,highlighted:false,kind:'普通 Word 文档'},
  revision: 0, defaultLayout: {}, sources: [], citationStyle: 'APA',
  windowId: 0, windows: [], comparison: { paired:false,sync:false }, split: false, splitRatio: .5,
  printing: { copies:1,printers:[],loaded:false,canOpenProperties:true }, recoveryId: null,
  macros: [], macroStatus:'',
  systemTemplates: [],
};
const workspace = $('#workspace');
const backstage = $('#backstage');
const navigation = $('#navigation');
const ribbon = $('#ribbon');
const tabStrip = $('#tabs');
const canvas = $('#canvas');
/** @brief 用局部样式表应用当前文档的设计规则。 */
const designStyles=document.head.appendChild(document.createElement('style'));
/** @brief 将审阅者筛选应用到正文中的对应批注和修订。 */
const reviewStyles=document.head.appendChild(document.createElement('style'));
const nativeLayoutContainer = $('#word-layout-view');
const page = $('#page');
const lowerCanvas = $('#lower-canvas');
const lowerPage = $('#lower-page');
const pageStat = $('#page-stat');
const wordStat = $('#word-stat');
const statusNote = $('#status-note');
const popup = $('#popup');
const miniToolbar = $('#mini-toolbar');
const pane = $('#side-pane');
const commandSearch = $('#command-search');
let editor;
let primaryEditor;
let lowerEditor;

/** @brief 缓存当前文档中与引用、批注和修订命令有关的结构。 */
const ribbonDocumentState=new WeakMap();

/**
 * @brief 按当前编辑器文档计算需要启用的引用和修订命令。
 * @param {import('@tiptap/pm/model').Node} doc ProseMirror 文档。
 * @returns {object} 结构和修订标志。
 */
function ribbonReferences(doc) {
  /// 选区移动沿用结构缓存，正文改变时重新统计。
  if (!ribbonDocumentState.has(doc)) {
    const info={toc:false,figures:false,index:false,authorities:false,revisions:false,authors:new Set()};
    /// 批注及页眉页脚等独立修订也可通过功能区统一审阅。
    for (const item of wordReferenceChanges(doc.attrs.wordReferenceChanges)) if (!item.status) {
      info.revisions=true;
      if (item.author) info.authors.add(item.author);
    }
    doc.descendants(node=>{
      info.toc ||= Boolean(node.attrs.wordToc||node.type.name==='tableOfContents'||node.attrs.wordStyleId==='TOCHeading');
      info.figures ||= node.attrs.wordStyleId==='TableofFigures';
      /// 本机 Word 保存后的本地化样式编号可通过结果域识别。
      const code=node.type.name==='wordField'?fieldName(node.attrs.instruction):'';
      info.index ||= code==='INDEX'||node.attrs.wordStyleId==='Index1';
      info.authorities ||= code==='TOA'||node.attrs.wordStyleId==='TableofAuthorities';
      /// 审阅功能区同时识别格式区块、表格及行内对象的修订。
      const block=node.attrs.wordBlockRevision;
      info.revisions ||= Boolean(block)||node.marks.some(mark=>mark.type.name==='revision');
      if (block?.author) info.authors.add(block.author);
      for (const mark of node.marks) if (mark.type.name==='revision'&&mark.attrs.author) info.authors.add(mark.attrs.author);
    });
    ribbonDocumentState.set(doc,info);
  }
  return ribbonDocumentState.get(doc);
}
let busy = false;
let recoveryTimer;
/** @brief 最后一次成功保存的自动恢复副本，供关闭文档时选择保留。 */
let lastRecoveryDraft=null;
let autosaveTimer;
let toastTimer;
let refreshTimer;
let pendingSyncHasUserTyping = false;
let preferencesTimer;
let popupAnchor;
let lastPopup;
/** @brief 从主菜单向外展开的各级功能区菜单。 */
const submenuPanels=[];
let submenuTimer;
let activeCanvas = canvas;
let scrollRelayTimer;
let ignoreRelayedScrollUntil = 0;
let lastTitleTheme;
let pageFrame;
let scrollStatusFrame = 0;
let pageStatus;
const canvasPageCounts = new WeakMap();
const documentWordCounts = new WeakMap();
let visibleSection = -1;
let navigationTimer;
let nativeLayoutView;
let nativeLayoutRequest = 0;
let nativeLayoutPending = false;
let outlineCollapsed = new Set();
const canvasPageGap = 16;

const report = error => notify(error?.message?.replace(/^Error invoking remote method '[^']+': Error: /, '') || String(error));
const documentSync = createDocumentSync(desktop,{
  read:() => state.document,
  apply:applySharedDocument,
  conflict:() => { notify('另一窗口已更新。此窗口的冲突更改已保存到文档恢复。'); void loadRecovery(); },
  error:report,
});
const keyTips = createKeyTips({ tab:()=>state.tab,backstage:()=>state.backstage,isOpen:()=>state.open,
  onTab:key=>commands.tab(key),onCommand:target=>target.dataset.menu?menuAt(target.dataset.menu,target):void dispatch(target.dataset.action,target.dataset.arg,target) });
const macroTools = createMacroTools({ state,currentEditor:()=>editor,isEditable:()=>state.open&&isEditable(),desktop,notify,setLayout,
  openWord: (mode,name) => fileTask(() => openDocumentInWord(mode,name)),
  refresh:() => { updateMacroIndicators(); syncRibbon(); } });
const aiWorkspace = createAiWorkspace({
  desktop,
  getEditor: () => editor,
  getDocument: () => state.document,
  getPageAtPos: pos => app.pageAt(pos),
  getPageCount: () => state.pages || 1,
  setLayout,
  getSystemTemplates: () => state.systemTemplates || [],
  saveSystemTemplate: async tpl => {
    const saved = desktop.saveSystemTemplate
      ? await desktop.saveSystemTemplate(tpl)
      : { ...tpl, id: tpl.id || crypto.randomUUID(), updatedAt: new Date().toISOString() };
    const rest = (state.systemTemplates || []).filter(item => item.id !== saved.id);
    state.systemTemplates = [saved, ...rest];
    if (state.backstage) renderShell();
    return saved;
  },
  renameSystemTemplate: async (id, name, description) => {
    if (desktop.renameSystemTemplate) {
      state.systemTemplates = await desktop.renameSystemTemplate(id, name, description);
    } else {
      state.systemTemplates = (state.systemTemplates || []).map(t => t.id === id ? { ...t, name, ...(description !== undefined ? { description } : {}) } : t);
    }
    if (state.backstage) renderShell();
    return state.systemTemplates;
  },
  deleteSystemTemplate: async id => {
    if (desktop.deleteSystemTemplate) {
      state.systemTemplates = await desktop.deleteSystemTemplate(id);
    } else {
      state.systemTemplates = (state.systemTemplates || []).filter(t => t.id !== id);
    }
    if (state.backstage) renderShell();
    return state.systemTemplates;
  },
  pickTemplateSourceDoc: async () => {
    if (!desktop.pickTemplateSource) return null;
    const rec = await desktop.pickTemplateSource();
    if (!rec) return null;
    const doc = await decodeRecord(rec);
    return { doc, name: rec.name, path: rec.path };
  },
  openFromSystemTemplate: async (tplId, options = {}) => {
    const tpl = (state.systemTemplates || []).find(t => t.id === tplId);
    if (!tpl) return false;
    const nextDoc = createDocumentFromSystemTemplate(tpl, `文档${await desktop.documentNumber()}`, options);
    await openNewDocument(nextDoc);
    return true;
  },
  applySystemTemplatePackage: (tpl, stageStore) => {
    if (!tpl || !state.open || !editor) return;
    const beforeLayout = structuredClone(state.document.layout || {});
    const nextLayout = structuredClone(tpl.layout || {});
    if (tpl.nativeStyles) state.document.nativeStyles = tpl.nativeStyles;
    if (tpl.nativeTheme) state.document.nativeTheme = structuredClone(tpl.nativeTheme);
    state.document.systemTemplateId = tpl.id;
    state.document.systemTemplateName = tpl.name;
    setLayout({ ...nextLayout, applyTo: 'document' });
    stageStore?.stageLayoutUnit?.({
      beforeLayout,
      afterPatch: nextLayout,
      summary: `应用系统模版「${String(tpl.name || '').slice(0, 14)}」版式`,
      detail: tpl.description || '继承模版纸张、页边距、页眉徽标与页码规范',
    });
  },
  refreshNotes: () => {
    editorActions?.updateNoteLabels?.(state.document.layout?.noteSettings);
    markDirty();
    updatePane();
    syncRibbon();
  },
  captureDocumentSnapshot: () => {
    if (!state.open || !editor || !state.document) return null;
    const { source, vbaProject, comparisonSources, ...mutableDoc } = state.document;
    return structuredClone({
      ...mutableDoc,
      content: documentContent(editor),
    });
  },
  restoreDocumentSnapshot: snapshot => {
    if (!snapshot || !state.open || !editor || !isEditable()) return false;
    clearTimeout(refreshTimer);
    pendingSyncHasUserTyping = false;
    dismissMapDataWindow();
    closeNativeLayout();
    const cloned = structuredClone(snapshot);
    const nextDoc = {
      ...state.document,
      ...cloned,
      path: state.document.path,
      source: state.document.source,
      vbaProject: state.document.vbaProject,
      comparisonSources: state.document.comparisonSources,
      title: state.document.path ? state.document.title : (cloned.title || state.document.title),
      protection: state.document.protection,
    };
    state.document = nextDoc;
    state.citationStyle = bibliographyStyle(nextDoc.citationStyle);
    state.revision++;
    state.printPages = null;
    state.headerStory = null;
    for (const instance of [primaryEditor, lowerEditor]) {
      if (instance) replaceDocumentContent(instance, nextDoc.content, nextDoc.layout);
    }
    markDirty();
    documentSync.changed();
    scheduleRecovery();
    renderShell();
    if (state.find.query) refreshFind(false);
    else renderNavigation();
    updatePane();
    syncRibbon();
    syncStatus();
    schedulePagination();
    return true;
  },
  isEditable: () => state.open && isEditable(),
  isOpen: () => state.open && !state.backstage,
  notify,
  hideMiniToolbar,
});

function updateMacroIndicators() {
  state.macroStatus=macroTools.status();
  const indicator=$('#macro-indicator');
  indicator.hidden=!state.macroStatus;
  indicator.textContent=state.macroStatus==='paused'?'录制已暂停':'正在录制宏';
  const root=$('#quick-macros');
  root.innerHTML=state.macros.filter(item=>item.pinned).map(item=>`<button type="button" class="title-button" data-action="macroRun" data-arg="${h(item.id)}" title="${h(item.name)}" aria-label="${h(item.name)}" ${state.macroStatus?'disabled':''}>${icon('TerminalSquare')}</button>`).join('');
  paintIcons(root);
}

function notify(message) {
  const toast = $('#toast');
  toast.textContent = message;
  toast.hidden = false;
  clearTimeout(toastTimer);
  toastTimer = setTimeout(() => { toast.hidden = true; }, 4400);
}

function context() {
  /// 功能区根据批注数量及当前选中的批注确定命令状态。
  const comments=state.document.notes.filter(note=>note.kind==='comment');
  /// 从文档结构与应用状态生成选项卡的禁用条件和当前值。
  const referenceState=ribbonReferences(editor.state.doc);
  /// 开始选项卡显示当前文档的推荐样式和格式限制。
  const management=state.document.layout.styleManagement;
  const ribbonStyles=state.tab==='home'&&management?wordStyleChoices(state.document.nativeStyles,management,editor.state.doc).slice(0,4):null;
  state.reviewAuthors=[...new Set([...referenceState.authors,...comments.map(note=>note.author).filter(Boolean)])];
  return { editor,prefs:state.prefs,mode:state.mode,tracking:state.tracking,mergeCount:state.merge.records.length,recipient:state.merge.index,
    mergeKind:state.merge.kind,mergePreview:state.merge.preview,mergeHighlighted:state.merge.highlighted,mergeSourceCount:state.merge.source?.records.length||0,
    reviewDisplay:state.review,hasRevisions:referenceState.revisions,citationStyle:state.citationStyle,referenceState,
    noteCount:state.document.notes.length-comments.length,
    split:state.split,comparison:state.comparison,windowCount:state.windows.length,editingHeader:state.headerStory?.kind,
    storyLayout:state.headerStory ? sections()[state.headerStory.section]?.layout : null,macroStatus:state.macroStatus,objectGroup:state.objectGroup,
    ribbonColors:state.ribbonColors,nativeLayoutAvailable:Boolean(state.document.path || state.document.source),smartArt:smartArtRibbonState(app),
    designLayout:state.document.layout,ribbonStyles,commentCount:comments.length,selectedComment:comments.some(note=>note.id===state.comment),
    inkTool:state.inkTool||'select',inkPens:state.inkPens,inkHidden:state.inkHidden,contentDesignMode:state.contentDesignMode,
    modelPanZoom:Boolean(state.modelPan&&state.modelPan===editor.state.selection.node?.attrs.objectId) };
}

function renderTabStrip() {
  const objectKind=editor?.state.selection.node?.type.name;
  /// 图表选中时展示设计和格式选项卡，其他对象沿用各自的上下文命令。
  const contextual = state.headerStory ? ['headerFooter'] : objectKind==='wordEquation' ? ['equation'] : objectKind==='image' ? ['picture'] : objectKind==='wordSmartArt' ? ['smartArtDesign','smartArtFormat'] : objectKind==='wordChart' ? ['chartDesign','chartFormat'] : objectKind==='wordModel3D' ? ['model3D'] : objectTypes.has(objectKind)&&objectKind!=='wordInk' ? ['shapeFormat'] :
    editor?.isActive('table') ? ['tableDesign','table'] : [];
  const conditional = ['tableDesign','table','picture','shapeFormat','smartArtDesign','smartArtFormat','chartDesign','chartFormat','model3D','headerFooter','equation'];
  if (conditional.includes(state.tab) && !contextual.includes(state.tab)) state.tab = 'home';
  const hidden = state.prefs.hiddenRibbonTabs || [];
  if (hidden.includes(state.tab)) state.tab = Object.keys(tabs).find(key=>key!=='file'&&!conditional.includes(key)&&!hidden.includes(key)) || 'home';
  /// 使用选项页保存的主选项卡顺序，文件和上下文选项卡保留位置。
  const mainTabs=Object.keys(tabs).filter(key=>key!=='file'&&!conditional.includes(key));
  const order=[...new Set([...(state.prefs.ribbonTabOrder||[]),...mainTabs])].filter(key=>mainTabs.includes(key));
  const buttons = ['file',...order,...contextual].filter(key=>!hidden.includes(key)).map(key=>[key,tabs[key]]);
  if (state.prefs.developer) buttons.push(['developer','开发工具']);
  const structure = buttons.map(([key])=>key).join(' ');
  if (tabStrip.dataset.ribbonTabs === structure) {
    updateTabSelection();
    return;
  }
  tabStrip.innerHTML = buttons.map(([key,label]) => `<button type="button" class="tab${conditional.includes(key)||key==='developer'?' context':''}" role="tab" data-action="tab" data-arg="${key}" aria-selected="${key===state.tab}">${label}</button>`).join('');
  tabStrip.dataset.ribbonTabs = structure;
}

function updateTabSelection() {
  const next = Array.from(tabStrip.children).find(button=>button.dataset.arg===state.tab);
  const current = tabStrip.querySelector('[aria-selected="true"]');
  if (current !== next) {
    current?.setAttribute('aria-selected','false');
    next?.setAttribute('aria-selected','true');
  }
  return Boolean(next);
}

function renderRibbonContent(switching = false) {
  if (!switching || state.prefs.hiddenRibbonTabs?.includes(state.tab) || !updateTabSelection()) renderTabStrip();
  if (!switching) {
    if (ribbon.contains(document.activeElement) && document.activeElement.matches('select,input')) return;
    if (!popup.hidden && popupAnchor && ribbon.contains(popupAnchor)) return;
  }
  renderRibbon(ribbon,state.tab,context());
  keyTips.sync();
}

function syncRibbon() {
  syncSmartArtPane(app);
  if (!editor || !state.open) return;
  const history=editor.can();
  $('#quick-access [data-action="undo"]').disabled=!editor.isEditable||!history.undo();
  $('#quick-access [data-menu="undoHistory"]').disabled=!editor.isEditable||!history.undo();
  $('#quick-access [data-action="redo"]').disabled=!editor.isEditable||!history.redo();
  state.objectGroup=objectGroupAvailability(editor,state.selectedObjectIds);
  const object=editor.state.selection.node;
  state.objectWrapMode=objectTypes.has(object?.type.name)?wrappingMode(object.attrs):null;
  /// 已打开的 Word 文件首次选中三维对象时，也使用真实网格更新视图条。
  if (object?.type.name==='wordModel3D') editorActions.prepareModelViews();
  renderRibbonContent();
}

function setRibbonCollapsed(value) {
  if (state.collapsed===value) return;
  state.collapsed=value;
  document.body.classList.toggle('ribbon-collapsed',value);
  if (!state.backstage && ['web','draft'].includes(state.mode)) schedulePagination();
}

function selectRibbonTab(key) {
  if (key==='file') { goBackstage(); return; }
  const changed=state.tab!==key || state.collapsed;
  state.tab=key;
  if (!editor || !state.open || state.backstage) {
    state.collapsed=false;
    renderShell();
    return;
  }
  setRibbonCollapsed(false);
  if (changed) {
    const active = document.activeElement;
    if (ribbon.contains(active) && active.matches('select,input')) active.blur();
    renderRibbonContent(true);
  } else keyTips.sync();
}

function setNavigation(value, tab) {
  state.prefs.navigation = value;
  if (tab) state.navTab = tab;
  if (!value) highlightSearch(editor,[], -1);
  else if (state.find.query) refreshFind(false);
  renderNavigation();
  syncRibbon();
  persistPreferences();
}

function renderNavigation() {
  navigation.hidden = !state.prefs.navigation;
  if (navigation.hidden) return;
  if (!navigation.firstChild) {
    navigation.innerHTML = `<div class="pane-heading">导航<div class="pane-actions"><button class="close-button" data-menu="navigation" aria-label="导航窗格选项">${icon('ChevronDown')}</button>${close('closeNav')}</div></div>
      <label class="nav-search"><input type="search" id="navigation-search" placeholder="在文档中搜索" aria-label="在文档中搜索" autocomplete="off"><button type="button" data-action="nextMatch" title="查找下一个" aria-label="查找下一个">${icon('Search')}</button><button type="button" data-menu="search" title="搜索选项" aria-label="搜索选项">${icon('ChevronDown')}</button></label>
      <div class="nav-tabs" role="tablist">${[['headings','标题'],['pages','页面'],['results','结果']].map(([id,label])=>`<button type="button" role="tab" data-action="navTab" data-arg="${id}">${label}</button>`).join('')}</div>
      <div class="replace-box" hidden><input type="text" id="replace-text" placeholder="替换为" aria-label="替换为"><div>${button('替换','replaceCurrent')}${button('全部替换','replaceAll')}</div></div><div class="nav-content"></div>`;
    paintIcons(navigation);
  }
  const find = $('#navigation-search');
  if (find.value !== state.find.query) find.value = state.find.query;
  const replacement = $('#replace-text');
  if (replacement.value !== state.find.replacement) replacement.value = state.find.replacement;
  $('.replace-box',navigation).hidden = !state.find.replace;
  for (const tab of $$('.nav-tabs [role=tab]',navigation)) {
    const selected = tab.dataset.arg === state.navTab;
    tab.classList.toggle('active',selected);
    tab.setAttribute('aria-selected',String(selected));
  }
  const content = $('.nav-content',navigation);
  if (state.navTab === 'headings') {
    const headingItems = editor ? getHeadings(editor.state.doc,9) : [];
    const current=headingItems.findLast(entry=>entry.pos<editor.state.selection.from)?.pos;
    const savedScroll = content.scrollTop;
    let hiddenLevel = 0;
    content.innerHTML = headingItems.map((entry,index) => {
      if (hiddenLevel && entry.level>hiddenLevel) return '';
      hiddenLevel=0;
      const children = headingItems[index+1]?.level>entry.level;
      const collapsed = children && outlineCollapsed.has(entry.pos);
      if (collapsed) hiddenLevel=entry.level;
      const arrow = children ? `<button type="button" class="outline-toggle" data-action="collapseHeading" data-arg="${entry.pos}" aria-expanded="${!collapsed}" aria-label="${collapsed?'展开':'折叠'} ${h(entry.text)}">${icon(collapsed?'ChevronRight':'ChevronDown')}</button>` : '<i class="outline-toggle-placeholder"></i>';
      return `<div class="outline-row${entry.pos===current?' current':''}" style="--outline-depth:${entry.level-1}">${arrow}<button type="button" class="nav-item" data-action="navigateTo" data-arg="${entry.pos+1}" ${entry.pos===current?'aria-current="location"':''}>${h(entry.text)}</button></div>`;
    }).join('') ||
      `<div class="outline-empty"><p>创建文档的交互式大纲。</p><p>它是跟踪具体位置或快速移动内容的好方式。</p><p>若要开始，请转到“开始”选项卡，并向文档中的标题应用标题样式。</p></div>`;
    content.scrollTop=savedScroll;
    paintIcons(content);
  } else if (state.navTab === 'pages') {
    const existing=$('.nav-thumbnails',content);
    if (existing?.dataset.revision===String(state.revision)) return;
    content.innerHTML=`<div class="nav-thumbnails" data-revision="${state.revision}" aria-busy="true"><p>正在生成页面缩略图…</p></div>`;
    clearTimeout(navigationTimer);
    navigationTimer=setTimeout(()=>showPageThumbnails($('.nav-thumbnails',content)).catch(report),280);
  } else {
    const { matches,index,query } = state.find;
    const counter = query ? matches.length ? `第 ${index+1} 个结果，共 ${matches.length} 个` : '找不到匹配项。' : '在搜索框中输入要查找的文本。';
    content.innerHTML = `<div class="nav-count">${counter}${matches.length>1 ? `<span>${button('‹','prevMatch')}${button('›','nextMatch')}</span>` : ''}</div>${matches.slice(0,400).map((match,i) => `<button type="button" class="nav-item${i===index?' active':''}" data-action="pickMatch" data-arg="${i}">${h(match.context.length > 150 ? `${match.context.slice(0,149)}…` : match.context)}</button>`).join('')}`;
  }
}

async function showPageThumbnails(container) {
  if (!container?.isConnected||!editor||navigation.hidden) return;
  try {
    const bytes=await previewBytes();
    if (!container.isConnected||navigation.hidden) return;
    await renderPdf(container,bytes,{pageWidth:84,attachPage:(thumbnail,pageNumber)=>{
      const target=document.createElement('button');
      target.className='nav-page-card';
      target.type='button';
      target.dataset.action='scrollPage';
      target.dataset.arg=String(pageNumber);
      target.setAttribute('aria-label',`第 ${pageNumber} 页`);
      thumbnail.setAttribute('aria-hidden','true');
      target.append(thumbnail,String(pageNumber));
      container.append(target);
    }});
  } catch {
    if (container.isConnected) container.innerHTML='<p>无法生成缩略图。</p>';
  } finally { container.setAttribute('aria-busy','false'); }
}

function refreshFind(reset = true) {
  const find = state.find;
  find.matches = findOptions.findDocumentText(editor.state.doc,find.query,find);
  find.index = find.matches.length ? reset ? 0 : clamp(find.index,0,find.matches.length-1) : -1;
  highlightSearch(editor,find.matches,find.index);
  renderNavigation();
}

function jumpMatch(index, focus = true) {
  const find = state.find;
  if (!find.matches.length) return;
  if (state.mode==='native') setMode('print');
  find.index = (index+find.matches.length)%find.matches.length;
  highlightSearch(editor,find.matches,find.index);
  const { from,to } = find.matches[find.index];
  const selected = editor.chain().setTextSelection({from,to}).scrollIntoView();
  if (focus) selected.focus();
  selected.run();
  renderNavigation();
}

function findPane(replace = false) {
  if (!state.open) return;
  state.find.replace = replace;
  setNavigation(true,'results');
  $('#navigation-search').focus();
  $('#navigation-search').select();
}

function replaceFound(all) {
  if (!isEditable()) return;
  const { matches,index,replacement } = state.find;
  if (index < 0 || !matches.length) return;
  const targets = all ? matches : [matches[index]];
  replaceMatches(editor,targets,replacement);
  notify(all ? `已完成 ${targets.length} 处替换。` : '已替换。');
}

function findDialog(mode = 'find') {
  if (!state.open) return;
  if (state.backstage) returnEditor(false);
  const bookmarks=collectLocations(editor,state.document.notes,'bookmark').map(item=>item.name);
  const commentAuthors=[...new Set(state.document.notes.filter(note=>note.kind==='comment').map(note=>note.author).filter(Boolean))];
  return wordDialogs.showFindDialog(mode,{...state.find,bookmarks,commentAuthors},async command => {
    if (command.action==='goto') {
      return findLocation(command);
    }
    const { query,replacement,matchCase,wholeWord,direction,matchWidth,wildcards,soundsLike,allWordForms,ignorePunctuation,ignoreSpace,prefix,suffix,findFormat,replaceFormat } = command;
    const options={query,replacement,matchCase,wholeWord,direction,matchWidth,wildcards,soundsLike,allWordForms,ignorePunctuation,ignoreSpace,prefix,suffix,findFormat,replaceFormat};
    if (!query && !Object.keys(findFormat||{}).length) return '请输入查找内容或选择格式。';
    const active=editor;
    try {
      await findOptions.prepareEnglishFind(options);
      if (active!==editor || active.isDestroyed) return '';
      findOptions.findDocumentText(editor.state.doc,query,{...options,strict:true});
    }
    catch(error) { return error.message; }
    Object.assign(state.find,options);
    refreshFind(false);
    const { matches } = state.find;
    if (!matches.length) return '找不到匹配项。';
    const expand=match=>findOptions.englishReplacement(match,findOptions.expandWordReplacement(replacement,match,{wildcards}));
    if (command.action==='replaceAll') {
      if (!isEditable()) return '当前文档处于查看模式。';
      replaceFormattedMatches(editor,matches,expand,replaceFormat);
      refreshFind(false);
      return `完成了 ${matches.length} 处替换。`;
    }
    let selection = editor.state.selection;
    const selected = matches.find(item=>item.from===selection.from&&item.to===selection.to);
    if (command.action==='replace' && selected) {
      if (!isEditable()) return '当前文档处于查看模式。';
      replaceFormattedMatches(editor,[selected],expand,replaceFormat);
      selection = editor.state.selection;
      refreshFind(false);
    }
    const next = findOptions.nextSearchIndex(state.find.matches,selection,direction);
    if (next < 0) return selected&&command.action==='replace' ? '已替换。' : '已完成文档中的查找。';
    jumpMatch(next,false);
    return selected&&command.action==='replace' ? '已替换。' : '';
  });
}

function findLocation(command) {
  const kind=command.target||'page';
  const value=String(command.targetValue??command.page??'').trim();
  const movement=command.movement;
  if (kind==='page') {
    const current=state.mode==='native' ? nativeLayoutView?.currentPage() || 1 : Math.floor(activeCanvas.scrollTop/getPageHeight())+1;
    const previous=movement==='previous'||movement==='prev';
    if (value && !/^[+-]?\d+$/.test(value)) return '请输入有效的页码。';
    const target=previous?current-1:movement==='next'?current+1:/^[+-]/.test(value)?current+Number(value):Number(value);
    if (target<1 || target>state.pages) return `请输入 1 到 ${state.pages} 之间的页码。`;
    commands.scrollPage(target);
    return `已定位到第 ${target} 页。`;
  }
  const locations=collectLocations(editor,state.document.notes,kind,kind==='comment'?value:'');
  const position=editor.state.selection.from;
  const selected=kind==='bookmark' ? locations.find(item=>item.name===value) : chooseLocation(locations,position,kind==='comment'?'':value,movement);
  if (!selected) return '找不到指定的定位目标。';
  if (selected.id) {
    state.comment=selected.id;
    openPane(kind==='comment'?'comments':'notes');
  }
  goToLocation(editor,selected);
  return '已定位。';
}

function syncPage() {
  /// 同一份文档在主编辑区和拆分编辑区共用设计方案。
  const scope='#workspace .document';
  const {layout:designLayout,nativeStyles}=state.document;
  const design=wordDesignRules(designLayout,scope)+quickCustomStyleRules(nativeStyles,scope)+wordManagedStyleRules(scope,designLayout.styleManagement);
  /// 网格基准采用实际的正文样式，文档默认字体提供缺省值。
  const gridFont=designLayout.styleManagement?.entries?.Normal?.font||designLayout.defaultTextFormat;
  if (designStyles.textContent!==design) designStyles.textContent=design;
  const active = activeSection();
  visibleSection=active.index;
  const layout=reviewSectionLayout(active);
  const margins=effectiveMargins(layout);
  const [width,height] = dimensions(layout);
  /// 绘图网格和文本行网格共用纸张尺寸，各自保留间距和显示选项。
  const drawing=drawingGridSettings(layout.drawingGrid||state.prefs.drawingGrid);
  const gridWidth=drawing.horizontal*11*96/72;
  const gridHeight=drawing.vertical*(layout.gridLinePitch||5.5)*96/25.4;
  /// 隐藏页面间空白时压缩页边距所占的显示空间，保留真实打印尺寸。
  const compactPages=state.mode==='print'&&state.prefs.pageWhiteSpace===false;
  const displayHeight=compactPages?height-margins.top-margins.bottom+3:height;
  for (const sheet of [$('#sheet-wrap'),$('#lower-sheet-wrap')]) {
    sheet.style.setProperty('--paper-width',`${width}mm`);
    sheet.style.setProperty('--paper-height',`${height}mm`);
    sheet.style.setProperty('--visual-page-height',`${displayHeight}mm`);
    /// 竖排文档的文字栏高度取真实正文范围，独立于页面空白的显示方式。
    sheet.style.setProperty('--word-text-body-height',`${Math.max(10,height-margins.top-margins.bottom)}mm`);
    sheet.style.setProperty('--zoom',state.prefs.zoom/100);
    sheet.style.setProperty('--columns',sections().length>1 && state.mode!=='web' ? 1 : layout.columns);
    sheet.style.setProperty('--word-line-unit',lineGrid(layout)?'1.25':'1.16');
    sheet.style.setProperty('--page-color',layout.color);
    sheet.style.setProperty('--heading-color',layout.theme==='elegant'?'#365f44':layout.theme==='simple'?'#333333':'#000000');
    for (const [name,value] of Object.entries(margins)) sheet.style.setProperty(`--margin-${name}`,`${value}mm`);
    sheet.style.setProperty('--header-distance',`${layout.headerDistance??15}mm`);
    sheet.style.setProperty('--footer-distance',`${layout.footerDistance??17.5}mm`);
    sheet.style.setProperty('--page-vertical-align',({center:'center',bottom:'flex-end',justify:'space-between'})[layout.verticalAlign]||'flex-start');
    sheet.style.setProperty('--grid-pitch',`${layout.gridLinePitch||5}mm`);
    sheet.style.setProperty('--grid-character-space',`${layout.gridCharacterSpace||0}pt`);
    /// 网格基准字号随正文默认字体更新。
    sheet.style.setProperty('--grid-character-pitch',`${characterGrid(layout)?Math.max(.5,(gridFont?.size||11)+(layout.gridCharacterSpace||0)):15.6}pt`);
    /// 参考线拖动与页面背景按相同网格单位计算坐标。
    sheet.style.setProperty('--drawing-grid-width',`${gridWidth*drawing.verticalEvery}px`);
    sheet.style.setProperty('--drawing-grid-height',`${gridHeight*drawing.horizontalEvery}px`);
    sheet.style.setProperty('--drawing-grid-x',`${drawing.marginOrigin?margins.left:drawing.originX*10}mm`);
    sheet.style.setProperty('--drawing-grid-y',`${drawing.marginOrigin?margins.top:drawing.originY*10}mm`);
    sheet.classList.toggle('show-grid-vertical',drawing.displayVertical);
    sheet.dataset.wordDrawingGrid=JSON.stringify({...drawing,gridWidth,gridHeight,visible:Boolean(state.prefs.grid)});
    sheet.style.setProperty('--even-margin-offset',`${effectiveMargins(layout,2).left-margins.left}mm`);
  }
  for (const pane of [canvas,lowerCanvas]) {
    pane.className = `canvas ${state.mode}-mode${state.prefs.grid?' grid':''}${layout.hyphens?' hyphens':''}`;
    pane.classList.toggle('layout-grid-lines',lineGrid(layout));
    pane.classList.toggle('layout-grid-chars',layout.documentGrid==='linesAndChars'&&gridFont?.snapToGrid!==false);
    pane.classList.toggle('hide-page-space',compactPages);
  }
  $('#ruler').hidden = !state.prefs.ruler || state.mode === 'web';
  if (nativeLayoutView) nativeLayoutView.setZoom(state.prefs.zoom);
  if (state.prefs.ruler) $('#ruler').innerHTML = Array.from({ length: Math.max(1, Math.floor((width-layout.margins.left-layout.margins.right)/10)) }, (_,index)=>`<span>${index+1}</span>`).join('');
  $('#watermark').textContent = layout.watermark;
  for (const [key,id] of [['header','page-header'],['footer','page-footer']]) {
    const story = $(`#${id}`);
    const targetVariant = layout.differentFirstPage ? 'first' : 'default';
    const rich = extractStoryRichConfig(layout, key, targetVariant);
    const firstVariant = layout.differentFirstPage ? (layout[`${key}Variants`]?.first || { text: '', pageNumber: false }) : null;
    const textVal = firstVariant ? (firstVariant.text || '') : (layout[key] || '');
    const showNum = firstVariant ? Boolean(firstVariant.pageNumber) : (layout.pageNumber===key);
    const startOrd = formatWordOrdinal(layout.pageNumberStart != null ? Math.max(1, Number(layout.pageNumberStart) || 1) : 1, layout.pageNumberFormat || 'decimal');
    const content = textVal + (showNum ? `${textVal?'\n':''}${startOrd}` : '');
    story.hidden = !content && !rich.hasRichStory;
    story.textContent = content;
  }
  renderStory();
  const wordCompatibility=state.document.layout.nativeCompatibility?.children?.find(entry=>entry.name==='compatSetting'&&entry.attributes?.name==='compatibilityMode')?.attributes.val;
  for (const view of [primaryEditor,lowerEditor]) {
    if (!view) continue;
    view.view.dom.setAttribute('lang',state.prefs.language);
    view.view.dom.setAttribute('spellcheck',String(state.prefs.spellcheck !== false));
    view.view.dom.dataset.wordCompatibility=wordCompatibility||'15';
  }
  $('#zoom').value = state.prefs.zoom;
  $('#zoom-percent').textContent = `${state.prefs.zoom}%`;
  $('.status-language').textContent = languageLabels[state.prefs.language] || languageLabels['zh-CN'];
  for (const [mode,action] of [['read','readMode'],['print','printMode'],['web','webMode']]) $(`.status-bar [data-action="${action}"]`).classList.toggle('selected',state.mode===mode);
  schedulePagination();
}

function getPageHeight() {
  /// 根据页面的显示高度和当前缩放计算垂直翻页步长。
  const layout=activeSection().layout;
  const margins=effectiveMargins(layout);
  const compact=state.mode==='print'&&state.prefs.pageWhiteSpace===false;
  const height=dimensions(layout)[1]-(compact?margins.top+margins.bottom-3:0);
  const gap=compact?2:canvasPageGap;
  return (height*96/25.4+(canvasPageCounts.get(activeCanvas)>1?gap:0))*(state.prefs.zoom/100);
}

/**
 * @brief 返回横页模式在当前缩放下每页的横向跨度。
 * @returns {number} 纸宽及页面间距的屏幕像素数。
 */
function sidePageWidth() {
  /// 页宽来自当前纸张设置，间隔与文档页面分隔线一致。
  return (dimensions(activeSection().layout)[0]*96/25.4+canvasPageGap)*state.prefs.zoom/100;
}

function schedulePagination() {
  if (pageFrame) return;
  pageFrame = requestAnimationFrame(() => {
    pageFrame = null;
    if (!primaryEditor || workspace.hidden || editor.view.composing || state.mode==='native') return;
    const layout=reviewSectionLayout(activeSection());
    const layouts=sections().map(section=>({...section,layout:reviewSectionLayout(section)}));
    const margins=effectiveMargins(layout);
    const sheetMode=['print','read'].includes(state.mode);
    /// 统一方向的竖排节使用整张页面的文字流，混合节在各自正文块上设置方向。
    const vertical=layouts.some(item=>wordSectionFlow(item.layout));
    const flow=layouts.every(item=>item.layout.textDirection===layout.textDirection)?wordSectionFlow(layout):null;
    const multi=sheetMode&&!vertical&&layouts.some(item=>item.layout.columns>1);
    const paged=sheetMode&&!multi&&!flow;
    const mmToPixels = value => value*96/25.4;
    /// 分页测量使用当前页面显示状态，打印依然使用原生边距。
    const compact=state.mode==='print'&&state.prefs.pageWhiteSpace===false;
    const height=mmToPixels(dimensions(layout)[1]-(compact?margins.top+margins.bottom-3:0));
    const metrics = { pageHeight:height,top:mmToPixels(compact?1.5:margins.top),bottom:mmToPixels(compact?1.5:margins.bottom),
      zoom:state.prefs.zoom/100,gap:compact?2:canvasPageGap,flipMargins:facingPages(layout),
      evenOffset:mmToPixels(effectiveMargins(layout,2).left-margins.left),notes:state.document.notes };
    for (const [view,region,sheet] of [[primaryEditor,canvas,page],[lowerEditor,lowerCanvas,lowerPage]]) {
      if (!view) continue;
      /// 设置阅读语言以便 Chromium 离线文字排版选择对应的断字规则。
      const prose=view.view.dom;
      prose.lang=state.prefs.language||'zh-CN';
      prose.style.writingMode=flow?.writingMode||'';
      prose.style.textOrientation=flow?.textOrientation||'';
      if (flow) prose.dataset.wordFlow='vertical';
      else delete prose.dataset.wordFlow;
      /// 文档的正文样式与分页使用同一项字符网格开关。
      const gridFont=state.document.layout.styleManagement?.entries?.Normal?.font||state.document.layout.defaultTextFormat;
      const snapGrid=layout.documentGrid==='snapToChars'&&gridFont?.snapToGrid!==false;
      const sectionDisp={sections:layouts,mixed:vertical&&!flow};
      let activeMetrics = metrics;
      let count = multi ? paginateColumns(view,layouts,activeMetrics) : null;
      const useSingleFlow = paged || (sheetMode && !flow && count == null);
      region.classList.toggle('page-flow', useSingleFlow);
      let singleCount = paginateEditor(view,useSingleFlow?activeMetrics:null,snapGrid,sectionDisp);
      count ??= singleCount;
      region.classList.toggle('page-segmented',count>1);
      sheet.style.minHeight = count>1 ? `${height*count+activeMetrics.gap*(count-1)}px` : '';
      let estimate=Math.max(1,Math.ceil((sheet.getBoundingClientRect().height/activeMetrics.zoom-1)/height));
      renderPageAppearance(view,sheet,layouts,layout,sheetMode?{...activeMetrics,gap:count>1?activeMetrics.gap:0}:null,count||estimate);
      /// 遵循 Word 正页边距规则：当原生页眉或页脚实际高度超出设定页边距时自动下推正文，杜绝页眉与正文或续表重叠。
      if (paged && !compact) {
        const stepPx = height + (count > 1 ? activeMetrics.gap : 0);
        let neededTop = activeMetrics.top;
        let neededBottom = activeMetrics.bottom;
        for (const hdr of sheet.querySelectorAll(':scope > .word-page-appearance > .word-native-header')) {
          const localTop = ((parseFloat(hdr.style.top) || 0) % stepPx + stepPx) % stepPx;
          const h = hdr.getBoundingClientRect().height / activeMetrics.zoom;
          if (h > 0) neededTop = Math.max(neededTop, localTop + h + 18);
        }
        for (const ftr of sheet.querySelectorAll(':scope > .word-page-appearance > .word-native-footer')) {
          const anchorTop = ((parseFloat(ftr.style.top) || 0) % stepPx + stepPx) % stepPx;
          const localBottom = Math.max(0, height - anchorTop);
          const h = ftr.getBoundingClientRect().height / activeMetrics.zoom;
          if (h > 0) neededBottom = Math.max(neededBottom, localBottom + h + 18);
        }
        const wrap = sheet.parentElement;
        if (wrap) {
          wrap.style.setProperty('--margin-top', `${neededTop > activeMetrics.top + 1 ? (neededTop * 25.4 / 96).toFixed(2) : margins.top}mm`);
          wrap.style.setProperty('--margin-bottom', `${neededBottom > activeMetrics.bottom + 1 ? (neededBottom * 25.4 / 96).toFixed(2) : margins.bottom}mm`);
        }
        if (neededTop > activeMetrics.top + 1 || neededBottom > activeMetrics.bottom + 1) {
          activeMetrics = { ...activeMetrics, top: neededTop, bottom: neededBottom };
          singleCount = paginateEditor(view, activeMetrics, snapGrid, sectionDisp);
          count = paginateColumns(view, layouts, multi ? activeMetrics : null) ?? singleCount;
          region.classList.toggle('page-segmented', count > 1);
          sheet.style.minHeight = count > 1 ? `${height * count + activeMetrics.gap * (count - 1)}px` : '';
          estimate = Math.max(1, Math.ceil((sheet.getBoundingClientRect().height / activeMetrics.zoom - 1) / height));
          renderPageAppearance(view, sheet, layouts, layout, { ...activeMetrics, gap: count > 1 ? activeMetrics.gap : 0 }, count || estimate);
        }
      }
      /// 横页用可编辑的横向分栏布局，依据内容溢出计算页数和画布宽度。
      if (state.mode==='side') {
        const step=sidePageWidth()/metrics.zoom;
        const horizontalCount=Math.max(1,Math.floor((prose.scrollWidth-prose.clientWidth+step*.55)/step)+1);
        sheet.style.setProperty('--side-page-count',horizontalCount);
        canvasPageCounts.set(region,horizontalCount);
      } else canvasPageCounts.set(region,count);
      if (region === canvas) {
        const sheetRect = sheet.getBoundingClientRect();
        const stepPx = (height + ((count || 1) > 1 ? activeMetrics.gap : 0)) * activeMetrics.zoom;
        if (sheetRect.height > 10 && stepPx > 20) {
          const hp = {};
          let cIdx = 0;
          view.state.doc.forEach((node, pos) => {
            const idx = cIdx++;
            const lvl = node.attrs?.wordOutlineLevel || (node.type.name === 'heading' ? node.attrs?.level : null);
            if (!lvl) return;
            const dom = view.view.nodeDOM(pos);
            if (dom?.getBoundingClientRect) {
              const relY = Math.max(0, dom.getBoundingClientRect().top - sheetRect.top);
              hp[idx] = Math.max(1, Math.floor(relY / stepPx) + 1);
            }
          });
          state.headingPages = hp;
        }
      }
    }
    syncStoryOverlayVisibility();
    syncStatus();
    window.dispatchEvent(new CustomEvent('word-pagination-updated'));
  });
}

function setStatusText(element,text) {
  if (element.textContent!==text) element.textContent=text;
}

function syncCurrentPage() {
  if (!pageStatus || pageStatus.region!==activeCanvas || workspace.hidden) return;
  const { region, count, height, native } = pageStatus;
  const current = native?.currentPage() || Math.min(count,Math.floor(state.mode==='side'?region.scrollLeft/sidePageWidth():region.scrollTop/height)+1);
  setStatusText(pageStat,`第 ${current} 页，共 ${count} 页`);
}

function scheduleScrollStatus() {
  if (scrollStatusFrame) return;
  scrollStatusFrame = requestAnimationFrame(() => {
    scrollStatusFrame = 0;
    syncCurrentPage();
  });
}

function syncStatus() {
  if (!editor || workspace.hidden) return;
  const { doc, selection } = editor.state;
  let words = documentWordCounts.get(doc);
  if (words===undefined) {
    words = getStats(editor.getText()).words;
    documentWordCounts.set(doc,words);
  }
  const selected = selection.empty ? 0 : getStats(doc.textBetween(selection.from,selection.to,' ')).words;
  setStatusText(wordStat,`${selected ? `${selected}/` : ''}${words} 个字`);
  const native = state.mode==='native' ? nativeLayoutView : null;
  const height = native ? 1 : getPageHeight();
  let count = native?.count || canvasPageCounts.get(activeCanvas) || state.printPages;
  if (!count) {
    const sheet = activeCanvas===lowerCanvas ? lowerPage : page;
    const explicit = $$('.document [data-page-break="page"], .document [data-page-break="section"]',activeCanvas).length;
    count = Math.max(1,Math.ceil((sheet.getBoundingClientRect().height-1)/height),explicit+1);
  }
  pageStatus = { region:activeCanvas,count,height,native };
  syncCurrentPage();
  if (count !== state.pages) {
    state.pages = count;
    if (state.navTab === 'pages') renderNavigation();
  }
  setStatusText(statusNote,state.document.dirty ? '未保存的更改' : state.document.path ? '已保存' : state.document.source ? '已打开副本' : '文本预测: 关闭');
}

/** @brief 更新窗口标题及保存状态，保持系统任务栏名称与正文一致。 */
function syncWindowTitle() {
  /// 用产品名标记启动页和任务栏标题，已保存文档在标题栏显示真实文件名。
  const rawDocTitle = state.windows.find(item=>item.id===state.windowId)?.title || state.document.title;
  const localizedDocTitle = /^文档\d+$/.test(String(rawDocTitle || '').trim()) ? translateUiText(rawDocTitle) : rawDocTitle;
  const title = state.open ? `${localizedDocTitle} - ${productName}` : productName;
  const filename=state.document.path?.split(/[\\/]/).at(-1);
  const visible=state.open&&filename&&!state.backstage;
  const control=$('#doc-title'),status=$('#doc-title-state');
  $('#doc-title-text').textContent=visible?filename:title;
  status.textContent=state.document.dirty?'未保存':'已保存';
  status.hidden=!visible;
  $('#doc-title-arrow').hidden=!visible;
  control.classList.toggle('saved-title',Boolean(visible));
  control.disabled=!visible||state.protectedView;
  control.title=visible?translateUiText('重命名文档或查看保存位置'):title;
  document.title = title;
  const langChip = $('#title-ui-language-label');
  if (langChip) langChip.textContent = getUiLanguageMeta().short;
}

/** @brief 应用快速访问工具栏的位置、按钮显示及顺序。 */
function syncQuickAccess() {
  /// 工具栏沿用相同 DOM 元素，迁移位置时保留所有命令和图标。
  const bar=$('#quick-access'),below=$('#quick-access-below');
  const placement=state.prefs.quickBelowRibbon?below:$('#titlebar');
  if (bar.parentElement!==placement) {
    if (placement===below) below.append(bar);
    else placement.insertBefore(bar,$('#doc-title'));
  }
  below.hidden=placement!==below||bar.hidden;
  for (const key of wordQuickAccessOrder(state.prefs.quickOrder)) {
    /// 撤消主按钮和列表共用一个位置，其余命令单独排序。
    const command=wordQuickAccessCommands.find(item=>item[0]===key);
    const control=$('#'+command[3],bar);
    control.hidden=!wordQuickAccessVisible(state.prefs,command);
    bar.insertBefore(control,$('#quick-macros'));
  }
}

function renderShell() {
  const showingFile = Boolean(state.backstage);
  document.body.classList.toggle('startup',!state.open);
  document.body.classList.toggle('focus-mode',state.focus && !showingFile);
  /// 平移光标只在拥有当前摄影机手势的窗口内显示。
  document.body.classList.toggle('model-pan-zoom',Boolean(state.modelPan));
  document.body.classList.toggle('ribbon-collapsed',state.collapsed);
  document.body.classList.toggle('show-marks',state.prefs.marks);
  /// 分别应用段落标记、空白字符标记和突出显示的可见性设置。
  document.body.classList.toggle('show-paragraph-marks',Boolean(state.prefs.paragraphMarks));
  document.body.classList.toggle('hide-highlights',state.prefs.showHighlights===false);
  /// 显示设置只影响编辑视图，保留文档中的绘图和锚点。
  document.body.classList.toggle('hide-drawing-objects',state.prefs.showDrawingObjects===false);
  document.body.classList.toggle('hide-crop-marks',state.prefs.showCropMarks===false);
  for (const view of [primaryEditor,lowerEditor]) syncFormattingMarks(view,state.prefs);
  const dark = state.prefs.theme==='dark' || (state.prefs.theme==='system' && matchMedia('(prefers-color-scheme: dark)').matches);
  document.body.classList.toggle('dark',dark);
  if (lastTitleTheme!==dark) { lastTitleTheme=dark; desktop.titleTheme(dark).catch(report); }
  const simpleReview=state.review==='simple';
  document.body.classList.toggle('review-final',state.review==='final'||simpleReview);
  document.body.classList.toggle('review-simple',simpleReview&&state.reviewFlags.content);
  document.body.classList.toggle('review-original',state.review==='original');
  /// 插入删除与设置格式独立筛选，气球视图使用当前作者和标记范围。
  document.body.classList.toggle('review-hide-content',!state.reviewFlags.content);
  document.body.classList.toggle('review-hide-format',!state.reviewFlags.format);
  document.body.classList.toggle('review-balloons-all',state.review==='all'&&state.reviewBalloons==='all');
  document.body.classList.toggle('word-ink-hidden',Boolean(state.inkHidden));
  document.body.classList.toggle('highlight-merge',state.merge.highlighted);
  document.body.classList.toggle('reduce-motion',Boolean(state.prefs.reduceMotion));
  document.body.classList.toggle('hide-comments',state.review==='final'||!state.reviewFlags.comments);
  $('.work-area').classList.toggle('horizontal-review-pane',state.side==='revisions'&&state.reviewPane==='horizontal');
  /// 其他审阅者的修订按当前正文显示，筛选范围只影响标记。
  const author=state.reviewAuthor;
  const excluded=author?state.document.notes.filter(note=>note.kind==='comment'&&note.author!==author).map(note=>`.document [data-comment-id="${CSS.escape(note.id)}"]`):[];
  const other=author?`:not([data-revision-author="${CSS.escape(author)}"])`:'';
  const visibleAuthor=author?`body:not(.review-original) .document [data-kind="delete"]${other}{display:none} .document [data-kind="insert"]${other}{color:inherit;text-decoration:none}`:'';
  const hiddenComments=excluded.length?`${excluded.join(',')}{background:transparent;border:0}`:'';
  /// 修订外观只作用于审阅显示，不改动正文的字符格式。
  const appearance=wordReviewAppearance(state.prefs.reviewAppearance);
  const rules=wordReviewRules(appearance,'body:not(.review-original,.review-final,.review-balloons-all) .document');
  const lineSide=appearance.changeLine==='right'?'inset -3px 0':'inset 3px 0';
  const lineColor=appearance.lineColor==='author'?'#af262b':appearance.lineColor;
  const line=`.review-simple .document :is(p,li,td,h1,h2,h3,h4,h5,h6):has([data-revision]){box-shadow:${appearance.changeLine==='none'?'none':lineSide+' '+lineColor}}`;
  const nextReviewStyles=rules+line+visibleAuthor+hiddenComments;
  if (reviewStyles.textContent!==nextReviewStyles) reviewStyles.textContent=nextReviewStyles;
  const pane=$('#side-pane');
  if (pane) {
    pane.classList.toggle('word-review-balloon-pane',state.side==='reviewBalloons');
    pane.classList.toggle('word-review-connectors',appearance.balloonConnector);
    pane.style.setProperty('--word-balloon-width',`${appearance.balloonWidth}${appearance.balloonUnit==='percent'?'%':'cm'}`);
  }
  $('#quick-access').hidden = showingFile||Boolean(state.prefs.quickHidden);
  $('#title-help').hidden = !showingFile;
  document.body.classList.toggle('word-touch-mode',Boolean(state.prefs.touchMode));
  renderTrustBanners();
  $('#title-search').hidden = showingFile;
  /// 应用常规选项的搜索框状态，并在关闭浮动工具栏选项后收起控件。
  $('#title-search').classList.toggle('collapsed-search',Boolean(state.prefs.collapseSearch));
  if (showingFile || state.prefs.showMiniToolbar===false) hideMiniToolbar();
  syncWindowTitle();
  const autosave = $('.autosave');
  autosave.setAttribute('aria-pressed',String(state.prefs.autosave));
  $('.switch',autosave).textContent = state.prefs.autosave ? '开' : '关';
  syncQuickAccess();
  $('#split-bar').hidden = !state.split;
  lowerCanvas.hidden = !state.split;
  $('#document-panes').classList.toggle('is-split',state.split);
  workspace.hidden = showingFile;
  backstage.hidden = !showingFile;
  if (showingFile) {
    aiWorkspace.closeInlineBar();
    renderBackstage(state,backstage);
    if (state.open && state.backstage === 'print') {
      void renderPrintPreview($('#backstage-preview'));
    }
  } else {
    syncPage();
    syncRibbon();
    renderNavigation();
    updatePane();
    syncStatus();
  }
  aiWorkspace.syncDocument();
  $('#edit-mode-label').textContent = ['read','native'].includes(state.mode) || state.restricted ? '查看' : state.tracking ? '审阅' : '编辑';
  updateMacroIndicators();
  keyTips.sync();
}

/** @brief 记录已绘制的源文档和选项，正文修改无需反复序列化源内容。 */
let comparisonPaneSources,comparisonPaneView;

function updatePane() {
  /// 审阅窗格关闭时恢复画布原有分区。
  $('.work-area').classList.toggle('horizontal-review-pane',state.side==='revisions'&&state.reviewPane==='horizontal');
  pane.hidden = !state.side;
  if (state.side) renderSidePane(app,pane);
  /// 合并结果同时显示左侧审阅、正文和右侧源文档。
  const sources=$('#comparison-sources');
  const showSources=Boolean(state.document.showComparisonSources&&state.document.comparisonSources&&state.comparisonSourceView!=='hide');
  sources.hidden=!showSources;
  $('.work-area').classList.toggle('word-combine-sources-visible',showSources);
  if (showSources) {
    if (comparisonPaneSources!==state.document.comparisonSources||comparisonPaneView!==state.comparisonSourceView) {
      sources.innerHTML=`<div class="pane-heading">源文档${close('hideComparisonSources')}</div>${wordComparisonSources(app)}`;
      paintIcons(sources);
      comparisonPaneSources=state.document.comparisonSources;
      comparisonPaneView=state.comparisonSourceView;
    }
  } else if (sources.firstChild) {
    sources.replaceChildren();
    comparisonPaneSources=null;
    comparisonPaneView=null;
  }
}

function openPane(key) {
  if (state.backstage && state.open) returnEditor(false);
  state.side = key;
  updatePane();
}

function persistPreferences() {
  clearTimeout(preferencesTimer);
  preferencesTimer = setTimeout(() => desktop.preferences({ ...state.prefs, defaultLayout: state.defaultLayout, sources: state.sources }).catch(report),120);
}

/** @brief 按自动恢复设置保存或清理当前文档副本。 */
function persistRecovery() {
  /// 对正在编辑的文档建立快照，清理时同步移除内存中的上次恢复版本。
  const current = state.document;
  const draft = current.dirty&&state.prefs.autoRecover!==false ? { ...current, path:null, source:current.path || current.source } : null;
  return Promise.resolve(documentSync.ready()).then(() => desktop.recover(draft)).then(()=>{
    if (current===state.document) lastRecoveryDraft=draft;
  }).catch(report);
}

/** @brief 为未保存更改安排下一次自动恢复。 */
function scheduleRecovery() {
  /// 持续输入时沿用已安排的时间点，避免恢复快照不断推迟。
  if (recoveryTimer||state.prefs.autoRecover===false||!state.document.dirty) return;
  const delay=clamp(Number(state.prefs.autoRecoverMinutes)||10,1,120)*60_000;
  recoveryTimer=setTimeout(()=>{
    recoveryTimer=null;
    void persistRecovery();
  },delay);
}

async function loadRecovery() {
  const recovery = await desktop.latestDraft();
  state.recovery = recovery?.document || null;
  state.recoveryId = recovery?.id || null;
  if (state.backstage === 'open') renderBackstage(state,backstage);
}

function markDirty() {
  state.revision++;
  state.printPages = null;
  if (!state.document.dirty) {
    state.document.dirty = true;
    /// 保存标记随文档事务更新，避免标题仍显示上次保存状态。
    syncWindowTitle();
    desktop.dirty(true).catch(report);
  }
  documentSync.changed();
  scheduleRecovery();
  clearTimeout(autosaveTimer);
  if (state.prefs.autosave && state.document.path) autosaveTimer = setTimeout(() => void fileTask(() => saveDocument({ quiet: true })),850);
  if (state.navTab==='pages' && !workspace.hidden) renderNavigation();
  syncStatus();
}

/**
 * @brief 读取供保存与窗口同步使用的文档正文。
 * @param {object} instance 编辑器实例。
 * @returns {object} 由正文节点和持久化根属性组成的文档。
 */
function documentContent(instance) {
  /// 页面设置由文档模型单独保存，复制根属性以保留历史事务中的布局对象。
  const content=instance.getJSON();
  const attrs={...content.attrs};
  delete attrs.wordSectionLayout;
  return {...content,attrs};
}

/**
 * @brief 为编辑器正文附加文末节布局。
 * @param {object} content 文档的正文数据。
 * @param {object} layout 当前文档的文末节布局。
 * @returns {object} 包含事务布局属性的根节点。
 */
function contentWithLayout(content,layout) {
  /// 保留正文已有的根属性，包括引用修订。
  return {...content,attrs:{...content.attrs,wordSectionLayout:layout}};
}

function onEditorUpdate({ editor: instance, transaction, appendedTransactions=[] }) {
  if (!transaction.docChanged || (instance !== primaryEditor && instance !== lowerEditor)) return;
  if (!transaction.getMeta('history$') && !transaction.getMeta('skipRevision') && !transaction.getMeta('preventUpdate')) {
    pendingSyncHasUserTyping = true;
  }
  wordKeyboard?.recordEditPosition(instance.state.selection.from);
  /// 页面与主题命令提交到正文历史，撤消时仅恢复该事务改动的属性。
  const oldLayout=transaction.before.attrs.wordSectionLayout;
  const newLayout=instance.state.doc.attrs.wordSectionLayout;
  const layoutChanged=oldLayout!==newLayout&&newLayout;
  if (layoutChanged) {
    const changedKeys=new Set([...Object.keys(oldLayout||{}),...Object.keys(newLayout)]);
    const updated={...state.document.layout};
    for (const key of changedKeys) {
      if (JSON.stringify(oldLayout?.[key])===JSON.stringify(newLayout[key])) continue;
      if (Object.hasOwn(newLayout,key)) updated[key]=newLayout[key];
      else delete updated[key];
    }
    state.document.layout=updated;
  }
  if (!state.merge.preview) {
    macroTools.capture(transaction,appendedTransactions);
    const before=transaction.before.attrs.wordReferenceChanges,after=instance.state.doc.attrs.wordReferenceChanges;
    /// 正文和引用的选定版本在同次事务中更新，撤消与重做使用相同路径。
    const changedReferences=before!==after&&applyWordReferenceVersions(state.document,before,after);
    state.document.content = documentContent(instance);
    const other = instance===primaryEditor ? lowerEditor : primaryEditor;
    if (other) replaceDocumentContent(other,state.document.content,state.document.layout);
    markDirty();
    if (changedReferences||layoutChanged) syncPage();
  }
  else if (layoutChanged) markDirty();
  clearTimeout(refreshTimer);
  refreshTimer = setTimeout(() => {
    const hasGenuineUserEdit = pendingSyncHasUserTyping;
    pendingSyncHasUserTyping = false;
    if (state.find.query) refreshFind(false);
    else if (state.navTab === 'headings') renderNavigation();
    syncRibbon();
    if (['comments','revisions','objects'].includes(state.side)) updatePane();
    aiWorkspace.syncDocument({ hasGenuineUserEdit });
    schedulePagination();
  },80);
}

function replaceDocumentContent(target,content,layout) {
  const incoming = target.schema.nodeFromJSON(contentWithLayout(content,layout));
  if (target.state.doc.eq(incoming)) return;
  incoming.check();
  const { from,to } = target.state.selection;
  const transaction = target.state.tr.setMeta('skipRevision',true).setMeta('addToHistory',false).setMeta('preventUpdate',true);
  /// 仅布局变化时保留正文及其中的选择映射。
  if (!target.state.doc.content.eq(incoming.content)) transaction.replaceWith(0,target.state.doc.content.size,incoming.content);
  /// 拆分及并排窗口也接收引用修订的决定和待处理状态。
  if (transaction.doc.attrs.wordReferenceChanges!==incoming.attrs.wordReferenceChanges) {
    transaction.setDocAttribute('wordReferenceChanges',incoming.attrs.wordReferenceChanges);
  }
  /// 拆分视图共用页面设置，同时各自保留编辑器焦点。
  if (JSON.stringify(transaction.doc.attrs.wordSectionLayout)!==JSON.stringify(incoming.attrs.wordSectionLayout)) {
    transaction.setDocAttribute('wordSectionLayout',incoming.attrs.wordSectionLayout);
  }
  const start = transaction.doc.resolve(clamp(from,0,transaction.doc.content.size));
  const end = transaction.doc.resolve(clamp(to,0,transaction.doc.content.size));
  const selection = start.parent.inlineContent && end.parent.inlineContent ? TextSelection.between(start,end) : Selection.near(start);
  target.view.dispatch(transaction.setSelection(selection));
}

function applySharedDocument(next) {
  if (!state.open || !editor) return;
  const changedShell = next.title!==state.document.title || next.layout!==state.document.layout;
  /// 在并排视图中同步启用编辑和移除宏后的消息栏状态。
  const changedProtection=state.protectedView!==Boolean(next.protection);
  state.document = next;
  state.protectedView=Boolean(next.protection);
  if (changedProtection) for (const view of [primaryEditor,lowerEditor]) view?.setEditable(isEditable());
  state.revision++;
  state.printPages = null;
  clearTimeout(recoveryTimer);
  recoveryTimer=null;
  clearTimeout(autosaveTimer);
  if (state.merge.preview) state.merge.original = next.content;
  else for (const instance of [primaryEditor,lowerEditor]) if (instance) replaceDocumentContent(instance,next.content,next.layout);
  if (changedShell||changedProtection) renderShell();
  else renderTrustBanners();
  if (state.find.query) refreshFind(false);
  else renderNavigation();
  updatePane();
  syncStatus();
  schedulePagination();
}

function mountEditor(content,mount,region) {
  const instance = createEditor(document.createElement('div'),content,{
    update:onEditorUpdate,selection:() => { if(editor===instance){ if(activeSection().index!==visibleSection)syncPage();syncRibbon();syncStatus();aiWorkspace.syncSelection(); } },trackTyping:() => state.tracking&&!state.merge.preview,
    editable:isEditable,openLink:url => desktop.openLink(url).catch(report),revisionAuthor:()=>state.prefs.author||'作者',
    trackFormatting:()=>state.prefs.reviewAppearance?.trackFormat!==false,
    editTextBox:()=>void dispatch('editTextBox'),editEquation:()=>void dispatch('equationEdit'),
    allowTextDrag:()=>state.prefs.allowTextDrag!==false,
    onAcceptAiHunk: id => aiWorkspace.acceptHunk(id),
    onRejectAiHunk: id => aiWorkspace.rejectHunk(id),
    onCompareAiHunk: id => aiWorkspace.compareHunk(id),
    onFocusAiHunk: (id, scroll) => aiWorkspace.focusHunk(id, scroll),
    /// 目录使用活动视图的真实页码，未排版时保留显式分页的结果。
    pageAt:position=>app.pageAt(position),
    /// 编辑器在每次输入和超链接操作时读取当前设置。
    editPreferences:()=>state.prefs,
    restrictStyles:()=>Boolean(styleProtection()?.stylesOnly),
    insertImageFiles:async(files, targetView, dropPos = null)=>{
      if (!isEditable() || !files?.length) return;
      const nodes = [];
      for (const f of files) {
        const bytes = new Uint8Array(await f.arrayBuffer());
        const ext = (f.type && f.type.split('/')[1]?.replace('+xml', '')) || 'png';
        const decoded = await decodeImage({ name: f.name || `粘贴图片.${ext}`, bytes }, state.prefs);
        nodes.push({ type: 'image', attrs: decoded });
      }
      if (!nodes.length) return;
      const inst = targetView === lowerEditor?.view ? lowerEditor : primaryEditor || editor;
      if (Number.isInteger(dropPos)) inst.chain().focus().insertContentAt(dropPos, nodes).run();
      else inst.chain().focus().insertContent(nodes).run();
    },
  });
  try { instance.state.doc.check(); } catch (error) { instance.destroy(); throw error; }
  mount.replaceChildren(instance.options.element);
  instance.view.dom.addEventListener('focusin',() => {
    editor = instance;
    activeCanvas = region;
    syncRibbon(); syncStatus(); schedulePagination();
  });
  instance.view.dom.addEventListener('load',schedulePagination,true);
  instance.view.dom.addEventListener('compositionend',schedulePagination);
  for (const name of ['contextmenu','dblclick']) instance.view.dom.addEventListener(name,event=>{
    if (!isEditable() || busy || state.backstage || $('#dialog').open) return;
    const anchor=event.target.closest('[data-word-object="wordOle"]');
    const choice=oleOnCanvas(instance,anchor);
    if (!choice) return;
    event.preventDefault();
    event.stopPropagation();
    editor=instance;
    activeCanvas=region;
    instance.view.dispatch(instance.state.tr.setSelection(NodeSelection.create(instance.state.doc,choice.from)));
    if (name==='dblclick') void dispatch('editOleObject',choice.id);
    else showPopup(anchor,'ole-context',menuItems([{label:'编辑工作表对象…',action:'editOleObject',arg:choice.id,glyph:'SquareStack'}]),
      {left:event.clientX,bottom:event.clientY});
  },true);
  return instance;
}

window.addEventListener('word-embedded-font-loaded', () => {
  if (state.open && !workspace.hidden) schedulePagination();
});

function updateDocument(next,shared) {
  /// 浮动工作表只归属当前文档，切换时释放它的输入和事件处理器。
  dismissMapDataWindow();
  closeNativeLayout();
  aiWorkspace.resetStage?.(true);
  const previous = primaryEditor;
  const newEditor = mountEditor(contentWithLayout(next.content,next.layout),$('#editor'),canvas);
  previous?.destroy();
  lowerEditor?.destroy();
  lowerEditor = null;
  primaryEditor = newEditor;
  editor = newEditor;
  activeCanvas = canvas;
  /// 新文档独立维护当前的对象选择状态。
  state.selectingObjects=false;
  workspace.classList.remove('selecting-objects');
  state.document = { ...next, content: documentContent(editor) };
  /// 每个打开的文档恢复自己的书目样式，本地书目主列表由用户配置保存。
  state.citationStyle=bibliographyStyle(next.citationStyle);
  state.open = true;
  state.backstage = '';
  state.mode = 'print';
  state.restricted=next.layout.editRestriction==='readOnly';
  /// 每个文档使用独立的本地邮件会话和词库查询。
  state.thesaurus=null;
  /// 按已验证的文档来源或文件类型启用只读视图。
  state.protectedView=Boolean(next.protection);
  lastRecoveryDraft=null;
  state.tracking = false;
  state.review = 'all';
  /// 切换文档时清空模型摄影机的临时交互状态。
  state.modelPan='';
  state.modelCameraExpanded=false;
  state.modelPanePage='model';
  state.modelDetails={};
  state.comparisonSourceView=next.showComparisonSources?'both':'hide';
  state.activeRevisionId='';
  state.reviewFlags={comments:true,content:true,format:true};
  state.reviewBalloons='format';
  state.reviewAuthor='';
  state.tab = 'home';
  state.side = '';
  state.split = false;
  state.headerStory = null;
  newEditor.setEditable(isEditable());
  state.printPages = null;
  state.pages = 1;
  canvasPageCounts.delete(canvas);
  canvasPageCounts.delete(lowerCanvas);
  state.merge = { headers:[], records:[], index:0, preview:false, highlighted:false, kind:'普通 Word 文档' };
  state.find = { query:'', replacement:'', matchCase:false, matches:[], index:-1, replace:false };
  state.navTab = 'headings';
  outlineCollapsed = new Set();
  state.collapsed = Boolean(state.prefs.collapsed);
  clearTimeout(recoveryTimer);
  recoveryTimer=null;
  clearTimeout(autosaveTimer);
  void documentSync.attach(state.document,shared);
  renderShell();
  canvas.scrollTop = 0;
  canvas.scrollLeft = 0;
  editor.commands.focus('start');
}

function setSplit(enabled) {
  if (enabled === state.split) return;
  if (enabled) {
    lowerEditor = mountEditor(primaryEditor.getJSON(),$('#lower-editor'),lowerCanvas);
    lowerEditor.setEditable(isEditable());
  } else {
    lowerEditor?.destroy();
    lowerEditor = null;
    canvasPageCounts.delete(lowerCanvas);
    editor = primaryEditor;
    activeCanvas = canvas;
  }
  state.split = enabled;
  renderShell();
  if (enabled) lowerCanvas.scrollTop = canvas.scrollTop;
  editor.commands.focus();
}

function returnEditor(focus = true) {
  if (!state.open) return;
  state.backstage = '';
  renderShell();
  if (focus) editor?.commands.focus();
}

function goBackstage(section = 'home') {
  /// 工作表浮动于文档编辑区域，打开文件页时让出工作区。
  dismissMapDataWindow();
  state.backstage = section;
  state.recentFilter = 'all';
  renderShell();
  if (section === 'open') void loadRecovery().catch(report);
  if (section === 'print' && !state.printing.loaded) {
    state.printing.loaded = true;
    desktop.printers().then(printers => {
      state.printing.printers = printers;
      if (state.backstage==='print') renderShell();
    }).catch(report);
  }
}

async function fileTask(operation) {
  if (busy) return false;
  busy = true;
  try { return await operation(); }
  catch (error) { report(error); return false; }
  finally { busy = false; }
}

const isEditable = () => !['read','native'].includes(state.mode) && !state.restricted && !state.protectedView && !state.merge.preview && !state.headerStory;

/** @brief 刷新受保护的视图和由信任中心控制的安全消息栏。 */
function renderTrustBanners() {
  /// 文档来源提示和宏提示分别呈现，按窗口状态隐藏无关操作。
  const banner=$('#protected-view'),protection=state.document.protection;
  const messages={
    internet:'请注意，来自 Internet 的文件可能包含病毒。除非需要编辑，否则最好留在受保护的视图中。',
    location:'此文件来自可能不安全的位置。文件已在受保护的视图中打开。',
    outlook:'此文件是 Outlook 附件。文件已在受保护的视图中打开。',
    fileBlock:'信任中心的文件阻止设置要求在受保护的视图中打开此文件类型。',
  };
  banner.hidden=!state.open||!state.protectedView;
  if (!banner.hidden) {
    $('#protected-view-message').textContent=messages[protection.reason]||messages.location;
    $('[data-action="enableEditing"]',banner).hidden=protection.locked;
  }
  const policy=state.trust;
  $('#word-active-content').hidden=!state.open||state.protectedView||!state.document.vbaProject||
    policy?.macroNotice==='silent'||policy?.messageBar==='never';
}

/**
 * @brief 在信任中心要求提示时确认含审阅标记的保存或打印。
 * @param {string} operation 打印或保存对应的操作文字。
 * @param {object} source 将要导出的文档及批注。
 * @param {object} [content] 需要单独保存的正文。
 * @param {boolean} [quiet=false] 是否使用自动保存等后台操作。
 * @returns {Promise<boolean>} 允许继续时返回真。
 */
async function confirmTrustMarkup(operation,source,content,quiet=false) {
  /// 根据实际导出正文和批注判定提示，后台保存等待用户主动操作。
  if (!state.trust?.warnMarkup) return true;
  const document=content?editor.schema.nodeFromJSON(content):editor.state.doc;
  if (!ribbonReferences(document).revisions&&!source.notes?.some(note=>note.kind==='comment')) return true;
  if (quiet) return false;
  /// 当前应用提示修订和批注状态。
  return Boolean(await dialog(productName,'<p>此文档包含修订或批注。</p>',{accept:operation,className:'office-native-dialog'}));
}

async function saveDocument({ force = false, title = state.document.title, format, quiet = false, content, update = true, source,directory } = {}) {
  if (!state.open) return false;
  if (state.protectedView) { if (!quiet) notify('此文档处于受保护的视图。'); return false; }
  if (!content && format!=='txt') await flushSmartArt(app);
  await documentSync.flush();
  const current = state.document;
  const saving = source || current;
  /// 文件属性隐私和审阅提示在原位保存与另存为中共享。
  if (!await confirmTrustMarkup('保存',saving,content,quiet)) return false;
  /// 已有文档保留其格式，新文档使用用户选择的默认保存格式。
  format ||= ['docx','docm','doc','rtf','odt'].includes(saving.format) ? saving.format : state.prefs.defaultSaveFormat || 'docx';
  /// 明确选择的保存文件夹优先，初次保存时使用默认本地文件位置。
  const path = current.path && !force ? { path: current.path, name: current.path.split(/[\\/]/).at(-1) } :
    await desktop.savePath(title,format,directory||state.prefs.defaultSaveDirectory);
  if (!path) return false;
  const fileFormat = path.name.split('.').at(-1).toLowerCase();
  if (saving.vbaProject && !['docm','xps'].includes(fileFormat)) {
    /// 在应用保存对话框中说明目标文件格式对 VBA 项目的处理方式。
    const accepted = await dialog(productName,'<p>所选格式将移除 VBA 项目。要保留 VBA 项目，请另存为 Word 启用宏的文档 (*.docm)。</p>',{accept:'继续保存'});
    if (!accepted) return false;
  }
  const revision = state.revision;
  const data = content || (state.merge.preview && state.merge.original) || editor.getJSON();
  if (fileFormat === 'txt' && current.path && !force) throw new Error('文本副本请通过“另存为”保存。');
  const plainDoc = fileFormat === 'txt' ? editor.schema.nodeFromJSON(data) : null;
  let headingPages = null;
  if (!plainDoc && !content && !state.merge.preview && primaryEditor?.view) {
    try {
      const sheetRect = page.getBoundingClientRect();
      const zoom = (state.prefs.zoom || 100) / 100;
      const layoutForStep = reviewSectionLayout(activeSection());
      const phPx = dimensions(layoutForStep)[1] * 96 / 25.4;
      const totalCount = canvasPageCounts.get(canvas) || 1;
      const stepPx = (phPx + (totalCount > 1 ? canvasPageGap : 0)) * zoom;
      if (stepPx > 20) {
        headingPages = {};
        let childIdx = 0;
        primaryEditor.state.doc.forEach((node, pos) => {
          const idx = childIdx++;
          const lvl = node.attrs?.wordOutlineLevel || (node.type.name === 'heading' ? node.attrs?.level : null);
          if (!lvl) return;
          const dom = primaryEditor.view.nodeDOM(pos);
          if (dom?.getBoundingClientRect) {
            const box = dom.getBoundingClientRect();
            if (box.height > 0 && sheetRect.height > 10) {
              const relY = Math.max(0, box.top - sheetRect.top);
              headingPages[idx] = Math.max(1, Math.floor(relY / stepPx) + 1);
            }
          }
        });
        if (!Object.keys(headingPages).length) headingPages = null;
      }
    } catch { /* 回退显式分页符页码估算 */ }
  }
  headingPages ||= state.headingPages || null;
  const bytes = plainDoc ? new TextEncoder().encode(plainDoc.textBetween(0,plainDoc.content.size,'\r\n')) :
    writeDocx({ ...saving, title, headingPages, removePersonalInfo:state.trust?.removePersonalInfo===true },data,fileFormat);
  state.recent = await desktop.write(path.path,bytes);
  if (update && !plainDoc && state.document === current) {
    current.path = path.path;
    current.title = path.name.replace(/\.[^.]+$/,'');
    current.source = null;
    current.format = fileFormat;
    current.vbaProject = fileFormat === 'docm' ? saving.vbaProject || null : null;
    if (revision === state.revision) {
      current.dirty = false;
      clearTimeout(recoveryTimer);
      recoveryTimer=null;
    }
    documentSync.changed();
    await documentSync.flush();
    if (!current.dirty) { await desktop.dirty(false); await persistRecovery(); }
    if (!quiet) returnEditor(false);
    else { syncWindowTitle(); syncStatus(); }
  }
  if (!quiet) notify(plainDoc ? '已保存纯文本副本。' : '文档已保存。');
  /// 启用保存时检查的用户可在完成保存后定位文档中的辅助功能问题。
  if (!quiet&&update&&!plainDoc&&state.prefs.checkAccessibilityOnSave) openPane('accessibility');
  return true;
}

async function openDocumentInWord(mode, name) {
  if (!state.open) { notify('请先打开 Word 文档。'); return false; }
  const doc = state.document;
  const filename = doc.path || doc.source || '';
  if (doc.dirty || !/\.doc[xm]$/i.test(filename)) {
    /// 本应用完成保存，本机 Microsoft Word 随后接收已保存的文件。
    const accepted = await dialog(productName, '<p>保存当前文档，即可在本机 Microsoft Word 中打开。</p>', { accept:'保存并打开' });
    if (!accepted || !await saveDocument({ format: doc.format || 'docm', quiet:true }) || doc.dirty) return false;
  }
  await documentSync.flush();
  if (!await desktop.openInWord()) return false;
  notify(mode === 'ide' ? '在 Microsoft Word 中按 Alt+F11 打开 Visual Basic。' : `在 Microsoft Word 中按 Alt+F8${name ? ` 选择 ${name}` : ' 查看宏'}。`);
  return true;
}

async function discardOrSave() {
  if (!state.open || !state.document.dirty) return true;
  const response = await desktop.confirm(state.document.title);
  if (response === 'cancel') return false;
  if (response === 'save') return (await saveDocument()) && !state.document.dirty;
  /// 用户选择保留恢复副本时保留已成功保存的上一版本。
  if (state.prefs.keepUnsaved&&lastRecoveryDraft) await desktop.keepDraft(lastRecoveryDraft);
  clearTimeout(autosaveTimer);
  clearTimeout(recoveryTimer);
  recoveryTimer=null;
  return true;
}

/** @brief 将本地文件记录转换为可编辑文档模型。 */
async function decodeRecord(record) {
  /// 旧文档和 PDF 的本地转换产物为 DOCX，文件标题仍来自原路径。
  const title = record.name.replace(/\.(?:doc[xm]?|rtf|odt|pdf|txt)$/i,'');
  const word = record.converted || /\.doc[xm]$/i.test(record.name);
  const pdf=/\.pdf$/i.test(record.name);
  const next = word ? readDocx(record.bytes,title) : pdf ? await importWordPdf(record.bytes,title) :
    makeDocument(title,decodeText(record.bytes).split(/\r\n|\n|\r/).map(line=>paragraph(line)));
  if (record.sourceZone >= 0) {
    next.sourceZone = record.sourceZone;
    markOleSource(next.content,record.sourceZone);
  }
  /// 保留主进程针对文件字节和来源生成的保护记录。
  next.protection=record.protection||null;
  if (word && next.own && !record.converted && !next.warnings.length) next.path = record.path;
  else next.source = record.path;
  return next;
}

function recordNotice(next) {
  if (next.warnings?.length) notify(`已打开文档副本。以下内容需要复核：${next.warnings.join('、')}。`);
  else if (next.source) notify('编辑的是本机副本。首次保存时可选择文件位置。');
}

/** @brief 等待文件解析完成后再替换当前文档。 */
async function openRecord(record) {
  if (!record) return false;
  const next = await decodeRecord(record);
  updateDocument(next);
  desktop.remember(record.path).then(recent => { state.recent = recent; }).catch(report);
  recordNotice(next);
  return true;
}

async function openChosen(getRecord) {
  const record = await getRecord();
  if (!record) return false;
  if (!state.open) return openRecord(record);
  await documentSync.flush();
  if (await desktop.focusOpen(record.path)) { returnEditor(false); return true; }
  const next = await decodeRecord(record);
  await openNewDocument(next);
  state.recent = await desktop.remember(record.path);
  return true;
}

async function openNewDocument(next,options = {}) {
  if (!state.open) {
    /// 无其他文档时复用本窗口，保留指定的窗格及打印入口。
    updateDocument(next);
    if (options.pane) openPane(options.pane);
    if (options.showPrint) goBackstage('print');
    return true;
  }
  await desktop.newDocumentWindow(next,options);
  returnEditor(false);
  return true;
}

async function newDocument(index = 0) {
  const template = templates[index] || templates[0];
  return openNewDocument(makeDocument(`文档${await desktop.documentNumber()}`,template.content(),state.defaultLayout));
}

function jump(position) {
  editor.chain().setTextSelection(clamp(Number(position),1,Math.max(1,editor.state.doc.content.size-1))).focus().scrollIntoView().run();
}

function setLayout(patch) {
  if (!editor || !state.open) return;
  const { applyTo = 'section',...changes }=patch;
  let sectionIndex=state.headerStory?.section ?? activeSection().index;
  if (applyTo==='fromHere' && isEditable()) {
    const layouts=sections();
    const start=sectionIndex===0?0:layouts[sectionIndex-1].pos+1;
    if (editor.state.selection.from>start+1) {
      insertSection(changes.sectionType||'nextPage');
      sectionIndex++;
    }
  }
  macroTools.captureLayout({...changes,applyTo:applyTo==='document'?'document':'section'});
  updateSectionLayouts(changes,applyTo==='document'?null:sectionIndex);
  syncPage();
  if (state.headerStory) renderStory();
  if (state.backstage === 'print') renderShell();
}

function sections() {
  const items = [];
  primaryEditor?.state.doc.forEach((node,pos) => {
    if (node.type.name==='pageBreak' && node.attrs.section) items.push({ layout:node.attrs.section,pos,node });
  });
  return [...items,{layout:state.document.layout,pos:Infinity}];
}

function activeSection() {
  const list=sections();
  const position=editor?.state.selection.from || 0;
  const index=Math.max(0,list.findIndex(section=>section.pos>=position));
  return { ...list[index],index,count:list.length };
}

function currentLayout() {
  if (state.headerStory) {
    const list = sections();
    const sec = list[clamp(state.headerStory.section, 0, list.length - 1)];
    if (sec?.layout) return sec.layout;
  }
  return activeSection().layout;
}

/**
 * @brief 按审阅方式显示当前节的页眉和页脚，编辑数据保持在会话中。
 * @param {object} section 已定位的页面分节。
 * @returns {object} 页面呈现用的布局。
 */
function reviewSectionLayout(section) {
  /// 文末分节和每个实际分节符均使用稳定标识。
  const id=section.node?section.layout.wordComparisonSection:'last';
  return wordReviewStoryLayout(section.layout,state.document.content?.attrs?.wordReferenceChanges,state.review,id);
}

function updateSectionLayouts(patch,index) {
  const list=sections();
  const document=editor.state.doc;
  const transaction=editor.state.tr;
  /// 正文样式和页面装订选项在各节共享。
  const globalOptions=new Set(['multiplePages','bookFoldPages','gutterPosition','evenAndOdd','defaultTextFormat','styleManagement']);
  const allSections=Object.fromEntries(Object.entries(patch).filter(([key])=>globalOptions.has(key)));
  list.forEach((section,i)=>{
    const changes=index==null||index===i?patch:allSections;
    if (!Object.keys(changes).length) return;
    const next=normalizeLayout({...section.layout,...changes});
    if (!Object.keys(changes).some(key=>JSON.stringify(next[key])!==JSON.stringify(section.layout[key]))) return;
    if (section.node) transaction.setNodeMarkup(section.pos,undefined,{...section.node.attrs,section:next});
    /// 文末节与正文中的分节符走同一个事务，保持整份文档的撤消顺序。
    else transaction.setDocAttribute('wordSectionLayout',next);
    if (i>0 && changes.sectionType) {
      const previous=list[i-1];
      const node=transaction.doc.nodeAt(previous.pos)||document.nodeAt(previous.pos);
      transaction.setNodeMarkup(previous.pos,undefined,{...node.attrs,kind:changes.sectionType==='continuous'?'continuousSection':'section',followingSectionType:changes.sectionType});
    }
  });
  /// 样式或版式的应用独立于此前的键入，便于一步撤消。
  if (transaction.docChanged) editor.view.dispatch(closeHistory(transaction).setMeta('skipRevision',true));
}

function storyValue(layout,kind,variant) {
  if (variant==='default') return { text:layout[kind] || '',pageNumber:layout.pageNumber===kind };
  return layout[`${kind}Variants`]?.[variant] || { text:'',pageNumber:false };
}

function positionStoryEditorOnPage(panel, story, layout) {
  if (!panel || !story || !layout) return;
  const totalPages = Math.max(1, canvasPageCounts.get(canvas) || Number(state.pages) || 1);
  const targetPage = clamp(Number(story.page) || 1, 1, totalPages);
  story.page = targetPage;
  const mmToPx = v => v * 96 / 25.4;
  const margins = effectiveMargins(layout);
  const compact = state.mode === 'print' && state.prefs.pageWhiteSpace === false;
  const pageHeightPx = mmToPx(dimensions(layout)[1] - (compact ? margins.top + margins.bottom - 3 : 0));
  const gapPx = totalPages > 1 ? (compact ? 2 : canvasPageGap) : 0;
  const pageTopPx = (targetPage - 1) * (pageHeightPx + gapPx);
  if (story.kind === 'header') {
    const hdrDistPx = mmToPx(compact ? 1.5 : (layout.headerDistance ?? 9));
    panel.style.setProperty('--story-edit-top', `${(pageTopPx + hdrDistPx).toFixed(1)}px`);
    panel.style.setProperty('--story-edit-bottom', 'auto');
  } else {
    const naturalSheetH = totalPages * pageHeightPx + Math.max(0, totalPages - 1) * gapPx;
    const sheetHeightPx = Math.max(page.offsetHeight || 0, naturalSheetH);
    const fromSheetBottomPx = Math.max(0, sheetHeightPx - (pageTopPx + pageHeightPx));
    const ftrDistPx = mmToPx(compact ? 1.5 : (layout.footerDistance ?? 9));
    panel.style.setProperty('--story-edit-top', 'auto');
    panel.style.setProperty('--story-edit-bottom', `${(fromSheetBottomPx + ftrDistPx).toFixed(1)}px`);
  }
}

function syncStoryOverlayVisibility() {
  const story = state.headerStory;
  for (const sheet of [page, lowerPage]) {
    if (!sheet) continue;
    for (const el of sheet.querySelectorAll('.word-native-page-story')) {
      const hide = Boolean(
        story &&
        sheet === page &&
        el.dataset.storyKind === story.kind &&
        Number(el.dataset.storyPage) === Number(story.page || 1)
      );
      el.classList.toggle('is-editing-hidden', hide);
    }
  }
  if (story) {
    const panel = $('#story-edit');
    const list = sections();
    const sec = list[clamp(story.section, 0, list.length - 1)];
    if (panel && sec?.layout) positionStoryEditorOnPage(panel, story, sec.layout);
  }
}

function renderStory() {
  const panel = $('#story-edit');
  const story = state.headerStory;
  document.body.classList.toggle('story-editing',Boolean(story));
  panel.hidden = !story;
  if (!story) {
    panel.style.removeProperty('--story-edit-top');
    panel.style.removeProperty('--story-edit-bottom');
    syncStoryOverlayVisibility();
    return;
  }
  const documentSections = sections();
  story.section = clamp(story.section,0,documentSections.length-1);
  const { layout } = documentSections[story.section];
  const { kind,variant,section } = story;
  panel.dataset.kind = kind;
  $(`#page-${kind}`).hidden = true;
  positionStoryEditorOnPage(panel, story, layout);
  syncStoryOverlayVisibility();
  const name = kind==='header' ? '页眉' : '页脚';
  const pageSuffix = (Number(state.pages) || 1) > 1 ? ` (第 ${story.page || 1} 页)` : '';
  $('#story-label').textContent = `${variant==='first'?'首页':variant==='even'?'偶数页':''}${name} - 第 ${section+1} 节${pageSuffix} -`;
  const value = storyValue(layout,kind,variant);
  const rich = extractStoryRichConfig(layout, kind, variant);
  const logoBox = $('#story-logo-box');
  const logoImg = $('#story-logo-img');
  const editBody = panel.querySelector('.story-edit-body');
  if (logoBox && logoImg) {
    logoBox.hidden = !rich.hasLogo;
    if (rich.hasLogo) {
      logoImg.src = rich.logoSrc;
      logoImg.style.height = `${rich.logoHeight || 24}px`;
      logoImg.style.width = rich.logoWidth ? `${rich.logoWidth}px` : 'auto';
    } else {
      logoImg.removeAttribute('src');
    }
    for (const btn of panel.querySelectorAll('[data-action="storyLogoAlign"]')) {
      btn.classList.toggle('is-active', btn.dataset.arg === rich.logoPosition);
    }
    $('#story-divider-btn')?.classList.toggle('is-active', Boolean(rich.divider));
  }
  if (editBody) {
    editBody.classList.toggle('is-logo-right', rich.hasLogo && rich.logoPosition === 'right');
    editBody.classList.toggle('is-logo-center', rich.hasLogo && rich.logoPosition === 'center');
  }
  const input = $('#story-text');
  const leftText = rich.hasRichStory ? rich.text : value.text;
  if (input.value!==leftText) input.value = leftText;
  input.setAttribute('aria-label',`编辑${name}`);
  input.maxLength = 400;
  const rightInput = $('#story-right-text');
  if (rightInput) {
    const rightText = rich.hasRichStory ? (rich.rightText || '') : '';
    if (rightInput.value !== rightText) rightInput.value = rightText;
    rightInput.setAttribute('aria-label', `编辑${name}右侧文字`);
    rightInput.maxLength = 240;
  }
  const pageNumEl = $('#story-page-number');
  if (pageNumEl) {
    const showPageNum = Boolean(value.pageNumber || (rich.hasRichStory && rich.pageNumber));
    pageNumEl.hidden = !showPageNum;
    if (showPageNum) {
      const startNum = layout.pageNumberStart != null ? Math.max(1, Number(layout.pageNumberStart) || 1) : null;
      const displayNum = startNum != null ? startNum + Math.max(0, (Number(story.page) || 1) - 1) : Math.max(1, Number(story.page) || 1);
      const fmt = layout.pageNumberFormat || 'decimal';
      const sampleOrd = formatWordOrdinal(displayNum, fmt);
      const totalPages = Math.max(1, Number(state.pages) || 1);
      pageNumEl.textContent = rich.pageNumberStyle === 'page_x_of_y'
        ? `第\u00A0${sampleOrd}\u00A0页\u00A0共\u00A0${totalPages}\u00A0页`
        : rich.pageNumberStyle === 'page_x'
          ? `第\u00A0${sampleOrd}\u00A0页`
          : sampleOrd;
    }
  }
  $('#story-linked').hidden = true;
}

function patchStoryLayout(patch) {
  const index = state.headerStory?.section || 0;
  updateSectionLayouts(patch,index);
  syncPage();
  renderStory();
}

function resolveCurrentVisiblePage() {
  const total = Math.max(1, canvasPageCounts.get(activeCanvas) || Number(state.pages) || 1);
  if (total <= 1) return 1;
  const step = Math.max(1, getPageHeight());
  return clamp(Math.floor((activeCanvas.scrollTop + 40) / step) + 1, 1, total);
}

function beginStory(kind, variant, options = {}) {
  if (state.restricted || state.protectedView || state.mode==='read' || state.merge.preview) return;
  const before = state.headerStory;
  const list = sections();
  const explicitSection = Number.isInteger(options.section) ? clamp(options.section, 0, list.length - 1) : null;
  const index = explicitSection ?? before?.section ?? Math.max(0, list.findIndex(section => section.pos >= editor.state.selection.from));
  const targetPage = Number.isInteger(options.page) && options.page >= 1
    ? options.page
    : (before?.page || resolveCurrentVisiblePage());
  const secLayout = list[clamp(index, 0, list.length - 1)]?.layout || state.document.layout;
  const inferredVariant = variant || (
    Number.isInteger(options.page)
      ? (secLayout.differentFirstPage && targetPage === 1 ? 'first' : ((secLayout.differentOddAndEven || secLayout.evenAndOdd) && targetPage % 2 === 0 ? 'even' : 'default'))
      : (before?.variant || 'default')
  );
  state.headerStory = {
    kind,
    variant: inferredVariant,
    section: index,
    page: targetPage,
    tab: before?.tab || state.tab,
  };
  state.tab = 'headerFooter';
  state.collapsed = false;
  for (const view of [primaryEditor,lowerEditor]) view?.setEditable(false);
  returnEditor(false);
  const panel = $('#story-edit');
  if (panel) {
    const cRect = canvas.getBoundingClientRect();
    const pRect = panel.getBoundingClientRect();
    if (pRect.bottom > cRect.bottom || pRect.top < cRect.top) {
      panel.scrollIntoView({ block: 'nearest' });
    }
  }
  const focusTarget = options.focusRight ? ($('#story-right-text') || $('#story-text')) : $('#story-text');
  focusTarget?.focus();
}

function endStory() {
  if (!state.headerStory) return;
  state.tab = state.headerStory.tab;
  state.headerStory = null;
  for (const view of [primaryEditor,lowerEditor]) view?.setEditable(isEditable());
  syncStoryOverlayVisibility();
  renderShell();
  editor.commands.focus();
}

function setStoryValue(value, rightValue) {
  if (!state.headerStory) return;
  const { kind,variant,section } = state.headerStory;
  const { layout } = sections()[section];
  const rich = extractStoryRichConfig(layout, kind, variant);
  const nextLeft = value !== undefined ? value : ($('#story-text')?.value ?? '');
  const nextRight = rightValue !== undefined ? rightValue : ($('#story-right-text')?.value ?? '');
  if (rich.hasRichStory || rich.hasLogo || Boolean(String(nextRight).trim())) {
    patchStoryLayout(buildRichHeaderFooterPatch(layout, { kind, variant, text: nextLeft, rightText: nextRight }));
    return;
  }
  if (variant==='default') patchStoryLayout({ [kind]:nextLeft });
  else {
    const key = `${kind}Variants`;
    patchStoryLayout({ [key]:{ ...layout[key],[variant]:{ ...storyValue(layout,kind,variant),text:nextLeft } } });
  }
}

function setStoryNumber(position) {
  if (position === 'footer_x_of_y') {
    if (state.headerStory) {
      if (state.headerStory.kind !== 'footer') beginStory('footer');
      const { variant, section } = state.headerStory;
      const { layout } = sections()[section];
      patchStoryLayout(buildRichHeaderFooterPatch(layout, { kind: 'footer', variant, pageNumber: true, pageNumberStyle: 'page_x_of_y' }));
    } else {
      setLayout(buildRichHeaderFooterPatch(currentLayout(), { kind: 'footer', variant: 'default', pageNumber: true, pageNumberStyle: 'page_x_of_y' }));
    }
    return;
  }
  if (position === 'story_x_of_y') {
    if (!state.headerStory) beginStory('footer');
    if (!state.headerStory) return;
    const { kind, variant, section } = state.headerStory;
    const { layout } = sections()[section];
    patchStoryLayout(buildRichHeaderFooterPatch(layout, { kind, variant, pageNumber: true, pageNumberStyle: 'page_x_of_y' }));
    return;
  }
  if (!state.headerStory) {
    if (position === 'none') {
      const clearedHeader = buildRichHeaderFooterPatch(currentLayout(), { kind: 'header', variant: 'default', pageNumber: false, pageNumberStyle: 'plain' });
      const merged = { ...currentLayout(), ...clearedHeader };
      const clearedFooter = buildRichHeaderFooterPatch(merged, { kind: 'footer', variant: 'default', pageNumber: false, pageNumberStyle: 'plain' });
      setLayout({ ...clearedHeader, ...clearedFooter, pageNumber: '' });
    } else {
      setLayout({ pageNumber: position });
    }
    return;
  }
  if (position!=='none' && position!==state.headerStory.kind) beginStory(position);
  const { kind,variant,section } = state.headerStory;
  const { layout } = sections()[section];
  const rich = extractStoryRichConfig(layout, kind, variant);
  if (rich.hasRichStory || rich.hasLogo) {
    patchStoryLayout(buildRichHeaderFooterPatch(layout, { kind, variant, pageNumber: position !== 'none', ...(position === 'none' ? { pageNumberStyle: 'plain' } : {}) }));
    return;
  }
  if (variant==='default') patchStoryLayout({ pageNumber:position==='none'?'':kind });
  else {
    const key = `${kind}Variants`;
    patchStoryLayout({ [key]:{ ...layout[key],[variant]:{ ...storyValue(layout,kind,variant),pageNumber:position!=='none' } } });
  }
}

async function insertStoryPicture(providedFile = null) {
  if (!state.headerStory) beginStory('header');
  if (!state.headerStory) return;
  const file = providedFile || await desktop.image();
  if (!file) return;
  const { kind, variant, section } = state.headerStory;
  const { layout } = sections()[section];
  const targetH = 26;
  let logoSrc = '';
  let logoWidth = targetH;
  let logoHeight = targetH;
  const fileName = String(file.name || 'Logo');
  if (/\.svg$/i.test(fileName)) {
    const svgText = new TextDecoder().decode(file.bytes);
    const rendered = await renderSvgToPngDataUrl(svgText, { height: targetH, transparent: true });
    logoSrc = rendered.dataUrl;
    logoWidth = rendered.width;
    logoHeight = rendered.height;
  } else {
    const decoded = await decodeImage(file, state.prefs);
    logoSrc = decoded.src;
    const ratio = decoded.width > 0 && decoded.height > 0 ? decoded.width / decoded.height : 1;
    logoHeight = targetH;
    logoWidth = Math.max(14, Math.round(targetH * ratio));
  }
  patchStoryLayout(buildRichHeaderFooterPatch(layout, {
    kind,
    variant,
    logoSrc,
    logoWidth,
    logoHeight,
    logoAlt: fileName.replace(/\.[^.]+$/, '') || 'Logo',
  }));
}

function adjustStoryLogo(patchSpec) {
  if (!state.headerStory) return;
  const { kind, variant, section } = state.headerStory;
  const { layout } = sections()[section];
  const rich = extractStoryRichConfig(layout, kind, variant);
  const next = { kind, variant, ...patchSpec };
  if (typeof patchSpec.sizeDelta === 'number' && rich.hasLogo) {
    const nextH = clamp((rich.logoHeight || 24) + patchSpec.sizeDelta, 14, 56);
    const ratio = rich.logoWidth > 0 && rich.logoHeight > 0 ? rich.logoWidth / rich.logoHeight : 1;
    next.logoHeight = nextH;
    next.logoWidth = Math.max(14, Math.round(nextH * ratio));
    delete next.sizeDelta;
  }
  if (patchSpec.toggleDivider) {
    next.divider = !rich.divider;
    delete next.toggleDivider;
  }
  patchStoryLayout(buildRichHeaderFooterPatch(layout, next));
}

function goStorySection(direction) {
  const story = state.headerStory;
  const index = clamp(story.section+Number(direction),0,sections().length-1);
  state.headerStory.section = index;
  renderStory();
  $('#story-text').focus();
}

function toggleStoryVariant(key) {
  const story = state.headerStory;
  const { layout } = sections()[story.section];
  const checked = !layout[key];
  story.variant = checked ? key==='differentFirstPage'?'first':'even' : 'default';
  patchStoryLayout({ [key]:checked });
  renderStory();
}

function insertSection(sectionType) {
  if (!isEditable()) return;
  const current = sections().find(section=>section.pos>=editor.state.selection.from);
  const kind = sectionType==='continuous'?'continuousSection':'section';
  const attrs = {kind,section:current.layout,followingSectionType:sectionType};
  editor.chain().focus().insertContent([{type:'pageBreak',attrs},paragraph()]).run();
}

function setPreference(key,value) {
  state.prefs[key] = value;
  if (key==='zoom') syncPage();
  else renderShell();
  persistPreferences();
}

function setZoom(value) {
  /// Word 的手动缩放允许任意整数百分比。
  setPreference('zoom',clamp(Math.round(Number(value))||100,10,500));
  syncStatus();
}

/**
 * @brief 将缩放对话框的选项应用到当前编辑视图。
 * @param {string} mode 缩放或页面适应模式。
 * @param {number} [value] 自定义百分比或并排页数。
 */
function applyZoomChoice(mode,value) {
  /// 计算可用画布尺寸，再按页形或文字宽度得到比例。
  if (mode==='percent') { setZoom(value); return; }
  if (mode==='multiple') setMode('side');
  else if (state.mode==='side') setMode('print');
  const layout=activeSection().layout;
  const [width,height]=dimensions(layout).map(mm=>mm*96/25.4);
  const area=Math.max(60,activeCanvas.clientWidth-48);
  const tall=Math.max(60,activeCanvas.clientHeight-41);
  if (mode==='pageWidth') setZoom(area/width*100);
  else if (mode==='textWidth') {
    const {left,right}=effectiveMargins(layout);
    setZoom(area/(width-(left+right)*96/25.4)*100);
  } else {
    const pages=mode==='multiple'?Math.max(1,Math.min(4,value||2)):1;
    setZoom(Math.floor(Math.min(area/(pages*width+(pages-1)*canvasPageGap),tall/height)*100));
  }
}

function setMode(mode) {
  if (state.headerStory) endStory();
  if (mode !== 'native') closeNativeLayout();
  state.mode = mode;
  /// 切换页面移动方向时回到页面起始位置。
  if (mode==='side' || canvas.scrollLeft) canvas.scrollTo({top:0,left:0,behavior:'auto'});
  for (const view of [primaryEditor,lowerEditor]) view?.setEditable(isEditable());
  returnEditor(false);
}

function closeNativeLayout() {
  nativeLayoutRequest++;
  nativeLayoutPending=false;
  nativeLayoutView?.close();
  nativeLayoutView=null;
  nativeLayoutContainer.hidden=true;
  nativeLayoutContainer.replaceChildren();
}

async function showOriginalLayout() {
  if (state.mode==='native') { setMode('print'); return; }
  if (nativeLayoutPending) return;
  if (!state.document.path && !state.document.source || state.document.dirty) {
    notify('保存文档后可查看 Word 原始版式。');
    return;
  }
  const request=++nativeLayoutRequest;
  const opened=state.document;
  nativeLayoutPending=true;
  try {
    notify('正在使用本机 Word 生成原始版式…');
    await documentSync.flush();
    const bytes=await desktop.nativeLayout();
    if (request!==nativeLayoutRequest || opened!==state.document || opened.dirty) return;
    const pages=document.createElement('div');
    pages.className='word-layout-view';
    const view=await showNativeLayout(pages,bytes,canvas,state.prefs.zoom);
    if (request!==nativeLayoutRequest || opened!==state.document || opened.dirty) { view.close(); return; }
    if (state.split) setSplit(false);
    nativeLayoutView=view;
    nativeLayoutContainer.replaceChildren(pages);
    nativeLayoutContainer.hidden=false;
    setMode('native');
    canvas.scrollTop=0;
    canvas.scrollLeft=0;
    syncStatus();
  } catch (error) {
    if (request===nativeLayoutRequest) report(error);
  } finally {
    if (request===nativeLayoutRequest) nativeLayoutPending=false;
  }
}

async function navigateToHeading(position) {
  if (state.mode==='native' && nativeLayoutView) {
    const label=getHeadings(editor.state.doc,9).find(item=>item.pos+1===Number(position))?.text;
    if (label && await nativeLayoutView.jumpHeading(label)) return;
    setMode('print');
  }
  jump(position);
  renderNavigation();
}

async function renderPrintPreview(container) {
  if (!container || !editor) return;
  try {
    const bytes = await previewBytes();
    if (!container.isConnected) return;
    state.printPages = await renderPdf(container,bytes);
    fileScreens.updatePrintPreview?.(backstage,state.printPages);
    syncStatus();
  } catch (error) {
    if (container.isConnected) container.innerHTML = `<p class="message">${h(error.message)}</p>`;
    report(error);
  }
}

async function previewDialog(multiple = false) {
  void dialog('打印预览',`<div class="preview-scroll${multiple?' multi':''}" id="dialog-preview"><p class="message">正在生成打印预览…</p></div>`,{ accept:null,cancel:'关闭',className:'preview-dialog' });
  await renderPrintPreview($('#dialog-preview'));
}

async function insertScreenshot() {
  if (!isEditable()) return;
  const attrs=await chooseScreenshot(desktop,notify);
  if (attrs && isEditable()) editor.chain().focus().insertContent({type:'image',attrs}).run();
}

async function insertFileText() {
  if (!isEditable()) return;
  await fileTask(async()=>{
    const record=await desktop.open();
    if (!record) return;
    /// 先在文档窗口完成保护确认，再将文件正文作为可编辑内容插入。
    if (record.protection) throw new Error('请先在文档窗口中打开此文件并启用编辑。');
    const source=await decodeRecord(record);
    const imported=prepareInsertedDocument(editor,source);
    if (!editor.chain().focus().insertContent(imported.content).run()) return;
    if (imported.notes.length) {
      state.document.notes.push(...imported.notes);
      markDirty();
      updatePane();
    }
    if(source.warnings?.length)notify(`已插入文件内容。请复核 ${source.warnings.join('、')}。`);
  });
}

/** @brief 为打印和打印预览构造同一份文档内容。 */
function previewPayload() {
  /// 应用当前审阅模式及打印图形选项。
  const review=state.trust?.printHiddenMarkup&&ribbonReferences(editor.state.doc).revisions?'all':
    state.review==='simple'||!state.reviewFlags.content?'final':state.review;
  return printContent(editor,state.document,review,editor.getHTML(),state.prefs);
}

async function previewBytes() {
  if (state.mode==='native' && nativeLayoutView) return nativeLayoutView.bytes;
  const {html,css}=await printerPayload();
  return desktop.preview(html,css,state.prefs.printBackground);
}

function printerPayload(final=false) {
  return sheetPrintPayload(previewPayload(),state.document.layout,desktop.preview,{background:state.prefs.printBackground,final});
}

function wordStats() {
  const text = editor.getText();
  const stats = getStats(text);
  const selection = editor.state.selection;
  const items = [['页数',state.pages],['字数',stats.words],['字符数（不计空格）',stats.characters],['字符数（计空格）',stats.spaces],['段落数',text.trim()?text.split(/\n+/).length:0]];
  if (!selection.empty) items.push(['所选字数',getStats(editor.state.doc.textBetween(selection.from,selection.to,' ')).words]);
  return dialog('字数统计',`<table class="dialog-count">${items.map(([key,value])=>`<tr><td>${key}</td><td>${value}</td></tr>`).join('')}</table>`,{ accept:null,cancel:'关闭' });
}

/**
 * @brief 关闭根菜单和级联，并按键盘退出方式恢复触发控件。
 * @param {boolean} [restoreFocus=false] 是否将焦点交还原触发控件。
 */
function hidePopup(restoreFocus=false) {
  /// 保存当前锚点，再移除浮层内容对应的选中、预览与控制关系。
  const anchor=popupAnchor;
  if (!popup.hidden) previewRibbonCommand(editor,null);
  closeSubmenus();
  popup.hidden = true;
  anchor?.setAttribute('aria-expanded','false');
  anchor?.removeAttribute('aria-controls');
  popupAnchor = null;
  lastPopup = null;
  if (restoreFocus&&anchor?.isConnected) anchor.focus({preventScroll:true});
}

/**
 * @brief 收起浮动格式工具栏并移除其重复的功能区控件。
 */
function hideMiniToolbar() {
  /// 若菜单属于该工具栏，同时关闭对应的级联选项。
  if (miniToolbar.hidden) return;
  if (popupAnchor && miniToolbar.contains(popupAnchor)) hidePopup();
  miniToolbar.hidden=true;
  miniToolbar.replaceChildren();
}

/**
 * @brief 在鼠标完成文字选择时显示靠近指针的浮动工具栏。
 * @param {PointerEvent} event 正文中的鼠标释放事件。
 */
function showMiniToolbar(event) {
  /// 避免节点、空选区及只读文档唤起字符格式工具；支持跨页边缘滚屏释放与右键选区唤起。
  if (state.prefs.showMiniToolbar===false || !isEditable() || (!event.forceForContext && (!editor?.view.dom.contains(event.target) || event.button!==0))) return;
  if (editorActions.isFormatPainterActive?.()) return;
  const {selection}=editor.state;
  if (!(selection instanceof TextSelection) || selection.empty || !editor.state.doc.textBetween(selection.from,selection.to,'').trim()) return;
  miniToolbar.innerHTML=miniFormatRibbon(context());
  const lastRow = miniToolbar.querySelector('.r-row:last-child');
  if (lastRow) {
    lastRow.insertAdjacentHTML('beforeend', `<button type="button" class="ai-mini-trigger" data-action="aiInlineEdit" title="AI 行内改写 (Alt+K)">${icon('Sparkles')}<span>AI 改写</span></button>`);
  }
  paintIcons(miniToolbar);
  miniToolbar.hidden=false;
  miniToolbar.style.left=`${clamp(event.clientX-10,4,innerWidth-miniToolbar.offsetWidth-4)}px`;
  const above=event.clientY-miniToolbar.offsetHeight-12;
  miniToolbar.style.top=`${above>=4?above:Math.min(innerHeight-miniToolbar.offsetHeight-4,event.clientY+14)}px`;
}

/**
 * @brief 根据选区格式生成主菜单或级联菜单的内容。
 * @param {string} key 菜单标识。
 * @returns {string} 当前状态对应的菜单 HTML。
 */
function popupContent(key) {
  if (key === 'uiLanguage') return menuContent('uiLanguage', state);
  /// 汇总选区的段落和列表状态，让菜单显示当前样式与可用命令。
  const paragraphState={ ...editor?.getAttributes('paragraph'),...Object.fromEntries(Object.entries(editor?.getAttributes('heading')||{}).filter(([,value])=>value!=null)) };
  const bulletList=Boolean(editor?.isActive('bulletList'));
  const orderedList=Boolean(editor?.isActive('orderedList'));
  const cursor=editor?.state.selection.$from;
  let listLevel=-1;
  let multilevelStyle=null;
  for (let depth=0; cursor && depth<=cursor.depth; depth++) {
    if (['bulletList','orderedList'].includes(cursor.node(depth).type.name)) listLevel++;
    if (cursor.node(depth).attrs.multilevelStyle) multilevelStyle=cursor.node(depth).attrs.multilevelStyle;
  }
  /// 收集当前文档中使用过的项目符号，供图库的文档区域复用。
  const documentBullets=[];
  if (key==='bulletStyles') editor?.state.doc.descendants(node=>{
    if (node.type.name!=='bulletList' || documentBullets.length>=12) return;
    const a=node.attrs;
    const record={style:a.bulletStyle || 'disc',symbol:a.bulletSymbol || null,alignment:a.listAlign || 'left',image:a.bulletImage || null,font:a.bulletFont || null};
    if (!documentBullets.some(item=>JSON.stringify(item)===JSON.stringify(record))) documentBullets.push(record);
  });
  const management=state.document.layout.styleManagement;
  /// 用当前文档中实际存在的目录、标记和墨迹确定菜单启用状态。
  const refs=['toc','accept','reject'].includes(key)?ribbonReferences(editor.state.doc):null;
  let hasInk=false;
  if (key==='reviewInk') editor.state.doc.descendants(node=>{
    if (node.type.name==='wordInk') hasInk=true;
  });
  const listState={ ...paragraphState,listActive:bulletList||orderedList,orderedList,listLevel,
    hasToc:refs?.toc,hasVisibleRevisions:refs?.revisions&&(state.reviewFlags.content||state.reviewFlags.format),
    selectedComment:state.document.notes.some(note=>note.id===state.comment&&note.kind==='comment'),hasInk,
    ribbonStyles:key==='styles'&&management?wordStyleChoices(state.document.nativeStyles,management,editor.state.doc):null,
    activeQuickStyle:key==='styles'?activeQuickStyle(editor):null,canEdit:isEditable(),
    undoCount:key==='undoHistory'&&editor?undoDepth(editor.state):0,
    bulletStyle:bulletList ? editor.getAttributes('bulletList').bulletStyle || 'disc' : 'none',
    numberStyle:orderedList ? editor.getAttributes('orderedList').numberStyle || editor.getAttributes('orderedList').type || '1' : 'none',multilevelStyle,
    textScale:editor?.getAttributes('textStyle').textScale,textColor:editor?.getAttributes('textStyle').color,
    underlineStyle:key==='underlineStyles' && editor?.isActive('underline') ? editor.getAttributes('underline').style || 'single' : null,
    hasTextSelection:Boolean(['asianLayout','insertTable'].includes(key) && editor && !editor.state.selection.empty && editor.state.doc.textBetween(editor.state.selection.from,editor.state.selection.to,'').length),
    documentBullets,recentBullets:state.recentBullets || [],chartModel:editor?.state.selection.node?.attrs.chartModel,
    tableDesign:tableDesignSelection(editor),model3D:editor?.state.selection.node?.type.name==='wordModel3D'?editor.state.selection.node.attrs:null };
  /// 字体菜单的多个区段共享当前选区的字体信息。
  const fontContent=['fontFamilies','fontSizes'].includes(key) ? fontPickerMenu(key,{
    ...wordSelectionFont(editor),installedFonts:state.installedFonts,recentFonts:state.prefs.recentFonts,
  }) : null;
  /// 快速表格预览直接使用内置模板的文档节点。
  if (key==='quickTables') return quickTableMenu(editor.schema,state.quickTables);
  return fontContent ?? smartArtMenu(key,app) ?? menuContent(key,state,activeSection().layout,listState);
}

/**
 * @brief 在功能区控件或文档位置打开一级菜单。
 * @param {HTMLElement} anchor 菜单的无障碍锚点。
 * @param {string} key 菜单标识。
 * @param {string} [content] 替换默认内容的 HTML。
 * @param {DOMRect} [point] 覆盖控件坐标的文档位置。
 */
function showPopup(anchor, key, content, point) {
  if (lastPopup === key && popupAnchor === anchor && !popup.hidden) { hidePopup(); return; }
  closeSubmenus();
  /// 组合框下方按整个控件定位，分割按钮按其主按钮的左边缘定位。
  const groupAnchor=key==='editing'?anchor.closest('.r-group'):null;
  const rect = point || (groupAnchor || anchor.closest('.r-font-picker,.r-split,.word-table-style-strip,.word-model-views-strip,.word-style-set-strip') || anchor).getBoundingClientRect();
  const scrollsBelow = ['fontFamilies','fontSizes','size','margins','writingDirection'].includes(key);
  popupAnchor?.setAttribute('aria-expanded','false');
  popupAnchor?.removeAttribute('aria-controls');
  popupAnchor = anchor;
  anchor.setAttribute('aria-expanded','true');
  anchor.setAttribute('aria-controls',popup.id);
  lastPopup = key;
  popup.dataset.popup=key;
  popup.dataset.wordMenuInput='pointer';
  popup.style.setProperty('--word-popup-anchor-width',`${rect.width}px`);
  /// 地图元素沿用桌面 Word 的紧凑级联菜单尺寸。
  popup.classList.toggle('word-map-elements',key==='chartElements'&&editor?.state.selection.node?.attrs.chartModel?.type==='map');
  popup.innerHTML = content ?? popupContent(key);
  popup.hidden = false;
  paintIcons(popup);
  /// 字体和页面设置图库在控件下方滚动，完整容纳可显示的预设，保留功能区锚点。
  popup.style.maxHeight = scrollsBelow ? `${Math.max(80,innerHeight-rect.bottom-6)}px` : '';
  popup.scrollTop=0;
  /// 页面设置图库的外框与原生命令边缘之间留出逻辑像素内边距。
  const left=rect.left+(({margins:1.334,writingDirection:1.334,columns:8.667})[key]||0);
  popup.style.left = `${Math.max(4,Math.min(left,innerWidth-popup.offsetWidth-7))}px`;
  /// 样式与视图库从预览条顶端展开，保留同一左边缘。
  const below=['breaks','lineNumbers','hyphenation'].includes(key)?rect.bottom-.667:rect.bottom+1;
  const top=['tableStyles','wordStyleSets'].includes(key)||key==='modelViews'&&anchor.closest('.word-model-views-strip')?rect.top:below;
  popup.style.top = `${Math.max(4,Math.min(top,innerHeight-popup.offsetHeight-7))}px`;
  /// 搜索和字体组合框继续接收录入，其余菜单在鼠标展开后也可以直接使用方向键。
  const titleInput=key==='documentTitle'?$('#word-title-name',popup):null;
  if (titleInput) { titleInput.focus({preventScroll:true}); titleInput.select(); }
  else if (!['commands','fontFamilies','fontSizes'].includes(key)) popup.focus({preventScroll:true});
}

/**
 * @brief 收起指定级别及更深的弹出菜单。
 * @param {number} [depth=0] 首个需要收起的级别。
 */
function closeSubmenus(depth=0) {
  /// 取消延迟展开任务并还原各菜单行的无障碍状态。
  clearTimeout(submenuTimer);
  for (const {panel,item} of submenuPanels.splice(depth).reverse()) {
    item.setAttribute('aria-expanded','false');
    item.removeAttribute('aria-controls');
    panel.remove();
  }
}

/**
 * @brief 获取当前面板打开子菜单时对应的层级。
 * @param {HTMLElement} panel 根菜单或已有子菜单。
 * @returns {number} 该面板的子菜单位置。
 */
function submenuDepth(panel) {
  /// 根菜单从第一层开始，子菜单沿当前打开的面板路径查找。
  return panel===popup?0:submenuPanels.findIndex(entry=>entry.panel===panel)+1;
}

/**
 * @brief 将子菜单定位在当前菜单条目的一侧。
 * @param {HTMLElement} item 包含子菜单命令的条目。
 * @returns {HTMLElement} 可供鼠标或键盘操作的子菜单。
 */
function showSubmenu(item) {
  /// 按来源面板确定层级，保留仍可操作的父菜单。
  clearTimeout(submenuTimer);
  const parent=item.closest('.popup');
  const depth=submenuDepth(parent);
  if (submenuPanels[depth]?.item===item) return submenuPanels[depth].panel;
  closeSubmenus(depth);
  const panel=document.createElement('div');
  panel.className='popup popup-flyout';
  panel.id=`popup-flyout-${depth+1}`;
  panel.tabIndex=-1;
  panel.dataset.popup=item.dataset.menu;
  panel.dataset.wordMenuInput='pointer';
  panel.innerHTML=popupContent(item.dataset.menu);
  submenuPanels.push({panel,item});
  parent.after(panel);
  paintIcons(panel);
  item.setAttribute('aria-expanded','true');
  item.setAttribute('aria-controls',panel.id);
  /// 右侧空间不足时将子菜单放在父菜单左边。
  const row=item.getBoundingClientRect(), bounds=parent.getBoundingClientRect();
  const left=bounds.right-2+panel.offsetWidth<=innerWidth-4 ? bounds.right-2 : bounds.left-panel.offsetWidth+2;
  panel.style.left=`${Math.max(4,left)}px`;
  panel.style.top=`${Math.max(4,Math.min(row.top-2,innerHeight-panel.offsetHeight-5))}px`;
  return panel;
}

/**
 * @brief 提交编辑控件里输入的字体或字号。
 * @param {HTMLInputElement} input 功能区字体输入框。
 */
function commitRibbonFont(input) {
  /// 无效输入恢复为当前选择的格式，避免提交两次或改变原文档。
  const value = input.value.trim();
  const size = input.dataset.change === 'fontSize';
  const parsed = size ? fontSizePoints(value) : value;
  const previous = input.dataset.originalValue;
  if (styleProtection()?.stylesOnly||!parsed || /[;{}\r\n]/.test(value) || value === previous) {
    input.value = previous;
    return;
  }
  input.dataset.originalValue=String(parsed);
  input.value=String(parsed);
  void dispatch(size ? 'setFontSize' : 'setFont',String(parsed));
}

/**
 * @brief 处理可编辑字体列表的键盘选择和提交。
 * @param {KeyboardEvent} event 功能区或弹出列表收到的按键。
 * @returns {boolean} 按键是否由字体组合框处理。
 */
function handleRibbonFontKey(event) {
  /// 打开状态下使用上下键在列表选项间移动，并支持回车和退出。
  const input=event.target.closest('input[data-font-picker]');
  const open=!popup.hidden && ['fontFamilies','fontSizes'].includes(lastPopup);
  const options=open ? $$('[role="option"]',popup) : [];
  const index=options.indexOf(event.target);
  if (open && ['ArrowDown','ArrowUp'].includes(event.key) && options.length) {
    const next=index<0 ? Math.max(0,options.findIndex(item=>item.getAttribute('aria-selected')==='true')) :
      clamp(index+(event.key==='ArrowDown'?1:-1),0,options.length-1);
    focusWordMenuChoice(options[next]);
    return true;
  }
  if (open && event.key==='Escape') {
    const control=popupAnchor?.closest('.r-font-picker')?.querySelector('input');
    hidePopup();
    control?.focus();
    return true;
  }
  if (!input) return false;
  /// 通过鼠标打开其他菜单时组合框可保留焦点，Escape 由当前菜单处理。
  if (event.key==='Escape'&&!popup.hidden) return false;
  /// 输入时的退出仅撤回本次输入，Alt+下方向键按组合框方式展开列表。
  if (event.key==='ArrowDown' && event.altKey) {
    menuAt(input.dataset.fontPicker,input.nextElementSibling);
    return true;
  }
  if (event.key==='Enter' || event.key==='Escape') {
    if (event.key==='Enter') commitRibbonFont(input);
    else input.value=input.dataset.originalValue;
    editor?.commands.focus();
    return true;
  }
  return false;
}

/**
 * @brief 按点击位置选择展开主菜单或级联菜单。
 * @param {string} key 菜单标识。
 * @param {HTMLElement} target 触发按钮。
 */
function menuAt(key,target) {
  /// 菜单内部的按钮展开下一层，功能区按钮打开主菜单。
  if (target.closest('.popup')) return showSubmenu(target);
  showPopup(target,key);
  return popup;
}

/**
 * @brief 显示菜单项对应的临时预览及表格选择范围。
 * @param {HTMLElement|null} choice 当前悬停或键盘定位的控件。
 * @param {HTMLElement} panel 当前菜单面板。
 */
function previewWordMenuChoice(choice,panel) {
  /// 禁用按钮和退出位置只恢复预览，表格网格始终反映实际定位的列与行。
  if (state.prefs.livePreview!==false) previewRibbonCommand(editor,choice?.disabled?null:choice);
  const grid=$('.table-grid',panel);
  if (!grid) return;
  const cell=choice?.closest('.table-grid button');
  $('#table-grid-label',panel).textContent=cell?`${cell.dataset.col} × ${cell.dataset.row} 表格`:'插入表格';
  for (const item of $$('button',grid)) item.classList.toggle('grid-selected',Boolean(cell)&&
    Number(item.dataset.col)<=Number(cell.dataset.col)&&Number(item.dataset.row)<=Number(cell.dataset.row));
}

/**
 * @brief 按键盘导航结果聚焦可执行的菜单项，并显示相同的状态预览。
 * @param {HTMLElement|undefined} choice 本次定位的命令。
 */
function focusWordMenuChoice(choice) {
  if (!choice) return;
  /// 保留属于当前条目的级联分支，移动到相邻命令时清理旧分支。
  const panel=choice.closest('.popup');
  const depth=submenuDepth(panel);
  if (submenuPanels[depth]?.item!==choice) closeSubmenus(depth);
  panel.dataset.wordMenuInput='keyboard';
  choice.focus({preventScroll:true});
  choice.scrollIntoView({block:'nearest',inline:'nearest'});
  previewWordMenuChoice(choice,panel);
}

/**
 * @brief 响应菜单打开、助记键、导航、级联进入和逐层退出。
 * @param {KeyboardEvent} event 文档窗口接收的键盘事件。
 * @returns {boolean} 是否已接管此次键盘操作。
 */
function handleWordMenuKey(event) {
  const {key,target}=event;
  /// 独立 Alt 先退出当前下拉，保持下一次 Alt 能进入功能区键提示。
  if (key==='Alt'&&!popup.hidden&&!event.ctrlKey&&!event.metaKey&&!event.shiftKey) {
    hidePopup(true);
    keyTips.clear();
    return true;
  }
  if (event.ctrlKey||event.metaKey||event.altKey) return false;
  if (popup.hidden) {
    /// 方向键可直接展开聚焦的下拉按钮，首尾项分别对应下键和上键。
    const trigger=target.closest('button[data-menu]:not(:disabled)');
    if (!trigger||!['ArrowDown','ArrowUp'].includes(key)) return false;
    const panel=menuAt(trigger.dataset.menu,trigger);
    focusWordMenuChoice(wordMenuNext(panel,panel,key));
    return true;
  }
  /// 鼠标打开级联后使用最深层面板，显式聚焦触发按钮时仍可退出整棵菜单。
  const activePanel=target===popup?(submenuPanels.at(-1)?.panel||popup):target.closest('.popup')||popup;
  const branch=submenuPanels.findIndex(entry=>entry.panel===activePanel);
  if (key==='Escape') {
    if (branch<0) hidePopup(true);
    else {
      const item=submenuPanels[branch].item;
      closeSubmenus(branch);
      focusWordMenuChoice(item);
    }
    return true;
  }
  /// 保留文本框和选择框的原生键盘输入，只在命令列表中解释助记键。
  if (target.matches('input,textarea,select')) return false;
  if (/^[a-z]$/i.test(key)) {
    const choice=wordMenuChoices(activePanel).find(item=>item.dataset.wordMenuKey===key.toLowerCase());
    if (!choice) return false;
    choice.click();
    return true;
  }
  if (key==='Tab') activePanel.dataset.wordMenuInput='keyboard';
  const child=target.closest('button[data-menu]:not(:disabled)');
  if (key==='ArrowRight'&&child&&activePanel.contains(child)) {
    focusWordMenuChoice(wordMenuChoices(showSubmenu(child))[0]);
    return true;
  }
  const next=wordMenuNext(activePanel,target,key);
  if (next) { focusWordMenuChoice(next); return true; }
  if (key==='ArrowLeft'&&branch>=0) {
    const parent=submenuPanels[branch].item;
    closeSubmenus(branch);
    focusWordMenuChoice(parent);
    return true;
  }
  return false;
}

const app = {
  state, get editor() { return editor; }, desktop, notify, report, isEditable, markDirty, syncRibbon, renderShell, updatePane, openPane,
  setPreference,setLayout,currentLayout,sectionCount:()=>activeSection().count,setMode,setZoom,persistPreferences,returnEditor,goBackstage,findPane,jump,fileTask,saveDocument,
  discardOrSave, updateDocument, openNewDocument, openRecord, previewDialog,selectRibbonTab,
  decodeRecord, insertStoryPicture, schedulePagination,
  dispatch: (action, arg, target) => dispatch(action, arg, target),
  pageAt: position=>{
    const block=editor.view.nodeDOM(position);
    const sheet=$('#sheet-wrap');
    const pages = canvasPageCounts.get(activeCanvas);
    if (!block?.getBoundingClientRect || !pages) return null;
    return Math.min(pages,Math.max(1,1+Math.floor((block.getBoundingClientRect().top-sheet.getBoundingClientRect().top)/getPageHeight())));
  },
};
const editorActions=createActions(app);
const oleTools=createOleTools({app,flush:()=>documentSync.flush()});

/**
 * @brief 保存单独的颜色或字体方案，并将其应用于当前文档。
 * @param {string} kind 方案类别。
 */
async function editThemeScheme(kind) {
  /// 从当前文档和本机库取出默认值，对话框确认后再修改状态。
  const current=state.document;
  if (!isEditable()) return;
  const colors=kind==='themeColors';
  const key=colors?'wordThemeColors':'wordThemeFonts';
  const stored=state.prefs[key]||[];
  const labels=new Set(stored.map(scheme=>scheme?.name));
  let index=1;
  while (labels.has('自定义 '+index)) index++;
  const name='自定义 '+index;
  const answer=colors?await wordDialogs.showWordThemeColors(current.layout,name):
    await wordDialogs.showWordThemeFonts(current.layout,name,state.installedFonts||[]);
  if (!answer||current!==state.document||!isEditable()) return;
  const scheme=normalizeWordThemeScheme(answer,kind);
  if (!scheme) return notify('请输入有效的主题名称和设置。');
  /// 同名方案保留新设置，文档存有独立副本以便在其他电脑打开。
  state.prefs[key]=[scheme,...stored.filter(entry=>entry?.name.toLocaleLowerCase()!==scheme.name.toLocaleLowerCase())].slice(0,24);
  persistPreferences();
  setLayout({[kind]:'',[key]:scheme,applyTo:'document'});
}

/**
 * @brief 读取文档当前应用的样式保护。
 * @returns {object|undefined} 限制直接格式和设计更改的选项。
 */
function styleProtection() {
  /// 所有视图读取同一份文档级设置，使撤消和切换文档即时生效。
  return state.document.layout.styleManagement?.protection;
}

/** @brief 列出可为当前选区直接改变文字、段落和列表格式的命令。 */
const directWordFormatting=new Set([
  'mark','underlineStyle','underlineColor','textEffect','align','listDepth','bulletList','orderedList','bulletStyle','numberingStyle',
  'defineBullet','defineNumbering','setNumberingValue','listLevel','multilevelStyle','defineMultilevel','applyBulletRecord',
  'setFont','setFontSize','growFont','shrinkFont','fontDialog','paragraphDialog','paragraphValue','clearFormat','formatPainter',
  'fontColor','highlight','shade','shadeText','paragraphBorder','paragraphBorderDialog','characterBorder','characterScale','twoLines',
  'fitText','mergeCharacters','verticalMix','textDirection','textDirectionDialog','indent','paragraphSpacing','newQuickStyle',
]);

/**
 * @brief 根据保护选项拦截指定的格式或设计操作。
 * @param {string} action 需要执行的命令。
 * @param {string} [value] 命令的选项。
 * @returns {boolean} 当前文档是否限制该命令。
 */
function wordStyleCommandRestricted(action,value) {
  /// 样式、主题和样式集使用各自的开关，普通内容编辑保持可用。
  const protection=styleProtection();
  if (!protection) return false;
  const designKey=action==='designPreset'?String(value).split(',')[0]:null;
  if (protection.lockTheme&&(designKey?.startsWith('theme')||['browseTheme','resetTheme','customThemeColors','customThemeFonts'].includes(action))) return true;
  if (protection.lockStyleSet&&(designKey==='wordStyleSet'||action==='resetStyleSet')) return true;
  return protection.stylesOnly&&(directWordFormatting.has(action)||(action==='customColor'&&directWordFormatting.has(value)));
}

/**
 * @brief 根据文档格式保护决定是否粘贴原有格式。
 * @param {string} [action] 剪贴板按钮提交的粘贴方式。
 * @returns {boolean} 粘贴内容是否应去掉源格式。
 */
function useWordPlainPaste(action='paste') {
  /// 直接格式受限时也检测显式的保留源格式命令。
  const protection=styleProtection();
  return (action==='paste'&&state.prefs.pastePlain)||Boolean(protection?.stylesOnly&&!protection.allowAutoFormat);
}

/**
 * @brief 从设计或样式窗格进入管理样式，并提交同一轮设置。
 * @param {string} initial 首次显示的管理页签。
 * @returns {Promise<void>} 设置应用到当前文档后的结果。
 */
async function manageWordStyles(initial) {
  /// 保存样式部件和当前文档的标识，避免向其他窗口提交草稿。
  const current=state.document;
  if (!isEditable()) return;
  const {layout,nativeStyles,nativeTheme}=current;
  const [,after,line,before]=wordDesignSpacing(layout)||['默认',8,1.16,0];
  const values=await wordDialogs.showWordStyleDefaults(layout,[before||0,after,line],state.installedFonts||[],{
    source:nativeStyles,usedStyles:wordUsedStyles(editor.state.doc),initial,
    exportStyles:styleManagement=>fileTask(async()=>{
      /// 打包独立样式模板，文件对话框用本机路径保存草稿。
      const template=makeDocument(current.title,[paragraph()],{...layout,styleManagement});
      const bytes=writeStyleSetFile(writeDocx({...template,nativeStyles,nativeTheme}));
      if (await desktop.saveDesignFile('styleSet',current.title,bytes)) notify('已保存样式集。');
    }),
  });
  if (!values||current!==state.document||!isEditable()) return;
  const patch={};
  if (values.defaultsChanged) Object.assign(patch,{paragraphSpacing:'custom',customSpacing:values.spacing,defaultTextFormat:values.text});
  if (values.styleManagement) patch.styleManagement=values.styleManagement;
  if (!Object.keys(patch).length) return;
  /// 全部页签组成一项可撤消的排版操作，模板选项另存新文档的初始值。
  setLayout({...patch,applyTo:'document'});
  if (values.scope==='template') {
    state.defaultLayout={...state.defaultLayout,...patch};
    persistPreferences();
  }
  updatePane();
}

const commands = {
  aiToggle: () => aiWorkspace.toggleSidebar(),
  aiInlineEdit: () => aiWorkspace.openInlineBar(),
  aiSettings: () => aiWorkspace.openSettingsDialog(),
  /**
   * @brief 应用文档级设计图库方案并同步功能区。
   * @param {string} value 以逗号分隔的方案类别和标识。
   */
  designPreset: value=>{
    /// 设计属性对文档所有节生效，保留既有版式及控件状态。
    const [key,selected]=value.split(',');
    if (!['theme','themeColors','themeFonts','themeEffects','wordStyleSet','paragraphSpacing'].includes(key) || !isEditable()) return;
    let changes={ [key]:selected };
    if (key==='theme') changes={...changes,customTheme:null,themeColors:'',themeFonts:'',themeEffects:'',wordThemeColors:null,wordThemeFonts:null};
    if (key==='themeColors'||key==='themeFonts') {
      /// 内置方案和本机保存的自定义方案通过同一个图库命令应用。
      const field=key==='themeColors'?'wordThemeColors':'wordThemeFonts';
      const local=selected.startsWith('custom:');
      const scheme=local?normalizeWordThemeScheme(state.prefs[field]?.[Number(selected.slice(7))],key):null;
      if (local&&!scheme) return;
      changes={[key]:local?'':selected,[field]:scheme};
    }
    setLayout({...changes,applyTo:'document'});
    syncRibbon();
  },
  /** @brief 自定义颜色和字体由独立的本机主题库保存。 */
  customThemeColors:()=>editThemeScheme('themeColors'),
  customThemeFonts:()=>editThemeScheme('themeFonts'),
  /** @brief 逐个滚动样式集胶片条。 */
  scrollDesignStyles: direction=>{
    /// 平移一个预览位置并保留当前文档的样式集选择。
    $('[data-word-style-strip]',ribbon)?.scrollBy({left:Number(direction)*74});
  },
  /** @brief 恢复新文档所使用的主题及其设计方案。 */
  resetTheme:()=>{
    /// 将主题和个别覆盖属性一起恢复。
    const {theme='office',customTheme=null,themeColors='',themeFonts='',themeEffects='',wordThemeColors=null,wordThemeFonts=null}=state.defaultLayout;
    setLayout({theme,customTheme,themeColors,themeFonts,themeEffects,wordThemeColors,wordThemeFonts,applyTo:'document'});
  },
  /** @brief 恢复默认的文档样式集。 */
  resetStyleSet:()=>commands.designPreset('wordStyleSet,'+(state.defaultLayout.wordStyleSet||'word2023')),
  /** @brief 切换对象移动期间显示的对齐参考线。 */
  drawingGuides:()=>{
    /// 采用当前文档的配置，独立切换参考线可见状态。
    const grid=drawingGridSettings(state.document.layout.drawingGrid||state.prefs.drawingGrid);
    setLayout({drawingGrid:{...grid,guides:!grid.guides},applyTo:'document'});
  },
  /** @brief 打开对象网格设置，确认时更新页面和用户选定的默认值。 */
  drawingGrid:async()=>{
    /// 弹窗期间保持原文档作为唯一的应用目标。
    const document=state.document;
    const choice=await wordDialogs.showDrawingGridDialog(document.layout.drawingGrid||state.prefs.drawingGrid,state.prefs.grid,activeSection().layout);
    if (!choice || document!==state.document || !isEditable()) return;
    setLayout({drawingGrid:choice.settings,applyTo:'document'});
    if (choice.setDefault) state.prefs.drawingGrid=choice.settings;
    setPreference('grid',choice.visible);
  },
  /** @brief 打开本机 THMX 文件并应用到整个文档。 */
  browseTheme:()=>fileTask(async()=>{
    /// 完成读取后保持当前的编辑上下文，并应用独立的主题定义。
    const current=state.document;
    const bytes=await desktop.pickDesignTheme();
    if (!bytes||current!==state.document||!isEditable()) return;
    const customTheme=readThemeFile(bytes);
    setLayout({theme:'custom',customTheme,themeColors:'',themeFonts:'',themeEffects:'',wordThemeColors:null,wordThemeFonts:null,applyTo:'document'});
  }),
  /** @brief 保存 Word 可读取的主题部件。 */
  saveTheme:()=>fileTask(async()=>{
    /// 主题源自当前文档，保存位置由本地对话框选择。
    if (await desktop.saveDesignFile('theme',state.document.title,writeThemeFile(state.document))) notify('已保存当前主题。');
  }),
  /** @brief 将当前样式写入独立的空白 Word 模板。 */
  saveStyleSet:()=>fileTask(async()=>{
    /// 使用样式和主题定义生成模板，保留正文文件的内容。
    const current=state.document;
    const template=makeDocument(current.title,[paragraph()],current.layout);
    const bytes=writeStyleSetFile(writeDocx({...template,nativeStyles:current.nativeStyles,nativeTheme:current.nativeTheme}));
    if (await desktop.saveDesignFile('styleSet',current.title,bytes)) notify('已保存样式集。');
  }),
  /** @brief 设计菜单打开管理样式的文档默认值页签。 */
  customDocumentSpacing:()=>manageWordStyles('styleDefaults'),
  /** @brief 样式窗格打开管理样式的编辑页签。 */
  manageStyles:()=>manageWordStyles('styleEdit'),
  ...editorActions,
  customColor:async key=>{
    if (!['tableShade','pictureBorder'].includes(key)) return editorActions.customColor(key);
    const value=await prompt('其他颜色','颜色','#4472c4',{type:'color'});
    if (value) await editorActions[key](value);
  },
  macroRecord:macroTools.record,macroStop:macroTools.stop,macroPause:macroTools.pause,macroList:macroTools.list,macroRun:macroTools.run,
  macroVisualBasic:macroTools.visualBasic,
  insertOleWorksheet:()=>fileTask(oleTools.insert),
  editOleObject:id=>fileTask(()=>oleTools.edit(id)),
  screenImage:insertScreenshot,insertFileText,
  insertIcons:async()=>{if(!isEditable())return;const attrs=await chooseDocumentIcon();if(attrs&&isEditable())editor.chain().focus().insertContent({type:'image',attrs}).run();},
  tab: selectRibbonTab,
  openBackstage: goBackstage, returnEditor: () => returnEditor(),
  new: index => fileTask(() => newDocument(Number(index)||0)),
  newFromSystemTemplate: tplId => fileTask(async () => {
    const tpl = (state.systemTemplates || []).find(t => t.id === tplId);
    if (!tpl) { notify('未找到该系统模版'); return; }
    const nextDoc = createDocumentFromSystemTemplate(tpl, `文档${await desktop.documentNumber()}`);
    await openNewDocument(nextDoc);
    aiWorkspace.activateSystemTemplate?.(tpl.id);
    notify(`已基于系统模版「${tpl.name}」新建文档，AI 助手已自动关联该模版规范。`);
  }),
  openTemplateTrainer: () => {
    aiWorkspace.openTemplateTrainer?.();
  },
  renameSystemTemplate: async tplId => {
    const tpl = (state.systemTemplates || []).find(t => t.id === tplId);
    if (!tpl) return;
    const nextName = await prompt('重命名系统模版', '模版名称', tpl.name, { required: true });
    if (!nextName || !nextName.trim() || nextName.trim() === tpl.name) return;
    if (desktop.renameSystemTemplate) {
      state.systemTemplates = await desktop.renameSystemTemplate(tpl.id, nextName.trim(), tpl.description);
    } else {
      state.systemTemplates = (state.systemTemplates || []).map(t => t.id === tpl.id ? { ...t, name: nextName.trim() } : t);
    }
    aiWorkspace.syncSystemTemplates?.();
    renderShell();
    notify(`已将系统模版重命名为「${nextName.trim()}」。`);
  },
  deleteSystemTemplate: async tplId => {
    const tpl = (state.systemTemplates || []).find(t => t.id === tplId);
    if (!tpl) return;
    const ok = desktop.confirm ? await desktop.confirm(`确定要从系统模版库中删除「${tpl.name}」吗？`) : true;
    if (!ok) return;
    if (desktop.deleteSystemTemplate) {
      state.systemTemplates = await desktop.deleteSystemTemplate(tpl.id);
    } else {
      state.systemTemplates = (state.systemTemplates || []).filter(t => t.id !== tpl.id);
    }
    aiWorkspace.syncSystemTemplates?.();
    renderShell();
    notify(`已删除系统模版「${tpl.name}」。`);
  },
  open: directory => fileTask(() => openChosen(() => desktop.open(directory))),
  openFromShortcut: () => state.prefs.skipBackstage ? commands.open() : goBackstage('open'),
  /// 未保存的文档根据用户设置选择“另存为”页面或系统保存对话框。
  saveFromShortcut: () => !state.document.path && !state.prefs.skipBackstage ? goBackstage('saveAs') : commands.save(),
  openRecent: path => fileTask(() => openChosen(() => desktop.openRecent(path))),
  closeDocument: async () => {
    if (busy) return;
    await documentSync.flush();
    if (await desktop.closeDocumentWindow()) return;
    await fileTask(async () => {
      if (!await discardOrSave()) return;
      state.open = false;
      state.focus = false;
      state.document.dirty = false;
      await persistRecovery();
      await documentSync.detach();
      goBackstage();
    });
  },
  newWindow: () => fileTask(async () => { await documentSync.flush(); return desktop.duplicateView(); }),
  switchWindow: id => desktop.activateWindow(id),
  arrangeAll: () => desktop.arrangeWindows(),
  toggleSplit: () => setSplit(!state.split),
  sideBySide: async () => {
    if (state.comparison.paired) { await desktop.compareWindows(); return; }
    const views = state.windows.filter(item=>item.id!==state.windowId);
    const selected = views.length===1 ? views[0].id : await prompt('并排比较','选择要并排查看的文档',views[0]?.id,{ options:views.map(view=>[String(view.id),view.title]) });
    if (selected) await desktop.compareWindows(selected);
  },
  syncScroll: () => desktop.syncScroll(),
  resetComparison: () => desktop.resetComparison(),
  recentFilter: filter => { state.recentFilter=filter; renderRecent(state,backstage); },
  pin: async path => { state.recent=await desktop.pin(path); renderRecent(state,backstage); },
  restore: () => fileTask(async () => {
    if (!state.recovery) return;
    const draft = state.recovery;
    const draftId = state.recoveryId;
    await openNewDocument({ ...draft,path:null,dirty:true });
    if (draftId) await desktop.resolvedDraft(draftId);
    state.recovery = null;
    notify('已恢复未保存的文档。');
  }),
  save: () => fileTask(() => saveDocument()),
  saveAs: () => fileTask(() => saveDocument({ force:true })),
  saveFromBackstage: directory => fileTask(() => saveDocument({ force:true,title:$('#save-name').value.trim() || state.document.title,format:$('#save-format').value,directory })),
  /** @brief 从标题栏或文件信息页重命名当前文档。 */
  rename: proposed => fileTask(async () => {
    if (!state.open) return;
    const value=typeof proposed==='string'?proposed:await prompt('重命名文档','名称',state.document.title,{required:true});
    if (value?.trim() && value.trim() !== state.document.title) {
      await documentSync.flush();
      const current = state.document;
      const renamed = current.path && await desktop.rename(value.trim());
      if (renamed) {
        current.title = renamed.name.replace(/\.[^.]+$/,'');
        current.path = renamed.path;
        documentSync.changed();
        await documentSync.flush();
      } else {
        current.title = value.trim();
        markDirty();
      }
      renderShell();
    }
  }),
  account: () => goBackstage('account'),
  setUiLanguage: code => {
    hidePopup();
    const targetPref = code || 'zh-CN';
    state.prefs.uiLanguage = targetPref;
    setUiLanguage(targetPref);
    renderShell();
    syncWindowTitle();
    localizeDomSubtree();
    persistPreferences();
  },
  options: async category => {
    /// 仅在确认时应用设置，关闭选项后返回当前文档。
    const next = await showOptions(state,category,desktop.chooseFolder,
      ()=>showTrustCenter(desktop,state).catch(report),()=>desktop.openLink('https://www.microsoft.com/trust-center').catch(report),
      value=>desktop.exportUiPreferences(value).catch(report));
    if (next) {
      const uiLangChanged = next.uiLanguage && next.uiLanguage !== state.prefs.uiLanguage;
      state.prefs=next; state.defaultLayout=next.defaultLayout||state.defaultLayout; state.collapsed=Boolean(next.collapsed);
      if (uiLangChanged) setUiLanguage(next.uiLanguage);
      /// 按修改后的恢复周期刷新计划，关闭恢复时清理当前副本。
      clearTimeout(recoveryTimer);
      recoveryTimer=null;
      if (next.autoRecover===false) void persistRecovery();
      else scheduleRecovery();
      persistPreferences();
    }
    if (state.open) returnEditor();
    else if (next) renderShell();
  },
  /** @brief 从开发工具功能区直接打开宏设置。 */
  macroSecurity: () => showTrustCenter(desktop,state,'macros').catch(report),
  /** @brief 将受保护的只读视图切换为当前工作文档编辑视图。 */
  enableEditing: () => fileTask(async()=>{
    /// 主进程复核原文件及策略后再同步本工作文档的编辑状态。
    const current=state.document;
    if (!current.protection||current.protection.locked) return false;
    await documentSync.flush();
    if (!await desktop.enableTrustEditing()||state.document!==current) return false;
    current.protection=null;
    state.protectedView=false;
    documentSync.changed();
    await documentSync.flush();
    setMode('print');
    return true;
  }),
  exportPdf: () => fileTask(async () => {
    if (!await confirmTrustMarkup('发布',state.document)) return false;
    const useOriginal=state.mode==='native' && Boolean(nativeLayoutView);
    const {html,css}=useOriginal?{html:'',css:''}:previewPayload();
    if (await desktop.pdf(state.document.title,html,css,state.prefs.printBackground,useOriginal)) notify('已发布为 PDF。');
  }),
  /** @brief 在本机 Word 的版式引擎中发布当前文档的 XPS。 */
  exportXps: () => fileTask(async () => {
    /// 发布副本使用独立路径和原生字体排版，不改变编辑文档的名称。
    if (await saveDocument({format:'xps',force:true,update:false,quiet:true})) notify('已发布为 XPS。');
  }),
  print: () => fileTask(async () => {
    if (!await confirmTrustMarkup('打印',state.document)) return false;
    const options = fileScreens.readPrintOptions(backstage);
    const {html,css,pageSize}=await printerPayload(true);
    await desktop.print(html,css,{...options,pageSize,printBackground:state.prefs.printBackground});
  }),
  /** @brief 将当前文档发送到系统默认打印机。 */
  quickPrintDirect:()=>fileTask(async()=>{
    /// 使用同一份打印版式和批注提示，默认打印参数交给 Windows。
    if (!state.open||!await confirmTrustMarkup('打印',state.document)) return;
    const {html,css,pageSize}=await printerPayload(true);
    await desktop.print(html,css,{pageSize,printBackground:state.prefs.printBackground,quick:true});
  }),
  printerProperties: () => desktop.printerProperties($('#print-device')?.value),
  printPreview: () => previewDialog(),
  /** @brief 同时显示两页内容，保留编辑和翻页功能。 */
  multiplePages: () => applyZoomChoice('multiple',2),
  copyPath: () => state.document.path || state.document.source ? desktop.copyText(state.document.path || state.document.source).then(() => notify('已复制文件位置。')) : notify('保存文档后可复制文件位置。'),
  collapseRibbon: () => { setRibbonCollapsed(!state.collapsed); keyTips.sync(); },
  /** @brief 选择完整功能区或仅选项卡。 */
  ribbonVisibility:value=>{
    /// 与键盘折叠命令共用当前窗口的功能区状态。
    setRibbonCollapsed(value==='tabs'); keyTips.sync();
  },
  undo: () => { if (isEditable()) editor.chain().focus().undo().run(); },
  /** @brief 撤消所选数量的历史操作。 */
  undoSteps:value=>{
    /// 按活动文档的实际历史深度裁剪请求，依次恢复文档状态。
    if (!isEditable()) return;
    const count=Math.min(Number(value)||0,undoDepth(editor.state),20);
    for (let index=0;index<count;index++) if (!editor.commands.undo()) break;
    editor.commands.focus();
  },
  redo: () => { if (isEditable()) editor.chain().focus().redo().run(); },
  clipboard:async action=>{
    if (action!=='copy'&&!isEditable()) return;
    if (['paste','pasteSource'].includes(action)&&useWordPlainPaste(action)) return commands.pasteText();
    editor.commands.focus();
    await desktop.clipboard(action==='pasteSource'?'paste':action);
  },
  pasteSpecial:async()=>{
    if (!isEditable()) return;
    const selected=await dialog('选择性粘贴',field('形式(A)','format','native',{options:[['native','保留源格式'],['text','无格式文本']],rows:3}));
    if (!selected || !isEditable()) return;
    if (selected.format==='text') await dispatch('pasteText');
    else await dispatch('clipboard','pasteSource');
  },
  pasteSettings:async()=>{
    const selected=await dialog('剪切、复制和粘贴',field('默认粘贴方式','format',state.prefs.pastePlain?'text':'source',{
      options:[['source','保留源格式'],['text','仅保留文本']],
    }));
    if (selected) setPreference('pastePlain',selected.format==='text');
  },
  pasteText: async () => {
    if (!isEditable()) return;
    const text=await desktop.readText();
    if (text) editor.chain().focus().insertContent(text.split(/\r?\n/).map(line=>paragraph(line))).run();
  },
  selectAll: () => editor.chain().focus().selectAll().run(),
  /** @brief 切换正文中图形对象的选择模式。 */
  selectObjects:() => {
    /// 保留编辑器焦点，使下一次点击或 Escape 能完成对象选择。
    if (!isEditable()) return;
    state.selectingObjects=!state.selectingObjects;
    workspace.classList.toggle('selecting-objects',state.selectingObjects);
    editor.view.focus();
  },
  find: () => findPane(),
  findDialog: () => findDialog('find'),
  replaceDialog: () => findDialog('replace'),
  replace: () => findPane(true),
  navTab: tab => setNavigation(true,tab), closeNav: () => setNavigation(false),
  /** @brief 使用大纲版式并显示标题导航。 */
  outline: () => {
    /// 编辑器正文继续支持标题和段落的改变。
    setMode('outline');
    setNavigation(true,'headings');
  },
  navigation: () => setNavigation(!state.prefs.navigation),
  matchCase: () => { state.find.matchCase=!state.find.matchCase; refreshFind(); },
  nextMatch: () => jumpMatch(state.find.index+1), prevMatch: () => jumpMatch(state.find.index-1), pickMatch: jumpMatch,
  replaceCurrent: () => replaceFound(false), replaceAll: () => replaceFound(true),
  navigateTo: navigateToHeading,
  collapseHeading: value => {
    const pos=Number(value);
    if (outlineCollapsed.has(pos)) outlineCollapsed.delete(pos);
    else outlineCollapsed.add(pos);
    renderNavigation();
  },
  /** @brief 按当前的页面移动方向定位到指定页码。 */
  scrollPage: number=>{
    /// 原始版式、横向页面和纵向页面分别使用对应的坐标。
    if (state.mode==='native'&&nativeLayoutView) return nativeLayoutView.jump(Number(number));
    const offset=Number(number)-1;
    return activeCanvas.scrollTo(state.mode==='side'?{left:offset*sidePageWidth(),behavior:'auto'}:{top:offset*getPageHeight(),behavior:'auto'});
  },
  goto: () => findDialog('goto'),
  zoomIn: () => setZoom(state.prefs.zoom+10), zoomOut: () => setZoom(state.prefs.zoom-10),
  zoom100: () => setZoom(100),
  zoomDialog: async () => {
    /// 预设和自定义比例统一使用专用的缩放窗口。
    const value=await wordDialogs.showZoomDialog(state.prefs.zoom);
    if (value) applyZoomChoice(value.mode,Number(value.value));
  },
  pageWidth: () => applyZoomChoice('pageWidth'),
  onePage: () => applyZoomChoice('whole'),
  /** @brief 以横向页面移动打开当前文档。 */
  sidePages:() => applyZoomChoice('multiple',1),
  /** @brief 打开适合连续阅读的沉浸式正文。 */
  immersiveReader:() => {
    /// 保持当前文档及选区，使用专注阅读布局显示完整内容。
    state.focus=true;
    setMode('read');
  },
  vertical: () => setMode('print'), readMode: () => setMode('read'), printMode: () => setMode('print'), webMode: () => setMode('web'), draftMode: () => setMode('draft'),
  nativeLayout: showOriginalLayout,
  focus: () => { state.focus=!state.focus; renderShell(); },
  ruler: () => setPreference('ruler',!state.prefs.ruler), grid: () => setPreference('grid',!state.prefs.grid), marks: () => setPreference('marks',!state.prefs.marks),
  autosave: () => { setPreference('autosave',!state.prefs.autosave); if (state.prefs.autosave && state.document.dirty && state.document.path) void fileTask(() => saveDocument({ quiet:true })); },
  /** @brief 切换单个快速访问命令的可见性。 */
  quickSetting:key=>{
    /// 根据设置清单处理旧版本缺省值。
    const command=wordQuickAccessCommands.find(item=>item[0]===key);
    if (command) setPreference(key,!wordQuickAccessVisible(state.prefs,command));
  },
  /** @brief 在标题栏与功能区下方切换快速访问工具栏。 */
  quickPlacement:()=>setPreference('quickBelowRibbon',!state.prefs.quickBelowRibbon),
  /** @brief 设置快速访问工具栏整体显示状态。 */
  showQuickAccess:value=>setPreference('quickHidden',value==='hide'),
  /** @brief 在鼠标尺寸与触摸尺寸之间切换。 */
  touchMode:value=>setPreference('touchMode',value==='touch'),
  /** @brief 打开当前文档的系统文件位置。 */
  showFileLocation:()=>desktop.showFileLocation(),
  /** @brief 从当前文档的样式列表选择要应用的样式。 */
  applyStyles: async () => {
    /// 应用对话框与样式图库使用同一份文档样式。
    const {nativeStyles,layout}=state.document;
    const styles=(layout.styleManagement?wordStyleChoices(nativeStyles,layout.styleManagement,editor.state.doc,true):quickStyleChoices(nativeStyles,true))
      .filter(style=>!style.blocked).map(({key,label})=>[key,label]);
    const value=await prompt('应用样式','样式名(N):',activeQuickStyle(editor),{options:styles});
    if (value) commands.style(value);
  },
  header: () => beginStory('header'), footer: () => beginStory('footer'),
  endStory, storySection:goStorySection, storyVariant:key=>beginStory(state.headerStory.kind,key), storyOption:toggleStoryVariant, pageNumber:setStoryNumber,
  storyImage:()=>insertStoryPicture(),
  storyLogoAlign:pos=>adjustStoryLogo({ logoPosition: String(pos || 'left') }),
  storyLogoSize:delta=>adjustStoryLogo({ sizeDelta: Number(delta) || 0 }),
  storyDividerToggle:()=>adjustStoryLogo({ toggleDivider: true }),
  storyLogoRemove:()=>adjustStoryLogo({ clearLogo: true }),
  storyChapter:()=>{
    if (!state.headerStory) beginStory('header');
    if (!state.headerStory) return;
    const { kind, variant, section } = state.headerStory;
    const { layout } = sections()[section];
    const rich = extractStoryRichConfig(layout, kind, variant);
    patchStoryLayout(buildRichHeaderFooterPatch(layout, { kind, variant, includeChapter: !rich.includeChapter }));
  },
  storyInsertTitle:()=>{
    if (!state.headerStory) beginStory('header');
    if (!state.headerStory) return;
    const input = $('#story-text');
    const titleStr = state.document.title || '';
    if (!titleStr) return;
    input.setRangeText(titleStr, input.selectionStart, input.selectionEnd, 'end');
    setStoryValue(input.value);
    input.focus();
  },
  storyDate:()=>{ const input=$('#story-text'); input.setRangeText(new Date().toLocaleDateString('zh-CN'),input.selectionStart,input.selectionEnd,'end'); setStoryValue(input.value); input.focus(); },
  sectionBreak:insertSection,
  wordCount: wordStats, closePane: () => openPane(''), dismissDialog,
};

async function dispatch(action,arg,target) {
  /// 编辑命令和快捷方式经由同一检查，直接格式受限时保持当前选区。
  if (wordStyleCommandRestricted(action,arg)) {
    notify('此文档的格式设置受样式限制。');
    if (editor && !workspace.hidden && popup.hidden) syncRibbon();
    return;
  }
  try { await commands[action]?.(arg,target); } catch (error) { report(error); }
  if (action!=='tab' && action!=='collapseRibbon' && editor && !workspace.hidden && popup.hidden) syncRibbon();
}

/** @brief 提交标题菜单中的文件名称。 */
popup.addEventListener('submit',event=>{
  /// 读取已校验的单行名称，再交给既有文件事务。
  if (event.target.id!=='word-title-form') return;
  event.preventDefault();
  const name=event.target.elements.name.value.trim();
  if (!name) return;
  hidePopup();
  void dispatch('rename',name);
});

/**
 * @brief 将布局功能区的步进操作交给现有的段落输入处理。
 * @param {HTMLButtonElement} button 选中的增加或减少按钮。
 * @returns {void}
 */
function stepLayoutNumber(button) {
  /// 将任意已输入的值移动到相邻的合法步进点，保留当前测量单位。
  const input=button.closest('.r-number-value')?.querySelector('input');
  if (!input || input.disabled) return;
  if (!Number.isFinite(input.valueAsNumber)) input.value=input.defaultValue;
  if (button.dataset.layoutStep==='1') input.stepUp();
  else input.stepDown();
  input.dispatchEvent(new Event('change',{bubbles:true}));
}

document.addEventListener('click',event => {
  const storyOverlay = event.target.closest('.word-native-page-story');
  if (storyOverlay && state.open && !event.target.closest('#story-edit')) {
    const kind = storyOverlay.dataset.storyKind === 'footer' ? 'footer' : 'header';
    const variant = storyOverlay.dataset.storyVariant || 'default';
    const section = Number.parseInt(storyOverlay.dataset.storySection || '0', 10);
    const pageNum = Number.parseInt(storyOverlay.dataset.storyPage || '1', 10);
    const clickedTd = event.target.closest('td');
    const tr = clickedTd?.parentElement;
    const focusRight = Boolean(tr && tr.cells?.length > 1 && clickedTd === tr.cells[tr.cells.length - 1]);
    beginStory(kind, variant, {
      section: Number.isFinite(section) ? section : 0,
      page: Number.isFinite(pageNum) && pageNum >= 1 ? pageNum : 1,
      focusRight,
    });
    return;
  }
  const target = event.target.closest('button,[data-action]');
  const footnoteEl = event.target.closest('[data-footnote]');
  if (footnoteEl && !target) {
    const noteId = footnoteEl.dataset.footnote;
    state.comment = noteId;
    openPane('notes');
    if (footnoteEl.classList.contains('word-page-note-item') && event.detail >= 2 && isEditable()) {
      void dispatch('editNote', noteId);
    }
  }
  if (!target || target.disabled) { if (!event.target.closest('.popup,.title-search')) hidePopup(); return; }
  /// 上下步进沿用数字输入的换算规则和撤消事务。
  if (target.hasAttribute('data-layout-step')) {
    hidePopup();
    stepLayoutNumber(target);
    return;
  }
  if (target.dataset.menu) {
    const panel=menuAt(target.dataset.menu,target);
    /// 键盘触发时将焦点移动到菜单内的第一个命令。
    if (event.detail===0&&!panel.hidden&&!target.closest('.r-font-picker,#doc-title')) focusWordMenuChoice(wordMenuChoices(panel)[0]);
    return;
  }
  if (target.dataset.action) {
    hidePopup();
    if (miniToolbar.contains(target)) hideMiniToolbar();
    void dispatch(target.dataset.action,target.dataset.arg,target);
  }
});

document.addEventListener('mousedown',event=>selectObjectOnCanvas(app,event),true);
document.addEventListener('mousedown',event => {
  keyTips.clear();
  if (event.target.closest('.ribbon button,.word-mini-toolbar button,.popup button,.status-bar button,.tab-strip button,.quick-access button')) event.preventDefault();
});

/// 浮动工具栏由文字选择触发，点击其他区域时释放其占用空间。
document.addEventListener('pointerdown',event=>{
  if (!miniToolbar.contains(event.target) && !event.target.closest('.popup')) hideMiniToolbar();
  /// 离开菜单时先清除预览，再让正文或其它界面处理本次按下。
  if (!popup.hidden&&!event.target.closest('.popup,.title-search,button[data-menu]')) hidePopup();
},true);
document.addEventListener('pointerup',event=>{
  if (event.target.closest('.tiptap')) requestAnimationFrame(()=>showMiniToolbar(event));
});
bindRibbonTips(()=>state.prefs.screenTips);

/** @brief 焦点转到另一控件时收起当前下拉分支。 */
document.addEventListener('focusin',event=>{
  if (popup.hidden||event.target.closest('.popup,.title-search')) return;
  /// 正常切回组合框及其展开键时保留同一个列表。
  const anchor=popupAnchor?.closest('.r-font-picker')||popupAnchor;
  if (!anchor?.contains(event.target)) hidePopup();
});

document.addEventListener('input',event => {
  const target = event.target;
  if (target.id==='navigation-search') {
    state.find.query=target.value; state.navTab='results'; refreshFind();
  } else if (target.id==='replace-text') state.find.replacement=target.value;
  else if (target.id==='file-filter') renderRecent(state,backstage);
  else if (target.id==='zoom') setZoom(target.value);
  else if (target.id==='print-copies') state.printing.copies=target.value;
  else if (target.id==='story-text' && state.headerStory) setStoryValue(target.value, undefined);
  else if (target.id==='story-right-text' && state.headerStory) setStoryValue(undefined, target.value);
  else if (target.id==='command-search') {
    const query=target.value.trim().toLocaleLowerCase();
    if (!query || !editor) { hidePopup(); return; }
    const matches=getRibbonCommands(context()).filter(item=>item.label.toLocaleLowerCase().includes(query)).slice(0,12);
    lastPopup=null;
    showPopup($('.title-search'),'commands',matches.length ? menuItems(matches.map(item=>({ ...item,glyph:'Search' }))) : '<div class="popup-title">找不到匹配的命令。</div>');
  }
});

document.addEventListener('change',event => {
  const element=event.target;
  /// 切换底纹颜色的对比度筛选，同时保持图库打开。
  if (element.hasAttribute('data-shade-contrast') && popupAnchor) {
    state.shadeHighContrast=element.checked;
    lastPopup=null;
    showPopup(popupAnchor,'shade');
    return;
  }
  if (element.dataset.storyOption) { void dispatch('storyOption',element.dataset.storyOption); return; }
  if (element.dataset.toggle) { void dispatch(element.dataset.toggle); return; }
  const key=element.dataset.change;
  if (!key) return;
  const value=element.value;
  /// 字体组合框和其他功能区字段按各自的规则提交。
  if (element.dataset.fontPicker) commitRibbonFont(element);
  else if (key==='theme') setPreference('theme',value);
  else if (key==='recipient') void dispatch('mergeNavigate',`index:${Number(value)-1}`);
  else if (key==='citationStyle') void dispatch('citationStyle',value);
  else if (key==='paperSize') setLayout({ size:value });
  else if (key==='paperOrientation') setLayout({ orientation:value });
  else if (key==='printMargin' && value) void dispatch('marginPreset',value);
  else if (key==='tableRowHeight' || key==='tableColumnWidth') void dispatch(key,value);
  /// 旋转和尺寸控件共用入口，保留字段的坐标轴标识。
  else if (key==='modelField') void dispatch('modelField',`${element.dataset.modelField},${value}`);
  else if (key==='modelAppearance') void dispatch('modelAppearanceSet',element.dataset.modelAppearance+','+
    (element.type==='checkbox'?Number(element.checked):value));
  /// 图表属性统一交给模型命令校验，渲染器保留对复选框的布尔状态。
  else if (key==='chartFormatPart') void dispatch(key,value);
  else if (key==='chartFormatValue') void dispatch(key,element.dataset.chartFormatField+','+
    (element.type==='checkbox'?element.checked:value));
  /// 将功能区的显示单位换算为段落使用的磅。
  else if (element.dataset.layoutScale && value!=='' && Number.isFinite(Number(value))) {
    /// 统一键盘录入和步进按钮的最小值及最大值。
    const displayed=clamp(Number(value),Number(element.min),Number(element.max));
    void dispatch('paragraphValue',`${key},${displayed*Number(element.dataset.layoutScale)}`);
  }
  /// 清空数字时恢复选区的原始显示值。
  else if (element.dataset.layoutScale) element.value=element.defaultValue;
  else void dispatch('paragraphValue',`${key},${value}`);
});

document.addEventListener('pointerover',event => {
  /// 从键盘切回鼠标时交给实际悬停项，预览与正文提交使用各自的事件。
  const row=event.target.closest('.popup button');
  if (!row||row.contains(event.relatedTarget)) return;
  const panel=row.closest('.popup');
  panel.dataset.wordMenuInput='pointer';
  previewWordMenuChoice(row,panel);
  /// 悬停的延迟允许在父菜单与子菜单之间经过相邻条目。
  clearTimeout(submenuTimer);
  const depth=submenuDepth(panel);
  submenuTimer=setTimeout(()=>{
    if (!row.isConnected||!row.matches(':hover')) return;
    if (row.dataset.menu&&!row.disabled) showSubmenu(row);
    else closeSubmenus(depth);
  },180);
});
document.addEventListener('pointerout',event=>{
  /// 离开悬停按钮时恢复预览，下一按钮获得悬停后应用它自己的预览。
  const row=event.target.closest('.popup button');
  if (row&&!row.contains(event.relatedTarget)) previewWordMenuChoice(null,row.closest('.popup'));
});

let skipAltKeyTip = false;
const wordInteractionBridge = {
  canvases: [canvas, lowerCanvas],
  getState: () => state,
  getEditor: () => editor,
  getActiveCanvas: () => activeCanvas,
  setActiveEditorForCanvas: region => {
    if (region === lowerCanvas && lowerEditor) {
      editor = lowerEditor;
      activeCanvas = lowerCanvas;
    } else if (primaryEditor) {
      editor = primaryEditor;
      activeCanvas = canvas;
    }
  },
  isOpen: () => state.open && !state.backstage,
  isEditable: () => state.open && isEditable(),
  dispatch: (action, arg) => dispatch(action, arg),
  openPrintBackstage: () => goBackstage('print'),
  showMiniToolbar: ev => showMiniToolbar(ev),
  showContextPopup: (anchor, html, clientX, clientY) => {
    lastPopup = null;
    showPopup(anchor, 'doc-context', html, { left: clientX, right: clientX, top: clientY, bottom: clientY, width: 0, height: 0 });
  },
  jumpAdjacentPage: dir => {
    const current = state.mode === 'native'
      ? (nativeLayoutView?.currentPage() || 1)
      : Math.floor(activeCanvas.scrollTop / Math.max(1, getPageHeight())) + 1;
    const target = clamp(current + dir, 1, Math.max(1, state.pages || 1));
    commands.scrollPage(target);
    requestAnimationFrame(() => {
      if (!editor?.view || editor.view.isDestroyed) return;
      const rect = activeCanvas.getBoundingClientRect();
      const docRect = editor.view.dom.getBoundingClientRect();
      const hit = editor.view.posAtCoords({
        left: clamp(docRect.left + 12, rect.left + 8, rect.right - 8),
        top: rect.top + 36,
      });
      if (hit && Number.isInteger(hit.pos)) {
        editor.view.dispatch(editor.view.state.tr.setSelection(TextSelection.near(editor.view.state.doc.resolve(hit.pos))));
      }
      editor.view.focus({ preventScroll: true });
    });
  },
  isFormatPainterActive: () => Boolean(editorActions.isFormatPainterActive?.()),
  applyFormatPainterOnMouseUp: () => editorActions.applyFormatPainterOnMouseUp?.(),
  cancelFormatPainter: () => editorActions.cancelFormatPainter?.(),
  isExtendSelectionActive: () => wordKeyboard.isExtendActive(),
};
const wordKeyboard = createWordKeyboardController(wordInteractionBridge);
const wordCanvasMouse = bindWordCanvasInteractions(wordInteractionBridge);

document.addEventListener('keyup',event => {
  if (skipAltKeyTip && event.key === 'Alt') { skipAltKeyTip = false; keyTips.clear(); return; }
  keyTips.keyup(event);
},true);
document.addEventListener('keydown',event => {
  /// 信任中心和 AI 设置弹窗独立管理键盘操作，后台编辑快捷键在其打开时保持停用。
  if ($('#dialog').open || $('.trust-dialog[open]') || aiWorkspace.isSettingsOpen() || event.isComposing) return;
  const stop = () => { event.preventDefault(); event.stopPropagation(); };
  if (event.key === 'Escape' && wordCanvasMouse.isPanActive()) {
    wordCanvasMouse.stopAll();
    stop();
    return;
  }
  if (aiWorkspace.handleShortcut(event)) {
    if (event.altKey) { skipAltKeyTip = true; keyTips.clear(); }
    stop();
    return;
  }
  /// 光标位于 AI 侧边栏或行内 AI 浮窗输入控件内时，不拦截用户的正常文字编辑按键。
  if (event.target.closest?.('#ai-sidebar, #ai-inline-bar')) return;
  if (handleRibbonFontKey(event)) { stop(); return; }
  if (handleWordMenuKey(event)) { stop(); return; }
  /// 用户在功能区设置中指定的按键优先进入正常编辑命令。
  const custom=state.prefs.shortcutBindings?.[wordShortcutKey(event)];
  if (state.open&&event.target.closest('.tiptap')&&Object.hasOwn(wordShortcutCommands,custom)) {
    const [,action,arg]=wordShortcutCommands[custom];
    stop();
    void dispatch(action,arg);
    return;
  }
  /// 菜单处理完本次按键后，剩余按键由功能区快捷键及 Word 标准快捷键控制器处理。
  if (keyTips.keydown(event)) { stop(); return; }
  if (wordKeyboard.handleKeydown(event)) { stop(); return; }
  if (event.key==='Escape') {
    if (!popup.hidden) hidePopup();
    else if (!miniToolbar.hidden) hideMiniToolbar();
    else if (aiWorkspace.isInlineOpen()) aiWorkspace.closeInlineBar();
    /// 结束对象选择时将光标还给正文。
    else if (state.selectingObjects) {
      state.selectingObjects=false;
      workspace.classList.remove('selecting-objects');
    }
    else if (state.headerStory) endStory();
    else if (state.backstage && state.open) returnEditor();
    else if (state.focus) { state.focus=false; renderShell(); }
    else if (state.side) openPane('');
    return;
  }
  if (event.target.id==='navigation-search' && event.key==='Enter') {
    event.preventDefault(); jumpMatch(state.find.index + (event.shiftKey ? -1 : 1)); return;
  }
  if (event.target.id==='command-search' && event.key==='Enter') { event.preventDefault(); $('.menu-item',popup)?.click(); return; }
  const mod=event.ctrlKey||event.metaKey;
  if (event.altKey && !mod && event.key.toLowerCase()==='q' && state.open) { event.preventDefault(); commandSearch.focus(); return; }
  const key=event.key.toLowerCase();
  /// Alt+= 是正文插入公式的本地快捷键。
  if (event.altKey&&!event.shiftKey&&!mod&&key==='='&&state.open&&isEditable()) {
    stop(); void dispatch('equationEdit'); return;
  }
  if (event.altKey&&!event.shiftKey&&!mod&&key==='f10'&&state.open) { stop(); void dispatch('objects'); return; }
  if (mod && !event.altKey && !event.shiftKey && event.target?.closest?.('.tiptap') && inObjectSelection() && ['arrowleft','arrowright','arrowup','arrowdown'].includes(key)) {
    stop(); void dispatch('objectNudge',key.slice(5)); return;
  }
  if(event.altKey&&!event.shiftKey&&!mod&&key==='f8') { stop(); void dispatch('macroList'); return; }
  if(event.altKey&&!event.shiftKey&&!mod&&key==='f11'&&state.open) { stop(); void dispatch('macroVisualBasic'); return; }
  /// 引用选项卡的标记命令沿用 Word 的 Alt+Shift 快捷键。
  if(event.altKey&&event.shiftKey&&!mod&&state.open&&['x','i'].includes(key)) {
    stop(); void dispatch(key==='x'?'markIndexEntry':'markCitation'); return;
  }
  if(state.open&&macroTools.handleShortcut(event)) { stop(); return; }
  if(event.altKey&&event.shiftKey&&!mod&&state.open&&['d','t'].includes(key)) {
    stop(); void dispatch(key==='d'?'insertWordDate':'insertWordTime'); return;
  }
  if(event.altKey&&!event.shiftKey&&!mod&&key==='f9'&&state.open) {
    stop(); document.body.classList.toggle('show-field-codes'); return;
  }
  if (mod&&key==='f6'&&state.open) {
    const views = state.windows;
    const offset = views.findIndex(item=>item.id===state.windowId);
    const next = views[(offset+(event.shiftKey?-1:1)+views.length)%views.length];
    if (next) { stop(); void dispatch('switchWindow',next.id); }
    return;
  }
  const shortcuts = { n:'new',o:'openFromShortcut',s:event.shiftKey?'applyStyles':'saveFromShortcut',p:'showPrint',w:'closeDocument',f:'find',h:'replaceDialog',g:'goto',f1:'collapseRibbon',f4:'closeDocument',f12:'open',d:'fontDialog',k:'link' };
  const alignment = { l:'left',e:'center',r:'right',j:'justify' };
  const inText = event.target?.closest?.('.tiptap');
  if (!mod&&!event.altKey&&!event.shiftKey&&key==='insert'&&inText&&state.prefs.insertKeyPaste) {
    /// Insert 键粘贴沿用普通粘贴的格式选项。
    stop(); void dispatch('clipboard','paste'); return;
  }
  if (!mod&&!event.altKey&&!event.shiftKey&&key==='insert'&&inText&&state.prefs.insertKeyOvertype!==false) {
    /// 改写与 Insert 粘贴分别处理，后者启用时优先。
    stop(); setPreference('overtype',!state.prefs.overtype); return;
  }
  if (mod&&!event.shiftKey&&!event.altKey&&key==='v'&&inText&&useWordPlainPaste()) {
    stop(); void dispatch('pasteText'); return;
  }
  if (mod&&!event.shiftKey&&!event.altKey && inText && alignment[key]) { stop(); void dispatch('align',alignment[key]); return; }
  if (mod&&!event.altKey&&inText&&['1','2','5'].includes(key)&&!event.shiftKey) {
    stop(); void dispatch('paragraphValue',`lineHeight,${key==='5'?1.5:key}`); return;
  }
  if (mod&&event.altKey&&state.open) {
    if (key==='m') { stop(); void dispatch('newComment'); }
    else if (['1','2','3'].includes(key)) { stop(); void dispatch('style',`h${key}`); }
    return;
  }
  const command = mod ? (event.shiftKey && key==='e' ? 'tracking' : event.shiftKey && key==='l' ? 'bulletList' : shortcuts[key]) : ({ f1:'help',f5:'goto',f7:'proof',f9:'updateWordFields',f12:'saveAs' })[key];
  if (!command || (!state.open && !['new','open','openFromShortcut','help'].includes(command))) return;
  stop();
  if (command==='showPrint') goBackstage('print');
  else if (['find','replace','goto'].includes(command) && state.backstage) { returnEditor(false); void dispatch(command); }
  else void dispatch(command);
},true);

function inObjectSelection() {
  return state.open && objectTypes.has(editor?.state.selection.node?.type.name);
}

for (const region of [canvas,lowerCanvas]) {
  region.addEventListener('scroll',() => {
    if (region!==activeCanvas) return;
    scheduleScrollStatus();
    if (!state.comparison.sync || performance.now()<ignoreRelayedScrollUntil) return;
    clearTimeout(scrollRelayTimer);
    scrollRelayTimer = setTimeout(() => {
      const maximum = region.scrollHeight-region.clientHeight;
      if (maximum>0) desktop.relayScroll(region.scrollTop/maximum).catch(report);
    },22);
  },{passive:true});
  region.addEventListener('wheel',event => {
    if (event.ctrlKey) { event.preventDefault(); setZoom(state.prefs.zoom+(event.deltaY<0?10:-10)); }
    else if (state.mode==='side'&&Math.abs(event.deltaY)>Math.abs(event.deltaX)&&!event.target.closest('input,select')) {
      /// 鼠标滚轮在横页中按横向距离翻动文档。
      event.preventDefault();
      region.scrollLeft+=event.deltaY*(event.deltaMode===1?16:1);
    }
  },{passive:false});
}
const splitter = $('#split-bar');
function resizeSplit(ratio) {
  state.splitRatio = clamp(ratio,.20,.80);
  const percentage = Math.round(state.splitRatio*100);
  $('#document-panes').style.setProperty('--split-top',`${percentage}%`);
  splitter.setAttribute('aria-valuenow',String(percentage));
}
splitter.addEventListener('pointerdown',event => { splitter.setPointerCapture(event.pointerId); event.preventDefault(); });
splitter.addEventListener('pointermove',event => {
  if (!splitter.hasPointerCapture(event.pointerId)) return;
  const rect = $('#document-panes').getBoundingClientRect();
  resizeSplit((event.clientY-rect.top)/rect.height);
});
splitter.addEventListener('keydown',event => {
  if (event.key==='ArrowUp'||event.key==='ArrowDown') { event.preventDefault(); resizeSplit(state.splitRatio+(event.key==='ArrowUp'?-.05:.05)); }
});
splitter.addEventListener('dblclick',() => setSplit(false));
for (const storyInputSelector of ['#story-text', '#story-right-text']) {
  $(storyInputSelector)?.addEventListener('paste', event => {
    if (!state.headerStory) return;
    const imgItem = [...(event.clipboardData?.items || [])].find(it => it.type.startsWith('image/'));
    const blob = imgItem?.getAsFile();
    if (!blob) return;
    event.preventDefault();
    blob.arrayBuffer().then(buf => insertStoryPicture({
      name: blob.name || `logo.${blob.type.split('/')[1] || 'png'}`,
      bytes: new Uint8Array(buf),
    })).catch(report);
  });
}

function resolvePageMarginStoryHit(sheetEl, regionEl, clientY) {
  const bounds = sheetEl.getBoundingClientRect();
  if (bounds.height < 20) return null;
  const zoom = state.prefs.zoom / 100;
  const layout = activeSection().layout;
  const margins = effectiveMargins(layout);
  const compact = state.mode === 'print' && state.prefs.pageWhiteSpace === false;
  if (compact) return null;
  const mmToScreen = v => v * (96 / 25.4) * zoom;
  const pageH = mmToScreen(dimensions(layout)[1]);
  const totalPages = Math.max(1, canvasPageCounts.get(regionEl) || Number(state.pages) || 1);
  const gapScreen = totalPages > 1 ? canvasPageGap * zoom : 0;
  const stepScreen = pageH + gapScreen;
  const relY = clientY - bounds.top;
  if (relY < 0 || relY > bounds.height) return null;
  const pageIndex = clamp(Math.floor(relY / Math.max(1, stepScreen)), 0, totalPages - 1);
  const localY = relY - pageIndex * stepScreen;
  if (localY > pageH) return null; // 页面间隙区域
  const topBand = Math.max(mmToScreen(margins.top), 34 * zoom);
  const bottomBand = Math.max(mmToScreen(margins.bottom), 34 * zoom);
  const pageNum = pageIndex + 1;
  // 反查该页所属的文档节索引
  const storyNode = sheetEl.querySelector(`.word-native-page-story[data-story-page="${pageNum}"]`);
  const sectionIdx = storyNode ? Number.parseInt(storyNode.dataset.storySection || '0', 10) : activeSection().index;
  if (localY <= topBand) return { kind: 'header', page: pageNum, section: Number.isFinite(sectionIdx) ? sectionIdx : 0 };
  if (pageH - localY <= bottomBand) return { kind: 'footer', page: pageNum, section: Number.isFinite(sectionIdx) ? sectionIdx : 0 };
  return { kind: 'body', page: pageNum };
}

for (const [sheetEl, regionEl] of [[page, canvas], [lowerPage, lowerCanvas]]) {
  sheetEl?.addEventListener('dblclick', event => {
    if (!state.open || event.target.closest('#story-edit')) return;
    if (event.target.closest('.watermark, .word-page-watermark') && isEditable()) {
      event.preventDefault();
      void dispatch('watermark');
      return;
    }
    const storyEl = event.target.closest('.word-native-page-story');
    if (storyEl) {
      const kind = storyEl.dataset.storyKind === 'footer' ? 'footer' : 'header';
      const variant = storyEl.dataset.storyVariant || 'default';
      const section = Number.parseInt(storyEl.dataset.storySection || '0', 10);
      const pageNum = Number.parseInt(storyEl.dataset.storyPage || '1', 10);
      beginStory(kind, variant, {
        section: Number.isFinite(section) ? section : 0,
        page: Number.isFinite(pageNum) && pageNum >= 1 ? pageNum : 1,
      });
      return;
    }
    const hit = resolvePageMarginStoryHit(sheetEl, regionEl, event.clientY);
    if (state.headerStory) {
      if (!hit || hit.kind === 'body') {
        endStory();
        return;
      }
      beginStory(hit.kind, undefined, { section: hit.section, page: hit.page });
      return;
    }
    if (hit && (hit.kind === 'header' || hit.kind === 'footer')) {
      // 仅当双击落点不在正文交互控件（图片/表格/形状/公式）上时进入页眉页脚
      if (!event.target.closest('table, img, .word-object-frame, .word-equation, .word-toc, .word-document-control')) {
        event.preventDefault();
        beginStory(hit.kind, undefined, { section: hit.section, page: hit.page });
      }
    }
  });
}
/** @brief 窗口失去激活或改变尺寸时撤销临时菜单及其预览。 */
window.addEventListener('blur',()=>{ if (!popup.hidden) hidePopup(); });
window.addEventListener('resize',()=>{
  if (!popup.hidden) hidePopup();
  syncStatus();
});
window.addEventListener('blur',() => { if(state.open) documentSync.flush().catch(report); });
let lastWrapRepaginateAt = 0;
let wrapRepaginateBurst = 0;
window.addEventListener('word-wrap-flow-updated', () => {
  const now = performance.now();
  if (now - lastWrapRepaginateAt > 350) wrapRepaginateBurst = 0;
  if (wrapRepaginateBurst >= 3) return;
  wrapRepaginateBurst++;
  lastWrapRepaginateAt = now;
  if (state.open) schedulePagination();
});

/** @brief 拖放使用与打开对话框相同的本地文档扩展名。 */
const isDocumentFile = file => /\.(?:doc[xm]?|rtf|odt|pdf|txt)$/i.test(file?.name || '');
document.addEventListener('dragover',event => {
  if ([...(event.dataTransfer?.items || [])].some(item=>item.kind==='file')) event.preventDefault();
});
document.addEventListener('drop',event => {
  const file = [...(event.dataTransfer?.files || [])].find(isDocumentFile);
  if (!file) return;
  event.preventDefault();
  void fileTask(() => openChosen(() => desktop.openDrop(file)));
},true);

desktop.onCloseRequest(async ({shared} = {}) => {
  const close = await fileTask(async () => {
    await documentSync.flush();
    if (shared) return true;
    if (!await discardOrSave()) return false;
    clearTimeout(autosaveTimer);
    clearTimeout(recoveryTimer);
    await desktop.recover(null);
    return true;
  });
  await desktop.closeReply(close);
});
desktop.onFileLaunch(() => void fileTask(() => openChosen(desktop.openStartup)));
desktop.onWindowList(items => { state.windows=items; syncWindowTitle(); syncRibbon(); });
desktop.onRecentList(items => { state.recent=items; if(state.backstage)renderRecent(state,backstage); });
/** @brief 同步当前应用策略及消息栏，供所有打开的文档窗口使用。 */
desktop.onTrustSettings(({policy})=>{ state.trust=policy; renderTrustBanners(); });
desktop.onMacroList(items => { state.macros=items; updateMacroIndicators(); });
desktop.onTemplateList?.(items => {
  state.systemTemplates = Array.isArray(items) ? items : [];
  aiWorkspace.syncSystemTemplates?.();
  if (state.backstage) renderShell();
});
desktop.onComparison(value => { state.comparison=value; syncRibbon(); });
desktop.onScroll(fraction => {
  const maximum = activeCanvas.scrollHeight-activeCanvas.clientHeight;
  if (maximum<=0) return;
  ignoreRelayedScrollUntil = performance.now()+140;
  activeCanvas.scrollTop = fraction*maximum;
});

async function start() {
  initUiI18n();
  await rustWasmReady;
  const initial = await desktop.initial();
  state.prefs = { ...defaultPreferences,...initial.settings.preferences };
  if (initial.settings.preferences?.uiLanguage) {
    setUiLanguage(state.prefs.uiLanguage);
  } else {
    state.prefs.uiLanguage = getUiLanguagePreference() || 'zh-CN';
    setUiLanguage(state.prefs.uiLanguage);
  }
  /// 以主进程载入和迁移后的信任策略初始化文档窗口。
  state.trust=initial.settings.trust;
  state.defaultLayout = state.prefs.defaultLayout || {};
  /// 为先前保存的本地来源补齐新来源管理器使用的字段和标记。
  state.sources=Array.isArray(state.prefs.sources)?state.prefs.sources.map((item,index)=>normalizeBibliographySource(item,`Source${index+1}`)):[];
  state.recent = initial.settings.recent || [];
  state.macros = initial.settings.macros || [];
  state.systemTemplates = Array.isArray(initial.settings.systemTemplates) ? initial.settings.systemTemplates : [];
  state.recovery = initial.recovery?.document || null;
  state.recoveryId = initial.recovery?.id || null;
  state.windowId = initial.windowId;
  state.windows = initial.windows;
  state.comparison = initial.comparison || state.comparison;
  /// 异步填充本机字体，文档加载无需等待列表枚举。
  desktop.installedFonts?.().then(fonts => { state.installedFonts=fonts; }).catch(() => {});
  /// 在启动时准备内置构建基块，图库可立即显示已有模板。
  loadQuickTables().then(templates=>{ state.quickTables=templates; }).catch(()=>{});
  /// 在载入已有绘图之前共享地图边界资源，普通文档仍可在资源读取失败时打开。
  await loadWordMapBoundaries().catch(()=>{});
  paintIcons();
  if (initial.attached) {
    const document = initial.attached.document;
    updateDocument(document,initial.attached);
    if (initial.startup?.pane) openPane(initial.startup.pane);
    /// 在合并结果加载完成后展示其打印预览。
    if (initial.startup?.showPrint) goBackstage('print');
    if (initial.startup?.kind==='document') {
      recordNotice(document);
      if (document.dirty) await persistRecovery();
    }
    return;
  }
  if (initial.file) {
    if (await fileTask(() => openChosen(desktop.openStartup))) return;
  }
  if (state.prefs.startScreen===false) await newDocument();
  else renderShell();
}

start().catch(report);

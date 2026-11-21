import './style.css';
import './workspace.css';
import './office-controls.css';
import './word-import-layout.css';
import * as fileScreens from './backstage.js';
import * as wordDialogs from './dialogs.js';
import { createEditor, getHeadings, highlightSearch, paginateEditor, replaceMatches } from './editor.js';
import { paginateColumns } from './column-layout.js';
import { dialog, dismissDialog, field, prompt, showOptions } from './dialogs.js';
import { NodeSelection, Selection, TextSelection } from '@tiptap/pm/state';
import { menuContent } from './menus.js';
import { clamp, defaultPreferences, dimensions, effectiveMargins, escapeHtml as h, facingPages, getStats, languageLabels, makeDocument, normalizeLayout, paragraph, templates } from './model.js';
import { printContent, renderPdf, sheetPrintPayload } from './printing.js';
import { showNativeLayout } from './native-layout-view.js';
import { characterGrid, lineGrid, renderPageAppearance } from './page-appearance.js';
import { getRibbonCommands, renderRibbon, tabs } from './ribbon.js';
import { $, $$, button, close, icon, menuItems, paintIcons } from './ui.js';
import { readDocx, writeDocx } from './word-format.js';
import { decodeText } from './merge.js';
import { createActions, renderSidePane } from './actions.js';
import { flushSmartArt, smartArtMenu, smartArtRibbonState, syncSmartArtPane } from './smart-art-design.js';
import { createDocumentSync } from './window-sync.js';
import * as findOptions from './find-options.js';
import { chooseLocation, collectLocations, goToLocation, replaceFormattedMatches } from './find-editing.js';
import { createKeyTips } from './keytips.js';
import { createMacroTools } from './macros.js';
import { createOleTools, markOleSource, oleOnCanvas } from './ole-tools.js';
import { chooseDocumentIcon, chooseScreenshot, prepareInsertedDocument } from './insert-tools.js';
import { objectGroupAvailability, selectObjectOnCanvas } from './object-tools.js';
import { objectTypes, wrappingMode } from './object-layout.js';

const desktop = window.desktop;
const { renderBackstage, renderRecent } = fileScreens;
const state = {
  prefs: { ...defaultPreferences }, document: makeDocument(), open: false, backstage: 'home', recovery: null,
  tab: 'home', recent: [], recentFilter: 'all', navTab: 'headings', mode: 'print', focus: false, collapsed: false,
  tracking: false, review: 'all', side: '', comment: '', restricted: false, pages: 1, printPages: null,
  find: { query: '', replacement: '', matchCase: false, matches: [], index: -1, replace: false },
  merge: { headers: [], records: [], index: 0, preview: false, highlighted: false, kind: '信函' },
  revision: 0, defaultLayout: {}, sources: [], citationStyle: 'APA',
  windowId: 0, windows: [], comparison: { paired:false,sync:false }, split: false, splitRatio: .5,
  printing: { copies:1,printers:[],loaded:false,canOpenProperties:true }, recoveryId: null,
  macros: [], macroStatus:'',
};
const workspace = $('#workspace');
const backstage = $('#backstage');
const navigation = $('#navigation');
const ribbon = $('#ribbon');
const tabStrip = $('#tabs');
const canvas = $('#canvas');
const nativeLayoutContainer = $('#word-layout-view');
const page = $('#page');
const lowerCanvas = $('#lower-canvas');
const lowerPage = $('#lower-page');
const pageStat = $('#page-stat');
const wordStat = $('#word-stat');
const statusNote = $('#status-note');
const popup = $('#popup');
const pane = $('#side-pane');
const commandSearch = $('#command-search');
let editor;
let primaryEditor;
let lowerEditor;
let busy = false;
let recoveryTimer;
let autosaveTimer;
let toastTimer;
let refreshTimer;
let preferencesTimer;
let popupAnchor;
let lastPopup;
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
  return { editor,prefs:state.prefs,mode:state.mode,tracking:state.tracking,mergeCount:state.merge.records.length,recipient:state.merge.index,
    split:state.split,comparison:state.comparison,windowCount:state.windows.length,editingHeader:state.headerStory?.kind,
    storyLayout:state.headerStory ? sections()[state.headerStory.section]?.layout : null,macroStatus:state.macroStatus,objectGroup:state.objectGroup,
    ribbonColors:state.ribbonColors,nativeLayoutAvailable:Boolean(state.document.path || state.document.source),smartArt:smartArtRibbonState(app) };
}

function renderTabStrip() {
  const objectKind=editor?.state.selection.node?.type.name;
  const contextual = state.headerStory ? ['headerFooter'] : objectKind==='image' ? ['picture'] : objectKind==='wordSmartArt' ? ['smartArtDesign','smartArtFormat'] : objectTypes.has(objectKind) ? ['shapeFormat'] :
    editor?.isActive('table') ? ['tableDesign','table'] : [];
  const conditional = ['tableDesign','table','picture','shapeFormat','smartArtDesign','smartArtFormat','headerFooter'];
  if (conditional.includes(state.tab) && !contextual.includes(state.tab)) state.tab = 'home';
  const hidden = state.prefs.hiddenRibbonTabs || [];
  if (hidden.includes(state.tab)) state.tab = Object.keys(tabs).find(key=>key!=='file'&&!conditional.includes(key)&&!hidden.includes(key)) || 'home';
  const buttons = Object.entries(tabs).filter(([key]) => !hidden.includes(key) && (!conditional.includes(key) || contextual.includes(key)));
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
  $('#quick-access [data-action="redo"]').disabled=!editor.isEditable||!history.redo();
  state.objectGroup=objectGroupAvailability(editor,state.selectedObjectIds);
  const object=editor.state.selection.node;
  state.objectWrapMode=objectTypes.has(object?.type.name)?wrappingMode(object.attrs):null;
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
  const active = activeSection();
  visibleSection=active.index;
  const layout = active.layout;
  const margins=effectiveMargins(layout);
  const [width,height] = dimensions(layout);
  for (const sheet of [$('#sheet-wrap'),$('#lower-sheet-wrap')]) {
    sheet.style.setProperty('--paper-width',`${width}mm`);
    sheet.style.setProperty('--paper-height',`${height}mm`);
    sheet.style.setProperty('--zoom',state.prefs.zoom/100);
    sheet.style.setProperty('--columns',layout.columns);
    sheet.style.setProperty('--page-color',layout.color);
    sheet.style.setProperty('--heading-color',layout.theme==='elegant'?'#365f44':layout.theme==='simple'?'#333333':'#2f5496');
    for (const [name,value] of Object.entries(margins)) sheet.style.setProperty(`--margin-${name}`,`${value}mm`);
    sheet.style.setProperty('--header-distance',`${layout.headerDistance??15}mm`);
    sheet.style.setProperty('--footer-distance',`${layout.footerDistance??17.5}mm`);
    sheet.style.setProperty('--page-vertical-align',({center:'center',bottom:'flex-end',justify:'space-between'})[layout.verticalAlign]||'flex-start');
    sheet.style.setProperty('--grid-pitch',`${layout.gridLinePitch||5}mm`);
    sheet.style.setProperty('--grid-character-space',`${layout.gridCharacterSpace||0}pt`);
    sheet.style.setProperty('--grid-character-pitch',`${characterGrid(layout)?10.5+(layout.gridCharacterSpace||0):15.6}pt`);
    sheet.style.setProperty('--even-margin-offset',`${effectiveMargins(layout,2).left-margins.left}mm`);
  }
  for (const pane of [canvas,lowerCanvas]) {
    pane.className = `canvas ${state.mode}-mode${state.prefs.grid?' grid':''}${layout.hyphens?' hyphens':''}`;
    pane.classList.toggle('layout-grid-lines',lineGrid(layout));
    pane.classList.toggle('layout-grid-chars',layout.documentGrid==='linesAndChars');
  }
  $('#ruler').hidden = !state.prefs.ruler || state.mode === 'web';
  if (nativeLayoutView) nativeLayoutView.setZoom(state.prefs.zoom);
  if (state.prefs.ruler) $('#ruler').innerHTML = Array.from({ length: Math.max(1, Math.floor((width-layout.margins.left-layout.margins.right)/10)) }, (_,index)=>`<span>${index+1}</span>`).join('');
  $('#watermark').textContent = layout.watermark;
  for (const [key,id] of [['header','page-header'],['footer','page-footer']]) {
    const story = $(`#${id}`);
    const content = layout[key] + (layout.pageNumber===key ? `${layout[key]?'\n':''}1` : '');
    story.hidden = !content;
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
  return (dimensions(activeSection().layout)[1]*96/25.4+(canvasPageCounts.get(activeCanvas)>1 ? canvasPageGap : 0))*(state.prefs.zoom/100);
}

function schedulePagination() {
  if (pageFrame) return;
  pageFrame = requestAnimationFrame(() => {
    pageFrame = null;
    if (!primaryEditor || workspace.hidden || editor.view.composing || state.mode==='native') return;
    const layout = activeSection().layout;
    const layouts=sections();
    const margins=effectiveMargins(layout);
    const sheetMode=['print','read'].includes(state.mode);
    const multi=sheetMode&&layouts.some(item=>item.layout.columns>1);
    const paged = sheetMode && !multi;
    const mmToPixels = value => value*96/25.4;
    const height = mmToPixels(dimensions(layout)[1]);
    const metrics = { pageHeight:height,top:mmToPixels(margins.top),bottom:mmToPixels(margins.bottom),
      zoom:state.prefs.zoom/100,gap:canvasPageGap,flipMargins:facingPages(layout),
      evenOffset:mmToPixels(effectiveMargins(layout,2).left-margins.left) };
    for (const [view,region,sheet] of [[primaryEditor,canvas,page],[lowerEditor,lowerCanvas,lowerPage]]) {
      if (!view) continue;
      region.classList.toggle('page-flow',paged);
      const singleCount=paginateEditor(view,paged?metrics:null,layout.documentGrid==='snapToChars');
      const count=paginateColumns(view,layouts,multi?metrics:null)??singleCount;
      region.classList.toggle('page-segmented',count>1);
      sheet.style.minHeight = count>1 ? `${height*count+canvasPageGap*(count-1)}px` : '';
      const estimate=Math.max(1,Math.ceil((sheet.getBoundingClientRect().height/metrics.zoom-1)/height));
      renderPageAppearance(view,sheet,layouts,layout,sheetMode?{...metrics,gap:count>1?metrics.gap:0}:null,count||estimate);
      canvasPageCounts.set(region,count);
    }
    syncStatus();
  });
}

function setStatusText(element,text) {
  if (element.textContent!==text) element.textContent=text;
}

function syncCurrentPage() {
  if (!pageStatus || pageStatus.region!==activeCanvas || workspace.hidden) return;
  const { region, count, height, native } = pageStatus;
  const current = native?.currentPage() || Math.min(count,Math.floor(region.scrollTop/height)+1);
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

function syncWindowTitle() {
  const title = state.open ? `${state.windows.find(item=>item.id===state.windowId)?.title || state.document.title} - Word` : 'Word';
  $('#doc-title').textContent = title;
  document.title = title;
}

function renderShell() {
  const showingFile = Boolean(state.backstage);
  document.body.classList.toggle('startup',!state.open);
  document.body.classList.toggle('focus-mode',state.focus && !showingFile);
  document.body.classList.toggle('ribbon-collapsed',state.collapsed);
  document.body.classList.toggle('show-marks',state.prefs.marks);
  const dark = state.prefs.theme==='dark' || (state.prefs.theme==='system' && matchMedia('(prefers-color-scheme: dark)').matches);
  document.body.classList.toggle('dark',dark);
  if (lastTitleTheme!==dark) { lastTitleTheme=dark; desktop.titleTheme(dark).catch(report); }
  document.body.classList.toggle('review-final',state.review==='final');
  document.body.classList.toggle('review-original',state.review==='original');
  document.body.classList.toggle('highlight-merge',state.merge.highlighted);
  document.body.classList.toggle('reduce-motion',Boolean(state.prefs.reduceMotion));
  document.body.classList.toggle('hide-comments',state.review==='final');
  $('#quick-access').hidden = showingFile;
  $('#title-search').hidden = showingFile;
  syncWindowTitle();
  const autosave = $('.autosave');
  autosave.setAttribute('aria-pressed',String(state.prefs.autosave));
  $('.switch',autosave).textContent = state.prefs.autosave ? '开' : '关';
  for (const btn of $$('#quick-access [data-action="undo"], #quick-access [data-action="redo"]')) btn.hidden = state.prefs.quickUndo === false;
  $('#quick-new').hidden = !state.prefs.quickNew;
  $('#quick-open').hidden = !state.prefs.quickOpen;
  $('#quick-print').hidden = !state.prefs.quickPrint;
  $('#split-bar').hidden = !state.split;
  lowerCanvas.hidden = !state.split;
  $('#document-panes').classList.toggle('is-split',state.split);
  workspace.hidden = showingFile;
  backstage.hidden = !showingFile;
  if (showingFile) {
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
  $('#edit-mode-label').textContent = ['read','native'].includes(state.mode) || state.restricted ? '查看' : state.tracking ? '审阅' : '编辑';
  updateMacroIndicators();
  keyTips.sync();
}

function updatePane() {
  pane.hidden = !state.side;
  if (state.side) renderSidePane(app,pane);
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

function persistRecovery() {
  const current = state.document;
  const draft = current.dirty ? { ...current, path:null, source:current.path || current.source } : null;
  return Promise.resolve(documentSync.ready()).then(() => desktop.recover(draft)).catch(report);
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
    desktop.dirty(true).catch(report);
  }
  documentSync.changed();
  clearTimeout(recoveryTimer);
  recoveryTimer = setTimeout(persistRecovery,350);
  clearTimeout(autosaveTimer);
  if (state.prefs.autosave && state.document.path) autosaveTimer = setTimeout(() => void fileTask(() => saveDocument({ quiet: true })),850);
  if (state.navTab==='pages' && !workspace.hidden) renderNavigation();
  syncStatus();
}

function onEditorUpdate({ editor: instance, transaction, appendedTransactions=[] }) {
  if (!transaction.docChanged || (instance !== primaryEditor && instance !== lowerEditor)) return;
  if (!state.merge.preview) {
    macroTools.capture(transaction,appendedTransactions);
    state.document.content = instance.getJSON();
    const other = instance===primaryEditor ? lowerEditor : primaryEditor;
    if (other) replaceDocumentContent(other,state.document.content);
    markDirty();
  }
  clearTimeout(refreshTimer);
  refreshTimer = setTimeout(() => {
    if (state.find.query) refreshFind(false);
    else if (state.navTab === 'headings') renderNavigation();
    syncRibbon();
    if (['comments','revisions','objects'].includes(state.side)) updatePane();
    schedulePagination();
  },80);
}

function replaceDocumentContent(target,content) {
  const incoming = target.schema.nodeFromJSON(content);
  if (target.state.doc.eq(incoming)) return;
  incoming.check();
  const { from,to } = target.state.selection;
  const transaction = target.state.tr.replaceWith(0,target.state.doc.content.size,incoming.content)
    .setMeta('skipRevision',true).setMeta('addToHistory',false).setMeta('preventUpdate',true);
  const start = transaction.doc.resolve(clamp(from,0,transaction.doc.content.size));
  const end = transaction.doc.resolve(clamp(to,0,transaction.doc.content.size));
  const selection = start.parent.inlineContent && end.parent.inlineContent ? TextSelection.between(start,end) : Selection.near(start);
  target.view.dispatch(transaction.setSelection(selection));
}

function applySharedDocument(next) {
  if (!state.open || !editor) return;
  const changedShell = next.title!==state.document.title || next.layout!==state.document.layout;
  state.document = next;
  state.revision++;
  state.printPages = null;
  clearTimeout(recoveryTimer);
  clearTimeout(autosaveTimer);
  if (state.merge.preview) state.merge.original = next.content;
  else for (const instance of [primaryEditor,lowerEditor]) if (instance) replaceDocumentContent(instance,next.content);
  if (changedShell) renderShell();
  if (state.find.query) refreshFind(false);
  else renderNavigation();
  updatePane();
  syncStatus();
  schedulePagination();
}

function mountEditor(content,mount,region) {
  const instance = createEditor(document.createElement('div'),content,{
    update:onEditorUpdate,selection:() => { if(editor===instance){ if(activeSection().index!==visibleSection)syncPage();syncRibbon();syncStatus(); } },trackTyping:() => state.tracking&&!state.merge.preview,
    editable:isEditable,openLink:url => desktop.openLink(url).catch(report),revisionAuthor:()=>state.prefs.author||'作者',editTextBox:()=>void dispatch('editTextBox'),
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

function updateDocument(next,shared) {
  closeNativeLayout();
  const previous = primaryEditor;
  const newEditor = mountEditor(next.content,$('#editor'),canvas);
  previous?.destroy();
  lowerEditor?.destroy();
  lowerEditor = null;
  primaryEditor = newEditor;
  editor = newEditor;
  activeCanvas = canvas;
  state.document = { ...next, content: editor.getJSON() };
  state.open = true;
  state.backstage = '';
  state.mode = 'print';
  state.restricted = false;
  state.tracking = false;
  state.review = 'all';
  state.tab = 'home';
  state.side = '';
  state.split = false;
  state.headerStory = null;
  state.printPages = null;
  state.pages = 1;
  canvasPageCounts.delete(canvas);
  canvasPageCounts.delete(lowerCanvas);
  state.merge = { headers:[], records:[], index:0, preview:false, highlighted:false, kind:'信函' };
  state.find = { query:'', replacement:'', matchCase:false, matches:[], index:-1, replace:false };
  state.navTab = 'headings';
  outlineCollapsed = new Set();
  state.collapsed = Boolean(state.prefs.collapsed);
  clearTimeout(recoveryTimer);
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

const isEditable = () => !['read','native'].includes(state.mode) && !state.restricted && !state.merge.preview && !state.headerStory;

async function saveDocument({ force = false, title = state.document.title, format, quiet = false, content, update = true, source,directory } = {}) {
  if (!state.open) return false;
  if (!content && format!=='txt') await flushSmartArt(app);
  await documentSync.flush();
  const current = state.document;
  const saving = source || current;
  format ||= saving.format === 'docm' ? 'docm' : 'docx';
  const path = current.path && !force ? { path: current.path, name: current.path.split(/[\\/]/).at(-1) } : await desktop.savePath(title,format,directory);
  if (!path) return false;
  const fileFormat = path.name.split('.').at(-1).toLowerCase();
  if (saving.vbaProject && fileFormat === 'docx') {
    const accepted = await dialog('Microsoft Word', '<p>Word 文档 (*.docx) 将移除 VBA 项目。要保留 VBA 项目，请另存为 Word 启用宏的文档 (*.docm)。</p>', { accept:'保存为 DOCX' });
    if (!accepted) return false;
  }
  const revision = state.revision;
  const data = content || (state.merge.preview && state.merge.original) || editor.getJSON();
  if (fileFormat === 'txt' && current.path && !force) throw new Error('文本副本请通过“另存为”保存。');
  const plainDoc = fileFormat === 'txt' ? editor.schema.nodeFromJSON(data) : null;
  const bytes = plainDoc ? new TextEncoder().encode(plainDoc.textBetween(0,plainDoc.content.size,'\r\n')) : writeDocx({ ...saving, title },data,fileFormat);
  state.recent = await desktop.write(path.path,bytes);
  if (update && !plainDoc && state.document === current) {
    current.path = path.path;
    current.title = path.name.replace(/\.doc[xm]$/i,'');
    current.source = null;
    current.format = fileFormat;
    current.vbaProject = fileFormat === 'docm' ? saving.vbaProject || null : null;
    if (revision === state.revision) {
      current.dirty = false;
      clearTimeout(recoveryTimer);
    }
    documentSync.changed();
    await documentSync.flush();
    if (!current.dirty) { await desktop.dirty(false); await persistRecovery(); }
    if (!quiet) returnEditor(false);
    else syncStatus();
  }
  if (!quiet) notify(plainDoc ? '已保存纯文本副本。' : '文档已保存。');
  return true;
}

async function openDocumentInWord(mode, name) {
  if (!state.open) { notify('请先打开 Word 文档。'); return false; }
  const doc = state.document;
  const filename = doc.path || doc.source || '';
  if (doc.dirty || !/\.doc[xm]$/i.test(filename)) {
    const accepted = await dialog('Microsoft Word', '<p>保存当前文档，即可在本机 Microsoft Word 中打开。</p>', { accept:'保存并打开' });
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
  clearTimeout(autosaveTimer);
  clearTimeout(recoveryTimer);
  return true;
}

function decodeRecord(record) {
  const title = record.name.replace(/\.(doc[xm]|txt)$/i,'');
  const word = /\.doc[xm]$/i.test(record.name);
  const next = word ? readDocx(record.bytes,title) : makeDocument(title,decodeText(record.bytes).split(/\r\n|\n|\r/).map(line=>paragraph(line)));
  if (record.sourceZone >= 0) {
    next.sourceZone = record.sourceZone;
    markOleSource(next.content,record.sourceZone);
  }
  if (word && next.own && !next.warnings.length) next.path = record.path;
  else next.source = record.path;
  return next;
}

function recordNotice(next) {
  if (next.warnings?.length) notify(`已打开文档副本。以下内容需要复核：${next.warnings.join('、')}。`);
  else if (next.source) notify('编辑的是本机副本。首次保存时可选择文件位置。');
}

function openRecord(record) {
  if (!record) return false;
  const next = decodeRecord(record);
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
  const next = decodeRecord(record);
  await openNewDocument(next);
  state.recent = await desktop.remember(record.path);
  return true;
}

async function openNewDocument(next,options = {}) {
  if (!state.open) { updateDocument(next); if(options.pane)openPane(options.pane); return true; }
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

function updateSectionLayouts(patch,index) {
  const list=sections();
  const document=primaryEditor.state.doc;
  const transaction=primaryEditor.state.tr;
  const globalOptions=new Set(['multiplePages','bookFoldPages','gutterPosition','evenAndOdd']);
  const allSections=Object.fromEntries(Object.entries(patch).filter(([key])=>globalOptions.has(key)));
  let changed=false;
  list.forEach((section,i)=>{
    const changes=index==null||index===i?patch:allSections;
    if (!Object.keys(changes).length) return;
    const next=normalizeLayout({...section.layout,...changes});
    if (!Object.keys(changes).some(key=>JSON.stringify(next[key])!==JSON.stringify(section.layout[key]))) return;
    if (section.node) transaction.setNodeMarkup(section.pos,undefined,{...section.node.attrs,section:next});
    else { state.document.layout=next; changed=true; }
    if (i>0 && changes.sectionType) {
      const previous=list[i-1];
      const node=transaction.doc.nodeAt(previous.pos)||document.nodeAt(previous.pos);
      transaction.setNodeMarkup(previous.pos,undefined,{...node.attrs,kind:changes.sectionType==='continuous'?'continuousSection':'section',followingSectionType:changes.sectionType});
    }
  });
  if (transaction.docChanged) primaryEditor.view.dispatch(transaction.setMeta('skipRevision',true));
  if (changed) markDirty();
}

function storyValue(layout,kind,variant) {
  if (variant==='default') return { text:layout[kind] || '',pageNumber:layout.pageNumber===kind };
  return layout[`${kind}Variants`]?.[variant] || { text:'',pageNumber:false };
}

function renderStory() {
  const panel = $('#story-edit');
  const story = state.headerStory;
  document.body.classList.toggle('story-editing',Boolean(story));
  panel.hidden = !story;
  if (!story) return;
  const documentSections = sections();
  story.section = clamp(story.section,0,documentSections.length-1);
  const { layout } = documentSections[story.section];
  const { kind,variant,section } = story;
  panel.dataset.kind = kind;
  $(`#page-${kind}`).hidden = true;
  const name = kind==='header' ? '页眉' : '页脚';
  $('#story-label').textContent = `${variant==='first'?'首页':variant==='even'?'偶数页':''}${name} - 第 ${section+1} 节 -`;
  const value = storyValue(layout,kind,variant);
  const input = $('#story-text');
  if (input.value!==value.text) input.value = value.text;
  input.setAttribute('aria-label',`编辑${name}`);
  input.maxLength = 400;
  $('#story-page-number').hidden = !value.pageNumber;
  $('#story-linked').hidden = true;
}

function patchStoryLayout(patch) {
  const index = state.headerStory?.section || 0;
  updateSectionLayouts(patch,index);
  syncPage();
  renderStory();
}

function beginStory(kind,variant) {
  if (state.restricted || state.mode==='read' || state.merge.preview) return;
  const before = state.headerStory;
  const index = before?.section ?? Math.max(0,sections().findIndex(section=>section.pos>=editor.state.selection.from));
  state.headerStory = { kind,variant:variant||before?.variant||'default',section:index,tab:before?.tab||state.tab };
  state.tab = 'headerFooter';
  state.collapsed = false;
  for (const view of [primaryEditor,lowerEditor]) view?.setEditable(false);
  returnEditor(false);
  if (kind==='footer' && $('#story-edit').offsetTop>canvas.scrollTop+canvas.clientHeight) $('#story-edit').scrollIntoView({block:'nearest'});
  $('#story-text').focus();
}

function endStory() {
  if (!state.headerStory) return;
  state.tab = state.headerStory.tab;
  state.headerStory = null;
  for (const view of [primaryEditor,lowerEditor]) view?.setEditable(isEditable());
  renderShell();
  editor.commands.focus();
}

function setStoryValue(value) {
  const { kind,variant,section } = state.headerStory;
  const { layout } = sections()[section];
  if (variant==='default') patchStoryLayout({ [kind]:value });
  else {
    const key = `${kind}Variants`;
    patchStoryLayout({ [key]:{ ...layout[key],[variant]:{ ...storyValue(layout,kind,variant),text:value } } });
  }
}

function setStoryNumber(position) {
  if (!state.headerStory) { setLayout({ pageNumber:position==='none'?'':position }); return; }
  if (position!=='none' && position!==state.headerStory.kind) beginStory(position);
  const { kind,variant,section } = state.headerStory;
  const { layout } = sections()[section];
  if (variant==='default') patchStoryLayout({ pageNumber:position==='none'?'':kind });
  else {
    const key = `${kind}Variants`;
    patchStoryLayout({ [key]:{ ...layout[key],[variant]:{ ...storyValue(layout,kind,variant),pageNumber:position!=='none' } } });
  }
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
  setPreference('zoom',clamp(Math.round(Number(value)/5)*5 || 100,40,200));
  syncStatus();
}

function setMode(mode) {
  if (state.headerStory) endStory();
  if (mode !== 'native') closeNativeLayout();
  state.mode = mode;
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
    const source=decodeRecord(record);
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

function previewPayload() { return printContent(editor,state.document,state.review); }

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

function hidePopup() {
  popup.hidden = true;
  popupAnchor?.setAttribute('aria-expanded','false');
  popupAnchor = null;
  lastPopup = null;
}

function showPopup(anchor, key, content, point) {
  if (lastPopup === key && popupAnchor === anchor && !popup.hidden) { hidePopup(); return; }
  const rect = point || anchor.getBoundingClientRect();
  popupAnchor?.setAttribute('aria-expanded','false');
  popupAnchor = anchor;
  anchor.setAttribute('aria-expanded','true');
  lastPopup = key;
  popup.dataset.popup=key;
  const paragraphState=editor?.getAttributes('heading').suppressLineNumbers ?? editor?.getAttributes('paragraph').suppressLineNumbers;
  popup.innerHTML = content ?? smartArtMenu(key,app) ?? menuContent(key,state,activeSection().layout,{suppressLineNumbers:paragraphState});
  popup.hidden = false;
  paintIcons(popup);
  popup.style.left = `${Math.max(4,Math.min(rect.left,innerWidth-popup.offsetWidth-7))}px`;
  popup.style.top = `${Math.max(4,Math.min(rect.bottom+1,innerHeight-popup.offsetHeight-7))}px`;
}

function menuAt(key,target) {
  const anchor = popup.contains(target) ? popupAnchor || target : target;
  showPopup(anchor,key);
}

const app = {
  state, get editor() { return editor; }, desktop, notify, report, isEditable, markDirty, syncRibbon, renderShell, updatePane, openPane,
  setPreference,setLayout,currentLayout:()=>activeSection().layout,sectionCount:()=>activeSection().count,setMode,setZoom,persistPreferences,returnEditor,goBackstage,findPane,jump,fileTask,saveDocument,
  discardOrSave, updateDocument, openNewDocument, openRecord, previewDialog,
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

const commands = {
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
  open: directory => fileTask(() => openChosen(() => desktop.open(directory))),
  openFromShortcut: () => state.prefs.skipBackstage ? commands.open() : goBackstage('open'),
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
  rename: () => fileTask(async () => {
    if (!state.open) return;
    const value = await prompt('重命名文档','名称',state.document.title,{ required:true });
    if (value?.trim() && value.trim() !== state.document.title) {
      await documentSync.flush();
      const current = state.document;
      const renamed = current.path && await desktop.rename(value.trim());
      if (renamed) {
        current.title = renamed.name.replace(/\.doc[xm]$/i,'');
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
  options: async () => {
    const next = await showOptions(state);
    if (!next) return;
    state.prefs=next; state.defaultLayout=next.defaultLayout||state.defaultLayout; state.collapsed=Boolean(next.collapsed);
    persistPreferences(); renderShell();
  },
  exportPdf: () => fileTask(async () => {
    const useOriginal=state.mode==='native' && Boolean(nativeLayoutView);
    const {html,css}=useOriginal?{html:'',css:''}:previewPayload();
    if (await desktop.pdf(state.document.title,html,css,state.prefs.printBackground,useOriginal)) notify('已发布为 PDF。');
  }),
  print: () => fileTask(async () => {
    const options = fileScreens.readPrintOptions(backstage);
    const {html,css,pageSize}=await printerPayload(true);
    await desktop.print(html,css,{...options,pageSize,printBackground:state.prefs.printBackground});
  }),
  printerProperties: () => desktop.printerProperties($('#print-device')?.value),
  printPreview: () => previewDialog(), multiplePages: () => previewDialog(true),
  copyPath: () => state.document.path || state.document.source ? desktop.copyText(state.document.path || state.document.source).then(() => notify('已复制文件位置。')) : notify('保存文档后可复制文件位置。'),
  collapseRibbon: () => { setRibbonCollapsed(!state.collapsed); keyTips.sync(); },
  undo: () => { if (isEditable()) editor.chain().focus().undo().run(); },
  redo: () => { if (isEditable()) editor.chain().focus().redo().run(); },
  clipboard:async action=>{
    if (action!=='copy'&&!isEditable()) return;
    if (action==='paste'&&state.prefs.pastePlain) return commands.pasteText();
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
  find: () => findPane(),
  findDialog: () => findDialog('find'),
  replaceDialog: () => findDialog('replace'),
  replace: () => findPane(true),
  navTab: tab => setNavigation(true,tab), closeNav: () => setNavigation(false),
  outline: () => setNavigation(true,'headings'),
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
  scrollPage: number => state.mode==='native' && nativeLayoutView ? nativeLayoutView.jump(Number(number)) : activeCanvas.scrollTo({top:(Number(number)-1)*getPageHeight(),behavior:'auto'}),
  goto: () => findDialog('goto'),
  zoomIn: () => setZoom(state.prefs.zoom+10), zoomOut: () => setZoom(state.prefs.zoom-10),
  zoom100: () => setZoom(100),
  zoomDialog: async () => {
    const value=await prompt('显示比例','百分比',state.prefs.zoom,{ type:'number',min:40,max:200,step:5 });
    if (value != null) setZoom(value);
  },
  pageWidth: () => setZoom((activeCanvas.clientWidth-50)/(dimensions(state.document.layout)[0]*96/25.4)*100),
  onePage: () => setZoom(Math.min((activeCanvas.clientWidth-50)/(dimensions(state.document.layout)[0]*96/25.4),(activeCanvas.clientHeight-34)/(dimensions(state.document.layout)[1]*96/25.4))*100),
  vertical: () => setMode('print'), readMode: () => setMode('read'), printMode: () => setMode('print'), webMode: () => setMode('web'), draftMode: () => setMode('draft'),
  nativeLayout: showOriginalLayout,
  focus: () => { state.focus=!state.focus; renderShell(); },
  ruler: () => setPreference('ruler',!state.prefs.ruler), grid: () => setPreference('grid',!state.prefs.grid), marks: () => setPreference('marks',!state.prefs.marks),
  autosave: () => { setPreference('autosave',!state.prefs.autosave); if (state.prefs.autosave && state.document.dirty && state.document.path) void fileTask(() => saveDocument({ quiet:true })); },
  quickSetting: key => setPreference(key,!state.prefs[key]),
  applyStyles: async () => {
    const styles = [['normal','正文'],['compact','无间隔'],['h1','标题 1'],['h2','标题 2'],['h3','标题 3'],['title','标题'],['subtitle','副标题'],['quote','引用']];
    const value = await prompt('应用样式','样式名','normal',{ options:styles });
    if (value) commands.style(value);
  },
  header: () => beginStory('header'), footer: () => beginStory('footer'),
  endStory, storySection:goStorySection, storyVariant:key=>beginStory(state.headerStory.kind,key), storyOption:toggleStoryVariant, pageNumber:setStoryNumber,
  storyDate:()=>{ const input=$('#story-text'); input.setRangeText(new Date().toLocaleDateString('zh-CN'),input.selectionStart,input.selectionEnd,'end'); setStoryValue(input.value); input.focus(); },
  sectionBreak:insertSection,
  wordCount: wordStats, closePane: () => openPane(''), dismissDialog,
};

async function dispatch(action,arg,target) {
  try { await commands[action]?.(arg,target); } catch (error) { report(error); }
  if (action!=='tab' && action!=='collapseRibbon' && editor && !workspace.hidden && popup.hidden) syncRibbon();
}

document.addEventListener('click',event => {
  const target = event.target.closest('button,[data-action]');
  if (event.target.closest('[data-footnote]') && !target) {
    state.comment = event.target.closest('[data-footnote]').dataset.footnote;
    openPane('notes');
  }
  if (!target || target.disabled) { if (!popup.contains(event.target) && !event.target.closest('.title-search')) hidePopup(); return; }
  if (target.dataset.menu) { menuAt(target.dataset.menu,target); return; }
  if (target.dataset.action) {
    hidePopup();
    void dispatch(target.dataset.action,target.dataset.arg,target);
  }
});

document.addEventListener('mousedown',event=>selectObjectOnCanvas(app,event),true);
document.addEventListener('mousedown',event => {
  keyTips.clear();
  if (event.target.closest('.ribbon button,.popup button,.status-bar button,.tab-strip button,.quick-access button')) event.preventDefault();
});

document.addEventListener('input',event => {
  const target = event.target;
  if (target.id==='navigation-search') {
    state.find.query=target.value; state.navTab='results'; refreshFind();
  } else if (target.id==='replace-text') state.find.replacement=target.value;
  else if (target.id==='file-filter') renderRecent(state,backstage);
  else if (target.id==='zoom') setZoom(target.value);
  else if (target.id==='print-copies') state.printing.copies=target.value;
  else if (target.id==='story-text' && state.headerStory) setStoryValue(target.value);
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
  if (element.dataset.storyOption) { void dispatch('storyOption',element.dataset.storyOption); return; }
  if (element.dataset.toggle) { void dispatch(element.dataset.toggle); return; }
  const key=element.dataset.change;
  if (!key) return;
  const value=element.value;
  if (key==='font') void dispatch('setFont',value);
  else if (key==='fontSize') void dispatch('setFontSize',value);
  else if (key==='theme') setPreference('theme',value);
  else if (key==='recipient') void dispatch('mergeNavigate',`index:${Number(value)-1}`);
  else if (key==='citationStyle') state.citationStyle=value;
  else if (key==='paperSize') setLayout({ size:value });
  else if (key==='paperOrientation') setLayout({ orientation:value });
  else if (key==='printMargin' && value) void dispatch('marginPreset',value);
  else if (key==='tableRowHeight' || key==='tableColumnWidth') void dispatch(key,value);
  else void dispatch('paragraphValue',`${key},${value}`);
});

document.addEventListener('pointerover',event => {
  const element=event.target.closest('.table-grid button');
  if (!element) return;
  $('#table-grid-label').textContent=`${element.dataset.col} × ${element.dataset.row} 表格`;
  for (const cell of $$('.table-grid button')) cell.classList.toggle('grid-selected',Number(cell.dataset.col)<=Number(element.dataset.col)&&Number(cell.dataset.row)<=Number(element.dataset.row));
});

document.addEventListener('keyup',event => keyTips.keyup(event),true);
document.addEventListener('keydown',event => {
  if ($('#dialog').open || event.isComposing) return;
  const stop = () => { event.preventDefault(); event.stopPropagation(); };
  if (keyTips.keydown(event)) { stop(); return; }
  if (event.key==='Escape') {
    if (!popup.hidden) hidePopup();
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
  if (event.altKey&&!event.shiftKey&&!mod&&key==='f10'&&state.open) { stop(); void dispatch('objects'); return; }
  if (mod && !event.altKey && !event.shiftKey && event.target.closest('.tiptap') && inObjectSelection() && ['arrowleft','arrowright','arrowup','arrowdown'].includes(key)) {
    stop(); void dispatch('objectNudge',key.slice(5)); return;
  }
  if(event.altKey&&!event.shiftKey&&!mod&&key==='f8') { stop(); void dispatch('macroList'); return; }
  if(event.altKey&&!event.shiftKey&&!mod&&key==='f11'&&state.open) { stop(); void dispatch('macroVisualBasic'); return; }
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
  const shortcuts = { n:'new',o:'openFromShortcut',s:event.shiftKey?'applyStyles':'save',p:'showPrint',w:'closeDocument',f:'find',h:'replaceDialog',g:'goto',f1:'collapseRibbon',f4:'closeDocument',f12:'open',d:'fontDialog',k:'link' };
  const alignment = { l:'left',e:'center',r:'right',j:'justify' };
  const inText = event.target.closest('.tiptap');
  if (mod&&!event.shiftKey&&!event.altKey&&key==='v'&&inText&&state.prefs.pastePlain) {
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
    if (event.ctrlKey) { event.preventDefault(); setZoom(state.prefs.zoom+(event.deltaY<0?5:-5)); }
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
page.addEventListener('dblclick',event => {
  if (!state.open || event.target.closest('.tiptap,#story-edit')) return;
  if (state.headerStory) { endStory(); return; }
  const bounds = page.getBoundingClientRect();
  const scale = 96/25.4*state.prefs.zoom/100;
  const {top,bottom} = state.document.layout.margins;
  if (event.clientY-bounds.top < top*scale) beginStory('header');
  else if (bounds.bottom-event.clientY < bottom*scale) beginStory('footer');
});
window.addEventListener('resize',syncStatus);
window.addEventListener('blur',() => { if(state.open) documentSync.flush().catch(report); });

const isDocumentFile = file => /\.(doc[xm]|txt)$/i.test(file?.name || '');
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
desktop.onMacroList(items => { state.macros=items; updateMacroIndicators(); });
desktop.onComparison(value => { state.comparison=value; syncRibbon(); });
desktop.onScroll(fraction => {
  const maximum = activeCanvas.scrollHeight-activeCanvas.clientHeight;
  if (maximum<=0) return;
  ignoreRelayedScrollUntil = performance.now()+140;
  activeCanvas.scrollTop = fraction*maximum;
});

async function start() {
  const initial = await desktop.initial();
  state.prefs = { ...defaultPreferences,...initial.settings.preferences };
  state.defaultLayout = state.prefs.defaultLayout || {};
  state.sources = state.prefs.sources || [];
  state.recent = initial.settings.recent || [];
  state.macros = initial.settings.macros || [];
  state.recovery = initial.recovery?.document || null;
  state.recoveryId = initial.recovery?.id || null;
  state.windowId = initial.windowId;
  state.windows = initial.windows;
  state.comparison = initial.comparison;
  paintIcons();
  if (initial.attached) {
    const document = initial.attached.document;
    updateDocument(document,initial.attached);
    if (initial.startup?.pane) openPane(initial.startup.pane);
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

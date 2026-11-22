/**
 * @file layout-galleries.js
 * @brief 生成布局选项卡的纸张、文字、分栏和分隔符图库。
 */
import { escapeHtml as h, lineNumberSettings, marginPresets, paperNames, paperSizes } from './model.js';
import { selectedColumnPreset } from './column-settings.js';
import { menuItems } from './ui.js';

const marginLabels={normal:'常规',narrow:'窄',moderate:'中等',wide:'宽',mirror:'对称'};
const centimeters=value=>Number((Number(value)/10).toFixed(2));

/**
 * @brief 按纸张和边距比例绘制页面缩略图。
 * @param {number} width 缩略图宽度。
 * @param {number} height 缩略图高度。
 * @param {Object} [margins] 边距预览位置。
 * @param {boolean} [mirror] 是否绘制相邻的对称页。
 * @returns {string} 功能区预览的 SVG。
 */
function paperIcon(width,height,margins,mirror=false) {
  /// 边距以细蓝线贯穿页面，对称页展示内外侧的差异。
  const y=(50-height)/2;
  const page=(x,left,right)=>{
    const frame=`<rect x="${x}" y="${y}" width="${width}" height="${height}" fill="var(--panel)" stroke="currentColor" stroke-width="1.1"/>`;
    if (!margins) return frame;
    const top=(margins.top/297)*height;
    const bottom=(margins.bottom/297)*height;
    const x1=x+left/210*width,x2=x+width-right/210*width;
    return frame+`<path d="M${x1} ${y}v${height}M${x2} ${y}v${height}M${x} ${y+top}h${width}M${x} ${y+height-bottom}h${width}" stroke="#287797" fill="none" stroke-width=".8"/>`;
  };
  const pages=mirror?page(4,margins.right,margins.left)+page(4+width+1,margins.left,margins.right):page((56-width)/2,margins?.left,margins?.right);
  return `<svg viewBox="0 0 56 50" class="word-paper-icon" aria-hidden="true">${pages}</svg>`;
}

/**
 * @brief 展示与本机 Word 相同的边距名称、图形和上下左右数值。
 * @param {object} layout 当前节布局。
 * @returns {string} 页边距菜单。
 */
function marginsMenu(layout,lastMargins) {
  /// 根据是否使用镜像边距选择左右或内外的标签。
  const cards=Object.entries(marginPresets).map(([key,margins])=>{
    const mirror=key==='mirror';
    const active=(layout.multiplePages==='mirror')===mirror && Object.keys(margins).every(side=>Math.abs(margins[side]-layout.margins[side])<.2);
    const labels=['上','下',mirror?'内':'左',mirror?'外':'右'];
    const values=['top','bottom','left','right'].map(side=>centimeters(margins[side])+' 厘米');
    const fields=labels.map((label,index)=>`<span>${label}:</span><span>${values[index]}</span>`).join('');
    return `<button class="word-margin-option" type="button" aria-pressed="${active}" data-action="marginPreset" data-arg="${key}">
      ${paperIcon(mirror?20:30,mirror?30:42,margins,mirror)}<div><strong>${marginLabels[key]}</strong><div class="word-margin-figures">${fields}</div></div></button>`;
  });
  /// 自定义预设来自最近一次确认的页边距和装订设置。
  const custom=lastMargins?.margins;
  const currentCustom=custom&&Object.keys(marginPresets.normal).every(side=>Math.abs(custom[side]-layout.margins[side])<.2)&&
    lastMargins.multiplePages===layout.multiplePages&&Number(lastMargins.gutter||0)===Number(layout.gutter||0);
  const customOption=`<button type="button" class="word-margin-option word-margin-custom" data-action="marginPreset" data-arg="custom"
    aria-pressed="${Boolean(currentCustom)}" ${custom?'':'disabled'}>${paperIcon(42,31,custom||marginPresets.normal)}<strong>自定义边距</strong></button>`;
  return cards.join('')+customOption+menuItems([{label:'自定义页边距(A)...',action:'pageSetup'}]);
}

/**
 * @brief 生成滚动纸张列表，并在底部固定其他纸张大小入口。
 * @param {object} layout 当前节的纸张和方向。
 * @returns {string} 纸张大小弹出内容。
 */
function paperSizesMenu(layout) {
  /// 常用纸型使用比例图标，其后的打印规格沿用 Word 的文字行。
  const options=Object.entries(layout.customPaper?{...paperSizes,custom:layout.customPaper}:paperSizes);
  const rows=options.map(([key,[width,height]],index)=>{
    const picture=index<8&&key!=='Statement'?paperIcon(Math.min(26,28*width/height),key==='A3'||key==='Tabloid'?38:30):'<span class="word-paper-icon"></span>';
    return `<button type="button" class="word-paper-option" data-action="layoutValue" data-arg="${h('size,'+key)}" aria-pressed="${layout.size===key}">
      ${picture}<span><strong>${h(paperNames[key]||key)}</strong><small>${centimeters(width)} 厘米 x ${centimeters(height)} 厘米</small></span></button>`;
  });
  return '<div class="word-paper-list">'+rows.join('')+'</div>'+menuItems([{label:'其他纸张大小(A)…',action:'pageSetup',arg:'paper'}]);
}

/**
 * @brief 绘制反映栏宽和文字流向的页面图形。
 * @param {number[]} widths 每栏在缩略图中的宽度比例。
 * @param {boolean} vertical 竖排时按页内上下方向分栏。
 * @returns {string} 可缩放的分栏图标。
 */
function columnsIcon(widths,vertical) {
  /// 以同一组栏宽绘制横排和竖排示意图，各栏之间保留白色间隔。
  let offset=5;
  const lines=widths.map(width=>{
    const end=offset+width;
    const marks=[5,9,13,17].map((line,index)=>`M${offset} ${line}H${end-(index===3?Math.min(2,width/2):0)}`).join('');
    offset=end+2.5;
    return marks;
  }).join('');
  return `<svg viewBox="0 0 32 24" aria-hidden="true"><rect x="2.5" y="1.5" width="27" height="21" fill="var(--panel)" stroke="currentColor"/>
    <path d="${lines}" stroke="#16729b" stroke-width=".85" fill="none" ${vertical?'transform="translate(5 -4) rotate(90 12 12)"':''}/></svg>`;
}

/**
 * @brief 生成分栏图库和高级分栏设置入口。
 * @param {object} layout 当前节的分栏和文字方向。
 * @returns {string} 分栏图库的 HTML。
 */
function columnsMenu(layout) {
  /// 纵向文字使用上下栏标签并随对应方向旋转示意图。
  const vertical=layout.textDirection.startsWith('tb')||layout.textDirection==='btLr';
  const selected=selectedColumnPreset(layout);
  const presets=[['1','一栏',[22]],['2','两栏',[10,10]],['3','三栏',[6,6,6]],
    ['left',vertical?'偏上':'偏左',[6.5,13]],['right',vertical?'偏下':'偏右',[13,6.5]]];
  return presets.map(([key,label,widths])=>`<button type="button" class="word-layout-tile" data-action="layoutValue" data-arg="columns,${key}"
    aria-pressed="${selected===key}"><span class="word-layout-tile-icon">${columnsIcon(widths,vertical)}</span>${label}</button>`).join('')+
    menuItems([null,{label:'高级(A)...',action:'columnsDialog',glyph:'Columns2'}]);
}

/**
 * @brief 生成文字方向缩略图和可用命令。
 * @param {object} layout 当前节的文字方向。
 * @returns {string} 文字方向图库的 HTML。
 */
function writingDirectionMenu(layout) {
  /// 文档正文可横排、竖排或单独旋转中文字符。
  const items=[
    ['lrTb','水平','',0,0],['tbRl','垂直','vertical',0,90],['tbRlV','将所有文字旋转 90°','vertical',90,90,true],
    ['btLr','将所有文字旋转 270°','vertical',-90,-90,true],['lrTbV','将中文字符旋转 270°','',-90,0],
  ];
  const previews=items.map(([value,label,flow,cjk,latin,disabled])=>{
    /// 示例字形按各自语言的方向绘制，箭头沿阅读方向标记。
    const vertical=flow==='vertical';
    const symbol=(x,y,value,rotation)=>`<text x="${x}" y="${y}" transform="rotate(${rotation} ${x} ${y})">${value}</text>`;
    const preview=vertical?symbol(36,11,'文',cjk)+symbol(36,21,'字',cjk)+symbol(22,12,'ABC',latin)+
      '<path d="M21 20v9m-3-3 3 3 3-3" fill="none" stroke="#1584a6"/>' :
      symbol(14,11,'文',cjk)+symbol(28,11,'字',cjk)+symbol(10,27,'ABC',latin);
    return `<button type="button" class="word-layout-tile" data-action="textDirection" data-arg="${value}"
      aria-pressed="${layout.textDirection===value}" ${disabled?'disabled':''}><span class="word-layout-tile-icon"><svg viewBox="0 0 46 34" aria-hidden="true">
      <rect x="1.5" y="1.5" width="43" height="31" fill="var(--panel)" stroke="currentColor"/>${preview}</svg></span>${label}</button>`;
  }).join('');
  return previews+menuItems([null,{label:'文字方向选项(X)...',action:'textDirectionDialog',glyph:'TextCursor'}]);
}

/**
 * @brief 绘制分页、分栏、环绕及分节符的原生语义示意图。
 * @param {string} kind 分隔符类型。
 * @returns {string} 使用文字线和分界线区分的矢量图形。
 */
function breakIcon(kind) {
  /// 红色下方文字表示分隔后的内容，蓝色箭头标记分隔位置。
  const frame=kind==='page'?'M5 2v19h29V2M5 43V26h29v17':kind==='oddPage'||kind==='evenPage'?
    'M5 2v17h29V2M5 43V25h29v18':'M5 2h29v40H5z';
  const dark=({column:'M9 8h9m3-1h10M9 13h8m4 0h10M9 18h8m4 0h8M9 23h8m4 0h8M21 29h9M21 34h7',
    clear:'M9 8h20M9 12h19M9 17h9v12H9zM9 34h20m-20 4h17',nextPage:'M9 9h20m-20 5h22m-22 4h21',
    continuous:'M9 9h20m-20 5h22m-22 4h21',evenPage:'M8 8h7m9 0h7M8 13h4m12 0h7',oddPage:'M8 8h7m9 0h7M8 13h4m12 0h7'})[kind]||'';
  const red=({column:'M8 28h10m-10 5h10m-10 5h8',clear:'M25 15v7h5m-8-3 3 3 3-3M22 28h8',
    nextPage:'M11 28h18m-18 5h16m-16 5h11',continuous:'M9 25h20m-20 5h21m-21 6h14',
    evenPage:'M8 31h7m8 0h7M8 36h6m10 0h7',oddPage:'M8 31h7m8 0h7M8 36h6m10 0h7'})[kind]||'';
  const digit=kind==='evenPage'?'4':kind==='oddPage'?'3':'';
  return `<svg viewBox="0 0 40 45" aria-hidden="true"><path d="${frame}" fill="none" stroke="currentColor"/>
    <path d="${dark}" fill="none" stroke="#777"/><path d="${red}" fill="none" stroke="#d23d37"/>
    <path d="M1 22l3 2-3 2" fill="none" stroke="#177394"/>
    ${digit?`<text x="16" y="14">${digit==='4'?'2':'1'}</text><text x="16" y="38">${digit}</text>`:''}</svg>`;
}

/**
 * @brief 生成带说明文字的分页符和分节符图库。
 * @returns {string} 分隔符图库的 HTML。
 */
function breaksMenu() {
  /// 两组命令分别插入段内或节间的布局控制符。
  const sections=[
    ['分页符',[
      ['page','分页符(P)','标记一页结束与下一页开始的位置。','pageBreak'],
      ['column','分栏符(C)','指示分栏符后面的文字将从下一栏开始。','pageBreak'],
      ['clear','自动换行符(T)','分隔网页上的对象周围的文字，如分隔题注文字与正文。','wrappingBreak'],
    ]],
    ['分节符',[
      ['nextPage','下一页(N)','插入分节符并从下一页上开始新节。','sectionBreak'],
      ['continuous','连续(O)','插入分节符并从同一页上开始新节。','sectionBreak'],
      ['evenPage','偶数页(E)','插入分节符并从下一偶数页上开始新节。','sectionBreak'],
      ['oddPage','奇数页(D)','插入分节符并从下一奇数页上开始新节。','sectionBreak'],
    ]],
  ];
  return sections.map(([label,items])=>`<section aria-label="${label}"><div class="word-layout-menu-heading">${label}</div>
    ${items.map(([key,name,description,action])=>`<button type="button" class="word-layout-tile" data-action="${action}" data-arg="${key}">
      <span class="word-layout-tile-icon">${breakIcon(key)}</span><span class="word-layout-break-description"><strong>${name}</strong>
      <small>${description}</small></span></button>`).join('')}</section>`).join('');
}

/**
 * @brief 生成行号状态与断字相关的紧凑命令菜单。
 * @param {string} name 菜单标识。
 * @param {object} layout 当前文档或节的布局。
 * @param {object} selection 当前段落状态。
 * @returns {string|null} 菜单 HTML 或未匹配标记。
 */
function layoutOptions(name,layout,selection) {
  /// 行号前的勾选反映节的编号模式和当前段落的排除设置。
  if (name==='lineNumbers') {
    const current=layout.lineNumbers?lineNumberSettings(layout).restart:'none';
    const values=[['none','无(N)'],['continuous','连续(C)'],['newPage','每页重新编号(R)'],['newSection','每节重新编号(E)']];
    return menuItems(values.map(([key,label])=>({label,action:'lineNumberMode',arg:key,active:key===current})).concat([
      {label:'取消用于当前段落(S)',action:'suppressLineNumbers',active:Boolean(selection.suppressLineNumbers)},null,
      {label:'行编号选项(L)...',action:'pageSetup',arg:'pageLayout'},
    ]));
  }
  /// 自动断字的勾选来自文档设置，手动操作进入逐个断字流程。
  if (name==='hyphenation') return menuItems([
    {label:'无(N)',action:'hyphenationMode',arg:'none',active:!layout.hyphens},
    {label:'自动(U)',action:'hyphenationMode',arg:'auto',active:layout.hyphens},
    {label:'手动(M)',action:'manualHyphenation'},null,
    {label:'断字选项(H)...',action:'hyphenationDialog',glyph:'Baseline'},
  ]);
  return null;
}

/**
 * @brief 选择布局选项卡的页面图库。
 * @param {string} name 菜单标识。
 * @param {object} layout 当前节布局。
 * @param {object} selection 当前段落选区。
 * @param {object} preferences 页面图库保存的本地预设。
 * @returns {string|null} 匹配的布局图库。
 */
export function layoutGallery(name,layout,selection,preferences) {
  /// 页边距和纸型复用对话框的数据及布局参数。
  if (name==='margins') return marginsMenu(layout,preferences.lastMargins);
  if (name==='size') return paperSizesMenu(layout);
  if (name==='columns') return columnsMenu(layout);
  if (name==='breaks') return breaksMenu();
  if (name==='writingDirection') return writingDirectionMenu(layout);
  if (name==='orientation') return [['portrait','纵向(P)',22,31],['landscape','横向(L)',32,23]].map(([key,label,width,height])=>
    `<button type="button" class="word-paper-orientation" data-action="layoutValue" data-arg="orientation,${key}" aria-pressed="${layout.orientation===key}">
      ${paperIcon(width,height)}<span>${label}</span></button>`).join('');
  return layoutOptions(name,layout,selection);
}

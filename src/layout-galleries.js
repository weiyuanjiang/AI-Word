/**
 * @file layout-galleries.js
 * @brief 生成布局选项卡的纸张、文字、分栏和分隔符图库。
 */
import { escapeHtml as h, lineNumberSettings, marginPresets, paperNames, paperSizes } from './model.js';
import { selectedColumnPreset } from './column-settings.js';
import { menuItems, wordMenuLabel } from './ui.js';

const marginLabels={normal:'常规',narrow:'窄',moderate:'中等',wide:'宽',mirror:'对称'};
/** @brief 按本机界面的两位小数显示毫米来源的边距。 */
const centimeters=value=>Math.round(Number(value)*10)/100;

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
  /**
   * @brief 统一显示常用边距和最近设置的四个方向及厘米值。
   * @param {object} margins 当前边距数值，单位为毫米。
   * @param {boolean} mirror 是否为镜像版式。
   * @returns {string} 两行边距读数。
   */
  function figures(margins,mirror) {
    /// 镜像版式以页内和页外标识装订位置。
    const labels=['上','下',mirror?'内':'左',mirror?'外':'右'];
    const fields=['top','bottom','left','right'].map((side,index)=>
      `<span>${labels[index]}:</span><span>${centimeters(margins[side])} 厘米</span>`).join('');
    return `<div class="word-margin-figures">${fields}</div>`;
  }
  /// 根据是否使用镜像边距选择左右或内外的标签。
  const cards=Object.entries(marginPresets).map(([key,margins],index)=>{
    const mirror=key==='mirror';
    const active=(layout.multiplePages==='mirror')===mirror && Object.keys(margins).every(side=>Math.abs(margins[side]-layout.margins[side])<.2);
    return `<button class="word-margin-option" type="button" aria-pressed="${active}" data-action="marginPreset" data-arg="${key}">
      <span class="word-paper-icon word-margin-preview" style="--word-margin-preview-y:${-50*index}px" aria-hidden="true"></span>
      <div><strong>${marginLabels[key]}</strong>${figures(margins,mirror)}</div></button>`;
  });
  /// 自定义预设来自最近一次确认的页边距和装订设置。
  const custom=lastMargins?.margins;
  const currentCustom=custom&&Object.keys(marginPresets.normal).every(side=>Math.abs(custom[side]-layout.margins[side])<.2)&&
    lastMargins.multiplePages===layout.multiplePages&&Number(lastMargins.gutter||0)===Number(layout.gutter||0);
  /// 最近使用的自定义边距可直接应用，在常用预设上方展示。
  const customOption=custom?`<button type="button" class="word-margin-option word-margin-custom" data-action="marginPreset" data-arg="custom"
    aria-pressed="${Boolean(currentCustom)}"><span class="word-paper-icon word-margin-preview" aria-hidden="true"></span>
    <div><strong>上次的自定义设置</strong>
    ${figures(custom,lastMargins.multiplePages==='mirror')}</div></button>`:'';
  return customOption+cards.join('')+menuItems([{label:'自定义页边距(A)…',action:'pageSetup'}]);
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
 * @brief 为竖排正文绘制对应栏宽的预览。
 * @param {number[]} widths 每栏在缩略图中的宽度比例。
 * @returns {string} 可缩放的分栏图标。
 */
function verticalColumnsIcon(widths) {
  /// 将栏目文字线转到竖排阅读方向，保持预设中的栏宽比例。
  let offset=5;
  const lines=widths.map(width=>{
    const end=offset+width;
    const marks=[5,9,13,17].map((line,index)=>`M${offset} ${line}H${end-(index===3?Math.min(2,width/2):0)}`).join('');
    offset=end+2.5;
    return marks;
  }).join('');
  return `<svg viewBox="0 0 32 24" aria-hidden="true"><rect x="2.5" y="1.5" width="27" height="21" fill="var(--panel)" stroke="currentColor"/>
    <path d="${lines}" stroke="#16729b" stroke-width=".85" fill="none" transform="translate(5 -4) rotate(90 12 12)"/></svg>`;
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
  return presets.map(([key,label,widths],index)=>{
    /// 横排沿用本机图库画框，竖排预览按纵向栏目重新绘制。
    const preview=vertical?verticalColumnsIcon(widths):
      `<span class="word-menu-art word-columns-preview" style="--word-menu-art-y:${-40*index}px"></span>`;
    return `<button type="button" class="word-layout-tile" data-action="layoutValue" data-arg="columns,${key}" aria-pressed="${selected===key}">
      <span class="word-layout-tile-icon" aria-hidden="true">${preview}</span><span class="word-menu-caption">${label}</span></button>`;
  }).join('')+
    menuItems([null,{label:'更多栏(C)...',action:'columnsDialog',glyph:'Columns2'}]);
}

/**
 * @brief 生成文字方向缩略图和可用命令。
 * @param {object} layout 当前节的文字方向。
 * @returns {string} 文字方向图库的 HTML。
 */
function writingDirectionMenu(layout) {
  /// 图集按本机菜单顺序保存预览，文本和按钮仍使用文档的当前方向。
  const items=[
    ['lrTb','水平'],['tbRl','垂直'],['tbRlV','将所有文字旋转 90°',true],
    ['btLr','将所有文字旋转 270°',true],['lrTbV','将中文字符旋转 270°'],
  ];
  const previews=items.map(([value,label,disabled],index)=>
    `<button type="button" class="word-layout-tile" data-action="textDirection" data-arg="${value}"
      aria-pressed="${layout.textDirection===value}" ${disabled?'disabled':''}>
      <span class="word-layout-tile-icon" aria-hidden="true"><span class="word-writing-direction-preview"
      style="--word-direction-preview-y:${-34*index}px"></span></span>${label}</button>`).join('');
  return previews+menuItems([null,{label:'文字方向选项(X)...',action:'textDirectionDialog',glyph:'TextCursor'}]);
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
      ['nextPage','下一页(N)','插入分节符并在下一页上开始新节。','sectionBreak'],
      ['continuous','连续(O)','插入分节符并在同一页上开始新节。','sectionBreak'],
      ['evenPage','偶数页(E)','插入分节符并在下一偶数页上开始新节。','sectionBreak'],
      ['oddPage','奇数页(D)','插入分节符并在下一奇数页上开始新节。','sectionBreak'],
    ]],
  ];
  return sections.map(([label,items],section)=>`<section aria-label="${label}"><div class="word-layout-menu-heading">${label}</div>
    ${items.map(([key,name,description,action],index)=>{
      /// 分隔符保留说明区域、正文标签和各命令的助记键。
      const {caption,access}=wordMenuLabel(name);
      const previewOffset=200+52*(section*3+index);
      return `<button type="button" class="word-layout-tile" data-action="${action}" data-arg="${key}"${access}>
        <span class="word-layout-tile-icon" aria-hidden="true"><span class="word-menu-art word-break-menu-preview" style="--word-menu-art-y:${-previewOffset}px"></span></span>
        <span class="word-layout-break-description"><strong class="word-menu-caption">${caption}</strong>
        <small>${description}</small></span></button>`;
    }).join('')}</section>`).join('');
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
    const values=[['none','无(N)'],['continuous','连续(C)'],['newPage','每页重编行号(R)'],['newSection','每节重编行号(E)']];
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
  if (name==='orientation') return [['portrait','纵向(P)',22,31],['landscape','横向(L)',32,23]].map(([key,label,width,height])=>{
    /// 两种纸张方向通过可见助记字母调用相同的页面布局命令。
    const {caption,access}=wordMenuLabel(label);
    return `<button type="button" class="word-paper-orientation" data-action="layoutValue" data-arg="orientation,${key}" aria-pressed="${layout.orientation===key}"${access}>
      ${paperIcon(width,height)}<span class="word-menu-caption">${caption}</span></button>`;
  }).join('');
  return layoutOptions(name,layout,selection);
}

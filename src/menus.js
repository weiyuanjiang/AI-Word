import { drawingGridSettings, escapeHtml as h } from './model.js';
import { icon, menuItems } from './ui.js';
import { styles } from './ribbon.js';
import { paragraphGallery } from './paragraph-galleries.js';
import { underlineGallery } from './word-underline.js';
import { textEffectMenu } from './text-effect-gallery.js';
import { layoutGallery } from './layout-galleries.js';
import { wordDesignColors, wordDesignMenu } from './word-design.js';
import { chartFormattingMenu } from './chart-tools.js';
import { tableStyleMenu } from './table-design.js';
import { wordModelMenu } from './word-model-tools.js';
import { wordEquationMenu } from './word-equation-tools.js';
import { wordInkMenu } from './word-ink-tools.js';
import { wordContentControlMenu } from './word-content-control-tools.js';
import { comparisonMenu } from './word-comparison-dialog.js';
import { quickStyleChoices, quickStyleTile } from './word-quick-styles.js';
import { wordQuickAccessCommands, wordQuickAccessVisible } from './word-ui-preferences.js';

const entry = (label, action, arg, glyph, detail) => ({ label, action, arg, glyph, detail });
const nested = (label, menu, glyph) => ({ label, menu, glyph });
const checked = (item, active) => ({ ...item, active });
const themeColors = ['#ffffff','#000000','#e7e6e6','#44546a','#5b9bd5','#ed7d31','#a5a5a5','#ffc000','#4472c4','#70ad47',
  '#f2f2f2','#7f7f7f','#d0cece','#d6dce4','#deeaf6','#fbe5d5','#ededed','#fff2cc','#dae3f3','#e2efd9',
  '#d9d9d9','#595959','#aeabab','#adb9ca','#bdd7ee','#f8cbad','#dbdbdb','#ffe599','#b4c6e7','#c5e0b3',
  '#c00000','#ff0000','#ffc000','#ffff00','#92d050','#00b050','#00b0f0','#0070c0','#002060','#7030a0'];
const highColors = ['#ffff00','#00ff00','#00ffff','#ff00ff','#0000ff','#ff0000','#000080','#008080','#008000','#800080','#800000','#808000','#808080','#c0c0c0','#000000'];

/**
 * @brief 为主题颜色生成接近 Word 配色表的浅色和深色变体。
 * @param {string} color 六位十六进制颜色。
 * @param {number} amount 正值向白色混合，负值向黑色混合。
 * @returns {string} 生成的十六进制颜色。
 */
function tintColor(color,amount) {
  /// 将红、绿、蓝通道分别与目标颜色混合。
  const parts=color.slice(1).match(/../g).map(value=>parseInt(value,16));
  const target=amount>0?255:0;
  return `#${parts.map(value=>Math.round(value+(target-value)*Math.abs(amount)).toString(16).padStart(2,'0')).join('')}`;
}

/**
 * @brief 按色板顺序生成十列基础色及其亮度变体。
 * @param {string[]} palette Office 主题颜色。
 * @returns {string[]} 功能区颜色图库的单元格颜色。
 */
function themeRows(palette) {
  /// Word 由浅背景、深文字和六种强调色开始显示颜色列。
  const cells=[palette[1],palette[0],palette[3],palette[2],...palette.slice(4)];
  return [...cells,...[.8,.6,.4,-.25,-.5].flatMap(amount=>cells.map(color=>tintColor(color,amount)))];
}

/**
 * @brief 计算背景色与文字色的可读性对比度。
 * @param {string} first 第一种颜色。
 * @param {string} second 第二种颜色。
 * @returns {number} 两种颜色的相对对比度。
 */
function contrastRatio(first,second) {
  /// 使用线性化的 RGB 亮度比较文字和背景。
  const luminance=color=>color.slice(1).match(/../g).map(value=>parseInt(value,16)/255)
    .map(value=>value<=0.04045?value/12.92:((value+0.055)/1.055)**2.4)
    .reduce((total,value,index)=>total+value*[0.2126,0.7152,0.0722][index],0);
  const a=luminance(first),b=luminance(second);
  return (Math.max(a,b)+0.05)/(Math.min(a,b)+0.05);
}

/**
 * @brief 生成段落底纹颜色库和高对比度筛选开关。
 * @param {object} state 应用状态。
 * @param {object} selection 当前文字颜色。
 * @returns {string} 底纹颜色库 HTML。
 */
function paragraphShadingMenu(state,selection) {
  /// 主题颜色按颜色列排列，标准色单独放在下方。
  const variants=themeRows(wordDesignColors(state.document.layout));
  const standard=['#c00000','#ff0000','#ffc000','#ffff00','#92d050','#00b050','#00b0f0','#0070c0','#002060','#7030a0'];
  const foreground=/^#[a-f\d]{6}$/i.test(selection.textColor || '')?selection.textColor:'#000000';
  const buttons=colors=>colors.map(value=>`<button type="button" class="color-cell" style="--swatch:${value}" data-action="shade" data-arg="${value}" title="${value}" aria-label="${value}" ${state.shadeHighContrast && contrastRatio(value,foreground)<4.5?'disabled':''}></button>`).join('');
  return `<label class="word-contrast-filter">仅限高对比度 <input type="checkbox" data-shade-contrast ${state.shadeHighContrast?'checked':''}></label>
    <div class="popup-title">主题颜色</div><div class="color-grid">${buttons(variants)}</div>
    <div class="popup-title">标准色</div><div class="color-grid">${buttons(standard)}</div>
    ${menuItems([entry('无颜色','shade','none','Ban'),entry('其他颜色…','customColor','shade','Palette')])}`;
}

export function colorMenu(key, title, colors = themeColors) {
  /// 字体与下划线使用自动色，背景类命令使用无颜色。
  const automatic=['fontColor','underlineColor'].includes(key);
  return `<div class="popup-title">${title}</div><div class="color-grid">${colors.map(value => `<button type="button" class="color-cell" style="--swatch:${value}" data-action="${key}" data-arg="${value}" title="${value}" aria-label="${value}"></button>`).join('')}</div>${menuItems([entry(automatic ? '自动' : '无颜色',key,'none','Ban'),entry('其他颜色…','customColor',key,'Palette')])}`;
}

/**
 * @brief 生成下划线线型的图形预览和字体对话框入口。
 * @param {object} selection 当前选区的下划线样式。
 * @returns {string} 下划线下拉菜单。
 */
function underlineMenu(selection) {
  /// 使用路径绘制点线、划线与波浪线，图形和名称分别供视觉及辅助技术使用。
  const dash={dotted:'1 3',dash:'5 3',dotDash:'6 3 1 3',dotDotDash:'6 3 1 3 1 3'};
  const wave=Array.from({length:19},(_,index)=>`${8*index+1} ${index%2?8:2}`).join(' ');
  const active=selection.underlineStyle || 'none';
  return '<div class="word-underline-choices">'+underlineGallery.map(([value,label])=>{
    const path=value==='wave' ? 'M'+wave : value==='double' ? 'M2 3H144M2 7H144' : 'M2 5H144';
    const sample=value==='none' ? '<span>无</span>' : `<svg viewBox="0 0 146 10" aria-hidden="true"><path d="${path}" fill="none" stroke="currentColor" stroke-width="${value==='thick'?2:1}" stroke-dasharray="${dash[value]||'none'}"/></svg>`;
    return `<button type="button" data-action="underlineStyle" data-arg="${value}" title="${label}" aria-label="${label}" aria-pressed="${value===active}">${sample}</button>`;
  }).join('')+'</div>'+menuItems([null,entry('其他下划线…','fontDialog','underline'),nested('下划线颜色','underlineColor','Underline')]);
}

/**
 * @brief 生成七列六行的表格选择网格和其他插入命令。
 * @param {object} selection 当前选区的文本可用状态。
 * @returns {string} 表格下拉菜单。
 */
export function tableGrid(selection) {
  /// 根据网格位置确定行列数，文本转换仅在选中内容时启用。
  return `<div class="popup-title" id="table-grid-label">插入表格</div><div class="table-grid">${Array.from({ length: 42 }, (_, index) => {
    const col = index % 7 + 1, row = Math.floor(index / 7) + 1;
    return `<button type="button" data-action="insertGrid" data-arg="${row},${col}" data-row="${row}" data-col="${col}" aria-label="${col} 列 ${row} 行"></button>`;
  }).join('')}</div>${menuItems([entry('插入表格(I)…','tableDialog',null,'Table'),entry('绘制表格(D)','drawTable',null,'Table2'),
    {...entry('文本转换成表格(V)…','textConvertTable',null,'TableProperties'),disabled:!selection.hasTextSelection},
    entry('Excel 电子表格(X)','insertOleWorksheet',null,'Table'),nested('快速表格(T)','quickTables','Table')])}`;
}

function symbolMenu(chars, title) {
  return `<div class="popup-title">${title}</div><div class="symbol-grid">${chars.split(' ').map(value => `<button type="button" data-action="insertText" data-arg="${h(value)}" aria-label="${h(value)}">${h(value)}</button>`).join('')}</div>${menuItems([entry('其他符号…','moreSymbol',null,'Omega')])}`;
}

export function menuContent(name,state,layout=state.document.layout,selection={}) {
  /// 排列选项根据浮动对象数量、对齐基准及当前绘图配置启用。
  if (name==='objectAlign') {
    const count=state.objectGroup?.floatingCount||0;
    const scope=state.objectAlignScope||(count>1?'selected':'margin');
    const drawing=drawingGridSettings(layout.drawingGrid||state.prefs.drawingGrid);
    const labels=['左对齐(L)','水平居中(C)','右对齐(R)','顶端对齐(T)','垂直居中(M)','底端对齐(B)','横向分布(H)','纵向分布(V)'];
    const align=['left','center','right','top','middle','bottom','distribute-horizontal','distribute-vertical'];
    const glyphs=['AlignLeft','AlignCenter','AlignRight','AlignStartVertical','AlignCenterVertical','AlignEndVertical','AlignHorizontalSpaceAround','AlignVerticalSpaceAround'];
    return menuItems(align.map((key,index)=>({...entry(labels[index],'objectAlign',key,glyphs[index]),disabled:count<(index<6?1:3)})).concat([
      null,checked(entry('对齐页面(P)','objectAlignScope','page'),scope==='page'),
      checked(entry('对齐边距(A)','objectAlignScope','margin'),scope==='margin'),
      {...checked(entry('对齐所选对象(O)','objectAlignScope','selected'),scope==='selected'),disabled:count<2},
      null,checked(entry('使用对齐参考线(U)','drawingGuides'),drawing.guides),
      checked(entry('查看网格线(S)','grid'),Boolean(state.prefs.grid)),entry('网格设置(G)…','drawingGrid',null,'Grid2X2'),
    ]));
  }
  /// 模型来源和视图菜单共用当前选中模型的预览。
  const modelMenu=wordModelMenu(name,selection.model3D);
  if (modelMenu) return modelMenu;
  /// 比较结果可以打开原始和修订文档，普通文档中的来源命令呈禁用状态。
  const compared=comparisonMenu(name,state);
  if (compared) return compared;
  /// 表格样式采用所选表格的显示条件和整份文档的主题颜色。
  if (name==='tableStyles') return tableStyleMenu(selection.tableDesign,wordDesignColors(state.document.layout));
  /// 图表设计菜单读取当前对象模型，随选择更新元素状态。
  const chartMenu=chartFormattingMenu(name,selection.chartModel);
  if (chartMenu) return chartMenu;
  /// 设计和颜色图库使用整份文档当前的主题色、字体和样式集。
  const designGallery=wordDesignMenu(name,state.document.layout,state.prefs);
  if (designGallery) return designGallery;
  /// 字符效果菜单可从文字工具中打开各自的级联图库。
  const textEffects=textEffectMenu(name);
  if (textEffects) return textEffects;
  /// 布局图库展示纸型预览和数值，底部接入对应的页面设置选项卡。
  const pageGallery=layoutGallery(name,layout,selection,state.prefs);
  if (pageGallery) return pageGallery;
  /// 列表图库使用独立渲染器，保持项目符号与编号预览的原生布局。
  const gallery = paragraphGallery(name,selection);
  if (gallery) return gallery;
  if (name==='shade') return paragraphShadingMenu(state,selection);
  const colors = { fontColor:'主题颜色',underlineColor:'主题颜色',highlight:'文本突出显示颜色',pageColor:'页面颜色',tableShade:'表格底纹',pictureBorder:'图片边框' };
  if (colors[name]) return colorMenu(name, colors[name], name === 'highlight' ? highColors :
    layout.themeColors||layout.wordThemeColors||layout.theme!=='office'?themeRows(wordDesignColors(state.document.layout)):themeColors);
  if (name === 'insertTable') return tableGrid(selection);
  if (name==='styles') {
    /// 样式菜单按文档样式顺序显示预览，底部指令处理创建、清除和应用操作。
    const tiles=(selection.ribbonStyles||quickStyleChoices(state.document.nativeStyles)).map(style=>
      quickStyleTile(style,selection.activeQuickStyle,!selection.canEdit||style.blocked));
    const commands=[entry('创建样式(S)','newQuickStyle',null,'Type'),
      entry('清除格式(C)','clearFormat',null,'Eraser'),entry('应用样式(A)…','applyStyles',null,'Type'),
      entry('管理样式(M)…','manageStyles',null,'Settings')]
      .map(command=>({...command,disabled:!selection.canEdit}));
    return `<div class="word-quick-style-grid">${tiles.join('')}</div><div class="word-quick-style-commands">${menuItems(commands)}</div>`;
  }
  if (name==='editing') {
    /// 折叠编辑组复用主查找与高级查找的分割命中区域。
    return `<div class="word-edit-dropdown-row">
      ${menuItems([entry('查找','find',null,'Search')])}
      <button type="button" class="menu-item word-edit-dropdown-arrow" data-menu="search"
        title="查找选项" aria-label="查找选项" aria-haspopup="menu" aria-expanded="false">${icon('ChevronDown','chevron')}</button>
      </div>${menuItems([entry('替换','replaceDialog',null,'Replace'),nested('选择','select','MousePointer2')])}
      <div class="word-edit-dropdown-name">编辑</div>`;
  }
  /// 下划线分割按钮展示线型图例，并可展开独立颜色库。
  if (name === 'underlineStyles') return underlineMenu(selection);
  if (name === 'paste') return `<div class="word-paste-caption">粘贴选项:</div>
    <div class="word-paste-choices">
      <button type="button" data-action="clipboard" data-arg="pasteSource" title="保留源格式" aria-label="粘贴"><i data-icon="Clipboard" aria-hidden="true"></i></button>
      <button type="button" data-action="pasteText" title="只保留文本" aria-label="只保留文本"><i data-icon="ClipboardType" aria-hidden="true"></i></button>
    </div>${menuItems([null,entry('选择性粘贴(S)…','pasteSpecial'),entry('设置默认粘贴(A)…','pasteSettings')])}`;
  if (name === 'symbols') return symbolMenu('© ® ™ € ¥ £ ° ± × ÷ ≤ ≥ ≠ ≈ ∑ ∞ ∂ Ω α β γ δ λ μ π √ ∫ … — → ← ✓ ★ ※ ℃ ① ② ③', '符号');
  /// 公式图库与结构菜单插入原生公式，数学字符仍位于符号菜单。
  const equation = wordEquationMenu(name);
  if (equation) return equation;
  /// 颜色及线宽设置用于本地画笔，不依赖帐户状态。
  const ink = wordInkMenu(name);
  if (ink) return ink;
  /// 开发工具的本地控件菜单独立于宏和外部组件。
  const contentControls=wordContentControlMenu(name);
  if(contentControls) return contentControls;
  if(name==='quick') {
    /// 本地命令沿用 Word 的勾选和分隔布局，按当前工具栏状态显示。
    return '<div class="popup-title">自定义快速访问工具栏</div>'+menuItems([
      ...wordQuickAccessCommands.map(command=>checked(entry(command[1],'quickSetting',command[0]),wordQuickAccessVisible(state.prefs,command))),
      null,entry('其他命令(M)…','options','快速访问工具栏'),
      entry(state.prefs.quickBelowRibbon?'在功能区上方显示(S)':'在功能区下方显示(S)','quickPlacement'),
      entry('隐藏快速访问工具栏(H)','showQuickAccess','hide'),
    ]);
  }
  if(name==='documentTitle') {
    /// 保存的文件可原地重命名，其位置支持在资源管理器中打开。
    const location=String(state.document.path||'').replace(/[\\/][^\\/]+$/,'');
    return `<form id="word-title-form" class="word-title-form">
      <label for="word-title-name">文件名</label>
      <input id="word-title-name" name="name" value="${h(state.document.title)}" maxlength="200" required>
      <label for="word-title-location">位置</label>
      <button id="word-title-location" type="button" data-action="showFileLocation" title="${h(location)}">${icon('FolderOpen')}<span>${h(location)}</span></button>
      </form>`;
  }
  if(name==='undoHistory') {
    /// 每个列表项可一次撤消从最近纪录到所选纪录之间的操作。
    const total=Math.min(20,selection.undoCount||0);
    return '<div class="popup-title">撤消操作</div>'+menuItems(
      Array.from({length:total},(_,index)=>entry(`撤消 ${index+1} 项操作`,'undoSteps',String(index+1))));
  }
  const menu = {
    quickTouch:[checked(entry('鼠标','touchMode','mouse','MousePointer2'),!state.prefs.touchMode),
      checked(entry('触摸','touchMode','touch','Hand'),state.prefs.touchMode)],
    ribbonDisplay:[checked(entry('始终显示功能区','ribbonVisibility','visible'),!state.collapsed),
      checked(entry('仅显示选项卡','ribbonVisibility','tabs'),state.collapsed),null,
      entry(state.prefs.quickHidden?'显示快速访问工具栏':'隐藏快速访问工具栏','showQuickAccess',state.prefs.quickHidden?'show':'hide')],
    editingMode: [checked(entry('编辑','printMode',null,'Pencil'),state.mode==='print'), checked(entry('审阅','startReview',null,'FilePenLine'),state.tracking),checked(entry('查看','readMode',null,'Eye'),state.mode==='read')],
    headingLevels: styles.slice(2,5).map(([key,label]) => entry(label,'style',key,'Heading')),
    case: [entry('句首字母大写','letterCase','sentence'),entry('小写','letterCase','lower'),entry('大写','letterCase','upper'),entry('每个单词首字母大写','letterCase','title'),entry('切换大小写','letterCase','toggle')],
    /// 图表元素可通过设计选项卡独立开启或关闭。
    spacing: [1,1.15,1.5,2,2.5,3].map(value => checked(entry(value.toFixed(value === 1.15 ? 2 : 1),'paragraphValue',`lineHeight,${value}`),Number(selection.lineHeight || 1.16)===value)).concat([
      null,entry('行距选项…','paragraphDialog'),null,
      entry(selection.spaceBefore>0?'删除段前间距':'增加段前间距','paragraphSpacing','before','ListPlus'),
      entry(selection.spaceAfter===0?'增加段后间距':'删除段后间距','paragraphSpacing','after','ListMinus')]),
    listLevel: Array.from({length:9},(_,index)=>checked(entry(`级别 ${index+1}`,'listLevel',String(index),'ListTree'),selection.listLevel===index)),
    asianLayout: [
      entry('纵横混排…','verticalMix',null,'Type'),
      entry('合并字符…','mergeCharacters',null,'Type'),
      entry('双行合一…','twoLines',null,'Type'),
      {...entry('调整宽度…','fitText',null,'MoveHorizontal'),disabled:!selection.hasTextSelection},
      nested('字符缩放','characterScale','MoveHorizontal'),
    ],
    characterScale: [200,150,100,90,80,66,50,33].map(value=>checked(entry(`${value}%`,'characterScale',String(value)),Number(selection.textScale || 100)===value))
      .concat([null,entry('其他…','characterScale','other')]),
    borders: [entry('下框线','paragraphBorder','bottom','PanelBottom'),entry('上框线','paragraphBorder','top','PanelTop'),
      entry('左框线','paragraphBorder','left','PanelLeft'),entry('右框线','paragraphBorder','right','PanelRight'),null,
      entry('无框线','paragraphBorder','none','SquareDashed'),entry('所有框线','paragraphBorder','all','Grid2X2'),
      entry('外侧框线','paragraphBorder','outside','Square'),entry('内部框线','paragraphBorder','inside','Grid2X2'),null,
      entry('内部横框线','paragraphBorder','insideH','Rows2'),entry('内部竖框线','paragraphBorder','insideV','Columns2'),null,
      entry('横线','horizontal',null,'Minus'),entry('边框和底纹…','paragraphBorderDialog',null,'Grid2X2')],
    select: [entry('全选','selectAll',null,'MousePointer2'),entry('选择对象','selectObjects',null,'MousePointer2'),
      entry('选择窗格…','objects',null,'Layers')],
    cover: [entry('空白封面','cover','plain','File'),entry('标题封面','cover','title','FileText')],
    pictures: [entry('此设备…','picture',null,'Image'),entry('从剪贴板粘贴','clipboard','paste','Clipboard')],
    shapes: ['矩形','圆角矩形','椭圆','箭头','直线','三角形'].map((label,index) => entry(label,'shape',String(index),['Square','SquareRoundCorner','Circle','ArrowRight','Minus','Triangle'][index])),
    links: [entry('插入链接…','link',null,'Link2'),entry('书签…','bookmark',null,'Bookmark'),entry('交叉引用…','crossReference',null,'ExternalLink')],
    parts: [entry('文档标题','insertTitle',null,'Type'),entry('域…','wordFieldDialog',null,'CodeXml'),entry('日期和时间…','dateTime',null,'CalendarDays')],
    headers: [entry('编辑页眉…','header',null,'PanelTop'),entry('删除页眉','setStory','header','Trash2')],
    footers: [entry('编辑页脚…','footer',null,'PanelBottom'),entry('删除页脚','setStory','footer','Trash2')],
    pageNumbers: [entry('页面顶端','pageNumber','header','PanelTop'),entry('页面底端','pageNumber','footer','PanelBottom'),entry('删除页码','pageNumber','none','Trash2')],
    textBox: [entry('简单文本框','textBox',null,'TextCursorInput'),entry('引用文本框','textBox','quote','Quote')],
    wordArt: [entry('蓝色标题','artWord','#2f5496','Type'),entry('橙色标题','artWord','#c55a11','Type'),entry('灰色标题','artWord','#595959','Type')],
    insertObject:[entry('Microsoft Excel 工作表…','insertOleWorksheet',null,'SquareStack'),entry('文件中的文字…','insertFileText',null,'FileText'),entry('插入图片...','picture',null,'Image')],
    objectPosition:['top','middle','bottom'].flatMap((y,row)=>['left','center','right'].map((x,col)=>entry(`${['顶部','中间','底部'][row]}${['靠左','居中','靠右'][col]}`,'objectPosition',`${y}-${x}`,'PanelTop'))).concat([null,entry('其他布局选项…','objectLayout',null,'Settings')]),
    objectWrap:[
      ...[['嵌入型','inline','Pilcrow'],['四周型','square','SquareDashed'],['紧密型','tight','TextWrap'],['穿越型','through','BetweenHorizontalEnd'],
        ['上下型','topAndBottom','SeparatorHorizontal'],['衬于文字下方','behind','Layers'],['浮于文字上方','inFront','SquareStack']]
        .map(([label,value,glyph])=>checked(entry(label,'wrapObject',value,glyph),state.objectWrapMode===value)),
      null,{...entry('编辑环绕顶点','editWrapPoints',null,'Spline'),disabled:!state.objectWrapMode||state.objectWrapMode==='inline'},
      entry('其他布局选项…','objectLayout',null,'Settings'),
    ],
    objectGroup:[
      {...entry('组合','groupObjects',null,'Group'),disabled:!state.objectGroup?.group},
      {...entry('取消组合','ungroupObjects',null,'Ungroup'),disabled:!state.objectGroup?.ungroup},
      {...entry('重新组合','regroupObjects',null,'Group'),disabled:!state.objectGroup?.regroup},
    ],
    objectForward:[entry('上移一层','objectLayer','forward','Layers'),entry('置于顶层','objectLayer','front','ArrowUpToLine'),entry('浮于文字上方','objectLayer','frontText','SquareStack')],
    objectBackward:[entry('下移一层','objectLayer','backward','Layers2'),entry('置于底层','objectLayer','back','ArrowDownToLine'),entry('衬于文字下方','objectLayer','behindText','SquareStack')],
    rotate: [entry('向右旋转 90°','rotateObject','90','RotateCw'),entry('向左旋转 90°','rotateObject','-90','RotateCcw'),entry('垂直翻转','rotateObject','flipVertical','FlipVertical'),entry('水平翻转','rotateObject','flipHorizontal','FlipHorizontal'),null,entry('其他旋转选项…','objectLayout',null,'Settings')],
    macros:[entry('查看宏','macroList',null,'SquareCode'),state.macroStatus?entry('停止录制','macroStop',null,'Square'):entry('录制宏…','macroRecord',null,'CircleDot'),...(state.macroStatus?[entry(state.macroStatus==='paused'?'继续录制':'暂停录制','macroPause',null,'Pause')]:[]),entry('Visual Basic','macroVisualBasic',null,'Code2','Alt+F11')],
    watermarks: [entry('机密','layoutValue','watermark,机密','Stamp'),entry('草稿','layoutValue','watermark,草稿','Stamp'),entry('自定义水印…','watermark',null,'Pencil'),entry('删除水印','layoutValue','watermark,','Trash2')],
    toc: [entry('自动目录','insertToc',null,'ListTree'),entry('更新目录','updateToc',null,'FileCheck'),entry('移除目录','removeToc',null,'Trash2')],
    /// 目录、脚注、书目和审阅使用独立菜单，显示当前的取值和可用命令。
    nextNotes:[entry('下一条脚注','nextNote','footnote,1'),entry('上一条脚注','nextNote','footnote,-1'),null,
      entry('下一条尾注','nextNote','endnote,1'),entry('上一条尾注','nextNote','endnote,-1')],
    citation:[...state.sources.map((source,index)=>entry(source.title,'citeSource',index,'BookOpen',source.author)),null,
      entry('添加新源…','citation',null,'BookPlus'),entry('管理源…','sources',null,'Library')],
    bibliographyMenu:[entry('书目','bibliography','书目','BookOpen'),entry('引用文献','bibliography','引用文献','Library'),
      entry('参考文献','bibliography','参考文献','BookOpen'),null,entry('插入书目','bibliography','entries','BookOpen')],
    mergeStart: [['信函','FileText'],['信封','Mails'],['标签','Tags'],['目录','ListOrdered']].map(([type,glyph])=>
      checked(entry(type,'mergeType',type,glyph),state.merge.kind===type)),
    mergeRecipients: [entry('使用现有列表…','loadRecipients',null,'FolderOpen'),entry('键入新列表…','newRecipients',null,'ContactRound')],
    mergeFields: (state.merge.headers || []).map(value => entry(value,'insertField',value,'Type')),
    mergeRules: [entry('插入记录顺序','recordNumber',null,'ListOrdered')],
    mergeFinish: [entry('编辑单个文档…','finishMerge',null,'Files'),entry('打印文档…','printMerge',null,'Printer'),entry('导出合并文档…','saveMerge',null,'Save')],
    language: [entry('设置校对语言…','language',null,'Languages'),entry('语言首选项…','options','语言','Languages')],
    chineseConvert:[entry('简体转繁体','convertChinese','traditional','Languages'),entry('繁体转简体','convertChinese','simplified','Languages')],
    spellOptions:[entry('拼写和语法','proof',null,'SpellCheck'),entry('校对选项…','options','校对','Settings')],
    accessibilityMenu:[entry('检查辅助功能','accessibility',null,'Accessibility'),entry('辅助功能选项…','options','辅助功能','Settings')],
    commentDisplay:[checked(entry('显示批注','comments',null,'MessageSquare'),state.side==='comments'),checked(entry('显示批注标记','reviewFlag','comments'),state.reviewFlags.comments)],
    tracking: [checked(entry('为每个人修订','trackingMode','everyone','FilePenLine'),state.tracking&&state.trackingMode==='everyone'),
      checked(entry('仅修订我的更改','trackingMode','self','FilePenLine'),state.tracking&&state.trackingMode==='self'),
      checked(entry('关闭修订','trackingMode','off'),!state.tracking)],
    reviewDisplay:[['simple','简单标记'],['all','所有标记'],['final','无标记'],['original','原始状态']].map(([key,label])=>
      checked(entry(label,'reviewView',key),state.review===key)),
    reviewMarkup:[checked(entry('批注','reviewFlag','comments','MessageSquare'),state.reviewFlags.comments),
      checked(entry('插入和删除','reviewFlag','content','FilePenLine'),state.reviewFlags.content),null,nested('特定人员','markupFilter','Users')],
    markupFilter:[checked(entry('所有审阅者','reviewAuthor','*','Users'),!state.reviewAuthor),
      ...state.reviewAuthors.map(name=>checked(entry(name,'reviewAuthor',name,'UserRound'),state.reviewAuthor===name))],
    reviewPane:[checked(entry('垂直审阅窗格','revisions','vertical','PanelRight'),state.side==='revisions'&&state.reviewPane!=='horizontal'),
      checked(entry('水平审阅窗格','revisions','horizontal','PanelBottom'),state.side==='revisions'&&state.reviewPane==='horizontal')],
    protectMenu:[checked(entry('限制编辑','restrict',null,'LockKeyhole'),state.restricted)],
    accept: [entry('接受并移到下一处','applySelectedRevision','keep,,next','ArrowRight'),entry('接受当前修订','applySelectedRevision','keep','Check'),entry('接受所有修订','applyRevisions','keep','CheckCheck'),entry('接受所有修订并停止修订','applyRevisions','keep,,stop','FileCheck')],
    reject: [entry('拒绝并移到下一处','applySelectedRevision','discard,,next','ArrowRight'),entry('拒绝当前修订','applySelectedRevision','discard','X'),entry('拒绝所有修订','applyRevisions','discard','FileX'),entry('拒绝所有修订并停止修订','applyRevisions','discard,,stop','X')],
    windowSwitch: state.windows.map(view=>checked(entry(view.title,'switchWindow',view.id,'AppWindow'),view.id===state.windowId)),
    tableSelect: [entry('选择单元格','selectTable','cell','Square'),entry('选择行','selectTable','row','Rows2'),entry('选择列','selectTable','column','Columns2'),entry('选择表格','selectTable','table','Table')],
    tableAutoFit: [entry('根据内容自动调整表格','tableAutoFit','content','Columns2'),entry('根据窗口自动调整表格','tableAutoFit','window','Table'),entry('固定列宽','tableAutoFit','fixed','Columns3')],
    pictureCrop: [entry('裁剪','cropImage',null,'Crop'),entry('裁剪为正方形','cropImage','1:1','Square'),entry('裁剪为宽屏','cropImage','16:9','RectangleHorizontal')],
    pictureCorrections: [entry('图片更正选项…','pictureCorrections',null,'Sun'),entry('亮度 +20%／对比度 +20%','pictureCorrections','20,20','Sun'),entry('亮度 −20%／对比度 −20%','pictureCorrections','-20,-20','Moon')],
    pictureColor: [entry('饱和度 0%','pictureColor',0,'Droplet'),entry('饱和度 100%','pictureColor',100,'Droplets'),entry('图片颜色选项…','pictureColor',null,'Palette')],
    pictureTransparency: [0,15,30,50,65,80,95].map(value=>entry(`透明度 ${value}%`,'pictureTransparency',value,'Circle')).concat([entry('图片透明度选项…','pictureTransparency',null,'Settings')]),
    pictureReset: [entry('重设图片','pictureReset',null,'RotateCcw'),entry('重设图片和大小','pictureReset','size','Scaling')],
    storyVariants: [checked(entry('默认页眉页脚','storyVariant','default','PanelTop'),state.headerStory?.variant==='default'),checked(entry('首页页眉页脚','storyVariant','first','PanelTop'),state.headerStory?.variant==='first'),checked(entry('偶数页页眉页脚','storyVariant','even','PanelTop'),state.headerStory?.variant==='even')],
    tableDelete: [entry('删除列','tableOp','deleteColumn','Columns3'),entry('删除行','tableOp','deleteRow','Rows3'),entry('删除表格','tableOp','deleteTable','Trash2')],
    navigation: [entry('标题','navTab','headings','ListTree'),entry('页面','navTab','pages','Files'),entry('结果','navTab','results','Search'),null,entry('关闭导航窗格','closeNav',null,'X')],
    search: [entry('高级查找(A)…','findDialog',null,'Search'),entry('转到(G)…','goto',null,'ArrowRightToLine')],
  };
  return menu[name]?.length ? menuItems(menu[name]) : '<div class="popup-title">请先选择收件人列表</div>';
}

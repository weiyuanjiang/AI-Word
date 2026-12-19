import { escapeHtml as h, fonts } from './model.js';
import { actionAttrs, icon, paintIcons } from './ui.js';
import { objectTypes } from './object-layout.js';
import { smartArtRibbonGallery } from './smart-art-design.js';
import { wordSelectionFont } from './word-typography.js';
import { ribbonFontPicker } from './font-picker.js';
import { wordStyleStrip } from './word-design.js';
import { activeQuickStyle, quickStyleTile, wordQuickStyles } from './word-quick-styles.js';
import { chartRibbonStyles } from './chart-tools.js';
import { tableDesignSelection,tableLookControls,tableStyleStrip } from './table-design.js';
import { wordDesignColors } from './word-design.js';
import { modelViewStrip } from './word-model-tools.js';
import { wordInkPenRibbon } from './word-ink-tools.js';
import { bibliographyStyles } from './word-bibliography.js';

export const tabs = { file:'文件',home:'开始',insert:'插入',draw:'绘图',design:'设计',layout:'布局',references:'引用',mailings:'邮件',review:'审阅',view:'视图',help:'帮助',tableDesign:'表设计',table:'表布局',picture:'图片格式',shapeFormat:'形状格式',smartArtDesign:'SmartArt 设计',smartArtFormat:'格式',chartDesign:'图表设计',chartFormat:'格式',model3D:'3D 模型',headerFooter:'页眉和页脚',equation:'公式' };
export const styles = [ ['normal', '正文', 'AaBbCcDd'], ['compact', '无间隔', 'AaBbCc'], ['h1', '标题 1', '标题 1'], ['h2', '标题 2', '标题 2'], ['h3', '标题 3', '标题 3'], ['title', '标题', '标题'], ['subtitle', '副标题', '副标题'], ['quote', '引用', 'AaBbCcDd'] ];

const arrow = () => icon('ChevronDown', 'chevron');
const glyph = name => name ? icon(name) : '';

function tool(name, label, action, options = {}) {
  const text = options.large || options.text;
  return `<button type="button" class="r-tool ${options.large ? 'large' : text ? 'small-text' : 'small'} ${options.color || ''} ${options.active ? 'active' : ''}" title="${h(label)}" aria-label="${h(label)}" ${actionAttrs(action, options.arg, options.menu)} ${options.active!==undefined?`aria-pressed="${Boolean(options.active)}"`:''} ${options.disabled ? 'disabled' : ''}>${glyph(name)}${text ? `<span class="tool-label">${h(options.display||label)}</span>` : ''}${options.menu ? arrow() : ''}</button>`;
}

/**
 * @brief 构建具有独立主命令和下拉选项的功能区按钮。
 * @param {string} name 主命令图标名称。
 * @param {string} label 控件的显示名称和辅助技术标签。
 * @param {string} action 主按钮的编辑命令。
 * @param {string} menuKey 展开按钮的菜单标识。
 * @param {object} options 控件大小、启用状态和文字显示选项。
 * @returns {string} 分割按钮及可独立定位的交互区域。
 */
function splitTool(name,label,action,menuKey,{large=false,arg,active,disabled,menuDisabled=disabled,swatch,text=false,display=label}={}) {
  /// 小型命令可在主按钮中显示标题，大型命令沿用图标下方的组合区域。
  const status=active!==undefined?`aria-pressed="${Boolean(active)}"`:'';
  const classes=`r-split ${large?'r-split-large':'r-split-small'}${swatch?' r-split-color':''}`;
  return `<div class="${classes}"${swatch?` style="--command-swatch:${h(swatch)}"`:''}>
    <button type="button" class="r-tool split-main" title="${h(label)}" aria-label="${h(label)}" ${actionAttrs(action,arg)} ${status} ${disabled?'disabled':''}>${glyph(name)}${text?`<span class="tool-label">${h(label)}</span>`:''}${swatch?'<span class="command-swatch" aria-hidden="true"></span>':''}</button>
    <button type="button" class="r-tool split-arrow" title="${h(label)}选项" aria-label="${h(label)}选项" ${actionAttrs(null,null,menuKey)} ${menuDisabled?'disabled':''}>${large?`<span class="tool-label">${h(display)}</span>`:''}${arrow()}</button>
  </div>`;
}

const big = (name, label, action, options) => tool(name, label, action, { ...options, large: true });
const small = (name, label, action, options) => tool(name, label, action, options);
const line = (name, label, action, options) => tool(name, label, action, { ...options, text: true });
const menu = (name, label, key, options) => big(name, label, null, { ...options, menu: key });
const smenu = (name, label, key, options) => small(name, label, null, { ...options, menu: key });
const lmenu = (name, label, key, options) => line(name, label, null, { ...options, menu: key });
const row = (...items) => `<div class="r-row">${items.join('')}</div>`;
const column = (...items) => `<div class="r-column">${items.join('')}</div>`;
const group = (label, content, launcher, className = '') => `<section class="r-group ${className}"><div class="group-content">${content}</div><div class="group-name">${h(label)}${launcher ? `<button type="button" class="group-launch" data-action="${launcher}" title="${h(label)}设置" aria-label="${h(label)}设置"><span class="office-launch-arrow" aria-hidden="true"></span></button>` : ''}</div></section>`;

/**
 * @brief 在布局功能区中渲染带测量单位的段落输入框。
 * @param {string} label 字段显示名。
 * @param {string} key 编辑器段落属性。
 * @param {number} value 当前属性的值。
 * @param {string} unit 功能区显示单位。
 * @param {string} iconName 字段的图标。
 * @param {number} [scale=1] 每个显示单位所对应的磅值。
 * @param {boolean} [disabled=false] 字段是否处于只读状态。
 * @returns {string} 具有独立上下步进按钮的测量输入控件。
 */
function layoutNumber(label,key,value,unit,iconName,scale=1,disabled=false) {
  /// 设置有界的数字步进，编辑器使用磅值，输入框使用标出的测量单位。
  const shown=Number(((value||0)/scale).toFixed(2));
  const indent=key.startsWith('indent');
  const step=indent||unit==='行'?.5:6;
  const unavailable=disabled?' disabled':'';
  /// 将步进按钮放在输入框右侧，保留数字键入和方向键的原生操作。
  return `<div class="r-number">${icon(iconName)}<span>${label}:</span><span class="r-number-value" style="--r-number-text:${String(shown).length}ch">
    <input data-change="${key}" data-layout-scale="${scale}" type="number" min="${indent?-100:0}" max="${indent?100:300}" step="${step}"
      value="${shown}" aria-valuetext="${shown} ${unit}" aria-label="${label}"${unavailable}><span class="r-number-unit" aria-hidden="true">${unit}</span>
    <span class="r-number-steps">
      <button type="button" data-layout-step="1" aria-label="增大${label}"${unavailable}></button>
      <button type="button" data-layout-step="-1" aria-label="减小${label}"${unavailable}></button>
    </span></span></div>`;
}

/**
 * @brief 按本机 Word 的三行布局渲染开始选项卡。
 * @param {object} ctx 编辑器与功能区显示状态。
 * @returns {string[]} 开始选项卡中的各个功能组。
 */
function home(ctx) {
  const { editor, prefs, ribbonColors={} } = ctx;
  const noSelection=editor.state?.selection.empty===true;
  const attrs = wordSelectionFont(editor);
  const selectedFont = attrs.fontFamily === 'DengXian' ? fonts[0] : attrs.fontFamily || fonts[0];
  /// 空白文档采用当前 Word 中显示的默认字号。
  const selectedSize = parseFloat(attrs.fontSize || '11');
  const disabled=!editor.isEditable;
  const mark = (name, label, key, color) => small(name, label, 'mark', { arg: key, active: editor.isActive(key), color });
  /// 分散对齐与两端对齐分别显示选中状态，空白段落默认左对齐。
  const paragraphAttrs=editor.isActive('heading')?editor.getAttributes('heading'):editor.getAttributes('paragraph');
  const align = (name, label, key) => small(name, label, 'align', { arg:key,
    active:key==='distributed' ? Boolean(paragraphAttrs.wordDistributed) : !paragraphAttrs.wordDistributed && (paragraphAttrs.textAlign || 'left')===key });
  /// 宽屏显示同一组样式预览，折叠状态从独立图标展开整个图库。
  const activeStyle=activeQuickStyle(editor);
  const galleryStyles=ctx.ribbonStyles||wordQuickStyles.slice(0,4);
  const gallery = `<div class="style-gallery">${galleryStyles.map(style=>quickStyleTile(style,activeStyle,disabled||style.blocked)).join('')}${smenu('ChevronDown','更多样式','styles')}</div><div class="style-collapsed">${menu('Paintbrush','样式','styles')}</div>`;
  return [
    group('剪贴板', splitTool('Clipboard','粘贴','clipboard','paste',{arg:'paste',large:true,disabled:!editor.isEditable}) +
      column(small('Scissors','剪切','clipboard',{arg:'cut',disabled:noSelection||!editor.isEditable}),
        small('Copy','复制','clipboard',{arg:'copy',disabled:noSelection}),small('Paintbrush','格式刷','formatPainter',{color:'orange'})), 'clipboardPane', 'r-clipboard'),
    /// 将字体输入、常用字符格式和颜色命令依次放在三行内。
    group('字体', column(
      row(ribbonFontPicker('font',selectedFont,disabled),ribbonFontPicker('fontSize',selectedSize,disabled),
        small('Languages','拼音指南','ruby'),small('SquareAsterisk','字符边框','characterBorder',{active:editor.isActive('characterBorder')})),
      row(mark('Bold','加粗 (Ctrl+B)','bold'),mark('Italic','倾斜 (Ctrl+I)','italic'),splitTool('Underline','下划线','mark','underlineStyles',{arg:'underline',active:editor.isActive('underline')}),
        mark('Strikethrough','删除线','strike'),mark('Subscript','下标','subscript'),mark('Superscript','上标','superscript'),
        small('Eraser','清除所有格式','clearFormat',{color:'purple'})),
      row(smenu('=A','文字效果和版式','textEffects',{color:'blue'}),
        splitTool('Highlighter','文本突出显示颜色','highlight','highlight',{arg:'recent',swatch:ribbonColors.highlight||'#ffff00'}),
        splitTool('=A','字体颜色','fontColor','fontColor',{arg:'recent',swatch:ribbonColors.fontColor||'#ff0000'}),
        smenu('CaseSensitive','更改大小写','case'),small('AArrowUp','增大字号','growFont'),small('AArrowDown','减小字号','shrinkFont'),
        small('=A','字符底纹','shadeText'),small('Circle','带圈字符','enclose'))
    ), 'fontDialog', 'r-font'),
    /// 列表、对齐和装饰使用各自的命令行，保留主按钮与箭头的独立命中区。
    group('段落', column(
      row(splitTool('List','项目符号','bulletList','bulletStyles',{active:editor.isActive('bulletList')}),splitTool('ListOrdered','编号','orderedList','numberingStyles',{active:editor.isActive('orderedList')}),smenu('ListTree','多级列表','lists'),
        '<span class="r-row-separator" aria-hidden="true"></span>',
        small('IndentDecrease','减少缩进','indent',{arg:-18}),small('IndentIncrease','增加缩进','indent',{arg:18})),
      row(align('AlignLeft','左对齐','left'),align('AlignCenter','居中','center'),align('AlignRight','右对齐','right'),
        align('AlignJustify','两端对齐','justify'),align('AlignHorizontalSpaceAround','分散对齐','distributed'),
        '<span class="r-row-separator" aria-hidden="true"></span>',smenu('ListCollapse','行和段落间距','spacing')),
      row(splitTool('PaintBucket','底纹','shade','shade',{arg:'recent',swatch:ribbonColors.shade||'#000000'}),
        splitTool('Grid2X2','边框','paragraphBorder','borders',{arg:'recent'}),
        '<span class="r-row-separator" aria-hidden="true"></span>',
        smenu('MoveHorizontal','中文版式','asianLayout'),small('ArrowDownAZ','排序','sort'),small('Pilcrow','显示/隐藏编辑标记','marks',{active:prefs.marks}))
    ), 'paragraphDialog', 'r-paragraph'),
    group('样式', gallery, 'stylesPane', 'r-styles'),
    group('编辑', `<div class="edit-full">${column(splitTool('Search','查找','find','search',{text:true}),line('Replace','替换','replaceDialog'),lmenu('MousePointer2','选择','select'))}</div><div class="edit-collapsed">${menu('Search','编辑','editing')}</div>`,null,'r-edit'),
    group('编辑器', big('PenLine','编辑器','proof',{ color:'blue' }),null,'r-proof'),
  ];
}

/**
 * @brief 显示选中文字时使用的浮动格式工具栏。
 * @param {object} ctx 编辑器状态和最近使用的颜色。
 * @returns {string} 共用功能区命令的两行工具。
 */
export function miniFormatRibbon(ctx) {
  /// 读取选区格式，工具栏上的分割按钮沿用同一套下拉图库。
  const {editor,ribbonColors={}}=ctx;
  const attrs=wordSelectionFont(editor);
  const family=attrs.fontFamily==='DengXian'?fonts[0]:attrs.fontFamily || fonts[0];
  const size=parseFloat(attrs.fontSize)||11;
  return column(
    row(ribbonFontPicker('font',family,false),ribbonFontPicker('fontSize',size,false),
      small('AArrowUp','增大字号','growFont'),small('AArrowDown','减小字号','shrinkFont'),
      smenu('Paintbrush','样式','styles')),
    row(small('Bold','加粗','mark',{arg:'bold',active:editor.isActive('bold')}),
      small('Italic','倾斜','mark',{arg:'italic',active:editor.isActive('italic')}),
      splitTool('Underline','下划线','mark','underlineStyles',{arg:'underline',active:editor.isActive('underline')}),
      splitTool('Highlighter','文本突出显示颜色','highlight','highlight',{arg:'recent',swatch:ribbonColors.highlight||'#ffff00'}),
      splitTool('=A','字体颜色','fontColor','fontColor',{arg:'recent',swatch:ribbonColors.fontColor||'#ff0000'}),
      splitTool('List','项目符号','bulletList','bulletStyles',{active:editor.isActive('bulletList')}),
      splitTool('ListOrdered','编号','orderedList','numberingStyles',{active:editor.isActive('orderedList')}),
    ),
  );
}

/**
 * @brief 显示本机 Word 插入选项卡的常用内置工具。
 * @param {object} ctx 编辑器及文档的当前功能区状态。
 * @returns {string[]} 按功能排列的插入工具组。
 */
function insert(ctx) {
  /// 页面、插图及页眉页脚使用与本机 Word 相同大小的命令图标。
  const disabled=!ctx.editor.isEditable;
  return [
    group('页面',menu('FileText','封面','cover',{disabled})+big('File','空白页','blankPage',{disabled})+
      big('SeparatorHorizontal','分页','pageBreak',{disabled}),null,'r-insert-pages'),
    group('表格',menu('Table','表格','insertTable',{color:'blue'}),null,'r-insert-table'),
    group('插图',menu('Image','图片','pictures',{color:'blue'})+menu('Shapes','形状','shapes',{color:'blue'})+
      big('Sticker','图标','insertIcons',{color:'blue'})+splitTool('Box','3D 模型','insertModel3D','modelSources',{large:true,disabled:!ctx.editor.isEditable})+
      big('Workflow','SmartArt','diagram',{color:'green'})+big('ChartColumn','图表','chart',{color:'blue'})+
      big('ScanLine','屏幕截图','screenImage'),null,'r-insert-illustrations'),
    group('链接',column(lmenu('Link2','链接','links'),line('Bookmark','书签','bookmark'),line('ExternalLink','交叉引用','crossReference'))),
    group('批注', big('MessageSquarePlus','批注','newComment',{ color:'green' })),
    group('页眉和页脚',menu('PanelTop','页眉','headers',{color:'orange',disabled})+menu('PanelBottom','页脚','footers',{color:'orange',disabled})+
      menu('FileDigit','页码','pageNumbers',{color:'blue',disabled}),null,'r-insert-page-stories'),
    group('文本',menu('TextCursorInput','文本框','textBox',{color:'blue'})+
      menu('PanelsTopLeft','文档部件','parts',{color:'blue'})+menu('=A','艺术字','wordArt',{color:'blue'})+
      big('CaseUpper','首字下沉','dropCap',{disabled:disabled||!ctx.editor.state.selection.$from.parent.textContent.trim()})+
      column(small('Signature','签名行','signature'),small('CalendarClock','日期和时间','dateTime'),smenu('SquareStack','对象','insertObject')),null,'r-insert-text'),
    group('符号',splitTool('=π','公式','equationEdit','equationGallery',{large:true,disabled})+
      menu('Omega','符号','symbols',{disabled})+big('FileDigit','编号','insertNumber',{disabled}),null,'r-insert-symbols'),
  ];
}

/**
 * @brief 用文档当前的设计方案绘制设计功能区。
 * @param {object} context 功能区上下文。
 * @returns {string[]} 设计功能组。
 */
function design({designLayout}) {
  /// 样式集、主题配色、字体、段落间距和效果分别打开各自的图库。
  return [group('文档格式', menu('LayoutTemplate','主题','themes',{ color:'blue' }) + wordStyleStrip(designLayout) +
    menu('Palette','颜色','themeColors',{ color:'green' }) + menu('CaseSensitive','字体','themeFonts') +
    column(lmenu('ListCollapse','段落间距','documentSpacing'),lmenu('Sparkles','效果','themeEffects',{color:'blue'}),line('Check','设为默认值','defaultStyle'))),
    group('页面背景', menu('Stamp','水印','watermarks',{ color:'purple' }) + menu('PaintBucket','页面颜色','pageColor',{ color:'orange' }) + big('PanelTop','页面边框','pageBorder',{ color:'blue' }))];
}

/**
 * @brief 显示布局选项卡的对象排列命令。
 * @param {object} context 编辑器和组合命令的当前可用状态。
 * @returns {string} 根据选定对象启用的排列功能组。
 */
function arrange({ editor, objectGroup }) {
  /// 依据选区、环绕方式和组合状态更新命令的可用性。
  const selection=editor.state?.selection.node;
  const isSelected=objectTypes.has(selection?.type.name);
  const isFloating=Boolean(isSelected&&selection.attrs.floating);
  const canGroup=objectGroup?.group||objectGroup?.ungroup||objectGroup?.regroup;
  return group('排列',menu('PanelTop','位置','objectPosition',{disabled:!isSelected})+menu('TextWrap','环绕文字','objectWrap',{disabled:!isSelected})+
    splitTool('Layers','上移一层','objectLayer','objectForward',{large:true,arg:'forward',disabled:!isFloating})+
    splitTool('Layers2','下移一层','objectLayer','objectBackward',{large:true,arg:'backward',disabled:!isFloating})+
    big('PanelsTopLeft','选择窗格','objects',{color:'orange'})+column(lmenu('AlignCenter','对齐','objectAlign'),lmenu('Group','组合','objectGroup',{disabled:!canGroup}),lmenu('RotateCw','旋转','rotate',{disabled:!isSelected})),null,'r-layout-arrange');
}

/**
 * @brief 渲染页面设置、稿纸、段落和对象排列功能组。
 * @param {object} ctx 当前文档及选区的编辑上下文。
 * @returns {string[]} 布局选项卡的功能组。
 */
function layout(ctx) {
  /// 标题沿用段落的尺寸控件，已设定的标题属性覆盖正文类型的默认属性。
  const {editor}=ctx;
  const a = { ...editor.getAttributes('paragraph'), ...Object.fromEntries(Object.entries(editor.getAttributes('heading')).filter(([,value]) => value != null)) };
  /// 缩进按选区字号换算，保留导入文档以及步进操作设置的行距单位。
  const characterWidth=parseFloat(wordSelectionFont(editor).fontSize)||11;
  const disabled=!editor.isEditable;
  /// 对象选中时保留页面级命令，并将段落及文字流设置设为不可用。
  const textDisabled=disabled||objectTypes.has(editor.state.selection.node?.type.name);
  const beforeInLines=a.spaceBeforeLines!=null||!a.spaceBefore;
  const beforeKey=beforeInLines?'spaceBeforeLines':'spaceBefore';
  const afterKey=a.spaceAfterLines!=null?'spaceAfterLines':'spaceAfter';
  return [group('页面设置', menu('TextCursor','文字方向','writingDirection',{disabled:textDisabled}) +
    menu('PanelsTopLeft','页边距','margins',{color:'blue',disabled}) + menu('Files','纸张方向','orientation',{disabled}) +
    menu('FileText','纸张大小','size',{color:'blue',disabled}) + menu('Columns3','栏','columns',{color:'blue',disabled:textDisabled}) +
    column(lmenu('SeparatorHorizontal','分隔符','breaks',{disabled:textDisabled}),lmenu('ListOrdered','行号','lineNumbers',{disabled}),
      lmenu('Baseline','断字','hyphenation',{disabled})), 'pageSetup','r-layout-page'),
    group('稿纸', big('Grid3X3','稿纸设置','grid',{ color:'blue' }),null,'r-layout-genko'),
    group('段落',column('<span class="r-layout-label">缩进</span>',
      layoutNumber('左','indentLeft',a.indentLeft,'字符','IndentIncrease',characterWidth,textDisabled),
      layoutNumber('右','indentRight',a.indentRight,'字符','IndentDecrease',characterWidth,textDisabled)) +
      column('<span class="r-layout-label">间距</span>',
        layoutNumber('段前',beforeKey,a[beforeKey]??0,beforeInLines?'行':'磅','ListPlus',1,textDisabled),
        layoutNumber('段后',afterKey,a[afterKey]??8,afterKey==='spaceAfterLines'?'行':'磅','ListEnd',1,textDisabled)),
    'paragraphDialog','r-layout-paragraph'),
    arrange(ctx)];
}

/**
 * @brief 绘制目录、脚注、引文、题注和索引的本机功能区分组。
 * @param {object} context 文档的引用记录及选项。
 * @returns {string[]} 引用工具组。
 */
function references({noteCount,citationStyle,referenceState,editor}) {
  /// 目录入口和读取型命令保留独立尺寸，更新题注和索引根据文档内容启用。
  return [group('目录',menu('FileText','目录','toc') + column(lmenu('ListPlus','添加文字','headingLevels'),line('FileCheck','更新目录','updateToc',{disabled:!editor.isEditable})),null,'r-reference-toc'),
    group('脚注',big('=ab¹','插入脚注','footnote') + column(line('Files','插入尾注','endnote'),
      splitTool('StepForward','下一条脚注','nextNote','nextNotes',{text:true}),line('FileText','显示备注','notes',{disabled:!noteCount})), 'footnoteSettings','r-reference-notes'),
    group('引文与书目', menu('BookPlus','插入引文','citation',{ color:'green' }) + column(line('Library','管理源','sources'),
      `<label class="r-inline-label r-citation-style">${icon('BookCheck')}<span>样式:</span><select data-change="citationStyle" aria-label="引文样式">${bibliographyStyles.map(([value])=>`<option${value===citationStyle?' selected':''}>${h(value)}</option>`).join('')}</select></label>`,
      lmenu('BookOpen','书目','bibliographyMenu')),null,'r-reference-citations'),
    group('题注',big('FileImage','插入题注','caption',{ color:'blue' }) + column(line('ListTree','插入表目录','tableIndex'),
      line('FileCheck','更新表格','tableIndex',{arg:'update',disabled:!referenceState.figures}),line('ExternalLink','交叉引用','crossReference')),null,'r-reference-captions'),
    group('索引',big('FilePlus2','标记条目','markIndexEntry',{ color:'green',display:'标记\n条目' }) + column(line('FileText','插入索引','insertIndex'),
      line('FileCheck','更新索引','insertIndex',{arg:'update',disabled:!referenceState.index})),null,'r-reference-index'),
    group('引文目录',big('FileCheck','标记引文','markCitation',{ color:'green' }) + column(line('ListTree','插入引文目录','insertAuthorities'),
      line('FileCheck','更新引文目录','insertAuthorities',{arg:'update',disabled:!referenceState.authorities})),null,'r-reference-authorities')];
}

/**
 * @brief 渲染邮件合并命令和当前数据源状态。
 * @param {object} context 收件人计数、当前位置和合并类型。
 * @returns {string[]} 邮件工具组。
 */
function mailings({ mergeCount, mergeSourceCount, recipient, mergeKind, mergePreview, mergeHighlighted }) {
  /// 在数据源可用时启用预览、查找和匹配域。
  const empty = !mergeCount;
  return [group('创建',big('Mail','中文信封','chineseEnvelope') + big('Mails','信封','envelope') + big('Tags','标签','labels',{color:'blue',display:'标\n签'}),null,'r-mail-create'),
    group('开始邮件合并',menu('MailPlus','开始邮件合并','mergeStart',{color:'blue',display:'开始\n邮件合并'}) + menu('ContactRound','选择收件人','mergeRecipients',{color:'blue',display:'选择\n收件人'}) +
      big('ContactRound','编辑收件人列表','recipients',{disabled:!mergeSourceCount,display:'编辑\n收件人列表'}),null,'r-mail-start'),
    group('编写和插入域',big('Highlighter','突出显示合并域','highlightFields',{disabled:empty,active:mergeHighlighted,display:'突出显示\n合并域'}) + big('Text','地址块','addressBlock',{ disabled:empty }) + big('FileText','问候语','greeting',{ disabled:empty }) +
      splitTool('TableProperties','插入合并域','insertDefaultField','mergeFields',{large:true,disabled:empty||mergePreview,display:'插入\n合并域'}) +
      column(lmenu('Files','规则','mergeRules',{disabled:empty||mergePreview}),line('LayoutList','匹配域','matchMergeFields',{disabled:empty||mergePreview}),
        line('FileCheck','更新标签','updateMergeLabels',{disabled:empty||mergeKind!=='标签'||mergePreview})),null,'r-mail-fields'),
    group('预览结果',big('=«ABC»','预览结果','mergePreview',{disabled:empty,active:mergePreview}) + column(row(small('SkipBack','第一条记录','mergeNavigate',{arg:'first',disabled:empty||recipient===0}),
      small('ChevronLeft','上一条记录','mergeNavigate',{arg:-1,disabled:empty||recipient===0}),`<input class="recipient-number" type="number" data-change="recipient" min="1" max="${mergeCount||1}" value="${empty?'':recipient+1}" aria-label="记录编号" ${empty?'disabled':''}>`,
      small('ChevronRight','下一条记录','mergeNavigate',{arg:1,disabled:empty||recipient===mergeCount-1}),small('SkipForward','最后一条记录','mergeNavigate',{arg:'last',disabled:empty||recipient===mergeCount-1})),
      line('Search','查找收件人','findRecipient',{disabled:empty}),line('ListChecks','检查错误','checkMerge',{disabled:empty})),null,'r-mail-preview'),
    group('完成',menu('Files','完成并合并','mergeFinish',{disabled:empty}),null,'r-mail-finish')];
}

/**
 * @brief 渲染原生审阅组顺序及修订显示选项。
 * @param {object} ctx 文档批注、选区和修订状态。
 * @returns {string[]} 审阅工具组。
 */
function review(ctx) {
  /// 批注导航仅在文档存在批注时可用，删除要求选中一条批注。
  const noComments = !ctx.commentCount;
  const display=({simple:'简单标记',all:'所有标记',final:'无标记',original:'原始状态'})[ctx.reviewDisplay];
  const readOnly=!ctx.editor.isEditable;
  return [group('校对',big('PenLine','编辑器','proof',{color:'blue',display:'编\n辑器'})+
      menu('SpellCheck','拼写和语法','spellOptions',{display:'拼写和\n语法'})+big('BookOpen','同义词库','thesaurus')+
      big('=123','字数统计','wordCount',{display:'字数\n统计'}),null,'r-review-proof'),
    group('语音',big('AudioLines','大声朗读','readAloud',{color:'blue',display:'大声\n朗读'}),null,'r-review-voice'),
    group('辅助功能',splitTool('Accessibility','检查辅助功能','accessibility','accessibilityMenu',{large:true,display:'检查\n辅助功能'}),null,'r-review-accessibility'),
    group('语言',menu('Globe','语言','language',{color:'blue'}),null,'r-review-language'),
    group('中文简繁转换',column(line('Languages','繁转简','convertChinese',{arg:'simplified',disabled:readOnly}),
      line('Languages','简转繁','convertChinese',{arg:'traditional',disabled:readOnly}),
      line('Languages','简繁转换','chineseConvertDialog',{disabled:readOnly})),null,'r-review-chinese'),
    group('批注',big('MessageSquarePlus','新建批注','newComment',{disabled:readOnly,display:'新建\n批注'})+
      splitTool('MessageSquareX','删除','deleteComment','deleteComments',{large:true,disabled:!ctx.selectedComment||readOnly,menuDisabled:noComments||readOnly})+
      big('ArrowLeft','上一条','commentNavigate',{arg:-1,disabled:noComments})+
      big('ArrowRight','下一条','commentNavigate',{arg:1,disabled:noComments})+
      splitTool('MessageSquare','显示批注','comments','commentDisplay',{large:true}),null,'r-review-comments'),
    group('标记',menu('ListFilter','筛选所有标记','markupFilter',{display:'筛选所有\n标记'})+
      column(lmenu('FilePenLine',display,'reviewDisplay'),lmenu('ListChecks','显示标记','reviewMarkup'),
        splitTool('PanelRight','审阅窗格','revisions','reviewPane',{text:true})),'reviewOptions','r-review-markup'),
    group('修订',splitTool('FilePenLine','修订','tracking','tracking',{large:true,active:ctx.tracking})+
      splitTool('FileCheck','接受','applySelectedRevision','accept',{large:true,arg:'keep,,next',disabled:readOnly})+
      splitTool('FileX','拒绝','applySelectedRevision','reject',{large:true,arg:'discard,,next',disabled:readOnly})+
      column(line('ArrowLeft','上一处','revisionNavigate',{arg:-1}),line('ArrowRight','下一处','revisionNavigate',{arg:1})),null,'r-review-changes'),
    group('比较',menu('Files','比较','compareMenu',{color:'blue'}),null,'r-review-compare'),
    group('保护',big('LockKeyhole','限制编辑','restrict',{color:'orange'}),null,'r-review-protect'),
    group('墨迹',splitTool('PenOff',ctx.inkHidden?'显示墨迹':'隐藏墨迹','inkVisibility','reviewInk',{large:true,active:ctx.inkHidden,
      display:ctx.inkHidden?'显示墨\n迹':'隐藏墨\n迹'}),null,'r-review-ink')];
}

function check(label, action, checked) {
  return `<label class="r-check"><input type="checkbox" data-toggle="${action}" ${checked ? 'checked' : ''}>${label}</label>`;
}

/**
 * @brief 绘制视图功能区及对应的页面移动状态。
 * @param {object} context 当前窗口、视图和缩放选项。
 * @returns {string[]} 视图工具组。
 */
function view({prefs,mode,split,comparison,windowCount,macroStatus,nativeLayoutAvailable}) {
  /// 页面移动与缩放是两个独立的功能组。
  return [group('视图',big('BookOpen','阅读视图','readMode',{ active:mode==='read' }) + big('FileText','页面视图','printMode',{ active:mode==='print',color:'blue' }) + big('Globe','Web 版式视图','webMode',{ active:mode==='web',color:'blue' }) + column(line('ListTree','大纲','outline'),line('File','草稿','draftMode'),nativeLayoutAvailable?line('FileScan','原始版式','nativeLayout',{active:mode==='native'}):'')),
    group('沉浸式',big('Scan','专注','focus') + big('BookOpenText','沉浸式阅读器','immersiveReader',{ color:'blue' })),
    group('页面移动',big('ArrowDownUp','垂直','vertical',{color:'blue',active:mode==='print'}) + big('ArrowLeftRight','横页','sidePages',{color:'blue',active:mode==='side'})),
    group('显示',column(check('标尺','ruler',prefs.ruler),check('网格线','grid',prefs.grid),check('导航窗格','navigation',prefs.navigation))),
    group('显示比例',big('Search','缩放','zoomDialog') + big('=100%','100%','zoom100') + column(line('File','单页','onePage'),line('Files','多页','multiplePages'),line('MoveHorizontal','页宽','pageWidth'))),
    group('窗口',big('AppWindow','新建窗口','newWindow',{color:'blue'}) + big('PanelsTopLeft','全部重排','arrangeAll',{disabled:windowCount<2}) + big('Rows2',split?'取消拆分':'拆分','toggleSplit',{active:split}) +
      column(line('Columns2','并排查看','sideBySide',{active:comparison.paired,disabled:windowCount<2}),line('ArrowDownUp','同步滚动','syncScroll',{active:comparison.sync,disabled:!comparison.paired}),line('BetweenHorizontalStart','重设窗口位置','resetComparison',{disabled:!comparison.paired})) + menu('PanelsTopLeft','切换窗口','windowSwitch',{color:'blue'})),group('宏',menu('SquareCode','宏','macros',{active:Boolean(macroStatus),color:'blue'}))];
}

/** @brief 显示本地帮助和当前版本信息。 */
function help() {
  /// 文档内帮助和版本说明都在当前窗口显示。
  return [group('帮助',big('CircleHelp','帮助','help',{ color:'blue' })+column(line('Sparkles','新增功能','about')))];
}

function table() {
  const alignments = ['top-left','top-center','top-right','center-left','center-center','center-right','bottom-left','bottom-center','bottom-right'];
  const alignmentLabels = ['靠上左对齐','靠上居中','靠上右对齐','中部左对齐','水平居中','中部右对齐','靠下左对齐','靠下居中','靠下右对齐'];
  const alignmentGlyphs = ['AlignLeft','AlignCenter','AlignRight'];
  const cells = Array.from({length:3},(_,index)=>row(...alignments.slice(index*3,index*3+3).map((name,columnIndex)=>small(alignmentGlyphs[columnIndex],alignmentLabels[index*3+columnIndex],'tableCellAlign',{arg:name}))));
  return [group('表格',menu('Table','选择','tableSelect',{color:'blue'})+column(line('Grid2X2','查看网格线','tableGridlines'),line('TableProperties','属性','tableProperties'))),
    group('绘图',big('PencilRuler','绘制表格','drawTable',{color:'blue'})+big('Eraser','橡皮擦','eraseTableBorder',{color:'purple'})),
    group('行和列',menu('Trash2','删除','tableDelete',{color:'red'})+big('Rows3','在上方插入','tableOp',{arg:'addRowBefore'})+big('Rows3','在下方插入','tableOp',{arg:'addRowAfter'})+big('Columns3','在左侧插入','tableOp',{arg:'addColumnBefore'})+big('Columns3','在右侧插入','tableOp',{arg:'addColumnAfter'})),
    group('合并',column(line('Combine','合并单元格','tableOp',{arg:'mergeCells'}),line('Split','拆分单元格','tableSplitCells'),line('Rows2','拆分表格','splitTable'))),
    group('单元格大小',menu('MoveHorizontal','自动调整','tableAutoFit')+column(line('ArrowDownUp','高度','tableRowHeight'),line('ArrowLeftRight','宽度','tableColumnWidth'),row(small('Rows3','平均分布各行','tableDistribute',{arg:'rows'}),small('Columns3','平均分布各列','tableDistribute',{arg:'columns'})))),
    group('对齐方式',column(...cells)+column(line('TextCursor','文字方向','tableTextDirection'),line('PanelsTopLeft','单元格边距','tableCellMargins'))),
    group('数据',big('ArrowDownAZ','排序','tableSort')+column(line('Table2','重复标题行','tableRepeatHeader'),
      line('Text','转换为文本','tableConvertText'),line('=ƒx','公式','tableFormula')))];
}

function picture(ctx) {
  return [group('调整',menu('Sun','更正','pictureCorrections') + menu('Palette','颜色','pictureColor',{color:'blue'}) + menu('CircleHalf','透明度','pictureTransparency') + column(line('Scan','压缩图片','pictureCompress'),line('Image','更改图片','picture',{color:'blue'}),lmenu('RotateCcw','重设图片','pictureReset'))),
    group('图片样式',menu('Frame','图片边框','pictureBorder',{color:'blue'})),
    group('辅助功能',big('TextCursorInput','替换文字','imageAlt')),
    arrange(ctx),
    group('大小',menu('Crop','裁剪','pictureCrop',{color:'blue'})+big('Scaling','大小','imageSize',{color:'blue'}))];
}

function shapeFormat(ctx) {
  const textBox=ctx.editor.isActive('wordTextBox');
  return [group('插入形状',menu('Shapes','形状','shapes',{color:'blue'})+big('TextCursorInput','编辑文字','editTextBox',{disabled:!textBox})),
    group('形状样式',big('PaintBucket','设置形状格式','textBoxFormat',{color:'blue',disabled:!textBox})),arrange(ctx),
    group('大小',big('Scaling','大小和位置','objectLayout',{color:'blue'}))];
}

/**
 * @brief 为选中的原生图表提供布局和大小命令。
 * @param {object} ctx 当前功能区上下文。
 * @returns {string[]} 图表格式选项卡中的命令组。
 */
function chartFormat(ctx) {
  /// 复用通用对象的排列和大小设置，保留图表数据部件。
  const map=ctx.editor.state.selection.node?.attrs.chartModel?.type==='map';
  const disabled=!ctx.editor.isEditable||!ctx.editor.state.selection.node?.attrs.chartModel;
  return [map?group('当前所选内容',menu('Globe','系列选项','chartMapFormat',{disabled})+
    big('Settings2','设置所选内容格式','chartMapSettings',{disabled})):
    group('当前所选内容',column(line('Settings2','设置所选内容格式','chartFormatSettings',{disabled}),
      line('RotateCcw','重设以匹配样式','chartResetFormat',{disabled}))),
    arrange(ctx),group('大小',big('Scaling','大小和位置','objectLayout',{color:'blue'}))];
}

/**
 * @brief 为选中的原生图表显示类型、数据和图表元素命令。
 * @param {object} ctx 选区和编辑权限。
 * @returns {string[]} 图表设计工具组。
 */
function chartDesign({editor}) {
  /// 外部图表保留为原始绘图，数据修改命令面向本应用创建的图表。
  const attributes=editor.state.selection.node?.attrs;
  const disabled=!editor.isEditable || !attributes?.chartModel;
  return [
    /// 布局与样式图库显示同一图表的实际数据和可用命令。
    group('图表布局',menu('ChartNoAxesColumnIncreasing','添加图表元素','chartElements',{disabled})+
      menu('LayoutGrid','快速布局','quickChartLayout',{disabled})),
    group('图表样式',menu('Palette','更改颜色','chartColors',{disabled})+chartRibbonStyles(attributes?.chartModel||attributes?.chartPreview,disabled)),
    group('数据',big('ArrowLeftRight','切换行/列','chartSwitchRows',{disabled:disabled||attributes?.chartModel?.type==='map'})+
      big('Table2','选择数据','selectChartData',{disabled})+splitTool('Sheet','编辑数据','chartEditData','editChartDataMenu',{large:true,disabled})+
      big('RefreshCw','刷新数据','refreshChartData',{disabled,color:'blue'})),
    group('类型',big('ChartColumn','更改图表类型','chartChangeType',{disabled})+
      line('Save','保存为模板','saveChartTemplate',{disabled})),
  ];
}

function developer({macroStatus,editor,contentDesignMode}) {
  /// 将宏安全性放在录制命令旁边，进入同一个信任中心设置。
  return [group('代码',big('Code2','Visual Basic','macroVisualBasic',{color:'blue'})+big('SquareCode','宏','macroList',{color:'blue'})+column(line('CircleDot',macroStatus?'停止录制':'录制宏',macroStatus?'macroStop':'macroRecord'),line('Pause',macroStatus==='paused'?'继续录制':'暂停录制','macroPause',{disabled:!macroStatus}),line('ShieldCheck','宏安全性','macroSecurity',{color:'orange'}))),
    group('控件',menu('TextCursorInput','内容控件','wordContentControls',{color:'blue',disabled:!editor.isEditable})+
      column(line('PencilRuler','设计模式','toggleControlDesign',{active:contentDesignMode}),
        line('Settings2','属性','wordControlProperties',{disabled:editor.state.selection.node?.type.name!=='wordContentControl'}),
        line('Braces','合并域','insertNamedField'))+big('TextCursorInput','文本框','textBox',{color:'blue'})),
    group('保护',big('LockKeyhole','限制编辑','restrict',{color:'orange'}))];
}

/**
 * @brief 渲染表设计的条件选项、着色样式和底纹入口。
 * @param {object} context 带表格选区及主题色板的功能区上下文。
 * @returns {string[]} 表设计命令组。
 */
function tableDesign({editor,designLayout}) {
  /// 表格胶片条和展开图库都使用当前表格的条件与实际主题。
  const attrs=tableDesignSelection(editor),disabled=!editor.isEditable||!attrs;
  return [group('表格样式选项',tableLookControls(attrs,disabled)),
    group('表格样式',tableStyleStrip(attrs,wordDesignColors(designLayout),disabled)+menu('PaintBucket','底纹','tableShade',{color:'orange',disabled})),
    group('表格属性',big('TableProperties','属性','tableProperties',{disabled}))];
}

function headerFooter({storyLayout}) {
  const checkStory = (label,key,value) => `<label class="r-check"><input type="checkbox" data-story-option="${key}" ${value?'checked':''}>${label}</label>`;
  return [group('页眉和页脚',menu('PanelTop','页眉','headers',{color:'orange'})+menu('PanelBottom','页脚','footers',{color:'orange'})+menu('FileDigit','页码','pageNumbers',{color:'blue'})),
    group('插入',big('Image','图片','storyImage',{color:'blue'})+big('CalendarClock','日期和时间','storyDate',{color:'blue'})+menu('FileSpreadsheet','文档信息','storyDocInfo',{color:'blue'})+menu('PanelsTopLeft','页眉页脚类型','storyVariants')),
    group('导航',big('PanelTop','转到页眉','header')+big('PanelBottom','转到页脚','footer')+column(line('ArrowLeft','上一节','storySection',{arg:-1}),line('ArrowRight','下一节','storySection',{arg:1}))),
    group('选项',column(checkStory('首页不同','differentFirstPage',storyLayout?.differentFirstPage),checkStory('奇偶页不同','evenAndOdd',storyLayout?.evenAndOdd))),
    group('关闭',big('SquareX','关闭页眉和页脚','endStory',{color:'red'}))];
}

function smartArtDesign({smartArt}) {
  if(!smartArt) return [];
  const {design,catalog,editable,pane,canUp,canDown,canPromote,canDemote,canBranch}=smartArt;
  const layouts=catalog?.layouts.filter(item=>item.category===design.category)||[];
  const start=Math.max(0,Math.min(layouts.findIndex(item=>item.id===design.layout),layouts.length-3));
  const layoutGallery=catalog?smartArtRibbonGallery(layouts.slice(start,start+3),catalog,'layout',design):'';
  const styleGallery=catalog?smartArtRibbonGallery(catalog.styles.slice(0,3),catalog,'style',design):'';
  const nodeButton=(glyph,label,arg,enabled=true)=>line(glyph,label,'smartArtNode',{arg,disabled:!editable||!enabled});
  const unfold=(label,key)=>`<button type="button" class="word-smartart-gallery-open" data-menu="${key}" aria-label="${label}" title="${label}" ${editable?'':'disabled'}>${arrow()}</button>`;
  const addShape=`<span class="word-smartart-split r-split r-split-small">
    <button type="button" class="r-tool split-main" data-action="smartArtNode" data-arg="after" aria-label="添加形状" ${editable?'':'disabled'}>${icon('Plus')}<span>添加形状</span></button>
    <button type="button" class="r-tool split-arrow" data-menu="smartArtAdd" aria-label="添加形状选项" ${editable?'':'disabled'}>${arrow()}</button></span>`;
  return [
    group('创建图形',column(addShape,nodeButton('ListPlus','添加项目符号','bullet'),line('PanelLeft','文本窗格','smartArtPane',{active:pane}))+
      column(nodeButton('IndentDecrease','升级','promote',canPromote),nodeButton('IndentIncrease','降级','demote',canDemote),
        line('ArrowLeftRight','从右到左','smartArtReverse',{active:design.reverse,disabled:!editable}))+
      column(nodeButton('ArrowUp','移到前面','up',canUp),nodeButton('ArrowDown','移到后面','down',canDown),
        lmenu('Network','布局','smartArtOrganization',{disabled:!editable||!canBranch}))),
    group('版式',layoutGallery+unfold('版式','smartArtLayouts')),
    group('SmartArt 样式',menu('Palette','更改颜色','smartArtColors',{disabled:!editable})+
      styleGallery+unfold('SmartArt 样式','smartArtStyles')),
    group('重置',big('RotateCcw','重置图形','smartArtReset',{disabled:!editable})),
  ];
}

function smartArtFormat(ctx) {
  const disabled=!ctx.smartArt?.editable;
  if(!ctx.smartArt) return [];
  return [
    group('形状',menu('Shapes','更改形状','smartArtShape',{disabled})+
      column(line('Maximize2','放大','smartArtScale',{arg:'larger',disabled}),line('Minimize2','缩小','smartArtScale',{arg:'smaller',disabled}))),
    group('形状样式',column(line('PaintBucket','形状填充','smartArtFormat',{arg:'fill',disabled}),
      line('Pencil','形状轮廓','smartArtFormat',{arg:'stroke',disabled}))),
    group('艺术字样式',big('Type','文字填充','smartArtFormat',{arg:'textFill',disabled})),
    arrange(ctx),group('大小',big('Scaling','大小','smartArtSize',{disabled})),
  ];
}

/**
 * @brief 渲染选中三维模型时的调整、视图、排列和大小命令。
 * @param {object} ctx 文档和选区的功能区状态。
 * @returns {string[]} 三维模型上下文选项卡中的各组命令。
 */
function model3D(ctx) {
  /// 模型尺寸使用厘米输入，编辑器统一保存为布局像素。
  const model=ctx.editor.state.selection.node?.attrs;
  if (!model) return [];
  const disabled=!ctx.editor.isEditable;
  const size=(axis,label,glyph)=>`<label class="word-model-ribbon-size">${icon(glyph)}<span>${label}</span>
    <input type="number" step="0.1" min="0.64" max="47.63" data-change="modelField" data-model-field="${axis}"
      aria-label="${label}（厘米）" value="${Number((model[axis]*2.54/96).toFixed(2))}" ${disabled?'disabled':''}><span>厘米</span></label>`;
  return [group('调整',splitTool('Box','3D 模型','insertModel3D','modelSources',{large:true,disabled})+
      splitTool('RotateCcw','重置 3D 模型','resetModel3D','modelReset',{large:true,disabled}),null,'word-model-adjust'),
    group('3D 模型视图',modelViewStrip(model,disabled),'modelFormat','word-model-ribbon-views'),
    group('辅助功能',big('TextSelect','替换文字','modelAlt',{disabled})),arrange(ctx),
    group('大小',big('ZoomIn','平移与缩放','modelPanZoom',{active:ctx.modelPanZoom,disabled})+
      column(size('height','高度','MoveVertical'),size('width','宽度','MoveHorizontal')),'modelFormat')];
}

/**
 * @brief 显示所选公式可用的本地结构、转换和编辑命令。
 * @param {object} ctx 文档及选区上下文。
 * @returns {string[]} 各公式功能组。
 */
function equation(ctx) {
  /// 菜单预设和手动编辑共用同一个原生公式写入流程。
  const disabled = !ctx.editor.isEditable;
  return [
    group('工具',splitTool('=π','公式','equationEdit','equationGallery',{large:true,disabled})),
    group('转换',column(line('Binary','专业','equationDisplay',{arg:'professional',disabled}),
      line('Code2','线性','equationDisplay',{arg:'linear',disabled}))),
    group('结构',menu('=½','分数','equationFraction',{disabled})+menu('=x²','上下标','equationScript',{disabled})+
      menu('=√','根式','equationRadical',{disabled})+menu('=∑','大型运算符','equationOperator',{disabled})+
      menu('=( )','括号','equationBracket',{disabled})+menu('=f(x)','函数','equationFunction',{disabled})+
      menu('Grid3X3','矩阵','equationMatrix',{disabled})),
  ];
}

/**
 * @brief 显示通过已安装应用核对过的本地绘图工具组。
 * @param {object} ctx 当前选区、笔刷和编辑权限。
 * @returns {string[]} 绘图功能组。
 */
function draw(ctx) {
  const disabled=!ctx.editor.isEditable;
  /// 选项卡保留明确的绘图激活状态，普通选择仍交给正文编辑器。
  return [group('撤消',column(line('Undo2','撤消','undo',{disabled}),line('Redo2','恢复','redo',{disabled}))),
    group('绘图工具',big('MousePointer2','选择','inkTool',{arg:'select',active:ctx.inkTool==='select',disabled})+
      big('LassoSelect','套索选择','inkTool',{arg:'lasso',active:ctx.inkTool==='lasso',disabled})+
      big('Eraser','橡皮擦','inkTool',{arg:'eraser',active:ctx.inkTool==='eraser',disabled})+wordInkPenRibbon(ctx)),
    group('重播',big('PlayCircle','墨迹重播','inkReplay',{color:'green'}))];
}

const renderers = { home,insert,draw,design,layout,references,mailings,review,view,help,tableDesign,table,picture,shapeFormat,smartArtDesign,smartArtFormat,chartDesign,chartFormat,model3D,headerFooter,developer,equation };
const renderedMarkup=new WeakMap();

export function renderRibbon(root, tab, ctx) {
  const value=`<div class="ribbon-groups">${(renderers[tab] || renderers.home)(ctx).join('')}</div><button type="button" class="ribbon-collapse" data-menu="ribbonDisplay" aria-label="功能区显示选项" title="功能区显示选项">${icon('ChevronDown')}</button>`;
  if (renderedMarkup.get(root)===value) return;
  const active=root.ownerDocument?.activeElement;
  const label=active&&root.contains(active)?active.getAttribute('aria-label'):null;
  const scroll=root.dataset.ribbonTab===tab?root.querySelector('.ribbon-groups')?.scrollLeft||0:0;
  root.dataset.ribbonTab=tab;
  root.innerHTML=value;
  renderedMarkup.set(root,value);
  paintIcons(root);
  root.querySelector('.ribbon-groups').scrollLeft=scroll;
  if (label) Array.from(root.querySelectorAll('button[aria-label]')).find(button=>!button.disabled&&button.getAttribute('aria-label')===label)?.focus({preventScroll:true});
}

export function getRibbonCommands(ctx) {
  const detached = document.createElement('div');
  const commands = [];
  for (const [tab, render] of Object.entries(renderers)) {
    detached.innerHTML = render(ctx).join('');
    for (const element of detached.querySelectorAll('button:not(:disabled)[aria-label]')) {
      const { action, arg, menu } = element.dataset;
      if ((action || menu) && !commands.some(item => item.label === element.getAttribute('aria-label'))) {
        commands.push({ tab, label: element.getAttribute('aria-label'), action, arg, menu });
      }
    }
  }
  return commands;
}

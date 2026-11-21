import { escapeHtml as h, fonts, sizes } from './model.js';
import { actionAttrs, icon, option, paintIcons } from './ui.js';
import { objectTypes } from './object-layout.js';
import { smartArtRibbonGallery } from './smart-art-design.js';
import { wordSelectionFont } from './word-typography.js';

export const tabs = { file:'文件',home:'开始',insert:'插入',design:'设计',layout:'布局',references:'引用',mailings:'邮件',review:'审阅',view:'视图',help:'帮助',tableDesign:'表格设计',table:'表格布局',picture:'图片格式',shapeFormat:'形状格式',smartArtDesign:'SmartArt 设计',smartArtFormat:'格式',headerFooter:'页眉和页脚' };
export const styles = [ ['normal', '正文', 'AaBbCcDd'], ['compact', '无间隔', 'AaBbCc'], ['h1', '标题 1', '标题 1'], ['h2', '标题 2', '标题 2'], ['h3', '标题 3', '标题 3'], ['title', '标题', '标题'], ['subtitle', '副标题', '副标题'], ['quote', '引用', 'AaBbCcDd'] ];

const arrow = () => icon('ChevronDown', 'chevron');
const glyph = name => name ? icon(name) : '';

function tool(name, label, action, options = {}) {
  const text = options.large || options.text;
  return `<button type="button" class="r-tool ${options.large ? 'large' : text ? 'small-text' : 'small'} ${options.color || ''} ${options.active ? 'active' : ''}" title="${h(label)}" aria-label="${h(label)}" ${actionAttrs(action, options.arg, options.menu)} ${options.active!==undefined?`aria-pressed="${Boolean(options.active)}"`:''} ${options.disabled ? 'disabled' : ''}>${glyph(name)}${text ? `<span class="tool-label">${h(label)}</span>` : ''}${options.menu ? arrow() : ''}</button>`;
}

function splitTool(name,label,action,menuKey,{large=false,arg,active,disabled,swatch}={}) {
  const status=active!==undefined?`aria-pressed="${Boolean(active)}"`:'';
  const classes=`r-split ${large?'r-split-large':'r-split-small'}${swatch?' r-split-color':''}`;
  return `<div class="${classes}"${swatch?` style="--command-swatch:${h(swatch)}"`:''}>
    <button type="button" class="r-tool split-main" title="${h(label)}" aria-label="${h(label)}" ${actionAttrs(action,arg)} ${status} ${disabled?'disabled':''}>${glyph(name)}${swatch?'<span class="command-swatch" aria-hidden="true"></span>':''}</button>
    <button type="button" class="r-tool split-arrow" title="${h(label)}选项" aria-label="${h(label)}选项" ${actionAttrs(null,null,menuKey)} ${disabled?'disabled':''}>${large?`<span class="tool-label">${h(label)}</span>`:''}${arrow()}</button>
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

function dropdown(label, field, values, chosen, style, format = String) {
  return `<select class="r-select ${style || ''}" data-change="${field}" aria-label="${label}">${values.map(value => option(format(value),value,String(value)===String(chosen))).join('')}</select>`;
}

function layoutNumber(label, key, value, unit, iconName) {
  return `<label class="r-number">${icon(iconName)}<span>${label}:</span><input data-change="${key}" type="number" min="0" max="300" value="${h(value || 0)}" aria-label="${label}"><span>${unit}</span></label>`;
}

function home(ctx) {
  const { editor, prefs, ribbonColors={} } = ctx;
  const noSelection=editor.state?.selection.empty===true;
  const attrs = wordSelectionFont(editor);
  const selectedFont = attrs.fontFamily === 'DengXian' ? fonts[0] : attrs.fontFamily || fonts[0];
  const selectedSize = parseFloat(attrs.fontSize || '10.5');
  const chineseSizes = {42:'初号',36:'小初',26:'一号',24:'小一',22:'二号',18:'小二',16:'三号',15:'小三',14:'四号',12:'小四',10.5:'五号',9:'小五',7.5:'六号',6.5:'小六',5.5:'七号',5:'八号'};
  const mark = (name, label, key, color) => small(name, label, 'mark', { arg: key, active: editor.isActive(key), color });
  const align = (name, label, key) => small(name, label, 'align', { arg: key, active: editor.isActive({ textAlign: key }) || (key === 'justify' && !editor.getAttributes('paragraph').textAlign && !editor.getAttributes('heading').textAlign) });
  const list = (name, label, key) => small(name, label, key, { active: editor.isActive(key) });
  const paragraphStyle=editor.getAttributes('paragraph').paragraphStyle || 'normal';
  const headingLevel=editor.getAttributes('heading').level;
  const activeStyle=headingLevel?`h${headingLevel}`:paragraphStyle;
  const gallery = `<div class="style-gallery">${styles.slice(0, 4).map(([value, title, sample]) => `<button type="button" class="style-card style-${value}" data-action="style" data-arg="${value}" aria-pressed="${value===activeStyle}" title="${title}"><span>${sample}</span><small>${title}</small></button>`).join('')}${smenu('ChevronDown', '更多样式', 'styles')}</div><div class="style-collapsed">${menu('Paintbrush', '样式', 'styles', { color: 'blue' })}</div>`;
  return [
    group('剪贴板', splitTool('Clipboard','粘贴','clipboard','paste',{arg:'paste',large:true,disabled:!editor.isEditable}) +
      column(small('Scissors','剪切','clipboard',{arg:'cut',disabled:noSelection||!editor.isEditable}),
        small('Copy','复制','clipboard',{arg:'copy',disabled:noSelection}),small('Paintbrush','格式刷','formatPainter',{color:'orange'})), 'clipboardPane', 'r-clipboard'),
    group('字体', column(
      row(dropdown('字体','font',[...new Set([...fonts,selectedFont])],selectedFont,'font-family'),
        dropdown('字号','fontSize',[...new Set([...sizes,...Object.keys(chineseSizes).map(Number),selectedSize])].sort((a,b)=>a-b),selectedSize,'font-size',value=>chineseSizes[value]||String(value)),
        small('AArrowUp','增大字号','growFont'),small('AArrowDown','减小字号','shrinkFont'),smenu('CaseSensitive','更改大小写','case'),
        small('Eraser','清除所有格式','clearFormat',{color:'purple'}),small('Languages','拼音指南','ruby'),small('SquareAsterisk','字符边框','characterBorder',{active:editor.isActive('characterBorder')})),
      row(mark('Bold','加粗 (Ctrl+B)','bold'),mark('Italic','倾斜 (Ctrl+I)','italic'),mark('Underline','下划线 (Ctrl+U)','underline'),
        mark('Strikethrough','删除线','strike'),mark('Subscript','下标','subscript'),mark('Superscript','上标','superscript'),
        smenu('=A','文字效果','fontColor',{color:'blue'}),
        splitTool('Highlighter','文本突出显示颜色','highlight','highlight',{arg:'recent',swatch:ribbonColors.highlight||'#ffff00'}),
        splitTool('=A','字体颜色','fontColor','fontColor',{arg:'recent',swatch:ribbonColors.fontColor||'#ff0000'}),
        small('=A','字符底纹','shadeText'),small('Circle','带圈字符','enclose'))
    ), 'fontDialog', 'r-font'),
    group('段落', column(
      row(list('List','项目符号','bulletList'),list('ListOrdered','编号','orderedList'),smenu('ListTree','多级列表','lists'),
        small('IndentDecrease','减少缩进','indent',{arg:-18}),small('IndentIncrease','增加缩进','indent',{arg:18}),
        small('MoveHorizontal','首行缩进','firstLine'),small('ArrowDownAZ','排序','sort'),small('Pilcrow','显示/隐藏编辑标记','marks',{active:prefs.marks})),
      row(align('AlignLeft','左对齐','left'),align('AlignCenter','居中','center'),align('AlignRight','右对齐','right'),
        align('AlignJustify','两端对齐','justify'),small('AlignHorizontalSpaceAround','分散对齐','align',{arg:'justify'}),
        smenu('ListCollapse','行和段落间距','spacing'),smenu('PaintBucket','底纹','shade'),smenu('Grid2X2','边框','borders'))
    ), 'paragraphDialog', 'r-paragraph'),
    group('样式', gallery, 'stylesPane', 'r-styles'),
    group('编辑', `<div class="edit-full">${column(lmenu('Search','查找','search'),line('Replace','替换','replaceDialog'),lmenu('MousePointer2','选择','select'))}</div><div class="edit-collapsed">${menu('Search','编辑','editing')}</div>`,null,'r-edit'),
    group('语音', menu('Mic','听写','dictation',{ color:'blue' })),
    group('编辑器', big('PenLine','编辑器','proof',{ color:'blue' })),
  ];
}

function insert() {
  return [
    group('页面', `<div class="compact-stack">${column(lmenu('FileText','封面','cover'), line('File','空白页','blankPage'), line('SeparatorHorizontal','分页','pageBreak'))}</div><div class="expanded-stack">${menu('FileText','封面','cover')}${big('File','空白页','blankPage')}${big('SeparatorHorizontal','分页','pageBreak')}</div>`),
    group('表格', menu('Table','表格','insertTable',{ color:'blue' })),
    group('插图',menu('Image','图片','pictures',{color:'blue'})+`<div class="compact-stack">${column(lmenu('Shapes','形状','shapes',{color:'blue'}),line('Sticker','图标','insertIcons',{color:'blue'}),line('Box','3D 模型','modelInfo',{color:'blue'}))}${column(line('Workflow','SmartArt','diagram',{color:'green'}),line('ChartColumn','图表','chart',{color:'blue'}),line('ScanLine','屏幕截图','screenImage'))}</div><div class="expanded-stack">${menu('Shapes','形状','shapes',{color:'blue'})}${big('Sticker','图标','insertIcons',{color:'blue'})}${big('Box','3D 模型','modelInfo',{color:'blue'})}${big('Workflow','SmartArt','diagram',{color:'green'})}${big('ChartColumn','图表','chart',{color:'blue'})}${big('ScanLine','屏幕截图','screenImage')}</div>`),
    group('媒体', big('Film','联机视频','videoLink',{ color:'blue' })),
    group('链接', `<div class="compact-stack">${menu('Link2','链接','links')}</div><div class="expanded-stack">${column(lmenu('Link2','链接','links'),line('Bookmark','书签','bookmark'),line('ExternalLink','交叉引用','crossReference'))}</div>`),
    group('批注', big('MessageSquarePlus','批注','newComment',{ color:'green' })),
    group('页眉和页脚', `<div class="compact-stack">${column(lmenu('PanelTop','页眉','headers',{ color:'orange' }), lmenu('PanelBottom','页脚','footers',{ color:'orange' }), lmenu('FileDigit','页码','pageNumbers',{ color:'blue' }))}</div><div class="expanded-stack">${menu('PanelTop','页眉','headers',{ color:'orange' })}${menu('PanelBottom','页脚','footers',{ color:'orange' })}${menu('FileDigit','页码','pageNumbers',{ color:'blue' })}</div>`),
    group('文本', menu('TextCursorInput','文本框','textBox',{ color:'blue' }) + `<div class="expanded-stack">${menu('PanelsTopLeft','文档部件','parts',{ color:'blue' })}${menu('=A','艺术字','wordArt',{ color:'blue' })}${big('CaseUpper','首字下沉','dropCap')}</div>` + column(line('Signature','签名行','signature'),line('CalendarClock','日期和时间','dateTime'),lmenu('SquareStack','对象','insertObject'))),
    group('符号', column(lmenu('=π','公式','equations'), lmenu('Omega','符号','symbols'), line('FileDigit','编号','orderedList'))),
  ];
}

function design() {
  return [group('文档格式', menu('LayoutTemplate','主题','themes',{ color:'blue' }) + menu('Palette','颜色','themeColors',{ color:'green' }) + menu('CaseSensitive','字体','themeFonts') +
    column(lmenu('ListCollapse','段落间距','spacing'),lmenu('Sparkles','效果','themes',{color:'blue'}),line('Check','设为默认值','defaultStyle'))),
    group('页面背景', menu('Stamp','水印','watermarks',{ color:'purple' }) + menu('PaintBucket','页面颜色','pageColor',{ color:'orange' }) + big('PanelTop','页面边框','pageBorder',{ color:'blue' }))];
}

function arrange({ editor, objectGroup }) {
  const selection=editor.state?.selection.node;
  const isSelected=objectTypes.has(selection?.type.name);
  const isFloating=Boolean(isSelected&&selection.attrs.floating);
  const canGroup=objectGroup?.group||objectGroup?.ungroup||objectGroup?.regroup;
  return group('排列',menu('PanelTop','位置','objectPosition',{disabled:!isSelected})+menu('TextWrap','环绕文字','objectWrap',{disabled:!isSelected})+
    menu('Layers','上移一层','objectForward',{disabled:!isFloating})+menu('Layers2','下移一层','objectBackward',{disabled:!isFloating})+
    big('PanelsTopLeft','选择窗格','objects',{color:'orange'})+column(lmenu('AlignCenter','对齐','objectAlign',{disabled:!isSelected}),lmenu('Group','组合','objectGroup',{disabled:!canGroup}),lmenu('RotateCw','旋转','rotate',{disabled:!isSelected})));
}

function layout(ctx) {
  const {editor}=ctx;
  const a = { ...editor.getAttributes('paragraph'), ...Object.fromEntries(Object.entries(editor.getAttributes('heading')).filter(([,value]) => value != null)) };
  return [group('页面设置', menu('TextCursor','文字方向','writingDirection') + menu('PanelsTopLeft','页边距','margins',{ color:'blue' }) + menu('Files','纸张方向','orientation') + menu('FileText','纸张大小','size',{ color:'blue' }) + menu('Columns3','栏','columns',{ color:'blue' }) + column(lmenu('SeparatorHorizontal','分隔符','breaks'), lmenu('ListOrdered','行号','lineNumbers'), lmenu('Baseline','断字','hyphenation')), 'pageSetup'),
    group('稿纸', big('Grid3X3','稿纸设置','grid',{ color:'blue' })),
    group('段落', column('<span>缩进</span>', layoutNumber('左','indentLeft',a.indentLeft,'字符','IndentIncrease'),layoutNumber('右','indentRight',a.indentRight,'字符','IndentDecrease')) + column('<span>间距</span>',layoutNumber('段前','spaceBefore',a.spaceBefore,'磅','ListPlus'),layoutNumber('段后','spaceAfter',a.spaceAfter,'磅','ListEnd')), 'paragraphDialog'),
    arrange(ctx)];
}

function references() {
  return [group('目录',menu('FileText','目录','toc') + column(lmenu('ListPlus','添加文字','headingLevels'),line('FileCheck','更新目录','updateToc'))),
    group('脚注',big('=ab¹','插入脚注','footnote') + column(line('Files','插入尾注','endnote'),line('StepForward','下一条脚注','nextNote'),line('FileText','显示备注','notes')), 'notes'),
    group('引文与书目', menu('BookPlus','插入引文','citation',{ color:'green' }) + column(line('Library','管理源','sources'),'<label class="r-inline-label">样式: <select data-change="citationStyle" aria-label="引文样式"><option>APA</option><option>MLA</option><option>GB/T 7714</option></select></label>',line('BookOpen','书目','bibliography'))),
    group('题注',big('FileImage','插入题注','caption',{ color:'blue' }) + column(line('ListTree','插入表目录','tableIndex'),line('FileCheck','更新表格','tableIndex'),line('ExternalLink','交叉引用','crossReference'))),
    group('索引',big('FilePlus2','标记条目','bookmark',{ color:'green' }) + column(line('FileText','插入索引','insertIndex'),line('FileCheck','更新索引','updateToc'))),
    group('引文目录',big('FileCheck','标记引文','citation',{ color:'green' }) + column(line('ListTree','插入引文目录','bibliography'),line('FileCheck','更新引文目录','updateToc')))];
}

function mailings({ mergeCount, recipient }) {
  const empty = !mergeCount;
  return [group('创建',big('Mail','中文信封','envelope') + big('Mails','信封','envelope') + big('Tags','标签','labels',{ color:'blue' })),
    group('开始邮件合并',menu('MailPlus','开始邮件合并','mergeStart',{ color:'blue' }) + menu('ContactRound','选择收件人','mergeRecipients',{ color:'blue' }) + big('ContactRound','编辑收件人列表','recipients',{ disabled:empty })),
    group('编写和插入域',big('Highlighter','突出显示合并域','highlightFields',{ disabled:empty }) + big('Text','地址块','addressBlock',{ disabled:empty }) + big('FileText','问候语','greeting',{ disabled:empty }) + menu('TableProperties','插入合并域','mergeFields',{ disabled:empty }) + column(lmenu('Files','规则','mergeRules',{ disabled:empty }),line('LayoutList','匹配域','recipients',{ disabled:empty }),line('FileCheck','更新标签','labels',{ disabled:empty }))),
    group('预览结果',big('=«ABC»','预览结果','mergePreview',{ disabled:empty }) + column(row(small('SkipBack','第一条记录','mergeNavigate',{ arg:'first',disabled:empty }),small('ChevronLeft','上一条记录','mergeNavigate',{ arg:-1,disabled:empty }),`<input class="recipient-number" type="number" data-change="recipient" min="1" max="${mergeCount||1}" value="${recipient+1}" aria-label="记录编号" ${empty?'disabled':''}>`,small('ChevronRight','下一条记录','mergeNavigate',{ arg:1,disabled:empty }),small('SkipForward','最后一条记录','mergeNavigate',{ arg:'last',disabled:empty })),line('Search','查找收件人','recipients',{ disabled:empty }),line('ListChecks','检查错误','checkMerge',{ disabled:empty }))),
    group('完成',menu('Files','完成并合并','mergeFinish',{ disabled:empty }))];
}

function review(ctx) {
  return [group('校对',big('PenLine','编辑器','proof',{ color:'blue' }) + big('=ABC','字数统计','wordCount') + big('BookOpen','同义词库','thesaurus')),
    group('语音',big('AudioLines','朗读','readAloud',{ color:'blue' })), group('辅助功能',big('Accessibility','检查辅助功能','accessibility',{ color:'blue' })),
    group('语言',menu('Languages','翻译','translate',{ color:'blue' }) + menu('Globe','语言','language',{ color:'blue' })),
    group('批注',big('MessageSquarePlus','新建批注','newComment',{ color:'green' }) + big('MessageSquareX','删除','deleteComment',{ color:'red' }) + column(line('ArrowLeft','上一条','commentNavigate',{arg:-1}),line('ArrowRight','下一条','commentNavigate',{arg:1}),line('MessageSquare','显示批注','comments'))),
    group('修订',menu('FilePenLine','修订','tracking',{ active:ctx.tracking,color:'blue' }) + column(lmenu('ListFilter','显示以供审阅','reviewDisplay'),line('PanelRight','审阅窗格','revisions'))),
    group('更改',menu('FileCheck','接受','accept',{ color:'green' }) + menu('FileX','拒绝','reject',{ color:'red' }) + column(line('ArrowLeft','上一处','revisionNavigate',{arg:-1}),line('ArrowRight','下一处','revisionNavigate',{arg:1}))),
    group('比较',big('Files','比较','compare',{ color:'blue' })), group('保护',big('LockKeyhole','限制编辑','restrict',{ color:'orange' }))];
}

function check(label, action, checked) {
  return `<label class="r-check"><input type="checkbox" data-toggle="${action}" ${checked ? 'checked' : ''}>${label}</label>`;
}

function view({prefs,mode,split,comparison,windowCount,macroStatus,nativeLayoutAvailable}) {
  return [group('视图',big('BookOpen','阅读视图','readMode',{ active:mode==='read' }) + big('FileText','页面视图','printMode',{ active:mode==='print',color:'blue' }) + big('Globe','Web 版式视图','webMode',{ active:mode==='web',color:'blue' }) + column(line('ListTree','大纲','outline'),line('File','草稿','draftMode'),nativeLayoutAvailable?line('FileScan','原始版式','nativeLayout',{active:mode==='native'}):'')),
    group('沉浸式',big('Scan','专注','focus') + big('BookOpenText','沉浸式阅读器','readMode',{ color:'blue' })),
    group('页面移动',big('ArrowDownUp','垂直','vertical',{ color:'blue' }) + big('ArrowLeftRight','并排','multiplePages',{ color:'blue' })),
    group('显示',column(check('标尺','ruler',prefs.ruler),check('网格线','grid',prefs.grid),check('导航窗格','navigation',prefs.navigation))),
    group('显示比例',big('Search','显示比例','zoomDialog') + big('=100%','100%','zoom100') + column(line('File','一页','onePage'),line('Files','多页','multiplePages'),line('MoveHorizontal','页宽','pageWidth'))),
    group('窗口',big('AppWindow','新建窗口','newWindow',{color:'blue'}) + big('PanelsTopLeft','全部重排','arrangeAll',{disabled:windowCount<2}) + big('Rows2',split?'取消拆分':'拆分','toggleSplit',{active:split}) +
      column(line('Columns2','并排查看','sideBySide',{active:comparison.paired,disabled:windowCount<2}),line('ArrowDownUp','同步滚动','syncScroll',{active:comparison.sync,disabled:!comparison.paired}),line('BetweenHorizontalStart','重设窗口位置','resetComparison',{disabled:!comparison.paired})) + menu('PanelsTopLeft','切换窗口','windowSwitch',{color:'blue'})),group('宏',menu('SquareCode','宏','macros',{active:Boolean(macroStatus),color:'blue'}))];
}

function help() {
  return [group('帮助',big('CircleHelp','帮助','help',{ color:'blue' }) + big('MessageSquare','反馈','about',{ color:'blue' }) + big('GraduationCap','显示培训','help',{ color:'blue' }) + big('Sparkles','新增功能','about',{ color:'blue' }))];
}

function table() {
  const alignments = ['top-left','top-center','top-right','center-left','center-center','center-right','bottom-left','bottom-center','bottom-right'];
  const alignmentLabels = ['靠上左对齐','靠上居中','靠上右对齐','中部左对齐','水平居中','中部右对齐','靠下左对齐','靠下居中','靠下右对齐'];
  const alignmentGlyphs = ['AlignLeft','AlignCenter','AlignRight'];
  const cells = Array.from({length:3},(_,index)=>row(...alignments.slice(index*3,index*3+3).map((name,columnIndex)=>small(alignmentGlyphs[columnIndex],alignmentLabels[index*3+columnIndex],'tableCellAlign',{arg:name}))));
  return [group('表格',menu('Table','选择','tableSelect',{color:'blue'})+column(line('Grid2X2','查看网格线','tableGridlines'),line('TableProperties','属性','tableDialog'))),
    group('行和列',menu('Trash2','删除','tableDelete',{color:'red'})+big('Rows3','在上方插入','tableOp',{arg:'addRowBefore'})+big('Rows3','在下方插入','tableOp',{arg:'addRowAfter'})+big('Columns3','在左侧插入','tableOp',{arg:'addColumnBefore'})+big('Columns3','在右侧插入','tableOp',{arg:'addColumnAfter'})),
    group('合并',column(line('Combine','合并单元格','tableOp',{arg:'mergeCells'}),line('Split','拆分单元格','tableSplitCells'),line('Rows2','拆分表格','splitTable'))),
    group('单元格大小',menu('MoveHorizontal','自动调整','tableAutoFit')+column(line('ArrowDownUp','高度','tableRowHeight'),line('ArrowLeftRight','宽度','tableColumnWidth'),row(small('Rows3','平均分布各行','tableDistribute',{arg:'rows'}),small('Columns3','平均分布各列','tableDistribute',{arg:'columns'})))),
    group('对齐方式',column(...cells)+column(line('TextCursor','文字方向','tableTextDirection'),line('PanelsTopLeft','单元格边距','tableCellMargins'))),
    group('数据',column(line('ArrowDownAZ','排序','tableSort'),line('Table2','重复标题行','tableRepeatHeader'),line('Text','转换为文本','tableConvertText')))];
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

function developer({macroStatus}) {
  return [group('代码',big('Code2','Visual Basic','macroVisualBasic',{color:'blue'})+big('SquareCode','宏','macroList',{color:'blue'})+column(line('CircleDot',macroStatus?'停止录制':'录制宏',macroStatus?'macroStop':'macroRecord'),line('Pause',macroStatus==='paused'?'继续录制':'暂停录制','macroPause',{disabled:!macroStatus}))),
    group('控件',big('TextCursorInput','文本框','textBox',{color:'blue'})+big('Braces','合并域','insertNamedField')),group('保护',big('LockKeyhole','限制编辑','restrict',{color:'orange'}))];
}

function tableDesign() {
  return [group('表格样式选项',column(line('Rows2','标题行','tableRepeatHeader'),line('Grid2X2','查看网格线','tableGridlines'))),group('表格样式',menu('PaintBucket','底纹','tableShade',{color:'orange'})),group('表格属性',big('TableProperties','属性','tableDialog'))];
}

function headerFooter({storyLayout}) {
  const checkStory = (label,key,value) => `<label class="r-check"><input type="checkbox" data-story-option="${key}" ${value?'checked':''}>${label}</label>`;
  return [group('页眉和页脚',menu('PanelTop','页眉','headers',{color:'orange'})+menu('PanelBottom','页脚','footers',{color:'orange'})+menu('FileDigit','页码','pageNumbers',{color:'blue'})),
    group('插入',big('CalendarClock','日期和时间','storyDate',{color:'blue'})+menu('PanelsTopLeft','页眉页脚类型','storyVariants')),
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

const renderers = { home,insert,design,layout,references,mailings,review,view,help,tableDesign,table,picture,shapeFormat,smartArtDesign,smartArtFormat,headerFooter,developer };
const renderedMarkup=new WeakMap();

export function renderRibbon(root, tab, ctx) {
  const value=`<div class="ribbon-groups">${(renderers[tab] || renderers.home)(ctx).join('')}</div><button type="button" class="ribbon-collapse" data-action="collapseRibbon" aria-label="折叠功能区" title="折叠功能区 (Ctrl+F1)">${icon('ChevronDown')}</button>`;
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

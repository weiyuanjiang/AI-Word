import { escapeHtml as h, fonts, lineNumberSettings, lineRestartModes, paperSizes } from './model.js';
import { menuItems } from './ui.js';
import { styles } from './ribbon.js';
import { selectedColumnPreset } from './column-settings.js';

const entry = (label, action, arg, glyph, detail) => ({ label, action, arg, glyph, detail });
const nested = (label, menu, glyph) => ({ label, menu, glyph });
const checked = (item, active) => ({ ...item, active });
const themeColors = ['#ffffff','#000000','#e7e6e6','#44546a','#5b9bd5','#ed7d31','#a5a5a5','#ffc000','#4472c4','#70ad47',
  '#f2f2f2','#7f7f7f','#d0cece','#d6dce4','#deeaf6','#fbe5d5','#ededed','#fff2cc','#dae3f3','#e2efd9',
  '#d9d9d9','#595959','#aeabab','#adb9ca','#bdd7ee','#f8cbad','#dbdbdb','#ffe599','#b4c6e7','#c5e0b3',
  '#c00000','#ff0000','#ffc000','#ffff00','#92d050','#00b050','#00b0f0','#0070c0','#002060','#7030a0'];
const highColors = ['#ffff00','#00ff00','#00ffff','#ff00ff','#0000ff','#ff0000','#000080','#008080','#008000','#800080','#800000','#808000','#808080','#c0c0c0','#000000'];

export function colorMenu(key, title, colors = themeColors) {
  return `<div class="popup-title">${title}</div><div class="color-grid">${colors.map(value => `<button type="button" class="color-cell" style="--swatch:${value}" data-action="${key}" data-arg="${value}" title="${value}" aria-label="${value}"></button>`).join('')}</div>${menuItems([entry(key === 'fontColor' ? '自动' : '无颜色',key,'none','Ban'),entry('其他颜色…','customColor',key,'Palette')])}`;
}

export function tableGrid() {
  return `<div class="popup-title" id="table-grid-label">插入表格</div><div class="table-grid">${Array.from({ length: 80 }, (_, index) => {
    const col = index % 10 + 1, row = Math.floor(index / 10) + 1;
    return `<button type="button" data-action="insertGrid" data-arg="${row},${col}" data-row="${row}" data-col="${col}" aria-label="${col} 列 ${row} 行"></button>`;
  }).join('')}</div>${menuItems([entry('插入表格…','tableDialog',null,'Table'),entry('快速表格','quickTable',null,'CalendarDays')])}`;
}

function symbolMenu(chars, title) {
  return `<div class="popup-title">${title}</div><div class="symbol-grid">${chars.split(' ').map(value => `<button type="button" data-action="insertText" data-arg="${h(value)}" aria-label="${h(value)}">${h(value)}</button>`).join('')}</div>${menuItems([entry('其他符号…','moreSymbol',null,'Omega')])}`;
}

export function menuContent(name,state,layout=state.document.layout,selection={}) {
  const colors = { fontColor:'主题颜色',highlight:'文本突出显示颜色',shade:'段落底纹',pageColor:'页面颜色',tableShade:'表格底纹',pictureBorder:'图片边框' };
  if (colors[name]) return colorMenu(name, colors[name], name === 'highlight' ? highColors : themeColors);
  if (name === 'insertTable') return tableGrid();
  if (name === 'paste') return `<div class="word-paste-caption">粘贴选项:</div>
    <div class="word-paste-choices">
      <button type="button" data-action="clipboard" data-arg="pasteSource" title="保留源格式" aria-label="粘贴"><i data-icon="Clipboard" aria-hidden="true"></i></button>
      <button type="button" data-action="pasteText" title="只保留文本" aria-label="只保留文本"><i data-icon="ClipboardType" aria-hidden="true"></i></button>
    </div>${menuItems([null,entry('选择性粘贴(S)…','pasteSpecial'),entry('设置默认粘贴(A)…','pasteSettings')])}`;
  if (name === 'symbols') return symbolMenu('© ® ™ € ¥ £ ° ± × ÷ ≤ ≥ ≠ ≈ ∑ ∞ ∂ Ω α β γ δ λ μ π √ ∫ … — → ← ✓ ★ ※ ℃ ① ② ③', '符号');
  if (name === 'equations') return symbolMenu('π ∞ ∑ ∫ √ Δ ∂ ≈ ∈ ∅ ≤ ≥ ≠ ± × ÷ → ∇ ² ³ ½ ¼ eⁱπ', '数学符号');
  const menu = {
    quick: [checked(entry('新建','quickSetting','quickNew','FilePlus2'),state.prefs.quickNew),checked(entry('打开','quickSetting','quickOpen','FolderOpen'),state.prefs.quickOpen),checked(entry('打印预览和打印','quickSetting','quickPrint','Printer'),state.prefs.quickPrint),null,entry('其他命令…','options',null,'Settings'),entry('折叠功能区','collapseRibbon',null,'ChevronUp')],
    editingMode: [checked(entry('编辑','printMode',null,'Pencil'),state.mode==='print'), checked(entry('审阅','startReview',null,'FilePenLine'),state.tracking),checked(entry('查看','readMode',null,'Eye'),state.mode==='read')],
    share: [entry('共享副本','openBackstage','share','Share2'),entry('复制文件位置','copyPath',null,'Link2'),entry('以 PDF 发送副本','exportPdf',null,'FileText')],
    styles: styles.map(([key,label]) => entry(label,'style',key,'Type')),
    headingLevels: styles.slice(2,5).map(([key,label]) => entry(label,'style',key,'Heading')),
    case: [entry('句首字母大写','letterCase','sentence'),entry('小写','letterCase','lower'),entry('大写','letterCase','upper'),entry('每个单词首字母大写','letterCase','title'),entry('切换大小写','letterCase','toggle')],
    spacing: [1,1.15,1.5,2,2.5,3].map(value => entry(value.toFixed(value === 1.15 ? 2 : 1),'paragraphValue',`lineHeight,${value}`,'ListCollapse')).concat([null,entry('行距选项…','paragraphDialog')]),
    lists: [entry('项目符号','bulletList',null,'List'),entry('编号','orderedList',null,'ListOrdered'),entry('增加列表级别','listDepth','sink','IndentIncrease'),entry('减少列表级别','listDepth','lift','IndentDecrease')],
    borders: [entry('页面边框…','pageBorder',null,'Square'),entry('插入横线','horizontal',null,'Minus'),entry('无底纹','shade','none','Ban')],
    editing: [entry('查找','find',null,'Search'),entry('高级查找…','findDialog',null,'Search'),entry('替换','replaceDialog',null,'Replace'),entry('转到','goto',null,'ArrowRightToLine'),nested('选择','select','MousePointer2')],
    select: [entry('全选','selectAll',null,'MousePointer2'),entry('选择对象','objects',null,'Layers')],
    dictation: [entry('听写','dictate',null,'Mic'),entry('语言设置','language',null,'Languages')],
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
    margins: [entry('普通','marginPreset','normal','PanelsTopLeft','上、下 2.54 厘米；左、右 3.18 厘米'),entry('窄','marginPreset','narrow','PanelsTopLeft','各边 1.27 厘米'),entry('适中','marginPreset','moderate','PanelsTopLeft','上、下 2.54 厘米；左、右 1.91 厘米'),entry('宽','marginPreset','wide','PanelsTopLeft','上、下 2.54 厘米；左、右 5.08 厘米'),null,entry('自定义页边距…','pageSetup',null,'Settings')],
    orientation: [checked(entry('纵向','layoutValue','orientation,portrait','File'),layout.orientation==='portrait'),checked(entry('横向','layoutValue','orientation,landscape','RectangleHorizontal'),layout.orientation==='landscape')],
    size: [...Object.entries(paperSizes).map(([label,[width,height]]) => checked(entry(label,'layoutValue',`size,${label}`,'File',`${width} × ${height} 毫米`),layout.size===label)), null, entry('其他纸张大小…','pageSetup',null,'Settings')],
    columns: [['1','一栏'],['2','两栏'],['3','三栏'],['left','偏左'],['right','偏右']].map(([value,label])=>
      checked(entry(label,'layoutValue',`columns,${value}`,value==='3'?'Columns3':'Columns2'),
        value===selectedColumnPreset(layout))).concat([null,entry('更多栏…','columnsDialog',null,'Settings')]),
    breaks: [entry('分页符','pageBreak',null,'SeparatorHorizontal'),entry('分栏符','pageBreak','column','Columns2'),entry('文字环绕','hardBreak',null,'CornerDownLeft'),null,entry('下一页','sectionBreak','nextPage','Files'),entry('连续','sectionBreak','continuous','FileText'),entry('偶数页','sectionBreak','evenPage','Files'),entry('奇数页','sectionBreak','oddPage','Files')],
    lineNumbers: [checked(entry('无','lineNumberMode','none'),!layout.lineNumbers),
      ...[['continuous','连续'],...lineRestartModes.filter(([key])=>key!=='continuous')].map(([key,label])=>
        checked(entry(label,'lineNumberMode',key,'ListOrdered'),layout.lineNumbers&&lineNumberSettings(layout).restart===key)),
      checked(entry('禁止用于当前段落','suppressLineNumbers'),Boolean(selection.suppressLineNumbers)),null,
      entry('行编号选项…','pageSetup','pageLayout','Settings')],
    writingDirection: [entry('从左到右','paragraphValue','direction,ltr'),entry('从右到左','paragraphValue','direction,rtl')],
    hyphenation: [checked(entry('无','layoutValue','hyphens,false'),!layout.hyphens),checked(entry('自动','layoutValue','hyphens,true','Baseline'),layout.hyphens)],
    insertObject:[entry('Microsoft Excel 工作表…','insertOleWorksheet',null,'SquareStack'),entry('文件中的文字…','insertFileText',null,'FileText'),entry('插入图片...','picture',null,'Image')],
    objectPosition:['top','middle','bottom'].flatMap((y,row)=>['left','center','right'].map((x,col)=>entry(`${['顶部','中间','底部'][row]}${['靠左','居中','靠右'][col]}`,'objectPosition',`${y}-${x}`,'PanelTop'))).concat([null,entry('其他布局选项…','objectLayout',null,'Settings')]),
    objectWrap:[
      ...[['嵌入型','inline','Pilcrow'],['四周型','square','SquareDashed'],['紧密型','tight','TextWrap'],['穿越型','through','BetweenHorizontalEnd'],
        ['上下型','topAndBottom','SeparatorHorizontal'],['衬于文字下方','behind','Layers'],['浮于文字上方','inFront','SquareStack']]
        .map(([label,value,glyph])=>checked(entry(label,'wrapObject',value,glyph),state.objectWrapMode===value)),
      null,{...entry('编辑环绕顶点','editWrapPoints',null,'Spline'),disabled:!state.objectWrapMode||state.objectWrapMode==='inline'},
      entry('其他布局选项…','objectLayout',null,'Settings'),
    ],
    objectAlign:['left','center','right','top','middle','bottom','distribute-horizontal','distribute-vertical'].map((key,index)=>entry(['左对齐','左右居中','右对齐','顶端对齐','上下居中','底端对齐','横向分布','纵向分布'][index],'objectAlign',key,'AlignCenter')).concat([null,entry('对齐页面','objectAlignScope','page','File'),entry('对齐页边距','objectAlignScope','margin','PanelsTopLeft'),entry('对齐所选对象','objectAlignScope','selected','Group')]),
    objectGroup:[
      {...entry('组合','groupObjects',null,'Group'),disabled:!state.objectGroup?.group},
      {...entry('取消组合','ungroupObjects',null,'Ungroup'),disabled:!state.objectGroup?.ungroup},
      {...entry('重新组合','regroupObjects',null,'Group'),disabled:!state.objectGroup?.regroup},
    ],
    objectForward:[entry('上移一层','objectLayer','forward','Layers'),entry('置于顶层','objectLayer','front','ArrowUpToLine'),entry('浮于文字上方','objectLayer','frontText','SquareStack')],
    objectBackward:[entry('下移一层','objectLayer','backward','Layers2'),entry('置于底层','objectLayer','back','ArrowDownToLine'),entry('衬于文字下方','objectLayer','behindText','SquareStack')],
    rotate: [entry('向右旋转 90°','rotateObject','90','RotateCw'),entry('向左旋转 90°','rotateObject','-90','RotateCcw'),entry('垂直翻转','rotateObject','flipVertical','FlipVertical'),entry('水平翻转','rotateObject','flipHorizontal','FlipHorizontal'),null,entry('其他旋转选项…','objectLayout',null,'Settings')],
    macros:[entry('查看宏','macroList',null,'SquareCode'),state.macroStatus?entry('停止录制','macroStop',null,'Square'):entry('录制宏…','macroRecord',null,'CircleDot'),...(state.macroStatus?[entry(state.macroStatus==='paused'?'继续录制':'暂停录制','macroPause',null,'Pause')]:[]),entry('Visual Basic','macroVisualBasic',null,'Code2','Alt+F11')],
    themes: [checked(entry('Office','layoutValue','theme,office','LayoutTemplate'),layout.theme==='office'),checked(entry('典雅','layoutValue','theme,elegant','LayoutTemplate'),layout.theme==='elegant'),checked(entry('简约','layoutValue','theme,simple','LayoutTemplate'),layout.theme==='simple')],
    themeColors: [entry('Office 蓝','layoutValue','theme,office','Palette'),entry('典雅绿','layoutValue','theme,elegant','Palette'),entry('灰度','layoutValue','theme,simple','Palette')],
    themeFonts: fonts.map(value => entry(value,'setFont',value,'Type')),
    watermarks: [entry('机密','layoutValue','watermark,机密','Stamp'),entry('草稿','layoutValue','watermark,草稿','Stamp'),entry('自定义水印…','watermark',null,'Pencil'),entry('删除水印','layoutValue','watermark,','Trash2')],
    toc: [entry('自动目录','insertToc',null,'ListTree'),entry('更新目录','updateToc',null,'FileCheck'),entry('移除目录','removeToc',null,'Trash2')],
    citation: [entry('添加新源…','citation',null,'BookPlus'),entry('管理源…','sources',null,'Library')],
    mergeStart: [entry('信函','mergeType','信函','FileText'),entry('信封','envelope',null,'Mail'),entry('标签','labels',null,'Tags'),entry('目录','mergeType','目录','ListOrdered')],
    mergeRecipients: [entry('使用现有列表…','loadRecipients',null,'FolderOpen'),entry('键入新列表…','newRecipients',null,'ContactRound')],
    mergeFields: (state.merge.headers || []).map(value => entry(value,'insertField',value,'Type')),
    mergeRules: [entry('插入记录顺序','recordNumber',null,'ListOrdered')],
    mergeFinish: [entry('编辑单个文档…','finishMerge',null,'Files'),entry('导出合并文档…','saveMerge',null,'Save')],
    translate: [entry('翻译所选文字','translate',null,'Languages')],
    language: [entry('设置校对语言…','language',null,'Languages')],
    tracking: [checked(entry('修订此文档','tracking',null,'FilePenLine'),state.tracking)],
    reviewDisplay: [checked(entry('所有标记','reviewView','all'),state.review==='all'),checked(entry('无标记','reviewView','final'),state.review==='final'),checked(entry('原始状态','reviewView','original'),state.review==='original')],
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
    search: [entry('查找','find',null,'Search'),entry('高级查找…','findDialog',null,'Search'),entry('替换','replaceDialog',null,'Replace'),entry('转到','goto',null,'ArrowRightToLine'),checked(entry('区分大小写','matchCase'),state.find.matchCase)],
  };
  return menu[name]?.length ? menuItems(menu[name]) : '<div class="popup-title">请先选择收件人列表</div>';
}

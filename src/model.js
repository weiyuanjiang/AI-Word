import { allLanguageLabels } from './i18n.js';

/** @brief 本机 Word 纸张菜单的默认打印规格，尺寸单位为毫米。 */
export const paperSizes = {
  Letter:[215.9,279.4], Tabloid:[279.4,431.8], Legal:[215.9,355.6], Statement:[139.7,215.9], Executive:[184.2,266.7],
  A3:[297,420], A4:[210,297], A5:[148,210], B4:[257,364], B5:[182,257],
  '信封 #9':[98.4,225.4], '信封 #10':[104.8,241.3], 'C size sheet':[431.8,558.8],
  '信封 DL':[110,220], '信封 C5':[162,229], '信封 C4':[229,324], '信封 B5':[176,250], '信封 Monarch':[98.4,190.5],
  '日式明信片':[100,148], 'Super B':[305,487], A6:[105,148],
  '日式信封 Kaku #2':[240,332], '日式信封 Chou #3':[120,235], '日式信封 Chou #4':[90,205], '日式信封 You #4':[105,235],
  'Architecture ASheet':[228.6,304.8], 'Architecture BSheet':[304.8,457.2], 'Business Card 2x 3 5':[50.8,88.9],
  'Business Card 55x 85mm':[55,85], 'Business Card 55x 91mm':[55,91], 'English 14x 17':[355.6,431.8],
  'English Photo L':[88.9,127], 'Japan Chou 40 Envelope':[90,225], 'Metric Photo L':[89,119],
  'North America 3x 5':[76.2,127], 'North America 5x 8':[127,203.2], 'Photo 10x 12':[254,304.8],
  'Photo 4x 4':[101.6,101.6], 'Photo 5x 5':[127,127], 'Photo 89x 89mm':[89,89], 'Credit Card':[54,86],
  'North America 4x 6':[101.6,152.4], 'North America 5x 7':[127,177.8], 'North America 8x 10':[203.2,254],
  '16 开':[184,260], '32 开':[130,184], '大 32 开':[140,203],
};
/** @brief 在保留文件规格标识的同时显示本机 Word 中的中文纸张名称。 */
export const paperNames = { Letter:'信纸',Legal:'法律专用纸',B4:'B4 (JIS)',B5:'B5 (JIS)',custom:'自定义大小' };

export const marginPresets = {
  normal: { top: 25.4, right: 31.8, bottom: 25.4, left: 31.8 },
  narrow: { top: 12.7, right: 12.7, bottom: 12.7, left: 12.7 },
  moderate: { top: 25.4, right: 19.1, bottom: 25.4, left: 19.1 },
  wide: { top: 25.4, right: 50.8, bottom: 25.4, left: 50.8 },
  mirror: { top:25.4,right:25.4,bottom:25.4,left:31.8 },
};

/** @brief 文档节在 OOXML 中保存的文字方向。 */
export const sectionTextDirections = ['lrTb','tbRl','btLr','lrTbV','tbRlV','tbLrV'];

export const defaultLayout = {
  size: 'A4', orientation: 'portrait', margins: marginPresets.normal, columns: 1, color: '#ffffff',
  header:'',footer:'',headerDistance:15,footerDistance:17.5,pageNumber:'',watermark:'',border:false,lineNumbers:false,theme:'office',
  textDirection:'lrTb',hyphens:false,
  /** @brief 新建简体中文文档以 15.6 磅的行网格排版。 */
  documentGrid:'lines',gridLinePitch:15.6*25.4/72,
};

export const multiplePageModes = [
  ['normal','普通'], ['mirror','对称页边距'], ['two','拼页'], ['book','书籍折页'], ['reverseBook','反向书籍折页'],
];
export const pageSides = ['top','right','bottom','left'];
export const lineRestartModes = [['newPage','每页重新编号'], ['newSection','每节重新编号'], ['continuous','连续编号']];
export const pageBorderStyles = [
  ['single','单实线'], ['thick','粗实线'], ['double','双实线'], ['triple','三实线'],
  ['dotted','点线'], ['dashed','虚线'], ['dashSmallGap','短划线'], ['dotDash','点划线'],
  ['dotDotDash','双点划线'], ['wave','波浪线'], ['doubleWave','双波浪线'],
];

/** @brief 定义新用户的界面、格式标记与文档保存默认设置。 */
export const defaultPreferences = {
  navigation: false, ruler: false, grid: false, zoom: 100,
  marks: false, paragraphMarks: true, spaceMarks: false, tabMarks: false,
  showHighlights: true, printBackground: false, repeatedWords: true,
  showMiniToolbar:true, livePreview:true, collapseSearch:false, screenTips:'feature',
  autosave: false, defaultSaveFormat: 'docx', theme: 'system', language: 'zh-CN', uiLanguage: 'zh-CN', pastePlain: false,
  pageWhiteSpace:true,printDrawings:true,autoRecover:true,autoRecoverMinutes:10,keepUnsaved:false,
  defaultSaveDirectory:'',recentCount:50,allowTextDrag:true,protectedView:true,
  /** @brief 本机高级编辑设置的初始状态。 */
  typingReplacesSelection:true,selectWholeWord:false,linkCtrlClick:true,insertKeyOvertype:true,overtype:false,
  showDrawingObjects:true,showCropMarks:true,doNotCompressImages:true,imageDpi:220,
};

/** @brief 绘图参考线、吸附和显示间隔的本机默认设置。 */
export const defaultDrawingGrid = {
  guides:true,pageGuides:true,marginGuides:true,paragraphGuides:true,objectSnap:true,
  horizontal:.82,vertical:.5,marginOrigin:true,originX:3.17,originY:2.54,
  displayVertical:false,verticalEvery:2,horizontalEvery:2,snapHidden:false,
};
export const fonts = ['等线 (中文正文)', '宋体', '微软雅黑', '黑体', '仿宋', '楷体', 'Aptos', 'Calibri', 'Arial', 'Times New Roman', 'Courier New'];
export const sizes = [8, 9, 10, 10.5, 11, 12, 14, 16, 18, 20, 22, 24, 26, 28, 36, 48, 72];
export const languageLabels = allLanguageLabels;

export const colorIsValid = value => typeof value === 'string' && /^#[0-9a-f]{6}$/i.test(value);
export const clamp = (value, low, high) => Math.min(high, Math.max(low, value));
export const fontName = value => (value === fonts[0] || /^(?:等线|等線|DengXian)\s*\(/i.test(String(value || ''))) ? 'DengXian' : value;
export const escapeHtml = value => String(value ?? '').replace(/[&<>"']/g, c => ({ '&': '&amp;', '<': '&lt;', '>': '&gt;', '"': '&quot;', "'": '&#39;' })[c]);
export const textNode = (text, marks) => ({ type: 'text', text: String(text), ...(marks?.length ? { marks } : {}) });
export const paragraph = (text = '', attrs) => ({ type: 'paragraph', ...(attrs ? { attrs } : {}), ...(text ? { content: [textNode(text)] } : {}) });
export const heading = (text, level = 1) => ({ type: 'heading', attrs: { level }, content: [textNode(text)] });

/**
 * @brief 校验从文件和本机设置读取的自定义颜色或字体方案。
 * @param {object} scheme 方案名称及配色或字体映射。
 * @param {string} kind 主题属性标识。
 * @returns {object|null} 可用于编辑和保存的方案。
 */
export function normalizeWordThemeScheme(scheme,kind) {
  /// 用户可重用同名方案；字段长度限制保障功能区标签与 Word 格式兼容。
  const name=String(scheme?.name||'').trim().slice(0,80);
  if (!name) return null;
  if (kind==='themeColors') {
    const colors=scheme?.colors;
    return Array.isArray(colors)&&colors.length===12&&colors.every(colorIsValid)?{name,colors:colors.slice()}:null;
  }
  /// 两对字体分别对应标题和正文的西文、简体中文映射。
  const fonts=scheme?.fonts;
  if (!Array.isArray(fonts)||fonts.length!==2||fonts.some(pair=>!Array.isArray(pair)||pair.length!==2)) return null;
  const families=fonts.map(pair=>pair.map(value=>String(value||'').trim().slice(0,80)));
  return families.flat().every(value=>/^[\p{L}\p{N}\p{M} ._()@-]+$/u.test(value))?{name,fonts:families}:null;
}

export function makeDocument(title = '文档1', content = [paragraph()], layout = {}, notes = []) {
  return { title, path: null, source: null, layout: normalizeLayout(layout), content: { type: 'doc', content }, notes, dirty: false };
}

export function normalizeLayout(layout = {}) {
  const next = { ...defaultLayout, ...layout };
  /// 自定义纸张统一使用毫米，固定纸型继续按规格标识解析。
  next.customPaper = next.size==='custom' && Array.isArray(next.customPaper) && next.customPaper.length===2 &&
    next.customPaper.every(value=>Number(value)>=25.4 && Number(value)<=558.8) ? next.customPaper.map(Number) : null;
  if (!Object.hasOwn(paperSizes,next.size) && !next.customPaper) next.size = 'A4';
  next.orientation = next.orientation === 'landscape' ? 'landscape' : 'portrait';
  /// 用原生节属性表示文字方向，旧文档默认使用横排。
  next.textDirection=sectionTextDirections.includes(next.textDirection)?next.textDirection:'lrTb';
  /// 自定义段距的磅值和行距倍数与对话框可输入的范围一致。
  if (next.customSpacing) next.customSpacing={
    before:clamp(Number(next.customSpacing.before)||0,0,1584),
    after:clamp(Number(next.customSpacing.after)||0,0,1584),
    line:clamp(Number(next.customSpacing.line)||1,0.5,12),
  };
  /// 大写单词断字默认启用，连续次数为零表示没有限制。
  next.hyphenateCaps=next.hyphenateCaps!==false;
  next.hyphenLimit=boundedInteger(next.hyphenLimit,0,32767,0);
  next.multiplePages = multiplePageModes.some(([mode]) => mode === next.multiplePages) ? next.multiplePages : 'normal';
  if (next.bookFoldPages != null) next.bookFoldPages = boundedInteger(next.bookFoldPages,0,256,0);
  next.margins = { ...marginPresets.normal };
  const [width, height] = dimensions(next);
  for (const side of pageSides) {
    /// 小幅纸张也保留有效的正文区域，统一处理默认边距和文档边距。
    const value=Number(layout.margins?.[side] ?? marginPresets.normal[side]);
    const length=['left','right'].includes(side)?width:height;
    next.margins[side]=clamp(Number.isFinite(value)?value:marginPresets.normal[side],0,Math.max(0,length/2-12));
  }
  next.color = colorIsValid(next.color) ? next.color : '#ffffff';
  /// 自定义方案可从旧文档和本机偏好安全恢复。
  next.wordThemeColors=normalizeWordThemeScheme(next.wordThemeColors,'themeColors');
  next.wordThemeFonts=normalizeWordThemeScheme(next.wordThemeFonts,'themeFonts');
  next.columns = [1, 2, 3].includes(Number(next.columns)) ? Number(next.columns) : 1;
  if (next.lineNumbering != null) next.lineNumbering = lineNumberSettings(next);
  if (next.pageBorder != null) {
    next.pageBorder = pageBorderSettings(next);
    next.border = Boolean(Object.keys(next.pageBorder.sides).length);
  }
  if (next.gutter!=null) {
    next.gutterPosition = next.gutterPosition==='top'&&!facingPages(next)?'top':'left';
    const space=next.gutterPosition==='top'?height-next.margins.top-next.margins.bottom:width-next.margins.left-next.margins.right;
    next.gutter=clamp(Number(next.gutter)||0,0,Math.max(0,space-18));
  }
  for (const field of ['headerDistance','footerDistance']) if (next[field]!=null) next[field]=clamp(Number(next[field])||0,0,height/3);
  if (next.verticalAlign!=null && !['top','center','justify','bottom'].includes(next.verticalAlign)) next.verticalAlign='top';
  if (next.gridLinePitch!=null) next.gridLinePitch=clamp(Number(next.gridLinePitch)||5,2,25);
  /// 字符间距是相对于正文基准字号的偏移，保留大字号下的合法负偏移。
  if (next.gridCharacterSpace!=null) next.gridCharacterSpace=clamp(Number(next.gridCharacterSpace)||0,-1637.5,100);
  /// 恢复存档中的绘图网格配置，沿用默认选项补齐早期文件中的字段。
  if (next.drawingGrid) next.drawingGrid=drawingGridSettings(next.drawingGrid);
  /// 文档默认文字属性同时供编辑器与 DOCX 样式使用。
  if (next.defaultTextFormat) next.defaultTextFormat=defaultTextFormatSettings(next.defaultTextFormat);
  for (const key of ['header', 'footer', 'watermark']) next[key] = String(next[key] || '').slice(0, 400);
  return next;
}

/**
 * @brief 校验绘图参考线配置及网格尺寸。
 * @param {object} [value] 文档或本机的已保存设置。
 * @returns {object} 可供绘制和编辑使用的网格信息。
 */
export function drawingGridSettings(value) {
  /// 按默认字段的类型筛选配置，分别约束间距、起点和显示频率。
  const sizes={horizontal:[.05,50],vertical:[.05,50],originX:[0,55.88],originY:[0,55.88],verticalEvery:[1,32],horizontalEvery:[1,32]};
  return Object.fromEntries(Object.entries(defaultDrawingGrid).map(([key,fallback])=>{
    const selected=value?.[key];
    if (typeof fallback==='boolean') return [key,typeof selected==='boolean'?selected:fallback];
    const points=Number(selected);
    return [key,selected!=null&&Number.isFinite(points)?clamp(points,...sizes[key]):fallback];
  }));
}

/** @brief 字体高级设置所用的 Word 原生连字值和界面名称。 */
export const wordFontLigatures=[
  ['none','无'],['standard','仅标准'],['standardContextual','标准和上下文'],
  ['standardHistorical','标准和历史'],['standardDiscretional','标准和任意'],
  ['standardContextualHistorical','标准、上下文和历史'],['standardContextualDiscretional','标准、上下文和任意'],['all','所有'],
];

/**
 * @brief 将字符外观和高级选项校验为可用于渲染与 DOCX 的字体设置。
 * @param {object} value 当前文档或字体窗口的值。
 * @returns {object} 保留显式开关和度量设置的字体对象。
 */
export function wordFontSettings(value) {
  /// 空字体使用主题值，字号采用 Word 支持的半磅精度。
  const font=key=>{
    const name=String(value?.[key]||'').trim().slice(0,80);
    return /^[\p{L}\p{N}\p{M} ._()@-]+$/u.test(name)?name:'';
  };
  const format={
    chinese:font('chinese'),latin:font('latin'),size:Math.round(clamp(Number(value?.size)||11,1,1638)*2)/2,
    color:colorIsValid(value?.color)?value.color:null,
  };
  /// 将兼容的布尔值、数值与枚举按已提交的项目单独保存。
  for (const key of ['bold','italic','strike','doubleStrike','smallCaps','caps','hidden','snapToGrid','contextualAlternates','themeBody']) {
    if (typeof value?.[key]==='boolean') format[key]=value[key];
  }
  const ranges={letterSpacing:[-100,100],position:[-1584,1584],scale:[1,600],kerning:[0,1638],stylisticSet:[0,20]};
  for (const [name,[minimum,maximum]] of Object.entries(ranges)) {
    const number=Number(value?.[name]);
    if (value?.[name]!=null&&Number.isFinite(number)) format[name]=clamp(number,minimum,maximum);
  }
  const variants={underline:undefined,vertical:['baseline','superscript','subscript'],emphasis:['none','dot','comma','circle','underDot'],
    ligatures:wordFontLigatures.map(([key])=>key),numberSpacing:['default','proportional','tabular'],numberForm:['default','lining','oldStyle']};
  /// 下划线值由线型模块解析，基础模型约束字段长度与名称语法。
  for (const [key,choices] of Object.entries(variants)) {
    const candidate=value?.[key];
    if (choices?choices.includes(candidate):/^[a-zA-Z]{1,25}$/.test(candidate||'')) format[key]=candidate;
  }
  if (Object.hasOwn(value||{},'underlineColor')) format.underlineColor=colorIsValid(value.underlineColor)?value.underlineColor:null;
  return format;
}

/**
 * @brief 将正文默认文字与段落设置转换为可写入文档的格式。
 * @param {object} value 当前文档或对话框提供的格式。
 * @returns {object} 已校验的正文字体和段落字段。
 */
export function defaultTextFormatSettings(value) {
  /// 缩进、首行位置与对齐属于段落属性，保留原有字符选项。
  const point=key=>clamp(Number(value?.[key])||0,-1584,1584);
  return {
    ...wordFontSettings(value),
    left:point('left'),right:point('right'),firstLine:point('firstLine'),
    align:['left','center','right','justify'].includes(value?.align)?value.align:'left',
  };
}

const boundedInteger = (value,low,high,fallback) => Number.isFinite(Number(value)) ? clamp(Math.round(Number(value)),low,high) : fallback;
export const isBookFold = layout => ['book','reverseBook'].includes(layout.multiplePages);
export const splitSheets = layout => layout.multiplePages==='two'||isBookFold(layout);
export const facingPages = layout => layout.multiplePages==='mirror'||isBookFold(layout);

export function effectiveMargins(layout, page = 1) {
  const margin={ ...layout.margins };
  if (layout.gutter>0) margin[layout.gutterPosition==='top'?'top':'left']+=layout.gutter;
  if (facingPages(layout) && (page%2===0)!==(layout.multiplePages==='reverseBook')) {
    [margin.left,margin.right]=[margin.right,margin.left];
  }
  return margin;
}

export function sheetDimensions(layout) {
  /// 宽高按横纵方向转换，自定义值保持以纵向尺寸记录。
  const [width,height] = layout.size==='custom' && layout.customPaper || paperSizes[layout.size] || paperSizes.A4;
  return layout.orientation === 'landscape' ? [height, width] : [width, height];
}

export function dimensions(layout) {
  const [width,height] = sheetDimensions(layout);
  if (!splitSheets(layout)) return [width,height];
  return layout.orientation==='landscape' ? [width/2,height] : [width,height/2];
}

export function lineNumberSettings(layout) {
  const value=layout.lineNumbering || {};
  return {
    start:boundedInteger(value.start,1,32767,1),
    countBy:boundedInteger(value.countBy,1,32767,1),
    distance:value.distance==null||!Number.isFinite(Number(value.distance)) ? null : clamp(Number(value.distance),0,1584),
    restart:lineRestartModes.some(([key])=>key===value.restart) ? value.restart : 'newPage',
  };
}

export const defaultBorderSide={ style:'single', width:0.75, color:'#777777', spacing:24 };
export function pageBorderSettings(layout) {
  const option=layout.pageBorder || {};
  const source = option.sides || (layout.border ? Object.fromEntries(pageSides.map(side=>[side,defaultBorderSide])) : {});
  const sides = {};
  for (const side of pageSides) {
    const edge=source[side];
    if (!edge?.style || ['nil','none'].includes(edge.style)) continue;
    sides[side]={
      style:/^[a-zA-Z][a-zA-Z0-9]{0,39}$/.test(edge.style) ? edge.style : 'single',
      width:clamp(Number(edge.width)||0.75,0.25,24),
      color:colorIsValid(edge.color) ? edge.color : null,
      spacing:Number.isFinite(Number(edge.spacing)) ? clamp(Number(edge.spacing),0,31) : 24,
      ...(edge.shadow ? {shadow:true} : {}),
    };
  }
  return {
    sides,
    offset:option.offset==='text'?'text':'page',
    display:['firstPage','notFirstPage'].includes(option.display)?option.display:'allPages',
    zOrder:option.zOrder==='back'?'back':'front',
  };
}

export function getStats(text) {
  const characters = Array.from(text).filter(c => /\S/u.test(c)).length;
  const words = (text.match(/[\p{Script=Han}\p{Script=Hiragana}\p{Script=Katakana}\p{Script=Hangul}]/gu) || []).length +
    (text.replace(/[\p{Script=Han}\p{Script=Hiragana}\p{Script=Katakana}\p{Script=Hangul}]/gu, ' ').match(/[\p{L}\p{N}]+(?:['’\-][\p{L}\p{N}]+)*/gu) || []).length;
  return { characters, words, spaces: Array.from(text).filter(c => c !== '\n').length };
}

export const templates = [
  { name: '空白文档', icon: 'blank', content: () => [paragraph()] },
  { name: '书法字帖', icon: 'calligraphy', content: () => [heading('书法字帖'), paragraph('永　和　兰　亭　清　风', { textAlign: 'center', lineHeight: '2.0' }), paragraph('永　和　兰　亭　清　风', { textAlign: 'center', lineHeight: '2.0' })] },
  { name: '欢迎使用 Word', icon: 'welcome', content: () => [heading('欢迎使用 Word'), paragraph('在这里输入文本，或从“插入”选项卡添加图片、表格与页码。'), heading('设置文本格式', 2), paragraph('选择文本，并在“开始”选项卡中设置字体、段落或样式。')] },
  { name: '插入首个目录教程', icon: 'contents', content: () => [heading('插入首个目录', 1), { type: 'tableOfContents' }, heading('应用标题样式', 2), paragraph('选择段落，在“开始”选项卡中应用标题样式。'), heading('插入目录', 2), paragraph('在“引用”选项卡中选择“目录”。')] },
  { name: '单倍行距（空白）', icon: 'single', content: () => [paragraph('', { lineHeight: '1.0' })] },
];

export const paperSizes = {
  A4: [210, 297], A3: [297, 420], A5: [148, 210], Letter: [215.9, 279.4], Legal: [215.9, 355.6], B5: [182, 257],
};

export const marginPresets = {
  normal: { top: 25.4, right: 31.8, bottom: 25.4, left: 31.8 },
  narrow: { top: 12.7, right: 12.7, bottom: 12.7, left: 12.7 },
  moderate: { top: 25.4, right: 19.1, bottom: 25.4, left: 19.1 },
  wide: { top: 25.4, right: 50.8, bottom: 25.4, left: 50.8 },
};

export const defaultLayout = {
  size: 'A4', orientation: 'portrait', margins: marginPresets.normal, columns: 1, color: '#ffffff',
  header:'',footer:'',headerDistance:15,footerDistance:17.5,pageNumber:'',watermark:'',border:false,lineNumbers:false,theme:'office',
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

export const defaultPreferences = { navigation: true, ruler: false, grid: false, marks: true, zoom: 110, autosave: false, theme: 'system', language: 'zh-CN', pastePlain: false };
export const fonts = ['等线 (中文正文)', '宋体', '微软雅黑', '黑体', '仿宋', '楷体', 'Aptos', 'Calibri', 'Arial', 'Times New Roman', 'Courier New'];
export const sizes = [8, 9, 10, 10.5, 11, 12, 14, 16, 18, 20, 22, 24, 26, 28, 36, 48, 72];
export const languageLabels = { 'zh-CN': '简体中文(中国大陆)', 'en-US': '英语(美国)', 'zh-TW': '繁体中文(台湾)' };

export const colorIsValid = value => typeof value === 'string' && /^#[0-9a-f]{6}$/i.test(value);
export const clamp = (value, low, high) => Math.min(high, Math.max(low, value));
export const fontName = value => value === fonts[0] ? 'DengXian' : value;
export const escapeHtml = value => String(value ?? '').replace(/[&<>"']/g, c => ({ '&': '&amp;', '<': '&lt;', '>': '&gt;', '"': '&quot;', "'": '&#39;' })[c]);
export const textNode = (text, marks) => ({ type: 'text', text: String(text), ...(marks?.length ? { marks } : {}) });
export const paragraph = (text = '', attrs) => ({ type: 'paragraph', ...(attrs ? { attrs } : {}), ...(text ? { content: [textNode(text)] } : {}) });
export const heading = (text, level = 1) => ({ type: 'heading', attrs: { level }, content: [textNode(text)] });

export function makeDocument(title = '文档1', content = [paragraph()], layout = {}, notes = []) {
  return { title, path: null, source: null, layout: normalizeLayout(layout), content: { type: 'doc', content }, notes, dirty: false };
}

export function normalizeLayout(layout = {}) {
  const next = { ...defaultLayout, ...layout };
  if (!(next.size in paperSizes)) next.size = 'A4';
  next.orientation = next.orientation === 'landscape' ? 'landscape' : 'portrait';
  next.multiplePages = multiplePageModes.some(([mode]) => mode === next.multiplePages) ? next.multiplePages : 'normal';
  if (next.bookFoldPages != null) next.bookFoldPages = boundedInteger(next.bookFoldPages,0,256,0);
  next.margins = { ...marginPresets.normal };
  const [width, height] = dimensions(next);
  for (const [side, value] of Object.entries(layout.margins || {})) {
    if (side in next.margins && Number.isFinite(Number(value))) next.margins[side] = clamp(Number(value), 4, (['left', 'right'].includes(side) ? width : height) / 2 - 12);
  }
  next.color = colorIsValid(next.color) ? next.color : '#ffffff';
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
  if (next.gridCharacterSpace!=null) next.gridCharacterSpace=clamp(Number(next.gridCharacterSpace)||0,-10,100);
  for (const key of ['header', 'footer', 'watermark']) next[key] = String(next[key] || '').slice(0, 400);
  return next;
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
  const [width, height] = paperSizes[layout.size] || paperSizes.A4;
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

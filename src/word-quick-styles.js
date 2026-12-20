/**
 * @file word-quick-styles.js
 * @brief 管理开始选项卡的样式图库及 Word 文档内的自定义样式。
 */
import { escapeHtml as h } from './model.js';
import { getUiLanguageMeta, translateUiText } from './i18n.js';

/** @brief WordprocessingML 样式节点使用的命名空间。 */
const namespace='http://schemas.openxmlformats.org/wordprocessingml/2006/main';

/** @brief 依图库的显示顺序登记内置样式，保留段落与字符两种应用方式。 */
export const wordQuickStyles=[
  {key:'normal',label:'正文',id:'Normal'},
  {key:'compact',label:'无间隔',id:'NoSpacing',paragraph:'<w:spacing w:after="0" w:line="240" w:lineRule="auto"/>'},
  {key:'h1',label:'标题 1',id:'Heading1'},
  {key:'h2',label:'标题 2',id:'Heading2'},
  {key:'title',label:'标题',id:'Title'},
  {key:'subtitle',label:'副标题',id:'Subtitle'},
  {key:'subtleEmphasis',label:'不明显强调',id:'SubtleEmphasis',run:'<w:i/><w:color w:val="404040"/>'},
  {key:'emphasis',label:'强调',id:'Emphasis',run:'<w:i/>'},
  {key:'intenseEmphasis',label:'明显强调',id:'IntenseEmphasis',run:'<w:i/><w:color w:val="0E445D"/>'},
  {key:'strong',label:'要点',id:'Strong',run:'<w:b/>'},
  {key:'quote',label:'引用',id:'Quote'},
  {key:'intenseQuote',label:'明显引用',id:'IntenseQuote',paragraph:'<w:spacing w:before="300" w:after="300"/><w:ind w:left="720" w:right="720"/><w:jc w:val="center"/>',font:'<w:i/><w:color w:val="0E445D"/>'},
  {key:'subtleReference',label:'不明显参考',id:'SubtleReference',run:'<w:color w:val="595959"/>'},
  {key:'intenseReference',label:'明显参考',id:'IntenseReference',run:'<w:b/><w:color w:val="0E445D"/>'},
  {key:'bookTitle',label:'书籍标题',id:'BookTitle',run:'<w:b/><w:i/>'},
  {key:'listParagraph',label:'列表段落',id:'ListParagraph',paragraph:'<w:ind w:left="720"/><w:contextualSpacing/>'},
];

/** @brief 段落和字符标识使用同一份样式登记，避免名称与预览状态不一致。 */
const styleKeys=new Map(wordQuickStyles.map(style=>[style.id,style.key]));
const styleByKey=new Map(wordQuickStyles.map(style=>[style.key,style]));

/**
 * @brief 读取文档内部样式部件，缺省时建立空的样式根节点。
 * @param {string|null} source 文档的 WordprocessingML 样式部件。
 * @returns {Element} 可查询或更新的样式根节点。
 */
function styleRoot(source) {
  /// 使用同一命名空间检查导入部件，保留文档已有的样式节点。
  const parser=new DOMParser();
  const root=source?parser.parseFromString(source,'application/xml').documentElement:null;
  return root?.localName==='styles'&&root.namespaceURI===namespace?root:
    parser.parseFromString(`<w:styles xmlns:w="${namespace}"/>`,'application/xml').documentElement;
}

/** @brief 在所属样式节点上读取固定命名空间的属性和子项。 */
const attribute=(node,key='val')=>node?.getAttributeNS(namespace,key);
const child=(node,key)=>Array.from(node?.children||[]).find(item=>item.localName===key&&item.namespaceURI===namespace);

/**
 * @brief 列出当前文档中已加入样式库的自定义段落样式。
 * @param {string|null} source 已保存的样式 XML。
 * @returns {object[]} 带显示名称及编辑所需的资源节点的样式。
 */
function customStyles(source) {
  /// 文档中的自定义样式按保存顺序保留，标识作为操作值。
  if (!source) return [];
  return Array.from(styleRoot(source).children).filter(node=>node.localName==='style'&&
    attribute(node,'type')==='paragraph'&&['1','true','on'].includes(attribute(node,'customStyle'))&&child(node,'qFormat'))
    .map(node=>({key:attribute(node,'styleId'),id:attribute(node,'styleId'),label:attribute(child(node,'name')),node}))
    .filter(style=>style.key&&style.label&&!styleByKey.has(style.key));
}

/**
 * @brief 获取系统及文档内可用的样式。
 * @param {string|null} source 文档内部的样式部件。
 * @param {boolean} [extra=false] 同时提供标题 3 至 6。
 * @returns {object[]} 按显示顺序排列的样式。
 */
export function quickStyleChoices(source,extra=false) {
  /// 快速图库显示常用样式，应用对话框还提供较深的标题级别。
  const headings=extra?[3,4,5,6].map(level=>({key:`h${level}`,id:`Heading${level}`,label:`标题 ${level}`})):[];
  return [...wordQuickStyles,...customStyles(source),...headings];
}

/**
 * @brief 查找样式命令对应的内置定义或文档自定义条目。
 * @param {string} key 样式操作标识。
 * @param {string|null} source 文档内部的样式部件。
 * @returns {object|undefined} 匹配的样式定义。
 */
export function quickStyleDefinition(key,source) {
  /// 优先使用与当前语言对应的内置标识。
  return styleByKey.get(key)||customStyles(source).find(style=>style.key===key);
}

/**
 * @brief 确定光标处应选中的快速样式。
 * @param {object} editor 当前编辑器。
 * @returns {string} 当前字符或段落的样式标识。
 */
export function activeQuickStyle(editor) {
  /// 字符样式优先高亮，未设置时显示段落所用的样式。
  const characterId=editor?.getAttributes('textStyle').wordRunStyleId;
  const character=styleKeys.get(characterId)||characterId;
  const heading=editor?.getAttributes('heading').level;
  const paragraph=editor?.getAttributes('paragraph')||{};
  return character || (heading?`h${heading}`:null) || paragraph.paragraphStyle ||
    (paragraph.wordStyleId && (styleKeys.get(paragraph.wordStyleId)||paragraph.wordStyleId)) ||
    (paragraph.spaceAfter===0&&paragraph.lineHeight===1?'compact':'normal');
}

/**
 * @brief 生成可操作的 Word 样式预览卡片。
 * @param {object} style 图库样式定义。
 * @param {string} active 当前光标处的样式标识。
 * @param {boolean} disabled 当前文档的编辑权限。
 * @returns {string} 带可访问状态的预览按钮。
 */
export function quickStyleTile(style,active,disabled=false) {
  /// 按当前界面语言还原官方 Word 快速样式卡片：简繁中文直接展示样式名，西文/日韩/俄/阿等展示上方 AaBbCcDd 预览 + 下方本地化名称。
  const isBuiltin = styleByKey.has(style.key);
  const meta = getUiLanguageMeta();
  const localizedLabel = isBuiltin ? translateUiText(style.label) : style.label;
  const inner = isBuiltin && meta.twoRowStyles
    ? `<em class="style-sample" data-no-i18n>${h(meta.styleSample)}</em><small class="style-caption" data-no-i18n>${h(localizedLabel)}</small>`
    : `<span>${h(localizedLabel)}</span>`;
  return `<button type="button" class="style-card style-${isBuiltin?style.key:'user'}"
    data-action="style" data-arg="${h(style.key)}" aria-pressed="${active===style.key}"
    title="${h(localizedLabel)}" aria-label="${h(localizedLabel)}"${disabled?' disabled':''}>${inner}</button>`;
}

/**
 * @brief 生成在默认样式部件中使用的原生样式定义。
 * @returns {string} 额外段落及字符样式的 XML。
 */
export function quickStylesXml() {
  /// 仅扩充具有专门格式的内置条目，基础样式继续由文档格式模块提供。
  return wordQuickStyles.filter(style=>style.run||style.paragraph).map(style=>
    `<w:style w:type="${style.run?'character':'paragraph'}" w:styleId="${style.id}">
      <w:name w:val="${h(style.id)}"/><w:basedOn w:val="${style.run?'DefaultParagraphFont':'Normal'}"/><w:qFormat/>
      ${style.paragraph?`<w:pPr>${style.paragraph}</w:pPr>`:''}${style.run||style.font?`<w:rPr>${style.run||style.font}</w:rPr>`:''}</w:style>`).join('');
}

/**
 * @brief 将光标处的常用文本和段落格式保存为命名样式。
 * @param {string|null} source 文档的样式部件。
 * @param {string} label 用户选择的显示名称。
 * @param {object} editor 当前编辑器。
 * @returns {{xml:string,id:string}|null} 独立样式标识和更新后的部件。
 */
export function createQuickStyle(source,label,editor) {
  /// 同名条目时保留现有定义，允许用户输入不同的名字。
  const root=styleRoot(source);
  const name=label.trim().slice(0,100);
  if (!name||quickStyleChoices(source,true).some(style=>style.label.toLocaleLowerCase()===name.toLocaleLowerCase())||
    Array.from(root.children).some(style=>attribute(child(style,'name'))?.toLocaleLowerCase()===name.toLocaleLowerCase())) return null;
  /// 读取当前段落和字符格式，并转换为 Word 原生的半磅与缇单位。
  const id=`WordStyle${crypto.randomUUID().replaceAll('-','')}`;
  const run=editor.getAttributes('textStyle');
  const parent=wordQuickStyles.find(style=>style.id===run.wordRunStyleId)?.run||'';
  const p=editor.getAttributes(editor.isActive('heading')?'heading':'paragraph');
  const size=parseFloat(run.fontSize);
  const color=/^#[\da-f]{6}$/i.test(run.color||'')?run.color.slice(1):parent.match(/w:color w:val="([A-F\d]{6})"/)?.[1];
  const alignment={justify:'both',left:'left',right:'right',center:'center'}[p.textAlign];
  const spacing=[['before',p.spaceBefore],['after',p.spaceAfter]].filter(([,value])=>typeof value==='number'&&Number.isFinite(value))
    .map(([key,value])=>` w:${key}="${Math.round(value*20)}"`).join('');
  const font=typeof run.fontFamily==='string'?h(run.fontFamily.slice(0,100)):'';
  const properties=(font?`<w:rFonts w:ascii="${font}" w:hAnsi="${font}" w:eastAsia="${font}"/>`:'')+
    (Number.isFinite(size)&&size>0?`<w:sz w:val="${Math.round(size*2*(String(run.fontSize).endsWith('px')?.75:1))}"/>`:'')+
    (color?`<w:color w:val="${color}"/>`:'')+
    (editor.isActive('bold')||parent.includes('<w:b/>')?'<w:b/>':'')+
    (editor.isActive('italic')||parent.includes('<w:i/>')?'<w:i/>':'');
  const partial=styleRoot(`<w:styles xmlns:w="${namespace}"><w:style w:type="paragraph" w:customStyle="1" w:styleId="${id}">
    <w:name w:val="${h(name)}"/><w:basedOn w:val="Normal"/><w:qFormat/>
    <w:pPr>${spacing?`<w:spacing${spacing}/>`:''}${alignment?`<w:jc w:val="${alignment}"/>`:''}</w:pPr><w:rPr>${properties}</w:rPr></w:style></w:styles>`);
  /// 保留导入文档的样式，追加单独命名的条目。
  root.append(root.ownerDocument.importNode(partial.firstElementChild,true));
  return {xml:new XMLSerializer().serializeToString(root),id};
}

function importedTableBorderCss(edgeNode) {
  if (!edgeNode) return null;
  const val = attribute(edgeNode);
  if (!val) return null;
  if (['nil', 'none'].includes(val)) return 'hidden';
  const kind = ({ double: 'double', triple: 'double', dotted: 'dotted', dashed: 'dashed', dotDash: 'dashed', dotDotDash: 'dotted' })[val] || 'solid';
  const sz = Math.max(0.25, (Number(attribute(edgeNode, 'sz')) || 4) / 8);
  const rawClr = attribute(edgeNode, 'color');
  const clr = /^[\da-f]{6}$/i.test(rawClr || '') ? `#${rawClr}` : '#000000';
  return `${sz}pt ${kind} ${clr}`;
}

function importedTableRegionDecls(container) {
  const tcPr = child(container, 'tcPr');
  const rPr = child(container, 'rPr');
  const pPr = child(container, 'pPr');
  const cellDecls = [];
  const textDecls = [];
  const shd = child(tcPr, 'shd');
  const fill = attribute(shd, 'fill');
  if (/^[\da-f]{6}$/i.test(fill || '')) cellDecls.push(`background-color:#${fill}`);
  const tcBorders = child(tcPr, 'tcBorders');
  if (tcBorders) {
    for (const side of ['top', 'right', 'bottom', 'left']) {
      const edge = child(tcBorders, side) || child(tcBorders, side === 'left' ? 'start' : side === 'right' ? 'end' : side);
      const css = importedTableBorderCss(edge);
      if (css) cellDecls.push(`border-${side}:${css}`);
    }
    const inH = importedTableBorderCss(child(tcBorders, 'insideH'));
    if (inH === 'hidden') cellDecls.push('border-bottom:hidden');
    const inV = importedTableBorderCss(child(tcBorders, 'insideV'));
    if (inV === 'hidden') cellDecls.push('border-inline-end:hidden');
  }
  const clr = attribute(child(rPr, 'color'));
  if (/^[\da-f]{6}$/i.test(clr || '')) textDecls.push(`color:#${clr}`);
  const sz = Number(attribute(child(rPr, 'sz')));
  if (sz > 0 && sz <= 1200) textDecls.push(`font-size:${sz / 2}pt`);
  if (child(rPr, 'b')) textDecls.push(`font-weight:${attribute(child(rPr, 'b')) === '0' ? '400' : '700'}`);
  if (child(rPr, 'i')) textDecls.push(`font-style:${attribute(child(rPr, 'i')) === '0' ? 'normal' : 'italic'}`);
  const align = attribute(child(pPr, 'jc'));
  if (['both', 'left', 'right', 'center'].includes(align)) textDecls.push(`text-align:${align === 'both' ? 'justify' : align}`);
  return { cellDecls, textDecls };
}

function customTableStyleRules(source, selector) {
  if (!source) return '';
  const tblStyles = Array.from(styleRoot(source).children).filter(node =>
    node.localName === 'style' && attribute(node, 'type') === 'table' && /^[\w-]{1,100}$/.test(attribute(node, 'styleId') || ''));
  const rules = [];
  for (const node of tblStyles) {
    const id = attribute(node, 'styleId');
    const tblSel = `${selector} table[data-word-custom-table-style="${id}"]`;
    const base = importedTableRegionDecls(node);
    if (base.cellDecls.length || base.textDecls.length) {
      rules.push(`${tblSel} > :is(tbody,thead,tfoot) > tr > :is(td,th){${[...base.cellDecls, ...base.textDecls].join(';')}}`);
    }
    const regions = new Map(
      Array.from(node.children)
        .filter(c => c.localName === 'tblStylePr' && c.namespaceURI === namespace)
        .map(c => [attribute(c, 'type'), importedTableRegionDecls(c)])
    );
    const emit = (cellSelectors, region) => {
      if (!region) return;
      const all = [...region.cellDecls, ...region.textDecls];
      if (!all.length) return;
      rules.push(`${cellSelectors.join(',')}{${all.join(';')}}`);
    };
    emit([
      `${tblSel}[data-word-table-look~="bandV"]:not([data-word-table-look~="firstColumn"]) > :is(tbody,thead,tfoot) > tr > :is(td,th):nth-child(odd)`,
      `${tblSel}[data-word-table-look~="bandV"][data-word-table-look~="firstColumn"] > :is(tbody,thead,tfoot) > tr > :is(td,th):nth-child(even)`,
    ], regions.get('band1Vert'));
    emit([
      `${tblSel}[data-word-table-look~="bandV"]:not([data-word-table-look~="firstColumn"]) > :is(tbody,thead,tfoot) > tr > :is(td,th):nth-child(even)`,
      `${tblSel}[data-word-table-look~="bandV"][data-word-table-look~="firstColumn"] > :is(tbody,thead,tfoot) > tr > :is(td,th):nth-child(odd):not(:first-child)`,
    ], regions.get('band2Vert'));
    emit([
      `${tblSel}[data-word-table-look~="bandH"]:not([data-word-table-look~="firstRow"]) > tbody > tr:nth-child(odd of :not(.word-table-page-gap,.word-table-repeat-row)) > :is(td,th)`,
      `${tblSel}[data-word-table-look~="bandH"][data-word-table-look~="firstRow"] > tbody > tr:nth-child(even of :not(.word-table-page-gap,.word-table-repeat-row)) > :is(td,th)`,
    ], regions.get('band1Horz'));
    emit([
      `${tblSel}[data-word-table-look~="bandH"]:not([data-word-table-look~="firstRow"]) > tbody > tr:nth-child(even of :not(.word-table-page-gap,.word-table-repeat-row)) > :is(td,th)`,
      `${tblSel}[data-word-table-look~="bandH"][data-word-table-look~="firstRow"] > tbody > tr:nth-child(odd of :not(.word-table-page-gap,.word-table-repeat-row)):not(:first-child) > :is(td,th)`,
    ], regions.get('band2Horz'));
    emit([`${tblSel}[data-word-table-look~="firstColumn"] > :is(tbody,thead,tfoot) > tr > :is(td,th):first-child`], regions.get('firstCol'));
    emit([`${tblSel}[data-word-table-look~="lastColumn"] > :is(tbody,thead,tfoot) > tr > :is(td,th):last-child`], regions.get('lastCol'));
    emit([`${tblSel}[data-word-table-look~="lastRow"] > :is(tbody,tfoot):last-child > tr:last-child > :is(td,th)`], regions.get('lastRow'));
    emit([
      `${tblSel}[data-word-table-look~="firstRow"] > thead > tr:first-child > :is(td,th)`,
      `${tblSel}[data-word-table-look~="firstRow"]:not(:has(> thead)) > tbody:first-of-type > tr:first-child > :is(td,th)`,
      `${tblSel}[data-word-table-look~="firstRow"] > tbody > tr.word-table-repeat-row > :is(td,th)`,
    ], regions.get('firstRow'));
    emit([`${tblSel}[data-word-table-look~="firstRow"][data-word-table-look~="firstColumn"] > :is(tbody,thead):first-child > tr:first-child > :is(td,th):first-child`], regions.get('nwCell'));
    emit([`${tblSel}[data-word-table-look~="firstRow"][data-word-table-look~="lastColumn"] > :is(tbody,thead):first-child > tr:first-child > :is(td,th):last-child`], regions.get('neCell'));
    emit([`${tblSel}[data-word-table-look~="lastRow"][data-word-table-look~="firstColumn"] > :is(tbody,tfoot):last-child > tr:last-child > :is(td,th):first-child`], regions.get('swCell'));
    emit([`${tblSel}[data-word-table-look~="lastRow"][data-word-table-look~="lastColumn"] > :is(tbody,tfoot):last-child > tr:last-child > :is(td,th):last-child`], regions.get('seCell'));
  }
  return rules.join('');
}

/**
 * @brief 将文档自定义样式的基础排版映射为编辑器预览规则。
 * @param {string|null} source 文档的样式部件。
 * @param {string} selector 编辑器作用域。
 * @returns {string} 受当前文档区域约束的 CSS 规则。
 */
export function quickCustomStyleRules(source,selector) {
  /// 仅转写标量排版属性，字体和选择器值均受语法范围限制。
  const paraRules = customStyles(source).filter(style=>/^[\w-]{1,100}$/.test(style.id)).map(({id,node})=>{
    const r=child(node,'rPr'),p=child(node,'pPr');
    const font=attribute(child(r,'rFonts'),'eastAsia')||attribute(child(r,'rFonts'),'ascii');
    const size=Number(attribute(child(r,'sz')));
    const color=attribute(child(r,'color'));
    const align=attribute(child(p,'jc'));
    const spacing=child(p,'spacing');
    const margins=[['top','before'],['bottom','after']].filter(([,name])=>/^\d+$/.test(attribute(spacing,name)||''))
      .map(([edge,name])=>`margin-${edge}:${Number(attribute(spacing,name))/20}pt`);
    const rules=[font&&/^[^"'\\;{}\r\n<>]{1,100}$/.test(font)&&`font-family:"${font}"`,
      size>0&&size<=1200&&`font-size:${size/2}pt`,/^[\da-f]{6}$/i.test(color||'')&&`color:#${color}`,
      child(r,'b')&&attribute(child(r,'b'))!=='0'&&'font-weight:bold',
      child(r,'i')&&attribute(child(r,'i'))!=='0'&&'font-style:italic',
      ['both','left','right','center'].includes(align)&&`text-align:${align==='both'?'justify':align}`,...margins].filter(Boolean);
    return `${selector} [data-word-style="${id}"]{${rules.join(';')}}`;
  }).join('');
  return paraRules + customTableStyleRules(source, selector);
}

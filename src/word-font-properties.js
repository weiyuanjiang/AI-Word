/**
 * @file word-font-properties.js
 * @brief 将字体外观、字符间距与 OpenType 选项应用于正文、预览和样式部件。
 */
import { fontName, wordFontSettings } from './model.js';
import { cssUnderlineStyle, wordUnderlineStyle } from './word-underline.js';
import { W, attr, child, float, on, val } from './word-xml.js';

/** @brief Word OpenType 字符设置及兼容性标记使用的命名空间。 */
const advancedNamespace='http://schemas.microsoft.com/office/word/2010/wordml';
const compatibilityNamespace='http://schemas.openxmlformats.org/markup-compatibility/2006';
const flags={bold:'b',italic:'i',strike:'strike',doubleStrike:'dstrike',smallCaps:'smallCaps',caps:'caps',hidden:'vanish',snapToGrid:'snapToGrid'};
const fonts={latin:['ascii','hAnsi'],chinese:['eastAsia']};

/**
 * @brief 将字体选项转换为渲染器使用的字体与装饰规则。
 * @param {object} value 文档中的字体设置。
 * @param {string[]} [fallback] 西文与中文主题正文的字体。
 * @returns {string} 可以附加到样式表或预览框中的 CSS 声明。
 */
export function wordFontCssRules(value,fallback=[]) {
  /// 标准字体采用明确选择的字族，再使用当前主题提供的字族。
  const font=wordFontSettings(value);
  const families=[font.latin||fallback[0],font.chinese||fallback[1]].filter(Boolean);
  const lines=[font.underline&&font.underline!=='none'?'underline':'',font.strike||font.doubleStrike?'line-through':''].filter(Boolean);
  const ligatures=font.ligatures?.toLowerCase();
  const features=[
    font.stylisticSet>0?`"ss${String(font.stylisticSet).padStart(2,'0')}" 1`:'',
    ligatures?`"liga" ${Number(ligatures.includes('standard')||ligatures==='all')}, "clig" ${Number(ligatures.includes('contextual')||ligatures==='all')}, "hlig" ${Number(ligatures.includes('historical')||ligatures==='all')}, "dlig" ${Number(ligatures.includes('discretional')||ligatures==='all')}`:'',
    font.contextualAlternates!=null?`"calt" ${Number(font.contextualAlternates)}`:'',
  ].filter(Boolean);
  /// 数字形式和数字宽度可以叠加，保留字体选择器中两项各自的语义。
  const numerals=[{lining:'lining-nums',oldStyle:'oldstyle-nums'}[font.numberForm],
    {proportional:'proportional-nums',tabular:'tabular-nums'}[font.numberSpacing]].filter(Boolean);
  return [
    families.length?`font-family:${[...new Set(families)].map(name=>JSON.stringify(fontName(name))).join(',')},sans-serif`:'',
    `font-size:${font.size}pt`,font.color?`color:${font.color}`:'',
    font.bold!=null?`font-weight:${font.bold?'bold':'normal'}`:'',
    font.italic!=null?`font-style:${font.italic?'italic':'normal'}`:'',
    font.smallCaps?'font-variant-caps:small-caps':'',font.caps?'text-transform:uppercase':'',
    font.hidden?'visibility:hidden':'',lines.length?`text-decoration-line:${lines.join(' ')}`:'',
    lines.length?`text-decoration-style:${font.doubleStrike?'double':cssUnderlineStyle(font.underline)}`:'',
    font.underlineColor?`text-decoration-color:${font.underlineColor}`:'',
    font.vertical&&font.vertical!=='baseline'?`font-variant-position:${font.vertical==='superscript'?'super':'sub'}`:'',
    font.emphasis&&font.emphasis!=='none'?`text-emphasis:${font.emphasis==='underDot'?'dot':font.emphasis}`:'',
    font.emphasis==='underDot'?'text-emphasis-position:under right':'',
    font.letterSpacing?`letter-spacing:${font.letterSpacing}pt`:'',
    font.position?`position:relative;top:${-font.position}pt`:'',
    font.scale&&font.scale!==100?`font-stretch:${font.scale}%`:'',
    font.kerning!=null?`font-kerning:${font.kerning>0&&font.size>=font.kerning?'normal':'none'}`:'',
    features.length?`font-feature-settings:${features.join(', ')}`:'',
    numerals.length?`font-variant-numeric:${numerals.join(' ')}`:'',
  ].filter(Boolean).join(';');
}

/**
 * @brief 在现有 Word 字符格式节点上写入已编辑的字体属性。
 * @param {Element} run WordprocessingML 的字符属性节点。
 * @param {object} value 文档中的字体设置。
 * @returns {void}
 */
export function writeWordFontProperties(run,value) {
  /// 保留已有属性，通过命名空间写入标准 Word 字段与扩展字段。
  const format=wordFontSettings(value);
  const owner=run.ownerDocument;
  const put=(parent,name,properties,namespace=W)=>{
    const prefix=namespace===W?'w':'w14';
    const node=Array.from(parent.children).find(element=>element.localName===name&&element.namespaceURI===namespace)||
      parent.appendChild(owner.createElementNS(namespace,`${prefix}:${name}`));
    for (const [key,field] of Object.entries(properties)) node.setAttributeNS(namespace,`${prefix}:${key}`,String(field));
    return node;
  };
  /// 字族可以单独为中文或西文选择主题正文，并清理原字段的另一种表示。
  const font=put(run,'rFonts',{});
  for (const [key,names] of Object.entries(fonts)) {
    const label=format[key];
    if (!label&&!format.themeBody) continue;
    for (const name of names) {
      const themeAttribute=name+'Theme';
      font.removeAttributeNS(W,label?themeAttribute:name);
      font.setAttributeNS(W,`w:${label?name:themeAttribute}`,label?fontName(label):key==='latin'?'minorHAnsi':'minorEastAsia');
    }
  }
  put(run,'sz',{val:format.size*2});
  const color=put(run,'color',{val:format.color?format.color.slice(1).toUpperCase():'auto'});
  for (const key of ['themeColor','themeTint','themeShade']) color.removeAttributeNS(W,key);
  /// 关闭选项也写出明确值，覆盖样式链上继承的设置。
  for (const [key,name] of Object.entries(flags)) {
    if (format[key]!=null) put(run,name,{val:Number(format[key])});
  }
  const numeric={position:['position',2],scale:['w',1],letterSpacing:['spacing',20],kerning:['kern',2]};
  for (const [key,[name,units]] of Object.entries(numeric)) {
    if (format[key]!=null) put(run,name,{val:Math.round(format[key]*units)});
  }
  if (format.vertical) put(run,'vertAlign',{val:format.vertical});
  if (format.emphasis) put(run,'em',{val:format.emphasis});
  if (format.underline) put(run,'u',{val:format.underline==='none'?'none':wordUnderlineStyle(format.underline),
    color:format.underlineColor?format.underlineColor.slice(1).toUpperCase():'auto'});
  /// OpenType 配置使用 Office 扩展命名空间，并登记旧客户端可跳过的前缀。
  const extras={ligatures:format.ligatures,numSpacing:format.numberSpacing,numForm:format.numberForm,
    cntxtAlts:format.contextualAlternates==null?undefined:Number(format.contextualAlternates)};
  if (Object.values(extras).some(value=>value!=null)||format.stylisticSet!=null) {
    const root=owner.documentElement;
    root.setAttributeNS('http://www.w3.org/2000/xmlns/','xmlns:w14',advancedNamespace);
    const prefixes=(root.getAttributeNS(compatibilityNamespace,'Ignorable')||'').split(/\s+/).filter(Boolean);
    root.setAttributeNS(compatibilityNamespace,'mc:Ignorable',[...new Set([...prefixes,'w14'])].join(' '));
    for (const [name,value] of Object.entries(extras)) {
      if (value!=null) put(run,name,{val:value},advancedNamespace);
    }
    if (format.stylisticSet!=null) {
      const current=child(run,'stylisticSets');
      current?.remove();
      if (format.stylisticSet>0) {
        const sets=put(run,'stylisticSets',{},advancedNamespace);
        put(sets,'styleSet',{id:Math.round(format.stylisticSet)},advancedNamespace);
      }
    }
  }
}

/**
 * @brief 为字体设置读取现有 Word 样式中的可编辑属性。
 * @param {Element} run WordprocessingML 的字符属性节点。
 * @returns {object} XML 中已有的字体属性。
 */
export function readWordFontProperties(run) {
  /// 读取显式属性，调用方可与父样式或文档默认值合并。
  const properties={};
  const font=child(run,'rFonts');
  const chinese=attr(font,'eastAsia'),latin=attr(font,'ascii')||attr(font,'hAnsi');
  if (chinese) properties.chinese=chinese;
  if (latin) properties.latin=latin;
  const color=val(run,'color');
  if (/^[\da-f]{6}$/i.test(color||'')) properties.color='#'+color;
  else if (color==='auto') properties.color=null;
  for (const [key,name] of Object.entries(flags)) {
    const value=on(child(run,name));
    if (value!=null) properties[key]=value;
  }
  for (const [key,name,units] of [['size','sz',2],['position','position',2],['scale','w',1],['letterSpacing','spacing',20],['kerning','kern',2]]) {
    const value=float(val(run,name));
    if (value!=null) properties[key]=value/units;
  }
  for (const [key,name] of [['vertical','vertAlign'],['emphasis','em'],['underline','u'],['ligatures','ligatures'],['numberSpacing','numSpacing'],['numberForm','numForm']]) {
    const value=val(run,name);
    if (value) properties[key]=value;
  }
  const underlineColor=attr(child(run,'u'),'color');
  if (/^[\da-f]{6}$/i.test(underlineColor||'')) properties.underlineColor='#'+underlineColor;
  const contextual=on(child(run,'cntxtAlts'));
  if (contextual!=null) properties.contextualAlternates=contextual;
  const stylisticSet=float(attr(child(child(run,'stylisticSets'),'styleSet'),'id'));
  if (stylisticSet!=null) properties.stylisticSet=stylisticSet;
  return properties;
}

/**
 * @brief 读取文档标准正文样式继承的字符设置。
 * @param {string|null} source Word 样式部件。
 * @returns {object} 文档默认及正文样式合并后的字体属性。
 */
export function wordNormalFont(source) {
  /// 将文档默认字符属性与正文样式明确指定的属性按继承次序合并。
  if (!source) return {};
  const root=new DOMParser().parseFromString(source,'application/xml').documentElement;
  if (root.localName!=='styles') return {};
  const defaults=child(child(child(root,'docDefaults'),'rPrDefault'),'rPr');
  const styles=Array.from(root.children).filter(node=>node.localName==='style'&&attr(node,'type')==='paragraph');
  const normal=styles.find(node=>attr(node,'styleId')==='Normal')||styles.find(node=>['1','true','on'].includes(attr(node,'default')));
  return {...readWordFontProperties(defaults),...readWordFontProperties(child(normal,'rPr'))};
}

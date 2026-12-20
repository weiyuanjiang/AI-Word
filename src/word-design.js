/** @file word-design.js
 *  @brief 使用文档主题资源生成设计图库、编辑版式和 Word 文件部件。
 */
import presets from './word-design-presets.json';
import { defaultTextFormatSettings, escapeHtml as h, fontName, normalizeWordThemeScheme } from './model.js';
import { icon, menuItems } from './ui.js';
import { tableStyleTheme } from './word-table-styles.js';
import { wordFontCssRules, writeWordFontProperties } from './word-font-properties.js';

/** @brief Office 主题和样式部件的命名空间。 */
const drawingNamespace='http://schemas.openxmlformats.org/drawingml/2006/main';
const wordNamespace='http://schemas.openxmlformats.org/wordprocessingml/2006/main';
const themePartType='application/vnd.openxmlformats-officedocument.theme+xml';
/** @brief 颜色槽位按 Word 主题颜色对话框顺序排列。 */
export const wordThemeSlots=['dk1','lt1','dk2','lt2','accent1','accent2','accent3','accent4','accent5','accent6','hlink','folHlink'];
const themeSlots=wordThemeSlots.slice(0,10);
const styleSelectors={ Normal:'p:not([data-paragraph-style])',Title:'[data-paragraph-style="title"]',
  Subtitle:'[data-paragraph-style="subtitle"]',Caption:'[data-paragraph-style="caption"]',Quote:'[data-paragraph-style="quote"]',
  ...Object.fromEntries(Array.from({length:6},(_,index)=>[`Heading${index+1}`,`h${index+1}`])) };

/** @brief 保存并复用已解析的内置样式定义。 */
const styleCache=new Map();
const parse=xml=>new DOMParser().parseFromString(xml,'application/xml').documentElement;
const item=(root,name)=>Array.from(root?.children||[]).find(child=>child.localName===name);
const attr=(element,name='val')=>element?.getAttributeNS(wordNamespace,name);
/** @brief 本机默认 Office 主题的独立配色和字体资源。 */
const officeTheme=presets.themes['Office Theme'];
/** @brief 获取当前主题的名称、配色和原生主题部件。 */
const currentTheme=layout=>(layout.theme==='custom'&&layout.customTheme?.elements
  ? [layout.customTheme.name,layout.customTheme.colors,layout.customTheme.elements] : presets.themes[layout.theme])||presets.themes['Office Theme'];

/** @brief 判断文档是否主动应用了用户切换或导入的自定义主题（区别于打开外部 DOCX 自带的被动 theme1.xml）。 */
export const hasActiveCustomTheme=layout=>Boolean(layout?.customTheme&&!layout.customTheme.imported);

/**
 * @brief 从标准 DrawingML 主题中读取可编辑的设计资源。
 * @param {string|Element} source 本地主题部件。
 * @param {{imported?:boolean}} [options] 是否来自导入文档原始自带的主题部件。
 * @returns {object|null} 已校验的名称、颜色与主题元素。
 */
export function wordCustomTheme(source,{imported=false}={}) {
  /// 只接受具有完整颜色和字体方案的 DrawingML 主题根。
  const root=typeof source==='string'?parse(source):source;
  if (root?.localName!=='theme'||root.namespaceURI!==drawingNamespace) return null;
  const elements=item(root,'themeElements'),palette=item(elements,'clrScheme');
  if (!palette||!item(item(elements,'fontScheme'),'majorFont')||!item(item(elements,'fontScheme'),'minorFont')) return null;
  const colors=themeSlots.map(slot=>{
    const color=item(palette,slot)?.firstElementChild;
    const value=color?.getAttribute('lastClr')||color?.getAttribute('val');
    return /^[a-f\d]{6}$/i.test(value||'')?'#'+value:null;
  });
  if (colors.includes(null)) return null;
  return {name:(root.getAttribute('name')||'自定义主题').slice(0,100),colors,elements:new XMLSerializer().serializeToString(elements),...(imported?{imported:true}:{})};
}

/** @brief 提供设计选项卡中的可编辑段落间距方案，单位为磅。 */
export const paragraphSpacingPresets={
  default:['默认',8,1.16],none:['无段落间距',0,1],compact:['紧凑',4,1],
  tight:['紧密',6,1.15],open:['开放',10,1.15],relaxed:['松散',6,1.5],double:['双倍',8,2],
};

/**
 * @brief 读取文档使用的默认段落间距。
 * @param {object} layout 当前文档设计方案。
 * @returns {Array|null} 方案名称、段后距、行距及段前距。
 */
export function wordDesignSpacing(layout) {
  /// 自定义数值和预设共享渲染及写入路径。
  if (layout.paragraphSpacing==='custom'&&layout.customSpacing) {
    const {before,after,line}=layout.customSpacing;
    return ['自定义',after,line,before];
  }
  return paragraphSpacingPresets[layout.paragraphSpacing]||null;
}

/**
 * @brief 读取文档当前主题的十种基本颜色。
 * @param {object} layout 文档版式。
 * @returns {string[]} 深色、浅色和强调色列表。
 */
export function wordDesignColors(layout) {
  /// 显式颜色组覆盖主题的默认配色。
  return layout.wordThemeColors?.colors.slice(0,10)||
    (layout.themeColors==='Office'?officeTheme[1]:presets.colors[layout.themeColors]?.[1])||currentTheme(layout)[1];
}

/**
 * @brief 按主题槽位读取完整的十种主色和两种链接颜色。
 * @param {object} layout 当前设计方案。
 * @returns {string[]} 可在颜色编辑对话框中操作的十二个 RGB 颜色。
 */
export function wordDesignPalette(layout) {
  /// 独立配色可覆盖主题，链接色读取同一个原生颜色部件。
  if (layout.wordThemeColors) return layout.wordThemeColors.colors;
  const scheme=presets.colors[layout.themeColors]?.[2];
  const schemeNode=scheme?parse(scheme):item(parse((layout.themeColors==='Office'?officeTheme:currentTheme(layout))[2]),'clrScheme');
  return wordDesignColors(layout).concat(wordThemeSlots.slice(10).map((key,index)=>{
    const color=item(schemeNode,key)?.firstElementChild;
    const hex=color?.getAttribute('lastClr')||color?.getAttribute('val');
    return /^[\da-f]{6}$/i.test(hex||'')?'#'+hex:['#467886','#96607d'][index];
  }));
}

/**
 * @brief 读取文档当前主题使用的标题与正文字体。
 * @param {object} layout 文档版式。
 * @returns {string[][]} 每组为拉丁字体和简体中文字体。
 */
export function wordDesignFonts(layout) {
  /// 选定字体库条目时直接采用其字体定义。
  if (layout.wordThemeFonts) return layout.wordThemeFonts.fonts;
  if (presets.fonts[layout.themeFonts]) return presets.fonts[layout.themeFonts][1];
  const scheme=item(parse((layout.themeFonts==='Office'?officeTheme:currentTheme(layout))[2]),'fontScheme');
  return ['majorFont','minorFont'].map(name=>{
    /// 读取 Hans 字体映射，兼顾正文中混排的中文和拉丁文字。
    const group=item(scheme,name);
    return [item(group,'latin')?.getAttribute('typeface'),Array.from(group.children).find(font=>font.getAttribute('script')==='Hans')?.getAttribute('typeface')];
  });
}

/**
 * @brief 获取内置样式的列表和 Word 样式部件。
 * @param {string} name 样式集标识。
 * @returns {Element[]} 所选样式集中的 XML 元素。
 */
function styleEntries(name) {
  /// «文档»保留当前文档的样式定义。
  if (!presets.styles[name]) return [];
  if (!styleCache.has(name)) styleCache.set(name,Array.from(parse(presets.styles[name][1]).children));
  return styleCache.get(name);
}

/**
 * @brief 解析样式条目中的颜色、字体、段距和对齐属性。
 * @param {Element} style 样式 XML。
 * @param {object} layout 当前主题与版式。
 * @param {string[][]} fonts 当前主题字体。
 * @returns {string} CSS 属性串。
 */
function designStyle(style,layout,fonts) {
  /// 把 Word 主题索引和半磅字号映射到编辑器支持的样式。
  const run=item(style,'rPr'),paragraph=item(style,'pPr'),family=item(run,'rFonts');
  const major=/^major/.test(attr(family,'asciiTheme')||attr(family,'hAnsiTheme')||'') || /^Heading|^Title/.test(attr(style,'styleId'));
  const selectedFonts=fonts[major?0:1];
  const families=[attr(family,'ascii')||selectedFonts[0],attr(family,'eastAsia')||selectedFonts[1]].filter(Boolean);
  const spacing=item(paragraph,'spacing'),size=Number(attr(item(run,'sz')))/2;
  const paint=item(run,'color'),palette=wordDesignColors(layout);
  const key=attr(paint,'themeColor');
  const color=palette[themeSlots.indexOf(({text1:'dk1',text2:'dk2',background1:'lt1',background2:'lt2'})[key]||key)]||
    (/^[\da-f]{6}$/i.test(attr(paint)||'')?`#${attr(paint)}`:'');
  const align=({left:'left',center:'center',right:'right',both:'justify'})[attr(item(paragraph,'jc'))];
  const space=(name)=>attr(spacing,name)!=null?`${Number(attr(spacing,name))/20}pt`:'';
  return [
    families.length&&`font-family:${families.map(name=>JSON.stringify(fontName(name))).join(',')},sans-serif`,
    size&&`font-size:${size}pt`,color&&`color:${color}`,align&&`text-align:${align}`,
    item(run,'b')&&`font-weight:${attr(item(run,'b'))==='0'?'400':'700'}`,
    item(run,'i')&&`font-style:${attr(item(run,'i'))==='0'?'normal':'italic'}`,
    item(run,'caps')&&'text-transform:uppercase',item(run,'smallCaps')&&'font-variant:small-caps',
    space('before')&&`margin-top:${space('before')}`,space('after')&&`margin-bottom:${space('after')}`,
  ].filter(Boolean).join(';');
}

/**
 * @brief 为当前设计选项生成编辑与打印共用的样式规则。
 * @param {object} layout 文档版式。
 * @param {string} root 样式作用范围。
 * @returns {string} 局部 CSS 规则。
 */
export function wordDesignRules(layout,root) {
  /// 即使导入文档继续使用自己的字体，也为新版表格提供稳定的主题色。
  const headingColors=wordDesignColors(layout);
  const tableTheme=tableStyleTheme(headingColors);
  const activeTheme=Boolean(presets.themes[layout.theme]||hasActiveCustomTheme(layout));
  const activeFonts=Boolean(layout.themeFonts||layout.wordThemeFonts||activeTheme);
  const activeColors=Boolean(layout.themeColors||layout.wordThemeColors||activeTheme);
  /// 在文档未主动应用内置主题、配色或字体集时保留 styles.xml 原有样式与字体（不以被动 theme1.xml 强行覆盖标题为蓝色）。
  if (!layout.wordStyleSet&&!activeFonts&&!activeColors&&!layout.paragraphSpacing&&!layout.defaultTextFormat) return `${root}{${tableTheme}}`;
  const fonts=wordDesignFonts(layout);
  const styles=styleEntries(layout.wordStyleSet).map(style=>{
    const selector=styleSelectors[attr(style,'styleId')];
    return selector?`${root} ${selector}{${designStyle(style,layout,fonts)}}`:'';
  });
  const fontRule=(type)=>fonts[type].filter(Boolean).map(name=>JSON.stringify(name)).join(',');
  /// 先写主动选定的主题字体和标题强调色，再由具体样式、段距选项和直接格式覆盖。
  const headings=['h1','h2','h3','h4','h5','h6'].map(tag=>`${root} ${tag}`).join(',');
  const headingDeclarations=[activeFonts&&`font-family:${fontRule(0)},sans-serif`,activeColors&&`color:${headingColors[4]}`].filter(Boolean).join(';');
  const spacing=wordDesignSpacing(layout);
  /// 正文默认格式按普通段落选择器生成，局部编辑通过行内声明优先。
  let defaults='';
  if (layout.defaultTextFormat) {
    const format=defaultTextFormatSettings(layout.defaultTextFormat);
    defaults=`${root} p:not([data-paragraph-style]):is(:not([data-word-style]),[data-word-style="Normal"]){${wordFontCssRules(format,fonts[1])};`+
      `margin-inline-start:${format.left}pt;margin-inline-end:${format.right}pt;text-indent:${format.firstLine}pt;text-align:${format.align}}`;
  }
  /// 表格样式、标题和正文使用相同的主题配色。
  const rootDecl=[activeFonts&&`font-family:${fontRule(1)},sans-serif`,tableTheme].filter(Boolean).join(';');
  return `${root}{${rootDecl}}${headingDeclarations?`${headings}{${headingDeclarations}}`:''}`+
    styles.join('')+defaults+(spacing?`${root} p{line-height:calc(${spacing[2]} * var(--word-line-base, 1.28em));margin-bottom:${spacing[1]}pt${spacing[3]!=null?`;margin-top:${spacing[3]}pt`:''}}`:'');
}

/**
 * @brief 生成与当前设计设置对应的 Office 主题部件。
 * @param {object} layout 文档版式。
 * @param {string} [imported] 打开文档时保留的主题 XML。
 * @returns {{xml:string,type:string}|null} 可保存的主题部件。
 */
export function wordDesignTheme(layout,imported) {
  /// 原有主题作为底板；选中新的主题时将其作为颜色、字体和图形效果的来源。
  const selected=presets.themes[layout.theme]||(layout.theme==='custom'&&layout.customTheme?.elements?currentTheme(layout):null);
  const custom=layout.themeColors||layout.themeFonts||layout.themeEffects||layout.wordThemeColors||layout.wordThemeFonts;
  if (!selected&&!custom) return imported?{xml:imported,type:themePartType}:null;
  const source=selected||currentTheme(layout);
  const base=(!selected&&imported)||`<a:theme xmlns:a="${drawingNamespace}" name="${h(source[0])}">${source[2]}</a:theme>`;
  const root=parse(base);
  const elements=item(root,'themeElements');
  if (!elements) return null;
  /// 自定义颜色使用完整槽位写回标准主题方案。
  const palette=layout.wordThemeColors;
  const customColors=palette?`<a:clrScheme xmlns:a="${drawingNamespace}" name="${h(palette.name)}">${wordThemeSlots.map((tag,index)=>
    `<a:${tag}><a:srgbClr val="${palette.colors[index].slice(1).toUpperCase()}"/></a:${tag}>`).join('')}</a:clrScheme>`:'';
  /// Office 的三个方案可以分别应用于其他主题。
  const officeElements=parse(officeTheme[2]);
  const options=[['clrScheme',customColors||presets.colors[layout.themeColors]?.[2],layout.themeColors],
    ['fontScheme',presets.fonts[layout.themeFonts]?.[2],layout.themeFonts],['fmtScheme',presets.effects[layout.themeEffects]?.[1],layout.themeEffects]];
  for (const [tag,xml,id] of options) {
    /// 将独立颜色、字体、效果库的 XML 节点放回正确的主题槽位。
    const old=item(elements,tag);
    const next=xml?parse(xml):id==='Office'?item(officeElements,tag):null;
    if (old&&next) old.replaceWith(root.ownerDocument.importNode(next,true));
  }
  if (layout.wordThemeFonts) {
    /// 在现有主题字体部件中更新西文及简体中文字体，保留其他文字系统的映射。
    const scheme=item(elements,'fontScheme');
    scheme?.setAttribute('name',layout.wordThemeFonts.name);
    for (const [index,key] of ['majorFont','minorFont'].entries()) {
      const group=item(scheme,key);
      if (!group) continue;
      const [latin,chinese]=layout.wordThemeFonts.fonts[index];
      item(group,'latin')?.setAttribute('typeface',latin);
      item(group,'ea')?.setAttribute('typeface',chinese);
      const hans=Array.from(group.children).find(node=>node.getAttribute('script')==='Hans')||root.ownerDocument.createElementNS(drawingNamespace,'a:font');
      hans.setAttribute('script','Hans');
      hans.setAttribute('typeface',chinese);
      if (!hans.parentNode) group.append(hans);
    }
  }
  return {xml:new XMLSerializer().serializeToString(root),type:themePartType};
}

/**
 * @brief 在现有 Word 样式部件中应用选中的内置样式集。
 * @param {Element} root 现有样式部件。
 * @param {object} layout 当前文档版式。
 */
export function applyWordDesignStyles(root,layout) {
  /// 以 Office 样式标识替换内置项，已有用户样式及部件默认值继续可用。
  const styles=new Map(Array.from(root.children).filter(style=>style.localName==='style').map(style=>[attr(style,'styleId'),style]));
  for (const style of styleEntries(layout.wordStyleSet)) {
    const previous=styles.get(attr(style,'styleId'));
    const copy=root.ownerDocument.importNode(style,true);
    /// 只引用文档已有的列表部件，样式集中的模板编号留给当前文档生成。
    item(item(copy,'pPr'),'numPr')?.remove();
    if (previous) previous.replaceWith(copy);
    else root.append(copy);
  }
  const spacing=wordDesignSpacing(layout);
  const normal=Array.from(root.children).find(style=>attr(style,'styleId')==='Normal');
  const activeCustom=hasActiveCustomTheme(layout);
  if (normal&&(spacing||layout.themeFonts||layout.wordThemeFonts||presets.themes[layout.theme]||activeCustom||layout.defaultTextFormat)) {
    /// 将主题正文字体和段距写入正文样式，以便其他 Word 客户端采用相同设置。
    const childOrAppend=(parent,name)=>{
      const created=item(parent,name)||root.ownerDocument.createElementNS(wordNamespace,`w:${name}`);
      if (!created.parentNode) parent.append(created);
      return created;
    };
    if (spacing) {
      const node=childOrAppend(childOrAppend(normal,'pPr'),'spacing');
      if (spacing[3]!=null) node.setAttributeNS(wordNamespace,'w:before',String(Math.round(spacing[3]*20)));
      node.setAttributeNS(wordNamespace,'w:after',String(Math.round(spacing[1]*20)));
      node.setAttributeNS(wordNamespace,'w:line',String(Math.round(spacing[2]*240)));
      node.setAttributeNS(wordNamespace,'w:lineRule','auto');
    }
    if (layout.themeFonts||layout.wordThemeFonts||presets.themes[layout.theme]||activeCustom) {
      const node=childOrAppend(childOrAppend(normal,'rPr'),'rFonts');
      const [,font]=wordDesignFonts(layout);
      node.removeAttributeNS(wordNamespace,'asciiTheme');
      node.removeAttributeNS(wordNamespace,'hAnsiTheme');
      node.removeAttributeNS(wordNamespace,'eastAsiaTheme');
      for (const [name,value] of [['ascii',font[0]],['hAnsi',font[0]],['eastAsia',font[1]]]) {
        if (value) node.setAttributeNS(wordNamespace,`w:${name}`,value);
      }
      if (!layout.wordStyleSet||layout.wordStyleSet==='document') {
        /// 使用强调色更新标准标题，保留自定义样式集自身的颜色。
        const palette=wordDesignColors(layout);
        for (const [id,style] of styles) if (/^Heading[1-9]$/.test(id)) {
          const color=childOrAppend(childOrAppend(style,'rPr'),'color');
          color.setAttributeNS(wordNamespace,'w:val',palette[4].slice(1).toUpperCase());
        }
      }
    }
    /// 将字号、字体、缩进和对齐写入标准正文样式，便于 Word 继续编辑。
    if (layout.defaultTextFormat) {
      const format=defaultTextFormatSettings(layout.defaultTextFormat);
      const paragraph=childOrAppend(normal,'pPr');
      const run=childOrAppend(normal,'rPr');
      const indentation=childOrAppend(paragraph,'ind');
      const attribute=(node,name,value)=>node.setAttributeNS(wordNamespace,'w:'+name,String(value));
      for (const name of ['left','right']) attribute(indentation,name,Math.round(format[name]*20));
      indentation.removeAttributeNS(wordNamespace,format.firstLine<0?'firstLine':'hanging');
      attribute(indentation,format.firstLine<0?'hanging':'firstLine',Math.round(Math.abs(format.firstLine)*20));
      attribute(childOrAppend(paragraph,'jc'),'val',format.align==='justify'?'both':format.align);
      writeWordFontProperties(run,format);
    }
  }
}

/**
 * @brief 绘制样式集图库中显示标题、正文和列表的文档图样。
 * @param {string} id 样式集标识。
 * @param {string} label 样式集名称。
 * @param {object} layout 预览使用的主题。
 * @returns {string} 样式按钮。
 */
function styleTile(id,label,layout) {
  /// 分别呈现标题、一级标题与正文，直接使用本机样式集的字号、颜色和段距。
  const entries=styleEntries(id==='document'?(layout.wordStyleSet||'word2023'):id);
  const fonts=wordDesignFonts(layout);
  const sample=(styleId,fallback)=>{
    const style=entries.find(entry=>attr(entry,'styleId')===styleId);
    return style?designStyle(style,layout,fonts):fallback;
  };
  const title=sample('Title','font-size:28pt;text-align:center');
  const heading=sample('Heading1','font-size:16pt;color:#0e445d');
  const body=sample('Normal','font-size:11pt');
  return `<button type="button" class="word-style-set-tile" data-action="designPreset" data-arg="wordStyleSet,${h(id)}" title="${h(label)}" aria-label="${h(label)}" aria-pressed="${(layout.wordStyleSet||'document')===id}">
    <span class="style-set-sample" aria-hidden="true"><span class="style-set-page">
      <span class="style-set-title" style="${h(title)}">标题</span><span class="style-set-heading" style="${h(heading)}">标题 1</span>
      <span class="style-set-body" style="${h(body)}">这个示例展示文档的标题、正文及段落样式。格式设置使页面内容清晰并保持一致。文档以选定的配色和字体显示。</span>
    </span></span></button>`;
}

/**
 * @brief 渲染设计功能区内置样式系列表。
 * @param {object} layout 文档版式。
 * @returns {string} 带滚动和展开控件的样式集区域。
 */
export function wordStyleStrip(layout) {
  /// 固定第一项为文档原有样式，滚动容器显示内置集合。
  const entries=[['document',['文档']],...Object.entries(presets.styles)];
  return `<div class="word-style-set-strip"><div data-word-style-strip>${entries.map(([id,[label]])=>styleTile(id,label,layout)).join('')}</div>
    <div class="word-style-set-step"><button type="button" data-action="scrollDesignStyles" data-arg="-1" title="向上滚动" aria-label="向上滚动">${icon('ChevronUp')}</button>
    <button type="button" data-action="scrollDesignStyles" data-arg="1" title="向下滚动" aria-label="向下滚动">${icon('ChevronDown')}</button>
    <button type="button" data-menu="wordStyleSets" title="样式集" aria-label="样式集">${icon('ChevronDown')}</button></div></div>`;
}

/**
 * @brief 以主题有效颜色和字体显示真实安装资源的缩略图。
 * @param {string} id 内置主题标识。
 * @param {object} layout 主题选择及文档设置。
 * @returns {string} 带主题应用命令的按钮。
 */
function themeTile(id,layout) {
  /// 图集索引与原始主题部件一一对应，示例文字随字体方案变化。
  const keys=Object.keys(presets.themes);
  const index=keys.indexOf(id);
  const [label,colors]=presets.themes[id];
  const families=wordDesignFonts({theme:id});
  const selected=(layout.theme==='office'?'Office Theme':layout.theme)===id;
  return `<button class="word-theme-tile" type="button" title="${h(label)}" aria-label="${h(label)}" data-action="designPreset"
    data-arg="theme,${h(id)}" aria-pressed="${selected}"><span class="word-theme-sample"
    style="--word-theme-x:${index%8};--word-theme-y:${Math.floor(index/8)};--word-theme-text:${colors[0]}">
    <span style="font-family:${h(JSON.stringify(families[0][1]||families[0][0]))}">文</span><span
    style="font-family:${h(JSON.stringify(families[1][1]||families[1][0]))}">文</span></span><span>${h(label)}</span></button>`;
}

/**
 * @brief 以线条和段距标记绘制对应的间距选项。
 * @param {string} id 间距方案。
 * @param {number} line 预设行距。
 * @returns {string} 可缩放预览图。
 */
function spacingIcon(id,line) {
  /// 紧密和双倍间距直接改变样本行的垂直分布。
  const step=2.5+2*line;
  const rows=Array.from({length:Math.min(6,Math.floor(29/step)+1)},(_,index)=>`M2 ${4+index*step}h28`).join('');
  const arrow=id==='none'?'':`<path d="M16 21v11m-5-4 5 4 5-4" stroke="#287797" stroke-width="1" fill="none"/>`;
  return `<svg class="word-spacing-icon" viewBox="0 0 32 35" aria-hidden="true"><path d="${rows}" stroke="#777" fill="none" stroke-width=".8"/>${arrow}</svg>`;
}

/**
 * @brief 生成内置和本机自定义颜色或字体的图库预览行。
 * @param {string} name 主题方案类别。
 * @param {object} layout 当前文档设计方案。
 * @param {object} preferences 本机自定义主题库。
 * @returns {string} 两组预览与自定义菜单命令。
 */
function themeSchemesMenu(name,layout,preferences) {
  /// 将 Word 默认方案和常用方案固定在图库前面。
  const colors=name==='themeColors';
  const library=colors?presets.colors:presets.fonts;
  const builtIn=colors?['Office','Office 2013 - 2022','Office 2007 - 2010','Grayscale','Blue Warm','Blue','Blue II','Blue Green',
    'Green','Green Yellow','Yellow','Yellow Orange','Orange','Orange Red','Red Orange','Red','Red Violet','Violet','Violet II','Median','Paper']:
    ['Office','Office 2013 - 2022','Office 2007 - 2010','Calibri','Arial','Corbel','Candara','Franklin Gothic','Century Gothic','Tw Cen MT'];
  const labels={'Blue Warm':'蓝色暖调','Blue Green':'蓝绿色','Green Yellow':'黄绿色','Yellow Orange':'黄橙色',
    Orange:'橙色','Orange Red':'橙红色','Red Violet':'紫红色',Violet:'紫罗兰色','Violet II':'紫罗兰色 II',Median:'中性',Paper:'纸张'};
  const key=colors?'wordThemeColors':'wordThemeFonts';
  const custom=preferences[key]||[];
  const style=layout[key];
  const rows=(id,caption,data,active)=>{
    /// 色带使用深浅顺序的十个色块，字体行分别展示中文标题和正文字形。
    const [title,body]=colors?[]:data.map(pair=>pair[1]||pair[0]);
    const swatches=colors?`<span class="word-theme-swatches">${[0,1,2,3,4,5,6,7,8,9].map(index=>`<i style="background:${data[index]}"></i>`).join('')}</span>`:'';
    const preview=colors?swatches:`<span class="word-theme-fonts"><span style="font-family:${h(JSON.stringify(title))}">文</span><span
      style="font-family:${h(JSON.stringify(body))}">文</span></span>`;
    return `<button type="button" class="menu-item" data-action="designPreset" data-arg="${name},${h(id)}" aria-pressed="${active}">
      ${preview}<span>${colors?h(caption):`<strong>${h(caption)}</strong><span>${h(title)}</span><span>${h(body)}</span>`}</span></button>`;
  };
  const localRows=custom.map((stored,index)=>{
    const entry=normalizeWordThemeScheme(stored,name);
    return entry?rows('custom:'+index,entry.name,colors?entry.colors:entry.fonts,
      Boolean(style&&JSON.stringify(entry)===JSON.stringify(style))):'';
  }).join('');
  const builtInRows=[...new Set([...builtIn,...Object.keys(library)])].map(id=>{
    const [caption,data]=id==='Office'?['Office',colors?officeTheme[1]:wordDesignFonts({themeFonts:'Office'})]:library[id];
    return rows(id,labels[id]||caption,data,!style&&(layout[name]===id||!layout[name]&&!layout.customTheme&&
      ['office','Office Theme'].includes(layout.theme)&&id==='Office'));
  }).join('');
  return `<div class="word-design-menu"><div class="word-design-options" aria-label="${colors?'颜色':'字体'}">
    ${localRows?'<div class="menu-heading">自定义</div>'+localRows:''}<div class="menu-heading">Office</div>${builtInRows}</div>
    <div class="word-design-menu-commands">${menuItems([{label:colors?'自定义颜色(C)...':'自定义字体(C)...',
      action:colors?'customThemeColors':'customThemeFonts'}])}</div></div>`;
}

/**
 * @brief 展示与主题效果可切换的轮廓、填充和阴影缩略图。
 * @param {object} layout 当前文档主题。
 * @returns {string} Office 主题效果图库。
 */
function themeEffectsMenu(layout) {
  /// 主题效果按照本机 Word 中的顺序排列。
  const order=['Office','Office 2007 - 2010','Subtle Solids','Banded Edge','Smokey Glass','Glow Edge','Grunge Texture',
    'Frosted Glass','Top Shadow','Inset','Milk Glass','Riblet','Reflection','Extreme Shadow','Glossy'];
  const options=order.map((id,index)=>{
    const caption=presets.effects[id]?.[0]||'Office';
    const format=id==='Office'?item(parse(officeTheme[2]),'fmtScheme'):parse(presets.effects[id][1]);
    const shadow=Boolean(format.getElementsByTagNameNS(drawingNamespace,'outerShdw').length);
    const gloss=Boolean(format.getElementsByTagNameNS(drawingNamespace,'gradFill').length);
    const active=layout.themeEffects===id||!layout.themeEffects&&id==='Office'&&['office','Office Theme'].includes(layout.theme);
    return `<button class="word-theme-effect-tile" type="button" title="${h(caption)}" aria-label="${h(caption)}" data-action="designPreset"
      data-arg="themeEffects,${h(id)}" aria-pressed="${active}"><span class="word-theme-effect-image" aria-hidden="true">
      <svg viewBox="0 0 68 48" data-shadow="${shadow}"><defs><linearGradient id="word-effect-fill-${index}" x2="0" y2="1">
        <stop stop-color="${gloss?'#b9dfef':'#5799b7'}"/><stop offset="1" stop-color="${gloss?'#246387':'#2c6182'}"/></linearGradient></defs>
        <circle cx="24" cy="19" r="15" fill="#e7f1f7" stroke="#2d6c89" stroke-width="1.7"/>
        <rect x="25" y="8" width="33" height="22" rx="3" fill="${index%3===1?'#0b6794':'#1f4f6b'}"/>
        <path class="word-theme-effect-arrow" d="M16 21h22v-6l18 13-18 13v-7H16z" fill="url(#word-effect-fill-${index})" stroke="#416c80"/>
      </svg></span><span>${h(caption)}</span></button>`;
  }).join('');
  return `<div class="word-design-menu"><div class="menu-heading">Office</div><div class="word-theme-effects-grid" data-word-grid-nav>${options}</div></div>`;
}

/**
 * @brief 根据设计命令打开匹配的主题、样式、字体、配色或效果图库。
 * @param {string} name 功能区菜单标识。
 * @param {object} layout 当前主题设置。
 * @param {object} preferences 本机主题方案库。
 * @returns {string} 设计图库内容。
 */
export function wordDesignMenu(name,layout,preferences) {
  /// 在主题选择中并列展示配色和文字，在样式集选择中展示版式预览。
  if (name==='wordStyleSets') return `<div class="word-design-menu">
    <div class="menu-heading">此文档</div><div class="word-style-set-menu" data-word-grid-nav>${styleTile('document','文档',layout)}</div>
    <div class="menu-heading">内置</div><div class="word-style-set-menu" data-word-grid-nav>${Object.entries(presets.styles).map(([id,[label]])=>styleTile(id,label,layout)).join('')}</div>
    <div class="word-design-menu-commands">${menuItems([{label:'重置为默认样式集(R)',action:'resetStyleSet'},
      {label:'另存为新样式集(S)…',action:'saveStyleSet'}])}</div></div>`;
  if (name==='themes') {
    /// 先显示随 Word 提供的常用主题，余下本机主题保持固定顺序。
    const ordered=[...new Set(['Office Theme','Office 2013 - 2022 Theme','Gallery','Organic','Retrospect','Integral','Ion','Ion Boardroom','Facet','Slice','Wisp',
      ...Object.keys(presets.themes)])].filter(id=>Object.hasOwn(presets.themes,id));
    return `<div class="word-design-menu"><div class="word-theme-menu-scroll"><div class="menu-heading">Office</div>
      <div class="word-theme-menu" data-word-grid-nav>${ordered.map(id=>themeTile(id,layout)).join('')}</div></div>
      <div class="word-design-menu-commands">${menuItems([{label:'重设为模板中的主题(R)',action:'resetTheme'},
        {label:'浏览主题(B)…',action:'browseTheme',glyph:'FolderOpen'},
        {label:'保存当前主题(A)…',action:'saveTheme',glyph:'Save'}])}</div></div>`;
  }
  if (name==='themeColors'||name==='themeFonts') return themeSchemesMenu(name,layout,preferences);
  if (name==='themeEffects') return themeEffectsMenu(layout);
  if (name==='documentSpacing') return `<div class="word-design-menu">${Object.entries(paragraphSpacingPresets).map(([id,[label,after,line]])=>
    (id==='default'?'<div class="menu-heading">样式集</div>':id==='none'?'<div class="menu-heading">固定</div>':'')+
    `<button type="button" class="word-spacing-option" data-action="designPreset" data-arg="paragraphSpacing,${id}"
      aria-pressed="${(layout.paragraphSpacing||'default')===id}" title="段后 ${after} 磅，${line} 倍行距">
      ${spacingIcon(id,line)}<span>${label}</span></button>`).join('')}
    <div class="word-design-menu-commands">${menuItems([{label:'自定义段落间距(C)…',action:'customDocumentSpacing'}])}</div></div>`;
  return '';
}

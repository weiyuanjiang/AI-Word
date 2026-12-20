import { dimensions, isBookFold, lineNumberSettings, normalizeLayout, pageBorderSettings, pageSides, paperSizes, splitSheets } from './model.js';
import { fieldName, inlineText } from './word-fields.js';
import { attr, child, children, esc, float, millimeters, nativeElement, nativeXml, on, twips, val } from './word-xml.js';
import { columnDefinition, noColumnBalance } from './column-settings.js';

const sides = pageSides;
const storyKinds = ['header', 'footer'];
const variants = ['default', 'first', 'even'];
const types = new Set(['nextPage', 'continuous', 'nextColumn', 'evenPage', 'oddPage']);
const extraMargins = { headerDistance:'header', footerDistance:'footer', gutter:'gutter' };
const alignments = { top:'top', center:'center', justify:'both', bottom:'bottom' };
const gridTypes = new Set(['default', 'lines', 'linesAndChars', 'snapToChars']);
const properties = [
  'footnotePr', 'endnotePr', 'type', 'pgSz', 'pgMar', 'paperSrc', 'pgBorders', 'lnNumType', 'pgNumType',
  'cols', 'formProt', 'vAlign', 'noEndnote', 'titlePg', 'textDirection', 'bidi', 'rtlGutter', 'docGrid',
];

export function sectionType(value) {
  return types.has(value) ? value : 'nextPage';
}

function storyDetails(blocks) {
  const lines = [];
  let pageNumber = false;
  function walk(node) {
    if (node.type === 'paragraph' || node.type === 'heading') {
      const sentence = (node.content || []).filter(item => {
        if (item.type !== 'wordField' || fieldName(item.attrs.instruction) !== 'PAGE') return true;
        pageNumber = true;
        return false;
      }).map(inlineText).join('');
      lines.push(sentence);
    } else for (const nested of node.content || []) walk(nested);
  }
  for (const node of blocks) walk(node);
  return { text: lines.join('\n').trimEnd(), pageNumber };
}

function layoutBaseline(layout) {
  return {
    size: layout.size, customPaper:layout.customPaper, orientation: layout.orientation, margins: { ...layout.margins }, columns: layout.columns,columnFormat:layout.columnFormat,
    multiplePages: layout.multiplePages, pageBorder: layout.pageBorder, lineNumbering: layout.lineNumbering,
    border: layout.border, lineNumbers: layout.lineNumbers, pageNumber: layout.pageNumber,
    header: layout.header, footer: layout.footer, differentFirstPage: layout.differentFirstPage,
    pageNumberFormat: layout.pageNumberFormat, pageNumberStart: layout.pageNumberStart,
    sectionType: layout.sectionType,
    gutter: layout.gutter, headerDistance: layout.headerDistance, footerDistance: layout.footerDistance,
    verticalAlign: layout.verticalAlign, documentGrid: layout.documentGrid, gridLinePitch: layout.gridLinePitch, gridCharacterSpace: layout.gridCharacterSpace,
    /// 记录载入时的文字方向，用于保留原始节属性。
    textDirection:layout.textDirection,
  };
}

function copyVariants(settings) {
  return Object.fromEntries(Object.entries(settings).map(([kind, stories]) => [kind,
    Object.fromEntries(Object.entries(stories).map(([variant, story]) => [variant, { ...story }])),
  ]));
}

export function readPageSettings(settings) {
  const multiplePages = on(child(settings,'bookFoldRevPrinting')) ? 'reverseBook' :
    on(child(settings,'bookFoldPrinting')) ? 'book' : on(child(settings,'printTwoOnOne')) ? 'two' :
    on(child(settings,'mirrorMargins')) ? 'mirror' : 'normal';
  /// 样式保护独立于只读、表单等编辑保护的类型。
  const protection=child(settings,'documentProtection');
  const enforced=['true','1','on'].includes(attr(protection,'enforcement'));
  const styleProtection={
    stylesOnly:enforced&&['true','1','on'].includes(attr(protection,'formatting')),
    allowAutoFormat:Boolean(on(child(settings,'autoFormatOverride'))),
    lockTheme:Boolean(on(child(settings,'styleLockTheme'))),
    lockStyleSet:Boolean(on(child(settings,'styleLockQFSet'))),
  };
  return {
    multiplePages,
    bookFoldPages:float(val(settings,'bookFoldPrintingSheets')) || 0,
    evenAndOdd:Boolean(on(child(settings,'evenAndOddHeaders'))),
    gutterPosition:on(child(settings,'gutterAtTop')) ? 'top' : 'left',
    /// 断字在文档级设置中读取，大写选项的原生命名表示抑制。
    hyphens:Boolean(on(child(settings,'autoHyphenation'))),
    hyphenateCaps:!on(child(settings,'doNotHyphenateCaps')),
    hyphenLimit:float(val(settings,'consecutiveHyphenLimit'))||0,
    nativeCompatibility:nativeElement(child(settings,'compat')),
    editRestriction:enforced&&attr(protection,'edit')==='readOnly'?'readOnly':null,
    ...(Object.values(styleProtection).some(Boolean)?{styleProtection}:{}),
  };
}

/**
 * @brief 按 Word 顺序序列化页面、注释及兼容性设置。
 * @param {object} layout 文档版式。
 * @param {string} [notes] 已序列化的注释设置。
 * @returns {string} 文档设置节点内容。
 */
export function writePageSettings(layout,notes='') {
  const native=layout.nativeCompatibility;
  const compat=Array.isArray(native?.children)?native.children:[];
  const compatibilityMode=compat.find(entry=>entry.name==='compatSetting'&&entry.attributes?.name==='compatibilityMode');
  const defaults=compatibilityMode ? [] : [makeProperty('compatSetting',{
    name:'compatibilityMode', uri:'http://schemas.microsoft.com/office/word', val:noColumnBalance(layout)?12:15,
  })];
  /// 将样式限制写为 Word 可识别的文档保护，正文编辑继续由应用编辑器处理。
  const protection=layout.styleManagement?.protection;
  const readOnly=layout.editRestriction==='readOnly';
  const formatProtection=(protection?.stylesOnly||readOnly?
    `<w:documentProtection w:edit="${readOnly?'readOnly':'none'}"${protection?.stylesOnly?' w:formatting="1"':''} w:enforcement="1"/>`:'')+
    (protection?.allowAutoFormat?'<w:autoFormatOverride/>':'')+
    (protection?.lockTheme?'<w:styleLockTheme/>':'')+(protection?.lockStyleSet?'<w:styleLockQFSet/>':'');
  return (layout.multiplePages==='mirror' ? '<w:mirrorMargins/>' : '') +
    (layout.gutterPosition==='top' ? '<w:gutterAtTop/>' : '') +
    (layout.hyphens ? '<w:autoHyphenation/>' : '') +
    (layout.hyphenLimit>0 ? `<w:consecutiveHyphenLimit w:val="${layout.hyphenLimit}"/>` : '') +
    (layout.hyphenateCaps===false ? '<w:doNotHyphenateCaps/>' : '') +
    (layout.evenAndOdd ? '<w:evenAndOddHeaders/>' : '') +
    (layout.multiplePages==='two' ? '<w:printTwoOnOne/>' : '') +
    (layout.multiplePages==='book' ? '<w:bookFoldPrinting/>' : '') +
    (layout.multiplePages==='reverseBook' ? '<w:bookFoldRevPrinting/>' : '') +
    (isBookFold(layout)&&layout.bookFoldPages>0 ? `<w:bookFoldPrintingSheets w:val="${layout.bookFoldPages}"/>` : '') +
    formatProtection+notes+nativeXml(makeProperty('compat',native?.attributes,[...compat,...defaults]));
}

function readBorder(node) {
  return node ? pageBorderSettings({ pageBorder:{
    offset:attr(node,'offsetFrom'), display:attr(node,'display'), zOrder:attr(node,'zOrder'),
    sides:Object.fromEntries(sides.map(side=>{
      const edge=child(node,side);
      const color=attr(edge,'color');
      return [side,{
        style:attr(edge), width:float(attr(edge,'sz'))/8,
        spacing:float(attr(edge,'space'))??0,
        color:color&&color!=='auto'?'#'+color:null,
        shadow:['1','true','on'].includes(attr(edge,'shadow')),
      }];
    })),
  }}) : undefined;
}

function readLineNumbers(node) {
  const distance=float(attr(node,'distance'));
  return node ? lineNumberSettings({ lineNumbering:{
    start:1+(float(attr(node,'start'))||0), countBy:float(attr(node,'countBy'))??1,
    distance:distance==null?null:distance/20, restart:attr(node,'restart'),
  }}) : undefined;
}

function readColumns(node) {
  const equalWidth=!['0','false','off'].includes(attr(node,'equalWidth'));
  const gap=float(attr(node,'space'));
  const widths=equalWidth ? [] : children(node,'col').map(column=>({
    width:(float(attr(column,'w'))||0)/15, gap:(float(attr(column,'space'))||0)/15,
  }));
  const count=Number(attr(node,'num'))||widths.length||1;
  const separator=['1','true','on'].includes(attr(node,'sep'));
  return {columns:count,columnFormat:{gap:gap==null?48:gap/15,separator,...(widths.length?{widths}:{})}};
}

export function readSections(nodes, { readStory, color, warnings, ...pageSettings }) {
  const inherited = new Map();
  const storyCache = new Map();
  return nodes.map(node => {
    const specific = [];
    for (const kind of storyKinds) {
      for (const reference of children(node, `${kind}Reference`)) {
        const variant = attr(reference, 'type');
        if (!variants.includes(variant)) continue;
        const id = attr(reference, 'id');
        if (!storyCache.has(id)) {
          const content = readStory(id);
          storyCache.set(id, content && { content, ...storyDetails(content) });
        }
        const story = storyCache.get(id);
        if (!story) continue;
        specific.push({ kind, variant, ...story });
        inherited.set(`${kind}:${variant}`, story);
      }
    }
    const variantSettings = {};
    for (const kind of storyKinds) {
      variantSettings[`${kind}Variants`] = Object.fromEntries(variants.map(variant => {
        const story = inherited.get(`${kind}:${variant}`);
        return [variant, { text: story?.text || '', pageNumber: Boolean(story?.pageNumber) }];
      }));
    }
    const size = child(node, 'pgSz');
    const orient = attr(size, 'orient') === 'landscape' ? 'landscape' : 'portrait';
    const width = millimeters(attr(size, orient === 'landscape' ? 'h' : 'w'));
    const height = millimeters(attr(size, orient === 'landscape' ? 'w' : 'h'))*(splitSheets(pageSettings)?2:1);
    const format = Object.entries(paperSizes).find(([, dims]) => Math.abs(dims[0] - width) < 1 && Math.abs(dims[1] - height) < 1)?.[0];
    /// 在支持的尺寸范围内复原原始自定义纸型。
    const customPaper=size && !format && [width,height].every(value=>value>=25.39&&value<=558.81) ?
      [width,height].map(value=>Math.min(558.8,Math.max(25.4,Number(value.toFixed(2))))) : null;
    if (size && !format && !customPaper) warnings.add('自定义纸张尺寸超出编辑范围');
    const marginNode = child(node, 'pgMar');
    const margins = Object.fromEntries(sides.map(side => [side, float(attr(marginNode, side))])
      .filter(([, value]) => value != null).map(([side, value]) => [side, millimeters(value)]));
    const otherMargins = Object.fromEntries(Object.entries(extraMargins).map(([key, name]) => [key, float(attr(marginNode,name))])
      .filter(([,value]) => value != null).map(([key,value]) => [key,millimeters(value)]));
    const vertical = val(node, 'vAlign');
    const grid = child(node, 'docGrid');
    const gridType = attr(grid, 'type');
    const linePitch = float(attr(grid,'linePitch'));
    const charSpace = float(attr(grid,'charSpace'));
    const border = readBorder(child(node, 'pgBorders'));
    const lineNumbers = readLineNumbers(child(node, 'lnNumType'));
    const pgNum = child(node, 'pgNumType');
    const pgNumFmt = attr(pgNum, 'fmt');
    const pgNumStart = float(attr(pgNum, 'start'));
    const { headerVariants, footerVariants } = variantSettings;
    const normalized = normalizeLayout({
      size: format || (customPaper?'custom':'A4'), customPaper, orientation: orient, margins, color,
      ...readColumns(child(node,'cols')),
      header: headerVariants.default.text,
      footer: footerVariants.default.text,
      pageNumber: headerVariants.default.pageNumber ? 'header' : footerVariants.default.pageNumber ? 'footer' : '',
      pageNumberFormat: pgNumFmt || 'decimal',
      pageNumberStart: pgNumStart != null && Number.isFinite(pgNumStart) ? Math.max(0, Math.trunc(pgNumStart)) : null,
      border: Boolean(border), pageBorder:border,
      lineNumbers: Boolean(lineNumbers), lineNumbering:lineNumbers,
      differentFirstPage: Boolean(on(child(node, 'titlePg'))),
      sectionType: sectionType(val(node, 'type')),
      ...pageSettings, gutter:0, headerDistance:12.7, footerDistance:12.7, ...otherMargins,
      verticalAlign:Object.keys(alignments).find(key=>alignments[key]===vertical) || 'top',
      /// 直接还原 Word 保存的节内排版方向。
      textDirection:val(node,'textDirection')||'lrTb',
      documentGrid:gridTypes.has(gridType) ? gridType : 'default', gridLinePitch:linePitch == null ? 5.5 : millimeters(linePitch),
      gridCharacterSpace:charSpace==null?0:charSpace/4096,
      ...variantSettings,
    });
    if (!node) return normalized;
    const allowed = properties.map(name => nativeElement(child(node, name))).filter(Boolean);
    return { ...normalized, nativeSection: { properties: allowed, stories: specific, baseline: layoutBaseline(normalized), variants: copyVariants(variantSettings) } };
  });
}

function makeProperty(name, attributes = {}, content = []) {
  return { name, attributes, children: content };
}

function writeBorder(layout) {
  const config=pageBorderSettings(layout);
  const edges=sides.filter(side=>config.sides[side]).map(side=>{
    const edge=config.sides[side];
    return makeProperty(side,{
      val:edge.style, sz:Math.round(edge.width*8), space:Math.round(edge.spacing),
      color:edge.color?.slice(1).toUpperCase()||'auto', ...(edge.shadow ? { shadow:1 } : {}),
    });
  });
  return edges.length ? makeProperty('pgBorders',{offsetFrom:config.offset,display:config.display,zOrder:config.zOrder},edges) : null;
}

function writeLineNumbers(layout) {
  const {start,countBy,distance,restart}=lineNumberSettings(layout);
  return makeProperty('lnNumType',{
    countBy, start:start-1, restart, ...(distance==null?{}:{distance:Math.round(distance*20)}),
  });
}

function renderProperties(layout) {
  const native = layout.nativeSection || {};
  const baseline = native.baseline;
  const entries = new Map((Array.isArray(native.properties) ? native.properties : [])
    .filter(entry => properties.includes(entry.name)).map(entry => [entry.name, entry]));
  function set(name, property) {
    if (property) entries.set(name, property);
    else entries.delete(name);
  }

  const type = sectionType(layout.sectionType);
  if (type !== baseline?.sectionType && (type !== 'nextPage' || entries.has('type'))) set('type', makeProperty('type', { val: type }));
  if (!entries.has('pgSz') || layout.size !== baseline?.size || layout.orientation !== baseline?.orientation ||
      JSON.stringify(layout.customPaper)!==JSON.stringify(baseline?.customPaper??null) ||
      splitSheets(layout)!==splitSheets(baseline||{})) {
    const [width, height] = dimensions(layout);
    const attributes = { w: twips(width), h: twips(height) };
    if (layout.orientation === 'landscape') attributes.orient = 'landscape';
    set('pgSz', makeProperty('pgSz', attributes));
  }
  const margin = entries.get('pgMar');
  const attrs = { ...(margin?.attributes || { header: 360, footer: 360, gutter: 0 }) };
  for (const side of sides) if (!margin || layout.margins[side] !== baseline?.margins?.[side]) attrs[side] = twips(layout.margins[side]);
  for (const [key, name] of Object.entries(extraMargins)) {
    if (float(layout[key]) != null && layout[key] !== baseline?.[key]) attrs[name] = Math.max(0,twips(layout[key]));
  }
  set('pgMar', makeProperty('pgMar', attrs));
  if (layout.border !== baseline?.border || JSON.stringify(layout.pageBorder)!==JSON.stringify(baseline?.pageBorder)) {
    set('pgBorders', layout.border ? writeBorder(layout) : null);
  }
  if (layout.lineNumbers !== baseline?.lineNumbers || JSON.stringify(layout.lineNumbering)!==JSON.stringify(baseline?.lineNumbering)) {
    set('lnNumType', layout.lineNumbers ? writeLineNumbers(layout) : null);
  }
  if (layout.pageNumberFormat !== baseline?.pageNumberFormat || layout.pageNumberStart !== baseline?.pageNumberStart) {
    const pgNumAttrs = {};
    if (layout.pageNumberFormat && layout.pageNumberFormat !== 'decimal') pgNumAttrs.fmt = layout.pageNumberFormat;
    if (layout.pageNumberStart != null && Number.isFinite(Number(layout.pageNumberStart))) {
      pgNumAttrs.start = Math.max(0, Math.trunc(Number(layout.pageNumberStart)));
    }
    set('pgNumType', Object.keys(pgNumAttrs).length ? makeProperty('pgNumType', pgNumAttrs) : null);
  }
  if (!entries.has('cols') || layout.columns!==baseline?.columns ||
      JSON.stringify(layout.columnFormat)!==JSON.stringify(baseline?.columnFormat)) {
    const columns=columnDefinition(layout);
    const separator=columns.separator?{sep:1}:{};
    if (columns.widths) {
      set('cols',makeProperty('cols',{num:columns.count,equalWidth:0,...separator},columns.widths.map((column,index)=>
        makeProperty('col',{w:Math.round(column.width*15),...(index<columns.count-1?{space:Math.round(column.gap*15)}:{})}))));
    } else {
      set('cols',makeProperty('cols',{num:columns.count,space:Math.round(columns.gap*15),...separator}));
    }
  }
  const vertical = Object.hasOwn(alignments,layout.verticalAlign) ? layout.verticalAlign : 'top';
  if (layout.verticalAlign != null && vertical !== baseline?.verticalAlign) {
    set('vAlign',vertical === 'top' ? null : makeProperty('vAlign',{ val:alignments[vertical] }));
  }
  if (Boolean(layout.differentFirstPage) !== Boolean(baseline?.differentFirstPage)) set('titlePg', layout.differentFirstPage ? makeProperty('titlePg') : null);
  /// 仅在编辑排版方向时替换原生节属性，横排使用默认值。
  if (layout.textDirection!==baseline?.textDirection) {
    set('textDirection',layout.textDirection&&layout.textDirection!=='lrTb'?makeProperty('textDirection',{val:layout.textDirection}):null);
  }
  const format = gridTypes.has(layout.documentGrid) ? layout.documentGrid : 'default';
  if (layout.documentGrid != null && (format !== baseline?.documentGrid || layout.gridLinePitch !== baseline?.gridLinePitch ||
      layout.gridCharacterSpace!==baseline?.gridCharacterSpace)) {
    const grid = entries.get('docGrid');
    if (format !== 'default' || grid) {
      const gridAttrs = { ...grid?.attributes, type:format };
      if (format !== 'default' && float(layout.gridLinePitch) > 0) gridAttrs.linePitch = twips(layout.gridLinePitch);
      if (['linesAndChars','snapToChars'].includes(format)) gridAttrs.charSpace=Math.round((layout.gridCharacterSpace||0)*4096);
      else delete gridAttrs.charSpace;
      set('docGrid',makeProperty('docGrid',gridAttrs));
    }
  }
  return properties.map(name => nativeXml(entries.get(name))).join('');
}

export function writeSection(source, createStory, { breakBefore } = {}) {
  const layout = normalizeLayout(source);
  if (breakBefore != null) layout.sectionType = sectionType(breakBefore);
  const native = layout.nativeSection || {};
  const explicit = new Map((Array.isArray(native.stories) ? native.stories : []).filter(story => storyKinds.includes(story.kind) && variants.includes(story.variant))
    .map(story => [`${story.kind}:${story.variant}`, story]));
  const references = [];
  for (const kind of storyKinds) {
    for (const variant of variants) {
      const key = `${kind}:${variant}`;
      const prior = native.variants?.[`${kind}Variants`]?.[variant];
      const requested = layout[`${kind}Variants`]?.[variant];
      const text = variant === 'default' ? layout[kind] : String(requested?.text || '');
      const preservePlacement = native.baseline && layout.pageNumber === native.baseline.pageNumber;
      const hasPage = variant === 'default' ? (preservePlacement ? Boolean(prior?.pageNumber) : layout.pageNumber === kind) : Boolean(requested?.pageNumber);
      const baseline = variant === 'default' ? { text: native.baseline?.[kind], pageNumber: prior?.pageNumber } : prior;
      const changed = baseline ? (text !== (baseline.text || '') || hasPage !== Boolean(baseline.pageNumber)) : Boolean(text || hasPage);
      const story = explicit.get(key);
      if (!changed && !story && !(variant === 'default' && (text || hasPage))) continue;
      const useRichStory = Boolean(
        story?.content?.length && (!changed || (String(story.text || '') === text && Boolean(story.pageNumber) === hasPage))
      );
      const id = createStory(kind, useRichStory ? { content: story.content } : { text, pageNumber: hasPage });
      references.push(`<w:${kind}Reference w:type="${variant}" r:id="${esc(id)}"/>`);
    }
  }
  return `<w:sectPr>${references.join('')}${renderProperties(layout)}</w:sectPr>`;
}

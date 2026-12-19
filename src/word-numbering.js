import { paragraph } from './model.js';
import { attr, child, children, esc, float, nativeElement, nativeXml, on, val, w } from './word-xml.js';
import { bulletPresets, findNumberingPreset, multilevelPresets, numberingPresets } from './list-presets.js';

const listType = { upperRoman: 'I', lowerRoman: 'i', upperLetter: 'A', lowerLetter: 'a' };
const abstractTypes = new Set(['singleLevel', 'multilevel', 'hybridMultilevel']);
const boundedLevel = value => Math.min(8, Math.max(0, Math.trunc(Number(value) || 0)));
const startAt = value => float(value) == null ? 1 : Math.trunc(Number(value));

const romanPairs = [[1000,'M'],[900,'CM'],[500,'D'],[400,'CD'],[100,'C'],[90,'XC'],[50,'L'],[40,'XL'],[10,'X'],[9,'IX'],[5,'V'],[4,'IV'],[1,'I']];
const cjkDigits = ['零','一','二','三','四','五','六','七','八','九'];
const heavenlyStems = ['甲','乙','丙','丁','戊','己','庚','辛','壬','癸'];

export function formatWordOrdinal(rawValue, format = 'decimal') {
  const n = Math.trunc(Number(rawValue) || 0);
  if (format === 'none') return '';
  if (n <= 0) return String(n);
  switch (format) {
    case 'decimalZero':
      return n < 10 ? `0${n}` : String(n);
    case 'upperRoman':
    case 'lowerRoman': {
      let rest = Math.min(n, 3999);
      let out = '';
      for (const [unit, glyph] of romanPairs) {
        while (rest >= unit) { out += glyph; rest -= unit; }
      }
      return format === 'lowerRoman' ? out.toLowerCase() : out;
    }
    case 'upperLetter':
    case 'lowerLetter': {
      const idx = (n - 1) % 26;
      const repeat = Math.floor((n - 1) / 26) + 1;
      const ch = String.fromCharCode((format === 'lowerLetter' ? 97 : 65) + idx);
      return ch.repeat(repeat);
    }
    case 'chineseCounting':
    case 'chineseCountingThousand':
    case 'japaneseCounting':
    case 'taiwaneseCounting':
    case 'ideographDigital': {
      if (format === 'ideographDigital') return [...String(n)].map(d => cjkDigits[Number(d)] ?? d).join('');
      if (n < 10) return cjkDigits[n];
      if (n < 20) return n === 10 ? '十' : `十${cjkDigits[n % 10]}`;
      if (n < 100) {
        const tens = Math.floor(n / 10);
        const ones = n % 10;
        return `${cjkDigits[tens]}十${ones ? cjkDigits[ones] : ''}`;
      }
      return String(n);
    }
    case 'ideographTraditional':
      return heavenlyStems[(n - 1) % heavenlyStems.length] || String(n);
    case 'decimalEnclosedCircle':
      return n >= 1 && n <= 20 ? String.fromCodePoint(0x245f + n) : String(n);
    case 'numberInDash':
      return `- ${n} -`;
    default:
      return String(n);
  }
}

function levelDefinitions(root) {
  return new Map(children(root, 'lvl').map(level => [boundedLevel(attr(level, 'ilvl')), level]));
}

function levelSnapshot(node, level) {
  const snapshot = nativeElement(node);
  if (!snapshot) return null;
  snapshot.attributes.ilvl = level;
  return snapshot;
}

export function readNumbering(root, styles, warnings, pictureBullets = new Map()) {
  const abstract = new Map(children(root, 'abstractNum').map(item => [attr(item, 'abstractNumId'), {
    type: val(item, 'multiLevelType'),
    name: val(item, 'name'),
    linkedStyle: val(item, 'numStyleLink'),
    restartAfterBreak: [...item.attributes].some(attribute => attribute.localName === 'restartNumberingAfterBreak' && ['1', 'true', 'on'].includes(attribute.value)),
    levels: levelDefinitions(item),
  }]));
  const nums = new Map(children(root, 'num').map(item => [attr(item, 'numId'), {
    abstractId: val(item, 'abstractNumId'),
    overrides: new Map(children(item, 'lvlOverride').map(level => [boundedLevel(attr(level, 'ilvl')), level])),
  }]));
  const templates = new Map();
  const counters = new Map();

  function sourceAbstract(id, depth = 0) {
    if (depth > 8) return null;
    const definition = abstract.get(nums.get(id)?.abstractId);
    const style = styles.get(definition?.linkedStyle);
    const linkedId = val(child(child(style, 'pPr'), 'numPr'), 'numId');
    return linkedId && linkedId !== id ? sourceAbstract(linkedId, depth + 1) || definition : definition;
  }

  function getTemplate(id) {
    if (templates.has(id)) return templates.get(id);
    const source = sourceAbstract(id);
    const overrides = nums.get(id)?.overrides || new Map();
    const levels = new Map(source?.levels || []);
    for (const [level, override] of overrides) {
      const definition = child(override, 'lvl');
      if (definition) levels.set(level, definition);
    }
    /// 将各级图片项目符号与编号模板一起保留，缺失图片时提示用户。
    const pictures={};
    for (const [index,level] of levels) {
      const pictureId=val(level,'lvlPicBulletId');
      if (pictureId==null) continue;
      const image=pictureBullets.get(pictureId);
      if (image) pictures[index]=image;
      else warnings.add('部分图片项目符号无法读取');
    }
    const overridesStart = Object.fromEntries([...overrides].map(([level, override]) => [level, float(val(override, 'startOverride'))]).filter(([, value]) => value != null));
    const template = {
      sourceId: String(id),
      type: abstractTypes.has(source?.type) ? source.type : 'multilevel',
      name: source?.name || null,
      restartAfterBreak: source?.restartAfterBreak || false,
      levels: [...levels].map(([level, definition]) => levelSnapshot(definition, level)).filter(Boolean),
      overrides: overridesStart,
      pictures,
    };
    const result = { template, levels };
    templates.set(id, result);
    return result;
  }

  function getNumbering(id, rawLevel) {
    const level = boundedLevel(rawLevel);
    const { template, levels } = getTemplate(id);
    const definition = levels.get(level) || levels.get(0);
    const format = val(definition, 'numFmt') || 'decimal';
    const kind = format === 'bullet' ? 'bulletList' : 'orderedList';
    if (!counters.has(id)) counters.set(id, new Map());
    const values = counters.get(id);
    for (let parentLvl = 0; parentLvl < level; parentLvl++) {
      if (!values.has(parentLvl)) {
        const parentDef = levels.get(parentLvl) || definition;
        values.set(parentLvl, startAt(template.overrides[parentLvl] ?? val(parentDef, 'start')));
      }
    }
    const first = template.overrides[level] ?? val(definition, 'start');
    const start = values.has(level) ? values.get(level) + 1 : startAt(first);
    values.set(level, start);
    for (const deeper of values.keys()) {
      if (deeper <= level) continue;
      const restart = float(val(levels.get(deeper), 'lvlRestart')) ?? deeper;
      if (restart > 0 && level < restart) values.delete(deeper);
    }
    /// 将常见项目符号映射到网页列表外观，并保留原始编号定义。
    const symbol = val(definition, 'lvlText');
    const knownBullet = Object.entries(bulletPresets).find(([key,preset])=>key!=='picture' && preset.symbol===symbol)?.[0];
    const legacyBullet={ '\uf06c':'disc','\uf06e':'square','\uf075':'diamond','\uf0fc':'check','\uf0d8':'arrow' }[symbol];
    const bulletStyle = template.pictures[level] ? 'picture' : knownBullet || legacyBullet || (['○','o'].includes(symbol) ? 'circle' : ['▪','□'].includes(symbol) ? 'square' : symbol && [...symbol].length<=4 ? 'custom' : 'disc');
    const bulletFont=attr(child(child(definition,'rPr'),'rFonts'),'ascii');
    const numberStyle = findNumberingPreset(format,symbol,level);
    /// 识别由本项目创建的多级模板，其他文档继续保留原始编号定义。
    const multiName=template.name?.match(/^word-electron-multilevel-(.+)$/)?.[1];
    /// 按 OOXML lvlText (%1.%2. 等) 与当前多级计数器精确还原 Word 实际编号前缀及后缀空白。
    const isLegal = Boolean(on(child(definition, 'isLgl')));
    const pattern = typeof symbol === 'string' ? symbol : (kind === 'bulletList' ? '•' : `%${level + 1}.`);
    const formattedLabel = kind === 'bulletList'
      ? pattern
      : pattern.replace(/%([1-9])/g, (_match, digit) => {
          const refLevel = Number(digit) - 1;
          const refDef = levels.get(refLevel) || definition;
          const refVal = values.has(refLevel)
            ? values.get(refLevel)
            : startAt(template.overrides[refLevel] ?? val(refDef, 'start'));
          const refFmt = isLegal && refLevel < level ? 'decimal' : (val(refDef, 'numFmt') || 'decimal');
          return formatWordOrdinal(refVal, refFmt);
        });
    const suff = val(definition, 'suff') || 'tab';
    const levelInd = child(child(definition, 'pPr'), 'ind');
    const levelLeft = float(attr(levelInd, 'left') ?? attr(levelInd, 'start'));
    const levelHanging = float(attr(levelInd, 'hanging'));
    const levelFirst = float(attr(levelInd, 'firstLine'));
    const levelIndent = {};
    if (levelLeft != null) levelIndent.indentLeft = levelLeft / 20;
    if (levelFirst != null || levelHanging != null) levelIndent.firstLine = (levelFirst ?? -levelHanging) / 20;
    const customOrderedMarker = kind === 'orderedList' && (
      /%[1-9].*%[1-9]/.test(pattern) ||
      (!listType[format] && format !== 'decimal' && !findNumberingPreset(format, symbol, level))
    );
    return { id, level, kind, start, htmlType: listType[format] || null, bulletStyle, bulletSymbol:bulletStyle==='custom'||legacyBullet?symbol:null,
      bulletFont:!template.pictures[level]?bulletFont:null,bulletImage:template.pictures[level]||null,
      numberStyle,listAlign:val(definition,'lvlJc') || 'left',multilevelStyle:multilevelPresets[multiName]?multiName:null,
      formattedLabel, pattern, customOrderedMarker, suff, levelIndent,
      wordNumbering: { ...template, level, format, firstVisible: start } };
  }

  getNumbering.nextSection = () => {
    for (const id of counters.keys()) if (templates.get(id)?.template.restartAfterBreak) counters.delete(id);
  };
  return getNumbering;
}

export function packLists(entries) {
  const result = [];
  const stack = [];
  for (const { block, list } of entries) {
    if (!list) {
      stack.length = 0;
      result.push(block);
      continue;
    }
    while (stack.length && stack.at(-1).level > list.level) stack.pop();
    let current = stack.at(-1);
    if (current?.level === list.level && (current.id !== list.id || current.node.type !== list.kind)) {
      stack.pop();
      current = stack.at(-1);
    }
    if (current?.level !== list.level) {
      const parent = current?.node.content.at(-1)?.content || result;
      const attrs = { wordNumbering: list.wordNumbering,listAlign:list.listAlign };
      if (parent === result && block.attrs?.pageBreakBefore) attrs.pageBreakBefore = true;
      /// 保留项目符号的预览外观，原始 Word 定义仍用于写回文档。
      if (list.kind === 'bulletList') { attrs.bulletStyle = list.bulletStyle; attrs.bulletSymbol = list.bulletSymbol; attrs.bulletImage=list.bulletImage; attrs.bulletFont=list.bulletFont; }
      if (list.kind === 'orderedList') {
        attrs.start = list.start;
        attrs.type = list.htmlType;
        attrs.numberStyle = list.numberStyle;
        if (list.bulletFont) attrs.markerFont = list.bulletFont;
        if (list.customOrderedMarker) attrs.customMarkers = true;
        if (list.multilevelStyle && list.level===0) { attrs.multilevelStyle=list.multilevelStyle; attrs.multilevelId=`imported-${list.id}`; }
      }
      current = { id: list.id, level: list.level, node: { type: list.kind, attrs, content: [] } };
      stack.push(current);
      parent.push(current.node);
    }
    const itemBlock = (list.customOrderedMarker && block.type === 'paragraph')
      ? { ...block, attrs: { ...block.attrs, wordListMarker: list.formattedLabel } }
      : block;
    current.node.content.push({ type: 'listItem', content: itemBlock.type === 'paragraph' ? [itemBlock] : [paragraph(), itemBlock] });
  }
  return result;
}

/**
 * @brief 生成缺省的 Word 列表级别定义。
 * @param {number} level 列表级别。
 * @param {string} kind 列表节点类型。
 * @param {number} start 起始编号。
 * @param {string} format Word 编号格式。
 * @param {string|null} bulletStyle 用户选择的项目符号外观。
 * @param {string|null} bulletSymbol 用户自定义的项目符号。
 * @param {string|null} numberStyle 用户选择的编号格式。
 * @param {string|null} listAlign 列表标记的对齐方式。
 * @param {number|null} pictureId 图片项目符号在编号部件中的标识。
 * @param {string|null} bulletFont 项目符号使用的字体。
 * @returns {string} Word 编号级别 XML。
 */
function defaultLevel(level, kind, start = 1, format = kind === 'bulletList' ? 'bullet' : 'decimal', bulletStyle = null, bulletSymbol = null, numberStyle = null,listAlign = null,pictureId = null,bulletFont = null) {
  /// 将图库预设映射为 Word 编号类型和对应级别的占位符。
  const preset=numberingPresets[numberStyle];
  const actualFormat=kind==='bulletList' ? 'bullet' : preset?.format || format;
  const customBullet=bulletStyle==='custom' && typeof bulletSymbol==='string' && [...bulletSymbol].length<=4 ? bulletSymbol : null;
  const marker = actualFormat === 'bullet' ? customBullet || bulletPresets[bulletStyle]?.symbol || ['•', '◦', '▪'][level % 3] :
    preset ? preset.pattern.replace('%1',`%${level+1}`) : `%${level + 1}.`;
  const font=typeof bulletFont==='string' && bulletFont.length<=100 ? `<w:rPr><w:rFonts w:ascii="${esc(bulletFont)}" w:hAnsi="${esc(bulletFont)}"/></w:rPr>` : '';
  return `<w:lvl w:ilvl="${level}">${w('start', start)}${w('numFmt', actualFormat)}${w('lvlText', marker)}${w('lvlPicBulletId',pictureId)}${w('lvlJc', ['left','right','center'].includes(listAlign)?listAlign:'left')}<w:pPr><w:ind w:left="${720 + 360 * level}" w:hanging="360"/></w:pPr>${font}</w:lvl>`;
}

const formatsByHtmlType = Object.fromEntries(Object.entries(listType).map(([key, value]) => [value, key]));

/**
 * @brief 生成多级模板的某一级编号定义。
 * @param {number} level 从零开始的列表级别。
 * @param {string} style 多级编号模板名称。
 * @returns {string} Word 编号级别 XML。
 */
function multilevelDefinition(level,style) {
  /// 常规数字层级包含上级编号，提纲和条款模板使用对应的编号类型。
  const formats=['upperRoman','upperLetter','decimal','lowerLetter','lowerRoman'];
  let format='decimal';
  let marker=Array.from({length:level+1},(_,index)=>`%${index+1}`).join('.');
  if (style==='dotted') marker+='.';
  if (style==='outline') { format=formats[level%formats.length]; marker=`%${level+1}.`; }
  if (style==='article') {
    format=level===0?'upperRoman':level===1?'decimalZero':'lowerLetter';
    marker=level===0?'第 %1 条':level===1?'节 %1.%2':`%${level+1})`;
  }
  return `<w:lvl w:ilvl="${level}">${w('start',1)}${w('numFmt',format)}${w('lvlText',marker)}${w('lvlJc','left')}<w:pPr><w:ind w:left="${720+360*level}" w:hanging="360"/></w:pPr></w:lvl>`;
}

export function makeNumberingWriter() {
  const items = [];
  const shared = new Map();
  /** @brief 已收集的图片项目符号及其编号部件关系。 */
  const pictures = new Map();
  /**
   * @brief 注册有效的图片项目符号并返回其唯一编号。
   * @param {string|null} source 图片的数据地址。
   * @returns {number|null} 图片编号，地址无效时返回空值。
   */
  function registerPicture(source) {
    /// 图片使用受限的数据地址，避免将外部链接写入文档包。
    if (!/^data:image\/(png|jpeg|gif|bmp);base64,[a-z\d+/=]+$/i.test(source || '')) return null;
    if (!pictures.has(source)) pictures.set(source,pictures.size);
    return pictures.get(source);
  }
  function register(node, depth, multilevel = null) {
    /// 多级模板的所有嵌套层共享同一个 Word 编号定义。
    if (multilevel && multilevelPresets[multilevel.style]) {
      const level=boundedLevel(depth-multilevel.baseDepth);
      const key=`multilevel:${multilevel.id}`;
      if (shared.has(key)) return {id:shared.get(key),level};
      const id=items.length+1;
      items.push({id,kind:'orderedList',level:0,multilevel:multilevel.style,overrides:{0:startAt(node.attrs?.start)}});
      shared.set(key,id);
      return {id,level};
    }
    const native = node.attrs?.wordNumbering;
    const level = boundedLevel(native?.level ?? depth);
    const start = startAt(node.attrs?.start);
    const changedStart = node.type === 'orderedList' && native?.firstVisible != null && start !== native.firstVisible;
    const key = native?.sourceId != null && !changedStart ? JSON.stringify([native.sourceId, native.levels, native.overrides,native.pictures]) : null;
    if (key && shared.has(key)) return { id: shared.get(key), level };
    const id = items.length + 1;
    const overrides = { ...native?.overrides };
    if (changedStart || !native) overrides[level] = start;
    items.push({ id, kind: node.type, level, native, overrides, htmlType: node.attrs?.type, bulletStyle: node.attrs?.bulletStyle,
      bulletSymbol:node.attrs?.bulletSymbol,bulletImage:node.attrs?.bulletImage,bulletFont:node.attrs?.bulletFont,numberStyle:node.attrs?.numberStyle,listAlign:node.attrs?.listAlign });
    if (key) shared.set(key, id);
    return { id, level };
  }

  function encode(namespace) {
    if (!items.length) return '';
    const abstracts = items.map(item => {
      /// 为项目创建的多级模板写入九级共享定义。
      if (item.multilevel) {
        const levels=Array.from({length:9},(_,level)=>multilevelDefinition(level,item.multilevel)).join('');
        return `<w:abstractNum w:abstractNumId="${item.id-1}">${w('multiLevelType','multilevel')}${w('name',`word-electron-multilevel-${item.multilevel}`)}${levels}</w:abstractNum>`;
      }
      const native = item.native;
      const snapshots = new Map((Array.isArray(native?.levels) ? native.levels : []).filter(level => level.name === 'lvl')
        .map(level => [boundedLevel(level.attributes?.ilvl), level]));
      if (!snapshots.size) {
        for (let level = 0; level < 9; level++) snapshots.set(level, null);
      } else if (!snapshots.has(item.level)) snapshots.set(item.level, null);
      const levels = [...snapshots].sort(([a], [b]) => a - b).map(([level, snapshot]) => {
        /// 为导入或新建的图片项目符号分配当前文档中的图片编号。
        const image=level===item.level && item.bulletStyle==='picture' ? item.bulletImage : native?.pictures?.[level];
        const pictureId=registerPicture(image);
        if (snapshot) {
          const children=(snapshot.children||[]).filter(child=>child.name!=='lvlPicBulletId');
          if (pictureId!=null) {
            const before=children.findIndex(child=>child.name==='lvlJc');
            children.splice(before<0?children.length:before,0,{name:'lvlPicBulletId',attributes:{val:pictureId},children:[]});
          }
          return nativeXml({...snapshot,children});
        }
        return defaultLevel(level, item.kind, 1,formatsByHtmlType[item.htmlType],level === item.level ? item.bulletStyle : null,
          level === item.level ? item.bulletSymbol : null,level === item.level ? item.numberStyle : null,
          level === item.level ? item.listAlign : null,pictureId,level === item.level ? item.bulletFont : null);
      }).join('');
      const restart = native?.restartAfterBreak ? ' w15:restartNumberingAfterBreak="1"' : '';
      const type = abstractTypes.has(native?.type) ? native.type : 'multilevel';
      return `<w:abstractNum w:abstractNumId="${item.id - 1}"${restart}>${w('multiLevelType', type)}${w('name', native?.name)}${levels}</w:abstractNum>`;
    }).join('');
    const numbers = items.map(item => {
      const overrides = Object.entries(item.overrides).filter(([level, value]) => /^[0-8]$/.test(level) && float(value) != null)
        .map(([level, value]) => `<w:lvlOverride w:ilvl="${esc(level)}">${w('startOverride', startAt(value))}</w:lvlOverride>`).join('');
      return `<w:num w:numId="${item.id}">${w('abstractNumId', item.id - 1)}${overrides}</w:num>`;
    }).join('');
    /// 图片部件在编号关系中按相同顺序分配 rId，并由文档写入器打包。
    const images=[...pictures.values()].map(id=>`<w:numPicBullet w:numPicBulletId="${id}"><w:pict><v:shape id="_x0000_i${1025+id}" type="#_x0000_t75" style="width:11.5pt;height:11.5pt" o:bullet="t"><v:imagedata r:id="rId${id+1}" o:title="msoC8C4"/></v:shape></w:pict></w:numPicBullet>`).join('');
    const shape=pictures.size ? '<v:shapetype id="_x0000_t75" coordsize="21600,21600" o:spt="75" o:preferrelative="t" path="m@4@5l@4@11@9@11@9@5xe" filled="f" stroked="f"><v:stroke joinstyle="miter"/><v:formulas><v:f eqn="if lineDrawn pixelLineWidth 0"/><v:f eqn="sum @0 1 0"/><v:f eqn="sum 0 0 @1"/><v:f eqn="prod @2 1 2"/><v:f eqn="prod @3 21600 pixelWidth"/><v:f eqn="prod @3 21600 pixelHeight"/><v:f eqn="sum @0 0 1"/><v:f eqn="prod @6 1 2"/><v:f eqn="prod @7 21600 pixelWidth"/><v:f eqn="sum @8 21600 0"/><v:f eqn="prod @7 21600 pixelHeight"/><v:f eqn="sum @10 21600 0"/></v:formulas><v:path o:extrusionok="f" gradientshapeok="t" o:connecttype="rect"/><o:lock v:ext="edit" aspectratio="t"/></v:shapetype>' : '';
    const imageDefinitions=shape ? images.replace('<w:pict>','<w:pict>'+shape) : images;
    return `<w:numbering ${namespace} xmlns:v="urn:schemas-microsoft-com:vml" xmlns:o="urn:schemas-microsoft-com:office:office" xmlns:w15="http://schemas.microsoft.com/office/word/2012/wordml" xmlns:mc="http://schemas.openxmlformats.org/markup-compatibility/2006" mc:Ignorable="w15">${imageDefinitions}${abstracts}${numbers}</w:numbering>`;
  }
  return { register, encode, pictureAssets:()=>[...pictures.keys()] };
}

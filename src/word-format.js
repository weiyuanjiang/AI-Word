import { strFromU8, strToU8, unzipSync, zipSync } from 'fflate';
/** @brief DOCX 应用属性记录文档生成时使用的产品名称。 */
import { productName } from '../package.json';
import { colorIsValid, dimensions, effectiveMargins, makeDocument, normalizeLayout, paragraph, textNode } from './model.js';
import { decodedField, fieldName, foldFields, inlineText, isSupportedField, isWordReferenceMark, mergeFieldName, mergedCharacterText } from './word-fields.js';
import { collectTocResult, markTocTabs, tocFieldEnd, tocFieldStart, wordDirectoryInstruction, wordDirectorySettings } from './word-toc.js';
import { wordScriptRuns } from './word-typography.js';
import { makeNumberingWriter, packLists, readNumbering } from './word-numbering.js';
import { readWordGroup, writeWordGroup, writeWordGroupShape } from './word-group.js';
import { packageContentTypes, preserveLegacyGroup, readNativeChart, readOleObject, readSmartArt, writeLegacyGroup, writeNativeChart, writeOleObject, writeSmartArt } from './word-native-drawings.js';
import { drawingTextBox, objectSize, objectTransform, readDrawingFrame, textBoxContent, vmlObjectFrame, vmlTextBox, wrapDrawing, writeDrawingTextBox, writeDrawingTextBoxShape } from './word-objects.js';
import { readPictureAttrs, writePictureAttrs } from './word-picture.js';
import { readPageSettings, readSections, writePageSettings, writeSection } from './word-sections.js';
import { readCellAttrs, readRowAttrs, readTableAttrs, writeCellAttrs, writeRowAttrs, writeTableAttrs } from './word-table.js';
import { macroMainType, readVbaPackage, writeVbaPackage } from './office-vba.js';
import { readVmlGroup } from './word-vml.js';
import { W, R, all, attr, child, children, el, elements, esc, float, on, twips, val, w } from './word-xml.js';
import { wordUnderlineColor, wordUnderlineStyle } from './word-underline.js';
import { W14, readTextEffects, writeTextEffects } from './word-text-effects.js';
import { readParagraphBorders, writeParagraphBorders } from './paragraph-borders.js';
import { applyWordDesignStyles, hasActiveCustomTheme, wordCustomTheme, wordDesignColors, wordDesignTheme } from './word-design.js';
import { applyWordStyleManagement, wordStyleManagement } from './word-style-management.js';
import {tableLookFlags, writeTableStyle} from './word-table-styles.js';
import {readWordModel3D,writeWordModel3D} from './word-model-package.js';
import { normalizeNoteSettings, readNoteSettings, wordNoteLabel, writeNoteSettings } from './word-notes.js';
import { wordBlockRevision } from './word-comparison-state.js';
import { wordReferenceChanges } from './word-reference-comparison.js';
import { readWordEquation, writeWordEquation } from './word-equations.js';
import { readWordInk, writeWordInk } from './word-ink.js';
import { readContentControl, writeContentControl } from './word-content-controls.js';
import { quickStylesXml } from './word-quick-styles.js';
import { bibliographyNamespace, readBibliography, writeBibliography } from './word-bibliography.js';

const PKG = 'http://schemas.openxmlformats.org/package/2006/relationships';
const CT = 'application/vnd.openxmlformats-officedocument.wordprocessingml.';
const XML = '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>';
const NS = `xmlns:w="${W}" xmlns:r="${R}"`;
/// 在承载文字的部件单独声明字符效果扩展，编号部件继续声明自身的兼容格式。
const textNS = `${NS} xmlns:w14="${W14}" xmlns:mc="http://schemas.openxmlformats.org/markup-compatibility/2006" mc:Ignorable="w14"`;
const pts = value => Math.round(Number(value) * 20);
const validUrl = value => /^(https?:\/\/|mailto:|#[\w\u3400-\u9fff-])/i.test(value || '');
const color = value => colorIsValid(value) ? value.slice(1).toUpperCase() : null;
const cleanHex = value => /^[a-f0-9]{6}$/i.test(value || '') ? `#${value}` : null;
const normalizeName = name => String(name ?? '').replace(/[^\p{L}\p{N}_-]/gu, '_').slice(0, 40) || 'Bookmark';
const imageTypes = { png: 'image/png', jpeg: 'image/jpeg', jpg: 'image/jpeg', gif: 'image/gif', bmp: 'image/bmp', webp: 'image/webp' };
const highlightColors = { black: '#000000', blue: '#0000ff', cyan: '#00ffff', green: '#00ff00', magenta: '#ff00ff', red: '#ff0000', yellow: '#ffff00', white: '#ffffff', darkBlue: '#000080', darkCyan: '#008080', darkGreen: '#008000', darkMagenta: '#800080', darkRed: '#800000', darkYellow: '#808000', darkGray: '#808080', lightGray: '#c0c0c0' };

function safeBase64(bytes) {
  let result = '';
  for (let index = 0; index < bytes.length; index += 0x4000) result += String.fromCharCode(...bytes.subarray(index, index + 0x4000));
  return btoa(result);
}

function deobfuscateOdttf(rawBytes, fontKey) {
  const out = new Uint8Array(rawBytes);
  const hex = String(fontKey || '').replace(/[^0-9a-f]/gi, '');
  if (hex.length === 32 && out.length >= 32) {
    const key = new Uint8Array(16);
    for (let i = 0; i < 16; i++) key[15 - i] = parseInt(hex.slice(i * 2, i * 2 + 2), 16);
    for (let i = 0; i < 32; i++) out[i] ^= key[i % 16];
  }
  return out;
}

const loadedEmbeddedFontKeys = new Set();

export function loadEmbeddedDocxFonts(embeddedFonts) {
  if (!Array.isArray(embeddedFonts) || !embeddedFonts.length) return;
  if (typeof FontFace !== 'function' || typeof document === 'undefined' || !document.fonts) return;
  const pending = [];
  for (const item of embeddedFonts) {
    if (!item?.family || !item?.bytes) continue;
    const cacheKey = `${item.family}|${item.weight || '400'}|${item.style || 'normal'}|${item.bytes.byteLength}`;
    if (loadedEmbeddedFontKeys.has(cacheKey)) continue;
    loadedEmbeddedFontKeys.add(cacheKey);
    try {
      const buf = item.bytes.buffer.slice(item.bytes.byteOffset, item.bytes.byteOffset + item.bytes.byteLength);
      const face = new FontFace(item.family, buf, { weight: item.weight || '400', style: item.style || 'normal' });
      document.fonts.add(face);
      pending.push(face.load().catch(() => null));
    } catch { /* 忽略损坏的单个嵌入字形，回退系统字体。 */ }
  }
  if (pending.length && typeof window !== 'undefined') {
    Promise.all(pending).then(() => {
      window.dispatchEvent(new CustomEvent('word-embedded-font-loaded'));
    });
  }
}

function parsePackage(bytes) {
  let expanded = 0;
  const parts = unzipSync(bytes, { filter(entry) {
    if (!/^(word\/|docProps\/|_rels\/|\[Content_Types\])/.test(entry.name)) return false;
    /// GLB 部件、嵌入混淆字体与图像使用同一文档容量检查。
    if (!/\.(xml|rels|png|jpe?g|gif|bmp|webp|emf|wmf|svg|tiff?|bin|glb|odttf|ttf|otf|woff2?)$/i.test(entry.name) && !/^word\/(embeddings|nativeObjects)\//i.test(entry.name)) return false;
    expanded += entry.originalSize;
    if (expanded > 125 * 1024 * 1024) throw new Error('展开后的 DOCX 文件过大');
    return true;
  } });
  const parser = new DOMParser();
  return { parts, read(name) {
    if (!parts[name]) return null;
    const raw = strFromU8(parts[name]);
    if (/<!DOCTYPE|<!ENTITY/i.test(raw)) throw new Error('DOCX 包含不支持的 XML 声明');
    const xml = parser.parseFromString(raw, 'application/xml');
    if (xml.getElementsByTagName('parsererror').length) throw new Error(`DOCX 部件无法读取 (${name})`);
    return xml.documentElement;
  } };
}

const runText = node => all(node, 't').map(t => t.textContent).join('');

function normalizeTarget(target, sourcePart) {
  const directory = sourcePart.slice(0, sourcePart.lastIndexOf('/') + 1);
  const segments = (target.startsWith('/') ? target.slice(1) : `${directory}${target}`).split('/');
  const path = [];
  for (const part of segments) {
    if (part === '..') path.pop();
    else if (part && part !== '.') path.push(part);
  }
  return path.join('/');
}

function relationshipPart(source) {
  const slash = source.lastIndexOf('/') + 1;
  return `${source.slice(0, slash)}_rels/${source.slice(slash)}.rels`;
}

function readRelationships(root) {
  return new Map(elements(root).map(node => [attr(node, 'Id'), { target: attr(node, 'Target') || '', external: attr(node, 'TargetMode') === 'External', type: attr(node, 'Type') } ]));
}

function getRunStyle(properties, theme) {
  if (!properties) return {};
  const values = {};
  /// 保存字符样式的标识及其独立格式属性。
  const runStyleId=val(properties,'rStyle');
  if (runStyleId&&runStyleId.length<=100) values.wordRunStyleId=runStyleId;
  for (const [tag, mark] of [['b', 'bold'], ['i', 'italic'], ['u', 'underline'], ['strike', 'strike'], ['dstrike', 'strike']]) {
    if (child(properties, tag)) values[mark] = on(child(properties, tag));
  }
  /// 将线型和独立颜色随文字导入，自动颜色继承文字颜色。
  if (values.underline) {
    const underline=child(properties,'u');
    values.underlineStyle=wordUnderlineStyle(attr(underline));
    values.underlineColor=wordUnderlineColor(cleanHex(attr(underline,'color')) ?? theme[attr(underline,'themeColor')]);
  }
  const vertical = val(properties, 'vertAlign');
  if (vertical) { values.subscript = vertical === 'subscript'; values.superscript = vertical === 'superscript'; }
  const fonts = child(properties, 'rFonts');
  const themeFont = attr(fonts, 'asciiTheme') || attr(fonts, 'hAnsiTheme');
  const family = theme[themeFont] || attr(fonts, 'ascii') || attr(fonts, 'hAnsi');
  if (family) values.fontFamily = family;
  const eastAsia = theme[attr(fonts, 'eastAsiaTheme')] || attr(fonts, 'eastAsia');
  if (eastAsia) values.eastAsiaFont = eastAsia;
  if (Number(val(properties, 'sz')) > 0) values.fontSize = `${Number(val(properties, 'sz')) / 2}pt`;
  const spacing = float(val(properties, 'spacing'));
  if (spacing != null) values.letterSpacing = spacing / 20;
  const posVal = float(val(properties, 'position'));
  if (posVal != null && posVal !== 0) values.textPosition = posVal / 2;
  /// 保留 Word 字符缩放百分比，供中文版式菜单使用。
  const scale=float(val(properties,'w'));
  if (scale!=null && scale>=1 && scale<=600) values.textScale=scale;
  /// 读取 Word 双行合一的标记和括号类型。
  const eastAsian=child(properties,'eastAsianLayout');
  if (['1','true','on'].includes(attr(eastAsian,'combine'))) values.eastAsianCombine={
    id:float(attr(eastAsian,'id')) || 1,brackets:attr(eastAsian,'combineBrackets') || 'none',
  };
  if (['1','true','on'].includes(attr(eastAsian,'vert'))) values.eastAsianVertical={
    id:float(attr(eastAsian,'id')) || 1,compress:['1','true','on'].includes(attr(eastAsian,'vertCompress')),
  };
  /// 读取 Word 对所选文字指定的整体宽度。
  const fit=child(properties,'fitText');
  const fitWidth=float(attr(fit));
  if (fitWidth>0 && fitWidth<=31680) values.wordFitText={width:fitWidth/20,id:float(attr(fit,'id')) || 1,imported:true};
  const paint = child(properties, 'color');
  const rawPaint = attr(paint);
  let themePaint = theme[attr(paint, 'themeColor')];
  if (themePaint && !cleanHex(rawPaint)) {
    const shadeRaw = attr(paint, 'themeShade');
    const tintRaw = attr(paint, 'themeTint');
    const applyChannel = (fn) => '#' + [1, 3, 5]
      .map(idx => Math.max(0, Math.min(255, Math.round(fn(parseInt(themePaint.slice(idx, idx + 2), 16)))))
        .toString(16).padStart(2, '0'))
      .join('');
    if (/^[0-9a-f]{2}$/i.test(shadeRaw || '')) {
      const f = parseInt(shadeRaw, 16) / 255;
      themePaint = applyChannel(c => c * f);
    } else if (/^[0-9a-f]{2}$/i.test(tintRaw || '')) {
      const f = parseInt(tintRaw, 16) / 255;
      themePaint = applyChannel(c => c * f + 255 * (1 - f));
    }
  }
  const cssColor = rawPaint === 'auto' ? '#000000' : (cleanHex(rawPaint) ?? themePaint);
  if (cssColor) values.color = cssColor;
  const shade = cleanHex(attr(child(properties, 'shd'), 'fill'));
  if (shade) values.backgroundColor = shade;
  const highlight = val(properties, 'highlight');
  if (highlight) values.highlight = highlightColors[highlight] || null;
  const border = val(properties,'bdr');
  if (border) values.characterBorder = !['none','nil'].includes(border);
  /// 在普通字符样式之外恢复 Office 扩展文字效果。
  const effect=readTextEffects(properties,theme);
  if (effect) values.wordTextEffect=effect;
  return values;
}

function runMarks(style) {
  /// 将下划线线型和独立颜色附加到同一个文本标记。
  const marks = ['bold', 'italic', 'underline', 'strike', 'subscript', 'superscript', 'characterBorder'].filter(name => style[name])
    .map(type => type === 'underline' ? { type, attrs: { style: wordUnderlineStyle(style.underlineStyle), color:wordUnderlineColor(style.underlineColor) } } : { type });
  const attrs = Object.fromEntries(['fontFamily', 'fontSize', 'color', 'backgroundColor', 'letterSpacing','textPosition','boldOff','italicOff','textScale','eastAsianCombine','eastAsianVertical','wordFitText','wordRunStyleId'].filter(name => style[name] != null).map(name => [name, style[name]]));
  if (Object.keys(attrs).length) marks.push({ type: 'textStyle', attrs });
  if (style.highlight) marks.push({ type: 'highlight', attrs: { color: style.highlight } });
  if (style.wordTextEffect) marks.push({type:'wordTextEffect',attrs:{effect:style.wordTextEffect}});
  return marks;
}

function styledText(text, style, marks) {
  /// 将文字长度附加到双行合一预览，原文继续按普通文字保存。
  if (style.eastAsianCombine) style={...style,eastAsianCombine:{...style.eastAsianCombine,count:[...text].length}};
  if (!style.eastAsiaFont || style.eastAsiaFont === style.fontFamily) return [textNode(text, [...runMarks(style), ...marks])];
  const eastern = runMarks({ ...style, fontFamily: style.eastAsiaFont });
  const western = runMarks(style);
  return wordScriptRuns(text).map(run=>textNode(run.text,[...(run.eastAsia?eastern:western),...marks]));
}

function getParagraphStyle(properties, fontSizePt = 10.5) {
  const result = {};
  if (!properties) return result;
  const alignment = val(properties, 'jc');
  if (alignment) result.textAlign = ({ both: 'justify', start: 'left', end: 'right', distribute: 'justify' })[alignment] || alignment;
  /// 区分两端对齐和包含最后一行的分散对齐。
  if (alignment === 'distribute') result.wordDistributed=true;
  const indent = child(properties, 'ind');
  const charPt = Number.isFinite(fontSizePt) && fontSizePt > 0 ? fontSizePt : 10.5;
  const first = float(attr(indent, 'firstLine'));
  const hanging = float(attr(indent, 'hanging'));
  const left = float(attr(indent, 'left') ?? attr(indent, 'start'));
  const right = float(attr(indent, 'right') ?? attr(indent, 'end'));
  const firstChars = float(attr(indent, 'firstLineChars'));
  const hangingChars = float(attr(indent, 'hangingChars'));
  const leftChars = float(attr(indent, 'leftChars') ?? attr(indent, 'startChars'));
  const rightChars = float(attr(indent, 'rightChars') ?? attr(indent, 'endChars'));
  if (left != null) result.indentLeft = leftChars === 0 ? 0 : left / 20;
  else if (leftChars != null) result.indentLeft = (leftChars / 100) * charPt;
  if (right != null) result.indentRight = rightChars === 0 ? 0 : right / 20;
  else if (rightChars != null) result.indentRight = (rightChars / 100) * charPt;
  if (firstChars === 0 && first == null && hanging == null && hangingChars == null) result.firstLine = 0;
  else if (hangingChars === 0 && hanging == null && first == null && firstChars == null) result.firstLine = 0;
  else if (first != null || hanging != null) result.firstLine = (firstChars === 0 && first == null) ? 0 : (first ?? -hanging) / 20;
  else if (firstChars != null || hangingChars != null) result.firstLine = ((firstChars ?? -hangingChars) / 100) * charPt;
  const spacing = child(properties, 'spacing');
  /// 文档的行单位按百分之一行存储，优先于相同方向的磅值。
  for (const side of ['Before','After']) {
    const key=side.toLowerCase();
    const lines=float(attr(spacing,key+'Lines'));
    const points=float(attr(spacing,key));
    if (lines!=null||points!=null) {
      result['space'+side+'Lines']=lines==null?null:lines/100;
      result['space'+side]=lines==null?points/20:null;
    }
  }
  const line = float(attr(spacing, 'line'));
  if (line != null && line > 0) {
    const rule = attr(spacing, 'lineRule');
    const fixed = rule === 'exact' || rule === 'atLeast';
    result.lineHeight = fixed ? null : line / 240;
    result.lineSpacingPoints = fixed ? line / 20 : null;
    result.lineSpacingRule = fixed ? rule : null;
  }
  const shade = cleanHex(attr(child(properties, 'shd'), 'fill'));
  if (shade) result.shade = shade;
  /// 保留段落边框、制表位及首字下沉文本框属性，供编辑器显示和再次保存。
  const borders=readParagraphBorders(properties);
  if (borders) result.paragraphBorders=borders;
  const tabsNode = child(properties, 'tabs');
  if (tabsNode) {
    const parsedTabs = children(tabsNode, 'tab').map(t => ({
      val: attr(t) || 'left',
      leader: attr(t, 'leader') || 'none',
      pos: float(attr(t, 'pos')),
    })).filter(t => t.pos != null);
    if (parsedTabs.length) result.wordTabs = parsedTabs;
  }
  const framePr = child(properties, 'framePr');
  if (framePr) {
    const dropCap = attr(framePr, 'dropCap');
    if (['drop', 'margin'].includes(dropCap)) {
      result.wordDropCap = {
        mode: dropCap,
        lines: Math.max(1, Math.min(10, Math.round(float(attr(framePr, 'lines')) || 3))),
        hSpace: Math.max(0, (float(attr(framePr, 'hSpace')) || 0) / 20),
      };
    }
  }
  if (on(child(properties, 'bidi'))) result.direction = 'rtl';
  const autoSpaceDE = child(properties, 'autoSpaceDE');
  const autoSpaceDN = child(properties, 'autoSpaceDN');
  if ((autoSpaceDE && !on(autoSpaceDE)) || (autoSpaceDN && !on(autoSpaceDN))) result.wordNoAutoSpace = true;
  else if ((autoSpaceDE && on(autoSpaceDE)) || (autoSpaceDN && on(autoSpaceDN))) result.wordNoAutoSpace = false;
  for (const name of ['keepNext', 'keepLines', 'pageBreakBefore', 'widowControl', 'suppressLineNumbers', 'contextualSpacing']) {
    const node = child(properties, name);
    if (node) result[name] = on(node);
  }
  return result;
}

export function readDocx(bytes, title) {
  const { parts, read } = parsePackage(bytes);
  const packageRelationships = readRelationships(read('_rels/.rels'));
  const findPart = (relations, kind, fallback, source) => {
    const rel = [...relations.values()].find(item => !item.external && item.type?.endsWith(`/${kind}`));
    return rel ? normalizeTarget(rel.target, source) : fallback;
  };
  const documentPart = findPart(packageRelationships, 'officeDocument', 'word/document.xml', '');
  const main = read(documentPart);
  const body = child(main, 'body');
  if (!body) throw new Error('文件缺少 DOCX 的正文部件');
  const extra = read('docProps/custom.xml');
  const privateProperty = children(extra, 'property').find(item => attr(item, 'name') === 'WordElectronLayout');
  let metadata = {};
  try { metadata = JSON.parse(elements(privateProperty)[0]?.textContent || '{}') || {}; } catch { /* 使用文件包中的 Word 默认属性。 */ }
  /// 动态目录原有的外观参数按正文中的顺序恢复。
  let generatedDirectoryIndex=0;
  /// 已保存的管理样式由渲染规则继续继承，显式字符和段落格式仍使用文档节点。
  const managedEntries=wordStyleManagement(metadata.styleManagement).entries;

  /**
   * @brief 复原应用已保存的注释标识，保持正文引用与比较记录关联。
   * @param {string} kind 批注、脚注或尾注类型。
   * @param {string} numeric Word 文档中的数字标识。
   * @returns {string} 当前文档内的稳定标识。
   */
  function noteIdentity(kind,numeric) {
    /// 普通 Word 文档使用类型和部件 ID，应用另存的文件可恢复原有标识。
    const key=`${kind}-${numeric}`;
    const value=metadata.comparisonNoteIds?.[key];
    return typeof value==='string'&&/^[\w-]{1,100}$/.test(value)?value:key;
  }

  /**
   * @brief 从标准 Word 修订元素恢复比较类别及配对标识。
   * @param {Element} node 插入或删除修订。
   * @param {boolean} [block=false] 是否正在读取区块的结构标记。
   * @returns {object|null} 已验证的修订。
   */
  function readRevision(node,block=false) {
    /// 外部 Word 文档仍使用原生修订标识，比较副本额外恢复配对信息。
    const id=attr(node,'id'),entries=metadata.comparisonRevisions;
    const own=entries&&Object.hasOwn(entries,id)?entries[id]:null;
    if (block&&!own?.block) return null;
    return wordBlockRevision({id:own?.id||`${node.localName}-${id}`,kind:['del','moveFrom'].includes(node.localName)?'delete':'insert',
      author:attr(node,'author'),date:attr(node,'date'),category:own?.category||(['moveFrom','moveTo'].includes(node.localName)?'move':null),label:own?.label});
  }

  /**
   * @brief 获取段落标记或表格行上的结构修订。
   * @param {Element|null} properties Word 的段落标记属性或行属性。
   * @returns {object|null} 与当前区块对应的比较修订。
   */
  function readBlockRevision(properties) {
    /// 优先检查本应用写入并标注过的标准插入、删除元素。
    for (const node of elements(properties)) {
      if (node.localName!=='ins'&&node.localName!=='del') continue;
      const revision=readRevision(node,true);
      if (revision) return revision;
    }
    return null;
  }
  const relationships = readRelationships(read(relationshipPart(documentPart)));
  const readRelated = (kind, fallback = `word/${kind}.xml`) => read(findPart(relationships, kind, fallback, documentPart));
  const notes = [];
  const warnings = new Set();
  const contentType = packageContentTypes(read('[Content_Types].xml'));
  const styleRoot = readRelated('styles');
  const styles = new Map(children(styleRoot, 'style').map(entry => [attr(entry, 'styleId'), entry]));
  const defaultStyle = [...styles.values()].find(node => attr(node, 'type') === 'paragraph' && ['1', 'true', 'on'].includes(attr(node, 'default')));
  const theme = {};
  const themePart = findPart(relationships,'theme','word/theme/theme1.xml',documentPart);
  const themeRoot = read(themePart);
  for (const group of elements(all(themeRoot, 'clrScheme')[0])) {
    const value = cleanHex(attr(elements(group)[0], 'lastClr') || attr(elements(group)[0]));
    if (value) theme[group.localName] = value;
  }
  theme.text1 = theme.dk1;
  theme.text2 = theme.dk2;
  theme.background1 = theme.lt1;
  theme.background2 = theme.lt2;
  theme.hyperlink = theme.hlink;
  theme.followedHyperlink = theme.folHlink;
  const resolveThemeEastAsia = (group) => {
    if (!group) return null;
    const hans = elements(group).find(item => item.localName === 'font' && attr(item, 'script') === 'Hans');
    return attr(hans, 'typeface') || attr(child(group, 'ea'), 'typeface') || null;
  };
  const minorGroup = all(themeRoot, 'minorFont')[0];
  const majorGroup = all(themeRoot, 'majorFont')[0];
  theme.minorHAnsi = attr(child(minorGroup, 'latin'), 'typeface');
  theme.minorAscii = theme.minorHAnsi;
  theme.minorBidi = attr(child(minorGroup, 'cs'), 'typeface') || theme.minorHAnsi;
  theme.minorEastAsia = resolveThemeEastAsia(minorGroup);
  theme.majorHAnsi = attr(child(majorGroup, 'latin'), 'typeface');
  theme.majorAscii = theme.majorHAnsi;
  theme.majorBidi = attr(child(majorGroup, 'cs'), 'typeface') || theme.majorHAnsi;
  theme.majorEastAsia = resolveThemeEastAsia(majorGroup);
  const defaults = child(styleRoot, 'docDefaults');
  const defaultP = getParagraphStyle(child(child(defaults, 'pPrDefault'), 'pPr'));
  const defaultR = getRunStyle(child(child(defaults, 'rPrDefault'), 'rPr'), theme);
  /// 遵循 ECMA-376 §17.3.2.38：当样式部件存在但 docDefaults 未声明 w:sz 时，Word 规范缺省字号为 20 半磅 (10pt)。
  if (styleRoot && !defaultR.fontSize) defaultR.fontSize = '10pt';
  const numberingPart = findPart(relationships,'numbering','word/numbering.xml',documentPart);
  const numberingRoot = read(numberingPart);
  /// 读取编号部件关联的图片项目符号，作为列表格式的一部分保存。
  const numberingRelations=readRelationships(read(relationshipPart(numberingPart)));
  const pictureBullets=new Map();
  for (const item of children(numberingRoot,'numPicBullet')) {
    const image=all(item,'imagedata')[0];
    const relation=numberingRelations.get(image?.getAttributeNS(R,'id'));
    const path=relation && !relation.external && relation.type?.endsWith('/image') ? normalizeTarget(relation.target,numberingPart) : '';
    const mime=imageTypes[path.split('.').at(-1)?.toLowerCase()];
    if (mime && parts[path]) pictureBullets.set(attr(item,'numPicBulletId'),`data:${mime};base64,${safeBase64(parts[path])}`);
  }
  const fontTablePart = findPart(relationships, 'fontTable', 'word/fontTable.xml', documentPart);
  const fontTableRoot = read(fontTablePart);
  let nativeFonts = null;
  if (fontTableRoot && parts[fontTablePart]) {
    const fontRelsPart = relationshipPart(fontTablePart);
    const fontRels = readRelationships(read(fontRelsPart));
    const embeddedFonts = [];
    const fontFiles = {};
    const variants = [
      ['embedRegular', '400', 'normal'],
      ['embedBold', '700', 'normal'],
      ['embedItalic', '400', 'italic'],
      ['embedBoldItalic', '700', 'italic'],
    ];
    for (const fontNode of children(fontTableRoot, 'font')) {
      const family = attr(fontNode, 'name');
      if (!family) continue;
      for (const [tag, weight, fontStyle] of variants) {
        const embed = child(fontNode, tag);
        if (!embed) continue;
        const rId = embed.getAttributeNS(R, 'id') || attr(embed, 'id');
        const rel = fontRels.get(rId);
        if (!rel || rel.external) continue;
        const targetPath = normalizeTarget(rel.target, fontTablePart);
        const rawBytes = parts[targetPath];
        if (!rawBytes) continue;
        fontFiles[targetPath] = safeBase64(rawBytes);
        const isObfuscated = /\.odttf$/i.test(targetPath) || /obfuscated/i.test(rel.type || '');
        const cleanBytes = isObfuscated ? deobfuscateOdttf(rawBytes, attr(embed, 'fontKey')) : rawBytes;
        embeddedFonts.push({ family, weight, style: fontStyle, bytes: cleanBytes });
      }
    }
    if (embeddedFonts.length) {
      loadEmbeddedDocxFonts(embeddedFonts);
      nativeFonts = {
        xml: strFromU8(parts[fontTablePart]),
        relsXml: parts[fontRelsPart] ? strFromU8(parts[fontRelsPart]) : null,
        files: fontFiles,
      };
    }
  }
  const styleCache = new Map();
  const footnoteIds = new Map();
  const sectionLayouts = new Map();

  function readScope(part, rels) {
    return { part, rels, activeComments: new Set(), bookmarks: new Map(), numbering: readNumbering(numberingRoot, styles, warnings,pictureBullets), toc: null, tocIndex: 0 };
  }
  let scope = readScope(documentPart, relationships);

  function mergeStyleTabs(baseTabs, nextTabs) {
    if (!baseTabs && !nextTabs) return undefined;
    const map = new Map();
    for (const t of baseTabs || []) map.set(t.pos, t);
    for (const t of nextTabs || []) {
      if (t.val === 'clear') map.delete(t.pos);
      else map.set(t.pos, t);
    }
    const list = [...map.values()].filter(t => t.val !== 'clear').sort((a, b) => a.pos - b.pos);
    return list.length ? list : undefined;
  }

  function inherited(id, seen = new Set()) {
    if (!id || seen.has(id) || !styles.has(id)) return { p: {}, r: {} };
    if (styleCache.has(id)) return styleCache.get(id);
    seen.add(id);
    const node = styles.get(id);
    const base = inherited(val(node, 'basedOn'), seen);
    const properties = child(node, 'pPr');
    const curP = getParagraphStyle(properties);
    const mergedBorders = (base.p.paragraphBorders || curP.paragraphBorders)
      ? { ...base.p.paragraphBorders, ...curP.paragraphBorders }
      : undefined;
    const mergedTabs = mergeStyleTabs(base.p.wordTabs, curP.wordTabs);
    const mergedP = { ...base.p, ...curP };
    if (mergedBorders) mergedP.paragraphBorders = mergedBorders;
    if (mergedTabs) mergedP.wordTabs = mergedTabs;
    else delete mergedP.wordTabs;
    const curNum = child(properties, 'numPr');
    const curNumId = val(curNum, 'numId');
    const curIlvl = val(curNum, 'ilvl');
    const mergedNumId = curNumId ?? base.num?.numId ?? null;
    const mergedIlvl = curIlvl ?? (curNumId != null ? '0' : base.num?.ilvl) ?? null;
    const style = {
      p: mergedP, r: { ...base.r, ...getRunStyle(child(node, 'rPr'), theme) },
      name: val(node, 'name'), outline: val(properties, 'outlineLvl') ?? base.outline,
      num: mergedNumId != null || mergedIlvl != null ? { numId: mergedNumId, ilvl: mergedIlvl } : null,
    };
    styleCache.set(id, style);
    return style;
  }

  /**
   * @brief 保留独立于可重新编辑的样式字体之外的导入字符属性。
   * @param {object} run 已解析的样式字体。
   * @returns {object} 仍需放入节点的字符属性。
   */
  function inheritedRunExtras(run) {
    /// 字体、字号、粗细、字距及其装饰继续通过段落或字符样式渲染。
    const {fontFamily,eastAsiaFont,fontSize,color,bold,italic,strike,underline,underlineStyle,underlineColor,
      subscript,superscript,letterSpacing,textScale,...extras}=run;
    return extras;
  }

  for (const comment of children(readRelated('comments'), 'comment')) {
    notes.push({ id:noteIdentity('comment',attr(comment,'id')), kind: 'comment', text: children(comment, 'p').map(runText).join('\n'), author: attr(comment, 'author') || '作者', initials:attr(comment,'initials')||'', date: attr(comment, 'date') || '', resolved: false });
  }
  /// 根据原生注释设置为脚注和尾注分别计算显示编号。
  const noteSettings=readNoteSettings(readRelated('settings'));
  /// 栏数用本地文档属性保留，原生位置和编号继续优先从设置部件读取。
  if (metadata.noteColumns!=null) noteSettings.footnote=normalizeNoteSettings('footnote',{...noteSettings.footnote,columns:metadata.noteColumns});
  for (const part of ['footnote', 'endnote']) {
    for (const note of children(readRelated(`${part}s`), part)) {
      const id = attr(note, 'id');
      if (attr(note, 'type') || Number(id) < 1) continue;
      const index=notes.filter(item=>item.kind===part).length;
      const details=metadata.noteLabels?.[`${part}-${id}`];
      const mark=typeof details?.customMark==='string'?[...details.customMark].slice(0,8).join(''):'';
      const label=mark||(typeof details?.label==='string'?details.label.slice(0,32):wordNoteLabel(normalizeNoteSettings(part,noteSettings[part]),index));
      const text=children(note,'p').map(runText).join('\n');
      const entry={id:noteIdentity(part,id),kind:part,text:mark&&text.startsWith(mark)?text.slice(mark.length):text,label,...(mark?{customMark:mark}:{})};
      notes.push(entry);
      footnoteIds.set(`${part}-${id}`, entry);
    }
  }

  function imageSource(id) {
    const rel = scope.rels.get(id);
    const media = rel && !rel.external ? normalizeTarget(rel.target, scope.part) : '';
    const mime = imageTypes[media.split('.').at(-1)?.toLowerCase()];
    return mime&&parts[media] ? `data:${mime};base64,${safeBase64(parts[media])}` : null;
  }

  function readImage(node, frameAttrs) {
    const src = imageSource(attr(all(node, 'blip')[0], 'embed'));
    return src ? { type:'image', attrs:{...readPictureAttrs(node),...frameAttrs,src} } : null;
  }

  function readBox(box, attrs) {
    const previous = scope;
    scope = readScope(previous.part, previous.rels);
    let content;
    try { content = readBlocks(box); }
    finally { scope = previous; }
    const lines = [];
    function collect(node) {
      if (node.type === 'paragraph' || node.type === 'heading') lines.push((node.content || []).map(inlineText).join(''));
      else for (const nested of node.content || []) collect(nested);
    }
    for (const block of content) collect(block);
    const text = lines.join('\n');
    return { type:'wordTextBox', attrs:{ ...attrs, text, wordContent:content, wordBaselineText:text } };
  }

  const nativeOptions = () => ({parts,read,contentType,base64:safeBase64,normalizeTarget,readRelationships,relationshipPart,scope,warnings,theme,themePart});

  function readDrawingMember(shape, attrs, graphic) {
    if (shape.localName === 'pic') return readImage(shape, attrs);
    /// 使用 InkML 数据恢复实际笔迹，备用位图由现有分支处理。
    if (shape.localName === 'contentPart') return readWordInk(shape,attrs,nativeOptions());
    /// 导入三维绘图时使用文档的模型数据，兼容图像用于即时显示。
    if (shape.localName === 'model3d') return readWordModel3D(shape,attrs,nativeOptions());
    if (shape.localName === 'wgp' || shape.localName === 'grpSp') return readWordGroup(shape, attrs, readDrawingMember, warnings);
    /// 保留 Word 原生图表及嵌入的数据工作簿。
    if (shape.localName === 'chart' || shape.localName === 'chartEx') return readNativeChart(graphic,attrs,nativeOptions());
    if (shape.localName === 'relIds' || shape.localName === 'graphicFrame') {
      return readSmartArt(graphic || child(shape,'graphic'),attrs,nativeOptions());
    }
    const textbox = drawingTextBox(shape, theme);
    if (!textbox) return null;
    if (!textbox.box) return { type: 'wordTextBox', attrs: { ...attrs, ...textbox.attrs, text: '' } };
    return readBox(textbox.box, { ...attrs, ...textbox.attrs });
  }

  function readVmlMember(shape, attrs = vmlObjectFrame(shape)) {
    if (shape.localName === 'group') return readVmlGroup(shape,attrs,readVmlMember,warnings);
    const picture = child(shape,'imagedata');
    const src = picture && imageSource(attr(picture,'id')||attr(picture,'relid'));
    if (src) return { type:'image', attrs:{...attrs,src} };
    const textbox = vmlTextBox(shape);
    return textbox ? readBox(textbox.box,{...textbox.attrs,...attrs}) : null;
  }

  function readObject(node) {
    if (node.localName === 'AlternateContent') {
      for (const branch of elements(node)) {
        for (const piece of elements(branch)) {
          const object = readObject(piece);
          if (object) return object;
        }
      }
      return null;
    }
    if (node.localName === 'pict') {
      for (const item of elements(node)) {
        const object=readVmlMember(item);
        if (object?.type==='wordGroup') object.attrs.legacyGroup=preserveLegacyGroup(node,object.attrs,nativeOptions());
        if (object) return object;
      }
      return null;
    }
    if (node.localName === 'object') return readOleObject(node,nativeOptions());
    if (node.localName !== 'drawing') return null;
    const frame = readDrawingFrame(node);
    return frame ? readDrawingMember(frame.shape, frame.attrs, frame.graphic) : null;
  }

  function readInline(wrapper, pStyle, inheritedMarks = [], directory = false) {
    const result = [];
    for (const node of elements(wrapper)) {
      if (node.localName === 'commentRangeStart') { scope.activeComments.add(noteIdentity('comment',attr(node,'id'))); continue; }
      if (node.localName === 'commentRangeEnd') { scope.activeComments.delete(noteIdentity('comment',attr(node,'id'))); continue; }
      if (node.localName === 'bookmarkStart') {
        const name = attr(node, 'name');
        if (name && name !== '_GoBack') {
          const normalized = normalizeName(name);
          scope.bookmarks.set(attr(node, 'id'), normalized);
          result.push({ type: 'bookmark', attrs: { name: normalized, edge: 'start' } });
        }
      }
      if (node.localName === 'bookmarkEnd') {
        const id = attr(node, 'id');
        const name = scope.bookmarks.get(id);
        if (name) result.push({ type: 'bookmark', attrs: { name, edge: 'end' } });
        scope.bookmarks.delete(id);
      }
      if (node.localName === 'r') {
        const properties = child(node, 'rPr');
        const charId=val(properties,'rStyle');
        const charStyle = inherited(charId);
        const defaultHyperlink = directory && /^hyperlink$/i.test(charStyle.name || '');
        /// 字符样式覆盖可继承的段落格式，直接字符属性保持最高优先级。
        const baseRun=managedEntries[charId]?.font?inheritedRunExtras({...pStyle,...charStyle.r}):
          {...pStyle,...(defaultHyperlink?{}:charStyle.r)};
        const directRun = getRunStyle(properties, theme);
        const style = { ...baseRun, ...directRun };
        if (directRun.bold === false && (charId || baseRun.bold)) style.boldOff = true;
        if (directRun.italic === false && (charId || baseRun.italic)) style.italicOff = true;
        const annotations = [...inheritedMarks, ...Array.from(scope.activeComments, id => ({ type: 'commentAnchor', attrs: { id } }))];
        const marks = [...runMarks(style), ...annotations];
        /// 已有的字符格式修订在合并时可恢复原字形，并保留真实作者和日期。
        const previousProperties=child(properties,'rPrChange');
        const previousRevision=previousProperties&&!inheritedMarks.some(mark=>mark.type==='revision')?readRevision(previousProperties):null;
        const previousStyle=previousRevision?{...baseRun,...getRunStyle(child(previousProperties,'rPr'),theme)}:null;
        let noteMarkToSkip='';
        for (const piece of elements(node)) {
          switch (piece.localName) {
            case 't': case 'delText':
              /// 自定义注释标记随引用节点显示一次，正文余下文字仍正常导入。
              const value=noteMarkToSkip&&piece.textContent.startsWith(noteMarkToSkip)?piece.textContent.slice(noteMarkToSkip.length):piece.textContent;
              noteMarkToSkip='';
              if (value&&previousStyle) {
                const revision={...previousRevision,category:'format'};
                result.push(...styledText(value,previousStyle,[...annotations,{type:'revision',attrs:{...revision,kind:'delete'}}]),
                  ...styledText(value,style,[...annotations,{type:'revision',attrs:revision}]));
              } else if (value) result.push(...styledText(value,style,annotations));
              break;
            case 'tab': result.push(textNode('\t', marks)); break;
            case 'fldChar': result.push({ type: 'fieldToken', kind: attr(piece, 'fldCharType'), marks }); break;
            case 'instrText': case 'delInstrText': result.push({ type: 'fieldToken', kind: 'instruction', value: piece.textContent,marks }); break;
            case 'noBreakHyphen': result.push(textNode('‑', marks)); break;
            /// Word 的手动断字以软连字符呈现，未断行时保持不可见。
            case 'softHyphen': result.push(textNode('\u00ad',marks)); break;
            case 'br':
              if (['page', 'column'].includes(attr(piece, 'type'))) result.push({ type: 'pageBreak', attrs: { kind: attr(piece, 'type') } });
              else {
                /// 恢复文字环绕换行的清除方向，普通换行没有附加属性。
                const clear=attr(piece,'clear');
                result.push({type:'hardBreak',...(['all','left','right'].includes(clear)?{attrs:{wordBreakClear:clear}}:{}),
                  ...(inheritedMarks.length?{marks:inheritedMarks}:{})});
              }
              break;
            case 'cr': result.push({ type:'hardBreak',...(inheritedMarks.length?{marks:inheritedMarks}:{}) }); break;
            case 'drawing': case 'pict': case 'object': case 'AlternateContent': {
              const object = readObject(piece);
              if (object) result.push({ ...object, ...(inheritedMarks.length ? { marks:inheritedMarks } : {}) });
              else warnings.add('链接图片或绘图对象');
              break;
            }
            case 'footnoteReference': case 'endnoteReference': {
              const note = footnoteIds.get(`${piece.localName.replace('Reference', '')}-${attr(piece, 'id')}`);
              if (note) {
                /// 原生自定义注释标记位于同一字符序列中的相邻文字节点。
                if (['1','true','on'].includes(attr(piece,'customMarkFollows'))) {
                  const marker=piece.nextElementSibling;
                  if (marker?.localName==='t'&&marker.textContent) {
                    noteMarkToSkip=note.customMark||[...marker.textContent].slice(0,8).join('');
                    note.customMark=noteMarkToSkip;
                    note.label=noteMarkToSkip;
                  }
                }
                result.push({type:'footnote',attrs:{id:note.id,label:note.label},...(inheritedMarks.length?{marks:inheritedMarks}:{})});
              }
              break;
            }
            case 'sym': {
              const code = parseInt(attr(piece, 'char'), 16);
              if (code > 0 && code <= 0x10ffff) result.push(textNode(String.fromCodePoint(code), marks));
              break;
            }
          }
        }
      } else if (['AlternateContent','drawing','pict','object'].includes(node.localName)) {
        const object = readObject(node);
        if (object) result.push({ ...object, ...(inheritedMarks.length ? { marks:inheritedMarks } : {}) });
        else warnings.add('链接图片或绘图对象');
      } else if (node.localName === 'hyperlink') {
        const rel = scope.rels.get(attr(node, 'id'));
        const url = attr(node, 'anchor') ? `#${normalizeName(attr(node, 'anchor'))}` : rel?.target;
        const marks = validUrl(url) ? [...inheritedMarks, { type: 'link', attrs: { href: url } }] : inheritedMarks;
        result.push(...readInline(node, pStyle, marks, directory));
      } else if (['ins','del','moveFrom','moveTo'].includes(node.localName)) {
        /// 配对信息同时用于图片、文字和块标记内部的兼容性修订。
        const attrs=readRevision(node);
        result.push(...readInline(node,pStyle,attrs?[...inheritedMarks,{type:'revision',attrs}]:inheritedMarks,directory));
      } else if (node.localName === 'fldSimple') {
        const cached = foldFields(readInline(node, pStyle, inheritedMarks, directory), warnings);
        result.push(...decodedField(attr(node, 'instr'), cached, inheritedMarks, warnings));
      } else if (node.localName==='sdt') {
        /// 常用字段以原生控件往返，其他内容控件仍可读取其正文。
        const control=readContentControl(node);
        if(control) result.push({...control,...(inheritedMarks.length?{marks:inheritedMarks}:{})});
        else result.push(...readInline(node,pStyle,inheritedMarks,directory));
      } else if (['smartTag', 'sdtContent', 'customXml'].includes(node.localName)) {
        result.push(...readInline(node, pStyle, inheritedMarks, directory));
      } else if (['oMath', 'oMathPara'].includes(node.localName)) {
        /// 原生数学结构作为行内对象保存，导入的公式可以继续编辑。
        const equation = readWordEquation(node);
        if (equation) result.push({...equation,...(inheritedMarks.length?{marks:inheritedMarks}:{})});
        else warnings.add('部分公式超出可编辑范围');
      }
    }
    return result;
  }

  function readParagraph(node, tableStyle) {
    const properties = child(node, 'pPr');
    const revision=readBlockRevision(child(properties,'rPr'));
    const styleId = val(properties, 'pStyle') || attr(defaultStyle, 'styleId');
    const style = inherited(styleId);
    const marker=attr(defaultStyle,'styleId');
    const managed=managedEntries[styleId];
    const styledFont=Boolean(managed?.font||metadata.defaultTextFormat&&styleId===marker);
    /// 文档默认字体与可修改的样式通过实时规则继承；默认 Normal 段落在表格内遵循 OOXML 优先级让位于表格条件样式。
    const inheritedRun = styleId === marker
      ? { ...defaultR, ...style.r, ...tableStyle?.r }
      : { ...defaultR, ...tableStyle?.r, ...style.r };
    const inheritedText=styledFont?inheritedRunExtras(inheritedRun):inheritedRun;
    const directParaRun = getRunStyle(child(properties, 'rPr'), theme);
    const run = { ...inheritedText, ...directParaRun };
    const effectiveFontPt = parseFloat(run.fontSize) || 10.5;
    /// 遵循 Microsoft Word (compatibilityMode=15) 规则：表格单元格未显式覆盖段距且表格样式未指定段距时，保留基础 Normal 段距与行距。
    const {textAlign: styleAlign, wordDistributed: styleDist, ...format} = style.p;
    const {textAlign: tblAlign, wordDistributed: tblDist, ...tblFormat} = tableStyle?.p || {};
    const effectiveAlign = styleId === marker ? (tblAlign ?? styleAlign) : (styleAlign ?? tblAlign);
    const effectiveDist = styleId === marker ? (tblDist ?? styleDist) : (styleDist ?? tblDist);
    const directParaStyle = getParagraphStyle(properties, effectiveFontPt);
    const mergedParaTabs = mergeStyleTabs(styleId === marker ? mergeStyleTabs(format.wordTabs, tblFormat.wordTabs) : mergeStyleTabs(tblFormat.wordTabs, format.wordTabs), directParaStyle.wordTabs);
    const attrs = { spaceBefore: 0, spaceAfter: 0, ...defaultP, ...(styleId === marker ? { ...format, ...tblFormat } : { ...tblFormat, ...format }),
      ...(!managed?.align && effectiveAlign ? { textAlign: effectiveAlign, wordDistributed: effectiveDist } : {}), ...directParaStyle };
    if (tableStyle && styleId === marker && directParaStyle.spaceBefore == null && directParaStyle.spaceBeforeLines == null && tblFormat.spaceBefore == null && tblFormat.spaceBeforeLines == null) {
      attrs.spaceBefore = 0;
    }
    if (mergedParaTabs) attrs.wordTabs = mergedParaTabs;
    if (revision) attrs.wordBlockRevision=revision;
    const explicitOutline = val(properties, 'outlineLvl') ?? style.outline;
    const heading = explicitOutline == null
      ? Number(styleId?.match(/^Heading([1-9])$/i)?.[1] || style.name?.match(/^(?:heading|标题)\s*([1-9])$/i)?.[1] || 0)
      : Number(explicitOutline) + 1;
    const isHeadingNode = heading >= 1 && heading <= 6;
    if (heading >= 1 && heading <= 9) attrs.wordOutlineLevel = heading;
    if (['Title', 'Subtitle', 'Caption'].includes(styleId)) attrs.paragraphStyle = styleId.toLowerCase();
    if (styleId && styleId !== marker) attrs.wordStyleId = styleId;
    if (run.fontSize) attrs.wordParagraphFontSize = parseFloat(run.fontSize);
    if (run.fontFamily || run.eastAsiaFont) attrs.wordParagraphFonts = { latin:run.fontFamily, eastAsia:run.eastAsiaFont };
    if (isHeadingNode && typeof run.bold === 'boolean') attrs.wordParagraphBold = run.bold;
    if (isHeadingNode && run.color) attrs.wordParagraphColor = run.color;
    /// 导入文档中标题样式未显式指定颜色时对应 OOXML auto 黑色，避免被新建文档默认蓝色覆盖。
    if (isHeadingNode && !inheritedRun.color && !run.color && !styledFont) attrs.wordAutoColor = true;
    const entries = [];
    const num = child(properties, 'numPr');
    const directNumId = val(num, 'numId');
    const id = directNumId ?? style.num?.numId;
    const list = id && id !== '0' ? scope.numbering(id, val(num, 'ilvl') ?? (directNumId != null ? '0' : style.num?.ilvl)) : null;
    if (isHeadingNode && list) {
      if (list.levelIndent) {
        if (format.indentLeft == null && directParaStyle.indentLeft == null && list.levelIndent.indentLeft != null) {
          attrs.indentLeft = list.levelIndent.indentLeft;
        }
        if (format.firstLine == null && directParaStyle.firstLine == null && list.levelIndent.firstLine != null) {
          attrs.firstLine = list.levelIndent.firstLine;
        }
      }
      const suffixChar = list.suff === 'nothing' ? '' : ' ';
      const displayPrefix = `${list.formattedLabel || ''}${suffixChar}`;
      const hangPt = list.suff === 'tab' && Number(attrs.firstLine) < 0 ? Math.abs(Number(attrs.firstLine)) : 0;
      attrs.wordHeadingNumber = {
        text: displayPrefix,
        label: list.formattedLabel || '',
        suff: list.suff || 'tab',
        hangPt,
        fromStyle: directNumId == null,
        wordNumbering: list.wordNumbering,
      };
    }
    const directory = Boolean(scope.toc) || fieldName(all(node,'instrText').map(part=>part.textContent).join('')) === 'TOC';
    const tokens = readInline(node, inheritedText, [], directory);
    const toc = collectTocResult(tokens, scope);
    const normalized = foldFields(toc?.entries ?? tokens, warnings).map(item=>{
      /// Word 同步记录段落符和正文，以整个段落审阅时去掉重复的行内标记。
      if (!revision||!item.marks?.some(mark=>mark.type==='revision'&&mark.attrs.id===revision.id)) return item;
      return {...item,marks:item.marks.filter(mark=>mark.type!=='revision'||mark.attrs.id!==revision.id)};
    });
    const effectiveTabs = attrs.wordTabs || [];
    const tabCount = normalized.filter(item => item.type === 'text' && item.text === '\t').length;
    const hasHardBreak = normalized.some(item => item.type === 'hardBreak');
    const storyRightStop = scope.story ? [...effectiveTabs].reverse().find(t => ['right', 'end'].includes(t.val)) : null;
    const storyTab = Boolean(scope.story && storyRightStop && tabCount >= 1 && tabCount <= 2 && !hasHardBreak);
    const decimalTab = Boolean(!scope.story && !toc?.cached && tabCount >= 1 && effectiveTabs.some(t => t.val === 'decimal'));
    const hangingTab = Boolean(!scope.story && !toc?.cached && !decimalTab && !list && tabCount === 1 && Number(attrs.indentLeft) > 0 && Number(attrs.firstLine) < 0);
    let inline = normalized;
    if (toc?.cached || storyTab || decimalTab) {
      inline = markTocTabs(normalized, effectiveTabs.length ? effectiveTabs : child(properties, 'tabs'));
    } else if (hangingTab) {
      const tabIdx = normalized.findIndex(item => item.type === 'text' && item.text === '\t');
      const preText = normalized.slice(0, tabIdx).map(item => item.type === 'text' ? item.text : '').join('');
      if (tabIdx > 0 && preText.length <= 28) {
        inline = normalized.map((item, idx) => idx === tabIdx ? {
          type: 'wordTocTab',
          attrs: { leader: 'none', align: 'hanging', hangPt: Math.abs(Number(attrs.firstLine)), preChars: preText.length },
          marks: item.marks?.filter(mark => mark.type === 'link') || [],
        } : item);
      }
    }
    if (storyTab) attrs.wordRightTabStop = storyRightStop.pos / 20;
    if (toc?.generated) {
      /// 本地文档保留前导符和显示格式，其他文件从原生域开关还原。
      const saved=scope.part===documentPart?metadata.generatedDirectories?.[generatedDirectoryIndex++]:null;
      entries.push({block:{type:'tableOfContents',attrs:{settings:wordDirectorySettings(saved||toc.options)}}});
    }
    if (toc?.cached && inline.some(node => inlineText(node).trim() || node.type === 'wordTocTab')) {
      attrs.wordToc = toc.attrs;
      attrs.wordToc.level = Number(styleId?.match(/^TOC([1-9])$/i)?.[1] || style.name?.match(/^toc\s*([1-9])$/i)?.[1] || 1);
      attrs.wordToc.tabStop = inline.findLast(item=>item.type==='wordTocTab')?.attrs.position ?? null;
      attrs.wordToc.fontSize = inline.reduce((size,item) => {
        const point = parseFloat(item.marks?.find(mark=>mark.type==='textStyle')?.attrs.fontSize);
        return Number.isFinite(point) ? Math.max(size,point) : size;
      },attrs.wordParagraphFontSize || 0);
      if (attrs.spaceBefore === 0) attrs.spaceBefore = null;
    }
    let content = [];
    const emit = () => {
      const type = heading >= 1 && heading <= 6 ? 'heading' : 'paragraph';
      const entryList = type === 'heading' ? null : list;
      entries.push({ block: { type, attrs: type === 'heading' ? { ...attrs, level: heading } : attrs, ...(content.length ? { content } : {}) }, list: entryList });
      content = [];
    };
    for (const item of inline) {
      if (item.type !== 'pageBreak') { content.push(item); continue; }
      if (content.length) emit();
      entries.push({ block: revision?{...item,attrs:{...item.attrs,wordBlockRevision:revision}}:item });
    }
    const section = sectionLayouts.get(child(properties, 'sectPr'));
    if (content.length || (!toc?.skipEmpty && !entries.length && (!section || inline.length))) emit();
    if (section) {
      entries.push({ block: { type: 'pageBreak', attrs: { kind: section.kind, section: section.layout } } });
      scope.numbering.nextSection();
    }
    const previousProperties=child(properties,'pPrChange');
    if (!revision&&!list&&entries.length===1&&previousProperties&&['paragraph','heading'].includes(entries[0].block.type)) {
      /// 用同一条格式修订保存段落的两份属性，合并时避免把对齐变化算成文字替换。
      const change=readRevision(previousProperties);
      if (change) {
        const previous=child(previousProperties,'pPr');
        const originalStyle=val(previous,'pStyle')||attr(defaultStyle,'styleId');
        const inheritedStyle=inherited(originalStyle);
        const previousAttrs={spaceBefore:0,spaceAfter:0,...defaultP,...tableStyle?.p,...inheritedStyle.p,...getParagraphStyle(previous)};
        if (originalStyle&&originalStyle!==attr(defaultStyle,'styleId')) previousAttrs.wordStyleId=originalStyle;
        const next=entries[0].block;
        const marker={...change,category:'format',label:'段落格式'};
        return [{block:{type:'paragraph',attrs:{...previousAttrs,wordBlockRevision:{...marker,kind:'delete'}},content:next.content}},
          {block:{...next,attrs:{...next.attrs,wordBlockRevision:marker}}}];
      }
    }
    return entries;
  }

  const tableConditionCache = new Map();
  function tableStyleConditions(styleId) {
    if (!styleId || !styles.has(styleId)) return null;
    if (tableConditionCache.has(styleId)) return tableConditionCache.get(styleId);
    const chain = [];
    for (let id = styleId; id && styles.has(id) && !chain.includes(id); id = val(styles.get(id), 'basedOn')) chain.push(id);
    const conds = new Map();
    for (const id of chain.reverse()) {
      const sNode = styles.get(id);
      for (const c of children(sNode, 'tblStylePr')) {
        const type = attr(c, 'type');
        if (!type) continue;
        const prev = conds.get(type) || { p: {}, r: {} };
        conds.set(type, {
          p: { ...prev.p, ...getParagraphStyle(child(c, 'pPr')) },
          r: { ...prev.r, ...getRunStyle(child(c, 'rPr'), theme) },
        });
      }
    }
    tableConditionCache.set(styleId, conds);
    return conds;
  }

  function resolveTableCellStyle(baseCellStyle, tableAttrs, trPr, tcPr, rowIdx, rowCount, colIdx, colEnd, totalCols) {
    const conds = tableStyleConditions(tableAttrs.wordTableStyleId);
    if (!conds || !conds.size) return baseCellStyle;
    const rowCnf = val(trPr, 'cnfStyle') || '';
    const cellCnf = val(tcPr, 'cnfStyle') || '';
    const hasCnf = /^[01]{12}$/.test(rowCnf) || /^[01]{12}$/.test(cellCnf);
    const bit = i => (rowCnf[i] === '1') || (cellCnf[i] === '1');
    const flags = tableLookFlags(tableAttrs.wordTableLook);
    const isFirstRow = hasCnf ? bit(0) : (flags.firstRow && rowIdx === 0);
    const isLastRow = hasCnf ? bit(1) : (flags.lastRow && rowIdx === rowCount - 1 && rowCount > 1);
    const fullRowSpan = colIdx === 0 && colEnd >= totalCols && totalCols > 1;
    const isFirstCol = hasCnf ? bit(2) : (flags.firstColumn && colIdx === 0 && !(isFirstRow && fullRowSpan));
    const isLastCol = hasCnf ? bit(3) : (flags.lastColumn && colEnd >= totalCols && totalCols > 1 && !(isFirstRow && fullRowSpan));
    const bodyRowIdx = flags.firstRow ? rowIdx - 1 : rowIdx;
    const isBand1H = hasCnf ? bit(6) : (flags.bandH && !isFirstRow && !isLastRow && bodyRowIdx >= 0 && bodyRowIdx % 2 === 0);
    const isBand2H = hasCnf ? bit(7) : (flags.bandH && !isFirstRow && !isLastRow && bodyRowIdx >= 0 && bodyRowIdx % 2 === 1);
    const bodyColIdx = flags.firstColumn ? colIdx - 1 : colIdx;
    const isBand1V = hasCnf ? bit(4) : (flags.bandV && !isFirstCol && !isLastCol && bodyColIdx >= 0 && bodyColIdx % 2 === 0);
    const isBand2V = hasCnf ? bit(5) : (flags.bandV && !isFirstCol && !isLastCol && bodyColIdx >= 0 && bodyColIdx % 2 === 1);
    const isNE = hasCnf ? bit(8) : (isFirstRow && isLastCol);
    const isNW = hasCnf ? bit(9) : (isFirstRow && isFirstCol && !fullRowSpan);
    const isSE = hasCnf ? bit(10) : (isLastRow && isLastCol);
    const isSW = hasCnf ? bit(11) : (isLastRow && isFirstCol);
    const activeOrder = [
      isBand1V && 'band1Vert', isBand2V && 'band2Vert',
      isBand1H && 'band1Horz', isBand2H && 'band2Horz',
      isFirstCol && 'firstCol', isLastCol && 'lastCol',
      isLastRow && 'lastRow', isFirstRow && 'firstRow',
      isSE && 'seCell', isSW && 'swCell', isNE && 'neCell', isNW && 'nwCell',
    ].filter(Boolean);
    if (!activeOrder.length) return baseCellStyle;
    let p = { ...baseCellStyle?.p };
    let r = { ...baseCellStyle?.r };
    for (const key of activeOrder) {
      const region = conds.get(key);
      if (!region) continue;
      p = { ...p, ...region.p };
      r = { ...r, ...region.r };
    }
    return { ...baseCellStyle, p, r };
  }

  function readTable(node) {
    const table = readTableAttrs(node, styles);
    const trNodes = children(node, 'tr');
    const revision = readBlockRevision(child(trNodes[0], 'trPr'));
    if (revision) table.wordBlockRevision = revision;
    const cellStyle = inherited(table.wordTableStyleId);
    const widths = children(child(node, 'tblGrid'), 'gridCol').map(column => Number(attr(column, 'w')) / 15);
    const totalCols = widths.length || Math.max(1, ...trNodes.map(r => children(r, 'tc').reduce((s, c) => s + Math.max(1, Number(val(child(c, 'tcPr'), 'gridSpan')) || 1), 0)));
    let merging = new Map();
    const rows = trNodes.map((row, rowIdx) => {
      let index = 0;
      const trPr = child(row, 'trPr');
      const attrs = readRowAttrs(trPr);
      const gridBefore = Math.max(0, Math.trunc(Number(val(trPr, 'gridBefore')) || 0));
      const gridAfter = Math.max(0, Math.trunc(Number(val(trPr, 'gridAfter')) || 0));
      const rowCells = children(row, 'tc');
      const cells = [];
      const continued = new Map();
      for (const [ci, cell] of rowCells.entries()) {
        const properties = child(cell, 'tcPr');
        let colspan = Math.max(1, Math.min(64, Number(val(properties, 'gridSpan')) || 1));
        if (ci === 0 && gridBefore > 0) colspan += gridBefore;
        if (ci === rowCells.length - 1 && gridAfter > 0 && index + colspan + gridAfter <= totalCols) colspan += gridAfter;
        const merge = child(properties, 'vMerge');
        const previous = merging.get(index);
        if (merge && attr(merge) !== 'restart' && previous && previous.attrs.colspan === colspan) {
          previous.attrs.rowspan++;
          continued.set(index, previous);
        } else {
          const gridSlice = widths.slice(index, index + colspan);
          const explicitTcW = child(properties, 'tcW');
          const explicitDxa = attr(explicitTcW, 'type') === 'dxa' ? float(attr(explicitTcW, 'w')) : null;
          const colwidth = gridSlice.length === colspan && gridSlice.every(width => width > 0)
            ? gridSlice
            : (colspan === 1 && explicitDxa > 0 ? [explicitDxa / 15] : null);
          const condCellStyle = resolveTableCellStyle(cellStyle, table, trPr, properties, rowIdx, trNodes.length, index, index + colspan, totalCols);
          const content = readBlocks(cell, condCellStyle);
          const value = { type: attrs.repeatHeader ? 'tableHeader' : 'tableCell', attrs: {
            ...readCellAttrs(properties), colspan, rowspan: 1, colwidth,
          }, content: content.length ? content : [paragraph()] };
          if (merge) continued.set(index, value);
          cells.push(value);
        }
        index += colspan;
      }
      merging = continued;
      return { type: 'tableRow', attrs, content: cells };
    });
    return rows.length ? { type: 'table', attrs: table, content: rows } : paragraph();
  }

  function readBlocks(root, tableStyle) {
    const entries = [];
    for (const node of elements(root)) {
      if (node.localName === 'p') entries.push(...readParagraph(node, tableStyle));
      if (node.localName === 'tbl') entries.push({ block: readTable(node) });
      if (node.localName === 'sdt') {
        /// 本应用生成的目录同时携带可由 Word 读取的目录结果和继续编辑所需的设置。
        const name=val(child(node,'sdtPr'),'tag');
        const index=/^WordElectronDirectory(\d+)$/.exec(name||'')?.[1];
        const saved=scope.part===documentPart&&index!=null?metadata.generatedDirectories?.[Number(index)]:null;
        if (saved) {
          const sdtContent = child(node, 'sdtContent');
          const firstSdtP = sdtContent ? child(sdtContent, 'p') : null;
          const pbNode = firstSdtP ? child(child(firstSdtP, 'pPr'), 'pageBreakBefore') : null;
          const tocBreakBefore = Boolean(pbNode && on(pbNode));
          entries.push({block:{type:'tableOfContents',attrs:{settings:wordDirectorySettings(saved),...(tocBreakBefore ? { pageBreakBefore: true } : {})}}});
          continue;
        }
        const content = readBlocks(child(node, 'sdtContent'), tableStyle);
        entries.push(...content.map(block => ({ block })));
      }
      if (node.localName === 'altChunk') warnings.add('嵌入的外部内容');
    }
    return packLists(entries);
  }

  function readStory(id) {
    const relation = relationships.get(id);
    if (!relation || relation.external) return null;
    const part = normalizeTarget(relation.target, documentPart);
    const root = read(part);
    if (!root) return null;
    const previous = scope;
    scope = {...readScope(part, readRelationships(read(relationshipPart(part)))),story:true};
    try { return readBlocks(root); }
    finally { scope = previous; }
  }

  const boundaries = all(body, 'sectPr').filter(node => node.parentElement?.localName === 'pPr' && node.parentElement.parentElement?.localName === 'p');
  const sectionNodes = [...boundaries, child(body, 'sectPr')];
  const settings = readRelated('settings');
  /// Word 文件可直接声明格式保护，应用另存的文件同时携带样式编辑记录。
  const pageSettings=readPageSettings(settings);
  const sections = readSections(sectionNodes, {
    readStory, warnings, ...pageSettings,
    color: cleanHex(attr(child(main, 'background'), 'color')) || '#ffffff',
  });
  for (const [index,layout] of sections.entries()) {
    /// 通过原生分节顺序恢复审阅标识，供接受或拒绝具体的首页、偶数页版本。
    const id=metadata.comparisonSections?.[index];
    if (typeof id==='string'&&/^[\w-]{1,100}$/.test(id)) layout.wordComparisonSection=id;
  }
  for (const [index, node] of boundaries.entries()) {
    const following = sections[index + 1].sectionType;
    sectionLayouts.set(node, {
      kind: following === 'continuous' || following === 'nextColumn' ? 'continuousSection' : 'section',
      layout: { ...sections[index], followingSectionType: following },
    });
  }
  const content = readBlocks(body);
  for (const id of Array.isArray(metadata.resolved)?metadata.resolved:[]) {
    const numeric=typeof id==='string'?/^comment-(\d+)$/.exec(id)?.[1]:null;
    const note=numeric==null?null:notes.find(note=>note.id===noteIdentity('comment',numeric));
    if (note) note.resolved=true;
  }
  /// 恢复文档设计面板设置和原有主题，供再次编辑和保存。
  /// 本机编辑器从文档属性恢复绘图参考线配置。
  const { wordStyleSet, themeColors, themeFonts, themeEffects, paragraphSpacing, customSpacing, wordThemeColors, wordThemeFonts, drawingGrid, defaultTextFormat,gridDefaultSpacing }=metadata;
  const customTheme=(!metadata.theme||metadata.theme==='custom')?wordCustomTheme(themeRoot,{imported:!metadata.customThemeApplied}):null;
  const styleManagement=metadata.styleManagement||pageSettings.styleProtection?
    wordStyleManagement({...metadata.styleManagement,protection:pageSettings.styleProtection||metadata.styleManagement?.protection}):undefined;
  const layout=normalizeLayout({ ...sections.at(-1), watermark:metadata.watermark, theme:metadata.theme||(customTheme?'custom':'office'), wordStyleSet,
    themeColors,themeFonts,themeEffects,paragraphSpacing,customSpacing,customTheme,wordThemeColors,wordThemeFonts,drawingGrid,defaultTextFormat,gridDefaultSpacing,styleManagement,noteSettings,
    editRestriction:pageSettings.editRestriction });
  /// 识别两个发布名称生成的文档，以保留原路径上的保存流程。
  const own = [productName, 'Word Electron'].includes(child(read('docProps/app.xml'), 'Application')?.textContent);
  const vba = readVbaPackage({ parts, read, documentPart, relationships, readRelationships, relationshipPart, normalizeTarget });
  const nativeStyles = styleRoot ? new XMLSerializer().serializeToString(styleRoot) : null;
  const nativeTheme=themeRoot?new XMLSerializer().serializeToString(themeRoot):null;
  const document=makeDocument(title,content.length?content:[paragraph()],layout,notes);
  /// 主文档只读取自身关联的书目部件，区分本地文件包中的其它自定义 XML。
  const bibliography=[...relationships.values()].filter(rel=>!rel.external&&rel.type?.endsWith('/customXml'))
    .map(rel=>readBibliography(read(normalizeTarget(rel.target,documentPart)))).find(Boolean);
  if (bibliography) {
    const placeholders=new Set(Array.isArray(metadata.citationPlaceholders)?metadata.citationPlaceholders:[]);
    Object.assign(document,{sources:bibliography.sources.map(source=>({...source,placeholder:source.placeholder||placeholders.has(source.tag)})),
      citationStyle:bibliography.style});
  }
  const references=wordReferenceChanges(metadata.wordReferenceChanges);
  if (references.length) document.content.attrs={wordReferenceChanges:references};
  return {...document,...vba,own,nativeStyles,nativeTheme,...(nativeFonts?{nativeFonts}:{}),warnings:[...warnings]};
}

export function writeDocx(document, content = document.content, format = document.format === 'docm' ? 'docm' : 'docx') {
  /// 保存隐私选项只作用于输出部件，工作区中的批注和修订属性继续可编辑。
  const removePersonalInfo=document.removePersonalInfo===true;
  const parts = {};
  const types = [];
  /// 正文、附件及分节中的已用表格样式统一写入样式部件。
  const tableStyles=new Set();
  const numbering = makeNumberingWriter();
  const imageFiles = new Map();
  const storyFiles = new Map();
  const storyCounts = { header: 0, footer: 0 };
  const relationshipScope = () => ({ rels: [], bookmarks: new Map(), images: new Map(), links: new Map() });
  const mainScope = relationshipScope();
  let scope = mainScope;
  let precedingSectionType;
  let nextBookmarkId = 1;
  const commentIds = new Map(document.notes.filter(note => note.kind === 'comment').map((note, index) => [note.id, index]));
  const noteIds=new Map(document.notes.filter(note=>['footnote','endnote'].includes(note.kind)).map((note,index)=>[note.id,{
    kind:note.kind,id:index+1,label:note.label,customMark:note.customMark,
  }]));
  const generatedDirectories=[];
  /// 为自动目录准备本地缓存条目和能由 Word 打开的标题书签。
  const directoryHeadings=[];
  const directoryBookmarks=new WeakMap();
  const directoryNames=new Set();
  function collectBookmarks(node) {
    /// 保留作者原有的书签名称，避免自动目录覆盖现有链接目标。
    if (node.type==='bookmark'&&node.attrs?.name) directoryNames.add(node.attrs.name);
    for (const value of node.content||[]) collectBookmarks(value);
  }
  if (content.content?.some(node=>node.type==='tableOfContents')) {
    collectBookmarks(content);
    let page=1;
    for (const [blockIdx, node] of content.content.entries()) {
      if (node.type==='pageBreak'&&!['column','continuousSection'].includes(node.attrs?.kind)) { page++; continue; }
      const prevNode = blockIdx > 0 ? content.content[blockIdx - 1] : null;
      const prevWasExplicitBreak = prevNode?.type === 'pageBreak' && !['column', 'continuousSection'].includes(prevNode.attrs?.kind);
      if (blockIdx > 0 && !prevWasExplicitBreak && (node.attrs?.pageBreakBefore || prevNode?.attrs?.pageBreakAfter)) {
        page++;
      }
      const level=node.attrs?.wordOutlineLevel||(node.type==='heading'?node.attrs?.level:null);
      const title=(node.content||[]).map(inlineText).join('').trim();
      if (!level||!title) continue;
      const measuredPage = Number(document.headingPages?.[blockIdx]);
      const effectivePage = Number.isInteger(measuredPage) && measuredPage >= 1 ? measuredPage : page;
      let index=directoryHeadings.length+1;
      let name;
      do { name='_TocElectron'+index++; } while (directoryNames.has(name));
      directoryNames.add(name);
      directoryBookmarks.set(node,name);
      directoryHeadings.push({level,title,page:effectivePage,name});
    }
  }
  const comparisonRevisions={};
  const comparisonSections=[];
  /// 保存后保留尚待决定的版本，撤消历史仅存在于当前编辑会话。
  const pendingReferences=wordReferenceChanges(content.attrs?.wordReferenceChanges).filter(item=>!item.status);
  let nextRevisionId=100;
  const commentRanges = new Map();
  const commentMarks = node => (node.marks || []).filter(mark => mark.type === 'commentAnchor').map(mark => commentIds.get(mark.attrs.id)).filter(id => id != null);
  function indexComments(node) {
    for (const id of commentMarks(node)) {
      const range = commentRanges.get(id) || { first: node, last: node };
      range.last = node;
      commentRanges.set(id,range);
    }
    for (const child of node.content || []) indexComments(child);
  }
  indexComments(content);
  let drawingId = 0;
  /// 为缺少持久标识的多级列表生成当前文档内的独立编号键。
  let multilevelSequence = 0;
  const xml = (name, value, type) => {
    parts[name] = strToU8(XML + value);
    if (type) types.push(`<Override PartName="/${name}" ContentType="${type}"/>`);
  };
  const addRel = (type, target, outside = false, relativeTo = scope) => {
    const id = `rId${relativeTo.rels.length + 1}`;
    const uri = type.startsWith('http') ? type : `${R}/${type}`;
    relativeTo.rels.push(`<Relationship Id="${id}" Type="${esc(uri)}" Target="${esc(target)}"${outside ? ' TargetMode="External"' : ''}/>`);
    return id;
  };
  const nativeWriter = { parts,types,xml,addRel,relationshipPart,packageNamespace:PKG,writeTheme(data,type) {
    const name='word/theme/theme1.xml';
    parts[name]=data;
    types.push(`<Override PartName="/${name}" ContentType="${type}"/>`);
    addRel('theme','theme/theme1.xml',false,mainScope);
  } };
  const outputRelationships = (name, context) => xml(relationshipPart(name), `<Relationships xmlns="${PKG}">${context.rels.join('')}</Relationships>`);
  const runs = (text, properties = '', type = 't') => {
    /// 控制字符写成独立的 Word 行内节点，正文仍由带空白属性的文本节点承载。
    const pieces=String(text).split(/(\t|\r\n|\n|\r|\u00ad)/);
    const inlineControls={'\t':'<w:tab/>','\r\n':'<w:br/>','\r':'<w:br/>','\n':'<w:br/>','\u00ad':'<w:softHyphen/>'};
    return el('r',el('rPr',properties)+pieces.filter(Boolean).map(piece=>
      Object.hasOwn(inlineControls,piece)?inlineControls[piece]:`<w:${type} xml:space="preserve">${esc(piece)}</w:${type}>`).join(''));
  };

  function pictureShape(attrs, id, inGroup = false) {
    const match = attrs.src?.match(/^data:image\/(png|jpeg|gif|bmp);base64,([A-Za-z0-9+/=]+)$/i);
    if (!match) return null;
    const [, ext, encoded] = match;
    if (!imageFiles.has(attrs.src)) {
      const file = `media/image${imageFiles.size + 1}.${ext}`;
      parts[`word/${file}`] = Uint8Array.from(atob(encoded), c => c.charCodeAt(0));
      imageFiles.set(attrs.src, file);
    }
    if (!scope.images.has(attrs.src)) scope.images.set(attrs.src, addRel('image', imageFiles.get(attrs.src)));
    const embed = scope.images.get(attrs.src);
    const size = objectSize(attrs);
    const name = esc(attrs.objectName || attrs.alt || '图片');
    const alt = attrs.alt ? ` descr="${esc(attrs.alt)}"` : '';
    const hidden = attrs.hidden ? ' hidden="1"' : '';
    const { adjustments, crop, border } = writePictureAttrs(attrs);
    const blip = adjustments ? `<a:blip r:embed="${embed}">${adjustments}</a:blip>` : `<a:blip r:embed="${embed}"/>`;
    return `<pic:pic xmlns:pic="http://schemas.openxmlformats.org/drawingml/2006/picture"><pic:nvPicPr><pic:cNvPr id="${id}" name="${name}"${alt}${hidden}/><pic:cNvPicPr/></pic:nvPicPr><pic:blipFill>${blip}${crop}<a:stretch><a:fillRect/></a:stretch></pic:blipFill><pic:spPr>${objectTransform(attrs,size,{inGroup})}<a:prstGeom prst="rect"><a:avLst/></a:prstGeom>${border}</pic:spPr></pic:pic>`;
  }

  function image(node) {
    const attrs = node.attrs || {};
    const id = ++drawingId;
    const shape = pictureShape(attrs,id);
    if (!shape) return attrs.alt ? runs(attrs.alt) : '';
    const graphic = `<a:graphic xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main"><a:graphicData uri="http://schemas.openxmlformats.org/drawingml/2006/picture">${shape}</a:graphicData></a:graphic>`;
    return el('r',wrapDrawing(attrs,id,objectSize(attrs),graphic));
  }

  function encodeGroupMember(node) {
    const attrs = node.attrs || {};
    const id = ++drawingId;
    if (node.type === 'image') return pictureShape(attrs,id,true) || '';
    if (node.type === 'wordTextBox') return writeDrawingTextBoxShape(attrs,id,blocks(textBoxContent(attrs)),{inGroup:true});
    if (node.type === 'wordGroup') return writeWordGroupShape(attrs,id,encodeGroupMember,true);
    if (node.type === 'wordSmartArt') return writeSmartArt(attrs,id,nativeWriter,true);
    return '';
  }

  function textBox(attrs) {
    const id = ++drawingId;
    return el('r',writeDrawingTextBox(attrs,id,blocks(textBoxContent(attrs))));
  }

  function encodeInline(node, properties, revision) {
    const attrs = node.attrs || {};
    /// 公式的原生 OMML 直接放在段落中，保持 Word 的公式选项卡与编辑能力。
    if (node.type === 'wordEquation') return writeWordEquation(attrs);
    /// 墨迹通过与 Word 相同的本地部件写入，保持套索、选择及擦除能力。
    if (node.type === 'wordInk') return el('r',writeWordInk(attrs,++drawingId,nativeWriter));
    /// 内容控件在原生 w:sdt 中保存值、可用选项与锁定状态。
    if (node.type==='wordContentControl') return writeContentControl(attrs.control);
    if (node.type === 'image') return image(node);
    if (node.type === 'wordTextBox') return textBox(attrs);
    if (node.type === 'wordGroup') {
      const id=++drawingId;
      return el('r',writeLegacyGroup(attrs,id,nativeWriter)||writeWordGroup(attrs,id,encodeGroupMember));
    }
    if (node.type === 'wordSmartArt') return el('r',writeSmartArt(attrs,++drawingId,nativeWriter));
    /// 还原原生图表关系，避免将其降级为静态图片。
    if (node.type === 'wordChart') return el('r',writeNativeChart(attrs,++drawingId,nativeWriter));
    /// 模型与当前视角写入原生 Word 部件，保留再次旋转能力。
    if (node.type === 'wordModel3D') return el('r',writeWordModel3D(attrs,++drawingId,nativeWriter));
    if (node.type === 'wordOle') return el('r',writeOleObject(attrs,++drawingId,nativeWriter));
    if (node.type==='hardBreak') {
      /// 仅在明确指定清除范围时写入文字环绕属性。
      const clear=node.attrs?.wordBreakClear;
      return ['all','left','right'].includes(clear)?`<w:r><w:br w:type="textWrapping" w:clear="${clear}"/></w:r>`:'<w:r><w:br/></w:r>';
    }
    if (node.type === 'wordTocTab') return '<w:r><w:tab/></w:r>';
    if (node.type === 'bookmark') {
      const name = normalizeName(attrs.name);
      if (attrs.edge === 'end') {
        const id = scope.bookmarks.get(name);
        return id == null ? '' : `<w:bookmarkEnd w:id="${id}"/>`;
      }
      if (scope.bookmarks.has(name)) return '';
      const id = nextBookmarkId++;
      scope.bookmarks.set(name, id);
      const start = `<w:bookmarkStart w:id="${id}" w:name="${esc(name)}"/>`;
      return attrs.edge === 'start' ? start : `${start}<w:bookmarkEnd w:id="${id}"/>`;
    }
    if (node.type === 'mergeField') {
      const name = String(attrs.name || '');
      const original = attrs.instruction;
      const instruction = original?.length <= 8192 && mergeFieldName(original) === name ? original : `MERGEFIELD "${name.replace(/"/g, '')}"`;
      return `<w:fldSimple w:instr=" ${esc(instruction)} ">${runs(`«${name}»`, properties)}</w:fldSimple>`;
    }
    if (node.type === 'wordField') {
      /// XE 和 TA 域由 Word 自身控制显示，使用原生的复杂域结构参与索引重算。
      if (isSupportedField(attrs.instruction)&&isWordReferenceMark(attrs.instruction)) {
        return `<w:r><w:fldChar w:fldCharType="begin"/></w:r><w:r><w:instrText xml:space="preserve"> ${esc(attrs.instruction)} </w:instrText></w:r><w:r><w:fldChar w:fldCharType="end"/></w:r>`;
      }
      /// 将合并字符写为 Word 可编辑的双行 EQ 域，保留各行的字体及字号。
      const merged=mergedCharacterText(attrs.instruction);
      if (merged) {
        const family=typeof attrs.mergedFont==='string' && attrs.mergedFont.length<=100 ? attrs.mergedFont : 'DengXian';
        const size=Math.max(1,Math.min(300,Number(attrs.mergedSize)||5.5));
        const characterFont=`<w:rFonts w:ascii="${esc(family)}" w:hAnsi="${esc(family)}" w:eastAsia="${esc(family)}"/>${w('sz',Math.round(size*2))}`;
        const instruction=(text,runProperties='')=>`<w:r>${el('rPr',runProperties)}<w:instrText xml:space="preserve">${esc(text)}</w:instrText></w:r>`;
        return `<w:r><w:fldChar w:fldCharType="begin"/></w:r>${instruction(`EQ \\o(\\s\\up ${merged.up}(`)}${instruction(merged.upper,characterFont)}${instruction(`),\\s\\do ${merged.down}(`)}${instruction(merged.lower,characterFont)}${instruction('))')}<w:r><w:fldChar w:fldCharType="end"/></w:r>`;
      }
      const cached = runs(attrs.value || '', properties);
      /// 在条件指令中嵌入原生 MERGEFIELD，Word 读取当前记录后重新计算分支。
      const compound=/^((?:IF|NEXTIF|SKIPIF)\s+)\{\s*(MERGEFIELD\s+(?:"(?:[^"\\]|\\.)*"|[^\s}]+))\s*\}(.*)$/is.exec(attrs.instruction||'');
      if (compound&&attrs.instruction.length<=8192) {
        const field=type=>`<w:r><w:fldChar w:fldCharType="${type}"/></w:r>`;
        const code=value=>`<w:r><w:instrText xml:space="preserve">${esc(value)}</w:instrText></w:r>`;
        return field('begin')+code(' '+compound[1])+field('begin')+code(' '+compound[2]+' ')+field('end')+
          code(compound[3]+' ')+field('separate')+cached+field('end');
      }
      return isSupportedField(attrs.instruction) ? `<w:fldSimple w:instr=" ${esc(attrs.instruction)} ">${cached}</w:fldSimple>` : cached;
    }
    if (node.type === 'footnote') {
      const note = noteIds.get(attrs.id);
      if (!note) return '';
      /// 自定义标记跟随原生引用，在 Word 中与注释内容同步显示。
      return `<w:r><w:rPr>${w('rStyle',`${note.kind==='footnote'?'Footnote':'Endnote'}Reference`)}</w:rPr><w:${note.kind}Reference w:id="${note.id}"${note.customMark?' w:customMarkFollows="1"':''}/>${note.customMark?`<w:t>${esc(note.customMark)}</w:t>`:''}</w:r>`;
    }
    return node.type === 'text' ? runs(node.text, properties, revision?.kind === 'delete' ? 'delText' : 't') : '';
  }

  function inline(node,blockRevision=null) {
    const marks = new Map((node.marks || []).map(mark => [mark.type, mark.attrs || {}]));
    const style = marks.get('textStyle') || {};
    const font = style.fontFamily ? `<w:rFonts w:ascii="${esc(style.fontFamily)}" w:hAnsi="${esc(style.fontFamily)}" w:eastAsia="${esc(style.fontFamily)}"/>` : '';
    const size = parseFloat(style.fontSize) * (String(style.fontSize).endsWith('px') ? 0.75 : 1);
    const high = marks.get('highlight')?.color;
    const highName = Object.keys(highlightColors).find(key => highlightColors[key] === high?.toLowerCase());
    const shade = color(high) || color(style.backgroundColor);
    const combine=style.eastAsianCombine;
    const vertical=style.eastAsianVertical;
    const combineBrackets=['round','square','angle','curly'].includes(combine?.brackets)?` w:combineBrackets="${combine.brackets}"`:'';
    const combineId=Number.isInteger(combine?.id) && Math.abs(combine.id)<=2147483647 ? combine.id : 1;
    const verticalId=Number.isInteger(vertical?.id) && Math.abs(vertical.id)<=2147483647 ? vertical.id : 1;
    const eastAsian=combine ? `<w:eastAsianLayout w:id="${combineId}" w:combine="1"${combineBrackets}/>` : vertical ?
      `<w:eastAsianLayout w:id="${verticalId}" w:vert="1"${vertical.compress?' w:vertCompress="1"':''}/>` : '';
    const fit=style.wordFitText;
    const fitWidth=float(fit?.width);
    const fitId=Number.isInteger(fit?.id) && Math.abs(fit.id)<=2147483647 ? fit.id : 1;
    const fitText=fitWidth>0 && fitWidth<=1584 ? `<w:fitText w:val="${pts(fitWidth)}" w:id="${fitId}"/>` : '';
    /// 在独立的下划线属性上写入颜色，正文颜色保持单独的格式。
    const underline=marks.get('underline');
    const underlineColor=wordUnderlineColor(underline?.color);
    const underlineXml=marks.has('underline') ? `<w:u w:val="${wordUnderlineStyle(underline?.style)}"${underlineColor?` w:color="${underlineColor.slice(1)}"`:''}/>` : '';
    /// Word 以字符样式作为底层定义，同时接收当前文字的直接格式。
    /// 已删除的字符样式回到继承格式，文字及独立字符属性继续保存。
    const runId=layout.styleManagement?.entries?.[style.wordRunStyleId]?.removed?null:style.wordRunStyleId;
    const boldXml = marks.has('bold') ? '<w:b/>' : (style.boldOff ? '<w:b w:val="0"/>' : '');
    const italicXml = marks.has('italic') ? '<w:i/>' : (style.italicOff ? '<w:i w:val="0"/>' : '');
    const posXml = float(style.textPosition) != null && style.textPosition !== 0 ? w('position', Math.round(style.textPosition * 2)) : '';
    const properties = w('rStyle',runId) + font + boldXml + italicXml + (marks.has('strike') ? '<w:strike/>' : '') +
      w('color', color(style.color)) + w('spacing', float(style.letterSpacing) == null ? null : pts(style.letterSpacing)) + posXml +
      w('w',float(style.textScale)>=1 && float(style.textScale)<=600 ? Math.round(style.textScale) : null) +
      (Number.isFinite(size) && size > 0 ? w('sz', Math.round(size * 2)) + w('szCs', Math.round(size * 2)) : '') + w('highlight', highName) +
      underlineXml + (!highName && shade ? `<w:shd w:val="clear" w:color="auto" w:fill="${shade}"/>` : '') +
      (marks.has('characterBorder') ? '<w:bdr w:val="single" w:sz="4" w:space="0" w:color="auto"/>' : '') +
      fitText + w('vertAlign', marks.has('subscript') ? 'subscript' : marks.has('superscript') ? 'superscript' : null) + eastAsian +
      writeTextEffects(marks.get('wordTextEffect')?.effect);
    /// 正文和段落符共用区块修订，同时保留批注范围的原节点引用。
    const revision = blockRevision||marks.get('revision');
    let result = encodeInline(node, properties, revision);
    if (revision && result && node.type !== 'bookmark') {
      result=revisionXml(revision,result);
    }
    const link = marks.get('link')?.href;
    if (validUrl(link)) {
      if (link.startsWith('#')) result = `<w:hyperlink w:anchor="${esc(normalizeName(link.slice(1)))}">${result}</w:hyperlink>`;
      else {
        if (!scope.links.has(link)) scope.links.set(link, addRel('hyperlink', link, true));
        result = `<w:hyperlink r:id="${scope.links.get(link)}">${result}</w:hyperlink>`;
      }
    }
    return result;
  }

  /**
   * @brief 写入有效的 Word 插入或删除修订，并保留审阅时的配对关系。
   * @param {object} value 修订标识、类别和作者。
   * @param {string|null} [inner=null] 修订范围中的 Word 内容。
   * @param {boolean} [block=false] 是否为段落或表格行的结构标记。
   * @returns {string} 标准 WordprocessingML 修订元素。
   */
  function revisionXml(value,inner=null,block=false) {
    /// 每个 Word 元素获得唯一数字编号，额外属性只记录配对与内容类别。
    const revision=wordBlockRevision(value);
    if (!revision) return inner||'';
    const id=nextRevisionId++;
    comparisonRevisions[id]={id:revision.id,category:revision.category,label:revision.label,...(block?{block:true}:{})};
    const tag=revision.kind==='delete'?'del':'ins';
    const authored=` w:author="${esc(removePersonalInfo?'作者':revision.author||'作者')}"`;
    const dated=!removePersonalInfo&&revision.date?` w:date="${esc(revision.date)}"`:'';
    return `<w:${tag} w:id="${id}"${authored}${dated}${inner===null?'/>':`>${inner}</w:${tag}>`}`;
  }

  function closeComment(id) {
    return `<w:commentRangeEnd w:id="${id}"/><w:r><w:commentReference w:id="${id}"/></w:r>`;
  }

  function displayInline(nodes,blockRevision=null) {
    let output = '';
    for (const node of nodes) {
      const ids = commentMarks(node);
      for (const id of ids) if (commentRanges.get(id).first === node) output += `<w:commentRangeStart w:id="${id}"/>`;
      output += inline(node,blockRevision);
      for (const id of ids.reverse()) if (commentRanges.get(id).last === node) output += closeComment(id);
    }
    return output;
  }

  const nativeStyleIdsByName = new Map();
  if (document.nativeStyles) {
    try {
      const parsedStyles = new DOMParser().parseFromString(document.nativeStyles, 'application/xml');
      for (const s of children(parsedStyles.documentElement, 'style')) {
        const sId = attr(s, 'styleId');
        const sName = (val(s, 'name') || '').trim().toLowerCase();
        if (sId && sName && !nativeStyleIdsByName.has(sName)) nativeStyleIdsByName.set(sName, sId);
      }
    } catch { /* 使用标准内置样式标识回退。 */ }
  }

  function p(node, number, section = '') {
    const a = node.attrs || {};
    const revision=wordBlockRevision(a.wordBlockRevision);
    const stdParagraphName = ({ title: 'Title', subtitle: 'Subtitle', caption: 'Caption', quote: 'Quote' })[a.paragraphStyle];
    const generatedStyle = node.type === 'heading'
      ? (nativeStyleIdsByName.get(`heading ${a.level || 1}`) || `Heading${a.level || 1}`)
      : (stdParagraphName ? (nativeStyleIdsByName.get(stdParagraphName.toLowerCase()) || stdParagraphName) : undefined);
    /// 已删除的段落样式不再写入引用，段落结构和直接格式继续保存。
    const style = layout.styleManagement?.entries?.[a.wordStyleId]?.removed?generatedStyle:a.wordStyleId || generatedStyle;
    const line = a.lineSpacingPoints > 0 && ['exact','atLeast'].includes(a.lineSpacingRule)
      ? ` w:line="${pts(a.lineSpacingPoints)}" w:lineRule="${a.lineSpacingRule}"`
      : a.lineHeight == null ? '' : ` w:line="${Math.round(a.lineHeight * 240)}" w:lineRule="auto"`;
    /// 段前段后沿用各自的记录单位，使往返保存保留半行等设置。
    const spacing = ['Before','After'].map(side=>{
      const key=side.toLowerCase();
      const lines=a['space'+side+'Lines'],points=a['space'+side];
      return lines!=null?` w:${key}Lines="${Math.round(lines*100)}"`:points==null?'':` w:${key}="${pts(points)}"`;
    }).join('')+line;
    const firstLineXml = a.firstLine == null
      ? ''
      : (number && a.firstLine === 0)
        ? ' w:firstLineChars="0"'
        : ` w:${a.firstLine < 0 ? 'hanging' : 'firstLine'}="${Math.abs(pts(a.firstLine))}"`;
    const indent = [a.indentLeft == null ? '' : ` w:left="${pts(a.indentLeft)}"`, a.indentRight == null ? '' : ` w:right="${pts(a.indentRight)}"`, firstLineXml].join('');
    const resolvedNumber = number || (a.wordHeadingNumber?.wordNumbering
      ? numbering.register(
          { type: 'orderedList', attrs: { wordNumbering: a.wordHeadingNumber.wordNumbering, start: a.wordHeadingNumber.wordNumbering.firstVisible ?? 1 } },
          a.wordHeadingNumber.wordNumbering.level ?? 0,
        )
      : null);
    const numberXml = resolvedNumber ? `<w:numPr>${w('ilvl', resolvedNumber.level)}${w('numId', resolvedNumber.id)}</w:numPr>` : '';
    const shading = color(a.shade);
    const keep = ['keepNext', 'keepLines', 'pageBreakBefore', 'widowControl', 'contextualSpacing'].map(name => a[name] == null ? '' : w(name, a[name] ? 1 : 0)).join('');
    const tab = node.content?.find(item => item.type === 'wordTocTab')?.attrs;
    /// 默认目录制表位置使用实际纸张正文宽度，手动目录也保留右对齐页码。
    const margins=effectiveMargins(layout);
    const bodyWidth=Math.max(10,dimensions(layout)[0]-margins.left-margins.right)*72/25.4;
    const tabPosition = float(tab?.position)??(tab&&/^TOC[1-9]$/.test(a.wordStyleId||'')?bodyWidth:null);
    const leader = ['dot','hyphen','underscore','heavy','middleDot'].includes(tab?.leader) ? tab.leader : 'none';
    const tabs = Array.isArray(a.wordTabs) && a.wordTabs.length
      ? `<w:tabs>${a.wordTabs.map(t => `<w:tab w:val="${esc(t.val || 'left')}"${t.leader && t.leader !== 'none' ? ` w:leader="${esc(t.leader)}"` : ''} w:pos="${Math.round(t.pos)}"/>`).join('')}</w:tabs>`
      : (tabPosition == null ? '' : `<w:tabs><w:tab w:val="right" w:leader="${leader}" w:pos="${pts(tabPosition)}"/></w:tabs>`);
    const dropCapXml = a.wordDropCap && ['drop', 'margin'].includes(a.wordDropCap.mode)
      ? `<w:framePr w:dropCap="${a.wordDropCap.mode}" w:lines="${Math.max(1, Math.min(10, Math.round(Number(a.wordDropCap.lines) || 3)))}" w:wrap="around"${a.wordDropCap.hSpace > 0 ? ` w:hSpace="${pts(a.wordDropCap.hSpace)}"` : ''}/>`
      : '';
    const outline = a.wordOutlineLevel >= 1 && a.wordOutlineLevel <= 9 ? w('outlineLvl',a.wordOutlineLevel-1) : '';
    const markerFonts = a.wordParagraphFonts;
    const western = markerFonts?.latin;
    const eastern = markerFonts?.eastAsia;
    const markerFamily = western || eastern ? `<w:rFonts${western?` w:ascii="${esc(western)}" w:hAnsi="${esc(western)}"`:''}${eastern?` w:eastAsia="${esc(eastern)}"`:''}/>` : '';
    const markerBold = typeof a.wordParagraphBold === 'boolean' ? (a.wordParagraphBold ? '<w:b/><w:bCs/>' : '<w:b w:val="0"/><w:bCs w:val="0"/>') : '';
    const markerColor = color(a.wordParagraphColor) ? w('color', color(a.wordParagraphColor)) : '';
    const markerSize = a.wordParagraphFontSize > 0 ? w('sz', Math.round(a.wordParagraphFontSize*2)) + w('szCs', Math.round(a.wordParagraphFontSize*2)) : '';
    const marker = el('rPr',markerFamily + markerBold + markerColor + markerSize + revisionXml(revision,null,true));
    const properties = w('pStyle', style) + keep + dropCapXml + numberXml + (a.suppressLineNumbers==null?'':w('suppressLineNumbers',a.suppressLineNumbers?1:0)) +
      writeParagraphBorders(a.paragraphBorders) +
      (shading ? `<w:shd w:val="clear" w:fill="${shading}"/>` : '') + (a.direction === 'rtl' ? '<w:bidi/>' : '') +
      tabs + (spacing ? `<w:spacing${spacing}/>` : '') + (indent ? `<w:ind${indent}/>` : '') + w('jc', a.wordDistributed ? 'distribute' : a.textAlign === 'justify' ? 'both' : a.textAlign) + outline + marker + section;
    const start = a.wordToc?.instruction ? tocFieldStart(a.wordToc.instruction) : '';
    const end = a.wordToc?.end ? tocFieldEnd : '';
    /// 文字层和段落符都具有修订，Word 原生视图可以访问原始及修订文本。
    const anchor=scope===mainScope?directoryBookmarks.get(node):null;
    const id=anchor?nextBookmarkId++:null;
    const reference=anchor?`<w:bookmarkStart w:id="${id}" w:name="${anchor}"/>`:'';
    const referenceEnd=anchor?`<w:bookmarkEnd w:id="${id}"/>`:'';
    return `<w:p>${el('pPr', properties)}${reference}${start}${displayInline(node.content||[],revision)}${end}${referenceEnd}</w:p>`;
  }

  function table(node) {
    /// 只登记实际出现在输出文档中的样式，保留导入文档自带的定义。
    if (node.attrs?.wordTableStyleId) tableStyles.add(node.attrs.wordTableStyleId);
    const widths = [];
    const continuation = new Map();
    const rowXml = [];
    for (const row of node.content || []) {
      const cells = row.content || [];
      const cellXml = [];
      let col = 0;
      let cellIndex = 0;
      while (cellIndex < cells.length || [...continuation.keys()].some(index => index >= col)) {
        const pending = continuation.get(col);
        if (pending) {
          cellXml.push(`<w:tc>${writeCellAttrs(pending.attrs, pending.span, pending.width, 'continue')}<w:p/></w:tc>`);
          if (--pending.left === 0) continuation.delete(col);
          col += pending.span;
          continue;
        }
        const cell = cells[cellIndex++];
        if (!cell) { cellXml.push('<w:tc><w:p/></w:tc>'); col++; continue; }
        const span = Number(cell.attrs?.colspan) || 1;
        const rowspan = Number(cell.attrs?.rowspan) || 1;
        for (let step = 0; step < span; step++) widths[col + step] ||= Math.round(Number(cell.attrs?.colwidth?.[step]) * 15) || 1700;
        const width = widths.slice(col, col + span).reduce((sum, value) => sum + value, 0);
        if (rowspan > 1) continuation.set(col, { span, left: rowspan - 1, attrs: cell.attrs, width });
        const tc = writeCellAttrs(cell.attrs, span, width, rowspan > 1 ? 'restart' : null);
        const lastCellBlock = cell.content?.at(-1)?.type;
        const tail = !lastCellBlock || lastCellBlock === 'table' || lastCellBlock === 'tableOfContents' ? '<w:p/>' : '';
        cellXml.push(`<w:tc>${tc}${blocks(cell.content || [])}${tail}</w:tc>`);
        col += span;
      }
      /// 表格的每一行使用 Word 标准结构修订，同时保留原有表格属性。
      rowXml.push(`<w:tr>${writeRowAttrs(row.attrs,cells,revisionXml(node.attrs?.wordBlockRevision,null,true))}${cellXml.join('')}</w:tr>`);
    }
    return `<w:tbl>${writeTableAttrs(node.attrs)}<w:tblGrid>${widths.map(width => `<w:gridCol w:w="${width}"/>`).join('')}</w:tblGrid>${rowXml.join('')}</w:tbl>`;
  }

  const isSection = node => node?.type === 'pageBreak' && node.attrs?.section;

  function encodeSection(node) {
    const layout = node.attrs.section;
    comparisonSections.push(layout.wordComparisonSection||null);
    const section = writeSection(layout, createStory, { breakBefore: precedingSectionType });
    precedingSectionType = node.attrs.followingSectionType || layout.followingSectionType || (node.attrs.kind === 'continuousSection' ? 'continuous' : 'nextPage');
    return section;
  }

  function blocks(nodes, depth = 0, inheritedMultilevel = null) {
    let attachedSection = null;
    return nodes.map((node, index) => {
      const prevTop = depth === 0 && index > 0 ? nodes[index - 1] : null;
      const prevWasExplicitBreak = prevTop?.type === 'pageBreak' && !['column', 'continuousSection'].includes(prevTop.attrs?.kind);
      const forceBreakBefore = Boolean(node.attrs?.pageBreakBefore || (prevTop && !prevWasExplicitBreak && prevTop.attrs?.pageBreakAfter));
      switch (node.type) {
        case 'paragraph': case 'heading': {
          const following = nodes[index + 1];
          const effectiveNode = (forceBreakBefore && !node.attrs?.pageBreakBefore)
            ? { ...node, attrs: { ...node.attrs, pageBreakBefore: true } }
            : node;
          const isTrailingAfterTable = depth === 0 && scope === mainScope && index === nodes.length - 1
            && effectiveNode.type === 'paragraph' && !(effectiveNode.content?.length) && index > 0 && nodes[index - 1]?.type === 'table'
            && !effectiveNode.attrs?.pageBreakBefore && !effectiveNode.attrs?.paragraphBorders && !effectiveNode.attrs?.shade;
          if (isTrailingAfterTable && !isSection(following)) {
            return '<w:p><w:pPr><w:spacing w:before="0" w:after="0" w:line="20" w:lineRule="exact"/><w:rPr><w:sz w:val="2"/><w:szCs w:val="2"/></w:rPr></w:pPr></w:p>';
          }
          if (!isSection(following)) return p(effectiveNode);
          attachedSection = following;
          return p(effectiveNode, null, encodeSection(following));
        }
        case 'blockquote': case 'codeBlock': return (node.content || []).map(item=>p(item.type==='text'?
          {type:'paragraph',attrs:{wordBlockRevision:node.attrs?.wordBlockRevision},content:[item]}:
          {...item,attrs:{...item.attrs,paragraphStyle:'quote',wordBlockRevision:node.attrs?.wordBlockRevision||item.attrs?.wordBlockRevision}})).join('');
        case 'horizontalRule': return `<w:p><w:pPr><w:pBdr><w:bottom w:val="single" w:sz="4" w:space="4" w:color="808080"/></w:pBdr>${el('rPr',revisionXml(node.attrs?.wordBlockRevision,null,true))}</w:pPr></w:p>`;
        case 'pageBreak': {
          if (attachedSection === node) return '';
          if (isSection(node)) return `<w:p><w:pPr>${encodeSection(node)}</w:pPr></w:p>`;
          return `<w:p>${el('pPr',el('rPr',revisionXml(node.attrs?.wordBlockRevision,null,true)))}<w:r><w:br w:type="${node.attrs?.kind === 'column' ? 'column' : 'page'}"/></w:r></w:p>`;
        }
        case 'tableOfContents': {
          /// 同时写入完整的书籍式缓存目录结果和原生目录域，Word 打开后即原样显示书籍目录且支持 F9 更新域。
          const settings=wordDirectorySettings(node.attrs?.settings);
          const visibleItems = directoryHeadings.filter(item=>item.level<=settings.levels);
          const rawStart = tocFieldStart(wordDirectoryInstruction(settings));
          const start = visibleItems.length ? rawStart : rawStart.replace('w:fldCharType="begin"','w:fldCharType="begin" w:dirty="true"');
          if (scope!==mainScope) return `<w:p>${start}${runs(settings.title)}${tocFieldEnd}</w:p>`;
          const index=generatedDirectories.push(settings)-1;
          const margins=effectiveMargins(layout);
          const width=twips(Math.max(10,dimensions(layout)[0]-margins.left-margins.right));
          const stop=settings.rightAligned?`<w:tabs><w:tab w:val="right" w:pos="${width}" w:leader="${settings.leader}"/></w:tabs>`:'';
          const rows=visibleItems.map((item, rowIdx)=>{
            const isTop = item.level === 1;
            const tocRunPr = (isTop ? '<w:b/><w:bCs/><w:color w:val="111827"/><w:sz w:val="23"/><w:szCs w:val="23"/>' : '<w:b w:val="0"/><w:bCs w:val="0"/><w:color w:val="1F2937"/><w:sz w:val="21"/><w:szCs w:val="21"/>') + '<w:u w:val="none"/>';
            const title=runs(item.title, tocRunPr);
            const link=settings.hyperlinks?`<w:hyperlink w:anchor="${item.name}" w:history="1">${title}</w:hyperlink>`:title;
            const tabRun = settings.rightAligned ? `<w:r><w:rPr>${tocRunPr}</w:rPr><w:tab/></w:r>` : runs(' ', tocRunPr);
            const page=settings.pageNumbers ? tabRun + runs(String(item.page), tocRunPr) : '';
            const isLast = rowIdx === visibleItems.length - 1;
            const bottomRule = isLast ? '<w:pBdr><w:bottom w:val="single" w:sz="6" w:space="10" w:color="D1D5DB"/></w:pBdr>' : '';
            return `<w:p><w:pPr>${w('pStyle','TOC'+item.level)}${bottomRule}${stop}</w:pPr>${link}${page}</w:p>`;
          });
          if (rows.length) {
            rows[0]=rows[0].replace('</w:pPr>','</w:pPr>'+start);
            rows[rows.length-1]=rows.at(-1).replace('</w:p>',tocFieldEnd+'</w:p>');
          } else rows.push(`<w:p>${start}${tocFieldEnd}</w:p>`);
          const headingRunPr = '<w:b/><w:bCs/><w:color w:val="111827"/><w:spacing w:val="120"/><w:sz w:val="32"/><w:szCs w:val="32"/>';
          const tocBreakXml = (forceBreakBefore && index > 0 && !prevWasExplicitBreak) ? '<w:pageBreakBefore/>' : '';
          return `<w:sdt><w:sdtPr>${w('tag','WordElectronDirectory'+index)}<w:docPartObj>${w('docPartGallery','Table of Contents')}<w:docPartUnique/></w:docPartObj></w:sdtPr>`+
            `<w:sdtContent><w:p><w:pPr>${w('pStyle','TOCHeading')}${tocBreakXml}</w:pPr>${runs(settings.title, headingRunPr)}</w:p>${rows.join('')}</w:sdtContent></w:sdt>`;
        }
        case 'table': {
          const preBreak = (forceBreakBefore && depth === 0 && index > 0 && !prevWasExplicitBreak) ? '<w:p><w:r><w:br w:type="page"/></w:r></w:p>' : '';
          return preBreak + table(node);
        }
        case 'bulletList': case 'orderedList': {
          /// 多级编号的嵌套列表共享根列表的编号定义。
          const multilevel=node.type==='orderedList' ? inheritedMultilevel || (node.attrs?.multilevelStyle ?
            {style:node.attrs.multilevelStyle,id:node.attrs.multilevelId || `list-${++multilevelSequence}`,baseDepth:depth} : null) : null;
          const number = numbering.register(node, depth, multilevel);
          return (node.content||[]).map((item, itemIdx)=>{
            /// 区块级列表修订应用于它的文字和嵌套条目。
            const children=item.content||[paragraph()];
            const marked=node.attrs?.wordBlockRevision?children.map(child=>({...child,attrs:{...child.attrs,wordBlockRevision:node.attrs.wordBlockRevision}})):children;
            const firstItemP = (forceBreakBefore && depth === 0 && itemIdx === 0 && index > 0 && !prevWasExplicitBreak)
              ? { ...(marked[0] || paragraph()), attrs: { ...(marked[0]?.attrs || {}), pageBreakBefore: true } }
              : (marked[0] || paragraph());
            return p(firstItemP,number)+blocks(marked.slice(1),depth+1,multilevel);
          }).join('');
        }
        default: return node.content ? blocks(node.content, depth,inheritedMultilevel) : '';
      }
    }).join('');
  }

  function createStory(kind, story) {
    const key = JSON.stringify([kind, story]);
    if (storyFiles.has(key)) return storyFiles.get(key);
    const basename = `${kind}${++storyCounts[kind]}.xml`;
    const file = `word/${basename}`;
    const context = relationshipScope();
    const previous = scope;
    let content;
    scope = context;
    try {
      if (Array.isArray(story.content)) content = blocks(story.content);
      else {
        const lines = String(story.text || '').split('\n').filter(Boolean).map(line => `<w:p>${runs(line)}</w:p>`).join('');
        const pages = story.pageNumber ? `<w:p><w:pPr>${w('jc', 'center')}</w:pPr><w:fldSimple w:instr=" PAGE ">${runs('1')}</w:fldSimple></w:p>` : '';
        content = lines + pages;
      }
    } finally { scope = previous; }
    const tag = kind === 'header' ? 'hdr' : 'ftr';
    xml(file, `<w:${tag} ${textNS}>${content || '<w:p/>'}</w:${tag}>`, `${CT}${kind}+xml`);
    if (context.rels.length) outputRelationships(file, context);
    const id = addRel(kind, basename, false, mainScope);
    storyFiles.set(key, id);
    return id;
  }

  /// 先写文档主题，再序列化绘图，绘图主题仍可补充未设置的部件。
  const layout = normalizeLayout(document.layout);
  const theme=wordDesignTheme(layout,document.nativeTheme);
  if (theme) nativeWriter.writeTheme(strToU8(XML+theme.xml),theme.type);
  const body = blocks(content.content || []);
  const tail = el('p', [...commentIds.values()].filter(id => !commentRanges.has(id)).map(id => `<w:r><w:commentReference w:id="${id}"/></w:r>`).join(''));
  const section = writeSection(layout, createStory, { breakBefore: precedingSectionType });
  xml('word/document.xml', `<w:document ${textNS}>${layout.color !== '#ffffff' ? `<w:background w:color="${color(layout.color)}"/>` : ''}<w:body>${body || '<w:p/>'}${tail}${section}</w:body></w:document>`, format === 'docm' ? macroMainType : `${CT}document.main+xml`);
  addRel('styles', 'styles.xml');
  xml('word/styles.xml', makeStyles(document.nativeStyles,layout,tableStyles), `${CT}styles+xml`);
  const numberingPart = numbering.encode(NS);
  if (numberingPart) {
    addRel('numbering', 'numbering.xml');
    xml('word/numbering.xml', numberingPart, `${CT}numbering+xml`);
    /// 图片项目符号由编号部件独立引用，关系编号与图库定义保持一致。
    const numberingScope=relationshipScope();
    for (const [index,source] of numbering.pictureAssets().entries()) {
      const [,extension,encoded]=source.match(/^data:image\/(png|jpeg|gif|bmp);base64,([a-z\d+/=]+)$/i);
      const name=`media/numbering-bullet${index+1}.${extension.toLowerCase()}`;
      parts[`word/${name}`]=Uint8Array.from(atob(encoded),character=>character.charCodeAt(0));
      addRel('image',name,false,numberingScope);
    }
    if (numberingScope.rels.length) outputRelationships('word/numbering.xml',numberingScope);
  }
  /// 文档属性标记使兼容的编辑器继续遵循保存时的隐私选项。
  const settings = (removePersonalInfo?'<w:removePersonalInformation/>':'')+writePageSettings(layout,writeNoteSettings(layout.noteSettings));
  if (settings) {
    addRel('settings', 'settings.xml');
    xml('word/settings.xml', `<w:settings ${NS}>${settings}</w:settings>`, `${CT}settings+xml`);
  }
  if (commentIds.size) {
    addRel('comments', 'comments.xml');
    /// 保留批注内容、引用和状态，输出的姓名、缩写及时间按隐私选项处理。
    const items = document.notes.filter(note => commentIds.has(note.id)).map(note => `<w:comment w:id="${commentIds.get(note.id)}" w:author="${esc(removePersonalInfo?'作者':note.author || '作者')}"${!removePersonalInfo&&note.initials?` w:initials="${esc(note.initials)}"`:''}${!removePersonalInfo&&note.date ? ` w:date="${esc(note.date)}"` : ''}>${note.text.split('\n').map(line => `<w:p>${runs(line)}</w:p>`).join('')}</w:comment>`).join('');
    xml('word/comments.xml', `<w:comments ${NS}>${items}</w:comments>`, `${CT}comments+xml`);
  }
  for (const kind of ['footnote','endnote']) {
    const notes = document.notes.filter(note => note.kind === kind);
    if (!notes.length) continue;
    addRel(`${kind}s`, `${kind}s.xml`);
    const items=notes.map(note=>`<w:${kind} w:id="${noteIds.get(note.id).id}">${note.text.split('\n').map((line,index)=>
      `<w:p>${index===0?(note.customMark?runs(note.customMark):`<w:r><w:${kind}Ref/></w:r>`):''}${runs(line)}</w:p>`).join('')}</w:${kind}>`).join('');
    const separators = `<w:${kind} w:type="separator" w:id="-1"><w:p><w:r><w:separator/></w:r></w:p></w:${kind}><w:${kind} w:type="continuationSeparator" w:id="0"><w:p><w:r><w:continuationSeparator/></w:r></w:p></w:${kind}>`;
    xml(`word/${kind}s.xml`, `<w:${kind}s ${textNS}>${separators}${items}</w:${kind}s>`, `${CT}${kind}s+xml`);
  }
  if (format === 'docm') writeVbaPackage(document.vbaProject, { parts, types, xml, relationships: mainScope.rels, relationshipPart, packageNamespace: PKG });
  if (document.sources?.length||document.citationStyle) {
    /// Word 直接从自定义 XML 读取来源，文档转交后仍可编辑和更新引文。
    const item='customXml/item1.xml';
    const store='http://schemas.openxmlformats.org/officeDocument/2006/customXml';
    const identity=crypto.randomUUID().toUpperCase();
    addRel('customXml','../'+item,false,mainScope);
    xml(item,writeBibliography(document.sources,document.citationStyle));
    xml(relationshipPart(item),`<Relationships xmlns="${PKG}"><Relationship Id="rId1" Type="${R}/customXmlProps" Target="itemProps1.xml"/></Relationships>`);
    xml('customXml/itemProps1.xml',`<ds:datastoreItem ds:itemID="{${identity}}" xmlns:ds="${store}"><ds:schemaRefs><ds:schemaRef ds:uri="${bibliographyNamespace}"/></ds:schemaRefs></ds:datastoreItem>`,
      'application/vnd.openxmlformats-officedocument.customXmlProperties+xml');
  }
  if (document.nativeFonts?.xml && document.nativeFonts?.files) {
    addRel('fontTable', 'fontTable.xml');
    parts['word/fontTable.xml'] = strToU8(document.nativeFonts.xml);
    types.push(`<Override PartName="/word/fontTable.xml" ContentType="${CT}fontTable+xml"/>`);
    if (document.nativeFonts.relsXml) parts['word/_rels/fontTable.xml.rels'] = strToU8(document.nativeFonts.relsXml);
    for (const [fontPath, encoded] of Object.entries(document.nativeFonts.files)) {
      if (typeof encoded === 'string' && /^word\/fonts\//i.test(fontPath)) {
        parts[fontPath] = Uint8Array.from(atob(encoded), ch => ch.charCodeAt(0));
      }
    }
  }
  outputRelationships('word/document.xml', mainScope);
  /// 标注生成文档的产品名称，重新打开时可识别本应用保存的文档。
  xml('docProps/app.xml', `<Properties xmlns="http://schemas.openxmlformats.org/officeDocument/2006/extended-properties"><Application>${esc(productName)}</Application></Properties>`, 'application/vnd.openxmlformats-officedocument.extended-properties+xml');
  /// 核心文档属性在匿名保存时保留标题并省略创建人。
  xml('docProps/core.xml', `<cp:coreProperties xmlns:cp="http://schemas.openxmlformats.org/package/2006/metadata/core-properties" xmlns:dc="http://purl.org/dc/elements/1.1/"><dc:title>${esc(document.title)}</dc:title>${removePersonalInfo?'':'<dc:creator>作者</dc:creator>'}</cp:coreProperties>`, 'application/vnd.openxmlformats-package.core-properties+xml');
  /// 将设计图库的选中项与已有布局数据写入同一个自定义属性。
  const { themeColors,themeFonts,themeEffects,wordStyleSet,paragraphSpacing,customSpacing,wordThemeColors,wordThemeFonts }=layout;
  const extra = esc(JSON.stringify({ watermark:layout.watermark, theme:layout.theme, customThemeApplied:hasActiveCustomTheme(layout)||undefined, themeColors,themeFonts,themeEffects,
    wordStyleSet,paragraphSpacing,customSpacing,wordThemeColors,wordThemeFonts,drawingGrid:layout.drawingGrid,defaultTextFormat:layout.defaultTextFormat,
    gridDefaultSpacing:layout.gridDefaultSpacing,styleManagement:layout.styleManagement,generatedDirectories,
    noteColumns:layout.noteSettings?.footnote?.columns,citationPlaceholders:document.sources?.filter(source=>source.placeholder).map(source=>source.tag),
    noteLabels:Object.fromEntries([...noteIds.values()].map(note=>[`${note.kind}-${note.id}`,{label:note.label,customMark:note.customMark}])),
    ...(nextRevisionId>100?{comparisonRevisions}:{}),
    ...(pendingReferences.length?{
      wordReferenceChanges:pendingReferences.map(item=>{
        /// 隐私保存同时清除附属版本中的审阅者和批注作者信息。
        if (!removePersonalInfo) return item;
        const redact=note=>note&&item.category==='comment'?{...note,author:'作者',initials:'',date:''}:note;
        return {...item,author:'作者',date:'',before:redact(item.before),after:redact(item.after)};
      }),
      comparisonSections,
      comparisonNoteIds:Object.fromEntries([...Array.from(commentIds,([id,index])=>[`comment-${index}`,id]),
        ...Array.from(noteIds,([id,note])=>[`${note.kind}-${note.id}`,id])]),
    }:{}),resolved:document.notes.filter(note=>note.resolved&&commentIds.has(note.id)).map(note=>`comment-${commentIds.get(note.id)}`) }));
  xml('docProps/custom.xml', `<Properties xmlns="http://schemas.openxmlformats.org/officeDocument/2006/custom-properties" xmlns:vt="http://schemas.openxmlformats.org/officeDocument/2006/docPropsVTypes"><property fmtid="{D5CDD505-2E9C-101B-9397-08002B2CF9AE}" pid="2" name="WordElectronLayout"><vt:lpwstr>${extra}</vt:lpwstr></property></Properties>`, 'application/vnd.openxmlformats-officedocument.custom-properties+xml');
  xml('_rels/.rels', `<Relationships xmlns="${PKG}"><Relationship Id="rId1" Type="${R}/officeDocument" Target="word/document.xml"/><Relationship Id="rId2" Type="${PKG}/metadata/core-properties" Target="docProps/core.xml"/><Relationship Id="rId3" Type="${R}/extended-properties" Target="docProps/app.xml"/><Relationship Id="rId4" Type="${R}/custom-properties" Target="docProps/custom.xml"/></Relationships>`);
  const fontContentTypes = document.nativeFonts?.files
    ? { odttf: 'application/vnd.openxmlformats-officedocument.obfuscatedFont', ttf: 'application/x-font-ttf', otf: 'application/vnd.ms-opentype' }
    : {};
  const defaults = Object.entries({ rels: 'application/vnd.openxmlformats-package.relationships+xml', xml: 'application/xml', ...imageTypes, ...fontContentTypes }).map(([extension, type]) => `<Default Extension="${extension}" ContentType="${type}"/>`).join('');
  xml('[Content_Types].xml', `<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">${defaults}${types.join('')}</Types>`);
  return zipSync(parts, { level: 3 });
}

/**
 * @brief 合成已有样式、内置样式和文档所选的设计方案。
 * @param {string} imported 原始样式 XML。
 * @param {object} layout 当前版式。
 * @returns {string} Word 样式部件。
 */
/**
 * @brief 合并段落、引用结果和文档用到的表格样式。
 * @param {string|null} imported 文档原有样式部件。
 * @param {object} layout 当前文档设计选项。
 * @param {Set<string>} tableStyles 已使用的表格样式。
 * @returns {string} 完整的 Word 样式部件。
 */
function makeStyles(imported,layout,tableStyles) {
  /// 为新建文档写入 11 磅默认字号，已导入的原始样式仍由其自身定义。
  const base = '<w:docDefaults><w:rPrDefault><w:rPr><w:rFonts w:ascii="DengXian" w:hAnsi="DengXian" w:eastAsia="DengXian"/><w:sz w:val="22"/><w:szCs w:val="22"/></w:rPr></w:rPrDefault><w:pPrDefault><w:pPr><w:spacing w:after="0" w:line="240" w:lineRule="auto"/></w:pPr></w:pPrDefault></w:docDefaults>';
  const style = (id, name, type, p, r) => `<w:style w:type="${type}" w:styleId="${id}"${id === 'Normal' ? ' w:default="1"' : ''}>${w('name',name)}${id === 'Normal' || type === 'character' ? '' : w('basedOn','Normal')}${el('pPr',p)}${el('rPr',r)}</w:style>`;
  const normal = style('Normal','Normal','paragraph','<w:spacing w:after="160" w:line="278" w:lineRule="auto"/>','');
  const headings = [40, 32, 28, 24, 22, 21].map((size, index) => style(`Heading${index+1}`,`heading ${index+1}`,'paragraph',`<w:keepNext/><w:spacing w:before="240" w:after="100"/>${w('outlineLvl',index)}`,`<w:b/><w:bCs/><w:color w:val="111827"/>${w('sz',size)}${w('szCs',size)}`)).join('');
  const special = style('Title','Title','paragraph','',w('sz','56')+w('szCs','56')) + style('Subtitle','Subtitle','paragraph','',w('color','666666') + w('sz','28') + w('szCs','28')) +
    style('Caption','Caption','paragraph','',w('color','595959') + w('sz','18') + w('szCs','18')) + style('Quote','Quote','paragraph',w('jc','center'),'<w:i/>') +
    style('FootnoteReference','footnote reference','character','',w('vertAlign','superscript')) + style('EndnoteReference','endnote reference','character','',w('vertAlign','superscript')) +
    style('Index1','index 1','paragraph','','') + style('TableofAuthorities','table of authorities','paragraph','','') +
    '<w:style w:type="character" w:default="1" w:styleId="DefaultParagraphFont"><w:name w:val="Default Paragraph Font"/></w:style>' + quickStylesXml()+
    style('TOCHeading','TOC Heading','paragraph','<w:keepNext/><w:pBdr><w:bottom w:val="single" w:sz="8" w:space="7" w:color="1F2937"/></w:pBdr><w:spacing w:before="120" w:after="200"/><w:jc w:val="center"/>','<w:b/><w:bCs/><w:color w:val="111827"/><w:spacing w:val="120"/>'+w('sz','32')+w('szCs','32'))+
    Array.from({length:9},(_,index)=>style('TOC'+(index+1),'toc '+(index+1),'paragraph',
      index===0?'<w:spacing w:before="120" w:after="50" w:line="310" w:lineRule="auto"/>':`<w:ind w:left="${240*index}"/><w:spacing w:before="40" w:after="40" w:line="310" w:lineRule="auto"/>`,
      index===0?'<w:b/><w:bCs/><w:color w:val="111827"/>'+w('sz','23')+w('szCs','23'):'<w:color w:val="1F2937"/>'+w('sz','21')+w('szCs','21')
    )).join('');
  /// 表格的基础样式先于引用它的着色样式写入。
  const palette=wordDesignColors(layout);
  const tableDefinitions=tableStyles.size?[...new Set(['TableNormal',...tableStyles])].map(key=>writeTableStyle(key,palette)).join(''):'';
  const generated = `<w:styles ${NS}>${base}${normal}${headings}${special}${tableDefinitions}</w:styles>`;
  const parser = new DOMParser();
  const defaults=parser.parseFromString(generated,'application/xml');
  const candidate=imported?parser.parseFromString(imported,'application/xml'):defaults;
  const native=candidate.documentElement.localName==='styles'&&candidate.documentElement.namespaceURI===W?candidate:defaults;
  /// 新建自定义样式也需要保留新文档的默认字体和段距。
  if (!child(native.documentElement,'docDefaults')) {
    native.documentElement.prepend(native.importNode(child(defaults.documentElement,'docDefaults'),true));
  }
  const nativeEntries = children(native.documentElement,'style');
  const existing = new Set(nativeEntries.map(node => attr(node,'styleId')));
  const existingNames = new Set(nativeEntries.map(node => (val(node,'name') || '').trim().toLowerCase()).filter(Boolean));
  /// 保留每种样式类型在原文档中声明的默认条目，并避免按不同 styleId 重复注入同名内置样式。
  const defaultTypes=new Set(nativeEntries.filter(node=>['1','on','true'].includes(attr(node,'default'))).map(node=>attr(node,'type')));
  const additions = children(defaults.documentElement,'style');
  for (const newStyle of additions) {
    const id = attr(newStyle,'styleId');
    const styleName = (val(newStyle,'name') || '').trim().toLowerCase();
    if (existing.has(id) || (styleName && existingNames.has(styleName))) continue;
    const copy = native.importNode(newStyle,true);
    if (defaultTypes.has(attr(copy,'type'))) copy.removeAttributeNS(W,'default');
    native.documentElement.append(copy);
  }
  applyWordDesignStyles(native.documentElement,layout);
  /// 在设计方案和正文默认值生成后写入各条样式的明确设置。
  if (layout.styleManagement) applyWordStyleManagement(native.documentElement,layout.styleManagement);
  return new XMLSerializer().serializeToString(native.documentElement);
}

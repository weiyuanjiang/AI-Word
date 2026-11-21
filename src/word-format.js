import { strFromU8, strToU8, unzipSync, zipSync } from 'fflate';
import { colorIsValid, makeDocument, normalizeLayout, paragraph, textNode } from './model.js';
import { decodedField, fieldName, foldFields, inlineText, isSupportedField, mergeFieldName } from './word-fields.js';
import { collectTocResult, markTocTabs, tocFieldEnd, tocFieldStart } from './word-toc.js';
import { wordScriptRuns } from './word-typography.js';
import { makeNumberingWriter, packLists, readNumbering } from './word-numbering.js';
import { readWordGroup, writeWordGroup, writeWordGroupShape } from './word-group.js';
import { packageContentTypes, preserveLegacyGroup, readOleObject, readSmartArt, writeLegacyGroup, writeOleObject, writeSmartArt } from './word-native-drawings.js';
import { drawingTextBox, objectSize, objectTransform, readDrawingFrame, textBoxContent, vmlObjectFrame, vmlTextBox, wrapDrawing, writeDrawingTextBox, writeDrawingTextBoxShape } from './word-objects.js';
import { readPictureAttrs, writePictureAttrs } from './word-picture.js';
import { readPageSettings, readSections, writePageSettings, writeSection } from './word-sections.js';
import { readCellAttrs, readRowAttrs, readTableAttrs, writeCellAttrs, writeRowAttrs, writeTableAttrs } from './word-table.js';
import { macroMainType, readVbaPackage, writeVbaPackage } from './office-vba.js';
import { readVmlGroup } from './word-vml.js';
import { W, R, all, attr, child, children, el, elements, esc, float, on, val, w } from './word-xml.js';

const PKG = 'http://schemas.openxmlformats.org/package/2006/relationships';
const CT = 'application/vnd.openxmlformats-officedocument.wordprocessingml.';
const XML = '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>';
const NS = `xmlns:w="${W}" xmlns:r="${R}"`;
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

function parsePackage(bytes) {
  let expanded = 0;
  const parts = unzipSync(bytes, { filter(entry) {
    if (!/^(word\/|docProps\/|_rels\/|\[Content_Types\])/.test(entry.name)) return false;
    if (!/\.(xml|rels|png|jpe?g|gif|bmp|webp|emf|wmf|svg|tiff?|bin)$/i.test(entry.name) && !/^word\/(embeddings|nativeObjects)\//i.test(entry.name)) return false;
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
  for (const [tag, mark] of [['b', 'bold'], ['i', 'italic'], ['u', 'underline'], ['strike', 'strike'], ['dstrike', 'strike']]) {
    if (child(properties, tag)) values[mark] = on(child(properties, tag));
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
  const paint = child(properties, 'color');
  const cssColor = cleanHex(attr(paint)) ?? theme[attr(paint, 'themeColor')];
  if (cssColor) values.color = cssColor;
  const shade = cleanHex(attr(child(properties, 'shd'), 'fill'));
  if (shade) values.backgroundColor = shade;
  const highlight = val(properties, 'highlight');
  if (highlight) values.highlight = highlightColors[highlight] || null;
  const border = val(properties,'bdr');
  if (border) values.characterBorder = !['none','nil'].includes(border);
  return values;
}

function runMarks(style) {
  const marks = ['bold', 'italic', 'underline', 'strike', 'subscript', 'superscript', 'characterBorder'].filter(name => style[name]).map(type => ({ type }));
  const attrs = Object.fromEntries(['fontFamily', 'fontSize', 'color', 'backgroundColor', 'letterSpacing'].filter(name => style[name] != null).map(name => [name, style[name]]));
  if (Object.keys(attrs).length) marks.push({ type: 'textStyle', attrs });
  if (style.highlight) marks.push({ type: 'highlight', attrs: { color: style.highlight } });
  return marks;
}

function styledText(text, style, marks) {
  if (!style.eastAsiaFont || style.eastAsiaFont === style.fontFamily) return [textNode(text, [...runMarks(style), ...marks])];
  const eastern = runMarks({ ...style, fontFamily: style.eastAsiaFont });
  const western = runMarks(style);
  return wordScriptRuns(text).map(run=>textNode(run.text,[...(run.eastAsia?eastern:western),...marks]));
}

function getParagraphStyle(properties) {
  const result = {};
  if (!properties) return result;
  const alignment = val(properties, 'jc');
  if (alignment) result.textAlign = ({ both: 'justify', start: 'left', end: 'right', distribute: 'justify' })[alignment] || alignment;
  const indent = child(properties, 'ind');
  const first = float(attr(indent, 'firstLine'));
  const hanging = float(attr(indent, 'hanging'));
  const left = float(attr(indent, 'left') ?? attr(indent, 'start'));
  const right = float(attr(indent, 'right') ?? attr(indent, 'end'));
  if (left != null) result.indentLeft = left / 20;
  if (right != null) result.indentRight = right / 20;
  if (first != null || hanging != null) result.firstLine = (first ?? -hanging) / 20;
  const spacing = child(properties, 'spacing');
  if (attr(spacing, 'before') != null) result.spaceBefore = Number(attr(spacing, 'before')) / 20;
  if (attr(spacing, 'after') != null) result.spaceAfter = Number(attr(spacing, 'after')) / 20;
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
  if (on(child(properties, 'bidi'))) result.direction = 'rtl';
  for (const name of ['keepNext', 'keepLines', 'pageBreakBefore', 'widowControl', 'suppressLineNumbers']) {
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
  theme.minorHAnsi = attr(child(all(themeRoot, 'minorFont')[0], 'latin'), 'typeface');
  theme.majorHAnsi = attr(child(all(themeRoot, 'majorFont')[0], 'latin'), 'typeface');
  const defaults = child(styleRoot, 'docDefaults');
  const defaultP = getParagraphStyle(child(child(defaults, 'pPrDefault'), 'pPr'));
  const defaultR = getRunStyle(child(child(defaults, 'rPrDefault'), 'rPr'), theme);
  const numberingRoot = readRelated('numbering');
  const styleCache = new Map();
  const footnoteIds = new Map();
  const sectionLayouts = new Map();

  function readScope(part, rels) {
    return { part, rels, activeComments: new Set(), bookmarks: new Map(), numbering: readNumbering(numberingRoot, styles, warnings), toc: null, tocIndex: 0 };
  }
  let scope = readScope(documentPart, relationships);

  function inherited(id, seen = new Set()) {
    if (!id || seen.has(id) || !styles.has(id)) return { p: {}, r: {} };
    if (styleCache.has(id)) return styleCache.get(id);
    seen.add(id);
    const node = styles.get(id);
    const base = inherited(val(node, 'basedOn'), seen);
    const properties = child(node, 'pPr');
    const style = {
      p: { ...base.p, ...getParagraphStyle(properties) }, r: { ...base.r, ...getRunStyle(child(node, 'rPr'), theme) },
      name: val(node, 'name'), outline: val(properties, 'outlineLvl') ?? base.outline,
      num: child(properties, 'numPr') || base.num,
    };
    styleCache.set(id, style);
    return style;
  }

  for (const comment of children(readRelated('comments'), 'comment')) {
    notes.push({ id: `comment-${attr(comment, 'id')}`, kind: 'comment', text: children(comment, 'p').map(runText).join('\n'), author: attr(comment, 'author') || '作者', date: attr(comment, 'date') || '', resolved: false });
  }
  for (const part of ['footnote', 'endnote']) {
    for (const note of children(readRelated(`${part}s`), part)) {
      const id = attr(note, 'id');
      if (attr(note, 'type') || Number(id) < 1) continue;
      const entry = { id: `${part}-${id}`, kind: part, text: children(note, 'p').map(runText).join('\n'), label: String(notes.filter(item => item.kind === part).length + 1) };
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
    if (shape.localName === 'wgp' || shape.localName === 'grpSp') return readWordGroup(shape, attrs, readDrawingMember, warnings);
    if (shape.localName === 'relIds' || shape.localName === 'graphicFrame') {
      return readSmartArt(graphic || child(shape,'graphic'),attrs,nativeOptions());
    }
    const textbox = drawingTextBox(shape, theme);
    return textbox ? readBox(textbox.box, { ...attrs, ...textbox.attrs }) : null;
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
      if (node.localName === 'commentRangeStart') { scope.activeComments.add(`comment-${attr(node, 'id')}`); continue; }
      if (node.localName === 'commentRangeEnd') { scope.activeComments.delete(`comment-${attr(node, 'id')}`); continue; }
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
        const charStyle = inherited(val(properties, 'rStyle'));
        const defaultHyperlink = directory && /^hyperlink$/i.test(charStyle.name || '');
        const style = { ...pStyle, ...(defaultHyperlink ? {} : charStyle.r), ...getRunStyle(properties, theme) };
        const annotations = [...inheritedMarks, ...Array.from(scope.activeComments, id => ({ type: 'commentAnchor', attrs: { id } }))];
        const marks = [...runMarks(style), ...annotations];
        for (const piece of elements(node)) {
          switch (piece.localName) {
            case 't': case 'delText': if (piece.textContent) result.push(...styledText(piece.textContent, style, annotations)); break;
            case 'tab': result.push(textNode('\t', marks)); break;
            case 'fldChar': result.push({ type: 'fieldToken', kind: attr(piece, 'fldCharType'), marks }); break;
            case 'instrText': case 'delInstrText': result.push({ type: 'fieldToken', kind: 'instruction', value: piece.textContent }); break;
            case 'noBreakHyphen': result.push(textNode('‑', marks)); break;
            case 'br':
              if (['page', 'column'].includes(attr(piece, 'type'))) result.push({ type: 'pageBreak', attrs: { kind: attr(piece, 'type') } });
              else result.push({ type: 'hardBreak' });
              break;
            case 'cr': result.push({ type: 'hardBreak' }); break;
            case 'drawing': case 'pict': case 'object': case 'AlternateContent': {
              const object = readObject(piece);
              if (object) result.push({ ...object, ...(inheritedMarks.length ? { marks:inheritedMarks } : {}) });
              else warnings.add('链接图片或绘图对象');
              break;
            }
            case 'footnoteReference': case 'endnoteReference': {
              const note = footnoteIds.get(`${piece.localName.replace('Reference', '')}-${attr(piece, 'id')}`);
              if (note) result.push({ type: 'footnote', attrs: { id: note.id, label: note.label } });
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
      } else if (['ins', 'del'].includes(node.localName)) {
        const attrs = { id: `${node.localName}-${attr(node, 'id')}`, kind: node.localName === 'ins' ? 'insert' : 'delete', author: attr(node, 'author'), date: attr(node, 'date') };
        result.push(...readInline(node, pStyle, [...inheritedMarks, { type: 'revision', attrs }], directory));
      } else if (node.localName === 'fldSimple') {
        const cached = foldFields(readInline(node, pStyle, inheritedMarks, directory), warnings);
        result.push(...decodedField(attr(node, 'instr'), cached, inheritedMarks, warnings));
      } else if (['smartTag', 'sdt', 'sdtContent', 'customXml'].includes(node.localName)) {
        result.push(...readInline(node, pStyle, inheritedMarks, directory));
      } else if (['oMath', 'oMathPara'].includes(node.localName)) {
        const text = runText(node);
        if (text) result.push(textNode(text));
        warnings.add('公式仅保留文字');
      }
    }
    return result;
  }

  function readParagraph(node, tableStyle) {
    const properties = child(node, 'pPr');
    const styleId = val(properties, 'pStyle') || attr(defaultStyle, 'styleId');
    const style = inherited(styleId);
    const attrs = { spaceBefore: 0, spaceAfter: 0, ...defaultP, ...tableStyle?.p, ...style.p, ...getParagraphStyle(properties) };
    const explicitOutline = val(properties, 'outlineLvl') ?? style.outline;
    const heading = explicitOutline == null
      ? Number(styleId?.match(/^Heading([1-9])$/i)?.[1] || style.name?.match(/^(?:heading|标题)\s*([1-9])$/i)?.[1] || 0)
      : Number(explicitOutline) + 1;
    if (heading >= 1 && heading <= 9) attrs.wordOutlineLevel = heading;
    if (['Title', 'Subtitle', 'Caption'].includes(styleId)) attrs.paragraphStyle = styleId.toLowerCase();
    if (styleId && styleId !== attr(defaultStyle, 'styleId')) attrs.wordStyleId = styleId;
    const run = { ...defaultR, ...tableStyle?.r, ...style.r, ...getRunStyle(child(properties, 'rPr'), theme) };
    if (run.fontSize) attrs.wordParagraphFontSize = parseFloat(run.fontSize);
    if (run.fontFamily || run.eastAsiaFont) attrs.wordParagraphFonts = { latin:run.fontFamily, eastAsia:run.eastAsiaFont };
    const entries = [];
    const num = child(properties, 'numPr');
    const id = val(num, 'numId') ?? val(style.num, 'numId');
    const list = id && id !== '0' ? scope.numbering(id, val(num, 'ilvl') ?? val(style.num, 'ilvl')) : null;
    const directory = Boolean(scope.toc) || fieldName(all(node,'instrText').map(part=>part.textContent).join('')) === 'TOC';
    const tokens = readInline(node, { ...defaultR, ...tableStyle?.r, ...style.r }, [], directory);
    const toc = collectTocResult(tokens, scope);
    const normalized = foldFields(toc?.entries ?? tokens, warnings);
    const tabStops=child(properties,'tabs');
    const storyStops=scope.story?children(tabStops,'tab'):[];
    const simpleStoryTab=storyStops.length===1 && ['right','end'].includes(attr(storyStops[0])) &&
      normalized.filter(item=>item.type==='text' && item.text==='\t').length===1 &&
      !normalized.some(item=>item.type==='hardBreak');
    const inline = toc?.cached || simpleStoryTab ? markTocTabs(normalized,tabStops) : normalized;
    if (simpleStoryTab) attrs.wordRightTabStop = inline.find(item=>item.type==='wordTocTab')?.attrs.position ?? null;
    if (toc?.generated) entries.push({ block: { type: 'tableOfContents' } });
    if (toc?.cached && inline.some(node => inlineText(node).trim() || node.type === 'wordTocTab')) {
      attrs.wordToc = toc.attrs;
      attrs.wordToc.level = Number(styleId?.match(/^TOC([1-9])$/i)?.[1] || style.name?.match(/^toc\s*([1-9])$/i)?.[1] || 1);
      attrs.wordToc.tabStop = inline.find(item=>item.type==='wordTocTab')?.attrs.position ?? null;
      attrs.wordToc.fontSize = inline.reduce((size,item) => {
        const point = parseFloat(item.marks?.find(mark=>mark.type==='textStyle')?.attrs.fontSize);
        return Number.isFinite(point) ? Math.max(size,point) : size;
      },attrs.wordParagraphFontSize || 0);
      if (attrs.spaceBefore === 0) attrs.spaceBefore = null;
    }
    let content = [];
    const emit = () => {
      const type = heading >= 1 && heading <= 6 ? 'heading' : 'paragraph';
      entries.push({ block: { type, attrs: type === 'heading' ? { ...attrs, level: heading } : attrs, ...(content.length ? { content } : {}) }, list });
      content = [];
    };
    for (const item of inline) {
      if (item.type !== 'pageBreak') { content.push(item); continue; }
      if (content.length) emit();
      entries.push({ block: item });
    }
    const section = sectionLayouts.get(child(properties, 'sectPr'));
    if (content.length || (!toc?.skipEmpty && !entries.length && (!section || inline.length))) emit();
    if (section) {
      entries.push({ block: { type: 'pageBreak', attrs: { kind: section.kind, section: section.layout } } });
      scope.numbering.nextSection();
    }
    return entries;
  }

  function readTable(node) {
    const table = readTableAttrs(node, styles);
    const cellStyle = inherited(table.wordTableStyleId);
    const widths = children(child(node, 'tblGrid'), 'gridCol').map(column => Number(attr(column, 'w')) / 15);
    let merging = new Map();
    const rows = children(node, 'tr').map(row => {
      let index = 0;
      const attrs = readRowAttrs(child(row, 'trPr'));
      const cells = [];
      const continued = new Map();
      for (const cell of children(row, 'tc')) {
        const properties = child(cell, 'tcPr');
        const colspan = Math.max(1, Math.min(64, Number(val(properties, 'gridSpan')) || 1));
        const merge = child(properties, 'vMerge');
        const previous = merging.get(index);
        if (merge && attr(merge) !== 'restart' && previous && previous.attrs.colspan === colspan) {
          previous.attrs.rowspan++;
          continued.set(index, previous);
        } else {
          const colwidth = widths.slice(index, index + colspan);
          const content = readBlocks(cell, cellStyle);
          const value = { type: attrs.repeatHeader ? 'tableHeader' : 'tableCell', attrs: {
            ...readCellAttrs(properties), colspan, rowspan: 1, colwidth: colwidth.length === colspan && colwidth.every(width => width > 0) ? colwidth : null,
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
  const sections = readSections(sectionNodes, {
    readStory, warnings, ...readPageSettings(settings),
    color: cleanHex(attr(child(main, 'background'), 'color')) || '#ffffff',
  });
  for (const [index, node] of boundaries.entries()) {
    const following = sections[index + 1].sectionType;
    sectionLayouts.set(node, {
      kind: following === 'continuous' || following === 'nextColumn' ? 'continuousSection' : 'section',
      layout: { ...sections[index], followingSectionType: following },
    });
  }
  const content = readBlocks(body);
  const extra = read('docProps/custom.xml');
  const privateProperty = children(extra, 'property').find(item => attr(item, 'name') === 'WordElectronLayout');
  let metadata = {};
  try { metadata = JSON.parse(elements(privateProperty)[0]?.textContent || '{}') || {}; } catch { /* Read native properties. */ }
  for (const note of notes) if (metadata.resolved?.includes?.(note.id)) note.resolved = true;
  const layout = normalizeLayout({ ...sections.at(-1), watermark: metadata.watermark, theme: metadata.theme });
  const own = child(read('docProps/app.xml'), 'Application')?.textContent === 'Word Electron';
  const vba = readVbaPackage({ parts, read, documentPart, relationships, readRelationships, relationshipPart, normalizeTarget });
  const nativeStyles = styleRoot ? new XMLSerializer().serializeToString(styleRoot) : null;
  return { ...makeDocument(title, content.length ? content : [paragraph()], layout, notes), ...vba, own, nativeStyles, warnings: [...warnings] };
}

export function writeDocx(document, content = document.content, format = document.format === 'docm' ? 'docm' : 'docx') {
  const parts = {};
  const types = [];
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
  const noteIds = new Map(document.notes.filter(note => ['footnote', 'endnote'].includes(note.kind)).map((note, index) => [note.id, { kind: note.kind, id: index + 1 }]));
  const revisionIds = new Map();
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
    const pieces = String(text).split(/(\t|\r\n|\n|\r)/);
    return el('r', el('rPr', properties) + pieces.filter(Boolean).map(piece => piece === '\t' ? '<w:tab/>' : /^[\r\n]+$/.test(piece) ? '<w:br/>' : `<w:${type} xml:space="preserve">${esc(piece)}</w:${type}>`).join(''));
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
    if (node.type === 'image') return image(node);
    if (node.type === 'wordTextBox') return textBox(attrs);
    if (node.type === 'wordGroup') {
      const id=++drawingId;
      return el('r',writeLegacyGroup(attrs,id,nativeWriter)||writeWordGroup(attrs,id,encodeGroupMember));
    }
    if (node.type === 'wordSmartArt') return el('r',writeSmartArt(attrs,++drawingId,nativeWriter));
    if (node.type === 'wordOle') return el('r',writeOleObject(attrs,++drawingId,nativeWriter));
    if (node.type === 'hardBreak') return '<w:r><w:br/></w:r>';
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
      const cached = runs(attrs.value || '', properties);
      return isSupportedField(attrs.instruction) ? `<w:fldSimple w:instr=" ${esc(attrs.instruction)} ">${cached}</w:fldSimple>` : cached;
    }
    if (node.type === 'footnote') {
      const note = noteIds.get(attrs.id);
      return note ? `<w:r><w:rPr>${w('rStyle', `${note.kind === 'footnote' ? 'Footnote' : 'Endnote'}Reference`)}</w:rPr><w:${note.kind}Reference w:id="${note.id}"/></w:r>` : '';
    }
    return node.type === 'text' ? runs(node.text, properties, revision?.kind === 'delete' ? 'delText' : 't') : '';
  }

  function inline(node) {
    const marks = new Map((node.marks || []).map(mark => [mark.type, mark.attrs || {}]));
    const style = marks.get('textStyle') || {};
    const font = style.fontFamily ? `<w:rFonts w:ascii="${esc(style.fontFamily)}" w:hAnsi="${esc(style.fontFamily)}" w:eastAsia="${esc(style.fontFamily)}"/>` : '';
    const size = parseFloat(style.fontSize) * (String(style.fontSize).endsWith('px') ? 0.75 : 1);
    const high = marks.get('highlight')?.color;
    const highName = Object.keys(highlightColors).find(key => highlightColors[key] === high?.toLowerCase());
    const shade = color(high) || color(style.backgroundColor);
    const properties = font + (marks.has('bold') ? '<w:b/>' : '') + (marks.has('italic') ? '<w:i/>' : '') + (marks.has('strike') ? '<w:strike/>' : '') +
      w('color', color(style.color)) + w('spacing', float(style.letterSpacing) == null ? null : pts(style.letterSpacing)) +
      (Number.isFinite(size) && size > 0 ? w('sz', Math.round(size * 2)) + w('szCs', Math.round(size * 2)) : '') + w('highlight', highName) +
      (marks.has('underline') ? w('u', 'single') : '') + (!highName && shade ? `<w:shd w:val="clear" w:color="auto" w:fill="${shade}"/>` : '') +
      (marks.has('characterBorder') ? '<w:bdr w:val="single" w:sz="4" w:space="0" w:color="auto"/>' : '') +
      w('vertAlign', marks.has('subscript') ? 'subscript' : marks.has('superscript') ? 'superscript' : null);
    const revision = marks.get('revision');
    let result = encodeInline(node, properties, revision);
    if (revision && result && node.type !== 'bookmark') {
      if (!revisionIds.has(revision.id)) revisionIds.set(revision.id, revisionIds.size + 100);
      const tag = revision.kind === 'delete' ? 'del' : 'ins';
      const authored = ` w:author="${esc(revision.author || '作者')}"`;
      const dated = revision.date ? ` w:date="${esc(revision.date)}"` : '';
      result = `<w:${tag} w:id="${revisionIds.get(revision.id)}"${authored}${dated}>${result}</w:${tag}>`;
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

  function closeComment(id) {
    return `<w:commentRangeEnd w:id="${id}"/><w:r><w:commentReference w:id="${id}"/></w:r>`;
  }

  function displayInline(nodes) {
    let output = '';
    for (const node of nodes) {
      const ids = commentMarks(node);
      for (const id of ids) if (commentRanges.get(id).first === node) output += `<w:commentRangeStart w:id="${id}"/>`;
      output += inline(node);
      for (const id of ids.reverse()) if (commentRanges.get(id).last === node) output += closeComment(id);
    }
    return output;
  }

  function p(node, number, section = '') {
    const a = node.attrs || {};
    const generatedStyle = node.type === 'heading' ? `Heading${a.level || 1}` : ({ title: 'Title', subtitle: 'Subtitle', caption: 'Caption', quote: 'Quote' })[a.paragraphStyle];
    const style = a.wordStyleId || generatedStyle;
    const line = a.lineSpacingPoints > 0 && ['exact','atLeast'].includes(a.lineSpacingRule)
      ? ` w:line="${pts(a.lineSpacingPoints)}" w:lineRule="${a.lineSpacingRule}"`
      : a.lineHeight == null ? '' : ` w:line="${Math.round(a.lineHeight * 240)}" w:lineRule="auto"`;
    const spacing = [a.spaceBefore == null ? '' : ` w:before="${pts(a.spaceBefore)}"`, a.spaceAfter == null ? '' : ` w:after="${pts(a.spaceAfter)}"`, line].join('');
    const indent = [a.indentLeft == null ? '' : ` w:left="${pts(a.indentLeft)}"`, a.indentRight == null ? '' : ` w:right="${pts(a.indentRight)}"`, a.firstLine == null ? '' : ` w:${a.firstLine < 0 ? 'hanging' : 'firstLine'}="${Math.abs(pts(a.firstLine))}"`].join('');
    const numberXml = number ? `<w:numPr>${w('ilvl', number.level)}${w('numId', number.id)}</w:numPr>` : '';
    const shading = color(a.shade);
    const keep = ['keepNext', 'keepLines', 'pageBreakBefore', 'widowControl'].map(name => a[name] == null ? '' : w(name, a[name] ? 1 : 0)).join('');
    const tab = node.content?.find(item => item.type === 'wordTocTab')?.attrs;
    const tabPosition = float(tab?.position);
    const leader = ['dot','hyphen','underscore','heavy','middleDot'].includes(tab?.leader) ? tab.leader : 'none';
    const tabs = tabPosition == null ? '' : `<w:tabs><w:tab w:val="right" w:leader="${leader}" w:pos="${pts(tabPosition)}"/></w:tabs>`;
    const outline = a.wordOutlineLevel >= 1 && a.wordOutlineLevel <= 9 ? w('outlineLvl',a.wordOutlineLevel-1) : '';
    const markerFonts = a.wordParagraphFonts;
    const western = markerFonts?.latin;
    const eastern = markerFonts?.eastAsia;
    const markerFamily = western || eastern ? `<w:rFonts${western?` w:ascii="${esc(western)}" w:hAnsi="${esc(western)}"`:''}${eastern?` w:eastAsia="${esc(eastern)}"`:''}/>` : '';
    const marker = el('rPr',markerFamily + (a.wordParagraphFontSize > 0 ? w('sz', Math.round(a.wordParagraphFontSize*2)) : ''));
    const properties = w('pStyle', style) + keep + numberXml + (a.suppressLineNumbers==null?'':w('suppressLineNumbers',a.suppressLineNumbers?1:0)) +
      (shading ? `<w:shd w:val="clear" w:fill="${shading}"/>` : '') + (a.direction === 'rtl' ? '<w:bidi/>' : '') +
      tabs + (spacing ? `<w:spacing${spacing}/>` : '') + (indent ? `<w:ind${indent}/>` : '') + w('jc', a.textAlign === 'justify' ? 'both' : a.textAlign) + outline + marker + section;
    const start = a.wordToc?.instruction ? tocFieldStart(a.wordToc.instruction) : '';
    const end = a.wordToc?.end ? tocFieldEnd : '';
    return `<w:p>${el('pPr', properties)}${start}${displayInline(node.content || [])}${end}</w:p>`;
  }

  function table(node) {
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
        const tail = cell.content?.at(-1)?.type === 'paragraph' ? '' : '<w:p/>';
        cellXml.push(`<w:tc>${tc}${blocks(cell.content || [])}${tail}</w:tc>`);
        col += span;
      }
      rowXml.push(`<w:tr>${writeRowAttrs(row.attrs, cells)}${cellXml.join('')}</w:tr>`);
    }
    return `<w:tbl>${writeTableAttrs(node.attrs)}<w:tblGrid>${widths.map(width => `<w:gridCol w:w="${width}"/>`).join('')}</w:tblGrid>${rowXml.join('')}</w:tbl>`;
  }

  const isSection = node => node?.type === 'pageBreak' && node.attrs?.section;

  function encodeSection(node) {
    const layout = node.attrs.section;
    const section = writeSection(layout, createStory, { breakBefore: precedingSectionType });
    precedingSectionType = node.attrs.followingSectionType || layout.followingSectionType || (node.attrs.kind === 'continuousSection' ? 'continuous' : 'nextPage');
    return section;
  }

  function blocks(nodes, depth = 0) {
    let attachedSection = null;
    return nodes.map((node, index) => {
      switch (node.type) {
        case 'paragraph': case 'heading': {
          const following = nodes[index + 1];
          if (!isSection(following)) return p(node);
          attachedSection = following;
          return p(node, null, encodeSection(following));
        }
        case 'blockquote': return (node.content || []).map(item => p({ ...item, attrs: { ...item.attrs, paragraphStyle: 'quote' } })).join('');
        case 'horizontalRule': return '<w:p><w:pPr><w:pBdr><w:bottom w:val="single" w:sz="4" w:space="4" w:color="808080"/></w:pBdr></w:pPr></w:p>';
        case 'pageBreak': {
          if (attachedSection === node) return '';
          if (isSection(node)) return `<w:p><w:pPr>${encodeSection(node)}</w:pPr></w:p>`;
          return `<w:p><w:r><w:br w:type="${node.attrs?.kind === 'column' ? 'column' : 'page'}"/></w:r></w:p>`;
        }
        case 'tableOfContents': return '<w:p><w:r><w:fldChar w:fldCharType="begin" w:dirty="true"/></w:r><w:r><w:instrText xml:space="preserve"> TOC \\o "1-3" \\h \\z \\u </w:instrText></w:r><w:r><w:fldChar w:fldCharType="separate"/></w:r><w:r><w:t>目录</w:t></w:r><w:r><w:fldChar w:fldCharType="end"/></w:r></w:p>';
        case 'table': return table(node);
        case 'bulletList': case 'orderedList': {
          const number = numbering.register(node, depth);
          return (node.content || []).map(item => p(item.content?.[0] || paragraph(), number) + blocks(item.content?.slice(1) || [], depth + 1)).join('');
        }
        default: return node.content ? blocks(node.content, depth) : '';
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
    xml(file, `<w:${tag} ${NS}>${content || '<w:p/>'}</w:${tag}>`, `${CT}${kind}+xml`);
    if (context.rels.length) outputRelationships(file, context);
    const id = addRel(kind, basename, false, mainScope);
    storyFiles.set(key, id);
    return id;
  }

  const layout = normalizeLayout(document.layout);
  const body = blocks(content.content || []);
  const tail = el('p', [...commentIds.values()].filter(id => !commentRanges.has(id)).map(id => `<w:r><w:commentReference w:id="${id}"/></w:r>`).join(''));
  const section = writeSection(layout, createStory, { breakBefore: precedingSectionType });
  xml('word/document.xml', `<w:document ${NS}>${layout.color !== '#ffffff' ? `<w:background w:color="${color(layout.color)}"/>` : ''}<w:body>${body || '<w:p/>'}${tail}${section}</w:body></w:document>`, format === 'docm' ? macroMainType : `${CT}document.main+xml`);
  addRel('styles', 'styles.xml');
  xml('word/styles.xml', makeStyles(document.nativeStyles), `${CT}styles+xml`);
  const numberingPart = numbering.encode(NS);
  if (numberingPart) {
    addRel('numbering', 'numbering.xml');
    xml('word/numbering.xml', numberingPart, `${CT}numbering+xml`);
  }
  const settings = writePageSettings(layout);
  if (settings) {
    addRel('settings', 'settings.xml');
    xml('word/settings.xml', `<w:settings ${NS}>${settings}</w:settings>`, `${CT}settings+xml`);
  }
  if (commentIds.size) {
    addRel('comments', 'comments.xml');
    const items = document.notes.filter(note => commentIds.has(note.id)).map(note => `<w:comment w:id="${commentIds.get(note.id)}" w:author="${esc(note.author || '作者')}"${note.date ? ` w:date="${esc(note.date)}"` : ''}>${note.text.split('\n').map(line => `<w:p>${runs(line)}</w:p>`).join('')}</w:comment>`).join('');
    xml('word/comments.xml', `<w:comments ${NS}>${items}</w:comments>`, `${CT}comments+xml`);
  }
  for (const kind of ['footnote','endnote']) {
    const notes = document.notes.filter(note => note.kind === kind);
    if (!notes.length) continue;
    addRel(`${kind}s`, `${kind}s.xml`);
    const items = notes.map(note => `<w:${kind} w:id="${noteIds.get(note.id).id}">${note.text.split('\n').map((line, index) => `<w:p>${index === 0 ? `<w:r><w:${kind}Ref/></w:r>` : ''}${runs(line)}</w:p>`).join('')}</w:${kind}>`).join('');
    const separators = `<w:${kind} w:type="separator" w:id="-1"><w:p><w:r><w:separator/></w:r></w:p></w:${kind}><w:${kind} w:type="continuationSeparator" w:id="0"><w:p><w:r><w:continuationSeparator/></w:r></w:p></w:${kind}>`;
    xml(`word/${kind}s.xml`, `<w:${kind}s ${NS}>${separators}${items}</w:${kind}s>`, `${CT}${kind}s+xml`);
  }
  if (format === 'docm') writeVbaPackage(document.vbaProject, { parts, types, xml, relationships: mainScope.rels, relationshipPart, packageNamespace: PKG });
  outputRelationships('word/document.xml', mainScope);
  xml('docProps/app.xml', '<Properties xmlns="http://schemas.openxmlformats.org/officeDocument/2006/extended-properties"><Application>Word Electron</Application></Properties>', 'application/vnd.openxmlformats-officedocument.extended-properties+xml');
  xml('docProps/core.xml', `<cp:coreProperties xmlns:cp="http://schemas.openxmlformats.org/package/2006/metadata/core-properties" xmlns:dc="http://purl.org/dc/elements/1.1/"><dc:title>${esc(document.title)}</dc:title><dc:creator>作者</dc:creator></cp:coreProperties>`, 'application/vnd.openxmlformats-package.core-properties+xml');
  const extra = esc(JSON.stringify({ watermark: layout.watermark, theme: layout.theme, resolved: document.notes.filter(note => note.resolved && commentIds.has(note.id)).map(note => `comment-${commentIds.get(note.id)}`) }));
  xml('docProps/custom.xml', `<Properties xmlns="http://schemas.openxmlformats.org/officeDocument/2006/custom-properties" xmlns:vt="http://schemas.openxmlformats.org/officeDocument/2006/docPropsVTypes"><property fmtid="{D5CDD505-2E9C-101B-9397-08002B2CF9AE}" pid="2" name="WordElectronLayout"><vt:lpwstr>${extra}</vt:lpwstr></property></Properties>`, 'application/vnd.openxmlformats-officedocument.custom-properties+xml');
  xml('_rels/.rels', `<Relationships xmlns="${PKG}"><Relationship Id="rId1" Type="${R}/officeDocument" Target="word/document.xml"/><Relationship Id="rId2" Type="${PKG}/metadata/core-properties" Target="docProps/core.xml"/><Relationship Id="rId3" Type="${R}/extended-properties" Target="docProps/app.xml"/><Relationship Id="rId4" Type="${R}/custom-properties" Target="docProps/custom.xml"/></Relationships>`);
  const defaults = Object.entries({ rels: 'application/vnd.openxmlformats-package.relationships+xml', xml: 'application/xml', ...imageTypes }).map(([extension, type]) => `<Default Extension="${extension}" ContentType="${type}"/>`).join('');
  xml('[Content_Types].xml', `<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">${defaults}${types.join('')}</Types>`);
  return zipSync(parts, { level: 3 });
}

function makeStyles(imported) {
  const base = '<w:docDefaults><w:rPrDefault><w:rPr><w:rFonts w:ascii="DengXian" w:hAnsi="DengXian" w:eastAsia="DengXian"/><w:sz w:val="21"/></w:rPr></w:rPrDefault><w:pPrDefault><w:pPr><w:spacing w:after="120" w:line="276" w:lineRule="auto"/></w:pPr></w:pPrDefault></w:docDefaults>';
  const style = (id, name, type, p, r) => `<w:style w:type="${type}" w:styleId="${id}"${id === 'Normal' ? ' w:default="1"' : ''}>${w('name',name)}${id === 'Normal' || type === 'character' ? '' : w('basedOn','Normal')}${el('pPr',p)}${el('rPr',r)}</w:style>`;
  const normal = style('Normal','Normal','paragraph','','');
  const headings = [40, 32, 28, 24, 22, 21].map((size, index) => style(`Heading${index+1}`,`heading ${index+1}`,'paragraph',`<w:keepNext/><w:spacing w:before="240" w:after="100"/>${w('outlineLvl',index)}`,`<w:b/>${w('color','2F5496')}${w('sz',size)}`)).join('');
  const special = style('Title','Title','paragraph','',w('sz','56')) + style('Subtitle','Subtitle','paragraph','',w('color','666666') + w('sz','28')) +
    style('Caption','Caption','paragraph','',w('color','595959') + w('sz','18')) + style('Quote','Quote','paragraph',w('jc','center'),'<w:i/>') +
    style('FootnoteReference','footnote reference','character','',w('vertAlign','superscript')) + style('EndnoteReference','endnote reference','character','',w('vertAlign','superscript'));
  const generated = `<w:styles ${NS}>${base}${normal}${headings}${special}</w:styles>`;
  if (!imported) return generated;
  const parser = new DOMParser();
  const native = parser.parseFromString(imported,'application/xml');
  if (native.documentElement.localName !== 'styles' || native.documentElement.namespaceURI !== W) return generated;
  const nativeEntries = children(native.documentElement,'style');
  const existing = new Set(nativeEntries.map(node => attr(node,'styleId')));
  const hasDefault = nativeEntries.some(node => attr(node,'type') === 'paragraph' && ['1','on','true'].includes(attr(node,'default')));
  const additions = children(parser.parseFromString(generated,'application/xml').documentElement,'style');
  for (const newStyle of additions) {
    const id = attr(newStyle,'styleId');
    if (existing.has(id)) continue;
    const copy = native.importNode(newStyle,true);
    if (id === 'Normal' && hasDefault) copy.removeAttributeNS(W,'default');
    native.documentElement.append(copy);
  }
  return new XMLSerializer().serializeToString(native.documentElement);
}

import { Editor, Extension, Mark, Node, mergeAttributes } from '@tiptap/core';
import StarterKit from '@tiptap/starter-kit';
import { FontFamily, TextStyleKit } from '@tiptap/extension-text-style';
import TextAlign from '@tiptap/extension-text-align';
import Highlight from '@tiptap/extension-highlight';
import Image from '@tiptap/extension-image';
import { TableKit } from '@tiptap/extension-table';
import Subscript from '@tiptap/extension-subscript';
import Superscript from '@tiptap/extension-superscript';
import { NodeSelection, Plugin, PluginKey, TextSelection } from '@tiptap/pm/state';
import { Decoration, DecorationSet } from '@tiptap/pm/view';
import { Mapping, ReplaceStep } from '@tiptap/pm/transform';
import DOMPurify from 'dompurify';
import { DOMSerializer } from '@tiptap/pm/model';
import { TableFormatting, WordTableView } from './table-formatting.js';
import { normalizeCrop } from './graphics.js';
import { WordGroup, WordObjectLayout, WordTextBox, objectAttributes, objectsWithIds, renderObject } from './object-layout.js';
import { WordOle, WordSmartArt } from './word-native-display.js';
import { asianGridRuns } from './page-appearance.js';
import { WordColumns } from './column-layout.js';
import { wordFontCss, wordParagraphFontCss } from './word-typography.js';

const numberAttribute = (name, cssProperty, unit, min, max) => ({
  default: null,
  parseHTML: element => {
    const raw = element.getAttribute(`data-${name.toLowerCase()}`) ?? element.style[cssProperty];
    const value = parseFloat(raw);
    return Number.isFinite(value) && value >= min && value <= max ? value : null;
  },
  renderHTML: attrs => {
    const value = Number(attrs[name]);
    if (attrs[name] === null || !Number.isFinite(value) || value < min || value > max) return {};
    return { [`data-${name.toLowerCase()}`]: value, style: `${cssProperty.replace(/[A-Z]/g, char => `-${char.toLowerCase()}`)}: ${value}${unit}` };
  },
});

function paragraphFlag(name, onStyle, offStyle = '') {
  const key = `data-${name.replace(/[A-Z]/g, letter=>`-${letter.toLowerCase()}`)}`;
  return {
    default: null,
    parseHTML: element => element.hasAttribute(key) ? element.getAttribute(key)==='true' : null,
    renderHTML: attrs => {
      if (attrs[name]===null) return {};
      return { [key]:String(attrs[name]),style:attrs[name]?onStyle:offStyle };
    },
  };
}

const WordParagraph = Extension.create({
  name: 'wordParagraph',
  addGlobalAttributes() {
    return [{
      types: ['paragraph', 'heading'],
      attributes: {
        indentLeft: numberAttribute('indentLeft', 'marginLeft', 'pt', -1584, 1584),
        indentRight: numberAttribute('indentRight', 'marginRight', 'pt', -1584, 1584),
        firstLine: numberAttribute('firstLine', 'textIndent', 'pt', -1584, 1584),
        spaceBefore: numberAttribute('spaceBefore', 'marginTop', 'pt', 0, 1584),
        spaceAfter: numberAttribute('spaceAfter', 'marginBottom', 'pt', 0, 1584),
        lineHeight: numberAttribute('lineHeight', 'lineHeight', '', 0.8, 5),
        lineSpacingPoints: {
          default: null,
          parseHTML: element => Number(element.dataset.wordLineSpacing) || null,
          renderHTML: attrs => {
            const size = Number(attrs.lineSpacingPoints);
            if (!(size > 0 && size <= 1584)) return {};
            const value = attrs.lineSpacingRule === 'atLeast' ? `max(${size}pt,1.15em)` : `${size}pt`;
            return { 'data-word-line-spacing': size, style: `line-height:${value};min-height:${value}` };
          },
        },
        lineSpacingRule: {
          default: null,
          parseHTML: element => ['atLeast','exact'].includes(element.dataset.wordLineRule) ? element.dataset.wordLineRule : null,
          renderHTML: attrs => ['atLeast','exact'].includes(attrs.lineSpacingRule) ? { 'data-word-line-rule':attrs.lineSpacingRule } : {},
        },
        wordParagraphFontSize: numberAttribute('wordParagraphFontSize','fontSize','pt',1,1638),
        wordParagraphFonts: {
          default: null,
          renderHTML: attrs => {
            const font = wordParagraphFontCss(attrs.wordParagraphFonts);
            return font ? { style:`font-family: ${font}` } : {};
          },
        },
        wordStyleId: {
          default: null,
          parseHTML: element => element.dataset.wordStyle || null,
          renderHTML: attrs => attrs.wordStyleId ? { 'data-word-style': attrs.wordStyleId } : {},
        },
        wordOutlineLevel: {
          default: null,
          parseHTML: element => Number(element.dataset.wordOutline) || null,
          renderHTML: attrs => attrs.wordOutlineLevel ? { 'data-word-outline': attrs.wordOutlineLevel } : {},
        },
        wordToc: {
          default: null,
          renderHTML: attrs => {
            if (!attrs.wordToc) return {};
            const stop=attrs.wordToc.tabStop;
            const width=stop-(Number(attrs.indentLeft)||0);
            const fontSize=Number(attrs.wordToc.fontSize);
            const styles=[];
            if (stop>0 && width>0) styles.push(`--word-toc-width:${width}pt`);
            if (fontSize>0 && fontSize<=1638) {
              styles.push(`--word-toc-font:${fontSize}pt`);
              // Word's automatic spacing uses the full single-line height rather than the font's point size.
              if (attrs.lineHeight>0) styles.push(`min-height:${fontSize * 1.3 * attrs.lineHeight}pt`);
            }
            return {
              'data-word-toc-row': String(attrs.wordToc.id),
              ...(styles.length ? { style:styles.join(';') } : {}),
            };
          },
        },
        wordRightTabStop: {
          default: null,
          renderHTML: attrs => {
            const width=Number(attrs.wordRightTabStop)-(Number(attrs.indentLeft)||0);
            return attrs.wordRightTabStop>0 && width>0 ? {
              'data-word-right-tab':'true',style:`--word-right-tab-width:${width}pt`,
            } : {};
          },
        },
        keepNext: paragraphFlag('keepNext','break-after:avoid'),
        keepLines: paragraphFlag('keepLines','break-inside:avoid'),
        pageBreakBefore: paragraphFlag('pageBreakBefore','break-before:page'),
        widowControl: paragraphFlag('widowControl','orphans:2;widows:2','orphans:1;widows:1'),
        suppressLineNumbers: paragraphFlag('suppressLineNumbers',''),
        paragraphStyle: {
          default: null,
          parseHTML: element => element.dataset.paragraphStyle || null,
          renderHTML: attrs => attrs.paragraphStyle ? { 'data-paragraph-style': attrs.paragraphStyle } : {},
        },
        direction: {
          default: null,
          parseHTML: element => element.getAttribute('dir'),
          renderHTML: attrs => ['ltr', 'rtl'].includes(attrs.direction) ? { dir: attrs.direction } : {},
        },
        shade: {
          default: null,
          parseHTML: element => element.style.backgroundColor || null,
          renderHTML: attrs => attrs.shade ? { style: `background-color: ${attrs.shade}` } : {},
        },
      },
    }];
  },
});

const WordRunFont = FontFamily.extend({
  addGlobalAttributes() {
    const [group] = this.parent();
    const inherited = group.attributes.fontFamily;
    return [{...group,attributes:{fontFamily:{
      ...inherited,
      parseHTML: element => element.getAttribute('data-word-font') || inherited.parseHTML(element),
      renderHTML: attrs => {
        const font=wordFontCss(attrs.fontFamily);
        if (!font) return {};
        return {style:`font-family: ${font}`,...(font!==attrs.fontFamily?{'data-word-font':attrs.fontFamily}:{})};
      },
    }}}];
  },
});

const WordCharacterSpacing = Extension.create({
  name: 'wordCharacterSpacing',
  addGlobalAttributes() {
    return [{ types:['textStyle'],attributes:{ letterSpacing:numberAttribute('letterSpacing','letterSpacing','pt',-100,100) } }];
  },
});

const WordCharacterBorder = Mark.create({
  name: 'characterBorder',
  parseHTML: () => [{tag:'span[data-word-character-border]'}],
  renderHTML: () => ['span',{'data-word-character-border':''},0],
});

const WordImage = Image.extend({
  addAttributes() {
    return {
      ...this.parent?.(),
      ...objectAttributes(),
      width: numberAttribute('width', 'width', 'px', 12, 1600),
      height: numberAttribute('height', 'height', 'px', 12, 1600),
      wordCrop: {
        default:null,
        parseHTML: element => {
          const values = element.dataset.wordCrop?.split(',');
          return values?.length===4 ? normalizeCrop(Object.fromEntries(['top','right','bottom','left'].map((side,index)=>[side,Number(values[index])]))) : null;
        },
        renderHTML: attrs => {
          const crop = normalizeCrop(attrs.wordCrop);
          if (!crop) return {};
          const edges = ['top','right','bottom','left'].map(side=>crop[side]);
          return {'data-word-crop':edges.join(','),style:`object-view-box:inset(${edges.map(value=>`${value}%`).join(' ')})`};
        },
      },
      brightness: imageNumber('brightness',-100,100),
      contrast: imageNumber('contrast',-100,100),
      saturation: imageNumber('saturation',0,400),
      transparency: imageNumber('transparency',0,100),
      borderWidth: imageNumber('borderWidth',0,32),
      borderColor: {
        default:null,
        parseHTML: element => /^#[0-9a-f]{6}$/i.test(element.dataset.borderColor || '') ? element.dataset.borderColor : null,
        renderHTML: attrs => attrs.borderColor ? {'data-border-color':attrs.borderColor} : {},
      },
    };
  },
  renderHTML({ HTMLAttributes,node }) {
    const { src, ...attrs } = HTMLAttributes;
    const a = node.attrs;
    const styles = [];
    const effects = [];
    if (Number.isFinite(a.brightness)) effects.push(`brightness(${1+a.brightness/100})`);
    if (Number.isFinite(a.contrast)) effects.push(`contrast(${1+a.contrast/100})`);
    if (Number.isFinite(a.saturation)) effects.push(`saturate(${a.saturation/100})`);
    if (effects.length) styles.push(`filter:${effects.join(' ')}`);
    if (Number.isFinite(a.transparency)) styles.push(`opacity:${1-a.transparency/100}`);
    if (Number.isFinite(a.borderWidth) && a.borderWidth>0 && /^#[0-9a-f]{6}$/i.test(a.borderColor || '')) styles.push(`outline:${a.borderWidth}px solid ${a.borderColor}`);
    const image=['img', mergeAttributes({ src: /^data:image\/(png|jpeg|gif|bmp|webp);base64,/i.test(src || '') ? src : '' }, attrs, {style:styles.join(';')})];
    return renderObject('image',a,image);
  },
});

function imageNumber(key,min,max) {
  const data = `data-${key.replace(/[A-Z]/g,letter=>`-${letter.toLowerCase()}`)}`;
  return {
    default:null,
    parseHTML: element => {
      const value = parseFloat(element.getAttribute(data));
      return Number.isFinite(value) && value>=min && value<=max ? value : null;
    },
    renderHTML: attrs => Number.isFinite(attrs[key]) && attrs[key]>=min && attrs[key]<=max ? {[data]:attrs[key]} : {},
  };
}

const PageBreak = Node.create({
  name: 'pageBreak', group: 'block', atom: true, selectable: true,
  addAttributes() {
    return {
      kind: { default: 'page', parseHTML: element => breakKind(element.dataset.pageBreak), renderHTML: () => ({}) },
      section: { default: null, rendered: false },
      followingSectionType: { default: null, rendered: false },
    };
  },
  parseHTML: () => [{ tag: 'div[data-page-break]' }],
  renderHTML: ({ node }) => ['div', { 'data-page-break': breakKind(node.attrs.kind), class: 'page-break' }],
  addKeyboardShortcuts() {
    const insertBreak=kind=>this.editor.commands.insertContent([{type:'pageBreak',attrs:{kind}}, {type:'paragraph'}]);
    return { 'Mod-Enter':()=>insertBreak('page'), 'Mod-Shift-Enter':()=>insertBreak('column') };
  },
});

const breakKind = kind => ['section', 'continuousSection', 'column'].includes(kind) ? kind : 'page';

const WordNumbering = Extension.create({
  name: 'wordNumbering',
  addGlobalAttributes() {
    return [{ types: ['bulletList', 'orderedList'], attributes: { wordNumbering: { default: null, rendered: false } } }];
  },
});

const CommentAnchor = Mark.create({
  name: 'commentAnchor', inclusive: false, excludes: '',
  addAttributes: () => ({ id: { default: '', parseHTML: element => element.dataset.commentId, renderHTML: attrs => ({ 'data-comment-id': attrs.id }) } }),
  parseHTML: () => [{ tag: 'span[data-comment-id]' }],
  renderHTML: ({ HTMLAttributes }) => ['span', HTMLAttributes, 0],
});

const Revision = Mark.create({
  name: 'revision', inclusive: false,
  addAttributes: () => ({
    id: { default: '', parseHTML: element => element.dataset.revision, renderHTML: attrs => ({ 'data-revision': attrs.id }) },
    kind: { default: 'insert', parseHTML: element => element.dataset.kind, renderHTML: attrs => ({ 'data-kind': attrs.kind }) },
    author: { default: null, parseHTML: element => element.dataset.revisionAuthor || null, renderHTML: attrs => attrs.author ? { 'data-revision-author':attrs.author } : {} },
    date: { default: null, parseHTML: element => element.dataset.revisionDate || null, renderHTML: attrs => attrs.date ? { 'data-revision-date':attrs.date } : {} },
  }),
  parseHTML: () => [{ tag: 'span[data-revision]' }],
  renderHTML: ({ HTMLAttributes }) => ['span', HTMLAttributes, 0],
});

const Bookmark = Node.create({
  name: 'bookmark', group: 'inline', inline: true, atom: true,
  addAttributes: () => ({
    name: { default: '', parseHTML: element => element.dataset.bookmark, renderHTML: attrs => ({ 'data-bookmark': attrs.name, ...(attrs.edge === 'end' ? {} : { id: attrs.name }) }) },
    edge: { default: 'point', parseHTML: element => element.dataset.bookmarkEdge || 'point', renderHTML: attrs => ({ 'data-bookmark-edge': attrs.edge }) },
  }),
  parseHTML: () => [{ tag: 'span[data-bookmark]' }],
  renderHTML: ({ HTMLAttributes }) => ['span', HTMLAttributes],
});

const MergeField = Node.create({
  name: 'mergeField', group: 'inline', inline: true, atom: true,
  addAttributes: () => ({
    name: { default: '', parseHTML: element => element.dataset.mergeField, renderHTML: attrs => ({ 'data-merge-field': attrs.name }) },
    instruction: { default: null, rendered: false },
  }),
  parseHTML: () => [{ tag: 'span[data-merge-field]' }],
  renderHTML: ({ node, HTMLAttributes }) => ['span', HTMLAttributes, `«${node.attrs.name}»`],
});

const WordField = Node.create({
  name: 'wordField', group: 'inline', inline: true, atom: true,
  addAttributes: () => ({
    instruction: { default: '', parseHTML: element => element.dataset.wordField, renderHTML: attrs => ({ 'data-word-field': attrs.instruction }) },
    value: { default: '', parseHTML: element => element.textContent, rendered: false },
  }),
  parseHTML: () => [{ tag: 'span[data-word-field]' }],
  renderHTML: ({ node, HTMLAttributes }) => ['span', HTMLAttributes, node.attrs.value],
  renderText: ({ node }) => node.attrs.value,
});

const Footnote = Node.create({
  name: 'footnote', group: 'inline', inline: true, atom: true,
  addAttributes: () => ({
    id: { default: '', parseHTML: element => element.dataset.footnote, renderHTML: attrs => ({ 'data-footnote': attrs.id }) },
    label: { default: '1', parseHTML: element => element.textContent, renderHTML: () => ({}) },
  }),
  parseHTML: () => [{ tag: 'sup[data-footnote]' }],
  renderHTML: ({ node, HTMLAttributes }) => ['sup', HTMLAttributes, node.attrs.label],
});

export function getHeadings(doc, upto = 6) {
  const headings = [];
  doc.descendants((node, pos) => {
    if (node.type.name === 'table' || node.attrs.wordToc) return false;
    const level = node.attrs.wordOutlineLevel ?? (node.type.name === 'heading' ? node.attrs.level : null);
    if (!level || level > upto) return;
    const text = node.textBetween(0,node.content.size,'',leaf=>leaf.type.name==='wordField' ? leaf.attrs.value : '');
    if (text.trim()) headings.push({ text, level, pos });
    return false;
  });
  return headings;
}

const WordTocTab = Node.create({
  name: 'wordTocTab', group: 'inline', inline: true, atom: true, selectable: false,
  addAttributes: () => ({
    leader: { default: 'dot' },
    position: { default: null, rendered: false },
  }),
  parseHTML: () => [{ tag: 'span[data-word-toc-tab]' }],
  renderHTML: ({ node }) => ['span', { 'data-word-toc-tab': node.attrs.leader, 'aria-hidden':'true' }],
  renderText: () => '\t',
});

const TableOfContents = Node.create({
  name: 'tableOfContents', group: 'block', atom: true,
  parseHTML: () => [{ tag: 'div[data-toc]' }],
  renderHTML: () => ['div', { 'data-toc': '', class: 'word-toc' }],
  addNodeView() {
    return ({ editor }) => {
      const dom = document.createElement('div');
      dom.className = 'word-toc';
      dom.contentEditable = 'false';
      let previous;
      const draw = () => {
        const headings = getHeadings(editor.state.doc, 3);
        const key = JSON.stringify(headings);
        if (previous === key) return;
        previous = key;
        const title = Object.assign(document.createElement('strong'), { textContent: '目录' });
        dom.replaceChildren(title);
        for (const item of headings) {
          const button = Object.assign(document.createElement('button'), { type: 'button', textContent: item.text });
          button.style.paddingLeft = `${(item.level - 1) * 16}px`;
          button.onclick = () => editor.chain().setTextSelection(item.pos + 1).focus().scrollIntoView().run();
          dom.append(button);
        }
        if (!headings.length) dom.append(Object.assign(document.createElement('p'), { textContent: '应用标题样式后，目录将在此处显示。' }));
      };
      editor.on('update', draw);
      queueMicrotask(draw);
      return { dom, ignoreMutation: () => true, stopEvent: () => true, destroy: () => editor.off('update', draw) };
    };
  },
});

const searchKey = new PluginKey('wordSearch');
const SearchDecoration = Extension.create({
  name: 'wordSearch',
  addProseMirrorPlugins() {
    return [new Plugin({
      key: searchKey,
      state: {
        init: () => DecorationSet.empty,
        apply(transaction, previous) {
          const search = transaction.getMeta(searchKey);
          if (!search) return previous.map(transaction.mapping, transaction.doc);
          return DecorationSet.create(transaction.doc, search.items.map(({ from, to }, index) =>
            Decoration.inline(from, to, { class: index === search.active ? 'search-hit current' : 'search-hit' })));
        },
      },
      props: { decorations: state => searchKey.getState(state) },
    })];
  },
});

export function findText(doc, value, matchCase) {
  if (!value) return [];
  const expression = new RegExp(value.replace(/[.*+?^${}()|[\]\\]/g, '\\$&'), matchCase ? 'gu' : 'giu');
  const results = [];
  doc.descendants((node, pos) => {
    if (!node.isTextblock || results.length >= 5000) return;
    const text = node.content.content.map(child => child.isText ? child.text : '\ufffc').join('');
    for (const match of text.matchAll(expression)) {
      results.push({ from: pos + 1 + match.index, to: pos + 1 + match.index + match[0].length, context: text });
      if (results.length >= 5000) break;
    }
    return false;
  });
  return results;
}

export function highlightSearch(editor, items, active) {
  editor.view.dispatch(editor.state.tr.setMeta(searchKey, { items, active }));
}

const pageKey = new PluginKey('wordPages');
const tableHeaderIds = new WeakMap();
let nextTableHeaderId = 0;

function repeatTableHeader(row) {
  if (row.attrs.repeatHeader != null) return row.attrs.repeatHeader;
  return Boolean(row.childCount && row.content.content.every(cell=>cell.type.name==='tableHeader'));
}

function repeatedHeaderRow(view, node) {
  const document = view.dom.ownerDocument;
  const row = DOMSerializer.fromSchema(view.state.schema).serializeNode(node,{document});
  row.classList.add('word-table-repeat-row');
  row.contentEditable = 'false';
  row.setAttribute('aria-hidden','true');
  row.inert = true;
  row.querySelectorAll('[id]').forEach(element=>element.removeAttribute('id'));
  return row;
}

const PageSpacers = Extension.create({
  name: 'wordPages',
  addProseMirrorPlugins() {
    return [new Plugin({
      key: pageKey,
      state: {
        init: () => ({ key:'', decorations:DecorationSet.empty }),
        apply(transaction, previous) {
          const layout = transaction.getMeta(pageKey);
          if (!layout) return { key:transaction.docChanged ? '' : previous.key, decorations:previous.decorations.map(transaction.mapping,transaction.doc) };
          const decorations = layout.gaps.flatMap(({ from, to, height, columns, headers }) => {
            if (to) return [Decoration.node(from,to,{ class:'paginated-break', style:`height:${height}px` })];
            const spacer = Decoration.widget(from,() => {
              const spacer = document.createElement(columns ? 'tr' : 'div');
              spacer.className = columns ? 'word-table-page-gap' : 'page-spacer';
              spacer.contentEditable = 'false';
              spacer.setAttribute('aria-hidden','true');
              const spacing = columns ? spacer.insertCell() : spacer;
              if (columns) spacing.colSpan = columns;
              spacing.style.height = `${height}px`;
              return spacer;
            },{ side:-headers.length-1,key:`page-${from}-${height}-${headers.length}`,ignoreSelection:true });
            return [spacer,...headers.map(({node,id},index)=>Decoration.widget(from,view=>repeatedHeaderRow(view,node),{
              side:index-headers.length,key:`table-header-${from}-${id}`,ignoreSelection:true,
            }))];
          });
          for (const [from,to] of layout.flipped) decorations.push(Decoration.node(from,to,{class:'word-even-page'}));
          for (const [from,to] of layout.gridRuns) decorations.push(Decoration.inline(from,to,{class:'word-grid-cjk'}));
          return { key:layout.key,decorations:DecorationSet.create(transaction.doc,decorations) };
        },
      },
      props: { decorations: state => pageKey.getState(state).decorations },
    })];
  },
});

function measuredTableRows(view, table, position, wrapper, zoom) {
  const entries = [];
  const headers = [];
  const box = wrapper.getBoundingClientRect();
  let occupiedUntil = 0;
  let first = null;
  let last = null;
  let columns = 0;
  table.forEach((row, offset, index) => {
    const from = position+1+offset;
    const element = view.nodeDOM(from);
    if (!(element instanceof HTMLTableRowElement)) return;
    const bounds = element.getBoundingClientRect();
    first ||= bounds;
    last = bounds;
    let width = 0;
    for (const cell of element.cells) {
      occupiedUntil = Math.max(occupiedUntil,index+cell.rowSpan);
      width += cell.colSpan;
    }
    columns = Math.max(columns,width);
    const size = bounds.height/zoom;
    if (headers.length===index && repeatTableHeader(row)) {
      if (!tableHeaderIds.has(row)) tableHeaderIds.set(row,++nextTableHeaderId);
      headers.push({ node:row, id:tableHeaderIds.get(row), size });
    }
    entries.push({ from, index, size, lastOfGroup: occupiedUntil<=index+1 });
  });
  if (entries.length !== table.childCount || !entries.length) return null;
  const groups = [];
  let group;
  for (const entry of entries) {
    group ||= { from:entry.from, index:entry.index, size:0, columns };
    group.size += entry.size;
    if (entry.lastOfGroup) { groups.push(group); group=null; }
  }
  if (group) groups.push(group);
  groups[0].size += Math.max(0,first.top-box.top)/zoom;
  groups.at(-1).size += Math.max(0,box.bottom-last.bottom)/zoom;
  // A merge crossing the boundary between the header and body cannot be repeated.
  const firstBodyGroup = groups.findIndex(group=>group.index===headers.length);
  return { groups, headers:firstBodyGroup>0?headers:[], firstBodyGroup };
}

export function paginateEditor(editor, metrics, snapCharacters = false) {
  const gaps = [];
  const flipped = [];
  const gridRuns = [];
  let pages = 1;
  let continuous = !metrics;
  if (metrics) {
    const { pageHeight, top, bottom, zoom, gap } = metrics;
    const height = pageHeight - top - bottom - 2;
    let remaining = height;
    const blocks = [];
    editor.state.doc.forEach((node,start) => {
      const element = editor.view.nodeDOM(start);
      if (!element?.getBoundingClientRect) return;
      const isBreak = node.type.name === 'pageBreak' && !['column', 'continuousSection'].includes(node.attrs.kind);
      const css = getComputedStyle(element);
      const table = node.type.name === 'table' ? measuredTableRows(editor.view,node,start,element,zoom) : null;
      const inside = table ? table.groups.reduce((sum,row)=>sum+row.size,0) : element.getBoundingClientRect().height/zoom;
      const blockSize = isBreak ? 0 : inside + (parseFloat(css.marginTop) || 0) + (parseFloat(css.marginBottom) || 0);
      blocks.push({ node,start,isBreak,blockSize,table });
    });
    const addGap = (from,to=null,columns=null,headers=[]) => {
      const size = Math.round((remaining+pageHeight-height+gap)*100)/100;
      gaps.push({ from,to,height:size,columns,headers });
      pages++;
      remaining=height-headers.reduce((sum,row)=>sum+row.size,0);
    };
    for (const [index,{node,start,isBreak,blockSize,table}] of blocks.entries()) {
      if (table && blockSize > remaining+1) {
        const {groups:rows,headers,firstBodyGroup}=table;
        if (rows.some(row=>row.size>height)) { continuous=true; break; }
        const headerSize = headers.reduce((sum,row)=>sum+row.size,0);
        if (headers.length && remaining<height-1) {
          const firstSize = rows.slice(0,firstBodyGroup+1).reduce((sum,row)=>sum+row.size,0);
          if (firstSize<=height && firstSize>remaining+1) addGap(start);
        }
        for (const [offset,row] of rows.entries()) {
          if (remaining+1<row.size) {
            if (offset) {
              const repeat = offset>=firstBodyGroup && row.size+headerSize<=height+1 ? headers : [];
              addGap(row.from,null,row.columns,repeat);
            }
            else addGap(start);
          }
          remaining -= row.size;
        }
        continue;
      }
      if (blockSize > height) { continuous = true; break; }
      let groupSize = blockSize;
      for (let next=index; blocks[next]?.node.attrs.keepNext && blocks[next+1] && !blocks[next+1].isBreak; next++) {
        if (blocks[next+1].node.attrs.pageBreakBefore) break;
        groupSize += blocks[next+1].blockSize;
      }
      if (groupSize>height) groupSize=blockSize;
      if (isBreak || (node.attrs.pageBreakBefore && remaining<height-1) || remaining + 1 < groupSize) addGap(start,isBreak ? start+node.nodeSize : null);
      if (metrics.flipMargins && pages%2===0 && !isBreak) flipped.push([start,start+node.nodeSize]);
      remaining -= blockSize;
    }
  }
  if (continuous) {
    gaps.length=0;
    flipped.length=0;
  }
  if (snapCharacters) editor.state.doc.descendants((node,pos)=>{
    if (!node.isText) return;
    for (const run of asianGridRuns(node.text)) gridRuns.push([pos+run.index,pos+run.index+run[0].length]);
  });
  const key = JSON.stringify([gaps.map(({headers,...gap})=>[gap,headers.map(header=>header.id)]),flipped,gridRuns]);
  if (pageKey.getState(editor.state).key !== key) editor.view.dispatch(editor.state.tr.setMeta(pageKey,{key,gaps,flipped,gridRuns}).setMeta('addToHistory',false));
  return continuous ? null : pages;
}

export function replaceMatches(editor, replacements, value) {
  const transaction = editor.state.tr;
  for (const { from, to } of [...replacements].reverse()) {
    if (!value) { transaction.delete(from,to); continue; }
    const resolved = transaction.doc.resolve(from);
    const marks = resolved.nodeAfter?.marks || resolved.marks();
    transaction.replaceWith(from,to,editor.schema.text(value,marks));
  }
  editor.view.dispatch(transaction.scrollIntoView());
}

function inlineChanges(transactions, before) {
  const mapping = new Mapping();
  const matches = [];
  for (const transaction of transactions) {
    const editable = !transaction.getMeta('skipRevision') && !transaction.getMeta('history$') && !transaction.getMeta('preventUpdate');
    for (const [index, step] of transaction.steps.entries()) {
      mapping.appendMap(step.getMap());
      if (!editable || !(step instanceof ReplaceStep) || step.slice.openStart || step.slice.openEnd) continue;
      const previous = transaction.docs[index];
      const start = previous.resolve(step.from), end = previous.resolve(step.to);
      if (!start.sameParent(end) || !start.parent.isTextblock || step.slice.content.content.some(node=>!node.isInline)) continue;
      matches.push({ step,mappedFrom:mapping.maps.length,removed:previous.slice(step.from,step.to).content.content,
        backspace:index===0 && transaction.before===before.doc && before.selection.empty && before.selection.from===step.to && step.to>step.from && !step.slice.size });
    }
  }
  return matches.map(({step,mappedFrom,removed,backspace})=>{
    const after = mapping.slice(mappedFrom);
    return {
      from:after.map(step.from,1),
      to:after.map(step.from+step.slice.size,-1),
      anchor:after.map(step.from,-1),
      removed,
      backspace,
    };
  });
}

function sameEditorAddition(type, node, author) {
  const prior = node && type.isInSet(node.marks);
  if (!prior || prior.attrs.kind!=='insert' || prior.attrs.author!==author) return null;
  return Date.now()-Date.parse(prior.attrs.date)<60000 ? prior : null;
}

const TrackTyping = Extension.create({
  name: 'wordTrackTyping',
  addOptions: () => ({ enabled: () => false, author:()=> '作者' }),
  addProseMirrorPlugins() {
    const options = this.options;
    return [new Plugin({
      appendTransaction(transactions, previous, state) {
        if (!options.enabled()) return null;
        const changes = inlineChanges(transactions,previous);
        if (!changes.length) return null;
        const next = state.tr.setMeta('skipRevision',true);
        const revision = state.schema.marks.revision;
        const author = options.author();
        const date = new Date().toISOString();
        const makeMarker = kind => revision.create({id:crypto.randomUUID(),kind,author,date});
        for (const { from,to } of changes) {
          if (from>=to) continue;
          const left = next.doc.resolve(from).nodeBefore;
          const right = next.doc.resolve(to).nodeAfter;
          const mark = sameEditorAddition(revision,left,author) || sameEditorAddition(revision,right,author) || makeMarker('insert');
          next.addMark(from,to,mark);
        }
        for (const { anchor,removed,backspace } of changes.sort((a,b)=>b.anchor-a.anchor)) {
          if (!removed.length) continue;
          const position = next.mapping.map(anchor,-1);
          if (!next.doc.resolve(position).parent.isTextblock) continue;
          const marker = makeMarker('delete');
          const retained = [];
          for (const node of removed) {
            const prior = revision.isInSet(node.marks);
            if (prior?.attrs.kind==='insert') continue;
            retained.push(prior ? node : node.mark(marker.addToSet(node.marks)));
          }
          if (!retained.length) continue;
          next.insert(position,retained);
          if (backspace) next.setSelection(TextSelection.create(next.doc,position));
        }
        return next.docChanged ? next : null;
      },
    })];
  },
});

export function applyRevisions(editor, keep, onlyId) {
  const changes = [];
  editor.state.doc.descendants((node, pos) => {
    const mark = node.marks.find(value => value.type.name === 'revision');
    if (mark && (!onlyId || mark.attrs.id === onlyId)) changes.push({ mark, from: pos, to: pos + node.nodeSize });
  });
  const transaction = editor.state.tr.setMeta('skipRevision', true);
  for (const { mark, from, to } of changes.reverse()) {
    if ((mark.attrs.kind === 'insert') === keep) transaction.removeMark(from, to, mark);
    else transaction.delete(from, to);
  }
  if (transaction.docChanged) editor.view.dispatch(transaction);
  return changes.length;
}

export function createEditor(element, content, callbacks) {
  return new Editor({
    element, content:objectsWithIds(content), enableContentCheck: true,
    extensions: [StarterKit.configure({ link: { openOnClick: false, autolink: true, defaultProtocol: 'https' } }),
      TextStyleKit.configure({ lineHeight: false, fontFamily: false }), WordRunFont, TextAlign.configure({ types: ['heading', 'paragraph'] }), Highlight.configure({ multicolor: true }),
      WordImage.configure({ inline: true, allowBase64: true }), WordTextBox, WordGroup, WordSmartArt, WordOle, TableKit.configure({ table: { resizable: true, View: WordTableView } }),
      Subscript, Superscript, WordParagraph, WordCharacterSpacing, WordCharacterBorder, WordNumbering, TableFormatting, PageBreak, CommentAnchor, Revision, Bookmark, Footnote, MergeField, WordField, TableOfContents, WordTocTab, SearchDecoration, PageSpacers, WordColumns,
      TrackTyping.configure({ enabled:callbacks.trackTyping, author:callbacks.revisionAuthor || (()=>'作者') }), WordObjectLayout],
    editorProps: {
      attributes: { class: 'document', 'aria-label': '文档正文', spellcheck: 'true' },
      transformPastedHTML(html) { return DOMPurify.sanitize(html); },
      handleDoubleClickOn(view,_pos,node,nodePos,_event,direct) {
        if (!direct||node.type.name!=='wordTextBox'||!callbacks.editable()||!callbacks.editTextBox) return false;
        view.dispatch(view.state.tr.setSelection(NodeSelection.create(view.state.doc,nodePos)));
        callbacks.editTextBox();
        return true;
      },
      handleClick(_view, _pos, event) {
        const link = event.target.closest('a[href]');
        if (link && (event.ctrlKey || event.metaKey || !callbacks.editable())) {
          const target = link.getAttribute('href');
          if (target.startsWith('#')) document.getElementById(target.slice(1))?.scrollIntoView({ block: 'center' });
          else callbacks.openLink(target);
          return true;
        }
        return false;
      },
    },
    onUpdate: callbacks.update,
    onSelectionUpdate: callbacks.selection,
  });
}

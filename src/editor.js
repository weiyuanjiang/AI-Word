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
import { AddMarkStep, Mapping, RemoveMarkStep, ReplaceStep } from '@tiptap/pm/transform';
import DOMPurify from 'dompurify';
import { DOMSerializer, Mark as ProseMirrorMark } from '@tiptap/pm/model';
import { TableFormatting, WordTableView } from './table-formatting.js';
import { normalizeCrop } from './graphics.js';
import { WordGroup, WordObjectLayout, WordTextBox, objectAttributes, objectsWithIds, renderObject } from './object-layout.js';
import { WordChart, WordInk, WordModel3D, WordOle, WordSmartArt } from './word-native-display.js';
import { asianGridRuns, wordInlineLayoutRuns, wordSectionFlow } from './page-appearance.js';
import { WordColumns } from './column-layout.js';
import { wordFontCss, wordParagraphFontCss } from './word-typography.js';
import { FormattingMarks } from './formatting-marks.js';
import { WordUnderline } from './word-underline.js';
import { WordTextEffects } from './word-text-effects.js';
import { RibbonPreview } from './ribbon-preview.js';
import { bulletPresets, multilevelPresets, numberingPresets } from './list-presets.js';
import { paragraphBorderCss } from './paragraph-borders.js';
import { fieldName, isWordReferenceMark, mergedCharacterText } from './word-fields.js';
import { wordDirectorySettings } from './word-toc.js';
import { blockRevisionHTML, comparisonBlockTypes, wordBlockRevision } from './word-comparison-state.js';
import { applyWordStoryVersion, wordReferenceChanges } from './word-reference-comparison.js';
import { WordEquation } from './word-equation-tools.js';
import { WordContentControl } from './word-content-control-tools.js';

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
      types:['hardBreak'],
      attributes:{
        /** @brief 保留 Word 的自动换行符及清除浮动对象的方向。 */
        wordBreakClear:{
          default:null,
          parseHTML:element=>element.dataset.wordBreakClear||null,
          renderHTML:attrs=>{
            /// CSS 的 both 对应 OOXML 的 all，普通换行符沿用浏览器默认布局。
            const clear=attrs.wordBreakClear;
            return ['all','left','right'].includes(clear)?
              {'data-word-break-clear':clear,style:'clear:'+(clear==='all'?'both':clear)}:{};
          },
        },
      },
    },{
      types: ['paragraph', 'heading'],
      attributes: {
        indentLeft: numberAttribute('indentLeft', 'marginLeft', 'pt', -1584, 1584),
        indentRight: numberAttribute('indentRight', 'marginRight', 'pt', -1584, 1584),
        firstLine: numberAttribute('firstLine', 'textIndent', 'pt', -1584, 1584),
        spaceBefore: numberAttribute('spaceBefore', 'marginTop', 'pt', 0, 1584),
        spaceAfter: numberAttribute('spaceAfter', 'marginBottom', 'pt', 0, 1584),
        /** @brief 用当前排版后的行高计算段落前后的行单位间距。 */
        spaceBeforeLines: numberAttribute('spaceBeforeLines', 'marginTop', 'lh', 0, 300),
        spaceAfterLines: numberAttribute('spaceAfterLines', 'marginBottom', 'lh', 0, 300),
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
        /** @brief 分散对齐保留 Word 的独立对齐类型，并拉伸最后一行。 */
        wordDistributed: paragraphFlag('wordDistributed','text-align-last:justify'),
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
        /** @brief 在段落上显示和保存与 Word 兼容的边框定义。 */
        paragraphBorders: {
          default:null,
          parseHTML:element=>{
            /// 复制粘贴时从段落自身的数据属性恢复边框。
            try { return JSON.parse(element.dataset.paragraphBorders || 'null'); } catch { return null; }
          },
          renderHTML:attrs=>{
            /// 无边框时不添加额外的样式或数据属性。
            if (!attrs.paragraphBorders) return {};
            const style=paragraphBorderCss(attrs.paragraphBorders);
            return { 'data-paragraph-borders':JSON.stringify(attrs.paragraphBorders),...(style?{style}: {}) };
          },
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
    return [{ types:['textStyle'],attributes:{ letterSpacing:numberAttribute('letterSpacing','letterSpacing','pt',-100,100),
      /** @brief 将字符样式的原生标识随一般文字格式保留。 */
      wordRunStyleId:{
        default:null,
        parseHTML:element=>element.getAttribute('data-word-run-style'),
        renderHTML:attrs=>attrs.wordRunStyleId?{'data-word-run-style':attrs.wordRunStyleId}:{},
      },
      /** @brief 保留 Word 字符缩放百分比并应用到文字预览。 */
      textScale:numberAttribute('textScale','fontStretch','%',1,600),
      /** @brief 用紧凑的两行预览展示 Word 双行合一文字。 */
      eastAsianCombine:{
        default:null,
        parseHTML:element=>{
          /// 从复制的文本中恢复双行合一的设置。
          try { return JSON.parse(element.dataset.eastAsianCombine || 'null'); } catch { return null; }
        },
        renderHTML:attrs=>{
          /// 按文字长度分配两行宽度，文档中仍保留完整原文。
          const layout=attrs.eastAsianCombine;
          if (!layout || typeof layout!=='object') return {};
          const width=Math.max(1,Math.min(24,Math.ceil((Number(layout.count)||2)/2)*0.55));
          return {'data-east-asian-combine':JSON.stringify(layout),'data-east-asian-brackets':layout.brackets || 'none',
            style:`position:relative;display:inline-block;vertical-align:middle;font-size:0.55em;line-height:1;white-space:normal;word-break:break-all;width:${width}em`};
        },
      },
      /** @brief 在横排文档中预览 Word 的纵横混排文字。 */
      eastAsianVertical:{
        default:null,
        parseHTML:element=>{
          /// 复制时恢复方向和适应行宽选项。
          try { return JSON.parse(element.dataset.eastAsianVertical || 'null'); } catch { return null; }
        },
        renderHTML:attrs=>attrs.eastAsianVertical ? {'data-east-asian-vertical':JSON.stringify(attrs.eastAsianVertical),
          style:'display:inline-block;writing-mode:vertical-rl;text-orientation:sideways;vertical-align:middle'} : {},
      },
      /** @brief 以固定宽度显示经过“调整宽度”的文字。 */
      wordFitText:{
        default:null,
        parseHTML:element=>{
          /// 复制时恢复文字宽度和 Word 标识。
          try { return JSON.parse(element.dataset.wordFitText || 'null'); } catch { return null; }
        },
        renderHTML:attrs=>{
          /// 限定宽度范围，并让文字分散填充指定宽度。
          const fit=attrs.wordFitText;
          const width=Number(fit?.width);
          if (!(width>0 && width<=1584)) return {};
          /// 原生 Word 的多个连续文字段已包含各自字符间距，避免重复应用完整宽度。
          if (fit.imported) return {'data-word-fit-text':JSON.stringify(fit)};
          return {'data-word-fit-text':JSON.stringify(fit),style:`display:inline-block;width:${width}pt;text-align:justify;text-align-last:justify`};
        },
      },
    } }];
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
  /// 分页与分节在原始及修订视图中参与同样的区块筛选。
  renderHTML: ({ node,HTMLAttributes }) => ['div', { ...HTMLAttributes,'data-page-break': breakKind(node.attrs.kind), class: 'page-break' }],
  addKeyboardShortcuts() {
    const insertBreak=kind=>this.editor.commands.insertContent([{type:'pageBreak',attrs:{kind}}, {type:'paragraph'}]);
    return { 'Mod-Enter':()=>insertBreak('page'), 'Mod-Shift-Enter':()=>insertBreak('column') };
  },
});

const breakKind = kind => ['section', 'continuousSection', 'column'].includes(kind) ? kind : 'page';

/** @brief 为列表保留 Word 编号定义和常用项目符号外观。 */
const WordNumbering = Extension.create({
  name: 'wordNumbering',
  /** @brief 在列表节点上声明编号及项目符号属性。 */
  addGlobalAttributes() {
    /// 原生编号定义和项目符号外观分别保存在列表节点上。
    return [
      { types: ['bulletList', 'orderedList'], attributes: { wordNumbering: { default: null, rendered: false },listAlign:{
        default:null,parseHTML:element=>element.dataset.listAlign || null,
        renderHTML:attrs=>['left','center','right'].includes(attrs.listAlign)?{'data-list-align':attrs.listAlign}:{},
      } } },
      { types: ['bulletList'], attributes: { bulletSymbol: { default:null, rendered:false,parseHTML:element=>element.dataset.bulletSymbol || null },
        bulletImage:{default:null,rendered:false,parseHTML:element=>element.dataset.bulletImage || null},
        bulletFont:{default:null,rendered:false,parseHTML:element=>element.dataset.bulletFont || null},bulletStyle: {
        default: null,
        parseHTML: element => element.dataset.bulletStyle || null,
        renderHTML: attrs => {
          /// 仅渲染已知符号或经过限制的自定义符号，保留原始列表内容。
          const symbol=attrs.bulletSymbol || bulletPresets[attrs.bulletStyle]?.symbol || '';
          if (!symbol || [...symbol].length>4 || /[\r\n\\]/.test(symbol)) return {};
          /// 图片项目符号使用安全的数据图片地址，并在复制粘贴时保留。
          if (attrs.bulletStyle==='picture' && /^data:image\/(png|jpeg|gif|bmp);base64,[a-z\d+/=]+$/i.test(attrs.bulletImage||'')) {
            return {'data-bullet-style':'picture','data-bullet-image':attrs.bulletImage,style:`list-style-image:url("${attrs.bulletImage}")`};
          }
          const font=typeof attrs.bulletFont==='string' && attrs.bulletFont.length<=100 && !/[\r\n\\]/.test(attrs.bulletFont)?attrs.bulletFont:null;
          return { 'data-bullet-style':attrs.bulletStyle,'data-bullet-symbol':symbol,...(font?{'data-bullet-font':font}:{}),
            style:`list-style-type:${JSON.stringify(symbol+' ')}${font?`;--word-bullet-font:${JSON.stringify(font)}`:''}` };
        },
      } } },
      { types:['orderedList'], attributes:{ multilevelId:{default:null,rendered:false},multilevelStyle:{
        default:null,
        parseHTML:element=>multilevelPresets[element.dataset.multilevelStyle] ? element.dataset.multilevelStyle : null,
        renderHTML:attrs=>multilevelPresets[attrs.multilevelStyle] ? { 'data-multilevel-style':attrs.multilevelStyle } : {},
      }, numberStyle:{
        default:null,
        parseHTML:element=>numberingPresets[element.dataset.numberStyle] ? element.dataset.numberStyle : null,
        renderHTML:attrs=>numberingPresets[attrs.numberStyle] ? { 'data-number-style':attrs.numberStyle,style:`list-style-type:${numberingPresets[attrs.numberStyle].css}` } : {},
      } } },
    ];
  },
});

const CommentAnchor = Mark.create({
  name: 'commentAnchor', inclusive: false, excludes: '',
  addAttributes: () => ({ id: { default: '', parseHTML: element => element.dataset.commentId, renderHTML: attrs => ({ 'data-comment-id': attrs.id }) } }),
  parseHTML: () => [{ tag: 'span[data-comment-id]' }],
  renderHTML: ({ HTMLAttributes }) => ['span', HTMLAttributes, 0],
});

/** @brief 为编辑事务和撤消历史保留文末节的页面与设计设置。 */
const WordSectionLayout = Extension.create({
  name:'wordSectionLayout',
  addGlobalAttributes() {
    /// 布局通过文档模型保存，在编辑器中作为文档节点的数据属性。
    return [{types:['doc'],attributes:{wordSectionLayout:{default:null,rendered:false}}}];
  },
});

/** @brief 为整段和整张表格保留与行内修订一致的接受、拒绝和显示方式。 */
const WordBlockRevisions = Extension.create({
  name:'wordBlockRevisions',
  addGlobalAttributes() {
    /// 数据属性复用修订显示，解析粘贴内容时验证字段和类型。
    return [{types:['doc'],attributes:{wordReferenceChanges:{default:null,rendered:false}}},
      {types:comparisonBlockTypes,attributes:{wordBlockRevision:{default:null,
      parseHTML:element=>{
        try { return wordBlockRevision(JSON.parse(element.dataset.wordBlockRevision||'null')); }
        catch { return null; }
      },
      renderHTML:attrs=>blockRevisionHTML(attrs.wordBlockRevision),
    }}}];
  },
});

const Revision = Mark.create({
  name: 'revision', inclusive: false,
  addAttributes: () => ({
    id: { default: '', parseHTML: element => element.dataset.revision, renderHTML: attrs => ({ 'data-revision': attrs.id }) },
    kind: { default: 'insert', parseHTML: element => element.dataset.kind, renderHTML: attrs => ({ 'data-kind': attrs.kind }) },
    author: { default: null, parseHTML: element => element.dataset.revisionAuthor || null, renderHTML: attrs => attrs.author ? { 'data-revision-author':attrs.author } : {} },
    date: { default: null, parseHTML: element => element.dataset.revisionDate || null, renderHTML: attrs => attrs.date ? { 'data-revision-date':attrs.date } : {} },
    /// 图片和格式修订保留真实类别以及比较时生成的摘要。
    category: { default:null,parseHTML:element=>element.dataset.revisionCategory||null,renderHTML:attrs=>attrs.category?{'data-revision-category':attrs.category}:{} },
    label: { default:null,parseHTML:element=>element.dataset.revisionLabel||null,renderHTML:attrs=>attrs.label?{'data-revision-label':attrs.label}:{} },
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
    /** @brief 保存合并字符的字体及字号。 */
    mergedFont: { default:null,parseHTML:element=>element.dataset.mergedFont || null,renderHTML:attrs=>attrs.mergedFont?{'data-merged-font':attrs.mergedFont}:{} },
    mergedSize: { default:null,parseHTML:element=>Number(element.dataset.mergedSize) || null,renderHTML:attrs=>attrs.mergedSize?{'data-merged-size':attrs.mergedSize}:{} },
  }),
  parseHTML: () => [{ tag: 'span[data-word-field]' }],
  renderHTML: ({ node, HTMLAttributes }) => {
    /// 隐藏参考条目标记，仅在打开编辑标记时显示；目录输出保留制表符和换行。
    if (isWordReferenceMark(node.attrs.instruction)) return ['span',mergeAttributes(HTMLAttributes,{'data-word-reference-mark':'true'})];
    if (['INDEX','TOA','BIBLIOGRAPHY'].includes(fieldName(node.attrs.instruction))) {
      return ['span',mergeAttributes(HTMLAttributes,{class:'word-reference-result',style:'white-space:pre-wrap;tab-size:5'}),node.attrs.value];
    }
    /// 合并字符采用两行原子节点显示，普通 Word 域保持原有展示方式。
    const merged=mergedCharacterText(node.attrs.instruction);
    if (!merged) return ['span',HTMLAttributes,node.attrs.value];
    const font=typeof node.attrs.mergedFont==='string' && node.attrs.mergedFont.length<=100 && !/[\r\n\\]/.test(node.attrs.mergedFont)?node.attrs.mergedFont:null;
    const size=Number(node.attrs.mergedSize);
    const style=[font?`font-family:${JSON.stringify(font)}`:'',size>0 && size<=300?`font-size:${size}pt`:''].filter(Boolean).join(';');
    return ['span',mergeAttributes(HTMLAttributes,{class:'word-merged-characters',...(style?{style}:{})}),['span',{},merged.upper],['span',{},merged.lower]];
  },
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
  /** @brief 接收当前编辑视图的页码定位能力。 */
  addOptions() { return {pageAt:null}; },
  /** @brief 目录的显示配置随节点保存，并在解析 HTML 片段时恢复。 */
  addAttributes() {
    /// 通过一个结构化属性保留原生大小、页码和前导符选项。
    return {settings:{default:null,parseHTML:element=>{
      try { return wordDirectorySettings(JSON.parse(element.dataset.tocSettings||'null')); }
      catch { return wordDirectorySettings(null); }
    },renderHTML:attrs=>({'data-toc-settings':JSON.stringify(wordDirectorySettings(attrs.settings))})}};
  },
  parseHTML: () => [{ tag: 'div[data-toc]' }],
  renderHTML: ({HTMLAttributes}) => ['div', {...HTMLAttributes,'data-toc':'',class:'word-toc'}],
  addNodeView() {
    const pageAt=this.options.pageAt;
    return ({ editor,node }) => {
      const dom = document.createElement('div');
      dom.className = 'word-toc';
      dom.contentEditable = 'false';
      let settings=wordDirectorySettings(node.attrs.settings);
      let previous;
      const draw = () => {
        /// 根据当前目录级别收集标题和已出现的分页段落。
        const headings=getHeadings(editor.state.doc,settings.levels);
        const breaks=[];
        editor.state.doc.forEach((block,pos)=>{
          if (block.type.name==='pageBreak'&&block.attrs.kind!=='column') breaks.push(pos);
        });
        const pages=settings.pageNumbers?headings.map(item=>pageAt?.(item.pos)||1+breaks.filter(position=>position<item.pos).length):[];
        const key=JSON.stringify([settings,headings,pages]);
        if (previous === key) return;
        previous = key;
        dom.dataset.directoryFormat=settings.format;
        const title=Object.assign(document.createElement('strong'),{textContent:settings.title});
        dom.replaceChildren(title);
        for (const [index,item] of headings.entries()) {
          /// 目录行展示标题和页码，超链接设置控制是否可点击。
          const row=document.createElement(settings.hyperlinks?'button':'div');
          row.className='word-toc-line';
          row.style.paddingLeft=`${(item.level-1)*16}px`;
          row.append(Object.assign(document.createElement('span'),{textContent:item.text}));
          if (settings.hyperlinks) {
            row.type='button';
            row.onclick=()=>editor.chain().setTextSelection(item.pos+1).focus().scrollIntoView().run();
          }
          if (settings.pageNumbers) {
            const leader=document.createElement('i');
            leader.dataset.leader=settings.rightAligned?settings.leader:'near';
            row.append(leader,Object.assign(document.createElement('span'),{textContent:String(pages[index])}));
          }
          dom.append(row);
        }
        if (!headings.length) dom.append(Object.assign(document.createElement('p'), { textContent: '应用标题样式后，目录将在此处显示。' }));
      };
      editor.on('update', draw);
      editor.on('transaction',draw);
      queueMicrotask(draw);
      return {dom,ignoreMutation:()=>true,stopEvent:()=>true,update(next){
        /// 更改自定义目录设置后保留同一节点视图并立即刷新。
        if (next.type!==node.type) return false;
        settings=wordDirectorySettings(next.attrs.settings);
        draw();
        return true;
      },destroy:()=>{
        /// 释放该目录节点订阅的内容和分页事件。
        editor.off('update',draw);
        editor.off('transaction',draw);
      }};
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
          /// 将文字方向和排版选项作为呈现层装饰，保留文档原始内容和编辑历史。
          for (const [from,to,writingMode,textOrientation] of layout.flowNodes) {
            decorations.push(Decoration.node(from,to,{'data-word-section-flow':'vertical',style:`writing-mode:${writingMode};text-orientation:${textOrientation}`}));
          }
          for (const [from,to,style] of layout.inlineRuns) decorations.push(Decoration.inline(from,to,{class:style}));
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

export function paginateEditor(editor, metrics, snapCharacters = false, sectionDisplay) {
  const gaps = [];
  const flipped = [];
  const gridRuns = [];
  const flowNodes=[];
  const inlineRuns=[];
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
  /// 按分节边界为正文计算文字旋转及大写断字的装饰。
  if (sectionDisplay) {
    const {sections,mixed}=sectionDisplay;
    if (mixed) editor.state.doc.forEach((node,from)=>{
      if (node.type.name==='pageBreak') return;
      const flow=wordSectionFlow(sections.find(section=>section.pos>=from).layout);
      if (flow) flowNodes.push([from,from+node.nodeSize,flow.writingMode,flow.textOrientation]);
    });
    if (sections.some(({layout})=>layout.textDirection==='lrTbV'||layout.hyphens&&!layout.hyphenateCaps)) {
      editor.state.doc.descendants((node,pos)=>{
        if (!node.isText) return;
        const {layout}=sections.find(section=>section.pos>=pos);
        for (const [from,to,style] of wordInlineLayoutRuns(node.text,layout)) inlineRuns.push([pos+from,pos+to,style]);
      });
    }
  }
  const key=JSON.stringify([gaps.map(({headers,...gap})=>[gap,headers.map(header=>header.id)]),flipped,gridRuns,flowNodes,inlineRuns]);
  if (pageKey.getState(editor.state).key!==key) editor.view.dispatch(editor.state.tr.setMeta(pageKey,{key,gaps,flipped,gridRuns,flowNodes,inlineRuns}).setMeta('addToHistory',false));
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
  if (!prior || prior.attrs.kind!=='insert' || prior.attrs.author!==author || prior.attrs.category) return null;
  return Date.now()-Date.parse(prior.attrs.date)<60000 ? prior : null;
}

/**
 * @brief 将字符格式命令生成可接受、拒绝及撤消的配对修订。
 * @param {object[]} transactions 编辑器提供的事务批次。
 * @param {object} previous 格式命令执行前的状态。
 * @param {object} state 格式命令执行后的状态。
 * @param {string} author 当前修订者。
 * @returns {object|null} 附有原始字符样式的格式修订事务。
 */
function trackInlineFormatting(transactions,previous,state,author) {
  /// 纯样式步骤保持原有字符坐标，正文变更仍由文字修订管线处理。
  const steps=transactions.flatMap(transaction=>transaction.steps);
  const ignored=['revision','commentAnchor','link'];
  if (!steps.length||transactions.some(transaction=>transaction.getMeta('skipRevision')||transaction.getMeta('history$')||transaction.getMeta('preventUpdate'))||
    !steps.every(step=>(step instanceof AddMarkStep||step instanceof RemoveMarkStep)&&!ignored.includes(step.mark.type.name))) return null;
  const bounds=steps.map(step=>[step.from,step.to]).sort((a,b)=>a[0]-b[0]);
  const ranges=[];
  for (const [from,to] of bounds) {
    const last=ranges.at(-1);
    if (last&&from<=last[1]) last[1]=Math.max(last[1],to);
    else ranges.push([from,to]);
  }
  const revision=state.schema.marks.revision;
  const edits=[];
  for (const [from,to] of ranges) state.doc.nodesBetween(from,to,(node,pos)=>{
    /// 已处于修订记录中的文字仍使用原有记录，保留独立修订之间的边界。
    if (!node.isText||revision.isInSet(node.marks)) return;
    const start=Math.max(from,pos),end=Math.min(to,pos+node.nodeSize);
    const original=previous.doc.slice(start,end).content.content;
    if (!original.length||original.some(item=>!item.isText||revision.isInSet(item.marks))||
      original.every(item=>ProseMirrorMark.sameSet(item.marks,node.marks))) return;
    edits.push({start,end,original});
  });
  const result=state.tr.setMeta('skipRevision',true);
  const date=new Date().toISOString();
  for (const {start,end,original} of edits.reverse()) {
    /// 新旧样式共享同一个修订标识，任意一侧均可定位同一条修订。
    const attrs={id:crypto.randomUUID(),category:'format',author,date};
    const deleted=revision.create({...attrs,kind:'delete'});
    result.addMark(start,end,revision.create({...attrs,kind:'insert'}));
    result.insert(start,original.map(node=>node.mark(deleted.addToSet(node.marks))));
  }
  return result.docChanged?result:null;
}

const TrackTyping = Extension.create({
  name: 'wordTrackTyping',
  addOptions: () => ({ enabled: () => false, formatting:()=>true,author:()=> '作者' }),
  addProseMirrorPlugins() {
    const options = this.options;
    return [new Plugin({
      appendTransaction(transactions, previous, state) {
        if (!options.enabled()) return null;
        const changes = inlineChanges(transactions,previous);
        if (!changes.length) return options.formatting()?trackInlineFormatting(transactions,previous,state,options.author()):null;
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
    /// 区块修订涵盖其后代，单个操作处理整张原始或新表格。
    const block=node.attrs.wordBlockRevision;
    if (block) {
      if (!onlyId||block.id===onlyId) changes.push({node,revision:block,from:pos,to:pos+node.nodeSize});
      return false;
    }
    const mark = node.marks.find(value => value.type.name === 'revision');
    if (mark && (!onlyId || mark.attrs.id === onlyId)) changes.push({ mark,revision:mark.attrs,from:pos,to:pos+node.nodeSize });
  });
  const transaction = editor.state.tr.setMeta('skipRevision', true);
  for (const {node,mark,revision,from,to} of changes.reverse()) {
    /// 从后往前移除未选版本，保留侧只移除修订元数据。
    if ((revision.kind==='insert')!==keep) transaction.delete(from,to);
    else if (node) transaction.setNodeMarkup(from,undefined,{...node.attrs,wordBlockRevision:null});
    else transaction.removeMark(from,to,mark);
  }
  /// 引用修订和正文共享同一个历史事务，撤消时一起恢复。
  const references=wordReferenceChanges(editor.state.doc.attrs.wordReferenceChanges);
  const selected=references.filter(item=>!item.status&&(!onlyId||item.id===onlyId));
  if (selected.length) {
    const status=keep?'after':'before';
    const ids=new Set(selected.map(item=>item.id));
    const removeNotes=new Set();
    const stories=new Map();
    for (const item of selected) {
      const version=item[status];
      if (item.sectionId&&item.sectionId!=='last') {
        const items=stories.get(item.sectionId)||[];
        items.push(item);
        stories.set(item.sectionId,items);
      } else if (!item.sectionId) {
        const discarded=item[keep?'before':'after']?.id;
        if (discarded&&discarded!==version?.id) removeNotes.add(discarded);
      }
    }
    const removeReferences=[];
    transaction.doc.descendants((node,pos)=>{
      /// 保留对其他批注的嵌套锚点，脚注引用随选定版本一并移除。
      for (const mark of node.marks) if (mark.type.name==='commentAnchor'&&removeNotes.has(mark.attrs.id)) transaction.removeMark(pos,pos+node.nodeSize,mark);
      if (node.type.name==='footnote'&&removeNotes.has(node.attrs.id)) removeReferences.push({pos,size:node.nodeSize});
      const items=stories.get(node.attrs.section?.wordComparisonSection);
      if (items?.length) {
        const section=items.reduce((layout,item)=>applyWordStoryVersion(layout,item,item[status]),node.attrs.section);
        transaction.setNodeMarkup(pos,undefined,{...node.attrs,section});
      }
    });
    for (const {pos,size} of removeReferences.reverse()) transaction.delete(pos,pos+size);
    transaction.setDocAttribute('wordReferenceChanges',references.map(item=>ids.has(item.id)?{...item,status}:item));
  }
  if (transaction.docChanged) editor.view.dispatch(transaction);
  return changes.length+selected.length;
}

export function createEditor(element, content, callbacks) {
  return new Editor({
    element, content:objectsWithIds(content), enableContentCheck: true,
    extensions: [StarterKit.configure({ underline: false, link: { openOnClick: false, autolink: true, defaultProtocol: 'https' } }),
      TextStyleKit.configure({ lineHeight: false, fontFamily: false }), WordRunFont, TextAlign.configure({ types: ['heading', 'paragraph'] }), Highlight.configure({ multicolor: true }),
      WordImage.configure({ inline: true, allowBase64: true }), WordTextBox, WordGroup, WordSmartArt, WordOle, WordChart, WordModel3D, WordInk, TableKit.configure({ table: { resizable: true, View: WordTableView } }),
      Subscript, Superscript, WordUnderline, WordTextEffects, WordParagraph, WordCharacterSpacing, WordCharacterBorder, WordNumbering, TableFormatting, PageBreak, CommentAnchor, Revision, WordBlockRevisions, WordSectionLayout, Bookmark, Footnote, MergeField, WordField, WordEquation, WordContentControl, TableOfContents.configure({pageAt:callbacks.pageAt}), WordTocTab, SearchDecoration, RibbonPreview, FormattingMarks, PageSpacers, WordColumns,
      TrackTyping.configure({ enabled:callbacks.trackTyping, formatting:callbacks.trackFormatting||(()=>true),author:callbacks.revisionAuthor || (()=>'作者') }), WordObjectLayout],
    editorProps: {
      attributes: { class: 'document', 'aria-label': '文档正文', spellcheck: 'true' },
      transformPastedHTML(html) { return DOMPurify.sanitize(html); },
      /** @brief 实施高级设置中的文字替换和改写模式。 */
      handleTextInput(view,from,to,text) {
        const prefs=callbacks.editPreferences?.();
        if (!prefs||view.composing) return false;
        if (from!==to&&prefs.typingReplacesSelection===false) {
          /// 从选区末端继续输入，原选区文字仍保留。
          view.dispatch(view.state.tr.insertText(text,to,to));
          return true;
        }
        if (from!==to||!prefs.overtype) return false;
        const next=view.state.doc.resolve(to).nodeAfter;
        if (!next?.isText) return false;
        /// 改写只覆盖当前文字节点中的字符，遇到公式或绘图时停止。
        const length=[...next.text].slice(0,[...text].length).join('').length;
        if (!length) return false;
        view.dispatch(view.state.tr.insertText(text,from,to+length));
        return true;
      },
      handleDOMEvents:{
        /** @brief 在编辑器的默认快捷键处理前实施当前文档的格式限制。 */
        keydown(view,event) {
          /// 只拦截会直接改写字符及列表格式的快捷键，其他输入继续进入既有处理。
          if (!callbacks.restrictStyles?.()||(!event.ctrlKey&&!event.metaKey)||event.altKey) return false;
          const key=event.key.toLowerCase();
          const mark=!event.shiftKey&&['b','i','u'].includes(key);
          const list=event.shiftKey&&['7','8','&','*'].includes(key);
          if (!mark&&!list) return false;
          event.preventDefault();
          return true;
        },
        /** @brief 鼠标选择完成后按本地词边界扩展正文选择。 */
        mouseup(view,event) {
          if(event.button!==0||!callbacks.editPreferences?.().selectWholeWord) return false;
          /// 先让浏览器提交选择，再调整两端的词边界。
          requestAnimationFrame(()=>{
            if (view.isDestroyed) return;
            const {selection}=view.state;
            const {$from,$to}=selection;
            if (!(selection instanceof TextSelection)||selection.empty||$from.parent!==$to.parent) return;
            const segmenter=new Intl.Segmenter(callbacks.editPreferences().language||'zh-CN',{granularity:'word'});
            const words=segmenter.segment($from.parent.textBetween(0,$from.parent.content.size,'\n','\ufffc'));
            const left=words.containing($from.parentOffset);
            const right=words.containing(Math.max(0,$to.parentOffset-1));
            const from=left?.isWordLike?$from.start()+left.index:selection.from;
            const to=right?.isWordLike?$to.start()+right.index+right.segment.length:selection.to;
            if (from===selection.from&&to===selection.to) return;
            view.dispatch(view.state.tr.setSelection(TextSelection.create(view.state.doc,
              selection.anchor>selection.head?to:from,selection.anchor>selection.head?from:to)));
          });
          return false;
        },
      },
      /** @brief 按高级编辑设置控制文档内拖放文字。 */
      handleDrop(_view,event,_slice,moved) {
        /// 保留外部文件打开逻辑，只拦截编辑器内部移动。
        if (!moved||callbacks.allowTextDrag?.()!==false) return false;
        event.preventDefault();
        return true;
      },
      /** @brief 双击行内对象，打开对应的本地编辑器。 */
      handleDoubleClickOn(view,_pos,node,nodePos,_event,direct) {
        /// 只有对象本身可用时才从普通选择切换到专用编辑操作。
        const edit = {wordTextBox:callbacks.editTextBox,wordEquation:callbacks.editEquation}[node.type.name];
        if (!direct||!edit||!callbacks.editable()) return false;
        view.dispatch(view.state.tr.setSelection(NodeSelection.create(view.state.doc,nodePos)));
        edit();
        return true;
      },
      handleClick(_view, _pos, event) {
        const link = event.target.closest('a[href]');
        if (link && (event.ctrlKey || event.metaKey || !callbacks.editable() || callbacks.editPreferences?.().linkCtrlClick===false)) {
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

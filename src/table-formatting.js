import { Extension } from '@tiptap/core';
import { TableView } from '@tiptap/extension-table';
import { clamp, colorIsValid } from './model.js';
import { nativeTableLook, tableLookOptions, tableStylePresentation, wordTableStyle } from './word-table-styles.js';
import { blockRevisionHTML } from './word-comparison-state.js';

export const sides = ['top', 'right', 'bottom', 'left'];
export const alignments = ['left', 'center', 'right'];
export const verticalAlignments = ['top', 'center', 'bottom'];
export const textDirections = ['lrTb', 'tbRl', 'btLr'];
export const defaultCellMargins = { top: 0, right: 7.2, bottom: 0, left: 7.2 };

function length(value, minimum = 0, maximum = 2400) {
  const number = typeof value === 'number' ? value : parseFloat(value);
  return Number.isFinite(number) ? clamp(number, minimum, maximum) : null;
}

function pixels(value, minimum = 0, maximum = 2400) {
  const number = length(value, minimum, maximum);
  return number === null ? '' : `${number}px`;
}

function boxMargins(data) {
  if (typeof data !== 'string' || data === '') return null;
  const values = data.split(',').map(value => length(value, 0, 400));
  if (values.length !== sides.length || values.every(value => value === null)) return null;
  return Object.fromEntries(sides.flatMap((side, index) => values[index] === null ? [] : [[side, values[index]]]));
}

function marginAttribute(dataKey, cssPrefix) {
  const dataAttr = `data-${dataKey.replace(/[A-Z]/g, letter => `-${letter.toLowerCase()}`)}`;
  return {
    default: null,
    parseHTML: element => boxMargins(element.dataset[dataKey]),
    renderHTML: attrs => {
      if (!attrs.cellMargins) return {};
      const values = sides.map(side => length(attrs.cellMargins[side], 0, 400));
      return {
        [dataAttr]: values.join(','),
        style: sides.flatMap((side, index) => values[index] === null ? [] : [`${cssPrefix}${side}:${values[index]}px`]).join(';'),
      };
    },
  };
}

function preferredWidthAttr() {
  return {
    default: null,
    parseHTML: element => {
      const raw = element.dataset.wordPreferredWidth;
      const match = raw?.match(/^(\d+(?:\.\d+)?)(px|%)$/);
      return match ? { value: Number(match[1]), unit: match[2] === '%' ? 'pct' : 'px' } : null;
    },
    renderHTML: attrs => {
      const value = preferredWidth(attrs.preferredWidth);
      return value ? { 'data-word-preferred-width': value, style: `width:${value}` } : {};
    },
  };
}

function preferredWidth(value) {
  if (!value || !['px', 'pct'].includes(value.unit)) return '';
  if (value.unit === 'pct') {
    const percent = length(value.value, 1, 100);
    return percent === null ? '' : `${percent}%`;
  }
  return pixels(value.value, 12, 2400);
}

function enumAttribute(attr, dataKey, options, defaultValue = null, present = () => '') {
  const dataAttr = `data-${dataKey.replace(/[A-Z]/g, letter => `-${letter.toLowerCase()}`)}`;
  return {
    default: defaultValue,
    parseHTML: element => options.includes(element.dataset[dataKey]) ? element.dataset[dataKey] : defaultValue,
    renderHTML: attrs => options.includes(attrs[attr]) ? { [dataAttr]: attrs[attr], style: present(attrs[attr]) } : {},
  };
}

const flag = dataKey => ({
  default: null,
  parseHTML: element => element.getAttribute(dataKey) === null ? null : element.getAttribute(dataKey) === 'true',
  renderHTML: attrs => {
    const key = dataKey.slice('data-word-'.length).replace(/-([a-z])/g, (_match, letter) => letter.toUpperCase());
    return attrs[key] === null ? {} : { [dataKey]: String(Boolean(attrs[key])) };
  },
});

const measurement = (key, dataKey, property) => ({
  default: null,
  parseHTML: element => length(element.getAttribute(dataKey)),
  renderHTML: attrs => {
    const value = pixels(attrs[key]);
    return value ? { [dataKey]: value, style: property ? `${property}:${value}` : '' } : {};
  },
});

function alignmentStyle(value) {
  if (value === 'center') return 'margin-left:auto;margin-right:auto';
  if (value === 'right') return 'margin-left:auto;margin-right:0';
  return 'margin-right:auto';
}

function writingStyle(value) {
  if (value === 'tbRl') return 'writing-mode:vertical-rl';
  if (value === 'btLr') return 'writing-mode:sideways-lr';
  return 'writing-mode:horizontal-tb';
}

function tableLayoutStyle(attrs) {
  if (attrs.layout === 'autofit') return `table-layout:auto${attrs.preferredWidth ? '' : ';width:auto'}`;
  return attrs.layout === 'fixed' ? 'table-layout:fixed' : '';
}

function borderStyle(edge, fallback) {
  if (!edge || ['nil','none'].includes(edge.style)) return 'none';
  const kind = ({ double:'double', triple:'double', dotted:'dotted', dashed:'dashed', dotDash:'dashed', dotDotDash:'dotted' })[edge.style] || 'solid';
  const size = length(edge.size,0,96) || 4;
  const color = /^[\da-f]{6}$/i.test(edge.color || '') ? '#'+edge.color : fallback;
  return `${size/8}pt ${kind} ${color}`;
}

/**
 * @brief 将手工边框写入表格，未设置的边缘使用当前表格样式。
 * @param {object} borders 表格的直接线型设置。
 * @param {boolean} [styled=false] 表格是否有可识别的样式。
 * @returns {string[]} 表格和单元格共享的边框声明。
 */
function tableBorderStyles(borders,styled=false) {
  /// 表格外框和单元格内框共用同一边缘查找方式。
  const edge=side=>styled&&!borders?.[side]?`var(--word-style-border-${side},none)`:borderStyle(borders?.[side],'#000');
  return [
    ...sides.map(side=>`border-${side}:${edge(side)}`),
    `--word-table-top-border:${edge('top')}`,
    `--word-table-bottom-border:${edge('bottom')}`,
    `--word-inside-horizontal:${edge('insideH')}`,
    `--word-inside-vertical:${edge('insideV')}`,
  ];
}

export const TableFormatting = Extension.create({
  name: 'wordTableFormatting',
  addGlobalAttributes() {
    return [
      {
        types: ['table'],
        attributes: {
          alignment: enumAttribute('alignment', 'wordAlignment', alignments, null, alignmentStyle),
          layout: {
            default: null,
            parseHTML: element => ['fixed', 'autofit'].includes(element.dataset.wordLayout) ? element.dataset.wordLayout : null,
            renderHTML: attrs => attrs.layout ? { 'data-word-layout': attrs.layout, style: tableLayoutStyle(attrs) } : {},
          },
          preferredWidth: preferredWidthAttr(),
          indent: {
            ...measurement('indent', 'data-word-indent'),
            parseHTML: element => length(element.dataset.wordIndent, -2400, 2400),
            renderHTML: attrs => {
              const value = pixels(attrs.indent, -2400, 2400);
              return value ? { 'data-word-indent': value, style: !attrs.alignment || attrs.alignment === 'left' ? `margin-left:${value}` : '' } : {};
            },
          },
          cellMargins: marginAttribute('wordTableMargins', '--word-table-padding-'),
          nativeTable: {
            default: false,
            parseHTML: element => element.dataset.wordNativeTable === 'true',
            renderHTML: attrs => attrs.nativeTable ? { 'data-word-native-table':'true',style:tableBorderStyles(attrs.wordBorders,Boolean(wordTableStyle(attrs))).join(';') } : {},
          },
          /** @brief 将样式及条件同步到复制粘贴和打印使用的 HTML。 */
          wordTableStyleId: {
            default:null,
            parseHTML:element=>element.dataset.wordTableStyle||null,
            renderHTML:tableStylePresentation,
          },
          wordTableStyleName: { default:null, rendered:false },
          floatingTable: {
            default: null,
            parseHTML: element => {
              try { return JSON.parse(element.dataset.wordFloatingTable || 'null'); } catch { return null; }
            },
            renderHTML: attrs => attrs.floatingTable ? { 'data-word-floating-table': JSON.stringify(attrs.floatingTable) } : {},
          },
          wordTableLook: {
            default:null,rendered:false,
            parseHTML:element=>element.hasAttribute('data-word-table-look')?nativeTableLook(Object.fromEntries(
              tableLookOptions.map(([key])=>[key,element.dataset.wordTableLook.split(' ').includes(key)]))):null,
          },
          wordBorders: { default:null, rendered:false },
          pageBreakBefore: {
            default: null,
            parseHTML: element => element.hasAttribute('data-page-break-before') ? element.getAttribute('data-page-break-before') === 'true' : null,
            renderHTML: attrs => attrs.pageBreakBefore == null ? {} : { 'data-page-break-before': String(attrs.pageBreakBefore), style: attrs.pageBreakBefore ? 'break-before:page' : '' },
          },
          pageBreakAfter: {
            default: null,
            parseHTML: element => element.hasAttribute('data-page-break-after') ? element.getAttribute('data-page-break-after') === 'true' : null,
            renderHTML: attrs => attrs.pageBreakAfter == null ? {} : { 'data-page-break-after': String(attrs.pageBreakAfter), style: attrs.pageBreakAfter ? 'break-after:page' : '' },
          },
          altTitle: {
            default: '', parseHTML: element => element.dataset.wordAltTitle || '',
            renderHTML: attrs => attrs.altTitle ? { 'data-word-alt-title': attrs.altTitle, 'aria-label': attrs.altTitle } : {},
          },
          altDescription: {
            default: '', parseHTML: element => element.dataset.wordAltDescription || '',
            renderHTML: attrs => attrs.altDescription ? { 'data-word-alt-description': attrs.altDescription, 'aria-description': attrs.altDescription } : {},
          },
          gridlines: {
            default: false, parseHTML: element => element.dataset.wordGridlines === 'true',
            renderHTML: () => ({}),
          },
        },
      },
      {
        types: ['tableRow'],
        attributes: {
          rowHeight: {
            ...measurement('rowHeight', 'data-word-row-height'),
            renderHTML: attrs => {
              const value = pixels(attrs.rowHeight);
              return value ? { 'data-word-row-height':value, style:`height:${value};--word-row-height:${value}` } : {};
            },
          },
          heightRule: enumAttribute('heightRule', 'wordRowHeightRule', ['atLeast', 'exact']),
          cantSplit: flag('data-word-cant-split'),
          repeatHeader: flag('data-word-repeat-header'),
          wordRowAlignment: { default:null, rendered:false },
        },
      },
      {
        types: ['tableCell', 'tableHeader'],
        attributes: {
          verticalAlign: enumAttribute('verticalAlign', 'wordVerticalAlign', verticalAlignments, null, value => `vertical-align:${value === 'center' ? 'middle' : value}`),
          textDirection: enumAttribute('textDirection', 'wordTextDirection', textDirections, null, writingStyle),
          cellMargins: marginAttribute('wordCellMargins', 'padding-'),
          wordBorders: {
            default:null,
            renderHTML: attrs => attrs.wordBorders ? { style:sides.filter(side=>attrs.wordBorders[side])
              .map(side=>`border-${side}:${['nil','none'].includes(attrs.wordBorders[side]?.style)?'hidden':borderStyle(attrs.wordBorders[side],'#000')}`).join(';') } : {},
          },
          backgroundColor: {
            default: null, parseHTML: element => colorIsValid(element.dataset.wordCellColor) ? element.dataset.wordCellColor : null,
            renderHTML: attrs => colorIsValid(attrs.backgroundColor) ? { 'data-word-cell-color': attrs.backgroundColor, style: `background-color:${attrs.backgroundColor}` } : {},
          },
          noWrap: {
            default: null,
            parseHTML: element => element.dataset.wordNoWrap === 'true' ? true : null,
            renderHTML: attrs => attrs.noWrap ? { 'data-word-no-wrap': 'true' } : {},
          },
          fitText: {
            default: null,
            parseHTML: element => element.dataset.wordFitTextCell === 'true' ? true : null,
            renderHTML: attrs => attrs.fitText ? { 'data-word-fit-text-cell': 'true' } : {},
          },
        },
      },
    ];
  },
});

export class WordTableView extends TableView {
  constructor(...args) {
    super(...args);
    this.present(this.node.attrs);
  }

  update(node) {
    if (!super.update(node)) return false;
    this.present(node.attrs);
    return true;
  }

  present(attrs) {
    /// 实时表格的外框参与原始状态、最终状态和审阅标记的筛选。
    const revision=blockRevisionHTML(attrs.wordBlockRevision);
    for (const key of ['data-word-block-revision','data-revision','data-kind','data-revision-category','data-revision-author']) {
      if (revision[key]) this.dom.setAttribute(key,revision[key]);
      else this.dom.removeAttribute(key);
    }
    /// 先清理上一状态残留的表格设计属性与自定义 CSS 变量，同时保留 TableView 列宽同步计算出的基础宽度。
    const colWidth = this.table.style.width;
    const colMinWidth = this.table.style.minWidth;
    this.table.style.cssText = '';
    if (!attrs.preferredWidth && colWidth) this.table.style.width = colWidth;
    if (colMinWidth) this.table.style.minWidth = colMinWidth;
    for (const attrName of ['data-word-table-style', 'data-word-table-look', 'aria-label', 'aria-description']) {
      this.table.removeAttribute(attrName);
    }

    const styles = [tableLayoutStyle(attrs), alignmentStyle(attrs.alignment)];
    /// 选区中的真实表格与打印 HTML 共享样式属性及主题变量。
    const design=tableStylePresentation(attrs);
    if (design.style) styles.push(design.style);
    for (const [key,value] of Object.entries(design)) if (key!=='style') this.table.setAttribute(key,value);
    if (attrs.cellMargins) {
      for (const side of sides) {
        const value = pixels(attrs.cellMargins[side], 0, 400);
        if (value) styles.push(`--word-table-padding-${side}:${value}`);
      }
    }
    if (attrs.preferredWidth) styles.push(`width:${preferredWidth(attrs.preferredWidth)}`);
    if (attrs.indent !== null && (!attrs.alignment || attrs.alignment === 'left')) styles.push(`margin-left:${pixels(attrs.indent, -2400, 2400)}`);
    if (attrs.nativeTable) {
      this.table.dataset.wordNativeTable='true';
      styles.push(...tableBorderStyles(attrs.wordBorders,Boolean(design.style)));
    }
    const extraCss = styles.filter(Boolean).join(';');
    if (extraCss) {
      const base = this.table.style.cssText.trim();
      this.table.style.cssText = base ? `${base}${base.endsWith(';') ? '' : ';'} ${extraCss}` : extraCss;
    }
    if (attrs.altTitle) this.table.setAttribute('aria-label', attrs.altTitle);
    if (attrs.altDescription) this.table.setAttribute('aria-description', attrs.altDescription);
    this.table.classList.toggle('word-table-gridlines',Boolean(attrs.gridlines));
    this.dom.classList.toggle('word-native-table-wrapper',attrs.nativeTable);
    this.table.toggleAttribute('data-word-native-table',attrs.nativeTable);
    if (attrs.floatingTable) {
      const fp = attrs.floatingTable;
      const side = fp.tblpXSpec === 'right' ? 'right' : 'left';
      const ml = fp.leftFromText != null ? `${Math.round(fp.leftFromText / 15 * 100) / 100}px` : '0px';
      const mr = fp.rightFromText != null ? `${Math.round(fp.rightFromText / 15 * 100) / 100}px` : (side === 'left' ? '12px' : '0px');
      const mt = fp.topFromText != null ? `${Math.round(fp.topFromText / 15 * 100) / 100}px` : '0px';
      const mb = fp.bottomFromText != null ? `${Math.round(fp.bottomFromText / 15 * 100) / 100}px` : '4px';
      this.dom.dataset.wordFloatingTable = side;
      this.dom.style.cssText = `float:${side};width:fit-content;max-width:100%;margin:${mt} ${mr} ${mb} ${ml}`;
    } else {
      delete this.dom.dataset.wordFloatingTable;
      this.dom.style.cssText = '';
    }
  }
}

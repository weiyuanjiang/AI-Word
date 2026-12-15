import { colorIsValid } from './model.js';
import { attr, child, el, esc, float, nativeElement, nativeXml, on, val, w } from './word-xml.js';
import {wordTableStyle} from './word-table-styles.js';

const sides = ['top', 'right', 'bottom', 'left'];
const directions = new Set(['lrTb', 'tbRl', 'btLr']);
const alignments = new Set(['left', 'center', 'right']);
const vertical = new Set(['top', 'center', 'bottom']);
const dxa = value => Math.round(Number(value) * 15);
const tableEdges = [...sides,'insideH','insideV'];
const borderStyles = new Set(['single','double','dotted','dashed','dotDash','dotDotDash','thick','triple','wave','doubleWave','nil','none']);

function readBorders(node) {
  if (!node) return {};
  return Object.fromEntries(tableEdges.flatMap(side => {
    const edge = child(node,side) || child(node,side === 'left' ? 'start' : side === 'right' ? 'end' : side);
    const style = attr(edge);
    const size = float(attr(edge,'sz'));
    const color = attr(edge,'color');
    return style ? [[side,{ style, size, color }]] : [];
  }));
}

function writeBorders(kind,borders) {
  return el(kind,tableEdges.map(side => {
    const edge = borders?.[side];
    if (!borderStyles.has(edge?.style)) return '';
    const size = float(edge.size) == null ? '' : ` w:sz="${Math.max(0,Math.min(96,Math.round(edge.size)))}"`;
    const color = /^[\da-f]{6}$/i.test(edge.color || '') ? ` w:color="${esc(edge.color)}"` : '';
    return `<w:${side} w:val="${edge.style}"${size}${color}/>`;
  }).join(''));
}

function readMargins(node) {
  if (!node) return null;
  const result = {};
  for (const side of sides) {
    const margin = child(node, side) || child(node, side === 'left' ? 'start' : side === 'right' ? 'end' : side);
    const value = float(attr(margin, 'w'));
    if (value != null && attr(margin, 'type') !== 'nil') result[side] = value / 15;
  }
  return Object.keys(result).length ? result : null;
}

function encodeMargins(kind, margins) {
  return el(kind, sides.map(side => float(margins?.[side]) == null ? '' : `<w:${side} w:w="${dxa(margins[side])}" w:type="dxa"/>`).join(''));
}

function viewWidth(node) {
  const value = float(attr(node, 'w'));
  const type = attr(node, 'type');
  if (value == null) return null;
  if (type === 'dxa') return { value: value / 15, unit: 'px' };
  if (type === 'pct') return { value: value / 50, unit: 'pct' };
  return null;
}

function readFloatingTable(node) {
  if (!node) return null;
  const spec = {
    horzAnchor: attr(node, 'horzAnchor') || null,
    vertAnchor: attr(node, 'vertAnchor') || null,
    tblpXSpec: attr(node, 'tblpXSpec') || null,
    tblpYSpec: attr(node, 'tblpYSpec') || null,
    tblpX: float(attr(node, 'tblpX')),
    tblpY: float(attr(node, 'tblpY')),
    leftFromText: float(attr(node, 'leftFromText')),
    rightFromText: float(attr(node, 'rightFromText')),
    topFromText: float(attr(node, 'topFromText')),
    bottomFromText: float(attr(node, 'bottomFromText')),
  };
  return Object.values(spec).some(v => v != null) ? spec : null;
}

function writeFloatingTable(fp) {
  if (!fp || typeof fp !== 'object') return '';
  const attrs = [];
  for (const k of ['leftFromText', 'rightFromText', 'topFromText', 'bottomFromText', 'tblpX', 'tblpY']) {
    if (float(fp[k]) != null) attrs.push(`w:${k}="${Math.round(Number(fp[k]))}"`);
  }
  for (const k of ['horzAnchor', 'vertAnchor', 'tblpXSpec', 'tblpYSpec']) {
    if (typeof fp[k] === 'string' && /^[\w-]{1,32}$/.test(fp[k])) attrs.push(`w:${k}="${esc(fp[k])}"`);
  }
  return attrs.length ? `<w:tblpPr ${attrs.join(' ')}/>` : '';
}

export function readTableAttrs(node, styles) {
  const properties = child(node, 'tblPr');
  const tableStyleId = val(properties,'tblStyle');
  const styleChain = [];
  for (let id = tableStyleId; id && styles?.has(id) && !styleChain.includes(id); id = val(styles.get(id),'basedOn')) styleChain.push(id);
  const inherited = styleChain.reverse().map(id => child(styles.get(id),'tblPr'));
  const layers = [...inherited,properties];
  const setting = name => layers.map(layer=>child(layer,name)).findLast(Boolean);
  const alignment = attr(setting('jc'));
  const indent = float(attr(setting('tblInd'), 'w'));
  /// 内置样式仍可动态改色，手工设置的边框单独保留。
  const tableStyleName=val(styles?.get(tableStyleId),'name');
  const styleBorders=wordTableStyle({wordTableStyleId:tableStyleId,wordTableStyleName:tableStyleName})?[]:
    inherited.map(style=>readBorders(child(style,'tblBorders')));
  const borders = Object.assign({}, ...styleBorders,readBorders(child(properties,'tblBorders')));
  const cellMargins = Object.assign({},...layers.map(layer=>readMargins(child(layer,'tblCellMar'))));
  const layoutType = attr(setting('tblLayout'), 'type');
  const tblWNode = setting('tblW');
  const gridCols = [];
  const tblGrid = child(node, 'tblGrid');
  if (tblGrid) {
    for (const col of tblGrid.children || []) {
      if (col.localName === 'gridCol') {
        const wVal = float(attr(col, 'w'));
        if (wVal > 0) gridCols.push(wVal);
      }
    }
  }
  const gridSumDxa = gridCols.reduce((sum, v) => sum + v, 0);
  const floatingTable = readFloatingTable(setting('tblpPr'));
  const isAutoWidth = !tblWNode || attr(tblWNode, 'type') === 'auto';
  let preferred = viewWidth(tblWNode);
  if (layoutType !== 'fixed' && gridSumDxa > 0 && !(floatingTable && isAutoWidth)) {
    const gridPx = gridSumDxa / 15;
    if (!preferred || (preferred.unit === 'px' && gridPx > preferred.value + 0.5)) {
      preferred = { value: gridPx, unit: 'px' };
    }
  }
  const hasFixedDxaGrid = preferred?.unit === 'px' && preferred.value > 0 && gridCols.length > 0 && !(floatingTable && isAutoWidth);
  return {
    alignment: alignments.has(alignment) ? alignment : alignment === 'end' ? 'right' : 'left',
    preferredWidth: preferred,
    layout: layoutType === 'fixed' || (!layoutType && hasFixedDxaGrid) ? 'fixed' : 'autofit',
    explicitLayout: layoutType === 'fixed' ? 'fixed' : layoutType === 'autofit' ? 'autofit' : null,
    indent: indent == null ? null : indent / 15,
    cellMargins: Object.keys(cellMargins).length ? cellMargins : null,
    floatingTable,
    nativeTable: true,
    wordTableStyleId: tableStyleId,
    wordTableStyleName: tableStyleName,
    wordTableLook: nativeElement(child(properties,'tblLook')),
    wordBorders: borders,
    altTitle: val(properties, 'tblCaption'),
    altDescription: val(properties, 'tblDescription'),
  };
}

export function readRowAttrs(properties) {
  const height = child(properties, 'trHeight');
  const measured = float(attr(height));
  return {
    rowHeight: measured == null ? null : measured / 15,
    heightRule: attr(height, 'hRule') === 'exact' ? 'exact' : 'atLeast',
    cantSplit: Boolean(on(child(properties, 'cantSplit'))),
    repeatHeader: Boolean(on(child(properties, 'tblHeader'))),
    wordRowAlignment: val(properties,'jc'),
  };
}

export function readCellAttrs(properties) {
  const shading = attr(child(properties, 'shd'), 'fill');
  const alignment = val(properties, 'vAlign');
  const direction = val(properties, 'textDirection');
  const noWrap = Boolean(on(child(properties, 'noWrap')));
  const fitText = Boolean(on(child(properties, 'tcFitText')));
  return {
    backgroundColor: /^[0-9a-f]{6}$/i.test(shading || '') ? `#${shading}` : null,
    verticalAlign: vertical.has(alignment) ? alignment : null,
    cellMargins: readMargins(child(properties, 'tcMar')),
    textDirection: directions.has(direction) ? direction : null,
    wordBorders: child(properties,'tcBorders') ? readBorders(child(properties,'tcBorders')) : null,
    noWrap: noWrap || null,
    fitText: fitText || null,
  };
}

export function writeTableAttrs(attrs = {}) {
  const preferred = attrs.preferredWidth;
  const width = float(preferred?.value);
  const size = width == null ? { type: 'auto', value: 0 } :
    preferred.unit === 'pct' ? { type: 'pct', value: Math.round(width * 50) } : { type: 'dxa', value: dxa(width) };
  const borders = attrs.nativeTable ? writeBorders('tblBorders',attrs.wordBorders) :
    writeBorders('tblBorders',Object.fromEntries(tableEdges.map(side=>[side,{style:'single',size:4,color:'B7B7B7'}])));
  return `<w:tblPr>${w('tblStyle',attrs.wordTableStyleId)}${writeFloatingTable(attrs.floatingTable)}<w:tblW w:w="${size.value}" w:type="${size.type}"/>${w('jc', alignments.has(attrs.alignment) ? attrs.alignment : null)}` +
    (float(attrs.indent) == null ? '' : `<w:tblInd w:w="${dxa(attrs.indent)}" w:type="dxa"/>`) +
    borders +
    (attrs.explicitLayout ? `<w:tblLayout w:type="${attrs.explicitLayout === 'fixed' ? 'fixed' : 'autofit'}"/>` : (!attrs.nativeTable && attrs.layout ? `<w:tblLayout w:type="${attrs.layout === 'fixed' ? 'fixed' : 'autofit'}"/>` : '')) +
    encodeMargins('tblCellMar', attrs.cellMargins) + nativeXml(attrs.wordTableLook) + w('tblCaption', attrs.altTitle) + w('tblDescription', attrs.altDescription) + '</w:tblPr>';
}

/**
 * @brief 导出表格行的布局及可选的 Word 结构修订。
 * @param {object} attrs 表格行属性。
 * @param {object[]} cells 当前行中的单元格。
 * @param {string} [revision=''] 标准行插入或删除元素。
 * @returns {string} 表格行的属性元素。
 */
export function writeRowAttrs(attrs, cells, revision='') {
  /// 修订与行尺寸、重复标题一起位于行属性内。
  const row = attrs || {};
  const repeat = row.repeatHeader ?? cells.some(cell => cell.type === 'tableHeader');
  return el('trPr', (row.cantSplit ? '<w:cantSplit/>' : '') +
    (float(row.rowHeight) == null ? '' : `<w:trHeight w:val="${dxa(row.rowHeight)}" w:hRule="${row.heightRule === 'exact' ? 'exact' : 'atLeast'}"/>`) +
    (repeat ? '<w:tblHeader/>' : '') + w('jc',row.wordRowAlignment)+revision);
}

export function writeCellAttrs(attrs, span, width, merge) {
  const cell = attrs || {};
  const shade = colorIsValid(cell.backgroundColor) ? esc(cell.backgroundColor.slice(1).toUpperCase()) : null;
  return el('tcPr', `<w:tcW w:w="${width}" w:type="dxa"/>` +
    (span > 1 ? w('gridSpan', span) : '') +
    (merge === 'continue' ? '<w:vMerge/>' : merge === 'restart' ? w('vMerge', 'restart') : '') +
    writeBorders('tcBorders',cell.wordBorders) +
    (shade ? `<w:shd w:val="clear" w:color="auto" w:fill="${shade}"/>` : '') +
    encodeMargins('tcMar', cell.cellMargins) +
    (cell.noWrap ? '<w:noWrap/>' : '') +
    (cell.fitText ? '<w:tcFitText/>' : '') +
    w('textDirection', directions.has(cell.textDirection) ? cell.textDirection : null) +
    w('vAlign', vertical.has(cell.verticalAlign) ? cell.verticalAlign : null));
}

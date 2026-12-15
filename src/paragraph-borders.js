/**
 * @file paragraph-borders.js
 * @brief 读写和显示 Word 段落边框。
 */
import { attr, child, el, esc, float } from './word-xml.js';

/** @brief Word 段落支持的边框位置。 */
export const paragraphBorderSides = ['top','bottom','left','right','between'];
/** @brief 编辑器能够显示和写回的常用 Word 边框线型。 */
const paragraphBorderStyles = new Set(['single','double','dotted','dashed','dotDash','dotDotDash','thick','triple','wave','doubleWave','nil','none']);

/**
 * @brief 规范化一个边框定义，限制写入文档的颜色和线宽。
 * @param {object|null} edge 边框定义。
 * @returns {object|null} 可安全用于界面和 DOCX 的边框。
 */
export function normalizeParagraphBorder(edge) {
  /// 只接收已知的 Word 线型，并限制线宽和边距。
  if (!edge || !paragraphBorderStyles.has(edge.style)) return null;
  const size=Math.max(0,Math.min(96,Math.round(float(edge.size) ?? 4)));
  const space=Math.max(0,Math.min(31,Math.round(float(edge.space) ?? 0)));
  const color=/^[a-f\d]{6}$/i.test(edge.color || '') ? edge.color.toUpperCase() : 'auto';
  return {style:edge.style,size,space,color};
}

/**
 * @brief 从段落属性中读取各边框。
 * @param {Element|null} properties Word 段落属性节点。
 * @returns {object|null} 按边框位置索引的边框定义。
 */
export function readParagraphBorders(properties) {
  /// 根据段落属性读取各边界，保留显式设置的无框线。
  const root=child(properties,'pBdr');
  if (!root) return null;
  const borders={};
  for (const side of paragraphBorderSides) {
    const node=child(root,side);
    const edge=node && normalizeParagraphBorder({style:attr(node),size:attr(node,'sz'),space:attr(node,'space'),color:attr(node,'color')});
    if (edge) borders[side]=edge;
  }
  return Object.keys(borders).length ? borders : null;
}

/**
 * @brief 将段落边框转换为 Word XML。
 * @param {object|null} borders 段落边框定义。
 * @returns {string} 完整的段落边框 XML。
 */
export function writeParagraphBorders(borders) {
  /// 仅输出通过校验的边界，保留各边的线型、颜色和宽度。
  const edges=paragraphBorderSides.map(side=>{
    const edge=normalizeParagraphBorder(borders?.[side]);
    return edge ? `<w:${side} w:val="${esc(edge.style)}" w:sz="${edge.size}" w:space="${edge.space}" w:color="${edge.color}"/>` : '';
  }).join('');
  return edges ? el('pBdr',edges) : '';
}

/**
 * @brief 将段落边框转换为浏览器可显示的 CSS。
 * @param {object|null} borders 段落边框定义。
 * @returns {string} 段落四边的 CSS 声明。
 */
export function paragraphBorderCss(borders, attrs = null) {
  /// 浏览器显示四周边框与 OOXML w:space 边框内间距；遵循 ECMA-376 §17.3.1.24 左右边框向外扩展且不侵占正文文本栏宽。
  const active = side => {
    const edge = normalizeParagraphBorder(borders?.[side]);
    return edge && !['nil', 'none'].includes(edge.style) ? edge : null;
  };
  const decls = paragraphBorderSides.filter(side=>side!=='between').map(side=>{
    const edge=normalizeParagraphBorder(borders?.[side]);
    if (!edge) return '';
    if (['nil','none'].includes(edge.style)) return `border-${side}:none`;
    const style=({double:'double',triple:'double',dotted:'dotted',dashed:'dashed',dotDash:'dashed',dotDotDash:'dotted'})[edge.style] || 'solid';
    const color=edge.color==='auto' ? '#000000' : `#${edge.color}`;
    const pad=edge.space>0 ? `;padding-${side}:${edge.space}pt` : '';
    return `border-${side}:${Math.max(edge.size/8,0.25)}pt ${style} ${color}${pad}`;
  }).filter(Boolean);
  if (attrs && typeof attrs === 'object') {
    const leftEdge = active('left');
    const rightEdge = active('right');
    const topOrBottom = active('top') || active('bottom');
    const indentLeft = Number(attrs.indentLeft) || 0;
    const indentRight = Number(attrs.indentRight) || 0;
    const firstLine = Number(attrs.firstLine) || 0;
    if (leftEdge) {
      const outset = leftEdge.space + Math.max(leftEdge.size / 8, 0.25);
      decls.push(`margin-left:${Math.round((indentLeft - outset) * 100) / 100}pt`);
    } else if (topOrBottom && firstLine < 0 && indentLeft > 0) {
      decls.push(`margin-left:${Math.round((indentLeft + firstLine) * 100) / 100}pt`);
      decls.push(`padding-left:${Math.round(Math.abs(firstLine) * 100) / 100}pt`);
    }
    if (rightEdge) {
      const outset = rightEdge.space + Math.max(rightEdge.size / 8, 0.25);
      decls.push(`margin-right:${Math.round((indentRight - outset) * 100) / 100}pt`);
    }
  }
  return decls.join(';');
}

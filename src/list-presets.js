/**
 * @file list-presets.js
 * @brief 定义段落工具组中使用的项目符号和编号预设。
 */

/** @brief 项目符号预设及其在 Word 文档中保存的符号。 */
export const bulletPresets = {
  disc: { label: '实心圆', symbol: '•' },
  square: { label: '实心正方形', symbol: '■' },
  diamond: { label: '实心菱形', symbol: '◆' },
  picture: { label: '图片项目符号', symbol: '•' },
  check: { label: '复选标记', symbol: '✓' },
  arrow: { label: '空心箭头', symbol: '➢' },
  star: { label: '四角星', symbol: '✧' },
  circle: { label: '空心圆', symbol: '◦' },
};

/** @brief 编号预设、Word 编号类型及列表标记文本。 */
export const numberingPresets = {
  '1': { label: '1, 2, 3，格式 1.', format: 'decimal', pattern: '%1.', css: 'decimal', examples: ['1.', '2.', '3.'] },
  '1-paren': { label: '1, 2, 3，格式 1)', format: 'decimal', pattern: '%1)', css: 'decimal', examples: ['1)', '2)', '3)'] },
  chinese: { label: '一、二、三，格式 一、', format: 'chineseCounting', pattern: '%1、', css: 'cjk-ideographic', examples: ['一、', '二、', '三、'] },
  A: { label: 'A, B, C，格式 A.', format: 'upperLetter', pattern: '%1.', css: 'upper-alpha', examples: ['A.', 'B.', 'C.'] },
  'chinese-paren': { label: '一、二、三，格式 (一)', format: 'chineseCounting', pattern: '(%1)', css: 'cjk-ideographic', examples: ['(一)', '(二)', '(三)'] },
  'a-paren': { label: 'a, b, c，格式 a)', format: 'lowerLetter', pattern: '%1)', css: 'lower-alpha', examples: ['a)', 'b)', 'c)'] },
  i: { label: 'i, ii, iii，格式 i.', format: 'lowerRoman', pattern: '%1.', css: 'lower-roman', examples: ['i.', 'ii.', 'iii.'] },
  a: { label: 'a, b, c，格式 a.', format: 'lowerLetter', pattern: '%1.', css: 'lower-alpha', examples: ['a.', 'b.', 'c.'] },
  I: { label: 'I, II, III，格式 I.', format: 'upperRoman', pattern: '%1.', css: 'upper-roman', examples: ['I.', 'II.', 'III.'] },
};

/** @brief 多级列表的编号类型和图库示例。 */
export const multilevelPresets = {
  decimal: { label:'1、1.1、1.1.1', examples:['1','1.1','1.1.1'],kind:'decimal' },
  dotted: { label:'1.、1.1.、1.1.1.', examples:['1.','1.1.','1.1.1.'],kind:'dotted' },
  outline: { label:'I.、A.、1.', examples:['I.','A.','1.'],kind:'outline' },
  article: { label:'第 I 条、节 1.01、a)', examples:['第 I 条','节 1.01','a)'],kind:'article' },
};

/**
 * @brief 根据 Word 列表级别识别对应的编号预设。
 * @param {string} format Word 编号类型。
 * @param {string} pattern 包含级别占位符的编号文本。
 * @param {number} level Word 列表级别，从零开始。
 * @returns {string|null} 匹配的预设名称。
 */
export function findNumberingPreset(format, pattern, level = 0) {
  /// 将当前级别的占位符统一为一级编号，便于比较图库预设。
  const normalized = String(pattern || '').replace(new RegExp(`%${Number(level) + 1}`, 'g'), '%1');
  /// 保留格式与标记文本均匹配的预设，复杂编号继续沿用原始定义。
  return Object.entries(numberingPresets).find(([, item]) => item.format === format && item.pattern === normalized)?.[0] || null;
}

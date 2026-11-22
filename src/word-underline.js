import { Mark } from '@tiptap/core';

/** @brief 下划线图库中各条线型的显示顺序和名称。 */
export const underlineGallery = [
  ['single','单线'],['double','双线'],['thick','粗线'],['dotted','点线'],['dash','虚线'],
  ['dotDash','点划线'],['dotDotDash','双点划线'],['wave','波浪线'],['none','无'],
];

/** @brief 字体对话框可选择的全部下划线类型。 */
export const underlineChoices = [
  ['none','(无)'],...underlineGallery.slice(0,-1),['words','仅字下划线'],
  ['dottedHeavy','粗点线'],['dashedHeavy','粗虚线'],['dashLong','长虚线'],['dashLongHeavy','粗长虚线'],
  ['dashDotHeavy','粗点划线'],['dashDotDotHeavy','粗双点划线'],['wavyHeavy','粗波浪线'],['wavyDouble','双波浪线'],
];

/** @brief Word 支持的下划线类型及其网页显示方式。 */
const underlineAppearance = {
  single: 'solid', words: 'solid', double: 'double', thick: 'solid',
  dotted: 'dotted', dottedHeavy: 'dotted', dash: 'dashed', dashedHeavy: 'dashed',
  dashLong: 'dashed', dashLongHeavy: 'dashed', dotDash: 'dashed', dashDotHeavy: 'dashed',
  dotDotDash: 'dashed', dashDotDotHeavy: 'dashed', wave: 'wavy', wavyHeavy: 'wavy', wavyDouble: 'wavy',
};

/**
 * @brief 检查并规范化 Word 下划线类型。
 * @param {string} value 文档中的下划线类型。
 * @returns {string} 可安全显示和写入的下划线类型。
 */
export function wordUnderlineStyle(value) {
  /// 未指定或不受支持的类型使用普通单线。
  return Object.hasOwn(underlineAppearance, value) ? value : 'single';
}

/**
 * @brief 规范化下划线独立颜色。
 * @param {string|null} value 线条颜色字符串。
 * @returns {string|null} 有效的六位颜色，或跟随文字颜色。
 */
export function wordUnderlineColor(value) {
  /// 保留可写入 Word 颜色属性的十六进制形式。
  return /^#[a-f0-9]{6}$/i.test(value || '') ? value.toLowerCase() : null;
}

/**
 * @brief 返回用于文字和字体预览的下划线线条属性。
 * @param {string} style Word 线型。
 * @returns {string} 浏览器可绘制的线型。
 */
export function cssUnderlineStyle(style) {
  /// 将同类 Word 线型映射为浏览器的基本装饰类型。
  return underlineAppearance[wordUnderlineStyle(style)];
}

/** @brief 保存下划线类型，使编辑、粘贴和 Word 文档转换使用同一格式。 */
export const WordUnderline = Mark.create({
  name: 'underline',
  /** @brief 为文本标记声明 Word 下划线类型。 */
  addAttributes() {
    /// 从 HTML 中恢复应用保留的样式和颜色。
    return {
      style: { default: 'single', parseHTML: element => wordUnderlineStyle(element.dataset.wordUnderline) },
      color: { default:null, parseHTML: element => wordUnderlineColor(element.dataset.wordUnderlineColor) },
    };
  },
  /** @brief 识别下划线标签和普通网页下划线样式。 */
  parseHTML() {
    /// 粘贴时保留普通 HTML 的下划线语义。
    return [{ tag: 'u' }, { style: 'text-decoration', consuming: false, getAttrs: value => value.includes('underline') ? {} : false }];
  },
  /** @brief 使用浏览器文字装饰绘制当前下划线类型。 */
  renderHTML({ mark }) {
    /// 分别确定 Word 类型、线条形态和粗细。
    const style = wordUnderlineStyle(mark.attrs.style);
    const color = wordUnderlineColor(mark.attrs.color);
    const thickness = /thick|heavy/i.test(style) ? ';text-decoration-thickness:2px' : '';
    const paint = color ? `;text-decoration-color:${color}` : '';
    return ['u', { 'data-word-underline': style, 'data-word-underline-color': color,
      style: `text-decoration-line:underline;text-decoration-style:${cssUnderlineStyle(style)}${thickness}${paint}` }, 0];
  },
  /** @brief 保持 Ctrl+U 与功能区按钮一致。 */
  addKeyboardShortcuts() {
    /// 使用同一个标记命令切换下划线。
    return { 'Mod-u': () => this.editor.commands.toggleMark(this.name) };
  },
});

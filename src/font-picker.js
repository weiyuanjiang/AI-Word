/**
 * @file font-picker.js
 * @brief 字体工具组的主题字体、字号和下拉预览。
 */
import { escapeHtml as h, fonts } from './model.js';
import { icon } from './ui.js';
import { getUiLanguage, getUiLanguageMeta, translateUiText } from './i18n.js';

/** @brief 中文字号按 Word 字号列表的显示顺序排列。 */
export const chineseFontSizes = [
  [42,'初号'], [36,'小初'], [26,'一号'], [24,'小一'], [22,'二号'], [18,'小二'],
  [16,'三号'], [15,'小三'], [14,'四号'], [12,'小四'], [10.5,'五号'], [9,'小五'],
  [7.5,'六号'], [6.5,'小六'], [5.5,'七号'], [5,'八号'],
];

/** @brief 功能区字号列表中的数字项，同时用于增大和缩小字号。 */
export const ribbonFontSizes = [5,5.5,6.5,7.5,8,9,10,10.5,11,12,14,16,18,20,22,24,26,28,36,48,72];

/** @brief 空白文档的主题字体在中英文正文和标题中各显示一组。 */
const topicFonts = [
  ['DengXian Light','等线 Light','中文标题'],
  ['DengXian','等线','中文正文'],
  ['DengXian Light','等线 Light','西文标题'],
  ['DengXian','等线','西文正文'],
];

/**
 * @brief 将输入的中文字号或数字字号解释为磅值。
 * @param {string|number} value 字号控件中的原始值。
 * @returns {number|null} 有效的半磅精度字号。
 */
export function fontSizePoints(value) {
  /// 同时接受中文字号和直接输入的数字，限制到 Word 字号范围。
  const text = String(value ?? '').trim();
  const chinese = chineseFontSizes.find(([,label]) => label === text);
  if (chinese) return chinese[0];
  if (!/^\d+(?:\.\d+)?$/.test(text)) return null;
  const points = Math.round(Number(text) * 2) / 2;
  return points >= 1 && points <= 1638 ? points : null;
}

/**
 * @brief 生成具有独立下拉按钮的可编辑功能区输入框。
 * @param {string} kind 字体或字号字段名。
 * @param {string|number} value 当前文字的格式。
 * @param {boolean} disabled 控件是否因文档状态禁用。
 * @returns {string} 输入框和下拉按钮的 HTML。
 */
export function ribbonFontPicker(kind, value, disabled) {
  /// 使用单独的输入区与箭头，允许键入字号以及打开 Word 样式的列表。
  const isSize = kind === 'fontSize';
  const label = isSize ? '字号' : '字体';
  const menu = isSize ? 'fontSizes' : 'fontFamilies';
  const lock = disabled ? ' disabled' : '';
  const shownValue = !isSize && value === '等线 (中文正文)' ? translateUiText(String(value)) : value;
  return '<span class="r-font-picker ' + (isSize ? 'font-size' : 'font-family') + '">' +
    '<input type="text" aria-label="' + label + '" data-change="' + kind + '" data-font-picker="' + menu +
    '" data-original-value="' + h(shownValue) + '" value="' + h(shownValue) + '" autocomplete="off" spellcheck="false"' + lock + '>' +
    '<button type="button" aria-haspopup="listbox" aria-expanded="false" aria-label="' + label + '下拉列表" data-menu="' + menu + '"' +
    lock + '>' + icon('ChevronDown','chevron') + '</button></span>';
}

/**
 * @brief 绘制字体下拉列表中的一个条目。
 * @param {string} value 要应用的字体家族名。
 * @param {string} label 显示的字体名。
 * @param {string} detail 主题字体类别。
 * @param {boolean} active 当前选择是否使用此字体。
 * @returns {string} 字体列表按钮的 HTML。
 */
function familyItem(value, label, detail, active) {
  /// 对预览字体名称分别执行 CSS 字符串限制与 HTML 转义。
  const preview = String(value).replace(/["\\;\r\n{}]/g,'');
  return '<button type="button" class="word-font-option" data-action="setFont" data-arg="' + h(value) +
    '" aria-selected="' + active + '" role="option"><span style="font-family:&quot;' + h(preview) +
    '&quot;, sans-serif">' + h(label) + '</span>' + (detail ? '<small>(' + h(detail) + ')</small>' : '') + '</button>';
}

/**
 * @brief 为字体工具组创建字体或字号弹出列表。
 * @param {string} menu 功能区菜单标识。
 * @param {object} selection 当前字体、字号和最近使用记录。
 * @returns {string|null} 对应的弹出界面。
 */
export function fontPickerMenu(menu, selection) {
  /// 简体中文模式包含初号~八号中文字号，其他语种遵循对应语言原生 Word 仅显示标准数字字号。
  const meta = getUiLanguageMeta();
  if (menu === 'fontSizes') {
    const size = Number.parseFloat(selection.fontSize) || 11;
    const numericSizes = meta.cjkSizes ? ribbonFontSizes : [8,9,10,10.5,11,12,14,16,18,20,22,24,26,28,36,48,72];
    const choices = meta.cjkSizes
      ? [...chineseFontSizes,...numericSizes.map(points => [points,String(points)])]
      : numericSizes.map(points => [points,String(points)]);
    const buttons = choices.map(([points,label]) => '<button type="button" class="word-size-option" role="option" aria-selected="' +
      (label === String(size)) + '" data-action="setFontSize" data-arg="' + points + '">' + label + '</button>');
    return '<div role="listbox" aria-label="字号">' + buttons.join('') + '</div>';
  }
  if (menu !== 'fontFamilies') return null;
  /// 将主题、最近使用和本机字体作为独立区段展示。
  const chosen = String(selection.fontFamily || 'DengXian').toLocaleLowerCase();
  const same = value => value.toLocaleLowerCase() === chosen;
  const installed = [...new Set([...fonts.slice(1),...(selection.installedFonts || [])])];
  try {
    installed.sort(new Intl.Collator(getUiLanguage()).compare);
  } catch {
    installed.sort();
  }
  const section = (title,items) => items.length ? '<div class="popup-title">' + title + '</div>' + items.join('') : '';
  return '<div role="listbox" aria-label="字体">' +
    section('主题字体',topicFonts.map(([value,label,detail]) => familyItem(value,label,detail,same(value)))) +
    section('最近使用的字体',(selection.recentFonts || []).map(value => familyItem(value,value,'',same(value)))) +
    section('所有字体',installed.map(value => familyItem(value,value,'',same(value)))) + '</div>';
}

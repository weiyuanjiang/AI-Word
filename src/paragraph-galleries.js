/**
 * @file paragraph-galleries.js
 * @brief 生成段落工具组中的 Word 风格列表图库。
 */
import { escapeHtml as h } from './model.js';
import { menuItems } from './ui.js';
import { bulletPresets, multilevelPresets, numberingPresets } from './list-presets.js';
import pictureBullet from './office-picture-bullet.gif?inline';

/** @brief 按本机 Word 的二十六像素图格绘制默认项目符号。 */
const builtinBulletGlyphs = {
  disc:'<circle cx="13" cy="13" r="9.25"/>',
  square:'<rect x="4" y="4" width="18" height="18"/>',
  diamond:'<path d="M13 .4 25.6 13 13 25.6 .4 13z"/>',
  check:'<path d="M2.8 12.5c2.8 1 5 3.4 6.2 6 3.1-5.6 8.1-12.2 14-17.5l1.7.3c-5.1 5.6-9.7 12.4-14.2 21.4l-2.2.6c-1.5-4.9-3.3-7.6-6.6-9.4z"/>',
  arrow:'<path d="m2 2 22 11L2 24l5.6-11z"/><path d="m4 4 13 8.9H8.3z" fill="#fff"/>',
  star:'<path d="M13 1.5c1.4 6.4 4.6 9.6 11.5 11.5-7 1.6-10 4.8-11.5 11.5C11.1 18 8 14.7 1.5 13 8.2 11 11.2 7.9 13 1.5Z" fill="none" stroke="currentColor" stroke-width="1.5"/>',
};

/**
 * @brief 渲染特定项目符号的矢量或图片预览。
 * @param {string} key 项目符号预设的标识。
 * @param {string} fallback 当前文字。
 * @returns {string} 网格单元中的装饰图形。
 */
function wordBulletGlyph(key,fallback) {
  /// 文本标签属于可访问名称；默认图形保持与 Word 相同的可见尺寸。
  if(key==='picture') return '<img src="'+pictureBullet+'" alt="">';
  if(!Object.hasOwn(builtinBulletGlyphs,key)) return '<span>'+h(fallback)+'</span>';
  return '<svg viewBox="0 0 26 26" fill="currentColor" aria-hidden="true">'+builtinBulletGlyphs[key]+'</svg>';
}

/**
 * @brief 为编号图库绘制三行带文字横线的示例。
 * @param {string[]} examples 每一行的编号示例。
 * @returns {string} 可放入图库按钮的 HTML。
 */
function numberingSample(examples) {
  /// 每一行使用独立横线，模仿 Word 图库中的段落预览。
  return `<span class="word-number-sample">${examples.map(value => `<span><b>${h(value)}</b><i></i></span>`).join('')}</span>`;
}

/**
 * @brief 渲染项目符号、编号或多级列表图库。
 * @param {string} name 要显示的图库名称。
 * @param {object} selection 当前选择的列表和段落信息。
 * @returns {string|null} 图库 HTML，名称不匹配时返回空值。
 */
export function paragraphGallery(name, selection = {}) {
  /// 项目符号按照本机 Word 的顺序和六列布局排列。
  if (name === 'bulletStyles') {
    const entries = [['none', '无', '无'], ...['disc','square','diamond','picture','check','arrow','star'].map(key =>
      key === 'picture' ? [key, '图片项目符号', '✿'] : [key, bulletPresets[key].label, bulletPresets[key].symbol])];
    /// 首个空样式也是无列表段落在原生图库里的焦点项。
    const selected = selection.bulletStyle || 'none';
    const gallery = entries.map(([value,label,symbol]) => '<button type="button" class="word-bullet-card'+(value===selected?' active':'')+
      '" data-action="bulletStyle" data-arg="'+value+'" aria-label="'+h(label)+'" title="'+h(label)+'" aria-pressed="'+
      (value===selected)+'">'+wordBulletGlyph(value,symbol)+'</button>').join('');
    /** @brief 渲染最近使用或文档中已有的项目符号。 */
    const recordCard=record=>{
      /// 图片地址仅用于展示已保存在文档内的数据图片。
      const label=bulletPresets[record.style]?.label || '自定义项目符号';
      const icon=record.style==='picture' && /^data:image\/(png|jpeg|gif|bmp);base64,[a-z\d+/=]+$/i.test(record.image || '') ?
        `<img src="${h(record.image)}" alt="">` : `<span>${h(record.symbol || bulletPresets[record.style]?.symbol || '•')}</span>`;
      return `<button type="button" class="word-bullet-card" data-action="applyBulletRecord" data-arg="${h(JSON.stringify(record))}" aria-label="${h(label)}" title="${h(label)}">${icon}</button>`;
    };
    const section=(title,records)=>records?.length ? `<div class="popup-title">${title}</div><div class="word-bullet-gallery word-bullet-history">${records.map(recordCard).join('')}</div><div class="popup-separator"></div>` : '';
    return `${section('最近使用过的项目符号',selection.recentBullets)}<div class="popup-title">项目符号库</div><div class="word-bullet-gallery">${gallery}</div>${section('文档项目符号',selection.documentBullets)}${menuItems([
      null, { label:'更改列表级别', menu:'listLevel', glyph:'ListTree', disabled:!selection.listActive },
      { label:'定义新项目符号…', action:'defineBullet', glyph:'List' },
    ])}`;
  }
  /// 编号图库按实际预设展示三行标记和对应的文字位置。
  if (name === 'numberingStyles') {
    const keys = ['none','1','1-paren','chinese','A','chinese-paren','a-paren','i'];
    const gallery = keys.map(key => {
      const preset = numberingPresets[key];
      const label = key === 'none' ? '无' : preset.label;
      return `<button type="button" class="word-number-card${key === selection.numberStyle ? ' active' : ''}" data-action="numberingStyle" data-arg="${key}" aria-label="${h(label)}" title="${h(label)}">${key === 'none' ? '<span>无</span>' : numberingSample(preset.examples)}</button>`;
    }).join('');
    return `<div class="popup-title">编号库</div><div class="word-number-gallery">${gallery}</div>${menuItems([
      null, { label:'更改列表级别', menu:'listLevel', glyph:'ListTree', disabled:!selection.listActive },
      { label:'定义新编号格式…', action:'defineNumbering', glyph:'ListOrdered' },
      { label:'设置编号值…', action:'setNumberingValue', glyph:'ListOrdered', disabled:!selection.orderedList },
    ])}`;
  }
  /// 多级列表以相同的三列预览展示可用的层级编号模板。
  if (name === 'lists') {
    const cards=[['none','无',null],...Object.entries(multilevelPresets).map(([key,item])=>[key,item.label,item.examples])];
    const gallery=cards.map(([key,label,examples])=>`<button type="button" class="word-number-card${key===selection.multilevelStyle?' active':''}" data-action="multilevelStyle" data-arg="${key}" title="${h(label)}" aria-label="${h(label)}">${examples?numberingSample(examples):'<span>无</span>'}</button>`).join('');
    return `<div class="popup-title">列表库</div><div class="word-number-gallery">${gallery}</div>${menuItems([
      null,{label:'更改列表级别',menu:'listLevel',glyph:'ListTree',disabled:!selection.listActive},
      {label:'定义新的多级列表…',action:'defineMultilevel',glyph:'ListTree'},
    ])}`;
  }
  /// 其他弹出菜单由现有菜单分发器处理。
  return null;
}

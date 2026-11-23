import * as lucide from 'lucide';
import { escapeHtml as h } from './model.js';
import { nativeImageFor } from './office-icons.js';

export const $ = (selector, root = document) => root.querySelector(selector);
export const $$ = (selector, root = document) => Array.from(root.querySelectorAll(selector));
export const icon = (name, classes = '') => `<i data-icon="${h(name)}" class="${h(classes)}" aria-hidden="true"></i>`;

const svgNamespace = 'http://www.w3.org/2000/svg';

/**
 * @brief 为控件绘制图标并绑定原生功能区图集。
 * @param {Document|HTMLElement} root 要处理的界面范围。
 */
export function paintIcons(root = document) {
  for (const marker of $$('i[data-icon]', root)) {
    /// 保留矢量图标的语义与命令作用域，图集只决定当前控件的画法。
    const asset=nativeImageFor(marker);
    const glyphName=marker.dataset.icon;
    let node;
    if (asset?.vector) {
      node=marker.ownerDocument.createElementNS(svgNamespace,'svg');
      node.setAttribute('class',`icon office-vector ${marker.className}`);
      node.setAttribute('aria-hidden','true');
      node.setAttribute('focusable','false');
      node.setAttribute('viewBox',asset.viewBox);
      node.setAttribute('fill','currentColor');
      node.dataset.officeImage=asset.name;
      node.dataset.officeArt='vector';
      node.innerHTML=asset.vector;
    } else if (asset?.name) {
      node=marker.ownerDocument.createElement('span');
      node.className=`icon office-icon ${marker.className}`;
      node.setAttribute('aria-hidden','true');
      node.dataset.officeImage=asset.name;
      if (asset.modern) node.dataset.officeArt='modern';
      node.style.setProperty('--office-image-column',asset.column);
      node.style.setProperty('--office-image-row',asset.row);
    } else if (glyphName.startsWith('=')) {
      node=marker.ownerDocument.createElement('span');
      node.className='glyph-text';
      node.setAttribute('aria-hidden','true');
      node.textContent=glyphName.slice(1);
    } else {
      const glyph=lucide[glyphName]||lucide.Square;
      node=lucide.createElement(glyph,{class:`icon ${marker.className}`,'aria-hidden':'true','stroke-width':'1.45'});
    }
    if (asset?.nativeGlyph) {
      /// 保存每个比例均使用的图集位置，并记录图标是否来自原生禁用状态。
      const {large,slot,width,sheet,disabled}=asset.nativeGlyph;
      if (node.classList.contains('glyph-text')) {
        const bitmap=node.ownerDocument.createElement('span');
        bitmap.className=`icon ${marker.className}`;
        bitmap.setAttribute('aria-hidden','true');
        node=bitmap;
      }
      const band=large?'large':'small';
      const offset=`${-(large?32:16)*slot}px`;
      node.dataset.wordRibbonGlyph=band;
      node.dataset.wordRibbonAtlas=sheet;
      node.dataset.wordRibbonSlot=String(slot);
      if (disabled) node.dataset.wordRibbonState='disabled';
      node.style.setProperty('--word-ribbon-icon-offset',offset);
      node.style.setProperty('--word-ribbon-sheet-width',`${width}px`);
      if (sheet==='layout') {
        node.dataset.wordLayoutGlyph=band;
        node.style.setProperty('--word-layout-glyph-x',offset);
      } else if (sheet==='document') {
        node.dataset.wordDocumentGlyph=band;
        node.style.setProperty('--word-document-glyph-x',offset);
      }
    }
    marker.replaceWith(node);
  }
}

export function actionAttrs(action, arg, menu) {
  return `${menu ? `data-menu="${h(menu)}" aria-haspopup="true"` : `data-action="${h(action || '')}"`}${arg == null ? '' : ` data-arg="${h(arg)}"`}`;
}

export const button = (name, action, arg, iconName) => `<button type="button" ${actionAttrs(action, arg)}>${iconName ? icon(iconName) : ''}${h(name)}</button>`;
export const option = (label, value = label, selected = false) => `<option value="${h(value)}" ${selected ? 'selected' : ''}>${h(label)}</option>`;
export const close = (action, label = '关闭') => `<button type="button" class="close-button" data-action="${action}" title="${label}" aria-label="${label}">${icon('X')}</button>`;

export function menuItems(items) {
  return items.map(item => {
    if (!item) return '<div class="popup-separator"></div>';
    const { label, action, arg, menu, glyph, detail, active, disabled } = item;
    return `<button type="button" class="menu-item${active ? ' active' : ''}" ${actionAttrs(action, arg, menu)} ${active!==undefined?'aria-pressed="'+Boolean(active)+'"':''} ${disabled ? 'disabled' : ''}>
      <span class="menu-glyph">${glyph ? icon(glyph) : ''}</span><span>${h(label)}${detail ? `<small>${h(detail)}</small>` : ''}</span>${menu ? icon('ChevronRight','chevron menu-submenu-arrow') : active ? icon('Check', 'menu-check') : ''}</button>`;
  }).join('');
}

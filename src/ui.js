import * as lucide from 'lucide';
import { escapeHtml as h } from './model.js';
import { nativeImageFor } from './office-icons.js';

export const $ = (selector, root = document) => root.querySelector(selector);
export const $$ = (selector, root = document) => Array.from(root.querySelectorAll(selector));
export const icon = (name, classes = '') => `<i data-icon="${h(name)}" class="${h(classes)}" aria-hidden="true"></i>`;

const svgNamespace = 'http://www.w3.org/2000/svg';

export function paintIcons(root = document) {
  for (const marker of $$('i[data-icon]', root)) {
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
    /// 记录布局命令的原生图集格，浅色 144 DPI 下由样式表选择。
    if (asset?.layoutGlyph) {
      const {large,slot}=asset.layoutGlyph;
      node.dataset.wordLayoutGlyph=large?'large':'small';
      node.style.setProperty('--word-layout-glyph-x',`${-(large?32:16)*slot}px`);
    }
    /// 引用、邮件、审阅使用设备大小相同的原生图标，同时保留控件原先的可缩放图形。
    if (asset?.documentGlyph) {
      const {large,slot}=asset.documentGlyph;
      if (node.classList.contains('glyph-text')) {
        const bitmap=node.ownerDocument.createElement('span');
        bitmap.className=`icon ${marker.className}`;
        bitmap.setAttribute('aria-hidden','true');
        bitmap.append(node);
        node=bitmap;
      }
      node.dataset.wordDocumentGlyph=large?'large':'small';
      node.style.setProperty('--word-document-glyph-x',`${-(large?32:16)*slot}px`);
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

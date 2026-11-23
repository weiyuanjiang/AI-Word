/**
 * @file word-menu-navigation.js
 * @brief 计算命令列表和图形图库中的本机菜单键盘位置。
 */

/** @brief 可获得菜单焦点的命令、预览选项和图库容器。 */
const optionSelector='button,[role="option"][tabindex]';
const gallerySelector='[data-word-grid-nav],.table-grid,.color-grid,.symbol-grid,.word-bullet-gallery,.word-number-gallery,'+
  '.word-quick-style-grid,.word-document-templates,.word-model-view-grid,.word-table-style-tiles,.word-chart-format-gallery';

/**
 * @brief 收集可见且可执行的菜单命令，保持显示顺序。
 * @param {HTMLElement} panel 当前菜单或图库。
 * @returns {HTMLElement[]} 可以通过方向键操作的控件。
 */
export function wordMenuChoices(panel) {
  /// 由浏览器计算实际可见性，避免焦点落在折叠区或禁用命令上。
  return Array.from(panel.querySelectorAll(optionSelector)).filter(item=>
    !item.matches(':disabled,[aria-disabled="true"]')&&item.getClientRects().length);
}

/**
 * @brief 获取普通列表或多列图库的下一个焦点项。
 * @param {HTMLElement} panel 当前菜单面板。
 * @param {HTMLElement} current 当前焦点。
 * @param {string} key 按下的方向键或边界键。
 * @returns {HTMLElement|undefined} 下一可执行命令。
 */
export function wordMenuNext(panel,current,key) {
  /// 列表上下键按顺序循环，Home 与 End 直接到达首尾命令。
  const choices=wordMenuChoices(panel);
  if (!choices.length) return;
  if (key==='Home') return choices[0];
  if (key==='End') return choices.at(-1);
  const vertical=key==='ArrowUp'||key==='ArrowDown';
  const horizontal=key==='ArrowLeft'||key==='ArrowRight';
  if (!vertical&&!horizontal) return;
  const index=choices.indexOf(current);
  const direction=key==='ArrowUp'||key==='ArrowLeft'?-1:1;
  const gallery=current.closest(gallerySelector);
  const grid=gallery&&getComputedStyle(gallery).gridTemplateColumns;
  if (gallery&&grid&&grid!=='none') {
    /// 沿图库的真实列数跨行移动，跳过当前位置之后的禁用格。
    const columns=grid.trim().split(/\s+/).length;
    const cells=Array.from(gallery.querySelectorAll(optionSelector));
    const jump=direction*(vertical?columns:1);
    let offset=cells.indexOf(current)+jump;
    while (cells[offset]) {
      if (choices.includes(cells[offset])) return cells[offset];
      offset+=jump;
    }
    if (horizontal) return;
    /// 越过图库边缘时直接进入相邻命令区，避免重新经过最后一行。
    const boundary=choices.indexOf(cells.filter(cell=>choices.includes(cell)).at(direction>0?-1:0));
    return choices[(choices.length+boundary+direction)%choices.length];
  }
  if (!vertical) return;
  if (index<0) return direction>0?choices[0]:choices.at(-1);
  return choices[(choices.length+index+direction)%choices.length];
}

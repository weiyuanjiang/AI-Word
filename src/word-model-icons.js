/** @file word-model-icons.js
 *  @brief 按桌面 Word 视图框绘制三维格式窗格的矢量图标。
 */

/** @brief 与本机三维模型工具组相同的 32 像素矢量轮廓。 */
export const officeModelVectors={
  ModelInsert:'<path d="M16 3 28 10v13l-12 7L4 23V10zM4 10l12 7 12-7M16 17v13" fill="none" stroke="#2b75aa" stroke-width="1.6"/>',
  ModelReset:'<path d="m16 3 12 7v13l-12 7-12-7V12m3-3 9 6 12-5m-12 5v15" fill="none" stroke="#4a5157" stroke-width="1.55"/><path d="M10 12 3 8l7-5m-7 5c7-1 11 1 12 6" fill="none" stroke="#2e789a" stroke-width="1.5" stroke-linecap="round" stroke-linejoin="round"/>',
  ModelAltText:'<path d="M3 6h23v18H3zM6 20l5-5 4 4 4-6 5 6" fill="none" stroke="#474747" stroke-width="1.6"/><circle cx="10" cy="11" r="2" fill="#317db1"/><path d="M22 16h7v12h-9v-8zm.5 6h4m-4 3h4" fill="#fff" stroke="#34779d" stroke-width="1.2"/>',
};

/// 同一套路径用于默认状态、悬停和按下，线宽对应 24 像素的原生网格。
const paneGlyphs={
  fill:'<path d="M8.4 8.8 15 3.9l7.7 6.9-8.1 9.9-8.2-7.9 1.5-2.1m1 2.9-2.5 2.9-4.2-4.4 5.3-5.4 3 2.9m.2.2C11.8 5.2 9.9.1 8.1 1.4c-1.8 1.4.2 7.9 5.4 11.5"/><path d="M18.2 16.7v4.4l1-1.8v-4.1" fill="currentColor" stroke="none"/>',
  effects:'<path d="M12 1.8 22.2 9.5l-4.1 9.6H6.2L2 9.5Z"/><path d="M6.3 20.6h11.6m-11.1 1.5h10.6" stroke-opacity=".58"/>',
  size:'<path d="M8 2.8h13.7v3.5H8zM8 7.6h6.3v13.5H8zM15.5 7.6h6.2v6.1h-6.2zM15.5 14.9h6.2v6.2h-6.2z" fill="currentColor" stroke="none"/><path d="M2.3 9.5h4m-4 8.4h4m-.2 4.4H2.3m0-17.2h3.8" stroke-opacity=".7"/>',
  model:'<path d="M11.8 1.9 21.5 7v10l-9.7 5.1-9.5-5.1V7zM2.3 7l9.5 5.3L21.5 7m-9.7 5.3v9.8M7.1 4.3l9.5 5.3"/><path d="M16.6 9.6V14l2.6-1.5v-4z" fill="#80acc9" stroke="none"/>',
  preset:'<path d="M9 2.3 16.8 6.6v7.3L9 18l-6.9-4.1V6.6zM2.1 6.6 9 10.3l7.8-3.7M9 10.3V18"/><path d="M16.3 13.1h1.4l.9 1.5 1.5.5v1.8l-1.4.6-.7 1.5h-1.9l-.7-1.4-1.4-.7v-1.8l1.6-.7z" fill="#93bedb"/>'
};

/**
 * @brief 输出三维格式页签或预设按钮内的清晰图标。
 * @param {string} name 图标标识。
 * @returns {string} 装饰性矢量标记，名称由外层按钮提供。
 */
export function wordModelPaneIcon(name) {
  /// 保持原生 24 像素视图框，在不同 DPI 上按矢量重新采样。
  return `<svg viewBox="0 0 24 24" aria-hidden="true" fill="none" stroke="currentColor" stroke-width="0.9"
    stroke-linejoin="round" stroke-linecap="round">${paneGlyphs[name]||paneGlyphs.model}</svg>`;
}

/**
 * @brief 为轴向增减绘制对应方向的弧线与箭头。
 * @param {string} axis 当前编辑的旋转轴。
 * @param {boolean} increasing 要呈现的弧线方向。
 * @returns {string} 旋转 15 度按钮中的矢量图标。
 */
export function wordModelAxisIcon(axis,increasing) {
  /// 使用固定的深灰参考轴与蓝色转动弧，区别 X、Y、Z 三个方向。
  const angle=axis==='x'?90:axis==='z'?42:0;
  return `<svg viewBox="0 0 20 20" aria-hidden="true" fill="none" stroke-width="1.05" stroke-linejoin="round" stroke-linecap="round">
    <g transform="rotate(${angle} 10 10)"><path stroke="#666b70" d="M2 13h16M10 3v14" stroke-opacity=".75"/>
    <g ${increasing?'transform="translate(20 0) scale(-1 1)"':''}><path stroke="#0878ab" d="M16.1 12.5c1.3-3.7-1.2-7.2-6-7.2-3.4 0-6 1.4-6 4.5 0 2.6 2.4 4 5.4 3.9m-2.1-2.2 2.3 2.2-2.5 2.1"/></g></g></svg>`;
}

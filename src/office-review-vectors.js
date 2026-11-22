/** @file office-review-vectors.js
 *  @brief 提供审阅、视图和帮助命令使用的 Word 风格矢量图标。
 */

/** @brief 图标中的主题强调色和纸张颜色。 */
const accent = 'var(--office-vector-accent)';
const paper = 'var(--office-vector-paper)';
const blue = '#4f9fc8';
const green = '#398b57';
const red = '#c94747';

/**
 * @brief 生成具有统一线宽和端点的 SVG 轮廓。
 * @param {string} path SVG 路径。
 * @param {string} color 线条颜色。
 * @param {number} width 线宽。
 * @returns {string} SVG 路径标记。
 */
const stroke = (path, color = 'currentColor', width = 1.15) =>
  `<path d="${path}" fill="none" stroke="${color}" stroke-width="${width}" stroke-linecap="round" stroke-linejoin="round"/>`;

/** @brief 常用的批注气泡、文档和窗口基础轮廓。 */
const bubble = `<path d="M3 5h24v17H15l-6 5v-5H3Z" fill="${paper}" stroke="currentColor" stroke-width="1.15"/>`;
const page = `<path d="M6 2.5h13l7 7v20H6Z" fill="${paper}" stroke="currentColor" stroke-width="1.15"/>${stroke('M19 2.5v7h7')}`;
const windows = `<rect x="2.5" y="4" width="20" height="17" fill="${paper}" stroke="currentColor" stroke-width="1.1"/>` +
  `<rect x="9" y="11" width="20" height="17" fill="${paper}" stroke="currentColor" stroke-width="1.1"/>`;

/** @brief 与本机 Word 对应的审阅、视图和帮助图标。 */
export const officeReviewVectors = {
  /** @brief 删除批注。 */
  ReviewDeleteComment: bubble + stroke('M18 11l7 7m0-7-7 7',red,1.7),
  /** @brief 转到上一条批注。 */
  ReviewPreviousCommentWord: bubble + stroke('M11 14h11m-11 0 4-4m-4 4 4 4',accent,1.5),
  /** @brief 转到下一条批注。 */
  ReviewNextCommentWord: bubble + stroke('M10 14h11m0 0-4-4m4 4-4 4',accent,1.5),
  /** @brief 显示批注窗格。 */
  ShowCommentGutter: bubble + stroke('M7 10h15M7 14h15M7 18h10',accent),
  /** @brief 修订文档。 */
  ReviewTrackChanges: page + stroke('M9 11h11M9 15h10M9 19h7') +
    `<path d="m17 24 8-8 2.5 2.5-8 8-3.2.8Z" fill="${blue}" stroke="${accent}" stroke-width="1"/>`,
  /** @brief 限制编辑。 */
  RestrictEditing: page + `<rect x="16" y="19" width="12" height="10" rx="1" fill="#f6c976" stroke="#a87721" stroke-width="1.1"/>` +
    stroke('M19 19v-3a3 3 0 0 1 6 0v3','#a87721',1.2),
  /** @brief 管理引文源。 */
  CitationManageSources: page + stroke('M9 12h13M9 16h13M9 20h9') +
    `<circle cx="23" cy="23" r="4.6" fill="${paper}" stroke="${accent}" stroke-width="1.2"/>` + stroke('m26.5 26.5 3 3',accent,1.3),
  /** @brief 专注视图。 */
  FocusMode: stroke('M3 11V4h7M22 4h7v7M29 21v7h-7M10 28H3v-7',accent,1.5) +
    `<rect x="10" y="9" width="12" height="14" fill="${paper}" stroke="currentColor" stroke-width="1"/>`,
  /** @brief 垂直页面移动。 */
  PageMovementVertical: `<rect x="8" y="2" width="16" height="12" fill="${paper}" stroke="currentColor"/>` +
    `<rect x="8" y="18" width="16" height="12" fill="${paper}" stroke="currentColor"/>` + stroke('M4 10v12m-3-3 3 3 3-3',accent,1.3),
  /** @brief 并排页面移动。 */
  PageMovementSideToSide: `<rect x="2" y="8" width="12" height="16" fill="${paper}" stroke="currentColor"/>` +
    `<rect x="18" y="8" width="12" height="16" fill="${paper}" stroke="currentColor"/>` + stroke('M10 4h12m-3-3 3 3-3 3',accent,1.3),
  /** @brief 平铺所有窗口。 */
  WindowArrangeAll: `<rect x="2" y="3" width="28" height="26" fill="${paper}" stroke="currentColor"/>` + stroke('M16 3v26M2 16h28',accent),
  /** @brief 同步滚动两个文档窗口。 */
  SynchronousScrolling: windows + stroke('M4 8h15M11 15h15') + stroke('M25 4v6m-2-2 2 2 2-2',accent,1.2),
  /** @brief 重设窗口排列位置。 */
  ResetWindowPosition: windows + stroke('M16 24a5 5 0 1 0 5-5m-5 5h4m-4 0v-4',accent,1.2),
  /** @brief 切换窗口。 */
  WindowSwitchMenu: windows + stroke('M4 8h15M11 15h15') + stroke('m24 23 2 2 2-2',accent,1.2),
  /** @brief 打开反馈。 */
  FileFeedback: bubble + `<circle cx="11" cy="12" r="1" fill="${accent}"/><circle cx="19" cy="12" r="1" fill="${accent}"/>` + stroke('M10 17q5 4 10 0',accent),
  /** @brief 查看新增功能。 */
  WhatsNew: `<path d="M16 2 18.7 11.3 28 14 18.7 16.7 16 26 13.3 16.7 4 14 13.3 11.3Z" fill="${paper}" stroke="${accent}" stroke-width="1.1"/>` +
    stroke('M25 23v6m-3-3h6',green,1.2),
};

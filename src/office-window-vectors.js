/**
 * @file office-window-vectors.js
 * @brief 定义窗口标题栏和快速访问工具栏的小尺寸图标。
 */

/** @brief 使用 16 像素视图框保留撤消、保存和菜单箭头的原始线宽。 */
export const officeWindowVectors={
  /// 软盘的读写窗口与紫色边框在浅色及高密度屏幕上保持清楚。
  FileSave:
    '<path d="M1.5 1.5h10.9l2.1 2.2v10.8h-13z" fill="#b15bb2" stroke="#873a89" stroke-width=".8"/>'+
    '<path d="M4 2h7.2v5.3H4zM4 9.3h8.2v4.9H4z" fill="#fff"/>'+
    '<path d="M8.8 2.1h1.6v3.9H8.8zM5.2 10.4h5.8v.75H5.2z" fill="#9e4ca2"/>',
  /// 两个方向的历史命令使用相同轮廓，禁用状态由控件处理。
  Undo:
    '<path d="M2.7 8.5V3.2m0 5.3h5.2M2.9 8.1C4.2 4.7 6.5 3 9.1 3a4.5 4.5 0 0 1 4.5 4.4c0 2.9-2.1 4.7-5.8 5.9" fill="none" stroke="currentColor" stroke-width="1.05" stroke-linecap="round" stroke-linejoin="round"/>',
  RedoOrRepeat:
    '<path d="M12.2 5.2H8m4.2 0V1.3m-.6 3.6A6.1 6.1 0 1 0 14 8.2" fill="none" stroke="currentColor" stroke-width="1.05" stroke-linecap="round" stroke-linejoin="round"/>',
  /// 下拉标记在横线下保留一个窄的向下箭头。
  QuickAccessCustomize:
    '<path d="M5 5.2h6M5.7 8l2.3 2.8L10.3 8" fill="none" stroke="currentColor" stroke-width="1.05" stroke-linecap="round" stroke-linejoin="round"/>',
};

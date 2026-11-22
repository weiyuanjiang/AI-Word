/**
 * @file office-home-vectors.js
 * @brief 绘制开始选项卡折叠命令及样式菜单的图标。
 */

/** @brief 按 32 像素功能区图标的坐标和颜色绘制各命令。 */
export const officeHomeVectors = {
  /// 样式按钮由字号标记、笔锋和蓝色笔迹构成。
  QuickStylesGallery:
    '<path d="M2 24.5 10.1 4.5h2.5l4.7 15.1h-2.6l-1.3-4.1H7.9l-3.4 9H2Zm6.7-11.1h4.1l-1.6-6.2-2.5 6.2Z" fill="currentColor"/>'+
    '<path d="M19.6 20.5c4-3.9 7.8-8.4 10.4-8.5.2 1.8-3.9 6.5-7.1 10.8l-3.3-2.3Z" fill="var(--office-vector-paper)" stroke="currentColor" stroke-width="1.05"/>'+
    '<path d="M19.8 20.6c-2.6.5-3.1 2-4.1 4.1-1.2 2.6-3.2 3.6-5.7 3.6 3.1 2.2 8.2 2.1 10.7-1 1.2-1.5 1.3-2.7 2-4.6l-2.9-2.1Z" fill="#2789c4"/>'+
    '<path d="M12.2 28.7c2.6 0 5-1.1 6.3-3.4" fill="none" stroke="#78b6df" stroke-width="1.25" stroke-linecap="round"/>',
  /// 折叠编辑与主查找命令采用相同的放大镜轮廓。
  NavigationPaneFind:
    '<circle cx="20.6" cy="11.5" r="9.1" fill="none" stroke="currentColor" stroke-width="1.14"/>'+
    '<path d="m14.1 18.2-4.2 4.4m1.3-1.1-8.4 8.8" fill="none" stroke="currentColor" stroke-width="1.55" stroke-linecap="square"/>',
  /// 麦克风胶囊与支架分开着色，适配发言按钮的高 DPI 渲染。
  Dictate:
    '<rect x="10.8" y="2.1" width="10.4" height="19.3" rx="5.2" fill="#78b5df" stroke="#275775" stroke-width="1.03"/>'+
    '<path d="M13.1 6.5c0-1.3.8-2.2 1.8-2.6" fill="none" stroke="#b8d9ec" stroke-width="1.05" stroke-linecap="round"/>'+
    '<path d="M7.6 16.6v1.8a8.4 8.4 0 0 0 16.8 0v-1.8m-8.4 10v3.2" fill="none" stroke="currentColor" stroke-width="1.18" stroke-linecap="round"/>',
  /// 编辑器使用带笔尖的蓝色诊断标识，保持与审阅选项卡一致。
  Editor:
    '<path d="M13 11.5h15.2a3.1 3.1 0 0 1 0 6.2H9.9zm-3.9 7.7h16.1a2.8 2.8 0 0 1 0 5.6H6.8zm-3.7 7h13.2a2.3 2.3 0 0 1 0 4.6H2.1z" fill="#185abd"/>'+
    '<path d="m2.4 22.6 12.9-17.5 5.3 3.7L7.2 26.5 2 30.2z" fill="var(--office-vector-paper)" stroke="#174a83" stroke-width="1.15" stroke-linejoin="round"/>'+
    '<path d="m14.2 6.8 2.6-3.5c.6-.8 1.4-.9 2.3-.2L22 5.2c.7.5.8 1.4.3 2.1l-2.8 3.5zM2.8 25.2l3.8 2.5L2 30.2z" fill="#185abd"/>',
  /// 替换命令以两个字母和弯曲箭头显示文字的转换。
  ReplaceDialog:
    '<path d="M7 4v12m0-5c4-5 10-1 9 3-1 4-6 5-9 1m17 5c-5-4-9 0-8 4s6 5 9 3" fill="none" stroke="#477da1" stroke-width="1.6" stroke-linecap="round"/>'+
    '<path d="M20 4c5 0 8 3 8 7m-4-2 4 3 2-4M6 20c0 5 4 8 8 8m-4-4 4 4-4 2" fill="none" stroke="#6f5588" stroke-width="1.35" stroke-linecap="round" stroke-linejoin="round"/>',
  /// 选择命令使用可辨认的鼠标指针和编辑纸面配色。
  SelectMenu:
    '<path d="M7 3v23l6.2-5.5 4.8 9 4.4-2.4-4.7-8.8 8.3-.9L7 3Z" fill="#f3f5f5" stroke="currentColor" stroke-width="1.35" stroke-linejoin="round"/>',
  /// 添加及应用样式的各自末尾标识与格式刷共同使用文字外形。
  QuickStylesNew:
    '<path d="M3 25 10 5h3l7 20m-14-8h11m4 7h10m-5-5v10" fill="none" stroke="currentColor" stroke-width="1.8" stroke-linejoin="round"/>'+
    '<path d="M21 24h10m-5-5v10" fill="none" stroke="#40895a" stroke-width="1.7"/>',
  QuickStylesApply:
    '<path d="M3 25 10 5h3l7 20m-14-8h11" fill="none" stroke="currentColor" stroke-width="1.8" stroke-linejoin="round"/>'+
    '<path d="M18 25h12m-4-4 4 4-4 4" fill="none" stroke="#277feb" stroke-width="1.62" stroke-linejoin="round"/>',
};

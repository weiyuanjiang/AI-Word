/**
 * @file word-ui-preferences.js
 * @brief 校对本地功能区配置和用户自定义键盘快捷键。
 */

/** @brief 可通过本机快捷键执行的命令和固定参数。 */
export const wordShortcutCommands=Object.freeze({
  bold:['加粗','mark','bold'],italic:['倾斜','mark','italic'],underline:['下划线','mark','underline'],
  undo:['撤消','undo'],redo:['恢复','redo'],save:['保存','save'],find:['查找','find'],
  paragraph:['段落','paragraphDialog'],font:['字体','fontDialog'],table:['插入表格','tableDialog'],
  equation:['插入公式','equationEdit'],comment:['新建批注','newComment'],print:['打印','showPrint'],
});

/** @brief 按快速访问菜单顺序登记本地命令、默认状态和按钮标识。 */
export const wordQuickAccessCommands=Object.freeze([
  ['quickAutoSave','自动保存',true,'quick-autosave'],
  ['quickNew','新建',false,'quick-new'],
  ['quickOpen','打开',false,'quick-open'],
  ['quickSave','保存',true,'quick-save'],
  ['quickPrintDirect','快速打印',false,'quick-print-direct'],
  ['quickPrint','打印预览和打印',false,'quick-print'],
  ['quickEditor','编辑器',false,'quick-editor'],
  ['quickReadAloud','大声朗读',false,'quick-read-aloud'],
  ['quickUndo','撤消',true,'quick-undo'],
  ['quickRedo','重做',true,'quick-redo'],
  ['quickDrawTable','绘制表格',false,'quick-draw-table'],
  ['quickTouchMode','触摸/鼠标模式',false,'quick-touch-mode'],
]);

/**
 * @brief 读取快速访问命令的显示配置。
 * @param {object} prefs 当前用户偏好。
 * @param {Array} command 命令配置。
 * @returns {boolean} 命令当前是否显示。
 */
export function wordQuickAccessVisible(prefs,command) {
  /// 旧版将撤消与重做合并设置，首次使用时继承原来的可见性。
  const [key,,defaultValue]=command;
  const previous=key==='quickRedo'?prefs.quickUndo:undefined;
  return Boolean(prefs[key]??previous??defaultValue);
}

/**
 * @brief 以用户顺序排列工具栏并补充新增命令。
 * @param {string[]} order 用户保存的按钮顺序。
 * @returns {string[]} 当前功能区支持的按钮顺序。
 */
export function wordQuickAccessOrder(order=[]) {
  /// 从旧版合并撤消设置迁移时，将缺省的自动保存保留在前面。
  const keys=wordQuickAccessCommands.map(([key])=>key);
  const saved=Array.isArray(order)?order:[];
  return [...new Set([...(saved.includes('quickAutoSave')?[]:['quickAutoSave']),...saved,...keys])]
    .filter(key=>keys.includes(key));
}
/**
 * @brief 将键盘事件转换为统一快捷键表示。
 * @param {KeyboardEvent} event 组合键事件。
 * @returns {string} 可保存的键名，普通输入时为空。
 */
export function wordShortcutKey(event) {
  /// 只允许带修饰键的字母、数字和功能键，避免拦截正文输入。
  if(!event.ctrlKey&&!event.altKey&&!event.metaKey) return '';
  const key=event.key.toUpperCase();
  if(!/^(?:[A-Z0-9]|F[1-9]|F1[0-2])$/.test(key)) return '';
  return [event.ctrlKey&&'Ctrl',event.altKey&&'Alt',event.shiftKey&&'Shift',event.metaKey&&'Win',key].filter(Boolean).join('+');
}

/**
 * @brief 仅保留支持的快捷键与明确的本地命令。
 * @param {object} input 原始键盘分配。
 * @returns {object} 经校验的键位配置。
 */
export function wordShortcutBindings(input) {
  const result={};
  if(!input||typeof input!=='object'||Array.isArray(input)) return result;
  /// 导入的设置不能指定应用内部动作、路径或脚本。
  for(const [key,command] of Object.entries(input).slice(0,80)) {
    if(/^(?:Ctrl\+|Alt\+|Win\+)(?:Alt\+|Shift\+|Win\+)*([A-Z0-9]|F[1-9]|F1[0-2])$/.test(key)&&Object.hasOwn(wordShortcutCommands,command)) {
      result[key]=command;
    }
  }
  return result;
}

/**
 * @brief 校验并提取可备份的界面配置。
 * @param {object} input 便携版配置或导入数据。
 * @param {string[]} tabs 应用支持的功能区选项卡。
 * @param {string[]} quick 应用支持的快速访问工具。
 * @returns {object} 可安全应用的配置字段。
 */
export function wordUiPreferences(input,tabs,quick) {
  /// 只导入与功能区、快速访问、键盘有关的设置，其他属性保持独立。
  const order=(keys,valid)=>Array.isArray(keys)?[...new Set(keys.filter(key=>valid.includes(key)))]:[];
  const flags=Object.fromEntries(quick.filter(key=>typeof input?.[key]==='boolean').map(key=>[key,input[key]]));
  return {...flags,
    ribbonTabOrder:order(input?.ribbonTabOrder,tabs),hiddenRibbonTabs:order(input?.hiddenRibbonTabs,tabs),
    quickOrder:order(input?.quickOrder,quick),quickBelowRibbon:Boolean(input?.quickBelowRibbon),
    quickHidden:Boolean(input?.quickHidden),touchMode:Boolean(input?.touchMode),
    developer:Boolean(input?.developer),shortcutBindings:wordShortcutBindings(input?.shortcutBindings),
  };
}

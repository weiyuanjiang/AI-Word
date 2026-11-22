import { Extension } from '@tiptap/core';
import { Plugin, PluginKey } from '@tiptap/pm/state';
import { Decoration, DecorationSet } from '@tiptap/pm/view';

/** @brief 标识编辑器中的空白字符标记插件。 */
const formattingMarksKey = new PluginKey('wordFormattingMarks');

/**
 * @brief 为文档中的空格和制表符创建显示装饰。
 * @param {import('@tiptap/pm/model').Node} document 编辑器文档。
 * @param {{spaces: boolean, tabs: boolean}} settings 当前显示选项。
 * @returns {DecorationSet} 不改变文档内容的装饰集合。
 */
function formattingDecorations(document, settings) {
  /// 关闭两种标记时直接使用空集合，避免遍历长文档。
  if (!settings.spaces && !settings.tabs) return DecorationSet.empty;
  /// 收集每个空白字符的位置，使用编辑器装饰保持原始文字和光标位置。
  const decorations = [];
  document.descendants((node, position) => {
    /// 仅文本节点含有需要显示的空格或制表符。
    if (!node.isText) return;
    /// 按 UTF-16 偏移创建装饰，使用与 ProseMirror 一致的位置计数。
    for (const match of node.text.matchAll(/[ \t]/g)) {
      const isTab = match[0] === '\t';
      if ((isTab && !settings.tabs) || (!isTab && !settings.spaces)) continue;
      decorations.push(Decoration.inline(position + match.index, position + match.index + 1, {
        class: isTab ? 'word-tab-mark' : 'word-space-mark',
      }));
    }
  });
  /// 返回与当前文档绑定的装饰集合。
  return DecorationSet.create(document, decorations);
}

/** @brief 在文档变化时维护格式标记的显示装饰。 */
export const FormattingMarks = Extension.create({
  name: 'wordFormattingMarks',
  /** @brief 注册与编辑器生命周期一致的 ProseMirror 插件。 */
  addProseMirrorPlugins() {
    /// 插件状态保存选项和装饰，文档变化时重新计算位置。
    return [new Plugin({
      key: formattingMarksKey,
      state: {
        /** @brief 初始化为空白字符标记关闭的状态。 */
        init: () => ({ settings: { spaces: false, tabs: false }, decorations: DecorationSet.empty }),
        /** @brief 根据新的显示选项或文档内容更新装饰。 */
        apply(transaction, previous) {
          /// 优先读取调用方提供的新选项，并保留原有选项。
          const settings = transaction.getMeta(formattingMarksKey) || previous.settings;
          if (!transaction.docChanged && settings === previous.settings) return previous;
          /// 新文档或新选项需要重新生成装饰。
          return { settings, decorations: formattingDecorations(transaction.doc, settings) };
        },
      },
      props: {
        /** @brief 将当前装饰交给编辑器绘制。 */
        decorations: state => formattingMarksKey.getState(state)?.decorations || DecorationSet.empty,
      },
    })];
  },
});

/**
 * @brief 将格式标记设置同步到一个编辑器实例。
 * @param {import('@tiptap/core').Editor} editor 当前编辑器。
 * @param {{marks?: boolean, spaceMarks?: boolean, tabMarks?: boolean}} preferences 用户显示选项。
 * @returns {void} 此操作仅更新显示，不修改文档或撤消历史。
 */
export function syncFormattingMarks(editor, preferences) {
  /// 销毁中的编辑器不再接收显示事务。
  if (!editor || editor.isDestroyed) return;
  /// “显示所有格式标记”覆盖单项设置，关闭后恢复单项状态。
  const settings = {
    spaces: Boolean(preferences.marks || preferences.spaceMarks),
    tabs: Boolean(preferences.marks || preferences.tabMarks),
  };
  /// 仅在设置变化时派发事务，避免反复重绘。
  const previous = formattingMarksKey.getState(editor.state)?.settings;
  if (previous?.spaces === settings.spaces && previous?.tabs === settings.tabs) return;
  editor.view.dispatch(editor.state.tr.setMeta(formattingMarksKey, settings).setMeta('addToHistory', false));
}

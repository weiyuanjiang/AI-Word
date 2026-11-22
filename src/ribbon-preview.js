/**
 * @file ribbon-preview.js
 * @brief 生成功能区实时预览修饰和 Word 屏幕提示。
 */
import { Extension } from '@tiptap/core';
import { Plugin, PluginKey } from '@tiptap/pm/state';
import { Decoration, DecorationSet } from '@tiptap/pm/view';
import { fontName } from './model.js';
import { wordFontCss } from './word-typography.js';
import { cssUnderlineStyle } from './word-underline.js';

const previewKey=new PluginKey('wordRibbonPreview');

/** @brief 在选区上放置临时绘制标记，保持编辑记录与文档内容独立。 */
export const RibbonPreview=Extension.create({
  name:'wordRibbonPreview',
  /** @brief 注册随文档或选区改变而自动清除的预览插件。 */
  addProseMirrorPlugins() {
    return [new Plugin({
      key:previewKey,
      state:{
        init:()=>DecorationSet.empty,
        apply(transaction,previous) {
          /// 预览为空、编辑内容改变或移动选区时清理临时样式。
          const style=transaction.getMeta(previewKey);
          if (style===undefined) return transaction.docChanged||transaction.selectionSet?DecorationSet.empty:previous;
          const {from,to}=transaction.selection;
          if (!style || from===to) return DecorationSet.empty;
          return DecorationSet.create(transaction.doc,[Decoration.inline(from,to,{class:'word-format-preview',style})]);
        },
      },
      props:{decorations:state=>previewKey.getState(state)},
    })];
  },
});

/**
 * @brief 根据当前悬停的格式命令开启或清除实时预览。
 * @param {import('@tiptap/core').Editor|null} editor 当前编辑器。
 * @param {HTMLElement|null} button 对应的图库选项。
 */
export function previewRibbonCommand(editor,button) {
  /// 仅预览字符格式，确认命令仍由普通点击路径写入。
  if (!editor || editor.isDestroyed) return;
  const {action,arg}=button?.dataset || {};
  let style='';
  if (action==='setFont' && arg) style='font-family:'+wordFontCss(fontName(arg));
  if (action==='setFontSize' && Number(arg)>0) style='font-size:'+Number(arg)+'pt';
  if (action==='underlineStyle' && arg) style=arg==='none'?'text-decoration:none':'text-decoration-line:underline;text-decoration-style:'+cssUnderlineStyle(arg);
  if (action==='textEffect') style=button.firstElementChild?.style.cssText || '';
  if (style || previewKey.getState(editor.state)!==DecorationSet.empty) editor.view.dispatch(editor.state.tr.setMeta(previewKey,style));
}

/** @brief 补充常用命令的屏幕提示说明。 */
const featureDescriptions={
  insertTable:'插入或绘制表格，并使用内置表格模板。',
  fontFamilies:'选择文字的字体。',
  fontSizes:'选择或直接输入文字大小。',
  bulletStyles:'选择项目符号及其格式。',
  numberingStyles:'选择编号格式。',
  underlineStyles:'为选中的文字添加下划线样式。',
  chart:'插入图表以显示和比较数据。',
  margins:'设置整页内容到纸张边缘的距离。',
};

/**
 * @brief 安装依照 Word 屏幕提示样式显示的功能区提示。
 * @param {Function} preference 返回当前的提示样式。
 */
export function bindRibbonTips(preference) {
  /// 使用单个提示元素，统一处理命令名、说明、显示延迟和屏幕边界。
  const tip=document.createElement('div');
  tip.className='word-screen-tip';
  tip.setAttribute('role','tooltip');
  tip.hidden=true;
  document.body.append(tip);
  let hovered;
  let timer;
  const hide=()=>{
    clearTimeout(timer);
    tip.hidden=true;
  };
  const leave=()=>{
    hide();
    if (hovered?.node.isConnected) hovered.node.title=hovered.title;
    hovered=null;
  };
  document.addEventListener('pointerover',event=>{
    const node=event.target.closest('.ribbon button[title],.word-mini-toolbar button[title]');
    if (!node || hovered?.node===node || !node.title || node.disabled) return;
    leave();
    hovered={node,title:node.title};
    node.title='';
    const mode=preference();
    if (mode==='none') return;
    timer=setTimeout(()=>{
      /// 仅在按钮保持悬停且菜单关闭时展示提示。
      if (!node.matches(':hover') || node.getAttribute('aria-expanded')==='true') return;
      const heading=document.createElement('strong');
      heading.textContent=hovered.title;
      tip.replaceChildren(heading);
      const description=mode==='feature'?featureDescriptions[node.dataset.menu || node.dataset.action]:'';
      if (description) {
        const line=document.createElement('span');
        line.textContent=description;
        tip.append(line);
      }
      tip.hidden=false;
      const anchor=node.getBoundingClientRect();
      tip.style.left=Math.max(4,Math.min(anchor.left,innerWidth-tip.offsetWidth-4))+'px';
      tip.style.top=Math.max(4,Math.min(anchor.bottom+3,innerHeight-tip.offsetHeight-4))+'px';
    },620);
  });
  document.addEventListener('pointerout',event=>{
    if (hovered?.node.contains(event.target) && !hovered.node.contains(event.relatedTarget)) leave();
  });
  document.addEventListener('pointerdown',hide,true);
  document.addEventListener('keydown',hide,true);
}

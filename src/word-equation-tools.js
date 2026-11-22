/**
 * @file word-equation-tools.js
 * @brief 将原生公式节点接入编辑器、功能区和公式编辑窗口。
 */
import { Node } from '@tiptap/core';
import { NodeSelection } from '@tiptap/pm/state';
import { dialog, field } from './dialogs.js';
import { escapeHtml as h } from './model.js';
import { menuItems } from './ui.js';
import { createOfficeMath, equationRoot, mathSpec, readWordEquation } from './word-equations.js';
/** @brief 公式结构菜单提供可立即修改的示例。 */
export const equationSamples = {
  equationGallery: [['二次方程求根公式','x=(-b+sqrt(b^2-4ac))/(2a)'],['勾股定理','a^2+b^2=c^2'],
    ['圆的面积','A=πr^2'],['圆周长','C=2πr']],
  equationFraction: [['分数','frac(a,b)'],['带括号的分数','(a/b)']],
  equationScript: [['上标','x^2'],['下标','x_i'],['下标和上标','x_i^2']],
  equationRadical: [['平方根','sqrt(x)'],['立方根','root(3,x)']],
  equationBracket: [['圆括号','(a+b)'],['方括号','[a+b]'],['绝对值','abs(x)']],
  equationFunction: [['正弦','sin(x)'],['余弦','cos(x)'],['对数','log(x)']],
  equationMatrix: [['2×2 矩阵','matrix(a,b;c,d)'],['3×3 单位矩阵','matrix(1,0,0;0,1,0;0,0,1)']],
  equationOperator: [['求和','sum(i=0,n,a_i)'],['定积分','integral(0,1,x^2)'],['无穷符号','∞']],
};

/** @brief 文档行内公式扩展，支持选择、复制、打印和撤销。 */
export const WordEquation = Node.create({
  name:'wordEquation', group:'inline', inline:true, atom:true, selectable:true,
  addAttributes() {
    /// 属性全部由专用渲染器写出，普通 HTML 粘贴不会触发 Office 公式读取。
    return {
      xml:{default:'',rendered:false}, linear:{default:'',rendered:false},
      display:{default:false,rendered:false}, linearView:{default:false,rendered:false},
    };
  },
  /** @brief 从便携版自己的剪贴板标记恢复公式。 */
  parseHTML() {
    return [{tag:'span[data-word-equation]',getAttrs:element=>{
      /// 剪贴板公式依旧通过命名空间与大小验证。
      const root = equationRoot(element.dataset.wordEquation);
      return root ? readWordEquation(root)?.attrs || false : false;
    }}];
  },
  /** @brief 渲染当前公式的专业或线性模式。 */
  renderHTML({node}) {
    const {xml,linear,display,linearView} = node.attrs;
    const root = equationRoot(xml);
    /// 用 MathML 显示结构，DOM 属性可以在跨窗口复制时保留可编辑公式。
    return ['span',{'data-word-equation':root?xml:'','class':'word-equation'+(display?' word-equation-display':''),
      'aria-label':linear || '公式','contenteditable':'false'},
      root&&!linearView?['http://www.w3.org/1998/Math/MathML math',{display:display?'block':'inline'},mathSpec(root)]:linear];
  },
  /** @brief 文本复制和搜索使用线性表示。 */
  renderText({node}) { return node.attrs.linear; },
});

/**
 * @brief 展开公式图库或结构子菜单。
 * @param {string} key 菜单标识。
 * @returns {string|null} 可执行的公式预设和新建命令。
 */
export function wordEquationMenu(key) {
  if (!Object.hasOwn(equationSamples,key)) return null;
  /// 使用已有菜单分发器，让预设与任意手工公式走相同的事务。
  const entries = equationSamples[key].map(([label,expression])=>({label,action:'equationEdit',arg:expression,glyph:'Pi'}));
  if (key==='equationGallery') entries.push(null,{label:'插入新公式(I)',action:'equationEdit',glyph:'Pi',shortcut:'Alt+='});
  return menuItems(entries);
}

/**
 * @brief 提供插入、编辑和专业／线性显示切换动作。
 * @param {object} app 当前文档应用服务。
 * @returns {object} 供功能区、键盘和正文双击共享的动作。
 */
export function wordEquationActions(app) {
  return {
    /** @brief 在当前选区插入或替换一条可编辑公式。 */
    async equationEdit(preset) {
      if (!app.isEditable()) return;
      const editor = app.editor;
      const {from,to,node} = editor.state.selection;
      const selected = node?.type.name==='wordEquation' ? node : null;
      const source = editor.state.doc;
      const initial = typeof preset==='string' ? preset : selected?.attrs.linear || (from===to?'':source.textBetween(from,to));
      /// 按输入地址保存原选区；取消对话框时保持文档事务完整。
      const result = await dialog('公式',
        '<label class="field word-equation-input"><span>公式(E)</span><textarea name="expression" rows="3" required maxlength="4096">'+h(initial)+'</textarea></label>'+
        field('显示方式(D)','placement',selected?.attrs.display?'display':'inline',{options:[['inline','嵌入文字'],['display','独立显示']]}),
        {accept:'确定',className:'office-native-dialog word-equation-dialog',setup(form) {
          /// 提交前验证表达式，允许在原输入控件中继续修改。
          const input = form.elements.expression;
          input.addEventListener('input',()=>input.setCustomValidity(''));
          form.onsubmit=event=>{
            try { createOfficeMath(input.value,form.elements.placement.value==='display'); }
            catch(error) { event.preventDefault();event.stopImmediatePropagation();input.setCustomValidity(error.message);input.reportValidity(); }
          };
        }});
      if (!result || editor!==app.editor || editor.state.doc!==source || !app.isEditable()) return;
      const display = result.placement==='display';
      const linear = result.expression.trim();
      /// 内容保持不变时保留外来公式的全部原生属性。
      const xml = selected?.attrs.linear===linear && selected.attrs.display===display ? selected.attrs.xml : createOfficeMath(linear,display);
      const next = editor.schema.nodes.wordEquation.create({xml,linear,display});
      const transaction = editor.state.tr.replaceRangeWith(from,to,next);
      const position = transaction.mapping.map(from,-1);
      if (transaction.doc.nodeAt(position)?.type===next.type) transaction.setSelection(NodeSelection.create(transaction.doc,position));
      editor.view.dispatch(transaction.scrollIntoView());
      app.state.tab = 'equation';
      editor.view.focus();
      app.renderShell();
    },
    /** @brief 保留原生结构，在编辑窗口切换显示表示。 */
    equationDisplay(mode) {
      const editor = app.editor;
      const {from,node} = editor.state.selection;
      if (!app.isEditable() || node?.type.name!=='wordEquation') return;
      /// 转换只改变屏幕表示，DOCX 始终保存可编辑公式结构。
      const transaction = editor.state.tr.setNodeMarkup(from,undefined,{...node.attrs,linearView:mode==='linear'});
      editor.view.dispatch(transaction.setSelection(NodeSelection.create(transaction.doc,from)));
      editor.view.focus();
      app.syncRibbon();
    },
  };
}

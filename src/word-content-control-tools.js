/**
 * @file word-content-control-tools.js
 * @brief 从开发工具插入、配置和填写原生 Word 控件。
 */
import {Node} from '@tiptap/core';
import {NodeSelection} from '@tiptap/pm/state';
import {checkbox,dialog,field} from './dialogs.js';
import {menuItems} from './ui.js';
import {contentControlLabels,normalizeContentControl} from './word-content-controls.js';

/** @brief 控件原子节点同时支持原生 DOCX、剪贴板和正文操作。 */
export const WordContentControl=Node.create({
  name:'wordContentControl',group:'inline',inline:true,atom:true,selectable:true,
  /** @brief 记录控件完整参数，转由专用序列化输出。 */
  addAttributes() { return {control:{default:null,rendered:false}}; },
  /** @brief 从同一应用的剪贴板重建并验证控件。 */
  parseHTML() {
    return [{tag:'span[data-word-control]',getAttrs:element=>{
      /// 粘贴后的对象获得新标识，源文档的锁定和选项继续保留。
      try {
        const control=normalizeContentControl({...JSON.parse(element.dataset.wordControl),id:null});
        return control?{control}:false;
      } catch { return false; }
    }}];
  },
  /** @brief 在正文直接提供实际的填写或切换命令。 */
  renderHTML({node}) {
    const control=normalizeContentControl(node.attrs.control);
    if(!control) return ['span',{},''];
    const text=control.kind==='checkbox'?(control.checked?'☒':'☐'):control.text||'单击此处输入。';
    /// HTML 只描述局部操作；文件输出保留原生可编辑数据。
    return ['span',{class:'word-document-control','data-word-control':JSON.stringify(control),'data-control-type':control.kind,
      'data-control-name':control.name||contentControlLabels[control.kind],contenteditable:'false'},
      ['button',{type:'button','data-action':'fillWordControl','data-arg':control.id,title:control.name||contentControlLabels[control.kind],
        'aria-label':control.name||contentControlLabels[control.kind],...(control.kind==='checkbox'?{'aria-pressed':String(control.checked)}:{})},text]];
  },
  /** @brief 纯文本或无格式粘贴转换为实际控件值。 */
  renderText({node}) {
    const control=node.attrs.control;
    return control?.kind==='checkbox'?(control.checked?'☒':'☐'):control?.text||'';
  },
});

/** @brief 展开本机开发工具提供的内容控件列表。 */
export function wordContentControlMenu(key) {
  if(key!=='wordContentControls') return null;
  /// 每个菜单项插入独立的 Word 控件类型。
  const glyphs={text:'TextCursorInput',checkbox:'SquareCheck',dropDownList:'List',comboBox:'ListChecks',date:'Calendar'};
  return menuItems(Object.entries(contentControlLabels).map(([arg,label])=>({label,action:'insertWordControl',arg,glyph:glyphs[arg]})));
}

/**
 * @brief 提供内容控件的插入、属性和填写事务。
 * @param {object} app 当前文档应用。
 * @returns {object} 可绑定到功能区及正文的动作。
 */
export function wordContentControlActions(app) {
  /** @brief 以文档位置定位目标控件，兼顾点击正文与功能区选区。 */
  function selected(id, triggerEl = null) {
    const editor=app.editor;
    if(!editor||!app.isEditable()) return null;
    const start=editor.state.selection;
    if(!id&&start.node?.type.name==='wordContentControl') return {editor,node:start.node,position:start.from};
    let target=null;
    if(id) editor.state.doc.descendants((node,pos)=>{
      /// 控件具有稳定的标识，公式和其他对象不参与定位。
      if(node.type.name==='wordContentControl'&&node.attrs.control?.id===id) target={editor,node,position:pos};
    });
    if(!target&&triggerEl&&editor.view) {
      try {
        const wrapper=triggerEl.closest('.word-document-control')||triggerEl;
        const domPos=editor.view.posAtDOM(wrapper,0);
        for (const candidate of [domPos, domPos - 1]) {
          const n=candidate>=0?editor.state.doc.nodeAt(candidate):null;
          if(n?.type.name==='wordContentControl') { target={editor,node:n,position:candidate}; break; }
        }
      } catch { /* ignore */ }
    }
    return target;
  }

  /** @brief 对仍然有效的当前节点应用控件修改。 */
  function apply(target,value) {
    const {editor,node,position}=target;
    if(!app.isEditable()||editor!==app.editor||editor.state.doc.nodeAt(position)!==node) return;
    const control=normalizeContentControl(value);
    if(!control) return;
    /// 保留所有原有标记，撤销及比较仍可处理此文档节点。
    const transaction=editor.state.tr.setNodeMarkup(position,undefined,{control},node.marks);
    editor.view.dispatch(transaction.setSelection(NodeSelection.create(transaction.doc,position)));
    editor.view.focus();
  }

  /** @brief 配置当前控件的标题、标记、可填选项和锁定状态。 */
  async function editControl(target) {
    if(!target) return;
    const control=target.node.attrs.control;
    const list=['dropDownList','comboBox'].includes(control.kind);
    const items=list?field('每行一个列表项(I)','items',control.items.map(item=>item.label).join('\n'),{type:'textarea'}):'';
    const result=await dialog('内容控件属性',field('标题(T)','name',control.name)+field('标记(G)','tag',control.tag)+items+
      checkbox('内容不可编辑','locked',control.locked),{className:'office-native-dialog'});
    if(!result) return;
    /// 空列表保留可识别的当前值，已有选项和名称可以各自独立修改。
    const choices=list?result.items.split(/\r?\n/).map(label=>control.items.find(item=>item.label===label)||{label,value:label}):[];
    apply(target,{...control,name:result.name,tag:result.tag,locked:Boolean(result.locked),items:choices});
  }

  return {
    /** @brief 将原生控件放入当前段落。 */
    insertWordControl(kind) {
      if(!app.isEditable()) return;
      /// 列表初始提供真实选项，属性窗口支持换成用户所需值。
      const control=normalizeContentControl({kind,items:['选项 1','选项 2'].map(label=>({label,value:label}))});
      if(!control) return;
      const editor=app.editor;
      const transaction=editor.state.tr;
      const start=transaction.selection.from;
      const node=editor.schema.nodes.wordContentControl.create({control});
      transaction.replaceSelectionWith(node);
      const pos=transaction.mapping.map(start,-1);
      if(transaction.doc.nodeAt(pos)?.type===node.type) transaction.setSelection(NodeSelection.create(transaction.doc,pos));
      editor.view.dispatch(transaction.scrollIntoView());
      editor.view.focus();
    },
    /** @brief 直接根据正文按钮填写控件，复选框立即切换。 */
    async fillWordControl(id, triggerEl) {
      const target=selected(id, triggerEl);
      if(!target) return;
      if(app.state.contentDesignMode) return editControl(target);
      const control=normalizeContentControl(target.node.attrs.control);
      if(!control||control.locked) return;
      if(control.kind==='checkbox') { apply(target,{...control,checked:!control.checked}); return; }
      /// 下拉选择项及日期使用对应的本地字段类型。
      const config=control.kind==='date'?{type:'date'}:['dropDownList','comboBox'].includes(control.kind)&&control.items.length?{
        options:control.items.map(item=>[item.label,item.label]),
      }:{};
      const result=await dialog(control.name||contentControlLabels[control.kind],field('内容','value',control.text,config));
      if(result) apply(target,{...control,text:result.value});
    },
    /** @brief 从开发工具打开当前选定控件属性。 */
    wordControlProperties() { return editControl(selected()); },
    /** @brief 设计模式下正文点击打开属性，并显示控件标题。 */
    toggleControlDesign() {
      /// 设计状态只影响当前编辑器和交互语义，文件值保持不变。
      app.state.contentDesignMode=!app.state.contentDesignMode;
      document.body.classList.toggle('word-control-design',app.state.contentDesignMode);
      app.syncRibbon();
    },
  };
}

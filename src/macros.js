import { Selection } from '@tiptap/pm/state';
/** @brief 本机宏命令的确认窗口使用当前编辑器名称。 */
import { productName } from '../package.json';
import { Mapping, Step } from '@tiptap/pm/transform';
import { checkbox, dialog, field } from './dialogs.js';
import { escapeHtml as h } from './model.js';
import { $, option } from './ui.js';
import { listVbaMacros } from './vba-inspect.js';
import './macro-dialog.css';

const macroName = /^[\p{L}_][\p{L}\p{N}_]{0,79}$/u;
const mapPositions = (value,offset,keys) => {
  const moved = { ...value };
  for (const key of keys) if (Number.isInteger(moved[key])) moved[key] += offset;
  return moved;
};
const shiftedStep = (value,offset) => mapPositions(value,offset,['from','to','pos','gapFrom','gapTo']);
const shiftedSelection = (value,offset) => mapPositions(value,offset,['anchor','head']);
const shortcutChoices = [['','无'], ...'456789ABCDEFGHIJKLMNOPQRSTUVWXYZ'.split('').filter(key=>key!=='M').map(key=>[key,`Ctrl+Alt+${key}`])];

export function createMacroTools({ state, currentEditor, isEditable, desktop, notify, refresh, setLayout, openWord }) {
  let recording = null;
  let playing = false;

  const lookup = id => state.macros.find(item=>item.id===id);
  function remember(update) { state.macros = update; refresh(); }

  async function definition(existing) {
    const values = await dialog(existing?'宏选项':'录制宏',
      field('宏名','name',existing?.name || `Macro${state.macros.length+1}`,{required:true}) +
      field('将宏保存在','scope','local',{options:[['local','所有文档（本机）']]}) +
      field('说明','description',existing?.description || '',{type:'textarea'}) +
      field('快捷键','shortcut',existing?.shortcut || '',{options:shortcutChoices}) +
      checkbox('添加到快速访问工具栏','pinned',existing?.pinned || false),{
        accept:'确定',
        setup(root) {
          const input = $('[name="name"]',root);
          input.maxLength=80;
          const validate = () => {
            const name = input.value.trim();
            const duplicate = state.macros.some(item=>item.id!==existing?.id && item.name.toLocaleLowerCase()===name.toLocaleLowerCase());
            input.setCustomValidity(!macroName.test(name) ? '宏名须以字母或下划线开头，可包含数字。' : duplicate ? '已有同名宏。' : '');
          };
          input.addEventListener('input',validate);
          validate();
        },
      });
    if (!values) return null;
    if (values.shortcut && state.macros.some(item=>item.id!==existing?.id && item.shortcut===values.shortcut)) {
      notify('此快捷键已分配给其他宏。');
      return null;
    }
    return { id:existing?.id || crypto.randomUUID(),name:values.name.trim(),description:values.description.trim().slice(0,500),
      shortcut:values.shortcut,pinned:Boolean(values.pinned),created:existing?.created || new Date().toISOString() };
  }

  /** @brief 从打开录制对话框前的插入点开始录制正文操作。 */
  async function record() {
    /// 读取原编辑器及文档版本，避免模态窗口关闭时的焦点变化影响录制坐标。
    const editor=currentEditor();
    if (!isEditable() || recording || !editor) return;
    const {doc,selection}=editor.state;
    const properties = await definition();
    if (!properties || !isEditable() || currentEditor()!==editor) return;
    if (editor.state.doc!==doc) { notify('文档内容在录制窗口打开时发生变化，请重新开始录制。'); return; }
    /// 同步恢复选区和焦点，后续的输入与录制基准位置保持一致。
    if (!editor.state.selection.eq(selection)) editor.view.dispatch(editor.state.tr.setSelection(selection));
    editor.view.focus();
    recording = { ...properties,base:selection.from,operations:[],paused:false,bytes:0,mapping:null };
    refresh();
  }

  function addOperation(operation) {
    const bytes = JSON.stringify(operation).length;
    if (recording.bytes+bytes>16*1024*1024 || recording.operations.length>=5000) {
      recording.paused=true;
      refresh();
      notify('宏达到录制容量上限。停止录制可保留已记录的操作。');
      return;
    }
    recording.operations.push(operation);
    recording.bytes+=bytes;
  }

  function capture(transaction,appended = []) {
    if (!recording || playing || transaction.getMeta('preventUpdate')) return;
    const steps=[];
    for (const step of [transaction,...appended].flatMap(item=>item.steps)) {
      const previousMapping=recording.mapping;
      const recordedStep=recording.paused ? null : previousMapping ? step.map(previousMapping) : step;
      if (previousMapping || !recordedStep) {
        const mapping=new Mapping();
        mapping.appendMap(step.getMap().invert());
        if (previousMapping) mapping.appendMapping(previousMapping);
        if (recordedStep) mapping.appendMap(recordedStep.getMap());
        recording.mapping=mapping;
      }
      if (recordedStep) steps.push(shiftedStep(recordedStep.toJSON(),-recording.base));
    }
    if (!steps.length) return;
    const selection=currentEditor().state.selection.toJSON();
    if (recording.mapping) for (const key of ['anchor','head']) if(Number.isInteger(selection[key])) selection[key]=recording.mapping.map(selection[key]);
    addOperation({type:'edit',steps,selection:shiftedSelection(selection,-recording.base)});
  }

  function captureLayout(patch) {
    if (recording && !recording.paused && !playing) addOperation({type:'layout',patch});
  }

  function pause() {
    if (!recording) return;
    recording.paused=!recording.paused;
    refresh();
    currentEditor()?.commands.focus();
  }

  async function stop() {
    if (!recording) return;
    const { base,bytes,paused,mapping,...result } = recording;
    if (!result.operations.length) { recording=null; refresh(); notify('本次录制没有文档编辑。'); return; }
    remember(await desktop.storeMacro(result));
    recording=null;
    refresh();
    notify(`已保存宏“${result.name}”。`);
    currentEditor()?.commands.focus();
  }

  /**
   * @brief 在当前或宏选择窗口保存的插入点重放录制操作。
   * @param {string} id 本地宏标识。
   * @param {number} [position] 打开宏窗口前的正文位置。
   */
  function run(id,position) {
    const macro = lookup(id);
    const editor = currentEditor();
    if (!macro || !editor || !isEditable() || recording || playing) return;
    const transaction = editor.state.tr;
    /// 普通工具栏按钮直接使用当前正文位置，宏窗口使用其保留的插入点。
    const origin = Number.isInteger(position)?position:editor.state.selection.from;
    let layout;
    let finalSelection;
    try {
      for (const operation of macro.operations) {
        if (operation.type==='layout') { layout={...layout,...operation.patch}; continue; }
        for (const encoded of operation.steps) {
          const applied=transaction.maybeStep(Step.fromJSON(editor.schema,shiftedStep(encoded,origin)));
          if (applied.failed) throw new Error(applied.failed);
        }
        finalSelection=operation.selection;
      }
      transaction.doc.check();
    } catch {
      notify('当前插入点无法应用这个宏。请在与录制时相同类型的文本或表格中运行。');
      return;
    }
    playing=true;
    try {
      if (transaction.docChanged) {
        if (finalSelection) {
          try { transaction.setSelection(Selection.fromJSON(transaction.doc,shiftedSelection(finalSelection,origin))); } catch { /* The mapped selection remains valid. */ }
        }
        editor.view.dispatch(transaction.setMeta('skipRevision',true).scrollIntoView());
      }
      if (layout) setLayout(layout);
    } finally { playing=false; }
    editor.commands.focus();
    notify(`宏“${macro.name}”已运行。`);
  }

  /** @brief 显示宏列表并在正文对应位置执行选中的宏。 */
  async function list() {
    /// 列表打开前记住文档和插入点，避免焦点落到窗口控件后丢失原位置。
    const editor=currentEditor(),document=editor?.state.doc,position=editor?.state.selection.from;
    const records = state.macros;
    const project = state.open ? state.document.vbaProject : null;
    const { macros: vba, inspected } = listVbaMacros(project);
    const local = records.map(item => ({ value:item.id, label:item.name }));
    const documentMacros = vba.map(item => ({ value:`vba:${item.id}`, label:item.id }));
    const current = project ? 'document' : 'all';
    const scopes = [['all','所有活动的模板和文档'], ...(state.open ? [['document',state.document.title]] : []), ['local','所有文档（本机）']];
    const result = await dialog('宏',`<div class="macro-layout"><div>
      <label class="macro-label">宏名(M)<input name="macroLabel" type="text" readonly><select name="macro" size="7" aria-label="宏列表"></select></label>
      ${field('宏的位置(A)','scope',current,{options:scopes})}<label class="macro-label">说明<p class="macro-description" aria-live="polite"></p></label></div>
      <div class="macro-buttons"><button type="submit" value="accept" data-macro-operation="run">运行(R)</button><button type="submit" value="accept" data-macro-operation="edit">选项(O)…</button><button type="submit" value="accept" data-macro-operation="delete">删除(D)</button>${state.open ? '<button type="submit" value="accept" data-macro-operation="word">在 Word 中查看…</button>' : ''}<button type="button" data-action="dismissDialog">取消</button></div>
      <input type="hidden" name="operation" value="run"></div>`,{ accept:null,cancel:null,className:'office-native-dialog macro-dialog',setup(root) {
      const select=$('[name="macro"]',root);
      const scope=$('[name="scope"]',root);
      const macroLabel=$('[name="macroLabel"]',root);
      const description=$('.macro-description',root);
      const runButton=$('[data-macro-operation="run"]',root);
      const editButton=$('[data-macro-operation="edit"]',root);
      const deleteButton=$('[data-macro-operation="delete"]',root);
      const display=()=>{
        const macro=lookup(select.value);
        const native = select.value.startsWith('vba:');
        macroLabel.value=select.selectedOptions[0]?.textContent || '';
        runButton.disabled=native ? false : (!macro || !isEditable() || Boolean(recording));
        runButton.textContent=native ? '在 Word 中运行…' : '运行(R)';
        editButton.textContent=native ? 'Visual Basic…' : '选项(O)…';
        editButton.disabled=!native && !macro;
        deleteButton.disabled=!macro;
        if (macro) description.textContent=`${macro.description || ''}${macro.shortcut?`　Ctrl+Alt+${macro.shortcut}`:''}　${macro.operations.length} 项操作`;
        else if (native) description.textContent='VBA 宏 · 当前文档';
        else if (project && scope.value!=='local') description.textContent=inspected ? '当前 VBA 项目中的过程可通过 Microsoft Word 查看。' : '已保留 VBA 项目。请在 Microsoft Word 中查看过程。';
        else description.textContent='';
      };
      const refill=()=>{
        const visible = scope.value==='all' ? [...documentMacros,...local] : scope.value==='document' ? documentMacros : local;
        select.innerHTML = visible.map(item=>option(item.label,item.value)).join('');
        if (visible.length) select.selectedIndex=0;
        display();
      };
      select.addEventListener('change',display);
      select.addEventListener('dblclick',()=>{ if (!runButton.disabled) runButton.click(); });
      scope.addEventListener('change',refill);
      for (const button of root.querySelectorAll('[data-macro-operation]')) button.addEventListener('click',()=>{ $('[name="operation"]',root).value=button.dataset.macroOperation; });
      refill();
    }});
    if (result?.operation==='word') { await openWord('macros'); return; }
    if (result?.macro?.startsWith('vba:')) {
      const selected = vba.find(item => item.id === result.macro.slice(4));
      if (selected && ['run','edit'].includes(result.operation)) await openWord(result.operation==='edit' ? 'ide' : 'macros',selected.id);
      return;
    }
    const selected = lookup(result?.macro);
    if (!selected) return;
    if (result.operation==='run') {
      /// 多窗口改变文档时使用当前编辑器的新位置。
      run(selected.id,editor===currentEditor()&&document===editor?.state.doc?position:undefined);
      return;
    }
    if (result.operation==='edit') {
      const values=await definition(selected);
      if (values) remember(await desktop.storeMacro({ ...selected,...values }));
    }
    if (result.operation==='delete') {
      /// 本机宏删除确认由应用自身呈现。
      const response=await dialog(productName,`<p>是否删除宏“${h(selected.name)}”？</p>`,{accept:'删除'});
      if (response) remember(await desktop.removeMacro(selected.id));
    }
  }

  function handleShortcut(event) {
    if (!event.ctrlKey || !event.altKey || event.shiftKey || event.metaKey) return false;
    const selected=state.macros.find(item=>item.shortcut===event.key.toUpperCase());
    if (!selected) return false;
    run(selected.id);
    return true;
  }

  const visualBasic = () => openWord('ide');
  return { record,pause,stop,list,run,visualBasic,capture,captureLayout,handleShortcut,status:()=>recording ? (recording.paused?'paused':'recording') : '' };
}

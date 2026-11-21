import { closeHistory } from '@tiptap/pm/history';
import { NodeSelection } from '@tiptap/pm/state';
import { dialog } from './dialogs.js';
import { escapeHtml as h } from './model.js';
import { insertWorksheetPreview, mergeWorksheet, oleSheetParts } from './ole-sheet-preview.js';
import { readDocx } from './word-format.js';

export function oleOnCanvas(editor,element) {
  if (!element || !editor?.isEditable || !editor.view.dom.contains(element)) return null;
  return findOle(editor,element.dataset.objectId);
}

export function markOleSource(content,zone) {
  if (!Number.isInteger(zone)||zone<0||zone>4) return;
  const pending=[content];
  while (pending.length) {
    const node=pending.pop();
    if (node.type==='wordOle') node.attrs.oleZone=zone;
    if (node.content) pending.push(...node.content);
  }
}

function findOle(editor,id) {
  if (!editor || editor.isDestroyed) return null;
  const selection=editor.state.selection;
  if (!id && selection instanceof NodeSelection && selection.node.type.name==='wordOle' && oleSheetParts(selection.node.attrs)) {
    return {from:selection.from,node:selection.node,id:selection.node.attrs.objectId};
  }
  if (!id) return null;
  let entry=null;
  editor.state.doc.descendants((node,from)=>{
    if (entry || node.type.name!=='wordOle') return !entry;
    if (node.attrs.objectId===id && oleSheetParts(node.attrs)) entry={node,from,id};
    return false;
  });
  return entry;
}

function worksheetInDocument(bytes) {
  const document=readDocx(bytes,'Microsoft Excel 工作表');
  const pending=[document.content];
  const objects=[];
  while (pending.length) {
    const node=pending.pop();
    if (node.type==='wordOle') objects.push(node);
    if (node.content) pending.push(...node.content);
  }
  if (objects.length!==1 || !oleSheetParts(objects[0].attrs)) throw new Error('临时文档需要保留一个嵌入的 Excel 工作表');
  return objects[0].attrs;
}

export function createOleTools({app,flush}) {
  async function insert() {
    const editor=app.editor;
    if (!app.isEditable() || !editor?.isEditable) return false;
    const source=await app.desktop.pickOleWorksheet();
    if (!source || editor!==app.editor || !app.isEditable() || editor.isDestroyed) return false;
    const attrs=insertWorksheetPreview(worksheetInDocument(source.bytes));
    const zone=app.state.document.sourceZone;
    if (Number.isInteger(source.zone)&&source.zone>=0&&source.zone<=4) app.state.document.sourceZone=Math.max(zone??-1,source.zone);
    const inserted=editor.chain().focus().insertContent({type:'wordOle',attrs:{...attrs,oleZone:source.zone>=0?source.zone:null,
      objectId:crypto.randomUUID(),objectName:'Microsoft Excel 工作表'}}).run();
    if (!inserted) app.state.document.sourceZone=zone;
    return inserted;
  }

  async function edit(id) {
    const editor=app.editor;
    const initial=findOle(editor,id);
    if (!app.isEditable()||!initial) return false;
    const original=oleSheetParts(initial.node.attrs).workbook.data;
    await flush();
    const token=await app.desktop.beginOleEdit(initial.id);
    try {
      let message='';
      while (!editor.isDestroyed && editor===app.editor && app.isEditable()) {
        const accepted=await dialog('工作表对象',
          '<p>在 Microsoft Word 的临时文档中双击工作表。编辑完成后保存并关闭该文档，再应用更改。</p>'+
          (message?'<p role="alert">'+h(message)+'</p>':''),
          {accept:'应用更改',cancel:'取消',className:'office-native-dialog'});
        if (!accepted) return false;
        let exported;
        try {
          await flush();
          exported=await app.desktop.finishOleEdit(token);
        } catch (error) {
          message=error.message.replace(/^Error invoking remote method '[^']+': Error: /,'');
          continue;
        }
        if (!exported) { app.notify('工作表内容未更改。'); return false; }
        const current=findOle(editor,initial.id);
        if (!current || oleSheetParts(current.node.attrs).workbook.data!==original) throw new Error('此嵌入对象已被修改，请重新打开编辑');
        const attrs=mergeWorksheet(current.node.attrs,worksheetInDocument(exported));
        if (!attrs) throw new Error('无法应用更新后的工作表预览');
        const transaction=closeHistory(editor.state.tr.setNodeMarkup(current.from,undefined,attrs,current.node.marks));
        transaction.setSelection(NodeSelection.create(transaction.doc,current.from));
        editor.view.dispatch(transaction.scrollIntoView());
        app.notify('已更新嵌入的 Excel 工作表。');
        return true;
      }
      return false;
    } finally {
      await app.desktop.cancelOleEdit(token).catch(()=>{});
    }
  }

  return {insert,edit};
}

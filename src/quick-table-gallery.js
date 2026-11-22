/**
 * @file quick-table-gallery.js
 * @brief 加载本机 Word 的九个内置快速表格，生成预览并提供编辑器内容。
 */
import { DOMSerializer } from '@tiptap/pm/model';
import { escapeHtml as h } from './model.js';
import { readDocx } from './word-format.js';

/** @brief 本机 Word 快速表格图库的显示顺序。 */
const tableNames=['表格式列表','带副标题 1','带副标题 2','矩阵','日历 1','日历 2','日历 3','日历 4','双表'];
const resourceMarker='WORD_ELECTRON_QUICK_TABLE:';
let templatesPromise;

/**
 * @brief 解析应用随附的内置表格资源。
 * @returns {Promise<Map<string,object[]>>} 按名称归档的正文块。
 */
export function loadQuickTables() {
  /// 共享资源读取并在加载失败时允许重新读取。
  templatesPromise ??= fetch(import.meta.env.BASE_URL+'word-quick-tables.bin').then(async response=>{
    if (!response.ok) throw new Error('无法加载快速表格图库');
    const source=readDocx(new Uint8Array(await response.arrayBuffer()),'内置快速表格');
    const entries=new Map();
    let blocks;
    for (const node of source.content.content) {
      /// 仅将标签后的正文块归入对应的内置表格。
      const name=node.type==='paragraph' && node.content?.[0]?.text;
      if (typeof name==='string' && name.startsWith(resourceMarker)) {
        blocks=[];
        entries.set(name.slice(resourceMarker.length),blocks);
      } else blocks?.push(node);
    }
    return entries;
  }).catch(error=>{
    templatesPromise=null;
    throw error;
  });
  return templatesPromise;
}

/**
 * @brief 按编辑器的格式规则渲染快速表格缩略图。
 * @param {import('@tiptap/pm/model').Schema} schema 当前文档的节点定义。
 * @param {Map<string,object[]>} templates 已加载的内置表格。
 * @returns {string} 可插入的图库按钮和预览。
 */
export function quickTableMenu(schema,templates) {
  /// 结构化节点与当前正文共享序列化逻辑，使样式和表格内容保持一致。
  if (!templates?.size) return '<div class="popup-title">正在加载内置表格…</div>';
  const serializer=DOMSerializer.fromSchema(schema);
  const cards=tableNames.map(name=>{
    const preview=document.createElement('div');
    for (const block of templates.get(name) || []) preview.append(serializer.serializeNode(schema.nodeFromJSON(block)));
    return `<button type="button" class="word-quick-table-item" data-action="quickTable" data-arg="${h(name)}" aria-label="${h(name)}">
      <strong>${h(name)}</strong><div class="document word-quick-table-preview" aria-hidden="true">${preview.innerHTML}</div></button>`;
  });
  return '<div class="popup-title">内置</div>'+cards.join('');
}

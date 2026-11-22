/** @file word-comparison-state.js
 *  @brief 定义文档比较的修订类别、标识和界面属性。
 */
import {referenceComparisonLabels} from './word-reference-comparison.js';

/** @brief 可整体接受或拒绝的正文节点类型。 */
export const comparisonBlockTypes=['paragraph','heading','table','bulletList','orderedList','blockquote','pageBreak','tableOfContents','horizontalRule','codeBlock'];

/** @brief 审阅窗格用于显示实际发生变化的内容类别。 */
export const comparisonLabels={format:'格式更改',table:'表格更改',image:'图片更改',drawing:'绘图更改',field:'域更改',move:'移动',...referenceComparisonLabels};

/**
 * @brief 验证从文档或剪贴板恢复的修订属性。
 * @param {object} value 待验证的修订。
 * @returns {object|null} 供编辑器和文档封包使用的修订。
 */
export function wordBlockRevision(value) {
  /// 用有界标识和固定类别关联同一次修订中的原始内容与新内容。
  if (!value||!['insert','delete'].includes(value.kind)||! /^[\w-]{1,100}$/.test(value.id||'')) return null;
  return {id:value.id,kind:value.kind,category:Object.hasOwn(comparisonLabels,value.category)?value.category:null,
    label:typeof value.label==='string'?value.label.slice(0,200):null,author:typeof value.author==='string'?value.author.slice(0,120):null,
    date:typeof value.date==='string'?value.date.slice(0,40):null};
}

/**
 * @brief 生成与文字修订相同的审阅显示属性。
 * @param {object} value 区块修订。
 * @returns {object} 功能区、视图切换和打印共用的 HTML 属性。
 */
export function blockRevisionHTML(value) {
  /// 同一个标记同时支持编辑器实时呈现和 HTML 复制。
  const revision=wordBlockRevision(value);
  if (!revision) return {};
  return {'data-word-block-revision':JSON.stringify(revision),'data-revision':revision.id,'data-kind':revision.kind,
    ...(revision.category?{'data-revision-category':revision.category}:{}),
    ...(revision.author?{'data-revision-author':revision.author}:{})};
}

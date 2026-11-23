import { paragraph, textNode } from './model.js';
import { wordMailMatches, wordMailRule } from './word-mail-rules.js';

export function decodeText(bytes) {
  if (bytes[0]===0xff && bytes[1]===0xfe) return new TextDecoder('utf-16le').decode(bytes);
  if (bytes[0]===0xfe && bytes[1]===0xff) return new TextDecoder('utf-16be').decode(bytes);
  try { return new TextDecoder('utf-8',{ fatal:true }).decode(bytes); }
  catch { return new TextDecoder('gb18030').decode(bytes); }
}

export function parseCsv(value,delimiter=',') {
  const rows = [];
  let row = [], cell = '', quoted = false;
  for (let index=0;index<value.length;index++) {
    const ch=value[index];
    if (ch==='"' && (quoted || !cell)) {
      if (quoted && value[index+1]==='"') { cell+='"'; index++; }
      else quoted=!quoted;
    } else if (!quoted && ch===delimiter) { row.push(cell); cell=''; }
    else if (!quoted && (ch==='\r'||ch==='\n')) {
      if (ch==='\r'&&value[index+1]==='\n') index++;
      row.push(cell); rows.push(row); row=[]; cell='';
    } else cell+=ch;
  }
  if (quoted) throw new Error('CSV 中有尚未结束的引号。');
  if (row.length||cell.length) { row.push(cell); rows.push(row); }
  return rows.filter(fields=>fields.some(field=>field.trim()));
}

export function recipients(text) {
  return recipientsFromRows(parseCsv(text));
}

/**
 * @brief 将带有表头的本地表格转换为邮件合并数据源。
 * @param {string[][]} table 等宽的表头和数据行。
 * @returns {object} 字段顺序、收件人和初始位置。
 */
export function recipientsFromRows(table) {
  /// 数据源统一校验列名，所得字段可以安全地作为记录键读取。
  const [first,...rows]=table;
  if (!first?.length || !rows.length) throw new Error('收件人列表需要表头和至少一条记录。');
  const headers=first.map(value=>value.trim());
  if (headers.some(value=>!value)||new Set(headers).size!==headers.length) throw new Error('收件人字段名需要非空且唯一。');
  if (rows.some(row=>row.length!==headers.length)) throw new Error('每条记录的字段数必须与表头一致。');
  return { headers,records:rows.map(values=>Object.fromEntries(headers.map((key,index)=>[key,values[index]]))),index:0 };
}

/**
 * @brief 将实际收件人及邮件规则应用到文档的一次合并预览。
 * @param {object} content 合并模板的文档节点。
 * @param {object} values 起始收件人记录。
 * @param {number} index 起始记录在列表中的零基序号。
 * @param {Map} [noteMap] 输出文档中的注释引用映射。
 * @param {object} [context] 预览记录、下一条记录和合并序列号的会话状态。
 * @returns {object} 由实际域结果构成的文档。
 */
export function mergeRecord(content,values,index,noteMap=new Map(),context={}) {
  /// “下一记录”从同一活动列表取值，记录号与输出文档序列号独立。
  let current=values;
  const bookmarks=new Map();
  context.index??=index;
  context.sequence??=index+1;
  const next=()=>{
    context.index++;
    current=context.records?.[context.index]||{};
  };
  function transform(node) {
    if (node.type==='mergeField') {
      const value=node.attrs.name==='记录编号'?String(context.index+1):current?.[node.attrs.name];
      /// 保留合并域所在文字的加粗、颜色、链接及其他格式，空值仍显示为空白。
      return value!=null&&String(value)!=='' ? textNode(String(value),node.marks) : null;
    }
    if (node.type==='wordField') {
      /// 邮件规则逐项执行，具有输出的指令用实际记录替换。
      const code=node.attrs.instruction;
      const rule=wordMailRule(code);
      if (rule) {
        const matches=['IF','NEXTIF','SKIPIF'].includes(rule.kind)?wordMailMatches(rule,current):false;
        if (rule.kind==='NEXT'||rule.kind==='NEXTIF'&&matches) next();
        if (rule.kind==='SKIPIF'&&matches) context.skipped=true;
        /// 实际合并使用收件人回答，普通预览使用域自带的默认文字。
        const answer=['ASK','FILLIN'].includes(rule.kind)?context.answer?.(code,context.index,rule)??rule.fallback:null;
        if (rule.kind==='SET'||rule.kind==='ASK') bookmarks.set(rule.bookmark,rule.value??answer);
        const result=rule.kind==='IF'?(matches?rule.yes:rule.no):
          rule.kind==='MERGEREC'?String(context.index+1):rule.kind==='MERGESEQ'?String(context.sequence):rule.kind==='FILLIN'?answer:'';
        return result?textNode(result,node.marks):null;
      }
      const bookmark=String(code||'').match(/^REF\s+([^\s\\]+)/i)?.[1];
      if (bookmarks.has(bookmark)) {
        const result=bookmarks.get(bookmark);
        return result?textNode(String(result),node.marks):null;
      }
    }
    const result={...node};
    if (node.type==='footnote' && noteMap.has(node.attrs.id)) result.attrs={...node.attrs,...noteMap.get(node.attrs.id)};
    if (node.marks) result.marks=node.marks.map(mark=>{
      const note=noteMap.get(mark.attrs?.id);
      return mark.type==='commentAnchor'&&note ? {...mark,attrs:{...mark.attrs,id:note.id}} : mark;
    });
    if (node.content) result.content=node.content.map(transform).filter(Boolean);
    return result;
  }
  return transform(content);
}

/**
 * @brief 生成所选收件人的邮件合并文档。
 * @param {object} source 合并前的正文、版式和备注。
 * @param {object[]} records 选中的连续收件人记录。
 * @param {number} [firstIndex=0] 第一条记录在数据源中的原始索引。
 * @param {Function} [answer] 取出指定域和收件人对应的输入。
 * @returns {object} 包含各条记录及独立备注的合并文档。
 */
export function mergeDocuments(source, records, firstIndex=0, answer) {
  const content=[],notes=[];
  let sequence=1;
  const recordList=Array(firstIndex).fill(null).concat(records);
  for (let index=firstIndex;index<recordList.length;) {
    /// 标签中的“下一记录”在同一页内推进数据，后续页从剩余记录开始。
    const noteMap=new Map();
    const outputNotes=[];
    for (const note of source.notes) {
      const next={ ...note,id:crypto.randomUUID() };
      if (['footnote','endnote'].includes(next.kind)) next.label=next.customMark||String([...notes,...outputNotes].filter(item=>item.kind===next.kind&&!item.customMark).length+1);
      outputNotes.push(next);
      noteMap.set(note.id,{ id:next.id,...(next.label ? {label:next.label} : {}) });
    }
    const context={records:recordList,index,sequence,answer};
    const result=mergeRecord(source.content,recordList[index],index,noteMap,context);
    index=context.index+1;
    if (context.skipped) continue;
    if (content.length&&source.mailMergeKind!=='目录') content.push({type:'pageBreak'});
    content.push(...(result.content||[paragraph()]));
    notes.push(...outputNotes);
    sequence++;
  }
  return {...source,title:`${source.title} - 合并`,path:null,source:null,content:{type:'doc',content:content.length?content:[paragraph()]},notes,dirty:true};
}

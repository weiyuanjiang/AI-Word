import { paragraph, textNode } from './model.js';

export function decodeText(bytes) {
  if (bytes[0]===0xff && bytes[1]===0xfe) return new TextDecoder('utf-16le').decode(bytes);
  if (bytes[0]===0xfe && bytes[1]===0xff) return new TextDecoder('utf-16be').decode(bytes);
  try { return new TextDecoder('utf-8',{ fatal:true }).decode(bytes); }
  catch { return new TextDecoder('gb18030').decode(bytes); }
}

export function parseCsv(value) {
  const rows = [];
  let row = [], cell = '', quoted = false;
  for (let index=0;index<value.length;index++) {
    const ch=value[index];
    if (ch==='"' && (quoted || !cell)) {
      if (quoted && value[index+1]==='"') { cell+='"'; index++; }
      else quoted=!quoted;
    } else if (!quoted && ch===',') { row.push(cell); cell=''; }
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
  const [first,...rows]=parseCsv(text);
  if (!first?.length || !rows.length) throw new Error('收件人列表需要表头和至少一条记录。');
  const headers=first.map(value=>value.trim());
  if (headers.some(value=>!value)||new Set(headers).size!==headers.length) throw new Error('收件人字段名需要非空且唯一。');
  if (rows.some(row=>row.length!==headers.length)) throw new Error('每条记录的字段数必须与表头一致。');
  return { headers,records:rows.map(values=>Object.fromEntries(headers.map((key,index)=>[key,values[index]]))),index:0 };
}

export function mergeRecord(content, values, index, noteMap = new Map()) {
  function transform(node) {
    if (node.type==='mergeField') {
      const value=node.attrs.name==='记录编号' ? String(index+1) : values[node.attrs.name];
      return value ? textNode(value) : null;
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

export function mergeDocuments(source, records) {
  const content = [], notes = [];
  for (const [index,values] of records.entries()) {
    const noteMap=new Map();
    for (const note of source.notes) {
      const next={ ...note,id:crypto.randomUUID() };
      if (['footnote','endnote'].includes(next.kind)) next.label=String(notes.filter(item=>item.kind===next.kind).length+1);
      notes.push(next);
      noteMap.set(note.id,{ id:next.id,...(next.label ? {label:next.label} : {}) });
    }
    if (index>0) content.push({ type:'pageBreak' });
    content.push(...(mergeRecord(source.content,values,index,noteMap).content || [paragraph()]));
  }
  return { ...source,title:`${source.title} - 合并`,path:null,source:null,content:{ type:'doc',content },notes,dirty:true };
}

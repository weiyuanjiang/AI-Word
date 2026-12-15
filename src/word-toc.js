import { fieldName } from './word-fields.js';
import { attr, children, esc, float } from './word-xml.js';
import { wordScriptRuns } from './word-typography.js';

/** @brief 目录预览与 Word 制表位共用的前导符和格式设置。 */
export const wordDirectoryLeaders=[['none','(无)'],['dot','.......'],['hyphen','-------'],['underscore','_______']];
export const wordDirectoryFormats=[['template','来自模板'],['classic','古典'],['formal','正式'],['simple','简洁'],['modern','现代']];

/**
 * @brief 校验本地目录与从文档部件读取的目录选项。
 * @param {object} value 目录节点的属性。
 * @returns {object} 自动目录的有效版式。
 */
export function wordDirectorySettings(value) {
  /// 用户可显示一级至九级标题，默认采用打印及网页预览的原生选项。
  return {title:value?.title==='内容'?'内容':'目录',levels:Math.max(1,Math.min(9,Math.round(Number(value?.levels)||3))),
    pageNumbers:value?.pageNumbers!==false,rightAligned:value?.rightAligned!==false,hyperlinks:value?.hyperlinks!==false,
    leader:wordDirectoryLeaders.some(([key])=>key===value?.leader)?value.leader:'dot',
    format:wordDirectoryFormats.some(([key])=>key===value?.format)?value.format:'template'};
}

/**
 * @brief 将显示级别、页码与链接转换为 Word 目录域开关。
 * @param {object} value 已配置的自动目录。
 * @returns {string} 可保存的目录域指令。
 */
export function wordDirectoryInstruction(value) {
  /// 网页视图沿用链接显示，打印页码由独立开关控制。
  const settings=wordDirectorySettings(value);
  return `TOC \\o "1-${settings.levels}"${settings.hyperlinks?' \\h \\z':''}${settings.pageNumbers?'':` \\n "1-${settings.levels}"`}${settings.rightAligned?'':' \\p " "'} \\u`;
}

/**
 * @brief 将目录域的级别及显示开关恢复为编辑器属性。
 * @param {string} code 已读取的 TOC 域指令。
 * @param {string} title 缓存中的目录标题。
 * @returns {object} 可直接用于目录节点的设置。
 */
export function readWordDirectorySettings(code,title) {
  /// 使用 Word 开关恢复标题级别和链接显示状态。
  return wordDirectorySettings({title,levels:Number(code?.match(/\\o\s+"\d-([1-9])"/i)?.[1])||3,
    pageNumbers:!(/\\n(?:\s|$)/i.test(code)),hyperlinks:/\\h(?:\s|$)/i.test(code),rightAligned:!(/\\p(?:\s|$)/i.test(code))});
}

function tocSeparator(entries) {
  const fields = [];
  for (const [index, entry] of entries.entries()) {
    if (entry.type !== 'fieldToken') continue;
    if (entry.kind === 'begin') fields.push({ index, instruction: '' });
    const active = fields.at(-1);
    if (!active) continue;
    if (entry.kind === 'instruction') active.instruction += entry.value;
    if (entry.kind === 'end') fields.pop();
    if (entry.kind === 'separate' && fields.length === 1 && fieldName(active.instruction) === 'TOC') {
      return { from: active.index, start: index + 1, instruction: active.instruction.trim() };
    }
  }
  return null;
}

export function collectTocResult(entries, scope) {
  const opening = scope.toc ? null : tocSeparator(entries);
  if (!scope.toc && !opening) return null;
  if (opening) scope.toc = { id: ++scope.tocIndex, depth: 1, instruction: opening.instruction, lastRow: null };
  const active = scope.toc;
  const start = opening?.start ?? 0;
  let boundary = entries.length;
  for (let i = start; i < entries.length; i++) {
    const entry = entries[i];
    if (entry.type !== 'fieldToken') continue;
    if (entry.kind === 'begin') active.depth++;
    if (entry.kind === 'end' && --active.depth === 0) {
      boundary = i;
      scope.toc = null;
      break;
    }
  }
  const result = entries.slice(start, boundary);
  const visible = result.some(entry => entry.type === 'text' && entry.text.trim() || entry.type === 'wordField');
  const prefix = opening ? entries.slice(0, opening.from) : [];
  const suffix = scope.toc ? [] : entries.slice(boundary + 1);
  if (opening && !scope.toc && result.every(entry => entry.type === 'text' && /^(?:\s*|目录|内容|Table of Contents)$/i.test(entry.text))) {
    /// 带单一目录占位结果的文件由动态目录恢复，缓存目录条目保留原段落。
    return { generated:true,options:readWordDirectorySettings(opening.instruction,result.find(entry=>entry.type==='text')?.text),
      entries:[...prefix,...suffix],skipEmpty:true };
  }
  const attrs = { id: active.id, ...(active.lastRow ? {} : { instruction: active.instruction }) };
  if (visible) active.lastRow = attrs;
  if (!scope.toc && active.lastRow) active.lastRow.end = true;
  return { entries: [...prefix, ...result, ...suffix], cached: visible, attrs, skipEmpty: !visible };
}

export function markTocTabs(nodes, tabs) {
  const stopList = Array.isArray(tabs)
    ? tabs
    : children(tabs, 'tab').map(tab => ({
        val: attr(tab) || 'left',
        leader: attr(tab, 'leader') || 'none',
        pos: float(attr(tab, 'pos')),
      })).filter(t => t.pos != null);
  const totalTabs = nodes.filter(node => node.type === 'text' && node.text === '\t').length;
  const rightStop = [...stopList].reverse().find(tab => ['right', 'end'].includes(tab.val)) || stopList.at(-1);
  let seen = 0;
  return nodes.map((node, idx) => {
    if (!(node.type === 'text' && node.text === '\t')) return node;
    const currentIdx = seen++;
    let stop = totalTabs === 1
      ? rightStop
      : (currentIdx === totalTabs - 1 ? rightStop : (stopList[currentIdx] || rightStop));
    const nextIsTab = nodes[idx + 1]?.type === 'text' && nodes[idx + 1]?.text === '\t';
    const align = nextIsTab && totalTabs >= 2 && currentIdx === 0
      ? 'skip'
      : (['right', 'end'].includes(stop?.val) ? 'right' : stop?.val === 'center' ? 'center' : stop?.val === 'decimal' ? 'decimal' : 'left');
    let decimalOffsetCh = null;
    if (align === 'decimal') {
      const nextText = nodes.slice(idx + 1).map(n => n.type === 'text' ? n.text : '').join('');
      const m = nextText.match(/^\s*([+-]?\d+)/);
      if (m) decimalOffsetCh = m[1].length;
    }
    return {
      type: 'wordTocTab',
      attrs: {
        leader: align === 'skip' ? 'none' : (stop?.leader || 'none'),
        position: stop?.pos == null ? null : stop.pos / 20,
        align,
        decimalOffsetCh,
      },
      marks: node.marks?.filter(mark => mark.type === 'link') || [],
    };
  });
}

export function tocFieldStart(instruction) {
  if (fieldName(instruction) !== 'TOC' || instruction.length > 8192) return '';
  return '<w:r><w:fldChar w:fldCharType="begin"/></w:r>' +
    `<w:r><w:instrText xml:space="preserve"> ${esc(instruction)} </w:instrText></w:r>` +
    '<w:r><w:fldChar w:fldCharType="separate"/></w:r>';
}

export const tocFieldEnd = '<w:r><w:fldChar w:fldCharType="end"/></w:r>';

export function directoryRanges(doc) {
  const groups = [];
  let active = null;
  doc.forEach((node,pos) => {
    const row = node.attrs.wordToc;
    if (!row) { active=null; return; }
    if (!active || active.id!==row.id) {
      active={id:row.id,instruction:row.instruction,from:pos,to:pos+node.nodeSize,rows:[]};
      groups.push(active);
    }
    active.rows.push({node,pos});
    active.to=pos+node.nodeSize;
  });
  return groups;
}

const pageReference = node => node.type.name==='wordField' && fieldName(node.attrs.instruction)==='PAGEREF';
const anchorsFor = node => {
  const anchors=[];
  node.forEach(child=>{ if (child.type.name==='bookmark' && child.attrs.edge!=='end') anchors.push(child.attrs.name); });
  return anchors;
};

export function refreshDirectory(editor,groups,headings,pageAt,entire) {
  const { doc,schema,tr } = editor.state;
  const names=new Set();
  doc.descendants(node=>{ if(node.type.name==='bookmark')names.add(node.attrs.name); });
  const entries=headings.map(item=>{
    const anchors=anchorsFor(doc.nodeAt(item.pos));
    let anchor=anchors.find(name=>name.startsWith('_Toc')) || anchors[0];
    if (!anchor && entire) {
      let index=item.pos;
      do { anchor=`_TocElectron${index++}`; } while (names.has(anchor));
      names.add(anchor);
      tr.insert(tr.mapping.map(item.pos+1),schema.nodes.bookmark.create({name:anchor}));
    }
    return {...item,anchor,anchors,page:pageAt(item.pos)};
  });
  const byName=new Map(entries.flatMap(entry=>[...entry.anchors,entry.anchor].filter(Boolean).map(name=>[name,entry])));
  for (const group of [...groups].reverse()) {
    const previousPages=new Map();
    for (const {node,pos} of group.rows) {
      node.forEach((child,offset)=>{
        if (!pageReference(child)) return;
        const anchor=child.attrs.instruction.match(/^PAGEREF\s+"?([^\s"\\]+)/i)?.[1];
        previousPages.set(anchor,child.attrs.value);
        const newPage=byName.get(anchor)?.page;
        if (!entire && newPage && String(newPage)!==child.attrs.value) {
          tr.setNodeMarkup(tr.mapping.map(pos+1+offset),undefined,{...child.attrs,value:String(newPage)});
        }
      });
    }
    if (!entire) continue;
    const limit=Number(group.instruction?.match(/\\o\s+"?\d+\s*-\s*([1-9])/i)?.[1]) || 3;
    const included=entries.filter(entry=>entry.level<=limit);
    if (!included.length) continue;
    const rowsByLevel=new Map(group.rows.map(({node})=>[node.attrs.wordToc.level || 1,node]));
    const rows=included.map((item,index)=>{
      const sample=rowsByLevel.get(item.level) || group.rows[0].node;
      const template=sample.content.content.find(node=>node.type.name==='wordTocTab');
      const pageTemplate=sample.content.content.find(pageReference);
      const link=schema.marks.link.create({href:`#${item.anchor}`});
      const inheritedMarks=node=>link.addToSet(node?.marks.filter(mark=>mark.type.name!=='link') || []);
      const textNodes=sample.content.content.filter(node=>node.isText);
      const western=textNodes.find(node=>wordScriptRuns(node.text).some(run=>!run.eastAsia));
      const eastern=textNodes.find(node=>wordScriptRuns(node.text).some(run=>run.eastAsia));
      const label=wordScriptRuns(item.text).map(run=>schema.text(run.text,inheritedMarks((run.eastAsia?eastern:western) || textNodes[0])));
      const attrs={...sample.attrs,wordStyleId:rowsByLevel.get(item.level)?.attrs.wordStyleId || `TOC${item.level}`,
        indentLeft:rowsByLevel.get(item.level)?.attrs.indentLeft ?? (item.level-1)*12,
        wordToc:{id:group.id,level:item.level,tabStop:template?.attrs.position ?? null,fontSize:sample.attrs.wordToc.fontSize,...(index===0?{instruction:group.instruction}:{}),...(index===included.length-1?{end:true}:{})}};
      const content=[...label,
        schema.nodes.wordTocTab.create(template?.attrs || {leader:'dot'},null,[link]),
        schema.nodes.wordField.create({instruction:`PAGEREF ${item.anchor} \\h`,value:String(item.page || previousPages.get(item.anchor) || '')},null,inheritedMarks(pageTemplate))];
      return schema.nodes.paragraph.create(attrs,content);
    });
    tr.replaceWith(tr.mapping.map(group.from),tr.mapping.map(group.to),rows);
  }
  if (tr.docChanged) editor.view.dispatch(tr);
}

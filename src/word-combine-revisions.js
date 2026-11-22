/** @file word-combine-revisions.js
 *  @brief 合并两份 Word 文档中的待处理修订，保留各审阅者和冲突位置。
 */
import {makeDocument,paragraph} from './model.js';
import {compareWordDocuments,equalComparisonValue,wordComparisonDefaults,wordRevisionProjection} from './word-comparison.js';
import {compareWordStories,retainWordCommentAnchors,wordReferenceChanges} from './word-reference-comparison.js';

const textblocks=new Set(['paragraph','heading','codeBlock']);

/**
 * @brief 比较两份底稿的正文顺序与可定位内容，消除各编辑器保存的默认样式差别。
 * @param {object} node 已投影到原始状态的区块。
 * @returns {string} 保持正文结构及文本位置的定位值。
 */
function baselineKey(node) {
  /// 先验证实际文字和对象，原始字体或颜色留给各自文档中的格式修订处理。
  if (node.type==='text') return node.text;
  if (textblocks.has(node.type)) return `<p>${(node.content||[]).map(baselineKey).join('')}</p>`;
  if (node.content) return `<${node.type}>${node.content.map(baselineKey).join('')}</${node.type}>`;
  return `<${node.type}:${node.attrs?.id||node.attrs?.src||node.attrs?.instruction||''}>`;
}

/**
 * @brief 移除一份区块或行内节点上的合并用修订标记。
 * @param {object} node Word 正文节点。
 * @returns {object} 仅含可比较内容和原格式的节点。
 */
function unmarkedNode(node) {
  /// 版本判断按实际内容，独立保留批注锚点和域。
  const next={...node};
  if (node.attrs?.wordBlockRevision) {
    next.attrs={...node.attrs};
    delete next.attrs.wordBlockRevision;
  }
  if (node.marks?.some(mark=>mark.type==='revision')) {
    next.marks=node.marks.filter(mark=>mark.type!=='revision');
    if (!next.marks.length) delete next.marks;
  }
  return next;
}

/**
 * @brief 以共享基稿的位置索引已比较文档的旧、新范围。
 * @param {object[]} nodes 含修订的区块或行内节点。
 * @param {Function} size 计算当前层级节点的长度。
 * @param {Function} revision 读取当前层级的直接修订。
 * @param {string} side 原稿或修订稿的归属。
 * @returns {{base:object[],patches:object[]}} 共享底稿和各个可单独处理的改动。
 */
function indexRedlines(nodes,size,revision,side) {
  const base=[],patches=[];
  let offset=0;
  let current;
  for (const node of nodes) {
    const marker=revision(node);
    if (!marker||current?.id!==marker.id) {
      if (current) patches.push(current);
      current=null;
    }
    /// 每个旧节点占底稿长度，新节点位于同一改动区间内。
    if (marker) {
      current??={id:marker.id,from:offset,to:offset,nodes:[],before:[],after:[],side,category:marker.category};
      current.nodes.push(node);
      current[marker.kind==='delete'?'before':'after'].push(unmarkedNode(node));
    }
    if (marker?.kind!=='insert') {
      base.push({node:unmarkedNode(node),from:offset,to:offset+size(node)});
      offset+=size(node);
      if (current) current.to=offset;
    }
  }
  if (current) patches.push(current);
  return {base,patches,length:offset};
}

/**
 * @brief 把与整段修订重叠的内联改动纳入冲突选择。
 * @param {object} branch 当前来源的区块索引。
 * @param {object[]} opposite 另一来源的整段修订。
 * @param {string} side 当前来源标识。
 * @param {object} settings 合并筛选条件。
 * @returns {object[]} 可和另一来源整段修订发生冲突的候选项。
 */
function overlappingParagraphs(branch,opposite,side,settings) {
  const candidates=[];
  const marker=node=>node.marks?.find(mark=>mark.type==='revision')?.attrs;
  const size=node=>node.type==='text'?node.text.length:1;
  const ranges=opposite.filter(patch=>patch.to>patch.from&&combineIncludes(patch,settings));
  let cursor=0;
  for (const item of branch.base) {
    while (cursor<ranges.length&&ranges[cursor].to<=item.from) cursor++;
    const other=ranges[cursor];
    if (!other||other.from>item.from||!textblocks.has(item.node.type)||!item.node.content?.some(marker)) continue;
    const index=indexRedlines(item.node.content,size,marker,side);
    const kept=index.patches.filter(patch=>combineIncludes(patch,settings));
    if (!kept.length) continue;
    /// 原始位置相同，即使一侧修改整段格式，也须让用户决定保留哪一侧的变更。
    const content=assemble(index.length,kept,(from,to)=>sliceInline(index.base,from,to));
    candidates.push({id:kept[0].id,from:item.from,to:item.to,nodes:[{...item.node,content}],
      side,before:[{...item.node,content:index.base.map(value=>value.node)}],
      after:[{...item.node,content:content.filter(node=>marker(node)?.kind!=='delete').map(unmarkedNode)}]});
  }
  return candidates;
}

/**
 * @brief 根据比较选项判断改动是否进入合并审阅。
 * @param {object} patch 一个来源的修改范围。
 * @param {object} options 用户选择的比较项目。
 * @returns {boolean} 需要保留的改动。
 */
function combineIncludes(patch,options) {
  /// 先按完整底稿定位，再在来源区间上应用所选筛选项。
  if (patch.category==='table') return options.table;
  if (patch.category==='format') return options.format;
  if (patch.category==='field') return options.field;
  if (patch.category==='drawing'&&[...patch.before,...patch.after].every(node=>node.type==='wordTextBox')) return options.textbox;
  if ([...patch.before,...patch.after].every(node=>node.type==='footnote')) return options.notes;
  if (options.case&&options.spaces||[...patch.before,...patch.after].some(node=>node.type!=='text')) return true;
  const normalize=nodes=>{
    const text=nodes.map(node=>node.text).join('');
    const value=options.spaces?text:text.replace(/\s+/gu,'');
    return options.case?value:value.toLocaleLowerCase('zh-CN');
  };
  return normalize(patch.before)!==normalize(patch.after);
}

/**
 * @brief 用真实底稿对齐两个来源的改动，并列出互斥的编辑。
 * @param {object[]} first 原稿审阅者的改动。
 * @param {object[]} second 修订稿审阅者的改动。
 * @param {object} settings 选项及同一位置发生冲突时的选定来源。
 * @param {object[]} conflicts 汇总发生冲突的记录。
 * @returns {object[]} 可顺序应用的修订。
 */
function mergePatches(first,second,settings,conflicts) {
  const preferOriginal=settings.conflictPreference==='original';
  const preferred=(preferOriginal?first:second).filter(patch=>combineIncludes(patch,settings));
  const alternate=(preferOriginal?second:first).filter(patch=>combineIncludes(patch,settings));
  const output=[...preferred];
  let cursor=0;
  for (const patch of alternate) {
    while (cursor<preferred.length&&preferred[cursor].to<patch.from) cursor++;
    let include=true;
    for (let index=cursor;index<preferred.length&&preferred[index].from<=patch.to;index++) {
      const match=preferred[index];
      if (patch.from===match.from&&patch.to===match.to&&equalComparisonValue(patch.after,match.after)) {
        /// 内容相同的重复修订合并为一处，避免把同一段插入两次。
        include=false;
        break;
      }
      const sharedRange=Math.max(patch.from,match.from)<Math.min(patch.to,match.to);
      const liesWithin=(point,range)=>point.from===point.to&&point.from>range.from&&point.from<range.to;
      if (!sharedRange&&!liesWithin(patch,match)&&!liesWithin(match,patch)) continue;
      conflicts.push(preferOriginal?{original:match,revised:patch}:{original:patch,revised:match});
      include=false;
      break;
    }
    if (include) output.push(patch);
  }
  /// 同一边界上可并存的独立插入按原稿、修订稿顺序呈现。
  return output.sort((left,right)=>left.from-right.from||left.to-right.to||left.side.localeCompare(right.side));
}

/**
 * @brief 在相邻的改动之间保留共享底稿并输出成对修订。
 * @param {number} length 底稿长度。
 * @param {object[]} patches 合并后的改动。
 * @param {Function} read 从底稿读取一个未修订范围。
 * @returns {object[]} 完整且可独立接受或拒绝的节点序列。
 */
function assemble(length,patches,read) {
  const output=[];
  let cursor=0;
  for (const patch of patches) {
    /// 各改动的原始范围互不覆盖，可按顺序拼接成一个稳定文档。
    for (const node of read(cursor,patch.from)) output.push(node);
    for (const node of patch.nodes) output.push(node);
    cursor=patch.to;
  }
  for (const node of read(cursor,length)) output.push(node);
  return output;
}

/**
 * @brief 从标注过的行内底稿中提取指定文字及原有标记。
 * @param {object[]} base 带长度和偏移的底稿。
 * @param {number} from 区间起点。
 * @param {number} to 区间终点。
 * @returns {object[]} 保留格式的文字、脚注、域和图形。
 */
function sliceInline(base,from,to) {
  const result=[];
  let low=0,high=base.length;
  while (low<high) {
    const middle=(low+high)>>>1;
    if (base[middle].to<=from) low=middle+1;
    else high=middle;
  }
  for (let index=low;index<base.length&&base[index].from<to;index++) {
    const item=base[index],node=item.node;
    /// 字符区间可落在文本片段内部，图形和引用按整个原子节点保留。
    if (node.type==='text') {
      const text=node.text.slice(Math.max(from-item.from,0),to-item.from);
      if (text) result.push({...node,text});
    } else if (from<to) result.push(node);
  }
  return result;
}

/**
 * @brief 在同一段落中合并两个审阅者各自改动的文字范围。
 * @param {object} original 左侧包含待处理修订的段落。
 * @param {object} revised 右侧包含待处理修订的段落。
 * @param {object} settings 用户的合并选项。
 * @param {object[]} conflicts 当前文档的冲突集合。
 * @returns {object} 可逐个审阅的新段落。
 */
function mergeParagraph(original,revised,settings,conflicts) {
  const size=node=>node.type==='text'?node.text.length:1;
  const revision=node=>node.marks?.find(mark=>mark.type==='revision')?.attrs;
  const first=indexRedlines(original.content||[],size,revision,'original');
  const second=indexRedlines(revised.content||[],size,revision,'revised');
  const changes=mergePatches(first.patches,second.patches,settings,conflicts);
  const read=(from,to)=>{
    /// 未修改的正文保留两份文档在同一区间附加的批注。
    const before=sliceInline(first.base,from,to),after=sliceInline(second.base,from,to);
    return before.every(node=>node.type==='text')&&after.every(node=>node.type==='text')&&settings.comments?
      retainWordCommentAnchors(before,after):after;
  };
  return {...revised,content:assemble(second.length,changes,read)};
}

/**
 * @brief 保留两份文档的注释定义，同时处理 Word 重新分配的数字标识。
 * @param {object} original 原文档。
 * @param {object} revised 修订文档。
 * @param {object} settings 用户的合并选项。
 * @returns {object} 合并所用的注释和旧文档标识映射。
 */
function mergeNoteDefinitions(original,revised,settings) {
  const notes=new Map((revised.notes||[]).map(note=>[note.id,note])),ids=new Map();
  for (const note of original.notes||[]) {
    /// 单独添加的批注可能共享同一个数字部件 ID，保留两位作者的完整内容。
    const other=notes.get(note.id);
    if (!other) { notes.set(note.id,note); continue; }
    if (equalComparisonValue(note,other)||note.kind==='comment'&&!settings.comments||note.kind!=='comment'&&!settings.notes) continue;
    const id=crypto.randomUUID();
    ids.set(note.id,id);
    notes.set(id,{...note,id});
  }
  return {notes:[...notes.values()],ids};
}

/**
 * @brief 合并带有多个作者、日期和修改范围的 Word 文档。
 * @param {object} original 原文档或前一次的合并结果。
 * @param {object} revised 新增的审阅副本。
 * @param {object} config 用户指定的作者、比较项目以及冲突选择。
 * @returns {{document:object,count:number,conflicts:object[]}} 合并副本与各处冲突信息。
 */
export function combineWordDocuments(original,revised,config={}) {
  const settings={...wordComparisonDefaults,...config};
  const references=mergeNoteDefinitions(original,revised,settings);
  /// 原稿拒绝现有修订后的正文作为共享底稿，新审阅稿的修订保留真实作者。
  const base=wordRevisionProjection(original,false,references.ids);
  const secondBase=wordRevisionProjection(revised,false);
  const firstFinal=wordRevisionProjection(original,true,references.ids);
  const secondFinal=wordRevisionProjection(revised,true);
  const firstKeys=base.content.content.map(baselineKey),secondKeys=secondBase.content.content.map(baselineKey);
  /// 同底稿的两个文件各自使用其原始格式，另存造成的缺省样式变化不会覆盖另一位的内联修订。
  const stableBase=equalComparisonValue(firstKeys,secondKeys)?secondBase:base;
  const labels={original:settings.originalAuthor||'作者',revised:settings.revisedAuthor||'作者'};

  /** @brief 生成一个来源在共享底稿上可定位的独立修订。 */
  function plan(start,finish,side) {
    /// 使用完整区间计算位置，项目筛选在合并阶段执行。
    return compareWordDocuments(start,finish,{...wordComparisonDefaults,unit:settings.unit,carryAuthors:true,
      bodyOnly:true,move:false,originalAuthor:labels[side],revisedAuthor:labels[side]}).document.content.content;
  }

  const revision=node=>node.attrs?.wordBlockRevision;
  const first=indexRedlines(plan(base,firstFinal,'original'),()=>1,revision,'original');
  const second=indexRedlines(plan(stableBase,secondFinal,'revised'),()=>1,revision,'revised');
  const conflicts=[];
  const indexed=(branch,opposite,side)=>[...branch.patches,...overlappingParagraphs(branch,opposite.patches,side,settings)].sort((a,b)=>a.from-b.from||a.to-b.to);
  const patches=mergePatches(indexed(first,second,'original'),indexed(second,first,'revised'),settings,conflicts);
  const read=(from,to)=>second.base.slice(from,to).map(({node},index)=>{
    const other=first.base[from+index]?.node;
    /// 段落内独立修改可并存，整段、表格和图形通过外层区间处理冲突。
    return other&&textblocks.has(node.type)&&textblocks.has(other.type)?mergeParagraph(other,node,settings,conflicts):node;
  });
  const output=assemble(second.length,patches,read);
  const destination=settings.destination==='original'?original:revised;
  const stories=compareWordStories(firstFinal,secondFinal,output,settings,equalComparisonValue,destination.layout);
  const retained=new Map();
  for (const source of [original,revised]) for (const entry of wordReferenceChanges(source.content?.attrs?.wordReferenceChanges)) {
    /// 已保存的合并结果可继续加入第三份审阅文件。
    if (!entry.status&&(entry.category==='comment'?settings.comments:entry.sectionId?settings.stories:settings.notes)) {
      const remap=note=>note&&source===original&&references.ids.has(note.id)?{...note,id:references.ids.get(note.id)}:note;
      retained.set(entry.id,{...entry,...(!entry.sectionId?{before:remap(entry.before),after:remap(entry.after)}:{})});
    }
  }
  for (const entry of stories.pending) retained.set(entry.id,entry);
  /// 修订副本新增的批注可以独立审阅，即使两个来源使用了相同的数字标识。
  const originalNotes=new Map((original.notes||[]).map(note=>[note.id,note]));
  if (settings.comments) for (const note of revised.notes||[]) {
    if (note.kind!=='comment'||equalComparisonValue(originalNotes.get(note.id),note)||
        [...retained.values()].some(entry=>entry.after?.id===note.id&&entry.category==='comment')) continue;
    const id=crypto.randomUUID();
    retained.set(id,{id,category:'comment',author:note.author||labels.revised,date:note.date||new Date().toISOString(),before:null,after:note});
  }
  const pending=[...retained.values()];
  const title=settings.destination==='new'?'合并结果':`${destination.title.replace(/\.[^.]+$/,'')}（合并结果）`;
  const document={...makeDocument(title,output.length?output:[paragraph()],stories.layout,references.notes),
    nativeStyles:destination.nativeStyles,nativeTheme:destination.nativeTheme,dirty:true};
  if (pending.length) document.content.attrs={wordReferenceChanges:pending};
  const revisions=new Set(pending.map(item=>item.id));
  const visit=node=>{
    /// 统计成对、嵌套和独立保存的修订，仅为每次变更计算一次。
    const marker=revision(node)||node.marks?.find(mark=>mark.type==='revision')?.attrs;
    if (marker?.id) revisions.add(marker.id);
    for (const child of node.content||[]) visit(child);
  };
  for (const node of output) visit(node);
  return {document,count:revisions.size,conflicts};
}

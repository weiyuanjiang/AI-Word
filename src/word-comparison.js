/** @file word-comparison.js
 *  @brief 按段落、文字格式、表格和图片比较两份 Word 文档。
 */
import {diffArrays} from 'diff';
import {makeDocument,paragraph} from './model.js';
import {comparisonBlockTypes} from './word-comparison-state.js';
import {compareWordNotes,compareWordStories,retainWordCommentAnchors,wordSectionStructure} from './word-reference-comparison.js';

/** @brief 默认比较 Word 正文支持的内容类型。 */
export const wordComparisonDefaults={format:true,case:true,spaces:true,table:true,textbox:true,field:true,move:true,comments:true,stories:true,notes:true,unit:'word',destination:'new'};

/// 可编辑器重新生成的标识不影响正文和图片的视觉比较。
const incidentalAttributes=new Set(['objectId','objectName','wordBlockRevision','nativeTable','multilevelId','wordToc']);
const paragraphTypes=new Set(['paragraph','heading']);
const fieldTypes=new Set(['wordField','mergeField']);
const drawingTypes=new Set(['wordTextBox','wordChart','wordSmartArt','wordModel3D','wordOle','wordGroup']);
const segmenters={word:new Intl.Segmenter('zh-CN',{granularity:'word'}),character:new Intl.Segmenter('zh-CN',{granularity:'grapheme'})};
/** @brief 比较过程中保存的来源属性，在写入文档 JSON 时自动省略。 */
const comparisonOrigin=Symbol('wordComparisonOrigin');

/**
 * @brief 比较正文属性中的原始值、数组以及嵌套对象。
 * @param {*} first 原文档属性。
 * @param {*} second 修订文档属性。
 * @returns {boolean} 所有有效属性一致时为真。
 */
export function equalComparisonValue(first,second) {
  /// 字符串直接比较，二进制图片不会被重新序列化或缩略。
  if (first===second||first==null&&second==null) return true;
  if (first==null||second==null||typeof first!=='object'||typeof second!=='object') return false;
  if (Array.isArray(first)||Array.isArray(second)) return Array.isArray(first)&&Array.isArray(second)&&
    first.length===second.length&&first.every((value,index)=>equalComparisonValue(value,second[index]));
  const keys=new Set([...Object.keys(first),...Object.keys(second)]);
  for (const key of keys) if (!incidentalAttributes.has(key)&&!equalComparisonValue(first[key],second[key])) return false;
  return true;
}
const equalValue=equalComparisonValue;

/**
 * @brief 读取节点中具有顺序意义的正文及对象标识。
 * @param {object} node 文档节点。
 * @returns {string} 用来稳定对齐段落与表格的简短正文。
 */
function visibleText(node) {
  /// 使用对象替代字符保留图片和域所在的位置。
  if (node.type==='text') return node.text||'';
  if (node.type==='hardBreak') return '\n';
  if (node.type==='image'||drawingTypes.has(node.type)) return '\ufffc';
  if (fieldTypes.has(node.type)) return node.attrs?.value||node.attrs?.name||'\ufffc';
  return (node.content||[]).map(visibleText).join(paragraphTypes.has(node.type)?'':'\n');
}

/**
 * @brief 按比较选项为文字生成对齐值。
 * @param {string} value 原始文字。
 * @param {object} options 比较设置。
 * @returns {string} 用于识别大小写及空白差异的文字。
 */
function textKey(value,options) {
  /// 只转换对齐值，结果中的实际文字及字形保持原样。
  const text=options.spaces?value:value.replace(/\s+/gu,'');
  return options.case?text:text.toLocaleLowerCase('zh-CN');
}

/**
 * @brief 去掉已有修订中的删除内容，并更新源文档的批注和注释引用。
 * @param {object} node 来自源文件的节点。
 * @param {Map<string,string>} noteIds 当前源文件的注释标识映射。
 * @param {boolean} final 是否接受原有的修订。
 * @param {boolean} trace 是否保留原有修订的作者及日期。
 * @returns {object|null} 应用源修订后的可比较节点。
 */
function comparisonInput(node,noteIds,final=true,trace=false) {
  /// 生成可读的原始或最终正文，合并时携带可跟踪的产生者。
  const revision=node.attrs?.wordBlockRevision||node.marks?.find(mark=>mark.type==='revision')?.attrs;
  if (revision?.kind===(final?'delete':'insert')) return null;
  const next={...node};
  if (trace&&revision) next[comparisonOrigin]=revision;
  if (node.attrs?.wordBlockRevision||node.type==='footnote') {
    next.attrs={...node.attrs};
    delete next.attrs.wordBlockRevision;
    if (node.type==='footnote'&&noteIds.has(node.attrs?.id)) next.attrs.id=noteIds.get(node.attrs.id);
  }
  if (node.marks) {
    next.marks=node.marks.filter(mark=>mark.type!=='revision').map(mark=>mark.type==='commentAnchor'&&noteIds.has(mark.attrs?.id)?
      {...mark,attrs:{...mark.attrs,id:noteIds.get(mark.attrs.id)}}:mark);
    if (!next.marks.length) delete next.marks;
  }
  if (node.content) next.content=node.content.map(child=>comparisonInput(child,noteIds,final,trace)).filter(Boolean);
  return next;
}

/**
 * @brief 构建正文在接受或拒绝所有现有修订时的实际版本。
 * @param {object} document 待比较的文档快照。
 * @param {boolean} final 是否采用已接受的版本。
 * @param {Map<string,string>} [noteIds] 可选的注释标识映射。
 * @returns {object} 附有待合并来源信息的快照。
 */
export function wordRevisionProjection(document,final,noteIds=new Map()) {
  /// 逐区块移除不属于当前版本的内容，保留作者和原始日期供合并使用。
  return {...document,content:{type:'doc',content:(document.content?.content||[]).map(node=>comparisonInput(node,noteIds,final,true)).filter(Boolean)}};
}

/**
 * @brief 将文本段按词或字素拆成可独立审阅的序列。
 * @param {object[]} nodes 段落中的文字与内嵌对象。
 * @param {object} options 当前比较的粒度和格式设置。
 * @returns {object[]} 文本、图片、域与其他对象的比较单元。
 */
function inlineTokens(nodes,options) {
  const tokens=[];
  const segmenter=segmenters[options.unit]||segmenters.word;
  for (let index=0;index<nodes.length;) {
    const node=nodes[index];
    if (node.type!=='text') {
      /// 内联对象以自己的节点参与对齐，可接受、拒绝或复制完整对象。
      tokens.push({type:node.type,nodes:[node],key:node.type});
      index++;
      continue;
    }
    const start=index;
    while (nodes[index]?.type==='text') index++;
    const text=nodes.slice(start,index).map(item=>item.text).join('');
    let part=start,offset=0;
    /// 先对连续文字分词，再重建每个词的原始格式片段。
    for (const {segment} of segmenter.segment(text)) {
      const pieces=[];
      for (let cursor=0;cursor<segment.length;) {
        const item=nodes[part];
        const length=Math.min(item.text.length-offset,segment.length-cursor);
        if (length) pieces.push({...item,text:item.text.slice(offset,offset+length)});
        offset+=length;
        cursor+=length;
        if (offset===item.text.length) { offset=0; part++; }
      }
      tokens.push({type:'text',key:textKey(segment,options),nodes:mergeText(pieces)});
    }
  }
  return tokens;
}

/**
 * @brief 合并相邻且标记相同的文本片段。
 * @param {object[]} nodes 待整理的节点序列。
 * @returns {object[]} 供编辑器与 DOCX 导出的较紧凑节点。
 */
function mergeText(nodes) {
  const result=[];
  for (const node of nodes) {
    const previous=result.at(-1);
    /// 只合并相邻文本，保持图片、域及其修订边界。
    if (node.type==='text'&&previous?.type==='text'&&equalValue(node.marks,previous.marks)&&node[comparisonOrigin]===previous[comparisonOrigin]) {
      previous.text+=node.text;
    } else result.push(node.type==='text'?{...node}:node);
  }
  return result;
}

/**
 * @brief 为比较结果创建可读的表格变更摘要。
 * @param {object} before 原文档的表格。
 * @param {object} after 修订文档的表格。
 * @returns {string} 描述行列或已修改单元格的文本。
 */
function tableLabel(before,after) {
  const dimensions=table=>{
    /// 合并单元格覆盖实际列数，列显示以所有行的最大值为准。
    const rows=table.content||[];
    const columns=rows.reduce((max,row)=>Math.max(max,(row.content||[]).reduce((total,cell)=>total+(cell.attrs?.colspan||1),0)),0);
    return `${rows.length} 行 × ${columns} 列`;
  };
  if (!before||!after) return `${before?'删除':'插入'}表格（${dimensions(before||after)}）`;
  const [original,revised]=[dimensions(before),dimensions(after)];
  if (original!==revised) return `${original} → ${revised}`;
  const changed=[];
  for (let row=0;row<(before.content||[]).length&&changed.length<8;row++) {
    const first=before.content[row]?.content||[],second=after.content[row]?.content||[];
    for (let col=0;col<Math.max(first.length,second.length)&&changed.length<8;col++) {
      if (!equalValue(first[col],second[col])) changed.push(`第 ${row+1} 行第 ${col+1} 列`);
    }
  }
  return changed.length?changed.slice(0,7).join('、')+(changed.length>7?'等单元格':''):'表格布局或样式';
}

/**
 * @brief 判断内联内容是否在此次比较的选项范围内。
 * @param {object} token 正文中的比较单元。
 * @param {object} options 当前比较设置。
 * @returns {boolean} 该比较单元应单独产生修订时为真。
 */
function comparesToken(token,options) {
  /// 批注锚点、注释引用和书签继续跟随已有正文。
  if (token.type==='footnote') return options.notes;
  if (['bookmark','wordTocTab'].includes(token.type)) return false;
  if (token.type==='text') return options.spaces||token.key!=='';
  if (token.type==='wordTextBox') return options.textbox;
  if (fieldTypes.has(token.type)) return options.field;
  return true;
}

/**
 * @brief 按所选设置比较段落的文字、格式与对象。
 * @param {object} before 原文档段落。
 * @param {object} after 修订文档段落。
 * @param {object} options 当前比较设置。
 * @param {Function} change 创建同一修改的删除和插入记录。
 * @returns {object} 保留新旧内容的段落。
 */
function compareParagraph(before,after,options,change) {
  const oldTokens=inlineTokens(before.content||[],options),newTokens=inlineTokens(after.content||[],options);
  const equalToken=(first,second)=>{
    /// 图片以内容字节和实际布局对齐，重复图片根据正文顺序定位。
    if (first.type!==second.type||first.key!==second.key) return false;
    if (first.type==='text'&&options.carryAuthors) {
      /// 保留原始修订边界，同一个空格也不能在新旧相邻位置交换其作者。
      const old=first.nodes.find(node=>node[comparisonOrigin])?.[comparisonOrigin];
      const next=second.nodes.find(node=>node[comparisonOrigin])?.[comparisonOrigin];
      if (old||next) return Boolean(old&&next&&old.category==='format'&&next.category==='format'&&old.id===next.id);
    }
    if (first.type==='text'||!comparesToken(first,options)) return true;
    /// 对同一个实际注释，编号文字改变仍保持原引用。
    if (first.type==='footnote') return first.nodes[0].attrs.id===second.nodes[0].attrs.id;
    return equalValue(first.nodes,second.nodes);
  };
  const steps=diffArrays(oldTokens,newTokens,{comparator:equalToken,timeout:250,maxEditLength:3500})||[
    {removed:true,count:oldTokens.length},{added:true,count:newTokens.length},
  ];
  const output=[];
  let oldIndex=0,newIndex=0;
  let accumulated;

  /**
   * @brief 提交当前连续差异组，给新旧字词添加同一个修订标识。
   */
  function flush() {
    /// 合并同类变更，避免长段落为每个字生成一条审阅记录。
    if (!accumulated) return;
    const {category,before,after}=accumulated;
    const revisions=change(category,category==='image'?(after[0]?.attrs?.alt||before[0]?.attrs?.alt||'嵌入图片'):null,
      before.find(node=>node[comparisonOrigin])?.[comparisonOrigin],after.find(node=>node[comparisonOrigin])?.[comparisonOrigin]);
    for (const [items,revision] of [[before,revisions.before],[after,revisions.after]]) {
      for (const node of mergeText(items)) output.push({...node,marks:[...(node.marks||[]),{type:'revision',attrs:revision}]});
    }
    accumulated=null;
  }

  /**
   * @brief 收集同一类别的相邻修订。
   * @param {string|null} category 当前差异的内容类别。
   * @param {object[]} before 变更前的原始节点。
   * @param {object[]} after 变更后的修订节点。
   */
  function stage(category,before,after) {
    /// 不同对象类别具有各自的接受与拒绝范围。
    const marker=options.carryAuthors?[...before,...after].find(node=>node[comparisonOrigin])?.[comparisonOrigin]:null;
    /// 同一作者和时间内相邻的删、增作为一个替换，其重叠位置可完整处理。
    const source=marker?(marker.author?`${marker.author}\u0000${marker.date||''}`:marker.id):null;
    if (accumulated?.category!==category||accumulated?.source!==source) flush();
    accumulated??={category,source,before:[],after:[]};
    accumulated.before.push(...before);
    accumulated.after.push(...after);
  }

  for (const step of steps) {
    for (let index=0;index<step.count;index++) {
      const first=step.added?null:oldTokens[oldIndex++],second=step.removed?null:newTokens[newIndex++];
      const token=second||first;
      if (first&&second) {
        /// 文字匹配后检查有效的字体、强调、颜色、边框等格式。
        const marks=nodes=>nodes.map(node=>(node.marks||[]).filter(mark=>mark.type!=='commentAnchor'));
        if (token.type==='text'&&options.format&&!equalValue(marks(first.nodes),marks(second.nodes))) stage('format',first.nodes,second.nodes);
        else {
          flush();
          output.push(...(token.type==='text'&&options.comments?retainWordCommentAnchors(first.nodes,second.nodes):second.nodes));
        }
      } else if (!comparesToken(token,options)) {
        if (second) { flush(); output.push(...second.nodes); }
      } else if (token.type==='footnote'&&options.referenceMarks?.has(token.nodes[0].attrs.id)) {
        /// 直接引用沿用脚注或尾注卡片的同一标识，接受时同时更新定义与位置。
        flush();
        const node=token.nodes[0],revision=options.referenceMarks.get(node.attrs.id);
        output.push({...node,marks:[...(node.marks||[]),{type:'revision',attrs:revision}]});
      } else {
        const category=token.type==='image'?'image':fieldTypes.has(token.type)?'field':drawingTypes.has(token.type)?'drawing':null;
        stage(category,first?.nodes||[],second?.nodes||[]);
      }
    }
  }
  flush();
  return {...after,content:mergeText(output)};
}

/**
 * @brief 创建包含可审阅结构差异的新文档。
 * @param {object} original 原文档的完整快照。
 * @param {object} revised 修订文档的完整快照。
 * @param {object} settings 比较粒度、过滤选项及修订作者。
 * @returns {{document:object,count:number}} 比较副本及差异组数量。
 */
export function compareWordDocuments(original,revised,settings={}) {
  const options={...wordComparisonDefaults,...settings};
  const collect=(source,ids=new Map())=>({...source,content:{type:'doc',content:(source.content?.content||[]).map(node=>comparisonInput(node,ids)).filter(Boolean)}});
  const first=collect(original),second=collect(revised);
  const references=options.bodyOnly?{notes:revised.notes||[],oldIds:new Map(),pending:[],referenceMarks:new Map()}:
    compareWordNotes(first,second,options,equalValue);
  const before=references.oldIds.size?collect(original,references.oldIds).content.content:first.content.content;
  const after=second.content.content;
  options.referenceMarks=references.referenceMarks;
  const beforeAuthor=options.originalAuthor||options.revisedAuthor||'作者';
  const afterAuthor=options.revisedAuthor||'作者';
  const date=new Date().toISOString();
  let count=references.pending.length;

  /**
   * @brief 分配一个审阅操作覆盖的原始侧和修订侧标识。
   * @param {string|null} category 修订类别。
   * @param {string|null} label 可读的修订摘要。
   * @param {object} [oldOrigin] 源文件已经记录的删除审阅者。
   * @param {object} [newOrigin] 源文件已经记录的插入审阅者。
   * @returns {object} 删除和插入修订属性。
   */
  function change(category,label,oldOrigin,newOrigin) {
    /// 两侧共用一个语义修订标识，各自的作者仍可跟踪。
    count++;
    const record={id:crypto.randomUUID(),category,label,date};
    const left=options.carryAuthors?(oldOrigin||newOrigin):null;
    const right=options.carryAuthors?(newOrigin||oldOrigin):null;
    return {before:{...record,kind:'delete',author:left?.author||beforeAuthor,date:left?.date||date},
      after:{...record,kind:'insert',author:right?.author||afterAuthor,date:right?.date||date}};
  }

  const output=[];
  const family=node=>paragraphTypes.has(node.type)?'paragraph':node.type;
  const wrap=(node,revision)=>({...node,attrs:{...node.attrs,wordBlockRevision:revision}});
  const keys=(nodes)=>nodes.map(node=>({node,key:family(node)+'\u0000'+textKey(visibleText(node),options)}));
  const originals=keys(before),updates=keys(after);
  const groups=diffArrays(originals,updates,{comparator:(first,second)=>first.key===second.key,timeout:750,maxEditLength:5000})||[
    {removed:true,count:before.length},{added:true,count:after.length},
  ];
  let pendingBefore=[],pendingAfter=[],beforeIndex=0,afterIndex=0;
  const moveBefore=new Map(),moveAfter=new Map();

  /**
   * @brief 对齐未匹配区段中的整段移位与内容变更。
   */
  function flushBlocks() {
    /// 删除和插入的区段分别保持原文档与修订文档的相对顺序。
    let left=0,right=0;
    while (left<pendingBefore.length||right<pendingAfter.length) {
      const first=pendingBefore[left],second=pendingAfter[right];
      if (first&&second&&!moveBefore.has(first)&&!moveAfter.has(second)&&family(first)===family(second)) {
        compareBlock(first,second);
        left++;
        right++;
      } else {
        if (first) { compareBlock(first,null); left++; }
        if (second) { compareBlock(null,second); right++; }
      }
    }
    pendingBefore=[];
    pendingAfter=[];
  }

  /**
   * @brief 比较一对段落、表格或其他正文区块。
   * @param {object|null} first 删除侧的节点。
   * @param {object|null} second 插入侧的节点。
   */
  function compareBlock(first,second) {
    const node=second||first;
    const type=family(node);
    const move=first?moveBefore.get(first):moveAfter.get(second);
    if (move) { output.push(wrap(node,first?move.before:move.after)); return; }
    if (first?.type==='pageBreak'&&second?.type==='pageBreak'&&first.attrs?.section&&second.attrs?.section&&
        equalValue(wordSectionStructure(first.attrs.section),wordSectionStructure(second.attrs.section))) {
      /// 页眉或页脚内容差异在分节布局中独立审阅。
      output.push(second);
      return;
    }
    if (first&&second&&equalValue(first,second)||type==='table'&&!options.table||!comparisonBlockTypes.includes(node.type)) {
      if (second) output.push(second);
      return;
    }
    if (first&&second&&type==='paragraph'&&(!options.format||first.type===second.type&&equalValue(first.attrs,second.attrs))) {
      output.push(compareParagraph(first,second,options,change));
      return;
    }
    /// 段落布局或表格结构变化保留两棵完整节点树，可完整接受或拒绝。
    const category=type==='table'?'table':type==='paragraph'&&first&&second?'format':null;
    const label=type==='table'?tableLabel(first,second):category==='format'?'段落格式':null;
    const revisions=change(category,label,first?.[comparisonOrigin],second?.[comparisonOrigin]);
    if (first) output.push(wrap(first,revisions.before));
    if (second) output.push(wrap(second,revisions.after));
  }

  if (options.move) {
    /// 只有在一对完全一致的区块各有唯一匹配时认定为移位。
    const oldLocations=new Map(),newLocations=new Map();
    let left=0,right=0;
    for (const group of groups) {
      for (let index=0;index<group.count;index++) {
        const removed=group.added?null:originals[left++],added=group.removed?null:updates[right++];
        const locations=group.removed?oldLocations:group.added?newLocations:null;
        const item=group.removed?removed:added;
        if (locations&&paragraphTypes.has(item.node.type)&&visibleText(item.node).trim()) {
          locations.set(item.key,locations.has(item.key)?null:item.node);
        }
      }
    }
    for (const [key,node] of oldLocations) {
      const match=newLocations.get(key);
      if (!node||!match||!equalValue(node,match)) continue;
      const marker=change('move',visibleText(node).slice(0,100));
      moveBefore.set(node,marker);
      moveAfter.set(match,marker);
    }
  }
  for (const group of groups) {
    /// 每个连续区间可包含大量段落，按切片转移并保留两侧游标。
    if (group.removed) { pendingBefore=before.slice(beforeIndex,beforeIndex+group.count); beforeIndex+=group.count; continue; }
    if (group.added) { pendingAfter=after.slice(afterIndex,afterIndex+group.count); afterIndex+=group.count; continue; }
    flushBlocks();
    for (let index=0;index<group.count;index++) compareBlock(before[beforeIndex++],after[afterIndex++]);
  }
  flushBlocks();
  /// 比较副本继承目标的页面和样式，单独保存后才会在磁盘上生成文件。
  const destination=options.destination==='original'?original:revised;
  const title=options.destination==='new'?'比较结果':`${destination.title.replace(/\.[^.]+$/,'')}（比较结果）`;
  const stories=compareWordStories(first,second,output,options.bodyOnly?{...options,stories:false}:options,equalValue,destination.layout);
  const document={...makeDocument(title,output.length?output:[paragraph()],stories.layout,references.notes),
    nativeStyles:destination.nativeStyles,nativeTheme:destination.nativeTheme,dirty:true};
  const pending=[...references.pending,...stories.pending];
  if (pending.length) document.content.attrs={wordReferenceChanges:pending};
  count+=stories.pending.length;
  return {document,count};
}

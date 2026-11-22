/** @file word-reference-comparison.js
 *  @brief 比较批注、脚注、尾注与分节页眉页脚，并保存待审阅版本。
 */
import {paragraph} from './model.js';
import {inlineText} from './word-fields.js';

/** @brief 标识实际位于正文之外的五种修订。 */
export const referenceComparisonLabels={comment:'批注更改',footnote:'脚注更改',endnote:'尾注更改',header:'页眉更改',footer:'页脚更改'};

const noteKinds=['comment','footnote','endnote'];
const storyKinds=['header','footer'];
const variants=['default','first','even'];
const variantNames={default:'默认',first:'首页',even:'偶数页'};
const idPattern=/^[\w-]{1,100}$/;

/**
 * @brief 读取从 DOCX 和同步文档恢复的引用修订。
 * @param {object[]} values 源文档内携带的修订记录。
 * @returns {object[]} 合法的待审阅及已暂时选定的版本。
 */
export function wordReferenceChanges(values) {
  /// 保留有效范围和来源，按唯一 ID 限制同一事务中的修改目标。
  if (!Array.isArray(values)) return [];
  const seen=new Set();
  return values.slice(0,16000).filter(item=>{
    if (!item||!idPattern.test(item.id||'')||seen.has(item.id)||!Object.hasOwn(referenceComparisonLabels,item.category)) return false;
    if (noteKinds.includes(item.category)&&![item.before,item.after].every(note=>note==null||
        note.kind===item.category&&idPattern.test(note.id||'')&&typeof note.text==='string')) return false;
    if (storyKinds.includes(item.category)&&(!idPattern.test(item.sectionId||'')||!variants.includes(item.variant)||
        ![item.before,item.after].every(story=>story&&typeof story.text==='string'&&Array.isArray(story.content)))) return false;
    if (item.status&&!['before','after'].includes(item.status)) return false;
    seen.add(item.id);
    return true;
  });
}

/**
 * @brief 索引正文内批注覆盖范围以及脚注、尾注的引用位置。
 * @param {object[]} blocks 已接受输入稿修订后的正文。
 * @returns {Map<string,string>} 由段落上下文和范围生成的可比较引用。
 */
function noteLocations(blocks) {
  const anchors=new Map();
  let paragraphIndex=0;
  /** @brief 深入表格和列表，在每个段落内提取需要定位的注释。 */
  function visit(block) {
    if (block.type==='paragraph'||block.type==='heading') {
      paragraphIndex++;
      const children=block.content||[];
      const text=children.map(inlineText).join('');
      const ranges=new Map();
      let offset=0;
      for (const child of children) {
        /// 使用实际选中文字和邻近上下文，文档内数字部件编号可以重新分配。
        const value=inlineText(child);
        if (child.type==='footnote') ranges.set(child.attrs.id,`${offset}:${text.slice(Math.max(0,offset-24),offset)}|${text.slice(offset,offset+24)}`);
        for (const mark of child.marks||[]) if (mark.type==='commentAnchor') {
          const key=mark.attrs.id;
          ranges.set(key,ranges.has(key)?ranges.get(key)+value:`${offset}:${value}`);
        }
        offset+=value.length;
      }
      for (const [id,range] of ranges) {
        const location=`${paragraphIndex}:${text.slice(0,32)}:${range}`;
        anchors.set(id,anchors.has(id)?`${anchors.get(id)}\n${location}`:location);
      }
      return;
    }
    for (const child of block.content||[]) visit(child);
  }
  for (const block of blocks) visit(block);
  return anchors;
}

/**
 * @brief 对两份文档的引用进行配对，保存可单独处理的差异。
 * @param {object} original 原稿及其最终正文。
 * @param {object} revised 修订稿及其最终正文。
 * @param {object} options 已启用的比较类型及来源作者。
 * @param {Function} equal 比较结构内的有效属性。
 * @returns {object} 注释定义、原件 ID 映射及待处理项。
 */
export function compareWordNotes(original,revised,options,equal) {
  const before=original.notes||[],after=revised.notes||[];
  const oldAnchors=noteLocations(original.content.content||[]),newAnchors=noteLocations(revised.content.content||[]);
  const newById=new Map(after.map(note=>[note.id,note]));
  const notes=new Map(newById),oldIds=new Map(),pending=[],referenceMarks=new Map(),matched=new Set();
  const enabled=kind=>kind==='comment'?options.comments:options.notes;
  const referenceText=note=>({text:note.text,author:note.kind==='comment'?note.author||'':null,resolved:note.kind==='comment'&&Boolean(note.resolved),content:note.content});

  /**
   * @brief 创建配对修订，在正文中的独立注释引用上共用其修订标识。
   * @param {object|null} first 原文中出现的定义。
   * @param {object|null} second 修订稿中的定义。
   */
  function add(first,second) {
    /// 同一锚点的文本变化保留一个引用，移动及增删保留各自的正文标记。
    const category=(second||first).kind;
    const author=(second||first).author||options.revisedAuthor||options.originalAuthor||'作者';
    const entry={id:crypto.randomUUID(),category,author,date:new Date().toISOString(),before:first,after:second};
    pending.push(entry);
    if (first?.id!==second?.id&&category!=='comment') {
      if (first) referenceMarks.set(first.id,{id:entry.id,kind:'delete',category,author,date:entry.date});
      if (second) referenceMarks.set(second.id,{id:entry.id,kind:'insert',category,author,date:entry.date});
    }
  }

  for (const originalNote of before) {
    /// 先匹配稳定标识和实际引用，再用正文位置或内容对应 Word 重新编号后的注释。
    const oldAnchor=oldAnchors.get(originalNote.id);
    const exact=newById.get(originalNote.id);
    const candidates=after.filter(note=>note.kind===originalNote.kind&&!matched.has(note.id));
    const same=(note)=>equal(referenceText(originalNote),referenceText(note));
    const counterpart=(candidates.includes(exact)&&(same(exact)||!oldAnchor||oldAnchor===newAnchors.get(exact.id)||! /^\w+-\d+$/.test(exact.id))?exact:null)||
      (oldAnchor&&candidates.find(note=>newAnchors.get(note.id)===oldAnchor))||candidates.find(same)||
      (candidates.includes(exact)&&!candidates.some(note=>newAnchors.get(note.id)===oldAnchor)?exact:null);
    if (counterpart) {
      matched.add(counterpart.id);
      const newAnchor=newAnchors.get(counterpart.id);
      const relocated=Boolean(enabled(originalNote.kind)&&oldAnchor&&newAnchor&&oldAnchor!==newAnchor&&same(counterpart));
      const id=relocated?crypto.randomUUID():counterpart.id;
      const previous={...originalNote,id};
      oldIds.set(originalNote.id,id);
      if (relocated) notes.set(id,previous);
      if (enabled(originalNote.kind)&&(relocated||!same(counterpart))) add(previous,counterpart);
      continue;
    }
    const id=notes.has(originalNote.id)?crypto.randomUUID():originalNote.id;
    const previous={...originalNote,id};
    oldIds.set(originalNote.id,id);
    notes.set(id,previous);
    if (enabled(previous.kind)) add(previous,null);
  }
  for (const note of after) if (!matched.has(note.id)&&enabled(note.kind)) add(null,note);
  return {notes:[...notes.values()],oldIds,pending,referenceMarks};
}

/**
 * @brief 合并正文相同范围内新旧批注锚点，保留原有格式片段。
 * @param {object[]} original 原稿同一比较单元内的文字。
 * @param {object[]} revised 修订稿同一比较单元内的文字。
 * @returns {object[]} 标注真实位置的修订文字。
 */
export function retainWordCommentAnchors(original,revised) {
  const starts=new Map();
  let at=0;
  for (const node of original) {
    /// 储存覆盖范围，长度以编辑器的 UTF-16 字符位置计算。
    const end=at+node.text.length;
    const anchors=(node.marks||[]).filter(mark=>mark.type==='commentAnchor');
    if (anchors.length) starts.set(at,{end,anchors});
    at=end;
  }
  if (!starts.size||at!==revised.reduce((size,node)=>size+node.text.length,0)) return revised;
  const boundaries=[...new Set([...starts].flatMap(([start,entry])=>[start,entry.end]))].sort((a,b)=>a-b);
  const result=[];
  at=0;
  for (const node of revised) {
    const end=at+node.text.length;
    const points=[at,...boundaries.filter(point=>point>at&&point<end),end];
    for (let index=1;index<points.length;index++) {
      const start=points[index-1];
      const marks=[...node.marks||[]];
      for (const [position,source] of starts) if (position<=start&&source.end>start) {
        for (const mark of source.anchors) if (!marks.some(value=>value.type==='commentAnchor'&&value.attrs.id===mark.attrs.id)) marks.push(mark);
      }
      result.push({...node,text:node.text.slice(start-at,points[index]-at),...(marks.length?{marks}:{})});
    }
    at=end;
  }
  return result;
}

/**
 * @brief 构建节中实际生效的页眉、页脚及首页、偶数页变体。
 * @param {object[]} layouts 按正文顺序排列的分节版式。
 * @returns {Map<string,object>[]} 解析继承后的各节故事。
 */
function effectiveStories(layouts) {
  const inherited=new Map();
  return layouts.map(layout=>{
    const native=layout.nativeSection||{};
    for (const kind of storyKinds) for (const variant of variants) {
      const key=`${kind}:${variant}`;
      const stored=native.stories?.find(item=>item.kind===kind&&item.variant===variant);
      const fallback=layout[`${kind}Variants`]?.[variant];
      const text=String(variant==='default'?layout[kind]||'':fallback?.text||'');
      const pageNumber=variant==='default'?(layout.pageNumber===native.baseline?.pageNumber?
        Boolean(native.variants?.[`${kind}Variants`]?.default?.pageNumber):layout.pageNumber===kind):Boolean(fallback?.pageNumber);
      const previous=inherited.get(key);
      const baseline=stored||previous;
      const content=baseline&&text===baseline.text&&pageNumber===Boolean(baseline.pageNumber)&&Array.isArray(baseline.content)?baseline.content:
        [...(text?text.split('\n').map(line=>paragraph(line)):[]),...(pageNumber?[{type:'paragraph',attrs:{textAlign:'center'},
          content:[{type:'wordField',attrs:{instruction:' PAGE ',value:'1'}}]}]:[])];
      inherited.set(key,{text,pageNumber,content});
    }
    return new Map(inherited);
  });
}

/**
 * @brief 用独立版本替换一个分节中的页眉或页脚故事。
 * @param {object} layout 当前分节版式。
 * @param {object} change 页眉、页脚及版式定位。
 * @param {object} version 所选版本，含文字、域和绘图。
 * @returns {object} 保留原有节属性的新布局。
 */
export function applyWordStoryVersion(layout,change,version) {
  const {category:kind,variant}=change;
  const key=`${kind}Variants`,native=layout.nativeSection||{};
  const details={text:String(version.text||''),pageNumber:Boolean(version.pageNumber)};
  const next={...layout,[key]:{...layout[key],[variant]:details}};
  if (variant==='default') {
    /// 真实页码字段和摘要同步，保留另一种故事中已选定的页码。
    next[kind]=details.text;
    next.pageNumber=details.pageNumber?kind:next.pageNumber===kind?'':next.pageNumber;
  }
  next.nativeSection={...native,
    stories:[...(native.stories||[]).filter(story=>story.kind!==kind||story.variant!==variant),{kind,variant,...details,content:version.content}],
    variants:{...native.variants,[key]:{...native.variants?.[key],[variant]:details}},
    baseline:{...native.baseline,[kind]:next[kind],pageNumber:next.pageNumber},
  };
  return next;
}

/**
 * @brief 对齐正文分节，并为所有变化的页眉页脚生成单独的记录。
 * @param {object} original 原文档最终正文和布局。
 * @param {object} revised 修订文档最终正文和布局。
 * @param {object[]} output 含结构修订的结果正文。
 * @param {object} options 比较设置与作者。
 * @param {Function} equal 比较有效的正文属性。
 * @param {object} [targetLayout=revised.layout] 比较副本使用的文末版式。
 * @returns {object} 待处理项和文末分节的布局。
 */
export function compareWordStories(original,revised,output,options,equal,targetLayout=revised.layout) {
  if (!options.stories) return {pending:[],layout:targetLayout};
  const boundaries=nodes=>nodes.filter(node=>node.type==='pageBreak'&&node.attrs?.section&&node.attrs.wordBlockRevision?.kind!=='delete');
  const oldBreaks=boundaries(original.content.content||[]),newBreaks=boundaries(output);
  const oldLayouts=[...oldBreaks.map(node=>node.attrs.section),original.layout];
  const newLayouts=[...newBreaks.map(node=>node.attrs.section),revised.layout];
  const oldStories=effectiveStories(oldLayouts);
  const newStories=effectiveStories(newLayouts);
  const pending=[];
  let layout=targetLayout;
  for (const [index,stories] of newStories.entries()) {
    const isLast=index===newStories.length-1;
    const oldIndex=isLast?oldStories.length-1:index;
    const previous=oldStories[oldIndex];
    if (!previous) continue;
    const node=newBreaks[index],position=output.indexOf(node),sectionId=isLast?'last':crypto.randomUUID();
    for (const [key,second] of stories) {
      /// 变体分别审阅，通过稳定的节标识追踪文档中的位置。
      const first=previous.get(key);
      if (equal(first,second)) continue;
      const [category,variant]=key.split(':');
      /// 两边都从上一节继承的内容使用上一节的修订，避免为同一页眉重复做决定。
      const explicit=source=>source.nativeSection?.stories?.some(story=>story.kind===category&&story.variant===variant);
      if (index&&oldIndex&&!explicit(newLayouts[index])&&!explicit(oldLayouts[oldIndex])&&
          equal(second,newStories[index-1].get(key))&&equal(first,oldStories[oldIndex-1].get(key))) continue;
      const entry={id:crypto.randomUUID(),category,sectionId,sectionIndex:index,variant,
        label:`第 ${index+1} 节 · ${variantNames[variant]}`,author:options.revisedAuthor||options.originalAuthor||'作者',
        date:new Date().toISOString(),before:first,after:second};
      pending.push(entry);
      if (isLast) layout=applyWordStoryVersion(layout,entry,second);
      else {
        /// 同一节中的多种变体合并到当前布局副本。
        const target=output[position];
        if (target) {
          const section=applyWordStoryVersion(target.attrs.section,entry,second);
          output[position]={...target,attrs:{...target.attrs,section:{...section,wordComparisonSection:sectionId}}};
        }
      }
    }
  }
  return {pending,layout};
}

/**
 * @brief 根据文档事务更新正文之外的选定版本。
 * @param {object} document 当前内存文档。
 * @param {object[]} before 操作发起前的修订状态。
 * @param {object[]} after 操作完成后的修订状态。
 * @returns {boolean} 页面或注释是否需要重绘。
 */
export function applyWordReferenceVersions(document,before,after) {
  const previous=new Map(wordReferenceChanges(before).map(item=>[item.id,item.status]));
  let changed=false;
  for (const item of wordReferenceChanges(after)) {
    if (!previous.has(item.id)||previous.get(item.id)===item.status) continue;
    /// 待审阅状态优先显示修订内容，撤消后也恢复原有的删除候选。
    const reference=item.status==='before'?item.before:item.after;
    if (noteKinds.includes(item.category)) {
      const selected=item.status?[reference]:[item.after,item.before?.id!==item.after?.id?item.before:null];
      document.notes=applyReferenceNotes(document.notes,item,selected);
      changed=true;
    } else if (item.sectionId==='last') {
      document.layout=applyWordStoryVersion(document.layout,item,reference);
      changed=true;
    }
  }
  return changed;
}

/**
 * @brief 应用一个注释差异允许保留的定义。
 * @param {object[]} values 当前注释顺序及内容。
 * @param {object} item 配对修订。
 * @param {object[]} selected 当前视图选择的一侧或两侧。
 * @returns {object[]} 保留文档原顺序的注释。
 */
function applyReferenceNotes(values,item,selected) {
  /// 原编号及其他批注按原顺序保留，用同一真实标识更新当前定义。
  const ids=new Set([item.before?.id,item.after?.id].filter(Boolean));
  const notes=new Map(selected.filter(Boolean).map(note=>[note.id,note]));
  const updated=values.flatMap(note=>{
    if (!ids.has(note.id)) return [note];
    if (!notes.has(note.id)) return [];
    const next=notes.get(note.id);
    notes.delete(note.id);
    return [next];
  });
  return [...updated,...notes.values()];
}

/**
 * @brief 获取原始、最终或全部标记视图下的注释定义。
 * @param {object[]} notes 当前可保存的注释。
 * @param {object[]} changes 当前文档的待审阅状态。
 * @param {string} view Word 的审阅显示模式。
 * @returns {object[]} 用于显示或打印的注释，独立于存档状态。
 */
export function wordReviewNotes(notes,changes,view) {
  /// 切换视图只切换呈现侧，接受和拒绝仍需要明确的审阅操作。
  if (view!=='original'&&view!=='final') return notes;
  const variant=view==='original'?'before':'after';
  return wordReferenceChanges(changes).filter(item=>!item.status&&!item.sectionId)
    .reduce((items,item)=>applyReferenceNotes(items,item,[item[variant]]),notes);
}

/**
 * @brief 计算当前审阅视图显示的真实分节页眉页脚。
 * @param {object} layout 当前版式或分节属性。
 * @param {object[]} changes 待审阅的附属差异。
 * @param {string} view Word 的审阅显示模式。
 * @param {string} sectionId 当前节的标识。
 * @returns {object} 可以直接用于页面绘制的版式。
 */
export function wordReviewStoryLayout(layout,changes,view,sectionId) {
  /// 最终稿保存当前生效的页眉页脚，原始模式临时换成各节比较前的版本。
  if (view!=='original'||!sectionId) return layout;
  return wordReferenceChanges(changes).filter(item=>!item.status&&item.sectionId===sectionId)
    .reduce((value,item)=>applyWordStoryVersion(value,item,item.before),layout);
}

/**
 * @brief 提供与页眉页脚无关的分节属性，用于正文结构比较。
 * @param {object} section 分节属性。
 * @returns {object|null} 可以作为分节结构差异依据的字段。
 */
export function wordSectionStructure(section) {
  /// 头尾故事通过自己的修订卡片呈现，避免同一变更重复为正文分节。
  if (!section) return null;
  const {header,footer,pageNumber,headerVariants,footerVariants,nativeSection,wordComparisonSection,...structure}=section;
  return {...structure,nativeProperties:nativeSection?.properties};
}

/**
 * @brief 提供审阅卡片所需的文本摘要并提示页码或其他非文字对象。
 * @param {object|null} version 原稿或修订稿的故事、注释。
 * @returns {string} 可读的修订内容。
 */
export function wordReferenceSummary(version) {
  /// 空版本表示该侧不存在，图形和域仍通过完整预览显示。
  if (!version) return '空';
  const values=[version.text,version.pageNumber?'页码':''];
  if (!values.some(Boolean)&&version.content?.length) values.push('对象或格式');
  return values.filter(Boolean).join('\n')||'空';
}

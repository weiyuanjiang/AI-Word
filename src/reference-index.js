/** @file reference-index.js
 *  @brief 在正文中标记索引与法律引文，按实际页码生成可更新的 Word 域。
 */
import {checkbox,dialog,field} from './dialogs.js';
import {escapeHtml as h} from './model.js';
import {fieldName} from './word-fields.js';

/** @brief Word 法律引文目录的内置类别及编号。 */
const authorityCategories=[
  ['1','案例'],['2','法规'],['3','其他引文'],['4','规则'],['5','论文'],['6','条例'],['7','宪法'],
];

/** @brief 两种目录共用更新逻辑，各自输出独立的域与段落样式。 */
const references={
  XE:{title:'索引',style:'Index1',result:'INDEX'},
  TA:{title:'引文目录',style:'TableofAuthorities',result:'TOA'},
};

/**
 * @brief 整理用户录入或选中的条目文字。
 * @param {string} value 表单中的条目信息。
 * @returns {string} 单行范围内的有效文本。
 */
function entryText(value) {
  /// 压缩换行和制表符，保持域指令与缓存结果为有效单行条目。
  return String(value??'').replace(/\s+/gu,' ').trim().slice(0,400);
}

/**
 * @brief 将 Word 域参数转成带引号的字段。
 * @param {string} text 已整理的条目值。
 * @returns {string} 可嵌入域指令的文本参数。
 */
function quotedField(text) {
  /// 转义条目中的引号和反斜线，不影响域开关。
  return '"'+text.replace(/["\\]/g,'\\$&')+'"';
}

/**
 * @brief 读取指定类型的条目域，与当前格式的本机 Word 文档互通。
 * @param {string} instruction 域指令。
 * @param {string} kind XE 或 TA。
 * @returns {object|null} 主条目、交叉引用及引文类别。
 */
function readEntry(instruction,kind) {
  /// 使用词元区分域开关和带引号的正文，保留用户输入的引号。
  if (fieldName(instruction)!==kind) return null;
  const tokens=instruction.trim().match(/"(?:\\.|[^"\\])*"|[^\s"]+/g)?.slice(1)||[];
  const decode=token=>String(token||'').replace(/^"|"$/g,'').replace(/\\(["\\])/g,'$1');
  const option=key=>decode(tokens[tokens.indexOf(key)+1]);
  const text=kind==='XE'?decode(tokens[0]):tokens.includes('\\l')?option('\\l'):'';
  if (!text) return null;
  return {text,category:tokens.includes('\\c')?option('\\c'):'3',see:tokens.includes('\\t')?option('\\t'):'',
    range:tokens.includes('\\r')?option('\\r'):'',bold:tokens.includes('\\b'),italic:tokens.includes('\\i')};
}

/**
 * @brief 查找与选中词条匹配的全部正文位置。
 * @param {import('@tiptap/pm/model').Node} doc 正文根节点。
 * @param {string} term 用于匹配的正文文字。
 * @returns {number[]} 每次匹配结束后的可插入位置。
 */
function matchingEntries(doc,term) {
  /// 合并连续文字节点，让横跨加粗及常规格式的词条也可匹配。
  const positions=[];
  if (!term) return positions;
  doc.descendants((node,pos)=>{
    if (!node.isTextblock||Object.values(references).some(reference=>reference.style===node.attrs.wordStyleId)) return;
    let buffer='',start=0;
    /** @brief 把本段连续文字中的命中位置追加到正文偏移列表。 */
    const flush=()=>{
      /// 按不重叠的顺序定位词条。
      for (let index=buffer.indexOf(term);index>=0;index=buffer.indexOf(term,index+term.length)) {
        positions.push(start+index+term.length);
      }
      buffer='';
    };
    node.forEach((inline,offset)=>{
      if (!inline.isText) { flush(); return; }
      if (!buffer) start=pos+offset+1;
      buffer+=inline.text;
    });
    flush();
    return false;
  });
  return positions;
}

/**
 * @brief 把标记写在匹配位置之后，同时保留正文和原词条。
 * @param {import('@tiptap/core').Editor} editor 当前编辑器。
 * @param {number[]} positions 需要标记的正文位置。
 * @param {string} instruction 已构建的域指令。
 */
function placeEntries(editor,positions,instruction) {
  /// 从后向前应用选区偏移，同一位置同一标记只写入一次。
  const {state}=editor,transaction=state.tr.setMeta('skipRevision',true);
  for (const position of [...new Set(positions)].sort((a,b)=>b-a)) {
    if (state.doc.nodeAt(position)?.attrs.instruction===instruction) continue;
    transaction.insert(position,state.schema.nodes.wordField.create({instruction,value:''}));
  }
  if (transaction.docChanged) editor.view.dispatch(transaction.scrollIntoView());
  editor.commands.focus();
}

/**
 * @brief 以字段类型构建聚合条目，按正文页码去重。
 * @param {object} app 文档窗口。
 * @param {string} kind 所需标记类别。
 * @param {string} category 引文目录的类别筛选。
 * @param {object[]} bookmarks 可用于页码范围的书签。
 * @returns {object[]} 排好序的目录结果。
 */
function referenceEntries(app,kind,category,bookmarks) {
  /// 使用包含标记的段落定位页码，隐藏域没有独立的可见尺寸。
  const entries=new Map(),doc=app.editor.state.doc;
  const pageAt=pos=>app.pageAt(pos)||1;
  doc.descendants((node,pos)=>{
    if (!node.isTextblock) return;
    for (const child of node.children) {
      if (child.type.name!=='wordField') continue;
      const entry=readEntry(child.attrs.instruction,kind);
      if (!entry||kind==='TA'&&category!=='all'&&entry.category!==category) continue;
      const key=kind==='TA'?entry.category+'\t'+entry.text:entry.text;
      const current=entries.get(key)||{...entry,pages:new Set(),see:new Set()};
      if (entry.see) current.see.add(entry.see);
      else {
        const bookmark=entry.range&&bookmarks.find(item=>item.name===entry.range);
        if (bookmark) {
          /// 页码范围关联同名的开始和结束位置。
          let last=bookmark.pos;
          doc.descendants((mark,position)=>{
            if (mark.type.name==='bookmark'&&mark.attrs.name===bookmark.name&&mark.attrs.edge==='end') last=position;
          });
          const firstPage=pageAt(doc.resolve(bookmark.pos).before()),lastPage=pageAt(doc.resolve(last).before());
          current.pages.add(firstPage===lastPage?String(firstPage):firstPage+'–'+lastPage);
        } else current.pages.add(String(pageAt(pos)));
      }
      entries.set(key,current);
    }
    return false;
  });
  return [...entries.values()].sort((a,b)=>(kind==='TA'?Number(a.category)-Number(b.category):0)||a.text.localeCompare(b.text,'zh-CN'));
}

/**
 * @brief 提供标记条目、标记引文及两种目录的插入更新命令。
 * @param {object} app 文档窗口及编辑器入口。
 * @param {Function} getBookmarks 读取当前文档的书签位置。
 * @param {Function} insertReferenceList 写入或更新有独立样式的目录段落。
 * @returns {object} 引用选项卡需要的命令。
 */
export function referenceIndexActions(app,getBookmarks,insertReferenceList) {
  /**
   * @brief 显示索引或引文标记对话框并提交指定文本。
   * @param {string} kind 标记域类别。
   */
  async function mark(kind) {
    /// 选择停留在正文，关闭对话框后校验同一文档与位置再应用。
    const editor=app.editor;
    if (!app.isEditable()) return;
    const {doc,selection}=editor.state;
    if (!selection.$to.parent.isTextblock) return;
    const selected=entryText(doc.textBetween(selection.from,selection.to,' '));
    const bookmarks=getBookmarks();
    const index=field('主索引项(M)','main',selected,{required:true})+field('次索引项(S)','sub','')+
      `<fieldset class="office-fieldset"><legend>选项</legend>
        ${field('类型','kind','page',{options:[['page','当前页'],['see','交叉引用'],['range','页码范围']]})}
        ${field('交叉引用','see','')}${field('书签','bookmark','',{options:[['','选择书签'],...bookmarks.map(item=>[item.name,item.name])]})}
      </fieldset>`;
    const authority=field('所选文字','main',selected,{required:true})+field('短引文','short',selected)+
      field('类别','category','1',{options:authorityCategories});
    const data=await dialog(kind==='XE'?'标记索引项':'标记引文',
      `<input type="hidden" name="applyAll" value="0">${kind==='XE'?index:authority}
      <fieldset class="office-fieldset"><legend>页码格式</legend>${checkbox('加粗(B)','bold',false)}${checkbox('倾斜(I)','italic',false)}</fieldset>`,
      {accept:'标记',cancel:'关闭',className:'office-native-dialog word-reference-dialog',
        leftActions:'<button type="button" data-reference-all>标记全部</button>',setup(form) {
          /// 根据当前类型管理参数输入，并使用同一个表单提交全部标记。
          const refresh=()=>{
            if (kind!=='XE') return;
            form.elements.see.disabled=form.elements.kind.value!=='see';
            form.elements.see.required=!form.elements.see.disabled;
            form.elements.bookmark.disabled=form.elements.kind.value!=='range';
            form.elements.bookmark.required=!form.elements.bookmark.disabled;
          };
          form.elements.kind?.addEventListener('change',refresh);
          form.querySelector('[data-reference-all]').onclick=()=>{
            if (!form.reportValidity()) return;
            form.elements.applyAll.value='1';
            form.querySelector('button[type="submit"]').click();
          };
          refresh();
        },
      });
    if (!data||!app.isEditable()||editor!==app.editor||editor.state.doc!==doc) return;
    const value=entryText(data.main),sub=entryText(data.sub),short=entryText(data.short)||value;
    if (!value) return;
    const body=kind==='XE'?quotedField(sub?value+':'+sub:value):
      '\\l '+quotedField(value)+' \\s '+quotedField(short)+' \\c '+data.category;
    const format=(data.bold?' \\b':'')+(data.italic?' \\i':'');
    const target=data.kind==='see'?' \\t '+quotedField(entryText(data.see)):
      data.kind==='range'?' \\r '+quotedField(data.bookmark):'';
    const positions=data.applyAll==='1'?matchingEntries(doc,kind==='TA'?short:selected||value):[selection.to];
    if (positions.length) placeEntries(editor,positions,kind+' '+body+format+target);
    else app.notify('正文中未找到匹配的条目。');
  }

  /**
   * @brief 生成带原生域指令的目录和当前页码缓存。
   * @param {string} kind 来源域类别。
   * @param {boolean} update 是否更新正文中的现有目录。
   */
  async function generate(kind,update) {
    /// 更新继承已有字段指令，插入时可选择引文类别。
    const editor=app.editor,doc=editor.state.doc;
    if (!app.isEditable()) return;
    const {title,style,result}=references[kind];
    let instruction=result,category='all';
    if (update) doc.forEach(node=>{
      /// 本机 Word 可能将样式标识本地化，直接读取索引域指令。
      const code=node.firstChild?.attrs.instruction;
      if (fieldName(code)===result&&instruction===result) instruction=code;
    });
    if (kind==='TA') {
      if (update) category=instruction.match(/\\c\s+(\d+)/i)?.[1]||'all';
      else {
        const data=await dialog('引文目录',field('类别','category','all',{options:[['all','全部'],...authorityCategories]}),{className:'office-native-dialog'});
        if (!data||editor!==app.editor||editor.state.doc!==doc) return;
        category=data.category;
        if (category!=='all') instruction+=' \\c '+category;
      }
    }
    const entries=referenceEntries(app,kind,category,getBookmarks());
    if (!entries.length&&!update) {
      app.notify(kind==='XE'?'请先标记索引条目。':'请先标记对应类别的引文。');
      return;
    }
    /// 删除最后一个标记后，更新结果清除先前缓存的条目。
    const lines=entries.length?[]:[kind==='XE'?'未找到索引条目。':'未找到对应类别的引文。'];
    let lastCategory='';
    for (const entry of entries) {
      /// 引文按类别分组，索引按主条目与子条目排序。
      if (kind==='TA'&&category==='all'&&entry.category!==lastCategory) {
        lastCategory=entry.category;
        lines.push(authorityCategories.find(([key])=>key===lastCategory)?.[1]||'其他引文');
      }
      const pages=[...entry.pages].sort((a,b)=>parseInt(a,10)-parseInt(b,10));
      const term=kind==='XE'?entry.text.replaceAll(':',' › '):entry.text;
      const references=[...entry.see].map(value=>'见 '+value);
      lines.push(term+'\t'+[...pages,...references].join('，'));
    }
    insertReferenceList(title,style,[{type:'paragraph',content:[{type:'wordField',attrs:{instruction,value:lines.join('\n')}}]}],update);
  }

  /// 引用选项卡和键盘快捷键使用同一份标记及目录生成逻辑。
  return {markIndexEntry:()=>mark('XE'),markCitation:()=>mark('TA'),
    insertIndex:mode=>generate('XE',mode==='update'),insertAuthorities:mode=>generate('TA',mode==='update')};
}

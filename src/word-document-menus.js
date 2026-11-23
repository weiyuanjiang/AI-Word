/**
 * @file word-document-menus.js
 * @brief 引用、邮件与审阅的本机大小命令列表和内容图库。
 */
import { escapeHtml as h } from './model.js';
import { actionAttrs, icon } from './ui.js';

/**
 * @brief 渲染本机命令菜单的图标槽、访问键和子菜单入口。
 * @param {object[]} items 按 Word 顺序组织的命令和分隔线。
 * @returns {string} 下拉菜单的内容。
 */
function documentItems(items) {
  /// 左列复用命令图标和选中标记，访问键字母可见并保留辅助技术名称。
  return items.map(item=>{
    if (!item) return '<div class="popup-separator" role="separator"></div>';
    const [label,action,arg,glyph,active,disabled,menu]=item;
    const caption=h(label).replace(/\(([A-Z])\)/g,'(<u>$1</u>)');
    const key=label.match(/\(([A-Z])\)/)?.[1]?.toLowerCase();
    const applied=active==null?'':` aria-pressed="${Boolean(active)}"`;
    return `<button type="button" class="menu-item word-document-command" ${actionAttrs(action,arg,menu)}${applied}${key?` data-word-menu-key="${key}"`:''}${disabled?' disabled':''}>
      <span class="menu-glyph">${active?icon('Check'):glyph?icon(glyph):''}</span><span>${caption}</span>
      ${menu?icon('ChevronRight','chevron menu-submenu-arrow'):''}</button>`;
  }).join('');
}

/**
 * @brief 按目录图库中实际的三种内置条目生成预览。
 * @param {boolean} hasToc 当前正文包含自动或手动目录。
 * @returns {string} 对应模板和本地维护命令。
 */
function tocGallery(hasToc) {
  /// 预览使用真实文本、缩进和制表位，点击样式即创建对应的目录类型。
  const previews=[['manual','手动目录'],['automatic1','自动目录 1'],['automatic2','自动目录 2']].map(([value,label])=>{
    const lines=Array.from({length:3},(_,index)=>{
      const text=value==='manual'?`键入章标题(第 ${index+1} 级)`:`标题 ${index+1}`;
      return `<span class="word-directory-sample-row" style="--sample-level:${index}"><span>${text}</span><i></i><span>${value==='manual'?index+1:1}</span></span>`;
    }).join('');
    return `<button type="button" class="menu-item word-document-template word-directory-template" data-action="insertToc" data-arg="${value}">
      <strong>${label}</strong><span class="word-directory-sample"><span class="word-directory-sample-title">目录</span>${lines}</span></button>`;
  }).join('');
  return `<div class="word-document-gallery-title">内置</div><div class="word-document-templates">${previews}</div><div class="popup-separator"></div>
    ${documentItems([['自定义目录(C)…','customToc',null,'FileText'],['删除目录(R)','removeToc',null,'FileX',undefined,!hasToc]])}`;
}

/**
 * @brief 生成书目内置样式和仅插入条目的底部命令。
 * @returns {string} 可应用的书目预览及命令。
 */
function bibliographyGallery() {
  /// 三种标题共用所选文献格式，各自保留插入后的标题文字。
  const previews=['书目','引用文献','参考文献'].map(title=>`<button type="button" class="menu-item word-document-template word-bibliography-template" data-action="bibliography" data-arg="${title}">
    <strong>${title}</strong><span class="word-bibliography-sample"><span>${title}</span>
    <small>作者. (年份). 文献标题. 出版者.</small><small>作者. (年份). 文献标题. 出版者.</small></span></button>`).join('');
  return `<div class="word-document-gallery-title">内置</div><div class="word-document-templates">${previews}</div><div class="popup-separator"></div>
    ${documentItems([['插入书目(I)','bibliography','entries','BookOpen']])}`;
}

/**
 * @brief 根据当前文档位置和编辑状态生成原生顺序的下拉内容。
 * @param {string} name 功能区发出的菜单名称。
 * @param {object} state 文档、合并数据和标记状态。
 * @param {object} selection 当前编辑器选择。
 * @returns {string|null} 已处理的菜单内容，或交由通用菜单处理。
 */
export function wordDocumentMenu(name,state,selection) {
  /// 图库和命令列表共用应用的正常分派入口，菜单显示由实际状态决定。
  if (name==='toc') return tocGallery(Boolean(selection.hasToc));
  if (name==='bibliographyMenu') return bibliographyGallery();
  if (name==='citation') {
    const sources=(state.document.sources||[]).map(source=>[source.title||source.author||source.tag,'citeSource',source.tag,'BookOpen']);
    return documentItems([...sources,...(sources.length?[null]:[]),['添加新源(N)…','citation',null,'BookPlus'],
      ['添加新占位符(P)…','citationPlaceholder',null,'FileQuestionMark']]);
  }
  if (name==='mergeFields') return state.merge.headers.length?documentItems(state.merge.headers.map(field=>[field,'insertField',field,'Type'])):null;
  if (name==='mergeStart') {
    const types=[['信函(L)','信函','FileText'],['信封(V)','信封','Mail'],['标签(B)','标签','Tags'],['目录(D)','目录','ListOrdered']];
    return documentItems([...types.map(([label,type,glyph])=>[label,'mergeType',type,glyph,state.merge.kind===type]),
      null,['普通 Word 文档(N)','mergeType','普通 Word 文档','FileText',state.merge.kind==='普通 Word 文档']]);
  }
  if (name==='accept'||name==='reject') {
    /// 可见修订由当前作者和类型筛选确定，整篇文档命令保留全部记录。
    const keep=name==='accept';
    const label=keep?'接受':'拒绝';
    const method=keep?'keep':'discard';
    const glyph=keep?'FileCheck':'FileX';
    return documentItems([
      [label+'并移到下一处(A)','applySelectedRevision',method+',,next',glyph],
      [label+'此更改(C)','applySelectedRevision',method,keep?'Check':'X'],
      [label+'显示的所有更改(V)','applyRevisions',method+',,visible',glyph,undefined,!selection.hasVisibleRevisions],
      [label+'所有更改(D)','applyRevisions',method,glyph],
      [label+'所有更改并停止修订(S)','applyRevisions',method+',,stop',glyph],
    ]);
  }
  const flags=state.reviewFlags;
  const hidden=state.inkHidden;
  const menus={
    nextNotes:[['下一条脚注(X)','nextNote','footnote,1','StepForward'],['上一条脚注(P)','nextNote','footnote,-1','StepBack'],null,
      ['下一条尾注(N)','nextNote','endnote,1','StepForward'],['上一条尾注(V)','nextNote','endnote,-1','StepBack']],
    mergeRecipients:[['键入新列表(N)…','newRecipients',null,'ContactRound'],['使用现有列表(E)…','loadRecipients',null,'FolderOpen']],
    mergeRules:[['询问(A)…','mergePrompt','ASK','CircleHelp'],['填充(F)…','mergePrompt','FILLIN','Type'],
      ['如果…那么…否则(I)…','mergeCondition','IF','FileCode2'],['合并记录编号(R)','recordNumber',null,'ListOrdered'],
      ['合并序列编号(S)','mergeSequence',null,'ListOrdered'],['下一记录(N)','mergeNextRecord',null,'StepForward'],
      ['下一记录条件(X)…','mergeCondition','NEXTIF','StepForward'],['设置书签(E)…','mergePrompt','SET','Bookmark'],
      ['跳过记录条件(K)…','mergeCondition','SKIPIF','SkipForward']],
    mergeFinish:[['编辑单个文档(E)…','finishMerge',null,'Files'],['打印文档(P)…','printMerge',null,'Printer'],null,
      ['导出合并文档…','saveMerge',null,'Save']],
    reviewDisplay:[['简单标记(S)','reviewView','simple',null,state.review==='simple'],
      ['所有标记(A)','reviewView','all',null,state.review==='all'],['无标记(N)','reviewView','final',null,state.review==='final'],
      ['原始状态(O)','reviewView','original',null,state.review==='original']],
    reviewMarkup:[['插入和删除(I)','reviewFlag','content',null,flags.content],['设置格式(F)','reviewFlag','format',null,flags.format],
      ['批注框(B)',null,null,'FileText',null,false,'reviewBalloons'],['特定人员(S)',null,null,null,null,false,'markupFilter']],
    reviewBalloons:[['在批注框中显示修订(B)','reviewBalloons','all',null,state.reviewBalloons==='all'],
      ['以嵌入方式显示所有修订(I)','reviewBalloons','inline',null,state.reviewBalloons==='inline'],
      ['仅在批注框中显示格式设置(F)','reviewBalloons','format',null,state.reviewBalloons==='format']],
    markupFilter:[['所有审阅者(A)','reviewAuthor','*',null,!state.reviewAuthor],
      ...state.reviewAuthors.map(name=>[name,'reviewAuthor',name,null,state.reviewAuthor===name])],
    reviewPane:[['垂直审阅窗格(V)','revisions','vertical','PanelRight',state.side==='revisions'&&state.reviewPane==='vertical'],
      ['水平审阅窗格(H)','revisions','horizontal','PanelBottom',state.side==='revisions'&&state.reviewPane==='horizontal']],
    tracking:[['为每个人修订(E)','trackingMode','everyone',null,state.tracking&&state.trackingMode==='everyone'],
      ['仅修订我的更改(J)','trackingMode','self',null,state.tracking&&state.trackingMode==='self']],
    commentDisplay:[['显示批注(C)','comments',null,'MessageSquare',state.side==='comments'],
      ['显示批注标记(M)','reviewFlag','comments',null,flags.comments]],
    deleteComments:[['删除(D)','deleteComment',null,'MessageSquareX',null,!selection.selectedComment],
      ['删除显示的所有批注(V)','deleteComments','visible','MessageSquareX'],
      ['删除文档中的所有批注(A)','deleteComments','all','MessageSquareX']],
    reviewInk:[['隐藏墨迹(H)','inkVisibility',null,'PenOff',hidden],['删除文档中的所有墨迹(D)','removeReviewInk',null,'Eraser',null,!selection.hasInk]],
    spellOptions:[['拼写和语法(G)','proof',null,'SpellCheck'],['校对选项(O)…','options','校对','Settings']],
    accessibilityMenu:[['检查辅助功能(A)','accessibility',null,'Accessibility'],['辅助功能选项(O)…','options','辅助功能','Settings']],
    language:[['设置校对语言(L)…','language',null,'Languages'],['语言首选项(P)…','options','语言','Languages']],
  };
  return menus[name]?documentItems(menus[name]):null;
}

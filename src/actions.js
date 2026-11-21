import { applyRevisions, getHeadings } from './editor.js';
import { version } from '../package.json';
import { choice, dialog, field, prompt, showFontDialog, showPageBorderDialog, showPageSetupDialog, showParagraphDialog } from './dialogs.js';
import { columnPreset, showColumnsDialog } from './column-dialog.js';
import { blockChart, decodeImage, shape } from './graphics.js';
import { decodeText, mergeDocuments, mergeRecord, parseCsv, recipients } from './merge.js';
import { clamp, colorIsValid, escapeHtml as h, fontName, fonts, heading, languageLabels, lineNumberSettings, makeDocument, marginPresets, paragraph, textNode } from './model.js';
import { button, close, icon, paintIcons } from './ui.js';
import { readDocx } from './word-format.js';
import { directoryRanges, refreshDirectory } from './word-toc.js';
import { wordSelectionFont } from './word-typography.js';
import { tableActions } from './table-tools.js';
import { pictureActions } from './picture-tools.js';
import { fieldActions, shownText } from './field-commands.js';
import { bindObjectPane, objectActions, objectPane } from './object-tools.js';
import { smartArtActions } from './smart-art-design.js';

const numberInput = (min,max,step=1) => ({ type:'number',min,max,step });
const headingMarkup = (label, content) => `<div class="pane-heading">${label}${close('closePane')}</div>${content}`;
const lines = value => String(value).split(/\r\n|\n|\r/);
const selectableNotes = (state, kind = 'comment') => state.document.notes.filter(note => kind==='comment' ? note.kind==='comment' : ['footnote','endnote'].includes(note.kind));
const selectedText = editor => editor.state.doc.textBetween(editor.state.selection.from,editor.state.selection.to,'\n');
const selectionAttrs = editor => ({ ...editor.getAttributes('paragraph'), ...Object.fromEntries(Object.entries(editor.getAttributes('heading')).filter(([,value])=>value!=null)) });

function rangesFor(editor, mark, id) {
  const ranges=[];
  editor.state.doc.descendants((node,pos) => {
    if (!node.isInline) return;
    for (const value of node.marks) if (value.type.name===mark && (!id||value.attrs.id===id)) ranges.push({ node,mark:value,from:pos,to:pos+node.nodeSize });
  });
  return ranges;
}

function revisions(editor) {
  const groups=new Map();
  for (const item of rangesFor(editor,'revision')) {
    const id=item.mark.attrs.id;
    const entry=groups.get(id) || { id,kind:item.mark.attrs.kind,author:item.mark.attrs.author,date:item.mark.attrs.date,from:item.from,to:item.to,text:'' };
    entry.to=item.to;
    entry.text+=item.node.textContent || (item.node.type.name==='image' ? item.node.attrs.alt || '图片' : item.node.attrs.value || '换行');
    groups.set(id,entry);
  }
  return Array.from(groups.values());
}

function inspection(editor, mode) {
  const problems=[];
  let previousHeading=0;
  editor.state.doc.descendants((node,pos) => {
    if (mode==='proof' && node.isTextblock) {
      if (/\b(\w+)\s+\1\b/i.test(node.textContent)) problems.push({ label:'检查重复的单词',pos:pos+1 });
      if (/ {2,}/.test(node.textContent)) problems.push({ label:'检查连续空格',pos:pos+1 });
    }
    if (mode==='accessibility' && node.type.name==='image' && !node.attrs.alt?.trim()) problems.push({ label:'为图片添加替换文字',pos });
    if (mode==='accessibility' && node.type.name==='heading') {
      if (node.attrs.level>previousHeading+1) problems.push({ label:`检查标题层级（${node.textContent}）`,pos:pos+1 });
      previousHeading=node.attrs.level;
    }
  });
  return problems;
}

const shortcutRows = [ ['新建文档','Ctrl+N'],['打开','Ctrl+O'],['保存','Ctrl+S'],['另存为','F12'],['打印','Ctrl+P'],['查找','Ctrl+F'],['替换','Ctrl+H'],['加粗','Ctrl+B'],['撤消','Ctrl+Z'],['插入分页符','Ctrl+Enter'],['搜索命令','Alt+Q'],['折叠功能区','Ctrl+F1'] ];
const shortcutTable = () => `<table class="dialog-count">${shortcutRows.map(([label,key])=>`<tr><td>${label}</td><td>${key}</td></tr>`).join('')}</table>`;

export function renderSidePane(app, root) {
  const { state,editor }=app;
  const noteTable = kind => selectableNotes(state,kind).map(note => `<article class="side-card${note.id===state.comment?' selected':''}">
    <strong>${h(note.kind==='comment' ? note.author || '作者' : `${note.kind==='footnote'?'脚注':'尾注'} ${note.label}`)}</strong>
    ${note.resolved?'<small> · 已解决</small>':''}<p>${h(note.text)}</p><div>${button('转到','goNote',note.id)}${button('编辑','editNote',note.id)}${note.kind==='comment'?button(note.resolved?'重新打开':'解决','resolveNote',note.id):''}${button('删除','removeNote',note.id)}</div></article>`).join('');
  const panes = {
    comments: () => ['批注',button('新建批注','newComment',null,'MessageSquarePlus')+(noteTable('comment')||'<p>此文档暂无批注。</p>')],
    notes: () => ['脚注和尾注',button('插入脚注','footnote',null,'FilePlus2')+(noteTable('footnote')||'<p>此文档暂无脚注或尾注。</p>')],
    styles: () => ['样式',[['normal','正文'],['compact','无间隔'],['h1','标题 1'],['h2','标题 2'],['h3','标题 3'],['title','标题'],['subtitle','副标题'],['quote','引用']].map(([key,label])=>`<div class="side-card">${button(label,'style',key,'Type')}</div>`).join('')],
    clipboard: () => ['剪贴板',`<div class="side-card">${button('粘贴','clipboard','paste','Clipboard')}${button('只保留文本','pasteText',null,'ClipboardType')}</div>`],
    revisions: () => ['审阅窗格',revisions(editor).map(item=>`<article class="side-card"><strong>${item.kind==='insert'?'插入':'删除'}</strong>${item.author?`<small> · ${h(item.author)}</small>`:''}<p>${h(item.text)}</p>${button('转到','navigateTo',item.from)}${button('接受','applySelectedRevision',`keep,${item.id}`)}${button('拒绝','applySelectedRevision',`discard,${item.id}`)}</article>`).join('')||'<p>此文档暂无修订。</p>'],
    objects: () => ['选择窗格',objectPane(app)],
    proof: () => ['编辑器',inspection(editor,'proof').map(item=>`<div class="side-card">${button(item.label,'navigateTo',item.pos,'PenLine')}</div>`).join('')||'<p>已检查重复单词和连续空格。</p>'],
    accessibility: () => ['辅助功能',inspection(editor,'accessibility').map(item=>`<div class="side-card">${button(item.label,'navigateTo',item.pos,'Accessibility')}</div>`).join('')||'<p>标题层级和图片替换文字检查完成。</p>'],
    sources: () => ['管理源',button('添加新源','citation',null,'BookPlus')+state.sources.map((item,index)=>`<div class="side-card"><strong>${h(item.title)}</strong><p>${h(item.author)} ${h(item.year)}</p>${button('插入引文','citeSource',index)}${button('删除','deleteSource',index)}</div>`).join('')],
    help: () => ['Word 帮助',shortcutTable()],
    developer: () => ['开发工具',`<div class="side-card">${button('文本控件','textBox',null,'TextCursorInput')}${button('插入合并域','insertNamedField',null,'CodeXml')}${button('限制编辑','restrict',null,'LockKeyhole')}</div>`],
  };
  if (!panes[state.side]) { root.innerHTML=''; return; }
  const [title,body]=panes[state.side]();
  root.innerHTML=headingMarkup(title,body);
  if (state.side==='objects') bindObjectPane(app,root);
  else root.onclick=root.ondblclick=root.onkeydown=null;
  paintIcons(root);
}

export function createActions(app) {
  const { state,desktop,notify }=app;
  const ed=()=>app.editor;
  const change = (method,...args) => app.isEditable() && ed()?.chain().focus()[method](...args).run();
  const insert = content => change('insertContent',content);
  const insertText = (text,marks) => text ? insert(textNode(text,marks)) : false;
  const applyParagraph = attrs => {
    if (!app.isEditable()) return;
    ed().chain().focus().updateAttributes('paragraph',attrs).updateAttributes('heading',attrs).run();
  };
  const activeImage = () => ed().getAttributes('image');
  const selectContent = (from,to) => ed().chain().setTextSelection({ from,to }).focus().scrollIntoView().run();
  const wrapSize = value => clamp(Number(value)||10.5,1,300);
  const getBookmarks = () => {
    const items=[];
    ed().state.doc.descendants((node,pos)=>{ if(node.type.name==='bookmark' && node.attrs.edge!=='end') items.push({ name:node.attrs.name,pos }); });
    return items;
  };
  let formatCopy;
  let clipboardMode=false;

  async function newNote(kind) {
    if (!app.isEditable()) return;
    const { from,to,$from }=ed().state.selection;
    const title = kind==='comment'?'新建批注':kind==='footnote'?'插入脚注':'插入尾注';
    const text=await prompt(title,'内容','',{ type:'textarea',required:true });
    if (!text?.trim()) return;
    const entry={ id:crypto.randomUUID(),kind,text:text.trim(),author:state.prefs.author||'作者',date:new Date().toISOString(),resolved:false };
    if (kind==='comment') {
      const start=from===to && $from.parent.isTextblock ? $from.start() : from;
      const end=from===to && $from.parent.isTextblock ? $from.end() : to;
      if (end>start) ed().view.dispatch(ed().state.tr.addMark(start,end,ed().schema.marks.commentAnchor.create({ id:entry.id })));
    } else {
      entry.label=String(state.document.notes.filter(note=>note.kind===kind).length+1);
      insert({ type:'footnote',attrs:{ id:entry.id,label:entry.label } });
    }
    state.document.notes.push(entry);
    state.comment=entry.id;
    app.markDirty();
    app.openPane(kind==='comment'?'comments':'notes');
  }

  function goNote(id) {
    const note=state.document.notes.find(note=>note.id===id);
    if (!note) return;
    state.comment=id;
    if (note.kind==='comment') {
      const list=rangesFor(ed(),'commentAnchor',id);
      if (list.length) selectContent(list[0].from,list.at(-1).to);
    } else ed().state.doc.descendants((node,pos)=>{ if(node.type.name==='footnote'&&node.attrs.id===id) app.jump(pos); });
    app.updatePane();
  }

  function removeNote(id = state.comment) {
    if (!app.isEditable()) return;
    const note=state.document.notes.find(item=>item.id===id);
    if (!note) { notify('请选择需要删除的批注。'); return; }
    const tx=ed().state.tr.setMeta('skipRevision',true);
    const marks=rangesFor(ed(),'commentAnchor',id);
    for (const item of marks) tx.removeMark(item.from,item.to,item.mark);
    const refs=[];
    ed().state.doc.descendants((node,pos)=>{ if(node.type.name==='footnote'&&node.attrs.id===id) refs.push([pos,pos+node.nodeSize]); });
    for (const [from,to] of refs.reverse()) tx.delete(from,to);
    if (tx.docChanged) ed().view.dispatch(tx);
    state.document.notes=state.document.notes.filter(item=>item.id!==id);
    state.comment='';
    app.markDirty(); app.updatePane();
  }

  function navigateNotes(direction, kind='comment') {
    const notes=selectableNotes(state,kind);
    if (!notes.length) return;
    const current=notes.findIndex(note=>note.id===state.comment);
    const next=notes[(Math.max(-1,current)+Number(direction)+notes.length)%notes.length];
    app.openPane(kind==='comment'?'comments':'notes');
    goNote(next.id);
  }

  function applyColor(key,value) {
    const remembers=key==='fontColor'||key==='highlight';
    if (value==='recent'&&remembers) value=state.ribbonColors?.[key]||(key==='fontColor'?'#ff0000':'#ffff00');
    if (value!=='none'&&!colorIsValid(value)) return;
    if (remembers && value!=='none') (state.ribbonColors??={})[key]=value;
    if (key==='fontColor') change(value==='none'?'unsetColor':'setColor',value);
    if (key==='highlight') value==='none'?change('unsetHighlight'):change('setHighlight',{color:value});
    if (key==='shade') applyParagraph({ shade:value==='none'?null:value });
    if (key==='pageColor') app.setLayout({ color:value==='none'?'#ffffff':value });
  }

  function paragraphValue(value) {
    const [key,raw]=value.split(',');
    if (!['lineHeight','indentLeft','indentRight','firstLine','spaceBefore','spaceAfter','direction'].includes(key)) return;
    applyParagraph({ [key]:key==='direction'?raw:Number(raw),...(key==='lineHeight'?{lineSpacingPoints:null,lineSpacingRule:null}:{}) });
  }

  function layoutValue(value) {
    const separator=value.indexOf(',');
    const key=value.slice(0,separator), raw=value.slice(separator+1);
    if (key==='columns') return app.setLayout(columnPreset(app.currentLayout?.()??state.document.layout,raw));
    app.setLayout({ [key]:['lineNumbers','hyphens'].includes(key)?raw==='true':raw });
  }

  function formatStyle(value) {
    if (!app.isEditable()) return;
    if (/^h[1-6]$/.test(value)) {
      ed().chain().focus().setHeading({level:Number(value.slice(1))}).updateAttributes('heading',{ paragraphStyle:null,wordStyleId:null,wordOutlineLevel:null }).run();
    } else {
      ed().chain().focus().setParagraph().updateAttributes('paragraph',{ paragraphStyle:['normal','compact'].includes(value)?null:value, spaceAfter:value==='compact'?0:null, lineHeight:value==='compact'?1:null,wordStyleId:null,wordOutlineLevel:null,lineSpacingPoints:null,lineSpacingRule:null }).run();
    }
  }

  async function editStory(key) {
    const name=key==='header'?'页眉':'页脚';
    const value=await prompt(`编辑${name}`,`${name}文本`,state.document.layout[key],{ type:'textarea' });
    if(value!=null) app.setLayout({ [key]:value });
  }

  async function fontDialog() {
    const editor=ed();
    const attrs=editor.getAttributes('textStyle');
    const activeFont=wordSelectionFont(editor);
    const effects=['bold','italic','underline','strike','subscript','superscript'];
    const active=Object.fromEntries(effects.map(mark=>[mark,editor.isActive(mark)]));
    const picked=await showFontDialog({...attrs,...activeFont,...active,font:activeFont.fontFamily==='DengXian'?fonts[0]:activeFont.fontFamily||fonts[0],letterSpacing:attrs.letterSpacing??0,sample:selectedText(editor)},fonts);
    if (!picked || !app.isEditable() || ed()!==editor) return;
    const chain=editor.chain().focus().setFontFamily(fontName(picked.font)).setFontSize(`${wrapSize(picked.size)}pt`);
    for (const mark of effects) {
      if (picked[mark]) chain.setMark(mark);
      else chain.unsetMark(mark);
    }
    if (picked.color) chain.setColor(picked.color);
    else chain.unsetColor();
    if (picked.letterSpacing!==undefined) chain.setMark('textStyle',{letterSpacing:picked.letterSpacing||null});
    chain.run();
  }

  async function paragraphDialog() {
    const attrs=selectionAttrs(ed());
    const values=await showParagraphDialog({...attrs,textDirection:attrs.direction||'ltr',widowControl:attrs.widowControl??true});
    if (!values) return;
    const { textDirection,...format }=values;
    applyParagraph({...format,direction:textDirection});
  }

  async function pageSetup(tab) {
    const layout=state.document.layout;
    const values=await showPageSetupDialog(app.currentLayout?.() ?? layout,{
      selectedTab:tab==='pageLayout'?tab:'margins', selectedScope:(app.sectionCount?.()||1)>1?'section':'document',
    });
    if (!values) return;
    const {top,right,bottom,left,setDefault,applyTo,...format}=values;
    const patch={...format,margins:{ top:top*10,right:right*10,bottom:bottom*10,left:left*10 }};
    app.setLayout({...patch,applyTo});
    if (setDefault) {
      state.defaultLayout={...state.defaultLayout,...patch};
      app.persistPreferences();
    }
  }

  async function pageBorder() {
    const result=await showPageBorderDialog(app.currentLayout?.()??state.document.layout);
    if (result) app.setLayout(result);
  }

  function lineNumberMode(mode) {
    const layout=app.currentLayout?.()??state.document.layout;
    const lineNumbering=lineNumberSettings(layout);
    app.setLayout({lineNumbers:mode!=='none',lineNumbering:mode==='none'?lineNumbering:{...lineNumbering,restart:mode}});
  }

  async function addPicture() {
    if (!app.isEditable()) return;
    const file=await desktop.image();
    if (!file) return;
    const next=await decodeImage(file);
    if (ed().isActive('image')) change('updateAttributes','image',next);
    else insert({ type:'image',attrs:next });
  }

  async function setLink(kind='link') {
    if (!app.isEditable()) return;
    const editor=ed();
    let url,label;
    if (kind==='cross') {
      const targets=getBookmarks();
      if (!targets.length) { notify('请先在目标位置插入书签。'); return; }
      const data=await dialog('交叉引用',field('引用书签','bookmark',targets[0].name,{ options:targets.map(item=>item.name) })+
        field('显示文字','label',selectedText(editor)));
      if (!data) return;
      url=`#${data.bookmark}`; label=data.label||data.bookmark;
    } else {
      const data=await dialog('插入超链接',field('要显示的文字','label',selectedText(editor))+field('地址','url',editor.getAttributes('link').href||'',{required:true}));
      if (!data) return;
      url=data.url.trim(); label=data.label;
      if (!url.includes(':')&&!url.startsWith('#')) url=`https://${url}`;
    }
    if (!/^(https?:\/\/|mailto:|#[\p{L}_\d-])/iu.test(url)) { notify('请输入 HTTPS、HTTP、邮件地址或书签。'); return; }
    if (label && label!==selectedText(editor) || editor.state.selection.empty) insertText(label||url,[{type:'link',attrs:{href:url}}]);
    else change('setLink',{href:url});
  }

  async function makeBookmark() {
    const name=await prompt('书签','书签名','',{required:true});
    if (!name) return;
    const identifier=name.trim().replace(/[^\p{L}\p{N}_-]/gu,'_').slice(0,40);
    if (!identifier || getBookmarks().some(item=>item.name===identifier)) { notify('请输入新的书签名。'); return; }
    const position=ed().state.selection.from;
    change('insertContentAt',position,{type:'bookmark',attrs:{name:identifier}});
  }

  async function addCitation() {
    const entry=await dialog('创建源',field('作者','author','',{required:true})+field('标题','title','',{required:true})+field('年份','year','')+field('出版社','publisher',''));
    if (!entry || !entry.author.trim() || !entry.title.trim()) return;
    state.sources.push(entry);
    app.persistPreferences(); app.updatePane();
    citeSource(state.sources.length-1);
  }

  function citeSource(index) {
    const source=state.sources[Number(index)];
    if (!source) return;
    insertText(state.citationStyle==='GB/T 7714' ? `[${Number(index)+1}]` : state.citationStyle==='MLA' ? `(${source.author})` : `(${source.author}${source.year?`, ${source.year}`:''})`);
  }

  function bibliography() {
    if (!state.sources.length) { notify('请先添加引文来源。'); return; }
    insert([heading('参考文献'),...state.sources.map((item,index)=>paragraph(state.citationStyle==='GB/T 7714' ? `[${index+1}] ${item.author}. ${item.title}. ${item.publisher}${item.year?`, ${item.year}`:''}.` : `${item.author}${item.year?` (${item.year})`:''}. ${item.title}. ${item.publisher}`.trim()))]);
  }

  function setRecipients(input) {
    if (state.merge.preview) togglePreview();
    Object.assign(state.merge,recipients(input));
    app.syncRibbon();
    notify(`已加载 ${state.merge.records.length} 位收件人。`);
  }

  function togglePreview() {
    const merge=state.merge;
    if (!merge.records.length) return;
    if (!merge.preview) merge.original=ed().getJSON();
    const restore=merge.preview;
    merge.preview=true;
    try { ed().commands.setContent(restore?merge.original:mergeRecord(merge.original,merge.records[merge.index],merge.index),{emitUpdate:false,errorOnInvalidContent:true}); }
    finally { merge.preview=!restore; }
    ed().setEditable(app.isEditable());
    app.renderShell();
  }

  function navigateRecipients(value) {
    const merge=state.merge;
    if(!merge.records.length) return;
    const index=value==='first'?0:value==='last'?merge.records.length-1:value.startsWith('index:')?Number(value.slice(6)):merge.index+Number(value);
    merge.index=clamp(index||0,0,merge.records.length-1);
    if(merge.preview) ed().commands.setContent(mergeRecord(merge.original,merge.records[merge.index],merge.index),{emitUpdate:false});
    app.renderShell();
  }

  async function outputMerge(asFile) {
    if (!state.merge.records.length) return;
    const data=await dialog('合并到新文档',field('从第几条记录','from',1,numberInput(1,state.merge.records.length))+field('到第几条记录','to',state.merge.records.length,numberInput(1,state.merge.records.length)));
    if (!data) return;
    const range=state.merge.records.slice(Number(data.from)-1,Number(data.to));
    if (!range.length) { notify('请选择有效的合并记录范围。'); return; }
    const content=state.merge.preview?state.merge.original:ed().getJSON();
    const merged=mergeDocuments({...state.document,content},range);
    if (asFile) await app.fileTask(()=>app.saveDocument({ force:true,title:merged.title,content:merged.content,source:merged,update:false }));
    else await app.openNewDocument(merged);
  }

  async function makeComparison() {
    await app.fileTask(async()=>{
      const file=await desktop.open();
      if (!file) return;
      const before=ed().getText();
      const other=/\.doc[xm]$/i.test(file.name)?readDocx(file.bytes,file.name):makeDocument(file.name,lines(decodeText(file.bytes)).map(value=>paragraph(value)));
      const after=ed().schema.nodeFromJSON(other.content).textBetween(0,ed().schema.nodeFromJSON(other.content).content.size,'\n');
      if (before===after) { notify('两份文档的正文文本一致。'); return; }
      const a=lines(before), b=lines(after);
      let first=0, tail=0;
      while (first<Math.min(a.length,b.length)&&a[first]===b[first]) first++;
      while (tail<Math.min(a.length,b.length)-first&&a[a.length-1-tail]===b[b.length-1-tail]) tail++;
      const changed=(items,kind)=>items.filter(Boolean).map(text=>({ type:'paragraph',content:[textNode(text,[{ type:'revision',attrs:{ id:crypto.randomUUID(),kind } }])] }));
      const output=[...a.slice(0,first).map(text=>paragraph(text)),...changed(a.slice(first,a.length-tail),'delete'),...changed(b.slice(first,b.length-tail),'insert'),...a.slice(a.length-tail).map(text=>paragraph(text))];
      const document=makeDocument('比较结果',output,state.document.layout);
      await app.openNewDocument({...document,dirty:true},{pane:'revisions'});
    });
  }

  function selectRevision(direction) {
    const list=revisions(ed());
    if (!list.length) return;
    const offset=ed().state.selection.from;
    const item=Number(direction)<0 ? list.findLast(entry=>entry.from<offset)||list.at(-1) : list.find(entry=>entry.from>offset)||list[0];
    selectContent(item.from,item.to);
    app.openPane('revisions');
  }

  function revise(value, currentOnly) {
    if (!app.isEditable()) return;
    const [method,wanted,after]=value.split(',');
    const selected=currentOnly ? revisions(ed()).find(item=>item.id===wanted || (!wanted&&ed().state.selection.from>=item.from&&ed().state.selection.from<=item.to)) : null;
    if (currentOnly&&!selected) { notify('请先选择一处修订。'); return; }
    const affected=applyRevisions(ed(),method==='keep',selected?.id);
    if (!affected) notify('此文档暂无修订。');
    if (after==='stop') { state.tracking=false; app.renderShell(); }
    if (affected && after==='next') selectRevision(1);
    app.updatePane();
  }

  const tables = tableActions(app);
  return {
    ...tables,
    ...pictureActions(app),
    ...fieldActions(app),
    ...objectActions(app),
    ...smartArtActions(app),
    mark: value => { if (['bold','italic','underline','strike','subscript','superscript'].includes(value)) change('toggleMark',value); },
    align: value => change('setTextAlign',value), bulletList: () => change('toggleBulletList'), orderedList: () => change('toggleOrderedList'),
    listDepth: value => change(value==='sink'?'sinkListItem':'liftListItem','listItem'),
    setFont: value => change('setFontFamily',fontName(value)), setFontSize: value => change('setFontSize',`${wrapSize(value)}pt`),
    growFont: () => change('setFontSize',`${wrapSize(parseFloat(ed().getAttributes('textStyle').fontSize||10.5)+1)}pt`),
    shrinkFont: () => change('setFontSize',`${wrapSize(parseFloat(ed().getAttributes('textStyle').fontSize||10.5)-1)}pt`),
    clearFormat: () => { if (app.isEditable()) ed().chain().focus().unsetAllMarks().clearNodes().run(); },
    formatPainter: () => {
      if (!app.isEditable()) return;
      if (!formatCopy) {
        formatCopy={ marks:ed().state.selection.$from.marks().filter(mark=>!['commentAnchor','revision','link'].includes(mark.type.name)),attrs:selectionAttrs(ed()) };
        notify('已复制格式。选中目标文字后再次点击格式刷。');
      } else {
        const chain=ed().chain().focus().unsetAllMarks();
        for (const mark of formatCopy.marks) chain.setMark(mark.type,mark.attrs);
        chain.run(); applyParagraph(formatCopy.attrs); formatCopy=null;
      }
    },
    clipboardPane: () => { clipboardMode=!clipboardMode; app.openPane(clipboardMode?'clipboard':''); },
    fontDialog, paragraphDialog, pageSetup, lineNumberMode,
    columnsDialog:async()=>{
      const result=await showColumnsDialog(app.currentLayout?.()??state.document.layout,app.sectionCount?.()||1);
      if (result) app.setLayout(result);
    },
    suppressLineNumbers:()=>applyParagraph({suppressLineNumbers:!selectionAttrs(ed()).suppressLineNumbers}),
    style:formatStyle, stylesPane:()=>app.openPane('styles'),
    fontColor:value=>applyColor('fontColor',value), highlight:value=>applyColor('highlight',value), shade:value=>applyColor('shade',value), pageColor:value=>applyColor('pageColor',value),
    customColor: async key => { const value=await prompt('其他颜色','颜色',key==='pageColor'?state.document.layout.color:'#4472c4',{type:'color'}); if(value)applyColor(key,value); },
    shadeText: () => change('setBackgroundColor','#e7e6e6'),
    characterBorder: () => change('toggleMark','characterBorder'),
    letterCase: method => {
      const text=selectedText(ed());
      const map={ lower:text.toLocaleLowerCase(),upper:text.toLocaleUpperCase(),title:text.toLocaleLowerCase().replace(/\b\p{L}/gu,c=>c.toUpperCase()),sentence:text.replace(/(^|[.!?。！？]\s*)\p{L}/gu,c=>c.toUpperCase()),toggle:[...text].map(c=>c===c.toUpperCase()?c.toLowerCase():c.toUpperCase()).join('') };
      if(text&&map[method]!=null) insertText(map[method]);
    },
    ruby: async () => {
      const result=await dialog('拼音指南',field('基准文字','text',selectedText(ed()),{ required:true })+field('拼音文字','reading','',{required:true}));
      if(result) insertText(`${result.text}（${result.reading}）`);
    },
    enclose: async () => { const text=await prompt('带圈字符','字符',selectedText(ed())||'1'); if(text) insertText(/^([1-9]|1[0-9]|20)$/.test(text)?String.fromCharCode(0x245f+Number(text)):`（${text}）`); },
    paragraphValue, layoutValue,
    indent: amount => applyParagraph({ indentLeft:clamp((selectionAttrs(ed()).indentLeft||0)+Number(amount),0,300) }),
    firstLine: () => applyParagraph({ firstLine:selectionAttrs(ed()).firstLine?0:21 }),
    sort: () => {
      const text=selectedText(ed());
      if(!text.includes('\n')) { notify('请选择至少两个段落进行排序。'); return; }
      insert(lines(text).sort(new Intl.Collator('zh-CN',{numeric:true}).compare).map(value=>paragraph(value)));
    },
    pageBreak: kind => insert([{ type:'pageBreak',attrs:{kind:kind||'page'} },paragraph()]),
    blankPage: () => insert([{type:'pageBreak'},paragraph(),{type:'pageBreak'},paragraph()]),
    hardBreak: () => change('setHardBreak'), horizontal: () => change('setHorizontalRule'),
    cover: key => change('insertContentAt',0,[paragraph(key==='title'?state.document.title:'',{paragraphStyle:'title',textAlign:'center'}),paragraph('',{textAlign:'center'}),{type:'pageBreak'}]),
    insertGrid: arg => { const [rows,cols]=arg.split(',').map(Number); change('insertTable',{rows,cols,withHeaderRow:false}); },
    quickTable: () => change('insertTable',{rows:4,cols:3,withHeaderRow:true}),
    tableOp: operation => {
      if (operation==='splitCell') return tables.tableSplitCells();
      if (['addRowBefore','addRowAfter','addColumnBefore','addColumnAfter','deleteColumn','deleteRow','deleteTable','mergeCells','toggleHeaderRow'].includes(operation)) change(operation);
    },
    picture:addPicture, openObject:addPicture, screenImage:()=>{notify('可先用系统截图工具截图，再在文档中粘贴图片。');},
    shape: index=>insert({type:'image',attrs:shape(Number(index))}),
    chart: async () => {
      const values=await dialog('插入图表',field('标题','title','柱形图')+field('数据（名称,数值）','data','一月,12\n二月,18\n三月,14',{type:'textarea',required:true}));
      if(!values)return;
      const items=parseCsv(values.data).map(([label,value])=>[label,Number(value)]).filter(([label,value])=>label&&Number.isFinite(value)).slice(0,12);
      if(!items.length){notify('请为图表输入至少一组有效数值。');return;}
      insert({type:'image',attrs:blockChart(values.title||'柱形图',items)});
    },
    modelInfo: () => dialog('插入 3D 模型','<p>可在文档中插入模型的 PNG 或 JPG 视图。</p>',{accept:'选择图片',cancel:'关闭'}).then(value=>value&&addPicture()),
    imageAlt: async () => { const value=await prompt('替换文字','描述',activeImage().alt||''); if(value!=null)change('updateAttributes','image',{alt:value}); },
    link: () => setLink(), videoLink: () => setLink(), crossReference: () => setLink('cross'), bookmark: makeBookmark,
    header:()=>editStory('header'), footer:()=>editStory('footer'), setStory:key=>app.setLayout({[key]:''}), pageNumber:key=>app.setLayout({pageNumber:key==='none'?'':key}),
    artWord: async value => { const text=await prompt('编辑艺术字文字','文字',''); if(text)insertText(text,[{type:'textStyle',attrs:{fontSize:'28pt',color:value}},{type:'bold'}]); },
    insertTitle:()=>insertText(state.document.title), dropCap:()=>applyParagraph({paragraphStyle:'dropcap'}),
    signature: async () => { const text=await prompt('签名设置','建议的签名人',''); if(text)insert([paragraph('____________________________'),paragraph(text,{paragraphStyle:'caption'})]); },
    insertText, moreSymbol:async()=>{ const value=await prompt('符号','字符','');if(value)insertText(value); },
    marginPreset:key=>app.setLayout({margins:marginPresets[key]}), defaultStyle:()=>{ state.defaultLayout={...state.document.layout,header:'',footer:'',watermark:'',pageNumber:''}; app.persistPreferences(); notify('当前版式已设为新文档的默认值。'); },
    pageBorder,
    watermark:async()=>{const value=await prompt('印刷水印','文字',state.document.layout.watermark);if(value!=null)app.setLayout({watermark:value});},
    insertToc:()=>insert([{type:'tableOfContents'},paragraph()]),
    updateToc:async()=>{
      if (!app.isEditable()) return;
      const editor=ed();
      const groups=directoryRanges(editor.state.doc);
      if (groups.length) {
        const update=await choice('更新目录','请选择要更新的内容',[['pages','只更新页码'],['entire','更新整个目录']],'pages');
        if (!update || ed()!==editor || !app.isEditable()) return;
        refreshDirectory(editor,directoryRanges(editor.state.doc),getHeadings(editor.state.doc,9),position=>state.document.dirty?app.pageAt(position):null,update==='entire');
      }
      notify(`目录已更新，共 ${getHeadings(editor.state.doc,3).length} 个标题。`);
    },
    removeToc:()=>{
      if(!app.isEditable())return;
      const tx=ed().state.tr, positions=[];
      ed().state.doc.descendants((node,pos)=>{if(node.type.name==='tableOfContents' || node.attrs.wordToc)positions.push([pos,pos+node.nodeSize]);});
      for(const [from,to] of positions.reverse())tx.delete(from,to);
      if(tx.docChanged)ed().view.dispatch(tx);
    },
    newComment:()=>newNote('comment'), footnote:()=>newNote('footnote'), endnote:()=>newNote('endnote'), notes:()=>app.openPane('notes'),
    nextNote:()=>navigateNotes(1,'footnote'), comments:()=>app.openPane(state.side==='comments'?'':'comments'), deleteComment:()=>removeNote(), commentNavigate:navigateNotes,
    goNote, removeNote,
    editNote:async id=>{
      const note=state.document.notes.find(item=>item.id===id);
      if(!note||!app.isEditable())return;
      const value=await prompt('编辑备注','内容',note.text,{type:'textarea',required:true});
      if(value?.trim()){note.text=value; app.markDirty(); app.updatePane();}
    },
    resolveNote:id=>{const note=state.document.notes.find(item=>item.id===id);if(note&&app.isEditable()){note.resolved=!note.resolved;app.markDirty();app.updatePane();}},
    citation:addCitation, sources:()=>app.openPane('sources'), citeSource,bibliography,
    deleteSource:index=>{state.sources.splice(Number(index),1);app.persistPreferences();app.updatePane();},
    tableIndex:()=>{
      const titles=[];
      ed().state.doc.descendants(node=>{if(node.attrs.paragraphStyle==='caption'&&shownText(node))titles.push(shownText(node));});
      if(titles.length)insert([heading('题注目录'),...titles.map(text=>paragraph(text))]);else notify('请先插入题注。');
    },
    insertIndex:()=>{const names=getBookmarks().map(item=>item.name).sort();if(names.length)insert([heading('索引'),...names.map(name=>({type:'paragraph',content:[textNode(name,[{type:'link',attrs:{href:`#${name}`}}])]}))]);else notify('请先标记索引条目。');},
    mergeType:arg=>{state.merge.kind=arg;notify(`已将邮件合并类型设为${arg}。`);},
    loadRecipients:async()=>{const bytes=await desktop.csv();if(bytes)setRecipients(decodeText(bytes));},
    newRecipients:async()=>{const value=await prompt('新建收件人列表','CSV 数据','姓名,地址\n张三,北京市',{type:'textarea'});if(value)setRecipients(value);},
    recipients:()=>dialog('邮件合并收件人',`<table class="dialog-count"><tr>${state.merge.headers.map(name=>`<th>${h(name)}</th>`).join('')}</tr>${state.merge.records.slice(0,500).map(record=>`<tr>${state.merge.headers.map(name=>`<td>${h(record[name])}</td>`).join('')}</tr>`).join('')}</table>`,{accept:null,cancel:'关闭'}),
    insertField:name=>insert({type:'mergeField',attrs:{name}}),
    insertNamedField:async()=>{const name=await prompt('插入合并域','字段名','',{required:true});if(name)insert({type:'mergeField',attrs:{name}});},
    recordNumber:()=>insert({type:'mergeField',attrs:{name:'记录编号'}}), highlightFields:()=>{state.merge.highlighted=!state.merge.highlighted;app.renderShell();},
    addressBlock:()=>{const key=state.merge.headers.find(name=>/地址|address/i.test(name))||state.merge.headers.at(-1);if(key)insert({type:'mergeField',attrs:{name:key}});},
    greeting:()=>{const key=state.merge.headers.find(name=>/姓名|name/i.test(name))||state.merge.headers[0];if(key)insert([textNode('您好，'),{type:'mergeField',attrs:{name:key}},textNode('！')]);},
    mergePreview:togglePreview, mergeNavigate:navigateRecipients,
    checkMerge:()=>{
      const invalid=new Set();
      const document=state.merge.preview?ed().schema.nodeFromJSON(state.merge.original):ed().state.doc;
      document.descendants(node=>{if(node.type.name==='mergeField'&&node.attrs.name!=='记录编号'&&!state.merge.headers.includes(node.attrs.name))invalid.add(node.attrs.name);});
      notify(invalid.size?`数据源中找不到这些合并域：${[...invalid].join('、')}。`:'合并域检查完成。');
    },
    finishMerge:()=>outputMerge(false), saveMerge:()=>outputMerge(true),
    envelope:async()=>{const text=await prompt('信封','收件人地址','',{type:'textarea'});if(text)insert(lines(text).map(value=>paragraph(value,{textAlign:'center'})));},
    labels:async()=>{const value=await prompt('标签','每张标签的文字','');if(value)insert({type:'table',content:Array.from({length:6},()=>({type:'tableRow',content:Array.from({length:3},()=>({type:'tableCell',content:[paragraph(value)]}))}))});},
    tracking:()=>{state.tracking=!state.tracking;app.renderShell();},
    startReview:()=>{state.tracking=true;app.setMode('print');}, reviewView:value=>{state.review=value;app.renderShell();},
    revisions:()=>app.openPane('revisions'), revisionNavigate:selectRevision, applyRevisions:value=>revise(value,false), applySelectedRevision:value=>revise(value,true), compare:makeComparison,
    restrict:()=>{state.restricted=!state.restricted;ed().setEditable(app.isEditable());app.renderShell();notify(state.restricted?'已限制编辑。':'已允许编辑。');},
    proof:()=>app.openPane('proof'), accessibility:()=>app.openPane('accessibility'),
    language:async()=>{const value=await choice('语言','校对语言',Object.entries(languageLabels),state.prefs.language); if(value)app.setPreference('language',value);},
    readAloud:()=>{
      if(!window.speechSynthesis){notify('系统语音服务当前不可用。');return;}
      if(speechSynthesis.speaking){speechSynthesis.cancel();return;}
      const text=selectedText(ed())||ed().getText();if(!text.trim())return;
      const utterance=new SpeechSynthesisUtterance(text);utterance.lang=state.prefs.language;speechSynthesis.speak(utterance);
    },
    dictate:()=>dialog('听写','<p>将光标放在正文中，按 Windows 徽标键 + H 开始系统语音输入。</p>',{accept:null,cancel:'关闭'}),
    translate:async()=>{
      const text=selectedText(ed()).trim();
      if(!text){notify('请先选择要翻译的文字。');return;}
      const result=await choice('翻译','在浏览器中翻译所选文字',[['en','英语'],['zh-Hans','简体中文'],['ja','日语']],'en');
      if(result)await desktop.openLink(`https://www.bing.com/translator?from=auto&to=${result}&text=${encodeURIComponent(text)}`);
    },
    thesaurus:async()=>{
      const text=await prompt('同义词库','要在浏览器中查找的词语',selectedText(ed()));
      if(text?.trim())await desktop.openLink(`https://www.bing.com/search?q=${encodeURIComponent(`${text} 同义词`)}`);
    },
    help:()=>state.open?app.openPane('help'):dialog('Word 帮助',shortcutTable(),{accept:null,cancel:'关闭'}),
    about:()=>dialog('关于 Word',`<p><strong>Word Electron</strong></p><p>版本 ${version}</p><p>支持 Word 文档（DOCX）、本机编辑和 PDF 输出。</p>`,{accept:null,cancel:'关闭'}),
  };
}

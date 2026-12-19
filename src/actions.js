import { applyRevisions, getHeadings } from './editor.js';
/** @brief 关于页面直接读取构建所用的产品名称及版本。 */
import { productName, version } from '../package.json';
import { checkbox, choice, dialog, field, prompt, showFontDialog, showHyphenationDialog, showPageBorderDialog, showPageSetupDialog,
  showParagraphDialog, showSectionTextDirectionDialog } from './dialogs.js';
import { columnPreset, showColumnsDialog } from './column-dialog.js';
import { decodeImage, shape } from './graphics.js';
import { bulletPresets, multilevelPresets, numberingPresets } from './list-presets.js';
import pictureBullet from './office-picture-bullet.gif?inline';
import { fieldName, mergedCharacterText } from './word-fields.js';
import { wordEquationActions } from './word-equation-tools.js';
import { wordInkActions } from './word-ink-tools.js';
import { wordContentControlActions } from './word-content-control-tools.js';
import { decodeText, mergeDocuments, mergeRecord, parseCsv, recipients, recipientsFromRows } from './merge.js';
import { clamp, colorIsValid, escapeHtml as h, fontName, fonts, heading, languageLabels, lineNumberSettings, makeDocument, marginPresets, paragraph, textNode } from './model.js';
import { button, close, icon, paintIcons } from './ui.js';
import { showWordComparison, wordComparisonFragment, wordComparisonSources } from './word-comparison-dialog.js';
import { comparisonLabels } from './word-comparison-state.js';
import { wordReferenceChanges,wordReferenceSummary,wordReviewNotes } from './word-reference-comparison.js';
import { directoryRanges, refreshDirectory, wordDirectorySettings } from './word-toc.js';
import { wordSelectionFont } from './word-typography.js';
import { tableActions } from './table-tools.js';
import { pictureActions } from './picture-tools.js';
import { fieldActions, shownText } from './field-commands.js';
import { bindObjectPane, objectActions, objectPane } from './object-tools.js';
import { smartArtActions } from './smart-art-design.js';
import { fontSizePoints, ribbonFontSizes } from './font-picker.js';
import { wordUnderlineColor, wordUnderlineStyle } from './word-underline.js';
import { chartActions, chartFormatPane } from './chart-tools.js';
import { wordModelActions, wordModelFormatPane } from './word-model-tools.js';
import { resolveWordRangeAt } from './word-interaction.js';
import { selectedTextEffect } from './text-effect-gallery.js';
import { wordTextEffect } from './word-text-effects.js';
import { normalizeNoteSettings, noteFormats, notePositions, wordNoteLabel } from './word-notes.js';
import { referenceIndexActions } from './reference-index.js';
import { createQuickStyle, quickStyleChoices, quickStyleDefinition } from './word-quick-styles.js';
import { wordNormalFont } from './word-font-properties.js';
import { wordStyleChoices, wordStyleManagement } from './word-style-management.js';
import { showWordDirectoryDialog, showWordNoteSettings } from './word-reference-dialogs.js';
import { showWordAddressInsert, showWordAddressList, showWordAddressMapping, showWordMailRecipients, showWordMergeCondition, showWordMergeField,
  wordAddressMapping, wordAddressName } from './word-mail-dialogs.js';
import { wordMailCondition, wordMailRule } from './word-mail-rules.js';
import { mailWorksheets } from './ole-sheet-preview.js';
import { bibliographyStyle, citationTag, formattedBibliography, formattedCitation, normalizeBibliographySource } from './word-bibliography.js';
import { showWordBibliographyManager, showWordBibliographySource } from './word-bibliography-dialogs.js';
import { showWordReviewOptions } from './word-review-options.js';
import { buildRichHeaderFooterPatch } from './header-footer-story.js';

const numberInput = (min,max,step=1) => ({ type:'number',min,max,step });
const headingMarkup = (label, content) => `<div class="pane-heading">${label}${close('closePane')}</div>${content}`;
const lines = value => String(value).split(/\r\n|\n|\r/);
/** @brief 批注和脚注窗格遵循当前原始或最终显示方式。 */
const selectableNotes=(state,kind='comment')=>wordReviewNotes(state.document.notes,state.document.content?.attrs?.wordReferenceChanges,state.review)
  .filter(note=>kind==='comment'?note.kind==='comment':['footnote','endnote'].includes(note.kind));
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

/**
 * @brief 汇总行内修订和区块修订在同一次比较中的位置。
 * @param {object} editor 当前编辑器。
 * @returns {object[]} 按正文顺序排列的审阅项。
 */
function revisions(editor) {
  const groups=new Map();
  editor.state.doc.descendants((node,from)=>{
    /// 一个段落布局、表格或内联修订都可对应原始与新版本的多个节点。
    const block=node.attrs.wordBlockRevision;
    const mark=node.marks.find(mark=>mark.type.name==='revision');
    const revision=block||mark?.attrs;
    if (!revision) return;
    const entry=groups.get(revision.id)||{...revision,from,to:from+node.nodeSize,text:'',authors:new Set(),ranges:[]};
    entry.to=from+node.nodeSize;
    entry.ranges.push({from,to:entry.to});
    if (revision.author) entry.authors.add(revision.author);
    if (entry.text.length<400) entry.text+=node.textContent||node.attrs.alt||node.attrs.value||(node.type.name==='image'?'图片':'')||'换行';
    groups.set(revision.id,entry);
    if (block) return false;
  });
  for (const item of wordReferenceChanges(editor.state.doc.attrs.wordReferenceChanges)) {
    /// 成对脚注引用已有正文位置，复用它并补充片段内容。
    if (item.status) continue;
    const entry=groups.get(item.id)||{id:item.id,author:item.author,authors:new Set(),ranges:[],from:null,to:null};
    if (item.author) entry.authors.add(item.author);
    groups.set(item.id,{...entry,category:item.category,label:item.label,reference:item});
  }
  return Array.from(groups.values());
}

/**
 * @brief 选择当前显示设置允许显示的修订。
 * @param {object} state 当前文档界面状态。
 * @param {import('@tiptap/core').Editor} editor 当前编辑器。
 * @returns {object[]} 审阅窗格中的修订记录。
 */
function visibleRevisions(state,editor) {
  /// 按审阅者筛选修订，正文与窗格共用当前选项。
  return revisions(editor).filter(item=>(item.category==='format'?state.reviewFlags.format:state.reviewFlags.content)&&
    (!state.reviewAuthor||item.authors.has(state.reviewAuthor)));
}

/**
 * @brief 绘制一个普通或引用类修订卡片。
 * @param {object} item 审阅条目及可用来源。
 * @returns {string} 带独立操作的审阅卡片。
 */
function revisionCard(item) {
  /// 附属内容显示两侧实际文字，完整内容通过卡片中的预览打开。
  const value=item.reference;
  const heading=comparisonLabels[item.category]||(item.kind==='insert'?'插入':'删除');
  const details=value?`<div class="word-reference-preview"><del>${h(wordReferenceSummary(value.before).slice(0,280))}</del><ins>${h(wordReferenceSummary(value.after).slice(0,280))}</ins></div>`:'';
  const navigation=value?button('查看','inspectReferenceRevision',item.id):button('转到','navigateTo',item.from);
  return `<article class="side-card" data-comparison-category="${h(item.category||'text')}"><strong>${heading}</strong>
    ${item.authors.size?`<small> · ${h([...item.authors].join('、'))}</small>`:''}
    ${item.label||!value?`<p>${h(item.label||item.text)}</p>`:''}${details}${navigation}
    ${button('接受','applySelectedRevision',`keep,${item.id}`)}${button('拒绝','applySelectedRevision',`discard,${item.id}`)}</article>`;
}

/**
 * @brief 检查文档中的可访问性问题或可配置的文字问题。
 * @param {import('@tiptap/core').Editor} editor 当前编辑器。
 * @param {string} mode 检查类型。
 * @param {object} preferences 用户校对设置。
 * @returns {Array<object>} 可定位的问题列表。
 */
function inspection(editor, mode, preferences = {}) {
  const problems=[];
  let previousHeading=0;
  editor.state.doc.descendants((node,pos) => {
    if (mode==='proof' && node.isTextblock) {
      /// 根据校对选项报告连续重复的单词。
      if (preferences.repeatedWords !== false && /\b(\w+)\s+\1\b/i.test(node.textContent)) problems.push({ label:'检查重复的单词',pos:pos+1 });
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

const shortcutRows = [
  ['新建 / 打开 / 保存 / 另存为', 'Ctrl+N / Ctrl+O / Ctrl+S / F12'],
  ['打印预览 / 关闭文档 / 拆分窗口', 'Ctrl+P / Ctrl+W / Ctrl+Alt+S'],
  ['撤消 / 重做（重复上一步）', 'Ctrl+Z / Ctrl+Y 或 F4'],
  ['查找 / 替换 / 定位 / 返回编辑处', 'Ctrl+F / Ctrl+H / Ctrl+G(F5) / Shift+F5'],
  ['加粗 / 倾斜 / 下划线 / 双下划线', 'Ctrl+B / Ctrl+I / Ctrl+U / Ctrl+Shift+D'],
  ['下标 / 上标 / 字体设置', 'Ctrl+= / Ctrl+Shift++ / Ctrl+D'],
  ['字号 ±1 磅 / 字号按梯级缩放', 'Ctrl+]、[ / Ctrl+Shift+>、<'],
  ['切换大小写 / 清除字符格式', 'Shift+F3 / Ctrl+Space'],
  ['复制格式 / 粘贴格式（纯文本粘贴）', 'Ctrl+Shift+C / Ctrl+Shift+V'],
  ['左 / 居中 / 右 / 两端 / 分散对齐', 'Ctrl+L / E / R / J / Ctrl+Shift+J'],
  ['单倍 / 1.5 倍 / 2 倍行距 / 段前距', 'Ctrl+1 / Ctrl+5 / Ctrl+2 / Ctrl+0'],
  ['左缩进增减 / 悬挂缩进 / 清段落格式', 'Ctrl+M(Shift+M) / Ctrl+T / Ctrl+Q'],
  ['标题 1~3 / 正文 / 项目符号', 'Ctrl+Alt+1~3 / Ctrl+Shift+N / Ctrl+Shift+L'],
  ['上下移动段落 / 升降大纲层级', 'Alt+Shift+↑↓ / Alt+Shift+←→'],
  ['扩展选定模式（词→句→段→全文）', 'F8 / Shift+F8（Esc 退出）'],
  ['分页符 / 分栏符 / 公式 / 批注', 'Ctrl+Enter / Ctrl+Shift+Enter / Alt+= / Ctrl+Alt+M'],
  ['插入脚注 / 尾注 / 字数统计 / 同义词', 'Ctrl+Alt+F / Ctrl+Alt+D / Ctrl+Shift+G / Shift+F7'],
  ['显示段落标记 / 折叠功能区 / 搜索命令', 'Ctrl+Shift+8 / Ctrl+F1 / Alt+Q'],
];
const shortcutTable = () => `<table class="dialog-count">${shortcutRows.map(([label,key])=>`<tr><td>${label}</td><td>${key}</td></tr>`).join('')}</table>`;

export function renderSidePane(app, root) {
  const { state,editor }=app;
  const noteTable = kind => selectableNotes(state,kind).map(note => `<article class="side-card${note.id===state.comment?' selected':''}">
    <strong>${h(note.kind==='comment' ? note.author || '作者' : `${note.kind==='footnote'?'脚注':'尾注'} ${note.label}`)}</strong>
    ${note.resolved?'<small> · 已解决</small>':''}<p>${h(note.text)}</p><div>${button('转到','goNote',note.id)}${button('编辑','editNote',note.id)}${note.kind==='comment'?button(note.resolved?'重新打开':'解决','resolveNote',note.id):''}${button('删除','removeNote',note.id)}</div></article>`).join('');
  const panes = {
    comments: () => ['批注',button('新建批注','newComment',null,'MessageSquarePlus')+(noteTable('comment')||'<p>此文档暂无批注。</p>')],
    notes: () => ['脚注和尾注',button('插入脚注','footnote',null,'FilePlus2')+(noteTable('footnote')||'<p>此文档暂无脚注或尾注。</p>')],
    styles: () => {
      /// 窗格显示可用的推荐样式，并通过独立命令打开原有管理窗口。
      const {nativeStyles,layout}=state.document;
      const styles=layout.styleManagement?wordStyleChoices(nativeStyles,layout.styleManagement,editor.state.doc):quickStyleChoices(nativeStyles,true);
      const list=styles.map(({key,label,blocked})=>
        `<div class="side-card"><button type="button" data-action="style" data-arg="${h(key)}"${blocked?' disabled':''}>${icon('Type')}${h(label)}</button></div>`).join('');
      return ['样式',button('管理样式','manageStyles',null,'Settings')+list];
    },
    clipboard: () => ['剪贴板',`<div class="side-card">${button('粘贴','clipboard','paste','Clipboard')}${button('只保留文本','pasteText',null,'ClipboardType')}</div>`],
    revisions: () => ['审阅窗格',visibleRevisions(state,editor).map(revisionCard).join('')||'<p>此文档暂无符合显示条件的修订。</p>'],
    /// 批注框显示与当前范围匹配的格式修订或全部修订。
    reviewBalloons: () => ['批注框',visibleRevisions(state,editor).filter(item=>state.reviewBalloons==='all'||item.category==='format')
      .map(revisionCard).join('')||'<p>此文档暂无符合显示条件的修订。</p>'],
    comparisonSources: () => ['源文档',wordComparisonSources(app)],
    objects: () => ['选择窗格',objectPane(app)],
    /// 模型格式窗格复用当前选区和模型命令。
    modelFormat: () => ['设置 3D 模型格式',wordModelFormatPane(app)],
    /** @brief 图表格式设置绑定到当前所选图表。 */
    chartFormat: () => ['设置图表格式',chartFormatPane(app)],
    proof: () => ['编辑器',inspection(editor,'proof',state.prefs).map(item=>`<div class="side-card">${button(item.label,'navigateTo',item.pos,'PenLine')}</div>`).join('')||'<p>文档检查完成。</p>'],
    /// 同义词窗格展示本机查询结果，并允许将真实词条插入选区。
    thesaurus:()=>{
      const values=state.thesaurus||{};
      const status=values.loading?'正在查询…':values.result===null?'本机 Word 词库不可用。':values.term?'找不到同义词。':'';
      const results=values.result?.map(item=>`<div class="side-card">${button(item,'synonymReplace',item,'Type')}</div>`).join('');
      return ['同义词库',`<div class="word-thesaurus-search"><input aria-label="搜索同义词" value="${h(values.term||'')}">${button('搜索','thesaurusSearch',null,'Search')}</div>
        ${results||(status?`<p>${status}</p>`:'')}`];
    },
    /// 保护窗口显示当前状态和可实际应用的格式限制与只读保护。
    editingRestriction: () => {
      const locked=state.restricted;
      const formats=state.document.layout.styleManagement?.protection?.stylesOnly;
      const content=`<div class="word-edit-restriction">
        <section><strong>1. 格式设置限制</strong><p>${formats?'文档格式设置受样式限制。':'选择可以在文档中使用的样式。'}</p>
        <button type="button" data-action="manageStyles" ${locked?'disabled':''}>设置(Y)…</button></section>
        <section><strong>2. 编辑限制</strong><p>仅允许在文档中进行此类型的编辑：</p>
          <select aria-label="编辑限制"><option>不允许任何更改(只读)</option></select></section>
        <section><strong>3. 启动强制保护</strong><p>${locked?'此文档当前受保护。':'启用保护后可以查看和复制文档内容。'}</p>
          ${button(locked?'停止保护(S)':'是，启动强制保护(Y)',locked?'stopEditingProtection':'startEditingProtection')}</section></div>`;
      return ['限制编辑',content];
    },
    accessibility: () => ['辅助功能',inspection(editor,'accessibility').map(item=>`<div class="side-card">${button(item.label,'navigateTo',item.pos,'Accessibility')}</div>`).join('')||'<p>标题层级和图片替换文字检查完成。</p>'],
    help: () => ['帮助',shortcutTable()],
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
    /// 同一方向的段距使用一种单位，切换输入方式时清除上次的单位值。
    if (!app.isEditable()) return;
    const updated={...attrs};
    for (const key of ['spaceBefore','spaceAfter']) {
      const lines=key+'Lines';
      if (attrs[lines]!=null||Object.hasOwn(attrs,lines)&&!Object.hasOwn(attrs,key)) updated[key]=null;
      else if (Object.hasOwn(attrs,key)) updated[lines]=null;
    }
    ed().chain().focus().updateAttributes('paragraph',updated).updateAttributes('heading',updated).run();
  };
  const activeImage = () => ed().getAttributes('image');
  const selectContent = (from,to) => ed().chain().setTextSelection({ from,to }).focus().scrollIntoView().run();
  const getBookmarks = () => {
    const items=[];
    ed().state.doc.descendants((node,pos)=>{ if(node.type.name==='bookmark' && node.attrs.edge!=='end') items.push({ name:node.attrs.name,pos }); });
    return items;
  };
  let formatCopy = null;
  let lastFormatPainterClickAt = 0;
  let clipboardMode=false;

  function setPainterCursorState(active) {
    document.body.classList.toggle('format-painter-active', Boolean(active));
  }

  function applyStoredFormatToSelection() {
    if (!app.isEditable() || !formatCopy || !ed()) return false;
    const editor = ed();
    const { doc, selection } = editor.state;
    // 单击落点未拖选范围时，按 Word 标准自动将字符格式刷到光标所在词上
    if (selection.empty) {
      const word = resolveWordRangeAt(doc, selection.from, state.prefs?.language || 'zh-CN');
      if (word.to > word.from) {
        editor.commands.setTextSelection({ from: word.from, to: word.to });
      }
    }
    const chain = editor.chain().focus().unsetAllMarks();
    for (const mark of formatCopy.marks) chain.setMark(mark.type, mark.attrs);
    chain.run();
    applyParagraph(formatCopy.attrs);
    return true;
  }

  /**
   * @brief 对当前段落应用项目符号或编号样式。
   * @param {'bulletList'|'orderedList'} type 列表节点类型。
   * @param {string} style 所选外观，none 表示移除列表。
   * @param {string|null} symbol 自定义项目符号的文字。
   * @param {string} alignment 列表标记的对齐方式。
   * @param {string|null} image 自定义图片项目符号的数据地址。
   * @param {string|null} font 自定义项目符号的字体。
   * @returns {void} 列表样式通过编辑器事务进入撤消历史。
   */
  function setListStyle(type, style, symbol = null, alignment = 'left', image = null, font = null) {
    /// 确保当前文档可编辑，并根据列表类型选择对应命令。
    if (!app.isEditable() || !ed()) return;
    const editor = ed();
    const toggle = type === 'bulletList' ? 'toggleBulletList' : 'toggleOrderedList';
    /// 全选正文时，将完整列表展开为原有段落并保留文字格式。
    if (style === 'none') {
      const {selection,doc}=editor.state;
      if (selection.from===0 && selection.to===doc.content.size) {
        const lists=[];
        doc.forEach((node,pos)=>{ if (['bulletList','orderedList'].includes(node.type.name)) lists.push({node,pos}); });
        /** @brief 按显示顺序收集列表中的段落和其他块内容。 */
        const flatten=node=>{
          const content=[];
          node.forEach(item=>item.forEach(block=>{
            if (['bulletList','orderedList'].includes(block.type.name)) content.push(...flatten(block));
            else content.push(block);
          }));
          return content;
        };
        if (lists.length) {
          const transaction=editor.state.tr;
          for (const item of lists.reverse()) transaction.replaceWith(item.pos,item.pos+item.node.nodeSize,flatten(item.node));
          editor.view.dispatch(transaction.scrollIntoView());
          editor.commands.focus();
          return;
        }
      }
      /// 单个列表选区使用编辑器原有的列表开关。
      const active = editor.isActive('bulletList') ? 'toggleBulletList' : editor.isActive('orderedList') ? 'toggleOrderedList' : null;
      if (active) editor.chain().focus()[active]().run();
      return;
    }
    /// 限定可用样式，并在切换样式时重新生成 Word 编号定义。
    const validSymbol=typeof symbol==='string' && symbol.trim() && [...symbol].length<=4 && !/[\r\n\\]/.test(symbol);
    if (type==='bulletList' ? !bulletPresets[style] && !(style==='custom' && validSymbol) : !numberingPresets[style]) return;
    const chain = editor.chain().focus();
    if (!editor.isActive(type)) chain[toggle]();
    const htmlType=({ '1-paren':'1',chinese:'1','chinese-paren':'1','a-paren':'a' })[style] || style;
    const listAlign=['left','center','right'].includes(alignment)?alignment:'left';
    const validImage=/^data:image\/(png|jpeg|gif|bmp);base64,[a-z\d+/=]+$/i.test(image||'')?image:null;
    const bulletFont=typeof font==='string' && font.length<=100 ? font : null;
    const attributes = type === 'bulletList' ? { bulletStyle: style,bulletSymbol:style==='custom'?symbol:null,bulletFont,
      bulletImage:style==='picture'?validImage || pictureBullet:null,listAlign,wordNumbering: null } :
      { type:htmlType,numberStyle:style,listAlign,multilevelStyle:null,multilevelId:null,wordNumbering: null };
    chain.updateAttributes(type, attributes).run();
    /// 主按钮沿用最近一次选取的图库样式。
    (state.ribbonLists??={})[type]={style,symbol,alignment:listAlign,image:validImage,font:bulletFont};
    if (type==='bulletList') {
      const record={style,symbol,alignment:listAlign,image:validImage || (style==='picture'?pictureBullet:null),font:bulletFont};
      const key=JSON.stringify(record);
      state.recentBullets=[record,...(state.recentBullets||[]).filter(item=>JSON.stringify(item)!==key)].slice(0,6);
    }
  }

  /**
   * @brief 重新应用最近使用或当前文档中的项目符号。
   * @param {string} value 图库中序列化的项目符号设置。
   * @returns {void} 将选中样式应用于当前段落。
   */
  function applyBulletRecord(value) {
    /// 解析受控的图库数据并通过统一入口校验和应用。
    try {
      const record=JSON.parse(value);
      setListStyle('bulletList',record.style,record.symbol,record.alignment,record.image,record.font);
    } catch { notify('无法应用该项目符号。'); }
  }

  /**
   * @brief 显示项目符号设置并将输入符号应用于当前段落。
   * @returns {Promise<void>} 确认后更新列表格式。
   */
  async function defineBullet() {
    /// 用 Word 的按钮和预览布局提供符号、图片、字体及对齐设置。
    const current=ed().getAttributes('bulletList');
    const initialSymbol=current.bulletSymbol || bulletPresets[current.bulletStyle]?.symbol || '•';
    const initialImage=current.bulletStyle==='picture' ? current.bulletImage || pictureBullet : '';
    const symbols=['•','■','◆','✓','➢','✧','◦','○','★','♥','→','▪'];
    const body=`<div class="word-bullet-dialog-buttons"><span>项目符号字符</span><div>
      <button type="button" data-bullet-pick="symbol">符号(S)…</button><button type="button" data-bullet-pick="picture">图片(P)…</button>
      <button type="button" data-bullet-pick="font">字体(F)…</button></div></div>
      <input type="hidden" name="symbol" value="${h(initialSymbol)}"><input type="hidden" name="bulletImage" value="${h(initialImage)}">
      <div class="word-bullet-symbols" hidden>${symbols.map(symbol=>`<button type="button" data-bullet-symbol="${h(symbol)}">${h(symbol)}</button>`).join('')}</div>
      <div class="word-bullet-font" hidden>${field('字体','bulletFont',current.bulletFont || 'Segoe UI Symbol',{options:[...new Set(['Segoe UI Symbol','Wingdings','Symbol',...fonts]) ]})}</div>
      ${field('对齐方式(M)','align',current.listAlign || 'left',{options:[['left','左对齐'],['center','居中'],['right','右对齐']]})}
      <fieldset class="office-fieldset"><legend>预览</legend><div class="word-bullet-dialog-preview"></div></fieldset>`;
    const values=await dialog('定义新项目符号',body,{
      className:'office-native-dialog word-bullet-dialog',
      setup(root) {
        /** @brief 按当前符号或图片刷新三行列表预览。 */
        const refresh=()=>{
          const preview=root.querySelector('.word-bullet-dialog-preview');
          preview.replaceChildren();
          for (let index=0;index<3;index++) {
            const row=document.createElement('div');
            const marker=document.createElement('span');
            if (root.elements.bulletImage.value) {
              const image=document.createElement('img'); image.src=root.elements.bulletImage.value; image.alt=''; marker.append(image);
            } else { marker.textContent=root.elements.symbol.value; marker.style.fontFamily=root.elements.bulletFont.value; }
            const line=document.createElement('i'); row.append(marker,line); preview.append(row);
          }
        };
        root.onclick=async event=>{
          /// 符号选择更新当前字符，图片选择从本机读取并缩放成小图。
          const symbol=event.target.closest('[data-bullet-symbol]');
          if (symbol) { root.elements.symbol.value=symbol.dataset.bulletSymbol; root.elements.bulletImage.value=''; refresh(); return; }
          const action=event.target.closest('[data-bullet-pick]')?.dataset.bulletPick;
          if (action==='symbol') root.querySelector('.word-bullet-symbols').hidden=!root.querySelector('.word-bullet-symbols').hidden;
          if (action==='font') root.querySelector('.word-bullet-font').hidden=!root.querySelector('.word-bullet-font').hidden;
          if (action==='picture') {
            const file=await desktop.image();
            if (!file) return;
            const bitmap=await createImageBitmap(new Blob([file.bytes]));
            const canvas=document.createElement('canvas'); canvas.width=16; canvas.height=16;
            canvas.getContext('2d').drawImage(bitmap,0,0,16,16); bitmap.close();
            root.elements.bulletImage.value=canvas.toDataURL('image/png');
            refresh();
          }
        };
        root.oninput=refresh;
        refresh();
      },
    });
    if (!values) return;
    /// 将选定的符号或图片与对齐方式一起应用到当前段落。
    const symbol=values.symbol.trim();
    if (values.bulletImage) setListStyle('bulletList','picture',null,values.align,values.bulletImage);
    else if (symbol && [...symbol].length<=4 && !/[\r\n\\]/.test(symbol)) setListStyle('bulletList','custom',symbol,values.align,null,values.bulletFont);
  }

  /**
   * @brief 显示编号格式设置并应用选中的编号类型。
   * @returns {Promise<void>} 确认后更新编号。
   */
  async function defineNumbering() {
    /// 保持图库选项与自定义对话框的编号类型一致。
    const choices=Object.entries(numberingPresets).map(([key,item])=>[key,item.label]);
    const initial=ed().getAttributes('orderedList').numberStyle || '1';
    const values=await dialog('定义新编号格式',field('编号样式(N)','style',initial,{options:choices})+
      field('对齐方式(A)','align','left',{options:[['left','左对齐'],['center','居中'],['right','右对齐']]}),
      {className:'office-native-dialog'});
    if (values) setListStyle('orderedList',values.style,null,values.align);
  }

  /**
   * @brief 使用所选模板创建可调整级别的多级编号列表。
   * @param {string} style 多级列表模板名称。
   * @returns {void} 更新当前列表并生成独立的编号标识。
   */
  function setMultilevelStyle(style) {
    /// “无”移除当前列表，其他模板转换为带层级定义的编号列表。
    if (style==='none') { setListStyle('orderedList','none'); return; }
    if (!multilevelPresets[style] || !app.isEditable()) return;
    setListStyle('orderedList','1');
    change('updateAttributes','orderedList',{multilevelStyle:style,multilevelId:crypto.randomUUID(),numberStyle:null,wordNumbering:null});
  }

  /**
   * @brief 显示多级编号模板设置。
   * @returns {Promise<void>} 确认后创建多级列表。
   */
  async function defineMultilevel() {
    /// 提供与图库一致的层级样式，取消时保留原有文档。
    const values=await dialog('定义新的多级列表',field('编号样式','style','decimal',{
      options:Object.entries(multilevelPresets).map(([key,item])=>[key,item.label]),
    }),{className:'office-native-dialog'});
    if (values) setMultilevelStyle(values.style);
  }

  /**
   * @brief 设置当前编号列表的起始值。
   * @returns {Promise<void>} 确认后保留编号样式并更新编号值。
   */
  async function setNumberingValue() {
    /// 只有编号列表提供编号值，其他选区保持不变。
    if (!ed().isActive('orderedList')) return;
    const current=ed().getAttributes('orderedList').start || 1;
    const value=await prompt('设置编号值','设置值为(S)',current,{type:'number',min:0,max:2147483647,step:1});
    if (value===null) return;
    const start=Number(value);
    if (Number.isInteger(start) && start>=0 && start<=2147483647) change('updateAttributes','orderedList',{start});
  }

  /**
   * @brief 将当前列表项目调整到指定的嵌套级别。
   * @param {number|string} value 从零开始的目标级别。
   * @returns {void} 级别无法继续变化时保留已有结构。
   */
  function setListLevel(value) {
    /// 根据选区祖先确定当前级别，并逐级执行编辑器列表命令。
    const target=Math.max(0,Math.min(8,Number(value)||0));
    const cursor=ed().state.selection.$from;
    let current=-1;
    for (let depth=0;depth<=cursor.depth;depth++) if (['bulletList','orderedList'].includes(cursor.node(depth).type.name)) current++;
    if (current<0) return;
    const command=target>current?'sinkListItem':'liftListItem';
    for (let count=0;count<Math.abs(target-current);count++) if (!change(command,'listItem')) break;
  }

  /**
   * @brief 对当前段落或表格单元格应用所选边框。
   * @param {string} value 边框位置或边框组合。
   * @param {object|null} chosen 自定义线型、颜色和宽度。
   * @returns {void} 通过编辑器事务写入文档。
   */
  function applyParagraphBorder(value,chosen = null) {
    /// 边框主按钮沿用最近选中的边框位置。
    if (!app.isEditable()) return;
    if (value==='recent') value=state.ribbonBorder || 'bottom';
    const inTable=ed().isActive('table');
    const source=inTable ? ed().getAttributes('tableCell').wordBorders || ed().getAttributes('tableHeader').wordBorders : selectionAttrs(ed()).paragraphBorders;
    const borders={...(source||{})};
    const sides=['top','bottom','left','right'];
    const edge=chosen || {style:'single',size:4,space:0,color:'auto'};
    const off={style:'nil',size:0,space:0,color:'auto'};
    /// 组合命令设置多个边框，单边命令切换对应边的可见状态。
    if (value==='none') for (const side of [...sides,inTable?'insideH':'between',...(inTable?['insideV']:[])]) borders[side]=off;
    else if (['all','outside'].includes(value)) {
      for (const side of sides) borders[side]=edge;
      if (value==='all') { borders[inTable?'insideH':'between']=edge; if (inTable) borders.insideV=edge; }
    } else if (['inside','insideH','insideV'].includes(value)) {
      if (value!=='insideV') borders[inTable?'insideH':'between']=edge;
      if (inTable && value!=='insideH') borders.insideV=edge;
    } else if (sides.includes(value)) {
      const present=borders[value] && !['none','nil'].includes(borders[value].style);
      borders[value]=present && !chosen ? off : edge;
    } else return;
    /// 表格选区写入单元格边框，其余选区写入段落边框。
    if (inTable) change('setCellAttribute','wordBorders',borders);
    else applyParagraph({paragraphBorders:borders});
    state.ribbonBorder=value;
  }

  /**
   * @brief 显示段落边框与底纹的常用设置。
   * @returns {Promise<void>} 确认时应用边框和段落底纹。
   */
  async function paragraphBorderDialog() {
    /// 为边框位置、线型、颜色和宽度提供独立设置。
    const currentShade=selectionAttrs(ed()).shade;
    const shades=[['none','无颜色'],['#ffff00','黄色'],['#e7e6e6','浅灰'],['#dae3f3','浅蓝']];
    if (colorIsValid(currentShade) && !shades.some(([value])=>value===currentShade)) shades.push([currentShade,'当前颜色']);
    const values=await dialog('边框和底纹',field('设置','position','outside',{options:[['none','无'],['outside','方框'],['all','全部'],['bottom','下框线'],['top','上框线']]})+
      field('样式','style','single',{options:[['single','实线'],['double','双线'],['dotted','点线'],['dashed','虚线']]})+
      field('颜色','color','#000000',{type:'color'})+field('宽度（磅）','width','0.5',{type:'number',min:0.25,max:12,step:0.25})+
      field('底纹','shade',colorIsValid(currentShade)?currentShade:'none',{options:shades}),
      {className:'office-native-dialog'});
    if (!values) return;
    /// 颜色、线型和宽度一起写入文档，底纹同时更新显示。
    const width=Math.max(2,Math.min(96,Math.round(Number(values.width)*8)||4));
    applyParagraphBorder(values.position,{style:values.style,size:width,space:0,color:values.color.slice(1)});
    applyColor('shade',values.shade);
  }

  /**
   * @brief 对选中的连续段落显示排序对话框并保留段落原有格式。
   * @returns {Promise<void>} 按所选类型和方向调整段落顺序。
   */
  async function sortParagraphs() {
    /// 收集正文顶层块，光标所在的连续段落在未选中内容时作为排序范围。
    if (!app.isEditable()) return;
    const editor=ed();
    const {doc,selection}=editor.state;
    const blocks=[];
    doc.forEach((node,offset)=>blocks.push({node,offset,end:offset+node.nodeSize}));
    let indices=blocks.map((block,index)=>({block,index})).filter(({block})=>selection.empty ?
      block.offset<selection.from && block.end>=selection.from : block.offset<selection.to && block.end>selection.from).map(item=>item.index);
    if (selection.empty && indices.length===1 && blocks[indices[0]].node.isTextblock) {
      let first=indices[0],last=indices[0];
      while (first>0 && blocks[first-1].node.isTextblock) first--;
      while (last+1<blocks.length && blocks[last+1].node.isTextblock) last++;
      indices=Array.from({length:last-first+1},(_,index)=>first+index);
    }
    const selected=indices.map(index=>blocks[index]);
    /// Word 的排序窗口先于排序操作出现，单段落也允许查看和取消。
    const secondary=`<div class="word-sort-secondary"><span>次要关键字(T)</span><input disabled><span>类型(P):</span><select disabled><option>拼音</option></select></div>
      <div class="word-sort-secondary"><span>第三关键字(B)</span><input disabled><span>类型(E):</span><select disabled><option>拼音</option></select></div>`;
    const body=`<div class="word-sort-main">${field('主要关键字(S)','sortKey','paragraph',{options:[['paragraph','段落数']]})}
      ${field('类型(Y)','sortType','pinyin',{options:[['pinyin','拼音'],['stroke','笔画'],['number','数字'],['date','日期']]})}
      <div class="word-sort-direction"><label><input type="radio" name="direction" value="asc" checked> 升序(A)</label><label><input type="radio" name="direction" value="desc"> 降序(D)</label></div></div>${secondary}
      <fieldset class="office-fieldset"><legend>列表</legend><label><input type="radio" name="header" value="yes" ${selected.length<2?'disabled':''}> 有标题行(R)</label>
      <label><input type="radio" name="header" value="no" checked ${selected.length<2?'disabled':''}> 无标题行(W)</label></fieldset>`;
    const values=await dialog('排序文字',body,{className:'office-native-dialog word-sort-dialog'});
    if (!values) return;
    /// 遇到表格、图片等非段落结构时停止排序，避免丢失内容。
    if (selected.length<2) return;
    if (selected.some(item=>!item.node.isTextblock)) { notify('请选择连续的正文段落进行排序。'); return; }
    const header=values.header==='yes' ? selected.slice(0,1) : [];
    const data=selected.slice(header.length).map((item,index)=>({...item,index}));
    const locale=values.sortType==='stroke'?'zh-u-co-stroke':'zh-u-co-pinyin';
    const collator=new Intl.Collator(locale,{numeric:values.sortType==='number',sensitivity:'base'});
    const sign=values.direction==='desc'?-1:1;
    data.sort((left,right)=>{
      /// 数字和日期优先按其数值比较，无法解析时使用文字比较。
      const a=left.node.textContent.trim(),b=right.node.textContent.trim();
      const first=values.sortType==='number'?Number(a):values.sortType==='date'?Date.parse(a):NaN;
      const second=values.sortType==='number'?Number(b):values.sortType==='date'?Date.parse(b):NaN;
      const order=Number.isFinite(first)&&Number.isFinite(second)?first-second:collator.compare(a,b);
      return sign*order || left.index-right.index;
    });
    /// 直接移动完整段落节点，保留文字格式、样式和嵌入内容。
    const sorted=[...header,...data].map(item=>item.node);
    editor.view.dispatch(editor.state.tr.replaceWith(selected[0].offset,selected.at(-1).end,sorted).scrollIntoView());
    editor.commands.focus();
  }

  /**
   * @brief 编辑当前选区的 Word 双行合一文字。
   * @returns {Promise<void>} 确认后将文字及版式写入文档。
   */
  async function twoLines() {
    /// 预填选区文字和已有的括号设置。
    if (!app.isEditable()) return;
    const editor=ed();
    const text=selectedText(editor);
    const current=editor.getAttributes('textStyle').eastAsianCombine;
    const withBrackets=Boolean(current?.brackets && current.brackets!=='none');
    const values=await dialog('双行合一',field('文字(T)','text',text,{type:'textarea',required:true})+
      checkbox('带括号(E)','withBrackets',withBrackets)+
      field('括号样式(B)','brackets',withBrackets?current.brackets:'round',{options:[['round','()'],['square','[]'],['angle','〈〉'],['curly','{}']],disabled:!withBrackets})+
      '<fieldset class="office-fieldset"><legend>预览</legend><div class="word-two-lines-preview"></div></fieldset>',{
      className:'office-native-dialog',
      setup(root) {
        /// 同步括号控件的可用状态并根据文字更新两行预览。
        const refresh=()=>{
          root.elements.brackets.disabled=!root.elements.withBrackets.checked;
          const chars=[...root.elements.text.value];
          const middle=Math.ceil(chars.length/2);
          root.querySelector('.word-two-lines-preview').textContent=`${chars.slice(0,middle).join('')}\n${chars.slice(middle).join('')}`;
        };
        root.oninput=refresh;
        refresh();
      },
    });
    if (!values) return;
    /// 修改文字时先替换选区，再将合并标记应用到新文字。
    const content=values.text.replace(/[\r\n]+/g,'');
    if (!content) return;
    const {from}=editor.state.selection;
    const chain=editor.chain().focus();
    if (content!==text || editor.state.selection.empty) chain.insertContent(content).setTextSelection({from,to:from+content.length});
    const id=current?.id || Math.floor(Math.random()*2147483646)+1;
    chain.setMark('textStyle',{eastAsianCombine:{id,brackets:values.withBrackets?values.brackets:'none',count:[...content].length},eastAsianVertical:null,wordFitText:null}).run();
  }

  /**
   * @brief 调整所选文字的整体宽度，保持 Word 的文字适应宽度属性。
   * @returns {Promise<void>} 确认后更新文字宽度，取消时保留原设置。
   */
  async function fitText() {
    /// 使用所选文字数量和当前字号计算初始字符宽度。
    if (!app.isEditable()) return;
    const editor=ed();
    const text=selectedText(editor);
    const count=[...text].length;
    if (!count || editor.state.selection.empty) return;
    const size=parseFloat(wordSelectionFont(editor).fontSize) || 11;
    const current=editor.getAttributes('textStyle').wordFitText;
    const initial=current?.width ? current.width/size : count;
    const body=`<p>当前文字宽度：${count} 字符</p>${field('新文字宽度(T)','width',initial,{type:'number',min:0.1,max:144,step:0.1})}<input type="hidden" name="removeFit" value="">`;
    const values=await dialog('调整宽度',body,{
      className:'office-native-dialog word-fit-text-dialog',
      leftActions:`<button type="button" data-fit-remove ${current?'':'disabled'}>删除(R)</button>`,
      setup(root) {
        /// 删除按钮仅移除宽度属性，保留选中的原始文字。
        root.querySelector('[data-fit-remove]').onclick=()=>{root.elements.removeFit.value='yes'; root.closest('dialog').close('accept');};
      },
    });
    if (!values) return;
    if (values.removeFit) { change('setMark','textStyle',{wordFitText:null,letterSpacing:current?.previousSpacing ?? null}); return; }
    /// 将字符数转换为磅，并限制为 Word 文档可接受的范围。
    const width=Math.max(0.05,Math.min(1584,Number(values.width)*size));
    if (!Number.isFinite(width)) return;
    const id=current?.id || Math.floor(Math.random()*2147483646)+1;
    const previousSpacing=current?.previousSpacing ?? editor.getAttributes('textStyle').letterSpacing ?? null;
    const spacing=clamp((width-size*count)/Math.max(1,count-1),-100,100);
    change('setMark','textStyle',{wordFitText:{width,id,previousSpacing},letterSpacing:spacing,eastAsianCombine:null,eastAsianVertical:null});
  }

  /**
   * @brief 将最多六个字符组合为 Word 的双行合并字符域。
   * @returns {Promise<void>} 确认后插入可在 Word 中识别的 EQ 域。
   */
  async function mergeCharacters() {
    /// 读取选区文字或当前选中的合并字符域。
    if (!app.isEditable()) return;
    const editor=ed();
    const selected=editor.state.selection.node;
    const current=selected?.type.name==='wordField' && mergedCharacterText(selected.attrs.instruction) ? selected.attrs : null;
    const text=current?.value || selectedText(editor);
    const size=Number(current?.mergedSize) || (parseFloat(wordSelectionFont(editor).fontSize)||11)/2;
    const body=field('文字（最多六个）(T)','text',text,{required:true})+
      field('字体(F)','font',current?.mergedFont || fonts[0],{options:fonts})+
      field('字号(S)','size',size,{type:'number',min:1,max:300,step:0.5})+
      '<fieldset class="office-fieldset"><legend>预览</legend><div class="word-merged-preview"></div></fieldset>';
    const values=await dialog('合并字符',body,{
      className:'office-native-dialog word-merge-characters-dialog',
      setup(root) {
        /// 将输入内容拆为上下两行并更新预览。
        const refresh=()=>{
          const chars=[...root.elements.text.value].slice(0,6);
          const middle=Math.ceil(chars.length/2);
          root.querySelector('.word-merged-preview').textContent=`${chars.slice(0,middle).join('')}\n${chars.slice(middle).join('')}`;
        };
        root.oninput=refresh;
        refresh();
      },
    });
    if (!values) return;
    /// 对域指令限制字符数量及分隔符，避免构造无效的 Word 域。
    const chars=[...values.text];
    if (!chars.length || chars.length>6 || /[(),\\\r\n]/.test(values.text)) { notify('请输入最多六个不含英文括号、逗号或反斜杠的字符。'); return; }
    const middle=Math.ceil(chars.length/2);
    const upper=chars.slice(0,middle).join(''),lower=chars.slice(middle).join('');
    const instruction=`EQ \\o(\\s\\up 6(${upper}),\\s\\do 2(${lower}))`;
    const attrs={instruction,value:values.text,mergedFont:fontName(values.font),mergedSize:Number(values.size)||5.5};
    insert({type:'wordField',attrs});
  }

  /**
   * @brief 在当前选区设置 Word 纵横混排及行宽适应。
   * @returns {Promise<void>} 确认后更新文字版式。
   */
  async function verticalMix() {
    /// 用只读文字、行宽选项和预览说明当前选区。
    if (!app.isEditable()) return;
    const editor=ed();
    const text=selectedText(editor);
    const current=editor.getAttributes('textStyle').eastAsianVertical;
    const body=field('文本','text',text,{disabled:true})+checkbox('适应行宽(F)','compress',current?.compress!==false)+
      `<fieldset class="office-fieldset"><legend>预览</legend><div class="word-vertical-preview">${h(text)}</div></fieldset><input type="hidden" name="removeVertical" value="">`;
    const values=await dialog('纵横混排',body,{
      className:'office-native-dialog word-vertical-mix-dialog',
      leftActions:`<button type="button" data-vertical-remove ${current?'':'disabled'}>删除(R)</button>`,
      setup(root) {
        /// 删除按钮清除纵横混排属性，保留选中的文字。
        root.querySelector('[data-vertical-remove]').onclick=()=>{root.elements.removeVertical.value='yes';root.closest('dialog').close('accept');};
      },
    });
    if (!values || !text) return;
    if (values.removeVertical) { change('setMark','textStyle',{eastAsianVertical:null}); return; }
    /// 保存文字方向及适应行宽选项，Word 会按自身排版计算实际缩放。
    const id=current?.id || Math.floor(Math.random()*2147483646)+1;
    change('setMark','textStyle',{eastAsianVertical:{id,compress:Boolean(values.compress)},eastAsianCombine:null,wordFitText:null});
  }

  async function newNote(kind,customMark='') {
    if (!app.isEditable()) return;
    const current=state.document;
    const editor=ed();
    const { from,to,$from }=editor.state.selection;
    const title = kind==='comment'?'新建批注':kind==='footnote'?'插入脚注':'插入尾注';
    const text=await prompt(title,'内容','',{ type:'textarea',required:true });
    if (!text?.trim()||editor!==ed()||current!==state.document||!app.isEditable()) return;
    /// 保留选项页设置的姓名和缩写，供原生批注部件使用。
    const entry={ id:crypto.randomUUID(),kind,text:text.trim(),author:state.prefs.author||'作者',initials:String(state.prefs.authorInitials||'').slice(0,9),date:new Date().toISOString(),resolved:false };
    if (kind==='comment') {
      const start=from===to && $from.parent.isTextblock ? $from.start() : from;
      const end=from===to && $from.parent.isTextblock ? $from.end() : to;
      if (end>start) ed().view.dispatch(ed().state.tr.addMark(start,end,ed().schema.marks.commentAnchor.create({ id:entry.id })));
    } else {
      /// 新增注释沿用当前文档设置中的编号格式和起始值。
      const settings=normalizeNoteSettings(kind,state.document.layout.noteSettings?.[kind]);
      if (customMark) entry.customMark=customMark;
      entry.label=customMark||wordNoteLabel(settings,state.document.notes.filter(note=>note.kind===kind).length);
      insert({ type:'footnote',attrs:{ id:entry.id,label:entry.label } });
    }
    state.document.notes.push(entry);
    if (kind!=='comment') updateNoteLabels(state.document.layout.noteSettings);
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

  /**
   * @brief 删除当前筛选范围或本篇文档的全部批注。
   * @param {string} scope 审阅显示范围或整篇文档。
   */
  function deleteComments(scope) {
    /// 先收集批注及正文锚点，单项删除继续由原命令处理。
    if (!app.isEditable()) return;
    const notes=state.document.notes.filter(note=>note.kind==='comment'&&
      (scope==='all'||state.reviewFlags.comments&&state.review!=='final'&&(!state.reviewAuthor||state.reviewAuthor===note.author)));
    if (!notes.length) return;
    const ids=new Set(notes.map(note=>note.id));
    const editor=ed(), transaction=editor.state.tr.setMeta('skipRevision',true);
    editor.state.doc.descendants((node,pos)=>{
      /// 删除与同一批注关联的全部标记，正文内容继续保留。
      for (const mark of node.marks) {
        if (mark.type.name==='commentAnchor'&&ids.has(mark.attrs.id)) transaction.removeMark(pos,pos+node.nodeSize,mark);
      }
    });
    if (transaction.docChanged) editor.view.dispatch(transaction);
    state.document.notes=state.document.notes.filter(note=>!ids.has(note.id));
    if (ids.has(state.comment)) state.comment='';
    app.markDirty();
    app.updatePane();
  }

  /**
   * @brief 按文档次序及当前分页更新脚注和尾注标签。
   * @param {object} [settings] 当前应用的两种注释设置。
   */
  function updateNoteLabels(settings={}) {
    /// 按引用位置建立每个节或页面的编号计数。
    const editor=ed(),notes=new Map(state.document.notes.filter(note=>note.kind!=='comment').map(note=>[note.id,note]));
    const allSettings=Object.fromEntries(Object.keys(notePositions).map(kind=>[kind,normalizeNoteSettings(kind,settings?.[kind])]));
    const counters=new Map(),seen=new Set(),transaction=editor.state.tr.setMeta('skipRevision',true);
    let section=0,explicitPage=1;
    editor.state.doc.descendants((node,pos)=>{
      if (node.type.name==='pageBreak') {
        if (node.attrs.section) section++;
        if (!['column','continuousSection'].includes(node.attrs.kind)) explicitPage++;
      }
      if (node.type.name!=='footnote') return;
      const note=notes.get(node.attrs.id);
      if (!note) return;
      if (!seen.has(note.id)) {
        const current=allSettings[note.kind];
        const boundary=current.restart==='eachSect'?section:current.restart==='eachPage'?app.pageAt(pos)||explicitPage:0;
        const key=`${note.kind}:${boundary}`;
        const index=counters.get(key)||0;
        note.label=note.customMark||wordNoteLabel(current,index);
        if (!note.customMark) counters.set(key,index+1);
        seen.add(note.id);
      }
      if (node.attrs.label!==note.label) transaction.setNodeMarkup(pos,undefined,{...node.attrs,label:note.label});
    });
    if (transaction.docChanged) editor.view.dispatch(transaction);
  }

  /**
   * @brief 按方向定位批注或脚注，并在两端循环。
   * @param {number|string} direction 导航方向，负数为上一条。
   * @param {string} kind 要导航的批注或脚注类型。
   * @returns {void} 更新当前项并打开相应任务窗格。
   */
  function navigateNotes(direction, kind='comment') {
    /// 没有对应项时保持当前选择。
    const notes=state.document.notes.filter(note=>note.kind===kind);
    if (!notes.length) return;
    /// 未选择任何项时，上一条从末尾开始，下一条从开头开始。
    const current=notes.findIndex(note=>note.id===state.comment);
    const index=current<0 ? (Number(direction)<0?notes.length-1:0) : (current+Number(direction)+notes.length)%notes.length;
    const next=notes[index];
    /// 打开对应窗格并定位目标。
    app.openPane(kind==='comment'?'comments':'notes');
    goNote(next.id);
  }

  /** @brief 编辑当前文档的脚注与尾注布局及编号。 */
  async function footnoteSettings() {
    /// 设置窗口保留应用和插入两条独立路径。
    if (!app.isEditable()) return;
    const editor=ed();
    const result=await showWordNoteSettings(state.document.layout.noteSettings,state.document.notes.some(note=>note.kind!=='comment'));
    if (!result||editor!==ed()||!app.isEditable()) return;
    /// 保留引用的稳定标识，转换只修改对应的注释部件和编号方式。
    if (result.conversion) for (const note of state.document.notes) {
      if (note.kind==='footnote'&&['footToEnd','swap'].includes(result.conversion)) note.kind='endnote';
      else if (note.kind==='endnote'&&['endToFoot','swap'].includes(result.conversion)) note.kind='footnote';
    }
    app.setLayout({noteSettings:result.settings,applyTo:'document'});
    updateNoteLabels(result.settings);
    app.updatePane();
    if (result.insert) await newNote(result.kind,result.mark);
  }

  function applyColor(key,value) {
    const remembers=['fontColor','highlight','shade'].includes(key);
    if (value==='recent'&&remembers) value=state.ribbonColors?.[key]||(key==='fontColor'?'#ff0000':key==='shade'?'#000000':'#ffff00');
    if (value!=='none'&&!colorIsValid(value)) return;
    if (remembers && value!=='none') (state.ribbonColors??={})[key]=value;
    if (key==='fontColor' && app.isEditable()) {
      /// 字体颜色更新也覆盖文字效果预设中的实色填充，轮廓等效果继续保留。
      const editor=ed();
      const existing=editor.getAttributes('wordTextEffect').effect;
      const chain=editor.chain().focus();
      if (existing?.fill) {
        const effect=wordTextEffect({...existing,fill:null});
        if (effect) chain.setMark('wordTextEffect',{effect});
        else chain.unsetMark('wordTextEffect');
      }
      if (value==='none') chain.unsetColor();
      else chain.setColor(value);
      chain.run();
    }
    /// 独立更新下划线颜色，同时保留选区已经应用的线型。
    if (key==='underlineColor') change('setMark','underline',{
      style:wordUnderlineStyle(ed().getAttributes('underline').style),color:wordUnderlineColor(value),
    });
    if (key==='highlight') value==='none'?change('unsetHighlight'):change('setHighlight',{color:value});
    if (key==='shade') applyParagraph({ shade:value==='none'?null:value });
    if (key==='pageColor') app.setLayout({ color:value==='none'?'#ffffff':value });
  }

  function paragraphValue(value) {
    /// 文字方向保留枚举值，段落尺寸交给通用格式入口统一应用。
    const [key,raw]=value.split(',');
    if (!['lineHeight','indentLeft','indentRight','firstLine','spaceBefore','spaceAfter','spaceBeforeLines','spaceAfterLines','direction'].includes(key)) return;
    applyParagraph({ [key]:key==='direction'?raw:Number(raw),...(key==='lineHeight'?{lineSpacingPoints:null,lineSpacingRule:null}:{}) });
  }

  function layoutValue(value) {
    const separator=value.indexOf(',');
    const key=value.slice(0,separator), raw=value.slice(separator+1);
    if (key==='columns') return app.setLayout(columnPreset(app.currentLayout?.()??state.document.layout,raw));
    app.setLayout({ [key]:['lineNumbers','hyphens'].includes(key)?raw==='true':raw });
  }

  /**
   * @brief 将样式应用于选中文字或当前段落。
   * @param {string} value 快速样式或当前文档的样式标识。
   */
  function formatStyle(value) {
    if (!app.isEditable()) return;
    /// 字符样式写入文字标识，标题和其他段落样式写入段落标识。
    const {nativeStyles,layout}=state.document;
    const managed=layout.styleManagement;
    const style=managed?wordStyleChoices(nativeStyles,managed,ed().state.doc,true).find(item=>item.key===value):quickStyleDefinition(value,nativeStyles);
    if (!style) return;
    if (style.blocked) return notify('此样式受当前文档的格式限制。');
    if (style.type==='character'||style.run) {
      const id=style.id==='DefaultParagraphFont'?null:style.id;
      ed().chain().focus().setMark('textStyle',{wordRunStyleId:id}).removeEmptyTextStyle().run();
      return;
    }
    /// 修改过的段落样式接管导入时按样式计算的段落字体和对齐。
    const applied=managed?.entries?.[style.id];
    const properties=applied?{...(applied.align?{textAlign:null,wordDistributed:false}:{}),
      ...(applied.font?{wordParagraphFontSize:null,wordParagraphFonts:null}:{})}:{};
    if (/^h[1-6]$/.test(value)) {
      ed().chain().focus().setHeading({level:Number(value.slice(1))}).updateAttributes('heading',{
        paragraphStyle:null,wordStyleId:null,wordOutlineLevel:null,...properties,
      }).run();
    } else {
      const quick=quickStyleDefinition(value);
      /// 高级标题样式通过大纲级别保留导航和目录行为。
      ed().chain().focus().setParagraph().updateAttributes('paragraph',{
        paragraphStyle:quick?.id&&!quick.node&&!['normal','compact'].includes(value)?value:null,
        spaceAfter:value==='compact'?0:null,lineHeight:value==='compact'?1:null,
        wordStyleId:value==='normal'?null:style.id,wordOutlineLevel:Number.isInteger(style.outline)?style.outline+1:null,
        lineSpacingPoints:null,lineSpacingRule:null,...properties,
      }).run();
    }
  }

  /** @brief 通过样式命名对话框将选区格式写入当前文档的快速样式库。 */
  async function newQuickStyle() {
    /// 对话框确认时检查当前窗口仍可编辑。
    const editor=ed();
    if (!app.isEditable()) return;
    const label=await prompt('根据格式设置创建新样式','名称(N):','样式 1',{required:true});
    if (!label||ed()!==editor||!app.isEditable()) return;
    /// 草稿创建的样式与导入样式共享命名空间。
    if (state.document.layout.styleManagement&&wordStyleChoices(state.document.nativeStyles,state.document.layout.styleManagement,editor.state.doc,true)
      .some(style=>style.label.toLocaleLowerCase()===label.trim().toLocaleLowerCase())) return notify('请输入一个新的样式名称。');
    const definition=createQuickStyle(state.document.nativeStyles,label,editor);
    if (!definition) { notify('请输入一个新的样式名称。'); return; }
    /// 应用新定义并更新文档格式及样式窗格。
    state.document.nativeStyles=definition.xml;
    formatStyle(definition.id);
    app.markDirty();
    app.renderShell();
  }

  async function editStory(key) {
    const name=key==='header'?'页眉':'页脚';
    const value=await prompt(`编辑${name}`,`${name}文本`,state.document.layout[key],{ type:'textarea' });
    if(value!=null) app.setLayout({ [key]:value });
  }

  /**
   * @brief 使用字体对话框检查和应用当前选区的字符属性。
   * @param {string} focusField 可选的初始焦点字段。
   */
  async function fontDialog(focusField) {
    const editor=ed();
    const attrs=editor.getAttributes('textStyle');
    const activeFont=wordSelectionFont(editor);
    const effects=['bold','italic','underline','strike','subscript','superscript'];
    const active=Object.fromEntries(effects.map(mark=>[mark,editor.isActive(mark)]));
    /// 保留已有的下划线线型和颜色，供对话框预览和应用。
    const underline=editor.getAttributes('underline');
    const families=[...new Set([...fonts,...(state.installedFonts || [])])];
    const picked=await showFontDialog({...attrs,...activeFont,...active,font:activeFont.fontFamily==='DengXian'?fonts[0]:activeFont.fontFamily||fonts[0],
      underlineStyle:underline.style,underlineColor:underline.color,focusField,letterSpacing:attrs.letterSpacing??0,sample:selectedText(editor)},families);
    if (!picked || !app.isEditable() || ed()!==editor) return;
    const chain=editor.chain().focus().setFontFamily(fontName(picked.font)).setFontSize(`${fontSizePoints(picked.size)||11}pt`);
    for (const mark of effects) {
      if (picked[mark]) chain.setMark(mark,mark==='underline'?{style:picked.underlineStyle,color:picked.underlineColor}:{});
      else chain.unsetMark(mark);
    }
    if (picked.color) chain.setColor(picked.color);
    else chain.unsetColor();
    if (picked.letterSpacing!==undefined) chain.setMark('textStyle',{letterSpacing:picked.letterSpacing||null});
    chain.run();
  }

  /**
   * @brief 应用文字字体并记录最近使用的字体。
   * @param {string} value 已选定或输入的字体家族名。
   */
  function setFont(value) {
    /// 拒绝空白和 CSS 分隔符，保持已保存的字体名称可以安全重放。
    const name=fontName(String(value??'').trim());
    if (!name || /[;{}\r\n]/.test(name) || !change('setFontFamily',name)) return;
    const recent=(state.prefs.recentFonts || []).filter(font=>font.toLocaleLowerCase()!==name.toLocaleLowerCase());
    state.prefs.recentFonts=[name,...recent].slice(0,6);
    app.persistPreferences();
  }

  /**
   * @brief 应用中文字号或以磅为单位的数字字号。
   * @param {string|number} value 功能区传入的字号。
   */
  function setFontSize(value) {
    /// 成功解析后使用半磅精度更新选区。
    const points=fontSizePoints(value);
    if (points!==null) change('setFontSize',`${points}pt`);
  }

  /**
   * @brief 按字号梯级放大或缩小选区文字。
   * @param {number} direction 正数表示增大，负数表示减小。
   */
  function stepFontSize(direction) {
    /// 在预设梯级之外按比例调整，保留极小字号的一磅精度。
    const size=parseFloat(wordSelectionFont(ed()).fontSize)||11;
    const step=direction>0 ? ribbonFontSizes.find(value=>value>size) : ribbonFontSizes.findLast(value=>value<size);
    setFontSize(step ?? clamp(size+(size<5?direction:Math.max(1,Math.round(size*.1))*direction),1,1638));
  }

  async function paragraphDialog() {
    const attrs=selectionAttrs(ed());
    const values=await showParagraphDialog({...attrs,textDirection:attrs.direction||'ltr',widowControl:attrs.widowControl??true});
    if (!values) return;
    const { textDirection,...format }=values;
    applyParagraph({...format,direction:textDirection});
  }

  async function pageSetup(tab) {
    /// 记录本轮对话框的文档与编辑器，并使用正文实际继承的字体。
    const document=state.document;
    const editor=ed();
    const layout=document.layout;
    const current=app.currentLayout?.() ?? layout;
    const values=await showPageSetupDialog(current,{
      selectedTab:['pageLayout','paper','documentGrid'].includes(tab)?tab:'margins', selectedScope:(app.sectionCount?.()||1)>1?'section':'document',
      drawingGrid:current.drawingGrid||state.prefs.drawingGrid,showDrawingGrid:state.prefs.grid,
      documentLayout:layout,fontDefaults:{...wordNormalFont(document.nativeStyles),...layout.defaultTextFormat,
        ...layout.styleManagement?.entries?.Normal?.font},fontFamilies:state.installedFonts||[],
    });
    if (!values||ed()!==editor||state.document!==document||!app.isEditable()) return;
    /// 统一提交页面属性和已确认的绘图网格子窗口配置。
    const {top,right,bottom,left,setDefault,applyTo,drawingGridChoice,...format}=values;
    const patch={...format,margins:{ top:top*10,right:right*10,bottom:bottom*10,left:left*10 }};
    /// 页面网格字体也更新已存在的正文样式覆盖，两个入口共享当前正文的字号与字符间距。
    const management=layout.styleManagement;
    if (patch.defaultTextFormat&&management?.entries?.Normal?.font) {
      patch.styleManagement=wordStyleManagement({...management,entries:{...management.entries,
        Normal:{...management.entries.Normal,font:patch.defaultTextFormat},
      }});
    }
    if (drawingGridChoice) {
      patch.drawingGrid=drawingGridChoice.settings;
      state.prefs.grid=drawingGridChoice.visible;
      if (drawingGridChoice.setDefault) state.prefs.drawingGrid=drawingGridChoice.settings;
    }
    app.setLayout({...patch,applyTo});
    /// 记下确认的边距和装订参数，便于在布局图库再次应用。
    const {margins,multiplePages,gutter,gutterPosition}=patch;
    if (Object.keys(margins).some(side=>Math.abs(margins[side]-current.margins[side])>.05)||
        multiplePages!==current.multiplePages||gutter!==Number(current.gutter||0)||gutterPosition!==(current.gutterPosition||'left')) {
      state.prefs.lastMargins={margins,multiplePages,gutter,gutterPosition};
    }
    if (setDefault) {
      state.defaultLayout={...state.defaultLayout,...patch};
    }
    app.persistPreferences();
  }

  /**
   * @brief 应用主文档的文字方向和纸张方向。
   * @param {string} textDirection 选定的 OOXML 文字方向。
   * @param {string} [applyTo] 方向的应用范围。
   */
  function textDirection(textDirection,applyTo) {
    /// 横排与东亚竖排之间切换时随本机 Word 调整纸张方向。
    if (!['lrTb','tbRl','lrTbV'].includes(textDirection)) return;
    const current=app.currentLayout();
    const vertical=current.textDirection.startsWith('tb')||current.textDirection==='btLr';
    const rotates=vertical!==(textDirection==='tbRl');
    app.setLayout({textDirection,applyTo:applyTo||(app.sectionCount()>1?'section':'document'),
      ...(rotates?{orientation:textDirection==='tbRl'?'landscape':'portrait'}:{})});
  }

  /** @brief 打开主文档文字方向对话框并应用选定范围。 */
  async function textDirectionDialog() {
    /// 取消对话框时保留当前排版。
    const result=await showSectionTextDirectionDialog(app.currentLayout(),app.sectionCount()>1);
    if (result) textDirection(result.textDirection,result.applyTo);
  }

  /**
   * @brief 按光标或选区找到包含可断字字母的单词，插入用户选择的软连字符。
   * @returns {Promise<void>} 当前手动断字操作。
   */
  async function manualHyphenation() {
    /// 使用正文位置和事务保护，切换文档或编辑后会话中的位置不再使用。
    if (!app.isEditable()) return;
    const editor=ed();
    const doc=editor.state.doc;
    const selection=editor.state.selection;
    let firstCandidate;
    let candidate;
    doc.descendants((node,position)=>{
      if (candidate||!node.isText) return !candidate;
      for (const match of node.text.matchAll(/[\p{Script=Latin}]{4,}/gu)) {
        const from=position+match.index,to=from+match[0].length;
        /// 正文插入点后没有单词时允许从文首选择，明确选区始终优先。
        firstCandidate??={from,word:match[0]};
        if (to<=selection.from||(!selection.empty&&from>=selection.to)) continue;
        candidate={from,word:match[0]};
        break;
      }
      return false;
    });
    if (!selection.empty&&!candidate) return notify('选区没有可手动断字的单词。');
    candidate??=firstCandidate;
    if (!candidate) return notify('当前文档没有可手动断字的单词。');
    /// 避免在单词最前面或最后一个字母之后标记断点。
    const {from,word}=candidate;
    const options=Array.from({length:word.length-3},(_,index)=>{
      const offset=index+2;
      return [offset,word.slice(0,offset)+'-'+word.slice(offset)];
    });
    const answer=await dialog('手动断字',field('断字位置(H):','hyphenOffset',options[0][0],{options}),
      {accept:'是(Y)',cancel:'取消',className:'office-native-dialog office-hyphenation-dialog'});
    /// 页边距等根属性的同步不改变正文位置，复核正文后直接提交软连字符节点。
    if (!answer||ed()!==editor||!editor.state.doc.content.eq(doc.content)||!app.isEditable()) return;
    editor.chain().focus().insertContentAt(from+Number(answer.hyphenOffset),{type:'text',text:'\u00ad'}).run();
  }

  /** @brief 保存断字选项，按需要继续处理一个手动断字位置。 */
  async function hyphenationDialog() {
    /// 断字属于整份文档，统一更新各节的呈现与文档设置。
    const result=await showHyphenationDialog(state.document.layout);
    if (!result) return;
    app.setLayout({applyTo:'document',hyphens:Boolean(result.hyphens),hyphenateCaps:Boolean(result.hyphenateCaps),
      hyphenLimit:Number(result.hyphenLimit)||0});
    if (result.manual) await manualHyphenation();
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
    if (state.headerStory && app.insertStoryPicture) {
      await app.insertStoryPicture();
      return;
    }
    if (!app.isEditable()) return;
    const file=await desktop.image();
    if (!file) return;
    /// 插入或更改本地图像时使用当前分辨率和压缩偏好。
    const next=await decodeImage(file,state.prefs);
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

  /** @brief 新建一个完整书目来源并将原生引文插入当前正文。 */
  async function addCitation() {
    /// 主列表和当前列表的书目域共用唯一的标签。
    const document=state.document;
    const used=new Set([...state.sources,...(document.sources||[])].map(item=>item.tag));
    const entry=await showWordBibliographySource(state.citationStyle,null,used);
    if (!entry||document!==state.document||!app.isEditable()) return;
    state.sources.push(entry);
    document.sources=[...(document.sources||[]),entry];
    app.persistPreferences();
    citeSource(entry.tag);
  }

  /**
   * @brief 插入已登记来源所对应的可更新引文域。
   * @param {string} tag 来源的 Word 标记名称。
   */
  function citeSource(tag) {
    /// 文档书目保存引用使用的字段值，脱离本机主列表仍可完整读取。
    const sources=state.document.sources||[];
    const index=sources.findIndex(source=>source.tag===tag);
    if (index<0||!app.isEditable()) return;
    insert({type:'wordField',attrs:{instruction:`CITATION ${tag}`,value:formattedCitation(sources[index],state.citationStyle,index)}});
  }

  /** @brief 按当前书目刷新已存在的引文及书目域缓存。 */
  function refreshCitations() {
    /// 修改字段属性保留修订、字符格式和编辑器正常的历史处理。
    const editor=ed(),sources=state.document.sources||[];
    const transaction=editor.state.tr;
    editor.state.doc.descendants((node,pos)=>{
      if (node.type.name!=='wordField') return;
      const tag=citationTag(node.attrs.instruction);
      const index=sources.findIndex(item=>item.tag===tag);
      const value=index>=0?formattedCitation(sources[index],state.citationStyle,index):
        fieldName(node.attrs.instruction)==='BIBLIOGRAPHY'?sources.filter(item=>!item.placeholder)
          .map((item,entry)=>formattedBibliography(item,state.citationStyle,entry)).join('\n'):null;
      if (value!==null&&value!==node.attrs.value) transaction.setNodeMarkup(pos,undefined,{...node.attrs,value});
    });
    if (transaction.docChanged) editor.view.dispatch(transaction);
  }

  /** @brief 使用本机源管理器维护主列表和当前文档书目。 */
  async function manageSources() {
    /// 已在正文使用的来源保持可用，编辑后同步更新对应的缓存结果。
    const document=state.document;
    const current=document.sources||[];
    const cited=new Set();
    ed().state.doc.descendants(node=>{
      if (node.type.name==='wordField') {
        const tag=citationTag(node.attrs.instruction);
        if (tag) cited.add(tag);
      }
    });
    const result=await showWordBibliographyManager(state.sources,current,state.citationStyle,cited);
    if (!result||document!==state.document||!app.isEditable()) return;
    state.sources=result.master;
    document.sources=result.current;
    app.persistPreferences();
    if (JSON.stringify(current)!==JSON.stringify(result.current)) {
      refreshCitations();
      app.markDirty();
    }
  }

  /** @brief 创建可继续补录文献资料的离线引文占位符。 */
  async function citationPlaceholder() {
    /// 将占位符与当前文档的引文标识关联，文献资料保存在本机。
    const current=state.document;
    const value=await prompt('占位符名称','占位符名称(N):',`占位符${(current.sources?.length||0)+1}`,{required:true});
    if (!value?.trim()||current!==state.document||!app.isEditable()) return;
    const title=value.trim().slice(0,50);
    const tag='Source'+crypto.randomUUID().replaceAll('-','');
    current.sources=[...(current.sources||[]),normalizeBibliographySource({title,tag,placeholder:true})];
    citeSource(tag);
  }

  /**
   * @brief 根据当前文献来源及格式生成参考书目。
   * @param {string} format 标题文字或仅插入条目指令。
   */
  function bibliography(format='参考文献') {
    /// 使用当前选择的引用格式，并通过样式标识定位可更新的条目。
    const sources=(state.document.sources||[]).filter(source=>!source.placeholder);
    if (!sources.length) { notify('请先添加引文来源。'); return; }
    const value=sources.map((item,index)=>formattedBibliography(item,state.citationStyle,index)).join('\n');
    const entries={type:'paragraph',attrs:{wordStyleId:'Bibliography'},content:[{type:'wordField',attrs:{instruction:'BIBLIOGRAPHY',value}}]};
    if (format==='entries') insert(entries);
    else insert([heading(format),entries,paragraph()]);
  }

  /**
   * @brief 写入带原生行样式标识的索引或目录。
   * @param {string} title 标题。
   * @param {string} style Word 条目样式标识。
   * @param {object[]} entries 结果条目。
   * @param {boolean} update 更新已存在的目录。
   */
  function insertReferenceList(title,style,entries,update) {
    /// 原生索引与引文输出后提供普通段落，避免随后输入的正文继承结果样式。
    const rows=entries.map(entry=>({...entry,attrs:{...entry.attrs,wordStyleId:style}}));
    const instruction=fieldName(rows[0]?.content?.[0]?.attrs?.instruction);
    if (!update) { insert([heading(title),...rows,...(instruction?[paragraph()]:[])]); return; }
    const doc=ed().state.doc;
    /// INDEX 和 TOA 只替换匹配的结果域段落，保留相邻用户文字及其它标记。
    const onlyField=instruction==='INDEX'||instruction==='TOA';
    if (onlyField) {
      let position=null,original;
      doc.forEach((node,pos)=>{
        if (position!==null||node.childCount!==1||fieldName(node.firstChild?.attrs?.instruction)!==instruction) return;
        position=pos;
        original=node;
      });
      if (position!==null) {
        change('insertContentAt',{from:position,to:position+original.nodeSize},rows);
        return;
      }
    }
    /// 无结果域的旧版文档仍从原样式范围更新。
    let start=null,end=null,complete=false;
    doc.forEach((node,pos)=>{
      if (complete) return;
      if (node.attrs.wordStyleId===style) { start??=pos; end=pos+node.nodeSize; }
      else if (start!=null) complete=true;
    });
    if (start!=null) change('insertContentAt',{from:start,to:end},rows);
  }

  function setRecipients(input) {
    if (state.merge.preview) togglePreview();
    /// 匹配域对应当前表头，读入新的数据源时重新建立映射。
    const source=typeof input==='string'?recipients(input):input;
    if (!source?.records.length) return;
    Object.assign(state.merge,{source,headers:source.headers,records:source.records,index:0,fields:{}});
    if (state.merge.kind==='普通 Word 文档') state.merge.kind='信函';
    app.syncRibbon();
    notify(`已加载 ${state.merge.records.length} 位收件人。`);
  }

  /** @brief 读取所选文本或工作簿，将确定的工作表设置为当前合并数据源。 */
  async function loadRecipients() {
    /// 当多个窗口打开文档时，选择结果只更新开始操作的文档。
    const document=state.document;
    const file=await desktop.csv();
    if (!file||document!==state.document) return;
    if (file.kind!=='xlsx') {
      setRecipients(recipientsFromRows(parseCsv(decodeText(file.bytes),file.kind==='tsv'?'\t':',')));
      return;
    }
    /// 保留工作簿原始工作表顺序，并支持没有表头的区域。
    const sheets=mailWorksheets(file.bytes);
    if (!sheets.length) throw new Error('工作簿中没有可用的工作表。');
    const selected=await dialog('选择表格',field('表格(T):','sheet','0',{options:sheets.map((sheet,index)=>[String(index),sheet.name+'$']),rows:7})+
      checkbox('数据首行包含列标题(F)','headings',true),{className:'office-native-dialog word-mail-sheet-dialog'});
    if (!selected||document!==state.document) return;
    const rows=sheets[Number(selected.sheet)].rows();
    if (!selected.headings&&rows.length) rows.unshift(rows[0].map((_,index)=>`F${index+1}`));
    setRecipients(recipientsFromRows(rows));
  }

  /** @brief 将收件人窗口确认的排序、筛选及选中范围应用到当前合并。 */
  async function editRecipients() {
    /// 预览中的正文先恢复为模板，随后用重新选择的当前收件人预览。
    const merge=state.merge,source=merge.source;
    if (!source) return;
    const selected=await showWordMailRecipients(source);
    if (!selected||state.merge!==merge||merge.source!==source) return;
    const preview=merge.preview;
    if (preview) togglePreview();
    source.selected=selected;
    merge.records=selected.map(index=>source.records[index]);
    merge.index=0;
    if (preview&&merge.records.length) togglePreview();
    else app.renderShell();
  }

  function togglePreview() {
    const merge=state.merge;
    if (!merge.records.length) return;
    if (!merge.preview) merge.original=ed().getJSON();
    const restore=merge.preview;
    merge.preview=true;
    try { ed().commands.setContent(restore?merge.original:mergeRecord(merge.original,merge.records[merge.index],merge.index,new Map(),{records:merge.records}),{emitUpdate:false,errorOnInvalidContent:true}); }
    finally { merge.preview=!restore; }
    ed().setEditable(app.isEditable());
    app.renderShell();
  }

  function navigateRecipients(value) {
    const merge=state.merge;
    if(!merge.records.length) return;
    const index=value==='first'?0:value==='last'?merge.records.length-1:value.startsWith('index:')?Number(value.slice(6)):merge.index+Number(value);
    merge.index=clamp(index||0,0,merge.records.length-1);
    if (merge.preview) ed().commands.setContent(mergeRecord(merge.original,merge.records[merge.index],merge.index,new Map(),{records:merge.records}),{emitUpdate:false});
    app.renderShell();
  }

  /** @brief 打开收件人查找对话框并转到匹配记录。 */
  async function findRecipient() {
    /// 将查找范围限制到所选字段或数据源的全部字段。
    const {headers,records,index}=state.merge;
    if (!records.length) return;
    const data=await dialog('查找条目',field('查找内容(F)','query','',{required:true})+
      field('查找范围','column','',{options:[['','所有域'],...headers]}),{className:'office-native-dialog',accept:'查找下一个',cancel:'关闭'});
    if (!data || records!==state.merge.records) return;
    const columns=data.column?[data.column]:headers;
    const query=data.query.trim().toLocaleLowerCase();
    if (!query) return;
    /// 从下一条开始查找，末尾之后继续从首条记录查询。
    const order=Array.from({length:records.length},(_,offset)=>(index+offset+1)%records.length);
    const match=order.find(current=>columns.some(key=>String(records[current][key]).toLocaleLowerCase().includes(query)));
    if (match==null) { notify('找不到匹配的收件人。'); return; }
    navigateRecipients(`index:${match}`);
    if (!state.merge.preview) togglePreview();
  }

  /** @brief 选择具体收件人中的姓名、地址及邮政字段。 */
  async function matchMergeFields() {
    /// 用已有映射或常用表头初始化下拉选项。
    const {headers,records,index,fields={}}=state.merge;
    if (!records.length) return;
    const result=await showWordAddressMapping(headers,records[index],fields);
    if (result&&records===state.merge.records) state.merge.fields=result;
  }

  /**
   * @brief 根据预览的映射生成问候语或可继续更新的地址域。
   * @param {boolean} greeting 为真时插入单行问候语。
   */
  async function insertMailAddress(greeting) {
    /// 地址处理只涉及独立收件人字段，模板继续使用正常的邮件合并域。
    const {headers,fields,index,records}=state.merge;
    if (!records.length||!app.isEditable()) return;
    const mapping=wordAddressMapping(headers,fields);
    const result=await showWordAddressInsert(greeting,mapping,records[index]);
    if (!result||records!==state.merge.records||!app.isEditable()) return;
    const mergeField=name=>({type:'mergeField',attrs:{name}});
    const names=wordAddressName(result.name,mapping).flatMap((name,index)=>
      [...(index&&result.name!=='chinese'?[textNode(' ')]:[]),mergeField(name)]);
    if (greeting) {
      insert([...(result.opening?[textNode(result.opening)]:[]),...names,...(result.closing?[textNode(result.closing)]:[])]);
      return;
    }
    const address=[result.company&&mapping.company,...(result.postalAddress?[mapping.address,mapping.address2,mapping.city,mapping.state,mapping.postal]:[]),
      result.country&&mapping.country].filter(Boolean);
    const rows=[...(names.length?[{type:'paragraph',content:names}]:[]),...address.map(name=>({type:'paragraph',content:[mergeField(name)]}))];
    if (rows.length) insert(rows);
  }

  /** @brief 通过 Word 的检查模式校验模板字段和实际合并记录。 */
  async function checkMailMerge() {
    /// 使用当前实际的模板和活动数据，不更改原始文件或已选条目。
    const editor=ed(),merge=state.merge;
    if (!merge.records.length) return;
    const options=await dialog('检查并报告错误','<div class="word-update-directory word-merge-check-options">'+
      '<label><input type="radio" name="mode" value="simulate" checked>模拟合并并在新文档中报告错误(S)</label>'+
      '<label><input type="radio" name="mode" value="stop">完成合并，发生错误时暂停(P)</label>'+
      '<label><input type="radio" name="mode" value="report">完成合并并在新文档中报告错误(R)</label></div>',
    {className:'office-native-dialog'});
    if (!options||ed()!==editor||state.merge!==merge) return;
    const document=merge.preview?editor.schema.nodeFromJSON(merge.original):editor.state.doc;
    const invalid=new Set();
    document.descendants(node=>{
      const name=node.type.name==='mergeField'?node.attrs.name:node.type.name==='wordField'?wordMailRule(node.attrs.instruction)?.column:null;
      if (name&&name!=='记录编号'&&!merge.headers.includes(name)) invalid.add(name);
    });
    const failures=[...invalid].map(name=>`数据源中找不到合并域：${name}`);
    if (options.mode==='report'||options.mode==='simulate'&&failures.length) {
      const summary=makeDocument('合并错误报告',[heading('合并错误报告'),
        paragraph(`已检查 ${merge.records.length} 条记录，发现 ${failures.length} 个字段问题。`),...failures.map(value=>paragraph(value))]);
      if (options.mode==='report'&&!failures.length) return outputMerge('document');
      await app.openNewDocument(summary);
      return;
    }
    if (failures.length) { notify(failures[0]); return; }
    if (options.mode==='stop') await outputMerge('document');
    else notify(`已完成 ${merge.records.length} 条记录的合并检查。`);
  }

  /**
   * @brief 将当前选区或全文转换为简体或繁体中文，同时保留文字格式。
   * @param {string} direction 字符转换方向。
   */
  async function convertChinese(direction) {
    /// 使用离线词典，将文字节点按降序替换以保持原选区坐标。
    const editor=ed();
    if (!app.isEditable()) return;
    const model=await import('opencc-js');
    if (editor!==ed()||!app.isEditable()) return;
    const convert=model.default.Converter(direction==='traditional'?{from:'cn',to:'tw'}:{from:'tw',to:'cn'});
    const {doc,selection}=editor.state;
    const {from,to}=selection.empty?{from:0,to:doc.content.size}:selection;
    const edits=[];
    doc.nodesBetween(from,to,(node,pos)=>{
      if (!node.isText) return;
      const start=Math.max(from,pos),end=Math.min(to,pos+node.nodeSize);
      const text=node.text.slice(start-pos,end-pos);
      const next=convert(text);
      if (next!==text) edits.push({start,end,next,marks:node.marks});
    });
    const transaction=editor.state.tr;
    for (const entry of edits.reverse()) transaction.replaceWith(entry.start,entry.end,editor.schema.text(entry.next,entry.marks));
    if (transaction.docChanged) editor.view.dispatch(transaction);
  }

  /**
   * @brief 选择合并记录并打开新文档、保存副本或进入打印预览。
   * @param {string} destination 新文档、文件或打印的目标标识。
   */
  async function outputMerge(destination) {
    /// 默认选择全部记录，当前记录模式使用预览窗口的当前位置。
    const {records,index}=state.merge;
    if (!records.length) return;
    const editor=ed();
    const title=destination==='print'?'合并到打印机':'合并到新文档';
    const data=await dialog(title,`<fieldset class="office-fieldset word-merge-range"><legend>合并记录</legend>
      <label><input type="radio" name="selection" value="all" checked> 全部(A)</label>
      <label><input type="radio" name="selection" value="current"> 当前记录(C)</label>
      <div class="word-merge-custom"><label><input type="radio" name="selection" value="range"> 从(F):</label>
        <input name="from" type="number" min="1" max="${records.length}" value="1" aria-label="开始记录">
        <label for="merge-range-end">到(T):</label><input id="merge-range-end" name="to" type="number" min="1" max="${records.length}" value="${records.length}" aria-label="结束记录">
      </div></fieldset>`,{className:'office-native-dialog word-merge-dialog',setup(form) {
        /// 修改任一记录号时自动选中区间选项。
        form.oninput=event=>{ if (['from','to'].includes(event.target.name)) form.elements.selection.value='range'; };
      }});
    if (!data) return;
    if (ed()!==editor||state.merge.records!==records) return;
    const [first,last]=data.selection==='current'?[index,index+1]:data.selection==='range'?[Number(data.from)-1,Number(data.to)]:[0,records.length];
    const range=records.slice(first,last);
    if (!range.length) { notify('请选择有效的合并记录范围。'); return; }
    const content=state.merge.preview?state.merge.original:editor.getJSON();
    /// 沿实际规则处理次序收集要询问的条目，跳过记录无需输入。
    const limit=records.slice(0,last);
    const requests=new Map();
    const answers=new Map();
    const key=(code,index,rule)=>JSON.stringify([code,rule.once?0:index+1]);
    let requiresInput=false;
    editor.schema.nodeFromJSON(content).descendants(node=>{
      if (node.type.name==='wordField'&&/^(ASK|FILLIN)\b/i.test(node.attrs.instruction.trim())) requiresInput=true;
    });
    for (let index=first;requiresInput&&index<limit.length;) {
      const entries=[];
      const context={index,records:limit,answer(code,record,rule) {
        entries.push([key(code,record,rule),{record,rule}]);
      }};
      mergeRecord(content,limit[index],index,new Map(),context);
      if (!context.skipped) for (const [id,entry] of entries) if (!requests.has(id)) requests.set(id,entry);
      index=context.index+1;
    }
    for (const [id,{record,rule}] of requests) {
      /// “只提示一次”共享回答，其余问询按照实际收件人分别保存。
      /// 本机邮件合并的输入框显示当前应用和对应记录。
      const response=await prompt(rule.once?productName:`${productName} · 记录 ${record+1}`,
        rule.question||'输入合并内容',rule.fallback);
      if (response===null||ed()!==editor||state.merge.records!==records) return;
      answers.set(id,response);
    }
    const merged=mergeDocuments({...state.document,content,mailMergeKind:state.merge.kind},range,first,
      (code,index,rule)=>answers.get(key(code,index,rule)));
    if (destination==='file') return app.fileTask(()=>app.saveDocument({ force:true,title:merged.title,content:merged.content,source:merged,update:false }));
    return app.openNewDocument(merged,{showPrint:destination==='print'});
  }

  function selectRevision(direction) {
    /// 导航采用与审阅窗格一致的筛选条件。
    const list=visibleRevisions(state,ed());
    if (!list.length) { notify('此文档暂无符合显示条件的修订。'); return; }
    const offset=ed().state.selection.from;
    const current=list.findIndex(item=>item.id===state.activeRevisionId);
    const item=current>=0?list[(current+Math.sign(Number(direction))+list.length)%list.length]:
      Number(direction)<0 ? list.findLast(entry=>entry.from!=null&&entry.from<offset)||list.at(-1) : list.find(entry=>entry.from!=null&&entry.from>offset)||list[0];
    state.activeRevisionId=item.id;
    if (item.from!=null) selectContent(item.from,item.to);
    app.openPane('revisions');
    if (item.reference) void inspectReferenceRevision(item.id);
  }

  /**
   * @brief 展示批注、注释或页眉页脚的两侧版本供审阅。
   * @param {string} id 当前修订标识。
   */
  async function inspectReferenceRevision(id) {
    const item=revisions(ed()).find(entry=>entry.id===id)?.reference;
    if (!item) return;
    /// 预览与窗格上的接受和拒绝指向同一条变化。
    state.activeRevisionId=id;
    await dialog(comparisonLabels[item.category],`<div class="word-reference-versions">
      ${[['原文档',item.before],['修订的文档',item.after]].map(([title,version])=>{
        const rich=version?.content?.length?wordComparisonFragment(ed(),version.content):'';
        return `<section><h3>${title}</h3>${rich||`<p>${h(wordReferenceSummary(version))}</p>`}</section>`;
      }).join('')}
      </div>`,{accept:null,cancel:'关闭',className:'office-native-dialog word-reference-dialog'});
  }

  function revise(value, currentOnly) {
    if (!app.isEditable()) return;
    const [method,wanted,after]=value.split(',');
    /// 跳过配对修订的两处正文之间没有更改的段落。
    const list=currentOnly?revisions(ed()):[];
    const selected=currentOnly?(wanted?list.find(item=>item.id===wanted):list.find(item=>item.id===state.activeRevisionId)||
      list.find(item=>item.ranges.some(({from,to})=>ed().state.selection.from>=from&&ed().state.selection.from<=to))):null;
    if (currentOnly&&!selected) { notify('请先选择一处修订。'); return; }
    const affected=after==='visible'?visibleRevisions(state,ed()).reduce((count,item)=>
      count+Number(Boolean(applyRevisions(ed(),method==='keep',item.id))),0):applyRevisions(ed(),method==='keep',selected?.id);
    state.activeRevisionId='';
    if (!affected) notify('此文档暂无修订。');
    if (after==='stop') { state.tracking=false; app.renderShell(); }
    if (affected && after==='next') selectRevision(1);
    app.updatePane();
  }

  /**
   * @brief 创建自动目录或正文中的手动目录段落。
   * @param {string} [type] 目录模板标识。
   * @param {object} [settings] 自定义目录设置。
   */
  function insertDirectory(type,settings) {
    /// 手动目录以 Word 目录样式保存可直接修改的段落。
    if (type==='manual') {
      const entries=Array.from({length:3},(_,index)=>({...paragraph('',{wordStyleId:`TOC${index+1}`,indentLeft:14*index}),
        content:[textNode(`键入章标题(第 ${index+1} 级)`),{type:'wordTocTab',attrs:{leader:'dot'}},textNode(String(index+1))]}));
      insert([paragraph('目录',{wordStyleId:'TOCHeading'}),...entries,paragraph()]);
      return;
    }
    insert([{type:'tableOfContents',attrs:{settings:wordDirectorySettings(settings||{title:type==='automatic2'?'内容':'目录'})}},paragraph()]);
  }

  /** @brief 打开实际目录设置并更新当前已有目录或插入新目录。 */
  async function customizeDirectory() {
    /// 以同一文档树和位置作为应用目标，确认前保持原目录。
    const editor=ed(),doc=editor.state.doc;
    let target;
    doc.forEach((node,pos)=>{if (!target&&node.type.name==='tableOfContents') target={node,pos};});
    const settings=await showWordDirectoryDialog(target?.node.attrs.settings);
    if (!settings||editor!==ed()||doc!==editor.state.doc||!app.isEditable()) return;
    if (target) editor.view.dispatch(editor.state.tr.setNodeMarkup(target.pos,undefined,{settings}));
    else insertDirectory('custom',settings);
  }

  /**
   * @brief 将邮件条件规则插入当前模板。
   * @param {string} [kind] Word 的条件域类型。
   */
  async function insertMailCondition(kind='IF') {
    /// 条件规则只能读取当前数据源中实际存在的字段。
    const headers=state.merge.headers;
    if (!headers.length||!app.isEditable()) return;
    const answer=await showWordMergeCondition(headers,kind);
    if (!answer||state.merge.headers!==headers||!headers.includes(answer.column)||!app.isEditable()) return;
    const instruction=wordMailCondition(kind,answer);
    const label=({IF:'如果…那么…否则',NEXTIF:'下一记录条件',SKIPIF:'跳过记录条件'})[kind];
    insert({type:'wordField',attrs:{instruction,value:`«${label}»`}});
  }

  /**
   * @brief 保存带书签、提问或默认文字的原生邮件域。
   * @param {string} kind ASK、FILLIN 或 SET 的域类型。
   */
  async function insertMailPrompt(kind) {
    /// 根据域类型组织实际参数，默认文字用于当前离线数据预览。
    const owner=state.document;
    const bookmark=kind==='FILLIN'?'':field('书签(B):','bookmark','',{required:true});
    const question=kind==='SET'?'':field('提示(P):','question','',{required:true});
    const result=await dialog('插入 Word 域: '+kind,bookmark+question+
      field(kind==='SET'?'赋值(V):':'默认文字(D):','fallback','')+
      (kind==='SET'?'':checkbox('只提示一次(O)','once',false)),{className:'office-native-dialog'});
    if (!result||owner!==state.document||!app.isEditable()) return;
    const quote=value=>JSON.stringify(String(value||'').slice(0,1500));
    const tag=result.bookmark?.trim()||'';
    if (kind!=='FILLIN'&&!/^[\p{L}_][\p{L}\p{N}_]{0,39}$/u.test(tag)) return notify('请输入有效的 Word 书签名。');
    const instruction=kind==='SET'?`SET ${tag} ${quote(result.fallback)}`:
      `${kind}${kind==='ASK'?' '+tag:''} ${quote(result.question)} \\d ${quote(result.fallback)}${result.once?' \\o':''}`;
    insert({type:'wordField',attrs:{instruction,value:kind==='FILLIN'?(result.fallback||'«填充»'):`«${kind}»`}});
  }

  /**
   * @brief 在词库窗格查询词语并显示本机结果。
   * @param {string} text 待查询的文字。
   */
  async function queryThesaurus(text) {
    /// 按最新一次输入应用查询结果，切换文档时丢弃陈旧的查询。
    const term=String(text||'').trim().slice(0,80);
    const owner=state.document;
    const active={term,loading:Boolean(term),result:[]};
    state.thesaurus=active;
    app.openPane('thesaurus');
    if (!term) return;
    const result=await desktop.thesaurus(term,state.prefs.language);
    if (owner!==state.document||active!==state.thesaurus) return;
    Object.assign(active,{loading:false,result});
    app.updatePane();
  }

  const tables = tableActions(app);
  return {
    ...tables,
    ...pictureActions(app),
    ...fieldActions(app),
    ...wordEquationActions(app),
    ...wordInkActions(app),
    ...wordContentControlActions(app),
    ...objectActions(app),
    ...smartArtActions(app),
    ...chartActions(app),
    ...wordModelActions(app),
    ...referenceIndexActions(app,getBookmarks,insertReferenceList),
    mark: value => { if (['bold','italic','underline','strike','subscript','superscript'].includes(value)) change('toggleMark',value); },
    /** @brief 直接设置下划线线型，保留常规按钮的开关行为。 */
    underlineStyle: value => {
      /// 选择线型时保留单独设置的下划线颜色。
      if (value === 'none') change('unsetMark','underline');
      else if (wordUnderlineStyle(value)===value) change('setMark','underline',{
        style:value,color:wordUnderlineColor(ed().getAttributes('underline').color),
      });
    },
    /** @brief 插入文字效果组合，或移除指定的单项效果。 */
    textEffect: value => {
      /// 预设与已有轮廓、阴影、映像及发光可以组合为一个标记。
      const previous=ed().getAttributes('wordTextEffect').effect;
      const effect=wordTextEffect(selectedTextEffect(value,previous));
      if (effect) change('setMark','wordTextEffect',{effect});
      else change('unsetMark','wordTextEffect');
    },
    /** @brief 应用所选项目符号样式。 */
    bulletStyle: value => setListStyle('bulletList',value),
    /** @brief 应用所选编号样式。 */
    numberingStyle: value => setListStyle('orderedList',value),
    /** @brief 分别应用 Word 的普通对齐和分散对齐方式。 */
    align: value => {
      if (!app.isEditable()) return;
      const distributed=value==='distributed';
      ed().chain().focus().setTextAlign(distributed?'justify':value)
        .updateAttributes('paragraph',{wordDistributed:distributed}).updateAttributes('heading',{wordDistributed:distributed}).run();
    },
    /** @brief 主按钮使用最近选择的项目符号，已存在时关闭列表。 */
    bulletList: () => ed().isActive('bulletList') ? change('toggleBulletList') : setListStyle('bulletList',state.ribbonLists?.bulletList?.style || 'disc',state.ribbonLists?.bulletList?.symbol,state.ribbonLists?.bulletList?.alignment,state.ribbonLists?.bulletList?.image,state.ribbonLists?.bulletList?.font),
    /** @brief 主按钮使用最近选择的编号，已存在时关闭列表。 */
    orderedList: () => ed().isActive('orderedList') ? change('toggleOrderedList') : setListStyle('orderedList',state.ribbonLists?.orderedList?.style || '1',null,state.ribbonLists?.orderedList?.alignment),
    defineBullet,defineNumbering,setNumberingValue,listLevel:setListLevel,multilevelStyle:setMultilevelStyle,defineMultilevel,twoLines,fitText,mergeCharacters,verticalMix,applyBulletRecord,
    paragraphBorder:value=>applyParagraphBorder(value),paragraphBorderDialog,
    listDepth: value => change(value==='sink'?'sinkListItem':'liftListItem','listItem'),
    setFont,setFontSize,
    /// 功能区按钮使用同一组字号梯级；Ctrl+] / Ctrl+[ 使用精确 1 磅步进。
    growFont: () => stepFontSize(1),
    shrinkFont: () => stepFontSize(-1),
    stepFontByPoint: delta => {
      if (!app.isEditable()) return;
      const size = parseFloat(wordSelectionFont(ed()).fontSize) || 11;
      setFontSize(clamp(Math.round((size + Number(delta || 0)) * 2) / 2, 1, 1638));
    },
    toggleSpecialUnderline: style => {
      if (!app.isEditable()) return;
      const activeStyle = ed().isActive('underline') ? ed().getAttributes('underline').style : null;
      if (activeStyle === style) change('unsetMark', 'underline');
      else change('setMark', 'underline', { style, color: wordUnderlineColor(ed().getAttributes('underline').color) });
    },
    toggleTextFlag: flag => {
      if (!app.isEditable() || !['caps', 'smallCaps'].includes(flag)) return;
      const cur = Boolean(ed().getAttributes('textStyle')[flag]);
      const patch = { [flag]: cur ? null : true };
      if (!cur && flag === 'caps') patch.smallCaps = null;
      if (!cur && flag === 'smallCaps') patch.caps = null;
      change('setMark', 'textStyle', patch);
    },
    cycleLetterCase: () => {
      if (!app.isEditable() || !ed()) return;
      const editor = ed();
      let { from, to, empty } = editor.state.selection;
      if (empty) {
        const word = resolveWordRangeAt(editor.state.doc, from, state.prefs?.language || 'zh-CN');
        if (word.to <= word.from) return;
        from = word.from;
        to = word.to;
        editor.commands.setTextSelection({ from, to });
      }
      const text = editor.state.doc.textBetween(from, to, '\n');
      if (!text) return;
      const upper = text.toLocaleUpperCase();
      const lower = text.toLocaleLowerCase();
      const title = lower.replace(/\b\p{L}/gu, c => c.toUpperCase());
      const next = text === lower ? title : text === upper ? lower : upper;
      editor.chain().focus().insertContentAt({ from, to }, next).setTextSelection({ from, to: from + next.length }).run();
    },
    clearFormat: () => { if (app.isEditable()) ed().chain().focus().unsetAllMarks().clearNodes().run(); },
    clearCharacterFormat: () => { if (app.isEditable()) ed().chain().focus().unsetAllMarks().run(); },
    clearParagraphFormat: () => {
      if (!app.isEditable()) return;
      applyParagraph({
        textAlign: 'left',
        wordDistributed: false,
        indentLeft: null,
        indentRight: null,
        firstLine: null,
        spaceBefore: null,
        spaceAfter: null,
        spaceBeforeLines: null,
        spaceAfterLines: null,
        lineHeight: null,
        lineSpacingPoints: null,
        lineSpacingRule: null,
        shade: null,
        paragraphBorders: null,
        keepNext: null,
        keepLines: null,
        pageBreakBefore: null,
      });
    },
    hangingIndent: direction => {
      if (!app.isEditable()) return;
      const step = 2 * (parseFloat(wordSelectionFont(ed()).fontSize) || 11);
      const attrs = selectionAttrs(ed());
      const curLeft = Number(attrs.indentLeft) || 0;
      const curFirst = Number(attrs.firstLine) || 0;
      const curHang = curFirst < 0 ? Math.abs(curFirst) : 0;
      const nextHang = clamp(curHang + Math.sign(Number(direction)) * step, 0, 300);
      const baseLeft = Math.max(0, curLeft - curHang);
      applyParagraph({
        indentLeft: nextHang > 0 ? baseLeft + nextHang : (baseLeft || null),
        firstLine: nextHang > 0 ? -nextHang : null,
      });
    },
    formatPainter: () => {
      if (!app.isEditable() || !ed()) return;
      const now = performance.now();
      const isDoubleClick = now - lastFormatPainterClickAt < 380;
      lastFormatPainterClickAt = now;

      if (formatCopy && !formatCopy.keyboardOnly) {
        if (isDoubleClick && !formatCopy.locked) {
          formatCopy.locked = true;
          setPainterCursorState(true);
          notify('已锁定格式刷，可连续刷选多处文字（按 Esc 退出）。');
          return;
        }
        formatCopy = null;
        setPainterCursorState(false);
        return;
      }

      formatCopy = {
        marks: ed().state.selection.$from.marks().filter(mark => !['commentAnchor', 'revision', 'link', 'aiChange'].includes(mark.type.name)),
        attrs: selectionAttrs(ed()),
        locked: isDoubleClick,
        keyboardOnly: false,
      };
      setPainterCursorState(true);
      notify(isDoubleClick ? '已锁定格式刷，可连续刷选多处（按 Esc 退出）。' : '已复制格式，请在正文中单击或拖选目标文字即刻应用。');
    },
    copyFormat: () => {
      if (!app.isEditable() || !ed()) return;
      formatCopy = {
        marks: ed().state.selection.$from.marks().filter(mark => !['commentAnchor', 'revision', 'link', 'aiChange'].includes(mark.type.name)),
        attrs: selectionAttrs(ed()),
        locked: true,
        keyboardOnly: true,
      };
      notify('已复制所选格式 (Ctrl+Shift+V 应用格式)。');
    },
    pasteFormatOrPlain: () => {
      if (!app.isEditable()) return;
      if (formatCopy) {
        applyStoredFormatToSelection();
        return;
      }
      void app.dispatch('pasteText');
    },
    applyFormatPainterOnMouseUp: () => {
      if (!formatCopy || formatCopy.keyboardOnly) return false;
      const ok = applyStoredFormatToSelection();
      if (ok && !formatCopy.locked) {
        formatCopy = null;
        setPainterCursorState(false);
      }
      return ok;
    },
    cancelFormatPainter: () => {
      formatCopy = null;
      setPainterCursorState(false);
    },
    isFormatPainterActive: () => Boolean(formatCopy && !formatCopy.keyboardOnly),
    clipboardPane: () => { clipboardMode=!clipboardMode; app.openPane(clipboardMode?'clipboard':''); },
    fontDialog, paragraphDialog, pageSetup, lineNumberMode,
    columnsDialog:async()=>{
      const result=await showColumnsDialog(app.currentLayout?.()??state.document.layout,app.sectionCount?.()||1);
      if (result) app.setLayout(result);
    },
    suppressLineNumbers:()=>applyParagraph({suppressLineNumbers:!selectionAttrs(ed()).suppressLineNumbers}),
    style:formatStyle, stylesPane:()=>app.openPane('styles'), newQuickStyle,
    fontColor:value=>applyColor('fontColor',value), underlineColor:value=>applyColor('underlineColor',value), highlight:value=>applyColor('highlight',value), shade:value=>applyColor('shade',value), pageColor:value=>applyColor('pageColor',value),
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
    paragraphValue, layoutValue, textDirection, textDirectionDialog, hyphenationDialog, manualHyphenation,
    /** @brief 切换整份文档的自动断字标记。 */
    hyphenationMode:mode=>{
      /// 手动软连字符保留在文本中，自动模式只更新文档级设置。
      app.setLayout({applyTo:'document',hyphens:mode==='auto'});
    },
    /** @brief 列表中调整级别，普通段落中调整左缩进。 */
    indent: amount => {
      /// 列表优先使用编辑器的嵌套操作，保持项目之间的结构。
      if (ed().isActive('listItem')) { change(Number(amount)>0?'sinkListItem':'liftListItem','listItem'); return; }
      /// 普通段落按两个当前字号字符调整缩进量。
      const step=2*(parseFloat(wordSelectionFont(ed()).fontSize)||11);
      applyParagraph({ indentLeft:clamp((selectionAttrs(ed()).indentLeft||0)+Math.sign(Number(amount))*step,0,300) });
    },
    /** @brief 在行距菜单中切换段前或段后的常用间距。 */
    paragraphSpacing: value => {
      const attrs=selectionAttrs(ed());
      if (value==='before') applyParagraph({spaceBefore:Number(attrs.spaceBefore)>0?0:12});
      if (value==='after') applyParagraph({spaceAfter:attrs.spaceAfter===0?12:0});
    },
    /** @brief 将所选文字的字符缩放比例写入 Word 文档。 */
    characterScale: async value => {
      /// “其他”通过对话框读取自定义百分比。
      if (value==='other') value=await prompt('字符缩放','缩放比例(%)',ed().getAttributes('textStyle').textScale || 100,{type:'number',min:1,max:600,step:1});
      if (value===null) return;
      const scale=Number(value);
      if (Number.isFinite(scale) && scale>=1 && scale<=600) change('setMark','textStyle',{textScale:scale});
    },
    firstLine: () => applyParagraph({ firstLine:selectionAttrs(ed()).firstLine?0:21 }),
    sort:sortParagraphs,
    pageBreak: kind => insert([{ type:'pageBreak',attrs:{kind:kind||'page'} },paragraph()]),
    blankPage: () => insert([{type:'pageBreak'},paragraph(),{type:'pageBreak'},paragraph()]),
    hardBreak: () => change('setHardBreak'), horizontal: () => change('setHorizontalRule'),
    /** @brief 插入清除两侧浮动对象的文字环绕换行符。 */
    wrappingBreak:()=>{
      /// 使用段内节点保留环绕属性和光标位置。
      change('insertContent',{type:'hardBreak',attrs:{wordBreakClear:'all'}});
    },
    cover: key => change('insertContentAt',0,[paragraph(key==='title'?state.document.title:'',{paragraphStyle:'title',textAlign:'center'}),paragraph('',{textAlign:'center'}),{type:'pageBreak'}]),
    tableOp: operation => {
      if (operation==='splitCell') return tables.tableSplitCells();
      if (['addRowBefore','addRowAfter','addColumnBefore','addColumnAfter','deleteColumn','deleteRow','deleteTable','mergeCells','toggleHeaderRow'].includes(operation)) change(operation);
    },
    picture:addPicture, openObject:addPicture, screenImage:()=>{notify('可先用系统截图工具截图，再在文档中粘贴图片。');},
    shape: index=>insert({type:'image',attrs:shape(Number(index))}),
    imageAlt: async () => { const value=await prompt('替换文字','描述',activeImage().alt||''); if(value!=null)change('updateAttributes','image',{alt:value}); },
    link: () => setLink(),
    unsetLink: () => change('unsetMark', 'link'),
    openContextLink: url => {
      if (!url) return;
      if (String(url).startsWith('#')) document.getElementById(String(url).slice(1))?.scrollIntoView({ block: 'center' });
      else desktop.openLink(url).catch(() => {});
    },
    crossReference: () => setLink('cross'), bookmark: makeBookmark,
    header:()=>editStory('header'), footer:()=>editStory('footer'),
    setStory:key=>app.setLayout(buildRichHeaderFooterPatch(app.currentLayout(), {
      kind: key, variant: 'default', text: '', rightText: '', divider: false, pageNumber: false, includeChapter: false, clearLogo: true,
    })),
    pageNumber:key=>app.setLayout({pageNumber:key==='none'?'':key}),
    pageNumberFormatDialog: async () => {
      const cur = app.currentLayout();
      const hasStart = cur.pageNumberStart != null && Number.isFinite(Number(cur.pageNumberStart));
      const res = await dialog('页码格式',
        field('编号格式(F)', 'fmt', cur.pageNumberFormat || 'decimal', {
          options: [
            ['decimal', '1, 2, 3, ...'],
            ['upperRoman', 'I, II, III, ...'],
            ['lowerRoman', 'i, ii, iii, ...'],
            ['upperLetter', 'A, B, C, ...'],
            ['lowerLetter', 'a, b, c, ...'],
          ],
        }) +
        field('页码编号', 'mode', hasStart ? 'start' : 'continue', {
          options: [
            ['continue', '续前节(C)'],
            ['start', '起始页码(A)'],
          ],
        }) +
        field('起始页码值', 'startVal', hasStart ? cur.pageNumberStart : 1, numberInput(0, 9999, 1)),
        { className: 'office-native-dialog' }
      );
      if (!res) return;
      app.setLayout({
        pageNumberFormat: res.fmt || 'decimal',
        pageNumberStart: res.mode === 'start' ? Math.max(0, Math.trunc(Number(res.startVal) || 1)) : null,
      });
    },
    artWord: async value => { const text=await prompt('编辑艺术字文字','文字',''); if(text)insertText(text,[{type:'textStyle',attrs:{fontSize:'28pt',color:value}},{type:'bold'}]); },
    insertTitle:()=>insertText(state.document.title),
    dropCap: async () => {
      if (!app.isEditable()) return;
      const editor = ed();
      const { doc, selection, schema } = editor.state;
      const $from = selection.$from;
      let blockIdx = $from.depth >= 1 ? $from.index(0) : 0;
      const topBlocks = [];
      doc.forEach((n, off) => topBlocks.push({ node: n, pos: off }));
      if (!topBlocks[blockIdx]) return;

      // 识别当前段落是否已是 OOXML 单字首字下沉框，或其紧随的正文段落
      let frameEntry = null;
      let bodyEntry = null;
      if (topBlocks[blockIdx].node.attrs?.wordDropCap && [...topBlocks[blockIdx].node.textContent.trim()].length <= 2 && topBlocks[blockIdx + 1]?.node.type.name === 'paragraph') {
        frameEntry = topBlocks[blockIdx];
        bodyEntry = topBlocks[blockIdx + 1];
      } else if (blockIdx > 0 && topBlocks[blockIdx - 1].node.attrs?.wordDropCap && [...topBlocks[blockIdx - 1].node.textContent.trim()].length <= 2) {
        frameEntry = topBlocks[blockIdx - 1];
        bodyEntry = topBlocks[blockIdx];
      } else {
        bodyEntry = topBlocks[blockIdx];
      }
      const cur = frameEntry?.node.attrs?.wordDropCap || bodyEntry?.node.attrs?.wordDropCap || null;
      const res = await dialog('首字下沉',
        field('位置', 'mode', cur?.mode || 'drop', {
          options: [
            ['none', '无(N)'],
            ['drop', '下沉(D)'],
            ['margin', '悬挂(M)'],
          ],
        }) +
        field('下沉行数(L)', 'lines', cur?.lines || 3, numberInput(1, 10, 1)) +
        field('距正文(X) (磅)', 'hSpace', cur?.hSpace ?? 4, numberInput(0, 72, 0.5)),
        { className: 'office-native-dialog' }
      );
      if (!res || !app.isEditable() || ed() !== editor) return;

      if (res.mode === 'none') {
        if (frameEntry && bodyEntry && frameEntry !== bodyEntry) {
          const dropChar = frameEntry.node.textContent;
          const firstInlineMarks = bodyEntry.node.firstChild?.isText ? bodyEntry.node.firstChild.marks : [];
          const mergedChildren = [];
          if (dropChar) mergedChildren.push(schema.text(dropChar, firstInlineMarks));
          bodyEntry.node.forEach(ch => mergedChildren.push(ch));
          const mergedPara = schema.nodes.paragraph.create({ ...bodyEntry.node.attrs, wordDropCap: null, paragraphStyle: null }, mergedChildren);
          const tr = editor.state.tr.replaceWith(frameEntry.pos, bodyEntry.pos + bodyEntry.node.nodeSize, mergedPara);
          editor.view.dispatch(tr);
        } else {
          applyParagraph({ wordDropCap: null, paragraphStyle: null });
        }
        return;
      }

      const dcSpec = {
        mode: res.mode === 'margin' ? 'margin' : 'drop',
        lines: clamp(Math.round(Number(res.lines) || 3), 1, 10),
        hSpace: clamp(Number(res.hSpace) || 0, 0, 72),
      };
      const baseSample = bodyEntry.node.firstChild?.isText ? bodyEntry.node.firstChild : frameEntry?.node.firstChild;
      const sampleTs = baseSample?.marks?.find(m => m.type.name === 'textStyle')?.attrs || {};
      const bodyPt = frameEntry && bodyEntry.node.firstChild?.isText
        ? (parseFloat(bodyEntry.node.firstChild.marks.find(m => m.type.name === 'textStyle')?.attrs?.fontSize) || 12)
        : (parseFloat(sampleTs.fontSize) || 12);
      const dropPt = Math.round(bodyPt * dcSpec.lines * 1.05 * 2) / 2;

      if (frameEntry && bodyEntry && frameEntry !== bodyEntry) {
        const chText = frameEntry.node.textContent || 'A';
        const oldMarks = frameEntry.node.firstChild?.marks || [];
        const nextTs = schema.marks.textStyle.create({ ...(oldMarks.find(m => m.type.name === 'textStyle')?.attrs || {}), fontSize: `${dropPt}pt` });
        const nextMarks = nextTs.addToSet(oldMarks);
        const updatedFrame = schema.nodes.paragraph.create(
          { ...frameEntry.node.attrs, wordDropCap: dcSpec, spaceBefore: 0, spaceAfter: 0, firstLine: null },
          [schema.text(chText, nextMarks)],
        );
        editor.view.dispatch(editor.state.tr.replaceWith(frameEntry.pos, frameEntry.pos + frameEntry.node.nodeSize, updatedFrame));
      } else if (bodyEntry?.node.isTextblock) {
        const fullChars = [...bodyEntry.node.textContent.trimStart()];
        if (!fullChars.length) return;
        if (fullChars.length === 1) {
          applyParagraph({ wordDropCap: dcSpec });
          return;
        }
        let stripped = false;
        let leadChar = '';
        let leadMarks = [];
        const restChildren = [];
        bodyEntry.node.forEach(ch => {
          if (!stripped && ch.isText && ch.text.trim()) {
            const trimmedLead = ch.text.replace(/^\s+/, '');
            const glyphs = [...trimmedLead];
            leadChar = glyphs[0];
            leadMarks = ch.marks;
            stripped = true;
            const remain = glyphs.slice(1).join('');
            if (remain) restChildren.push(schema.text(remain, ch.marks));
          } else if (stripped || !ch.isText || ch.text.trim()) {
            restChildren.push(ch);
          }
        });
        if (!leadChar) return;
        const dropTs = schema.marks.textStyle.create({ ...(leadMarks.find(m => m.type.name === 'textStyle')?.attrs || {}), fontSize: `${dropPt}pt` });
        const dropMarks = (schema.marks.bold ? schema.marks.bold.create().addToSet(dropTs.addToSet(leadMarks)) : dropTs.addToSet(leadMarks));
        const frameNode = schema.nodes.paragraph.create(
          { wordDropCap: dcSpec, spaceBefore: 0, spaceAfter: 0, firstLine: null },
          [schema.text(leadChar, dropMarks)],
        );
        const restNode = bodyEntry.node.type.create(
          { ...bodyEntry.node.attrs, wordDropCap: null, firstLine: null },
          restChildren,
        );
        const tr = editor.state.tr.replaceWith(bodyEntry.pos, bodyEntry.pos + bodyEntry.node.nodeSize, [frameNode, restNode]);
        editor.view.dispatch(tr);
      }
    },
    signature: async () => { const text=await prompt('签名设置','建议的签名人',''); if(text)insert([paragraph('____________________________'),paragraph(text,{paragraphStyle:'caption'})]); },
    insertText, moreSymbol:async()=>{ const value=await prompt('符号','字符','');if(value)insertText(value); },
    /** @brief 应用页边距预设和对应的对称页设置。 */
    marginPreset:key=>{
      /// 对称预设使用内外侧边距，其他预设恢复普通页边距。
      if (key==='custom'&&state.prefs.lastMargins) return app.setLayout(state.prefs.lastMargins);
      if (!Object.hasOwn(marginPresets,key)) return;
      const layout=app.currentLayout();
      const multiplePages=key==='mirror'?'mirror':layout.multiplePages==='mirror'?'normal':layout.multiplePages;
      app.setLayout({margins:marginPresets[key],multiplePages});
    },
    /** @brief 确认后将当前设计方案保存为新文档的默认设置。 */
    defaultStyle:async()=>{
      /// 默认设计只在用户确认后持久化。
      /// 在当前应用内确认是否更新新文档的默认主题和格式。
      if (!await dialog(productName,'<p>将当前主题和文档格式设置为所有新文档的默认设置。</p>',{className:'office-native-dialog'})) return;
      state.defaultLayout={...state.document.layout,header:'',footer:'',watermark:'',pageNumber:''};
      app.persistPreferences();
      notify('当前版式已设为新文档的默认值。');
    },
    pageBorder,
    watermark:async()=>{const value=await prompt('印刷水印','文字',state.document.layout.watermark);if(value!=null)app.setLayout({watermark:value});},
    insertToc:insertDirectory,customToc:customizeDirectory,
    updateToc:async()=>{
      if (!app.isEditable()) return;
      const editor=ed();
      const groups=directoryRanges(editor.state.doc);
      if (groups.length) {
        const update=await dialog('更新目录','<div class="word-update-directory"><label><input type="radio" name="selection" value="pages" checked>只更新页码(P)</label>'+
          '<label><input type="radio" name="selection" value="entire">更新整个目录(E)</label></div>',{className:'office-native-dialog word-update-directory-dialog'});
        if (!update||ed()!==editor||!app.isEditable()) return;
        refreshDirectory(editor,directoryRanges(editor.state.doc),getHeadings(editor.state.doc,9),position=>state.document.dirty?app.pageAt(position):null,update.selection==='entire');
      }
      notify(`目录已更新，共 ${getHeadings(editor.state.doc,3).length} 个标题。`);
    },
    removeToc:()=>{
      if(!app.isEditable())return;
      const tx=ed().state.tr, positions=[];
      let manual=false;
      ed().state.doc.forEach((node,pos)=>{
        /// 手动目录标题和连续的目录样式条目构成一个整体。
        manual=node.attrs.wordStyleId==='TOCHeading'||manual&&/^TOC[1-9]$/.test(node.attrs.wordStyleId||'');
        if (node.type.name==='tableOfContents'||node.attrs.wordToc||manual) positions.push([pos,pos+node.nodeSize]);
      });
      for(const [from,to] of positions.reverse())tx.delete(from,to);
      if(tx.docChanged)ed().view.dispatch(tx);
    },
    newComment:()=>newNote('comment'), footnote:()=>newNote('footnote'), endnote:()=>newNote('endnote'), notes:()=>app.openPane('notes'),
    /** @brief 按菜单指定的类型和方向查找相邻的注释。 */
    nextNote:(value='footnote,1')=>{
      /// 中文脚注与尾注各自按文档顺序导航。
      const [kind,direction]=value.split(',');
      navigateNotes(direction,kind);
    },
    footnoteSettings,comments:()=>app.openPane(state.side==='comments'?'':'comments'),deleteComment:()=>removeNote(),deleteComments,commentNavigate:navigateNotes,
    goNote, removeNote,
    editNote:async id=>{
      const note=state.document.notes.find(item=>item.id===id);
      if(!note||!app.isEditable())return;
      const value=await prompt('编辑备注','内容',note.text,{type:'textarea',required:true});
      if(value?.trim()){note.text=value; app.markDirty(); app.updatePane(); app.schedulePagination?.();}
    },
    resolveNote:id=>{const note=state.document.notes.find(item=>item.id===id);if(note&&app.isEditable()){note.resolved=!note.resolved;app.markDirty();app.updatePane();}},
    citation:addCitation,citationPlaceholder,sources:manageSources,citeSource,bibliography,
    /** @brief 应用新的书目样式并更新文档中已经插入的书目及引文。 */
    citationStyle:value=>{
      if (!app.isEditable()) return;
      state.citationStyle=bibliographyStyle(value);
      state.document.citationStyle=state.citationStyle;
      refreshCitations();
      app.markDirty();
    },
    /** @brief 根据当前题注文本生成或更新表目录。 */
    tableIndex:update=>{
      /// 为每条题注生成可供后续更新的目录段落。
      const titles=[];
      ed().state.doc.descendants(node=>{if(node.attrs.paragraphStyle==='caption'&&shownText(node))titles.push(shownText(node));});
      if(titles.length)insertReferenceList('题注目录','TableofFigures',titles.map(text=>paragraph(text)),update==='update');
      else notify('请先插入题注。');
    },
    /** @brief 应用与当前模板对应的邮件合并类型。 */
    mergeType:arg=>{
      /// 普通 Word 文档恢复合并模板自身的内容，解除当前数据源。
      if (arg==='普通 Word 文档') {
        if (state.merge.preview) togglePreview();
        Object.assign(state.merge,{source:null,headers:[],records:[],index:0,fields:{}});
      }
      state.merge.kind=arg;
      app.syncRibbon();
    },
    loadRecipients,
    /** @brief 从可编辑的本地地址表加载新的合并数据源。 */
    newRecipients:async()=>{
      /// 防止在其他文档里提交原窗口键入的地址。
      const document=state.document;
      const value=await showWordAddressList();
      if (value&&document===state.document) setRecipients(value);
    },
    recipients:editRecipients,
    insertField:name=>insert({type:'mergeField',attrs:{name}}),
    /** @brief 打开合并域选择后插入有效的数据字段。 */
    insertDefaultField:async()=>{
      /// 下拉菜单和主按钮共用数据源字段。
      const {headers}=state.merge;
      if (!headers.length) return;
      const name=await showWordMergeField(headers,state.merge.fields);
      if (state.merge.headers===headers&&name) insert({type:'mergeField',attrs:{name}});
    },
    insertNamedField:async()=>{const name=await prompt('插入合并域','字段名','',{required:true});if(name)insert({type:'mergeField',attrs:{name}});},
    /** @brief 保存 Word 原生记录编号、序列及下一条记录域。 */
    recordNumber:()=>insert({type:'wordField',attrs:{instruction:'MERGEREC',value:'«合并记录编号»'}}),
    mergeSequence:()=>insert({type:'wordField',attrs:{instruction:'MERGESEQ',value:'«合并序列编号»'}}),
    mergeNextRecord:()=>insert({type:'wordField',attrs:{instruction:'NEXT',value:'«下一记录»'}}),
    mergeCondition:insertMailCondition,mergePrompt:insertMailPrompt,
    highlightFields:()=>{state.merge.highlighted=!state.merge.highlighted;app.renderShell();},
    matchMergeFields,findRecipient,
    addressBlock:()=>insertMailAddress(false),greeting:()=>insertMailAddress(true),
    mergePreview:togglePreview, mergeNavigate:navigateRecipients,
    checkMerge:checkMailMerge,
    finishMerge:()=>outputMerge('document'), saveMerge:()=>outputMerge('file'),
    /** @brief 在独立的合并文档中预览并打印实际的收件人结果。 */
    printMerge:()=>outputMerge('print'),
    envelope:async()=>{const text=await prompt('信封','收件人地址','',{type:'textarea'});if(text)insert(lines(text).map(value=>paragraph(value,{textAlign:'center'})));},
    /** @brief 按中文信封的顺序插入邮编、收件人和发件人信息。 */
    chineseEnvelope:async()=>{
      /// 双方信息各自保留独立的段落和对齐方式。
      const data=await dialog('中文信封',field('收件人邮政编码','postcode','')+field('收件人姓名','name','',{required:true})+
        field('收件人地址','address','',{type:'textarea',required:true})+field('发件人姓名和地址','sender','',{type:'textarea'}),
      {className:'office-native-dialog'});
      if (data) insert([paragraph(data.postcode),...lines(data.address).map(line=>paragraph(line,{textAlign:'center'})),paragraph(data.name,{textAlign:'center'}),
        ...lines(data.sender).map(line=>paragraph(line,{textAlign:'right'}))]);
    },
    labels:async()=>{const value=await prompt('标签','每张标签的文字','');if(value)insert({type:'table',content:Array.from({length:6},()=>({type:'tableRow',content:Array.from({length:3},()=>({type:'tableCell',content:[paragraph(value)]}))}))});},
    /** @brief 将第一张标签的布局同步到当前标签表其余单元格。 */
    updateMergeLabels:()=>{
      /// 在同一事务中更新表内标签，保持表格分行分列结构。
      if (!app.isEditable()||state.merge.kind!=='标签') return;
      const doc=ed().state.doc;
      let table=null;
      doc.forEach((node,pos)=>{ if (!table&&node.type.name==='table') table={node,pos}; });
      const sample=table?.node.firstChild?.firstChild?.content;
      if (!sample) { notify('请先创建标签表。'); return; }
      const cells=[];
      table.node.descendants((node,pos)=>{
        if (!['tableCell','tableHeader'].includes(node.type.name)) return;
        const from=table.pos+pos+2;
        cells.push([from,from+node.content.size]);
        return false;
      });
      const transaction=ed().state.tr;
      for (const [from,to] of cells.slice(1).reverse()) transaction.replaceWith(from,to,sample);
      if (transaction.docChanged) ed().view.dispatch(transaction);
    },
    /** @brief 切换当前文档的修订记录开关。 */
    tracking:()=>{
      /// 从关闭状态启用修订时选中默认人员范围。
      state.tracking=!state.tracking;
      if (state.tracking&&state.trackingMode==='off') state.trackingMode='everyone';
      app.renderShell();
    },
    startReview:()=>{state.tracking=true;app.setMode('print');}, reviewView:value=>{state.review=value;app.renderShell();},
    /** @brief 更新修订开关及下拉菜单中的活动状态。 */
    trackingMode:value=>{
      /// 记录菜单状态及后续输入的修订标志。
      state.tracking=value!=='off';
      state.trackingMode=value;
      app.renderShell();
    },
    /** @brief 切换一类审阅标记的显示状态。 */
    reviewFlag:key=>{
      /// 页面和审阅窗格同时刷新。
      if (Object.hasOwn(state.reviewFlags,key)) state.reviewFlags[key]=!state.reviewFlags[key];
      app.renderShell();
    },
    /** @brief 按所选审阅者筛选批注和修订。 */
    reviewAuthor:name=>{
      /// 星号菜单项恢复所有审阅者。
      state.reviewAuthor=name==='*'?'':name;
      app.renderShell();
    },
    /** @brief 使用标记下拉中的气球模式显示活动修订。 */
    reviewBalloons:value=>{
      /// 内嵌视图恢复正文范围，全量或格式视图使用右侧的批注框。
      if (!['all','inline','format'].includes(value)) return;
      state.reviewBalloons=value;
      if (value==='inline') {
        if (state.side==='reviewBalloons') app.openPane('');
      } else app.openPane('reviewBalloons');
      app.renderShell();
    },
    /** @brief 打开并布置垂直或水平审阅窗格。 */
    revisions:direction=>{
      /// 默认复用当前窗格方向。
      if (direction) state.reviewPane=direction;
      app.openPane('revisions');
      app.renderShell();
    },
    /** @brief 设置审阅显示模式与显示类别。 */
    reviewOptions:async()=>{
      /// 预填当前文档的标记设置，确认后应用至当前窗口。
      const current=state.document;
      const data=await showWordReviewOptions(state);
      if (!data||current!==state.document) return;
      state.reviewFlags={...state.reviewFlags,content:Boolean(data.content),format:Boolean(data.format)};
      state.inkHidden=!data.ink;
      state.reviewBalloons=data.balloons;
      state.prefs.reviewAppearance=data.appearance;
      state.prefs.author=data.author;
      app.persistPreferences();
      if (data.pane!=='off') {
        state.reviewPane=data.pane;
        app.openPane('revisions');
      } else if (data.balloons==='all'&&revisions(ed()).length) app.openPane('reviewBalloons');
      else if (state.side==='revisions'||state.side==='reviewBalloons'&&data.balloons==='inline') app.openPane('');
      app.renderShell();
    },
    convertChinese,
    /** @brief 从简繁转换窗口选择转换方向。 */
    chineseConvertDialog:async()=>{
      /// 选定的转换方向直接交给当前本机转换词典。
      const result=await dialog('中文简繁转换','<div class="word-update-directory">'+
        '<label><input type="radio" name="direction" value="traditional" checked>简体中文转换为繁体中文(S)</label>'+
        '<label><input type="radio" name="direction" value="simplified">繁体中文转换为简体中文(T)</label></div>',
        {className:'office-native-dialog word-chinese-convert-dialog'});
      if (result) await convertChinese(result.direction);
    },
    /** @brief 删除整份文档中的墨迹对象，保持同一事务及可撤消历史。 */
    removeReviewInk:async()=>{
      /// 删除操作作用于仍在活动中的同一文档。
      if (!app.isEditable()) return;
      const editor=ed(),owner=state.document;
      /// 当前应用显示墨迹清理的确认窗口。
      const result=await dialog(productName,'<p>删除文档中的所有墨迹。</p>',{className:'office-native-dialog'});
      if (!result||owner!==state.document||editor!==ed()||!app.isEditable()) return;
      const layers=[];
      editor.state.doc.descendants((node,pos)=>{
        if (node.type.name==='wordInk') layers.push([pos,pos+node.nodeSize]);
      });
      const transaction=editor.state.tr;
      for (const [from,to] of layers.reverse()) transaction.delete(from,to);
      if (transaction.docChanged) editor.view.dispatch(transaction);
    },
    revisionNavigate:selectRevision,applyRevisions:value=>revise(value,false),applySelectedRevision:value=>revise(value,true),
    compare:()=>app.fileTask(()=>showWordComparison(app)),
    /** @brief 保留原审阅者并合并两份版本。 */
    combineComparison:()=>app.fileTask(()=>showWordComparison(app,'combine')),
    inspectReferenceRevision,
    /** @brief 在当前比较窗口打开原始或修订文档的只读预览。 */
    compareSources:value=>{
      /// 隐藏源文档后恢复审阅列表，源文件仍可随时查看。
      if (!state.document.comparisonSources) return;
      state.comparisonSourceView=value;
      app.openPane(value==='hide'||state.document.showComparisonSources?'revisions':'comparisonSources');
    },
    /** @brief 从合并窗口收起源文档，保留审阅列表和结果正文。 */
    hideComparisonSources:()=>{
      state.comparisonSourceView='hide';
      app.updatePane();
    },
    /** @brief 打开本地限制编辑窗格。 */
    restrict:()=>app.openPane(state.side==='editingRestriction'?'':'editingRestriction'),
    /** @brief 从当前窗格确认是否启用文档级只读保护。 */
    startEditingProtection:async()=>{
      /// 从可编辑状态提交本地文档保护，切换文档时放弃草稿。
      const document=state.document;
      if (state.restricted||!app.isEditable()) return;
      const choice=await dialog('启动强制保护','<div class="word-update-directory"><label><input type="radio" checked>只读保护</label></div>',
        {className:'office-native-dialog'});
      if (!choice||state.document!==document||!app.isEditable()) return;
      app.setLayout({editRestriction:'readOnly',applyTo:'document'});
      state.restricted=true;
      ed().setEditable(app.isEditable());
      app.renderShell();
    },
    /** @brief 解除当前文档的只读编辑限制。 */
    stopEditingProtection:()=>{
      /// 文档级保护和受保护视图使用各自的状态。
      if (!state.restricted) return;
      state.restricted=false;
      app.setLayout({editRestriction:null,applyTo:'document'});
      ed().setEditable(app.isEditable());
      app.renderShell();
    },
    proof:()=>app.openPane('proof'), accessibility:()=>app.openPane('accessibility'),
    /** @brief 将选中或键入的词语交给本地同义词库。 */
    thesaurus:()=>queryThesaurus(selectedText(ed())),
    thesaurusSearch:()=>queryThesaurus(document.querySelector('.word-thesaurus-search input')?.value),
    synonymReplace:value=>insertText(value),
    language:async()=>{const value=await choice('语言','校对语言',Object.entries(languageLabels),state.prefs.language); if(value)app.setPreference('language',value);},
    /** @brief 使用系统安装的本地语音朗读选区或正文。 */
    readAloud:()=>{
      if(!window.speechSynthesis){notify('系统语音服务当前不可用。');return;}
      if(speechSynthesis.speaking){speechSynthesis.cancel();return;}
      const text=selectedText(ed())||ed().getText();if(!text.trim())return;
      /// 优先选择同一语言变体，其次使用同语种的本机发音。
      const language=state.prefs.language.toLowerCase();
      const voices=speechSynthesis.getVoices().filter(item=>item.localService);
      const voice=voices.find(item=>item.lang.toLowerCase()===language)||
        voices.find(item=>item.lang.toLowerCase().split('-')[0]===language.split('-')[0]);
      if(!voice){notify('当前语种尚未安装本地朗读语音。');return;}
      const utterance=new SpeechSynthesisUtterance(text);
      utterance.voice=voice;
      utterance.lang=voice.lang;
      speechSynthesis.speak(utterance);
    },
    /** @brief 启动页的帮助窗口和关于窗口显示当前产品名称。 */
    help:()=>state.open?app.openPane('help'):dialog(`${productName} 帮助`,shortcutTable(),{accept:null,cancel:'关闭'}),
    about:()=>dialog(`关于 ${productName}`,`<img src="./ai-word-logo.png" width="64" height="64" alt=""><p><strong>${h(productName)}</strong></p><p>版本 ${h(version)}</p><p>支持 Word 文档（DOCX）、本机编辑和 PDF 输出。</p>`,{accept:null,cancel:'关闭'}),
  };
}

/** @file word-comparison-dialog.js
 *  @brief 提供 Word 文档来源选择、高级比较设置和源文档预览。
 */
import {DOMSerializer} from '@tiptap/pm/model';
import DOMPurify from 'dompurify';
import {checkbox,dialog} from './dialogs.js';
import {escapeHtml as h} from './model.js';
import {icon,menuItems} from './ui.js';
import {compareWordDocuments,wordComparisonDefaults} from './word-comparison.js';
import {combineWordDocuments} from './word-combine-revisions.js';
import './word-comparison.css';

/** @brief 与桌面 Word 一致的比较选项顺序和助记键。 */
const comparisonFields=[
  [['插入和删除','content'],['移动(V)','move'],['批注(N)','comments'],['格式(F)','format'],['大小写更改(G)','case'],['空格(P)','spaces']],
  [['表格(A)','table'],['页眉和页脚(H)','stories'],['脚注和尾注(D)','notes'],['文本框(X)','textbox'],['域(S)','field']],
];

/** @brief 比较窗口中的小号系统文件夹图形，使用独立颜色保持浏览按钮的清晰度。 */
const compareFolderIcon='<svg viewBox="0 0 16 16" aria-hidden="true"><path fill="#d5af66" d="M1 5h5l1.5-2H14v9H1z"/>'+
  '<path fill="#ffe5a6" stroke="#c3a269" stroke-width=".55" d="M2 7h13l-2.1 5.1H1.4z"/><path d="M2.3 7h11" stroke="#fff6df"/></svg>';

/**
 * @brief 生成比较下拉菜单及比较结果中的源文档子菜单。
 * @param {string} key 当前菜单标识。
 * @param {object} state 当前窗口。
 * @returns {string} 带说明文字的审阅命令。
 */
export function comparisonMenu(key,state) {
  /// 源文档命令仅应用于由两份源文件生成的比较结果。
  const hasSources=Boolean(state.document.comparisonSources);
  if (key==='compareMenu') return menuItems([
    {label:'比较(C)...',action:'compare',glyph:'Files',detail:'比较文档的两个版本\n(精确比较)。'},
    {label:'合并(M)...',action:'combineComparison',glyph:'FileStack',detail:'将多位作者的修订组\n合到一个文档中。'},
    null,{label:'显示源文档(S)',menu:'compareSources',glyph:'PanelsTopLeft',disabled:!hasSources},
  ]);
  if (key!=='compareSources'||!hasSources) return '';
  return menuItems([['hide','隐藏源文档'],['original','显示原文档'],['revised','显示修订的文档'],['both','显示两份文档']].map(([mode,label])=>
    ({label,action:'compareSources',arg:mode,active:(state.comparisonSourceView||'hide')===mode})));
}

/**
 * @brief 显示可展开的比较窗口，再生成独立的比较结果文档。
 * @param {object} app 当前窗口、编辑器和桌面文件桥接。
 * @param {string} [mode='compare'] 比较或保留多位作者的合并模式。
 * @returns {Promise<boolean>} 成功打开比较结果时为真。
 */
export async function showWordComparison(app,mode='compare') {
  const {state,desktop}=app;
  const editor=app.editor;
  const combine=mode==='combine';
  /// 以应用的审阅默认值初始化比较项，已选择的比较设置优先。
  const previous={...wordComparisonDefaults,move:state.prefs.reviewAppearance?.trackMoves!==false,
    format:state.prefs.reviewAppearance?.trackFormat!==false,...(combine?state.wordCombineSettings:state.wordComparisonSettings)};
  const selected={original:'',revised:''};
  const records=new Map();
  const author=state.prefs.author||'作者';
  const marker=combine?'将未标记的更改标记为':'将更改标记为';
  const sources=[['original','原文档(O)',`${marker}(E)${combine?':':''}`],['revised','修订的文档(R)',`${marker}(B)${combine?':':''}`]];
  /// 当前文档包括尚未保存的编辑；磁盘选项在执行比较前按需加载。
  if (state.open&&!state.protectedView) records.set('current',{...state.document,
    content:state.headerStory||state.merge.preview?state.document.content:editor.getJSON()});
  const recent=state.recent.slice(0,12).filter(item=>item.path!==state.document.path&&item.path!==state.document.source);
  const sourceMarkup=sources.map(([key,label,authorLabel])=>`<div class="word-compare-file">
    <label for="compare-${key}">${label}</label><div class="word-compare-chooser">
      <select id="compare-${key}" data-compare-choice="${key}"><option value=""></option>
        ${records.has('current')?`<option value="current">${h(state.document.title)}（当前文档）</option>`:''}
        ${recent.map((item,index)=>`<option value="recent:${index}">${h(item.name)}</option>`).join('')}</select>
      <button type="button" data-compare-file="${key}" aria-label="浏览${key==='original'?'原文档':'修订的文档'}" title="浏览">${compareFolderIcon}</button>
    </div><label class="word-compare-author"><span>${authorLabel}</span><input name="${key}Author" maxlength="120" disabled></label>
    </div>`).join('');
  const flags=comparisonFields.map(column=>`<div>${column.map(([label,key])=>checkbox(label,key,
    key==='content'||previous[key]===true,!Object.hasOwn(wordComparisonDefaults,key))).join('')}</div>`).join('');
  const radio=(label,name,value)=>`<label><input type="radio" name="${name}" value="${value}" ${previous[name]===value?'checked':''}>${label}</label>`;
  const body=`<div class="word-compare-file-grid">${sourceMarkup}
    <button type="button" class="word-compare-swap" data-compare-swap title="交换原文档和修订的文档" aria-label="交换原文档和修订的文档" disabled>${icon('ArrowLeftRight')}</button>
    </div><div class="dialog-actions word-compare-actions"><div class="dialog-left-actions"><button type="button" data-compare-more aria-expanded="false" aria-controls="word-compare-options">更多(M) &gt;&gt;</button></div>
    <button type="submit" value="accept" class="primary-button" disabled>确定</button><button type="button" data-action="dismissDialog">取消</button></div>
    <div id="word-compare-options" class="word-compare-options" hidden><fieldset><legend>比较设置</legend><div class="word-compare-flags">${flags}</div></fieldset>
    <fieldset><legend>显示修订</legend><div class="word-compare-display"><div>修订的显示级别：${radio('字符级别(C)','unit','character')}${radio('字词级别(W)','unit','word')}</div>
    <div>修订的显示位置：${radio('原文档(T)','destination','original')}${radio('修订后文档(I)','destination','revised')}${radio('新文档(U)','destination','new')}</div></div></fieldset></div>`;
  const title=combine?'合并文档':'比较文档';
  const result=await dialog(title,body,{className:`office-native-dialog word-compare-dialog${combine?' word-combine-dialog':''}`,accept:null,cancel:null,setup:form=>{
    /// 对话框异步打开文件时，保留本次选择和可用状态。
    const combos=[...form.querySelectorAll('[data-compare-choice]')];
    const okay=form.querySelector('[value="accept"]');
    const swap=form.querySelector('[data-compare-swap]');
    const authors={original:form.elements.namedItem('originalAuthor'),revised:form.elements.namedItem('revisedAuthor')};
    const sync=()=>{
      /// 单独启用对应作者输入，并在两个来源不同后开放比较。
      for (const [key,input] of Object.entries(authors)) {
        input.disabled=!selected[key];
        if (!input.disabled&&!input.value) input.value=author;
        if (input.disabled) input.value='';
      }
      swap.disabled=!selected.original&&!selected.revised;
      okay.disabled=!selected.original||!selected.revised||selected.original===selected.revised;
    };
    const more=form.querySelector('[data-compare-more]');
    const details=form.querySelector('#word-compare-options');
    more.onclick=()=>{
      /// 展开高级项目时保持选择区和按钮顺序。
      details.hidden=!details.hidden;
      more.textContent=details.hidden?'更多(M) >>':'<< 更少(L)';
      more.setAttribute('aria-expanded',String(!details.hidden));
    };
    const help=document.createElement('button');
    help.type='button';
    help.className='word-compare-help';
    help.setAttribute('aria-label',`${title}帮助`);
    help.textContent='?';
    /// 对话框内显示离线操作说明，并保留已选文档及比较设置。
    const helpText=document.createElement('p');
    helpText.className='word-compare-help-text';
    helpText.hidden=true;
    helpText.setAttribute('role','status');
    helpText.textContent=combine?'选择本地原文档和修订文档。通过“更多”设置修订的显示位置，再确认合并。':
      '选择本地原文档和修订文档。通过“更多”选择比较项目、显示级别和结果位置，再确认比较。';
    help.onclick=()=>{helpText.hidden=!helpText.hidden;help.setAttribute('aria-expanded',String(!helpText.hidden));};
    help.setAttribute('aria-expanded','false');
    form.querySelector('.dialog-title').insertBefore(help,form.querySelector('.dialog-title button'));
    form.querySelector('.dialog-body').prepend(helpText);
    const choices=new Map();
    const choose=(key,value,name)=>{
      /// 新浏览到的文件加入两个组合框，交换时仍能通过同一标识选中。
      if (name&&!choices.has(value)) {
        choices.set(value,name);
        for (const combo of combos) combo.add(new Option(name,value));
      }
      selected[key]=value;
      combos.find(combo=>combo.dataset.compareChoice===key).value=value;
      sync();
    };
    for (const combo of combos) combo.onchange=()=>choose(combo.dataset.compareChoice,combo.value);
    for (const browse of form.querySelectorAll('[data-compare-file]')) browse.onclick=async()=>{
      const key=browse.dataset.compareFile;
      browse.disabled=true;
      try {
        const record=await desktop.comparisonFile(key);
        if (!record||!form.contains(browse)||!form.closest('dialog').open) return;
        if (record.protection) throw new Error('请先在文档窗口中打开此文件并启用编辑。');
        const id=`file:${record.path}`;
        /// PDF 和其他本地文档都在取得完整正文后加入对照。
        records.set(id,await app.decodeRecord(record));
        if (!form.contains(browse)||!form.closest('dialog').open) return;
        choose(key,id,record.name);
      } catch (error) { app.report(error); }
      finally { browse.disabled=false; }
    };
    swap.onclick=()=>{
      /// 文档和对应的修订作者交换到另一列。
      const {original,revised}=selected;
      const {original:first,revised:second}=authors;
      const [left,right]=[first.value,second.value];
      choose('original',revised);
      choose('revised',original);
      [first.value,second.value]=[right,left];
    };
    form.onsubmit=event=>{ if (okay.disabled) event.preventDefault(); };
  }});
  if (!result||!selected.original||!selected.revised||selected.original===selected.revised) return false;

  /**
   * @brief 从当前、浏览或最近文档载入完整的比较快照。
   * @param {string} key 当前来源列。
   * @returns {Promise<object>} 与当前编辑器结构一致的来源文档。
   */
  async function readSource(key) {
    const id=selected[key];
    let source=records.get(id);
    if (!source&&id.startsWith('recent:')) {
      const entry=recent[Number(id.slice(7))];
      const record=await desktop.openRecent(entry.path);
      if (!record||record.protection) throw new Error('请先在文档窗口中打开此文件并启用编辑。');
      source=await app.decodeRecord(record);
    }
    /// 统一源文件的可选属性和编辑器默认属性，避免把来源差异记成格式变化。
    if (!source) throw new Error('无法读取所选的比较文档。');
    return {...source,content:editor.schema.nodeFromJSON(source.content).toJSON()};
  }

  const [original,revised]=await Promise.all([readSource('original'),readSource('revised')]);
  const options={...result};
  for (const key of Object.keys(wordComparisonDefaults)) if (typeof wordComparisonDefaults[key]==='boolean') options[key]=result[key]==='on';
  if (combine) state.wordCombineSettings=options;
  else state.wordComparisonSettings=options;
  let output=combine?combineWordDocuments(original,revised,options):compareWordDocuments(original,revised,options);
  if (output.conflicts?.length) {
    /// 重叠替换按来源明确取舍，其他位置的各位作者均保留。
    const pick=await dialog('合并文档',`<p>发现 ${output.conflicts.length} 处相互冲突的修订。请选择这些位置采用的来源。</p>
      <div class="word-combine-conflict"><label><input type="radio" name="source" value="original">原文档　${h(original.title)}</label>
      <label><input type="radio" name="source" value="revised" checked>修订的文档　${h(revised.title)}</label></div>`,{className:'office-native-dialog'});
    if (!pick) return false;
    if (pick.source==='original') output=combineWordDocuments(original,revised,{...options,conflictPreference:'original'});
  }
  const {document:comparison,count}=output;
  if (!count) { app.notify(combine?'所选文档中没有可合并的修订。':'所选比较项目没有发现差异。'); return false; }
  /// 只读原件供当前比较窗口显示，生成结果无需更改两个来源文件。
  comparison.comparisonSources={original:{title:original.title,content:original.content},revised:{title:revised.title,content:revised.content}};
  if (combine) comparison.showComparisonSources=true;
  return app.openNewDocument(comparison,{pane:'revisions'});
}

/**
 * @brief 绘制一个或两个源文件的只读正文。
 * @param {object} app 当前比较窗口。
 * @returns {string} 包含真实图片、段落和表格的预览。
 */
export function wordComparisonSources(app) {
  /// 源文档复用编辑器的 DOM 序列化，省去另外两套可编辑实例。
  const sources=app.state.document.comparisonSources;
  if (!sources) return '';
  const view=app.state.comparisonSourceView;
  const keys=view==='both'?['original','revised']:[view];
  return keys.filter(key=>Object.hasOwn(sources,key)).map(key=>{
    const source=sources[key];
    return `<section class="word-compare-source"><header><strong>${key==='original'?'原文档':'修订的文档'}</strong> · ${h(source.title)}</header>
      <div class="word-compare-source-content">${wordComparisonFragment(app.editor,source.content.content)}</div></section>`;
  }).join('');
}

/**
 * @brief 使用完整字体、页码和图片显示比较片段的只读内容。
 * @param {object} editor 当前模式的文档编辑器。
 * @param {object[]} blocks 正文或页眉页脚中的节点。
 * @returns {string} 安全的预览 HTML。
 */
export function wordComparisonFragment(editor,blocks) {
  /// 已嵌入的三维图形保留栅格预览，预览节点无需复制二进制网格。
  const schema=editor.schema,serializer=DOMSerializer.fromSchema(schema),element=document.createElement('div');
  try {
    element.append(serializer.serializeFragment(schema.nodeFromJSON({type:'doc',content:blocks}).content));
    for (const model of element.querySelectorAll('[data-model-glb]')) model.removeAttribute('data-model-glb');
    return DOMPurify.sanitize(element.innerHTML);
  } catch { return ''; }
}

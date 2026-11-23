/**
 * @file word-reference-dialogs.js
 * @brief 目录预览、脚注与尾注的原生窗口及可确认的设置。
 */
import { checkbox, dialog, field, pageOptionsDialog } from './dialogs.js';
import { normalizeNoteSettings, noteFormats, notePositions, noteRestartModes } from './word-notes.js';
import { wordDirectoryFormats, wordDirectoryLeaders, wordDirectorySettings } from './word-toc.js';

/**
 * @brief 生成目录的打印与网页预览。
 * @param {object} settings 窗口当前的目录设置。
 * @param {boolean} web 是否预览可点击的网页样式。
 * @returns {string} 供窗口即时更新的示例内容。
 */
function directoryPreview(settings,web) {
  /// 网页预览使用链接样式，打印预览显示实际前导符及页码对齐设置。
  return Array.from({length:Math.min(settings.levels,6)},(_,index)=>{
    const text=`标题 ${index+1}`;
    const showPage=settings.pageNumbers&&!(web&&settings.hyperlinks);
    return `<div class="word-toc-line" style="--word-toc-level:${index}">
      <span class="${web&&settings.hyperlinks?'word-directory-link':''}">${text}</span>
      ${showPage?`<i data-leader="${settings.rightAligned?settings.leader:'near'}"></i><span>${index*2+1}</span>`:''}</div>`;
  }).join('');
}

/**
 * @brief 使用本机样式的双预览编辑目录的生成规则。
 * @param {object} value 当前选中的目录设置。
 * @returns {Promise<object|null>} 用户确认后的目录属性。
 */
export async function showWordDirectoryDialog(value) {
  /// 原生功能区入口直接显示目录页，相关目录由相邻功能区命令打开。
  const initial=wordDirectorySettings(value);
  const body=`<div class="office-tabs" role="tablist"><button type="button" role="tab" disabled>索引(X)</button>
    <button type="button" role="tab" aria-selected="true">目录(C)</button><button type="button" role="tab" disabled>图表目录(F)</button>
    <button type="button" role="tab" disabled>引文目录(A)</button></div><div class="office-tab-group word-directory-settings">
    <div class="word-directory-previews"><section><span>打印预览(V)</span><div data-directory-preview="print"></div>
      ${checkbox('显示页码(S)','pageNumbers',initial.pageNumbers)}
      ${checkbox('页码右对齐(R)','rightAligned',initial.rightAligned)}
      ${field('制表符前导符(B):','leader',initial.leader,{options:wordDirectoryLeaders})}</section>
    <section><span>Web 预览(W)</span><div data-directory-preview="web"></div>
      ${checkbox('使用超链接而不使用页码(H)','hyperlinks',initial.hyperlinks)}</section></div>
    <fieldset class="office-fieldset"><legend>常规</legend>
      ${field('格式(T):','format',initial.format,{options:wordDirectoryFormats})}
      ${field('显示级别(L):','levels',initial.levels,{type:'number',min:1,max:9,step:1})}</fieldset>
    <div class="word-directory-options"><button type="button" data-directory-levels>选项(O)…</button></div></div>`;
  const read=root=>wordDirectorySettings({title:initial.title,levels:root.elements.levels.value,format:root.elements.format.value,
    leader:root.elements.leader.value,pageNumbers:root.elements.pageNumbers.checked,rightAligned:root.elements.rightAligned.checked,
    hyperlinks:root.elements.hyperlinks.checked});
  let settings=initial;
  const result=await dialog('目录',body,{
    className:'office-native-dialog word-directory-dialog',
    setup(root) {
      /// 复选框联动页码和前导符，两个预览立即反映实际生成规则。
      const refresh=()=>{
        settings=read(root);
        root.elements.rightAligned.disabled=!settings.pageNumbers;
        root.elements.leader.disabled=!settings.pageNumbers||!settings.rightAligned;
        for (const target of root.querySelectorAll('[data-directory-preview]')) {
          target.dataset.directoryFormat=settings.format;
          target.innerHTML=directoryPreview(settings,target.dataset.directoryPreview==='web');
        }
      };
      root.oninput=refresh;
      root.querySelector('[data-directory-levels]').onclick=async()=>{
        const options=await pageOptionsDialog('目录选项',field('显示级别(L):','tocDepth',settings.levels,{type:'number',min:1,max:9,step:1}));
        if (!options) return;
        root.elements.levels.value=options.tocDepth;
        refresh();
      };
      refresh();
    },
  });
  return result?settings:null;
}

/**
 * @brief 显示脚注和尾注的统一设置窗口。
 * @param {object} current 当前文档已保存的注释布局。
 * @param {boolean} canConvert 文档具有可转换的注释。
 * @returns {Promise<object|null>} 注释设置、应用方式和插入标记。
 */
export async function showWordNoteSettings(current,canConvert) {
  /// 将两种注释保存在独立草稿中，选中的类型使用同一组编号控件。
  const kinds=Object.keys(notePositions);
  const byKind=Object.fromEntries(kinds.map(kind=>[kind,normalizeNoteSettings(kind,current?.[kind])]));
  const type=['脚注(F):','尾注(E):'];
  const positions=kinds.map((kind,index)=>`<div class="word-note-kind">
    <label><input type="radio" name="noteKind" value="${kind}" ${index===0?'checked':''}>${type[index]}</label>
    ${field(type[index],kind+'-position',byKind[kind].position,{options:notePositions[kind]})}</div>`).join('');
  const body=`<fieldset class="office-fieldset"><legend>位置</legend>${positions}
    <button type="button" data-note-convert ${canConvert?'':'disabled'}>转换(C)…</button></fieldset>
    <fieldset class="office-fieldset"><legend>脚注布局</legend>${field('列(O):','noteColumns',byKind.footnote.columns,{
      options:[['0','匹配节布局'],...Array.from({length:4},(_,i)=>[String(i+1),String(i+1)])],
    })}</fieldset><fieldset class="office-fieldset"><legend>格式</legend>
    ${kinds.map(kind=>`<div data-note-format="${kind}" ${kind==='endnote'?'hidden':''}>
      ${field('编号格式(N):',kind+'-format',byKind[kind].format,{options:noteFormats})}
      <div class="word-note-character">${field('自定义标记(U):',kind+'-mark','')}<button type="button" data-note-symbol="${kind}">符号(Y)…</button></div>
      ${field('起始编号(S):',kind+'-start',byKind[kind].start,{type:'number',min:1,max:9999,step:1})}
      ${field('编号(M):',kind+'-restart',byKind[kind].restart,{options:noteRestartModes.filter(([key])=>kind==='footnote'||key!=='eachPage')})}</div>`).join('')}
    </fieldset><fieldset class="office-fieldset"><legend>应用更改</legend>${field('将更改应用于(P):','noteScope','document',{options:[['document','整篇文档']]})}</fieldset>
    <input type="hidden" name="noteOperation" value="apply"><input type="hidden" name="noteConversion" value="">`;
  const result=await dialog('脚注和尾注',body,{className:'office-native-dialog word-note-settings-dialog',
    accept:'应用(A)',cancel:'取消',acceptAfterCancel:true,leftActions:'<button type="button" data-note-insert>插入(I)</button>',
    setup(root) {
      /// 切换位置时保持每种注释已经填写的编号和字符。
      function refresh() {
        const kind=root.elements.noteKind.value;
        for (const panel of root.querySelectorAll('[data-note-format]')) panel.hidden=panel.dataset.noteFormat!==kind;
        /// 捕获已输入的位置及列数，以便提交时恢复禁用的控件值。
        for (const key of kinds) {
          const position=root.elements[key+'-position'];
          byKind[key].position=position.value;
          position.disabled=key!==kind;
        }
        byKind.footnote.columns=root.elements.noteColumns.value;
        root.elements.noteColumns.disabled=kind!=='footnote';
      }
      root.oninput=refresh;
      root.querySelector('[data-note-insert]').onclick=()=>{
        if (!root.reportValidity()) return;
        root.elements.noteOperation.value='insert';
        root.requestSubmit(root.querySelector('[type=submit]'));
      };
      root.querySelector('[data-note-convert]').onclick=async()=>{
        const conversion=await pageOptionsDialog('转换注释',field('转换方式(C):','conversion','footToEnd',{options:[
          ['footToEnd','将所有脚注转换为尾注'],['endToFoot','将所有尾注转换为脚注'],['swap','交换脚注和尾注'],
        ]}));
        if (!conversion) return;
        root.elements.noteConversion.value=conversion.conversion;
      };
      for (const button of root.querySelectorAll('[data-note-symbol]')) {
        button.onclick=async()=>{
          const symbols=['*','†','‡','§','¶','○','※','①','②','③'];
          const response=await pageOptionsDialog('符号',field('符号(S):','noteCharacter','*',{options:symbols,rows:5}));
          if (response) root.elements[button.dataset.noteSymbol+'-mark'].value=response.noteCharacter;
        };
      }
      refresh();
    },
  });
  if (!result) return null;
  /// 将确认的值转换为脚注、尾注各自的文档设置。
  const settings=Object.fromEntries(kinds.map(kind=>[kind,normalizeNoteSettings(kind,{
    position:result[kind+'-position']??byKind[kind].position,format:result[kind+'-format'],start:result[kind+'-start'],restart:result[kind+'-restart'],
    columns:result.noteColumns??byKind.footnote.columns,
  })]));
  return {settings,conversion:result.noteConversion,insert:result.noteOperation==='insert',kind:result.noteKind,
    mark:[...String(result[result.noteKind+'-mark']||'').trim()].slice(0,8).join('')};
}
